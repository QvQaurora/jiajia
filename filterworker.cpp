#include "filterworker.h"

#include <QAxObject>
#include <QCoreApplication>
#include <QDir>
#include <QFile>
#include <QFileInfo>
#include <QHash>
#include <QTextCodec>
#include <QTextStream>
#include <QVector>
#include <QtXlsx>
#include <new>

#ifdef Q_OS_WIN
#  include <objbase.h>
#endif

namespace {
constexpr int kMaxScanRows = 1000000;
constexpr int kMaxScanCols = 256;
constexpr int kMaxOutDataRows = 1000000; // 不含表头
constexpr int kEmptyStopBeyondDim = 500;
constexpr qint64 kMaxCsvBytes = 512LL * 1024 * 1024;
constexpr qint64 kMaxJobFileBytes = 8 * 1024 * 1024;
constexpr int kMaxJobLines = 200000;

bool containsLineBreak(const QString &s)
{
    return s.contains(QLatin1Char('\n')) || s.contains(QLatin1Char('\r'));
}

QString sanitizeProtocolText(QString s)
{
    s.replace(QLatin1Char('\n'), QLatin1Char(' '));
    s.replace(QLatin1Char('\r'), QLatin1Char(' '));
    return s.trimmed();
}

bool isSupportedInputSuffix(const QString &suffix)
{
    return suffix == QLatin1String("xlsx")
            || suffix == QLatin1String("xlsm")
            || suffix == QLatin1String("xls")
            || suffix == QLatin1String("csv");
}

QString excelColumnName(int col) // 1-based
{
    QString s;
    int c = col;
    while (c > 0)
    {
        const int rem = (c - 1) % 26;
        s.prepend(QChar(QLatin1Char('A' + rem)));
        c = (c - 1) / 26;
    }
    return s;
}

// Excel COM 的 Value：单格=标量；单行/单列常为 1D；多行多列为 2D（list of list）
QVector<QVector<QVariant>> excelValueToTable(const QVariant &value,
                                             int rangeRows,
                                             int rangeCols)
{
    QVector<QVector<QVariant>> table;
    if (!value.isValid() || value.isNull())
        return table;

    if (value.type() != QVariant::List)
    {
        QVector<QVariant> row;
        row.append(value);
        table.append(row);
        return table;
    }

    const QVariantList list = value.toList();
    if (list.isEmpty())
        return table;

    const bool is2D = list.first().type() == QVariant::List;
    if (is2D)
    {
        table.reserve(list.size());
        for (const QVariant &rowVar : list)
        {
            QVector<QVariant> row;
            if (rowVar.type() == QVariant::List)
            {
                const QVariantList cols = rowVar.toList();
                row.reserve(cols.size());
                for (const QVariant &cell : cols)
                    row.append(cell);
            }
            else
            {
                row.append(rowVar);
            }
            table.append(row);
        }
        return table;
    }

    // 1D：按区域形状还原成一行或多行
    if (rangeRows <= 1 || list.size() == rangeCols)
    {
        QVector<QVariant> row;
        row.reserve(list.size());
        for (const QVariant &cell : list)
            row.append(cell);
        table.append(row);
        return table;
    }

    // 默认按单列多行
    table.reserve(list.size());
    for (const QVariant &cell : list)
    {
        QVector<QVariant> row;
        row.append(cell);
        table.append(row);
    }
    return table;
}

class ExcelWorkbookCloser
{
public:
    explicit ExcelWorkbookCloser(QAxObject *workbook)
        : m_workbook(workbook)
    {
    }

    ~ExcelWorkbookCloser() { close(); }

    void close()
    {
        if (!m_workbook)
            return;
        m_workbook->dynamicCall("Close(Boolean)", false);
        m_workbook = nullptr;
    }

private:
    QAxObject *m_workbook;
};

class ExcelApp
{
public:
    ~ExcelApp() { shutdown(); }

    bool ensureStarted(QString *errorOut)
    {
        if (m_app)
            return true;

#ifdef Q_OS_WIN
        if (!m_comInited)
        {
            const HRESULT hr = CoInitializeEx(nullptr, COINIT_APARTMENTTHREADED);
            m_comInited = (hr == S_OK || hr == S_FALSE);
            m_comNeedUninit = (hr == S_OK);
        }
#endif

        m_app = new QAxObject(QStringLiteral("Excel.Application"));
        if (!m_app || m_app->isNull())
        {
            delete m_app;
            m_app = nullptr;
            if (errorOut)
                *errorOut = QStringLiteral("读取 .xls 需要安装 Microsoft Excel");
            return false;
        }

        m_app->setProperty("Visible", false);
        m_app->setProperty("DisplayAlerts", false);
        m_app->setProperty("ScreenUpdating", false);
        return true;
    }

    QAxObject *app() const { return m_app; }

    void shutdown()
    {
        if (m_app)
        {
            m_app->dynamicCall("Quit()");
            delete m_app;
            m_app = nullptr;
        }
#ifdef Q_OS_WIN
        if (m_comNeedUninit)
        {
            CoUninitialize();
            m_comNeedUninit = false;
            m_comInited = false;
        }
#endif
    }

private:
    QAxObject *m_app = nullptr;
    bool m_comInited = false;
    bool m_comNeedUninit = false;
};

QStringList loadJobFileArgs(const QString &jobPath)
{
    QStringList args;
    QFile f(jobPath);
    if (!f.open(QIODevice::ReadOnly | QIODevice::Text))
        return args;

    if (f.size() > kMaxJobFileBytes)
        return args;

    QTextStream ts(&f);
    ts.setCodec("UTF-8");
    while (!ts.atEnd() && args.size() < kMaxJobLines)
    {
        const QString line = ts.readLine();
        if (!line.isEmpty())
            args.append(line);
    }
    return args;
}

void parseWorkerArgs(const QStringList &args,
                     QString *outPath,
                     QString *resultFile,
                     QString *cancelFile,
                     QStringList *files,
                     QStringList *keywords)
{
    for (int i = 0; i < args.size(); ++i)
    {
        const QString &a = args.at(i);
        if (a == QLatin1String("--filter-worker") || a == QLatin1String("--job-file"))
        {
            if (a == QLatin1String("--job-file") && i + 1 < args.size())
                ++i;
            continue;
        }
        if (a == QLatin1String("--out") && i + 1 < args.size())
        {
            *outPath = args.at(++i);
            continue;
        }
        if (a == QLatin1String("--result-file") && i + 1 < args.size())
        {
            *resultFile = args.at(++i);
            continue;
        }
        if (a == QLatin1String("--cancel-file") && i + 1 < args.size())
        {
            if (cancelFile)
                *cancelFile = args.at(++i);
            else
                ++i;
            continue;
        }
        if (a == QLatin1String("--file") && i + 1 < args.size())
        {
            const QString path = args.at(++i);
            if (!containsLineBreak(path))
                files->append(path);
            continue;
        }
        if (a == QLatin1String("--kw") && i + 1 < args.size())
        {
            const QString kw = args.at(++i);
            if (!kw.isEmpty() && !containsLineBreak(kw))
                keywords->append(kw);
            continue;
        }
    }
}

QString shortName(const QString &path)
{
    const QString name = QFileInfo(path).fileName();
    return name.isEmpty() ? path : name;
}

QString buildNoHeaderError(int total,
                           int missing,
                           int badFormat,
                           int noSheet,
                           int noHeader,
                           int openFail,
                           const QString &lastProblemFile)
{
    const QString tip = lastProblemFile.isEmpty()
            ? QString()
            : QStringLiteral("（例如：%1）").arg(shortName(lastProblemFile));

    if (missing == total)
        return QStringLiteral("找不到源文件，请检查路径或盘符是否可用%1").arg(tip);
    if (badFormat == total)
        return QStringLiteral("没有可处理的表格文件，仅支持 .xlsx / .xlsm / .xls / .csv");
    if (openFail == total)
        return QStringLiteral("所有文件都无法打开，可能损坏、受密码保护或格式异常%1").arg(tip);
    if (noSheet == total)
        return QStringLiteral("所有文件都读不到工作表，可能损坏或受密码保护%1").arg(tip);
    if (noHeader > 0 && (noHeader + noSheet + openFail + missing + badFormat) >= total)
        return QStringLiteral("所有表格第 1 行都没有表头，无法筛选%1").arg(tip);

    QStringList parts;
    if (missing > 0)
        parts << QStringLiteral("找不到 %1 个").arg(missing);
    if (badFormat > 0)
        parts << QStringLiteral("格式不符 %1 个").arg(badFormat);
    if (openFail > 0)
        parts << QStringLiteral("打开失败 %1 个").arg(openFail);
    if (noSheet > 0)
        parts << QStringLiteral("无工作表 %1 个").arg(noSheet);
    if (noHeader > 0)
        parts << QStringLiteral("无表头 %1 个").arg(noHeader);

    if (parts.isEmpty())
        return QStringLiteral("未能从任何文件读取到可用表头");

    return QStringLiteral("未能读取到可用表头：%1%2")
            .arg(parts.join(QStringLiteral("，")), tip);
}

bool isValidUtf8(const QByteArray &bytes)
{
    int i = 0;
    while (i < bytes.size())
    {
        const unsigned char c = static_cast<unsigned char>(bytes.at(i));
        int need = 0;
        if (c <= 0x7F)
            need = 0;
        else if ((c & 0xE0) == 0xC0)
            need = 1;
        else if ((c & 0xF0) == 0xE0)
            need = 2;
        else if ((c & 0xF8) == 0xF0)
            need = 3;
        else
            return false;

        // 末尾不完整多字节序列：按截断处理，仍视为 UTF-8
        if (i + need >= bytes.size())
            return true;
        for (int j = 1; j <= need; ++j)
        {
            const unsigned char cc = static_cast<unsigned char>(bytes.at(i + j));
            if ((cc & 0xC0) != 0x80)
                return false;
        }
        i += need + 1;
    }
    return true;
}

QTextCodec *detectCsvCodec(QFile &file)
{
    const QByteArray peek = file.peek(4096);
    if (peek.startsWith("\xEF\xBB\xBF"))
        return QTextCodec::codecForName("UTF-8");
    if (!peek.isEmpty() && isValidUtf8(peek))
        return QTextCodec::codecForName("UTF-8");
    if (QTextCodec *gb = QTextCodec::codecForName("GB18030"))
        return gb;
    return QTextCodec::codecForLocale();
}

QChar detectCsvDelimiter(const QString &headerLine)
{
    int commas = 0;
    int semis = 0;
    int tabs = 0;
    bool inQuotes = false;
    for (int i = 0; i < headerLine.size(); ++i)
    {
        const QChar c = headerLine.at(i);
        if (c == QLatin1Char('"'))
        {
            if (inQuotes && i + 1 < headerLine.size()
                    && headerLine.at(i + 1) == QLatin1Char('"'))
            {
                ++i;
                continue;
            }
            inQuotes = !inQuotes;
            continue;
        }
        if (inQuotes)
            continue;
        if (c == QLatin1Char(','))
            ++commas;
        else if (c == QLatin1Char(';'))
            ++semis;
        else if (c == QLatin1Char('\t'))
            ++tabs;
    }

    if (tabs >= commas && tabs >= semis && tabs > 0)
        return QLatin1Char('\t');
    if (semis >= commas && semis > 0)
        return QLatin1Char(';');
    return QLatin1Char(',');
}

QStringList parseCsvFields(const QString &line, QChar delim)
{
    QStringList fields;
    QString cur;
    cur.reserve(64);
    bool inQuotes = false;

    for (int i = 0; i < line.size(); ++i)
    {
        const QChar c = line.at(i);
        if (inQuotes)
        {
            if (c == QLatin1Char('"'))
            {
                if (i + 1 < line.size() && line.at(i + 1) == QLatin1Char('"'))
                {
                    cur.append(QLatin1Char('"'));
                    ++i;
                }
                else
                {
                    inQuotes = false;
                }
            }
            else
            {
                cur.append(c);
            }
        }
        else if (c == QLatin1Char('"'))
        {
            inQuotes = true;
        }
        else if (c == delim)
        {
            fields.append(cur);
            cur.clear();
        }
        else
        {
            cur.append(c);
        }
    }
    fields.append(cur);
    return fields;
}

// 读取一条 CSV 记录（支持引号内换行）
bool readCsvRecord(QTextStream &ts, QChar delim, QStringList *fields, int *linesConsumed)
{
    if (!fields)
        return false;
    fields->clear();
    if (linesConsumed)
        *linesConsumed = 0;

    QString record;
    bool inQuotes = false;
    int consumed = 0;

    while (!ts.atEnd())
    {
        const QString line = ts.readLine();
        ++consumed;
        if (!record.isEmpty())
            record.append(QLatin1Char('\n'));
        record.append(line);

        for (int i = 0; i < line.size(); ++i)
        {
            if (line.at(i) != QLatin1Char('"'))
                continue;
            if (inQuotes && i + 1 < line.size() && line.at(i + 1) == QLatin1Char('"'))
            {
                ++i;
                continue;
            }
            inQuotes = !inQuotes;
        }
        if (!inQuotes)
            break;

        // 防止畸形引号把整文件吞掉
        if (consumed >= 1000)
            break;
    }

    if (record.isEmpty() && ts.atEnd())
        return false;

    *fields = parseCsvFields(record, delim);
    if (linesConsumed)
        *linesConsumed = qMax(consumed, 1);
    return true;
}

bool rowMatchesKeywords(const QVector<QVariant> &cells,
                        const QVector<int> &srcCols,
                        const QStringList &keywords)
{
    for (int i = 0; i < srcCols.size(); ++i)
    {
        const int src = srcCols.at(i);
        if (src < 0 || src >= cells.size())
            continue;
        const QVariant &val = cells.at(src);
        if (val.isNull())
            continue;
        const QString text = val.toString();
        if (text.isEmpty())
            continue;
        for (int k = 0; k < keywords.size(); ++k)
        {
            if (text.contains(keywords.at(k)))
                return true;
        }
    }
    return false;
}

bool rowHasData(const QVector<QVariant> &cells)
{
    for (int i = 0; i < cells.size(); ++i)
    {
        const QVariant &val = cells.at(i);
        if (val.isNull())
            continue;
        if (!val.toString().isEmpty())
            return true;
    }
    return false;
}

// Excel 列宽约等于默认字体下字符数；中文按约 2 个字符估算
double excelDisplayWidth(const QString &text)
{
    double w = 0;
    for (int i = 0; i < text.size(); ++i)
    {
        const ushort u = text.at(i).unicode();
        if (u > 0x00FF)
            w += 2.1;
        else
            w += 1.05;
    }
    return w;
}
} // namespace

QString runFilterJob(const QStringList &filenames,
                     const QStringList &keywords,
                     const QString &outPath,
                     const std::function<bool()> &isCanceled,
                     const std::function<void(int)> &onProgress,
                     QString *errorOut)
{
    auto setError = [&](const QString &msg) {
        if (errorOut)
            *errorOut = sanitizeProtocolText(msg);
    };

    if (keywords.isEmpty() || filenames.isEmpty() || outPath.isEmpty())
    {
        setError(QStringLiteral("任务参数不完整（文件或关键词为空）"));
        return QString();
    }
    if (containsLineBreak(outPath))
    {
        setError(QStringLiteral("输出路径非法"));
        return QString();
    }

    QHash<QString, int> headerToCol;
    int outRow = 2;
    int lastProgress = -1;
    const int fileCount = qMax(filenames.size(), 1);
    bool saved = false;
    bool outputFull = false;

    int missing = 0;
    int badFormat = 0;
    int noSheet = 0;
    int noHeader = 0;
    int openFail = 0;
    bool excelUnavailable = false;
    QString lastProblemFile;

    auto report = [&](int value) {
        value = qBound(0, value, 100);
        if (value <= lastProgress)
            return;
        lastProgress = value;
        if (onProgress)
            onProgress(value);
    };

    auto reportAt = [&](int fi, int si, int sheetCount, double rowFrac) {
        sheetCount = qMax(sheetCount, 1);
        rowFrac = qBound(0.0, rowFrac, 1.0);
        const double perFile = 100.0 / fileCount;
        const double perSheet = perFile / sheetCount;
        const double value = fi * perFile + si * perSheet + rowFrac * perSheet;
        report(qMin(99, int(value + 0.5)));
    };

    ExcelApp excel;
    try
    {
        QXlsx::Document outDoc;
        QXlsx::Format fmt;
        fmt.setHorizontalAlignment(QXlsx::Format::AlignHCenter);
        fmt.setVerticalAlignment(QXlsx::Format::AlignVCenter);
        fmt.setTextWarp(false); // QtXlsx API 拼写即为 Warp
        fmt.setFontName(QStringLiteral("宋体"));
        fmt.setFontSize(12);

        QVector<QVariant> cells;
        cells.reserve(32);
        QHash<int, double> colMaxWidth; // 1-based 列号 → 估算宽度

        auto noteColWidth = [&](int col, const QString &text) {
            if (col <= 0 || text.isEmpty())
                return;
            const double w = excelDisplayWidth(text);
            const double cur = colMaxWidth.value(col, 0);
            if (w > cur)
                colMaxWidth.insert(col, w);
        };

        auto mapHeaders = [&](const QStringList &headers,
                              QVector<int> *srcCols,
                              QVector<int> *dstCols) {
            srcCols->clear();
            dstCols->clear();
            const int colCount = qMin(headers.size(), kMaxScanCols);
            for (int col = 0; col < colCount; ++col)
            {
                const QString header = headers.at(col).trimmed();
                if (header.isEmpty())
                    continue;

                int outCol = headerToCol.value(header, 0);
                if (outCol == 0)
                {
                    outCol = headerToCol.size() + 1;
                    headerToCol.insert(header, outCol);
                    outDoc.write(1, outCol, header, fmt);
                    noteColWidth(outCol, header);
                }
                srcCols->append(col);
                dstCols->append(outCol);
            }
        };

        auto writeMatched = [&](const QVector<QVariant> &rowCells,
                                const QVector<int> &srcCols,
                                const QVector<int> &dstCols) -> bool {
            if (outRow - 1 > kMaxOutDataRows)
                return false;
            for (int i = 0; i < srcCols.size(); ++i)
            {
                const int src = srcCols.at(i);
                if (src < 0 || src >= rowCells.size())
                    continue;
                const QVariant &val = rowCells.at(src);
                if (val.isNull())
                    continue;
                const QString text = val.toString();
                if (text.isEmpty())
                    continue;
                outDoc.write(outRow, dstCols.at(i), val, fmt);
                noteColWidth(dstCols.at(i), text);
            }
            ++outRow;
            return true;
        };

        for (int fi = 0; fi < filenames.size() && !outputFull; ++fi)
        {
            if (isCanceled && isCanceled())
            {
                setError(QStringLiteral("已取消"));
                return QString();
            }

            const QString &filename = filenames.at(fi);
            reportAt(fi, 0, 1, 0.0);

            if (containsLineBreak(filename) || filename.isEmpty())
            {
                ++badFormat;
                lastProblemFile = filename;
                reportAt(fi, 0, 1, 1.0);
                continue;
            }

            if (!QFile::exists(filename))
            {
                ++missing;
                lastProblemFile = filename;
                reportAt(fi, 0, 1, 1.0);
                continue;
            }

            const QString suffix = QFileInfo(filename).suffix().toLower();
            if (!isSupportedInputSuffix(suffix))
            {
                ++badFormat;
                lastProblemFile = filename;
                reportAt(fi, 0, 1, 1.0);
                continue;
            }

            try
            {
                if (suffix == QLatin1String("csv"))
                {
                    QFile csvFile(filename);
                    if (!csvFile.open(QIODevice::ReadOnly))
                    {
                        ++openFail;
                        lastProblemFile = filename;
                        reportAt(fi, 0, 1, 1.0);
                        continue;
                    }
                    if (csvFile.size() > kMaxCsvBytes)
                    {
                        ++openFail;
                        lastProblemFile = filename;
                        reportAt(fi, 0, 1, 1.0);
                        continue;
                    }

                    QTextCodec *codec = detectCsvCodec(csvFile);
                    QTextStream probe(&csvFile);
                    if (codec)
                        probe.setCodec(codec);
                    probe.setAutoDetectUnicode(true);
                    const QString firstPhysical = probe.readLine();
                    if (firstPhysical.isNull())
                    {
                        ++noHeader;
                        lastProblemFile = filename;
                        reportAt(fi, 0, 1, 1.0);
                        continue;
                    }
                    const QChar delim = detectCsvDelimiter(firstPhysical);

                    csvFile.seek(0);
                    QTextStream ts(&csvFile);
                    if (codec)
                        ts.setCodec(codec);
                    ts.setAutoDetectUnicode(true);

                    QStringList headerFields;
                    int headerLines = 0;
                    if (!readCsvRecord(ts, delim, &headerFields, &headerLines)
                            || headerFields.isEmpty())
                    {
                        ++noHeader;
                        lastProblemFile = filename;
                        reportAt(fi, 0, 1, 1.0);
                        continue;
                    }

                    QVector<int> srcCols;
                    QVector<int> dstCols;
                    mapHeaders(headerFields, &srcCols, &dstCols);
                    if (srcCols.isEmpty())
                    {
                        ++noHeader;
                        lastProblemFile = filename;
                        reportAt(fi, 0, 1, 1.0);
                        continue;
                    }

                    reportAt(fi, 0, 1, 0.05);
                    int emptyStreak = 0;
                    int dataRowIndex = 0;
                    const int progressStep = 256;

                    while (!ts.atEnd() && !outputFull && dataRowIndex < kMaxScanRows)
                    {
                        if ((dataRowIndex & 0xFF) == 0 && isCanceled && isCanceled())
                        {
                            setError(QStringLiteral("已取消"));
                            return QString();
                        }

                        QStringList fields;
                        int consumed = 0;
                        if (!readCsvRecord(ts, delim, &fields, &consumed))
                            break;

                        cells.resize(fields.size());
                        for (int i = 0; i < fields.size(); ++i)
                            cells[i] = fields.at(i);

                        ++dataRowIndex;
                        if (!rowHasData(cells))
                        {
                            if (++emptyStreak >= kEmptyStopBeyondDim)
                                break;
                        }
                        else
                        {
                            emptyStreak = 0;
                            if (rowMatchesKeywords(cells, srcCols, keywords))
                            {
                                if (!writeMatched(cells, srcCols, dstCols))
                                {
                                    outputFull = true;
                                    break;
                                }
                            }
                        }

                        if ((dataRowIndex % progressStep) == 0)
                        {
                            const double frac = qMin(1.0, double(dataRowIndex) / double(kMaxScanRows));
                            reportAt(fi, 0, 1, frac);
                        }
                    }

                    reportAt(fi, 0, 1, 1.0);
                }
                else if (suffix == QLatin1String("xls"))
                {
                    // 未安装 Excel 时跳过全部 .xls，不丢弃已处理的 xlsx/csv 结果
                    if (excelUnavailable)
                    {
                        ++openFail;
                        lastProblemFile = filename;
                        reportAt(fi, 0, 1, 1.0);
                        continue;
                    }

                    QString excelError;
                    if (!excel.ensureStarted(&excelError))
                    {
                        excelUnavailable = true;
                        ++openFail;
                        lastProblemFile = filename;
                        reportAt(fi, 0, 1, 1.0);
                        continue;
                    }

                    QAxObject *workbooks = excel.app()->querySubObject("Workbooks");
                    if (!workbooks || workbooks->isNull())
                    {
                        ++openFail;
                        lastProblemFile = filename;
                        reportAt(fi, 0, 1, 1.0);
                        continue;
                    }

                    const QString absPath = QDir::toNativeSeparators(
                                QFileInfo(filename).absoluteFilePath());
                    QAxObject *workbook = workbooks->querySubObject(
                                "Open(const QString&, QVariant, QVariant)",
                                absPath,
                                0,
                                true); // ReadOnly
                    if (!workbook || workbook->isNull())
                    {
                        ++openFail;
                        lastProblemFile = filename;
                        reportAt(fi, 0, 1, 1.0);
                        continue;
                    }

                    // 异常/取消/continue 时都关闭工作簿，避免 Excel 一直占用文件
                    ExcelWorkbookCloser workbookCloser(workbook);

                    QAxObject *sheets = workbook->querySubObject("Worksheets");
                    const int sheetCount = sheets ? sheets->property("Count").toInt() : 0;
                    if (sheetCount <= 0)
                    {
                        ++noSheet;
                        lastProblemFile = filename;
                        reportAt(fi, 0, 1, 1.0);
                        continue;
                    }

                    reportAt(fi, 0, sheetCount, 0.0);
                    bool fileHadHeader = false;

                    for (int si = 0; si < sheetCount && !outputFull; ++si)
                    {
                        if (isCanceled && isCanceled())
                        {
                            setError(QStringLiteral("已取消"));
                            return QString();
                        }

                        QAxObject *sheet = sheets->querySubObject("Item(int)", si + 1);
                        if (!sheet)
                        {
                            reportAt(fi, si, sheetCount, 1.0);
                            continue;
                        }

                        QAxObject *used = sheet->querySubObject("UsedRange");
                        if (!used)
                        {
                            reportAt(fi, si, sheetCount, 1.0);
                            continue;
                        }

                        QAxObject *usedRows = used->querySubObject("Rows");
                        QAxObject *usedCols = used->querySubObject("Columns");
                        const int usedRow = used->property("Row").toInt();
                        const int usedCol = used->property("Column").toInt();
                        const int rowCount = usedRows ? usedRows->property("Count").toInt() : 0;
                        const int colCount = usedCols ? usedCols->property("Count").toInt() : 0;

                        if (rowCount <= 0 || colCount <= 0)
                        {
                            reportAt(fi, si, sheetCount, 1.0);
                            continue;
                        }

                        const int lastRow = qMin(usedRow + rowCount - 1, kMaxScanRows);
                        const int lastCol = qMin(qMax(usedCol + colCount - 1, 1), kMaxScanCols);
                        const QString endCell = excelColumnName(lastCol) + QString::number(lastRow);
                        QAxObject *range = sheet->querySubObject(
                                    "Range(const QString&)",
                                    QStringLiteral("A1:%1").arg(endCell));
                        if (!range)
                        {
                            reportAt(fi, si, sheetCount, 1.0);
                            continue;
                        }

                        const int rangeRows = lastRow;
                        const int rangeCols = lastCol;
                        const QVector<QVector<QVariant>> table =
                                excelValueToTable(range->property("Value"), rangeRows, rangeCols);
                        if (table.isEmpty())
                        {
                            reportAt(fi, si, sheetCount, 1.0);
                            continue;
                        }

                        QStringList headers;
                        const QVector<QVariant> &headerRow = table.first();
                        const int headerCols = qMin(headerRow.size(), kMaxScanCols);
                        headers.reserve(headerCols);
                        for (int c = 0; c < headerCols; ++c)
                            headers.append(headerRow.at(c).toString());

                        QVector<int> srcCols;
                        QVector<int> dstCols;
                        mapHeaders(headers, &srcCols, &dstCols);
                        if (srcCols.isEmpty())
                        {
                            reportAt(fi, si, sheetCount, 1.0);
                            continue;
                        }
                        fileHadHeader = true;

                        const int progressDenom = qMax(1, table.size() - 1);
                        const int progressStep = qBound(1, progressDenom / 50, 16);
                        int emptyStreak = 0;

                        for (int row = 1; row < table.size() && !outputFull; ++row)
                        {
                            if ((row & 0xFF) == 0 && isCanceled && isCanceled())
                            {
                                setError(QStringLiteral("已取消"));
                                return QString();
                            }

                            cells = table.at(row);
                            if (!rowHasData(cells))
                            {
                                if (++emptyStreak >= kEmptyStopBeyondDim)
                                    break;
                            }
                            else
                            {
                                emptyStreak = 0;
                                if (rowMatchesKeywords(cells, srcCols, keywords))
                                {
                                    if (!writeMatched(cells, srcCols, dstCols))
                                    {
                                        outputFull = true;
                                        break;
                                    }
                                }
                            }

                            if (((row - 1) % progressStep) == 0 || row + 1 >= table.size())
                            {
                                const double rowFrac = double(row) / double(progressDenom);
                                reportAt(fi, si, sheetCount, qMin(1.0, rowFrac));
                            }
                        }

                        reportAt(fi, si, sheetCount, 1.0);
                    }

                    if (!fileHadHeader)
                    {
                        ++noHeader;
                        lastProblemFile = filename;
                    }
                }
                else
                {
                    // xlsx / xlsm
                    QXlsx::Document xlsx(filename);
                    const QStringList sheetNames = xlsx.sheetNames();
                    if (sheetNames.isEmpty())
                    {
                        ++noSheet;
                        lastProblemFile = filename;
                        reportAt(fi, 0, 1, 1.0);
                        continue;
                    }

                    const int sheetCount = qMax(sheetNames.size(), 1);
                    reportAt(fi, 0, sheetCount, 0.0);
                    bool fileHadHeader = false;

                    for (int si = 0; si < sheetNames.size() && !outputFull; ++si)
                    {
                        if (isCanceled && isCanceled())
                        {
                            setError(QStringLiteral("已取消"));
                            return QString();
                        }

                        if (!xlsx.selectSheet(sheetNames.at(si)))
                        {
                            reportAt(fi, si, sheetCount, 1.0);
                            continue;
                        }

                        QXlsx::Worksheet *worksheet =
                                dynamic_cast<QXlsx::Worksheet *>(xlsx.sheet(sheetNames.at(si)));
                        if (!worksheet)
                        {
                            reportAt(fi, si, sheetCount, 1.0);
                            continue;
                        }

                        const auto dim = worksheet->dimension();
                        const int dimLast = (dim.isValid() && dim.lastRow() > 1) ? dim.lastRow() : 0;
                        int maxCol = dim.isValid() ? dim.lastColumn() : 32;
                        maxCol = qBound(1, maxCol, kMaxScanCols);
                        const int hardLimit = kMaxScanRows;

                        QStringList headers;
                        headers.reserve(maxCol);
                        for (int col = 1; col <= maxCol; ++col)
                            headers.append(xlsx.read(1, col).toString());

                        QVector<int> srcCols;
                        QVector<int> dstCols;
                        // mapHeaders 使用 0-based；xlsx 读列是 1-based，这里转换
                        QStringList headerTrimmed;
                        headerTrimmed.reserve(headers.size());
                        for (const QString &h : headers)
                            headerTrimmed.append(h);
                        mapHeaders(headerTrimmed, &srcCols, &dstCols);

                        // srcCols 当前是 0-based header index，对应 xlsx 列 = index+1
                        if (srcCols.isEmpty())
                        {
                            reportAt(fi, si, sheetCount, 1.0);
                            continue;
                        }
                        fileHadHeader = true;

                        cells.resize(headers.size());
                        int emptyBeyondDim = 0;
                        const int progressDenom = qMax(1, dimLast > 0 ? qMin(dimLast, hardLimit) : hardLimit);
                        const int progressStep = qBound(1, progressDenom / 50, 16);

                        for (int row = 2; row <= hardLimit; ++row)
                        {
                            if ((row & 0xFF) == 0 && isCanceled && isCanceled())
                            {
                                setError(QStringLiteral("已取消"));
                                return QString();
                            }

                            for (int c = 0; c < headers.size(); ++c)
                                cells[c] = xlsx.read(row, c + 1);

                            const bool hasData = rowHasData(cells);
                            if (!hasData)
                            {
                                if (dimLast <= 0 || row > dimLast)
                                {
                                    if (++emptyBeyondDim >= kEmptyStopBeyondDim)
                                        break;
                                }
                            }
                            else
                            {
                                emptyBeyondDim = 0;
                                if (rowMatchesKeywords(cells, srcCols, keywords))
                                {
                                    if (!writeMatched(cells, srcCols, dstCols))
                                    {
                                        outputFull = true;
                                        break;
                                    }
                                }
                            }

                            if (((row - 2) % progressStep) == 0 || row == hardLimit
                                    || (dimLast > 0 && row == dimLast))
                            {
                                const double rowFrac = double(row - 1) / double(progressDenom);
                                reportAt(fi, si, sheetCount, qMin(1.0, rowFrac));
                            }
                        }

                        reportAt(fi, si, sheetCount, 1.0);
                    }

                    if (!fileHadHeader)
                    {
                        ++noHeader;
                        lastProblemFile = filename;
                    }
                }
            }
            catch (const std::bad_alloc &)
            {
                setError(QStringLiteral("内存不足，请减少文件数量或关闭其他程序后重试"));
                return QString();
            }
            catch (...)
            {
                ++openFail;
                lastProblemFile = filename;
                reportAt(fi, 0, 1, 1.0);
                continue;
            }

            report(qMin(99, int(100.0 * (fi + 1) / fileCount + 0.5) - (fi + 1 < fileCount ? 1 : 0)));
        }

        report(99);

        if (headerToCol.isEmpty())
        {
            if (excelUnavailable && openFail > 0
                    && missing == 0 && badFormat == 0 && noSheet == 0 && noHeader == 0)
            {
                setError(QStringLiteral("读取 .xls 需要安装 Microsoft Excel"));
            }
            else
            {
                setError(buildNoHeaderError(filenames.size(),
                                            missing,
                                            badFormat,
                                            noSheet,
                                            noHeader,
                                            openFail,
                                            lastProblemFile));
            }
            return QString();
        }

        // 保存前再确认一次取消，避免取消后仍写出结果
        if (isCanceled && isCanceled())
        {
            setError(QStringLiteral("已取消"));
            return QString();
        }

        // 按内容自适应列宽（留边距，过长封顶，避免整表被撑爆）
        for (auto it = colMaxWidth.constBegin(); it != colMaxWidth.constEnd(); ++it)
        {
            const double width = qBound(8.0, it.value() + 2.0, 48.0);
            outDoc.setColumnWidth(it.key(), width);
        }

        // 先写临时文件再替换，避免“删掉旧文件后保存失败”导致丢结果
        const QString tmpOut = outPath + QStringLiteral(".filtering.tmp.xlsx");
        QFile::remove(tmpOut);
        saved = outDoc.saveAs(tmpOut);
        if (!saved || !QFile::exists(tmpOut))
        {
            QFile::remove(tmpOut);
            setError(QStringLiteral("无法保存到桌面「%1」，请检查桌面权限或磁盘空间")
                     .arg(QFileInfo(outPath).fileName()));
            return QString();
        }

        if (QFile::exists(outPath) && !QFile::remove(outPath))
        {
            QFile::remove(tmpOut);
            setError(QStringLiteral("「%1」无法覆盖，请先关闭后再筛选")
                     .arg(QFileInfo(outPath).fileName()));
            return QString();
        }

        if (!QFile::rename(tmpOut, outPath))
        {
            // 部分环境 rename 失败时回退为 copy
            if (!QFile::copy(tmpOut, outPath))
            {
                // 千万别删 tmp：旧文件可能已移除，保留临时文件便于找回
                setError(QStringLiteral("无法保存到桌面「%1」。可到桌面查看临时文件「%2」")
                         .arg(QFileInfo(outPath).fileName(),
                              QFileInfo(tmpOut).fileName()));
                return QString();
            }
            QFile::remove(tmpOut);
        }

        report(100);

        // 用特殊标记让上层提示截断（不走 ERROR）
        if (outputFull)
            setError(QStringLiteral("WARN:truncated"));
    }
    catch (const std::bad_alloc &)
    {
        setError(QStringLiteral("内存不足，请减少文件数量或关闭其他程序后重试"));
        return QString();
    }
    catch (...)
    {
        setError(QStringLiteral("筛选过程中发生异常，请检查文件是否损坏、受密码保护或 CSV 编码异常"));
        return QString();
    }

    return outPath;
}

int runFilterWorkerMode(int argc, char *argv[])
{
    QCoreApplication app(argc, argv);

    QString outPath;
    QString resultFile;
    QString cancelFile;
    QStringList files;
    QStringList keywords;
    const QStringList rawArgs = app.arguments();

    QStringList args;
    args.reserve(rawArgs.size());
    for (int i = 1; i < rawArgs.size(); ++i)
    {
        const QString &a = rawArgs.at(i);
        if (a == QLatin1String("--job-file") && i + 1 < rawArgs.size())
        {
            args.append(loadJobFileArgs(rawArgs.at(++i)));
            continue;
        }
        args.append(a);
    }

    parseWorkerArgs(args, &outPath, &resultFile, &cancelFile, &files, &keywords);

    auto writeResult = [&](const QString &text) {
        if (resultFile.isEmpty() || containsLineBreak(resultFile))
            return;
        QFile f(resultFile);
        if (f.open(QIODevice::WriteOnly | QIODevice::Truncate | QIODevice::Text))
        {
            f.write(sanitizeProtocolText(text).toUtf8());
            f.close();
        }
    };

    QTextStream out(stdout);
    out.setCodec("UTF-8");

    if (outPath.isEmpty() || files.isEmpty() || keywords.isEmpty())
    {
        const QString msg = QStringLiteral("任务参数不完整（文件或关键词为空）");
        writeResult(QStringLiteral("ERROR:") + msg);
        out << "ERROR " << msg << '\n';
        out.flush();
        return 1;
    }

    QString error;
    const QString path = runFilterJob(
                files,
                keywords,
                outPath,
                [&cancelFile]() {
                    if (cancelFile.isEmpty())
                        return false;
                    QFile f(cancelFile);
                    if (!f.open(QIODevice::ReadOnly))
                        return false;
                    const QByteArray data = f.read(8);
                    return data.startsWith('1');
                },
                [&out](int p) {
                    out << "PROGRESS " << p << '\n';
                    out.flush();
                },
                &error);

    if (path.isEmpty())
    {
        if (error.isEmpty())
            error = QStringLiteral("筛选失败，原因未知");
        error = sanitizeProtocolText(error);
        writeResult(QStringLiteral("ERROR:") + error);
        out << "ERROR " << error << '\n';
        out.flush();
        return 1;
    }

    writeResult(path);
    out << "RESULT " << path << '\n';
    if (error == QStringLiteral("WARN:truncated"))
        out << "WARN truncated\n";
    out.flush();
    return 0;
}

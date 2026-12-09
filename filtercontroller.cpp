#include "filtercontroller.h"

#include <QCoreApplication>
#include <QCryptographicHash>
#include <QDateTime>
#include <QDir>
#include <QDirIterator>
#include <QFile>
#include <QFileInfo>
#include <QRegularExpression>
#include <QSet>
#include <QStandardPaths>
#include <QTemporaryFile>
#include <QTextStream>
#include <QTimer>
#include <QUrl>
#include <QUuid>

namespace {
constexpr int kMaxOutputBufBytes = 64 * 1024;
constexpr int kMaxFiles = 5000;
}

FilterController::FilterController(QObject *parent)
    : QObject(parent)
    , m_processing(false)
    , m_progressValue(0)
    , m_process(nullptr)
    , m_userCanceled(false)
    , m_shuttingDown(false)
    , m_resultTruncated(false)
    , m_processGeneration(0)
{
}

QString FilterController::sanitizeFileToken(const QString &token)
{
    QString s = token.trimmed();
    s.replace(QRegularExpression(QStringLiteral("[\\\\/:*?\"<>|\\r\\n\\t]")), QStringLiteral("_"));
    // Windows 文件名不能以点或空格结尾
    while (s.endsWith(QLatin1Char('.')) || s.endsWith(QLatin1Char(' ')))
        s.chop(1);
    // 压缩连续下划线
    s.replace(QRegularExpression(QStringLiteral("_{2,}")), QStringLiteral("_"));
    while (s.startsWith(QLatin1Char('_')))
        s.remove(0, 1);
    while (s.endsWith(QLatin1Char('_')))
        s.chop(1);
    return s;
}

QString FilterController::resultFileName() const
{
    QStringList parts;
    parts << QStringLiteral("筛选结果");

    for (const QVariant &v : m_keywords)
    {
        const QString kw = sanitizeFileToken(v.toString());
        if (!kw.isEmpty())
            parts << kw;
    }

    QString stem = parts.join(QLatin1Char('_'));
    // 避免文件名过长；截断时附加短哈希，防止不同关键词撞名
    constexpr int kMaxStemChars = 120;
    if (stem.size() > kMaxStemChars)
    {
        const QByteArray hash = QCryptographicHash::hash(
                    stem.toUtf8(), QCryptographicHash::Md5).toHex().left(6);
        stem = stem.left(kMaxStemChars - 7);
        while (stem.endsWith(QLatin1Char('_')) || stem.endsWith(QLatin1Char('.')))
            stem.chop(1);
        stem += QLatin1Char('_');
        stem += QString::fromLatin1(hash);
    }

    while (stem.endsWith(QLatin1Char('_')) || stem.endsWith(QLatin1Char('.')))
        stem.chop(1);
    if (stem.isEmpty())
        stem = QStringLiteral("筛选结果");

    return stem + QStringLiteral(".xlsx");
}

QString FilterController::currentResultFileName() const
{
    return resultFileName();
}

QString FilterController::resultOutputPath() const
{
    QString desktop = QStandardPaths::writableLocation(QStandardPaths::DesktopLocation);
    if (desktop.isEmpty())
        desktop = QDir::homePath();
    return desktop + QDir::separator() + resultFileName();
}

bool FilterController::isResultFileBusy(const QString &path)
{
    if (path.isEmpty())
        return false;
    if (!QFile::exists(path))
        return false;

    // 尝试以读写方式打开：若正被 Excel 等占用则会失败
    QFile f(path);
    if (!f.open(QIODevice::ReadWrite))
        return true;
    f.close();
    return false;
}

bool FilterController::hasPreviousResult() const
{
    return QFile::exists(resultOutputPath());
}

bool FilterController::renamePreviousResult(const QString &newName)
{
    QString name = newName.trimmed();
    name.replace(QRegularExpression(QStringLiteral("[\\\\/:*?\"<>|\\r\\n\\t]")), QStringLiteral("_"));
    if (name.isEmpty())
        return false;

    if (!name.endsWith(QStringLiteral(".xlsx"), Qt::CaseInsensitive)
            && !name.endsWith(QStringLiteral(".xlsm"), Qt::CaseInsensitive)
            && !name.endsWith(QStringLiteral(".xls"), Qt::CaseInsensitive))
    {
        name += QStringLiteral(".xlsx");
    }

    const QString src = resultOutputPath();
    const QString currentName = QFileInfo(src).fileName();
    if (name.compare(currentName, Qt::CaseInsensitive) == 0)
        return false;

    if (!QFile::exists(src))
        return false;

    QString desktop = QStandardPaths::writableLocation(QStandardPaths::DesktopLocation);
    if (desktop.isEmpty())
        desktop = QDir::homePath();
    const QString dst = desktop + QDir::separator() + name;

    if (QFileInfo(src).absoluteFilePath() == QFileInfo(dst).absoluteFilePath())
        return false;

    if (QFile::exists(dst) && !QFile::remove(dst))
        return false;

    return QFile::rename(src, dst);
}

void FilterController::cleanupProcess(bool waitForExit)
{
    if (!m_process)
        return;

    QProcess *p = m_process;
    m_process = nullptr;
    // 必须先断开：waitForFinished 可能同步发出 finished
    disconnect(p, nullptr, this, nullptr);

    if (p->state() != QProcess::NotRunning)
    {
        p->kill();
        if (waitForExit)
            p->waitForFinished(5000);
    }

    // 析构/替换路径：同步销毁（已 disconnect，不会重入槽）
    // finished 槽内路径：用 deleteLater，避免在信号发送者栈上直接 delete
    if (waitForExit)
        delete p;
    else
        p->deleteLater();
}

void FilterController::removeTempFiles()
{
    if (!m_resultFilePath.isEmpty())
    {
        QFile::remove(m_resultFilePath);
        m_resultFilePath.clear();
    }
    if (!m_jobFilePath.isEmpty())
    {
        QFile::remove(m_jobFilePath);
        m_jobFilePath.clear();
    }
    if (!m_cancelFilePath.isEmpty())
    {
        QFile::remove(m_cancelFilePath);
        m_cancelFilePath.clear();
    }
}

FilterController::~FilterController()
{
    m_shuttingDown = true;
    m_userCanceled = true;

    // 先通知子进程收尾（关闭 Excel），再等待；超时才强杀
    if (!m_cancelFilePath.isEmpty())
    {
        QFile f(m_cancelFilePath);
        if (f.open(QIODevice::WriteOnly | QIODevice::Truncate | QIODevice::Text))
        {
            f.write("1");
            f.close();
        }
    }
    if (m_process && m_process->state() != QProcess::NotRunning)
        m_process->waitForFinished(8000);

    cleanupProcess(true);
    removeTempFiles();
}

QStringList FilterController::fileList() const
{
    return m_filenames;
}

QStringList FilterController::keywordList() const
{
    QStringList list;
    list.reserve(m_keywords.size());
    for (const QVariant &v : m_keywords)
        list.append(v.toString());
    return list;
}

bool FilterController::processing() const
{
    return m_processing;
}

int FilterController::progressValue() const
{
    return m_progressValue;
}

void FilterController::setProcessing(bool value)
{
    if (m_processing == value)
        return;
    m_processing = value;
    emit processingChanged();
}

void FilterController::setProgressValue(int value)
{
    value = qBound(0, value, 100);
    if (m_progressValue == value)
        return;
    m_progressValue = value;
    emit progressValueChanged();
}

QString FilterController::normalizeLocalPath(const QString &pathOrUrl)
{
    QString path = pathOrUrl.trimmed();
    if (path.isEmpty())
        return QString();

    if (path.startsWith(QLatin1String("file:"), Qt::CaseInsensitive))
        path = QUrl(path).toLocalFile();

    // 去掉意外残留的正斜杠前缀，如 "/F:/..."
    if (path.size() >= 3 && path.at(0) == QLatin1Char('/')
            && path.at(2) == QLatin1Char(':'))
        path = path.mid(1);

    path = QDir::fromNativeSeparators(path);
    const QFileInfo fi(path);
    if (!fi.exists())
        return QDir::cleanPath(path);
    return fi.absoluteFilePath();
}

bool FilterController::isSafeJobToken(const QString &token)
{
    return !token.isEmpty()
            && !token.contains(QLatin1Char('\n'))
            && !token.contains(QLatin1Char('\r'));
}

bool FilterController::isSupportedInputFile(const QString &path)
{
    const QString suffix = QFileInfo(path).suffix().toLower();
    return suffix == QLatin1String("xlsx")
            || suffix == QLatin1String("xlsm")
            || suffix == QLatin1String("xls")
            || suffix == QLatin1String("csv");
}

void FilterController::collectInputFiles(const QString &folder, QStringList *out)
{
    if (!out || folder.isEmpty() || out->size() >= kMaxFiles)
        return;

    QDirIterator it(folder,
                    QStringList()
                        << QStringLiteral("*.xlsx")
                        << QStringLiteral("*.xlsm")
                        << QStringLiteral("*.xls")
                        << QStringLiteral("*.csv"),
                    QDir::Files,
                    QDirIterator::Subdirectories);
    while (it.hasNext())
    {
        if (out->size() >= kMaxFiles)
            break;
        const QString path = QFileInfo(it.next()).absoluteFilePath();
        if (!path.isEmpty() && isSafeJobToken(path))
            out->append(path);
    }
}

int FilterController::appendInputFiles(const QStringList &files, bool *hitLimit)
{
    if (hitLimit)
        *hitLimit = false;

    QSet<QString> known;
    known.reserve(m_filenames.size() + files.size());
    for (const QString &f : m_filenames)
        known.insert(QDir::fromNativeSeparators(f).toLower());

    int added = 0;
    for (const QString &raw : files)
    {
        if (m_filenames.size() >= kMaxFiles)
        {
            if (hitLimit)
                *hitLimit = true;
            break;
        }

        const QString path = normalizeLocalPath(raw);
        if (path.isEmpty() || !isSupportedInputFile(path) || !isSafeJobToken(path))
            continue;

        const QString key = QDir::fromNativeSeparators(path).toLower();
        if (known.contains(key))
            continue;

        known.insert(key);
        m_filenames.append(path);
        ++added;
    }
    return added;
}

void FilterController::addFiles(const QStringList &files)
{
    if (m_processing)
    {
        emit messageBox(QStringLiteral("正在处理中，请稍候"));
        return;
    }

    bool hitLimit = false;
    const int before = m_filenames.size();
    appendInputFiles(files, &hitLimit);
    const int added = m_filenames.size() - before;

    if (added > 0)
        emit fileListChanged();
    if (hitLimit)
        emit messageBox(QStringLiteral("文件数量已达上限（%1）").arg(kMaxFiles));
    else if (added == 0 && !files.isEmpty())
        emit messageBox(QStringLiteral("没有可添加的文件（仅支持 .xlsx / .xlsm / .xls / .csv）"));
}

void FilterController::addFolder(const QString &folder)
{
    if (m_processing)
    {
        emit messageBox(QStringLiteral("正在处理中，请稍候"));
        return;
    }

    const QString dirPath = normalizeLocalPath(folder);
    if (dirPath.isEmpty() || !QFileInfo(dirPath).isDir())
    {
        emit messageBox(QStringLiteral("请选择有效的文件夹"));
        return;
    }

    QStringList found;
    collectInputFiles(dirPath, &found);
    if (found.isEmpty())
    {
        emit messageBox(QStringLiteral("该文件夹下没有 .xlsx / .xlsm / .xls / .csv 文件"));
        return;
    }

    bool hitLimit = false;
    const int before = m_filenames.size();
    appendInputFiles(found, &hitLimit);
    const int added = m_filenames.size() - before;

    if (added > 0)
        emit fileListChanged();

    if (hitLimit)
        emit messageBox(QStringLiteral("已添加 %1 个文件，已达上限（%2）").arg(added).arg(kMaxFiles));
    else if (added == 0)
        emit messageBox(QStringLiteral("这些文件已在列表中"));
    else
        emit messageBox(QStringLiteral("已从文件夹添加 %1 个文件").arg(added));
}

void FilterController::addPaths(const QStringList &paths)
{
    if (m_processing)
    {
        emit messageBox(QStringLiteral("正在处理中，请稍候"));
        return;
    }
    if (paths.isEmpty())
        return;

    QStringList files;
    files.reserve(paths.size());
    bool sawFolder = false;

    for (const QString &raw : paths)
    {
        const QString path = normalizeLocalPath(raw);
        if (path.isEmpty())
            continue;

        const QFileInfo fi(path);
        if (fi.isDir())
        {
            sawFolder = true;
            collectInputFiles(path, &files);
        }
        else if (isSupportedInputFile(path))
        {
            files.append(fi.exists() ? fi.absoluteFilePath() : path);
        }
    }

    if (files.isEmpty())
    {
        emit messageBox(sawFolder
                        ? QStringLiteral("该文件夹下没有 .xlsx / .xlsm / .xls / .csv 文件")
                        : QStringLiteral("没有可添加的文件（仅支持 .xlsx / .xlsm / .xls / .csv）"));
        return;
    }

    bool hitLimit = false;
    const int before = m_filenames.size();
    appendInputFiles(files, &hitLimit);
    const int added = m_filenames.size() - before;

    if (added > 0)
        emit fileListChanged();
    if (hitLimit)
        emit messageBox(QStringLiteral("已添加 %1 个文件，已达上限（%2）").arg(added).arg(kMaxFiles));
    else if (added == 0)
        emit messageBox(QStringLiteral("这些文件已在列表中"));
    else if (sawFolder)
        emit messageBox(QStringLiteral("已添加 %1 个文件").arg(added));
}

void FilterController::addKeyword(const QString &keyword)
{
    if (m_processing)
    {
        emit messageBox(QStringLiteral("正在处理中，请稍候"));
        return;
    }
    constexpr int kMaxKeywords = 2000;
    if (m_keywords.size() >= kMaxKeywords)
    {
        emit messageBox(QStringLiteral("关键词数量已达上限（2000）"));
        return;
    }
    const QString tmp = keyword.trimmed();
    if (tmp.isEmpty() || !isSafeJobToken(tmp))
        return;
    if (tmp.size() > 512)
    {
        emit messageBox(QStringLiteral("关键词过长（最多 512 字）"));
        return;
    }
    if (!m_keywords.contains(QVariant(tmp)))
    {
        m_keywords.append(QVariant(tmp));
        emit keywordListChanged();
    }
}

void FilterController::removeFile(int index)
{
    if (m_processing)
    {
        emit messageBox(QStringLiteral("正在处理中，请稍候"));
        return;
    }
    if (index >= 0 && index < m_filenames.size())
    {
        m_filenames.removeAt(index);
        emit fileListChanged();
    }
}

void FilterController::removeKeyword(int index)
{
    if (m_processing)
    {
        emit messageBox(QStringLiteral("正在处理中，请稍候"));
        return;
    }
    if (index >= 0 && index < m_keywords.size())
    {
        m_keywords.removeAt(index);
        emit keywordListChanged();
    }
}

void FilterController::clearFiles()
{
    if (m_processing)
    {
        emit messageBox(QStringLiteral("正在处理中，请稍候"));
        return;
    }
    if (!m_filenames.isEmpty())
    {
        m_filenames.clear();
        emit fileListChanged();
    }
}

void FilterController::clearKeywords()
{
    if (m_processing)
    {
        emit messageBox(QStringLiteral("正在处理中，请稍候"));
        return;
    }
    if (!m_keywords.isEmpty())
    {
        m_keywords.clear();
        emit keywordListChanged();
    }
}

void FilterController::cancel()
{
    m_userCanceled = true;

    // 先写取消标记，让子进程优雅退出并关闭 Excel，避免残留 excel.exe
    if (!m_cancelFilePath.isEmpty())
    {
        QFile f(m_cancelFilePath);
        if (f.open(QIODevice::WriteOnly | QIODevice::Truncate | QIODevice::Text))
        {
            f.write("1");
            f.close();
        }
    }

    if (m_process && m_process->state() != QProcess::NotRunning)
    {
        // 只强杀这一代进程，避免误伤下一次筛选
        const int generation = m_processGeneration;
        QProcess *proc = m_process;
        QTimer::singleShot(8000, this, [this, generation, proc]() {
            if (!m_userCanceled || m_process != proc || m_processGeneration != generation)
                return;
            if (m_process && m_process->state() != QProcess::NotRunning)
                m_process->kill();
        });
    }
}

bool FilterController::writeJobFile(const QString &path,
                                    const QString &outPath,
                                    const QString &resultFile,
                                    const QString &cancelFile) const
{
    QFile f(path);
    if (!f.open(QIODevice::WriteOnly | QIODevice::Truncate | QIODevice::Text))
        return false;

    if (!isSafeJobToken(outPath) || !isSafeJobToken(resultFile))
        return false;
    if (!cancelFile.isEmpty() && !isSafeJobToken(cancelFile))
        return false;

    QTextStream ts(&f);
    ts.setCodec("UTF-8");
    ts << QStringLiteral("--out") << '\n' << outPath << '\n';
    ts << QStringLiteral("--result-file") << '\n' << resultFile << '\n';
    if (!cancelFile.isEmpty())
        ts << QStringLiteral("--cancel-file") << '\n' << cancelFile << '\n';

    int fileCount = 0;
    for (const QString &file : m_filenames)
    {
        if (!isSafeJobToken(file) || !isSupportedInputFile(file))
            continue;
        ts << QStringLiteral("--file") << '\n' << file << '\n';
        ++fileCount;
    }

    int kwCount = 0;
    for (const QVariant &v : m_keywords)
    {
        const QString kw = v.toString().trimmed();
        if (!isSafeJobToken(kw))
            continue;
        ts << QStringLiteral("--kw") << '\n' << kw << '\n';
        ++kwCount;
    }
    f.close();
    return fileCount > 0 && kwCount > 0;
}

void FilterController::startFilter()
{
    if (m_shuttingDown)
        return;
    if (m_processing)
    {
        emit messageBox(QStringLiteral("正在处理中，请稍候"));
        return;
    }
    if (m_filenames.isEmpty())
    {
        emit messageBox(QStringLiteral("请先选择要筛选的文件"));
        return;
    }
    if (m_keywords.isEmpty())
    {
        emit messageBox(QStringLiteral("请先添加关键词"));
        return;
    }

    cleanupProcess(true);
    removeTempFiles();

    const QString outPath = resultOutputPath();
    const QString outName = QFileInfo(outPath).fileName();
    // 清理上次异常退出残留的临时结果
    QFile::remove(outPath + QStringLiteral(".filtering.tmp.xlsx"));
    // 不预先删除旧结果：避免启动失败时把已有文件删掉。
    // 若文件正被 Excel 打开则直接拦截；否则由子进程保存时覆盖。
    if (QFile::exists(outPath) && isResultFileBusy(outPath))
    {
        emit messageBox(QStringLiteral("「%1」已被打开，请先关闭后再筛选").arg(outName));
        return;
    }

    QTemporaryFile resultTmp(QDir::tempPath() + QStringLiteral("/filter_result_XXXXXX.txt"));
    resultTmp.setAutoRemove(false);
    if (!resultTmp.open())
    {
        emit messageBox(QStringLiteral("无法创建临时文件"));
        return;
    }
    const QString resultFile = resultTmp.fileName();
    resultTmp.close();

    QTemporaryFile jobTmp(QDir::tempPath() + QStringLiteral("/filter_job_XXXXXX.txt"));
    jobTmp.setAutoRemove(false);
    if (!jobTmp.open())
    {
        QFile::remove(resultFile);
        emit messageBox(QStringLiteral("无法创建任务文件"));
        return;
    }
    const QString jobFile = jobTmp.fileName();
    jobTmp.close();

    // 取消标记：只约定路径，不预先创建文件。
    // 以前用 QTemporaryFile 占名再删，Windows 上句柄未释放时删除失败，
    // 文件仍在磁盘 → 子进程一启动就当成「已取消」。
    const QString cancelFile = QDir::tempPath()
            + QStringLiteral("/filter_cancel_")
            + QUuid::createUuid().toString(QUuid::WithoutBraces)
            + QStringLiteral(".flag");
    QFile::remove(cancelFile);

    if (!writeJobFile(jobFile, outPath, resultFile, cancelFile))
    {
        QFile::remove(resultFile);
        QFile::remove(jobFile);
        QFile::remove(cancelFile);
        emit messageBox(QStringLiteral("无法写入任务文件"));
        return;
    }

    m_resultPath.clear();
    m_workerError.clear();
    m_outputBuf.clear();
    m_userCanceled = false;
    m_resultTruncated = false;
    m_pendingOutPath = outPath;
    m_resultFilePath = resultFile;
    m_jobFilePath = jobFile;
    m_cancelFilePath = cancelFile;
    ++m_processGeneration;
    setProcessing(true);
    setProgressValue(0);

    // 无父对象：由 cleanupProcess / onWorkerFinished 显式 delete，避免与 deleteLater 冲突
    m_process = new QProcess;
    m_process->setProcessChannelMode(QProcess::MergedChannels);
    connect(m_process, &QProcess::readyReadStandardOutput,
            this, &FilterController::onWorkerOutput);
    connect(m_process,
            QOverload<int, QProcess::ExitStatus>::of(&QProcess::finished),
            this, &FilterController::onWorkerFinished);

    QStringList args;
    args << QStringLiteral("--filter-worker");
    args << QStringLiteral("--job-file") << jobFile;

    m_process->start(QCoreApplication::applicationFilePath(), args);
    if (!m_process->waitForStarted(5000))
    {
        setProcessing(false);
        cleanupProcess(false);
        removeTempFiles();
        emit messageBox(QStringLiteral("无法启动筛选进程"));
        emit taskFinished();
    }
}

void FilterController::onWorkerOutput()
{
    if (!m_process || m_shuttingDown)
        return;

    m_outputBuf.append(m_process->readAllStandardOutput());
    if (m_outputBuf.size() > kMaxOutputBufBytes)
        m_outputBuf = m_outputBuf.right(kMaxOutputBufBytes);

    while (true)
    {
        const int idx = m_outputBuf.indexOf('\n');
        if (idx < 0)
            break;

        QByteArray line = m_outputBuf.left(idx).trimmed();
        m_outputBuf.remove(0, idx + 1);
        if (line.startsWith("PROGRESS "))
        {
            bool ok = false;
            const int p = line.mid(9).trimmed().toInt(&ok);
            if (ok)
                setProgressValue(p);
        }
        else if (line.startsWith("RESULT "))
        {
            m_resultPath = QString::fromUtf8(line.mid(7).trimmed());
        }
        else if (line.startsWith("ERROR "))
        {
            const QString msg = QString::fromUtf8(line.mid(6).trimmed());
            if (!msg.isEmpty())
                m_workerError = msg;
        }
        else if (line.startsWith("WARN "))
        {
            const QString msg = QString::fromUtf8(line.mid(5).trimmed());
            if (msg == QStringLiteral("truncated"))
                m_resultTruncated = true;
        }
    }
}

void FilterController::onWorkerFinished(int exitCode, QProcess::ExitStatus status)
{
    if (m_shuttingDown)
    {
        cleanupProcess(false);
        removeTempFiles();
        return;
    }

    onWorkerOutput();

    if (!m_resultFilePath.isEmpty())
    {
        QFile rf(m_resultFilePath);
        if (rf.open(QIODevice::ReadOnly | QIODevice::Text))
        {
            const QString text = QString::fromUtf8(rf.readAll()).trimmed();
            rf.close();
            if (text.startsWith(QStringLiteral("ERROR:")))
            {
                const QString msg = text.mid(6).trimmed();
                if (!msg.isEmpty())
                    m_workerError = msg;
            }
            else if (m_resultPath.isEmpty() && !text.isEmpty())
            {
                m_resultPath = text;
            }
        }
    }

    if (m_resultPath.isEmpty() && QFile::exists(m_pendingOutPath))
        m_resultPath = m_pendingOutPath;

    // 只认约定输出路径，避免采信子进程回报的任意路径
    const QString expected = m_pendingOutPath;
    const bool ok = !expected.isEmpty()
            && QFile::exists(expected)
            && (m_resultPath.isEmpty()
                || QFileInfo(m_resultPath).absoluteFilePath()
                   == QFileInfo(expected).absoluteFilePath());

    setProgressValue(ok ? 100 : m_progressValue);
    setProcessing(false);

    const QString outName = expected.isEmpty()
            ? QStringLiteral("筛选结果.xlsx")
            : QFileInfo(expected).fileName();

    // 结果已成功写出时优先提示完成（避免收尾阶段点取消误报「已取消」）
    if (ok)
    {
        if (m_resultTruncated)
            emit messageBox(QStringLiteral("筛选完毕（结果已达 100 万行上限，可能被截断），已保存为「%1」").arg(outName));
        else
            emit messageBox(QStringLiteral("筛选完毕，已保存为「%1」").arg(outName));
    }
    else if (m_userCanceled)
    {
        emit messageBox(QStringLiteral("已取消"));
    }
    else if (!expected.isEmpty() && isResultFileBusy(expected))
    {
        emit messageBox(QStringLiteral("「%1」已被打开，请先关闭后再筛选").arg(outName));
    }
    else
    {
        QString reason = m_workerError.trimmed();
        if (reason.startsWith(QStringLiteral("WARN:")))
            reason.clear();
        if (reason.isEmpty())
        {
            if (status == QProcess::CrashExit)
                reason = QStringLiteral("筛选进程异常退出，可能是文件过大、损坏或内存不足");
            else if (exitCode != 0)
                reason = QStringLiteral("筛选进程退出码 %1").arg(exitCode);
            else if (!expected.isEmpty() && !QFile::exists(expected))
                reason = QStringLiteral("未生成桌面结果文件「%1」").arg(outName);
            else
                reason = QStringLiteral("原因未知");
        }
        emit messageBox(QStringLiteral("操作失败：%1").arg(reason));
    }

    m_pendingOutPath.clear();
    m_workerError.clear();
    m_resultTruncated = false;
    removeTempFiles();
    emit taskFinished();
    cleanupProcess(false);
}

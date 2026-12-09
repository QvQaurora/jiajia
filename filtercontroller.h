#ifndef FILTERCONTROLLER_H
#define FILTERCONTROLLER_H

#include <QObject>
#include <QStringList>
#include <QVector>
#include <QVariant>
#include <QProcess>

class FilterController : public QObject
{
    Q_OBJECT
    Q_PROPERTY(QStringList fileList READ fileList NOTIFY fileListChanged)
    Q_PROPERTY(QStringList keywordList READ keywordList NOTIFY keywordListChanged)
    Q_PROPERTY(bool processing READ processing NOTIFY processingChanged)
    Q_PROPERTY(int progressValue READ progressValue NOTIFY progressValueChanged)

public:
    explicit FilterController(QObject *parent = nullptr);
    ~FilterController() override;

    QStringList fileList() const;
    QStringList keywordList() const;
    bool processing() const;
    int progressValue() const;

    Q_INVOKABLE void addFiles(const QStringList &files);
    Q_INVOKABLE void addFolder(const QString &folder);
    Q_INVOKABLE void addPaths(const QStringList &paths);
    Q_INVOKABLE void addKeyword(const QString &keyword);
    Q_INVOKABLE void removeFile(int index);
    Q_INVOKABLE void removeKeyword(int index);
    Q_INVOKABLE void clearFiles();
    Q_INVOKABLE void clearKeywords();
    Q_INVOKABLE void startFilter();
    Q_INVOKABLE void cancel();
    Q_INVOKABLE bool hasPreviousResult() const;
    Q_INVOKABLE bool renamePreviousResult(const QString &newName);
    Q_INVOKABLE QString currentResultFileName() const;

signals:
    void fileListChanged();
    void keywordListChanged();
    void processingChanged();
    void progressValueChanged();
    void messageBox(const QString &message);
    void taskFinished();

private:
    void setProcessing(bool value);
    void setProgressValue(int value);
    void onWorkerFinished(int exitCode, QProcess::ExitStatus status);
    void onWorkerOutput();
    void cleanupProcess(bool waitForExit);
    void removeTempFiles();
    bool writeJobFile(const QString &path,
                      const QString &outPath,
                      const QString &resultFile,
                      const QString &cancelFile) const;
    // 追加表格路径；返回实际新增数量。hitLimit 表示是否触达上限。
    int appendInputFiles(const QStringList &files, bool *hitLimit);
    static QString normalizeLocalPath(const QString &pathOrUrl);
    static bool isSupportedInputFile(const QString &path);
    static bool isSafeJobToken(const QString &token);
    static void collectInputFiles(const QString &folder, QStringList *out);
    QString resultFileName() const;
    QString resultOutputPath() const;
    static QString sanitizeFileToken(const QString &token);
    static bool isResultFileBusy(const QString &path);

    QStringList m_filenames;
    QVector<QVariant> m_keywords;
    bool m_processing;
    int m_progressValue;
    QProcess *m_process;
    QString m_resultPath;
    QString m_workerError;
    QString m_pendingOutPath;
    QString m_resultFilePath;
    QString m_jobFilePath;
    QString m_cancelFilePath;
    QByteArray m_outputBuf;
    bool m_userCanceled;
    bool m_shuttingDown;
    bool m_resultTruncated;
    int m_processGeneration;
};

#endif // FILTERCONTROLLER_H

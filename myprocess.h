#ifndef MYPROCESS_H
#define MYPROCESS_H

#include <QDialog>
#include <QProgressBar>
#include <QLabel>
#include <QVBoxLayout>
#include <QHBoxLayout>
#include <QPushButton>
#include <QMutex>
#include <QThread>
#include <QAtomicInt>
#include <functional>

class MyProcess : public QDialog
{
    Q_OBJECT

public:
    static MyProcess *getInst();
    static void releaseInst();

    void setTitle(const QString &title);
    void showProgress(int maxValue = 100);
    void closeProgress();

    void startTask(const std::function<void()> &taskFunc);

    void updateProgressFromThread(int value);
    void closeProgressFromThread();

    bool isCanceled() const { return m_isCanceled.load() != 0; }

signals:
    void cancelClicked();
    void taskFinished();

private:
    MyProcess(QWidget *parent = nullptr);
    ~MyProcess();

    void stopWorker();

    static MyProcess *m_inst;
    static QMutex m_mutex;

    QLabel *m_titleLabel;
    QProgressBar *m_progressBar;
    QPushButton *m_cancelButton;
    int m_progressValue;
    QThread *m_workerThread;
    QAtomicInt m_isCanceled;

    void setupUI();
    void updateProgress(int value);
};

#endif // MYPROCESS_H

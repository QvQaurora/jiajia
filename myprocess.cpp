#include "myprocess.h"
#include <QMutexLocker>
#include <QMetaObject>
#include <QPointer>

MyProcess *MyProcess::m_inst = nullptr;
QMutex MyProcess::m_mutex;

MyProcess::MyProcess(QWidget *parent)
    : QDialog(parent), m_progressValue(0), m_workerThread(nullptr), m_isCanceled(0)
{
    setupUI();
}

void MyProcess::stopWorker()
{
    if (!m_workerThread)
        return;

    QThread *t = m_workerThread;
    m_workerThread = nullptr;
    t->quit();
    if (!t->wait(10000))
        t->terminate();
    delete t;
}

MyProcess::~MyProcess()
{
    stopWorker();
}

MyProcess *MyProcess::getInst()
{
    QMutexLocker locker(&m_mutex);
    if (!m_inst)
        m_inst = new MyProcess();
    return m_inst;
}

void MyProcess::releaseInst()
{
    QMutexLocker locker(&m_mutex);
    if (m_inst)
    {
        delete m_inst;
        m_inst = nullptr;
    }
}

void MyProcess::setupUI()
{
    setWindowFlags(Qt::FramelessWindowHint | Qt::Dialog);
    setAttribute(Qt::WA_TranslucentBackground);
    setFixedSize(360, 180);
    setModal(true);

    QVBoxLayout *mainLayout = new QVBoxLayout(this);
    mainLayout->setContentsMargins(10, 10, 10, 10);

    QWidget *contentWidget = new QWidget(this);
    contentWidget->setStyleSheet(R"(
        QWidget {
            background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
                                       stop:0 #2D2D3A, stop:1 #1F1F28);
            border-radius: 12px;
            border: 1px solid rgba(100, 100, 120, 0.3);
        }
    )");
    QVBoxLayout *contentLayout = new QVBoxLayout(contentWidget);
    contentLayout->setContentsMargins(20, 20, 20, 20);
    contentLayout->setSpacing(25);

    m_titleLabel = new QLabel(this);
    m_titleLabel->setStyleSheet(R"(
        QLabel {
            color: #FFFFFF;
            font-size: 20px;
            font-weight: bold;
            text-align: center;
            background: transparent;
            border: none;
            outline: none;
        }
    )");
    m_titleLabel->setAlignment(Qt::AlignCenter);
    m_titleLabel->setAttribute(Qt::WA_TranslucentBackground);
    contentLayout->addWidget(m_titleLabel);

    contentLayout->addStretch();

    m_progressBar = new QProgressBar(this);
    m_progressBar->setStyleSheet(R"(
        QProgressBar {
            height: 24px;
            background: rgba(60, 60, 70, 0.8);
            border-radius: 4px;
            border: none;
            color: #FFFFFF;
            font-size: 14px;
            font-weight: bold;
            text-align: center;
        }
        QProgressBar::chunk {
            background: qlineargradient(x1:0, y1:0, x2:1, y2:0,
                                       stop:0 #6366F1, stop:1 #8B5CF6);
            border-radius: 4px;
        }
    )");
    m_progressBar->setRange(0, 100);
    m_progressBar->setValue(0);
    contentLayout->addWidget(m_progressBar);

    m_cancelButton = new QPushButton("取消", this);
    m_cancelButton->setStyleSheet(R"(
        QPushButton {
            background: rgba(99, 102, 241, 0.9);
            color: #FFFFFF;
            border: none;
            border-radius: 6px;
            padding: 8px 24px;
            font-size: 14px;
            font-weight: 500;
        }
        QPushButton:hover {
            background: rgba(129, 140, 248, 0.9);
        }
        QPushButton:pressed {
            background: rgba(79, 70, 229, 0.9);
        }
    )");
    m_cancelButton->setFixedSize(90, 36);
    connect(m_cancelButton, &QPushButton::clicked, this, [this]() {
        m_isCanceled.store(1);
        emit cancelClicked();
        closeProgress();
    });

    QHBoxLayout *buttonLayout = new QHBoxLayout();
    buttonLayout->addStretch();
    buttonLayout->addWidget(m_cancelButton);
    buttonLayout->addStretch();
    contentLayout->addLayout(buttonLayout);

    mainLayout->addWidget(contentWidget);
}

void MyProcess::setTitle(const QString &title)
{
    m_titleLabel->setText(title);
}

void MyProcess::showProgress(int maxValue)
{
    m_progressBar->setRange(0, maxValue);
    m_progressValue = 0;
    m_progressBar->setValue(0);
    m_isCanceled.store(0);
    show();
}

void MyProcess::closeProgress()
{
    close();
}

void MyProcess::updateProgress(int value)
{
    m_progressValue = qBound(0, value, 100);
    m_progressBar->setValue(m_progressValue);
}

void MyProcess::updateProgressFromThread(int value)
{
    QPointer<MyProcess> self(this);
    QMetaObject::invokeMethod(this, [self, value]() {
        if (self)
            self->updateProgress(value);
    }, Qt::QueuedConnection);
}

void MyProcess::closeProgressFromThread()
{
    QPointer<MyProcess> self(this);
    QMetaObject::invokeMethod(this, [self]() {
        if (self)
            self->close();
    }, Qt::QueuedConnection);
}

void MyProcess::startTask(const std::function<void()> &taskFunc)
{
    m_isCanceled.store(0);
    stopWorker();

    m_workerThread = new QThread();
    QObject *worker = new QObject();
    QPointer<MyProcess> self(this);
    QThread *thread = m_workerThread;

    connect(thread, &QThread::started, worker, [taskFunc, self, worker, thread]() {
        taskFunc();
        if (self)
        {
            QMetaObject::invokeMethod(self.data(), [self]() {
                if (!self)
                    return;
                self->closeProgress();
                emit self->taskFinished();
            }, Qt::QueuedConnection);
        }
        worker->deleteLater();
        thread->quit();
    });

    worker->moveToThread(thread);
    thread->start();
}

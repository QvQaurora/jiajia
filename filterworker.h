#ifndef FILTERWORKER_H
#define FILTERWORKER_H

#include <QString>
#include <QStringList>
#include <functional>

// 供 GUI 子进程与 --filter-worker 模式共用
// errorOut 非空时，失败会写入可读的中文原因
QString runFilterJob(const QStringList &filenames,
                     const QStringList &keywords,
                     const QString &outPath,
                     const std::function<bool()> &isCanceled,
                     const std::function<void(int)> &onProgress,
                     QString *errorOut = nullptr);

// 命令行入口：返回进程退出码
int runFilterWorkerMode(int argc, char *argv[]);

#endif // FILTERWORKER_H

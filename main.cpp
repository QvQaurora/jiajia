#include <QGuiApplication>
#include <QQmlApplicationEngine>
#include <QQmlContext>
#include <QIcon>
#include <QUrl>
#include <QDebug>
#include <QStringList>
#include <QWindow>
#include <QFile>
#include <QTextStream>
#include <QDir>
#include <windows.h>
#include "filtercontroller.h"
#include "filterworker.h"

static QString loadResourceUtf8(const QString &qrcPath)
{
    QFile f(qrcPath);
    if (!f.open(QIODevice::ReadOnly))
        return QStringLiteral("无法加载：%1").arg(qrcPath);
    QByteArray data = f.readAll();
    // 去掉 UTF-8 BOM
    if (data.startsWith("\xEF\xBB\xBF"))
        data.remove(0, 3);

    QString text = QString::fromUtf8(data);
    // 兼容旧包里被错误编码的弯引号（显示成 ¡¯ ¡° ¡±）
    text.replace(QString::fromUtf8("\xC2\xA1\xC2\xAF"), QStringLiteral("'"));
    text.replace(QString::fromUtf8("\xC2\xA1\xC2\xB0"), QStringLiteral("\""));
    text.replace(QString::fromUtf8("\xC2\xA1\xC2\xB1"), QStringLiteral("\""));
    text.replace(QLatin1String("\r\n"), QLatin1String("\n"));
    text.replace(QLatin1Char('\r'), QLatin1Char('\n'));
    return text;
}

int main(int argc, char *argv[])
{
    // 子进程模式：独立地址空间跑筛选，结束后内存全部归还系统
    for (int i = 1; i < argc; ++i)
    {
        if (QString::fromLocal8Bit(argv[i]) == QLatin1String("--filter-worker"))
            return runFilterWorkerMode(argc, argv);
    }

    QCoreApplication::setAttribute(Qt::AA_EnableHighDpiScaling);
    QCoreApplication::setAttribute(Qt::AA_UseHighDpiPixmaps);

    QGuiApplication app(argc, argv);
    app.setOrganizationName("JiaJiaApp");
    app.setOrganizationDomain("jiajia.app");
    app.setApplicationName(QStringLiteral("佳佳的小程序"));
    const QIcon appIcon(QStringLiteral(":/star.ico"));
    app.setWindowIcon(appIcon);

    if (AttachConsole(ATTACH_PARENT_PROCESS))
    {
        freopen("CONOUT$", "w", stdout);
        freopen("CONOUT$", "w", stderr);
    }

    qmlRegisterType<FilterController>("FilterApp", 1, 0, "FilterController");

    QStringList qmlErrors;
    QQmlApplicationEngine engine;
    QObject::connect(&engine, &QQmlApplicationEngine::warnings,
                     [&qmlErrors](const QList<QQmlError> &warnings)
    {
        for (const QQmlError &error : warnings)
        {
            qmlErrors.append(error.toString());
            qWarning() << error.toString();
        }
    });

    // 声明文本由 C++ 注入，避免 QML XMLHttpRequest / ScrollView 兼容问题
    engine.rootContext()->setContextProperty(
                QStringLiteral("opensourceNoticeText"),
                loadResourceUtf8(QStringLiteral(":/licenses/opensource_notice.txt")));
    engine.rootContext()->setContextProperty(
                QStringLiteral("qtLicenseText"),
                loadResourceUtf8(QStringLiteral(":/licenses/LICENSE.Qt.txt")));

    engine.load(QUrl(QStringLiteral("qrc:/main.qml")));

    if (engine.rootObjects().isEmpty())
    {
        const QString logPath = QCoreApplication::applicationDirPath()
                + QStringLiteral("/jiajia_qml_error.log");
        {
            QFile f(logPath);
            if (f.open(QIODevice::WriteOnly | QIODevice::Truncate | QIODevice::Text))
            {
                QTextStream ts(&f);
                ts.setCodec("UTF-8");
                ts << QStringLiteral("QML load failed\n");
                if (qmlErrors.isEmpty())
                    ts << QStringLiteral("(no warning details)\n");
                else
                {
                    for (const QString &e : qmlErrors)
                        ts << e << '\n';
                }
                ts.flush();
                f.flush();
            }
        }
        const QString tip = qmlErrors.isEmpty()
                ? QStringLiteral("界面加载失败，请确认程序目录完整（含 platforms、QtQuick 等文件）。\n详见 jiajia_qml_error.log")
                : (QStringLiteral("界面加载失败：\n") + qmlErrors.first().left(240));
        MessageBoxW(nullptr,
                    reinterpret_cast<LPCWSTR>(tip.utf16()),
                    L"佳佳的小程序",
                    MB_OK | MB_ICONERROR);
        return -1;
    }

    // QML 不要用 icon.source 指向 .ico（部分环境会导致窗口创建失败）；
    // 任务栏图标改由 C++ 设置。
    if (QWindow *win = qobject_cast<QWindow *>(engine.rootObjects().constFirst()))
        win->setIcon(appIcon);

    return app.exec();
}

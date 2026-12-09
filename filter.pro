QT       += xlsx quick qml axcontainer

CONFIG += c++11

DEFINES += QT_DEPRECATED_WARNINGS

SOURCES += \
    main.cpp \
    filtercontroller.cpp \
    filterworker.cpp

HEADERS += \
    filtercontroller.h \
    filterworker.h

RESOURCES += \
    pic.qrc

RC_FILE = image.rc

# Default rules for deployment.
qnx: target.path = /tmp/$${TARGET}/bin
else: unix:!android: target.path = /opt/$${TARGET}/bin
!isEmpty(target.path): INSTALLS += target
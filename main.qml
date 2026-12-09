import QtQuick 2.14
import QtQuick.Controls 2.14
import QtQuick.Layouts 1.14
import QtQuick.Dialogs 1.3
import FilterApp 1.0

ApplicationWindow {
    id: root
    visible: true
    width: 860
    height: 520
    minimumWidth: 720
    minimumHeight: 460
    title: "佳佳的小程序"
    flags: Qt.Window | Qt.WindowTitleHint | Qt.WindowCloseButtonHint | Qt.WindowMinimizeButtonHint | Qt.WindowSystemMenuHint

    // 统一色板
    readonly property color colorRose: "#ff7a9a"
    readonly property color colorRoseDeep: "#e85a7a"
    readonly property color colorRoseSoft: "#ffb3c6"
    readonly property color colorBlush: "#fff0f4"
    readonly property color colorInk: "#4a3540"
    readonly property color colorMuted: "#9a7a86"
    readonly property color colorPanel: "#fffffff5"
    readonly property color colorBorder: "#ffc2d4"

    background: Rectangle {
        anchors.fill: parent

        gradient: Gradient {
            orientation: Gradient.Vertical
            GradientStop { position: 0.0; color: "#ffe4ec" }
            GradientStop { position: 0.45; color: "#ffd0de" }
            GradientStop { position: 1.0; color: "#ffc8d8" }
        }

        // 柔光装饰圆
        Rectangle {
            width: 280; height: 280; radius: 140
            x: -80; y: -100
            color: "#55ff99bb"
        }
        Rectangle {
            width: 220; height: 220; radius: 110
            anchors.right: parent.right
            anchors.rightMargin: -60
            anchors.bottom: parent.bottom
            anchors.bottomMargin: -40
            color: "#44ffb8c8"
        }
        Rectangle {
            width: 140; height: 140; radius: 70
            anchors.right: parent.right
            anchors.rightMargin: 120
            y: 40
            color: "#33ffffff"
        }
    }

    FilterController {
        id: controller
        onMessageBox: msgDialog.show(message)
        onProcessingChanged: {
            if (controller.processing) {
                softProgress = 0
                softProgressTimer.restart()
                progressPopup.open()
            } else {
                softProgressTimer.stop()
                softProgress = 0
                progressPopup.close()
            }
        }
        onProgressValueChanged: {
            // 真实进度追上或超过软进度时，软进度跟随，避免回退
            if (controller.progressValue > softProgress)
                softProgress = controller.progressValue
        }
    }

    // 卡住时每 0.2 秒 +1%，最高到 99%；真实进度更高时以真实为准
    property int softProgress: 0
    readonly property int displayProgress: Math.max(controller.progressValue, softProgress)

    Timer {
        id: softProgressTimer
        interval: 200
        repeat: true
        onTriggered: {
            if (!controller.processing)
                return
            // 真实进度已超过 99%：不再灌软进度
            if (controller.progressValue >= 99) {
                softProgress = Math.max(softProgress, controller.progressValue)
                return
            }
            // 仍卡住（真实进度未超过当前软进度），每 0.2 秒 +1%，封顶 99%
            if (softProgress < 99 && softProgress >= controller.progressValue)
                softProgress += 1
        }
    }

    onClosing: {
        if (controller.processing)
            controller.cancel()
    }

    FileDialog {
        id: fileDialog
        title: "选择文件"
        folder: shortcuts.desktop
        selectMultiple: true
        nameFilters: [
            "表格文件 (*.xlsx *.xlsm *.xls *.csv)",
            "Excel 文件 (*.xlsx *.xlsm *.xls)",
            "CSV 文件 (*.csv)"
        ]
        onAccepted: controller.addFiles(fileDialog.fileUrls.map(urlToLocalFile))
    }

    FileDialog {
        id: folderDialog
        title: "选择文件夹"
        folder: shortcuts.desktop
        selectFolder: true
        selectMultiple: false
        onAccepted: controller.addFolder(urlToLocalFile(folderDialog.fileUrl))
    }

    function urlToLocalFile(url) {
        var path = (typeof url === "string") ? url : url.toString()
        if (path.indexOf("file:///") === 0)
            path = path.substring(8)
        else if (path.indexOf("file://") === 0)
            path = path.substring(7)
        // Windows 盘符路径偶发带前导 /
        if (path.length >= 3 && path.charAt(0) === "/" && path.charAt(2) === ":")
            path = path.substring(1)
        try {
            return decodeURIComponent(path)
        } catch (e) {
            return path
        }
    }

    ColumnLayout {
        anchors.fill: parent
        anchors.margins: 24
        spacing: 18

        // —— 标题区 ——
        Item {
            Layout.fillWidth: true
            Layout.preferredHeight: 56

            Column {
                anchors.horizontalCenter: parent.horizontalCenter
                anchors.verticalCenter: parent.verticalCenter
                spacing: 2

                Row {
                    anchors.horizontalCenter: parent.horizontalCenter
                    spacing: 10

                    Rectangle {
                        width: 8; height: 8; radius: 4
                        anchors.verticalCenter: parent.verticalCenter
                        color: root.colorRose
                        opacity: 0.7
                    }

                    Label {
                        text: "佳佳的小程序"
                        font.pixelSize: 26
                        font.bold: true
                        font.family: "Microsoft YaHei UI"
                        color: root.colorInk
                    }

                    Rectangle {
                        width: 8; height: 8; radius: 4
                        anchors.verticalCenter: parent.verticalCenter
                        color: root.colorRose
                        opacity: 0.7
                    }
                }

                Label {
                    anchors.horizontalCenter: parent.horizontalCenter
                    text: "表格关键词筛选工具（xlsx / xls / csv）"
                    font.pixelSize: 12
                    font.family: "Microsoft YaHei UI"
                    color: root.colorMuted
                }
            }

            RoundButton {
                id: noticeEntryBtn
                anchors.right: parent.right
                anchors.top: parent.top
                anchors.topMargin: 2
                text: "软件声明"
                font.pixelSize: 13
                font.family: "Microsoft YaHei UI"
                implicitWidth: 88
                implicitHeight: 32
                hoverEnabled: true
                contentItem: Label {
                    text: noticeEntryBtn.text
                    font.pixelSize: 13
                    font.family: "Microsoft YaHei UI"
                    color: root.colorInk
                    horizontalAlignment: Text.AlignHCenter
                    verticalAlignment: Text.AlignVCenter
                }
                background: Rectangle {
                    radius: 16
                    color: noticeEntryBtn.down ? "#fff5f8"
                           : (noticeEntryBtn.hovered ? "#ffffff" : "#fffffff0")
                    border.width: 1.5
                    border.color: noticeEntryBtn.hovered ? root.colorRose : root.colorBorder
                    scale: noticeEntryBtn.down ? 0.96 : 1.0
                    Behavior on color { ColorAnimation { duration: 120 } }
                    Behavior on border.color { ColorAnimation { duration: 120 } }
                    Behavior on scale { NumberAnimation { duration: 100; easing.type: Easing.OutCubic } }
                }
                onClicked: noticeDialog.open()
            }
        }

        // —— 内容区 ——
        RowLayout {
            Layout.fillWidth: true
            Layout.fillHeight: true
            spacing: 16

            // 左侧：文件列表
            Rectangle {
                Layout.fillWidth: true
                Layout.fillHeight: true
                Layout.preferredWidth: 480
                radius: 18
                color: root.colorPanel
                border.width: 1
                border.color: "#40ff99bb"

                ColumnLayout {
                    anchors.fill: parent
                    anchors.margins: 16
                    spacing: 12

                    RowLayout {
                        Layout.fillWidth: true
                        spacing: 8

                        Label {
                            text: "文件列表"
                            font.pixelSize: 15
                            font.bold: true
                            font.family: "Microsoft YaHei UI"
                            color: root.colorInk
                        }

                        Rectangle {
                            visible: controller.fileList.length > 0
                            Layout.preferredWidth: countLabel.width + 14
                            Layout.preferredHeight: 22
                            radius: 11
                            color: "#22ff7a9a"

                            Label {
                                id: countLabel
                                anchors.centerIn: parent
                                text: controller.fileList.length
                                font.pixelSize: 12
                                font.family: "Microsoft YaHei UI"
                                color: root.colorRoseDeep
                            }
                        }

                        Item { Layout.fillWidth: true }

                        RoundButton {
                            id: pickFileBtn
                            text: "选择文件"
                            font.pixelSize: 12
                            font.family: "Microsoft YaHei UI"
                            Layout.preferredWidth: 84
                            Layout.preferredHeight: 36
                            hoverEnabled: true
                            contentItem: Label {
                                text: pickFileBtn.text
                                font: pickFileBtn.font
                                color: "white"
                                horizontalAlignment: Text.AlignHCenter
                                verticalAlignment: Text.AlignVCenter
                            }
                            background: Rectangle {
                                radius: 18
                                color: pickFileBtn.down ? root.colorRoseDeep
                                       : (pickFileBtn.hovered ? "#ff8fad" : root.colorRose)
                                scale: pickFileBtn.down ? 0.96 : 1.0
                                Behavior on color { ColorAnimation { duration: 120 } }
                                Behavior on scale { NumberAnimation { duration: 100; easing.type: Easing.OutCubic } }
                            }
                            onClicked: fileDialog.open()
                        }

                        RoundButton {
                            id: pickFolderBtn
                            text: "选择文件夹"
                            font.pixelSize: 12
                            font.family: "Microsoft YaHei UI"
                            Layout.preferredWidth: 96
                            Layout.preferredHeight: 36
                            hoverEnabled: true
                            contentItem: Label {
                                text: pickFolderBtn.text
                                font: pickFolderBtn.font
                                color: "white"
                                horizontalAlignment: Text.AlignHCenter
                                verticalAlignment: Text.AlignVCenter
                            }
                            background: Rectangle {
                                radius: 18
                                color: pickFolderBtn.down ? root.colorRoseDeep
                                       : (pickFolderBtn.hovered ? "#ff8fad" : root.colorRose)
                                scale: pickFolderBtn.down ? 0.96 : 1.0
                                Behavior on color { ColorAnimation { duration: 120 } }
                                Behavior on scale { NumberAnimation { duration: 100; easing.type: Easing.OutCubic } }
                            }
                            onClicked: folderDialog.open()
                        }

                        RoundButton {
                            id: clearFileBtn
                            text: "清空"
                            font.pixelSize: 12
                            font.family: "Microsoft YaHei UI"
                            Layout.preferredWidth: 56
                            Layout.preferredHeight: 36
                            hoverEnabled: true
                            contentItem: Label {
                                text: clearFileBtn.text
                                font: clearFileBtn.font
                                color: root.colorInk
                                horizontalAlignment: Text.AlignHCenter
                                verticalAlignment: Text.AlignVCenter
                            }
                            background: Rectangle {
                                radius: 18
                                color: clearFileBtn.down ? "#fff5f8"
                                       : (clearFileBtn.hovered ? "#ffffff" : "#fffffff0")
                                border.width: 1.5
                                border.color: clearFileBtn.hovered ? root.colorRose : root.colorBorder
                                scale: clearFileBtn.down ? 0.96 : 1.0
                                Behavior on color { ColorAnimation { duration: 120 } }
                                Behavior on border.color { ColorAnimation { duration: 120 } }
                                Behavior on scale { NumberAnimation { duration: 100; easing.type: Easing.OutCubic } }
                            }
                            onClicked: {
                                if (controller.fileList.length === 0)
                                    return
                                confirmDialog.ask("确认清空文件列表？", function() {
                                    controller.clearFiles()
                                })
                            }
                        }
                    }

                    Rectangle {
                        id: fileDropPanel
                        Layout.fillWidth: true
                        Layout.fillHeight: true
                        radius: 14
                        color: fileDropArea.containsDrag ? "#55ffb3c6" : root.colorBlush
                        border.width: fileDropArea.containsDrag ? 2 : 1
                        border.color: fileDropArea.containsDrag ? root.colorRose : "#55ffc2d4"
                        clip: true

                        Behavior on color { ColorAnimation { duration: 100 } }

                        DropArea {
                            id: fileDropArea
                            anchors.fill: parent
                            keys: ["text/uri-list"]
                            onDropped: {
                                if (!drop.hasUrls)
                                    return
                                var paths = []
                                for (var i = 0; i < drop.urls.length; ++i)
                                    paths.push(urlToLocalFile(drop.urls[i]))
                                if (paths.length > 0)
                                    controller.addPaths(paths)
                            }

                            // 空状态
                            Column {
                                anchors.centerIn: parent
                                spacing: 8
                                visible: controller.fileList.length === 0
                                opacity: 0.85

                                Rectangle {
                                    width: 48; height: 48; radius: 14
                                    anchors.horizontalCenter: parent.horizontalCenter
                                    color: "#33ff7a9a"

                                    Label {
                                        anchors.centerIn: parent
                                        text: "表"
                                        font.pixelSize: 16
                                        font.bold: true
                                        font.family: "Microsoft YaHei UI"
                                        color: root.colorRose
                                    }
                                }

                                Label {
                                    anchors.horizontalCenter: parent.horizontalCenter
                                    text: "还没有添加文件"
                                    font.pixelSize: 13
                                    font.family: "Microsoft YaHei UI"
                                    color: root.colorMuted
                                }

                                Label {
                                    anchors.horizontalCenter: parent.horizontalCenter
                                    text: "支持 xlsx / xlsm / xls / csv，可选文件或文件夹"
                                    font.pixelSize: 11
                                    font.family: "Microsoft YaHei UI"
                                    color: "#bb9aa6"
                                }
                            }

                            // 列表与滚动条并排，避免挡住条目
                            Item {
                                anchors.fill: parent
                                anchors.margins: 8
                                visible: controller.fileList.length > 0

                            ListView {
                                id: fileListView
                                anchors.left: parent.left
                                anchors.top: parent.top
                                anchors.bottom: parent.bottom
                                width: parent.width - 12
                                clip: true
                                model: controller.fileList
                                spacing: 6
                                currentIndex: 0
                                boundsBehavior: Flickable.StopAtBounds
                                onCountChanged: currentIndex = count > 0 ? 0 : -1

                                delegate: Rectangle {
                                    width: fileListView.width
                                    height: 40
                                    radius: 10
                                    color: fileHover.containsMouse ? "#55ffb3c6" : "#ccffffff"
                                    border.width: 1
                                    border.color: fileHover.containsMouse ? "#88ff99bb" : "transparent"

                                    Behavior on color { ColorAnimation { duration: 100 } }

                                    RowLayout {
                                        anchors.fill: parent
                                        anchors.leftMargin: 12
                                        anchors.rightMargin: 10
                                        spacing: 8

                                        Rectangle {
                                            Layout.preferredWidth: 6
                                            Layout.preferredHeight: 6
                                            radius: 3
                                            color: root.colorRoseSoft
                                        }

                                        Label {
                                            Layout.fillWidth: true
                                            text: modelData
                                            font.pixelSize: 13
                                            font.family: "Microsoft YaHei UI"
                                            color: root.colorInk
                                            verticalAlignment: Text.AlignVCenter
                                            elide: Text.ElideMiddle
                                        }

                                        Label {
                                            text: "双击移除"
                                            font.pixelSize: 10
                                            font.family: "Microsoft YaHei UI"
                                            color: root.colorMuted
                                            opacity: fileHover.containsMouse ? 0.9 : 0
                                            Behavior on opacity { NumberAnimation { duration: 120 } }
                                        }
                                    }

                                    MouseArea {
                                        id: fileHover
                                        anchors.fill: parent
                                        hoverEnabled: true
                                        onClicked: fileListView.currentIndex = index
                                        onDoubleClicked: controller.removeFile(index)
                                    }
                                }
                            }

                                ScrollBar {
                                    id: fileScrollBar
                                    anchors.top: parent.top
                                    anchors.right: parent.right
                                    anchors.bottom: parent.bottom
                                    width: 8
                                    policy: ScrollBar.AsNeeded
                                    orientation: Qt.Vertical
                                    active: hovered || pressed || fileListView.moving || fileListView.flicking
                                    size: fileListView.visibleArea.heightRatio
                                    position: fileListView.visibleArea.yPosition
                                    onPositionChanged: {
                                        if (pressed && fileListView.contentHeight > fileListView.height)
                                            fileListView.contentY = position * (fileListView.contentHeight - fileListView.height)
                                    }
                                    contentItem: Rectangle {
                                        implicitWidth: 6
                                        radius: 3
                                        color: root.colorRoseSoft
                                        opacity: fileScrollBar.hovered || fileScrollBar.pressed ? 0.95 : 0.55
                                    }
                                    background: Item {}
                                }
                            }
                        }
                    }
                }
            }

            // 右侧：关键词
            Rectangle {
                Layout.fillWidth: true
                Layout.fillHeight: true
                Layout.preferredWidth: 280
                radius: 18
                color: root.colorPanel
                border.width: 1
                border.color: "#40ff99bb"

                ColumnLayout {
                    anchors.fill: parent
                    anchors.margins: 16
                    spacing: 12

                    RowLayout {
                        Layout.fillWidth: true
                        spacing: 8

                        Label {
                            text: "关键词"
                            font.pixelSize: 15
                            font.bold: true
                            font.family: "Microsoft YaHei UI"
                            color: root.colorInk
                        }

                        Rectangle {
                            visible: controller.keywordList.length > 0
                            Layout.preferredWidth: kwCountLabel.width + 14
                            Layout.preferredHeight: 22
                            radius: 11
                            color: "#22ff7a9a"

                            Label {
                                id: kwCountLabel
                                anchors.centerIn: parent
                                text: controller.keywordList.length
                                font.pixelSize: 12
                                font.family: "Microsoft YaHei UI"
                                color: root.colorRoseDeep
                            }
                        }

                        Item { Layout.fillWidth: true }

                        RoundButton {
                            id: clearKwBtn
                            text: "清空"
                            font.pixelSize: 13
                            font.family: "Microsoft YaHei UI"
                            Layout.preferredWidth: 64
                            Layout.preferredHeight: 36
                            hoverEnabled: true
                            contentItem: Label {
                                text: clearKwBtn.text
                                font: clearKwBtn.font
                                color: root.colorInk
                                horizontalAlignment: Text.AlignHCenter
                                verticalAlignment: Text.AlignVCenter
                            }
                            background: Rectangle {
                                radius: 18
                                color: clearKwBtn.down ? "#fff5f8"
                                       : (clearKwBtn.hovered ? "#ffffff" : "#fffffff0")
                                border.width: 1.5
                                border.color: clearKwBtn.hovered ? root.colorRose : root.colorBorder
                                scale: clearKwBtn.down ? 0.96 : 1.0
                                Behavior on color { ColorAnimation { duration: 120 } }
                                Behavior on border.color { ColorAnimation { duration: 120 } }
                                Behavior on scale { NumberAnimation { duration: 100; easing.type: Easing.OutCubic } }
                            }
                            onClicked: {
                                if (controller.keywordList.length === 0)
                                    return
                                confirmDialog.ask("确认清空关键词列表？", function() {
                                    controller.clearKeywords()
                                })
                            }
                        }
                    }

                    RowLayout {
                        Layout.fillWidth: true
                        spacing: 8

                        TextField {
                            id: keywordInput
                            Layout.fillWidth: true
                            Layout.preferredHeight: 38
                            font.pixelSize: 13
                            font.family: "Microsoft YaHei UI"
                            color: root.colorInk
                            placeholderText: "输入关键词后回车"
                            placeholderTextColor: "#c090a0"
                            selectByMouse: true
                            leftPadding: 12
                            rightPadding: 12

                            background: Rectangle {
                                radius: 12
                                color: root.colorBlush
                                border.width: 1.5
                                border.color: parent.activeFocus ? root.colorRose : root.colorBorder
                                Behavior on border.color { ColorAnimation { duration: 120 } }
                            }
                            onAccepted: addKeywordBtn.clicked()
                        }

                        RoundButton {
                            id: addKeywordBtn
                            text: "添加"
                            font.pixelSize: 13
                            font.family: "Microsoft YaHei UI"
                            Layout.preferredWidth: 64
                            Layout.preferredHeight: 38
                            hoverEnabled: true
                            contentItem: Label {
                                text: addKeywordBtn.text
                                font: addKeywordBtn.font
                                color: "white"
                                horizontalAlignment: Text.AlignHCenter
                                verticalAlignment: Text.AlignVCenter
                            }
                            background: Rectangle {
                                radius: 19
                                color: addKeywordBtn.down ? root.colorRoseDeep
                                       : (addKeywordBtn.hovered ? "#ff8fad" : root.colorRose)
                                scale: addKeywordBtn.down ? 0.96 : 1.0
                                Behavior on color { ColorAnimation { duration: 120 } }
                                Behavior on scale { NumberAnimation { duration: 100; easing.type: Easing.OutCubic } }
                            }
                            onClicked: {
                                controller.addKeyword(keywordInput.text)
                                keywordInput.text = ""
                                keywordInput.forceActiveFocus()
                            }
                        }
                    }

                    Rectangle {
                        Layout.fillWidth: true
                        Layout.fillHeight: true
                        radius: 14
                        color: root.colorBlush
                        border.width: 1
                        border.color: "#55ffc2d4"
                        clip: true

                        Column {
                            anchors.centerIn: parent
                            spacing: 8
                            visible: controller.keywordList.length === 0
                            opacity: 0.85

                            Rectangle {
                                width: 40; height: 40; radius: 20
                                anchors.horizontalCenter: parent.horizontalCenter
                                color: "#33ff7a9a"

                                Label {
                                    anchors.centerIn: parent
                                    text: "Aa"
                                    font.pixelSize: 13
                                    font.bold: true
                                    font.family: "Microsoft YaHei UI"
                                    color: root.colorRose
                                }
                            }

                            Label {
                                anchors.horizontalCenter: parent.horizontalCenter
                                text: "添加要筛选的关键词"
                                font.pixelSize: 12
                                font.family: "Microsoft YaHei UI"
                                color: root.colorMuted
                            }
                        }

                        // 列表与滚动条并排，避免挡住条目
                        Item {
                            anchors.fill: parent
                            anchors.margins: 8
                            visible: controller.keywordList.length > 0

                            ListView {
                                id: keywordListView
                                anchors.left: parent.left
                                anchors.top: parent.top
                                anchors.bottom: parent.bottom
                                width: parent.width - 12
                                clip: true
                                model: controller.keywordList
                                spacing: 6
                                currentIndex: 0
                                boundsBehavior: Flickable.StopAtBounds
                                onCountChanged: currentIndex = count > 0 ? 0 : -1

                                delegate: Rectangle {
                                    width: keywordListView.width
                                    height: 38
                                    radius: 10
                                    color: kwHover.containsMouse ? "#55ffb3c6" : "#ccffffff"
                                    border.width: 1
                                    border.color: kwHover.containsMouse ? "#88ff99bb" : "transparent"

                                    Behavior on color { ColorAnimation { duration: 100 } }

                                    RowLayout {
                                        anchors.fill: parent
                                        anchors.leftMargin: 12
                                        anchors.rightMargin: 10
                                        spacing: 8

                                        Label {
                                            Layout.fillWidth: true
                                            text: modelData
                                            font.pixelSize: 13
                                            font.family: "Microsoft YaHei UI"
                                            color: root.colorInk
                                            verticalAlignment: Text.AlignVCenter
                                            elide: Text.ElideRight
                                        }

                                        Label {
                                            text: "双击移除"
                                            font.pixelSize: 10
                                            font.family: "Microsoft YaHei UI"
                                            color: root.colorMuted
                                            opacity: kwHover.containsMouse ? 0.9 : 0
                                            Behavior on opacity { NumberAnimation { duration: 120 } }
                                        }
                                    }

                                    MouseArea {
                                        id: kwHover
                                        anchors.fill: parent
                                        hoverEnabled: true
                                        onClicked: keywordListView.currentIndex = index
                                        onDoubleClicked: controller.removeKeyword(index)
                                    }
                                }
                            }

                            ScrollBar {
                                id: keywordScrollBar
                                anchors.top: parent.top
                                anchors.right: parent.right
                                anchors.bottom: parent.bottom
                                width: 8
                                policy: ScrollBar.AsNeeded
                                orientation: Qt.Vertical
                                active: hovered || pressed || keywordListView.moving || keywordListView.flicking
                                size: keywordListView.visibleArea.heightRatio
                                position: keywordListView.visibleArea.yPosition
                                onPositionChanged: {
                                    if (pressed && keywordListView.contentHeight > keywordListView.height)
                                        keywordListView.contentY = position * (keywordListView.contentHeight - keywordListView.height)
                                }
                                contentItem: Rectangle {
                                    implicitWidth: 6
                                    radius: 3
                                    color: root.colorRoseSoft
                                    opacity: keywordScrollBar.hovered || keywordScrollBar.pressed ? 0.95 : 0.55
                                }
                                background: Item {}
                            }
                        }
                    }
                }
            }
        }

        // —— 底部开始按钮 ——
        Item {
            Layout.fillWidth: true
            Layout.preferredHeight: 52

            RoundButton {
                id: startBtn
                anchors.horizontalCenter: parent.horizontalCenter
                anchors.verticalCenter: parent.verticalCenter
                text: "开始筛选"
                font.pixelSize: 16
                font.bold: true
                font.family: "Microsoft YaHei UI"
                width: 168
                height: 46
                hoverEnabled: true

                contentItem: Label {
                    text: startBtn.text
                    font: startBtn.font
                    color: "white"
                    horizontalAlignment: Text.AlignHCenter
                    verticalAlignment: Text.AlignVCenter
                }

                background: Rectangle {
                    radius: 23
                    gradient: Gradient {
                        GradientStop {
                            position: 0.0
                            color: startBtn.down ? "#e85a7a" : (startBtn.hovered ? "#ff8fad" : "#ff7a9a")
                        }
                        GradientStop {
                            position: 1.0
                            color: startBtn.down ? "#d44868" : (startBtn.hovered ? "#f06e8e" : "#ee6688")
                        }
                    }

                    scale: startBtn.down ? 0.96 : (startBtn.hovered ? 1.03 : 1.0)
                    Behavior on scale {
                        NumberAnimation { duration: 140; easing.type: Easing.OutCubic }
                    }
                }

                onClicked: {
                    if (controller.fileList.length === 0) {
                        msgDialog.show("请先选择要筛选的文件")
                        return
                    }
                    if (controller.keywordList.length === 0) {
                        msgDialog.show("请先添加关键词")
                        return
                    }
                    if (controller.hasPreviousResult())
                        keepResultDialog.open()
                    else
                        controller.startFilter()
                }
            }
        }
    }

    // —— 进度对话框 ——
    Popup {
        id: progressPopup
        width: 340
        height: 168
        modal: true
        focus: true
        closePolicy: Popup.NoAutoClose
        x: Math.round((root.width - width) / 2)
        y: Math.round((root.height - height) / 2)

        background: Rectangle {
            radius: 18
            color: "#fffffff8"
            border.width: 1
            border.color: root.colorBorder
        }

        ColumnLayout {
            anchors.fill: parent
            anchors.margins: 20
            spacing: 16

            Label {
                text: "正在处理文件…"
                font.pixelSize: 16
                font.bold: true
                font.family: "Microsoft YaHei UI"
                color: root.colorInk
                Layout.alignment: Qt.AlignHCenter
            }

            ColumnLayout {
                Layout.fillWidth: true
                spacing: 6

                Rectangle {
                    id: progressTrack
                    Layout.fillWidth: true
                    Layout.preferredHeight: 10
                    radius: 5
                    color: root.colorBlush
                    clip: true

                    Rectangle {
                        height: parent.height
                        radius: parent.radius
                        width: progressTrack.width * root.displayProgress / 100.0
                        color: root.colorRose
                        Behavior on width {
                            NumberAnimation { duration: 180; easing.type: Easing.OutCubic }
                        }
                    }
                }

                Label {
                    Layout.alignment: Qt.AlignRight
                    text: root.displayProgress + "%"
                    font.pixelSize: 12
                    font.family: "Microsoft YaHei UI"
                    color: root.colorMuted
                }
            }

            RoundButton {
                id: cancelBtn
                text: "取消"
                font.pixelSize: 13
                font.family: "Microsoft YaHei UI"
                Layout.preferredWidth: 88
                Layout.preferredHeight: 34
                Layout.alignment: Qt.AlignHCenter
                hoverEnabled: true
                contentItem: Label {
                    text: cancelBtn.text
                    font: cancelBtn.font
                    color: root.colorInk
                    horizontalAlignment: Text.AlignHCenter
                    verticalAlignment: Text.AlignVCenter
                }
                background: Rectangle {
                    radius: 17
                    color: cancelBtn.down ? "#fff5f8"
                           : (cancelBtn.hovered ? "#ffffff" : "#fffffff0")
                    border.width: 1.5
                    border.color: cancelBtn.hovered ? root.colorRose : root.colorBorder
                }
                onClicked: controller.cancel()
            }
        }
    }

    // —— 消息提示框 ——
    Popup {
        id: msgDialog
        width: Math.min(460, root.width - 40)
        height: Math.max(150, msgText.implicitHeight + okBtn.implicitHeight + 72)
        modal: true
        focus: true
        closePolicy: Popup.CloseOnEscape | Popup.CloseOnPressOutside
        x: Math.round((root.width - width) / 2)
        y: Math.round((root.height - height) / 2)

        function show(message) {
            msgText.text = message
            open()
        }

        background: Rectangle {
            radius: 18
            color: "#fffffff8"
            border.width: 1
            border.color: root.colorBorder
        }

        ColumnLayout {
            anchors.fill: parent
            anchors.margins: 20
            spacing: 16

            Label {
                id: msgText
                text: ""
                font.pixelSize: 14
                font.family: "Microsoft YaHei UI"
                color: root.colorInk
                Layout.alignment: Qt.AlignHCenter
                Layout.fillWidth: true
                wrapMode: Text.Wrap
                horizontalAlignment: Text.AlignHCenter
                lineHeight: 1.35
                maximumLineCount: 8
                elide: Text.ElideRight
            }

            RoundButton {
                id: okBtn
                text: "确定"
                font.pixelSize: 13
                font.family: "Microsoft YaHei UI"
                Layout.preferredWidth: 88
                Layout.preferredHeight: 34
                Layout.alignment: Qt.AlignHCenter
                hoverEnabled: true
                contentItem: Label {
                    text: okBtn.text
                    font: okBtn.font
                    color: "white"
                    horizontalAlignment: Text.AlignHCenter
                    verticalAlignment: Text.AlignVCenter
                }
                background: Rectangle {
                    radius: 17
                    color: okBtn.down ? root.colorRoseDeep
                           : (okBtn.hovered ? "#ff8fad" : root.colorRose)
                }
                onClicked: msgDialog.close()
            }
        }
    }

    // —— 软件声明（可切换查看；文本由 C++ 注入）——
    Popup {
        id: noticeDialog
        width: Math.min(720, root.width - 48)
        height: Math.min(480, root.height - 40)
        modal: true
        focus: true
        closePolicy: Popup.CloseOnEscape | Popup.CloseOnPressOutside
        x: Math.round((root.width - width) / 2)
        y: Math.round((root.height - height) / 2)

        property int pageIndex: 0
        readonly property string currentText: pageIndex === 0
                                             ? toRichNotice(opensourceNoticeText)
                                             : qtLicenseText
        readonly property int currentFormat: pageIndex === 0 ? Text.RichText : Text.PlainText

        function toRichNotice(plain) {
            var s = plain + ""
            s = s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")
            s = s.replace(/\n/g, "<br/>")
            s = s.replace(/(https?:\/\/[^\s<]+)/g,
                          "<a href=\"$1\" style=\"color:#e85a7a; text-decoration:underline;\">$1</a>")
            return s
        }

        onOpened: {
            noticeFlick.contentY = 0
        }

        background: Rectangle {
            radius: 18
            color: "#ffe4ec"
            border.width: 1
            border.color: root.colorBorder

            gradient: Gradient {
                orientation: Gradient.Vertical
                GradientStop { position: 0.0; color: "#fff0f4" }
                GradientStop { position: 0.55; color: "#ffe4ec" }
                GradientStop { position: 1.0; color: "#ffd4e2" }
            }
        }

        ColumnLayout {
            anchors.fill: parent
            anchors.margins: 18
            spacing: 12

            Label {
                text: "软件声明"
                font.pixelSize: 16
                font.bold: true
                font.family: "Microsoft YaHei UI"
                color: root.colorInk
                Layout.alignment: Qt.AlignHCenter
            }

            RowLayout {
                Layout.alignment: Qt.AlignHCenter
                spacing: 10

                RoundButton {
                    id: tabNoticeBtn
                    text: "开源软件声明"
                    font.pixelSize: 12
                    font.family: "Microsoft YaHei UI"
                    Layout.preferredWidth: 120
                    Layout.preferredHeight: 32
                    property bool active: noticeDialog.pageIndex === 0
                    hoverEnabled: true
                    contentItem: Label {
                        text: tabNoticeBtn.text
                        font.pixelSize: 12
                        font.family: "Microsoft YaHei UI"
                        color: tabNoticeBtn.active ? "white" : root.colorInk
                        horizontalAlignment: Text.AlignHCenter
                        verticalAlignment: Text.AlignVCenter
                    }
                    background: Rectangle {
                        radius: 16
                        color: tabNoticeBtn.active
                               ? (tabNoticeBtn.down ? root.colorRoseDeep : root.colorRose)
                               : (tabNoticeBtn.hovered ? "#ffffff" : "#fffffff0")
                        border.width: tabNoticeBtn.active ? 0 : 1.5
                        border.color: tabNoticeBtn.hovered ? root.colorRose : root.colorBorder
                    }
                    onClicked: {
                        noticeDialog.pageIndex = 0
                        noticeFlick.contentY = 0
                    }
                }

                RoundButton {
                    id: tabQtBtn
                    text: "Qt 许可全文"
                    font.pixelSize: 12
                    font.family: "Microsoft YaHei UI"
                    Layout.preferredWidth: 120
                    Layout.preferredHeight: 32
                    property bool active: noticeDialog.pageIndex === 1
                    hoverEnabled: true
                    contentItem: Label {
                        text: tabQtBtn.text
                        font.pixelSize: 12
                        font.family: "Microsoft YaHei UI"
                        color: tabQtBtn.active ? "white" : root.colorInk
                        horizontalAlignment: Text.AlignHCenter
                        verticalAlignment: Text.AlignVCenter
                    }
                    background: Rectangle {
                        radius: 16
                        color: tabQtBtn.active
                               ? (tabQtBtn.down ? root.colorRoseDeep : root.colorRose)
                               : (tabQtBtn.hovered ? "#ffffff" : "#fffffff0")
                        border.width: tabQtBtn.active ? 0 : 1.5
                        border.color: tabQtBtn.hovered ? root.colorRose : root.colorBorder
                    }
                    onClicked: {
                        noticeDialog.pageIndex = 1
                        noticeFlick.contentY = 0
                    }
                }
            }

            Rectangle {
                Layout.fillWidth: true
                Layout.fillHeight: true
                radius: 12
                color: "#fffffff0"
                border.width: 1
                border.color: root.colorBorder
                clip: true

                Flickable {
                    id: noticeFlick
                    anchors.fill: parent
                    anchors.margins: 10
                    contentWidth: width
                    contentHeight: noticeBody.implicitHeight
                    clip: true
                    boundsBehavior: Flickable.StopAtBounds
                    flickableDirection: Flickable.VerticalFlick

                    Text {
                        id: noticeBody
                        width: noticeFlick.width
                        text: noticeDialog.currentText
                        wrapMode: Text.Wrap
                        font.pixelSize: 12
                        font.family: "Microsoft YaHei UI"
                        color: root.colorInk
                        textFormat: noticeDialog.currentFormat
                        onLinkActivated: Qt.openUrlExternally(link)
                    }

                    ScrollBar.vertical: ScrollBar {
                        policy: ScrollBar.AsNeeded
                        width: 8
                        padding: 0
                        contentItem: Rectangle {
                            implicitWidth: 6
                            radius: 3
                            color: root.colorRoseSoft
                            opacity: 0.85
                        }
                    }
                }
            }

            RoundButton {
                id: noticeCloseBtn
                text: "关闭"
                font.pixelSize: 13
                font.family: "Microsoft YaHei UI"
                Layout.preferredWidth: 88
                Layout.preferredHeight: 34
                Layout.alignment: Qt.AlignHCenter
                hoverEnabled: true
                contentItem: Label {
                    text: noticeCloseBtn.text
                    font: noticeCloseBtn.font
                    color: "white"
                    horizontalAlignment: Text.AlignHCenter
                    verticalAlignment: Text.AlignVCenter
                }
                background: Rectangle {
                    radius: 17
                    color: noticeCloseBtn.down ? root.colorRoseDeep
                           : (noticeCloseBtn.hovered ? "#ff8fad" : root.colorRose)
                }
                onClicked: noticeDialog.close()
            }
        }
    }

    // —— 清空确认框（确认在左）——
    Popup {
        id: confirmDialog
        width: 360
        height: 150
        modal: true
        focus: true
        closePolicy: Popup.CloseOnEscape | Popup.CloseOnPressOutside
        x: Math.round((root.width - width) / 2)
        y: Math.round((root.height - height) / 2)

        property var onConfirm: null

        function ask(message, callback) {
            confirmText.text = message
            onConfirm = callback
            open()
        }

        background: Rectangle {
            radius: 18
            color: "#fffffff8"
            border.width: 1
            border.color: root.colorBorder
        }

        ColumnLayout {
            anchors.fill: parent
            anchors.margins: 20
            spacing: 18

            Label {
                id: confirmText
                text: ""
                font.pixelSize: 14
                font.family: "Microsoft YaHei UI"
                color: root.colorInk
                Layout.alignment: Qt.AlignHCenter
                Layout.fillWidth: true
                wrapMode: Text.Wrap
                horizontalAlignment: Text.AlignHCenter
            }

            RowLayout {
                Layout.alignment: Qt.AlignHCenter
                spacing: 16

                RoundButton {
                    id: confirmYesBtn
                    text: "确认"
                    font.pixelSize: 13
                    font.family: "Microsoft YaHei UI"
                    Layout.preferredWidth: 88
                    Layout.preferredHeight: 34
                    hoverEnabled: true
                    contentItem: Label {
                        text: confirmYesBtn.text
                        font: confirmYesBtn.font
                        color: "white"
                        horizontalAlignment: Text.AlignHCenter
                        verticalAlignment: Text.AlignVCenter
                    }
                    background: Rectangle {
                        radius: 17
                        color: confirmYesBtn.down ? root.colorRoseDeep
                               : (confirmYesBtn.hovered ? "#ff8fad" : root.colorRose)
                    }
                    onClicked: {
                        var cb = confirmDialog.onConfirm
                        confirmDialog.onConfirm = null
                        confirmDialog.close()
                        if (cb)
                            cb()
                    }
                }

                RoundButton {
                    id: confirmNoBtn
                    text: "取消"
                    font.pixelSize: 13
                    font.family: "Microsoft YaHei UI"
                    Layout.preferredWidth: 88
                    Layout.preferredHeight: 34
                    hoverEnabled: true
                    contentItem: Label {
                        text: confirmNoBtn.text
                        font: confirmNoBtn.font
                        color: root.colorInk
                        horizontalAlignment: Text.AlignHCenter
                        verticalAlignment: Text.AlignVCenter
                    }
                    background: Rectangle {
                        radius: 17
                        color: confirmNoBtn.down ? "#fff5f8"
                               : (confirmNoBtn.hovered ? "#ffffff" : "#fffffff0")
                        border.width: 1.5
                        border.color: confirmNoBtn.hovered ? root.colorRose : root.colorBorder
                    }
                    onClicked: {
                        confirmDialog.onConfirm = null
                        confirmDialog.close()
                    }
                }
            }
        }
    }

    // —— 保留上次结果并改名 ——
    Popup {
        id: keepResultDialog
        width: 420
        height: 220
        modal: true
        focus: true
        closePolicy: Popup.CloseOnEscape
        x: Math.round((root.width - width) / 2)
        y: Math.round((root.height - height) / 2)

        onOpened: {
            var current = controller.currentResultFileName()
            var stem = current.replace(/\.xlsx$/i, "")
            keepNameInput.text = stem + "_" + Qt.formatDateTime(new Date(), "yyyyMMdd_HHmmss") + ".xlsx"
            keepNameInput.forceActiveFocus()
            // 光标放在 .xlsx 前面，不默认全选
            keepNameInput.cursorPosition = Math.max(0, keepNameInput.text.length - 5)
        }

        background: Rectangle {
            radius: 18
            color: "#fffffff8"
            border.width: 1
            border.color: root.colorBorder
        }

        ColumnLayout {
            anchors.fill: parent
            anchors.margins: 20
            spacing: 12

            Label {
                text: "检测到上一次筛选结果，是否保留？"
                font.pixelSize: 14
                font.bold: true
                font.family: "Microsoft YaHei UI"
                color: root.colorInk
                Layout.fillWidth: true
                wrapMode: Text.Wrap
                horizontalAlignment: Text.AlignHCenter
            }

            Label {
                text: "确认后将改名保存到桌面，再开始新的筛选"
                font.pixelSize: 12
                font.family: "Microsoft YaHei UI"
                color: root.colorMuted
                Layout.fillWidth: true
                horizontalAlignment: Text.AlignHCenter
            }

            TextField {
                id: keepNameInput
                Layout.fillWidth: true
                Layout.preferredHeight: 38
                font.pixelSize: 13
                font.family: "Microsoft YaHei UI"
                color: root.colorInk
                placeholderText: "输入新文件名"
                placeholderTextColor: "#c090a0"
                selectByMouse: true
                selectedTextColor: root.colorInk
                selectionColor: "#b3d9ff"
                palette.highlight: "#b3d9ff"
                palette.highlightedText: root.colorInk
                leftPadding: 12
                rightPadding: 12
                background: Rectangle {
                    radius: 12
                    color: root.colorBlush
                    border.width: 1.5
                    border.color: parent.activeFocus ? root.colorRose : root.colorBorder
                }
                onAccepted: keepConfirmBtn.clicked()
                Component.onCompleted: {
                    if (contentItem && contentItem.selectionColor !== undefined)
                        contentItem.selectionColor = "#b3d9ff"
                    if (contentItem && contentItem.selectedTextColor !== undefined)
                        contentItem.selectedTextColor = root.colorInk
                }
            }

            RowLayout {
                Layout.alignment: Qt.AlignHCenter
                spacing: 12

                RoundButton {
                    id: keepConfirmBtn
                    text: "确认保留"
                    font.pixelSize: 13
                    font.family: "Microsoft YaHei UI"
                    Layout.preferredWidth: 100
                    Layout.preferredHeight: 34
                    hoverEnabled: true
                    contentItem: Label {
                        text: keepConfirmBtn.text
                        font: keepConfirmBtn.font
                        color: "white"
                        horizontalAlignment: Text.AlignHCenter
                        verticalAlignment: Text.AlignVCenter
                    }
                    background: Rectangle {
                        radius: 17
                        color: keepConfirmBtn.down ? root.colorRoseDeep
                               : (keepConfirmBtn.hovered ? "#ff8fad" : root.colorRose)
                    }
                    onClicked: {
                        if (keepNameInput.text.trim().length === 0) {
                            msgDialog.show("请输入文件名")
                            return
                        }
                        if (!controller.renamePreviousResult(keepNameInput.text)) {
                            keepResultDialog.close()
                            msgDialog.show("改名失败，请换一个文件名或关闭已打开的结果文件")
                            return
                        }
                        keepResultDialog.close()
                        controller.startFilter()
                    }
                }

                RoundButton {
                    id: keepOverwriteBtn
                    text: "不保留"
                    font.pixelSize: 13
                    font.family: "Microsoft YaHei UI"
                    Layout.preferredWidth: 88
                    Layout.preferredHeight: 34
                    hoverEnabled: true
                    contentItem: Label {
                        text: keepOverwriteBtn.text
                        font: keepOverwriteBtn.font
                        color: root.colorInk
                        horizontalAlignment: Text.AlignHCenter
                        verticalAlignment: Text.AlignVCenter
                    }
                    background: Rectangle {
                        radius: 17
                        color: keepOverwriteBtn.down ? "#fff5f8"
                               : (keepOverwriteBtn.hovered ? "#ffffff" : "#fffffff0")
                        border.width: 1.5
                        border.color: keepOverwriteBtn.hovered ? root.colorRose : root.colorBorder
                    }
                    onClicked: {
                        keepResultDialog.close()
                        controller.startFilter()
                    }
                }

                RoundButton {
                    id: keepCancelBtn
                    text: "取消"
                    font.pixelSize: 13
                    font.family: "Microsoft YaHei UI"
                    Layout.preferredWidth: 72
                    Layout.preferredHeight: 34
                    hoverEnabled: true
                    contentItem: Label {
                        text: keepCancelBtn.text
                        font: keepCancelBtn.font
                        color: root.colorInk
                        horizontalAlignment: Text.AlignHCenter
                        verticalAlignment: Text.AlignVCenter
                    }
                    background: Rectangle {
                        radius: 17
                        color: keepCancelBtn.down ? "#fff5f8"
                               : (keepCancelBtn.hovered ? "#ffffff" : "#fffffff0")
                        border.width: 1.5
                        border.color: keepCancelBtn.hovered ? root.colorRose : root.colorBorder
                    }
                    onClicked: keepResultDialog.close()
                }
            }
        }
    }
}

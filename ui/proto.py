# -*- coding: utf-8 -*-

################################################################################
## Form generated from reading UI file 'proto.ui'
##
## Created by: Qt User Interface Compiler version 6.10.1
##
## WARNING! All changes made in this file will be lost when recompiling UI file!
################################################################################

from PySide6.QtCore import (QCoreApplication, QDate, QDateTime, QLocale,
    QMetaObject, QObject, QPoint, QRect,
    QSize, QTime, QUrl, Qt)
from PySide6.QtGui import (QAction, QBrush, QColor, QConicalGradient,
    QCursor, QFont, QFontDatabase, QGradient,
    QIcon, QImage, QKeySequence, QLinearGradient,
    QPainter, QPalette, QPixmap, QRadialGradient,
    QTransform)
from PySide6.QtWidgets import (QApplication, QComboBox, QHBoxLayout, QHeaderView,
    QLabel, QLayout, QLineEdit, QListView,
    QMainWindow, QMenuBar, QPlainTextEdit, QPushButton,
    QSizePolicy, QSpacerItem, QStatusBar, QTabWidget,
    QTableView, QVBoxLayout, QWidget)

class Ui_MainWindow(object):
    def setupUi(self, MainWindow):
        if not MainWindow.objectName():
            MainWindow.setObjectName(u"MainWindow")
        MainWindow.resize(970, 596)
        self.addCustomer = QAction(MainWindow)
        self.addCustomer.setObjectName(u"addCustomer")
        self.editCustomer = QAction(MainWindow)
        self.editCustomer.setObjectName(u"editCustomer")
        self.removeCustomer = QAction(MainWindow)
        self.removeCustomer.setObjectName(u"removeCustomer")
        self.centralwidget = QWidget(MainWindow)
        self.centralwidget.setObjectName(u"centralwidget")
        self.TabWidget = QTabWidget(self.centralwidget)
        self.TabWidget.setObjectName(u"TabWidget")
        self.TabWidget.setGeometry(QRect(0, 0, 971, 541))
        self.CustomerTab = QWidget()
        self.CustomerTab.setObjectName(u"CustomerTab")
        self.horizontalLayoutWidget = QWidget(self.CustomerTab)
        self.horizontalLayoutWidget.setObjectName(u"horizontalLayoutWidget")
        self.horizontalLayoutWidget.setGeometry(QRect(0, 0, 961, 61))
        self.horizontalLayout_4 = QHBoxLayout(self.horizontalLayoutWidget)
        self.horizontalLayout_4.setObjectName(u"horizontalLayout_4")
        self.horizontalLayout_4.setContentsMargins(0, 0, 0, 0)
        self.SearchCustomer = QLineEdit(self.horizontalLayoutWidget)
        self.SearchCustomer.setObjectName(u"SearchCustomer")

        self.horizontalLayout_4.addWidget(self.SearchCustomer)

        self.SearchButton = QPushButton(self.horizontalLayoutWidget)
        self.SearchButton.setObjectName(u"SearchButton")

        self.horizontalLayout_4.addWidget(self.SearchButton)

        self.verticalLayoutWidget = QWidget(self.CustomerTab)
        self.verticalLayoutWidget.setObjectName(u"verticalLayoutWidget")
        self.verticalLayoutWidget.setGeometry(QRect(0, 60, 961, 451))
        self.verticalLayout = QVBoxLayout(self.verticalLayoutWidget)
        self.verticalLayout.setObjectName(u"verticalLayout")
        self.verticalLayout.setContentsMargins(0, 0, 0, 0)
        self.verticalLayout_8 = QVBoxLayout()
        self.verticalLayout_8.setObjectName(u"verticalLayout_8")
        self.CustomerList = QTableView(self.verticalLayoutWidget)
        self.CustomerList.setObjectName(u"CustomerList")

        self.verticalLayout_8.addWidget(self.CustomerList)


        self.verticalLayout.addLayout(self.verticalLayout_8)

        self.horizontalLayout_6 = QHBoxLayout()
        self.horizontalLayout_6.setObjectName(u"horizontalLayout_6")
        self.horizontalSpacer = QSpacerItem(40, 20, QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Minimum)

        self.horizontalLayout_6.addItem(self.horizontalSpacer)

        self.saveButton = QPushButton(self.verticalLayoutWidget)
        self.saveButton.setObjectName(u"saveButton")

        self.horizontalLayout_6.addWidget(self.saveButton)


        self.verticalLayout.addLayout(self.horizontalLayout_6)

        self.TabWidget.addTab(self.CustomerTab, "")
        self.MoodAndTimeTab = QWidget()
        self.MoodAndTimeTab.setObjectName(u"MoodAndTimeTab")
        self.horizontalLayoutWidget_2 = QWidget(self.MoodAndTimeTab)
        self.horizontalLayoutWidget_2.setObjectName(u"horizontalLayoutWidget_2")
        self.horizontalLayoutWidget_2.setGeometry(QRect(-1, 9, 961, 51))
        self.horizontalLayout = QHBoxLayout(self.horizontalLayoutWidget_2)
        self.horizontalLayout.setObjectName(u"horizontalLayout")
        self.horizontalLayout.setContentsMargins(0, 0, 0, 0)
        self.customerDropdown = QComboBox(self.horizontalLayoutWidget_2)
        self.customerDropdown.setObjectName(u"customerDropdown")

        self.horizontalLayout.addWidget(self.customerDropdown)

        self.verticalLayoutWidget_2 = QWidget(self.MoodAndTimeTab)
        self.verticalLayoutWidget_2.setObjectName(u"verticalLayoutWidget_2")
        self.verticalLayoutWidget_2.setGeometry(QRect(0, 60, 961, 451))
        self.verticalLayout_2 = QVBoxLayout(self.verticalLayoutWidget_2)
        self.verticalLayout_2.setObjectName(u"verticalLayout_2")
        self.verticalLayout_2.setContentsMargins(0, 0, 0, 0)
        self.moodAndTimeList = QTableView(self.verticalLayoutWidget_2)
        self.moodAndTimeList.setObjectName(u"moodAndTimeList")

        self.verticalLayout_2.addWidget(self.moodAndTimeList)

        self.horizontalLayout_5 = QHBoxLayout()
        self.horizontalLayout_5.setObjectName(u"horizontalLayout_5")

        self.verticalLayout_2.addLayout(self.horizontalLayout_5)

        self.saveMoodTimeButton = QPushButton(self.verticalLayoutWidget_2)
        self.saveMoodTimeButton.setObjectName(u"saveMoodTimeButton")

        self.verticalLayout_2.addWidget(self.saveMoodTimeButton)

        self.TabWidget.addTab(self.MoodAndTimeTab, "")
        self.PlaylistTab = QWidget()
        self.PlaylistTab.setObjectName(u"PlaylistTab")
        self.horizontalLayoutWidget_3 = QWidget(self.PlaylistTab)
        self.horizontalLayoutWidget_3.setObjectName(u"horizontalLayoutWidget_3")
        self.horizontalLayoutWidget_3.setGeometry(QRect(0, 0, 961, 51))
        self.horizontalLayout_2 = QHBoxLayout(self.horizontalLayoutWidget_3)
        self.horizontalLayout_2.setObjectName(u"horizontalLayout_2")
        self.horizontalLayout_2.setContentsMargins(0, 0, 0, 0)
        self.plTabCustomerDropdown = QComboBox(self.horizontalLayoutWidget_3)
        self.plTabCustomerDropdown.setObjectName(u"plTabCustomerDropdown")

        self.horizontalLayout_2.addWidget(self.plTabCustomerDropdown)

        self.horizontalLayoutWidget_5 = QWidget(self.PlaylistTab)
        self.horizontalLayoutWidget_5.setObjectName(u"horizontalLayoutWidget_5")
        self.horizontalLayoutWidget_5.setGeometry(QRect(0, 50, 961, 461))
        self.horizontalLayout_3 = QHBoxLayout(self.horizontalLayoutWidget_5)
        self.horizontalLayout_3.setObjectName(u"horizontalLayout_3")
        self.horizontalLayout_3.setContentsMargins(0, 0, 0, 0)
        self.customerPlaylistTable = QTableView(self.horizontalLayoutWidget_5)
        self.customerPlaylistTable.setObjectName(u"customerPlaylistTable")

        self.horizontalLayout_3.addWidget(self.customerPlaylistTable)

        self.verticalLayout_3 = QVBoxLayout()
        self.verticalLayout_3.setSpacing(3)
        self.verticalLayout_3.setObjectName(u"verticalLayout_3")
        self.verticalSpacer = QSpacerItem(20, 40, QSizePolicy.Policy.Minimum, QSizePolicy.Policy.Expanding)

        self.verticalLayout_3.addItem(self.verticalSpacer)

        self.insertPlIntoCustomerButton = QPushButton(self.horizontalLayoutWidget_5)
        self.insertPlIntoCustomerButton.setObjectName(u"insertPlIntoCustomerButton")

        self.verticalLayout_3.addWidget(self.insertPlIntoCustomerButton)

        self.savePlIntoYTMusicButton = QPushButton(self.horizontalLayoutWidget_5)
        self.savePlIntoYTMusicButton.setObjectName(u"savePlIntoYTMusicButton")

        self.verticalLayout_3.addWidget(self.savePlIntoYTMusicButton)

        self.saveEditedPlIntoCustomerButton = QPushButton(self.horizontalLayoutWidget_5)
        self.saveEditedPlIntoCustomerButton.setObjectName(u"saveEditedPlIntoCustomerButton")

        self.verticalLayout_3.addWidget(self.saveEditedPlIntoCustomerButton)

        self.CopyPlaylistToTextButton = QPushButton(self.horizontalLayoutWidget_5)
        self.CopyPlaylistToTextButton.setObjectName(u"CopyPlaylistToTextButton")

        self.verticalLayout_3.addWidget(self.CopyPlaylistToTextButton)

        self.verticalSpacer_2 = QSpacerItem(20, 40, QSizePolicy.Policy.Minimum, QSizePolicy.Policy.Expanding)

        self.verticalLayout_3.addItem(self.verticalSpacer_2)


        self.horizontalLayout_3.addLayout(self.verticalLayout_3)

        self.TabWidget.addTab(self.PlaylistTab, "")
        self.SongDataTab = QWidget()
        self.SongDataTab.setObjectName(u"SongDataTab")
        self.horizontalLayoutWidget_4 = QWidget(self.SongDataTab)
        self.horizontalLayoutWidget_4.setObjectName(u"horizontalLayoutWidget_4")
        self.horizontalLayoutWidget_4.setGeometry(QRect(0, 10, 961, 51))
        self.horizontalLayout_8 = QHBoxLayout(self.horizontalLayoutWidget_4)
        self.horizontalLayout_8.setObjectName(u"horizontalLayout_8")
        self.horizontalLayout_8.setContentsMargins(0, 0, 0, 0)
        self.dataDropdown = QComboBox(self.horizontalLayoutWidget_4)
        self.dataDropdown.setObjectName(u"dataDropdown")

        self.horizontalLayout_8.addWidget(self.dataDropdown)

        self.verticalLayoutWidget_3 = QWidget(self.SongDataTab)
        self.verticalLayoutWidget_3.setObjectName(u"verticalLayoutWidget_3")
        self.verticalLayoutWidget_3.setGeometry(QRect(-1, 59, 961, 431))
        self.verticalLayout_4 = QVBoxLayout(self.verticalLayoutWidget_3)
        self.verticalLayout_4.setObjectName(u"verticalLayout_4")
        self.verticalLayout_4.setContentsMargins(0, 0, 0, 0)
        self.tableView = QTableView(self.verticalLayoutWidget_3)
        self.tableView.setObjectName(u"tableView")

        self.verticalLayout_4.addWidget(self.tableView)

        self.horizontalLayout_9 = QHBoxLayout()
        self.horizontalLayout_9.setObjectName(u"horizontalLayout_9")
        self.horizontalSpacer_2 = QSpacerItem(40, 20, QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Minimum)

        self.horizontalLayout_9.addItem(self.horizontalSpacer_2)

        self.importXlsxButton = QPushButton(self.verticalLayoutWidget_3)
        self.importXlsxButton.setObjectName(u"importXlsxButton")

        self.horizontalLayout_9.addWidget(self.importXlsxButton)

        self.saveSongdataButton = QPushButton(self.verticalLayoutWidget_3)
        self.saveSongdataButton.setObjectName(u"saveSongdataButton")

        self.horizontalLayout_9.addWidget(self.saveSongdataButton)


        self.verticalLayout_4.addLayout(self.horizontalLayout_9)

        self.TabWidget.addTab(self.SongDataTab, "")
        self.AIPlaylistTab = QWidget()
        self.AIPlaylistTab.setObjectName(u"AIPlaylistTab")
        self.horizontalLayoutWidget_6 = QWidget(self.AIPlaylistTab)
        self.horizontalLayoutWidget_6.setObjectName(u"horizontalLayoutWidget_6")
        self.horizontalLayoutWidget_6.setGeometry(QRect(-1, -1, 961, 511))
        self.horizontalLayout_7 = QHBoxLayout(self.horizontalLayoutWidget_6)
        self.horizontalLayout_7.setObjectName(u"horizontalLayout_7")
        self.horizontalLayout_7.setContentsMargins(0, 0, 0, 0)
        self.verticalLayout_5 = QVBoxLayout()
        self.verticalLayout_5.setObjectName(u"verticalLayout_5")
        self.aiPlaylistDropdown = QComboBox(self.horizontalLayoutWidget_6)
        self.aiPlaylistDropdown.setObjectName(u"aiPlaylistDropdown")

        self.verticalLayout_5.addWidget(self.aiPlaylistDropdown)

        self.aiPlaylistNameEdit = QLineEdit(self.horizontalLayoutWidget_6)
        self.aiPlaylistNameEdit.setObjectName(u"aiPlaylistNameEdit")

        self.verticalLayout_5.addWidget(self.aiPlaylistNameEdit)

        self.AIPlaylistTable = QTableView(self.horizontalLayoutWidget_6)
        self.AIPlaylistTable.setObjectName(u"AIPlaylistTable")

        self.verticalLayout_5.addWidget(self.AIPlaylistTable)

        self.horizontalLayout_13 = QHBoxLayout()
        self.horizontalLayout_13.setObjectName(u"horizontalLayout_13")
        self.horizontalSpacer_3 = QSpacerItem(40, 20, QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Minimum)

        self.horizontalLayout_13.addItem(self.horizontalSpacer_3)

        self.addNewAIPlaylistButton = QPushButton(self.horizontalLayoutWidget_6)
        self.addNewAIPlaylistButton.setObjectName(u"addNewAIPlaylistButton")

        self.horizontalLayout_13.addWidget(self.addNewAIPlaylistButton)

        self.aiPlaylistSaveButton = QPushButton(self.horizontalLayoutWidget_6)
        self.aiPlaylistSaveButton.setObjectName(u"aiPlaylistSaveButton")

        self.horizontalLayout_13.addWidget(self.aiPlaylistSaveButton)


        self.verticalLayout_5.addLayout(self.horizontalLayout_13)


        self.horizontalLayout_7.addLayout(self.verticalLayout_5)

        self.verticalLayout_6 = QVBoxLayout()
        self.verticalLayout_6.setObjectName(u"verticalLayout_6")
        self.AIPlaylistPutTable = QTableView(self.horizontalLayoutWidget_6)
        self.AIPlaylistPutTable.setObjectName(u"AIPlaylistPutTable")

        self.verticalLayout_6.addWidget(self.AIPlaylistPutTable)

        self.PutAIPlaylistButton = QPushButton(self.horizontalLayoutWidget_6)
        self.PutAIPlaylistButton.setObjectName(u"PutAIPlaylistButton")

        self.verticalLayout_6.addWidget(self.PutAIPlaylistButton)


        self.horizontalLayout_7.addLayout(self.verticalLayout_6)

        self.TabWidget.addTab(self.AIPlaylistTab, "")
        self.PromotedSongTab = QWidget()
        self.PromotedSongTab.setObjectName(u"PromotedSongTab")
        self.tabWidget = QTabWidget(self.PromotedSongTab)
        self.tabWidget.setObjectName(u"tabWidget")
        self.tabWidget.setGeometry(QRect(-4, -1, 971, 521))
        self.ManagePromotedSongTab = QWidget()
        self.ManagePromotedSongTab.setObjectName(u"ManagePromotedSongTab")
        self.verticalLayoutWidget_6 = QWidget(self.ManagePromotedSongTab)
        self.verticalLayoutWidget_6.setObjectName(u"verticalLayoutWidget_6")
        self.verticalLayoutWidget_6.setGeometry(QRect(0, 50, 961, 431))
        self.verticalLayout_7 = QVBoxLayout(self.verticalLayoutWidget_6)
        self.verticalLayout_7.setObjectName(u"verticalLayout_7")
        self.verticalLayout_7.setContentsMargins(0, 0, 0, 0)
        self.managePromotedMetaTable = QTableView(self.verticalLayoutWidget_6)
        self.managePromotedMetaTable.setObjectName(u"managePromotedMetaTable")

        self.verticalLayout_7.addWidget(self.managePromotedMetaTable)

        self.managePromotedCustomerTable = QTableView(self.verticalLayoutWidget_6)
        self.managePromotedCustomerTable.setObjectName(u"managePromotedCustomerTable")

        self.verticalLayout_7.addWidget(self.managePromotedCustomerTable)

        self.horizontalLayout_15 = QHBoxLayout()
        self.horizontalLayout_15.setObjectName(u"horizontalLayout_15")
        self.horizontalSpacer_4 = QSpacerItem(40, 20, QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Minimum)

        self.horizontalLayout_15.addItem(self.horizontalSpacer_4)

        self.managePromotedAddSongButton = QPushButton(self.verticalLayoutWidget_6)
        self.managePromotedAddSongButton.setObjectName(u"managePromotedAddSongButton")

        self.horizontalLayout_15.addWidget(self.managePromotedAddSongButton)

        self.managePromotedDeleteSongButton = QPushButton(self.verticalLayoutWidget_6)
        self.managePromotedDeleteSongButton.setObjectName(u"managePromotedDeleteSongButton")

        self.horizontalLayout_15.addWidget(self.managePromotedDeleteSongButton)

        self.manageImportXlsxButton = QPushButton(self.verticalLayoutWidget_6)
        self.manageImportXlsxButton.setObjectName(u"manageImportXlsxButton")

        self.horizontalLayout_15.addWidget(self.manageImportXlsxButton)

        self.manageExportXlsxButton = QPushButton(self.verticalLayoutWidget_6)
        self.manageExportXlsxButton.setObjectName(u"manageExportXlsxButton")

        self.horizontalLayout_15.addWidget(self.manageExportXlsxButton)

        self.manageSaveSongdataButton = QPushButton(self.verticalLayoutWidget_6)
        self.manageSaveSongdataButton.setObjectName(u"manageSaveSongdataButton")

        self.horizontalLayout_15.addWidget(self.manageSaveSongdataButton)


        self.verticalLayout_7.addLayout(self.horizontalLayout_15)

        self.verticalLayout_7.setStretch(0, 2)
        self.verticalLayout_7.setStretch(1, 8)
        self.verticalLayout_7.setStretch(2, 1)
        self.horizontalLayoutWidget_9 = QWidget(self.ManagePromotedSongTab)
        self.horizontalLayoutWidget_9.setObjectName(u"horizontalLayoutWidget_9")
        self.horizontalLayoutWidget_9.setGeometry(QRect(1, 1, 961, 51))
        self.horizontalLayout_16 = QHBoxLayout(self.horizontalLayoutWidget_9)
        self.horizontalLayout_16.setObjectName(u"horizontalLayout_16")
        self.horizontalLayout_16.setContentsMargins(0, 0, 0, 0)
        self.ManagePromotedSongDropdown = QComboBox(self.horizontalLayoutWidget_9)
        self.ManagePromotedSongDropdown.setObjectName(u"ManagePromotedSongDropdown")

        self.horizontalLayout_16.addWidget(self.ManagePromotedSongDropdown)

        self.tabWidget.addTab(self.ManagePromotedSongTab, "")
        self.AddPromotedSongTab = QWidget()
        self.AddPromotedSongTab.setObjectName(u"AddPromotedSongTab")
        self.layoutWidget = QWidget(self.AddPromotedSongTab)
        self.layoutWidget.setObjectName(u"layoutWidget")
        self.layoutWidget.setGeometry(QRect(0, 0, 961, 451))
        self.verticalLayout_9 = QVBoxLayout(self.layoutWidget)
        self.verticalLayout_9.setObjectName(u"verticalLayout_9")
        self.verticalLayout_9.setContentsMargins(0, 0, 0, 0)
        self.insertPromotedList = QTableView(self.layoutWidget)
        self.insertPromotedList.setObjectName(u"insertPromotedList")

        self.verticalLayout_9.addWidget(self.insertPromotedList)

        self.layoutWidget_2 = QWidget(self.AddPromotedSongTab)
        self.layoutWidget_2.setObjectName(u"layoutWidget_2")
        self.layoutWidget_2.setGeometry(QRect(0, 450, 961, 31))
        self.horizontalLayout_10 = QHBoxLayout(self.layoutWidget_2)
        self.horizontalLayout_10.setObjectName(u"horizontalLayout_10")
        self.horizontalLayout_10.setContentsMargins(0, 0, 0, 0)
        self.horizontalSpacer_5 = QSpacerItem(40, 20, QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Minimum)

        self.horizontalLayout_10.addItem(self.horizontalSpacer_5)

        self.insertPromotedIntoListButton = QPushButton(self.layoutWidget_2)
        self.insertPromotedIntoListButton.setObjectName(u"insertPromotedIntoListButton")

        self.horizontalLayout_10.addWidget(self.insertPromotedIntoListButton)

        self.tabWidget.addTab(self.AddPromotedSongTab, "")
        self.FindSongTab = QWidget()
        self.FindSongTab.setObjectName(u"FindSongTab")
        self.horizontalLayoutWidget_7 = QWidget(self.FindSongTab)
        self.horizontalLayoutWidget_7.setObjectName(u"horizontalLayoutWidget_7")
        self.horizontalLayoutWidget_7.setGeometry(QRect(-1, -1, 961, 491))
        self.horizontalLayout_11 = QHBoxLayout(self.horizontalLayoutWidget_7)
        self.horizontalLayout_11.setObjectName(u"horizontalLayout_11")
        self.horizontalLayout_11.setContentsMargins(0, 0, 0, 0)
        self.verticalLayout_10 = QVBoxLayout()
        self.verticalLayout_10.setObjectName(u"verticalLayout_10")
        self.verticalLayout_10.setSizeConstraint(QLayout.SizeConstraint.SetDefaultConstraint)
        self.findWhereSongUsedReqList = QListView(self.horizontalLayoutWidget_7)
        self.findWhereSongUsedReqList.setObjectName(u"findWhereSongUsedReqList")

        self.verticalLayout_10.addWidget(self.findWhereSongUsedReqList)

        self.findWhereSongUsedButton = QPushButton(self.horizontalLayoutWidget_7)
        self.findWhereSongUsedButton.setObjectName(u"findWhereSongUsedButton")

        self.verticalLayout_10.addWidget(self.findWhereSongUsedButton)


        self.horizontalLayout_11.addLayout(self.verticalLayout_10)

        self.findWhereSongUsedResultList = QListView(self.horizontalLayoutWidget_7)
        self.findWhereSongUsedResultList.setObjectName(u"findWhereSongUsedResultList")

        self.horizontalLayout_11.addWidget(self.findWhereSongUsedResultList)

        self.horizontalLayout_11.setStretch(0, 3)
        self.horizontalLayout_11.setStretch(1, 7)
        self.tabWidget.addTab(self.FindSongTab, "")
        self.PromotedSongResultTab = QWidget()
        self.PromotedSongResultTab.setObjectName(u"PromotedSongResultTab")
        self.horizontalLayoutWidget_8 = QWidget(self.PromotedSongResultTab)
        self.horizontalLayoutWidget_8.setObjectName(u"horizontalLayoutWidget_8")
        self.horizontalLayoutWidget_8.setGeometry(QRect(0, 0, 961, 491))
        self.horizontalLayout_12 = QHBoxLayout(self.horizontalLayoutWidget_8)
        self.horizontalLayout_12.setObjectName(u"horizontalLayout_12")
        self.horizontalLayout_12.setContentsMargins(0, 0, 0, 0)
        self.verticalLayout_12 = QVBoxLayout()
        self.verticalLayout_12.setObjectName(u"verticalLayout_12")
        self.verticalLayout_12.setSizeConstraint(QLayout.SizeConstraint.SetDefaultConstraint)
        self.promotedSongResultReqMetaList = QTableView(self.horizontalLayoutWidget_8)
        self.promotedSongResultReqMetaList.setObjectName(u"promotedSongResultReqMetaList")

        self.verticalLayout_12.addWidget(self.promotedSongResultReqMetaList)

        self.promotedSongResultReqList = QListView(self.horizontalLayoutWidget_8)
        self.promotedSongResultReqList.setObjectName(u"promotedSongResultReqList")

        self.verticalLayout_12.addWidget(self.promotedSongResultReqList)

        self.promotedSongResultButton = QPushButton(self.horizontalLayoutWidget_8)
        self.promotedSongResultButton.setObjectName(u"promotedSongResultButton")

        self.verticalLayout_12.addWidget(self.promotedSongResultButton)

        self.verticalLayout_12.setStretch(0, 2)
        self.verticalLayout_12.setStretch(1, 7)
        self.verticalLayout_12.setStretch(2, 1)

        self.horizontalLayout_12.addLayout(self.verticalLayout_12)

        self.verticalLayout_13 = QVBoxLayout()
        self.verticalLayout_13.setObjectName(u"verticalLayout_13")
        self.promotedSongResultList = QListView(self.horizontalLayoutWidget_8)
        self.promotedSongResultList.setObjectName(u"promotedSongResultList")

        self.verticalLayout_13.addWidget(self.promotedSongResultList)

        self.copyPromotedSongResultButton = QPushButton(self.horizontalLayoutWidget_8)
        self.copyPromotedSongResultButton.setObjectName(u"copyPromotedSongResultButton")

        self.verticalLayout_13.addWidget(self.copyPromotedSongResultButton)


        self.horizontalLayout_12.addLayout(self.verticalLayout_13)

        self.tabWidget.addTab(self.PromotedSongResultTab, "")
        self.TabWidget.addTab(self.PromotedSongTab, "")
        self.YoutubeMusicTab = QWidget()
        self.YoutubeMusicTab.setObjectName(u"YoutubeMusicTab")
        self.verticalLayoutWidget_4 = QWidget(self.YoutubeMusicTab)
        self.verticalLayoutWidget_4.setObjectName(u"verticalLayoutWidget_4")
        self.verticalLayoutWidget_4.setGeometry(QRect(0, 0, 961, 511))
        self.verticalLayout_14 = QVBoxLayout(self.verticalLayoutWidget_4)
        self.verticalLayout_14.setObjectName(u"verticalLayout_14")
        self.verticalLayout_14.setContentsMargins(0, 0, 0, 0)
        self.label_3 = QLabel(self.verticalLayoutWidget_4)
        self.label_3.setObjectName(u"label_3")

        self.verticalLayout_14.addWidget(self.label_3)

        self.ytMusicApiStatus = QLabel(self.verticalLayoutWidget_4)
        self.ytMusicApiStatus.setObjectName(u"ytMusicApiStatus")

        self.verticalLayout_14.addWidget(self.ytMusicApiStatus)

        self.ytMusicApiConnectButton = QPushButton(self.verticalLayoutWidget_4)
        self.ytMusicApiConnectButton.setObjectName(u"ytMusicApiConnectButton")

        self.verticalLayout_14.addWidget(self.ytMusicApiConnectButton)

        self.ytMusicCreateBrowserJsonButton = QPushButton(self.verticalLayoutWidget_4)
        self.ytMusicCreateBrowserJsonButton.setObjectName(u"ytMusicCreateBrowserJsonButton")

        self.verticalLayout_14.addWidget(self.ytMusicCreateBrowserJsonButton)

        self.horizontalLayout_14 = QHBoxLayout()
        self.horizontalLayout_14.setObjectName(u"horizontalLayout_14")
        self.verticalLayout_11 = QVBoxLayout()
        self.verticalLayout_11.setObjectName(u"verticalLayout_11")
        self.verticalLayout_11.setSizeConstraint(QLayout.SizeConstraint.SetDefaultConstraint)
        self.label = QLabel(self.verticalLayoutWidget_4)
        self.label.setObjectName(u"label")

        self.verticalLayout_11.addWidget(self.label)

        self.ytMusicPlaylistReqList = QListView(self.verticalLayoutWidget_4)
        self.ytMusicPlaylistReqList.setObjectName(u"ytMusicPlaylistReqList")

        self.verticalLayout_11.addWidget(self.ytMusicPlaylistReqList)

        self.ytMusicPlaylistButton = QPushButton(self.verticalLayoutWidget_4)
        self.ytMusicPlaylistButton.setObjectName(u"ytMusicPlaylistButton")

        self.verticalLayout_11.addWidget(self.ytMusicPlaylistButton)


        self.horizontalLayout_14.addLayout(self.verticalLayout_11)

        self.ytMusicPlaylistLog = QPlainTextEdit(self.verticalLayoutWidget_4)
        self.ytMusicPlaylistLog.setObjectName(u"ytMusicPlaylistLog")

        self.horizontalLayout_14.addWidget(self.ytMusicPlaylistLog)

        self.horizontalLayout_14.setStretch(0, 2)
        self.horizontalLayout_14.setStretch(1, 3)

        self.verticalLayout_14.addLayout(self.horizontalLayout_14)

        self.TabWidget.addTab(self.YoutubeMusicTab, "")
        self.GetNewSongTab = QWidget()
        self.GetNewSongTab.setObjectName(u"GetNewSongTab")
        self.verticalLayoutWidget_5 = QWidget(self.GetNewSongTab)
        self.verticalLayoutWidget_5.setObjectName(u"verticalLayoutWidget_5")
        self.verticalLayoutWidget_5.setGeometry(QRect(-1, -1, 961, 511))
        self.verticalLayout_15 = QVBoxLayout(self.verticalLayoutWidget_5)
        self.verticalLayout_15.setObjectName(u"verticalLayout_15")
        self.verticalLayout_15.setContentsMargins(0, 0, 0, 0)
        self.getNewYTMusicSongButton = QPushButton(self.verticalLayoutWidget_5)
        self.getNewYTMusicSongButton.setObjectName(u"getNewYTMusicSongButton")
        sizePolicy = QSizePolicy(QSizePolicy.Policy.Minimum, QSizePolicy.Policy.Preferred)
        sizePolicy.setHorizontalStretch(0)
        sizePolicy.setVerticalStretch(0)
        sizePolicy.setHeightForWidth(self.getNewYTMusicSongButton.sizePolicy().hasHeightForWidth())
        self.getNewYTMusicSongButton.setSizePolicy(sizePolicy)

        self.verticalLayout_15.addWidget(self.getNewYTMusicSongButton)

        self.getNewMelonSongButton = QPushButton(self.verticalLayoutWidget_5)
        self.getNewMelonSongButton.setObjectName(u"getNewMelonSongButton")
        sizePolicy.setHeightForWidth(self.getNewMelonSongButton.sizePolicy().hasHeightForWidth())
        self.getNewMelonSongButton.setSizePolicy(sizePolicy)

        self.verticalLayout_15.addWidget(self.getNewMelonSongButton)

        self.getNewBugsSongButton = QPushButton(self.verticalLayoutWidget_5)
        self.getNewBugsSongButton.setObjectName(u"getNewBugsSongButton")
        sizePolicy.setHeightForWidth(self.getNewBugsSongButton.sizePolicy().hasHeightForWidth())
        self.getNewBugsSongButton.setSizePolicy(sizePolicy)

        self.verticalLayout_15.addWidget(self.getNewBugsSongButton)

        self.TabWidget.addTab(self.GetNewSongTab, "")
        MainWindow.setCentralWidget(self.centralwidget)
        self.MenuBar = QMenuBar(MainWindow)
        self.MenuBar.setObjectName(u"MenuBar")
        self.MenuBar.setGeometry(QRect(0, 0, 970, 33))
        MainWindow.setMenuBar(self.MenuBar)
        self.statusbar = QStatusBar(MainWindow)
        self.statusbar.setObjectName(u"statusbar")
        MainWindow.setStatusBar(self.statusbar)

        self.retranslateUi(MainWindow)

        self.TabWidget.setCurrentIndex(2)
        self.tabWidget.setCurrentIndex(3)


        QMetaObject.connectSlotsByName(MainWindow)
    # setupUi

    def retranslateUi(self, MainWindow):
        MainWindow.setWindowTitle(QCoreApplication.translate("MainWindow", u"Indie-pendant Data Controller", None))
        self.addCustomer.setText(QCoreApplication.translate("MainWindow", u"\ub9e4\uc7a5 \ucd94\uac00", None))
        self.editCustomer.setText(QCoreApplication.translate("MainWindow", u"\ub9e4\uc7a5 \ubcc0\uacbd", None))
        self.removeCustomer.setText(QCoreApplication.translate("MainWindow", u"\ub9e4\uc7a5 \uc0ad\uc81c", None))
        self.SearchCustomer.setPlaceholderText(QCoreApplication.translate("MainWindow", u"\ub9e4\uc7a5 \uc774\ub984 \uac80\uc0c9", None))
        self.SearchButton.setText(QCoreApplication.translate("MainWindow", u"\ucc3e\uae30", None))
        self.saveButton.setText(QCoreApplication.translate("MainWindow", u"\uc800\uc7a5", None))
        self.TabWidget.setTabText(self.TabWidget.indexOf(self.CustomerTab), QCoreApplication.translate("MainWindow", u"\ub9e4\uc7a5", None))
        self.customerDropdown.setPlaceholderText(QCoreApplication.translate("MainWindow", u"\ub9e4\uc7a5 \uc120\ud0dd", None))
        self.saveMoodTimeButton.setText(QCoreApplication.translate("MainWindow", u"\uc800\uc7a5", None))
        self.TabWidget.setTabText(self.TabWidget.indexOf(self.MoodAndTimeTab), QCoreApplication.translate("MainWindow", u"\ubb34\ub4dc/\uc2dc\uac04\ub300 \uad6c\uc131", None))
        self.plTabCustomerDropdown.setPlaceholderText(QCoreApplication.translate("MainWindow", u"\ub9e4\uc7a5 \uc120\ud0dd", None))
        self.insertPlIntoCustomerButton.setText(QCoreApplication.translate("MainWindow", u"\uac31\uc2e0/\uc0bd\uc785 (\uc790\ub3d9\uc800\uc7a5)", None))
        self.savePlIntoYTMusicButton.setText(QCoreApplication.translate("MainWindow", u"\uc720\ud29c\ube0c \ubba4\uc9c1 \ucd94\uac00", None))
        self.saveEditedPlIntoCustomerButton.setText(QCoreApplication.translate("MainWindow", u"\uc218\uc815\uc0ac\ud56d \uc800\uc7a5", None))
        self.CopyPlaylistToTextButton.setText(QCoreApplication.translate("MainWindow", u"\ud14d\uc2a4\ud2b8\ub85c \ubcf5\uc0ac", None))
        self.TabWidget.setTabText(self.TabWidget.indexOf(self.PlaylistTab), QCoreApplication.translate("MainWindow", u"\ub9e4\uc7a5\ubcc4 \ud50c\ub9ac", None))
        self.dataDropdown.setPlaceholderText(QCoreApplication.translate("MainWindow", u"\ub370\uc774\ud130 \uc120\ud0dd", None))
        self.importXlsxButton.setText(QCoreApplication.translate("MainWindow", u"Xlsx \uc0bd\uc785", None))
        self.saveSongdataButton.setText(QCoreApplication.translate("MainWindow", u"\uc800\uc7a5", None))
        self.TabWidget.setTabText(self.TabWidget.indexOf(self.SongDataTab), QCoreApplication.translate("MainWindow", u"\uc74c\uc6d0 \ubd88\ub7ec\uc624\uae30", None))
        self.aiPlaylistDropdown.setPlaceholderText(QCoreApplication.translate("MainWindow", u"\ub370\uc774\ud130 \uc120\ud0dd", None))
        self.addNewAIPlaylistButton.setText(QCoreApplication.translate("MainWindow", u"\uc0c8 \ud50c\ub9ac \ucd94\uac00", None))
        self.aiPlaylistSaveButton.setText(QCoreApplication.translate("MainWindow", u"\uc800\uc7a5", None))
        self.PutAIPlaylistButton.setText(QCoreApplication.translate("MainWindow", u"\uc0bd\uc785", None))
        self.TabWidget.setTabText(self.TabWidget.indexOf(self.AIPlaylistTab), QCoreApplication.translate("MainWindow", u"AI \ud50c\ub9ac \uc0bd\uc785", None))
        self.managePromotedAddSongButton.setText(QCoreApplication.translate("MainWindow", u"\uace1 \ucd94\uac00", None))
        self.managePromotedDeleteSongButton.setText(QCoreApplication.translate("MainWindow", u"\uc774 \uace1 \uc0ad\uc81c", None))
        self.manageImportXlsxButton.setText(QCoreApplication.translate("MainWindow", u"Xlsx \uc0bd\uc785", None))
        self.manageExportXlsxButton.setText(QCoreApplication.translate("MainWindow", u"Xlsx \ub0b4\ubcf4\ub0b4\uae30", None))
        self.manageSaveSongdataButton.setText(QCoreApplication.translate("MainWindow", u"\uc800\uc7a5", None))
        self.ManagePromotedSongDropdown.setPlaceholderText(QCoreApplication.translate("MainWindow", u"\ub370\uc774\ud130 \uc120\ud0dd", None))
        self.tabWidget.setTabText(self.tabWidget.indexOf(self.ManagePromotedSongTab), QCoreApplication.translate("MainWindow", u"\ud64d\ubcf4\uace1 \uad00\ub9ac", None))
        self.insertPromotedIntoListButton.setText(QCoreApplication.translate("MainWindow", u"\uc0bd\uc785", None))
        self.tabWidget.setTabText(self.tabWidget.indexOf(self.AddPromotedSongTab), QCoreApplication.translate("MainWindow", u"\ud64d\ubcf4\uace1 \ucd94\uac00", None))
        self.findWhereSongUsedButton.setText(QCoreApplication.translate("MainWindow", u"\uc870\ud68c\ud558\uae30", None))
        self.tabWidget.setTabText(self.tabWidget.indexOf(self.FindSongTab), QCoreApplication.translate("MainWindow", u"\uace1 \uc0ac\uc6a9 \ub9e4\uc7a5 \ucc3e\uae30", None))
        self.promotedSongResultButton.setText(QCoreApplication.translate("MainWindow", u"\uc870\ud68c\ud558\uae30", None))
        self.copyPromotedSongResultButton.setText(QCoreApplication.translate("MainWindow", u"\uacb0\uacfc \uc804\uccb4 \ubcf5\uc0ac", None))
        self.tabWidget.setTabText(self.tabWidget.indexOf(self.PromotedSongResultTab), QCoreApplication.translate("MainWindow", u"\ud64d\ubcf4\uace1 \uacb0\uacfc", None))
        self.TabWidget.setTabText(self.TabWidget.indexOf(self.PromotedSongTab), QCoreApplication.translate("MainWindow", u"\ud64d\ubcf4\uace1", None))
        self.label_3.setText(QCoreApplication.translate("MainWindow", u"\uac19\uc740 \ub514\ub809\ud1a0\ub9ac\uc5d0 browser.json\uc744 \ub193\uc73c\uc138\uc694.", None))
        self.ytMusicApiStatus.setText(QCoreApplication.translate("MainWindow", u"Status : Unauthorized", None))
        self.ytMusicApiConnectButton.setText(QCoreApplication.translate("MainWindow", u"\uc5f0\uacb0 \uc7ac\uc2dc\ub3c4", None))
        self.ytMusicCreateBrowserJsonButton.setText(QCoreApplication.translate("MainWindow", u"browser.json \uc0dd\uc131", None))
        self.label.setText(QCoreApplication.translate("MainWindow", u"[ \uc0ad\uc81c\ud560 \ud56d\ubaa9, \ub36e\uc5b4\uc4f8 \ud56d\ubaa9(\ube44\uc6cc\ub458 \uc2dc \uc0ad\uc81c\ub9cc) ]", None))
        self.ytMusicPlaylistButton.setText(QCoreApplication.translate("MainWindow", u"\uc791\uc5c5 \uc218\ud589", None))
        self.TabWidget.setTabText(self.TabWidget.indexOf(self.YoutubeMusicTab), QCoreApplication.translate("MainWindow", u"\uc720\ud29c\ube0c\ubba4\uc9c1 \uc5f0\uacb0", None))
        self.getNewYTMusicSongButton.setText(QCoreApplication.translate("MainWindow", u"\uc720\ud29c\ube0c \ubba4\uc9c1", None))
        self.getNewMelonSongButton.setText(QCoreApplication.translate("MainWindow", u"\uba5c\ub860", None))
        self.getNewBugsSongButton.setText(QCoreApplication.translate("MainWindow", u"\ubc85\uc2a4", None))
        self.TabWidget.setTabText(self.TabWidget.indexOf(self.GetNewSongTab), QCoreApplication.translate("MainWindow", u"\ucd5c\uc2e0\uace1 \ud06c\ub864\ub9c1", None))
    # retranslateUi


import zipfile, os, json, datetime, time, ast, sys, openpyxl, random, threading
# Required for operation (file manipulation, selection, saving, etc)
import pandas as pd
# Required for value/file manipulation
from matplotlib import font_manager, rcParams
from pathlib import Path
# Required to change the font of the charts
from matplotlib.figure import Figure
from matplotlib.backends.backend_qtagg import FigureCanvasQTAgg
from matplotlib.transforms import ScaledTranslation
from matplotlib.backend_bases import MouseEvent
from matplotlib.ticker import StrMethodFormatter
from matplotlib.container import BarContainer
# Required for charting
from collections import Counter, deque
# Required for user-config optional data counting
import requests
from typing import Any, Callable
# Required for type-hinting
from matplotlib.text import Text
# Required for obsessively adding type clarifications to functions
from PyQt6.QtCore import *
from PyQt6.QtGui import *
from PyQt6.QtWidgets import *
# Required imports to manage the PyQt window
from SHAver import Version
# Version manager





### Version ###

SHAver = Version
"""The Spotify Analyser version (Y.M.DD.HHMM)"""





### Time Function ###

def timestamper() -> str:
    """Function that returns current time, formatted, for timestamping"""
    return time.strftime(" %H:%M:%S").replace(" 0", " ").strip()
    # returns formatted current time (non-zero-padded)





### Directory ###

directory = os.path.dirname(sys.executable)
"""The base directory of the program, where SHA.exe resides"""
iconPath = os.path.join(sys._MEIPASS, "SHA.png")
"""The directory containing the program icon png (built-in)"""

configFolderPath = os.path.join(os.environ["LOCALAPPDATA"], "SHA")
"""The folder path that should contain all the configuration files"""
shaConfigPath = os.path.join(configFolderPath, "SHA.json")
"""The filepath to the SHA configuration file"""
shaColorConfigPath = os.path.join(configFolderPath, "SHAcolors.json")
"""The filepath to the SHA color configuration file"""

finalCsvPath = os.path.join(configFolderPath, "SHA.csv")
"""The filepath to the finalised CSV file"""
summaryXlsxPath = os.path.join(configFolderPath, "summary.xlsx")
"""The filepath to the summarised .xlsx file"""

extraDataPath = os.path.join(configFolderPath, "extra.json")
"""The filepath to the extra data json file"""
fontFolderPath = os.path.join(configFolderPath, "fonts")
"""The folder path that should contain any font files"""

dsiConfigFolderPath = os.path.join(os.environ["LOCALAPPDATA"], "DSI")
"""The folder path that should contain all the DSI configuration files"""
dsiTotalTimePath = None
"""The filepath to the totalTimes.json file for DSI"""
dsiCsvPath = None
"""The filepath to the dsi.csv file for DSI"""

dsiExists = False
"""Boolean for whether DSI is installed on the same computer"""

### GitHub URL ###

gURL = "https://api.github.com/repos/EllEff-Git/Spotify-Analyzer/tags"
"""The GitHub URL to make update check requests to"""



if os.path.exists(dsiConfigFolderPath):
# if the DSI configuration folder is valid (DSI is installed)
    dsiExists = True
    # overrides boolean to show DSI does exist
    dsiTotalTimePath = os.path.join(dsiConfigFolderPath, "totalTimes.json")
    # forms the path straight to DSI's config
    dsiCsvPath = os.path.join(dsiConfigFolderPath, "dsi.csv")
    # forms the path straight to DSI's config
else:
# DSI configuration folder doesn't exist (DSI not installed/configured)
    dsiTotalTimePath = os.path.join(configFolderPath, "totalTimes.json")
    dsiCsvPath = os.path.join(configFolderPath, "dsi.csv")
    # uses the Spotify Analyser folder instead

if not os.path.exists(fontFolderPath):
# if the font folder doesn't exist yet
    os.makedirs(fontFolderPath, exist_ok=True)
    # forms the font directory (and the directories before it)





### Global Variables ###

fontList = sorted(file for file in os.listdir(fontFolderPath) if Path(file).suffix.lower() in (".ttf", ".otf"))
# only grabs files in the folder that end in .ttf or .otf, ensures it's sorted (alphabetically)

if len(fontList) > 0:
# if there's at least 1 font file
    try:
    # a lot of things could blow up here, thus try/except
        fontPath = Path(os.path.join(fontFolderPath, fontList[0]))
        # gets the 0th element in the folder
        font_manager.fontManager.addfont(fontPath)
        # adds the font to the matplotlib font manager
        fontName = font_manager.FontProperties(fname=fontPath).get_name()
        # gets the name of the font
        rcParams["font.family"] = fontName
        # overrides the default matplotlib font with one (ideally) compatible with more than just the Latin alphabet
    except Exception as fErr:
    # something goes wrong
        pass
        # does nothing




shaConfig = None
"""The configuration file dictionary"""
dsiExport = False
"""Whether to use the options pre-configured for DSI or not"""
runCharter = False
"""Whether to run the charter after forming a summary CSV"""
useFullPeriod = "Latest"
"""How to determine summary data periods (str; Latest, Complete or Threshold)"""
useCustomPeriod = 50
"""Percentage to use to determine summary data period (if useFullPeriod is set to Threshold)"""

cfgPlatform = True
"""The platform for each listening instance (string), boolean"""
cfgStartReason = True
"""Reason for starting track (string + counter), boolean"""
cfgEndReason = True
"""Reason for ending track (string + counter), boolean"""
cfgShuffle = True
"""Shuffle state at listening time (counter of bools), boolean"""
cfgSkipped = True
"""Whether song was skipped (counter of bools), boolean"""
cfgOffline = True
"""Offline state at listening time (counter of bools), boolean"""



### Stage 1 ###

stageOneOutput = []
"""List to hold Stage 1 output data"""

### Stage 2 ###

stageTwoOutput = []
"""List to hold the Stage 2 output data"""

### Stage 3 ###

stageThreeData = None
"""A Pandas object to store a combined dataframe from Stage 2"""
stageThreeOutput = None
"""A Pandas DataFrame to hold the Stage 3 output data"""

### Stage 4 ###

excelSheets: dict[str, pd.DataFrame] = {}
"""A dictionary to hold all the dataframes of Spotify data"""
extraInfoDict = {}
"""A dictionary to hold all the extra (user-configured) data"""

dateFormat = "Day"
"""How to display date periods; which identifier goes first (str, "Day", "Month" or "Year")"""

topSelectionType = "Time"
"""How the top items should be selected (str, "Time" or "Plays")"""
topTimeFormat = "Hours"
"""How the top tracks should be calculated (str, "Seconds", "Minutes", "Hours", "Days")"""
topTrackCount = 25
"""How many songs should be picked for top tracks (int, 0-100)"""
topArtistCount = 10
"""How many artists should be picked for top artists (int, 0-100)"""
topAlbumCount = 15
"""How many albums should be picked for top albums (int, 0-100)"""
topHistoricalCount = 15
"""How many tracks, artists and albums should be selected for monthly and yearly historical summaries"""

topYearCount = 3
"""How many years should be picked for top years (int, 0-50)"""
yearsAvailable = []
"""What years of data are available for individual year stats (list)"""
topYearOR = None
"""A year to override date selection with (None | int)"""

dateStartOR = None
"""The date to start data inclusion at (inclusive)"""
dateEndOR = None
"""The date to stop data inclusion at (inclusive)"""

individualQuarters = False
"""Boolean for whether quarters are counted as individuals (eg. Q1 2025 vs Q1 2026) or as shared (Q1 vs Q2)"""
topQuarterCount = 4
"""How many quarters should be picked for top quarters (int, 0-50)"""

individualMonths = False
"""Boolean for whether months are counted as individuals (eg. May 2025 vs May 2026) or as shared (May vs June)"""
topMonthCount = 12
"""How many months should be picked for top months (int, 0-50)"""







### Starter Window ###

class StarterWindow(QMainWindow):
    """The startup / configuration window"""

    labelSwap = pyqtSignal(str)
    """A pyQt signal to swap the label (str)"""
    chartSignal = pyqtSignal(dict, dict)
    """A PyQt signal to start the charting window (dict, dict)"""
    saveConfigSignal = pyqtSignal()
    """A PyQt signal to re-save the config (empty type)"""

    def __init__(self):
    # init 1
        super().__init__()
        # init 2

    ### Init / Basic ###

        self.version = SHAver
        # stores the version in self
        self.mainIcon = iconPath
        # the program's main icon
        self.programName = f"Spotify History Analyser"
        # stores the program name

        self.windowSizeX = 850
        self.windowSizeY = 800
        # base window sizes

    ### Basic Window Setup ###

        self.setWindowTitle(self.programName)
        # the window title
        self.setWindowIcon(QIcon(self.mainIcon))
        # the window icon
        self.setFixedSize(QSize(self.windowSizeX, self.windowSizeY))
        # the window size

    ### Colors ###

        self.uiPalette = self.palette()
        # grabs the palette reference

        background = self.uiPalette.color(QPalette.ColorRole.Window)
        # grabs the window background color
        self.darkModeBool = (background.lightness() < 128)
        # compares the background brightness to 128 (255 max), if less than 128, it's dark mode (True)

        self.colorDict: dict[str, str] = {}
        # stores a dictionary of UI element colors
        self.customColorDict = {}
        # dictionary to hold the user-configured colors prior to merging
        
        for colorRole in QPalette.ColorRole:
        # goes through every QPalette element "role"
            self.colorDict[colorRole.name] = self.uiPalette.color(colorRole).name()
            # stores the color of each role

        self.defaultColorDict = {
            "Window": self.colorDict["Window"],
            "WindowText": self.colorDict["WindowText"],
            "Base": self.colorDict["Base"],
            "Text": self.colorDict["Text"],
            "Accent": self.colorDict["Accent"],
            "Highlight": self.colorDict["Highlight"],
            "ButtonText": self.colorDict["ButtonText"],
            "ChartBar": "#1db954",
            "ChartText": "#ffffff",
            "ChartLines": "#ffffff",
            "ChartGrids": "#555555",
            "ChartFace": "#1e1e1e",
            "ChartTrue": "#1db954",
            "ChartFalse": "#e23e3e",
            "BarSize": 0.35,
            "ChartFont": 14
        }
        # forms a custom color dictionary with the default values

    ### Main Layout ###
        
        self.mainWidget = QWidget()
        # main widget

        self.mainLayout = QGridLayout(self.mainWidget)
        # a layout to use
        self.mainLayout.setContentsMargins(50, 25, 50, 25)
        # sets margins for each edge
        self.mainLayout.setSpacing(25)
        # sets spacing between elements

        self.setCentralWidget(self.mainWidget)
        # makes the window use that layout

        self.mainPageStack = QStackedWidget()
        # a stacked widget, allows for swapping between "pages"
        self.mainPageStack.setFixedSize(675, 600)
        # fixed size

        self.currentMainPage = 1
        # current page number (defaults to 1, main)

    ### Status ###

        self.statusLabel = QLabel("Loading SHA...")
        # a simple label to indicate current progress
        self.statusLabel.setStyleSheet("""
            QLabel {
                font-size: 15px;
                color: orange;
            }
        """)
        self.statusLabel.setToolTip("Current program status")
        # tooltip
        self.statusLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # centers text
        self.statusLabel.setFixedSize(450, 45)
        # fixed size to prevent movement

        self.mainLayout.addWidget(self.statusLabel, 0, 0, 1, 3, alignment=Qt.AlignmentFlag.AlignCenter)
        # adds the status label to the very top

    ### Page Indicator ###

        self.pageIndicatorLabel = QLabel("Page 1: Main Configuration")
        # a simple label to indicate current widget page
        self.pageIndicatorLabel.setStyleSheet("""
            QLabel {
                font-size: 18px;
                font-weight: bold;
                font-style: italic;
            }
        """)
        # stylesheet (larger font)
        self.pageIndicatorLabel.setToolTip("Current configuration page")
        # tooltip
        self.pageIndicatorLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # centers text
        self.pageIndicatorLabel.setFixedSize(600, 30)
        # fixed size to prevent movement

        self.mainLayout.addWidget(self.pageIndicatorLabel, 1, 0, 1, 3, alignment=Qt.AlignmentFlag.AlignCenter)
        # adds the page indicator just below the status label

    ### Pages Setup ###

        self.pageOneWidget = QWidget()
        # widget to host page 1
        self.pageOneLayout = QGridLayout(self.pageOneWidget)
        # layout for page 1 elements
        self.pageOneLayout.setColumnMinimumWidth(0, 225)
        self.pageOneLayout.setColumnMinimumWidth(1, 225)
        self.pageOneLayout.setColumnMinimumWidth(2, 225)
        # sets practically fixed column widths

        self.pageTwoWidget = QWidget()
        # widget to host page 2
        self.pageTwoLayout = QGridLayout(self.pageTwoWidget)
        # layout for page 2 elements
        self.pageTwoLayout.setColumnMinimumWidth(0, 225)
        self.pageTwoLayout.setColumnMinimumWidth(1, 225)
        self.pageTwoLayout.setColumnMinimumWidth(2, 225)
        # sets practically fixed column widths

        self.pageThreeWidget = QWidget()
        # widget to host page 3
        self.pageThreeLayout = QGridLayout(self.pageThreeWidget)
        # layout for page 3 elements
        self.pageThreeLayout.setColumnMinimumWidth(0, 225)
        self.pageThreeLayout.setColumnMinimumWidth(1, 225)
        self.pageThreeLayout.setColumnMinimumWidth(2, 225)
        # sets practically fixed column widths (675 total / 3 = 225)

        self.mainPageStack.addWidget(self.pageOneWidget)
        self.mainPageStack.addWidget(self.pageTwoWidget)
        self.mainPageStack.addWidget(self.pageThreeWidget)
        # adds the pages to the stack

        self.pageNumWidgetDict = {
            1: self.pageOneWidget,
            2: self.pageTwoWidget,
            3: self.pageThreeWidget
        }
        # dict to reference a number to its corresponding widget (page)

        self.pageNumLabelDict = {
            1: "Page 1: Main Configuration",
            2: "Page 2: Data Selection",
            3: "Page 3: Visual Customisation"
        }
        # dict to reference a number to its corresponding page label text

        self.mainPageStack.setCurrentWidget(self.pageOneWidget)
        # sets the default page widget
        self.mainLayout.addWidget(self.mainPageStack, 2, 1, 1, 1, alignment=Qt.AlignmentFlag.AlignCenter)
        # adds the page stack to the main layout

    ### Page Buttons ###

        self.pageLeftButton = QPushButton("<")
        # button to move left
        self.pageLeftButton.setFixedSize(25, 100)
        # fixed size
        self.pageLeftButton.setToolTip("No more pages to travel to")
        # tooltip

        self.pageRightButton = QPushButton(">")
        # button to move right
        self.pageRightButton.setFixedSize(25, 100)
        # fixed size
        self.pageRightButton.setToolTip(self.pageNumLabelDict[2])
        # tooltip (dynamic)

        self.pageLeftButton.clicked.connect(lambda: self.mainPageMover("Left"))
        self.pageRightButton.clicked.connect(lambda: self.mainPageMover("Right"))
        # connects the buttons to the mover function

        self.mainLayout.addWidget(self.pageLeftButton, 2, 0, 1, 1, alignment=Qt.AlignmentFlag.AlignCenter)
        self.mainLayout.addWidget(self.pageRightButton, 2, 2, 1, 1, alignment=Qt.AlignmentFlag.AlignCenter)
        # adds the left and right buttons

    ### Bottom Buttons ###

        self.buttonLayout = QHBoxLayout()
        # layout for the bottom 'action' buttons to go into
        self.buttonLayout.setSpacing(25)
        # sets the spacing

        self.buttonSpacer = QSpacerItem(100, 100)
        # a small spacer to create a gap between the page stack and the bottom buttons

        self.versionTag = QLabel()
        # label for the version/update info to be displayed in
        self.versionTag.setAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
        # aligns to the left side, vertically centered
        self.versionTag.setFixedSize(150, 80)
        # fixed size

        self.leftBottomButton = QPushButton("???")
        # button to ???
        self.leftBottomButton.setToolTip("Unknown button\nCurrently keeps the spacing consistent, otherwise unused")
        # tooltip
        self.leftBottomButton.setFixedSize(100, 50)
        # fixed size
        self.leftBottomButton.setEnabled(False)
        # disabled for now

        self.startButton = QPushButton("Start")
        # button to start processing
        self.startButton.setToolTip("Save configuration and start processing\nSaves the configuration\nPressing Ctrl+S saves without processing")
        # tooltip
        self.startButton.setFixedSize(150, 75)
        # fixed size

        self.folderButton = QPushButton("...")
        # button to open the SHA directory
        self.folderButton.setToolTip("Open the SHA directory")
        # tooltip
        self.folderButton.setFixedSize(100, 50)
        # fixed size

        self.equaliserTag = QLabel("")
        # label for the version tag's opposite (empty, but sits there to ensure consistent spacing)
        self.equaliserTag.setAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
        # tooltip
        self.equaliserTag.setFixedSize(150, 80)
        # fixed size

        self.buttonLayout.addWidget(self.versionTag, alignment=Qt.AlignmentFlag.AlignBottom)
        self.buttonLayout.addWidget(self.leftBottomButton)
        self.buttonLayout.addWidget(self.startButton)
        self.buttonLayout.addWidget(self.folderButton)
        self.buttonLayout.addWidget(self.equaliserTag, alignment=Qt.AlignmentFlag.AlignBottom)
        # adds buttons + labels to their layout

        self.mainLayout.addItem(self.buttonSpacer, 3, 0, 1, 3)
        self.mainLayout.addLayout(self.buttonLayout, 4, 0, 1, 3, alignment=Qt.AlignmentFlag.AlignCenter)
        # adds to the main layout

    ### Page One Layout ###

        self.p1TopSpacer = QSpacerItem(100, 25)
        # a spacer to create gap between the option labels and the options themselves
        self.p1BotSpacer = QSpacerItem(100, 50)
        # a spacer to create gap between the options and the buttons

        self.p1LeftSideLabel = QLabel("Data Inclusion Options")
        # label for the page 1 left config
        self.p1LeftSideLabel.setToolTip("Options that change which data is collected from the history files\nApplies to every stage")
        # tooltip
        self.p1LeftSideLabel.setFixedSize(225, 30)
        # fixed size
        self.p1LeftSideLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # centers the text

        self.p1MiddleLabel = QLabel("Post-Processing Options")
        # label for the page 1 middle config
        self.p1MiddleLabel.setToolTip("Options that change how the summaries/charts are formed\nApplies to Stages 4-5")
        # tooltip
        self.p1MiddleLabel.setFixedSize(225, 30)
        # fixed size
        self.p1MiddleLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # centers the text
        
        self.p1RightSideLabel = QLabel("Date Selection")
        # label for the page 1 right side config
        self.p1RightSideLabel.setToolTip("Options that change what time periods of data are used for summaries/charts\nApplies to stages 4-5")
        # tooltip
        self.p1RightSideLabel.setFixedSize(225, 30)
        # fixed size
        self.p1RightSideLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # centers the text

        self.p1TopLabelLayout = QHBoxLayout()
        # sublayout for the top labels

        self.p1LeftSideConfig = QVBoxLayout()
        # layout for the left side of the config page (data inclusion)
        self.p1MiddleConfig = QVBoxLayout()
        # layout for the middle of the config page (post-processing/summary)
        self.p1RightSideConfig = QVBoxLayout()
        # layout for the right side of the config page (date selection)

        self.top100Validator = QIntValidator(0, 100)
        # integer validator for line edits, keeps things between 0 and 100 (999)
        self.top250Validator = QIntValidator(0, 250)
        # integer validator for line edits, keeps things between 0 and 250 (999)

    ### Page One Left Config ###

        self.platformCheckLayout = QVBoxLayout()
        # sublayout for the platform option
        self.platformLabel = QLabel("Platform")
        # label for the platform option
        self.platformLabel.setToolTip("Whether to include a platform identifier for each stream")
        # tooltip
        self.platformCheck = QCheckBox()
        # checkbox for the platform option

        self.platformCheckLayout.addWidget(self.platformLabel, alignment=Qt.AlignmentFlag.AlignCenter)
        self.platformCheckLayout.addWidget(self.platformCheck, alignment=Qt.AlignmentFlag.AlignCenter)
        # adds to sublayout

        self.startCheckLayout = QVBoxLayout()
        # sublayout for the start reason option
        self.startLabel = QLabel("Start Reason")
        # label for the start reason option
        self.startLabel.setToolTip("Whether to include the start reason for each stream")
        # tooltip
        self.startCheck = QCheckBox()
        # checkbox for the start reason option

        self.startCheckLayout.addWidget(self.startLabel, alignment=Qt.AlignmentFlag.AlignCenter)
        self.startCheckLayout.addWidget(self.startCheck, alignment=Qt.AlignmentFlag.AlignCenter)
        # adds to sublayout

        self.endCheckLayout = QVBoxLayout()
        # sublayout for the end reason option
        self.endLabel = QLabel("End Reason")
        # label for the end reason option
        self.endLabel.setToolTip("Whether to include the end reason for each stream")
        # tooltip
        self.endCheck = QCheckBox()
        # checkbox for the end reason option
        
        self.endCheckLayout.addWidget(self.endLabel, alignment=Qt.AlignmentFlag.AlignCenter)
        self.endCheckLayout.addWidget(self.endCheck, alignment=Qt.AlignmentFlag.AlignCenter)
        # adds to sublayout

        self.shuffleCheckLayout = QVBoxLayout()
        # sublayout for the shuffle option
        self.shuffleLabel = QLabel("Shuffle")
        # label for the shuffle option
        self.shuffleLabel.setToolTip("Whether to include shuffle state for each stream")
        # tooltip
        self.shuffleCheck = QCheckBox()
        # checkbox for the shuffle option
        
        self.shuffleCheckLayout.addWidget(self.shuffleLabel, alignment=Qt.AlignmentFlag.AlignCenter)
        self.shuffleCheckLayout.addWidget(self.shuffleCheck, alignment=Qt.AlignmentFlag.AlignCenter)
        # adds to sublayout

        self.skippedCheckLayout = QVBoxLayout()
        # sublayout for the skip option
        self.skippedLabel = QLabel("Skipped")
        # label for the skip option
        self.skippedLabel.setToolTip("Whether to include the skip state for each stream")
        # tooltip
        self.skippedCheck = QCheckBox()
        # checkbox for the skip option
        
        self.skippedCheckLayout.addWidget(self.skippedLabel, alignment=Qt.AlignmentFlag.AlignCenter)
        self.skippedCheckLayout.addWidget(self.skippedCheck, alignment=Qt.AlignmentFlag.AlignCenter)
        # adds to sublayout

        self.offlineCheckLayout = QVBoxLayout()
        # sublayout for the offline option
        self.offlineLabel = QLabel("Offline")
        # label for the offline option
        self.offlineLabel.setToolTip("Whether to include the offline state for each stream")
        # tooltip
        self.offlineCheck = QCheckBox()
        # checkbox for the offline option
        
        self.offlineCheckLayout.addWidget(self.offlineLabel, alignment=Qt.AlignmentFlag.AlignCenter)
        self.offlineCheckLayout.addWidget(self.offlineCheck, alignment=Qt.AlignmentFlag.AlignCenter)
        # adds to sublayout

        self.p1LeftSideConfig.addLayout(self.platformCheckLayout)
        self.p1LeftSideConfig.addLayout(self.startCheckLayout)
        self.p1LeftSideConfig.addLayout(self.endCheckLayout)
        self.p1LeftSideConfig.addLayout(self.shuffleCheckLayout)
        self.p1LeftSideConfig.addLayout(self.skippedCheckLayout)
        self.p1LeftSideConfig.addLayout(self.offlineCheckLayout)
        # adds the sublayouts

    ### Page One Middle Config ###

        self.topSelectionLabel = QLabel("Top Calculation Type")
        self.topSelectionLabel.setToolTip("How to calculate the top items\n"
                                        "Time uses playtime per item to rank\n"
                                        "Plays takes the number of times the item appeared to rank")
        self.topSelectionDrop = QComboBox()
        self.topSelectionOptions = ["Time", "Plays"]
        self.topSelectionDrop.setFixedSize(200, 35)
        # ranking calculation (time vs count)

        self.topTimeFormatLabel = QLabel("Time Format")
        self.topTimeFormatLabel.setToolTip("What time format to display in the summary\nRankings are performed at a millisecond level, this is just for visual representation")
        self.topTimeFormatDrop = QComboBox()
        self.topTimeFormatOptions = ["Seconds", "Minutes", "Hours", "Days"]
        self.topTimeFormatDrop.setFixedSize(200, 35)
        # time division

        self.topTrackLabel = QLabel("Top Tracks")
        self.topTrackLabel.setToolTip("How many tracks to display in the summary\n0-100, 0 disables top tracks")
        self.topTrackLine = QLineEdit()
        self.topTrackLine.setValidator(self.top250Validator)
        self.topTrackLine.setFixedSize(200, 35)
        # track count

        self.topArtistLabel = QLabel("Top Artists")
        self.topArtistLabel.setToolTip("How many artists to display in the summary\n0-100, 0 disables top artists")
        self.topArtistLine = QLineEdit()
        self.topArtistLine.setValidator(self.top250Validator)
        self.topArtistLine.setFixedSize(200, 35)
        # artist count

        self.topAlbumLabel = QLabel("Top Albums")
        self.topAlbumLabel.setToolTip("How many albums to display in the summary\n0-100, 0 disables top albums")
        self.topAlbumLine = QLineEdit()
        self.topAlbumLine.setValidator(self.top250Validator)
        self.topAlbumLine.setFixedSize(200, 35)
        # album count

        self.summaryCountLabel = QLabel("Historical Tops")
        # label for historical top counts
        self.summaryCountLabel.setToolTip("How many tracks, artists and albums to select from the last month, quarter and year of data\n0-50, 0 disables historical tops")
        # tooltip
        self.summaryCountLine = QLineEdit()
        # line for historical top counts
        self.summaryCountLine.setValidator(self.top100Validator)
        # validator to cap at
        self.summaryCountLine.setFixedSize(200, 35)
        # fixed size

        self.p1MiddleConfig.addWidget(self.topSelectionLabel, alignment=Qt.AlignmentFlag.AlignBottom)
        self.p1MiddleConfig.addWidget(self.topSelectionDrop, alignment=Qt.AlignmentFlag.AlignTop)
        # top calculation type
        self.p1MiddleConfig.addWidget(self.topTimeFormatLabel, alignment=Qt.AlignmentFlag.AlignBottom)
        self.p1MiddleConfig.addWidget(self.topTimeFormatDrop, alignment=Qt.AlignmentFlag.AlignTop)
        # time format
        self.p1MiddleConfig.addWidget(self.topTrackLabel, alignment=Qt.AlignmentFlag.AlignBottom)
        self.p1MiddleConfig.addWidget(self.topTrackLine, alignment=Qt.AlignmentFlag.AlignTop)
        # top tracks
        self.p1MiddleConfig.addWidget(self.topArtistLabel, alignment=Qt.AlignmentFlag.AlignBottom)
        self.p1MiddleConfig.addWidget(self.topArtistLine, alignment=Qt.AlignmentFlag.AlignTop)
        # top artists
        self.p1MiddleConfig.addWidget(self.topAlbumLabel, alignment=Qt.AlignmentFlag.AlignBottom)
        self.p1MiddleConfig.addWidget(self.topAlbumLine, alignment=Qt.AlignmentFlag.AlignTop)
        # top albums
        self.p1MiddleConfig.addWidget(self.summaryCountLabel, alignment=Qt.AlignmentFlag.AlignBottom)
        self.p1MiddleConfig.addWidget(self.summaryCountLine, alignment=Qt.AlignmentFlag.AlignTop)
        # top summary numbers

    ### Page One Right Config ###

        self.todayDT = datetime.datetime.now()
        # stores a reference to today in datetime format, to grab dynamic endpoints

        self.fileSelectLabel = QLabel("File Selection")
        # label for file selection
        self.fileSelectLabel.setToolTip("Select your Spotify streaming history file\n"
                                        "These options are all the matching files found in the folder\n"
                                        "If your file is missing, press the '...' button at the bottom to open the directory, then place the .zip file there")
        # tooltip
        self.fileSelectOptions = []
        # list of file options (streaming history .zips found in folder)
        self.fileSelectDrop = QComboBox()
        # dropdown menu for the file selection .zips
        self.fileSelectDrop.setFixedSize(200, 35)
        # fixed size

        self.dateStartLabel = QLabel("Manual Start Date")
        # label for manual date start stamp
        self.dateStartLabel.setToolTip("Select a date to start data inclusion at\n"
                                        "Default includes data starting from the very first stream\n"
                                        "Date is inclusive (starts at 00:00 / 12:00 AM of selection)\n"
                                        "Right-click to reset")
        # tooltip

        self.dateStartCalendarButton = RichPushButton("", self.openCalendarView, self)
        # custom button to open the start point selection calendar
        self.dateStartCalendarButton.setFixedSize(200, 35)
        # fixed size

        self.dateStartCalendarWidget = QCalendarWidget() 
        # custom calendar to select the start date with
        self.dateStartCalendarWidget.setMinimumDate(QDate(2008, 10, 1))
        # sets the minimum date to Spotify's release date (October, 2008)
        self.dateStartCalendarWidget.setMaximumDate(QDate(self.todayDT.year, self.todayDT.month, self.todayDT.day - 1))
        # sets the maximum date to match current date - 1 day
        self.dateStartCalendarWidget.selectionChanged.connect(lambda: self.dateStartCalendarButton.setText(StageFourStrftimeHelper(self.dateStartCalendarWidget.selectedDate().toString("yyyy-MM-dd"))))
        # connects the calendar changing to the button display change

        self.dateStartCalendarWindow = QDialog(self)
        # calendar view window
        self.dateStartCalendarWindow.setWindowTitle("Select data start date")
        # title
        self.dateStartCalendarLayout = QVBoxLayout(self.dateStartCalendarWindow)
        # layout for the window
        self.dateStartCalendarLayout.addWidget(self.dateStartCalendarWidget)
        # adds the widget to the layout

        self.dateEndLabel = QLabel("Manual End Date")
        # label for manual date end stamp
        self.dateEndLabel.setToolTip("Select a date to stop data inclusion at\n"
                                    "Default includes data until the very last stream\n"
                                    "Date is inclusive (stops at 23:59 / 11:59 PM of selection)\n"
                                    "Right-click to reset")
        # tooltip

        self.dateEndCalendarButton = RichPushButton("", self.openCalendarView, self)
        # button to open the end point selection calendar
        self.dateEndCalendarButton.setFixedSize(200, 35)
        # fixed size

        self.dateEndCalendarWidget = QCalendarWidget()
        # calendar to select the end date with
        self.dateEndCalendarWidget.setMinimumDate(QDate(2008, 10, 2))
        # sets the minimum date to the start date + 1 day
        self.dateEndCalendarWidget.setMaximumDate(QDate(self.todayDT.year, self.todayDT.month, self.todayDT.day))
        # sets the maximum date to match current date
        self.dateEndCalendarWidget.selectionChanged.connect(lambda: self.dateEndCalendarButton.setText(StageFourStrftimeHelper(self.dateEndCalendarWidget.selectedDate().toString("yyyy-MM-dd"))))
        # connects the calendar changing to the button display change

        self.dateEndCalendarWindow = QDialog(self)
        # calendar view window
        self.dateEndCalendarWindow.setWindowTitle("Select data end date")
        # title
        self.dateEndCalendarLayout = QVBoxLayout(self.dateEndCalendarWindow)
        # layout for the window
        self.dateEndCalendarLayout.addWidget(self.dateEndCalendarWidget)
        # adds the widget to the layout
        
        self.useFullPeriodLabel = QLabel("Period Completion")
        # label for date period matching selection
        self.useFullPeriodLabel.setToolTip("How to determine the summary data selection dates\n"
                                           "Complete uses the last full year, quarter and month of data (eg. if the data stops on the 15th of September, falls back to August)\n"
                                           "Latest uses the current year, quarter and month of data (will result in less data, especially if running early in the period)\n"
                                           "Threshold enables the field below, where a percentage (0-100) can be set to determine the required progression")
        # tooltip
        self.useFullPeriodOptions = ["Complete", "Latest", "Threshold"]
        # list of available date period percentages
        self.useFullPeriodDrop = QComboBox()
        # dropdown menu for date period matching selection
        self.useFullPeriodDrop.setFixedSize(200, 35)
        # fixed size
        self.useFullPeriodDrop.currentTextChanged.connect(self.toggleCustomPeriod)
        # swapping the selection calls the custom period line toggling function

        self.useCustomPeriodLabel = QLabel("Completion Threshold")
        # label for date period custom selection
        self.useCustomPeriodLabel.setToolTip("How to determine the summary data selection dates\n"
                                            "Enter a custom percentage to limit data selection above that threshold\n"
                                            "Eg. if 70 (%) is entered, requires the year/quarter/month to be at least 70% complete to be selected, otherwise selects the previous year/quarter/month")
        # tooltip
        self.useCustomPeriodLine = QLineEdit()
        # line to enter the custom period percentage
        self.useCustomPeriodLine.setFixedSize(200, 35)
        # fixed size
        self.useCustomPeriodLine.setValidator(self.top100Validator)
        # caps the custom size to 100 (percentage)
        if self.useFullPeriodDrop.currentText() != "Threshold":
        # if the full period dropdown isn't set to Threshold at start
            self.useCustomPeriodLine.setEnabled(False)
            # disables the edit line

        self.yearOverrideLabel = QLabel("Year Override")
        # label for year selection
        self.yearOverrideLabel.setToolTip("Select a year from the data to use as the summary/chart data\nThis option overrides the full dates selection for the year")
        # tooltip
        self.yearOverrideDrop = QComboBox()
        # dropdown menu for the year selection
        self.yearOverrideDrop.setFixedSize(200, 35)
        # fixed size

        self.p1RightSideConfig.addWidget(self.fileSelectLabel, alignment=Qt.AlignmentFlag.AlignBottom)
        self.p1RightSideConfig.addWidget(self.fileSelectDrop, alignment=Qt.AlignmentFlag.AlignTop)
        # file selection
        self.p1RightSideConfig.addWidget(self.dateStartLabel, alignment=Qt.AlignmentFlag.AlignBottom)
        self.p1RightSideConfig.addWidget(self.dateStartCalendarButton, alignment=Qt.AlignmentFlag.AlignTop)
        # start date calendar
        self.p1RightSideConfig.addWidget(self.dateEndLabel, alignment=Qt.AlignmentFlag.AlignBottom)
        self.p1RightSideConfig.addWidget(self.dateEndCalendarButton, alignment=Qt.AlignmentFlag.AlignTop)
        # end date calendar
        self.p1RightSideConfig.addWidget(self.useFullPeriodLabel, alignment=Qt.AlignmentFlag.AlignBottom)
        self.p1RightSideConfig.addWidget(self.useFullPeriodDrop, alignment=Qt.AlignmentFlag.AlignTop)
        # full date period
        self.p1RightSideConfig.addWidget(self.useCustomPeriodLabel, alignment=Qt.AlignmentFlag.AlignBottom)
        self.p1RightSideConfig.addWidget(self.useCustomPeriodLine, alignment=Qt.AlignmentFlag.AlignTop)
        # custom date period
        self.p1RightSideConfig.addWidget(self.yearOverrideLabel, alignment=Qt.AlignmentFlag.AlignBottom)
        self.p1RightSideConfig.addWidget(self.yearOverrideDrop, alignment=Qt.AlignmentFlag.AlignTop)
        # year override

    ### Page One Bottom Config ###

        self.bottomConfig = QHBoxLayout()
        # bottom of the config area
        self.bottomConfig.setSpacing(10)
        # ensures all elements are 10px apart

        self.dsiExportLayout = QVBoxLayout()
        # layout for the DSI export option
        self.dsiExportLabel = QLabel("DSI Export")
        # label for the DSI export option
        self.dsiExportLabel.setToolTip("Ignore other options and run the analyser with DSI requirements\nStops after Stage 3 (can't run summary/charts after)\n"
                                        "Produces a completely valid snapshot with generally useful options, even if not using with DSI")
        # tooltip
        self.dsiExportCheck = QCheckBox()
        # DSI export (preset options)
        self.dsiExportDateLabel = QLabel("No export found")
        # default label for the date of last export
        self.dsiExportDateLabel.setToolTip("The last time a DSI export was performed (according to existing files)")
        # tooltip
        
        self.dsiExportLayout.addWidget(self.dsiExportLabel, alignment=Qt.AlignmentFlag.AlignCenter)
        self.dsiExportLayout.addWidget(self.dsiExportCheck, alignment=Qt.AlignmentFlag.AlignCenter)
        self.dsiExportLayout.addWidget(self.dsiExportDateLabel, alignment=Qt.AlignmentFlag.AlignCenter)
        # adds to sublayout

        self.summaryCheckLayout = QVBoxLayout()
        # layout for the summary-only option
        self.summaryLabel = QLabel("Summary Only")
        # label for the summary-only option
        self.summaryLabel.setToolTip("Skip processing stages and form a summary based on data\nRequires at least 1 full run of SHA (without DSI Export) prior")
        # tooltip
        self.summaryCheck = QCheckBox()
        # summary-only checkbox
        self.summaryLabelF = QLabel("")
        # fake label for the summary-only label
        self.summaryValid = False
        # boolean to determine whether a summary-only run can be performed (prerequisite files exist)
        self.summaryCheck.setEnabled(False)
        # disables the button, since it needs to check first if it can be ran

        self.summaryCheckLayout.addWidget(self.summaryLabel, alignment=Qt.AlignmentFlag.AlignCenter)
        self.summaryCheckLayout.addWidget(self.summaryCheck, alignment=Qt.AlignmentFlag.AlignCenter)
        self.summaryCheckLayout.addWidget(self.summaryLabelF, alignment=Qt.AlignmentFlag.AlignCenter)
        # adds to sublayout

        self.chartOnlyLayout = QVBoxLayout()
        # layout for the chart-only option
        self.chartOnlyLabel = QLabel("Chart Only")
        # label for the chart-only option
        self.chartOnlyLabel.setToolTip("Skip processing stages and summary, presents summary data in chart form\nRequires at least 1 full run of SHA (without DSI Export) prior")
        # tooltip
        self.chartOnlyCheck = QCheckBox()
        # chart-only checkbox
        self.chartOnlyLabelF = QLabel("")
        # fake label for the chart-only option
        self.chartOnlyCheck.setEnabled(False)
        # disables the button, since it needs to check first if it can be ran

        self.chartOnlyLayout.addWidget(self.chartOnlyLabel, alignment=Qt.AlignmentFlag.AlignCenter)
        self.chartOnlyLayout.addWidget(self.chartOnlyCheck, alignment=Qt.AlignmentFlag.AlignCenter)
        self.chartOnlyLayout.addWidget(self.chartOnlyLabelF, alignment=Qt.AlignmentFlag.AlignCenter)
        # adds to sublayout

        self.charterLayout = QVBoxLayout()
        # layout for the charter option
        self.charterLabel = QLabel("Enable Charter")
        # label for the charter option
        self.charterLabel.setToolTip("Whether to enable the chart-drawing after the summary (Stage 5)\nRuns automatically after summary, if enabled")
        # tooltip
        self.charterCheck = QCheckBox()
        # charter enable checkbox
        self.charterLabelF = QLabel("")
        # fake label for the charter option

        self.charterLayout.addWidget(self.charterLabel, alignment=Qt.AlignmentFlag.AlignCenter)
        self.charterLayout.addWidget(self.charterCheck, alignment=Qt.AlignmentFlag.AlignCenter)
        self.charterLayout.addWidget(self.charterLabelF, alignment=Qt.AlignmentFlag.AlignCenter)
        # adds to sublayout

        self.dsiExportCheck.checkStateChanged.connect(lambda: self.disableOptions("DSI"))
        self.summaryCheck.checkStateChanged.connect(lambda: self.disableOptions("Summary"))
        self.chartOnlyCheck.checkStateChanged.connect(lambda: self.disableOptions("Chart"))
        # connects the checkboxes to the visual checker function

        self.bottomConfig.addStretch(1)
        self.bottomConfig.addLayout(self.dsiExportLayout)
        self.bottomConfig.addStretch(1)
        self.bottomConfig.addLayout(self.summaryCheckLayout)
        self.bottomConfig.addStretch(1)
        self.bottomConfig.addLayout(self.chartOnlyLayout)
        self.bottomConfig.addStretch(1)
        self.bottomConfig.addLayout(self.charterLayout)
        self.bottomConfig.addStretch(2)
        # adds each of the sublayouts to the bottom config layout

    ### Page One Layout Placement ###

        self.p1TopLabelLayout.addStretch(1)
        self.p1TopLabelLayout.addWidget(self.p1LeftSideLabel, alignment=Qt.AlignmentFlag.AlignCenter)
        self.p1TopLabelLayout.addStretch(1)
        self.p1TopLabelLayout.addWidget(self.p1MiddleLabel, alignment=Qt.AlignmentFlag.AlignCenter)
        self.p1TopLabelLayout.addStretch(1)
        self.p1TopLabelLayout.addWidget(self.p1RightSideLabel, alignment=Qt.AlignmentFlag.AlignCenter)
        self.p1TopLabelLayout.addStretch(1)
        # adds the left middle and right side config labels

        self.pageOneLayout.addLayout(self.p1TopLabelLayout, 0, 0, 1, 3, alignment=Qt.AlignmentFlag.AlignCenter)
        # adds the top label layout
        self.pageOneLayout.addItem(self.p1TopSpacer, 1, 0, 1, 3, alignment=Qt.AlignmentFlag.AlignCenter)
        # adds the spacer to the top to gap the option labels

        self.pageOneLayout.addLayout(self.p1LeftSideConfig, 2, 0, alignment=Qt.AlignmentFlag.AlignCenter)
        self.pageOneLayout.addLayout(self.p1MiddleConfig, 2, 1, alignment=Qt.AlignmentFlag.AlignCenter)
        self.pageOneLayout.addLayout(self.p1RightSideConfig, 2, 2, alignment=Qt.AlignmentFlag.AlignCenter)
        # adds the left, middle and right side config sections

        self.pageOneLayout.addLayout(self.bottomConfig, 3, 0, 1, 3, alignment=Qt.AlignmentFlag.AlignCenter)
        # adds the bottom config
        self.pageOneLayout.addItem(self.p1BotSpacer, 4, 0, 1, 3, alignment=Qt.AlignmentFlag.AlignCenter)
        # adds the spacer to the bottom to gap the bottom options from the buttons

    ### Page Two Left Config ###

        self.p2TopSpacer = QSpacerItem(100, 25)
        # a spacer to create gap between the option labels and the options themselves
        self.p2BotSpacer = QSpacerItem(100, 125)
        # a spacer to create gap between the options and the bottom buttons

        self.p2LeftSideLabel = QLabel("")
        # label for the left side config
        self.p2LeftSideLabel.setToolTip("")
        # tooltip
        self.p2LeftSideLabel.setFixedSize(225, 30)
        # fixed size
        self.p2LeftSideLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # centers the text

        self.p2MiddleLabel = QLabel("")
        # label for the middle config
        self.p2MiddleLabel.setToolTip("")
        # tooltip
        self.p2MiddleLabel.setFixedSize(225, 30)
        # fixed size
        self.p2MiddleLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # centers the text

        self.p2RightSideLabel = QLabel("Date Options")
        # label for the right side config
        self.p2RightSideLabel.setToolTip("Options that change how the summary/chart dates are calculated")
        # tooltip
        self.p2RightSideLabel.setFixedSize(225, 30)
        # fixed size
        self.p2RightSideLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # centers the text

        self.p2TopLabelLayout = QHBoxLayout()
        # sublayout for the top labels

        self.p2LeftSideConfig = QVBoxLayout()
        # layout for the left side of the config page (data inclusion)
        self.p2MiddleConfig = QVBoxLayout()
        # layout for the middle of the config page (post-processing/summary)
        self.p2RightSideConfig = QVBoxLayout()
        # layout for the right side of the config page (date selection)

    ### Page Two Right Config ###

        self.topMonthTypeLabel = QLabel("Month Calculation Type")
        # label for the month calculation type option
        self.topMonthTypeLabel.setToolTip("How to calculate top months\nIndividual counts each month of each year as its own item\nShared counts all instances of a month across years")
        self.topMonthTypeDrop = QComboBox()
        self.topMonthTypeDrop.setFixedSize(150, 35)
        # month type

        self.topMonthCountLabel = QLabel("Top Months")
        # label for the top month count option
        self.topMonthCountLabel.setToolTip("How many months to display in the summary\n0-50, 0 disables top months\nIf using shared months, caps at 12 (each month can then display)")
        self.topMonthCountLine = QLineEdit()
        self.topMonthCountLine.setValidator(self.top100Validator)
        self.topMonthCountLine.setFixedSize(150, 35)
        # month count

        self.topQuarterTypeLabel = QLabel("Quarter Calculation Type")
        # label for the quarter calculation type option
        self.topQuarterTypeLabel.setToolTip("How to calculate top quarters\nIndividual counts each quarter of each year as its own item\nShared counts all instances of a quarter across years")
        self.topQuarterTypeDrop = QComboBox()
        self.topQuarterTypeDrop.setFixedSize(150, 35)
        # quarter type

        self.topQuarterCountLabel = QLabel("Top Quarters")
        # label for the top quarter count option
        self.topQuarterCountLabel.setToolTip("How many quarters to display in the summary\n0-50, 0 disables top quarters\nIf using shared quarters, caps at 4 (each quarter can then display)")
        self.topQuarterCountLine = QLineEdit()
        self.topQuarterCountLine.setValidator(self.top100Validator)
        self.topQuarterCountLine.setFixedSize(150, 35)
        # quarter count

        self.topYearLabel = QLabel("Top Years")
        # label for the top year count option
        self.topYearLabel.setToolTip("How many years to display in the summary\n0-50, 0 disables top years\nThe real cap is determined by your account data history, setting this over that will show all available years")
        self.topYearLine = QLineEdit()
        self.topYearLine.setValidator(self.top100Validator)
        self.topYearLine.setFixedSize(150, 35)
        # year count

        self.naTimeFormatLabel = QLabel("Chart Date Format")
        # label for the date formatting option
        self.naTimeFormatLabel.setToolTip("How to display dates in charts\nJust a small QoL thing, only impacts charts visually")
        self.naTimeFormatDrop = QComboBox()
        self.naTimeFormatOptions = ["Month.Day.Year", "Day.Month.Year", "Year.Month.Day"]
        self.naTimeFormatOptDict = {"Year": "Year.Month.Day", "Month": "Month.Day.Year", "Day": "Day.Month.Year"}
        self.naTimeFormatDrop.setFixedSize(150, 35)
        # time format

        self.p2RightSideConfig.addWidget(self.topMonthTypeLabel, alignment=Qt.AlignmentFlag.AlignBottom)
        self.p2RightSideConfig.addWidget(self.topMonthTypeDrop, alignment=Qt.AlignmentFlag.AlignTop)
        # month calculation type
        self.p2RightSideConfig.addWidget(self.topMonthCountLabel, alignment=Qt.AlignmentFlag.AlignBottom)
        self.p2RightSideConfig.addWidget(self.topMonthCountLine, alignment=Qt.AlignmentFlag.AlignTop)
        # top months
        self.p2RightSideConfig.addWidget(self.topQuarterTypeLabel, alignment=Qt.AlignmentFlag.AlignBottom)
        self.p2RightSideConfig.addWidget(self.topQuarterTypeDrop, alignment=Qt.AlignmentFlag.AlignTop)
        # quarter calculation type
        self.p2RightSideConfig.addWidget(self.topQuarterCountLabel, alignment=Qt.AlignmentFlag.AlignBottom)
        self.p2RightSideConfig.addWidget(self.topQuarterCountLine, alignment=Qt.AlignmentFlag.AlignTop)
        # top quarters
        self.p2RightSideConfig.addWidget(self.topYearLabel, alignment=Qt.AlignmentFlag.AlignBottom)
        self.p2RightSideConfig.addWidget(self.topYearLine, alignment=Qt.AlignmentFlag.AlignTop)
        # top years
        self.p2RightSideConfig.addWidget(self.naTimeFormatLabel, alignment=Qt.AlignmentFlag.AlignBottom)
        self.p2RightSideConfig.addWidget(self.naTimeFormatDrop, alignment=Qt.AlignmentFlag.AlignTop)
        # time format (NA)

    ### Page Two Layout Placement ###

        self.p2TopLabelLayout.addStretch(1)
        self.p2TopLabelLayout.addWidget(self.p2LeftSideLabel, alignment=Qt.AlignmentFlag.AlignCenter)
        self.p2TopLabelLayout.addStretch(1)
        self.p2TopLabelLayout.addWidget(self.p2MiddleLabel, alignment=Qt.AlignmentFlag.AlignCenter)
        self.p2TopLabelLayout.addStretch(1)
        self.p2TopLabelLayout.addWidget(self.p2RightSideLabel, alignment=Qt.AlignmentFlag.AlignCenter)
        self.p2TopLabelLayout.addStretch(1)
        # adds the left middle and right side config labels

        self.pageTwoLayout.addLayout(self.p2TopLabelLayout, 0, 0, 1, 3, alignment=Qt.AlignmentFlag.AlignCenter)
        # adds the label layout to the top
        self.pageTwoLayout.addItem(self.p2TopSpacer, 1, 0, 1, 3, alignment=Qt.AlignmentFlag.AlignCenter)
        # adds the spacer to the top to gap the option labels

        self.pageTwoLayout.addLayout(self.p2LeftSideConfig, 2, 0, alignment=Qt.AlignmentFlag.AlignCenter)
        self.pageTwoLayout.addLayout(self.p2MiddleConfig, 2, 1, alignment=Qt.AlignmentFlag.AlignCenter)
        self.pageTwoLayout.addLayout(self.p2RightSideConfig, 2, 2, alignment=Qt.AlignmentFlag.AlignCenter)
        # adds the left, middle and right side config sections

        self.pageTwoLayout.addItem(self.p2BotSpacer, 3, 0, 1, 3, alignment=Qt.AlignmentFlag.AlignCenter)
        # adds the spacer to the bottom to gap the options and bottom buttons

    ### Page Three Layouts ###

        self.p3TopSpacer = QSpacerItem(100, 25)
        # a spacer to create gap between the option labels and the options themselves
        self.p3BotSpacer = QSpacerItem(100, 125)
        # a spacer to create gap between the options and the buttons

        self.p3LeftSideLabel = QLabel("Program Colors")
        # label for the page 3 left config
        self.p3LeftSideLabel.setToolTip("Colors used throughout the program")
        # tooltip
        self.p3LeftSideLabel.setFixedSize(225, 30)
        # fixed size
        self.p3LeftSideLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # centers the text

        self.p3MiddleLabel = QLabel("Chart Sizing")
        # label for the page 3 middle config
        self.p3MiddleLabel.setToolTip("Options that change how the charts size things")
        # tooltip
        self.p3MiddleLabel.setFixedSize(225, 30)
        # fixed size
        self.p3MiddleLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # centers the text
        
        self.p3RightSideLabel = QLabel("Chart Colors")
        # label for the page 3 right side config
        self.p3RightSideLabel.setToolTip("Colors used for the chart visuals")
        # tooltip
        self.p3RightSideLabel.setFixedSize(225, 30)
        # fixed size
        self.p3RightSideLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # centers the text

        self.p3TopLabelLayout = QHBoxLayout()
        # sublayout for the top labels

        self.p3LeftSideConfig = QVBoxLayout()
        # layout for the left side of the config page (program colors)
        self.p3MiddleConfig = QVBoxLayout()
        # layout for the middle of the config page (post-processing/summary)
        self.p3RightSideConfig = QVBoxLayout()
        # layout for the right side of the config page (chart colors)

    ### Page Three Left Config ###

        self.windowColorLayout = QGridLayout()
        # sublayout for the window color
        self.windowColorLabel = QLabel("Window Color")
        # label for window color
        self.windowColorLabel.setToolTip("Changes the color of the overall window's background")
        # tooltip
        self.windowColorLine = QLineEdit()
        # lineedit for window color
        self.windowColorPicker = QPushButton()
        # picker button for window color
        self.windowColorPicker.clicked.connect(lambda: self.colorPick("Window", self.windowColorLine.text().strip()))
        # clicking opens the color picker
        self.windowColorReset = QPushButton("⟲")
        # button to reset the color to default values
        self.windowColorReset.clicked.connect(lambda: self.uiColorFunction("Window", self.defaultColorDict["Window"]))
        # clicking calls the color function with default value

        self.windowColorLayout.addWidget(self.windowColorLabel, 0, 0, 1, 2)
        self.windowColorLayout.addWidget(self.windowColorPicker, 1, 0, 1, 1)
        self.windowColorLayout.addWidget(self.windowColorLine, 1, 1, 1, 1)
        self.windowColorLayout.addWidget(self.windowColorReset, 1, 2, 1, 1)
        # adds to sublayout

        self.windowTextColorLayout = QGridLayout()
        # sublayout for the window text color
        self.windowTextColorLabel = QLabel("Window Text Color")
        # label for window text color
        self.windowTextColorLabel.setToolTip("Changes the color of the text across the whole program")
        # tooltip
        self.windowTextColorLine = QLineEdit()
        # lineedit for window text color
        self.windowTextColorPicker = QPushButton()
        # picker button for window text color
        self.windowTextColorPicker.clicked.connect(lambda: self.colorPick("WindowText", self.windowTextColorLine.text().strip()))
        # clicking opens the color picker
        self.windowTextColorReset = QPushButton("⟲")
        # button to reset the color to default values
        self.windowTextColorReset.clicked.connect(lambda: self.uiColorFunction("WindowText", self.defaultColorDict["WindowText"]))
        # clicking calls the color function with default value

        self.windowTextColorLayout.addWidget(self.windowTextColorLabel, 0, 0, 1, 2)
        self.windowTextColorLayout.addWidget(self.windowTextColorPicker, 1, 0, 1, 1)
        self.windowTextColorLayout.addWidget(self.windowTextColorLine, 1, 1, 1, 1)
        self.windowTextColorLayout.addWidget(self.windowTextColorReset, 1, 2, 1, 1)
        # adds to sublayout

        self.baseColorLayout = QGridLayout()
        # sublayout for the base color 
        self.baseColorLabel = QLabel("Base Color")
        # label for base color
        self.baseColorLabel.setToolTip("Changes the color of element backgrounds")
        # tooltip
        self.baseColorLine = QLineEdit()
        # lineedit for base color
        self.baseColorPicker = QPushButton()
        # picker button for base color
        self.baseColorPicker.clicked.connect(lambda: self.colorPick("Base", self.baseColorLine.text().strip()))
        # clicking opens the color picker
        self.baseColorReset = QPushButton("⟲")
        # button to reset the color to default values
        self.baseColorReset.clicked.connect(lambda: self.uiColorFunction("Base", self.defaultColorDict["Base"]))
        # clicking calls the color function with default value

        self.baseColorLayout.addWidget(self.baseColorLabel, 0, 0, 1, 2)
        self.baseColorLayout.addWidget(self.baseColorPicker, 1, 0, 1, 1)
        self.baseColorLayout.addWidget(self.baseColorLine, 1, 1, 1, 1)
        self.baseColorLayout.addWidget(self.baseColorReset, 1, 2, 1, 1)
        # adds to sublayout

        self.textColorLayout = QGridLayout()
        # sublayout for the text color
        self.textColorLabel = QLabel("Text Color")
        # label for text color
        self.textColorLabel.setToolTip("Changes the color of text inside fields/elements")
        # tooltip
        self.textColorLine = QLineEdit()
        # lineedit for text color
        self.textColorPicker = QPushButton()
        # picker button for text color
        self.textColorPicker.clicked.connect(lambda: self.colorPick("Text", self.textColorLine.text().strip()))
        # clicking opens the color picker
        self.textColorReset = QPushButton("⟲")
        # button to reset the color to default values
        self.textColorReset.clicked.connect(lambda: self.uiColorFunction("Text", self.defaultColorDict["Text"]))
        # clicking calls the color function with default value

        self.textColorLayout.addWidget(self.textColorLabel, 0, 0, 1, 2)
        self.textColorLayout.addWidget(self.textColorPicker, 1, 0, 1, 1)
        self.textColorLayout.addWidget(self.textColorLine, 1, 1, 1, 1)
        self.textColorLayout.addWidget(self.textColorReset, 1, 2, 1, 1)
        # adds to sublayout

        self.accentColorLayout = QGridLayout()
        # sublayout for the accent color
        self.accentColorLabel = QLabel("Accent Color")
        # label for accent color
        self.accentColorLabel.setToolTip("Changes the color of activated elements (buttons, input fields, etc)")
        # tooltip
        self.accentColorLine = QLineEdit()
        # lineedit for accent color
        self.accentColorPicker = QPushButton()
        # picker button for accent color
        self.accentColorPicker.clicked.connect(lambda: self.colorPick("Accent", self.accentColorLine.text().strip()))
        # clicking opens the color picker
        self.accentColorReset = QPushButton("⟲")
        # button to reset the color to default values
        self.accentColorReset.clicked.connect(lambda: self.uiColorFunction("Accent", self.defaultColorDict["Accent"]))
        # clicking calls the color function with default value

        self.accentColorLayout.addWidget(self.accentColorLabel, 0, 0, 1, 2)
        self.accentColorLayout.addWidget(self.accentColorPicker, 1, 0, 1, 1)
        self.accentColorLayout.addWidget(self.accentColorLine, 1, 1, 1, 1)
        self.accentColorLayout.addWidget(self.accentColorReset, 1, 2, 1, 1)
        # adds to sublayout

        self.highlightColorLayout = QGridLayout()
        # sublayout for the highlight color
        self.highlightColorLabel = QLabel("Highlight Color")
        # label for highlight color
        self.highlightColorLabel.setToolTip("Changes the color of highlighted text")
        # tooltip
        self.highlightColorLine = QLineEdit()
        # lineedit for highlight color
        self.highlightColorPicker = QPushButton()
        # picker button for highlight color
        self.highlightColorPicker.clicked.connect(lambda: self.colorPick("Highlight", self.highlightColorLine.text().strip()))
        # clicking opens the color picker
        self.highlightColorReset = QPushButton("⟲")
        # button to reset the color to default values
        self.highlightColorReset.clicked.connect(lambda: self.uiColorFunction("Highlight", self.defaultColorDict["Highlight"]))
        # clicking calls the color function with default value

        self.highlightColorLayout.addWidget(self.highlightColorLabel, 0, 0, 1, 2)
        self.highlightColorLayout.addWidget(self.highlightColorPicker, 1, 0, 1, 1)
        self.highlightColorLayout.addWidget(self.highlightColorLine, 1, 1, 1, 1)
        self.highlightColorLayout.addWidget(self.highlightColorReset, 1, 2, 1, 1)
        # adds to sublayout

        self.buttonTextColorLayout = QGridLayout()
        # sublayout for the button text color
        self.buttonTextColorLabel = QLabel("Button Text Color")
        # label for button text color
        self.buttonTextColorLabel.setToolTip("Changes the color of the text inside buttons")
        # tooltip
        self.buttonTextColorLine = QLineEdit()
        # lineedit for button text
        self.buttonTextColorPicker = QPushButton()
        # picker button for button text color
        self.buttonTextColorPicker.clicked.connect(lambda: self.colorPick("ButtonText", self.buttonTextColorLine.text().strip()))
        # clicking opens the color picker
        self.buttonTextColorReset = QPushButton("⟲")
        # button to reset the color to default values
        self.buttonTextColorReset.clicked.connect(lambda: self.uiColorFunction("ButtonText", self.defaultColorDict["ButtonText"]))
        # clicking calls the color function with default value

        self.buttonTextColorLayout.addWidget(self.buttonTextColorLabel, 0, 0, 1, 2)
        self.buttonTextColorLayout.addWidget(self.buttonTextColorPicker, 1, 0, 1, 1)
        self.buttonTextColorLayout.addWidget(self.buttonTextColorLine, 1, 1, 1, 1)
        self.buttonTextColorLayout.addWidget(self.buttonTextColorReset, 1, 2, 1, 1)
        # adds to sublayout
        
        self.p3LeftSideConfig.addLayout(self.windowColorLayout)
        self.p3LeftSideConfig.addLayout(self.windowTextColorLayout)
        self.p3LeftSideConfig.addLayout(self.baseColorLayout)
        self.p3LeftSideConfig.addLayout(self.textColorLayout)
        self.p3LeftSideConfig.addLayout(self.accentColorLayout)
        self.p3LeftSideConfig.addLayout(self.highlightColorLayout)
        self.p3LeftSideConfig.addLayout(self.buttonTextColorLayout)
        # adds sublayouts

    ### Page Three Middle Config ###

        # self.chartFontSizeLayout = QGridLayout()
        # sublayout for the chart font size
        # self.chartFontSizeLabel = QLabel("Chart Font Size")
        # label for chart font size
        # self.chartFontSizeLabel.setToolTip("Changes the size of the font used inside charts")
        # tooltip
        # self.chartFontSizeLine = QLineEdit()
        # lineedit for chart font size
        # self.chartFontSizeLine.editingFinished.connect(lambda: self.uiChartFunction("ChartFont", self.chartFontSizeLine.text().strip()))
        # done editing -> calls modifier
        # self.chartFontSizeLine.setFixedSize(145, 30)
        # fixed size
        # self.chartFontSizeLine.setValidator(self.top100Validator)
        # keeps to integers only, between 0-100

        # self.chartFontSizeLayout.addWidget(self.chartFontSizeLabel, 0, 0, 1, 2)
        # self.chartFontSizeLayout.addWidget(self.chartFontSizeLine, 1, 0, 1, 2)
        # adds to sublayout

        self.chartBarSizeLayout = QGridLayout()
        # sublayout for the chart bar thickness
        self.chartBarSizeLabel = QLabel("Chart Bar Thickness")
        # label for chart bar thickness
        self.chartBarSizeLabel.setToolTip("Changes the thickness of the bars in bar charts\nNote that it's relative, and they're scaled to fit by default\nDefault: 0.35, recommended range: 0.20 ~ 1.5")
        # tooltip
        self.chartBarSizeLine = QLineEdit()
        # lineedit for chart bar thickness
        self.chartBarSizeLine.editingFinished.connect(lambda: self.uiChartFunction("BarSize", self.chartBarSizeLine.text().strip()))
        # done editing -> calls modifier
        self.chartBarSizeLine.setFixedSize(145, 30)
        # fixed size
        self.chartBarSizeLine.setValidator(self.top100Validator)
        # keeps to integers only, between 0-100

        self.chartBarSizeLayout.addWidget(self.chartBarSizeLabel, 0, 0, 1, 2)
        self.chartBarSizeLayout.addWidget(self.chartBarSizeLine, 1, 0, 1, 2)
        # adds to sublayout

        # self.p3MiddleConfig.addLayout(self.chartFontSizeLayout)
        self.p3MiddleConfig.addLayout(self.chartBarSizeLayout)
        # adds sublayouts

    ### Page Three Right Config ###

        self.chartBarColorLayout = QGridLayout()
        # sublayout for the chart bar color
        self.chartBarColorLabel = QLabel("Bar Color")
        # label for chart bar color
        self.chartBarColorLabel.setToolTip("Changes the color of the bars in the bar charts")
        # tooltip
        self.chartBarColorLine = QLineEdit()
        # lineedit for chart bar color
        self.chartBarColorPicker = QPushButton()
        # picker button for chart bar color
        self.chartBarColorPicker.clicked.connect(lambda: self.colorPick("ChartBar", self.chartBarColorLine.text().strip()))
        # clicking opens the color picker
        self.chartBarColorReset = QPushButton("⟲")
        # button to reset the color to default values
        self.chartBarColorReset.clicked.connect(lambda: self.uiColorFunction("ChartBar", self.defaultColorDict["ChartBar"]))
        # clicking calls the color function with default value

        self.chartBarColorLayout.addWidget(self.chartBarColorLabel, 0, 0, 1, 2)
        self.chartBarColorLayout.addWidget(self.chartBarColorPicker, 1, 0, 1, 1)
        self.chartBarColorLayout.addWidget(self.chartBarColorLine, 1, 1, 1, 1)
        self.chartBarColorLayout.addWidget(self.chartBarColorReset, 1, 2, 1, 1)
        # adds to sublayout

        self.chartTextColorLayout = QGridLayout()
        # sublayout for the chart text color
        self.chartTextColorLabel = QLabel("Chart Text Color")
        # label for chart text color
        self.chartTextColorLabel.setToolTip("Changes the color of the chart texts")
        # tooltip
        self.chartTextColorLine = QLineEdit()
        # lineedit for chart text color
        self.chartTextColorPicker = QPushButton()
        # picker button for chart text color
        self.chartTextColorPicker.clicked.connect(lambda: self.colorPick("ChartText", self.chartTextColorLine.text().strip()))
        # clicking opens the color picker
        self.chartTextColorReset = QPushButton("⟲")
        # button to reset the color to default values
        self.chartTextColorReset.clicked.connect(lambda: self.uiColorFunction("ChartText", self.defaultColorDict["ChartText"]))
        # clicking calls the color function with default value

        self.chartTextColorLayout.addWidget(self.chartTextColorLabel, 0, 0, 1, 2)
        self.chartTextColorLayout.addWidget(self.chartTextColorPicker, 1, 0, 1, 1)
        self.chartTextColorLayout.addWidget(self.chartTextColorLine, 1, 1, 1, 1)
        self.chartTextColorLayout.addWidget(self.chartTextColorReset, 1, 2, 1, 1)
        # adds to sublayout
        
        self.chartLineColorLayout = QGridLayout()
        # sublayout for the chart lines' color
        self.chartLineColorLabel = QLabel("Chart Line Color")
        # label for chart line color
        self.chartLineColorLabel.setToolTip("Changes the color of the outlines of the charts/overview pages")
        # tooltip
        self.chartLineColorLine = QLineEdit()
        # lineedit for chart line color
        self.chartLineColorPicker = QPushButton()
        # picker button for chart line color
        self.chartLineColorPicker.clicked.connect(lambda: self.colorPick("ChartLines", self.chartLineColorLine.text().strip()))
        # clicking opens the color picker
        self.chartLineColorReset = QPushButton("⟲")
        # button to reset the color to default values
        self.chartLineColorReset.clicked.connect(lambda: self.uiColorFunction("ChartLines", self.defaultColorDict["ChartLines"]))
        # clicking calls the color function with default value

        self.chartLineColorLayout.addWidget(self.chartLineColorLabel, 0, 0, 1, 2)
        self.chartLineColorLayout.addWidget(self.chartLineColorPicker, 1, 0, 1, 1)
        self.chartLineColorLayout.addWidget(self.chartLineColorLine, 1, 1, 1, 1)
        self.chartLineColorLayout.addWidget(self.chartLineColorReset, 1, 2, 1, 1)
        # adds to sublayout

        self.chartGridColorLayout = QGridLayout()
        # sublayout for the chart grids' color
        self.chartGridColorLabel = QLabel("Chart Grid Color")
        # label for chart line color
        self.chartGridColorLabel.setToolTip("Changes the color of the chart grids")
        # tooltip
        self.chartGridColorLine = QLineEdit()
        # lineedit for chart line color
        self.chartGridColorPicker = QPushButton()
        # picker button for chart line color
        self.chartGridColorPicker.clicked.connect(lambda: self.colorPick("ChartGrids", self.chartGridColorLine.text().strip()))
        # clicking opens the color picker
        self.chartGridColorReset = QPushButton("⟲")
        # button to reset the color to default values
        self.chartGridColorReset.clicked.connect(lambda: self.uiColorFunction("ChartGrids", self.defaultColorDict["ChartGrids"]))
        # clicking calls the color function with default value

        self.chartGridColorLayout.addWidget(self.chartGridColorLabel, 0, 0, 1, 2)
        self.chartGridColorLayout.addWidget(self.chartGridColorPicker, 1, 0, 1, 1)
        self.chartGridColorLayout.addWidget(self.chartGridColorLine, 1, 1, 1, 1)
        self.chartGridColorLayout.addWidget(self.chartGridColorReset, 1, 2, 1, 1)
        # adds to sublayout

        self.chartFaceColorLayout = QGridLayout()
        # sublayout for the chart faces' color
        self.chartFaceColorLabel = QLabel("Chart Face Color")
        # label for chart line color
        self.chartFaceColorLabel.setToolTip("Changes the color of the chart background")
        # tooltip
        self.chartFaceColorLine = QLineEdit()
        # lineedit for chart line color
        self.chartFaceColorPicker = QPushButton()
        # picker button for chart line color
        self.chartFaceColorPicker.clicked.connect(lambda: self.colorPick("ChartFace", self.chartFaceColorLine.text().strip()))
        # clicking opens the color picker
        self.chartFaceColorReset = QPushButton("⟲")
        # button to reset the color to default values
        self.chartFaceColorReset.clicked.connect(lambda: self.uiColorFunction("ChartFace", self.defaultColorDict["ChartFace"]))
        # clicking calls the color function with default value

        self.chartFaceColorLayout.addWidget(self.chartFaceColorLabel, 0, 0, 1, 2)
        self.chartFaceColorLayout.addWidget(self.chartFaceColorPicker, 1, 0, 1, 1)
        self.chartFaceColorLayout.addWidget(self.chartFaceColorLine, 1, 1, 1, 1)
        self.chartFaceColorLayout.addWidget(self.chartFaceColorReset, 1, 2, 1, 1)
        # adds to sublayout

        self.chartTrueColorLayout = QGridLayout()
        # sublayout for the chart True color
        self.chartTrueColorLabel = QLabel("Pie True Color")
        # label for chart line color
        self.chartTrueColorLabel.setToolTip("Changes the color of the pie charts' 'True' values")
        # tooltip
        self.chartTrueColorLine = QLineEdit()
        # lineedit for chart line color
        self.chartTrueColorPicker = QPushButton()
        # picker button for chart line color
        self.chartTrueColorPicker.clicked.connect(lambda: self.colorPick("ChartTrue", self.chartTrueColorLine.text().strip()))
        # clicking opens the color picker
        self.chartTrueColorReset = QPushButton("⟲")
        # button to reset the color to default values
        self.chartTrueColorReset.clicked.connect(lambda: self.uiColorFunction("ChartTrue", self.defaultColorDict["ChartTrue"]))
        # clicking calls the color function with default value

        self.chartTrueColorLayout.addWidget(self.chartTrueColorLabel, 0, 0, 1, 2)
        self.chartTrueColorLayout.addWidget(self.chartTrueColorPicker, 1, 0, 1, 1)
        self.chartTrueColorLayout.addWidget(self.chartTrueColorLine, 1, 1, 1, 1)
        self.chartTrueColorLayout.addWidget(self.chartTrueColorReset, 1, 2, 1, 1)
        # adds to sublayout

        self.chartFalseColorLayout = QGridLayout()
        # sublayout for the chart False color
        self.chartFalseColorLabel = QLabel("Pie False Color")
        # label for chart line color
        self.chartFalseColorLabel.setToolTip("Changes the color of the pie charts' 'False' values")
        # tooltip
        self.chartFalseColorLine = QLineEdit()
        # lineedit for chart line color
        self.chartFalseColorPicker = QPushButton()
        # picker button for chart line color
        self.chartFalseColorPicker.clicked.connect(lambda: self.colorPick("ChartFalse", self.chartFalseColorLine.text().strip()))
        # clicking opens the color picker
        self.chartFalseColorReset = QPushButton("⟲")
        # button to reset the color to default values
        self.chartFalseColorReset.clicked.connect(lambda: self.uiColorFunction("ChartFalse", self.defaultColorDict["ChartFalse"]))
        # clicking calls the color function with default value

        self.chartFalseColorLayout.addWidget(self.chartFalseColorLabel, 0, 0, 1, 2)
        self.chartFalseColorLayout.addWidget(self.chartFalseColorPicker, 1, 0, 1, 1)
        self.chartFalseColorLayout.addWidget(self.chartFalseColorLine, 1, 1, 1, 1)
        self.chartFalseColorLayout.addWidget(self.chartFalseColorReset, 1, 2, 1, 1)
        # adds to sublayout

        self.p3RightSideConfig.addLayout(self.chartBarColorLayout)
        self.p3RightSideConfig.addLayout(self.chartTextColorLayout)
        self.p3RightSideConfig.addLayout(self.chartLineColorLayout)
        self.p3RightSideConfig.addLayout(self.chartGridColorLayout)
        self.p3RightSideConfig.addLayout(self.chartFaceColorLayout)
        self.p3RightSideConfig.addLayout(self.chartTrueColorLayout)
        self.p3RightSideConfig.addLayout(self.chartFalseColorLayout)
        # adds sublayouts

    ### Page Three Layout Placement ###

        self.p3TopLabelLayout.addStretch(1)
        self.p3TopLabelLayout.addWidget(self.p3LeftSideLabel, alignment=Qt.AlignmentFlag.AlignCenter)
        self.p3TopLabelLayout.addStretch(1)
        self.p3TopLabelLayout.addWidget(self.p3MiddleLabel, alignment=Qt.AlignmentFlag.AlignCenter)
        self.p3TopLabelLayout.addStretch(1)
        self.p3TopLabelLayout.addWidget(self.p3RightSideLabel, alignment=Qt.AlignmentFlag.AlignCenter)
        self.p3TopLabelLayout.addStretch(1)
        # adds the left middle and right side config labels

        self.pageThreeLayout.addLayout(self.p3TopLabelLayout, 0, 0, 1, 3, alignment=Qt.AlignmentFlag.AlignCenter)
        # adds the top labels
        self.pageThreeLayout.addItem(self.p3TopSpacer, 1, 0, 1, 3, alignment=Qt.AlignmentFlag.AlignCenter)
        # adds the spacer to the top to gap the option labels

        self.pageThreeLayout.addLayout(self.p3LeftSideConfig, 2, 0, alignment=Qt.AlignmentFlag.AlignCenter)
        self.pageThreeLayout.addLayout(self.p3MiddleConfig, 2, 1, alignment=Qt.AlignmentFlag.AlignCenter)
        self.pageThreeLayout.addLayout(self.p3RightSideConfig, 2, 2, alignment=Qt.AlignmentFlag.AlignCenter)
        # adds the left, middle and right side config sections

        self.pageThreeLayout.addItem(self.p3BotSpacer, 3, 0, 1, 3, alignment=Qt.AlignmentFlag.AlignCenter)
        # adds the spacer to the bottom to gap the options and bottom buttons

    ### Page Three Sizing ###

        self.colorLines = [self.windowColorLine, self.windowTextColorLine, self.baseColorLine, self.textColorLine, self.accentColorLine,
                        self.highlightColorLine, self.buttonTextColorLine, self.chartBarColorLine, self.chartTextColorLine,
                        self.chartLineColorLine, self.chartGridColorLine, self.chartFaceColorLine, self.chartTrueColorLine, self.chartFalseColorLine]
        # a list of color-related QEditLines

        self.colorPickers = [self.windowColorPicker, self.windowTextColorPicker, self.baseColorPicker, self.textColorPicker, self.accentColorPicker,
                        self.highlightColorPicker, self.buttonTextColorPicker, self.chartBarColorPicker, self.chartTextColorPicker,
                        self.chartLineColorPicker, self.chartGridColorPicker, self.chartFaceColorPicker, self.chartTrueColorPicker, self.chartFalseColorPicker]
        # a list of color picker QPushButtons

        self.colorResets = [self.windowColorReset, self.windowTextColorReset, self.baseColorReset, self.textColorReset, self.accentColorReset,
                        self.highlightColorReset, self.buttonTextColorReset, self.chartBarColorReset, self.chartTextColorReset,
                        self.chartLineColorReset, self.chartGridColorReset, self.chartFaceColorReset, self.chartTrueColorReset, self.chartFalseColorReset]
        # a list of color reset QPushButtons

        for line in self.colorLines:
        # goes through the hex code line list
            line.setFixedSize(145, 30)
            # applies the same size
            line.setToolTip("Currently applied color")
            # applies the same tooltip
            line.setReadOnly(True)
            # enforces read-only (editing directly not supported)

        for button in self.colorPickers:
        # goes through the picker button list
            button.setFixedSize(30, 30)
            # applies the same size
            button.setToolTip("Open the color picker")
            # applies the same tooltip

        for button in self.colorResets:
        # goes through the reset button list
            button.setFixedSize(30, 30)
            # applies the same size
            button.setToolTip("Reset to default color")
            # applies the same tooltip

    ### Variables ###

        self.colorElementMap: dict[str, dict[str, QPushButton | QLineEdit | QPalette.ColorRole | None]] = {
            "Window": {"picker": self.windowColorPicker, "line": self.windowColorLine, "colorRole": QPalette.ColorRole.Window},
            "WindowText": {"picker": self.windowTextColorPicker, "line": self.windowTextColorLine, "colorRole": QPalette.ColorRole.WindowText},
            "Base": {"picker": self.baseColorPicker, "line": self.baseColorLine, "colorRole": QPalette.ColorRole.Base},
            "Text": {"picker": self.textColorPicker, "line": self.textColorLine, "colorRole": QPalette.ColorRole.Text},
            "Accent": {"picker": self.accentColorPicker, "line": self.accentColorLine, "colorRole": QPalette.ColorRole.Accent},
            "Highlight": {"picker": self.highlightColorPicker, "line": self.highlightColorLine, "colorRole": QPalette.ColorRole.Highlight},
            "ButtonText": {"picker": self.buttonTextColorPicker, "line": self.buttonTextColorLine, "colorRole": QPalette.ColorRole.ButtonText},
            "ChartBar": {"picker": self.chartBarColorPicker, "line": self.chartBarColorLine, "colorRole": None},
            "ChartText": {"picker": self.chartTextColorPicker, "line": self.chartTextColorLine, "colorRole": None},
            "ChartLines": {"picker": self.chartLineColorPicker, "line": self.chartLineColorLine, "colorRole": None},
            "ChartGrids": {"picker": self.chartGridColorPicker, "line": self.chartGridColorLine, "colorRole": None},
            "ChartFace": {"picker": self.chartFaceColorPicker, "line": self.chartFaceColorLine, "colorRole": None},
            "ChartTrue": {"picker": self.chartTrueColorPicker, "line": self.chartTrueColorLine, "colorRole": None},
            "ChartFalse": {"picker": self.chartFalseColorPicker, "line": self.chartFalseColorLine, "colorRole": None},
        }
        # a map of color element names to their picker button and line

        self.spotifyZips = {}
        # dict to store references to Spotify .zip files and their paths
        self.dsiExportDate = None
        # timestamp to show when the last DSI export was performed

        self.selectedStartDate = None
        self.selectedEndDate = None
        # end and start date timestamps

        self.saveKeybind = QShortcut(QKeySequence("Ctrl+S"), self)
        # stores a keybind for Ctrl + S
        self.saveKeybind.activated.connect(lambda: self.shaConfigWrite(True))
        # pressing Ctrl + S calls the config write function

    ### Signal Connects ###

        self.labelSwap.connect(self.statusLabelSwap)
        # connects the pyqt signal to the function responsible for swapping the status label
        self.chartSignal.connect(self.startCharterWindow)
        # connects the pyqt signal to the function responsible for starting the charter window
        self.saveConfigSignal.connect(lambda: self.shaConfigWrite(True))
        # connects the save config signal to the config writer function

    ### Button Connects ###

        self.leftBottomButton.clicked.connect(lambda: print("yo"))
        # does nothing functional (yet?)
        self.startButton.clicked.connect(self.startSHAprocess)
        # connects the buttons to their commands
        self.folderButton.clicked.connect(lambda: os.startfile(configFolderPath))
        # opens the directory where the files need to go to)

    ### Run ###

        QTimer.singleShot(50, self.checkUpdate)
        # runs the update check first
        QTimer.singleShot(500, self.shaConfigManager)
        # runs the SHA configuration manager when the UI is done loading
        QTimer.singleShot(750, self.startProgressWindow)
        # runs the progress window starter after a small amount of time

### Status Label Swap ###

    def statusLabelSwap(self, text: str):
        """Function to change the current status label"""
        self.statusLabel.setText(text)
        # sets the text to match

### Page Mover ###

    def mainPageMover(self, direction: str):
        """Function to change the current main page view"""

        if not 3 >= self.currentMainPage >= 1:
        # if the main page isn't between 1 and 3 (inclusive) somehow
            self.currentMainPage = 2
            # overrides to 2

        if direction == "Left":
        # moving left
            self.currentMainPage -= 1
            # subtracts one
            self.pageRightButton.setEnabled(True)
            # forces the right button to be enabled (if going left, right must be available)
            if self.currentMainPage == 1:
            # if that results in the page being 1 (left)
                self.pageLeftButton.setEnabled(False)
                # disables the left button (can't go further left)
        else:
        # moving right
            self.currentMainPage += 1
            # adds one
            self.pageLeftButton.setEnabled(True)
            # forces the left button to be enabled (if going right, left must be available)
            if self.currentMainPage == 3:
            # if that results in the page being 3 (right)
                self.pageRightButton.setEnabled(False)
                # disables the right button (can't go further right)

        self.mainPageStack.setCurrentWidget(self.pageNumWidgetDict[self.currentMainPage])
        # sets the current widget to the dictionary-matched number (1, 2, 3)
        self.pageIndicatorLabel.setText(f"{self.pageNumLabelDict[self.currentMainPage]}")
        # sets the page indicator text to display the matching text

        if self.pageLeftButton.isEnabled():
        # if the button isn't off
            self.pageLeftButton.setToolTip(self.pageNumLabelDict[self.currentMainPage - 1])
            # sets the tooltip to match the name of the page to the left of the active page
        else:
        # button is off
            self.pageLeftButton.setToolTip("No more pages to travel to")
            # tooltip

        if self.pageRightButton.isEnabled():
        # if the button isn't off
            self.pageRightButton.setToolTip(self.pageNumLabelDict[self.currentMainPage + 1])
            # sets the tooltip to match the name of the page to the right of the active page
        else:
        # button is off
            self.pageRightButton.setToolTip("No more pages to travel to")
            # tooltip

### Update Check ###

    def checkUpdate(self):
        """Function that checks if there's a new version of the program"""

        try:
        # try, may kaboom
            gitTags = requests.get(
                gURL,
                headers={"User-Agent": "SHA"},
                timeout=5)
            # the request to get the github tags

            if gitTags.status_code == 200:
            # 200 is all good
                tags = gitTags.json()
                # grabs the json dictionary

                latestTagRaw = str(tags[0]["name"])
                # grabs the 0th element's name (latest)
                latestTag = latestTagRaw.replace("v", "").strip()
                # strips the v(ersion) identifier, cleans up
                latestVersion = tuple(int(x) for x in latestTag.split("."))
                # splits the latest tag into a tuple of date elements (year num, month, day, hour/min)
                installedVersion = tuple(int(x) for x in self.version.split("."))
                # splits the current tag into a tuple of date elements

                if latestVersion > installedVersion:
                # latest is higher than current -> update
                    latestURL = "https://github.com/EllEff-Git/Spotify-Analyzer/releases/latest"
                    # the URL to set
                    self.versionTag.setText(
                        f'SHA v{self.version}<br>'
                        f'Update available: '
                        f'<a href="{latestURL}">'
                        f'{latestTagRaw}'
                        f'</a>'
                    )
                    # updates text to include a prompt + link to the newest update
                elif latestVersion < installedVersion:
                # if the current is higher than the latest github release (test build)
                    self.versionTag.setText(f"SHA v{self.version}\nBleeding Edge!")
                    # you should never see this, this is a testing tag
                else:
                # if the version == latest
                    self.versionTag.setText(f"SHA v{self.version}\nLatest")
                    # updates text
            else:
            # status code is not 200 (error, something else)
                self.versionTag.setText(f"SHA v{self.version}\nUpdate check failed")
                # error prompt
        except:
        # kaboom
            self.versionTag.setText(f"SHA v{self.version}\nUpdate check failed")
            # error prompt

        self.prerequisiteChecker(False)
        # runs the next stage (check files)

### Chart Modifier ###

    def uiChartFunction(self, element: str, modifier: str):
        """Function to modify chart-related UI elements and the dictionary"""

        try:
        # try, may kaboom
            modifier = float(modifier)
            # converts the (string) to a float
        except:
        # kaboom
            return
            # stops (doesn't save)

        self.colorDict[element] = modifier
        # sets the element's modifier to match

### Color Setter ###

    def uiColorFunction(self, element: str, color: str = None):
        """Function to re-color the UI elements and modify current color dict accordingly"""

        if color:
        # if a color was passed
            if color.startswith("#") and len(color) == 7:
            # if the color fits the hex code requirements (7 length with # starting)
                self.colorDict[element] = color
                # sets the element reference to the new selected color
            elif not color.startswith("#") and len(color) == 6:
            # if the color fits the non-hex code requirements (6 length with no # starting)
                color = f"#{color}"
                # adds the # prefix to form a hex code
                self.colorDict[element] = color
                # sets the element reference to the new selected color

        if element == "All":
        # if requesting to set ALL color elements' colors (startup, full refresh)
            for name, nameDict in self.colorElementMap.items():
            # cycles through the element map's items (elements and dictionaries)
                setColor = self.colorDict[name]
                # grabs the color hex of the matching element by name
                setPicker = nameDict["picker"]
                # grabs the picker button reference
                setPicker.setStyleSheet(f"background-color: {setColor};")
                # sets the color of the picker button
                setLine = nameDict["line"]
                # grabs the lineedit reference
                setLine.setText(setColor)
                # sets the color hex code in the lineedit field
                self.colorPaletteElements(name, setColor)
                # calls the palette updater to set the matching element to that color
        else:
        # if requesting a specific one
            if not color:
            # if a color wasn't passed
                color = self.colorDict[element]
                # grabs the color from the existing colors
            setPicker = self.colorElementMap[element]["picker"]
            # grabs the picker button reference
            setPicker.setStyleSheet(f"background-color: {color};")
            # sets the color of the picker button
            setLine = self.colorElementMap[element]["line"]
            # grabs the lineedit reference
            setLine.setText(color)
            # sets the color hex code in the lineedit field
            self.colorPaletteElements(element, color)
            # calls the palette updater to set the matching element to that color
            
        self.labelSwap.emit("Please configure your Spotify Analyser options\nFor any extra information, hover over any text field!")
        # user inform label swap to informative
        self.show()
        # once the UI is done being recolored, enable display

### Apply Color To Elements ###

    def colorPaletteElements(self, element: str, color: str):
        """Function to color the UI elements according to the desired color"""
        try:
        # try, may kaboom
            if self.colorElementMap[element].get("colorRole"):
            # if the given element has a QPalette.ColorRole entry (None for other elements)
                self.uiPalette.setColor(self.colorElementMap[element]["colorRole"], QColor(color))
                # grabs the color role entry and color, updates the reference palette color
                self.setPalette(self.uiPalette)
                # applies the reference palette to the whole window
        except:
        # kaboom
            pass
            # does nothing (can't really do anything, never had this happen anyway)

### Startup ###

    def prerequisiteChecker(self, rerun: bool):
        """Function to perform pre-start checks"""

        if not rerun:
        # re-run means it's running as a zip file checker
            if os.path.isfile(dsiTotalTimePath):
            # if the totalTimes.json file exists at all
                try:
                # try, may kaboom
                    with open(dsiTotalTimePath, "r", encoding="utf-8") as dsiT:
                    # opens the file
                        dsiTimes = dict(json.load(dsiT))
                        # loads to variable
                        self.dsiExportDate = datetime.datetime.fromtimestamp(dsiTimes.get("timestamp", None))
                        # grabs the timestamp when it was written (if it exists)
                except:
                # kaboom
                    pass
                    # non-essential QoL feature, can skip

        if self.dsiExportDate:
        # if the stamp was set correctly
            dsiStamp = StageFourStrftimeHelper(self.dsiExportDate)
            # calls the strftime function to convert the export date to the matching format
            dsiHoverStamp = pd.Timestamp(self.dsiExportDate).strftime(" %H:%M:%S").replace(" 0", " ").strip()
            # turns the export date into hours:minutes:seconds to display in the hover
            self.dsiExportDateLabel.setText(f"Last: {dsiStamp}")
            # sets the label text to match
            self.dsiExportDateLabel.setToolTip(f"Exact: {dsiHoverStamp}\nThe last time a DSI export was performed (according to existing files)")
            # sets the tooltip text to match

        self.spotifyZips = selectDataZip()
        # runs the zip selector, which returns the zip file path(s)

        if len(self.spotifyZips) > 0:
        # if there's at least 1 zip file found
            for zipfile in self.spotifyZips.keys():
            # goes through the dictionary's file names
                self.fileSelectOptions.append(zipfile)
                # adds each file's name to the list of options

        if len(self.fileSelectOptions) > 0:
        # if the list has more than 0 items
            lastFile = self.fileSelectOptions.pop(len(self.fileSelectOptions) - 1)
            # grabs the last file, removes from options
            self.fileSelectDrop.addItem(lastFile)
            # sets the last element as the default selection

            if len(self.fileSelectOptions) > 0:
            # if it's still more than 0 items long (more than 1 file existed in total)
                self.fileSelectDrop.addItems(self.fileSelectOptions)
                # adds all the rest
        else:
        # list has 0 items
            self.missingHistoryFile()
            # calls the missing history file prompt function
            
        if not rerun:
        # re-run means it's running as a zip file checker
            self.summaryValidCheck()
            # runs the next part (checks the summary status)

### Missing Streaming History File ###

    def missingHistoryFile(self):
        """Function to display a warning about missing history file(s)"""

        ab = QMessageBox.question(self, "No Streaming History File!", 
            f"No Spotify streaming history file found!\nPlease ensure the 'my_spotify_data.zip' file is placed in:\n '{configFolderPath}'!\n\nYou can press the '...' button next to 'Start' to open the correct folder",
            QMessageBox.StandardButton.Ok, QMessageBox.StandardButton.Ok)
        # prompts user to inform of missing file
        if ab == QMessageBox.StandardButton.Ok:
        # when user closes window
            return
            # stops

### Open Calendar Window ###

    def openCalendarView(self, button: RichPushButton, mouseButton: str):
        """Function that opens/acts on the respective calendar view for date selection based on button press"""

        if mouseButton == "Right":
        # right mouse button = reset calendar date

            if button == self.dateStartCalendarButton:
            # start date calendar
                self.dateStartCalendarButton.setText("")
                # resets the text
            elif button == self.dateEndCalendarButton:
            # end date calendar
                self.dateEndCalendarButton.setText("")
                # resets the text
            return
            # stops (doesn't proceed to open the calendar)

        if button == self.dateStartCalendarButton:
        # not right click for start date calendar
            self.dateStartCalendarWindow.open()
            # runs (starts) the window
        elif button == self.dateEndCalendarButton:
        # not right click for end date calendar
            self.dateEndCalendarWindow.open()
            # runs (starts) the window

### Check Summary Pre-requisites

    def summaryValidCheck(self):
        """Function to check if a summary-only run can be done"""

        if os.path.exists(finalCsvPath):
        # checks if the prerequisite file exists for summary-only run
            self.summaryValid = True
            # sets the boolean to True, allowing summary-only runs
            self.summaryCheck.setEnabled(True)
            self.chartOnlyCheck.setEnabled(True)
            # enables the checkboxes

### SHA Config ###

    def shaConfigManager(self):
        """Function that manages the SHA configuration"""
        global shaConfig
        # global -> local

        self.labelSwap.emit("Checking SHA configuration...")
        # user inform

        if os.path.exists(shaConfigPath):
        # if the config file exists
            try:
            # tries to read the config file (try because it could fail)
                with open(shaConfigPath, "r", encoding="utf-8") as shaCfg:
                # opens the SHA config
                    shaConfig = json.load(shaCfg)
                    # stores the loaded config
                    self.shaConfigRead()
                    # runs the config reader
            except:
            # if the file can't be found/opened
                self.shaConfigRun()
                # runs the configuration
        else:
        # file doesn't exist
            self.shaConfigRun()
            # runs the configuration

    def shaConfigRead(self):
        """Function that reads the config file"""
        global cfgPlatform, cfgStartReason, cfgEndReason, cfgShuffle, cfgSkipped, cfgOffline, runCharter, dsiExport, useFullPeriod, yearsAvailable, dateFormat
        global topSelectionType, topTrackCount, topTimeFormat, topArtistCount, topAlbumCount, topMonthCount, topYearCount, topHistoricalCount, individualMonths
        global individualQuarters, topQuarterCount, useCustomPeriod
        # global -> local

        cfgPlatform = bool(shaConfig.get("platform", False))
        cfgStartReason = bool(shaConfig.get("startR", False))
        cfgEndReason = bool(shaConfig.get("endR", False))
        cfgShuffle = bool(shaConfig.get("shuffle", False))
        cfgSkipped = bool(shaConfig.get("skipped", False))
        cfgOffline = bool(shaConfig.get("offline", False))
        # left side config options

        topSelectionType = str(shaConfig.get("topSelectionType", "Time"))
        topTimeFormat = str(shaConfig.get("topTimeFormat", "Hours"))
        topTrackCount = int(shaConfig.get("topTrackCount", 25))
        topArtistCount = int(shaConfig.get("topArtistCount", 10))
        topAlbumCount = int(shaConfig.get("topAlbumCount", 15))
        topHistoricalCount = int(shaConfig.get("topHistoryCount", 15))
        # middle config options

        individualMonths = bool(shaConfig.get("individualMonths", False))
        topMonthCount = int(shaConfig.get("topMonthCount", 12))
        individualQuarters = bool(shaConfig.get("individualQuarters", False))
        topQuarterCount = int(shaConfig.get("topQuarterCount", 4))
        topYearCount = int(shaConfig.get("topYearCount", 3))
        useFullPeriod = str(shaConfig.get("fullDates", "Latest"))
        useCustomPeriod = int(shaConfig.get("fullDateP", 50))
        yearsAvailable = list(shaConfig.get("dataYears", []))
        dateFormat = str(shaConfig.get("dateFormat", "Day"))
        # right side config options

        spotifyFile = str(shaConfig.get("spotifyFile", None))
        # the spotify file, if one exists
        if spotifyFile and spotifyFile in self.fileSelectOptions:
        # if there's a file selected and it matches one of the filenames in the list (selected is removed)
            self.fileSelectDrop.setCurrentText(spotifyFile)
            # sets the file selector dropdown to match the last used one

        runCharter = bool(shaConfig.get("runCharter", True))
        dsiExport = bool(shaConfig.get("dsiExport", False))
        # bottom config options

        self.colorConfigRead()
        # runs the color config reader to grab user-customised values

    def shaConfigRun(self):
        """Function that displays the configuration options"""
        global shaConfig
        # global -> local

        if shaConfig is None:
        # if the config doesn't exist yet
            shaConfig = {
                "dsiExport": False,
                "runCharter": True,
                "platform": False,
                "startR": False,
                "endR": False,
                "shuffle": False,
                "skipped": False,
                "offline": False,
                "topSelectionType": "Time",
                "topTimeFormat": "Hours",
                "topTrackCount": 25,
                "topArtistCount": 10,
                "topAlbumCount": 15,
                "topHistoryCount": 15,
                "individualMonths": False,
                "topMonthCount": 12,
                "individualQuarters": False,
                "topQuarterCount": 4,
                "topYearCount": 3,
                "fullDates": "Current",
                "fullDateP": 50,
                "spotifyFile": None,
                "dataYears": [],
                "dateFormat": "Day"
            }
            # forms a new, default configuration

        self.shaConfigRead()
        # runs the config reader -> uses the new variable values -> element matching

    def shaConfigPlace(self):
        """Function that passes read/default values to the option window"""
        global topSelectionType, topTimeFormat, useFullPeriod
        # global -> local

        self.labelSwap.emit("Setting configured options...")
        # user inform

        self.platformCheck.setChecked(cfgPlatform)
        self.startCheck.setChecked(cfgStartReason)
        self.endCheck.setChecked(cfgEndReason)
        self.shuffleCheck.setChecked(cfgShuffle)
        self.skippedCheck.setChecked(cfgSkipped)
        self.offlineCheck.setChecked(cfgOffline)
        # sets the left side variables

        if topSelectionType not in self.topSelectionOptions:
        # if the selection doesn't exist in the list of options
            topSelectionType = self.topSelectionOptions[0]
            # grabs the 0th element to use instead
        self.topSelectionDrop.addItem(topSelectionType)
        # adds the selected item first (to make it default selected)
        self.topSelectionOptions.remove(topSelectionType)
        # removes it from the list of options
        self.topSelectionDrop.addItems(self.topSelectionOptions)
        # adds the remaining items via the list

        if topTimeFormat not in self.topTimeFormatOptions:
        # if the selection doesn't exist in the list of options
            topTimeFormat = self.topTimeFormatOptions[0]
            # grabs the 0th element to use instead
        self.topTimeFormatDrop.addItem(topTimeFormat)
        # adds the selected item first (to make it default selected)
        self.topTimeFormatOptions.remove(topTimeFormat)
        # removes it from the list of options
        self.topTimeFormatDrop.addItems(self.topTimeFormatOptions)
        # adds the remaining items via the list

        self.topTrackLine.setText(str(topTrackCount))
        self.topArtistLine.setText(str(topArtistCount))
        self.topAlbumLine.setText(str(topAlbumCount))
        self.summaryCountLine.setText(str(topHistoricalCount))
        # sets the middle variables

        self.dsiExportCheck.setChecked(dsiExport)
        self.charterCheck.setChecked(runCharter)
        # sets the bottom variables

        if individualMonths:
        # if the boolean is True (individual)
            self.topMonthTypeDrop.addItem("Individual")
            self.topMonthTypeDrop.addItem("Shared")
            # adds in "default" order
        else:
        # boolean is False (shared)
            self.topMonthTypeDrop.addItem("Shared")
            self.topMonthTypeDrop.addItem("Individual")
            # adds in the reverse order

        if individualQuarters:
        # if the boolean is True (individual)
            self.topQuarterTypeDrop.addItem("Individual")
            self.topQuarterTypeDrop.addItem("Shared")
            # adds in "default" order
        else:
        # boolean is False (shared)
            self.topQuarterTypeDrop.addItem("Shared")
            self.topQuarterTypeDrop.addItem("Individual")
            # adds in the reverse order

        self.topMonthCountLine.setText(str(topMonthCount))
        self.topQuarterCountLine.setText(str(topQuarterCount))
        self.topYearLine.setText(str(topYearCount))
        self.useCustomPeriodLine.setText(str(useCustomPeriod))
        # sets the numbers from the config to the edit lines

        if useFullPeriod not in self.useFullPeriodOptions:
        # if the selection doesn't exist in the list of options
            useFullPeriod = self.useFullPeriodOptions[0]
            # grabs the 0th element to use instead
        self.useFullPeriodDrop.addItem(useFullPeriod)
        # adds the selected item first (to make it default selected)
        self.useFullPeriodOptions.remove(useFullPeriod)
        # removes it from the list of options
        self.useFullPeriodDrop.addItems(self.useFullPeriodOptions)
        # adds the remaining items via list

        self.yearOverrideDrop.addItem("-")
        # adds the default selection
        if len(yearsAvailable) > 0:
        # if the list of years has anything
            stringYears = [str(x) for x in yearsAvailable]
            # turns the list of integer years into strings
            self.yearOverrideDrop.addItems(stringYears)
            # adds all the top years from config list
        else:
        # no listed data (not saved (yet))
            self.yearOverrideDrop.setEnabled(False)
            # disables the selection

        selectedNAtimeFormat = self.naTimeFormatOptDict.get(dateFormat, "Day")
        # gets the dictionary value matching the date format (Day -> DD.MM.YYYY, Month -> MM.DD.YYYY, Year -> YYYY.MM.DD)
        try:
        # tries (list remove fail -> valueError -> kaboom)
            self.naTimeFormatOptions.remove(selectedNAtimeFormat)
            # removes that option from the list of options
            self.naTimeFormatDrop.addItem(selectedNAtimeFormat)
            # adds the selected item
        except:
        # if it fails
            None
            # does nothing, uses wrong order
        self.naTimeFormatDrop.addItems(self.naTimeFormatOptions)
        # adds the remaining items from the list of format options (worst case, there's no match -> adds all at once, out of order)

        # self.chartFontSizeLine.setText(str(self.colorDict.get("ChartFont", 14)))
        self.chartBarSizeLine.setText(str(self.colorDict.get("BarSize", 0.35)))
        # sets the chart size variables to text

        self.uiColorFunction("All")
        # runs the next stage (re-color UI)

### SHA Config Writer ###

    def shaConfigWrite(self, write: bool = True):
        """Function that grabs the currently set options and stores them globally + in-file"""
        global shaConfig, cfgPlatform, cfgStartReason, cfgEndReason, cfgShuffle, cfgSkipped, cfgOffline, runCharter, dsiExport, useFullPeriod, useCustomPeriod, dateFormat, yearsAvailable
        global topSelectionType, topTrackCount, topTimeFormat, topArtistCount, topAlbumCount, topMonthCount, topYearCount, topHistoricalCount
        global individualMonths, individualQuarters, topQuarterCount, dateStartOR, dateEndOR, topYearOR
        # global -> local

        runCharter = self.charterCheck.isChecked()
        dsiExport = self.dsiExportCheck.isChecked()
        # grabs the checkbox statuses (bottom)

        cfgPlatform = self.platformCheck.isChecked()
        cfgStartReason = self.startCheck.isChecked()
        cfgEndReason = self.endCheck.isChecked()
        cfgShuffle = self.shuffleCheck.isChecked()
        cfgSkipped = self.skippedCheck.isChecked()
        cfgOffline = self.offlineCheck.isChecked()
        # grabs the checkbox statuses (left)

        for lineedit in [self.topTrackLine, self.topArtistLine, self.topAlbumLine]:
        # goes through every line of the top 250-allowed lines
            self.checkIntValid(lineedit, 250)
            # runs the function to check + enforce the integer validators

        for lineedit in [self.topYearLine, self.summaryCountLine, self.topMonthCountLine, self.topQuarterCountLine, self.useCustomPeriodLine]:
        # goes through every line of the top 100-allowed lines
            self.checkIntValid(lineedit, 100)
            # runs the function to check + enforce the integer validators

        individualMonths = bool(self.topMonthTypeDrop.currentText() == "Individual")
        individualQuarters = bool(self.topQuarterTypeDrop.currentText() == "Individual")
        # checks if the selected month/quarter sorting style matches 'Individual' or not (to get a boolean value)

        topTimeFormat = self.topTimeFormatDrop.currentText()
        topSelectionType = self.topSelectionDrop.currentText()
        useFullPeriod = self.useFullPeriodDrop.currentText()
        # grabs the dropdown texts

        topTrackCount = int(self.topTrackLine.text())
        topArtistCount = int(self.topArtistLine.text())
        topAlbumCount = int(self.topAlbumLine.text())
        topHistoricalCount = int(self.summaryCountLine.text())
        topMonthCount = int(self.topMonthCountLine.text())
        topQuarterCount = int(self.topQuarterCountLine.text())
        topYearCount = int(self.topYearLine.text())
        useCustomPeriod = int(self.useCustomPeriodLine.text())
        # grabs all the qlineedits

        for dateF, longFormat in self.naTimeFormatOptDict.items():
        # goes through the dictionary of options (dateFormat: long format)
            if longFormat == self.naTimeFormatDrop.currentText():
            # when the value (long format, eg. YYYY.MM.DD) matches the current text of the dropdown selection
                dateFormat = dateF
                # sets the global variable to match the key (short name)

        spotifyFile = self.fileSelectDrop.currentText()
        # grabs the currently selected file, saves as the used file

        yearORD = self.yearOverrideDrop.currentText()
        # grabs the current text of the year override 
        if yearORD != "-":
        # anything but the non-option is selected
            topYearOR = int(self.yearOverrideDrop.currentText())
            # grabs the year string, turns to integer

        dateStartOR = self.dateStartCalendarWidget.selectedDate().toPyDate() if self.dateStartCalendarButton.text() != "" else None
        dateEndOR = self.dateEndCalendarWidget.selectedDate().toPyDate() if self.dateEndCalendarButton.text() != "" else None
        # grabs the data inclusion dates if they've been set, None if not

        shaConfig = {
            "platform": cfgPlatform,
            "startR": cfgStartReason,
            "endR": cfgEndReason,
            "shuffle": cfgShuffle,
            "skipped": cfgSkipped,
            "offline": cfgOffline,
            "topSelectionType": topSelectionType,
            "topTrackCount": topTrackCount,
            "topTimeFormat": topTimeFormat,
            "topArtistCount": topArtistCount,
            "topAlbumCount": topAlbumCount,
            "topMonthCount": topMonthCount,
            "topQuarterCount": topQuarterCount,
            "topYearCount": topYearCount,
            "topHistoryCount": topHistoricalCount,
            "individualMonths": individualMonths,
            "individualQuarters": individualQuarters,
            "runCharter": runCharter,
            "dsiExport": dsiExport,
            "fullDates": useFullPeriod,
            "fullDateP": useCustomPeriod,
            "spotifyFile": spotifyFile,
            "dataYears": yearsAvailable,
            "dateFormat": dateFormat
        }
        # forms the configuration based on the user-configured options

        if write:
        # if the write boolean is set (not just updating globals)
            with open(shaConfigPath, "w", encoding="utf-8") as shaCfg:
            # opens the SHA config
                json.dump(shaConfig, shaCfg, indent=3)
                # dumps the config to file

            self.colorConfigWrite()
            # calls the color config write, too, to save all values

            self.labelSwap.emit("Saved configuration!")
            # user inform

### Color Config Read ###

    def colorConfigRead(self):
        """Function that reads the color configuration file"""

        if os.path.isfile(shaColorConfigPath):
        # if the color file exists
            try:
            # try, may kaboom
                with open(shaColorConfigPath, "r", encoding="utf-8") as scc:
                # opens the file
                    self.customColorDict = json.load(scc)
                    # pushes the file contents to variable
            except:
            # kaboom
                pass
                # does nothing

        if not self.customColorDict:
        # if the dictionary hasn't been (re-)defined yet
            self.customColorDict = {
                "Window": self.colorDict["Window"],
                "WindowText": self.colorDict["WindowText"],
                "Base": self.colorDict["Base"],
                "Text": self.colorDict["Text"],
                "Accent": self.colorDict["Accent"],
                "Highlight": self.colorDict["Highlight"],
                "ButtonText": self.colorDict["ButtonText"],
                "ChartBar": "#1db954",
                "ChartText": "#ffffff",
                "ChartLines": "#ffffff",
                "ChartGrids": "#555555",
                "ChartFace": "#1e1e1e",
                "ChartTrue": "#1db954",
                "ChartFalse": "#e23e3e",
                "BarSize": 0.35,
                "ChartFont": 14
            }
            # forms a custom color dictionary with the default values

        self.colorDict = self.customColorDict
        # sets the overarching color dictionary to be the loaded one

        self.shaConfigPlace()
        # runs the config placer to set the UI's values accordingly

### Color Config Write ###

    def colorConfigWrite(self):
        """Function to write the color configuration to file"""

        with open(shaColorConfigPath, "w", encoding="utf-8") as scCfg:
        # opens the SHA config
            json.dump(self.colorDict, scCfg, indent=3)
            # dumps the config to file

### Check Integer Validators ###

    def checkIntValid(self, lineEdit: QLineEdit, cap: int):
        """Function to enforce integer validator rules"""

        try:
        # tries (the line could be empty or int conversion could fail)
            lineText = int(lineEdit.text()) if lineEdit.text().strip() else int(cap / 2)
            # gets the text of the given QLineEdit line, converts to int (defaults to half of max if there's no text)
        except:
        # if there's an error
            lineText = int(cap / 2)
            # uses half instead

        lineText = max(0, min(lineText, cap))
        # ensures the line ends up with *a* valid number, doesn't let it exceed cap
        lineEdit.setText(str(lineText))
        # sets the line text to match the calculated int

### Disable Other Options ###

    def disableOptions(self, preset: str):
        """Function to disable all non-bottom config option checkboxes"""

        checkboxStatus = True
        # default value of True to not brick anything

        if preset == "DSI":
        # if calling for DSI preset (disables top options, since DSI has requirements)
            checkboxStatus = not (self.dsiExportCheck.isChecked())
            # grabs the current bool status, reverses it (if DSI is on, everything under here should be off and vice versa)
            if self.dsiExportCheck.isChecked():
            # if the DSI export is now on, disables the summary and charter-only options
                self.summaryCheck.setChecked(False)
                self.summaryCheck.setEnabled(False)
                self.chartOnlyCheck.setChecked(False)
                self.chartOnlyCheck.setEnabled(False)
                self.charterCheck.setChecked(False)
                self.charterCheck.setEnabled(False)
                # disables the other buttons
                self.labelSwap.emit("DSI Export enabled!\nData formatting options disabled (using DSI preset)")
                # user inform
            else:
            # otherwise releases the summary
                if self.summaryValid:
                # if the summary-/chart-only modes can be enabled
                    self.summaryCheck.setEnabled(True)
                    self.chartOnlyCheck.setEnabled(True)
                    # release
                self.charterCheck.setEnabled(True)
                # re-enables the charter option
                self.labelSwap.emit("DSI Export disabled!\nData formatting options re-enabled")
                # user inform

        elif preset == "Summary":
        # if calling for a summary-only run (can't modify options in this case)
            checkboxStatus = not (self.summaryCheck.isChecked())
            # grabs the current bool status, reverses it (if summary is on, everything under here should be off and vice versa)
            if self.summaryCheck.isChecked():
            # if the summary-only mode is on, disables the DSI export and charter-only options
                self.dsiExportCheck.setChecked(False)
                self.dsiExportCheck.setEnabled(False)
                self.chartOnlyCheck.setChecked(False)
                self.chartOnlyCheck.setEnabled(False)
                # disables the other buttons
                self.labelSwap.emit("Summary-only mode enabled!\nData formatting options disabled (skipping processing)")
                # user inform
            else:
            # otherwise releases export
                self.dsiExportCheck.setEnabled(True)
                # release
                if self.summaryValid:
                # if the summary-/charter-only modes can be enabled
                    self.summaryCheck.setEnabled(True)
                    self.chartOnlyCheck.setEnabled(True)
                    # release
                self.labelSwap.emit("Summary-only mode disabled!\nData formatting options re-enabled")
                # user inform

        elif preset == "Chart":
        # if calling for a charter-only run (can't modify regular options in this case)
            checkboxStatus = not (self.chartOnlyCheck.isChecked())
            # grabs the current bool status, reverses it (if charter is on, everything under here should be off and vice versa)
            if self.chartOnlyCheck.isChecked():
            # if the charter-only mode is now on, disables the DSI export and summary options
                self.dsiExportCheck.setChecked(False)
                self.dsiExportCheck.setEnabled(False)
                self.summaryCheck.setChecked(False)
                self.summaryCheck.setEnabled(False)
                self.charterCheck.setEnabled(False)
                # disables the other buttons
                self.labelSwap.emit("Charter-only mode enabled!\nData formatting options disabled (skipping processing)")
                # user inform
            else:
            # otherwise releases export
                self.dsiExportCheck.setEnabled(True)
                # release
                if self.summaryValid:
                # if the summary-/charter-only modes can be enabled
                    self.summaryCheck.setEnabled(True)
                    self.chartOnlyCheck.setEnabled(True)
                    self.charterCheck.setEnabled(True)
                    # release
                self.labelSwap.emit("Charter-only mode disabled!")
                # user inform

        self.platformCheck.setEnabled(checkboxStatus)
        self.startCheck.setEnabled(checkboxStatus)
        self.endCheck.setEnabled(checkboxStatus)
        self.shuffleCheck.setEnabled(checkboxStatus)
        self.skippedCheck.setEnabled(checkboxStatus)
        self.offlineCheck.setEnabled(checkboxStatus)
        # sets all the user-configurable options on/off based on the status of the special run modes

        QApplication.processEvents()
        # forces the window to redraw (sets the checkboxes accordingly)

### Enable Custom Period Line ###

    def toggleCustomPeriod(self):
        """Function to enable/disable the custom period edit line based on the dropdown selection"""

        if self.useFullPeriodDrop.currentText() == "Threshold":
        # if the dropdown is set to Threshold
            self.useCustomPeriodLine.setEnabled(True)
            # enables the edit line
        else:
        # not set to Threshold (Complete/Latest)
            self.useCustomPeriodLine.setEnabled(False)
            # disables the edit line

### Color Picker ###

    def colorPick(self, element: str, previousColor: str):
        """Function to run the color picker window"""

        colorDialog = QColorDialog(QColor(f"{previousColor}"))
        # creates a color dialog window to pick a color (passes the previous color)

        if colorDialog.exec() == QDialog.DialogCode.Accepted:
        # runs the window, checks for 'result' (how the window was closed)
            pickedColor = colorDialog.selectedColor().name()
            # grabs the color (hex code), if user pressed ok
        else:
        # if user pressed anything but ok (cancel, closed window)
            return
            # stops

        qLine = self.colorElementMap[element]["line"]
        # grabs the QEditLine from the map
        qButton = self.colorElementMap[element]["picker"]
        # grabs the QPushButton from the map

        qLine.setText(pickedColor)
        # updates the text field to the color name (eg. ffee33)
        qButton.setStyleSheet(f"background-color: {pickedColor};")
        # updates the button to match the color

        self.uiColorFunction(element, pickedColor)
        # calls the UI coloring function to update the given element with the new color

### Start SHA Processing ###

    def startSHAprocess(self):
        """Function to transition from config -> SHA work"""

        if self.fileSelectDrop.currentText() == "":
        # if the selection for the streaming history file is blank
            self.missingHistoryFile()
            # calls the missing history file prompt function
            self.labelSwap.emit("Can't start analysing with no file!")
            # user inform
            return
            # stops

        self.shaConfigWrite(False)
        # runs the config writer to grab the most recent config options
        self.labelSwap.emit("Starting SHA...")
        # user inform
        startStage = 0
        # int to start the stage (allows window to hide before starting processing)

        if self.summaryCheck.isChecked():
        # if the summary-only mode is selected
            if self.summaryValid:
            # if the summary-only mode can be ran
                startStage = 4
                # starts at Stage Four (summary)
            else:
            # summary-only can't be ran (no data)
                self.labelSwap.emit("Summary-only mode not available!\nPlease run the program normally at least once to generate required data!")
                # user inform
                return
                # stop

        elif self.dsiExportCheck.isChecked():
        # if DSI export mode is selected
            startStage = 1
            # starts at Stage One (using DSI preset options)
        elif self.chartOnlyCheck.isChecked():
        # charter-only mode is selected
            startStage = 5
            # starts at Stage Five (skips everything, charts)
        else:
        # no override is on, processing with user-config
            startStage = 1
            # starts at Stage One (default start)
        if startStage != 0:
        # if the startStage has been set (not 0 anymore)
            self.shaConfigWrite(True)
            # calls the global re-assigner/config-writer
            spotifyZipPath = Path(os.path.join(configFolderPath, self.fileSelectDrop.currentText()))
            # forms a Path to the currently selected streaming history zip
            self.progressWinUpdate()
            # calls the progress window updater to give it new values
            self.startThreadedProcess(startStage, spotifyZipPath)
            # runs the starter with the given stage
            self.hide()
            # hides main window
            self.progressWindow.show()
            # re-enables the progress window

### Threaded Processing ###

    def startThreadedProcess(self, stage: int, spotifyZip: Path):
        """Function to (re-)start the processing in a thread"""
        if hasattr(self, "processThread"):
        # if the process thread already exists
            self.processThread = None
            # deletes the reference
        self.processThread = threading.Thread(target = stageStarter, args = (stage, spotifyZip), daemon = True)
        # (re-)creates a thread for the actual processing to sit in, so as to not disturb the main UI thread
        self.processThread.start()
        # starts the thread

### Charter Starter ###

    def startCharterWindow(self, excelDict: dict, additional: dict):
        """Function to start the charter window class and pass the parameters from Stage 5"""
        if hasattr(self, "chartWindow"):
        # if the chart window already exists (re-running)
            self.chartWindow.close()
            # closes the window
            self.chartWindow = None
            # deletes the reference
        self.chartWindow = ChartWindow(excelDict, additional, self.colorDict)
        # instantiates the chart window with the dataframes/dict

### Progress Starter ###

    def startProgressWindow(self):
        """Function to start the progress window class and pass the dictionary of customised colors"""
        self.progressWindow = ProgressWindow(self.colorDict)
        # instantiates the progress widnow with the length of tasks to perform + color dictionary
        self.progressWindow.hide()
        # ensures it's hidden right away

### Progress Updater ###

    def progressWinUpdate(self):
        """Function to update the progress window's task length"""
        if self.chartOnlyCheck.isChecked():
        # chart only is only one stage
            taskLength = 1
            # 1 task
        elif self.summaryCheck.isChecked():
        # summary is only one stage
            taskLength = 1
            # 1 task
            if self.charterCheck.isChecked():
            # if charter is enabled after
                taskLength = 2
                # 2 tasks
        elif self.dsiExportCheck.isChecked():
        # dsi is 3 stages min and max
            taskLength = 3
            # 3 tasks
        elif self.charterCheck.isChecked():
        # charter but no summary check is all 5
            taskLength = 5
            # 5 tasks
        else:
        # doesn't fit any of the above = 4 (no charter, summary defaults to on)
            taskLength = 4
            # 4 tasks

        self.progressWindow.overallSignal.emit(taskLength)
        # signals the progress window to let it know what the task length it should set to





### Charter ###

class ChartWindow(QMainWindow):
    """Charter window class"""

    def __init__(self, excel: dict[str, pd.DataFrame], additional: dict[str, dict], visuals: dict[str, str]):
    # startup, requires passed data 
        super().__init__()
        # start

    ### Init / Basic ###

        self.version = SHAver
        # stores the version in self
        self.mainIcon = iconPath
        # the program's main icon
        self.programName = f"Spotify History Charter"
        # stores the program name

        self.windowSizeX = 1440
        self.windowSizeY = 820
        # stores the window sizes

    ### Basic Window Setup ###

        self.setWindowTitle(self.programName)
        # the window title
        self.setWindowIcon(QIcon(self.mainIcon))
        # the window icon
        self.setMinimumSize(QSize(self.windowSizeX, self.windowSizeY))
        # the window size minimums

        self.excelSheets = excel
        self.additional = additional
        self.visualDict = visuals
        # stores the dictionaries in self

        self.pages = {}
        # empty dictionary to swap between charts
        self.rankingPages = {}
        # empty dict for the rank charts to end up in
        self.rankingScrolls = {}
        # empty dict for the rank charts' scroll areas to end up in

        self.pageStack = QStackedWidget()
        # a stacked widget, allows for swapping between "pages"
        self.mainWidget = QWidget()
        # the main widget to use as the base
        self.mainLayout = QGridLayout(self.mainWidget)
        # main layout

        self.mainLayout.setSpacing(10)
        self.mainLayout.setContentsMargins(25,25,25,25)
        # sets spacing rules

        self.setStyleSheet(f"""
            QGroupBox {{
                border: 3px solid {self.visualDict["ChartLines"]};
                border-radius: 8px;
                margin-top: 8px;
            }}
            QLabel {{
                color: {self.visualDict["Text"]};
            }}
        """)
        # modifies the group box stylesheet (used in every page) -> makes the borders thicker, ensures stuff doesn't touch the top
        # inherits the colors for text and the boxes separately
        
        self.dropdownLayout = QGridLayout()
        self.dropdownLayout.setContentsMargins(20, 0, 0, 0)
        # a layout for the dropdown selector(s) to sit in

        self.chartDropdown = QComboBox()
        # a dropdown menu to select chart 
        self.chartDropdown.setFixedSize(250, 40)
        # sets fixed size

        self.rankingsDropdown = QComboBox()
        # adds a dropdown menu for the ranking charts only
        self.rankingsDropdown.setFixedSize(250, 40)
        # sets fixed size

        self.dropdownLayout.addWidget(self.chartDropdown, 0, 0, alignment=Qt.AlignmentFlag.AlignLeft)
        # adds the main chart dropdown selector to the layout
        self.dropdownLayout.addWidget(self.rankingsDropdown, 0, 1, alignment=Qt.AlignmentFlag.AlignLeft)
        # adds that dropdown to the dropdown layout

        self.buttonLayout = QHBoxLayout()
        # horizontal layout
        self.mainLayout.addLayout(self.buttonLayout, 2, 0, 1, 2)
        # adds to main layout

        self.returnButton = QPushButton("Return to menu")
        # button to go back to SHA
        self.returnButton.setToolTip("Closes the chart window, re-opens the SHA configuration/starter window")
        # tooltip
        self.returnButton.setFixedSize(200, 50)
        # sets fixed size
        self.returnButton.clicked.connect(self.backToSHA)
        # closes the chart window, shows the starter window on press

        self.exitButton = QPushButton("Exit SHA")
        # button to fully exit
        self.exitButton.setToolTip("Closes both the chart window and the SHA configuration/starter window")
        # tooltip
        self.exitButton.setFixedSize(200, 50)
        # sets fixed size
        self.exitButton.clicked.connect(self.exitSHA)
        # closes the full program (by closing startwin)

        self.buttonLayout.addWidget(self.returnButton, alignment=Qt.AlignmentFlag.AlignRight)
        # adds the return button to the bottom
        self.buttonLayout.addWidget(self.exitButton, alignment=Qt.AlignmentFlag.AlignLeft)
        # adds the exit button to the bottom right

        self.mainLayout.addLayout(self.dropdownLayout, 0, 0, 1, 1)
        # adds the dropdown layout to the main layout (to the top), only uses 1 column to not let the dropdowns spread too far
        self.mainLayout.addWidget(self.pageStack, 1, 0, 1, 2)
        # adds the page stack (the charts themselves) to the middle (between dropdowns)

        self.setCentralWidget(self.mainWidget)
        # makes the central widget the actual central widget

        self.hoveredText = None
        # variable to keep track of which bar of a chart is being hovered over (prevents constant re-rendering)

    ### Run ###

        self.chartDropdown.currentTextChanged.connect(self.swapChart)
        # connects the dropdown changing to the chart swapping function
        self.rankingsDropdown.currentTextChanged.connect(self.swapRankingChart)
        # connects the secondary dropdown changing to the ranking chart swapping function

        self.s5taskLength = (len(self.excelSheets) + len(self.additional) + 3)
        # calculates the total number of charts to draw, adds the building process and comparison pages 
        self.s5taskProgress = 1
        # counter

        startWin.progressWindow.taskSignal.emit("Building chart window...")
        # updates the current task
        startWin.progressWindow.progressSignal.emit(self.s5taskProgress, self.s5taskLength)
        # updates the current task progression

        QTimer.singleShot(50, self.drawOverview)
        # calls the overview creator

### Exit Functions ###

    def backToSHA(self):
        """Function to return to the SHA configuration"""
        startWin.show()
        # re-opens the starter window
        startWin.labelSwap.emit("Please configure your Spotify Analyser options\nFor any extra information, hover over any text field!")
        # resets the main window's inform text
        self.close()
        # closes the chart window

    def exitSHA(self):
        """Function to close everything"""
        startWin.close()
        # closes the start window (user wanted to close)
        self.close()
        # closes chart window, too

### Overview Page ###

    def drawOverview(self):
        """Function to create the overview page"""

        startWin.progressWindow.taskSignal.emit("Creating overview pages...")
        # updates the current task

        self.overviewPage = QWidget()
        # a page for the overview screen
        self.pageStack.addWidget(self.overviewPage)
        # adds the page to the stack

        self.overviewPageLayout = QGridLayout(self.overviewPage)
        # makes a layout for the page

        self.overviewTopBox = QGroupBox()
        self.overviewTopBox.setMaximumHeight(125)
        self.leftTopBox = QGroupBox()
        self.leftTopBox.setMaximumHeight(125)
        self.middleTopBox = QGroupBox()
        self.middleTopBox.setMaximumHeight(125)
        self.rightTopBox = QGroupBox()
        self.rightTopBox.setMaximumHeight(125)
        # adds group boxes to the top for each col

        self.overviewBox = QGroupBox()
        self.leftSideBox = QGroupBox()
        self.middleSideBox = QGroupBox()
        self.rightSideBox = QGroupBox()
        # adds group boxes for each col

        self.overviewTopLayout = QVBoxLayout(self.overviewTopBox)
        self.leftSideTopLayout = QVBoxLayout(self.leftTopBox)
        self.middleSideTopLayout = QVBoxLayout(self.middleTopBox)
        self.rightSideTopLayout = QVBoxLayout(self.rightTopBox)
        # the top box layouts

        self.overviewBottomLayout = QVBoxLayout(self.overviewBox)
        self.overviewBottomLayout.setSpacing(10)
        self.overviewBottomLayout.setContentsMargins(12, 24, 12, 24)
        # the overview bottom layout
        self.leftSideBottomLayout = QVBoxLayout(self.leftSideBox)
        self.leftSideBottomLayout.setSpacing(10)
        self.leftSideBottomLayout.setContentsMargins(12, 24, 12, 24)
        # the left side bottom layout
        self.middleSideBottomLayout = QVBoxLayout(self.middleSideBox)
        self.middleSideBottomLayout.setSpacing(10)
        self.middleSideBottomLayout.setContentsMargins(12, 24, 12, 24)
        # the middle bottom layout
        self.rightSideBottomLayout = QVBoxLayout(self.rightSideBox)
        self.rightSideBottomLayout.setSpacing(10)
        self.rightSideBottomLayout.setContentsMargins(12, 24, 12, 24)
        # the right side bottom layout

        columnWidth = int((self.windowSizeX / 4) - 90)
        # calculates a roughly 1/4th size width for the window (deducts a little to accomodate spacing rules)

        self.overviewPageLayout.setColumnMinimumWidth(0, columnWidth)
        self.overviewPageLayout.setColumnMinimumWidth(1, columnWidth)
        self.overviewPageLayout.setColumnMinimumWidth(2, columnWidth)
        self.overviewPageLayout.setColumnMinimumWidth(3, columnWidth)
        # ensures all columns use the same size

        self.overviewPageLayout.setColumnStretch(0, 0)
        self.overviewPageLayout.setColumnStretch(1, 0)
        self.overviewPageLayout.setColumnStretch(2, 0)
        self.overviewPageLayout.setColumnStretch(3, 0)
        # ensures none of the columns stretch

        self.overviewPageLayout.setHorizontalSpacing(25)
        self.overviewPageLayout.setVerticalSpacing(10)
        # enforces the spacing between the boxes

        self.overviewPageLayout.addWidget(self.overviewTopBox, 0, 0)
        self.overviewPageLayout.addWidget(self.leftTopBox, 0, 1)
        self.overviewPageLayout.addWidget(self.middleTopBox, 0, 2)
        self.overviewPageLayout.addWidget(self.rightTopBox, 0, 3)
        # adds the top boxes to the page's layout

        self.overviewPageLayout.addWidget(self.overviewBox, 1, 0)
        self.overviewPageLayout.addWidget(self.leftSideBox, 1, 1)
        self.overviewPageLayout.addWidget(self.middleSideBox, 1, 2)
        self.overviewPageLayout.addWidget(self.rightSideBox, 1, 3)
        # adds the bottom boxes to the page's layout

        self.pageStack.setCurrentWidget(self.overviewPage)
        # sets the active widget to be the overview page

    ### Total ###

        totalData = self.additional["Total"]
        # grabs the nested dictionary for the total data

        totalStart = pd.Timestamp(totalData["Start"])
        # grabs the start of the total period, turns back into timestamp
        totalEnd = pd.Timestamp(totalData["End"])
        # grabs the end of the total period, turns back into timestamp

        if dateFormat == "Day":
        # date format should start with day (DD.MM.YYYY)
            totalPeriod = f"{totalStart.day}.{totalStart.month}.{totalStart.year} - {totalEnd.day}.{totalEnd.month}.{totalEnd.year}"
            # forms a string for the date period
        elif dateFormat == "Month":
        # date format should start with month (MM.DD.YYYY)
            totalPeriod = f"{totalStart.month}.{totalStart.day}.{totalStart.year} - {totalEnd.month}.{totalEnd.day}.{totalEnd.year}"
            # forms a string for the date period
        else:
        # date format should start with year (YYYY.MM.DD)
            totalPeriod = f"{totalStart.year}.{totalStart.month}.{totalStart.day} - {totalEnd.year}.{totalEnd.month}.{totalEnd.day}"
            # forms a string for the date period

        self.totalPlaycount = int(totalData["Playcount"])
        # grabs the total playcount (int)
        self.totalPlaytime = int(totalData["Playtime"])
        # grabs the total playtime (int)
        self.totalPercent = str(totalData["Percent"])
        # grabs the percentage
        
        self.totalMaxReplay = int(totalData["Max Playcount"]["plays"]) 
        # grabs the number of the most replayed track's replays/time replayed
        self.totalMaxReplayTrack = str(totalData["Max Playcount"]["track"])
        # grabs the name of the most replayed track

        self.totalOver10 = int(totalData["Over10"])
        # grabs the number of plays over 10 seconds (int)
        self.totalOver60 = int(totalData["Over60"])
        # grabs the number of plays over 60 seconds (int)
        self.totalAverage = str(totalData["Average"])
        # grabs the average track duration (MM:SS)
        self.totalPPX = float(totalData["PPX"])
        # grabs the plays per X 

        self.sortColumn = str(totalData["Sorter"])
        # grabs the column the data was sorted by (Playcount or Total Time)
        self.totalDivisor = int(totalData["Divisor"])
        # grabs the time divisor
        self.totalFormat = str(totalData["Format"])
        # grabs the preferred time format
        self.individualMonths = bool(totalData["Individual Months"])
        # grabs the month calculation logic boolean

        self.uniqueTracks = int(totalData["Tracks"])
        self.uniqueArtists = int(totalData["Artists"])
        self.uniqueAlbums = int(totalData["Albums"])
        # grabs the unique track, artist and album counts

        self.totalTitleLabel = QLabel(f"All Spotify statistics\n({totalPeriod})")
        self.totalTitleLabel.setStyleSheet("font-size: 20px; font-weight: bold; font-style: italic;")
        self.totalTitleLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # title

        self.totalPlaysLabel = QLabel(f"Total streams: {self.totalPlaycount:,.0f}")
        self.totalPlaysLabel.setToolTip("How many Spotify tracks were played over the course of the whole streaming history period")
        self.totalPlaysLabel.setStyleSheet("font-size: 16px; font-weight: bold; font-style: italic;")
        self.totalPlaysLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # plays
        
        self.totalTimeLabel = QLabel(f"Listening time: {(self.totalPlaytime / self.totalDivisor):,.0f} {self.totalFormat.lower()}")
        self.totalTimeLabel.setToolTip("How long you've spent listening to Spotify (all-time)")
        self.totalTimeLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # time

        self.uniqueLabel = QLabel(f"Tracks: {self.uniqueTracks:,.0f}, Artists: {self.uniqueArtists:,.0f}, Albums: {self.uniqueAlbums:,.0f}")
        self.uniqueLabel.setToolTip("How many unique tracks, artists and albums you've listened to")
        self.uniqueLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # uniques

        self.mostReplayLabel = QLabel()
        if self.sortColumn == "Playcount":
            self.mostReplayLabel.setText(f"Most times replayed: {self.totalMaxReplay:,.0f}")
            self.mostReplayLabel.setToolTip(f"How many times the most replayed track, {self.totalMaxReplayTrack}, was played, in total")
        else:
            self.mostReplayLabel.setText(f"Longest replayed: {(self.totalMaxReplay / self.totalDivisor):,.0f} {self.totalFormat.lower()}")
            self.mostReplayLabel.setToolTip(f"How many {self.totalFormat.lower()} the most replayed track, {self.totalMaxReplayTrack}, was played for, in total")
        self.mostReplayLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # max plays

        self.totalOver10Label = QLabel(f"Streams over 10 seconds: {self.totalOver10:,.0f}")
        self.totalOver10Label.setToolTip("How many of the total streams lasted for over 10 seconds")
        self.totalOver10Label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # over 10s

        self.totalOver60Label = QLabel(f"Streams over 60 seconds: {self.totalOver60:,.0f}")
        self.totalOver60Label.setToolTip("How many of the total streams lasted for over 60 seconds")
        self.totalOver60Label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # over 60s

        self.totalPercentLabel = QLabel(f"{self.totalPercent} of time spent listening to Spotify")
        self.totalPercentLabel.setToolTip("How much of the time period has been spent listening to Spotify")
        self.totalPercentLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # percentage

        self.averageDurLabel = QLabel(f"Average song duration: {self.totalAverage}")
        self.averageDurLabel.setToolTip("How long the streams played for on average (min:sec)")
        self.averageDurLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # average

        self.averagePPXLabel = QLabel(f"Average plays per {self.totalFormat.lower().rstrip("s")}: {self.totalPPX:,.2f}")
        self.averagePPXLabel.setToolTip(f"How many streams were played in the span of {"an" if self.totalFormat.lower() == "hours" else "a"} {self.totalFormat.lower().rstrip("s")}, on average")
        self.averagePPXLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # average plays per X

        self.overviewTopLayout.addWidget(self.totalTitleLabel)
        self.overviewBottomLayout.addWidget(self.totalPlaysLabel)
        self.overviewBottomLayout.addWidget(self.totalTimeLabel)
        self.overviewBottomLayout.addWidget(self.uniqueLabel)
        self.overviewBottomLayout.addWidget(self.mostReplayLabel)
        self.overviewBottomLayout.addWidget(self.totalOver10Label)
        self.overviewBottomLayout.addWidget(self.totalOver60Label)
        self.overviewBottomLayout.addWidget(self.totalPercentLabel)
        self.overviewBottomLayout.addWidget(self.averageDurLabel)
        self.overviewBottomLayout.addWidget(self.averagePPXLabel)
        # adds each widget to the layout

    ### Yearly ###

        self.yearlyData = self.additional["Yearly"]
        # grabs the nested dictionary for the monthly data

        self.yearStart = pd.Timestamp(self.yearlyData["Year Start"])
        # grabs the start of the year, turns back into timestamp
        self.yearEnd = pd.Timestamp(self.yearlyData["Year End"])
        # grabs the end of the year, turns back into timestamp

        if dateFormat == "Day":
        # date format should start with day (DD.MM.YYYY)
            self.yearPeriod = f"{self.yearStart.day}.{self.yearStart.month}.{self.yearStart.year} - {self.yearEnd.day}.{self.yearEnd.month}.{self.yearEnd.year}"
            # forms a string for the date period
        elif dateFormat == "Month":
        # date format should start with month (MM.DD.YYYY)
            self.yearPeriod = f"{self.yearStart.month}.{self.yearStart.day}.{self.yearStart.year} - {self.yearEnd.month}.{self.yearEnd.day}.{self.yearEnd.year}"
            # forms a string for the date period
        else:
        # date format should start with year (YYYY.MM.DD)
            self.yearPeriod = f"{self.yearStart.year}.{self.yearStart.month}.{self.yearStart.day} - {self.yearEnd.year}.{self.yearEnd.month}.{self.yearEnd.day}"
            # forms a string for the date period

        self.yearPlays = int(self.yearlyData["Playcount"])
        # grabs the playcount (int)
        self.yearPlaytime = int(self.yearlyData["Playtime"])
        # grabs the playtime (int)
        self.yearPercent = str(self.yearlyData["Percent"])
        # grabs the percentage (str (2-decimal percentage)+%)

        self.yearMaxReplay = int(self.yearlyData["Max Playcount"]["plays"]) 
        # grabs the number of the most replayed track's replays/time replayed
        self.yearMaxReplayTrack = str(self.yearlyData["Max Playcount"]["track"])
        # grabs the name of the most replayed track

        self.yearOver10 = int(self.yearlyData["Over10"])
        # grabs the number of plays over 10 seconds (int)
        self.yearOver60 = int(self.yearlyData["Over60"])
        # grabs the number of plays over 60 seconds (int)
        self.yearAverage = str(self.yearlyData["Average"])
        # grabs the average track duration (MM:SS)
        self.yearPPX = float(self.yearlyData["PPX"])
        # grabs the plays per X 

        self.yearUniqueTracks = int(self.yearlyData["Tracks"])
        self.yearUniqueArtists = int(self.yearlyData["Artists"])
        self.yearUniqueAlbums = int(self.yearlyData["Albums"])
        # grabs the unique track, artist and album counts

        self.yearNewTracks = int(self.yearlyData["New Tracks"])
        self.yearNewArtists = int(self.yearlyData["New Artists"])
        self.yearNewAlbums = int(self.yearlyData["New Albums"])
        # grabs the new track, artist and album counts

        self.yearTitleLabel = QLabel(f"{self.yearStart.year}'s Spotify statistics\n({self.yearPeriod})")
        self.yearTitleLabel.setStyleSheet("font-size: 20px; font-weight: bold; font-style: italic;")
        self.yearTitleLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # title

        self.yearPlaysLabel = QLabel(f"Streams: {self.yearPlays:,.0f}")
        self.yearPlaysLabel.setToolTip(f"How many Spotify tracks were played over the course of {self.yearStart.year}")
        self.yearPlaysLabel.setStyleSheet("font-size: 16px; font-weight: bold; font-style: italic;")
        self.yearPlaysLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # plays

        self.yearTimeLabel = QLabel(f"Listening time: {(self.yearPlaytime / self.totalDivisor):,.0f} {self.totalFormat.lower()}")
        self.yearTimeLabel.setToolTip(f"How long you've spent listening to Spotify during {self.yearStart.year}")
        self.yearTimeLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # time

        self.yearUniqueLabel = QLabel(f"Tracks: {self.yearUniqueTracks:,.0f}, Artists: {self.yearUniqueArtists:,.0f}, Albums: {self.yearUniqueAlbums:,.0f}")
        self.yearUniqueLabel.setToolTip(f"How many unique tracks, artists and albums you've listened to during {self.yearPeriod}")
        self.yearUniqueLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # unique

        self.yearNewLabel = QLabel(f"New Tracks: {self.yearNewTracks:,.0f}, New Artists: {self.yearNewArtists:,.0f}, New Albums: {self.yearNewAlbums:,.0f}")
        self.yearNewLabel.setToolTip(f"How many new tracks, artists and albums you've listened to during {self.yearPeriod}")
        self.yearNewLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # new

        self.yearMostReplayLabel = QLabel()
        if self.sortColumn == "Playcount":
            self.yearMostReplayLabel.setText(f"Most times replayed: {self.yearMaxReplay:,.0f}")
            self.yearMostReplayLabel.setToolTip(f"How many times the most replayed track, {self.yearMaxReplayTrack}, was played, in total")
        else:
            self.yearMostReplayLabel.setText(f"Longest replayed: {(self.yearMaxReplay / self.totalDivisor):,.0f} {self.totalFormat.lower()}")
            self.yearMostReplayLabel.setToolTip(f"How many {self.totalFormat.lower()} the most replayed track, {self.yearMaxReplayTrack}, was played for, in total")
        self.yearMostReplayLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # max plays

        self.yearOver10Label = QLabel(f"Streams over 10 seconds: {self.yearOver10:,.0f}")
        self.yearOver10Label.setToolTip("How many of the yearly streams lasted for over 10 seconds")
        self.yearOver10Label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # over 10s

        self.yearOver60Label = QLabel(f"Streams over 60 seconds: {self.yearOver60:,.0f}")
        self.yearOver60Label.setToolTip("How many of the yearly streams lasted for over 60 seconds")
        self.yearOver60Label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # over 60s

        self.yearPercentLabel = QLabel(f"{self.yearPercent} of time spent listening to Spotify")
        self.yearPercentLabel.setToolTip("How much of the time period has been spent listening to Spotify")
        self.yearPercentLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # percentage

        self.yearAvgDurLabel = QLabel(f"Average song duration: {self.yearAverage}")
        self.yearAvgDurLabel.setToolTip("How long the streams played for on average (min:sec)")
        self.yearAvgDurLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # average

        self.yearAvgPPXLabel = QLabel(f"Average plays per {self.totalFormat.lower().rstrip("s")}: {self.yearPPX:,.2f}")
        self.yearAvgPPXLabel.setToolTip(f"How many streams were played in the span of {"an" if self.totalFormat.lower() == "hours" else "a"} {self.totalFormat.lower().rstrip("s")}, on average")
        self.yearAvgPPXLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # average plays per X

        self.leftSideTopLayout.addWidget(self.yearTitleLabel)
        self.leftSideBottomLayout.addWidget(self.yearPlaysLabel)
        self.leftSideBottomLayout.addWidget(self.yearTimeLabel)
        self.leftSideBottomLayout.addWidget(self.yearUniqueLabel)
        self.leftSideBottomLayout.addWidget(self.yearNewLabel)
        self.leftSideBottomLayout.addWidget(self.yearMostReplayLabel)
        self.leftSideBottomLayout.addWidget(self.yearOver10Label)
        self.leftSideBottomLayout.addWidget(self.yearOver60Label)
        self.leftSideBottomLayout.addWidget(self.yearPercentLabel)
        self.leftSideBottomLayout.addWidget(self.yearAvgDurLabel)
        self.leftSideBottomLayout.addWidget(self.yearAvgPPXLabel)
        # adds each widget to the layout

    ### Quarterly ###

        self.quarterlyData = self.additional["Quarterly"]
        # grabs the nested dictionary for the quarterly data

        self.quarterStart = pd.Timestamp(self.quarterlyData["Quarter Start"])
        # grabs the start of the quarter, turns back into timestamp
        self.quarterEnd = pd.Timestamp(self.quarterlyData["Quarter End"])
        # grabs the end of the quarter, turns back into timestamp

        if dateFormat == "Day":
        # date format should start with day (DD.MM)
            self.quarterPeriod = f"{self.quarterStart.day}.{self.quarterStart.month} - {self.quarterEnd.day}.{self.quarterEnd.month}"
            # forms a string for the date period
        else:
        # date format should start with month (MM.DD) or year, but there's no year applied
            self.quarterPeriod = f"{self.quarterStart.month}.{self.quarterStart.day} - {self.quarterEnd.month}.{self.quarterEnd.day}"
            # forms a string for the date period

        self.quarterPlays = int(self.quarterlyData["Playcount"])
        # grabs the playcount (int)
        self.quarterPlaytime = int(self.quarterlyData["Playtime"])
        # grabs the playtime (int)
        self.quarterPercent = str(self.quarterlyData["Percent"])
        # grabs the percentage (str (2-decimal percentage)+%)

        self.quarterMaxReplay = int(self.quarterlyData["Max Playcount"]["plays"]) 
        # grabs the number of the most replayed track's replays/time replayed
        self.quarterMaxReplayTrack = str(self.quarterlyData["Max Playcount"]["track"])
        # grabs the name of the most replayed track

        self.quarterOver10 = int(self.quarterlyData["Over10"])
        # grabs the number of plays over 10 seconds (int)
        self.quarterOver60 = int(self.quarterlyData["Over60"])
        # grabs the number of plays over 60 seconds (int)
        self.quarterAverage = str(self.quarterlyData["Average"])
        # grabs the average track duration (MM:SS)
        self.quarterPPX = float(self.quarterlyData["PPX"])
        # grabs the plays per X 

        self.quarterUniqueTracks = int(self.quarterlyData["Tracks"])
        self.quarterUniqueArtists = int(self.quarterlyData["Artists"])
        self.quarterUniqueAlbums = int(self.quarterlyData["Albums"])
        # grabs the unique track, artist and album counts

        self.quarterNewTracks = int(self.quarterlyData["New Tracks"])
        self.quarterNewArtists = int(self.quarterlyData["New Artists"])
        self.quarterNewAlbums = int(self.quarterlyData["New Albums"])
        # grabs the new track, artist and album counts

        self.quarterTitleLabel = QLabel(f"Q{self.quarterStart.quarter}'s Spotify statistics\n({self.quarterPeriod})")
        self.quarterTitleLabel.setStyleSheet("font-size: 20px; font-weight: bold; font-style: italic;")
        self.quarterTitleLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # title

        self.quarterPlaysLabel = QLabel(f"Streams: {self.quarterPlays:,.0f}")
        self.quarterPlaysLabel.setToolTip(f"How many Spotify tracks were played over the course of Q{self.quarterStart.quarter}")
        self.quarterPlaysLabel.setStyleSheet("font-size: 16px; font-weight: bold; font-style: italic;")
        self.quarterPlaysLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # plays

        self.quarterTimeLabel = QLabel(f"Listening time: {(self.quarterPlaytime / self.totalDivisor):,.0f} {self.totalFormat.lower()}")
        self.quarterTimeLabel.setToolTip(f"How long you've spent listening to Spotify during Q{self.quarterStart.quarter}")
        self.quarterTimeLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # time

        self.quarterUniqueLabel = QLabel(f"Tracks: {self.quarterUniqueTracks:,.0f}, Artists: {self.quarterUniqueArtists:,.0f}, Albums: {self.quarterUniqueAlbums:,.0f}")
        self.quarterUniqueLabel.setToolTip(f"How many unique tracks, artists and albums you've listened to during {self.quarterPeriod}")
        self.quarterUniqueLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # unique

        self.quarterNewLabel = QLabel(f"New Tracks: {self.quarterNewTracks:,.0f}, New Artists: {self.quarterNewArtists:,.0f}, New Albums: {self.quarterNewAlbums:,.0f}")
        self.quarterNewLabel.setToolTip(f"How many new tracks, artists and albums you've listened to during {self.quarterPeriod}")
        self.quarterNewLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # new

        self.quarterMostReplayLabel = QLabel()
        if self.sortColumn == "Playcount":
            self.quarterMostReplayLabel.setText(f"Most times replayed: {self.quarterMaxReplay:,.0f}")
            self.quarterMostReplayLabel.setToolTip(f"How many times the most replayed track, {self.quarterMaxReplayTrack}, was played, in total")
        else:
            self.quarterMostReplayLabel.setText(f"Longest replayed: {(self.quarterMaxReplay / self.totalDivisor):,.0f} {self.totalFormat.lower()}")
            self.quarterMostReplayLabel.setToolTip(f"How many {self.totalFormat.lower()} the most replayed track, {self.quarterMaxReplayTrack}, was played for, in total")
        self.quarterMostReplayLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # max plays

        self.quarterOver10Label = QLabel(f"Streams over 10 seconds: {self.quarterOver10:,.0f}")
        self.quarterOver10Label.setToolTip("How many of the quarterly streams lasted for over 10 seconds")
        self.quarterOver10Label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # over 10s

        self.quarterOver60Label = QLabel(f"Streams over 10 seconds: {self.quarterOver60:,.0f}")
        self.quarterOver60Label.setToolTip("How many of the quarterly streams lasted for over 60 seconds")
        self.quarterOver60Label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # over 60s

        self.quarterPercentLabel = QLabel(f"{self.quarterPercent} of time spent listening to Spotify")
        self.quarterPercentLabel.setToolTip("How much of the time period has been spent listening to Spotify")
        self.quarterPercentLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # percentage

        self.quarterAvgDurLabel = QLabel(f"Average song duration: {self.quarterAverage}")
        self.quarterAvgDurLabel.setToolTip("How long the streams played for on average (min:sec)")
        self.quarterAvgDurLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # average

        self.quarterAvgPPXLabel = QLabel(f"Average plays per {self.totalFormat.lower().rstrip("s")}: {self.quarterPPX:,.2f}")
        self.quarterAvgPPXLabel.setToolTip(f"How many streams were played in the span of {"an" if self.totalFormat.lower() == "hours" else "a"} {self.totalFormat.lower().rstrip("s")}, on average")
        self.quarterAvgPPXLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # average plays per X

        self.middleSideTopLayout.addWidget(self.quarterTitleLabel)
        self.middleSideBottomLayout.addWidget(self.quarterPlaysLabel)
        self.middleSideBottomLayout.addWidget(self.quarterTimeLabel)
        self.middleSideBottomLayout.addWidget(self.quarterUniqueLabel)
        self.middleSideBottomLayout.addWidget(self.quarterNewLabel)
        self.middleSideBottomLayout.addWidget(self.quarterMostReplayLabel)
        self.middleSideBottomLayout.addWidget(self.quarterOver10Label)
        self.middleSideBottomLayout.addWidget(self.quarterOver60Label)
        self.middleSideBottomLayout.addWidget(self.quarterPercentLabel)
        self.middleSideBottomLayout.addWidget(self.quarterAvgDurLabel)
        self.middleSideBottomLayout.addWidget(self.quarterAvgPPXLabel)
        # adds each widget to the layout

    ### Monthly ###

        self.monthlyData = self.additional["Monthly"]
        # grabs the nested dictionary for the monthly data

        self.monthStart = pd.Timestamp(self.monthlyData["Month Start"])
        # grabs the start of the month, turns back into timestamp
        self.monthEnd = pd.Timestamp(self.monthlyData["Month End"])
        # grabs the end of the month, turns back into timestamp

        if dateFormat == "Day":
        # date format should start with day (DD.MM)
            self.monthPeriod = f"{self.monthStart.day}.{self.monthStart.month} - {self.monthEnd.day}.{self.monthEnd.month}"
            # forms a string for the date period
        else:
        # date format should start with month (MM.DD) or year, but there's no year applied
            self.monthPeriod = f"{self.monthStart.month}.{self.monthStart.day} - {self.monthEnd.month}.{self.monthEnd.day}"
            # forms a string for the date period

        self.monthPlays = int(self.monthlyData["Playcount"])
        # grabs the playcount (int)
        self.monthPlaytime = int(self.monthlyData["Playtime"])
        # grabs the playtime (int)
        self.monthPercent = str(self.monthlyData["Percent"])
        # grabs the percentage (str (2-decimal percentage)+%)

        self.monthMaxReplay = int(self.monthlyData["Max Playcount"]["plays"]) 
        # grabs the number of the most replayed track's replays/time replayed
        self.monthMaxReplayTrack = str(self.monthlyData["Max Playcount"]["track"])
        # grabs the name of the most replayed track        

        self.monthOver10 = int(self.monthlyData["Over10"])
        # grabs the number of plays over 10 seconds (int)
        self.monthOver60 = int(self.monthlyData["Over60"])
        # grabs the number of plays over 60 seconds (int)
        self.monthAverage = str(self.monthlyData["Average"])
        # grabs the average track duration (MM:SS)
        self.monthPPX = float(self.monthlyData["PPX"])
        # grabs the plays per X 

        self.monthUniqueTracks = int(self.monthlyData["Tracks"])
        self.monthUniqueArtists = int(self.monthlyData["Artists"])
        self.monthUniqueAlbums = int(self.monthlyData["Albums"])
        # grabs the unique track, artist and album counts

        self.monthNewTracks = int(self.monthlyData["New Tracks"])
        self.monthNewArtists = int(self.monthlyData["New Artists"])
        self.monthNewAlbums = int(self.monthlyData["New Albums"])
        # grabs the new track, artist and album counts

        self.monthTitleLabel = QLabel(f"{self.monthStart.strftime("%B")}'s Spotify statistics\n({self.monthPeriod})")
        self.monthTitleLabel.setStyleSheet("font-size: 20px; font-weight: bold; font-style: italic;")
        self.monthTitleLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # title

        self.monthPlaysLabel = QLabel(f"Streams: {self.monthPlays:,.0f}")
        self.monthPlaysLabel.setToolTip(f"How many Spotify tracks were played over the course of {self.monthStart.strftime("%B")}")
        self.monthPlaysLabel.setStyleSheet("font-size: 16px; font-weight: bold; font-style: italic;")
        self.monthPlaysLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # plays

        self.monthTimeLabel = QLabel(f"Listening time: {(self.monthPlaytime / self.totalDivisor):,.0f} {self.totalFormat.lower()}")
        self.monthTimeLabel.setToolTip(f"How long you've spent listening to Spotify during the month of {self.monthStart.strftime("%B")}")
        self.monthTimeLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # time

        self.monthUniqueLabel = QLabel(f"Tracks: {self.monthUniqueTracks:,.0f}, Artists: {self.monthUniqueArtists:,.0f}, Albums: {self.monthUniqueAlbums:,.0f}")
        self.monthUniqueLabel.setToolTip(f"How many unique tracks, artists and albums you've listened to during {self.monthPeriod}")
        self.monthUniqueLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # unique

        self.monthNewLabel = QLabel(f"New Tracks: {self.monthNewTracks:,.0f}, New Artists: {self.monthNewArtists:,.0f}, New Albums: {self.monthNewAlbums:,.0f}")
        self.monthNewLabel.setToolTip(f"How many new tracks, artists and albums you've listened to during {self.monthPeriod}")
        self.monthNewLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # new

        self.monthMostReplayLabel = QLabel()
        if self.sortColumn == "Playcount":
            self.monthMostReplayLabel.setText(f"Most times replayed: {self.monthMaxReplay:,.0f}")
            self.monthMostReplayLabel.setToolTip(f"How many times the most replayed track, {self.monthMaxReplayTrack}, was played, in total")
        else:
            self.monthMostReplayLabel.setText(f"Longest replayed: {(self.monthMaxReplay / self.totalDivisor):,.0f} {self.totalFormat.lower()}")
            self.monthMostReplayLabel.setToolTip(f"How many {self.totalFormat.lower()} the most replayed track, {self.monthMaxReplayTrack}, was played for, in total")
        self.monthMostReplayLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # max plays  

        self.monthOver10Label = QLabel(f"Streams over 10 seconds: {self.monthOver10:,.0f}")
        self.monthOver10Label.setToolTip("How many of the monthly streams lasted for over 10 seconds")
        self.monthOver10Label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # over 10s

        self.monthOver60Label = QLabel(f"Streams over 10 seconds: {self.monthOver60:,.0f}")
        self.monthOver60Label.setToolTip("How many of the monthly streams lasted for over 60 seconds")
        self.monthOver60Label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # over 60s

        self.monthPercentLabel = QLabel(f"{self.monthPercent} of time spent listening to Spotify")
        self.monthPercentLabel.setToolTip("How much of the time period has been spent listening to Spotify")
        self.monthPercentLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # percentage

        self.monthAvgDurLabel = QLabel(f"Average song duration: {self.monthAverage}")
        self.monthAvgDurLabel.setToolTip("How long the streams played for on average (min:sec)")
        self.monthAvgDurLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # average

        self.monthAvgPPXLabel = QLabel(f"Average plays per {self.totalFormat.lower().rstrip("s")}: {self.monthPPX:,.2f}")
        self.monthAvgPPXLabel.setToolTip(f"How many streams were played in the span of {"an" if self.totalFormat.lower() == "hours" else "a"} {self.totalFormat.lower().rstrip("s")}, on average")
        self.monthAvgPPXLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # average plays per X

        self.rightSideTopLayout.addWidget(self.monthTitleLabel)
        self.rightSideBottomLayout.addWidget(self.monthPlaysLabel)
        self.rightSideBottomLayout.addWidget(self.monthTimeLabel)
        self.rightSideBottomLayout.addWidget(self.monthUniqueLabel)
        self.rightSideBottomLayout.addWidget(self.monthNewLabel)
        self.rightSideBottomLayout.addWidget(self.monthMostReplayLabel)
        self.rightSideBottomLayout.addWidget(self.monthOver10Label)
        self.rightSideBottomLayout.addWidget(self.monthOver60Label)
        self.rightSideBottomLayout.addWidget(self.monthPercentLabel)
        self.rightSideBottomLayout.addWidget(self.monthAvgDurLabel)
        self.rightSideBottomLayout.addWidget(self.monthAvgPPXLabel)
        # adds each widget to the layout

        self.s5taskProgress += 1
        # adds 1 to the progress
        startWin.progressWindow.progressSignal.emit(self.s5taskProgress, self.s5taskLength)
        # updates the current task progression

        QTimer.singleShot(50, self.drawComparisons)
        # calls the comparison drawing function

### Compare Chart Draw ###

    def drawComparisons(self):
        """Function to draw the comparison page"""

        startWin.progressWindow.taskSignal.emit("Comparing numbers...")
        # updates the current task

        self.comYearDict = self.additional["Compare Yearly"]
        # gets the yearly comparison dictionary
        self.comQuarterDict = self.additional["Compare Quarterly"]
        # gets the quarterly comparison dictionary
        self.comMonthDict = self.additional["Compare Monthly"]
        # gets the monthly comparison dictionary

        self.comYearValid: bool = self.comYearDict["Allow Comparison"]
        self.comQuarterValid: bool = self.comQuarterDict["Allow Comparison"]
        self.comMonthValid: bool = self.comMonthDict["Allow Comparison"]
        # gets booleans for whether the data should be allowd

        if self.comYearValid or self.comQuarterValid or self.comMonthValid:
        # if any of the booleans are true
            
            self.comparisonPage = QWidget()
            # a page for the comparison chart screen
            self.pageStack.addWidget(self.comparisonPage)
            # adds the page to the stack

            self.comparisonPageLayout = QGridLayout(self.comparisonPage)
            # makes a layout for the page

            self.comLeftTopBox = QGroupBox()
            self.comLeftTopBox.setMaximumHeight(125)
            self.comparisonTopBox = QGroupBox()
            self.comparisonTopBox.setMaximumHeight(125)
            self.comRightTopBox = QGroupBox()
            self.comRightTopBox.setMaximumHeight(125)
            # adds group boxes to the top for each col

            self.comLeftSideBox = QGroupBox()
            self.comparisonBox = QGroupBox()
            self.comRightSideBox = QGroupBox()
            # adds group boxes for each col

            self.leftSideComTopLayout = QVBoxLayout(self.comLeftTopBox)
            self.middleSideComTopLayout = QVBoxLayout(self.comparisonTopBox)
            self.rightSideComTopLayout = QVBoxLayout(self.comRightTopBox)
            # the top box layouts

            self.leftSideComBotLayout = QVBoxLayout(self.comLeftSideBox)
            self.leftSideComBotLayout.setSpacing(10)
            self.leftSideComBotLayout.setContentsMargins(12, 24, 12, 24)
            # the left side bottom layout
            self.middleSideComBotLayout = QVBoxLayout(self.comparisonBox)
            self.middleSideComBotLayout.setSpacing(10)
            self.middleSideComBotLayout.setContentsMargins(12, 24, 12, 24)
            # the middle bottom layout
            self.rightSideComBotLayout = QVBoxLayout(self.comRightSideBox)
            self.rightSideComBotLayout.setSpacing(10)
            self.rightSideComBotLayout.setContentsMargins(12, 24, 12, 24)
            # the right side bottom layout

            columnWidth = int((self.windowSizeX / 3) - 90)
            # calculates a roughly 1/3rd size width for the window (deducts a little to accomodate spacing rules)

            self.comparisonPageLayout.setColumnMinimumWidth(0, columnWidth)
            self.comparisonPageLayout.setColumnMinimumWidth(1, columnWidth)
            self.comparisonPageLayout.setColumnMinimumWidth(2, columnWidth)
            # ensures all columns use the same size

            self.comparisonPageLayout.setColumnStretch(0, 0)
            self.comparisonPageLayout.setColumnStretch(1, 0)
            self.comparisonPageLayout.setColumnStretch(2, 0)
            # ensures none of the columns stretch

            self.comparisonPageLayout.setHorizontalSpacing(25)
            self.comparisonPageLayout.setVerticalSpacing(10)
            # enforces the spacing between the boxes

            self.comparisonPageLayout.addWidget(self.comLeftTopBox, 0, 0)
            self.comparisonPageLayout.addWidget(self.comparisonTopBox, 0, 1)
            self.comparisonPageLayout.addWidget(self.comRightTopBox, 0, 2)
            # adds the top box layouts to the page

            self.comparisonPageLayout.addWidget(self.comLeftSideBox, 1, 0)
            self.comparisonPageLayout.addWidget(self.comparisonBox, 1, 1)
            self.comparisonPageLayout.addWidget(self.comRightSideBox, 1, 2)
            # adds the layouts to the page's layout

        ### Yearly ###

            if self.comYearValid:
            # if the year comparison is valid

                self.comYearStart = pd.Timestamp(self.comYearDict["Year Start"])
                self.comYearEnd = pd.Timestamp(self.comYearDict["Year End"])
                # gets the time period start and end points
                self.comYearPlays = int(self.comYearDict["Playcount"])
                # gets the playcount for the comparable time period

                self.comYearPlayDiff = (self.yearPlays - self.comYearPlays)
                # calculates the difference between the playcounts
                self.comYearPlayDiffP = ((self.yearPlays - self.comYearPlays) / self.comYearPlays * 100)
                # calculates the percentage difference between the playcounts

                self.comYearTimeDiff = int(self.yearPlaytime - self.comYearDict["Playtime"])
                # calculates the difference between the playtimes (ms)
                self.comYearTimeDiffP = ((self.yearPlaytime - self.comYearDict["Playtime"]) / self.comYearDict["Playtime"] * 100)
                # calculates the percentage difference between the playtimes

                if self.totalDivisor < 60000:
                # dividing by less than 60k -> minutes or seconds
                    self.comYearTimeDiffNum = f"{(self.comYearTimeDiff / self.totalDivisor):,.0f}"
                    # formats as a zero-decimal number
                else:
                # dividing by more than 60000 -> hours or days
                    self.comYearTimeDiffNum = f"{(self.comYearTimeDiff / self.totalDivisor):,.2f}"
                    # formats as a two-decimal number

                if dateFormat == "Day":
                # date format should start with day (DD.MM.YYYY)
                    comYearPeriod = f"{self.yearStart.day}.{self.yearStart.month}.-{self.yearEnd.day}.{self.yearEnd.month}.{self.yearEnd.year} \u2194 {self.comYearStart.day}.{self.comYearStart.month}.-{self.comYearEnd.day}.{self.comYearEnd.month}.{self.comYearEnd.year}"
                    # forms a string for the date period
                elif dateFormat == "Month":
                # date format should start with month (MM.DD.YYYY)
                    comYearPeriod = f"{self.yearStart.month}.{self.yearStart.day}.-{self.yearEnd.month}.{self.yearEnd.day}.{self.yearEnd.year} \u2194 {self.comYearStart.month}.{self.comYearStart.day}.-{self.comYearEnd.month}.{self.comYearEnd.day}.{self.comYearEnd.year}"
                    # forms a string for the date period
                else:
                # date format should start with year (YYYY.MM.DD)
                    comYearPeriod = f"{self.yearEnd.year}.{self.yearStart.month}.{self.yearStart.day}.-{self.yearEnd.month}.{self.yearEnd.day}. \u2194 {self.comYearEnd.year}.{self.comYearStart.month}.{self.comYearStart.day}.-{self.comYearEnd.month}.{self.comYearEnd.day}."
                    # forms a string for the date period

                self.comYearTitleLabel = QLabel(f"Yearly comparison\n({self.yearStart.year} \u2194 {self.comYearStart.year})")
                self.comYearTitleLabel.setToolTip(f"{comYearPeriod}")
                self.comYearTitleLabel.setStyleSheet("font-size: 20px; font-weight: bold; font-style: italic;")
                self.comYearTitleLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
                # title

                self.comYearPlayLabel = QLabel(f"Streams: {"+" if self.comYearPlayDiff >= 0 else ""}{(self.comYearPlayDiff):,.0f} ({"+" if self.comYearPlayDiff >= 0 else ""}{(self.comYearPlayDiffP):,.2f}%)")
                self.comYearPlayLabel.setToolTip(f"The difference between the compared periods' playcounts ({self.yearPlays:,.0f} \u2194 {self.comYearPlays:,.0f})")
                self.comYearPlayLabel.setStyleSheet("font-size: 16px; font-weight: bold; font-style: italic;")
                self.comYearPlayLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
                # plays

                self.comYearTimeLabel = QLabel(f"Playtime: {"+" if self.comYearTimeDiff >= 0 else ""}{self.comYearTimeDiffNum} {self.totalFormat.lower()} ({"+" if self.comYearTimeDiff >= 0 else ""}{(self.comYearTimeDiffP):,.2f}%)")
                self.comYearTimeLabel.setToolTip(f"The difference between the compared periods' playtimes ({(self.yearPlaytime / self.totalDivisor):,.0f} {self.totalFormat.lower()} \u2194 {(self.comYearDict["Playtime"] / self.totalDivisor):,.0f} {self.totalFormat.lower()})")
                self.comYearTimeLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
                # time

                self.leftSideComTopLayout.addWidget(self.comYearTitleLabel)
                self.leftSideComBotLayout.addWidget(self.comYearPlayLabel)
                self.leftSideComBotLayout.addWidget(self.comYearTimeLabel)
                # adds all to layout

        ### Quarterly ###

            if self.comQuarterValid:
            # if the quarter comparison is valid

                self.comQuarterStart = pd.Timestamp(self.comQuarterDict["Quarter Start"])
                self.comQuarterEnd = pd.Timestamp(self.comQuarterDict["Quarter End"])
                # gets the time period start and end points
                self.comQuarterPlays = int(self.comQuarterDict["Playcount"])
                # gets the playcount for the comparable time period

                self.comQuarterPlayDiff = (self.quarterPlays - self.comQuarterPlays)
                # calculates the difference between the playcounts
                self.comQuarterPlayDiffP = ((self.quarterPlays - self.comQuarterPlays) / self.comQuarterPlays * 100)
                # calculates the percentage difference between the playcounts

                self.comQuarterTimeDiff = int(self.quarterPlaytime - self.comQuarterDict["Playtime"])
                # calculates the difference between the playtimes (ms)
                self.comQuarterTimeDiffP = ((self.quarterPlaytime - self.comQuarterDict["Playtime"]) / self.comQuarterDict["Playtime"] * 100)
                # calculates the percentage difference between the playtimes

                if self.totalDivisor < 60000:
                # dividing by less than 60k -> minutes or seconds
                    self.comQuarterTimeDiffNum = f"{(self.comQuarterTimeDiff / self.totalDivisor):,.0f}"
                    # formats as a zero-decimal number
                else:
                # dividing by more than 60000 -> hours or days
                    self.comQuarterTimeDiffNum = f"{(self.comQuarterTimeDiff / self.totalDivisor):,.2f}"
                    # formats as a two-decimal number

                if dateFormat == "Day":
                # date format should start with day (DD.MM.YYYY)
                    comQuarterPeriod = f"{self.quarterStart.day}.{self.quarterStart.month}.-{self.quarterEnd.day}.{self.quarterEnd.month}.{self.quarterEnd.year} \u2194 {self.comQuarterStart.day}.{self.comQuarterStart.month}.-{self.comQuarterEnd.day}.{self.comQuarterEnd.month}.{self.comQuarterEnd.year}"
                    # forms a string for the date period
                elif dateFormat == "Month":
                # date format should start with month (MM.DD.YYYY)
                    comQuarterPeriod = f"{self.quarterStart.month}.{self.quarterStart.day}.-{self.quarterEnd.month}.{self.quarterEnd.day}.{self.quarterEnd.year} \u2194 {self.comQuarterStart.month}.{self.comQuarterStart.day}.-{self.comQuarterEnd.month}.{self.comQuarterEnd.day}.{self.comQuarterEnd.year}"
                    # forms a string for the date period
                else:
                # date format should start with year (YYYY.MM.DD)
                    comQuarterPeriod = f"{self.quarterEnd.year}.{self.quarterStart.month}.{self.quarterStart.day}.-{self.quarterEnd.month}.{self.quarterEnd.day}. \u2194 {self.comQuarterEnd.year}.{self.comQuarterStart.month}.{self.comQuarterStart.day}.-{self.comQuarterEnd.month}.{self.comQuarterEnd.day}."
                    # forms a string for the date period

                self.comQuarterTitleLabel = QLabel(f"Quarterly comparison\n(Q{self.quarterStart.quarter} \u2194 Q{self.comQuarterStart.quarter})")
                self.comQuarterTitleLabel.setToolTip(f"{comQuarterPeriod}")
                self.comQuarterTitleLabel.setStyleSheet("font-size: 20px; font-weight: bold; font-style: italic;")
                self.comQuarterTitleLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
                # title

                self.comQuarterPlayLabel = QLabel(f"Streams: {"+" if self.comQuarterPlayDiff >= 0 else ""}{(self.comQuarterPlayDiff):,.0f} ({"+" if self.comQuarterPlayDiff >= 0 else ""}{(self.comQuarterPlayDiffP):,.2f}%)")
                self.comQuarterPlayLabel.setToolTip(f"The difference between the compared periods' playcounts ({self.quarterPlays:,.0f} \u2194 {self.comQuarterPlays:,.0f})")
                self.comQuarterPlayLabel.setStyleSheet("font-size: 16px; font-weight: bold; font-style: italic;")
                self.comQuarterPlayLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
                # plays

                self.comQuarterTimeLabel = QLabel(f"Playtime: {"+" if self.comQuarterTimeDiff >= 0 else ""}{self.comQuarterTimeDiffNum} {self.totalFormat.lower()} ({"+" if self.comQuarterTimeDiff >= 0 else ""}{(self.comQuarterTimeDiffP):,.2f}%)")
                self.comQuarterTimeLabel.setToolTip(f"The difference between the compared periods' playtimes ({(self.quarterPlaytime / self.totalDivisor):,.0f} {self.totalFormat.lower()} \u2194 {(self.comQuarterDict["Playtime"] / self.totalDivisor):,.0f} {self.totalFormat.lower()})")
                self.comQuarterTimeLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
                # time

                self.middleSideComTopLayout.addWidget(self.comQuarterTitleLabel)
                self.middleSideComBotLayout.addWidget(self.comQuarterPlayLabel)
                self.middleSideComBotLayout.addWidget(self.comQuarterTimeLabel)
                # adds all to layout

        ### Monthly ###

            if self.comMonthValid:
            # if the month comparison is valid

                self.comMonthStart = pd.Timestamp(self.comMonthDict["Month Start"])
                self.comMonthEnd = pd.Timestamp(self.comMonthDict["Month End"])
                # gets the time period start and end points
                self.comMonthPlays = int(self.comMonthDict["Playcount"])
                # gets the playcount for the comparable time period

                self.comMonthPlayDiff = (self.monthPlays - self.comMonthPlays)
                # calculates the difference between the playcounts
                self.comMonthPlayDiffP = ((self.monthPlays - self.comMonthPlays) / self.comMonthPlays * 100)
                # calculates the percentage difference between the playcounts

                self.comMonthTimeDiff = int(self.monthPlaytime - self.comMonthDict["Playtime"])
                # calculates the difference between the playtimes (ms)
                self.comMonthTimeDiffP = ((self.monthPlaytime - self.comMonthDict["Playtime"]) / self.comMonthDict["Playtime"] * 100)
                # calculates the percentage difference between the playtimes

                if self.totalDivisor < 60000:
                # dividing by less than 60k -> minutes or seconds
                    self.comMonthTimeDiffNum = f"{(self.comMonthTimeDiff / self.totalDivisor):,.0f}"
                    # formats as a zero-decimal number
                else:
                # dividing by more than 60000 -> hours or days
                    self.comMonthTimeDiffNum = f"{(self.comMonthTimeDiff / self.totalDivisor):,.2f}"
                    # formats as a two-decimal number

                if dateFormat == "Day":
                # date format should start with day (DD.MM.YYYY)
                    comMonthPeriod = f"{self.monthStart.day}.{self.monthStart.month}.-{self.monthEnd.day}.{self.monthEnd.month}.{self.monthEnd.year} \u2194 {self.comMonthStart.day}.{self.comMonthStart.month}.-{self.comMonthEnd.day}.{self.comMonthEnd.month}.{self.comMonthEnd.year}"
                    # forms a string for the date period
                elif dateFormat == "Month":
                # date format should start with month (MM.DD.YYYY)
                    comMonthPeriod = f"{self.monthStart.month}.{self.monthStart.day}.-{self.monthEnd.month}.{self.monthEnd.day}.{self.monthEnd.year} \u2194 {self.comMonthStart.month}.{self.comMonthStart.day}.-{self.comMonthEnd.month}.{self.comMonthEnd.day}.{self.comMonthEnd.year}"
                    # forms a string for the date period
                else:
                # date format should start with year (YYYY.MM.DD)
                    comMonthPeriod = f"{self.monthEnd.year}.{self.monthStart.month}.{self.monthStart.day}.-{self.monthEnd.month}.{self.monthEnd.day}. \u2194 {self.comMonthEnd.year}.{self.comMonthStart.month}.{self.comMonthStart.day}.-{self.comMonthEnd.month}.{self.comMonthEnd.day}."
                    # forms a string for the date period

                self.comMonthTitleLabel = QLabel(f"Monthly comparison\n({self.monthStart.month_name()} \u2194 {self.comMonthStart.month_name()})")
                self.comMonthTitleLabel.setToolTip(f"{comMonthPeriod}")
                self.comMonthTitleLabel.setStyleSheet("font-size: 20px; font-weight: bold; font-style: italic;")
                self.comMonthTitleLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
                # title

                self.comMonthPlayLabel = QLabel(f"Streams: {'+' if self.comMonthPlayDiff >= 0 else ''}{self.comMonthPlayDiff:,.0f} ({'+' if self.comMonthPlayDiffP >= 0 else ''}{self.comMonthPlayDiffP:,.2f}%)")
                self.comMonthPlayLabel.setToolTip(f"The difference between the compared periods' playcounts ({self.monthPlays:,.0f} \u2194 {self.comMonthPlays:,.0f})")
                self.comMonthPlayLabel.setStyleSheet("font-size: 16px; font-weight: bold; font-style: italic;")
                self.comMonthPlayLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
                # plays

                self.comMonthTimeLabel = QLabel(f"Playtime: {"+" if self.comMonthTimeDiff >= 0 else ""}{self.comMonthTimeDiffNum} {self.totalFormat.lower()} ({"+" if self.comMonthTimeDiff >= 0 else ""}{(self.comMonthTimeDiffP):,.2f}%)")
                self.comMonthTimeLabel.setToolTip(f"The difference between the compared periods' playtimes ({(self.monthPlaytime / self.totalDivisor):,.0f} {self.totalFormat.lower()} \u2194 {(self.comMonthDict["Playtime"] / self.totalDivisor):,.0f} {self.totalFormat.lower()})")
                self.comMonthTimeLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
                # time

                self.rightSideComTopLayout.addWidget(self.comMonthTitleLabel)
                self.rightSideComBotLayout.addWidget(self.comMonthPlayLabel)
                self.rightSideComBotLayout.addWidget(self.comMonthTimeLabel)
                # adds all to layout
        
        self.s5taskProgress += 1
        # adds 1 to the progress
        startWin.progressWindow.progressSignal.emit(self.s5taskProgress, self.s5taskLength)
        # updates the current task progression

        QTimer.singleShot(50, self.drawCharts)
        # moves to next stage

### Chart Draw Selection ###

    def drawCharts(self):
        """Function to draw the relevant charts"""

        startWin.progressWindow.taskSignal.emit("Drawing summary charts...")
        # updates the current task

        for name, dictionary in self.additional.items():
        # goes through every nested dictionary
            self.s5taskProgress += 1
            # adds 1 to the progress
            startWin.progressWindow.progressSignal.emit(self.s5taskProgress, self.s5taskLength)
            # updates the current task progression
            if name in ("Total", "Yearly", "Quarterly", "Monthly") or name.startswith("Compare"):
            # if the dictionary entry is for any time-based dictionary (they have a different logic or don't get used, just sit in the same storage)
                continue
                # next
            if dictionary:
            # if that dictionary has data
                self.drawAdditionals(name, dictionary)
                # runs the additional chart drawer to draw that chart

        self.drawRankingCharts()
        # calls the next step (summary/ranking charts)

### Additional Charts ###

    def drawAdditionals(self, addChartName:str, nestedDict:dict[str, str | int | float]):
        """Function to draw additional dictionary-related charts"""

        addLabels = []
        # empty list for the actual labels 

        rawLabels = list(nestedDict.keys())
        # gets the names of the keys (key:value), uses them as (additional)labels
        addValues = list(nestedDict.values())
        # gets the values for each key, uses them as chart (additional)values

        if not addChartName == "Platform":
        # platform already has customised labels
            for label in rawLabels:
            # goes through every label in the raw list
                addLabels.append(str(label).capitalize())
                # capitalises the label, adds to final list (eg. "false" -> "False")
        else:
        # platform chart specifically
            addLabels = rawLabels
            # uses the list of raw labels as the final list

        if addChartName in ("Shuffle", "Skipped", "Offline"):
        # if the chart name is one of the above (they just store True/False)
            self.drawPieChart(addChartName, addLabels, addValues)
            # runs the pie chart drawer
        else:
        # chart name not one of those (they store very different names)
            self.drawBarChart(addChartName, addLabels, addValues)
            # runs the bar chart drawer

### Bar Chart ###

    def drawBarChart(self, chartName:str, labels:list[str], values:list[str | int | float]):
        """Function to draw a bar chart"""

        rowHeight = self.visualDict["BarSize"]
        # how many inches the bars should occupy (x inches per bar)
        barHeight = 0.70
        # how much of the available space the bars should take (vertically), 0-1, default 0.8 (80% of row)
        topMargin = 0.75
        # how many inches the top margin should be
        botMargin = 0.75
        # how many inches the bottom margin should be

        axesHeight = max(1.0, len(values) * rowHeight)
        # calculates the height of the actual chart by multiplying the number of values by the height each value should be (inches)
        chartHeight = (axesHeight + topMargin + botMargin)
        # adds up all the inch sizes to give a dynamic size for the chart height

        chartFigure = Figure(figsize=(10, chartHeight), facecolor=self.visualDict["ChartFace"])
        # creates a matplotlib figure with colored background, sets the height dynamically
        canvas = FigureCanvasQTAgg(chartFigure)
        # makes a canvas for figure to sit in

        ax = chartFigure.add_axes([0.09, 0.13, 0.85, 0.80], facecolor=self.visualDict["ChartFace"])
        # configures the chart axes (left, bottom, width, height)

        bars = ax.bar(labels, values, color=self.visualDict["ChartBar"])
        # makes a bar chart with the passed labels + values
        ax.set_title(chartName, color=self.visualDict["ChartText"], pad=12)
        # adds a title (the name of the chart)

        ax.tick_params(axis="x", colors=self.visualDict["ChartText"], labelrotation=22.5)
        ax.tick_params(axis="y", colors=self.visualDict["ChartText"])
        # makes tick labels/ticks colored, slants x-axis labels

        ax.yaxis.set_major_formatter(StrMethodFormatter("{x:,.0f}"))
        # formats the y-axis numbers with thousands-splitters

        for bar, value in zip(bars, values):
        # goes through every bar (label) in the chart + every value
            ax.text((bar.get_x() + bar.get_width() / 2), (bar.get_height() + 0.1), f"{value:,.0f}", ha="center", va="bottom", color=self.visualDict["ChartText"])
            # sets the position of the labels above the bars, sets the value to match the bar's value

        for spine in ax.spines.values():
        # goes through every border (spine)
            spine.set_color(self.visualDict["ChartGrids"])
            # colors

        ax.grid(axis="y", color=self.visualDict["ChartGrids"], linestyle="-", linewidth=0.5, alpha=0.5)
        # sets the grid rules (horizontal grid)
        ax.set_axisbelow(True)
        # moves the grid *behind* the bars (visual clutter reduction)

        self.addChart(chartName, canvas, False)
        # calls the chart adder to make a new page for the chart

### Pie Chart ###

    def drawPieChart(self, chartName:str, labels:list[bool | str], values:list[int | float]):
        """Function to draw a pie chart"""

        chartFigure = Figure(figsize=(10, 6), facecolor=self.visualDict["ChartFace"])
        # creates a matplotlib figure with dark background
        canvas = FigureCanvasQTAgg(chartFigure)
        # makes a canvas for figure to sit in

        ax = chartFigure.add_axes([0.09, 0.13, 0.85, 0.80], facecolor=self.visualDict["ChartFace"])
        # configures the chart axes (left, bottom, width, height)

        pieColors = []
        # empty list of colors

        for label in labels:
        # goes through the passed labels
            if label is True or label == "True":
            # if the label is True (or "True" in string form)
                pieColors.append(self.visualDict["ChartTrue"])
                # adds a green color to elements
            else:
            # not True/true string -> False
                pieColors.append(self.visualDict["ChartFalse"])
                # adds red

        ax.pie(values, labels=labels, colors=pieColors[:len(values)], autopct=lambda percentage: f"{percentage * sum(values) / 100:,.0f}",
                textprops={"color": self.visualDict["ChartText"]}, wedgeprops={"edgecolor": self.visualDict["ChartGrids"], "linewidth": 2})
        # makes the pie chart with colored sections and white text, displays the exact value of the slice 

        ax.set_title(chartName, color=self.visualDict["ChartText"], pad=12)
        # adds a title (the name of the chart)

        self.addChart(chartName, canvas, False)
        # calls the chart adder to make a new page for the chart

### Ranking Charts ###

    def drawHBarChart(self, chartName:str, dataframe:pd.DataFrame, labelColumn:str, valueColumn:str):
        """Function to draw a horizontal bar chart"""

        labels = list(dataframe[labelColumn])
        # grabs the labels from the matching name of the dataframe
        values = list(dataframe[valueColumn])
        # grabs the values from the matching name of the dataframe

        hoverTextList = []
        # empty list of text to display on hover
        for _, row in dataframe.iterrows():
        # goes through the dataframe's rows
            rowData = {}
            # empty dict
            for column in dataframe.columns:
            # checks every column name
                if column not in (labelColumn, valueColumn):
                # if the column isn't the label or value column given as parameters
                    if column == "Total Time":
                    # if it's total time, but that's not the column for values right now
                        if self.totalDivisor > 60000:
                        # if the total divisor isn't seconds/minutes
                            rowData[column] = f"{(row[column] / self.totalDivisor):,.2f} {self.totalFormat.lower()}"
                            # divides with the correct divisor, formats that with :,.2f, adds the format after
                        else:
                        # seconds/minutes
                            rowData[column] = f"{(row[column] / self.totalDivisor):,.0f} {self.totalFormat.lower()}"
                            # divides with the correct divisor, formats that with :,.0f, adds the format after
                    elif column == "Playcount":
                    # if it's playcount, but that's not the column for values right now
                        rowData[column] = f"{(row[column]):,.0f} plays"
                        # formats that with :,.0f, adds 'plays' after
                    else:
                    # neither of those, no formatting required (artist)
                        rowData[column] = row[column]
                        # adds that column's data to the rowData dictionary
            hoverTextList.append(rowData)
            # adds that row's data to the list of hover texts

        rowHeight = self.visualDict["BarSize"]
        # how many inches the bars should occupy (x inches per bar)
        barHeight = 0.70
        # how much of the available space the bars should take (vertically), 0-1, default 0.8 (80% of row)
        topMargin = 0.75
        # how many inches the top margin should be
        botMargin = 0.75
        # how many inches the bottom margin should be

        axesHeight = max(1.0, len(values) * rowHeight)
        # calculates the height of the actual chart by multiplying the number of values by the height each value should be (inches)
        chartHeight = (axesHeight + topMargin + botMargin)
        # adds up all the inch sizes to give a dynamic size for the chart height

        chartFigure = Figure(figsize=(10, chartHeight), facecolor=self.visualDict["ChartFace"])
        # creates a matplotlib figure with colored background, sets the height dynamically
        canvas = FigureCanvasQTAgg(chartFigure)
        # makes a canvas for figure to sit in

        if valueColumn == "Total Time":
        # if the column is time (still unmodified, milliseconds)
            values = list(value / self.totalDivisor for value in values)
            # divides the values with the stored divisor (-> seconds/minutes/hours/days)
            if self.totalDivisor > 60000:
            # if the total divisor isn't seconds/minutes
                axisFormat = f"{{x:,.2f}} {self.totalFormat.lower()}"
                valueFormat = f"{{:,.2f}} {self.totalFormat.lower()}"
                # uses 2 decimal points
                rDelta = 1.125
                # sets the right-side delta multiplier to 1.15 (15%) (days and hours add a bit of string, but not a ton)
            else:
            # seconds/minutes
                axisFormat = f"{{x:,.0f}} {self.totalFormat.lower()}"
                valueFormat = f"{{:,.0f}} {self.totalFormat.lower()}"
                # uses no decimal point
                rDelta = 1.15
                # sets the right-side delta multiplier to 1.20 (20%) (minutes and seconds add a fair bit of string)
        else:
        # anything else (playcount)
            axisFormat = "{x:,.0f}"
            if valueColumn == "Playcount":
            # for playcount
                valueFormat = "{:,.0f} plays"
                # uses the standard thousands-splitter, adds plays
            else:
            # for anything else (artist)
                valueFormat = "{:,.0f}"
                # uses the standard thousands-splitter
            rDelta = 1.1
            # sets the right-side delta multiplier to 1.10 (10%)

        minValue = min(values)
        # gets the lowest value in the list of managed values (divided)
        maxValue = (max(values) * rDelta)
        # gets the highest value in the list of managed values (divided), adds some percentage to keep the right side from touching the values
        if minValue <= 0:
        # if the value is below 0
            xAxisMin = minValue
            # caps the x-axis start point to that value
        elif (((maxValue * 0.1) - minValue) > 0):
        # if the difference between max and min value is that large that 10% of max minus the min is still above 0
        # eg. max value of 5,000, min of 300 = 500 - 300 > 0, at that point displaying the full 300 is just a QoL necessity 
            xAxisMin = 0
            # caps at 0
        else:
        # value above 0
            xAxisMin = max(0, (minValue * 0.90))
            # stops the minimum going under 0

        ax = chartFigure.add_axes([0.10, (botMargin / chartHeight), 0.85, (axesHeight / chartHeight)], facecolor=self.visualDict["ChartFace"])
        # configures the chart axis positions (left, bottom, width, height)
        ax.set_xlim(left=xAxisMin, right=maxValue)
        # sets the x-axis limits (moves left closer, generally speaking, and right further)

        barPositions = range(len(values))
        # gets the total number of values, gets a range to pass as bar positions
        bars = ax.barh(barPositions, values, color=self.visualDict["ChartBar"], height=barHeight)
        # makes a bar chart with the number of values + passed value
        ax.set_ylim((len(values) - 0.5), -0.5)
        # sets the y-axis limits

        gapPixels = 8
        # how many pixels apart the labels should be from the bars
        labelGap = ScaledTranslation((gapPixels / chartFigure.dpi), 0, chartFigure.dpi_scale_trans)
        # calculates an offset based on the chart's dots per inch and the pixel count

        if not chartName in ("Year Ranks", "Quarter Ranks", "Month Ranks", "Hour Ranks"):
        # these charts have numberic labels (years) or they can't exceed 15 characters anyway ('September 2026' = 14)
            chartLabels = list(range(1, (len(labels) + 1)))
            # gets a list of numbers to use as ranks
        else:
        # month or year rank charts
            chartLabels = labels
            # uses the labels list as-is (eg. June, October 2021, 2017)

        ax.set_yticks(barPositions)
        # sets the y-axis ticks at the bars' positions
        ax.set_yticklabels(chartLabels)
        # sets the labels from the list of truncated labels

        chartFigure.text(0.5, (1 - (topMargin * 0.45 / chartHeight)), chartName, color=self.visualDict["ChartText"], ha="center", va="center")
        # adds a 'title' (avoids actual .set_title, to set the coordinates, given the chart expands vertically)

        ax.tick_params(axis="x", colors=self.visualDict["ChartText"], labelrotation=22.5)
        ax.tick_params(axis="y", colors=self.visualDict["ChartText"])
        # makes tick labels/ticks white, slants x-axis labels

        ax.grid(axis="x", color=self.visualDict["ChartGrids"], linestyle="-", linewidth=0.5, alpha=0.5)
        # sets the grid rules (vertical grid)
        ax.set_axisbelow(True)
        # moves the grid *behind* the bars (visual clutter reduction)

        ax.xaxis.set_major_formatter(StrMethodFormatter(axisFormat))
        # formats the x-axis numbers with thousands-splitters

        for bar, value in zip(bars, values):
        # goes through every bar (label) in the chart + every value
            ax.text((bar.get_width()), (bar.get_y() + bar.get_height() / 2), valueFormat.format(value), transform=(ax.transData + labelGap), ha="left", va="center", color=self.visualDict["ChartText"])
            # sets the position of the labels above the bars, sets the value to match the bar's value

        for spine in ax.spines.values():
        # goes through every border (spine)
            spine.set_color(self.visualDict["ChartGrids"])
            # makes it white

        canvasHeight = int(chartHeight * chartFigure.dpi)
        # gets the height the canvas "should" be (gets the assigned height, multiplies by (dots per inch) to get pixels, ideally)
        canvas.setMinimumHeight(canvasHeight)
        # tells the canvas to use that height as a *minimum*
        canvas.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        # ensures the canvas expands horizontally to fit, but doesn't surpass sizing vertically (since it's told what the minimum should be anyway)

        canvas.draw()
        # ensures the canvas is rendered (so that the positions are )
        tickLabels = ax.get_yticklabels()
        # gets a list of where the y-axis ticks live (label "hitboxes" so to speak)

        canvas.mpl_connect("motion_notify_event", lambda event: self.chartTextHoverer(event, bars, tickLabels, hoverTextList, labels, values, valueColumn, valueFormat, canvas))
        # when the canvas detects motion over it, it sends an event to the hover handler

        self.addChart(chartName, canvas, True)
        # calls the chart adder to make a new page for the chart

### Label Truncation ###

    def truncateChartLabel(self, label: str, maxLength: int) -> str:
        """Function to truncate (cut short) a track/artist/album label (string) if it exceeds some length"""

        # unused function - used to use this for rankings, but the visuals suffered, replaced with ranks instead of truncated labels
        # maybe in the future?

        if len(label) <= maxLength:
        # if the string is shorter than max allowed
            return label
            # returns as-is

        return label[:(maxLength - 3)] + "..."
        # otherwise, returns the label cut down to the (max - 3), adds ... to the end (to indicate it's been cut short)

### Hover Detection ###

    def chartTextHoverer(self, event: MouseEvent, barContainers: BarContainer, tickLabels: list[Text], hoverTextList: list[dict[str, Any]], labels: list[str], values: list[int | float], valueColumn: str, valueFormat: str, canvas: FigureCanvasQTAgg):
        """Function to display on-hover text fields for charts with additional info"""

        if event.x is None or event.y is None:
        # if the passed x/y coordinates are empty
            QToolTip.hideText()
            # hides the hover text field
            self.hoveredText = None
            # resets the hovered text (since none is hovered now)
            return
            # stops

        hoveredIndex = None
        # sets the temp value for the hovered item index to None
        
        for index, bar in enumerate(barContainers):
        # goes through all the horizontal bars (bar containers), gets their index and details (coordinates)
            contains, _ = bar.contains(event)
            # checks if the event coordinates are inside the bar container
            if contains:
            # if they are
                hoveredIndex = index
                # grabs the index value
                break
                # stops looping

        if hoveredIndex is None:
        # if there's not a hovered item (bar) yet
            canvasRenderer = canvas.get_renderer()
            # uses the canvas's renderer
            for index, tickLabel in enumerate(tickLabels):
            # goes through all the labels of the canvas, gets their index and details (coordinates)
                tickLocation = tickLabel.get_window_extent(renderer=canvasRenderer)
                # gets the window size (hitbox)
                if tickLocation.contains(event.x, event.y):
                # if the x and y coordinates overlap with the label
                    self.hoveredText = index
                    # sets the hovered text field to the current index
                    break
                    # stops looping

        if hoveredIndex is None:
        # if the bar check and the label check found nothing
            QToolTip.hideText()
            # hides the field
            self.hoveredText = None
            # resets the current hover class variable
            return
            # stops running function (nothing to do)

        self.hoveredText = hoveredIndex
        # stores the hovered text's index in the class variable 
        hoverData = hoverTextList[hoveredIndex]
        # gets the hover text data for the given index

        hoverFieldText = (
            f"<b>{labels[hoveredIndex]}</b><br>"
            f"Rank: {hoveredIndex + 1}<br>"
            f"<br>"
            f"{valueColumn}: "
            f"{valueFormat.format(values[hoveredIndex])}<br>"
        )
        # forms an HTML item to display on hover as a new text field (uses the passed parameters to grab the relevant data)

        for columnName, value in hoverData.items():
        # goes through the hover text data
            hoverFieldText += f"{columnName}: {value}<br>"
            # adds that text to the hover field, too

        QToolTip.showText(QCursor.pos(), hoverFieldText, canvas)
        # displays the hover text field

### Ranking Chart Creator ###

    def drawRankingCharts(self):
        """Function to draw the relevant ranking charts"""

        startWin.progressWindow.taskSignal.emit("Placing numbers into ranks...")
        # updates the current task

        self.rankingsPage = QWidget()
        # makes a page (widget) for the rankings view
        self.pageStack.addWidget(self.rankingsPage)
        # adds the page to the stack

        self.rankingStack = QStackedWidget()
        # creates a widget stack for the ranking charts (allows the ranking charts to sit inside the box, without having to render one per chart)

        self.rankingPageLayout = QGridLayout(self.rankingsPage)
        # makes a layout for the page
        self.rankingPageLayout.setContentsMargins(0, 0, 0, 0)
        # removes content margins
        self.rankingPageLayout.addWidget(self.rankingStack)
        # adds the ranking box inside the layout

        for sheetName, dataframe in self.excelSheets.items():
        # goes through every sheet + dataframe in the excelSheet dictionary {sheet : df}
            self.s5taskProgress += 1
            # adds 1 to the progress
            startWin.progressWindow.progressSignal.emit(self.s5taskProgress, self.s5taskLength)
            # updates the current task progression
            if sheetName not in ("Total Summary", "Yearly Summary", "Monthly Summary", "Quarterly Summary"):
            # these sheets work differently
                if not dataframe.empty:
                # if the dataframe has data
                    labelColumn = dataframe.columns[0]
                    # grabs the 0th column's name (track/artist/album/period)
                    if sheetName not in ("Year Ranks", "Quarter Ranks", "Month Ranks", "Hour Ranks"):
                    # these sheets shouldn't be sorted by values (they're already sorted)
                        dataframe = dataframe.sort_values(by=self.sortColumn, ascending=False)
                        # ensures the dataframe contents are now sorted according to the sort column (playcount or time)
                    self.drawHBarChart(sheetName, dataframe, labelColumn, self.sortColumn)
                    # calls the chart drawer with the name of the sheet, the dataframe itself and the dataframe label/value column names

        rankChartList = list(self.rankingPages.keys())
        # gets all the rank chart names from the dictionary
        selectedChart = rankChartList[0]
        # grabs the 0th element
        rankChartList.remove(selectedChart)
        # removes that chart from the list

        self.rankingsDropdown.addItem(selectedChart)
        # adds the 0th chart
        self.rankingsDropdown.addItems(rankChartList)
        # adds all the available charts (grabs the names from the dictionary)

        self.rankingsDropdown.hide()
        # hides the secondary dropdown (since the overview page is the first to open)
        self.chartsDone()
        # calls the chart finaliser (sets up the pages + dropdown, shows window)

### Swap Ranking Charts ###

    def swapRankingChart(self):
        """Function to swap between the ranking charts"""

        selectedChart = self.rankingsDropdown.currentText()
        # grabs the currently selected chart from the dataframe dropdown
        selectedPage = self.rankingPages[selectedChart]
        # gets the page matching that chart from the dictionary
        selectedScroll: QScrollArea = self.rankingScrolls[selectedChart]
        # gets the scroll area matching that chart from the dictionary

        self.rankingStack.setCurrentWidget(selectedPage)
        # sets the active widget to the selected chart
        selectedScroll.verticalScrollBar().setValue(0)
        # resets the scroll of that page to 0 (top)

### Add Charts ###

    def addChart(self, chartName:str, canvas:FigureCanvasQTAgg, ranking:bool=False):
        """Function to dynamically add a chart + layout page"""

        page = QWidget()
        # makes a new widget (page) for the chart

        pageMainLayout = QGridLayout(page)
        # makes a layout for the whole page (simple QGrid)
        pageBox = QGroupBox()
        # a box, literally, to house the data
        pageMainLayout.addWidget(pageBox)
        # adds the box to the center of the layout

        pageLayout = QVBoxLayout(pageBox)
        # makes a vertical-only layout inside the box
        pageLayout.setContentsMargins(0, 0, 0, 0)
        # removes margins inside the layout

        if ranking:
        # if the chart is to sit in the ranking chart page, not the main one
            scrollArea = QScrollArea()
            # makes a scroll area (quite literally an area you can scroll)
            scrollArea.setContentsMargins(0, 0, 0, 0)
            # sets the margins to 0 (no padding)

            scrollArea.setWidgetResizable(True)
            # stops the canvas from resizing itself out of the box

            scrollArea.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
            # disables the horizontal scroll bar
            scrollArea.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
            # sets the vertical scroll bar to appear when necessary

            scrollWidget = QWidget(scrollArea)
            # a widget to sit inside the scroll area
            scrollWidget.setStyleSheet("background-color: #1E1E1E;")
            # ensures it uses the correct coloring 

            scrollLayout = QVBoxLayout(scrollWidget)
            # a layout to sit in the scroll area (helps with the canvas spreading)
            scrollLayout.setContentsMargins(0, 0, 0, 0)
            # sets the margins to 0 (no padding)
            scrollLayout.addWidget(canvas)
            # adds the canvas to that layout

            scrollArea.setWidget(scrollWidget)
            # makes the canvas sit inside the scroll area
            pageLayout.addWidget(scrollArea)
            # adds the scroll area to the layout

            self.rankingStack.addWidget(page)
            # adds the new page to the stack

            self.rankingScrolls[chartName] = scrollArea
            # stores a dynamic reference to the scroll area in the scroll dictionary
            self.rankingPages[chartName] = page
            # stores a dynamic reference to the page in the page dictionary

        else:
        # not a ranking chart = main
            pageLayout.addWidget(canvas)
            # adds the passed canvas to the box layout

            self.pageStack.addWidget(page)
            # adds the new page to the stack
            self.pages[chartName] = page
            # stores a dynamic reference to the page in the page dictionary

### Swap Charts ###

    def swapChart(self):
        """Function to swap between the charts"""

        selectedChart = self.chartDropdown.currentText()
        # grabs the current text of the chart dropdown

        if selectedChart == "Rankings":
        # ranking chart page (contains sub-pages)
            selectedPage = self.rankingsPage
            # sets the page to the rankings page
            self.rankingsDropdown.show()
            # displays the secondary dropdown
        else:
        # not the rankings page -> no sub-pages
            self.rankingsDropdown.hide()
            # hides the secondary dropdown
            if selectedChart == "Overview":
            # if the 'chart' is the overview page
                selectedPage = self.overviewPage
                # sets the page to be the overview page
            elif selectedChart == "Comparison":
            # if the 'chart' is the comparison page
                selectedPage = self.comparisonPage
                # sets the page to be the comparison page
            else:
            # not overview = dynamic page
                selectedPage = self.pages[selectedChart]
                # grabs the page reference

        self.pageStack.setCurrentWidget(selectedPage)
        # sets the page stack widget to match the selected item

### Charts Done ###

    def chartsDone(self):
        """Function to finalise the chart page creation -> transition to end"""

        self.activeCharts = []
        # a list of active charts

        for page in self.pages.keys():
        # goes through every chart draw in the charts dictionary
            self.activeCharts.append(page)
            # adds the chart to the list of active charts

        self.chartDropdown.addItem("Overview")
        # adds the overview page as the first (default) selection
        if self.comYearValid or self.comQuarterValid or self.comMonthValid:
        # if any of the booleans are true
            self.chartDropdown.addItem("Comparison")
            # adds the comparison page as the second selection
        self.chartDropdown.addItem("Rankings")
        # adds the rankings page as the third selection
        self.chartDropdown.addItems(self.activeCharts)
        # adds all the actual chart names, too

        QTimer.singleShot(750, startWin.progressWindow.hide)
        # hides the progress window
        QTimer.singleShot(500, self.show)
        # once all the charts are drawn, shows the window 





### Progress Window ###

class ProgressWindow(QMainWindow):
    """Progress display window class"""

    progressSignal = pyqtSignal(int, int)
    """A PyQt signal to indicate current progress (percentage) in task (int, int)"""
    taskSignal = pyqtSignal(str)
    """A PyQt signal to update the task label (str)"""
    currentSignal = pyqtSignal(int)
    """A PyQt signal to update the current task progress (of overall) (int)"""
    overallSignal = pyqtSignal(int)
    """A PyQt signal to indicate overall progress (int)"""
    logSignal = pyqtSignal(str)
    """A PyQt signal to enter a message to the deque (str)"""

    def __init__(self, colorDict: dict[str, str]):
    # init 1
        super().__init__()
        # init 2

    ### Init / Basic ###

        self.mainIcon = iconPath
        # the program's main icon
        self.programName = f"Spotify History Analyser"
        # stores the program name

        self.windowSizeX = 400
        self.windowSizeY = 250
        # stores the window sizes

    ### Basic Window Setup ###

        self.setWindowTitle(self.programName)
        # the window title
        self.setWindowIcon(QIcon(self.mainIcon))
        # the window icon
        self.setFixedSize(QSize(self.windowSizeX, self.windowSizeY))
        # the window size

        self.mainWidget = QWidget()
        # the main widget to use as the base
        self.mainLayout = QVBoxLayout(self.mainWidget)
        # main layout

        # self.nestedLayout = QVBoxLayout()
        # nested layout

        self.setCentralWidget(self.mainWidget)
        # makes the central widget the actual central widget

    ### Progress Elements ###

        self.colorDict = colorDict
        # grabs the parameter dictionary of colors

        self.progressTaskLabel = QLabel("Starting processing...")
        # label to display current task
        self.progressTaskLabel.setStyleSheet(f"""
            QLabel {{
                font-size: 17px;
                font-style: italic;
                font-weight: bold;
                color: {self.colorDict["WindowText"]};
            }}
        """)
        # styling
        self.progressTaskLabel.setFixedSize(350, 55)
        # fixed size
        self.progressTaskLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # centers the text

        self.progressBar = QProgressBar()
        # progress bar to display current task's progress
        self.progressBar.setStyleSheet(f"""
            QProgressBar {{
                background-color: {self.colorDict["Base"]};
                border: 1px solid black;
                border-radius: 6px;
                height: 16px;
            }}

            QProgressBar::chunk {{
                background-color: {self.colorDict["Highlight"]};
                border: 1px solid black;
                border-radius: 6px;
            }}
        """)
        # styling
        self.progressBar.setTextVisible(False)
        # no text
        self.progressBar.setFixedSize(350, 25)
        # fixed size
        self.progressBar.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # centers the bar

        self.progressOverallLabel = QLabel("0 / 5")
        # label to display overall progress
        self.progressOverallLabel.setFixedSize(350, 35)
        # fixed size
        self.progressOverallLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # centers the text

        self.logDeque = deque(maxlen = 50)
        # a deque to display console-like text
        # self.logLabel = QLabel("")
        # a label to display the 'console'
        # self.logLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # centers the text

        # self.cancelButton = QPushButton("Cancel")
        # button to cancel task
        # self.cancelButton.setFixedSize(125, 75)
        # fixed size

        # self.mainLayout.addLayout(self.nestedLayout)
        # self.mainLayout.addWidget(self.logLabel)
        # adds the nested layout to the left, 'console' to the right

        self.mainLayout.addWidget(self.progressTaskLabel, alignment=Qt.AlignmentFlag.AlignCenter)
        self.mainLayout.addWidget(self.progressBar, alignment=Qt.AlignmentFlag.AlignCenter)
        self.mainLayout.addWidget(self.progressOverallLabel, alignment=Qt.AlignmentFlag.AlignCenter)
        # adds labels and bar to layout

    ### Variables ###

        self.taskLength = 5
        # the overall task length

    ### Connections ###

        self.progressSignal.connect(self.updateProgress)
        # progress signal -> progress update function
        self.logSignal.connect(self.updateLogger, Qt.ConnectionType.QueuedConnection)
        # log signal -> logger update function
        self.taskSignal.connect(lambda t: self.progressTaskLabel.setText(t), Qt.ConnectionType.QueuedConnection)
        # sets the text from the per-task signal to the task label
        self.currentSignal.connect(lambda c: self.progressOverallLabel.setText(f"{min(c, self.taskLength)} / {self.taskLength}"), Qt.ConnectionType.QueuedConnection)
        # sets the text from the overall signal to the progress label
        self.overallSignal.connect(lambda o: setattr(self, "taskLength", o), Qt.ConnectionType.QueuedConnection)
        # sets the overall task length to the signal's sent value

### Progress Update ###

    def updateProgress(self, current: int, total: int):
        """Function to update the progress bar with new values"""
        self.progressBar.setMaximum(total)
        # sets the total the progress bar can be (per-task)
        self.progressBar.setValue(current)
        # sets the current value

### Update Log ###

    def updateLogger(self, message: str):
        """Function to update the logging console with a new message"""
        self.logDeque.append(message)
        # adds the message to the deque
        fullString = ("\n".join(self.logDeque))
        # joins the lines together by newlines
        # self.logLabel.setText(f"{fullString}")
        # sets the text to match

### Cancel ###

    def backToSHA(self):
        """Function to return to the SHA configuration"""
        startWin.show()
        # re-opens the starter window
        startWin.labelSwap.emit("Please configure your Spotify Analyser options\nFor any extra information, hover over any text field!")
        # resets the main window's inform text
        self.close()
        # closes the chart window





### Rich QPushButton Class ###

class RichPushButton(QPushButton):
    """Class to support checking buttons being pressed with either mouse button for different actions"""
    def __init__(self, text: str, func: Callable[[str], None], parent = None):
    # init
        super().__init__(text, parent)
        # init 2
        self.parentFunction = func
        # stores a reference to the parent's function to be called with

    def mousePressEvent(self, event: QMouseEvent):
        """The event catcher, checks what button was pressed"""
        if event.button() == Qt.MouseButton.LeftButton:
        # if the button responsible for the event is the left button (left-click)
            self.parentFunction(self, "Left")
            # calls the passed parent function with self + left argument

        elif event.button() == Qt.MouseButton.RightButton:
        # if the button responsible for the event is the right button (right-click)
            self.parentFunction(self, "Right")
            # calls the passed parent function with self + right argument

        elif event.button() == Qt.MouseButton.MiddleButton:
        # if the button responsible for the event is the middle button (MMB)
            self.parentFunction(self, "Middle")
            # calls the passed parent function with self + middle argument

        super().mousePressEvent(event)
        # acts on the event





### Stage 1: Raw JSON Processor ###

def StageOne(zipPath: Path):
    """Stage 1: Zip file of .jsons -> one list"""
    global stageOneOutput
    # global -> local

    stageOneOutput = []
    # clears the list (prevents accumulated data)

    if not os.path.isfile(zipPath):
    # if the path doesn't exist
        startWin.show()
        # displays the main window
        startWin.missingHistoryFile()
        # calls the missing history file function to display a prompt
        return
        # stops the function

    with zipfile.ZipFile(zipPath, "r") as dataFiles:
    # opens the zip file via formed path

        dataFileList = dataFiles.namelist()
        # grabs every file inside the .zip (includes some garbage)
        jsonNames = [file for file in dataFileList if file.endswith("json")]
        # goes through all the files in the list of data files, only grabs files that end in.json
        jsonNames.sort()
        # somewhat sorts the files

        s1taskLength = len(jsonNames)
        # grabs the length of the list of json files
        startWin.progressWindow.taskSignal.emit("Reading JSON files, collecting data...")
        # updates the current task
        startWin.progressWindow.currentSignal.emit(1)
        # updates the overall task progression

        if dsiExport:
        # if the config option for DSI is on, uses a pre-set list
            removeableFields = ["platform", "conn_country", "ip_addr", "ip_addr_decrypted", "episode_name", "episode_show_name", "spotify_episode_uri",
                                "audiobook_title", "audiobook_uri", "audiobook_chapter_uri", "audiobook_chapter_title",
                                "reason_start", "reason_end", "shuffle", "skipped", "username", "offline", "user_agent_decrypted", "offline_timestamp", "incognito_mode"]
            # the list of fields DSI doesn't use at all

        else:
        # if the config option for DSI export isn't on
            removeableFields = [
                "conn_country", 
                "ip_addr", 
                "ip_addr_decrypted",
                "episode_name", 
                "episode_show_name", 
                "spotify_episode_uri"
                "audiobook_title", 
                "audiobook_uri", 
                "audiobook_chapter_uri", 
                "audiobook_chapter_title", 
                "offline_timestamp", 
                "username", 
                "user_agent_decrypted",
                "incognito_mode"
                ]
            # the base list of information to filter out (there is borderline no reason to keep any of these - audiobooks are deprecated and only show up on extremely old data)

            if not cfgPlatform:
                removeableFields.append("platform")
            if not cfgStartReason:
                removeableFields.append("reason_start")
            if not cfgEndReason:
                removeableFields.append("reason_end")
            if not cfgShuffle:
                removeableFields.append("shuffle")
            if not cfgSkipped:
                removeableFields.append("skipped")
            if not cfgOffline:
                removeableFields.append("offline")
            # adds all the unwanted optional fields to the list of removeable fields

        progress = 0
        # counter

        for jsonFile in jsonNames:
            # goes through json files one by one
            content = dataFiles.read(jsonFile)
            # reads the file
            jsonData = json.loads(content)
            # picks out the data from the read file

            for spotifyStream in jsonData:
            # goes through each individual stream in the loaded json file
                for unwantedField in removeableFields:
                # takes a field from the list of fields to get rid of
                    spotifyStream.pop(unwantedField, None)
                    # removes that field from each stream
                stageOneOutput.append(spotifyStream)
                # pushes the current stream's info into the output list

            progress += 1
            # adds 1 to counter every time a file is read
            startWin.progressWindow.progressSignal.emit(progress, s1taskLength)
            # signals the progress window every time a JSON file is read

        StageTwo()
        # runs the next stage





### Stage 2: Raw Output -> Formatted Data ###

def StageTwo():
    """Stage 2: Raw Stage 1 output list -> list of nicely formatted data"""
    global stageTwoOutput
    # global -> local

    stageTwoOutput = []
    # clears the list (prevents accumulated data)

    startWin.progressWindow.taskSignal.emit("Condensing and reformatting data...")
    # updates the current task
    startWin.progressWindow.currentSignal.emit(2)
    # updates the overall task progression

    s2taskLength = len(stageOneOutput)
    # grabs the length of the task
    s2progress = 0
    # counter
    s2divider = int(s2taskLength / 250)
    # gets a divider (this many items must be looped before updating UI), targets 250 total updates for UI (reasonable in ~10-20 seconds)

    for stream in stageOneOutput:
    # for every stream in the list of streams from stage 1

        streamTimestamp = stream.get("ts")
        # grabs the timestamp (default format is ISO (YYYY-MM-DDTHH:MM:SSZ))
        streamTempTS = datetime.datetime.fromisoformat(streamTimestamp)
        streamDateTS = streamTempTS.strftime("%Y-%m-%d")
        streamTimeTS = streamTempTS.strftime("%H:%M:%S")
        # timestamp-related stuff (splits into two, formats the stamp(s) better (Year-Month-Day + Hour:Minute:Second))

        streamPlatform = stream.get("platform")
        # gets the platform (if it exists)

        streamPlaytime = stream.get("ms_played")
        # gets the playtime of the stream

        streamName = stream.get("master_metadata_track_name")
        singleStreamArtist = stream.get("master_metadata_album_artist_name")
        singleStreamAlbum = stream.get("master_metadata_album_album_name")
        # gets the names of the track, artist and album

        streamURI = stream.get("spotify_track_uri")
        # gets the URI (identifier) of the track

        streamStartR = stream.get("reason_start")
        streamEndR = stream.get("reason_end")
        # gets the start and end reasons of the tracks

        streamShuffle = stream.get("shuffle")
        streamSkipped = stream.get("skipped")
        streamOffline = stream.get("offline")
        # grabs all the different user playback states
        
        stageTwoOutput.append({
            "Track": streamName,
            "Duration": streamPlaytime,
            "Date": streamDateTS,
            "Time": streamTimeTS,
            "Total Time": streamPlaytime,
            "Artist": singleStreamArtist,
            "Album": singleStreamAlbum,
            "Start Reason": streamStartR,
            "End Reason": streamEndR,
            "Shuffle": streamShuffle,
            "Skipped": streamSkipped,
            "Platform": streamPlatform,
            "URI": streamURI,
            "Offline": streamOffline
        })
        # appends the output list with a new dictionary containing the data for this stream

        s2progress += 1
        # adds 1 to counter
        if s2progress % s2divider == 0:
        # every x streams (total ~250 updates, for a 100k stream user = every 400 streams -> UI update)
            startWin.progressWindow.progressSignal.emit(s2progress, s2taskLength)
            # updates the current task progression

    StageThree()
    # runs the next stage





### Stage 3: Mathematician ###

def StageThreeHelper(fakeList: pd.Series) -> dict[str, int]:
    """Helper function that takes a Pandas Series, calculates every value's frequency -> dictionary"""

    return dict(Counter(x for x in fakeList if pd.notna(x)))
    # counts every value occurance in the passed series, ignores empty values, turns into a dict
    # eg. [Windows 10 Build XYZ, Android XYZ, Samsung XYZ, Windows 10 Build XYZ] -> {Windows 10 Build XYZ: 2, Android XYZ: 1, Samsung XYZ: 1}



def StageThree():
    """Stage 3: Formatted data -> grouped, calculated data"""
    global stageThreeData, stageThreeOutput
    # global -> local

    stageThreeData = pd.DataFrame(stageTwoOutput)
    # treats the list of dictionaries as a single dataframe

    if not dsiExport:
    # if DSI exporting isn't true, uses the "main" method of grouping
        startWin.progressWindow.taskSignal.emit("Grouping and calculating data totals...")
        # updates the current task
        startWin.progressWindow.currentSignal.emit(3)
        # updates the overall task progression
        startWin.progressWindow.progressSignal.emit(0, 3)
        # updates the current task progression

        stageThreeOutput = stageThreeData.groupby(["Track", "Artist", "Album"]).agg({"Duration": list, "Date": list, "Time": list, "Total Time": "sum", "Start Reason": StageThreeHelper, "End Reason": StageThreeHelper, "Shuffle": StageThreeHelper, "Skipped": StageThreeHelper, "Platform": StageThreeHelper, "URI": StageThreeHelper, "Offline": StageThreeHelper})
        # combines all occurances of a track that has the same name, artist and album into one multi-index - creates a dictionary for most pieces of info, except duration, which it sums up (as milliseconds)
        startWin.progressWindow.progressSignal.emit(1, 3)
        # updates the current task progression

        stageThreeOutput.insert(0, "Playcount", stageThreeOutput["Date"].str.len())
        # inserts a playcount column that counts the total plays of that track (counts the length of date strings for the track)
        startWin.progressWindow.progressSignal.emit(2, 3)
        # updates the current task progression

        stageThreeOutput.to_csv(finalCsvPath, index=True)
        # pushes the whole modified dataframe into a CSV file, now with Track, Artist and Album as multi-index 
        startWin.progressWindow.progressSignal.emit(3, 3)
        # updates the current task progression

        StageFour(True)
        # runs the next stage

    else:
    # if the config setting for DSI exporting is enabled
        startWin.progressWindow.taskSignal.emit("Grouping and calculating DSI data totals...\nForming DSI summary dictionary...")
        # updates the current task
        startWin.progressWindow.currentSignal.emit(3)
        # updates the overall task progression
        startWin.progressWindow.progressSignal.emit(0, 3)
        # updates the current task progression

        dsiStageThreeOutput = stageThreeData.groupby("Track").agg({"Artist": "first", "Album": "first", "Duration": list, "Date": list, "Time": list, "Total Time": "sum", "URI": lambda x: list(dict.fromkeys(x.dropna()))})
        # stores the csvData as a groupby of just the track (this is what DSI requires to function)
        stageThreeData.insert(0, "Playcount", 1)
        # inserts a playcount of 1 per column
        dsiStageThreeOutput.insert(0, "Playcount", dsiStageThreeOutput["Date"].str.len())
        # inserts a playcount column (to both dataframes) that counts the total plays of that track (counts the length of date strings for the track)

        startWin.progressWindow.progressSignal.emit(1, 3)
        # updates the current task progression

        csvSeconds = float(dsiStageThreeOutput["Total Time"].sum() / 1000)
        # takes the total seconds from the dataframe's total time (milliseconds)
        csvMinutes = float(csvSeconds / 60)
        # turns the second variable to minutes
        csvHours = float(csvMinutes / 60)
        # turns the minute variable to hours
        csvPlaycount = int(dsiStageThreeOutput["Playcount"].sum())
        # counts the total amount of playcount appearances
        csvAverageMin, csvAverageSec = divmod(int(csvSeconds / csvPlaycount), 60)
        # averages the total playtime across all tracks
        csvAverage = f"{int(csvAverageMin)}:{int(csvAverageSec):02d}"
        # turns the average into a string of m:ss

        top10TrackDF = dsiStageThreeOutput.nlargest(10, "Total Time")
        # grabs the 10 highest in the total time column
        top10Tracks = {}
        # empty dict to hold the top track data
        for rank, (index, row) in enumerate(top10TrackDF.iterrows(), start=1):
        # goes through every row in the dataframe, gets the rank (row number), index (name of the track) and row data
            for uri in row["URI"]:
            # if there's more than 1 URI stored in the row (multi-URI tracks)
                top10Tracks[uri] = {"Time": row["Total Time"], "Count": row["Playcount"], "Rank": rank}
                # stores that URI as the key of the dict, with a nested dictionary of Time, (Play)Count and Rank as its keys

        top10ArtistDF = stageThreeData.groupby("Artist").agg({"Total Time": "sum", "Playcount": "sum", "URI": lambda x: list(dict.fromkeys(x.dropna()))}).nlargest(10, "Total Time")
        # groups the original data by artists, adds up the total time and playcounts, keeps the URIs intact, then gets the 10 highest from that datarframe
        top10Artists = {}
        # empty dict...
        for rank, (index, row )in enumerate(top10ArtistDF.iterrows(), start=1):
        # goes through every row in the dataframe...
            for uri in row["URI"]:
            # if there's more than...
                top10Artists[uri] = {"Time": row["Total Time"], "Count": row["Playcount"], "Rank": rank}
                # stores that URI..

        top10AlbumDF = stageThreeData.groupby("Album").agg({"Total Time": "sum", "Playcount": "sum", "URI": lambda x: list(dict.fromkeys(x.dropna()))}).nlargest(10, "Total Time")
        # groups the original data by albums, adds up the total time and playcounts, keeps the URIs intact, then gets the 10 highest from that datarframe
        top10Albums = {}
        # empty dict...
        for rank, (index, row) in enumerate(top10AlbumDF.iterrows(), start=1):
        # goes through every row in the dataframe...
            for uri in row["URI"]:
            # if there's more than...
                top10Albums[uri] = {"Time": row["Total Time"], "Count": row["Playcount"], "Rank": rank}
                # stores that URI...

        uniqueTracks = len(stageThreeData["Track"].unique())
        # grabs the number of unique tracks
        uniqueArtists = len(stageThreeData["Artist"].unique())
        # grabs the number of unique artists
        uniqueAlbums = len(stageThreeData["Album"].unique())
        # grabs the number of unique albums

        hourlyPlays = (stageThreeData["Time"].str[:2].value_counts().sort_index()).to_dict()
        # gets the Time column from stage 2 (3 start), gets the first 2 letters (eg. *14*:32:41 or *02*:58:01), counts the values and sorts -> dictionary of {"00": somenumber, "01": someothernumber}

        startWin.progressWindow.progressSignal.emit(2, 3)
        # updates the current task progression

        dsiTimes = {
            "totalHours": csvHours,
            "totalMinutes": csvMinutes,
            "totalSeconds": csvSeconds,
            "totalPlays": csvPlaycount,
            "totalAverage": csvAverage,
            "topTracks": top10Tracks,
            "topArtists": top10Artists,
            "topAlbums": top10Albums,
            "hourlyPlays": hourlyPlays,
            "uniqueTracks": uniqueTracks,
            "uniqueArtists": uniqueArtists,
            "uniqueAlbums": uniqueAlbums,
            "timestamp": time.time()
        }
        # constructs a dictionary of data for DSI to use

        with open(dsiTotalTimePath, "w", encoding="utf-8") as times:
        # opens totalTimes.json
            json.dump(dsiTimes, times, indent=3)
            # pushes the times dictionary to the file

        dsiStageThreeOutput = dsiStageThreeOutput.explode("URI")
        # "explodes" the dataframe (takes all the tracks with multiple URIs and splits them into their own rows with identical data across the track's URIs)
        dsiStageThreeOutput.set_index("URI", inplace=True)
        # sets the index to URI
        dsiStageThreeOutput.to_csv(dsiCsvPath, index=True)
        # pushes the whole modified dataframe into a CSV file, now with URI as index

        startWin.progressWindow.progressSignal.emit(3, 3)
        # updates the current task progression

        startWin.show()
        # re-opens the menu screen
        QTimer.singleShot(500, startWin.progressWindow.close)
        # closes the progress window





### Stage 4: Summary ###

def StageFourListHelper(data: pd.DataFrame, columnName: str, divisor: int) -> list:
    """Helper function that takes passed parameters and returns a list of strings used for summarising (tracks, albums, artists)"""

    results = []
    # list of resulting strings (empty at start)

    for num, (_, row) in enumerate(data.iterrows(), start=1):
    # goes through every row in the passed dataframe

        playcountString = f"Played {row['Playcount']:,.0f} times"
        # forms a string of how many times the item has been played
        playtimeString = f"Played for {row['Total Time'] / divisor:,.1f} {topTimeFormat.lower()}"
        # forms a string of how long the item has been played for

        artistString = f"\n{row['Artist']}" if columnName in ("Track", "Album") else ""
        # for column and album dataframes, adds the artist on a newline
        firstApperanceString = f"\nFirst played on {pd.Timestamp(row['First']).strftime("%B %d %Y")}"
        # forms a string of when the item was first played on a newline

        if topSelectionType == "Plays":
        # if the selected ranking type is Play(count)
            detailString = f"{playcountString}\n{playtimeString}"
            # string with playcount first
        else:
        # if the selected ranking type is Time
            detailString = f"{playtimeString}\n{playcountString}"
            # string with playtime first

        results.append(
            f"{row[columnName]}\n"
            # eg. #2: Diamonds & Dancefloors
            f"{detailString}"
            # eg. Played 6,322 times \n Played for 963,430 minutes
            f"{firstApperanceString}"
            # eg. First played on August 2nd, 2021
            f"{artistString}"
            # eg. Ava Max (only gets added for albums and tracks, artists don't need that clarification)
        )
        # adds the formed string to the list of strings

    return results
    # returns the list of strings



def StageFourDateHelper(data: pd.DataFrame, timePeriod: str, columnName: str, count: int, divisor: int) -> list:
    """Helper function that takes passed parameters and returns a list of date-based durations (months/years)"""

    results = []
    # list of resulting strings (empty at start)

    dateData = (data.resample(timePeriod, on="Date").agg({"Duration": "sum", "Date": "count"}).rename(columns={"Date": "Playcount", "Duration": "Total Time"}))
    # resamples the passed date based on the passed period 

    if columnName == "Total Time":
    # if using time-based ranking
        topDates = dateData.nlargest(count, "Total Time")
        # gets the top x dates with the highest playtimes
    else:
    # using count-based ranking
        topDates = dateData.nlargest(count, "Playcount")
        # gets the top x dates with the highest playcounts


    for num, (date, row) in enumerate(topDates.iterrows(), start=1):
    # goes through every row in the dataframe, grabs the date and row data

        playcountString = f"Played {(row['Playcount']):,.0f} songs"
        # forms a string of how many times the item has been played
        playtimeString = f"Played for {(row['Total Time'] / divisor):,.1f} {topTimeFormat.lower()}"
        # forms a string of how long the item has been played for

        if topSelectionType == "Plays":
        # if the selected ranking type is Play(count)
            detailString = f"{playcountString}\n{playtimeString}"
            # string with playcount first
        else:
        # if the selected ranking type is Time
            detailString = f"{playtimeString}\n{playcountString}"
            # string with playtime first

        if timePeriod == "YS":
        # if the called period is Year Start
            dateString = date.strftime("%Y")
            # formats the date to just year (eg. 2015 or 2026)
        else:
        # called period not Year -> Month Start
            dateString = date.strftime("%B %Y")
            # formats the month and year (since this only accepts individual month calls) -> (eg. June 2025 or September 2017)

        results.append(
            f"{dateString}\n"
            # eg. #2: June 2021 \n Played 6,322 times \n Played for 963,430 minutes
            f"{detailString}"
        )
        # adds the formed string to the list of strings

    return results
    # returns the list of strings



def StageFourDictHelper(series: pd.Series, normalise: bool=False) -> dict:
    """Function to help count dictionary totals"""
    total = Counter()
    # starts a counting total

    for cell in series.dropna():
    # goes through every cell of the series (drops empty cells)
        if not isinstance(cell, dict):
        # if the cell  isn't a dictionary
            continue
            # moves to next
        
        for keyName, count in cell.items():
        # gets the name of the key and the count of the key (eg. the platform cell may contain {"Windows 10 Build...": 593, "Android 11 OS...": 53})
            if normalise:
            # if calling to normalise (only the platform cells need this)
                keyName = StageFourPlatformHelper(keyName)
                # normalises (eg. "Windows 10 Build 19403.53" -> Windows)
            total[keyName] += count
            # adds the found count to that key's entry in the total

    return dict(total)
    # turns the counter into a dictionary, returns



def StageFourPlatformHelper(platform: str) -> str:
    """Function to normalise platform names"""

    platform = platform.lower()
    # ensures the string is lowercase (easier matches)

    if "chrome" in platform:
    # if the platform has "chrome"
        platform = "Chrome"
        # uses Chrome as platform name (rather than something like "web_player;chrome XY.Z")
    elif "firefox" in platform:
        platform = "Firefox"
        # uses Firefox as platform name
    elif "edge" in platform:
    # if the platform has "edge"
        platform = "Edge"
        # uses Edge as platform name
    elif "opera" in platform:
    # if the platform has "opera"
        platform = "Opera"
        # uses Opera as platform name
    elif "safari" in platform:
    # if the platform has "safari"
        platform = "Safari"
        # uses Safari as platform name
    elif "windows" in platform:
    # if the platform has "windows"
        platform = "Windows"
        # uses Windows as platform name (rather than something like "Windows 10 (10.0.19043; x64)")
    elif "linux" in platform:
    # if the platform has "linux"
        platform = "Linux"
        # uses Linux as platform name (rather than something like "Linux-bazite-10.53")
    elif "android" in platform:
    # if the platform has "android"
        platform = "Android"
        # uses Android as platform name (rather than something like "Android OS 11 API 30 (<brandname>, <model>)")
    elif any(x in platform for x in ["playstation", "ps4", "ps5"]):
    # if the platform has any playstation-related name
        platform = "PlayStation"
        # uses PlayStation as platform name
    elif "xbox" in platform:
    # if the platform has "xbox"
        platform = "XBOX"
        # uses XBOX as platform name
    elif "ios" in platform:
    # if the platform has "ios"
        platform = "iOS"
        # uses iOS as platform name (rather than something like "iOS 9.3.1 (iPhone<model>)")
    elif any(x in platform for x in ["os x", "mac os", "macos"]):
    # if any of the Mac OS naming schemes are in the platform name
        platform = "Mac OS"
        # uses Mac OS as platform name
    
    else:
    # no obvious match
        platform = platform.split(" ", 1)[0].capitalize()
        # splits the name by first space, keeps only the first part (helps with random names like TVs, dedicated players, etc)

    return platform
    # returns the normalised platform name



def StageFourStrftimeHelper(datetime: str) -> str:
    """Function to standardise date strings according to config"""

    if dateFormat == "Day":
    # if the date format is set to day first (eg. 10 Dec 2026)
        return pd.Timestamp(datetime).strftime(" %d %b %Y").replace(" 0", " ").strip()
        # returns the formatted datetime string
    elif dateFormat == "Month":
    # if the date format is set to month first (eg. Dec 10 2026)
        return pd.Timestamp(datetime).strftime("%b %d %Y").replace(" 0", " ").strip()
        # returns the formatted datetime string
    else:
    # if the date format is set to year first (eg. 2026 Dec 10)
        return pd.Timestamp(datetime).strftime("%Y %b %d").replace(" 0", " ").strip()
        # returns the formatted datetime string



def StageFour(liveData: bool):
    """Stage 4: Summary function"""
    global excelSheets, extraInfoDict, yearsAvailable
    global topTrackCount, topArtistCount, topAlbumCount, topYearCount, topQuarterCount, topMonthCount
    # global -> local

    startWin.progressWindow.taskSignal.emit("Forming neat summaries...")
    # updates the current task
    startWin.progressWindow.currentSignal.emit(4)
    # updates the overall task progression
    startWin.progressWindow.progressSignal.emit(0, 10)
    # updates the current task progression

    if liveData:
    # live data means "program ran through stages 1-3 prior and has data in variables" vs reading from file
        stageFourInitial = stageThreeOutput.reset_index()
        # grabs the variable data instead
    else:
    # starting from this stage
        stageFourInitial = pd.read_csv(finalCsvPath)
        # opens the finalised Stage 3 CSV file
        literalColumns = ["Date", "Duration", "Time", "Platform", "Start Reason", "End Reason", "Shuffle", "Skipped", "Offline"]
        # colums of the dataframe that should have literal evaluation applied (when saving the file, they get turned into strings, eg. "[list, of, elements]" rather than storing the list on its own)
        for column in literalColumns:
        # goes through every column in the list
            if column in stageFourInitial.columns:
            # if that column exists in the dataframe's columns
                stageFourInitial[column] = stageFourInitial[column].apply(lambda x: ast.literal_eval(x) if pd.notna(x) else ({} if column not in ["Date", "Duration", "Time"] else []))
                # stores it again as a literal evaluation version (removes string markers (quotes)), if there's data (otherwise stores an empty dict or list)

    startWin.progressWindow.progressSignal.emit(1, 10)
    # updates the current task progression

### Time Divisor ###

    if topTimeFormat == "Seconds":
    # if selected time format is seconds
        timeDivisor = 1000
        # sets the divider to 1,000 (ms -> seconds = 1,000 : 1)
    elif topTimeFormat == "Minutes":
    # if selected time format is minutes
        timeDivisor = 60000
        # sets the divider to 60,000 (ms -> minutes = 60,000 : 1)
    elif topTimeFormat == "Hours":
    # if selected time format is hours
        timeDivisor = 3600000
        # sets the divider to 3,600,000 (ms -> hours = 3,600,000 : 1)
    else:
    # selected time must be days
        timeDivisor = 86400000
        # sets the divider to 86,400,000 (ms -> days = 86,400,000 : 1)

### Top Selection ###
    
    if topSelectionType == "Plays":
    # if the selected method is to get the songs by playcount
        sortColumn = "Playcount"
        # uses the playcount as the column to rank with
    else:
    # if not playcount -> time 
        sortColumn = "Total Time"
        # uses the total time as the column to rank with

### Top Lists ###

    topTrackList = []
    topArtistList = []
    topAlbumList = []
    topMonthList = []
    topYearList = []
    # empty lists of the top items (lists of strings)

### Top Dataframes (Raw) ###

    topTracks = pd.DataFrame()
    topArtists = pd.DataFrame()
    topAlbums = pd.DataFrame()
    # overall top details

    topYearTracks = pd.DataFrame()
    topYearArtists = pd.DataFrame()
    topYearAlbums = pd.DataFrame()
    # yearly top details

    topQuarterTracks = pd.DataFrame()
    topQuarterArtists = pd.DataFrame()
    topQuarterAlbums = pd.DataFrame()
    # quarterly top details

    topMonthTracks = pd.DataFrame()
    topMonthArtists = pd.DataFrame()
    topMonthAlbums = pd.DataFrame()
    # monthly top details

### Date Manipulation ###

    stageFourDateFrame = (stageFourInitial.explode(["Date", "Duration", "Time"]).reset_index(drop=True))
    # ensures the date and duration columns aren't stacked

    stageFourDateFrame["Date"] = pd.to_datetime(stageFourDateFrame["Date"])
    # ensures the dataframe now uses actual datetime format for the "date" column
    stageFourDateFrame["Duration"] = pd.to_numeric(stageFourDateFrame["Duration"])
    # ensures the dataframe now uses numbers for durations (shouldn't lead to "object" type errors)

    if dateStartOR:
    # if the start date override has been set (limiting data startpoint)
        stageFourDateFrame = stageFourDateFrame[(stageFourDateFrame["Date"] >= pd.to_datetime(dateStartOR))]
        # excludes all time before the set starting point
    if dateEndOR:
    # if the end data override has been set (limiting data endpoint)
        stageFourDateFrame = stageFourDateFrame[(stageFourDateFrame["Date"] <= pd.to_datetime(dateEndOR))]
        # excludes all time after the set ending point

    earliestDate = stageFourDateFrame["Date"].min().strftime("%B %d, %Y").replace(" 0", " ")
    # gets the "lowest" (earliest) date from the megalist of dates
    latestDate = stageFourDateFrame["Date"].max().strftime("%B %d, %Y").replace(" 0", " ")
    # gets the "highest" (latest) date from the megalist of dates

    if dateStartOR or dateEndOR:
    # if either limiting is enabled
        startWin.progressWindow.logSignal.emit(f"{timestamper()} | Streams' start point: {earliestDate}, end point: {latestDate}")
        # uses slightly different formatting for limited streams' user inform
    else:
    # neither is on
        startWin.progressWindow.logSignal.emit(f"{timestamper()} | Streamed dates range from {earliestDate} to {latestDate}")
        # user inform

    startWin.progressWindow.progressSignal.emit(2, 10)
    # updates the current task progression

### Top Tracks ###

    if topTrackCount >= 1:
    # if the selected number is now more than one (ensures user wants to get top tracks)

        stageFourTrackData: pd.DataFrame = stageFourDateFrame.groupby("Track").agg(**{
                "Total Time": ("Duration", "sum"),
                "Playcount": ("Date", "count"),
                "First": ("Date", "min"),
                "Artist": ("Artist", lambda x: ", ".join(x.unique()))
        }).reset_index()
        # grabs the relevant information for the tracks

        topTracks = stageFourTrackData.nlargest(topTrackCount, sortColumn)
        # uses the user-configured number of top tracks and the predetermined column to sort by
        topTracks["First"] = topTracks["First"].apply(StageFourStrftimeHelper)
        # calls the datetime formatter on the selected top items

        topTrackList = StageFourListHelper(topTracks, "Track", timeDivisor)
        # calls the helper function to get the list of top tracks

    startWin.progressWindow.progressSignal.emit(3, 10)
    # updates the current task progression

### Top Artists ###

    if topArtistCount >= 1:
    # if the selected number is now more than one (ensures user wants to get top artists)

        stageFourArtistData: pd.DataFrame = stageFourDateFrame.groupby("Artist").agg(**{
                "Total Time": ("Duration", "sum"),
                "Playcount": ("Date", "count"),
                "First": ("Date", "min")
        }).reset_index()
        # aggregates the data for artists 

        topArtists = stageFourArtistData.nlargest(topArtistCount, sortColumn)
        # gets the top artists from the dataframe
        topArtists["First"] = topArtists["First"].apply(StageFourStrftimeHelper)
        # calls the datetime formatter on the selected top items

        topArtistList = StageFourListHelper(topArtists, "Artist", timeDivisor)
        # calls the helper function to get the list of top artists

    startWin.progressWindow.progressSignal.emit(4, 10)
    # updates the current task progression

### Top Albums ###

    if topAlbumCount >= 1:
    # if the selected number is now more than one (ensures user wants to get top albums)

        stageFourAlbumData: pd.DataFrame = stageFourDateFrame.groupby("Album").agg(**{
                "Total Time": ("Duration", "sum"),
                "Playcount": ("Date", "count"),
                "First": ("Date", "min"),
                "Artist": ("Artist", lambda x: ", ".join(x.unique()))
        }).reset_index()
        # aggregates the data for albums

        topAlbums = stageFourAlbumData.nlargest(topAlbumCount, sortColumn)
        # gets the top albums from the dataframe
        topAlbums["First"] = topAlbums["First"].apply(StageFourStrftimeHelper)
        # calls the datetime formatter on the selected top items

        topAlbumList = StageFourListHelper(topAlbums, "Album", timeDivisor)
        # calls the helper function to get the list of top albums

    startWin.progressWindow.progressSignal.emit(5, 10)
    # updates the current task progression

### Top Years ###

    if topYearCount >= 1:
    # if there's at least 1 year requested

        topYearList = StageFourDateHelper(stageFourDateFrame, "YS", sortColumn, topYearCount, timeDivisor)
        # gets the list of the highest years

        if topYearCount > len(topYearList):
        # if there's more requested years than there are in data
            topYearCount = len(topYearList)
            # sets to match (visual QoL only)

    startWin.progressWindow.progressSignal.emit(6, 10)
    # updates the current task progression

### Top Quarters ###

    if topQuarterCount >= 1:
    # if there's at least 1 quarter requested

        if individualQuarters:
        # if the config option is on (counts each quarter of each year as its own entity)
            topQuarterList = StageFourDateHelper(stageFourDateFrame, "QS", sortColumn, topQuarterCount, timeDivisor)
            # gets the list of the highest quarters

            if topQuarterCount > len(topQuarterList):
            # if there's more requested quarters than there are in data
                topQuarterCount = len(topQuarterList)
                # sets to match (visual QoL only)
        else:
        # if the config option isn't on (each quarter is shared (Q3 of 2025 counts toward the same as Q3 of 2026))
            if topQuarterCount > 4:
            # since there's only 4 total quarters
                topQuarterCount = 4
                # caps the quarters at 4, if the number is over it 

            sharedQuarterData: pd.DataFrame = stageFourDateFrame.groupby(stageFourDateFrame["Date"].dt.quarter.rename("Quarter")).agg(**{
                "Total Time": ("Duration", "sum"),
                "Playcount": ("Date", "count"),
                "First": ("Date", "min")
            }).reset_index()
            # aggregates the data by quarters (Q2 of all years -> Q2)
            sharedQuarterData.index.name = "Quarter"
            # renames the index from Date to Quarter (beacuse it's just a quarter number at this point, not a date)

            topQuarters = sharedQuarterData.nlargest(topQuarterCount, sortColumn)
            # grabs the x most listened to months (sortColumn = playtime or count)
            topQuarters["First"] = topQuarters["First"].apply(StageFourStrftimeHelper)
            # calls the datetime formatter on the selected top items

            topQuarterList = []
            # empty list to hold data

            for num, (index, row) in enumerate(topQuarters.iterrows(), start=1):
            # goes through every row
                playcountString = f"Played {(row['Playcount']):,.0f} times"
                # forms a string of how many times the item has been played
                playtimeString = f"Played for {(row['Total Time'] / timeDivisor):,.1f} {topTimeFormat.lower()}"
                # forms a string of how long the item has been played for

                if topSelectionType == "Plays":
                # if the selected ranking type is Play(count)
                    detailString = f"{playcountString}\n{playtimeString}"
                    # string with playcount first
                else:
                # if the selected ranking type is Time
                    detailString = f"{playtimeString}\n{playcountString}"
                    # string with playtime first

                topQuarterList.append(
                    f"Q{row['Quarter']}\n"
                    # eg. Q2 \n Played 6,322 times \n Played for 963,430 minutes
                    f"{detailString}"
                )
                # adds the formed string to the list of strings

    startWin.progressWindow.progressSignal.emit(7, 10)
    # updates the current task progression

### Top Months ###

    if topMonthCount >= 1:
    # if there's at least 1 month requested

        if individualMonths:
        # if the config option is on (counts each month of each year as its own entity)
            topMonthList = StageFourDateHelper(stageFourDateFrame, "MS", sortColumn, topMonthCount, timeDivisor)
            # gets the list of the highest months
            if topMonthCount > len(topMonthList):
            # if there's more requested months than there are in data
                topMonthCount = len(topMonthList)
                # sets to match (visual QoL only)
        else:
        # if the config option isn't on (each month is shared (June of 2025 counts toward the same as June of 2026))
            if topMonthCount > 12:
            # since there's only 12 total months
                topMonthCount = 12
                # caps the months at 12, if the number is over it 

            sharedMonthData: pd.DataFrame = stageFourDateFrame.groupby(stageFourDateFrame["Date"].dt.month.rename("Month")).agg(**{
                "Total Time": ("Duration", "sum"),
                "Playcount": ("Date", "count"),
                "First": ("Date", "min")
            }).reset_index()
            # aggregates the data by months (June of all years -> June)
            sharedMonthData.index.name = "Month"
            # renames the index from Date to Month (beacuse it's just a month number at this point, not a date)

            topMonths = sharedMonthData.nlargest(topMonthCount, sortColumn)
            # grabs the x most listened to months (sortColumn = playtime or count)
            topMonths["First"] = topMonths["First"].apply(StageFourStrftimeHelper)
            # calls the datetime formatter on the selected top items

            topMonthList = []
            # empty list to hold data

            for num, (index, row) in enumerate(topMonths.iterrows(), start=1):
            # goes through every row
                playcountString = f"Played {(row['Playcount']):,.0f} times"
                # forms a string of how many times the item has been played
                playtimeString = f"Played for {(row['Total Time'] / timeDivisor):,.1f} {topTimeFormat.lower()}"
                # forms a string of how long the item has been played for

                if topSelectionType == "Plays":
                # if the selected ranking type is Play(count)
                    detailString = f"{playcountString}\n{playtimeString}"
                    # string with playcount first
                else:
                # if the selected ranking type is Time
                    detailString = f"{playtimeString}\n{playcountString}"
                    # string with playtime first

                monthName = pd.Timestamp(2000, int(row["Month"]), 1).strftime("%B")
                # reformats the month to use actual datetime format (rather than "03" -> March)

                topMonthList.append(
                    f"{monthName}\n"
                    # eg. June \n Played 6,322 times \n Played for 963,430 minutes
                    f"{detailString}"
                )
                # adds the formed string to the list of strings
            
    startWin.progressWindow.progressSignal.emit(8, 10)
    # updates the current task progression

### General Info ###

    startStamp = pd.Timestamp(stageFourDateFrame["Date"].min())
    endStamp = pd.Timestamp(stageFourDateFrame["Date"].max())
    # start and end timestamps 

    maxData = stageFourDateFrame.groupby("Track").agg(**{"Total Time": ("Duration", "sum"),"Playcount": ("Date", "count")}).reset_index()
    # makes a grouped dataframe for track
    maxPCindex = maxData[sortColumn].idxmax()
    # gets the index of the row containing the highest playcount
    maxPlaycount = {"track": str(maxData["Track"].loc[maxPCindex]), "plays": int(maxData[sortColumn].loc[maxPCindex])}
    # gets the most replayed track's name and playcount

    totalPlays = len(stageFourDateFrame)
    # adds up all the playcounts
    totalTimeMs = int(stageFourDateFrame["Duration"].sum())
    # adds up all the total times per track (in milliseconds)
    totalTime = (totalTimeMs / timeDivisor)
    # divides the whole thing by the user-configured time

    timeSpent = (endStamp - startStamp).total_seconds()
    # gets the total number of seconds since the first stream
    totalPlayPercent = (((totalTimeMs / 1000) / timeSpent) * 100)
    # calculates how much of the history has been spent listening to Spotify (in seconds)
    totalPlayPercent = f"{totalPlayPercent:,.2f}%" if totalPlayPercent < 100 else "~100%"
    # if the percentage is <100, uses 2 decimals, if it's 100 (or capped at 100), uses 100%

    averageDurationMin, averageDurationSec = divmod(int((totalTimeMs / totalPlays) / 1000), 60)
    # divides the total milliseconds with the total playcount, then divides with 1000 -> seconds
    avgPlays = float(totalPlays / ((timeSpent * 1000) / timeDivisor))
    # divides the playcount with the time spent (seconds, minutes, hours, days)

    totalPlaysOver10 = int((stageFourDateFrame["Duration"] > 10000).sum())
    # gets the total number of plays that lasted over 10 seconds
    totalPlaysOver60 = int((stageFourDateFrame["Duration"] > 60000).sum())
    # gets the total number of plays that lasted over 60 seconds

    uniqueTracks = len(stageFourDateFrame["Track"].unique())
    uniqueArtists = len(stageFourDateFrame["Artist"].unique())
    uniqueAlbums = len(stageFourDateFrame["Album"].unique())
    # grabs the number of unique items

    newTracks = 0
    newArtists = 0
    newAlbums = 0
    # grabs the number of new items since last (0, there are no "new" items for total data)

    startWin.progressWindow.progressSignal.emit(9, 10)
    # updates the current task progression

    totalData = {
        "Start": startStamp.isoformat(),
        "End": endStamp.isoformat(),
        "Playcount": totalPlays,
        "Max Playcount": maxPlaycount,
        "Playtime": totalTimeMs,
        "Over10": totalPlaysOver10,
        "Over60": totalPlaysOver60,
        "Average": f"{int(averageDurationMin)}:{int(averageDurationSec):02d}",
        "PPX": avgPlays,
        "Percent": totalPlayPercent,
        "Divisor": timeDivisor,
        "Format": topTimeFormat,
        "Sorter": sortColumn,
        "Individual Months": individualMonths,
        "Tracks": uniqueTracks,
        "New Tracks": newTracks,
        "Artists": uniqueArtists,
        "New Artists": newArtists,
        "Albums": uniqueAlbums,
        "New Albums": newAlbums
    }
    # forms a dictionary of generally useful information

    time.sleep(3)
    # waits 3 seconds to allow quick glance at numbers

### Time-Based Data ###

    lastDataDate = pd.Timestamp((stageFourDateFrame["Date"].max()))
    # gets the max (latest) date found in the data (-> turns into a pd.Timestamp object to manipulate)

    latestYear = lastDataDate.to_period("Y")
    # grabs the last year found in the data
    latestYearStart = latestYear.start_time
    # gets the day the year started
    latestYearEnd = latestYear.end_time
    # gets the day the year ended (or ends)

    latestQuarter = lastDataDate.to_period("Q")
    # gets the last quarter found in the data
    latestQuarterStart = latestQuarter.start_time
    # gets the day the quarter started
    latestQuarterEnd = latestQuarter.end_time
    # gets the day the quarter ended (or ends)

    latestMonth = lastDataDate.to_period("M")
    # grabs the last month found in the data
    latestMonthStart = latestMonth.start_time
    # gets the day the month started
    latestMonthEnd = latestMonth.end_time
    # gets the day the month ended (or ends)

    tempYears: list[int] = sorted(stageFourDateFrame["Date"].dt.year.unique().tolist(), reverse=False)
    # gets the years present in the Date column, grabs unique values, turns into a list, sorts
    if len(yearsAvailable) < len(tempYears):
    # if there's fewer years stored than there are in the temp variable
        yearsAvailable = tempYears
        # updates the global var list
        startWin.saveConfigSignal.emit()
        # sends a signal to re-save the config (since the list is updated)
    
    quartersAvailable: list[pd.Period] = stageFourDateFrame["Date"].dt.to_period("Q").unique().tolist()
    # gets the quarters present in the Date column, grabs unique values, turns into a list, sorts
    monthsAvailable: list[pd.Period] = stageFourDateFrame["Date"].dt.to_period("M").unique().tolist()
    # gets the months present in the Date column, grabs unique values, turns into a list, sorts

    if useFullPeriod == "Complete":
    # if the option to use the full date periods only is enabled

        if lastDataDate.date() < latestYearEnd.date():
        # if the data-end-date isn't when the year ends
            currentYear = (latestYear - 1)
            # subtracts one year from the latest (uses last year's data)
        else:
        # if the data-end-date does match the year end
            currentYear = latestYear
            # uses the latest year

        if lastDataDate.date() < latestQuarterEnd.date():
        # if the data-end-date isn't when the quarter ends (not enough data)
            currentQuarter = latestQuarter - 1
            # subtracts one quarter from the latest (uses last quarter's data)
        else:
        # if the data-end-date does match (or surpass) quarter end
            currentQuarter = latestQuarter
            # uses the latest quarter

        if lastDataDate.date() < latestMonthEnd.date():
        # if the data-end-date isn't when the month ends (eg. Sept 29th vs Sept 31st)
            currentMonth = (latestMonth - 1)
            # subtracts one month from the latest (uses last month's data)
        else:
        # if the data-end-date does match (eg. Feb 28th vs Feb 28th)
            currentMonth = latestMonth
            # uses the latest month

    elif useFullPeriod == "Latest":
    # option is set to current period, regardless of progress in the period
        currentYear = latestYear
        # gets the latest year of data
        currentQuarter = latestQuarter
        # gets the latest quarter of data
        currentMonth = latestMonth
        # gets the latest month of data

    else:
    # option is set to "Custom", need to check the percentage + date to get smarter stats
        yearProgress = ((lastDataDate - latestYearStart) / (latestYearEnd - latestYearStart))
        # gets the progress of the year (how far along is the data)
        quarterProgress = ((lastDataDate - latestQuarterStart) / (latestQuarterEnd - latestQuarterStart))
        # gets the progress of the quarter
        monthProgress = ((lastDataDate - latestMonthStart) / (latestMonthEnd - latestMonthStart))
        # gets the progress of the month (how far along is the data)

        try:
        # sticks in a try/except check (converting strings to int is always dangerous)
            threshold = (int(useCustomPeriod.rstrip("%")) / 100)
            # removes the percentage mark, converts to integer -> turns into percentage (/100)
            # options are: 33%, 50%, 66%, 75%, 90%
        except:
        # if the conversion fails (prevents crash)
            threshold = 0.66
            # falls back to default 66%

        if yearProgress >= threshold:
        # if the year has progressed past the threshold
            currentYear = latestYear
            # uses the latest data
        else:
        # if the year isn't past the threshold
            currentYear = (latestYear - 1)
            # uses last year's data

        if quarterProgress >= threshold:
        # if the quarter has progressed past the threshold
            currentQuarter = latestQuarter
            # uses the latest data
        else:
        # if the quarter isn't past the threshold
            currentQuarter = (latestQuarter - 1)
            # uses last quarter's data

        if monthProgress >= threshold:
        # if the month has progressed past the threshold
            currentMonth = latestMonth
            # uses the latest data
        else:
        # if the month isn't past the threshold
            currentMonth = (latestMonth - 1)
            # subtracts one month from the latest (uses last month's data)

    if topYearOR:
    # if the top year override is set and it's not None
        currentYear = pd.Period(topYearOR, freq="Y")
        # turns the year integer (eg. 2026) into a period (Jan 1st 2026 - Dec 31st 2026), sets the current year to that
        startWin.progressWindow.logSignal.emit(f"{timestamper()} | Selected year {currentYear.year} via config\n")
        # user inform on overwritten year

    if not stageFourDateFrame["Date"].dt.to_period("Y").eq(currentYear).any():
    # double-check after selection, checks if the current year has *some* data in the dataFrame
        startWin.progressWindow.logSignal.emit(f"{timestamper()} | No data found for {currentYear.year}, falling back to {latestYear.year}!\n")
        # user inform on error -> change
        currentYear = latestYear
        # uses the latest year instead

    if not stageFourDateFrame["Date"].dt.to_period("Q").eq(currentQuarter).any():
    # double-check after selection, checks if the current quarter has *some* data in the dataFrame
        startWin.progressWindow.logSignal.emit(f"{timestamper()} | No data found for Q{currentQuarter.quarter} of {currentQuarter.year}, falling back to Q{latestQuarter.quarter} of {latestQuarter.year}!\n")
        # user inform on error -> change
        currentQuarter = latestQuarter
        # uses the latest quarter instead

    if not stageFourDateFrame["Date"].dt.to_period("M").eq(currentMonth).any():
    # double-check after selection, checks if the current month has *some* data in the dataFrame
        currentMonthVerbose = currentMonth.strftime("%B")
        # gets the verbose name of the month (10 -> October)
        latestMonthVerbose = latestMonth.strftime("%B")
        # gets the verbose name of the month (6 -> June)
        startWin.progressWindow.logSignal.emit(f"{timestamper()} | No data found for {currentMonthVerbose}, falling back to {latestMonthVerbose}!\n")
        # user inform on error -> change
        currentMonth = latestMonth
        # uses the latest month instead

    startWin.progressWindow.progressSignal.emit(10, 10)
    # updates the current task progression

    compareYear = (currentYear - 1)
    compareQuarter = (currentQuarter - 1)
    compareMonth = (currentMonth - 1)
    # grabs the comparison time periods (shifts each by 1)

    doComparisonYear = True
    doComparisonQuarter = True
    doComparisonMonth = True
    # booleans for each comparison, to prevent accessing data that doesn't exist

    if not stageFourDateFrame["Date"].dt.to_period("Y").eq(compareYear).any():
    # double-check after selection, checks if the comparison year has *some* data in the dataFrame
        if len(yearsAvailable) > 1:
        # if there's more than 1 year with data
            nonSelectedYears = [year for year in yearsAvailable if year != currentYear]
            # forms a list of the years that are available, but aren't the currently selected year
            newCompareYear = random.choice(nonSelectedYears)
            # grabs a random year from the list
            newCompareYear = pd.Period(year=newCompareYear, freq="Y")
            # turns the year into a time period
            startWin.progressWindow.logSignal.emit(f"{timestamper()} | No data found for comparable year: {compareYear.year}, selected random year: {newCompareYear.year}!\n")
            # user inform on error -> change
            compareYear = newCompareYear
            # uses the randomly selected year instead
        else:
        # if there's only one year of data (that should belong to current?)
            startWin.progressWindow.logSignal.emit(f"{timestamper()} | No data found to compare against {currentYear.year}, skipping!\n")
            # user inform on skip
            doComparisonYear = False
            # sets the boolean to False, doesn't allow comparing data that doesn't exist

    if not stageFourDateFrame["Date"].dt.to_period("Q").eq(compareQuarter).any():
    # double-check after selection, checks if the comparison quarter has *some* data in the dataFrame
        if len(quartersAvailable) > 1:
        # if there's more than 1 quarter with data
            nonSelectedQuarters = [quarter for quarter in quartersAvailable if quarter != currentQuarter]
            # forms a list of the quarters that are available, but aren't the currently selected quarter
            newCompareQuarter = random.choice(nonSelectedQuarters)
            # gets a random quarter
            startWin.progressWindow.logSignal.emit(f"{timestamper()} | No data found for comparable quarter: Q{compareQuarter.quarter} of {compareQuarter.year}, selected random quarter: Q{newCompareQuarter.quarter} of {newCompareQuarter.year}!\n")
            # user inform on error -> change
            compareQuarter = newCompareQuarter
            # uses the randomly selected quarter instead
        else:
        # if there's only one quarter of data (that should belong to current?)
            startWin.progressWindow.logSignal.emit(f"{timestamper()} | No data found to compare against Q{currentQuarter.quarter}, skipping!\n")
            # user inform on skip
            doComparisonQuarter = False
            # sets the boolean to False, doesn't allow comparing data that doesn't exist

    if not stageFourDateFrame["Date"].dt.to_period("M").eq(compareMonth).any():
    # double-check after selection, checks if the comparison month has *some* data in the dataFrame
        if len(monthsAvailable) > 1:
        # if there's more than 1 month with data
            nonSelectedMonths = [month for month in monthsAvailable if month != currentMonth]
            # forms a list of the months that are available, but aren't the currently selected month
            newCompareMonth = random.choice(nonSelectedMonths)
            # gets a random month
            startWin.progressWindow.logSignal.emit(f"{timestamper()} | No data found for comparable month: {compareMonth.strftime("%B")} of {compareMonth.year}, selected random month: {newCompareMonth.strftime("%B")} of {newCompareMonth.year}!\n")
            # user inform on error -> change
            compareMonth = newCompareMonth
            # uses the randomly selected month instead
        else:
        # if there's only one month of data (that should belong to current?)
            startWin.progressWindow.logSignal.emit(f"{timestamper()} | No data found to compare against {currentMonthVerbose}, skipping!\n")
            # user inform on skip
            doComparisonMonth = False
            # sets the boolean to False, doesn't allow comparing data that doesn't exist

    yearEnd = currentYear.end_time
    quarterEnd = currentQuarter.end_time
    monthEnd = currentMonth.end_time
    # gets the original end points of the data

    if yearEnd > lastDataDate:
    # if the time period for the year extends past the data
        yearEnd = lastDataDate + pd.Timedelta(days = 1)
        # uses the last data date, adds 1 day (to ensure the data is grabbed correctly, given exclusive end points)
    if quarterEnd > lastDataDate:
    # if the time period for the year extends past the data
        quarterEnd = lastDataDate + pd.Timedelta(days = 1)
        # uses the last data date, adds 1 day (to ensure the data is grabbed correctly, given exclusive end points)
    if monthEnd > lastDataDate:
    # if the time period for the year extends past the data
        monthEnd = lastDataDate + pd.Timedelta(days = 1)
        # uses the last data date, adds 1 day (to ensure the data is grabbed correctly, given exclusive end points) 

    currentYearProgress = (yearEnd - currentYear.start_time)
    currentQuarterProgress = (quarterEnd - currentQuarter.start_time)
    currentMonthProgress = (monthEnd - currentMonth.start_time)
    # calculates how far into the periods the currently selected time periods are

    startWin.progressWindow.progressSignal.emit(11, 10)
    # updates the current task progression

### Yearly Data ###

    yearStart = pd.Timestamp(currentYear.start_time)
    # gets the start and endpoints of the pd timestamp periods (eg. 2025.1.1 - 2026.1.1)

    yearData = stageFourDateFrame[(stageFourDateFrame["Date"] >= yearStart) & (stageFourDateFrame["Date"] < yearEnd)]
    # grabs all the data between the start/end points for the year
    yearPlaycount = int(len(yearData))
    yearPlaytime = int(yearData["Duration"].sum())
    # gets the play count and time for the year

    yearTrackStats = yearData.groupby("Track").agg(**{"Total Time": ("Duration", "sum"), "Playcount": ("Date", "count")})
    # groups by track, calculates total time and playcount
    yearMaxTrack = yearTrackStats[sortColumn].idxmax()
    # gets the row containing the highest playcount
    yearMaxPlaycount = {"track": str(yearMaxTrack), "plays": int(yearTrackStats.loc[yearMaxTrack, sortColumn])}
    # gets the most replayed track's name and playcount

    yearSummary = pd.DataFrame()
    # a new dataframe for the year's data

    if topHistoricalCount >= 1:
    # if the summary top list option is at least 1

        yearTrackData: pd.DataFrame = yearData.groupby("Track").agg(**{
                "Total Time": ("Duration", "sum"),
                "Playcount": ("Date", "count"),
                "First": ("Date", "min"),
                "Artist": ("Artist", lambda x: ", ".join(x.unique()))
        }).reset_index()
        # gets the track data for the year

        topYearTracks = yearTrackData.nlargest(topHistoricalCount, sortColumn)
        # gets the x highest tracks of the year
        topYearTracks["First"] = topYearTracks["First"].apply(StageFourStrftimeHelper)
        # calls the datetime formatter on the selected top items
        topYearTrackList = StageFourListHelper(topYearTracks, "Track", timeDivisor)
        # calls the helper to get the list of tracks + details

        yearArtistData: pd.DataFrame = yearData.groupby("Artist").agg(**{
                "Total Time": ("Duration", "sum"),
                "Playcount": ("Date", "count"),
                "First": ("Date", "min")
        }).reset_index()
        # gets the artist data for the month

        topYearArtists = yearArtistData.nlargest(topHistoricalCount, sortColumn)
        # gets the x highest artists of the year
        topYearArtists["First"] = topYearArtists["First"].apply(StageFourStrftimeHelper)
        # calls the datetime formatter on the selected top items
        topYearArtistList = StageFourListHelper(topYearArtists, "Artist", timeDivisor)
        # calls the helper to get the list of artists + details

        yearAlbumData: pd.DataFrame = yearData.groupby("Album").agg(**{
                "Total Time": ("Duration", "sum"),
                "Playcount": ("Date", "count"),
                "First": ("Date", "min"),
                "Artist": ("Artist", lambda x: ", ".join(x.unique()))
        }).reset_index()
        # gets the album data for the year

        topYearAlbums = yearAlbumData.nlargest(topHistoricalCount, sortColumn)
        # gets the x highest albums of the year
        topYearAlbums["First"] = topYearAlbums["First"].apply(StageFourStrftimeHelper)
        # calls the datetime formatter on the selected top items
        topYearAlbumList = StageFourListHelper(topYearAlbums, "Album", timeDivisor)
        # calls the helper to get the list of albums + details

        yearLists = {
            "Track": topYearTrackList,
            "Artist": topYearArtistList,
            "Album": topYearAlbumList
        }
        # a dictionary with references between column names and lists

        highestMonthRank = max((len(topList) for topList in yearLists.values()), default=0)
        # goes through all the lists of top x, gets the longest length
        yearSummary["Rank"] = range(1, (highestMonthRank + 1))
        # makes a Rank column that ranges from 1 to X+1 (since len(list) is one-off)

        for x in yearLists.keys():
        # goes through the dictionary's keys (item names/strings)
            if len(yearLists[x]) > 0:
            # if the value of the matching list has at least 1 item (len > 0)
                yearSummary[x] = pd.Series(yearLists[x])
                # adds a column of x (track, album, artist, year, month...) and enters the values of that matching list (wraps in a Series to allow empty values to be added)
                # this is because you can have up to however many of eg. tracks (let's just say 100), but not necessarily as many artists (maybe 15)
                # without the pd.Series, the dataframe expects 100 values per column, since that's how big Rank is, but artists now only has 15 -> valueError, the pd.Series just fills with NaN

    yearSpent = (yearEnd - yearStart).total_seconds()
    # calculates how many seconds the year has already burned through
    yearPlayPercent = (((yearPlaytime / 1000) / yearSpent) * 100)
    # calculates how much of the selected year has been spent listening to Spotify (in seconds)
    yearPlayPercent = f"{yearPlayPercent:,.2f}%" if yearPlayPercent < 100 else "~100%"
    # if the percentage is <100, uses 2 decimals, if it's 100 (or capped at 100), uses 100%

    yearAvgDurMin, yearAvgDurSec = divmod(int((yearPlaytime / yearPlaycount) / 1000), 60)
    # divides the milliseconds with the playcount, then divides with 1000 -> seconds
    yearAvgPlays = float(yearPlaycount / ((yearSpent * 1000) / timeDivisor))
    # divides the playcount with the time spent (seconds, minutes, hours, days)

    yearPlaysOver10 = int((yearData["Duration"] > 10000).sum())
    # gets the total number of plays that lasted over 10 seconds
    yearPlaysOver60 = int((yearData["Duration"] > 60000).sum())
    # gets the total number of plays that lasted over 60 seconds

    yearUniqueTracks = len(yearData["Track"].unique())
    yearUniqueArtists = len(yearData["Artist"].unique())
    yearUniqueAlbums = len(yearData["Album"].unique())
    # grabs the number of unique items

    yearNewTracks = len(set(yearData["Track"].unique()) - set(stageFourDateFrame.loc[stageFourDateFrame["Date"] < yearStart, "Track"].unique()))
    yearNewArtists = len(set(yearData["Artist"].unique()) - set(stageFourDateFrame.loc[stageFourDateFrame["Date"] < yearStart, "Artist"].unique()))
    yearNewAlbums = len(set(yearData["Album"].unique()) - set(stageFourDateFrame.loc[stageFourDateFrame["Date"] < yearStart, "Album"].unique()))
    # grabs the number of new items since last data    

    yearlyData = {
        "Year Start": yearStart.isoformat(),
        "Year End": pd.Timestamp(yearData["Date"].max()).isoformat(),
        "Playcount": yearPlaycount,
        "Max Playcount": yearMaxPlaycount,
        "Playtime": int(yearPlaytime),
        "Over10": yearPlaysOver10,
        "Over60": yearPlaysOver60,
        "Average": f"{int(yearAvgDurMin)}:{int(yearAvgDurSec):02d}",
        "PPX": yearAvgPlays,
        "Percent": yearPlayPercent,
        "Tracks": yearUniqueTracks,
        "New Tracks": yearNewTracks,
        "Artists": yearUniqueArtists,
        "New Artists": yearNewArtists,
        "Albums": yearUniqueAlbums,
        "New Albums": yearNewAlbums
    }
    # forms a dictionary of some yearly stats

    startWin.progressWindow.progressSignal.emit(12, 10)
    # updates the current task progression

### Compare Year ###

    if doComparisonYear:
    # if the boolean is still True, and there's valid comparison data
        compareYearStart = pd.Timestamp(compareYear.start_time)
        compareYearEnd = (compareYearStart + currentYearProgress)
        # gets the start and endpoints of the pd timestamp periods (eg. 2025.1.1 - 2026.1.1)

        compareYearData = stageFourDateFrame[(stageFourDateFrame["Date"] >= compareYearStart) & (stageFourDateFrame["Date"] < compareYearEnd)]
        # grabs all the data between the start/end points for the year
        compareYearPlaycount = int(len(compareYearData))
        compareYearPlaytime = int(compareYearData["Duration"].sum())
        # gets the play count and time for the year

        compareYearSpent = (compareYearEnd - compareYearStart).total_seconds()
        # calculates how many seconds the year has already burned through
        compareYearPlayPercent = (((compareYearPlaytime / 1000) / compareYearSpent) * 100)
        # calculates how much of the selected year has been spent listening to Spotify (in seconds)
        compareYearPlayPercent = f"{compareYearPlayPercent:,.2f}%" if compareYearPlayPercent < 100 else "~100%"
        # if the percentage is <100, uses 2 decimals, if it's 100 (or capped at 100), uses 100%

        compareYearAvgDurMin, compareYearAvgDurSec = divmod(int((compareYearPlaytime / compareYearPlaycount) / 1000), 60)
        # divides the milliseconds with the playcount, then divides with 1000 -> seconds
        compareYearAvgPlays = float(compareYearPlaycount / ((compareYearSpent * 1000) / timeDivisor))
        # divides the playcount with the time spent (seconds, minutes, hours, days)

        compareYearPlaysOver10 = int((compareYearData["Duration"] > 10000).sum())
        # gets the total number of plays that lasted over 10 seconds
        compareYearPlaysOver60 = int((compareYearData["Duration"] > 60000).sum())
        #gets the total number of plays that lasted over 60 seconds

        compareYearUniqueTracks = len(compareYearData["Track"].unique())
        # grabs the number of unique tracks
        compareYearUniqueArtists = len(compareYearData["Artist"].unique())
        # grabs the number of unique artists
        compareYearUniqueAlbums = len(compareYearData["Album"].unique())
        # grabs the number of unique albums

        compareYearlyData = {
            "Allow Comparison": True,
            "Year Start": compareYearStart.isoformat(),
            "Year End": pd.Timestamp(compareYearData["Date"].max()).isoformat(),
            "Playcount": compareYearPlaycount,
            "Max Playcount": {"track": "N/A", "plays": 0},
            "Playtime": int(compareYearPlaytime),
            "Over10": compareYearPlaysOver10,
            "Over60": compareYearPlaysOver60,
            "Average": f"{int(compareYearAvgDurMin)}:{int(compareYearAvgDurSec):02d}",
            "PPX": compareYearAvgPlays,
            "Percent": compareYearPlayPercent,
            "Tracks": compareYearUniqueTracks,
            "New Tracks": 0,
            "Artists": compareYearUniqueArtists,
            "New Artists": 0,
            "Albums": compareYearUniqueAlbums,
            "New Albums": 0
        }
        # forms a dictionary of some yearly stats

    else:
    # no data
        compareYearlyData = {
            "Allow Comparison": False
        }
        # forms a dictionary with False boolean

    startWin.progressWindow.progressSignal.emit(13, 10)
    # updates the current task progression

### Quarterly Data ###

    quarterStart = pd.Timestamp(currentQuarter.start_time)
    # gets the start and endpoints of the pd timestamp periods (eg. 2025.1.1 - 2025.4.1)

    quarterData = stageFourDateFrame[(stageFourDateFrame["Date"] >= quarterStart) & (stageFourDateFrame["Date"] < quarterEnd)]
    # grabs all the data between the start/end points for the quarter
    quarterPlaycount = int(len(quarterData))
    quarterPlaytime = int(quarterData["Duration"].sum())
    # gets the play count and time for the quarter

    quarterTrackStats = quarterData.groupby("Track").agg(**{"Total Time": ("Duration", "sum"), "Playcount": ("Date", "count")})
    # groups by track, calculates total time and playcount
    quarterMaxTrack = quarterTrackStats[sortColumn].idxmax()
    # gets the row containing the highest playcount
    quarterMaxPlaycount = {"track": str(quarterMaxTrack), "plays": int(quarterTrackStats.loc[quarterMaxTrack, sortColumn])}
    # gets the most replayed track's name and playcount

    quarterlySummary = pd.DataFrame()
    # a new dataframe for the quarter's data

    if topHistoricalCount >= 1:
    # if the summary top list option is at least 1

        quarterlyTrackData: pd.DataFrame = quarterData.groupby("Track").agg(**{
                "Total Time": ("Duration", "sum"),
                "Playcount": ("Date", "count"),
                "First": ("Date", "min"),
                "Artist": ("Artist", lambda x: ", ".join(x.unique()))
        }).reset_index()
        # gets the track data for the quarter

        topQuarterTracks = quarterlyTrackData.nlargest(topHistoricalCount, sortColumn)
        # gets the x highest tracks of the quarter
        topQuarterTracks["First"] = topQuarterTracks["First"].apply(StageFourStrftimeHelper)
        # calls the datetime formatter on the selected top items
        topQuarterTrackList = StageFourListHelper(topQuarterTracks, "Track", timeDivisor)
        # calls the helper to get the list of tracks + details

        quarterlyArtistData: pd.DataFrame = quarterData.groupby("Artist").agg(**{
                "Total Time": ("Duration", "sum"),
                "Playcount": ("Date", "count"),
                "First": ("Date", "min")
        }).reset_index()
        # gets the artist data for the quarter

        topQuarterArtists = quarterlyArtistData.nlargest(topHistoricalCount, sortColumn)
        # gets the x highest artists of the quarter
        topQuarterArtists["First"] = topQuarterArtists["First"].apply(StageFourStrftimeHelper)
        # calls the datetime formatter on the selected top items
        topQuarterArtistList = StageFourListHelper(topQuarterArtists, "Artist", timeDivisor)
        # calls the helper to get the list of artists + details

        quarterlyAlbumData: pd.DataFrame = quarterData.groupby("Album").agg(**{
                "Total Time": ("Duration", "sum"),
                "Playcount": ("Date", "count"),
                "First": ("Date", "min"),
                "Artist": ("Artist", lambda x: ", ".join(x.unique()))
        }).reset_index()
        # gets the album data for the quarter

        topQuarterAlbums = quarterlyAlbumData.nlargest(topHistoricalCount, sortColumn)
        # gets the x highest albums of the quarter
        topQuarterAlbums["First"] = topQuarterAlbums["First"].apply(StageFourStrftimeHelper)
        # calls the datetime formatter on the selected top items
        topQuarterAlbumList = StageFourListHelper(topQuarterAlbums, "Album", timeDivisor)
        # calls the helper to get the list of albums + details

        quarterlyLists = {
            "Track": topQuarterTrackList,
            "Artist": topQuarterArtistList,
            "Album": topQuarterAlbumList
        }
        # a dictionary with references between column names and lists

        highestQuarterlyRank = max((len(topList) for topList in quarterlyLists.values()), default=0)
        # goes through all the lists of top x, gets the longest length
        quarterlySummary["Rank"] = range(1, (highestQuarterlyRank + 1))
        # makes a Rank column that ranges from 1 to X+1 (since len(list) is one-off)

        for x in quarterlyLists.keys():
        # goes through the dictionary's keys (item names/strings)
            if len(quarterlyLists[x]) > 0:
            # if the value of the matching list has at least 1 item (len > 0)
                quarterlySummary[x] = pd.Series(quarterlyLists[x])
                # adds a column of x (track, album, artist, quarter...) and enters the values of that matching list (wraps in a Series to allow empty values to be added)
                # this is because you can have up to however many of eg. tracks (let's just say 100), but not necessarily as many artists (maybe 15)
                # without the pd.Series, the dataframe expects 100 values per column, since that's how big Rank is, but artists now only has 15 -> valueError, the pd.Series just fills with NaN

    quarterSpent = (quarterEnd - quarterStart).total_seconds()
    # calculates how many seconds the quarter has already burned through
    quarterPlayPercent = (((quarterPlaytime / 1000) / quarterSpent) * 100)
    # calculates how much of the selected quarter has been spent listening to Spotify (in seconds)
    quarterPlayPercent = f"{quarterPlayPercent:,.2f}%" if quarterPlayPercent < 100 else "~100%"
    # if the percentage is <100, uses 2 decimals, if it's 100 (or capped at 100), uses 100%

    quarterAvgDurMin, quarterAvgDurSec = divmod(int((quarterPlaytime / quarterPlaycount) / 1000), 60)
    # divides the milliseconds with the playcount, then divides with 1000 -> seconds
    quarterAvgPlays = float(quarterPlaycount / ((quarterSpent * 1000) / timeDivisor))
    # divides the playcount with the time spent (seconds, minutes, hours, days)

    quarterPlaysOver10 = int((quarterData["Duration"] > 10000).sum())
    # gets the total number of plays that lasted over 10 seconds
    quarterPlaysOver60 = int((quarterData["Duration"] > 60000).sum())
    # gets the total number of plays that lasted over 60 seconds

    quarterUniqueTracks = len(quarterData["Track"].unique())
    quarterUniqueArtists = len(quarterData["Artist"].unique())
    quarterUniqueAlbums = len(quarterData["Album"].unique())
    # grabs the number of unique items

    quarterNewTracks = len(set(quarterData["Track"].unique()) - set(stageFourDateFrame.loc[stageFourDateFrame["Date"] < quarterStart, "Track"].unique()))
    quarterNewArtists = len(set(quarterData["Artist"].unique()) - set(stageFourDateFrame.loc[stageFourDateFrame["Date"] < quarterStart, "Artist"].unique()))
    quarterNewAlbums = len(set(quarterData["Album"].unique()) - set(stageFourDateFrame.loc[stageFourDateFrame["Date"] < quarterStart, "Album"].unique()))
    # grabs the number of new items since last data    

    quarterlyData = {
        "Quarter Start": quarterStart.isoformat(),
        "Quarter End": pd.Timestamp(quarterData["Date"].max()).isoformat(),
        "Playcount": quarterPlaycount,
        "Max Playcount": quarterMaxPlaycount,
        "Playtime": int(quarterPlaytime),
        "Over10": quarterPlaysOver10,
        "Over60": quarterPlaysOver60,
        "Average": f"{int(quarterAvgDurMin)}:{int(quarterAvgDurSec):02d}",
        "PPX": quarterAvgPlays,
        "Percent": quarterPlayPercent,
        "Tracks": quarterUniqueTracks,
        "New Tracks": quarterNewTracks,
        "Artists": quarterUniqueArtists,
        "New Artists": quarterNewArtists,
        "Albums": quarterUniqueAlbums,
        "New Albums": quarterNewAlbums
    }
    # forms a dictionary of some quarterly stats

    startWin.progressWindow.progressSignal.emit(14, 10)
    # updates the current task progression

### Compare Quarter ###

    if doComparisonQuarter:
    # if the boolean is still True, and there's valid comparison data
        compareQuarterStart = pd.Timestamp(compareQuarter.start_time)
        compareQuarterEnd = (compareQuarterStart + currentQuarterProgress)
        # gets the start and endpoints of the pd timestamp periods (eg. 2025.1.1 - 2025.4.1)

        compareQuarterData = stageFourDateFrame[(stageFourDateFrame["Date"] >= compareQuarterStart) & (stageFourDateFrame["Date"] < compareQuarterEnd)]
        # grabs all the data between the start/end points for the quarter
        compareQuarterPlaycount = int(len(compareQuarterData))
        compareQuarterPlaytime = int(compareQuarterData["Duration"].sum())
        # gets the play count and time for the quarter

        compareQuarterSpent = (compareQuarterEnd - compareQuarterStart).total_seconds()
        # calculates how many seconds the quarter has already burned through
        compareQuarterPlayPercent = (((compareQuarterPlaytime / 1000) / compareQuarterSpent) * 100)
        # calculates how much of the selected quarter has been spent listening to Spotify (in seconds)
        compareQuarterPlayPercent = f"{compareQuarterPlayPercent:,.2f}%" if compareQuarterPlayPercent < 100 else "~100%"
        # if the percentage is <100, uses 2 decimals, if it's 100 (or capped at 100), uses 100%

        compareQuarterAvgDurMin, compareQuarterAvgDurSec = divmod(int((compareQuarterPlaytime / compareQuarterPlaycount) / 1000), 60)
        # divides the milliseconds with the playcount, then divides with 1000 -> seconds
        compareQuarterAvgPlays = float(compareQuarterPlaycount / ((compareQuarterSpent * 1000) / timeDivisor))
        # divides the playcount with the time spent (seconds, minutes, hours, days)

        compareQuarterPlaysOver10 = int((compareQuarterData["Duration"] > 10000).sum())
        # gets the total number of plays that lasted over 10 seconds
        compareQuarterPlaysOver60 = int((compareQuarterData["Duration"] > 60000).sum())
        # gets the total number of plays that lasted over 60 seconds

        compareQuarterUniqueTracks = len(compareQuarterData["Track"].unique())
        # grabs the number of unique tracks
        compareQuarterUniqueArtists = len(compareQuarterData["Artist"].unique())
        # grabs the number of unique artists
        compareQuarterUniqueAlbums = len(compareQuarterData["Album"].unique())
        # grabs the number of unique albums

        compareQuarterlyData = {
            "Allow Comparison": True,
            "Quarter Start": compareQuarterStart.isoformat(),
            "Quarter End": pd.Timestamp(compareQuarterData["Date"].max()).isoformat(),
            "Playcount": compareQuarterPlaycount,
            "Max Playcount": {"track": "N/A", "plays": 0},
            "Playtime": int(compareQuarterPlaytime),
            "Over10": compareQuarterPlaysOver10,
            "Over60": compareQuarterPlaysOver60,
            "Average": f"{int(compareQuarterAvgDurMin)}:{int(compareQuarterAvgDurSec):02d}",
            "PPX": compareQuarterAvgPlays,
            "Percent": compareQuarterPlayPercent,
            "Tracks": compareQuarterUniqueTracks,
            "New Tracks": 0,
            "Artists": compareQuarterUniqueArtists,
            "New Artists": 0,
            "Albums": compareQuarterUniqueAlbums,
            "New Albums": 0
        }
        # forms a dictionary of some quarterly stats

    else:
    # no data
        compareQuarterlyData = {
            "Allow Comparison": False
        }
        # forms a dictionary with False boolean

    startWin.progressWindow.progressSignal.emit(15, 10)
    # updates the current task progression

### Monthly Data ###

    monthStart = (currentMonth.start_time)
    # gets the start and endpoints of the pd timestamp periods (eg. Aug 1st - Aug 19th (or the full month, if not at the halfway of the month yet))

    monthData = stageFourDateFrame[(stageFourDateFrame["Date"] >= monthStart) & (stageFourDateFrame["Date"] < monthEnd)]
    # grabs all the data between the start/end points for the month
    monthPlaycount = len(monthData)
    monthPlaytime = int(monthData["Duration"].sum())
    # gets the play count and time for the month

    monthTrackStats = monthData.groupby("Track").agg(**{"Total Time": ("Duration", "sum"), "Playcount": ("Date", "count")})
    # groups by track, calculates total time and playcount
    monthMaxTrack = monthTrackStats[sortColumn].idxmax()
    # gets the row containing the highest playcount
    monthMaxPlaycount = {"track": str(monthMaxTrack), "plays": int(monthTrackStats.loc[monthMaxTrack, sortColumn])}
    # gets the most replayed track's name and playcount

    monthSummary = pd.DataFrame()
    # a dataframe for the month's formatted data

    if topHistoricalCount >= 1:
    # if the summary top list option is at least 1

        monthTrackData: pd.DataFrame = monthData.groupby("Track").agg(**{
                "Total Time": ("Duration", "sum"),
                "Playcount": ("Date", "count"),
                "First": ("Date", "min"),
                "Artist": ("Artist", lambda x: ", ".join(x.unique()))
        }).reset_index()
        # gets the track data for the month

        topMonthTracks = monthTrackData.nlargest(topHistoricalCount, sortColumn)
        # gets the x highest tracks of the month
        topMonthTracks["First"] = topMonthTracks["First"].apply(StageFourStrftimeHelper)
        # calls the datetime formatter on the selected top items
        topMonthTrackList = StageFourListHelper(topMonthTracks, "Track", timeDivisor)
        # calls the helper to get the list of tracks + details

        monthArtistData: pd.DataFrame = monthData.groupby("Artist").agg(**{
                "Total Time": ("Duration", "sum"),
                "Playcount": ("Date", "count"),
                "First": ("Date", "min")
        }).reset_index()
        # gets the artist data for the month

        topMonthArtists = monthArtistData.nlargest(topHistoricalCount, sortColumn)
        # gets the x highest artists of the month
        topMonthArtists["First"] = topMonthArtists["First"].apply(StageFourStrftimeHelper)
        # calls the datetime formatter on the selected top items
        topMonthArtistList = StageFourListHelper(topMonthArtists, "Artist", timeDivisor)
        # calls the helper to get the list of artists + details

        monthAlbumData: pd.DataFrame = monthData.groupby("Album").agg(**{
                "Total Time": ("Duration", "sum"),
                "Playcount": ("Date", "count"),
                "First": ("Date", "min"),
                "Artist": ("Artist", lambda x: ", ".join(x.unique()))
        }).reset_index()
        # gets the album data for the month

        topMonthAlbums = monthAlbumData.nlargest(topHistoricalCount, sortColumn)
        # gets the x highest albums of the month
        topMonthAlbums["First"] = topMonthAlbums["First"].apply(StageFourStrftimeHelper)
        # calls the datetime formatter on the selected top items
        topMonthAlbumList = StageFourListHelper(topMonthAlbums, "Album", timeDivisor)
        # calls the helper to get the list of albums + details

        monthLists = {
            "Track": topMonthTrackList,
            "Artist": topMonthArtistList,
            "Album": topMonthAlbumList
        }
        # a dictionary with references between column names and lists

        highestMonthRank = max((len(topList) for topList in monthLists.values()), default=0)
        # goes through all the lists of top x, gets the longest length
        monthSummary["Rank"] = range(1, (highestMonthRank + 1))
        # makes a Rank column that ranges from 1 to X+1 (since len(list) is one-off)

        for x in monthLists.keys():
        # goes through the dictionary's keys (item names/strings)
            if len(monthLists[x]) > 0:
            # if the value of the matching list has at least 1 item (len > 0)
                monthSummary[x] = pd.Series(monthLists[x])
                # adds a column of x (track, album, artist, year, month...) and enters the values of that matching list (wraps in a Series to allow empty values to be added)
                # this is because you can have up to however many of eg. tracks (let's just say 100), but not necessarily as many artists (maybe 15)
                # without the pd.Series, the dataframe expects 100 values per column, since that's how big Rank is, but artists now only has 15 -> valueError, the pd.Series just fills with NaN
    
    monthSpent = (monthEnd - monthStart).total_seconds()
    # calculates how many seconds the month has already burned through
    monthPlayPercent = (((monthPlaytime / 1000) / monthSpent) * 100)
    # calculates how much of the selected month has been spent listening to Spotify (in seconds)
    monthPlayPercent = f"{monthPlayPercent:,.2f}%" if monthPlayPercent < 100 else "~100%"
    # if the percentage is <100, uses 2 decimals, if it's 100 (or capped at 100), uses 100%

    monthAvgDurMin, monthAvgDurSec = divmod(int((monthPlaytime / monthPlaycount) / 1000), 60)
    # divides the milliseconds with the playcount, then divides with 1000 -> seconds
    monthAvgPlays = float(monthPlaycount / ((monthSpent * 1000) / timeDivisor))
    # divides the playcount with the time spent (seconds, minutes, hours, days)

    monthPlaysOver10 = int((monthData["Duration"] > 10000).sum())
    # gets the total number of plays that lasted over 10 seconds
    monthPlaysOver60 = int((monthData["Duration"] > 60000).sum())
    # gets the total number of plays that lasted over 60 seconds

    monthUniqueTracks = len(monthData["Track"].unique())
    monthUniqueArtists = len(monthData["Artist"].unique())
    monthUniqueAlbums = len(monthData["Album"].unique())
    # grabs the number of unique items

    monthNewTracks = len(set(monthData["Track"].unique()) - set(stageFourDateFrame.loc[stageFourDateFrame["Date"] < monthStart, "Track"].unique()))
    monthNewArtists = len(set(monthData["Artist"].unique()) - set(stageFourDateFrame.loc[stageFourDateFrame["Date"] < monthStart, "Artist"].unique()))
    monthNewAlbums = len(set(monthData["Album"].unique()) - set(stageFourDateFrame.loc[stageFourDateFrame["Date"] < monthStart, "Album"].unique()))
    # grabs the number of new items since last data

    monthlyData = {
        "Month Start": monthStart.isoformat(),
        "Month End": pd.Timestamp(monthData["Date"].max()).isoformat(),
        "Playcount": monthPlaycount,
        "Max Playcount": monthMaxPlaycount,
        "Playtime": int(monthPlaytime),
        "Over10": monthPlaysOver10,
        "Over60": monthPlaysOver60,
        "Average": f"{int(monthAvgDurMin)}:{int(monthAvgDurSec):02d}",
        "PPX": monthAvgPlays,
        "Percent": monthPlayPercent,
        "Tracks": monthUniqueTracks,
        "New Tracks": monthNewTracks,
        "Artists": monthUniqueArtists,
        "New Artists": monthNewArtists,
        "Albums": monthUniqueAlbums,
        "New Albums": monthNewAlbums,
    }
    # forms a dictionary of some monthly stats

    currentMonthVerbose = currentMonth.strftime("%B")
    # gets the verbose name of the month (10 -> October)

    startWin.progressWindow.progressSignal.emit(16, 10)
    # updates the current task progression

### Compare Month ###

    if doComparisonMonth:
    # if the boolean is still True, and there's valid comparison data
        compareMonthStart = (compareMonth.start_time)
        compareMonthEnd = (compareMonthStart + currentMonthProgress)
        # gets the start and endpoints of the pd timestamp periods (eg. Aug 1st - Aug 19th (or the full month, if not at the halfway of the month yet))

        compareMonthData = stageFourDateFrame[(stageFourDateFrame["Date"] >= compareMonthStart) & (stageFourDateFrame["Date"] < compareMonthEnd)]
        # grabs all the data between the start/end points for the month
        compareMonthPlaycount = len(compareMonthData)
        compareMonthPlaytime = int(compareMonthData["Duration"].sum())
        # gets the play count and time for the month

        compareMonthSpent = (compareMonthEnd - compareMonthStart).total_seconds()
        # calculates how many seconds the month has already burned through
        compareMonthPlayPercent = (((compareMonthPlaytime / 1000) / compareMonthSpent) * 100)
        # calculates how much of the selected month has been spent listening to Spotify (in seconds)
        compareMonthPlayPercent = f"{compareMonthPlayPercent:,.2f}%" if compareMonthPlayPercent < 100 else "~100%"
        # if the percentage is <100, uses 2 decimals, if it's 100 (or capped at 100), uses 100%

        compareMonthAvgDurMin, compareMonthAvgDurSec = divmod(int((compareMonthPlaytime / compareMonthPlaycount) / 1000), 60)
        # divides the milliseconds with the playcount, then divides with 1000 -> seconds
        compareMonthAvgPlays = float(compareMonthPlaycount / ((compareMonthSpent * 1000) / timeDivisor))
        # divides the playcount with the time spent (seconds, minutes, hours, days)

        compareMonthPlaysOver10 = int((compareMonthData["Duration"] > 10000).sum())
        # gets the total number of plays that lasted over 10 seconds
        compareMonthPlaysOver60 = int((compareMonthData["Duration"] > 60000).sum())
        # gets the total number of plays that lasted over 60 seconds

        compareMonthUniqueTracks = len(compareMonthData["Track"].unique())
        compareMonthUniqueArtists = len(compareMonthData["Artist"].unique())
        compareMonthUniqueAlbums = len(compareMonthData["Album"].unique())
        # grabs the number of unique items

        compareMonthVerbose = compareMonthEnd.month_name()
        # gets the verbose name of the month

        compareMonthlyData = {
            "Allow Comparison": True,
            "Month Start": compareMonthStart.isoformat(),
            "Month End": pd.Timestamp(compareMonthData["Date"].max()).isoformat(),
            "Playcount": compareMonthPlaycount,
            "Max Playcount": {"track": "N/A", "plays": 0},
            "Playtime": int(compareMonthPlaytime),
            "Over10": compareMonthPlaysOver10,
            "Over60": compareMonthPlaysOver60,
            "Average": f"{int(compareMonthAvgDurMin)}:{int(compareMonthAvgDurSec):02d}",
            "PPX": compareMonthAvgPlays,
            "Percent": compareMonthPlayPercent,
            "Tracks": compareMonthUniqueTracks,
            "New Tracks": 0,
            "Artists": compareMonthUniqueArtists,
            "New Artists": 0,
            "Albums": compareMonthUniqueAlbums,
            "New Albums": 0
        }
        # forms a dictionary of some monthly stats
    else:
    # no data
        compareMonthlyData = {
            "Allow Comparison": False
        }
        # forms a dictionary with False boolean

    startWin.progressWindow.progressSignal.emit(17, 10)
    # updates the current task progression

### Month/Year/Quarter/Hour Ranks ###

    periodRankDF = stageFourDateFrame.copy()
    # copies the date dataframe
    periodRankDF["Year"] = periodRankDF["Date"].dt.year
    # adds a year column
    periodRankDF["Quarter"] = ("Q" + periodRankDF["Date"].dt.quarter.astype(str))
    # adds a quarter column, which is just Q + the quarter number
    periodRankDF["Month"] = periodRankDF["Date"].dt.month_name()
    # adds a month column (uses the name of the month)
    periodRankDF["MonthNum"] = periodRankDF["Date"].dt.month
    # adds a month column (uses the number of the month)
    periodRankDF["Period"] = (periodRankDF["Date"].dt.month_name() + " " + periodRankDF["Date"].dt.year.astype(str))
    # adds a period column, which is just the month + year (eg. January 2024), used by individual months
    periodRankDF["QPeriod"] = ("Q" + periodRankDF["Date"].dt.quarter.astype(str) + " " + periodRankDF["Date"].dt.year.astype(str))
    # adds a qperiod column, which is just Q + the quarter number + year (eg. Q3 2025), used by individual quarters
    periodRankDF["HourNum"] = periodRankDF["Time"].str[:2].astype(int)
    # adds an hour number column, which is just the hour number (zero-padded -> int, 0-23) 
    periodRankDF["Hour"] = (periodRankDF["HourNum"].astype(str) + " (" + ((periodRankDF["HourNum"] - 1) % 12 + 1).astype(str) + " " + periodRankDF["HourNum"].map(lambda h: "AM)" if h < 12 else "PM)"))
    # adds an hour column, which has the hour number + 12-hour time as string (0-23 -> '22 (10 PM)')

    yearRanks = periodRankDF.groupby("Year").agg(**{"Total Time": ("Duration", "sum"), "Playcount": ("Date", "count")}).reset_index()
    # groups by the year, adds up the durations (renames to Total Time), counts the plays (renames to Playcount)

    if len(yearRanks) > topYearCount:
    # if the length of the dataframe exceeds the requested amount
        yearRanks = yearRanks.nlargest(topYearCount, sortColumn)
        # gets the requested number of top years by the sortColumn (Playcount or Total Time)

    yearRanks = yearRanks.sort_values(by="Year", ascending=False)
    # sorts the values by the year column

    startWin.progressWindow.progressSignal.emit(18, 10)
    # updates the current task progression

    if individualQuarters:
    # if the quarters should be treated as separate per year
        quarterRanks = periodRankDF.groupby(["QPeriod"]).agg(**{"Total Time": ("Duration", "sum"), "Playcount": ("Date", "count")}).reset_index()
        # groups by the quarter period, adds up the durations (renames to Total Time), counts the plays (renames to Playcount)

        if len(quarterRanks) > topQuarterCount:
        # if the length of the dataframe exceeds the requested amount
            quarterRanks = quarterRanks.nlargest(topQuarterCount, sortColumn)
            # gets the requested number of top quarters by the sortColumn (Playcount or Total Time)

        quarterRanks = quarterRanks.sort_values(by=sortColumn, ascending=False)[["QPeriod", "Total Time", "Playcount"]]
        # sorts the dataframe by the values (Playcount or Total Time), only stores QPeriod | Total Time | Playcount columns (in that order)
    else:
    # each quarter is shared across years
        quarterRanks = periodRankDF.groupby("Quarter").agg(**{"Total Time": ("Duration", "sum"), "Playcount": ("Date", "count")}).reset_index()
        # groups by the quarter, adds up the durations (renames to Total Time), counts the plays (renames to Playcount), grabs the quarter numbers

        if len(quarterRanks) > topQuarterCount:
        # if the length of the dataframe exceeds the rqeuested amount
            quarterRanks = quarterRanks.nlargest(topQuarterCount, sortColumn)
            # gets the requested number of top quarters by the sortColumn (Playcount or Total Time)

        quarterRanks = quarterRanks.sort_values(by="Quarter", ascending=True)[["Quarter", "Total Time", "Playcount"]]
        # sorts the dataframe by the period (eg. 1, 3, 4...), only stores Quarter | Total Time | Playcount columns (in that order)

    startWin.progressWindow.progressSignal.emit(19, 10)
    # updates the current task progression

    if individualMonths:
    # if the months should be treated as separate per year
        monthRanks = periodRankDF.groupby(["Period"]).agg(**{"Total Time": ("Duration", "sum"), "Playcount": ("Date", "count")}).reset_index()
        # groups by the month period, adds up the durations (renames to Total Time), counts the plays (renames to Playcount)

        if len(monthRanks) > topMonthCount:
        # if the length of the dataframe exceeds the requested amount
            monthRanks = monthRanks.nlargest(topMonthCount, sortColumn)
            # gets the requested number of top months by the sortColumn (Playcount or Total Time)

        monthRanks = monthRanks.sort_values(by=sortColumn, ascending=False)[["Period", "Total Time", "Playcount"]]
        # sorts the dataframe by the values (Playcount or Total Time), only stores Period | Total Time | Playcount columns (in that order)

        # monthRanks["Year"] = monthRanks["Period"].str[-4:].astype(int)
        # gets the last 4 characters of the period column (year), turns into int, saves as "Year" column
        # monthRanks["MonthNum"] = (pd.to_datetime(monthRanks["Period"], format="%B %Y").dt.month)
        # turns the period column to datetime values, reformats to match, grabs the month number and saves as "MonthNum" column
        # monthRanks = monthRanks.sort_values(by=["Year", "MonthNum"],ascending=[False, True])[["Period", "Total Time", "Playcount"]]
        # sorts the dataframe by the period (eg. January, February... / January 2025, December 2025, February 2023), only stores Period | Total Time | Playcount columns (in that order)
        # spent an annoying amount of time getting this to work, won't delete - may use as an alt sorting method later
    else:
    # each month is shared across years
        monthRanks = periodRankDF.groupby("Month").agg(**{"Total Time": ("Duration", "sum"), "Playcount": ("Date", "count"), "MonthNum": ("MonthNum", "first")}).reset_index()
        # groups by the month, adds up the durations (renames to Total Time), counts the plays (renames to Playcount), grabs the month numbers

        if len(monthRanks) > topMonthCount:
        # if the length of the dataframe exceeds the requested amount
            monthRanks = monthRanks.nlargest(topMonthCount, sortColumn)
            # gets the requested number of top months by the sortColumn (Playcount or Total Time)
        
        monthRanks = monthRanks.sort_values(by="MonthNum", ascending=True)[["Month", "Total Time", "Playcount"]]
        # sorts the dataframe by the period (eg. January, February, March...), only stores Month | Total Time | Playcount columns (in that order)

    hourRanks = periodRankDF.groupby("Hour").agg(**{"Total Time": ("Duration", "sum"), "Playcount": ("Date", "count"), "HourNum": ("HourNum", "first")}).reset_index()
    # groups by the hours, adds up the durations (renames to Total Time), counts the plays (renames to Playcount), grabs the hour numbers
    hourRanks = hourRanks.sort_values(by="HourNum", ascending=True)[["Hour", "Total Time", "Playcount"]]
    # sorts the dataframe by the values (Playcount or Total Time), only stores Hour | Total Time | Playcount columns (in that order)

    startWin.progressWindow.progressSignal.emit(20, 10)
    # updates the current task progression

### User-Configured Info ###

    platformData = StageFourDictHelper(stageFourInitial.get("Platform", pd.Series()), True)
    # calls the dictionary helper with a True boolean (to normalise platform names)
    platformData = dict(sorted(platformData.items(), key=lambda item: item[1], reverse=True))
    # sorts the dictionary by the values (numbers) in descending order

    startRData = StageFourDictHelper(stageFourInitial.get("Start Reason", pd.Series()))
    # calls the dictionary helper with no boolean to get the total counts of each possible option (eg. Offline would be {False: 39590, True: 9392})
    startRData = dict(sorted(startRData.items(), key=lambda item: item[1], reverse=True))
    # sorts the dictionary by the values (numbers) in descending order

    endRData = StageFourDictHelper(stageFourInitial.get("End Reason", pd.Series()))
    endRData = dict(sorted(endRData.items(), key=lambda item: item[1], reverse=True))
    # sorts the dictionary by the values (numbers) in descending order

    shuffleData = StageFourDictHelper(stageFourInitial.get("Shuffle", pd.Series()))
    shuffleData = dict(sorted(shuffleData.items(), key=lambda item: item[1], reverse=True))
    # sorts the dictionary by the values (numbers) in descending order

    skippedData = StageFourDictHelper(stageFourInitial.get("Skipped", pd.Series()))
    skippedData = dict(sorted(skippedData.items(), key=lambda item: item[1], reverse=True))
    # sorts the dictionary by the values (numbers) in descending order

    offlineData = StageFourDictHelper(stageFourInitial.get("Offline", pd.Series()))
    offlineData = dict(sorted(offlineData.items(), key=lambda item: item[1], reverse=True))
    # sorts the dictionary by the values (numbers) in descending order

    startWin.progressWindow.progressSignal.emit(21, 10)
    # updates the current task progression

    extraInfoDict = {
        "Total": totalData,
        "Yearly": yearlyData,
        "Quarterly": quarterlyData,
        "Monthly": monthlyData,
        "Compare Yearly": compareYearlyData,
        "Compare Quarterly": compareQuarterlyData,
        "Compare Monthly": compareMonthlyData,
        "Platform": platformData,
        "Start Reason": startRData,
        "End Reason": endRData,
        "Shuffle": shuffleData,
        "Skipped": skippedData,
        "Offline": offlineData
    }
    # forms a dictionary of the formed extra info dictionaries

    with open(extraDataPath, "w", encoding="utf-8") as eid:
    # opens the extra data path (in write mode + ensures utf-8 encoding to not brick data)
        json.dump(extraInfoDict, eid, indent=3)
        # dumps the dictionary to file

### Summary Writer ###

    summaryDF = pd.DataFrame()
    # makes a dataframe for the summary

    topLists = {
        "Track": topTrackList,
        "Artist": topArtistList,
        "Album": topAlbumList,
        "Month": topMonthList,
        "Year": topYearList
    }
    # a dictionary with references of strings -> lists

    highestRank = max((len(topList) for topList in topLists.values()), default=0)
    # goes through all the lists of top x, gets the longest length
    summaryDF["Rank"] = range(1, (highestRank + 1))
    # makes a Rank column that ranges from 1 to X+1 (since len(list) is one-off)

    for x in topLists.keys():
    # goes through the dictionary's keys (item names/strings)
        if len(topLists[x]) > 0:
        # if the value of the matching list has at least 1 item (len > 0)
            summaryDF[x] = pd.Series(topLists[x])
            # adds a column of x (track, album, artist, year, month...) and enters the values of that matching list (wraps in a Series to allow empty values to be added)
            # this is because you can have up to however many of eg. tracks (let's just say 100), but not necessarily as many artists (maybe 15)
            # without the pd.Series, the dataframe expects 100 values per column, since that's how big Rank is, but artists now only has 15 -> valueError, the pd.Series just fills with NaN
    
    excelSheets = {
        "Total Summary": summaryDF,
        "Yearly Summary": yearSummary,
        "Quarterly Summary": quarterlySummary,
        "Monthly Summary": monthSummary,
        "Year Ranks": yearRanks,
        "Quarter Ranks": quarterRanks,
        "Month Ranks": monthRanks,
        "Hour Ranks": hourRanks,
        "Top Tracks": topTracks,
        "Top Artists": topArtists,
        "Top Albums": topAlbums,
        "Yearly Top Tracks": topYearTracks,
        "Yearly Top Artists": topYearArtists,
        "Yearly Top Albums": topYearAlbums,
        "Quarterly Top Tracks": topQuarterTracks,
        "Quarterly Top Artists": topQuarterArtists,
        "Quarterly Top Albums": topQuarterAlbums,
        "Monthly Top Tracks": topMonthTracks,
        "Monthly Top Artists": topMonthArtists,
        "Monthly Top Albums": topMonthAlbums
    }
    # forms a dictionary of sheet name references to dataframes (easy to for loop)

    with pd.ExcelWriter(summaryXlsxPath, engine="openpyxl") as smry:
    # opens the xlsx file path
        for sheetName, dataframe in excelSheets.items():
        # goes through each sheet in the dictionary
            if not dataframe.empty:
            # if that dataframe has data
                dataframe.to_excel(smry, sheet_name=sheetName, index=False)
                # saves to the excel file with the given sheet name

    startWin.progressWindow.progressSignal.emit(22, 10)
    # updates the current task progression

    if runCharter:
    # if the boolean is enabled
        StageFive(True)
        # runs the next stage
    else:
    # boolean disabled
        startWin.show()
        # re-enables the main window
        startWin.progressWindow.hide()
        # hides the progress window





### Stage 5: Charting ###

def StageFive(liveData: bool):
    """Stage 5 / Charting function"""

    startWin.progressWindow.taskSignal.emit("Forming chart data...")
    # updates the current task
    startWin.progressWindow.currentSignal.emit(5)
    # updates the overall task progression
    startWin.progressWindow.progressSignal.emit(0, 1)
    # updates the current task progression

    if liveData:
    # live data means "program ran through summary (stage 4) prior and has data in variables" vs reading from file
        xlsxSheets = excelSheets
        # grabs the stage 4 variable of dictionary of dataframes
        extraInfo = extraInfoDict
        # dictionary that holds extra info from summary (good for single charts / overview info)
    else:
    # starting from this stage
        xlsxSheets = pd.read_excel(summaryXlsxPath, sheet_name=None)
        # opens the excel file, grabs all the sheets (a dictionary of {sheetName:dataframe})

        with open(extraDataPath) as eid:
        # opens the extra info json file
            extraInfo = json.load(eid)
            # grabs the extra info from the json file

    startWin.chartSignal.emit(xlsxSheets, extraInfo)
    # sends the signal with the dictionary of dataframes + dictionary to start the charter class





### Spotify Data File Selection ###

def selectDataZip() -> dict[str, Path]:
    """Function to select the zip file"""

    dataArray = os.listdir(configFolderPath)
    # stores the list of filenames in the config folder 
    zips = [zipP for zipP in dataArray if zipP.endswith("zip")]
    # checks the directory for files with .zip, used to select the zip file

    if len(zips) == 1:
    # if there's exactly 1 zip file
        zipPath = Path(os.path.join(configFolderPath, zips[0]))
        # forms the path
        return {zips[0]: zipPath}
        # returns the name of the zip + path to the calling function

    elif len(zips) > 1:
    # if there's more than one
        zipDict = {}
        # empty dict to store zip names : zip paths in
        for zipFile in zips:
        # goes through every zip file in the zip file list
            zipDict[zipFile] = Path(os.path.join(configFolderPath, zipFile))
            # stores a dictionary reference to each zip file's name and its Path
        return zipDict
        # returns the dictionary of zip names + zip paths

    elif len(zips) == 0:
    # no zips in folder
        return {}
        # returns an empty dict

    else:
    # Schrödinger's zip files???
        return {}
        # returns an empty dict (how did you get here?)



### Processing Start Logic ###

def stageStarter(stage: int, spotifyZip: Path):
    """Function to start at a given stage (1-5)"""
    stages = {
        1: StageOne,
        2: StageTwo,
        3: StageThree,
        4: StageFour,
        5: StageFive
    }
    # dictionary of stage numbers with their functions

    if stage and stage in stages:
    # if a stage was passed, and it's found in the stage dict
        if stage == 1:
        # if the stage is 1
            stages[1](spotifyZip)
            # runs the first stage with the selected zip file
        elif stage < 4:
        # no required info
            stages[stage]()
            # runs the passed stage
        elif stage == 4:
        # stage 4 requires confirmation on live data or not
            StageFour(False)
            # calls the fourth stage (summary) with no live data (pulls from file)
        elif stage == 5:
        # stage 5 requires confirmation on live data or not
            StageFive(False)
            # calls the fifth stage (charter) with no live data (pulls from file)






### Startup ###

startApp = QApplication(sys.argv)
# base app instance (passes command line arguments)
startWin = StarterWindow()
# creates a window instance for the starter window
sys.exit(startApp.exec())
# exceutes the app task (runs the QApplication)
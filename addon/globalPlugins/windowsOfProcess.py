"""Switch between top-level windows in a stable order, grouped by process."""

from ctypes import WINFUNCTYPE, byref, c_int, c_long, c_void_p, sizeof, windll
from ctypes.wintypes import BOOL, DWORD, HWND
import os

import addonHandler
import appModuleHandler
import globalPluginHandler
import gui
from gui.dpiScalingHelper import DpiScalingHelperMixinWithoutInit
from inputCore import InputGesture
from logHandler import log
import nvwave
from scriptHandler import script
from tones import beep
from winBindings import user32
from winBindings.user32 import WNDENUMPROC
import winUser
import wx

addonHandler.initTranslation()

SW_RESTORE = 9
WM_CLOSE = 0x0010
WS_MINIMIZE = 0x20000000
DWMWA_CLOAKED = 14

# NVDA's winBindings does not yet expose these functions.
ShowWindowAsync = WINFUNCTYPE(BOOL, HWND, c_int)(("ShowWindowAsync", user32.dll))
DwmGetWindowAttribute = WINFUNCTYPE(c_long, HWND, DWORD, c_void_p, DWORD)(
	("DwmGetWindowAttribute", windll.dwmapi),
)

_windowsByProcess: dict[int, list[int]] = {}
_excludedProcesses: set[str] = set()
_windowList: "WindowsListView | None" = None


def play(name: str) -> None:
	"""Play an add-on sound without blocking NVDA."""
	path = os.path.join(os.path.dirname(__file__), name + ".wav")
	nvwave.playWaveFile(path)


def _isSwitchableWindow(window: int) -> bool:
	if not (winUser.isWindowVisible(window) and winUser.isWindowEnabled(window)):
		return False
	if winUser.getExtendedWindowStyle(window) & winUser.WS_EX_NOACTIVATE:
		return False
	cloaked = DWORD()
	result = DwmGetWindowAttribute(window, DWMWA_CLOAKED, byref(cloaked), sizeof(cloaked))
	return result != 0 or not cloaked.value


def _isLiveWindowForProcess(window: int, processID: int) -> bool:
	return (
		bool(processID)
		and winUser.getWindowThreadProcessID(window)[0] == processID
		and _isSwitchableWindow(window)
	)


def _activateWindow(window: int, processID: int) -> bool:
	if not _isLiveWindowForProcess(window, processID) or not user32.SetForegroundWindow(window):
		return False
	if winUser.getWindowStyle(window) & WS_MINIMIZE:
		# Restoring another application's window must not block NVDA if it hangs.
		return bool(ShowWindowAsync(window, SW_RESTORE))
	return True


def _refreshWindowCache() -> bool:
	"""Refresh live windows while preserving the existing cycle order."""
	windowsByProcess: dict[int, list[int]] = {}
	processNames: dict[int, str] = {}
	windowHandles: list[int] = []

	@WNDENUMPROC
	def callback(window: int, _lParam: int) -> bool:
		windowHandles.append(window)
		return True

	if not user32.EnumWindows(callback, 0):
		log.debugWarning("Unable to enumerate top-level windows")
		return False
	# Keep Python queries outside the ctypes callback so their exceptions can propagate.
	for window in windowHandles:
		if _windowList is not None and window == _windowList.Handle:
			continue
		if not _isSwitchableWindow(window):
			continue
		processID = winUser.getWindowThreadProcessID(window)[0]
		if not processID:
			continue
		if processID not in processNames:
			processNames[processID] = appModuleHandler.getAppNameFromProcessID(processID, True).lower()
		processName = processNames[processID]
		if not processName or processName in _excludedProcesses:
			continue
		if processName == "explorer.exe" and not winUser.getWindowText(window):
			continue
		windowsByProcess.setdefault(processID, []).append(window)
	for processID in list(_windowsByProcess):
		if processID not in windowsByProcess:
			del _windowsByProcess[processID]
	for processID, windows in windowsByProcess.items():
		previousWindows = _windowsByProcess.get(processID, [])
		_windowsByProcess[processID] = [window for window in previousWindows if window in windows]
		_windowsByProcess[processID].extend(window for window in windows if window not in previousWindows)
	return True


def switchWindow() -> None:
	"""Activate the next window belonging to the foreground process."""
	foreground = winUser.getForegroundWindow()
	processID = winUser.getWindowThreadProcessID(foreground)[0]
	if _refreshWindowCache():
		windows = _windowsByProcess.get(processID, [])
		try:
			start = windows.index(foreground) + 1
		except ValueError:
			start = 0
		for window in windows[start:] + windows[:start]:
			if window != foreground and _activateWindow(window, processID):
				return
	beep(500, 30)


def switchProcess() -> None:
	"""Activate the next process's first available window."""
	foreground = winUser.getForegroundWindow()
	processID = winUser.getWindowThreadProcessID(foreground)[0]
	if _refreshWindowCache():
		processes = list(_windowsByProcess)
		try:
			start = processes.index(processID) + 1
		except ValueError:
			start = 0
		for nextProcessID in processes[start:] + processes[:start]:
			if nextProcessID == processID:
				continue
			for window in _windowsByProcess[nextProcessID]:
				if _activateWindow(window, nextProcessID):
					return
	beep(600, 30)


def _getWindowList() -> list[tuple[int, int]] | None:
	if not _refreshWindowCache():
		return None
	return [(window, processID) for processID, windows in _windowsByProcess.items() for window in windows]


def showWindowsList() -> None:
	"""Show the available windows with their process identities retained."""
	global _windowList
	if _windowList is not None:
		_windowList._refreshWindowList()
		if _windowList is not None:
			_windowList.Raise()
		return
	foreground = winUser.getForegroundWindow()
	windows = _getWindowList()
	if not windows:
		beep(500, 30)
		return
	selection = next((index for index, (window, _) in enumerate(windows) if window == foreground), 0)
	gui.mainFrame.prePopup()
	try:
		_windowList = WindowsListView(windows, selection)
		_windowList.Show()
	finally:
		gui.mainFrame.postPopup()


class WindowsListView(DpiScalingHelperMixinWithoutInit, wx.Dialog):
	"""A modeless window list supporting activation and graceful close requests."""

	def __init__(self, windows: list[tuple[int, int]], selection: int) -> None:
		super().__init__(gui.mainFrame)
		mainSizer = wx.BoxSizer(wx.VERTICAL)
		# Translators: Label for the list of available windows.
		windowLabel = wx.StaticText(self, -1, _("Window"))
		mainSizer.Add(windowLabel, 0, wx.ALL, 10)
		self.listBox = wx.ListBox(self, -1, size=self.scaleSize((500, 250)))
		mainSizer.Add(self.listBox, 1, wx.ALL | wx.EXPAND, 10)
		self._refreshTimer: wx.CallLater | None = None
		self.windows = windows
		self._populateWindowList(selection)
		# Translators: Request that the selected window close normally.
		closeWindowButton = wx.Button(self, -1, _("&Close window"))
		mainSizer.Add(closeWindowButton, 0, wx.ALL | wx.EXPAND, 10)
		mainSizer.Add(self.CreateButtonSizer(wx.OK | wx.CANCEL), 0, wx.ALL | wx.ALIGN_CENTER_HORIZONTAL, 10)
		self.SetSizerAndFit(mainSizer)
		self.SetMinSize(self.scaleSize((500, 350)))
		closeWindowButton.Bind(wx.EVT_BUTTON, self.onCloseWindow)
		self.Bind(wx.EVT_BUTTON, self.onOk, id=wx.ID_OK)
		self.Bind(wx.EVT_BUTTON, self.onCancel, id=wx.ID_CANCEL)
		self.Bind(wx.EVT_CLOSE, self.onClose)
		self.SetAffirmativeId(wx.ID_OK)
		self.SetEscapeId(wx.ID_CANCEL)
		self.listBox.SetFocus()
		self.CenterOnScreen()

	def _populateWindowList(self, selection: int) -> None:
		self.SetTitle(
			# Translators: Window list title, giving the number of windows and processes.
			_("{} window， {} process").format(len(self.windows), len({pid for _, pid in self.windows})),
		)
		self.listBox.Set([winUser.getWindowText(window) for window, _ in self.windows])
		if self.windows:
			self.listBox.SetSelection(min(selection, len(self.windows) - 1))

	def _refreshWindowList(self) -> None:
		if self._refreshTimer is not None:
			self._refreshTimer.Stop()
			self._refreshTimer = None
		selection = max(0, self.listBox.GetSelection())
		selectedWindow = self.windows[selection] if selection < len(self.windows) else None
		windows = _getWindowList()
		if windows is None:
			beep(500, 30)
			return
		self.windows = windows
		if not self.windows:
			self.Close()
			return
		if selectedWindow in self.windows:
			selection = self.windows.index(selectedWindow)
		self._populateWindowList(selection)

	def _scheduleWindowListRefresh(self) -> None:
		if self._refreshTimer is not None:
			self._refreshTimer.Stop()
		self._refreshTimer = wx.CallLater(300, self._refreshWindowList)

	def onCloseWindow(self, event: wx.CommandEvent) -> None:
		selection = self.listBox.GetSelection()
		if not 0 <= selection < len(self.windows):
			return
		window, processID = self.windows[selection]
		if not _isLiveWindowForProcess(window, processID):
			self._refreshWindowList()
			play("fail")
			return
		try:
			winUser.PostMessage(window, WM_CLOSE, 0, 0)
		except OSError:
			self._refreshWindowList()
			play("fail")
			return
		self._scheduleWindowListRefresh()
		play("success")

	def onOk(self, event: wx.CommandEvent) -> None:
		selection = self.listBox.GetSelection()
		if not 0 <= selection < len(self.windows):
			return
		window, processID = self.windows[selection]
		if not _activateWindow(window, processID):
			beep(500, 30)
			self._refreshWindowList()
			return
		self.Close()

	def onCancel(self, evt: wx.CommandEvent) -> None:
		self.Close()

	def onClose(self, evt: wx.CloseEvent) -> None:
		global _windowList
		_windowList = None
		if self._refreshTimer is not None:
			self._refreshTimer.Stop()
			self._refreshTimer = None
		self.Destroy()


class GlobalPlugin(globalPluginHandler.GlobalPlugin):
	"""Provide gestures for window and process switching."""

	# Translators: Category of this add-on's commands in Input Gestures.
	scriptCategory = _("WindowsOfProcess ")

	def __init__(self) -> None:
		super().__init__()
		path = os.path.join(os.path.dirname(__file__), "epl.txt")
		with open(path, encoding="utf-8") as processFile:
			global _excludedProcesses
			_excludedProcesses = {line.strip().lower() for line in processFile if line.strip()}

	def terminate(self) -> None:
		if _windowList is not None:
			_windowList.Close()
		_windowsByProcess.clear()
		super().terminate()

	@script(
		# Translators: Description of the command to cycle through one process's windows.
		description=_("switch between windows with the same process"),
		gesture="kb:control+.",
	)
	def script_switchWindow(self, gesture: InputGesture) -> None:
		switchWindow()

	@script(
		# Translators: Description of the command to cycle through processes.
		description=_("Switch windows of different process"),
		gesture="kb:control+shift+.",
	)
	def script_switchProcess(self, gesture: InputGesture) -> None:
		switchProcess()

	@script(
		# Translators: Description of the command to open the window list.
		description=_("Show window list"),
		gesture="kb:control+windows+.",
	)
	def script_showWindowsList(self, gesture: InputGesture) -> None:
		showWindowsList()

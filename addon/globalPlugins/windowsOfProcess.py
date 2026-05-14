# -*- coding:utf-8 -*-

import globalPluginHandler
import api
import winUser
import appModuleHandler
import wx
import gui
import time
import os
import winsound
import addonHandler
from gui.dpiScalingHelper import DpiScalingHelperMixinWithoutInit
from winBindings import user32
from winBindings.user32 import WNDENUMPROC
from tones import beep

addonHandler.initTranslation()

SW_RESTORE = 9
WM_CLOSE = 0x0010
WS_MINIMIZE = 0x20000000

pl = []
pi = 0
hd = {}
index = 0
pid = None
old_pid = None
fg = None
prev_time = 0
iwl = None
epl = set()
processNameCache = {}


def play(string):
	path = os.path.join(os.path.dirname(__file__), string + ".wav")
	winsound.PlaySound(path, winsound.SND_FILENAME | winsound.SND_ASYNC)


def _clearProcessNameCache():
	processNameCache.clear()


def _getProcessName(processID):
	processName = processNameCache.get(processID)
	if processName is None:
		processName = appModuleHandler.getAppNameFromProcessID(processID, True).lower()
		processNameCache[processID] = processName
	return processName


def _removeProcessFromCache(processID):
	hd.pop(processID, None)
	processNameCache.pop(processID, None)
	while processID in pl:
		pl.remove(processID)


def _isWindowMinimized(window):
	return bool(winUser.getWindowStyle(window) & WS_MINIMIZE)


def _isLiveWindowForProcess(window, processID):
	if winUser.getWindowThreadProcessID(window)[0] != processID:
		return False
	return winUser.isWindowVisible(window) and winUser.isWindowEnabled(window)


def _getTrackedProcessIDForWindow(window):
	for processID, windows in hd.items():
		if window in windows:
			return processID
	return None


def _activateWindow(window, processID=None):
	if processID is None:
		if not (winUser.isWindowVisible(window) and winUser.isWindowEnabled(window)):
			return False
	elif not _isLiveWindowForProcess(window, processID):
		return False
	if _isWindowMinimized(window):
		user32.ShowWindow(window, SW_RESTORE)
	return bool(user32.SetForegroundWindow(window))


def _refreshWindowCache():
	global pl, hd
	pl = []
	hd = {}
	_clearProcessNameCache()
	user32.EnumWindows(callback, 0)


def _collectLiveWindows():
	liveWindows = []
	for processID, windows in list(hd.items()):
		trackedWindows = []
		for hwnd in list(windows):
			if _isLiveWindowForProcess(hwnd, processID):
				trackedWindows.append(hwnd)
				liveWindows.append(hwnd)
		if trackedWindows:
			hd[processID] = trackedWindows
		else:
			_removeProcessFromCache(processID)
	return liveWindows


@WNDENUMPROC
def callback(hwnd, _lParam):
	global pl, hd
	if winUser.isWindowVisible(hwnd) and winUser.isWindowEnabled(hwnd):
		wid = winUser.getWindowThreadProcessID(hwnd)[0]
		processName = _getProcessName(wid)
		if not processName or processName in epl:
			return True
		if wid not in hd:
			pl.append(wid)
			hd[wid] = []
		if processName == "explorer.exe":
			if winUser.getWindowText(hwnd) and hwnd not in hd[wid]:
				hd[wid].append(hwnd)
			return True
		if hwnd not in hd[wid]:
			hd[wid].append(hwnd)
	return True


def switchWindow():
	global pid, index, old_pid, fg, prev_time
	fg = api.getForegroundObject()
	pid = fg.processID
	if old_pid != pid:
		old_pid = pid
		index = 0
	cur_time = time.time()
	if cur_time - prev_time > 2:
		prev_time = cur_time
		_refreshWindowCache()
	nextWindow()


def nextWindow():
	global index, fg
	windows = hd.get(pid)
	if not windows or len(windows) <= 1:
		beep(500, 30)
		return
	for _ in range(len(windows)):
		index = (index + 1) % len(windows)
		window = windows[index]
		if fg.windowHandle == window:
			continue
		if _activateWindow(window, pid):
			return
		windows.pop(index)
		if not windows:
			_removeProcessFromCache(pid)
			break
		index -= 1
	beep(500, 30)


def switchProcess():
	global pid, fg, prev_time
	fg = api.getForegroundObject()
	pid = fg.processID
	cur_time = time.time()
	if cur_time - prev_time > 2:
		prev_time = cur_time
		_refreshWindowCache()
	nextProcess()


def nextProcess():
	global pi
	if len(pl) <= 1:
		beep(600, 30)
		return
	for _ in range(len(pl)):
		pi = (pi + 1) % len(pl)
		processID = pl[pi]
		if pid == processID:
			continue
		if nextProcessWindow(processID):
			return
		_removeProcessFromCache(processID)
		if len(pl) <= 1:
			break
		pi %= len(pl)
	beep(600, 30)


def nextProcessWindow(newPid):
	windows = hd.get(newPid)
	if not windows:
		beep(500, 30)
		return False
	while windows:
		window = windows[0]
		if _activateWindow(window, newPid):
			return True
		windows.pop(0)
	if not windows:
		_removeProcessFromCache(newPid)
	beep(500, 30)
	return False


def showWindowsList():
	global iwl
	if iwl:
		return
	fg = api.getForegroundObject()
	_refreshWindowCache()
	hl = _collectLiveWindows()
	if not hl:
		beep(500, 30)
		return
	title = _("{} window， {} process").format(len(hl), len(pl))
	try:
		selection = hl.index(fg.windowHandle)
	except ValueError:
		selection = 0
	iwl = windowsListView(title, hl, selection)


class windowsListView(DpiScalingHelperMixinWithoutInit, wx.Dialog):
	def __init__(self, title, hl, selection):
		super(windowsListView, self).__init__(gui.mainFrame, title=title)
		mainSizer = wx.BoxSizer(wx.VERTICAL)
		self.st = wx.StaticText(self, -1, _("Window"))
		mainSizer.Add(self.st, 0, wx.ALL, 10)
		self.listBox = wx.ListBox(self, -1, size=self.scaleSize((500, 250)))
		mainSizer.Add(self.listBox, 1, wx.ALL | wx.EXPAND, 10)
		self._refreshTimer = None
		self.hl = hl
		for w in self.hl:
			self.listBox.Append(winUser.getWindowText(w))
		closeWindowButton = wx.Button(self, -1, _("&Close window"))
		mainSizer.Add(closeWindowButton, 0, wx.ALL | wx.CENTER | wx.EXPAND, 10)
		mainSizer.Add(self.CreateButtonSizer(wx.OK | wx.CANCEL), 0, wx.ALL | wx.CENTER, 10)
		self.SetSizer(mainSizer)
		mainSizer.Fit(self)
		self.SetMinSize(self.scaleSize((500, 350)))
		closeWindowButton.Bind(wx.EVT_BUTTON, self.onCloseWindow)
		self.Bind(wx.EVT_BUTTON, self.onOk, id=wx.ID_OK)
		self.Bind(wx.EVT_BUTTON, self.onCancel, id=wx.ID_CANCEL)
		self.Bind(wx.EVT_CLOSE, self.onClose)
		self.SetAffirmativeId(wx.ID_OK)
		self.SetEscapeId(wx.ID_CANCEL)
		self.listBox.SetFocus()
		if self.hl:
			self.listBox.SetSelection(max(0, min(selection, len(self.hl) - 1)))
		self.CenterOnScreen()
		self.Raise()
		self.Show()

	def _refreshWindowList(self):
		self._refreshTimer = None
		_refreshWindowCache()
		self.hl = _collectLiveWindows()
		if not self.hl:
			self.Close()
			return
		self.listBox.Clear()
		for window in self.hl:
			self.listBox.Append(winUser.getWindowText(window))
		self.listBox.SetFocus()
		self.listBox.SetSelection(0)

	def _scheduleWindowListRefresh(self):
		if self._refreshTimer:
			self._refreshTimer.Stop()
		self._refreshTimer = wx.CallLater(300, self._refreshWindowList)

	def onCloseWindow(self, event):
		selection = self.listBox.GetSelection()
		if selection < 0 or selection >= len(self.hl):
			return
		window = self.hl[selection]
		processID = _getTrackedProcessIDForWindow(window)
		if processID is None or not _isLiveWindowForProcess(window, processID):
			play("fail")
			self._refreshWindowList()
			return
		try:
			winUser.PostMessage(window, WM_CLOSE, 0, 0)
		except OSError:
			play("fail")
			self._refreshWindowList()
			return
		play("success")
		self._scheduleWindowListRefresh()

	def onOk(self, event):
		selection = self.listBox.GetSelection()
		if selection < 0 or selection >= len(self.hl):
			return
		window = self.hl[selection]
		processID = _getTrackedProcessIDForWindow(window)
		if processID is None or not _activateWindow(window, processID):
			beep(500, 30)
			self._refreshWindowList()
			return
		global iwl
		iwl = None
		self.Close()

	def onCancel(self, evt):
		self.Close()

	def onClose(self, evt):
		global iwl
		iwl = None
		if self._refreshTimer:
			self._refreshTimer.Stop()
			self._refreshTimer = None
		self.Destroy()


class GlobalPlugin(globalPluginHandler.GlobalPlugin):
	scriptCategory = _("WindowsOfProcess ")

	def __init__(self):
		super(GlobalPlugin, self).__init__()
		path = os.path.join(os.path.dirname(__file__), "epl.txt")
		with open(path, "r", encoding="utf-8") as f:
			global epl
			epl = {line.strip().lower() for line in f if line.strip()}

	def script_switchWindow(self, gesture):
		switchWindow()

	script_switchWindow.__doc__ = _("switch between windows with the same process")

	def script_switchProcess(self, gesture):
		switchProcess()

	script_switchProcess.__doc__ = _("Switch windows of different process")

	def script_showWindowsList(self, gesture):
		showWindowsList()

	script_showWindowsList.__doc__ = _("Show window list")

	__gestures = {
		"kb:control+.": "switchWindow",
		"kb:control+shift+.": "switchProcess",
		"kb:control+windows+.": "showWindowsList",
	}

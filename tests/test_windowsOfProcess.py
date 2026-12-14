"""Regression checks with NVDA and Windows calls replaced by test doubles."""

import ctypes
import importlib.util
from pathlib import Path
import sys
from types import SimpleNamespace
import unittest
from unittest.mock import Mock, call, patch


class WindowSwitchingTests(unittest.TestCase):
	def setUp(self):
		self.windows = {11: 1, 12: 1, 13: 1}
		self.zOrder = list(self.windows)
		self.foreground = 11
		self.user32 = Mock(
			spec_set=["WNDENUMPROC", "EnumWindows", "SetForegroundWindow", "ShowWindow", "dll"],
		)
		self.user32.WNDENUMPROC = lambda callback: callback
		self.user32.EnumWindows.side_effect = self.enumWindows
		self.user32.SetForegroundWindow.side_effect = self.activate
		self.winUser = Mock(
			spec_set=[
				"WS_EX_NOACTIVATE",
				"getForegroundWindow",
				"getWindowThreadProcessID",
				"isWindowVisible",
				"isWindowEnabled",
				"getWindowStyle",
				"getExtendedWindowStyle",
				"getWindowText",
				"PostMessage",
			],
			WS_EX_NOACTIVATE=0x08000000,
		)
		self.winUser.getForegroundWindow.side_effect = lambda: self.foreground
		self.winUser.getWindowThreadProcessID.side_effect = lambda hwnd: (self.windows.get(hwnd, 0), 1)
		self.winUser.isWindowVisible.side_effect = lambda hwnd: hwnd in self.windows
		self.winUser.isWindowEnabled.return_value = True
		self.winUser.getWindowStyle.return_value = 0
		self.winUser.getExtendedWindowStyle.return_value = 0
		self.winUser.getWindowText.side_effect = lambda hwnd: f"Window {hwnd}"
		modules = {
			"addonHandler": Mock(),
			"api": Mock(spec_set=["getForegroundObject"]),
			"appModuleHandler": Mock(),
			"globalPluginHandler": SimpleNamespace(
				GlobalPlugin=type("GlobalPlugin", (), {"terminate": Mock()}),
			),
			"gui": Mock(),
			"gui.dpiScalingHelper": SimpleNamespace(
				DpiScalingHelperMixinWithoutInit=type("DpiMixin", (), {}),
			),
			"inputCore": Mock(),
			"logHandler": Mock(),
			"nvwave": Mock(spec_set=["playWaveFile"]),
			"scriptHandler": SimpleNamespace(script=lambda **kwargs: lambda func: func),
			"tones": Mock(),
			"winBindings": SimpleNamespace(user32=self.user32),
			"winBindings.user32": self.user32,
			"winUser": self.winUser,
			"wx": Mock(Dialog=type("Dialog", (), {})),
		}
		modules["appModuleHandler"].getAppNameFromProcessID.side_effect = lambda pid, ext: f"app{pid}.exe"
		modulePatch = patch.dict(sys.modules, modules)
		modulePatch.start()
		self.addCleanup(modulePatch.stop)
		spec = importlib.util.spec_from_file_location(
			"windowsOfProcess",
			Path(__file__).resolve().parents[1] / "addon/globalPlugins/windowsOfProcess.py",
		)
		self.plugin = importlib.util.module_from_spec(spec)
		self.plugin.__dict__["_"] = lambda text: text
		with (
			patch("ctypes.WINFUNCTYPE", return_value=lambda binding: Mock(return_value=0), create=True),
			patch("ctypes.windll", new=Mock(), create=True),
		):
			spec.loader.exec_module(self.plugin)
		self.plugin.ShowWindowAsync.return_value = True

	def enumWindows(self, callback, data):
		for hwnd in self.zOrder:
			if not callback(hwnd, data):
				return False
		return True

	def activate(self, hwnd):
		self.foreground = hwnd
		self.zOrder.remove(hwnd)
		self.zOrder.insert(0, hwnd)
		return True

	def testWindowCycleSurvivesZOrderChangesAndRefreshes(self):
		visited = []
		for _ in range(6):
			self.plugin.switchWindow()
			visited.append(self.foreground)
		self.assertEqual(visited, [12, 13, 11, 12, 13, 11])

	def testProcessCycleStartsAtActualForegroundProcess(self):
		self.windows = {11: 1, 12: 2, 13: 3}
		self.plugin._refreshWindowCache()
		self.foreground = 12
		self.plugin.switchProcess()
		self.assertEqual(self.foreground, 13)

	def testActivationFailureDoesNotDiscardLiveWindow(self):
		self.windows = {11: 1, 12: 1}
		self.zOrder = list(self.windows)
		self.user32.SetForegroundWindow.side_effect = lambda hwnd: False
		self.plugin.switchWindow()
		self.user32.SetForegroundWindow.side_effect = self.activate
		self.plugin.switchWindow()
		self.assertEqual(self.foreground, 12)

	def testNewWindowCanBeSelectedWithoutWaitingForCacheTimeout(self):
		self.windows = {11: 1}
		self.zOrder = [11]
		self.plugin.switchWindow()
		self.windows[12] = 1
		self.zOrder.append(12)
		self.plugin.switchWindow()
		self.assertEqual(self.foreground, 12)

	def testSwitchUsesNativeForegroundInsteadOfStaleNvdaObject(self):
		sys.modules["api"].getForegroundObject.return_value = SimpleNamespace(windowHandle=99, processID=9)
		self.plugin.switchWindow()
		self.assertEqual(self.foreground, 12)

	def testProcessCycleSurvivesZOrderChangesAndRefreshes(self):
		self.windows = {11: 1, 12: 2, 13: 3}
		visited = []
		for _ in range(6):
			self.plugin.switchProcess()
			visited.append(self.foreground)
		self.assertEqual(visited, [12, 13, 11, 12, 13, 11])

	def testProcessActivationFailureCanBeRetried(self):
		self.windows = {11: 1, 12: 2, 13: 3}
		self.user32.SetForegroundWindow.side_effect = lambda hwnd: False
		self.plugin.switchProcess()
		self.user32.SetForegroundWindow.side_effect = self.activate
		self.plugin.switchProcess()
		self.assertEqual(self.foreground, 12)

	def testCycleFollowsManualForegroundChange(self):
		self.plugin.switchWindow()
		self.foreground = 13
		self.plugin.switchWindow()
		self.assertEqual(self.foreground, 11)

	def testDisabledWindowIsSkippedAndRejoinsCycleWhenEnabled(self):
		self.winUser.isWindowEnabled.side_effect = lambda hwnd: hwnd != 12
		self.plugin.switchWindow()
		self.assertEqual(self.foreground, 13)
		self.winUser.isWindowEnabled.side_effect = None
		self.plugin.switchWindow()
		self.assertEqual(self.foreground, 12)

	def testNoActivateWindowIsSkipped(self):
		self.winUser.getExtendedWindowStyle.side_effect = lambda hwnd: 0x08000000 if hwnd == 12 else 0
		self.plugin.switchWindow()
		self.assertEqual(self.foreground, 13)

	def testCloakedWindowIsSkipped(self):
		def getAttribute(hwnd, attribute, result, size):
			result._obj.value = 2 if hwnd == 12 else 0
			return 0

		self.plugin.DwmGetWindowAttribute.side_effect = getAttribute
		self.plugin.switchWindow()
		self.assertEqual(self.foreground, 13)

	def testUnavailableCloakAttributeDoesNotExcludeVisibleWindow(self):
		self.plugin.DwmGetWindowAttribute.return_value = -1
		self.plugin.switchWindow()
		self.assertEqual(self.foreground, 12)

	def testExplorerWithNoEligibleWindowsIsNotCounted(self):
		self.windows[13] = 3
		self.plugin.appModuleHandler.getAppNameFromProcessID.side_effect = (
			lambda pid, ext: "explorer.exe" if pid == 3 else "app.exe"
		)
		self.winUser.getWindowText.side_effect = lambda hwnd: "" if hwnd == 13 else "Window"
		self.assertEqual(self.plugin._getWindowList(), [(11, 1), (12, 1)])
		self.assertEqual(list(self.plugin._windowsByProcess), [1])

	def testWindowListExcludesItself(self):
		self.plugin._windowList = Mock(Handle=12)
		self.assertEqual(self.plugin._getWindowList(), [(11, 1), (13, 1)])

	def testExcludedProcessIsNotListed(self):
		self.windows[13] = 3
		self.plugin._excludedProcesses = {"app3.exe"}
		self.assertEqual(self.plugin._getWindowList(), [(11, 1), (12, 1)])

	def testMinimizedWindowIsRestoredAsynchronouslyAfterActivation(self):
		self.winUser.getWindowStyle.return_value = self.plugin.WS_MINIMIZE
		calls = Mock()
		calls.attach_mock(self.plugin.ShowWindowAsync, "restore")
		calls.attach_mock(self.user32.SetForegroundWindow, "activate")
		self.assertTrue(self.plugin._activateWindow(12, 1))
		self.assertEqual(calls.mock_calls, [call.activate(12), call.restore(12, 9)])
		self.user32.ShowWindow.assert_not_called()

	def testMaximizedWindowIsNotRestored(self):
		self.winUser.getWindowStyle.return_value = 0x01000000
		self.assertTrue(self.plugin._activateWindow(12, 1))
		self.plugin.ShowWindowAsync.assert_not_called()

	def testRestoreFailureIsReported(self):
		self.winUser.getWindowStyle.return_value = self.plugin.WS_MINIMIZE
		self.plugin.ShowWindowAsync.return_value = False
		self.assertFalse(self.plugin._activateWindow(12, 1))
		self.user32.SetForegroundWindow.assert_called_once_with(12)

	def testDeniedActivationDoesNotRestoreOtherMinimizedWindows(self):
		self.winUser.getWindowStyle.return_value = self.plugin.WS_MINIMIZE
		self.user32.SetForegroundWindow.side_effect = lambda hwnd: False
		self.plugin.switchWindow()
		self.plugin.ShowWindowAsync.assert_not_called()

	def testReusedHandleCannotActivateAnotherProcess(self):
		self.windows[12] = 2
		self.assertFalse(self.plugin._activateWindow(12, 1))
		self.user32.SetForegroundWindow.assert_not_called()

	def testEnumerationFailureDoesNotUseStaleCache(self):
		self.plugin._refreshWindowCache()
		self.user32.EnumWindows.return_value = False
		self.user32.EnumWindows.side_effect = None
		self.plugin.switchWindow()
		self.user32.SetForegroundWindow.assert_not_called()
		self.plugin.beep.assert_called_once_with(500, 30)

	def testProcessLookupErrorEscapesNativeCallbackAndPreservesCache(self):
		self.plugin._refreshWindowCache()
		previousWindows = self.plugin._windowsByProcess.copy()
		self.plugin.WNDENUMPROC = ctypes.CFUNCTYPE(ctypes.c_int, ctypes.c_void_p, ctypes.c_ssize_t)
		self.plugin.appModuleHandler.getAppNameFromProcessID.side_effect = OSError("process lookup failed")
		with patch("sys.unraisablehook") as unraisableHook:
			with self.assertRaisesRegex(OSError, "process lookup failed"):
				self.plugin.switchWindow()
		unraisableHook.assert_not_called()
		self.assertEqual(self.plugin._windowsByProcess, previousWindows)
		self.user32.SetForegroundWindow.assert_not_called()

	def makeDialog(self):
		dialog = self.plugin.WindowsListView.__new__(self.plugin.WindowsListView)
		dialog.windows = [(12, 1)]
		dialog.listBox = Mock()
		dialog.listBox.GetSelection.return_value = 0
		dialog._refreshTimer = None
		dialog.Close = Mock()
		dialog.SetTitle = Mock()
		dialog.Destroy = Mock()
		return dialog

	def testListRetainsOriginalPidAfterGlobalCacheRefresh(self):
		dialog = self.makeDialog()
		dialog._refreshWindowList = Mock()
		self.windows[12] = 2
		self.plugin._refreshWindowCache()
		dialog.onCloseWindow(None)
		self.winUser.PostMessage.assert_not_called()
		dialog._refreshWindowList.assert_called_once()

	def testListOkActivatesSelectedWindowAndClosesDialog(self):
		dialog = self.makeDialog()
		dialog.onOk(None)
		self.assertEqual(self.foreground, 12)
		dialog.Close.assert_called_once()

	def testListOkRejectsReusedHandleAndKeepsDialogOpen(self):
		dialog = self.makeDialog()
		dialog._refreshWindowList = Mock()
		self.windows[12] = 2
		dialog.onOk(None)
		self.user32.SetForegroundWindow.assert_not_called()
		dialog.Close.assert_not_called()
		dialog._refreshWindowList.assert_called_once()

	def testListActionsIgnoreInvalidSelection(self):
		dialog = self.makeDialog()
		for selection in (-1, len(dialog.windows)):
			with self.subTest(selection=selection):
				dialog.listBox.GetSelection.return_value = selection
				dialog.onOk(None)
				dialog.onCloseWindow(None)
		self.user32.SetForegroundWindow.assert_not_called()
		self.winUser.PostMessage.assert_not_called()
		dialog.Close.assert_not_called()

	def testCloseRequestKeepsWindowUntilApplicationClosesIt(self):
		dialog = self.makeDialog()
		dialog._scheduleWindowListRefresh = Mock()
		dialog.onCloseWindow(None)
		self.winUser.PostMessage.assert_called_once_with(12, self.plugin.WM_CLOSE, 0, 0)
		self.assertEqual(dialog.windows, [(12, 1)])
		dialog._scheduleWindowListRefresh.assert_called_once()

	def testRejectedCloseRequestDoesNotReportSuccess(self):
		dialog = self.makeDialog()
		dialog._refreshWindowList = Mock()
		self.winUser.PostMessage.side_effect = OSError("access denied")
		with patch.object(self.plugin, "play") as play:
			dialog.onCloseWindow(None)
		play.assert_called_once_with("fail")
		dialog._refreshWindowList.assert_called_once()

	def testSoundFailureDoesNotPreventListRefresh(self):
		for closeError in (None, OSError("access denied")):
			with self.subTest(closeError=closeError):
				dialog = self.makeDialog()
				dialog._refreshWindowList = Mock()
				dialog._scheduleWindowListRefresh = Mock()
				self.winUser.PostMessage.side_effect = closeError
				with patch.object(self.plugin, "play", side_effect=RuntimeError("audio unavailable")):
					with self.assertRaisesRegex(RuntimeError, "audio unavailable"):
						dialog.onCloseWindow(None)
				if closeError is None:
					dialog._scheduleWindowListRefresh.assert_called_once()
				else:
					dialog._refreshWindowList.assert_called_once()

	def testReopeningWindowListRefreshesSnapshot(self):
		dialog = self.plugin._windowList = self.makeDialog()
		dialog.Handle = 99
		dialog.Raise = Mock()
		self.plugin.showWindowsList()
		self.assertEqual(dialog.windows, [(11, 1), (12, 1), (13, 1)])
		dialog.Raise.assert_called_once()

	def testReopeningEmptyWindowListDoesNotRaiseDestroyedDialog(self):
		dialog = self.plugin._windowList = self.makeDialog()
		dialog.Raise = Mock()
		dialog.Close.side_effect = lambda: dialog.onClose(None)
		self.windows.clear()
		self.zOrder.clear()
		self.plugin.showWindowsList()
		dialog.Raise.assert_not_called()
		self.assertIsNone(self.plugin._windowList)

	def testListRefreshPreservesSelectionAndCancelsPendingTimer(self):
		dialog = self.makeDialog()
		timer = dialog._refreshTimer = Mock()
		dialog._refreshWindowList()
		timer.Stop.assert_called_once()
		self.assertIsNone(dialog._refreshTimer)
		dialog.listBox.SetSelection.assert_called_once_with(1)
		dialog.listBox.SetFocus.assert_not_called()

	def testEnumerationFailureKeepsDialogAndSelection(self):
		dialog = self.makeDialog()
		self.user32.EnumWindows.side_effect = None
		self.user32.EnumWindows.return_value = False
		dialog._refreshWindowList()
		self.assertEqual(dialog.windows, [(12, 1)])
		dialog.Close.assert_not_called()
		dialog.listBox.Set.assert_not_called()
		dialog.listBox.SetSelection.assert_not_called()
		self.plugin.beep.assert_called_once_with(500, 30)

	def testEmptyEnumerationClosesDialog(self):
		dialog = self.makeDialog()
		self.windows.clear()
		self.zOrder.clear()
		dialog._refreshWindowList()
		dialog.Close.assert_called_once()

	def testClosingDialogStopsPendingRefresh(self):
		dialog = self.makeDialog()
		timer = dialog._refreshTimer = Mock()
		self.plugin._windowList = dialog
		dialog.onClose(None)
		timer.Stop.assert_called_once()
		self.assertIsNone(self.plugin._windowList)
		dialog.Destroy.assert_called_once()

	def testPluginUnloadClosesWindowList(self):
		dialog = self.plugin._windowList = Mock()
		plugin = self.plugin.GlobalPlugin()
		self.plugin._refreshWindowCache()
		plugin.terminate()
		dialog.Close.assert_called_once()
		self.assertFalse(self.plugin._windowsByProcess)


if __name__ == "__main__":
	unittest.main()

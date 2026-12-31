# excelFill.py
# NVDA global plugin: set the fill (background) colour of the selected
# cells in Microsoft Excel, or clear the fill back to white.
import globalPluginHandler
import api
import ui
from scriptHandler import script


class GlobalPlugin(globalPluginHandler.GlobalPlugin):
    def _setFill(self, colour, name):
        focus = api.getFocusObject()
        if not focus or focus.appModule.appName != "excel":
            ui.message("Not in Excel")
            return
        try:
            import win32com.client

            excel = win32com.client.GetActiveObject("Excel.Application")
        except Exception:
            ui.message("Excel is not running")
            return
        try:
            excel.Selection.Interior.Color = colour
        except Exception:
            ui.message("Could not set the fill colour")
            return
        ui.message(name + " fill")

    def _clearFill(self):
        focus = api.getFocusObject()
        if not focus or focus.appModule.appName != "excel":
            ui.message("Not in Excel")
            return
        try:
            import win32com.client

            excel = win32com.client.GetActiveObject("Excel.Application")
        except Exception:
            ui.message("Excel is not running")
            return
        try:
            excel.Selection.Interior.Pattern = -4142
        except Exception:
            ui.message("Could not clear the fill colour")
            return
        ui.message("White")

    @script(
        gesture="kb:NVDA+alt+r",
        description="Set the fill colour of the selected Excel cells to red",
    )
    def script_redFill(self, gesture):
        self._setFill(255, "Red")

    @script(
        gesture="kb:NVDA+alt+g",
        description="Set the fill colour of the selected Excel cells to green",
    )
    def script_greenFill(self, gesture):
        self._setFill(65280, "Green")

    @script(
        gesture="kb:NVDA+alt+a",
        description="Set the fill colour of the selected Excel cells to amber",
    )
    def script_amberFill(self, gesture):
        self._setFill(49407, "Amber")

    @script(
        gesture="kb:NVDA+alt+w",
        description="Clear the fill colour of the selected Excel cells, back to white",
    )
    def script_whiteFill(self, gesture):
        self._clearFill()

#!
# -*- coding: utf-8 -*-

"""
╔════════════════════════════════════════════════════════════════════════════════════╗
║                                                                                    ║
║   Copyright (c) 2020-25 https://prrvchr.github.io                                  ║
║                                                                                    ║
║   Permission is hereby granted, free of charge, to any person obtaining            ║
║   a copy of this software and associated documentation files (the "Software"),     ║
║   to deal in the Software without restriction, including without limitation        ║
║   the rights to use, copy, modify, merge, publish, distribute, sublicense,         ║
║   and/or sell copies of the Software, and to permit persons to whom the Software   ║
║   is furnished to do so, subject to the following conditions:                      ║
║                                                                                    ║
║   The above copyright notice and this permission notice shall be included in       ║
║   all copies or substantial portions of the Software.                              ║
║                                                                                    ║
║   THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND,                  ║
║   EXPRESS OR IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES                  ║
║   OF MERCHANTABILITY, FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT.        ║
║   IN NO EVENT SHALL THE AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY             ║
║   CLAIM, DAMAGES OR OTHER LIABILITY, WHETHER IN AN ACTION OF CONTRACT,             ║
║   TORT OR OTHERWISE, ARISING FROM, OUT OF OR IN CONNECTION WITH THE SOFTWARE       ║
║   OR THE USE OR OTHER DEALINGS IN THE SOFTWARE.                                    ║
║                                                                                    ║
╚════════════════════════════════════════════════════════════════════════════════════╝
"""

import uno

from com.sun.star.awt import Point

from com.sun.star.awt.PosSize import POSSIZE

from com.sun.star.util.MeasureUnit import APPFONT

from ...unotool.layout import Layout

from ...unotool import getContainerWindow
from ...unotool import getDesktop
from ...unotool import getDialog
from ...unotool import getDialogPosSize
from ...unotool import getTopWindow
from ...unotool import getWindowPosSize
from ...unotool import setDialogPosition
from ...unotool import setWindowPosSize

from ...configuration import g_identifier


class LogWindow():
    def __init__(self, ctx, parent, handler, listener, name, possize, title, roller, msg, level, maxsize):
        self._ctx = ctx
        self._length = 0
        if parent:
            self._frame = parent
            self._dialog = getDialog(ctx, g_identifier, 'LogDialog', parent=parent)
            window = self._dialog.getPeer()
        else:
            self._frame = getTopWindow(ctx, name)
            self._dialog = None
            window = self._frame.getContainerWindow()
        self._window = getContainerWindow(ctx, window, handler, g_identifier, 'LogWindow')
        if parent:
            setDialogPosition(ctx, self._dialog, parent, possize)
            self._dialog.Title = title
            self._layout = None
        else:
            # XXX: setComponent is needed if we want a StatusIndicator at the bottom
            self._frame.setComponent(self._window, None)
            self._frame.addCloseListener(listener)
            setWindowPosSize(ctx, window, self._window, possize)
            self._layout = Layout(self._window, **self._getLayouts())
            self._window.addWindowListener(self._layout)
            self._frame.setTitle(title)
        self._offset = self._window.convertPointToPixel(Point(0, 20), APPFONT).Y
        self._getLogInfo().Model.Enabled = roller is not None
        self._getClearLog().Model.Enabled = roller is True
        self._getMaxSizeLabel().Model.Enabled = roller is True
        self._getMaxSize().Model.Enabled = roller is True
        self._getMaxSize().Value = maxsize if roller else 0
        self._getLevel().selectItemPos(level, True)
        self.setRestartMsg(msg)
        self._window.setVisible(True)
        window.setVisible(True)

# LogWindow getter methods
    def getLayout(self):
        return self._layout

    def isModal(self):
        return self._dialog is not None

    def getWindowPosSize(self):
        if self.isModal():
            return getDialogPosSize(self._dialog, self._frame)
        return getWindowPosSize(self._frame.getContainerWindow())

    def getLogOptions(self):
        return self._getLevel().getSelectedItemPos(), self._getMaxSize().Value

# LogWindow setter methods
    def execute(self):
        if self.isModal():
            return self._dialog.execute()
        return 0

    def showOptions(self, state):
        control = self._getLogger()
        control.setVisible(False)
        self._setLogPosSize(control, state)
        self._window.Model.Step = state + 1
        control.setVisible(True)
        if self._layout:
            self._layout.updateControl(control)
        self._refreshLog(control, self._length)

    def setRestartMsg(self, msg):
        self._getRestartMsg().Text = msg

    def setLogLevel(self, level):
        self._getLevel().selectItemPos(level, True)

    def initLogger(self, roller, text):
        self._length = 0
        self.enableClearLog(roller is True)
        self.enableLogInfo(roller is not None)
        control = self._getLogger()
        control.Text = text
        self._length = self._refreshLog(control, len(text))

    def updateLogger(self, msg):
        control = self._getLogger()
        selection = uno.createUnoStruct('com.sun.star.awt.Selection', self._length, self._length)
        control.insertText(selection, msg)
        self._length = self._refreshLog(control, len(msg) + self._length)

    def setTitle(self, title):
        if self.isModal():
            self._dialog.Title = title
        else:
            self._frame.setTitle(title)

    def enableLogInfo(self, enabled):
        self._getLogInfo().Model.Enabled = enabled

    def enableClearLog(self, enabled):
        self._getClearLog().Model.Enabled = enabled

    def enableButtons(self, enabled):
        self._getLogInfo().Model.Enabled = enabled
        self._getClearLog().Model.Enabled = enabled
        self._getCloseLog().Model.Enabled = enabled

    def close(self, runnable):
        if self.isModal():
            self._dialog.endDialog(runnable)
        else:
            self._frame.close(True)

    def dispose(self):
        if self._layout:
            self._layout.dispose()
            self._layout = None
        if not self.isModal():
            self._frame.setComponent(None, None)
            self._frame.getContainerWindow().dispose()
            getDesktop(self._ctx).getFrames().remove(self._frame)
            self._frame = None

# LogWindow private methods
    def _getLayouts(self):
        return {'controls': self._getControls(),
                'bottoms': self._getBottoms(),
                'footers': self._getFooters(),
                'lefts': self._getLefts(),
                'links': self._getLinks(),
                'rows': self._getRows()}

    def _getControls(self):
        yield self._getLogger()

    def _getBottoms(self):
        yield self._getCloseLog()

    def _getFooters(self):
        yield self._getRestartMsg()

    def _getLefts(self):
        yield self._getOptionLog()

    def _getLinks(self):
        yield self._getMaxSize(), self._getMaxSizeLabel()
        yield self._getLevel(), self._getLevelLabel()

    def _getRows(self):
        yield self._getMaxSizeLabel(), self._getLevelLabel()

    def _refreshLog(self, control, length):
        selection = uno.createUnoStruct('com.sun.star.awt.Selection', length, length)
        control.setSelection(selection)
        return length

    def _setLogPosSize(self, control, state):
        pos = control.getPosSize()
        gap = self._offset if state else -self._offset
        control.setPosSize(pos.X, pos.Y + gap, pos.Width, pos.Height - gap, POSSIZE)

# LogWindow private control methods
    def _getLogger(self):
        return self._window.getControl('TextField1')

    def _getLogInfo(self):
        return self._window.getControl('CommandButton1')

    def _getClearLog(self):
        return self._window.getControl('CommandButton2')

    def _getOptionLog(self):
        return self._window.getControl('CommandButton3')

    def _getMaxSizeLabel(self):
        return self._window.getControl('Label1')

    def _getMaxSize(self):
        return self._window.getControl('NumericField1')

    def _getLevelLabel(self):
        return self._window.getControl('Label2')

    def _getLevel(self):
        return self._window.getControl('ListBox1')

    def _getRestartMsg(self):
        return self._window.getControl('Label3')

    def _getCloseLog(self):
        return self._window.getControl('CommandButton4')

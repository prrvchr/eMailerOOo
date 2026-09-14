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

from ...unotool.layout import Layout

from ...unotool.indicator import Factory as Indicator

from ...unotool.helper import getContainerWindow
from ...unotool.helper import getTopWindow
from ...unotool.helper import getWindowPosSize
from ...unotool.helper import setWindowPosSize

from ...configuration import g_controllerframe
from ...configuration import g_identifier


class ControllerView():
    def __init__(self, ctx, handler, listener, posize, title):
        self._ctx = ctx
        self._frame = getTopWindow(ctx, g_controllerframe)
        window = self._frame.getContainerWindow()
        self._window = getContainerWindow(ctx, window, handler, g_identifier, 'SpoolerController')
        # XXX: setComponent is needed if we want a StatusIndicator at the bottom
        self._frame.setComponent(self._window, None)
        self._frame.addCloseListener(listener)
        self._layout = Layout(self._window, **self._getLayouts())
        self._indicator = Indicator(self._frame, self._layout)
        setWindowPosSize(ctx, window, self._window, posize)
        self._window.addWindowListener(self._layout)
        self._frame.setTitle(title)
        self._window.setVisible(True)
        window.setVisible(True)

# ControllerView getter methods
    def getWindowPosSize(self):
        return getWindowPosSize(self._frame.getContainerWindow())

    def getWindow(self):
        return self._frame.getContainerWindow()

    def getIndicator(self):
        return self._indicator.createIndicator()

# ControllerView setter methods
    def toFront(self):
        self._frame.getContainerWindow().toFront()

    def resetIndicator(self, indicator):
        self._indicator.resetIndicator(indicator)

    def setVisible(self, enabled):
        self._frame.getContainerWindow().setVisible(enabled)
        self._window.setVisible(enabled)

    def close(self):
        self._frame.close(True)

    def dispose(self):
        if self._indicator:
            self._indicator.dispose()
            self._indicator = None
        if self._layout:
            self._layout.dispose()
            self._layout = None
        if self._frame:
            self._frame.setComponent(None, None)
            self._frame.getContainerWindow().dispose()
            self._frame = None

    def enableButtons(self, enabled):
        self._getToggleButton().Model.Enabled = enabled
        self._getSpoolerButton().Model.Enabled = enabled
        self._getCloseButton().Model.Enabled = enabled

    def enableToggleButon(self, enabled):
        self._getToggleButton().Model.Enabled = enabled

    def setLabelState(self, text):
        self._getLabelState().Text = text

    def setToggleState(self, state, label, text):
        control = self._getToggleButton().Model
        control.State = state
        control.Label = label
        self._getLabelState().Text = text

    def getToggleButton(self):
        return self._getToggleButton().Model.State

# ControllerView private methods
    def _getLayouts(self):
        return {'bottoms': self._getBottoms()}

    def _getBottoms(self):
        yield self._getSpoolerButton()
        yield self._getCloseButton()

# ControllerView private control methods
    def _getLabelState(self):
        return self._window.getControl('Label1')

    def _getToggleButton(self):
        return self._window.getControl('CommandButton1')

    def _getSpoolerButton(self):
        return self._window.getControl('CommandButton2')

    def _getCloseButton(self):
        return self._window.getControl('CommandButton3')

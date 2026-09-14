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

from com.sun.star.awt import Size

from ...unotool.layout import Layout

from ...unotool.sublayout import SubLayout

from ...unotool.indicator import Factory as Indicator

from ...unotool.helper import getContainerWindow
from ...unotool.helper import getTopWindow
from ...unotool.helper import getWindowPosSize
from ...unotool.helper import setWindowPosSize

from ...configuration import g_identifier
from ...configuration import g_spoolerframe


class SpoolerView():
    def __init__(self, ctx, handler, listener, possize, title):
        self._ctx = ctx
        self._frame = getTopWindow(ctx, g_spoolerframe)
        window = self._frame.getContainerWindow()
        self._window = getContainerWindow(ctx, window, handler, g_identifier, 'SpoolerWindow')
        # XXX: setComponent is needed if we want a StatusIndicator at the bottom
        self._frame.setComponent(self._window, None)
        self._frame.addCloseListener(listener)
        self._layout = SubLayout(Layout(self._window, **self._getLayout()))
        self._indicator = Indicator(self._frame, self._layout)
        self._size = Size(self._getGridWindow().Model.Width, self._getGridWindow().Model.Height)
        setWindowPosSize(ctx, window, self._window, possize)
        self._window.addWindowListener(self._layout)
        self._frame.setTitle(title)
        self._window.setVisible(True)
        window.setVisible(True)

# SpoolerView getter methods
    def getWindowPosSize(self):
        return getWindowPosSize(self._frame.getContainerWindow())

    def getFrame(self):
        return self._frame

    def getWindow(self):
        return self._window

    def getGridData(self):
        return self._getGridWindow(), self._size

    def getGridWindow(self):
        return self._getGridWindow()

    def getGridSize(self):
        return self._size()

    def getIndicator(self):
        return self._indicator.createIndicator()

    def getToggleButton(self):
        return self._getToggleButton().Model.State

# SpoolerView setter methods
    def toFront(self):
        self._frame.getContainerWindow().toFront()

    def close(self):
        print("SpoolerView.close()")
        self._frame.close(True)

    def dispose(self):
        print("SpoolerView.dispose()")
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

    def initView(self, layout):
        self._getButtonController().Model.Enabled = True
        self._getButtonClose().Model.Enabled = True
        self._getButtonAdd().Model.Enabled = True
        self._getLabelState().Text = ''
        self._layout.addLayout(layout)
        # Grid should be made visible during initial setup.
        layout.window.setVisible(True)
        # Grid should be show.
        self._window.Model.Step = 2

    def resetIndicator(self, indicator):
        self._indicator.resetIndicator(indicator)

    def enableEmlView(self, enabled):
        self._getButtonEmlView().Model.Enabled = enabled

    def enableToggleButton(self, enabled):
        self._getToggleButton().Model.Enabled = enabled

    def enableButtons(self, selected, sent, link, running):
        self._getButtonEmlView().Model.Enabled = not running and selected
        self._getButtonClientView().Model.Enabled = selected and sent
        self._getButtonWebView().Model.Enabled = selected and sent and link
        self._getButtonResubmit().Model.Enabled = selected
        self._getButtonAdd().Model.Enabled = True
        self._getButtonRemove().Model.Enabled = selected
        self._getButtonController().Model.Enabled = True

    def disableButtons(self):
        self._getButtonEmlView().Model.Enabled = False
        self._getButtonClientView().Model.Enabled = False
        self._getButtonWebView().Model.Enabled = False
        self._getButtonResubmit().Model.Enabled = False
        self._getButtonAdd().Model.Enabled = False
        self._getButtonRemove().Model.Enabled = False
        self._getButtonController().Model.Enabled = False

    def setLabelState(self, text):
        self._getLabelState().Text = text

    def setToggleState(self, state, label, text):
        control = self._getToggleButton().Model
        control.State = state
        control.Label = label
        self._getLabelState().Text = text

# SpoolerView private getter methods
    def _getLayout(self):
        return {'controls': self._getControls(),
                'bottoms': self._getBottoms(),
                'lefts': self._getLefts(),
                'tops': self._getTops()}

    def _getControls(self):
        yield self._getGridWindow()

    def _getBottoms(self):
        yield self._getViewSpooler()
        yield self._getViewMailer()
        yield self._getButtonController()
        yield self._getButtonClose()

    def _getLefts(self):
        yield self._getToggleButton()
        yield self._getLabelState()

    def _getTops(self):
        yield self._getButtonResubmit()
        yield self._getButtonAdd()
        yield self._getButtonRemove()

# SpoolerView private control methods
    def _getLabelState(self):
        return self._window.getControl('Label1')

    def _getButtonEmlView(self):
        return self._window.getControl('CommandButton1')

    def _getButtonClientView(self):
        return self._window.getControl('CommandButton2')

    def _getButtonWebView(self):
        return self._window.getControl('CommandButton3')

    def _getButtonResubmit(self):
        return self._window.getControl('CommandButton4')

    def _getButtonAdd(self):
        return self._window.getControl('CommandButton5')

    def _getButtonRemove(self):
        return self._window.getControl('CommandButton6')

    def _getToggleButton(self):
        return self._window.getControl('CommandButton7')

    def _getViewSpooler(self):
        return self._window.getControl('CommandButton8')

    def _getViewMailer(self):
        return self._window.getControl('CommandButton9')

    def _getButtonController(self):
        return self._window.getControl('CommandButton10')

    def _getButtonClose(self):
        return self._window.getControl('CommandButton11')

    def _getGridWindow(self):
        return self._window.getControl('FrameControl1')

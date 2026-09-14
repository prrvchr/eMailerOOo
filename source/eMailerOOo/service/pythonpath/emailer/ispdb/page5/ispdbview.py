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
import unohelper

from ...runner.progress import Progress

from ...unotool.helper import getContainerWindow

from ...configuration import g_identifier


class IspdbView(unohelper.Base):
    def __init__(self, ctx, handler, parent):
        self._window = getContainerWindow(ctx, parent, handler, g_identifier, 'IspdbPage5')
        self._length = 0

# IspdbView getter methods
    def getWindow(self):
        return self._window

    def getIndicator(self, **kwargs):
        return Progress(self._getProgressBar().Model, self._getProgressText(), **kwargs)

# IspdbView setter methods
    def setLogger(self, text, reset):
        if reset:
            self._initLogger(text)
        else:
            self._updateLogger(text)

    def setPageLabel(self, title):
        self._getStepTitle().Model.Label = title

    def setPageStep(self, step):
        self._window.Model.Step = step

    def updateProgress(self, value):
        self._getProgressBar().Value = value

    def resetProgress(self, value):
        control = self._getProgressBar()
        control.setRange(0, value)
        control.Value = 0

# IspdbView private methods
    def _initLogger(self, text):
        self._length = 0
        control = self._getLogger()
        control.Text = text
        self._length = self._refreshLog(control, len(text))

    def _updateLogger(self, msg):
        control = self._getLogger()
        selection = uno.createUnoStruct('com.sun.star.awt.Selection', self._length, self._length)
        control.insertText(selection, msg)
        self._length = self._refreshLog(control, len(msg) + self._length)

    def _refreshLog(self, control, length):
        selection = uno.createUnoStruct('com.sun.star.awt.Selection', length, length)
        control.setSelection(selection)
        return length

# IspdbView private getter control methods
    def _getStepTitle(self):
        return self._window.getControl('FixedLine1')

    def _getLogger(self):
        return self._window.getControl('TextField1')

    def _getProgressBar(self):
        return self._window.getControl('ProgressBar1')

    def _getProgressText(self):
        return self._window.getControl('Label5')

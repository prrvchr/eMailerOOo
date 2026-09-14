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

import unohelper

from ...runner.progress import Progress

from ...unotool.helper import getContainerWindow

from ...configuration import g_identifier


class IspdbView(unohelper.Base):
    def __init__(self, ctx, handler, parent):
        self._window = getContainerWindow(ctx, parent, handler, g_identifier, 'IspdbPage2')

# IspdbView getter methods
    def getWindow(self):
        return self._window

    def getReplyTo(self):
        return self._getReplyToAddress().Text.strip()

    def useReplyTo(self):
        return bool(self._getEnableReplyTo().State)

    def getIMAP(self):
        return bool(self._getIMAP().State)

    def getIndicator(self):
        return Progress(self._getProgressBar().Model, self._getProgressText(), finish=False)

# IspdbView setter methods
    def initSearch(self, title):
        self._window.Model.Step = 1
        self._getStepTitle().Model.Label = title

    def commitSearch(self, state, imap, reply, auto):
        self._getEnableReplyTo().State = state
        self._getIMAP().State = imap
        self.setReplyToAddress(state, reply)
        self._window.Model.Step = 2 if auto else 0

    def setReplyToAddress(self, state, replyto):
        control = self._getReplyToAddress()
        control.Model.Enabled = bool(state)
        control.Text = replyto

    def updateProgress(self, value, message, style):
        self._getProgressBar().Value = value
        control = self._getProgressText()
        control.Text = message
        control.Model.FontWeight = style

# IspdbView private getter control methods
    def _getStepTitle(self):
        return self._window.getControl('FixedLine1')

    def _getProgressBar(self):
        return self._window.getControl('ProgressBar1')

    def _getProgressText(self):
        return self._window.getControl('Label1')

    def _getEnableReplyTo(self):
        return self._window.getControl('CheckBox1')

    def _getReplyToAddress(self):
        return self._window.getControl('TextField1')

    def _getIMAP(self):
        return self._window.getControl('CheckBox2')

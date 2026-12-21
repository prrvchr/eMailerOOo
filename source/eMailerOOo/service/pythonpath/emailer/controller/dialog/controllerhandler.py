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

from com.sun.star.awt import XContainerWindowEventHandler

from com.sun.star.util import XCloseListener

from ...logger.decorator import log_exception


class ControllerWindowHandler(unohelper.Base,
                              XContainerWindowEventHandler):
    def __init__(self, ctx, manager):
        self._ctx = ctx
        self._manager = manager

    # XContainerWindowEventHandler
    @log_exception(140101, default=False)
    def callHandlerMethod(self, _dialog, event, method):
        handled = False
        if method == 'ToggleSpooler':
            event.Source.Model.Enabled = False
            self._manager.toggleSpooler()
            handled = True
        elif method == 'ShowSpooler':
            self._manager.showSpooler()
            handled = True
        elif method == 'CloseController':
            print("WindowHandler: CloseController")
            self._manager.closeController()
            handled = True
        return handled

    def getSupportedMethodNames(self):
        return ('ToggleSpooler',
                'ShowSpooler',
                'CloseController')


class ControllerCloseListener(unohelper.Base,
                              XCloseListener):
    def __init__(self, ctx, manager):
        self._ctx = ctx
        self._manager = manager

    # XCloseListener
    @log_exception(150101)
    def queryClosing(self, event, ownership):
        self._manager.queryClosing(event.Source, ownership)

    @log_exception(150201)
    def notifyClosing(self, event):
        self._manager.notifyClosing(event.Source)

    def disposing(self, _event):
        self._manager = None

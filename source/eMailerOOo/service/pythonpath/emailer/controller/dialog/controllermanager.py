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

from .controllermodel import ControllerModel

from .controllerview import ControllerView

from .controllerhandler import ControllerCloseListener

from .controllerhandler import ControllerWindowHandler

from ...dbsetup import DBSetup

from ...listener import SpoolerListener

from ...unotool.jobmanager import JobManager

from ...dbinit import getDataSourceUrl

from ...setup.setupcheck import SetupCheck

from ...setup.dialog.setupmanager import SetupManager

from ...spooler.helper import showSpooler

from ...helper import getExtensions

from ...logger.helper import getLogger

from ...jdbcdriver.configuration import g_java
from ...jdbcdriver.configuration import g_script

from ...config.configuration import g_setup

from ...configuration import g_extension
from ...configuration import g_spoolerlog


class ControllerManager(JobManager):
    def __init__(self, ctx, job, dispatch=None, **_kwargs):
        super().__init__(ctx)
        self._job = job
        self._dispatch = dispatch
        self._model = ControllerModel(ctx)
        self._init = True
        self._closing = False
        self._disabled = False
        self._spoolerlistener = None
        self._closelistener = ControllerCloseListener(ctx, self)
        self._view = ControllerView(ctx, ControllerWindowHandler(ctx, self), self._closelistener, *self._model.getViewData())
        self._logger = getLogger(ctx, g_spoolerlog)
        self._java = g_extension, g_java, g_script
        self._extensions = getExtensions()
        self._check = SetupCheck(ctx, self.notify, database=getDataSourceUrl(ctx), java=self._java, python=True, extensions=self._extensions)
        self._check.start()

    def notify(self, state):
        if not state.runnable:
            database = DBSetup(self._ctx)
            parent = self._view.getWindow()
            setup = SetupManager(self._ctx, self._job, database=database, java=self._java, python=True, extensions=self._extensions, parent=parent, name=g_setup, state=state)
            if not setup.isRunnable():
                setup.dispose()
                self._closing = True
                self._close()
                return
            setup.dispose()
        if not self._closing:
            self._spoolerlistener = SpoolerListener(self)
            self._model.initSpooler(self._spoolerlistener)
            self._view.setToggleState(*self._model.initToggleState())
            self._view.enableButtons(True)
            if self._model.isSpoolerRunning() and not self._model.hasIndicator():
                self._model.addSpoolerIndicator(self._view.getIndicator())

# XCloseListener
    def queryClosing(self, _source, ownership):
        print("ControllerManager.queryClosing() ownership: %s" % ownership)
        self._shutDown()
        self._dispose()

    def notifyClosing(self, source):
        print("ControllerManager.notifyClosing() *******************************************")
        source.removeCloseListener(self._closelistener)
        self._view.dispose()

# ManagerJob methods
    def wakeUp(self):
        self._view.toFront()

    def terminate(self, _desktop):
        print("ControllerManager.terminate()")
        self._shutDown()
        self._close()

# XMailSpoolerListener
    def spoolerToggleState(self, spooler, _success):
        if self._closing:
            return
        if spooler.isRunning():
            if not self._model.hasIndicator():
                self._model.addSpoolerIndicator(self._view.getIndicator())
            self._view.setToggleState(*self._model.getToggleState(1))
        else:
            self._view.setToggleState(*self._model.getToggleState(0))
            if self._model.hasIndicator():
                self._view.resetIndicator(self._model.getIndicator())

    def toggleSpooler(self):
        if self._closing:
            return
        if self._model.getSpooler().isRunning():
            self._view.setLabelState(self._model.getLabelState(2))
            self._model.stopSpooler()
        else:
            self._model.startSpooler(self._view.getIndicator())
        self._view.enableToggleButon(True)

    def showSpooler(self):
        showSpooler(self._ctx)

    def closeController(self):
        self._shutDown()
        self._close()

    def _shutDown(self):
        if self._closing:
            return
        self._closing = True
        self._view.enableButtons(False)

    def _close(self):
        self._view.close()

    def _dispose(self):
        self._model.saveWindowPosSize(self._view.getWindowPosSize())
        self._model.disposeSpooler(self._spoolerlistener)
        if self._job:
            self._job.removeManager()
            self._job = None

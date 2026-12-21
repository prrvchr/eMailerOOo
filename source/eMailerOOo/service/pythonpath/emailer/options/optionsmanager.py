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

from com.sun.star.logging.LogLevel import INFO

from .optionsmodel import OptionsModel

from .optionsview import OptionsView

from .optionshandler import OptionsListener

from .logger.logmanager import LogManager

from .setup.setuphandler import SetupHandler

from .setup.setupmanager import SetupManager

from ..config.restart import Restart

from ..listener import DispatchListener

from ..setup.setupcheck import SetupCheck

from ..setup.setupjob import SetupJob

from ..setup.setupstate import SetupState

from ..controller.helper import showController

from ..editor.helper import showEditor

from ..ispdb.helper import showIspDB

from ..unotool.helper import getDesktop

from ..setup.helper import getRequirementsUrl
from ..setup.helper import showSetup

from ..setup.task.helper import validateRequirements

from ..spooler.helper import showSpooler

from ..helper import getExtensions

from ..jdbcdriver.configuration import g_agent
from ..jdbcdriver.configuration import g_java
from ..jdbcdriver.configuration import g_protocol
from ..jdbcdriver.configuration import g_script
from ..jdbcdriver.configuration import g_service

from ..configuration import g_extension


class OptionsManager():
    def __init__(self, ctx, window, logger):
        self._ctx = ctx
        self._checker = None
        self._disposed = False
        self._state = None
        self._java = g_extension, g_java, g_script
        self._agent = g_service, g_protocol, g_agent
        self._logger = logger
        self._model = OptionsModel(ctx)
        self._view = OptionsView(ctx, window, self._model.getClients())
        self._restart = Restart(self.onRestartChanged)
        self._logmanager = LogManager(ctx, self._view.getFrame(), self._restart)
        self._setup = SetupManager(ctx, self._view.getSetup(), SetupHandler(self), self._model.getConfig())
        self._listener = OptionsListener(self)
        window.addEventListener(self._listener)
        SetupJob.addObserver(self.onSetupClosed)
        self._view.getLayout().addLayout(self._logmanager.getLayout()).addLayout(self._setup.getLayout())
        self._loadView(self.init)
        self._logger.logr(INFO, 20101)

# OptionsManager callback methods
    def init(self, state):
        self._checker = None
        if self._disposed:
            return
        self._state = state
        self._logmanager.init()
        self._setup.init()
        self._view.initView(*self._model.getInitData(state, self._restart.needed))
        self._logmanager.loadSetting()
        self._logger.logr(INFO, 20201)

    def refresh(self, state):
        self._checker = None
        if self._disposed:
            return
        self._state = state
        self._view.refreshView(*self._model.getRefreshData(state, self._restart.needed))

    def onRestartChanged(self, needed: bool):
        if self._disposed or self._state is None:
            return
        self._view.refreshView(*self._model.getRefreshData(self._state, needed))

    def onSetupClosed(self, state=None):
        if self._disposed:
            return
        if state:
            self.refresh(state)
        else:
            self._loadView(self.refresh)

    def dispatchFinished(self, notification):
        if self._disposed:
            return
        if notification.Result:
            self.refresh(SetupState(*notification.Result))
        else:
            self._loadView(self.refresh)

    def dispose(self, window):
        if self._disposed:
            return
        self._disposed = True
        self._restart.dispose()
        SetupJob.removeObserver(self.onSetupClosed)
        self._logmanager.dispose()
        self._setup.dispose()
        self._view.dispose()
        window.removeEventListener(self._listener)

# OptionsManager setter methods
    def changeTimeout(self, timeout):
        self._model.setTimeout(timeout)

    def showIspdb(self):
        showIspDB(self._ctx, Parent=self._view.getWindow())

    def showSpooler(self):
        showSpooler(self._ctx, Dispatch=DispatchListener(self))

    def showController(self):
        showController(self._ctx, Dispatch=DispatchListener(self))

    def showDataBase(self):
        url = self._model.getDataSourceUrl()
        getDesktop(self._ctx).loadComponentFromURL(url, '_default', 0, ())

    def showSetup(self):
        mode = self._setup.getSetupMode()
        showSetup(self._ctx, Dispatch=DispatchListener(self), Mode=mode)

    def showEditor(self):
        showEditor(self._ctx, validator=validateRequirements, Parent=self._view.getWindow(), Url=getRequirementsUrl(self._ctx))

# OptionsManager methods called by OptionsHandler
    def loadSetting(self):
        self._restart.reset()
        self._loadView(self.init)

    def saveSetting(self):
        if self._checker:
            self._checker.cancel()
        changed = self._setup.saveSetting()
        changed |= self._model.saveSetting(*self._view.getData())
        changed |= self._logmanager.saveSetting()
        self._restart.commit()
        self._logger.logr(INFO, 20301 + int(changed))

# OptionsManager private methods
    def _loadView(self, callback):
        if self._disposed:
            return
        mode = self._setup.getSetupMode()
        database = self._model.getDataSourceUrl()
        self._checker = SetupCheck(self._ctx, callback, database=database, java=self._java, agent=self._agent, python=True, extensions=getExtensions(), mode=mode)
        self._checker.start()

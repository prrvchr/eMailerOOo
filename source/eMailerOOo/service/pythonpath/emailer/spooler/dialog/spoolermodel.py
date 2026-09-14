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

from com.sun.star.awt import Rectangle

from com.sun.star.frame.DispatchResultState import SUCCESS

from com.sun.star.view.SelectionType import MULTI

from ...grid.gridmanager import GridManager

from ...logger.helper import getLoggerUrl

from ...unotool.helper import executeDesktopDispatch
from ...unotool.helper import getConfiguration
from ...unotool.helper import getFileContent
from ...unotool.helper import getPathSettings
from ...unotool.helper import getResourceLocation
from ...unotool.helper import getSimpleFile
from ...unotool.helper import getStringResource
from ...unotool.helper import saveWindowPosSize

from ...listener import DispatchListener

from ...helper import getMailSpooler

from ...dbtool.helper import getValueFromResult

from ...oauth20.oauth2tool import setParametersArguments

from ...config.configuration import g_dialog

from ...configuration import g_identifier

from string import Template


class SpoolerModel():
    def __init__(self, ctx):
        self._ctx = ctx
        self._closing = False
        self._diposed = False
        self._spooler = None
        self._rowset = None
        self._grid = None
        self._status = 1
        self._indicator = None
        self._path = getPathSettings(ctx).Work
        self._identifiers = ('JobId', )
        self._url = getResourceLocation(ctx, g_identifier, 'img')
        self._config = getConfiguration(ctx, g_identifier, True)
        self._resolver = getStringResource(ctx, g_identifier, g_dialog, 'SpoolerWindow')
        self._resources = {'Title':       'SpoolerWindow.Title',                    # noqa
                           'Button':      'SpoolerWindow.CommandButton7.Label.%s',  # noqa
                           'Label':       'SpoolerWindow.Label1.Label.%s',          # noqa
                           'GridColumns': 'SpoolerWindow.Grid1.Column.%s'}

    @property
    def Path(self):
        return self._path

    @Path.setter
    def Path(self, path):
        self._path = path

    def close(self):
        self._closing = True

# XDispatchResultListener
    def dispatchFinished(self, notification):
        if notification.State == SUCCESS:
            self._path = notification.Result

# SpoolerModel getter methods
    def getSpooler(self):
        return self._spooler

    def getLabelState(self, state):
        return self._getLabelState(state)

    def initToggleState(self):
        state = int(self._spooler.isRunning())
        return state, self._getToggleState(state), self._getLabelState(state)

    def getToggleState(self, state):
        return state, self._getToggleState(state), self._getLabelState(state)

    def hasGridSelectedRows(self):
        return self._grid.hasSelectedRows()

    def getGridSelectedRows(self):
        return self._grid.getSelectedRows()

    def getSelectedColumn(self, column):
        return self._grid.getSelectedColumn(column)

    def resubmitJobs(self, identifier):
        if self._grid.hasSelectedRows():
            jobs = self._grid.getSelectedIdentifiers(identifier)
            self._spooler.resubmitJobs(jobs)

    def isDisposed(self):
        return self._diposed

    def getViewData(self):
        return self._getWindowPosSize(), self._getDialogTitle()

    def getDialogTitle(self):
        return self._getDialogTitle()

    def setIndicator(self, indicator):
        self._indicator = indicator

    def hasIndicator(self):
        return self._indicator is not None

    def getRowClientInfo(self, selected):
        sent = link = running = False
        if selected:
            sent = self.getSelectedColumn('State') == 1
            if sent:
                sender = self.getSelectedColumn('Sender')
                client = self._config.getByName('Senders').getByName(sender).getByName('Client')
                if client:
                    link = self._config.getByName('Urls').hasByName(client)
            if self._spooler:
                running = self._spooler.isRunning()
        return selected, sent, link, running

    def getLogContent(self, name):
        url, roller = getLoggerUrl(self._ctx, name)
        if roller is not None:
            return getFileContent(getSimpleFile(self._ctx), url)
        return ''

    def clearLog(self, name):
        url, roller = getLoggerUrl(self._ctx, name)
        if url and roller:
            sf = getSimpleFile(self._ctx)
            if sf.exists(url):
                sf.kill(url)

    def hasDispatch(self):
        return not self._dispatch.isSet() or self._status != 1

    def isSenderStarted(self):
        return self._status == 2

    def endDispatch(self):
        self._dispatch.set()

    def getSelectedJobs(self):
        return self._grid.getSelectedIdentifiers('JobId')

    def startDispatch(self, frame, listener):
        self._dispatch.clear()
        job = self._grid.getSelectedIdentifier('JobId')
        kwargs = {'JobIds': (job, ), 'Frame': frame}
        executeDesktopDispatch(self._ctx, 'emailer:GetMail', listener, **kwargs)

    def getSenderClient(self, sender):
        client = None
        senders = self._config.getByName('Senders')
        if senders.hasByName(sender):
            client = senders.getByName(sender).getByName('Client')
        return client

    def getUrlCommand(self, client, arguments):
        cmd = None
        opt = ''
        urls = self._config.getByName('Urls')
        if urls.hasByName(client):
            url = urls.getByName(client)
            cmd, opt = self._getCommand(url, arguments)
        return cmd, opt

    def getClientCommand(self, arguments):
        cmd = None
        opt = ''
        name = self._config.getByName('Client')
        clients = self._config.getByName('Clients')
        if name and clients.hasByName(name):
            client = clients.getByName(name)
            cmd, opt = self._getCommand(client, arguments)
        return cmd, opt

    def getCommandArguments(self):
        sender = self.getSelectedColumn('Sender')
        threadid = self.getSelectedColumn('ThreadId')
        foreignid = self.getSelectedColumn('ForeignId')
        messageid = self.getSelectedColumn('MessageId')
        return {'Sender': sender, 'ThreadId': threadid, 'ForeignId': foreignid, 'MessageId': messageid}

    def _getCommand(self, client, arguments):
        cmd = None
        opt = ''
        parameters = client.getByName('Parameters')
        setParametersArguments(parameters, arguments)
        command = client.getByName('Command')
        if command:
            cmd = Template(command[0]).safe_substitute(arguments)
            option = ' '.join(command[1:]) if len(command) > 1 else ''
            if option:
                opt = Template(option).safe_substitute(arguments)
        return cmd, opt

# SpoolerModel setter methods
    def initSpooler(self, row, spooler):
        self._spooler = getMailSpooler(self._ctx)
        self._spooler.addContentListener(row)
        self._spooler.addSpoolerListener(spooler)

    def startSpooler(self, indicator):
        self._indicator = indicator
        self._spooler.start(indicator)

    def stopSpooler(self):
        self._spooler.stop()

    def getIndicator(self):
        indicator = self._indicator
        self._indicator = None
        return indicator

    def isSpoolerRunning(self):
        return self._spooler.isRunning()

    def addSpoolerIndicator(self, indicator):
        if self._spooler:
            self._indicator = indicator
            self._spooler.addStatusIndicator(indicator)

    def isGridInitialized(self):
        return self._grid is not None

    def initGrid(self, rowset, listener, window, size):
        self._rowset = rowset
        resources = (self._resolver, self._resources.get('GridColumns'))
        self._grid = GridManager(self._ctx, self._url, window, size, 'Spooler/Grid/', MULTI, resources)
        self._grid.addSelectionListener(listener)
        return self._grid.getLayout()

    def getGrid(self):
        return self._grid

    def setGridData(self, rowset):
        self._grid.setDataModel(rowset, self._identifiers)

    def deselectAllRows(self):
        self._grid.deselectAllRows()

    def addDocument(self):
        listener = DispatchListener(self)
        kwargs = {'Path': self._path}
        executeDesktopDispatch(self._ctx, 'emailer:ShowMailer', listener, **kwargs)

    def save(self, possize):
        saveWindowPosSize(self._config, possize, 'Spooler')
        self._grid.saveColumnSettings()

    def disposeSpooler(self, row, spooler):
        if self._spooler:
            if row:
                self._spooler.removeContentListener(row)
            if spooler:
                self._spooler.removeSpoolerListener(spooler)
            if self._indicator:
                self._spooler.removeStatusIndicator(self._indicator)
            self._spooler.dispose()
        self._spooler = None
        self._indicator = None

    def dispose(self):
        self._diposed = True
        if self._grid:
            self._grid.dispose()
        self._grid = None
        if self._spooler:
            self._spooler.dispose()
        self._spooler = None

    def removeRows(self, rows):
        jobs = self._getRowsJobs(rows)
        self._spooler.removeJobs(jobs)

# SpoolerModel private getter methods
    def _getWindowPosSize(self):
        return Rectangle(*self._config.getByHierarchicalName('Spooler/PosSize'))

    def _getRowsJobs(self, rows):
        jobs = []
        i = self._rowset.findColumn('JobId')
        for row in rows:
            self._rowset.absolute(row + 1)
            jobs.append(getValueFromResult(self._rowset, i))
        return tuple(jobs)

    def _getQueryTable(self):
        return self._config.getByHierarchicalName('Spooler/Table')

# SpoolerModel private setter methods
    def _initSpooler(self, sender, window, listener1, listener2, start):
        self._rowset = self._spooler.getContent()
        resources = (self._resolver, self._resources.get('GridColumns'))
        self._grid = GridManager(self._ctx, self._url, window, 'Spooler', MULTI, resources)
        self._grid.addSelectionListener(listener1)
        self._spooler.addContentListener(listener2)
        if start:
            sender.start()

    def _getDialogTitle(self):
        resource = self._resources.get('Title')
        return self._resolver.resolveString(resource)

    def _getLabelState(self, state):
        resource = self._resources.get('Label') % state
        return self._resolver.resolveString(resource)

    def _getToggleState(self, state):
        resource = self._resources.get('Button') % state
        return self._resolver.resolveString(resource)

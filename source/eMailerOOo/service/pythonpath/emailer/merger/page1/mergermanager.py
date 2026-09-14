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

from com.sun.star.awt.MessageBoxType import WARNINGBOX
from com.sun.star.awt import XCallback

from com.sun.star.lang import XComponent

from com.sun.star.ui.dialogs import XWizardPage

from com.sun.star.ui.dialogs.ExecutableDialogResults import OK

from .mergerview import MergerView
from .mergerhandler import WindowHandler

from ...runner.worker import Worker

from ...unotool.transferable import Factory as Transferable

from ...unotool.helper import createMessageBox
from ...unotool.helper import executeDispatch
from ...unotool.helper import getArgumentSet
from ...unotool.helper import getStringResource
from ...unotool.helper import getSystemClipboard

from ...config.configuration import g_dialog

from ...configuration import g_identifier

import traceback


class MergerManager(unohelper.Base,
                    XWizardPage,
                    XComponent,
                    XCallback):
    def __init__(self, ctx, wizard, model, pageid, parent):
        self._ctx = ctx
        self._wizard = wizard
        self._model = model
        self._pageid = pageid
        self._listeners = []
        self._disabled = False
        addressbooks = self._model.getAvailableAddressBooks()
        self._resolver = getStringResource(ctx, g_identifier, g_dialog, 'MergerPage1')
        self._view = MergerView(ctx, WindowHandler(self), parent, addressbooks, *self._model.getStepData(self._resolver, 3))
        addressbook = self._model.getDefaultAddressBook()
        print("MergerManager.__init__() addressbook: %s" % addressbook)
        if addressbook in addressbooks:
            self._view.setPageStep(*self._model.getStepData(self._resolver, 1))
            # FIXME: We must disable the "ChangeAddressBook"
            # FIXME: handler otherwise it activates twice
            self._disableHandler()
            self._view.selectAddressBook(addressbook)
        else:
            self._view.enableAddressBook(True)

    # FIXME: One shot disabler handler
    def isHandlerEnabled(self):
        enabled = True
        if self._disabled:
            self._disabled = enabled = False
        return enabled

    def _disableHandler(self):
        self._disabled = True

# XComponent
    def dispose(self):
        event = uno.createUnoStruct('com.sun.star.lang.EventObject', self)
        for listener in self._listeners:
            listener.disposing(event)
        self._view.dispose()

    def addEventListener(self, listener):
        if listener not in self._listeners:
            self._listeners.append(listener)

    def removeEventListener(self, listener):
        if listener in self._listeners:
            self._listeners.remove(listener)

# XWizardPage
    @property
    def PageId(self):
        return self._pageid

    @property
    def Window(self):
        return self._view.getWindow()

    def activatePage(self):
        pass

    def commitPage(self, _reason):
        try:
            Worker(self._ctx, None, self._model.commitPage1()).start()
            return True
        except Exception:
            print("MergerManager.commitPage() ERROR: %s" % traceback.format_exc())

    def canAdvance(self):
        return self._view.hasEmail() and self._view.hasIdentifier()

    def getLayout(self):
        return self._view.getLayout()

# XCallback
    def notify(self, data):
        self._notify(**getArgumentSet(data))

# MergerManager setter methods
    # Methods called by MergerHandler
    def changeAddressBook(self, addressbook):
        if self._model.isAddressBookNotLoaded(addressbook):
            self._view.enablePage(False)
            self._view.enableButton(False)
            self._view.setPageStep(*self._model.getStepData(self._resolver, 1))
            message = self._model.getProgressMessage(self._resolver, 0)
            self._view.updateProgress(0, message)
            parent = self._view.getWindow().getPeer()
            self._model.setAddressBook(self._resolver, parent, addressbook, self)

    def newAddressBook(self):
        executeDispatch(self._ctx, '.uno:AutoPilotAddressDataSource')
        # Update the list of AddressBooks and keep the selection if possible
        addressbook = self._view.getAddressBook()
        addressbooks = self._model.getAvailableAddressBooks()
        self._view.initAddressBook(addressbooks)
        if addressbook in addressbooks:
            # FIXME: We must disable the "ChangeAddressBook"
            # FIXME: handler otherwise it activates twice
            self._disableHandler()
            self._view.selectAddressBook(addressbook)

    # Table setter methods
    def changeAddressBookTable(self, table):
        columns = self._model.setAddressBookTable(table)
        # FIXME: We must disable the "ChangeAddressBookColumn"
        # FIXME: handler otherwise it activates twice
        self._disableHandler()
        # self._view.updateAddQuery()
        self._view.initColumns(columns)

    # Column setter methods
    def changeAddressBookColumn(self, _column):
        enabled = False
        subquery = self._view.getSubQuery()
        if subquery is not None:
            enabled = self._model.isSimilar() or subquery.Second == self._view.getTable()
        self._view.updateAddEmail(enabled)
        self._view.updateAddIdentifier(enabled)

    # Query setter methods
    def editQuery(self, query, subquery, exist):
        table = self._view.getTable()
        worker = Worker(self._ctx, self.onSetQuery, self._model.getSetQuerySteps(), query, subquery, exist, table)
        worker.start()
        # self._model.setQuery(query, subquery, exist, table, self.setQuery)

    def onSetQuery(self, success, identifiers, emails, exist, table, enabled):
        if self._model.isClosing() or not success:
            return
        if self._view.getTable() != table:
            # FIXME: We must disable the "ChangeAddressBookTable"
            # FIXME: handler otherwise it activates twice
            self._disableHandler()
            self._view.setTable(table)
        self._view.enableAddQuery(enabled)
        self._view.enableRemoveQuery(exist)
        self._view.setEmail(emails)
        self._view.setIdentifier(identifiers)
        self._view.updateAddEmail(exist)
        self._view.updateAddIdentifier(exist)
        self._view.enableRemoveEmail(False)
        self._wizard.updateTravelUI()

    def enterQuery(self, query):
        if self._view.isTableSelected() and self._model.isQueryValid(query):
            self._addQuery(query)
            # self._wizard.updateTravelUI()

    def addQuery(self):
        query = self._view.getQuery()
        self._addQuery(query)
        # self._wizard.updateTravelUI()

    def removeQuery(self):
        query, subquery = self._view.getQueries()
        self._model.removeQuery(query, subquery)
        self._view.removeQuery(query)
        self._wizard.updateTravelUI()

    # Query private setter methods
    def _addQuery(self, query):
        table = self._view.getTable()
        subquery = self._model.addQuery(query, table)
        self._view.addQuery(query, subquery)
        self._view.enableRemoveQuery(False)
        self._view.setQuery(query)

    # Email column setter methods
    def changeEmail(self, imax, position):
        self._view.enableRemoveEmail(position != -1)
        self._view.enableUpEmail(position > 0)
        self._view.enableDownEmail(-1 < position < imax)

    def addEmail(self):
        self._view.enableAddEmail(False)
        self._view.disableEmailButton()
        email = self._view.getColumn()
        emails = self._model.addEmail(email)
        self._view.setEmail(emails)
        self._wizard.updateTravelUI()

    def removeEmail(self):
        # FIXME: If we remove an Email column to make sure there is
        # FIXME: no orphan filter, we need to remove all filters
        query = self._view.getQuery()
        count = self._model.getFilterCount()
        if count > 1 and self._cancelAction(query):
            return
        self._view.enableAddEmail(False)
        self._view.disableEmailButton()
        email = self._view.getEmail()
        emails = self._model.removeEmail(email, count > 1)
        enabled = self._canAddColumn()
        self._view.setEmail(emails)
        self._view.updateAddEmail(enabled)
        self._wizard.updateTravelUI()

    def upEmail(self):
        self._view.disableEmailButton()
        email = self._view.getEmail()
        position = self._view.getEmailPosition() - 1
        emails = self._model.moveEmail(email, position)
        self._view.setEmail(emails, position)

    def downEmail(self):
        self._view.disableEmailButton()
        email = self._view.getEmail()
        position = self._view.getEmailPosition() + 1
        emails = self._model.moveEmail(email, position)
        self._view.setEmail(emails, position)

    # Identifier column setter methods
    def changeIdentifier(self, imax, position):
        self._view.enableRemoveIdentifier(position != -1)
        self._view.enableUpIdentifier(position > 0)
        self._view.enableDownIdentifier(-1 < position < imax)

    def addIdentifier(self):
        count = self._model.getFilterCount()
        if count > 1 and self._cancelAction():
            return
        self._view.enableAddIdentifier(False)
        self._view.disableIdentifierButton()
        identifier = self._view.getColumn()
        first = self._view.getIdentifierCount() == 0
        identifiers = self._model.addIdentifier(identifier, first or count > 0)
        self._view.setIdentifier(identifiers)
        self._wizard.updateTravelUI()

    def removeIdentifier(self):
        count = self._model.getFilterCount()
        last = self._view.getIdentifierCount() == 1
        if (count > 1 or last) and self._cancelAction():
            return
        self._view.enableAddIdentifier(False)
        self._view.disableIdentifierButton()
        identifier = self._view.getIdentifier()
        identifiers = self._model.removeIdentifier(identifier, count > 0)
        enabled = self._canAddColumn()
        self._view.setIdentifier(identifiers)
        self._view.updateAddIdentifier(enabled)
        self._wizard.updateTravelUI()

    def upIdentifier(self):
        count = self._model.getFilterCount()
        if count > 1 and self._cancelAction():
            return
        self._view.disableIdentifierButton()
        identifier = self._view.getIdentifier()
        position = self._view.getIdentifierPosition() - 1
        identifiers = self._model.moveIdentifier(identifier, count > 0, position)
        self._view.setIdentifier(identifiers, position)
        self._wizard.updateTravelUI()

    def downIdentifier(self):
        count = self._model.getFilterCount()
        if count > 1 and self._cancelAction():
            return
        self._view.disableIdentifierButton()
        identifier = self._view.getIdentifier()
        position = self._view.getIdentifierPosition() + 1
        identifiers = self._model.moveIdentifier(identifier, count > 0, position)
        self._view.setIdentifier(identifiers, position)
        self._wizard.updateTravelUI()

    def copy(self):
        transferable = Transferable(self._ctx).getByString(self._view.getErrorMessage())
        getSystemClipboard(self._ctx).setContents(transferable, None)

    def _cancelAction(self):
        query = self._view.getQuery()
        message, title = self._model.getMessageBoxData(query)
        dialog = createMessageBox(self._ctx, title, message, WARNINGBOX)
        status = dialog.execute()
        dialog.dispose()
        return status != OK

    def _canAddColumn(self):
        return self._model.isSimilar() or self._isSameTable()

    def _isSameTable(self):
        subquery = self._view.getSubQuery()
        if subquery is not None:
            return self._view.getTable() == subquery.Second
        return False

    def _notify(self, call, **kwargs):
        if call == 'progress':
            self._notifyProgress(**kwargs)
        elif call == 'result':
            self._notifyResult(**kwargs)

    def _notifyProgress(self, value):
        message = self._model.getProgressMessage(self._resolver, value)
        self._view.updateProgress(value, message)

    def _notifyResult(self, step, title, message, label, tables, queries):
        if step == 2:
            self._view.setErrorMessage(message)
        elif step == 3:
            self._view.enablePage(True)
            self._view.setColumnLabel(label)
            self._view.initTables(tables)
            self._view.initQuery(queries)
            if not queries and tables:
                # FIXME: We must disable the "ChangeAddressBookTable"
                # FIXME: handler otherwise it activates twice
                self._disableHandler()
                self._view.setDefaultTable()
        self._view.setPageStep(step, title)
        self._wizard.updateTravelUI()

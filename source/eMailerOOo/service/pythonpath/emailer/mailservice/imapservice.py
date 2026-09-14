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

from com.sun.star.io import ConnectException

from com.sun.star.logging.LogLevel import INFO
from com.sun.star.logging.LogLevel import SEVERE

from com.sun.star.mail.MailServiceType import IMAP

from com.sun.star.auth import AuthenticationFailedException

from com.sun.star.lang import IllegalArgumentException
from com.sun.star.lang import EventObject

from com.sun.star.io import AlreadyConnectedException
from com.sun.star.io import NotConnectedException

from com.sun.star.mail import MailException
from com.sun.star.mail import XImapService  # noqa

from .helper import getHttpProvider
from .helper import getHttpServer
from .helper import getHttpRequest
from .helper import getOAuth2TokenWithParameters
from .helper import executeHttpRequest

from ..oauth20.oauth2tool import getRequest

from ..unotool.helper import getConfiguration
from ..unotool.helper import getExceptionMessage
from ..unotool.helper import hasInterface

from ..configuration import g_identifier

from imapclient import IMAPClient
from imapclient.imapclient import SENT
from imapclient.exceptions import IMAPClientError

from email.base64mime import body_encode as encode_base64


class ImapService(unohelper.Base,
                  XImapService):
    def __init__(self, ctx, logger, providers, debug):
        self._cls = 'ImapService'
        self._ctx = ctx
        if debug:
            logger.logr(INFO, 50101)
        self._providers = providers
        self._listeners = []
        self._supportedconnection = ('Insecure', 'SSL', 'TLS')
        self._supportedauthentication = ('None', 'Login', 'OAuth2')
        self._supportedmechanism = ('OAUTHBEARER', 'XOAUTH2')
        self._mechanism = 'AUTH='
        self._server = None
        self._context = None
        self._tokens = None
        self._provider = None
        self._url = ''
        self._logger = logger
        self._debug = debug
        if debug:
            logger.logr(INFO, 50102)

# XMailService interface implementation
    def addConnectionListener(self, listener):
        self._listeners.append(listener)

    def removeConnectionListener(self, listener):
        if listener in self._listeners:
            self._listeners.remove(listener)

    def getSupportedConnectionTypes(self):
        return self._supportedconnection

    def getSupportedAuthenticationTypes(self):
        return self._supportedauthentication

    def getCurrentConnectionContext(self):
        if self._server is None:
            raise NotConnectedException()
        return self._context

    def connect(self, context, authenticator):
        if self._debug:
            self._logger.logr(INFO, 50201)
        if self.isConnected():
            raise AlreadyConnectedException()
        if not hasInterface(context, 'com.sun.star.uno.XCurrentContext'):
            raise IllegalArgumentException()
        if not hasInterface(authenticator, 'com.sun.star.mail.XAuthenticator'):
            raise IllegalArgumentException()
        self._server = self._getServer(context, authenticator)
        self._context = context
        notify = EventObject(self)
        for listener in self._listeners:
            listener.connected(notify)
        if self._debug:
            self._logger.logr(INFO, 50202)

    def disconnect(self):
        if self.isConnected():
            if self._debug:
                self._logger.logr(INFO, 51001)
            if self._isImapServer():
                self._server.logout()
            self._server = None
            self._context = None
            notify = EventObject(self)
            for listener in self._listeners:
                listener.disconnected(notify)
            if self._debug:
                self._logger.logr(INFO, 51002)

    def isConnected(self):
        return self._server is not None

    def getSentFolder(self):
        if self._server is None:
            raise NotConnectedException()
        return self._getImapSentFolder() if self._isImapServer() else self._getApiSentFolder()

    def hasFolder(self, folder):
        if self._server is None:
            raise NotConnectedException()
        return self._hasImapFolder(folder) if self._isImapServer() else self._hasApiFolder(folder)

    def uploadMessage(self, folder, message):
        if self._server is None:
            raise NotConnectedException()
        if self._isImapServer():
            self._uploadImapMessage(folder, message)
        else:
            self._uploadHttpMessage(folder, message)

# Private methods implementation
    def _getServer(self, context, authenticator):
        host = context.getValueByName('ServerName')
        user = authenticator.getUserName()
        provider, url = getHttpProvider(self._providers, context.getValueByName('Provider'))
        if provider:
            server = self._getHttpServer(provider, url, host, user)
        else:
            server = self._getImapServer(context, host, user, authenticator.getPassword())
        return server

    def _isImapServer(self):
        return self._provider is None

    def _getHttpServer(self, provider, url, host, user):
        self._provider = provider
        server = getHttpServer(self._ctx, url, host, user)
        if server is None:
            if self._debug:
                self._logger.logr(SEVERE, 50301, user)
            msg = self._logger.resolveString(50301, user)
            raise AuthenticationFailedException(msg, self)
        return server

    def _getImapServer(self, context, host, user, password):
        self._provider = None
        port = context.getValueByName('Port')
        timeout = context.getValueByName('Timeout')
        connection = context.getValueByName('ConnectionType')
        if self._debug:
            self._logger.logr(INFO, 50401, connection)
        try:
            if connection.upper() == 'SSL':
                if self._debug:
                    self._logger.logr(INFO, 50402, timeout)
                server = IMAPClient(host, port=port, ssl=True, timeout=timeout)
            else:
                if self._debug:
                    self._logger.logr(INFO, 50403, timeout)
                server = IMAPClient(host, port=port, ssl=False, timeout=timeout)
        except IMAPClientError as e:
            error = getExceptionMessage(e)
            if self._debug:
                self._logger.logr(SEVERE, 50404, error)
            msg = self._logger.resolveString(50404, error)
            raise ConnectException(msg, self)
        if self._debug:
            self._logger.logr(INFO, 50405, host, port)
        if connection.upper() == 'TLS':
            self._doStartTls(server)
        self._doAuthentication(context, server, host, port, user, password)
        return server

    def _doStartTls(self, server):
        if self._debug:
            self._logger.logr(INFO, 50501)
        try:
            server.starttls()
        except IMAPClientError as e:
            error = getExceptionMessage(e)
            if self._debug:
                self._logger.logr(SEVERE, 50502, error)
            msg = self._logger.resolveString(50502, error)
            raise ConnectException(msg, self)
        if self._debug:
            self._logger.logr(INFO, 50503)

    def _doAuthentication(self, context, server, host, port, user, password):
        authentication = context.getValueByName('AuthenticationType')
        if authentication is None:
            if user:
                self._doLogin(server, user, password, 'Login')
        elif authentication.upper() == 'LOGIN':
            self._doLogin(server, user, password, authentication)
        elif authentication.upper() == 'OAUTH2':
            self._doOAuth2(server, host, port, user, authentication)

    def _doLogin(self, server, user, password, authentication):
        if self._debug:
            self._logger.logr(INFO, 50601, authentication)
        try:
            code = server.login(user, password)
        except IMAPClientError as e:
            pwd = '*' * len(password)
            error = getExceptionMessage(e)
            if self._debug:
                self._logger.logr(SEVERE, 50602, user, pwd, error)
            msg = self._logger.resolveString(50602, user, pwd, error)
            raise AuthenticationFailedException(msg, self)
        if self._debug:
            pwd = '*' * len(password)
            self._logger.logr(INFO, 50603, user, pwd, self._getReply(code))

    def _doOAuth2(self, server, host, port, user, authentication):
        if self._debug:
            self._logger.logr(INFO, 50701, authentication)
        request = getRequest(self._ctx, host, user)
        if not request:
            if self._debug:
                self._logger.logr(SEVERE, 50702)
            msg = self._logger.resolveString(50702)
            raise AuthenticationFailedException(msg, self)
        try:
            ex = None
            features = self._getServerFeatures(server)
            # FIXME: Due to the lack of established standards
            # FIXME: it is necessary to try most OAuth2 mechanisms
            for mechanism in self._supportedmechanism:
                if mechanism in features:
                    parameters = self._getTokenParameters(mechanism, host)
                    token = getOAuth2TokenWithParameters(request, parameters, port)
                    try:
                        code = server.sasl_login(mechanism,
                                                 lambda _: encode_base64(token.encode(), eol=''))
                    except IMAPClientError as e:
                        ex = e
                        continue
                    if self._debug:
                        self._logger.logr(INFO, 50703, mechanism, self._getReply(code))
                    return
            if ex:
                msg = self._logger.resolveString(50704, mechanism, getExceptionMessage(ex))
            else:
                mechanisms = ', '.join(self._supportedmechanism)
                msg = self._logger.resolveString(50705, mechanisms, ', '.join(features))
        except IMAPClientError as e:
            msg = self._logger.resolveString(50704, mechanism, getExceptionMessage(e))
        if self._debug:
            self._logger.logr(SEVERE, 50706, msg)
        raise AuthenticationFailedException(msg, self)

    def _getImapSentFolder(self):
        data = self._server.find_special_folder(SENT)
        return data if data is not None else ''

    def _getApiSentFolder(self):
        return 'SENT'

    def _hasImapFolder(self, folder):
        find = False
        if folder:
            find = self._server.folder_exists(folder)
        return find

    def _hasApiFolder(self, folder):
        find = False
        if folder == 'SENT':
            find = True
        return find

    def _uploadHttpMessage(self, _folder, message):
        cls = self.__class__.__name__
        if self._debug:
            self._logger.logr(INFO, 50801, message.Subject)
        request = getHttpRequest(self._getProvider(), IMAP, 'Request')
        if request:
            executeHttpRequest(self, self._logger, self._debug, cls, 50802, self._server, message, request)
            subrequest = getHttpRequest(self._getProvider(), IMAP, 'SubRequest')
            if subrequest:
                executeHttpRequest(self, self._logger, self._debug, cls, 50802, self._server, message, subrequest)
        else:
            self._logger.logr(SEVERE, 50804, message.Subject, self._provider)
            return
        if self._debug:
            self._logger.logr(INFO, 50805, message.Subject)

    def _uploadImapMessage(self, folder, message):
        if self._debug:
            self._logger.logr(INFO, 50901, message.Subject)
        try:
            code = self._server.append(folder, message.asString())
        except IMAPClientError as e:
            error = getExceptionMessage(e)
            if self._debug:
                self._logger.logr(SEVERE, 50902, message.Subject, error)
            msg = self._logger.resolveString(50902, message.Subject, error)
            raise MailException(msg, self)
        if self._debug:
            self._logger.logr(INFO, 50903, message.Subject, self._getReply(code))

    def _getReply(self, reply):
        if isinstance(reply, bytes):
            reply = reply.decode('ascii', 'ignore')
        return reply

    def _getTokenParameters(self, mechanism, host):
        if self._tokens is None:
            self._tokens = getConfiguration(self._ctx, g_identifier).getByName('Tokens')
        return self._tokens.get(host, self._tokens.get(mechanism))

    def _getServerFeatures(self, server):
        return tuple(s.decode('ascii', 'ignore').replace(self._mechanism, '') for s in server.capabilities())

    def _getProvider(self):
        return self._providers.getByName(self._provider)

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

from com.sun.star.logging.LogLevel import SEVERE

from com.sun.star.awt import Rectangle

from .mergercontroller import MergerController

from ..unotool.jobasync import JobAsync

from ..wizard.wizard import Wizard

from ..logger.helper import getLogger

from ..unotool.helper import getConfiguration
from ..unotool.helper import getDesktop
from ..unotool.helper import showMessageBox

from ..config.configuration import g_resource

from ..configuration import g_basename
from ..configuration import g_errorlog
from ..configuration import g_identifier
from ..configuration import g_merger_page
from ..configuration import g_merger_paths

import traceback


class MergerJob(JobAsync):
    def _createManager(self, ctx, **kwargs):
        # showMessageBox uses 2 consecutive resources:
        # one for the title and the other for the message.
        try:
            frame = getDesktop(ctx).getCurrentFrame()
            if not frame:
                showMessageBox(ctx, 80101, g_identifier, g_resource, g_basename)
                return None
            document = frame.getController().getModel()
            if not document.hasLocation():
                showMessageBox(ctx, 80103, g_identifier, g_resource, g_basename, title=document.Title)
                return None
            possize = Rectangle(*getConfiguration(ctx, g_identifier).getByHierarchicalName('Merger/PosSize'))
            wizard = Wizard(ctx, g_merger_page, job=self, modal=False, possize=possize, **kwargs)
            controller = MergerController(ctx, wizard, document)
            wizard.initialize((g_merger_paths, controller))
            wizard.execute()
            return wizard
        except Exception as e:
            getLogger(ctx, g_errorlog).logr(SEVERE, 80105, e.__class__.__name__, traceback.format_exc())
            return None

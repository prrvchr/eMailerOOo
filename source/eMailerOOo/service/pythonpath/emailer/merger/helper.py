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

from ..wizard.wizard import Wizard

from ..logger.helper import getLogger

from ..unotool.helper import getConfiguration
from ..unotool.helper import getDesktop
from ..unotool.helper import showMessageBox

from ..config.configuration import g_resource

from ..configuration import g_basename
from ..configuration import g_errorlog
from ..configuration import g_identifier
from ..configuration import g_mergerframe
from ..configuration import g_merger_page
from ..configuration import g_merger_paths

import traceback


def showMergerWizard(ctx, **_):
    try:
        frame = getDesktop(ctx).getCurrentFrame()
        if frame:
            document = frame.getController().getModel()
            if document.hasLocation():
                possize = Rectangle(*getConfiguration(ctx, g_identifier).getByName('MergerPosSize'))
                wizard = Wizard(ctx, g_merger_page, name=g_mergerframe, possize=possize)
                controller = MergerController(ctx, wizard, document)
                arguments = (g_merger_paths, controller)
                wizard.initialize(arguments)
                wizard.execute()
            else:
                showMessageBox(ctx, 80103, g_identifier, g_resource, g_basename, title=document.Title)
        else:
            showMessageBox(ctx, 80101, g_identifier, g_resource, g_basename)
    except Exception as e:
        getLogger(ctx, g_errorlog).logr(SEVERE, 80105, e.__class__.__name__, traceback.format_exc())

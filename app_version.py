# -*- coding: utf-8 -*-
"""程序名称与版本号的唯一来源：main.py、ui.py、build.spec 都从这里取。

APP_TITLE 是给用户看的名称（窗口标题、「关于」、--version 输出）；
打包的 EXE 文件名不能带“/”，所以 build.spec 用 APP_FILE_STEM。
"""

APP_TITLE = "证书/奖状速打"
APP_FILE_STEM = "证书奖状速打"
APP_VERSION = "1.3.2"

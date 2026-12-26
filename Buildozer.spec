[app]
title = Quant Master
package.name = quantmaster
package.domain = org.quantmaster
source.dir = .
source.include_exts = py
source.exclude_dirs = tests, tools, bin, .github, .buildozer, __pycache__
version = 5.8.0
requirements = python3,openssl,certifi
icon.filename = %(source.dir)s/assets/icon.png
presplash.filename = %(source.dir)s/assets/presplash.png
orientation = portrait
fullscreen = 0
p4a.bootstrap = webview
p4a.port = 8765
android.api = 34
android.minapi = 24
android.archs = arm64-v8a, armeabi-v7a
android.permissions = INTERNET,ACCESS_NETWORK_STATE
android.accept_sdk_license = True
android.allow_backup = False
android.logcat_filters = *:S python:D

[buildozer]
log_level = 2
warn_on_root = 1

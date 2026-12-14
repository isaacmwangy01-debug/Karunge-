[app]

# (str) Title of your application
title = Indices

# (str) Package name (lowercase letters/numbers only, no dashes)
package.name = indices

# (str) Package domain (needed for android packaging)
package.domain = org.quantmaster

# (str) Source code where the main.py live
source.dir = .

# (list) Source files to include (let empty to include all the files)
source.include_exts = py,png,jpg,kv,atlas,json,csv,html,txt,md

# (list) List of inclusions using pattern matching
#source.include_patterns = assets/*,images/*.png

# (list) Source files to exclude (let empty to not exclude anything)
source.exclude_exts = spec,pyc,pyo,apk,aab

# (list) List of directory to exclude (let empty to not exclude anything)
source.exclude_dirs = tests,bin,.git,.github,__pycache__,.buildozer

# (str) Application versioning (method 1)
version = 5.7.1

# (str) Application requirements
# Matched to main.py imports: Pillow (PIL), python-docx, openpyxl, pyjnius (jnius)
# Note: main.py safely guards optional heavy libs (pandas, opencv, pymupdf) with try/except ImportError.
# Keep requirements lean first so GitHub Actions builds cleanly without C/Fortran recipe failures.
requirements = python3,pyjnius,pillow,python-docx,openpyxl

# (str) Custom source folders for requirements
# requirements.source.kivy = ../../kivy

# (str) Supported orientation (one of landscape, sensorLandscape, portrait or all)
orientation = portrait

# (list) List of service to declare
#services = NAME:ENTRYPOINT_TO_PY

#
# Android specific
#

# (bool) Indicate if the application should be fullscreen or not
fullscreen = 0

# (list) Permissions
# Needed for local HTTP server, live CBK/Understat/ESPN/FBref/OpenFootball pulls, and file uploads
android.permissions = INTERNET,ACCESS_NETWORK_STATE,READ_EXTERNAL_STORAGE,WRITE_EXTERNAL_STORAGE

# (int) Target Android API, should be as high as possible.
android.api = 33

# (int) Minimum API your APK will support.
android.minapi = 21

# (int) Android SDK version to use
#android.sdk = 20

# (str) Android NDK version to use
#android.ndk = 25b

# (bool) Use --private data storage (True) or --dir public storage (False)
android.private_storage = True

# (str) Android entry point, default is ok for Kivy/python-for-android app
#android.entrypoint = org.kivy.android.PythonActivity

# (list) List of Java .jar files to add to the libs so that they can be included in the Android build
#android.add_jars = foo.jar,bar.jar

# (list) List of Java files to add to the android project (can be str or a list of strings)
#android.add_src =

# (list) Android AAR archives to add
#android.add_aar =

# (list) Gradle dependencies to add
#android.gradle_dependencies =

# (list) Java classes to add as activities to the Android manifest
#android.add_activities = com.example.ExampleActivity

# (str) python-for-android branch to use, defaults to master
#p4a.branch = master

# (str) python-for-android bootstrap to use (sdl2 or webview)
# Note: Your main.py launches an HTTP server on 127.0.0.1:8765 and opens the UI via Android Intent/WebView.
# Leave default (sdl2) or switch to webview if you bundle an Android WebView bootstrap.
#p4a.bootstrap = sdl2

# (str) The format used to package the app for release mode (aab or apk or aar)
android.release_artifact = aab

# (str) The format used to package the app for debug mode (apk or aar)
android.debug_artifact = apk

# (list) The Android architectures to build for, choices: armeabi-v7a, arm64-v8a, x86, x86_64
android.archs = arm64-v8a

# (bool) enables Android auto backup feature (Android API >=23)
android.allow_backup = True

# (str) XML file for custom backup rules (see android.allow_backup)
#android.backup_rules =

# (str) If you need to insert variables into your AndroidManifest.xml
#android.manifest_placeholders =

# (bool) skip screen density scaling on Android (useful for custom scaling)
#android.skip_update_check = False

# (bool) accept SDK license automatically (essential for GitHub Actions CI)
android.accept_sdk_license = True

# (str) Android logcat filters to use
android.logcat_filters = *:S python:D

# (bool) Copy library instead of making a link to it
#android.copy_libs = 1


#
# iOS specific
#

# (str) Path to a custom kivy-ios folder
#ios.kivy_ios_dir = ../kivy-ios
#ios.kivy_ios_branch = master

# (str) Another platform/arch default to use
#ios.ios_deploy_dir = ../build/host/usr/bin/ios-deploy
#ios.ios_deploy_branch = 1.7.0

# (bool) Whether or not to sign the code
#ios.codesign.allowed = false

# (str) Name of the certificate to use for signing the debug version
#ios.codesign.debug = "iPhone Developer: <Name> <Email> (<10-char UUID>)"

# (str) Name of the certificate to use for signing the release version
#ios.codesign.release = %(ios.codesign.debug)s


[buildozer]

# (int) Log level (0 = error only, 1 = info, 2 = debug (with command output))
log_level = 2

# (int) Display warning if buildozer is run as root (0 = no, 1 = yes)
warn_on_root = 1

# (str) Path to build directory (eg. /tmp/buildozer)
#build_dir = ./.buildozer

# (str) Path to build output (eg. bin/)
#bin_dir = ./bin

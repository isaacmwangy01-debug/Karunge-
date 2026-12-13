[app]
title = Quant Master v5.7
package.name = quantmaster
package.domain = com.quantmaster.app
source.dir = .
source.include_exts = py
version = 5.7.1
requirements = python3,kivy,pyjnius
orientation = portrait
fullscreen = 0
android.api = 33
android.minapi = 24
android.ndk = 25b
android.sdk = 33
android.archs = arm64-v8a,armeabi-v7a
android.permissions = INTERNET,ACCESS_NETWORK_STATE,READ_EXTERNAL_STORAGE,WRITE_EXTERNAL_STORAGE
android.accept_sdk_license = True
p4a.bootstrap = sdl2
p4a.local_recipes =
ios.kivy_ios_url = https://github.com/kivy/kivy-ios
ios.kivy_ios_branch = master
ios.ios_deploy_url = https://github.com/phonegap/ios-deploy
ios.ios_deploy_branch = 1.12.0

[buildozer]
log_level = 2
warn_on_root = 1

[app]
title = Lab Reception Farmod
package.name = labreception
package.domain = ir.khorshidfarmod.labreception
source.dir = .
source.include_exts = py,png,jpg,kv,atlas,docx,db
version = 1.0
requirements = python3,kivy,hostpython3,sqlite3,arabic-reshaper,python-bidi
orientation = portrait
fullscreen = 0
android.permissions = INTERNET,WRITE_EXTERNAL_STORAGE,READ_EXTERNAL_STORAGE
android.api = 33
android.minapi = 21
android.ndk = 25b
android.accept_sdk_license = True
p4a.branch = master

[buildozer]
log_level = 2
warn_on_root = 1

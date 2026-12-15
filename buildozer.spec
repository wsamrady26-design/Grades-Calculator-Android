[app]

# معلومات التطبيق
title = برنامج رصد المتوسطات
package.name = gradescalculator
package.domain = org.schooltools
version = 1.0.0

# ملفات المشروع
source.dir = .
source.include_exts = py,png,jpg,jpeg,kv,atlas,txt,md,xlsx,xlsm,ttf
source.exclude_dirs = .git, .github, .buildozer, bin, artifacts, __pycache__
# النسخة الأصلية لويندوز تعتمد على tkinter وغير مستخدمة في تطبيق Android
source.exclude_patterns = grades_win7_original.py

# المكتبات المطلوبة
requirements = python3,kivy==2.3.0,openpyxl==3.1.5,et-xmlfile==2.0.0,arabic-reshaper==3.1.0,python-bidi==0.4.2,six

# إعدادات الشاشة
orientation = portrait
fullscreen = 0

# إصدارات Android
android.api = 33
android.minapi = 29
android.ndk_api = 29

# إصدار NDK
android.ndk = 25b

# مسار Android SDK (يطابق مسار GitHub Actions، والـ workflow يتحقق من ذلك)
android.sdk_path = /usr/local/lib/android/sdk

# منع Buildozer من محاولة تحديث SDK تلقائياً
android.skip_update = True
android.accept_sdk_license = True

# تثبيت إصدار python-for-android لضمان استقرار البناء
p4a.branch = v2024.01.21

# معماريات الأجهزة المدعومة
android.archs = arm64-v8a, armeabi-v7a

# إعدادات النسخ الاحتياطي
android.allow_backup = False

# إعدادات إضافية
android.release_artifact = apk

[buildozer]

log_level = 2
warn_on_root = 1

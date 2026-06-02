[app]
title = Express Consumo OC
package.name = expressconsumooc
package.domain = org.bymaicon
source.dir = .
source.include_exts = py,png,jpg,jpeg,webp,kv,ttf,txt,pdf,xlsx
source.exclude_dirs = tests,bin,build,.git,__pycache__,.github
version = 1.0.0
orientation = portrait
fullscreen = 0
icon.filename = %(source.dir)s/assets/icon.png

# Bibliotecas do app
# pandas/numpy/reportlab/pdfplumber são usados pelo cálculo e pelos relatórios PDF/Excel.
requirements = python3,kivy==2.3.0,plyer,pyjnius,pdfplumber,pdfminer.six,pandas,numpy,openpyxl,reportlab,pillow

presplash.filename = %(source.dir)s/assets/banner.webp
android.presplash_color = #020818
android.permissions = READ_EXTERNAL_STORAGE,WRITE_EXTERNAL_STORAGE,READ_MEDIA_IMAGES,READ_MEDIA_VIDEO,READ_MEDIA_AUDIO,MANAGE_EXTERNAL_STORAGE
android.api = 35
android.minapi = 23
android.ndk_api = 23
android.archs = arm64-v8a
android.accept_sdk_license = True
android.private_storage = True

# Permite abrir documentos pelo seletor nativo e salvar em pasta escolhida via SAF.
android.add_src =
android.add_jars =
android.gradle_dependencies =

[buildozer]
log_level = 2
warn_on_root = 0

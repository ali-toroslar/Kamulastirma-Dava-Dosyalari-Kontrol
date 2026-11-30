# PyInstaller tanımı: python -m PyInstaller derleme\enh_kontrol.spec
# Çıktı: dist\ENH_Kontrol\ENH_Kontrol.exe (tek klasör; Python kurulumu gerekmez)
a = Analysis(['..\\ana.py'], pathex=['..'], hiddenimports=['enh.arayuz', 'enh.anonim', 'enh.guvenlik'], excludes=['matplotlib', 'scipy', 'IPython'])
pyz = PYZ(a.pure)
exe = EXE(pyz, a.scripts, [], exclude_binaries=True, name='ENH_Kontrol', console=False, upx=False)
coll = COLLECT(exe, a.binaries, a.datas, name='ENH_Kontrol')

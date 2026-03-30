"""PyInstaller hook - 确保所有模块被包含"""
from PyInstaller.utils.hooks import collect_all

datas, binaries, hiddenimports = collect_all('config')
datas2, binaries2, hiddenimports2 = collect_all('core')
datas3, binaries3, hiddenimports3 = collect_all('models')
datas4, binaries4, hiddenimports4 = collect_all('ui')
datas5, binaries5, hiddenimports5 = collect_all('utils')

datas += datas2 + datas3 + datas4 + datas5
binaries += binaries2 + binaries3 + binaries4 + binaries5
hiddenimports += hiddenimports2 + hiddenimports3 + hiddenimports4 + hiddenimports5

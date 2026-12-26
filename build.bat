@echo off
chcp 65001 >nul
echo ==============================================
echo 开始打包 ItaEnergyGasCompare (PyInstaller)
echo ==============================================
:: 清理旧的构建产物
rd /s /q build 2>nul
rd /s /q dist 2>nul
del /q *.spec 2>nul

pyinstaller ^
--onefile ^
--windowed ^
--noconsole ^
--name=ItaEnergyGasCompare ^
main.py

echo.
echo ==============================================
echo ✅打包完成！可执行文件在【dist】文件夹内
echo ⚠️重要：运行exe会在同目录生成 electric_gas_compare.yaml，请做好备份
echo ==============================================
pause

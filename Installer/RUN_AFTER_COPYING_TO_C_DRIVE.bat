@echo off
echo.
echo Use this only after copying the whole project folder to:
echo C:\LogicalGroup\Builds\Logical_Group_Receipt_Processor_v5_8_71_easy_installer_folder
echo.
cd /d "%~dp0\.."
call "Installer\BUILD_WINDOWS_EXE_INSTALLER.bat"

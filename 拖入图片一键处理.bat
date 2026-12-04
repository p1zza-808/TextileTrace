@echo off
chcp 65001 >nul
cd /d "%~dp0"
set "INBOX=待处理图片"
if not exist "%INBOX%" mkdir "%INBOX%"

rem 拖到本图标上的图片/文件夹：按其所在文件夹名（作为馆藏）复制到待处理图片
:loop
if "%~1"=="" goto run
if exist "%~1\*" (
    xcopy "%~1" "%INBOX%\%~nx1\" /E /I /Y /Q >nul
) else (
    for %%P in ("%~dp1.") do (
        if not exist "%INBOX%\%%~nxP" mkdir "%INBOX%\%%~nxP"
        copy /Y "%~1" "%INBOX%\%%~nxP\" >nul
    )
)
shift
goto loop

:run
echo 正在处理，请稍候...
python textile_color_extract.py --import "%INBOX%"
if errorlevel 1 (
    echo.
    echo 处理出错，请把上面的信息发给我。
) else (
    if not exist "已处理图片" mkdir "已处理图片"
    xcopy "%INBOX%\*" "已处理图片\" /E /I /Y /Q >nul
    rmdir /S /Q "%INBOX%"
    mkdir "%INBOX%"
    echo.
    echo 完成！结果在 "33副本近代蓝色系服饰数据库(3)_自动填写.xlsx"
)
pause

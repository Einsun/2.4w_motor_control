[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$FILE_NAME = "2.4w_motor_control-ver1.0"
$ICON_NAME = "xide"

# 使用 PyInstaller 打包 Python 脚本
..\venv\pyqt5\Scripts\pyinstaller -D -w --icon=".\ico\$ICON_NAME.ico" "$FILE_NAME.py" --noconsole

# 检查 PyInstaller 是否成功
if ($LASTEXITCODE -eq 0) {
    # 移动所需文件
    Copy-Item "Multi-stage_setting.xlsx" -Destination ".\dist\$FILE_NAME\"
    Copy-Item ".\_internal\motor_control.ui" -Destination ".\dist\$FILE_NAME\_internal\"
    Copy-Item ".\_internal\background-image.png" -Destination ".\dist\$FILE_NAME\_internal\"

    # 打包成 ZIP 文件
    Compress-Archive -Path ".\dist\$FILE_NAME" -DestinationPath ".\release\$FILE_NAME.zip" -Force

    Write-Host "The file was successfully packaged by PyInstaller and zipped."
} else {
    Write-Host "PyInstaller failed with exit code $LASTEXITCODE."
}

pause
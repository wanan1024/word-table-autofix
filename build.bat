@echo off
chcp 65001 >nul
rem 用 .NET Framework 自带的 csc 编译窗口程序，不依赖任何第三方库
set CSC=C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe
if not exist "%CSC%" set CSC=C:\Windows\Microsoft.NET\Framework\v4.0.30319\csc.exe
if not exist "%CSC%" (
  echo 没找到 csc.exe，请确认已安装 .NET Framework 4.x
  pause
  exit /b 1
)
"%CSC%" /target:winexe /r:System.Windows.Forms.dll /r:System.Drawing.dll /out:实验报告修整.exe src\FixForm.cs
if errorlevel 1 (
  echo 编译失败
  pause
  exit /b 1
)
copy /y src\fix_tables.ps1 .\ >nul
echo 编译完成：实验报告修整.exe，脚本已复制到同目录，双击即可使用
pause

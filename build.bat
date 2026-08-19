@echo off
rem Build the QRCodegen demo test
set FBC=D:\ProgramData\VisualFreeBasic6.1.0.3\Compile\FreeBASIC-1.10.1-winlibs-gcc-9.3.0\fbc32.exe
"%FBC%" demo_qr.bas -x demo_qr.exe
if errorlevel 1 (
  echo BUILD FAILED
  exit /b 1
)
echo BUILD OK
demo_qr.exe
exit /b %errorlevel%

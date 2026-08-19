@echo off
rem Build the QR Code window demo (GUI subsystem)
set FBC=C:\Users\Administrator\Documents\Default Project\PaulSquires-WinFBE\toolchains\FreeBASIC-1.10.1-winlibs-gcc-9.3.0\fbc32.exe
"%FBC%" demo_qr_window.bas -s gui -x demo_qr_window.exe
if errorlevel 1 (
  echo BUILD FAILED
  exit /b 1
)
echo BUILD OK
demo_qr_window.exe
exit /b %errorlevel%

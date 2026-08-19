'=========================================================================
' demo_qr_window.bas - QR Code 窗口显示示例（最小化调试版）
'=========================================================================
#include once "windows.bi"
#include once "mdQRCodegen.inc"

Const WIN_W As Long = 640
Const WIN_H As Long = 540

Dim Shared gsQrText As String
Dim Shared gsQrCode As String
Dim Shared gnEcc As Long = 1
Dim Shared gnModuleSize As Long = 8
Dim Shared gnMargin As Long = 4
Dim Shared gbQrReady As Long = 0

Sub RegenerateQR()
    gsQrCode = ""
    gbQrReady = 0
    If Len(gsQrText) > 0 Then
        If QRCodegenEncode(gsQrText, gsQrCode, gnEcc, 1, 40, QRCodegenMask_AUTO) Then
            gbQrReady = -1
        End If
    End If
End Sub

Function WndProc(ByVal hWnd As HWND, ByVal uMsg As UINT, _
                 ByVal wParam As WPARAM, ByVal lParam As LPARAM) As Integer
    Select Case uMsg
    Case WM_CREATE
        gsQrText = "https://example.com"
        RegenerateQR()
        Return 0

    Case WM_PAINT
        Dim ps As PAINTSTRUCT
        Dim hDC As HDC
        Dim rc As RECT
        Dim tm As TEXTMETRIC
        Dim hBmp As HBITMAP
        Dim bm As BITMAP
        Dim hdcMem As HDC
        Dim hOld As HBITMAP
        Dim lDrawX As Long, lDrawY As Long
        Dim sBuf As ZString * 1024
        Dim lTY As Long

        hDC = BeginPaint(hWnd, @ps)
        GetClientRect(hWnd, @rc)
        FillRect(hDC, @rc, GetStockObject(WHITE_BRUSH))
        GetTextMetrics(hDC, @tm)
        SelectObject(hDC, GetStockObject(ANSI_FIXED_FONT))

        ' 标题
        lTY = 10
        sBuf = "QR Code Window Demo"
        TextOut(hDC, 10, lTY, sBuf, Len(sBuf))

        ' 状态
        lTY = lTY + tm.tmHeight + 6
        sBuf = "ECL=" & Left(gsQrText, 40)
        TextOut(hDC, 10, lTY, sBuf, Len(sBuf))

        ' 绘制二维码
        lTY = lTY + tm.tmHeight + 10
        If gbQrReady <> 0 Then
            hBmp = QRCodegenBarcode(gsQrCode, gnModuleSize, gnMargin)
            If hBmp <> NULL Then
                GetObject(hBmp, SizeOf(BITMAP), @bm)
                lDrawX = (rc.right - bm.bmWidth) \ 2
                If lDrawX < 10 Then lDrawX = 10
                hdcMem = CreateCompatibleDC(hDC)
                hOld = SelectObject(hdcMem, hBmp)
                BitBlt(hDC, lDrawX, lTY, bm.bmWidth, bm.bmHeight, hdcMem, 0, 0, SRCCOPY)
                SelectObject(hdcMem, hOld)
                DeleteDC(hdcMem)
                DeleteObject(hBmp)
            Else
                sBuf = "QRCodegenBarcode returned NULL"
                TextOut(hDC, 10, lTY, sBuf, Len(sBuf))
            End If
        Else
            sBuf = "No QR code (empty text or encode failed)"
            TextOut(hDC, 10, lTY, sBuf, Len(sBuf))
        End If

        EndPaint(hWnd, @ps)
        Return 0

    Case WM_ERASEBKGND
        Return 1

    Case WM_KEYDOWN
        Select Case wParam
        Case VK_ESCAPE
            PostMessage(hWnd, WM_CLOSE, 0, 0)
        End Select
        Return 0

    Case WM_CHAR
        If wParam = 8 Then
            If Len(gsQrText) > 0 Then
                gsQrText = Left(gsQrText, Len(gsQrText) - 1)
                RegenerateQR()
                InvalidateRect(hWnd, NULL, TRUE)
            End If
        ElseIf wParam >= 32 Then
            If Len(gsQrText) < 500 Then
                gsQrText = gsQrText & Chr(wParam)
                RegenerateQR()
                InvalidateRect(hWnd, NULL, TRUE)
            End If
        End If
        Return 0

    Case WM_DESTROY
        PostQuitMessage(0)
        Return 0
    End Select

    Return DefWindowProc(hWnd, uMsg, wParam, lParam)
End Function

    Dim hInst As HINSTANCE
    Dim wc As WNDCLASS
    Dim hWnd As HWND
    Dim msg As MSG
    Dim rc As RECT
    Dim lWndW As Long, lWndH As Long

    hInst = GetModuleHandle(NULL)

    wc.style         = CS_HREDRAW Or CS_VREDRAW
    wc.lpfnWndProc   = @WndProc
    wc.cbClsExtra    = 0
    wc.cbWndExtra    = 0
    wc.hInstance     = hInst
    wc.hIcon         = LoadIcon(NULL, IDI_APPLICATION)
    wc.hCursor       = LoadCursor(NULL, IDC_ARROW)
    wc.hbrBackground = GetStockObject(WHITE_BRUSH)
    wc.lpszMenuName  = NULL
    wc.lpszClassName = @"QRCodeDemoWnd"

    If RegisterClass(@wc) = 0 Then
        MessageBox(NULL, "RegisterClass failed", "Error", MB_ICONERROR)
        End 1
    End If

    rc.left = 0 : rc.top = 0 : rc.right = WIN_W : rc.bottom = WIN_H
    AdjustWindowRect(@rc, WS_OVERLAPPEDWINDOW, FALSE)
    lWndW = rc.right - rc.left
    lWndH = rc.bottom - rc.top

    hWnd = CreateWindowEx(0, "QRCodeDemoWnd", "QR Code Demo", _
                          WS_OVERLAPPEDWINDOW, _
                          CW_USEDEFAULT, CW_USEDEFAULT, _
                          lWndW, lWndH, _
                          NULL, NULL, hInst, NULL)
    If hWnd = NULL Then
        MessageBox(NULL, "CreateWindow failed", "Error", MB_ICONERROR)
        End 1
    End If

    ShowWindow(hWnd, SW_SHOWNORMAL)
    UpdateWindow(hWnd)

    While GetMessage(@msg, NULL, 0, 0) <> 0
        TranslateMessage(@msg)
        DispatchMessage(@msg)
    Wend

    End 0

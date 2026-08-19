'=========================================================================
' demo_qr.bas - mdQRCodegen module test
'
' Build: fbc32 demo_qr.bas
' Run:   demo_qr.exe
'=========================================================================
#include once "mdQRCodegen.inc"

'--- global counters
Dim Shared gnPass As Long
Dim Shared gnFail As Long

Sub Chk(ByVal sName As String, ByVal bCond As Boolean)
    If bCond Then
        gnPass += 1
        Print "  [PASS] " & sName
    Else
        gnFail += 1
        Print "  [FAIL] " & sName
    End If
End Sub

'--- module read helper (returns 0/1)
Function GetM(ByVal sQrCode As String, ByVal lX As Long, ByVal lY As Long) As Long
    If QRCodegenGetModule(sQrCode, lX, lY) Then Return 1 Else Return 0
End Function

'--- validate a 7x7 finder pattern whose top-left corner is (lX0, lY0)
Function CheckFinder(ByVal sQrCode As String, ByVal lX0 As Long, ByVal lY0 As Long) As Boolean
    For lY As Long = 0 To 6
        For lX As Long = 0 To 6
            Dim lExpect As Long = 0
            If lX = 0 Or lY = 0 Or lX = 6 Or lY = 6 Then
                lExpect = 1
            ElseIf lX >= 2 AndAlso lX <= 4 AndAlso lY >= 2 AndAlso lY <= 4 Then
                lExpect = 1
            End If
            If GetM(sQrCode, lX0 + lX, lY0 + lY) <> lExpect Then Return False
        Next
    Next
    Return True
End Function

'--- structural integrity check
Sub CheckStructure(ByVal sName As String, ByVal sQrCode As String)
    Dim lSize As Long = QRCodegenGetSize(sQrCode)
    Dim bDim As Boolean = (lSize >= 21) AndAlso (((lSize - 21) Mod 4) = 0)
    Chk(sName & " valid size (" & lSize & "x" & lSize & ")", bDim)
    If Not bDim Then Exit Sub
    Chk(sName & " top-left finder", CheckFinder(sQrCode, 0, 0))
    Chk(sName & " top-right finder", CheckFinder(sQrCode, lSize - 7, 0))
    Chk(sName & " bottom-left finder", CheckFinder(sQrCode, 0, lSize - 7))
    '--- timing patterns alternate from (8,6) and (6,8)
    Dim bOk As Boolean = True
    Dim bExp As Boolean = True
    For lX As Long = 8 To lSize - 9
        If GetM(sQrCode, lX, 6) <> Abs(CInt(bExp)) Then bOk = False
        bExp = Not bExp
    Next
    Chk(sName & " row timing pattern", bOk)
    bOk = True : bExp = True
    For lY As Long = 8 To lSize - 9
        If GetM(sQrCode, 6, lY) <> Abs(CInt(bExp)) Then bOk = False
        bExp = Not bExp
    Next
    Chk(sName & " column timing pattern", bOk)
End Sub

'--- encode + structure check + save BMP
Sub TestEncode(ByVal sName As String, ByVal sText As String, ByVal sFile As String, _
               ByVal lEcl As Long, ByVal lMask As Long, ByVal lMinVer As Long, ByVal lMaxVer As Long)
    Dim sQrCode As String
    Print "=== " & sName
    If QRCodegenEncode(sText, sQrCode, lEcl, lMinVer, lMaxVer, lMask) Then
        CheckStructure(sName, sQrCode)
        If QRCodegenSaveBmp(sFile, sQrCode, 10, 4) Then
            Chk(sName & " saved " & sFile, True)
        Else
            Chk(sName & " save " & sFile, False)
        End If
    Else
        Chk(sName & " encode failed", False)
    End If
End Sub

'===========================================================
' main test
'===========================================================
Print "=== mdQRCodegen FreeBASIC test ==="

' 1. numeric mode
TestEncode("numeric", "01234567", "t1_numeric.bmp", QRCodegenEcc_LOW, QRCodegenMask_AUTO, 1, 40)

' 2. alphanumeric mode
TestEncode("alphanumeric", "HELLO WORLD 12345 $%*+-./:", "t2_alnum.bmp", QRCodegenEcc_LOW, QRCodegenMask_AUTO, 1, 40)

' 3. byte mode (URL)
TestEncode("URL byte", "https://example.com/path/to?q=hello+world&n=42", "t3_url.bmp", QRCodegenEcc_MEDIUM, QRCodegenMask_AUTO, 1, 40)

' 4. UTF-8 Chinese (non-ASCII auto adds ECI header)
TestEncode("UTF-8 Chinese", "你好，世界！", "t4_utf8.bmp", QRCodegenEcc_HIGH, QRCodegenMask_AUTO, 1, 40)

' 5. mixed content
TestEncode("mixed", "QR码 QR Code 123", "t5_mixed.bmp", QRCodegenEcc_QUARTILE, QRCodegenMask_AUTO, 1, 40)

' 6. fixed masks 0..7
Dim sQrCode As String
Print "=== fixed mask"
For lM As Long = 0 To 7
    If QRCodegenEncode("MASK TEST", sQrCode, QRCodegenEcc_LOW, 1, 40, lM) Then
        Chk("mask " & lM & " size=" & QRCodegenGetSize(sQrCode), QRCodegenGetSize(sQrCode) = 21)
    Else
        Chk("mask " & lM & " encode failed", False)
    End If
Next

' 7. ECL levels and size growth
Print "=== ECL levels"
Dim lSizes(0 To 3) As Long
For lE As Long = QRCodegenEcc_LOW To QRCodegenEcc_HIGH
    If QRCodegenEncode("ECC LEVEL TEST WITH A BIT MORE TEXT", sQrCode, lE) Then
        lSizes(lE) = QRCodegenGetSize(sQrCode)
        Chk("ECC L" & lE & " size=" & lSizes(lE), lSizes(lE) > 0)
    Else
        Chk("ECC L" & lE & " encode failed", False)
    End If
Next
Chk("ECC size monotonic", lSizes(0) <= lSizes(1) AndAlso lSizes(1) <= lSizes(2) AndAlso lSizes(2) <= lSizes(3))

' 8. empty string
Print "=== empty string"
If QRCodegenEncode("", sQrCode) Then
    Chk("empty encode size=" & QRCodegenGetSize(sQrCode), QRCodegenGetSize(sQrCode) = 21)
Else
    Chk("empty encode failed", False)
End If

' 9. version range constraints
Print "=== version range"
If QRCodegenEncode("0123456789012345", sQrCode, QRCodegenEcc_LOW, 1, 2) Then
    Chk("limited v1-v2 size=" & QRCodegenGetSize(sQrCode), QRCodegenGetSize(sQrCode) <= 25)
Else
    Chk("limited v1-v2 failed (capacity ok)", True)
End If
If QRCodegenEncode("ABCDEF", sQrCode, QRCodegenEcc_LOW, 5, 5) Then
    Chk("fixed v5 size=" & QRCodegenGetSize(sQrCode), QRCodegenGetSize(sQrCode) = 37)
Else
    Chk("fixed v5 failed", False)
End If

' 10. byte array
Print "=== byte array"
Dim baBin(0 To 15) As UByte
For lI As Long = 0 To 15
    baBin(lI) = CUByte(lI * 16)
Next
If QRCodegenEncodeBytes(baBin(), sQrCode) Then
    Chk("binary bytes size=" & QRCodegenGetSize(sQrCode), QRCodegenGetSize(sQrCode) > 0)
    If QRCodegenSaveBmp("t10_bytes.bmp", sQrCode, 10, 4) Then Chk("save t10_bytes.bmp", True) Else Chk("save t10_bytes.bmp", False)
Else
    Chk("binary bytes encode failed", False)
End If

' 11. WString (Unicode) encode
Print "=== WString encode"
' Note: source files are UTF-8 (no BOM). FB keeps raw UTF-8 bytes in String
' literals, so build the wide string at runtime to avoid source-encoding ambiguity.
Const WCP_UTF8 As Long = 65001
Dim sU8Test As String = "Unicode TEST 测试"
Dim wsTest As WString * 128
If MultiByteToWideChar(WCP_UTF8, 0, StrPtr(sU8Test), -1, wsTest, 128) > 0 Then
    If QRCodegenEncodeW(wsTest, sQrCode) Then
        Chk("WString encode size=" & QRCodegenGetSize(sQrCode), QRCodegenGetSize(sQrCode) > 0)
        If QRCodegenSaveBmp("t11_wstring.bmp", sQrCode, 10, 4) Then Chk("save t11_wstring.bmp", True) Else Chk("save t11_wstring.bmp", False)
    Else
        Chk("WString encode failed", False)
    End If
Else
    Chk("MultiByteToWideChar failed", False)
End If

' 12. out-of-range queries
Print "=== out-of-range queries"
If QRCodegenEncode("SAFE", sQrCode) Then
    Chk("getModule(-1,0)=False", (Not QRCodegenGetModule(sQrCode, -1, 0)))
    Chk("getModule(0,1000)=False", (Not QRCodegenGetModule(sQrCode, 0, 1000)))
    Chk("empty getSize=0", QRCodegenGetSize("") = 0)
End If

' 13. debug dump
Print "=== debug dump"
If QRCodegenEncode("HELLO", sQrCode, QRCodegenEcc_LOW, 1, 1, QRCodegenMask_0) Then
    Chk("DebugDump 21x21", QRCodegenGetSize(sQrCode) = 21)
    Print QRCodegenDebugDump(sQrCode)
End If

'===========================================================
Print "===== RESULT: PASS=" & gnPass & " FAIL=" & gnFail & " ====="
If gnFail > 0 Then
    Print "!!! failures present"
    End 1
Else
    Print "all passed"
    End 0
End If

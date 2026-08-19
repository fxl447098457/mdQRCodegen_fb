/'=========================================================================
 ' mdQRCodegen.bas
 ' QR Code generator library (FreeBASIC port)
 '
 ' 移植自 VB6/VBA 版 mdQRCodegen (Nayuki QR Code generator):
 '   Copyright (c) Project Nayuki. (MIT License)
 '   https://www.nayuki.io/page/qr-code-generator-library
 '   Copyright (c) wqweto@gmail.com (MIT License)
 '========================================================================='/

#if defined(__FB_WINDOWS__) OrElse defined(__FB_WIN32__)
    #include once "windows.bi"
#endif

'=========================================================================
' 公共枚举 / 类型
'=========================================================================
Public Enum QRCodegenEcc
    QRCodegenEcc_LOW = 0   ' 约 7% 容错
    QRCodegenEcc_MEDIUM    ' 约 15%
    QRCodegenEcc_QUARTILE  ' 约 25%
    QRCodegenEcc_HIGH      ' 约 30%
End Enum

Public Enum QRCodegenMask
    QRCodegenMask_AUTO = -1
    QRCodegenMask_0 = 0
    QRCodegenMask_1
    QRCodegenMask_2
    QRCodegenMask_3
    QRCodegenMask_4
    QRCodegenMask_5
    QRCodegenMask_6
    QRCodegenMask_7
End Enum

Public Enum QRCodegenMode
    QRCodegenMode_NUMERIC      = &H1
    QRCodegenMode_ALPHANUMERIC = &H2
    QRCodegenMode_BYTE         = &H4
    QRCodegenMode_KANJI        = &H8
    QRCodegenMode_ECI          = &H7
End Enum

Public Type QRCodegenSegment
    Mode        As QRCodegenMode
    NumChars    As Long
    BitLength   As Long
    Data        As String        ' 二进制串承载数据位
End Type

'=========================================================================
' 常量与模块级变量
'=========================================================================
Private Const VERSION_MIN             As Long = 1
Private Const VERSION_MAX             As Long = 40
Private Const PENALTY_N1              As Long = 3
Private Const PENALTY_N2              As Long = 3
Private Const PENALTY_N3              As Long = 40
Private Const PENALTY_N4              As Long = 10
Private Const INT16_MAX               As Long = 32767
Private Const LONG_MAX                As Long = 2147483647
Private Const ALPHANUMERIC_CHARSET    As String = "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ $%*+-./:"

dim shared LNG_POW2(0 To 31)                              As Long
dim shared ECC_CODEWORDS_PER_BLOCK(0 To 3, 0 To 40)       As Long
Dim Shared NUM_ERROR_CORRECTION_BLOCKS(0 To 3, 0 To 40)   As Long
Dim Shared ECC_FORMAT_BITS(0 To 3)                        As Long = {1, 0, 3, 2}

' BMP 文件头（紧凑对齐）
Private Type QR_BMPFILEHDR Field = 1
    bfType          As UShort
    bfSize          As UInteger
    bfReserved1     As UShort
    bfReserved2     As UShort
    bfOffBits       As UInteger
End Type

Private Type QR_BMPINFOHDR Field = 1
    biSize          As UInteger
    biWidth         As Long
    biHeight        As Long
    biPlanes        As UShort
    biBitCount      As UShort
    biCompression   As UInteger
    biSizeImage     As UInteger
    biXPelsPerMeter As Long
    biYPelsPerMeter As Long
    biClrUsed       As UInteger
    biClrImportant  As UInteger
End Type

'=========================================================================
' 初始化：2 的幂表与纠错参数表（数据与 VB6 版完全一致）
'=========================================================================
'返回一个下标从零开始的一维数组，它包含指定数目的子字符串。
'返回 数组(0) 是数量，实际内容从1开始
'返回值是数量
Function split(TEXT as String, DELIMIT as String, RET() as String) as Integer
   '' 请注意，此函数将数组的内存分配给第一个指针，以便释放此指针可以释放完整的数组。
   Dim as Integer DMAX=0
   Dim RES() as ZString Ptr
   Dim as Integer I1 , I2, ini, fini
   Dim as ZString Ptr p , p1 , p2, p3
   Dim as Integer LDelimit = Len(DELIMIT), LT= Len(TEXT)
   Dim as Integer Posi()
   
   If LT = 0 Or LDelimit > LT Then
      ReDim RET(1)
      RET(0) = "0"
      DMAX = 0
      Return DMAX
      Exit Function
   EndIf
   '计数分隔符
   p = StrPtr(TEXT)
   p1 = p
   If LDelimit > 0 Then 
      Do While *p
         I2 = 0
         If *p = DELIMIT[0] Then
            p3 = p
            If LDelimit > 1 Then    
               For I1 = 1 To LDelimit -1
                  I2 = 0
                  p += 1
                  If *p <> DELIMIT[I1] Then Exit For
                  I2 = 1
               Next
            Else
               I2 = 1
            EndIf
            If I2 = 1 Then
               If p = StrPtr(TEXT) + LT -1 Then fini = 1  
               DMAX += 1
               ReDim Preserve Posi(0 To DMAX -1)
               Posi(DMAX -1) = p3 - p1 + 1
            EndIf
         EndIf
         p += 1
      Loop
      
      If DMAX = 0 And ini = 0 Then  
         DMAX = 1
         ReDim RET(2)
         RET(0) = "1"
         RET(1) = TEXT       ' copy the full text
         
         Return DMAX
         Exit Function
      ElseIf DMAX = 0 And ini = 1 Then  
         DMAX = 1
         ReDim RET(2)
         RET(0) = "1"
         RET(1) = Mid(TEXT, LDelimit + 1)
         
         Return DMAX
         Exit Function
      EndIf
      'dimention the array and assign memory to first element
      If fini = 0 Then DMAX += 1
      ReDim RET(0 To DMAX)
      ReDim RES(0 To DMAX -1)
      'msgbox  Str(DMAX)
      RES(0) = Allocate(Len(TEXT) + 1)
       *RES(0) = TEXT       ' copy the full text
      
      'step through the string, setting pointers for each element and null terminating
      p = RES(0)
      'msgbox  "DMAX = " & *RES(0) ,"p = "  & Str(p)
      For I1 = 0 To DMAX -2
         p2 = p + Posi(I1) -1
         'msgbox  "I1 = " & Str(I1) & "  Posi(I1)  " & Str(Posi(I1)) &  "  (ini * LDelimit) " & Str(ini * LDelimit)  ,"p2 = "  & Str(p2)
          *p2 = 0       ' null terminate each element
         RES(I1 + 1) = p2 + LDelimit       ' set pointer to next element
         RET(I1 + 1) = *RES(I1)
         'msgbox   RET(I1)
      Next
      If fini = 1 Then
         p2 = p + Posi(DMAX -1) -1
         'p2= p - LDelimit + 1
          *p2 = 0
      EndIf
      RET(DMAX) = *RES(DMAX -1)
      RET(0) = Str(DMAX)
      'msgbox   RET(DMAX-1)
      Deallocate RES(0)
   Else
      ReDim RET(2)
      RET(0) = "1"
      RET(1) = TEXT       ' copy the full texte
      DMAX = 1
      
   EndIf
   Return DMAX
End Function

Private Sub pvInit()
    If ECC_CODEWORDS_PER_BLOCK(0, 0) <> 0 Then Return
    LNG_POW2(0) = 1
    For lIdx As Long = 1 To 30
        LNG_POW2(lIdx) = LNG_POW2(lIdx - 1) * 2
    Next
    LNG_POW2(31) = LNG_POW2(30) Shl 1
    Dim vSplit() As String
    Split("-1| 7|10|15|20|26|18|20|24|30|18|20|24|26|30|22|24|28|30|28|28|28|28|30|30|26|28|30|30|30|30|30|30|30|30|30|30|30|30|30|30|" & _
                   "-1|10|16|26|18|24|16|18|22|22|26|30|22|22|24|24|28|28|26|26|26|26|28|28|28|28|28|28|28|28|28|28|28|28|28|28|28|28|28|28|28|" & _
                   "-1|13|22|18|26|18|24|18|22|20|24|28|26|24|20|30|24|28|28|26|30|28|30|30|30|30|28|30|30|30|30|30|30|30|30|30|30|30|30|30|30|" & _
                    "-1|17|28|22|16|22|28|26|26|24|28|24|28|22|24|24|30|28|28|26|28|30|24|30|30|30|30|30|30|30|30|30|30|30|30|30|30|30|30|30|30", "|", vSplit())
    For lIdx As Long = 1 To UBound(vSplit)
        ECC_CODEWORDS_PER_BLOCK((lIdx - 1) \ 41, (lIdx - 1) Mod 41) = ValInt(vSplit(lIdx))
    Next
     Split("-1|1|1|1|1|1|2|2|2|2|4| 4| 4| 4| 4| 6| 6| 6| 6| 7| 8| 8| 9| 9|10|12|12|12|13|14|15|16|17|18|19|19|20|21|22|24|25|" & _
                   "-1|1|1|1|2|2|4|4|4|5|5| 5| 8| 9| 9|10|10|11|13|14|16|17|17|18|20|21|23|25|26|28|29|31|33|35|37|38|40|43|45|47|49|" & _
                   "-1|1|1|2|2|4|4|6|6|8|8| 8|10|12|16|12|17|16|18|21|20|23|23|25|27|29|34|34|35|38|40|43|45|48|51|53|56|59|62|65|68|" & _
                   "-1|1|1|2|4|4|4|5|6|8|8|11|11|16|16|18|16|19|21|25|25|25|34|30|32|35|37|40|42|45|48|51|54|57|60|63|66|70|74|77|81", "|", vSplit())
    For lIdx As Long = 1 To UBound(vSplit)
        NUM_ERROR_CORRECTION_BLOCKS((lIdx - 1) \ 41, (lIdx - 1) Mod 41) = ValInt(vSplit(lIdx))
    Next
End Sub

'=========================================================================
' 基础位操作 / 模块存取（sQrCode: 第0字节=边长，之后按位打包）
'=========================================================================
Private Function pvGetBit(ByVal lValue As Long, ByVal lIndex As Long) As Boolean
    Return (lValue And LNG_POW2(lIndex)) <> 0
End Function

Private Function pvStrByte(ByVal sBuffer As String, ByVal lIndex As Long) As UByte
    Return CUByte(Asc(sBuffer, lIndex + 1))
End Function

Private Function pvGetModuleBounded(ByVal sQrCode As String, ByVal lX As Long, ByVal lY As Long) As Boolean
    Dim lQrSize As Long = Asc(sQrCode, 1)
    Dim lIndex As Long = lY * lQrSize + lX
    Return pvGetBit(Asc(sQrCode, (lIndex \ 8) + 2), lIndex And 7)
End Function

Private Sub pvSetModuleBounded(ByRef sQrCode As String, ByVal lX As Long, ByVal lY As Long, ByVal bIsDark As Boolean)
    Dim lQrSize As Long = Asc(sQrCode, 1)
    Dim lIndex As Long = lY * lQrSize + lX
    Dim lBytePos As Long = (lIndex \ 8) + 2
    Dim b As UByte = CUByte(Asc(sQrCode, lBytePos))
    If bIsDark Then
        b = CUByte((CUInt(b) Or CUInt(LNG_POW2(lIndex And 7))) And &HFF)
    Else
        b = CUByte(CUInt(b) And Not CUInt(LNG_POW2(lIndex And 7)))
    End If
    Mid(sQrCode, lBytePos, 1) = Chr(b)
End Sub

Private Sub pvSetModuleUnbounded(ByRef sQrCode As String, ByVal lX As Long, ByVal lY As Long, ByVal bIsDark As Boolean)
    Dim lQrSize As Long = Asc(sQrCode, 1)
    If lX >= 0 AndAlso lX < lQrSize AndAlso lY >= 0 AndAlso lY < lQrSize Then
        pvSetModuleBounded(sQrCode, lX, lY, bIsDark)
    End If
End Sub

Private Sub pvFillRectangle(ByVal lLeft As Long, ByVal lTop As Long, ByVal lWidth As Long, ByVal lHeight As Long, ByRef sQrCode As String)
    For lDy As Long = 0 To lHeight - 1
        For lDx As Long = 0 To lWidth - 1
            pvSetModuleBounded(sQrCode, lLeft + lDx, lTop + lDy, True)
        Next
    Next
End Sub

Private Function pvGetAlignmentPatternPositions(ByVal lVersion As Long, baResult() As UByte) As Long
    If lVersion > 1 Then
        Dim lNumAlign As Long = lVersion \ 7 + 2
        Dim lStep As Long
        If lVersion = 32 Then
            lStep = 26
        Else
            lStep = ((lVersion * 4 + lNumAlign * 2 + 1) \ (lNumAlign * 2 - 2)) * 2
        End If
        Dim lAlignPos As Long = lVersion * 4 + 10
        For lIdx As Long = lNumAlign - 1 To 1 Step -1
            baResult(lIdx) = CUByte(lAlignPos)
            lAlignPos -= lStep
        Next
        baResult(0) = 6
        Return lNumAlign
    End If
    Return 0
End Function

Private Sub pvInitializeFunctionModules(ByVal lVersion As Long, ByRef sQrCode As String)
    Dim lQrSize As Long = lVersion * 4 + 17
    sQrCode = String(((lQrSize * lQrSize + 7) \ 8) + 1, 0)
    Mid(sQrCode, 1, 1) = Chr(lQrSize)
    '--- 水平/垂直定时图案
    pvFillRectangle(6, 0, 1, lQrSize, sQrCode)
    pvFillRectangle(0, 6, lQrSize, 1, sQrCode)
    '--- 三个 finder 图案 + 格式区
    pvFillRectangle(0, 0, 9, 9, sQrCode)
    pvFillRectangle(lQrSize - 8, 0, 8, 9, sQrCode)
    pvFillRectangle(0, lQrSize - 8, 9, 8, sQrCode)
    '--- 对齐图案
    Dim baAlignPatPos(0 To 6) As UByte
    Dim lNumAlign As Long = pvGetAlignmentPatternPositions(lVersion, baAlignPatPos())
    For lIdx As Long = 0 To lNumAlign - 1
        For lJdx As Long = 0 To lNumAlign - 1
            If (lIdx = 0 AndAlso lJdx = 0) OrElse (lIdx = 0 AndAlso lJdx = lNumAlign - 1) OrElse (lIdx = lNumAlign - 1 AndAlso lJdx = 0) Then
                '--- 不覆盖三个 finder 角
            Else
                pvFillRectangle(baAlignPatPos(lIdx) - 2, baAlignPatPos(lJdx) - 2, 5, 5, sQrCode)
            End If
        Next
    Next
    '--- 版本信息区
    If lVersion >= 7 Then
        pvFillRectangle(lQrSize - 11, 0, 3, 6, sQrCode)
        pvFillRectangle(0, lQrSize - 11, 6, 3, sQrCode)
    End If
End Sub

Private Sub pvDrawLightFunctionModules(ByVal lVersion As Long, ByRef sQrCode As String)
    Dim lQrSize As Long = Asc(sQrCode, 1)
    For lIdx As Long = 7 To lQrSize - 7 Step 2
        pvSetModuleBounded(sQrCode, 6, lIdx, False)
        pvSetModuleBounded(sQrCode, lIdx, 6, False)
    Next
    For lDy As Long = -4 To 4
        For lDx As Long = -4 To 4
            Dim lDist As Long = Abs(lDx)
            If Abs(lDy) > lDist Then lDist = Abs(lDy)
            If lDist = 2 Or lDist = 4 Then
                pvSetModuleUnbounded(sQrCode, 3 + lDx, 3 + lDy, False)
                pvSetModuleUnbounded(sQrCode, lQrSize - 4 + lDx, 3 + lDy, False)
                pvSetModuleUnbounded(sQrCode, 3 + lDx, lQrSize - 4 + lDy, False)
            End If
        Next
    Next
    Dim baAlignPatPos(0 To 6) As UByte
    Dim lNumAlign As Long = pvGetAlignmentPatternPositions(lVersion, baAlignPatPos())
    For lIdx As Long = 0 To lNumAlign - 1
        For lJdx As Long = 0 To lNumAlign - 1
            If (lIdx = 0 AndAlso lJdx = 0) OrElse (lIdx = 0 AndAlso lJdx = lNumAlign - 1) OrElse (lIdx = lNumAlign - 1 AndAlso lJdx = 0) Then
            Else
                For lDy As Long = -1 To 1
                    For lDx As Long = -1 To 1
                        pvSetModuleBounded(sQrCode, baAlignPatPos(lIdx) + lDx, baAlignPatPos(lJdx) + lDy, (lDx = 0 AndAlso lDy = 0))
                    Next
                Next
            End If
        Next
    Next
    If lVersion >= 7 Then
        Dim lRem As Long = lVersion
        For lIdx As Long = 0 To 11
            lRem = (lRem * 2) Xor ((lRem \ LNG_POW2(11)) * &H1F25)
        Next
        Dim lBits As Long = lVersion * LNG_POW2(12) Or lRem
        For lIdx As Long = 0 To 5
            For lJdx As Long = 0 To 2
                Dim lKdx As Long = lQrSize - 11 + lJdx
                Dim bIsDark As Boolean = ((lBits And 1) <> 0)
                pvSetModuleBounded(sQrCode, lKdx, lIdx, bIsDark)
                pvSetModuleBounded(sQrCode, lIdx, lKdx, bIsDark)
                lBits = lBits \ 2
            Next
        Next
    End If
End Sub

Private Sub pvDrawFormatBits(ByVal eEcl As Long, ByVal lMask As Long, ByRef sQrCode As String)
    Dim lData As Long = ECC_FORMAT_BITS(eEcl) * 8 Or lMask
    Dim lRem As Long = lData
    For lIdx As Long = 0 To 9
        lRem = (lRem * 2) Xor ((lRem \ LNG_POW2(9)) * &H537)
    Next
    Dim lBits As Long = (lData * LNG_POW2(10) Or lRem) Xor &H5412
    For lIdx As Long = 0 To 5
        pvSetModuleBounded(sQrCode, 8, lIdx, pvGetBit(lBits, lIdx))
    Next
    pvSetModuleBounded(sQrCode, 8, 7, pvGetBit(lBits, 6))
    pvSetModuleBounded(sQrCode, 8, 8, pvGetBit(lBits, 7))
    pvSetModuleBounded(sQrCode, 7, 8, pvGetBit(lBits, 8))
    For lIdx As Long = 9 To 14
        pvSetModuleBounded(sQrCode, 14 - lIdx, 8, pvGetBit(lBits, lIdx))
    Next
    Dim lQrSize As Long = Asc(sQrCode, 1)
    For lIdx As Long = 0 To 7
        pvSetModuleBounded(sQrCode, lQrSize - 1 - lIdx, 8, pvGetBit(lBits, lIdx))
    Next
    For lIdx As Long = 8 To 14
        pvSetModuleBounded(sQrCode, 8, lQrSize - 15 + lIdx, pvGetBit(lBits, lIdx))
    Next
    pvSetModuleBounded(sQrCode, 8, lQrSize - 8, True)
End Sub

Private Sub pvDrawCodewords(baData() As UByte, ByRef sQrCode As String)
    Dim lQrSize As Long = Asc(sQrCode, 1)
    Dim lBitLen As Long = (UBound(baData) + 1) * 8
    Dim lIdx As Long = 0
    For lRight As Long = lQrSize - 1 To 1 Step -2
        If lRight = 6 Then lRight = 5
        For lVert As Long = 0 To lQrSize - 1
            For lJdx As Long = 0 To 1
                Dim lX As Long = lRight - lJdx
                Dim lY As Long
                If ((lRight + 1) And 2) = 0 Then lY = lQrSize - 1 - lVert Else lY = lVert
                If (Not pvGetModuleBounded(sQrCode, lX, lY)) AndAlso (lIdx < lBitLen) Then
                    pvSetModuleBounded(sQrCode, lX, lY, pvGetBit(baData(lIdx \ 8), 7 - (lIdx And 7)))
                    lIdx += 1
                End If
            Next
        Next
    Next
End Sub

Private Sub pvApplyMask(ByRef sFuncMods As String, ByRef sQrCode As String, ByVal lMask As Long)
    Dim lQrSize As Long = Asc(sQrCode, 1)
    For lY As Long = 0 To lQrSize - 1
        For lX As Long = 0 To lQrSize - 1
            If Not pvGetModuleBounded(sFuncMods, lX, lY) Then
                Dim bInvert As Boolean
                Select Case lMask
                Case 0: bInvert = ((lX + lY) Mod 2 = 0)
                Case 1: bInvert = (lY Mod 2 = 0)
                Case 2: bInvert = (lX Mod 3 = 0)
                Case 3: bInvert = ((lX + lY) Mod 3 = 0)
                Case 4: bInvert = ((lX \ 3 + lY \ 2) Mod 2 = 0)
                Case 5: bInvert = ((lX * lY Mod 2 + lX * lY Mod 3) = 0)
                Case 6: bInvert = ((lX * lY Mod 2 + lX * lY Mod 3) Mod 2 = 0)
                Case 7: bInvert = (((lX + lY) Mod 2 + lX * lY Mod 3) Mod 2 = 0)
                End Select
                If bInvert Then
                    pvSetModuleBounded(sQrCode, lX, lY, Not pvGetModuleBounded(sQrCode, lX, lY))
                End If
            End If
        Next
    Next
End Sub

'=========================================================================
' 掩码罚分
'=========================================================================
Private Sub pvFinderPenaltyAddHistory(ByVal lCurrentRunLength As Long, aRunHistory() As Long, ByVal lQrSize As Long)
    If aRunHistory(0) = 0 Then lCurrentRunLength += lQrSize
    For lIdx As Long = 6 To 1 Step -1
        aRunHistory(lIdx) = aRunHistory(lIdx - 1)
    Next
    aRunHistory(0) = lCurrentRunLength
End Sub

Private Function pvFinderPenaltyCountPatterns(aRunHistory() As Long, ByVal lQrSize As Long) As Long
    Dim lN As Long = aRunHistory(1)
    Dim bCore As Boolean = (lN > 0 AndAlso aRunHistory(2) = lN AndAlso aRunHistory(3) = lN * 3 AndAlso aRunHistory(4) = lN AndAlso aRunHistory(5) = lN)
    Dim lCount As Long = 0
    If bCore AndAlso aRunHistory(0) >= lN * 4 AndAlso aRunHistory(6) >= lN Then lCount += 1
    If bCore AndAlso aRunHistory(6) >= lN * 4 AndAlso aRunHistory(0) >= lN Then lCount += 1
    Return lCount
End Function

Private Function pvFinderPenaltyTerminateAndCount(ByVal bCurrentRunColor As Boolean, ByVal lCurrentRunLength As Long, aRunHistory() As Long, ByVal lQrSize As Long) As Long
    If bCurrentRunColor Then
        pvFinderPenaltyAddHistory(lCurrentRunLength, aRunHistory(), lQrSize)
        lCurrentRunLength = 0
    End If
    lCurrentRunLength += lQrSize
    pvFinderPenaltyAddHistory(lCurrentRunLength, aRunHistory(), lQrSize)
    Return pvFinderPenaltyCountPatterns(aRunHistory(), lQrSize)
End Function

Private Function pvGetPenaltyScore(ByRef sQrCode As String) As Long
    Dim lQrSize As Long = Asc(sQrCode, 1)
    Dim lScore As Long = 0
    Dim aRunHistory(0 To 6) As Long
    '--- 行方向
    For lY As Long = 0 To lQrSize - 1
        Dim bRunColor As Boolean = False
        Dim lRun As Long = 0
        For lIdx As Long = 0 To 6
            aRunHistory(lIdx) = 0
        Next
        For lX As Long = 0 To lQrSize - 1
            If pvGetModuleBounded(sQrCode, lX, lY) = bRunColor Then
                lRun += 1
                If lRun = 5 Then
                    lScore += PENALTY_N1
                ElseIf lRun > 5 Then
                    lScore += 1
                End If
            Else
                pvFinderPenaltyAddHistory(lRun, aRunHistory(), lQrSize)
                If Not bRunColor Then
                    lScore += pvFinderPenaltyCountPatterns(aRunHistory(), lQrSize) * PENALTY_N3
                End If
                bRunColor = pvGetModuleBounded(sQrCode, lX, lY)
                lRun = 1
            End If
        Next
        lScore += pvFinderPenaltyTerminateAndCount(bRunColor, lRun, aRunHistory(), lQrSize) * PENALTY_N3
    Next
    '--- 列方向
    For lX As Long = 0 To lQrSize - 1
        Dim bRunColor As Boolean = False
        Dim lRun As Long = 0
        For lIdx As Long = 0 To 6
            aRunHistory(lIdx) = 0
        Next
        For lY As Long = 0 To lQrSize - 1
            If pvGetModuleBounded(sQrCode, lX, lY) = bRunColor Then
                lRun += 1
                If lRun = 5 Then
                    lScore += PENALTY_N1
                ElseIf lRun > 5 Then
                    lScore += 1
                End If
            Else
                pvFinderPenaltyAddHistory(lRun, aRunHistory(), lQrSize)
                If Not bRunColor Then
                    lScore += pvFinderPenaltyCountPatterns(aRunHistory(), lQrSize) * PENALTY_N3
                End If
                bRunColor = pvGetModuleBounded(sQrCode, lX, lY)
                lRun = 1
            End If
        Next
        lScore += pvFinderPenaltyTerminateAndCount(bRunColor, lRun, aRunHistory(), lQrSize) * PENALTY_N3
    Next
    '--- 2x2 同色块
    For lY As Long = 0 To lQrSize - 2
        For lX As Long = 0 To lQrSize - 2
            Dim bColor As Boolean = pvGetModuleBounded(sQrCode, lX, lY)
            If (bColor = pvGetModuleBounded(sQrCode, lX + 1, lY)) AndAlso _
               (bColor = pvGetModuleBounded(sQrCode, lX, lY + 1)) AndAlso _
               (bColor = pvGetModuleBounded(sQrCode, lX + 1, lY + 1)) Then
                lScore += PENALTY_N2
            End If
        Next
    Next
    '--- 黑白比例
    Dim lDark As Long = 0
    For lY As Long = 0 To lQrSize - 1
        For lX As Long = 0 To lQrSize - 1
            If pvGetModuleBounded(sQrCode, lX, lY) Then lDark += 1
        Next
    Next
    Dim lTotal As Long = lQrSize * lQrSize
    Dim lK As Long = ((Abs(lDark * 20 - lTotal * 10) + lTotal - 1) \ lTotal) - 1
    lScore += lK * PENALTY_N4
    Return lScore
End Function

'=========================================================================
' Reed-Solomon 纠错
'=========================================================================
Private Function pvReedSolomonMultiply(ByVal bX As UByte, ByVal bY As UByte) As UByte
    Dim bResult As UByte = 0
    For lIdx As Long = 7 To 0 Step -1
        Dim lTemp As Long = 0
        If (bResult And &H80) <> 0 Then lTemp = &H11D
        bResult = CUByte(((CUInt(bResult) * 2) Xor CUInt(lTemp)) And &HFF)
        If (bY And LNG_POW2(lIdx)) <> 0 Then bResult = CUByte(CUInt(bResult) Xor CUInt(bX))
    Next
    Return bResult
End Function

Private Sub pvReedSolomonComputeDivisor(ByVal lDegree As Long, baResult() As UByte)
    ReDim baResult(0 To lDegree - 1)
    baResult(lDegree - 1) = 1
    Dim lRoot As Long = 1
    For lIdx As Long = 0 To lDegree - 1
        For lJdx As Long = 0 To lDegree - 1
            baResult(lJdx) = pvReedSolomonMultiply(baResult(lJdx), CUByte(lRoot))
            If lJdx + 1 < lDegree Then
                baResult(lJdx) = CUByte(CUInt(baResult(lJdx)) Xor CUInt(baResult(lJdx + 1)))
            End If
        Next
        lRoot = pvReedSolomonMultiply(CUByte(lRoot), 2)
    Next
End Sub

Private Sub pvReedSolomonComputeRemainder(ByVal sData As String, ByVal lDataPos As Long, ByVal lDataSize As Long, _
                                          baGen() As UByte, ByVal lDegree As Long, baResult() As UByte)
    ReDim baResult(0 To lDegree - 1)
    Dim lJdx As Long
    For lIdx As Long = lDataPos To lDataPos + lDataSize - 1
        Dim bFactor As UByte = CUByte(CUInt(pvStrByte(sData, lIdx)) Xor CUInt(baResult(0)))
        For lJdx = 0 To lDegree - 2
            baResult(lJdx) = CUByte(CUInt(baResult(lJdx + 1)) Xor CUInt(pvReedSolomonMultiply(baGen(lJdx), bFactor)))
        Next
        baResult(lDegree - 1) = pvReedSolomonMultiply(baGen(lJdx), bFactor)
    Next
End Sub

'=========================================================================
' 容量计算 / ECC 与交织
'=========================================================================
Private Function pvGetNumRawDataModules(ByVal lVersion As Long) As Long
    Dim lResult As Long = (16 * lVersion + 128) * lVersion + 64
    If lVersion >= 2 Then
        Dim lNumAlign As Long = lVersion \ 7 + 2
        lResult -= (25 * lNumAlign - 10) * lNumAlign - 55
        If lVersion >= 7 Then lResult -= 36
    End If
    Return lResult
End Function

Private Function pvGetNumDataCodewords(ByVal lVersion As Long, ByVal eEcl As Long) As Long
    Return pvGetNumRawDataModules(lVersion) \ 8 - _
           ECC_CODEWORDS_PER_BLOCK(eEcl, lVersion) * NUM_ERROR_CORRECTION_BLOCKS(eEcl, lVersion)
End Function

Private Sub pvAddEccAndInterleave(ByVal sData As String, ByVal lVersion As Long, ByVal eEcl As Long, baResult() As UByte)
    Dim lNumBlocks As Long = NUM_ERROR_CORRECTION_BLOCKS(eEcl, lVersion)
    Dim lBlockEccLen As Long = ECC_CODEWORDS_PER_BLOCK(eEcl, lVersion)
    Dim lRawCodewords As Long = pvGetNumRawDataModules(lVersion) \ 8
    Dim lDataLen As Long = pvGetNumDataCodewords(lVersion, eEcl)
    Dim lNumShortBlocks As Long = lNumBlocks - lRawCodewords Mod lNumBlocks
    Dim lShortBlockDataLen As Long = lRawCodewords \ lNumBlocks - lBlockEccLen
    ReDim baResult(0 To lDataLen + lBlockEccLen * lNumBlocks - 1)
    Dim baDiv() As UByte
    pvReedSolomonComputeDivisor(lBlockEccLen, baDiv())
    Dim baEcc() As UByte
    Dim lBlockPos As Long = 0
    For lIdx As Long = 0 To lNumBlocks - 1
        Dim lBlockLen As Long = lShortBlockDataLen
        If lIdx >= lNumShortBlocks Then lBlockLen += 1
        pvReedSolomonComputeRemainder(sData, lBlockPos, lBlockLen, baDiv(), lBlockEccLen, baEcc())
        Dim lKdx As Long = lIdx
        For lJdx As Long = 0 To lBlockLen - 1
            If lJdx = lShortBlockDataLen Then lKdx -= lNumShortBlocks
            baResult(lKdx) = pvStrByte(sData, lBlockPos + lJdx)
            lKdx += lNumBlocks
        Next
        lKdx = lDataLen + lIdx
        For lJdx As Long = 0 To lBlockEccLen - 1
            baResult(lKdx) = baEcc(lJdx)
            lKdx += lNumBlocks
        Next
        lBlockPos += lBlockLen
    Next
End Sub

'=========================================================================
' 段(Segment)辅助
'=========================================================================
Private Function pvChoose3(ByVal lIndex As Long, ByVal v1 As Long, ByVal v2 As Long, ByVal v3 As Long) As Long
    If lIndex <= 1 Then Return v1
    If lIndex = 2 Then Return v2
    Return v3
End Function

Private Function pvNumCharCountBits(ByVal eMode As QRCodegenMode, ByVal lVersion As Long) As Long
    Dim lIndex As Long = (lVersion + 7) \ 17 + 1
    Select Case eMode
    Case QRCodegenMode_NUMERIC:      Return pvChoose3(lIndex, 10, 12, 14)
    Case QRCodegenMode_ALPHANUMERIC: Return pvChoose3(lIndex, 9, 11, 13)
    Case QRCodegenMode_BYTE:         Return pvChoose3(lIndex, 8, 16, 16)
    Case QRCodegenMode_KANJI:        Return pvChoose3(lIndex, 0, 10, 12)
    Case QRCodegenMode_ECI:          Return 0
    End Select
    Return 0
End Function

Private Function pvCalcSegmentBitLength(ByVal eMode As QRCodegenMode, ByVal lNumChars As Long) As Long
    If lNumChars > INT16_MAX Then Return -1
    Dim lResult As Long = lNumChars
    Select Case eMode
    Case QRCodegenMode_NUMERIC:      lResult = (lResult * 10 + 2) \ 3
    Case QRCodegenMode_ALPHANUMERIC: lResult = (lResult * 11 + 1) \ 2
    Case QRCodegenMode_BYTE:         lResult = lResult * 8
    Case QRCodegenMode_KANJI:        lResult = lResult * 13
    Case QRCodegenMode_ECI:          lResult = 3 * 8
    End Select
    If lResult > INT16_MAX Then Return -1
    Return lResult
End Function

Private Function pvGetBufferLenForVersion(ByVal lVersion As Long) As Long
    Dim lQrSize As Long = lVersion * 4 + 17
    Return (lQrSize * lQrSize + 7) \ 8 + 1
End Function

Private Sub pvAppendBitsToBuffer(ByVal lVal As Long, ByVal lNumBits As Long, ByRef sBuffer As String, ByRef lBitLen As Long)
    Dim lNeed As Long = (lBitLen + lNumBits + 7) \ 8
    If lNeed > Len(sBuffer) Then sBuffer &= String(lNeed - Len(sBuffer), 0)
    Dim p As UByte Ptr = CPtr(UByte Ptr, StrPtr(sBuffer))
    For lIdx As Long = lNumBits - 1 To 0 Step -1
        If (lVal And LNG_POW2(lIdx)) <> 0 Then
            p[lBitLen \ 8] = CUByte(CUInt(p[lBitLen \ 8]) Or CUInt(LNG_POW2(7 - (lBitLen And 7))))
        End If
        lBitLen += 1
    Next
End Sub

Private Function pvGetTotalBits(uSegments() As QRCodegenSegment, ByVal lVersion As Long) As Long
    Dim lTotal As Long = 0
    For lIdx As Long = 0 To UBound(uSegments)
        Dim lCcBits As Long = pvNumCharCountBits(uSegments(lIdx).Mode, lVersion)
        If uSegments(lIdx).NumChars >= LNG_POW2(lCcBits) Then Return -1
        lTotal += 4 + lCcBits + uSegments(lIdx).BitLength
        If lTotal > INT16_MAX Then Return -1
    Next
    Return lTotal
End Function

Private Function pvIsAscii(ByVal sText As String) As Boolean
    Dim p As UByte Ptr = CPtr(UByte Ptr, StrPtr(sText))
    For lIdx As Long = 0 To Len(sText) - 1
        If p[lIdx] >= &H80 Then Return False
    Next
    Return True
End Function

'=========================================================================
' 公共 API：段构造
'=========================================================================
Public Function QRCodegenIsNumeric(ByVal sText As String) As Boolean
    If Len(sText) = 0 Then Return False
    For lIdx As Long = 1 To Len(sText)
        Dim c As Long = Asc(sText, lIdx)
        If c < 48 OrElse c > 57 Then Return False
    Next
    Return True
End Function

Public Function QRCodegenIsAlphanumeric(ByVal sText As String) As Boolean
    For lIdx As Long = 1 To Len(sText)
        If InStr(ALPHANUMERIC_CHARSET, Mid(sText, lIdx, 1)) = 0 Then Return False
    Next
    Return True
End Function

Public Function QRCodegenCalcSegmentBufferSize(ByVal eMode As QRCodegenMode, ByVal lNumChars As Long) As Long
    Dim lSize As Long = pvCalcSegmentBitLength(eMode, lNumChars)
    If lSize = -1 Then Return LONG_MAX
    Return (lSize + 7) \ 8
End Function

Public Function QRCodegenMakeBytes(baData() As UByte) As QRCodegenSegment
    Dim seg As QRCodegenSegment
    seg.Mode = QRCodegenMode_BYTE
    seg.NumChars = UBound(baData) + 1
    seg.BitLength = pvCalcSegmentBitLength(QRCodegenMode_BYTE, seg.NumChars)
    If seg.NumChars > 0 Then
        seg.Data = String(seg.NumChars, 0)
        Dim p As UByte Ptr = CPtr(UByte Ptr, StrPtr(seg.Data))
        For lIdx As Long = 0 To seg.NumChars - 1
            p[lIdx] = baData(lIdx)
        Next
    End If
    Return seg
End Function

Public Function QRCodegenMakeBytesStr(ByVal sData As String) As QRCodegenSegment
    Dim seg As QRCodegenSegment
    seg.Mode = QRCodegenMode_BYTE
    seg.NumChars = Len(sData)
    seg.BitLength = pvCalcSegmentBitLength(QRCodegenMode_BYTE, seg.NumChars)
    seg.Data = sData
    Return seg
End Function

Public Function QRCodegenMakeNumeric(ByVal sDigits As String) As QRCodegenSegment
    Dim seg As QRCodegenSegment
    seg.Mode = QRCodegenMode_NUMERIC
    seg.NumChars = Len(sDigits)
    Dim As Long lAccumData = 0, lAccumCount = 0
    For lIdx As Long = 1 To Len(sDigits)
        lAccumData = lAccumData * 10 + (Asc(sDigits, lIdx) - 48)
        lAccumCount += 1
        If lAccumCount = 3 Then
            pvAppendBitsToBuffer(lAccumData, 10, seg.Data, seg.BitLength)
            lAccumData = 0
            lAccumCount = 0
        End If
    Next
    If lAccumCount > 0 Then
        pvAppendBitsToBuffer(lAccumData, lAccumCount * 3 + 1, seg.Data, seg.BitLength)
    End If
    Return seg
End Function

Public Function QRCodegenMakeAlphanumeric(ByVal sText As String) As QRCodegenSegment
    Dim seg As QRCodegenSegment
    seg.Mode = QRCodegenMode_ALPHANUMERIC
    seg.NumChars = Len(sText)
    Dim As Long lAccumData = 0, lAccumCount = 0
    For lIdx As Long = 1 To Len(sText)
        lAccumData = lAccumData * 45 + (InStr(ALPHANUMERIC_CHARSET, Mid(sText, lIdx, 1)) - 1)
        lAccumCount += 1
        If lAccumCount = 2 Then
            pvAppendBitsToBuffer(lAccumData, 11, seg.Data, seg.BitLength)
            lAccumData = 0
            lAccumCount = 0
        End If
    Next
    If lAccumCount > 0 Then
        pvAppendBitsToBuffer(lAccumData, 6, seg.Data, seg.BitLength)
    End If
    Return seg
End Function

Public Function QRCodegenMakeEci(ByVal lAssignVal As Long) As QRCodegenSegment
    Dim seg As QRCodegenSegment
    seg.Mode = QRCodegenMode_ECI
    If lAssignVal < 0 Then Return seg
    If lAssignVal < &H80 Then
        pvAppendBitsToBuffer(lAssignVal, 8, seg.Data, seg.BitLength)
    ElseIf lAssignVal < &H4000 Then
        pvAppendBitsToBuffer(2, 2, seg.Data, seg.BitLength)
        pvAppendBitsToBuffer(lAssignVal, 14, seg.Data, seg.BitLength)
    ElseIf lAssignVal < 1000000 Then
        pvAppendBitsToBuffer(6, 3, seg.Data, seg.BitLength)
        pvAppendBitsToBuffer(lAssignVal \ 1024, 11, seg.Data, seg.BitLength)
        pvAppendBitsToBuffer(lAssignVal And &H3FF, 10, seg.Data, seg.BitLength)
    End If
    Return seg
End Function

'=========================================================================
' 公共 API：编码
'=========================================================================
Public Function QRCodegenEncodeSegments(uSegments() As QRCodegenSegment, ByRef sQrCode As String, _
                                        ByVal eEcl As Long = QRCodegenEcc_LOW, _
                                        ByVal lMinVersion As Long = VERSION_MIN, _
                                        ByVal lMaxVersion As Long = VERSION_MAX, _
                                        ByVal lMask As Long = QRCodegenMask_AUTO, _
                                        ByVal bBoostEcl As Boolean = True) As Boolean
    pvInit()
    '--- 寻找最小可用版本
    Dim As Long lVersion, lDataUsedBits, lDataCapacityBits
    For lVersion = lMinVersion To lMaxVersion
        lDataCapacityBits = pvGetNumDataCodewords(lVersion, eEcl) * 8
        lDataUsedBits = pvGetTotalBits(uSegments(), lVersion)
        If lDataUsedBits <> -1 AndAlso lDataUsedBits <= lDataCapacityBits Then Exit For
        If lVersion >= lMaxVersion Then
            sQrCode = ""
            Return False
        End If
    Next
    '--- 在容量允许时提升纠错等级
    If bBoostEcl Then
        For lIdx As Long = QRCodegenEcc_MEDIUM To QRCodegenEcc_HIGH
            If lDataUsedBits <= pvGetNumDataCodewords(lVersion, lIdx) * 8 Then eEcl = lIdx
        Next
    End If
    '--- 拼接各段生成数据位流
    Dim sData As String = String(pvGetBufferLenForVersion(lVersion), 0)
    Dim lBitLen As Long = 0
    For lIdx As Long = 0 To UBound(uSegments)
        pvAppendBitsToBuffer(CLng(uSegments(lIdx).Mode), 4, sData, lBitLen)
        pvAppendBitsToBuffer(uSegments(lIdx).NumChars, pvNumCharCountBits(uSegments(lIdx).Mode, lVersion), sData, lBitLen)
        For lJdx As Long = 0 To uSegments(lIdx).BitLength - 1
            Dim lBitVal As Long = 0
            If (pvStrByte(uSegments(lIdx).Data, lJdx \ 8) And LNG_POW2(7 - (lJdx And 7))) <> 0 Then lBitVal = 1
            pvAppendBitsToBuffer(lBitVal, 1, sData, lBitLen)
        Next
    Next
    '--- 终止符与补齐
    lDataCapacityBits = pvGetNumDataCodewords(lVersion, eEcl) * 8
    Dim lTerminatorBits As Long = lDataCapacityBits - lBitLen
    If lTerminatorBits > 4 Then lTerminatorBits = 4
    pvAppendBitsToBuffer(0, lTerminatorBits, sData, lBitLen)
    pvAppendBitsToBuffer(0, (8 - (lBitLen And 7)) And 7, sData, lBitLen)
    Dim lPadByte As Long = &HEC
    Do While lBitLen < lDataCapacityBits
        pvAppendBitsToBuffer(lPadByte, 8, sData, lBitLen)
        lPadByte = lPadByte Xor (&HEC Xor &H11)
    Loop
    '--- ECC、交织并绘制码字
    Dim baTemp() As UByte
    pvAddEccAndInterleave(sData, lVersion, eEcl, baTemp())
    pvInitializeFunctionModules(lVersion, sQrCode)
    pvDrawCodewords(baTemp(), sQrCode)
    pvDrawLightFunctionModules(lVersion, sQrCode)
    Dim sFuncMods As String
    pvInitializeFunctionModules(lVersion, sFuncMods)
    '--- 掩码
    If lMask = QRCodegenMask_AUTO Then
        Dim lMinPenalty As Long = LONG_MAX
        For lIdx As Long = QRCodegenMask_0 To QRCodegenMask_7
            pvApplyMask(sFuncMods, sQrCode, lIdx)
            pvDrawFormatBits(eEcl, lIdx, sQrCode)
            Dim lPenalty As Long = pvGetPenaltyScore(sQrCode)
            If lPenalty < lMinPenalty Then
                lMask = lIdx
                lMinPenalty = lPenalty
            End If
            pvApplyMask(sFuncMods, sQrCode, lIdx)   '--- XOR 还原
        Next
    End If
    pvApplyMask(sFuncMods, sQrCode, lMask)
    pvDrawFormatBits(eEcl, lMask, sQrCode)
    Return True
End Function

'--- 文本编码（sText 按 UTF-8 字节处理；源文件保存为 UTF-8 时中文可直接传入）
Public Function QRCodegenEncode(ByVal sText As String, ByRef sQrCode As String, _
                                ByVal eEcl As Long = QRCodegenEcc_LOW, _
                                ByVal lMinVersion As Long = VERSION_MIN, _
                                ByVal lMaxVersion As Long = VERSION_MAX, _
                                ByVal lMask As Long = QRCodegenMask_AUTO, _
                                ByVal bBoostEcl As Boolean = True) As Boolean
    Const ECI_CHARSET_UTF8 As Long = 26
    pvInit()
    Dim lDataLen As Long = Len(sText)
    If lDataLen = 0 Then
        Dim uSegments0() As QRCodegenSegment
        Return QRCodegenEncodeSegments(uSegments0(), sQrCode, eEcl, lMinVersion, lMaxVersion, lMask, bBoostEcl)
    End If
    Dim lBufLen As Long = pvGetBufferLenForVersion(lMaxVersion)
    If QRCodegenIsNumeric(sText) Then
        If QRCodegenCalcSegmentBufferSize(QRCodegenMode_NUMERIC, lDataLen) > lBufLen Then
            sQrCode = "" : Return False
        End If
        Dim uSegments1(0 To 0) As QRCodegenSegment
        uSegments1(0) = QRCodegenMakeNumeric(sText)
        Return QRCodegenEncodeSegments(uSegments1(), sQrCode, eEcl, lMinVersion, lMaxVersion, lMask, bBoostEcl)
    End If
    If QRCodegenIsAlphanumeric(sText) Then
        If QRCodegenCalcSegmentBufferSize(QRCodegenMode_ALPHANUMERIC, lDataLen) > lBufLen Then
            sQrCode = "" : Return False
        End If
        Dim uSegments2(0 To 0) As QRCodegenSegment
        uSegments2(0) = QRCodegenMakeAlphanumeric(sText)
        Return QRCodegenEncodeSegments(uSegments2(), sQrCode, eEcl, lMinVersion, lMaxVersion, lMask, bBoostEcl)
    End If
    '--- 字节模式；含非 ASCII 时加 UTF-8 ECI 头
    Dim uSegments3() As QRCodegenSegment
    If pvIsAscii(sText) Then
        ReDim uSegments3(0 To 0)
    Else
        ReDim uSegments3(0 To 1)
        uSegments3(0) = QRCodegenMakeEci(ECI_CHARSET_UTF8)
    End If
    If QRCodegenCalcSegmentBufferSize(QRCodegenMode_BYTE, lDataLen) > lBufLen Then
        sQrCode = "" : Return False
    End If
    uSegments3(UBound(uSegments3)) = QRCodegenMakeBytesStr(sText)
    Return QRCodegenEncodeSegments(uSegments3(), sQrCode, eEcl, lMinVersion, lMaxVersion, lMask, bBoostEcl)
End Function

'--- 字节数组编码
Public Function QRCodegenEncodeBytes(baData() As UByte, ByRef sQrCode As String, _
                                     ByVal eEcl As Long = QRCodegenEcc_LOW, _
                                     ByVal lMinVersion As Long = VERSION_MIN, _
                                     ByVal lMaxVersion As Long = VERSION_MAX, _
                                     ByVal lMask As Long = QRCodegenMask_AUTO, _
                                     ByVal bBoostEcl As Boolean = True) As Boolean
    pvInit()
    If UBound(baData) < 0 Then
        Dim uSegments0() As QRCodegenSegment
        Return QRCodegenEncodeSegments(uSegments0(), sQrCode, eEcl, lMinVersion, lMaxVersion, lMask, bBoostEcl)
    End If
    If QRCodegenCalcSegmentBufferSize(QRCodegenMode_BYTE, UBound(baData) + 1) > pvGetBufferLenForVersion(lMaxVersion) Then
        sQrCode = "" : Return False
    End If
    Dim uSegments1(0 To 0) As QRCodegenSegment
    uSegments1(0) = QRCodegenMakeBytes(baData())
    Return QRCodegenEncodeSegments(uSegments1(), sQrCode, eEcl, lMinVersion, lMaxVersion, lMask, bBoostEcl)
End Function

#if defined(__FB_WINDOWS__) OrElse defined(__FB_WIN32__)
'--- Unicode(WString) 文本编码：内部转 UTF-8（等价于 VB6 版对 Unicode 字符串的处理）
Public Function QRCodegenEncodeW(ByRef wsText As WString, ByRef sQrCode As String, _
                                 ByVal eEcl As Long = QRCodegenEcc_LOW, _
                                 ByVal lMinVersion As Long = VERSION_MIN, _
                                 ByVal lMaxVersion As Long = VERSION_MAX, _
                                 ByVal lMask As Long = QRCodegenMask_AUTO, _
                                 ByVal bBoostEcl As Boolean = True) As Boolean
    Const LOCAL_CP_UTF8 As Long = 65001
    Dim sUtf8 As String
    Dim lSize As Long = WideCharToMultiByte(LOCAL_CP_UTF8, 0, @wsText, Len(wsText), NULL, 0, NULL, NULL)
    If lSize > 0 Then
        sUtf8 = String(lSize, 0)
        WideCharToMultiByte(LOCAL_CP_UTF8, 0, @wsText, Len(wsText), StrPtr(sUtf8), lSize, NULL, NULL)
    End If
    Return QRCodegenEncode(sUtf8, sQrCode, eEcl, lMinVersion, lMaxVersion, lMask, bBoostEcl)
End Function
#endif

'=========================================================================
' 公共 API：查询
'=========================================================================
Public Function QRCodegenGetSize(ByVal sQrCode As String) As Long
    If Len(sQrCode) > 0 Then Return Asc(sQrCode, 1)
    Return 0
End Function

Public Function QRCodegenGetModule(ByVal sQrCode As String, ByVal lX As Long, ByVal lY As Long) As Boolean
    Dim lQrSize As Long = QRCodegenGetSize(sQrCode)
    If lQrSize > 0 AndAlso lX >= 0 AndAlso lX < lQrSize AndAlso lY >= 0 AndAlso lY < lQrSize Then
        Return pvGetModuleBounded(sQrCode, lX, lY)
    End If
    Return False
End Function

Public Function QRCodegenDebugDump(ByVal sQrCode As String) As String
    Dim lQrSize As Long = QRCodegenGetSize(sQrCode)
    If lQrSize = 0 Then Return ""
    Dim sResult As String
    For lY As Long = 0 To lQrSize - 1
        Dim sLine As String
        For lX As Long = 0 To lQrSize - 1
            If QRCodegenGetModule(sQrCode, lX, lY) Then sLine &= "##" Else sLine &= "  "
        Next
        sResult &= RTrim(sLine) & !"\n"
    Next
    Return sResult
End Function

'=========================================================================
' 渲染：软件光栅化为 24bpp 位图（顶向下，行 4 字节对齐）
'=========================================================================
Private Sub pvRenderPixels(ByVal sQrCode As String, _
                           ByVal lModuleSize As Long, ByVal lMargin As Long, _
                           ByVal lForeColor As Long, ByVal lBackColor As Long, _
                           ByRef sPixels As String, ByRef lStride As Long, ByRef lSize As Long)
    sPixels = "" : lStride = 0 : lSize = 0
    Dim lQrSize As Long = QRCodegenGetSize(sQrCode)
    If lQrSize = 0 Or lModuleSize <= 0 Or lMargin < 0 Then Return
    lSize = (lQrSize + 2 * lMargin) * lModuleSize
    lStride = (lSize * 3 + 3) And Not 3
    '--- 展开模块矩阵
    Dim aMods() As UByte
    ReDim aMods(0 To lQrSize * lQrSize - 1)
    For lY As Long = 0 To lQrSize - 1
        For lX As Long = 0 To lQrSize - 1
            If pvGetModuleBounded(sQrCode, lX, lY) Then aMods(lY * lQrSize + lX) = 1
        Next
    Next
    '--- 颜色（&HBBGGRR -> R/G/B）
    Dim As UByte fgR = CUByte(CUInt(lForeColor) And &HFF)
    Dim As UByte fgG = CUByte((CUInt(lForeColor) Shr 8) And &HFF)
    Dim As UByte fgB = CUByte((CUInt(lForeColor) Shr 16) And &HFF)
    Dim As UByte bkgR = CUByte(CUInt(lBackColor) And &HFF)
    Dim As UByte bkgG = CUByte((CUInt(lBackColor) Shr 8) And &HFF)
    Dim As UByte bkgB = CUByte((CUInt(lBackColor) Shr 16) And &HFF)
    sPixels = String(lStride * lSize, 0)
    Dim sLine As String = String(lStride, 0)
    For lMy As Long = -lMargin To lQrSize + lMargin - 1
        Dim pLine As UByte Ptr = CPtr(UByte Ptr, StrPtr(sLine))
        Dim lPixX As Long = 0
        For lMx As Long = -lMargin To lQrSize + lMargin - 1
            Dim bDark As Boolean = (lMx >= 0 AndAlso lMx < lQrSize AndAlso lMy >= 0 AndAlso lMy < lQrSize)
            If bDark Then bDark = (aMods(lMy * lQrSize + lMx) <> 0)
            Dim As UByte cR, cG, cB
            If bDark Then
                cR = fgR : cG = fgG : cB = fgB
            Else
                cR = bkgR : cG = bkgG : cB = bkgB
            End If
            For k As Long = 0 To lModuleSize - 1
                pLine[lPixX * 3 + 0] = cB
                pLine[lPixX * 3 + 1] = cG
                pLine[lPixX * 3 + 2] = cR
                lPixX += 1
            Next
        Next
        Dim lRowStart As Long = (lMy + lMargin) * lModuleSize * lStride
        For k As Long = 0 To lModuleSize - 1
            Mid(sPixels, lRowStart + k * lStride + 1, lStride) = sLine
        Next
    Next
End Sub

'--- 保存为 24 位 BMP 文件（跨平台）
Public Function QRCodegenSaveBmp(ByVal sFileName As String, ByVal sQrCode As String, _
                                 ByVal lModuleSize As Long = 8, _
                                 ByVal lMargin As Long = 4, _
                                 ByVal lForeColor As Long = &H000000, _
                                 ByVal lBackColor As Long = &HFFFFFF) As Boolean
    Dim As String sPixels
    Dim As Long lStride, lSize
    pvRenderPixels(sQrCode, lModuleSize, lMargin, lForeColor, lBackColor, sPixels, lStride, lSize)
    If lSize = 0 Then Return False
    Dim bf As QR_BMPFILEHDR
    Dim bi As QR_BMPINFOHDR
    bf.bfType = &H4D42                                              ' "BM"
    bf.bfSize = CUInt(SizeOf(QR_BMPFILEHDR) + SizeOf(QR_BMPINFOHDR)) + CUInt(lStride) * CUInt(lSize)
    bf.bfOffBits = SizeOf(QR_BMPFILEHDR) + SizeOf(QR_BMPINFOHDR)
    bi.biSize = SizeOf(QR_BMPINFOHDR)
    bi.biWidth = lSize
    bi.biHeight = lSize                                             ' 正数 = 底向上
    bi.biPlanes = 1
    bi.biBitCount = 24
    bi.biCompression = 0                                            ' BI_RGB
    bi.biSizeImage = CUInt(lStride) * CUInt(lSize)
    Dim f As Integer = FreeFile
    If Open(sFileName For Binary Access Write As #f) <> 0 Then Return False
    Put #f, , bf
    Put #f, , bi
    Dim sRow As String
    For lY As Long = lSize - 1 To 0 Step -1                         ' BMP 自底向上写入
        sRow = Mid(sPixels, lY * lStride + 1, lStride)
        Put #f, , sRow
    Next
    Close #f
    Return True
End Function

#if defined(__FB_WINDOWS__) OrElse defined(__FB_WIN32__)
'--- 生成 HBITMAP（对应 VB6 版 QRCodegenBarcode 的 StdPicture，用于 GUI 显示；
'    用完后请 DeleteObject 释放）
Public Function QRCodegenBarcode(ByVal sQrCode As String, _
                                 ByVal lModuleSize As Long = 8, _
                                 ByVal lMargin As Long = 4, _
                                 ByVal lForeColor As Long = &H000000, _
                                 ByVal lBackColor As Long = &HFFFFFF) As HBITMAP
    Dim As String sPixels
    Dim As Long lStride, lSize
    pvRenderPixels(sQrCode, lModuleSize, lMargin, lForeColor, lBackColor, sPixels, lStride, lSize)
    If lSize = 0 Then Return NULL
    Dim bmi As BITMAPINFO
    bmi.bmiHeader.biSize = SizeOf(BITMAPINFOHEADER)
    bmi.bmiHeader.biWidth = lSize
    bmi.bmiHeader.biHeight = -lSize                                 ' 负数 = 顶向下
    bmi.bmiHeader.biPlanes = 1
    bmi.bmiHeader.biBitCount = 24
    bmi.bmiHeader.biCompression = BI_RGB
    bmi.bmiHeader.biSizeImage = CUInt(lStride) * CUInt(lSize)
    Dim pBits As Any Ptr
    Dim hBmp As HBITMAP = CreateDIBSection(NULL, @bmi, DIB_RGB_COLORS, @pBits, NULL, 0)
    If hBmp = NULL Then Return NULL
    MoveMemory(pBits, StrPtr(sPixels), CUInt(lStride) * CUInt(lSize))
    GdiFlush()
    Return hBmp
End Function
#endif

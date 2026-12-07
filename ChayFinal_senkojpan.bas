Attribute VB_Name = "ChayFinal"
Option Explicit

' ============================================================
' BIEN TOAN CUC
' ============================================================
Public dictManuoc                   As Object
Private oldCalc                     As XlCalculation
Public wsCenter                     As Worksheet
Public wsXNT                        As Worksheet
Public wsMAU                        As Worksheet
Public lrXNT                        As Long
Public dictXNT                      As Object
Public dictXNT_UpdateMadinhdanh     As Object
Public arrXNT                       As Variant

' ============================================================
' ENTRY POINT: XUAT NHIEU FOLDER
' ============================================================
Sub xuatdulieu_FAST()
    Dim fso     As Object
    Dim fd      As Object
    Dim fd1     As Object
    Dim duongdan As String

    SpeedOn

    duongdan = ThisWorkbook.Worksheets("Center").Range("E1").Value

    Set fso = CreateObject("Scripting.FileSystemObject")
    Set fd = fso.GetFolder(duongdan)

    For Each fd1 In fd.SubFolders
        Reset_Global
        InitWS
        Call Vasscm_Mot_Folder(fd1.Path)
    Next fd1

    SpeedOff
    MsgBox "Hoan thanh xuat nhieu !!!"
End Sub

' ============================================================
' ENTRY POINT: CHECK 1 FOLDER
' ============================================================
Sub checkitem_FAST()
    Dim duongdan As String

    SpeedOn

    duongdan = ThisWorkbook.Worksheets("Center").Range("E2").Value

    Reset_Global
    InitWS
    Call Vasscm_Mot_Folder(duongdan)

    SpeedOff
    MsgBox "Chuc mung ban da check xong !!!"
End Sub
' ============================================================
' SPEED: bat/tat optimize 1 cho duy nhat
' ============================================================
Private Sub SpeedOn()
    With Application
        oldCalc = .Calculation
        .ScreenUpdating = False
        .EnableEvents = False
        .DisplayAlerts = False
        .Calculation = xlCalculationManual
        .AskToUpdateLinks = False
        .StatusBar = "Dang chay..."
    End With
End Sub

Private Sub SpeedOff()
    With Application
        .ScreenUpdating = True
        .EnableEvents = True
        .DisplayAlerts = True
        .Calculation = oldCalc
        .AskToUpdateLinks = True
        .StatusBar = False
    End With
End Sub

' ============================================================
' RESET BIEN TOAN CUC
' ============================================================
Sub Reset_Global()
    Set dictManuoc = Nothing
    Set wsCenter = Nothing
    Set wsXNT = Nothing
    Set wsMAU = Nothing
    Set dictXNT = Nothing
    Set dictXNT_UpdateMadinhdanh = Nothing
    If IsArray(arrXNT) Then Erase arrXNT
    lrXNT = 0
End Sub

' ============================================================
' INIT WORKSHEETS + DOC arrXNT + BUILD DICT
' Chi goi 1 lan duy nhat truoc khi xu ly folder
' KHONG tra lai SpeedOn/Off o day - de caller quan ly
' ============================================================
Sub InitWS()
    Dim r       As Long
    Dim xKey    As String
    Dim mdKey   As String

    Set wsCenter = ThisWorkbook.Worksheets("Center")
    Set wsXNT = ThisWorkbook.Worksheets("XNT")
    Set wsMAU = ThisWorkbook.Worksheets("MAU")

    Set dictXNT = CreateObject("Scripting.Dictionary")
    Set dictXNT_UpdateMadinhdanh = CreateObject("Scripting.Dictionary")
    dictXNT.CompareMode = vbTextCompare
    dictXNT_UpdateMadinhdanh.CompareMode = vbTextCompare

    lrXNT = wsXNT.Cells(60000, "D").End(xlUp).Row
    If lrXNT < 2 Then Exit Sub

    arrXNT = wsXNT.Range("A1:J" & lrXNT).Value

    For r = 2 To UBound(arrXNT, 1)
        xKey = Trim$(arrXNT(r, 4) & "") & "|" & _
               Trim$(arrXNT(r, 5) & "") & "|" & _
               Trim$(arrXNT(r, 6) & "")

        If Not dictXNT.Exists(xKey) Then
            Set dictXNT(xKey) = New Collection
        End If
        dictXNT(xKey).Add r

        mdKey = Trim$(arrXNT(r, 7) & "")
        If mdKey <> "" And Not dictXNT_UpdateMadinhdanh.Exists(mdKey) Then
            dictXNT_UpdateMadinhdanh.Add mdKey, arrXNT(r, 10)
        End If
    Next r
End Sub

' ============================================================
' GHI XNT TU arrXNT XUONG SHEET - CHI GOI 1 LAN SAU KHI
' TAT CA NHANH DA XU LY XONG
' ============================================================
Sub FlushXNT_ToSheet()
    Dim r           As Long
    Dim c           As Long
    Dim lastRow     As Long
    Dim mdKey       As String
    Dim arrOut()    As Variant

    ' --- Cap nhat so lan getout tu dict vao arrXNT ---
    For r = 2 To UBound(arrXNT, 1)
        mdKey = Trim$(arrXNT(r, 7) & "")
        If dictXNT_UpdateMadinhdanh.Exists(mdKey) Then
            arrXNT(r, 10) = dictXNT_UpdateMadinhdanh(mdKey)
        End If
    Next r

    ' --- Ghi xuong sheet 1 lan ---
    lastRow = UBound(arrXNT, 1)
    If lastRow < 7 Then Exit Sub

    ReDim arrOut(1 To lastRow - 6, 1 To 9)
    For r = 7 To lastRow
        For c = 2 To 10
            If c = 5 Then
                arrOut(r - 6, c - 1) = CStr(arrXNT(r, c))
            Else
                arrOut(r - 6, c - 1) = arrXNT(r, c)
            End If
        Next c
    Next r
    wsXNT.Range("B7:B" & lastRow).NumberFormat = "@"
    wsXNT.Range("E7:E" & lastRow).NumberFormat = "@"
    wsXNT.Range("B7:J" & lastRow).Value = arrOut
End Sub



' ============================================================
' XU LY 1 FOLDER: GetMadinhdanh -> MAIN_EXPORT -> FlushXNT
' ============================================================
Sub Vasscm_Mot_Folder(duongdan As String)
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")

    Dim fd As Object
    Set fd = fso.GetFolder(duongdan)

    ' B1: Doc file Picking, map vao Center
    Call GetMadinhdanh(fd)

    ' B2: Doc To Khai + DSHH, xuat ra MAU
    '     Update_SoLangetout KHONG goi o day nua
    Call MAIN_EXPORT(duongdan)

    ' B3: Ghi XNT 1 lan duy nhat sau khi tat ca nhanh xong
    Call FlushXNT_ToSheet
End Sub

' ============================================================
' GET MA DINH DANH: doc Picking, map sang Center
' ============================================================
Sub GetMadinhdanh(subFolder As Object)

    Dim fso             As Object
    Dim file            As Object
    Dim pathPK          As String
    Dim shName          As String

    Dim arrPK           As Variant
    Dim arrInvoiceMap   As Variant

    Dim dictTong        As Object
    Dim dictInvoice     As Object

    Dim xKey            As String
    Dim key             As String

    Dim i               As Long
    Dim r               As Long
    Dim frPK            As Long
    Dim lrPK            As Long

    Dim colMaHang       As Long
    Dim colInvoice      As Long
    Dim colSoLuong      As Long
    Dim colXuatXu       As Long

    Dim invoiceVal      As String
    Dim mahangVal       As String
    Dim xuatxuVal       As String
    Dim xuatxuMapped    As String
    Dim soluongVal      As Double

    Dim needQty         As Double
    Dim allocQty        As Double
    Dim remainQty       As Double
    Dim xntTon          As Double
    Dim xntSoLanxuat    As Variant
    Dim xntSoTK         As String

    Dim totalXNT        As Double
    Dim totalAlloc      As Double

    Dim outArr()        As Variant
    Dim outCount        As Long
    Dim logArr()        As Variant
    Dim logCount        As Long

    Dim nextRow         As Long
    Dim arrKey          As Variant
    Dim tmp             As Variant
    Dim rowList         As Collection
    Dim idx             As Variant

    Dim wsLog           As Worksheet
    Dim sh              As Worksheet
    Dim logRow          As Long

    Application.StatusBar = "GetMadinhdanh: " & subFolder.Path

    ' --- Init Ma Nuoc neu chua co ---
    If dictManuoc Is Nothing Then Call Init_MaNuoc

    ' --- Init Log sheet ---
    Set wsLog = Nothing
    For Each sh In ThisWorkbook.Worksheets
        If UCase$(sh.Name) = "LOG_GETMADINHDANH" Then
            Set wsLog = sh
            Exit For
        End If
    Next sh
    If wsLog Is Nothing Then
        Set wsLog = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
        wsLog.Name = "Log_Getmadinhdanh"
    End If

    If Trim$(wsLog.Range("A1").Value & "") = "" Then
        wsLog.Range("A1:F1").Value = Array("KEY", "INVOICE", "MA HANG", "SL XNT", "SL PK", "LY DO")
    End If
    'wsLog.Range("A2:H10000").ClearContents
    logRow = 2

    ' --- Xoa Center truoc khi ghi ---
    wsCenter.Range("A4:J60000").ClearContents

    ' --- Copy sheet XNT de backup (giu nguyen theo y ban) ---
    wsXNT.Copy After:=wsMAU

    ' --- Map Invoice ---
    Set dictInvoice = CreateObject("Scripting.Dictionary")
    dictInvoice.CompareMode = vbTextCompare
    arrInvoiceMap = wsCenter.Range("R1:S1000").Value
    For i = 1 To UBound(arrInvoiceMap, 1)
        If arrInvoiceMap(i, 1) <> "" Then
            dictInvoice(Trim$(arrInvoiceMap(i, 1) & "")) = Trim$(arrInvoiceMap(i, 2) & "")
        End If
    Next i

    colInvoice = 2
    colMaHang = 4
    colSoLuong = 6
    colXuatXu = 7

    ' --- Tim file Picking ---
    Set fso = CreateObject("Scripting.FileSystemObject")
    pathPK = ""
    For Each file In subFolder.Files
        If LCase$(fso.GetExtensionName(file.Name)) Like "xls*" Then
            If InStr(1, file.Name, "Picking", vbTextCompare) > 0 _
            Or InStr(1, file.Name, "TRU LUI", vbTextCompare) > 0 _
            Or InStr(1, LCase$(file.Name), "tr" & ChrW(7915) & " l" & ChrW(249) & "i") > 0 Then
                pathPK = file.Path
                Exit For
            End If
        End If
    Next file
    If pathPK = "" Then GoTo SAFE_EXIT

    ' --- Doc Picking qua ADO ---
    shName = GetFirstSheetADO(pathPK)
    If shName = "" Then GoTo SAFE_EXIT

    arrPK = ReadExcelHybrid(pathPK, shName, "A1:J50000")
    If Not IsArray(arrPK) Then GoTo SAFE_EXIT

    ' --- Tim dong header STT ---
    frPK = -1
    For i = 0 To UBound(arrPK, 2)
        If UCase(Trim$(arrPK(0, i) & "")) = "STT" Then
            frPK = i
            Exit For
        End If
    Next i
    If frPK = -1 Then GoTo SAFE_EXIT

    ' --- Tim dong cuoi ---
    lrPK = frPK
    For i = frPK + 1 To UBound(arrPK, 2)
        If Trim$(arrPK(colMaHang, i) & "") <> "" Then lrPK = i
    Next i
    If lrPK <= frPK Then GoTo SAFE_EXIT

    ' --- Group tong so luong theo key ---
    Set dictTong = CreateObject("Scripting.Dictionary")
    dictTong.CompareMode = vbTextCompare

    Dim iCount As Long
    For i = frPK + 1 To lrPK
        If (i - frPK) Mod 200 = 0 Then
            Application.StatusBar = "Doc Picking dong " & (i - frPK) & "/" & (lrPK - frPK)
            DoEvents
        End If
        invoiceVal = Trim$(arrPK(colInvoice, i) & "")
        If dictInvoice.Exists(invoiceVal) Then invoiceVal = dictInvoice(invoiceVal)

        mahangVal = Trim$(arrPK(colMaHang, i) & "")
        xuatxuVal = Trim$(arrPK(colXuatXu, i) & "")

        If dictManuoc.Exists(xuatxuVal) Then
            xuatxuMapped = dictManuoc(xuatxuVal)
        Else
            xuatxuMapped = xuatxuVal
        End If

        If IsNumeric(arrPK(colSoLuong, i)) Then
            soluongVal = CDbl(arrPK(colSoLuong, i))
        Else
            soluongVal = 0
        End If

        key = invoiceVal & "|" & mahangVal & "|" & xuatxuMapped
        If dictTong.Exists(key) Then
            dictTong(key) = dictTong(key) + soluongVal
        Else
            dictTong.Add key, soluongVal
        End If
    Next i

    ' --- Phan bo ---
    ReDim outArr(1 To dictTong.Count * 20 + 1000, 1 To 10)
    ReDim logArr(1 To dictTong.Count * 5 + 1000, 1 To 6)
    outCount = 0
    logCount = 0

    Dim keyCount As Long
    keyCount = 0
    For Each arrKey In dictTong.Keys
        keyCount = keyCount + 1
        If keyCount Mod 50 = 0 Then
            Application.StatusBar = "GetMadinhdanh phan bo: " & keyCount & "/" & dictTong.Count
            DoEvents
        End If
        needQty = dictTong(arrKey)
        tmp = Split(arrKey, "|")
        invoiceVal = tmp(0)
        mahangVal = tmp(1)
        xuatxuMapped = tmp(2)
        remainQty = needQty
        totalAlloc = 0
        totalXNT = 0

        If dictXNT.Exists(arrKey) Then
            Set rowList = dictXNT(arrKey)

            For Each idx In rowList
                r = CLng(idx)
                If IsNumeric(arrXNT(r, 9)) Then totalXNT = totalXNT + CDbl(arrXNT(r, 9))
            Next idx

            For Each idx In rowList
                If remainQty <= 0 Then Exit For
                r = CLng(idx)
                If IsNumeric(arrXNT(r, 9)) Then
                    xntTon = CDbl(arrXNT(r, 9))
                Else
                    xntTon = 0
                End If
                If xntTon > 0 Then
                    allocQty = IIf(remainQty < xntTon, remainQty, xntTon)
                    xntSoTK = Trim$(arrXNT(r, 7) & "")
                    xntSoLanxuat = arrXNT(r, 10)
                    outCount = outCount + 1
                    outArr(outCount, 1) = "'" & mahangVal
                    outArr(outCount, 2) = invoiceVal
                    outArr(outCount, 3) = ""
                    outArr(outCount, 4) = xntSoTK
                    outArr(outCount, 5) = xuatxuMapped
                    outArr(outCount, 6) = allocQty
                    outArr(outCount, 7) = xntSoLanxuat
                    arrXNT(r, 9) = xntTon - allocQty
                    remainQty = remainQty - allocQty
                    totalAlloc = totalAlloc + allocQty
                End If
            Next idx

            If remainQty > 0 Then
                logCount = logCount + 1
                logArr(logCount, 1) = arrKey
                logArr(logCount, 2) = invoiceVal
                logArr(logCount, 3) = "'" & mahangVal
                logArr(logCount, 4) = totalXNT
                logArr(logCount, 5) = needQty
                logArr(logCount, 6) = "KHONG DU SO LUONG"
            End If
        Else
            logCount = logCount + 1
            logArr(logCount, 1) = arrKey
            logArr(logCount, 2) = invoiceVal
            logArr(logCount, 3) = "'" & mahangVal
            logArr(logCount, 4) = 0
            logArr(logCount, 5) = needQty
            logArr(logCount, 6) = "KHONG TIM THAY KEY"
        End If
    Next arrKey

    ' --- Ghi Center 1 lan ---
    If outCount > 0 Then
        nextRow = wsCenter.Cells(60000, "E").End(xlUp).Row + 1
        If nextRow < 4 Then nextRow = 4
        wsCenter.Range("D" & nextRow).Resize(outCount, 7).Value = outArr
    End If

    ' --- Ghi Log 1 lan ---
    If logCount > 0 Then
        wsLog.Range("A" & logRow).Resize(logCount, 6).Value = logArr
        MsgBox "Discrepancy detected!!!!"
    End If

    ' --- Ghi XNT: KHONG ghi o day nua ---
    ' FlushXNT_ToSheet duoc goi 1 lan duy nhat trong Vasscm_Mot_Folder sau khi MAIN_EXPORT xong

SAFE_EXIT:
    Application.StatusBar = False
End Sub

' ============================================================
' MAIN EXPORT: doc To Khai + DSHH, xuat ra MAU
' ============================================================
Sub MAIN_EXPORT(folderPath As String)
    Dim arrCenter       As Variant
    Dim dictPair        As Object
    Dim dictC           As Object
    Dim dictRemainCenter As Object
    Dim lrC             As Long
    Dim key             As Variant
    Dim i               As Long

    Dim tenFolder As String
    Dim phieuTheoToKhai As Boolean
    tenFolder = CreateObject("Scripting.FileSystemObject").GetFolder(folderPath).Name
    phieuTheoToKhai = InStr(1, tenFolder, "SVWS", vbTextCompare) > 0 Or _
                      InStr(1, tenFolder, "SDVN", vbTextCompare) > 0

    Application.StatusBar = "MAIN_EXPORT: " & folderPath

    ' --- Doc To Khai + DSHH ---
    Set dictPair = GhepToKhai_DSHH_ADO(folderPath)

    With ThisWorkbook.Sheets("Log_ToMau")
        .Range("A1:F1").Value = Array("SO TO KHAI", "KEY", "SL CON DU", "TRANG THAI", "CENTER ROW", "DSHH ROW")
    End With

    ' --- Load Center ---
    lrC = wsCenter.Cells(wsCenter.Rows.Count, "D").End(xlUp).Row
    If lrC < 4 Then
        Call Log_DSHH_Remain(dictPair)
        Application.StatusBar = False
        Exit Sub
    End If

    arrCenter = wsCenter.Range("A4:J" & lrC).Value

    ' --- Build group Center ---
    Set dictC = BuildDictCenter(arrCenter)

    ' --- Build remain stock ---
    Set dictRemainCenter = CreateObject("Scripting.Dictionary")
    For i = 1 To UBound(arrCenter, 1)
        If Not IsError(arrCenter(i, 9)) Then
            If IsNumeric(arrCenter(i, 9)) Then
                dictRemainCenter(i) = CDbl(arrCenter(i, 9))
            Else
                dictRemainCenter(i) = 0
            End If
        Else
            dictRemainCenter(i) = 0
        End If
    Next i

    ' --- Export tung nhanh ---
    For Each key In dictPair.Keys
        If CStr(key) <> "__DSHH__" Then
            Call Export_To_Mau(dictPair, key, arrCenter, dictC, dictRemainCenter, phieuTheoToKhai)
        End If
    Next key

    ' Log DSHH only after all branches have finished allocating column F.
    Call Log_DSHH_Remain(dictPair)

    ' --- Ghi lai remain vao arrCenter, flush xuong sheet ---
    For i = 1 To UBound(arrCenter, 1)
        arrCenter(i, 9) = dictRemainCenter(i)
    Next i
    wsCenter.Range("A4:J" & lrC).Value = arrCenter

    ' --- Sync dict UpdateMadinhdanh tu arrCenter ---
    Dim r   As Long
    Dim ma  As String
    For r = 1 To UBound(arrCenter, 1)
        ma = Trim$(arrCenter(r, 7) & "")
        If Len(ma) > 0 Then
            If dictXNT_UpdateMadinhdanh.Exists(ma) Then
                dictXNT_UpdateMadinhdanh(ma) = arrCenter(r, 10)
            End If
        End If
    Next r

    ' KHONG goi Update_SoLangetout o day nua
    ' FlushXNT_ToSheet duoc goi 1 lan duy nhat trong Vasscm_Mot_Folder

    Application.StatusBar = False
End Sub

' ============================================================
' BUILD DICT CENTER
' ============================================================
Function BuildDictCenter(arrCenter As Variant) As Object
    Dim dictC   As Object
    Dim i       As Long
    Dim key     As String

    Set dictC = CreateObject("Scripting.Dictionary")
    dictC.CompareMode = vbTextCompare

    For i = 1 To UBound(arrCenter, 1)
        key = Trim(arrCenter(i, 4)) & "|" & Trim(arrCenter(i, 8))
        If Not dictC.Exists(key) Then
            Set dictC(key) = New Collection
        End If
        dictC(key).Add i
    Next i

    Set BuildDictCenter = dictC
End Function

Private Sub Log_DSHH_Remain(dictPair As Object)
    Dim dictDSHH As Object
    Dim dictNhanh As Object
    Dim rec As Object
    Dim pending As Collection
    Dim nhanh As Variant
    Dim key As Variant
    Dim item As Variant
    Dim soToKhai As String
    Dim logArr() As Variant
    Dim i As Long
    Dim j As Long
    Dim wsLog As Worksheet
    Dim lrLog As Long

    If Not dictPair.Exists("__DSHH__") Then Exit Sub
    Set dictDSHH = dictPair("__DSHH__")
    If dictDSHH Is Nothing Then Exit Sub
    Set pending = New Collection

    For Each nhanh In dictDSHH.Keys
        Set dictNhanh = dictDSHH(nhanh)
        soToKhai = ""
        If dictPair.Exists(CStr(nhanh)) Then
            soToKhai = CStr(dictPair(CStr(nhanh))("SoToKhai"))
        End If

        For Each key In dictNhanh.Keys
            For Each rec In dictNhanh(key)
                If CDbl(rec("Qty")) <> 0 Then
                    ' A2:J51 is read with GetRows: row index 0 = worksheet row 2.
                    pending.Add Array(soToKhai, key, CDbl(rec("Qty")), _
                        "DSHH CON SO LUONG CHUA PHAN BO", Empty, CLng(rec("Row")) + 2)
                End If
            Next rec
        Next key
    Next nhanh

    If pending.Count = 0 Then Exit Sub

    ReDim logArr(1 To pending.Count, 1 To 6)
    For i = 1 To pending.Count
        item = pending(i)
        For j = 1 To 6
            logArr(i, j) = item(j - 1)
        Next j
    Next i

    Set wsLog = ThisWorkbook.Sheets("Log_ToMau")
    lrLog = wsLog.Cells(wsLog.Rows.Count, "D").End(xlUp).Row + 1
    wsLog.Range("A" & lrLog).Resize(pending.Count, 6).Value = logArr
End Sub

Sub Export_To_Mau( _
    dictPair As Object, _
    key_dictPair As Variant, _
    arrCenter As Variant, _
    dictC As Object, _
    dictRemainCenter As Object, _
    Optional ByVal phieuTheoToKhai As Boolean = False)

    Dim dictDSHH           As Object
    Dim dictD              As Object
    Dim dictTemp           As Object
    Dim dictMain           As Object

    Dim infoDict           As Object
    Dim infoDict_Real      As Object

    Dim dictState          As Object

    Dim cList              As Collection
    Dim dList              As Collection

    Dim ci                 As Long
    Dim di                 As Long

    Dim centerRow          As Long
    Dim dshhRow            As Long

    Dim remainC            As Double
    Dim remainD            As Double
    Dim alloc              As Double

    Dim outArr()           As Variant
    Dim outRow             As Long

    Dim wsLog              As Worksheet
    Dim logArr()           As Variant
    Dim logCount           As Long

    Dim rec                As Object
    Dim arrD               As Variant

    Dim k                  As Variant
    Dim nk                 As Variant
    Dim k2                 As Variant
    Dim rc                 As Variant

    Dim sophieu            As Double
    Dim soLanCu            As Long
    Dim soLanMoi           As Long
    Dim soLanGetOut_ThucTe As Long

    Dim st                 As Variant

    Dim stateKey           As String
    Dim tkKey              As String

    Dim bestIdx            As Long
    Dim bestRemain         As Double
    Dim tmpRemain          As Double

    Dim lr As Long
    Dim raKhoTruoc As Date
    With ThisWorkbook.Sheets("MAU")
        lr = .Cells(.Rows.Count, "D").End(xlUp).Row + 1
        Call TryDocNgayGio(.Cells(lr - 1, "T").Value, raKhoTruoc)
    End With
    Set wsLog = ThisWorkbook.Sheets("Log_ToMau")

    ' =====================================================
    ' LOAD INFO
    ' =====================================================
    Set infoDict = dictPair(key_dictPair)

    Set dictDSHH = dictPair("__DSHH__")

    If dictDSHH Is Nothing Then Exit Sub

    ' =====================================================
    ' GOM TOAN BO DSHH CAC NHANH
    ' =====================================================
    Set dictTemp = CreateObject("Scripting.Dictionary")

    For Each nk In dictDSHH.Keys

        Set dictMain = dictDSHH(nk)

        For Each k2 In dictMain.Keys

            If Not dictTemp.Exists(k2) Then
                Set dictTemp(k2) = New Collection
            End If

            For Each rc In dictMain(k2)
                dictTemp(k2).Add rc
            Next rc

        Next k2

    Next nk

    Set dictD = dictTemp

    ' =====================================================
    ' STATE
    ' =====================================================
    Set dictState = CreateObject("Scripting.Dictionary")

    ReDim outArr(1 To 100000, 1 To 26)
    outRow = 0

    ReDim logArr(1 To UBound(arrCenter, 1), 1 To 6)
    logCount = 0

    ' =====================================================
    ' MAIN LOOP
    ' =====================================================
    For Each k In dictC.Keys

        Set cList = dictC(k)

        If dictD.Exists(k) Then

            Set dList = dictD(k)

            ' =================================================
            ' LOOP CENTER
            ' =================================================
            For ci = 1 To cList.Count

                centerRow = cList(ci)

                remainC = dictRemainCenter(centerRow)

                If remainC <= 0 Then GoTo NEXT_CENTER_ROW

                ' =================================================
                ' PHAN BO:
                ' UU TIEN 1 DONG DSHH CO THE CHUA HET
                ' -> GIAM TOI DA VIEC TACH PHIEU
                ' =================================================
                Do While remainC > 0

                    bestIdx = 0
                    bestRemain = 999999999

                    ' =============================================
                    ' TIM DONG DSHH CO THE CHUA HET remainC
                    ' =============================================
                    For di = 1 To dList.Count

                        Set rec = dList(di)

                        tmpRemain = rec("Qty")

                        If tmpRemain >= remainC Then

                            If (tmpRemain - remainC) < bestRemain Then
                                bestRemain = tmpRemain - remainC
                                bestIdx = di
                            End If

                        End If

                    Next di

                    ' =============================================
                    ' NEU KHONG CO DONG NAO DU
                    ' -> LAY DONG CON NHIEU NHAT
                    ' =============================================
                    If bestIdx = 0 Then

                        bestRemain = -1

                        For di = 1 To dList.Count

                            Set rec = dList(di)

                            tmpRemain = rec("Qty")

                            If tmpRemain > bestRemain Then
                                bestRemain = tmpRemain
                                bestIdx = di
                            End If

                        Next di

                    End If

                    If bestIdx = 0 Then Exit Do

                    Set rec = dList(bestIdx)

                    remainD = rec("Qty")

                    If remainD <= 0 Then Exit Do

                    alloc = IIf(remainC < remainD, remainC, remainD)

                    rec("Qty") = remainD - alloc

                    dictRemainCenter(centerRow) = _
                        dictRemainCenter(centerRow) - alloc

                    remainC = dictRemainCenter(centerRow)

                    dshhRow = rec("Row")
                    arrD = rec("Arr")

                    ' =============================================
                    ' INFO THEO NHANH THUC TE
                    ' =============================================
                    If dictPair.Exists(CStr(rec("Nhanh"))) Then
                        Set infoDict_Real = dictPair(CStr(rec("Nhanh")))
                    Else
                        Set infoDict_Real = infoDict
                    End If

                    ' =============================================
                    ' KEY = CENTERROW + SOTO KHAI
                    ' -> CHI TANG PHIEU TRONG CUNG 1 TO KHAI
                    ' =============================================
                    stateKey = centerRow & "|" & _
                               CStr(infoDict_Real("SoToKhai"))

                    tkKey = CStr(infoDict_Real("SoToKhai"))

                    If Not dictState.Exists(stateKey) Then

                        sophieu = Val(tkKey)

                        soLanCu = 0

                        If IsNumeric(arrCenter(centerRow, 10)) Then
                            soLanCu = CLng(arrCenter(centerRow, 10))
                        End If

                        soLanMoi = 0

                        dictState.Add stateKey, _
                            Array(sophieu, soLanCu, soLanMoi)

                    End If

                    st = dictState(stateKey)

                    sophieu = CDbl(st(0))
                    soLanCu = CLng(st(1))
                    soLanMoi = CLng(st(2))

                    ' =============================================
                    ' CHI TANG PHIEU KHI:
                    ' - CUNG CENTERROW
                    ' - CUNG TO KHAI
                    ' - BI TACH THEM LAN MOI
                    ' =============================================
                    If soLanMoi > 0 Then
                        sophieu = sophieu + 1
                    End If

                    soLanMoi = soLanMoi + 1

                    soLanGetOut_ThucTe = soLanCu + soLanMoi

                    dictState(stateKey) = _
                        Array(sophieu, soLanCu, soLanMoi)

                    ' =============================================
                    ' OUTPUT
                    ' =============================================
                    outRow = outRow + 1

                    outArr(outRow, 2) = sophieu
                    Call GanNgayXuatMau(infoDict_Real, phieuTheoToKhai, raKhoTruoc, _
                                        outArr(outRow, 3), outArr(outRow, 20))
                    outArr(outRow, 4) = infoDict_Real("SoToKhai")
                    outArr(outRow, 5) = infoDict_Real("NgayToKhai")
                    outArr(outRow, 6) = "X2"
                    outArr(outRow, 7) = 2
                    outArr(outRow, 8) = "USD"
                    outArr(outRow, 9) = 1
                    outArr(outRow, 10) = "OTO"
                    outArr(outRow, 11) = "VN"

                    outArr(outRow, 12) = _
                        ConvertVNToUSNumber(infoDict_Real("TongTrongLuong"))

                    outArr(outRow, 13) = "VNNFF"

                    outArr(outRow, 14) = _
                        GetMaKho(infoDict_Real("MaSoThue"))

                    outArr(outRow, 15) = _
                        Left(arrCenter(centerRow, 7) & "", 12)

                    outArr(outRow, 16) = _
                        Mid(arrCenter(centerRow, 7) & "", 14)

                    outArr(outRow, 17) = arrD(0, dshhRow)

                    outArr(outRow, 18) = alloc

                    outArr(outRow, 19) = soLanGetOut_ThucTe

                    outArr(outRow, 25) = _
                        ConvertVNToUSNumber(infoDict_Real("SoKien"))

                    outArr(outRow, 26) = _
                        infoDict_Real("DonViKien")

                    arrCenter(centerRow, 10) = soLanGetOut_ThucTe

                Loop

NEXT_CENTER_ROW:

            Next ci

        End If

        ' =====================================================
        ' LOG REMAIN
        ' =====================================================
        For ci = 1 To cList.Count

            centerRow = cList(ci)

            remainC = 0

            If IsNumeric(dictRemainCenter(centerRow)) Then
                remainC = CDbl(dictRemainCenter(centerRow))
            End If

            If remainC > 0 Then

                logCount = logCount + 1

                logArr(logCount, 1) = infoDict("SoToKhai")
                logArr(logCount, 2) = k
                logArr(logCount, 3) = remainC

                logArr(logCount, 4) = _
                    IIf(dictD.Exists(k), _
                    "CENTER CON DU CHUA PHAN BO", _
                    "KHONG TIM THAY KEY TRONG DSHH")

                logArr(logCount, 5) = centerRow + 3

            End If

        Next ci

    Next k

    ' =====================================================
    ' WRITE MAU
    ' =====================================================
    If outRow > 0 Then

        With ThisWorkbook.Sheets("MAU")

            .Cells(lr, "C").Resize(outRow, 1).NumberFormat = "dd/mm/yyyy"
            .Cells(lr, "T").Resize(outRow, 1).NumberFormat = "dd/mm/yyyy hh:mm:ss"

            .Range("A" & lr).Resize(outRow, 26).Value = outArr

        End With

    End If

    ' =====================================================
    ' WRITE LOG
    ' =====================================================
    If logCount > 0 Then

        Dim lrLog As Long

        lrLog = wsLog.Cells(wsLog.Rows.Count, "D").End(xlUp).Row + 1

        wsLog.Range("A" & lrLog).Resize(logCount, 6).Value = logArr

    End If

End Sub
' ============================================================
' GHEP TO KHAI + DSHH QUA ADO
' ============================================================
Function GhepToKhai_DSHH_ADO(folderPath_1 As String) As Object

    Dim dictPair    As Object
    Dim dictDSHH    As Object
    Dim dictNhanh   As Object
    Dim infoDict    As Object

    Dim folderPath  As String
    Dim fileName    As String
    Dim fullPath    As String
    Dim fName       As String

    Dim arrTokhai   As Variant
    Dim arrDSHH     As Variant
    Dim arrDSTKDU   As Variant

    Dim nhanh           As String
    Dim soToKhai        As String
    Dim ngayTK          As String
    Dim gioTK           As String
    Dim thoiDiemTK      As Date
    Dim needFallback    As Boolean
    Dim arrFallback     As Variant
    Dim branchKey       As Variant
    Dim soKien          As Variant
    Dim donViKien       As String
    Dim tongTrongLuong  As Variant
    Dim maSoThue        As String
    Dim ngayxuat        As Variant
    Dim shName          As String

    Dim r           As Long
    Dim keyDSHH     As String
    Dim rec         As Object
    Dim qty         As Double

    Set dictPair = CreateObject("Scripting.Dictionary")
    Set dictDSHH = CreateObject("Scripting.Dictionary")

    folderPath = folderPath_1
    If Right(folderPath, 1) <> "\" Then folderPath = folderPath & "\"

    fileName = Dir(folderPath & "*.xls*")

    Do While fileName <> ""

        fullPath = folderPath & fileName
        fName = LCase(fileName)

        ' =====================================================
        ' DSTKDU
        ' =====================================================
        If FileMatch(fName, "dstkdu") Then

            arrDSTKDU = ReadExcelHybrid(fullPath, "DSTKDU", "A6:B6")

            If IsArray(arrDSTKDU) Then
                ngayxuat = arrDSTKDU(1, 0)
            End If

        ' =====================================================
        ' TO KHAI
        ' =====================================================
        ElseIf FileMatch(fName, "to khai") Then
        
            shName = GetTokhaiSheet(fullPath)
            arrTokhai = Empty
            If shName <> "" Then
                arrTokhai = ReadExcelHybrid(fullPath, shName, "A1:AJ100")
                If IsArray(arrTokhai) Then
                    If UBound(arrTokhai, 2) < 36 Then arrTokhai = Empty
                End If
            End If

            needFallback = True
            If IsArray(arrTokhai) Then
                needFallback = Len(Trim$(arrTokhai(4, 3) & "")) = 0 Or _
                               Not TryDocNgayGio(arrTokhai(6, 7), thoiDiemTK)
            End If
            If needFallback Then
                arrFallback = ReadExcelFallback(fullPath, "A1:AJ100", "TKN")
                If IsArray(arrFallback) Then arrTokhai = arrFallback
            End If

            If IsArray(arrTokhai) Then
                ' =================================================
                ' NHANH:
                ' LAY TU O V4
                ' NEU RONG => NHANH 1
                ' =================================================
                nhanh = Trim$(arrTokhai(21, 3) & "")

                If nhanh = "" Then
                    nhanh = "1"
                End If

                soToKhai = Trim$(arrTokhai(4, 3) & "")
                ngayTK = ""
                gioTK = ""
                If TryDocNgayGio(arrTokhai(6, 7), thoiDiemTK) Then
                    ngayTK = Format$(thoiDiemTK, "dd/mm/yyyy")
                    gioTK = Format$(thoiDiemTK, "hh:nn:ss")
                End If

                soKien = arrTokhai(10, 35)
                donViKien = arrTokhai(15, 35)
                tongTrongLuong = arrTokhai(10, 36)

                maSoThue = Trim$(arrTokhai(7, 9) & "")

                Debug.Print "TO KHAI:", fileName, _
                            "NHANH=" & nhanh, _
                            "SO TK=" & soToKhai

                If Not dictPair.Exists(nhanh) Then

                    Set infoDict = CreateObject("Scripting.Dictionary")

                    infoDict.Add "SoToKhai", soToKhai
                    infoDict.Add "ThoiDiemToKhai", arrTokhai(6, 7)
                    infoDict.Add "NgayToKhai", ngayTK
                    infoDict.Add "GioToKhai", gioTK
                    infoDict.Add "SoKien", soKien
                    infoDict.Add "DonViKien", donViKien
                    infoDict.Add "TongTrongLuong", tongTrongLuong
                    infoDict.Add "MaSoThue", maSoThue

                    dictPair.Add nhanh, infoDict

                End If
            End If

        ' =====================================================
        ' DSHH
        ' =====================================================
        ElseIf FileMatch(fName, "dshh") Then

            nhanh = LaySoNhanh(fileName)
            If nhanh = "" Then nhanh = "1"

            shName = GetFirstSheetADO(fullPath)
            If shName = "" Then shName = "DSH"

            arrDSHH = ReadExcelHybrid(fullPath, shName, "A2:J51")

            If IsArray(arrDSHH) Then

                ' =============================================
                ' TAO DICT NHANH
                ' =============================================
                If Not dictDSHH.Exists(nhanh) Then
                    Set dictDSHH(nhanh) = CreateObject("Scripting.Dictionary")
                End If

                Set dictNhanh = dictDSHH(nhanh)

                ' =============================================
                ' BUILD DATA
                ' =============================================
                For r = LBound(arrDSHH, 2) To UBound(arrDSHH, 2)

                    If Trim(arrDSHH(1, r) & "") <> "" Then

                        keyDSHH = _
                            Trim(arrDSHH(1, r) & "") & "|" & _
                            Trim(arrDSHH(4, r) & "")

                        qty = 0

                        If IsNumeric(arrDSHH(5, r)) Then
                            qty = CDbl(arrDSHH(5, r))
                        End If

                        Set rec = CreateObject("Scripting.Dictionary")

                        rec("Nhanh") = nhanh
                        rec("Qty") = qty
                        rec("Row") = r
                        rec("Arr") = arrDSHH

                        If Not dictNhanh.Exists(keyDSHH) Then
                            Set dictNhanh(keyDSHH) = New Collection
                        End If

                        dictNhanh(keyDSHH).Add rec

                    End If

                Next r

            End If

        End If

        fileName = Dir

    Loop

    ' =====================================================
    ' DSTKDU may be enumerated after the declaration files.
    For Each branchKey In dictPair.Keys
        dictPair(branchKey).Add "NgayXuat", ngayxuat
    Next branchKey

    ' SAVE DSHH
    ' =====================================================
    Set dictPair("__DSHH__") = dictDSHH

    Set GhepToKhai_DSHH_ADO = dictPair

End Function

' ============================================================
' TRY MERGE
' ============================================================
Sub TryMerge(dictPair As Object, dictDSHH As Object, nhanh As String)
    If dictPair.Exists(nhanh) And dictDSHH.Exists(nhanh) Then
        If Not IsEmpty(dictDSHH(nhanh)) Then
            dictPair(nhanh)("ArrDSHH") = dictDSHH(nhanh)
        End If
    End If
End Sub

' ============================================================
' TAO DSTKDU
' ============================================================
Sub TaoDSTKDU()

    Dim wsCenter    As Worksheet
    Dim wsDSTKDU    As Worksheet
    Dim wsLog       As Worksheet
    Dim lastRow     As Long
    Dim arrG        As Variant
    Dim arrOut()    As Variant
    Dim dict        As Object
    Dim i           As Long
    Dim outCount    As Long
    Dim fullValue   As String
    Dim soToKhai    As String
    Dim saveFolder  As String
    Dim savePath    As String
    Dim fileName    As String
    Dim wbNew       As Workbook
    Dim fso         As Object
    Dim fd          As Object
    Dim duongdan    As String
    Dim rowCount    As Long

    SpeedOn
    InitWS

    duongdan = ThisWorkbook.Worksheets("Center").Range("E2")

    Set fso = CreateObject("Scripting.FileSystemObject")
    Set fd = fso.GetFolder(duongdan)

    Set wsCenter = ThisWorkbook.Worksheets("Center")
    Set wsDSTKDU = ThisWorkbook.Worksheets("DSTKDU")
    Set wsLog = ThisWorkbook.Worksheets("Log_Getmadinhdanh")
    Set dict = CreateObject("Scripting.Dictionary")

    wsDSTKDU.Range("B5").Value = wsCenter.Range("B1").Value
    wsDSTKDU.Range("B6").Value = wsCenter.Range("B2").Value
    wsDSTKDU.Range("B8:B1048576").ClearContents

    GetMadinhdanh fd

    If wsLog.Range("A2") <> "" Then GoTo EXIT_SUB

    lastRow = wsCenter.Cells(wsCenter.Rows.Count, "G").End(xlUp).Row

    If lastRow < 4 Then GoTo SAVE_FILE

    ' =====================================================
    ' FIX LOI 1 DONG -> KHONG TRA VE ARRAY
    ' =====================================================

    If lastRow = 4 Then

        rowCount = 1

        ReDim arrG(1 To 1, 1 To 1)
        arrG(1, 1) = wsCenter.Range("G4").Value

    Else

        arrG = wsCenter.Range("G4:G" & lastRow).Value
        rowCount = UBound(arrG, 1)

    End If

    ReDim arrOut(1 To rowCount, 1 To 1)

    outCount = 0

    For i = 1 To rowCount

        fullValue = Trim(CStr(arrG(i, 1)))

        If Len(fullValue) >= 12 Then

            soToKhai = Left(fullValue, 12)

            If Not dict.Exists(soToKhai) Then

                dict.Add soToKhai, True

                outCount = outCount + 1

                arrOut(outCount, 1) = soToKhai

            End If

        End If

    Next i

    If outCount > 0 Then

        wsDSTKDU.Range("B8").Resize(outCount, 1).Value = arrOut

    End If

SAVE_FILE:

    'saveFolder = Trim(wsCenter.Range("E2").Value)

    'If saveFolder <> "" Then

        'If Right(saveFolder, 1) <> "\" Then
            'saveFolder = saveFolder & "\"
        'End If

        'fileName = "DSTKDU " & wsCenter.Range("B1").Value & " NGAY " & wsCenter.Range("B2").Value & " .xlsx"

        'savePath = saveFolder & fileName

        'wsDSTKDU.Copy

        'Set wbNew = ActiveWorkbook

        'wbNew.SaveAs fileName:=savePath, FileFormat:=xlOpenXMLWorkbook

        'wbNew.Close SaveChanges:=False

    'End If

    Dim backupPath As String
    
    saveFolder = Trim(wsCenter.Range("E2").Value)
    
    If saveFolder <> "" Then
    
        If Right(saveFolder, 1) <> "\" Then
            saveFolder = saveFolder & "\"
        End If
    
        fileName = Replace( _
            "DSTKDU " & wsCenter.Range("B1").Value & _
            " NGAY " & wsCenter.Range("B2").Value & ".xlsx", _
            "/", ".")
    
        savePath = saveFolder & fileName
    
        wsDSTKDU.Copy
    
        Set wbNew = ActiveWorkbook
    
        wbNew.SaveAs fileName:=savePath, _
                     FileFormat:=xlOpenXMLWorkbook
    
        'Copy file v?a t?o vào thu m?c PXK
        backupPath = "D:\OneDrive - NYK Group\Desktop\PXK\" & fileName
    
        If Dir(backupPath) <> "" Then
            Kill backupPath
        End If
        
        If InStr(1, wsCenter.Range("E2").Value, "SDVN", vbTextCompare) > 0 Then
            wbNew.SaveCopyAs backupPath
        End If
        wbNew.Close SaveChanges:=False
    
    End If

EXIT_SUB:

    SpeedOff

    'MsgBox "Da hoan thanh TaoDSTKDU"

End Sub

' ============================================================
' BUILD DICT CENTER BY NHANH
' ============================================================
Function BuildDictCenter_ByNhanh(arrCenter As Variant, nhanh As String) As Object
    Dim dictC   As Object
    Dim i       As Long
    Dim key     As String

    Set dictC = CreateObject("Scripting.Dictionary")
    dictC.CompareMode = vbTextCompare

    For i = 1 To UBound(arrCenter, 1)
        If Trim$(arrCenter(i, 1) & "") = Trim$(nhanh) Then
            key = Trim$(arrCenter(i, 4) & "") & "|" & Trim$(arrCenter(i, 8) & "")
            If Not dictC.Exists(key) Then Set dictC(key) = New Collection
            dictC(key).Add i
        End If
    Next i

    Set BuildDictCenter_ByNhanh = dictC
End Function

' ============================================================
' ADO HELPERS
' ============================================================
Function GetFirstSheetADO(filePath As String) As String
    Dim cn  As Object
    Dim rs  As Object
    Dim tb  As String

    On Error GoTo FAIL
    Set cn = CreateObject("ADODB.Connection")
    cn.Open GetConnectionString(filePath)
    Set rs = cn.OpenSchema(20)

    Do While Not rs.EOF
        tb = rs!TABLE_NAME & ""
        If InStr(tb, "$") > 0 And InStr(tb, "FilterDatabase") = 0 And InStr(tb, "Print_Area") = 0 Then
            tb = Replace(Replace(tb, "'", ""), "$", "")
            GetFirstSheetADO = tb
            Exit Do
        End If
        rs.MoveNext
    Loop

    rs.Close
    cn.Close
    Exit Function
FAIL:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    If Not cn Is Nothing Then If cn.State = 1 Then cn.Close
    GetFirstSheetADO = ""
End Function

Function GetTokhaiSheet(filePath As String) As String
    Dim cn  As Object
    Dim rs  As Object
    Dim tb  As String

    On Error GoTo FAIL
    Set cn = CreateObject("ADODB.Connection")
    cn.Open GetConnectionString(filePath)
    Set rs = cn.OpenSchema(20)

    Do While Not rs.EOF
        tb = rs!TABLE_NAME & ""
        If InStr(1, UCase(tb), "TKN$") > 0 Then
            GetTokhaiSheet = "TKN"
            Exit Do
        End If
        rs.MoveNext
    Loop

    rs.Close
    cn.Close
    Exit Function
FAIL:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    If Not cn Is Nothing Then If cn.State = 1 Then cn.Close
    GetTokhaiSheet = ""
End Function

Function ReadExcelHybrid(filePath As String, sheetName As String, rng As String) As Variant
    Dim cn          As Object
    Dim rs          As Object
    Dim schemaRS    As Object
    Dim sql         As String
    Dim realSheet   As String
    Dim dictSheet   As Object

    On Error GoTo FAIL
    Set cn = CreateObject("ADODB.Connection")
    cn.Open GetConnectionString(filePath)

    Set dictSheet = CreateObject("Scripting.Dictionary")
    Set schemaRS = cn.OpenSchema(20)

    Do While Not schemaRS.EOF
        realSheet = schemaRS!TABLE_NAME
        If Right(realSheet, 1) = "$" Or Right(realSheet, 2) = "$'" Then
            realSheet = Replace(Replace(realSheet, "'", ""), "$", "")
            If Not dictSheet.Exists(LCase(realSheet)) Then
                dictSheet.Add LCase(realSheet), realSheet
            End If
        End If
        schemaRS.MoveNext
    Loop
    schemaRS.Close

    If dictSheet.Exists(LCase(sheetName)) Then
        realSheet = dictSheet(LCase(sheetName))
    ElseIf dictSheet.Count > 0 Then
        realSheet = dictSheet.Items()(0)
    Else
        GoTo FAIL
    End If

    sql = "SELECT * FROM [" & realSheet & "$" & rng & "]"
    Set rs = cn.Execute(sql)

    If Not rs.EOF Then
        ReadExcelHybrid = rs.GetRows
    Else
        ReadExcelHybrid = Empty
    End If

    rs.Close
    cn.Close
    Exit Function
FAIL:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    If Not cn Is Nothing Then If cn.State = 1 Then cn.Close
    ReadExcelHybrid = Empty
End Function

Function ReadExcelFallback(filePath As String, rng As String, Optional ByVal sheetName As String = "") As Variant
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim cells As Variant
    Dim fields() As Variant
    Dim r As Long
    Dim c As Long

    On Error GoTo FAIL
    Application.Calculation = xlCalculationManual
    Set wb = Workbooks.Open(filePath, ReadOnly:=True, UpdateLinks:=False)
    If sheetName = "" Then
        ReadExcelFallback = wb.Sheets(1).Range(rng).Value
    Else
        Set ws = wb.Worksheets(sheetName)
        cells = ws.Range(rng).Value
        ' Match ADODB.GetRows: zero-based (field, record).
        ReDim fields(0 To UBound(cells, 2) - 1, 0 To UBound(cells, 1) - 1)
        For r = 1 To UBound(cells, 1)
            For c = 1 To UBound(cells, 2)
                fields(c - 1, r - 1) = cells(r, c)
            Next c
        Next r
        ReadExcelFallback = fields
    End If
    wb.Close False
    Exit Function
FAIL:
    ReadExcelFallback = Empty
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close False
End Function

Function GetConnectionString(filePath As String) As String
    Dim ext As String
    ext = LCase(Mid(filePath, InStrRev(filePath, ".") + 1))
    Select Case ext
        Case "xls"
            GetConnectionString = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & filePath & ";Extended Properties=""Excel 8.0;HDR=No;IMEX=1"";"
        Case "xlsx", "xlsm"
            GetConnectionString = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & filePath & ";Extended Properties=""Excel 12.0 Xml;HDR=No;IMEX=1"";"
        Case Else
            Err.Raise 5, , "Unsupported Excel format: " & ext
    End Select
End Function

' ============================================================
' HELPER FUNCTIONS
' ============================================================
Function LaySoNhanh(txt As String) As String
    Dim re As Object
    Set re = CreateObject("VBScript.RegExp")
    re.Pattern = "NHANH\s*(\d+)"
    re.IgnoreCase = True
    If re.Test(txt) Then
        LaySoNhanh = re.Execute(txt)(0).SubMatches(0)
    ElseIf InStr(1, txt, "DSHH", vbTextCompare) > 0 Then
        LaySoNhanh = "1"
    End If
End Function

Function FileMatch(fName As String, keyword As String) As Boolean
    FileMatch = InStr(1, LCase(fName), LCase(keyword)) > 0
End Function

Function ConvertVNToUSNumber(ByVal txt As String) As Double
    txt = Replace(txt, ".", "")
    txt = Replace(txt, ",", ".")
    ConvertVNToUSNumber = CDbl(txt)
End Function

Function thaythe(o As Variant) As String
    thaythe = Replace(CStr(o), ".", "/", , , vbTextCompare)
End Function

Private Function TryDocNgayGio(ByVal raw As Variant, ByRef result As Date) As Boolean
    Dim text As String, phanNgay As String, phanGio As String
    Dim p() As String, pos As Long
    Dim nam As Long, thang As Long, ngay As Long
    Dim value As Date

    result = 0
    On Error GoTo SaiDinhDang
    If VarType(raw) = vbDate Or (VarType(raw) <> vbString And IsNumeric(raw)) Then
        value = CDate(raw)
    Else
        ' Parse day/month/year explicitly, independent of Windows short-date settings.
        text = Replace(Replace(CStr(raw), vbCr, " "), vbLf, " ")
        text = Trim$(Replace(Replace(text, ChrW(160), " "), vbTab, " "))
        text = Replace(text, "T", " ")
        pos = InStr(text, " ")
        phanNgay = text
        If pos > 0 Then
            phanNgay = Left$(text, pos - 1)
            phanGio = Trim$(Mid$(text, pos + 1))
        End If
        p = Split(Replace(Replace(phanNgay, ".", "/"), "-", "/"), "/")
        If UBound(p) <> 2 Then Exit Function
        thang = CLng(p(1))
        If Len(p(0)) = 4 Then
            nam = CLng(p(0))
            ngay = CLng(p(2))
        Else
            nam = CLng(p(2))
            ngay = CLng(p(0))
        End If
        value = DateSerial(nam, thang, ngay)
        If Year(value) <> nam Or Month(value) <> thang Or Day(value) <> ngay Then Exit Function
        If Len(phanGio) > 0 Then value = value + TimeValue(phanGio)
    End If

    If value < 1 Then Exit Function
    result = value
    TryDocNgayGio = True
SaiDinhDang:
End Function

Private Function NgayRaKho(ByVal thoiDiemTK As Date, ByVal ngayPhieu As Date, _
        ByVal phieuTheoToKhai As Boolean, ByVal raKhoTruoc As Date) As Date
    Dim gioTKTrenPhieu As Date
    Dim raKho As Date
    gioTKTrenPhieu = ngayPhieu + TimeSerial(Hour(thoiDiemTK), Minute(thoiDiemTK), Second(thoiDiemTK))

    If phieuTheoToKhai Then
        raKho = DateAdd("n", 5, thoiDiemTK)
    ElseIf DateValue(thoiDiemTK) < ngayPhieu Then
        raKho = ngayPhieu + TimeSerial(9, 0, 0)
    ElseIf raKhoTruoc >= gioTKTrenPhieu And raKhoTruoc < ngayPhieu + 1 Then
        raKho = raKhoTruoc
    Else
        raKho = DateAdd("n", 10, gioTKTrenPhieu)
    End If

    If Int(raKho) = Int(raKhoTruoc) And raKho < raKhoTruoc Then
        raKho = raKhoTruoc
    End If
    NgayRaKho = raKho
End Function

Private Sub GanNgayXuatMau(ByVal info As Object, ByVal phieuTheoToKhai As Boolean, _
        ByRef raKhoTruoc As Date, ByRef cotC As Variant, ByRef cotT As Variant)
    Dim thoiDiemTK As Date, ngayPhieu As Date
    Dim coNgayTK As Boolean

    If info.Exists("ThoiDiemToKhai") Then
        coNgayTK = TryDocNgayGio(info("ThoiDiemToKhai"), thoiDiemTK)
    Else
        coNgayTK = TryDocNgayGio(info("NgayToKhai") & " " & info("GioToKhai"), thoiDiemTK)
    End If
    If phieuTheoToKhai Then
        If coNgayTK Then ngayPhieu = DateValue(thoiDiemTK)
    Else
        If TryDocNgayGio(info("NgayXuat"), ngayPhieu) Then
            ngayPhieu = DateValue(ngayPhieu)
        Else
            cotC = info("NgayXuat")
        End If
    End If

    If ngayPhieu > 0 Then cotC = ngayPhieu
    If coNgayTK And ngayPhieu > 0 Then
        raKhoTruoc = NgayRaKho(thoiDiemTK, ngayPhieu, phieuTheoToKhai, raKhoTruoc)
        cotT = raKhoTruoc
    Else
        raKhoTruoc = 0
        cotT = "Loi dinh dang"
    End If
End Sub

Function ChuanHoaNgay(ngayStr As String) As Date
    Dim p() As String
    p = Split(ngayStr, "/")
    If UBound(p) = 2 Then
        ChuanHoaNgay = DateSerial(CInt(p(2)), CInt(p(1)), CInt(p(0)))
    Else
        ChuanHoaNgay = 0
    End If
End Function

Function GhepngaygioCong1Gio(goc As String, ngayMoi As String) As String
    Dim gioGoc As Date, ngayGhep As Date, ngayGoc As Date, ketQua As Date
    On Error GoTo LoiNhap
    ngayGoc = ChuanHoaNgay(Left(goc, 10))
    ngayGhep = ChuanHoaNgay(ngayMoi)
    If ngayGoc < ngayGhep Then
        ketQua = ngayGhep + TimeValue("09:00:00")
    Else
        gioGoc = TimeValue(Mid(goc, 12))
        ketQua = ngayGhep + DateAdd("n", 10, gioGoc)
    End If
    GhepngaygioCong1Gio = Format(ketQua, "dd/mm/yyyy hh:mm:ss")
    Exit Function
LoiNhap:
    GhepngaygioCong1Gio = "Loi dinh dang"
End Function

Function GhepngaygioCong0Gio(goc As String, ngayMoi As String) As String
    Dim gioGoc As Date, ngayGhep As Date, ngayGoc As Date, ketQua As Date
    On Error GoTo LoiNhap
    ngayGoc = ChuanHoaNgay(Left(goc, 10))
    ngayGhep = ChuanHoaNgay(ngayMoi)
    If ngayGoc < ngayGhep Then
        GhepngaygioCong0Gio = Format(CDate(goc), "dd/mm/yyyy hh:mm:ss")
        Exit Function
    End If
    gioGoc = TimeValue(Mid(goc, 12))
    ketQua = ngayGhep + gioGoc
    GhepngaygioCong0Gio = Format(ketQua, "dd/mm/yyyy hh:mm:ss")
    Exit Function
LoiNhap:
    GhepngaygioCong0Gio = "Loi dinh dang"
End Function

Sub ChinhNgayRaKho_KhongLui(ws As Worksheet)
    Dim lastRow As Long
    Dim r       As Long
    Dim arrT()  As Variant
    Dim arrC()  As Variant

    lastRow = ws.Cells(ws.Rows.Count, "T").End(xlUp).Row
    If lastRow < 3 Then Exit Sub

    arrT = ws.Range("T1:T" & lastRow).Value
    arrC = ws.Range("C1:C" & lastRow).Value

    r = 2
    Do While r <= lastRow And Not IsDate(arrT(r, 1))
        r = r + 1
    Loop
    If r > lastRow Then Exit Sub

    Dim curVal  As String
    Dim prevVal As String
    Dim colCVal As String

    For r = r + 1 To lastRow
        curVal = CStr(arrT(r, 1))
        prevVal = CStr(arrT(r - 1, 1))
        colCVal = CStr(arrC(r, 1))
        If IsDate(curVal) Then
            If ChuanHoaNgay(Left(curVal, 10)) = ChuanHoaNgay(Left(colCVal, 10)) And _
               ChuanHoaNgay(Left(curVal, 10)) = ChuanHoaNgay(Left(prevVal, 10)) Then
                If CDate(curVal) < CDate(prevVal) Then
                    arrT(r, 1) = GhepngaygioCong0Gio(prevVal, Left(prevVal, 10))
                End If
            End If
        End If
    Next r

    ws.Range("T1:T" & lastRow).Value = arrT
End Sub

Private Function GetMaKho(maSoThue As String) As Variant
    Select Case maSoThue
        Case "0700257000":                      GetMaKho = 10
        Case "0800288411", "0800288411 - 002":  GetMaKho = 9
        Case "0800345772":                      GetMaKho = "UMC"
        Case "0800341545":                      GetMaKho = "TOYO"
        Case "2300290409":                      GetMaKho = "SEPV"
        Case Else:                              GetMaKho = ""
    End Select
End Function

Private Function TatOptimize(ByVal bOn As Boolean)
    With Application
        If bOn Then
            oldCalc = .Calculation
            .ScreenUpdating = False
            .EnableEvents = False
            .DisplayAlerts = False
            .DisplayStatusBar = False
            .AskToUpdateLinks = False
            .Calculation = xlCalculationManual
        Else
            .ScreenUpdating = True
            .EnableEvents = True
            .DisplayAlerts = True
            .DisplayStatusBar = True
            .AskToUpdateLinks = True
            .Calculation = oldCalc
        End If
    End With
End Function

' ============================================================
' XOA SHEET TAN
' ============================================================
Sub xoasheetan()
    Dim fso         As Object
    Dim fd          As Object
    Dim file        As Object
    Dim wbthis      As Workbook
    Dim wbchay      As Workbook
    Dim wsCenter    As Worksheet
    Dim ws2         As Worksheet
    Dim wschayPL    As Worksheet
    Dim duongdan    As String
    Dim lr          As Long
    Dim k           As Long
    Dim arrC        As Variant
    Dim arrOut()    As Variant
    Dim i           As Long

    Call TatOptimize(True)

    Set wbthis = ThisWorkbook
    Set wsCenter = wbthis.Worksheets("Center")
    duongdan = wsCenter.Range("E2").Value

    Set fso = CreateObject("Scripting.FileSystemObject")
    Set fd = fso.GetFolder(duongdan)

    Application.DisplayAlerts = False

    For Each file In fd.Files
        If IsExcelFile(file) Then
            If InStr(1, LCase(file.Name), "phu luc") > 0 Then
                Set wbchay = Workbooks.Open(file.Path, UpdateLinks:=False)

                For Each ws2 In wbchay.Worksheets
                    With ws2.UsedRange
                        .Value = .Value
                    End With
                Next ws2

                For i = wbchay.Worksheets.Count To 1 Step -1
                    Set ws2 = wbchay.Worksheets(i)
                    If ws2.Visible = xlSheetHidden _
                    Or ws2.Name = "TK" _
                    Or ws2.Name = "step 1- phu luc" _
                    Or ws2.Name = "Sheet 2-duplicate code" _
                    Or ws2.Name = "step 2 - gop ma" _
                    Or ws2.Name = "step 3- phu luc khai bao" Then
                        ws2.Delete
                    End If
                Next i

                Set wschayPL = wbchay.Worksheets(1)
                lr = wschayPL.Cells(wschayPL.Rows.Count, "C").End(xlUp).Row

                If lr >= 6 Then
                    arrC = wschayPL.Range("A6:G" & lr).Value
                    ReDim arrOut(1 To UBound(arrC, 1), 1 To 7)
                    arrOut = arrC
                    For k = 1 To UBound(arrC, 1)
                        If arrC(k, 3) <> "" Then
                            arrOut(k, 3) = "'" & arrC(k, 3)
                            arrOut(k, 5) = "'" & arrC(k, 3)
                        Else
                            arrOut(k, 3) = ""
                            arrOut(k, 5) = ""
                        End If
                    Next k
                    wschayPL.Range("A6:G" & lr).Value = arrOut
                End If

                wbchay.Close SaveChanges:=True
            End If
        End If
    Next file

    Application.DisplayAlerts = True
    Call TatOptimize(False)
End Sub

Function IsExcelFile(file As Object) As Boolean
    Dim ext As String
    ext = LCase(Mid(file.Name, InStrRev(file.Name, ".") + 1))
    IsExcelFile = (ext = "xls" Or ext = "xlsx" Or ext = "xlsm")
End Function

' ============================================================
' INIT MA NUOC
' ============================================================
Sub Init_MaNuoc()
    Set dictManuoc = CreateObject("Scripting.Dictionary")
    dictManuoc.CompareMode = vbTextCompare

    With dictManuoc
        .Add "ANDORRA", "AD"
        .Add "U ARB E", "AE"
        .Add "AFGNSTN", "AF"
        .Add "ANT BAR", "AG"
        .Add "ANGUILA", "AI"
        .Add "ALBANIA", "AL"
        .Add "ARMENIA", "AM"
        .Add "ANGOLA", "AO"
        .Add "ARGENT", "AR"
        .Add "A.SAMOA", "AS"
        .Add "AUSTRIA", "AT"
        .Add "AUSTRAL", "AU"
        .Add "N.ANTIL", "AW"
        .Add "AZERBAI", "AZ"
        .Add "BOS.HER", "BA"
        .Add "BARBADS", "BB"
        .Add "BANGLA", "BD"
        .Add "BELGIUM", "BE"
        .Add "BURKINA", "BF"
        .Add "BULGAR", "BG"
        .Add "BAHRAIN", "BH"
        .Add "BURUNDI", "BI"
        .Add "BENIN", "BJ"
        .Add "BERMUDA", "BM"
        .Add "BRUNEI", "BN"
        .Add "BOLIVIA", "BO"
        .Add "B.A.T.", "BQ"
        .Add "BRAZIL", "BR"
        .Add "BAHAMA", "BS"
        .Add "BHUTAN", "BT"
        .Add "BOTSWAN", "BW"
        .Add "BELARUS", "BY"
        .Add "BELIZE", "BZ"
        .Add "CANADA", "CA"
        .Add "OTH.AUS", "CC"
        .Add "ROCONGO", "CD"
        .Add "C.AFRCA", "CF"
        .Add "CONGO", "CG"
        .Add "SWITZLD", "CH"
        .Add "IVCOAST", "CI"
        .Add "COOK I.", "CK"
        .Add "CHILE", "CL"
        .Add "CAMROUN", "CM"
        .Add "CHINA", "CN"
        .Add "COLMBIA", "CO"
        .Add "CST RCA", "CR"
        .Add "CUBA", "CU"
        .Add "C VERDE", "CV"
        .Add "CURACAO", "CW"
        .Add "CHRISTM", "CX"
        .Add "CYPRUS", "CY"
        .Add "CZECHO", "CZ"
        .Add "GERMANY", "DE"
        .Add "DJIBOUT", "DJ"
        .Add "DENMARK", "DK"
        .Add "C DOMNC", "DM"
        .Add "DOMNICA", "DO"
        .Add "ALGERIA", "DZ"
        .Add "ECUADOR", "EC"
        .Add "ESTONIA", "EE"
        .Add "EGYPT", "EG"
        .Add "W.SAHAR", "EH"
        .Add "ERITREA", "ER"
        .Add "SPAIN", "ES"
        .Add "ETHIOP", "ET"
        .Add "EUUNION", "EU"
        .Add "FINLAND", "FI"
        .Add "FIJI", "FJ"
        .Add "FALKLND", "FK"
        .Add "MICRONE", "FM"
        .Add "FRANCE", "FR"
        .Add "GABON", "GA"
        .Add "U KING", "GB"
        .Add "GRENADA", "GD"
        .Add "GEORGIA", "GE"
        .Add "F.GIANA", "GF"
        .Add "GHANA", "GH"
        .Add "GIBRALT", "GI"
        .Add "GREENLD", "GL"
        .Add "GAMBIA", "GM"
        .Add "GUINEA", "GN"
        .Add "F.W.IND", "GP"
        .Add "EQ.GNEA", "GQ"
        .Add "GREECE", "GR"
        .Add "GUATMAL", "GT"
        .Add "GUAM", "GU"
        .Add "GINEA B", "GW"
        .Add "GUYANA", "GY"
        .Add "HG.KONG", "HK"
        .Add "HONDURS", "HN"
        .Add "CROATIA", "HR"
        .Add "HAITI", "HT"
        .Add "HUNGARY", "HU"
        .Add "INDNSIA", "ID"
        .Add "IRELAND", "IE"
        .Add "ISRAEL", "IL"
        .Add "INDIA", "IN"
        .Add "IRAQ", "IQ"
        .Add "IRAN", "IR"
        .Add "ICELAND", "IS"
        .Add "ITALY", "IT"
        .Add "JAMAICA", "JM"
        .Add "JORDAN", "JO"
        .Add "JAPAN", "JP"
        .Add "KENYA", "KE"
        .Add "KYRGYZ", "KG"
        .Add "CAMBOD", "KH"
        .Add "KIRIBAT", "KI"
        .Add "COMOROS", "KM"
        .Add "ST CHRI", "KN"
        .Add "N.KOREA", "KP"
        .Add "R.KOREA", "KR"
        .Add "KUWAIT", "KW"
        .Add "CAYMAN", "KY"
        .Add "KAZAKHS", "KZ"
        .Add "LAOS", "LA"
        .Add "LEBANON", "LB"
        .Add "ST.LUCI", "LC"
        .Add "SRILANK", "LK"
        .Add "LIBERIA", "LR"
        .Add "LESOTHO", "LS"
        .Add "LITHUAN", "LT"
        .Add "LUXMBRG", "LU"
        .Add "LATVIA", "LV"
        .Add "LIBYA", "LY"
        .Add "MOROCCO", "MA"
        .Add "MONACO", "MC"
        .Add "MOLDOVA", "MD"
        .Add "MONTNEG", "ME"
        .Add "MADAGAS", "MG"
        .Add "MARSHAL", "MH"
        .Add "MAKEDON", "MK"
        .Add "MALI", "ML"
        .Add "MYANMAR", "MM"
        .Add "MONGOL", "MN"
        .Add "MACAO", "MO"
        .Add "MARIANA", "MP"
        .Add "MARITAN", "MR"
        .Add "MONT SE", "MS"
        .Add "MALTA", "MT"
        .Add "MAURTUS", "MU"
        .Add "MALDIVE", "MV"
        .Add "MALAWI", "MW"
        .Add "MEXICO", "MX"
        .Add "MALYSIA", "MY"
        .Add "MOZAMBQ", "MZ"
        .Add "NAMIBIA", "NA"
        .Add "NEWCALD", "NC"
        .Add "NIGER", "NE"
        .Add "NIGERIA", "NG"
        .Add "NICARAG", "NI"
        .Add "NETHLDS", "NL"
        .Add "NORWAY", "NO"
        .Add "NEPAL", "NP"
        .Add "R.NAURU", "NR"
        .Add "NIUE", "NU"
        .Add "NEWZELD", "NZ"
        .Add "OMAN", "OM"
        .Add "PANAMA", "PA"
        .Add "PERU", "PE"
        .Add "F.POLYN", "PF"
        .Add "PAP NGA", "PG"
        .Add "PHILPIN", "PH"
        .Add "PAKISTN", "PK"
        .Add "POLAND", "PL"
        .Add "ST P MQ", "PM"
        .Add "PITCARN", "PN"
        .Add "PRTRICO", "PR"
        .Add "PALESTI", "PS"
        .Add "PORTUGL", "PT"
        .Add "PALAU", "PW"
        .Add "PARAGUA", "PY"
        .Add "QATAR", "QA"
        .Add "REUNION", "RE"
        .Add "ROMANIA", "RO"
        .Add "SERBIA", "RS"
        .Add "RUSSIAN", "RU"
        .Add "RWANDA", "RW"
        .Add "SU ARAB", "SA"
        .Add "SOLOMON", "SB"
        .Add "SEYCHEL", "SC"
        .Add "SUDAN", "SD"
        .Add "SWEDEN", "SE"
        .Add "SNGAPOR", "SG"
        .Add "ST.HELE", "SH"
        .Add "SLOVENI", "SI"
        .Add "SVALBAR", "SJ"
        .Add "SLOVAKI", "SK"
        .Add "SIERLEO", "SL"
        .Add "SANMARI", "SM"
        .Add "SENEGAL", "SN"
        .Add "SOMALIA", "SO"
        .Add "SURINAM", "SR"
        .Add "S.SUDAN", "SS"
        .Add "ST PRIN", "ST"
        .Add "SALVADR", "SV"
        .Add "SYRIA", "SY"
        .Add "SWAZLND", "SZ"
        .Add "TUK.CAI", "TC"
        .Add "CHAD", "TD"
        .Add "TOGO", "TG"
        .Add "THAILND", "TH"
        .Add "TADZHIK", "TJ"
        .Add "TOKELAU", "TK"
        .Add "TIMOR.L", "TL"
        .Add "TURKMEN", "TM"
        .Add "TUNISIA", "TN"
        .Add "TONGA", "TO"
        .Add "TURKEY", "TR"
        .Add "TRINIDD", "TT"
        .Add "TUVALU", "TV"
        .Add "TAIWAN", "TW"
        .Add "TANZNIA", "TZ"
        .Add "UKRAINE", "UA"
        .Add "UGANDA", "UG"
        .Add "U.S.A.", "US"
        .Add "URUGUAY", "UY"
        .Add "UZBEKIS", "UZ"
        .Add "VATICAN", "VA"
        .Add "ST.VINT", "VC"
        .Add "VENEZLA", "VE"
        .Add "B VIR I", "VG"
        .Add "A VIR I", "VI"
        .Add "VIETNAM", "VN"
        .Add "VANUATU", "VU"
        .Add "W.F.ILD", "WF"
        .Add "SAMOA", "WS"
        .Add "YEMEN", "YE"
        .Add "MAYOTTL", "YT"
        .Add "S.AFRCA", "ZA"
        .Add "ZAMBIA", "ZM"
        .Add "ZMBABWE", "ZW"
        .Add "UNKNOWN", "ZZ"
        .Add "AD", "AD"
        .Add "AE", "AE"
        .Add "AF", "AF"
        .Add "AG", "AG"
        .Add "AI", "AI"
        .Add "AL", "AL"
        .Add "AM", "AM"
        .Add "AO", "AO"
        .Add "AP", "AP"
        .Add "AR", "AR"
        .Add "AS", "AS"
        .Add "AT", "AT"
        .Add "AU", "AU"
        .Add "AW", "AW"
        .Add "AZ", "AZ"
        .Add "BA", "BA"
        .Add "BB", "BB"
        .Add "BD", "BD"
        .Add "BE", "BE"
        .Add "BF", "BF"
        .Add "BG", "BG"
        .Add "BH", "BH"
        .Add "BI", "BI"
        .Add "BJ", "BJ"
        .Add "BM", "BM"
        .Add "BN", "BN"
        .Add "BO", "BO"
        .Add "BQ", "BQ"
        .Add "BR", "BR"
        .Add "BS", "BS"
        .Add "BT", "BT"
        .Add "BW", "BW"
        .Add "BY", "BY"
        .Add "BZ", "BZ"
        .Add "CA", "CA"
        .Add "CN", "CN"
        .Add "DE", "DE"
        .Add "FR", "FR"
        .Add "GB", "GB"
        .Add "HK", "HK"
        .Add "ID", "ID"
        .Add "IN", "IN"
        .Add "IT", "IT"
        .Add "JP", "JP"
        .Add "KR", "KR"
        .Add "MX", "MX"
        .Add "MY", "MY"
        .Add "PH", "PH"
        .Add "SG", "SG"
        .Add "TH", "TH"
        .Add "TW", "TW"
        .Add "US", "US"
        .Add "VN", "VN"
        .Add "CHINA   ", "CN"
        .Add "KOREA", "KR"
        .Add "KOREA, REPUBLIC OF", "KR"
        .Add "THAILAND", "TH"
        .Add "CZECH REPUBLIC", "CZ"
        .Add "UNITED STATES", "US"
        .Add "PHILIPPINES", "PH"
    End With
End Sub

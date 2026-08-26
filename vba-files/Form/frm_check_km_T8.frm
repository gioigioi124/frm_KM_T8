VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frm_check_km_T8 
   Caption         =   "Kiem tra khuyen mai T8/2026"
   ClientHeight    =   7236
   ClientLeft      =   108
   ClientTop       =   456
   ClientWidth     =   12660
   OleObjectBlob   =   "frm_check_km_T8.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frm_check_km_T8"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Option Explicit

Const DEM_NHOM1 = "6010,6704,6104,6001,6701,6101,6901,7808,7810,13105,13101,13001,7800,13104,13004,13035,13135,13024,13124,6501,6601,6801,6811,6504,6604,6503,6603,6506,6606,6508,6608,13235,13335,13224,13324,7700,7900"
Const DEM_NHOM2 = "6008,6706,6106,6003,6703,6103"

Function IsHangThanhLy(maHH As String, tenHH As String) As Boolean
    Dim p As String: p = Left(maHH, 2)
    If p = "91" Or p = "88" Or p = "87" Or p = "95" Or p = "96" Or p = "93" Or p = "97" Then
        Dim t As String: t = UCase(tenHH & " " & maHH)
        If InStr(1, t, "TL") > 0 Or InStr(1, t, "CI") > 0 Or InStr(1, t, "PI") > 0 Then
            IsHangThanhLy = True
            Exit Function
        End If
    End If
    IsHangThanhLy = False
End Function

Function IsValidGa(maHH As String, tenHH As String) As Boolean
    Dim p As String: p = Left(maHH, 2)
    If p = "91" Or p = "88" Or p = "87" Or p = "95" Or p = "96" Or p = "93" Or p = "97" Then
        If IsHangThanhLy(maHH, tenHH) Then
            IsValidGa = False
            Exit Function
        End If
        Dim t As String: t = UCase(tenHH & " " & maHH)
        If InStr(1, t, "TM") > 0 Or InStr(1, t, "TMD") > 0 Or InStr(1, t, "TP") > 0 Or _
           InStr(1, t, "ST") > 0 Or InStr(1, t, "SD") > 0 Or InStr(1, t, "TD") > 0 Or _
           InStr(1, t, "TE") > 0 Then
            IsValidGa = True
            Exit Function
        End If
    End If
    IsValidGa = False
End Function

Function IsGaBoTL(maHH As String, tenHH As String) As Boolean
    IsGaBoTL = IsHangThanhLy(maHH, tenHH)
End Function

Function IsGaBoSD(maHH As String, tenHH As String) As Boolean
    If Left(maHH, 2) = "91" And Not IsHangThanhLy(maHH, tenHH) Then
        Dim t As String: t = UCase(tenHH & " " & maHH)
        If InStr(1, t, "SD") > 0 Or InStr(1, t, "TD") > 0 Or InStr(1, t, "TE") > 0 Then
            IsGaBoSD = True
            Exit Function
        End If
    End If
    IsGaBoSD = False
End Function

Function IsGaBoTM(maHH As String, tenHH As String) As Boolean
    If Left(maHH, 2) = "91" And Not IsHangThanhLy(maHH, tenHH) Then
        Dim t As String: t = UCase(tenHH & " " & maHH)
        If InStr(1, t, "TM") > 0 Or InStr(1, t, "TMD") > 0 Or InStr(1, t, "TP") > 0 Or InStr(1, t, "ST") > 0 Then
            IsGaBoTM = True
            Exit Function
        End If
    End If
    IsGaBoTM = False
End Function

Function MatchPrefix(ma As String, lst As String) As Boolean
    Dim arr() As String
    arr = Split(lst, ",")
    Dim i As Integer
    For i = 0 To UBound(arr)
        If Left(ma, Len(Trim(arr(i)))) = Trim(arr(i)) Then
            MatchPrefix = True
            Exit Function
        End If
    Next i
    MatchPrefix = False
End Function

Private Sub cmd_reset_Click()
    UserForm_Initialize
End Sub

Private Sub cmd_thoat_Click()
    Unload Me
End Sub

Private Sub UserForm_Initialize()
    Dim lastRow As Long
    Dim BaoCao As Variant
    Dim i As Long, j As Long
    Dim pDate As Variant, pMaKH As String, pTenKH As String
    Dim tMaHH As String, tTenHH As String
    Dim foundItems As Boolean
    Dim ws As Worksheet
    Set ws = ActiveSheet
    lastRow = ws.Range("A5").End(xlDown).row
    If lastRow < 5 Then Exit Sub
    BaoCao = ws.Range("A5:K" & lastRow).Value
    ListBox1.Clear
    ListBox1.ColumnCount = 1
    Const colNgay = 1
    Const colHD = 2
    Const colMaHH = 4
    Const colTenHH = 3
    Const colSL = 6
    Const colGia = 7
    Const colMaKH = 10
    Const colTenKH = 11
    Dim maKM As String
    Dim processedOrders As String: processedOrders = "|"
    Dim prefix As String
    Dim isKM As Boolean
    For i = 1 To UBound(BaoCao, 1)
        maKM = CStr(BaoCao(i, colMaHH))
        tTenHH = CStr(BaoCao(i, colTenHH))
        Dim vGia As Double: vGia = Val(CStr(BaoCao(i, colGia)))
        isKM = False
        If vGia <= 1000 Then
            If maKM = "920206045065" Then isKM = True
            If maKM = "92020604506512" Then isKM = True
            If (Left(maKM, 2) = "91" Or Left(maKM, 2) = "88" Or Left(maKM, 2) = "87" Or _
                Left(maKM, 2) = "95" Or Left(maKM, 2) = "96" Or Left(maKM, 2) = "93" Or _
                Left(maKM, 2) = "97") And Not IsHangThanhLy(maKM, tTenHH) Then isKM = True
            If Left(maKM, 6) = "980106" Then isKM = True
            If Left(maKM, 6) = "920206" Then isKM = True
        End If
        If isKM Then
            pDate = BaoCao(i, colNgay)
            If Not IsDate(pDate) Then GoTo SkipRow1
            If CDate(pDate) < DateSerial(2026, 8, 11) Or CDate(pDate) > DateSerial(2026, 9, 11) Then GoTo SkipRow1
            Dim pHD As String
            pMaKH = CStr(BaoCao(i, colMaKH))
            pTenKH = CStr(BaoCao(i, colTenKH))
            pHD = CStr(BaoCao(i, colHD))
            Dim orderKey As String
            orderKey = pDate & "_" & pMaKH & "_" & pHD
            If InStr(1, processedOrders, "|" & orderKey & "|") > 0 Then GoTo SkipRow1
            processedOrders = processedOrders & orderKey & "|"
            
            Dim SL_LoXo As Long: SL_LoXo = 0
            Dim SL_DemNhom1 As Long: SL_DemNhom1 = 0
            Dim SL_DemNhom2 As Long: SL_DemNhom2 = 0
            Dim SL_GaBo_SD As Double: SL_GaBo_SD = 0
            Dim SL_GaBo_TM As Double: SL_GaBo_TM = 0
            Dim SL_GaBo_Khac As Double: SL_GaBo_Khac = 0
            Dim SL_Mua_88 As Double: SL_Mua_88 = 0
            Dim SL_Mua_87 As Double: SL_Mua_87 = 0
            Dim SL_Mua_95 As Double: SL_Mua_95 = 0
            Dim SL_Mua_96 As Double: SL_Mua_96 = 0
            Dim SL_Mua_93 As Double: SL_Mua_93 = 0
            Dim SL_Mua_97 As Double: SL_Mua_97 = 0
            Dim SL_RuotChan_Mua As Double: SL_RuotChan_Mua = 0
            Dim Tong_RuotGoi_Mua As Double: Tong_RuotGoi_Mua = 0
            Dim dictRuotGoiMua As Object: Set dictRuotGoiMua = CreateObject("Scripting.Dictionary")
            
            Dim KM_Vimatt As Double: KM_Vimatt = 0
            Dim KM_Alias As Double: KM_Alias = 0
            Dim KM_GaBo As Double: KM_GaBo = 0
            Dim KM_88 As Double: KM_88 = 0
            Dim KM_87 As Double: KM_87 = 0
            Dim KM_95 As Double: KM_95 = 0
            Dim KM_96 As Double: KM_96 = 0
            Dim KM_93 As Double: KM_93 = 0
            Dim KM_97 As Double: KM_97 = 0
            Dim KM_RuotChan As Double: KM_RuotChan = 0
            Dim dictRuotGoiKM As Object: Set dictRuotGoiKM = CreateObject("Scripting.Dictionary")
            
            For j = 1 To UBound(BaoCao, 1)
                If BaoCao(j, colNgay) = pDate And CStr(BaoCao(j, colMaKH)) = pMaKH And CStr(BaoCao(j, colHD)) = pHD Then
                    tMaHH = CStr(BaoCao(j, colMaHH))
                    tTenHH = CStr(BaoCao(j, colTenHH))
                    Dim vG As Double: vG = Val(CStr(BaoCao(j, colGia)))
                    Dim vS As Double: vS = Val(CStr(BaoCao(j, colSL)))
                    If vG <= 1000 Then
                        If tMaHH = "920206045065" Then
                            KM_Vimatt = KM_Vimatt + vS
                        ElseIf tMaHH = "92020604506512" Then
                            KM_Alias = KM_Alias + vS
                        ElseIf Left(tMaHH, 2) = "91" And Not IsHangThanhLy(tMaHH, tTenHH) Then
                            KM_GaBo = KM_GaBo + vS
                        ElseIf Left(tMaHH, 2) = "88" And Not IsHangThanhLy(tMaHH, tTenHH) Then
                            KM_88 = KM_88 + vS
                        ElseIf Left(tMaHH, 2) = "87" And Not IsHangThanhLy(tMaHH, tTenHH) Then
                            KM_87 = KM_87 + vS
                        ElseIf Left(tMaHH, 2) = "95" And Not IsHangThanhLy(tMaHH, tTenHH) Then
                            KM_95 = KM_95 + vS
                        ElseIf Left(tMaHH, 2) = "96" And Not IsHangThanhLy(tMaHH, tTenHH) Then
                            KM_96 = KM_96 + vS
                        ElseIf Left(tMaHH, 2) = "93" And Not IsHangThanhLy(tMaHH, tTenHH) Then
                            KM_93 = KM_93 + vS
                        ElseIf Left(tMaHH, 2) = "97" And Not IsHangThanhLy(tMaHH, tTenHH) Then
                            KM_97 = KM_97 + vS
                        ElseIf Left(tMaHH, 6) = "980106" Then
                            KM_RuotChan = KM_RuotChan + vS
                        ElseIf Left(tMaHH, 6) = "920206" Then
                            dictRuotGoiKM(tMaHH) = dictRuotGoiKM(tMaHH) + vS
                        End If
                    Else
                        prefix = Left(tMaHH, 2)
                        If prefix = "80" Or prefix = "81" Then
                            SL_LoXo = SL_LoXo + vS
                        ElseIf MatchPrefix(tMaHH, DEM_NHOM1) Then
                            SL_DemNhom1 = SL_DemNhom1 + vS
                        ElseIf MatchPrefix(tMaHH, DEM_NHOM2) Then
                            SL_DemNhom2 = SL_DemNhom2 + vS
                        End If
                        
                        If prefix = "91" And Not IsHangThanhLy(tMaHH, tTenHH) Then
                            If IsGaBoSD(tMaHH, tTenHH) Then
                                SL_GaBo_SD = SL_GaBo_SD + vS
                            ElseIf IsGaBoTM(tMaHH, tTenHH) Then
                                SL_GaBo_TM = SL_GaBo_TM + vS
                            Else
                                SL_GaBo_Khac = SL_GaBo_Khac + vS
                            End If
                        End If
                        
                        If Not IsHangThanhLy(tMaHH, tTenHH) Then
                            If prefix = "88" Then SL_Mua_88 = SL_Mua_88 + vS
                            If prefix = "87" Then SL_Mua_87 = SL_Mua_87 + vS
                            If prefix = "95" Then SL_Mua_95 = SL_Mua_95 + vS
                            If prefix = "96" Then SL_Mua_96 = SL_Mua_96 + vS
                            If prefix = "93" Then SL_Mua_93 = SL_Mua_93 + vS
                            If prefix = "97" Then SL_Mua_97 = SL_Mua_97 + vS
                        End If
                        
                        If Left(tMaHH, 6) = "980106" Then
                            SL_RuotChan_Mua = SL_RuotChan_Mua + vS
                        End If
                        
                        If Left(tMaHH, 6) = "920206" Then
                            Tong_RuotGoi_Mua = Tong_RuotGoi_Mua + vS
                            dictRuotGoiMua(tMaHH) = dictRuotGoiMua(tMaHH) + vS
                        End If
                    End If
                End If
            Next j
            
            Dim Quota_Vimatt_Dem As Long
            Quota_Vimatt_Dem = (SL_LoXo * 2) + SL_DemNhom1 + Int(SL_DemNhom2 / 2)
            
            Dim Total_GaBo_Mua As Double
            Total_GaBo_Mua = SL_GaBo_SD + SL_GaBo_TM + SL_GaBo_Khac
            Dim Quota_GaBo As Long: Quota_GaBo = Int(Total_GaBo_Mua / 10)
            
            Dim Quota_Alias As Double: Quota_Alias = SL_GaBo_SD
            Dim remGaBoAfterFree As Double: remGaBoAfterFree = Total_GaBo_Mua - (KM_GaBo * 10)
            If remGaBoAfterFree < 0 Then remGaBoAfterFree = 0
            If Quota_Alias > remGaBoAfterFree Then Quota_Alias = remGaBoAfterFree
            
            Dim setsUsedForAlias As Double
            setsUsedForAlias = KM_Alias
            If setsUsedForAlias > Quota_Alias Then setsUsedForAlias = Quota_Alias
            
            Dim remGaBoForVimatt As Double
            remGaBoForVimatt = remGaBoAfterFree - setsUsedForAlias
            If remGaBoForVimatt < 0 Then remGaBoForVimatt = 0
            
            Dim Quota_Vimatt_Ga As Double: Quota_Vimatt_Ga = SL_GaBo_TM
            If Quota_Vimatt_Ga > remGaBoForVimatt Then Quota_Vimatt_Ga = remGaBoForVimatt
            
            Dim Quota_Vimatt As Long
            Quota_Vimatt = Quota_Vimatt_Dem + Quota_Vimatt_Ga
            
            If KM_Vimatt > Quota_Vimatt And Tong_RuotGoi_Mua >= 200 Then
                Dim qVimatt200 As Double: qVimatt200 = 0
                If dictRuotGoiMua.Exists("920206045065") Then qVimatt200 = Int(dictRuotGoiMua("920206045065") / 10)
                Dim excessV As Double: excessV = KM_Vimatt - Quota_Vimatt
                If excessV <= qVimatt200 Then
                    dictRuotGoiKM("920206045065") = excessV
                    KM_Vimatt = Quota_Vimatt
                Else
                    dictRuotGoiKM("920206045065") = qVimatt200
                    KM_Vimatt = Quota_Vimatt + (excessV - qVimatt200)
                End If
            End If
            
            Dim Quota_88 As Long: Quota_88 = Int(SL_Mua_88 / 10)
            Dim Quota_87 As Long: Quota_87 = Int(SL_Mua_87 / 10)
            Dim Quota_95 As Long: Quota_95 = Int(SL_Mua_95 / 10)
            Dim Quota_96 As Long: Quota_96 = Int(SL_Mua_96 / 10)
            Dim Quota_93 As Long: Quota_93 = Int(SL_Mua_93 / 10)
            Dim Quota_97 As Long: Quota_97 = Int(SL_Mua_97 / 10)
            Dim Quota_RuotChan As Long: Quota_RuotChan = IIf(SL_RuotChan_Mua >= 100, Int(SL_RuotChan_Mua / 100) * 10, 0)
            
            ListBox1.AddItem Format(pDate, "dd/MM/yyyy") & "|" & pHD & "|" & pMaKH & "|" & pTenKH
            If KM_Vimatt > 0 Then ListBox1.AddItem "                      KM: " & KM_Vimatt & " ruot goi VIMATT"
            If KM_Alias > 0 Then ListBox1.AddItem "                      KM: " & KM_Alias & " ruot goi ALIAS"
            If KM_GaBo > 0 Then ListBox1.AddItem "                      KM: " & KM_GaBo & " ga bo"
            If KM_88 > 0 Then ListBox1.AddItem "                      KM: " & KM_88 & " ga chun + 2 vo goi"
            If KM_87 > 0 Then ListBox1.AddItem "                      KM: " & KM_87 & " ga chun chan + 2 vo goi"
            If KM_95 > 0 Then ListBox1.AddItem "                      KM: " & KM_95 & " ga chun"
            If KM_96 > 0 Then ListBox1.AddItem "                      KM: " & KM_96 & " vo goi"
            If KM_93 > 0 Then ListBox1.AddItem "                      KM: " & KM_93 & " vo chan"
            If KM_97 > 0 Then ListBox1.AddItem "                      KM: " & KM_97 & " chan he / 4 mua"
            If KM_RuotChan > 0 Then ListBox1.AddItem "                      KM: " & KM_RuotChan & " ruot chan (980106)"
            Dim k As Variant
            For Each k In dictRuotGoiKM.Keys
                ListBox1.AddItem "                      KM: " & dictRuotGoiKM(k) & " ruot goi " & k
            Next k
            
            foundItems = False
            For j = 1 To UBound(BaoCao, 1)
                If BaoCao(j, colNgay) = pDate And CStr(BaoCao(j, colMaKH)) = pMaKH And CStr(BaoCao(j, colHD)) = pHD And Val(CStr(BaoCao(j, colGia))) > 1000 Then
                    tMaHH = CStr(BaoCao(j, colMaHH))
                    tTenHH = CStr(BaoCao(j, colTenHH))
                    Dim isP As Boolean: isP = False
                    prefix = Left(tMaHH, 2)
                    If prefix = "80" Or prefix = "81" Then isP = True
                    If MatchPrefix(tMaHH, DEM_NHOM1) Then isP = True
                    If MatchPrefix(tMaHH, DEM_NHOM2) Then isP = True
                    If (prefix = "91" Or prefix = "88" Or prefix = "87" Or prefix = "95" Or prefix = "96" Or prefix = "93" Or prefix = "97") And Not IsHangThanhLy(tMaHH, tTenHH) Then isP = True
                    If Left(tMaHH, 6) = "980106" Then isP = True
                    If Left(tMaHH, 6) = "920206" Then isP = True
                    If isP Then
                        foundItems = True
                        ListBox1.AddItem "     + Mua: " & tMaHH & " - " & tTenHH & " | SL: " & BaoCao(j, colSL)
                    End If
                End If
            Next j
            If Not foundItems Then
                ListBox1.AddItem "      + (Khong co san pham khop)"
            End If
            
            Dim errVimatt As String, errAlias As String, errGaBo As String, errLe As String, errRuotChan As String, errRuotGoi As String
            errVimatt = "": errAlias = "": errGaBo = "": errLe = "": errRuotChan = "": errRuotGoi = ""
            
            If KM_Vimatt > Quota_Vimatt Then errVimatt = " (Sai Vimatt: Quota " & Quota_Vimatt & " nhung KM " & KM_Vimatt & ")"
            If KM_Alias > Quota_Alias Then errAlias = " (Sai Alias: Quota " & Quota_Alias & " nhung KM " & KM_Alias & ")"
            If KM_GaBo > Quota_GaBo Then errGaBo = " (Sai Ga bo 10 tang 1: Quota " & Quota_GaBo & " nhung KM " & KM_GaBo & ")"
            
            If KM_88 > Quota_88 Then errLe = errLe & " (Thua " & (KM_88 - Quota_88) & " ga chun+2 vo goi)"
            If KM_87 > Quota_87 Then errLe = errLe & " (Thua " & (KM_87 - Quota_87) & " ga chun chan+2 vo goi)"
            If KM_95 > Quota_95 Then errLe = errLe & " (Thua " & (KM_95 - Quota_95) & " ga chun)"
            If KM_96 > Quota_96 Then errLe = errLe & " (Thua " & (KM_96 - Quota_96) & " vo goi)"
            If KM_93 > Quota_93 Then errLe = errLe & " (Thua " & (KM_93 - Quota_93) & " vo chan)"
            If KM_97 > Quota_97 Then errLe = errLe & " (Thua " & (KM_97 - Quota_97) & " chan he/4 mua)"
            If KM_RuotChan > Quota_RuotChan Then errRuotChan = " (Sai Ruot chan: Quota " & Quota_RuotChan & " nhung KM " & KM_RuotChan & ")"
            
            If Tong_RuotGoi_Mua >= 200 Then
                For Each k In dictRuotGoiKM.Keys
                    Dim qGoi As Long: qGoi = 0
                    If dictRuotGoiMua.Exists(k) Then qGoi = Int(dictRuotGoiMua(k) / 10)
                    If dictRuotGoiKM(k) > qGoi Then
                        errRuotGoi = errRuotGoi & " (Sai Goi " & k & ": Quota " & qGoi & " nhung KM " & dictRuotGoiKM(k) & ")"
                    End If
                Next k
            Else
                Dim totalKMRuotGoi As Long: totalKMRuotGoi = 0
                For Each k In dictRuotGoiKM.Keys
                    totalKMRuotGoi = totalKMRuotGoi + dictRuotGoiKM(k)
                Next k
                If totalKMRuotGoi > 0 Then
                    errRuotGoi = " (Sai Goi: Mua Tong " & Tong_RuotGoi_Mua & " < 200 nhung co KM " & totalKMRuotGoi & ")"
                End If
            End If
            
            If errVimatt = "" And errAlias = "" And errGaBo = "" And errLe = "" And errRuotChan = "" And errRuotGoi = "" Then
                ListBox1.AddItem "   =>                                                                                                                                              Chinh xac"
            Else
                ListBox1.AddItem "   => " & String(40, "#") & " Loi! " & errVimatt & errAlias & errGaBo & errLe & errRuotChan & errRuotGoi & String(40, "#")
            End If
            ListBox1.AddItem String(80, "-")
SkipRow1:
        End If
    Next i
    If ListBox1.ListCount = 0 Then
        ListBox1.AddItem "=> Khong co du lieu khuyen mai."
    End If
End Sub

Private Sub cmd_check_Click()
    Dim ws As Worksheet
    Dim BaoCao As Variant
    Dim lastRow As Long
    Dim i As Long, j As Long
    Dim pMaKH As String, pTenKH As String
    Dim pDate As Variant
    Dim countLoi As Long
    Set ws = ActiveSheet
    lastRow = ws.Range("A5").End(xlDown).row
    If lastRow < 5 Then Exit Sub
    BaoCao = ws.Range("A5:K" & lastRow).Value
    ListBox1.Clear
    ListBox1.ColumnCount = 1
    ListBox1.ColumnWidths = "100 pt"
    Const colNgay = 1
    Const colHD = 2
    Const colMaHH = 4
    Const colTenHH = 3
    Const colSL = 6
    Const colGia = 7
    Const colMaKH = 10
    Const colTenKH = 11
    ListBox1.AddItem String(50, "=")
    ListBox1.AddItem "  Bao cao KM bi tinh tien (Thang 8)"
    ListBox1.AddItem String(50, "=")
    ListBox1.AddItem ""
    countLoi = 0
    Dim processedOrders As String: processedOrders = "|"
    Dim prefix As String, tMaHH As String, tTenHH As String
    Dim isP As Boolean
    For i = 1 To UBound(BaoCao, 1)
        tMaHH = CStr(BaoCao(i, colMaHH))
        tTenHH = CStr(BaoCao(i, colTenHH))
        Dim vGia As Double: vGia = Val(CStr(BaoCao(i, colGia)))
        isP = False
        prefix = Left(tMaHH, 2)
        If prefix = "80" Or prefix = "81" Then isP = True
        If MatchPrefix(tMaHH, DEM_NHOM1) Then isP = True
        If MatchPrefix(tMaHH, DEM_NHOM2) Then isP = True
        If (prefix = "91" Or prefix = "88" Or prefix = "87" Or prefix = "95" Or prefix = "96" Or prefix = "93" Or prefix = "97") And Not IsHangThanhLy(tMaHH, tTenHH) Then isP = True
        If Left(tMaHH, 6) = "980106" Then isP = True
        If Left(tMaHH, 6) = "920206" Then isP = True
        
        If isP Then
            pDate = BaoCao(i, colNgay)
            If Not IsDate(pDate) Then GoTo SkipRow2
            If CDate(pDate) < DateSerial(2026, 8, 11) Or CDate(pDate) > DateSerial(2026, 9, 11) Then GoTo SkipRow2
            pMaKH = CStr(BaoCao(i, colMaKH))
            pTenKH = CStr(BaoCao(i, colTenKH))
            Dim pHD As String
            pHD = CStr(BaoCao(i, colHD))
            Dim orderKey As String
            orderKey = pDate & "_" & pMaKH & "_" & pHD
            If InStr(1, processedOrders, "|" & orderKey & "|") > 0 Then GoTo SkipRow2
            processedOrders = processedOrders & orderKey & "|"
            
            Dim SL_LoXo As Long: SL_LoXo = 0
            Dim SL_DemNhom1 As Long: SL_DemNhom1 = 0
            Dim SL_DemNhom2 As Long: SL_DemNhom2 = 0
            Dim SL_GaBo_SD As Double: SL_GaBo_SD = 0
            Dim SL_GaBo_TM As Double: SL_GaBo_TM = 0
            Dim SL_GaBo_Khac As Double: SL_GaBo_Khac = 0
            Dim SL_Mua_88 As Double: SL_Mua_88 = 0
            Dim SL_Mua_87 As Double: SL_Mua_87 = 0
            Dim SL_Mua_95 As Double: SL_Mua_95 = 0
            Dim SL_Mua_96 As Double: SL_Mua_96 = 0
            Dim SL_Mua_93 As Double: SL_Mua_93 = 0
            Dim SL_Mua_97 As Double: SL_Mua_97 = 0
            Dim SL_RuotChan_Mua As Double: SL_RuotChan_Mua = 0
            Dim Tong_RuotGoi_Mua As Double: Tong_RuotGoi_Mua = 0
            Dim dictRuotGoiMua As Object: Set dictRuotGoiMua = CreateObject("Scripting.Dictionary")
            
            Dim KM_Vimatt As Double: KM_Vimatt = 0
            Dim KM_Alias As Double: KM_Alias = 0
            Dim KM_GaBo As Double: KM_GaBo = 0
            Dim KM_88 As Double: KM_88 = 0
            Dim KM_87 As Double: KM_87 = 0
            Dim KM_95 As Double: KM_95 = 0
            Dim KM_96 As Double: KM_96 = 0
            Dim KM_93 As Double: KM_93 = 0
            Dim KM_97 As Double: KM_97 = 0
            Dim KM_RuotChan As Double: KM_RuotChan = 0
            Dim dictRuotGoiKM As Object: Set dictRuotGoiKM = CreateObject("Scripting.Dictionary")
            
            Dim KM_Vimatt_C As Double: KM_Vimatt_C = 0
            Dim KM_Alias_C As Double: KM_Alias_C = 0
            Dim KM_GaBo_C As Double: KM_GaBo_C = 0
            Dim KM_88_C As Double: KM_88_C = 0
            Dim KM_87_C As Double: KM_87_C = 0
            Dim KM_95_C As Double: KM_95_C = 0
            Dim KM_96_C As Double: KM_96_C = 0
            Dim KM_93_C As Double: KM_93_C = 0
            Dim KM_97_C As Double: KM_97_C = 0
            Dim KM_RuotChan_C As Double: KM_RuotChan_C = 0
            Dim dictRuotGoi_C As Object: Set dictRuotGoi_C = CreateObject("Scripting.Dictionary")
            
            For j = 1 To UBound(BaoCao, 1)
                If BaoCao(j, colNgay) = pDate And CStr(BaoCao(j, colMaKH)) = pMaKH And CStr(BaoCao(j, colHD)) = pHD Then
                    Dim t2 As String: t2 = CStr(BaoCao(j, colMaHH))
                    Dim ten2 As String: ten2 = CStr(BaoCao(j, colTenHH))
                    Dim vG As Double: vG = Val(CStr(BaoCao(j, colGia)))
                    Dim vS As Double: vS = Val(CStr(BaoCao(j, colSL)))
                    
                    If t2 = "920206045065" Then
                        If vG <= 1000 Then KM_Vimatt = KM_Vimatt + vS Else KM_Vimatt_C = KM_Vimatt_C + vS
                    ElseIf t2 = "92020604506512" Then
                        If vG <= 1000 Then KM_Alias = KM_Alias + vS Else KM_Alias_C = KM_Alias_C + vS
                    ElseIf Left(t2, 2) = "91" And Not IsHangThanhLy(t2, ten2) Then
                        If vG <= 1000 Then KM_GaBo = KM_GaBo + vS Else KM_GaBo_C = KM_GaBo_C + vS
                    ElseIf Left(t2, 2) = "88" And Not IsHangThanhLy(t2, ten2) Then
                        If vG <= 1000 Then KM_88 = KM_88 + vS Else KM_88_C = KM_88_C + vS
                    ElseIf Left(t2, 2) = "87" And Not IsHangThanhLy(t2, ten2) Then
                        If vG <= 1000 Then KM_87 = KM_87 + vS Else KM_87_C = KM_87_C + vS
                    ElseIf Left(t2, 2) = "95" And Not IsHangThanhLy(t2, ten2) Then
                        If vG <= 1000 Then KM_95 = KM_95 + vS Else KM_95_C = KM_95_C + vS
                    ElseIf Left(t2, 2) = "96" And Not IsHangThanhLy(t2, ten2) Then
                        If vG <= 1000 Then KM_96 = KM_96 + vS Else KM_96_C = KM_96_C + vS
                    ElseIf Left(t2, 2) = "93" And Not IsHangThanhLy(t2, ten2) Then
                        If vG <= 1000 Then KM_93 = KM_93 + vS Else KM_93_C = KM_93_C + vS
                    ElseIf Left(t2, 2) = "97" And Not IsHangThanhLy(t2, ten2) Then
                        If vG <= 1000 Then KM_97 = KM_97 + vS Else KM_97_C = KM_97_C + vS
                    ElseIf Left(t2, 6) = "980106" Then
                        If vG <= 1000 Then KM_RuotChan = KM_RuotChan + vS Else KM_RuotChan_C = KM_RuotChan_C + vS
                    ElseIf Left(t2, 6) = "920206" Then
                        If vG <= 1000 Then
                            dictRuotGoiKM(t2) = dictRuotGoiKM(t2) + vS
                        Else
                            dictRuotGoi_C(t2) = dictRuotGoi_C(t2) + vS
                        End If
                    End If
                    
                    If vG > 1000 Then
                        Dim p2 As String: p2 = Left(t2, 2)
                        If p2 = "80" Or p2 = "81" Then
                            SL_LoXo = SL_LoXo + vS
                        ElseIf MatchPrefix(t2, DEM_NHOM1) Then
                            SL_DemNhom1 = SL_DemNhom1 + vS
                        ElseIf MatchPrefix(t2, DEM_NHOM2) Then
                            SL_DemNhom2 = SL_DemNhom2 + vS
                        End If
                        
                        If p2 = "91" And Not IsHangThanhLy(t2, ten2) Then
                            If IsGaBoSD(t2, ten2) Then
                                SL_GaBo_SD = SL_GaBo_SD + vS
                            ElseIf IsGaBoTM(t2, ten2) Then
                                SL_GaBo_TM = SL_GaBo_TM + vS
                            Else
                                SL_GaBo_Khac = SL_GaBo_Khac + vS
                            End If
                        End If
                        
                        If Not IsHangThanhLy(t2, ten2) Then
                            If p2 = "88" Then SL_Mua_88 = SL_Mua_88 + vS
                            If p2 = "87" Then SL_Mua_87 = SL_Mua_87 + vS
                            If p2 = "95" Then SL_Mua_95 = SL_Mua_95 + vS
                            If p2 = "96" Then SL_Mua_96 = SL_Mua_96 + vS
                            If p2 = "93" Then SL_Mua_93 = SL_Mua_93 + vS
                            If p2 = "97" Then SL_Mua_97 = SL_Mua_97 + vS
                        End If
                        
                        If Left(t2, 6) = "980106" Then
                            SL_RuotChan_Mua = SL_RuotChan_Mua + vS
                        End If
                        
                        If Left(t2, 6) = "920206" Then
                            Tong_RuotGoi_Mua = Tong_RuotGoi_Mua + vS
                            dictRuotGoiMua(t2) = dictRuotGoiMua(t2) + vS
                        End If
                    End If
                End If
            Next j
            
            Dim Quota_Vimatt_Dem As Long
            Quota_Vimatt_Dem = (SL_LoXo * 2) + SL_DemNhom1 + Int(SL_DemNhom2 / 2)
            
            Dim Total_GaBo_Mua As Double
            Total_GaBo_Mua = SL_GaBo_SD + SL_GaBo_TM + SL_GaBo_Khac
            Dim Quota_GaBo As Long: Quota_GaBo = Int(Total_GaBo_Mua / 10)
            
            Dim Quota_Alias As Double: Quota_Alias = SL_GaBo_SD
            Dim remGaBoAfterFree As Double: remGaBoAfterFree = Total_GaBo_Mua - (KM_GaBo * 10)
            If remGaBoAfterFree < 0 Then remGaBoAfterFree = 0
            If Quota_Alias > remGaBoAfterFree Then Quota_Alias = remGaBoAfterFree
            
            Dim setsUsedForAlias As Double
            setsUsedForAlias = KM_Alias
            If setsUsedForAlias > Quota_Alias Then setsUsedForAlias = Quota_Alias
            
            Dim remGaBoForVimatt As Double
            remGaBoForVimatt = remGaBoAfterFree - setsUsedForAlias
            If remGaBoForVimatt < 0 Then remGaBoForVimatt = 0
            
            Dim Quota_Vimatt_Ga As Double: Quota_Vimatt_Ga = SL_GaBo_TM
            If Quota_Vimatt_Ga > remGaBoForVimatt Then Quota_Vimatt_Ga = remGaBoForVimatt
            
            Dim Quota_Vimatt As Long
            Quota_Vimatt = Quota_Vimatt_Dem + Quota_Vimatt_Ga
            
            If KM_Vimatt > Quota_Vimatt And Tong_RuotGoi_Mua >= 200 Then
                Dim qVimatt200 As Double: qVimatt200 = 0
                If dictRuotGoiMua.Exists("920206045065") Then qVimatt200 = Int(dictRuotGoiMua("920206045065") / 10)
                Dim excessV2 As Double: excessV2 = KM_Vimatt - Quota_Vimatt
                If excessV2 <= qVimatt200 Then
                    dictRuotGoiKM("920206045065") = excessV2
                    KM_Vimatt = Quota_Vimatt
                Else
                    dictRuotGoiKM("920206045065") = qVimatt200
                    KM_Vimatt = Quota_Vimatt + (excessV2 - qVimatt200)
                End If
            End If
            
            Dim Quota_88 As Long: Quota_88 = Int(SL_Mua_88 / 10)
            Dim Quota_87 As Long: Quota_87 = Int(SL_Mua_87 / 10)
            Dim Quota_95 As Long: Quota_95 = Int(SL_Mua_95 / 10)
            Dim Quota_96 As Long: Quota_96 = Int(SL_Mua_96 / 10)
            Dim Quota_93 As Long: Quota_93 = Int(SL_Mua_93 / 10)
            Dim Quota_97 As Long: Quota_97 = Int(SL_Mua_97 / 10)
            Dim Quota_RuotChan As Long: Quota_RuotChan = IIf(SL_RuotChan_Mua >= 100, Int(SL_RuotChan_Mua / 100) * 10, 0)
            
            Dim hasError As Boolean: hasError = False
            Dim errMsg As String: errMsg = ""
            
            If Quota_Vimatt > KM_Vimatt And KM_Vimatt_C > 0 Then
                hasError = True
                errMsg = errMsg & "=> Loi Vimatt: Co " & Quota_Vimatt & " quota nhung chi KM " & KM_Vimatt & vbCrLf
                errMsg = errMsg & "   + Phat hien " & KM_Vimatt_C & " ruot goi Vimatt bi tinh tien!" & vbCrLf
            End If
            
            If Quota_Alias > KM_Alias And KM_Alias_C > 0 Then
                hasError = True
                errMsg = errMsg & "=> Loi Alias: Co " & Quota_Alias & " quota nhung chi KM " & KM_Alias & vbCrLf
                errMsg = errMsg & "   + Phat hien " & KM_Alias_C & " ruot goi Alias bi tinh tien!" & vbCrLf
            End If
            
            If Quota_GaBo > KM_GaBo And KM_GaBo_C > 0 Then
                hasError = True
                errMsg = errMsg & "=> Loi Ga bo (10 tang 1): Co " & Quota_GaBo & " quota nhung chi KM " & KM_GaBo & vbCrLf
                errMsg = errMsg & "   + Phat hien " & KM_GaBo_C & " bo Ga bo bi tinh tien!" & vbCrLf
            End If
            
            If Quota_88 > KM_88 And KM_88_C > 0 Then
                hasError = True
                errMsg = errMsg & "=> Loi Ga chun+2 vo goi (88): Co " & Quota_88 & " quota nhung chi KM " & KM_88 & " (Phat hien " & KM_88_C & " bi tinh tien!)" & vbCrLf
            End If
            If Quota_87 > KM_87 And KM_87_C > 0 Then
                hasError = True
                errMsg = errMsg & "=> Loi Ga chun chan+2 vo goi (87): Co " & Quota_87 & " quota nhung chi KM " & KM_87 & " (Phat hien " & KM_87_C & " bi tinh tien!)" & vbCrLf
            End If
            If Quota_95 > KM_95 And KM_95_C > 0 Then
                hasError = True
                errMsg = errMsg & "=> Loi Ga chun (95): Co " & Quota_95 & " quota nhung chi KM " & KM_95 & " (Phat hien " & KM_95_C & " bi tinh tien!)" & vbCrLf
            End If
            If Quota_96 > KM_96 And KM_96_C > 0 Then
                hasError = True
                errMsg = errMsg & "=> Loi Vo goi (96): Co " & Quota_96 & " quota nhung chi KM " & KM_96 & " (Phat hien " & KM_96_C & " bi tinh tien!)" & vbCrLf
            End If
            If Quota_93 > KM_93 And KM_93_C > 0 Then
                hasError = True
                errMsg = errMsg & "=> Loi Vo chan (93): Co " & Quota_93 & " quota nhung chi KM " & KM_93 & " (Phat hien " & KM_93_C & " bi tinh tien!)" & vbCrLf
            End If
            If Quota_97 > KM_97 And KM_97_C > 0 Then
                hasError = True
                errMsg = errMsg & "=> Loi Chan he/4 mua (97): Co " & Quota_97 & " quota nhung chi KM " & KM_97 & " (Phat hien " & KM_97_C & " bi tinh tien!)" & vbCrLf
            End If
            
            If Quota_RuotChan > KM_RuotChan And KM_RuotChan_C > 0 Then
                hasError = True
                errMsg = errMsg & "=> Loi Ruot chan (980106): Co " & Quota_RuotChan & " quota nhung chi KM " & KM_RuotChan & " (Phat hien " & KM_RuotChan_C & " bi tinh tien!)" & vbCrLf
            End If
            
            If Tong_RuotGoi_Mua >= 200 Then
                Dim k_g As Variant
                For Each k_g In dictRuotGoiMua.Keys
                    Dim q_g As Long: q_g = Int(dictRuotGoiMua(k_g) / 10)
                    Dim km_g As Double: km_g = 0
                    If dictRuotGoiKM.Exists(k_g) Then km_g = dictRuotGoiKM(k_g)
                    Dim c_g As Double: c_g = 0
                    If dictRuotGoi_C.Exists(k_g) Then c_g = dictRuotGoi_C(k_g)
                    If q_g > km_g And c_g > 0 Then
                        hasError = True
                        errMsg = errMsg & "=> Loi Ruot goi " & k_g & ": Co " & q_g & " quota nhung chi KM " & km_g & " (Phat hien " & c_g & " bi tinh tien!)" & vbCrLf
                    End If
                Next k_g
            End If
            
            If KM_Vimatt > Quota_Vimatt Then
                hasError = True
                errMsg = errMsg & "=> Loi Tang Thua: Tang thua " & (KM_Vimatt - Quota_Vimatt) & " ruot goi Vimatt!" & vbCrLf
            End If
            If KM_Alias > Quota_Alias Then
                hasError = True
                errMsg = errMsg & "=> Loi Tang Thua: Tang thua " & (KM_Alias - Quota_Alias) & " ruot goi Alias!" & vbCrLf
            End If
            If KM_GaBo > Quota_GaBo Then
                hasError = True
                errMsg = errMsg & "=> Loi Tang Thua: Tang thua " & (KM_GaBo - Quota_GaBo) & " bo Ga bo (10 tang 1)!" & vbCrLf
            End If
            If KM_88 > Quota_88 Then
                hasError = True: errMsg = errMsg & "=> Loi Tang Thua: Tang thua " & (KM_88 - Quota_88) & " ga chun+2 vo goi (88)!" & vbCrLf
            End If
            If KM_87 > Quota_87 Then
                hasError = True: errMsg = errMsg & "=> Loi Tang Thua: Tang thua " & (KM_87 - Quota_87) & " ga chun chan+2 vo goi (87)!" & vbCrLf
            End If
            If KM_95 > Quota_95 Then
                hasError = True: errMsg = errMsg & "=> Loi Tang Thua: Tang thua " & (KM_95 - Quota_95) & " ga chun (95)!" & vbCrLf
            End If
            If KM_96 > Quota_96 Then
                hasError = True: errMsg = errMsg & "=> Loi Tang Thua: Tang thua " & (KM_96 - Quota_96) & " vo goi (96)!" & vbCrLf
            End If
            If KM_93 > Quota_93 Then
                hasError = True: errMsg = errMsg & "=> Loi Tang Thua: Tang thua " & (KM_93 - Quota_93) & " vo chan (93)!" & vbCrLf
            End If
            If KM_97 > Quota_97 Then
                hasError = True: errMsg = errMsg & "=> Loi Tang Thua: Tang thua " & (KM_97 - Quota_97) & " chan he/4 mua (97)!" & vbCrLf
            End If
            If KM_RuotChan > Quota_RuotChan Then
                hasError = True: errMsg = errMsg & "=> Loi Tang Thua: Tang thua " & (KM_RuotChan - Quota_RuotChan) & " ruot chan (980106)!" & vbCrLf
            End If
            
            If hasError Then
                countLoi = countLoi + 1
                ListBox1.AddItem Format(pDate, "dd/MM/yyyy") & "|" & pHD & "|" & pMaKH & "|" & pTenKH
                Dim lines_err() As String, l_err As Variant
                lines_err = Split(errMsg, vbCrLf)
                For Each l_err In lines_err
                    If Trim(l_err) <> "" Then ListBox1.AddItem l_err
                Next l_err
                ListBox1.AddItem ""
            End If
SkipRow2:
        End If
    Next i
    If countLoi = 0 Then
        ListBox1.AddItem "Khong phat hien loi KM bi tinh tien."
    Else
        ListBox1.AddItem "Canh bao! Co " & countLoi & " don hang KM bi tinh tien."
    End If
    ListBox1.AddItem String(50, "=")
End Sub

Private Sub ListBox1_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    Dim selText As String
    Dim idx As Long
    If ListBox1.ListIndex >= 0 Then
        idx = ListBox1.ListIndex
        Do While idx >= 0
            selText = ListBox1.List(idx)
            If selText Like "##/##/####|*" Then Exit Do
            idx = idx - 1
        Loop
        If idx >= 0 Then
            Dim pNgay As String, pHD As String, pMaKH As String
            On Error GoTo ErrHandler
            Dim arr() As String
            arr = Split(selText, "|")
            pNgay = Trim(arr(0))
            pHD = Trim(arr(1))
            pMaKH = Trim(arr(2))
            Dim ws As Worksheet
            Set ws = ActiveSheet
            Dim r As Long
            Dim lastRow As Long
            Dim data As Variant
            lastRow = ws.Range("A5").End(xlDown).row
            data = ws.Range("A1:L" & lastRow).Value
            For r = 5 To lastRow
                If data(r, 1) = pNgay And _
                   data(r, 2) = pHD And _
                   data(r, 10) = pMaKH Then
                    ws.Rows(r).Select
                    With frm_chi_tiet_hd
                        Load frm_chi_tiet_hd
                        .hienThiCach2 pNgay, pHD, pMaKH
                    End With
                    Exit Sub
                End If
            Next r
            MsgBox "Khong tim thay du lieu hoa don nay tren Sheet!", vbExclamation
            Exit Sub
ErrHandler:
            MsgBox "Loi doc thong tin tu dong nay.", vbExclamation
        End If
    End If
End Sub

Private Sub cmd_check_selection_Click()
    Dim ws As Worksheet
    Set ws = ActiveSheet
    Dim area As Range, rw As Range
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    
    If TypeName(Selection) <> "Range" Then
        MsgBox "Vui long chon du lieu tren bang tinh."
        Exit Sub
    End If
    For Each area In Selection.Areas
        For Each rw In area.Rows
            If rw.row >= 5 Then
                If Not dict.Exists(rw.row) Then
                    dict.Add rw.row, True
                End If
            End If
        Next rw
    Next area
    If dict.count = 0 Then
        MsgBox "Chua chon du lieu hoac du lieu khong hop le."
        Exit Sub
    End If
    
    Const colMaHH = 4
    Const colTenHH = 3
    Const colSL = 6
    Const colGia = 7
    
    Dim SL_LoXo As Long: SL_LoXo = 0
    Dim SL_DemNhom1 As Long: SL_DemNhom1 = 0
    Dim SL_DemNhom2 As Long: SL_DemNhom2 = 0
    Dim SL_GaBo_SD As Double: SL_GaBo_SD = 0
    Dim SL_GaBo_TM As Double: SL_GaBo_TM = 0
    Dim SL_GaBo_Khac As Double: SL_GaBo_Khac = 0
    Dim SL_Mua_88 As Double: SL_Mua_88 = 0
    Dim SL_Mua_87 As Double: SL_Mua_87 = 0
    Dim SL_Mua_95 As Double: SL_Mua_95 = 0
    Dim SL_Mua_96 As Double: SL_Mua_96 = 0
    Dim SL_Mua_93 As Double: SL_Mua_93 = 0
    Dim SL_Mua_97 As Double: SL_Mua_97 = 0
    Dim SL_RuotChan_Mua As Double: SL_RuotChan_Mua = 0
    Dim Tong_RuotGoi_Mua As Double: Tong_RuotGoi_Mua = 0
    Dim dictRuotGoiMua As Object: Set dictRuotGoiMua = CreateObject("Scripting.Dictionary")
    
    Dim KM_Vimatt As Double: KM_Vimatt = 0
    Dim KM_Alias As Double: KM_Alias = 0
    Dim KM_GaBo As Double: KM_GaBo = 0
    Dim KM_88 As Double: KM_88 = 0
    Dim KM_87 As Double: KM_87 = 0
    Dim KM_95 As Double: KM_95 = 0
    Dim KM_96 As Double: KM_96 = 0
    Dim KM_93 As Double: KM_93 = 0
    Dim KM_97 As Double: KM_97 = 0
    Dim KM_RuotChan As Double: KM_RuotChan = 0
    Dim dictRuotGoiKM As Object: Set dictRuotGoiKM = CreateObject("Scripting.Dictionary")
    
    Dim KM_Vimatt_C As Double: KM_Vimatt_C = 0
    Dim KM_Alias_C As Double: KM_Alias_C = 0
    Dim KM_GaBo_C As Double: KM_GaBo_C = 0
    Dim KM_88_C As Double: KM_88_C = 0
    Dim KM_87_C As Double: KM_87_C = 0
    Dim KM_95_C As Double: KM_95_C = 0
    Dim KM_96_C As Double: KM_96_C = 0
    Dim KM_93_C As Double: KM_93_C = 0
    Dim KM_97_C As Double: KM_97_C = 0
    Dim KM_RuotChan_C As Double: KM_RuotChan_C = 0
    Dim dictRuotGoi_C As Object: Set dictRuotGoi_C = CreateObject("Scripting.Dictionary")
    
    Dim tMaHH As String, tTenHH As String, prefix As String
    Dim vGia As Double, vSL As Double
    Dim r As Variant
    Dim isP As Boolean
    
    ListBox1.Clear
    ListBox1.ColumnCount = 1
    ListBox1.ColumnWidths = "100 pt"
    ListBox1.AddItem String(50, "=")
    ListBox1.AddItem "  Kiem tra tren vung chon (Gop tong - T8)"
    ListBox1.AddItem String(50, "=")
    ListBox1.AddItem "So dong da chon: " & dict.count
    ListBox1.AddItem ""
    
    For Each r In dict.Keys
        tMaHH = CStr(ws.Cells(r, colMaHH).Value)
        tTenHH = CStr(ws.Cells(r, colTenHH).Value)
        vGia = Val(CStr(ws.Cells(r, colGia).Value))
        vSL = Val(CStr(ws.Cells(r, colSL).Value))
        
        If tMaHH = "920206045065" Then
            If vGia <= 1000 Then KM_Vimatt = KM_Vimatt + vSL Else KM_Vimatt_C = KM_Vimatt_C + vSL
        ElseIf tMaHH = "92020604506512" Then
            If vGia <= 1000 Then KM_Alias = KM_Alias + vSL Else KM_Alias_C = KM_Alias_C + vSL
        ElseIf Left(tMaHH, 2) = "91" And Not IsHangThanhLy(tMaHH, tTenHH) Then
            If vGia <= 1000 Then KM_GaBo = KM_GaBo + vSL Else KM_GaBo_C = KM_GaBo_C + vSL
        ElseIf Left(tMaHH, 2) = "88" And Not IsHangThanhLy(tMaHH, tTenHH) Then
            If vGia <= 1000 Then KM_88 = KM_88 + vSL Else KM_88_C = KM_88_C + vSL
        ElseIf Left(tMaHH, 2) = "87" And Not IsHangThanhLy(tMaHH, tTenHH) Then
            If vGia <= 1000 Then KM_87 = KM_87 + vSL Else KM_87_C = KM_87_C + vSL
        ElseIf Left(tMaHH, 2) = "95" And Not IsHangThanhLy(tMaHH, tTenHH) Then
            If vGia <= 1000 Then KM_95 = KM_95 + vSL Else KM_95_C = KM_95_C + vSL
        ElseIf Left(tMaHH, 2) = "96" And Not IsHangThanhLy(tMaHH, tTenHH) Then
            If vGia <= 1000 Then KM_96 = KM_96 + vSL Else KM_96_C = KM_96_C + vSL
        ElseIf Left(tMaHH, 2) = "93" And Not IsHangThanhLy(tMaHH, tTenHH) Then
            If vGia <= 1000 Then KM_93 = KM_93 + vSL Else KM_93_C = KM_93_C + vSL
        ElseIf Left(tMaHH, 2) = "97" And Not IsHangThanhLy(tMaHH, tTenHH) Then
            If vGia <= 1000 Then KM_97 = KM_97 + vSL Else KM_97_C = KM_97_C + vSL
        ElseIf Left(tMaHH, 6) = "980106" Then
            If vGia <= 1000 Then KM_RuotChan = KM_RuotChan + vSL Else KM_RuotChan_C = KM_RuotChan_C + vSL
        ElseIf Left(tMaHH, 6) = "920206" Then
            If vGia <= 1000 Then
                dictRuotGoiKM(tMaHH) = dictRuotGoiKM(tMaHH) + vSL
            Else
                dictRuotGoi_C(tMaHH) = dictRuotGoi_C(tMaHH) + vSL
            End If
        End If
        
        If vGia > 1000 Then
            prefix = Left(tMaHH, 2)
            isP = False
            If prefix = "80" Or prefix = "81" Then
                SL_LoXo = SL_LoXo + vSL
                isP = True
            ElseIf MatchPrefix(tMaHH, DEM_NHOM1) Then
                SL_DemNhom1 = SL_DemNhom1 + vSL
                isP = True
            ElseIf MatchPrefix(tMaHH, DEM_NHOM2) Then
                SL_DemNhom2 = SL_DemNhom2 + vSL
                isP = True
            End If
            
            If prefix = "91" And Not IsHangThanhLy(tMaHH, tTenHH) Then
                If IsGaBoSD(tMaHH, tTenHH) Then
                    SL_GaBo_SD = SL_GaBo_SD + vSL
                ElseIf IsGaBoTM(tMaHH, tTenHH) Then
                    SL_GaBo_TM = SL_GaBo_TM + vSL
                Else
                    SL_GaBo_Khac = SL_GaBo_Khac + vSL
                End If
                isP = True
            End If
            
            If Not IsHangThanhLy(tMaHH, tTenHH) Then
                If prefix = "88" Then SL_Mua_88 = SL_Mua_88 + vSL: isP = True
                If prefix = "87" Then SL_Mua_87 = SL_Mua_87 + vSL: isP = True
                If prefix = "95" Then SL_Mua_95 = SL_Mua_95 + vSL: isP = True
                If prefix = "96" Then SL_Mua_96 = SL_Mua_96 + vSL: isP = True
                If prefix = "93" Then SL_Mua_93 = SL_Mua_93 + vSL: isP = True
                If prefix = "97" Then SL_Mua_97 = SL_Mua_97 + vSL: isP = True
            End If
            
            If Left(tMaHH, 6) = "980106" Then
                SL_RuotChan_Mua = SL_RuotChan_Mua + vSL
                isP = True
            End If
            
            If Left(tMaHH, 6) = "920206" Then
                Tong_RuotGoi_Mua = Tong_RuotGoi_Mua + vSL
                dictRuotGoiMua(tMaHH) = dictRuotGoiMua(tMaHH) + vSL
                isP = True
            End If
            
            If isP Then
                ListBox1.AddItem "     + Mua: " & tMaHH & " - " & tTenHH & " | SL: " & vSL
            End If
        End If
    Next r
    
    Dim Quota_Vimatt_Dem As Long
    Quota_Vimatt_Dem = (SL_LoXo * 2) + SL_DemNhom1 + Int(SL_DemNhom2 / 2)
    
    Dim Total_GaBo_Mua As Double
    Total_GaBo_Mua = SL_GaBo_SD + SL_GaBo_TM + SL_GaBo_Khac
    Dim Quota_GaBo As Long: Quota_GaBo = Int(Total_GaBo_Mua / 10)
    
    Dim Quota_Alias As Double: Quota_Alias = SL_GaBo_SD
    Dim remGaBoAfterFree As Double: remGaBoAfterFree = Total_GaBo_Mua - (KM_GaBo * 10)
    If remGaBoAfterFree < 0 Then remGaBoAfterFree = 0
    If Quota_Alias > remGaBoAfterFree Then Quota_Alias = remGaBoAfterFree
    
    Dim setsUsedForAlias As Double
    setsUsedForAlias = KM_Alias
    If setsUsedForAlias > Quota_Alias Then setsUsedForAlias = Quota_Alias
    
    Dim remGaBoForVimatt As Double
    remGaBoForVimatt = remGaBoAfterFree - setsUsedForAlias
    If remGaBoForVimatt < 0 Then remGaBoForVimatt = 0
    
    Dim Quota_Vimatt_Ga As Double: Quota_Vimatt_Ga = SL_GaBo_TM
    If Quota_Vimatt_Ga > remGaBoForVimatt Then Quota_Vimatt_Ga = remGaBoForVimatt
    
    Dim Quota_Vimatt As Long
    Quota_Vimatt = Quota_Vimatt_Dem + Quota_Vimatt_Ga
    
    If KM_Vimatt > Quota_Vimatt And Tong_RuotGoi_Mua >= 200 Then
        Dim qVimatt200 As Double: qVimatt200 = 0
        If dictRuotGoiMua.Exists("920206045065") Then qVimatt200 = Int(dictRuotGoiMua("920206045065") / 10)
        Dim excessV3 As Double: excessV3 = KM_Vimatt - Quota_Vimatt
        If excessV3 <= qVimatt200 Then
            dictRuotGoiKM("920206045065") = excessV3
            KM_Vimatt = Quota_Vimatt
        Else
            dictRuotGoiKM("920206045065") = qVimatt200
            KM_Vimatt = Quota_Vimatt + (excessV3 - qVimatt200)
        End If
    End If
    
    Dim Quota_88 As Long: Quota_88 = Int(SL_Mua_88 / 10)
    Dim Quota_87 As Long: Quota_87 = Int(SL_Mua_87 / 10)
    Dim Quota_95 As Long: Quota_95 = Int(SL_Mua_95 / 10)
    Dim Quota_96 As Long: Quota_96 = Int(SL_Mua_96 / 10)
    Dim Quota_93 As Long: Quota_93 = Int(SL_Mua_93 / 10)
    Dim Quota_97 As Long: Quota_97 = Int(SL_Mua_97 / 10)
    Dim Quota_RuotChan As Long: Quota_RuotChan = IIf(SL_RuotChan_Mua >= 100, Int(SL_RuotChan_Mua / 100) * 10, 0)
    
    Dim hasError As Boolean: hasError = False
    
    ListBox1.AddItem ""
    ListBox1.AddItem "=> Tong quota VIMATT: " & Quota_Vimatt & " (Da tang: " & KM_Vimatt & ")"
    If Quota_Vimatt > KM_Vimatt And KM_Vimatt_C > 0 Then
        ListBox1.AddItem String(30, "#") & "   !!! Loi: Phat hien " & KM_Vimatt_C & " ruot goi Vimatt bi tinh tien!" & String(30, "#")
        hasError = True
    End If
    
    ListBox1.AddItem "=> Tong quota ALIAS: " & Quota_Alias & " (Da tang: " & KM_Alias & ")"
    If Quota_Alias > KM_Alias And KM_Alias_C > 0 Then
        ListBox1.AddItem String(30, "#") & "   !!! Loi: Phat hien " & KM_Alias_C & " ruot goi Alias bi tinh tien!" & String(30, "#")
        hasError = True
    End If
    
    ListBox1.AddItem "=> Tong quota GA BO (10 tang 1): " & Quota_GaBo & " (Da tang: " & KM_GaBo & ")"
    If Quota_GaBo > KM_GaBo And KM_GaBo_C > 0 Then
        ListBox1.AddItem String(30, "#") & "   !!! Loi: Phat hien " & KM_GaBo_C & " bo Ga bo bi tinh tien!" & String(30, "#")
        hasError = True
    End If
    
    If Quota_88 > 0 Or KM_88 > 0 Then
        ListBox1.AddItem "=> Quota Ga chun+2 vo goi (88): " & Quota_88 & " (Da tang: " & KM_88 & ")"
        If Quota_88 > KM_88 And KM_88_C > 0 Then
            ListBox1.AddItem String(30, "#") & "   !!! Loi: Phat hien " & KM_88_C & " sp 88 bi tinh tien!" & String(30, "#")
            hasError = True
        End If
    End If
    
    If Quota_87 > 0 Or KM_87 > 0 Then
        ListBox1.AddItem "=> Quota Ga chun chan+2 vo goi (87): " & Quota_87 & " (Da tang: " & KM_87 & ")"
        If Quota_87 > KM_87 And KM_87_C > 0 Then
            ListBox1.AddItem String(30, "#") & "   !!! Loi: Phat hien " & KM_87_C & " sp 87 bi tinh tien!" & String(30, "#")
            hasError = True
        End If
    End If
    
    If Quota_95 > 0 Or KM_95 > 0 Then
        ListBox1.AddItem "=> Quota Ga chun (95): " & Quota_95 & " (Da tang: " & KM_95 & ")"
        If Quota_95 > KM_95 And KM_95_C > 0 Then
            ListBox1.AddItem String(30, "#") & "   !!! Loi: Phat hien " & KM_95_C & " sp 95 bi tinh tien!" & String(30, "#")
            hasError = True
        End If
    End If
    
    If Quota_96 > 0 Or KM_96 > 0 Then
        ListBox1.AddItem "=> Quota Vo goi (96): " & Quota_96 & " (Da tang: " & KM_96 & ")"
        If Quota_96 > KM_96 And KM_96_C > 0 Then
            ListBox1.AddItem String(30, "#") & "   !!! Loi: Phat hien " & KM_96_C & " sp 96 bi tinh tien!" & String(30, "#")
            hasError = True
        End If
    End If
    
    If Quota_93 > 0 Or KM_93 > 0 Then
        ListBox1.AddItem "=> Quota Vo chan (93): " & Quota_93 & " (Da tang: " & KM_93 & ")"
        If Quota_93 > KM_93 And KM_93_C > 0 Then
            ListBox1.AddItem String(30, "#") & "   !!! Loi: Phat hien " & KM_93_C & " sp 93 bi tinh tien!" & String(30, "#")
            hasError = True
        End If
    End If
    
    If Quota_97 > 0 Or KM_97 > 0 Then
        ListBox1.AddItem "=> Quota Chan he/4 mua (97): " & Quota_97 & " (Da tang: " & KM_97 & ")"
        If Quota_97 > KM_97 And KM_97_C > 0 Then
            ListBox1.AddItem String(30, "#") & "   !!! Loi: Phat hien " & KM_97_C & " sp 97 bi tinh tien!" & String(30, "#")
            hasError = True
        End If
    End If
    
    If Quota_RuotChan > 0 Or KM_RuotChan > 0 Then
        ListBox1.AddItem "=> Quota Ruot chan (980106): " & Quota_RuotChan & " (Da tang: " & KM_RuotChan & ")"
        If Quota_RuotChan > KM_RuotChan And KM_RuotChan_C > 0 Then
            ListBox1.AddItem String(30, "#") & "   !!! Loi: Phat hien " & KM_RuotChan_C & " ruot chan bi tinh tien!" & String(30, "#")
            hasError = True
        End If
    End If
    
    If KM_Vimatt > Quota_Vimatt Then
        ListBox1.AddItem String(30, "#") & "   !!! Loi: Tang thua " & (KM_Vimatt - Quota_Vimatt) & " ruot goi Vimatt!" & String(30, "#")
        hasError = True
    End If
    If KM_Alias > Quota_Alias Then
        ListBox1.AddItem String(30, "#") & "   !!! Loi: Tang thua " & (KM_Alias - Quota_Alias) & " ruot goi Alias!" & String(30, "#")
        hasError = True
    End If
    If KM_GaBo > Quota_GaBo Then
        ListBox1.AddItem String(30, "#") & "   !!! Loi: Tang thua " & (KM_GaBo - Quota_GaBo) & " bo Ga bo!" & String(30, "#")
        hasError = True
    End If
    If KM_88 > Quota_88 Then
        ListBox1.AddItem String(30, "#") & "   !!! Loi: Tang thua " & (KM_88 - Quota_88) & " sp 88!" & String(30, "#")
        hasError = True
    End If
    If KM_87 > Quota_87 Then
        ListBox1.AddItem String(30, "#") & "   !!! Loi: Tang thua " & (KM_87 - Quota_87) & " sp 87!" & String(30, "#")
        hasError = True
    End If
    If KM_95 > Quota_95 Then
        ListBox1.AddItem String(30, "#") & "   !!! Loi: Tang thua " & (KM_95 - Quota_95) & " sp 95!" & String(30, "#")
        hasError = True
    End If
    If KM_96 > Quota_96 Then
        ListBox1.AddItem String(30, "#") & "   !!! Loi: Tang thua " & (KM_96 - Quota_96) & " sp 96!" & String(30, "#")
        hasError = True
    End If
    If KM_93 > Quota_93 Then
        ListBox1.AddItem String(30, "#") & "   !!! Loi: Tang thua " & (KM_93 - Quota_93) & " sp 93!" & String(30, "#")
        hasError = True
    End If
    If KM_97 > Quota_97 Then
        ListBox1.AddItem String(30, "#") & "   !!! Loi: Tang thua " & (KM_97 - Quota_97) & " sp 97!" & String(30, "#")
        hasError = True
    End If
    If KM_RuotChan > Quota_RuotChan Then
        ListBox1.AddItem String(30, "#") & "   !!! Loi: Tang thua " & (KM_RuotChan - Quota_RuotChan) & " ruot chan!" & String(30, "#")
        hasError = True
    End If
    
    If Not hasError Then
        ListBox1.AddItem ""
        ListBox1.AddItem "   => Khop chinh xac! Khong co loi KM bi tinh tien."
    End If
    ListBox1.AddItem String(50, "=")
End Sub

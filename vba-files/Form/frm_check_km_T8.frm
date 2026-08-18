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

Function IsValidGa(maHH As String, tenHH As String) As Boolean
    Dim p As String
    p = Left(maHH, 2)
    If p = "91" Or p = "88" Or p = "87" Then
        Dim t As String
        t = UCase(tenHH)
        If InStr(1, t, "TM") > 0 Or InStr(1, t, "TMD") > 0 Or InStr(1, t, "TP") > 0 Or _
        InStr(1, t, "ST") > 0 Or InStr(1, t, "SD") > 0 Or InStr(1, t, "TD") > 0 Or InStr(1, t, "TE") > 0 Then
        IsValidGa = True
        Exit Function
    End If
End If
IsValidGa = False
End Function

Function GetGaFabricCode(tenHH As String) As String
    Dim t As String: t = UCase(tenHH)
    If InStr(1, t, "TMD") > 0 Then GetGaFabricCode = "TMD": Exit Function
    If InStr(1, t, "TM") > 0 Then GetGaFabricCode = "TM": Exit Function
    If InStr(1, t, "TP") > 0 Then GetGaFabricCode = "TP": Exit Function
    If InStr(1, t, "ST") > 0 Then GetGaFabricCode = "ST": Exit Function
    If InStr(1, t, "SD") > 0 Then GetGaFabricCode = "SD": Exit Function
    If InStr(1, t, "TD") > 0 Then GetGaFabricCode = "TD": Exit Function
    If InStr(1, t, "TE") > 0 Then GetGaFabricCode = "TE": Exit Function
    GetGaFabricCode = ""
End Function

Function GetGaTypeStr(prefix As String) As String
    If prefix = "91" Then GetGaTypeStr = "Ga Bo"
    If prefix = "88" Then GetGaTypeStr = "Ga Chun"
    If prefix = "87" Then GetGaTypeStr = "Ga Chun Chan"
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
        isKM = False
        ' Ruot goi Vimatt
        If maKM = "920206045065" And Val(CStr(BaoCao(i, colGia))) <= 1000 Then isKM = True
        ' Vo goi CI
        If Left(maKM, 4) = "9625" And InStr(1, maKM, "045065") > 0 And InStr(1, tTenHH, "CI", vbTextCompare) > 0 And Val(CStr(BaoCao(i, colGia))) <= 1000 Then isKM = True
        ' Ga chun chan 160x200 TM / TMD
        If Left(maKM, 2) = "87" And InStr(1, maKM, "160200") > 0 And (InStr(1, tTenHH, "TM", vbTextCompare) > 0 Or InStr(1, tTenHH, "TMD", vbTextCompare) > 0) And Val(CStr(BaoCao(i, colGia))) <= 1000 Then isKM = True
        ' Ruot goi (Rule 6)
        If Left(maKM, 6) = "920206" And Val(CStr(BaoCao(i, colGia))) <= 1000 Then isKM = True
        ' Ga khac (Rule 8)
        If IsValidGa(maKM, tTenHH) And Val(CStr(BaoCao(i, colGia))) <= 1000 Then isKM = True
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
            Dim SL_LoXo As Long: SL_LoXo = 0 'so luong lo xo mua
            Dim SL_Nhom1 As Long: SL_Nhom1 = 0 'so luong dem vo khong chan
            Dim SL_Nhom2 As Long: SL_Nhom2 = 0 'so luong dem vo khong chan fly va see
            Dim SL_Nhom3 As Long: SL_Nhom3 = 0 'so luong dem vo chan
            Dim SL_Ga5Mon As Long: SL_Ga5Mon = 0 'so luong ga 5 mon
            Dim Tong_RuotGoi As Long: Tong_RuotGoi = 0 'tong so ruot goi
            Dim SL_Dem10 As Double: SL_Dem10 = 0
            Dim SL_MixFoam As Double: SL_MixFoam = 0
            Dim dictGaMua As Object: Set dictGaMua = CreateObject("Scripting.Dictionary")
            Dim dictGaKM As Object: Set dictGaKM = CreateObject("Scripting.Dictionary")
            Dim SL_GaBo_Mua As Double: SL_GaBo_Mua = 0
            Dim SL_GaChun_Mua As Double: SL_GaChun_Mua = 0
            Dim SL_GaChunChan_Mua As Double: SL_GaChunChan_Mua = 0
            Dim KM_Vimatt As Double: KM_Vimatt = 0 'km goi vimatt
            Dim KM_VoGoiCI As Double: KM_VoGoiCI = 0 'km vo goi ci
            Dim KM_GaChunChan As Double: KM_GaChunChan = 0 'km ga chun chan
            Dim KM_GaBo As Double: KM_GaBo = 0
            Dim KM_GaChun As Double: KM_GaChun = 0
            Dim KM_GaChunChanKhac As Double: KM_GaChunChanKhac = 0
            Dim SL_Ga_KM_50_Khac_C As Double: SL_Ga_KM_50_Khac_C = 0
            Dim dictRuotGoiMua As Object 'cac loai ruot goi mua
            Set dictRuotGoiMua = CreateObject("Scripting.Dictionary")
            Dim dictRuotGoiKM As Object 'cac loai ruot goi KM
            Set dictRuotGoiKM = CreateObject("Scripting.Dictionary")
            ' Tinh tong khuyen mai va hang mua trong don
            For j = 1 To UBound(BaoCao, 1)
                If BaoCao(j, colNgay) = pDate And CStr(BaoCao(j, colMaKH)) = pMaKH And CStr(BaoCao(j, colHD)) = pHD Then 'kiem tra ngay mua va KH va ma HD
                    tMaHH = CStr(BaoCao(j, colMaHH))
                    tTenHH = CStr(BaoCao(j, colTenHH))
                    Dim vGia As Double: vGia = Val(CStr(BaoCao(j, colGia)))
                    Dim vSL As Double: vSL = Val(CStr(BaoCao(j, colSL)))
                    If vGia <= 1000 Then    'kiem tra xem day co phai hang KM
                        If tMaHH = "920206045065" Then
                            KM_Vimatt = KM_Vimatt + vSL
                        ElseIf Left(tMaHH, 4) = "9625" And InStr(1, tMaHH, "045065") > 0 And InStr(1, tTenHH, "CI", vbTextCompare) > 0 Then
                            KM_VoGoiCI = KM_VoGoiCI + vSL
                        ElseIf Left(tMaHH, 2) = "87" And InStr(1, tMaHH, "160200") > 0 And (InStr(1, tTenHH, "TM", vbTextCompare) > 0 Or InStr(1, tTenHH, "TMD", vbTextCompare) > 0) Then
                            KM_GaChunChan = KM_GaChunChan + vSL
                        ElseIf Left(tMaHH, 6) = "920206" And tMaHH <> "920206045065" Then
                            dictRuotGoiKM(tMaHH) = dictRuotGoiKM(tMaHH) + vSL
                        ElseIf IsValidGa(tMaHH, tTenHH) Then
                            Dim p_km As String: p_km = Left(tMaHH, 2)
                            Dim fCodeKM As String: fCodeKM = GetGaFabricCode(tTenHH)
                            If fCodeKM <> "" Then
                                Dim gKeyKM As String: gKeyKM = GetGaTypeStr(p_km) & " " & fCodeKM
                                dictGaKM(gKeyKM) = dictGaKM(gKeyKM) + vSL
                            End If
                            If p_km = "91" Then KM_GaBo = KM_GaBo + vSL
                            If p_km = "88" Then KM_GaChun = KM_GaChun + vSL
                            If p_km = "87" Then KM_GaChunChanKhac = KM_GaChunChanKhac + vSL
                        End If
                        Else                    'kiem tra xem day co phai hang mua
                        prefix = Left(tMaHH, 2)
                        If prefix = "80" Or prefix = "81" Then
                            SL_LoXo = SL_LoXo + vSL
                        End If
                        If MatchPrefix(tMaHH, "6010,6704,6104,6001,6701,6101,6901,7808,7810,13105,13101,13001,7800,13104,13004,13035,13135,13024,13124") Then
                            SL_Nhom1 = SL_Nhom1 + vSL
                        End If
                        If MatchPrefix(tMaHH, "6008,6706,6106,6003,6703,6103") Then
                            SL_Nhom2 = SL_Nhom2 + vSL
                        End If
                        If MatchPrefix(tMaHH, "6506,6606,6503,6603,6504,6604,6501,6601,6801,6811,13235,13335,13224,13324,6508,6608,7700,7900") Then
                            SL_Nhom3 = SL_Nhom3 + vSL
                        End If
                        If MatchPrefix(tMaHH, "6506,6606,6503,6603,6504,6604,6501,6601,6801,6811,13235,13335,13224,13324") Then
                            SL_Dem10 = SL_Dem10 + vSL
                        End If
                        If MatchPrefix(tMaHH, "6508,6608,7700,7900") Then
                            SL_MixFoam = SL_MixFoam + vSL
                        End If
                        If IsValidGa(tMaHH, tTenHH) Then
                            Dim p_mua As String: p_mua = Left(tMaHH, 2)
                            Dim fCodeMua As String: fCodeMua = GetGaFabricCode(tTenHH)
                            If fCodeMua <> "" Then
                                Dim gKeyMua As String: gKeyMua = GetGaTypeStr(p_mua) & " " & fCodeMua
                                dictGaMua(gKeyMua) = dictGaMua(gKeyMua) + vSL
                            End If
                            If p_mua = "91" Then SL_GaBo_Mua = SL_GaBo_Mua + vSL
                            If p_mua = "88" Then SL_GaChun_Mua = SL_GaChun_Mua + vSL
                            If p_mua = "87" Then SL_GaChunChan_Mua = SL_GaChunChan_Mua + vSL
                        End If
                        If prefix = "91" Then SL_Ga5Mon = SL_Ga5Mon + vSL   'so luong ga 5 mon
                        If prefix = "92" And Left(tMaHH, 6) = "920206" Then     'so luong ruot goi mua
                            Tong_RuotGoi = Tong_RuotGoi + vSL
                            dictRuotGoiMua(tMaHH) = dictRuotGoiMua(tMaHH) + vSL
                        End If
                    End If
                End If
            Next j
            Dim Quota_Combo As Long
            Dim SL_Dem10_ConLai As Double: SL_Dem10_ConLai = 0
            Dim SL_MixFoam_ConLai As Double: SL_MixFoam_ConLai = 0
            Dim vG_Total As Long: vG_Total = SL_Ga5Mon
            Dim vM_Total As Long: vM_Total = SL_MixFoam
            Dim vD_Total As Long: vD_Total = SL_Dem10
            Dim best_c1 As Long: best_c1 = 0
            Dim best_c2 As Long: best_c2 = 0
            Dim max_V As Long: max_V = -1
            Dim c1 As Long, c2 As Long
            Dim c2_max As Long: c2_max = vM_Total
            If vG_Total < vM_Total Then c2_max = vG_Total
            For c2 = 0 To c2_max
                Dim G_prime As Long: G_prime = vG_Total - c2
                Dim c1_max As Long: c1_max = vD_Total
                If G_prime < vD_Total Then c1_max = G_prime
                For c1 = 0 To c1_max
                    Dim V As Long
                    V = (c1 + c2) * 2 + (vM_Total - c2) + IIf((vD_Total - c1) >= 10, vD_Total - c1, 0)
                    If V > max_V Then
                        max_V = V
                        best_c1 = c1
                        best_c2 = c2
                    End If
                Next c1
            Next c2
            Quota_Combo = best_c1 + best_c2
            SL_Dem10_ConLai = vD_Total - best_c1
            SL_MixFoam_ConLai = vM_Total - best_c2
            Dim Quota_Vimatt As Long
            Quota_Vimatt = (SL_LoXo * 2) + SL_Nhom1 + Int(SL_Nhom2 / 2)
            Quota_Vimatt = Quota_Vimatt + SL_MixFoam_ConLai + IIf(SL_Dem10_ConLai >= 10, SL_Dem10_ConLai, 0)
            Dim errGa50 As String: errGa50 = ""
            Dim dictGaQuota As Object: Set dictGaQuota = CreateObject("Scripting.Dictionary")
            Dim kg As Variant
            For Each kg In dictGaMua.Keys
                If dictGaMua(kg) >= 50 Then dictGaQuota(kg) = Int(dictGaMua(kg) / 10)
            Next kg
            Dim totalRemGaChunChan As Double: totalRemGaChunChan = 0
            For Each kg In dictGaKM.Keys
                Dim quota As Double: quota = 0
                If dictGaQuota.Exists(kg) Then quota = dictGaQuota(kg)
                If dictGaKM(kg) > quota Then
                    errGa50 = errGa50 & " (Thua " & (dictGaKM(kg) - quota) & " " & kg & ")"
                ElseIf InStr(1, kg, "Ga Chun Chan") > 0 Then
                    totalRemGaChunChan = totalRemGaChunChan + (quota - dictGaKM(kg))
                End If
            Next kg
            Dim rem_QuotaGaChunChan As Double: rem_QuotaGaChunChan = totalRemGaChunChan
            If rem_QuotaGaChunChan > 0 And KM_GaChunChan > 0 Then
                If KM_GaChunChan >= rem_QuotaGaChunChan Then
                    KM_GaChunChan = KM_GaChunChan - rem_QuotaGaChunChan
                    rem_QuotaGaChunChan = 0
                Else
                    rem_QuotaGaChunChan = rem_QuotaGaChunChan - KM_GaChunChan
                    KM_GaChunChan = 0
                End If
            End If
            ' Quy doi tong combo da su dung de KM
            Dim comboUsed As Double
            comboUsed = (KM_GaChunChan * 3) + (KM_VoGoiCI / 2)
            ' Phan bo lai KM 920206045065 neu vuot qua quota Vimatt
            If KM_Vimatt > Quota_Vimatt Then
                Dim excessV As Double: excessV = KM_Vimatt - Quota_Vimatt
                Dim comboRemaining As Double: comboRemaining = Quota_Combo - comboUsed
                If comboRemaining > 0 Then
                    Dim vimattForCombo As Double: vimattForCombo = comboRemaining * 2
                    If excessV <= vimattForCombo Then
                        comboUsed = comboUsed + (excessV / 2)
                        KM_Vimatt = Quota_Vimatt
                        excessV = 0
                    Else
                        comboUsed = comboUsed + (vimattForCombo / 2)
                        KM_Vimatt = Quota_Vimatt
                        excessV = excessV - vimattForCombo
                    End If
                End If
                If excessV > 0 Then
                    dictRuotGoiKM("920206045065") = dictRuotGoiKM("920206045065") + excessV
                    KM_Vimatt = Quota_Vimatt ' Giu nguyen hoac cap nhat lai cho chac chan
                End If
            End If
            ListBox1.AddItem Format(pDate, "dd/MM/yyyy") & "|" & pHD & "|" & pMaKH & "|" & pTenKH
            If KM_Vimatt > 0 Then ListBox1.AddItem "                      KM: " & KM_Vimatt & " ruot goi VIMATT"
            If KM_VoGoiCI > 0 Then ListBox1.AddItem "                      KM: " & KM_VoGoiCI & " vo goi CI"
            If KM_GaChunChan > 0 Then ListBox1.AddItem "                      KM: " & KM_GaChunChan & " ga chun chan"
            If KM_GaBo > 0 Then ListBox1.AddItem "                      KM: " & KM_GaBo & " ga bo"
            If KM_GaChun > 0 Then ListBox1.AddItem "                      KM: " & KM_GaChun & " ga chun"
            If KM_GaChunChanKhac > 0 Then ListBox1.AddItem "                      KM: " & KM_GaChunChanKhac & " ga chun chan khac"
            Dim k As Variant
            For Each k In dictRuotGoiKM.Keys
                ListBox1.AddItem "                      KM: " & dictRuotGoiKM(k) & " ruot goi " & k
            Next k
            foundItems = False
            For j = 1 To UBound(BaoCao, 1) 'tim cac dong trong cung 1 hoa don
                If BaoCao(j, colNgay) = pDate And CStr(BaoCao(j, colMaKH)) = pMaKH And CStr(BaoCao(j, colHD)) = pHD And Val(CStr(BaoCao(j, colGia))) > 1000 Then
                    tMaHH = CStr(BaoCao(j, colMaHH))
                    tTenHH = CStr(BaoCao(j, colTenHH))
                    Dim isP As Boolean: isP = False 'xem mat hang co trong chuong trinh khong de in ra listbox
                    prefix = Left(tMaHH, 2)
                    If prefix = "80" Or prefix = "81" Or prefix = "91" Then isP = True
                    If MatchPrefix(tMaHH, "6010,6704,6104,6001,6701,6101,6901,7808,7810,13105,13101,13001,7800,13104,13004,13035,13135,13024,13124") Then isP = True
                    If MatchPrefix(tMaHH, "6008,6706,6106,6003,6703,6103") Then isP = True
                    If MatchPrefix(tMaHH, "6506,6606,6503,6603,6504,6604,6501,6601,6801,6811,13235,13335,13224,13324,6508,6608,7700,7900") Then isP = True
                    If prefix = "92" And Left(tMaHH, 6) = "920206" Then isP = True
                    If IsValidGa(tMaHH, tTenHH) Then isP = True
                    If isP Then
                        foundItems = True
                        ListBox1.AddItem "     + Mua: " & tMaHH & " - " & tTenHH & " | SL: " & BaoCao(j, colSL)
                    End If
                End If
            Next j
            If Not foundItems Then
                ListBox1.AddItem "      + (Khong co san pham khop)"
            End If
            Dim errVimatt As String, errCombo As String, errRuotGoi As String
            errVimatt = ""
            errCombo = ""
            errRuotGoi = ""
            If KM_Vimatt > Quota_Vimatt Then errVimatt = " (Sai Vimatt: Quota " & Quota_Vimatt & " nhung KM " & KM_Vimatt & ")"
            If comboUsed > Quota_Combo Then
                errCombo = " (Sai Combo Ga/CI: Quota " & Quota_Combo & " combo nhung su dung " & comboUsed & " combo)"
            End If
            If Tong_RuotGoi >= 200 Then
                For Each k In dictRuotGoiKM.Keys
                    Dim qGoi As Long
                    qGoi = Int(dictRuotGoiMua(k) / 10)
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
                    errRuotGoi = " (Sai Goi: Mua Tong " & Tong_RuotGoi & " < 200 nhung co KM " & totalKMRuotGoi & ")"
                End If
            End If
            If errVimatt = "" And errCombo = "" And errRuotGoi = "" And errGa50 = "" Then
                ListBox1.AddItem "   =>                                                                                                                                              Chinh xac"
            Else
                ListBox1.AddItem "   => " & String(40, "#") & " Loi! " & errVimatt & errCombo & errRuotGoi & errGa50 & String(40, "#")
            End If
            ListBox1.AddItem String(80, "-")
SkipRow1:
        End If
    Next i
    If ListBox1.ListCount = 0 Then
        ListBox1.AddItem "=> Khong co du lieu khuyen mai."
    End If
End Sub
'==================================================================================================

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
        isP = False
        prefix = Left(tMaHH, 2)
        If prefix = "80" Or prefix = "81" Or prefix = "91" Then isP = True
        If MatchPrefix(tMaHH, "6010,6704,6104,6001,6701,6101,6901,7808,7810,13105,13101,13001,7800,13104,13004,13035,13135,13024,13124") Then isP = True
        If MatchPrefix(tMaHH, "6008,6706,6106,6003,6703,6103") Then isP = True
        If MatchPrefix(tMaHH, "6506,6606,6503,6603,6504,6604,6501,6601,6801,6811,13235,13335,13224,13324,6508,6608,7700,7900") Then isP = True
        If prefix = "92" And Left(tMaHH, 6) = "920206" Then isP = True
        If IsValidGa(tMaHH, tTenHH) Then isP = True
        Dim isGiftCharged As Boolean: isGiftCharged = False
        If tMaHH = "920206045065" And Val(CStr(BaoCao(i, colGia))) > 1000 Then isGiftCharged = True
        If Left(tMaHH, 4) = "9625" And InStr(1, tMaHH, "045065") > 0 And InStr(1, tTenHH, "CI", vbTextCompare) > 0 And Val(CStr(BaoCao(i, colGia))) > 1000 Then isGiftCharged = True
        If Left(tMaHH, 2) = "87" And InStr(1, tMaHH, "160200") > 0 And (InStr(1, tTenHH, "TM", vbTextCompare) > 0 Or InStr(1, tTenHH, "TMD", vbTextCompare) > 0) And Val(CStr(BaoCao(i, colGia))) > 1000 Then isGiftCharged = True
        If IsValidGa(tMaHH, tTenHH) And Val(CStr(BaoCao(i, colGia))) > 1000 Then isGiftCharged = True
        If isGiftCharged Then isP = True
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
            Dim SL_Nhom1 As Long: SL_Nhom1 = 0
            Dim SL_Nhom2 As Long: SL_Nhom2 = 0
            Dim SL_Nhom3 As Long: SL_Nhom3 = 0
            Dim SL_Ga5Mon As Long: SL_Ga5Mon = 0
            Dim Tong_RuotGoi As Long: Tong_RuotGoi = 0
            Dim SL_Dem10 As Double: SL_Dem10 = 0
            Dim SL_MixFoam As Double: SL_MixFoam = 0
            Dim dictGaMua As Object: Set dictGaMua = CreateObject("Scripting.Dictionary")
            Dim dictGaKM As Object: Set dictGaKM = CreateObject("Scripting.Dictionary")
            Dim SL_GaBo_Mua As Double: SL_GaBo_Mua = 0
            Dim SL_GaChun_Mua As Double: SL_GaChun_Mua = 0
            Dim SL_GaChunChan_Mua As Double: SL_GaChunChan_Mua = 0
            Dim KM_Vimatt As Double: KM_Vimatt = 0
            Dim KM_VoGoiCI As Double: KM_VoGoiCI = 0
            Dim KM_GaChunChan As Double: KM_GaChunChan = 0
            Dim KM_GaBo As Double: KM_GaBo = 0
            Dim KM_GaChun As Double: KM_GaChun = 0
            Dim KM_GaChunChanKhac As Double: KM_GaChunChanKhac = 0
            Dim SL_Ga_KM_50_Khac_C As Double: SL_Ga_KM_50_Khac_C = 0
            Dim dictRuotGoiMua As Object: Set dictRuotGoiMua = CreateObject("Scripting.Dictionary")
            Dim dictRuotGoiKM As Object: Set dictRuotGoiKM = CreateObject("Scripting.Dictionary")
            Dim KM_Vimatt_C As Double: KM_Vimatt_C = 0
            Dim KM_VoGoiCI_C As Double: KM_VoGoiCI_C = 0
            Dim KM_GaChunChan_C As Double: KM_GaChunChan_C = 0
            For j = 1 To UBound(BaoCao, 1)
                If BaoCao(j, colNgay) = pDate And CStr(BaoCao(j, colMaKH)) = pMaKH And CStr(BaoCao(j, colHD)) = pHD Then
                    Dim t2 As String: t2 = CStr(BaoCao(j, colMaHH))
                    Dim ten2 As String: ten2 = CStr(BaoCao(j, colTenHH))
                    Dim vG As Double: vG = Val(CStr(BaoCao(j, colGia)))
                    Dim vS As Double: vS = Val(CStr(BaoCao(j, colSL)))
                    If t2 = "920206045065" Then
                        If vG <= 1000 Then KM_Vimatt = KM_Vimatt + vS Else KM_Vimatt_C = KM_Vimatt_C + vS
                    End If
                    If Left(t2, 4) = "9625" And InStr(1, t2, "045065") > 0 And InStr(1, ten2, "CI", vbTextCompare) > 0 Then
                        If vG <= 1000 Then KM_VoGoiCI = KM_VoGoiCI + vS Else KM_VoGoiCI_C = KM_VoGoiCI_C + vS
                    End If
                    If Left(t2, 2) = "87" And InStr(1, t2, "160200") > 0 And (InStr(1, ten2, "TM", vbTextCompare) > 0 Or InStr(1, ten2, "TMD", vbTextCompare) > 0) Then
                        If vG <= 1000 Then KM_GaChunChan = KM_GaChunChan + vS Else KM_GaChunChan_C = KM_GaChunChan_C + vS
                    ElseIf IsValidGa(t2, ten2) Then
                        If vG <= 1000 Then
                            Dim p_km As String: p_km = Left(t2, 2)
                            If p_km = "91" Then KM_GaBo = KM_GaBo + vS
                            If p_km = "88" Then KM_GaChun = KM_GaChun + vS
                            If p_km = "87" Then KM_GaChunChanKhac = KM_GaChunChanKhac + vS
                        Else
                            SL_Ga_KM_50_Khac_C = SL_Ga_KM_50_Khac_C + vS
                        End If
                    End If
                    If vG <= 1000 And Left(t2, 6) = "920206" And t2 <> "920206045065" Then
                        dictRuotGoiKM(t2) = dictRuotGoiKM(t2) + vS
                    End If
                    If vG > 1000 Then
                        Dim p2 As String: p2 = Left(t2, 2)
                        If p2 = "80" Or p2 = "81" Then SL_LoXo = SL_LoXo + vS
                        If MatchPrefix(t2, "6010,6704,6104,6001,6701,6101,6901,7808,7810,13105,13101,13001,7800,13104,13004,13035,13135,13024,13124") Then SL_Nhom1 = SL_Nhom1 + vS
                        If MatchPrefix(t2, "6008,6706,6106,6003,6703,6103") Then SL_Nhom2 = SL_Nhom2 + vS
                        If MatchPrefix(t2, "6506,6606,6503,6603,6504,6604,6501,6601,6801,6811,13235,13335,13224,13324,6508,6608,7700,7900") Then SL_Nhom3 = SL_Nhom3 + vS
                        If MatchPrefix(t2, "6506,6606,6503,6603,6504,6604,6501,6601,6801,6811,13235,13335,13224,13324") Then SL_Dem10 = SL_Dem10 + vS
                        If MatchPrefix(t2, "6508,6608,7700,7900") Then SL_MixFoam = SL_MixFoam + vS
                        If IsValidGa(t2, ten2) Then
                            Dim p_mua As String: p_mua = Left(t2, 2)
                            If p_mua = "91" Then SL_GaBo_Mua = SL_GaBo_Mua + vS
                            If p_mua = "88" Then SL_GaChun_Mua = SL_GaChun_Mua + vS
                            If p_mua = "87" Then SL_GaChunChan_Mua = SL_GaChunChan_Mua + vS
                        End If
                        If p2 = "91" Then SL_Ga5Mon = SL_Ga5Mon + vS
                        If p2 = "92" And Left(t2, 6) = "920206" Then
                            Tong_RuotGoi = Tong_RuotGoi + vS
                            dictRuotGoiMua(t2) = dictRuotGoiMua(t2) + vS
                        End If
                    End If
                End If
            Next j
            Dim Quota_Combo As Long
            Dim SL_Dem10_ConLai As Double: SL_Dem10_ConLai = 0
            Dim SL_MixFoam_ConLai As Double: SL_MixFoam_ConLai = 0
            Dim vG_Total As Long: vG_Total = SL_Ga5Mon
            Dim vM_Total As Long: vM_Total = SL_MixFoam
            Dim vD_Total As Long: vD_Total = SL_Dem10
            Dim best_c1 As Long: best_c1 = 0
            Dim best_c2 As Long: best_c2 = 0
            Dim max_V As Long: max_V = -1
            Dim c1 As Long, c2 As Long
            Dim c2_max As Long: c2_max = vM_Total
            If vG_Total < vM_Total Then c2_max = vG_Total
            For c2 = 0 To c2_max
                Dim G_prime As Long: G_prime = vG_Total - c2
                Dim c1_max As Long: c1_max = vD_Total
                If G_prime < vD_Total Then c1_max = G_prime
                For c1 = 0 To c1_max
                    Dim V As Long
                    V = (c1 + c2) * 2 + (vM_Total - c2) + IIf((vD_Total - c1) >= 10, vD_Total - c1, 0)
                    If V > max_V Then
                        max_V = V
                        best_c1 = c1
                        best_c2 = c2
                    End If
                Next c1
            Next c2
            Quota_Combo = best_c1 + best_c2
            SL_Dem10_ConLai = vD_Total - best_c1
            SL_MixFoam_ConLai = vM_Total - best_c2
            Dim Quota_Vimatt As Long
            Quota_Vimatt = (SL_LoXo * 2) + SL_Nhom1 + Int(SL_Nhom2 / 2)
            Quota_Vimatt = Quota_Vimatt + SL_MixFoam_ConLai + IIf(SL_Dem10_ConLai >= 10, SL_Dem10_ConLai, 0)
            Dim errGa50 As String: errGa50 = ""
            Dim dictGaQuota As Object: Set dictGaQuota = CreateObject("Scripting.Dictionary")
            Dim kg As Variant
            For Each kg In dictGaMua.Keys
                If dictGaMua(kg) >= 50 Then dictGaQuota(kg) = Int(dictGaMua(kg) / 10)
            Next kg
            Dim totalRemGaChunChan As Double: totalRemGaChunChan = 0
            For Each kg In dictGaKM.Keys
                Dim quota As Double: quota = 0
                If dictGaQuota.Exists(kg) Then quota = dictGaQuota(kg)
                If dictGaKM(kg) > quota Then
                    errGa50 = errGa50 & " (Thua " & (dictGaKM(kg) - quota) & " " & kg & ")"
                ElseIf InStr(1, kg, "Ga Chun Chan") > 0 Then
                    totalRemGaChunChan = totalRemGaChunChan + (quota - dictGaKM(kg))
                End If
            Next kg
            Dim rem_QuotaGaChunChan As Double: rem_QuotaGaChunChan = totalRemGaChunChan
            If rem_QuotaGaChunChan > 0 And KM_GaChunChan > 0 Then
                If KM_GaChunChan >= rem_QuotaGaChunChan Then
                    KM_GaChunChan = KM_GaChunChan - rem_QuotaGaChunChan
                    rem_QuotaGaChunChan = 0
                Else
                    rem_QuotaGaChunChan = rem_QuotaGaChunChan - KM_GaChunChan
                    KM_GaChunChan = 0
                End If
            End If
            Dim comboUsed As Double: comboUsed = (KM_GaChunChan * 3) + (KM_VoGoiCI / 2)
            If KM_Vimatt > Quota_Vimatt Then
                Dim excessV2 As Double: excessV2 = KM_Vimatt - Quota_Vimatt
                Dim comboRemaining2 As Double: comboRemaining2 = Quota_Combo - comboUsed
                If comboRemaining2 > 0 Then
                    Dim vimattForCombo2 As Double: vimattForCombo2 = comboRemaining2 * 2
                    If excessV2 <= vimattForCombo2 Then
                        comboUsed = comboUsed + (excessV2 / 2)
                        KM_Vimatt = Quota_Vimatt
                        excessV2 = 0
                    Else
                        comboUsed = comboUsed + (vimattForCombo2 / 2)
                        KM_Vimatt = Quota_Vimatt
                        excessV2 = excessV2 - vimattForCombo2
                    End If
                End If
                If excessV2 > 0 Then
                    dictRuotGoiKM("920206045065") = dictRuotGoiKM("920206045065") + excessV2
                    KM_Vimatt = Quota_Vimatt
                End If
            End If
            Dim hasError As Boolean: hasError = False
            Dim errMsg As String: errMsg = ""
            If Quota_Vimatt > KM_Vimatt And KM_Vimatt_C > 0 Then
                hasError = True
                errMsg = errMsg & "=> Loi Vimatt: Co " & Quota_Vimatt & " quota nhung chi KM " & KM_Vimatt & vbCrLf
                errMsg = errMsg & "   + Phat hien " & KM_Vimatt_C & " ruot goi Vimatt bi tinh tien!" & vbCrLf
            End If
            If Quota_Combo > comboUsed And (KM_VoGoiCI_C > 0 Or KM_GaChunChan_C > 0 Or KM_Vimatt_C > 0) Then
                hasError = True
                errMsg = errMsg & "=> Loi Combo Ga/CI: Co " & Quota_Combo & " combo nhung moi tang cho " & comboUsed & " combo" & vbCrLf
                If KM_VoGoiCI_C > 0 Then errMsg = errMsg & "   + Phat hien " & KM_VoGoiCI_C & " vo goi CI bi tinh tien!" & vbCrLf
                If KM_GaChunChan_C > 0 Then errMsg = errMsg & "   + Phat hien " & KM_GaChunChan_C & " ga chun chan bi tinh tien!" & vbCrLf
                If KM_Vimatt_C > 0 Then errMsg = errMsg & "   + Phat hien " & KM_Vimatt_C & " ruot goi Vimatt bi tinh tien!" & vbCrLf
            End If
            Dim missingGa As Boolean: missingGa = False
            If rem_QuotaGaChunChan > 0 Then missingGa = True
            Dim kg2 As Variant
            For Each kg2 In dictGaQuota.Keys
                Dim km_val As Double: km_val = 0
                If dictGaKM.Exists(kg2) Then km_val = dictGaKM(kg2)
                If dictGaQuota(kg2) > km_val And InStr(1, kg2, "Ga Chun Chan") = 0 Then missingGa = True
            Next kg2
            If missingGa Then
                hasError = True
                errMsg = errMsg & "=> Loi Ga tang: Co quota tang Ga nhung chua duoc tang du" & vbCrLf
                If SL_Ga_KM_50_Khac_C > 0 Then errMsg = errMsg & "   + Phat hien " & SL_Ga_KM_50_Khac_C & " bo Ga khac bi tinh tien!" & vbCrLf
                If KM_GaChunChan_C > 0 Then errMsg = errMsg & "   + Phat hien " & KM_GaChunChan_C & " ga chun chan bi tinh tien!" & vbCrLf
            End If
            Dim totalRuotGoiKM As Double: totalRuotGoiKM = 0
            Dim k As Variant
            For Each k In dictRuotGoiKM.Keys
                totalRuotGoiKM = totalRuotGoiKM + dictRuotGoiKM(k)
            Next k
            If totalRuotGoiKM > Tong_RuotGoi Then
                hasError = True
                errMsg = errMsg & "=> Loi Tang Thua: Tang thua " & (totalRuotGoiKM - Tong_RuotGoi) & " ruot goi KM so voi so luong ruot goi mua (" & Tong_RuotGoi & ")!" & vbCrLf
            End If
            If comboUsed > Quota_Combo Then
                hasError = True
                errMsg = errMsg & "=> Loi Tang Thua: Tang thua " & (comboUsed - Quota_Combo) & " combo KM so voi quota duoc huong (" & Quota_Combo & ")!" & vbCrLf
            End If
            If hasError Then
                countLoi = countLoi + 1
                ListBox1.AddItem Format(pDate, "dd/MM/yyyy") & "|" & pHD & "|" & pMaKH & "|" & pTenKH
                Dim lines() As String, line As Variant
                lines = Split(errMsg, vbCrLf)
                For Each line In lines
                    If Trim(line) <> "" Then ListBox1.AddItem line
                Next line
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
        ' Quet nguoc len tren de tim dong chua thong tin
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
                '.Show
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
'==================================================================================================

Private Sub cmd_check_selection_Click()
    Dim ws As Worksheet
    Set ws = ActiveSheet
    Dim area As Range, rw As Range
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    ' Thu thap cac dong doc nhat tu vung chon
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
    Dim SL_Nhom1 As Long: SL_Nhom1 = 0
    Dim SL_Nhom2 As Long: SL_Nhom2 = 0
    Dim SL_Nhom3 As Long: SL_Nhom3 = 0
    Dim SL_Ga5Mon As Long: SL_Ga5Mon = 0
    Dim SL_Dem10 As Double: SL_Dem10 = 0
    Dim SL_MixFoam As Double: SL_MixFoam = 0
    Dim dictGaMua As Object: Set dictGaMua = CreateObject("Scripting.Dictionary")
    Dim dictGaKM As Object: Set dictGaKM = CreateObject("Scripting.Dictionary")
    Dim SL_GaBo_Mua As Double: SL_GaBo_Mua = 0
    Dim SL_GaChun_Mua As Double: SL_GaChun_Mua = 0
    Dim SL_GaChunChan_Mua As Double: SL_GaChunChan_Mua = 0
    Dim KM_Vimatt As Double: KM_Vimatt = 0
    Dim KM_VoGoiCI As Double: KM_VoGoiCI = 0
    Dim KM_GaChunChan As Double: KM_GaChunChan = 0
    Dim KM_GaBo As Double: KM_GaBo = 0
    Dim KM_GaChun As Double: KM_GaChun = 0
    Dim KM_GaChunChanKhac As Double: KM_GaChunChanKhac = 0
    Dim SL_Ga_KM_50_Khac_C As Double: SL_Ga_KM_50_Khac_C = 0
    Dim SL_Ga_Mua_50 As Double: SL_Ga_Mua_50 = 0
    Dim KM_Vimatt_C As Double: KM_Vimatt_C = 0
    Dim KM_VoGoiCI_C As Double: KM_VoGoiCI_C = 0
    Dim KM_GaChunChan_C As Double: KM_GaChunChan_C = 0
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
    Dim Tong_RuotGoi As Double: Tong_RuotGoi = 0
    Dim totalRuotGoiKM As Double: totalRuotGoiKM = 0
    For Each r In dict.Keys
        tMaHH = CStr(ws.Cells(r, colMaHH).Value)
        tTenHH = CStr(ws.Cells(r, colTenHH).Value)
        vGia = Val(CStr(ws.Cells(r, colGia).Value))
        vSL = Val(CStr(ws.Cells(r, colSL).Value))
        If tMaHH = "920206045065" Then
            If vGia <= 1000 Then KM_Vimatt = KM_Vimatt + vSL Else KM_Vimatt_C = KM_Vimatt_C + vSL
        End If
        If Left(tMaHH, 4) = "9625" And InStr(1, tMaHH, "045065") > 0 And InStr(1, tTenHH, "CI", vbTextCompare) > 0 Then
            If vGia <= 1000 Then KM_VoGoiCI = KM_VoGoiCI + vSL Else KM_VoGoiCI_C = KM_VoGoiCI_C + vSL
        End If
        If Left(tMaHH, 2) = "87" And InStr(1, tMaHH, "160200") > 0 And (InStr(1, tTenHH, "TM", vbTextCompare) > 0 Or InStr(1, tTenHH, "TMD", vbTextCompare) > 0) Then
            If vGia <= 1000 Then KM_GaChunChan = KM_GaChunChan + vSL Else KM_GaChunChan_C = KM_GaChunChan_C + vSL
        ElseIf IsValidGa(tMaHH, tTenHH) Then
            If vGia <= 1000 Then
                Dim p_km As String: p_km = Left(tMaHH, 2)
                If p_km = "91" Then KM_GaBo = KM_GaBo + vSL
                If p_km = "88" Then KM_GaChun = KM_GaChun + vSL
                If p_km = "87" Then KM_GaChunChanKhac = KM_GaChunChanKhac + vSL
            Else
                SL_Ga_KM_50_Khac_C = SL_Ga_KM_50_Khac_C + vSL
            End If
        End If
        If vGia <= 1000 And Left(tMaHH, 6) = "920206" And tMaHH <> "920206045065" Then
            totalRuotGoiKM = totalRuotGoiKM + vSL
        End If
        If vGia > 1000 Then
            prefix = Left(tMaHH, 2)
            isP = False
            If prefix = "80" Or prefix = "81" Then
                SL_LoXo = SL_LoXo + vSL
                isP = True
            End If
            If MatchPrefix(tMaHH, "6010,6704,6104,6001,6701,6101,6901,7808,7810,13105,13101,13001,7800,13104,13004,13035,13135,13024,13124") Then
                SL_Nhom1 = SL_Nhom1 + vSL
                isP = True
            End If
            If MatchPrefix(tMaHH, "6008,6706,6106,6003,6703,6103") Then
                SL_Nhom2 = SL_Nhom2 + vSL
                isP = True
            End If
            If MatchPrefix(tMaHH, "6506,6606,6503,6603,6504,6604,6501,6601,6801,6811,13235,13335,13224,13324,6508,6608,7700,7900") Then
                SL_Nhom3 = SL_Nhom3 + vSL
                isP = True
            End If
            If MatchPrefix(tMaHH, "6506,6606,6503,6603,6504,6604,6501,6601,6801,6811,13235,13335,13224,13324") Then
                SL_Dem10 = SL_Dem10 + vSL
            End If
            If MatchPrefix(tMaHH, "6508,6608,7700,7900") Then
                SL_MixFoam = SL_MixFoam + vSL
            End If
            If prefix = "91" Then
                SL_Ga5Mon = SL_Ga5Mon + vSL
                isP = True
            End If
            If IsValidGa(tMaHH, tTenHH) Then
                Dim p_mua As String: p_mua = Left(tMaHH, 2)
                If p_mua = "91" Then SL_GaBo_Mua = SL_GaBo_Mua + vSL
                If p_mua = "88" Then SL_GaChun_Mua = SL_GaChun_Mua + vSL
                If p_mua = "87" Then SL_GaChunChan_Mua = SL_GaChunChan_Mua + vSL
                isP = True
            End If
            If prefix = "92" And Left(tMaHH, 6) = "920206" Then
                Tong_RuotGoi = Tong_RuotGoi + vSL
            End If
            If isP Then
                ListBox1.AddItem "     + Mua: " & tMaHH & " - " & tTenHH & " | SL: " & vSL
            End If
        End If
    Next r
    Dim Quota_Combo As Long
    Dim SL_Dem10_ConLai As Double: SL_Dem10_ConLai = 0
    Dim SL_MixFoam_ConLai As Double: SL_MixFoam_ConLai = 0
    Dim vG_Total As Long: vG_Total = SL_Ga5Mon
    Dim vM_Total As Long: vM_Total = SL_MixFoam
    Dim vD_Total As Long: vD_Total = SL_Dem10
    Dim best_c1 As Long: best_c1 = 0
    Dim best_c2 As Long: best_c2 = 0
    Dim max_V As Long: max_V = -1
    Dim c1 As Long, c2 As Long
    Dim c2_max As Long: c2_max = vM_Total
    If vG_Total < vM_Total Then c2_max = vG_Total
    For c2 = 0 To c2_max
        Dim G_prime As Long: G_prime = vG_Total - c2
        Dim c1_max As Long: c1_max = vD_Total
        If G_prime < vD_Total Then c1_max = G_prime
        For c1 = 0 To c1_max
            Dim V As Long
            V = (c1 + c2) * 2 + (vM_Total - c2) + IIf((vD_Total - c1) >= 10, vD_Total - c1, 0)
            If V > max_V Then
                max_V = V
                best_c1 = c1
                best_c2 = c2
            End If
        Next c1
    Next c2
    Quota_Combo = best_c1 + best_c2
    SL_Dem10_ConLai = vD_Total - best_c1
    SL_MixFoam_ConLai = vM_Total - best_c2
    Dim Quota_Vimatt As Long
    Quota_Vimatt = (SL_LoXo * 2) + SL_Nhom1 + Int(SL_Nhom2 / 2)
    Quota_Vimatt = Quota_Vimatt + SL_MixFoam_ConLai + IIf(SL_Dem10_ConLai >= 10, SL_Dem10_ConLai, 0)
    Dim errGa50 As String: errGa50 = ""
    Dim dictGaQuota As Object: Set dictGaQuota = CreateObject("Scripting.Dictionary")
    Dim kg As Variant
    For Each kg In dictGaMua.Keys
        If dictGaMua(kg) >= 50 Then dictGaQuota(kg) = Int(dictGaMua(kg) / 10)
    Next kg
    Dim totalRemGaChunChan As Double: totalRemGaChunChan = 0
    For Each kg In dictGaKM.Keys
        Dim quota As Double: quota = 0
        If dictGaQuota.Exists(kg) Then quota = dictGaQuota(kg)
        If dictGaKM(kg) > quota Then
            errGa50 = errGa50 & " (Thua " & (dictGaKM(kg) - quota) & " " & kg & ")"
        ElseIf InStr(1, kg, "Ga Chun Chan") > 0 Then
            totalRemGaChunChan = totalRemGaChunChan + (quota - dictGaKM(kg))
        End If
    Next kg
    Dim rem_QuotaGaChunChan As Double: rem_QuotaGaChunChan = totalRemGaChunChan
    If rem_QuotaGaChunChan > 0 And KM_GaChunChan > 0 Then
        If KM_GaChunChan >= rem_QuotaGaChunChan Then
            KM_GaChunChan = KM_GaChunChan - rem_QuotaGaChunChan
            rem_QuotaGaChunChan = 0
        Else
            rem_QuotaGaChunChan = rem_QuotaGaChunChan - KM_GaChunChan
            KM_GaChunChan = 0
        End If
    End If
    Dim comboUsed As Double: comboUsed = (KM_GaChunChan * 3) + (KM_VoGoiCI / 2)
    If KM_Vimatt > Quota_Vimatt Then
        Dim excessV3 As Double: excessV3 = KM_Vimatt - Quota_Vimatt
        Dim comboRemaining3 As Double: comboRemaining3 = Quota_Combo - comboUsed
        If comboRemaining3 > 0 Then
            Dim vimattForCombo3 As Double: vimattForCombo3 = comboRemaining3 * 2
            If excessV3 <= vimattForCombo3 Then
                comboUsed = comboUsed + (excessV3 / 2)
                KM_Vimatt = Quota_Vimatt
                excessV3 = 0
            Else
                comboUsed = comboUsed + (vimattForCombo3 / 2)
                KM_Vimatt = Quota_Vimatt
                excessV3 = excessV3 - vimattForCombo3
            End If
        Else
            KM_Vimatt = Quota_Vimatt
        End If
        If excessV3 > 0 Then
            totalRuotGoiKM = totalRuotGoiKM + excessV3
        End If
    End If
    Dim hasError As Boolean: hasError = False
    ListBox1.AddItem "=> Tong quota VIMATT: " & Quota_Vimatt & " (Da tang: " & KM_Vimatt & ")"
    If Quota_Vimatt > KM_Vimatt And KM_Vimatt_C > 0 Then
        ListBox1.AddItem String(30, "#") & "   !!! Loi: Phat hien " & KM_Vimatt_C & " ruot goi Vimatt bi tinh tien!" & String(30, "#")
        hasError = True
    End If
    ListBox1.AddItem ""
    ListBox1.AddItem "=> Tong quota COMBO: " & Quota_Combo & " (Da tang: " & comboUsed & " combo)"
    If Quota_Combo > comboUsed And (KM_VoGoiCI_C > 0 Or KM_GaChunChan_C > 0 Or KM_Vimatt_C > 0) Then
        If KM_VoGoiCI_C > 0 Then ListBox1.AddItem String(30, "#") & "   !!! Loi: Phat hien " & KM_VoGoiCI_C & " vo goi CI bi tinh tien!" & String(30, "#")
        If KM_GaChunChan_C > 0 Then ListBox1.AddItem String(30, "#") & "   !!! Loi: Phat hien " & KM_GaChunChan_C & " ga chun chan bi tinh tien!" & String(30, "#")
        If KM_Vimatt_C > 0 Then ListBox1.AddItem String(30, "#") & "   !!! Loi: Phat hien " & KM_Vimatt_C & " ruot goi Vimatt bi tinh tien!" & String(30, "#")
        hasError = True
    End If
    ListBox1.AddItem ""
    Dim k_q As Variant
    For Each k_q In dictGaQuota.Keys
        ListBox1.AddItem "=> Tong quota " & UCase(k_q) & " 50 tang 5: " & dictGaQuota(k_q) & " bo"
    Next k_q
    Dim missingGa As Boolean: missingGa = False
    If rem_QuotaGaChunChan > 0 Then missingGa = True
    For Each k_q In dictGaQuota.Keys
        Dim km_v As Double: km_v = 0
        If dictGaKM.Exists(k_q) Then km_v = dictGaKM(k_q)
        If dictGaQuota(k_q) > km_v And InStr(1, k_q, "Ga Chun Chan") = 0 Then missingGa = True
    Next k_q
    If missingGa Then
        If SL_Ga_KM_50_Khac_C > 0 Then ListBox1.AddItem String(30, "#") & "   !!! Loi: Phat hien " & SL_Ga_KM_50_Khac_C & " bo Ga KM bi tinh tien!" & String(30, "#"): hasError = True
        If KM_GaChunChan_C > 0 Then ListBox1.AddItem String(30, "#") & "   !!! Loi: Phat hien " & KM_GaChunChan_C & " ga chun chan bi tinh tien!" & String(30, "#"): hasError = True
    End If
    For Each k_q In dictGaKM.Keys
        Dim q_v As Double: q_v = 0
        If dictGaQuota.Exists(k_q) Then q_v = dictGaQuota(k_q)
        If dictGaKM(k_q) > q_v Then
            ListBox1.AddItem String(30, "#") & "   !!! Loi: Tang thua " & (dictGaKM(k_q) - q_v) & " " & k_q & " (Mua 50 tang 5)!" & String(30, "#")
            hasError = True
        End If
    Next k_q
    If totalRuotGoiKM > Tong_RuotGoi Then
        ListBox1.AddItem String(30, "#") & "   !!! Loi: Tang thua " & (totalRuotGoiKM - Tong_RuotGoi) & " ruot goi KM so voi so luong mua (" & Tong_RuotGoi & ")!" & String(30, "#")
        hasError = True
    End If
    If comboUsed > Quota_Combo Then
        ListBox1.AddItem String(30, "#") & "   !!! Loi: Tang thua " & (comboUsed - Quota_Combo) & " combo KM so voi quota duoc huong (" & Quota_Combo & ")!" & String(30, "#")
        hasError = True
    End If
    If Not hasError Then
        ListBox1.AddItem ""
        ListBox1.AddItem "   => Khop chinh xac! Khong co loi KM bi tinh tien."
    End If
    ListBox1.AddItem String(50, "=")
End Sub


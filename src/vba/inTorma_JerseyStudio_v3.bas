Attribute VB_Name = "inTormaJerseyStudio"
Option Explicit

' =============================================================================
' in.torma Jersey Studio v3.1 - CorelDRAW VBA Macro
' Implementasi Penuh LOGIC.md (P0 + P1 + P2 Inti):
'   - Multi-Panel Grading (PANEL_DEPAN, BELAKANG, LENGAN, KERAH, LABEL_SIZE,
'     SAMPING, PLACKET, RIB_MANSET, CELANA, SAKU) + Fallback Whole-Group v2.0
'   - Jalur Ukuran Terpisah: ADULT (XXS..6XL) & KIDS (K2..K12 / ANAK_S..XL)
'   - Longest-Match-First Tag Parser + Kontainer Pasangan GRP_NAPUNG/NOPUNG/NOKCL
'   - TAG_MARKER_SIZE (KANAN L -> KANAN XL, (L) -> (XL) tanpa merusak kata lain)
'   - 14 Skenario Order (POLOS, POLOS_KEEP, Nopung Saja, Napung Saja, Sentinel -, KEEP)
'   - Auto-Fit Nama 3 Tingkat (TETAP / PROPORTIONAL_SCALE / CONDENSED_HYBRID min 68%)
'   - Pre-Flight Inspector PF-01..PF-14 (blokir non-teks / Curve Ctrl+Q)
'   - Parser CSV v3.0 (BOM strip, auto delimiter, sinonim header, rejectLog)
'   - Nesting Skyline Bottom-Left & Kebijakan ROT_90 Sadar Arah Serat Kain
'   - Split Batch per Panjang Maksimal Roll + Undo Penuh 1x Ctrl+Z
' Kompatibel: CorelDRAW X7 sampai 2026 (Windows)
' =============================================================================

Private Type OrderItem
    RowNum As Long
    SizeRaw As String
    SizeLabel As String
    Track As String          ' ADULT or KIDS
    SizeRank As Long         ' ADULT: 0..10 (L=4), KIDS: 0..5 (K8=3)
    ExtraH As Double         ' e.g. L+3P -> +3 cm
    PlayerName As String
    BackNum As String
    SmallNum As String
    FrontName As String
    VariantName As String    ' e.g. KIPER, PANJANG
    ModeTeks As String       ' AUTO, POLOS, POLOS_KEEP, NOPUNG_ONLY, NAPUNG_ONLY, FULL
    OverrideW As Double      ' > 0 overrides front/back width
    OverrideH As Double      ' > 0 overrides front/back height
    NoteText As String
    BodyTargetW As Double
    BodyTargetH As Double
End Type

Private Type PanelRect
    ShapeRef As Shape
    PanelKind As String
    W As Double
    H As Double
    CanRot90 As Boolean
    ItemIdx As Long
    LabelText As String
End Type

Private Type SkySeg
    X0 As Double
    X1 As Double
    Y As Double
End Type

' Global state per run (direset di awal setiap eksekusi)
Private mRejectLog As String
Private mRejectCount As Long
Private mWarnLog As String
Private mWarnCount As Long
Private mSilentMode As Boolean
Private mLastResultJson As String

' -----------------------------------------------------------------------------
' ENTRY POINT 1: PIPELINE UTAMA v3.0 (MULTI-PANEL + NOPUNG/NAPUNG + SKYLINE)
' -----------------------------------------------------------------------------
' -----------------------------------------------------------------------------
' ENTRY POINT 1: PIPELINE UTAMA v3.1 (INTERAKTIF - 6 STEP)
' -----------------------------------------------------------------------------
Public Sub AutoJerseyStudio()
    Dim doc As Document
    Dim sr As ShapeRange
    Dim masterOrig As Shape
    Dim isTempGroup As Boolean
    Dim masterW As Double, masterH As Double
    Dim hasPanels As Boolean
    Dim cNama As Long, cNomor As Long, cKecil As Long, cSize As Long, cDepan As Long
    Dim cMarker As Long, cPara As Long, cNonText As Long, cPC As Long, cPanel As Long
    Dim nonTextList As String
    Dim origUnit As cdrUnit, origRef As cdrReferencePoint

    mSilentMode = False
    mRejectLog = "": mRejectCount = 0
    mWarnLog = "": mWarnCount = 0

    If ActiveDocument Is Nothing Then
        MsgBox "[PF-01] Buka file CorelDRAW (.cdr) terlebih dahulu.", vbExclamation, "in.torma Jersey Studio v3.1"
        Exit Sub
    End If
    Set doc = ActiveDocument
    Set sr = ActiveSelectionRange
    If sr.Count = 0 Then
        MsgBox "[PF-02] Pilih / seleksi grup MASTER desain jersey terlebih dahulu.", vbExclamation, "in.torma Jersey Studio v3.1"
        Exit Sub
    End If

    origUnit = doc.Unit
    origRef = doc.ReferencePoint
    doc.Unit = cdrCentimeter
    doc.ReferencePoint = cdrTopLeft

    If sr.Count = 1 Then
        Set masterOrig = sr(1)
        isTempGroup = False
    Else
        If MsgBox("[PF-04] Anda memilih " & sr.Count & " objek terpisah." & vbCrLf & _
                  "Macro akan membuat salinan grup sementara (master asli tetap aman)." & vbCrLf & _
                  "Lanjutkan?", vbYesNo + vbQuestion, "in.torma Jersey Studio v3.1") <> vbYes Then
            GoTo RestoreEarly
        End If
        Set masterOrig = sr.Duplicate(0, 0).Group
        isTempGroup = True
    End If

    masterW = masterOrig.SizeWidth
    masterH = masterOrig.SizeHeight
    Call ScanMasterRecursive(masterOrig, cNama, cNomor, cKecil, cSize, cDepan, cMarker, _
                             cPara, cNonText, cPC, cPanel, nonTextList)
    hasPanels = (cPanel > 0)

    If cNonText > 0 Then
        MsgBox "[PF-05] BLOCK: Ditemukan " & cNonText & " objek TAG_* bukan teks hidup (Curve / Ctrl+Q):" & vbCrLf & _
               nonTextList & vbCrLf & _
               "Ganti dengan Artistic Text hidup sebelum menjalankan AutoJerseyStudio.", _
               vbCritical, "in.torma Jersey Studio v3.1"
        GoTo CleanupTemp
    End If

    Dim pfWarn As String
    pfWarn = ""
    If cPara > 0 Then
        pfWarn = pfWarn & "- [PF-06] Ada " & cPara & " TAG_* bertipe Paragraph Text (disarankan Ctrl+F8)." & vbCrLf
    End If
    If (Not hasPanels) And (masterH > 0) Then
        If (masterW / masterH) > 1.35 Then
            pfWarn = pfWarn & "- [PF-11] Tidak ada tag PANEL_* & rasio master " & Format$(masterW / masterH, "0.00") & _
                     " (> 1,35). Disarankan beri tag PANEL_* agar grading tepat." & vbCrLf
        End If
    End If
    If pfWarn <> "" Then
        If MsgBox("Catatan Pre-Flight:" & vbCrLf & pfWarn & vbCrLf & "Tetap lanjutkan proses?", _
                  vbYesNo + vbExclamation, "in.torma Jersey Studio v3.1") <> vbYes Then
            GoTo CleanupTemp
        End If
    End If

    Dim defSize As String, baseSize As String, baseTrack As String, baseRank As Long
    defSize = DetectSizeToken(masterOrig.Name)
    If defSize = "" Then defSize = "L"

    baseSize = InputBox("Ukuran MASTER desain yang sedang dipilih:" & vbCrLf & _
                        "Mode terdeteksi: " & IIf(hasPanels, "MULTI-PANEL (" & cPanel & " panel)", "WHOLE-GROUP (Fallback v2.0)") & vbCrLf & _
                        "Dimensi master: " & Format$(masterW, "0.0") & " x " & Format$(masterH, "0.0") & " cm" & vbCrLf & vbCrLf & _
                        "Dewasa: XXS, XS, S, M, L, XL, 2XL..6XL" & vbCrLf & _
                        "Anak  : K2, K4, K6, K8, K10, K12", _
                        "Step 1/6 - Base Size Master", defSize)
    If Trim$(baseSize) = "" Then GoTo CleanupTemp
    Call ParseSizeCode(baseSize, baseSize, baseTrack, baseRank, 0#)
    If baseRank = 99 Then
        MsgBox "Size '" & baseSize & "' belum dikenal.", vbExclamation, "in.torma Jersey Studio v3.1"
        GoTo CleanupTemp
    End If

    Dim mStr As String, modelPreset As Long
    Dim customStepW As Double, customStepH As Double
    mStr = InputBox("Pilih preset grading pola jahit:" & vbCrLf & _
                    "1 = Oblong O-Neck Set-In (Badan +/-2, Lengan W1.5/H1, Kerah W1/H tetap)" & vbCrLf & _
                    "2 = Oblong V-Neck" & vbCrLf & _
                    "3 = Raglan Pendek (W1.5 / H1 lengan)" & vbCrLf & _
                    "4 = Set-In + Panel Samping (Badan W1.5, Samping W0.25)" & vbCrLf & _
                    "5 = Polo / Wangki (Placket LOCK, Kerah H tetap)" & vbCrLf & _
                    "6 = Singlet / Basket (max nama 58%)" & vbCrLf & _
                    "7 = Lengan Panjang + Manset (Lengan H+/-2, Rib W0.5/H tetap)" & vbCrLf & _
                    "8 = Setelan Atasan + Celana (+/-1.5 celana)", _
                    "Step 2/6 - Model Pola & Grading", "1")
    If Trim$(mStr) = "" Then GoTo CleanupTemp
    modelPreset = CLng(ParseDoubleSafe(mStr, 1))
    If modelPreset < 1 Or modelPreset > 8 Then modelPreset = 1
    customStepW = 0#: customStepH = 0#

    Dim srcStr As String, sourceMode As Long, dataPayload As String, modeDef As String
    srcStr = InputBox("Pilih sumber daftar pemain / order:" & vbCrLf & _
                      "1 = Import CSV / TXT v3.0 (direkomendasikan)" & vbCrLf & _
                      "2 = Input cepat 1 baris (SIZE:NAMA:NOPUNG:NOKCL / ...)" & vbCrLf & _
                      "3 = Polos / Beda Ukuran Saja (S:2, M:4, L:3, XL:2)", _
                      "Step 3/6 - Sumber Data Order", "1")
    If Trim$(srcStr) = "" Then GoTo CleanupTemp
    sourceMode = CLng(ParseDoubleSafe(srcStr, 1))
    modeDef = "POLOS"

    If sourceMode = 1 Then
        dataPayload = CorelScriptTools.GetFileBox("File Order CSV/TXT|*.csv;*.txt|All Files|*.*", _
                                                  "Pilih File Daftar Order Jersey", 0, "", ".csv")
        If Trim$(dataPayload) = "" Then GoTo CleanupTemp
    ElseIf sourceMode = 2 Then
        dataPayload = InputBox("Format: SIZE:NAMA:NOPUNG atau SIZE:NAMA:NOPUNG:NOKCL" & vbCrLf & _
                               "Gunakan '-' untuk hapus paksa, 'KEEP' untuk pertahankan teks master." & vbCrLf & _
                               "Contoh: M:ANDI:10 / L::7:- / XL:BUDI:- / 2XL:-:-", _
                               "Step 3/6 - Input Cepat", "M:ANDI:10 / L:PEMULA:7 / XL:MUHAMMAD RIZKY:99")
        If Trim$(dataPayload) = "" Then GoTo CleanupTemp
    Else
        dataPayload = InputBox("Format: SIZE:QTY dipisah koma:" & vbCrLf & _
                               "Contoh: S:2, M:3, L:3, XL:1, 2XL:1", _
                               "Step 3/6 - Beda Ukuran Saja", "S:1, M:2, L:2, XL:1")
        If Trim$(dataPayload) = "" Then GoTo CleanupTemp
        If MsgBox("Pertahankan teks contoh di master (POLOS_KEEP)?", _
                  vbYesNo + vbQuestion, "Mode Teks Size-Only") = vbYes Then
            modeDef = "POLOS_KEEP"
        End If
    End If

    Dim defFit As String, maxNamePct As Double
    defFit = IIf(modelPreset = 6, "58", "65")
    Dim fitStr As String
    fitStr = InputBox("Batas lebar aman TAG_NAMA (% dari lebar panel belakang):", _
                      "Step 4/6 - Auto-Fit Nama (%)", defFit)
    If Trim$(fitStr) = "" Then GoTo CleanupTemp
    maxNamePct = ParseDoubleSafe(fitStr, 65) / 100#
    If maxNamePct < 0.2 Or maxNamePct > 0.95 Then maxNamePct = 0.65

    Dim addCutLabel As Boolean
    addCutLabel = (MsgBox("Tambahkan label kecil info potong operator (contoh: XL | #10 | BUDI)?", _
                          vbYesNo + vbQuestion, "Step 4/6 - Label Info Potong") = vbYes)

    Dim rStr As String, gStr As String, rollWidth As Double, gap As Double
    rStr = InputBox("Lebar efektif area cetak roll (cm, mis. 155 untuk roll 160 cm):", _
                    "Step 5/6 - Lebar Roll", "155")
    If Trim$(rStr) = "" Then GoTo CleanupTemp
    rollWidth = ParseDoubleSafe(rStr, 155)

    gStr = InputBox("Jarak aman antar pola (cm):", "Step 5/6 - Jarak Pola", "1")
    If Trim$(gStr) = "" Then GoTo CleanupTemp
    gap = ParseDoubleSafe(gStr, 1)
    If rollWidth <= 10 Or gap < 0 Then
        MsgBox "Lebar roll harus > 10 cm dan jarak >= 0 cm.", vbExclamation, "in.torma Jersey Studio v3.1"
        GoTo CleanupTemp
    End If

    Dim nmStr As String, nestMode As Long
    nmStr = InputBox("Pilih strategi susun di roll:" & vbCrLf & _
                     "1 = MODE_HEMAT_BAHAN (Skyline Bottom-Left - paling irit)" & vbCrLf & _
                     "2 = MODE_URUT_SIZE (XXS -> 6XL, mudah sortir potong)" & vbCrLf & _
                     "3 = MODE_SET_RINGKAS (1 set utuh 1 baris, pecah jika > roll)", _
                     "Step 5/6 - Strategi Nesting", "1")
    If Trim$(nmStr) = "" Then GoTo CleanupTemp
    nestMode = CLng(ParseDoubleSafe(nmStr, 1))
    If nestMode < 1 Or nestMode > 3 Then nestMode = 1

    Dim rpStr As String, rotPolicy As Long
    rpStr = InputBox("Kebijakan rotasi 90 derajat (arah serat kain):" & vbCrLf & _
                     "1 = Aman Serat: Hanya KERAH, LABEL, RIB, MANSET (rekomendasi)" & vbCrLf & _
                     "2 = Hemat: Kerah/Label + LENGAN boleh putar 90 derajat" & vbCrLf & _
                     "3 = Irit Ekstrem: SEMUA panel boleh putar 90 derajat" & vbCrLf & _
                     "0 = Tidak ada rotasi 90 derajat sama sekali", _
                     "Step 6/6 - Kebijakan Rotasi 90", "1")
    If Trim$(rpStr) = "" Then GoTo CleanupTemp
    rotPolicy = CLng(ParseDoubleSafe(rpStr, 1))
    If rotPolicy < 0 Or rotPolicy > 3 Then rotPolicy = 1

    Dim altRot180 As Boolean, splitMaxM As Double
    altRot180 = (MsgBox("Izinkan rotasi 180 derajat selang-seling pada pola badan (searah serat)?", _
                        vbYesNo + vbQuestion, "Step 6/6 - Rotasi 180") = vbYes)
    splitMaxM = ParseDoubleSafe(InputBox("Split batch ke halaman baru tiap panjang roll berapa meter? (0 = 1 halaman saja)", _
                                         "Step 6/6 - Split Batch RIP", "0"), 0)
    If splitMaxM < 0 Then splitMaxM = 0

    If isTempGroup And Not masterOrig Is Nothing Then
        masterOrig.Delete
        Set masterOrig = Nothing
        isTempGroup = False
    End If
    doc.Unit = origUnit
    doc.ReferencePoint = origRef

    Call ExecutePipelineCore(baseSize, modelPreset, sourceMode, dataPayload, modeDef, _
                             maxNamePct, addCutLabel, rollWidth, gap, nestMode, _
                             rotPolicy, altRot180, splitMaxM, customStepW, customStepH, False)
    Exit Sub

CleanupTemp:
    On Error Resume Next
    If isTempGroup And Not masterOrig Is Nothing Then masterOrig.Delete
RestoreEarly:
    doc.Unit = origUnit
    doc.ReferencePoint = origRef
End Sub

' -----------------------------------------------------------------------------
' CORE PIPELINE ENGINE v3.1 (DIPANGGIL OLEH GUI INTERAKTIF & DESKTOP BRIDGE)
' -----------------------------------------------------------------------------
Private Function ExecutePipelineCore(ByVal baseSizeIn As String, _
                                     ByVal modelPreset As Long, _
                                     ByVal sourceMode As Long, _
                                     ByVal dataPayload As String, _
                                     ByVal modeDef As String, _
                                     ByVal maxNamePct As Double, _
                                     ByVal addCutLabel As Boolean, _
                                     ByVal rollWidth As Double, _
                                     ByVal gap As Double, _
                                     ByVal nestMode As Long, _
                                     ByVal rotPolicy As Long, _
                                     ByVal altRot180 As Boolean, _
                                     ByVal splitMaxM As Double, _
                                     ByVal customStepW As Double, _
                                     ByVal customStepH As Double, _
                                     ByVal silent As Boolean) As String
    Dim doc As Document, sr As ShapeRange
    Dim masterOrig As Shape, isTempGroup As Boolean
    Dim origUnit As cdrUnit, origRef As cdrReferencePoint
    Dim cmdStarted As Boolean
    Dim errNum As Long, errDesc As String, lastItemIdx As Long

    mSilentMode = silent
    mRejectLog = "": mRejectCount = 0
    mWarnLog = "": mWarnCount = 0
    errNum = 0: errDesc = "": lastItemIdx = 0
    cmdStarted = False

    If ActiveDocument Is Nothing Then
        ExecutePipelineCore = "{""ok"":false,""code"":""PF-01"",""message"":""Buka file CorelDRAW (.cdr) terlebih dahulu.""}"
        Exit Function
    End If
    Set doc = ActiveDocument
    Set sr = ActiveSelectionRange
    If sr.Count = 0 Then
        ExecutePipelineCore = "{""ok"":false,""code"":""PF-02"",""message"":""Seleksi grup MASTER jersey di CorelDRAW terlebih dahulu.""}"
        Exit Function
    End If

    origUnit = doc.Unit
    origRef = doc.ReferencePoint
    doc.Unit = cdrCentimeter
    doc.ReferencePoint = cdrTopLeft

    If sr.Count = 1 Then
        Set masterOrig = sr(1)
        isTempGroup = False
    Else
        Set masterOrig = sr.Duplicate(0, 0).Group
        isTempGroup = True
    End If

    Dim masterRight As Double, masterTop As Double
    masterRight = masterOrig.RightX
    masterTop = masterOrig.TopY

    Dim cNama As Long, cNomor As Long, cKecil As Long, cSize As Long, cDepan As Long
    Dim cMarker As Long, cPara As Long, cNonText As Long, cPC As Long, cPanel As Long
    Dim nonTextList As String, hasPanels As Boolean
    Call ScanMasterRecursive(masterOrig, cNama, cNomor, cKecil, cSize, cDepan, cMarker, _
                             cPara, cNonText, cPC, cPanel, nonTextList)
    hasPanels = (cPanel > 0)

    If cNonText > 0 Then
        If isTempGroup And Not masterOrig Is Nothing Then masterOrig.Delete
        doc.Unit = origUnit: doc.ReferencePoint = origRef
        ExecutePipelineCore = "{""ok"":false,""code"":""PF-05"",""message"":""Ditemukan " & cNonText & " TAG_* bukan teks hidup (Curve/Ctrl+Q): " & JsonEscape(nonTextList) & """}"
        Exit Function
    End If

    Dim baseSize As String, baseTrack As String, baseRank As Long
    Call ParseSizeCode(baseSizeIn, baseSize, baseTrack, baseRank, 0#)
    If baseRank = 99 Then
        If isTempGroup And Not masterOrig Is Nothing Then masterOrig.Delete
        doc.Unit = origUnit: doc.ReferencePoint = origRef
        ExecutePipelineCore = "{""ok"":false,""code"":""BAD_SIZE"",""message"":""Base size '" & JsonEscape(baseSizeIn) & "' tidak dikenal.""}"
        Exit Function
    End If

    Dim stepW As Double, stepH As Double, stepSlvW As Double, stepSlvH As Double
    Dim stepColW As Double, stepSideW As Double, stepPantW As Double, stepPantH As Double
    Dim maxNumPct As Double
    stepW = 2#: stepH = 2#: stepSlvW = 1.5: stepSlvH = 1#: stepColW = 1#
    stepSideW = 0.25: stepPantW = 1.5: stepPantH = 1.5
    maxNumPct = 0.58
    If maxNamePct < 0.2 Or maxNamePct > 0.95 Then maxNamePct = IIf(modelPreset = 6, 0.58, 0.65)

    Select Case modelPreset
        Case 4: stepW = 1.5: stepH = 2#: stepSideW = 0.25
        Case 6: If maxNamePct > 0.58 And silent Then maxNamePct = 0.58
        Case 7: stepSlvH = 2#
    End Select
    If customStepW > 0 Then stepW = customStepW
    If customStepH > 0 Then stepH = customStepH

    If rollWidth <= 10 Or gap < 0 Then
        If isTempGroup And Not masterOrig Is Nothing Then masterOrig.Delete
        doc.Unit = origUnit: doc.ReferencePoint = origRef
        ExecutePipelineCore = "{""ok"":false,""code"":""BAD_ROLL"",""message"":""Lebar roll harus > 10 cm dan gap >= 0 cm.""}"
        Exit Function
    End If

    Dim items() As OrderItem, itemCount As Long
    If sourceMode = 1 Then
        itemCount = LoadOrdersFromCSV_V3(dataPayload, items)
    ElseIf sourceMode = 2 Then
        itemCount = LoadOrdersFromInline_V3(dataPayload, items)
    Else
        itemCount = LoadOrdersFromSizeQty_V3(dataPayload, modeDef, items)
    End If

    If itemCount = 0 Then
        If isTempGroup And Not masterOrig Is Nothing Then masterOrig.Delete
        doc.Unit = origUnit: doc.ReferencePoint = origRef
        ExecutePipelineCore = "{""ok"":false,""code"":""NO_ITEMS"",""message"":""Tidak ada baris order valid. Reject: " & mRejectCount & """}"
        Exit Function
    End If

    Dim dupMsg As String
    dupMsg = CheckDuplicateBackNumbers(items, itemCount)
    If dupMsg <> "" Then
        If Not silent Then
            If MsgBox("Peringatan Nomor Punggung Duplikat:" & vbCrLf & dupMsg & vbCrLf & _
                      "Tetap lanjutkan?", vbYesNo + vbExclamation, "in.torma Jersey Studio v3.1") <> vbYes Then
                If isTempGroup And Not masterOrig Is Nothing Then masterOrig.Delete
                doc.Unit = origUnit: doc.ReferencePoint = origRef
                ExecutePipelineCore = "{""ok"":false,""code"":""CANCELLED"",""message"":""Dibatalkan karena nomor duplikat.""}"
                Exit Function
            End If
        Else
            Call AddWarning("Nomor punggung duplikat: " & Replace(dupMsg, vbCrLf, " "))
        End If
    End If

    On Error GoTo CoreErr
    Optimization = True
    EventsEnabled = False
    doc.BeginCommandGroup "in.torma Jersey Studio v3.1"
    cmdStarted = True

    Dim outLayer As Layer, layerName As String
    layerName = "inTorma_Output_" & Format$(Now, "yyyymmdd_hhnnss")
    Set outLayer = doc.ActivePage.CreateLayer(layerName)
    outLayer.Activate

    Dim i As Long, k As Long
    Dim rects() As PanelRect, rectCount As Long
    Dim totalNetAreaCm2 As Double
    rectCount = 0: totalNetAreaCm2 = 0#

    For i = 1 To itemCount
        lastItemIdx = i
        Dim delta As Long
        delta = items(i).SizeRank - baseRank
        If items(i).Track <> baseTrack Then
            Call AddWarning("Baris #" & items(i).RowNum & " (" & items(i).SizeLabel & ") beda jalur.")
        End If

        Dim useMaster As Shape
        Set useMaster = masterOrig
        If items(i).VariantName <> "" Then
            Dim foundVar As Shape
            Set foundVar = FindVariantMaster(doc, items(i).VariantName, items(i).SizeLabel, baseSize)
            If Not foundVar Is Nothing Then
                Set useMaster = foundVar
            Else
                Call AddReject(items(i).RowNum, "VARIAN '" & items(i).VariantName & "' tidak ditemukan")
            End If
        End If

        Dim clone As Shape
        Set clone = useMaster.Duplicate(0, 0)
        clone.MoveToLayer outLayer
        Call SetOutlineScaleRecursive(clone, True)

        If hasPanels And useMaster.Name = masterOrig.Name Then
            Dim panelList() As Shape, panelKinds() As String, pCount As Long
            pCount = 0
            Call CollectTopPanels(clone, panelList, panelKinds, pCount)

            If clone.Type = cdrGroupShape And pCount > 0 Then
                Dim srUn As ShapeRange
                Set srUn = clone.UngroupAllEx
                pCount = 0
                For k = 1 To srUn.Count
                    Dim pk As String
                    pk = DetectPanelKind(srUn(k).Name)
                    If pk <> "" Then
                        pCount = pCount + 1
                        ReDim Preserve panelList(1 To pCount)
                        ReDim Preserve panelKinds(1 To pCount)
                        Set panelList(pCount) = srUn(k)
                        panelKinds(pCount) = pk
                    End If
                Next k
            End If

            Dim bodyWRef As Double
            bodyWRef = 52# + (delta * stepW)
            If items(i).OverrideW > 0 Then bodyWRef = items(i).OverrideW

            For k = 1 To pCount
                Dim ps As Shape, pKind As String
                Set ps = panelList(k)
                pKind = panelKinds(k)

                Dim origPW As Double, origPH As Double, tgtW As Double, tgtH As Double
                origPW = ps.SizeWidth: origPH = ps.SizeHeight
                tgtW = origPW: tgtH = origPH

                Select Case pKind
                    Case "PANEL_DEPAN", "PANEL_BELAKANG"
                        If items(i).Track = "KIDS" And baseTrack = "ADULT" Then
                            tgtW = 38# + (items(i).SizeRank - 3) * 2#
                            tgtH = 52# + (items(i).SizeRank - 3) * 3#
                        Else
                            tgtW = origPW + (delta * stepW)
                            tgtH = origPH + (delta * stepH) + items(i).ExtraH
                        End If
                        If items(i).OverrideW > 0 Then tgtW = items(i).OverrideW
                        If items(i).OverrideH > 0 Then tgtH = items(i).OverrideH
                        bodyWRef = tgtW
                        items(i).BodyTargetW = tgtW
                        items(i).BodyTargetH = tgtH
                    Case "PANEL_LENGAN_KIRI", "PANEL_LENGAN_KANAN"
                        tgtW = origPW + (delta * stepSlvW)
                        tgtH = origPH + (delta * stepSlvH)
                    Case "PANEL_LENGAN_SET"
                        tgtW = origPW + (delta * stepSlvW)
                        tgtH = origPH + (delta * 2# * stepSlvH)
                    Case "PANEL_KERAH", "PANEL_KERAH_POLO"
                        tgtW = origPW + (delta * stepColW)
                        tgtH = origPH
                    Case "PANEL_RIB_MANSET"
                        tgtW = origPW + (delta * 0.5)
                        tgtH = origPH
                    Case "PANEL_SAMPING_KIRI", "PANEL_SAMPING_KANAN"
                        tgtW = origPW + (delta * stepSideW)
                        tgtH = origPH + (delta * stepH) + items(i).ExtraH
                    Case "PANEL_CELANA_DEPAN", "PANEL_CELANA_BELAKANG"
                        tgtW = origPW + (delta * stepPantW)
                        tgtH = origPH + (delta * stepPantH)
                    Case "PANEL_LABEL_SIZE", "PANEL_PLACKET", "PANEL_SAKU"
                        tgtW = origPW: tgtH = origPH
                End Select

                If tgtW < 5# Then tgtW = 5#
                If tgtH < 5# Then tgtH = 5#

                ps.SetSize tgtW, tgtH
                Call ApplyItemTagsV3(ps, items(i), bodyWRef * maxNamePct, bodyWRef * maxNumPct)

                If addCutLabel And (pKind = "PANEL_DEPAN" Or pKind = "PANEL_BELAKANG") Then
                    Set ps = AttachCutLabel(outLayer, ps, items(i), tgtW, tgtH)
                End If
                If altRot180 And (i Mod 2 = 0) And (pKind = "PANEL_DEPAN" Or pKind = "PANEL_BELAKANG") Then
                    ps.Rotate 180#
                End If

                rectCount = rectCount + 1
                ReDim Preserve rects(1 To rectCount)
                Set rects(rectCount).ShapeRef = ps
                rects(rectCount).PanelKind = pKind
                rects(rectCount).W = ps.SizeWidth
                rects(rectCount).H = ps.SizeHeight
                rects(rectCount).CanRot90 = IsRot90Allowed(pKind, rotPolicy)
                rects(rectCount).ItemIdx = i
                rects(rectCount).LabelText = items(i).SizeLabel & "_" & pKind
                totalNetAreaCm2 = totalNetAreaCm2 + (ps.SizeWidth * ps.SizeHeight)
            Next k
        Else
            Dim fW As Double, fH As Double
            fW = clone.SizeWidth + (delta * stepW)
            fH = clone.SizeHeight + (delta * stepH) + items(i).ExtraH
            If items(i).OverrideW > 0 Then fW = items(i).OverrideW
            If items(i).OverrideH > 0 Then fH = items(i).OverrideH
            If fW < 5# Then fW = 5#
            If fH < 5# Then fH = 5#
            clone.SetSize fW, fH
            clone.Name = BuildSafePieceName(items(i), i)
            Call ApplyItemTagsV3(clone, items(i), fW * maxNamePct, fW * maxNumPct)
            If addCutLabel Then Set clone = AttachCutLabel(outLayer, clone, items(i), fW, fH)
            If altRot180 And (i Mod 2 = 0) Then clone.Rotate 180#

            rectCount = rectCount + 1
            ReDim Preserve rects(1 To rectCount)
            Set rects(rectCount).ShapeRef = clone
            rects(rectCount).PanelKind = "WHOLE_SET"
            rects(rectCount).W = clone.SizeWidth
            rects(rectCount).H = clone.SizeHeight
            rects(rectCount).CanRot90 = (rotPolicy = 3)
            rects(rectCount).ItemIdx = i
            rects(rectCount).LabelText = clone.Name
            totalNetAreaCm2 = totalNetAreaCm2 + (clone.SizeWidth * clone.SizeHeight)
        End If
    Next i

    Dim startX As Double, startY As Double, usedHeight As Double
    Dim exceedsCount As Long, pageCount As Long
    startX = masterRight + 10#
    startY = masterTop
    exceedsCount = 0: pageCount = 1

    usedHeight = PackWithBatchSplit(doc, outLayer, layerName, rects, rectCount, items, itemCount, _
                                    startX, startY, rollWidth, gap, nestMode, splitMaxM, _
                                    exceedsCount, pageCount, totalNetAreaCm2)

    If usedHeight < 1# Then usedHeight = 1#

    Dim effPct As Double
    effPct = 0#
    If (rollWidth * usedHeight) > 0 Then
        effPct = (totalNetAreaCm2 / (rollWidth * usedHeight)) * 100#
    End If

    GoTo CoreCleanup

CoreErr:
    errNum = Err.Number
    errDesc = Err.Description

CoreCleanup:
    On Error Resume Next
    If isTempGroup And Not masterOrig Is Nothing Then masterOrig.Delete
    If cmdStarted Then doc.EndCommandGroup
    doc.Unit = origUnit
    doc.ReferencePoint = origRef
    EventsEnabled = True
    Optimization = False
    ActiveWindow.Refresh
    Application.Refresh
    On Error GoTo 0

    If errNum <> 0 Then
        ExecutePipelineCore = "{""ok"":false,""code"":""RUNTIME_ERR"",""message"":""Error runtime item #" & lastItemIdx & " (" & errNum & "): " & JsonEscape(errDesc) & """}"
        If Not silent Then
            MsgBox "Error runtime pada item #" & lastItemIdx & " (" & errNum & "): " & errDesc, vbCritical, "in.torma Jersey Studio v3.1"
        End If
    Else
        Dim msgTxt As String
        msgTxt = "Selesai! " & itemCount & " pcs (" & rectCount & " panel), " & _
                 Format$(usedHeight / 100#, "0.00") & " m, efisiensi " & Format$(effPct, "0.0") & "%, " & pageCount & " halaman."
        ExecutePipelineCore = "{""ok"":true,""code"":""OK"",""layer"":""" & JsonEscape(layerName) & _
                              """,""items"":" & itemCount & ",""panels"":" & rectCount & _
                              ",""lengthCm"":" & Replace(Format$(usedHeight, "0.0"), ",", ".") & _
                              ",""efficiencyPct"":" & Replace(Format$(effPct, "0.0"), ",", ".") & _
                              ",""pages"":" & pageCount & ",""exceeds"":" & exceedsCount & _
                              ",""rejects"":" & mRejectCount & ",""warnings"":" & mWarnCount & _
                              ",""message"":""" & JsonEscape(msgTxt) & """}"
        If Not silent Then
            Dim doneMsg As String
            doneMsg = msgTxt & vbCrLf & "Layer output: " & layerName
            If exceedsCount > 0 Then doneMsg = doneMsg & vbCrLf & "PERINGATAN: " & exceedsCount & " panel melebihi lebar roll!"
            If mRejectCount > 0 Then doneMsg = doneMsg & vbCrLf & vbCrLf & "Reject (" & mRejectCount & "):" & vbCrLf & Left$(mRejectLog, 500)
            If mWarnCount > 0 Then doneMsg = doneMsg & vbCrLf & vbCrLf & "Warning (" & mWarnCount & "):" & vbCrLf & Left$(mWarnLog, 400)
            doneMsg = doneMsg & vbCrLf & vbCrLf & "Tip: Tekan Ctrl+Z 1x untuk undo penuh."
            MsgBox doneMsg, vbInformation, "in.torma Jersey Studio v3.1"
        End If
    End If
End Function

' -----------------------------------------------------------------------------
' ENTRY POINT 2: GENERATOR TEMPLATE CSV v3.0 (RAMAH EXCEL INDONESIA ';')
' -----------------------------------------------------------------------------
Public Sub BuatTemplateCSV()
    Dim p As String
    p = WriteCsvTemplateCore()
    If Not mSilentMode Then
        MsgBox "Template CSV v3.0 siap dipakai!" & vbCrLf & "Lokasi: " & p, vbInformation, "in.torma Jersey Studio v3.1"
    End If
End Sub

Private Function WriteCsvTemplateCore() As String
    Dim saveDir As String, filePath As String, fNum As Integer
    saveDir = ""
    If Not ActiveDocument Is Nothing Then
        If ActiveDocument.FilePath <> "" Then saveDir = ActiveDocument.FilePath
    End If
    If saveDir = "" Then
        On Error Resume Next
        saveDir = CreateObject("WScript.Shell").SpecialFolders("Desktop") & "\"
        If saveDir = "\" Or saveDir = "" Then saveDir = CorelScriptTools.GetTempFolder()
        On Error GoTo 0
    End If
    If Right$(saveDir, 1) <> "\" Then saveDir = saveDir & "\"

    filePath = saveDir & "template_order_jersey_v3.csv"
    fNum = FreeFile
    Open filePath For Output As #fNum
    Print #fNum, "SIZE;NAMA;NOMOR;NOMOR_KECIL;NAMA_DEPAN;QTY;MODE_TEKS;VARIAN;OVERRIDE_W;OVERRIDE_H;CATATAN"
    Print #fNum, "S;DIMAS;7;7;;1;FULL;;;;Full custom normal"
    Print #fNum, "M;ANDI;10;1;;1;FULL;;;;Nomor kecil beda"
    Print #fNum, "L;MUHAMMAD RIZKY;99;99;;1;FULL;;;;Test auto-fit nama"
    Print #fNum, "XL;;07;-;;1;NOPUNG_ONLY;;;;Nopung saja tanpa nokcl & nol depan"
    Print #fNum, "2XL;HENDRA;-;-;;1;NAPUNG_ONLY;;;;Napung saja tanpa nomor"
    Print #fNum, "L;-;-;-;;2;POLOS;;;;Polos beda ukuran saja"
    Close #fNum
    WriteCsvTemplateCore = filePath
End Function

' -----------------------------------------------------------------------------
' ENTRY POINT 3: HELPER PENAMAAN TAG / PANEL CEPAT
' -----------------------------------------------------------------------------
Public Sub PasangTagKeObjekTerpilih()
    Dim sr As ShapeRange, pick As String, tagName As String
    If ActiveDocument Is Nothing Then Exit Sub
    Set sr = ActiveSelectionRange
    If sr.Count = 0 Then
        MsgBox "Pilih dulu objek teks / panel yang mau diberi nama tag.", vbExclamation, "in.torma Tag Helper"
        Exit Sub
    End If

    pick = InputBox("Pilih tag / panel yang mau dipasang:" & vbCrLf & _
                    "--- TEKS & KONTAINER ---" & vbCrLf & _
                    "1  = TAG_NAMA       2  = TAG_NOMOR" & vbCrLf & _
                    "3  = TAG_NOMOR_KECIL 4 = TAG_SIZE" & vbCrLf & _
                    "5  = TAG_MARKER_SIZE 6 = TAG_NAMA_DEPAN" & vbCrLf & _
                    "7  = GRP_NAPUNG     8  = GRP_NOPUNG" & vbCrLf & _
                    "9  = GRP_NOKCL" & vbCrLf & _
                    "--- PANEL POLA JAHIT ---" & vbCrLf & _
                    "11 = PANEL_DEPAN       12 = PANEL_BELAKANG" & vbCrLf & _
                    "13 = PANEL_LENGAN_SET  14 = PANEL_LENGAN_KIRI" & vbCrLf & _
                    "15 = PANEL_LENGAN_KANAN 16 = PANEL_KERAH" & vbCrLf & _
                    "17 = PANEL_LABEL_SIZE  18 = PANEL_SAMPING_KIRI" & vbCrLf & _
                    "19 = PANEL_SAMPING_KANAN 20 = PANEL_PLACKET" & vbCrLf & _
                    "21 = PANEL_RIB_MANSET  22 = MASTER_L" & vbCrLf & _
                    "23 = PANEL_CELANA_DEPAN 24 = PANEL_CELANA_BELAKANG", _
                    "in.torma Tag & Panel Helper v3.1", "1")
    Select Case Trim$(pick)
        Case "1": tagName = "TAG_NAMA"
        Case "2": tagName = "TAG_NOMOR"
        Case "3": tagName = "TAG_NOMOR_KECIL"
        Case "4": tagName = "TAG_SIZE"
        Case "5": tagName = "TAG_MARKER_SIZE"
        Case "6": tagName = "TAG_NAMA_DEPAN"
        Case "7": tagName = "GRP_NAPUNG"
        Case "8": tagName = "GRP_NOPUNG"
        Case "9": tagName = "GRP_NOKCL"
        Case "11": tagName = "PANEL_DEPAN"
        Case "12": tagName = "PANEL_BELAKANG"
        Case "13": tagName = "PANEL_LENGAN_SET"
        Case "14": tagName = "PANEL_LENGAN_KIRI"
        Case "15": tagName = "PANEL_LENGAN_KANAN"
        Case "16": tagName = "PANEL_KERAH"
        Case "17": tagName = "PANEL_LABEL_SIZE"
        Case "18": tagName = "PANEL_SAMPING_KIRI"
        Case "19": tagName = "PANEL_SAMPING_KANAN"
        Case "20": tagName = "PANEL_PLACKET"
        Case "21": tagName = "PANEL_RIB_MANSET"
        Case "22": tagName = "MASTER_L"
        Case "23": tagName = "PANEL_CELANA_DEPAN"
        Case "24": tagName = "PANEL_CELANA_BELAKANG"
        Case Else: Exit Sub
    End Select

    Dim s As Shape
    For Each s In sr
        s.Name = tagName
    Next s
    MsgBox sr.Count & " objek dinamai '" & tagName & "'.", vbInformation, "in.torma Tag Helper"
End Sub

' -----------------------------------------------------------------------------
' ENTRY POINT 4: PRE-FLIGHT INSPECTOR v3.1 (PF-01 .. PF-14)
' -----------------------------------------------------------------------------
Public Sub CekKesiapanMaster()
    Dim doc As Document, sr As ShapeRange
    Dim cNama As Long, cNomor As Long, cKecil As Long, cSize As Long, cDepan As Long
    Dim cMarker As Long, cPara As Long, cNonText As Long, cPC As Long, cPanel As Long
    Dim nonTextList As String
    Dim origUnit As cdrUnit, w As Double, h As Double, i As Long

    If ActiveDocument Is Nothing Then Exit Sub
    Set doc = ActiveDocument
    Set sr = ActiveSelectionRange
    If sr.Count = 0 Then
        MsgBox "[PF-02] Seleksi grup MASTER jersey dulu.", vbExclamation, "in.torma Pre-Flight v3.1"
        Exit Sub
    End If

    origUnit = doc.Unit
    doc.Unit = cdrCentimeter
    w = sr.SizeWidth: h = sr.SizeHeight
    For i = 1 To sr.Count
        Call ScanMasterRecursive(sr(i), cNama, cNomor, cKecil, cSize, cDepan, cMarker, _
                                 cPara, cNonText, cPC, cPanel, nonTextList)
    Next i
    doc.Unit = origUnit

    Dim msg As String
    msg = "PRE-FLIGHT INSPECTION v3.1" & vbCrLf & _
          "Dimensi Master : " & Format$(w, "0.0") & " x " & Format$(h, "0.0") & " cm (Rasio " & Format$(w / IIf(h = 0, 1, h), "0.00") & ")" & vbCrLf & _
          "Mode Template  : " & IIf(cPanel > 0, "MULTI-PANEL (" & cPanel & " panel)", "FALLBACK v2.0 (Whole-Group)") & vbCrLf & _
          "--------------------------------------" & vbCrLf & _
          "TAG_NAMA        : " & cNama & vbCrLf & _
          "TAG_NOMOR       : " & cNomor & vbCrLf & _
          "TAG_NOMOR_KECIL : " & cKecil & vbCrLf & _
          "TAG_NAMA_DEPAN  : " & cDepan & vbCrLf & _
          "TAG_SIZE        : " & cSize & vbCrLf & _
          "TAG_MARKER_SIZE : " & cMarker & vbCrLf & _
          "Inside PowerClip: " & cPC & vbCrLf & _
          "--------------------------------------" & vbCrLf
    If cNonText > 0 Then
        msg = msg & "[PF-05 BLOCK] Non-Text TAG_*: " & cNonText & vbCrLf & nonTextList & vbCrLf
    Else
        msg = msg & "[OK] Semua TAG_* berupa teks hidup." & vbCrLf
    End If
    If cPara > 0 Then msg = msg & "[PF-06 WARN] Paragraph Text ter-tag: " & cPara & vbCrLf
    If cPanel = 0 And h > 0 And (w / h) > 1.35 Then
        msg = msg & "[PF-11 WARN] Rasio > 1.35 tanpa PANEL_*. Disarankan beri tag PANEL_*." & vbCrLf
    End If

    MsgBox msg, IIf(cNonText > 0, vbCritical, vbInformation), "in.torma Pre-Flight v3.1"
End Sub

' -----------------------------------------------------------------------------
' ENTRY POINT 5: AUTO SUSUN SAJA (POLA JADI)
' -----------------------------------------------------------------------------
Public Sub AutoSusunSaja()
    Dim rollWidth As Double, gap As Double
    If ActiveDocument Is Nothing Then Exit Sub
    If ActiveSelectionRange.Count = 0 Then
        MsgBox "Pilih semua pola jersey yang mau disusun.", vbExclamation, "in.torma Auto Susun"
        Exit Sub
    End If
    rollWidth = ParseDoubleSafe(InputBox("Lebar efektif roll (cm):", "Lebar Bahan", "155"), 155)
    gap = ParseDoubleSafe(InputBox("Jarak antar pola (cm):", "Jarak Pola", "1"), 1)
    If rollWidth <= 10 Or gap < 0 Then Exit Sub
    Call AutoSusunCore(rollWidth, gap)
End Sub

Private Function AutoSusunCore(ByVal rollWidth As Double, ByVal gap As Double) As String
    Dim doc As Document, sr As ShapeRange
    Dim origUnit As cdrUnit, origRef As cdrReferencePoint, cmdStarted As Boolean
    Dim i As Long, rects() As PanelRect, exCnt As Long, usedH As Double

    If ActiveDocument Is Nothing Then
        AutoSusunCore = "{""ok"":false,""code"":""PF-01"",""message"":""Tidak ada dokumen aktif.""}"
        Exit Function
    End If
    Set doc = ActiveDocument
    Set sr = ActiveSelectionRange
    If sr.Count = 0 Then
        AutoSusunCore = "{""ok"":false,""code"":""PF-02"",""message"":""Seleksi pola jadi terlebih dahulu.""}"
        Exit Function
    End If

    origUnit = doc.Unit: origRef = doc.ReferencePoint
    On Error GoTo ErrS
    doc.Unit = cdrCentimeter: doc.ReferencePoint = cdrTopLeft
    Optimization = True: EventsEnabled = False
    doc.BeginCommandGroup "in.torma Auto Susun v3.1"
    cmdStarted = True

    ReDim rects(1 To sr.Count)
    For i = 1 To sr.Count
        Set rects(i).ShapeRef = sr(i)
        rects(i).W = sr(i).SizeWidth
        rects(i).H = sr(i).SizeHeight
        rects(i).CanRot90 = False
        rects(i).LabelText = sr(i).Name
    Next i

    usedH = PackSkylineBL(rects, sr.Count, doc.ActivePage.LeftX + gap, doc.ActivePage.TopY - gap, rollWidth, gap, exCnt)

    If cmdStarted Then doc.EndCommandGroup
    doc.Unit = origUnit: doc.ReferencePoint = origRef
    EventsEnabled = True: Optimization = False
    ActiveWindow.Refresh: Application.Refresh
    AutoSusunCore = "{""ok"":true,""code"":""OK"",""count"":" & sr.Count & ",""lengthCm"":" & Replace(Format$(usedH, "0.0"), ",", ".") & ",""message"":""Berhasil menyusun " & sr.Count & " objek (" & Format$(usedH / 100#, "0.00") & " m).""}"
    Exit Function

ErrS:
    Dim em As String
    em = Err.Description
    On Error Resume Next
    If cmdStarted Then doc.EndCommandGroup
    doc.Unit = origUnit: doc.ReferencePoint = origRef
    EventsEnabled = True: Optimization = False
    ActiveWindow.Refresh: Application.Refresh
    AutoSusunCore = "{""ok"":false,""code"":""SUSUN_ERR"",""message"":""" & JsonEscape(em) & """}"
End Function

' -----------------------------------------------------------------------------
' ENTRY POINT 6: UNDO COMMAND GROUP TERAKHIR
' -----------------------------------------------------------------------------
Public Sub UndoLastCommandGroup()
    If ActiveDocument Is Nothing Then Exit Sub
    On Error Resume Next
    ActiveDocument.Undo 1
    ActiveWindow.Refresh
    Application.Refresh
    On Error GoTo 0
End Sub

' -----------------------------------------------------------------------------
' ENTRY POINTS 7..12: LOCAL DESKTOP BRIDGE (PowerShell COM HTTP Bridge)
' -----------------------------------------------------------------------------
Public Sub BridgeRunFromConfig()
    Dim iniPath As String, csvPath As String
    Dim baseSize As String, presetId As Long, sourceMode As Long
    Dim rollW As Double, gap As Double, splitMaxM As Double
    Dim nestMode As Long, rotPolicy As Long
    Dim addCutLabel As Boolean, altRot180 As Boolean
    Dim maxNamePct As Double, jsonOut As String

    iniPath = GetBridgeTempPath("intorma_bridge_cmd.ini")
    baseSize = ReadIniKey(iniPath, "BASE_SIZE", "L")
    presetId = CLng(ParseDoubleSafe(ReadIniKey(iniPath, "PRESET", "1"), 1))
    sourceMode = CLng(ParseDoubleSafe(ReadIniKey(iniPath, "SOURCE_MODE", "1"), 1))
    csvPath = ReadIniKey(iniPath, "CSV_PATH", GetBridgeTempPath("intorma_bridge_order.csv"))
    rollW = ParseDoubleSafe(ReadIniKey(iniPath, "ROLL_WIDTH", "155"), 155)
    gap = ParseDoubleSafe(ReadIniKey(iniPath, "GAP", "1"), 1)
    splitMaxM = ParseDoubleSafe(ReadIniKey(iniPath, "SPLIT_MAX_M", "0"), 0)
    nestMode = CLng(ParseDoubleSafe(ReadIniKey(iniPath, "NEST_MODE", "1"), 1))
    rotPolicy = CLng(ParseDoubleSafe(ReadIniKey(iniPath, "ROT_POLICY", "1"), 1))
    addCutLabel = (ReadIniKey(iniPath, "ADD_CUT_LABEL", "1") = "1")
    altRot180 = (ReadIniKey(iniPath, "ALT_ROT_180", "0") = "1")
    maxNamePct = IIf(presetId = 6, 0.58, 0.65)

    jsonOut = ExecutePipelineCore(baseSize, presetId, sourceMode, csvPath, "POLOS", _
                                  maxNamePct, addCutLabel, rollW, gap, nestMode, _
                                  rotPolicy, altRot180, splitMaxM, 0#, 0#, True)
    Call WriteBridgeResult(jsonOut)
End Sub

Public Sub BridgeApplyTag()
    Dim iniPath As String, tagName As String, sr As ShapeRange, s As Shape
    iniPath = GetBridgeTempPath("intorma_bridge_cmd.ini")
    tagName = Trim$(ReadIniKey(iniPath, "TAG_NAME", ""))
    If ActiveDocument Is Nothing Then
        Call WriteBridgeResult("{""ok"":false,""code"":""PF-01"",""message"":""Tidak ada dokumen CorelDRAW aktif.""}")
        Exit Sub
    End If
    If tagName = "" Then
        Call WriteBridgeResult("{""ok"":false,""code"":""EMPTY_TAG"",""message"":""TAG_NAME kosong.""}")
        Exit Sub
    End If
    Set sr = ActiveSelectionRange
    If sr.Count = 0 Then
        Call WriteBridgeResult("{""ok"":false,""code"":""PF-02"",""message"":""Pilih objek dulu di CorelDRAW.""}")
        Exit Sub
    End If
    For Each s In sr
        s.Name = tagName
    Next s
    Call WriteBridgeResult("{""ok"":true,""code"":""OK"",""count"":" & sr.Count & ",""message"":""" & sr.Count & " objek dinamai " & JsonEscape(tagName) & ".""}")
End Sub

Public Sub BridgePreFlight()
    Dim doc As Document, sr As ShapeRange
    Dim cNama As Long, cNomor As Long, cKecil As Long, cSize As Long, cDepan As Long
    Dim cMarker As Long, cPara As Long, cNonText As Long, cPC As Long, cPanel As Long
    Dim nonTextList As String, origUnit As cdrUnit, w As Double, h As Double, i As Long
    Dim modeStr As String, okFlag As String

    If ActiveDocument Is Nothing Then
        Call WriteBridgeResult("{""ok"":false,""code"":""PF-01"",""message"":""Buka dokumen CorelDRAW dulu.""}")
        Exit Sub
    End If
    Set doc = ActiveDocument
    Set sr = ActiveSelectionRange
    If sr.Count = 0 Then
        Call WriteBridgeResult("{""ok"":false,""code"":""PF-02"",""message"":""Seleksi grup MASTER jersey dulu.""}")
        Exit Sub
    End If

    origUnit = doc.Unit: doc.Unit = cdrCentimeter
    w = sr.SizeWidth: h = sr.SizeHeight
    For i = 1 To sr.Count
        Call ScanMasterRecursive(sr(i), cNama, cNomor, cKecil, cSize, cDepan, cMarker, _
                                 cPara, cNonText, cPC, cPanel, nonTextList)
    Next i
    doc.Unit = origUnit

    modeStr = IIf(cPanel > 0, "MULTI-PANEL", "FALLBACK_V2")
    okFlag = IIf(cNonText > 0, "false", "true")
    Call WriteBridgeResult("{""ok"":" & okFlag & ",""code"":""" & IIf(cNonText > 0, "PF-05", "READY") & _
                           """,""mode"":""" & modeStr & """,""panels"":" & cPanel & _
                           ",""widthCm"":" & Replace(Format$(w, "0.0"), ",", ".") & _
                           ",""heightCm"":" & Replace(Format$(h, "0.0"), ",", ".") & _
                           ",""tagNama"":" & cNama & ",""tagNomor"":" & cNomor & _
                           ",""tagNomorKecil"":" & cKecil & ",""powerClips"":" & cPC & _
                           ",""paragraphText"":" & cPara & ",""nonTextBlocked"":" & cNonText & _
                           ",""message"":""Scan selesai: " & modeStr & " (" & cPanel & " panel, " & cNonText & " non-text).""}")
End Sub

Public Sub BridgeExportCSV()
    Dim p As String
    On Error GoTo ECSV
    p = WriteCsvTemplateCore()
    Call WriteBridgeResult("{""ok"":true,""code"":""OK"",""path"":""" & JsonEscape(p) & """,""message"":""Template CSV disimpan: " & JsonEscape(p) & """}")
    Exit Sub
ECSV:
    Call WriteBridgeResult("{""ok"":false,""code"":""CSV_ERR"",""message"":""" & JsonEscape(Err.Description) & """}")
End Sub

Public Sub BridgeAutoSusun()
    Dim iniPath As String, rollW As Double, gap As Double
    iniPath = GetBridgeTempPath("intorma_bridge_cmd.ini")
    rollW = ParseDoubleSafe(ReadIniKey(iniPath, "ROLL_WIDTH", "155"), 155)
    gap = ParseDoubleSafe(ReadIniKey(iniPath, "GAP", "1"), 1)
    Call WriteBridgeResult(AutoSusunCore(rollW, gap))
End Sub

Public Sub BridgeUndo()
    If ActiveDocument Is Nothing Then
        Call WriteBridgeResult("{""ok"":false,""code"":""PF-01"",""message"":""Tidak ada dokumen aktif.""}")
        Exit Sub
    End If
    On Error GoTo EUndo
    ActiveDocument.Undo 1
    ActiveWindow.Refresh
    Application.Refresh
    Call WriteBridgeResult("{""ok"":true,""code"":""OK"",""message"":""Undo 1 langkah berhasil.""}")
    Exit Sub
EUndo:
    Call WriteBridgeResult("{""ok"":false,""code"":""UNDO_ERR"",""message"":""" & JsonEscape(Err.Description) & """}")
End Sub

' -----------------------------------------------------------------------------
' BRIDGE & JSON HELPERS
' -----------------------------------------------------------------------------
Private Function GetBridgeTempPath(ByVal fileName As String) As String
    Dim tmp As String
    tmp = Environ$("TEMP")
    If tmp = "" Then tmp = Environ$("TMP")
    If tmp = "" Then tmp = CorelScriptTools.GetTempFolder()
    If Right$(tmp, 1) <> "\" Then tmp = tmp & "\"
    GetBridgeTempPath = tmp & fileName
End Function

Private Function ReadIniKey(ByVal iniPath As String, ByVal keyName As String, ByVal fallback As String) As String
    Dim fNum As Integer, lineTxt As String, prefix As String
    prefix = UCase$(keyName) & "="
    ReadIniKey = fallback
    If Dir$(iniPath) = "" Then Exit Function
    fNum = FreeFile
    On Error GoTo RDone
    Open iniPath For Input As #fNum
    Do While Not EOF(fNum)
        Line Input #fNum, lineTxt
        If UCase$(Left$(Trim$(lineTxt), Len(prefix))) = prefix Then
            ReadIniKey = Mid$(Trim$(lineTxt), Len(prefix) + 1)
            Exit Do
        End If
    Loop
RDone:
    On Error Resume Next
    Close #fNum
End Function

Private Sub WriteBridgeResult(ByVal jsonText As String)
    Dim fNum As Integer, outPath As String
    mLastResultJson = jsonText
    outPath = GetBridgeTempPath("intorma_bridge_result.json")
    fNum = FreeFile
    On Error Resume Next
    Open outPath For Output As #fNum
    Print #fNum, jsonText
    Close #fNum
    On Error GoTo 0
End Sub

Private Function JsonEscape(ByVal s As String) As String
    Dim t As String
    t = Replace(s, "\", "\\")
    t = Replace(t, """", "\""")
    t = Replace(t, vbCrLf, " ")
    t = Replace(t, vbCr, " ")
    t = Replace(t, vbLf, " ")
    JsonEscape = t
End Function


' =============================================================================
' ENGINE 1: SCAN & LONGEST-MATCH TAG PARSER
' =============================================================================

Private Function DetectPanelKind(ByVal rawName As String) As String
    Dim nm As String
    nm = UCase$(Trim$(rawName))
    If InStr(nm, "PANEL_CELANA_BELAKANG") > 0 Then DetectPanelKind = "PANEL_CELANA_BELAKANG": Exit Function
    If InStr(nm, "PANEL_CELANA_DEPAN") > 0 Then DetectPanelKind = "PANEL_CELANA_DEPAN": Exit Function
    If InStr(nm, "PANEL_SAMPING_BELAKANG") > 0 Or InStr(nm, "PANEL_SAMPING_KANAN") > 0 Then DetectPanelKind = "PANEL_SAMPING_KANAN": Exit Function
    If InStr(nm, "PANEL_SAMPING_KIRI") > 0 Then DetectPanelKind = "PANEL_SAMPING_KIRI": Exit Function
    If InStr(nm, "PANEL_LENGAN_KANAN") > 0 Then DetectPanelKind = "PANEL_LENGAN_KANAN": Exit Function
    If InStr(nm, "PANEL_LENGAN_KIRI") > 0 Then DetectPanelKind = "PANEL_LENGAN_KIRI": Exit Function
    If InStr(nm, "PANEL_LENGAN_SET") > 0 Then DetectPanelKind = "PANEL_LENGAN_SET": Exit Function
    If InStr(nm, "PANEL_KERAH_POLO") > 0 Then DetectPanelKind = "PANEL_KERAH_POLO": Exit Function
    If InStr(nm, "PANEL_LABEL_SIZE") > 0 Then DetectPanelKind = "PANEL_LABEL_SIZE": Exit Function
    If InStr(nm, "PANEL_RIB_MANSET") > 0 Then DetectPanelKind = "PANEL_RIB_MANSET": Exit Function
    If InStr(nm, "PANEL_BELAKANG") > 0 Then DetectPanelKind = "PANEL_BELAKANG": Exit Function
    If InStr(nm, "PANEL_PLACKET") > 0 Then DetectPanelKind = "PANEL_PLACKET": Exit Function
    If InStr(nm, "PANEL_DEPAN") > 0 Then DetectPanelKind = "PANEL_DEPAN": Exit Function
    If InStr(nm, "PANEL_KERAH") > 0 Then DetectPanelKind = "PANEL_KERAH": Exit Function
    If InStr(nm, "PANEL_SAKU") > 0 Then DetectPanelKind = "PANEL_SAKU": Exit Function
    DetectPanelKind = ""
End Function

Private Function DetectTagKind(ByVal rawName As String) As String
    Dim nm As String
    nm = UCase$(Trim$(rawName))
    ' Longest-Match-First order
    If InStr(nm, "TAG_NOMOR_KECIL_KANAN") > 0 Then DetectTagKind = "TAG_NOMOR_KECIL": Exit Function
    If InStr(nm, "TAG_NOMOR_KECIL_KIRI") > 0 Then DetectTagKind = "TAG_NOMOR_KECIL": Exit Function
    If InStr(nm, "TAG_NOMOR_CELANA") > 0 Then DetectTagKind = "TAG_NOMOR_KECIL": Exit Function
    If InStr(nm, "TAG_NOMOR_KECIL") > 0 Then DetectTagKind = "TAG_NOMOR_KECIL": Exit Function
    If InStr(nm, "TAG_MARKER_SIZE") > 0 Then DetectTagKind = "TAG_MARKER_SIZE": Exit Function
    If InStr(nm, "TAG_NAMA_DEPAN") > 0 Then DetectTagKind = "TAG_NAMA_DEPAN": Exit Function
    If InStr(nm, "TAG_NAMA_LENGAN") > 0 Then DetectTagKind = "TAG_NAMA_DEPAN": Exit Function
    If InStr(nm, "TAG_NOMOR") > 0 Then DetectTagKind = "TAG_NOMOR": Exit Function
    If InStr(nm, "TAG_NAMA") > 0 Then DetectTagKind = "TAG_NAMA": Exit Function
    If InStr(nm, "TAG_SIZE") > 0 Then DetectTagKind = "TAG_SIZE": Exit Function
    DetectTagKind = ""
End Function

Private Sub ScanMasterRecursive(s As Shape, ByRef cNama As Long, ByRef cNomor As Long, _
                                ByRef cKecil As Long, ByRef cSize As Long, ByRef cDepan As Long, _
                                ByRef cMarker As Long, ByRef cPara As Long, ByRef cNonText As Long, _
                                ByRef cPC As Long, ByRef cPanel As Long, ByRef nonTextList As String)
    Dim tk As String, pk As String, i As Long, pc As PowerClip

    pk = DetectPanelKind(s.Name)
    If pk <> "" Then cPanel = cPanel + 1

    tk = DetectTagKind(s.Name)
    If tk <> "" Then
        If s.Type <> cdrTextShape Then
            cNonText = cNonText + 1
            nonTextList = nonTextList & "  - " & s.Name & " (bukan TextShape)" & vbCrLf
        Else
            If s.Text.Type = cdrParagraphText Then cPara = cPara + 1
        End If
        Select Case tk
            Case "TAG_NAMA": cNama = cNama + 1
            Case "TAG_NOMOR": cNomor = cNomor + 1
            Case "TAG_NOMOR_KECIL": cKecil = cKecil + 1
            Case "TAG_SIZE": cSize = cSize + 1
            Case "TAG_NAMA_DEPAN": cDepan = cDepan + 1
            Case "TAG_MARKER_SIZE": cMarker = cMarker + 1
        End Select
    End If

    If s.Type = cdrGroupShape Then
        For i = 1 To s.Shapes.Count
            Call ScanMasterRecursive(s.Shapes(i), cNama, cNomor, cKecil, cSize, cDepan, _
                                     cMarker, cPara, cNonText, cPC, cPanel, nonTextList)
        Next i
    End If

    On Error Resume Next
    Set pc = s.PowerClip
    If Err.Number = 0 And Not pc Is Nothing Then
        On Error GoTo 0
        cPC = cPC + 1
        For i = 1 To pc.Shapes.Count
            Call ScanMasterRecursive(pc.Shapes(i), cNama, cNomor, cKecil, cSize, cDepan, _
                                     cMarker, cPara, cNonText, cPC, cPanel, nonTextList)
        Next i
    Else
        Err.Clear
        On Error GoTo 0
    End If
End Sub

Private Sub CollectTopPanels(s As Shape, ByRef arr() As Shape, ByRef kinds() As String, ByRef cnt As Long)
    Dim pk As String, i As Long
    pk = DetectPanelKind(s.Name)
    If pk <> "" Then
        cnt = cnt + 1
        ReDim Preserve arr(1 To cnt)
        ReDim Preserve kinds(1 To cnt)
        Set arr(cnt) = s
        kinds(cnt) = pk
        Exit Sub
    End If
    If s.Type = cdrGroupShape Then
        For i = 1 To s.Shapes.Count
            Call CollectTopPanels(s.Shapes(i), arr, kinds, cnt)
        Next i
    End If
End Sub

' =============================================================================
' ENGINE 2: APPLY TAG RULES (14 SKENARIO + SENTINEL + GRP_* + AUTO-FIT 3 TINGKAT)
' =============================================================================

Private Sub ApplyItemTagsV3(s As Shape, ByRef item As OrderItem, _
                            ByVal maxNameW As Double, ByVal maxNumW As Double)
    Dim i As Long, pc As PowerClip, nm As String, tk As String
    nm = UCase$(Trim$(s.Name))

    ' Resolve effective text action considering MODE_TEKS & sentinel
    Dim effName As String, effNum As String, effSmall As String, effFront As String
    effName = ResolveFieldAction(item.PlayerName, item.ModeTeks, "NAMA", "")
    effNum = ResolveFieldAction(item.BackNum, item.ModeTeks, "NOMOR", "")
    effSmall = ResolveFieldAction(item.SmallNum, item.ModeTeks, "NOKCL", effNum)
    effFront = ResolveFieldAction(item.FrontName, item.ModeTeks, "DEPAN", "")

    ' Handle container group deletion (shadow/outline-safe!)
    If InStr(nm, "GRP_NAPUNG") > 0 And effName = "__DELETE__" Then
        s.Delete: Exit Sub
    End If
    If InStr(nm, "GRP_NOPUNG") > 0 And effNum = "__DELETE__" Then
        s.Delete: Exit Sub
    End If
    If InStr(nm, "GRP_NOKCL") > 0 And effSmall = "__DELETE__" Then
        s.Delete: Exit Sub
    End If
    If InStr(nm, "GRP_NAMA_DEPAN") > 0 And effFront = "__DELETE__" Then
        s.Delete: Exit Sub
    End If

    If s.Type = cdrGroupShape Then
        For i = s.Shapes.Count To 1 Step -1
            Call ApplyItemTagsV3(s.Shapes(i), item, maxNameW, maxNumW)
        Next i
    End If

    On Error Resume Next
    Set pc = s.PowerClip
    If Err.Number = 0 And Not pc Is Nothing Then
        On Error GoTo 0
        For i = pc.Shapes.Count To 1 Step -1
            Call ApplyItemTagsV3(pc.Shapes(i), item, maxNameW, maxNumW)
        Next i
    Else
        Err.Clear
        On Error GoTo 0
    End If

    If s.Type <> cdrTextShape Then Exit Sub
    tk = DetectTagKind(s.Name)

    Select Case tk
        Case "TAG_NAMA"
            Call ApplyTextAutoFit3(s, effName, maxNameW, True)
        Case "TAG_NOMOR"
            Call ApplyTextAutoFit3(s, effNum, maxNumW, False)
        Case "TAG_NOMOR_KECIL"
            Call ApplyTextAutoFit3(s, effSmall, maxNumW * 0.45, False)
        Case "TAG_NAMA_DEPAN"
            Call ApplyTextAutoFit3(s, effFront, maxNameW, True)
        Case "TAG_SIZE"
            Call ApplyTextAutoFit3(s, item.SizeLabel, 0, False)
        Case "TAG_MARKER_SIZE"
            Call ReplaceMarkerSizeSafe(s, item.SizeLabel)
    End Select
End Sub

Private Function ResolveFieldAction(ByVal rawVal As String, ByVal modeTeks As String, _
                                    ByVal fieldKind As String, ByVal fallbackVal As String) As String
    Dim t As String
    t = UCase$(Trim$(rawVal))

    ' Explicit sentinels always win
    If t = "-" Or t = "NONE" Or t = "NO" Or t = "KOSONG" Then
        ResolveFieldAction = "__DELETE__": Exit Function
    End If
    If t = "KEEP" Or t = "*" Then
        ResolveFieldAction = "__KEEP__": Exit Function
    End If

    If modeTeks = "POLOS_KEEP" Then
        ResolveFieldAction = "__KEEP__": Exit Function
    End If
    If modeTeks = "POLOS" Then
        If rawVal <> "" Then
            ResolveFieldAction = rawVal
        Else
            ResolveFieldAction = "__DELETE__"
        End If
        Exit Function
    End If

    If rawVal <> "" Then
        ResolveFieldAction = IIf(fieldKind = "NAMA" Or fieldKind = "DEPAN", UCase$(rawVal), rawVal)
        Exit Function
    End If

    ' Empty value handling by MODE_TEKS & field
    If fieldKind = "NOKCL" Then
        If modeTeks = "NAPUNG_ONLY" Then
            ResolveFieldAction = "__DELETE__"
        ElseIf fallbackVal = "__KEEP__" Or fallbackVal = "__DELETE__" Then
            ResolveFieldAction = fallbackVal
        ElseIf fallbackVal <> "" Then
            ResolveFieldAction = fallbackVal
        Else
            ResolveFieldAction = "__DELETE__"
        End If
    Else
        ResolveFieldAction = "__DELETE__"
    End If
End Function

' Auto-Fit 3 Tingkat:
'   1. TETAP (rawW <= maxW)
'   2. PROPORTIONAL_SCALE (ratio >= 0.68)
'   3. CONDENSED_HYBRID (ratio < 0.68 -> height clamped >= 68%)
Private Sub ApplyTextAutoFit3(s As Shape, ByVal actionVal As String, _
                              ByVal maxW As Double, ByVal isName As Boolean)
    If actionVal = "__KEEP__" Then Exit Sub
    If actionVal = "__DELETE__" Or Trim$(actionVal) = "" Then
        On Error Resume Next
        s.Delete
        On Error GoTo 0
        Exit Sub
    End If

    Dim origCX As Double, origCY As Double, origH As Double, ratio As Double
    origCX = s.CenterX
    origCY = s.CenterY
    origH = s.SizeHeight

    On Error Resume Next
    s.Text.Story.Text = actionVal
    On Error GoTo 0

    If maxW > 0 And s.SizeWidth > maxW And s.SizeWidth > 0 Then
        ratio = maxW / s.SizeWidth
        If isName And ratio < 0.68 Then
            ' CONDENSED_HYBRID: preserve legibility at min 68% height
            s.SetSize maxW, origH * 0.68
            If ratio < 0.4 Then
                Call AddWarning("Nama panjang '" & actionVal & "' dikompresi rasio " & Format$(ratio, "0.00") & " (pertimbangkan disingkat).")
            End If
        Else
            s.SetSize maxW, s.SizeHeight * ratio
        End If
    End If

    s.Move (origCX - s.CenterX), (origCY - s.CenterY)
End Sub

Private Sub ReplaceMarkerSizeSafe(s As Shape, ByVal newSize As String)
    Dim curTxt As String, outTxt As String
    Dim tokens() As String, i As Long
    curTxt = Trim$(s.Text.Story.Text)
    If curTxt = "" Then Exit Sub

    ' Check parenthesized size e.g. "(L)" -> "(XL)"
    If Left$(curTxt, 1) = "(" And Right$(curTxt, 1) = ")" Then
        s.Text.Story.Text = "(" & newSize & ")"
        Exit Sub
    End If

    ' Replace only trailing size token (e.g. "KANAN L" -> "KANAN XL")
    tokens = Split(curTxt, " ")
    i = UBound(tokens)
    If i >= 0 Then
        Dim trk As String, rnk As Long, exH As Double, nrm As String
        Call ParseSizeCode(tokens(i), nrm, trk, rnk, exH)
        If rnk <> 99 Then
            tokens(i) = newSize
            outTxt = Join(tokens, " ")
            s.Text.Story.Text = outTxt
        End If
    End If
End Sub

Private Function AttachCutLabel(outLayer As Layer, target As Shape, ByRef item As OrderItem, _
                                ByVal w As Double, ByVal h As Double) As Shape
    Dim infoLine As String, cutTxt As Shape
    infoLine = item.SizeLabel
    If item.BackNum <> "" And item.BackNum <> "-" Then infoLine = infoLine & "  #" & item.BackNum
    If item.PlayerName <> "" And item.PlayerName <> "-" Then infoLine = infoLine & "  " & UCase$(item.PlayerName)
    infoLine = infoLine & "  (" & Format$(w, "0.#") & "x" & Format$(h, "0.#") & "cm)"

    Set cutTxt = outLayer.CreateArtisticText(target.LeftX, target.BottomY - 0.75, infoLine)
    On Error Resume Next
    cutTxt.Text.Story.Font = "Arial"
    cutTxt.Text.Story.Size = 14
    cutTxt.Fill.UniformColor.CMYKAssign 0, 0, 0, 80
    cutTxt.Outline.SetNoOutline
    On Error GoTo 0
    cutTxt.Move (target.CenterX - cutTxt.CenterX), 0

    Dim sr As New ShapeRange
    sr.Add target: sr.Add cutTxt
    Set AttachCutLabel = sr.Group
    AttachCutLabel.Name = target.Name
End Function

' =============================================================================
' ENGINE 3: NESTING SKYLINE BOTTOM-LEFT & ORDERED SHELF
' =============================================================================

Private Function IsRot90Allowed(ByVal pKind As String, ByVal rotPolicy As Long) As Boolean
    Select Case rotPolicy
        Case 0: IsRot90Allowed = False
        Case 1
            IsRot90Allowed = (pKind = "PANEL_KERAH" Or pKind = "PANEL_KERAH_POLO" Or _
                              pKind = "PANEL_LABEL_SIZE" Or pKind = "PANEL_RIB_MANSET" Or _
                              pKind = "PANEL_PLACKET" Or pKind = "PANEL_SAKU")
        Case 2
            IsRot90Allowed = (pKind <> "PANEL_DEPAN" And pKind <> "PANEL_BELAKANG" And _
                              pKind <> "PANEL_SAMPING_KIRI" And pKind <> "PANEL_SAMPING_KANAN" And _
                              pKind <> "PANEL_CELANA_DEPAN" And pKind <> "PANEL_CELANA_BELAKANG")
        Case 3: IsRot90Allowed = True
    End Select
End Function

Private Function PackSkylineBL(ByRef rects() As PanelRect, ByVal n As Long, _
                               ByVal startX As Double, ByVal startY As Double, _
                               ByVal rollW As Double, ByVal gap As Double, _
                               ByRef exceedsCount As Long) As Double
    Dim i As Long, j As Long, tmp As PanelRect
    ' Sort descending height, then descending width
    For i = 1 To n - 1
        For j = i + 1 To n
            If rects(j).H > rects(i).H Or (rects(j).H = rects(i).H And rects(j).W > rects(i).W) Then
                tmp = rects(i): rects(i) = rects(j): rects(j) = tmp
            End If
        Next j
    Next i

    Dim sky() As SkySeg, skyCnt As Long
    skyCnt = 1
    ReDim sky(1 To 1)
    sky(1).X0 = gap
    sky(1).X1 = rollW - gap
    sky(1).Y = gap

    Dim maxY As Double
    maxY = gap

    For i = 1 To n
        Dim optsW(1 To 2) As Double, optsH(1 To 2) As Double, optsRot(1 To 2) As Boolean, optCnt As Long
        optCnt = 1
        optsW(1) = rects(i).W: optsH(1) = rects(i).H: optsRot(1) = False
        If rects(i).CanRot90 And Abs(rects(i).W - rects(i).H) > 0.1 Then
            optCnt = 2
            optsW(2) = rects(i).H: optsH(2) = rects(i).W: optsRot(2) = True
        End If

        Dim bestFound As Boolean, bestTopY As Double, bestBaseY As Double, bestX As Double
        Dim bestW As Double, bestH As Double, bestRot As Boolean
        bestFound = False

        Dim o As Long, si As Long, sk As Long
        For o = 1 To optCnt
            If optsW(o) <= (rollW - 2# * gap) + 0.01 Then
                For si = 1 To skyCnt
                    Dim x0 As Double, x1 As Double, baseY As Double, topY As Double
                    Dim cand As Long
                    For cand = 1 To 2
                        ' Kandidat 1 = rata kiri segmen, kandidat 2 = rata kanan ("mentok kanan").
                        If cand = 1 Then
                            x0 = sky(si).X0
                        Else
                            x0 = sky(si).X1 - optsW(o)
                        End If
                        If x0 >= gap - 0.01 And x0 <= (rollW - gap - optsW(o)) + 0.01 Then
                            If cand = 1 Or Abs(x0 - sky(si).X0) > 0.01 Then
                                x1 = x0 + optsW(o)

                                baseY = 0#
                                For sk = 1 To skyCnt
                                    If sky(sk).X1 <= x0 + 0.01 Then
                                        ' skip left
                                    ElseIf sky(sk).X0 >= x1 - 0.01 Then
                                        Exit For
                                    Else
                                        If sky(sk).Y > baseY Then baseY = sky(sk).Y
                                    End If
                                Next sk

                                topY = baseY + optsH(o)
                                If (Not bestFound) Or (topY < bestTopY - 0.01) Or (Abs(topY - bestTopY) <= 0.01 And x0 < bestX) Then
                                    bestFound = True
                                    bestTopY = topY: bestBaseY = baseY: bestX = x0
                                    bestW = optsW(o): bestH = optsH(o): bestRot = optsRot(o)
                                End If
                            End If
                        End If
                    Next cand
                Next si
            End If
        Next o

        If Not bestFound Then
            exceedsCount = exceedsCount + 1
            bestX = gap
            bestBaseY = maxY
            bestW = rects(i).W: bestH = rects(i).H: bestRot = False
        End If

        If bestRot Then rects(i).ShapeRef.Rotate 90#
        rects(i).ShapeRef.SetPosition startX + bestX, startY - bestBaseY

        If (bestBaseY + bestH + gap) > maxY Then maxY = bestBaseY + bestH + gap

        ' Update skyline segments
        Dim newX0 As Double, newX1 As Double, newY As Double
        newX0 = bestX
        newX1 = bestX + bestW + gap
        If newX1 > rollW - gap Then newX1 = rollW - gap
        newY = bestBaseY + bestH + gap

        Dim tmpSky() As SkySeg, tCnt As Long
        tCnt = 0
        For si = 1 To skyCnt
            If sky(si).X1 <= newX0 + 0.01 Or sky(si).X0 >= newX1 - 0.01 Then
                tCnt = tCnt + 1: ReDim Preserve tmpSky(1 To tCnt): tmpSky(tCnt) = sky(si)
            Else
                If sky(si).X0 < newX0 - 0.01 Then
                    tCnt = tCnt + 1: ReDim Preserve tmpSky(1 To tCnt)
                    tmpSky(tCnt).X0 = sky(si).X0: tmpSky(tCnt).X1 = newX0: tmpSky(tCnt).Y = sky(si).Y
                End If
                If sky(si).X1 > newX1 + 0.01 Then
                    tCnt = tCnt + 1: ReDim Preserve tmpSky(1 To tCnt)
                    tmpSky(tCnt).X0 = newX1: tmpSky(tCnt).X1 = sky(si).X1: tmpSky(tCnt).Y = sky(si).Y
                End If
            End If
        Next si
        tCnt = tCnt + 1: ReDim Preserve tmpSky(1 To tCnt)
        tmpSky(tCnt).X0 = newX0: tmpSky(tCnt).X1 = newX1: tmpSky(tCnt).Y = newY

        ' Sort & merge tmpSky
        Dim sTmp As SkySeg
        For si = 1 To tCnt - 1
            For sk = si + 1 To tCnt
                If tmpSky(sk).X0 < tmpSky(si).X0 Then
                    sTmp = tmpSky(si): tmpSky(si) = tmpSky(sk): tmpSky(sk) = sTmp
                End If
            Next sk
        Next si

        skyCnt = 0
        For si = 1 To tCnt
            If tmpSky(si).X1 - tmpSky(si).X0 > 0.01 Then
                If skyCnt > 0 And Abs(sky(skyCnt).Y - tmpSky(si).Y) <= 0.01 And Abs(sky(skyCnt).X1 - tmpSky(si).X0) <= 0.01 Then
                    sky(skyCnt).X1 = tmpSky(si).X1
                Else
                    skyCnt = skyCnt + 1
                    ReDim Preserve sky(1 To skyCnt)
                    sky(skyCnt) = tmpSky(si)
                End If
            End If
        Next si
    Next i

    PackSkylineBL = maxY
End Function

Private Function PackOrderedShelf(ByRef rects() As PanelRect, ByVal n As Long, _
                                  ByRef items() As OrderItem, _
                                  ByVal startX As Double, ByVal startY As Double, _
                                  ByVal rollW As Double, ByVal gap As Double, _
                                  ByVal sortBySize As Boolean, ByRef exceedsCount As Long) As Double
    Dim i As Long, j As Long, tmp As PanelRect
    If sortBySize Then
        For i = 1 To n - 1
            For j = i + 1 To n
                If items(rects(j).ItemIdx).SizeRank < items(rects(i).ItemIdx).SizeRank Then
                    tmp = rects(i): rects(i) = rects(j): rects(j) = tmp
                End If
            Next j
        Next i
    End If

    Dim curX As Double, curY As Double, rowMaxH As Double, maxY As Double
    curX = gap: curY = gap: rowMaxH = 0: maxY = gap

    For i = 1 To n
        If (rects(i).W + 2# * gap) > rollW Then exceedsCount = exceedsCount + 1
        If (curX > gap + 0.01) And ((curX + rects(i).W + gap) > rollW) Then
            curX = gap
            curY = curY + rowMaxH + gap
            rowMaxH = 0
        End If
        rects(i).ShapeRef.SetPosition startX + curX, startY - curY
        curX = curX + rects(i).W + gap
        If rects(i).H > rowMaxH Then rowMaxH = rects(i).H
        If (curY + rects(i).H + gap) > maxY Then maxY = curY + rects(i).H + gap
    Next i

    PackOrderedShelf = maxY
End Function


' -----------------------------------------------------------------------------
' v3.1 NESTING EXTENSIONS: SET RINGKAS (1 BARIS) & SPLIT BATCH PER PANJANG ROLL
' -----------------------------------------------------------------------------
Private Function PackSetRingkas(ByRef rects() As PanelRect, ByVal n As Long, _
                                ByRef items() As OrderItem, ByVal itemCount As Long, _
                                ByVal startX As Double, ByVal startY As Double, _
                                ByVal rollW As Double, ByVal gap As Double, _
                                ByRef exceedsCount As Long) As Double
    Dim it As Long, i As Long
    Dim curY As Double, looseCount As Long
    Dim loose() As PanelRect
    curY = gap: looseCount = 0

    For it = 1 To itemCount
        Dim sumW As Double, rowH As Double, grpCnt As Long
        sumW = gap: rowH = 0#: grpCnt = 0
        For i = 1 To n
            If rects(i).ItemIdx = it Then
                grpCnt = grpCnt + 1
                sumW = sumW + rects(i).W + gap
                If rects(i).H > rowH Then rowH = rects(i).H
            End If
        Next i
        If grpCnt > 0 Then
            If sumW <= rollW + 0.01 Then
                Dim curX As Double
                curX = gap
                For i = 1 To n
                    If rects(i).ItemIdx = it Then
                        rects(i).ShapeRef.SetPosition startX + curX, startY - curY
                        curX = curX + rects(i).W + gap
                    End If
                Next i
                curY = curY + rowH + gap
            Else
                For i = 1 To n
                    If rects(i).ItemIdx = it Then
                        looseCount = looseCount + 1
                        ReDim Preserve loose(1 To looseCount)
                        loose(looseCount) = rects(i)
                    End If
                Next i
            End If
        End If
    Next it

    If looseCount > 0 Then
        Dim extraH As Double
        extraH = PackSkylineBL(loose, looseCount, startX, startY - curY + gap, rollW, gap, exceedsCount)
        curY = curY + extraH
    End If

    PackSetRingkas = curY
End Function

Private Function PackWithBatchSplit(doc As Document, baseLayer As Layer, ByVal baseLayerName As String, _
                                    ByRef rects() As PanelRect, ByVal n As Long, _
                                    ByRef items() As OrderItem, ByVal itemCount As Long, _
                                    ByVal startX As Double, ByVal startY As Double, _
                                    ByVal rollW As Double, ByVal gap As Double, _
                                    ByVal nestMode As Long, ByVal splitMaxM As Double, _
                                    ByRef exceedsCount As Long, ByRef pageCount As Long, _
                                    ByVal totalNetAreaCm2 As Double) As Double
    Dim totalLen As Double, i As Long
    If nestMode = 1 Then
        totalLen = PackSkylineBL(rects, n, startX, startY, rollW, gap, exceedsCount)
    ElseIf nestMode = 2 Then
        totalLen = PackOrderedShelf(rects, n, items, startX, startY, rollW, gap, True, exceedsCount)
    Else
        totalLen = PackSetRingkas(rects, n, items, itemCount, startX, startY, rollW, gap, exceedsCount)
    End If
    If totalLen < 1# Then totalLen = 1#

    Dim maxCm As Double
    maxCm = splitMaxM * 100#
    pageCount = 1
    If maxCm > 10# And totalLen > maxCm Then
        pageCount = CLng(Int((totalLen - 0.01) / maxCm)) + 1
        Dim pg As Long
        For pg = 1 To pageCount
            Dim bandTop As Double, bandBottom As Double
            bandTop = startY - (pg - 1) * maxCm
            bandBottom = bandTop - maxCm
            Dim guide As Shape
            Set guide = baseLayer.CreateRectangle2(startX, bandBottom, rollW, maxCm)
            guide.Name = "ROLL_GUIDE_HAL_" & pg
            guide.Fill.ApplyNoFill
            guide.Outline.Width = 0.05
            guide.Outline.Color.CMYKAssign 100, 0, 0, 0
            guide.OrderToBack

            Dim lbl As Shape
            Set lbl = baseLayer.CreateArtisticText(startX, bandTop + 1.8, _
                baseLayerName & " | HAL " & pg & "/" & pageCount & " | Max " & Format$(splitMaxM, "0.#") & " m")
            lbl.Name = "ROLL_BATCH_LABEL_" & pg
            On Error Resume Next
            lbl.Text.Story.Font = "Arial"
            lbl.Text.Story.Size = 26
            lbl.Fill.UniformColor.CMYKAssign 100, 0, 0, 0
            lbl.Outline.SetNoOutline
            On Error GoTo 0
        Next pg
    Else
        Dim frameShape As Shape
        Set frameShape = baseLayer.CreateRectangle2(startX, startY - totalLen, rollW, totalLen)
        frameShape.Name = "ROLL_GUIDE_FRAME"
        frameShape.Fill.ApplyNoFill
        frameShape.Outline.Width = 0.05
        frameShape.Outline.Color.CMYKAssign 100, 0, 0, 0
        frameShape.OrderToBack
    End If

    Dim effPct As Double
    effPct = 0#
    If (rollW * totalLen) > 0 Then effPct = (totalNetAreaCm2 / (rollW * totalLen)) * 100#

    Dim summaryStr As String
    summaryStr = "in.torma Jersey Studio v3.1  |  Roll " & Format$(rollW, "0.#") & " cm  |  " & _
                 "Order: " & itemCount & " pcs (" & n & " panel)  |  " & _
                 "Panjang: " & Format$(totalLen, "0.0") & " cm (" & Format$(totalLen / 100#, "0.00") & " m)  |  " & _
                 "Efisiensi: " & Format$(effPct, "0.0") & "%  |  Hal: " & pageCount
    If mRejectCount > 0 Then summaryStr = summaryStr & "  |  Reject: " & mRejectCount
    If exceedsCount > 0 Then summaryStr = summaryStr & "  |  OVER_ROLL: " & exceedsCount

    Dim summaryTxt As Shape
    Set summaryTxt = baseLayer.CreateArtisticText(startX, startY + 4.2, summaryStr)
    summaryTxt.Name = "ROLL_SUMMARY_TEXT"
    On Error Resume Next
    summaryTxt.Text.Story.Font = "Arial"
    summaryTxt.Text.Story.Size = 30
    summaryTxt.Fill.UniformColor.CMYKAssign 100, 0, 0, 0
    summaryTxt.Outline.SetNoOutline
    On Error GoTo 0

    PackWithBatchSplit = totalLen
End Function

' =============================================================================
' ENGINE 4: CSV v3.0 PARSER, SIZE TRACK (ADULT/KIDS) & HELPERS
' =============================================================================

Private Function LoadOrdersFromCSV_V3(ByVal path As String, ByRef items() As OrderItem) As Long
    Dim fNum As Integer, lineTxt As String, delim As String, cols() As String
    Dim rowNo As Long, count As Long, k As Long
    Dim idxSize As Long, idxName As Long, idxNum As Long, idxSmall As Long
    Dim idxFront As Long, idxQty As Long, idxMode As Long, idxVar As Long
    Dim idxOW As Long, idxOH As Long, idxNote As Long
    idxSize = 0: idxName = 1: idxNum = 2: idxSmall = 3: idxFront = 4: idxQty = 5
    idxMode = -1: idxVar = -1: idxOW = -1: idxOH = -1: idxNote = -1

    fNum = FreeFile
    On Error GoTo FE
    Open path For Input As #fNum
    rowNo = 0: count = 0

    Do While Not EOF(fNum)
        Line Input #fNum, lineTxt
        rowNo = rowNo + 1
        If rowNo = 1 Then
            If Left$(lineTxt, 3) = Chr$(239) & Chr$(187) & Chr$(191) Then lineTxt = Mid$(lineTxt, 4)
            delim = DetectDelimiter(lineTxt)
            cols = SplitCSVLine(lineTxt, delim)
            If UBound(cols) >= 0 Then
                Dim h0 As String
                h0 = UCase$(Trim$(cols(0)))
                If h0 = "SIZE" Or h0 = "UKURAN" Or h0 = "SZ" Then
                    ' Map headers by synonym
                    idxName = -1: idxNum = -1: idxSmall = -1: idxFront = -1: idxQty = -1
                    Dim c As Long
                    For c = LBound(cols) To UBound(cols)
                        Select Case UCase$(Trim$(cols(c)))
                            Case "SIZE", "UKURAN", "SZ": idxSize = c
                            Case "NAMA", "NAPUNG", "NAMA_PUNGGUNG": idxName = c
                            Case "NOMOR", "NOPUNG", "NO_PUNGGUNG": idxNum = c
                            Case "NOMOR_KECIL", "NOKCL", "NO_DADA", "NO_KECIL": idxSmall = c
                            Case "NAMA_DEPAN": idxFront = c
                            Case "QTY", "JUMLAH": idxQty = c
                            Case "MODE_TEKS": idxMode = c
                            Case "VARIAN", "TIPE", "MODEL": idxVar = c
                            Case "OVERRIDE_W": idxOW = c
                            Case "OVERRIDE_H": idxOH = c
                            Case "CATATAN": idxNote = c
                        End Select
                    Next c
                    GoTo NextR
                End If
            End If
        End If

        lineTxt = Trim$(lineTxt)
        If lineTxt = "" Or Left$(lineTxt, 1) = "#" Then GoTo NextR

        cols = SplitCSVLine(lineTxt, delim)
        If idxSize < 0 Or idxSize > UBound(cols) Then
            Call AddReject(rowNo, "Kolom SIZE tidak ada")
            GoTo NextR
        End If

        Dim rawSz As String, normSz As String, trk As String, rnk As Long, exH As Double
        rawSz = Trim$(cols(idxSize))
        Call ParseSizeCode(rawSz, normSz, trk, rnk, exH)
        If rnk = 99 Then
            Call AddReject(rowNo, "Size tidak dikenal: '" & rawSz & "'")
            GoTo NextR
        End If

        Dim qty As Long
        qty = 1
        If idxQty >= 0 And idxQty <= UBound(cols) Then
            If Trim$(cols(idxQty)) <> "" Then qty = CLng(ParseDoubleSafe(cols(idxQty), 1))
        End If
        If qty < 1 Then qty = 1
        If qty > 200 Then
            qty = 200
            Call AddWarning("Baris #" & rowNo & ": QTY dibatasi maks 200.")
        End If

        For k = 1 To qty
            count = count + 1
            ReDim Preserve items(1 To count)
            items(count).RowNum = rowNo
            items(count).SizeRaw = rawSz
            items(count).SizeLabel = normSz
            items(count).Track = trk
            items(count).SizeRank = rnk
            items(count).ExtraH = exH
            If idxName >= 0 And idxName <= UBound(cols) Then items(count).PlayerName = Trim$(cols(idxName))
            If idxNum >= 0 And idxNum <= UBound(cols) Then items(count).BackNum = Trim$(cols(idxNum))
            If idxSmall >= 0 And idxSmall <= UBound(cols) Then items(count).SmallNum = Trim$(cols(idxSmall))
            If idxFront >= 0 And idxFront <= UBound(cols) Then items(count).FrontName = Trim$(cols(idxFront))
            items(count).ModeTeks = "AUTO"
            If idxMode >= 0 And idxMode <= UBound(cols) Then
                If Trim$(cols(idxMode)) <> "" Then items(count).ModeTeks = UCase$(Trim$(cols(idxMode)))
            End If
            If idxVar >= 0 And idxVar <= UBound(cols) Then items(count).VariantName = UCase$(Trim$(cols(idxVar)))
            If idxOW >= 0 And idxOW <= UBound(cols) Then items(count).OverrideW = ParseDoubleSafe(cols(idxOW), 0)
            If idxOH >= 0 And idxOH <= UBound(cols) Then items(count).OverrideH = ParseDoubleSafe(cols(idxOH), 0)
            If idxNote >= 0 And idxNote <= UBound(cols) Then items(count).NoteText = Trim$(cols(idxNote))
        Next k
NextR:
    Loop
    Close #fNum
    LoadOrdersFromCSV_V3 = count
    Exit Function
FE:
    On Error Resume Next
    Close #fNum
    LoadOrdersFromCSV_V3 = 0
End Function

Private Function LoadOrdersFromInline_V3(ByVal raw As String, ByRef items() As OrderItem) As Long
    Dim parts() As String, fields() As String, i As Long, count As Long
    Dim normSz As String, trk As String, rnk As Long, exH As Double

    parts = Split(raw, "/")
    count = 0
    For i = LBound(parts) To UBound(parts)
        If Trim$(parts(i)) = "" Then GoTo NextI
        fields = Split(Trim$(parts(i)), ":")
        Call ParseSizeCode(fields(0), normSz, trk, rnk, exH)
        If rnk = 99 Then
            Call AddReject(i + 1, "Size tidak dikenal: '" & fields(0) & "'")
            GoTo NextI
        End If
        count = count + 1
        ReDim Preserve items(1 To count)
        items(count).RowNum = i + 1
        items(count).SizeLabel = normSz
        items(count).Track = trk
        items(count).SizeRank = rnk
        items(count).ExtraH = exH
        items(count).ModeTeks = "AUTO"
        If UBound(fields) >= 1 Then items(count).PlayerName = Trim$(fields(1))
        If UBound(fields) >= 2 Then items(count).BackNum = Trim$(fields(2))
        If UBound(fields) >= 3 Then items(count).SmallNum = Trim$(fields(3))
        If UBound(fields) >= 4 Then items(count).FrontName = Trim$(fields(4))
NextI:
    Next i
    LoadOrdersFromInline_V3 = count
End Function

Private Function LoadOrdersFromSizeQty_V3(ByVal raw As String, ByVal modeDef As String, _
                                          ByRef items() As OrderItem) As Long
    Dim parts() As String, kv() As String, i As Long, k As Long, qty As Long, count As Long
    Dim normSz As String, trk As String, rnk As Long, exH As Double
    parts = Split(raw, ",")
    count = 0
    For i = LBound(parts) To UBound(parts)
        kv = Split(Trim$(parts(i)), ":")
        If UBound(kv) >= 1 Then
            Call ParseSizeCode(kv(0), normSz, trk, rnk, exH)
            qty = CLng(ParseDoubleSafe(kv(1), 0))
            If rnk <> 99 And qty > 0 Then
                If qty > 200 Then qty = 200
                For k = 1 To qty
                    count = count + 1
                    ReDim Preserve items(1 To count)
                    items(count).RowNum = i + 1
                    items(count).SizeLabel = normSz
                    items(count).Track = trk
                    items(count).SizeRank = rnk
                    items(count).ExtraH = exH
                    items(count).ModeTeks = modeDef
                Next k
            End If
        End If
    Next i
    LoadOrdersFromSizeQty_V3 = count
End Function

Private Sub ParseSizeCode(ByVal raw As String, ByRef normSize As String, _
                          ByRef track As String, ByRef rank As Long, ByRef extraH As Double)
    Dim t As String, plusPos As Long
    t = UCase$(Replace(Trim$(raw), " ", ""))
    extraH = 0#
    plusPos = InStr(t, "+")
    If plusPos > 0 Then
        Dim ext As String
        ext = Mid$(t, plusPos + 1)
        ext = Replace(ext, "P", "")
        ext = Replace(ext, "CM", "")
        extraH = ParseDoubleSafe(ext, 0#)
        t = Left$(t, plusPos - 1)
    End If

    Select Case t
        Case "XXL": t = "2XL"
        Case "XXXL": t = "3XL"
        Case "XXXXL": t = "4XL"
        Case "XXXXXL": t = "5XL"
        Case "XXXXXXL": t = "6XL"
        Case "ANAK_S": t = "K4"
        Case "ANAK_M": t = "K6"
        Case "ANAK_L": t = "K8"
        Case "ANAK_XL": t = "K10"
    End Select

    normSize = t
    Select Case t
        Case "XXS": track = "ADULT": rank = 0
        Case "XS": track = "ADULT": rank = 1
        Case "S": track = "ADULT": rank = 2
        Case "M": track = "ADULT": rank = 3
        Case "L": track = "ADULT": rank = 4
        Case "XL": track = "ADULT": rank = 5
        Case "2XL": track = "ADULT": rank = 6
        Case "3XL": track = "ADULT": rank = 7
        Case "4XL": track = "ADULT": rank = 8
        Case "5XL": track = "ADULT": rank = 9
        Case "6XL": track = "ADULT": rank = 10
        Case "K2": track = "KIDS": rank = 0
        Case "K4": track = "KIDS": rank = 1
        Case "K6": track = "KIDS": rank = 2
        Case "K8": track = "KIDS": rank = 3
        Case "K10": track = "KIDS": rank = 4
        Case "K12": track = "KIDS": rank = 5
        Case Else: track = "UNKNOWN": rank = 99
    End Select
End Sub

Private Function DetectSizeToken(ByVal objName As String) As String
    Dim toks() As String, t As String, i As Long
    Dim nrm As String, trk As String, rnk As Long, exH As Double
    t = Replace(Replace(Replace(UCase$(objName), "_", " "), "-", " "), "/", " ")
    toks = Split(t, " ")
    For i = LBound(toks) To UBound(toks)
        Call ParseSizeCode(toks(i), nrm, trk, rnk, exH)
        If rnk <> 99 Then DetectSizeToken = nrm: Exit Function
    Next i
    DetectSizeToken = ""
End Function

Private Function CheckDuplicateBackNumbers(ByRef items() As OrderItem, ByVal cnt As Long) As String
    Dim i As Long, j As Long, res As String, seen As String
    res = "": seen = "|"
    For i = 1 To cnt
        Dim num As String
        num = Trim$(items(i).BackNum)
        If num <> "" And num <> "-" And UCase$(num) <> "NONE" And UCase$(num) <> "KEEP" Then
            For j = i + 1 To cnt
                If Trim$(items(j).BackNum) = num And InStr(seen, "|" & num & "|") = 0 Then
                    seen = seen & num & "|"
                    res = res & "  - Nomor #" & num & " dipakai lebih dari 1x" & vbCrLf
                    Exit For
                End If
            Next j
        End If
    Next i
    CheckDuplicateBackNumbers = res
End Function

Private Function FindVariantMaster(doc As Document, ByVal varName As String, _
                                   ByVal szLbl As String, ByVal baseSz As String) As Shape
    Dim s As Shape, targetA As String, targetB As String
    targetA = UCase$("MASTER_" & varName & "_" & baseSz)
    targetB = UCase$("MASTER_" & varName)
    For Each s In doc.ActivePage.Shapes
        If UCase$(s.Name) = targetA Or UCase$(s.Name) = targetB Then
            Set FindVariantMaster = s
            Exit Function
        End If
    Next s
    Set FindVariantMaster = Nothing
End Function

Private Sub SetOutlineScaleRecursive(s As Shape, ByVal enabled As Boolean)
    Dim i As Long, pc As PowerClip
    If s.Type = cdrGroupShape Then
        For i = 1 To s.Shapes.Count
            Call SetOutlineScaleRecursive(s.Shapes(i), enabled)
        Next i
    Else
        On Error Resume Next
        If s.Outline.Type <> cdrNoOutline Then s.Outline.ScaleWithObject = enabled
        Set pc = s.PowerClip
        If Err.Number = 0 And Not pc Is Nothing Then
            On Error GoTo 0
            For i = 1 To pc.Shapes.Count
                Call SetOutlineScaleRecursive(pc.Shapes(i), enabled)
            Next i
        Else
            Err.Clear
            On Error GoTo 0
        End If
    End If
End Sub

Private Function SplitCSVLine(ByVal lineTxt As String, ByVal delim As String) As String()
    Dim res() As String, i As Long, ch As String, cur As String, inQ As Boolean, idx As Long
    ReDim res(0 To 0)
    idx = 0: cur = "": inQ = False
    For i = 1 To Len(lineTxt)
        ch = Mid$(lineTxt, i, 1)
        If ch = """" Then
            inQ = Not inQ
        ElseIf ch = delim And Not inQ Then
            res(idx) = Trim$(cur): idx = idx + 1
            ReDim Preserve res(0 To idx): cur = ""
        Else
            cur = cur & ch
        End If
    Next i
    res(idx) = Trim$(cur)
    SplitCSVLine = res
End Function

Private Function DetectDelimiter(ByVal headerLine As String) As String
    Dim cS As Long, cC As Long, cT As Long
    cS = Len(headerLine) - Len(Replace(headerLine, ";", ""))
    cC = Len(headerLine) - Len(Replace(headerLine, ",", ""))
    cT = Len(headerLine) - Len(Replace(headerLine, vbTab, ""))
    If cS >= cC And cS >= cT And cS > 0 Then
        DetectDelimiter = ";"
    ElseIf cT >= cC And cT > 0 Then
        DetectDelimiter = vbTab
    Else
        DetectDelimiter = ","
    End If
End Function

Private Function BuildSafePieceName(ByRef item As OrderItem, ByVal idx As Long) As String
    Dim nm As String
    nm = Replace(Replace(Replace(UCase$(item.PlayerName), " ", ""), "'", ""), ".", "")
    nm = Replace(nm, "-", "")
    BuildSafePieceName = "JERSEY_" & item.SizeLabel & _
                         IIf(item.BackNum <> "" And item.BackNum <> "-", "_" & item.BackNum, "") & _
                         IIf(nm <> "" And nm <> "-", "_" & nm, "") & _
                         "_" & Format$(idx, "00")
End Function

Private Function ParseDoubleSafe(ByVal txt As String, ByVal fallback As Double) As Double
    Dim decSep As String, cleaned As String
    cleaned = Trim$(txt)
    If cleaned = "" Then ParseDoubleSafe = fallback: Exit Function
    decSep = Mid$(CStr(1.5), 2, 1)
    cleaned = Replace(Replace(cleaned, ",", decSep), ".", decSep)
    If IsNumeric(cleaned) Then ParseDoubleSafe = CDbl(cleaned) Else ParseDoubleSafe = fallback
End Function

Private Sub AddReject(ByVal rowNo As Long, ByVal reason As String)
    mRejectCount = mRejectCount + 1
    mRejectLog = mRejectLog & "Baris " & rowNo & ": " & reason & vbCrLf
End Sub

Private Sub AddWarning(ByVal reason As String)
    mWarnCount = mWarnCount + 1
    mWarnLog = mWarnLog & "- " & reason & vbCrLf
End Sub

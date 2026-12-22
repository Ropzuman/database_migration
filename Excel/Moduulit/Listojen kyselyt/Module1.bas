Option Explicit

Public CheckOK As Boolean
Public PHStart As Long
Public PHEnd As Long
Public PFStart As Long
Public PFEnd As Long
Public DocStart As Long
Public DocEnd As Long
Public Sarakkeita As Long
Public RMAX As Long
Public POSheet As String
Public HideLINKING As Boolean
Public AddFooter As Boolean
' Dokumentin metatiedot kapseloitu UDT:hen — vältetään globaalin nimiavaruuden saastuminen
Type DocumentMetadata
    Contract   As String
    Mill       As String
    DepartName As String
    Customer   As String
    Project    As String
    ProjNo     As String
    ProjName   As String
    Munit      As String
    Manager    As String
    DocNo      As String
    MetsoDocNo As String
    DocName    As String
    DocName1   As String
    DocName2   As String
    DocName3   As String
    Path       As String
    File       As String
    Date       As String
    Rev        As String
    RevID      As String
    RevDate    As String
    Status     As String
End Type

Public DocInfo As DocumentMetadata
Public DIRevArr() As String  ' Dynaaminen taulukko ei voi olla UDT-jäsen VBA:ssa

' Suojaus silmukoiden iteraatioille estääkseen ikuiset silmukat
Public Const MAX_EXCEL_COLUMNS As Long = 16384
Private baselineRun As String
Private fetchedRows As Long, fetchedChoice As Long
Private fetchedPath As String, fetchedSQL As String, fetchedMeta As String
Private Const FORCE_DAO_DB2 As Boolean = False
Private Const REUSE_DAO_DB2 As Boolean = True
Private Const DIRECT_TEMPLATE As Boolean = True
Private fetchFailed As Boolean
Private oldLinks As Boolean

'''
' Module1.vba - Päälogiikka Kytkentälista Excel-makrojärjestelmälle.
' Käsittelee datan haun Accessista, tarkistukset ja tulosteen generoinnin.
'''

' Suorituskyky/UX-tila (minimoi näytön välkkymisen ja nopeuttaa makroja)
Private prevScreenUpdating As Boolean
Private prevCalculation As XlCalculation
Private prevEnableEvents As Boolean
Private prevDisplayAlerts As Boolean
Private prevDisplayStatusBar As Boolean
Private prevPrint As Boolean, prevStatus As Variant, savedState As Boolean
' False pakottaa version 1.1 lohkokopioinnin vertailua varten.
Private Const FAST_SINGLE_ROW As Boolean = True
' False palauttaa version 1.2 soluluvun. Kirjoitus pysyy aina solukohtaisena.
Private Const READ_DB1_BATCH As Boolean = True
#If Win64 Then
Private Const BATCH_ROWS As Long = 2048
Private Const HOST_BITS As String = "64"
#Else
Private Const BATCH_ROWS As Long = 512
Private Const HOST_BITS As String = "32"
#End If

Private Function PlanSingleRow(ByVal tpl As Worksheet, ByVal db As Worksheet, _
    ByVal widthDB As Long, ByRef cols() As Long, ByRef deletedCol As Long, _
    ByRef reason As String) As Boolean
  Dim j As Long, k As Long, marker As String, cell As Range, note As Comment
  Dim content As Range, merged As Variant
  reason = "disabled"
  If Not FAST_SINGLE_ROW Then Exit Function
  reason = "layout"
  If DocStart <> DocEnd Or RMAX <> 1 Or Sarakkeita < 1 Or HideLINKING Then Exit Function
  On Error GoTo Unsupported
  Set content = tpl.Cells(DocStart, 1).Resize(1, Sarakkeita)
  merged = content.MergeCells
  If IsNull(merged) Then Exit Function
  If merged Then Exit Function
  If content.FormatConditions.Count > 0 Or content.Hyperlinks.Count > 0 Then Exit Function
  If content.EntireRow.Hidden Then Exit Function
  If tpl.Cells(DocStart, tpl.Columns.Count).End(xlToLeft).Column > Sarakkeita Then Exit Function
  ReDim cols(1 To Sarakkeita)
  For j = 1 To Sarakkeita
    reason = "field_" & j
    Set cell = content.Cells(1, j)
    If cell.HasFormula Then Exit Function
    marker = CStr(cell.Value)
    If Left$(marker, 2) <> "££" Then Exit Function
    Set note = cell.Comment
    If note Is Nothing Then Exit Function
    If Left$(note.Text, 2) <> "1:" Then Exit Function
    k = CLng(Mid$(note.Text, 3))
    If k < 1 Or k > widthDB Then Exit Function
    If StrComp(Trim$(Mid$(marker, 3)), CStr(db.Cells(1, k).Value), vbTextCompare) <> 0 Then Exit Function
    cols(j) = k
    If marker = "££Deleted" Then
      If deletedCol <> 0 Then Exit Function
      deletedCol = j
    End If
  Next j
  reason = "OK"
  PlanSingleRow = True
  Exit Function
Unsupported:
  reason = "unsupported_" & Err.Number
End Function

' Kopioi vain näkyvän tietoalueen mallin. Säilytä vanha solukohtainen CStr + Value.
Private Sub RenderSingleRow(ByVal db As Worksheet, ByVal tmp As Worksheet, ByVal dest As Worksheet, _
    ByVal topRow As Long, ByVal lastDB As Long, ByRef cols() As Long, ByVal deletedCol As Long, _
    ByRef copyTime As Double, ByRef linkTime As Double, ByRef shadeTime As Double, _
    ByRef phase As String, ByRef readTime As Double, ByRef readMode As String)
  Dim model As Range, block As Range, firstDB As Long, n As Long, rowOut As Long
  Dim r As Long, j As Long, t As Double, txt As String, height As Double
  Dim batches As Long, stepRows As Long, sourceData As Variant
  Dim minCol As Long, maxCol As Long, width As Long, offset As Long
  minCol = cols(1)
  maxCol = cols(1)
  For j = 2 To Sarakkeita
    If cols(j) < minCol Then minCol = cols(j)
    If cols(j) > maxCol Then maxCol = cols(j)
  Next j
  width = maxCol - minCol + 1
  offset = minCol - 1
  If READ_DB1_BATCH Then
    readMode = "batch"
  Else
    readMode = "cell"
  End If
  If lastDB - 1 > dest.Rows.Count - topRow + 1 Then Err.Raise vbObjectError + 420, , "Liikaa rivejä tulosteeseen."
  phase = "Mallirivin valmistelu"
  t = Timer
  If DIRECT_TEMPLATE Then
    Set model = ThisWorkbook.Worksheets("TEMPLATE").Cells(DocStart, 1).Resize(1, Sarakkeita)
  Else
    Set model = tmp.Cells(1, 1).Resize(1, Sarakkeita)
    model.ClearComments
    model.ClearContents
  End If
  height = model.RowHeight
  copyTime = copyTime + SecondsSince(t)
  stepRows = CLng(Application.Min(BATCH_ROWS, 131072 \ Sarakkeita))
  If READ_DB1_BATCH Then stepRows = CLng(Application.Min(stepRows, 131072 \ width))
  For firstDB = 2 To lastDB Step stepRows
    rowOut = topRow + firstDB - 2
    n = CLng(Application.Min(stepRows, lastDB - firstDB + 1))
    batches = batches + 1
    phase = "Muotoilu, DB1 " & firstDB
    t = Timer
    Set block = dest.Cells(rowOut, 1).Resize(n, Sarakkeita)
    model.Copy Destination:=block.Rows(1)
    If DIRECT_TEMPLATE Then
      block.Rows(1).ClearComments
      block.Rows(1).ClearContents
    End If
    If n > 1 Then block.FillDown
    block.RowHeight = height
    Application.CutCopyMode = False
    copyTime = copyTime + SecondsSince(t)
    If READ_DB1_BATCH Then
      phase = "DB1-eräluku, rivi " & firstDB
      t = Timer
      sourceData = db.Cells(firstDB, minCol).Resize(n, width).Value
      readTime = readTime + SecondsSince(t)
    End If
    For r = 0 To n - 1
      If (firstDB + r - 2) Mod 2 = 1 Then
        t = Timer
        With block.Rows(r + 1).Interior
          .ColorIndex = 19
          .Pattern = xlSolid
          .PatternColorIndex = xlAutomatic
        End With
        shadeTime = shadeTime + SecondsSince(t)
      End If
      phase = "Kenttien täyttö, DB1 " & (firstDB + r)
      t = Timer
      For j = 1 To Sarakkeita
        If READ_DB1_BATCH Then
          If n = 1 And width = 1 Then
            txt = CStr(sourceData)
          Else
            txt = CStr(sourceData(r + 1, cols(j) - offset))
          End If
        Else
          txt = CStr(db.Cells(firstDB + r, cols(j)).Value)
        End If
        dest.Cells(rowOut + r, j).Value = txt
        If j = deletedCol And txt = "Yes" Then dest.Rows(rowOut + r).Font.Strikethrough = True
      Next j
      linkTime = linkTime + SecondsSince(t)
    Next r
    If READ_DB1_BATCH Then sourceData = Empty
  Next firstDB
  RunLog "RenderSingleRow", "batches=" & batches & " batch_limit=" & stepRows
End Sub

Private Sub RunLog(ByVal phase As String, ByVal detail As String)
  Dim f As Integer, entry As String, folder As String
  On Error GoTo LogFailed
  If (phase = "HaeData" And detail = "START") Or Len(baselineRun) = 0 Then
    baselineRun = Format$(Now, "yyyymmdd-hhnnss") & "-" & Format$(CLng(Timer * 1000), "00000000")
  End If
  entry = Format$(Now, "yyyy-mm-dd hh:nn:ss") & " 1.5.4-rc1 Excel" & HOST_BITS & " run=" & baselineRun & " " & phase & " " & Replace(Replace(detail, vbCr, " "), vbLf, " ")
  Debug.Print entry
  folder = Environ$("TEMP")
  If Len(folder) = 0 Then Exit Sub
  f = FreeFile
  Open folder & "\Proense-1.5.4-rc1.log" For Append As #f
  Print #f, entry
  Close #f
  Exit Sub
LogFailed:
  Debug.Print "Lokitiedostoa ei voitu kirjoittaa", Err.Description
  On Error Resume Next
  If f > 0 Then Close #f
End Sub

Private Function SecondsSince(ByVal started As Double) As Double
  SecondsSince = Timer - started
  If SecondsSince < 0 Then SecondsSince = SecondsSince + 86400#
End Function

Private Sub CheckNoStage(ByVal wb As Workbook)
  Dim sh As Object
  For Each sh In wb.Sheets
    If StrComp(sh.Name, "__STAGING__", vbTextCompare) = 0 Then Err.Raise vbObjectError + 401, , "Väliaikainen taulukko jäi työkirjaan. Tallennus estetty."
  Next sh
End Sub

Private Sub RemoveStage(ByVal wb As Workbook, ByRef tmp As Worksheet)
  If Not tmp Is Nothing Then
    If Not (tmp.Parent Is wb) Then Err.Raise vbObjectError + 402, , "Väärä kohdetyökirja"
    Application.CutCopyMode = False
    Application.DisplayAlerts = False
    tmp.Visible = xlSheetVisible
    tmp.Delete
    Set tmp = Nothing
  End If
  CheckNoStage wb
End Sub
'''
' AlustaTila: Nollaa kaikki makron ajokohtaiset globaalitilat.
' Kutsutaan ThisWorkbook.Workbook_Open-tapahtumasta, jotta edellisen ajon
' CheckOK=True-tila ei jaa voimaan uuden istunnon alussa.
'''
Public Sub AlustaTila()
  CheckOK = False
  RMAX = 0
  PHStart = 0: PHEnd = 0: PFStart = 0: PFEnd = 0
  DocStart = 0: DocEnd = 0
  Debug.Print Format(Now, "hh:mm:ss") & " [AlustaTila] Tila nollattu"
End Sub

'''
' BeginFastMode: Poistaa väliaikaisesti Excel UI-päivitykset, tapahtumat ja asettaa laskennan manuaaliseksi
' nopeuttaakseen makron suoritusta ja estääkseen näytön välkkymisen.
'''
Private Sub BeginFastMode()
  Debug.Print Format(Now, "hh:mm:ss") & " [BeginFastMode] Aktivoidaan nopea tila"
  prevScreenUpdating = Application.ScreenUpdating
  prevCalculation = Application.Calculation
  prevEnableEvents = Application.EnableEvents
  prevDisplayAlerts = Application.DisplayAlerts
  prevDisplayStatusBar = Application.DisplayStatusBar
  oldLinks = Application.AskToUpdateLinks
  prevPrint = Application.PrintCommunication
  prevStatus = Application.StatusBar
  savedState = True
  Application.ScreenUpdating = False
  Application.Calculation = xlCalculationManual
  Application.EnableEvents = False
  Application.DisplayAlerts = False
  On Error Resume Next
  Application.DisplayStatusBar = False

  Application.AskToUpdateLinks = False
  On Error GoTo 0
End Sub

Private Function LueBooleanControl(ByVal SheetName As String, ByVal ControlName As String, Optional ByVal DefaultValue As Boolean = False) As Boolean
  Dim ws As Worksheet
  Dim ctrl As OLEObject
  On Error Resume Next
  Set ws = ThisWorkbook.Sheets(SheetName)
  If Not ws Is Nothing Then
    Set ctrl = ws.OLEObjects(ControlName)
    If Not ctrl Is Nothing Then
      If IsObject(ctrl.Object) Then
        LueBooleanControl = CBool(ctrl.Object.Value)
      Else
        LueBooleanControl = DefaultValue
      End If
    Else
      LueBooleanControl = DefaultValue
    End If
  Else
    LueBooleanControl = DefaultValue
  End If
  Err.Clear
  On Error GoTo 0
End Function

'''
' EndFastMode: Palauttaa Excel UI:n ja laskenta-asetukset aiempaan tilaansa.
'''
Private Sub EndFastMode()
  Debug.Print Format(Now, "hh:mm:ss") & " [EndFastMode] Palautetaan normaalitila"
  If Not savedState Then Exit Sub
  On Error Resume Next
  Application.PrintCommunication = prevPrint
  Application.StatusBar = prevStatus
  savedState = False
  Application.ScreenUpdating = prevScreenUpdating
  Application.Calculation = prevCalculation
  Application.EnableEvents = prevEnableEvents
  Application.DisplayAlerts = prevDisplayAlerts
  Application.DisplayStatusBar = prevDisplayStatusBar
  Application.AskToUpdateLinks = oldLinks
  On Error GoTo 0
End Sub

'''
' OnkoTekstisummaaSarake: Palauttaa True jos footer-markerille pitää laskea
' esiintymät SUM:n sijaan. Nämä sarakkeet sisältävät tekstimerkkejä kuten x,
' PROFINET tai muita ei-numeerisia arvoja.
' ''
Private Function OnkoTekstisummaaSarake(ByVal Marker As String) As Boolean
  If UCase$(Left$(Trim$(Marker), 9)) = "&&COUNTA:" Then
    OnkoTekstisummaaSarake = True
    Exit Function
  End If
  Select Case UCase$(Replace(Trim$(Marker), "&&", ""))
    Case "BUS", "LOCAL", "SOFTWARE"
      OnkoTekstisummaaSarake = True
  End Select
End Function

'''
' LuoADODBYhteys: Hakee toimivan ADODB-yhteyden kokeilemalla ACE OLE DB -moottoriversiota prioriteettijärjestyksessä.
' Käyttää Mode=Read -yhteysparametria (adModeRead) estääkseen kirjoitusoperaatiot arkkitehtuuritasolla.
' Palauttaa avatun ADODB.Connection-objektin tai Nothing jos kaikki yritykset epäonnistuvat.
' DRY-apufunktio — korvaa kolminkertaisen yhteysyritysrakenteen kutsupaikoissa.
'''
Private Function LuoADODBYhteys(kantaPolku As String) As Object
    Dim conn As Object
    Dim providerVersions As Variant
    Dim i As Integer
    ' Kokeiltavat versiot prioriteettijärjestyksessä (64-bit / uudemmat ensin)
    providerVersions = Array("16.0", "15.0", "12.0")
    For i = LBound(providerVersions) To UBound(providerVersions)
        Set conn = CreateObject("ADODB.Connection")
        conn.ConnectionString = "Provider=Microsoft.ACE.OLEDB." & providerVersions(i) & ";Data Source=" & kantaPolku & ";Mode=Read;"
        On Error Resume Next
        conn.Open
        If Err.Number = 0 Then
            On Error GoTo 0
            Set LuoADODBYhteys = conn  ' Yhteys onnistui — palautetaan se
            Exit Function
        End If
        Debug.Print "ACE " & providerVersions(i), Err.Number, Err.Description
        Err.Clear
        On Error GoTo 0
        Set conn = Nothing  ' Siivotaan epäonnistunut yritys
    Next i
    Set LuoADODBYhteys = Nothing  ' Kaikki versiot käyty läpi — yhteys ei onnistunut
End Function

  Private Function HaeDAOParametrit(ByVal db As Object, ByVal sqlText As String) As String
    Dim qdf As Object
    Dim prm As Object
    Dim nimet As String

    On Error Resume Next
    Set qdf = db.CreateQueryDef("", sqlText)
    If qdf Is Nothing Then Exit Function
    qdf.Parameters.Refresh
    For Each prm In qdf.Parameters
      If Len(nimet) > 0 Then nimet = nimet & ", "
      nimet = nimet & prm.Name
    Next prm
    On Error GoTo 0
    HaeDAOParametrit = nimet
  End Function

Private Function LiteralDocument(ByVal sql As String) As String
  ' Only a single literal DocName3 filter. Other SQL keeps the previous route.
  Const prefix As String = "SELECT * FROM _qryForExcel WHERE Docname3 like '"
  Dim literal As String, ch As Variant
  sql = Trim$(sql)
  If Right$(sql, 1) = ";" Then sql = Trim$(Left$(sql, Len(sql) - 1))
  If StrComp(Left$(sql, Len(prefix)), prefix, vbTextCompare) <> 0 Then Exit Function
  If Len(sql) <= Len(prefix) + 1 Or Right$(sql, 1) <> "'" Then Exit Function
  literal = Mid$(sql, Len(prefix) + 1, Len(sql) - Len(prefix) - 1)
  For Each ch In Array("'", "*", "?", "#", "[", "]", "%", "_")
    If InStr(literal, CStr(ch)) > 0 Then Exit Function
  Next ch
  LiteralDocument = literal
End Function

Private Function TryExistingDAO(ByVal db As Object, ByVal query As String, ByVal target As String) As Object
  Dim rec As Object, why As String, fieldKey As Variant, fieldValue As Variant
  On Error GoTo Failed
  Set rec = db.OpenRecordset(query, 4)
  why = "empty"
  If rec.EOF Then GoTo Reject
  why = "document"
  If StrComp(CStr(rec.Fields("DocName3").Value), target, vbTextCompare) <> 0 Then GoTo Reject
  For Each fieldKey In Array("DocNo", "File", "Rev")
    why = "field_" & fieldKey
    fieldValue = rec.Fields(CStr(fieldKey)).Value
    If IsNull(fieldValue) Then GoTo Reject
    If Len(Trim$(CStr(fieldValue))) = 0 Then GoTo Reject
  Next fieldKey
  rec.MoveNext
  why = "multiple"
  If Not rec.EOF Then GoTo Reject
  rec.MoveFirst
  Set TryExistingDAO = rec
  Exit Function
Failed:
  why = "error_" & Err.Number
  Resume Reject
Reject:
  On Error Resume Next
  If Not rec Is Nothing Then rec.Close
  Set rec = Nothing
  RunLog "DB2 fallback", "reason=" & why
End Function

Private Function OpenMeta(ByVal db As Object, ByVal pathName As String, ByVal query As String, _
                          ByRef cn As Object, ByRef route As String) As Object
  Dim rec As Object, details As String, target As String, t As Double
  If REUSE_DAO_DB2 And Not FORCE_DAO_DB2 Then target = LiteralDocument(query)
  If Len(target) > 0 Then
    Set rec = TryExistingDAO(db, query, target)
    If Not rec Is Nothing Then
      route = "DAO-reuse"
      Set OpenMeta = rec
      Exit Function
    End If
  End If
  If Not FORCE_DAO_DB2 Then
    On Error GoTo AdoFailed
    route = "ADO"
    t = Timer
    Set cn = LuoADODBYhteys(pathName)
    RunLog "ADO", "connect_s=" & SecondsSince(t)
    If cn Is Nothing Then Err.Raise vbObjectError + 301, , "ACE-yhteys ei avautunut"
    route = cn.Provider
    Set rec = CreateObject("ADODB.Recordset")
    rec.Open query, cn, 0, 1
    Set OpenMeta = rec
    Exit Function
  End If
UseDao:
  On Error GoTo DaoFailed
  route = "DAO snapshot"
  Set OpenMeta = db.OpenRecordset(query, 4)
  Exit Function
AdoFailed:
  details = route & " " & Err.Number & " " & Err.Description
  RunLog "ADO error", details
  If Len(target) > 0 Then Resume BothFailed
  Resume UseDao
BothFailed:
  On Error GoTo 0
  Err.Raise vbObjectError + 430, "OpenMeta", "DAO-tarkistus epäonnistui ja ADO ei avautunut. " & details
DaoFailed:
  details = details & vbCrLf & "DAO " & Err.Number & " " & Err.Description
  Err.Raise vbObjectError + 302, "OpenMeta", details
End Function

' Haku onnistuu vasta kun molemmat tulokset on kirjoitettu.
Sub HaeData()
Dim Kanta As String
Dim sSQL(1 To 2) As String
Dim Valinta As Long
Dim i As Long
Dim ws As Worksheet
Dim rc As Long
Dim Provider As String
Dim emptyCount As Long, colCount As Long, k As Long
Dim CurrentStage As String
Dim CurrentQuery As String
Dim errorNumber As Long
Dim errorDescription As String
Dim unresolvedNames As String
Dim db2DataFound As Boolean

' DAO-muuttujat DB1:lle (tallennetut kyselyt)
Dim dbDAO As Object      ' DAO.Database
Dim rsDAO As Object      ' DAO.Recordset
Dim fldDAO As Object     ' DAO.Field
Dim colData As Long

' ADODB-muuttujat DB2:lle (SQL-kyselyt)
Dim conn As Object       ' ADODB.Connection
Dim rs As Object         ' ADODB.Recordset
Dim fld As Object        ' ADODB.Field

  Debug.Print Format(Now, "hh:mm:ss") & " [HaeData] Aloitetaan datan haku"
  ' Uusi tietokantahaku mitätöi aiemman tarkistuksen ja sen metatiedot.
  CheckOK = False

  fetchedRows = 0
  fetchFailed = True
  On Error GoTo ErrorHandler
  Dim fetchStart As Double, dbStart As Double, queryStart As Double
  Dim connectTime As Double, queryTime As Double, transferStart As Double
  fetchStart = Timer
  RunLog "HaeData", "START"
  RunLog "Source", ThisWorkbook.Name
  BeginFastMode
  CurrentStage = "Main-valinta"
  If ThisWorkbook.Sheets("Main").Valinta1.Value = True Then
    Valinta = 0
  ElseIf ThisWorkbook.Sheets("Main").Valinta2.Value = True Then
    Valinta = 1
  Else
    Valinta = 2
  End If
  RunLog "Selection", "DB1=C" & (8 + Valinta) & " DB2=C" & (12 + Valinta)
  Kanta = ThisWorkbook.Sheets("Main").Range("C6").Value
  sSQL(1) = ThisWorkbook.Sheets("Main").Cells(8 + Valinta, 3).Value
  sSQL(2) = ThisWorkbook.Sheets("Main").Cells(12 + Valinta, 3).Value

  Debug.Print "  Tietokanta: " & Kanta
  Debug.Print "  SQL-valinta: " & Valinta

  Debug.Print "DB2 Main!C" & (12 + Valinta)
  ThisWorkbook.Worksheets("DB2").Cells.Clear
  If Len(Trim$(sSQL(1))) = 0 Or Len(Trim$(sSQL(2))) = 0 Then Err.Raise vbObjectError + 303, , "DB1- tai DB2-kysely puuttuu"
  CurrentStage = "DAO-yhteys"
  dbStart = Timer
  Set dbDAO = CreateObject("DAO.DBEngine.120").OpenDatabase(Kanta, False, True)
  connectTime = SecondsSince(dbStart)
  Set ws = ThisWorkbook.Worksheets("DB1")
  ws.Cells.Clear
  For i = 1 To 2
    CurrentQuery = sSQL(i)
    Set ws = ThisWorkbook.Worksheets("DB" & i)
    CurrentStage = ws.Name & "-kyselyn avaaminen"
    Debug.Print CurrentStage, CurrentQuery
    queryStart = Timer
    If i = 1 Then
      Provider = "DAO"
      Set rs = dbDAO.OpenRecordset(CurrentQuery)
    Else
      Set rs = OpenMeta(dbDAO, Kanta, CurrentQuery, conn, Provider)
    End If
    queryTime = SecondsSince(queryStart)
    transferStart = Timer
    CurrentStage = ws.Name & " otsikot"
    Debug.Print Provider, rs.Fields.Count, rs.EOF
    For colData = 1 To rs.Fields.Count
      ws.Cells(1, colData).Value = rs.Fields(colData - 1).Name
      If i = 2 Then Debug.Print colData, rs.Fields(colData - 1).Name
    Next colData
    CurrentStage = ws.Name & " tietojen kopiointi"
    rc = 0
    If Not rs.EOF Then rc = ws.Range("A2").CopyFromRecordset(rs)
    RunLog ws.Name, Provider & " rows=" & rc & " fields=" & rs.Fields.Count & _
        " open_s=" & queryTime & " transfer_s=" & SecondsSince(transferStart)
    If rc = 0 Then Err.Raise vbObjectError + 304, , "Ei rivejä. Tarkista kysely ja rajaukset."
    If Not rs.EOF Then Err.Raise vbObjectError + 305, , "Kaikki rivit eivät mahtuneet."
    If i = 1 Then fetchedRows = rc
    If i = 2 And rc > 1 Then MsgBox "DB2 palautti " & rc & " riviä. Metatiedot luetaan vain ensimmäiseltä datariviltä.", vbExclamation
    rs.Close
    Set rs = Nothing
  Next i
  fetchedChoice = Valinta
  fetchedSQL = sSQL(1)
  fetchedMeta = sSQL(2)
  fetchedPath = Kanta
  fetchFailed = False
  RunLog "HaeData", "OK provider=" & Replace(Provider, " ", "-") & " dao_connect_s=" & connectTime & " fetch_s=" & SecondsSince(fetchStart)
  MsgBox "Data haettu. DB2-yhteys " & Provider, vbInformation

SafeExit:
  ' Try-Finally -malli VBA:ssa: siivoo resurssit ja palauttaa UI-tilan AINA
  ' — oli suoritus onnistunut, varhainen poistuminen tai virhe.
  On Error Resume Next
  If Not rs Is Nothing Then rs.Close
  If Not dbDAO Is Nothing Then dbDAO.Close

  If Not conn Is Nothing Then conn.Close: Set conn = Nothing
  On Error GoTo 0
  EndFastMode
  Exit Sub

ErrorHandler:
  errorNumber = Err.Number
  errorDescription = Err.Description
  RunLog "HaeData ERROR", CurrentStage & " " & errorNumber & " " & errorDescription
  If CurrentStage Like "*-kyselyn avaaminen" Then
    unresolvedNames = HaeDAOParametrit(dbDAO, CurrentQuery)
  End If
  Debug.Print Format(Now, "hh:mm:ss") & " [HaeData ERROR] Vaihe: " & CurrentStage
  Debug.Print "  Kysely: " & CurrentQuery
  Debug.Print "  " & errorNumber & ": " & errorDescription
  If Len(unresolvedNames) > 0 Then Debug.Print "  Tunnistamattomat nimet: " & unresolvedNames
  MsgBox "Database Error: " & errorDescription & vbCrLf & vbCrLf & _
         "Vaihe: " & CurrentStage & vbCrLf & _
         "Kysely: " & CurrentQuery & vbCrLf & vbCrLf & _
         IIf(Len(unresolvedNames) > 0, "Tunnistamattomat nimet: " & unresolvedNames & vbCrLf, "") & _
         "Database: " & Kanta & vbCrLf & _
         "Provider: " & Provider, vbCritical, "Database Connection Error"
  Err.Clear
  Resume SafeExit  ' Hyppää aina SafeExit-lohkoon — EndFastMode laukeaa varmasti
End Sub
'''
' GenPrintout: Generoi uuden tuloste-työkirjan käyttäen TEMPLATEa ja DB1-dataa.
' Käyttää template-pohjaista täyttöä: kopioi TEMPLATE-lohkoja per dataryhmä (RMAX riviä),
' sitten kartoittaa arvot LINKING-sheetiltä kommenttipohjaisten merkkien kautta (VaihdaLinkit).
' Tämä säilyttää templaten asettelun, muotoilun ja linkkauslogiikan.
'''
Sub GenPrintout()
  RunLog "GenPrintout", "START"

  If CheckOK = False Then
    RunLog "GenPrintout", "BLOCKED CheckOK=False"
    MsgBox "Tarkista data ensin!", vbCritical, "Virhe!"
    Debug.Print Format(Now, "hh:mm:ss") & " [GenPrintout ERROR] CheckOK=False - keskeytetään"
    Exit Sub
  End If

  ' Suorituskyvyn mittausmuuttujat
  Dim perfStart As Double, perfTotal As Double
  Dim perfRead As Double, readMode As String, setupDone As Double, layoutDone As Double
  Dim bodyDone As Double, cleanupDone As Double
  readMode = "classic"
  Dim perfCopy As Double, perfLink As Double, perfShade As Double
  Dim perfIterations As Long
  ' Siirretty loopista: Dim-lauseet kuuluvat aliohjelman alkuun (VBA nostaa ne kääntöaikana)
  Dim tCopy As Double, tShade As Double, tLink As Double
  perfStart = Timer
  perfCopy = 0
  perfLink = 0
  perfShade = 0
  perfIterations = 0

  ' Muuttujan määrittelyt
  Dim srcWB As Workbook
  Dim destWB As Workbook
  Dim destSheet As Worksheet
  Dim wsDB1 As Worksheet
  Dim ViimRivi As Long
  Dim Recordeja As Long
  Dim Kerta As Long
  Dim Tiedosto As String
  Dim i As Long
  Dim Oletus As String
  Dim lastCol As Long
  Dim c As Range
  Dim Riveja As Long
  ' Siirretty Sub-alkuun yhtenäisyyden vuoksi (review v2: kaikki Dim-lauseet kuuluvat tähän)
  Dim lastCell As Range
  Dim templateRange As Range
  Dim stagingSheet As Worksheet     ' Fix1: cross-WB staging (1 kopio loopille)
  Dim wsLinking As Worksheet
  Dim capturedErrNumber As Long
  Dim capturedErrDescription As String
  Dim capturedErrSource As String

  On Error GoTo GenPrintoutError
  Dim phase As String, saveStart As Double
  phase = "Alustus"
  BeginFastMode

  ' Haetaan POSheet-nimi faceplatesta
  On Error Resume Next
  POSheet = ThisWorkbook.Sheets("Main").Range("C16").Value
  If Err.Number <> 0 Then
    Debug.Print "  [GenPrintout] POSheet-luku epäonnistui: " & Err.Number & " - " & Err.Description
    Err.Clear
    POSheet = "Printout"
  End If
  On Error GoTo GenPrintoutError
  If UCase$(Trim$(POSheet)) = "__STAGING__" Then Err.Raise vbObjectError + 406, , "Vaihda tulostevälilehden nimi"
  If Trim(POSheet) = "" Then POSheet = "Printout" ' Oletusnimi jos ei asetettu
  Debug.Print "  POSheet nimi: " & POSheet

  HaeDocTiedot

  Application.StatusBar = "Alustetaan tulosteen generointi..."

  ' Haetaan käyttäjän asetukset faceplatesta turvallisesti
  Debug.Print "  Luetaan Main-sheetin kontrollit..."
  On Error Resume Next
  AddFooter = LueBooleanControl("Main", "AddFooter", False)
  HideLINKING = LueBooleanControl("Main", "HLINKING", False)
  If Err.Number <> 0 Then
    Debug.Print "  [GenPrintout] Main-kontrollien luku epäonnistui: " & Err.Number & " - " & Err.Description
    Err.Clear
    AddFooter = False
    HideLINKING = False
  End If
  On Error GoTo GenPrintoutError
  Debug.Print "  AddFooter: " & AddFooter & ", HideLINKING: " & HideLINKING

  ' Asetetaan työkirjaviittaukset
  Set srcWB = ThisWorkbook
  Set wsDB1 = srcWB.Sheets("DB1")

  Application.StatusBar = "Luetaan dataa DB1:stä..."

  ' Etsitään viimeinen käytetty rivi DB1:stä - null-tarkistuksella
  Set lastCell = wsDB1.Cells.Find(What:="*", _
                                  After:=wsDB1.Range("A1"), _
                                  LookAt:=xlPart, _
                                  LookIn:=xlFormulas, _
                                  SearchOrder:=xlByRows, _
                                  SearchDirection:=xlPrevious, _
                                  MatchCase:=False)

  If lastCell Is Nothing Then
    EndFastMode
    Debug.Print Format(Now, "hh:mm:ss") & " [GenPrintout ERROR] DB1 tyhjä"
    MsgBox "DB1-sheet on tyhjä! Klikkaa ensin 'Hae Data' ladataksesi tiedot tietokannasta.", vbCritical, "Ei dataa"
    Exit Sub
  End If

  phase = "DB1 ja TEMPLATE"
  CheckSource
  ReadLayout srcWB.Worksheets("TEMPLATE")
  ValidateLinks srcWB.Worksheets("TEMPLATE"), wsDB1
  Recordeja = lastCell.Row
  If fetchedRows > 0 Then
    If Recordeja > fetchedRows + 1 Then Err.Raise vbObjectError + 518, , "DB1: ylimääräisiä rivejä. Hae uudelleen."
    Recordeja = fetchedRows + 1
  Else
    RunLog "DB1", "saved sheet, query not verified"
  End If

  If Recordeja < 2 Or RMAX < 1 Then Err.Raise vbObjectError + 306, , "Tarkista DB1 ja TEMPLATE."
  Dim headerRows As Long, expectedBlocks As Long, requiredRows As Double
  headerRows = PHEnd - PHStart + 1
  expectedBlocks = (Recordeja - 2) \ RMAX + 1
  requiredRows = headerRows + CDbl(expectedBlocks) * (DocEnd - DocStart + 1)
  If AddFooter Then
    If PFStart = 0 Then Err.Raise vbObjectError + 519, , "TEMPLATE: alatunniste puuttuu."
    requiredRows = requiredRows + PFEnd - PFStart + 1
  End If
  If requiredRows > wsDB1.Rows.Count Then Err.Raise vbObjectError + 520, , "Kaikki tietueet eivät mahdu tulosteeseen."
  Dim dataWidth As Long
  dataWidth = wsDB1.Cells(1, wsDB1.Columns.Count).End(xlToLeft).Column
  Debug.Print "  DB1 rivejä: " & Recordeja

  Application.StatusBar = "Luodaan uusi työkirja..."

  Dim sheetsDone As Double, headerDone As Double, pageDone As Double
  setupDone = SecondsSince(perfStart)
  phase = "Info ja tulostepohjat"
  srcWB.Sheets("Info").Copy

  Set destWB = ActiveWorkbook
  If destWB Is srcWB Then Err.Raise vbObjectError + 403, , "Kopiointi ei luonut työkirjaa"
  destWB.Sheets(1).Cells.ClearComments
  Debug.Print "  [GenPrintout] STEP 1 OK: uusi työkirja luotu"
  On Error GoTo GenPrintoutError

  ' Kopioidaan TEMPLATE, Legend ja Revisions uuteen työkirjaan
  Debug.Print "  [GenPrintout] STEP 2: copy TEMPLATE/Legend/Revisions"

  Dim srcTemplate As Worksheet, srcLegend As Worksheet, srcRevisions As Worksheet
  Set srcTemplate = srcWB.Worksheets("TEMPLATE")
  Set srcLegend = srcWB.Worksheets("Legend")
  Set srcRevisions = srcWB.Worksheets("Revisions")

  srcTemplate.Copy After:=destWB.Worksheets(1)
  If destWB.Worksheets.Count < 2 Then Err.Raise vbObjectError + 404, , "TEMPLATE-kopio puuttuu"

  destWB.Worksheets(2).Name = POSheet
  Set destSheet = destWB.Worksheets(POSheet)

  srcLegend.Copy After:=destWB.Worksheets(destWB.Worksheets.Count)
  srcRevisions.Copy After:=destWB.Worksheets(1)
  Debug.Print "  [GenPrintout] STEP 2 OK: sheets copied"
  Application.StatusBar = "Täytetään revisiot..."
  PopulateRevisionsSimple destWB
  sheetsDone = SecondsSince(perfStart)

  ' Tyhjennetään POSheet ja poistetaan muodot
  Application.StatusBar = "Valmistellaan tulostesheet..."
  Debug.Print "  Luotu sheetit: Info, " & POSheet & ", Legend, Revisions"
  If destSheet.FilterMode Then destSheet.ShowAllData
  If destSheet.AutoFilterMode Then destSheet.AutoFilterMode = False
  destSheet.UsedRange.UnMerge
  destSheet.Cells.Clear
  destSheet.Rows("1:" & CLng(requiredRows)).Hidden = False
  If destSheet.Shapes.Count > 0 Then
    For i = destSheet.Shapes.Count To 1 Step -1
      destSheet.Shapes(i).Delete
    Next i
  End If

  ' Kopioidaan otsikkorivit TEMPLATEsta POSheetiin
  Application.StatusBar = "Kopioidaan otsikot..."
  Debug.Print "  Template alueet: PH=" & PHStart & ":" & PHEnd & ", Doc=" & DocStart & ":" & DocEnd & ", PF=" & PFStart & ":" & PFEnd
  ViimRivi = 1
  srcWB.Sheets("TEMPLATE").Rows(PHStart & ":" & PHEnd).Copy _
      Destination:=destSheet.Rows(ViimRivi & ":" & ViimRivi + PHEnd - PHStart)
  Application.CutCopyMode = False

  ' Asetetaan tulostuksen otsikkorivit ja jäädytetään paneelit
  ' Fix2: PrintCommunication=False estää tulostinohjain-kyselyt per kirjoitus
  headerDone = SecondsSince(perfStart)
  Application.PrintCommunication = False
  destSheet.PageSetup.PrintTitleRows = "$" & ViimRivi & ":$" & ViimRivi + PHEnd - PHStart
  ' Commit title rows and footers in one printer communication cycle.
  Application.StatusBar = "Asetetaan alatunnisteet..."
  Debug.Print "  Asennetaan alatunnisteet dokumenttitiedoilla"
  For i = 1 To 3
    With destWB.Sheets(i).PageSetup
      ' Null-turvallinen merkkijonojen yhdistäminen (tyhjät arvot OK - joissakin laitteissa puuttuu tiettyjä attribuutteja)
      .LeftFooter = "&8Document: " & (DocInfo.MetsoDocNo & "") & Chr(10) _
                  & "&8Revision: " & (DocInfo.RevID & "") & " - " & (DocInfo.RevDate & "") & Chr(10) _
                  & "&8Status: " & (DocInfo.Status & "")
      .CenterFooter = "&8 " & (DocInfo.Customer & "") & Chr(10) _
                    & "&8 " & (DocInfo.Mill & "") & Chr(10) _
                    & "&8 " & (DocInfo.DepartName & "") & Chr(10) _
                    & "&8 " & (DocInfo.DocName2 & "")
      .RightFooter = "&8Project: " & (DocInfo.ProjNo & "") & Chr(10) _
                   & "&8File: &F" & Chr(10) _
                   & "&8Page &P(&N)"
    End With
  Next i
  Application.PrintCommunication = True
  destSheet.Activate
  ViimRivi = headerRows + 1
  With ActiveWindow
    .FreezePanes = False
    .Split = False
    .ScrollColumn = 1
    .ScrollRow = 1
  End With
  destSheet.Cells(ViimRivi, 1).Select
  ActiveWindow.FreezePanes = True
  pageDone = SecondsSince(perfStart)

  phase = "LINKING"
  If HideLINKING Then
    Set wsLinking = destWB.Worksheets.Add(After:=destWB.Sheets(destWB.Sheets.Count))
    wsLinking.Name = "LINKING"
    wsDB1.UsedRange.Copy Destination:=wsLinking.Range("A1")
    Application.CutCopyMode = False
  End If
  RunLog phase, "keep=" & HideLINKING

  ' Alkuperäinen linkitys otsikkoalueelle
  Kerta = 0
  VaihdaLinkit destSheet, 1, ViimRivi, Kerta, srcWB, 0, 0, HideLINKING

  ' Template-pohjainen täyttö: kopioidaan TEMPLATE-lohkoja ja kartoitetaan arvot VaihdaLinkit-funktiolla
  ' Fix1: TEMPLATE kopioidaan KERRAN paikalliseen __STAGING__-sheettiin destWB:ssä.
  ' Kopioidaan lohkot saman työkirjan sisällä.
  Application.StatusBar = "Kopioidaan dataa tulosteeseen käyttäen template-lohkoja..."
  Debug.Print "  Aloitetaan template-lohkojen kopiointi (RMAX=" & RMAX & ")"
  Riveja = DocEnd - DocStart
  If RMAX <= 0 Then RMAX = 1

  phase = "Template-lohkot"
  CheckNoStage destWB

  Dim mappedCols() As Long, deletedCol As Long, reason As String
  Dim mapStart As Double, mapTime As Double, renderMode As String, useMap As Boolean
  phase = "Template-kartta"
  mapStart = Timer
  useMap = PlanSingleRow(srcTemplate, wsDB1, dataWidth, mappedCols, deletedCol, reason)
  mapTime = SecondsSince(mapStart)
  Dim stageMode As String
  phase = "Mallipohja"
  If useMap And DIRECT_TEMPLATE Then
    stageMode = "direct"
  Else
    stageMode = "staging"
    ' Yksi cross-WB kopio — kaikki loopin kopiot tapahtuvat tästä eteenpäin saman WB:n sisällä
    Set stagingSheet = destWB.Sheets.Add(After:=destWB.Sheets(destWB.Sheets.Count))
    stagingSheet.Name = "__STAGING__"
    stagingSheet.Visible = xlSheetVeryHidden
    srcWB.Sheets("TEMPLATE").Rows(DocStart & ":" & DocEnd).Copy _
        Destination:=stagingSheet.Rows("1:1")
    Application.CutCopyMode = False
    Set templateRange = stagingSheet.Rows("1:" & (DocEnd - DocStart + 1))
    Debug.Print "  Staging-sheet luotu (__STAGING__) — loop käyttää saman-WB kopiointia"
  
  End If
  layoutDone = SecondsSince(perfStart)
  If useMap Then
    renderMode = "mapped"
    RunLog "Template", "mode=mapped fields=" & Sarakkeita
    RenderSingleRow wsDB1, stagingSheet, destSheet, ViimRivi, Recordeja, mappedCols, deletedCol, _
        perfCopy, perfLink, perfShade, phase, perfRead, readMode
    perfIterations = Recordeja - 1
    ViimRivi = ViimRivi + perfIterations
  Else
    renderMode = "classic"
    phase = "Template-lohkot"
    RunLog "Template", "mode=classic reason=" & reason
    ' Iteroidaan DB1-datarivejä RMAX-ryhmissä, kopioidaan TEMPLATE-rivit joka kerralla
    Kerta = 0
    For i = 2 To Recordeja Step RMAX
      perfIterations = perfIterations + 1
  
      ' OPTIMOINTI: Kopioidaan lähdetyökirjasta
      ' (Huom: Ei voi täysin optimoida ilman array-lähestymistapaa koska tarvitaan muotoilua)
      tCopy = Timer
      templateRange.Copy Destination:=destSheet.Rows(ViimRivi & ":" & ViimRivi + Riveja)
      RowSizes srcTemplate, destSheet, DocStart, DocEnd, ViimRivi
      perfCopy = perfCopy + SecondsSince(tCopy)
  
      ' Lisätään vuorottelevatvarjostukset lohkoittain
      tShade = Timer
      If ((i - 2) \ RMAX) Mod 2 = 1 Then
        With destSheet.Range(destSheet.Cells(ViimRivi, 1), destSheet.Cells(ViimRivi + Riveja, Sarakkeita)).Interior
          .ColorIndex = 19
          .Pattern = xlSolid
          .PatternColorIndex = xlAutomatic
        End With
      End If
      perfShade = perfShade + SecondsSince(tShade)
  
      ' Kartoitetaan arvot DB1:stä template-alueelle kommenttimerkkien kautta (srcWB välitetään suoraa lukua varten)
      tLink = Timer
      VaihdaLinkit destSheet, ViimRivi, ViimRivi + Riveja, Kerta, srcWB, Recordeja, dataWidth, HideLINKING
      perfLink = perfLink + SecondsSince(tLink)
  
      ' Siirrytään seuraavaan lohkoon
      ViimRivi = ViimRivi + Riveja + 1
      Kerta = Kerta + 1
    Next i
    Debug.Print "  Kopioitu " & perfIterations & " template-lohkoa"
  
  End If

  bodyDone = SecondsSince(perfStart)
  phase = "STAGING-siivous"
  Set templateRange = Nothing
  RemoveStage destWB, stagingSheet
  cleanupDone = SecondsSince(perfStart)
  RunLog phase, "OK template=" & stageMode
  phase = "Yhteenveto"

  ' Poistetaan ylimääräiset sarakkeet Sarakkeita-määrän jälkeen
  lastCol = destSheet.Cells(1, destSheet.Columns.Count).End(xlToLeft).Column
  If lastCol > Sarakkeita Then
    destSheet.Columns(Sarakkeita + 1).Resize(, lastCol - Sarakkeita).Delete
  End If

  ' Avoid expanding AutoFilter into a contiguous footer during initial creation.
  phase = "Suodatus ennen yhteenvetoa"
  SetListFilter srcTemplate, destSheet, wsDB1, headerRows, ViimRivi - 1, Recordeja - 1
  phase = "Yhteenveto"
  ' Lisätään alatunnistelohko jos pyydetty
  If AddFooter = True Then
    If PFStart < 1 Or PFEnd < PFStart Then Err.Raise vbObjectError + 405, , "Tarkista TEMPLATE-alatunnisteen alku ja loppu."
    Application.StatusBar = "Lisätään alatunniste..."
    Debug.Print "  Lisätään alatunniste"
    srcWB.Sheets("TEMPLATE").Rows(PFStart & ":" & PFEnd).Copy _
        Destination:=destSheet.Rows(ViimRivi & ":" & ViimRivi + PFEnd - PFStart)
    Application.CutCopyMode = False

    ' Asetetaan kaavat alatunnisteen yhteenvetosoluille
    For Each c In destSheet.Range(destSheet.Cells(ViimRivi, 1), destSheet.Cells(ViimRivi + PFEnd - PFStart, Sarakkeita))
      If Len(CStr(c.Value)) >= 2 Then
        If Left(CStr(c.Value), 2) = "&&" Then
          If OnkoTekstisummaaSarake(CStr(c.Value)) Then
            c.Formula = "=COUNTA(" & destSheet.Cells(headerRows + 1, c.Column).Address(False, False) & ":" & destSheet.Cells(ViimRivi - 1, c.Column).Address(False, False) & ")"
          Else
            c.Formula = "=SUM(" & destSheet.Cells(headerRows + 1, c.Column).Address(False, False) & ":" & destSheet.Cells(ViimRivi - 1, c.Column).Address(False, False) & ")"
          End If
        End If
      End If
    Next c
  End If

  ' Tyhjennetään kommentit — LINKING sisältää nyt staattiset arvot (ei kaavoja), TeeLinkingKommentit ohitetaan
  Application.StatusBar = "Viimeistellään..."
  destSheet.Cells.ClearComments

  If HideLINKING Then wsLinking.Visible = xlSheetHidden
  CheckNoStage destWB
  phase = "Tulosteen tarkistus"
  If perfIterations <> expectedBlocks Or ViimRivi - 1 <> headerRows + CDbl(expectedBlocks) * (DocEnd - DocStart + 1) Then _
      Err.Raise vbObjectError + 521, , "Tulosteen rivimäärä ei vastaa DB1-tietoja."
  phase = "Mitat ja sivunvaihdot"
  PageLayout srcTemplate, destSheet, headerRows, ViimRivi - 1
  phase = "Suodatusalue yhteenvedon jälkeen"
  If destSheet.AutoFilterMode Then
    If Not FilterMatches(destSheet, destSheet.Cells(headerRows, 1).Resize(ViimRivi - headerRows, Sarakkeita)) Then
      RunLog "Filter", "recheck_after_footer"
      SetListFilter srcTemplate, destSheet, wsDB1, headerRows, ViimRivi - 1, Recordeja - 1
    End If
  ElseIf Not HasFilterView(destSheet) Then
    SetListFilter srcTemplate, destSheet, wsDB1, headerRows, ViimRivi - 1, Recordeja - 1
  End If
  phase = "Yhteenvedon tarkistus"
  destSheet.Calculate
  If AddFooter Then
    For Each c In destSheet.Cells(ViimRivi, 1).Resize(PFEnd - PFStart + 1, Sarakkeita)
      If IsError(c.Value) Then Err.Raise vbObjectError + 522, , "Alatunnisteessa Excel-virhe: " & c.Address
    Next c
  End If
  RunLog "Validation", "records=" & (Recordeja - 1) & " blocks=" & expectedBlocks & " output_rows=" & requiredRows
  perfTotal = SecondsSince(perfStart)
  RunLog "GenPrintout", "rows=" & (Recordeja - 1) & " mode=" & renderMode & " map_s=" & mapTime & " blocks=" & perfIterations & " build_s=" & perfTotal & _
      " copy_s=" & perfCopy & " link_s=" & (perfLink + perfRead) & " shade_s=" & perfShade & _
      " template=" & stageMode & " read=" & readMode & " read_s=" & perfRead & " init_s=" & setupDone & " layout_s=" & (layoutDone - setupDone) & _
      " body_s=" & (bodyDone - layoutDone) & " cleanup_s=" & (cleanupDone - bodyDone) & " finish_s=" & (perfTotal - cleanupDone)
  RunLog "Layout", "sheets_s=" & (sheetsDone - setupDone) & " header_s=" & (headerDone - sheetsDone) & _
      " page_s=" & (pageDone - headerDone) & " prepare_s=" & (layoutDone - pageDone)
  phase = "Tallennus"

  destSheet.Activate
  Application.StatusBar = False

  ' Kysytään tiedostonimeä ja tallennetaan
  ' Rakennetaan luotettava oletus polku+tiedosto tallennusdialogille
  Dim defPath As String, defName As String

  ' Turvallinen käsittely mahdollisesti tyhjille/null DocInfo.Path ja DocInfo.File -arvoille
  On Error Resume Next
    defPath = Trim(DocInfo.Path & "")
    defName = Trim(DocInfo.File & "")
  If Err.Number <> 0 Then
    Debug.Print "  [GenPrintout] Path/File-luku virhe: " & Err.Number & " - " & Err.Description
    Err.Clear
  End If
  On Error GoTo GenPrintoutError

  If defPath = "" Then defPath = ThisWorkbook.Path & Application.PathSeparator
  If Right$(defPath, 1) <> "\" And Right$(defPath, 1) <> "/" Then defPath = defPath & Application.PathSeparator

  ' Vaatimuksen mukaan: tiedostonimi tulee DB2 "File"-sarakkeesta
  If defName = "" Then defName = POSheet ' varatieto vain jos DB2 ei tarjonnut nimeä
  If defName = "" Then defName = "Printout" ' Lopullinen varatieto

  ' Varmistetaan .xlsx-pääte jos ei ole tarjottu
  If InStrRev(defName, ".") = 0 Then defName = defName & ".xlsx"

  Debug.Print "  Ehdotettu tiedostonimi: " & defPath & defName
  Oletus = defPath & defName
  Debug.Print "  [GenPrintout] STEP 9: InputBox save name"
  Tiedosto = InputBox("Give The File Name", "Save File", Oletus)
  If Tiedosto <> "" Then
    CheckNoStage destWB
    Application.DisplayAlerts = True
    phase = "Tulostusalue ennen tallennusta"
    SetPrintBounds destSheet, CLng(requiredRows), Sarakkeita
    phase = "Tallennus"
    saveStart = Timer
    Debug.Print "  [GenPrintout] STEP 10: SaveAs start -> " & Tiedosto
    destWB.BuiltinDocumentProperties("Title").Value = POSheet
    ' Valitaan tallennusformaatti tiedostopäätteen mukaan — .xlsm vaatii makropohjaisen formaatin
    If LCase(Right$(Tiedosto, 5)) = ".xlsm" Then
      destWB.SaveAs Tiedosto, 52  ' xlOpenXMLWorkbookMacroEnabled
    Else
      destWB.SaveAs Tiedosto, xlOpenXMLWorkbook  ' xlOpenXMLWorkbook (51)
    End If
    Dim saveElapsed As Double
    saveElapsed = SecondsSince(saveStart)
    phase = "Tallennetun kirjan tulostusalue"
    If Not PrintBoundsOK(destSheet, CLng(requiredRows), Sarakkeita) Then
      RunLog "PrintArea", "retry after SaveAs"
      SetPrintBounds destSheet, CLng(requiredRows), Sarakkeita
      destWB.Save
    End If
    If Not PrintBoundsOK(destSheet, CLng(requiredRows), Sarakkeita) Then Err.Raise vbObjectError + 525, , "Tiedosto tallennettiin. Tarkista tulostusalue erikseen."
    RunLog "PrintArea", "memory_ok=" & destSheet.PageSetup.PrintArea
    RunLog "SaveAs", "OK save_s=" & saveElapsed & " output=" & destWB.Name
  Else
    RunLog "SaveAs", "CANCEL"
  End If

  GoTo GenPrintoutCleanup

GenPrintoutCleanup:
  Application.StatusBar = False
  EndFastMode
  Exit Sub

GenPrintoutError:
  capturedErrNumber = Err.Number
  capturedErrDescription = Err.Description
  capturedErrSource = Err.Source
  RunLog "GenPrintout ERROR", phase & " " & capturedErrNumber & " " & capturedErrDescription
  On Error Resume Next
  Set templateRange = Nothing
  If Not stagingSheet Is Nothing Then
    Err.Clear
    RemoveStage destWB, stagingSheet
    If Err.Number <> 0 Then RunLog "Cleanup ERROR", Err.Description
  End If
  On Error GoTo 0

  ' Parannettu virhekäsittelijä kontekstispesifeillä viesteillä
  Dim errMsg As String
  errMsg = "Error in GenPrintout: " & capturedErrDescription & " (Error " & capturedErrNumber & ")"

  ' Lisätään kontekstia virhekoodin perusteella
  Select Case capturedErrNumber
    Case 91
      errMsg = errMsg & vbCrLf & vbCrLf & "Objektimuuttujaa ei ole asetettu." & vbCrLf & _
               "Tämä yleensä tarkoittaa että sheet tai range puuttuu." & vbCrLf & _
               "Tarkista että kaikki vaaditut sheetit ovat olemassa (TEMPLATE, DB1, DB2, Info, Legend, Revisions)."
    Case 1004
      errMsg = errMsg & vbCrLf & vbCrLf & "Sovelluksen tai objektin määrittelemä virhe." & vbCrLf & _
               "Tämä usein tarkoittaa että kopiointi/liittämisoperaatio epäonnistui tai sheetin nimi on virheellinen."
    Case 9
      errMsg = errMsg & vbCrLf & vbCrLf & "Indeksi alueen ulkopuolella." & vbCrLf & _
               "Sheet määritellyllä nimellä ei ole olemassa."
    Case 13
      errMsg = errMsg & vbCrLf & vbCrLf & "Tyyppien yhteensopimattomuus." & vbCrLf & _
               "Yritetään käyttää yhteensopimattomia tietotyyppejä (esim. tekstiä missä odotetaan numeroa)."
  End Select

  MsgBox "Vaihe: " & phase & vbCrLf & errMsg, vbCritical, "Proense 1.5.4-rc1"

  ' Lokitetaan Immediate Windowiin debuggausta varten
  Debug.Print "GenPrintout ERROR:"
  Debug.Print "  Number: " & capturedErrNumber
  Debug.Print "  Description: " & capturedErrDescription
  Debug.Print "  Source: " & capturedErrSource

  Err.Clear
  On Error GoTo 0
  GoTo GenPrintoutCleanup
End Sub
'''
' Checkout: Validoi TEMPLATE-rakenteen ja DB1-otsikot.
' - Etsii aluemerkit (&&PAGE_HEADER_START, &&DOC_DATA_START, jne.) TEMPLATEsta
' - Validoi rivimerkit (££ yksirivisille, £1/2/3 monirivisille ryhmille)
' - Luo kommentit TEMPLATE-soluihin linkittääkseen DB1-sarakkeisiin (EtsiOts-funktion kautta)
' - Täyttää Info-sheetin dokumentin metadatalla DB2:sta
' - Asettaa CheckOK-lipun jos validointi läpäisee, muuten raportoi virheet ERRORS-sheettiin
'''

Private Function ParseField(ByVal token As String, ByRef slot As Long, ByRef size As Long, ByRef fieldName As String) As Boolean
  slot = 1
  size = 1
  If Left$(token, 2) = "££" Then
    fieldName = Mid$(token, 3)
  ElseIf Left$(token, 4) Like "£[1-9]/[1-9]" Then
    slot = CLng(Mid$(token, 2, 1))
    size = CLng(Mid$(token, 4, 1))
    fieldName = Mid$(token, 5)
  ElseIf Left$(token, 3) Like "£[1-9]:" Then
    slot = CLng(Mid$(token, 2, 1))
    size = slot
    fieldName = Mid$(token, 4)
  Else
    Exit Function
  End If
  fieldName = Trim$(fieldName)
  ParseField = slot <= size And Len(fieldName) > 0
End Function
Sub Checkout()
  Debug.Print Format(Now, "hh:mm:ss") & " [Checkout] Aloitetaan validointi"
Dim i As Long
Dim j As Long
Dim Arvo As String
Dim Virhe As Boolean
Dim wsTemplate As Worksheet
Dim wsErrors As Worksheet

  On Error GoTo CheckoutError
  RunLog "Checkout", "START"

  CheckOK = False
  RMAX = 0
  Virhe = False
  ' Käytetään BeginFastMode/EndFastMode yhtenäisesti kuten muissakin makroissa
  BeginFastMode

  Set wsErrors = ThisWorkbook.Sheets("ERRORS")
  Set wsTemplate = ThisWorkbook.Sheets("TEMPLATE")

  ' Tyhjennetään ERRORS-sheet
  wsErrors.Cells.Clear

  If fetchFailed Then Err.Raise vbObjectError + 307, , "Edellinen haku epäonnistui. Hae tiedot uudelleen."
  If Application.CountA(ThisWorkbook.Worksheets("DB2").Rows(2)) = 0 Then Err.Raise vbObjectError + 308, , "DB2-rivi 2 on tyhjä."

  ' Haetaan vakiot faceplatesta
  POSheet = ThisWorkbook.Sheets("Main").Range("C16").Value
  HideLINKING = LueBooleanControl("Main", "HLINKING", False)
  Debug.Print "  POSheet: " & POSheet & ", HideLINKING: " & HideLINKING

  ' Tyhjennetään kommentit TEMPLATEsta
  wsTemplate.Cells.ClearComments

  CheckSource
  ReadLayout wsTemplate
  If PFStart > 0 Then
    Debug.Print "  Template-merkit löydetty: PH=" & PHStart & ":" & PHEnd & ", Doc=" & DocStart & ":" & DocEnd & ", PF=" & PFStart & ":" & PFEnd & ", Cols=" & Sarakkeita
  Else
    Debug.Print "  Template-merkit löydetty: PH=" & PHStart & ":" & PHEnd & ", Doc=" & DocStart & ":" & DocEnd & ", PF=EI KÄYTÖSSÄ, Cols=" & Sarakkeita
  End If

  ' Haetaan dokumentin tiedot DB2-sheetiltä
  HaeDocTiedot

  ' Tarkistetaan ladattiinko dataa DB2:sta
  If DocInfo.Project = "" And DocInfo.DocNo = "" And DocInfo.ProjNo = "" And DocInfo.MetsoDocNo = "" Then
    wsErrors.Range("A1").Value = "WARNING: No document metadata found in DB2 sheet!"
    wsErrors.Range("A2").Value = "Please click 'Get Data' button first to load data from database."
    wsErrors.Range("A1").Font.Bold = True
    wsErrors.Range("A1").Font.ColorIndex = 3 ' Punainen
    Debug.Print "  VAROITUS: Ei dataa DB2:ssa - Info-sheet jää tyhjäksi"
  End If

  VaihdaInfo "Info", ThisWorkbook
  ' Revisions täytetään jo tarkistuksessa, jotta lähdetyökirja ja tuloste pysyvät synkronoituina.
  PopulateRevisionsSimple ThisWorkbook

  ' Etsitään rivimerkit TEMPLATEsta

  Dim slot As Long, groupSize As Long, fieldName As String
  For i = DocStart To DocEnd
    For j = 1 To Sarakkeita
      Arvo = wsTemplate.Cells(i, j).Value
      If Left$(Arvo, 1) = "£" Then
        If Not ParseField(Arvo, slot, groupSize, fieldName) Then Err.Raise vbObjectError + 309, , "Virheellinen merkki " & wsTemplate.Cells(i, j).Address & " " & Arvo
        If RMAX <> 0 And RMAX <> groupSize Then Err.Raise vbObjectError + 310, , "Ryhmäkoko vaihtuu solussa " & wsTemplate.Cells(i, j).Address
        RMAX = groupSize
        If Not EtsiOts(fieldName, i, j, slot) Then Virhe = True
      End If
    Next j
  Next i
  Debug.Print "RMAX", RMAX
  If Virhe Then
    wsErrors.Activate
    EndFastMode
    Debug.Print Format(Now, "hh:mm:ss") & " [Checkout ERROR] Puuttuvia otsikkoita DB1:ssä"
    RunLog "Checkout", "ERROR DB1 fields"
    MsgBox "Templatessa oli virheitä! Katso ERRORS-sheet.", vbCritical, "Virhe!"
  Else
    ThisWorkbook.Sheets("Main").Activate
    EndFastMode
    ' Varmistetaan että RMAX on asetettu — tyhjä datasetti jättäisi sen 0:ksi
    If RMAX = 0 Then
      CheckOK = False
      wsErrors.Range("A1").Value = "TEMPLATE ERROR: Yhtään rivimerkkiä (££ tai £1/2/3) ei löytynyt!"
      wsErrors.Range("A1").Font.Bold = True
      wsErrors.Range("A1").Font.ColorIndex = 3
      wsErrors.Activate
      EndFastMode
      Debug.Print Format(Now, "hh:mm:ss") & " [Checkout ERROR] RMAX=0 — template ei sisällä rivimerkkejä"
    RunLog "Checkout", "ERROR RMAX"
      MsgBox "Templatessa ei löytynyt rivimerkkejä (££ tai £1)! Katso ERRORS-sheet.", vbCritical, "RMAX-virhe"
      Exit Sub
    End If
    ValidateLinks wsTemplate, ThisWorkbook.Worksheets("DB1")
    CheckOK = True
    Debug.Print Format(Now, "hh:mm:ss") & " [Checkout] VALMIS - CheckOK=True"
    RunLog "Checkout", "OK"
    MsgBox "Tarkistus OK!", vbOKOnly, "OK!"
  End If
  Exit Sub

CheckoutError:

  Dim errMsg As String
  errMsg = "Error in Checkout: " & Err.Description & " (Error " & Err.Number & ")"

  ' Lisätään hyödyllinen konteksti yleisille virheille
  If Err.Number = vbObjectError + 1 Then
    errMsg = errMsg & vbCrLf & vbCrLf & "TEMPLATE-sheetistä puuttuu vaadittu merkki." & vbCrLf & _
             "Varmista että TEMPLATE sisältää kaikki merkit:" & vbCrLf & _
             "&&PAGE_HEADER_START, &&PAGE_HEADER_END" & vbCrLf & _
             "&&DOC_DATA_START, &&DOC_DATA_END" & vbCrLf & _
             "&&PAGE_FOOTER_START, &&PAGE_FOOTER_END" & vbCrLf & _
             "&&END"
  ElseIf Err.Number = 91 Then
    errMsg = errMsg & vbCrLf & vbCrLf & "Tämä yleensä tarkoittaa että vaadittu sheet tai objekti puuttuu." & vbCrLf & _
             "Varmista että TEMPLATE, DB1, DB2, ERRORS ja Info -sheetit ovat olemassa."
  End If

  RunLog "Checkout ERROR", errMsg
  MsgBox errMsg, vbCritical, "Checkout Error"

  ' Lokitetaan Immediate Windowiin
  Debug.Print "Checkout ERROR:"
  Debug.Print "  Number: " & Err.Number
  Debug.Print "  Description: " & Err.Description

  EndFastMode
  Err.Clear
  On Error GoTo 0
End Sub

Private Function MarkerCell(ByVal ws As Worksheet, ByVal token As String, Optional ByVal required As Boolean = True) As Range
  Dim first As Range, other As Range
  Set first = ws.Cells.Find(What:=token, After:=ws.Cells(1, 1), LookIn:=xlValues, LookAt:=xlWhole, _
      SearchOrder:=xlByRows, SearchDirection:=xlNext, MatchCase:=False, SearchFormat:=False)
  If first Is Nothing Then
    If required Then Err.Raise vbObjectError + 501, , "TEMPLATE: puuttuu " & token
    Exit Function
  End If
  Set other = ws.Cells.FindNext(After:=first)
  If Not other Is Nothing Then
    If other.Address <> first.Address Then Err.Raise vbObjectError + 502, , "TEMPLATE: " & token & " kahdesti " & first.Address & " / " & other.Address
  End If
  Set MarkerCell = first
End Function

Private Sub ReadLayout(ByVal ws As Worksheet)
  Dim f As Range, g As Range
  PHStart = MarkerCell(ws, "&&PAGE_HEADER_START").Row + 1
  PHEnd = MarkerCell(ws, "&&PAGE_HEADER_END").Row - 1
  DocStart = MarkerCell(ws, "&&DOC_DATA_START").Row + 1
  DocEnd = MarkerCell(ws, "&&DOC_DATA_END").Row - 1
  Sarakkeita = MarkerCell(ws, "&&END").Column
  If PHStart > PHEnd Or DocStart > DocEnd Or PHEnd + 1 >= DocStart - 1 Then _
    Err.Raise vbObjectError + 503, , "TEMPLATE: otsikko- tai tietoalue tyhjä tai väärässä järjestyksessä."
  Set f = MarkerCell(ws, "&&PAGE_FOOTER_START", False)
  Set g = MarkerCell(ws, "&&PAGE_FOOTER_END", False)
  PFStart = 0
  PFEnd = 0
  If (f Is Nothing) Xor (g Is Nothing) Then Err.Raise vbObjectError + 504, , "TEMPLATE: alatunnisteen merkkipari on vajaa."
  If Not f Is Nothing Then
    PFStart = f.Row + 1
    PFEnd = g.Row - 1
    If PFStart > PFEnd Or PFStart - 1 <= DocEnd + 1 Then Err.Raise vbObjectError + 505, , "TEMPLATE: tarkista alatunnisteen sijainti."
  End If
End Sub

Private Sub CheckSource()
  Dim main As Worksheet, choice As Long
  If fetchedRows = 0 Then Exit Sub
  Set main = ThisWorkbook.Worksheets("Main")
  If ThisWorkbook.Sheets("Main").Valinta1.Value Then
    choice = 0
  ElseIf ThisWorkbook.Sheets("Main").Valinta2.Value Then
    choice = 1
  Else
    choice = 2
  End If
  If CStr(main.Range("C6").Value) <> fetchedPath Or choice <> fetchedChoice Or _
     CStr(main.Cells(8 + choice, 3).Value) <> fetchedSQL Or CStr(main.Cells(12 + choice, 3).Value) <> fetchedMeta Then _
     Err.Raise vbObjectError + 506, , "Main: kanta tai kysely muuttui. Hae tiedot uudelleen."
End Sub

Private Sub ValidateLinks(ByVal tpl As Worksheet, ByVal db As Worksheet)
  Dim r As Long, j As Long, slot As Long, groupSize As Long, fld As String, token As String
  Dim note As Comment, k As Long, seen(1 To 9) As Boolean, endCol As Long
  Dim names As Object, key As String, dataEnd As Long
  Set names = CreateObject("Scripting.Dictionary")
  names.CompareMode = vbTextCompare
  endCol = db.Cells(1, db.Columns.Count).End(xlToLeft).Column
  For k = 1 To endCol
    key = Trim$(CStr(db.Cells(1, k).Value))
    If Len(key) = 0 Then Err.Raise vbObjectError + 507, , "DB1: tyhjä otsikko " & db.Cells(1, k).Address
    If names.Exists(key) Then
      names(key) = 0
    Else
      names.Add key, k
    End If
  Next k
  For r = DocStart To DocEnd
    dataEnd = tpl.Cells(r, tpl.Columns.Count).End(xlToLeft).Column
    For j = 1 To Application.Max(Sarakkeita, dataEnd)
      token = CStr(tpl.Cells(r, j).Value)
      Set note = tpl.Cells(r, j).Comment
      If Left$(token, 1) = "£" Then
        If j > Sarakkeita Then Err.Raise vbObjectError + 508, , "TEMPLATE: kenttä &&END-rajan jälkeen " & tpl.Cells(r, j).Address
        If Not ParseField(token, slot, groupSize, fld) Then Err.Raise vbObjectError + 509, , "TEMPLATE: virhe " & token
        If groupSize <> RMAX Or Not names.Exists(fld) Then Err.Raise vbObjectError + 510, , "Tarkista kenttä " & token
        k = names(fld)
        If k = 0 Then Err.Raise vbObjectError + 511, , "DB1: päällekkäinen otsikko " & fld
        If note Is Nothing Then Err.Raise vbObjectError + 512, , "Suorita Checkout uudelleen: " & token
        If note.Text <> CStr(slot) & ":" & CStr(k) Then Err.Raise vbObjectError + 513, , "Kenttä muuttui. Suorita Checkout: " & token
        seen(slot) = True
      ElseIf Not note Is Nothing Then
        Err.Raise vbObjectError + 514, , "TEMPLATE: odottamaton linkki " & tpl.Cells(r, j).Address
      End If
    Next j
  Next r
  For k = 1 To RMAX
    If Not seen(k) Then Err.Raise vbObjectError + 515, , "TEMPLATE: tietuepaikka puuttuu " & k & "/" & RMAX
  Next k
End Sub

Private Sub RowSizes(ByVal tpl As Worksheet, ByVal dst As Worksheet, ByVal first As Long, ByVal last As Long, ByVal outRow As Long)
  Dim i As Long
  For i = first To last
    With dst.Rows(outRow + i - first)
      .Hidden = False
      If Not tpl.Rows(i).Hidden Then .RowHeight = tpl.Rows(i).RowHeight
      If first <> DocStart Then .Hidden = tpl.Rows(i).Hidden
    End With
  Next i
End Sub

Private Function HasFilterView(ByVal dst As Worksheet) As Boolean
  Dim sh As Worksheet, viewName As String
  viewName = "Suodatus"
  If StrComp(dst.Name, viewName, vbTextCompare) = 0 Then viewName = "Suodatus_DB1"
  For Each sh In dst.Parent.Worksheets
    If StrComp(sh.Name, viewName, vbTextCompare) = 0 Then
      HasFilterView = sh.AutoFilterMode
      Exit Function
    End If
  Next sh
End Function

Private Function FilterMatches(ByVal ws As Worksheet, ByVal target As Range) As Boolean
  Dim observed As Range, info As String
  On Error GoTo ReadFailed
  info = ws.Name & " expected=" & target.Address
  Set observed = ws.AutoFilter.Range
  If observed.Parent Is ws Then
    FilterMatches = (observed.Areas.Count = 1 And observed.Row = target.Row And _
                     observed.Column = target.Column And observed.Rows.Count = target.Rows.Count And _
                     observed.Columns.Count = target.Columns.Count)
  End If
  RunLog "Filter", info & " actual=" & observed.Address & " match=" & FilterMatches
  Exit Function
ReadFailed:
  RunLog "Filter", info & " read_error=" & Err.Number & " " & Err.Description
End Function

Private Function ApplyListFilter(ByVal ws As Worksheet, ByVal target As Range) As Boolean
  Dim attempt As Long
  ws.Activate
  For attempt = 1 To 2
    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    target.AutoFilter
    If FilterMatches(ws, target) Then
      ApplyListFilter = True
      Exit Function
    End If
  Next attempt
  If ws.AutoFilterMode Then ws.AutoFilterMode = False
End Function

Private Sub SetListFilter(ByVal tpl As Worksheet, ByVal dst As Worksheet, ByVal db As Worksheet, ByVal header As Long, _
                          ByVal lastBody As Long, ByVal records As Long)
  Dim viewSheet As Worksheet, rng As Range, merged As Variant, useView As Boolean, note As Comment
  Dim used As Object, src As Long, j As Long, n As Long, first As Long, k As Long, viewName As String
  Set rng = dst.Range(dst.Cells(header, 1), dst.Cells(lastBody, Sarakkeita))
  merged = rng.MergeCells
  useView = (RMAX <> 1 Or DocStart <> DocEnd)
  If IsNull(merged) Then
    useView = True
  ElseIf merged Then
    useView = True
  End If
  If dst.AutoFilterMode Then dst.AutoFilterMode = False
  If Not useView Then
    If Application.CountA(rng.Rows(1)) = 0 Then useView = True
  End If
  If Not useView Then
    If ApplyListFilter(dst, rng) Then Exit Sub
    RunLog "Filter", "fallback=separate_view"
  End If
  ' Never filter part of a multi-row record. Only projected fields are included.
  Set viewSheet = dst.Parent.Worksheets.Add(After:=dst.Parent.Worksheets(dst.Parent.Worksheets.Count))
  viewName = "Suodatus"
  If StrComp(dst.Name, viewName, vbTextCompare) = 0 Then viewName = "Suodatus_DB1"
  viewSheet.Name = viewName
  Set used = CreateObject("Scripting.Dictionary")
  For Each note In tpl.Comments
    If note.Parent.Row >= DocStart And note.Parent.Row <= DocEnd Then
      src = CLng(Split(note.Text, ":")(1))
      If Not used.Exists(src) Then
        used.Add src, True
        j = j + 1
        viewSheet.Columns(j).ColumnWidth = Application.Min(55, Application.Max(12, tpl.Columns(note.Parent.Column).ColumnWidth))
        For first = 1 To records + 1 Step 4096
          n = Application.Min(4096, records + 2 - first)
          With viewSheet.Cells(first, j).Resize(n, 1)
            .NumberFormat = "@"
            .Value2 = db.Cells(first, src).Resize(n, 1).Value2
          End With
        Next first
      End If
    End If
  Next note
  If j = 0 Then Err.Raise vbObjectError + 517, , "Suodatusnäkymästä puuttuvat kentät."
  With viewSheet.Cells(1, 1).Resize(1, j)
    .Font.Bold = True
    .Interior.Color = RGB(219, 232, 244)
  End With
  Set rng = viewSheet.Cells(1, 1).Resize(records + 1, j)
  If Not ApplyListFilter(viewSheet, rng) Then Err.Raise vbObjectError + 516, , "Suodatusalue ei vastaa tietoaluetta. Katso loki."
  dst.Activate
  RunLog "Filter", "view=" & viewName & " fields=" & j
End Sub

Private Sub PageLayout(ByVal tpl As Worksheet, ByVal dst As Worksheet, ByVal header As Long, ByVal lastBody As Long)
  Dim last As Long, j As Long, atRow As Long, atCol As Long, pb As Object, mapped As Long
  Dim h As Long, v As Long, splitCount As Long, rowsPer As Long, reason As String
  last = lastBody
  If AddFooter Then last = last + PFEnd - PFStart + 1
  rowsPer = DocEnd - DocStart + 1
  For j = 1 To Sarakkeita
    If Not tpl.Columns(j).Hidden Then
      dst.Columns(j).Hidden = False
      dst.Columns(j).ColumnWidth = tpl.Columns(j).ColumnWidth
    Else
      dst.Columns(j).Hidden = True
    End If
  Next j
  RowSizes tpl, dst, PHStart, PHEnd, 1
  If AddFooter Then RowSizes tpl, dst, PFStart, PFEnd, lastBody + 1
  dst.Activate
  With dst.PageSetup
    .PrintTitleRows = "$1:$" & header
  End With
  SetPrintBounds dst, last, Sarakkeita
  ' Keep the copied paper size, orientation, scaling, margins and vertical breaks.
  On Error GoTo PageWarning
  For j = dst.HPageBreaks.Count To 1 Step -1
    If dst.HPageBreaks(j).Type = xlPageBreakManual Then dst.HPageBreaks(j).Delete
  Next j
  For Each pb In tpl.HPageBreaks
    If pb.Type = xlPageBreakManual Then
      atRow = pb.Location.Row
      mapped = 0
      If atRow > PHStart And atRow <= PHEnd Then mapped = atRow - PHStart + 1
      If atRow = DocStart Then mapped = header + 1
      If AddFooter And atRow >= PFStart And atRow <= PFEnd Then mapped = lastBody + 1 + atRow - PFStart
      If mapped > 1 And mapped <= last Then
        dst.HPageBreaks.Add Before:=dst.Cells(mapped, 1)
      Else
        RunLog "Page WARN", "unmapped manual source row=" & atRow
      End If
    End If
  Next pb
  dst.DisplayPageBreaks = True
  h = dst.HPageBreaks.Count
  v = dst.VPageBreaks.Count
  For Each pb In dst.HPageBreaks
    atRow = pb.Location.Row
    If atRow > header And atRow <= lastBody Then
      If (atRow - header - 1) Mod rowsPer <> 0 Then splitCount = splitCount + 1
    End If
    RunLog "Page", "next_row=" & atRow
  Next pb
  For Each pb In dst.VPageBreaks
    RunLog "Page", "next_column=" & pb.Location.Column & " type=" & pb.Type
    If pb.Location.Column = Sarakkeita Then
      RunLog "Page WARN", "last_column_separate=" & Sarakkeita
      MsgBox "Viimeinen sarake alkaa eri sivulta. Tarkista tulostuksen esikatselu ja TEMPLATE-skaalaus.", vbExclamation
    End If
  Next pb
  RunLog "Page", "area=" & dst.PageSetup.PrintArea & " horizontal=" & h & " vertical=" & v & " split_blocks=" & splitCount
  If splitCount > 0 Then RunLog "Page WARN", "split_blocks=" & splitCount
  If splitCount > 0 Then MsgBox "Sivunvaihto jakaa tietuelohkon " & splitCount & " kohdassa. Tarkista tulostuksen esikatselu.", vbExclamation
  Exit Sub
PageWarning:
  reason = Err.Description
  RunLog "Page WARN", reason
  MsgBox "Sivunvaihtoja ei voitu tarkistaa. Tarkista tulostin ja tulostuksen esikatselu." & vbCrLf & reason, vbExclamation
End Sub

Private Function PrintBoundsOK(ByVal ws As Worksheet, ByVal nr As Long, ByVal nc As Long) As Boolean
  Dim desired As Range, actual As Range, areaName As Name, named As Range
  On Error GoTo MissingArea
  Set desired = ws.Cells(1, 1).Resize(nr, nc)
  Set actual = ws.Range(ws.PageSetup.PrintArea)
  If actual.Address <> desired.Address Then Exit Function
  For Each areaName In ws.Names
    If LCase$(Mid$(areaName.Name, InStrRev(areaName.Name, "!") + 1)) = "print_area" Then
      Set named = areaName.RefersToRange
      If named.Parent Is ws Then PrintBoundsOK = (named.Address = desired.Address)
      Exit Function
    End If
  Next areaName
MissingArea:
End Function

Private Sub SetPrintBounds(ByVal ws As Worksheet, ByVal nr As Long, ByVal nc As Long)
  Dim addr As String, prefix As String
  Application.PrintCommunication = True
  addr = ws.Cells(1, 1).Resize(nr, nc).Address
  prefix = "'" & Replace(ws.Name, "'", "''") & "'!"
  If PrintBoundsOK(ws, nr, nc) Then Exit Sub
  ws.PageSetup.PrintArea = addr
  If Not PrintBoundsOK(ws, nr, nc) Then
    RunLog "PrintArea", "setting local name " & addr
    ws.Names.Add Name:=prefix & "Print_Area", RefersTo:="=" & prefix & addr
  End If
  If Not PrintBoundsOK(ws, nr, nc) Then Err.Raise vbObjectError + 524, , "Tulostusaluetta ei voitu vahvistaa " & addr
End Sub

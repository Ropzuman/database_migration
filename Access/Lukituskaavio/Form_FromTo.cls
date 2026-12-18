Option Compare Database
Option Explicit

Private Sub Command0_Click()
Dim DB As DAO.Database
Dim qry As DAO.Recordset
Dim tbl As DAO.Recordset
Dim qry2 As DAO.Recordset
Dim Haku As Object
Dim Osumat As Object
Dim PaivitysSQL As String
Dim Sivu As String
Dim Avain As String
Dim SivutText4 As Object
Dim SivutText1 As Object
Dim Tekstit4 As Object
Dim Tekstit1 As Object
Dim Kohteet As Object
Dim Lahteet As Object
Dim Rivi As Variant
Dim Avain2 As String
Dim Vaihe As String
Dim Tallennettu As Boolean
Dim VirheKuvaus As String

On Error GoTo ErrorHandler
DoCmd.Hourglass True
Set DB = CurrentDb

PaivitysSQL = DB.QueryDefs("to_letter_update").SQL
Set Haku = CreateObject("VBScript.RegExp")
Haku.Pattern = "Right\s*\(\s*\[dwg\]\s*,\s*3\s*\)"
Haku.IgnoreCase = True
Haku.Global = True
Set Osumat = Haku.Execute(PaivitysSQL)
If Osumat.Count <> 1 Then
    Err.Raise vbObjectError + 2204, "Command0_Click", "To_Letter_Update-kyselyn sivunumerolauseketta ei tunnistettu."
End If
PaivitysSQL = Haku.Replace(PaivitysSQL, "FromToSivu([dwg])")

Set tbl = DB.OpenRecordset("DATA9", dbOpenDynaset)
If tbl.EOF Then
    Err.Raise vbObjectError + 2205, "Command0_Click", "DATA9-taulussa ei ole käsiteltäviä blokkeja."
End If
Do Until tbl.EOF
    Sivu = FromToSivu(tbl!DWG)
    tbl.MoveNext
Loop

' Linkitettyjä tauluja käyttävät kyselyt eivät toimi transaktiossa (virhe 3246), joten tiedot tarkistetaan ennen muutoksia.
DB.Execute PaivitysSQL, dbFailOnError

Vaihe = "FromInt/ToInt-kyselyjen avaus"
Set qry = DB.OpenRecordset("FromInt", dbOpenSnapshot)
Set qry2 = DB.OpenRecordset("ToInt", dbOpenSnapshot)
If qry.EOF Or qry2.EOF Then
    Err.Raise vbObjectError + 2206, "Command0_Click", "FromInt- tai ToInt-kysely ei palauttanut blokkeja."
End If

Set SivutText4 = CreateObject("Scripting.Dictionary")
Set SivutText1 = CreateObject("Scripting.Dictionary")
Set Tekstit4 = CreateObject("Scripting.Dictionary")
Set Tekstit1 = CreateObject("Scripting.Dictionary")
Tekstit4.CompareMode = vbTextCompare
Tekstit1.CompareMode = vbTextCompare
Set Kohteet = CreateObject("Scripting.Dictionary")
Set Lahteet = CreateObject("Scripting.Dictionary")
SivutText4.CompareMode = vbTextCompare
SivutText1.CompareMode = vbTextCompare
Kohteet.CompareMode = vbTextCompare
Lahteet.CompareMode = vbTextCompare

' Kaikki laskenta tehdään muistissa vain luettavilla kyselyillä; DATA9 päivitetään vasta lopuksi.
Vaihe = "From-blokkien lukeminen"
Do Until qry.EOF
    Avain = FromToAvain(qry!Text_4, qry!out_4)
    If Avain <> "" Then FromToLisaSivu SivutText4, Avain, FromToSivu(qry!DWG)
    Avain = FromToAvain(qry!Text_1, qry!out_4)
    If Avain <> "" Then FromToLisaSivu SivutText1, Avain, FromToSivu(qry!DWG)
    qry.MoveNext
Loop

Vaihe = "To-blokkien lukeminen"
Do Until qry2.EOF
    Rivi = Array("", "", "")
    Avain = FromToAvain(qry2!Text_4, qry2!out_4)
    If Avain <> "" Then
        If SivutText4.Exists(Avain) Then FromToLisaRiville Rivi, SivutText4(Avain)
    End If
    Avain2 = FromToAvain(qry2!Text_1, qry2!out_4)
    If Avain2 <> "" Then
        If SivutText1.Exists(Avain2) Then FromToLisaRiville Rivi, SivutText1(Avain2)
    End If
    Kohteet(FromToRivinAvain(qry2!DWG, qry2!HANDLE)) = Rivi
    If Avain <> "" Then Tekstit4(Avain) = qry2!Text_5
    If Avain2 <> "" Then Tekstit1(Avain2) = qry2!Text_5
    qry2.MoveNext
Loop

qry.MoveFirst
Vaihe = "From-blokkien Text_5-arvojen laskenta"
Do Until qry.EOF
    Avain = FromToAvain(qry!Text_4, qry!out_4)
    Avain2 = FromToAvain(qry!Text_1, qry!out_4)
    If Avain <> "" And Tekstit4.Exists(Avain) Then
        Lahteet(FromToRivinAvain(qry!DWG, qry!HANDLE)) = Tekstit4(Avain)
    End If
    If Avain2 <> "" And Tekstit1.Exists(Avain2) Then
        Lahteet(FromToRivinAvain(qry!DWG, qry!HANDLE)) = Tekstit1(Avain2)
    End If
    qry.MoveNext
Loop
qry2.Close
qry.Close
Set qry2 = Nothing
Set qry = Nothing

Vaihe = "DATA9-taulun päivitys"
tbl.Close
Set tbl = DB.OpenRecordset("DATA9", dbOpenDynaset)
Do Until tbl.EOF
    Avain = FromToRivinAvain(tbl!DWG, tbl!HANDLE)
    tbl.Edit
    tbl!to2 = ""
    tbl!to3 = ""
    tbl!to4 = ""
    If Kohteet.Exists(Avain) Then
        Rivi = Kohteet(Avain)
        tbl!to2 = Mid$(Rivi(0), IIf(Left$(Rivi(0), 1) = ",", 2, 1))
        tbl!to3 = Mid$(Rivi(1), IIf(Left$(Rivi(1), 1) = ",", 2, 1))
        tbl!to4 = Mid$(Rivi(2), IIf(Left$(Rivi(2), 1) = ",", 2, 1))
    End If
    If Lahteet.Exists(Avain) Then tbl!Text_5 = Lahteet(Avain)
    tbl.Update
    tbl.MoveNext
Loop
tbl.Close
Set tbl = Nothing
Tallennettu = True
DoCmd.Hourglass False
DoCmd.OpenTable "DATA9"
Exit Sub

ErrorHandler:
VirheKuvaus = Err.Description
On Error Resume Next
If Not qry2 Is Nothing Then qry2.Close
If Not qry Is Nothing Then qry.Close
If Not tbl Is Nothing Then tbl.Close
DoCmd.Hourglass False
On Error GoTo 0
If Tallennettu Then
    MsgBox "FromTo-tiedot tallennettiin, mutta DATA9-taulun avaaminen epäonnistui: " & VirheKuvaus, vbExclamation
Else
    MsgBox "FromTo-tietojen muodostus epäonnistui. Tarkista DATA9-taulun tila. Vaihe: " & Vaihe & ". " & VirheKuvaus, vbCritical
End If

End Sub

Private Function FromToAvain(ByVal Arvo1 As Variant, ByVal Arvo2 As Variant) As String
  Dim Teksti1 As String

  If IsNull(Arvo1) Or IsNull(Arvo2) Then Exit Function
  Teksti1 = CStr(Arvo1)
  FromToAvain = "A" & CStr(Len(Teksti1)) & ":" & Teksti1 & CStr(Arvo2)
End Function

Private Sub FromToLisaSivu(ByVal Kokoelmat As Object, ByVal Avain As String, ByVal Sivu As String)
  Dim Sivut As Collection

  If Not Kokoelmat.Exists(Avain) Then
    Set Sivut = New Collection
    Kokoelmat.Add Avain, Sivut
  Else
    Set Sivut = Kokoelmat(Avain)
  End If
  Sivut.Add Sivu
End Sub

Private Function FromToRivinAvain(ByVal Piirustus As Variant, ByVal Kahva As Variant) As String
  FromToRivinAvain = CStr(Piirustus & "") & "|" & CStr(Kahva & "")
End Function

' Lisää sivut kohderivin To2-To4-kenttiin; kenttä vaihtuu, kun se on täynnä (yli 26 merkkiä).
Private Sub FromToLisaRiville(ByRef Rivi As Variant, ByVal Sivut As Collection)
  Dim Sivunro As Variant
  Dim Indeksi As Long

  For Each Sivunro In Sivut
    If Len(Rivi(1)) > 26 Then
      Indeksi = 2
    ElseIf Len(Rivi(0)) > 26 Then
      Indeksi = 1
    Else
      Indeksi = 0
    End If
    Rivi(Indeksi) = Rivi(Indeksi) & "," & CStr(Sivunro)
  Next Sivunro
End Sub
Private Sub Command12_Click()
' Vie DATA9-taulun tiedot AutoCAD-piirustuksissa oleviin blokkeihin
Dim Taul As DAO.Recordset
Dim oBlock As Object  ' AcadBlockReference — myöhäinen sidonta 64-bit-yhteensopivuuden vuoksi
Dim Asiakirjat As Object
Dim NykyinenDokumentti As Object
Dim ATTRIB As Variant
Dim i As Long
Dim KokoPolku As String
Dim Hakemisto As String
Dim Piirustus As String
Dim Avaintaulu As Variant
Dim VirheKuvaus As String

On Error GoTo ErrorHandler
Set Taul = CurrentDb.OpenRecordset("SELECT * FROM DATA9 ORDER BY Path, DWG", dbOpenSnapshot)
If Taul.EOF Then Err.Raise vbObjectError + 2210, "Command12_Click", "DATA9-taulussa ei ole vietäviä tietoja."

On Error Resume Next
Err.Clear
Set oACAD = GetObject(, "AutoCAD.Application")
If Err.Number <> 0 Then
  VirheKuvaus = Err.Description
  Err.Clear
  On Error GoTo ErrorHandler
  Err.Raise vbObjectError + 2211, "Command12_Click", "Käynnissä olevaa AutoCADiä ei löytynyt: " & VirheKuvaus
End If
On Error GoTo ErrorHandler

Set Asiakirjat = CreateObject("Scripting.Dictionary")
Asiakirjat.CompareMode = vbTextCompare
Do While Not Taul.EOF
    Hakemisto = CStr(Taul.Fields("Path").Value)
    If Right$(Hakemisto, 1) <> "\" Then Hakemisto = Hakemisto & "\"
    Piirustus = CStr(Taul.Fields("DWG").Value)
    If LCase$(Right$(Piirustus, 4)) <> ".dwg" Then Piirustus = Piirustus & ".dwg"
    KokoPolku = Hakemisto & Piirustus
    If Not Asiakirjat.Exists(KokoPolku) Then
      If Dir$(KokoPolku) = "" Then
        Err.Raise vbObjectError + 2212, "Command12_Click", "Piirustustiedostoa ei löydy: " & KokoPolku
      End If
      Set NykyinenDokumentti = oACAD.Documents.Open(KokoPolku, False)
      Asiakirjat.Add KokoPolku, NykyinenDokumentti
    End If
    Set NykyinenDokumentti = Asiakirjat(KokoPolku)
    Set oBlock = NykyinenDokumentti.HandleToObject(Taul.Fields("HANDLE").Value)
    ATTRIB = oBlock.GetAttributes
    For i = 0 To UBound(ATTRIB)
      ATTRIB(i).TextString = Taul.Fields(ATTRIB(i).TagString)
    Next i
    Taul.MoveNext
Loop

For Each Avaintaulu In Asiakirjat.Keys
  Set NykyinenDokumentti = Asiakirjat(CStr(Avaintaulu))
  NykyinenDokumentti.Save
Next Avaintaulu

For Each Avaintaulu In Asiakirjat.Keys
  Set NykyinenDokumentti = Asiakirjat(CStr(Avaintaulu))
  NykyinenDokumentti.Close
Next Avaintaulu
Taul.Close
Set Taul = Nothing
Set Asiakirjat = Nothing
Set NykyinenDokumentti = Nothing
Set oBlock = Nothing
Set oACAD = Nothing
Set oDOC = Nothing
Exit Sub

ErrorHandler:
VirheKuvaus = Err.Description
On Error Resume Next
If Not Taul Is Nothing Then Taul.Close
If Not Asiakirjat Is Nothing Then
  For Each Avaintaulu In Asiakirjat.Keys
    Set NykyinenDokumentti = Asiakirjat(CStr(Avaintaulu))
    NykyinenDokumentti.Close False
  Next Avaintaulu
End If
Set NykyinenDokumentti = Nothing
Set Asiakirjat = Nothing
Set Taul = Nothing
Set oBlock = Nothing
Set oACAD = Nothing
Set oDOC = Nothing
On Error GoTo 0
MsgBox "Tietojen vienti AutoCAD-piirustuksiin epäonnistui: " & VirheKuvaus, vbCritical, "Virhe"
End Sub

Private Sub Command5_Click()
'Listataan tiedostot polussa
Dim FS As Object
Dim Tied As String
Set FS = CreateObject("Scripting.FileSystemObject")
If Me.TPolku.Value <> "" Then
  If Right$(Me.TPolku.Value, 1) <> "\" Then
   Me.TPolku.Value = Me.TPolku.Value & "\"
  End If
Else
  MsgBox "Kirjoita ensin polku.", vbCritical, "Listaa tiedostot"
  Exit Sub
End If

If FS.FolderExists(Me.TPolku.Value) Then
  ' Tyhjennetään lista riippumatta siitä, onko siinä otsikkoriviä
  Me.Lista.RowSource = ""
  Tied = Dir(Me.TPolku & "*.dwg")
  Do While Tied <> ""
    Me.Lista.AddItem Tied
    Tied = Dir()
  Loop
Else
  MsgBox "Virheellinen polku", vbCritical, "Listaa tiedostot"
End If
End Sub

Private Sub Command6_Click()
  NoudaTiedot True
 
End Sub
Private Sub NoudaTiedot(Listalta As Boolean)
  Dim i As Long
  Dim Tied As String
  Dim DB As DAO.Database
  Dim TransaktioAuki As Boolean
  Dim TuontiValmis As Boolean
  Dim virheKuvaus As String

  On Error GoTo ErrorHandler
  Set oACAD = GetObject(, "AutoCAD.Application")
  If oACAD Is Nothing Then Err.Raise vbObjectError + 2200, "NoudaTiedot", "Käynnissä olevaa AutoCADia ei löytynyt."

  Set DB = CurrentDb
  DBEngine.Workspaces(0).BeginTrans
  TransaktioAuki = True
  DB.Execute "DELETE * FROM DATA9", dbFailOnError
  If Listalta Then
    For i = 1 To Me.Lista.ItemsSelected.Count
      PoimiTiedot DB, CStr(Me.Lista.ItemData(Me.Lista.ItemsSelected(i - 1)))
    Next i
  Else
    Tied = Dir(Me.TPolku & "*.dwg")
    Do While Tied <> ""
      PoimiTiedot DB, Tied
      Tied = Dir()
    Loop
  End If

  DBEngine.Workspaces(0).CommitTrans
  TransaktioAuki = False
  TuontiValmis = True
  Set oDOC = Nothing
  Set oACAD = Nothing
  Set DB = Nothing
  DoCmd.OpenTable "DATA9"
  Exit Sub

ErrorHandler:
  virheKuvaus = Err.Description
  On Error Resume Next
  If TransaktioAuki Then DBEngine.Workspaces(0).Rollback
  Set oDOC = Nothing
  Set oACAD = Nothing
  Set DB = Nothing
  On Error GoTo 0
  If TuontiValmis Then
    MsgBox "Tietojen tuonti tallennettiin, mutta DATA9-taulun avaaminen epäonnistui: " & virheKuvaus, vbExclamation
  Else
    MsgBox "Tietojen tuonti epäonnistui. DATA9-taulu palautettiin ennalleen: " & virheKuvaus, vbCritical
  End If
End Sub

Private Sub PoimiTiedot(ByVal DB As DAO.Database, ByVal Tiedosto As String)
  Dim FT(0) As Integer
  Dim FD(0) As Variant
  Dim TiedostonDOC As Object
  Dim Joukko As Object  ' AutoCAD-valintajoukko, myöhäinen sidonta
  Dim i As Long, j As Long
  Dim Taul As DAO.Recordset
  Dim ATTRIB As Variant
  Dim TNimi As String
  Dim virheNumero As Long
  Dim virheKuvaus As String

  On Error GoTo ErrorHandler
  Set Taul = DB.OpenRecordset("DATA9", dbOpenDynaset)
  FT(0) = 2       ' DXF-ryhmäkoodi: objektin nimi
  FD(0) = Me.FROMTOBLOCKS.Value
  Set TiedostonDOC = oACAD.Documents.Open(Me.TPolku & Tiedosto)
  Set Joukko = TiedostonDOC.SelectionSets.Add("APUFROMTO")
  Joukko.Select AC_SELECTION_SET_ALL, , , FT, FD
  TNimi = Left$(Tiedosto, Len(Tiedosto) - 4)
  For i = 0 To Joukko.Count - 1
    ATTRIB = Joukko(i).GetAttributes
    Taul.AddNew
    Taul.Fields("PATH") = Me.TPolku
    Taul.Fields("DWG") = TNimi
    Taul.Fields("HANDLE") = Joukko(i).Handle
    Taul.Fields("BLOCK") = Joukko(i).Name
    For j = 0 To UBound(ATTRIB)
      Taul.Fields(ATTRIB(j).TagString) = ATTRIB(j).TextString
    Next j
    Taul.Update
  Next i

  Taul.Close
  Set Taul = Nothing
  Joukko.Delete
  Set Joukko = Nothing
  TiedostonDOC.Close False
  Set TiedostonDOC = Nothing
  Exit Sub

ErrorHandler:
  virheNumero = Err.Number
  virheKuvaus = Err.Description
  On Error Resume Next
  If Not Taul Is Nothing Then Taul.Close
  Set Taul = Nothing
  If Not Joukko Is Nothing Then Joukko.Delete
  Set Joukko = Nothing
  If Not TiedostonDOC Is Nothing Then TiedostonDOC.Close False
  Set TiedostonDOC = Nothing
  On Error GoTo 0
  Err.Raise virheNumero, "PoimiTiedot", virheKuvaus
End Sub

Private Sub Command7_Click()
  NoudaTiedot False
End Sub

Private Sub Form_Load()
  Me.TPolku.Value = DLookup("[VALUE]", "SETTINGS", "SETTING = 'FROMTOPATH'")
  Me.FROMTOBLOCKS.Value = DLookup("[VALUE]", "SETTINGS", "SETTING = 'FROMTOBLOCKS'")
End Sub

Private Sub Form_Unload(Cancel As Integer)
  PaivitaPolku
End Sub


Private Sub FROMTOBLOCKS_AfterUpdate()
 CurrentDb.Execute "UPDATE SETTINGS SET SETTINGS.[VALUE] = '" & Me.FROMTOBLOCKS.Value & "' WHERE (((SETTINGS.SETTING)='FROMTOBLOCKS'));"
End Sub

Private Sub TPolku_AfterUpdate()
  PaivitaPolku
End Sub
Private Sub PaivitaPolku()
 CurrentDb.Execute "UPDATE SETTINGS SET SETTINGS.[VALUE] = '" & Me.TPolku.Value & "' WHERE (((SETTINGS.SETTING)='FROMTOPATH'));"
End Sub

Option Compare Database
Option Explicit
Public BaseDWG1 As String
Public BaseDWG2 As String
Public BasePath As String
Public SavePath As String
Public OldText As String
Public oBlock As Object  ' AcadBlockReference - muutettu late binding (64-bit)

Private Sub Blokki_BeforeUpdate(Cancel As Integer)
Dim TAttrib As String
Dim i As Integer
  
  TKuva.VALUE = DLookup("[IMAGE]", "SETTINGS", "[VALUE]='" & Blokki.VALUE & "'")
  TAttrib = Blokki.Column(1, Blokki.ListIndex)
  
  For i = 1 To 5
    Controls("Text_" & i).BackColor = RGB(255, 0, 0)
    Controls("T_IN" & i).BackColor = RGB(255, 0, 0)
    Controls("T_OUT" & i).BackColor = RGB(255, 0, 0)
    
    If InStr(TAttrib, "T" & i) Then
      Controls("Text_" & i).BackColor = RGB(60, 255, 60)
    End If
    If InStr(TAttrib, "I" & i) Then
      Controls("T_IN" & i).BackColor = RGB(60, 255, 60)
    End If
    If InStr(TAttrib, "O" & i) Then
      Controls("T_OUT" & i).BackColor = RGB(60, 255, 60)
    End If
  
  Next i
End Sub

Private Sub Blokki_Change()

'If Blokki.VALUE = "transition2KKS" Then
'    If Text_2.VALUE = "open" Then
'    Text_2.VALUE = Text_2.VALUE & " LIMIT"
'    Else
'    If Text_2.VALUE = "close" Then
'    Text_2.VALUE = Text_2.VALUE & " LIMIT"
'    End If
'    End If
'End If

'If Blokki.VALUE = "transition2kks" And Text_4.VALUE Like "*M*" Then
'    Text_2.VALUE = "RUN"
'Else
'    Text_2.VALUE = Text_2.VALUE
'End If

'If Blokki.VALUE = "To_Sec_V" And T_OUT4.VALUE Like "*reset*" Then
'    Text_5.VALUE = "R:"
'Else
'    Text_5.VALUE = ""
'End If
'If Blokki.VALUE = "transition2" And Left(Right(Text_4.VALUE, 2), 1) = "M" Then

'If Blokki.VALUE = "From_Page_Acc_N" Then
'    OldText = Text_1.VALUE
'    Text_1.VALUE = Loop_text.VALUE
'Else
'    Text_1.VALUE = OldText
'    OldText = Text_1.VALUE
'End If

End Sub

Private Sub Blokki_Click()
'If Blokki.VALUE = "transition2" And Text_4.VALUE Like "*M*" Then
'Text_2.VALUE = "RUN"
'Else
'Text_2.VALUE = Text_2.VALUE
'End If
End Sub

Private Sub BMuokkaa_Click()
'Muokkaa blokkia
On Error GoTo ErrorHandler
  
If BMuokkaa.Caption = "Muokkaa blokkia" Then
  If LueAttribuutit Then
    BMuokkaa.Caption = "Vie blokkiin"
    BMuokkaa.FontBold = True
  End If
Else
  KirjoitaAttribuutit
  Set oBlock = Nothing
  BMuokkaa.Caption = "Muokkaa blokkia"
  BMuokkaa.FontBold = False
End If
  Exit Sub
  
ErrorHandler:
  MsgBox "Error: " & Err.Description, vbCritical
End Sub
Private Function LueAttribuutit() As Boolean
'Luetaan attibuutit blokista formiin
Dim Valinta As Object  ' AcadObject - muutettu late binding (64-bit)
Dim Point(0 To 2) As Double
Dim BlockNimi As String
Dim Oikea As Boolean
Dim i As Integer
Dim Asetukset As DAO.Recordset
Dim oAttrib As Variant
On Error GoTo ErrorHandler

  AppActivate oACAD.Caption
  'oDOC.SendCommand "^C^C" & vbCrLf  'Chr(27) & Chr(27) 'Varmistetaan ett‰ ollaan poistuttu komennosta
  oDOC.Utility.GetEntity Valinta, Point, "Choose Device..."
  
  If Valinta.ObjectName = "AcDbBlockReference" Then
    Set Asetukset = CurrentDb.OpenRecordset("SETTINGS")
    BlockNimi = UCase$(Valinta.Name)
    Do While Not Asetukset.EOF 'Tarkistetaan ett‰ blokin nimi lˆytyy luettelosta
      If UCase$(Asetukset.Fields("[VALUE]")) = BlockNimi Then   'Lˆyty
        Oikea = True
        Exit Do
      End If
      Asetukset.MoveNext
    Loop
    If Oikea Then
      If Valinta.HasAttributes Then
        LueAttribuutit = True
        Set oBlock = Valinta
        oAttrib = oBlock.GetAttributes
        TaytaTextBoxit oAttrib
      End If
    End If
  End If
  If LueAttribuutit = False Then
    MsgBox "Virhe blokin valinnassa!", vbOKOnly, "Muokkaa blokkia"
  End If
  AktivoiAccessIkkuna
  Exit Function
  
ErrorHandler:
  MsgBox "Error: " & Err.Description, vbCritical
  LueAttribuutit = False
End Function
Private Sub KirjoitaAttribuutit()
Dim i As Integer
Dim oAttrib As Variant
On Error GoTo ErrorHandler

'Kirjoitetaan attribuutit formista takaisin blokkiin
If Not oBlock Is Nothing Then
    oAttrib = oBlock.GetAttributes
    For i = 0 To UBound(oAttrib)
      With oAttrib(i)
        Select Case Left$(UCase$(.TagString), Len(.TagString) - 1)
          Case "TEXT_", "TXT"
            .TextString = IIf(IsNull(Controls("Text_" & Right$(.TagString, 1))), "", Controls("Text_" & Right$(.TagString, 1)))
          Case "IN_"
            .TextString = IIf(IsNull(Controls("T_IN" & Right$(.TagString, 1))), "", Controls("T_IN" & Right$(.TagString, 1)))
          Case "OUT_"
            .TextString = IIf(IsNull(Controls("T_OUT" & Right$(.TagString, 1))), "", Controls("T_OUT" & Right$(.TagString, 1)))
        End Select
      End With
    Next i
End If
  Exit Sub
  
ErrorHandler:
  MsgBox "Error: " & Err.Description, vbCritical
End Sub


Private Sub Command119_Click()
'Avaa uusi pohjakuva
On Error GoTo ErrorHandler
  
  Set oDOC = oACAD.Documents.Open(BasePath & BaseDWG2 & ".dwg", True)
  oACAD.ZoomExtents
  AppActivate oACAD.Caption
  Exit Sub
  
ErrorHandler:
  MsgBox "Error: " & Err.Description, vbCritical
End Sub
' Palauttaa tiedoston nimest‰ kolminumeroisen sivutunnisteen (esim. 012) tai tyhj‰n, jos sit‰ ei ole tai se on roomalainen.
Private Function PosSivunumero(ByVal Tiedostonimi As String) As String
  Dim Sivu As String

  On Error Resume Next
  Sivu = FromToSivu(Tiedostonimi)
  If Err.Number = 0 Then
    If Sivu Like "###" Then PosSivunumero = Sivu
  End If
  Err.Clear
End Function

Private Sub Command151_Click()
'Luetaan eri positioiden sijaintitieto
Dim Taul As DAO.Recordset
Dim Tied As String
Dim FT(0) As Integer
Dim FD(0) As Variant
Dim i As Long, j As Long
Dim Blokit As Variant
Dim Attribuutti As Variant
Dim ATTRIB As Variant
Dim Joukko As Object  ' AcadSelectionSet - muutettu late binding (64-bit)
Dim PosDokumentti As Object
Dim Tiedostot As Collection
Dim Tiedostonimi As Variant
Dim Tyotila As DAO.Workspace
Dim TransaktioAuki As Boolean
Dim VirheKuvaus As String
Dim PalautusVirhe As String
On Error GoTo ErrorHandler


Blokit = DLookup("[VALUE]", "[SETTINGS]", "SETTING='POSBLOCKS'")
Attribuutti = DLookup("[VALUE]", "[SETTINGS]", "SETTING='POSBLOCKATT'")
If IsNull(Blokit) Then
  Err.Raise vbObjectError + 2310, "Command151_Click", "Positioblokkien hakuasetukset puuttuvat."
End If
If IsNull(Attribuutti) Then
  Err.Raise vbObjectError + 2310, "Command151_Click", "Positioblokkien hakuasetukset puuttuvat."
End If
If Len(CStr(Blokit)) = 0 Or Len(CStr(Attribuutti)) = 0 Then
  Err.Raise vbObjectError + 2310, "Command151_Click", "Positioblokkien hakuasetukset puuttuvat."
End If
Attribuutti = UCase$(CStr(Attribuutti))
If oACAD Is Nothing Then Err.Raise vbObjectError + 2311, "Command151_Click", "AutoCAD-yhteytt‰ ei ole alustettu."

FT(0) = 2
FD(0) = Blokit
Tied = Dir(SavePath & "*.dwg")
Set Tiedostot = New Collection
Do While Tied <> ""
  If PosSivunumero(Tied) <> "" Then Tiedostot.Add Tied
  Tied = Dir
Loop
If Tiedostot.Count = 0 Then Err.Raise vbObjectError + 2312, "Command151_Click", "Kansiosta ei lˆytynyt k‰sitelt‰vi‰ piirustuksia (SAVEPATH: " & SavePath & "). Tiedoston nimen tulee p‰‰tty‰ kolminumeroiseen sivunumeroon, esim. _012.dwg."

Set Tyotila = DBEngine.Workspaces(0)
Tyotila.BeginTrans
TransaktioAuki = True
CurrentDb.Execute "DELETE * FROM POSANDPAGES", dbFailOnError
Set Taul = CurrentDb.OpenRecordset("POSANDPAGES", dbOpenDynaset)

For Each Tiedostonimi In Tiedostot
  Set PosDokumentti = oACAD.Documents.Open(SavePath & CStr(Tiedostonimi), True)
  Set Joukko = PosDokumentti.SelectionSets.Add("iLockAPU")
  Joukko.Select AC_SELECTION_SET_ALL, , , FT, FD
  For i = 0 To Joukko.Count - 1
    If Joukko(i).HasAttributes Then
      ATTRIB = Joukko(i).GetAttributes
      For j = 0 To UBound(ATTRIB)
        If UCase$(ATTRIB(j).TagString) = Attribuutti Then
          Taul.AddNew
          Taul.Fields("DWG") = PosDokumentti.Name
          Taul.Fields("BLOCK") = Joukko(i).Name
          Taul.Fields("HANDLE") = Joukko(i).Handle
          Taul.Fields("TEXT_4") = ATTRIB(j).TextString
          Taul.Fields("PAGE") = PosSivunumero(CStr(Tiedostonimi))
          Taul.Update
          Exit For
        End If
      Next j
    End If
  Next i
  Joukko.Delete
  Set Joukko = Nothing
  PosDokumentti.Close False
  Set PosDokumentti = Nothing
Next Tiedostonimi

Taul.Close
Set Taul = Nothing
Tyotila.CommitTrans
TransaktioAuki = False
Set Tiedostot = Nothing
Exit Sub

ErrorHandler:
VirheKuvaus = Err.Description
On Error Resume Next
If Not Taul Is Nothing Then Taul.Close
If Not Joukko Is Nothing Then Joukko.Delete
If Not PosDokumentti Is Nothing Then PosDokumentti.Close False
If TransaktioAuki Then
  Err.Clear
  Tyotila.Rollback
  If Err.Number <> 0 Then PalautusVirhe = Err.Description
End If
Set Taul = Nothing
Set Joukko = Nothing
Set PosDokumentti = Nothing
Set Tiedostot = Nothing
On Error GoTo 0
If PalautusVirhe <> "" Then
  MsgBox "Tietojen luku ep‰onnistui: " & VirheKuvaus & vbCrLf & _
      "Aiemman POSANDPAGES-sis‰llˆn palautus ep‰onnistui: " & PalautusVirhe, vbCritical
ElseIf TransaktioAuki Then
  MsgBox "Tietojen luku ep‰onnistui. POSANDPAGES-taulu palautettiin ennalleen: " & VirheKuvaus, vbCritical
Else
  MsgBox "Tietojen luku ep‰onnistui: " & VirheKuvaus, vbCritical
End If
End Sub

Private Sub Command152_Click()
'Luodaan indeksisivut
Dim Taul As DAO.Recordset
Dim edPOS As String
Dim Sivut As String
Dim Piste(2) As Double
Dim Piste2(2) As Double
Dim ind As Integer
Dim aX As Double
Dim aY As Double
Dim PosSivu As Double
Dim Seuraava As Double
Dim MinY As Double
Dim MaxX As Double
Dim RiviVali As Double
Dim TextSize As Double
Dim IndexBase As String
Dim edPiir As String
Dim PositionCount As Long
On Error GoTo ErrorHandler


IndexBase = DLookup("[VALUE]", "[SETTINGS]", "SETTING = 'INDEXBASE'")

Set Taul = CurrentDb.OpenRecordset("Interlocking_Pages")

Set oDOC = oACAD.Documents.Open(BasePath & IndexBase & ".dwg")

aX = 30        'Aloituspiste Xl

aY = 275       'Aloituspiste Y
PosSivu = 40   'Position ja sivun v‰linen et‰isyys x akselilla
Seuraava = 90  'Seuraavan positiosarakkeen et‰isyys edellisest‰
MinY = 40      'Mini Y koordinaatti johon asti tekstej‰ tehd‰‰n
MaxX = 333     'Maksimi X koordinaatti, johon sarakkeita tehd‰‰n ennen sivunvaihtoa
RiviVali = 5   'Tekstien riviv‰li
TextSize = 2.5 'Tekstien koko


Piste(0) = aX
Piste(1) = aY
Piste2(0) = aX + PosSivu
Piste2(1) = aY
PositionCount = 0

Do While Not Taul.EOF
If Taul.Fields("TEXT_4") = "=231P891A-A" Then
End If
  If edPOS <> Taul.Fields("TEXT_4") Then
    If Sivut <> "" Then
      If Piste(1) = aY Then
        'Lis‰t‰‰n ensin otsikot
        oDOC.ModelSpace.AddText "POSITION", Piste, TextSize + 0.5
        oDOC.ModelSpace.AddText "PAGE", Piste2, TextSize + 0.5
        Piste(1) = Piste(1) - RiviVali - 1
        Piste2(1) = Piste(1)
      End If
      
      oDOC.ModelSpace.AddText edPOS, Piste, TextSize
      oDOC.ModelSpace.AddText Sivut, Piste2, TextSize
      PositionCount = PositionCount + 1
      Piste(1) = Piste(1) - RiviVali
      Piste2(1) = Piste(1)
      If Piste(1) < MinY Then
        Piste(1) = aY
        Piste2(1) = aY
        Piste(0) = Piste(0) + Seuraava
        Piste2(0) = Piste2(0) + Seuraava
      End If
      If Piste(0) > MaxX Then
        If Taul.Fields("Piir") <> edPiir Then
          ind = 0
        End If
        ind = ind + 1
        oDOC.SaveAs SavePath & Taul.Fields("Piir") & "_IDX_" & ind
        edPiir = Taul.Fields("Piir")
        oDOC.Close
        Set oDOC = oACAD.Documents.Open(BasePath & IndexBase & ".dwg")
        Piste(0) = aX
        Piste2(0) = aX + PosSivu
      End If
    End If
      
    Sivut = Taul.Fields("PAGE")
    edPOS = Taul.Fields("TEXT_4")
  Else
    Sivut = Sivut & "/" & Taul.Fields("PAGE")
  End If
  Taul.MoveNext
Loop
    oDOC.ModelSpace.AddText edPOS, Piste, TextSize
    oDOC.ModelSpace.AddText Sivut, Piste2, TextSize
  ind = ind + 1
  oDOC.SaveAs SavePath & edPiir & "_IDX_" & ind
  oDOC.Close
  MsgBox "Valmis"
  Exit Sub
  
ErrorHandler:
  MsgBox "Error: " & Err.Description, vbCritical
End Sub

Private Sub Command157_Click()

End Sub

Private Sub Command7_Click()
'Avaa uusi pohjakuva
On Error GoTo ErrorHandler
  
  Set oDOC = oACAD.Documents.Open(BasePath & BaseDWG1 & ".dwg", True)
  oACAD.ZoomExtents
  AppActivate oACAD.Caption
  Exit Sub
  
ErrorHandler:
  MsgBox "Error: " & Err.Description, vbCritical
End Sub

Private Sub Command89_Click()
'Tyhjenn‰ IN
  Tyhjenna "IN"
End Sub

Private Sub Command90_Click()
'Tyhjenn‰ OUT
  Tyhjenna "OUT"
End Sub


Private Sub CPisteet_Click()
Dim gPoint As Variant
Dim iPoint(2) As Double
Dim BName As String
Dim Piste As String
Dim PointBlock As Object  ' AcadBlockReference - muutettu late binding (64-bit)
On Error GoTo Virhe 'T‰ytyy olla, jos GetPoint ei toimikaan
  
  AppActivate oACAD.Caption
  'oDOC.SendCommand Chr(27) & Chr(27) 'Varmistetaan ett‰ ollaan poistuttu komennosta
  'K‰sket‰‰n klikata jotain pistett‰
Virhe:

  gPoint = oDOC.Utility.GetPoint(, "Set start point")
  Err.Clear
  On Error GoTo 0
  iPoint(0) = gPoint(0) + 0.00001
  iPoint(1) = gPoint(1) + 0.00001
'---------------------------------------------------------
  Piste = DoubleToPoint(CDbl(iPoint(0))) & "," & DoubleToPoint(CDbl(iPoint(1)))
  BName = BlockPath & "POINT.DWG"
  'oDOC.SendCommand Chr(27) & Chr(27) 'Varmistetaan ett‰ ollaan poistuttu komennosta
  Set PointBlock = oDOC.ModelSpace.InsertBlock(iPoint, BName, 1, 1, 1, 0)
  oDOC.SendCommand "(command ""move"" ""last"" """" """ & Piste & """)" & vbCr
  ' KORJATTU: InsertionPoint palauttaa Variant-taulukon late bindingiss‰
  Dim InsPointP As Variant
  InsPointP = PointBlock.InsertionPoint
  With PointBlock
    If InsPointP(0) = iPoint(0) And InsPointP(1) = iPoint(1) Then
      .Delete
    End If
  End With
  Set PointBlock = Nothing
  AktivoiAccessIkkuna
End Sub

Private Sub Ctl__Click()

End Sub

Private Sub CViivanPiirto_Click()
Dim EkaViiva As Object   ' AcadLine - muutettu late binding (64-bit)
Dim ViimViiva As Object  ' AcadLine - muutettu late binding (64-bit)
Const Pi = 3.14159265358979

Dim LyhennysA As Double
Dim LyhennysL As Double
Dim iPoint(2) As Double
Dim LoppuPiste(2) As Double
Dim Rotation As Double
Dim BNameA As String
Dim BNameL As String


Dim Piste As Variant
Dim sPoint(2) As Double
Dim i As Integer
  On Error Resume Next
  
  AppActivate oACAD.Caption
'  oDOC.SendCommand Chr(27) & Chr(27) 'Varmistetaan ett‰ ollaan poistuttu komennosta
  
  
'  For i = 0 To oDOC.Layers.Count - 1
'    If oDOC.Layers(i).Name = "CANVAS" Then
'      oDOC.ActiveLayer = oDOC.Layers(i)
'      Exit For
'    End If
'  Next i
  Piste = oDOC.Utility.GetPoint(, "Set start point")
  If Err = 0 Then
    sPoint(0) = Piste(0)
    sPoint(1) = Piste(1)
    Do
      Piste = oDOC.Utility.GetPoint(sPoint, "Set end point or end drawing")
      If Err <> 0 Then
        If ViimViiva Is Nothing Then 'Lopetettiin ennen kuin yht‰k‰‰n viiva oli piirretty
        Else 'Lopetettiin, piirret‰‰n viivan p‰‰
        '------- VIIVJEN PƒƒT ---------
        
        Err.Clear 'Tyhjennet‰‰n GetPoint-virhe ennen viivap‰‰-kutsuja
        ViivaPaa ALKU, BNameA, LyhennysA
        ViivaPaa LOPPU, BNameL, LyhennysL

        If ALKU <> 4 Then 'Piirret‰‰n alkuun joku symboli.
            ' KORJATTU: .StartPoint palauttaa Variant-taulukon late bindingiss‰ -
            ' suora indeksointi .StartPoint(0) heitt‰‰ virheen 451 (maskautui Resume Next)
            Dim StartPt As Variant
            StartPt = EkaViiva.StartPoint
            iPoint(0) = StartPt(0)
            iPoint(1) = StartPt(1)
            Rotation = EkaViiva.Angle + Pi
            LoppuPiste(0) = StartPt(0) + LyhennysA * Cos(Rotation - Pi)
            LoppuPiste(1) = StartPt(1) + LyhennysA * Sin(Rotation - Pi)
            EkaViiva.StartPoint = LoppuPiste
            oDOC.ModelSpace.InsertBlock iPoint, BNameA, 1, 1, 1, Rotation
        End If
        
        If LOPPU <> 4 Then 'Piirret‰‰n loppuun joku symboli
            ' KORJATTU: .EndPoint palauttaa Variant-taulukon late bindingiss‰
            Dim EndPt As Variant
            EndPt = ViimViiva.EndPoint
            iPoint(0) = EndPt(0)
            iPoint(1) = EndPt(1)
            Rotation = ViimViiva.Angle
            LoppuPiste(0) = EndPt(0) - LyhennysL * Cos(Rotation)
            LoppuPiste(1) = EndPt(1) - LyhennysL * Sin(Rotation)
            ViimViiva.EndPoint = LoppuPiste
            oDOC.ModelSpace.InsertBlock iPoint, BNameL, 1, 1, 1, Rotation
        End If
        Set EkaViiva = Nothing
        Set ViimViiva = Nothing
        
        '------- VIIVAN Pƒƒ ---------
        End If
        AktivoiAccessIkkuna
        Exit Do
      Else
        Set ViimViiva = oDOC.ModelSpace.AddLine(sPoint, Piste)
        If EkaViiva Is Nothing Then
          Set EkaViiva = ViimViiva
        End If
        sPoint(0) = Piste(0)
        sPoint(1) = Piste(1)
      End If
    Loop
  Else 'Keskeytettiin heti
    AktivoiAccessIkkuna
  End If
  Err.Clear

End Sub
Private Sub ViivaPaa(Merkki As Integer, Blokki As String, Lyhennys As Double)
If Merkki = 1 Then 'Nuoli
  Blokki = BlockPath & "ARROW.DWG"
  Lyhennys = 7.5
ElseIf Merkki = 2 Then 'Nuoli ja Not merkki
  Blokki = BlockPath & "NOTARROW.DWG"
  Lyhennys = 7.5
ElseIf Merkki = 3 Then 'Piste - KORJATTU: k‰ytet‰‰n parametria Merkki, ei ALKU-lomakekentt‰‰
  Blokki = BlockPath & "POINT.DWG"
  Lyhennys = 0
Else
  Blokki = ""
  Lyhennys = 0
End If
End Sub

Private Sub Form_Close()
'Vapautetaan objektit ennen sulkemista
  Set oACAD = Nothing
  Set oDOC = Nothing
End Sub

Private Sub Form_Current()

End Sub

Private Sub Form_Load()
  Dim virheKuvaus As String

  On Error GoTo ErrorHandler

  ' Yhdistet‰‰n ensin k‰ynniss‰ olevaan AutoCADiin; k‰ynnistet‰‰n se tarvittaessa.
  On Error Resume Next
  Set oACAD = GetObject(, "AutoCAD.Application")
  If Err.Number <> 0 Then
    Err.Clear
    Set oACAD = CreateObject("AutoCAD.Application")
  End If
  If Err.Number <> 0 Or oACAD Is Nothing Then
    virheKuvaus = Err.Description
    Err.Clear
    On Error GoTo ErrorHandler
    Err.Raise vbObjectError + 2100, "Form_Interlocking.Form_Load", _
      "AutoCAD-sovellukseen ei saatu yhteytt‰. " & virheKuvaus
  End If
  On Error GoTo ErrorHandler

  oACAD.Visible = True
  ' AcadApplication-oliolla ei ole Activate-metodia; AutoCAD tuodaan esiin AppActivatella
  On Error Resume Next
  AppActivate oACAD.Caption
  Err.Clear
  On Error GoTo ErrorHandler
  If oACAD.Documents.Count = 0 Then
    Set oDOC = oACAD.Documents.Add
  Else
    Set oDOC = oACAD.ActiveDocument
  End If

  BaseDWG1 = DLookup("[VALUE]", "SETTINGS", "[SETTING]='BASEDWG1'")
  BaseDWG2 = DLookup("[VALUE]", "SETTINGS", "[SETTING]='BASEDWG2'")
  BasePath = DLookup("[VALUE]", "SETTINGS", "[SETTING]='BASEPATH'")
  If Right$(BasePath, 1) <> "\" Then BasePath = BasePath & "\"
  BlockPath = DLookup("[VALUE]", "SETTINGS", "[SETTING]='BLOCKPATH'")
  If Right$(BlockPath, 1) <> "\" Then BlockPath = BlockPath & "\"
  SavePath = DLookup("[VALUE]", "SETTINGS", "[SETTING]='SAVEPATH'")
  If Right$(SavePath, 1) <> "\" Then SavePath = SavePath & "\"
  Exit Sub

ErrorHandler:
  virheKuvaus = Err.Description
  Set oDOC = Nothing
  Set oACAD = Nothing
  MsgBox "Lomakkeen lataus ep‰onnistui: " & virheKuvaus, vbCritical
End Sub

Private Sub Lehdet_Change()
  'If Lehdet <> 3 Then
  If Lehdet = 2 Then
    Blokki.RowSource = "SELECT SETTINGS.VALUE, ATTRIB FROM SETTINGS WHERE (((SETTINGS.SETTING)='BLOCK_S'));"
    Else
    Blokki.RowSource = "SELECT SETTINGS.VALUE, ATTRIB FROM SETTINGS WHERE (((SETTINGS.SETTING)='BLOCK'));"
  End If
  If Lehdet = 0 Then 'Loop
    Lehdet_Sub0.Form.VaihdaTiedot
  ElseIf Lehdet = 1 Then 'Motor
    Lehdet_sub1.Form.VaihdaTiedot
  ElseIf Lehdet = 2 Then 'Sequense
    Lehdet_Sub2.Form.VaihdaTiedot
    Controls("Text_2").VALUE = vbNullString
  ElseIf Lehdet = 3 Then 'Sequense
    TyhjennaKentat
    Blokki.RowSource = "SELECT SETTINGS.VALUE, ATTRIB FROM SETTINGS WHERE (((SETTINGS.SETTING)='BLOCK_O')); "
  End If
  Blokki.Requery
  Blokki.VALUE = ""
  TKuva.VALUE = Nothing
End Sub

Private Sub Lisays_Click()
Dim BName As String
Dim iPoint(2) As Double
Dim gPoint As Variant
Dim Piste As String
On Error GoTo Virhe
'Liitet‰‰n ensin blokki kuvaan
  Set oDOC = oACAD.ActiveDocument
  
  If Dir(BlockPath & Blokki.VALUE & ".dwg") = "" Then
    MsgBox "Insertoitavaa blokkia ei lˆytynyt", vbCritical, "Insertoi"
    Exit Sub
  End If
  
  AppActivate oACAD.Caption
  oDOC.SendCommand Chr(27) & Chr(27) 'Varmistetaan ett‰ ollaan poistuttu komennosta
  
'AutoCAD etsii itse pisteen
'K‰sket‰‰n klikata jotain pistett‰
Virhe:
  gPoint = oDOC.Utility.GetPoint(, "Set start point")
  Err.Clear
  On Error GoTo ErrorHandler
  
  ' Tarkistetaan, ett‰ k‰ytt‰j‰ valitsi pisteen eik‰ perunut
  If IsEmpty(gPoint) Or IsNull(gPoint) Then
    AktivoiAccessIkkuna
    Exit Sub
  End If
  
  iPoint(0) = gPoint(0) + 0.00001
  iPoint(1) = gPoint(1) + 0.00001
'---------------------------------------------------------
  Piste = DoubleToPoint(CDbl(iPoint(0))) & "," & DoubleToPoint(CDbl(iPoint(1)))
  BName = BlockPath & Blokki.VALUE & ".dwg"
  Set oBlock = oDOC.ModelSpace.InsertBlock(iPoint, BName, 1, 1, 1, 0)
  'Kirjoitetaan arvot textboxeista
  KirjoitaAttribuutit
  'Annetaan komentorivikomento jolla saadaan siirretty‰ blokkia haluttuun paikkaan
  oDOC.SendCommand "(command ""move"" ""last"" """" """ & Piste & """)" & vbCr
  ' KORJATTU: InsertionPoint palauttaa Variant-taulukon late bindingiss‰ - indeksointi
  ' suoraan .InsertionPoint(0) heitt‰‰ virheen 451; tallennetaan ensin muuttujaan
  Dim InsPoint As Variant
  InsPoint = oBlock.InsertionPoint
  With oBlock
    If InsPoint(0) = iPoint(0) And InsPoint(1) = iPoint(1) Then
      .Delete
    Else 'Kirjoitetaan tieto insertoinnista taulukkoon
      If Lehdet = 0 Then 'Jos insertoitiin joku muu kuin yleisblokki
        Lehdet_Sub0.Form.USED = True
        Lehdet_Sub0.Form.Refresh 'Requery
      ElseIf Lehdet = 1 Then
        Lehdet_sub1.Form.USED = True
        Lehdet_sub1.Form.Refresh
      ElseIf Lehdet = 2 Then
        Lehdet_Sub2.Form.USED = True
        Lehdet_Sub2.Form.Refresh
      End If
    End If
  End With
  Set oBlock = Nothing
  AktivoiAccessIkkuna
  Exit Sub
  
ErrorHandler:
  Set oBlock = Nothing
  AktivoiAccessIkkuna
  MsgBox "Virhe blokin insertoinnissa: " & Err.Description, vbExclamation, "Lis‰ys"
End Sub
Private Function DoubleToPoint(ByVal Piste As Double) As String
Dim APU As String
Dim Osoitin As Integer
  APU = CStr$(Piste)
  Osoitin = InStr(APU, ",")
  If Osoitin = 0 Then
    DoubleToPoint = APU
  Else
    DoubleToPoint = Left$(APU, Osoitin - 1) & "." & Mid$(APU, Osoitin + 1)
  End If
End Function
Private Function Arvo(Tieto As Variant) As String
  If IsNull(Tieto) Or Tieto = vbNullString Then
    Arvo = vbNullChar
  Else
    Arvo = Tieto
  End If
End Function
Private Sub TaytaTextBoxit(oAttrib As Variant)
Dim i As Integer
'Tyhjennet‰‰n ensin kaikki textBoxit
  TyhjennaKentat
  For i = 0 To UBound(oAttrib)  'K‰yd‰‰n l‰pi kaikki blokin attribuutit
    With oAttrib(i)
      Select Case Left$(UCase$(.TagString), Len(.TagString) - 1)
        Case "TXT", "TEXT_"
          Controls("Text_" & Right$(.TagString, 1)).VALUE = .TextString
        Case "IN_"
          Controls("T_IN" & Right$(.TagString, 1)).VALUE = .TextString
        Case "OUT_"
          Controls("T_OUT" & Right$(.TagString, 1)).VALUE = .TextString
       End Select
    End With
  Next i
End Sub
Public Sub TyhjennaKentat()
Dim i As Integer
  Controls("Text_1").VALUE = vbNullString
  If Controls("Text_2").VALUE = "RUN" Then
  Controls("Text_2").VALUE = vbNullString
  Else
  End If
  Controls("Text_3").VALUE = vbNullString
  Controls("Text_4").VALUE = vbNullString
  Controls("Text_5").VALUE = vbNullString
End Sub
Public Sub Tyhjenna(Tyyppi As String)
Dim i As Integer
  For i = 1 To 5
    Controls("T_" & Tyyppi & i).VALUE = vbNullString
  Next i
End Sub




Private Sub MOTOR_Click()
T_IN1.VALUE = ""
T_IN2.VALUE = "REN"
T_IN3.VALUE = ""
T_IN4.VALUE = ""
T_OUT1.VALUE = ""
T_OUT2.VALUE = "RUN"
T_OUT3.VALUE = ""
T_OUT4.VALUE = ""
Blokki.VALUE = "INTC01F"
End Sub

Private Sub mS_m_Click()
Text_5.VALUE = Text_5.VALUE & " mS/m"
End Sub

Private Sub N_Click()
T_IN1.VALUE = ""
T_IN2.VALUE = ""
T_IN3.VALUE = ""
T_IN4.VALUE = ""
T_OUT1.VALUE = "N"
T_OUT2.VALUE = ""
T_OUT3.VALUE = ""
T_OUT4.VALUE = ""
Blokki.VALUE = "INTC02"
End Sub

Private Sub NH_Click()
T_IN1.VALUE = ""
T_IN2.VALUE = ""
T_IN3.VALUE = ""
T_IN4.VALUE = ""
T_OUT1.VALUE = "N"
T_OUT2.VALUE = ""
T_OUT3.VALUE = ""
T_OUT4.VALUE = "H"
Blokki.VALUE = "INTC02F"
End Sub



Private Sub NL_Click()
T_IN1.VALUE = ""
T_IN2.VALUE = ""
T_IN3.VALUE = ""
T_IN4.VALUE = ""
T_OUT1.VALUE = "N"
T_OUT2.VALUE = ""
T_OUT3.VALUE = ""
T_OUT4.VALUE = "L"
Blokki.VALUE = "INTC02F"
End Sub

Private Sub OEN_Click()
T_IN1.VALUE = ""
T_IN2.VALUE = "OEN"
T_IN3.VALUE = ""
T_IN4.VALUE = ""
T_OUT1.VALUE = ""
T_OUT2.VALUE = ""
T_OUT3.VALUE = ""
T_OUT4.VALUE = ""
Blokki.VALUE = "INTC01F"
End Sub

Private Sub OK_Click()
T_IN1.VALUE = ""
T_IN2.VALUE = ""
T_IN3.VALUE = ""
T_IN4.VALUE = ""
Text_2.VALUE = "OK"
T_OUT1.VALUE = ""
T_OUT2.VALUE = ""
T_OUT3.VALUE = ""
T_OUT4.VALUE = ""
Blokki.VALUE = "TRANSITION2"
End Sub



Private Sub OPEN_LIMIT_T_Click()
T_IN1.VALUE = ""
T_IN2.VALUE = ""
T_IN3.VALUE = ""
T_IN4.VALUE = ""
T_OUT1.VALUE = ""
T_OUT2.VALUE = ""
T_OUT3.VALUE = ""
T_OUT4.VALUE = "OPEN"
Blokki.VALUE = "To_Page_Acc"
End Sub
Private Sub CLOSE_LIMIT_T_Click()
T_IN1.VALUE = ""
T_IN2.VALUE = ""
T_IN3.VALUE = ""
T_IN4.VALUE = ""
T_OUT1.VALUE = ""
T_OUT2.VALUE = ""
T_OUT3.VALUE = ""
T_OUT4.VALUE = "CLOSE"
Blokki.VALUE = "To_Page_Acc"
End Sub
Private Sub OPENCLOSE_Click()
T_IN1.VALUE = T_IN1.VALUE
T_IN2.VALUE = T_IN2.VALUE
T_IN3.VALUE = T_IN3.VALUE
T_IN4.VALUE = T_IN4.VALUE
T_OUT1.VALUE = "O"
T_OUT2.VALUE = ""
T_OUT3.VALUE = ""
T_OUT4.VALUE = "C"
Blokki.VALUE = "INTC01F"
End Sub



Private Sub astC_Click()
' Lis‰t‰‰n l‰mpˆtilayksikkˆ ∞C tekstikentt‰‰n
Text_5.VALUE = Text_5.VALUE & " ∞C"
End Sub

Private Sub OPEN_LIMIT_F_Click()
T_IN1.VALUE = ""
T_IN2.VALUE = ""
T_IN3.VALUE = ""
T_IN4.VALUE = ""
T_OUT1.VALUE = ""
T_OUT2.VALUE = ""
T_OUT3.VALUE = ""
T_OUT4.VALUE = "OPEN"
Blokki.VALUE = "From_Page_Acc_F"
End Sub

Private Sub PID_Click()
T_IN1.VALUE = ""
T_IN2.VALUE = "FC"
T_IN3.VALUE = ""
T_IN4.VALUE = ""
T_OUT1.VALUE = ""
T_OUT2.VALUE = ""
T_OUT3.VALUE = ""
T_OUT4.VALUE = ""
Blokki.VALUE = "INTC01F"
End Sub
Private Sub CLOSE_LIMIT_F_Click()
T_IN1.VALUE = ""
T_IN2.VALUE = ""
T_IN3.VALUE = ""
T_IN4.VALUE = ""
T_OUT1.VALUE = ""
T_OUT2.VALUE = ""
T_OUT3.VALUE = ""
T_OUT4.VALUE = "CLOSE"
Blokki.VALUE = "From_Page_Acc_F"
End Sub

Private Sub PID_SLAVE_Click()
T_IN1.VALUE = ""
T_IN2.VALUE = "CEN"
T_IN3.VALUE = ""
T_IN4.VALUE = ""
T_OUT1.VALUE = ""
T_OUT2.VALUE = "A/R"
T_OUT3.VALUE = ""
T_OUT4.VALUE = ""
Blokki.VALUE = "INTC01F"
End Sub



Private Sub RUN_Click()
T_IN1.VALUE = ""
T_IN2.VALUE = ""
T_IN3.VALUE = ""
T_IN4.VALUE = ""
Text_2.VALUE = "KƒY"
T_OUT1.VALUE = ""
T_OUT2.VALUE = ""
T_OUT3.VALUE = ""
T_OUT4.VALUE = ""
Blokki.VALUE = "TRANSITION2"
End Sub
Private Sub uS_cm_Click()
' Lis‰t‰‰n johtokykyasikkˆ µS/cm tekstikentt‰‰n
Text_5.VALUE = Text_5.VALUE & " µS/cm"
End Sub
Private Sub S_cm_Click()
Text_5.VALUE = Text_5.VALUE & " mS/cm"
End Sub

Private Sub l_s_Click()
Text_5.VALUE = Text_5.VALUE & " l/s"
End Sub

Private Sub l_min_Click()
Text_5.VALUE = Text_5.VALUE & " l/min"
End Sub


Private Sub m3_h_Click()
Text_5.VALUE = Text_5.VALUE & " m3/h"
End Sub
Private Sub kg_s_Click()
Text_5.VALUE = Text_5.VALUE & " kg/s"
End Sub

Private Sub RUN_FROM_Click()
T_IN1.VALUE = ""
T_IN2.VALUE = ""
T_IN3.VALUE = ""
T_IN4.VALUE = ""
T_OUT1.VALUE = ""
T_OUT2.VALUE = ""
T_OUT3.VALUE = ""
T_OUT4.VALUE = "RUN"
Blokki.VALUE = "From_Page_Acc_F"
End Sub

Private Sub RUN_TO_Click()
T_IN1.VALUE = ""
T_IN2.VALUE = ""
T_IN3.VALUE = ""
T_IN4.VALUE = ""
T_OUT1.VALUE = ""
T_OUT2.VALUE = ""
T_OUT3.VALUE = ""
T_OUT4.VALUE = "RUN"
Blokki.VALUE = "To_Page_Acc"
End Sub


Private Sub t_h_Click()
Text_5.VALUE = Text_5.VALUE & " t/h"
End Sub
Private Sub bar_Click()
Text_5.VALUE = Text_5.VALUE & " bar"
End Sub
Private Sub kPa_Click()
Text_5.VALUE = Text_5.VALUE & " kPa"
End Sub
Private Sub kgf_cm2_Click()
Text_5.VALUE = Text_5.VALUE & " kgf/cm2"
End Sub
Private Sub C_Click()
T_OUT4.VALUE = "C"
End Sub
Private Sub procent_Click()
Text_5.VALUE = Text_5.VALUE & " %"
End Sub
Private Sub START_Click()
T_IN1.VALUE = ""
T_IN2.VALUE = ""
T_IN3.VALUE = ""
T_IN4.VALUE = "S"
Text_2.VALUE = "START"
T_OUT1.VALUE = ""
T_OUT2.VALUE = ""
T_OUT3.VALUE = ""
T_OUT4.VALUE = ""
Blokki.VALUE = "SEKVENS2"
End Sub

Private Sub TILA1_Click()
T_IN1.VALUE = ""
T_IN2.VALUE = ""
T_IN3.VALUE = ""
T_IN4.VALUE = ""
Text_1.VALUE = "KOSKETIN 1 EI AKTIIVINEN"
Text_2.VALUE = ""
T_OUT1.VALUE = ""
T_OUT2.VALUE = ""
T_OUT3.VALUE = ""
T_OUT4.VALUE = ""
Blokki.VALUE = "TILA"
End Sub
Private Sub TILA2_Click()
T_IN1.VALUE = ""
T_IN2.VALUE = ""
T_IN3.VALUE = ""
T_IN4.VALUE = ""
Text_1.VALUE = "KOSKETIN 2 EI AKTIIVINEN"
Text_2.VALUE = ""
T_OUT1.VALUE = ""
T_OUT2.VALUE = ""
T_OUT3.VALUE = ""
T_OUT4.VALUE = ""
Blokki.VALUE = "TILA"
End Sub
Private Sub ERITILAT_Click()
T_IN1.VALUE = ""
T_IN2.VALUE = ""
T_IN3.VALUE = ""
T_IN4.VALUE = ""
Text_1.VALUE = ""
Text_2.VALUE = "H‰t‰seispainike 1"
Text_3.VALUE = "ERITILAT"
Text_4.VALUE = ""
T_OUT1.VALUE = ""
T_OUT2.VALUE = ""
T_OUT3.VALUE = ""
T_OUT4.VALUE = ""
Blokki.VALUE = "ERITILA"
End Sub
Private Sub T_OUT4_Click()

End Sub

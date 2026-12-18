Option Compare Database
Option Explicit

#If VBA7 Then
Private Declare PtrSafe Function api_SetForegroundWindow Lib "user32" Alias "SetForegroundWindow" (ByVal hWnd As LongPtr) As Long
#Else
Private Declare Function api_SetForegroundWindow Lib "user32" Alias "SetForegroundWindow" (ByVal hWnd As Long) As Long
#End If

' AutoCAD-objektit muutettu late binding -tyypiksi 64-bit yhteensopivuuden vuoksi
Public oACAD As Object    ' AcadApplication - muutettu late binding (64-bit)
Public oDOC As Object     ' AcadDocument - muutettu late binding (64-bit)
Public BlockPath As String
Public Const AC_MODEL_SPACE As Long = 0  ' AutoCADin acModelSpace-arvo late bindingia varten
Public Const AC_MAX_WINDOW As Long = 3   ' AutoCADin acMax-arvo late bindingia varten
Public Const AC_ZOOM_SCALED_RELATIVE As Long = 1  ' AutoCADin acZoomScaledRelative-arvo
Public Const AC_SELECTION_SET_ALL As Long = 5  ' AutoCADin acSelectionSetAll-arvo

Public Function AktivoiAccessIkkuna() As Boolean
  AktivoiAccessIkkuna = (api_SetForegroundWindow(Application.hWndAccessApp) <> 0)
End Function

Public Function FromToSivu(ByVal Tiedostonimi As Variant) As String
  Dim Nimi As String
  Dim Ehdokas As String
  Dim Seuraava As String
  Dim Pituus As Long
  Dim i As Long
  Dim Loytyi As Boolean

  If IsNull(Tiedostonimi) Then
    Err.Raise vbObjectError + 2201, "FromToSivu", "Piirustuksen nimi puuttuu."
  End If
  Nimi = CStr(Tiedostonimi)

  If Len(Nimi) >= 4 Then
    If LCase$(Right$(Nimi, 4)) = ".dwg" Then Nimi = Left$(Nimi, Len(Nimi) - 4)
  End If
  If InStrRev(Nimi, "\") > 0 Then Nimi = Mid$(Nimi, InStrRev(Nimi, "\") + 1)

  For i = 1 To Len(Nimi) - 1
    If Mid$(Nimi, i, 1) = "_" Then
      For Pituus = 3 To 1 Step -1
        If i + Pituus <= Len(Nimi) Then
          Ehdokas = Mid$(Nimi, i + 1, Pituus)
          Seuraava = Mid$(Nimi, i + Pituus + 1, 1)
          If (Ehdokas Like "###" And Pituus = 3) Or _
             (UCase$(Ehdokas) = "I" Or UCase$(Ehdokas) = "II" Or _
              UCase$(Ehdokas) = "III" Or UCase$(Ehdokas) = "IV") Then
            If Seuraava = "" Or Seuraava = " " Or Seuraava = "_" Then
              If Loytyi Then
                Err.Raise vbObjectError + 2202, "FromToSivu", "Piirustuksen nimessä on useita mahdollisia sivunumeroita: " & Nimi
              End If
              FromToSivu = UCase$(Ehdokas)
              Loytyi = True
              Exit For
            End If
          End If
        End If
      Next Pituus
    End If
  Next i

  If Loytyi Then Exit Function
  If Len(Nimi) >= 3 Then
    Ehdokas = Right$(Nimi, 3)
    If Ehdokas Like "###" Then
      If Len(Nimi) > 3 Then
        If Mid$(Nimi, Len(Nimi) - 3, 1) Like "#" Then
          Err.Raise vbObjectError + 2203, "FromToSivu", "Piirustuksen nimestä ei löydy yksiselitteistä sivunumeroa: " & Nimi
        End If
      End If
      FromToSivu = Ehdokas
      Exit Function
    End If
  End If

  Err.Raise vbObjectError + 2203, "FromToSivu", "Piirustuksen nimestä ei löydy sivunumeroa: " & Nimi
End Function

Sub KillLinks()
Dim T As DAO.TableDef
Dim Linkit As Collection
Dim Nimi As Variant
Dim DB As DAO.Database

On Error GoTo ErrorHandler

Set DB = CurrentDb
Set Linkit = New Collection

For Each T In DB.TableDefs
    If T.Connect <> "" And Left$(T.Name, 1) <> "~" Then
        Linkit.Add T.Name
    End If
Next

For Each Nimi In Linkit
    DB.Execute "DROP TABLE [" & Replace(CStr(Nimi), "]", "]]") & "]", dbFailOnError
Next Nimi

Set Linkit = Nothing
Set DB = Nothing
Exit Sub

ErrorHandler:
  Err.Raise Err.Number, "KillLinks", Err.Description
End Sub
Public Function AvaaBlock()
Dim DWG As String
Dim Polku As String
Dim Handle As String
Dim i As Integer
Dim Doku As String
Dim OK As Boolean
Dim Entity As Object  ' AcadEntity - muutettu late binding (64-bit)
Dim MinPoint As Variant
Dim MaxPoint As Variant
Dim TAULUKKO As String
On Error GoTo ErrorHandler

TAULUKKO = UCase$(Application.CurrentObjectName)
  If TAULUKKO = "DATA9" Then
    Polku = Screen.ActiveDatasheet("PATH").VALUE
    DWG = IIf(IsNull(Screen.ActiveDatasheet("DWG").VALUE), "", Screen.ActiveDatasheet("DWG").VALUE)
    Handle = IIf(IsNull(Screen.ActiveDatasheet("HANDLE").VALUE), "", Screen.ActiveDatasheet("HANDLE").VALUE)
    
    If Polku = "" Then
      MsgBox "Ei ole tietoa missä kuvassa kohde on !", vbCritical, "Etsi kohde"
      Exit Function
    End If
    On Error Resume Next
    Set oACAD = GetObject(, "AutoCAD.Application") 'Koitetaan yhdistää AutoCADiin
    If Err <> 0 Then 'Käynnissä olevaa AutoCADiä ei löytynyt
      MsgBox "Käynnissä olevaa AutoCADiä ei löytynyt!" & vbCrLf & "Avaa Autocad ensin.", vbCritical, "Etsi Kohde"
      Set oACAD = Nothing
      Exit Function
    End If
    On Error GoTo 0
    If InStr(DWG, ".dwg") Then
      Doku = DWG
    Else
      Doku = LCase$(DWG) & ".dwg"
    End If
    OK = False
    For i = 0 To oACAD.Documents.Count - 1
      If LCase$(oACAD.Documents(i).Name) = Doku Then 'Sama kuva
        oACAD.Documents(i).Activate
        OK = True
        Exit For
      End If
    Next i
    If Not OK Then
      On Error Resume Next
      oACAD.Documents.Open Polku & Doku
      If Err = 0 Then
        OK = True
      Else
        MsgBox "Virhe avattaessa dokumenttia: " & vbCrLf & Doku, vbCritical, "Etsi kohde"
        Err.Clear
      End If
      On Error GoTo 0
    End If
    If OK Then
      If Handle = "" Then
        MsgBox "Kohteen sijainti ei ole tiedossa, vain kuva avattiin.", vbCritical, "Etsi kohde"
      Else
        oACAD.ActiveDocument.ActiveSpace = AC_MODEL_SPACE
        On Error Resume Next
        Set Entity = oACAD.ActiveDocument.HandleToObject(Handle)
        If Err <> 0 Then
          MsgBox "Kuvasta ei löytynyt kohdetta tietokannan tiedoilla (Handle oli väärä)!", vbCritical, "Etsi kohde"
          Err.Clear
        Else
          Entity.GetBoundingBox MinPoint, MaxPoint
          oACAD.ActiveDocument.WindowState = AC_MAX_WINDOW
          oACAD.ZoomWindow MinPoint, MaxPoint
          oACAD.ZoomScaled 0.3, AC_ZOOM_SCALED_RELATIVE
          Entity.Highlight True
        End If
        On Error GoTo 0
      End If
      AppActivate "AutoCAD", True
      Set Entity = Nothing
      Set oACAD = Nothing
    End If
  End If
  Exit Function

ErrorHandler:
  ' Vapautetaan resurssit AutoCAD-virheen sattuessa
  Set Entity = Nothing
  Set oACAD = Nothing
  MsgBox "Virhe: " & Err.Description, vbCritical, "AvaaBlock"
End Function

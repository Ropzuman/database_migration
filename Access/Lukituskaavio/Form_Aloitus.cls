Option Compare Database
Option Explicit

Private Sub BValitsePolku_Click()
Dim TPolku As String

' Avataan kansioselain polun valitsemiseksi
TPolku = ValitseHakem(Application.hWndAccessApp, Nz(Me.Polku.Value))
If TPolku <> "" Then
  Me.Polku = TPolku
  PaivitaNimet
End If

End Sub

Private Sub Command0_Click()
Dim MainTietokanta As DAO.Database
Dim InstruTietokanta As DAO.Database
Dim VirheKuvaus As String

On Error GoTo ErrorHandler

If Dir$(Me.LMAINEQ.Caption) = "" Or Dir$(Me.LINSTRU.Caption) = "" Then
MsgBox "Valitut tietokannat eivät ole käytettävissä.", vbCritical, "Linkkaa"
Exit Sub
End If

Set MainTietokanta = DBEngine.Workspaces(0).OpenDatabase(Me.LMAINEQ.Caption, False, True)
Set InstruTietokanta = DBEngine.Workspaces(0).OpenDatabase(Me.LINSTRU.Caption, False, True)
If Not SisaltaaTaulun(MainTietokanta, "DRIVES") Or Not SisaltaaTaulun(MainTietokanta, "MAINEQ") Or _
 Not SisaltaaTaulun(InstruTietokanta, "LOOPS") Or Not SisaltaaTaulun(InstruTietokanta, "DevTable") Or _
 Not SisaltaaTaulun(InstruTietokanta, "DevSpec") Then
Err.Raise vbObjectError + 2301, "Command0_Click", "Valituista tietokannoista puuttuu tarvittava taulu."
End If
MainTietokanta.Close
InstruTietokanta.Close
Set MainTietokanta = Nothing
Set InstruTietokanta = Nothing

KillLinks
Linkkaa Me.LMAINEQ.Caption, "DRIVES"
Linkkaa Me.LMAINEQ.Caption, "MAINEQ"
Linkkaa Me.LINSTRU.Caption, "LOOPS"
Linkkaa Me.LINSTRU.Caption, "DevTable"
Linkkaa Me.LINSTRU.Caption, "DevSpec"
'    Linkkaa LINSTRU.Caption, "motor"
    
DoCmd.OpenForm "Interlocking"
Exit Sub

ErrorHandler:
VirheKuvaus = Err.Description
On Error Resume Next
If Not MainTietokanta Is Nothing Then MainTietokanta.Close
If Not InstruTietokanta Is Nothing Then InstruTietokanta.Close
On Error GoTo 0
MsgBox "Tietokantalinkkien päivitys epäonnistui: " & VirheKuvaus, vbCritical, "Linkkaa"
End Sub

Private Function SisaltaaTaulun(ByVal Tietokanta As DAO.Database, ByVal TaulunNimi As String) As Boolean
Dim T As DAO.TableDef

For Each T In Tietokanta.TableDefs
If StrComp(T.Name, TaulunNimi, vbTextCompare) = 0 Then
  SisaltaaTaulun = True
  Exit Function
End If
Next T
End Function
Private Sub Linkkaa(Tietokanta As String, TAULUKKO As String)
    Dim tdfLinkki As DAO.TableDef
    
    Set tdfLinkki = CurrentDb.CreateTableDef(TAULUKKO)
    tdfLinkki.Connect = ";DATABASE=" & Tietokanta
    tdfLinkki.SourceTableName = TAULUKKO
    CurrentDb.TableDefs.Append tdfLinkki
    Set tdfLinkki = Nothing

End Sub

Private Sub Form_Load()
  PaivitaNimet
End Sub

Private Sub Polku_Change()
  PaivitaNimet
End Sub
Private Sub PaivitaNimet()
  Me.LMAINEQ.Caption = ""
  Me.LINSTRU.Caption = ""
  If Me.Polku <> "" Then
    If Right$(Me.Polku, 1) <> "\" Then
      Me.Polku = Me.Polku & "\"
    End If
    Me.LMAINEQ.Caption = Me.Polku & "MAINEQ.ACCDB"
    Me.LINSTRU.Caption = Me.Polku & "INSTRU3.ACCDB"
   
  End If
End Sub

VERSION 5.00
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form frmAnagraficaTrasporto 
   Caption         =   "ANAGRAFICA TRASPORTO"
   ClientHeight    =   8190
   ClientLeft      =   165
   ClientTop       =   855
   ClientWidth     =   11880
   LinkTopic       =   "Form1"
   ScaleHeight     =   8190
   ScaleWidth      =   11880
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox pic_testata 
      BackColor       =   &H80000011&
      Height          =   1095
      Index           =   0
      Left            =   0
      ScaleHeight     =   1035
      ScaleWidth      =   11955
      TabIndex        =   16
      Top             =   0
      Width           =   12015
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   1
         Left            =   960
         Picture         =   "frmAnagraficaTrasporto.frx":0000
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label12 
         BackColor       =   &H80000011&
         Caption         =   "F3 - Depositi"
         Height          =   255
         Left            =   960
         TabIndex        =   27
         Top             =   600
         Width           =   975
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   2
         Left            =   1920
         Picture         =   "frmAnagraficaTrasporto.frx":0442
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label11 
         BackColor       =   &H80000011&
         Caption         =   "F4 - Fornitori"
         Height          =   375
         Left            =   1920
         TabIndex        =   26
         Top             =   600
         Width           =   975
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   3
         Left            =   2880
         Picture         =   "frmAnagraficaTrasporto.frx":0884
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label17 
         BackColor       =   &H80000011&
         Caption         =   "F6 - Merci"
         Height          =   255
         Left            =   2880
         TabIndex        =   25
         Top             =   600
         Width           =   855
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   4
         Left            =   4800
         Picture         =   "frmAnagraficaTrasporto.frx":0CC6
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label19 
         BackColor       =   &H80000011&
         Caption         =   "F7 - Carico "
         Height          =   375
         Left            =   4800
         TabIndex        =   24
         Top             =   600
         Width           =   975
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   5
         Left            =   5640
         Picture         =   "frmAnagraficaTrasporto.frx":1108
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label20 
         BackColor       =   &H80000011&
         Caption         =   "F5 - Scarico "
         Height          =   495
         Left            =   3840
         TabIndex        =   23
         Top             =   600
         Width           =   975
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   6
         Left            =   6840
         Picture         =   "frmAnagraficaTrasporto.frx":154A
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label21 
         BackColor       =   &H80000011&
         Caption         =   "F9 - Trasporto"
         Height          =   375
         Left            =   6840
         TabIndex        =   22
         Top             =   600
         Width           =   1095
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   7
         Left            =   8040
         Picture         =   "frmAnagraficaTrasporto.frx":198C
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label29 
         BackColor       =   &H80000011&
         Caption         =   "CTRL+S Elenco Stampe"
         Height          =   495
         Left            =   8040
         TabIndex        =   21
         Top             =   600
         Width           =   1095
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   8
         Left            =   9360
         Picture         =   "frmAnagraficaTrasporto.frx":1DCE
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label30 
         BackColor       =   &H80000011&
         Caption         =   "CTRL+G Controllo Giacenze"
         Height          =   375
         Left            =   9240
         TabIndex        =   20
         Top             =   600
         Width           =   1455
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   9
         Left            =   10920
         Picture         =   "frmAnagraficaTrasporto.frx":2210
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label31 
         BackColor       =   &H80000011&
         Caption         =   "F11 - Torna al menù principale"
         Height          =   375
         Left            =   10680
         TabIndex        =   19
         Top             =   600
         Width           =   1215
      End
      Begin VB.Label Label10 
         BackColor       =   &H80000011&
         Caption         =   "F2 - Clienti"
         Height          =   255
         Left            =   0
         TabIndex        =   18
         Top             =   600
         Width           =   975
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   0
         Left            =   0
         Picture         =   "frmAnagraficaTrasporto.frx":2652
         Top             =   120
         Width           =   480
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   10
         Left            =   3720
         Picture         =   "frmAnagraficaTrasporto.frx":2A94
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label9 
         BackColor       =   &H80000011&
         Caption         =   "F8 - Personale"
         Height          =   375
         Left            =   5760
         TabIndex        =   17
         Top             =   600
         Width           =   975
      End
   End
   Begin VB.TextBox txtTelefono 
      Height          =   285
      Left            =   4080
      MaxLength       =   30
      TabIndex        =   5
      Text            =   " "
      Top             =   4080
      Width           =   2895
   End
   Begin VB.CheckBox chkEsterno 
      Caption         =   " "
      Height          =   255
      Left            =   4080
      TabIndex        =   8
      Top             =   5640
      Width           =   615
   End
   Begin VB.CheckBox ChkInterno 
      Caption         =   " "
      Height          =   375
      Left            =   4080
      TabIndex        =   7
      Top             =   5040
      Width           =   615
   End
   Begin MSDataListLib.DataCombo dtcEmail 
      Bindings        =   "frmAnagraficaTrasporto.frx":2ED6
      Height          =   315
      Left            =   4080
      TabIndex        =   6
      Top             =   4560
      Width           =   2895
      _ExtentX        =   5106
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "e_mail"
      Text            =   " "
      Object.DataMember      =   "qryAnagEmailTrasporto"
   End
   Begin MSDataListLib.DataCombo dtcCitta 
      Bindings        =   "frmAnagraficaTrasporto.frx":2EF4
      Height          =   315
      Left            =   4080
      TabIndex        =   4
      Top             =   3600
      Width           =   2895
      _ExtentX        =   5106
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "citta"
      BoundColumn     =   "citta"
      Text            =   " "
      Object.DataMember      =   "qryAnagCittaTrasporto"
   End
   Begin MSDataListLib.DataCombo dtcIndirizzo 
      Bindings        =   "frmAnagraficaTrasporto.frx":2F12
      Height          =   315
      Left            =   4080
      TabIndex        =   3
      Top             =   3120
      Width           =   2895
      _ExtentX        =   5106
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "indirizzo"
      BoundColumn     =   "indirizzo"
      Text            =   " "
      Object.DataMember      =   "qryAnagIndirizzoTrasporto"
   End
   Begin MSDataListLib.DataCombo dtcCognome 
      Bindings        =   "frmAnagraficaTrasporto.frx":2F30
      Height          =   315
      Left            =   4080
      TabIndex        =   2
      Top             =   2640
      Width           =   2895
      _ExtentX        =   5106
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "Cognome"
      Text            =   " "
      Object.DataMember      =   "qryAnagCognomeTrasporto"
   End
   Begin VB.TextBox txtNome 
      Height          =   285
      Left            =   4080
      MaxLength       =   30
      TabIndex        =   1
      Text            =   " "
      Top             =   2160
      Width           =   2895
   End
   Begin VB.Label Label8 
      Caption         =   "ESTERNO"
      Height          =   375
      Left            =   1800
      TabIndex        =   15
      Top             =   5520
      Width           =   2175
   End
   Begin VB.Label Label7 
      Caption         =   "INTERNO"
      Height          =   375
      Left            =   1800
      TabIndex        =   14
      Top             =   5040
      Width           =   2055
   End
   Begin VB.Label Label6 
      Caption         =   "E - MAIL"
      Height          =   375
      Left            =   1800
      TabIndex        =   13
      Top             =   4560
      Width           =   2055
   End
   Begin VB.Label Label5 
      Caption         =   "TELEFONO"
      Height          =   375
      Left            =   1800
      TabIndex        =   12
      Top             =   4080
      Width           =   2055
   End
   Begin VB.Label Label4 
      Caption         =   "CITTA"
      Height          =   375
      Left            =   1800
      TabIndex        =   11
      Top             =   3600
      Width           =   2055
   End
   Begin VB.Label Label3 
      Caption         =   "INDIRIZZO"
      Height          =   375
      Left            =   1800
      TabIndex        =   10
      Top             =   3120
      Width           =   2055
   End
   Begin VB.Label Label2 
      Caption         =   "COGNOME"
      Height          =   375
      Left            =   1800
      TabIndex        =   9
      Top             =   2640
      Width           =   2055
   End
   Begin VB.Label Label1 
      Caption         =   "NOME"
      Height          =   375
      Left            =   1800
      TabIndex        =   0
      Top             =   2160
      Width           =   2055
   End
   Begin VB.Menu mFile 
      Caption         =   "File"
      Begin VB.Menu mnuFile 
         Caption         =   "Clienti"
         Index           =   1
         Shortcut        =   {F2}
      End
      Begin VB.Menu mnuFile 
         Caption         =   "Depositi"
         Index           =   2
         Shortcut        =   {F3}
      End
      Begin VB.Menu mnuFile 
         Caption         =   "Fornitori"
         Index           =   3
         Shortcut        =   {F4}
      End
      Begin VB.Menu mnuFile 
         Caption         =   "Movimenti di scarico"
         Index           =   4
         Shortcut        =   {F5}
      End
      Begin VB.Menu mnuFile 
         Caption         =   "Merci"
         Index           =   5
         Shortcut        =   {F6}
      End
      Begin VB.Menu mnuFile 
         Caption         =   "Movimenti di carico"
         Index           =   6
         Shortcut        =   {F7}
      End
      Begin VB.Menu mnuFile 
         Caption         =   "Personale"
         Index           =   7
         Shortcut        =   {F8}
      End
      Begin VB.Menu mnuFile 
         Caption         =   "Trasporto"
         Index           =   8
         Shortcut        =   {F9}
      End
      Begin VB.Menu mnuFile 
         Caption         =   "Controllo Giacenze"
         Index           =   9
         Shortcut        =   ^G
      End
   End
   Begin VB.Menu mAnagrafiche 
      Caption         =   "Anagrafiche"
      Begin VB.Menu mnuAnagrafiche 
         Caption         =   "Clienti"
         Index           =   1
         Shortcut        =   ^{F2}
      End
      Begin VB.Menu mnuAnagrafiche 
         Caption         =   "Depositi"
         Index           =   2
         Shortcut        =   ^{F3}
      End
      Begin VB.Menu mnuAnagrafiche 
         Caption         =   "Fornitori"
         Index           =   3
         Shortcut        =   ^{F11}
      End
      Begin VB.Menu mnuAnagrafiche 
         Caption         =   "Movimenti di scarico"
         Index           =   4
         Shortcut        =   ^{F5}
      End
      Begin VB.Menu mnuAnagrafiche 
         Caption         =   "Merci"
         Index           =   5
         Shortcut        =   ^{F6}
      End
      Begin VB.Menu mnuAnagrafiche 
         Caption         =   "Movimenti di carico"
         Index           =   6
         Shortcut        =   ^{F7}
      End
      Begin VB.Menu mnuAnagrafiche 
         Caption         =   "Personale"
         Index           =   7
         Shortcut        =   ^{F8}
      End
   End
   Begin VB.Menu mStampe 
      Caption         =   "Stampe"
      Begin VB.Menu mnuStampe 
         Caption         =   "Clienti"
         Index           =   1
         Shortcut        =   +{F2}
      End
      Begin VB.Menu mnuStampe 
         Caption         =   "Depositi"
         Index           =   2
         Shortcut        =   +{F3}
      End
      Begin VB.Menu mnuStampe 
         Caption         =   "Fornitori"
         Index           =   3
         Shortcut        =   +{F4}
      End
      Begin VB.Menu mnuStampe 
         Caption         =   "Movimenti di scarico"
         Index           =   4
         Shortcut        =   +{F5}
      End
      Begin VB.Menu mnuStampe 
         Caption         =   "Merci"
         Index           =   5
         Shortcut        =   +{F6}
      End
      Begin VB.Menu mnuStampe 
         Caption         =   "Movimenti di carico"
         Index           =   6
         Shortcut        =   +{F7}
      End
      Begin VB.Menu mnuStampe 
         Caption         =   "Personale"
         Index           =   7
         Shortcut        =   +{F8}
      End
      Begin VB.Menu mnuStampe 
         Caption         =   "Trasporto"
         Index           =   8
         Shortcut        =   +{F9}
      End
   End
   Begin VB.Menu mEsci 
      Caption         =   "Fine"
      Begin VB.Menu mnuFine 
         Caption         =   "Torna al menù principale"
         Index           =   1
         Shortcut        =   {F11}
      End
      Begin VB.Menu mnuFine 
         Caption         =   "Fine"
         Index           =   2
         Shortcut        =   {F12}
      End
   End
End
Attribute VB_Name = "frmAnagraficaTrasporto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'FIXIT: Utilizzare Option Explicit per impedire la creazione implicita di variabili di tipo Variant.     FixIT90210ae-R383-H1984
Private Sub dtcCitta_Change()
Dim sqlCitta As String
Dim sqlrecCitta As New ADODB.Recordset
sqlCitta = "Select * from trasporto where citta ='" & dtcCitta.Text & "'"
sqlrecCitta.Open sqlCitta, deDistribuzioni.cnDistribuzioni, adOpenDynamic, adLockOptimistic
txtNome.Text = sqlrecCitta.Fields!nome
dtcCognome.Text = sqlrecCitta.Fields!cognome
dtcIndirizzo.Text = sqlrecCitta.Fields!indirizzo
dtcCitta.Text = sqlrecCitta.Fields!citta
txtTelefono.Text = sqlrecCitta.Fields!telefono
dtcEmail.Text = sqlrecCitta.Fields!e_mail
If sqlrecCitta.Fields!interno = True Then
   ChkInterno.Value = 1
   chkEsterno.Value = 0
Else
   ChkInterno.Value = 0
   chkEsterno.Value = 1
End If
sqlrecCitta.Close
Set sqlrecCitta = Nothing

End Sub
 

Private Sub dtcCognome_Change()
Dim sqlCognome As String
Dim sqlrecCognome As New ADODB.Recordset
sqlCognome = "Select * from trasporto where cognome = '" & dtcCognome.Text & "'"
sqlrecCognome.Open sqlCognome, deDistribuzioni.cnDistribuzioni, adOpenDynamic, adLockOptimistic
txtNome.Text = sqlrecCognome.Fields!nome
dtcCognome.Text = sqlrecCognome.Fields!cognome
dtcIndirizzo.Text = sqlrecCognome.Fields!indirizzo
dtcCitta.Text = sqlrecCognome.Fields!citta
txtTelefono.Text = sqlrecCognome.Fields!telefono
dtcEmail.Text = sqlrecCognome.Fields!e_mail
If sqlrecCognome.Fields!interno = True Then
   ChkInterno.Value = 1
   chkEsterno.Value = 0
Else
   ChkInterno.Value = 0
   chkEsterno.Value = 1
End If

sqlrecCognome.Close
Set sqlrecCognome = Nothing

End Sub

Private Sub dtcEmail_Change()
  Dim sqlEmail As String
  Dim sqlrecEmail As New ADODB.Recordset
  sqlEmail = "Select * from trasporto where e_mail = '" & dtcEmail.Text & "'"
  sqlrecEmail.Open sqlEmail, deDistribuzioni.cnDistribuzioni, adOpenDynamic, adLockOptimistic
  txtNome.Text = sqlrecEmail.Fields!nome
  dtcCognome.Text = sqlrecEmail.Fields!cognome
  dtcIndirizzo.Text = sqlrecEmail.Fields!indirizzo
  dtcCitta.Text = sqlrecEmail.Fields!citta
  txtTelefono.Text = sqlrecEmail.Fields!telefono
  dtcEmail.Text = sqlrecEmail.Fields!e_mail
  If sqlrecEmail.Fields!interno = True Then
     ChkInterno.Value = 1
     chkEsterno.Value = 0
  Else
     ChkInterno.Value = 0
     chkEsterno.Value = 1
  End If
  sqlrecEmail.Close
  Set sqlrecEmail = Nothing
End Sub

 

Private Sub dtcIndirizzo_Change()
  Dim sqlIndirizzo As String
  Dim sqlrecIndirizzo As New ADODB.Recordset
  sqlIndirizzo = "Select * from trasporto where indirizzo = '" & dtcIndirizzo.Text & "'"
  sqlrecIndirizzo.Open sqlIndirizzo, deDistribuzioni.cnDistribuzioni, adOpenDynamic, adLockOptimistic
  txtNome.Text = sqlrecIndirizzo.Fields!nome
  dtcCognome.Text = sqlrecIndirizzo.Fields!cognome
  dtcIndirizzo.Text = sqlrecIndirizzo.Fields!indirizzo
  dtcCitta.Text = sqlrecIndirizzo.Fields!citta
  txtTelefono.Text = sqlrecIndirizzo.Fields!telefono
  dtcEmail.Text = sqlrecIndirizzo.Fields!e_mail
  If sqlrecIndirizzo.Fields!interno = True Then
     ChkInterno.Value = 1
     chkEsterno.Value = 0
  Else
     ChkInterno.Value = 0
     chkEsterno.Value = 1
  End If
  sqlrecIndirizzo.Close
  Set sqlrecIndirizzo = Nothing
  
End Sub
 
 
 
Private Sub img_stampa_Click(Index As Integer)
            Select Case Index
                   Case Is = 0
                        stampe.stampa_Depositi
                   Case Is = 1
                        stampe.stampa_fornitori
                   Case Is = 2
                        stampe.stampa_merci
                   Case Is = 3
                        stampe.stampa_movimenti_carico
                        stampe.stampa_movimenti_scarico
                   Case Is = 4
                        stampe.stampa_personale
                   Case Is = 5
                        stampe.stampa_trasporto
                        
            End Select
            
End Sub

Private Sub imgTestata_Click(Index As Integer)
            Select Case Index
                   Case Is = 0
                     Dim frmClienti As frmClienti
                     Set frmClienti = New frmClienti
                         frmClienti.Show
                   Case Is = 1
                     Dim frmDepositi As frmDepositi
                     Set frmDepositi = New frmDepositi
                         frmDepositi.Show
                   Case Is = 2
                     Dim frmFornitori As frmFornitori
                     Set frmFornitori = New frmFornitori
                         frmFornitori.Show
                   Case Is = 3
                     Dim frmMerci As frmMerci
                     Set frmMerci = New frmMerci
                         frmMerci.Show
                   Case Is = 4
                     Dim frmMovimentiCarico As frmMovimentiCarico
                     Set frmMovimentiCarico = New frmMovimentiCarico
                         frmMovimentiCarico.Show
                   Case Is = 5
                     Dim frmPersonale As frmPersonale
                     Set frmPersonale = New frmPersonale
                         frmPersonale.Show
                   Case Is = 6
                     Dim frmTrasporto As frmTrasporto
                     Set frmTrasporto = New frmTrasporto
                         frmTrasporto.Show
                   Case Is = 7
                     Dim frmElencoStampe As frmElencoStampe
                     Set frmElencoStampe = New frmElencoStampe
                         frmElencoStampe.Show
                   Case Is = 8
                     Dim frmControlloGiacenze As frmControlloGiacenze
                     Set frmControlloGiacenze = New frmControlloGiacenze
                         frmControlloGiacenze.Show
                   Case Is = 9
                     Unload Me
                     Dim frmPrincipale As frmPrincipale
                     Set frmPrincipale = New frmPrincipale
                         frmPrincipale.Show
                         
                   Case Is = 10
                     Dim frmMovScarico As frmMovScarico
                     Set frmMovScarico = New frmMovScarico
                         frmMovScarico.Show
             End Select
            
End Sub

Private Sub mnuAnagrafiche_Click(Index As Integer)
            Select Case Index
                   Case Is = 1
                        Dim frmAnagraficaClienti As frmAnagraficaClienti
                        Set frmAnagraficaClienti = New frmAnagraficaClienti
                            frmAnagraficaClienti.Show
                   Case Is = 2
                        Dim frmAnagraficaDepositi As frmAnagraficaDepositi
                        Set frmAnagraficaDepositi = New frmAnagraficaDepositi
                            frmAnagraficaDepositi.Show
                   Case Is = 3
                        Dim frmAnagraficaFornitori As frmAnagraficaFornitori
                        Set frmAnagraficaFornitori = New frmAnagraficaFornitori
                            frmAnagraficaFornitori.Show
                   Case Is = 4
                        Dim frmAnagraficaMovimentiScarico As frmAnagraficaMovimentiScarico
                        Set frmAnagraficaMovimentiScarico = New frmAnagraficaMovimentiScarico
                            frmAnagraficaMovimentiScarico.Show
                   Case Is = 5
                        Dim frmAnagraficaMerci As frmAnagraficaMerci
                        Set frmAnagraficaMerci = New frmAnagraficaMerci
                            frmAnagraficaMerci.Show
                   Case Is = 6
                        Dim frmAnagraficaMovimenti As frmAnagraficaMovimenti
                        Set frmAnagraficaMovimenti = New frmAnagraficaMovimenti
                            frmAnagraficaMovimenti.Show
                   Case Is = 7
                        Dim frmAnagraficaPersonale As frmAnagraficaPersonale
                        Set frmAnagraficaPersonale = New frmAnagraficaPersonale
                            frmAnagraficaPersonale.Show
                            
            
            
            
            
            
            
            
            End Select
            
End Sub

Private Sub mnuFile_Click(Index As Integer)
            Select Case Index
                   Case Is = 1
                        Dim frmClienti As frmClienti
                        Set frmClienti = New frmClienti
                            frmClienti.Show
                   Case Is = 2
                        Dim frmDepositi As frmDepositi
                        Set frmDepositi = New frmDepositi
                            frmDepositi.Show
                   Case Is = 3
                        Dim frmFornitori As frmFornitori
                        Set frmFornitori = New frmFornitori
                            frmFornitori.Show
                   Case Is = 4
                        Dim frmMovScarico As frmMovScarico
                        Set frmMovScarico = New frmMovScarico
                            frmMovScarico.Show
                   Case Is = 5
                        Dim frmMerci As frmMerci
                        Set frmMerci = New frmMerci
                            frmMerci.Show
                   Case Is = 6
                        Dim frmMovimentiCarico As frmMovimentiCarico
                        Set frmMovimentiCarico = New frmMovimentiCarico
                            frmMovimentiCarico.Show
                   Case Is = 7
                        Dim frmPersonale As frmPersonale
                        Set frmPersonale = New frmPersonale
                            frmPersonale.Show
                   Case Is = 8
                        Dim frmTrasporto As frmTrasporto
                        Set frmTrasporto = New frmTrasporto
                            frmTrasporto.Show
                   Case Is = 9
                        Dim frmControlloGiacenze As frmControlloGiacenze
                        Set frmControlloGiacenze = New frmControlloGiacenze
                            frmControlloGiacenze.Show
                            
            End Select
            
End Sub

Private Sub mnuFine_Click(Index As Integer)
            Select Case Index
                   Case Is = 1
                        Unload Me
                        Dim frmPrincipale As frmPrincipale
                        Set frmPrincipale = New frmPrincipale
                            frmPrincipale.Show
                   Case Is = 2
                        Unload Me
                        End
            End Select
            
End Sub

Private Sub mnuStampe_Click(Index As Integer)
            Select Case Index
                   Case Is = 1
                        stampe.stampa_Clienti
                   Case Is = 2
                        stampe.stampa_Depositi
                   Case Is = 3
                        stampe.stampa_fornitori
                   Case Is = 4
                        stampe.stampa_movimenti_scarico
                   Case Is = 5
                        stampe.stampa_merci
                   Case Is = 6
                        stampe.stampa_movimenti_carico
                   Case Is = 7
                        stampe.stampa_personale
                   Case Is = 8
                        stampe.stampa_trasporto
            End Select
            
End Sub

VERSION 5.00
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form frmAnagraficaClienti 
   Caption         =   "ANAGRAFICA CLIENTI"
   ClientHeight    =   8190
   ClientLeft      =   165
   ClientTop       =   855
   ClientWidth     =   11880
   LinkTopic       =   "Form1"
   ScaleHeight     =   8190
   ScaleWidth      =   11880
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.PictureBox pic_testata 
      BackColor       =   &H80000011&
      Height          =   1095
      Index           =   0
      Left            =   0
      ScaleHeight     =   1035
      ScaleWidth      =   11955
      TabIndex        =   10
      Top             =   0
      Width           =   12015
      Begin VB.PictureBox Picture1 
         Height          =   15
         Left            =   0
         ScaleHeight     =   15
         ScaleWidth      =   975
         TabIndex        =   22
         Top             =   1080
         Width           =   975
      End
      Begin VB.Label Label7 
         BackColor       =   &H80000011&
         Caption         =   "F8 - Personale"
         Height          =   375
         Left            =   5760
         TabIndex        =   21
         Top             =   600
         Width           =   975
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   10
         Left            =   3840
         Picture         =   "frmAnagraficaClienti.frx":0000
         Top             =   120
         Width           =   480
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   0
         Left            =   120
         Picture         =   "frmAnagraficaClienti.frx":0442
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label6 
         BackColor       =   &H80000011&
         Caption         =   "F2 - Clienti"
         Height          =   255
         Left            =   120
         TabIndex        =   20
         Top             =   600
         Width           =   975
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
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   9
         Left            =   10920
         Picture         =   "frmAnagraficaClienti.frx":0884
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label30 
         BackColor       =   &H80000011&
         Caption         =   "CTRL+G Controllo Giacenze"
         Height          =   375
         Left            =   9240
         TabIndex        =   18
         Top             =   600
         Width           =   1455
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   8
         Left            =   9360
         Picture         =   "frmAnagraficaClienti.frx":0CC6
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label29 
         BackColor       =   &H80000011&
         Caption         =   "CTRL+S Elenco Stampe"
         Height          =   495
         Left            =   8040
         TabIndex        =   17
         Top             =   600
         Width           =   1095
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   7
         Left            =   8040
         Picture         =   "frmAnagraficaClienti.frx":1108
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label21 
         BackColor       =   &H80000011&
         Caption         =   "F9 - Trasporto"
         Height          =   375
         Left            =   6840
         TabIndex        =   16
         Top             =   600
         Width           =   1095
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   6
         Left            =   6840
         Picture         =   "frmAnagraficaClienti.frx":154A
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label20 
         BackColor       =   &H80000011&
         Caption         =   "F5 - Scarico "
         Height          =   375
         Left            =   3840
         TabIndex        =   15
         Top             =   600
         Width           =   855
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   5
         Left            =   5640
         Picture         =   "frmAnagraficaClienti.frx":198C
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label19 
         BackColor       =   &H80000011&
         Caption         =   "F7 - Carico "
         Height          =   375
         Left            =   4800
         TabIndex        =   14
         Top             =   600
         Width           =   1095
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   4
         Left            =   4800
         Picture         =   "frmAnagraficaClienti.frx":1DCE
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label17 
         BackColor       =   &H80000011&
         Caption         =   "F6 - Merci"
         Height          =   255
         Left            =   3000
         TabIndex        =   13
         Top             =   600
         Width           =   975
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   3
         Left            =   3000
         Picture         =   "frmAnagraficaClienti.frx":2210
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label11 
         BackColor       =   &H80000011&
         Caption         =   "F4 - Fornitori"
         Height          =   375
         Left            =   2040
         TabIndex        =   12
         Top             =   600
         Width           =   975
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   2
         Left            =   2040
         Picture         =   "frmAnagraficaClienti.frx":2652
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label8 
         BackColor       =   &H80000011&
         Caption         =   "F3 - Depositi"
         Height          =   255
         Left            =   1080
         TabIndex        =   11
         Top             =   600
         Width           =   975
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   1
         Left            =   1080
         Picture         =   "frmAnagraficaClienti.frx":2A94
         Top             =   120
         Width           =   480
      End
   End
   Begin MSDataListLib.DataCombo dtcEmail 
      Bindings        =   "frmAnagraficaClienti.frx":2ED6
      Height          =   315
      Left            =   4800
      TabIndex        =   5
      Top             =   5400
      Width           =   2775
      _ExtentX        =   4895
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "e_mail"
      Text            =   " "
      Object.DataMember      =   "qryAnagEmail"
   End
   Begin MSDataListLib.DataCombo dtcTelefono 
      Bindings        =   "frmAnagraficaClienti.frx":2EF4
      Height          =   315
      Left            =   4800
      TabIndex        =   4
      Top             =   5040
      Width           =   2775
      _ExtentX        =   4895
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "telefono"
      Text            =   " "
      Object.DataMember      =   "qryAnagTelefono"
   End
   Begin MSDataListLib.DataCombo dtcCitta 
      Bindings        =   "frmAnagraficaClienti.frx":2F12
      Height          =   315
      Left            =   4800
      TabIndex        =   3
      Top             =   4680
      Width           =   2775
      _ExtentX        =   4895
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "citta"
      Text            =   " "
      Object.DataMember      =   "qryAnagCitta"
   End
   Begin MSDataListLib.DataCombo dtcIndirizzo 
      Bindings        =   "frmAnagraficaClienti.frx":2F30
      Height          =   315
      Left            =   4800
      TabIndex        =   2
      Top             =   4320
      Width           =   2775
      _ExtentX        =   4895
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "indirizzo"
      Text            =   " "
      Object.DataMember      =   "qryAnagIndClienti"
   End
   Begin MSDataListLib.DataCombo dtcRagioneSociale 
      Bindings        =   "frmAnagraficaClienti.frx":2F4E
      DataSource      =   " "
      Height          =   315
      Left            =   4800
      TabIndex        =   1
      Top             =   3960
      Width           =   2775
      _ExtentX        =   4895
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "ragSocCliente"
      Text            =   " "
      Object.DataMember      =   "qryAnagRagSoc"
   End
   Begin VB.Label Label5 
      Caption         =   "E - MAIL"
      Height          =   375
      Left            =   1920
      TabIndex        =   9
      Top             =   5400
      Width           =   2175
   End
   Begin VB.Label Label4 
      Caption         =   "TELEFONO"
      Height          =   255
      Left            =   1920
      TabIndex        =   8
      Top             =   5040
      Width           =   2175
   End
   Begin VB.Label Label3 
      Caption         =   "CITTA"
      Height          =   375
      Left            =   1920
      TabIndex        =   7
      Top             =   4680
      Width           =   2175
   End
   Begin VB.Label Label2 
      Caption         =   "INDIRIZZO"
      Height          =   255
      Index           =   0
      Left            =   1920
      TabIndex        =   6
      Top             =   4320
      Width           =   2055
   End
   Begin VB.Label Label1 
      Caption         =   "RAGIONE SOCIALE"
      Height          =   255
      Left            =   1920
      TabIndex        =   0
      Top             =   3960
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
         Caption         =   "Merci"
         Index           =   4
         Shortcut        =   {F6}
      End
      Begin VB.Menu mnuFile 
         Caption         =   "Movimenti di Carico"
         Index           =   5
         Shortcut        =   {F7}
      End
      Begin VB.Menu mnuFile 
         Caption         =   "Movimenti di Scarico"
         Index           =   6
         Shortcut        =   {F5}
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
         Index           =   10
         Shortcut        =   ^G
      End
   End
   Begin VB.Menu mAnagrafiche 
      Caption         =   "Anagrafiche"
      Index           =   1
      Begin VB.Menu mnuAnagrafiche 
         Caption         =   "Depositi"
         Index           =   1
         Shortcut        =   ^{F3}
      End
      Begin VB.Menu mnuAnagrafiche 
         Caption         =   "Fornitori"
         Index           =   2
         Shortcut        =   ^{F11}
      End
      Begin VB.Menu mnuAnagrafiche 
         Caption         =   "Merci"
         Index           =   3
         Shortcut        =   ^{F6}
      End
      Begin VB.Menu mnuAnagrafiche 
         Caption         =   "Movimenti di Carico"
         Index           =   4
         Shortcut        =   ^{F7}
      End
      Begin VB.Menu mnuAnagrafiche 
         Caption         =   "Movimenti di Scarico"
         Index           =   5
         Shortcut        =   ^{F5}
      End
      Begin VB.Menu mnuAnagrafiche 
         Caption         =   "Personale"
         Index           =   6
         Shortcut        =   ^{F8}
      End
      Begin VB.Menu mnuAnagrafiche 
         Caption         =   "Trasporto"
         Index           =   7
         Shortcut        =   ^{F9}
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
         Caption         =   "Merci"
         Index           =   4
         Shortcut        =   +{F6}
      End
      Begin VB.Menu mnuStampe 
         Caption         =   "Movimenti di carico"
         Index           =   5
         Shortcut        =   +{F7}
      End
      Begin VB.Menu mnuStampe 
         Caption         =   "Movimenti di scarico"
         Index           =   6
         Shortcut        =   +{F5}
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
   Begin VB.Menu mFine 
      Caption         =   "Fine"
      Begin VB.Menu mnuEsci 
         Caption         =   "Torna al menù principale"
         Index           =   1
         Shortcut        =   {F11}
      End
      Begin VB.Menu mnuEsci 
         Caption         =   "Esci"
         Index           =   2
         Shortcut        =   {F12}
      End
   End
End
Attribute VB_Name = "frmAnagraficaClienti"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'FIXIT: Utilizzare Option Explicit per impedire la creazione implicita di variabili di tipo Variant.     FixIT90210ae-R383-H1984
Private Sub dtcCitta_Click(Area As Integer)
Area = Area + 1
Dim citta As String
Dim sqlCitta As String
Dim sqlrecCitta As New ADODB.Recordset
If dtcCitta.Text <> " " Then
  citta = dtcCitta.Text
  sqlCitta = "Select * from Clienti where citta = '" & dtcCitta.Text & "'"
  sqlrecCitta.Open sqlCitta, deDistribuzioni.cnDistribuzioni, adOpenDynamic, adLockOptimistic
  sqlrecCitta.MoveFirst
  dtcIndirizzo.Text = sqlrecCitta.Fields!indirizzo
  dtcRagioneSociale.Text = sqlrecCitta.Fields!ragSocCliente
  dtcCitta.Text = sqlrecCitta.Fields!citta
  dtcTelefono.Text = sqlrecCitta.Fields!telefono
  dtcEmail.Text = sqlrecCitta.Fields!e_mail
  sqlrecCitta.Close
  Set sqlrecCitta = Nothing
End If

End Sub

Private Sub dtcEmail_Change()
Dim sqlEmail As String
Dim sqlrecEmail As New ADODB.Recordset
sqlEmail = "Select * from Clienti where e_mail = '" & dtcEmail.Text & "'"
sqlrecEmail.Open sqlEmail, deDistribuzioni.cnDistribuzioni.ConnectionString, adOpenDynamic, adLockOptimistic
dtcRagioneSociale.Text = sqlrecEmail.Fields!ragSocCliente
dtcCitta.Text = sqlrecEmail.Fields!citta
dtcTelefono.Text = sqlrecEmail.Fields!telefono
sqlrecEmail.Close
Set sqlrecEmail = Nothing

End Sub


Private Sub dtcIndirizzo_Change()
Dim sqlIndirizzo As String
Dim sqlrecInd As New ADODB.Recordset
sqlIndirizzo = "Select * from Clienti where indirizzo = '" & dtcIndirizzo.Text & "'"
sqlrecInd.Open sqlIndirizzo, deDistribuzioni.cnDistribuzioni, adOpenDynamic, adLockOptimistic
dtcRagioneSociale.Text = sqlrecInd.Fields!ragSocCliente
dtcCitta.Text = sqlrecInd.Fields!citta
dtcTelefono.Text = sqlrecInd.Fields!telefono
dtcEmail.Text = sqlrecInd.Fields!e_mail
sqlrecInd.Close
Set sqlrec = Nothing

End Sub



Private Sub dtcRagioneSociale_Change()
Dim sqlragSoc As String
Dim sqlrec As New ADODB.Recordset

sqlragSoc = "Select * from Clienti where ragSocCliente = '" & dtcRagioneSociale.Text & "'"
sqlrec.Open sqlragSoc, deDistribuzioni.cnDistribuzioni, adOpenDynamic, adLockOptimistic
dtcIndirizzo.Text = sqlrec.Fields!indirizzo
dtcCitta.Text = sqlrec.Fields!citta
dtcTelefono.Text = sqlrec.Fields!telefono
dtcEmail.Text = sqlrec.Fields!e_mail
 
sqlrec.Close
Set sqlrec = Nothing

End Sub
Private Sub dtcTelefono_Change()
Dim sqltelefono As String
Dim sqlrecTelefono As New ADODB.Recordset
sqltelefono = "Select * from Clienti where telefono = '" & dtcTelefono.Text & "'"
sqlrecTelefono.Open sqltelefono, deDistribuzioni.cnDistribuzioni, adOpenDynamic, adLockOptimistic

dtcIndirizzo.Text = sqlrecTelefono.Fields!indirizzo
dtcCitta.Text = sqlrecTelefono.Fields!citta
dtcTelefono.Text = sqlrecTelefono.Fields!telefono
dtcEmail.Text = sqlrecTelefono.Fields!e_mail
sqlrecTelefono.Close
Set sqlrecTelefono = Nothing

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
                        Unload Me
                        
                        Dim frmClienti As frmClienti
                        Set frmClienti = New frmClienti
                            frmClienti.Show
                   Case Is = 1
                        Unload Me
                        Dim frmDepositi As frmDepositi
                        Set frmDepositi = New frmDepositi
                            frmDepositi.Show
                   Case Is = 2
                        Unload Me
                        Dim frmFornitori As frmFornitori
                        Set frmFornitori = New frmFornitori
                            frmFornitori.Show
                   Case Is = 3
                        Unload Me
                        Dim frmMerci As frmMerci
                        Set frmMerci = New frmMerci
                            frmMerci.Show
                   Case Is = 4
                        Unload Me
                        Dim frmMovimentiCarico As frmMovimentiCarico
                        Set frmMovimentiCarico = New frmMovimentiCarico
                            frmMovimentiCarico.Show
                   Case Is = 5
                        Unload Me
                        Dim frmPersonale As frmPersonale
                        Set frmPersonale = New frmPersonale
                            frmPersonale.Show
                   Case Is = 6
                        Unload Me
                        Dim frmTrasporto As frmTrasporto
                        Set frmTrasporto = New frmTrasporto
                            frmTrasporto.Show
                   Case Is = 7
                        Unload Me
                        Dim frmElencoStampe As frmElencoStampe
                        Set frmElencoStampe = New frmElencoStampe
                            frmElencoStampe.Show
                   Case Is = 8
                        Unload Me
                        Dim frmControlloGiacenze As frmControlloGiacenze
                        Set frmControlloGiacenze = New frmControlloGiacenze
                            frmControlloGiacenze.Show
                   Case Is = 9
                        Unload Me
                        Dim frmPrincipale As frmPrincipale
                        Set frmPrincipale = New frmPrincipale
                            frmPrincipale.Show
                   Case Is = 10
                        Unload Me
                        Dim frmMovScarico As frmMovScarico
                        Set frmMovScarico = New frmMovScarico
                            frmMovScarico.Show
                            
             End Select
            
End Sub

Private Sub mnuAnagrafiche_Click(Index As Integer)
            Select Case Index
                   Case Is = 1
                   Load frmAnagraficaDepositi
                        frmAnagraficaDepositi.Show
                   Case Is = 2
                   Load frmAnagraficaFornitori
                        frmAnagraficaFornitori.Show
                   Case Is = 3
                   Load frmAnagraficaMerci
                        frmAnagraficaMerci.Show
                   Case Is = 4
                   Load frmAnagraficaMovimenti
                        frmAnagraficaMovimenti.Show
                   Case Is = 5
                   Load frmAnagraficaMovimentiScarico
                        frmAnagraficaMovimentiScarico.Show
                   Case Is = 6
                   Load frmAnagraficaPersonale
                        frmAnagraficaPersonale.Show
                   Case Is = 7
                   Load frmAnagraficaTrasporto
                        frmAnagraficaTrasporto.Show
            End Select
End Sub

Private Sub mnuEsci_Click(Index As Integer)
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

Private Sub mnuFile_Click(Index As Integer)
            Select Case Index
                   Case Is = 1
                   Load frmClienti
                        frmClienti.Show
                   Case Is = 2
                   Load frmDepositi
                        frmDepositi.Show
                   Case Is = 3
                   Load frmFornitori
                        frmFornitori.Show
                   Case Is = 4
                   Load frmMerci
                        frmMerci.Show
                   Case Is = 5
                   Load frmMovimenti
                        frmMovimenti.Show
                   Case Is = 6
                   Load frmMovimentiScarico
                        frmMovimentiScarico.Show
                   Case Is = 7
                   Load frmPersonale
                        frmPersonale.Show
                   Case Is = 8
                   Load frmTrasporto
                        frmTrasporto.Show
                   Case Is = 9
                   Load frmPrincipale
                        frmPrincipale.Show
                        
                   Case Is = 10
                   Load frmControlloGiacenze
                        frmControlloGiacenze.Show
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
                        stampe.stampa_merci
                   Case Is = 5
                        stampe.stampa_movimenti_carico
                   Case Is = 6
                        stampe.stampa_movimenti_scarico
                   Case Is = 7
                        stampe.stampa_personale
                   Case Is = 8
                        stampe.stampa_trasporto
                        
            End Select
End Sub

Private Sub Pic_stampa_Click(Index As Integer)
            Select Case Index
                  
                   Case Is = 2
                        stampe.stampa_Depositi
                   Case Is = 0
                        stampe.stampa_fornitori
                   Case Is = 3
                        stampe.stampa_merci
                   Case Is = 4
                        stampe.stampa_movimenti_carico
                        stampe.stampa_movimenti_scarico
                   Case Is = 5
                        stampe.stampa_personale
                   Case Is = 6
                        stampe.stampa_trasporto
            End Select
            
                        
End Sub

Private Sub Pic_testata_Click(Index As Integer)
            Select Case Index
              
                   
                   Case Is = 0
                        Load frmDepositi
                             frmDepositi.Show
                   Case Is = 3
                        Load frmFornitori
                             frmFornitori.Show
                   Case Is = 1
                        Load frmMerci
                             frmMerci.Show
                   Case Is = 2
                        Load frmMovimenti
                             frmMovimenti.Show
                   Case Is = 4
                        Load frmPersonale
                             frmPersonale.Show
                   Case Is = 5
                        Load frmClienti
                             frmClienti.Show
                             
                   Case Is = 6
                        Load frmTrasporto
                             frmTrasporto.Show
                   Case Is = 7
                       Load frmPrincipale
                            frmPrincipale.Show
                            
                   Case Is = 8
                        Load frmElencoStampe
                             frmElencoStampe.Show
                   Case Is = 9
                        Unload Me
                        End
                   Case Is = 10
                        Load frmControlloGiacenze
                             frmControlloGiacenze.Show
                End Select
                 
                        
End Sub

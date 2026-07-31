VERSION 5.00
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form frmAnagraficaFornitori 
   Caption         =   "ANAGRAFICA FORNITORI"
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
      TabIndex        =   12
      Top             =   0
      Width           =   12015
      Begin VB.PictureBox Picture1 
         Height          =   15
         Left            =   0
         ScaleHeight     =   15
         ScaleWidth      =   975
         TabIndex        =   13
         Top             =   1080
         Width           =   975
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   1
         Left            =   960
         Picture         =   "frmAnagraficaFornitori.frx":0000
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label9 
         BackColor       =   &H80000011&
         Caption         =   "F3 - Depositi"
         Height          =   255
         Left            =   960
         TabIndex        =   24
         Top             =   600
         Width           =   975
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   2
         Left            =   1920
         Picture         =   "frmAnagraficaFornitori.frx":0442
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label11 
         BackColor       =   &H80000011&
         Caption         =   "F4 - Fornitori"
         Height          =   375
         Left            =   1920
         TabIndex        =   23
         Top             =   600
         Width           =   975
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   3
         Left            =   2880
         Picture         =   "frmAnagraficaFornitori.frx":0884
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label17 
         BackColor       =   &H80000011&
         Caption         =   "F6 - Merci"
         Height          =   255
         Left            =   2880
         TabIndex        =   22
         Top             =   600
         Width           =   735
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   4
         Left            =   4680
         Picture         =   "frmAnagraficaFornitori.frx":0CC6
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label19 
         BackColor       =   &H80000011&
         Caption         =   "F7 - Carico "
         Height          =   375
         Left            =   4680
         TabIndex        =   21
         Top             =   600
         Width           =   855
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   5
         Left            =   5640
         Picture         =   "frmAnagraficaFornitori.frx":1108
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label20 
         BackColor       =   &H80000011&
         Caption         =   "F5 - Scarico "
         Height          =   375
         Left            =   3720
         TabIndex        =   20
         Top             =   600
         Width           =   855
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   6
         Left            =   6720
         Picture         =   "frmAnagraficaFornitori.frx":154A
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label21 
         BackColor       =   &H80000011&
         Caption         =   "F9 - Trasporto"
         Height          =   375
         Left            =   6720
         TabIndex        =   19
         Top             =   600
         Width           =   1095
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   7
         Left            =   8040
         Picture         =   "frmAnagraficaFornitori.frx":198C
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label29 
         BackColor       =   &H80000011&
         Caption         =   "CTRL+S Elenco Stampe"
         Height          =   495
         Left            =   8040
         TabIndex        =   18
         Top             =   600
         Width           =   1095
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   8
         Left            =   9360
         Picture         =   "frmAnagraficaFornitori.frx":1DCE
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label30 
         BackColor       =   &H80000011&
         Caption         =   "CTRL+G Controllo Giacenze"
         Height          =   375
         Left            =   9240
         TabIndex        =   17
         Top             =   600
         Width           =   1455
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   9
         Left            =   10920
         Picture         =   "frmAnagraficaFornitori.frx":2210
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label31 
         BackColor       =   &H80000011&
         Caption         =   "F11 - Torna al menù principale"
         Height          =   375
         Left            =   10680
         TabIndex        =   16
         Top             =   600
         Width           =   1215
      End
      Begin VB.Label Label8 
         BackColor       =   &H80000011&
         Caption         =   "F2 - Clienti"
         Height          =   255
         Left            =   0
         TabIndex        =   15
         Top             =   600
         Width           =   975
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   0
         Left            =   0
         Picture         =   "frmAnagraficaFornitori.frx":2652
         Top             =   120
         Width           =   480
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   10
         Left            =   3720
         Picture         =   "frmAnagraficaFornitori.frx":2A94
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label7 
         BackColor       =   &H80000011&
         Caption         =   "F8 - Personale"
         Height          =   375
         Left            =   5640
         TabIndex        =   14
         Top             =   600
         Width           =   975
      End
   End
   Begin VB.TextBox txtCap 
      Height          =   285
      Left            =   3840
      MaxLength       =   5
      TabIndex        =   4
      Text            =   " "
      Top             =   3840
      Width           =   615
   End
   Begin VB.TextBox txtEmail 
      DataField       =   "e_mailFornitore"
      DataMember      =   "qryFornitori"
      DataSource      =   "deDistribuzioni"
      Height          =   285
      Left            =   3840
      MaxLength       =   30
      TabIndex        =   6
      Text            =   " "
      Top             =   4800
      Width           =   2895
   End
   Begin VB.TextBox txtTelefono 
      DataField       =   "telefonoFornitore"
      DataMember      =   "qryFornitori"
      DataSource      =   "deDistribuzioni"
      Height          =   285
      Left            =   3840
      MaxLength       =   30
      TabIndex        =   5
      Text            =   " "
      Top             =   4320
      Width           =   2175
   End
   Begin MSDataListLib.DataCombo dtcCitta 
      Bindings        =   "frmAnagraficaFornitori.frx":2ED6
      DataField       =   "cittaFornitore"
      DataMember      =   "qryFornitori"
      DataSource      =   "deDistribuzioni"
      Height          =   315
      Left            =   3840
      TabIndex        =   3
      Top             =   3360
      Width           =   2175
      _ExtentX        =   3836
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "cittaFornitore"
      Text            =   " "
      Object.DataMember      =   "qryAnagCittaFornitore"
   End
   Begin MSDataListLib.DataCombo dtcIndirizzo 
      Bindings        =   "frmAnagraficaFornitori.frx":2F01
      DataField       =   "indFornitore"
      DataMember      =   "qryFornitori"
      DataSource      =   "deDistribuzioni"
      Height          =   315
      Left            =   3840
      TabIndex        =   2
      Top             =   2880
      Width           =   2175
      _ExtentX        =   3836
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "indFornitore"
      Text            =   " "
      Object.DataMember      =   "qryAnagIndFornitore"
   End
   Begin MSDataListLib.DataCombo dtcRagSociale 
      Bindings        =   "frmAnagraficaFornitori.frx":2F2C
      DataField       =   "ragSocFornitore"
      DataMember      =   "qryFornitori"
      DataSource      =   "deDistribuzioni"
      Height          =   315
      Left            =   3840
      TabIndex        =   1
      Top             =   2400
      Width           =   2175
      _ExtentX        =   3836
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "ragSocFornitore"
      Text            =   " "
      Object.DataMember      =   "qryAnagRagSocFornitori"
   End
   Begin VB.Label Label6 
      Caption         =   "CAP"
      Height          =   375
      Left            =   1560
      TabIndex        =   11
      Top             =   3840
      Width           =   2055
   End
   Begin VB.Label Label5 
      Caption         =   "E - MAIL"
      Height          =   255
      Left            =   1560
      TabIndex        =   10
      Top             =   4800
      Width           =   1935
   End
   Begin VB.Label Label4 
      Caption         =   "TELEFONO"
      Height          =   255
      Left            =   1560
      TabIndex        =   9
      Top             =   4320
      Width           =   1935
   End
   Begin VB.Label Label3 
      Caption         =   "CITTA"
      Height          =   255
      Left            =   1560
      TabIndex        =   8
      Top             =   3480
      Width           =   1935
   End
   Begin VB.Label Label2 
      Caption         =   "INDIRIZZO"
      Height          =   255
      Index           =   0
      Left            =   1560
      TabIndex        =   7
      Top             =   3000
      Width           =   2055
   End
   Begin VB.Label Label1 
      Caption         =   "RAGIONE SOCIALE"
      Height          =   255
      Left            =   1560
      TabIndex        =   0
      Top             =   2400
      Width           =   1935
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
         Caption         =   "Movimenti di carico"
         Index           =   5
         Shortcut        =   {F7}
      End
      Begin VB.Menu mnuFile 
         Caption         =   "Movimenti di scarico"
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
         Caption         =   "Merci"
         Index           =   3
         Shortcut        =   ^{F6}
      End
      Begin VB.Menu mnuAnagrafiche 
         Caption         =   "Movimenti di carico"
         Index           =   4
         Shortcut        =   ^{F5}
      End
      Begin VB.Menu mnuAnagrafiche 
         Caption         =   "Movimenti di scarico"
         Index           =   5
         Shortcut        =   ^{F7}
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
      Begin VB.Menu mnuFine 
         Caption         =   "Torna al menù principale"
         Index           =   1
         Shortcut        =   {F11}
      End
      Begin VB.Menu mnuFine 
         Caption         =   "Esci"
         Index           =   2
         Shortcut        =   {F12}
      End
   End
End
Attribute VB_Name = "frmAnagraficaFornitori"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'FIXIT: Utilizzare Option Explicit per impedire la creazione implicita di variabili di tipo Variant.     FixIT90210ae-R383-H1984
Private Sub dtcCitta_Change()
Dim sqlCitta As String
Dim citta As String

Dim sqlrec As New ADODB.Recordset
sqlCitta = "Select * from Fornitori where cittaFornitore = '" & dtcCitta.Text & "'"
sqlrec.Open sqlCitta, deDistribuzioni.cnDistribuzioni, adOpenDynamic, adLockOptimistic
If sqlrec.EOF = False Then

   dtcRagSociale.Text = sqlrec.Fields!ragSocFornitore
   dtcIndirizzo.Text = sqlrec.Fields!indFornitore
   dtcCitta.Text = sqlrec.Fields!cittaFornitore

   txtCap.Text = sqlrec.Fields!capFor
   txtTelefono.Text = sqlrec.Fields!telefonoFornitore
   txtEmail.Text = sqlrec.Fields!e_mailFornitore
Else
   dtcRagSociale.Text = ""
   dtcIndirizzo.Text = ""
   dtcCitta.Text = ""
   txtTelefono.Text = ""
   txtEmail.Text = ""
End If

sqlrec.Close
Set sqlrec = Nothing

End Sub
 

Private Sub dtcIndirizzo_Change()
Dim sqlIndirizzo As String
Dim sqlrec As New ADODB.Recordset

sqlIndirizzo = "Select * from Fornitori where indFornitore = '" & dtcIndirizzo.Text & "'"
sqlrec.Open sqlIndirizzo, deDistribuzioni.cnDistribuzioni, adOpenDynamic, adLockOptimistic
If sqlrec.EOF = False Then

   dtcRagSociale.Text = sqlrec.Fields!ragSocFornitore
   dtcIndirizzo.Text = sqlrec.Fields!indFornitore
   dtcCitta.Text = sqlrec.Fields!cittaFornitore
   txtCap.Text = sqlrec.Fields!capFor
   txtTelefono.Text = sqlrec.Fields!telefonoFornitore
   txtEmail.Text = sqlrec.Fields!e_mailFornitore
Else
   dtcRagSociale.Text = ""
   dtcIndirizzo.Text = ""
   dtcCitta.Text = ""
   txtTelefono.Text = ""
   txtEmail.Text = ""
End If

sqlrec.Close
Set sqlrec = Nothing
End Sub



Private Sub dtcRagSociale_Change()
Dim sqlragSoc As String
Dim sqlrec As New ADODB.Recordset

sqlragSoc = "Select * from Fornitori where ragSocFornitore = '" & dtcRagSociale.Text & "'"
sqlrec.Open sqlragSoc, deDistribuzioni.cnDistribuzioni, adOpenDynamic, adLockOptimistic
If sqlrec.EOF = False Then

   dtcIndirizzo.Text = sqlrec.Fields!indFornitore
   dtcCitta.Text = sqlrec.Fields!cittaFornitore
   txtCap.Text = sqlrec.Fields!capFor
   txtTelefono.Text = sqlrec.Fields!telefonoFornitore
   txtEmail.Text = sqlrec.Fields!e_mailFornitore
Else
   dtcRagSociale.Text = ""
   dtcIndirizzo.Text = ""
   dtcCitta.Text = ""
   txtTelefono.Text = ""
   txtEmail.Text = ""
End If
sqlrec.Close
Set sqlrec = Nothing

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
                        Load frmAnagraficaClienti
                             frmAnagraficaClienti.Show
                   Case Is = 2
                        Load frmAnagraficaDepositi
                             frmAnagraficaDepositi.Show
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

Private Sub mnuFine_Click(Index As Integer)
            Select Case Index
                   Case Is = 1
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
                   Case Is = 0
                        stampe.stampa_fornitori
                   Case Is = 2
                        stampe.stampa_Depositi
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
                   Case Is = 1
                        Load frmMerci
                             frmMerci.Show
                   Case Is = 2
                        Load frmMovimenti
                             frmMovimenti.Show
                             
                   Case Is = 3
                        Load frmFornitori
                             frmFornitori.Show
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
                        Load frmGestioneDistribuzione
                             frmGestioneDistribuzione.Show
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

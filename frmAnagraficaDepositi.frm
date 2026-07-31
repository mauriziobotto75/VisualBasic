VERSION 5.00
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form frmAnagraficaDepositi 
   Caption         =   "ANAGRAFICA DEPOSITI"
   ClientHeight    =   8190
   ClientLeft      =   165
   ClientTop       =   855
   ClientWidth     =   11880
   LinkTopic       =   "Form1"
   ScaleHeight     =   8190
   ScaleWidth      =   11880
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin MSDataListLib.DataCombo dtcInd 
      Bindings        =   "frmAnagraficaDepositi.frx":0000
      Height          =   315
      Left            =   3360
      TabIndex        =   1
      Top             =   2760
      Width           =   2895
      _ExtentX        =   5106
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "indDeposito"
      Text            =   " "
      Object.DataMember      =   "qryDepositi"
   End
   Begin VB.TextBox txtMerce 
      DataField       =   " "
      DataMember      =   " "
      DataSource      =   " "
      Height          =   285
      Left            =   3360
      MaxLength       =   30
      TabIndex        =   5
      Top             =   4680
      Width           =   2895
   End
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
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   1
         Left            =   960
         Picture         =   "frmAnagraficaDepositi.frx":001E
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label9 
         BackColor       =   &H80000011&
         Caption         =   "F3 - Depositi"
         Height          =   255
         Left            =   960
         TabIndex        =   23
         Top             =   600
         Width           =   975
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   2
         Left            =   1920
         Picture         =   "frmAnagraficaDepositi.frx":0460
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label11 
         BackColor       =   &H80000011&
         Caption         =   "F4 - Fornitori"
         Height          =   375
         Left            =   1920
         TabIndex        =   22
         Top             =   600
         Width           =   975
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   3
         Left            =   3000
         Picture         =   "frmAnagraficaDepositi.frx":08A2
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label17 
         BackColor       =   &H80000011&
         Caption         =   "F6 - Merci"
         Height          =   255
         Left            =   2880
         TabIndex        =   21
         Top             =   600
         Width           =   735
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   4
         Left            =   4800
         Picture         =   "frmAnagraficaDepositi.frx":0CE4
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label19 
         BackColor       =   &H80000011&
         Caption         =   "F7 - Carico "
         Height          =   375
         Left            =   4680
         TabIndex        =   20
         Top             =   600
         Width           =   855
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   5
         Left            =   5640
         Picture         =   "frmAnagraficaDepositi.frx":1126
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label20 
         BackColor       =   &H80000011&
         Caption         =   "F5 - Scarico "
         Height          =   375
         Left            =   3720
         TabIndex        =   19
         Top             =   600
         Width           =   975
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   6
         Left            =   6840
         Picture         =   "frmAnagraficaDepositi.frx":1568
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label21 
         BackColor       =   &H80000011&
         Caption         =   "F9 - Trasporto"
         Height          =   375
         Left            =   6840
         TabIndex        =   18
         Top             =   600
         Width           =   1095
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   7
         Left            =   8040
         Picture         =   "frmAnagraficaDepositi.frx":19AA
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
         Index           =   8
         Left            =   9360
         Picture         =   "frmAnagraficaDepositi.frx":1DEC
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label30 
         BackColor       =   &H80000011&
         Caption         =   "CTRL+G Controllo Giacenze"
         Height          =   375
         Left            =   9240
         TabIndex        =   16
         Top             =   600
         Width           =   1455
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   9
         Left            =   10920
         Picture         =   "frmAnagraficaDepositi.frx":222E
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label31 
         BackColor       =   &H80000011&
         Caption         =   "F11 - Torna al menù principale"
         Height          =   375
         Left            =   10680
         TabIndex        =   15
         Top             =   600
         Width           =   1215
      End
      Begin VB.Label Label8 
         BackColor       =   &H80000011&
         Caption         =   "F2 - Clienti"
         Height          =   255
         Left            =   120
         TabIndex        =   14
         Top             =   600
         Width           =   975
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   0
         Left            =   120
         Picture         =   "frmAnagraficaDepositi.frx":2670
         Top             =   120
         Width           =   480
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   10
         Left            =   3840
         Picture         =   "frmAnagraficaDepositi.frx":2AB2
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label7 
         BackColor       =   &H80000011&
         Caption         =   "F8 - Personale"
         Height          =   375
         Left            =   5520
         TabIndex        =   13
         Top             =   600
         Width           =   1335
      End
   End
   Begin MSDataListLib.DataCombo dtcGiacenza 
      Bindings        =   "frmAnagraficaDepositi.frx":2EF4
      DataField       =   "giacenza"
      DataMember      =   "qryDepositi"
      DataSource      =   "deDistribuzioni"
      Height          =   315
      Left            =   3360
      TabIndex        =   6
      Top             =   5160
      Width           =   2895
      _ExtentX        =   5106
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "giacenza"
      Text            =   " "
      Object.DataMember      =   "qryAnagGiacenza"
   End
   Begin MSDataListLib.DataCombo dtcGiacMin 
      Bindings        =   "frmAnagraficaDepositi.frx":2F24
      DataField       =   "giacMin"
      DataMember      =   "qryDepositi"
      DataSource      =   "deDistribuzioni"
      Height          =   315
      Left            =   3360
      TabIndex        =   4
      Top             =   4200
      Width           =   2895
      _ExtentX        =   5106
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "giacMin"
      Text            =   " "
      Object.DataMember      =   "qryAnagGiacMin"
   End
   Begin MSDataListLib.DataCombo dtcTelefono 
      Bindings        =   "frmAnagraficaDepositi.frx":2F4E
      DataField       =   "telefono"
      DataMember      =   "qryDepositi"
      DataSource      =   "deDistribuzioni"
      Height          =   315
      Left            =   3360
      TabIndex        =   3
      Top             =   3720
      Width           =   2895
      _ExtentX        =   5106
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "telefono"
      Text            =   " "
      Object.DataMember      =   "qryAnagTelDeposito"
   End
   Begin MSDataListLib.DataCombo dtcCitta 
      Bindings        =   "frmAnagraficaDepositi.frx":2F78
      DataField       =   "citta"
      DataMember      =   "qryDepositi"
      DataSource      =   "deDistribuzioni"
      Height          =   315
      Left            =   3360
      TabIndex        =   2
      Top             =   3240
      Width           =   2895
      _ExtentX        =   5106
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "citta"
      Text            =   " "
      Object.DataMember      =   "qryAnagCittaDepositi"
   End
   Begin VB.Label Label6 
      Caption         =   "GIACENZA"
      Height          =   255
      Left            =   1680
      TabIndex        =   11
      Top             =   5160
      Width           =   1575
   End
   Begin VB.Label Label5 
      Caption         =   "MERCE"
      Height          =   375
      Left            =   1680
      TabIndex        =   10
      Top             =   4680
      Width           =   1575
   End
   Begin VB.Label Label4 
      Caption         =   "GIACENZA MINIMA"
      Height          =   375
      Left            =   1680
      TabIndex        =   9
      Top             =   4200
      Width           =   1575
   End
   Begin VB.Label Label3 
      Caption         =   "TELEFONO"
      Height          =   375
      Left            =   1680
      TabIndex        =   8
      Top             =   3720
      Width           =   1575
   End
   Begin VB.Label Label2 
      Caption         =   "CITTA"
      Height          =   375
      Index           =   0
      Left            =   1680
      TabIndex        =   7
      Top             =   3240
      Width           =   1575
   End
   Begin VB.Label Label1 
      Caption         =   "INDIRIZZO"
      Height          =   375
      Left            =   1680
      TabIndex        =   0
      Top             =   2760
      Width           =   1455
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
         Caption         =   "Movimenti di Carico"
         Index           =   5
         Shortcut        =   +{F7}
      End
      Begin VB.Menu mnuStampe 
         Caption         =   "Movimenti di Scarico"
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
Attribute VB_Name = "frmAnagraficaDepositi"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'FIXIT: Utilizzare Option Explicit per impedire la creazione implicita di variabili di tipo Variant.     FixIT90210ae-R383-H1984
Private Sub dtcCitta_Change()
Dim sqlCitta As String
Dim sqlrecCitta As New ADODB.Recordset
 
sqlCitta = "Select * from Depositi where citta = '" & dtcCitta.Text & "'"
Set sqlrecCitta = New ADODB.Recordset

sqlrecCitta.Open sqlCitta, deDistribuzioni.cnDistribuzioni, adOpenDynamic, adLockOptimistic
dtcInd.Text = sqlrecCitta.Fields!indDeposito
dtcCitta.Text = sqlrecCitta.Fields!citta
dtcTelefono.Text = sqlrecCitta.Fields!telefono
dtcGiacMin.Text = sqlrecCitta.Fields!giacMin
txtMerce.Text = sqlrecCitta.Fields!merce
dtcGiacenza.Text = sqlrecCitta.Fields!giacenza

sqlrecCitta.Close
Set sqlrecCitta = Nothing
End Sub

Private Sub dtcGiacenza_Change()
Dim sqlGiacenza As String
Dim sqlrecGiacenza As New ADODB.Recordset
Set sqlrecGiacenza = New ADODB.Recordset
sqlGiacenza = "Select * from Depositi where giacenza = " & Val(dtcGiacenza.Text)
 

   sqlrecGiacenza.Open sqlGiacenza, deDistribuzioni.cnDistribuzioni, adOpenDynamic, adLockOptimistic
   sqlrecGiacenza.MoveFirst
       dtcInd.Text = sqlrecGiacenza.Fields!indDeposito
       dtcCitta.Text = sqlrecGiacenza.Fields!citta
       dtcTelefono.Text = sqlrecGiacenza.Fields!telefono
       dtcGiacMin.Text = sqlrecGiacenza.Fields!giacMin
       txtMerce.Text = sqlrecGiacenza.Fields!merce
 
 

   
   
sqlrecGiacenza.Clone
Set sqlrecGiacenza = Nothing
End Sub


Private Sub dtcGiacMin_Change()
Dim sqlGiacMin As String
Dim sqlrecGiacMin As New ADODB.Recordset
sqlGiacMin = "Select * from Depositi where giacMin = " & Val(dtcGiacMin.Text)

sqlrecGiacMin.Open sqlGiacMin, deDistribuzioni.cnDistribuzioni, adOpenDynamic, adLockOptimistic
dtcInd.Text = sqlrecGiacMin.Fields!indDeposito
dtcCitta.Text = sqlrecGiacMin.Fields!citta
dtcTelefono.Text = sqlrecGiacMin.Fields!telefono
dtcGiacMin.Text = sqlrecGiacMin.Fields!giacMin
txtMerce.Text = sqlrecGiacMin.Fields!merce
dtcGiacenza.Text = sqlrecGiacMin.Fields!giacenza
sqlrecGiacMin.Clone
Set sqlrecGiacMin = Nothing
  
End Sub

Private Sub dtcIndirizzo_Change()

Dim sqlIndirizzo As String
Dim sqlrecIndirizzo As New ADODB.Recordset

sqlIndirizzo = "Select * from Depositi where indDeposito = '" & dtcIndirizzo.Text & "'"
sqlrecIndirizzo.Open sqlIndirizzo, deDistribuzioni.cnDistribuzioni, adOpenDynamic, adLockOptimistic
dtcInd.Text = sqlrecIndirizzo.Fields!indDeposito
dtcCitta.Text = sqlrecIndirizzo.Fields!citta
dtcTelefono.Text = sqlrecIndirizzo.Fields!telefono
dtcGiacMin.Text = sqlrecIndirizzo.Fields!giacMin
txtMerce.Text = sqlrecIndirizzo.Fields!merce
dtcGiacenza.Text = sqlrecIndirizzo.Fields!giacenza

sqlrecIndirizzo.Close
Set sqlrecIndirizzo = Nothing
End Sub


 

 

Private Sub dtcInd_Change()
Dim sqlInd As String
Dim sqlrecInd As New ADODB.Recordset
Set sqlrecInd = New ADODB.Recordset
sqlInd = "Select * from Depositi where indDeposito = '" & dtcInd.Text & "'"
sqlrecInd.Open sqlInd, deDistribuzioni.cnDistribuzioni.ConnectionString, adOpenDynamic, adLockOptimistic
dtcCitta.Text = sqlrecInd.Fields!citta
dtcTelefono.Text = sqlrecInd.Fields!telefono
dtcGiacMin.Text = sqlrecInd.Fields!giacMin
txtMerce.Text = sqlrecInd.Fields!merce
dtcGiacenza.Text = sqlrecInd.Fields!giacenza
sqlrecInd.Close
Set sqlrecInd = Nothing

End Sub

Private Sub dtcTelefono_Change()
Dim sqltelefono As String
Dim sqlrecTelefono As New ADODB.Recordset
sqltelefono = "Select * from Depositi where telefono = '" & dtcTelefono.Text & "'"
sqlrecTelefono.Open sqltelefono, deDistribuzioni.cnDistribuzioni, adOpenDynamic, adLockOptimistic
dtcCitta.Text = sqlrecTelefono.Fields!citta
dtcTelefono.Text = sqlrecTelefono.Fields!telefono
dtcGiacMin.Text = sqlrecTelefono.Fields!giacMin
txtMerce.Text = sqlrecTelefono.Fields!merce
dtcGiacenza.Text = sqlrecTelefono.Fields!giacenza
dtcInd.Text = sqlrecTelefono.Fields!indDeposito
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
                   Case Is = 10
                   Dim frmMovScarico As frmMovScarico
                   Set frmMovScarico = New frmMovScarico
                       frmMovScarico.Show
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
                       
                        
            
            
            
            
            
            End Select
            
End Sub

Private Sub mnuAnagrafiche_Click(Index As Integer)
            Select Case Index
                   Case Is = 1
                        Load frmAnagraficaClienti
                             frmAnagraficaClienti.Show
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
                        Dim frmPrincipale As frmPrincipale
                        Set frmPrincipale = New frmPrincipale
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

VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmAnagraficaMovimenti 
   Caption         =   "ANAGRAFICA MOVIMENTI DI CARICO"
   ClientHeight    =   8190
   ClientLeft      =   165
   ClientTop       =   855
   ClientWidth     =   11880
   LinkTopic       =   "Form1"
   ScaleHeight     =   8190
   ScaleWidth      =   11880
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdUltimo 
      Caption         =   " "
      Height          =   855
      Left            =   7680
      Picture         =   "frmAnagraficaMovimenti.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   16
      Top             =   6600
      Width           =   1695
   End
   Begin VB.CommandButton cmdSuccessivo 
      Caption         =   " "
      Height          =   855
      Left            =   5880
      Picture         =   "frmAnagraficaMovimenti.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   15
      Top             =   6600
      Width           =   1695
   End
   Begin VB.CommandButton cmdPrecedente 
      Caption         =   " "
      Height          =   855
      Left            =   3960
      Picture         =   "frmAnagraficaMovimenti.frx":0884
      Style           =   1  'Graphical
      TabIndex        =   14
      Top             =   6600
      Width           =   1695
   End
   Begin VB.CommandButton cmdPrimo 
      Caption         =   " "
      Height          =   855
      Left            =   2040
      Picture         =   "frmAnagraficaMovimenti.frx":0CC6
      Style           =   1  'Graphical
      TabIndex        =   13
      Top             =   6600
      Width           =   1695
   End
   Begin MSDataGridLib.DataGrid dgrAnagCarico 
      Bindings        =   "frmAnagraficaMovimenti.frx":1108
      Height          =   2415
      Left            =   2040
      TabIndex        =   12
      Top             =   2160
      Width           =   7935
      _ExtentX        =   13996
      _ExtentY        =   4260
      _Version        =   393216
      HeadLines       =   1
      RowHeight       =   15
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      DataMember      =   "qryAnagraficaCarico"
      ColumnCount     =   3
      BeginProperty Column00 
         DataField       =   "ora"
         Caption         =   "ORA CARICO"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1040
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   "dataMovimento"
         Caption         =   "DATA MOVIMENTO"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1040
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column02 
         DataField       =   "quant_carico"
         Caption         =   "QUANTITA'  CARICO"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1040
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
            ColumnWidth     =   1739,906
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   1739,906
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   2835,213
         EndProperty
      EndProperty
   End
   Begin VB.PictureBox pic_testata 
      BackColor       =   &H80000011&
      Height          =   1095
      Index           =   0
      Left            =   0
      ScaleHeight     =   1035
      ScaleWidth      =   11955
      TabIndex        =   0
      Top             =   0
      Width           =   12015
      Begin VB.PictureBox Picture1 
         Height          =   15
         Left            =   0
         ScaleHeight     =   15
         ScaleWidth      =   975
         TabIndex        =   1
         Top             =   1080
         Width           =   975
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   9
         Left            =   10680
         Picture         =   "frmAnagraficaMovimenti.frx":1126
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label31 
         BackColor       =   &H80000011&
         Caption         =   "F11 - Torna al menù principale"
         Height          =   375
         Left            =   10680
         TabIndex        =   17
         Top             =   600
         Width           =   1215
      End
      Begin VB.Label Label7 
         BackColor       =   &H80000011&
         Caption         =   "F8 - Personale"
         Height          =   375
         Left            =   5640
         TabIndex        =   11
         Top             =   600
         Width           =   1095
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   10
         Left            =   3840
         Picture         =   "frmAnagraficaMovimenti.frx":1568
         Top             =   120
         Width           =   480
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   0
         Left            =   120
         Picture         =   "frmAnagraficaMovimenti.frx":19AA
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label6 
         BackColor       =   &H80000011&
         Caption         =   "F2 - Clienti"
         Height          =   255
         Left            =   120
         TabIndex        =   10
         Top             =   600
         Width           =   975
      End
      Begin VB.Label Label30 
         BackColor       =   &H80000011&
         Caption         =   "CTRL+G Controllo Giacenze"
         Height          =   375
         Left            =   9240
         TabIndex        =   9
         Top             =   600
         Width           =   1455
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   8
         Left            =   9360
         Picture         =   "frmAnagraficaMovimenti.frx":1DEC
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label29 
         BackColor       =   &H80000011&
         Caption         =   "CTRL+S Elenco Stampe"
         Height          =   495
         Left            =   8040
         TabIndex        =   8
         Top             =   600
         Width           =   1095
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   7
         Left            =   8040
         Picture         =   "frmAnagraficaMovimenti.frx":222E
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label21 
         BackColor       =   &H80000011&
         Caption         =   "F9 - Trasporto"
         Height          =   375
         Left            =   6840
         TabIndex        =   7
         Top             =   600
         Width           =   1095
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   6
         Left            =   6840
         Picture         =   "frmAnagraficaMovimenti.frx":2670
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label20 
         BackColor       =   &H80000011&
         Caption         =   "F5 - Scarico "
         Height          =   375
         Left            =   3840
         TabIndex        =   6
         Top             =   600
         Width           =   855
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   5
         Left            =   5640
         Picture         =   "frmAnagraficaMovimenti.frx":2AB2
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label19 
         BackColor       =   &H80000011&
         Caption         =   "F7 - Carico "
         Height          =   375
         Left            =   4800
         TabIndex        =   5
         Top             =   600
         Width           =   855
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   4
         Left            =   4800
         Picture         =   "frmAnagraficaMovimenti.frx":2EF4
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label17 
         BackColor       =   &H80000011&
         Caption         =   "F6 - Merci"
         Height          =   255
         Left            =   3000
         TabIndex        =   4
         Top             =   600
         Width           =   855
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   3
         Left            =   3000
         Picture         =   "frmAnagraficaMovimenti.frx":3336
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label11 
         BackColor       =   &H80000011&
         Caption         =   "F4 - Fornitori"
         Height          =   375
         Left            =   2040
         TabIndex        =   3
         Top             =   600
         Width           =   975
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   2
         Left            =   2040
         Picture         =   "frmAnagraficaMovimenti.frx":3778
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label8 
         BackColor       =   &H80000011&
         Caption         =   "F3 - Depositi"
         Height          =   255
         Left            =   1080
         TabIndex        =   2
         Top             =   600
         Width           =   975
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   1
         Left            =   1080
         Picture         =   "frmAnagraficaMovimenti.frx":3BBA
         Top             =   120
         Width           =   480
      End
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
         Shortcut        =   {F5}
      End
      Begin VB.Menu mnuFile 
         Caption         =   "Movimenti di scarico"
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
      Index           =   1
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
         Caption         =   "Merci"
         Index           =   4
         Shortcut        =   ^{F6}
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
         Shortcut        =   +{F5}
      End
      Begin VB.Menu mnuStampe 
         Caption         =   "Movimenti di scarico"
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
Attribute VB_Name = "frmAnagraficaMovimenti"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'FIXIT: Utilizzare Option Explicit per impedire la creazione implicita di variabili di tipo Variant.     FixIT90210ae-R383-H1984
Private Sub dtcCarico_Change()
Dim sqlcarico As String
Dim sqlreccarico As New ADODB.Recordset
sqlcarico = "Select * from movCarico where quant_carico = " & dtcCarico.Text
sqlreccarico.Open sqlcarico, deDistribuzioni.cnDistribuzioni.ConnectionString, adOpenDynamic, adLockReadOnly
dtcCarico.Text = sqlreccarico.Fields!quant_carico
 
dtcDataMovimento.Text = sqlreccarico.Fields!dataMovimento
txtOraCarico.Text = sqlreccarico.Fields!ora
sqlreccarico.Close
Set sqlreccarico = Nothing

End Sub


Private Sub dtcDataMovimento_Change()
Dim sqlDataMovimento As String
Dim sqlrecdataMovimento As New ADODB.Recordset
sqlDataMovimento = "Select * from movCarico where dataMovimento = '" & dtcDataMovimento.Text & "'"

sqlrecdataMovimento.Open sqlDataMovimento, deDistribuzioni.cnDistribuzioni.ConnectionString, adOpenDynamic, adLockReadOnly
sqlrecdataMovimento.MoveFirst
dtcCarico.Text = sqlrecdataMovimento.Fields!quant_carico
 
txtOraCarico.Text = sqlrecdataMovimento.Fields!ora
sqlrecdataMovimento.Close
Set sqlrecdataMovimento = Nothing

End Sub


Private Sub dtcScarico_Change()
Dim sqlScarico As String
Dim sqlrecScarico As New ADODB.Recordset
sqlScarico = "Select * from movScarico where quant_scarico = " & dtcScarico.Text
sqlrecScarico.Open sqlScarico, deDistribuzioni.cnDistribuzioni.ConnectionString, adOpenDynamic, adLockReadOnly

dtcDataMovimento.Text = sqlrecScarico.Fields!dataMovimento
dtcOraCarico.Text = sqlrecScarico.Fields!ora
sqlrecScarico.Close
Set sqlrecScarico = Nothing
End Sub
Private Sub cmdPrecedente_Click()
deDistribuzioni.rsqryAnagraficaCarico.MovePrevious
If deDistribuzioni.rsqryAnagraficaCarico.BOF Then
   deDistribuzioni.rsqryAnagraficaCarico.MoveNext
End If

End Sub

Private Sub cmdPrimo_Click()
deDistribuzioni.rsqryAnagraficaCarico.MoveFirst

End Sub

Private Sub cmdSuccessivo_Click()
deDistribuzioni.rsqryAnagraficaCarico.MoveNext
If deDistribuzioni.rsqryAnagraficaCarico.EOF Then
   deDistribuzioni.rsqryAnagraficaCarico.MovePrevious
End If

End Sub

Private Sub cmdUltimo_Click()
deDistribuzioni.rsqryAnagraficaCarico.MoveLast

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
                        Load frmAnagraficaFornitori
                             frmAnagraficaFornitori.Show
                   Case Is = 4
                        Load frmAnagraficaMerci
                             frmAnagraficaMerci.Show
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
                        Dim frmMovimentiCarico As frmMovimentiCarico
                        Set frmMovimentiCarico = New frmMovimentiCarico
                            frmMovimentiCarico.Show
                   Case Is = 6
                        Dim frmMovScarico As frmMovScarico
                        Set frmMovScarico = New frmMovScarico
                            frmMovScarico.Show
                            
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


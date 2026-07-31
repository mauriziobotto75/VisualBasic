VERSION 5.00
Begin VB.Form FrmElencoStampe 
   Caption         =   "VIDEATA DI GESTIONE DELLE STAMPE"
   ClientHeight    =   8190
   ClientLeft      =   165
   ClientTop       =   855
   ClientWidth     =   11880
   ScaleHeight     =   8190
   ScaleWidth      =   11880
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox pic_testata 
      BackColor       =   &H80000011&
      Height          =   1455
      Index           =   1
      Left            =   0
      ScaleHeight     =   1395
      ScaleWidth      =   11835
      TabIndex        =   0
      Top             =   0
      Width           =   11895
      Begin VB.Label Label8 
         BackColor       =   &H80000011&
         Caption         =   "MAIUSC + F2 Stampa Clienti"
         Height          =   615
         Left            =   5400
         TabIndex        =   8
         Top             =   720
         Width           =   975
      End
      Begin VB.Image img_stampa 
         Height          =   480
         Index           =   7
         Left            =   5520
         Picture         =   "FrmElencoStampe.frx":0000
         Top             =   240
         Width           =   480
      End
      Begin VB.Label Label7 
         BackColor       =   &H80000011&
         Caption         =   "F11 - Torna al menù principale"
         Height          =   495
         Left            =   10200
         TabIndex        =   7
         Top             =   720
         Width           =   1455
      End
      Begin VB.Image img_stampa 
         Height          =   480
         Index           =   6
         Left            =   10200
         Picture         =   "FrmElencoStampe.frx":0442
         Top             =   240
         Width           =   480
      End
      Begin VB.Image img_stampa 
         Height          =   480
         Index           =   0
         Left            =   360
         Picture         =   "FrmElencoStampe.frx":0884
         Top             =   240
         Width           =   480
      End
      Begin VB.Label Label6 
         BackColor       =   &H80000011&
         Caption         =   "MAIUSC + F3 Stampa Deposiiti"
         Height          =   615
         Left            =   360
         TabIndex        =   6
         Top             =   720
         Width           =   975
      End
      Begin VB.Image img_stampa 
         Height          =   480
         Index           =   1
         Left            =   1560
         Picture         =   "FrmElencoStampe.frx":0CC6
         Top             =   240
         Width           =   480
      End
      Begin VB.Label Label5 
         BackColor       =   &H80000011&
         Caption         =   "MAIUSC + F4 Stampa Fornitori"
         Height          =   615
         Left            =   1680
         TabIndex        =   5
         Top             =   720
         Width           =   975
      End
      Begin VB.Image img_stampa 
         Height          =   480
         Index           =   2
         Left            =   3120
         Picture         =   "FrmElencoStampe.frx":1108
         Top             =   240
         Width           =   480
      End
      Begin VB.Label Label4 
         BackColor       =   &H80000011&
         Caption         =   "MAIUSC + F5 Stampa Merci"
         Height          =   615
         Left            =   3120
         TabIndex        =   4
         Top             =   720
         Width           =   855
      End
      Begin VB.Image img_stampa 
         Height          =   480
         Index           =   3
         Left            =   4320
         Picture         =   "FrmElencoStampe.frx":154A
         Top             =   240
         Width           =   480
      End
      Begin VB.Label Label3 
         BackColor       =   &H80000011&
         Caption         =   "MAIUSC + F7 Stampa Movimenti"
         Height          =   615
         Left            =   4320
         TabIndex        =   3
         Top             =   720
         Width           =   855
      End
      Begin VB.Image img_stampa 
         Height          =   480
         Index           =   4
         Left            =   6960
         Picture         =   "FrmElencoStampe.frx":198C
         Top             =   240
         Width           =   480
      End
      Begin VB.Label Label2 
         BackColor       =   &H80000011&
         Caption         =   "MAIUSC + F8 Stampa Personale"
         Height          =   735
         Left            =   6960
         TabIndex        =   2
         Top             =   720
         Width           =   855
      End
      Begin VB.Image img_stampa 
         Height          =   480
         Index           =   5
         Left            =   8520
         Picture         =   "FrmElencoStampe.frx":1DCE
         Top             =   240
         Width           =   480
      End
      Begin VB.Label Label1 
         BackColor       =   &H80000011&
         Caption         =   "MAIUSC + F9 Stampa Trasporto "
         Height          =   615
         Left            =   8640
         TabIndex        =   1
         Top             =   720
         Width           =   1095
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
         Shortcut        =   ^{F4}
      End
      Begin VB.Menu mnuAnagrafiche 
         Caption         =   "Merci"
         Index           =   4
         Shortcut        =   ^{F6}
      End
      Begin VB.Menu mnuAnagrafiche 
         Caption         =   "Movimenti di carico"
         Index           =   5
         Shortcut        =   ^{F5}
      End
      Begin VB.Menu mnuAnagrafiche 
         Caption         =   "Movimenti di scarico"
         Index           =   6
         Shortcut        =   ^{F7}
      End
      Begin VB.Menu mnuAnagrafiche 
         Caption         =   "Personale"
         Index           =   7
         Shortcut        =   ^{F8}
      End
      Begin VB.Menu mnuAnagrafiche 
         Caption         =   "Trasporto"
         Index           =   8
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
      Begin VB.Menu mnuStampe 
         Caption         =   "Elenco Stampe"
         Index           =   9
         Shortcut        =   ^S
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
Attribute VB_Name = "FrmElencoStampe"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'FIXIT: Utilizzare Option Explicit per impedire la creazione implicita di variabili di tipo Variant.     FixIT90210ae-R383-H1984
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
                   Case Is = 6
                        Unload Me
                        Dim frmPrincipale As frmPrincipale
                        Set frmPrincipale = New frmPrincipale
                            frmPrincipale.Show
                   Case Is = 7
                        stampe.stampa_Clienti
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
                        Load frmAnagraficaMovimenti
                             frmAnagraficaMovimenti.Show
                   Case Is = 6
                        Load frmAnagraficaMovimentiScarico
                             frmAnagraficaMovimentiScarico.Show
                             
                   Case Is = 7
                        Load frmAnagraficaPersonale
                             frmAnagraficaPersonale.Show
                   Case Is = 8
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
                   Case Is = 6
                        Load frmMovScarico
                             frmMovScarico.Show
                   Case Is = 4
                        Load frmMerci
                             frmMerci.Show
                   Case Is = 5
                        Load frmMovimentiCarico
                             frmMovimentiCarico.Show
                             
                   Case Is = 7
                        Load frmPersonale
                             frmPersonale.Show
                   Case Is = 8
                        Load frmTrasporto
                             frmTrasporto.Show
                   Case Is = 9
                        Load frmControlloGiacenze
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
                        Call stampe.stampa_Clienti
                   Case Is = 2
                        Call stampe.stampa_Depositi
                   Case Is = 3
                        Call stampe.stampa_fornitori
                   Case Is = 4
                        Call stampe.stampa_merci
                   Case Is = 5
                        stampe.stampa_movimenti_carico
                   Case Is = 6
                        stampe.stampa_movimenti_scarico
                   Case Is = 7
                        Call stampe.stampa_personale
                   Case Is = 8
                        Call stampe.stampa_trasporto
                   Case Is = 9
                        Dim frmElencoStampe As frmElencoStampe
                        Set frmElencoStampe = New frmElencoStampe
                            frmElencoStampe.Show
                            
            End Select
            
End Sub




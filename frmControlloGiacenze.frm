VERSION 5.00
Begin VB.Form frmControlloGiacenze 
   Caption         =   "CONTROLLO GIACENZE"
   ClientHeight    =   8190
   ClientLeft      =   165
   ClientTop       =   855
   ClientWidth     =   11880
   ForeColor       =   &H80000000&
   LinkTopic       =   "Form1"
   ScaleHeight     =   8190
   ScaleWidth      =   11880
   StartUpPosition =   3  'Windows Default
   Begin VB.ListBox lstGiacenze 
      Height          =   5130
      Left            =   0
      TabIndex        =   13
      Top             =   2160
      Width           =   11895
   End
   Begin VB.PictureBox pic_testata 
      BackColor       =   &H80000011&
      Height          =   1095
      Index           =   0
      Left            =   0
      ScaleHeight     =   1035
      ScaleWidth      =   11955
      TabIndex        =   1
      Top             =   0
      Width           =   12015
      Begin VB.PictureBox Picture1 
         Height          =   15
         Left            =   0
         ScaleHeight     =   15
         ScaleWidth      =   975
         TabIndex        =   2
         Top             =   1080
         Width           =   975
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   1
         Left            =   1080
         Picture         =   "frmControlloGiacenze.frx":0000
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label8 
         BackColor       =   &H80000011&
         Caption         =   "F3 - Depositi"
         Height          =   255
         Left            =   1080
         TabIndex        =   12
         Top             =   600
         Width           =   975
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   2
         Left            =   2040
         Picture         =   "frmControlloGiacenze.frx":0442
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label11 
         BackColor       =   &H80000011&
         Caption         =   "F4 - Fornitori"
         Height          =   375
         Left            =   2040
         TabIndex        =   11
         Top             =   600
         Width           =   975
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   3
         Left            =   3120
         Picture         =   "frmControlloGiacenze.frx":0884
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label17 
         BackColor       =   &H80000011&
         Caption         =   "F6 - Merci"
         Height          =   255
         Left            =   3000
         TabIndex        =   10
         Top             =   600
         Width           =   975
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   4
         Left            =   5040
         Picture         =   "frmControlloGiacenze.frx":0CC6
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label19 
         BackColor       =   &H80000011&
         Caption         =   "F7 - Carico "
         Height          =   375
         Left            =   5040
         TabIndex        =   9
         Top             =   600
         Width           =   1095
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   5
         Left            =   6240
         Picture         =   "frmControlloGiacenze.frx":1108
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label20 
         BackColor       =   &H80000011&
         Caption         =   "F5 - Scarico "
         Height          =   375
         Left            =   3960
         TabIndex        =   8
         Top             =   600
         Width           =   855
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   6
         Left            =   7560
         Picture         =   "frmControlloGiacenze.frx":154A
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label21 
         BackColor       =   &H80000011&
         Caption         =   "F9 - Trasporto"
         Height          =   375
         Left            =   7560
         TabIndex        =   7
         Top             =   600
         Width           =   1095
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   7
         Left            =   8880
         Picture         =   "frmControlloGiacenze.frx":198C
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label29 
         BackColor       =   &H80000011&
         Caption         =   "CTRL+P Elenco Stampe"
         Height          =   495
         Left            =   9000
         TabIndex        =   6
         Top             =   600
         Width           =   1095
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   9
         Left            =   10920
         Picture         =   "frmControlloGiacenze.frx":1DCE
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label31 
         BackColor       =   &H80000011&
         Caption         =   "F11 - Torna al menù principale"
         Height          =   375
         Left            =   10680
         TabIndex        =   5
         Top             =   600
         Width           =   1215
      End
      Begin VB.Label Label6 
         BackColor       =   &H80000011&
         Caption         =   "F2 - Clienti"
         Height          =   255
         Left            =   120
         TabIndex        =   4
         Top             =   600
         Width           =   975
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   0
         Left            =   120
         Picture         =   "frmControlloGiacenze.frx":2210
         Top             =   120
         Width           =   480
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   10
         Left            =   3960
         Picture         =   "frmControlloGiacenze.frx":2652
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label7 
         BackColor       =   &H80000011&
         Caption         =   "F8 - Personale"
         Height          =   375
         Left            =   6240
         TabIndex        =   3
         Top             =   600
         Width           =   975
      End
   End
   Begin VB.Label Label1 
      Caption         =   "ELENCO GIACENZE INFERIORI ALLA SCORTA MINIMA"
      Height          =   495
      Left            =   3720
      TabIndex        =   0
      Top             =   1440
      Width           =   4455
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
Attribute VB_Name = "frmControlloGiacenze"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'FIXIT: Utilizzare Option Explicit per impedire la creazione implicita di variabili di tipo Variant.     FixIT90210ae-R383-H1984
'Private Declare Function sendMessage Lib "user 32" Alias "SendMessageA" (ByVal hWnd As Integer, ByVal wMsg As Integer, ByVal wParam As Integer, lParam As Any) As Long
'Const LB_SETTABSTOPS = &H192
'Private Sub SetTabs(lst As ListBox)
'ReDim lngTabs(0 To 5) As Long
'Dim lngRtn As Double
'
'lngTabs(0) = 20
'lngTabs(1) = 20
'lngTabs(2) = 20
'lngTabs(3) = 20
'lngTabs(4) = 20
'lngTabs(5) = 20
'lngRtn = sendMessage(lst.hWnd, LB_SETTABSTOPS, 6, lngTabs(0))
'End Sub

 

'Private Sub cmdPrecedente_Click()
 



 
'deDistribuzioni.rsqryGiacMin.MovePrevious
'If deDistribuzioni.rsqryGiacMin.BOF Then
'   deDistribuzioni.rsqryGiacMin.MoveNext
'End If

'End Sub

'Private Sub cmdPrimo_Click()

 

 
'deDistribuzioni.rsqryGiacMin.MoveFirst

'End Sub

'Private Sub cmdSuccessivo_Click()
 

 
'deDistribuzioni.rsqryGiacMin.MoveNext
'If deDistribuzioni.rsqryGiacMin.EOF Then
'   deDistribuzioni.rsqryGiacMin.MovePrevious
'End If

'End Sub

'Private Sub cmdUltimo_Click()
 
'deDistribuzioni.rsqryGiacMin.MoveLast
'End Sub
'Private Sub dgrGiacenze_DblClick()
 
 
 '      frmDepositi.txtGiacenza.Text = deDistribuzioni.rsqryGiacMin.Fields!giacenza
  '     frmDepositi.txtGiacMin.Text = deDistribuzioni.rsqryGiacMin.Fields!giacMin
   '    frmDepositi.txtIndirizzo.Text = deDistribuzioni.rsqryGiacMin.Fields!indDeposito
     '  frmDepositi.txtMerce.Text = deDistribuzioni.rsqryGiacMin.Fields!merce
    '   frmDepositi.txtTelefono.Text = deDistribuzioni.rsqryGiacMin.Fields!telefono
      ' frmDepositi.dtcCitta.Text = deDistribuzioni.rsqryGiacMin.Fields!citta
       'frmDepositi.Show
'End Sub
Private Sub Form_Load()

 
 
Dim recGiacenze As New ADODB.Recordset
Dim sqlGiacenze As String
Dim stringa As String

sqlGiacenze = "Select * from depositi where giacenza < giacMin order by idDeposito asc"
Set recGiacenze = New ADODB.Recordset
recGiacenze.Open sqlGiacenze, deDistribuzioni.cnDistribuzioni.ConnectionString, adOpenDynamic, adLockOptimistic
Dim spazio As Integer
 

If recGiacenze.EOF = False Then
   recGiacenze.MoveFirst
End If
   Do While recGiacenze.EOF = False
            spazio = 50 - Len(recGiacenze.Fields!indDeposito)
'FIXIT: Sostituire la funzione "Left" con la funzione "Left$"                              FixIT90210ae-R9757-R1B8ZE
            stringa = stringa & Left(recGiacenze.Fields!indDeposito & Space(spazio), 40)
            
            
            
            
            
            
            spazio = 50 - Len(recGiacenze.Fields!citta)
'FIXIT: Sostituire la funzione "Left" con la funzione "Left$"                              FixIT90210ae-R9757-R1B8ZE
            stringa = stringa & Left(recGiacenze.Fields!citta & Space(spazio), 40)
            spazio = 50 - Len(recGiacenze.Fields!telefono)
'FIXIT: Sostituire la funzione "Left" con la funzione "Left$"                              FixIT90210ae-R9757-R1B8ZE
            stringa = stringa & Left(recGiacenze.Fields!telefono & Space(spazio), 40)
            If recGiacenze.Fields!giacMin < 100 Then
'FIXIT: Sostituire la funzione "Left" con la funzione "Left$"                              FixIT90210ae-R9757-R1B8ZE
               stringa = stringa & Left(recGiacenze.Fields!giacMin & Space(10), 40)
            Else
'FIXIT: Sostituire la funzione "Left" con la funzione "Left$"                              FixIT90210ae-R9757-R1B8ZE
               stringa = stringa & Left(recGiacenze.Fields!giacMin & Space(9), 40)
            End If
            spazio = 50 - Len(recGiacenze.Fields!merce)
'FIXIT: Sostituire la funzione "Left" con la funzione "Left$"                              FixIT90210ae-R9757-R1B8ZE
            stringa = stringa & Left(recGiacenze.Fields!merce & Space(spazio), 40)
            If recGiacenze.Fields!giacenza < 100 Then
'FIXIT: Sostituire la funzione "Left" con la funzione "Left$"                              FixIT90210ae-R9757-R1B8ZE
               stringa = stringa & Left(recGiacenze.Fields!giacenza & Space(10), 40)
            Else
'FIXIT: Sostituire la funzione "Left" con la funzione "Left$"                              FixIT90210ae-R9757-R1B8ZE
               stringa = stringa & Left(recGiacenze.Fields!giacenza & Space(9), 40)
            End If
            ' SetTabs lstGiacenze
            '  lstGiacenze.AddItem (recGiacenze.Fields!idDeposito & Chr$(9) & recGiacenze.Fields!indDeposito & Chr$(9) & recGiacenze.Fields!citta & Chr$(9) & recGiacenze.Fields!telefono & Chr$(9) & recGiacenze.Fields!giacMin & Chr$(9) & recGiacenze.Fields!giacenza)
            lstGiacenze.AddItem (stringa)
            stringa = " "
            spazio = 0
            recGiacenze.MoveNext
Loop
recGiacenze.Close
Set recGiacenze = Nothing
End Sub

'Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
'Dim risp As String
'risp = MsgBox("Sei sicuro di voler uscire?", vbYesNo + vbInformation, "Uscita")
'If risp = vbYes Then
'   Unload Me
'   Cancel = 0
'Else
'   Cancel = 1
'End If
'End Sub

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
                   Case Is = 4
                        Load frmMerci
                             frmMerci.Show
                   Case Is = 6
                        Load frmMovScarico
                             frmMovScarico.Show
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
                        Load frmPrincipale
                             frmPrincipale.Show
                   Case Is = 10
                        Load frmStampaBolle
                             frmStampaBolle.Show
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
                        Call stampe.stampa_movimenti_carico
                   Case Is = 6
                        Call stampe.stampa_movimenti_scarico
                        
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

Private Sub Pic_stampa_Click(Index As Integer)
            Select Case Index
                   Case Is = 1
                        stampe.stampa_Clienti
                   Case Is = 2
                        stampe.stampa_Depositi
                   Case Is = 3
                        stampe.stampa_fornitori
                   Case Is = 4
                        stampe.stampa_merci
              '     Case Is = 5
              '          stampe.stampa_movimenti
                   Case Is = 6
                        stampe.stampa_trasporto
            End Select
            
End Sub

Private Sub Pic_testata_Click(Index As Integer)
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
                        Load frmPersonale
                             frmPersonale.Show
                   Case Is = 7
                        Load frmTrasporto
                             frmTrasporto.Show
                   Case Is = 8
                        Load frmPrincipale
                             frmPrincipale.Show
                   Case Is = 9
                        Load frmElencoStampe
                             frmElencoStampe.Show
                   Case Is = 10
                        Unload Me
                        End
              End Select
            
End Sub

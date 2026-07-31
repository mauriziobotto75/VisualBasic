VERSION 5.00
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form frmClienti 
   Caption         =   "GESTIONE CLIENTI"
   ClientHeight    =   8190
   ClientLeft      =   165
   ClientTop       =   855
   ClientWidth     =   11880
   LinkTopic       =   "Form1"
   ScaleHeight     =   8190
   ScaleWidth      =   11880
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdAnnulla 
      Caption         =   "Annulla"
      Height          =   855
      Left            =   9600
      Picture         =   "frmClienti.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   30
      Top             =   1800
      Width           =   1695
   End
   Begin VB.CommandButton cmdAggiungi 
      Caption         =   "Aggiungi"
      Height          =   855
      Left            =   7560
      Picture         =   "frmClienti.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   1800
      Width           =   1695
   End
   Begin VB.CommandButton cmdModifica 
      Caption         =   "Modifica"
      Height          =   855
      Left            =   7560
      Picture         =   "frmClienti.frx":0884
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   3000
      Width           =   1695
   End
   Begin VB.CommandButton cmdElimina 
      Caption         =   "Elimina"
      Height          =   855
      Left            =   9600
      Picture         =   "frmClienti.frx":0CC6
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   3000
      Width           =   1695
   End
   Begin VB.PictureBox pic_testata 
      BackColor       =   &H80000011&
      Height          =   1095
      Index           =   0
      Left            =   0
      ScaleHeight     =   1035
      ScaleWidth      =   11955
      TabIndex        =   19
      Top             =   0
      Width           =   12015
      Begin VB.Label Label9 
         BackColor       =   &H80000011&
         Caption         =   "F8 - Personale"
         Height          =   375
         Left            =   5640
         TabIndex        =   29
         Top             =   600
         Width           =   1095
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   10
         Left            =   3720
         Picture         =   "frmClienti.frx":1108
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label31 
         BackColor       =   &H80000011&
         Caption         =   "F11 - Torna al menù principale"
         Height          =   375
         Left            =   10680
         TabIndex        =   28
         Top             =   600
         Width           =   1215
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   9
         Left            =   10920
         Picture         =   "frmClienti.frx":154A
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label30 
         BackColor       =   &H80000011&
         Caption         =   "CTRL+G Controllo Giacenze"
         Height          =   375
         Left            =   9240
         TabIndex        =   27
         Top             =   600
         Width           =   1455
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   8
         Left            =   9360
         Picture         =   "frmClienti.frx":198C
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label29 
         BackColor       =   &H80000011&
         Caption         =   "CTRL+P Elenco Stampe"
         Height          =   495
         Left            =   8040
         TabIndex        =   26
         Top             =   600
         Width           =   1095
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   7
         Left            =   8040
         Picture         =   "frmClienti.frx":1DCE
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label21 
         BackColor       =   &H80000011&
         Caption         =   "F9 - Trasporto"
         Height          =   375
         Left            =   6840
         TabIndex        =   25
         Top             =   600
         Width           =   1095
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   6
         Left            =   6840
         Picture         =   "frmClienti.frx":2210
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label20 
         BackColor       =   &H80000011&
         Caption         =   "F5 - Scarico "
         Height          =   495
         Left            =   3840
         TabIndex        =   24
         Top             =   600
         Width           =   975
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   5
         Left            =   5640
         Picture         =   "frmClienti.frx":2652
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label19 
         BackColor       =   &H80000011&
         Caption         =   "F7 - Carico "
         Height          =   375
         Left            =   4800
         TabIndex        =   23
         Top             =   600
         Width           =   975
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   4
         Left            =   4800
         Picture         =   "frmClienti.frx":2A94
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label17 
         BackColor       =   &H80000011&
         Caption         =   "F6 - Merci"
         Height          =   255
         Left            =   2760
         TabIndex        =   22
         Top             =   600
         Width           =   855
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   3
         Left            =   2760
         Picture         =   "frmClienti.frx":2ED6
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label11 
         BackColor       =   &H80000011&
         Caption         =   "F4 - Fornitori"
         Height          =   375
         Left            =   1560
         TabIndex        =   21
         Top             =   600
         Width           =   975
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   2
         Left            =   1560
         Picture         =   "frmClienti.frx":3318
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label12 
         BackColor       =   &H80000011&
         Caption         =   "F3 - Depositi"
         Height          =   255
         Left            =   240
         TabIndex        =   20
         Top             =   600
         Width           =   975
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   1
         Left            =   240
         Picture         =   "frmClienti.frx":375A
         Top             =   120
         Width           =   480
      End
   End
   Begin VB.CommandButton cmdUltimo 
      Caption         =   "Ultimo"
      Height          =   855
      Left            =   7560
      Picture         =   "frmClienti.frx":3B9C
      Style           =   1  'Graphical
      TabIndex        =   13
      Top             =   6840
      Width           =   1695
   End
   Begin VB.CommandButton cmdSuccessivo 
      Caption         =   "Successivo"
      Height          =   855
      Left            =   5400
      Picture         =   "frmClienti.frx":3FDE
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   6840
      Width           =   1695
   End
   Begin VB.CommandButton cmdPrecedente 
      Caption         =   "Precedente"
      Height          =   855
      Left            =   3360
      Picture         =   "frmClienti.frx":4420
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   6840
      Width           =   1695
   End
   Begin VB.CommandButton cmdPrimo 
      Caption         =   "Primo"
      Height          =   855
      Left            =   1320
      Picture         =   "frmClienti.frx":4862
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   6840
      Width           =   1695
   End
   Begin MSDataListLib.DataCombo dtcCap 
      Bindings        =   "frmClienti.frx":4CA4
      DataField       =   "capCli"
      DataMember      =   "qryClienti"
      DataSource      =   "deDistribuzioni"
      Height          =   315
      Left            =   3960
      TabIndex        =   6
      Top             =   4440
      Width           =   855
      _ExtentX        =   1508
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "numCap"
      Text            =   " "
      Object.DataMember      =   "qryCap"
   End
   Begin VB.TextBox txtEmail 
      DataField       =   "e_mail"
      DataMember      =   "qryClienti"
      DataSource      =   "deDistribuzioni"
      Height          =   285
      Left            =   3960
      MaxLength       =   30
      TabIndex        =   5
      Text            =   " "
      Top             =   3960
      Width           =   2895
   End
   Begin VB.TextBox txtTelefono 
      DataField       =   "telefono"
      DataMember      =   "qryClienti"
      DataSource      =   "deDistribuzioni"
      Height          =   285
      Left            =   3960
      MaxLength       =   30
      TabIndex        =   4
      Text            =   " "
      Top             =   3360
      Width           =   2895
   End
   Begin MSDataListLib.DataCombo dtcCitta 
      Bindings        =   "frmClienti.frx":4CCD
      DataField       =   "citta"
      DataMember      =   "qryClienti"
      DataSource      =   "deDistribuzioni"
      Height          =   315
      Left            =   3960
      TabIndex        =   3
      Top             =   2760
      Width           =   2295
      _ExtentX        =   4048
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "nomecitta"
      Text            =   " "
      Object.DataMember      =   "qryCitta"
   End
   Begin VB.TextBox txtIndirizzo 
      DataField       =   "indirizzo"
      DataMember      =   "qryClienti"
      DataSource      =   "deDistribuzioni"
      Height          =   285
      Left            =   3960
      MaxLength       =   30
      TabIndex        =   2
      Text            =   " "
      Top             =   2160
      Width           =   2895
   End
   Begin VB.TextBox txtRagSoc 
      DataField       =   "ragSocCliente"
      DataMember      =   "qryClienti"
      DataSource      =   "deDistribuzioni"
      Height          =   285
      Left            =   3960
      MaxLength       =   30
      TabIndex        =   1
      Text            =   " "
      Top             =   1560
      Width           =   2895
   End
   Begin VB.Label Label6 
      Caption         =   "CAP"
      Height          =   495
      Left            =   1320
      TabIndex        =   18
      Top             =   4440
      Width           =   1935
   End
   Begin VB.Label Label5 
      Caption         =   "E - MAIL"
      Height          =   375
      Left            =   1320
      TabIndex        =   17
      Top             =   3960
      Width           =   1935
   End
   Begin VB.Label Label4 
      Caption         =   "TELEFONO"
      Height          =   495
      Left            =   1320
      TabIndex        =   16
      Top             =   3360
      Width           =   1935
   End
   Begin VB.Label Label3 
      Caption         =   "CITTA'"
      Height          =   375
      Left            =   1320
      TabIndex        =   15
      Top             =   2760
      Width           =   1935
   End
   Begin VB.Label Label2 
      Caption         =   "INDIRIZZO"
      Height          =   375
      Left            =   1320
      TabIndex        =   14
      Top             =   2160
      Width           =   1935
   End
   Begin VB.Label Label1 
      Caption         =   "RAG. SOCIALE"
      Height          =   375
      Left            =   1320
      TabIndex        =   0
      Top             =   1560
      Width           =   1935
   End
   Begin VB.Menu mFile 
      Caption         =   "File"
      Begin VB.Menu mnuFile 
         Caption         =   "Depositi"
         Index           =   1
         Shortcut        =   {F3}
      End
      Begin VB.Menu mnuFile 
         Caption         =   "Fornitori"
         Index           =   2
         Shortcut        =   {F4}
      End
      Begin VB.Menu mnuFile 
         Caption         =   "Merci"
         Index           =   3
         Shortcut        =   {F6}
      End
      Begin VB.Menu mnuFile 
         Caption         =   "Movimenti di carico"
         Index           =   4
         Shortcut        =   {F7}
      End
      Begin VB.Menu mnuFile 
         Caption         =   "Movimenti di scarico "
         Index           =   5
         Shortcut        =   {F5}
      End
      Begin VB.Menu mnuFile 
         Caption         =   "Personale"
         Index           =   6
         Shortcut        =   {F8}
      End
      Begin VB.Menu mnuFile 
         Caption         =   "Trasporto"
         Index           =   7
         Shortcut        =   {F9}
      End
      Begin VB.Menu mnuFile 
         Caption         =   "Elenco Stampe"
         Index           =   8
         Shortcut        =   ^S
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
         Shortcut        =   ^{F7}
      End
      Begin VB.Menu mnuAnagrafiche 
         Caption         =   "Movimenti di scarico"
         Index           =   6
         Shortcut        =   ^{F5}
      End
      Begin VB.Menu mnuAnagrafiche 
         Caption         =   "Personale"
         Index           =   7
         Shortcut        =   ^{F8}
      End
      Begin VB.Menu mnuAnagrafiche 
         Caption         =   "Trasporto "
         Index           =   8
         Shortcut        =   ^{F9}
      End
   End
   Begin VB.Menu mStampe 
      Caption         =   "Stampe"
      Index           =   1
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
         Shortcut        =   ^P
      End
   End
   Begin VB.Menu mEsci 
      Caption         =   "Fine"
      Begin VB.Menu mnuEsci 
         Caption         =   "Torna al menu' principale"
         Index           =   1
         Shortcut        =   {F11}
      End
      Begin VB.Menu mnuEsci 
         Caption         =   "Fine"
         Index           =   2
         Shortcut        =   {F12}
      End
   End
End
Attribute VB_Name = "frmClienti"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'FIXIT: Utilizzare Option Explicit per impedire la creazione implicita di variabili di tipo Variant.     FixIT90210ae-R383-H1984
Private Sub cmdAggiungi_Click()
deDistribuzioni.rsqryClienti.AddNew
 
Call disabilita

End Sub

Private Sub cmdAnnulla_Click()
deDistribuzioni.rsqryClienti.CancelUpdate
Call abilita

End Sub

Private Sub cmdElimina_Click()
Dim risp As String
risp = MsgBox("Il record sarà eliminato definitivamente. Eliminare il record?", vbYesNo + vbInformation, "Eliminazione record")
If risp = vbYes Then
   deDistribuzioni.rsqryClienti.Delete adAffectCurrent
   deDistribuzioni.rsqryClienti.MovePrevious
End If


End Sub

Private Sub cmdModifica_Click()
deDistribuzioni.rsqryClienti.Update
 

End Sub

Private Sub cmdPrecedente_Click()
deDistribuzioni.rsqryClienti.MovePrevious
 
If deDistribuzioni.rsqryClienti.BOF Then
   deDistribuzioni.rsqryClienti.MoveNext
End If

End Sub

Private Sub cmdPrimo_Click()
 
deDistribuzioni.rsqryClienti.MoveFirst

End Sub

Private Sub cmdSuccessivo_Click()
deDistribuzioni.rsqryClienti.MoveNext
If deDistribuzioni.rsqryClienti.EOF = True Then
   deDistribuzioni.rsqryClienti.MovePrevious
End If

End Sub
Private Sub cmdUltimo_Click()
deDistribuzioni.rsqryClienti.MoveLast
End Sub
Private Sub dtcCap_GotFocus()
Call abilita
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
                        Dim frmAnagraficaMerci As frmAnagraficaMerci
                        Set frmAnagraficaMerci = New frmAnagraficaMerci
                            frmAnagraficaMerci.Show
                   Case Is = 5
                        Dim frmAnagraficaMovimentiScarico As frmAnagraficaMovimentiScarico
                        Set frmAnagraficaMovimentiScarico = New frmAnagraficaMovimentiScarico
                            frmAnagraficaMovimentiScarico.Show
                   Case Is = 6
                        Dim frmAnagraficaMovimenti As frmAnagraficaMovimenti
                        Set frmAnagraficaMovimenti = New frmAnagraficaMovimenti
                            frmAnagraficaMovimenti.Show
                   Case Is = 7
                        Dim frmAnagraficaPersonale As frmAnagraficaPersonale
                        Set frmAnagraficaPersonale = New frmAnagraficaPersonale
                            frmAnagraficaPersonale.Show
                   Case Is = 8
                        Dim frmAnagraficaTrasporto As frmAnagraficaTrasporto
                        Set frmAnagraficaTrasporto = New frmAnagraficaTrasporto
                            frmAnagraficaTrasporto.Show
                            
            End Select
            
End Sub

Private Sub mnuEsci_Click(Index As Integer)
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

Private Sub mnuFile_Click(Index As Integer)
            Select Case Index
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
                   Case Is = 5
                        Dim frmMovScarico As frmMovScarico
                        Set frmMovScarico = New frmMovScarico
                            frmMovScarico.Show
                   Case Is = 4
                        Dim frmMovimentiCarico As frmMovimentiCarico
                        Set frmMovimentiCarico = New frmMovimentiCarico
                            frmMovimentiCarico.Show
                   Case Is = 6
                        Dim frmPersonale As frmPersonale
                        Set frmPersonale = New frmPersonale
                            frmPersonale.Show
                   Case Is = 7
                        Dim frmTrasporto As frmTrasporto
                        Set frmTrasporto = New frmTrasporto
                            frmTrasporto.Show
                   Case Is = 8
                        Dim frmElencoStampe As frmElencoStampe
                        Set frmElencoStampe = New frmElencoStampe
                            frmElencoStampe.Show
                   Case Is = 9
                        Dim frmControlloGiacenze As frmControlloGiacenze
                        Set frmControlloGiacenze = New frmControlloGiacenze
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
                        stampe.stampa_movimenti_scarico
                   Case Is = 6
                        stampe.stampa_movimenti_carico
                   Case Is = 7
                        stampe.stampa_personale
                   Case Is = 8
                        stampe.stampa_trasporto
                   Case Is = 9
                        Dim frmElencoStampe As frmElencoStampe
                        Set frmElencoStampe = New frmElencoStampe
                            frmElencoStampe.Show
                            
            End Select
            
End Sub
Private Sub disabilita()
cmdPrimo.Enabled = False
cmdPrecedente.Enabled = False
cmdSuccessivo.Enabled = False
cmdUltimo.Enabled = False
cmdElimina.Enabled = False
cmdModifica.Enabled = False
End Sub
Private Sub abilita()
cmdPrimo.Enabled = True
cmdPrecedente.Enabled = True
cmdSuccessivo.Enabled = True
cmdUltimo.Enabled = True
cmdElimina.Enabled = True
cmdModifica.Enabled = True
End Sub


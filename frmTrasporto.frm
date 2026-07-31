VERSION 5.00
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form frmTrasporto 
   Caption         =   "GESTIONE TRASPORTO"
   ClientHeight    =   8190
   ClientLeft      =   165
   ClientTop       =   855
   ClientWidth     =   11880
   LinkTopic       =   "Form1"
   Picture         =   "frmTrasporto.frx":0000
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
      TabIndex        =   23
      Top             =   0
      Width           =   12015
      Begin VB.PictureBox Picture1 
         Height          =   15
         Left            =   0
         ScaleHeight     =   15
         ScaleWidth      =   975
         TabIndex        =   24
         Top             =   1080
         Width           =   975
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   1
         Left            =   1080
         Picture         =   "frmTrasporto.frx":0442
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label12 
         BackColor       =   &H80000011&
         Caption         =   "F3 - Depositi"
         Height          =   255
         Left            =   1080
         TabIndex        =   34
         Top             =   600
         Width           =   975
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   2
         Left            =   2040
         Picture         =   "frmTrasporto.frx":0884
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label11 
         BackColor       =   &H80000011&
         Caption         =   "F4 - Fornitori"
         Height          =   375
         Left            =   2040
         TabIndex        =   33
         Top             =   600
         Width           =   975
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   3
         Left            =   3000
         Picture         =   "frmTrasporto.frx":0CC6
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label17 
         BackColor       =   &H80000011&
         Caption         =   "F6 - Merci"
         Height          =   255
         Left            =   3000
         TabIndex        =   32
         Top             =   600
         Width           =   975
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   4
         Left            =   5160
         Picture         =   "frmTrasporto.frx":1108
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label19 
         BackColor       =   &H80000011&
         Caption         =   "F7 - Carico "
         Height          =   375
         Left            =   5040
         TabIndex        =   31
         Top             =   600
         Width           =   1095
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   5
         Left            =   6240
         Picture         =   "frmTrasporto.frx":154A
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label20 
         BackColor       =   &H80000011&
         Caption         =   "F5 - Scarico "
         Height          =   375
         Left            =   3960
         TabIndex        =   30
         Top             =   600
         Width           =   855
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   7
         Left            =   7800
         Picture         =   "frmTrasporto.frx":198C
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label29 
         BackColor       =   &H80000011&
         Caption         =   "CTRL+S Elenco Stampe"
         Height          =   495
         Left            =   7800
         TabIndex        =   29
         Top             =   600
         Width           =   1095
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   8
         Left            =   9360
         Picture         =   "frmTrasporto.frx":1DCE
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label30 
         BackColor       =   &H80000011&
         Caption         =   "CTRL+G Controllo Giacenze"
         Height          =   375
         Left            =   9240
         TabIndex        =   28
         Top             =   600
         Width           =   1455
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   9
         Left            =   10920
         Picture         =   "frmTrasporto.frx":2210
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label31 
         BackColor       =   &H80000011&
         Caption         =   "F11 - Torna al menù principale"
         Height          =   375
         Left            =   10680
         TabIndex        =   27
         Top             =   600
         Width           =   1215
      End
      Begin VB.Label Label10 
         BackColor       =   &H80000011&
         Caption         =   "F2 - Clienti"
         Height          =   255
         Left            =   120
         TabIndex        =   26
         Top             =   600
         Width           =   975
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   0
         Left            =   120
         Picture         =   "frmTrasporto.frx":2652
         Top             =   120
         Width           =   480
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   10
         Left            =   3960
         Picture         =   "frmTrasporto.frx":2A94
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label9 
         BackColor       =   &H80000011&
         Caption         =   "F8 - Personale"
         Height          =   375
         Left            =   6120
         TabIndex        =   25
         Top             =   600
         Width           =   1095
      End
   End
   Begin VB.CommandButton cmdModifica 
      Caption         =   "Modifica"
      Height          =   855
      Left            =   7320
      Picture         =   "frmTrasporto.frx":2ED6
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   3960
      Width           =   1695
   End
   Begin VB.CommandButton cmdElimina 
      Caption         =   "Elimina"
      Height          =   855
      Left            =   7320
      Picture         =   "frmTrasporto.frx":3318
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   2760
      Width           =   1695
   End
   Begin VB.CommandButton cmdAggiungi 
      Caption         =   "Aggiungi"
      Height          =   855
      Left            =   7320
      Picture         =   "frmTrasporto.frx":375A
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   1560
      Width           =   1695
   End
   Begin VB.CheckBox chkEsterno 
      Caption         =   " "
      DataField       =   "esterno"
      DataMember      =   "qryTrasportatore"
      DataSource      =   "deDistribuzioni"
      Height          =   255
      Left            =   4080
      TabIndex        =   8
      Top             =   6840
      Width           =   255
   End
   Begin VB.CheckBox chkInterno 
      Caption         =   " "
      DataField       =   "interno"
      DataMember      =   "qryTrasportatore"
      DataSource      =   "deDistribuzioni"
      Height          =   255
      Left            =   4080
      TabIndex        =   7
      Top             =   6240
      Width           =   255
   End
   Begin VB.CommandButton cmdPrimo 
      Caption         =   "Primo"
      Height          =   855
      Left            =   1320
      Picture         =   "frmTrasporto.frx":3B9C
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   7320
      Width           =   1695
   End
   Begin VB.CommandButton cmdPrecedente 
      Caption         =   "Precedente"
      Height          =   855
      Left            =   3240
      Picture         =   "frmTrasporto.frx":3FDE
      Style           =   1  'Graphical
      TabIndex        =   13
      Top             =   7320
      Width           =   1695
   End
   Begin VB.CommandButton cmdSuccessivo 
      Caption         =   "Successivo"
      Height          =   855
      Left            =   5160
      Picture         =   "frmTrasporto.frx":4420
      Style           =   1  'Graphical
      TabIndex        =   14
      Top             =   7320
      Width           =   1695
   End
   Begin VB.CommandButton cmdUltimo 
      Caption         =   "Ultimo"
      Height          =   855
      Left            =   6960
      Picture         =   "frmTrasporto.frx":4862
      Style           =   1  'Graphical
      TabIndex        =   15
      Top             =   7320
      Width           =   1695
   End
   Begin VB.TextBox txtEmail 
      DataField       =   "e_mail"
      DataMember      =   "qryTrasportatore"
      DataSource      =   "deDistribuzioni"
      Height          =   285
      Left            =   4080
      MaxLength       =   30
      TabIndex        =   6
      Text            =   " "
      Top             =   5520
      Width           =   2895
   End
   Begin VB.TextBox txtTelefono 
      DataField       =   "telefono"
      DataMember      =   "qryTrasportatore"
      DataSource      =   "deDistribuzioni"
      Height          =   285
      Left            =   4080
      MaxLength       =   30
      TabIndex        =   5
      Text            =   " "
      Top             =   4800
      Width           =   2895
   End
   Begin MSDataListLib.DataCombo dtcCitta 
      Bindings        =   "frmTrasporto.frx":4CA4
      DataField       =   "citta"
      DataMember      =   "qryTrasportatore"
      DataSource      =   "deDistribuzioni"
      Height          =   315
      Left            =   4080
      TabIndex        =   4
      Top             =   3960
      Width           =   2895
      _ExtentX        =   5106
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "nomecitta"
      Text            =   " "
      Object.DataMember      =   "qryCitta"
   End
   Begin VB.TextBox txtIndirizzo 
      DataField       =   "indirizzo"
      DataMember      =   "qryTrasportatore"
      DataSource      =   "deDistribuzioni"
      Height          =   285
      Left            =   4080
      MaxLength       =   30
      TabIndex        =   3
      Text            =   " "
      Top             =   3120
      Width           =   2895
   End
   Begin VB.TextBox txtCognome 
      DataField       =   "Cognome"
      DataMember      =   "qryTrasportatore"
      DataSource      =   "deDistribuzioni"
      Height          =   285
      Left            =   4080
      MaxLength       =   30
      TabIndex        =   2
      Text            =   " "
      Top             =   2400
      Width           =   2895
   End
   Begin VB.TextBox txtNome 
      DataField       =   "nome"
      DataMember      =   "qryTrasportatore"
      DataSource      =   "deDistribuzioni"
      Height          =   285
      Left            =   4080
      MaxLength       =   30
      TabIndex        =   1
      Text            =   " "
      Top             =   1680
      Width           =   2895
   End
   Begin VB.Label Label8 
      Caption         =   "ESTERNO"
      Height          =   375
      Left            =   1560
      TabIndex        =   22
      Top             =   6840
      Width           =   1695
   End
   Begin VB.Label Label7 
      Caption         =   "INTERNO"
      Height          =   375
      Left            =   1560
      TabIndex        =   21
      Top             =   6240
      Width           =   1695
   End
   Begin VB.Label Label6 
      Caption         =   "E - MAIL"
      Height          =   495
      Left            =   1560
      TabIndex        =   20
      Top             =   5520
      Width           =   1575
   End
   Begin VB.Label Label5 
      Caption         =   "TELEFONO"
      Height          =   375
      Left            =   1560
      TabIndex        =   19
      Top             =   4800
      Width           =   1575
   End
   Begin VB.Label Label4 
      Caption         =   "CITTA"
      Height          =   495
      Left            =   1560
      TabIndex        =   18
      Top             =   3960
      Width           =   1575
   End
   Begin VB.Label Label3 
      Caption         =   "INDIRIZZO"
      Height          =   495
      Left            =   1560
      TabIndex        =   17
      Top             =   3120
      Width           =   1575
   End
   Begin VB.Label Label2 
      Caption         =   "COGNOME"
      Height          =   375
      Left            =   1560
      TabIndex        =   16
      Top             =   2400
      Width           =   1575
   End
   Begin VB.Label Label1 
      Caption         =   "NOME"
      Height          =   375
      Left            =   1560
      TabIndex        =   0
      Top             =   1680
      Width           =   1575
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
         Caption         =   "Movimenti di  scarico"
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
Attribute VB_Name = "frmTrasporto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
 

Private Sub chkEsterno_LostFocus()
Call abilita
End Sub

Private Sub cmdAggiungi_Click()
deDistribuzioni.rsqryTrasportatore.AddNew
Call disabilita
End Sub

Private Sub cmdElimina_Click()
Dim risp As String
risp = MsgBox("Il dato sarà eliminato definitivamente. Eliminare il record?", vbYesNo + vbInformation, "Eliminazione record")
If risp = vbYes Then
   deDistribuzioni.rsqryTrasportatore.Delete adAffectCurrent
   deDistribuzioni.rsqryTrasportatore.MovePrevious
End If

End Sub

Private Sub cmdModifica_Click()
deDistribuzioni.rsqryTrasportatore.Update

End Sub

Private Sub cmdPrecedente_Click()
On Error GoTo errore
deDistribuzioni.rsqryTrasportatore.MovePrevious
If deDistribuzioni.rsqryTrasportatore.BOF Then
   deDistribuzioni.rsqryTrasportatore.MoveNext
End If
Exit Sub
errore:
  MsgBox Err.Description
End Sub

Private Sub cmdPrimo_Click()
With deDistribuzioni.rsqryTrasportatore
     If .EOF = True And .BOF = True Then
        MsgBox "Dati mancanti. Inserire i dati", vbInformation, "Errore"
        Exit Sub
     End If
End With
deDistribuzioni.rsqryTrasportatore.MoveFirst

End Sub

Private Sub cmdSuccessivo_Click()
With deDistribuzioni.rsqryTrasportatore
     If .EOF = True And .BOF = True Then
        MsgBox "Dati mancanti. Inserire i dati", vbInformation, "Errore"
        Exit Sub
     End If
End With
deDistribuzioni.rsqryTrasportatore.MoveNext
If deDistribuzioni.rsqryTrasportatore.EOF Then
   deDistribuzioni.rsqryTrasportatore.MovePrevious
End If

End Sub

Private Sub cmdUltimo_Click()
With deDistribuzioni.rsqryTrasportatore
     If .EOF = True And .BOF = True Then
        MsgBox "Dati mancanti. Inserire i dati", vbInformation, "Errore"
        Exit Sub
     End If
End With
deDistribuzioni.rsqryTrasportatore.MoveLast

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
                        Dim frmAnagraficaMovimenti  As frmAnagraficaMovimenti
                        Set frmAnagraficaMovimenti = New frmAnagraficaMovimenti
                            frmAnagraficaMovimenti.Show
                   Case Is = 6
                        Dim frmAnagraficaMovimentiScarico As frmAnagraficaMovimentiScarico
                        Set frmAnagraficaMovimentiScarico = New frmAnagraficaMovimentiScarico
                            frmAnagraficaMovimentiScarico.Show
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
                   Case Is = 5
                        Dim frmMerci As frmMerci
                        Set frmMerci = New frmMerci
                            frmMerci.Show
                   Case Is = 6
                        Dim frmMovScarico As frmMovScarico
                        Set frmMovScarico = New frmMovScarico
                            frmMovScarico.Show
                   Case Is = 4
                        Dim frmMovimentiCarico As frmMovimentiCarico
                        Set frmMovimentiCarico = New frmMovimentiCarico
                            frmMovimentiCarico.Show
                   Case Is = 7
                        Dim frmPersonale As frmPersonale
                        Set frmPersonale = New frmPersonale
                            frmPersonale.Show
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
cmdPrecedente.Enabled = True
cmdSuccessivo.Enabled = True
cmdUltimo.Enabled = True
cmdElimina.Enabled = True
cmdModifica.Enabled = True
 

End Sub
 

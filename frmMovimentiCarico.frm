VERSION 5.00
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form frmMovimentiCarico 
   Caption         =   "GESTIONE MOVIMENTI DI CARICO"
   ClientHeight    =   8190
   ClientLeft      =   165
   ClientTop       =   855
   ClientWidth     =   11880
   LinkTopic       =   "Form1"
   ScaleHeight     =   8190
   ScaleWidth      =   11880
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdAggiungi 
      Caption         =   "Aggiungi"
      Height          =   855
      Left            =   6720
      Picture         =   "frmMovimentiCarico.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   2400
      Width           =   1695
   End
   Begin VB.CommandButton cmdModifica 
      Caption         =   "Modifica"
      Height          =   855
      Left            =   6720
      Picture         =   "frmMovimentiCarico.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   3600
      Width           =   1695
   End
   Begin VB.CommandButton cmdElimina 
      Caption         =   "Elimina"
      Height          =   855
      Left            =   8760
      Picture         =   "frmMovimentiCarico.frx":0884
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   3600
      Width           =   1695
   End
   Begin VB.CommandButton cmdAggiorna 
      Caption         =   "Aggiorna Giacenza"
      Height          =   855
      Left            =   8760
      Picture         =   "frmMovimentiCarico.frx":0CC6
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   2400
      Width           =   1695
   End
   Begin VB.CommandButton cmdStampaBollaCarico 
      Caption         =   "Stampa Bolla Carico "
      Height          =   855
      Left            =   6720
      Picture         =   "frmMovimentiCarico.frx":1108
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   4920
      Width           =   1695
   End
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
      Begin VB.Label Label9 
         BackColor       =   &H80000011&
         Caption         =   "F8 - Personale"
         Height          =   375
         Left            =   5400
         TabIndex        =   34
         Top             =   600
         Width           =   1095
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   5
         Left            =   5760
         Picture         =   "frmMovimentiCarico.frx":154A
         Top             =   120
         Width           =   480
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   1
         Left            =   1080
         Picture         =   "frmMovimentiCarico.frx":198C
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label12 
         BackColor       =   &H80000011&
         Caption         =   "F3 - Depositi"
         Height          =   255
         Left            =   1080
         TabIndex        =   33
         Top             =   600
         Width           =   975
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   2
         Left            =   2400
         Picture         =   "frmMovimentiCarico.frx":1DCE
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label11 
         BackColor       =   &H80000011&
         Caption         =   "F4 - Fornitori"
         Height          =   375
         Left            =   2400
         TabIndex        =   32
         Top             =   600
         Width           =   975
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   3
         Left            =   3480
         Picture         =   "frmMovimentiCarico.frx":2210
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label17 
         BackColor       =   &H80000011&
         Caption         =   "F6 - Merci"
         Height          =   255
         Left            =   3480
         TabIndex        =   31
         Top             =   600
         Width           =   975
      End
      Begin VB.Label Label20 
         BackColor       =   &H80000011&
         Caption         =   "F5 - Scarico "
         Height          =   375
         Left            =   4440
         TabIndex        =   30
         Top             =   600
         Width           =   855
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   7
         Left            =   7800
         Picture         =   "frmMovimentiCarico.frx":2652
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
         Picture         =   "frmMovimentiCarico.frx":2A94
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
         Picture         =   "frmMovimentiCarico.frx":2ED6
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
         Picture         =   "frmMovimentiCarico.frx":3318
         Top             =   120
         Width           =   480
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   10
         Left            =   4440
         Picture         =   "frmMovimentiCarico.frx":375A
         Top             =   120
         Width           =   480
      End
      Begin VB.Image imgTestata 
         Height          =   480
         Index           =   6
         Left            =   6720
         Picture         =   "frmMovimentiCarico.frx":3B9C
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label8 
         BackColor       =   &H80000011&
         Caption         =   "F9 - Trasporto"
         Height          =   375
         Left            =   6600
         TabIndex        =   25
         Top             =   600
         Width           =   1215
      End
   End
   Begin VB.TextBox txtMerce 
      DataField       =   "idMerce"
      DataMember      =   "qryMovCarico"
      DataSource      =   "deDistribuzioni"
      Height          =   285
      Left            =   3360
      TabIndex        =   7
      Text            =   " "
      Top             =   5280
      Width           =   2175
   End
   Begin VB.CommandButton cmdUltimo 
      Caption         =   "Ultimo"
      Height          =   855
      Left            =   7560
      Picture         =   "frmMovimentiCarico.frx":3FDE
      Style           =   1  'Graphical
      TabIndex        =   16
      Top             =   6480
      Width           =   1695
   End
   Begin VB.CommandButton cmdSuccessivo 
      Caption         =   "Successivo"
      Height          =   855
      Left            =   5520
      Picture         =   "frmMovimentiCarico.frx":4420
      Style           =   1  'Graphical
      TabIndex        =   15
      Top             =   6480
      Width           =   1695
   End
   Begin VB.CommandButton cmdPrecedente 
      Caption         =   "Precedente"
      Height          =   855
      Left            =   3480
      Picture         =   "frmMovimentiCarico.frx":4862
      Style           =   1  'Graphical
      TabIndex        =   14
      Top             =   6480
      Width           =   1695
   End
   Begin VB.CommandButton cmdPrimo 
      Caption         =   "Primo"
      Height          =   855
      Left            =   1440
      Picture         =   "frmMovimentiCarico.frx":4CA4
      Style           =   1  'Graphical
      TabIndex        =   13
      Top             =   6480
      Width           =   1695
   End
   Begin VB.TextBox txtQuantCarico 
      DataField       =   "quant_carico"
      DataMember      =   "qryMovCarico"
      DataSource      =   "deDistribuzioni"
      Height          =   285
      Left            =   3360
      TabIndex        =   6
      Text            =   " "
      Top             =   4800
      Width           =   2175
   End
   Begin VB.TextBox txtOra 
      DataField       =   "ora"
      DataMember      =   "qryMovCarico"
      DataSource      =   "deDistribuzioni"
      Height          =   285
      Left            =   3360
      MaxLength       =   8
      TabIndex        =   5
      Text            =   " "
      Top             =   4320
      Width           =   2175
   End
   Begin MSDataListLib.DataCombo dtcFornitore 
      Bindings        =   "frmMovimentiCarico.frx":50E6
      DataField       =   "idFornitore"
      DataMember      =   "qryMovCarico"
      DataSource      =   "deDistribuzioni"
      Height          =   315
      Left            =   3360
      TabIndex        =   4
      Top             =   3840
      Width           =   2175
      _ExtentX        =   3836
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "idFornitore"
      Text            =   " "
      Object.DataMember      =   "qryFornitori"
   End
   Begin MSDataListLib.DataCombo dtcTrasportatore 
      Bindings        =   "frmMovimentiCarico.frx":5111
      DataField       =   "idTrasporto"
      DataMember      =   "qryMovCarico"
      DataSource      =   "deDistribuzioni"
      Height          =   315
      Left            =   3360
      TabIndex        =   3
      Top             =   3360
      Width           =   2175
      _ExtentX        =   3836
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "idTrasportatore"
      Text            =   " "
      Object.DataMember      =   "qryTrasportatore"
   End
   Begin MSDataListLib.DataCombo dtcDeposito 
      Bindings        =   "frmMovimentiCarico.frx":513C
      DataField       =   "idDeposito"
      DataMember      =   "qryMovCarico"
      DataSource      =   "deDistribuzioni"
      Height          =   315
      Left            =   3360
      TabIndex        =   2
      Top             =   2880
      Width           =   2175
      _ExtentX        =   3836
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "idDeposito"
      Text            =   " "
      Object.DataMember      =   "qryDepositi"
   End
   Begin VB.TextBox txtDataMovimento 
      DataField       =   "dataMovimento"
      DataMember      =   "qryMovCarico"
      DataSource      =   "deDistribuzioni"
      Height          =   285
      Left            =   3360
      TabIndex        =   1
      Text            =   " "
      Top             =   2400
      Width           =   2175
   End
   Begin VB.Label Label7 
      Caption         =   "ID. MERCE"
      Height          =   375
      Left            =   1200
      TabIndex        =   22
      Top             =   5160
      Width           =   1815
   End
   Begin VB.Label Label6 
      Caption         =   "QUANTITA' CARICO"
      Height          =   375
      Left            =   1200
      TabIndex        =   21
      Top             =   4680
      Width           =   1815
   End
   Begin VB.Label Label5 
      Caption         =   "ORA"
      Height          =   255
      Left            =   1200
      TabIndex        =   20
      Top             =   4320
      Width           =   1815
   End
   Begin VB.Label Label4 
      Caption         =   "CODICE FORNITORE"
      Height          =   375
      Left            =   1200
      TabIndex        =   19
      Top             =   3840
      Width           =   1695
   End
   Begin VB.Label Label3 
      Caption         =   "CODICE TRASPORTATORE"
      Height          =   375
      Left            =   1200
      TabIndex        =   18
      Top             =   3360
      Width           =   1695
   End
   Begin VB.Label Label2 
      Caption         =   "CODICE DEPOSITO"
      Height          =   375
      Left            =   1200
      TabIndex        =   17
      Top             =   2880
      Width           =   1695
   End
   Begin VB.Label Label1 
      Caption         =   "DATA MOVIMENTO"
      Height          =   375
      Left            =   1200
      TabIndex        =   0
      Top             =   2400
      Width           =   1695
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
         Caption         =   "Movimenti di Scarico"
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
         Caption         =   "Movimenti di Carico"
         Index           =   5
         Shortcut        =   +{F7}
      End
      Begin VB.Menu mnuStampe 
         Caption         =   "Movimenti di  Scarico"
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
Attribute VB_Name = "frmMovimentiCarico"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdAggiorna_Click()
Dim recGiacenza As New ADODB.Recordset
Dim sqlGiacenza As String
sqlGiacenza = "Select * from Depositi where idDeposito = " & dtcDeposito.Text
Set recGiacenza = New ADODB.Recordset
recGiacenza.Open sqlGiacenza, deDistribuzioni.cnDistribuzioni.ConnectionString, adOpenDynamic, adLockOptimistic
If recGiacenza.EOF = False Then
   recGiacenza.Fields!giacenza = recGiacenza.Fields!giacenza + Val(txtQuantCarico.Text)
   recGiacenza.Update
   MsgBox "Giacenza aggiornata", vbInformation, "Aggiornamento"
End If
recGiacenza.Close
Set recGiacenza = Nothing

End Sub

Private Sub cmdAggiungi_Click()
deDistribuzioni.rsqryMovCarico.AddNew
Call disabilita

End Sub

Private Sub cmdElimina_Click()
Dim risp As String
risp = MsgBox("Il dato sarà eliminato definitivamente. Eliminare il record?", vbInformation + vbYesNo, "Eliminazione dato")
If risp = vbYes Then
   deDistribuzioni.rsqryMovCarico.Delete adAffectCurrent
   deDistribuzioni.rsqryMovCarico.MovePrevious
End If

End Sub

Private Sub cmdModifica_Click()
deDistribuzioni.rsqryMovCarico.Update

End Sub

Private Sub cmdPrecedente_Click()
With deDistribuzioni.rsqryMovCarico
     If .EOF = True And .BOF = True Then
         Exit Sub
     End If
End With
deDistribuzioni.rsqryMovCarico.MovePrevious
If deDistribuzioni.rsqryMovCarico.BOF = True Then
   deDistribuzioni.rsqryMovCarico.MoveNext
End If

End Sub

Private Sub cmdPrimo_Click()
With deDistribuzioni.rsqryMovCarico
     If .EOF = True And .BOF = True Then
         Exit Sub
     End If
End With

     
deDistribuzioni.rsqryMovCarico.MoveFirst


End Sub

Private Sub cmdStampaBollaCarico_Click()
Dim sqlFornitore As String
Dim sqlMerce As String

Dim recFornitore As New ADODB.Recordset
Dim recMerce As New ADODB.Recordset

sqlFornitore = "Select * from Fornitori where idFornitore = " & dtcFornitore.Text
sqlMerce = "Select * from Merci where idMerce = " & Val(txtMerce.Text)

Set recFornitore = New ADODB.Recordset
Set recMerce = New ADODB.Recordset

Open App.Path & "\BollaCarico.txt" For Output Access Write As #1


recFornitore.Open sqlFornitore, deDistribuzioni.cnDistribuzioni.ConnectionString, adOpenDynamic, adLockOptimistic
If recFornitore.EOF = False Then
   Print #1, recFornitore.Fields!ragSocFornitore
   Print #1, recFornitore.Fields!indFornitore
   Print #1, recFornitore.Fields!capFor & Space(10) & recFornitore.Fields!cittaFornitore
   recMerce.Open sqlMerce, deDistribuzioni.cnDistribuzioni.ConnectionString, adOpenDynamic, adLockOptimistic
   Print #1, "Codice" & Space(9) & "Descrizione" & Space(10) & "Prz. Unitario" & Space(10) & "Perc. Iva " & Space(1) & "Quant. carico"
   
   If recMerce.EOF = False Then
      Print #1, recMerce.Fields!idMerce & Space(10) & recMerce.Fields!desMerce & Space(10) & recMerce.Fields!przUnitario & Space(10) & recMerce.Fields!percIva & Space(10) & txtQuantCarico.Text
      
   End If
End If
recFornitore.Close
recMerce.Close
MsgBox "Bolla stampata in " & App.Path & "\BollaCarico.txt", vbInformation, "Stampa Bolla di carico"

Close #1

Set recMerce = Nothing
Set recFornitore = Nothing

   
   
   
End Sub

Private Sub cmdSuccessivo_Click()
With deDistribuzioni.rsqryMovCarico
     If .EOF = True And .BOF = True Then
         Exit Sub
     End If
End With
deDistribuzioni.rsqryMovCarico.MoveNext
If deDistribuzioni.rsqryMovCarico.EOF = True Then
   deDistribuzioni.rsqryMovCarico.MovePrevious
End If

End Sub

Private Sub cmdUltimo_Click()
With deDistribuzioni.rsqryMovCarico
     If .EOF = True And .BOF = True Then
         Exit Sub
     End If
End With
deDistribuzioni.rsqryMovCarico.MoveLast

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
                   Case Is = 5
                        Dim frmAnagraficaMovimenti  As frmAnagraficaMovimenti
                        Set frmAnagraficaMovimenti = New frmAnagraficaMovimenti
                            frmAnagraficaMovimenti.Show
                   Case Is = 4
                        Dim frmAnagraficaMerci As frmAnagraficaMerci
                        Set frmAnagraficaMerci = New frmAnagraficaMerci
                            frmAnagraficaMerci.Show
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
                        Dim frmMovScarico As frmMovScarico
                        Set frmMovScarico = New frmMovScarico
                            frmMovScarico.Show
                   Case Is = 4
                        Dim frmMerci As frmMerci
                        Set frmMerci = New frmMerci
                            frmMerci.Show
                   Case Is = 6
                        Dim frmPersonale As frmPersonale
                        Set frmPersonale = New frmPersonale
                            frmPersonale.Show
                   Case Is = 7
                        Dim frmTrasporto As frmTrasporto
                        Set frmTrasporto = New frmTrasporto
                            frmTrasporto.Show
                  
                   Case Is = 8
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
                   Case Is = 6
                        stampe.stampa_movimenti_scarico
                   Case Is = 4
                        stampe.stampa_merci
                   Case Is = 5
                        stampe.stampa_movimenti_carico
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

 

Private Sub txtMerce_LostFocus()
Call abilita
End Sub
Private Sub abilita()
cmdPrimo.Enabled = False
cmdPrecedente.Enabled = False
cmdSuccessivo.Enabled = False
cmdUltimo.Enabled = False
cmdElimina.Enabled = False
cmdModifica.Enabled = False



End Sub

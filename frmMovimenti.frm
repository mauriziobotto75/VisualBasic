VERSION 5.00
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form frmMovimenti 
   Caption         =   "GESTIONE  MOVIMENTI"
   ClientHeight    =   8190
   ClientLeft      =   165
   ClientTop       =   855
   ClientWidth     =   11880
   LinkTopic       =   "Form1"
   ScaleHeight     =   8190
   ScaleWidth      =   11880
   StartUpPosition =   3  'Windows Default
   Begin MSDataListLib.DataCombo dtcMerce 
      Bindings        =   "frmMovimenti.frx":0000
      DataField       =   "idMerce"
      DataMember      =   "qryMovCarico"
      DataSource      =   "deDistribuzioni"
      Height          =   315
      Left            =   3840
      TabIndex        =   60
      Top             =   6480
      Width           =   2055
      _ExtentX        =   3625
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "idMerce"
      BoundColumn     =   "idMerce"
      Text            =   " "
      Object.DataMember      =   "qryMerci"
   End
   Begin VB.PictureBox Pic_stampa 
      BackColor       =   &H80000011&
      Height          =   1095
      Index           =   6
      Left            =   0
      Picture         =   "frmMovimenti.frx":002B
      ScaleHeight     =   1035
      ScaleWidth      =   1155
      TabIndex        =   58
      Top             =   7080
      Width           =   1215
      Begin VB.Label Label29 
         BackColor       =   &H80000011&
         Caption         =   "CTRL+F9   Stampa   Trasporto"
         Height          =   615
         Left            =   0
         TabIndex        =   59
         Top             =   480
         Width           =   1335
      End
   End
   Begin VB.PictureBox Pic_stampa 
      BackColor       =   &H80000011&
      Height          =   1095
      Index           =   5
      Left            =   0
      Picture         =   "frmMovimenti.frx":046D
      ScaleHeight     =   1035
      ScaleWidth      =   1155
      TabIndex        =   55
      Top             =   6000
      Width           =   1215
      Begin VB.Label Label28 
         Caption         =   "CTRL+F3 Stampa Depositi"
         Height          =   495
         Left            =   840
         TabIndex        =   57
         Top             =   1080
         Width           =   1215
      End
      Begin VB.Label Label16 
         BackColor       =   &H80000011&
         Caption         =   "CTRL+F8   Stampa   Personale"
         Height          =   615
         Left            =   0
         TabIndex        =   56
         Top             =   480
         Width           =   1335
      End
   End
   Begin VB.PictureBox Pic_stampa 
      BackColor       =   &H80000011&
      Height          =   1095
      Index           =   4
      Left            =   0
      Picture         =   "frmMovimenti.frx":08AF
      ScaleHeight     =   1035
      ScaleWidth      =   1155
      TabIndex        =   52
      Top             =   4920
      Width           =   1215
      Begin VB.Label Label27 
         BackColor       =   &H80000011&
         Caption         =   "CTRL+F7    Stampa      Movimenti"
         Height          =   615
         Left            =   0
         TabIndex        =   54
         Top             =   480
         Width           =   1335
      End
      Begin VB.Label Label26 
         Caption         =   "CTRL+F3 Stampa Depositi"
         Height          =   495
         Left            =   840
         TabIndex        =   53
         Top             =   1080
         Width           =   1215
      End
   End
   Begin VB.PictureBox Pic_stampa 
      BackColor       =   &H80000011&
      Height          =   975
      Index           =   3
      Left            =   0
      Picture         =   "frmMovimenti.frx":0CF1
      ScaleHeight     =   915
      ScaleWidth      =   1155
      TabIndex        =   49
      Top             =   3960
      Width           =   1215
      Begin VB.Label Label25 
         Caption         =   "CTRL+F3 Stampa Depositi"
         Height          =   495
         Left            =   840
         TabIndex        =   51
         Top             =   1080
         Width           =   1215
      End
      Begin VB.Label Label24 
         BackColor       =   &H80000011&
         Caption         =   "CTRL+F6 Stampa Merci"
         Height          =   495
         Left            =   0
         TabIndex        =   50
         Top             =   480
         Width           =   1215
      End
   End
   Begin VB.PictureBox Pic_stampa 
      BackColor       =   &H80000011&
      Height          =   975
      Index           =   0
      Left            =   0
      Picture         =   "frmMovimenti.frx":1133
      ScaleHeight     =   915
      ScaleWidth      =   1155
      TabIndex        =   46
      Top             =   3000
      Width           =   1215
      Begin VB.Label Label23 
         BackColor       =   &H80000011&
         Caption         =   "CTRL+F4 Stampa Fornitori"
         Height          =   375
         Left            =   0
         TabIndex        =   48
         Top             =   480
         Width           =   1215
      End
      Begin VB.Label Label22 
         Caption         =   "CTRL+F3 Stampa Depositi"
         Height          =   495
         Left            =   840
         TabIndex        =   47
         Top             =   1080
         Width           =   1215
      End
   End
   Begin VB.PictureBox Pic_stampa 
      BackColor       =   &H80000011&
      Height          =   975
      Index           =   2
      Left            =   0
      Picture         =   "frmMovimenti.frx":1575
      ScaleHeight     =   915
      ScaleWidth      =   1155
      TabIndex        =   44
      Top             =   2040
      Width           =   1215
      Begin VB.Label Label15 
         BackColor       =   &H80000011&
         Caption         =   "CTRL+F3 Stampa Depositi"
         Height          =   495
         Left            =   0
         TabIndex        =   45
         Top             =   480
         Width           =   1215
      End
   End
   Begin VB.PictureBox Pic_stampa 
      BackColor       =   &H80000011&
      Height          =   975
      Index           =   1
      Left            =   0
      Picture         =   "frmMovimenti.frx":19B7
      ScaleHeight     =   915
      ScaleWidth      =   1155
      TabIndex        =   42
      Top             =   1080
      Width           =   1215
      Begin VB.Label Label14 
         BackColor       =   &H80000011&
         Caption         =   "CTRL+F2 Stampa Clienti"
         Height          =   615
         Left            =   0
         TabIndex        =   43
         Top             =   480
         Width           =   1215
      End
   End
   Begin VB.PictureBox Pic_testata 
      BackColor       =   &H80000011&
      Height          =   1095
      Index           =   9
      Left            =   10920
      Picture         =   "frmMovimenti.frx":1DF9
      ScaleHeight     =   1035
      ScaleWidth      =   1155
      TabIndex        =   40
      Top             =   0
      Width           =   1215
      Begin VB.Label Label13 
         BackColor       =   &H80000011&
         Caption         =   "F11 - Esci"
         Height          =   615
         Left            =   0
         TabIndex        =   41
         Top             =   480
         Width           =   1215
      End
   End
   Begin VB.PictureBox Pic_testata 
      BackColor       =   &H80000011&
      Height          =   1095
      Index           =   5
      Left            =   9720
      Picture         =   "frmMovimenti.frx":223B
      ScaleHeight     =   1035
      ScaleWidth      =   1155
      TabIndex        =   38
      Top             =   0
      Width           =   1215
      Begin VB.Label Label12 
         BackColor       =   &H80000011&
         Caption         =   "CTRL+G Controllo Giacenze"
         Height          =   615
         Left            =   0
         TabIndex        =   39
         Top             =   480
         Width           =   1215
      End
   End
   Begin VB.PictureBox Pic_testata 
      BackColor       =   &H80000011&
      Height          =   1095
      Index           =   8
      Left            =   8520
      Picture         =   "frmMovimenti.frx":267D
      ScaleHeight     =   1035
      ScaleWidth      =   1155
      TabIndex        =   36
      Top             =   0
      Width           =   1215
      Begin VB.Label Label11 
         BackColor       =   &H80000011&
         Caption         =   "CTRL+S  Stampa Elenco"
         Height          =   615
         Left            =   0
         TabIndex        =   37
         Top             =   480
         Width           =   1215
      End
   End
   Begin VB.PictureBox Pic_testata 
      BackColor       =   &H80000011&
      Height          =   1095
      Index           =   7
      Left            =   7320
      Picture         =   "frmMovimenti.frx":2ABF
      ScaleHeight     =   1035
      ScaleWidth      =   1155
      TabIndex        =   34
      Top             =   0
      Width           =   1215
      Begin VB.Label Label10 
         BackColor       =   &H80000011&
         Caption         =   "F12 - Gestione Distribuzione"
         Height          =   495
         Left            =   0
         TabIndex        =   35
         Top             =   480
         Width           =   1215
      End
   End
   Begin VB.PictureBox Pic_testata 
      BackColor       =   &H80000011&
      Height          =   1095
      Index           =   6
      Left            =   6120
      Picture         =   "frmMovimenti.frx":2F01
      ScaleHeight     =   1035
      ScaleWidth      =   1155
      TabIndex        =   32
      Top             =   0
      Width           =   1215
      Begin VB.Label Label9 
         BackColor       =   &H80000011&
         Caption         =   "F9 - Trasporto"
         Height          =   255
         Left            =   0
         TabIndex        =   33
         Top             =   480
         Width           =   1095
      End
   End
   Begin VB.PictureBox Pic_testata 
      BackColor       =   &H80000011&
      Height          =   1095
      Index           =   4
      Left            =   4920
      Picture         =   "frmMovimenti.frx":3343
      ScaleHeight     =   1035
      ScaleWidth      =   1155
      TabIndex        =   30
      Top             =   0
      Width           =   1215
      Begin VB.Label Label8 
         BackColor       =   &H80000011&
         Caption         =   "F8 - Personale"
         Height          =   255
         Left            =   0
         TabIndex        =   31
         Top             =   480
         Width           =   1095
      End
   End
   Begin VB.PictureBox Pic_testata 
      BackColor       =   &H80000011&
      Height          =   1095
      Index           =   2
      Left            =   3720
      Picture         =   "frmMovimenti.frx":3785
      ScaleHeight     =   1035
      ScaleWidth      =   1155
      TabIndex        =   28
      Top             =   0
      Width           =   1215
      Begin VB.Label Label21 
         BackColor       =   &H80000011&
         Caption         =   "F6 - Merci"
         Height          =   255
         Left            =   120
         TabIndex        =   29
         Top             =   480
         Width           =   1095
      End
   End
   Begin VB.PictureBox Pic_testata 
      BackColor       =   &H80000011&
      Height          =   1095
      Index           =   3
      Left            =   2520
      Picture         =   "frmMovimenti.frx":3BC7
      ScaleHeight     =   1035
      ScaleWidth      =   1155
      TabIndex        =   26
      Top             =   0
      Width           =   1215
      Begin VB.Label Label7 
         BackColor       =   &H80000011&
         Caption         =   "F4 - Fornitori"
         Height          =   255
         Left            =   0
         TabIndex        =   27
         Top             =   480
         Width           =   1095
      End
   End
   Begin VB.PictureBox Pic_testata 
      BackColor       =   &H80000011&
      Height          =   1095
      Index           =   0
      Left            =   1200
      Picture         =   "frmMovimenti.frx":4009
      ScaleHeight     =   1035
      ScaleWidth      =   1275
      TabIndex        =   24
      Top             =   0
      Width           =   1335
      Begin VB.Label Label6 
         BackColor       =   &H80000011&
         Caption         =   "F3 - Depositi"
         Height          =   255
         Left            =   0
         TabIndex        =   25
         Top             =   480
         Width           =   975
      End
   End
   Begin VB.PictureBox Pic_testata 
      BackColor       =   &H80000011&
      Height          =   1095
      Index           =   1
      Left            =   0
      Picture         =   "frmMovimenti.frx":444B
      ScaleHeight     =   1035
      ScaleWidth      =   1155
      TabIndex        =   22
      Top             =   0
      Width           =   1215
      Begin VB.Label Label2 
         BackColor       =   &H80000011&
         Caption         =   "F2 - Clienti"
         Height          =   375
         Index           =   30
         Left            =   0
         TabIndex        =   23
         Top             =   480
         Width           =   1095
      End
   End
   Begin VB.CommandButton cmdStampaBolla 
      Caption         =   "Stampa Bolla"
      Height          =   615
      Left            =   9480
      TabIndex        =   21
      Top             =   2760
      Width           =   1695
   End
   Begin VB.CommandButton cmdAggiornaGiacenze 
      Caption         =   "Aggiorna Giacenze"
      Height          =   615
      Left            =   9480
      TabIndex        =   20
      Top             =   1680
      Width           =   1695
   End
   Begin VB.TextBox txtCarico 
      DataField       =   "quant_carico"
      DataMember      =   "qryMovCarico"
      DataSource      =   "deDistribuzioni"
      Height          =   285
      Left            =   3840
      TabIndex        =   18
      Text            =   " "
      Top             =   5280
      Width           =   2175
   End
   Begin VB.TextBox txtOra 
      DataField       =   "ora"
      DataMember      =   "qryMovCarico"
      DataSource      =   "deDistribuzioni"
      Height          =   285
      Left            =   3840
      TabIndex        =   16
      Text            =   " "
      Top             =   4680
      Width           =   2175
   End
   Begin VB.CommandButton cmdModifica 
      Caption         =   "Modifica"
      Height          =   615
      Left            =   7440
      TabIndex        =   14
      Top             =   3840
      Width           =   1695
   End
   Begin VB.CommandButton cmdElimina 
      Caption         =   "Elimina"
      Height          =   615
      Left            =   7440
      TabIndex        =   13
      Top             =   2760
      Width           =   1695
   End
   Begin VB.CommandButton cmdAggiungi 
      Caption         =   "Aggiungi"
      Height          =   615
      Left            =   7440
      TabIndex        =   12
      Top             =   1680
      Width           =   1695
   End
   Begin VB.CommandButton cmdUltimo 
      Caption         =   "Ultimo"
      Height          =   615
      Left            =   7560
      TabIndex        =   11
      Top             =   7080
      Width           =   1695
   End
   Begin VB.CommandButton cmdSuccessivo 
      Caption         =   "Successivo"
      Height          =   615
      Left            =   5520
      TabIndex        =   10
      Top             =   7080
      Width           =   1695
   End
   Begin VB.CommandButton cmdPrecedente 
      Caption         =   "Precedente"
      Height          =   615
      Left            =   3480
      TabIndex        =   9
      Top             =   7080
      Width           =   1695
   End
   Begin VB.CommandButton cmdPrimo 
      Caption         =   "Primo"
      Height          =   615
      Left            =   1440
      TabIndex        =   8
      Top             =   7080
      Width           =   1695
   End
   Begin MSDataListLib.DataCombo dtcFornitore 
      Bindings        =   "frmMovimenti.frx":488D
      DataField       =   "idFornitore"
      DataMember      =   "qryMovCarico"
      DataSource      =   "deDistribuzioni"
      Height          =   315
      Left            =   3840
      TabIndex        =   7
      Top             =   3480
      Width           =   2175
      _ExtentX        =   3836
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "idFornitore"
      Text            =   " "
      Object.DataMember      =   "qryFornitori"
   End
   Begin MSAdodcLib.Adodc adoTrasporto 
      Height          =   375
      Left            =   6840
      Top             =   6120
      Visible         =   0   'False
      Width           =   2535
      _ExtentX        =   4471
      _ExtentY        =   661
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   2
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   $"frmMovimenti.frx":48B8
      OLEDBString     =   $"frmMovimenti.frx":4AF8
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "Trasporto"
      Caption         =   " "
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSDataListLib.DataCombo dtcTrasporto 
      Bindings        =   "frmMovimenti.frx":4D38
      DataField       =   "idTrasporto"
      DataMember      =   "qryMovCarico"
      DataSource      =   "deDistribuzioni"
      Height          =   315
      Left            =   3840
      TabIndex        =   5
      Top             =   2880
      Width           =   2175
      _ExtentX        =   3836
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "idTrasportatore"
      BoundColumn     =   "idTrasportatore"
      Text            =   " "
   End
   Begin MSAdodcLib.Adodc AdoMovimenti 
      Height          =   375
      Left            =   6840
      Top             =   6480
      Visible         =   0   'False
      Width           =   2535
      _ExtentX        =   4471
      _ExtentY        =   661
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   2
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   $"frmMovimenti.frx":4D81
      OLEDBString     =   $"frmMovimenti.frx":4FC1
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "Movimenti"
      Caption         =   " "
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSDataListLib.DataCombo dtcDepositi 
      Bindings        =   "frmMovimenti.frx":5201
      DataField       =   "idDeposito"
      DataMember      =   "qryMovCarico"
      DataSource      =   "deDistribuzioni"
      Height          =   315
      Left            =   3840
      TabIndex        =   3
      Top             =   2280
      Width           =   2175
      _ExtentX        =   3836
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "idDeposito"
      BoundColumn     =   "idDeposito"
      Text            =   " "
      Object.DataMember      =   "qrygesDepositi"
   End
   Begin MSAdodcLib.Adodc adoDepositi 
      Height          =   375
      Left            =   6840
      Top             =   5760
      Visible         =   0   'False
      Width           =   2535
      _ExtentX        =   4471
      _ExtentY        =   661
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   2
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   $"frmMovimenti.frx":524C
      OLEDBString     =   $"frmMovimenti.frx":548C
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "Depositi"
      Caption         =   " "
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin VB.TextBox txtDataMovimento 
      DataField       =   "dataMovimento"
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "d/MM/yyyy"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   1040
         SubFormatType   =   3
      EndProperty
      DataMember      =   "qryMovCarico"
      DataSource      =   "deDistribuzioni"
      Height          =   285
      Left            =   3840
      TabIndex        =   1
      Text            =   " "
      Top             =   1680
      Width           =   2175
   End
   Begin VB.Label Label20 
      Caption         =   "ID. MERCE"
      Height          =   375
      Left            =   1440
      TabIndex        =   19
      Top             =   6480
      Width           =   2175
   End
   Begin VB.Label Label18 
      Caption         =   "QUANTITA' CARICO"
      Height          =   375
      Left            =   1440
      TabIndex        =   17
      Top             =   5280
      Width           =   2175
   End
   Begin VB.Label Label17 
      Caption         =   "ORA"
      Height          =   255
      Left            =   1440
      TabIndex        =   15
      Top             =   4680
      Width           =   2175
   End
   Begin VB.Label Label4 
      Caption         =   "ID. FORNITORE"
      Height          =   375
      Left            =   1440
      TabIndex        =   6
      Top             =   3480
      Width           =   2175
   End
   Begin VB.Label Label3 
      Caption         =   "ID. TRASPORTATORE"
      Height          =   375
      Left            =   1440
      TabIndex        =   4
      Top             =   2880
      Width           =   2175
   End
   Begin VB.Label Label2 
      Caption         =   "ID. DEPOSITO"
      Height          =   375
      Index           =   0
      Left            =   1440
      TabIndex        =   2
      Top             =   2280
      Width           =   2175
   End
   Begin VB.Label Label1 
      Caption         =   "DATA MOVIMENTO"
      Height          =   375
      Left            =   1440
      TabIndex        =   0
      Top             =   1680
      Width           =   2175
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
         Index           =   5
         Shortcut        =   {F6}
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
         Caption         =   "Gestione Distribuzione"
         Index           =   9
         Shortcut        =   {F12}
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
         Shortcut        =   +{F2}
      End
      Begin VB.Menu mnuAnagrafiche 
         Caption         =   "Depositi"
         Index           =   2
         Shortcut        =   +{F3}
      End
      Begin VB.Menu mnuAnagrafiche 
         Caption         =   "Fornitori"
         Index           =   3
         Shortcut        =   +{F4}
      End
      Begin VB.Menu mnuAnagrafiche 
         Caption         =   "Merci"
         Index           =   4
         Shortcut        =   +{F6}
      End
      Begin VB.Menu mnuAnagrafiche 
         Caption         =   "Movimenti"
         Index           =   5
         Shortcut        =   +{F7}
      End
      Begin VB.Menu mnuAnagrafiche 
         Caption         =   "Personale"
         Index           =   6
         Shortcut        =   +{F8}
      End
      Begin VB.Menu mnuAnagrafiche 
         Caption         =   "Trasporto"
         Index           =   7
         Shortcut        =   +{F9}
      End
   End
   Begin VB.Menu mStampe 
      Caption         =   "Stampe"
      Begin VB.Menu mnuStampe 
         Caption         =   "Clienti"
         Index           =   1
         Shortcut        =   ^{F2}
      End
      Begin VB.Menu mnuStampe 
         Caption         =   "Depositi"
         Index           =   2
         Shortcut        =   ^{F3}
      End
      Begin VB.Menu mnuStampe 
         Caption         =   "Fornitori"
         Index           =   3
         Shortcut        =   ^{F4}
      End
      Begin VB.Menu mnuStampe 
         Caption         =   "Merci"
         Index           =   4
         Shortcut        =   ^{F6}
      End
      Begin VB.Menu mnuStampe 
         Caption         =   "Movimenti"
         Index           =   5
         Shortcut        =   ^{F7}
      End
      Begin VB.Menu mnuStampe 
         Caption         =   "Personale"
         Index           =   6
         Shortcut        =   ^{F8}
      End
      Begin VB.Menu mnuStampe 
         Caption         =   "Trasporto"
         Index           =   7
         Shortcut        =   ^{F9}
      End
   End
   Begin VB.Menu mEsci 
      Caption         =   "Esci"
      Begin VB.Menu mnuFine 
         Caption         =   "Fine"
         Index           =   1
         Shortcut        =   {F11}
      End
   End
End
Attribute VB_Name = "frmMovimenti"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdAggiornaGiacenze_Click()
Dim recGiacenza As New ADODB.Recordset
Dim sqlGiacenza As String
sqlGiacenza = "Select * from depositi where idDeposito = " & dtcDepositi.Text
Set recGiacenza = New ADODB.Recordset
recGiacenza.Open sqlGiacenza, deDistribuzioni.cnDistribuzioni.ConnectionString, adOpenDynamic, adLockOptimistic
If recGiacenza.EOF = False Then
 If IsNumeric(txtCarico.Text) = True Then
   If Val(txtCarico.Text) > 0 Then
      recGiacenza.Fields!giacenza = recGiacenza.Fields!giacenza + Val(txtCarico.Text)
 
   End If
   recGiacenza.Update
   MsgBox "Giacenza aggiornata", vbInformation
   
  Else
   MsgBox "Quantità di carico devono essere numeriche ", vbExclamation
 End If
Else
   MsgBox "Codice deposito inesistente. Scegliere un codice esistente ", vbExclamation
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
    risp = MsgBox("Sei sicuro di voler eliminare il record? ", vbYesNoCancel)
    If risp = vbYes Then
       deDistribuzioni.rsqryMovCarico.Delete adAffectCurrent
       deDistribuzioni.rsqryMovCarico.MoveLast
       MsgBox "Record eliminato ", vbInformation
       
    ElseIf risp = vbNo Or risp = vbCancel Then
       Exit Sub
    End If
    
    
End Sub

Private Sub cmdModifica_Click()
 
deDistribuzioni.rsqryMovCarico.Update
MsgBox "Record modificato!", vbInformation

End Sub

Private Sub cmdPrecedente_Click()
deDistribuzioni.rsqryMovCarico.MovePrevious
If deDistribuzioni.rsqryMovCarico.BOF Then
   deDistribuzioni.rsqryMovCarico.MoveNext
End If


End Sub

Private Sub cmdPrimo_Click()
 
deDistribuzioni.rsqryMovCarico.MoveFirst
 

End Sub

Private Sub cmdStampaBolla_Click()
' Dividere tra movimenti di carico e movimenti di scarico

Dim recBolleFornitori As New ADODB.Recordset
Dim recMerci As New ADODB.Recordset
Dim sqlBolleFornitore As String
Dim sqlMerci As String
Dim imponibile As Integer
Dim sqlBolleClienti As String
Dim recBolleClienti As New ADODB.Recordset
Dim testata As String
Close #1

Open App.Path & "\StampaBolle.txt" For Output Access Write As #1
Set recBolle = New ADODB.Recordset
If dtcFornitore.Text <> "" Then
   sqlBolleFornitore = "SELECT * FROM Fornitori where idFornitore = " & dtcFornitore.Text
   Set recBolleFornitore = New ADODB.Recordset
   recBolleFornitori.Open sqlBolleFornitore, deDistribuzioni.cnDistribuzioni, adLockOptimistic, adLockReadOnly
   Print #1, recBolleFornitori.Fields!ragSocFornitore & vbCrLf
   Print #1, recBolleFornitori.Fields!indFornitore & vbCrLf
   Print #1, recBolleFornitori.Fields!cittaFornitore & vbCrLf
End If

 

   testata = Left("N. Pezzi " & Space(10), 10) & Left("Des. Merce" & Space(10), 10) & Left("Prz. Unitario" & Space(10), 10) & Left("Perc. Iva" & Space(10), 10) & Left("Imponibile" & Space(10), 10)
   Print #1, testata
   
   If Val(txtCarico.Text) > 0 Then
      testata = deDistribuzioni.rsqryMovCarico.Fields!quant_carico & Space(10)
   End If
   
      sqlMerci = "Select * from merci where idMerce = " & dtcMerce.Text
      
      Set recMerci = New ADODB.Recordset
          recMerci.Open sqlMerci, deDistribuzioni.cnDistribuzioni, adOpenDynamic, adLockOptimistic
          If recMerci.EOF = False Then
          
             testata = testata & Left(recMerci.Fields!desMerce & Space(10), 10)
             testata = testata & Left(recMerci.Fields!przUnitario & Space(10), 10)
             testata = testata & Left(recMerci.Fields!percIva & Space(10), 10)
          Else
             MsgBox ("Merce Inesistente ")
             Exit Sub
          End If
          
          If deDistribuzioni.rsqryMovCarico.Fields!quant_carico > 0 Then
             imponibile = deDistribuzioni.rsqryMovCarico.Fields!quant_carico * Val(recMerci.Fields!przUnitario)
          End If
          
          testata = testata & imponibile
          Print #1, testata
          If recBolleFornitori.State = adStateOpen Then
             recBolleFornitori.Close
              Set recBolleFornitori = Nothing
        
          End If
          
          recMerci.Close
         
          
          Set recMerci = Nothing
          MsgBox "Stampa Bolla Carico Completata: la bolla è in A:\Distribuzioni\StampaBolle.txt", vbExclamation
          
   Close #1
   
End Sub

Private Sub cmdSuccessivo_Click()
deDistribuzioni.rsqryMovCarico.MoveNext
If deDistribuzioni.rsqryMovCarico.EOF Then
   deDistribuzioni.rsqryMovCarico.MovePrevious
End If

End Sub

Private Sub cmdUltimo_Click()
 
deDistribuzioni.rsqryMovCarico.MoveLast
End Sub

 

Private Sub dtcMerce_Change()
Call abilita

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
                        Load frmGiacenze
                             frmGiacenze.Show
                   Case Is = 5
                        Load FRMmERCI
                             FRMmERCI.Show
                   Case Is = 6
                        Load frmPersonale
                             frmPersonale.Show
                   Case Is = 7
                        Load frmTrasporto
                             frmTrasporto.Show
                   Case Is = 8
                        Load frmStampaBolle
                             frmStampaBolle.Show
                   Case Is = 9
                        Load frmGestioneDistribuzione
                             frmGestioneDistribuzione.Show
                   Case Is = 10
                        Load frmControlloGiacenze
                             frmControlloGiacenze.Show
               End Select
               



End Sub

Private Sub mnuFine_Click(Index As Integer)
            Unload Me
            End
            
End Sub

Private Sub disabilita()
cmdElimina.Enabled = False
cmdModifica.Enabled = False
cmdPrimo.Enabled = False
cmdPrecedente.Enabled = False
cmdSuccessivo.Enabled = False
cmdUltimo.Enabled = False
cmdAggiornaGiacenze.Enabled = False
cmdStampaBolla.Enabled = False
End Sub

Private Sub abilita()
cmdElimina.Enabled = True
cmdModifica.Enabled = True
cmdPrimo.Enabled = True
cmdPrecedente.Enabled = True
cmdSuccessivo.Enabled = True
cmdUltimo.Enabled = True
cmdAggiornaGiacenze.Enabled = True
cmdStampaBolla.Enabled = True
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
                        stampe.stampa_movimenti
                   Case Is = 6
                        stampe.stampa_personale
                   Case Is = 7
                        stampe.stampa_trasporto
            End Select
End Sub

Private Sub Pic_stampa_Click(Index As Integer)
            Select Case Index
                   Case Is = 0
                        stampe.stampa_fornitori
                   Case Is = 1
                        stampe.stampa_Clienti
                   Case Is = 2
                        stampe.stampa_Depositi
                   Case Is = 3
                        stampe.stampa_merci
                   Case Is = 4
                        stampe.stampa_movimenti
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
                        Load frmClienti
                             frmClienti.Show
                   Case Is = 3
                        Load frmFornitori
                             frmFornitori.Show
                   
                   Case Is = 2
                        Load FRMmERCI
                             FRMmERCI.Show
                   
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
                        Load FrmElencoStampe
                             FrmElencoStampe.Show
                             
                   Case Is = 5
                        Load frmControlloGiacenze
                             frmControlloGiacenze.Show
                   Case Is = 9
                        Unload Me
                        End
                         
              End Select
              
End Sub
 
 


 


 

Private Sub txtOra_GotFocus()
txtOra.Text = Time()

End Sub

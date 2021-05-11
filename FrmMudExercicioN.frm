VERSION 5.00
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form FrmMudExerc 
   BorderStyle     =   0  'None
   Caption         =   "Mudança de Exercício"
   ClientHeight    =   5070
   ClientLeft      =   1695
   ClientTop       =   2430
   ClientWidth     =   7155
   Icon            =   "FrmMudExercicio.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5070
   ScaleWidth      =   7155
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin Threed.SSPanel panProgresso 
      Height          =   915
      Left            =   1080
      TabIndex        =   0
      Top             =   1680
      Visible         =   0   'False
      Width           =   5055
      _Version        =   65536
      _ExtentX        =   8916
      _ExtentY        =   1614
      _StockProps     =   15
      BackColor       =   13160660
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Begin ComctlLib.ProgressBar prgProgresso 
         Height          =   315
         Left            =   180
         TabIndex        =   2
         Top             =   420
         Width           =   4695
         _ExtentX        =   8281
         _ExtentY        =   556
         _Version        =   327682
         Appearance      =   0
      End
      Begin VB.Label Label4 
         Caption         =   "Realizando fechamento do exercício, aguarde..."
         Height          =   195
         Left            =   180
         TabIndex        =   1
         Top             =   180
         Width           =   4695
      End
   End
   Begin Threed.SSPanel panFecharExercicio 
      Align           =   1  'Align Top
      Height          =   5070
      Left            =   0
      TabIndex        =   3
      Top             =   0
      Width           =   7155
      _Version        =   65536
      _ExtentX        =   12621
      _ExtentY        =   8943
      _StockProps     =   15
      BackColor       =   14737632
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Begin VB.Frame FraTipoEncerramento 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Tipo de Encerramento"
         Height          =   510
         Left            =   90
         TabIndex        =   23
         Top             =   495
         Width           =   6990
         Begin VB.OptionButton OptContasIntervalo 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Por Contas do Intervalo"
            Height          =   240
            Left            =   4005
            TabIndex        =   25
            Top             =   225
            Width           =   2175
         End
         Begin VB.OptionButton OptTodasContas 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Todas as Contas de Resultado"
            Height          =   240
            Left            =   720
            TabIndex        =   24
            Top             =   225
            Value           =   -1  'True
            Width           =   2580
         End
      End
      Begin VB.Frame FraEscopo 
         BackColor       =   &H00E0E0E0&
         Height          =   2355
         Left            =   90
         TabIndex        =   14
         Top             =   2205
         Width           =   6990
         Begin VB.TextBox TxtHistorico2 
            Height          =   330
            Left            =   810
            TabIndex        =   28
            Top             =   1890
            Width           =   6090
         End
         Begin VB.TextBox TxtHistorico1 
            Height          =   330
            Left            =   810
            TabIndex        =   26
            Top             =   810
            Width           =   6090
         End
         Begin Threed.SSCommand CmdLimparRD 
            Height          =   330
            Left            =   6510
            TabIndex        =   15
            Top             =   410
            Width           =   375
            _Version        =   65536
            _ExtentX        =   661
            _ExtentY        =   582
            _StockProps     =   78
            MouseIcon       =   "FrmMudExercicio.frx":2AFA
            Picture         =   "FrmMudExercicio.frx":2F4C
         End
         Begin MSMask.MaskEdBox MskcontaRD 
            Height          =   330
            Left            =   90
            TabIndex        =   16
            Top             =   410
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   582
            _Version        =   393216
            PromptInclude   =   0   'False
            MaxLength       =   7
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            PromptChar      =   "_"
         End
         Begin Threed.SSCommand CmdLimparLP 
            Height          =   330
            Left            =   6510
            TabIndex        =   17
            Top             =   1485
            Width           =   375
            _Version        =   65536
            _ExtentX        =   661
            _ExtentY        =   582
            _StockProps     =   78
            MouseIcon       =   "FrmMudExercicio.frx":305E
            Picture         =   "FrmMudExercicio.frx":34B0
         End
         Begin MSMask.MaskEdBox MskcontaLP 
            Height          =   330
            Left            =   90
            TabIndex        =   18
            Top             =   1485
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   582
            _Version        =   393216
            PromptInclude   =   0   'False
            MaxLength       =   7
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            PromptChar      =   "_"
         End
         Begin MSDataListLib.DataCombo CboContasRD 
            Bindings        =   "FrmMudExercicio.frx":35C2
            Height          =   330
            Left            =   990
            TabIndex        =   19
            Top             =   410
            Width           =   5475
            _ExtentX        =   9657
            _ExtentY        =   582
            _Version        =   393216
            Style           =   2
            ListField       =   "desccombo"
            BoundColumn     =   "plco_cd_codreduzido"
            Text            =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Courier New"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin MSDataListLib.DataCombo CboContasLP 
            Bindings        =   "FrmMudExercicio.frx":35DB
            Height          =   330
            Left            =   990
            TabIndex        =   20
            Top             =   1485
            Width           =   5475
            _ExtentX        =   9657
            _ExtentY        =   582
            _Version        =   393216
            Style           =   2
            ListField       =   "desccombo"
            BoundColumn     =   "plco_cd_codreduzido"
            Text            =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Courier New"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin MSAdodcLib.Adodc DatContaRD 
            Height          =   330
            Left            =   1935
            Top             =   360
            Visible         =   0   'False
            Width           =   2415
            _ExtentX        =   4260
            _ExtentY        =   582
            ConnectMode     =   0
            CursorLocation  =   3
            IsolationLevel  =   -1
            ConnectionTimeout=   15
            CommandTimeout  =   30
            CursorType      =   3
            LockType        =   3
            CommandType     =   8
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
            Connect         =   ""
            OLEDBString     =   ""
            OLEDBFile       =   ""
            DataSourceName  =   ""
            OtherAttributes =   ""
            UserName        =   ""
            Password        =   ""
            RecordSource    =   ""
            Caption         =   "DatContaRD"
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
         Begin MSAdodcLib.Adodc DatContaLP 
            Height          =   330
            Left            =   1935
            Top             =   1425
            Visible         =   0   'False
            Width           =   2400
            _ExtentX        =   4233
            _ExtentY        =   582
            ConnectMode     =   0
            CursorLocation  =   3
            IsolationLevel  =   -1
            ConnectionTimeout=   15
            CommandTimeout  =   30
            CursorType      =   3
            LockType        =   3
            CommandType     =   8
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
            Connect         =   ""
            OLEDBString     =   ""
            OLEDBFile       =   ""
            DataSourceName  =   ""
            OtherAttributes =   ""
            UserName        =   ""
            Password        =   ""
            RecordSource    =   ""
            Caption         =   "DatContaLP"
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
         Begin VB.Label LblHistorico2 
            BackStyle       =   0  'Transparent
            Caption         =   "Histórico:"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   90
            TabIndex        =   29
            Top             =   1935
            Width           =   705
         End
         Begin VB.Label LblHistorico1 
            BackStyle       =   0  'Transparent
            Caption         =   "Histórico:"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   90
            TabIndex        =   27
            Top             =   855
            Width           =   705
         End
         Begin VB.Label LblContaPL 
            BackStyle       =   0  'Transparent
            Caption         =   "Conta de Lucro ou Prejuizo:"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   90
            TabIndex        =   22
            Top             =   1260
            Width           =   2055
         End
         Begin VB.Label LblConta 
            BackStyle       =   0  'Transparent
            Caption         =   "Contrapartida das Contas de Receita e Despesa:"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   90
            TabIndex        =   21
            Top             =   180
            Width           =   3645
         End
      End
      Begin VB.Frame FraContas 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Intervalo de Contas para Encerramento"
         Enabled         =   0   'False
         Height          =   1140
         Left            =   90
         TabIndex        =   7
         Top             =   1035
         Width           =   6990
         Begin Threed.SSCommand CmdLimparContaInicio 
            Height          =   330
            Left            =   6510
            TabIndex        =   8
            Top             =   270
            Width           =   375
            _Version        =   65536
            _ExtentX        =   661
            _ExtentY        =   582
            _StockProps     =   78
            MouseIcon       =   "FrmMudExercicio.frx":35F4
            Picture         =   "FrmMudExercicio.frx":3A46
         End
         Begin MSMask.MaskEdBox MskContaInicio 
            Height          =   330
            Left            =   90
            TabIndex        =   9
            Top             =   270
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   582
            _Version        =   393216
            PromptInclude   =   0   'False
            MaxLength       =   7
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            PromptChar      =   "_"
         End
         Begin MSDataListLib.DataCombo CboContasInicio 
            Bindings        =   "FrmMudExercicio.frx":3B58
            Height          =   330
            Left            =   990
            TabIndex        =   10
            Top             =   270
            Width           =   5475
            _ExtentX        =   9657
            _ExtentY        =   582
            _Version        =   393216
            Style           =   2
            ListField       =   "desccombo"
            BoundColumn     =   "plco_cd_codreduzido"
            Text            =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Courier New"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCommand CmdLimparContaFim 
            Height          =   330
            Left            =   6510
            TabIndex        =   11
            Top             =   675
            Width           =   375
            _Version        =   65536
            _ExtentX        =   661
            _ExtentY        =   582
            _StockProps     =   78
            MouseIcon       =   "FrmMudExercicio.frx":3B75
            Picture         =   "FrmMudExercicio.frx":3FC7
         End
         Begin MSMask.MaskEdBox MskContaFim 
            Height          =   330
            Left            =   90
            TabIndex        =   12
            Top             =   675
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   582
            _Version        =   393216
            PromptInclude   =   0   'False
            MaxLength       =   7
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            PromptChar      =   "_"
         End
         Begin MSDataListLib.DataCombo CboContasFim 
            Bindings        =   "FrmMudExercicio.frx":40D9
            Height          =   330
            Left            =   990
            TabIndex        =   13
            Top             =   675
            Width           =   5475
            _ExtentX        =   9657
            _ExtentY        =   582
            _Version        =   393216
            Style           =   2
            ListField       =   "desccombo"
            BoundColumn     =   "plco_cd_codreduzido"
            Text            =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Courier New"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin MSAdodcLib.Adodc DatContaFim 
            Height          =   330
            Left            =   2205
            Top             =   630
            Visible         =   0   'False
            Width           =   2400
            _ExtentX        =   4233
            _ExtentY        =   582
            ConnectMode     =   0
            CursorLocation  =   3
            IsolationLevel  =   -1
            ConnectionTimeout=   15
            CommandTimeout  =   30
            CursorType      =   3
            LockType        =   3
            CommandType     =   8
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
            Connect         =   ""
            OLEDBString     =   ""
            OLEDBFile       =   ""
            DataSourceName  =   ""
            OtherAttributes =   ""
            UserName        =   ""
            Password        =   ""
            RecordSource    =   ""
            Caption         =   "DatContaFim"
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
         Begin MSAdodcLib.Adodc DatContaInicio 
            Height          =   330
            Left            =   2205
            Top             =   225
            Visible         =   0   'False
            Width           =   2400
            _ExtentX        =   4233
            _ExtentY        =   582
            ConnectMode     =   0
            CursorLocation  =   3
            IsolationLevel  =   -1
            ConnectionTimeout=   15
            CommandTimeout  =   30
            CursorType      =   3
            LockType        =   3
            CommandType     =   8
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
            Connect         =   ""
            OLEDBString     =   ""
            OLEDBFile       =   ""
            DataSourceName  =   ""
            OtherAttributes =   ""
            UserName        =   ""
            Password        =   ""
            RecordSource    =   ""
            Caption         =   "DatContaInicio"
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
      End
      Begin VB.CommandButton CmdConfirma 
         Caption         =   "Confirmar"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   4500
         TabIndex        =   5
         Top             =   4650
         Width           =   1215
      End
      Begin VB.CommandButton CmdCancelar 
         Caption         =   "Cancelar"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   5835
         TabIndex        =   4
         Top             =   4650
         Width           =   1215
      End
      Begin VB.Label lblAnoExercicio 
         BackStyle       =   0  'Transparent
         Caption         =   "Mês/Ano"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   180
         TabIndex        =   6
         Top             =   180
         Width           =   5535
      End
   End
End
Attribute VB_Name = "FrmMudExerc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private XFI_ANO As Integer

Property Get Ano() As Integer
  Ano = XFI_ANO
End Property

Property Let Ano(Valor As Integer)
  XFI_ANO = Valor
End Property

Private Sub CboContasFim_Change()
  If CboContasFim.Text <> "" Then
    DatContaFim.Recordset.bookmark = CboContasFim.SelectedItem
    MskcontaFim.Text = CboContasFim.BoundText
  End If
End Sub


Private Sub CboContasInicio_Change()
  If CboContasInicio.Text <> "" Then
    DatContaInicio.Recordset.bookmark = CboContasInicio.SelectedItem
    MskContaInicio.Text = CboContasInicio.BoundText
  End If
End Sub


Private Sub CboContasLP_Change()
  If CboContasLP.Text <> "" Then
    DatContaLP.Recordset.bookmark = CboContasLP.SelectedItem
    MskcontaLP.Text = CboContasLP.BoundText
  End If
End Sub

Private Sub CboContasRD_Change()
  If CboContasRD.Text <> "" Then
    DatContaRD.Recordset.bookmark = CboContasRD.SelectedItem
    MskcontaRD.Text = CboContasRD.BoundText
  End If
End Sub

Private Sub CmdCancelar_Click()
  XGB_RESPOSTA = False
  Unload Me
End Sub

Private Sub CmdLimparContaFim_Click()
  CboContasFim.BoundText = 0
  CboContasFim.Text = ""
  MskcontaFim = ""
End Sub

Private Sub CmdLimparContaInicio_Click()
  CboContasInicio.BoundText = 0
  CboContasInicio.Text = ""
  MskContaInicio = ""
End Sub

Private Sub CmdLimparLP_Click()
  CboContasLP.BoundText = 0
  CboContasLP.Text = ""
  MskcontaLP = ""
End Sub

Private Sub CmdLimparRD_Click()
  CboContasRD.BoundText = 0
  CboContasRD.Text = ""
  MskcontaRD = ""
End Sub

Private Sub Form_Load()
  
  subConectarControleDadosNV DatContaInicio, _
    "SELECT * FROM ConsGENPCcombo_CodEst " & _
    "WHERE empr_cd_empresa = " & PCodEmpresa & _
    "  AND plco_tx_tipo = 'A' " & _
    "  AND (natu_cd_natureza = 3 OR natu_cd_Natureza = 4) " & _
    "ORDER BY plco_cd_estruturado", _
    Estatico
  
  subConectarControleDadosNV DatContaFim, _
    "SELECT * FROM ConsGENPCcombo_CodEst " & _
    "WHERE empr_cd_empresa = " & PCodEmpresa & _
    "  AND plco_tx_tipo = 'A' " & _
    "  AND (natu_cd_natureza = 3 OR natu_cd_Natureza = 4) " & _
    "ORDER BY plco_cd_estruturado", _
    Estatico
    
  subConectarControleDadosNV DatContaRD, _
    "SELECT * FROM ConsGENPCcombo_CodEst " & _
    "WHERE empr_cd_empresa = " & PCodEmpresa & _
    "  AND plco_tx_tipo = 'A' " & _
    "  AND natu_cd_natureza <> 3 AND natu_cd_Natureza <> 4 " & _
    "ORDER BY plco_cd_estruturado", _
    Estatico
  
  subConectarControleDadosNV DatContaLP, "SELECT * FROM ConsGENPCcombo_CodEst " & _
    "WHERE empr_cd_empresa = " & PCodEmpresa & _
    "  AND plco_tx_tipo = 'A' " & _
    "  AND natu_cd_natureza <> 3 AND natu_cd_Natureza <> 4 " & _
    "ORDER BY plco_cd_estruturado", _
    Estatico
    
  lblAnoExercicio.Caption = "Fechamento do Exercício " & Me.Ano
End Sub

Private Sub MaskEdBox1_Change()

End Sub



Private Sub MskcontaFim_LostFocus()
  If MskcontaFim.Text <> "" Then
    CboContasFim.BoundText = MskcontaFim.Text
    If CboContasFim.Text = "" Then
      MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
      MskcontaFim.SetFocus
    End If
  End If
End Sub


Private Sub MskContaInicio_LostFocus()
  If MskContaInicio.Text <> "" Then
    CboContasInicio.BoundText = MskContaInicio.Text
    If CboContasInicio.Text = "" Then
      MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
      MskContaInicio.SetFocus
    End If
  End If
End Sub

Private Sub MskcontaLP_LostFocus()
  If MskcontaLP.Text <> "" Then
    CboContasLP.BoundText = MskcontaLP.Text
    If CboContasLP.Text = "" Then
      MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
      MskcontaLP.SetFocus
    End If
  End If
End Sub

Private Sub MskcontaRD_LostFocus()
  If MskcontaRD.Text <> "" Then
    CboContasRD.BoundText = MskcontaRD.Text
    If CboContasRD.Text = "" Then
      MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
      MskcontaRD.SetFocus
    End If
  End If
End Sub

Private Sub CmdConfirma_Anterior_Click()
  Dim XLO_RSCONTAS As ADODB.Recordset, XLO_RSLANC As ADODB.Recordset
  Dim XLF_Saldo As Currency, XLF_SaldoTotal As Currency
  Dim XLI_NrLote As Integer, XLI_CodLan As Integer
  Dim XLD_DATA As Date

  ' ------- Validação de Campos Obrigatórios -----------------
  If (CboContasRD.Text = "") Then
    MsgBox "Você deve atribuir uma Conta de Contrapartida", vbCritical, "Erro"
    CboContasRD.SetFocus
    Exit Sub
  End If

  If (CboContasLP.Text = "") Then
    MsgBox "Você deve atribuir uma Conta de Lucro ou Prejuízo", vbCritical, "Erro"
    CboContasLP.SetFocus
    Exit Sub
  End If
  
  If (CboContasLP.Text = CboContasRD.Text) Then
    MsgBox "A Conta de Lucro ou Prejuízo deve ser diferente da de Contrapartida", vbCritical, "Erro"
    CboContasRD.SetFocus
    Exit Sub
  End If
  ' -------- fim da Validação ------------------------------
  
  panProgresso.Visible = True
  panProgresso.Refresh
  
  XLD_DATA = DateSerial(Me.Ano, 12, 31)
  On Error GoTo Erro
  
  '------------------------------------------------
  Conexao.BeginTrans
  
  'Abre o mês de dezembro para inserir os lançamentos de fechamento do exercicio
  Conexao.Execute _
    "UPDATE Fechamento SET fech_tx_status = 'A' " & _
    "WHERE fech_dt_mes = " & FunNuloData(funPrimeiroDiaMes(XLD_DATA), NomeSgbd) & _
    "  AND empr_cd_empresa = " & PCodEmpresa

  'Contas de Receita e despesa para calculo de saldo
  Set XLO_RSCONTAS = ConexaoRelatorio.Execute( _
    "SELECT " & _
    "  planocontas.plco_cd_conta," & _
    "  centroresultados.cere_cd_pcr," & _
    "  debito = (sum(" & _
    "    CASE WHEN ((lancamentos.plco_cd_Debito = planocontas.plco_cd_Conta)" & _
    "      AND (lancamentos.cere_cd_pcrdebitar = centroresultados.cere_cd_pcr))" & _
    "    THEN lancamentos.lanc_vl_valor" & _
    "    ELSE 0 END" & _
    "  ))," & _
    "  credito = (sum(" & _
    "    CASE WHEN ((lancamentos.plco_cd_credito = planocontas.plco_cd_Conta)" & _
    "      AND (lancamentos.cere_cd_pcrcreditar = centroresultados.cere_cd_pcr))" & _
    "    THEN lancamentos.lanc_vl_valor" & _
    "    ELSE 0 END" & _
    "  )) " & _
    "FROM lancamentos , planocontas, centroresultados " & _
    "WHERE ((lancamentos.plco_cd_debito = planocontas.plco_cd_conta" & _
    "  AND lancamentos.cere_cd_pcrdebitar = centroresultados.cere_cd_pcr)" & _
    "  OR (lancamentos.plco_cd_credito = planocontas.plco_cd_conta" & _
    "  AND lancamentos.cere_cd_pcrcreditar = centroresultados.cere_cd_pcr))" & _
    "  AND (planocontas.natu_cd_natureza = 3 OR planocontas.natu_cd_natureza = 4) " & _
    "  AND lancamentos.lanc_dt_data <= " & FunNuloData(XLD_DATA, NomeSgbd) & " " & _
    "GROUP BY planocontas.plco_cd_conta, centroresultados.cere_cd_pcr " & _
    "ORDER BY planocontas.plco_cd_conta, centroresultados.cere_cd_pcr")
  
  'Definindo o tamanho da barra de progresso
  prgProgresso.Max = XLO_RSCONTAS.RecordCount
  prgProgresso.Value = 1
  
  'Lançamentos da mudança de exercicio
  SubQOpenRecordset XLO_RSLANC, _
    "SELECT * FROM lancamentos WHERE lanc_cd_lanc = -1 " & _
    "AND lanc_dt_Data < " & XLD_DATA & _
    "AND empr_cd_Empresa = " & PCodEmpresa, Dinamico
  
  'Adição dos saldos das contas de receita e despesa na conta de contrapartida
  'Esta conta deve ser alterada para conta temporária inexistente no plano de contas.
  XLO_RSCONTAS.MoveFirst
  XLI_NrLote = (FunDefinirUltimoLote(XLD_DATA))
  'XLI_NrLote = FunDefinirNumeroLote(XLD_DATA) + 1
  XLI_CodLan = funDefinirCodigoLanc(XLD_DATA, XLI_NrLote)
  Do While (XLO_RSCONTAS.EOF = False)
    XLF_Saldo = XLO_RSCONTAS("Credito").Value - XLO_RSCONTAS("Debito").Value
    If (XLF_Saldo <> 0) Then
      XLO_RSLANC.AddNew
      If (XLF_Saldo > 0) Then
        'Saldo positivo debita na conta atual e credita na conta de contrapartida
        XLO_RSLANC("plco_cd_Credito").Value = DatContaRD.Recordset("plco_cd_conta").Value 'Contrapartida
        XLO_RSLANC("plco_cd_Debito").Value = XLO_RSCONTAS("plco_cd_Conta").Value 'Conta atual
        XLO_RSLANC("cere_cd_pcrdebitar").Value = XLO_RSCONTAS("cere_cd_pcr").Value
      ElseIf (XLF_Saldo < 0) Then
        'Saldo negativo credita na conta atual e debita na conta de contrapartida
        XLO_RSLANC("plco_cd_Debito").Value = DatContaRD.Recordset.Fields("plco_cd_conta").Value 'Contrapartida
        XLO_RSLANC("plco_cd_credito").Value = XLO_RSCONTAS("plco_cd_Conta").Value 'Conta atual
        XLO_RSLANC("cere_cd_pcrcreditar").Value = XLO_RSCONTAS("cere_cd_pcr").Value
      End If
      XLO_RSLANC("lanc_vl_valor").Value = Abs(XLF_Saldo)
      XLO_RSLANC("lanc_dt_data").Value = XLD_DATA
      XLO_RSLANC("lanc_nr_Lote").Value = XLI_NrLote
      XLO_RSLANC("lanc_cd_Lanc").Value = XLI_CodLan
      XLO_RSLANC("empr_cd_Empresa").Value = PCodEmpresa
      XLO_RSLANC("lanc_tx_historico").Value = "Laçamento referente ao fechamento do exercício de: " & Format(XGD_MESATUAL, "MM/YYYY")
      XLO_RSLANC.Update
      XLF_SaldoTotal = XLF_SaldoTotal + XLF_Saldo
      
      XLI_CodLan = XLI_CodLan + 1
      prgProgresso.Value = prgProgresso.Value + 1
    End If
  XLO_RSCONTAS.MoveNext
  Loop
  
  'Adição do total dos saldos das contas de receita e despesa na conta de lucro ou prejuizo
  'Esta é a única conta que deve ser escolhida pelo usuário e deve ser uma conta do passivo
  If (XLF_SaldoTotal <> 0) Then
    If (XLF_SaldoTotal < 0) Then
      'Saldo negativo debita na conta de lucro ou prejuizo e credita na conta de contrapartida
      XLO_RSLANC.AddNew
      XLO_RSLANC("plco_cd_Debito").Value = DatContaLP.Recordset("plco_cd_conta").Value  'Lucro e Prejuizo
      XLO_RSLANC("plco_cd_Credito").Value = DatContaRD.Recordset("plco_cd_conta").Value 'Contrapartida
    ElseIf (XLF_SaldoTotal > 0) Then
      'Saldo positivo credita na conta de lucro ou prejuizo e debita na conta de contrapartida
      XLO_RSLANC.AddNew
      XLO_RSLANC("plco_cd_Debito").Value = DatContaRD.Recordset("plco_cd_conta").Value  'Contrapartida
      XLO_RSLANC("plco_cd_Credito").Value = DatContaLP.Recordset("plco_cd_conta").Value 'Lucro e Prejuizo
    End If
    XLO_RSLANC("lanc_vl_valor").Value = Abs(XLF_SaldoTotal)
    XLI_NrLote = FunDefinirNumeroLote(XLD_DATA) + 1
    XLI_CodLan = funDefinirCodigoLanc(XLD_DATA, XLI_NrLote)
    XLO_RSLANC("lanc_dt_data").Value = XLD_DATA
    XLO_RSLANC("lanc_nr_Lote").Value = XLI_NrLote
    XLO_RSLANC("lanc_cd_Lanc").Value = XLI_CodLan
    XLO_RSLANC("empr_cd_Empresa").Value = PCodEmpresa
    XLO_RSLANC("lanc_tx_historico").Value = " Laçamento referente ao fechamento do exercício de: " & Format(XGD_MESATUAL, "MM/YYYY")
    XLO_RSLANC.Update
  End If
  
  'Fecha o mês de dezembro
  Conexao.Execute _
    "UPDATE Fechamento SET fech_tx_status = 'F' " & _
    "WHERE fech_dt_mes = " & FunNuloData(funPrimeiroDiaMes(XLD_DATA), NomeSgbd) & _
    "  AND empr_cd_empresa = " & PCodEmpresa
 
  'Define o exercicio atual como fechado
  Conexao.Execute _
    "UPDATE FechamentoExercicio SET " & _
    "feex_tx_status = 'F' " & _
    "WHERE feex_nr_ano = " & Me.Ano & _
    "  AND empr_cd_empresa = " & PCodEmpresa
  Conexao.CommitTrans
  '------------------------------------------------

  MsgBox "Mudança de Exercício efetuada com Sucesso", vbInformation + vbOKOnly, _
    "Termino da Mudança de Exercício"
  XGB_RESPOSTA = True
  Unload Me
  Exit Sub

Erro:
  Conexao.RollbackTrans
  panProgresso.Visible = False
  MsgBox Err.Number & Err.Description, vbCritical, "Erro ao realizar fechamento do exercício"
End Sub

Private Sub CmdConfirma_Click()
  Dim XLO_RSCONTAS As ADODB.Recordset, XLO_RSLANC As ADODB.Recordset
  Dim XLF_Saldo As Currency, XLF_SaldoTotal As Currency
  Dim XLI_NrLote As Integer, XLI_CodLan As Integer
  Dim XLD_DATA As Date
  Dim XLB_ENCERRAEXERC As Boolean

  FraTipoEncerramento.Enabled = False

  ' ------- Validação de Campos Obrigatórios -----------------
  If (CboContasRD.Text = "") Then
      MsgBox "Você deve atribuir uma Conta de Contrapartida", vbCritical, "Erro"
      CboContasRD.SetFocus
      Exit Sub
  End If

  If (CboContasLP.Text = "") Then
      MsgBox "Você deve atribuir uma Conta de Lucro ou Prejuízo", vbCritical, "Erro"
      CboContasLP.SetFocus
      Exit Sub
  End If
  
  If (CboContasLP.Text = CboContasRD.Text) Then
      MsgBox "A Conta de Lucro ou Prejuízo deve ser diferente da de Contrapartida", vbCritical, "Erro"
      CboContasRD.SetFocus
      Exit Sub
  End If
  ' -------- fim da Validação ------------------------------
  
  panProgresso.Visible = True
  panProgresso.Refresh
  
  XLD_DATA = DateSerial(Me.Ano, 12, 31)
  On Error GoTo Erro
  
  '------------------------------------------------
  Conexao.BeginTrans
  
  'Abre o mês de dezembro para inserir os lançamentos de fechamento do exercicio
  Conexao.Execute _
      "UPDATE Fechamento SET fech_tx_status = 'A' " & _
      "WHERE fech_dt_mes = " & FunNuloData(funPrimeiroDiaMes(XLD_DATA), NomeSgbd) & _
      "  AND empr_cd_empresa = " & PCodEmpresa

  XLB_ENCERRAEXERC = False
  If XLB_ENCERRAEXERC = False Then
      'ENCERRAMENTO DE TODAS AS CONTAS DE RESULTADO DE VEZ
      If OptTodasContas.Value = True Then
          XLB_ENCERRAEXERC = True
          'Contas de Receita e despesa para calculo de saldo
          Set XLO_RSCONTAS = ConexaoRelatorio.Execute( _
              "SELECT " & _
              "  planocontas.plco_cd_conta," & _
              "  centroresultados.cere_cd_pcr," & _
              "  debito = (sum(" & _
              "    CASE WHEN ((lancamentos.plco_cd_Debito = planocontas.plco_cd_Conta)" & _
              "      AND (lancamentos.cere_cd_pcrdebitar = centroresultados.cere_cd_pcr))" & _
              "    THEN lancamentos.lanc_vl_valor" & _
              "    ELSE 0 END" & _
              "  ))," & _
              "  credito = (sum(" & _
              "    CASE WHEN ((lancamentos.plco_cd_credito = planocontas.plco_cd_Conta)" & _
              "      AND (lancamentos.cere_cd_pcrcreditar = centroresultados.cere_cd_pcr))" & _
              "    THEN lancamentos.lanc_vl_valor" & _
              "    ELSE 0 END" & _
              "  )) " & _
              "FROM lancamentos , planocontas, centroresultados " & _
              "WHERE ((lancamentos.plco_cd_debito = planocontas.plco_cd_conta" & _
              "  AND lancamentos.cere_cd_pcrdebitar = centroresultados.cere_cd_pcr)" & _
              "  OR (lancamentos.plco_cd_credito = planocontas.plco_cd_conta" & _
              "  AND lancamentos.cere_cd_pcrcreditar = centroresultados.cere_cd_pcr))" & _
              "  AND (planocontas.natu_cd_natureza = 3 OR planocontas.natu_cd_natureza = 4) " & _
              "  AND lancamentos.lanc_dt_data <= " & FunNuloData(XLD_DATA, NomeSgbd) & " " & _
              "GROUP BY planocontas.plco_cd_conta, centroresultados.cere_cd_pcr " & _
              "ORDER BY planocontas.plco_cd_conta, centroresultados.cere_cd_pcr")
      'ENCERRAMENTO DE CONTAS POR INTERVALO
      Else
          'Contas de Receita e despesa para calculo de saldo
          DatContaInicio.Recordset.bookmark = CboContasInicio.SelectedItem
          DatContaFim.Recordset.bookmark = CboContasFim.SelectedItem
          Set XLO_RSCONTAS = ConexaoRelatorio.Execute( _
              "SELECT " & _
              "  planocontas.plco_cd_conta," & _
              "  centroresultados.cere_cd_pcr," & _
              "  debito = (sum(" & _
              "    CASE WHEN ((lancamentos.plco_cd_Debito = planocontas.plco_cd_Conta)" & _
              "      AND (lancamentos.cere_cd_pcrdebitar = centroresultados.cere_cd_pcr))" & _
              "    THEN lancamentos.lanc_vl_valor" & _
              "    ELSE 0 END" & _
              "  ))," & _
              "  credito = (sum(" & _
              "    CASE WHEN ((lancamentos.plco_cd_credito = planocontas.plco_cd_Conta)" & _
              "      AND (lancamentos.cere_cd_pcrcreditar = centroresultados.cere_cd_pcr))" & _
              "    THEN lancamentos.lanc_vl_valor" & _
              "    ELSE 0 END" & _
              "  )) " & _
              "FROM lancamentos , planocontas, centroresultados " & _
              "WHERE ((lancamentos.plco_cd_debito = planocontas.plco_cd_conta" & _
              "  AND lancamentos.cere_cd_pcrdebitar = centroresultados.cere_cd_pcr)" & _
              "  OR (lancamentos.plco_cd_credito = planocontas.plco_cd_conta" & _
              "  AND lancamentos.cere_cd_pcrcreditar = centroresultados.cere_cd_pcr))" & _
              "  AND (planocontas.estrutSM >= '" & DatContaInicio.Recordset.Fields("plco_cd_EstutSM") & "' AND planocontas.estrutSM >= '" & DatContaFim.Recordset.Fields("plco_cd_EstutSM") & "') " & _
              "  AND lancamentos.lanc_dt_data <= " & FunNuloData(XLD_DATA, NomeSgbd) & " " & _
              "GROUP BY planocontas.plco_cd_conta, centroresultados.cere_cd_pcr " & _
              "ORDER BY planocontas.plco_cd_conta, centroresultados.cere_cd_pcr")
              
          'Verificar se ainda existem contas de resultado com saldo > 0
          'Se existir, não permitir lançar o valor de lucro/prejuízo acumulado.
          'senão, liberar o lançamento de lucro/prejuízo acumulado.
      End If
      
      'Definindo o tamanho da barra de progresso
      prgProgresso.Max = XLO_RSCONTAS.RecordCount
      prgProgresso.Value = 1
       
      'Lançamentos da mudança de exercicio
      SubQOpenRecordset XLO_RSLANC, _
          "SELECT * FROM lancamentos WHERE lanc_cd_lanc = -1 " & _
          "AND lanc_dt_Data < " & XLD_DATA & _
          "AND empr_cd_Empresa = " & PCodEmpresa, Dinamico
        
      'Adição dos saldos das contas de receita e despesa na conta de contrapartida
      'Esta conta deve ser alterada para conta temporária inexistente no plano de contas.
      XLO_RSCONTAS.MoveFirst
      XLI_NrLote = (FunDefinirUltimoLote(XLD_DATA))
      'XLI_NrLote = FunDefinirNumeroLote(XLD_DATA) + 1
      XLI_CodLan = funDefinirCodigoLanc(XLD_DATA, XLI_NrLote)
      Do While (XLO_RSCONTAS.EOF = False)
          XLF_Saldo = XLO_RSCONTAS("Credito").Value - XLO_RSCONTAS("Debito").Value
          If (XLF_Saldo <> 0) Then
              XLO_RSLANC.AddNew
              If (XLF_Saldo > 0) Then
                  'Saldo positivo debita na conta atual e credita na conta de contrapartida
                  XLO_RSLANC("plco_cd_Credito").Value = DatContaRD.Recordset("plco_cd_conta").Value 'Contrapartida
                  XLO_RSLANC("plco_cd_Debito").Value = XLO_RSCONTAS("plco_cd_Conta").Value 'Conta atual
                  XLO_RSLANC("cere_cd_pcrdebitar").Value = XLO_RSCONTAS("cere_cd_pcr").Value
              ElseIf (XLF_Saldo < 0) Then
                  'Saldo negativo credita na conta atual e debita na conta de contrapartida
                  XLO_RSLANC("plco_cd_Debito").Value = DatContaRD.Recordset.Fields("plco_cd_conta").Value 'Contrapartida
                  XLO_RSLANC("plco_cd_credito").Value = XLO_RSCONTAS("plco_cd_Conta").Value 'Conta atual
                  XLO_RSLANC("cere_cd_pcrcreditar").Value = XLO_RSCONTAS("cere_cd_pcr").Value
              End If
              XLO_RSLANC("lanc_vl_valor").Value = Abs(XLF_Saldo)
              XLO_RSLANC("lanc_dt_data").Value = XLD_DATA
              XLO_RSLANC("lanc_nr_Lote").Value = XLI_NrLote
              XLO_RSLANC("lanc_cd_Lanc").Value = XLI_CodLan
              XLO_RSLANC("empr_cd_Empresa").Value = PCodEmpresa
              XLO_RSLANC("lanc_tx_historico").Value = "Laçamento referente ao fechamento do exercício de: " & Format(XGD_MESATUAL, "MM/YYYY")
              XLO_RSLANC.Update
              XLF_SaldoTotal = XLF_SaldoTotal + XLF_Saldo
           
              XLI_CodLan = XLI_CodLan + 1
              prgProgresso.Value = prgProgresso.Value + 1
          End If
          XLO_RSCONTAS.MoveNext
      Loop
  End If
  
  If OptTodasContas.Value = True Then
      'Adição do total dos saldos das contas de receita e despesa na conta de lucro ou prejuizo
      'Esta é a única conta que deve ser escolhida pelo usuário e deve ser uma conta do passivo
       If (XLF_SaldoTotal <> 0) Then
          If (XLF_SaldoTotal < 0) Then
              'Saldo negativo debita na conta de lucro ou prejuizo e credita na conta de contrapartida
              XLO_RSLANC.AddNew
              XLO_RSLANC("plco_cd_Debito").Value = DatContaLP.Recordset("plco_cd_conta").Value  'Lucro e Prejuizo
              XLO_RSLANC("plco_cd_Credito").Value = DatContaRD.Recordset("plco_cd_conta").Value 'Contrapartida
          ElseIf (XLF_SaldoTotal > 0) Then
              'Saldo positivo credita na conta de lucro ou prejuizo e debita na conta de contrapartida
              XLO_RSLANC.AddNew
              XLO_RSLANC("plco_cd_Debito").Value = DatContaRD.Recordset("plco_cd_conta").Value  'Contrapartida
              XLO_RSLANC("plco_cd_Credito").Value = DatContaLP.Recordset("plco_cd_conta").Value 'Lucro e Prejuizo
          End If
          XLO_RSLANC("lanc_vl_valor").Value = Abs(XLF_SaldoTotal)
          XLI_NrLote = FunDefinirNumeroLote(XLD_DATA) + 1
          XLI_CodLan = funDefinirCodigoLanc(XLD_DATA, XLI_NrLote)
          XLO_RSLANC("lanc_dt_data").Value = XLD_DATA
          XLO_RSLANC("lanc_nr_Lote").Value = XLI_NrLote
          XLO_RSLANC("lanc_cd_Lanc").Value = XLI_CodLan
          XLO_RSLANC("empr_cd_Empresa").Value = PCodEmpresa
          XLO_RSLANC("lanc_tx_historico").Value = " Laçamento referente ao fechamento do exercício de: " & Format(XGD_MESATUAL, "MM/YYYY")
          XLO_RSLANC.Update
      End If
  End If
  
  'Fecha o mês de dezembro
  Conexao.Execute _
      "UPDATE Fechamento SET fech_tx_status = 'F' " & _
      "WHERE fech_dt_mes = " & FunNuloData(funPrimeiroDiaMes(XLD_DATA), NomeSgbd) & _
      "  AND empr_cd_empresa = " & PCodEmpresa
 
  'Define o exercicio atual como fechado
  Conexao.Execute _
      "UPDATE FechamentoExercicio SET " & _
      "feex_tx_status = 'F' " & _
      "WHERE feex_nr_ano = " & Me.Ano & _
      "  AND empr_cd_empresa = " & PCodEmpresa
  Conexao.CommitTrans
  '------------------------------------------------

  MsgBox "Mudança de Exercício efetuada com Sucesso", vbInformation + vbOKOnly, _
      "Termino da Mudança de Exercício"
  XGB_RESPOSTA = True
  Unload Me
  Exit Sub

Erro:
  Conexao.RollbackTrans
  panProgresso.Visible = False
  MsgBox Err.Number & Err.Description, vbCritical, "Erro ao realizar fechamento do exercício"
End Sub


Private Sub OptContasIntervalo_Click()
    FraContas.Enabled = True
End Sub

Private Sub OptTodasContas_Click()
    FraContas.Enabled = False
End Sub


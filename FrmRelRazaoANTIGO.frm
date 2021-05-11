VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelRazao 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Razão Analítico"
   ClientHeight    =   4305
   ClientLeft      =   1740
   ClientTop       =   2760
   ClientWidth     =   8055
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmRelRazao.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4305
   ScaleWidth      =   8055
   StartUpPosition =   2  'CenterScreen
   Begin Threed.SSPanel PanNumPagina 
      Height          =   690
      Left            =   60
      TabIndex        =   62
      Top             =   3555
      Width           =   5175
      _Version        =   65536
      _ExtentX        =   9128
      _ExtentY        =   1217
      _StockProps     =   15
      BackColor       =   14215660
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Begin VB.Frame FraLivro 
         Caption         =   "Paginação especial para livros (Razão/Diário)"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   600
         Left            =   145
         TabIndex        =   63
         Top             =   0
         Width           =   4830
         Begin VB.TextBox TxtNumPagina 
            Height          =   285
            Left            =   2205
            TabIndex        =   64
            Top             =   225
            Width           =   780
         End
         Begin VB.Label LblNumPagina 
            Caption         =   "Nº da 1ª página:"
            Height          =   240
            Left            =   945
            TabIndex        =   65
            Top             =   270
            Width           =   1230
         End
      End
   End
   Begin VB.Frame fraPeriodoMes 
      Caption         =   "Periodo:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   795
      Left            =   60
      TabIndex        =   30
      Top             =   60
      Width           =   4455
      Begin MSComCtl2.DTPicker dtpPeriodoIni 
         Height          =   315
         Left            =   900
         TabIndex        =   2
         Top             =   300
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "MM/yyyy"
         Format          =   58130435
         UpDown          =   -1  'True
         CurrentDate     =   37575
      End
      Begin MSComCtl2.DTPicker dtpPeriodoFim 
         Height          =   315
         Left            =   2760
         TabIndex        =   3
         Top             =   300
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "MM/yyyy"
         Format          =   58130435
         UpDown          =   -1  'True
         CurrentDate     =   37575
      End
      Begin VB.Label lblFim 
         Alignment       =   1  'Right Justify
         Caption         =   "Fim:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   2340
         TabIndex        =   33
         Top             =   360
         Width           =   315
      End
      Begin VB.Label lblInicio 
         Alignment       =   1  'Right Justify
         Caption         =   "Inicio:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   360
         TabIndex        =   31
         Top             =   360
         Width           =   435
      End
   End
   Begin VB.Frame fraFormato 
      Caption         =   " Formato do Relatório: "
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   795
      Left            =   60
      TabIndex        =   36
      Top             =   60
      Width           =   3375
      Begin VB.OptionButton optLivro 
         Caption         =   "Livro"
         Height          =   195
         Left            =   1920
         TabIndex        =   38
         Top             =   360
         Width           =   1035
      End
      Begin VB.OptionButton optNormal 
         Caption         =   "Normal"
         Height          =   195
         Left            =   540
         TabIndex        =   37
         Top             =   360
         Value           =   -1  'True
         Width           =   1215
      End
   End
   Begin VB.Frame fraPeriodoIF 
      Caption         =   "Periodo"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   795
      Left            =   3540
      TabIndex        =   17
      Top             =   60
      Width           =   4455
      Begin MSComCtl2.DTPicker dtpInicio 
         Height          =   315
         Left            =   780
         TabIndex        =   0
         Top             =   300
         Width           =   1380
         _ExtentX        =   2434
         _ExtentY        =   556
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CustomFormat    =   "MM/yyyy"
         DateIsNull      =   -1  'True
         Format          =   58130433
         CurrentDate     =   37460
      End
      Begin MSComCtl2.DTPicker dtpFim 
         Height          =   315
         Left            =   2820
         TabIndex        =   1
         Top             =   300
         Width           =   1380
         _ExtentX        =   2434
         _ExtentY        =   556
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CustomFormat    =   "MM/yyyy"
         DateIsNull      =   -1  'True
         Format          =   58130433
         CurrentDate     =   37460
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Fim:"
         Height          =   195
         Left            =   2280
         TabIndex        =   21
         Top             =   360
         Width           =   435
      End
      Begin VB.Label LblMA 
         Alignment       =   1  'Right Justify
         Caption         =   "Inicio:"
         Height          =   195
         Left            =   180
         TabIndex        =   19
         Top             =   360
         Width           =   495
      End
   End
   Begin MSAdodcLib.Adodc DatContaFim 
      Height          =   330
      Left            =   2820
      Top             =   2940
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
   Begin MSAdodcLib.Adodc DatContaIni 
      Height          =   330
      Left            =   2820
      Top             =   2520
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
      Caption         =   "DatContaIni"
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
   Begin VB.Frame FraContas 
      Caption         =   "Contas:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2475
      Left            =   60
      TabIndex        =   23
      Top             =   960
      Width           =   7935
      Begin Threed.SSPanel pnlContas 
         Height          =   975
         Left            =   60
         TabIndex        =   24
         Top             =   1440
         Width           =   7815
         _Version        =   65536
         _ExtentX        =   13785
         _ExtentY        =   1720
         _StockProps     =   15
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BorderWidth     =   1
         BevelOuter      =   0
         Begin Threed.SSCommand CmdLimparIni 
            Height          =   330
            Left            =   7440
            TabIndex        =   20
            Top             =   120
            Width           =   345
            _Version        =   65536
            _ExtentX        =   609
            _ExtentY        =   582
            _StockProps     =   78
            MouseIcon       =   "FrmRelRazao.frx":2AFA
            Picture         =   "FrmRelRazao.frx":2F4C
         End
         Begin MSMask.MaskEdBox MskcontaIni 
            Height          =   330
            Left            =   1080
            TabIndex        =   11
            Top             =   120
            Width           =   795
            _ExtentX        =   1402
            _ExtentY        =   582
            _Version        =   393216
            PromptInclude   =   0   'False
            MaxLength       =   7
            PromptChar      =   "_"
         End
         Begin Threed.SSCommand CmdLimparFim 
            Height          =   330
            Left            =   7440
            TabIndex        =   22
            Top             =   540
            Width           =   345
            _Version        =   65536
            _ExtentX        =   609
            _ExtentY        =   582
            _StockProps     =   78
            MouseIcon       =   "FrmRelRazao.frx":305E
            Picture         =   "FrmRelRazao.frx":34B0
         End
         Begin MSMask.MaskEdBox MskcontaFim 
            Height          =   330
            Left            =   1080
            TabIndex        =   13
            Top             =   540
            Width           =   795
            _ExtentX        =   1402
            _ExtentY        =   582
            _Version        =   393216
            PromptInclude   =   0   'False
            MaxLength       =   7
            PromptChar      =   "_"
         End
         Begin MSDataListLib.DataCombo CboContasIni 
            Bindings        =   "FrmRelRazao.frx":35C2
            Height          =   330
            Left            =   1920
            TabIndex        =   12
            Top             =   120
            Width           =   5505
            _ExtentX        =   9710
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
         Begin MSDataListLib.DataCombo CboContasFim 
            Bindings        =   "FrmRelRazao.frx":35DC
            Height          =   330
            Left            =   1920
            TabIndex        =   14
            Top             =   540
            Width           =   5505
            _ExtentX        =   9710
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
         Begin VB.Label LblContaPL 
            Alignment       =   1  'Right Justify
            Caption         =   "Conta Final:"
            Height          =   195
            Left            =   90
            TabIndex        =   26
            Top             =   660
            Width           =   915
         End
         Begin VB.Label LblConta 
            Alignment       =   1  'Right Justify
            Caption         =   "Conta Inicial:"
            Height          =   195
            Left            =   0
            TabIndex        =   25
            Top             =   240
            Width           =   1005
         End
      End
      Begin Threed.SSPanel pnlNivel 
         Height          =   735
         Left            =   60
         TabIndex        =   27
         Top             =   180
         Width           =   7815
         _Version        =   65536
         _ExtentX        =   13785
         _ExtentY        =   1296
         _StockProps     =   15
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelOuter      =   0
         Begin VB.Frame FraMostraConta 
            Caption         =   " Mostrar Contas: "
            Height          =   675
            Left            =   3840
            TabIndex        =   32
            Top             =   0
            Width           =   3915
            Begin VB.OptionButton OptContasMovimento 
               Caption         =   "Apenas com Movimento"
               Height          =   195
               Left            =   990
               TabIndex        =   39
               Top             =   315
               Visible         =   0   'False
               Width           =   1995
            End
            Begin VB.OptionButton OptTodas 
               Caption         =   "Todas as Contas"
               Height          =   195
               Left            =   2100
               TabIndex        =   8
               Top             =   315
               Width           =   1575
            End
            Begin VB.OptionButton OptContasSaldo 
               Caption         =   "Apenas com saldo"
               Height          =   195
               Left            =   180
               TabIndex        =   7
               Top             =   315
               Value           =   -1  'True
               Width           =   1635
            End
         End
         Begin VB.TextBox TxtNivelMax 
            Height          =   330
            Left            =   1320
            TabIndex        =   6
            Top             =   240
            Width           =   855
         End
         Begin VB.Label LblNivelMax 
            Alignment       =   1  'Right Justify
            Caption         =   "Nivel Maximo :"
            Height          =   195
            Left            =   120
            TabIndex        =   28
            Top             =   360
            Width           =   1095
         End
      End
      Begin Threed.SSPanel pnlCC 
         Height          =   555
         Left            =   60
         TabIndex        =   34
         Top             =   900
         Width           =   7815
         _Version        =   65536
         _ExtentX        =   13785
         _ExtentY        =   979
         _StockProps     =   15
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelOuter      =   0
         Begin MSAdodcLib.Adodc datCC 
            Height          =   330
            Left            =   2700
            Top             =   120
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
            Caption         =   "datCC"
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
         Begin Threed.SSCommand cmdCC 
            Height          =   330
            Left            =   7440
            TabIndex        =   18
            Top             =   120
            Width           =   345
            _Version        =   65536
            _ExtentX        =   609
            _ExtentY        =   582
            _StockProps     =   78
            MouseIcon       =   "FrmRelRazao.frx":35F6
            Picture         =   "FrmRelRazao.frx":3A48
         End
         Begin MSMask.MaskEdBox mskCC 
            Height          =   330
            Left            =   1080
            TabIndex        =   9
            Top             =   120
            Width           =   795
            _ExtentX        =   1402
            _ExtentY        =   582
            _Version        =   393216
            PromptInclude   =   0   'False
            MaxLength       =   7
            PromptChar      =   "_"
         End
         Begin MSDataListLib.DataCombo cboCC 
            Bindings        =   "FrmRelRazao.frx":3B5A
            Height          =   330
            Left            =   1920
            TabIndex        =   10
            Top             =   120
            Width           =   5505
            _ExtentX        =   9710
            _ExtentY        =   582
            _Version        =   393216
            Style           =   2
            ListField       =   "desccombo"
            BoundColumn     =   "cere_cd_estruturado"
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
         Begin VB.Label lblCC 
            Alignment       =   1  'Right Justify
            Caption         =   "C. de Custo:"
            Height          =   195
            Left            =   0
            TabIndex        =   35
            Top             =   240
            Width           =   1005
         End
      End
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "&Imprimir"
      Height          =   375
      Left            =   5475
      TabIndex        =   15
      Top             =   3870
      Width           =   1215
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   6765
      TabIndex        =   16
      Top             =   3870
      Width           =   1215
   End
   Begin VB.Frame fraSaldo 
      Caption         =   "Saldo:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   795
      Left            =   4620
      TabIndex        =   29
      Top             =   60
      Width           =   3375
      Begin VB.OptionButton optSaldoAcum 
         Caption         =   "Acumulado"
         Height          =   195
         Left            =   360
         TabIndex        =   4
         Top             =   360
         Value           =   -1  'True
         Width           =   1215
      End
      Begin VB.OptionButton optSaldoMes 
         Caption         =   "Do Mês"
         Height          =   195
         Left            =   1980
         TabIndex        =   5
         Top             =   360
         Width           =   1035
      End
   End
   Begin Threed.SSPanel PanDadosAdicionais 
      Height          =   2475
      Left            =   60
      TabIndex        =   40
      Top             =   990
      Visible         =   0   'False
      Width           =   7935
      _Version        =   65536
      _ExtentX        =   13996
      _ExtentY        =   4366
      _StockProps     =   15
      Caption         =   " Dados Complementares"
      ForeColor       =   8388608
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   0
      Begin VB.TextBox TxtNomeTitular 
         Height          =   300
         Left            =   840
         MaxLength       =   100
         TabIndex        =   48
         Top             =   270
         Width           =   6915
      End
      Begin VB.TextBox TxtCargo 
         Height          =   300
         Left            =   3525
         MaxLength       =   100
         TabIndex        =   47
         Top             =   615
         Width           =   4230
      End
      Begin VB.TextBox TxtContador 
         Height          =   300
         Left            =   840
         MaxLength       =   100
         TabIndex        =   46
         Top             =   945
         Width           =   6915
      End
      Begin VB.TextBox TxtCRC 
         Height          =   300
         Left            =   840
         MaxLength       =   100
         TabIndex        =   45
         Top             =   1290
         Width           =   1755
      End
      Begin VB.TextBox TxtCeb 
         Height          =   300
         Left            =   4410
         MaxLength       =   100
         TabIndex        =   44
         Top             =   1290
         Width           =   1545
      End
      Begin VB.TextBox TxtNumLivro 
         Height          =   300
         Left            =   840
         MaxLength       =   100
         TabIndex        =   43
         Top             =   1635
         Width           =   585
      End
      Begin VB.TextBox TxtlPagAcrecimo 
         Height          =   300
         Left            =   3195
         MaxLength       =   3
         TabIndex        =   41
         Top             =   1620
         Width           =   465
      End
      Begin MSMask.MaskEdBox MskCPF 
         Height          =   300
         Left            =   840
         TabIndex        =   42
         Top             =   615
         Width           =   1680
         _ExtentX        =   2963
         _ExtentY        =   529
         _Version        =   393216
         PromptChar      =   "_"
      End
      Begin Threed.SSCommand CmdSair 
         Height          =   330
         Left            =   7455
         TabIndex        =   49
         Top             =   2070
         Width           =   345
         _Version        =   65536
         _ExtentX        =   609
         _ExtentY        =   582
         _StockProps     =   78
         MouseIcon       =   "FrmRelRazao.frx":3B6E
         Picture         =   "FrmRelRazao.frx":3FC0
      End
      Begin MSComCtl2.DTPicker DtpJComercial 
         Height          =   315
         Left            =   4740
         TabIndex        =   50
         Top             =   1620
         Width           =   1260
         _ExtentX        =   2223
         _ExtentY        =   556
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CustomFormat    =   "MM/yyyy"
         Format          =   58130433
         CurrentDate     =   38168.6137615741
      End
      Begin MSComCtl2.DTPicker DtpDtImpressao 
         Height          =   315
         Left            =   6525
         TabIndex        =   51
         Top             =   1620
         Width           =   1260
         _ExtentX        =   2223
         _ExtentY        =   556
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CustomFormat    =   "MM/yyyy"
         Format          =   58130433
         CurrentDate     =   38168.6137615741
      End
      Begin VB.Label LblNomeTitular 
         Alignment       =   1  'Right Justify
         Caption         =   "Titular:"
         Height          =   225
         Left            =   165
         TabIndex        =   61
         Top             =   300
         Width           =   630
      End
      Begin VB.Label LblCPF 
         Alignment       =   1  'Right Justify
         Caption         =   "CPF:"
         Height          =   225
         Left            =   225
         TabIndex        =   60
         Top             =   645
         Width           =   570
      End
      Begin VB.Label LblCargo 
         Alignment       =   1  'Right Justify
         Caption         =   "Cargo:"
         Height          =   225
         Left            =   2835
         TabIndex        =   59
         Top             =   645
         Width           =   660
      End
      Begin VB.Label LblContador 
         Alignment       =   1  'Right Justify
         Caption         =   "Contador:"
         Height          =   225
         Left            =   30
         TabIndex        =   58
         Top             =   990
         Width           =   765
      End
      Begin VB.Label LblCRC 
         Alignment       =   1  'Right Justify
         Caption         =   "CRC:"
         Height          =   225
         Left            =   45
         TabIndex        =   57
         Top             =   1335
         Width           =   750
      End
      Begin VB.Label LblCer 
         Alignment       =   1  'Right Justify
         Caption         =   "CEB NIRC:"
         Height          =   225
         Left            =   3540
         TabIndex        =   56
         Top             =   1335
         Width           =   840
      End
      Begin VB.Label LblJuntacomercial 
         Alignment       =   1  'Right Justify
         Caption         =   "J. Comercial:"
         Height          =   225
         Left            =   3795
         TabIndex        =   55
         Top             =   1665
         Width           =   930
      End
      Begin VB.Label LblNumLivro 
         Alignment       =   1  'Right Justify
         Caption         =   "Livro nº:"
         Height          =   225
         Left            =   15
         TabIndex        =   54
         Top             =   1680
         Width           =   780
      End
      Begin VB.Label LblDtImpressao 
         Alignment       =   1  'Right Justify
         Caption         =   "Data:"
         Height          =   210
         Left            =   5745
         TabIndex        =   53
         Top             =   1680
         Width           =   765
      End
      Begin VB.Label LblPagAcrecimo 
         Alignment       =   1  'Right Justify
         Caption         =   "Páginas em Acréscimo:"
         Height          =   225
         Left            =   1470
         TabIndex        =   52
         Top             =   1665
         Width           =   1695
      End
   End
End
Attribute VB_Name = "FrmRelRazao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cboCC_Change()
  If cboCC.Text <> "" Then
    datCC.Recordset.bookmark = cboCC.SelectedItem
    If datCC.Recordset.Fields("cere_tx_tipo").Value <> "A" Then
      MsgBox "O Centro de Custo deve ser analítico", vbCritical, "Centro de Custo"
'        cboCC.BoundText = mskCC.Text
'        cboCC.SetFocus
      mskCC.SetFocus
      Exit Sub
    End If
    mskCC.Text = cboCC.BoundText
  End If
End Sub

Private Sub cmdCC_Click()
  cboCC.BoundText = 0
  cboCC.Text = ""
  mskCC.PromptInclude = False
  mskCC.Text = ""
  mskCC.PromptInclude = True
End Sub

Private Sub Form_Load()
  Dim XLI_DIF As Integer

  'Configurando o formulário de acordo com o relatório escolhido.
  Set Formulario = Me
  XLI_DIF = pnlContas.Top - pnlCC.Top
  If XFormulario = "Razão Analítico" Then
    'pnlNivel.Visible = False
    LblNivelMax.Visible = False
    TxtNivelMax.Visible = False
    
    fraPeriodoMes.Visible = False
    fraSaldo.Visible = False
    fraFormato.Visible = True
    'pnlCC.Top = pnlNivel.Top
    'pnlContas.Top = pnlCC.Top + pnlCC.Height
    'FraContas.Height = FraContas.Height - pnlNivel.Height
    'CmdImprimir.Top = CmdImprimir.Top - pnlNivel.Height
    'CmdCancelar.Top = CmdCancelar.Top - pnlNivel.Height
    
    FraMostraConta.Width = 4000
    FraMostraConta.Left = mskCC.Left
    OptContasSaldo.Left = 135
    OptContasMovimento.Visible = True
    OptContasMovimento.Left = 1845
    OptTodas.Visible = False
    PanNumPagina.Visible = False
    CmdCancelar.Top = 3600
    CmdImprimir.Top = 3600
    FrmRelRazao.Height = 4515
    
    'Me.Height = Me.Height - pnlNivel.Height
  ElseIf XFormulario = "Balancete Analítico" Then
    fraPeriodoIF.Visible = False
    fraSaldo.Visible = False
    fraFormato.Visible = False
    PanNumPagina.Visible = True
  ElseIf XFormulario = "Balancete do Exercício" Then
    fraPeriodoIF.Visible = False
    fraSaldo.Visible = False
    fraFormato.Visible = False
    LblInicio.Caption = "Ano:"
    dtpPeriodoIni.CustomFormat = "yyyy"
    dtpPeriodoIni.Width = 800
    LblFim.Visible = False
    dtpPeriodoFim.Visible = False
    PanNumPagina.Visible = True
    PanNumPagina.Top = 3000
  ElseIf XFormulario = "Balanço" Then
    fraPeriodoIF.Visible = False
    fraFormato.Visible = False
    dtpPeriodoFim.Visible = False
    LblFim.Visible = False
    LblInicio.Caption = "Mês:"
    PanNumPagina.Visible = True
    PanNumPagina.Top = 3000
  End If
  'Oculta o filtro de centro de custo e reorganiza o formulário
  If XFormulario <> "Razão Analítico" And XFormulario <> "Balancete Analítico" Then
  'If XFormulario <> "Razão Analítico" Then
    pnlCC.Visible = False
    pnlContas.Top = pnlContas.Top - XLI_DIF
    FraContas.Height = FraContas.Height - XLI_DIF
    CmdImprimir.Top = CmdImprimir.Top - XLI_DIF
    CmdCancelar.Top = CmdCancelar.Top - XLI_DIF
    Me.Height = Me.Height - XLI_DIF
  End If
  
  'Conectando controles
  subConectarControleDados datCC, _
    "SELECT * FROM ConsGENCRCombo where empr_cd_empresa = " & PCodEmpresa & _
    " ORDER BY cere_cd_estruturado", Estatico
  subConectarControleDados DatContaIni, _
    "SELECT * FROM ConsGENPCcombo_CodEst where empr_cd_empresa = " & PCodEmpresa, Estatico
  subConectarControleDados DatContaFim, _
    "SELECT * FROM ConsGENPCcombo_CodEst where empr_cd_empresa = " & PCodEmpresa, Estatico
  Me.Caption = XFormulario
  
  dtpInicio.Value = XGD_MESATUAL
  dtpFim.Value = DateAdd("d", -1, DateAdd("m", 1, XGD_MESATUAL))
  dtpPeriodoIni.Value = XGD_MESATUAL
  dtpPeriodoFim.Value = XGD_MESATUAL
  mskCC.Mask = pPCRmascara
End Sub

Private Sub CmdSair_Click()
    PanDadosAdicionais.Visible = False
    'CmdDadosCompl.Enabled = True
End Sub
Private Sub CboContasFim_Change()
  If CboContasFim.Text <> "" Then
    DatContaFim.Recordset.bookmark = CboContasFim.SelectedItem
    MskcontaFim.Text = CboContasFim.BoundText
  End If
End Sub

Private Sub CboContasIni_Change()
  If CboContasIni.Text <> "" Then
    DatContaIni.Recordset.bookmark = CboContasIni.SelectedItem
    MskcontaIni.Text = CboContasIni.BoundText
  End If
End Sub

Private Sub CmdCancelar_Click()
  Unload Me
End Sub

Private Sub CmdImprimir_Click()
  Me.MousePointer = vbHourglass
  If XFormulario = "Razão Analítico" Then
    If Not FunImpRelRazao Then Exit Sub
  ElseIf XFormulario = "Balancete Analítico" Then
    If Not FunImpRelBalancete Then Exit Sub
  ElseIf XFormulario = "Balancete do Exercício" Then
    If Not FunImpRelBalancete Then Exit Sub
  ElseIf XFormulario = "Balanço" Then
    If Not FunImpRelBalanco Then Exit Sub
  End If
  Me.MousePointer = vbDefault
End Sub

Private Function FunImpRelRazao() As Boolean
  Dim XLT_FILTROPERIODO, XLT_FiltroContas, XLT_FILTROCC As String
  Dim XLD_DATAINI, XLD_DATAFIM As Date
  Dim XLO_COMANDO As New ADODB.Command

  With XLO_COMANDO
    .CommandTimeout = 0
    .CommandText = "sp_CONRelRazaoAnalitico"
    .CommandType = adCmdStoredProc
    Set XLO_COMANDO.ActiveConnection = ConexaoRelatorio
    'Cria automaticamente todos os parâmetros dentro do objeto Comando
    .Parameters.Refresh
  End With

  'FILTRO DO PERÍODO
  XLO_COMANDO.Parameters(1).Value = dtpInicio.Value
  XLO_COMANDO.Parameters(2).Value = dtpFim.Value
  XLT_FILTROPERIODO = "De " & dtpInicio.Value & " até " & dtpFim.Value

  'FILTRO DAS CONTAS
  If CboContasIni.BoundText <> "" Then
    XLO_COMANDO.Parameters(3).Value = DatContaIni.Recordset!plco_cd_estruturado
  Else
    XLO_COMANDO.Parameters(3).Value = "0"
  End If
  If CboContasFim.BoundText <> "" Then
    XLO_COMANDO.Parameters(4).Value = DatContaFim.Recordset!plco_cd_estruturado
  Else
    XLO_COMANDO.Parameters(4).Value = "a"
  End If
  If CboContasIni.Text <> "" And CboContasFim.Text <> "" Then
    XLT_FiltroContas = "Da " & DatContaIni.Recordset("plco_cd_estruturado").Value & _
      " até a " & DatContaFim.Recordset("plco_cd_estruturado").Value
  ElseIf CboContasIni.Text <> "" And CboContasFim.Text = "" Then
    XLT_FiltroContas = "A partir da " & DatContaIni.Recordset("plco_cd_estruturado").Value
  ElseIf CboContasIni.Text = "" And CboContasFim.Text <> "" Then
    XLT_FiltroContas = "Até a " & DatContaFim.Recordset("plco_cd_estruturado").Value
  Else
    XLT_FiltroContas = "Todas as contas"
  End If

  'FILTRO DO CENTRO DE CUSTO
  If cboCC.Text <> "" Then
    XLO_COMANDO.Parameters(5).Value = datCC.Recordset("cere_cd_pcr").Value
    XLO_COMANDO.Parameters(6).Value = datCC.Recordset("cere_cd_pcr").Value
    XLT_FILTROCC = "Centro de Custo: " & datCC.Recordset("cere_cd_estruturado").Value & _
      " - " & datCC.Recordset("cere_tx_descricao").Value
  Else
    XLO_COMANDO.Parameters(5).Value = 0
    XLO_COMANDO.Parameters(6).Value = 999999
    XLT_FILTROCC = "Centro de Custo: Geral"
  End If
  
  'FILTRO EMPRESA
  XLO_COMANDO.Parameters(7).Value = PCodEmpresa

  'Abre o recordset
  Set XGO_RSRELATORIO = XLO_COMANDO.Execute
  If XGO_RSRELATORIO.EOF Then
    MsgBox "Não existem lançamentos para o período escolhido", vbInformation, _
      "Relatório sem dados"
    FunImpRelRazao = False
    Me.MousePointer = vbDefault
    Exit Function
  End If
  Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")

  'Carrega o relatório
  If optNormal.Value Then
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelRazaoAnalitico.rpt")
  Else
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelRazaoAnaliticoLivro.rpt")
  End If

  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO

  'Ativa os Relatórios
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("CodEmpresa").Text = PCodEmpresa
    .GetItemByName("FiltroContas").Text = Chr(34) & XLT_FiltroContas & Chr(34)
    .GetItemByName("FiltroPeriodo").Text = Chr(34) & XLT_FILTROPERIODO & Chr(34)
    .GetItemByName("FiltroCC").Text = Chr(34) & XLT_FILTROCC & Chr(34)
    If OptContasSaldo.Value = True Then
        .GetItemByName("FContas").Text = Chr(34) & "S" & Chr(34)
    Else
        .GetItemByName("FContas").Text = Chr(34) & "M" & Chr(34)
    End If
    If optLivro.Value Then
        .GetItemByName("NomeTitular").Text = Chr(34) & TxtNomeTitular.Text & Chr(34)
        .GetItemByName("CPFTitular").Text = Chr(34) & MskCPF.Text & Chr(34)
        .GetItemByName("CargoTitular").Text = Chr(34) & TxtCargo.Text & Chr(34)
        .GetItemByName("NomeContador").Text = Chr(34) & TxtContador.Text & Chr(34)
        .GetItemByName("CRCContador").Text = Chr(34) & TxtCRC.Text & Chr(34)
        .GetItemByName("CEB_NIRC").Text = Chr(34) & TxtCeb.Text & Chr(34)
        .GetItemByName("NumDiario").Text = Chr(34) & TxtNumLivro.Text & Chr(34)
        .GetItemByName("JuntaComercial").Text = Chr(34) & Format(DtpJComercial.Value, "dd/MM/yy") & Chr(34)
        .GetItemByName("DtImpressao").Text = Chr(34) & Str(Day(DtpDtImpressao.Value)) + " de " + MonthName(Month(DtpDtImpressao.Value)) + " de " + Str(Year(DtpDtImpressao.Value)) & Chr(34)
        .GetItemByName("PaginasAcrescimo").Text = Chr(34) & TxtlPagAcrecimo.Text & Chr(34)
    End If
  End With
  With FrmVisRelatorios
    .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    .SubVerRelatorio XGR_RELATORIO, ""
  End With
  
  FunImpRelRazao = True
End Function

Private Function FunImpRelBalancete() As Boolean
  Dim XLT_FILTROPERIODO, XLT_FiltroContas As String, XLT_FILTROCC As String
  Dim XLT_SELSALDOANT As String, XLT_SELPLCO As String
  Dim XLD_DATAINI, XLD_DATAFIM As Date
  Dim XLO_COMANDO As New ADODB.Command
'  Dim XLT_FILTROCC As String
  
  With XLO_COMANDO
    .CommandTimeout = 0
    .CommandText = "sp_CONRelBalancete"
    .CommandType = adCmdStoredProc
    Set XLO_COMANDO.ActiveConnection = ConexaoRelatorio
    'Cria automaticamente todos os parâmetros dentro do objeto Comando
    .Parameters.Refresh
  End With

  'FILTRO DO PERÍODO
  If XFormulario = "Balancete do Exercício" Then
    XLD_DATAINI = Format(dtpPeriodoIni.Value, "\01/\01/yyyy")
    XLD_DATAFIM = Format(dtpPeriodoIni.Value, "\31/\12/yyyy")
  ElseIf XFormulario = "Balancete Analítico" Then
    XLD_DATAINI = Format(dtpPeriodoIni.Value, "\01/mm/yyyy")
    XLD_DATAFIM = DateAdd("d", -1, DateAdd("m", 1, Format(dtpPeriodoFim.Value, "\01/mm/yyyy")))
  End If
  
  XLO_COMANDO.Parameters(1).Value = XLD_DATAINI
  XLO_COMANDO.Parameters(2).Value = XLD_DATAFIM
  
  XLT_FILTROPERIODO = "De " & XLD_DATAINI & " até " & XLD_DATAFIM
    
    
  'FILTRO DAS CONTAS
  If CboContasIni.BoundText <> "" Then
    XLO_COMANDO.Parameters(3).Value = DatContaIni.Recordset!plco_cd_estruturado
  Else
    XLO_COMANDO.Parameters(3).Value = "0"
  End If
  If CboContasFim.BoundText <> "" Then
    XLO_COMANDO.Parameters(4).Value = DatContaFim.Recordset!plco_cd_estruturado
  Else
    XLO_COMANDO.Parameters(4).Value = "a"
  End If
  If CboContasIni.Text <> "" And CboContasFim.Text <> "" Then
    XLT_FiltroContas = "Da " & DatContaIni.Recordset("plco_cd_estruturado").Value & _
      " até a " & DatContaFim.Recordset("plco_cd_estruturado").Value
  ElseIf CboContasIni.Text <> "" And CboContasFim.Text = "" Then
    XLT_FiltroContas = "A partir da " & DatContaIni.Recordset("plco_cd_estruturado").Value
  ElseIf CboContasIni.Text = "" And CboContasFim.Text <> "" Then
    XLT_FiltroContas = "Até a " & DatContaFim.Recordset("plco_cd_estruturado").Value
  Else
    XLT_FiltroContas = "Todas as contas"
  End If
  
  If XFormulario = "Balancete Analítico" Then
    'FILTRO DO CENTRO DE CUSTO
    If cboCC.Text <> "" Then
      XLO_COMANDO.Parameters(7).Value = datCC.Recordset("cere_cd_pcr").Value
      XLO_COMANDO.Parameters(8).Value = datCC.Recordset("cere_cd_pcr").Value
      XLT_FILTROCC = "CENTRO DE CUSTO: " & datCC.Recordset("cere_cd_estruturado").Value & _
        " - " & datCC.Recordset("cere_tx_descricao").Value
    Else
      XLO_COMANDO.Parameters(7).Value = 0
      XLO_COMANDO.Parameters(8).Value = 999999
      XLT_FILTROCC = "CENTRO DE CUSTO: Geral"
    End If
  Else
      XLO_COMANDO.Parameters(7).Value = 0
      XLO_COMANDO.Parameters(8).Value = 999999
      XLT_FILTROCC = "CENTRO DE CUSTO: Geral"
  End If
  
  'FILTRO NÍVEL
  If TxtNivelMax.Text <> "" Then
    XLO_COMANDO.Parameters(5).Value = TxtNivelMax.Text
  Else
    XLO_COMANDO.Parameters(5).Value = pPlanoCNivel
  End If
  
  'FILTRO EMPRESA
  XLO_COMANDO.Parameters(6).Value = PCodEmpresa
  
  'Abre o recordset
  Set XGO_RSRELATORIO = XLO_COMANDO.Execute
  If XGO_RSRELATORIO.EOF Then
    MsgBox "Não existem lançamentos para o período escolhido", vbInformation, _
      "Relatório sem dados"
    FunImpRelBalancete = False
    Me.MousePointer = vbDefault
    Exit Function
  End If
  Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
  
  'Carrega o relatório
  If XFormulario = "Balancete do Exercício" Then
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelBalanceteExercicio.rpt")
  ElseIf XFormulario = "Balancete Analítico" Then
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelBalanceteAnalitico.rpt")
  End If
  
  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
  
  'Ativa os Relatórios
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("CodEmpresa").Text = PCodEmpresa
    .GetItemByName("FiltroContas").Text = Chr(34) & XLT_FiltroContas & Chr(34)
    .GetItemByName("FiltroPeriodo").Text = Chr(34) & XLT_FILTROPERIODO & Chr(34)
    .GetItemByName("FContasSSaldo").Text = OptTodas.Value
    .GetItemByName("UltNivel").Text = XLO_COMANDO.Parameters(5).Value
    .GetItemByName("NumPagina1").Text = Chr(34) & TxtNumPagina.Text & Chr(34)
    '.GetItemByName("TotPaginas").Text = Chr(34) & TxtTotPaginas.Text & Chr(34)
    If XFormulario = "Balancete Analítico" Then
        .GetItemByName("FiltroCR").Text = Chr(34) & XLT_FILTROCC & Chr(34)
    End If
  End With
  With FrmVisRelatorios
    .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    .SubVerRelatorio XGR_RELATORIO, ""
  End With
  
  FunImpRelBalancete = True
End Function

Function FunImpRelBalanco() As Boolean
  Dim XLT_FILTROPERIODO, XLT_FiltroContas As String
  Dim XLT_SELSALDOANT As String, XLT_SELPLCO As String
  Dim XLD_DATAINI, XLD_DATAFIM As Date
  Dim XLO_COMANDO As New ADODB.Command
  
  With XLO_COMANDO
    .CommandTimeout = 0
    .CommandText = "sp_CONRelBalanco"
    .CommandType = adCmdStoredProc
    Set XLO_COMANDO.ActiveConnection = ConexaoRelatorio
    'Cria automaticamente todos os parâmetros dentro do objeto Comando
    .Parameters.Refresh
  End With

  'FILTRO DO PERÍODO
  If optSaldoAcum.Value Then
    XLD_DATAINI = 0
    XLD_DATAFIM = funUltimoDiaMes(dtpPeriodoIni.Value)
    XLT_FILTROPERIODO = "Até " & XLD_DATAFIM
  Else
    XLD_DATAINI = funPrimeiroDiaMes(dtpPeriodoIni.Value)
    XLD_DATAFIM = funUltimoDiaMes(dtpPeriodoIni.Value)
    XLT_FILTROPERIODO = "De " & XLD_DATAINI & " até " & XLD_DATAFIM
  End If
  
  XLO_COMANDO.Parameters(1).Value = XLD_DATAINI
  XLO_COMANDO.Parameters(2).Value = XLD_DATAFIM
  
  'FILTRO DAS CONTAS
  If CboContasIni.BoundText <> "" Then
    XLO_COMANDO.Parameters(3).Value = DatContaIni.Recordset!plco_cd_estruturado
  Else
    XLO_COMANDO.Parameters(3).Value = "0"
  End If
  If CboContasFim.BoundText <> "" Then
    XLO_COMANDO.Parameters(4).Value = DatContaFim.Recordset!plco_cd_estruturado
  Else
    XLO_COMANDO.Parameters(4).Value = "a"
  End If
  If CboContasIni.Text <> "" And CboContasFim.Text <> "" Then
    XLT_FiltroContas = "Da " & DatContaIni.Recordset("plco_cd_estruturado").Value & _
      " até a " & DatContaFim.Recordset("plco_cd_estruturado").Value
  ElseIf CboContasIni.Text <> "" And CboContasFim.Text = "" Then
    XLT_FiltroContas = "A partir da " & DatContaIni.Recordset("plco_cd_estruturado").Value
  ElseIf CboContasIni.Text = "" And CboContasFim.Text <> "" Then
    XLT_FiltroContas = "Até a " & DatContaFim.Recordset("plco_cd_estruturado").Value
  Else
    XLT_FiltroContas = "Todas as contas"
  End If
  
  'FILTRO NÍVEL
  If TxtNivelMax.Text <> "" Then
    XLO_COMANDO.Parameters(5).Value = TxtNivelMax.Text
  Else
    XLO_COMANDO.Parameters(5).Value = pPlanoCNivel
  End If
  
  'FILTRO EMPRESA
  XLO_COMANDO.Parameters(6).Value = PCodEmpresa
  
  'Abre o recordset
  Set XGO_RSRELATORIO = XLO_COMANDO.Execute
  If XGO_RSRELATORIO.EOF Then
    MsgBox "Não existem lançamentos para o período escolhido", vbInformation, _
      "Relatório sem dados"
    FunImpRelBalanco = False
    Me.MousePointer = vbDefault
    Exit Function
  End If
  Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
  
  'Carrega o relatório
  Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelBalanco.rpt")
  
  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
  
  'Ativa os Relatórios
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("CodEmpresa").Text = PCodEmpresa
    .GetItemByName("FiltroContas").Text = Chr(34) & XLT_FiltroContas & Chr(34)
    .GetItemByName("FiltroPeriodo").Text = Chr(34) & XLT_FILTROPERIODO & Chr(34)
    .GetItemByName("FContasSSaldo").Text = OptTodas.Value
    .GetItemByName("UltNivel").Text = XLO_COMANDO.Parameters(5).Value
    .GetItemByName("NumPagina1").Text = Chr(34) & TxtNumPagina.Text & Chr(34)
    '.GetItemByName("TotPaginas").Text = Chr(34) & TxtTotPaginas.Text & Chr(34)
  End With
  With FrmVisRelatorios
    .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    .SubVerRelatorio XGR_RELATORIO, ""
  End With

'  Dim XLT_FILTROPERIODO As String, XLT_FiltroContas As String, XLT_FiltroTipoSaldo As String
'  Dim XLT_SELPLCO As String
'
'  XGT_SELECAO = ""
'  XGT_CONJUNCAO = " AND "
'
'  'FILTRO DAS CONTAS
'  If CboContasIni.Text <> "" And CboContasFim.Text <> "" Then
'    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
'      "plco_cd_estruturado >= '" & DatContaIni.Recordset("plco_cd_estruturado").Value & "' " & _
'      "AND plco_cd_estruturado <= '" & DatContaFim.Recordset("plco_cd_estruturado").Value & "'"
'    XGT_CONJUNCAO = " AND "
'    XLT_FiltroContas = "Da " & DatContaIni.Recordset("plco_cd_estruturado").Value & _
'      " até a" & DatContaFim.Recordset("plco_cd_estruturado").Value
'  ElseIf CboContasIni.Text <> "" And CboContasFim.Text = "" Then
'    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
'      "plco_cd_estruturado >= '" & DatContaIni.Recordset("plco_cd_estruturado").Value & "'"
'    XGT_CONJUNCAO = " AND "
'    XLT_FiltroContas = "A partir da " & DatContaIni.Recordset("plco_cd_estruturado").Value
'  ElseIf CboContasIni.Text = "" And CboContasFim.Text <> "" Then
'    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
'      "plco_cd_estruturado <= '" & DatContaFim.Recordset("plco_cd_estruturado").Value & "'"
'    XGT_CONJUNCAO = " AND "
'    XLT_FiltroContas = "Até a" & DatContaFim.Recordset("plco_cd_estruturado").Value
'  Else
'    XLT_FiltroContas = "Todas as contas"
'  End If
'
'  'FILTRO DO NÍVEL,
'  If TxtNivelMax.Text <> "" Then
'    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "plco_cd_ultnivel <= " & TxtNivelMax.Text
'    XGT_CONJUNCAO = " AND "
'  End If
'  XLT_SELPLCO = XGT_SELECAO
'
'  'TIPO DO SALDO (ACUMULADO X ATUAL)
'  If optSaldoAcum.Value = True Then
'    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
'      "lanc_dt_data < " & FunNuloData(Format(DateAdd("m", 1, dtpPeriodoIni.Value), "\01/mm/yy"), NomeSgbd)
'    XLT_FiltroTipoSaldo = "SALDO ACUMULADO"
'  Else
'    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
'      "lanc_dt_data >= " & FunNuloData(Format(dtpPeriodoIni.Value, "\01/mm/yy"), NomeSgbd) & _
'      " AND lanc_dt_data < " & FunNuloData(Format(DateAdd("m", 1, dtpPeriodoFim.Value), "\01/mm/yy"), NomeSgbd)
'    XLT_FiltroTipoSaldo = "SALDO ATUAL"
'  End If
'
'  'Abre o recordset
'  Set XGO_RSRELATORIO = ConexaoRelatorio.Execute(FunSqlRelBalanco(XGT_SELECAO, XLT_SELPLCO))
'  If XGO_RSRELATORIO.EOF Then
'    MsgBox "Não existem lançamentos para o período escolhido", vbInformation, _
'      "Relatório sem dados"
'    FunImpRelBalanco = False
'    Exit Function
'  End If
'  Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
'
'  'Carrega o relatório
'  Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelBalanco.rpt")
'
'  'Passa o recordset para o relatório
'  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
'
'  'Ativa os Relatórios
'  With XGR_RELATORIO.FormulaFields
'    .GetItemByName("CodEmpresa").Text = PCodEmpresa
'    .GetItemByName("FiltroContas").Text = Chr(34) & XLT_FiltroContas & Chr(34)
'    .GetItemByName("FiltroPeriodo").Text = Chr(34) & XLT_FILTROPERIODO & Chr(34)
'    .GetItemByName("FiltroTipoSaldo").Text = Chr(34) & XLT_FiltroTipoSaldo & Chr(34)
'    .GetItemByName("FContasSSaldo").Text = OptTodas.Value
'  End With
'  With FrmVisRelatorios
'    .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
'    .SubVerRelatorio XGR_RELATORIO, ""
'  End With
'
  FunImpRelBalanco = True
End Function

Private Sub CmdLimparFim_Click()
  CboContasFim.BoundText = 0
  CboContasFim.Text = ""
  MskcontaFim.Text = ""
End Sub

Private Sub CmdLimparIni_Click()
  CboContasIni.BoundText = 0
  CboContasIni.Text = ""
  MskcontaIni.Text = ""
End Sub

Private Sub mskCC_LostFocus()
  mskCC.PromptInclude = False
  If mskCC.Text = "" Then
    cboCC.Text = ""
  Else
    mskCC.PromptInclude = True
    cboCC.BoundText = mskCC.Text
    If cboCC.Text = "" Then
        MsgBox "Não existe item do Centro de Custo com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
        mskCC.SetFocus
    End If
  End If
  mskCC.PromptInclude = True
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

Private Sub MskcontaIni_LostFocus()
  If MskcontaIni.Text <> "" Then
    CboContasIni.BoundText = MskcontaIni.Text
    If CboContasIni.Text = "" Then
      MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
      MskcontaIni.SetFocus
    End If
  End If
End Sub

Private Sub optLivro_Click()
    PanDadosAdicionais.Visible = True
    DtpDtImpressao.Value = dtpFim.Value
    DtpJComercial.Value = dtpFim.Value
End Sub
Private Sub TxtNivelMax_LostFocus()
  If (Not IsNumeric(TxtNivelMax.Text)) And (TxtNivelMax.Text <> "") Then
    MsgBox "Número Inválido", vbCritical, "Erro"
    TxtNivelMax.SetFocus
    Exit Sub
  End If
End Sub

Private Function FunSqlRelatorio(XLT_SALDOANT As String, XLT_SELECAO As String, XLT_SELPLCO As String) As String
  Dim XLT_SQL As String
  
  XLT_SQL = _
    "SELECT" & _
    " PlanoContas.plco_cd_Conta," & _
    " PlanoContas.plco_cd_CodReduzido," & _
    " PlanoContas.plco_cd_Estruturado," & _
    " PlanoContas.plco_tx_DescContabil," & _
    " PlanoContas.plco_tx_Tipo," & _
    " PlanoContas.plco_nr_TamNivel," & _
    " PlanoContas.plco_cd_UltNivel," & _
    " PlanoContas.empr_cd_Empresa,"
    
  XLT_SQL = XLT_SQL & _
    " (SELECT IsNull(Sum(ConsCONSaldoContas_Data.Total_Debito)-Sum(ConsCONSaldoContas_Data.total_Credito), 0)" & _
    "   From ConsCONSaldoContas_Data" & _
    "   WHERE ConsCONSaldoContas_Data.plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%')" & _
    "     AND ConsCONSaldoContas_Data.empr_cd_empresa = " & PCodEmpresa & XLT_SALDOANT & _
    " ) AS SaldoAnterior,"

  XLT_SQL = XLT_SQL & _
    " (SELECT IsNull(Sum(ConsCONSaldoContas_Data.Total_Debito), 0)" & _
    "   From ConsCONSaldoContas_Data" & _
    "   WHERE ConsCONSaldoContas_Data.plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%')" & _
    "     AND ConsCONSaldoContas_Data.empr_cd_empresa = " & PCodEmpresa & XLT_SELECAO & _
    " ) AS Debito,"

  XLT_SQL = XLT_SQL & _
    " (SELECT IsNull(Sum(ConsCONSaldoContas_Data.total_Credito), 0)" & _
    "   From ConsCONSaldoContas_Data" & _
    "   WHERE ConsCONSaldoContas_Data.plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%')" & _
    "     AND ConsCONSaldoContas_Data.empr_cd_empresa = " & PCodEmpresa & XLT_SELECAO & _
    "  ) AS Credito "

  XLT_SQL = XLT_SQL & _
    "FROM PlanoContas " & _
    "WHERE PlanoContas.empr_cd_empresa = " & PCodEmpresa & XLT_SELPLCO & _
    " ORDER BY PlanoContas.plco_cd_Estruturado"

  FunSqlRelatorio = XLT_SQL
End Function

Private Function FunSqlRelBalanco(XLT_SELECAO As String, XLT_SELPLCO As String) As String
  Dim XLT_SQL As String
  
  XLT_SQL = _
    "SELECT" & _
    " PlanoContas.plco_cd_Conta," & _
    " PlanoContas.plco_cd_CodReduzido," & _
    " PlanoContas.plco_cd_Estruturado," & _
    " PlanoContas.plco_tx_DescContabil," & _
    " PlanoContas.plco_tx_Tipo," & _
    " PlanoContas.plco_nr_TamNivel," & _
    " PlanoContas.plco_cd_UltNivel," & _
    " PlanoContas.empr_cd_Empresa,"

  XLT_SQL = XLT_SQL & _
    " (SELECT IsNull(Sum(ConsCONSaldoContas_Data.Total_Debito), 0)" & _
    "   From ConsCONSaldoContas_Data" & _
    "   WHERE ConsCONSaldoContas_Data.plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%')" & _
    "     AND ConsCONSaldoContas_Data.empr_cd_empresa = " & PCodEmpresa & XLT_SELECAO & _
    " ) AS Debito,"

  XLT_SQL = XLT_SQL & _
    " (SELECT IsNull(Sum(ConsCONSaldoContas_Data.total_Credito), 0)" & _
    "   From ConsCONSaldoContas_Data" & _
    "   WHERE ConsCONSaldoContas_Data.plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%')" & _
    "     AND ConsCONSaldoContas_Data.empr_cd_empresa = " & PCodEmpresa & XLT_SELECAO & _
    "  ) AS Credito "

  XLT_SQL = XLT_SQL & _
    "FROM PlanoContas " & _
    "WHERE PlanoContas.empr_cd_empresa = " & PCodEmpresa & XLT_SELPLCO & _
    " ORDER BY PlanoContas.plco_cd_Estruturado"

  FunSqlRelBalanco = XLT_SQL
End Function

Private Function FunSqlRelRazao_Detalhe(XLT_SALDOANT As String, XLT_SELECAO As String) As String
  Dim XLT_SQL As String

  XLT_SQL = _
    "SELECT" & _
    " Lancamentos.lanc_dt_data," & _
    " Lancamentos.lanc_nr_Lote," & _
    " Lancamentos.lanc_cd_Lanc," & _
    " Lancamentos.empr_cd_empresa," & _
    " Lancamentos.lanc_tx_historico," & _
    " PlanoContas.plco_cd_Conta," & _
    " PlanoContas.plco_cd_Estruturado," & _
    " PlanoContas.plco_cd_CodReduzido," & _
    " PlanoContas.plco_tx_DescContabil," & _
    " PlanoContas.plco_nr_tamnivel,"

  XLT_SQL = XLT_SQL & _
    "(CASE WHEN (plco_cd_debito = plco_cd_Conta) THEN " & _
    "  (SELECT PlanoContas_Cont.plco_cd_estruturado + ' - ' + PlanoContas_Cont.plco_tx_desccontabil " & _
    "    FROM PlanoContas as PlanoContas_Cont " & _
    "    WHERE PlanoContas_Cont.plco_cd_conta = Lancamentos.plco_cd_credito) ELSE " & _
    "  (SELECT PlanoContas_Cont.plco_cd_estruturado + ' - ' + PlanoContas_Cont.plco_tx_desccontabil " & _
    "    FROM PlanoContas as PlanoContas_Cont " & _
    "    WHERE PlanoContas_Cont.plco_cd_conta = Lancamentos.plco_cd_debito) END " & _
    ") AS Contrapartida, "
    
  XLT_SQL = XLT_SQL & _
    "isnull(CASE WHEN ((plco_cd_Debito IS NOT NULL) AND (plco_cd_Debito = plco_cd_Conta)) THEN lanc_vl_valor END, 0) AS Debito, " & _
    "isnull(CASE WHEN ((plco_cd_Credito IS NOT NULL) AND (plco_cd_Credito = plco_cd_conta)) THEN lanc_vl_valor END, 0) AS Credito "
  
  XLT_SQL = XLT_SQL & _
    "FROM Lancamentos CROSS JOIN PlanoContas " & _
    "WHERE ((PlanoContas.plco_cd_Conta = Lancamentos.plco_cd_Debito) OR (PlanoContas.plco_cd_Conta = Lancamentos.plco_cd_Credito)) " & _
    " AND PlanoContas.plco_tx_tipo = 'A' " & XLT_SELECAO & _
    " ORDER BY PlanoContas.plco_cd_Estruturado, " & _
    "  Lancamentos.lanc_dt_data, Lancamentos.lanc_nr_Lote, Lancamentos.lanc_cd_Lanc"
    
  FunSqlRelRazao_Detalhe = XLT_SQL
End Function

Private Function FunSqlRelRazao_PC(XLT_SALDOANT As String, _
                                   XLT_SALDOATUAL As String, _
                                   XLT_PC As String, _
                                   XLT_CC As String) As String
  Dim XLT_SQL As String
  
  XLT_SQL = _
    "SELECT " & _
    "  PlanoContas.plco_cd_Conta," & _
    "  PlanoContas.plco_cd_Estruturado," & _
    "  PlanoContas.plco_cd_CodReduzido," & _
    "  PlanoContas.plco_tx_DescContabil," & _
    "  PlanoContas.plco_nr_tamnivel,"
      
  XLT_SQL = XLT_SQL & _
    " (SELECT IsNull(Sum(ConsCONSaldoContas_Lanc.Total_Debito)-Sum(ConsCONSaldoContas_Lanc.total_Credito), 0)" & _
    "  FROM ConsCONSaldoContas_Lanc" & _
    "  WHERE ConsCONSaldoContas_Lanc.plco_cd_Conta = PlanoContas.plco_cd_Conta" & _
    "    AND ConsCONSaldoContas_Lanc.empr_cd_empresa = " & PCodEmpresa & " " & _
    "    AND " & XLT_SALDOANT & " " & _
         XLT_CC & _
    " ) AS SaldoAnterior,"
      
  XLT_SQL = XLT_SQL & _
    " (SELECT IsNull(Sum(ConsCONSaldoContas_Lanc.Total_Debito), 0)" & _
    "  FROM ConsCONSaldoContas_Lanc" & _
    "  WHERE ConsCONSaldoContas_Lanc.plco_cd_Conta = PlanoContas.plco_cd_Conta" & _
    "    AND ConsCONSaldoContas_Lanc.empr_cd_empresa = " & PCodEmpresa & " " & _
    "    AND " & XLT_SALDOATUAL & " " & _
         XLT_CC & _
    " ) AS Debito, "

  XLT_SQL = XLT_SQL & _
    " (SELECT IsNull(Sum(ConsCONSaldoContas_Lanc.total_Credito), 0)" & _
    "  FROM ConsCONSaldoContas_Lanc" & _
    "  WHERE ConsCONSaldoContas_Lanc.plco_cd_Conta = PlanoContas.plco_cd_Conta" & _
    "    AND ConsCONSaldoContas_Lanc.empr_cd_empresa = " & PCodEmpresa & " " & _
    "    AND " & XLT_SALDOATUAL & " " & _
         XLT_CC & _
    " ) AS Credito, "

  XLT_SQL = XLT_SQL & _
    " (SELECT IsNull(Sum(ConsCONSaldoContas_Lanc.Total_Debito)-Sum(ConsCONSaldoContas_Lanc.total_Credito), 0)" & _
    "  FROM ConsCONSaldoContas_Lanc" & _
    "  WHERE ConsCONSaldoContas_Lanc.plco_cd_Conta = PlanoContas.plco_cd_Conta" & _
    "    AND ConsCONSaldoContas_Lanc.empr_cd_empresa = " & PCodEmpresa & " " & _
    "    AND " & XLT_SALDOATUAL & " " & _
         XLT_CC & _
    " ) AS SaldoAtual "

  XLT_SQL = XLT_SQL & _
    "FROM PlanoContas " & _
    "WHERE PlanoContas.empr_cd_empresa = " & PCodEmpresa & _
    "  AND plco_tx_tipo = 'A' " & _
    XLT_PC & " " & _
    "ORDER BY PlanoContas.plco_cd_Estruturado"

  FunSqlRelRazao_PC = XLT_SQL
End Function

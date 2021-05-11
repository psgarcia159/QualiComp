VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form FrmRelRazao 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Razão Analítico"
   ClientHeight    =   8400
   ClientLeft      =   1740
   ClientTop       =   2760
   ClientWidth     =   8190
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
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8400
   ScaleWidth      =   8190
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraEmpresa 
      Caption         =   "Empresas"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1695
      Left            =   60
      TabIndex        =   52
      Top             =   1605
      Width           =   8055
      Begin VB.CheckBox ChkSelecionarEmpresas 
         Caption         =   "Selecionar todas"
         Height          =   255
         Left            =   160
         TabIndex        =   54
         Top             =   240
         Width           =   2415
      End
      Begin VB.ListBox lsbEmpresas 
         Height          =   960
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   53
         Top             =   550
         Width           =   7820
      End
   End
   Begin VB.Frame FraTipoPlano 
      Caption         =   "Tipo de Plano de Contas"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   60
      TabIndex        =   47
      Top             =   0
      Width           =   8055
      Begin VB.OptionButton optPlanoSegmentado 
         Caption         =   "Plano Segmentado"
         Height          =   255
         Left            =   3840
         TabIndex        =   49
         Top             =   240
         Width           =   1695
      End
      Begin VB.OptionButton optPlanoNormal 
         Caption         =   "Plano Normal"
         Height          =   255
         Left            =   480
         TabIndex        =   48
         Top             =   240
         Value           =   -1  'True
         Width           =   1575
      End
   End
   Begin Threed.SSPanel PanNumPagina 
      Height          =   1650
      Left            =   60
      TabIndex        =   40
      Top             =   6120
      Width           =   8055
      _Version        =   65536
      _ExtentX        =   14208
      _ExtentY        =   2910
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
      Begin VB.CheckBox chkExibirPeriodoCabecalho 
         BackColor       =   &H00D8E9EC&
         Caption         =   "Exibir período no cabeçalho"
         Height          =   255
         Left            =   240
         TabIndex        =   51
         Top             =   1320
         Width           =   3255
      End
      Begin VB.CheckBox chkExibirCCusto 
         BackColor       =   &H00D8E9EC&
         Caption         =   "Exibir Centro de Custo no cabeçalho"
         Height          =   195
         Left            =   240
         TabIndex        =   50
         Top             =   1080
         Width           =   3255
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00D8E9EC&
         Caption         =   "Modo Impressão"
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
         Height          =   840
         Left            =   4440
         TabIndex        =   44
         Top             =   120
         Width           =   3375
         Begin VB.OptionButton optPaisagem 
            BackColor       =   &H00D8E9EC&
            Caption         =   "Paisagem"
            Height          =   255
            Left            =   1680
            TabIndex        =   46
            Top             =   360
            Width           =   975
         End
         Begin VB.OptionButton optRetrato 
            BackColor       =   &H00D8E9EC&
            Caption         =   "Retrato"
            Height          =   255
            Left            =   120
            TabIndex        =   45
            Top             =   360
            Value           =   -1  'True
            Width           =   975
         End
         Begin VB.Image Image2 
            Height          =   480
            Left            =   1200
            Picture         =   "FrmRelRazao.frx":2AFA
            Top             =   240
            Width           =   390
         End
         Begin VB.Image Image1 
            Height          =   375
            Left            =   2760
            Picture         =   "FrmRelRazao.frx":2ECB
            Top             =   280
            Width           =   480
         End
      End
      Begin VB.Frame FraLivro 
         BackColor       =   &H00D8E9EC&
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
         Height          =   840
         Left            =   120
         TabIndex        =   41
         Top             =   120
         Width           =   4215
         Begin VB.TextBox TxtNumPagina 
            Height          =   285
            Left            =   2205
            TabIndex        =   42
            Top             =   345
            Width           =   780
         End
         Begin VB.Label LblNumPagina 
            BackColor       =   &H00D8E9EC&
            Caption         =   "Nº da 1ª página:"
            Height          =   240
            Left            =   945
            TabIndex        =   43
            Top             =   390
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
      Top             =   720
      Width           =   4455
      Begin MSComCtl2.DTPicker dtpPeriodoIni 
         Height          =   315
         Left            =   900
         TabIndex        =   2
         Top             =   300
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "MM/yyyy"
         Format          =   63242243
         UpDown          =   -1  'True
         CurrentDate     =   37575
      End
      Begin MSComCtl2.DTPicker dtpPeriodoFim 
         Height          =   315
         Left            =   2760
         TabIndex        =   3
         Top             =   300
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "MM/yyyy"
         Format          =   63242243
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
      Top             =   720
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
      Top             =   720
      Width           =   4575
      Begin MSComCtl2.DTPicker dtpInicio 
         Height          =   315
         Left            =   720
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
         Format          =   63242241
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
         Format          =   63242241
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
      Top             =   5460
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
      Top             =   5040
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
      Top             =   3480
      Width           =   8055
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
            MouseIcon       =   "FrmRelRazao.frx":3293
            Picture         =   "FrmRelRazao.frx":36E5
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
            MouseIcon       =   "FrmRelRazao.frx":37F7
            Picture         =   "FrmRelRazao.frx":3C49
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
            Bindings        =   "FrmRelRazao.frx":3D5B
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
            Bindings        =   "FrmRelRazao.frx":3D75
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
            MouseIcon       =   "FrmRelRazao.frx":3D8F
            Picture         =   "FrmRelRazao.frx":41E1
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
            Bindings        =   "FrmRelRazao.frx":42F3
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
      Left            =   5520
      TabIndex        =   15
      Top             =   7920
      Width           =   1215
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   6900
      TabIndex        =   16
      Top             =   7920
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
      Left            =   4680
      TabIndex        =   29
      Top             =   720
      Width           =   3375
      Begin VB.OptionButton optSaldoAcum 
         Caption         =   "Acumulado"
         Height          =   195
         Left            =   360
         TabIndex        =   4
         Top             =   360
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
End
Attribute VB_Name = "FrmRelRazao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim XLT_FILTROEMPRESA As String

Private Sub cboCC_Change()
  If cboCC.Text <> "" Then
    datCC.Recordset.Bookmark = cboCC.SelectedItem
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
    LblNivelMax.Visible = False
    TxtNivelMax.Visible = False
    
    fraPeriodoMes.Visible = False
    fraSaldo.Visible = False
    fraFormato.Visible = True
    
    FraMostraConta.Width = 4000
    FraMostraConta.Left = mskCC.Left
    OptContasSaldo.Left = 135
    OptContasMovimento.Visible = True
    OptContasMovimento.Left = 1845
    OptTodas.Visible = False
    PanNumPagina.Visible = False
    CmdCancelar.Top = 6100
    CmdImprimir.Top = 6100
    FrmRelRazao.Height = 7000
    
  ElseIf XFormulario = "Balancete Analítico" Then
    fraPeriodoIF.Visible = False
    fraSaldo.Visible = False
    fraFormato.Visible = False
    PanNumPagina.Visible = True
    dtpPeriodoIni.CustomFormat = "dd/MM/yyyy"
    dtpPeriodoFim.CustomFormat = "dd/MM/yyyy"
  ElseIf XFormulario = "Balancete do Exercício" Then
    fraPeriodoIF.Visible = False
    fraSaldo.Visible = False
    fraFormato.Visible = False
    lblInicio.Caption = "Ano:"
    dtpPeriodoIni.CustomFormat = "dd/MM/yyyy"
    lblFim.Visible = False
    dtpPeriodoFim.CustomFormat = "dd/MM/yyyy"
    PanNumPagina.Visible = True
    PanNumPagina.Top = 5600
  ElseIf XFormulario = "Balanço" Then
    fraPeriodoIF.Visible = False
    fraSaldo.Visible = False
    fraFormato.Visible = False
    dtpPeriodoIni.CustomFormat = "dd/MM/yyyy"
    dtpPeriodoFim.CustomFormat = "dd/MM/yyyy"
    PanNumPagina.Visible = True
    PanNumPagina.Top = 5600
  End If
  'Oculta o filtro de centro de custo e reorganiza o formulário
  If XFormulario <> "Razão Analítico" And XFormulario <> "Balancete Analítico" Then
    pnlCC.Visible = False
    pnlContas.Top = pnlContas.Top - XLI_DIF
    FraContas.Height = FraContas.Height - XLI_DIF
    CmdImprimir.Top = CmdImprimir.Top - XLI_DIF
    CmdCancelar.Top = CmdCancelar.Top - XLI_DIF
    Me.Height = Me.Height - XLI_DIF
  End If
  'Conectando controles
  '----------Alteração: 30/08/2016 - Filipe Roger----------
  'subConectarControleDados datCC, "SELECT * FROM ConsGENCRCombo WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY cere_cd_estruturado", Estatico
  'subConectarControleDados DatContaIni, "SELECT * FROM ConsGENPCcombo_CodEst WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY plco_cd_Estruturado", Estatico
  'subConectarControleDados DatContaFim, "SELECT * FROM ConsGENPCcombo_CodEst WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY plco_cd_Estruturado", Estatico
  CarregaListaEmpresas
  CarregaFiltros (PCodEmpresa)
  '--------------------------------------------------------
  
  Me.Caption = XFormulario
  
  dtpInicio.Value = XGD_MESATUAL
  dtpFim.Value = DateAdd("d", -1, DateAdd("m", 1, XGD_MESATUAL))
  dtpPeriodoIni.Value = XGD_MESATUAL
  dtpPeriodoFim.Value = DateAdd("d", -1, DateAdd("m", 1, XGD_MESATUAL))
  mskCC.Mask = pPCRmascara
End Sub
Private Sub CmdSair_Click()
    'PanDadosAdicionais.Visible = False
    'CmdDadosCompl.Enabled = True
End Sub
Private Sub CboContasFim_Change()
  If CboContasFim.Text <> "" Then
    DatContaFim.Recordset.Bookmark = CboContasFim.SelectedItem
    MskcontaFim.Text = CboContasFim.BoundText
  End If
End Sub
Private Sub CboContasIni_Change()
  If CboContasIni.Text <> "" Then
    DatContaIni.Recordset.Bookmark = CboContasIni.SelectedItem
    MskcontaIni.Text = CboContasIni.BoundText
  End If
End Sub
Private Sub cmdCancelar_Click()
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
  Dim XLT_EMPRESASSELECIONADAS As String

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
    XLO_COMANDO.Parameters(4).Value = "a" 'Alteração em 25/09/08 -Patrícia. Anterior: XLO_COMANDO.Parameters(4).Value = "0"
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
  '----------Alteração: 30/08/2016 - Filipe Roger----------
  XLT_EMPRESASSELECIONADAS = BuscaEmpresasSelecionadas
  XLO_COMANDO.Parameters(7).Value = XLT_EMPRESASSELECIONADAS
  '--------------------------------------------------------

    If optPlanoSegmentado.Value = True Then
        XLO_COMANDO.Parameters(8).Value = 1
    Else
        XLO_COMANDO.Parameters(8).Value = 0
    End If


  'Abre o recordset
  Set XGO_RSRELATORIO = XLO_COMANDO.Execute
  If XGO_RSRELATORIO.EOF Then
    MsgBox "Não existem lançamentos para o período escolhido", vbInformation, _
      "Relatório sem dados"
    FunImpRelRazao = False
    Me.MousePointer = vbDefault
    Exit Function
  End If
  
  Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas WHERE empr_cd_empresa = " + CStr(PCodEmpresa))

  'Carrega o relatório
  If optNormal.Value Then
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelRazaoAnalitico.rpt")
  Else
    If (optRetrato.Value) Then
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelRazaoAnaliticoLivroRetrato.rpt")
    Else
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelRazaoAnaliticoLivro.rpt")
    End If
  End If

  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO

  'Ativa os Relatórios
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("CodEmpresa").Text = PCodEmpresa
    .GetItemByName("FiltroContas").Text = Chr(34) & XLT_FiltroContas & Chr(34)
    
    If optNormal.Value Then
        .GetItemByName("FiltroPeriodo").Text = Chr(34) & XLT_FILTROPERIODO & Chr(34)
        .GetItemByName("FiltroCC").Text = Chr(34) & XLT_FILTROCC & Chr(34)
    ElseIf optLivro.Value = True Then
        If chkExibirCCusto.Value = 1 Then
            .GetItemByName("FiltroCC").Text = Chr(34) & XLT_FILTROCC & Chr(34)
        Else
            .GetItemByName("FiltroCC").Text = Chr(34) & "" & Chr(34)
        End If
        If chkExibirPeriodoCabecalho.Value = 1 Then
            .GetItemByName("FiltroPeriodo").Text = Chr(34) & XLT_FILTROPERIODO & Chr(34)
        Else
            .GetItemByName("FiltroPeriodo").Text = Chr(34) & "" & Chr(34)
        End If
    End If
    
    If OptContasSaldo.Value = True Then
        .GetItemByName("FContas").Text = Chr(34) & "S" & Chr(34)
    Else
        .GetItemByName("FContas").Text = Chr(34) & "M" & Chr(34)
    End If
    If optLivro.Value Then
        .GetItemByName("NumPagina1").Text = Chr(34) & TxtNumPagina.Text & Chr(34)
    End If
    
    '----------Alteração: 30/08/2016 - Filipe Roger----------
    .GetItemByName("FiltroEmpresa").Text = Chr(34) & "Empresas: " & XLT_FILTROEMPRESA & Chr(34)
    '--------------------------------------------------------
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
  Dim XLT_EMPRESASSELECIONADAS As String
'  Dim XLT_FILTROCC As String
  
  With XLO_COMANDO
    .CommandTimeout = 0
    .CommandText = "sp_CONRelBalanceteMultiEmpresa"
    .CommandType = adCmdStoredProc
    Set XLO_COMANDO.ActiveConnection = ConexaoRelatorio
    'Cria automaticamente todos os parâmetros dentro do objeto Comando
    .Parameters.Refresh
  End With

  'FILTRO DO PERÍODO
  If XFormulario = "Balancete do Exercício" Then
    XLD_DATAINI = Format(dtpPeriodoIni.Value, "dd/MM/yyyy")
    XLD_DATAFIM = Format(dtpPeriodoFim.Value, "dd/MM/yyyy")
  ElseIf XFormulario = "Balancete Analítico" Then
        XLD_DATAINI = Format(dtpPeriodoIni.Value, "dd/MM/yyyy")
        XLD_DATAFIM = Format(dtpPeriodoFim.Value, "dd/MM/yyyy")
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
    XLO_COMANDO.Parameters(4).Value = "a" 'Alteração em 25/09/08 -Patrícia. Anterior: XLO_COMANDO.Parameters(4).Value = "0"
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
  '----------Alteração: 30/08/2016 - Filipe Roger----------
  XLT_EMPRESASSELECIONADAS = BuscaEmpresasSelecionadas
  XLO_COMANDO.Parameters(6).Value = XLT_EMPRESASSELECIONADAS
  '--------------------------------------------------------
  
    If optPlanoSegmentado.Value = True Then
        XLO_COMANDO.Parameters(9).Value = 1
    Else
        XLO_COMANDO.Parameters(9).Value = 0
    End If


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
    If optRetrato.Value = True Then
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelBalanceteExercicioRetrato.rpt")
    Else
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelBalanceteExercicioPaisagem.rpt")
    End If
    
  ElseIf XFormulario = "Balancete Analítico" Then
    If (optRetrato.Value = True) Then
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelBalanceteAnaliticoRetrato.rpt")
    Else
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelBalanceteAnaliticoPaisagem.rpt")
    End If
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
    '----------Alteração: 30/08/2016 - Filipe Roger----------
    .GetItemByName("FiltroEmpresa").Text = Chr(34) & "Empresas: " & XLT_FILTROEMPRESA & Chr(34)
    '--------------------------------------------------------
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
  Dim XLT_EMPRESASSELECIONADAS As String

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
    XLD_DATAINI = dtpPeriodoIni.Value
    XLD_DATAFIM = dtpPeriodoFim.Value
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
    XLO_COMANDO.Parameters(4).Value = "a" 'Alteração em 25/09/08 -Patrícia. Anterior: XLO_COMANDO.Parameters(4).Value = "0"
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
  '----------Alteração: 30/08/2016 - Filipe Roger----------
  XLT_EMPRESASSELECIONADAS = BuscaEmpresasSelecionadas
  XLO_COMANDO.Parameters(6).Value = XLT_EMPRESASSELECIONADAS
  '--------------------------------------------------------
  If optPlanoSegmentado.Value = True Then
      XLO_COMANDO.Parameters(7).Value = 1
  Else
      XLO_COMANDO.Parameters(7).Value = 0
  End If

  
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
  If optRetrato.Value = True Then
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelBalancoRetrato.rpt")
  Else
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelBalancoPaisagem.rpt")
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
    
    '----------Alteração: 30/08/2016 - Filipe Roger----------
    .GetItemByName("FiltroEmpresa").Text = Chr(34) & "Empresas: " & XLT_FILTROEMPRESA & Chr(34)
    '--------------------------------------------------------
  End With
  With FrmVisRelatorios
    .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    .SubVerRelatorio XGR_RELATORIO, ""
  End With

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
    PanNumPagina.Visible = True
    CmdCancelar.Top = 7920
    CmdImprimir.Top = 7920
    'FrmRelRazao.Height = 6830
    FrmRelRazao.Height = 8800
End Sub
Private Sub optNormal_Click()
    PanNumPagina.Visible = False
    CmdCancelar.Top = 6100
    CmdImprimir.Top = 6100
    'FrmRelRazao.Height = 5700
    FrmRelRazao.Height = 7000
End Sub

Private Sub optPlanoNormal_Click()
    mskCC.Enabled = True
    cboCC.Enabled = True
    cmdCC.Enabled = True
    
    
    cboCC.BoundText = 0
    cboCC.Text = ""
    mskCC.PromptInclude = False
    mskCC.Text = ""
    mskCC.PromptInclude = True
    
    CboContasIni.BoundText = 0
    CboContasIni.Text = ""
    MskcontaIni.Text = ""
  
    CboContasFim.BoundText = 0
    CboContasFim.Text = ""
    MskcontaFim.Text = ""
    
  
    subConectarControleDados datCC, "SELECT * FROM ConsGENCRCombo WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY cere_cd_estruturado", Estatico
    subConectarControleDados DatContaIni, "SELECT * FROM ConsGENPCcombo_CodEst WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY plco_cd_Estruturado", Estatico
    subConectarControleDados DatContaFim, "SELECT * FROM ConsGENPCcombo_CodEst WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY plco_cd_Estruturado", Estatico
End Sub

Private Sub optPlanoSegmentado_Click()
    cboCC.BoundText = 0
    cboCC.Text = ""
    mskCC.PromptInclude = False
    mskCC.Text = ""
    mskCC.PromptInclude = True
    
    CboContasIni.BoundText = 0
    CboContasIni.Text = ""
    MskcontaIni.Text = ""
  
    CboContasFim.BoundText = 0
    CboContasFim.Text = ""
    MskcontaFim.Text = ""
  
    mskCC.Enabled = False
    cboCC.Enabled = False
    cmdCC.Enabled = False
    
    subConectarControleDados DatContaIni, "SELECT * FROM ConsGENPCSegmentadoCombo_CodEst WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY plco_cd_Estruturado", Estatico
    subConectarControleDados DatContaFim, "SELECT * FROM ConsGENPCSegmentadoCombo_CodEst WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY plco_cd_Estruturado", Estatico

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


Private Sub CarregaListaEmpresas()
    Dim XLO_EMPRESA As ADODB.Recordset
    Dim XLT_SQL As String
    Dim XLI_INDICEEMPRESAATUAL As Integer
    Dim XLI_I As Integer

    XLT_SQL = "SELECT Empresas.empr_cd_Empresa, empr_tx_Fantasia, empr_tx_RazaoSocial, empr_tx_CGC " & _
               "FROM Empresas INNER JOIN FuncionarioEmpresa ON FuncionarioEmpresa.empr_cd_empresa = Empresas.empr_cd_empresa " & _
               "WHERE FuncionarioEmpresa.func_cd_operador = " & func_cd_operador & " " & _
               "ORDER BY empr_tx_Fantasia "

    SubQOpenRecordset XLO_EMPRESA, XLT_SQL, Estatico

    If Not XLO_EMPRESA.EOF Then
       XLI_INDICEEMPRESAATUAL = 0
        XLO_EMPRESA.MoveFirst
        While Not XLO_EMPRESA.EOF

          'Adiciona a empresa à lista
          lsbEmpresas.AddItem (XLO_EMPRESA.Fields("empr_cd_Empresa").Value & " - " & XLO_EMPRESA.Fields("empr_tx_Fantasia").Value & " (" & XLO_EMPRESA.Fields("empr_tx_CGC").Value & ")")

          'Guarda o indice da empresa atual que foi adiciona na lista
          If XLO_EMPRESA.Fields("empr_cd_Empresa").Value = PCodEmpresa Then
              XLI_INDICEEMPRESAATUAL = XLI_I
          End If

          XLI_I = XLI_I + 1
          XLO_EMPRESA.MoveNext

        Wend

        'Seleciona a empresa atual na lista
        lsbEmpresas.Selected(XLI_INDICEEMPRESAATUAL) = True

    End If

  XLO_EMPRESA.Close
  Set XLO_EMPRESA = Nothing

End Sub

Public Function BuscaEmpresasSelecionadas() As String
    Dim XLT_CODEMPRESAS As String
    Dim XLI_I As Integer

    XLT_CODEMPRESAS = ""
    XLT_FILTROEMPRESA = ""

    For XLI_I = 0 To lsbEmpresas.ListCount - 1
        If lsbEmpresas.Selected(XLI_I) Then
              XLT_CODEMPRESAS = XLT_CODEMPRESAS & RTrim(LTrim(Split(lsbEmpresas.List(XLI_I), "-")(0))) & ", "
              XLT_FILTROEMPRESA = XLT_FILTROEMPRESA & RTrim(Split(lsbEmpresas.List(XLI_I), "(")(0)) & ", "
        End If

    Next XLI_I

    If XLT_CODEMPRESAS = "" Then
        XLT_CODEMPRESAS = "0"
    Else
        XLT_CODEMPRESAS = Mid(XLT_CODEMPRESAS, 1, Len(XLT_CODEMPRESAS) - 2)
        XLT_FILTROEMPRESA = Mid(XLT_FILTROEMPRESA, 1, Len(XLT_FILTROEMPRESA) - 2)
    End If

    BuscaEmpresasSelecionadas = XLT_CODEMPRESAS

End Function

Private Sub lsbEmpresas_Click()

    CarregaFiltros (BuscaEmpresasSelecionadas)

End Sub

Private Sub CarregaFiltros(XLT_EMPRESAS As String)
     Dim XLI_I As Integer
     Dim XLI_COUNT As Integer

     For XLI_I = 0 To lsbEmpresas.ListCount - 1
         If lsbEmpresas.Selected(XLI_I) Then
            XLI_COUNT = XLI_COUNT + 1
         End If
     Next XLI_I

     If XLI_COUNT = 1 Then
        cboCC.Enabled = True
        CboContasIni.Enabled = True
        CboContasFim.Enabled = True
        mskCC.Enabled = True
        MskcontaIni.Enabled = True
        MskcontaFim.Enabled = True
        subConectarControleDados datCC, "SELECT * FROM ConsGENCRCombo WHERE empr_cd_empresa IN (" & XLT_EMPRESAS & ") ORDER BY cere_cd_estruturado", Estatico
        subConectarControleDados DatContaIni, "SELECT * FROM ConsGENPCcombo_CodEst WHERE empr_cd_empresa IN (" & XLT_EMPRESAS & ") ORDER BY plco_cd_Estruturado", Estatico
        subConectarControleDados DatContaFim, "SELECT * FROM ConsGENPCcombo_CodEst WHERE empr_cd_empresa IN (" & XLT_EMPRESAS & ") ORDER BY plco_cd_Estruturado", Estatico
    Else
        cboCC.Enabled = False
        CboContasIni.Enabled = False
        CboContasFim.Enabled = False
        mskCC.Enabled = False
        MskcontaIni.Enabled = False
        MskcontaFim.Enabled = False
    End If
End Sub

Private Sub ChkSelecionarEmpresas_Click()

    Dim XLI_I As Integer
    For XLI_I = 0 To lsbEmpresas.ListCount - 1
        lsbEmpresas.Selected(XLI_I) = ChkSelecionarEmpresas.Value
    Next XLI_I

    If ChkSelecionarEmpresas.Value = 1 Then
        ChkSelecionarEmpresas.Caption = "Remover seleção"
    Else
        ChkSelecionarEmpresas.Caption = "Selecionar todas"
    End If

    cboCC.Enabled = False
    CboContasIni.Enabled = False
    CboContasFim.Enabled = False
    mskCC.Enabled = False
    MskcontaIni.Enabled = False
    MskcontaFim.Enabled = False
End Sub

VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmCadLanc 
   AutoRedraw      =   -1  'True
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Cadastro de Lançamentos"
   ClientHeight    =   5760
   ClientLeft      =   45
   ClientTop       =   1350
   ClientWidth     =   8745
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   FontTransparent =   0   'False
   Icon            =   "FrmCadLanc.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   101.601
   ScaleMode       =   0  'User
   ScaleWidth      =   110.39
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdGravar 
      Caption         =   "&Gravar"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   2520
      TabIndex        =   14
      Top             =   5280
      Width           =   1335
   End
   Begin VB.CommandButton cmdDesistir 
      Caption         =   "&Sair"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   5040
      TabIndex        =   15
      Top             =   5280
      Width           =   1335
   End
   Begin MSAdodcLib.Adodc DatPcrCredito 
      Height          =   330
      Left            =   2820
      Top             =   3000
      Visible         =   0   'False
      Width           =   2595
      _ExtentX        =   4577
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
      Caption         =   "DatPcrCredito"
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
   Begin MSAdodcLib.Adodc DatContaCredito 
      Height          =   330
      Left            =   2820
      Top             =   2640
      Visible         =   0   'False
      Width           =   2595
      _ExtentX        =   4577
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
      Caption         =   "DatContaCredito"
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
   Begin MSAdodcLib.Adodc DatPcrDebito 
      Height          =   330
      Left            =   2820
      Top             =   1680
      Visible         =   0   'False
      Width           =   2565
      _ExtentX        =   4524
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
      Caption         =   "DatPCR"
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
   Begin MSAdodcLib.Adodc DatContaDebito 
      Height          =   345
      Left            =   2820
      Top             =   1320
      Visible         =   0   'False
      Width           =   2565
      _ExtentX        =   4524
      _ExtentY        =   609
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
      Caption         =   "DatContaDebito"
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
   Begin Threed.SSPanel SSPanel1 
      Align           =   1  'Align Top
      Height          =   5175
      Left            =   0
      TabIndex        =   21
      Top             =   0
      Width           =   8745
      _Version        =   65536
      _ExtentX        =   15425
      _ExtentY        =   9128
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
      Begin VB.TextBox TxtCodDoc 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         HideSelection   =   0   'False
         Left            =   7035
         MaxLength       =   10
         TabIndex        =   11
         Top             =   3720
         Width           =   1020
      End
      Begin VB.TextBox txtObs 
         Height          =   645
         Left            =   1440
         MaxLength       =   255
         MultiLine       =   -1  'True
         TabIndex        =   13
         Top             =   4440
         Width           =   6615
      End
      Begin VB.Frame Frame1 
         Caption         =   " Total: "
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   3660
         TabIndex        =   33
         Top             =   60
         Width           =   4935
         Begin VB.Label Label4 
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
            Height          =   195
            Left            =   3420
            TabIndex        =   39
            Top             =   240
            Width           =   615
         End
         Begin VB.Label lblSaldo 
            Caption         =   "0000000000000"
            ForeColor       =   &H000000C0&
            Height          =   195
            Left            =   3420
            TabIndex        =   38
            Top             =   480
            Width           =   1395
         End
         Begin VB.Label lblCredito 
            Caption         =   "0000000000000"
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   1800
            TabIndex        =   37
            Top             =   480
            Width           =   1395
         End
         Begin VB.Label lblDebito 
            Caption         =   "0000000000000"
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   180
            TabIndex        =   36
            Top             =   480
            Width           =   1400
         End
         Begin VB.Label Label2 
            Caption         =   "Débito:"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   180
            TabIndex        =   35
            Top             =   240
            Width           =   555
         End
         Begin VB.Label Label1 
            Caption         =   "Crédito:"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   1800
            TabIndex        =   34
            Top             =   240
            Width           =   615
         End
      End
      Begin VB.TextBox txtValor 
         Alignment       =   1  'Right Justify
         BeginProperty DataFormat 
            Type            =   1
            Format          =   """R$ ""#.##0,0000;(""R$ ""#.##0,0000)"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   2
         EndProperty
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1425
         TabIndex        =   10
         Top             =   3720
         Width           =   1995
      End
      Begin Threed.SSFrame FraDebito 
         Height          =   1260
         Left            =   120
         TabIndex        =   22
         Top             =   960
         Width           =   8490
         _Version        =   65536
         _ExtentX        =   14975
         _ExtentY        =   2222
         _StockProps     =   14
         Caption         =   "Debitar:"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin MSMask.MaskEdBox mskContaDebito 
            Height          =   330
            Left            =   1320
            TabIndex        =   2
            Top             =   360
            Width           =   975
            _ExtentX        =   1720
            _ExtentY        =   582
            _Version        =   393216
            PromptInclude   =   0   'False
            MaxLength       =   7
            PromptChar      =   "_"
         End
         Begin MSDataListLib.DataCombo cboContaDebito 
            Bindings        =   "FrmCadLanc.frx":0442
            Height          =   330
            Left            =   2340
            TabIndex        =   3
            Top             =   360
            Width           =   5595
            _ExtentX        =   9869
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
         Begin MSMask.MaskEdBox mskPcrDebito 
            Height          =   330
            Left            =   1320
            TabIndex        =   4
            Top             =   720
            Width           =   975
            _ExtentX        =   1720
            _ExtentY        =   582
            _Version        =   393216
            Enabled         =   0   'False
            MaxLength       =   20
            PromptChar      =   " "
         End
         Begin MSDataListLib.DataCombo cboPcrDebito 
            Bindings        =   "FrmCadLanc.frx":045F
            Height          =   330
            Left            =   2340
            TabIndex        =   5
            Top             =   720
            Width           =   5595
            _ExtentX        =   9869
            _ExtentY        =   582
            _Version        =   393216
            Enabled         =   0   'False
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
         Begin Threed.SSCommand cmdContaDebito 
            Height          =   315
            Left            =   7980
            TabIndex        =   16
            Top             =   360
            Width           =   375
            _Version        =   65536
            _ExtentX        =   661
            _ExtentY        =   556
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            MouseIcon       =   "FrmCadLanc.frx":047A
            Picture         =   "FrmCadLanc.frx":08CC
         End
         Begin Threed.SSCommand cmdPcrDebito 
            Height          =   315
            Left            =   7980
            TabIndex        =   17
            Top             =   720
            Width           =   375
            _Version        =   65536
            _ExtentX        =   661
            _ExtentY        =   556
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Enabled         =   0   'False
            MouseIcon       =   "FrmCadLanc.frx":09DE
            Picture         =   "FrmCadLanc.frx":0E30
         End
         Begin VB.Label lbl_ContaDeb 
            Alignment       =   1  'Right Justify
            Caption         =   "Conta Contábil:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   120
            TabIndex        =   24
            Top             =   420
            Width           =   1155
         End
         Begin VB.Label lbl_ccDeb 
            Alignment       =   1  'Right Justify
            Caption         =   "Centro Custo:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   240
            TabIndex        =   23
            Top             =   795
            Width           =   1035
         End
      End
      Begin MSAdodcLib.Adodc DatHistorico 
         Height          =   330
         Left            =   2880
         Top             =   4080
         Visible         =   0   'False
         Width           =   2520
         _ExtentX        =   4445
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
         Caption         =   "DatHistorico"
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
      Begin MSDataListLib.DataCombo CboHistorico 
         Bindings        =   "FrmCadLanc.frx":0F42
         Height          =   315
         Left            =   1410
         TabIndex        =   12
         Top             =   4080
         Width           =   6645
         _ExtentX        =   11721
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "hist_tx_descricao"
         BoundColumn     =   "hist_cd_historico"
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin Threed.SSCommand CmdLimparHistorico 
         Height          =   330
         Left            =   8100
         TabIndex        =   20
         Top             =   4080
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   582
         _StockProps     =   78
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MouseIcon       =   "FrmCadLanc.frx":0F5D
         Picture         =   "FrmCadLanc.frx":13AF
      End
      Begin Threed.SSFrame FraCredito 
         Height          =   1260
         Left            =   120
         TabIndex        =   25
         Top             =   2280
         Width           =   8505
         _Version        =   65536
         _ExtentX        =   15002
         _ExtentY        =   2222
         _StockProps     =   14
         Caption         =   "Creditar:"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin MSMask.MaskEdBox mskContaCredito 
            Height          =   330
            Left            =   1320
            TabIndex        =   6
            Top             =   360
            Width           =   975
            _ExtentX        =   1720
            _ExtentY        =   582
            _Version        =   393216
            PromptInclude   =   0   'False
            MaxLength       =   7
            PromptChar      =   "_"
         End
         Begin MSDataListLib.DataCombo cboContaCredito 
            Bindings        =   "FrmCadLanc.frx":14C1
            Height          =   330
            Left            =   2340
            TabIndex        =   7
            Top             =   360
            Width           =   5595
            _ExtentX        =   9869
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
         Begin MSDataListLib.DataCombo cboPcrCredito 
            Bindings        =   "FrmCadLanc.frx":14DF
            Height          =   330
            Left            =   2340
            TabIndex        =   9
            Top             =   720
            Width           =   5595
            _ExtentX        =   9869
            _ExtentY        =   582
            _Version        =   393216
            Enabled         =   0   'False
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
         Begin Threed.SSCommand cmdContaCredito 
            Height          =   315
            Left            =   7980
            TabIndex        =   18
            Top             =   360
            Width           =   375
            _Version        =   65536
            _ExtentX        =   661
            _ExtentY        =   556
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            MouseIcon       =   "FrmCadLanc.frx":14FB
            Picture         =   "FrmCadLanc.frx":194D
         End
         Begin Threed.SSCommand cmdPcrCredito 
            Height          =   315
            Left            =   7980
            TabIndex        =   19
            Top             =   720
            Width           =   375
            _Version        =   65536
            _ExtentX        =   661
            _ExtentY        =   556
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Enabled         =   0   'False
            MouseIcon       =   "FrmCadLanc.frx":1A5F
            Picture         =   "FrmCadLanc.frx":1EB1
         End
         Begin MSMask.MaskEdBox mskPcrCredito 
            Height          =   330
            Left            =   1320
            TabIndex        =   8
            Top             =   720
            Width           =   975
            _ExtentX        =   1720
            _ExtentY        =   582
            _Version        =   393216
            Enabled         =   0   'False
            MaxLength       =   20
            PromptChar      =   " "
         End
         Begin VB.Label LbCCCred 
            Alignment       =   1  'Right Justify
            Caption         =   "Centro Custo:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   315
            TabIndex        =   27
            Top             =   795
            Width           =   975
         End
         Begin VB.Label LbContaCred 
            Alignment       =   1  'Right Justify
            Caption         =   "Conta Contábil:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   195
            TabIndex        =   26
            Top             =   420
            Width           =   1095
         End
      End
      Begin Threed.SSFrame FraLanc 
         Height          =   855
         Left            =   120
         TabIndex        =   28
         Top             =   60
         Width           =   3435
         _Version        =   65536
         _ExtentX        =   6059
         _ExtentY        =   1508
         _StockProps     =   14
         Caption         =   "Lançamento:"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin VB.TextBox txtNumLote 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            HideSelection   =   0   'False
            Left            =   2460
            MaxLength       =   3
            TabIndex        =   1
            Top             =   360
            Width           =   795
         End
         Begin MSComCtl2.DTPicker dtpData 
            Height          =   315
            Left            =   660
            TabIndex        =   0
            Top             =   360
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   556
            _Version        =   393216
            CustomFormat    =   "dd"
            Format          =   46268417
            CurrentDate     =   37558
         End
         Begin VB.Label lbl_dataLanc 
            Alignment       =   1  'Right Justify
            Caption         =   "Data:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   225
            Left            =   180
            TabIndex        =   30
            Top             =   420
            Width           =   390
         End
         Begin VB.Label LblLote 
            Alignment       =   1  'Right Justify
            Caption         =   "Lote:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   2040
            TabIndex        =   29
            Top             =   420
            Width           =   360
         End
      End
      Begin VB.Label LblCodDoc 
         Alignment       =   1  'Right Justify
         Caption         =   "Cód. Documento:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   5445
         TabIndex        =   40
         Top             =   3780
         Width           =   1575
      End
      Begin VB.Label LbCredito 
         Alignment       =   1  'Right Justify
         Caption         =   "Valor:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   405
         TabIndex        =   32
         Top             =   3780
         Width           =   975
      End
      Begin VB.Label lbl_historico 
         Alignment       =   1  'Right Justify
         Caption         =   "Histórico:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   480
         TabIndex        =   31
         Top             =   4140
         Width           =   885
      End
   End
End
Attribute VB_Name = "FrmCadLanc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim XFT_Sql As String                           'Armazena a string de SQL para gravar / atualizar o banco
Dim XFI_NrLote As Integer                       'Armazena o número do lote
Dim XFI_Codlanc As Integer                      'Armazena o código do lançamento
Dim XFD_Data As Date                            'Armazena a data do lançamento
Dim XFI_NrLoteAnt As Integer                    'Armazena o número do lote anterior à alteração
Dim XFI_CodLancAnt As Integer                   'Armazena o código do lançamento anterior à alteraçao
Dim XFD_DataAnt As Date                         'Armazena a data do lançamento antes da alteração
Dim XFF_DEBITO As Double, XFF_CREDITO As Double 'Guarda o total de débitos e créditos para a data e lote atual.
Dim XControle As Integer

Private Sub subLimpaCampos()
  ' Limpa os campos
  mskContaCredito = ""
  mskContaDebito = ""
  mskPcrCredito.PromptInclude = False
  mskPcrCredito.Text = ""
  mskPcrCredito.PromptInclude = True
  mskPcrDebito.PromptInclude = False
  mskPcrDebito = ""
  mskPcrDebito.PromptInclude = True
  txtValor.Text = ""
  cboContaDebito.Text = ""
  cboContaDebito.BoundText = ""
  cboPcrDebito.BoundText = ""
  cboPcrDebito.Text = ""
  cboContaCredito.BoundText = ""
  cboContaCredito.Text = ""
  cboPcrCredito.BoundText = ""
  cboPcrCredito.Text = ""
  cboPcrCredito.Enabled = False
  cboPcrDebito.Enabled = False
  mskPcrCredito.Enabled = False
  mskPcrDebito.Enabled = False
  cmdPcrCredito.Enabled = False
  cmdPcrDebito.Enabled = False
End Sub

Private Function FunDefinirData() As Date
  Dim XLO_RSDATA As ADODB.Recordset

  Set XLO_RSDATA = Conexao.Execute("SELECT Max(lanc_dt_data) as Data FROM Lancamentos " & _
    "WHERE lanc_dt_data >= " & FunNuloData(XGD_MESATUAL, NomeSgbd) & _
    " AND lanc_dt_data < " & FunNuloData(DateAdd("m", 1, XGD_MESATUAL), NomeSgbd) & _
    " AND empr_cd_empresa = " & PCodEmpresa)
  If Not IsNull(XLO_RSDATA("data").Value) Then
    FunDefinirData = XLO_RSDATA("data").Value
  Else
    FunDefinirData = CDate("01/" & Format(XGD_MESATUAL, "mm/yyyy"))
  End If
End Function

Private Sub subSumLote()
  Dim XLF_DEBITO As Double, XLF_CREDITO As Double, XLF_Saldo As Double
  
  'Calcula o total de créditos de de débitos para o dia e lote indicados.
  subSumDebCred XFD_Data, XFI_NrLote, XLF_CREDITO, XLF_DEBITO, XLF_Saldo
  
  lblDebito.Caption = Format(XLF_DEBITO, "Standard")
  lblCredito.Caption = Format(XLF_CREDITO, "Standard")
  lblSaldo.Caption = Format(XLF_Saldo, "Standard")
  
  If XLF_Saldo <> 0 Then
    lblSaldo.ForeColor = vbRed
  Else
    lblSaldo.ForeColor = vbBlue
  End If
  
End Sub

Private Sub cboContaCredito_Change()
  If Not IsNull(cboContaCredito.SelectedItem) Then
    DatContaCredito.Recordset.Bookmark = cboContaCredito.SelectedItem
    If (DatContaCredito.Recordset("natu_cd_natureza").Value = 1 Or _
      DatContaCredito.Recordset("natu_cd_natureza").Value = 2) And _
      XGB_APROPRIACRATIVOPASS = False Then
      mskPcrCredito.PromptInclude = False
      mskPcrCredito.Text = ""
      mskPcrCredito.PromptInclude = True
      cboPcrCredito.Text = ""
      mskPcrCredito.Enabled = False
      cboPcrCredito.Enabled = False
      cmdPcrCredito.Enabled = False
    ElseIf DatContaCredito.Recordset("natu_cd_natureza").Value = 3 Or _
      DatContaCredito.Recordset("natu_cd_natureza").Value = 4 Or _
      XGB_APROPRIACRATIVOPASS = True Then
      mskPcrCredito.Enabled = True
      cboPcrCredito.Enabled = True
      cmdPcrCredito.Enabled = True
    End If
    mskContaCredito.Text = cboContaCredito.BoundText
  End If
End Sub

Private Sub cboContaCredito_DblClick(Area As Integer)

    XFormForn = "FrmCadLanc"
    FrmContaContabil.Show 1
    mskContaCredito.Text = XGV_CodContabil
    mskContaCredito_LostFocus
                
End Sub

Private Sub cboContaDebito_Change()
  'verifica se eh receita/despesa e habilita ou nao o centrro de custos
  If Not IsNull(cboContaDebito.SelectedItem) Then
    DatContaDebito.Recordset.Bookmark = cboContaDebito.SelectedItem
    If (DatContaDebito.Recordset("natu_cd_natureza").Value = 1 Or _
      DatContaDebito.Recordset("natu_cd_natureza").Value = 2) And _
      XGB_APROPRIACRATIVOPASS = False Then
      mskPcrDebito.PromptInclude = False
      mskPcrDebito.Text = ""
      mskPcrDebito.PromptInclude = True
      cboPcrDebito.Text = ""
      mskPcrDebito.Enabled = False
      cboPcrDebito.Enabled = False
      cmdPcrDebito.Enabled = False
    ElseIf DatContaDebito.Recordset("natu_cd_natureza").Value = 3 Or _
      DatContaDebito.Recordset("natu_cd_natureza").Value = 4 Or _
      XGB_APROPRIACRATIVOPASS = True Then
      mskPcrDebito.Enabled = True
      cboPcrDebito.Enabled = True
      cmdPcrDebito.Enabled = True
    End If
    mskContaDebito.Text = cboContaDebito.BoundText
  End If
End Sub

Private Sub cboContaDebito_DblClick(Area As Integer)

    XFormForn = "FrmCadLanc"
    FrmContaContabil.Show 1
    mskContaDebito.Text = XGV_CodContabil
    mskContaDebito_LostFocus
                
End Sub

Private Sub CboHistorico_Change()
  txtObs.Text = CboHistorico.BoundText & " "
  txtObs.SelStart = Len(txtObs.Text)
End Sub

Private Sub cboPcrCredito_LostFocus()
  If cboPcrCredito.Text <> "" Then
    DatPcrCredito.Recordset.Bookmark = cboPcrCredito.SelectedItem
    If DatPcrCredito.Recordset.Fields("cere_tx_tipo") <> "A" Then
        MsgBox "O Centro de Custo deve ser analítico para ser atribuido ao crédito do lançamento", vbCritical, "Centro de Custo Sintético"
        cboPcrCredito.BoundText = mskPcrCredito.Text
        cboPcrCredito.SetFocus
        Exit Sub
    End If
    mskPcrCredito.Text = cboPcrCredito.BoundText
  End If
End Sub

Private Sub cboPcrDebito_LostFocus()
  If cboPcrDebito.Text <> "" Then
    DatPcrDebito.Recordset.Bookmark = cboPcrDebito.SelectedItem
    If DatPcrDebito.Recordset.Fields("cere_tx_tipo") <> "A" Then
        MsgBox "O Centro de Custo deve ser analítico para ser atribuido ao débito do lançamento", vbCritical, "Centro de Custo Sintético"
        cboPcrDebito.BoundText = mskPcrDebito.Text
        cboPcrDebito.SetFocus
        Exit Sub
    End If
    mskPcrDebito.Text = cboPcrDebito.BoundText
  End If
End Sub

Private Sub cmdPcrCredito_Click()
  cboPcrCredito.Text = ""
  mskPcrCredito.PromptInclude = False
  mskPcrCredito.Text = ""
  mskPcrCredito.PromptInclude = True
End Sub

Private Sub cmdPcrDebito_Click()
  cboPcrDebito.Text = ""
  mskPcrDebito.PromptInclude = False
  mskPcrDebito.Text = ""
  mskPcrDebito.PromptInclude = True
End Sub

Private Sub cmdContaCredito_Click()
  cboContaCredito.Text = ""
  mskContaCredito.Text = ""
  mskPcrCredito.Enabled = False
  mskPcrCredito.PromptInclude = False
  mskPcrCredito.Text = ""
  mskPcrCredito.PromptInclude = True
  cboPcrCredito.Enabled = False
  cboPcrCredito.Text = ""
  cmdPcrCredito.Enabled = False
End Sub

Private Sub cmdContaDebito_Click()
  cboContaDebito.Text = ""
  mskContaDebito.Text = ""
  mskPcrDebito.Enabled = False
  mskPcrDebito.PromptInclude = False
  mskPcrDebito.Text = ""
  mskPcrDebito.PromptInclude = True
  cboPcrDebito.Enabled = False
  cboPcrDebito.Text = ""
  cmdPcrDebito.Enabled = False
End Sub

Private Sub CmdDesistir_Click()
  Unload Me
End Sub

Private Sub CmdGravar_Click()
  Dim XLI_PcrDebito As String
  Dim XLI_PcrCredito As String
  Dim XLT_ContaDebito As String
  Dim XLT_ContaCredito As String
  Dim XLO_RSLANC As New ADODB.Recordset
  Dim XLD_RsData As ADODB.Recordset
  
  SubQOpenRecordset XLD_RsData, _
    "SELECT * From Fechamento " & _
    "WHERE fech_dt_Mes = " & FunNuloData(XFD_Data, NomeSgbd) & " AND " & _
    " empr_cd_empresa = " & PCodEmpresa, Estatico
  
  'Verifica a consistência dos dados escolhidos
  If FunTestaDados = False Then Exit Sub
  
  'Passando os valores para as variáveis de gravação
  If Not (cboContaDebito.Text = "") Then
    XLT_ContaDebito = DatContaDebito.Recordset.Fields("plco_cd_Conta").Value
  Else
    XLT_ContaDebito = ""
  End If
  If Not (cboContaCredito.Text = "") Then
    XLT_ContaCredito = DatContaCredito.Recordset.Fields("plco_cd_Conta").Value
  Else
    XLT_ContaCredito = ""
  End If
  If Not (cboPcrDebito = "") Then
    XLI_PcrDebito = DatPcrDebito.Recordset.Fields("cere_cd_Pcr").Value
  Else
    XLI_PcrDebito = ""
  End If
  If Not (cboPcrCredito = "") Then
    XLI_PcrCredito = DatPcrCredito.Recordset.Fields("cere_cd_Pcr").Value
  Else
    XLI_PcrCredito = ""
  End If
  
  'Inicia a transação
  If (XInserir = "I") Then
    XFI_Codlanc = funDefinirCodigoLanc(XFD_Data, txtNumLote.Text)
    SubQOpenRecordset XLO_RSLANC, _
      "SELECT * FROM lancamentos " & _
      "WHERE lanc_cd_lanc = -1 " & _
      " AND empr_cd_empresa = " & PCodEmpresa, Dinamico
    XLO_RSLANC.AddNew
    XLO_RSLANC("lanc_dt_data").Value = XFD_Data
    XLO_RSLANC("lanc_nr_Lote").Value = XFI_NrLote
    XLO_RSLANC("lanc_cd_Lanc").Value = XFI_Codlanc
  ElseIf (XInserir = "A") Then
    'Abre o RecordSet
    SubQOpenRecordset XLO_RSLANC, _
      "SELECT * FROM Lancamentos " & _
      "WHERE   lanc_dt_data = " & FunNuloData(XFD_DataAnt, NomeSgbd) & " AND " & _
      " lanc_nr_Lote = " & XFI_NrLoteAnt & " AND " & _
      " lanc_cd_Lanc = " & XFI_CodLancAnt & " AND " & _
      " empr_cd_empresa = " & PCodEmpresa, Dinamico
  End If
  
  
  If (TxtCodDoc.Text = "" And IsNull(XLO_RSLANC("lanc_cd_Patrimonio").Value)) Then
    MsgBox "Documento é campo obrigatório", vbCritical, "Erro"
    Exit Sub
  End If
  
  'grava os campos na tabela - tanto insere como atualiza
  XLO_RSLANC("lanc_dt_data").Value = XFD_Data
  XLO_RSLANC("Lanc_nr_Lote").Value = XFI_NrLote
  XLO_RSLANC("lanc_cd_lanc").Value = XFI_Codlanc
  XLO_RSLANC("plco_cd_Debito").Value = funNull(XLT_ContaDebito)
  XLO_RSLANC("cere_cd_PcrDebitar").Value = funNull(XLI_PcrDebito)
  XLO_RSLANC("plco_cd_Credito").Value = funNull(XLT_ContaCredito)
  XLO_RSLANC("cere_cd_PcrCreditar").Value = funNull(XLI_PcrCredito)
  XLO_RSLANC("lanc_vl_Valor").Value = CDbl(txtValor.Text)
  XLO_RSLANC("lanc_tx_historico").Value = txtObs.Text
  XLO_RSLANC("empr_cd_empresa").Value = PCodEmpresa
  XLO_RSLANC("lanc_cd_OrigemFin").Value = funNull(TxtCodDoc.Text)
  
  'gravacao dos campos para Custo
  XLO_RSLANC!lanc_tx_DescCustos = txtObs.Text
  XLO_RSLANC.Update
  
  'Atualizando o campo de histórico
  CboHistorico_Change
    
  If (XInserir = "I") Then
    subLimpaCampos
    subSumLote
    mskContaDebito.SetFocus
  Else
    Unload Me
  End If
End Sub

Private Sub CmdLimparHistorico_Click()
  CboHistorico.BoundText = 0
  CboHistorico.Text = ""
End Sub

Private Sub DTPData_Change()
  If (XFD_DataAnt <> dtpData.Value) Or (XInserir = "I") Then
    If (Month(dtpData.Value) = Month(XGD_MESATUAL)) And _
      (Year(dtpData.Value) = Year(XGD_MESATUAL)) Then
      XFD_Data = dtpData.Value
      XFI_NrLote = FunDefinirNumeroLote(dtpData.Value)
      txtNumLote.Text = XFI_NrLote
      XFI_Codlanc = funDefinirCodigoLanc(XFD_Data, XFI_NrLote)
      subSumLote
    Else
      MsgBox "O mês/ano do lançamento não é válido. " & Chr(13) & _
        "Ele deve ser o mesmo que o mês contábil atual.", vbCritical, "Erro na data"
      dtpData.SetFocus
    End If
  End If
End Sub

Private Sub DTPData_LostFocus()
  If (XFD_DataAnt <> dtpData.Value) Or (XInserir = "I") Then
    If (Month(dtpData.Value) = Month(XGD_MESATUAL)) And _
      (Year(dtpData.Value) = Year(XGD_MESATUAL)) Then
      XFD_Data = dtpData.Value
      XFI_NrLote = FunDefinirNumeroLote(dtpData.Value)
      txtNumLote.Text = XFI_NrLote
      XFI_Codlanc = funDefinirCodigoLanc(XFD_Data, XFI_NrLote)
      subSumLote
    Else
      MsgBox "O mês/ano do lançamento não é válido. " & Chr(13) & _
        "Ele deve ser o mesmo que o mês contábil atual.", vbCritical, "Erro na data"
      dtpData.SetFocus
    End If
  End If
End Sub

Private Sub Form_Load()
  Dim XLO_RSLANC As New ADODB.Recordset
  
  subConectarControleDadosNV DatHistorico, "SELECT * FROM Historicos ORDER BY hist_tx_descricao", Estatico
  subConectarControleDadosNV DatPcrDebito, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY cere_cd_estruturado", Estatico
  subConectarControleDadosNV DatContaDebito, "SELECT * FROM ConsGENPCcombo_CodEst WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY plco_cd_Estruturado", Estatico
  subConectarControleDadosNV DatPcrCredito, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY cere_cd_estruturado", Estatico
  subConectarControleDadosNV DatContaCredito, "SELECT * FROM ConsGENPCcombo_CodEst WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY plco_cd_Estruturado", Estatico
  
  If (XInserir = "I") Then
    'Define a data do lançamento e o número do lote
    XFD_Data = FunDefinirData
    XFI_NrLote = FunDefinirNumeroLote(XFD_Data)
    XFI_Codlanc = funDefinirCodigoLanc(XFD_Data, XFI_NrLote)
    
    'Preenche alguns campos do formulário
    dtpData.Value = XFD_Data
    txtNumLote.Text = XFI_NrLote
    CboHistorico.Text = "Descrição do Lançamento"
  
  ElseIf (XInserir = "A") Then
    'Grava o valor das chaves nas variáveis de formulário
    XFD_Data = funDecodificarChave(Chave, Chr(10), 0)
    XFI_NrLote = funDecodificarChave(Chave, Chr(10), 1)
    XFI_Codlanc = funDecodificarChave(Chave, Chr(10), 2)
    'Grava os valores da chave nas variáveis para verificar a alteração
    XFD_DataAnt = XFD_Data
    XFI_NrLoteAnt = XFI_NrLote
    XFI_CodLancAnt = XFI_Codlanc
    
    'seta os valores nos campos visiveis ao usuario
    dtpData.Value = XFD_Data
    txtNumLote.Text = XFI_NrLote
    
    'Abre o recordset
    SubQOpenRecordset XLO_RSLANC, _
      "SELECT * From consCONLanc " & _
      "WHERE   lanc_dt_data = " & FunNuloData(XFD_Data, NomeSgbd) & " AND " & _
      " lanc_nr_Lote = " & XFI_NrLote & " And " & _
      " lanc_cd_Lanc = " & XFI_Codlanc & " AND " & _
      " empr_cd_empresa = " & PCodEmpresa, Estatico
    
    'Atribui os valores do lançamento aos respectivos campos
    If (Not IsNull(XLO_RSLANC("plcoDebito"))) Then mskContaDebito.Text = XLO_RSLANC("plcoDebito").Value
    If (Not IsNull(XLO_RSLANC("plcoCredito"))) Then mskContaCredito.Text = XLO_RSLANC("plcoCredito").Value
    If (Not IsNull(XLO_RSLANC("pcrDebito"))) Then mskPcrDebito.Text = XLO_RSLANC("pcrDebito").Value
    If (Not IsNull(XLO_RSLANC("pcrCredito"))) Then mskPcrCredito.Text = XLO_RSLANC("pcrCredito").Value
    If (Not IsNull(XLO_RSLANC("lanc_vl_Valor"))) Then txtValor = XLO_RSLANC("lanc_vl_Valor").Value
    If (Not IsNull(XLO_RSLANC("lanc_cd_OrigemFin"))) Then TxtCodDoc.Text = XLO_RSLANC("lanc_cd_OrigemFin").Value
    'CboHistorico.Text = XLO_RSLANC("lanc_tx_historico")
    txtObs.Text = XLO_RSLANC("lanc_tx_historico")
    
'    If XLO_RSLANC("Origem") = "QualiCont" Then
        TxtCodDoc.Enabled = True
'    Else
'        TxtCodDoc.Enabled = False
'    End If
    
    'Executa a rotina de formatação dos campos
    mskContaDebito_LostFocus
    mskPcrDebito_LostFocus
    mskContaCredito_LostFocus
    MskPcrCredito_LostFocus
    txtValor_LostFocus
  End If
  
  mskPcrDebito.Mask = pPCRmascara
  mskPcrCredito.Mask = pPCRmascara
  'Calcula o total de debitos e créditos.
  subSumLote
End Sub

Private Sub mskContaCredito_LostFocus()
  If mskContaCredito.Text = "" Then
    cboContaCredito.Text = ""
  Else
    cboContaCredito.BoundText = mskContaCredito.Text
    If Not IsNull(cboContaCredito.SelectedItem) Then DatContaCredito.Recordset.Bookmark = cboContaCredito.SelectedItem
    If cboContaCredito.Text = "" Then
      MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
      mskContaCredito.SetFocus
    End If
  End If
End Sub

Private Sub mskContaDebito_LostFocus()
  If mskContaDebito.Text = "" Then
    cboContaDebito.Text = ""
  Else
    cboContaDebito.BoundText = mskContaDebito.Text
    If Not IsNull(cboContaDebito.SelectedItem) Then DatContaDebito.Recordset.Bookmark = cboContaDebito.SelectedItem
    If cboContaDebito.Text = "" Then
      MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
      mskContaDebito.SetFocus
    End If
  End If
End Sub

Private Sub mskPcrCredito_GotFocus()
  subSelecionaMSK mskPcrCredito
End Sub

Private Sub MskPcrCredito_LostFocus()
  mskPcrCredito.PromptInclude = False
  If mskPcrCredito.Text = "" Then
    cboPcrCredito.Text = ""
  Else
    mskPcrCredito.PromptInclude = True
    cboPcrCredito.BoundText = mskPcrCredito.Text
    If Not IsNull(cboPcrCredito.SelectedItem) Then DatPcrCredito.Recordset.Bookmark = cboPcrCredito.SelectedItem
    If cboPcrCredito.Text = "" Then
        MsgBox "Não existe item do Centro de Custo com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
        If mskPcrCredito.Visible = True Then mskPcrCredito.SetFocus
    End If
  End If
  mskPcrCredito.PromptInclude = True
End Sub

Private Sub mskPcrDebito_GotFocus()
  subSelecionaMSK mskPcrDebito
End Sub

Private Sub mskPcrDebito_LostFocus()
  mskPcrDebito.PromptInclude = False
  If mskPcrDebito.Text = "" Then
    cboPcrDebito.Text = ""
  Else
    mskPcrDebito.PromptInclude = True
    cboPcrDebito.BoundText = mskPcrDebito.Text
    If Not IsNull(cboPcrDebito.SelectedItem) Then
        DatPcrDebito.Recordset.Bookmark = cboPcrDebito.SelectedItem
    End If
    
    If cboPcrDebito.Text = "" Then
        MsgBox "Não existe item do Centro de Custo com este código ou Centro de Custo Cancelado!", vbInformation + vbOKOnly, "ATENÇÃO"
        If mskPcrDebito.Visible = True Then mskPcrDebito.SetFocus
    End If
  End If
  mskPcrDebito.PromptInclude = True
End Sub

Private Sub txtNumLote_LostFocus()
  'Verifica se houve alteração na data ou número do lote do lançamento
  If (XFD_DataAnt <> dtpData.Value) Or _
     (XFI_NrLoteAnt <> txtNumLote.Text) Or _
     (XInserir = "I") Then
    If IsNumeric(txtNumLote.Text) Then
      'Verifica se o lote está liberado
      If FunValidaLote(XFD_Data, txtNumLote.Text) = False Then
        MsgBox "Este lote já está sendo utilizado por outros sistemas", vbExclamation, "Lote Protegido"
        txtNumLote.Text = FunDefinirNumeroLote(XFD_Data)
        txtNumLote.SetFocus
      End If
      XFI_NrLote = txtNumLote.Text
      subSumLote
    Else
      MsgBox "Número do lote inválido. Digite novamente.", vbCritical, "Erro"
      txtNumLote.SetFocus
    End If
  'Se não houve, nao precisa verificar a validade do lote.
  Else
    XFI_NrLote = txtNumLote.Text
    subSumLote
  End If
End Sub

Private Sub txtValor_KeyPress(KeyAscii As Integer)
  If KeyAscii = 46 Then KeyAscii = 44
  If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 Then
      KeyAscii = 0
  End If
End Sub

Private Sub txtValor_LostFocus()
  txtValor.Text = Format(txtValor.Text, "Standard")
End Sub

Private Function FunTestaDados() As Boolean
  'Débito e/ou crédito
  If (cboContaDebito.Text = "") And (cboContaCredito.Text = "") Then
    MsgBox "Você deve definir uma conta contábil para debitar e/ou creditar.", vbCritical, "Erro"
    cboContaDebito.SetFocus
    FunTestaDados = False
    Exit Function
  End If
  
  
'  If (TxtCodDoc.Text = "") Then
'    MsgBox "Documento é campo obrigatório", vbCritical, "Erro"
'    TxtCodDoc.SetFocus
'    FunTestaDados = False
'    Exit Function
'  End If
  
  'Conta de Débito Analítica
  If (cboContaDebito.Text <> "") And (DatContaDebito.Recordset("plco_tx_tipo").Value <> "A") Then
    MsgBox "A conta de débito deve ser do tipo analítica", vbCritical, "Conta Sintética"
    cboContaDebito.SetFocus
    FunTestaDados = False
    Exit Function
  End If
  'Conta de Crédito Analítica
  If (cboContaCredito.Text <> "") And DatContaCredito.Recordset("plco_tx_tipo").Value <> "A" Then
    MsgBox "A conta de crédito deve ser do tipo analítica", vbCritical, "Conta Sintética"
    cboContaCredito.SetFocus
    FunTestaDados = False
    Exit Function
  End If
  'Centro de custo débito
  If (cboPcrDebito.Enabled) And (cboPcrDebito.Text = "") _
      And (DatContaDebito.Recordset("natu_cd_natureza").Value = 3 Or _
      DatContaDebito.Recordset("natu_cd_natureza").Value = 4) Then
    MsgBox "Você deve atribuir um centro de custo para o débito", vbCritical, "Erro"
    cboPcrDebito.SetFocus
    FunTestaDados = False
    Exit Function
  End If
  'Centro de custo de débito sintético
  If (cboPcrDebito.Text <> "") And (Len(Trim(mskPcrDebito.Text)) < Len(Trim(pPCRmascara))) Then
    MsgBox "O Centro de Custo de Débito deve do tipo analítico", vbCritical, "Erro"
    cboPcrDebito.SetFocus
    FunTestaDados = False
    Exit Function
  End If
  'Centro de custo crédito
  If (cboPcrCredito.Enabled) And (cboPcrCredito.Text = "") _
      And (DatContaCredito.Recordset("natu_cd_natureza").Value = 3 Or _
      DatContaCredito.Recordset("natu_cd_natureza").Value = 4) Then
    MsgBox "Você deve atribuir um centro de custo para o crédito", vbCritical, "Erro"
    cboPcrCredito.SetFocus
    FunTestaDados = False
    Exit Function
  End If
  'Centro de custo de crédito sintético
  If (cboPcrCredito.Text <> "") And (Len(Trim(mskPcrCredito.Text)) < Len(Trim(pPCRmascara))) Then
    MsgBox "O Centro de Custo de Crédito deve ser do tipo analítico", vbCritical, "Erro"
    cboPcrCredito.SetFocus
    FunTestaDados = False
    Exit Function
  End If
  'Valor
  If (txtValor.Text = "") Or (txtValor.Text = "0") Then
    MsgBox "Você deve indicar o valor a ser debitado/creditado.", vbCritical, "Erro"
    txtValor.SetFocus
    FunTestaDados = False
    Exit Function
  End If
  
  If (TxtCodDoc.Text = "") Then
    MsgBox "Você deve informar código (numero) do documento.", vbCritical, "Erro"
    TxtCodDoc.SetFocus
    FunTestaDados = False
    Exit Function
  End If
  
  If (txtObs.Text = "") Then
    MsgBox "Você deve informar o histórico para o registro.", vbCritical, "Erro"
    CboHistorico.SetFocus
    FunTestaDados = False
    Exit Function
  End If
  
  FunTestaDados = True
End Function

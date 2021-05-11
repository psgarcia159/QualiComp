VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Begin VB.Form TelaLancamentos_2 
   Caption         =   "Lançamentos"
   ClientHeight    =   4620
   ClientLeft      =   1095
   ClientTop       =   555
   ClientWidth     =   9060
   FontTransparent =   0   'False
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   4620
   ScaleWidth      =   9060
   Visible         =   0   'False
   Begin Threed.SSPanel panGeral 
      Align           =   2  'Align Bottom
      Height          =   900
      Left            =   0
      TabIndex        =   8
      Top             =   3720
      Width           =   9060
      _Version        =   65536
      _ExtentX        =   15981
      _ExtentY        =   1587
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
      Begin Threed.SSPanel PanBotoes 
         Height          =   420
         Left            =   0
         TabIndex        =   9
         Top             =   420
         Width           =   9060
         _Version        =   65536
         _ExtentX        =   15981
         _ExtentY        =   741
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
         Begin VB.CommandButton CmdAlterar 
            BackColor       =   &H00000000&
            Caption         =   "&Alterar"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Left            =   2370
            TabIndex        =   17
            Top             =   60
            Width           =   975
         End
         Begin VB.CommandButton CmdExcluir 
            Caption         =   "&Excluir"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Left            =   3480
            TabIndex        =   16
            Top             =   60
            Width           =   975
         End
         Begin VB.CommandButton CmdRemoverFiltro 
            Caption         =   "Se&leções"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Left            =   4605
            TabIndex        =   15
            Top             =   60
            Width           =   975
         End
         Begin VB.CommandButton CmdOrdem 
            Caption         =   "&Ordem"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Left            =   5730
            TabIndex        =   14
            Top             =   60
            Width           =   975
         End
         Begin VB.CommandButton CmdImprimir 
            Caption         =   "Im&primir"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Left            =   6855
            TabIndex        =   13
            Top             =   60
            Width           =   975
         End
         Begin VB.CommandButton CmdSair 
            Caption         =   "&Sair"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Left            =   7980
            TabIndex        =   12
            Top             =   60
            Width           =   975
         End
         Begin VB.CommandButton CmdInserir 
            BackColor       =   &H00000000&
            Caption         =   "&Inserir"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Left            =   1260
            TabIndex        =   11
            Top             =   60
            Width           =   975
         End
         Begin VB.CommandButton CmdMapa 
            BackColor       =   &H00000000&
            Caption         =   "&Mapa"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Left            =   120
            TabIndex        =   10
            Top             =   60
            Width           =   975
         End
      End
      Begin MSDataListLib.DataCombo cboLocalizar 
         Bindings        =   "TelaLancamentos_2.frx":0000
         Height          =   315
         Left            =   3120
         TabIndex        =   18
         Top             =   60
         Width           =   5160
         _ExtentX        =   9102
         _ExtentY        =   556
         _Version        =   393216
         Style           =   2
         ListField       =   "lanc_dt_data"
         BoundColumn     =   "titulo"
         Text            =   ""
      End
      Begin VB.Label lblLocalizar 
         Alignment       =   1  'Right Justify
         Caption         =   "Localizar Descrição:"
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   360
         TabIndex        =   19
         Top             =   120
         Width           =   2670
      End
   End
   Begin Threed.SSPanel pnlDeletar 
      Height          =   1995
      Left            =   1920
      TabIndex        =   1
      Top             =   1080
      Visible         =   0   'False
      Width           =   5415
      _Version        =   65536
      _ExtentX        =   9551
      _ExtentY        =   3519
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
      BorderWidth     =   2
      BevelInner      =   1
      Begin VB.CommandButton Command2 
         Caption         =   "Confirmar"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   2640
         TabIndex        =   6
         Top             =   1500
         Width           =   1215
      End
      Begin VB.CommandButton Command1 
         Caption         =   "Cancelar"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   4020
         TabIndex        =   5
         Top             =   1500
         Width           =   1215
      End
      Begin VB.OptionButton optExcluirLanc 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Excluir apenas o lançamento selecionado"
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
         Left            =   300
         TabIndex        =   4
         Top             =   1140
         Value           =   -1  'True
         Width           =   4695
      End
      Begin VB.OptionButton optExcluirLote 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Excluir todos os lançamentos do lote selecionado"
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
         Left            =   300
         TabIndex        =   3
         Top             =   840
         Width           =   4695
      End
      Begin VB.OptionButton optExcluirData 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Excluir todos os lançamentos da data selecionada"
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
         Left            =   300
         TabIndex        =   2
         Top             =   540
         Width           =   4695
      End
      Begin VB.Label Label1 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Excluir Lançamento:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   255
         Left            =   180
         TabIndex        =   7
         Top             =   180
         Width           =   2055
      End
   End
   Begin MSAdodcLib.Adodc ADODC1 
      Height          =   330
      Left            =   360
      Top             =   480
      Visible         =   0   'False
      Width           =   2175
      _ExtentX        =   3836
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
      Caption         =   "Lancamentos"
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
   Begin TrueOleDBGrid70.TDBGrid TDBGrid1 
      Align           =   1  'Align Top
      Bindings        =   "TelaLancamentos_2.frx":0015
      Height          =   3690
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   9060
      _ExtentX        =   15981
      _ExtentY        =   6509
      _LayoutType     =   4
      _RowHeight      =   24
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Data"
      Columns(0).DataField=   "Lanc_dt_data"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Lote"
      Columns(1).DataField=   "lanc_nr_Lote"
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Lanc."
      Columns(2).DataField=   "lanc_cd_lanc"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Descrição do Lançamento"
      Columns(3).DataField=   "lanc_tx_Historico"
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "Valor"
      Columns(4).DataField=   "lanc_vl_valor"
      Columns(4).NumberFormat=   "Standard"
      Columns(4).EditMaskRight=   -1  'True
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).Caption=   "Conta Debito"
      Columns(5).DataField=   "CodEstContaDebito"
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   0
      Columns(6)._MaxComboItems=   5
      Columns(6).Caption=   "Descrição Conta Débito"
      Columns(6).DataField=   "DescContaDebito"
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(7)._VlistStyle=   0
      Columns(7)._MaxComboItems=   5
      Columns(7).Caption=   "C. Custo Debito"
      Columns(7).DataField=   "PcrDebito"
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(8)._VlistStyle=   0
      Columns(8)._MaxComboItems=   5
      Columns(8).Caption=   "Descrição C. de Custo Débito"
      Columns(8).DataField=   "DescPCRDebito"
      Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(9)._VlistStyle=   0
      Columns(9)._MaxComboItems=   5
      Columns(9).Caption=   "Conta Credito"
      Columns(9).DataField=   "CodEstContaCredito"
      Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(10)._VlistStyle=   0
      Columns(10)._MaxComboItems=   5
      Columns(10).Caption=   "Descrição Conta Crédito"
      Columns(10).DataField=   "DescContaCredito"
      Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(11)._VlistStyle=   0
      Columns(11)._MaxComboItems=   5
      Columns(11).Caption=   "C. Custo Credito"
      Columns(11).DataField=   "PcrCredito"
      Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(12)._VlistStyle=   0
      Columns(12)._MaxComboItems=   5
      Columns(12).Caption=   "Descrição C. de Custo Crédito"
      Columns(12).DataField=   "DescPCRCredito"
      Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(13)._VlistStyle=   0
      Columns(13)._MaxComboItems=   5
      Columns(13).Caption=   "Origem"
      Columns(13).DataField=   "Origem"
      Columns(13)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   14
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   3
      Splits(0).RecordSelectorWidth=   503
      Splits(0)._SavedRecordSelectors=   0   'False
      Splits(0).AllowColMove=   -1  'True
      Splits(0).DividerColor=   12632256
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=14"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=1799"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1720"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=529"
      Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
      Splits(0)._ColumnProps(7)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(8)=   "Column(0)._MinWidth=1866887781"
      Splits(0)._ColumnProps(9)=   "Column(1).Width=1164"
      Splits(0)._ColumnProps(10)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(11)=   "Column(1)._WidthInPix=1085"
      Splits(0)._ColumnProps(12)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(13)=   "Column(1)._ColStyle=530"
      Splits(0)._ColumnProps(14)=   "Column(1).WrapText=1"
      Splits(0)._ColumnProps(15)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(16)=   "Column(1)._MinWidth=114758156"
      Splits(0)._ColumnProps(17)=   "Column(2).Width=1085"
      Splits(0)._ColumnProps(18)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(19)=   "Column(2)._WidthInPix=1005"
      Splits(0)._ColumnProps(20)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(21)=   "Column(2)._ColStyle=530"
      Splits(0)._ColumnProps(22)=   "Column(2).WrapText=1"
      Splits(0)._ColumnProps(23)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(24)=   "Column(2)._MinWidth=114758156"
      Splits(0)._ColumnProps(25)=   "Column(3).Width=4789"
      Splits(0)._ColumnProps(26)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(27)=   "Column(3)._WidthInPix=4710"
      Splits(0)._ColumnProps(28)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(29)=   "Column(3)._ColStyle=528"
      Splits(0)._ColumnProps(30)=   "Column(3).WrapText=1"
      Splits(0)._ColumnProps(31)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(32)=   "Column(3)._MinWidth=114758156"
      Splits(0)._ColumnProps(33)=   "Column(4).Width=1958"
      Splits(0)._ColumnProps(34)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(35)=   "Column(4)._WidthInPix=1879"
      Splits(0)._ColumnProps(36)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(37)=   "Column(4)._ColStyle=530"
      Splits(0)._ColumnProps(38)=   "Column(4).WrapText=1"
      Splits(0)._ColumnProps(39)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(40)=   "Column(4)._MinWidth=114758156"
      Splits(0)._ColumnProps(41)=   "Column(5).Width=2725"
      Splits(0)._ColumnProps(42)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(43)=   "Column(5)._WidthInPix=2646"
      Splits(0)._ColumnProps(44)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(45)=   "Column(5)._ColStyle=528"
      Splits(0)._ColumnProps(46)=   "Column(5).WrapText=1"
      Splits(0)._ColumnProps(47)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(48)=   "Column(5)._MinWidth=114758156"
      Splits(0)._ColumnProps(49)=   "Column(6).Width=4260"
      Splits(0)._ColumnProps(50)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(51)=   "Column(6)._WidthInPix=4180"
      Splits(0)._ColumnProps(52)=   "Column(6)._EditAlways=0"
      Splits(0)._ColumnProps(53)=   "Column(6)._ColStyle=20"
      Splits(0)._ColumnProps(54)=   "Column(6).WrapText=1"
      Splits(0)._ColumnProps(55)=   "Column(6).Order=7"
      Splits(0)._ColumnProps(56)=   "Column(6)._MinWidth=114758156"
      Splits(0)._ColumnProps(57)=   "Column(7).Width=2805"
      Splits(0)._ColumnProps(58)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(59)=   "Column(7)._WidthInPix=2725"
      Splits(0)._ColumnProps(60)=   "Column(7)._EditAlways=0"
      Splits(0)._ColumnProps(61)=   "Column(7)._ColStyle=529"
      Splits(0)._ColumnProps(62)=   "Column(7).WrapText=1"
      Splits(0)._ColumnProps(63)=   "Column(7).Order=8"
      Splits(0)._ColumnProps(64)=   "Column(7)._MinWidth=114758156"
      Splits(0)._ColumnProps(65)=   "Column(8).Width=5318"
      Splits(0)._ColumnProps(66)=   "Column(8).DividerColor=0"
      Splits(0)._ColumnProps(67)=   "Column(8)._WidthInPix=5239"
      Splits(0)._ColumnProps(68)=   "Column(8)._EditAlways=0"
      Splits(0)._ColumnProps(69)=   "Column(8)._ColStyle=20"
      Splits(0)._ColumnProps(70)=   "Column(8).WrapText=1"
      Splits(0)._ColumnProps(71)=   "Column(8).Order=9"
      Splits(0)._ColumnProps(72)=   "Column(8)._MinWidth=114758156"
      Splits(0)._ColumnProps(73)=   "Column(9).Width=2725"
      Splits(0)._ColumnProps(74)=   "Column(9).DividerColor=0"
      Splits(0)._ColumnProps(75)=   "Column(9)._WidthInPix=2646"
      Splits(0)._ColumnProps(76)=   "Column(9)._EditAlways=0"
      Splits(0)._ColumnProps(77)=   "Column(9)._ColStyle=528"
      Splits(0)._ColumnProps(78)=   "Column(9).WrapText=1"
      Splits(0)._ColumnProps(79)=   "Column(9).Order=10"
      Splits(0)._ColumnProps(80)=   "Column(9)._MinWidth=114758156"
      Splits(0)._ColumnProps(81)=   "Column(10).Width=4048"
      Splits(0)._ColumnProps(82)=   "Column(10).DividerColor=0"
      Splits(0)._ColumnProps(83)=   "Column(10)._WidthInPix=3969"
      Splits(0)._ColumnProps(84)=   "Column(10)._EditAlways=0"
      Splits(0)._ColumnProps(85)=   "Column(10)._ColStyle=20"
      Splits(0)._ColumnProps(86)=   "Column(10).WrapText=1"
      Splits(0)._ColumnProps(87)=   "Column(10).Order=11"
      Splits(0)._ColumnProps(88)=   "Column(10)._MinWidth=114758156"
      Splits(0)._ColumnProps(89)=   "Column(11).Width=2831"
      Splits(0)._ColumnProps(90)=   "Column(11).DividerColor=0"
      Splits(0)._ColumnProps(91)=   "Column(11)._WidthInPix=2752"
      Splits(0)._ColumnProps(92)=   "Column(11)._EditAlways=0"
      Splits(0)._ColumnProps(93)=   "Column(11)._ColStyle=529"
      Splits(0)._ColumnProps(94)=   "Column(11).WrapText=1"
      Splits(0)._ColumnProps(95)=   "Column(11).Order=12"
      Splits(0)._ColumnProps(96)=   "Column(11)._MinWidth=114758156"
      Splits(0)._ColumnProps(97)=   "Column(12).Width=2725"
      Splits(0)._ColumnProps(98)=   "Column(12).DividerColor=0"
      Splits(0)._ColumnProps(99)=   "Column(12)._WidthInPix=2646"
      Splits(0)._ColumnProps(100)=   "Column(12)._EditAlways=0"
      Splits(0)._ColumnProps(101)=   "Column(12)._ColStyle=20"
      Splits(0)._ColumnProps(102)=   "Column(12).WrapText=1"
      Splits(0)._ColumnProps(103)=   "Column(12).Order=13"
      Splits(0)._ColumnProps(104)=   "Column(12)._MinWidth=75646336"
      Splits(0)._ColumnProps(105)=   "Column(13).Width=2725"
      Splits(0)._ColumnProps(106)=   "Column(13).DividerColor=0"
      Splits(0)._ColumnProps(107)=   "Column(13)._WidthInPix=2646"
      Splits(0)._ColumnProps(108)=   "Column(13)._EditAlways=0"
      Splits(0)._ColumnProps(109)=   "Column(13)._ColStyle=20"
      Splits(0)._ColumnProps(110)=   "Column(13).WrapText=1"
      Splits(0)._ColumnProps(111)=   "Column(13).Order=14"
      Splits(0)._ColumnProps(112)=   "Column(13)._MinWidth=75646336"
      Splits.Count    =   1
      PrintInfos(0)._StateFlags=   0
      PrintInfos(0).Name=   "piInternal 0"
      PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageHeaderHeight=   0
      PrintInfos(0).PageFooterHeight=   0
      PrintInfos.Count=   1
      AllowDelete     =   -1  'True
      AllowUpdate     =   0   'False
      DefColWidth     =   0
      HeadLines       =   2
      FootLines       =   2
      MultipleLines   =   0
      CellTipsWidth   =   0
      DeadAreaBackColor=   12632256
      RowDividerColor =   12632256
      RowSubDividerColor=   12632256
      DirectionAfterEnter=   1
      MaxRows         =   250000
      ViewColumnCaptionWidth=   0
      ViewColumnWidth =   0
      _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
      _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=3,.valignment=0,.bgcolor=&H80000005&"
      _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
      _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
      _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=0,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
      _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33"
      _StyleDefs(7)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37"
      _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=34"
      _StyleDefs(9)   =   "FooterStyle:id=3,.parent=1,.namedParent=35"
      _StyleDefs(10)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(11)  =   "SelectedStyle:id=6,.parent=1,.namedParent=36"
      _StyleDefs(12)  =   "EditorStyle:id=7,.parent=1"
      _StyleDefs(13)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=38"
      _StyleDefs(14)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=39"
      _StyleDefs(15)  =   "OddRowStyle:id=10,.parent=1,.namedParent=40"
      _StyleDefs(16)  =   "RecordSelectorStyle:id=11,.parent=2,.namedParent=41"
      _StyleDefs(17)  =   "FilterBarStyle:id=12,.parent=1,.namedParent=42"
      _StyleDefs(18)  =   "Splits(0).Style:id=13,.parent=1,.valignment=2,.wraptext=-1"
      _StyleDefs(19)  =   "Splits(0).CaptionStyle:id=22,.parent=4"
      _StyleDefs(20)  =   "Splits(0).HeadingStyle:id=14,.parent=2,.bold=-1,.fontsize=825,.italic=0"
      _StyleDefs(21)  =   ":id=14,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(22)  =   ":id=14,.fontname=MS Sans Serif"
      _StyleDefs(23)  =   "Splits(0).FooterStyle:id=15,.parent=3"
      _StyleDefs(24)  =   "Splits(0).InactiveStyle:id=16,.parent=5"
      _StyleDefs(25)  =   "Splits(0).SelectedStyle:id=18,.parent=6"
      _StyleDefs(26)  =   "Splits(0).EditorStyle:id=17,.parent=7,.wraptext=-1"
      _StyleDefs(27)  =   "Splits(0).HighlightRowStyle:id=19,.parent=8"
      _StyleDefs(28)  =   "Splits(0).EvenRowStyle:id=20,.parent=9"
      _StyleDefs(29)  =   "Splits(0).OddRowStyle:id=21,.parent=10"
      _StyleDefs(30)  =   "Splits(0).RecordSelectorStyle:id=23,.parent=11"
      _StyleDefs(31)  =   "Splits(0).FilterBarStyle:id=24,.parent=12"
      _StyleDefs(32)  =   "Splits(0).Columns(0).Style:id=28,.parent=13,.alignment=2"
      _StyleDefs(33)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=14,.alignment=2"
      _StyleDefs(34)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=15"
      _StyleDefs(35)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=17"
      _StyleDefs(36)  =   "Splits(0).Columns(1).Style:id=90,.parent=13,.alignment=1"
      _StyleDefs(37)  =   "Splits(0).Columns(1).HeadingStyle:id=87,.parent=14,.alignment=2"
      _StyleDefs(38)  =   "Splits(0).Columns(1).FooterStyle:id=88,.parent=15"
      _StyleDefs(39)  =   "Splits(0).Columns(1).EditorStyle:id=89,.parent=17"
      _StyleDefs(40)  =   "Splits(0).Columns(2).Style:id=86,.parent=13,.alignment=1"
      _StyleDefs(41)  =   "Splits(0).Columns(2).HeadingStyle:id=83,.parent=14,.alignment=2"
      _StyleDefs(42)  =   "Splits(0).Columns(2).FooterStyle:id=84,.parent=15"
      _StyleDefs(43)  =   "Splits(0).Columns(2).EditorStyle:id=85,.parent=17"
      _StyleDefs(44)  =   "Splits(0).Columns(3).Style:id=58,.parent=13,.alignment=0"
      _StyleDefs(45)  =   "Splits(0).Columns(3).HeadingStyle:id=55,.parent=14,.alignment=2"
      _StyleDefs(46)  =   "Splits(0).Columns(3).FooterStyle:id=56,.parent=15"
      _StyleDefs(47)  =   "Splits(0).Columns(3).EditorStyle:id=57,.parent=17"
      _StyleDefs(48)  =   "Splits(0).Columns(4).Style:id=62,.parent=13,.alignment=1"
      _StyleDefs(49)  =   "Splits(0).Columns(4).HeadingStyle:id=59,.parent=14,.alignment=2"
      _StyleDefs(50)  =   "Splits(0).Columns(4).FooterStyle:id=60,.parent=15"
      _StyleDefs(51)  =   "Splits(0).Columns(4).EditorStyle:id=61,.parent=17"
      _StyleDefs(52)  =   "Splits(0).Columns(5).Style:id=82,.parent=13,.alignment=0"
      _StyleDefs(53)  =   "Splits(0).Columns(5).HeadingStyle:id=79,.parent=14,.alignment=2"
      _StyleDefs(54)  =   "Splits(0).Columns(5).FooterStyle:id=80,.parent=15"
      _StyleDefs(55)  =   "Splits(0).Columns(5).EditorStyle:id=81,.parent=17"
      _StyleDefs(56)  =   "Splits(0).Columns(6).Style:id=32,.parent=13"
      _StyleDefs(57)  =   "Splits(0).Columns(6).HeadingStyle:id=29,.parent=14"
      _StyleDefs(58)  =   "Splits(0).Columns(6).FooterStyle:id=30,.parent=15"
      _StyleDefs(59)  =   "Splits(0).Columns(6).EditorStyle:id=31,.parent=17"
      _StyleDefs(60)  =   "Splits(0).Columns(7).Style:id=78,.parent=13,.alignment=2"
      _StyleDefs(61)  =   "Splits(0).Columns(7).HeadingStyle:id=75,.parent=14,.alignment=2"
      _StyleDefs(62)  =   "Splits(0).Columns(7).FooterStyle:id=76,.parent=15"
      _StyleDefs(63)  =   "Splits(0).Columns(7).EditorStyle:id=77,.parent=17"
      _StyleDefs(64)  =   "Splits(0).Columns(8).Style:id=46,.parent=13"
      _StyleDefs(65)  =   "Splits(0).Columns(8).HeadingStyle:id=43,.parent=14"
      _StyleDefs(66)  =   "Splits(0).Columns(8).FooterStyle:id=44,.parent=15"
      _StyleDefs(67)  =   "Splits(0).Columns(8).EditorStyle:id=45,.parent=17"
      _StyleDefs(68)  =   "Splits(0).Columns(9).Style:id=70,.parent=13,.alignment=0"
      _StyleDefs(69)  =   "Splits(0).Columns(9).HeadingStyle:id=67,.parent=14,.alignment=2"
      _StyleDefs(70)  =   "Splits(0).Columns(9).FooterStyle:id=68,.parent=15"
      _StyleDefs(71)  =   "Splits(0).Columns(9).EditorStyle:id=69,.parent=17"
      _StyleDefs(72)  =   "Splits(0).Columns(10).Style:id=50,.parent=13"
      _StyleDefs(73)  =   "Splits(0).Columns(10).HeadingStyle:id=47,.parent=14"
      _StyleDefs(74)  =   "Splits(0).Columns(10).FooterStyle:id=48,.parent=15"
      _StyleDefs(75)  =   "Splits(0).Columns(10).EditorStyle:id=49,.parent=17"
      _StyleDefs(76)  =   "Splits(0).Columns(11).Style:id=66,.parent=13,.alignment=2"
      _StyleDefs(77)  =   "Splits(0).Columns(11).HeadingStyle:id=63,.parent=14,.alignment=2"
      _StyleDefs(78)  =   "Splits(0).Columns(11).FooterStyle:id=64,.parent=15"
      _StyleDefs(79)  =   "Splits(0).Columns(11).EditorStyle:id=65,.parent=17"
      _StyleDefs(80)  =   "Splits(0).Columns(12).Style:id=54,.parent=13"
      _StyleDefs(81)  =   "Splits(0).Columns(12).HeadingStyle:id=51,.parent=14"
      _StyleDefs(82)  =   "Splits(0).Columns(12).FooterStyle:id=52,.parent=15"
      _StyleDefs(83)  =   "Splits(0).Columns(12).EditorStyle:id=53,.parent=17"
      _StyleDefs(84)  =   "Splits(0).Columns(13).Style:id=98,.parent=13"
      _StyleDefs(85)  =   "Splits(0).Columns(13).HeadingStyle:id=95,.parent=14"
      _StyleDefs(86)  =   "Splits(0).Columns(13).FooterStyle:id=96,.parent=15"
      _StyleDefs(87)  =   "Splits(0).Columns(13).EditorStyle:id=97,.parent=17"
      _StyleDefs(88)  =   "Named:id=33:Normal"
      _StyleDefs(89)  =   ":id=33,.parent=0"
      _StyleDefs(90)  =   "Named:id=34:Heading"
      _StyleDefs(91)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(92)  =   ":id=34,.wraptext=-1"
      _StyleDefs(93)  =   "Named:id=35:Footing"
      _StyleDefs(94)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(95)  =   "Named:id=36:Selected"
      _StyleDefs(96)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(97)  =   "Named:id=37:Caption"
      _StyleDefs(98)  =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(99)  =   "Named:id=38:HighlightRow"
      _StyleDefs(100) =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(101) =   "Named:id=39:EvenRow"
      _StyleDefs(102) =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(103) =   "Named:id=40:OddRow"
      _StyleDefs(104) =   ":id=40,.parent=33"
      _StyleDefs(105) =   "Named:id=41:RecordSelector"
      _StyleDefs(106) =   ":id=41,.parent=34"
      _StyleDefs(107) =   "Named:id=42:FilterBar"
      _StyleDefs(108) =   ":id=42,.parent=33"
   End
End
Attribute VB_Name = "TelaLancamentos_2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'Variaveis que guardarão valores específicos de cada formulário
Dim PrimeiraVez As Boolean

Dim FRM_ContFil As Integer          'Contador que armazena o número de filtros ativos
Dim FRM_Ordem As String             ' Nome do Campo que tem a chave da Tabela ativa
Dim FRM_Campos_Obrig As String      ' Lista dos campos que são obrigatórios na tabela
Dim FRM_TipoVar As String           ' Tipo do campo a ser filtrado
Dim FRM_FiltroOrig As String        ' Indica os filtros determinados pelo próprio sistema
Dim FRM_FiltroAtual As String       ' Indica o filtro atual da tabela corrente
Dim FRM_filtra_especial As Integer  ' Indica se a tabela utilizada possui filtros pré-definidos pelo sistema em FiltroOrig
Dim FRM_Tem_Filtro As Boolean       ' Informa se já foi relizado um filtro na tabela pelo usuário
Dim FRM_ConTelaOrdem As Integer     ' Indica o número de chaves utilizados para ordenação
Dim FRM_Quantid As Long             ' Quantidade de registros da tabela
Dim FRM_Filtrou As Boolean          ' Informa se Algum campo foi filtrado
Dim FRM_Ordens() As Integer         ' Vetor que mantem a ordem dos campos
Dim FRM_Filtros() As String         ' Array para armazenar os Filtros da Tabela
Dim FRM_BarraFerramentasPressionada As Boolean
Dim FRM_VariasVezes As Boolean      'Indica se vai executar a insercao na TelaPadrao varias ou uma vez
Dim FRM_XInserir As String          'Flag para identificar se entrou na rotina para inserir ou alterar ('I'Inserir, 'A'Alterar, 'C'Consultar)
Dim FRM_XOrigem As String           'Identifica a origem (que formulario) chamou o formulário ativo
Dim FRM_SQLAtivo As String          'Atualizar o SQL Ativo após modificações de filtro e ordem

'*********************************************************************
' ROTINAS COMUNS A TODAS AS TELAS
'*********************************************************************

Sub subTelaValoresGlobais(GuardaOUPegaValores As String)
    Dim Count As Integer, Count2 As Integer
    If GuardaOUPegaValores = "G" Then 'Guardando variáveis de definição da tela
        FRM_ContFil = ContFil
        FRM_Ordem = Ordem
        FRM_Campos_Obrig = Campos_Obrig
        FRM_TipoVar = TipoVar
        FRM_FiltroOrig = FiltroOrig
        FRM_FiltroAtual = FiltroAtual
        FRM_filtra_especial = filtra_especial
        FRM_Tem_Filtro = Tem_Filtro
        FRM_ConTelaOrdem = ConTelaOrdem
        FRM_Quantid = Quantid
        FRM_Filtrou = Filtrou
        FRM_BarraFerramentasPressionada = BarraFerramentasPressionada
        FRM_VariasVezes = VariasVezes
        FRM_XInserir = XInserir
        FRM_XOrigem = XOrigem
        FRM_SQLAtivo = SQLAtivo
        
        ReDim FRM_Filtros(UBound(Filtros, 1), UBound(Filtros, 2))
        ReDim FRM_Ordens(UBound(Ordens, 1)) As Integer
        
        For Count = LBound(Filtros, 1) To UBound(Filtros, 1)
            For Count2 = LBound(Filtros, 2) To UBound(Filtros, 2)
                FRM_Filtros(Count, Count2) = Filtros(Count, Count2)
            Next Count2
        Next Count
        For Count = LBound(Ordens) To UBound(Ordens)
            FRM_Ordens(Count) = Ordens(Count)
        Next Count
    ElseIf GuardaOUPegaValores = "P" Then  'Regravando os valores relativos a tela atual variáveis de definição da tela
        ContFil = FRM_ContFil
        Ordem = FRM_Ordem
        Campos_Obrig = FRM_Campos_Obrig
        TipoVar = FRM_TipoVar
        FiltroOrig = FRM_FiltroOrig
        FiltroAtual = FRM_FiltroAtual
        filtra_especial = FRM_filtra_especial
        Tem_Filtro = FRM_Tem_Filtro
        ConTelaOrdem = FRM_ConTelaOrdem
        Quantid = FRM_Quantid
        Filtrou = FRM_Filtrou
        BarraFerramentasPressionada = FRM_BarraFerramentasPressionada
        VariasVezes = FRM_VariasVezes
        XInserir = FRM_XInserir
        XOrigem = FRM_XOrigem
        SQLAtivo = FRM_SQLAtivo

        ReDim Filtros(UBound(FRM_Filtros, 1), UBound(FRM_Filtros, 2))
        ReDim Ordens(UBound(FRM_Ordens, 1))
        
        For Count = LBound(FRM_Filtros, 1) To UBound(FRM_Filtros, 1)
            For Count2 = LBound(FRM_Filtros, 2) To UBound(FRM_Filtros, 2)
                Filtros(Count, Count2) = FRM_Filtros(Count, Count2)
            Next Count2
        Next Count
        For Count = LBound(FRM_Ordens) To UBound(FRM_Ordens)
            Ordens(Count) = FRM_Ordens(Count)
        Next Count
    End If
End Sub

Private Sub SubHabilitaBotoes()
    'Objetivo: Habilita os Botões da Tela
    CmdInserir.Enabled = True
    CmdAlterar.Enabled = True
    CmdExcluir.Enabled = True
    CmdSair.Enabled = True
    CmdImprimir.Enabled = True
    CmdOrdem.Enabled = True

    'Verifica se tem Filtro Ativo
    If ContFil = 0 Then
       CmdRemoverFiltro.Enabled = False
    Else
       CmdRemoverFiltro.Enabled = True
    End If
End Sub

Private Sub SubDesabilitaBotoes()
    'Objetivo: Desabilita os Botões da Tela
    CmdInserir.Enabled = False
    CmdAlterar.Enabled = False
    CmdExcluir.Enabled = False
    CmdRemoverFiltro.Enabled = False
    CmdSair.Enabled = False
    CmdImprimir.Enabled = False
    CmdOrdem.Enabled = False
End Sub

Private Sub cboLocalizar_Click(Area As Integer)
  If Area = 2 Then
      ADODC1.Recordset.Bookmark = cboLocalizar.SelectedItem
  End If
End Sub

Private Sub cboLocalizar_KeyUp(KeyCode As Integer, Shift As Integer)
    If cboLocalizar.BoundText <> "" Then
        ADODC1.Recordset.Bookmark = cboLocalizar.SelectedItem
    End If
End Sub

Private Sub cboLocalizar_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    If cboLocalizar.BoundText <> "" Then
        ADODC1.Recordset.Bookmark = cboLocalizar.SelectedItem
    End If
End Sub

Private Sub CmdImprimir_Click()
    Call subImprimeListagemGRID(1, TDBGrid1.PrintInfo, "Listagem de Lançamentos Contábeis")
End Sub

Private Sub CmdMapa_Click()
  XGD_MESMAPA = XGD_MESATUAL
  TelaMapaFechamento.Show
End Sub

Private Sub CmdRemoverFiltro_Click()
  Dim XLI_FIL As Integer
  SubDesabilitaBotoes
  Set Formulario = Me
  subTelaValoresGlobais "P"
  TelaFiltro.Show 1 'Mostra a tela de filtros no modo modal
  subTelaValoresGlobais "G"
  If Filtrou = True Then
     XLI_FIL = ContFil
     subContaReg ADODC1
     ADODC1.Refresh
     subrecarregadados ADODC1, "", FRM_Ordem, "", FRM_FiltroAtual
     ContFil = XLI_FIL
  End If
  SubHabilitaBotoes
  If FunTabelaVazia(ADODC1) Then
    CmdAlterar.Enabled = False
    CmdExcluir.Enabled = False
    CmdOrdem.Enabled = False
    CmdImprimir.Enabled = False
  End If
  TDBGrid1.SetFocus
End Sub

Private Sub CmdRemoverFiltro_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
  MdiPrincipal.BarraStatus.Panels(1).Text = "Mostra os filtros ativos da tabela"
End Sub

Private Sub CmdImprimir_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Imprime os dados da tabela"
End Sub

Private Sub CmdSair_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Retorna à tela principal"
End Sub

Private Sub CmdOrdem_Click()
  SubDesabilitaBotoes
  Set Formulario = Me
  subTelaValoresGlobais "P"
  TelaOrdem.Show 1
  subTelaValoresGlobais "G"
  SubHabilitaBotoes
  
  lblLocalizar.Caption = "Localizar " & xLocalDescricao & ": "
  cboLocalizar.ListField = xLocalCampo
  cboLocalizar.Text = ""
  
  TDBGrid1.Enabled = True
  TDBGrid1.SetFocus
End Sub

Private Sub CmdOrdem_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Ordena os registros atuais da tabela"
End Sub

Private Sub CmdExcluir_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    If CmdInserir.Caption = "&Gravar" Then
       MdiPrincipal.BarraStatus.Panels(1).Text = "Cancela as novas informações"
    Else
       MdiPrincipal.BarraStatus.Panels(1).Text = "Remove da tabela o registro selecionado"
    End If
End Sub

Private Sub CmdInserir_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
  MdiPrincipal.BarraStatus.Panels(1).Text = "Insere um novo registro na tabela"
End Sub
  
Private Sub Adodc1_Error(ByVal Number As Long, Description As String, ByVal Scode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, CancelDisplay As Boolean)
  Select Case funTrataErros(ComMensagem)
      Case ErrChaveDuplicada
          CancelDisplay = False
      Case ErrRegistroExcluido
          CancelDisplay = False
          ADODC1.Refresh
          CmdInserir.Caption = "&Inserir"
          CmdExcluir.Caption = "&Excluir"
          SubHabilitaBotoes
      Case ErrExclusaoRelacionamento
          CancelDisplay = False
  End Select
End Sub

Private Sub Form_Resize()
  subAjustaTela
End Sub

Private Sub TDBGrid1_DblClick()
  If ADODC1.Recordset.RecordCount <> 0 Then
      CmdAlterar_Click
  End If
End Sub

Private Sub TDBGrid1_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
  If Button = 2 And CmdInserir.Caption = "&Inserir" Then  'Verifica se o botão da direita foi pressionado
      Set Formulario = Me
      subTelaValoresGlobais "P"
      FunExecutaFiltro ADODC1, Formulario, x
      subTelaValoresGlobais "G"
  End If
  
  SubHabilitaBotoes
  
  If FunTabelaVazia(ADODC1) = True Then
     CmdAlterar.Enabled = False
     CmdExcluir.Enabled = False 'Desabilita o botão Excluir
     CmdImprimir.Enabled = False
     CmdOrdem.Enabled = False
  End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
  subManutencaoJanelasAtivas "R", "TelaLancamentos"
End Sub

'*********************************************************************
' ROTINAS ESPECÍFICAS DA TELA DE LANÇAMENTOS
'*********************************************************************

Private Sub CmdAlterar_Click()
  Dim XLO_RSLANC As New ADODB.Recordset
  
  'Concatenando a chave
  Chave = ADODC1.Recordset.Fields("lanc_dt_data").Value & Chr(10) & _
    ADODC1.Recordset.Fields("lanc_nr_Lote").Value & Chr(10) & _
    ADODC1.Recordset.Fields("lanc_cd_Lanc").Value
  XInserir = "A"
  
  FrmCadLanc.Show 1
  subrecarregadadosNV ADODC1, "", FRM_Ordem, "", FRM_FiltroAtual
  cboLocalizar.BoundText = Chave
  If Not IsNull(cboLocalizar.SelectedItem) Then
    ADODC1.Recordset.Bookmark = cboLocalizar.SelectedItem
  End If
End Sub

Private Sub CmdSair_Click()
    MdiPrincipal.BarraStatus.Panels(3).Text = ""
    MdiPrincipal.BarraStatus.Panels(1).Text = ""
    Unload Me
End Sub

Private Sub CmdExcluir_Click()
  pnlDeletar.Left = (Me.Width / 2) - (pnlDeletar.Width / 2)
  pnlDeletar.Top = (Me.Height / 2) - (pnlDeletar.Height / 2)
  pnlDeletar.Visible = True
  
  TDBGrid1.Enabled = False
  PanBotoes.Enabled = False
  cboLocalizar.Enabled = False
End Sub

Private Sub CmdInserir_Click()
  XInserir = "I"
  SubDesabilitaBotoes
  FrmCadLanc.Show 1
  subrecarregadadosNV ADODC1, "", FRM_Ordem, "", FRM_FiltroAtual
  SubHabilitaBotoes
End Sub

Private Sub Form_Activate()
  Set Formulario = Me
  If Not PrimeiraVez Then
    subTelaValoresGlobais "P"
  End If
  PrimeiraVez = False
End Sub

Private Sub Form_Load()
  Dim XLO_RsFech As ADODB.Recordset
  
  Set Formulario = Me
'  Call subAjustaTelaLoc
  Me.Left = 0
  Me.Top = 0
  Me.Width = MdiPrincipal.ScaleWidth
  Me.Height = MdiPrincipal.ScaleHeight
  subAjustaTela
  
  subManutencaoJanelasAtivas "I", "TelaLancamentos"
             
  'Carrega o adodc com a consulta de lançamentos
  subCarregaDadosNV ADODC1, "", "", "", _
    "SELECT * FROM consCONLanc " & _
    "WHERE lanc_dt_data >= " & FunNuloData(XGD_MESATUAL, NomeSgbd) & " AND " & _
    "lanc_dt_data < " & FunNuloData(DateAdd("m", 1, XGD_MESATUAL), NomeSgbd) & " AND " & _
    " empr_cd_empresa = " & PCodEmpresa

  SubHabilitaBotoes
  filtra_especial = True
  subTelaValoresGlobais "G"
  PrimeiraVez = True
  If FunTabelaVazia(ADODC1) Then
     CmdAlterar.Enabled = False
     CmdExcluir.Enabled = False
     CmdImprimir.Enabled = False
     CmdOrdem.Enabled = False
  End If
  
  'Desabilita botões caso o mês atual esteja fechado
  SubQOpenRecordset XLO_RsFech, _
      "SELECT * From fechamento " & _
      "WHERE fech_dt_Mes = " & FunNuloData(XGD_MESATUAL, NomeSgbd) & " AND " & _
      " empr_cd_empresa = " & PCodEmpresa, Estatico
  If XLO_RsFech("fech_tx_Status").Value = "F" Then
    CmdAlterar.Enabled = False
    CmdExcluir.Enabled = False
    CmdInserir.Enabled = False
  Else
    CmdAlterar.Enabled = True
    CmdExcluir.Enabled = True
    CmdInserir.Enabled = True
  End If
End Sub

Private Sub Command2_Click()
  Dim XLT_data As Date
  Dim XLI_NrLote As Integer
  Dim XLI_CodLanc As Integer

  If MsgBox("Confirma Remoção do Registro ?", vbQuestion + vbYesNo, "Removendo Registro") = vbYes Then
    'Carrega as variaveis com os valores do ADODC1
    XLT_data = ADODC1.Recordset.Fields("lanc_dt_data").Value
    XLI_NrLote = ADODC1.Recordset.Fields("lanc_nr_Lote").Value
    XLI_CodLanc = ADODC1.Recordset.Fields("lanc_cd_Lanc").Value

    'exclusao do Lancamento da Tabela de Lancamentos
    If optExcluirLanc.Value = True Then
      Conexao.Execute "DELETE Lancamentos WHERE " & _
        "Lanc_dt_data = '" & Format(XLT_data, "mm/dd/yyyy") & "' AND " & _
        "lanc_nr_Lote = " & XLI_NrLote & " AND  " & _
        "lanc_cd_Lanc = " & XLI_CodLanc & " AND " & _
        "empr_cd_empresa = " & PCodEmpresa
    ElseIf optExcluirLote.Value = True Then
      Conexao.Execute "DELETE Lancamentos WHERE " & _
        "Lanc_dt_data = '" & Format(XLT_data, "mm/dd/yyyy") & "' AND " & _
        "lanc_nr_Lote = " & XLI_NrLote & " AND " & _
        "empr_cd_empresa = " & PCodEmpresa
    ElseIf optExcluirData.Value = True Then
      Conexao.Execute "DELETE Lancamentos WHERE " & _
        "Lanc_dt_data = '" & Format(XLT_data, "mm/dd/yyyy") & "' AND " & _
        "empr_cd_empresa = " & PCodEmpresa
    End If
    'Fechando o painel de exclusão
    pnlDeletar.Visible = False
    TDBGrid1.Enabled = True
    PanBotoes.Enabled = True
    cboLocalizar.Enabled = True
    
    cboLocalizar.Text = ""
    TDBGrid1.SetFocus
    ADODC1.Refresh
'    TDBGrid1.Refresh
    TDBGrid1.Col = 0
  End If
End Sub

Private Sub Command1_Click()
  pnlDeletar.Visible = False
  TDBGrid1.Enabled = True
  PanBotoes.Enabled = True
  cboLocalizar.Enabled = True
End Sub

Private Sub subAjustaTela()
  If (Me.Width >= 9180) And (Me.Height >= 5025) Then
    TDBGrid1.Height = Me.ScaleHeight - panGeral.Height
    PanBotoes.Left = (panGeral.Width - PanBotoes.Width) / 2
  Else
    If Me.Width < 9180 Then
      Me.Width = 9180
    Else
      Me.Height = 5025
    End If
  End If
End Sub

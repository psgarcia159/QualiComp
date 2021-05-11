VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Begin VB.Form TelaItensContratos 
   Caption         =   "Tabela de Itens por Contratos"
   ClientHeight    =   8580
   ClientLeft      =   60
   ClientTop       =   1245
   ClientWidth     =   12525
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   8580
   ScaleWidth      =   12525
   WindowState     =   2  'Maximized
   Begin Threed.SSPanel PanItensContrato 
      Height          =   2865
      Left            =   2280
      TabIndex        =   8
      Top             =   5520
      Visible         =   0   'False
      Width           =   9015
      _Version        =   65536
      _ExtentX        =   15901
      _ExtentY        =   5054
      _StockProps     =   15
      Caption         =   "Cadastro de itens"
      ForeColor       =   16711680
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BorderWidth     =   1
      BevelInner      =   1
      Alignment       =   0
      Begin VB.Frame Frame1 
         Height          =   1935
         Left            =   240
         TabIndex        =   14
         Top             =   360
         Width           =   8535
         Begin VB.TextBox TxtQuantidade 
            Height          =   315
            Left            =   2040
            MaxLength       =   20
            TabIndex        =   22
            Top             =   1440
            Width           =   720
         End
         Begin VB.TextBox TxtValor 
            Height          =   315
            Left            =   2040
            MaxLength       =   20
            TabIndex        =   15
            Top             =   1050
            Width           =   2280
         End
         Begin MSDataListLib.DataCombo CboItens 
            Bindings        =   "TelaItensContratos.frx":0000
            Height          =   315
            Left            =   2040
            TabIndex        =   18
            Top             =   645
            Width           =   6375
            _ExtentX        =   11245
            _ExtentY        =   556
            _Version        =   393216
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "mate_tx_NomeBase"
            BoundColumn     =   "mate_cd_Reduzido"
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
         Begin MSDataListLib.DataCombo CboCentroResultados 
            Bindings        =   "TelaItensContratos.frx":0019
            Height          =   330
            Left            =   2040
            TabIndex        =   20
            Top             =   240
            Width           =   6375
            _ExtentX        =   11245
            _ExtentY        =   582
            _Version        =   393216
            Style           =   2
            ListField       =   "desccombo"
            BoundColumn     =   "cere_cd_PCR"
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
         Begin VB.Label lblQuantidade 
            Alignment       =   1  'Right Justify
            Caption         =   "Quantidade:"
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
            Left            =   120
            TabIndex        =   23
            Top             =   1500
            Width           =   1935
         End
         Begin VB.Label lblCentroResultados 
            Alignment       =   1  'Right Justify
            Caption         =   "Centro de Resultados:"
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
            Left            =   120
            TabIndex        =   21
            Top             =   240
            Width           =   1935
         End
         Begin VB.Label lblValorItem 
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
            Height          =   255
            Left            =   120
            TabIndex        =   17
            Top             =   1050
            Width           =   1935
         End
         Begin VB.Label lblItens 
            Alignment       =   1  'Right Justify
            Caption         =   "Itens:"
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
            Left            =   120
            TabIndex        =   16
            Top             =   650
            Width           =   1935
         End
      End
      Begin VB.CommandButton CmdConfirmar 
         Caption         =   "&Confirmar"
         Default         =   -1  'True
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
         Left            =   6660
         TabIndex        =   12
         Top             =   2445
         Width           =   975
      End
      Begin VB.CommandButton CmdCancelar 
         Caption         =   "&Retornar"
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
         Left            =   7800
         TabIndex        =   13
         Top             =   2445
         Width           =   975
      End
   End
   Begin TrueOleDBGrid70.TDBGrid TDBGrid1 
      Bindings        =   "TelaItensContratos.frx":003D
      Height          =   3735
      Left            =   0
      TabIndex        =   10
      Top             =   0
      Width           =   12615
      _ExtentX        =   22251
      _ExtentY        =   6588
      _LayoutType     =   4
      _RowHeight      =   27
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Centro de Resultados"
      Columns(0).DataField=   "cere_tx_Descricao"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Código"
      Columns(1).DataField=   "mate_cd_Reduzido"
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Item"
      Columns(2).DataField=   "mate_tx_NomeBase"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Valor"
      Columns(3).DataField=   "itcc_vl_Valor"
      Columns(3).NumberFormat=   "Standard"
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "Quantidade"
      Columns(4).DataField=   "itcc_nr_Quantidade"
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).Caption=   "Total"
      Columns(5).DataField=   "VALOR_TOTAL"
      Columns(5).NumberFormat=   "Standard"
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   6
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).Locked=   -1  'True
      Splits(0).MarqueeStyle=   3
      Splits(0).RecordSelectorWidth=   503
      Splits(0)._SavedRecordSelectors=   0   'False
      Splits(0).AllowColMove=   -1  'True
      Splits(0).DividerColor=   12632256
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=6"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=11271"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=11192"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=20"
      Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
      Splits(0)._ColumnProps(7)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(8)=   "Column(1).Width=2461"
      Splits(0)._ColumnProps(9)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(10)=   "Column(1)._WidthInPix=2381"
      Splits(0)._ColumnProps(11)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(12)=   "Column(1)._ColStyle=529"
      Splits(0)._ColumnProps(13)=   "Column(1).WrapText=1"
      Splits(0)._ColumnProps(14)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(15)=   "Column(2).Width=21616"
      Splits(0)._ColumnProps(16)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(17)=   "Column(2)._WidthInPix=21537"
      Splits(0)._ColumnProps(18)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(19)=   "Column(2)._ColStyle=16"
      Splits(0)._ColumnProps(20)=   "Column(2).WrapText=1"
      Splits(0)._ColumnProps(21)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(22)=   "Column(3).Width=6244"
      Splits(0)._ColumnProps(23)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(24)=   "Column(3)._WidthInPix=6165"
      Splits(0)._ColumnProps(25)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(26)=   "Column(3)._ColStyle=786"
      Splits(0)._ColumnProps(27)=   "Column(3).WrapText=1"
      Splits(0)._ColumnProps(28)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(29)=   "Column(4).Width=3228"
      Splits(0)._ColumnProps(30)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(31)=   "Column(4)._WidthInPix=3149"
      Splits(0)._ColumnProps(32)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(33)=   "Column(4)._ColStyle=529"
      Splits(0)._ColumnProps(34)=   "Column(4).WrapText=1"
      Splits(0)._ColumnProps(35)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(36)=   "Column(5).Width=2725"
      Splits(0)._ColumnProps(37)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(38)=   "Column(5)._WidthInPix=2646"
      Splits(0)._ColumnProps(39)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(40)=   "Column(5)._ColStyle=786"
      Splits(0)._ColumnProps(41)=   "Column(5).WrapText=1"
      Splits(0)._ColumnProps(42)=   "Column(5).Order=6"
      Splits.Count    =   1
      PrintInfos(0)._StateFlags=   3
      PrintInfos(0).Name=   "piInternal 0"
      PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageHeaderHeight=   0
      PrintInfos(0).PageFooterHeight=   0
      PrintInfos.Count=   1
      DefColWidth     =   0
      HeadLines       =   2
      FootLines       =   1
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
      _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(7)   =   ":id=1,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(8)   =   ":id=1,.fontname=MS Sans Serif"
      _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(10)  =   ":id=4,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(11)  =   ":id=4,.fontname=MS Sans Serif"
      _StyleDefs(12)  =   "HeadingStyle:id=2,.parent=1,.namedParent=34,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(13)  =   ":id=2,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(14)  =   ":id=2,.fontname=MS Sans Serif"
      _StyleDefs(15)  =   "FooterStyle:id=3,.parent=1,.namedParent=35,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(16)  =   ":id=3,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(17)  =   ":id=3,.fontname=MS Sans Serif"
      _StyleDefs(18)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(19)  =   "SelectedStyle:id=6,.parent=1,.namedParent=36"
      _StyleDefs(20)  =   "EditorStyle:id=7,.parent=1"
      _StyleDefs(21)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=38"
      _StyleDefs(22)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=39"
      _StyleDefs(23)  =   "OddRowStyle:id=10,.parent=1,.namedParent=40"
      _StyleDefs(24)  =   "RecordSelectorStyle:id=11,.parent=2,.namedParent=41"
      _StyleDefs(25)  =   "FilterBarStyle:id=12,.parent=1,.namedParent=42"
      _StyleDefs(26)  =   "Splits(0).Style:id=55,.parent=1,.valignment=2,.wraptext=-1"
      _StyleDefs(27)  =   "Splits(0).CaptionStyle:id=64,.parent=4,.bold=-1,.fontsize=825,.italic=0"
      _StyleDefs(28)  =   ":id=64,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(29)  =   ":id=64,.fontname=MS Sans Serif"
      _StyleDefs(30)  =   "Splits(0).HeadingStyle:id=56,.parent=2"
      _StyleDefs(31)  =   "Splits(0).FooterStyle:id=57,.parent=3"
      _StyleDefs(32)  =   "Splits(0).InactiveStyle:id=58,.parent=5"
      _StyleDefs(33)  =   "Splits(0).SelectedStyle:id=60,.parent=6"
      _StyleDefs(34)  =   "Splits(0).EditorStyle:id=59,.parent=7"
      _StyleDefs(35)  =   "Splits(0).HighlightRowStyle:id=61,.parent=8"
      _StyleDefs(36)  =   "Splits(0).EvenRowStyle:id=62,.parent=9"
      _StyleDefs(37)  =   "Splits(0).OddRowStyle:id=63,.parent=10"
      _StyleDefs(38)  =   "Splits(0).RecordSelectorStyle:id=65,.parent=11"
      _StyleDefs(39)  =   "Splits(0).FilterBarStyle:id=66,.parent=12"
      _StyleDefs(40)  =   "Splits(0).Columns(0).Style:id=70,.parent=55,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(41)  =   ":id=70,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(42)  =   ":id=70,.fontname=MS Sans Serif"
      _StyleDefs(43)  =   "Splits(0).Columns(0).HeadingStyle:id=67,.parent=56,.bold=-1,.fontsize=825"
      _StyleDefs(44)  =   ":id=67,.italic=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(45)  =   ":id=67,.fontname=MS Sans Serif"
      _StyleDefs(46)  =   "Splits(0).Columns(0).FooterStyle:id=68,.parent=57"
      _StyleDefs(47)  =   "Splits(0).Columns(0).EditorStyle:id=69,.parent=59"
      _StyleDefs(48)  =   "Splits(0).Columns(1).Style:id=74,.parent=55,.alignment=2"
      _StyleDefs(49)  =   "Splits(0).Columns(1).HeadingStyle:id=71,.parent=56,.alignment=2,.bold=-1"
      _StyleDefs(50)  =   ":id=71,.fontsize=825,.italic=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(51)  =   ":id=71,.fontname=MS Sans Serif"
      _StyleDefs(52)  =   "Splits(0).Columns(1).FooterStyle:id=72,.parent=57"
      _StyleDefs(53)  =   "Splits(0).Columns(1).EditorStyle:id=73,.parent=59,.bold=-1,.fontsize=825"
      _StyleDefs(54)  =   ":id=73,.italic=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(55)  =   ":id=73,.fontname=MS Sans Serif"
      _StyleDefs(56)  =   "Splits(0).Columns(2).Style:id=78,.parent=55,.alignment=0,.bold=0,.fontsize=825"
      _StyleDefs(57)  =   ":id=78,.italic=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(58)  =   ":id=78,.fontname=MS Sans Serif"
      _StyleDefs(59)  =   "Splits(0).Columns(2).HeadingStyle:id=75,.parent=56,.bold=-1,.fontsize=825"
      _StyleDefs(60)  =   ":id=75,.italic=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(61)  =   ":id=75,.fontname=MS Sans Serif"
      _StyleDefs(62)  =   "Splits(0).Columns(2).FooterStyle:id=76,.parent=57"
      _StyleDefs(63)  =   "Splits(0).Columns(2).EditorStyle:id=77,.parent=59"
      _StyleDefs(64)  =   "Splits(0).Columns(3).Style:id=82,.parent=55,.alignment=1"
      _StyleDefs(65)  =   "Splits(0).Columns(3).HeadingStyle:id=79,.parent=56,.alignment=1,.bold=-1"
      _StyleDefs(66)  =   ":id=79,.fontsize=825,.italic=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(67)  =   ":id=79,.fontname=MS Sans Serif"
      _StyleDefs(68)  =   "Splits(0).Columns(3).FooterStyle:id=80,.parent=57"
      _StyleDefs(69)  =   "Splits(0).Columns(3).EditorStyle:id=81,.parent=59"
      _StyleDefs(70)  =   "Splits(0).Columns(4).Style:id=86,.parent=55,.alignment=2,.bold=0,.fontsize=825"
      _StyleDefs(71)  =   ":id=86,.italic=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(72)  =   ":id=86,.fontname=MS Sans Serif"
      _StyleDefs(73)  =   "Splits(0).Columns(4).HeadingStyle:id=83,.parent=56,.alignment=2,.bold=-1"
      _StyleDefs(74)  =   ":id=83,.fontsize=825,.italic=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(75)  =   ":id=83,.fontname=MS Sans Serif"
      _StyleDefs(76)  =   "Splits(0).Columns(4).FooterStyle:id=84,.parent=57"
      _StyleDefs(77)  =   "Splits(0).Columns(4).EditorStyle:id=85,.parent=59,.bold=-1,.fontsize=825"
      _StyleDefs(78)  =   ":id=85,.italic=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(79)  =   ":id=85,.fontname=MS Sans Serif"
      _StyleDefs(80)  =   "Splits(0).Columns(5).Style:id=28,.parent=55,.alignment=1"
      _StyleDefs(81)  =   "Splits(0).Columns(5).HeadingStyle:id=25,.parent=56,.alignment=1,.bold=-1"
      _StyleDefs(82)  =   ":id=25,.fontsize=825,.italic=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(83)  =   ":id=25,.fontname=MS Sans Serif"
      _StyleDefs(84)  =   "Splits(0).Columns(5).FooterStyle:id=26,.parent=57"
      _StyleDefs(85)  =   "Splits(0).Columns(5).EditorStyle:id=27,.parent=59"
      _StyleDefs(86)  =   "Named:id=33:Normal"
      _StyleDefs(87)  =   ":id=33,.parent=0"
      _StyleDefs(88)  =   "Named:id=34:Heading"
      _StyleDefs(89)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(90)  =   ":id=34,.wraptext=-1"
      _StyleDefs(91)  =   "Named:id=35:Footing"
      _StyleDefs(92)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(93)  =   "Named:id=36:Selected"
      _StyleDefs(94)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(95)  =   "Named:id=37:Caption"
      _StyleDefs(96)  =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(97)  =   "Named:id=38:HighlightRow"
      _StyleDefs(98)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(99)  =   "Named:id=39:EvenRow"
      _StyleDefs(100) =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(101) =   "Named:id=40:OddRow"
      _StyleDefs(102) =   ":id=40,.parent=33"
      _StyleDefs(103) =   "Named:id=41:RecordSelector"
      _StyleDefs(104) =   ":id=41,.parent=34"
      _StyleDefs(105) =   "Named:id=42:FilterBar"
      _StyleDefs(106) =   ":id=42,.parent=33"
   End
   Begin MSDataListLib.DataCombo cboLocalizar 
      Bindings        =   "TelaItensContratos.frx":0052
      Height          =   315
      Left            =   2925
      TabIndex        =   7
      Top             =   4125
      Width           =   4920
      _ExtentX        =   8678
      _ExtentY        =   556
      _Version        =   393216
      MatchEntry      =   -1  'True
      Style           =   2
      ListField       =   "mate_tx_NomeBase"
      BoundColumn     =   "mate_cd_Reduzido"
      Text            =   ""
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   330
      Left            =   60
      Top             =   5160
      Visible         =   0   'False
      Width           =   1815
      _ExtentX        =   3201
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
      Caption         =   "Adodc1"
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
   Begin Threed.SSPanel PanBotoes 
      Height          =   360
      Left            =   750
      TabIndex        =   6
      Top             =   4500
      Width           =   9105
      _Version        =   65536
      _ExtentX        =   16060
      _ExtentY        =   635
      _StockProps     =   15
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelOuter      =   0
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
         Left            =   6280
         TabIndex        =   19
         Top             =   15
         Width           =   1020
      End
      Begin VB.CommandButton cmdExport 
         Height          =   330
         Left            =   8640
         Picture         =   "TelaItensContratos.frx":0067
         Style           =   1  'Graphical
         TabIndex        =   11
         Top             =   15
         Width           =   375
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
         Left            =   7450
         TabIndex        =   5
         Top             =   15
         Width           =   1020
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
         Left            =   5100
         TabIndex        =   4
         Top             =   15
         Width           =   1020
      End
      Begin VB.CommandButton Botao_Fil 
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
         Left            =   3855
         TabIndex        =   3
         Top             =   15
         Width           =   1020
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
         Left            =   2610
         TabIndex        =   2
         Top             =   15
         Width           =   1020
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
         Left            =   150
         TabIndex        =   0
         Top             =   15
         Width           =   1020
      End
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
         Left            =   1365
         TabIndex        =   1
         Top             =   15
         Width           =   1020
      End
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   0
      Top             =   0
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin MSAdodcLib.Adodc AdodcItens 
      Height          =   330
      Left            =   1920
      Top             =   5160
      Visible         =   0   'False
      Width           =   1815
      _ExtentX        =   3201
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
      Caption         =   "AdodcItens"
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
   Begin MSAdodcLib.Adodc AdodcCentroResultados 
      Height          =   330
      Left            =   60
      Top             =   5520
      Visible         =   0   'False
      Width           =   1815
      _ExtentX        =   3201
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
      Caption         =   "AdodcCentroResultados"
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
   Begin VB.Label lblLocalizar 
      Alignment       =   1  'Right Justify
      Caption         =   "Localizar item"
      ForeColor       =   &H00800000&
      Height          =   255
      Left            =   165
      TabIndex        =   9
      Top             =   4160
      Width           =   2670
   End
End
Attribute VB_Name = "TelaItensContratos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Quantid As Long
Dim ResFormulario As Object
Dim KeyAscii As Integer
Dim errLoop As ADODB.Error
Dim StrError As String

Dim XLF_PERCENTISS As Double    'Armazena o % de iss default cadastrado na tabela de empresas
'*****************************************************************************************
'Variaveis que guardarão valores específicos de cada formulário
Dim PRIMEIRAVEZ As Boolean

Dim FRM_CONTFIL As Integer ' Contador que armazena o número de filtros ativos
Dim FRM_ORDEM As String ' Nome do Campo que tem a chave da Tabela ativa
Dim FRM_CAMPOS_OBRIG As String ' Lista dos campos que são obrigatórios na tabela
Dim FRM_TIPOVAR As String ' Tipo do campo a ser filtrado
Dim FRM_FILTROORIG As String ' Indica os filtros determinados pelo próprio sistema
Dim FRM_FILTROATUAL As String ' Indica o filtro atual da tabela corrente
Dim FRM_FILTRA_ESPECIAL As Integer ' Indica se a tabela utilizada possui filtros pré-definidos pelo sistema em FiltroOrig
Dim FRM_TEM_FILTRO As Boolean ' Informa se já foi relizado um filtro na tabela pelo usuário
Dim FRM_CONTELAORDEM As Integer ' Indica o número de chaves utilizados para ordenação
Dim FRM_QUANTID As Long  ' Quantidade de registros da tabela
Dim FRM_FILTROU As Boolean ' Informa se Algum campo foi filtrado
Dim FRM_ORDENS() As Integer    ' Vetor que mantem a ordem dos campos
Dim FRM_FILTROS() As String ' Array para armazenar os Filtros da Tabela
Dim FRM_BARRAFERRAMENTASPRESSIONADA As Boolean
Dim FRM_VARIASVEZES As Boolean    'Indica se vai executar a insercao na TelaPadrao varias ou uma vez
Dim FRM_XINSERIR As String        'Flag para identificar se entrou na rotina para inserir ou alterar ('I'Inserir, 'A'Alterar, 'C'Consultar)
Dim FRM_XORIGEM As String         'Identifica a origem (que formulario) chamou o formulário ativo
Dim FRM_SQLATIVO As String        'Atualizar o SQL Ativo após modificações de filtro e ordem

Dim VFO_ADITIVOS As New XArray
Dim VFO_REAJUSTES As New XArray

Private Type SHITEMID
    cb As Long
    abID As Byte
End Type

Private Type ITEMIDLIST
    mkid As SHITEMID
End Type

Private Const CSIDL_PERSONAL As Long = &H5
Private Declare Function SHGetSpecialFolderLocation Lib "shell32.dll" _
                        (ByVal hwndOwner As Long, ByVal nFolder As Long, _
                         pidl As ITEMIDLIST) As Long
Private Declare Function SHGetPathFromIDList Lib "shell32.dll" Alias "SHGetPathFromIDListA" _
                        (ByVal pidl As Long, ByVal pszPath As String) As Long

Private Declare Function ShellExecute Lib "shell32.dll" Alias _
      "ShellExecuteA" (ByVal hwnd As Long, ByVal lpszOp As _
      String, ByVal lpszFile As String, ByVal lpszParams As String, _
      ByVal lpszDir As String, ByVal FsShowCmd As Long) As Long

Private Declare Function GetDesktopWindow Lib "user32" () As Long

Private Const MAX_PATH = 260
Private Const BLOCK_SIZE = 10000

Const SW_SHOWNORMAL = 1
Const SE_ERR_FNF = 2&
Const SE_ERR_PNF = 3&
Const SE_ERR_ACCESSDENIED = 5&
Const SE_ERR_OOM = 8&
Const SE_ERR_DLLNOTFOUND = 32&
Const SE_ERR_SHARE = 26&
Const SE_ERR_ASSOCINCOMPLETE = 27&
Const SE_ERR_DDETIMEOUT = 28&
Const SE_ERR_DDEFAIL = 29&
Const SE_ERR_DDEBUSY = 30&
Const SE_ERR_NOASSOC = 31&
Const ERROR_BAD_FORMAT = 11&

Sub subTelaValoresGlobais(GuardaOUPegaValores As String)
    Dim Count As Integer, Count2 As Integer
    If GuardaOUPegaValores = "G" Then 'Guardando variáveis de definição da tela
        FRM_CONTFIL = ContFil
        FRM_ORDEM = Ordem
        FRM_CAMPOS_OBRIG = Campos_Obrig
        FRM_TIPOVAR = TipoVar
        FRM_FILTROORIG = FiltroOrig
        FRM_FILTROATUAL = FiltroAtual
        FRM_FILTRA_ESPECIAL = filtra_especial
        FRM_TEM_FILTRO = Tem_Filtro
        FRM_CONTELAORDEM = ConTelaOrdem
        FRM_QUANTID = Quantid
        FRM_FILTROU = Filtrou
        FRM_BARRAFERRAMENTASPRESSIONADA = BarraFerramentasPressionada
        FRM_VARIASVEZES = VariasVezes
        FRM_XINSERIR = XInserir
        FRM_XORIGEM = XOrigem
        FRM_SQLATIVO = SQLAtivo
        
        ReDim FRM_FILTROS(UBound(Filtros, 1), UBound(Filtros, 2))
        ReDim FRM_ORDENS(UBound(Ordens, 1)) As Integer
        
        For Count = LBound(Filtros, 1) To UBound(Filtros, 1)
            For Count2 = LBound(Filtros, 2) To UBound(Filtros, 2)
                FRM_FILTROS(Count, Count2) = Filtros(Count, Count2)
            Next Count2
        Next Count
        For Count = LBound(Ordens) To UBound(Ordens)
            FRM_ORDENS(Count) = Ordens(Count)
        Next Count
    ElseIf GuardaOUPegaValores = "P" Then  'Regravando os valores relativos a tela atual variáveis de definição da tela
        ContFil = FRM_CONTFIL
        Ordem = FRM_ORDEM
        Campos_Obrig = FRM_CAMPOS_OBRIG
        TipoVar = FRM_TIPOVAR
        FiltroOrig = FRM_FILTROORIG
        FiltroAtual = FRM_FILTROATUAL
        filtra_especial = FRM_FILTRA_ESPECIAL
        Tem_Filtro = FRM_TEM_FILTRO
        ConTelaOrdem = FRM_CONTELAORDEM
        Quantid = FRM_QUANTID
        Filtrou = FRM_FILTROU
        BarraFerramentasPressionada = FRM_BARRAFERRAMENTASPRESSIONADA
        VariasVezes = FRM_VARIASVEZES
        XInserir = FRM_XINSERIR
        XOrigem = FRM_XORIGEM
        SQLAtivo = FRM_SQLATIVO

        ReDim Filtros(UBound(FRM_FILTROS, 1), UBound(FRM_FILTROS, 2))
        ReDim Ordens(UBound(FRM_ORDENS, 1))
        
        For Count = LBound(FRM_FILTROS, 1) To UBound(FRM_FILTROS, 1)
            For Count2 = LBound(FRM_FILTROS, 2) To UBound(FRM_FILTROS, 2)
                Filtros(Count, Count2) = FRM_FILTROS(Count, Count2)
            Next Count2
        Next Count
        For Count = LBound(FRM_ORDENS) To UBound(FRM_ORDENS)
            Ordens(Count) = FRM_ORDENS(Count)
        Next Count
    End If
End Sub

Private Sub subHabilitaBotoes()
    'Objetivo: Habilita os Botões da Tela
    CmdInserir.Enabled = True
    CmdAlterar.Enabled = True
    CmdExcluir.Enabled = True
    CmdSair.Enabled = True
    CmdOrdem.Enabled = True
    CmdImprimir.Enabled = True

    'Verifica se tem Filtro Ativo
    If ContFil = 0 Then
       Botao_Fil.Enabled = False
    Else
       Botao_Fil.Enabled = True
    End If
End Sub
Private Sub subDesabilitaBotoes()
    'Objetivo: Desabilita os Botões da Tela
    CmdInserir.Enabled = False
    CmdAlterar.Enabled = False
    CmdExcluir.Enabled = False
    Botao_Fil.Enabled = False
    CmdSair.Enabled = False
    CmdOrdem.Enabled = False
    CmdImprimir.Enabled = False
End Sub

Private Sub Botao_Fil_Click()
    Dim Fil As Integer
    subDesabilitaBotoes
    
    Set Formulario = TelaItensContratos
    subTelaValoresGlobais "P"
    TelaFiltro.Show 1 'Mostra a tela de filtros no modo modal
    subTelaValoresGlobais "G"

    If Filtrou = True Then
        Fil = ContFil
        subContaReg Adodc1
        subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
        ContFil = Fil
    End If

    subHabilitaBotoes
    
    If FunTabelaVazia(Adodc1) Then
       CmdAlterar.Enabled = False
       CmdExcluir.Enabled = False
       CmdOrdem.Enabled = False
       CmdImprimir.Enabled = False
    End If
    
    TDBGrid1.SetFocus
End Sub

Private Sub Botao_Fil_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Mostra os filtros ativos da tabela"
End Sub

Private Sub cboLocalizar_Click(Area As Integer)
    If Area = 2 And Not IsNull(cboLocalizar.SelectedItem) Then
        Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
    End If
End Sub

Private Sub cboLocalizar_KeyUp(KeyCode As Integer, Shift As Integer)
    If cboLocalizar.BoundText <> "" Then
        Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
    End If
End Sub

Private Sub cboLocalizar_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    If cboLocalizar.BoundText <> "" Then
        Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
    End If
End Sub

Private Sub CmdAlterar_Click()

    TelaItensContratos.MousePointer = vbHourglass
    PanBotoes.Enabled = False
    PanItensContrato.Enabled = True
    PanItensContrato.Tag = TelaContratos.Adodc1.Recordset.Fields("cocm_cd_Codigo")
    PanItensContrato.Top = (TDBGrid1.Height - PanItensContrato.Height) / 2
    PanItensContrato.Left = (TDBGrid1.Width - PanItensContrato.Width) / 2
    PanItensContrato.Caption = "Alteração de Itens por Contrato"
    PanItensContrato.Visible = True
    
    CboCentroResultados.BoundText = FunNulo(Adodc1.Recordset.Fields("cere_cd_Pcr").Value)
    CboItens.BoundText = FunNulo(Adodc1.Recordset.Fields("mate_cd_Reduzido").Value)
    txtValor.Text = FunNulo(Format$(CDbl(Adodc1.Recordset.Fields("itcc_vl_Valor")), "##,##0.00"))
    TxtQuantidade.Text = FunNulo(Adodc1.Recordset.Fields("itcc_nr_Quantidade"))
    
    subDesabilitaBotoes
    cboLocalizar.Enabled = False
    TDBGrid1.Enabled = False
    TDBGrid1.Refresh
    TelaItensContratos.MousePointer = vbDefault
End Sub

Private Sub CmdCancelar_Click()
  If Not FunTabelaVazia(Adodc1) Then
    Adodc1.Recordset.CancelUpdate
  End If
  
  PanBotoes.Enabled = True
  PanItensContrato.Visible = False
  subHabilitaBotoes
  CmdConfirmar.Caption = "Confirmar"
  cboLocalizar.Enabled = True
  TDBGrid1.Enabled = True
  TDBGrid1.SetFocus
End Sub

Private Sub cmdImprimir_Click()
    Call subImprimeListagemGRID(1, TDBGrid1.PrintInfo, "Listagem de Itens por Contrato")
End Sub

Private Sub CmdImprimir_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Imprime os dados da tabela"
End Sub

Private Sub CmdConfirmar_Click()
    Dim XLT_SQL As String
    Dim ResExiste As ADODB.Recordset
    Dim XLO_RS As New ADODB.Recordset
  
    On Error GoTo MostraErro
  
    'verificar preenchimento dos campos obrigatórios
    If CboCentroResultados.BoundText = "" Then
        MsgBox "O Centro de Resultados é um campo obrigatório.", vbInformation, "Atenção!"
        Exit Sub
    End If
    
    If CboItens.BoundText = "" Then
        MsgBox "O Item é um campo obrigatório.", vbInformation, "Atenção!"
        Exit Sub
    End If
    
    If txtValor.Text = "" Then
        MsgBox "O valor é um campo obrigatório.", vbInformation, "Atenção!"
        Exit Sub
    End If
    
    If TxtQuantidade.Text = "" Then
        MsgBox "A quantidade é um campo obrigatório.", vbInformation, "Atenção!"
        Exit Sub
    End If
    
    SubQOpenRecordset ResExiste, "SELECT count(mate_cd_Reduzido) as Itens, " & _
    "count(cocm_cd_codigo) as Contrato, " & _
    "count(cere_cd_Pcr) as CentroResultado " & _
    "FROM ItensContratosCOMP " & _
    "WHERE mate_cd_Reduzido = " & CboItens.BoundText & "" & _
    " AND cocm_cd_codigo = " & TelaContratos.Adodc1.Recordset.Fields("cocm_cd_codigo") & "" & _
    " AND cere_cd_Pcr = '" & CboCentroResultados.BoundText & "'", Dinamico
    
    If ((ResExiste!Itens > 0 And ResExiste!Contrato > 0 And ResExiste!CentroResultado > 0 And PanItensContrato.Tag = "I")) Then
        MsgBox "Este item já foi vinculado. Tente outro.", vbInformation + vbOKOnly, "ATENÇÃO"
        ResExiste.Close
        Exit Sub
    End If
    ResExiste.Close
    
    'inicia a gravação / alteração
    If PanItensContrato.Tag = "I" Then
        SubQOpenRecordset XLO_RS, "SELECT * FROM ItensContratosCOMP WHERE cocm_cd_Codigo = " & -1, Dinamico
        XLO_RS.AddNew
    
        XLO_RS!mate_cd_Reduzido = CboItens.BoundText
        XLO_RS!cocm_cd_codigo = TelaContratos.Adodc1.Recordset.Fields("cocm_cd_codigo")
        XLO_RS!cere_cd_Pcr = CboCentroResultados.BoundText
        XLO_RS!itcc_vl_Valor = CDbl(txtValor.Text)
        XLO_RS!itcc_nr_Quantidade = CDbl(TxtQuantidade.Text)
        XLO_RS.Update
        
        MdiPrincipal.BarraStatus.Panels(3).Text = CStr((Adodc1.Recordset.RecordCount + 1)) & "/" & CStr((Adodc1.Recordset.RecordCount + 1))
    Else 'Alteração
        SubQOpenRecordset XLO_RS, "SELECT * FROM ItensContratosCOMP WHERE cocm_cd_Codigo = " & Adodc1.Recordset.Fields("cocm_cd_Codigo") & " AND mate_cd_Reduzido = " & Adodc1.Recordset.Fields("mate_cd_Reduzido") & " AND cere_cd_Pcr = " & Adodc1.Recordset.Fields("cere_cd_Pcr"), Dinamico
        
        XLO_RS!mate_cd_Reduzido = CboItens.BoundText
        XLO_RS!cocm_cd_codigo = TelaContratos.Adodc1.Recordset.Fields("cocm_cd_codigo")
        XLO_RS!cere_cd_Pcr = CboCentroResultados.BoundText
        XLO_RS!itcc_vl_Valor = CDbl(txtValor.Text)
        XLO_RS!itcc_nr_Quantidade = CDbl(TxtQuantidade.Text)
        XLO_RS.Update
    End If
  
    PanItensContrato.Visible = False
    PanItensContrato.Enabled = False
    PanBotoes.Enabled = True
    subHabilitaBotoes
   
    cboLocalizar.Enabled = True
    subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
   
    If PanItensContrato.Tag <> "I" Then
      cboLocalizar.BoundText = PanItensContrato.Tag
      Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
    End If
    
    TDBGrid1.Enabled = True
    TDBGrid1.SetFocus
    Exit Sub
   
MostraErro:
  ' Enumera a coleção de erros e apresenta
  ' as propriedades de cada erro ocorrido
  For Each errLoop In Conexao.Errors
     StrError = "Error #" & errLoop.Number & vbCr & _
        "   " & errLoop.Description & vbCr & _
        "   (Source: " & errLoop.Source & ")" & vbCr & _
        "   (XLT_SQL State: " & errLoop.SQLState & ")" & vbCr & _
        "   (NativeError: " & errLoop.NativeError & ")" & vbCr

  MsgBox StrError, vbCritical + vbOKOnly, "ATENÇÃO !!!"
  Next
  Resume Next
End Sub

Private Sub cmdExport_Click()
    Dim sLine As String
    Dim tmpFile As String
    Dim outFile As String
    Dim i As Integer
    
    ' Sets the Dialog Title to Save File
    CommonDialog1.DialogTitle = "Salvar arquivo"
    ' Sets the File List box to Text File and All Files
    CommonDialog1.Filter = "Arquivo CSV (*.csv)|*.csv"
    ' Set the default files type to Text File
    CommonDialog1.FilterIndex = 1
    ' Sets the flags - Hide Read only, prompt to overwrite, and path must exist
    CommonDialog1.Flags = cdlOFNHideReadOnly + cdlOFNOverwritePrompt + cdlOFNPathMustExist
    ' Set dialog box so an error occurs if the dialogbox is cancelled
    CommonDialog1.CancelError = True
    ' Enables error handling to catch cancel error
    On Error Resume Next
    ' display the dialog box
    CommonDialog1.ShowSave
    If Err Then
        ' This code runs if the dialog was cancelled
        Exit Sub
    End If
    'Call your export function
    outFile = CommonDialog1.FileName
    tmpFile = outFile & ".tmp"
    
    TDBGrid1.ExportToDelimitedFile tmpFile, , ";"
 
    Close tmpFile
    
    'Now use this to add the Headers (to a new file)
    Open tmpFile For Input As #1
    Open outFile For Output As #2
 
    'Write Headers
    For i = 0 To TDBGrid1.Columns.Count - 1
         If i = 0 And TDBGrid1.Columns(i).Visible Then
             sLine = Chr(34) & TDBGrid1.Columns(i).Caption & Chr(34)
         ElseIf TDBGrid1.Columns(i).Visible Then
             sLine = sLine & ";" & Chr(34) & TDBGrid1.Columns(i).Caption & Chr(34)
         End If
    Next
 
    Print #2, sLine

     'Write contents of original file
    Do Until EOF(1)
         Line Input #1, sLine
         Print #2, sLine
    Loop
 
    Close #1
    Close #2
 
    Kill tmpFile
          
    Screen.MousePointer = vbDefault
     
    MsgBox "Total exportado: " & Adodc1.Recordset.RecordCount & " registros", vbInformation, "Informação"
End Sub

Private Sub CmdSair_Click()
    MdiPrincipal.BarraStatus.Panels(3).Text = ""
    MdiPrincipal.BarraStatus.Panels(1).Text = ""
    MdiPrincipal.MousePointer = vbDefault
    Unload Me
End Sub

Private Sub CmdSair_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Retorna à tela principal"
End Sub
Private Sub CmdOrdem_Click()
    subDesabilitaBotoes
    
    Set Formulario = TelaItensContratos
    subTelaValoresGlobais "P"
    TelaOrdem.Show 1
    subTelaValoresGlobais "G"
    subHabilitaBotoes
    
    lblLocalizar.Caption = "Localizar " & xLocalDescricao & ": "
    cboLocalizar.ListField = xLocalCampo
    cboLocalizar.Text = ""
    
    TDBGrid1.SetFocus
End Sub

Private Sub CmdOrdem_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Ordena os registros atuais da tabela"
End Sub

Private Sub CmdExcluir_Click()
    Dim opcao As Integer
    
    subDesabilitaBotoes
    
    opcao = MsgBox("Confirma Remoção do Registro ?", 273, "CUIDADO")
    
    If opcao = 1 Then  'Confirma exclusão
      On Error GoTo RotuloErro
      
      Conexao.BeginTrans
      Conexao.Execute "DELETE FROM ItensContratosCOMP WHERE cocm_cd_Codigo = " & Adodc1.Recordset.Fields("cocm_cd_Codigo") & " AND mate_cd_Reduzido = " & Adodc1.Recordset.Fields("mate_cd_Reduzido") & " AND cere_cd_Pcr = " & Adodc1.Recordset.Fields("cere_cd_Pcr")
      Conexao.CommitTrans
       
      subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
      TelaContratos.Adodc1.Refresh
      MdiPrincipal.BarraStatus.Panels(3).Text = CStr(Adodc1.Recordset.RecordCount) + "/" + CStr(Adodc1.Recordset.RecordCount)
      
      If ContFil <> 0 Then
         subContaReg Adodc1
      End If
      
      subHabilitaBotoes
      
      If FunTabelaVazia(Adodc1) = True Then
         CmdAlterar.Enabled = False
         CmdExcluir.Enabled = False
         CmdOrdem.Enabled = False
         CmdImprimir.Enabled = False
      End If
       
    Else
       subHabilitaBotoes
    End If
       
    cboLocalizar.Text = ""
    TDBGrid1.SetFocus
    TDBGrid1.Col = 0
    
    Exit Sub
    
RotuloErro:
   Conexao.RollbackTrans
    If Err.Number = -2147467259 Then
      MsgBox "Esse Contrato não pode ser excluído pois já possui algum registro relacionado!", vbInformation, "ATENÇÃO"
    End If
    subHabilitaBotoes
End Sub

Private Sub CmdExcluir_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Remove da tabela o registro selecionado"
End Sub

Private Sub CmdInserir_Click()
    TelaItensContratos.MousePointer = vbHourglass
    PanBotoes.Enabled = False
    PanItensContrato.Enabled = True
    PanItensContrato.Tag = "I"
    PanItensContrato.Top = (TDBGrid1.Height - PanItensContrato.Height) / 2
    PanItensContrato.Left = (TDBGrid1.Width - PanItensContrato.Width) / 2
    PanItensContrato.Caption = " Inserção de Itens por Contrato"
    PanItensContrato.Visible = True
    
    CboCentroResultados.BoundText = ""
    CboItens.BoundText = ""
    txtValor.Text = ""
    TxtQuantidade.Text = ""
        
    subDesabilitaBotoes
    cboLocalizar.BoundText = ""
    cboLocalizar.Enabled = False
    TDBGrid1.Enabled = False
    TelaItensContratos.MousePointer = vbDefault
End Sub

Private Sub CmdInserir_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Insere um novo registro na tabela"
End Sub

Private Sub TDBGrid1_DblClick()
    If Adodc1.Recordset.RecordCount <> 0 Then
        CmdAlterar_Click
    End If
End Sub

Private Sub TDBGrid1_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    cboLocalizar.Text = ""
    If Button = 2 And CmdInserir.Caption = "&Inserir" Then  'Verifica se o botão da direita foi pressionado
        Set Formulario = TelaItensContratos
        subTelaValoresGlobais "P"
        FunExecutaFiltro Adodc1, Formulario, x
        subTelaValoresGlobais "G"
    End If
    
    subHabilitaBotoes
    
    If FunTabelaVazia(Adodc1) = True Then
       CmdAlterar.Enabled = False
       CmdExcluir.Enabled = False
       CmdOrdem.Enabled = False
       CmdImprimir.Enabled = False
    End If
   
End Sub

Private Sub Form_Activate()
  Set Formulario = TelaItensContratos
  If Not PRIMEIRAVEZ Then
      subTelaValoresGlobais "P"
  End If
  
  PRIMEIRAVEZ = False
  
  MdiPrincipal.BarraStatus.Panels(3).Text = CStr(Adodc1.Recordset.RecordCount) + "/" + CStr(Adodc1.Recordset.RecordCount)
End Sub

Private Sub Form_Load()
    Dim XLO_EMPRESA As Object
    Dim XLT_SQL As String

    Set Formulario = TelaItensContratos
    
    Call subAjustaTelaLoc
    
    txtValor.BackColor = &H80000005
    TelaItensContratos.Caption = "Tabela de Itens por Contrato, Contrato: " & TelaContratos.Adodc1.Recordset.Fields("cocm_tx_contrato") & ", Fornecedor: " & TelaContratos.Adodc1.Recordset.Fields("focl_tx_RazaoSocial")
    
    subManutencaoJanelasAtivas "I", "TelaItensContratos"
  
    XLT_SQL = "SELECT * FROM ConsCOMPItensContratosCOMP WHERE cocm_cd_Codigo = " & TelaContratos.Adodc1.Recordset("cocm_cd_codigo")
    subCarregaDadosNV Adodc1, "", "mate_tx_NomeBase", "", XLT_SQL
    
    subConectarControleDadosNV AdodcItens, "SELECT * FROM Materiais ORDER BY mate_tx_NomeBase", Estatico
    subConectarControleDadosNV AdodcCentroResultados, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY desccombo", Estatico
    
    subHabilitaBotoes
    
    filtra_especial = True
    
    subTelaValoresGlobais "G"
    PRIMEIRAVEZ = True
    
    If FunTabelaVazia(Adodc1) Then
       CmdAlterar.Enabled = False
       CmdExcluir.Enabled = False
       CmdOrdem.Enabled = False
       CmdImprimir.Enabled = False
    End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
    subManutencaoJanelasAtivas "R", "TelaItensContratos"
End Sub

Private Sub txtValor_KeyPress(KeyAscii As Integer)
  If KeyAscii = 46 Then KeyAscii = 44
  If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 Then
      KeyAscii = 0
  End If
End Sub

Private Sub txtValor_LostFocus()
  If IsNumeric(txtValor.Text) Then
    txtValor.Text = Format$(txtValor.Text, "##,##0.00")
  Else
    txtValor.Text = ""
  End If
End Sub

Private Sub TxtQuantidade_KeyPress(KeyAscii As Integer)
  If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 8 Then
      KeyAscii = 0
  End If
End Sub

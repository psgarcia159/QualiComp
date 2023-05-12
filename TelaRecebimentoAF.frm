VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{0D623638-DBA2-11D1-B5DF-0060976089D0}#7.0#0"; "tdbg7.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form TelaRecebimentoAF 
   Caption         =   "Recebimento de AF"
   ClientHeight    =   5385
   ClientLeft      =   480
   ClientTop       =   1785
   ClientWidth     =   9360
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5385
   ScaleWidth      =   9360
   Begin VB.CommandButton CmdConsultar 
      Caption         =   "&Consultar Solicitação"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   2355
      TabIndex        =   14
      Top             =   5040
      Width           =   2055
   End
   Begin VB.CommandButton CmdExcluirNF 
      Caption         =   "&Excluir NF"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   4575
      TabIndex        =   13
      Top             =   5040
      Width           =   1470
   End
   Begin VB.CommandButton CmdGravar 
      Caption         =   "&Gravar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   6210
      TabIndex        =   5
      Top             =   5040
      Width           =   1470
   End
   Begin TrueDBGrid70.TDBGrid GrdItens 
      Height          =   3165
      Left            =   75
      TabIndex        =   4
      Top             =   1785
      Width           =   9255
      _ExtentX        =   16325
      _ExtentY        =   5583
      _LayoutType     =   4
      _RowHeight      =   32
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Material"
      Columns(0).DataField=   ""
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Solicitação"
      Columns(1).DataField=   ""
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Centro de Custos"
      Columns(2).DataField=   ""
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Un."
      Columns(3).DataField=   ""
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "Quantidade Autorizada"
      Columns(4).DataField=   ""
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).Caption=   "Quantidade Recebida"
      Columns(5).DataField=   ""
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   0
      Columns(6)._MaxComboItems=   5
      Columns(6).Caption=   "Quantidade desta NF"
      Columns(6).DataField=   ""
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(7)._VlistStyle=   0
      Columns(7)._MaxComboItems=   5
      Columns(7).Caption=   "CodMaterial"
      Columns(7).DataField=   ""
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(8)._VlistStyle=   0
      Columns(8)._MaxComboItems=   5
      Columns(8).Caption=   "Pedido"
      Columns(8).DataField=   ""
      Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   9
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   4
      Splits(0).RecordSelectorWidth=   503
      Splits(0).AllowColSelect=   0   'False
      Splits(0).DividerColor=   12632256
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=9"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=5054"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=4974"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=1057296"
      Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
      Splits(0)._ColumnProps(7)=   "Column(0).FetchStyle=1"
      Splits(0)._ColumnProps(8)=   "Column(0).AllowFocus=0"
      Splits(0)._ColumnProps(9)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(10)=   "Column(1).Width=1852"
      Splits(0)._ColumnProps(11)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(12)=   "Column(1)._WidthInPix=1773"
      Splits(0)._ColumnProps(13)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(14)=   "Column(1)._ColStyle=1057298"
      Splits(0)._ColumnProps(15)=   "Column(1).WrapText=1"
      Splits(0)._ColumnProps(16)=   "Column(1).FetchStyle=1"
      Splits(0)._ColumnProps(17)=   "Column(1).AllowFocus=0"
      Splits(0)._ColumnProps(18)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(19)=   "Column(2).Width=1773"
      Splits(0)._ColumnProps(20)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(21)=   "Column(2)._WidthInPix=1693"
      Splits(0)._ColumnProps(22)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(23)=   "Column(2)._ColStyle=1057296"
      Splits(0)._ColumnProps(24)=   "Column(2).WrapText=1"
      Splits(0)._ColumnProps(25)=   "Column(2).AllowFocus=0"
      Splits(0)._ColumnProps(26)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(27)=   "Column(3).Width=953"
      Splits(0)._ColumnProps(28)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(29)=   "Column(3)._WidthInPix=873"
      Splits(0)._ColumnProps(30)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(31)=   "Column(3)._ColStyle=1057297"
      Splits(0)._ColumnProps(32)=   "Column(3).WrapText=1"
      Splits(0)._ColumnProps(33)=   "Column(3).AllowFocus=0"
      Splits(0)._ColumnProps(34)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(35)=   "Column(4).Width=1879"
      Splits(0)._ColumnProps(36)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(37)=   "Column(4)._WidthInPix=1799"
      Splits(0)._ColumnProps(38)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(39)=   "Column(4)._ColStyle=1057298"
      Splits(0)._ColumnProps(40)=   "Column(4).WrapText=1"
      Splits(0)._ColumnProps(41)=   "Column(4).AllowFocus=0"
      Splits(0)._ColumnProps(42)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(43)=   "Column(5).Width=1905"
      Splits(0)._ColumnProps(44)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(45)=   "Column(5)._WidthInPix=1826"
      Splits(0)._ColumnProps(46)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(47)=   "Column(5)._ColStyle=1057298"
      Splits(0)._ColumnProps(48)=   "Column(5).WrapText=1"
      Splits(0)._ColumnProps(49)=   "Column(5).AllowFocus=0"
      Splits(0)._ColumnProps(50)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(51)=   "Column(6).Width=1879"
      Splits(0)._ColumnProps(52)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(53)=   "Column(6)._WidthInPix=1799"
      Splits(0)._ColumnProps(54)=   "Column(6)._EditAlways=0"
      Splits(0)._ColumnProps(55)=   "Column(6)._ColStyle=1049106"
      Splits(0)._ColumnProps(56)=   "Column(6).WrapText=1"
      Splits(0)._ColumnProps(57)=   "Column(6).Order=7"
      Splits(0)._ColumnProps(58)=   "Column(7).Width=2725"
      Splits(0)._ColumnProps(59)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(60)=   "Column(7)._WidthInPix=2646"
      Splits(0)._ColumnProps(61)=   "Column(7)._EditAlways=0"
      Splits(0)._ColumnProps(62)=   "Column(7)._ColStyle=1049104"
      Splits(0)._ColumnProps(63)=   "Column(7).Visible=0"
      Splits(0)._ColumnProps(64)=   "Column(7).WrapText=1"
      Splits(0)._ColumnProps(65)=   "Column(7).Order=8"
      Splits(0)._ColumnProps(66)=   "Column(8).Width=2725"
      Splits(0)._ColumnProps(67)=   "Column(8).DividerColor=0"
      Splits(0)._ColumnProps(68)=   "Column(8)._WidthInPix=2646"
      Splits(0)._ColumnProps(69)=   "Column(8)._EditAlways=0"
      Splits(0)._ColumnProps(70)=   "Column(8)._ColStyle=1049104"
      Splits(0)._ColumnProps(71)=   "Column(8).Visible=0"
      Splits(0)._ColumnProps(72)=   "Column(8).WrapText=1"
      Splits(0)._ColumnProps(73)=   "Column(8).Order=9"
      Splits.Count    =   1
      PrintInfos(0)._StateFlags=   3
      PrintInfos(0).Name=   "piInternal 0"
      PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageHeaderHeight=   0
      PrintInfos(0).PageFooterHeight=   0
      PrintInfos.Count=   1
      DataMode        =   4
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
      _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
      _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=0,.valignment=0,.bgcolor=&H80000005&"
      _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
      _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
      _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=0,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
      _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33,.bgcolor=&H8000000E&,.bold=0,.fontsize=825"
      _StyleDefs(7)   =   ":id=1,.italic=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(8)   =   ":id=1,.fontname=MS Sans Serif"
      _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37,.alignment=2"
      _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=34,.alignment=2,.bold=-1,.fontsize=825"
      _StyleDefs(11)  =   ":id=2,.italic=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(12)  =   ":id=2,.fontname=MS Sans Serif"
      _StyleDefs(13)  =   "FooterStyle:id=3,.parent=1,.namedParent=35,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(14)  =   ":id=3,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(15)  =   ":id=3,.fontname=MS Sans Serif"
      _StyleDefs(16)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(17)  =   "SelectedStyle:id=6,.parent=1,.namedParent=36"
      _StyleDefs(18)  =   "EditorStyle:id=7,.parent=1"
      _StyleDefs(19)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=38"
      _StyleDefs(20)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=39"
      _StyleDefs(21)  =   "OddRowStyle:id=10,.parent=1,.namedParent=40"
      _StyleDefs(22)  =   "RecordSelectorStyle:id=11,.parent=2,.namedParent=41"
      _StyleDefs(23)  =   "FilterBarStyle:id=12,.parent=1,.namedParent=42"
      _StyleDefs(24)  =   "Splits(0).Style:id=43,.parent=1,.valignment=2,.wraptext=-1"
      _StyleDefs(25)  =   "Splits(0).CaptionStyle:id=52,.parent=4"
      _StyleDefs(26)  =   "Splits(0).HeadingStyle:id=44,.parent=2"
      _StyleDefs(27)  =   "Splits(0).FooterStyle:id=45,.parent=3"
      _StyleDefs(28)  =   "Splits(0).InactiveStyle:id=46,.parent=5"
      _StyleDefs(29)  =   "Splits(0).SelectedStyle:id=48,.parent=6"
      _StyleDefs(30)  =   "Splits(0).EditorStyle:id=47,.parent=7"
      _StyleDefs(31)  =   "Splits(0).HighlightRowStyle:id=49,.parent=8"
      _StyleDefs(32)  =   "Splits(0).EvenRowStyle:id=50,.parent=9"
      _StyleDefs(33)  =   "Splits(0).OddRowStyle:id=51,.parent=10"
      _StyleDefs(34)  =   "Splits(0).RecordSelectorStyle:id=53,.parent=11"
      _StyleDefs(35)  =   "Splits(0).FilterBarStyle:id=54,.parent=12"
      _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=66,.parent=43,.alignment=0,.valignment=2"
      _StyleDefs(37)  =   ":id=66,.wraptext=-1,.locked=-1"
      _StyleDefs(38)  =   "Splits(0).Columns(0).HeadingStyle:id=63,.parent=44,.alignment=2"
      _StyleDefs(39)  =   "Splits(0).Columns(0).FooterStyle:id=64,.parent=45"
      _StyleDefs(40)  =   "Splits(0).Columns(0).EditorStyle:id=65,.parent=47"
      _StyleDefs(41)  =   "Splits(0).Columns(1).Style:id=70,.parent=43,.alignment=1,.valignment=2"
      _StyleDefs(42)  =   ":id=70,.wraptext=-1,.locked=-1"
      _StyleDefs(43)  =   "Splits(0).Columns(1).HeadingStyle:id=67,.parent=44,.alignment=2"
      _StyleDefs(44)  =   "Splits(0).Columns(1).FooterStyle:id=68,.parent=45"
      _StyleDefs(45)  =   "Splits(0).Columns(1).EditorStyle:id=69,.parent=47"
      _StyleDefs(46)  =   "Splits(0).Columns(2).Style:id=32,.parent=43,.locked=-1"
      _StyleDefs(47)  =   "Splits(0).Columns(2).HeadingStyle:id=29,.parent=44"
      _StyleDefs(48)  =   "Splits(0).Columns(2).FooterStyle:id=30,.parent=45"
      _StyleDefs(49)  =   "Splits(0).Columns(2).EditorStyle:id=31,.parent=47"
      _StyleDefs(50)  =   "Splits(0).Columns(3).Style:id=28,.parent=43,.alignment=2,.locked=-1"
      _StyleDefs(51)  =   "Splits(0).Columns(3).HeadingStyle:id=25,.parent=44"
      _StyleDefs(52)  =   "Splits(0).Columns(3).FooterStyle:id=26,.parent=45"
      _StyleDefs(53)  =   "Splits(0).Columns(3).EditorStyle:id=27,.parent=47"
      _StyleDefs(54)  =   "Splits(0).Columns(4).Style:id=62,.parent=43,.alignment=1,.locked=-1"
      _StyleDefs(55)  =   "Splits(0).Columns(4).HeadingStyle:id=59,.parent=44"
      _StyleDefs(56)  =   "Splits(0).Columns(4).FooterStyle:id=60,.parent=45"
      _StyleDefs(57)  =   "Splits(0).Columns(4).EditorStyle:id=61,.parent=47"
      _StyleDefs(58)  =   "Splits(0).Columns(5).Style:id=24,.parent=43,.alignment=1,.locked=-1"
      _StyleDefs(59)  =   "Splits(0).Columns(5).HeadingStyle:id=21,.parent=44"
      _StyleDefs(60)  =   "Splits(0).Columns(5).FooterStyle:id=22,.parent=45"
      _StyleDefs(61)  =   "Splits(0).Columns(5).EditorStyle:id=23,.parent=47"
      _StyleDefs(62)  =   "Splits(0).Columns(6).Style:id=20,.parent=43,.alignment=1"
      _StyleDefs(63)  =   "Splits(0).Columns(6).HeadingStyle:id=17,.parent=44"
      _StyleDefs(64)  =   "Splits(0).Columns(6).FooterStyle:id=18,.parent=45"
      _StyleDefs(65)  =   "Splits(0).Columns(6).EditorStyle:id=19,.parent=47"
      _StyleDefs(66)  =   "Splits(0).Columns(7).Style:id=16,.parent=43"
      _StyleDefs(67)  =   "Splits(0).Columns(7).HeadingStyle:id=13,.parent=44"
      _StyleDefs(68)  =   "Splits(0).Columns(7).FooterStyle:id=14,.parent=45"
      _StyleDefs(69)  =   "Splits(0).Columns(7).EditorStyle:id=15,.parent=47"
      _StyleDefs(70)  =   "Splits(0).Columns(8).Style:id=58,.parent=43"
      _StyleDefs(71)  =   "Splits(0).Columns(8).HeadingStyle:id=55,.parent=44"
      _StyleDefs(72)  =   "Splits(0).Columns(8).FooterStyle:id=56,.parent=45"
      _StyleDefs(73)  =   "Splits(0).Columns(8).EditorStyle:id=57,.parent=47"
      _StyleDefs(74)  =   "Named:id=33:Normal"
      _StyleDefs(75)  =   ":id=33,.parent=0"
      _StyleDefs(76)  =   "Named:id=34:Heading"
      _StyleDefs(77)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(78)  =   ":id=34,.wraptext=-1"
      _StyleDefs(79)  =   "Named:id=35:Footing"
      _StyleDefs(80)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(81)  =   "Named:id=36:Selected"
      _StyleDefs(82)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(83)  =   "Named:id=37:Caption"
      _StyleDefs(84)  =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(85)  =   "Named:id=38:HighlightRow"
      _StyleDefs(86)  =   ":id=38,.parent=33,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
      _StyleDefs(87)  =   "Named:id=39:EvenRow"
      _StyleDefs(88)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(89)  =   "Named:id=40:OddRow"
      _StyleDefs(90)  =   ":id=40,.parent=33"
      _StyleDefs(91)  =   "Named:id=41:RecordSelector"
      _StyleDefs(92)  =   ":id=41,.parent=34"
      _StyleDefs(93)  =   "Named:id=42:FilterBar"
      _StyleDefs(94)  =   ":id=42,.parent=33"
   End
   Begin Threed.SSPanel PanPedido 
      Height          =   1710
      Left            =   60
      TabIndex        =   1
      Top             =   15
      Width           =   9240
      _Version        =   65536
      _ExtentX        =   16298
      _ExtentY        =   3016
      _StockProps     =   15
      ForeColor       =   4210688
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BorderWidth     =   1
      BevelInner      =   1
      Begin VB.TextBox TxtAF 
         Height          =   315
         Left            =   1455
         MaxLength       =   20
         TabIndex        =   11
         Top             =   120
         Width           =   1815
      End
      Begin VB.CommandButton CmdItens 
         Caption         =   "&Preencher Itens"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Left            =   6900
         TabIndex        =   10
         Top             =   1335
         Width           =   1980
      End
      Begin MSDataListLib.DataCombo CboFornecedor 
         Bindings        =   "TelaRecebimentoAF.frx":0000
         Height          =   315
         Left            =   1440
         TabIndex        =   8
         Top             =   510
         Width           =   7455
         _ExtentX        =   13150
         _ExtentY        =   556
         _Version        =   393216
         Style           =   2
         ListField       =   "COMBOFornecedor"
         BoundColumn     =   "aufo_cd_Codigo"
         Text            =   ""
      End
      Begin MSComCtl2.DTPicker DtpDtRecebimento 
         Height          =   330
         Left            =   7350
         TabIndex        =   9
         Top             =   900
         Width           =   1545
         _ExtentX        =   2725
         _ExtentY        =   582
         _Version        =   393216
         Format          =   42926081
         CurrentDate     =   37434.7370601852
      End
      Begin MSDataListLib.DataCombo CboNF 
         Bindings        =   "TelaRecebimentoAF.frx":001F
         Height          =   315
         Left            =   1440
         TabIndex        =   12
         Top             =   930
         Width           =   2865
         _ExtentX        =   5054
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "reaf_tx_NotaFiscal"
         BoundColumn     =   "aufo_cd_Codigo"
         Text            =   ""
      End
      Begin VB.Label LblDtReceb 
         BackColor       =   &H00C0C0C0&
         Caption         =   "Data de Recebimento:"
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
         Left            =   5295
         TabIndex        =   7
         Top             =   960
         Width           =   2145
      End
      Begin VB.Label LblNF 
         BackColor       =   &H00C0C0C0&
         Caption         =   "Nota Fiscal:"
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
         Left            =   345
         TabIndex        =   6
         Top             =   945
         Width           =   1620
      End
      Begin VB.Label LblFornecedor 
         BackColor       =   &H00C0C0C0&
         Caption         =   "Fornecedor:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   345
         TabIndex        =   3
         Top             =   555
         Width           =   1095
      End
      Begin VB.Label LblPedido 
         BackColor       =   &H00C0C0C0&
         Caption         =   "AF Número:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   225
         Left            =   345
         TabIndex        =   2
         Top             =   150
         Width           =   2370
      End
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
      Height          =   300
      Left            =   7845
      TabIndex        =   0
      Top             =   5040
      Width           =   1470
   End
   Begin MSAdodcLib.Adodc DatCboFornecedor 
      Height          =   330
      Left            =   -30
      Top             =   4965
      Visible         =   0   'False
      Width           =   2670
      _ExtentX        =   4710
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
      Caption         =   "DatCboFornecedor"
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
   Begin MSAdodcLib.Adodc DatCboNF 
      Height          =   330
      Left            =   0
      Top             =   5145
      Visible         =   0   'False
      Width           =   2160
      _ExtentX        =   3810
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
      Caption         =   "DatCboNF"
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
Attribute VB_Name = "TelaRecebimentoAF"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim VFV_ITENS As New XArray       'Vetor do grid de Itens que deverão ser definidos os vencedores

Sub subEnviarEmailMudancaStatus()
  
  Dim XLT_ARQUIVO As String
  Dim XLO_RECORDSET As New ADODB.Recordset
  Dim XLT_MOTIVO As String
  Dim XLT_SERVIDOR As String
  Dim XLT_PORTA As String
  Dim XLO_PADRAO As New ADODB.Recordset
  Dim XLT_SQL As String
  Dim XLT_EMAIL As String
  Dim XLT_REMETENTE As String
  Dim xOperador As Integer
  Dim XLT_MENSAGEM As String
  
  Me.MousePointer = vbHourglass
 
  'Pegando E-mail do Remetente
  XLT_SQL = "SELECT  func_tx_Email, func_tx_nome FROM Funcionarios WHERE func_tx_nome LIKE '" & XGT_USUARIO & "'"
  SubQOpenRecordset XLO_RECORDSET, XLT_SQL, Estatico
  
  If XLO_RECORDSET.EOF Then
      MsgBox "Seu e-mail não está cadastrado.O e-mail não pôde ser enviado. " + Chr(13) + "Favor cadastrar e depois gravar os vencedores novamente!", vbCritical, "ATENÇÃO"
      Me.MousePointer = vbDefault
      XLO_RECORDSET.Close
      Exit Sub
  Else
     XLT_REMETENTE = XLO_RECORDSET!func_tx_Email
  End If
  
  XLO_RECORDSET.Close
  
   'Pegando as solicitações que fazem parte do recebimento
  Dim XLT_SOLICITACAO As String
  
  XLT_SOLICITACAO = ""
  
  SubQOpenRecordset XLO_RECORDSET, "SELECT soli_cd_codigo " & _
        " FROM Solicitacoes WHERE soli_cd_codigo IN (SELECT DISTINCT soli_cd_codigo  " & _
        " FROM ItensAF WHERE aufo_cd_Codigo = " & CStr(TelaAF.Adodc1.Recordset.Fields("aufo_cd_Codigo")) & ")", Estatico
  
  While Not XLO_RECORDSET.EOF
     XLT_SOLICITACAO = XLT_SOLICITACAO + CStr(XLO_RECORDSET!soli_cd_Codigo) + ","
     XLO_RECORDSET.MoveNext
  Wend
  
  XLT_SOLICITACAO = Left(XLT_SOLICITACAO, Len(XLT_SOLICITACAO) - 1)
  XLO_RECORDSET.Close
  
  'Pegando o Email do Solicitante
  XLT_EMAIL = ""
  
  SubQOpenRecordset XLO_RECORDSET, "SELECT func_tx_nome, func_tx_email FROM " & _
        "Funcionarios WHERE func_cd_Operador IN (SELECT func_cd_solicitante " & _
        " FROM Solicitacoes WHERE soli_cd_codigo IN (SELECT DISTINCT soli_cd_codigo  " & _
        " FROM ItensAF WHERE aufo_cd_Codigo = " & CStr(Chave) & "))", Estatico
  
  
  While Not XLO_RECORDSET.EOF
      If IsNull(XLO_RECORDSET!func_tx_Email) Or (XLO_RECORDSET!func_tx_Email = "") Then
         MsgBox "O e-mail de " & XLO_RECORDSET!func_tx_nome & " não está cadastrado." & _
         " O e-mail não pôde ser enviado. " + Chr(13) + " Favor cadastrar e depois aprovar os vencedores novamente!!", vbCritical, "ATENÇÃO"
         Me.MousePointer = vbDefault
         XLO_RECORDSET.Close
         Exit Sub
      End If
      XLT_EMAIL = XLT_EMAIL + XLO_RECORDSET!func_tx_Email + ";"
      XLO_RECORDSET.MoveNext
  Wend
  
 XLO_RECORDSET.Close
  
 'Pegando o Email do gestor do CR da solicitação
  XLT_SQL = "SELECT DISTINCT Funcionarios.func_tx_Nome, Funcionarios.func_tx_Email FROM AutorizacoesFornecimentos " & _
            "INNER JOIN ItensAF ON ItensAF.aufo_cd_Codigo = AutorizacoesFornecimentos.aufo_cd_Codigo " & _
            "INNER JOIN Solicitacoes ON Solicitacoes.soli_cd_codigo = ItensAF.soli_cd_codigo " & _
            "INNER JOIN CentroResultados ON CentroResultados.cere_cd_Pcr = Solicitacoes.cere_cd_Pcr " & _
            "INNER JOIN Funcionarios ON Funcionarios.func_cd_Operador = CentroResultados.func_cd_gestor " & _
            "WHERE AutorizacoesFornecimentos.aufo_cd_Codigo = " & CStr(Chave) & ""
  
  SubQOpenRecordset XLO_RECORDSET, XLT_SQL, Estatico
  
  While Not XLO_RECORDSET.EOF
      If IsNull(XLO_RECORDSET!func_tx_Email) Or (XLO_RECORDSET!func_tx_Email = "") Then
         MsgBox "O e-mail de " & XLO_RECORDSET!func_tx_nome & " não está cadastrado." & _
         " O e-mail não pôde ser enviado. " + Chr(13) + " Favor cadastrar e depois aprovar os vencedores novamente!!", vbCritical, "ATENÇÃO"
         Me.MousePointer = vbDefault
         XLO_RECORDSET.Close
         Exit Sub
      End If
      XLT_EMAIL = XLT_EMAIL + XLO_RECORDSET!func_tx_Email + ";"
      XLO_RECORDSET.MoveNext
  Wend
  
  XLO_RECORDSET.Close
  
'   'Pegando o Email do Autorizador
'SubQOpenRecordset XLO_RECORDSET, "SELECT func_tx_nome, func_tx_email FROM " & _
'        "Funcionarios WHERE func_cd_Operador IN (SELECT func_cd_solicitante " & _
'        " FROM Solicitacoes WHERE soli_cd_codigo IN (SELECT DISTINCT soli_cd_codigo  " & _
'        " FROM ItensAF WHERE aufo_cd_Codigo = " & CStr(Chave) & "))", Estatico
'
'  While Not XLO_RECORDSET.EOF
'      If IsNull(XLO_RECORDSET!func_tx_Email) Or (XLO_RECORDSET!func_tx_Email = "") Then
'         MsgBox "O e-mail de " & XLO_RECORDSET!func_tx_nome & " não está cadastrado." & _
'         " O e-mail não pôde ser enviado. " + Chr(13) + " Favor cadastrar e depois aprovar os vencedores novamente!!", vbCritical, "ATENÇÃO"
'         Me.MousePointer = vbDefault
'         XLO_RECORDSET.Close
'         Exit Sub
'      End If
'      XLT_EMAIL = XLT_EMAIL + XLO_RECORDSET!func_tx_Email + ";"
'      XLO_RECORDSET.MoveNext
'  Wend
  
  XLT_EMAIL = Left(XLT_EMAIL, Len(XLT_EMAIL) - 1)
  
  With FrmEnviarEmail
       .Servidor = XLT_SERVIDOR
       .Porta = XLT_PORTA
       .Assunto = "AUTORIAÇÃO DE FORNECIMENTO nº " & Chave
       .Mensagem = "Status: Autorização de Fornecimento Emitida. SOLICITAÇÕES Nº : " & XLT_SOLICITACAO
       .Destinatario = XLT_EMAIL
       .Remetente = XLT_REMETENTE
       .Show vbModal
  End With
  
  Me.MousePointer = vbDefault

End Sub

Private Sub CboFornecedor_Change()
    TxtAF.Text = CboFornecedor.BoundText
    If TxtAF.Text <> "" Then
        subConectarControleDadosNV DatCboNF, "SELECT DISTINCT aufo_cd_Codigo, reaf_tx_NotaFiscal FROM RecebimentosAF WHERE aufo_cd_Codigo = " & TxtAF.Text & " ORDER BY reaf_tx_NotaFiscal", Estatico
    Else
        subConectarControleDadosNV DatCboNF, "SELECT DISTINCT aufo_cd_Codigo, reaf_tx_NotaFiscal FROM RecebimentosAF WHERE aufo_cd_Codigo = -1 ORDER BY reaf_tx_NotaFiscal", Estatico
    End If
'    Call PreencheGRID
End Sub

Private Sub CboNF_Change()
    CmdItens.Enabled = True
End Sub

Private Sub CmdConsultar_Click()
    Chave = CLng(GrdItens.Columns("Solicitação").Text)
    XInserir = "C"
    FrmSolicitacoes.Show 1
End Sub

Private Sub CmdExcluirNF_Click()
    Dim XLT_SQL As String
    
    XLT_SQL = "DELETE FROM RecebimentosAF WHERE aufo_cd_Codigo = " & TxtAF.Text & " AND reaf_tx_NotaFiscal = '" & CboNF.Text & "'"
    Conexao.Execute XLT_SQL
    
    'Colocar a data de fechamento como pendente
    XLT_SQL = "UPDATE AutorizacoesFornecimentos SET aufo_dt_Fechamento = Null WHERE aufo_cd_Codigo = " & TxtAF.Text
    Conexao.Execute XLT_SQL
    
    'Limpar campos para nova inserção de dados
    CboFornecedor.BoundText = ""
    CboNF.Text = ""
    XLT_SQL = "SELECT ItensAF.*, Materiais.mate_tx_NomeBase FROM Materiais INNER JOIN ItensAF ON Materiais.mate_cd_Reduzido = ItensAF.mate_cd_Reduzido WHERE aufo_cd_Codigo = -1 ORDER BY Materiais.mate_tx_NomeBase, pedi_cd_Pedido"
    subCarregaVetor XLT_SQL, Array("mate_tx_nomebase", "pedi_cd_Pedido", "unfo_cd_UnidadeFornecimento", _
                                         "itaf_vl_Quantidade", "", "", "mate_cd_reduzido"), _
                    VFV_ITENS, GrdItens
    
    CmdExcluirNF.Enabled = False
    TxtAF.SetFocus
End Sub

Private Sub CmdGravar_Click()
    Dim XLT_SQL As String
    Dim XLO_RECEBE As Object
    Dim XLO_CHECK As Object
    Dim XLB_ENTREGOUTUDO As Boolean
    Dim XLT_STATUSITEM As String
    
    If CmdItens.Enabled = True Then
        MsgBox "Os itens apresentados não equivalem aos dados da AF preenchidos. Clique em Preencher Itens para atualizar itens, cadastre quantidades da NF digitada e, só após, grave os dados.", vbInformation + vbOKOnly, "ATENÇÃO"
        CmdItens.SetFocus
        Exit Sub
    End If
    
    XLB_ENTREGOUTUDO = True
    Conexao.BeginTrans
    GrdItens.MoveFirst
    Do While Not GrdItens.EOF
        XLT_STATUSITEM = "S17"
        If CSng(GrdItens.Columns("Quantidade Autorizada")) > (CSng(GrdItens.Columns("Quantidade Recebida")) + CSng(GrdItens.Columns("Quantidade desta NF"))) Then
            XLB_ENTREGOUTUDO = False
            XLT_STATUSITEM = "S16"
        End If
        If CSng(GrdItens.Columns("Quantidade desta NF")) > 0 Then
            XLT_SQL = "SELECT * FROM RecebimentosAF WHERE aufo_cd_Codigo = " & TxtAF.Text & " AND pedi_cd_Pedido = " & GrdItens.Columns("Pedido") & " AND mate_cd_Reduzido = " & GrdItens.Columns("CodMaterial") & " AND reaf_tx_NotaFiscal = '" & CboNF.Text & "'"
            SubQOpenRecordset XLO_RECEBE, XLT_SQL, Dinamico
            If XLO_RECEBE.EOF Then
                XLO_RECEBE.AddNew
                XLO_RECEBE!aufo_cd_Codigo = CLng(TxtAF.Text)
                XLO_RECEBE!pedi_cd_Pedido = CLng(GrdItens.Columns("Pedido"))
                XLO_RECEBE!mate_cd_Reduzido = CLng(GrdItens.Columns("CodMaterial"))
                XLO_RECEBE!soli_cd_Codigo = CLng(GrdItens.Columns("Solicitação"))
                XLO_RECEBE!reaf_tx_NotaFiscal = CboNF.Text
            End If
            XLO_RECEBE!reaf_dt_Recebimento = Format(Now, "dd/mm/yyyy")
            XLO_RECEBE!reaf_vl_Quantidade = CSng(GrdItens.Columns("Quantidade desta NF"))
            XLO_RECEBE.Update
            
            'Atualizando Status da Solicitação
            SubQOpenRecordset XLO_CHECK, "SELECT * FROM ItensSolicitacoes WHERE pedi_cd_Pedido = " & GrdItens.Columns("Pedido") & " AND mate_cd_Reduzido = " & GrdItens.Columns("CodMaterial"), Dinamico
            Do While Not XLO_CHECK.EOF
                XLT_SQL = "UPDATE Solicitacoes SET soli_tx_Status = 'S17' WHERE soli_cd_Codigo = " & XLO_CHECK!soli_cd_Codigo
                Conexao.Execute XLT_SQL
                XLO_CHECK!itso_tx_status = XLT_STATUSITEM
                XLO_CHECK.Update
                XLO_CHECK.MoveNext
            Loop
            XLO_CHECK.Close
            
            'Atualizando Status do Pedido
            XLT_SQL = "UPDATE Pedidos SET pedi_tx_Status = 'S17' WHERE pedi_cd_Pedido = " & GrdItens.Columns("Pedido")
            Conexao.Execute XLT_SQL
            
            XLO_RECEBE.Close
        End If
        GrdItens.MoveNext
    Loop
    'Atualizar a data de fechamento na AF, se todos já foram entregues
    If XLB_ENTREGOUTUDO Then
        XLT_SQL = "UPDATE AutorizacoesFornecimentos SET aufo_dt_Fechamento = " & FunNuloData(Now, NomeSgbd) & " WHERE aufo_cd_Codigo = " & TxtAF.Text
    Else
        XLT_SQL = "UPDATE AutorizacoesFornecimentos SET aufo_dt_Fechamento = Null WHERE aufo_cd_Codigo = " & TxtAF.Text
    End If
    Conexao.Execute XLT_SQL
    
    Conexao.CommitTrans
    
    If XGB_EMAIL Then
        Call subEnviarEmailMudancaStatus
    End If
'    Unload Me
End Sub

Private Sub CmdItens_Click()
    If FunObrigatorioTXT(TxtAF, "O Número da AF é obrigatório") Then Exit Sub
    If FunObrigatorioCBO(CboNF, "O Número da Nota Fiscal é obrigatório") Then Exit Sub

    Call subPreencherGRID
    CmdItens.Enabled = False
    CmdConsultar.Enabled = True
End Sub

Private Sub CmdSair_Click()
    Unload Me
End Sub

Private Sub Form_Activate()
    'DtpDtRecebimento.Value = Format(Now, "dd/mm/yyyy")
End Sub

Private Sub subPreencherGRID()
    Dim XLT_SQL As String
    Dim XLO_CHECK As Object
    Dim XLB_ALTERACAO As Boolean
    
    XLT_SQL = "SELECT ItensAF.*, Materiais.mate_tx_NomeBase, Fabricantes.fabr_tx_RazaoSocial, CentroResultados.cere_cd_Estruturado FROM CentroResultados RIGHT JOIN (Solicitacoes RIGHT JOIN (Materiais RIGHT JOIN (Fabricantes RIGHT JOIN ItensAF ON Fabricantes.fabr_cd_Codigo = ItensAF.fabr_cd_Codigo) ON Materiais.mate_cd_Reduzido = ItensAF.mate_cd_Reduzido) ON Solicitacoes.soli_cd_codigo = ItensAF.soli_cd_codigo) ON CentroResultados.cere_cd_Pcr = Solicitacoes.cere_cd_Pcr WHERE aufo_cd_Codigo = " & TxtAF.Text & " ORDER BY mate_tx_NomeBase, pedi_cd_Pedido"
    'XLT_SQL = "SELECT ItensAF.*, Materiais.mate_tx_NomeBase FROM Materiais INNER JOIN ItensAF ON Materiais.mate_cd_Reduzido = ItensAF.mate_cd_Reduzido WHERE aufo_cd_Codigo = " & TxtAF.Text & " ORDER BY Materiais.mate_tx_NomeBase, pedi_cd_Pedido"
    subCarregaVetor XLT_SQL, Array("mate_tx_nomebase", "soli_cd_Codigo", "cere_cd_Estruturado", "unfo_cd_UnidadeFornecimento", _
                                         "itaf_vl_Quantidade", "", "", "mate_cd_reduzido", "pedi_cd_Pedido"), _
                    VFV_ITENS, GrdItens

    GrdItens.MoveFirst
    XLB_ALTERACAO = False
    If Not GrdItens.EOF Then
        'Verificar existencia da NF pesquisada para habilitar alteração e/ou exclusão
        XLT_SQL = "SELECT * FROM RecebimentosAF WHERE aufo_cd_Codigo = " & TxtAF.Text & " AND reaf_tx_NotaFiscal = '" & CboNF.Text & "'"
        SubQOpenRecordset XLO_CHECK, XLT_SQL, Estatico
        If Not XLO_CHECK.EOF Then
            XLB_ALTERACAO = True
            CmdExcluirNF.Enabled = True
        End If
    End If
    'Definir Quantidade já recebida
    Do While Not GrdItens.EOF
        If GrdItens.Columns("Quantidade Recebida") = "" Then
            GrdItens.Columns("Quantidade Recebida") = 0
        End If
        If GrdItens.Columns("Quantidade desta NF") = "" Then
            GrdItens.Columns("Quantidade desta NF") = 0
        End If
        'Fazer um SQL com SUM para pegar quantidade já entregue (independente de NF)
        XLT_SQL = "SELECT * FROM ConsCOMmateriaisRecebidos WHERE pedi_cd_Pedido = " & GrdItens.Columns("Pedido") & " AND mate_cd_Reduzido = " & GrdItens.Columns("CodMaterial") & " AND aufo_cd_Codigo = " & TxtAF.Text & " AND soli_cd_Codigo = " & GrdItens.Columns("Solicitação")
        SubQOpenRecordset XLO_CHECK, XLT_SQL, Estatico
        If Not XLO_CHECK.EOF Then
            GrdItens.Columns("Quantidade Recebida") = CSng(GrdItens.Columns("Quantidade Recebida")) + XLO_CHECK!TotQTD
        Else
            If GrdItens.Columns("Quantidade Recebida") = "" Then GrdItens.Columns("Quantidade Recebida") = 0
        End If
        XLO_CHECK.Close
        
        'Na inserção de uma nota preenche a quantidade com o saldo
        GrdItens.Columns("Quantidade desta NF") = CSng(GrdItens.Columns("Quantidade Autorizada")) - CSng(GrdItens.Columns("Quantidade Recebida"))
        If XLB_ALTERACAO Then
            'Prencher com dados gravados
            XLT_SQL = "SELECT * FROM RecebimentosAF WHERE pedi_cd_Pedido = " & GrdItens.Columns("Pedido") & " AND mate_cd_Reduzido = " & GrdItens.Columns("CodMaterial") & " AND aufo_cd_Codigo = " & TxtAF.Text & " AND soli_cd_Codigo = " & GrdItens.Columns("Solicitação") & " AND reaf_tx_NotaFiscal = '" & CboNF.Text & "'"
            SubQOpenRecordset XLO_CHECK, XLT_SQL, Estatico
            If Not XLO_CHECK.EOF Then
                GrdItens.Columns("Quantidade Recebida") = CSng(GrdItens.Columns("Quantidade Recebida")) - XLO_CHECK!reaf_vl_Quantidade
                GrdItens.Columns("Quantidade desta NF") = XLO_CHECK!reaf_vl_Quantidade
            Else
                GrdItens.Columns("Quantidade desta NF") = 0
            End If
        End If
        
        GrdItens.MoveNext
    Loop
    GrdItens.ReBind
    GrdItens.MoveFirst
    GrdItens.SetFocus
End Sub

Private Sub Form_Load()
    'Ajustar a Tela à resolução do monitor
    TelaRecebimentoAF.Top = Int(Resolucaoy - TelaRecebimentoAF.Height) / 2
    TelaRecebimentoAF.Left = Int(ResolucaoX - TelaRecebimentoAF.Width) / 2
    
    'subConectarControleDadosNV DatCboFornecedor, "SELECT AutorizacoesFornecimentos.*, FornClientes.focl_tx_RazaoSocial, (focl_tx_RazaoSocial + ' (' + str(aufo_cd_Codigo) + ')' ) as COMBOFornecedor FROM FornClientes INNER JOIN AutorizacoesFornecimentos ON FornClientes.focl_cd_FornCli = AutorizacoesFornecimentos.focl_cd_FornCli WHERE aufo_dt_Fechamento is null ORDER BY focl_tx_RazaoSocial, aufo_cd_Codigo", Estatico
    'subConectarControleDadosNV DatCboFornecedor, "SELECT AutorizacoesFornecimentos.*, FornClientes.focl_tx_RazaoSocial, (focl_tx_RazaoSocial + ' (' + str(aufo_cd_Codigo) + ')' ) as COMBOFornecedor FROM FornClientes INNER JOIN AutorizacoesFornecimentos ON FornClientes.focl_cd_FornCli = AutorizacoesFornecimentos.focl_cd_FornCli WHERE aufo_cd_Codigo = " & CInt(TelaAF.Adodc1.Recordset.Fields("aufo_cd_Codigo")) & " ORDER BY focl_tx_RazaoSocial, aufo_cd_Codigo", Estatico
    subConectarControleDadosNV DatCboFornecedor, "SELECT AutorizacoesFornecimentos.*, FornClientes.focl_tx_RazaoSocial, (focl_tx_RazaoSocial + ' (' + str(aufo_cd_Codigo) + ')' ) as COMBOFornecedor FROM FornClientes INNER JOIN AutorizacoesFornecimentos ON FornClientes.focl_cd_FornCli = AutorizacoesFornecimentos.focl_cd_FornCli WHERE aufo_cd_Codigo = " & CLng(TelaAF.Adodc1.Recordset.Fields("aufo_cd_Codigo")) & " ORDER BY focl_tx_RazaoSocial, aufo_cd_Codigo", Estatico
    
    TxtAF.Text = TelaAF.Adodc1.Recordset.Fields("aufo_cd_Codigo")
    CboFornecedor.BoundText = TxtAF.Text
    If Not IsNull(DatCboFornecedor.Recordset.Fields("aufo_dt_fechamento")) Then
        DtpDtRecebimento.Value = Format$(DatCboFornecedor.Recordset.Fields("aufo_dt_fechamento"), "dd/mm/yy")
        CmdGravar.Enabled = False
    Else
        DtpDtRecebimento.Value = Format(Now, "dd/mm/yyyy")
        CmdGravar.Enabled = True
    End If
    DtpDtRecebimento.Enabled = False
    
End Sub


'Private Sub GrdItens_BeforeColUpdate(ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)
'    If ColIndex = 6 Then
'        If Not IsNumeric(GrdItens.Columns(ColIndex)) Then
'            MsgBox "O conteúdo de " & GrdItens.Columns(ColIndex).Caption & " deve ser numérico", vbCritical, "ATENÇÃO"
'            Cancel = True
'        Else
'            If CSng(GrdItens.Columns(6)) > CSng(GrdItens.Columns(4)) - CSng(GrdItens.Columns(5)) Then
'                MsgBox "O valor de " & GrdItens.Columns(ColIndex).Caption & " deve ser, no máximo, a diferença da quantidade autorizada menos a quantidade já recebida", vbCritical, "ATENÇÃO"
'                Cancel = True
'            End If
'        End If
'    End If
'End Sub

 Private Sub GrdItens_KeyPress(KeyAscii As Integer)
    Dim QtdeNF As String
    QtdeNF = "0"
    
    If KeyAscii = 46 Then KeyAscii = 44
    If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 Then
        KeyAscii = 0
    End If
    If GrdItens.Columns(6) <> "" And KeyAscii <> 8 Then
        QtdeNF = GrdItens.Columns(6) & Chr(KeyAscii)
    ElseIf GrdItens.Columns(6) = "" And KeyAscii <> 8 Then
        QtdeNF = Chr(KeyAscii)
    End If
    If CSng(QtdeNF) > CSng(GrdItens.Columns(4)) - CSng(GrdItens.Columns(5)) Then
        MsgBox "O valor de " & GrdItens.Columns(6).Caption & " deve ser, no máximo, a diferença da quantidade autorizada menos a quantidade já recebida", vbInformation, "ATENÇÃO"
        KeyAscii = 0
    End If
 End Sub

Private Sub TxtAF_Change()
    CmdItens.Enabled = True
End Sub

Private Sub TxtAF_LostFocus()
    If TxtAF.Text <> "" Then
        CboFornecedor.BoundText = TxtAF.Text
        If CboFornecedor.Text = "" Then
            MsgBox "A AF digitada não existe ou não está pendente.", vbCritical + vbOKOnly, "ATENÇÃO"
            TxtAF.SetFocus
            Exit Sub
        Else
'            subConectarControleDadosNV DatCboNF, "SELECT DISTINCT aufo_cd_Codigo, reaf_tx_NotaFiscal FROM RecebimentosAF WHERE aufo_cd_Codigo = " & TxtAF.Text & " ORDER BY reaf_tx_NotaFiscal", Estatico
'            Call PreencheGRID
        End If
    End If
End Sub


Private Sub TxtNF_Change()

End Sub



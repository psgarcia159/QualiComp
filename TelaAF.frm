VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Begin VB.Form TelaAF 
   Caption         =   "Autorizações de Fornecimento"
   ClientHeight    =   5400
   ClientLeft      =   1575
   ClientTop       =   2670
   ClientWidth     =   9330
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   5400
   ScaleWidth      =   9330
   WindowState     =   2  'Maximized
   Begin TrueOleDBGrid70.TDBGrid TDBGrid1 
      Bindings        =   "TelaAF.frx":0000
      Height          =   4095
      Left            =   60
      TabIndex        =   0
      Top             =   60
      Width           =   9195
      _ExtentX        =   16219
      _ExtentY        =   7223
      _LayoutType     =   4
      _RowHeight      =   22
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Número da AF"
      Columns(0).DataField=   "aufo_cd_Codigo"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Fornecedor"
      Columns(1).DataField=   "focl_tx_RazaoSocial"
      Columns(1).NumberFormat=   "dd/mm/yyyy"
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Centro de Custo"
      Columns(2).DataField=   "cere_tx_Descricao"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Data de Emissão"
      Columns(3).DataField=   "aufo_dt_Emissao"
      Columns(3).NumberFormat=   "dd/mm/yyyy"
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "Valor"
      Columns(4).DataField=   "Valor"
      Columns(4).NumberFormat=   "Standard"
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).Caption=   "Data de Fechamento"
      Columns(5).DataField=   "aufo_dt_fechamento"
      Columns(5).NumberFormat=   "dd/mm/yyyy"
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   0
      Columns(6)._MaxComboItems=   5
      Columns(6).Caption=   "Emitente"
      Columns(6).DataField=   "Emitente"
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   7
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   3
      Splits(0).RecordSelectorWidth=   503
      Splits(0)._SavedRecordSelectors=   0   'False
      Splits(0).AllowColSelect=   0   'False
      Splits(0).DividerColor=   12632256
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=7"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=1693"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1614"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=514"
      Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(7)=   "Column(1).Width=5556"
      Splits(0)._ColumnProps(8)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(9)=   "Column(1)._WidthInPix=5477"
      Splits(0)._ColumnProps(10)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(11)=   "Column(1)._ColStyle=512"
      Splits(0)._ColumnProps(12)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(13)=   "Column(2).Width=5239"
      Splits(0)._ColumnProps(14)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(15)=   "Column(2)._WidthInPix=5159"
      Splits(0)._ColumnProps(16)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(17)=   "Column(2)._ColStyle=512"
      Splits(0)._ColumnProps(18)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(19)=   "Column(3).Width=1958"
      Splits(0)._ColumnProps(20)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(21)=   "Column(3)._WidthInPix=1879"
      Splits(0)._ColumnProps(22)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(23)=   "Column(3)._ColStyle=513"
      Splits(0)._ColumnProps(24)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(25)=   "Column(4).Width=2355"
      Splits(0)._ColumnProps(26)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(27)=   "Column(4)._WidthInPix=2275"
      Splits(0)._ColumnProps(28)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(29)=   "Column(4)._ColStyle=514"
      Splits(0)._ColumnProps(30)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(31)=   "Column(5).Width=2223"
      Splits(0)._ColumnProps(32)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(33)=   "Column(5)._WidthInPix=2143"
      Splits(0)._ColumnProps(34)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(35)=   "Column(5)._ColStyle=513"
      Splits(0)._ColumnProps(36)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(37)=   "Column(5)._MinWidth=164788864"
      Splits(0)._ColumnProps(38)=   "Column(6).Width=5953"
      Splits(0)._ColumnProps(39)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(40)=   "Column(6)._WidthInPix=5874"
      Splits(0)._ColumnProps(41)=   "Column(6)._EditAlways=0"
      Splits(0)._ColumnProps(42)=   "Column(6)._ColStyle=512"
      Splits(0)._ColumnProps(43)=   "Column(6).Order=7"
      Splits(0)._ColumnProps(44)=   "Column(6)._MinWidth=164788864"
      Splits.Count    =   1
      PrintInfos(0)._StateFlags=   3
      PrintInfos(0).Name=   "piInternal 0"
      PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageHeaderHeight=   0
      PrintInfos(0).PageFooterHeight=   0
      PrintInfos.Count=   1
      AllowUpdate     =   0   'False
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
      _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33"
      _StyleDefs(7)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37"
      _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=34,.bold=-1,.fontsize=825,.italic=0"
      _StyleDefs(9)   =   ":id=2,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(10)  =   ":id=2,.fontname=MS Sans Serif"
      _StyleDefs(11)  =   "FooterStyle:id=3,.parent=1,.namedParent=35"
      _StyleDefs(12)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(13)  =   "SelectedStyle:id=6,.parent=1,.namedParent=36"
      _StyleDefs(14)  =   "EditorStyle:id=7,.parent=1"
      _StyleDefs(15)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=38"
      _StyleDefs(16)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=39"
      _StyleDefs(17)  =   "OddRowStyle:id=10,.parent=1,.namedParent=40"
      _StyleDefs(18)  =   "RecordSelectorStyle:id=11,.parent=2,.namedParent=41"
      _StyleDefs(19)  =   "FilterBarStyle:id=12,.parent=1,.namedParent=42"
      _StyleDefs(20)  =   "Splits(0).Style:id=87,.parent=1"
      _StyleDefs(21)  =   "Splits(0).CaptionStyle:id=96,.parent=4"
      _StyleDefs(22)  =   "Splits(0).HeadingStyle:id=88,.parent=2,.alignment=2"
      _StyleDefs(23)  =   "Splits(0).FooterStyle:id=89,.parent=3"
      _StyleDefs(24)  =   "Splits(0).InactiveStyle:id=90,.parent=5"
      _StyleDefs(25)  =   "Splits(0).SelectedStyle:id=92,.parent=6,.namedParent=38"
      _StyleDefs(26)  =   "Splits(0).EditorStyle:id=91,.parent=7"
      _StyleDefs(27)  =   "Splits(0).HighlightRowStyle:id=93,.parent=8"
      _StyleDefs(28)  =   "Splits(0).EvenRowStyle:id=94,.parent=9"
      _StyleDefs(29)  =   "Splits(0).OddRowStyle:id=95,.parent=10"
      _StyleDefs(30)  =   "Splits(0).RecordSelectorStyle:id=97,.parent=11"
      _StyleDefs(31)  =   "Splits(0).FilterBarStyle:id=98,.parent=12"
      _StyleDefs(32)  =   "Splits(0).Columns(0).Style:id=16,.parent=87,.alignment=1"
      _StyleDefs(33)  =   "Splits(0).Columns(0).HeadingStyle:id=13,.parent=88"
      _StyleDefs(34)  =   "Splits(0).Columns(0).FooterStyle:id=14,.parent=89"
      _StyleDefs(35)  =   "Splits(0).Columns(0).EditorStyle:id=15,.parent=91"
      _StyleDefs(36)  =   "Splits(0).Columns(1).Style:id=20,.parent=87,.alignment=0"
      _StyleDefs(37)  =   "Splits(0).Columns(1).HeadingStyle:id=17,.parent=88"
      _StyleDefs(38)  =   "Splits(0).Columns(1).FooterStyle:id=18,.parent=89"
      _StyleDefs(39)  =   "Splits(0).Columns(1).EditorStyle:id=19,.parent=91"
      _StyleDefs(40)  =   "Splits(0).Columns(2).Style:id=32,.parent=87,.alignment=0"
      _StyleDefs(41)  =   "Splits(0).Columns(2).HeadingStyle:id=29,.parent=88"
      _StyleDefs(42)  =   "Splits(0).Columns(2).FooterStyle:id=30,.parent=89"
      _StyleDefs(43)  =   "Splits(0).Columns(2).EditorStyle:id=31,.parent=91"
      _StyleDefs(44)  =   "Splits(0).Columns(3).Style:id=50,.parent=87,.alignment=2"
      _StyleDefs(45)  =   "Splits(0).Columns(3).HeadingStyle:id=47,.parent=88"
      _StyleDefs(46)  =   "Splits(0).Columns(3).FooterStyle:id=48,.parent=89"
      _StyleDefs(47)  =   "Splits(0).Columns(3).EditorStyle:id=49,.parent=91"
      _StyleDefs(48)  =   "Splits(0).Columns(4).Style:id=46,.parent=87,.alignment=1"
      _StyleDefs(49)  =   "Splits(0).Columns(4).HeadingStyle:id=43,.parent=88"
      _StyleDefs(50)  =   "Splits(0).Columns(4).FooterStyle:id=44,.parent=89"
      _StyleDefs(51)  =   "Splits(0).Columns(4).EditorStyle:id=45,.parent=91"
      _StyleDefs(52)  =   "Splits(0).Columns(5).Style:id=24,.parent=87,.alignment=2"
      _StyleDefs(53)  =   "Splits(0).Columns(5).HeadingStyle:id=21,.parent=88"
      _StyleDefs(54)  =   "Splits(0).Columns(5).FooterStyle:id=22,.parent=89"
      _StyleDefs(55)  =   "Splits(0).Columns(5).EditorStyle:id=23,.parent=91"
      _StyleDefs(56)  =   "Splits(0).Columns(6).Style:id=58,.parent=87,.alignment=0"
      _StyleDefs(57)  =   "Splits(0).Columns(6).HeadingStyle:id=55,.parent=88"
      _StyleDefs(58)  =   "Splits(0).Columns(6).FooterStyle:id=56,.parent=89"
      _StyleDefs(59)  =   "Splits(0).Columns(6).EditorStyle:id=57,.parent=91"
      _StyleDefs(60)  =   "Named:id=33:Normal"
      _StyleDefs(61)  =   ":id=33,.parent=0"
      _StyleDefs(62)  =   "Named:id=34:Heading"
      _StyleDefs(63)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(64)  =   ":id=34,.wraptext=-1"
      _StyleDefs(65)  =   "Named:id=35:Footing"
      _StyleDefs(66)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(67)  =   "Named:id=36:Selected"
      _StyleDefs(68)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(69)  =   "Named:id=37:Caption"
      _StyleDefs(70)  =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(71)  =   "Named:id=38:HighlightRow"
      _StyleDefs(72)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(73)  =   "Named:id=39:EvenRow"
      _StyleDefs(74)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(75)  =   "Named:id=40:OddRow"
      _StyleDefs(76)  =   ":id=40,.parent=33"
      _StyleDefs(77)  =   "Named:id=41:RecordSelector"
      _StyleDefs(78)  =   ":id=41,.parent=34"
      _StyleDefs(79)  =   "Named:id=42:FilterBar"
      _StyleDefs(80)  =   ":id=42,.parent=33"
   End
   Begin MSDataListLib.DataCombo cboLocalizar 
      Bindings        =   "TelaAF.frx":0015
      Height          =   315
      Left            =   2985
      TabIndex        =   1
      Top             =   4260
      Width           =   5160
      _ExtentX        =   9102
      _ExtentY        =   556
      _Version        =   393216
      Style           =   2
      ListField       =   "aufo_cd_Codigo"
      BoundColumn     =   "aufo_cd_Codigo"
      Text            =   ""
   End
   Begin Threed.SSPanel PanBotoes 
      Height          =   720
      Left            =   0
      TabIndex        =   2
      Top             =   4680
      Width           =   9330
      _Version        =   65536
      _ExtentX        =   16457
      _ExtentY        =   1270
      _StockProps     =   15
      BackColor       =   -2147483644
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
      Begin VB.CommandButton CmdFormulario 
         Caption         =   "&Formulário"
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
         Left            =   360
         TabIndex        =   13
         Top             =   360
         Width           =   1635
      End
      Begin VB.CommandButton CmdReabrir 
         Caption         =   "Reabrir &Processo"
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
         Left            =   7320
         TabIndex        =   12
         Top             =   0
         Width           =   1635
      End
      Begin VB.CommandButton CmdRecebimento 
         Caption         =   "&Recebimento"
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
         Left            =   5580
         TabIndex        =   11
         Top             =   0
         Width           =   1635
      End
      Begin VB.CommandButton CmdInserir 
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
         Left            =   360
         TabIndex        =   9
         Top             =   0
         Width           =   1635
      End
      Begin VB.CommandButton CmdAlterar 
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
         Left            =   2100
         TabIndex        =   8
         Top             =   0
         Width           =   1635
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
         Left            =   3840
         TabIndex        =   7
         Top             =   0
         Width           =   1635
      End
      Begin VB.CommandButton cmdSelecao 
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
         Left            =   2100
         TabIndex        =   6
         Top             =   360
         Width           =   1635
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
         Left            =   3840
         TabIndex        =   5
         Top             =   360
         Width           =   1635
      End
      Begin VB.CommandButton Cmdimprimir 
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
         Left            =   5580
         TabIndex        =   4
         Top             =   360
         Width           =   1635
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
         Left            =   7320
         TabIndex        =   3
         Top             =   360
         Width           =   1635
      End
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   330
      Left            =   120
      Top             =   5880
      Visible         =   0   'False
      Width           =   2295
      _ExtentX        =   4048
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
   Begin VB.Label lblLocalizar 
      Alignment       =   1  'Right Justify
      Caption         =   "Localizar Número da AF:"
      ForeColor       =   &H00800000&
      Height          =   255
      Left            =   225
      TabIndex        =   10
      Top             =   4305
      Width           =   2670
   End
End
Attribute VB_Name = "TelaAF"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'*****************************************************************************************
'Variaveis que guardarão valores específicos de cada formulário
Dim PRIMEIRAVEZ As Boolean

Dim FRM_CONTFIL As Integer          ' Contador que armazena o número de filtros ativos
Dim FRM_ORDEM As String             ' Nome do Campo que tem a chave da Tabela ativa
Dim FRM_CAMPOS_OBRIG As String      ' Lista dos campos que são obrigatórios na tabela
Dim FRM_TIPOVAR As String           ' Tipo do campo a ser filtrado
Dim FRM_FILTROORIG As String        ' Indica os filtros determinados pelo próprio sistema
Dim FRM_FILTROATUAL As String       ' Indica o filtro atual da tabela corrente
Dim FRM_FILTRA_ESPECIAL As Integer  ' Indica se a tabela utilizada possui filtros pré-definidos pelo sistema em FiltroOrig
Dim FRM_TEM_FILTRO As Boolean       ' Informa se já foi relizado um filtro na tabela pelo usuário
Dim FRM_CONTELAORDEM As Integer     ' Indica o número de chaves utilizados para ordenação
Dim FRM_QUANTID As Long             ' Quantidade de registros da tabela
Dim FRM_FILTROU As Boolean          ' Informa se Algum campo foi filtrado
Dim FRM_ORDENS() As Integer         ' Vetor que mantem a ordem dos campos
Dim FRM_FILTROS() As String         ' Array para armazenar os Filtros da Tabela

Dim FRM_BARRAFERRAMENTASPRESSIONADA As Boolean
Dim FRM_VARIASVEZES As Boolean    'Indica se vai executar a insercao na TelaPadrao varias ou uma vez
Dim FRM_XINSERIR As String        'Flag para identificar se entrou na rotina para inserir ou alterar ('I'Inserir, 'A'Alterar, 'C'Consultar)
Dim FRM_XORIGEM As String         'Identifica a origem (que formulario) chamou o formulário ativo
Dim FRM_SQLATIVO As String
'Atualizar o SQL Ativo após modificações de filtro e ordem
'Armazena valores globais do formulario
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
        xLocalCampo = Ordem
        xLocalDescricao = xLocalDescricao
        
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
'Combo de localização
Private Sub cboLocalizar_Click(Area As Integer)
    If Area = 2 And CboLocalizar.Text <> "" Then
        Adodc1.Recordset.Bookmark = CboLocalizar.SelectedItem
    End If
End Sub
'Exclusão de regsitro
Private Sub CmdExcluir_Click()
    Dim opcao As Integer
    Dim Houve_Erro As Integer
    Dim XLO_ITENS As Object
    Dim XLO_CHECK As Object
    Dim XLO_CHECKSTATUS As Object
    Dim XLT_STATUSSOL As String
    Dim XLT_SQL As String
'    Dim ResReg As Object        'objeto de pesquisa
    Houve_Erro = False
    
    If Not FunVerifica_Permissao("FrmAF", 3) Then Exit Sub
    
    'Só pode Excluir a pessoa que fez a solicitação
'    If func_cd_operador <> Adodc1.Recordset.Fields("func_cd_Comprador") Then
'        MsgBox "Este Pedido só pode ser excluído pelo Comprador original.", vbCritical + vbOKOnly, "ATENÇÃO"
'        Exit Sub
'    End If
    
    subDesabilitaBotoes
    opcao = MsgBox("Confirma Remoção do Registro ?", 273, "CUIDADO")
    If opcao = 1 Then  'Confirma exclusão
       On Error GoTo RotuloErro
       Chave = Adodc1.Recordset.Fields("aufo_cd_Codigo")
       
       'Verifica se já houve entrada de recebimento da AF, se já, não permite apagar

       SubQOpenRecordset XLO_ITENS, "SELECT * FROM RecebimentosAF WHERE aufo_cd_Codigo = " & CStr(Chave), Estatico
       If Not XLO_ITENS.EOF Then
           MsgBox "Existem Recebimentos vinculados a esta AF, logo a mesma não poderá ser excluída.", vbCritical, "ATENÇÃO"
           XLO_ITENS.Close
           Exit Sub
       End If
       XLO_ITENS.Close
       
       Conexao.BeginTrans
       'Alterar Status dos Pedidos, Itens das Solicitacoes e Solicitacoes que estavam relacionados a esta AF
       'Atualiza Status da Solicitação
       XLT_SQL = "SELECT * FROM ItensAF WHERE aufo_cd_Codigo = " & CStr(Chave)
       SubQOpenRecordset XLO_CHECK, XLT_SQL, Estatico
       XLT_STATUSSOL = "S14"
       Do While Not XLO_CHECK.EOF
            'Atualizar Itens da Solicitações
            Conexao.Execute "UPDATE ItensSolicitacoes SET itso_tx_Status = '" & XLT_STATUSSOL & "' WHERE soli_cd_Codigo = " & CStr(XLO_CHECK!soli_cd_Codigo) & " AND mate_cd_Reduzido = " & CStr(XLO_CHECK!mate_cd_Reduzido)
            'Atualizar Pedidos
            XLT_SQL = "UPDATE Pedidos SET pedi_tx_Status = '" & XLT_STATUSSOL & "' WHERE pedi_cd_Pedido = " & XLO_CHECK!pedi_cd_Pedido
            Conexao.Execute XLT_SQL
            
            XLO_CHECK.MoveNext
       Loop
       XLO_CHECK.MoveFirst
       Do While Not XLO_CHECK.EOF
            'Definir qual o novo status deve ser gravado na Solicitação (verificando se todos os ítens são do mesmo pedido e se o status é maior do que Solicitação Autorizada)
            XLT_SQL = "SELECT * FROM ItensSolicitacoes WHERE soli_cd_Codigo = " & CStr(XLO_CHECK!soli_cd_Codigo) & " ORDER BY itso_tx_status DESC"
            SubQOpenRecordset XLO_CHECKSTATUS, XLT_SQL, Estatico
            XLT_STATUSSOL = "S14"
            If Not XLO_CHECKSTATUS.EOF Then
                If CInt(Right(XLO_CHECKSTATUS!itso_tx_status, 2)) > CInt(Right(XLT_STATUSSOL, 2)) Then
                    XLT_STATUSSOL = XLO_CHECKSTATUS!itso_tx_status
                End If
            End If
            XLO_CHECKSTATUS.Close
            'Definir qual o novo status deve ser gravado na Solicitação (verificando se todos os ítens são do mesmo pedido e se o status é maior do que Solicitação Autorizada)
            XLT_SQL = "UPDATE Solicitacoes SET soli_tx_Status = '" & XLT_STATUSSOL & "' WHERE soli_cd_Codigo = " & CStr(XLO_CHECK!soli_cd_Codigo)
            Conexao.Execute XLT_SQL
            
            XLO_CHECK.MoveNext
       Loop
       XLO_CHECK.Close
       
       Conexao.Execute "DELETE FROM AutorizacoesFornecimentos WHERE aufo_cd_Codigo = " & Chave
       
       Conexao.CommitTrans
       Adodc1.Refresh
       If Houve_Erro = False Then
          TDBGrid1.Refresh
          Quantid = Quantid - 1
          MdiPrincipal.BarraStatus.Panels(3).Text = Str(Quantid) + "/" + Str(Quantid)
          If ContFil <> 0 Then
             subContaReg Adodc1
          End If
       End If
    End If
    subHabilitaBotoes
    TDBGrid1.Enabled = True
    TDBGrid1.SetFocus
    TDBGrid1.Col = 0
    Exit Sub
RotuloErro:
    Houve_Erro = True
    funTrataErros (ComMensagem)
    Resume Next
End Sub

'impressão da listagem
Private Sub cmdImprimir_Click()
    subDesabilitaBotoes
    Call subImprimeListagemGRID(1, TDBGrid1.PrintInfo, "Relação de Autorizações de Fornecimento")
    subHabilitaBotoes
End Sub

Private Sub CmdReabrir_Click()
    If Not FunVerifica_Permissao("TelaAF", 3) Then Exit Sub
    
    Chave = Adodc1.Recordset.Fields("aufo_cd_Codigo")
    
    If MsgBox("Confirma reabertura do Processo, permitindo a reavaliação dos recebimentos?", vbYesNo + vbCritical, "CUIDADO") = vbYes Then
        Conexao.Execute "UPDATE AutorizacoesFornecimentos SET aufo_dt_Fechamento = Null WHERE aufo_cd_Codigo = " & CStr(Chave)
    End If
    
    subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
    CboLocalizar.BoundText = Chave
    If Not IsNull(CboLocalizar.SelectedItem) Then Adodc1.Recordset.Bookmark = CboLocalizar.SelectedItem
    TDBGrid1.SetFocus
End Sub

'Fecha o formulario
Private Sub CmdSair_Click()
    MdiPrincipal.BarraStatus.Panels(3).Text = ""
    MdiPrincipal.BarraStatus.Panels(1).Text = ""
    MdiPrincipal.MousePointer = vbDefault
    Unload Me
End Sub
'Seleção de filtro
Private Sub cmdSelecao_Click()
    Dim Fil As Integer
    subDesabilitaBotoes
    cmdSelecao.Enabled = False
    Set Formulario = TelaAF
    subTelaValoresGlobais "P"
    MdiPrincipal.MousePointer = vbHourglass
    TelaFiltro.Show 1 'Mostra a tela de filtros no modo modal
    MdiPrincipal.MousePointer = vbDefault
    subTelaValoresGlobais "G"

    If Filtrou = True Then
        Fil = ContFil
        subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
        ContFil = Fil
    End If
    subHabilitaBotoes
    TDBGrid1.SetFocus
End Sub

Private Sub CmdRecebimento_Click()

    'Permissão para dar entrada no recebimento de materiais
    If Not FunVerifica_Permissao("TelaAF", 2) Then Exit Sub
    
    Chave = Adodc1.Recordset.Fields("aufo_cd_Codigo")
    subDesabilitaBotoes
    MdiPrincipal.MousePointer = vbHourglass
    TelaRecebimentoAF.Show 1
    MdiPrincipal.MousePointer = vbDefault
    subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
    CboLocalizar.BoundText = Chave
    If Not IsNull(CboLocalizar.SelectedItem) Then Adodc1.Recordset.Bookmark = CboLocalizar.SelectedItem
    subHabilitaBotoes
    TDBGrid1.SetFocus
End Sub

Private Sub Cmdformulario_Click()
  If Not FunVerifica_Permissao("FrmAF", 1) Then Exit Sub
  TelaAF.MousePointer = vbHourglass
  FrmRelFormAF.Imprimir_Formulario Adodc1.Recordset("aufo_cd_codigo").Value
  TelaAF.MousePointer = vbDefault
End Sub

'quando ativa o formulario
Private Sub Form_Activate()
    Set Formulario = TelaAF
    If Not PRIMEIRAVEZ Then
        subTelaValoresGlobais "P"
    End If
    PRIMEIRAVEZ = False
End Sub
'quando carrega o formulario
Private Sub Form_Load()
    Set Formulario = TelaAF
    Call subAjustaTelaLoc
    subManutencaoJanelasAtivas "I", "TelaAF"
    xLocalDescricao = "Número da AF"
    'A condição foi colocada para considerar somente a empresa do usuário logado
    If FunVerifica_Permissao_SemMsg("TelaAF", 1) Then
        subCarregaDadosNV Adodc1, "", "aufo_cd_Codigo Desc", "", "SELECT * FROM ConsCOMafs WHERE empr_cd_Empresa = " & CStr(PCodEmpresa) 'Alteração em 11/09/08 - Patrícia.Anterior: subCarregaDadosNV Adodc1, "", "aufo_cd_Codigo", "", "SELECT * FROM ConsCOMafs WHERE empr_cd_Empresa = " & CStr(PCodEmpresa)
    Else
        subCarregaDadosNV Adodc1, "", "aufo_cd_Codigo Desc", "", "SELECT * FROM ConsCOMafs WHERE empr_cd_Empresa = " & CStr(PCodEmpresa) & " AND func_cd_gestor =  " & func_cd_operador & " OR func_cd_diretor = " & func_cd_operador & " OR cere_cd_Pcr ='" & XGL_CODPCR & "'"
    End If
    subHabilitaBotoes
    filtra_especial = True
    subTelaValoresGlobais "G"
    PRIMEIRAVEZ = True
    
    If XGB_PQUALIEST = True Then
      If PCliente <> "RJ" And PCliente <> "QUALIDADOS" Then 'DANIEL COELHO 02/05/2012 HABILITANDO BT PARA QUALIDADOS.
            CmdRecebimento.Enabled = False
            CmdReabrir.Enabled = False
       End If
    End If
    
End Sub

'quando descarrega o formulario
Private Sub Form_Unload(Cancel As Integer)
    subManutencaoJanelasAtivas "R", "TelaAF"
End Sub
'habilitação de botões
Private Sub subHabilitaBotoes()
    CmdInserir.Enabled = True
    If Not FunTabelaVazia(Adodc1) Then
        CmdAlterar.Enabled = True
        CmdExcluir.Enabled = True
    If XGB_PQUALIEST = False Or PCliente = "RJ" Then
       CmdRecebimento.Enabled = True
    End If
        cmdFormulario.Enabled = True
        Cmdimprimir.Enabled = True
        CmdOrdem.Enabled = True
        CmdRecebimento.Enabled = True
    Else
        CmdAlterar.Enabled = False
        CmdExcluir.Enabled = False
        If PCliente <> "RJ" Then CmdRecebimento.Enabled = False
        cmdFormulario.Enabled = False
        Cmdimprimir.Enabled = False
        CmdOrdem.Enabled = False
    End If
    CmdSair.Enabled = True
    'Verifica se tem Filtro Ativo
    If ContFil = 0 Then
       cmdSelecao.Enabled = False
    Else
       cmdSelecao.Enabled = True
    End If
End Sub
'aciona tela de ordenação de registros
Private Sub CmdOrdem_Click()
    subDesabilitaBotoes
    Set Formulario = TelaAF
    subTelaValoresGlobais "P"
    MdiPrincipal.MousePointer = vbHourglass
    TelaOrdem.Show 1
    MdiPrincipal.MousePointer = vbDefault
    subTelaValoresGlobais "G"
    subHabilitaBotoes
    lblLocalizar.Caption = "Localizar " & xLocalDescricao & ":"
    CboLocalizar.ListField = xLocalCampo
    CboLocalizar.Text = ""
    TDBGrid1.SetFocus
End Sub

'ativa alteração com duplo-click no grid
Private Sub TDBGrid1_DblClick()
    If Adodc1.Recordset.RecordCount <> 0 Then
        CmdAlterar_Click
    End If
End Sub
'ativa inserção de registros
Private Sub CmdInserir_Click()
    
    If Not FunVerifica_Permissao("FrmAF", 1) Then Exit Sub
    
    Chave = -1
    XInserir = "I"
    CboLocalizar.Text = ""
    subDesabilitaBotoes
    MdiPrincipal.MousePointer = vbHourglass
    FrmAF.Show 1
    MdiPrincipal.MousePointer = vbDefault
    If Chave <> -1 Then
        FRM_QUANTID = funOperacaoQuantid("+")
        subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
        CboLocalizar.BoundText = Chave
        If Not IsNull(CboLocalizar.SelectedItem) Then Adodc1.Recordset.Bookmark = CboLocalizar.SelectedItem
    End If
    subHabilitaBotoes
    TDBGrid1.SetFocus
End Sub
'desabilita botões
Private Sub subDesabilitaBotoes()
    'Objetivo: Desabilita os Botões da Tela
    CmdInserir.Enabled = False
    CmdAlterar.Enabled = False
    CmdExcluir.Enabled = False
    CmdRecebimento.Enabled = False
    CmdSair.Enabled = False
    cmdFormulario.Enabled = False
    Cmdimprimir.Enabled = False
    CmdOrdem.Enabled = False
End Sub

'ativa alteração de registro
Private Sub CmdAlterar_Click()
  If Not FunVerifica_Permissao("FrmAF", 2) Then Exit Sub
  
  'Só pode alterar a pessoa que fez o Pedido
  Chave = Adodc1.Recordset.Fields("aufo_cd_Codigo")
  If Not IsNull(Adodc1.Recordset.Fields("aufo_dt_Fechamento")) Then
    MsgBox "Esta AF já foi concluida, logo não poderá ser alterada.", vbCritical + vbOKOnly, "ATENÇÃO"
    XInserir = "C"
  Else
    XInserir = "A"
  End If
  subDesabilitaBotoes
  MdiPrincipal.MousePointer = vbHourglass
  FrmAF.Show 1
  MdiPrincipal.MousePointer = vbDefault
  If XGB_RESPOSTA Then
    subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
    CboLocalizar.BoundText = Chave
    If Not IsNull(CboLocalizar.SelectedItem) Then Adodc1.Recordset.Bookmark = CboLocalizar.SelectedItem
  End If
  subHabilitaBotoes
End Sub

' ativa FILTRO
Private Sub TDBGrid1_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
  If Button = 2 And CmdInserir.Caption = "&Inserir" Then  'Verifica se o botão da direita foi pressionado
     Set Formulario = TelaAF
     subTelaValoresGlobais "P"
     FunExecutaFiltro Adodc1, Formulario, x
     subTelaValoresGlobais "G"
  End If
  subHabilitaBotoes
End Sub

Private Sub TDBGrid1_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
  If (TDBGrid1.Columns("Data de Fechamento")) <> "" Then
     'If XGB_PQUALIEST = False Then
        CmdReabrir.Enabled = True
     'End If
  Else
    CmdReabrir.Enabled = False
  End If
End Sub



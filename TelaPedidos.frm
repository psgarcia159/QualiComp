VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Begin VB.Form TelaPedidos 
   Caption         =   "Pedidos"
   ClientHeight    =   5400
   ClientLeft      =   825
   ClientTop       =   2025
   ClientWidth     =   9330
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   5400
   ScaleWidth      =   9330
   WindowState     =   2  'Maximized
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   330
      Left            =   180
      Top             =   1020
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
   Begin Threed.SSPanel PanAutorizacao 
      Height          =   2490
      Left            =   480
      TabIndex        =   14
      Top             =   1080
      Visible         =   0   'False
      Width           =   8775
      _Version        =   65536
      _ExtentX        =   15478
      _ExtentY        =   4392
      _StockProps     =   15
      Caption         =   "   Avaliação do Pedido Nº 1"
      ForeColor       =   8388608
      BackColor       =   14737632
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BorderWidth     =   2
      BevelInner      =   1
      Alignment       =   0
      Begin VB.CommandButton CmdGravaAprovacao 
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
         Height          =   330
         Left            =   6360
         TabIndex        =   24
         Top             =   2040
         Width           =   1080
      End
      Begin VB.CommandButton CmdDesisteAprovacao 
         Caption         =   "&Desiste"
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
         Left            =   7530
         TabIndex        =   23
         Top             =   2040
         Width           =   1080
      End
      Begin VB.CheckBox ChkAutorizado 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Autorizado"
         ForeColor       =   &H8000000D&
         Height          =   255
         Left            =   135
         TabIndex        =   19
         Top             =   450
         Width           =   1335
      End
      Begin VB.CheckBox ChkNaoAutorizado 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Não Autorizado"
         ForeColor       =   &H8000000D&
         Height          =   255
         Left            =   135
         TabIndex        =   18
         Top             =   765
         Width           =   1485
      End
      Begin VB.TextBox TxtDtAutorizacao 
         BackColor       =   &H00E0E0E0&
         Enabled         =   0   'False
         Height          =   315
         Left            =   7380
         TabIndex        =   17
         Top             =   600
         Width           =   1230
      End
      Begin VB.TextBox TxtAutorizador 
         BackColor       =   &H00E0E0E0&
         Enabled         =   0   'False
         Height          =   315
         Left            =   2370
         TabIndex        =   16
         Top             =   600
         Width           =   4500
      End
      Begin VB.TextBox TxtJustificativaNAprov 
         Enabled         =   0   'False
         Height          =   600
         Left            =   120
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   15
         Top             =   1275
         Width           =   8520
      End
      Begin VB.Label LblDtAutorizacao 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Em:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   6795
         TabIndex        =   22
         Top             =   645
         Width           =   495
      End
      Begin VB.Label LblAutorizador 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Por:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1935
         TabIndex        =   21
         Top             =   615
         Width           =   360
      End
      Begin VB.Label LblJustificativaNAprov 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Justificativa da Não Aprovação:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   120
         TabIndex        =   20
         Top             =   1065
         Width           =   3465
      End
   End
   Begin TrueOleDBGrid70.TDBGrid TDBGrid1 
      Bindings        =   "TelaPedidos.frx":0000
      Height          =   4095
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   9330
      _ExtentX        =   16457
      _ExtentY        =   7223
      _LayoutType     =   4
      _RowHeight      =   22
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Número do Pedido"
      Columns(0).DataField=   "pedi_cd_Pedido"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Data de Elaboração"
      Columns(1).DataField=   "pedi_dt_Elaboracao"
      Columns(1).NumberFormat=   "dd/mm/yyyy"
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Comprador"
      Columns(2).DataField=   "Comprador"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Status"
      Columns(3).DataField=   "cost_tx_Descricao"
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "Data Autorização (Gerente)"
      Columns(4).DataField=   "pedi_dt_AutorizacaoGerente"
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).Caption=   "Autorizador (Gerente)"
      Columns(5).DataField=   "AutorizadorGerente"
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   0
      Columns(6)._MaxComboItems=   5
      Columns(6).Caption=   "Data da Autorização"
      Columns(6).DataField=   "pedi_dt_Autorizacao"
      Columns(6).NumberFormat=   "dd/mm/yyyy"
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(7)._VlistStyle=   0
      Columns(7)._MaxComboItems=   5
      Columns(7).Caption=   "Autorizador"
      Columns(7).DataField=   "Autorizador"
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(8)._VlistStyle=   0
      Columns(8)._MaxComboItems=   5
      Columns(8).Caption=   "CodStatus"
      Columns(8).DataField=   "CODSTATUS"
      Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   9
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   3
      Splits(0).RecordSelectorWidth=   503
      Splits(0)._SavedRecordSelectors=   0   'False
      Splits(0).AllowColSelect=   0   'False
      Splits(0).DividerColor=   12632256
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=9"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=2143"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2064"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=516"
      Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(7)=   "Column(1).Width=2328"
      Splits(0)._ColumnProps(8)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(9)=   "Column(1)._WidthInPix=2249"
      Splits(0)._ColumnProps(10)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(11)=   "Column(1)._ColStyle=513"
      Splits(0)._ColumnProps(12)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(13)=   "Column(2).Width=4604"
      Splits(0)._ColumnProps(14)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(15)=   "Column(2)._WidthInPix=4524"
      Splits(0)._ColumnProps(16)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(17)=   "Column(2)._ColStyle=512"
      Splits(0)._ColumnProps(18)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(19)=   "Column(3).Width=4683"
      Splits(0)._ColumnProps(20)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(21)=   "Column(3)._WidthInPix=4604"
      Splits(0)._ColumnProps(22)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(23)=   "Column(3)._ColStyle=512"
      Splits(0)._ColumnProps(24)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(25)=   "Column(4).Width=2725"
      Splits(0)._ColumnProps(26)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(27)=   "Column(4)._WidthInPix=2646"
      Splits(0)._ColumnProps(28)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(29)=   "Column(4)._ColStyle=513"
      Splits(0)._ColumnProps(30)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(31)=   "Column(5).Width=4604"
      Splits(0)._ColumnProps(32)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(33)=   "Column(5)._WidthInPix=4524"
      Splits(0)._ColumnProps(34)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(35)=   "Column(5)._ColStyle=512"
      Splits(0)._ColumnProps(36)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(37)=   "Column(6).Width=2090"
      Splits(0)._ColumnProps(38)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(39)=   "Column(6)._WidthInPix=2011"
      Splits(0)._ColumnProps(40)=   "Column(6)._EditAlways=0"
      Splits(0)._ColumnProps(41)=   "Column(6)._ColStyle=513"
      Splits(0)._ColumnProps(42)=   "Column(6).Order=7"
      Splits(0)._ColumnProps(43)=   "Column(7).Width=2593"
      Splits(0)._ColumnProps(44)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(45)=   "Column(7)._WidthInPix=2514"
      Splits(0)._ColumnProps(46)=   "Column(7)._EditAlways=0"
      Splits(0)._ColumnProps(47)=   "Column(7)._ColStyle=512"
      Splits(0)._ColumnProps(48)=   "Column(7).Order=8"
      Splits(0)._ColumnProps(49)=   "Column(7)._MinWidth=164788864"
      Splits(0)._ColumnProps(50)=   "Column(8).Width=2725"
      Splits(0)._ColumnProps(51)=   "Column(8).DividerColor=0"
      Splits(0)._ColumnProps(52)=   "Column(8)._WidthInPix=2646"
      Splits(0)._ColumnProps(53)=   "Column(8)._EditAlways=0"
      Splits(0)._ColumnProps(54)=   "Column(8)._ColStyle=516"
      Splits(0)._ColumnProps(55)=   "Column(8).Visible=0"
      Splits(0)._ColumnProps(56)=   "Column(8).Order=9"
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
      _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(7)   =   ":id=1,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(8)   =   ":id=1,.fontname=MS Sans Serif"
      _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37"
      _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=34,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(11)  =   ":id=2,.underline=0,.strikethrough=0,.charset=0"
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
      _StyleDefs(24)  =   "Splits(0).Style:id=87,.parent=1"
      _StyleDefs(25)  =   "Splits(0).CaptionStyle:id=96,.parent=4"
      _StyleDefs(26)  =   "Splits(0).HeadingStyle:id=88,.parent=2,.alignment=2"
      _StyleDefs(27)  =   "Splits(0).FooterStyle:id=89,.parent=3"
      _StyleDefs(28)  =   "Splits(0).InactiveStyle:id=90,.parent=5"
      _StyleDefs(29)  =   "Splits(0).SelectedStyle:id=92,.parent=6,.namedParent=38"
      _StyleDefs(30)  =   "Splits(0).EditorStyle:id=91,.parent=7"
      _StyleDefs(31)  =   "Splits(0).HighlightRowStyle:id=93,.parent=8"
      _StyleDefs(32)  =   "Splits(0).EvenRowStyle:id=94,.parent=9"
      _StyleDefs(33)  =   "Splits(0).OddRowStyle:id=95,.parent=10"
      _StyleDefs(34)  =   "Splits(0).RecordSelectorStyle:id=97,.parent=11"
      _StyleDefs(35)  =   "Splits(0).FilterBarStyle:id=98,.parent=12"
      _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=16,.parent=87"
      _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=13,.parent=88"
      _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=14,.parent=89"
      _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=15,.parent=91"
      _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=20,.parent=87,.alignment=2"
      _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=17,.parent=88"
      _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=18,.parent=89"
      _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=19,.parent=91"
      _StyleDefs(44)  =   "Splits(0).Columns(2).Style:id=32,.parent=87,.alignment=0"
      _StyleDefs(45)  =   "Splits(0).Columns(2).HeadingStyle:id=29,.parent=88"
      _StyleDefs(46)  =   "Splits(0).Columns(2).FooterStyle:id=30,.parent=89"
      _StyleDefs(47)  =   "Splits(0).Columns(2).EditorStyle:id=31,.parent=91"
      _StyleDefs(48)  =   "Splits(0).Columns(3).Style:id=50,.parent=87,.alignment=0"
      _StyleDefs(49)  =   "Splits(0).Columns(3).HeadingStyle:id=47,.parent=88"
      _StyleDefs(50)  =   "Splits(0).Columns(3).FooterStyle:id=48,.parent=89"
      _StyleDefs(51)  =   "Splits(0).Columns(3).EditorStyle:id=49,.parent=91"
      _StyleDefs(52)  =   "Splits(0).Columns(4).Style:id=28,.parent=87,.alignment=2"
      _StyleDefs(53)  =   "Splits(0).Columns(4).HeadingStyle:id=25,.parent=88"
      _StyleDefs(54)  =   "Splits(0).Columns(4).FooterStyle:id=26,.parent=89"
      _StyleDefs(55)  =   "Splits(0).Columns(4).EditorStyle:id=27,.parent=91"
      _StyleDefs(56)  =   "Splits(0).Columns(5).Style:id=54,.parent=87,.alignment=0"
      _StyleDefs(57)  =   "Splits(0).Columns(5).HeadingStyle:id=51,.parent=88"
      _StyleDefs(58)  =   "Splits(0).Columns(5).FooterStyle:id=52,.parent=89"
      _StyleDefs(59)  =   "Splits(0).Columns(5).EditorStyle:id=53,.parent=91"
      _StyleDefs(60)  =   "Splits(0).Columns(6).Style:id=46,.parent=87,.alignment=2"
      _StyleDefs(61)  =   "Splits(0).Columns(6).HeadingStyle:id=43,.parent=88"
      _StyleDefs(62)  =   "Splits(0).Columns(6).FooterStyle:id=44,.parent=89"
      _StyleDefs(63)  =   "Splits(0).Columns(6).EditorStyle:id=45,.parent=91"
      _StyleDefs(64)  =   "Splits(0).Columns(7).Style:id=58,.parent=87,.alignment=0"
      _StyleDefs(65)  =   "Splits(0).Columns(7).HeadingStyle:id=55,.parent=88"
      _StyleDefs(66)  =   "Splits(0).Columns(7).FooterStyle:id=56,.parent=89"
      _StyleDefs(67)  =   "Splits(0).Columns(7).EditorStyle:id=57,.parent=91"
      _StyleDefs(68)  =   "Splits(0).Columns(8).Style:id=24,.parent=87"
      _StyleDefs(69)  =   "Splits(0).Columns(8).HeadingStyle:id=21,.parent=88"
      _StyleDefs(70)  =   "Splits(0).Columns(8).FooterStyle:id=22,.parent=89"
      _StyleDefs(71)  =   "Splits(0).Columns(8).EditorStyle:id=23,.parent=91"
      _StyleDefs(72)  =   "Named:id=33:Normal"
      _StyleDefs(73)  =   ":id=33,.parent=0"
      _StyleDefs(74)  =   "Named:id=34:Heading"
      _StyleDefs(75)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(76)  =   ":id=34,.wraptext=-1"
      _StyleDefs(77)  =   "Named:id=35:Footing"
      _StyleDefs(78)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(79)  =   "Named:id=36:Selected"
      _StyleDefs(80)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(81)  =   "Named:id=37:Caption"
      _StyleDefs(82)  =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(83)  =   "Named:id=38:HighlightRow"
      _StyleDefs(84)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(85)  =   "Named:id=39:EvenRow"
      _StyleDefs(86)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(87)  =   "Named:id=40:OddRow"
      _StyleDefs(88)  =   ":id=40,.parent=33"
      _StyleDefs(89)  =   "Named:id=41:RecordSelector"
      _StyleDefs(90)  =   ":id=41,.parent=34"
      _StyleDefs(91)  =   "Named:id=42:FilterBar"
      _StyleDefs(92)  =   ":id=42,.parent=33"
   End
   Begin MSDataListLib.DataCombo cboLocalizar 
      Bindings        =   "TelaPedidos.frx":0015
      Height          =   315
      Left            =   3225
      TabIndex        =   1
      Top             =   4200
      Width           =   5160
      _ExtentX        =   9102
      _ExtentY        =   556
      _Version        =   393216
      Style           =   2
      ListField       =   "pedi_cd_Pedido"
      BoundColumn     =   "pedi_cd_Pedido"
      Text            =   ""
   End
   Begin Threed.SSPanel PanBotoes 
      Height          =   795
      Left            =   120
      TabIndex        =   2
      Top             =   4560
      Width           =   9330
      _Version        =   65536
      _ExtentX        =   16457
      _ExtentY        =   1402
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
      Begin VB.CommandButton CmdVisualizar 
         Caption         =   "Visualizar"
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
         Left            =   3650
         TabIndex        =   27
         Top             =   45
         Width           =   1130
      End
      Begin VB.CommandButton CmdResumo 
         Caption         =   "Resumo da Coleta de Preços"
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
         Left            =   1320
         TabIndex        =   26
         Top             =   420
         Width           =   2670
      End
      Begin VB.CommandButton cmdFormulario 
         Caption         =   "Formulário"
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
         Left            =   60
         TabIndex        =   25
         Top             =   420
         Width           =   1170
      End
      Begin VB.CommandButton CmdAprovacao 
         Caption         =   "Ava&liação"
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
         Left            =   7845
         TabIndex        =   13
         Top             =   45
         Width           =   1425
      End
      Begin VB.CommandButton CmdVencedores 
         Caption         =   "&Vencedores"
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
         Left            =   6360
         TabIndex        =   12
         Top             =   45
         Width           =   1425
      End
      Begin VB.CommandButton CmdFornecedores 
         Caption         =   "&Fornecedores"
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
         Left            =   4860
         TabIndex        =   11
         Top             =   45
         Width           =   1425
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
         Left            =   60
         TabIndex        =   9
         Top             =   45
         Width           =   1130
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
         Left            =   1250
         TabIndex        =   8
         Top             =   45
         Width           =   1130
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
         Left            =   2450
         TabIndex        =   7
         Top             =   45
         Width           =   1130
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
         Left            =   4080
         TabIndex        =   6
         Top             =   420
         Width           =   1230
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
         Left            =   5400
         TabIndex        =   5
         Top             =   420
         Width           =   1230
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
         Left            =   6720
         TabIndex        =   4
         Top             =   420
         Width           =   1230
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
         Left            =   8040
         TabIndex        =   3
         Top             =   420
         Width           =   1230
      End
   End
   Begin VB.Label lblLocalizar 
      Alignment       =   1  'Right Justify
      Caption         =   "Localizar Número do Pedido:"
      ForeColor       =   &H00800000&
      Height          =   255
      Left            =   465
      TabIndex        =   10
      Top             =   4245
      Width           =   2670
   End
End
Attribute VB_Name = "TelaPedidos"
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
Dim XLT_STATUS As String
Dim FRM_BARRAFERRAMENTASPRESSIONADA As Boolean
Dim FRM_VARIASVEZES As Boolean    'Indica se vai executar a insercao na TelaPadrao varias ou uma vez
Dim FRM_XINSERIR As String        'Flag para identificar se entrou na rotina para inserir ou alterar ('I'Inserir, 'A'Alterar, 'C'Consultar)
Dim FRM_XORIGEM As String         'Identifica a origem (que formulario) chamou o formulário ativo
Dim FRM_SQLATIVO As String        'Atualizar o SQL Ativo após modificações de filtro e ordem
Sub subEnviarEmailAprovacaoCompra()

  'Exit Sub
  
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
  Dim CodSolicitante As Integer
  Dim CodGestor As Integer
  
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
        " FROM ItensSolicitacoes WHERE pedi_cd_pedido = " & CStr(Chave) & ")", Estatico
  
  While Not XLO_RECORDSET.EOF
     XLT_SOLICITACAO = XLT_SOLICITACAO + CStr(XLO_RECORDSET!soli_cd_Codigo) + ","
     XLO_RECORDSET.MoveNext
  Wend
  
  XLT_SOLICITACAO = Left(XLT_SOLICITACAO, Len(XLT_SOLICITACAO) - 1)
  XLO_RECORDSET.Close
  
  'Pegando o Email do Solicitante
  XLT_EMAIL = ""
  
  SubQOpenRecordset XLO_RECORDSET, "SELECT func_cd_Operador, func_tx_nome, func_tx_email FROM " & _
        "Funcionarios WHERE func_cd_Operador in (SELECT func_cd_solicitante " & _
        " FROM Solicitacoes WHERE soli_cd_codigo in (SELECT DISTINCT soli_cd_codigo  " & _
        " FROM ItensSolicitacoes WHERE pedi_cd_pedido = " & CStr(Chave) & "))", Estatico
  
  While Not XLO_RECORDSET.EOF
      If IsNull(XLO_RECORDSET!func_tx_Email) Or (XLO_RECORDSET!func_tx_Email = "") Then
         MsgBox "O e-mail de " & XLO_RECORDSET!func_tx_nome & " não está cadastrado." & _
         " O e-mail não pôde ser enviado. " + Chr(13) + " Favor cadastrar e depois aprovar os vencedores novamente!!", vbCritical, "ATENÇÃO"
         Me.MousePointer = vbDefault
         XLO_RECORDSET.Close
         Exit Sub
      End If
      XLT_EMAIL = XLT_EMAIL + XLO_RECORDSET!func_tx_Email + ";"
      CodSolicitante = XLO_RECORDSET!func_cd_operador
      XLO_RECORDSET.MoveNext
  Wend
  
  XLO_RECORDSET.Close

  XLT_EMAIL = Left(XLT_EMAIL, Len(XLT_EMAIL) - 1) + ";"
  
  'Cássio 24/07/2013
  'Pegando o e-mail do gestor
  XLT_SQL = "SELECT DISTINCT Gestor.func_cd_operador, Gestor.func_tx_Nome, Gestor.func_tx_Email FROM Solicitacoes " & _
            "INNER JOIN ItensSolicitacoes ON ItensSolicitacoes.soli_cd_Codigo = Solicitacoes.soli_cd_codigo " & _
            "INNER JOIN Funcionarios ON Funcionarios.func_cd_Operador = Solicitacoes.func_cd_Solicitante " & _
            "INNER JOIN CentroResultados ON CentroResultados.cere_cd_Pcr = Solicitacoes.cere_cd_Pcr " & _
            "INNER JOIN Funcionarios Gestor on Gestor.func_cd_Operador = CentroResultados.func_cd_gestor " & _
            "Where ItensSolicitacoes.pedi_cd_Pedido = " & CStr(Chave) & " AND Gestor.func_cd_Operador <> " & CodSolicitante
  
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
      CodGestor = XLO_RECORDSET!func_cd_operador
      XLO_RECORDSET.MoveNext
  Wend
  
  XLO_RECORDSET.Close
  
  'Cássio 24/07/2013
  'Pegando o e-mail dos funcionários que tem autorização para emitir AF's
  If XLT_STATUS = "S14" Then
     XLT_SQL = "SELECT Funcionarios.func_tx_Nome, Funcionarios.func_tx_Email FROM Funcionarios " & _
                " INNER JOIN CentroResultados ON CentroResultados.cere_cd_Pcr = Funcionarios.cere_cd_Pcr " & _
                " INNER JOIN Habilitacoes  ON Habilitacoes.func_cd_Operador = Funcionarios.func_cd_Operador " & _
                " WHERE Habilitacoes.habi_bl_Habilitado = 'S' AND Habilitacoes.roti_tx_Ordem = 1 AND Habilitacoes.roti_tx_Programa = 'FrmAF' AND CentroResultados.empr_cd_Empresa = " & PCodEmpresa & "" & _
                " AND Funcionarios.func_cd_operador <> " & CodSolicitante & " AND Funcionarios.func_cd_operador <> " & CodGestor & ""
     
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
  End If
  
  'Pegando as solicitações que fazem parte do recebimento
  
  XLT_SOLICITACAO = ""
  
  SubQOpenRecordset XLO_RECORDSET, "SELECT soli_cd_codigo " & _
        " FROM Solicitacoes WHERE soli_cd_codigo IN (SELECT DISTINCT soli_cd_codigo  " & _
        " FROM ItensSolicitacoes WHERE pedi_cd_pedido = " & CStr(Chave) & ")", Estatico
  
  While Not XLO_RECORDSET.EOF
     XLT_SOLICITACAO = XLT_SOLICITACAO + CStr(XLO_RECORDSET!soli_cd_Codigo) + ","
     XLO_RECORDSET.MoveNext
  Wend
  
  XLT_SOLICITACAO = Left(XLT_SOLICITACAO, Len(XLT_SOLICITACAO) - 1)
  XLO_RECORDSET.Close
  
  XLT_EMAIL = Left(XLT_EMAIL, Len(XLT_EMAIL) - 1)
  
  With FrmEnviarEmail
       .Servidor = XLT_SERVIDOR
       .Porta = XLT_PORTA
       .Assunto = "PEDIDO DE COTAÇÃO nº " & Chave
       .Mensagem = "Status: " & Adodc1.Recordset.Fields("cost_tx_descricao") & ". Solicitações nº: " & XLT_SOLICITACAO
       .Destinatario = XLT_EMAIL
       .Remetente = XLT_REMETENTE
       .Show vbModal
  End With
  
  Me.MousePointer = vbDefault

End Sub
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
    If Area = 2 And cboLocalizar.Text <> "" Then
        Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
    End If
End Sub

Private Sub CmdAprovacao_Click()
    Dim XFT_STATUS As String
    
    If Not FunVerifica_Permissao("FrmPedidos", 4) Then Exit Sub
    
    PanAutorizacao.Top = Int(Resolucaoy - PanAutorizacao.Height) / 2
    PanAutorizacao.Left = Int(ResolucaoX - PanAutorizacao.Width) / 2
    PanAutorizacao.Caption = "  Avaliação do Pedido Nº " & CStr(Adodc1.Recordset.Fields("pedi_cd_Pedido"))
    
    Chave = Adodc1.Recordset.Fields("pedi_cd_Pedido")
    subDesabilitaBotoes
    
    ChkAutorizado.Value = 0
    ChkNaoAutorizado.Value = 0
    XFT_STATUS = FunNulo(Adodc1.Recordset.Fields("pedi_tx_Status"))
    If XFT_STATUS = "S14" Then   'Pedido Autorizada
        ChkAutorizado.Value = 1
    ElseIf XFT_STATUS = "S12" Then   'Pedido NÃO Autorizada
        ChkNaoAutorizado.Value = 1
    End If
    TxtAutorizador.Text = XGT_USUARIO
    TxtDtAutorizacao.Text = Format(Now, "dd/mm/yyyy")
    TxtJustificativaNAprov.Text = FunNulo(Adodc1.Recordset.Fields("pedi_me_DescNAprov"))
    PanAutorizacao.Visible = True
    
End Sub

Private Sub CmdDesisteAprovacao_Click()
    subHabilitaBotoes
    TDBGrid1.SetFocus
    PanAutorizacao.Visible = False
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
    
    If Not FunVerifica_Permissao("FrmPedidos", 3) Then Exit Sub
    
    'Só pode Excluir a pessoa que fez a solicitação
    If func_cd_operador <> Adodc1.Recordset.Fields("func_cd_Comprador") Then
        MsgBox "Este Pedido só pode ser excluído pelo Comprador original.", vbCritical + vbOKOnly, "ATENÇÃO"
        Exit Sub
    End If
    
    subDesabilitaBotoes
    opcao = MsgBox("Confirma Remoção do Registro ?", 273, "CUIDADO")
    If opcao = 1 Then  'Confirma exclusão
       On Error GoTo RotuloErro
       Chave = Adodc1.Recordset.Fields("pedi_cd_Pedido")
       'Verifica se o pedido já faz parte da composição de alguma AF - se faz, não apagar
        SubQOpenRecordset XLO_ITENS, "SELECT * FROM ItensAF WHERE pedi_cd_Pedido = " & Chave, Estatico
        If Not XLO_ITENS.EOF Then
            MsgBox "Existem AFs vinculadas a este Pedido, logo o mesmo não poderá ser excluído.", vbCritical, "ATENÇÃO"
            XLO_ITENS.Close
            Exit Sub
        End If
        XLO_ITENS.Close
       
       Conexao.BeginTrans
        
       'Atualiza Status da Solicitação
       XLT_SQL = "SELECT * FROM ItensSolicitacoes WHERE pedi_cd_Pedido = " & CStr(Chave)
       SubQOpenRecordset XLO_CHECK, XLT_SQL, Estatico
       XLT_STATUSSOL = "S03"
       Do While Not XLO_CHECK.EOF
            'Definir qual o novo status deve ser gravado na Solicitação (verificando se todos os ítens são do mesmo pedido e se o status é maior do que Solicitação Autorizada)
            XLT_SQL = "SELECT * FROM ItensSolicitacoes WHERE soli_cd_Codigo = " & CStr(XLO_CHECK!soli_cd_Codigo) & " AND pedi_cd_Pedido <> " & CStr(Chave) & " ORDER BY itso_tx_status DESC"
            SubQOpenRecordset XLO_CHECKSTATUS, XLT_SQL, Estatico
            If Not XLO_CHECKSTATUS.EOF Then
                If CInt(Right(XLO_CHECKSTATUS!itso_tx_status, 2)) > CInt(Right(XLT_STATUSSOL, 2)) Then
                    XLT_STATUSSOL = XLO_CHECKSTATUS!itso_tx_status
                End If
            End If
            XLO_CHECKSTATUS.Close
                        
            XLT_SQL = "UPDATE Solicitacoes SET soli_tx_Status = '" & XLT_STATUSSOL & "' WHERE soli_cd_Codigo = " & XLO_CHECK!soli_cd_Codigo
            Conexao.Execute XLT_SQL
            XLO_CHECK.MoveNext
       Loop
       XLO_CHECK.Close
       
       'Atualizar Itens da Solicitações
       Conexao.Execute "UPDATE ItensSolicitacoes SET pedi_cd_Pedido = Null, itso_tx_Status = 'S03' WHERE pedi_cd_Pedido = " & Chave
       
       'Excluir as Cotações dos Fornecedores associados ao pedido Em 15/05/06
       Conexao.Execute "DELETE FROM CotacoesFornecedores WHERE pedi_cd_Pedido = " & Chave
        
       'Excluir Fornecedores associados ao pedido Em 15/05/06
       Conexao.Execute "DELETE FROM FornecedoresPedidos WHERE pedi_cd_Pedido = " & Chave
        
       'Excluir o Pedido
       Conexao.Execute "DELETE FROM Pedidos WHERE pedi_cd_Pedido = " & Chave
       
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

Private Sub Cmdformulario_Click()
  If Not FunVerifica_Permissao("FrmPedidos", 1) Then Exit Sub
  With FrmRelFormPedCot
    .Show
    .edtPedido.Text = Adodc1.Recordset.Fields("pedi_cd_Pedido").Value
    .edtPedido_LostFocus
    .edtPedido.Enabled = False
  End With
End Sub

Private Sub CmdFornecedores_Click()
    'Permissão de definir fornecedores e cadastrar cotações
    If Not FunVerifica_Permissao("TelaPedidos", 2) Then Exit Sub
    
    Chave = Adodc1.Recordset.Fields("pedi_cd_Pedido")
    XInserir = "F"
    xChave = Adodc1.Recordset.Bookmark
    subDesabilitaBotoes
    MdiPrincipal.MousePointer = vbHourglass
    FrmPedidos.Show 1
    MdiPrincipal.MousePointer = vbDefault
    subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
    cboLocalizar.BoundText = Chave
    If Not IsNull(cboLocalizar.SelectedItem) Then Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
    subHabilitaBotoes
    TDBGrid1.SetFocus
End Sub

Private Sub CmdGravaAprovacao_Click()
    Dim XLT_SQL As String
    Dim XLT_DATA As String
    Dim XLO_CHECK As Object
    
    XLT_STATUS = "S10"
    If ChkAutorizado.Value = 1 Then
        XLT_STATUS = "S14"
    ElseIf ChkNaoAutorizado.Value = 1 Then
        XLT_STATUS = "S12"
    End If
    XLT_DATA = ""
    If TxtDtAutorizacao.Text <> "" Then
        XLT_DATA = "pedi_dt_Autorizacao = " & FunNuloData(TxtDtAutorizacao.Text, NomeSgbd) & ","
    End If
    
    XLT_SQL = "UPDATE Pedidos SET " & _
                   "pedi_tx_Status = '" & XLT_STATUS & "'," & _
                   "func_cd_Autorizador = " & CStr(func_cd_operador) & "," & _
                   XLT_DATA & _
                   "pedi_me_DescNAprov = '" & FunNulo(TxtJustificativaNAprov.Text) & "' " & _
              "WHERE pedi_cd_Pedido = " & CStr(Chave)

    Conexao.Execute XLT_SQL
    
    'Atualiza Status dos Itens das Solicitações
    XLT_SQL = "UPDATE ItensSolicitacoes SET itso_tx_Status = '" & XLT_STATUS & "' WHERE pedi_cd_Pedido = " & CStr(Chave)
    Conexao.Execute XLT_SQL
    
    'Atualiza Status da Solicitação
    XLT_SQL = "SELECT * FROM ItensSolicitacoes WHERE pedi_cd_Pedido = " & CStr(Chave)
    SubQOpenRecordset XLO_CHECK, XLT_SQL, Estatico
    Do While Not XLO_CHECK.EOF
        XLT_SQL = "UPDATE Solicitacoes SET soli_tx_Status = '" & XLT_STATUS & "' WHERE CAST(right(soli_tx_Status,2) AS int) < 12 AND soli_cd_Codigo = " & XLO_CHECK!soli_cd_Codigo
        Conexao.Execute XLT_SQL
        XLO_CHECK.MoveNext
    Loop
    XLO_CHECK.Close
    
    subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
    cboLocalizar.BoundText = Chave
    If Not IsNull(cboLocalizar.SelectedItem) Then Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
    Call CmdDesisteAprovacao_Click
    
    If XGB_EMAIL Then
        Call subEnviarEmailAprovacaoCompra
    End If
End Sub

'impressão da listagem
Private Sub cmdImprimir_Click()
    subDesabilitaBotoes
    Call subImprimeListagemGRID(1, TDBGrid1.PrintInfo, "Relação de Pedidos")
    subHabilitaBotoes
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
    Set Formulario = TelaPedidos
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

Private Sub CmdVencedores_Click()
    'Permissão para definir vencedores dos itens a serem comprados
    If Not FunVerifica_Permissao("TelaPedidos", 3) Then Exit Sub
    
    Chave = Adodc1.Recordset.Fields("pedi_cd_Pedido")
    xChave = Adodc1.Recordset.Bookmark
    subDesabilitaBotoes
    MdiPrincipal.MousePointer = vbHourglass
    TelaVencedores.lblComprador.Caption = "Comprador: " & TelaPedidos.Adodc1.Recordset.Fields("Comprador")
    TelaVencedores.Show 1
    MdiPrincipal.MousePointer = vbDefault
    subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
    cboLocalizar.BoundText = Chave
    If Not IsNull(cboLocalizar.SelectedItem) Then Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
    subHabilitaBotoes
    TDBGrid1.SetFocus
End Sub

Private Sub CmdResumo_Click()
  If Not FunVerifica_Permissao("FrmPedidos", 6) Then Exit Sub
  With FrmRelFormResColPrc
    .Show
    .edtPedido.Text = Adodc1.Recordset.Fields("pedi_cd_Pedido").Value
    .edtPedido.Enabled = False
  End With
End Sub



Private Sub CmdVisualizar_Click()
'If Not FunVerifica_Permissao("FrmPedidos", 2) Then Exit Sub
    Chave = Adodc1.Recordset.Fields("pedi_cd_Pedido")
    XInserir = "V"
    subDesabilitaBotoes
    MdiPrincipal.MousePointer = vbHourglass
    FrmPedidos.CmdGravar.Enabled = False
    FrmPedidos.CmdApagarCotacoes.Enabled = False
    FrmPedidos.CmdExcluirFornecedor.Enabled = False
    FrmPedidos.CmdInserirFornecedor.Enabled = False
    FrmPedidos.CmdInserirItem.Enabled = False
    FrmPedidos.CmdExcluirItem.Enabled = False
    FrmPedidos.Show 1
    MdiPrincipal.MousePointer = vbDefault
    subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
    cboLocalizar.BoundText = Chave
    If Not IsNull(cboLocalizar.SelectedItem) Then Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
    subHabilitaBotoes
    TDBGrid1.SetFocus
    
End Sub

'quando ativa o formulario
Private Sub Form_Activate()
    Set Formulario = TelaPedidos
    If Not PRIMEIRAVEZ Then
        subTelaValoresGlobais "P"
    End If
    PRIMEIRAVEZ = False
End Sub

'quando carrega o formulario
Private Sub Form_Load()
    Set Formulario = TelaPedidos
    Call subAjustaTelaLoc
    subManutencaoJanelasAtivas "I", "TelaPedidos"
    xLocalDescricao = "Data da Solicitação"
    'A condição foi colocada para considerar somente a empresa do usuário logado
    subCarregaDadosNV Adodc1, "", "pedi_cd_Pedido Desc", "", "SELECT * FROM ConsCOMpedidos WHERE empr_cd_Empresa = " & CStr(PCodEmpresa) 'Alteração em 11/09/08 - Patrícia.Anterior: subCarregaDadosNV Adodc1, "", "pedi_cd_Pedido", "", "SELECT * FROM ConsCOMpedidos WHERE empr_cd_Empresa = " & CStr(PCodEmpresa)
    subHabilitaBotoes
    filtra_especial = True
    subTelaValoresGlobais "G"
    PRIMEIRAVEZ = True
End Sub

'quando descarrega o formulario
Private Sub Form_Unload(Cancel As Integer)
    subManutencaoJanelasAtivas "R", "TelaPedidos"
End Sub

'habilitação de botões
Private Sub subHabilitaBotoes()
    CmdInserir.Enabled = True
    If Not FunTabelaVazia(Adodc1) Then
      CmdAlterar.Enabled = True
      CmdExcluir.Enabled = True
      Cmdimprimir.Enabled = True
      CmdOrdem.Enabled = True
      CmdResumo.Enabled = True
      If TDBGrid1.Columns("CODSTATUS") <> "" Then
        If CLng(TDBGrid1.Columns("CODSTATUS")) >= 4 And CLng(TDBGrid1.Columns("CODSTATUS")) <= 5 Then
            cmdFormulario.Enabled = True
        Else
            cmdFormulario.Enabled = False
        End If
        If CLng(TDBGrid1.Columns("CODSTATUS")) >= 5 And CLng(TDBGrid1.Columns("CODSTATUS")) <= 8 Then
            CmdFornecedores.Enabled = True
        Else
            CmdFornecedores.Enabled = False
        End If
        If CLng(TDBGrid1.Columns("CODSTATUS")) >= 8 And CLng(TDBGrid1.Columns("CODSTATUS")) <= 10 Or CLng(TDBGrid1.Columns("CODSTATUS")) = 18 Then
            CmdVencedores.Enabled = True
        Else
            CmdVencedores.Enabled = False
        End If
        If CLng(TDBGrid1.Columns("CODSTATUS")) >= 10 And CLng(TDBGrid1.Columns("CODSTATUS")) <= 14 Or CLng(TDBGrid1.Columns("CODSTATUS")) = 18 Then
            CmdAprovacao.Enabled = True
        Else
            CmdAprovacao.Enabled = False
        End If
      End If
    Else
      CmdAlterar.Enabled = False
      CmdExcluir.Enabled = False
      CmdFornecedores.Enabled = False
      CmdVencedores.Enabled = False
      Cmdimprimir.Enabled = False
      CmdOrdem.Enabled = False
      CmdAprovacao.Enabled = False
      cmdFormulario.Enabled = False
      CmdResumo.Enabled = True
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
    Set Formulario = TelaPedidos
    subTelaValoresGlobais "P"
    MdiPrincipal.MousePointer = vbHourglass
    TelaOrdem.Show 1
    MdiPrincipal.MousePointer = vbDefault
    subTelaValoresGlobais "G"
    subHabilitaBotoes
    lblLocalizar.Caption = "Localizar " & xLocalDescricao & ":"
    cboLocalizar.ListField = xLocalCampo
    cboLocalizar.Text = ""
    TDBGrid1.SetFocus
End Sub

Private Sub TDBGrid1_Click()
  subHabilitaBotoes
End Sub

'ativa alteração com duplo-click no grid
Private Sub TDBGrid1_DblClick()
    If Adodc1.Recordset.RecordCount <> 0 Then
        CmdAlterar_Click
    End If
End Sub

'ativa inserção de registros
Private Sub CmdInserir_Click()
    
    If Not FunVerifica_Permissao("FrmPedidos", 1) Then Exit Sub
    Chave = -1
    XInserir = "I"
    cboLocalizar.Text = ""
    subDesabilitaBotoes
    MdiPrincipal.MousePointer = vbHourglass
    FrmPedidos.Show 1
    MdiPrincipal.MousePointer = vbDefault
    If Chave <> -1 Then
        FRM_QUANTID = funOperacaoQuantid("+")
        subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
        cboLocalizar.BoundText = Chave
        If Not IsNull(cboLocalizar.SelectedItem) Then Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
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
    CmdFornecedores.Enabled = False
    CmdVencedores.Enabled = False
    CmdSair.Enabled = False
    Cmdimprimir.Enabled = False
    CmdOrdem.Enabled = False
    CmdAprovacao.Enabled = False
    CmdResumo.Enabled = False
End Sub

'ativa alteração de registro
Private Sub CmdAlterar_Click()
    Dim XLT_SQL As String
    Dim XLO_CHECK As Object
    
    If Not FunVerifica_Permissao("FrmPedidos", 2) Then Exit Sub
    
    'Só pode alterar a pessoa que fez o Pedido
    If func_cd_operador <> Adodc1.Recordset.Fields("func_cd_Comprador") Then
        MsgBox "Este Pedido só pode ser alterado pelo Comprador original.", vbCritical + vbOKOnly, "ATENÇÃO"
        Exit Sub
    End If
    
    Chave = Adodc1.Recordset.Fields("pedi_cd_Pedido")
    If Adodc1.Recordset.Fields("CODSTATUS") >= 6 And Adodc1.Recordset.Fields("CODSTATUS") <> 12 Then
        MsgBox "Os Pedidos de Cotação já foram enviados, logo não poderá ser alterado.", vbCritical + vbOKOnly, "ATENÇÃO"
        XInserir = "C"
    'Cássio 29/08/2013
    'Caso o usuário deseje reabrir um pedido não autorizado
    ElseIf Adodc1.Recordset.Fields("CODSTATUS") = 12 Then
        If MsgBox("Ao alterar um pedido não autorizado, você reabrirá o processo de compra. Deseja continuar?", vbQuestion + vbYesNo, "ATENÇÃO") = vbYes Then
            
            Conexao.BeginTrans
            'Desmarca os vencedores
            XLT_SQL = "UPDATE CotacoesFornecedores SET cofo_tx_Vencedor = NULL WHERE pedi_cd_Pedido =" & CStr(Chave)
            Conexao.Execute XLT_SQL
            
            'Atualiza Status do Pedido
            XLT_SQL = "UPDATE Pedidos SET func_cd_Autorizador = NULL, pedi_tx_Status = 'S08', pedi_dt_Autorizacao = NULL WHERE pedi_cd_Pedido =" & CStr(Chave)
            Conexao.Execute XLT_SQL
            
            'Atualiza Status dos Itens das Solicitações
            XLT_SQL = "UPDATE ItensSolicitacoes SET itso_tx_Status = 'S08' WHERE pedi_cd_Pedido = " & CStr(Chave)
            Conexao.Execute XLT_SQL
            
            'Atualiza Status da Solicitação
            XLT_SQL = "SELECT * FROM ItensSolicitacoes WHERE pedi_cd_Pedido = " & CStr(Chave)
            SubQOpenRecordset XLO_CHECK, XLT_SQL, Estatico
            Do While Not XLO_CHECK.EOF
                XLT_SQL = "UPDATE Solicitacoes SET soli_tx_Status = 'S08' WHERE soli_cd_Codigo = " & XLO_CHECK!soli_cd_Codigo
                Conexao.Execute XLT_SQL
                XLO_CHECK.MoveNext
            Loop
            XLO_CHECK.Close
            
            Conexao.CommitTrans
            subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
            
            XInserir = "A"
        End If
    Else
        XInserir = "A"
    End If
    subDesabilitaBotoes
    MdiPrincipal.MousePointer = vbHourglass
    If XInserir = "A" Or XInserir = "C" Then
        FrmPedidos.Show 1
    End If
    MdiPrincipal.MousePointer = vbDefault
    subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
    cboLocalizar.BoundText = Chave
    If Not IsNull(cboLocalizar.SelectedItem) Then Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
    subHabilitaBotoes
    TDBGrid1.SetFocus
End Sub

' ativa FILTRO
Private Sub TDBGrid1_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
  If Button = 2 And CmdInserir.Caption = "&Inserir" Then  'Verifica se o botão da direita foi pressionado
    Set Formulario = TelaPedidos
    subTelaValoresGlobais "P"
    FunExecutaFiltro Adodc1, Formulario, x
    subTelaValoresGlobais "G"
  End If
End Sub

Private Sub ChkAutorizado_Click()
    If ChkAutorizado.Value = 1 Then
        If ChkNaoAutorizado.Value = 1 Then
            ChkNaoAutorizado.Value = 0
        End If
        TxtAutorizador.Text = XGT_USUARIO
        TxtDtAutorizacao.Text = Format(Now, "dd/mm/yyyy")
    Else
        TxtAutorizador.Text = ""
        TxtDtAutorizacao.Text = ""
    End If
End Sub

Private Sub ChkNaoAutorizado_Click()
    If ChkNaoAutorizado.Value = 1 Then
        If ChkAutorizado.Value = 1 Then
            ChkAutorizado.Value = 0
        End If
        TxtAutorizador.Text = XGT_USUARIO
        TxtDtAutorizacao.Text = Format(Now, "dd/mm/yyyy")
        TxtJustificativaNAprov.Enabled = True
    Else
        TxtAutorizador.Text = ""
        TxtDtAutorizacao.Text = ""
        TxtJustificativaNAprov.Enabled = False
    End If
End Sub

Private Sub TDBGrid1_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
  subHabilitaBotoes
End Sub

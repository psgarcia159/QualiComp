VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Begin VB.Form TelaPendencias 
   Caption         =   "Pendencias"
   ClientHeight    =   5325
   ClientLeft      =   1695
   ClientTop       =   1875
   ClientWidth     =   9285
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   5325
   ScaleWidth      =   9285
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
      Height          =   315
      Left            =   7800
      TabIndex        =   5
      Top             =   4920
      Width           =   1395
   End
   Begin TabDlg.SSTab TabPendencias 
      Height          =   5325
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   9285
      _ExtentX        =   16378
      _ExtentY        =   9393
      _Version        =   393216
      Tabs            =   4
      TabsPerRow      =   4
      TabHeight       =   520
      TabCaption(0)   =   "&Solicitações"
      TabPicture(0)   =   "TelaPendencias.frx":0000
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "GrdSolicitacoes"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "CmdAvaliaSolicitacao"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).ControlCount=   2
      TabCaption(1)   =   "&Itens Pendentes"
      TabPicture(1)   =   "TelaPendencias.frx":001C
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "CmdElaborarPedido"
      Tab(1).Control(1)=   "GrdItens"
      Tab(1).ControlCount=   2
      TabCaption(2)   =   "&Pedidos"
      TabPicture(2)   =   "TelaPendencias.frx":0038
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "PanAutorizacao"
      Tab(2).Control(1)=   "CmdEmitirPC"
      Tab(2).Control(2)=   "CmdCotacoes"
      Tab(2).Control(3)=   "CmdVencedores"
      Tab(2).Control(4)=   "CmdAvaliaPedido"
      Tab(2).Control(5)=   "CmdEmitirAF"
      Tab(2).Control(6)=   "GrdPedidos"
      Tab(2).ControlCount=   7
      TabCaption(3)   =   "&AF"
      TabPicture(3)   =   "TelaPendencias.frx":0054
      Tab(3).ControlEnabled=   0   'False
      Tab(3).Control(0)=   "CmdRecebimento"
      Tab(3).Control(1)=   "GrdAF"
      Tab(3).ControlCount=   2
      Begin Threed.SSPanel PanAutorizacao 
         Height          =   2490
         Left            =   -74670
         TabIndex        =   14
         Top             =   1680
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
         Begin VB.TextBox TxtJustificativaNAprov 
            Enabled         =   0   'False
            Height          =   600
            Left            =   120
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   21
            Top             =   1275
            Width           =   8520
         End
         Begin VB.TextBox TxtAutorizador 
            BackColor       =   &H00E0E0E0&
            Enabled         =   0   'False
            Height          =   315
            Left            =   2370
            TabIndex        =   20
            Top             =   600
            Width           =   4500
         End
         Begin VB.TextBox TxtDtAutorizacao 
            BackColor       =   &H00E0E0E0&
            Enabled         =   0   'False
            Height          =   315
            Left            =   7380
            TabIndex        =   19
            Top             =   600
            Width           =   1230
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
         Begin VB.CheckBox ChkAutorizado 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Autorizado"
            ForeColor       =   &H8000000D&
            Height          =   255
            Left            =   135
            TabIndex        =   17
            Top             =   450
            Width           =   1335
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
            TabIndex        =   16
            Top             =   2040
            Width           =   1080
         End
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
            Left            =   6375
            TabIndex        =   15
            Top             =   2040
            Width           =   1080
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
            TabIndex        =   24
            Top             =   1065
            Width           =   3465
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
            TabIndex        =   23
            Top             =   615
            Width           =   360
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
         Height          =   300
         Left            =   -68760
         TabIndex        =   13
         Top             =   4920
         Width           =   1470
      End
      Begin VB.CommandButton CmdEmitirPC 
         Caption         =   "Emitir &Pedidos Cotação"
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
         Left            =   -74895
         TabIndex        =   12
         Top             =   4890
         Width           =   2190
      End
      Begin VB.CommandButton CmdCotacoes 
         Caption         =   "&Cotações"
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
         Left            =   -72645
         TabIndex        =   11
         Top             =   4890
         Width           =   1290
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
         Height          =   300
         Left            =   -71295
         TabIndex        =   10
         Top             =   4890
         Width           =   1290
      End
      Begin VB.CommandButton CmdAvaliaPedido 
         Caption         =   "&Avaliar"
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
         Left            =   -69945
         TabIndex        =   9
         Top             =   4890
         Width           =   1290
      End
      Begin VB.CommandButton CmdEmitirAF 
         Caption         =   "&Emitir AF"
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
         Left            =   -68595
         TabIndex        =   8
         Top             =   4890
         Width           =   1290
      End
      Begin VB.CommandButton CmdElaborarPedido 
         Caption         =   "&Elaborar Pedido"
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
         Left            =   -69000
         TabIndex        =   7
         Top             =   4920
         Width           =   1695
      End
      Begin VB.CommandButton CmdAvaliaSolicitacao 
         Caption         =   "&Avaliar"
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
         Left            =   6180
         TabIndex        =   6
         Top             =   4920
         Width           =   1515
      End
      Begin TrueOleDBGrid70.TDBGrid GrdAF 
         Bindings        =   "TelaPendencias.frx":0070
         Height          =   4410
         Left            =   -74955
         TabIndex        =   1
         Top             =   435
         Width           =   9195
         _ExtentX        =   16219
         _ExtentY        =   7779
         _LayoutType     =   4
         _RowHeight      =   29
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
         Columns(4).DataField=   "aufo_vl_ValorTotal"
         Columns(4).NumberFormat=   "Standard"
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   0
         Columns(5)._MaxComboItems=   5
         Columns(5).Caption=   "Emitente"
         Columns(5).DataField=   "Emitente"
         Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   6
         Splits(0)._UserFlags=   0
         Splits(0).ExtendRightColumn=   -1  'True
         Splits(0).MarqueeStyle=   3
         Splits(0).RecordSelectorWidth=   503
         Splits(0)._SavedRecordSelectors=   0   'False
         Splits(0).AllowColSelect=   0   'False
         Splits(0).DividerColor=   12632256
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=6"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=1693"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1614"
         Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=514"
         Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(7)=   "Column(1).Width=4736"
         Splits(0)._ColumnProps(8)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(9)=   "Column(1)._WidthInPix=4657"
         Splits(0)._ColumnProps(10)=   "Column(1)._EditAlways=0"
         Splits(0)._ColumnProps(11)=   "Column(1)._ColStyle=512"
         Splits(0)._ColumnProps(12)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(13)=   "Column(2).Width=4180"
         Splits(0)._ColumnProps(14)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(15)=   "Column(2)._WidthInPix=4101"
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
         Splits(0)._ColumnProps(31)=   "Column(5).Width=5953"
         Splits(0)._ColumnProps(32)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(33)=   "Column(5)._WidthInPix=5874"
         Splits(0)._ColumnProps(34)=   "Column(5)._EditAlways=0"
         Splits(0)._ColumnProps(35)=   "Column(5)._ColStyle=512"
         Splits(0)._ColumnProps(36)=   "Column(5).Order=6"
         Splits(0)._ColumnProps(37)=   "Column(5)._MinWidth=164788864"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   0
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
         _StyleDefs(52)  =   "Splits(0).Columns(5).Style:id=58,.parent=87,.alignment=0"
         _StyleDefs(53)  =   "Splits(0).Columns(5).HeadingStyle:id=55,.parent=88"
         _StyleDefs(54)  =   "Splits(0).Columns(5).FooterStyle:id=56,.parent=89"
         _StyleDefs(55)  =   "Splits(0).Columns(5).EditorStyle:id=57,.parent=91"
         _StyleDefs(56)  =   "Named:id=33:Normal"
         _StyleDefs(57)  =   ":id=33,.parent=0"
         _StyleDefs(58)  =   "Named:id=34:Heading"
         _StyleDefs(59)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(60)  =   ":id=34,.wraptext=-1"
         _StyleDefs(61)  =   "Named:id=35:Footing"
         _StyleDefs(62)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(63)  =   "Named:id=36:Selected"
         _StyleDefs(64)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(65)  =   "Named:id=37:Caption"
         _StyleDefs(66)  =   ":id=37,.parent=34,.alignment=2"
         _StyleDefs(67)  =   "Named:id=38:HighlightRow"
         _StyleDefs(68)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(69)  =   "Named:id=39:EvenRow"
         _StyleDefs(70)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
         _StyleDefs(71)  =   "Named:id=40:OddRow"
         _StyleDefs(72)  =   ":id=40,.parent=33"
         _StyleDefs(73)  =   "Named:id=41:RecordSelector"
         _StyleDefs(74)  =   ":id=41,.parent=34"
         _StyleDefs(75)  =   "Named:id=42:FilterBar"
         _StyleDefs(76)  =   ":id=42,.parent=33"
      End
      Begin TrueOleDBGrid70.TDBGrid GrdPedidos 
         Bindings        =   "TelaPendencias.frx":0084
         Height          =   4410
         Left            =   -74955
         TabIndex        =   2
         Top             =   435
         Width           =   9195
         _ExtentX        =   16219
         _ExtentY        =   7779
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
         Columns.Count   =   4
         Splits(0)._UserFlags=   0
         Splits(0).ExtendRightColumn=   -1  'True
         Splits(0).MarqueeStyle=   3
         Splits(0).RecordSelectorWidth=   503
         Splits(0)._SavedRecordSelectors=   0   'False
         Splits(0).AllowColSelect=   0   'False
         Splits(0).DividerColor=   12632256
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=4"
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
         Splits(0)._ColumnProps(13)=   "Column(2).Width=5450"
         Splits(0)._ColumnProps(14)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(15)=   "Column(2)._WidthInPix=5371"
         Splits(0)._ColumnProps(16)=   "Column(2)._EditAlways=0"
         Splits(0)._ColumnProps(17)=   "Column(2)._ColStyle=512"
         Splits(0)._ColumnProps(18)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(19)=   "Column(3).Width=5292"
         Splits(0)._ColumnProps(20)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(21)=   "Column(3)._WidthInPix=5212"
         Splits(0)._ColumnProps(22)=   "Column(3)._EditAlways=0"
         Splits(0)._ColumnProps(23)=   "Column(3)._ColStyle=512"
         Splits(0)._ColumnProps(24)=   "Column(3).Order=4"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   0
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
         _StyleDefs(32)  =   "Splits(0).Columns(0).Style:id=16,.parent=87"
         _StyleDefs(33)  =   "Splits(0).Columns(0).HeadingStyle:id=13,.parent=88"
         _StyleDefs(34)  =   "Splits(0).Columns(0).FooterStyle:id=14,.parent=89"
         _StyleDefs(35)  =   "Splits(0).Columns(0).EditorStyle:id=15,.parent=91"
         _StyleDefs(36)  =   "Splits(0).Columns(1).Style:id=20,.parent=87,.alignment=2"
         _StyleDefs(37)  =   "Splits(0).Columns(1).HeadingStyle:id=17,.parent=88"
         _StyleDefs(38)  =   "Splits(0).Columns(1).FooterStyle:id=18,.parent=89"
         _StyleDefs(39)  =   "Splits(0).Columns(1).EditorStyle:id=19,.parent=91"
         _StyleDefs(40)  =   "Splits(0).Columns(2).Style:id=32,.parent=87,.alignment=0"
         _StyleDefs(41)  =   "Splits(0).Columns(2).HeadingStyle:id=29,.parent=88"
         _StyleDefs(42)  =   "Splits(0).Columns(2).FooterStyle:id=30,.parent=89"
         _StyleDefs(43)  =   "Splits(0).Columns(2).EditorStyle:id=31,.parent=91"
         _StyleDefs(44)  =   "Splits(0).Columns(3).Style:id=50,.parent=87,.alignment=0"
         _StyleDefs(45)  =   "Splits(0).Columns(3).HeadingStyle:id=47,.parent=88"
         _StyleDefs(46)  =   "Splits(0).Columns(3).FooterStyle:id=48,.parent=89"
         _StyleDefs(47)  =   "Splits(0).Columns(3).EditorStyle:id=49,.parent=91"
         _StyleDefs(48)  =   "Named:id=33:Normal"
         _StyleDefs(49)  =   ":id=33,.parent=0"
         _StyleDefs(50)  =   "Named:id=34:Heading"
         _StyleDefs(51)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(52)  =   ":id=34,.wraptext=-1"
         _StyleDefs(53)  =   "Named:id=35:Footing"
         _StyleDefs(54)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(55)  =   "Named:id=36:Selected"
         _StyleDefs(56)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(57)  =   "Named:id=37:Caption"
         _StyleDefs(58)  =   ":id=37,.parent=34,.alignment=2"
         _StyleDefs(59)  =   "Named:id=38:HighlightRow"
         _StyleDefs(60)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(61)  =   "Named:id=39:EvenRow"
         _StyleDefs(62)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
         _StyleDefs(63)  =   "Named:id=40:OddRow"
         _StyleDefs(64)  =   ":id=40,.parent=33"
         _StyleDefs(65)  =   "Named:id=41:RecordSelector"
         _StyleDefs(66)  =   ":id=41,.parent=34"
         _StyleDefs(67)  =   "Named:id=42:FilterBar"
         _StyleDefs(68)  =   ":id=42,.parent=33"
      End
      Begin TrueOleDBGrid70.TDBGrid GrdSolicitacoes 
         Bindings        =   "TelaPendencias.frx":009D
         Height          =   4410
         Left            =   120
         TabIndex        =   3
         Top             =   435
         Width           =   9075
         _ExtentX        =   16007
         _ExtentY        =   7779
         _LayoutType     =   4
         _RowHeight      =   28
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Número"
         Columns(0).DataField=   "soli_cd_Codigo"
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Data"
         Columns(1).DataField=   "soli_dt_Solicitacao"
         Columns(1).NumberFormat=   "dd/mm/yyyy"
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "Centro de Custo"
         Columns(2).DataField=   "cere_tx_descricao"
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   "Solicitante"
         Columns(3).DataField=   "Solicitante"
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   0
         Columns(4)._MaxComboItems=   5
         Columns(4).Caption=   "Descrição"
         Columns(4).DataField=   "soli_tx_Descricao"
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   5
         Splits(0)._UserFlags=   0
         Splits(0).ExtendRightColumn=   -1  'True
         Splits(0).MarqueeStyle=   3
         Splits(0).RecordSelectorWidth=   503
         Splits(0)._SavedRecordSelectors=   0   'False
         Splits(0).AllowColSelect=   0   'False
         Splits(0).DividerColor=   12632256
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=5"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=1720"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1640"
         Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=516"
         Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(7)=   "Column(1).Width=1905"
         Splits(0)._ColumnProps(8)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(9)=   "Column(1)._WidthInPix=1826"
         Splits(0)._ColumnProps(10)=   "Column(1)._EditAlways=0"
         Splits(0)._ColumnProps(11)=   "Column(1)._ColStyle=513"
         Splits(0)._ColumnProps(12)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(13)=   "Column(2).Width=3625"
         Splits(0)._ColumnProps(14)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(15)=   "Column(2)._WidthInPix=3545"
         Splits(0)._ColumnProps(16)=   "Column(2)._EditAlways=0"
         Splits(0)._ColumnProps(17)=   "Column(2)._ColStyle=512"
         Splits(0)._ColumnProps(18)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(19)=   "Column(3).Width=3704"
         Splits(0)._ColumnProps(20)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(21)=   "Column(3)._WidthInPix=3625"
         Splits(0)._ColumnProps(22)=   "Column(3)._EditAlways=0"
         Splits(0)._ColumnProps(23)=   "Column(3)._ColStyle=512"
         Splits(0)._ColumnProps(24)=   "Column(3).Order=4"
         Splits(0)._ColumnProps(25)=   "Column(4).Width=4233"
         Splits(0)._ColumnProps(26)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(27)=   "Column(4)._WidthInPix=4154"
         Splits(0)._ColumnProps(28)=   "Column(4)._EditAlways=0"
         Splits(0)._ColumnProps(29)=   "Column(4)._ColStyle=512"
         Splits(0)._ColumnProps(30)=   "Column(4).Order=5"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   0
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
         _StyleDefs(32)  =   "Splits(0).Columns(0).Style:id=54,.parent=87"
         _StyleDefs(33)  =   "Splits(0).Columns(0).HeadingStyle:id=51,.parent=88"
         _StyleDefs(34)  =   "Splits(0).Columns(0).FooterStyle:id=52,.parent=89"
         _StyleDefs(35)  =   "Splits(0).Columns(0).EditorStyle:id=53,.parent=91"
         _StyleDefs(36)  =   "Splits(0).Columns(1).Style:id=20,.parent=87,.alignment=2"
         _StyleDefs(37)  =   "Splits(0).Columns(1).HeadingStyle:id=17,.parent=88"
         _StyleDefs(38)  =   "Splits(0).Columns(1).FooterStyle:id=18,.parent=89"
         _StyleDefs(39)  =   "Splits(0).Columns(1).EditorStyle:id=19,.parent=91"
         _StyleDefs(40)  =   "Splits(0).Columns(2).Style:id=24,.parent=87,.alignment=0"
         _StyleDefs(41)  =   "Splits(0).Columns(2).HeadingStyle:id=21,.parent=88"
         _StyleDefs(42)  =   "Splits(0).Columns(2).FooterStyle:id=22,.parent=89"
         _StyleDefs(43)  =   "Splits(0).Columns(2).EditorStyle:id=23,.parent=91"
         _StyleDefs(44)  =   "Splits(0).Columns(3).Style:id=32,.parent=87,.alignment=0"
         _StyleDefs(45)  =   "Splits(0).Columns(3).HeadingStyle:id=29,.parent=88"
         _StyleDefs(46)  =   "Splits(0).Columns(3).FooterStyle:id=30,.parent=89"
         _StyleDefs(47)  =   "Splits(0).Columns(3).EditorStyle:id=31,.parent=91"
         _StyleDefs(48)  =   "Splits(0).Columns(4).Style:id=28,.parent=87,.alignment=0"
         _StyleDefs(49)  =   "Splits(0).Columns(4).HeadingStyle:id=25,.parent=88"
         _StyleDefs(50)  =   "Splits(0).Columns(4).FooterStyle:id=26,.parent=89"
         _StyleDefs(51)  =   "Splits(0).Columns(4).EditorStyle:id=27,.parent=91"
         _StyleDefs(52)  =   "Named:id=33:Normal"
         _StyleDefs(53)  =   ":id=33,.parent=0"
         _StyleDefs(54)  =   "Named:id=34:Heading"
         _StyleDefs(55)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(56)  =   ":id=34,.wraptext=-1"
         _StyleDefs(57)  =   "Named:id=35:Footing"
         _StyleDefs(58)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(59)  =   "Named:id=36:Selected"
         _StyleDefs(60)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(61)  =   "Named:id=37:Caption"
         _StyleDefs(62)  =   ":id=37,.parent=34,.alignment=2"
         _StyleDefs(63)  =   "Named:id=38:HighlightRow"
         _StyleDefs(64)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(65)  =   "Named:id=39:EvenRow"
         _StyleDefs(66)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
         _StyleDefs(67)  =   "Named:id=40:OddRow"
         _StyleDefs(68)  =   ":id=40,.parent=33"
         _StyleDefs(69)  =   "Named:id=41:RecordSelector"
         _StyleDefs(70)  =   ":id=41,.parent=34"
         _StyleDefs(71)  =   "Named:id=42:FilterBar"
         _StyleDefs(72)  =   ":id=42,.parent=33"
      End
      Begin TrueOleDBGrid70.TDBGrid GrdItens 
         Bindings        =   "TelaPendencias.frx":00BB
         Height          =   4410
         Left            =   -74955
         TabIndex        =   4
         Top             =   435
         Width           =   9195
         _ExtentX        =   16219
         _ExtentY        =   7779
         _LayoutType     =   4
         _RowHeight      =   30
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Material"
         Columns(0).DataField=   "mate_tx_NomeBase"
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Centro de Custo"
         Columns(1).DataField=   "cere_tx_descricao"
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "Solicitação"
         Columns(2).DataField=   "soli_cd_Codigo"
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   "Data da Solicitação"
         Columns(3).DataField=   "soli_dt_Solicitacao"
         Columns(3).NumberFormat=   "dd/mm/yyyy"
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   0
         Columns(4)._MaxComboItems=   5
         Columns(4).Caption=   "Un."
         Columns(4).DataField=   "unfo_cd_UnidadeFornecimento"
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   0
         Columns(5)._MaxComboItems=   5
         Columns(5).Caption=   "Quantidade"
         Columns(5).DataField=   "itso_nr_Quantidade"
         Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   6
         Splits(0)._UserFlags=   0
         Splits(0).ExtendRightColumn=   -1  'True
         Splits(0).MarqueeStyle=   3
         Splits(0).RecordSelectorWidth=   503
         Splits(0)._SavedRecordSelectors=   0   'False
         Splits(0).AllowColSelect=   0   'False
         Splits(0).DividerColor=   12632256
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=6"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=4445"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=4366"
         Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=512"
         Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(7)=   "Column(1).Width=3757"
         Splits(0)._ColumnProps(8)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(9)=   "Column(1)._WidthInPix=3678"
         Splits(0)._ColumnProps(10)=   "Column(1)._EditAlways=0"
         Splits(0)._ColumnProps(11)=   "Column(1)._ColStyle=512"
         Splits(0)._ColumnProps(12)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(13)=   "Column(2).Width=1984"
         Splits(0)._ColumnProps(14)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(15)=   "Column(2)._WidthInPix=1905"
         Splits(0)._ColumnProps(16)=   "Column(2)._EditAlways=0"
         Splits(0)._ColumnProps(17)=   "Column(2)._ColStyle=516"
         Splits(0)._ColumnProps(18)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(19)=   "Column(3).Width=2011"
         Splits(0)._ColumnProps(20)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(21)=   "Column(3)._WidthInPix=1931"
         Splits(0)._ColumnProps(22)=   "Column(3)._EditAlways=0"
         Splits(0)._ColumnProps(23)=   "Column(3)._ColStyle=513"
         Splits(0)._ColumnProps(24)=   "Column(3).Order=4"
         Splits(0)._ColumnProps(25)=   "Column(4).Width=1032"
         Splits(0)._ColumnProps(26)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(27)=   "Column(4)._WidthInPix=953"
         Splits(0)._ColumnProps(28)=   "Column(4)._EditAlways=0"
         Splits(0)._ColumnProps(29)=   "Column(4)._ColStyle=512"
         Splits(0)._ColumnProps(30)=   "Column(4).Order=5"
         Splits(0)._ColumnProps(31)=   "Column(5).Width=1931"
         Splits(0)._ColumnProps(32)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(33)=   "Column(5)._WidthInPix=1852"
         Splits(0)._ColumnProps(34)=   "Column(5)._EditAlways=0"
         Splits(0)._ColumnProps(35)=   "Column(5)._ColStyle=512"
         Splits(0)._ColumnProps(36)=   "Column(5).Order=6"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   0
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
         _StyleDefs(32)  =   "Splits(0).Columns(0).Style:id=32,.parent=87,.alignment=0"
         _StyleDefs(33)  =   "Splits(0).Columns(0).HeadingStyle:id=29,.parent=88"
         _StyleDefs(34)  =   "Splits(0).Columns(0).FooterStyle:id=30,.parent=89"
         _StyleDefs(35)  =   "Splits(0).Columns(0).EditorStyle:id=31,.parent=91"
         _StyleDefs(36)  =   "Splits(0).Columns(1).Style:id=24,.parent=87,.alignment=0"
         _StyleDefs(37)  =   "Splits(0).Columns(1).HeadingStyle:id=21,.parent=88"
         _StyleDefs(38)  =   "Splits(0).Columns(1).FooterStyle:id=22,.parent=89"
         _StyleDefs(39)  =   "Splits(0).Columns(1).EditorStyle:id=23,.parent=91"
         _StyleDefs(40)  =   "Splits(0).Columns(2).Style:id=54,.parent=87"
         _StyleDefs(41)  =   "Splits(0).Columns(2).HeadingStyle:id=51,.parent=88"
         _StyleDefs(42)  =   "Splits(0).Columns(2).FooterStyle:id=52,.parent=89"
         _StyleDefs(43)  =   "Splits(0).Columns(2).EditorStyle:id=53,.parent=91"
         _StyleDefs(44)  =   "Splits(0).Columns(3).Style:id=20,.parent=87,.alignment=2"
         _StyleDefs(45)  =   "Splits(0).Columns(3).HeadingStyle:id=17,.parent=88"
         _StyleDefs(46)  =   "Splits(0).Columns(3).FooterStyle:id=18,.parent=89"
         _StyleDefs(47)  =   "Splits(0).Columns(3).EditorStyle:id=19,.parent=91"
         _StyleDefs(48)  =   "Splits(0).Columns(4).Style:id=28,.parent=87,.alignment=0"
         _StyleDefs(49)  =   "Splits(0).Columns(4).HeadingStyle:id=25,.parent=88"
         _StyleDefs(50)  =   "Splits(0).Columns(4).FooterStyle:id=26,.parent=89"
         _StyleDefs(51)  =   "Splits(0).Columns(4).EditorStyle:id=27,.parent=91"
         _StyleDefs(52)  =   "Splits(0).Columns(5).Style:id=50,.parent=87,.alignment=0"
         _StyleDefs(53)  =   "Splits(0).Columns(5).HeadingStyle:id=47,.parent=88"
         _StyleDefs(54)  =   "Splits(0).Columns(5).FooterStyle:id=48,.parent=89"
         _StyleDefs(55)  =   "Splits(0).Columns(5).EditorStyle:id=49,.parent=91"
         _StyleDefs(56)  =   "Named:id=33:Normal"
         _StyleDefs(57)  =   ":id=33,.parent=0"
         _StyleDefs(58)  =   "Named:id=34:Heading"
         _StyleDefs(59)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(60)  =   ":id=34,.wraptext=-1"
         _StyleDefs(61)  =   "Named:id=35:Footing"
         _StyleDefs(62)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(63)  =   "Named:id=36:Selected"
         _StyleDefs(64)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(65)  =   "Named:id=37:Caption"
         _StyleDefs(66)  =   ":id=37,.parent=34,.alignment=2"
         _StyleDefs(67)  =   "Named:id=38:HighlightRow"
         _StyleDefs(68)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(69)  =   "Named:id=39:EvenRow"
         _StyleDefs(70)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
         _StyleDefs(71)  =   "Named:id=40:OddRow"
         _StyleDefs(72)  =   ":id=40,.parent=33"
         _StyleDefs(73)  =   "Named:id=41:RecordSelector"
         _StyleDefs(74)  =   ":id=41,.parent=34"
         _StyleDefs(75)  =   "Named:id=42:FilterBar"
         _StyleDefs(76)  =   ":id=42,.parent=33"
      End
   End
   Begin MSAdodcLib.Adodc DatAF 
      Height          =   330
      Left            =   45
      Top             =   5205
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
      Caption         =   "DatAF"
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
   Begin MSAdodcLib.Adodc DatPedidos 
      Height          =   330
      Left            =   2325
      Top             =   5220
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
      Caption         =   "DatPedidos"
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
   Begin MSAdodcLib.Adodc DatSolicitacoes 
      Height          =   330
      Left            =   4620
      Top             =   5220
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
      Caption         =   "DatSolicitacoes"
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
   Begin MSAdodcLib.Adodc DatItens 
      Height          =   330
      Left            =   6915
      Top             =   5220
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
      Caption         =   "DatItens"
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
Attribute VB_Name = "TelaPendencias"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'*****************************************************************************************
'Variaveis que guardarão valores específicos de cada formulário
Dim PrimeiraVez As Boolean

Dim FRM_ContFil As Integer          ' Contador que armazena o número de filtros ativos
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
Dim FRM_VariasVezes As Boolean    'Indica se vai executar a insercao na TelaPadrao varias ou uma vez
Dim FRM_XInserir As String        'Flag para identificar se entrou na rotina para inserir ou alterar ('I'Inserir, 'A'Alterar, 'C'Consultar)
Dim FRM_XOrigem As String         'Identifica a origem (que formulario) chamou o formulário ativo
Dim FRM_SQLAtivo As String        'Atualizar o SQL Ativo após modificações de filtro e ordem

'Armazena valores globais do formulario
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
        xLocalCampo = Ordem
        xLocalDescricao = xLocalDescricao
        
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


Private Sub CmdAvaliaPedido_Click()
    Dim XFT_STATUS As String
    
    If CLng(DatPedidos.Recordset.Fields("CODSTATUS")) >= 10 And CLng(DatPedidos.Recordset.Fields("CODSTATUS")) <= 14 Then
        PanAutorizacao.Top = Int(TelaPendencias.Height - PanAutorizacao.Height) / 2
        PanAutorizacao.Left = Int(TelaPendencias.Width - PanAutorizacao.Width) / 2
        PanAutorizacao.Caption = "  Avaliação do Pedido Nº " & CStr(DatPedidos.Recordset.Fields("pedi_cd_Pedido"))
        
        Chave = DatPedidos.Recordset.Fields("pedi_cd_Pedido")
        
        subDesabilitaBotoesPedido
        
        ChkAutorizado.Value = 0
        ChkNaoAutorizado.Value = 0
        XFT_STATUS = FunNulo(DatPedidos.Recordset.Fields("pedi_tx_Status"))
        If XFT_STATUS = "S14" Then   'Pedido Autorizada
            ChkAutorizado.Value = 1
        ElseIf XFT_STATUS = "S12" Then   'Pedido NÃO Autorizada
            ChkNaoAutorizado.Value = 1
        End If
        TxtAutorizador.Text = XGT_USUARIO
        TxtDtAutorizacao.Text = Format(Now, "dd/mm/yyyy")
        TxtJustificativaNAprov.Text = FunNulo(DatPedidos.Recordset.Fields("pedi_me_DescNAprov"))
        PanAutorizacao.Visible = True
    Else
        MsgBox "Este Pedido não esta na fase de Avaliação. Observe o status", vbCritical + vbOKOnly, "ATENÇÃO"
    End If
End Sub

Private Sub CmdAvaliaSolicitacao_Click()
    If func_cd_operador <> DatSolicitacoes.Recordset.Fields("func_cd_Solicitante") Then
        If Not (FunVerifica_Permissao("FrmSolicitacoes", 4)) Then 'And XGL_CODPCR = DatSolicitacoes.Recordset.Fields("cere_cd_pcr")) Then
            MsgBox "Esta solicitação só pode ser alterada pelo Solicitante original ou pessoa do Centro de Custo habilitada para Aprovação.", vbCritical + vbOKOnly, "ATENÇÃO"
            Exit Sub
        End If
    End If
    
    Chave = DatSolicitacoes.Recordset.Fields("soli_cd_codigo")
    If DatSolicitacoes.Recordset.Fields("CODSTATUS") > 3 Then
        MsgBox "Esta solicitação já foi aprovada e está sendo cotada através de um Pedido de Cotação, logo não poderá ser alterada.", vbCritical + vbOKOnly, "ATENÇÃO"
        XInserir = "C"
    Else
        XInserir = "A"
    End If
    FrmSolicitacoes.Show 1
    
    subrecarregadadosNV DatSolicitacoes, "", "soli_cd_Codigo", "", "SELECT * FROM ConsCOMsolicitacoes WHERE empr_cd_Empresa = " & CStr(PCodEmpresa) & " AND soli_tx_Status = 'S01'"
    If Not (DatItens.Recordset Is Nothing) Then
        subrecarregadadosNV DatItens, "", "mate_tx_NomeBase, cere_tx_Descricao", "", "SELECT * FROM ConsCOMitensPedidos  WHERE pedi_cd_pedido is null AND STATUS > 2 AND empr_cd_Empresa = " & CStr(PCodEmpresa)
    End If
    
    TelaPendencias.GrdSolicitacoes.SetFocus
End Sub

Private Sub CmdCotacoes_Click()
    If CLng(DatPedidos.Recordset.Fields("CODSTATUS")) >= 5 And CLng(DatPedidos.Recordset.Fields("CODSTATUS")) <= 8 Then
        Chave = DatPedidos.Recordset.Fields("pedi_cd_Pedido")
        XInserir = "F"
        FrmPedidos.Show 1
        subrecarregadadosNV DatPedidos, "", "pedi_cd_Pedido", "", "SELECT * FROM ConsCOMpedidos WHERE empr_cd_Empresa = " & CStr(PCodEmpresa) & " AND CODSTATUS < 15"
        
        TelaPendencias.GrdPedidos.SetFocus
    Else
        MsgBox "Este Pedido não esta na fase de Cadastramento de Cotações. Observe o status", vbCritical + vbOKOnly, "ATENÇÃO"
    End If
End Sub

Private Sub CmdDesisteAprovacao_Click()
    GrdPedidos.SetFocus
    PanAutorizacao.Visible = False
    subHabilitaBotoesPedido
End Sub

Private Sub CmdElaborarPedido_Click()
    Chave = -1
    XInserir = "I"
    FrmPedidos.Show 1
    If Chave <> -1 Then
        subrecarregadadosNV DatItens, "", "mate_tx_NomeBase, cere_tx_Descricao", "", "SELECT * FROM ConsCOMitensPedidos  WHERE pedi_cd_pedido is null AND STATUS > 2 AND empr_cd_Empresa = " & CStr(PCodEmpresa)
        If Not (DatPedidos.Recordset Is Nothing) Then
            subrecarregadadosNV DatPedidos, "", "pedi_cd_Pedido", "", "SELECT * FROM ConsCOMpedidos WHERE empr_cd_Empresa = " & CStr(PCodEmpresa) & " AND CODSTATUS < 15"
        End If
    End If
    TelaPendencias.GrdItens.SetFocus
End Sub

Private Sub CmdEmitirAF_Click()
    Chave = -1
    XInserir = "I"
    FrmAF.Show 1
    If Chave <> -1 Then
        subrecarregadadosNV DatPedidos, "", "pedi_cd_Pedido", "", "SELECT * FROM ConsCOMpedidos WHERE empr_cd_Empresa = " & CStr(PCodEmpresa) & " AND CODSTATUS < 15"
        If Not (DatAF.Recordset Is Nothing) Then
            subrecarregadadosNV DatAF, "", "aufo_cd_Codigo", "", "SELECT * FROM ConsCOMafs WHERE empr_cd_Empresa = " & CStr(PCodEmpresa) & " AND aufo_dt_fechamento is null"
        End If
    End If
    TelaPendencias.GrdPedidos.SetFocus
End Sub

Private Sub CmdEmitirPC_Click()
'    If CLng(GrdPedidos.Columns("CODSTATUS")) >= 5 And CLng(GrdPedidos.Columns("CODSTATUS")) <= 8 Then
    If CLng(DatPedidos.Recordset("CODSTATUS")) >= 5 And CLng(DatPedidos.Recordset("CODSTATUS")) <= 8 Then
        'Rotina igual a CmdCarta de FrmPedidos
        subrecarregadadosNV DatPedidos, "", "pedi_cd_Pedido", "", "SELECT * FROM ConsCOMpedidos WHERE empr_cd_Empresa = " & CStr(PCodEmpresa) & " AND CODSTATUS < 15"
        TelaPendencias.GrdPedidos.SetFocus
    Else
        MsgBox "Este Pedido não esta na fase de Cadastramento de Cotações. Observe o status", vbCritical + vbOKOnly, "ATENÇÃO"
    End If
End Sub


Private Sub CmdGravaAprovacao_Click()
    Dim XLT_SQL As String
    Dim XLT_STATUS As String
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
    
    subrecarregadadosNV DatPedidos, "", "pedi_cd_Pedido", "", "SELECT * FROM ConsCOMpedidos WHERE empr_cd_Empresa = " & CStr(PCodEmpresa) & " AND CODSTATUS < 15"
    If Not (DatPedidos.Recordset Is Nothing) Then
        subrecarregadadosNV DatAF, "", "aufo_cd_Codigo", "", "SELECT * FROM ConsCOMafs WHERE empr_cd_Empresa = " & CStr(PCodEmpresa) & " AND aufo_dt_fechamento is null"
    End If
    
    Call CmdDesisteAprovacao_Click
    
    If XGB_EMAIL Then
        Call TelaPedidos.subEnviarEmailAprovacaoCompra
    End If
    
'    XLT_STATUS = "S10"
'    If ChkAutorizado.Value = 1 Then
'        XLT_STATUS = "S14"
'    ElseIf ChkNaoAutorizado.Value = 1 Then
'        XLT_STATUS = "S12"
'    End If
'    XLT_DATA = ""
'    If TxtDtAutorizacao.Text <> "" Then
'        XLT_DATA = "pedi_dt_Autorizacao = '" & FunNuloData(TxtDtAutorizacao.Text, NomeSgbd) & "',"
'    End If
'
'    XLT_SQL = "UPDATE Pedidos SET " & _
'                   "pedi_tx_Status = '" & XLT_STATUS & "'," & _
'                   "func_cd_Autorizador = " & CStr(func_cd_operador) & "," & _
'                   XLT_DATA & _
'                   "pedi_me_DescNAprov = '" & FunNulo(TxtJustificativaNAprov.Text) & "' " & _
'              "WHERE pedi_cd_Pedido = " & CStr(Chave)
'
'    Conexao.Execute XLT_SQL
'
'    'Atualiza Status dos Itens das Solicitações
'    XLT_SQL = "UPDATE ItensSolicitacoes SET itso_tx_Status = '" & XLT_STATUS & "' WHERE pedi_cd_Pedido = " & CStr(Chave)
'    Conexao.Execute XLT_SQL
'
'    'Atualiza Status da Solicitação
'    XLT_SQL = "SELECT * FROM ItensSolicitacoes WHERE pedi_cd_Pedido = " & CStr(Chave)
'    SubQOpenRecordset XLO_CHECK, XLT_SQL, Estatico
'    Do While Not XLO_CHECK.EOF
'        XLT_SQL = "UPDATE Solicitacoes SET soli_tx_Status = '" & XLT_STATUS & "' WHERE CAST(right(soli_tx_Status,2) AS int) < 12 AND soli_cd_Codigo = " & XLO_CHECK!soli_cd_Codigo
'        Conexao.Execute XLT_SQL
'        XLO_CHECK.MoveNext
'    Loop
'    XLO_CHECK.Close
'
'    subrecarregadadosNV DatPedidos, "", "pedi_cd_Pedido", "", "SELECT * FROM ConsCOMpedidos WHERE empr_cd_Empresa = " & CStr(PCodEmpresa) & " AND CODSTATUS < 15"
'    If Not (DatPedidos.Recordset Is Nothing) Then
'        subrecarregadadosNV DatAF, "", "aufo_cd_Codigo", "", "SELECT * FROM ConsCOMafs WHERE empr_cd_Empresa = " & CStr(PCodEmpresa) & " AND aufo_dt_fechamento is null"
'    End If
'
'    Call CmdDesisteAprovacao_Click
End Sub

Private Sub CmdRecebimento_Click()
    Chave = DatAF.Recordset.Fields("aufo_cd_Codigo")
    TelaRecebimentoAF.Show 1
    subrecarregadadosNV DatAF, "", "aufo_cd_Codigo", "", "SELECT * FROM ConsCOMafs WHERE empr_cd_Empresa = " & CStr(PCodEmpresa) & " AND aufo_dt_fechamento is null"
    GrdAF.SetFocus
End Sub

Private Sub CmdSair_Click()
    Unload Me
End Sub

Private Sub CmdVencedores_Click()
    If CLng(DatPedidos.Recordset.Fields("CODSTATUS")) >= 8 And CLng(DatPedidos.Recordset.Fields("CODSTATUS")) <= 10 Then
        Chave = DatPedidos.Recordset.Fields("pedi_cd_Pedido")
        TelaVencedores.LblComprador.Caption = "Comprador: " & DatPedidos.Recordset.Fields("Comprador")
        TelaVencedores.Show 1
        subrecarregadadosNV DatPedidos, "", "pedi_cd_Pedido", "", "SELECT * FROM ConsCOMpedidos WHERE empr_cd_Empresa = " & CStr(PCodEmpresa) & " AND CODSTATUS < 15"
        
        TelaPendencias.GrdPedidos.SetFocus
    Else
        MsgBox "Este Pedido não esta na fase de Definição de Vencedores. Observe o status", vbCritical + vbOKOnly, "ATENÇÃO"
    End If
End Sub

'quando ativa o formulario
Private Sub Form_Activate()
    Set Formulario = TelaPendencias
    If Not PrimeiraVez Then
        subTelaValoresGlobais "P"
    End If
    PrimeiraVez = False
End Sub
'quando carrega o formulario
Private Sub Form_Load()
    Dim XLB_HABILITAR As Boolean
    
    Set Formulario = TelaPendencias
    subManutencaoJanelasAtivas "I", "TelaPendencias"
    
    'Ajustar a Tela à resolução do monitor
    Me.Top = 0 'Int(Resolucaoy - TelaPendencias.Height) / 2
    Me.Left = 0 'Int(ResolucaoX - TelaPendencias.Width) / 2
    Me.Width = MdiPrincipal.ScaleWidth
    Me.Height = MdiPrincipal.ScaleHeight
    SubPosicionarControles
    
    'Orelha de Solicitações
    If Not FunVerifica_Permissao("FrmSolicitacoes", 4) Then
        TabPendencias.TabEnabled(0) = False
    Else
        subCarregaDadosNV DatSolicitacoes, "", "soli_cd_Codigo", "", "SELECT * FROM ConsCOMsolicitacoes WHERE empr_cd_Empresa = " & CStr(PCodEmpresa) & " AND soli_tx_Status = 'S01'"
    End If
    
    'Orelha de Itens das Solicitações
    If Not FunVerifica_Permissao("FrmPedidos", 1) Then
        TabPendencias.TabEnabled(1) = False
    Else
        subCarregaDadosNV DatItens, "", "mate_tx_NomeBase, cere_tx_Descricao", "", "SELECT * FROM ConsCOMitensPedidos  WHERE pedi_cd_pedido is null AND STATUS > 2 AND empr_cd_Empresa = " & CStr(PCodEmpresa)
    End If
    
    'Orelha de Pedidos
    XLB_HABILITAR = False
    If Not FunVerifica_Permissao("FrmPedidos", 2) Then
        CmdEmitirPC.Enabled = False
        CmdCotacoes.Enabled = False
    Else
        XLB_HABILITAR = True
    End If
    If Not FunVerifica_Permissao("FrmPedidos", 3) Then
        CmdVencedores.Enabled = False
    Else
        XLB_HABILITAR = True
    End If
    If Not FunVerifica_Permissao("FrmPedidos", 4) Then
        CmdAvaliaPedido.Enabled = False
    Else
        XLB_HABILITAR = True
    End If
    If Not FunVerifica_Permissao("FrmAF", 1) Then
        CmdEmitirAF.Enabled = False
    Else
        XLB_HABILITAR = True
    End If
    
    If XLB_HABILITAR Then
        subCarregaDadosNV DatPedidos, "", "pedi_cd_Pedido", "", "SELECT * FROM ConsCOMpedidos WHERE empr_cd_Empresa = " & CStr(PCodEmpresa) & " AND CODSTATUS < 15"
    Else
        TabPendencias.TabEnabled(2) = False
    End If
    
    'Orelha de AFs
    If Not FunVerifica_Permissao("TelaAF", 2) Then
        TabPendencias.TabEnabled(3) = False
    Else
        subCarregaDadosNV DatAF, "", "aufo_cd_Codigo", "", "SELECT * FROM ConsCOMafs WHERE empr_cd_Empresa = " & CStr(PCodEmpresa) & " AND aufo_dt_fechamento is null"
    End If
    
    subHabilitaBotoes
    subTelaValoresGlobais "G"
End Sub
Private Sub SubPosicionarControles()
  Dim XLI_DIFALT As Integer, XLI_DIFLARG As Integer
  
  XLI_DIFALT = Me.Height - 5730
  XLI_DIFLARG = Me.Width - 9405

  TabPendencias.Width = Me.ScaleWidth
  TabPendencias.Height = Me.ScaleHeight
  
  CmdSair.Left = CmdSair.Left + XLI_DIFLARG
  CmdSair.Top = CmdSair.Top + XLI_DIFALT
  CmdAvaliaSolicitacao.Left = CmdAvaliaSolicitacao.Left + XLI_DIFLARG
  CmdAvaliaSolicitacao.Top = CmdSair.Top
  CmdElaborarPedido.Left = CmdElaborarPedido.Left + XLI_DIFLARG
  CmdElaborarPedido.Top = CmdSair.Top
  CmdEmitirPC.Left = CmdEmitirPC.Left + XLI_DIFLARG
  CmdEmitirPC.Top = CmdSair.Top
  CmdCotacoes.Left = CmdCotacoes.Left + XLI_DIFLARG
  CmdCotacoes.Top = CmdSair.Top
  CmdVencedores.Left = CmdVencedores.Left + XLI_DIFLARG
  CmdVencedores.Top = CmdSair.Top
  CmdAvaliaPedido.Left = CmdAvaliaPedido.Left + XLI_DIFLARG
  CmdAvaliaPedido.Top = CmdSair.Top
  CmdEmitirAF.Left = CmdEmitirAF.Left + XLI_DIFLARG
  CmdEmitirAF.Top = CmdSair.Top
  CmdRecebimento.Left = CmdRecebimento.Left + XLI_DIFLARG
  CmdRecebimento.Top = CmdSair.Top
  
  GrdSolicitacoes.Width = GrdSolicitacoes.Width + XLI_DIFLARG
  GrdSolicitacoes.Height = GrdSolicitacoes.Height + XLI_DIFALT
  GrdItens.Width = GrdItens.Width + XLI_DIFLARG
  GrdItens.Height = GrdItens.Height + XLI_DIFALT
  GrdPedidos.Width = GrdPedidos.Width + XLI_DIFLARG
  GrdPedidos.Height = GrdPedidos.Height + XLI_DIFALT
  GrdAF.Width = GrdAF.Width + XLI_DIFLARG
  GrdAF.Height = GrdAF.Height + XLI_DIFALT
End Sub

Private Sub subHabilitaBotoesPedido()
    CmdEmitirPC.Enabled = True
    CmdCotacoes.Enabled = True
    CmdVencedores.Enabled = True
    CmdAvaliaPedido.Enabled = True
    CmdEmitirAF.Enabled = True
    
    CmdSair.Enabled = True
End Sub
Private Sub subDesabilitaBotoesPedido()
    CmdEmitirPC.Enabled = False
    CmdCotacoes.Enabled = False
    CmdVencedores.Enabled = False
    CmdAvaliaPedido.Enabled = False
    CmdEmitirAF.Enabled = False
    
    CmdSair.Enabled = False
End Sub

Private Sub subHabilitaBotoes()
    If Not (DatSolicitacoes.Recordset Is Nothing) Then
        If Not FunTabelaVazia(DatSolicitacoes) Then
            CmdAvaliaSolicitacao.Enabled = True
        Else
            CmdAvaliaSolicitacao.Enabled = False
        End If
    End If
    
    If Not (DatItens.Recordset Is Nothing) Then
        If Not FunTabelaVazia(DatItens) Then
            CmdElaborarPedido.Enabled = True
        Else
            CmdElaborarPedido.Enabled = False
        End If
    End If
    
    If Not (DatPedidos.Recordset Is Nothing) Then
        If Not FunTabelaVazia(DatPedidos) Then
            CmdEmitirPC.Enabled = True
            CmdCotacoes.Enabled = True
            CmdVencedores.Enabled = True
            CmdAvaliaPedido.Enabled = True
            CmdEmitirAF.Enabled = True
        Else
            CmdEmitirPC.Enabled = False
            CmdCotacoes.Enabled = False
            CmdVencedores.Enabled = False
            CmdAvaliaPedido.Enabled = False
            CmdEmitirAF.Enabled = False
        End If
    End If
    
    If Not (DatAF.Recordset Is Nothing) Then
        If Not FunTabelaVazia(DatAF) Then
            If XGB_PQUALIEST = False Then
                CmdRecebimento.Enabled = True
            End If
        Else
            CmdRecebimento.Enabled = False
        End If
    End If
    
    CmdSair.Enabled = True
End Sub

'quando descarrega o formulario
Private Sub Form_Unload(Cancel As Integer)
    subManutencaoJanelasAtivas "R", "TelaPendencias"
End Sub

Private Sub GrdPedidos_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    If Not DatPedidos.Recordset.EOF Then
        If (CLng(DatPedidos.Recordset.Fields("CODSTATUS")) >= 5 And CLng(DatPedidos.Recordset.Fields("CODSTATUS")) <= 8) Then
            CmdEmitirPC.Enabled = True
            CmdCotacoes.Enabled = True
        Else
            CmdEmitirPC.Enabled = False
            CmdCotacoes.Enabled = False
        End If
        If CLng(DatPedidos.Recordset.Fields("CODSTATUS")) >= 8 And CLng(DatPedidos.Recordset.Fields("CODSTATUS")) <= 10 Then
            CmdVencedores.Enabled = True
        Else
            CmdVencedores.Enabled = False
        End If
        If CLng(DatPedidos.Recordset.Fields("CODSTATUS")) >= 10 And CLng(DatPedidos.Recordset.Fields("CODSTATUS")) <= 14 Then
            CmdAvaliaPedido.Enabled = True
        Else
            CmdAvaliaPedido.Enabled = False
        End If
    End If
End Sub



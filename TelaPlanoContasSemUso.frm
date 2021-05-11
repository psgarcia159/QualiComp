VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "Threed32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Begin VB.Form TelaPlanoContas 
   Caption         =   "Plano de Contas"
   ClientHeight    =   4545
   ClientLeft      =   1800
   ClientTop       =   2370
   ClientWidth     =   8880
   Icon            =   "TelaPlanoContas.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   4545
   ScaleWidth      =   8880
   WindowState     =   2  'Maximized
   Begin Threed.SSPanel PanTipo 
      Height          =   3630
      Left            =   1080
      TabIndex        =   7
      Top             =   480
      Visible         =   0   'False
      Width           =   6960
      _Version        =   65536
      _ExtentX        =   12277
      _ExtentY        =   6403
      _StockProps     =   15
      Caption         =   " Cadastro de Plano de Contas"
      ForeColor       =   16711680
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
      BorderWidth     =   1
      BevelInner      =   1
      Alignment       =   0
      Begin VB.Frame Frame1 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Natureza Contábil:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   630
         Left            =   180
         TabIndex        =   29
         Top             =   1800
         Width           =   6585
         Begin VB.OptionButton OptNatuCont 
            BackColor       =   &H00E0E0E0&
            Caption         =   "&1 - Ativo"
            ForeColor       =   &H00800000&
            Height          =   255
            Index           =   0
            Left            =   375
            TabIndex        =   33
            Top             =   240
            Value           =   -1  'True
            Width           =   1080
         End
         Begin VB.OptionButton OptNatuCont 
            BackColor       =   &H00E0E0E0&
            Caption         =   "&2 - Passivo"
            ForeColor       =   &H00800000&
            Height          =   255
            Index           =   1
            Left            =   1995
            TabIndex        =   32
            Top             =   240
            Width           =   1200
         End
         Begin VB.OptionButton OptNatuCont 
            BackColor       =   &H00E0E0E0&
            Caption         =   "&3 - Receita"
            ForeColor       =   &H00800000&
            Height          =   255
            Index           =   2
            Left            =   3600
            TabIndex        =   31
            Top             =   240
            Width           =   1320
         End
         Begin VB.OptionButton OptNatuCont 
            BackColor       =   &H00E0E0E0&
            Caption         =   "&4 - Despesa"
            ForeColor       =   &H00800000&
            Height          =   255
            Index           =   3
            Left            =   5220
            TabIndex        =   30
            Top             =   240
            Width           =   1170
         End
      End
      Begin VB.CommandButton CmdConfirmar 
         Caption         =   "&Confirmar"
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
         Left            =   4200
         TabIndex        =   28
         Top             =   3180
         Width           =   1215
      End
      Begin VB.Frame FraTipo 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Tipo:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   555
         Left            =   3900
         TabIndex        =   26
         Top             =   300
         Width           =   2865
         Begin VB.OptionButton OptAnalitico 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Analítico"
            ForeColor       =   &H00800000&
            Height          =   255
            Left            =   480
            TabIndex        =   9
            Top             =   240
            Value           =   -1  'True
            Width           =   990
         End
         Begin VB.OptionButton OptSintetico 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Sintético"
            ForeColor       =   &H00800000&
            Height          =   255
            Left            =   1560
            TabIndex        =   10
            Top             =   240
            Width           =   1005
         End
      End
      Begin VB.TextBox TxtCodReduzido 
         Height          =   315
         Left            =   1935
         MaxLength       =   7
         TabIndex        =   8
         Top             =   555
         Width           =   1560
      End
      Begin VB.Frame FraNatureza 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Aplicação Financeira:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   630
         Left            =   180
         TabIndex        =   25
         Top             =   2460
         Width           =   6585
         Begin VB.OptionButton OptNenhuma 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Nenhuma"
            ForeColor       =   &H00800000&
            Height          =   255
            Left            =   5220
            TabIndex        =   16
            Top             =   240
            Width           =   1170
         End
         Begin VB.OptionButton OptDespesa 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Despesa"
            ForeColor       =   &H00800000&
            Height          =   255
            Left            =   3600
            TabIndex        =   15
            Top             =   240
            Width           =   1620
         End
         Begin VB.OptionButton OptReceita 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Receita"
            ForeColor       =   &H00800000&
            Height          =   255
            Left            =   1995
            TabIndex        =   14
            Top             =   240
            Width           =   1620
         End
         Begin VB.OptionButton OptGenerico 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Genérico"
            ForeColor       =   &H00800000&
            Height          =   255
            Left            =   375
            TabIndex        =   13
            Top             =   240
            Value           =   -1  'True
            Width           =   1620
         End
      End
      Begin VB.TextBox TxtDescricao 
         Height          =   315
         Left            =   1935
         MaxLength       =   50
         TabIndex        =   12
         Top             =   1380
         Width           =   4860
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
         Height          =   315
         Left            =   5580
         TabIndex        =   17
         Top             =   3180
         Width           =   1215
      End
      Begin MSMask.MaskEdBox MskPlanoC 
         Height          =   315
         Left            =   1935
         TabIndex        =   11
         Top             =   960
         Width           =   2955
         _ExtentX        =   5212
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   8
         Mask            =   "99.99.99"
         PromptChar      =   " "
      End
      Begin VB.Label LblCodReduzido 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Código Reduzido:"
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
         Left            =   360
         TabIndex        =   24
         Top             =   660
         Width           =   1515
      End
      Begin VB.Label LblExemplo 
         BackColor       =   &H00E0E0E0&
         Caption         =   "(Ex.: 01.02.023)"
         ForeColor       =   &H000000C0&
         Height          =   225
         Left            =   4920
         TabIndex        =   21
         Top             =   1020
         Width           =   1890
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Descrição:"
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
         Left            =   660
         TabIndex        =   20
         Top             =   1500
         Width           =   1215
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Código Estrutural:"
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
         Left            =   315
         TabIndex        =   19
         Top             =   1080
         Width           =   1560
      End
   End
   Begin TrueOleDBGrid70.TDBGrid TDBGrid1 
      Bindings        =   "TelaPlanoContas.frx":08CA
      Height          =   3690
      Left            =   60
      TabIndex        =   27
      Top             =   15
      Width           =   8790
      _ExtentX        =   15505
      _ExtentY        =   6509
      _LayoutType     =   4
      _RowHeight      =   25
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Código Estrutural"
      Columns(0).DataField=   "plco_cd_estruturado"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Descrição"
      Columns(1).DataField=   "plco_tx_desccontabil"
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Código Reduzido"
      Columns(2).DataField=   "plco_cd_codReduzido"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   16
      Columns(3)._MaxComboItems=   5
      Columns(3).ValueItems(0)._DefaultItem=   0
      Columns(3).ValueItems(0).Value=   "S"
      Columns(3).ValueItems(0).Value.vt=   8
      Columns(3).ValueItems(0).DisplayValue=   "Sintético"
      Columns(3).ValueItems(0).DisplayValue.vt=   8
      Columns(3).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(3).ValueItems(1)._DefaultItem=   0
      Columns(3).ValueItems(1).Value=   "A"
      Columns(3).ValueItems(1).Value.vt=   8
      Columns(3).ValueItems(1).DisplayValue=   "Analítico"
      Columns(3).ValueItems(1).DisplayValue.vt=   8
      Columns(3).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(3).ValueItems.Count=   2
      Columns(3).Caption=   "Tipo"
      Columns(3).DataField=   "plco_tx_tipo"
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "Natureza Contábil"
      Columns(4).DataField=   "natu_tx_nome"
      Columns(4).DataWidth=   10
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   16
      Columns(5)._MaxComboItems=   5
      Columns(5).ValueItems(0)._DefaultItem=   0
      Columns(5).ValueItems(0).Value=   "N"
      Columns(5).ValueItems(0).Value.vt=   8
      Columns(5).ValueItems(0).DisplayValue=   "Nenhuma"
      Columns(5).ValueItems(0).DisplayValue.vt=   8
      Columns(5).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(5).ValueItems(1)._DefaultItem=   0
      Columns(5).ValueItems(1).Value=   "G"
      Columns(5).ValueItems(1).Value.vt=   8
      Columns(5).ValueItems(1).DisplayValue=   "Genérica"
      Columns(5).ValueItems(1).DisplayValue.vt=   8
      Columns(5).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(5).ValueItems(2)._DefaultItem=   0
      Columns(5).ValueItems(2).Value=   "R"
      Columns(5).ValueItems(2).Value.vt=   8
      Columns(5).ValueItems(2).DisplayValue=   "Receita"
      Columns(5).ValueItems(2).DisplayValue.vt=   8
      Columns(5).ValueItems(2)._PropDict=   "_DefaultItem,517,2"
      Columns(5).ValueItems(3)._DefaultItem=   0
      Columns(5).ValueItems(3).Value=   "D"
      Columns(5).ValueItems(3).Value.vt=   8
      Columns(5).ValueItems(3).DisplayValue=   "Despesa"
      Columns(5).ValueItems(3).DisplayValue.vt=   8
      Columns(5).ValueItems(3)._PropDict=   "_DefaultItem,517,2"
      Columns(5).ValueItems.Count=   4
      Columns(5).Caption=   "Natureza"
      Columns(5).DataField=   "plco_tx_recdesp"
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   0
      Columns(6)._MaxComboItems=   5
      Columns(6).Caption=   "Codigo"
      Columns(6).DataField=   "plco_cd_conta"
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   7
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   3
      Splits(0).RecordSelectorWidth=   503
      Splits(0)._SavedRecordSelectors=   0   'False
      Splits(0).AllowColMove=   -1  'True
      Splits(0).DividerColor=   12632256
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=7"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=2328"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2249"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=528"
      Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
      Splits(0)._ColumnProps(7)=   "Column(0).AllowFocus=0"
      Splits(0)._ColumnProps(8)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(9)=   "Column(1).Width=7990"
      Splits(0)._ColumnProps(10)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(11)=   "Column(1)._WidthInPix=7911"
      Splits(0)._ColumnProps(12)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(13)=   "Column(1)._ColStyle=528"
      Splits(0)._ColumnProps(14)=   "Column(1).WrapText=1"
      Splits(0)._ColumnProps(15)=   "Column(1).AllowFocus=0"
      Splits(0)._ColumnProps(16)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(17)=   "Column(1)._MinWidth=107932928"
      Splits(0)._ColumnProps(18)=   "Column(2).Width=1879"
      Splits(0)._ColumnProps(19)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(20)=   "Column(2)._WidthInPix=1799"
      Splits(0)._ColumnProps(21)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(22)=   "Column(2)._ColStyle=528"
      Splits(0)._ColumnProps(23)=   "Column(2).WrapText=1"
      Splits(0)._ColumnProps(24)=   "Column(2).AllowFocus=0"
      Splits(0)._ColumnProps(25)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(26)=   "Column(3).Width=2699"
      Splits(0)._ColumnProps(27)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(28)=   "Column(3)._WidthInPix=2619"
      Splits(0)._ColumnProps(29)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(30)=   "Column(3)._ColStyle=528"
      Splits(0)._ColumnProps(31)=   "Column(3).WrapText=1"
      Splits(0)._ColumnProps(32)=   "Column(3).AllowFocus=0"
      Splits(0)._ColumnProps(33)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(34)=   "Column(3)._MinWidth=6648437"
      Splits(0)._ColumnProps(35)=   "Column(4).Width=2249"
      Splits(0)._ColumnProps(36)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(37)=   "Column(4)._WidthInPix=2170"
      Splits(0)._ColumnProps(38)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(39)=   "Column(4)._ColStyle=532"
      Splits(0)._ColumnProps(40)=   "Column(4).WrapText=1"
      Splits(0)._ColumnProps(41)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(42)=   "Column(5).Width=2011"
      Splits(0)._ColumnProps(43)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(44)=   "Column(5)._WidthInPix=1931"
      Splits(0)._ColumnProps(45)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(46)=   "Column(5)._ColStyle=528"
      Splits(0)._ColumnProps(47)=   "Column(5).WrapText=1"
      Splits(0)._ColumnProps(48)=   "Column(5).AllowFocus=0"
      Splits(0)._ColumnProps(49)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(50)=   "Column(6).Width=2725"
      Splits(0)._ColumnProps(51)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(52)=   "Column(6)._WidthInPix=2646"
      Splits(0)._ColumnProps(53)=   "Column(6)._EditAlways=0"
      Splits(0)._ColumnProps(54)=   "Column(6)._ColStyle=20"
      Splits(0)._ColumnProps(55)=   "Column(6).Visible=0"
      Splits(0)._ColumnProps(56)=   "Column(6).WrapText=1"
      Splits(0)._ColumnProps(57)=   "Column(6).Order=7"
      Splits.Count    =   1
      PrintInfos(0)._StateFlags=   0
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
      _StyleDefs(20)  =   "Splits(0).Style:id=13,.parent=1,.valignment=2,.wraptext=-1"
      _StyleDefs(21)  =   "Splits(0).CaptionStyle:id=22,.parent=4"
      _StyleDefs(22)  =   "Splits(0).HeadingStyle:id=14,.parent=2"
      _StyleDefs(23)  =   "Splits(0).FooterStyle:id=15,.parent=3"
      _StyleDefs(24)  =   "Splits(0).InactiveStyle:id=16,.parent=5"
      _StyleDefs(25)  =   "Splits(0).SelectedStyle:id=18,.parent=6"
      _StyleDefs(26)  =   "Splits(0).EditorStyle:id=17,.parent=7"
      _StyleDefs(27)  =   "Splits(0).HighlightRowStyle:id=19,.parent=8"
      _StyleDefs(28)  =   "Splits(0).EvenRowStyle:id=20,.parent=9"
      _StyleDefs(29)  =   "Splits(0).OddRowStyle:id=21,.parent=10"
      _StyleDefs(30)  =   "Splits(0).RecordSelectorStyle:id=23,.parent=11"
      _StyleDefs(31)  =   "Splits(0).FilterBarStyle:id=24,.parent=12"
      _StyleDefs(32)  =   "Splits(0).Columns(0).Style:id=28,.parent=13,.alignment=0,.valignment=2"
      _StyleDefs(33)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=14,.alignment=2"
      _StyleDefs(34)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=15"
      _StyleDefs(35)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=17"
      _StyleDefs(36)  =   "Splits(0).Columns(1).Style:id=32,.parent=13,.alignment=0,.valignment=2"
      _StyleDefs(37)  =   ":id=32,.wraptext=-1"
      _StyleDefs(38)  =   "Splits(0).Columns(1).HeadingStyle:id=29,.parent=14,.alignment=2"
      _StyleDefs(39)  =   "Splits(0).Columns(1).FooterStyle:id=30,.parent=15"
      _StyleDefs(40)  =   "Splits(0).Columns(1).EditorStyle:id=31,.parent=17"
      _StyleDefs(41)  =   "Splits(0).Columns(2).Style:id=46,.parent=13,.alignment=0"
      _StyleDefs(42)  =   "Splits(0).Columns(2).HeadingStyle:id=43,.parent=14,.alignment=2"
      _StyleDefs(43)  =   "Splits(0).Columns(2).FooterStyle:id=44,.parent=15"
      _StyleDefs(44)  =   "Splits(0).Columns(2).EditorStyle:id=45,.parent=17"
      _StyleDefs(45)  =   "Splits(0).Columns(3).Style:id=50,.parent=13,.alignment=0"
      _StyleDefs(46)  =   "Splits(0).Columns(3).HeadingStyle:id=47,.parent=14,.alignment=2"
      _StyleDefs(47)  =   "Splits(0).Columns(3).FooterStyle:id=48,.parent=15"
      _StyleDefs(48)  =   "Splits(0).Columns(3).EditorStyle:id=49,.parent=17"
      _StyleDefs(49)  =   "Splits(0).Columns(4).Style:id=58,.parent=13"
      _StyleDefs(50)  =   "Splits(0).Columns(4).HeadingStyle:id=55,.parent=14,.alignment=2"
      _StyleDefs(51)  =   "Splits(0).Columns(4).FooterStyle:id=56,.parent=15"
      _StyleDefs(52)  =   "Splits(0).Columns(4).EditorStyle:id=57,.parent=17"
      _StyleDefs(53)  =   "Splits(0).Columns(5).Style:id=54,.parent=13,.alignment=0"
      _StyleDefs(54)  =   "Splits(0).Columns(5).HeadingStyle:id=51,.parent=14,.alignment=2"
      _StyleDefs(55)  =   "Splits(0).Columns(5).FooterStyle:id=52,.parent=15"
      _StyleDefs(56)  =   "Splits(0).Columns(5).EditorStyle:id=53,.parent=17"
      _StyleDefs(57)  =   "Splits(0).Columns(6).Style:id=62,.parent=13"
      _StyleDefs(58)  =   "Splits(0).Columns(6).HeadingStyle:id=59,.parent=14"
      _StyleDefs(59)  =   "Splits(0).Columns(6).FooterStyle:id=60,.parent=15"
      _StyleDefs(60)  =   "Splits(0).Columns(6).EditorStyle:id=61,.parent=17"
      _StyleDefs(61)  =   "Named:id=33:Normal"
      _StyleDefs(62)  =   ":id=33,.parent=0"
      _StyleDefs(63)  =   "Named:id=34:Heading"
      _StyleDefs(64)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(65)  =   ":id=34,.wraptext=-1"
      _StyleDefs(66)  =   "Named:id=35:Footing"
      _StyleDefs(67)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(68)  =   "Named:id=36:Selected"
      _StyleDefs(69)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(70)  =   "Named:id=37:Caption"
      _StyleDefs(71)  =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(72)  =   "Named:id=38:HighlightRow"
      _StyleDefs(73)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(74)  =   "Named:id=39:EvenRow"
      _StyleDefs(75)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(76)  =   "Named:id=40:OddRow"
      _StyleDefs(77)  =   ":id=40,.parent=33"
      _StyleDefs(78)  =   "Named:id=41:RecordSelector"
      _StyleDefs(79)  =   ":id=41,.parent=34"
      _StyleDefs(80)  =   "Named:id=42:FilterBar"
      _StyleDefs(81)  =   ":id=42,.parent=33"
   End
   Begin MSDataListLib.DataCombo cboLocalizar 
      Bindings        =   "TelaPlanoContas.frx":08DF
      Height          =   315
      Left            =   2925
      TabIndex        =   23
      Top             =   3765
      Width           =   5160
      _ExtentX        =   9102
      _ExtentY        =   556
      _Version        =   393216
      Style           =   2
      ListField       =   "plco_cd_estruturado"
      BoundColumn     =   "plco_cd_conta"
      Text            =   ""
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   375
      Left            =   45
      Top             =   4395
      Visible         =   0   'False
      Width           =   1815
      _ExtentX        =   3201
      _ExtentY        =   661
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
      Left            =   150
      TabIndex        =   18
      Top             =   4140
      Width           =   8760
      _Version        =   65536
      _ExtentX        =   15452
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
         Left            =   7590
         TabIndex        =   6
         Top             =   15
         Width           =   1020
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
         Left            =   6345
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
         Left            =   135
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
   Begin VB.Label lblLocalizar 
      Alignment       =   1  'Right Justify
      Caption         =   "Localizar Código Estrutural:"
      ForeColor       =   &H00800000&
      Height          =   255
      Left            =   165
      TabIndex        =   22
      Top             =   3810
      Width           =   2670
   End
End
Attribute VB_Name = "TelaPlanoContas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'Dim Tipos() As String * 1
Dim Quantid As Long
Dim ResFormulario As Object
Dim KeyAscii As Integer
Dim errLoop As ADODB.Error
Dim StrError As String

Dim Chave As Integer
'*****************************************************************************************
'Variaveis que guardarão valores específicos de cada formulário
Dim PrimeiraVez As Boolean

Dim FRM_ContFil As Integer ' Contador que armazena o número de filtros ativos
Dim FRM_Ordem As String ' Nome do Campo que tem a chave da Tabela ativa
Dim FRM_Campos_Obrig As String ' Lista dos campos que são obrigatórios na tabela
Dim FRM_TipoVar As String ' Tipo do campo a ser filtrado
Dim FRM_FiltroOrig As String ' Indica os filtros determinados pelo próprio sistema
Dim FRM_FiltroAtual As String ' Indica o filtro atual da tabela corrente
Dim FRM_filtra_especial As Integer ' Indica se a tabela utilizada possui filtros pré-definidos pelo sistema em FiltroOrig
Dim FRM_Tem_Filtro As Boolean ' Informa se já foi relizado um filtro na tabela pelo usuário
Dim FRM_ConTelaOrdem As Integer ' Indica o número de chaves utilizados para ordenação
Dim FRM_Quantid As Long  ' Quantidade de registros da tabela
Dim FRM_Filtrou As Boolean ' Informa se Algum campo foi filtrado
Dim FRM_Ordens() As Integer    ' Vetor que mantem a ordem dos campos
Dim FRM_Filtros() As String ' Array para armazenar os Filtros da Tabela

Dim FRM_BarraFerramentasPressionada As Boolean
Dim FRM_VariasVezes As Boolean    'Indica se vai executar a insercao na TelaPadrao varias ou uma vez
Dim FRM_XInserir As String        'Flag para identificar se entrou na rotina para inserir ou alterar ('I'Inserir, 'A'Alterar, 'C'Consultar)
Dim FRM_XOrigem As String         'Identifica a origem (que formulario) chamou o formulário ativo
Dim FRM_SQLAtivo As String        'Atualizar o SQL Ativo após modificações de filtro e ordem
Sub TelaValoresGlobais(GuardaOUPegaValores As String)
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
Private Sub HabilitaBotoes()
    'Objetivo: Habilita os Botões da Tela
    CmdInserir.Enabled = True
    If Not FunTabelaVazia(Adodc1) Then
        CmdAlterar.Enabled = True
        CmdExcluir.Enabled = True
        CmdImprimir.Enabled = True
        CmdOrdem.Enabled = True
        cboLocalizar.Enabled = True
    Else
        CmdAlterar.Enabled = False
        CmdExcluir.Enabled = False
        CmdImprimir.Enabled = False
        CmdOrdem.Enabled = False
        cboLocalizar.Enabled = False
    End If
    CmdSair.Enabled = True

    'Verifica se tem Filtro Ativo
    If ContFil = 0 Then
       Botao_Fil.Enabled = False
    Else
       Botao_Fil.Enabled = True
    End If
End Sub
Private Sub DesabilitaBotoes()
    'Objetivo: Desabilita os Botões da Tela
    CmdInserir.Enabled = False
    CmdAlterar.Enabled = False
    CmdExcluir.Enabled = False
    'Botao_Fil.Enabled = False
    CmdSair.Enabled = False
    CmdImprimir.Enabled = False
    CmdOrdem.Enabled = False
End Sub
Private Sub Botao_Fil_Click()
    Dim Fil As Integer
    DesabilitaBotoes
    Botao_Fil.Enabled = False
    Set Formulario = TelaPlanoContas
    TelaValoresGlobais "P"
    TelaFiltro.Show 1 'Mostra a tela de filtros no modo modal
    TelaValoresGlobais "G"

    If Filtrou = True Then
        Fil = ContFil
        subContaReg Adodc1
        Adodc1.Refresh
        subrecarregadados Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
        ContFil = Fil
    End If

    HabilitaBotoes
        
    TDBGrid1.SetFocus
End Sub
Private Sub Botao_Fil_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Mostra os filtros ativos da tabela"
End Sub
Private Sub cboLocalizar_Click(Area As Integer)
    If Area = 2 Then
        Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
    End If

End Sub
Private Sub cboLocalizar_KeyUp(KeyCode As Integer, Shift As Integer)
    If cboLocalizar.BoundText <> "" Then
        Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
    End If

End Sub
Private Sub cboLocalizar_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If cboLocalizar.BoundText <> "" Then
        Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
    End If

End Sub
Private Sub CmdAlterar_Click()
    TelaPlanoContas.MousePointer = vbHourglass
    PanBotoes.Enabled = False
    PanTipo.Enabled = True
    PanTipo.Tag = Adodc1.Recordset.Fields("plco_cd_conta")
    PanTipo.Top = (TDBGrid1.Height - PanTipo.Height) / 2
    PanTipo.Left = (TDBGrid1.Width - PanTipo.Width) / 2
    PanTipo.Caption = " Alteração de Conta Contábil"
    PanTipo.Visible = True
    
    LblExemplo.Caption = "(Ex.: " & pPlanoCmascara & ")"
    MskPlanoC.Mask = ""
    MskPlanoC.Text = ""
    MskPlanoC.Mask = pPlanoCmascara
    MskPlanoC.PromptInclude = False
    MskPlanoC.Text = Adodc1.Recordset.Fields("plco_cd_estruturado")
    MskPlanoC.PromptInclude = True
    If Adodc1.Recordset.Fields("plco_tx_tipo") = "A" Then
      OptAnalitico.Value = True
    Else
      OptSintetico.Value = True
    End If
    MskPlanoC.Enabled = False
    TxtCodReduzido.Visible = True
    TxtDescricao.Text = Adodc1.Recordset.Fields("plco_tx_desccontabil")
    If Adodc1.Recordset.Fields("plco_tx_recdesp") = "N" Then
      OptNenhuma.Value = True
    ElseIf Adodc1.Recordset.Fields("plco_tx_recdesp") = "R" Then
      OptReceita.Value = True
    ElseIf Adodc1.Recordset.Fields("plco_tx_recdesp") = "D" Then
      OptDespesa.Value = True
    Else
      OptGenerico.Value = True
    End If
    If Not IsNull(Adodc1.Recordset("natu_cd_natureza").Value) Then
      OptNatuCont(Adodc1.Recordset("natu_cd_natureza").Value - 1).Value = True
    Else
      OptNatuCont(0).Value = True
    End If
    
    DesabilitaBotoes
    TDBGrid1.Enabled = False
    cboLocalizar.Enabled = False
    TxtCodReduzido = Adodc1.Recordset.Fields("plco_cd_codReduzido")
    TxtCodReduzido.Enabled = False
    TxtDescricao.SetFocus
    TelaPlanoContas.MousePointer = vbDefault
End Sub
Private Sub CmdCancelar_Click()
    If Not FunTabelaVazia(Adodc1) Then Adodc1.Recordset.CancelUpdate
    FraTipo.Enabled = True
    PanBotoes.Enabled = True
    PanTipo.Visible = False
    HabilitaBotoes
    'CmdConfirmar.Caption = "Confirmar"
    cboLocalizar.Enabled = True
    TDBGrid1.Enabled = True
    TDBGrid1.SetFocus
End Sub
Private Sub CmdConfirmar_Click()
    'VARIAVEIS LOCAIS
    Dim XLT_ULTCR       As String
    Dim XLI_ULTNIVEL    As Integer
    Dim XLI_TAMNIVEL    As Integer
    Dim XLT_NATUREZA    As String
    Dim XLT_TIPO        As String
    Dim XLT_NIVELSUP    As String
    Dim XLO_EXISTE      As Object
    Dim XLI_NATUCONT    As Integer    'Guarda a natureza contábil da conta
    
    'On Error GoTo MostraErro
    
    'Verifica se uma conta anterior já foi cadastrada
    XLT_NIVELSUP = FunVerificaContaAnt(MskPlanoC.Text)
      
    If XLT_NIVELSUP <> "" Then
        XGT_SQL = "SELECT * FROM PlanoContas WHERE plco_cd_estruturado = '" & XLT_NIVELSUP & "'"
        SubQOpenRecordset XLO_EXISTE, XGT_SQL, Estatico
        If XLO_EXISTE.EOF Then
           MsgBox "O cadastro de uma conta de um nível acima é obrigatório.", vbCritical + vbOKOnly, "ATENÇÃO"
           MskPlanoC.SetFocus
           XLO_EXISTE.Close
           Exit Sub
        End If
        XLO_EXISTE.Close
    End If
    
    'Função para verificar preenchimento dos campos obrigatórios
    MskPlanoC.PromptInclude = False
    If MskPlanoC.Text = "" Or TxtDescricao.Text = "" Or TxtCodReduzido.Text = "" Then
        MsgBox "O preenchimento dos campos Código Estrutural, Código Reduzido e Descrição são obrigatórios.", vbCritical + vbOKOnly, "ATENÇÃO"
        Exit Sub
    End If
    MskPlanoC.PromptInclude = True
    
    If PanTipo.Tag = "I" Then
        XGT_SQL = "SELECT * FROM PlanoContas WHERE (plco_cd_estruturado = '" & MskPlanoC.Text & "' and empr_cd_empresa =" & PCodEmpresa & ") or (plco_cd_CodReduzido = '" & TxtCodReduzido.Text & "' and empr_cd_empresa =" & PCodEmpresa & ")"
        SubQOpenRecordset XLO_EXISTE, XGT_SQL, Dinamico
        If Not XLO_EXISTE.EOF Then
           MsgBox "O Código Estrutural ou o Código Reduzido já foram cadastrados. Tente outro.", vbCritical + vbOKOnly, "ATENÇÃO"
           MskPlanoC.SetFocus
           XLO_EXISTE.Close
           Exit Sub
        End If
        XLO_EXISTE.Close
    End If
        
    'Guardando os valores nas variáveis
    XLI_ULTNIVEL = FunDefineUltimoNivel(MskPlanoC.Text)
    XLI_TAMNIVEL = FunTamanhoNivel(MskPlanoC.Text, XLI_ULTNIVEL)
    'Natureza
    If OptNenhuma Then
      XLT_NATUREZA = "N"
    ElseIf OptReceita Then
      XLT_NATUREZA = "R"
    ElseIf OptDespesa Then
      XLT_NATUREZA = "D"
    Else
      XLT_NATUREZA = "G"  'Genérico
    End If
    'Tipo
    If OptAnalitico Then
      XLT_TIPO = "A"
    Else
      XLT_TIPO = "S" 'Sintético
    End If
    'Natureza Contábil
    If OptNatuCont(0).Value Then
      XLI_NATUCONT = 1
    ElseIf OptNatuCont(1).Value Then
      XLI_NATUCONT = 2
    ElseIf OptNatuCont(2).Value Then
      XLI_NATUCONT = 3
    ElseIf OptNatuCont(3).Value Then
      XLI_NATUCONT = 4
    End If
    
    Conexao.BeginTrans
    If PanTipo.Tag = "I" Then
        XLT_ULTCR = Trim(Str(FunPegaUltimo("ulti_cd_planoccr")))
        Call subGuardaUltimo("ulti_cd_planoccr", CLng(XLT_ULTCR))
        XGT_SQL = "INSERT INTO PlanoContas (plco_cd_conta, plco_cd_CodReduzido, " & _
          "plco_cd_estruturado, plco_tx_desccontabil, plco_tx_recdesp, plco_cd_ultnivel, " & _
          "plco_tx_tipo,empr_cd_empresa, plco_nr_TamNivel, natu_cd_natureza) " & _
          "VALUES ('" & XLT_ULTCR & "', '" & TxtCodReduzido.Text & "','" & _
          MskPlanoC.Text & "','" & TxtDescricao.Text & "','" & _
          XLT_NATUREZA & "'," & XLI_ULTNIVEL & ",'" & XLT_TIPO & "', " & _
          PCodEmpresa & ", " & XLI_TAMNIVEL & ", " & XLI_NATUCONT & ")"
        Conexao.Execute XGT_SQL
        MdiPrincipal.BarraStatus.Panels(3).Text = CStr((Adodc1.Recordset.RecordCount + 1)) + "/" + CStr((Adodc1.Recordset.RecordCount + 1))
    Else  'Alteração
        XGT_SQL = "UPDATE PlanoContas " & _
          "SET plco_tx_desccontabil = '" & FunNulo(TxtDescricao.Text) & "'," & _
          " plco_tx_recdesp = '" & XLT_NATUREZA & "'," & _
          " plco_tx_tipo = '" & XLT_TIPO & "', " & _
          " natu_cd_natureza = " & XLI_NATUCONT & _
          " WHERE plco_cd_conta = '" & PanTipo.Tag & "'"
        Conexao.Execute XGT_SQL
    End If
    Conexao.CommitTrans
        
    subrecarregadados Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
    Adodc1.Refresh
    cboLocalizar.Enabled = True
    If PanTipo.Tag <> "I" Then
        cboLocalizar.BoundText = PanTipo.Tag
        Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
    End If
    
    FraTipo.Enabled = True
    PanTipo.Visible = False
    PanTipo.Enabled = False
    PanBotoes.Enabled = True
    HabilitaBotoes
    
    TDBGrid1.Enabled = True
    TDBGrid1.SetFocus
    Exit Sub
    
MostraErro:
' Enumera a coleção de erros e apresenta
' as propriedades de cada erro ocorrido
'   For Each errLoop In Conexao.Errors
'      StrError = "Error #" & errLoop.Number & vbCr & _
'         "   " & errLoop.Description & vbCr & _
'         "   (Source: " & errLoop.Source & ")" & vbCr & _
'         "   (SQL State: " & errLoop.SQLState & ")" & vbCr & _
'         "   (NativeError: " & errLoop.NativeError & ")" & vbCr
'
'   MsgBox StrError, vbCritical + vbOKOnly, "ATENÇÃO !!!"
'   Next
'
'   Resume Next
   MsgBox "Este código reduzido já foi atribuído a outro item do plano de contas.", vbCritical + vbOKOnly, "ATENÇÃO"
   Exit Sub
End Sub
Private Sub CmdImprimir_Click()
    DesabilitaBotoes
    Call subImprimeListagemGRID(1, TDBGrid1.PrintInfo, "Listagem de Plano de Contas")
    HabilitaBotoes
'    TelaPlanoContas.MousePointer = vbHourglass
'
'    Dim GuardaY As Single
'    Dim LargPapel As Single, AltPapel As Single, AreaImpressao As Single
'    Dim TitRel As String
'    Dim RecebeCampo As Variant
'    Dim GuardaX As Single, GuardaYInicial As Single
'    Dim QuebraY As Single
'    Dim ImprimirLinha As Boolean
'
'    If MsgBox("Confirma emissão dos dados apresentados na tela para impressora?", vbQuestion + vbOKCancel, "ATENÇÃO") = vbCancel Then Exit Sub
'
'    TitRel = "Listagem do Plano de Contas"
'
'    Printer.ScaleMode = 7  'vbCentimeters
'
'    Printer.Orientation = 1  'Landscape
'    LargPapel = Printer.Width / 567   'Convertendo Twips para Cms
'    AltPapel = Printer.Height / 567   'Convertendo Twips para Cms
'
'    subRodape 2, AltPapel, TitRel
'    subCabecalho_Listagem_Relatorio TitRel
'    GuardaY = Printer.CurrentY
'    GuardaYInicial = Printer.CurrentY
'
'    AreaImpressao = AltPapel - AltRodape      ' Variável setada em subRodape()
'
''****************************
'' Dados mantidos como exemplo
''****************************
'    suubImprimeLinha 2, 20, 6
'    GuardaY = Printer.CurrentY + 0.1
'    subImprimeTexto "ESTRUTURADO", 2, GuardaY, 9, "Arial", True, False
'    subImprimeTexto "DESCRIÇÃO", 5, GuardaY, 9, "Arial", True, False
'    subImprimeTexto "REDUZIDO", 10.5, GuardaY, 9, "Arial", True, False
'    subImprimeTexto "NATUREZA", 12.5, GuardaY, 9, "Arial", True, False
'    subImprimeTexto "HISTÓRICO", 14.5, GuardaY, 9, "Arial", True, False
'    suubImprimeLinha 2, 20, 6
'    GuardaY = Printer.CurrentY + 0.1
'    Printer.CurrentY = Printer.CurrentY + 0.1
'    Printer.Print ""
'
'    If Not (Adodc1.Recordset.EOF And Adodc1.Recordset.BOF) Then
'        Adodc1.Recordset.MoveFirst
'        ImprimirLinha = False
'        While Not Adodc1.Recordset.EOF
'             If Printer.CurrentY >= (AreaImpressao - 0.7) Then
'                Printer.NewPage
'                subRodape 2, AltPapel, TitRel
'                subCabecalho_Listagem_Relatorio (TitRel)
'
'                suubImprimeLinha 2, 20, 6
'                GuardaY = Printer.CurrentY + 0.1
'                subImprimeTexto "ESTRUTURADO", 2, GuardaY, 9, "Arial", True, False
'                subImprimeTexto "DESCRIÇÃO", 5, GuardaY, 9, "Arial", True, False
'                subImprimeTexto "REDUZIDO", 10.5, GuardaY, 9, "Arial", True, False
'                subImprimeTexto "NATUREZA", 12.5, GuardaY, 9, "Arial", True, False
'                subImprimeTexto "HISTÓRICO", 14.5, GuardaY, 9, "Arial", True, False
'                suubImprimeLinha 2, 20, 6
'                Printer.CurrentY = Printer.CurrentY + 0.1
'                Printer.Print ""
'            End If
'
'            If ImprimirLinha Then
'                suubImprimeLinha 2, 20, 6
'                Printer.CurrentY = Printer.CurrentY + 0.1
'            End If
'
'            GuardaY = Printer.CurrentY
'            RecebeCampo = Adodc1.Recordset.Fields("plco_cd_estruturado")
'            subQuebraTexto funNulo(RecebeCampo), 2, 2.8, 8, "Arial", False, False
'            QuebraY = Printer.CurrentY
'
'            Printer.CurrentY = GuardaY
'            RecebeCampo = Adodc1.Recordset.Fields("plco_tx_desccontabil")
'            subQuebraTexto funNulo(RecebeCampo), 5, 5.3, 8, "Arial", False, False
'            If QuebraY < Printer.CurrentY Then
'                QuebraY = Printer.CurrentY
'            End If
'
'            Printer.CurrentY = GuardaY
'            RecebeCampo = Adodc1.Recordset.Fields("plco_cd_conta")
'            subQuebraTexto funNulo(RecebeCampo), 10.5, 1.8, 8, "Arial", False, False
'            If QuebraY < Printer.CurrentY Then
'                QuebraY = Printer.CurrentY
'            End If
'
'            Printer.CurrentY = GuardaY
'            RecebeCampo = Adodc1.Recordset.Fields("plco_tx_recdesp")
'            subQuebraTexto funNulo(RecebeCampo), 13, 1.5, 8, "Arial", False, False
'            If QuebraY < Printer.CurrentY Then
'                QuebraY = Printer.CurrentY
'            End If
'
'            Printer.CurrentY = GuardaY
'            RecebeCampo = Adodc1.Recordset.Fields("hist_tx_descricao")
'            subQuebraTexto funNulo(RecebeCampo), 14.5, 5.5, 8, "Arial", False, False
'            If QuebraY < Printer.CurrentY Then
'                QuebraY = Printer.CurrentY
'            End If
'            Printer.CurrentY = Printer.CurrentY + 0.1
'            Adodc1.Recordset.MoveNext
'        Wend
'        Adodc1.Recordset.MoveFirst
'    Else
'        Printer.Print ""
'    End If
'    Printer.EndDoc
'    TelaPlanoContas.MousePointer = vbDefault
End Sub
Private Sub CmdImprimir_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Imprime os dados da tabela"
End Sub
Private Sub CmdSair_Click()
    MdiPrincipal.BarraStatus.Panels(3).Text = ""
    MdiPrincipal.BarraStatus.Panels(1).Text = ""
    MdiPrincipal.MousePointer = vbDefault
    Unload Me
End Sub
Private Sub CmdSair_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Retorna à tela principal"
End Sub
Private Sub CmdOrdem_Click()
    
    DesabilitaBotoes
    
    Set Formulario = TelaPlanoContas
    TelaValoresGlobais "P"
    TelaOrdem.Show 1
    TelaValoresGlobais "G"
    HabilitaBotoes
    lblLocalizar.Caption = "Localizar " & xLocalDescricao & ":"
    If InStr(1, xLocalCampo, ",") > 0 Then
        cboLocalizar.ListField = Left(xLocalCampo, InStr(1, xLocalCampo, ",") - 1)
    Else
        cboLocalizar.ListField = xLocalCampo
    End If
    cboLocalizar.Text = ""
    TDBGrid1.SetFocus
    
End Sub
Private Sub CmdOrdem_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Ordena os registros atuais da tabela"
End Sub
Private Sub CmdExcluir_Click()
    
    If CmdExcluir.Caption = "&Excluir" Then
        'If Not funVerifica_Permissao("FrmExemplo", OrdemRotina) Then Exit Sub
    End If

    Dim opcao As Integer
    Dim Houve_Erro As Integer

    Houve_Erro = False
    
    DesabilitaBotoes
    
    opcao = MsgBox("Confirma Remoção do Registro ?", 273, "CUIDADO")
    
    If opcao = 1 Then  'Confirma exclusão
       On Error GoTo RotuloErro
       Conexao.BeginTrans
       Conexao.Execute "DELETE FROM PlanoContas WHERE plco_cd_conta = '" & Adodc1.Recordset.Fields("plco_cd_conta") & "'"
       Conexao.CommitTrans
       Adodc1.Refresh
       If Houve_Erro = False Then
          subrecarregadados Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
          'Quantid = Quantid - 1
          'MdiPrincipal.BarraStatus.Panels(3).Text = Str(Quantid) + "/" + Str(Quantid)
          MdiPrincipal.BarraStatus.Panels(3).Text = CStr(Adodc1.Recordset.RecordCount) + "/" + CStr(Adodc1.Recordset.RecordCount)
          If ContFil <> 0 Then
             subContaReg Adodc1
          End If
       End If
    End If
       
    HabilitaBotoes
       
    cboLocalizar.Text = ""
    TDBGrid1.SetFocus
    TDBGrid1.Col = 0
    
    Exit Sub
    
RotuloErro:
   ' Enumera a coleção de erros e apresenta
   ' as propriedades de cada erro ocorrido
'   For Each errLoop In Conexao.Errors
'      StrError = "Error #" & errLoop.Number & vbCr & _
'         "   " & errLoop.Description & vbCr & _
'         "   (Source: " & errLoop.Source & ")" & vbCr & _
'         "   (SQL State: " & errLoop.SQLState & ")" & vbCr & _
'         "   (NativeError: " & errLoop.NativeError & ")" & vbCr
'
'   MsgBox StrError, vbCritical + vbOKOnly, "ATENÇÃO !!!"
'   Next

   MsgBox "O PCR não pode ser apagado, pois está relacionado com lançamentos da empresa.", vbCritical + vbOKOnly, "ATENÇÃO"
   Houve_Erro = True
   Resume Next
End Sub
Private Sub CmdExcluir_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If CmdInserir.Caption = "&Gravar" Then
       MdiPrincipal.BarraStatus.Panels(1).Text = "Cancela as novas informações"
    Else
       MdiPrincipal.BarraStatus.Panels(1).Text = "Remove da tabela o registro selecionado"
    End If
End Sub

Private Sub CmdInserir_Click()
    TelaPlanoContas.MousePointer = vbHourglass
    PanBotoes.Enabled = False
    PanTipo.Enabled = True
    PanTipo.Tag = "I"
    PanTipo.Top = (TDBGrid1.Height - PanTipo.Height) / 2
    PanTipo.Left = (TDBGrid1.Width - PanTipo.Width) / 2
    'PanTipo.Caption = " Inserção de Plano de Contas"
    PanTipo.Caption = " Inserção de Conta Contábil"
    PanTipo.Visible = True
    LblExemplo.Caption = "(Ex.: " & pPlanoCmascara & ")"
    MskPlanoC.Enabled = True
    MskPlanoC.Mask = ""
    MskPlanoC.Text = ""
    MskPlanoC.Mask = pPlanoCmascara
    TxtDescricao.Text = ""
    OptGenerico.Value = True
    DesabilitaBotoes
    cboLocalizar.BoundText = ""
    TDBGrid1.Enabled = False
    cboLocalizar.Enabled = False
    TxtCodReduzido.Enabled = True
    TxtCodReduzido = ""
    FraTipo.Enabled = True
'    If pTipoCR = "A" Then
'        LblCodReduzido.Visible = False
'        TxtCodReduzido.Visible = False
'        MskPlanoC.SetFocus
'    Else
        TxtCodReduzido.SetFocus
'    End If
    TelaPlanoContas.MousePointer = vbDefault
End Sub

Private Sub CmdInserir_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If CmdInserir.Caption = "&Gravar" Then
       MdiPrincipal.BarraStatus.Panels(1).Text = "Grava na tabela as novas informações"
    Else
       MdiPrincipal.BarraStatus.Panels(1).Text = "Insere um novo registro na tabela"
    End If
End Sub

Private Sub TDBGrid1_DblClick()
    If Adodc1.Recordset.RecordCount <> 0 Then
        CmdAlterar_Click
    End If
End Sub

Private Sub TDBGrid1_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = 2 And CmdInserir.Caption = "&Inserir" Then  'Verifica se o botão da direita foi pressionado
        Set Formulario = TelaPlanoContas
        TelaValoresGlobais "P"
        FunExecutaFiltro Adodc1, Formulario, X
        TelaValoresGlobais "G"
    End If
    
    HabilitaBotoes
    
    If FunTabelaVazia(Adodc1) = True Then
       CmdAlterar.Enabled = False
       CmdExcluir.Enabled = False 'Desabilita o botão Excluir
       CmdImprimir.Enabled = False
       CmdOrdem.Enabled = False
    End If
   
End Sub

Private Sub Form_Activate()
    subrecarregadados Adodc1, "", "plco_cd_estruturado", "", "SELECT * FROM ConsGENPlanoContas where empr_cd_empresa=" & PCodEmpresa
    Set Formulario = TelaPlanoContas
    If Not PrimeiraVez Then
        TelaValoresGlobais "P"
    End If
    
    PrimeiraVez = False
    MdiPrincipal.BarraStatus.Panels(3).Text = CStr(Adodc1.Recordset.RecordCount) + "/" + CStr(Adodc1.Recordset.RecordCount)
End Sub

Private Sub Form_Load()
    Set Formulario = TelaPlanoContas
    
    Call subAjustaTelaLoc
    
    subManutencaoJanelasAtivas "I", "TelaPlanoContas"
    
    xLocalDescricao = "Código Estrutural"
    
    'Associa um banco de dados à tabela Descontos e Acréscimos
    subCarregaDados Adodc1, "", "plco_cd_estruturado", "", "SELECT * FROM ConsGENPlanoContas where empr_cd_empresa=" & PCodEmpresa
    
    HabilitaBotoes
    
    filtra_especial = True
    
    TelaValoresGlobais "G"
    PrimeiraVez = True
    
    If FunTabelaVazia(Adodc1) Then
       CmdAlterar.Enabled = False
       CmdExcluir.Enabled = False
       CmdImprimir.Enabled = False
       CmdOrdem.Enabled = False
    End If

End Sub

Private Sub Form_Unload(Cancel As Integer)
    subManutencaoJanelasAtivas "R", "TelaPlanoContas"
End Sub



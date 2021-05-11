VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form TelaAditivos 
   Caption         =   "Tabela de Aditivos"
   ClientHeight    =   10950
   ClientLeft      =   60
   ClientTop       =   1245
   ClientWidth     =   12600
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   10950
   ScaleWidth      =   12600
   WindowState     =   2  'Maximized
   Begin Threed.SSPanel PanAditivos 
      Height          =   3705
      Left            =   600
      TabIndex        =   9
      Top             =   6000
      Visible         =   0   'False
      Width           =   9255
      _Version        =   65536
      _ExtentX        =   16325
      _ExtentY        =   6535
      _StockProps     =   15
      Caption         =   "Cadastro de Aditivos"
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
         Height          =   2535
         Left            =   240
         TabIndex        =   15
         Top             =   480
         Width           =   8775
         Begin VB.CommandButton CmdProcurar 
            Caption         =   "Procurar..."
            Height          =   375
            Left            =   6450
            TabIndex        =   29
            Top             =   1905
            Width           =   1000
         End
         Begin VB.CommandButton CmdVisualizar 
            Caption         =   "Visualizar"
            Height          =   375
            Left            =   7545
            TabIndex        =   28
            Top             =   1905
            Width           =   1000
         End
         Begin VB.OptionButton optPrazo 
            Caption         =   "Prazo"
            Height          =   255
            Left            =   1680
            TabIndex        =   20
            Top             =   645
            Value           =   -1  'True
            Width           =   855
         End
         Begin VB.OptionButton optValor 
            Caption         =   "Valor"
            Height          =   255
            Left            =   2640
            TabIndex        =   19
            Top             =   645
            Width           =   975
         End
         Begin VB.OptionButton optPrazoValor 
            Caption         =   "Prazo e Valor"
            Height          =   255
            Left            =   3600
            TabIndex        =   18
            Top             =   645
            Width           =   2055
         End
         Begin VB.TextBox txtValorAditivo 
            Height          =   315
            Left            =   1680
            MaxLength       =   20
            TabIndex        =   17
            Top             =   1005
            Width           =   1800
         End
         Begin VB.TextBox txtNumero 
            Height          =   315
            Left            =   1680
            MaxLength       =   25
            TabIndex        =   16
            Top             =   240
            Width           =   2655
         End
         Begin MSComCtl2.DTPicker dtpFimAditivo 
            Height          =   315
            Left            =   3600
            TabIndex        =   21
            Top             =   1425
            Width           =   1545
            _ExtentX        =   2725
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   67829761
            CurrentDate     =   37603
         End
         Begin MSComCtl2.DTPicker dtpInicioAditivo 
            Height          =   315
            Left            =   1680
            TabIndex        =   22
            Top             =   1425
            Width           =   1440
            _ExtentX        =   2540
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   67829761
            CurrentDate     =   37603
         End
         Begin Threed.SSPanel TxtArquivoBM 
            DataField       =   "Logomarca"
            DataSource      =   "DataPadroes"
            Height          =   375
            Left            =   1680
            TabIndex        =   30
            Top             =   1905
            Width           =   4695
            _Version        =   65536
            _ExtentX        =   8281
            _ExtentY        =   661
            _StockProps     =   15
            BackColor       =   12632256
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BorderWidth     =   1
            BevelOuter      =   1
            BevelInner      =   1
            Alignment       =   1
         End
         Begin VB.Label Label4 
            Caption         =   "Anexo:"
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
            TabIndex        =   31
            Top             =   1900
            Width           =   675
         End
         Begin VB.Label lblTipoAditivo 
            Caption         =   "Tipo de Aditivo:"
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
            TabIndex        =   27
            Top             =   645
            Width           =   1455
         End
         Begin VB.Label Label9 
            Caption         =   "Valor Aditivo:"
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
            TabIndex        =   26
            Top             =   1065
            Width           =   1155
         End
         Begin VB.Label Label10 
            Caption         =   "Prazo:"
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
            TabIndex        =   25
            Top             =   1470
            Width           =   915
         End
         Begin VB.Label Label7 
            Alignment       =   2  'Center
            BackColor       =   &H00E0E0E0&
            BackStyle       =   0  'Transparent
            Caption         =   "a"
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
            Height          =   255
            Left            =   3165
            TabIndex        =   24
            Top             =   1470
            Width           =   330
         End
         Begin VB.Label Label11 
            Caption         =   "Número:"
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
            Top             =   285
            Width           =   1095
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
         Left            =   6900
         TabIndex        =   13
         Top             =   3165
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
         Left            =   8025
         TabIndex        =   14
         Top             =   3165
         Width           =   975
      End
      Begin MSComDlg.CommonDialog DlgAbrirFigura 
         Left            =   360
         Top             =   3120
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
         FileName        =   "*.pdf"
      End
   End
   Begin TrueOleDBGrid70.TDBGrid TDBGrid1 
      Bindings        =   "TelaAditivos.frx":0000
      Height          =   3690
      Left            =   0
      TabIndex        =   11
      Top             =   15
      Width           =   9285
      _ExtentX        =   16378
      _ExtentY        =   6509
      _LayoutType     =   4
      _RowHeight      =   27
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Número"
      Columns(0).DataField=   "adcc_tx_numero"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Tipo"
      Columns(1).DataField=   "TipoAditivo"
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Valor"
      Columns(2).DataField=   "adcc_vl_valorglobal"
      Columns(2).NumberFormat=   "Standard"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Início"
      Columns(3).DataField=   "adcc_dt_inicio"
      Columns(3).NumberFormat=   "dd/MM/yy"
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "Fim"
      Columns(4).DataField=   "adcc_dt_fim"
      Columns(4).NumberFormat=   "dd/MM/yy"
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).Caption=   "Possui Anexo?"
      Columns(5).DataField=   "PossuiAnexo"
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
      Splits(0)._ColumnProps(1)=   "Column(0).Width=5292"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=5212"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=528"
      Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
      Splits(0)._ColumnProps(7)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(8)=   "Column(0)._MinWidth=49"
      Splits(0)._ColumnProps(9)=   "Column(1).Width=8811"
      Splits(0)._ColumnProps(10)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(11)=   "Column(1)._WidthInPix=8731"
      Splits(0)._ColumnProps(12)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(13)=   "Column(1)._ColStyle=20"
      Splits(0)._ColumnProps(14)=   "Column(1).WrapText=1"
      Splits(0)._ColumnProps(15)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(16)=   "Column(2).Width=5292"
      Splits(0)._ColumnProps(17)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(18)=   "Column(2)._WidthInPix=5212"
      Splits(0)._ColumnProps(19)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(20)=   "Column(2)._ColStyle=530"
      Splits(0)._ColumnProps(21)=   "Column(2).WrapText=1"
      Splits(0)._ColumnProps(22)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(23)=   "Column(3).Width=5292"
      Splits(0)._ColumnProps(24)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(25)=   "Column(3)._WidthInPix=5212"
      Splits(0)._ColumnProps(26)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(27)=   "Column(3)._ColStyle=529"
      Splits(0)._ColumnProps(28)=   "Column(3).WrapText=1"
      Splits(0)._ColumnProps(29)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(30)=   "Column(4).Width=5292"
      Splits(0)._ColumnProps(31)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(32)=   "Column(4)._WidthInPix=5212"
      Splits(0)._ColumnProps(33)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(34)=   "Column(4)._ColStyle=529"
      Splits(0)._ColumnProps(35)=   "Column(4).WrapText=1"
      Splits(0)._ColumnProps(36)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(37)=   "Column(5).Width=2725"
      Splits(0)._ColumnProps(38)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(39)=   "Column(5)._WidthInPix=2646"
      Splits(0)._ColumnProps(40)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(41)=   "Column(5)._ColStyle=17"
      Splits(0)._ColumnProps(42)=   "Column(5).WrapText=1"
      Splits(0)._ColumnProps(43)=   "Column(5).Order=6"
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
      _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37"
      _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=34,.bold=-1,.fontsize=825,.italic=0"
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
      _StyleDefs(24)  =   "Splits(0).Style:id=13,.parent=1,.valignment=2,.wraptext=-1"
      _StyleDefs(25)  =   "Splits(0).CaptionStyle:id=22,.parent=4"
      _StyleDefs(26)  =   "Splits(0).HeadingStyle:id=14,.parent=2"
      _StyleDefs(27)  =   "Splits(0).FooterStyle:id=15,.parent=3"
      _StyleDefs(28)  =   "Splits(0).InactiveStyle:id=16,.parent=5"
      _StyleDefs(29)  =   "Splits(0).SelectedStyle:id=18,.parent=6"
      _StyleDefs(30)  =   "Splits(0).EditorStyle:id=17,.parent=7"
      _StyleDefs(31)  =   "Splits(0).HighlightRowStyle:id=19,.parent=8"
      _StyleDefs(32)  =   "Splits(0).EvenRowStyle:id=20,.parent=9"
      _StyleDefs(33)  =   "Splits(0).OddRowStyle:id=21,.parent=10"
      _StyleDefs(34)  =   "Splits(0).RecordSelectorStyle:id=23,.parent=11"
      _StyleDefs(35)  =   "Splits(0).FilterBarStyle:id=24,.parent=12"
      _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=28,.parent=13,.alignment=0"
      _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=14,.alignment=2"
      _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=15"
      _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=17"
      _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=46,.parent=13"
      _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=43,.parent=14"
      _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=44,.parent=15"
      _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=45,.parent=17"
      _StyleDefs(44)  =   "Splits(0).Columns(2).Style:id=32,.parent=13,.alignment=1"
      _StyleDefs(45)  =   "Splits(0).Columns(2).HeadingStyle:id=29,.parent=14,.alignment=2"
      _StyleDefs(46)  =   "Splits(0).Columns(2).FooterStyle:id=30,.parent=15"
      _StyleDefs(47)  =   "Splits(0).Columns(2).EditorStyle:id=31,.parent=17"
      _StyleDefs(48)  =   "Splits(0).Columns(3).Style:id=58,.parent=13,.alignment=2"
      _StyleDefs(49)  =   "Splits(0).Columns(3).HeadingStyle:id=55,.parent=14,.alignment=2"
      _StyleDefs(50)  =   "Splits(0).Columns(3).FooterStyle:id=56,.parent=15"
      _StyleDefs(51)  =   "Splits(0).Columns(3).EditorStyle:id=57,.parent=17"
      _StyleDefs(52)  =   "Splits(0).Columns(4).Style:id=62,.parent=13,.alignment=2"
      _StyleDefs(53)  =   "Splits(0).Columns(4).HeadingStyle:id=59,.parent=14,.alignment=2"
      _StyleDefs(54)  =   "Splits(0).Columns(4).FooterStyle:id=60,.parent=15"
      _StyleDefs(55)  =   "Splits(0).Columns(4).EditorStyle:id=61,.parent=17"
      _StyleDefs(56)  =   "Splits(0).Columns(5).Style:id=50,.parent=13,.alignment=2"
      _StyleDefs(57)  =   "Splits(0).Columns(5).HeadingStyle:id=47,.parent=14"
      _StyleDefs(58)  =   "Splits(0).Columns(5).FooterStyle:id=48,.parent=15"
      _StyleDefs(59)  =   "Splits(0).Columns(5).EditorStyle:id=49,.parent=17"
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
      Bindings        =   "TelaAditivos.frx":0015
      Height          =   315
      Left            =   2925
      TabIndex        =   8
      Top             =   4125
      Width           =   4920
      _ExtentX        =   8678
      _ExtentY        =   556
      _Version        =   393216
      MatchEntry      =   -1  'True
      Style           =   2
      ListField       =   "adcc_tx_numero"
      BoundColumn     =   "adcc_cd_codigo"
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
      Left            =   150
      TabIndex        =   7
      Top             =   4500
      Width           =   9225
      _Version        =   65536
      _ExtentX        =   16272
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
      Begin VB.CommandButton cmdExport 
         Height          =   330
         Left            =   8760
         Picture         =   "TelaAditivos.frx":002A
         Style           =   1  'Graphical
         TabIndex        =   12
         Top             =   0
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
         Left            =   150
         TabIndex        =   0
         Top             =   0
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
         Top             =   0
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
   Begin VB.Label lblLocalizar 
      Alignment       =   1  'Right Justify
      Caption         =   "Localizar Número:"
      ForeColor       =   &H00800000&
      Height          =   255
      Left            =   165
      TabIndex        =   10
      Top             =   4160
      Width           =   2670
   End
End
Attribute VB_Name = "TelaAditivos"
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
    CmdImprimir.Enabled = True
    CmdOrdem.Enabled = True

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
    CmdImprimir.Enabled = False
    CmdOrdem.Enabled = False
End Sub

Private Sub Botao_Fil_Click()
    Dim Fil As Integer
    subDesabilitaBotoes
    
    Set Formulario = TelaAditivos
    subTelaValoresGlobais "P"
    TelaFiltro.Show 1 'Mostra a tela de filtros no modo modal
    subTelaValoresGlobais "G"

    If Filtrou = True Then
        Fil = ContFil
        subContaReg Adodc1
        'Adodc1.Refresh TestesubrecarregadadosNV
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

    TelaAditivos.MousePointer = vbHourglass

    PanBotoes.Enabled = False
    PanAditivos.Enabled = True
    PanAditivos.Tag = Adodc1.Recordset.Fields("adcc_cd_Codigo")
    PanAditivos.Top = (TDBGrid1.Height - PanAditivos.Height) / 2
    PanAditivos.Left = (TDBGrid1.Width - PanAditivos.Width) / 2
    PanAditivos.Caption = " Alteração de Aditivo"
    PanAditivos.Visible = True
    txtNumero.Text = IIf(Not IsNull(Adodc1.Recordset.Fields("adcc_tx_numero")), Adodc1.Recordset.Fields("adcc_tx_numero"), "")
    If Adodc1.Recordset.Fields("adcc_tx_tipoadtivido") = "P" Then
        optPrazo.Value = True
        optPrazo_Click
    ElseIf (Adodc1.Recordset.Fields("adcc_tx_tipoadtivido") = "PV") Then
        optPrazoValor.Value = True
        optPrazo_Click
    ElseIf (Adodc1.Recordset.Fields("adcc_tx_tipoadtivido") = "V") Then
        optValor.Value = True
        optValor_Click
    End If
    If Not IsNull(Adodc1.Recordset.Fields("adcc_vl_valorglobal")) Then
        txtValorAditivo.Text = Format$(CDbl(Adodc1.Recordset.Fields("adcc_vl_valorglobal")), "##,##0.00")
    Else
        txtValorAditivo.Text = ""
    End If
    If (optValor.Value = False) Then
        dtpInicioAditivo.Value = IIf(Not IsNull(Adodc1.Recordset.Fields("adcc_dt_inicio")), Adodc1.Recordset.Fields("adcc_dt_inicio"), Null)
        dtpFimAditivo.Value = IIf(Not IsNull(Adodc1.Recordset.Fields("adcc_dt_fim")), Adodc1.Recordset.Fields("adcc_dt_fim"), Null)
    End If
    TxtArquivoBM.Caption = ""

    subDesabilitaBotoes
    cboLocalizar.Enabled = False
    TDBGrid1.Enabled = False
    TDBGrid1.Refresh
    
    TelaAditivos.MousePointer = vbDefault
    
End Sub

Private Sub CmdCancelar_Click()
  If Not FunTabelaVazia(Adodc1) Then Adodc1.Recordset.CancelUpdate
  PanBotoes.Enabled = True
  PanAditivos.Visible = False
  subHabilitaBotoes
  CmdConfirmar.Caption = "Confirmar"
  cboLocalizar.Enabled = True
  TDBGrid1.Enabled = True
  TDBGrid1.SetFocus
  
End Sub

Private Sub CmdConfirmar_Click()
    Dim XLT_SQL As String
    Dim ResExiste As ADODB.Recordset
    Dim XLO_RS As New ADODB.Recordset
    Dim file_num As String
    Dim file_length As Long
    Dim bytes() As Byte
    Dim num_blocks As Long
    Dim left_over As Long
    Dim block_num As Long
    Dim XLD_MENORDATA As Date
    Dim XLD_MAIORDATA As Date
  
  On Error GoTo MostraErro
  
  'verificar preenchimento dos campos obrigatórios
    If IsNull(TelaContratos.Adodc1.Recordset("cocm_dt_fim")) Then
        MsgBox "A data final do contrato é campo obrigatório para incluir um aditivo. Verifique o cadastro do contrato.", vbCritical, "CAMPO OBRIGATÓRIO"
        Exit Sub
    End If
    
    If (optValor.Value = True Or optPrazoValor.Value = True) Then
        If FunObrigatorioTXT(txtValorAditivo, "CAMPO OBRIGATÓRIO") Then
            txtValorAditivo.SetFocus
            Exit Sub
        End If
    End If
    
    If (optPrazo.Value = True Or optPrazoValor.Value = True) Then
        If IsNull(dtpInicioAditivo) Then
            MsgBox "Início do Aditivo é obrigatório!", vbCritical, "CAMPO OBRIGATÓRIO"
            dtpInicioAditivo.SetFocus
            Exit Sub
        End If
        
        If IsNull(dtpFimAditivo) Then
            MsgBox "Fim do Aditivo é obrigatório!", vbCritical, "CAMPO OBRIGATÓRIO"
            dtpFimAditivo.SetFocus
            Exit Sub
        End If
        
        If dtpInicioAditivo.Value < TelaContratos.Adodc1.Recordset("cocm_dt_fim") Then
           MsgBox "Início do Aditivo deve ser maior que o final do contrato!", vbCritical, "CAMPO OBRIGATÓRIO"
           dtpInicioAditivo.SetFocus
           Exit Sub
        End If
       
        
        XLD_MENORDATA = CDate("01/01/2900")
        XLD_MAIORDATA = CDate("01/01/1900")
        
        SubQOpenRecordset XLO_RS, "SELECT * FROM AditivosContratosCOMP WHERE cocm_cd_codigo = " & TelaContratos.Adodc1.Recordset("cocm_cd_codigo"), "Dinamico"
        
        If (Not XLO_RS.EOF) Then
            XLO_RS.MoveFirst
        End If
        
        While Not XLO_RS.EOF
            
            If IsDate(XLO_RS.Fields("adcc_dt_inicio")) Then
                If (XLO_RS.Fields("adcc_dt_inicio") < XLD_MENORDATA) Then
                    XLD_MENORDATA = XLO_RS.Fields("adcc_dt_inicio")
                End If
            End If
            
            If IsDate(XLO_RS.Fields("adcc_dt_fim")) Then
                If (XLO_RS.Fields("adcc_dt_fim") > XLD_MAIORDATA) Then
                    XLD_MAIORDATA = XLO_RS.Fields("adcc_dt_fim")
                End If
            End If
            
            XLO_RS.MoveNext
            
        Wend
        
        If PanAditivos.Tag = "I" And dtpInicioAditivo.Value < XLD_MAIORDATA Then
            MsgBox "Início do Aditivo tem que ser maior que o início do último aditivo!", vbCritical, "CAMPO OBRIGATÓRIO"
            dtpInicioAditivo.SetFocus
            Exit Sub
        End If
    
    End If

  'inicia a gravação / alteração
  If PanAditivos.Tag = "I" Then
       SubQOpenRecordset XLO_RS, "SELECT * FROM AditivosContratosCOMP WHERE adcc_cd_codigo = " & -1, Dinamico
       XLO_RS.AddNew
    
        XLO_RS!adcc_tx_tipoadtivido = IIf(optValor.Value = True, "V", IIf(optPrazo.Value = True, "P", "PV"))
        XLO_RS!adcc_vl_valorglobal = CDbl(txtValorAditivo.Text)
        XLO_RS!adcc_dt_inicio = IIf(optPrazo.Value = True Or optPrazoValor.Value = True, dtpInicioAditivo.Value, Null)
        XLO_RS!adcc_dt_fim = IIf(optPrazo.Value = True Or optPrazoValor.Value = True, dtpFimAditivo.Value, Null)
        XLO_RS!adcc_tx_numero = txtNumero.Text
        XLO_RS!cocm_cd_codigo = TelaContratos.Adodc1.Recordset.Fields("cocm_cd_codigo")
        
         If TxtArquivoBM.Caption <> "" Then
             file_num = FreeFile
             Open TxtArquivoBM.Caption For Binary Access Read As #file_num
            
             file_length = LOF(file_num)
            
             If file_length > 0 Then
                 num_blocks = file_length / BLOCK_SIZE
                 left_over = file_length Mod BLOCK_SIZE
                
                 ReDim bytes(BLOCK_SIZE)
                 For block_num = 1 To num_blocks
                     Get #file_num, , bytes()
                     XLO_RS("adcc_im_anexo").AppendChunk bytes()
                     
                 Next block_num
                
                 If left_over > 0 Then
                     ReDim bytes(left_over)
                     Get #file_num, , bytes()
                     XLO_RS("adcc_im_anexo").AppendChunk bytes()
                 End If
                
                 Close #file_num
             End If
         End If
            
         XLO_RS.Update
        
        MdiPrincipal.BarraStatus.Panels(3).Text = CStr((Adodc1.Recordset.RecordCount + 1)) & "/" & CStr((Adodc1.Recordset.RecordCount + 1))
  Else    'Alteração
  
        SubQOpenRecordset XLO_RS, "SELECT * FROM AditivosContratosCOMP WHERE adcc_cd_codigo = " & Adodc1.Recordset.Fields("adcc_cd_Codigo"), Dinamico
        XLO_RS!adcc_tx_tipoadtivido = IIf(optValor.Value = True, "V", IIf(optPrazo.Value = True, "P", "PV"))
        XLO_RS!adcc_vl_valorglobal = IIf(optPrazo.Value = True, Null, CDbl(txtValorAditivo.Text))
        XLO_RS!adcc_dt_inicio = IIf(optPrazo.Value = True Or optPrazoValor.Value = True, dtpInicioAditivo.Value, Null)
        XLO_RS!adcc_dt_fim = IIf(optPrazo.Value = True Or optPrazoValor.Value = True, dtpFimAditivo.Value, Null)
        XLO_RS!adcc_tx_numero = txtNumero.Text
        XLO_RS!cocm_cd_codigo = TelaContratos.Adodc1.Recordset.Fields("cocm_cd_codigo")
        
        If TxtArquivoBM.Caption <> "" Then
             file_num = FreeFile
             Open TxtArquivoBM.Caption For Binary Access Read As #file_num
            
             file_length = LOF(file_num)
            
             If file_length > 0 Then
                 num_blocks = file_length / BLOCK_SIZE
                 left_over = file_length Mod BLOCK_SIZE
                
                 ReDim bytes(BLOCK_SIZE)
                 For block_num = 1 To num_blocks
                     Get #file_num, , bytes()
                     XLO_RS("adcc_im_anexo").AppendChunk bytes()
                     
                 Next block_num
                
                 If left_over > 0 Then
                     ReDim bytes(left_over)
                     Get #file_num, , bytes()
                     XLO_RS("adcc_im_anexo").AppendChunk bytes()
                 End If
                
                 Close #file_num
             End If
         End If

        XLO_RS.Update
  End If
  
  PanAditivos.Visible = False
  PanAditivos.Enabled = False
  PanBotoes.Enabled = True
  subHabilitaBotoes
   
  cboLocalizar.Enabled = True
  subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
  'TelaContratos.Adodc1.Refresh
   
  If PanAditivos.Tag <> "I" Then
    cboLocalizar.BoundText = PanAditivos.Tag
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

Private Sub cmdImprimir_Click()
    Call subImprimeListagemGRID(1, TDBGrid1.PrintInfo, "Listagem de Contratos")
End Sub

Private Sub CmdImprimir_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Imprime os dados da tabela"
End Sub


Private Sub CmdProcurar_Click()
 On Error GoTo TrataErro
    
    DlgAbrirFigura.DialogTitle = "Procurar BM em PDF"
    DlgAbrirFigura.InitDir = Rep_Documents()
    DlgAbrirFigura.Filter = "Arquivo PDF(*.pdf)|*.pdf"

    DlgAbrirFigura.Flags = cdlOFNFileMustExist + cdlOFNHideReadOnly + cdlOFNLongNames + cdlOFNExplorer
    DlgAbrirFigura.CancelError = False
    DlgAbrirFigura.ShowOpen
    
    If DlgAbrirFigura.FileName <> "" Then
        TxtArquivoBM.Caption = DlgAbrirFigura.FileName
    Else
        TxtArquivoBM.Caption = ""
    End If
    
    Exit Sub
    
TrataErro:
    If Err Then
        MsgBox "Arquivo inválido !!", vbCritical, "ATENÇÃO"
    End If
End Sub

Private Sub CmdSair_Click()
    MdiPrincipal.BarraStatus.Panels(3).Text = ""
    MdiPrincipal.BarraStatus.Panels(1).Text = ""
    MdiPrincipal.MousePointer = vbDefault
    TelaContratos.Adodc1.Refresh
    Unload Me
End Sub

Private Sub CmdSair_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Retorna à tela principal"
End Sub
Private Sub CmdOrdem_Click()
    
    subDesabilitaBotoes
    
    Set Formulario = TelaAditivos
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
    Dim XLO_NOTA As Object  'Verificar se existem notas vinculadas a este contrato
    Dim opcao As Integer
    
    subDesabilitaBotoes
    
    opcao = MsgBox("Confirma Remoção do Registro ?", 273, "CUIDADO")
    
    If opcao = 1 Then  'Confirma exclusão
      On Error GoTo RotuloErro
      
      Conexao.BeginTrans
      Conexao.Execute "DELETE FROM AditivosContratosCOMP WHERE adcc_cd_codigo = " & Adodc1.Recordset.Fields("adcc_cd_codigo")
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
         CmdImprimir.Enabled = False
         CmdOrdem.Enabled = False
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
      MsgBox "Esse Contrato não pode ser excluído pois já possui algum registro relacionado!", vbCritical, "ATENÇÃO"
    End If
    subHabilitaBotoes
End Sub
Private Sub CmdExcluir_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Remove da tabela o registro selecionado"
End Sub

Private Sub CmdInserir_Click()
    TelaAditivos.MousePointer = vbHourglass
    PanBotoes.Enabled = False
    PanAditivos.Enabled = True
    PanAditivos.Tag = "I"
    PanAditivos.Top = (TDBGrid1.Height - PanAditivos.Height) / 2
    PanAditivos.Left = (TDBGrid1.Width - PanAditivos.Width) / 2
    PanAditivos.Caption = " Inserção de Aditivos"
    PanAditivos.Visible = True
    
    txtValorAditivo.Text = ""
    txtNumero.Text = ""
    dtpInicioAditivo.CheckBox = True
    dtpInicioAditivo.Enabled = True
    dtpFimAditivo.CheckBox = True
    dtpFimAditivo.Enabled = True
    txtValorAditivo.Enabled = True
    TxtArquivoBM.Caption = ""
    optPrazo.Value = True
    optPrazo_Click
    TxtArquivoBM.Caption = ""
    
    subDesabilitaBotoes
    cboLocalizar.BoundText = ""
    cboLocalizar.Enabled = False
    TDBGrid1.Enabled = False
    TelaAditivos.MousePointer = vbDefault
End Sub

Private Sub CmdInserir_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Insere um novo registro na tabela"
End Sub

Private Sub CmdVisualizar_Click()
    On Error GoTo TrataErro
    
    Dim XLO_RS As ADODB.Recordset
    Dim XLO_MSSTREAM As ADODB.Stream
    
    SubQOpenRecordset XLO_RS, "SELECT adcc_im_anexo FROM AditivosContratosCOMP WHERE adcc_cd_Codigo = " & Adodc1.Recordset.Fields("adcc_cd_Codigo"), Estatico
    
    If Not XLO_RS.EOF And Not IsNull(XLO_RS!adcc_im_anexo) Then
        
        DlgAbrirFigura.DialogTitle = "Salvar BM em PDF"
        DlgAbrirFigura.InitDir = Rep_Documents()
        DlgAbrirFigura.Filter = "Arquivo PDF(*.pdf)|*.pdf"
        
        DlgAbrirFigura.Flags = cdlOFNFileMustExist + cdlOFNHideReadOnly + cdlOFNLongNames + cdlOFNExplorer
        DlgAbrirFigura.CancelError = True
        DlgAbrirFigura.ShowSave
    
        If DlgAbrirFigura.FileName <> "" Then
        
            Set XLO_MSSTREAM = New ADODB.Stream
            XLO_MSSTREAM.Type = adTypeBinary
            XLO_MSSTREAM.Open
            XLO_MSSTREAM.Write XLO_RS.Fields("adcc_im_anexo").Value
            XLO_MSSTREAM.SaveToFile DlgAbrirFigura.FileName, adSaveCreateOverWrite

            If MsgBox("Arquivo salvo com sucesso em: " & DlgAbrirFigura.FileName & vbCrLf & "Abrir o arquivo?", vbYesNo + vbQuestion, "Pergunta") = vbYes Then
                AbreArquivo DlgAbrirFigura.FileName
            End If
        End If
    Else
        MsgBox "Não há arquivo anexado a esse registro.", vbInformation, "Informação"
    End If
    
    DlgAbrirFigura.FileName = ""
    
    Exit Sub
TrataErro:
    MsgBox "Erro. Entre em contato com suporte", vbCritical, "Erro"
End Sub

Private Sub optPrazo_Click()
    If (optPrazo.Value = True) Then
        dtpInicioAditivo.Enabled = True
        dtpInicioAditivo.CheckBox = True
        dtpFimAditivo.Enabled = True
        dtpFimAditivo.CheckBox = True
        txtValorAditivo.Enabled = False
        txtValorAditivo.BackColor = &H8000000F
    End If

End Sub

Private Sub optPrazoValor_Click()
    If (optPrazoValor.Value = True) Then
        dtpInicioAditivo.Enabled = True
        dtpInicioAditivo.CheckBox = True
        dtpFimAditivo.Enabled = True
        dtpFimAditivo.CheckBox = True
        txtValorAditivo.Enabled = True
        txtValorAditivo.BackColor = &H80000005
    End If
End Sub

Private Sub optValor_Click()
    If (optValor.Value = True) Then
        dtpInicioAditivo.CheckBox = False
        dtpInicioAditivo.Enabled = False
        dtpFimAditivo.CheckBox = False
        dtpFimAditivo.Enabled = False
        txtValorAditivo.Enabled = True
        txtValorAditivo.BackColor = &H80000005
    End If
End Sub



Private Sub TDBGrid1_DblClick()
    If Adodc1.Recordset.RecordCount <> 0 Then
        CmdAlterar_Click
    End If
End Sub

Private Sub TDBGrid1_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    cboLocalizar.Text = ""
    If Button = 2 And CmdInserir.Caption = "&Inserir" Then  'Verifica se o botão da direita foi pressionado
        Set Formulario = TelaAditivos
        subTelaValoresGlobais "P"
        FunExecutaFiltro Adodc1, Formulario, x
        subTelaValoresGlobais "G"
    End If
    
    subHabilitaBotoes
    
    If FunTabelaVazia(Adodc1) = True Then
       CmdAlterar.Enabled = False
       CmdExcluir.Enabled = False 'Desabilita o botão Excluir
       CmdImprimir.Enabled = False
       CmdOrdem.Enabled = False
    End If
   
End Sub

Private Sub Form_Activate()
  Set Formulario = TelaAditivos
  If Not PRIMEIRAVEZ Then
      subTelaValoresGlobais "P"
  End If
  
  PRIMEIRAVEZ = False
  
  MdiPrincipal.BarraStatus.Panels(3).Text = CStr(Adodc1.Recordset.RecordCount) + "/" + CStr(Adodc1.Recordset.RecordCount)
End Sub

Private Sub Form_Load()
    Dim XLO_EMPRESA As Object
    Dim XLT_SQL As String

    Set Formulario = TelaAditivos
    
    Call subAjustaTelaLoc
    
    dtpInicioAditivo.CheckBox = True
    dtpInicioAditivo.Enabled = True
    dtpFimAditivo.CheckBox = True
    dtpFimAditivo.Enabled = True
    txtValorAditivo.Enabled = True
    txtValorAditivo.BackColor = &H80000005
    TelaAditivos.Caption = "Tabela de Aditivos, Contrato: " & TelaContratos.Adodc1.Recordset.Fields("cocm_tx_contrato") & ", Fornecedor: " & TelaContratos.Adodc1.Recordset.Fields("focl_tx_RazaoSocial")
    
    subManutencaoJanelasAtivas "I", "TelaAditivos"

  
    XLT_SQL = "SELECT adcc_cd_Codigo, adcc_tx_numero, adcc_tx_tipoadtivido, CASE WHEN adcc_tx_tipoadtivido = 'P' THEN 'Prazo' WHEN adcc_tx_tipoadtivido = 'V' THEN 'Valor'  ELSE 'Prazo e Valor' END TipoAditivo, adcc_vl_valorglobal, adcc_dt_inicio, adcc_dt_fim, CASE WHEN adcc_im_anexo IS NOT NULL THEN 'S' ELSE 'N' END PossuiAnexo FROM AditivosContratosCOMP WHERE cocm_cd_Codigo = " & TelaContratos.Adodc1.Recordset("cocm_cd_codigo")
    
    subCarregaDadosNV Adodc1, "", "adcc_dt_inicio", "", XLT_SQL
    
    subHabilitaBotoes
    
    filtra_especial = True
    
    subTelaValoresGlobais "G"
    PRIMEIRAVEZ = True
    
    If FunTabelaVazia(Adodc1) Then
       CmdAlterar.Enabled = False
       CmdExcluir.Enabled = False
       CmdImprimir.Enabled = False
       CmdOrdem.Enabled = False
    End If

    
End Sub

Private Sub Form_Unload(Cancel As Integer)
    subManutencaoJanelasAtivas "R", "TelaAditivos"
End Sub

Private Sub TxtValorAditivo_KeyPress(KeyAscii As Integer)
  If KeyAscii = 46 Then KeyAscii = 44
  If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 Then
      KeyAscii = 0
  End If
End Sub

Private Sub TxtValorAditivo_LostFocus()
  If IsNumeric(txtValorAditivo.Text) Then
    txtValorAditivo.Text = Format$(txtValorAditivo.Text, "##,##0.00")
  Else
    txtValorAditivo.Text = ""
  End If
End Sub


Public Function Rep_Documents() As String
    Dim lRet As Long, IDL As ITEMIDLIST, sPath As String
    lRet = SHGetSpecialFolderLocation(100&, CSIDL_PERSONAL, IDL)
    If lRet = 0 Then
        sPath = String$(512, Chr$(0))
        lRet = SHGetPathFromIDList(ByVal IDL.mkid.cb, ByVal sPath)
        Rep_Documents = Left$(sPath, InStr(sPath, Chr$(0)) - 1)
    Else
        Rep_Documents = vbNullString
    End If
End Function

Function StartDoc(DocName As String) As Long
    Dim Scr_hDC As Long
    Scr_hDC = GetDesktopWindow()
    StartDoc = ShellExecute(Scr_hDC, "Open", DocName, _
    "", "C:\", SW_SHOWNORMAL)
End Function

Private Sub AbreArquivo(arquivo As String)

  Dim r As Long, msg As String
  r = StartDoc(arquivo)
  If r <= 32 Then
      'There was an error
      Select Case r
          Case SE_ERR_FNF
              msg = "File not found"
          Case SE_ERR_PNF
              msg = "Path not found"
          Case SE_ERR_ACCESSDENIED
              msg = "Access denied"
          Case SE_ERR_OOM
              msg = "Out of memory"
          Case SE_ERR_DLLNOTFOUND
              msg = "DLL not found"
          Case SE_ERR_SHARE
              msg = "A sharing violation occurred"
          Case SE_ERR_ASSOCINCOMPLETE
              msg = "Incomplete or invalid file association"
          Case SE_ERR_DDETIMEOUT
              msg = "DDE Time out"
          Case SE_ERR_DDEFAIL
              msg = "DDE transaction failed"
          Case SE_ERR_DDEBUSY
              msg = "DDE busy"
          Case SE_ERR_NOASSOC
              msg = "No association for file extension"
          Case ERROR_BAD_FORMAT
              msg = "Invalid EXE file or error in EXE image"
          Case Else
              msg = "Unknown error"
      End Select
      MsgBox msg
  End If
          
End Sub








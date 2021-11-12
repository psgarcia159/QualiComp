VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{0D623638-DBA2-11D1-B5DF-0060976089D0}#7.0#0"; "tdbg7.ocx"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form TelaContratos 
   Caption         =   "Tabela de Contratos"
   ClientHeight    =   11115
   ClientLeft      =   60
   ClientTop       =   1245
   ClientWidth     =   12600
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   11115
   ScaleWidth      =   12600
   WindowState     =   2  'Maximized
   Begin Threed.SSPanel PanContratos 
      Height          =   7785
      Left            =   2040
      TabIndex        =   9
      Top             =   2880
      Visible         =   0   'False
      Width           =   11175
      _Version        =   65536
      _ExtentX        =   19711
      _ExtentY        =   13732
      _StockProps     =   15
      Caption         =   " Cadastro de Contratos"
      ForeColor       =   16711680
      BackColor       =   -2147483648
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
      Begin TabDlg.SSTab ssDadosContrato 
         Height          =   6615
         Left            =   120
         TabIndex        =   16
         Top             =   480
         Width           =   10080
         _ExtentX        =   17780
         _ExtentY        =   11668
         _Version        =   393216
         TabHeight       =   520
         BackColor       =   -2147483648
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TabCaption(0)   =   "Dados do Contrato"
         TabPicture(0)   =   "TelaContratos.frx":0000
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "Label4"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).Control(1)=   "lblDataBaseReajuste"
         Tab(0).Control(1).Enabled=   0   'False
         Tab(0).Control(2)=   "lblValorGlobal"
         Tab(0).Control(2).Enabled=   0   'False
         Tab(0).Control(3)=   "Label8"
         Tab(0).Control(3).Enabled=   0   'False
         Tab(0).Control(4)=   "LblContrato"
         Tab(0).Control(4).Enabled=   0   'False
         Tab(0).Control(5)=   "LblProposta"
         Tab(0).Control(5).Enabled=   0   'False
         Tab(0).Control(6)=   "Label3"
         Tab(0).Control(6).Enabled=   0   'False
         Tab(0).Control(7)=   "LblNomeFantasia"
         Tab(0).Control(7).Enabled=   0   'False
         Tab(0).Control(8)=   "Label1"
         Tab(0).Control(8).Enabled=   0   'False
         Tab(0).Control(9)=   "Label2"
         Tab(0).Control(9).Enabled=   0   'False
         Tab(0).Control(10)=   "LblObservacao"
         Tab(0).Control(10).Enabled=   0   'False
         Tab(0).Control(11)=   "Label12"
         Tab(0).Control(11).Enabled=   0   'False
         Tab(0).Control(12)=   "TxtArquivoBM"
         Tab(0).Control(12).Enabled=   0   'False
         Tab(0).Control(13)=   "dtpBaseReajuste"
         Tab(0).Control(13).Enabled=   0   'False
         Tab(0).Control(14)=   "CboFornecedor"
         Tab(0).Control(14).Enabled=   0   'False
         Tab(0).Control(15)=   "PanDatas"
         Tab(0).Control(15).Enabled=   0   'False
         Tab(0).Control(16)=   "CmdVisualizar"
         Tab(0).Control(16).Enabled=   0   'False
         Tab(0).Control(17)=   "CmdProcurar"
         Tab(0).Control(17).Enabled=   0   'False
         Tab(0).Control(18)=   "TxtContrato"
         Tab(0).Control(18).Enabled=   0   'False
         Tab(0).Control(19)=   "TxtProposta"
         Tab(0).Control(19).Enabled=   0   'False
         Tab(0).Control(20)=   "TxtDescricao"
         Tab(0).Control(20).Enabled=   0   'False
         Tab(0).Control(21)=   "txtValor"
         Tab(0).Control(21).Enabled=   0   'False
         Tab(0).Control(22)=   "Frame1"
         Tab(0).Control(22).Enabled=   0   'False
         Tab(0).Control(23)=   "TxtObservacao"
         Tab(0).Control(23).Enabled=   0   'False
         Tab(0).Control(24)=   "txtPrazoVencimento"
         Tab(0).Control(24).Enabled=   0   'False
         Tab(0).ControlCount=   25
         TabCaption(1)   =   "Aditivos"
         TabPicture(1)   =   "TelaContratos.frx":001C
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "Label11"
         Tab(1).Control(1)=   "Label7"
         Tab(1).Control(2)=   "Label10"
         Tab(1).Control(3)=   "Label9"
         Tab(1).Control(4)=   "lblTipoAditivo"
         Tab(1).Control(5)=   "dtpInicioAditivo"
         Tab(1).Control(6)=   "dtpFimAditivo"
         Tab(1).Control(7)=   "tdbgAditivo"
         Tab(1).Control(8)=   "txtNumero"
         Tab(1).Control(9)=   "txtValorAditivo"
         Tab(1).Control(10)=   "optPrazoValor"
         Tab(1).Control(11)=   "optValor"
         Tab(1).Control(12)=   "optPrazo"
         Tab(1).Control(13)=   "CmdInsereAditivo"
         Tab(1).Control(14)=   "CmdExcluiAditivo"
         Tab(1).ControlCount=   15
         TabCaption(2)   =   "Reajustes"
         TabPicture(2)   =   "TelaContratos.frx":0038
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "lblReajuste"
         Tab(2).Control(1)=   "lblDataReajuste"
         Tab(2).Control(2)=   "Label6"
         Tab(2).Control(3)=   "lblReajusteAcumulado"
         Tab(2).Control(4)=   "dtpDataReajuste"
         Tab(2).Control(5)=   "tdbgReajustes"
         Tab(2).Control(6)=   "txtReajuste"
         Tab(2).Control(7)=   "CmdInserirReajuste"
         Tab(2).Control(8)=   "CmdExcluirReajuste"
         Tab(2).ControlCount=   9
         Begin VB.TextBox txtPrazoVencimento 
            Height          =   285
            Left            =   1920
            TabIndex        =   73
            Top             =   5280
            Width           =   1815
         End
         Begin VB.TextBox TxtObservacao 
            Height          =   1620
            Left            =   1920
            MaxLength       =   255
            MultiLine       =   -1  'True
            TabIndex        =   71
            Top             =   2400
            Width           =   7815
         End
         Begin VB.Frame Frame1 
            BorderStyle     =   0  'None
            Height          =   375
            Left            =   1920
            TabIndex        =   66
            Top             =   5520
            Width           =   3135
            Begin VB.OptionButton OptInativo 
               Caption         =   "Inativo"
               Height          =   255
               Left            =   1080
               TabIndex        =   68
               Top             =   120
               Width           =   1095
            End
            Begin VB.OptionButton OptAtivo 
               Caption         =   "Ativo"
               Height          =   255
               Left            =   0
               TabIndex        =   67
               Top             =   120
               Width           =   975
            End
         End
         Begin VB.TextBox txtValor 
            Height          =   315
            Left            =   1920
            MaxLength       =   20
            TabIndex        =   33
            Top             =   4200
            Width           =   1800
         End
         Begin VB.TextBox TxtDescricao 
            Height          =   780
            Left            =   1920
            MaxLength       =   255
            MultiLine       =   -1  'True
            TabIndex        =   32
            Top             =   1440
            Width           =   7815
         End
         Begin VB.TextBox TxtProposta 
            Height          =   315
            Left            =   6000
            MaxLength       =   15
            TabIndex        =   31
            Top             =   480
            Width           =   1785
         End
         Begin VB.TextBox TxtContrato 
            Height          =   315
            Left            =   1920
            MaxLength       =   25
            TabIndex        =   30
            Top             =   480
            Width           =   2655
         End
         Begin VB.CommandButton CmdExcluiAditivo 
            Caption         =   "E&xcluir"
            Height          =   330
            Left            =   -66600
            TabIndex        =   29
            Top             =   2400
            Width           =   1080
         End
         Begin VB.CommandButton CmdInsereAditivo 
            Caption         =   "I&nserir"
            Height          =   330
            Left            =   -66600
            TabIndex        =   28
            Top             =   2020
            Width           =   1080
         End
         Begin VB.OptionButton optPrazo 
            Caption         =   "Prazo"
            Height          =   255
            Left            =   -73320
            TabIndex        =   27
            Top             =   840
            Value           =   -1  'True
            Width           =   855
         End
         Begin VB.OptionButton optValor 
            Caption         =   "Valor"
            Height          =   255
            Left            =   -72360
            TabIndex        =   26
            Top             =   840
            Width           =   975
         End
         Begin VB.OptionButton optPrazoValor 
            Caption         =   "Prazo e Valor"
            Height          =   255
            Left            =   -71400
            TabIndex        =   25
            Top             =   840
            Width           =   2055
         End
         Begin VB.TextBox txtValorAditivo 
            Height          =   315
            Left            =   -73320
            MaxLength       =   20
            TabIndex        =   24
            Top             =   1200
            Width           =   1800
         End
         Begin VB.TextBox txtNumero 
            Height          =   315
            Left            =   -73320
            MaxLength       =   25
            TabIndex        =   22
            Top             =   440
            Width           =   2655
         End
         Begin VB.CommandButton CmdExcluirReajuste 
            Caption         =   "Excluir"
            Height          =   375
            Left            =   -71040
            TabIndex        =   21
            Top             =   1800
            Width           =   975
         End
         Begin VB.CommandButton CmdInserirReajuste 
            Caption         =   "Inserir"
            Height          =   375
            Left            =   -71040
            TabIndex        =   20
            Top             =   1320
            Width           =   975
         End
         Begin VB.TextBox txtReajuste 
            Height          =   285
            Left            =   -73605
            TabIndex        =   19
            Top             =   960
            Width           =   1455
         End
         Begin VB.CommandButton CmdProcurar 
            Caption         =   "Procurar..."
            Height          =   375
            Left            =   7680
            TabIndex        =   18
            Top             =   6120
            Width           =   1000
         End
         Begin VB.CommandButton CmdVisualizar 
            Caption         =   "Visualizar"
            Height          =   375
            Left            =   8760
            TabIndex        =   17
            Top             =   6120
            Width           =   1000
         End
         Begin TrueDBGrid70.TDBGrid tdbgAditivo 
            Height          =   1575
            Left            =   -74880
            TabIndex        =   23
            Top             =   2040
            Width           =   8055
            _ExtentX        =   14208
            _ExtentY        =   2778
            _LayoutType     =   4
            _RowHeight      =   -2147483647
            _WasPersistedAsPixels=   0
            Columns(0)._VlistStyle=   0
            Columns(0)._MaxComboItems=   5
            Columns(0).Caption=   "Número"
            Columns(0).DataField=   ""
            Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(1)._VlistStyle=   0
            Columns(1)._MaxComboItems=   5
            Columns(1).Caption=   "Tipo Aditivo"
            Columns(1).DataField=   ""
            Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(2)._VlistStyle=   0
            Columns(2)._MaxComboItems=   5
            Columns(2).Caption=   "Tipo Aditivo"
            Columns(2).DataField=   ""
            Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(3)._VlistStyle=   0
            Columns(3)._MaxComboItems=   5
            Columns(3).Caption=   "Valor Aditivo"
            Columns(3).DataField=   ""
            Columns(3).NumberFormat=   "Standard"
            Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(4)._VlistStyle=   0
            Columns(4)._MaxComboItems=   5
            Columns(4).Caption=   "Início"
            Columns(4).DataField=   ""
            Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(5)._VlistStyle=   0
            Columns(5)._MaxComboItems=   5
            Columns(5).Caption=   "Término"
            Columns(5).DataField=   ""
            Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns.Count   =   6
            Splits(0)._UserFlags=   0
            Splits(0).RecordSelectorWidth=   503
            Splits(0).DividerColor=   13160660
            Splits(0).SpringMode=   0   'False
            Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
            Splits(0)._ColumnProps(0)=   "Columns.Count=6"
            Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
            Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
            Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
            Splits(0)._ColumnProps(4)=   "Column(0).Order=1"
            Splits(0)._ColumnProps(5)=   "Column(1).Width=2725"
            Splits(0)._ColumnProps(6)=   "Column(1).DividerColor=0"
            Splits(0)._ColumnProps(7)=   "Column(1)._WidthInPix=2646"
            Splits(0)._ColumnProps(8)=   "Column(1).Visible=0"
            Splits(0)._ColumnProps(9)=   "Column(1).Order=2"
            Splits(0)._ColumnProps(10)=   "Column(2).Width=2725"
            Splits(0)._ColumnProps(11)=   "Column(2).DividerColor=0"
            Splits(0)._ColumnProps(12)=   "Column(2)._WidthInPix=2646"
            Splits(0)._ColumnProps(13)=   "Column(2).Order=3"
            Splits(0)._ColumnProps(14)=   "Column(3).Width=2725"
            Splits(0)._ColumnProps(15)=   "Column(3).DividerColor=0"
            Splits(0)._ColumnProps(16)=   "Column(3)._WidthInPix=2646"
            Splits(0)._ColumnProps(17)=   "Column(3)._ColStyle=2"
            Splits(0)._ColumnProps(18)=   "Column(3).Order=4"
            Splits(0)._ColumnProps(19)=   "Column(4).Width=2725"
            Splits(0)._ColumnProps(20)=   "Column(4).DividerColor=0"
            Splits(0)._ColumnProps(21)=   "Column(4)._WidthInPix=2646"
            Splits(0)._ColumnProps(22)=   "Column(4).Order=5"
            Splits(0)._ColumnProps(23)=   "Column(5).Width=2725"
            Splits(0)._ColumnProps(24)=   "Column(5).DividerColor=0"
            Splits(0)._ColumnProps(25)=   "Column(5)._WidthInPix=2646"
            Splits(0)._ColumnProps(26)=   "Column(5).Order=6"
            Splits.Count    =   1
            PrintInfos(0)._StateFlags=   3
            PrintInfos(0).Name=   "piInternal 0"
            PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
            PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
            PrintInfos(0).PageHeaderHeight=   0
            PrintInfos(0).PageFooterHeight=   0
            PrintInfos.Count=   1
            AllowUpdate     =   0   'False
            DataMode        =   4
            DefColWidth     =   0
            HeadLines       =   1
            FootLines       =   1
            MultipleLines   =   0
            CellTipsWidth   =   0
            DeadAreaBackColor=   13160660
            RowDividerColor =   13160660
            RowSubDividerColor=   13160660
            DirectionAfterEnter=   1
            MaxRows         =   250000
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
            _StyleDefs(24)  =   "Splits(0).Style:id=13,.parent=1"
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
            _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=58,.parent=13"
            _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=55,.parent=14"
            _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=56,.parent=15"
            _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=57,.parent=17"
            _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=28,.parent=13"
            _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=25,.parent=14"
            _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=26,.parent=15"
            _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=27,.parent=17"
            _StyleDefs(44)  =   "Splits(0).Columns(2).Style:id=32,.parent=13"
            _StyleDefs(45)  =   "Splits(0).Columns(2).HeadingStyle:id=29,.parent=14"
            _StyleDefs(46)  =   "Splits(0).Columns(2).FooterStyle:id=30,.parent=15"
            _StyleDefs(47)  =   "Splits(0).Columns(2).EditorStyle:id=31,.parent=17"
            _StyleDefs(48)  =   "Splits(0).Columns(3).Style:id=46,.parent=13,.alignment=1"
            _StyleDefs(49)  =   "Splits(0).Columns(3).HeadingStyle:id=43,.parent=14"
            _StyleDefs(50)  =   "Splits(0).Columns(3).FooterStyle:id=44,.parent=15"
            _StyleDefs(51)  =   "Splits(0).Columns(3).EditorStyle:id=45,.parent=17"
            _StyleDefs(52)  =   "Splits(0).Columns(4).Style:id=50,.parent=13"
            _StyleDefs(53)  =   "Splits(0).Columns(4).HeadingStyle:id=47,.parent=14"
            _StyleDefs(54)  =   "Splits(0).Columns(4).FooterStyle:id=48,.parent=15"
            _StyleDefs(55)  =   "Splits(0).Columns(4).EditorStyle:id=49,.parent=17"
            _StyleDefs(56)  =   "Splits(0).Columns(5).Style:id=54,.parent=13"
            _StyleDefs(57)  =   "Splits(0).Columns(5).HeadingStyle:id=51,.parent=14"
            _StyleDefs(58)  =   "Splits(0).Columns(5).FooterStyle:id=52,.parent=15"
            _StyleDefs(59)  =   "Splits(0).Columns(5).EditorStyle:id=53,.parent=17"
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
         Begin Threed.SSPanel PanDatas 
            Height          =   450
            Left            =   1920
            TabIndex        =   34
            Top             =   4680
            Width           =   4425
            _Version        =   65536
            _ExtentX        =   7805
            _ExtentY        =   794
            _StockProps     =   15
            BackColor       =   -2147483648
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Begin MSComCtl2.DTPicker DtpFim 
               Height          =   315
               Left            =   2700
               TabIndex        =   35
               Top             =   75
               Width           =   1440
               _ExtentX        =   2540
               _ExtentY        =   556
               _Version        =   393216
               CheckBox        =   -1  'True
               DateIsNull      =   -1  'True
               Format          =   116457473
               CurrentDate     =   37603
            End
            Begin MSComCtl2.DTPicker DtpInicio 
               Height          =   315
               Left            =   825
               TabIndex        =   36
               Top             =   75
               Width           =   1440
               _ExtentX        =   2540
               _ExtentY        =   556
               _Version        =   393216
               CheckBox        =   -1  'True
               Format          =   116457473
               CurrentDate     =   37603
            End
            Begin VB.Label LblInicio 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00E0E0E0&
               BackStyle       =   0  'Transparent
               Caption         =   "Início:"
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
               Height          =   315
               Left            =   0
               TabIndex        =   38
               Top             =   105
               Width           =   720
            End
            Begin VB.Label LblFim 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00E0E0E0&
               BackStyle       =   0  'Transparent
               Caption         =   "Fim:"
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
               Left            =   2205
               TabIndex        =   37
               Top             =   105
               Width           =   450
            End
         End
         Begin MSDataListLib.DataCombo CboFornecedor 
            Bindings        =   "TelaContratos.frx":0054
            Height          =   330
            Left            =   1920
            TabIndex        =   39
            Top             =   945
            Width           =   7815
            _ExtentX        =   13785
            _ExtentY        =   582
            _Version        =   393216
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "DESC_FORNCLIENTE"
            BoundColumn     =   "focl_cd_forncli"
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
         Begin MSComCtl2.DTPicker dtpFimAditivo 
            Height          =   315
            Left            =   -71400
            TabIndex        =   40
            Top             =   1620
            Width           =   1545
            _ExtentX        =   2725
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   116457473
            CurrentDate     =   37603
         End
         Begin MSComCtl2.DTPicker dtpInicioAditivo 
            Height          =   315
            Left            =   -73320
            TabIndex        =   41
            Top             =   1620
            Width           =   1440
            _ExtentX        =   2540
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   116457473
            CurrentDate     =   37603
         End
         Begin TrueDBGrid70.TDBGrid tdbgReajustes 
            Height          =   2205
            Left            =   -74760
            TabIndex        =   42
            Top             =   1320
            Width           =   3550
            _ExtentX        =   6271
            _ExtentY        =   3889
            _LayoutType     =   4
            _RowHeight      =   -2147483647
            _WasPersistedAsPixels=   0
            Columns(0)._VlistStyle=   0
            Columns(0)._MaxComboItems=   5
            Columns(0).Caption=   "Data"
            Columns(0).DataField=   ""
            Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(1)._VlistStyle=   0
            Columns(1)._MaxComboItems=   5
            Columns(1).Caption=   "Reajuste"
            Columns(1).DataField=   ""
            Columns(1).NumberFormat=   "Standard"
            Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns.Count   =   2
            Splits(0)._UserFlags=   0
            Splits(0).RecordSelectorWidth=   688
            Splits(0).DividerColor=   14215660
            Splits(0).SpringMode=   0   'False
            Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
            Splits(0)._ColumnProps(0)=   "Columns.Count=2"
            Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
            Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
            Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
            Splits(0)._ColumnProps(4)=   "Column(0)._ColStyle=8708"
            Splits(0)._ColumnProps(5)=   "Column(0).Order=1"
            Splits(0)._ColumnProps(6)=   "Column(1).Width=2725"
            Splits(0)._ColumnProps(7)=   "Column(1).DividerColor=0"
            Splits(0)._ColumnProps(8)=   "Column(1)._WidthInPix=2646"
            Splits(0)._ColumnProps(9)=   "Column(1)._ColStyle=514"
            Splits(0)._ColumnProps(10)=   "Column(1).Order=2"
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
            HeadLines       =   1
            FootLines       =   1
            MultipleLines   =   0
            CellTipsWidth   =   0
            DeadAreaBackColor=   14215660
            RowDividerColor =   14215660
            RowSubDividerColor=   14215660
            DirectionAfterEnter=   1
            MaxRows         =   250000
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
            _StyleDefs(24)  =   "Splits(0).Style:id=13,.parent=1"
            _StyleDefs(25)  =   "Splits(0).CaptionStyle:id=22,.parent=4"
            _StyleDefs(26)  =   "Splits(0).HeadingStyle:id=14,.parent=2,.alignment=2"
            _StyleDefs(27)  =   "Splits(0).FooterStyle:id=15,.parent=3"
            _StyleDefs(28)  =   "Splits(0).InactiveStyle:id=16,.parent=5"
            _StyleDefs(29)  =   "Splits(0).SelectedStyle:id=18,.parent=6"
            _StyleDefs(30)  =   "Splits(0).EditorStyle:id=17,.parent=7"
            _StyleDefs(31)  =   "Splits(0).HighlightRowStyle:id=19,.parent=8"
            _StyleDefs(32)  =   "Splits(0).EvenRowStyle:id=20,.parent=9"
            _StyleDefs(33)  =   "Splits(0).OddRowStyle:id=21,.parent=10"
            _StyleDefs(34)  =   "Splits(0).RecordSelectorStyle:id=23,.parent=11"
            _StyleDefs(35)  =   "Splits(0).FilterBarStyle:id=24,.parent=12"
            _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=28,.parent=13,.locked=-1"
            _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=14,.bold=0,.fontsize=825"
            _StyleDefs(38)  =   ":id=25,.italic=0,.underline=0,.strikethrough=0,.charset=0"
            _StyleDefs(39)  =   ":id=25,.fontname=MS Sans Serif"
            _StyleDefs(40)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=15"
            _StyleDefs(41)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=17"
            _StyleDefs(42)  =   "Splits(0).Columns(1).Style:id=32,.parent=13,.alignment=1"
            _StyleDefs(43)  =   "Splits(0).Columns(1).HeadingStyle:id=29,.parent=14"
            _StyleDefs(44)  =   "Splits(0).Columns(1).FooterStyle:id=30,.parent=15"
            _StyleDefs(45)  =   "Splits(0).Columns(1).EditorStyle:id=31,.parent=17,.alignment=1"
            _StyleDefs(46)  =   "Named:id=33:Normal"
            _StyleDefs(47)  =   ":id=33,.parent=0"
            _StyleDefs(48)  =   "Named:id=34:Heading"
            _StyleDefs(49)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(50)  =   ":id=34,.wraptext=-1"
            _StyleDefs(51)  =   "Named:id=35:Footing"
            _StyleDefs(52)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(53)  =   "Named:id=36:Selected"
            _StyleDefs(54)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
            _StyleDefs(55)  =   "Named:id=37:Caption"
            _StyleDefs(56)  =   ":id=37,.parent=34,.alignment=2"
            _StyleDefs(57)  =   "Named:id=38:HighlightRow"
            _StyleDefs(58)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
            _StyleDefs(59)  =   "Named:id=39:EvenRow"
            _StyleDefs(60)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
            _StyleDefs(61)  =   "Named:id=40:OddRow"
            _StyleDefs(62)  =   ":id=40,.parent=33"
            _StyleDefs(63)  =   "Named:id=41:RecordSelector"
            _StyleDefs(64)  =   ":id=41,.parent=34"
            _StyleDefs(65)  =   "Named:id=42:FilterBar"
            _StyleDefs(66)  =   ":id=42,.parent=33"
         End
         Begin MSComCtl2.DTPicker dtpDataReajuste 
            Height          =   315
            Left            =   -73605
            TabIndex        =   43
            Top             =   480
            Width           =   1440
            _ExtentX        =   2540
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   116457473
            CurrentDate     =   37603
         End
         Begin MSComCtl2.DTPicker dtpBaseReajuste 
            Height          =   315
            Left            =   8290
            TabIndex        =   44
            Top             =   4720
            Width           =   1440
            _ExtentX        =   2540
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   116457473
            CurrentDate     =   37603
         End
         Begin Threed.SSPanel TxtArquivoBM 
            DataField       =   "Logomarca"
            DataSource      =   "DataPadroes"
            Height          =   375
            Left            =   1920
            TabIndex        =   45
            Top             =   6120
            Width           =   5655
            _Version        =   65536
            _ExtentX        =   9966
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
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            Caption         =   "Prazo Vencimento:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   120
            TabIndex        =   72
            Top             =   5280
            Width           =   1695
         End
         Begin VB.Label LblObservacao 
            Alignment       =   1  'Right Justify
            Caption         =   "Observação:"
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
            Left            =   720
            TabIndex        =   70
            Top             =   2400
            Width           =   1155
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            Caption         =   "Status:"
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
            Left            =   1080
            TabIndex        =   65
            Top             =   5640
            Width           =   795
         End
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            Caption         =   "Valor Contrato:"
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
            TabIndex        =   63
            Top             =   4200
            Width           =   1755
         End
         Begin VB.Label LblNomeFantasia 
            Alignment       =   1  'Right Justify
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
            Height          =   315
            Left            =   780
            TabIndex        =   62
            Top             =   950
            Width           =   1095
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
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
            Height          =   255
            Left            =   960
            TabIndex        =   61
            Top             =   1450
            Width           =   915
         End
         Begin VB.Label LblProposta 
            Alignment       =   1  'Right Justify
            Caption         =   "Nº Proposta:"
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
            Left            =   4680
            TabIndex        =   60
            Top             =   480
            Width           =   1200
         End
         Begin VB.Label LblContrato 
            Alignment       =   1  'Right Justify
            Caption         =   "Contrato:"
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
            Left            =   960
            TabIndex        =   59
            Top             =   480
            Width           =   915
         End
         Begin VB.Label lblTipoAditivo 
            Caption         =   "Tipo de Aditivo"
            Height          =   255
            Left            =   -74880
            TabIndex        =   58
            Top             =   840
            Width           =   1095
         End
         Begin VB.Label Label9 
            Caption         =   "Valor Aditivo:"
            Height          =   255
            Left            =   -74880
            TabIndex        =   57
            Top             =   1260
            Width           =   1155
         End
         Begin VB.Label Label10 
            Caption         =   "Prazo:"
            Height          =   255
            Left            =   -74880
            TabIndex        =   56
            Top             =   1665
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
            Left            =   -71835
            TabIndex        =   55
            Top             =   1665
            Width           =   330
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            Caption         =   "Valor Global:"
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
            Left            =   4080
            TabIndex        =   54
            Top             =   4200
            Width           =   1155
         End
         Begin VB.Label lblValorGlobal 
            Alignment       =   1  'Right Justify
            Caption         =   "0,00"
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
            Left            =   5400
            TabIndex        =   53
            Top             =   4200
            Width           =   1695
         End
         Begin VB.Label Label11 
            Caption         =   "Número:"
            Height          =   255
            Left            =   -74880
            TabIndex        =   52
            Top             =   480
            Width           =   1095
         End
         Begin VB.Label lblReajusteAcumulado 
            Caption         =   "0,00%"
            Height          =   255
            Left            =   -72720
            TabIndex        =   51
            Top             =   3600
            Width           =   1695
         End
         Begin VB.Label Label6 
            Caption         =   "Reajuste Acumulado:"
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
            Left            =   -74760
            TabIndex        =   50
            Top             =   3600
            Width           =   1935
         End
         Begin VB.Label lblDataReajuste 
            Caption         =   "Data:"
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
            Left            =   -74160
            TabIndex        =   49
            Top             =   480
            Width           =   495
         End
         Begin VB.Label lblReajuste 
            Caption         =   "Reajuste(%):"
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
            Left            =   -74760
            TabIndex        =   48
            Top             =   960
            Width           =   1095
         End
         Begin VB.Label lblDataBaseReajuste 
            Caption         =   "Data Base Reajuste:"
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
            Left            =   6480
            TabIndex        =   47
            Top             =   4720
            Width           =   1815
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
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
            Left            =   1080
            TabIndex        =   46
            Top             =   6120
            Width           =   795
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
         Left            =   8160
         TabIndex        =   13
         Top             =   7200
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
         Left            =   9240
         TabIndex        =   14
         Top             =   7200
         Width           =   975
      End
      Begin MSAdodcLib.Adodc DatFornecedor 
         Height          =   330
         Left            =   1560
         Top             =   7200
         Visible         =   0   'False
         Width           =   1200
         _ExtentX        =   2117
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
         Caption         =   "DatFornecedor"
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
      Begin MSComDlg.CommonDialog DlgAbrirFigura 
         Left            =   120
         Top             =   7080
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
         FileName        =   "*.pdf"
      End
   End
   Begin TrueOleDBGrid70.TDBGrid TDBGrid1 
      Bindings        =   "TelaContratos.frx":0070
      Height          =   3690
      Left            =   0
      TabIndex        =   11
      Top             =   120
      Width           =   9285
      _ExtentX        =   16378
      _ExtentY        =   6509
      _LayoutType     =   4
      _RowHeight      =   27
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Contrato"
      Columns(0).DataField=   "cocm_tx_Contrato"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Proposta"
      Columns(1).DataField=   "cocm_tx_Proposta"
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Fornecedor"
      Columns(2).DataField=   "focl_tx_RazaoSocial"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Descrição"
      Columns(3).DataField=   "cocm_tx_Descricao"
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "Valor"
      Columns(4).DataField=   "cocm_vl_valor"
      Columns(4).NumberFormat=   "Standard"
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).Caption=   "Aditivos"
      Columns(5).DataField=   "cocm_vl_aditivos"
      Columns(5).NumberFormat=   "Standard"
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   0
      Columns(6)._MaxComboItems=   5
      Columns(6).Caption=   "Valor + Aditivos"
      Columns(6).DataField=   "cocm_vl_global"
      Columns(6).NumberFormat=   "Standard"
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(7)._VlistStyle=   0
      Columns(7)._MaxComboItems=   5
      Columns(7).Caption=   "Início"
      Columns(7).DataField=   "cocm_dt_inicio"
      Columns(7).NumberFormat=   "dd/MM/yy"
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(8)._VlistStyle=   0
      Columns(8)._MaxComboItems=   5
      Columns(8).Caption=   "Fim"
      Columns(8).DataField=   "cocm_dt_fim"
      Columns(8).NumberFormat=   "dd/MM/yy"
      Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(9)._VlistStyle=   0
      Columns(9)._MaxComboItems=   5
      Columns(9).Caption=   "Fim/Fim Aditivos"
      Columns(9).DataField=   "cocm_dt_fimaditivos"
      Columns(9).NumberFormat=   "dd/MM/yy"
      Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(10)._VlistStyle=   0
      Columns(10)._MaxComboItems=   5
      Columns(10).Caption=   "Vencido"
      Columns(10).DataField=   "Vencido"
      Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(11)._VlistStyle=   0
      Columns(11)._MaxComboItems=   5
      Columns(11).Caption=   "Data Base Reajuste"
      Columns(11).DataField=   "cocm_dt_baseReajuste"
      Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(12)._VlistStyle=   0
      Columns(12)._MaxComboItems=   5
      Columns(12).Caption=   "Status"
      Columns(12).DataField=   "cocm_bl_Status"
      Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(13)._VlistStyle=   0
      Columns(13)._MaxComboItems=   5
      Columns(13).Caption=   "Possui Anexo?"
      Columns(13).DataField=   "PossuiAnexo"
      Columns(13)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   14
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
      Splits(0)._ColumnProps(0)=   "Columns.Count=14"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=2699"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2619"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=528"
      Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
      Splits(0)._ColumnProps(7)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(8)=   "Column(1).Width=2725"
      Splits(0)._ColumnProps(9)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(10)=   "Column(1)._WidthInPix=2646"
      Splits(0)._ColumnProps(11)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(12)=   "Column(1)._ColStyle=528"
      Splits(0)._ColumnProps(13)=   "Column(1).WrapText=1"
      Splits(0)._ColumnProps(14)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(15)=   "Column(2).Width=7117"
      Splits(0)._ColumnProps(16)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(17)=   "Column(2)._WidthInPix=7038"
      Splits(0)._ColumnProps(18)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(19)=   "Column(2)._ColStyle=528"
      Splits(0)._ColumnProps(20)=   "Column(2).WrapText=1"
      Splits(0)._ColumnProps(21)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(22)=   "Column(3).Width=7938"
      Splits(0)._ColumnProps(23)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(24)=   "Column(3)._WidthInPix=7858"
      Splits(0)._ColumnProps(25)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(26)=   "Column(3)._ColStyle=528"
      Splits(0)._ColumnProps(27)=   "Column(3).WrapText=1"
      Splits(0)._ColumnProps(28)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(29)=   "Column(3)._MinWidth=49"
      Splits(0)._ColumnProps(30)=   "Column(4).Width=2884"
      Splits(0)._ColumnProps(31)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(32)=   "Column(4)._WidthInPix=2805"
      Splits(0)._ColumnProps(33)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(34)=   "Column(4)._ColStyle=530"
      Splits(0)._ColumnProps(35)=   "Column(4).WrapText=1"
      Splits(0)._ColumnProps(36)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(37)=   "Column(5).Width=2725"
      Splits(0)._ColumnProps(38)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(39)=   "Column(5)._WidthInPix=2646"
      Splits(0)._ColumnProps(40)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(41)=   "Column(5)._ColStyle=18"
      Splits(0)._ColumnProps(42)=   "Column(5).WrapText=1"
      Splits(0)._ColumnProps(43)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(44)=   "Column(6).Width=2725"
      Splits(0)._ColumnProps(45)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(46)=   "Column(6)._WidthInPix=2646"
      Splits(0)._ColumnProps(47)=   "Column(6)._EditAlways=0"
      Splits(0)._ColumnProps(48)=   "Column(6)._ColStyle=18"
      Splits(0)._ColumnProps(49)=   "Column(6).WrapText=1"
      Splits(0)._ColumnProps(50)=   "Column(6).Order=7"
      Splits(0)._ColumnProps(51)=   "Column(7).Width=2275"
      Splits(0)._ColumnProps(52)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(53)=   "Column(7)._WidthInPix=2196"
      Splits(0)._ColumnProps(54)=   "Column(7)._EditAlways=0"
      Splits(0)._ColumnProps(55)=   "Column(7)._ColStyle=529"
      Splits(0)._ColumnProps(56)=   "Column(7).WrapText=1"
      Splits(0)._ColumnProps(57)=   "Column(7).Order=8"
      Splits(0)._ColumnProps(58)=   "Column(8).Width=2275"
      Splits(0)._ColumnProps(59)=   "Column(8).DividerColor=0"
      Splits(0)._ColumnProps(60)=   "Column(8)._WidthInPix=2196"
      Splits(0)._ColumnProps(61)=   "Column(8)._EditAlways=0"
      Splits(0)._ColumnProps(62)=   "Column(8)._ColStyle=529"
      Splits(0)._ColumnProps(63)=   "Column(8).WrapText=1"
      Splits(0)._ColumnProps(64)=   "Column(8).Order=9"
      Splits(0)._ColumnProps(65)=   "Column(9).Width=2725"
      Splits(0)._ColumnProps(66)=   "Column(9).DividerColor=0"
      Splits(0)._ColumnProps(67)=   "Column(9)._WidthInPix=2646"
      Splits(0)._ColumnProps(68)=   "Column(9)._EditAlways=0"
      Splits(0)._ColumnProps(69)=   "Column(9)._ColStyle=20"
      Splits(0)._ColumnProps(70)=   "Column(9).WrapText=1"
      Splits(0)._ColumnProps(71)=   "Column(9).Order=10"
      Splits(0)._ColumnProps(72)=   "Column(10).Width=2725"
      Splits(0)._ColumnProps(73)=   "Column(10).DividerColor=0"
      Splits(0)._ColumnProps(74)=   "Column(10)._WidthInPix=2646"
      Splits(0)._ColumnProps(75)=   "Column(10)._EditAlways=0"
      Splits(0)._ColumnProps(76)=   "Column(10)._ColStyle=17"
      Splits(0)._ColumnProps(77)=   "Column(10).WrapText=1"
      Splits(0)._ColumnProps(78)=   "Column(10).Order=11"
      Splits(0)._ColumnProps(79)=   "Column(11).Width=1773"
      Splits(0)._ColumnProps(80)=   "Column(11).DividerColor=0"
      Splits(0)._ColumnProps(81)=   "Column(11)._WidthInPix=1693"
      Splits(0)._ColumnProps(82)=   "Column(11)._EditAlways=0"
      Splits(0)._ColumnProps(83)=   "Column(11)._ColStyle=20"
      Splits(0)._ColumnProps(84)=   "Column(11).WrapText=1"
      Splits(0)._ColumnProps(85)=   "Column(11).Order=12"
      Splits(0)._ColumnProps(86)=   "Column(12).Width=2725"
      Splits(0)._ColumnProps(87)=   "Column(12).DividerColor=0"
      Splits(0)._ColumnProps(88)=   "Column(12)._WidthInPix=2646"
      Splits(0)._ColumnProps(89)=   "Column(12)._EditAlways=0"
      Splits(0)._ColumnProps(90)=   "Column(12)._ColStyle=20"
      Splits(0)._ColumnProps(91)=   "Column(12).WrapText=1"
      Splits(0)._ColumnProps(92)=   "Column(12).Order=13"
      Splits(0)._ColumnProps(93)=   "Column(13).Width=185"
      Splits(0)._ColumnProps(94)=   "Column(13).DividerColor=0"
      Splits(0)._ColumnProps(95)=   "Column(13)._WidthInPix=106"
      Splits(0)._ColumnProps(96)=   "Column(13)._EditAlways=0"
      Splits(0)._ColumnProps(97)=   "Column(13)._ColStyle=17"
      Splits(0)._ColumnProps(98)=   "Column(13).WrapText=1"
      Splits(0)._ColumnProps(99)=   "Column(13).Order=14"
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
      _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=54,.parent=13,.alignment=0"
      _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=51,.parent=14,.alignment=2"
      _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=52,.parent=15"
      _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=53,.parent=17"
      _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=50,.parent=13,.alignment=0"
      _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=47,.parent=14,.alignment=2"
      _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=48,.parent=15"
      _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=49,.parent=17"
      _StyleDefs(44)  =   "Splits(0).Columns(2).Style:id=46,.parent=13,.alignment=0"
      _StyleDefs(45)  =   "Splits(0).Columns(2).HeadingStyle:id=43,.parent=14,.alignment=2"
      _StyleDefs(46)  =   "Splits(0).Columns(2).FooterStyle:id=44,.parent=15"
      _StyleDefs(47)  =   "Splits(0).Columns(2).EditorStyle:id=45,.parent=17"
      _StyleDefs(48)  =   "Splits(0).Columns(3).Style:id=28,.parent=13,.alignment=0"
      _StyleDefs(49)  =   "Splits(0).Columns(3).HeadingStyle:id=25,.parent=14,.alignment=2"
      _StyleDefs(50)  =   "Splits(0).Columns(3).FooterStyle:id=26,.parent=15"
      _StyleDefs(51)  =   "Splits(0).Columns(3).EditorStyle:id=27,.parent=17"
      _StyleDefs(52)  =   "Splits(0).Columns(4).Style:id=32,.parent=13,.alignment=1"
      _StyleDefs(53)  =   "Splits(0).Columns(4).HeadingStyle:id=29,.parent=14,.alignment=2"
      _StyleDefs(54)  =   "Splits(0).Columns(4).FooterStyle:id=30,.parent=15"
      _StyleDefs(55)  =   "Splits(0).Columns(4).EditorStyle:id=31,.parent=17"
      _StyleDefs(56)  =   "Splits(0).Columns(5).Style:id=90,.parent=13,.alignment=1"
      _StyleDefs(57)  =   "Splits(0).Columns(5).HeadingStyle:id=87,.parent=14"
      _StyleDefs(58)  =   "Splits(0).Columns(5).FooterStyle:id=88,.parent=15"
      _StyleDefs(59)  =   "Splits(0).Columns(5).EditorStyle:id=89,.parent=17"
      _StyleDefs(60)  =   "Splits(0).Columns(6).Style:id=94,.parent=13,.alignment=1"
      _StyleDefs(61)  =   "Splits(0).Columns(6).HeadingStyle:id=91,.parent=14"
      _StyleDefs(62)  =   "Splits(0).Columns(6).FooterStyle:id=92,.parent=15"
      _StyleDefs(63)  =   "Splits(0).Columns(6).EditorStyle:id=93,.parent=17"
      _StyleDefs(64)  =   "Splits(0).Columns(7).Style:id=58,.parent=13,.alignment=2"
      _StyleDefs(65)  =   "Splits(0).Columns(7).HeadingStyle:id=55,.parent=14,.alignment=2"
      _StyleDefs(66)  =   "Splits(0).Columns(7).FooterStyle:id=56,.parent=15"
      _StyleDefs(67)  =   "Splits(0).Columns(7).EditorStyle:id=57,.parent=17"
      _StyleDefs(68)  =   "Splits(0).Columns(8).Style:id=62,.parent=13,.alignment=2"
      _StyleDefs(69)  =   "Splits(0).Columns(8).HeadingStyle:id=59,.parent=14,.alignment=2"
      _StyleDefs(70)  =   "Splits(0).Columns(8).FooterStyle:id=60,.parent=15"
      _StyleDefs(71)  =   "Splits(0).Columns(8).EditorStyle:id=61,.parent=17"
      _StyleDefs(72)  =   "Splits(0).Columns(9).Style:id=98,.parent=13"
      _StyleDefs(73)  =   "Splits(0).Columns(9).HeadingStyle:id=95,.parent=14"
      _StyleDefs(74)  =   "Splits(0).Columns(9).FooterStyle:id=96,.parent=15"
      _StyleDefs(75)  =   "Splits(0).Columns(9).EditorStyle:id=97,.parent=17"
      _StyleDefs(76)  =   "Splits(0).Columns(10).Style:id=70,.parent=13,.alignment=2"
      _StyleDefs(77)  =   "Splits(0).Columns(10).HeadingStyle:id=67,.parent=14"
      _StyleDefs(78)  =   "Splits(0).Columns(10).FooterStyle:id=68,.parent=15"
      _StyleDefs(79)  =   "Splits(0).Columns(10).EditorStyle:id=69,.parent=17"
      _StyleDefs(80)  =   "Splits(0).Columns(11).Style:id=66,.parent=13"
      _StyleDefs(81)  =   "Splits(0).Columns(11).HeadingStyle:id=63,.parent=14"
      _StyleDefs(82)  =   "Splits(0).Columns(11).FooterStyle:id=64,.parent=15"
      _StyleDefs(83)  =   "Splits(0).Columns(11).EditorStyle:id=65,.parent=17"
      _StyleDefs(84)  =   "Splits(0).Columns(12).Style:id=78,.parent=13"
      _StyleDefs(85)  =   "Splits(0).Columns(12).HeadingStyle:id=75,.parent=14"
      _StyleDefs(86)  =   "Splits(0).Columns(12).FooterStyle:id=76,.parent=15"
      _StyleDefs(87)  =   "Splits(0).Columns(12).EditorStyle:id=77,.parent=17"
      _StyleDefs(88)  =   "Splits(0).Columns(13).Style:id=74,.parent=13,.alignment=2"
      _StyleDefs(89)  =   "Splits(0).Columns(13).HeadingStyle:id=71,.parent=14"
      _StyleDefs(90)  =   "Splits(0).Columns(13).FooterStyle:id=72,.parent=15"
      _StyleDefs(91)  =   "Splits(0).Columns(13).EditorStyle:id=73,.parent=17"
      _StyleDefs(92)  =   "Named:id=33:Normal"
      _StyleDefs(93)  =   ":id=33,.parent=0"
      _StyleDefs(94)  =   "Named:id=34:Heading"
      _StyleDefs(95)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(96)  =   ":id=34,.wraptext=-1"
      _StyleDefs(97)  =   "Named:id=35:Footing"
      _StyleDefs(98)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(99)  =   "Named:id=36:Selected"
      _StyleDefs(100) =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(101) =   "Named:id=37:Caption"
      _StyleDefs(102) =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(103) =   "Named:id=38:HighlightRow"
      _StyleDefs(104) =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(105) =   "Named:id=39:EvenRow"
      _StyleDefs(106) =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(107) =   "Named:id=40:OddRow"
      _StyleDefs(108) =   ":id=40,.parent=33"
      _StyleDefs(109) =   "Named:id=41:RecordSelector"
      _StyleDefs(110) =   ":id=41,.parent=34"
      _StyleDefs(111) =   "Named:id=42:FilterBar"
      _StyleDefs(112) =   ":id=42,.parent=33"
   End
   Begin MSDataListLib.DataCombo cboLocalizar 
      Bindings        =   "TelaContratos.frx":0085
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
      ListField       =   "cocm_tx_Descricao"
      BoundColumn     =   "iden_cd_Projeto"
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
      Left            =   120
      TabIndex        =   7
      Top             =   4500
      Width           =   11865
      _Version        =   65536
      _ExtentX        =   20929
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
      Begin VB.CommandButton CmdItens 
         Caption         =   "&Itens"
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
         Left            =   4590
         TabIndex        =   69
         Top             =   15
         Width           =   1020
      End
      Begin VB.CheckBox ChkVencidos 
         Caption         =   "Vencidos"
         Height          =   315
         Left            =   10680
         TabIndex        =   64
         Top             =   30
         Width           =   975
      End
      Begin VB.CommandButton CmdAditivos 
         Caption         =   "Aditivos"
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
         TabIndex        =   15
         Top             =   15
         Width           =   1020
      End
      Begin VB.CommandButton cmdExport 
         Height          =   330
         Left            =   10080
         Picture         =   "TelaContratos.frx":009A
         Style           =   1  'Graphical
         TabIndex        =   12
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
         Left            =   9000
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
         Left            =   7905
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
         Left            =   6800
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
         Left            =   5700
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
         Left            =   2370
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
         Left            =   1245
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
   Begin VB.Label lblLocalizar 
      Alignment       =   1  'Right Justify
      Caption         =   "Localizar Descrição:"
      ForeColor       =   &H00800000&
      Height          =   255
      Left            =   165
      TabIndex        =   10
      Top             =   4160
      Width           =   2670
   End
End
Attribute VB_Name = "TelaContratos"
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
'****************************  *************************************************************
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


Private Sub GravaVetor(Tabela As String, CamposTabela As String, Tipos As Variant, QtdCampos As Byte, Colunas As Variant, Complemento As String, Vetor As XArray, Grid As TDBGrid)
    Dim Valores As String
    Dim x As Integer, y As Integer
    'Tabela - nome da tabela onde serão inseridos os registros do grid
    'CamposTabela - string simples com os campos na respectiva ordem do grid
    
    'Tipos - vetor simples com os respectivos tipos de dados das colunas do grid
    'N: Número; D: Data; T: Texto
    
    'QtdCampos - quantidade de colunas do grid que serão gravadas
    'Colunas - vetor simples com o índice das respectivas colunas que serão gravadas
    'Complemento - Valores de campos fixos que deseje gravar e não existe no grid para evitar
    'repetição Ex.: Todos os campos possuem o mesmo código de serviço
    
    'Vetor - vetor que será preenchido
    'Grid - grid que será preenchido
    If Vetor(0, 1) <> Empty Then
        If Complemento <> "" Then
            Complemento = ", " & Complemento
        End If
        
        For x = 0 To Vetor.UpperBound(1)
            Valores = ""
            For y = 0 To QtdCampos - 1
                If Valores <> "" Then
                    If Tipos(y) = "N" Then
                        'Valores = Valores & ", " & Str(Vetor(x, Colunas(y)))
                        'Qdo o valor é "" ocorre Type Mismatch com o uso da função Str
                        Valores = Valores & ", " & FunNuloBancoVal(Vetor(x, Colunas(y)))
                    ElseIf Tipos(y) = "T" Then
                        Valores = Valores & ", '" & FunTrataString(Vetor(x, Colunas(y))) & "'"
                    ElseIf Tipos(y) = "D" Then
                        Valores = Valores & "," & FunNuloData(Vetor(x, Colunas(y)), NomeSgbd) & ""
                    End If
                Else
                    If Tipos(y) = "N" Then
                        'Valores = Valores & ", " & Str(Vetor(x, Colunas(y)))
                        'Qdo o valor é "" ocorre Type Mismatch com o uso da função Str
                        Valores = FunNuloBancoVal(Vetor(x, Colunas(y)))
                    ElseIf Tipos(y) = "T" Then
                        Valores = "'" & Vetor(x, Colunas(y)) & "'"
                    ElseIf Tipos(y) = "D" Then
                        Valores = "" & FunNuloData(Vetor(x, Colunas(y)), NomeSgbd) & ""
                    End If
                End If
            Next
    
            Conexao.Execute "INSERT INTO " & Tabela & " (" & CamposTabela & ") VALUES (" & Valores & Complemento & ")"
        Next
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
    
    Set Formulario = TelaContratos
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
    If Area = 2 Then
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

Private Sub ChkVencidos_Click()
    CARREGAGRID
End Sub

Private Sub CmdAditivos_Click()
    TelaAditivos.Show
End Sub

Private Sub CmdAlterar_Click()


    TelaContratos.MousePointer = vbHourglass

    PanBotoes.Enabled = False
    PanContratos.Enabled = True
    PanContratos.Tag = Adodc1.Recordset.Fields("cocm_cd_Codigo")
    PanContratos.Top = (TDBGrid1.Height - PanContratos.Height) / 2
    PanContratos.Left = (TDBGrid1.Width - PanContratos.Width) / 2
    ssDadosContrato.TabEnabled(1) = True
    ssDadosContrato.TabEnabled(2) = True
    PanContratos.Caption = "Alteração de Contrato"
    PanContratos.Visible = True
    TxtContrato.Text = Adodc1.Recordset.Fields("cocm_tx_Contrato")
    TxtProposta.Text = Adodc1.Recordset.Fields("cocm_tx_Proposta")
    CboFornecedor.BoundText = Adodc1.Recordset.Fields("focl_cd_forncli")
    
    TxtDescricao.Text = Adodc1.Recordset.Fields("cocm_tx_descricao")
    TxtObservacao.Text = FunNulo(Adodc1.Recordset.Fields("cocm_tx_Observacao"))
    txtValor.Text = Format(Adodc1.Recordset.Fields("cocm_vl_valor"), "standard")
    DtpInicio.Value = FunNulo(Adodc1.Recordset.Fields("cocm_dt_inicio"))
    DtpFim.Value = FunNulo(Adodc1.Recordset.Fields("cocm_dt_fim"))
    dtpBaseReajuste = FunNulo(Adodc1.Recordset.Fields("cocm_dt_baseReajuste"))
    txtPrazoVencimento.Text = IIf(Not IsNull(Adodc1.Recordset.Fields("cocm_nr_PrazoVenc")), Adodc1.Recordset.Fields("cocm_nr_PrazoVenc"), 0)
    If IsNull(Adodc1.Recordset.Fields("cocm_bl_Status")) Or Adodc1.Recordset.Fields("cocm_bl_Status") = "ATIVO" Then
        'OptAtivo.Value = True
        OptAtivo.Value = True
    Else
        OptInativo.Value = True
    End If
  
    subDesabilitaBotoes
    cboLocalizar.Enabled = False
    TDBGrid1.Enabled = False
    TxtContrato.SetFocus
    TDBGrid1.Refresh
    CmdExcluiAditivo.Enabled = True
  
    optPrazo.Value = True
    dtpInicioAditivo.Enabled = True
    dtpInicioAditivo.Value = Now
    dtpFimAditivo.Enabled = True
    dtpFimAditivo.Value = Now
    txtValorAditivo.Enabled = False
    txtValorAditivo.BackColor = &H8000000F
    ssDadosContrato.Tab = 0
    TxtArquivoBM.Caption = ""
    
    TelaContratos.MousePointer = vbDefault
    
  
    'XGT_SQL = "SELECT adcc_tx_numero, adcc_tx_tipoadtivido, CASE WHEN adcc_tx_tipoadtivido = 'P' THEN 'Prazo' WHEN adcc_tx_tipoadtivido = 'V' THEN 'Valor'  ELSE 'Prazo e Valor' END adcc_tx_descricaoadtivido, adcc_vl_valorglobal, adcc_dt_inicio, adcc_dt_fim FROM AditivosContratosCOMP WHERE cocm_cd_Codigo = " & CStr(Adodc1.Recordset.Fields("cocm_cd_Codigo"))
    'subCarregaVetor XGT_SQL, Array("adcc_tx_numero", "adcc_tx_tipoadtivido", "adcc_tx_descricaoadtivido", "adcc_vl_valorglobal", "adcc_dt_inicio", "adcc_dt_fim"), VFO_ADITIVOS, tdbgAditivo
    
    XGT_SQL = "SELECT recc_dt_reajuste, recc_vl_reajuste FROM ReajustesContratosCOMP WHERE cocm_cd_Codigo = " & CStr(Adodc1.Recordset.Fields("cocm_cd_Codigo")) & " ORDER BY recc_dt_reajuste"
    subCarregaVetor XGT_SQL, Array("recc_dt_reajuste", "recc_vl_reajuste"), VFO_REAJUSTES, tdbgReajustes
       
    'lblValorGlobal.Caption = Format$((CDbl(txtValor.Text) + funSomaColuna(VFO_ADITIVOS, 3)), "##,##0.00")
    lblValorGlobal.Caption = Format$(CDbl(txtValor.Text) + CDbl(IIf(Not IsNull(Adodc1.Recordset.Fields("cocm_vl_aditivos")), Adodc1.Recordset.Fields("cocm_vl_aditivos"), 0)), "##,##0.00")
    
    SomaPercentual
    
    
End Sub



Private Sub CmdCancelar_Click()
  If Not FunTabelaVazia(Adodc1) Then Adodc1.Recordset.CancelUpdate
  PanBotoes.Enabled = True
  PanContratos.Visible = False
  subHabilitaBotoes
  CmdConfirmar.Caption = "Confirmar"
  cboLocalizar.Enabled = True
  'subLimpaVetor VFO_ADITIVOS, tdbgAditivo
  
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
    Dim AchouContrato As Boolean
  
  On Error GoTo MostraErro
  
  'verificar preenchimento dos campos obrigatórios
  If TxtContrato.Text = "" Then
    MsgBox "O preenchimento do Nº do contratos é obrigatório.", vbCritical + vbOKOnly, "ATENÇÃO"
    Exit Sub
  End If
  If TxtProposta.Text = "" Then
    MsgBox "O preenchimento do Nº da Proposta é obrigatório.", vbCritical + vbOKOnly, "ATENÇÃO"
    Exit Sub
  End If
  If CboFornecedor.Text = "" Then
    MsgBox "O preenchimento do Cliente é obrigatório.", vbCritical + vbOKOnly, "ATENÇÃO"
    Exit Sub
  End If
  If TxtDescricao.Text = "" Then
    MsgBox "O preenchimento da Descrição é obrigatório.", vbCritical + vbOKOnly, "ATENÇÃO"
    Exit Sub
  End If
  If txtValor.Text = "" Then
    MsgBox "O preenchimento do Valor é obrigatório.", vbCritical + vbOKOnly, "ATENÇÃO"
    Exit Sub
  End If
  If txtPrazoVencimento.Text = "" Then
    MsgBox "O preenchimento do Prazo do vencimento é obrigatório.", vbCritical + vbOKOnly, "ATENÇÃO"
    Exit Sub
  End If
   If Not Adodc1.Recordset.EOF Then
    Adodc1.Recordset.MoveFirst
   End If
   
   While Not Adodc1.Recordset.EOF
    If PanContratos.Tag = "I" And CboFornecedor.BoundText = Adodc1.Recordset.Fields("focl_cd_forncli").Value And TxtContrato.Text = Adodc1.Recordset.Fields("cocm_tx_Contrato").Value Then
     AchouContrato = True
    End If
    Adodc1.Recordset.MoveNext
   Wend
   
   If AchouContrato Then
    MsgBox "O fornecedor selecionado já possui esse número de contrato.", vbInformation + vbOKOnly, "ATENÇÃO"
    Exit Sub
   End If
      
  
  'inicia a gravação / alteração
  'Conexao.BeginTrans
  If PanContratos.Tag = "I" Then
'        XLT_SQL = "INSERT INTO ContratosCOMP "
'        XLT_SQL = XLT_SQL & "( cocm_tx_Contrato,  cocm_tx_Proposta,  focl_cd_forncli,  cocm_tx_Descricao,  cocm_vl_valor, cocm_dt_inicio,  cocm_dt_fim,  empr_cd_empresa, cocm_dt_baseReajuste, cocm_bl_Status) "
'        XLT_SQL = XLT_SQL & "VALUES"
'        XLT_SQL = XLT_SQL & "(@cocm_tx_Contrato, @cocm_tx_Proposta, @focl_cd_forncli, @cocm_tx_Descricao, @cocm_vl_valor, @cocm_dt_inicio, @cocm_dt_fim, @empr_cd_empresa, @cocm_dt_baseReajuste, @cocm_bl_Status) "
       Set XLO_RS = New ADODB.Recordset
       SubQOpenRecordset XLO_RS, "SELECT * FROM ContratosCOMP WHERE cocm_cd_Codigo = " & -1, Dinamico
       XLO_RS.AddNew
    
       XLO_RS!cocm_tx_Proposta = Trim(TxtProposta.Text)
       XLO_RS!cocm_tx_Contrato = Trim(TxtContrato.Text)
       XLO_RS!cocm_tx_Descricao = Trim(TxtDescricao.Text)
       XLO_RS!cocm_tx_Observacao = Trim(TxtObservacao.Text)
       XLO_RS!cocm_vl_valor = FunTrataFloat(txtValor.Text)
       XLO_RS!cocm_dt_inicio = IIf(IsDate(DtpInicio.Value), Format(DtpInicio.Value, "dd/MM/yyyy"), Null)
       XLO_RS!cocm_dt_fim = IIf(IsDate(DtpFim.Value), Format(DtpFim.Value, "dd/MM/yyyy"), Null)
       XLO_RS!focl_cd_forncli = CboFornecedor.BoundText
       XLO_RS!empr_cd_empresa = Str(PCodEmpresa)
       XLO_RS!cocm_dt_baseReajuste = IIf(IsDate(dtpBaseReajuste.Value), Format(dtpBaseReajuste.Value, "dd/MM/yyyy"), Null)
       XLO_RS!cocm_nr_PrazoVenc = txtPrazoVencimento.Text
       If OptAtivo.Value = True Then
          XLO_RS!cocm_bl_Status = 1
       Else
          XLO_RS!cocm_bl_Status = 0
       End If
       
       
        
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
                     XLO_RS("cocm_im_anexo").AppendChunk bytes()
                 Next block_num
                
                 If left_over > 0 Then
                     ReDim bytes(left_over)
                     Get #file_num, , bytes()
                     XLO_RS("cocm_im_anexo").AppendChunk bytes()
                 End If
                 
                 XLO_RS!cocm_tx_possuiAnexo = "S"
                 Close #file_num
             End If
         End If
            
         XLO_RS.Update
        
        MdiPrincipal.BarraStatus.Panels(3).Text = CStr((Adodc1.Recordset.RecordCount + 1)) & "/" & CStr((Adodc1.Recordset.RecordCount + 1))
  Else    'Alteração
  
'        XLT_SQL = "UPDATE ContratosCOMP SET "
'        XLT_SQL = XLT_SQL & "cocm_tx_Contrato = @cocm_tx_Contrato, "
'        XLT_SQL = XLT_SQL & "cocm_tx_Proposta = @cocm_tx_Proposta, "
'        XLT_SQL = XLT_SQL & "focl_cd_forncli = @focl_cd_forncli, "
'        XLT_SQL = XLT_SQL & "cocm_tx_Descricao = @cocm_tx_Descricao, "
'        XLT_SQL = XLT_SQL & "cocm_vl_valor = @cocm_vl_valor, "
'        XLT_SQL = XLT_SQL & "cocm_dt_inicio = @cocm_dt_inicio, "
'        XLT_SQL = XLT_SQL & "cocm_dt_fim = @cocm_dt_fim, "
'        XLT_SQL = XLT_SQL & "cocm_dt_baseReajuste = @cocm_dt_baseReajuste, "
'        XLT_SQL = XLT_SQL & "cocm_bl_Status = @cocm_bl_Status "
'        XLT_SQL = XLT_SQL & "WHERE cocm_cd_Codigo = " & PanContratos.Tag
        
        SubQOpenRecordset XLO_RS, "SELECT * FROM ContratosCOMP WHERE cocm_cd_codigo = " & PanContratos.Tag, Dinamico
        XLO_RS!cocm_tx_Proposta = Trim(TxtProposta.Text)
        XLO_RS!cocm_tx_Contrato = Trim(TxtContrato.Text)
        XLO_RS!cocm_tx_Descricao = Trim(TxtDescricao.Text)
        XLO_RS!cocm_tx_Observacao = Trim(TxtObservacao.Text)
'        XLO_RS!cocm_vl_valor = FunTrataFloat(txtValor.Text)
        XLO_RS!cocm_vl_valor = txtValor.Text
        XLO_RS!cocm_dt_inicio = IIf(IsDate(DtpInicio.Value), DtpInicio.Value, Null)
        XLO_RS!cocm_dt_fim = IIf(IsDate(DtpFim.Value), DtpFim.Value, Null)
        XLO_RS!focl_cd_forncli = CboFornecedor.BoundText
        XLO_RS!empr_cd_empresa = Str(PCodEmpresa)
        XLO_RS!cocm_dt_baseReajuste = IIf(IsDate(dtpBaseReajuste.Value), dtpBaseReajuste.Value, Null)
        XLO_RS!cocm_nr_PrazoVenc = txtPrazoVencimento.Text
        If OptAtivo.Value = True Then
            XLO_RS!cocm_bl_Status = 1
        Else
            XLO_RS!cocm_bl_Status = 0
        End If
       
        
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
                     XLO_RS("cocm_im_anexo").AppendChunk bytes()
                 Next block_num
                
                 If left_over > 0 Then
                     ReDim bytes(left_over)
                     Get #file_num, , bytes()
                     XLO_RS("cocm_im_anexo").AppendChunk bytes()
                 End If
                 
                 XLO_RS!cocm_tx_possuiAnexo = "S"
                
                 Close #file_num
             End If
         End If

        XLO_RS.Update
        
        'Conexao.Execute "DELETE FROM AditivosContratosCOMP WHERE cocm_cd_codigo = " & CStr(Adodc1.Recordset.Fields("cocm_cd_Codigo"))
        Conexao.Execute "DELETE FROM ReajustesContratosCOMP WHERE cocm_cd_codigo = " & PanContratos.Tag
        
        'GravaVetor "AditivosContratosCOMP", "adcc_tx_numero, adcc_tx_tipoadtivido, adcc_vl_valorglobal, adcc_dt_inicio, adcc_dt_fim, cocm_cd_codigo", Array("T", "T", "N", "D", "D"), 5, Array(0, 1, 3, 4, 5), "" & Adodc1.Recordset.Fields("cocm_cd_Codigo") & "", VFO_ADITIVOS, tdbgAditivo
        GravaVetor "ReajustesContratosCOMP", "recc_dt_reajuste, recc_vl_reajuste, cocm_cd_codigo", Array("D", "N"), 2, Array(0, 1), "" & PanContratos.Tag & "", VFO_REAJUSTES, tdbgReajustes
    
  End If
  
'  XLT_SQL = Replace(XLT_SQL, "@empr_cd_empresa", CStr(PCodEmpresa))
'  XLT_SQL = Replace(XLT_SQL, "@cocm_tx_Contrato", "'" & TxtContrato.Text & "'")
'  XLT_SQL = Replace(XLT_SQL, "@cocm_tx_Proposta", "'" & TxtProposta.Text & "'")
'  XLT_SQL = Replace(XLT_SQL, "@focl_cd_forncli", CboFornecedor.BoundText)
'  XLT_SQL = Replace(XLT_SQL, "@cocm_tx_Descricao", "'" & TxtDescricao.Text & "'")
'  XLT_SQL = Replace(XLT_SQL, "@cocm_vl_valor", FunTrataFloat(txtValor.Text))
'  XLT_SQL = Replace(XLT_SQL, "@cocm_dt_inicio", FunNuloData(dtpInicio.Value, NomeSgbd))
'  XLT_SQL = Replace(XLT_SQL, "@cocm_dt_fim", FunNuloData(dtpFim.Value, NomeSgbd))
'  XLT_SQL = Replace(XLT_SQL, "@cocm_dt_baseReajuste", FunNuloData(dtpBaseReajuste.Value, NomeSgbd))
'
  'Conexao.Execute XLT_SQL
        
 ' Conexao.CommitTrans
  
  PanContratos.Visible = False
  PanContratos.Enabled = False
  PanBotoes.Enabled = True
  subHabilitaBotoes
   
  cboLocalizar.Enabled = True
  subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
   
  If PanContratos.Tag <> "I" Then
    cboLocalizar.BoundText = PanContratos.Tag
    Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
  End If
  TDBGrid1.Enabled = True
  TDBGrid1.SetFocus
  Exit Sub
  
  'VFO_ADITIVOS.Clear
  'tdbgAditivo.Array = VFO_ADITIVOS

  VFO_REAJUSTES.Clear
  tdbgReajustes.Array = VFO_REAJUSTES
   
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
  
  'CarregaGrid
  
  TelaContratos.Adodc1.Refresh
  
  Resume Next
 
End Sub

Private Sub CmdExcluiAditivo_Click()
        On Error GoTo TrataErro
    
        tdbgAditivo.Enabled = False
        If MsgBox("Confirma Remoção do Registro ?", vbYesNo + vbCritical, "CUIDADO") = vbYes Then 'Confirma exclusão
           subRemoveRegistroVetor VFO_ADITIVOS, tdbgAditivo
           If VFO_ADITIVOS(0, 0) <> Empty Then
                lblValorGlobal.Caption = Format$((CDbl(txtValor.Text) + funSomaColuna(VFO_ADITIVOS, 3)), "##,##0.00")
                CmdExcluiAditivo.Enabled = True
            Else
                CmdExcluiAditivo.Enabled = False
            End If
           lblValorGlobal.Caption = Format$((CDbl(txtValor.Text) + funSomaColuna(VFO_ADITIVOS, 3)), "##,##0.00")
           tdbgAditivo.Enabled = True
        End If
    
    Exit Sub
TrataErro:
    MsgBox "Erro. Entre em contato com o suporte", vbCritical, "Erro"
End Sub

Private Sub CmdExcluirReajuste_Click()
  On Error GoTo TrataErro
        tdbgReajustes.Enabled = False
        If MsgBox("Confirma Remoção do Registro?", vbYesNo + vbInformation, "CUIDADO") = vbYes Then 'Confirma exclusão
           subRemoveRegistroVetor VFO_REAJUSTES, tdbgReajustes
           If VFO_REAJUSTES(0, 0) <> Empty Then
                CmdExcluiAditivo.Enabled = True
            Else
                CmdExcluiAditivo.Enabled = False
            End If
           tdbgReajustes.Enabled = True
           SomaPercentual
        End If
    
    Exit Sub
TrataErro:
    MsgBox "Erro. Entre em contato com o suporte", vbCritical, "Erro"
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



Private Sub CmdInsereAditivo_Click()

    Dim XLD_MENORDATA As Date
    Dim XLD_MAIORDATA As Date
    Dim XLD_INICIO As String
    Dim XLD_FINAL As String
    Dim XLD_VALOR As String
    
    If IsNull(DtpFim) Then
        MsgBox "Final do contrato é obrigatório!", vbCritical, "CAMPO OBRIGATÓRIO"
        ssDadosContrato.Tab = 0
        DtpFim.SetFocus
        Exit Sub
    End If
   
   
    If (optValor.Value = True Or optPrazoValor.Value = True) Then
        If FunObrigatorioTXT(txtValorAditivo, "CAMPO OBRIGATÓRIO") Then
            ssDadosContrato.Tab = 1
            txtValorAditivo.SetFocus
            Exit Sub
        End If
    End If
    
    If (optPrazo.Value = True Or optPrazoValor.Value = True) Then
        If IsNull(dtpInicioAditivo) Then
            MsgBox "Início do Aditivo é obrigatório!", vbCritical, "CAMPO OBRIGATÓRIO"
            ssDadosContrato.Tab = 1
            dtpInicioAditivo.SetFocus
            Exit Sub
        End If
        
        If IsNull(dtpFimAditivo) Then
            MsgBox "Fim do Aditivo é obrigatório!", vbCritical, "CAMPO OBRIGATÓRIO"
            ssDadosContrato.Tab = 1
            dtpFimAditivo.SetFocus
            Exit Sub
        End If
        
        If dtpInicioAditivo.Value < DtpFim.Value Then
           MsgBox "Início do Aditivo deve ser maior que final do contrato!", vbCritical, "CAMPO OBRIGATÓRIO"
           ssDadosContrato.Tab = 1
           dtpInicioAditivo.SetFocus
           Exit Sub
        End If
       
        
        XLD_MENORDATA = CDate("01/01/2900")
        XLD_MAIORDATA = CDate("01/01/1900")
        Dim row As Long
        For row = VFO_ADITIVOS.LowerBound(1) To VFO_ADITIVOS.UpperBound(1)
            
            If IsDate(VFO_ADITIVOS(row, 4)) Then
                If (VFO_ADITIVOS(row, 4) < XLD_MENORDATA) Then
                    XLD_MENORDATA = VFO_ADITIVOS(row, 4)
                End If
            End If
            
            If IsDate(VFO_ADITIVOS(row, 5)) Then
                If (VFO_ADITIVOS(row, 5) > XLD_MAIORDATA) Then
                    XLD_MAIORDATA = VFO_ADITIVOS(row, 5)
                End If
            End If
        Next row
        
        If dtpInicioAditivo.Value < XLD_MAIORDATA Then
            MsgBox "Início do Aditivo tem que ser maior que o início do último aditivo!", vbCritical, "CAMPO OBRIGATÓRIO"
            ssDadosContrato.Tab = 1
            dtpInicioAditivo.SetFocus
            Exit Sub
        End If
        
        
        'If dtpFimAditivo.Value <= dtpInicioAditivo.Value Then
            'MsgBox "Fim  do Aditivo tem que ser menor que o início!", vbCritical, "CAMPO OBRIGATÓRIO"
            'ssDadosContrato.Tab = 1
            'dtpFimAditivo.SetFocus
            'Exit Sub
        'End If
    
    End If
    
    XLD_INICIO = IIf(optPrazo.Value = True Or optPrazoValor.Value = True, Format(dtpInicioAditivo.Value, "dd/MM/yyyy"), "")
    XLD_FINAL = IIf(optPrazo.Value = True Or optPrazoValor.Value = True, Format(dtpFimAditivo.Value, "dd/MM/yyyy"), "")
    XLD_VALOR = txtValorAditivo.Text
    
    subInsereRegistroVetor Array(txtNumero.Text, IIf(optValor.Value = True, "V", IIf(optPrazo.Value = True, "P", "PV")), IIf(optValor.Value = True, "Valor", IIf(optPrazo.Value = True, "Prazo", "Prazo e Valor")), XLD_VALOR, XLD_INICIO, XLD_FINAL), VFO_ADITIVOS, tdbgAditivo
        
    If VFO_ADITIVOS(0, 0) <> Empty Then
        lblValorGlobal.Caption = Format$((CDbl(txtValor.Text) + funSomaColuna(VFO_ADITIVOS, 3)), "##,##0.00")
        CmdExcluiAditivo.Enabled = True
    Else
        CmdExcluiAditivo.Enabled = False
    End If
    
    optPrazo.Value = True
    txtNumero.Text = ""
    txtValorAditivo.Text = ""
    
    tdbgAditivo.Enabled = True
   
    
End Sub

Private Sub CmdInserirReajuste_Click()
    Dim xld_dataReajuste As String
    Dim xld_Reajuste As String
    
    If IsNull(dtpDataReajuste) Then
        MsgBox "A data de reajuste é obrigatória.", vbInformation, "CAMPO OBRIGATÓRIO"
        ssDadosContrato.Tab = 2
        dtpDataReajuste.SetFocus
        Exit Sub
    End If
   
    If txtReajuste.Text = "" Then
        MsgBox "O valor do reajuste é obrigatório.", vbInformation, "CAMPO OBRIGATÓRIO"
        ssDadosContrato.Tab = 2
        txtReajuste.SetFocus
        Exit Sub
    End If
    
    If Not IsNumeric(txtReajuste.Text) Then
        MsgBox "Este campo aceita apenas número.", vbInformation, "INFORMAÇÃO"
        ssDadosContrato.Tab = 2
        txtReajuste.SetFocus
        Exit Sub
    End If
    
    xld_Reajuste = txtReajuste.Text
    xld_dataReajuste = Format(dtpDataReajuste.Value, "dd/MM/yyyy")
    
    subInsereRegistroVetor Array(xld_dataReajuste, xld_Reajuste), VFO_REAJUSTES, tdbgReajustes
    
    SomaPercentual
    txtReajuste.Text = ""
    dtpDataReajuste.Value = ""
    tdbgReajustes.Enabled = True
End Sub

Private Sub CmdItens_Click()
    TelaItensContratos.Show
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
    Unload Me
End Sub

Private Sub CmdSair_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Retorna à tela principal"
End Sub
Private Sub CmdOrdem_Click()
    
    subDesabilitaBotoes
    
    Set Formulario = TelaContratos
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
      Conexao.Execute "DELETE FROM ContratosCOMP WHERE cocm_cd_codigo = " & Adodc1.Recordset.Fields("cocm_cd_codigo")
      Conexao.Execute "DELETE FROM AditivosContratosCOMP WHERE cocm_cd_codigo = " & Adodc1.Recordset.Fields("cocm_cd_codigo")
      Conexao.CommitTrans
       
      subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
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
    If Err.Number = -2147217873 Then
      MsgBox "Esse Contrato não pode ser excluído pois já possui algum registro relacionado!", vbCritical, "ATENÇÃO"
    End If
    subHabilitaBotoes
End Sub
Private Sub CmdExcluir_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Remove da tabela o registro selecionado"
End Sub

Private Sub CmdInserir_Click()
    TelaContratos.MousePointer = vbHourglass
    PanBotoes.Enabled = False
    PanContratos.Enabled = True
    ssDadosContrato.TabEnabled(1) = False
    ssDadosContrato.TabEnabled(2) = False
    PanContratos.Tag = "I"
    PanContratos.Top = (TDBGrid1.Height - PanContratos.Height) / 2
    PanContratos.Left = (TDBGrid1.Width - PanContratos.Width) / 2
    PanContratos.Caption = " Inserção de Contratos"
    PanContratos.Visible = True
    txtPrazoVencimento.Visible = True
    txtPrazoVencimento.Enabled = True
    
    TxtContrato.Text = ""
    TxtProposta.Text = ""
    CboFornecedor.Text = ""
    TxtDescricao.Text = ""
    TxtObservacao.Text = ""
    txtValor.Text = ""
    lblValorGlobal.Caption = "0.00"
    DtpInicio.Value = ""
    DtpFim.Value = ""
    dtpBaseReajuste = ""
    TDBGrid1.Refresh
    CmdExcluiAditivo.Enabled = True
    lblReajusteAcumulado.Caption = "0,00%"
    TxtArquivoBM.Caption = ""
    txtPrazoVencimento.Text = ""
    
    
    'subLimpaVetor VFO_ADITIVOS, tdbgAditivo
    subLimpaVetor VFO_REAJUSTES, tdbgReajustes
    
    subDesabilitaBotoes
    cboLocalizar.BoundText = ""
    cboLocalizar.Enabled = False
    TDBGrid1.Enabled = False
    TxtContrato.SetFocus
    TelaContratos.MousePointer = vbDefault
End Sub

Private Sub CmdInserir_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Insere um novo registro na tabela"
End Sub

Private Sub CmdVisualizar_Click()
    On Error GoTo TrataErro
    
    Dim XLO_RS As ADODB.Recordset
    Dim XLO_MSSTREAM As ADODB.Stream
    
    SubQOpenRecordset XLO_RS, "SELECT cocm_im_anexo FROM ContratosCOMP WHERE cocm_cd_codigo = " & Adodc1.Recordset.Fields("cocm_cd_codigo"), Estatico
    
    If Not XLO_RS.EOF And Not IsNull(XLO_RS!cocm_im_anexo) Then
        
        DlgAbrirFigura.DialogTitle = "Salvar BM em PDF"
        DlgAbrirFigura.InitDir = Rep_Documents()
        DlgAbrirFigura.Filter = "Arquivo PDF(*.pdf)|*.pdf"
        
        DlgAbrirFigura.Flags = cdlOFNFileMustExist + cdlOFNHideReadOnly + cdlOFNLongNames + cdlOFNExplorer
        DlgAbrirFigura.CancelError = False
        DlgAbrirFigura.ShowSave
    
        If DlgAbrirFigura.FileName <> "*.pdf" Then
            If DlgAbrirFigura.FileName <> "" Then
            
                Set XLO_MSSTREAM = New ADODB.Stream
                XLO_MSSTREAM.Type = adTypeBinary
                XLO_MSSTREAM.Open
                XLO_MSSTREAM.Write XLO_RS.Fields("cocm_im_anexo").Value
                XLO_MSSTREAM.SaveToFile DlgAbrirFigura.FileName, adSaveCreateOverWrite
    
                If MsgBox("Arquivo salvo com sucesso em: " & DlgAbrirFigura.FileName & vbCrLf & "Abrir o arquivo?", vbYesNo + vbQuestion, "Pergunta") = vbYes Then
                    AbreArquivo DlgAbrirFigura.FileName
                End If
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
        Set Formulario = TelaContratos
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
  Set Formulario = TelaContratos
  If Not PRIMEIRAVEZ Then
      subTelaValoresGlobais "P"
  End If
  
  PRIMEIRAVEZ = False
  
  MdiPrincipal.BarraStatus.Panels(3).Text = CStr(Adodc1.Recordset.RecordCount) + "/" + CStr(Adodc1.Recordset.RecordCount)
End Sub

Private Sub Form_Load()
    Dim XLO_EMPRESA As Object

    Set Formulario = TelaContratos
    
    Call subAjustaTelaLoc
    
    dtpInicioAditivo.CheckBox = True
    dtpInicioAditivo.Enabled = True
    dtpFimAditivo.CheckBox = True
    dtpFimAditivo.Enabled = True
    txtValorAditivo.Enabled = True
    txtValorAditivo.BackColor = &H80000005
    
    ssDadosContrato.TabVisible(1) = False
    
    subManutencaoJanelasAtivas "I", "TelaContratos"
    
        
    'Set VFO_ADITIVOS = New XArray
    
    'VFO_ADITIVOS.ReDim 0, 0, 0, 5
    'VFO_ADITIVOS.Clear
    'tdbgAditivo.Array = VFO_ADITIVOS
    
    Set VFO_REAJUSTES = New XArray
    
    VFO_REAJUSTES.ReDim 0, 0, 0, 2
    VFO_REAJUSTES.Clear
    tdbgReajustes.Array = VFO_REAJUSTES


    'subLimpaVetor VFO_ADITIVOS, tdbgAditivo
    subLimpaVetor VFO_REAJUSTES, tdbgReajustes
  
    'XGT_SQL = "SELECT adcc_tx_numero, adcc_tx_tipoadtivido, CASE WHEN adcc_tx_tipoadtivido = 'P' THEN 'Prazo' WHEN adcc_tx_tipoadtivido = 'V' THEN 'Valor'  ELSE 'Prazo e Valor' END adcc_tx_descricaoadtivido, adcc_vl_valorglobal, adcc_dt_inicio, adcc_dt_fim FROM AditivosContratosCOMP WHERE cocm_cd_Codigo = -1"
    'subCarregaVetor XGT_SQL, Array("adcc_tx_numero", "adcc_tx_tipoadtivido", "adcc_tx_descricaoadtivido", "adcc_vl_valorglobal", "adcc_dt_inicio", "adcc_dt_fim"), VFO_ADITIVOS, tdbgAditivo
    
    XGT_SQL = "SELECT recc_dt_reajuste, recc_vl_reajuste FROM ReajustesContratosCOMP WHERE cocm_cd_Codigo = -1"
    subCarregaVetor XGT_SQL, Array("recc_dt_reajuste", "recc_vl_reajuste"), VFO_REAJUSTES, tdbgReajustes
    
    CARREGAGRID
    'subCarregaDadosNV Adodc1, "", "cocm_tx_descricao", "", "SELECT * FROM ConsCOMContratosCOMP WHERE empr_cd_empresa = " & PCodEmpresa & " AND Vencido =  " & IIf(ChkVencidos.Value = 1, "Vencido", "'Sim'")
    'subConectarControleDadosNV DatFornecedor, "SELECT * FROM ConsGENFornCli WHERE focl_tx_classe = 'F' and empr_cd_empresa = " & PCodEmpresa & " and focl_tx_Tipo = 'J' ORDER BY focl_tx_razaosocial ", Estatico
    
    'Cássio 31/07/2013 Busca todos os fornecedores
    subConectarControleDadosNV DatFornecedor, "SELECT * FROM ConsGENFornCli WHERE focl_tx_classe = 'F' and empr_cd_empresa = " & PCodEmpresa & " ORDER BY focl_tx_razaosocial ", Estatico
    
      
    DtpInicio.Value = Format(Now, "dd/MM/yy")
    DtpFim.Value = Format(Now, "dd/MM/yy")
    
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

Private Sub CARREGAGRID()

    FRM_FILTROORIG = "SELECT * FROM ConsCOMContratosCOMP WHERE empr_cd_empresa = " & PCodEmpresa & " AND Vencido =  " & IIf(ChkVencidos.Value = 1, "Vencido", "'Não'")
    
    subCarregaDadosNV Adodc1, "", "cocm_tx_descricao", "", FRM_FILTROORIG
    
End Sub

Private Sub Form_Unload(Cancel As Integer)
    subManutencaoJanelasAtivas "R", "TelaContratos"
End Sub

Private Sub Text1_Change()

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

Private Sub txtValor_KeyPress(KeyAscii As Integer)
  If KeyAscii = 46 Then KeyAscii = 44
  If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 Then
      KeyAscii = 0
  End If
End Sub

Private Sub txtValor_LostFocus()
  If IsNumeric(txtValor.Text) Then
    txtValor.Text = Format$(txtValor.Text, "##,##0.00")
    
    If PanContratos.Tag = "I" Then
        lblValorGlobal.Caption = Format$(CDbl(txtValor.Text), "##,##0.00")
    Else
        If lblReajusteAcumulado.Caption <> "" Then
            lblValorGlobal.Caption = Format$((CDbl(txtValor.Text) * (1 + Left$(lblReajusteAcumulado, Len(lblReajusteAcumulado) - 1) / 100)) + Adodc1.Recordset.Fields("cocm_vl_aditivos").Value, "##,##0.00")
        Else
            lblValorGlobal.Caption = Format$(CDbl(txtValor.Text) + Adodc1.Recordset.Fields("cocm_vl_aditivos").Value, "##,##0.00")
        End If
    End If
  End If
End Sub

Private Sub SomaPercentual()
    Dim XLD_PERCENTUAL As Variant
    Dim XLD_PERCENTUALFINAL As Variant
    Dim XLD_VALORPERCT As Variant
    
    XLD_VALORPERCT = (CDbl(txtValor.Text))
    
    tdbgReajustes.MoveFirst
    If VFO_REAJUSTES(0, 0) <> Empty Then
        While Not tdbgReajustes.EOF
            XLD_PERCENTUAL = XLD_PERCENTUAL + CDbl(tdbgReajustes.Columns(1))
            XLD_VALORPERCT = (XLD_VALORPERCT * (1 + (CDbl(tdbgReajustes.Columns(1) / 100))))
            tdbgReajustes.MoveNext
        Wend
        XLD_PERCENTUALFINAL = 1 + (XLD_PERCENTUAL / 100)
        
        lblReajusteAcumulado.Caption = Format$((XLD_PERCENTUALFINAL - 1) * 100, "##,##0.00") & "%"
        'lblValorGlobal.Caption = Format$((CDbl(txtValor.Text) * XLD_PERCENTUALFINAL) + CDbl(IIf(Not IsNull(Adodc1.Recordset.Fields("cocm_vl_aditivos")), Adodc1.Recordset.Fields("cocm_vl_aditivos"), 0)), "##,##0.00")
        If (IsNull(Adodc1.Recordset.Fields("cocm_vl_aditivos")) Or Adodc1.Recordset.Fields("cocm_vl_aditivos") = 0) Then
'            lblValorGlobal.Caption = Format$((CDbl(TxtValor.Text) * XLD_PERCENTUALFINAL), "##,##0.00")
            lblValorGlobal.Caption = Format$(XLD_VALORPERCT, "##,##0.00")
        End If
    Else
        lblReajusteAcumulado.Caption = ""
        lblValorGlobal.Caption = Format$(CDbl(txtValor.Text) + CDbl(IIf(Not IsNull(Adodc1.Recordset.Fields("cocm_vl_aditivos")), Adodc1.Recordset.Fields("cocm_vl_aditivos"), 0)), "##,##0.00")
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










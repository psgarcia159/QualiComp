VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{0D623638-DBA2-11D1-B5DF-0060976089D0}#7.0#0"; "tdbg7.ocx"
Begin VB.Form FrmPedidos 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Pedido de Cotação de Materiais"
   ClientHeight    =   5925
   ClientLeft      =   1125
   ClientTop       =   1950
   ClientWidth     =   11775
   Icon            =   "FrmPedidos.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5925
   ScaleWidth      =   11775
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin MSAdodcLib.Adodc DatCboFornecedor 
      Height          =   330
      Left            =   120
      Top             =   5040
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
   Begin MSAdodcLib.Adodc DatFabCotacao 
      Height          =   330
      Left            =   120
      Top             =   5760
      Visible         =   0   'False
      Width           =   2505
      _ExtentX        =   4419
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
      Caption         =   "DatFabCotacao"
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
   Begin MSAdodcLib.Adodc DatCboStatus 
      Height          =   330
      Left            =   120
      Top             =   5400
      Visible         =   0   'False
      Width           =   2505
      _ExtentX        =   4419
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
      Caption         =   "DatCboStatus"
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
      Height          =   330
      Left            =   4440
      TabIndex        =   13
      Top             =   5520
      Width           =   1365
   End
   Begin VB.CommandButton CmdDesistir 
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
      Left            =   6120
      TabIndex        =   0
      Top             =   5520
      Width           =   1365
   End
   Begin Threed.SSPanel PanFabricante 
      Height          =   1170
      Left            =   1800
      TabIndex        =   29
      Top             =   2640
      Visible         =   0   'False
      Width           =   8055
      _Version        =   65536
      _ExtentX        =   14208
      _ExtentY        =   2064
      _StockProps     =   15
      Caption         =   "  Defina o Fabricante que está sendo cotado:"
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
      BorderWidth     =   1
      BevelInner      =   1
      Alignment       =   0
      Begin VB.CommandButton CmdGravaFab 
         Caption         =   "&Gravar"
         Height          =   300
         Left            =   5505
         TabIndex        =   31
         Top             =   705
         Width           =   1110
      End
      Begin VB.CommandButton CmdDesisteFab 
         Caption         =   "&Desistir"
         Height          =   300
         Left            =   6735
         TabIndex        =   30
         Top             =   705
         Width           =   1110
      End
      Begin MSDataListLib.DataCombo CboFabricante 
         Bindings        =   "FrmPedidos.frx":000C
         Height          =   315
         Left            =   165
         TabIndex        =   32
         Top             =   285
         Width           =   7260
         _ExtentX        =   12806
         _ExtentY        =   556
         _Version        =   393216
         Style           =   2
         BackColor       =   16777215
         ListField       =   "fabr_tx_RazaoSocial"
         BoundColumn     =   "fabr_cd_Codigo"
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
      Begin Threed.SSCommand CmdLimparCategoria 
         Height          =   300
         Left            =   7455
         TabIndex        =   33
         Top             =   285
         Width           =   390
         _Version        =   65536
         _ExtentX        =   688
         _ExtentY        =   529
         _StockProps     =   78
         MouseIcon       =   "FrmPedidos.frx":0028
         Picture         =   "FrmPedidos.frx":047A
      End
   End
   Begin TabDlg.SSTab TabPedidos 
      Height          =   5265
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   11535
      _ExtentX        =   20346
      _ExtentY        =   9287
      _Version        =   393216
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   520
      TabCaption(0)   =   "&Pedido"
      TabPicture(0)   =   "FrmPedidos.frx":058C
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "PanPedido"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "PanItens"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).ControlCount=   2
      TabCaption(1)   =   "&Fornecedores"
      TabPicture(1)   =   "FrmPedidos.frx":05A8
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "panFornecedores"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).ControlCount=   1
      Begin Threed.SSPanel panFornecedores 
         Height          =   4695
         Left            =   -74925
         TabIndex        =   34
         Top             =   360
         Width           =   11340
         _Version        =   65536
         _ExtentX        =   20002
         _ExtentY        =   8281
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
         Begin VB.CommandButton CmdApagarCotacoes 
            Caption         =   "&Apagar Cotações"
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
            Left            =   9360
            TabIndex        =   41
            Top             =   4400
            Width           =   1785
         End
         Begin VB.CommandButton CmdExcluirFornecedor 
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
            Height          =   300
            Left            =   1320
            TabIndex        =   40
            Top             =   4400
            Width           =   1125
         End
         Begin VB.CommandButton CmdInserirFornecedor 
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
            Height          =   300
            Left            =   75
            TabIndex        =   39
            Top             =   4400
            Width           =   1080
         End
         Begin VB.CommandButton CmdConsultaFornecedor 
            Caption         =   "&Consultar"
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
            Left            =   2640
            TabIndex        =   38
            Top             =   4400
            Width           =   1125
         End
         Begin VB.CommandButton CmdCotacoes 
            Caption         =   "C&otações"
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
            Left            =   6450
            TabIndex        =   37
            Top             =   4400
            Visible         =   0   'False
            Width           =   1200
         End
         Begin VB.CommandButton CmdCarta 
            Caption         =   "Enviar C&arta de Cotação"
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
            Left            =   3915
            TabIndex        =   36
            Top             =   4400
            Visible         =   0   'False
            Width           =   2390
         End
         Begin VB.CommandButton CmdProtocolo 
            Caption         =   "&Protocolo"
            Height          =   300
            Left            =   7920
            TabIndex        =   35
            Top             =   3480
            Visible         =   0   'False
            Width           =   1200
         End
         Begin MSDataListLib.DataCombo CboFornecedor 
            Bindings        =   "FrmPedidos.frx":05C4
            Height          =   315
            Left            =   3615
            TabIndex        =   42
            Top             =   120
            Width           =   7530
            _ExtentX        =   13282
            _ExtentY        =   556
            _Version        =   393216
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "focl_tx_fantasia"
            BoundColumn     =   "focl_cd_FornCli"
            Text            =   ""
         End
         Begin TrueDBGrid70.TDBGrid GrdFornecedores 
            Height          =   3765
            Left            =   0
            TabIndex        =   43
            Top             =   510
            Width           =   11175
            _ExtentX        =   19711
            _ExtentY        =   6641
            _LayoutType     =   4
            _RowHeight      =   23
            _WasPersistedAsPixels=   0
            Columns(0)._VlistStyle=   0
            Columns(0)._MaxComboItems=   5
            Columns(0).Caption=   "Fornecedor"
            Columns(0).DataField=   ""
            Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(1)._VlistStyle=   0
            Columns(1)._MaxComboItems=   5
            Columns(1).Caption=   "Telefone"
            Columns(1).DataField=   ""
            Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(2)._VlistStyle=   0
            Columns(2)._MaxComboItems=   5
            Columns(2).Caption=   "FAX"
            Columns(2).DataField=   ""
            Columns(2).NumberFormat=   "General Number"
            Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(3)._VlistStyle=   80
            Columns(3)._MaxComboItems=   5
            Columns(3).ValueItems(0)._DefaultItem=   0
            Columns(3).ValueItems(0).Value=   "S"
            Columns(3).ValueItems(0).Value.vt=   8
            Columns(3).ValueItems(0).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
            Columns(3).ValueItems(0).DisplayValue(0)=   "bHQAADYFAABCTTYFAAAAAAAANgAAACgAAAAVAAAAFAAAAAEAGAAAAAAAAAUAAAAAAAAAAAAAAAAA"
            Columns(3).ValueItems(0).DisplayValue(1)=   "AAAAAAC9vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29"
            Columns(3).ValueItems(0).DisplayValue(2)=   "vr29vr29vr29vr0Avb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69"
            Columns(3).ValueItems(0).DisplayValue(3)=   "vb69vb69vb69vb69vb69vb69AL2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+"
            Columns(3).ValueItems(0).DisplayValue(4)=   "vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vQC9vr29vr29vr29vr29vr17eXt7eXt7eXt7eXt7eXt7"
            Columns(3).ValueItems(0).DisplayValue(5)=   "eXt7eXt7eXt7eXt7eXt7eXt7eXu9vr29vr29vr29vr0Avb69vb69vb69vb69////vb69vb69vb69"
            Columns(3).ValueItems(0).DisplayValue(6)=   "vb69vb69vb69vb69vb69vb69vb69vb69e3l7vb69vb69vb69vb69AL2+vb2+vb2+vb2+vf///72+"
            Columns(3).ValueItems(0).DisplayValue(7)=   "vQAAAAAAAL2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vXt5e72+vb2+vb2+vb2+vQC9vr29vr29vr29"
            Columns(3).ValueItems(0).DisplayValue(8)=   "vr3///+9vr0AAAAAAAAAAAC9vr29vr29vr29vr29vr29vr29vr17eXu9vr29vr29vr29vr0Avb69"
            Columns(3).ValueItems(0).DisplayValue(9)=   "vb69vb69vb69////vb69AAAAAAAAAAAAAAAAvb69vb69vb69vb69vb69vb69e3l7vb69vb69vb69"
            Columns(3).ValueItems(0).DisplayValue(10)=   "vb69AL2+vb2+vb2+vb2+vf///72+vQAAAAAAAL2+vQAAAAAAAL2+vb2+vb2+vb2+vb2+vXt5e72+"
            Columns(3).ValueItems(0).DisplayValue(11)=   "vb2+vb2+vb2+vQC9vr29vr29vr29vr3///+9vr0AAAAAAAC9vr29vr0AAAAAAAC9vr29vr29vr29"
            Columns(3).ValueItems(0).DisplayValue(12)=   "vr17eXu9vr29vr29vr29vr0Avb69vb69vb69vb69////vb69vb69AAAAvb69vb69vb69AAAAAAAA"
            Columns(3).ValueItems(0).DisplayValue(13)=   "vb69vb69vb69e3l7vb69vb69vb69vb69AL2+vb2+vb2+vb2+vf///72+vb2+vb2+vb2+vb2+vb2+"
            Columns(3).ValueItems(0).DisplayValue(14)=   "vb2+vQAAAAAAAL2+vb2+vXt5e72+vb2+vb2+vb2+vQC9vr29vr29vr29vr3///+9vr29vr29vr29"
            Columns(3).ValueItems(0).DisplayValue(15)=   "vr29vr29vr29vr29vr0AAAAAAAC9vr17eXu9vr29vr29vr29vr0Avb69vb69vb69vb69////vb69"
            Columns(3).ValueItems(0).DisplayValue(16)=   "vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69e3l7vb69vb69vb69vb69AL2+vb2+vb2+vb2+"
            Columns(3).ValueItems(0).DisplayValue(17)=   "vf///72+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vXt5e72+vb2+vb2+vb2+vQC9vr29"
            Columns(3).ValueItems(0).DisplayValue(18)=   "vr29vr29vr3///////////////////////////////////////////////+9vr29vr29vr29vr29"
            Columns(3).ValueItems(0).DisplayValue(19)=   "vr0Avb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69"
            Columns(3).ValueItems(0).DisplayValue(20)=   "vb69vb69vb69AL2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+"
            Columns(3).ValueItems(0).DisplayValue(21)=   "vb2+vb2+vb2+vb2+vb2+vQC9vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29"
            Columns(3).ValueItems(0).DisplayValue(22)=   "vr29vr29vr29vr29vr29vr29vr29vr0Avb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69"
            Columns(3).ValueItems(0).DisplayValue(23)=   "vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69AA=="
            Columns(3).ValueItems(0).DisplayValue.vt=   9
            Columns(3).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
            Columns(3).ValueItems(1)._DefaultItem=   0
            Columns(3).ValueItems(1).Value=   "N"
            Columns(3).ValueItems(1).Value.vt=   8
            Columns(3).ValueItems(1).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
            Columns(3).ValueItems(1).DisplayValue(0)=   "bHQAADYFAABCTTYFAAAAAAAANgAAACgAAAAVAAAAFAAAAAEAGAAAAAAAAAUAAAAAAAAAAAAAAAAA"
            Columns(3).ValueItems(1).DisplayValue(1)=   "AAAAAAC9vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29"
            Columns(3).ValueItems(1).DisplayValue(2)=   "vr29vr29vr29vr0Avb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69"
            Columns(3).ValueItems(1).DisplayValue(3)=   "vb69vb69vb69vb69vb69vb69AL2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+"
            Columns(3).ValueItems(1).DisplayValue(4)=   "vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vQC9vr29vr29vr29vr29vr17eXt7eXt7eXt7eXt7eXt7"
            Columns(3).ValueItems(1).DisplayValue(5)=   "eXt7eXt7eXt7eXt7eXt7eXt7eXu9vr29vr29vr29vr0Avb69vb69vb69vb69////vb69vb69vb69"
            Columns(3).ValueItems(1).DisplayValue(6)=   "vb69vb69vb69vb69vb69vb69vb69vb69e3l7vb69vb69vb69vb69AL2+vb2+vb2+vb2+vf///72+"
            Columns(3).ValueItems(1).DisplayValue(7)=   "vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vXt5e72+vb2+vb2+vb2+vQC9vr29vr29vr29"
            Columns(3).ValueItems(1).DisplayValue(8)=   "vr3///+9vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr17eXu9vr29vr29vr29vr0Avb69"
            Columns(3).ValueItems(1).DisplayValue(9)=   "vb69vb69vb69////vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69e3l7vb69vb69vb69"
            Columns(3).ValueItems(1).DisplayValue(10)=   "vb69AL2+vb2+vb2+vb2+vf///72+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vXt5e72+"
            Columns(3).ValueItems(1).DisplayValue(11)=   "vb2+vb2+vb2+vQC9vr29vr29vr29vr3///+9vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29"
            Columns(3).ValueItems(1).DisplayValue(12)=   "vr17eXu9vr29vr29vr29vr0Avb69vb69vb69vb69////vb69vb69vb69vb69vb69vb69vb69vb69"
            Columns(3).ValueItems(1).DisplayValue(13)=   "vb69vb69vb69e3l7vb69vb69vb69vb69AL2+vb2+vb2+vb2+vf///72+vb2+vb2+vb2+vb2+vb2+"
            Columns(3).ValueItems(1).DisplayValue(14)=   "vb2+vb2+vb2+vb2+vb2+vXt5e72+vb2+vb2+vb2+vQC9vr29vr29vr29vr3///+9vr29vr29vr29"
            Columns(3).ValueItems(1).DisplayValue(15)=   "vr29vr29vr29vr29vr29vr29vr29vr17eXu9vr29vr29vr29vr0Avb69vb69vb69vb69////vb69"
            Columns(3).ValueItems(1).DisplayValue(16)=   "vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69e3l7vb69vb69vb69vb69AL2+vb2+vb2+vb2+"
            Columns(3).ValueItems(1).DisplayValue(17)=   "vf///72+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vXt5e72+vb2+vb2+vb2+vQC9vr29"
            Columns(3).ValueItems(1).DisplayValue(18)=   "vr29vr29vr3///////////////////////////////////////////////+9vr29vr29vr29vr29"
            Columns(3).ValueItems(1).DisplayValue(19)=   "vr0Avb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69"
            Columns(3).ValueItems(1).DisplayValue(20)=   "vb69vb69vb69AL2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+"
            Columns(3).ValueItems(1).DisplayValue(21)=   "vb2+vb2+vb2+vb2+vb2+vQC9vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29"
            Columns(3).ValueItems(1).DisplayValue(22)=   "vr29vr29vr29vr29vr29vr29vr29vr0Avb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69"
            Columns(3).ValueItems(1).DisplayValue(23)=   "vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69AA=="
            Columns(3).ValueItems(1).DisplayValue.vt=   9
            Columns(3).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
            Columns(3).ValueItems.Count=   2
            Columns(3).Caption=   "Email"
            Columns(3).DataField=   ""
            Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(4)._VlistStyle=   0
            Columns(4)._MaxComboItems=   5
            Columns(4).Caption=   "Situacao"
            Columns(4).DataField=   ""
            Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(5)._VlistStyle=   0
            Columns(5)._MaxComboItems=   5
            Columns(5).Caption=   "CodFornecedor"
            Columns(5).DataField=   ""
            Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(6)._VlistStyle=   0
            Columns(6)._MaxComboItems=   5
            Columns(6).Caption=   "Data da Cotação"
            Columns(6).DataField=   ""
            Columns(6).NumberFormat=   "dd/mm/yy"
            Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns.Count   =   7
            Splits(0)._UserFlags=   0
            Splits(0).ExtendRightColumn=   -1  'True
            Splits(0).Locked=   -1  'True
            Splits(0).MarqueeStyle=   3
            Splits(0).RecordSelectorWidth=   503
            Splits(0).AllowColSelect=   0   'False
            Splits(0).FetchRowStyle=   -1  'True
            Splits(0).DividerColor=   12632256
            Splits(0).SpringMode=   0   'False
            Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
            Splits(0)._ColumnProps(0)=   "Columns.Count=7"
            Splits(0)._ColumnProps(1)=   "Column(0).Width=5715"
            Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
            Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=5636"
            Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
            Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=74256"
            Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
            Splits(0)._ColumnProps(7)=   "Column(0).FetchStyle=1"
            Splits(0)._ColumnProps(8)=   "Column(0).AllowFocus=0"
            Splits(0)._ColumnProps(9)=   "Column(0).Order=1"
            Splits(0)._ColumnProps(10)=   "Column(1).Width=2514"
            Splits(0)._ColumnProps(11)=   "Column(1).DividerColor=0"
            Splits(0)._ColumnProps(12)=   "Column(1)._WidthInPix=2434"
            Splits(0)._ColumnProps(13)=   "Column(1)._EditAlways=0"
            Splits(0)._ColumnProps(14)=   "Column(1)._ColStyle=66064"
            Splits(0)._ColumnProps(15)=   "Column(1).WrapText=1"
            Splits(0)._ColumnProps(16)=   "Column(1).FetchStyle=1"
            Splits(0)._ColumnProps(17)=   "Column(1).Order=2"
            Splits(0)._ColumnProps(18)=   "Column(2).Width=2514"
            Splits(0)._ColumnProps(19)=   "Column(2).DividerColor=0"
            Splits(0)._ColumnProps(20)=   "Column(2)._WidthInPix=2434"
            Splits(0)._ColumnProps(21)=   "Column(2)._EditAlways=0"
            Splits(0)._ColumnProps(22)=   "Column(2)._ColStyle=66064"
            Splits(0)._ColumnProps(23)=   "Column(2).WrapText=1"
            Splits(0)._ColumnProps(24)=   "Column(2).FetchStyle=1"
            Splits(0)._ColumnProps(25)=   "Column(2).Order=3"
            Splits(0)._ColumnProps(26)=   "Column(3).Width=5371"
            Splits(0)._ColumnProps(27)=   "Column(3).DividerColor=0"
            Splits(0)._ColumnProps(28)=   "Column(3)._WidthInPix=5292"
            Splits(0)._ColumnProps(29)=   "Column(3)._EditAlways=0"
            Splits(0)._ColumnProps(30)=   "Column(3).AllowSizing=0"
            Splits(0)._ColumnProps(31)=   "Column(3)._ColStyle=74256"
            Splits(0)._ColumnProps(32)=   "Column(3).WrapText=1"
            Splits(0)._ColumnProps(33)=   "Column(3).FetchStyle=1"
            Splits(0)._ColumnProps(34)=   "Column(3).AllowFocus=0"
            Splits(0)._ColumnProps(35)=   "Column(3).Order=4"
            Splits(0)._ColumnProps(36)=   "Column(4).Width=238"
            Splits(0)._ColumnProps(37)=   "Column(4).DividerColor=0"
            Splits(0)._ColumnProps(38)=   "Column(4)._WidthInPix=159"
            Splits(0)._ColumnProps(39)=   "Column(4)._EditAlways=0"
            Splits(0)._ColumnProps(40)=   "Column(4)._ColStyle=66064"
            Splits(0)._ColumnProps(41)=   "Column(4).Visible=0"
            Splits(0)._ColumnProps(42)=   "Column(4).WrapText=1"
            Splits(0)._ColumnProps(43)=   "Column(4).Order=5"
            Splits(0)._ColumnProps(44)=   "Column(5).Width=2725"
            Splits(0)._ColumnProps(45)=   "Column(5).DividerColor=0"
            Splits(0)._ColumnProps(46)=   "Column(5)._WidthInPix=2646"
            Splits(0)._ColumnProps(47)=   "Column(5)._EditAlways=0"
            Splits(0)._ColumnProps(48)=   "Column(5)._ColStyle=66064"
            Splits(0)._ColumnProps(49)=   "Column(5).Visible=0"
            Splits(0)._ColumnProps(50)=   "Column(5).WrapText=1"
            Splits(0)._ColumnProps(51)=   "Column(5).Order=6"
            Splits(0)._ColumnProps(52)=   "Column(6).Width=1588"
            Splits(0)._ColumnProps(53)=   "Column(6).DividerColor=0"
            Splits(0)._ColumnProps(54)=   "Column(6)._WidthInPix=1508"
            Splits(0)._ColumnProps(55)=   "Column(6)._EditAlways=0"
            Splits(0)._ColumnProps(56)=   "Column(6)._ColStyle=66065"
            Splits(0)._ColumnProps(57)=   "Column(6).WrapText=1"
            Splits(0)._ColumnProps(58)=   "Column(6).Order=7"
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
            _StyleDefs(41)  =   "Splits(0).Columns(1).Style:id=62,.parent=43"
            _StyleDefs(42)  =   "Splits(0).Columns(1).HeadingStyle:id=59,.parent=44"
            _StyleDefs(43)  =   "Splits(0).Columns(1).FooterStyle:id=60,.parent=45"
            _StyleDefs(44)  =   "Splits(0).Columns(1).EditorStyle:id=61,.parent=47"
            _StyleDefs(45)  =   "Splits(0).Columns(2).Style:id=16,.parent=43,.alignment=0"
            _StyleDefs(46)  =   "Splits(0).Columns(2).HeadingStyle:id=13,.parent=44"
            _StyleDefs(47)  =   "Splits(0).Columns(2).FooterStyle:id=14,.parent=45"
            _StyleDefs(48)  =   "Splits(0).Columns(2).EditorStyle:id=15,.parent=47"
            _StyleDefs(49)  =   "Splits(0).Columns(3).Style:id=70,.parent=43,.alignment=0,.valignment=2"
            _StyleDefs(50)  =   ":id=70,.wraptext=-1,.locked=-1"
            _StyleDefs(51)  =   "Splits(0).Columns(3).HeadingStyle:id=67,.parent=44,.alignment=2"
            _StyleDefs(52)  =   "Splits(0).Columns(3).FooterStyle:id=68,.parent=45"
            _StyleDefs(53)  =   "Splits(0).Columns(3).EditorStyle:id=69,.parent=47"
            _StyleDefs(54)  =   "Splits(0).Columns(4).Style:id=24,.parent=43"
            _StyleDefs(55)  =   "Splits(0).Columns(4).HeadingStyle:id=21,.parent=44"
            _StyleDefs(56)  =   "Splits(0).Columns(4).FooterStyle:id=22,.parent=45"
            _StyleDefs(57)  =   "Splits(0).Columns(4).EditorStyle:id=23,.parent=47"
            _StyleDefs(58)  =   "Splits(0).Columns(5).Style:id=20,.parent=43"
            _StyleDefs(59)  =   "Splits(0).Columns(5).HeadingStyle:id=17,.parent=44"
            _StyleDefs(60)  =   "Splits(0).Columns(5).FooterStyle:id=18,.parent=45"
            _StyleDefs(61)  =   "Splits(0).Columns(5).EditorStyle:id=19,.parent=47"
            _StyleDefs(62)  =   "Splits(0).Columns(6).Style:id=28,.parent=43,.alignment=2"
            _StyleDefs(63)  =   "Splits(0).Columns(6).HeadingStyle:id=25,.parent=44"
            _StyleDefs(64)  =   "Splits(0).Columns(6).FooterStyle:id=26,.parent=45"
            _StyleDefs(65)  =   "Splits(0).Columns(6).EditorStyle:id=27,.parent=47"
            _StyleDefs(66)  =   "Named:id=33:Normal"
            _StyleDefs(67)  =   ":id=33,.parent=0"
            _StyleDefs(68)  =   "Named:id=34:Heading"
            _StyleDefs(69)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(70)  =   ":id=34,.wraptext=-1"
            _StyleDefs(71)  =   "Named:id=35:Footing"
            _StyleDefs(72)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(73)  =   "Named:id=36:Selected"
            _StyleDefs(74)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
            _StyleDefs(75)  =   "Named:id=37:Caption"
            _StyleDefs(76)  =   ":id=37,.parent=34,.alignment=2"
            _StyleDefs(77)  =   "Named:id=38:HighlightRow"
            _StyleDefs(78)  =   ":id=38,.parent=33,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
            _StyleDefs(79)  =   "Named:id=39:EvenRow"
            _StyleDefs(80)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
            _StyleDefs(81)  =   "Named:id=40:OddRow"
            _StyleDefs(82)  =   ":id=40,.parent=33"
            _StyleDefs(83)  =   "Named:id=41:RecordSelector"
            _StyleDefs(84)  =   ":id=41,.parent=34"
            _StyleDefs(85)  =   "Named:id=42:FilterBar"
            _StyleDefs(86)  =   ":id=42,.parent=33"
         End
         Begin VB.Label LblSelecao 
            Alignment       =   1  'Right Justify
            Caption         =   "Selecione o Fornecedor a ser inserido:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000080&
            Height          =   240
            Left            =   135
            TabIndex        =   44
            Top             =   180
            Width           =   3375
         End
      End
      Begin Threed.SSPanel PanItens 
         Height          =   3615
         Left            =   75
         TabIndex        =   2
         Top             =   1440
         Width           =   11325
         _Version        =   65536
         _ExtentX        =   19976
         _ExtentY        =   6376
         _StockProps     =   15
         Caption         =   "SSPanel1"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin TrueDBGrid70.TDBGrid TDBGrid1 
            Height          =   3405
            Left            =   120
            TabIndex        =   3
            Top             =   120
            Width           =   9945
            _ExtentX        =   17542
            _ExtentY        =   6006
            _LayoutType     =   4
            _RowHeight      =   25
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
            Columns(2).Caption=   "Unidade"
            Columns(2).DataField=   ""
            Columns(2).NumberFormat=   "General Number"
            Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(3)._VlistStyle=   80
            Columns(3)._MaxComboItems=   5
            Columns(3).ValueItems(0)._DefaultItem=   0
            Columns(3).ValueItems(0).Value=   "S"
            Columns(3).ValueItems(0).Value.vt=   8
            Columns(3).ValueItems(0).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
            Columns(3).ValueItems(0).DisplayValue(0)=   "bHQAADYFAABCTTYFAAAAAAAANgAAACgAAAAVAAAAFAAAAAEAGAAAAAAAAAUAAAAAAAAAAAAAAAAA"
            Columns(3).ValueItems(0).DisplayValue(1)=   "AAAAAAC9vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29"
            Columns(3).ValueItems(0).DisplayValue(2)=   "vr29vr29vr29vr0Avb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69"
            Columns(3).ValueItems(0).DisplayValue(3)=   "vb69vb69vb69vb69vb69vb69AL2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+"
            Columns(3).ValueItems(0).DisplayValue(4)=   "vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vQC9vr29vr29vr29vr29vr17eXt7eXt7eXt7eXt7eXt7"
            Columns(3).ValueItems(0).DisplayValue(5)=   "eXt7eXt7eXt7eXt7eXt7eXt7eXu9vr29vr29vr29vr0Avb69vb69vb69vb69////vb69vb69vb69"
            Columns(3).ValueItems(0).DisplayValue(6)=   "vb69vb69vb69vb69vb69vb69vb69vb69e3l7vb69vb69vb69vb69AL2+vb2+vb2+vb2+vf///72+"
            Columns(3).ValueItems(0).DisplayValue(7)=   "vQAAAAAAAL2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vXt5e72+vb2+vb2+vb2+vQC9vr29vr29vr29"
            Columns(3).ValueItems(0).DisplayValue(8)=   "vr3///+9vr0AAAAAAAAAAAC9vr29vr29vr29vr29vr29vr29vr17eXu9vr29vr29vr29vr0Avb69"
            Columns(3).ValueItems(0).DisplayValue(9)=   "vb69vb69vb69////vb69AAAAAAAAAAAAAAAAvb69vb69vb69vb69vb69vb69e3l7vb69vb69vb69"
            Columns(3).ValueItems(0).DisplayValue(10)=   "vb69AL2+vb2+vb2+vb2+vf///72+vQAAAAAAAL2+vQAAAAAAAL2+vb2+vb2+vb2+vb2+vXt5e72+"
            Columns(3).ValueItems(0).DisplayValue(11)=   "vb2+vb2+vb2+vQC9vr29vr29vr29vr3///+9vr0AAAAAAAC9vr29vr0AAAAAAAC9vr29vr29vr29"
            Columns(3).ValueItems(0).DisplayValue(12)=   "vr17eXu9vr29vr29vr29vr0Avb69vb69vb69vb69////vb69vb69AAAAvb69vb69vb69AAAAAAAA"
            Columns(3).ValueItems(0).DisplayValue(13)=   "vb69vb69vb69e3l7vb69vb69vb69vb69AL2+vb2+vb2+vb2+vf///72+vb2+vb2+vb2+vb2+vb2+"
            Columns(3).ValueItems(0).DisplayValue(14)=   "vb2+vQAAAAAAAL2+vb2+vXt5e72+vb2+vb2+vb2+vQC9vr29vr29vr29vr3///+9vr29vr29vr29"
            Columns(3).ValueItems(0).DisplayValue(15)=   "vr29vr29vr29vr29vr0AAAAAAAC9vr17eXu9vr29vr29vr29vr0Avb69vb69vb69vb69////vb69"
            Columns(3).ValueItems(0).DisplayValue(16)=   "vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69e3l7vb69vb69vb69vb69AL2+vb2+vb2+vb2+"
            Columns(3).ValueItems(0).DisplayValue(17)=   "vf///72+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vXt5e72+vb2+vb2+vb2+vQC9vr29"
            Columns(3).ValueItems(0).DisplayValue(18)=   "vr29vr29vr3///////////////////////////////////////////////+9vr29vr29vr29vr29"
            Columns(3).ValueItems(0).DisplayValue(19)=   "vr0Avb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69"
            Columns(3).ValueItems(0).DisplayValue(20)=   "vb69vb69vb69AL2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+"
            Columns(3).ValueItems(0).DisplayValue(21)=   "vb2+vb2+vb2+vb2+vb2+vQC9vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29"
            Columns(3).ValueItems(0).DisplayValue(22)=   "vr29vr29vr29vr29vr29vr29vr29vr0Avb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69"
            Columns(3).ValueItems(0).DisplayValue(23)=   "vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69AA=="
            Columns(3).ValueItems(0).DisplayValue.vt=   9
            Columns(3).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
            Columns(3).ValueItems(1)._DefaultItem=   0
            Columns(3).ValueItems(1).Value=   "N"
            Columns(3).ValueItems(1).Value.vt=   8
            Columns(3).ValueItems(1).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
            Columns(3).ValueItems(1).DisplayValue(0)=   "bHQAADYFAABCTTYFAAAAAAAANgAAACgAAAAVAAAAFAAAAAEAGAAAAAAAAAUAAAAAAAAAAAAAAAAA"
            Columns(3).ValueItems(1).DisplayValue(1)=   "AAAAAAC9vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29"
            Columns(3).ValueItems(1).DisplayValue(2)=   "vr29vr29vr29vr0Avb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69"
            Columns(3).ValueItems(1).DisplayValue(3)=   "vb69vb69vb69vb69vb69vb69AL2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+"
            Columns(3).ValueItems(1).DisplayValue(4)=   "vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vQC9vr29vr29vr29vr29vr17eXt7eXt7eXt7eXt7eXt7"
            Columns(3).ValueItems(1).DisplayValue(5)=   "eXt7eXt7eXt7eXt7eXt7eXt7eXu9vr29vr29vr29vr0Avb69vb69vb69vb69////vb69vb69vb69"
            Columns(3).ValueItems(1).DisplayValue(6)=   "vb69vb69vb69vb69vb69vb69vb69vb69e3l7vb69vb69vb69vb69AL2+vb2+vb2+vb2+vf///72+"
            Columns(3).ValueItems(1).DisplayValue(7)=   "vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vXt5e72+vb2+vb2+vb2+vQC9vr29vr29vr29"
            Columns(3).ValueItems(1).DisplayValue(8)=   "vr3///+9vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr17eXu9vr29vr29vr29vr0Avb69"
            Columns(3).ValueItems(1).DisplayValue(9)=   "vb69vb69vb69////vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69e3l7vb69vb69vb69"
            Columns(3).ValueItems(1).DisplayValue(10)=   "vb69AL2+vb2+vb2+vb2+vf///72+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vXt5e72+"
            Columns(3).ValueItems(1).DisplayValue(11)=   "vb2+vb2+vb2+vQC9vr29vr29vr29vr3///+9vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29"
            Columns(3).ValueItems(1).DisplayValue(12)=   "vr17eXu9vr29vr29vr29vr0Avb69vb69vb69vb69////vb69vb69vb69vb69vb69vb69vb69vb69"
            Columns(3).ValueItems(1).DisplayValue(13)=   "vb69vb69vb69e3l7vb69vb69vb69vb69AL2+vb2+vb2+vb2+vf///72+vb2+vb2+vb2+vb2+vb2+"
            Columns(3).ValueItems(1).DisplayValue(14)=   "vb2+vb2+vb2+vb2+vb2+vXt5e72+vb2+vb2+vb2+vQC9vr29vr29vr29vr3///+9vr29vr29vr29"
            Columns(3).ValueItems(1).DisplayValue(15)=   "vr29vr29vr29vr29vr29vr29vr29vr17eXu9vr29vr29vr29vr0Avb69vb69vb69vb69////vb69"
            Columns(3).ValueItems(1).DisplayValue(16)=   "vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69e3l7vb69vb69vb69vb69AL2+vb2+vb2+vb2+"
            Columns(3).ValueItems(1).DisplayValue(17)=   "vf///72+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vXt5e72+vb2+vb2+vb2+vQC9vr29"
            Columns(3).ValueItems(1).DisplayValue(18)=   "vr29vr29vr3///////////////////////////////////////////////+9vr29vr29vr29vr29"
            Columns(3).ValueItems(1).DisplayValue(19)=   "vr0Avb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69"
            Columns(3).ValueItems(1).DisplayValue(20)=   "vb69vb69vb69AL2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+"
            Columns(3).ValueItems(1).DisplayValue(21)=   "vb2+vb2+vb2+vb2+vb2+vQC9vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29"
            Columns(3).ValueItems(1).DisplayValue(22)=   "vr29vr29vr29vr29vr29vr29vr29vr0Avb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69"
            Columns(3).ValueItems(1).DisplayValue(23)=   "vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69AA=="
            Columns(3).ValueItems(1).DisplayValue.vt=   9
            Columns(3).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
            Columns(3).ValueItems.Count=   2
            Columns(3).Caption=   "Quantidade"
            Columns(3).DataField=   ""
            Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(4)._VlistStyle=   0
            Columns(4)._MaxComboItems=   5
            Columns(4).Caption=   "Justificativa"
            Columns(4).DataField=   ""
            Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(5)._VlistStyle=   0
            Columns(5)._MaxComboItems=   5
            Columns(5).Caption=   "Situacao"
            Columns(5).DataField=   ""
            Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(6)._VlistStyle=   0
            Columns(6)._MaxComboItems=   5
            Columns(6).Caption=   "Status"
            Columns(6).DataField=   ""
            Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(7)._VlistStyle=   0
            Columns(7)._MaxComboItems=   5
            Columns(7).Caption=   "CodReduzido"
            Columns(7).DataField=   ""
            Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns.Count   =   8
            Splits(0)._UserFlags=   0
            Splits(0).ExtendRightColumn=   -1  'True
            Splits(0).Locked=   -1  'True
            Splits(0).MarqueeStyle=   3
            Splits(0).RecordSelectorWidth=   503
            Splits(0).AllowColSelect=   0   'False
            Splits(0).DividerColor=   12632256
            Splits(0).SpringMode=   0   'False
            Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
            Splits(0)._ColumnProps(0)=   "Columns.Count=8"
            Splits(0)._ColumnProps(1)=   "Column(0).Width=6271"
            Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
            Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=6191"
            Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
            Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=74256"
            Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
            Splits(0)._ColumnProps(7)=   "Column(0).FetchStyle=1"
            Splits(0)._ColumnProps(8)=   "Column(0).AllowFocus=0"
            Splits(0)._ColumnProps(9)=   "Column(0).Order=1"
            Splits(0)._ColumnProps(10)=   "Column(1).Width=1508"
            Splits(0)._ColumnProps(11)=   "Column(1).DividerColor=0"
            Splits(0)._ColumnProps(12)=   "Column(1)._WidthInPix=1429"
            Splits(0)._ColumnProps(13)=   "Column(1)._EditAlways=0"
            Splits(0)._ColumnProps(14)=   "Column(1)._ColStyle=66065"
            Splits(0)._ColumnProps(15)=   "Column(1).WrapText=1"
            Splits(0)._ColumnProps(16)=   "Column(1).FetchStyle=1"
            Splits(0)._ColumnProps(17)=   "Column(1).Order=2"
            Splits(0)._ColumnProps(18)=   "Column(2).Width=1244"
            Splits(0)._ColumnProps(19)=   "Column(2).DividerColor=0"
            Splits(0)._ColumnProps(20)=   "Column(2)._WidthInPix=1164"
            Splits(0)._ColumnProps(21)=   "Column(2)._EditAlways=0"
            Splits(0)._ColumnProps(22)=   "Column(2)._ColStyle=66065"
            Splits(0)._ColumnProps(23)=   "Column(2).WrapText=1"
            Splits(0)._ColumnProps(24)=   "Column(2).FetchStyle=1"
            Splits(0)._ColumnProps(25)=   "Column(2).Order=3"
            Splits(0)._ColumnProps(26)=   "Column(3).Width=1614"
            Splits(0)._ColumnProps(27)=   "Column(3).DividerColor=0"
            Splits(0)._ColumnProps(28)=   "Column(3)._WidthInPix=1535"
            Splits(0)._ColumnProps(29)=   "Column(3)._EditAlways=0"
            Splits(0)._ColumnProps(30)=   "Column(3).AllowSizing=0"
            Splits(0)._ColumnProps(31)=   "Column(3)._ColStyle=74257"
            Splits(0)._ColumnProps(32)=   "Column(3).WrapText=1"
            Splits(0)._ColumnProps(33)=   "Column(3).FetchStyle=1"
            Splits(0)._ColumnProps(34)=   "Column(3).AllowFocus=0"
            Splits(0)._ColumnProps(35)=   "Column(3).Order=4"
            Splits(0)._ColumnProps(36)=   "Column(4).Width=2725"
            Splits(0)._ColumnProps(37)=   "Column(4).DividerColor=0"
            Splits(0)._ColumnProps(38)=   "Column(4)._WidthInPix=2646"
            Splits(0)._ColumnProps(39)=   "Column(4)._EditAlways=0"
            Splits(0)._ColumnProps(40)=   "Column(4)._ColStyle=66064"
            Splits(0)._ColumnProps(41)=   "Column(4).WrapText=1"
            Splits(0)._ColumnProps(42)=   "Column(4).Order=5"
            Splits(0)._ColumnProps(43)=   "Column(5).Width=318"
            Splits(0)._ColumnProps(44)=   "Column(5).DividerColor=0"
            Splits(0)._ColumnProps(45)=   "Column(5)._WidthInPix=238"
            Splits(0)._ColumnProps(46)=   "Column(5)._EditAlways=0"
            Splits(0)._ColumnProps(47)=   "Column(5)._ColStyle=66064"
            Splits(0)._ColumnProps(48)=   "Column(5).Visible=0"
            Splits(0)._ColumnProps(49)=   "Column(5).WrapText=1"
            Splits(0)._ColumnProps(50)=   "Column(5).Order=6"
            Splits(0)._ColumnProps(51)=   "Column(6).Width=5398"
            Splits(0)._ColumnProps(52)=   "Column(6).DividerColor=0"
            Splits(0)._ColumnProps(53)=   "Column(6)._WidthInPix=5318"
            Splits(0)._ColumnProps(54)=   "Column(6)._EditAlways=0"
            Splits(0)._ColumnProps(55)=   "Column(6)._ColStyle=66064"
            Splits(0)._ColumnProps(56)=   "Column(6).Visible=0"
            Splits(0)._ColumnProps(57)=   "Column(6).WrapText=1"
            Splits(0)._ColumnProps(58)=   "Column(6).Order=7"
            Splits(0)._ColumnProps(59)=   "Column(7).Width=2725"
            Splits(0)._ColumnProps(60)=   "Column(7).DividerColor=0"
            Splits(0)._ColumnProps(61)=   "Column(7)._WidthInPix=2646"
            Splits(0)._ColumnProps(62)=   "Column(7)._EditAlways=0"
            Splits(0)._ColumnProps(63)=   "Column(7)._ColStyle=66064"
            Splits(0)._ColumnProps(64)=   "Column(7).Visible=0"
            Splits(0)._ColumnProps(65)=   "Column(7).WrapText=1"
            Splits(0)._ColumnProps(66)=   "Column(7).Order=8"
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
            CellTips        =   1
            CellTipsWidth   =   0
            DeadAreaBackColor=   12632256
            RowDividerColor =   12632256
            RowSubDividerColor=   12632256
            DirectionAfterEnter=   1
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
            _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=34,.alignment=2,.bold=0,.fontsize=825"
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
            _StyleDefs(41)  =   "Splits(0).Columns(1).Style:id=62,.parent=43,.alignment=2"
            _StyleDefs(42)  =   "Splits(0).Columns(1).HeadingStyle:id=59,.parent=44"
            _StyleDefs(43)  =   "Splits(0).Columns(1).FooterStyle:id=60,.parent=45"
            _StyleDefs(44)  =   "Splits(0).Columns(1).EditorStyle:id=61,.parent=47"
            _StyleDefs(45)  =   "Splits(0).Columns(2).Style:id=16,.parent=43,.alignment=2"
            _StyleDefs(46)  =   "Splits(0).Columns(2).HeadingStyle:id=13,.parent=44"
            _StyleDefs(47)  =   "Splits(0).Columns(2).FooterStyle:id=14,.parent=45"
            _StyleDefs(48)  =   "Splits(0).Columns(2).EditorStyle:id=15,.parent=47"
            _StyleDefs(49)  =   "Splits(0).Columns(3).Style:id=70,.parent=43,.alignment=2,.valignment=2"
            _StyleDefs(50)  =   ":id=70,.wraptext=-1,.locked=-1"
            _StyleDefs(51)  =   "Splits(0).Columns(3).HeadingStyle:id=67,.parent=44,.alignment=2"
            _StyleDefs(52)  =   "Splits(0).Columns(3).FooterStyle:id=68,.parent=45"
            _StyleDefs(53)  =   "Splits(0).Columns(3).EditorStyle:id=69,.parent=47"
            _StyleDefs(54)  =   "Splits(0).Columns(4).Style:id=32,.parent=43"
            _StyleDefs(55)  =   "Splits(0).Columns(4).HeadingStyle:id=29,.parent=44"
            _StyleDefs(56)  =   "Splits(0).Columns(4).FooterStyle:id=30,.parent=45"
            _StyleDefs(57)  =   "Splits(0).Columns(4).EditorStyle:id=31,.parent=47"
            _StyleDefs(58)  =   "Splits(0).Columns(5).Style:id=24,.parent=43"
            _StyleDefs(59)  =   "Splits(0).Columns(5).HeadingStyle:id=21,.parent=44"
            _StyleDefs(60)  =   "Splits(0).Columns(5).FooterStyle:id=22,.parent=45"
            _StyleDefs(61)  =   "Splits(0).Columns(5).EditorStyle:id=23,.parent=47"
            _StyleDefs(62)  =   "Splits(0).Columns(6).Style:id=28,.parent=43"
            _StyleDefs(63)  =   "Splits(0).Columns(6).HeadingStyle:id=25,.parent=44"
            _StyleDefs(64)  =   "Splits(0).Columns(6).FooterStyle:id=26,.parent=45"
            _StyleDefs(65)  =   "Splits(0).Columns(6).EditorStyle:id=27,.parent=47"
            _StyleDefs(66)  =   "Splits(0).Columns(7).Style:id=20,.parent=43"
            _StyleDefs(67)  =   "Splits(0).Columns(7).HeadingStyle:id=17,.parent=44"
            _StyleDefs(68)  =   "Splits(0).Columns(7).FooterStyle:id=18,.parent=45"
            _StyleDefs(69)  =   "Splits(0).Columns(7).EditorStyle:id=19,.parent=47"
            _StyleDefs(70)  =   "Named:id=33:Normal"
            _StyleDefs(71)  =   ":id=33,.parent=0"
            _StyleDefs(72)  =   "Named:id=34:Heading"
            _StyleDefs(73)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(74)  =   ":id=34,.wraptext=-1"
            _StyleDefs(75)  =   "Named:id=35:Footing"
            _StyleDefs(76)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(77)  =   "Named:id=36:Selected"
            _StyleDefs(78)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
            _StyleDefs(79)  =   "Named:id=37:Caption"
            _StyleDefs(80)  =   ":id=37,.parent=34,.alignment=2"
            _StyleDefs(81)  =   "Named:id=38:HighlightRow"
            _StyleDefs(82)  =   ":id=38,.parent=33,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
            _StyleDefs(83)  =   "Named:id=39:EvenRow"
            _StyleDefs(84)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
            _StyleDefs(85)  =   "Named:id=40:OddRow"
            _StyleDefs(86)  =   ":id=40,.parent=33"
            _StyleDefs(87)  =   "Named:id=41:RecordSelector"
            _StyleDefs(88)  =   ":id=41,.parent=34"
            _StyleDefs(89)  =   "Named:id=42:FilterBar"
            _StyleDefs(90)  =   ":id=42,.parent=33"
         End
         Begin VB.CommandButton CmdInserirItem 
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
            Height          =   300
            Left            =   10140
            TabIndex        =   5
            Top             =   120
            Width           =   1110
         End
         Begin VB.CommandButton CmdExcluirItem 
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
            Height          =   300
            Left            =   10140
            TabIndex        =   4
            Top             =   480
            Width           =   1110
         End
         Begin VB.CommandButton CmdSolicitacoes 
            Caption         =   "&Solicitação"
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
            Left            =   10140
            TabIndex        =   45
            Top             =   840
            Width           =   1110
         End
      End
      Begin Threed.SSPanel PanPedido 
         Height          =   1065
         Left            =   75
         TabIndex        =   6
         Top             =   360
         Width           =   11325
         _Version        =   65536
         _ExtentX        =   19976
         _ExtentY        =   1879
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
         Begin VB.TextBox TxtDtPedido 
            BackColor       =   &H00E0E0E0&
            Enabled         =   0   'False
            Height          =   315
            Left            =   8820
            TabIndex        =   8
            Top             =   150
            Width           =   1230
         End
         Begin VB.TextBox TxtComprador 
            BackColor       =   &H00E0E0E0&
            Enabled         =   0   'False
            Height          =   315
            Left            =   1200
            TabIndex        =   7
            Top             =   150
            Width           =   6015
         End
         Begin MSDataListLib.DataCombo CboStatus 
            Bindings        =   "FrmPedidos.frx":05E3
            Height          =   330
            Left            =   1785
            TabIndex        =   9
            Top             =   585
            Width           =   8265
            _ExtentX        =   14579
            _ExtentY        =   582
            _Version        =   393216
            Enabled         =   0   'False
            Style           =   2
            BackColor       =   14737632
            ListField       =   "cost_tx_Descricao"
            BoundColumn     =   "cost_cd_Codigo"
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
         Begin VB.Label LblStatus 
            Caption         =   "Status do Pedido:"
            Height          =   240
            Left            =   165
            TabIndex        =   12
            Top             =   660
            Width           =   1635
         End
         Begin VB.Label LblDtPedido 
            Alignment       =   1  'Right Justify
            Caption         =   "Data do Pedido:"
            Height          =   255
            Left            =   7260
            TabIndex        =   11
            Top             =   240
            Width           =   1425
         End
         Begin VB.Label lblComprador 
            Caption         =   "Comprador:"
            Height          =   255
            Left            =   165
            TabIndex        =   10
            Top             =   240
            Width           =   1080
         End
      End
   End
   Begin Threed.SSPanel PanSolicitacoes 
      Height          =   4440
      Left            =   480
      TabIndex        =   14
      Top             =   405
      Visible         =   0   'False
      Width           =   9240
      _Version        =   65536
      _ExtentX        =   16298
      _ExtentY        =   7832
      _StockProps     =   15
      Caption         =   " Selecione os itens a serem incluídos no Pedido:"
      ForeColor       =   8388608
      BackColor       =   14737632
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
      Alignment       =   0
      Begin VB.CommandButton CmdMarcar 
         Caption         =   "&Marcar Todos"
         Height          =   300
         Left            =   3465
         TabIndex        =   18
         Top             =   4035
         Width           =   1530
      End
      Begin VB.CommandButton CmdDesmarcar 
         Caption         =   "&Desmarcar Todos"
         Height          =   300
         Left            =   5115
         TabIndex        =   17
         Top             =   4035
         Width           =   1530
      End
      Begin VB.CommandButton CmdDesistirPendentes 
         Caption         =   "&Desistir"
         Height          =   300
         Left            =   7995
         TabIndex        =   16
         Top             =   4035
         Width           =   1110
      End
      Begin VB.CommandButton CmdInserirPendentes 
         Caption         =   "&Inserir"
         Height          =   300
         Left            =   6765
         TabIndex        =   15
         Top             =   4035
         Width           =   1110
      End
      Begin TrueDBGrid70.TDBGrid GrdPendentes 
         Height          =   3675
         Left            =   135
         TabIndex        =   19
         Top             =   300
         Width           =   8985
         _ExtentX        =   15849
         _ExtentY        =   6482
         _LayoutType     =   4
         _RowHeight      =   20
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
         Columns(2).Caption=   "Centro de Custo"
         Columns(2).DataField=   ""
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   "Unidade"
         Columns(3).DataField=   ""
         Columns(3).NumberFormat=   "General Number"
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   80
         Columns(4)._MaxComboItems=   5
         Columns(4).ValueItems(0)._DefaultItem=   0
         Columns(4).ValueItems(0).Value=   "S"
         Columns(4).ValueItems(0).Value.vt=   8
         Columns(4).ValueItems(0).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
         Columns(4).ValueItems(0).DisplayValue(0)=   "bHQAADYFAABCTTYFAAAAAAAANgAAACgAAAAVAAAAFAAAAAEAGAAAAAAAAAUAAAAAAAAAAAAAAAAA"
         Columns(4).ValueItems(0).DisplayValue(1)=   "AAAAAAC9vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29"
         Columns(4).ValueItems(0).DisplayValue(2)=   "vr29vr29vr29vr0Avb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69"
         Columns(4).ValueItems(0).DisplayValue(3)=   "vb69vb69vb69vb69vb69vb69AL2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+"
         Columns(4).ValueItems(0).DisplayValue(4)=   "vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vQC9vr29vr29vr29vr29vr17eXt7eXt7eXt7eXt7eXt7"
         Columns(4).ValueItems(0).DisplayValue(5)=   "eXt7eXt7eXt7eXt7eXt7eXt7eXu9vr29vr29vr29vr0Avb69vb69vb69vb69////vb69vb69vb69"
         Columns(4).ValueItems(0).DisplayValue(6)=   "vb69vb69vb69vb69vb69vb69vb69vb69e3l7vb69vb69vb69vb69AL2+vb2+vb2+vb2+vf///72+"
         Columns(4).ValueItems(0).DisplayValue(7)=   "vQAAAAAAAL2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vXt5e72+vb2+vb2+vb2+vQC9vr29vr29vr29"
         Columns(4).ValueItems(0).DisplayValue(8)=   "vr3///+9vr0AAAAAAAAAAAC9vr29vr29vr29vr29vr29vr29vr17eXu9vr29vr29vr29vr0Avb69"
         Columns(4).ValueItems(0).DisplayValue(9)=   "vb69vb69vb69////vb69AAAAAAAAAAAAAAAAvb69vb69vb69vb69vb69vb69e3l7vb69vb69vb69"
         Columns(4).ValueItems(0).DisplayValue(10)=   "vb69AL2+vb2+vb2+vb2+vf///72+vQAAAAAAAL2+vQAAAAAAAL2+vb2+vb2+vb2+vb2+vXt5e72+"
         Columns(4).ValueItems(0).DisplayValue(11)=   "vb2+vb2+vb2+vQC9vr29vr29vr29vr3///+9vr0AAAAAAAC9vr29vr0AAAAAAAC9vr29vr29vr29"
         Columns(4).ValueItems(0).DisplayValue(12)=   "vr17eXu9vr29vr29vr29vr0Avb69vb69vb69vb69////vb69vb69AAAAvb69vb69vb69AAAAAAAA"
         Columns(4).ValueItems(0).DisplayValue(13)=   "vb69vb69vb69e3l7vb69vb69vb69vb69AL2+vb2+vb2+vb2+vf///72+vb2+vb2+vb2+vb2+vb2+"
         Columns(4).ValueItems(0).DisplayValue(14)=   "vb2+vQAAAAAAAL2+vb2+vXt5e72+vb2+vb2+vb2+vQC9vr29vr29vr29vr3///+9vr29vr29vr29"
         Columns(4).ValueItems(0).DisplayValue(15)=   "vr29vr29vr29vr29vr0AAAAAAAC9vr17eXu9vr29vr29vr29vr0Avb69vb69vb69vb69////vb69"
         Columns(4).ValueItems(0).DisplayValue(16)=   "vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69e3l7vb69vb69vb69vb69AL2+vb2+vb2+vb2+"
         Columns(4).ValueItems(0).DisplayValue(17)=   "vf///72+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vXt5e72+vb2+vb2+vb2+vQC9vr29"
         Columns(4).ValueItems(0).DisplayValue(18)=   "vr29vr29vr3///////////////////////////////////////////////+9vr29vr29vr29vr29"
         Columns(4).ValueItems(0).DisplayValue(19)=   "vr0Avb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69"
         Columns(4).ValueItems(0).DisplayValue(20)=   "vb69vb69vb69AL2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+"
         Columns(4).ValueItems(0).DisplayValue(21)=   "vb2+vb2+vb2+vb2+vb2+vQC9vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29"
         Columns(4).ValueItems(0).DisplayValue(22)=   "vr29vr29vr29vr29vr29vr29vr29vr0Avb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69"
         Columns(4).ValueItems(0).DisplayValue(23)=   "vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69AA=="
         Columns(4).ValueItems(0).DisplayValue.vt=   9
         Columns(4).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
         Columns(4).ValueItems(1)._DefaultItem=   0
         Columns(4).ValueItems(1).Value=   "N"
         Columns(4).ValueItems(1).Value.vt=   8
         Columns(4).ValueItems(1).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
         Columns(4).ValueItems(1).DisplayValue(0)=   "bHQAADYFAABCTTYFAAAAAAAANgAAACgAAAAVAAAAFAAAAAEAGAAAAAAAAAUAAAAAAAAAAAAAAAAA"
         Columns(4).ValueItems(1).DisplayValue(1)=   "AAAAAAC9vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29"
         Columns(4).ValueItems(1).DisplayValue(2)=   "vr29vr29vr29vr0Avb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69"
         Columns(4).ValueItems(1).DisplayValue(3)=   "vb69vb69vb69vb69vb69vb69AL2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+"
         Columns(4).ValueItems(1).DisplayValue(4)=   "vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vQC9vr29vr29vr29vr29vr17eXt7eXt7eXt7eXt7eXt7"
         Columns(4).ValueItems(1).DisplayValue(5)=   "eXt7eXt7eXt7eXt7eXt7eXt7eXu9vr29vr29vr29vr0Avb69vb69vb69vb69////vb69vb69vb69"
         Columns(4).ValueItems(1).DisplayValue(6)=   "vb69vb69vb69vb69vb69vb69vb69vb69e3l7vb69vb69vb69vb69AL2+vb2+vb2+vb2+vf///72+"
         Columns(4).ValueItems(1).DisplayValue(7)=   "vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vXt5e72+vb2+vb2+vb2+vQC9vr29vr29vr29"
         Columns(4).ValueItems(1).DisplayValue(8)=   "vr3///+9vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr17eXu9vr29vr29vr29vr0Avb69"
         Columns(4).ValueItems(1).DisplayValue(9)=   "vb69vb69vb69////vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69e3l7vb69vb69vb69"
         Columns(4).ValueItems(1).DisplayValue(10)=   "vb69AL2+vb2+vb2+vb2+vf///72+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vXt5e72+"
         Columns(4).ValueItems(1).DisplayValue(11)=   "vb2+vb2+vb2+vQC9vr29vr29vr29vr3///+9vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29"
         Columns(4).ValueItems(1).DisplayValue(12)=   "vr17eXu9vr29vr29vr29vr0Avb69vb69vb69vb69////vb69vb69vb69vb69vb69vb69vb69vb69"
         Columns(4).ValueItems(1).DisplayValue(13)=   "vb69vb69vb69e3l7vb69vb69vb69vb69AL2+vb2+vb2+vb2+vf///72+vb2+vb2+vb2+vb2+vb2+"
         Columns(4).ValueItems(1).DisplayValue(14)=   "vb2+vb2+vb2+vb2+vb2+vXt5e72+vb2+vb2+vb2+vQC9vr29vr29vr29vr3///+9vr29vr29vr29"
         Columns(4).ValueItems(1).DisplayValue(15)=   "vr29vr29vr29vr29vr29vr29vr29vr17eXu9vr29vr29vr29vr0Avb69vb69vb69vb69////vb69"
         Columns(4).ValueItems(1).DisplayValue(16)=   "vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69e3l7vb69vb69vb69vb69AL2+vb2+vb2+vb2+"
         Columns(4).ValueItems(1).DisplayValue(17)=   "vf///72+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vXt5e72+vb2+vb2+vb2+vQC9vr29"
         Columns(4).ValueItems(1).DisplayValue(18)=   "vr29vr29vr3///////////////////////////////////////////////+9vr29vr29vr29vr29"
         Columns(4).ValueItems(1).DisplayValue(19)=   "vr0Avb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69"
         Columns(4).ValueItems(1).DisplayValue(20)=   "vb69vb69vb69AL2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+"
         Columns(4).ValueItems(1).DisplayValue(21)=   "vb2+vb2+vb2+vb2+vb2+vQC9vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29"
         Columns(4).ValueItems(1).DisplayValue(22)=   "vr29vr29vr29vr29vr29vr29vr29vr0Avb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69"
         Columns(4).ValueItems(1).DisplayValue(23)=   "vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69AA=="
         Columns(4).ValueItems(1).DisplayValue.vt=   9
         Columns(4).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
         Columns(4).ValueItems.Count=   2
         Columns(4).Caption=   "Quantidade"
         Columns(4).DataField=   ""
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   80
         Columns(5)._MaxComboItems=   5
         Columns(5).ValueItems(0)._DefaultItem=   0
         Columns(5).ValueItems(0).Value=   "S"
         Columns(5).ValueItems(0).Value.vt=   8
         Columns(5).ValueItems(0).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
         Columns(5).ValueItems(0).DisplayValue(0)=   "bHQAABIEAABCTRIEAAAAAAAANgAAACgAAAARAAAAEwAAAAEAGAAAAAAA3AMAAAAAAAAAAAAAAAAA"
         Columns(5).ValueItems(0).DisplayValue(1)=   "AAAAAAD///////////////////////////////////////////////////////////////////8A"
         Columns(5).ValueItems(0).DisplayValue(2)=   "////////////////////////////////////////////////////////////////////AP//////"
         Columns(5).ValueItems(0).DisplayValue(3)=   "/////////////////////////////////////////////////////////////wD/////////////"
         Columns(5).ValueItems(0).DisplayValue(4)=   "//////////////////////////////////////////////////////8A////////////hIaEhIaE"
         Columns(5).ValueItems(0).DisplayValue(5)=   "hIaEhIaEhIaEhIaEhIaEhIaEhIaEhIaEhIaE////////////AP///////////4SGhP//////////"
         Columns(5).ValueItems(0).DisplayValue(6)=   "/////////////////////////4SGhP///////////wD///////////+EhoT///////////8AAAD/"
         Columns(5).ValueItems(0).DisplayValue(7)=   "//////////////////+EhoT///////////8A////////////hIaE////////AAAAAAAAAAAA////"
         Columns(5).ValueItems(0).DisplayValue(8)=   "////////////hIaE////////////AP///////////4SGhP///wAAAAAAAAAAAAAAAAAAAP//////"
         Columns(5).ValueItems(0).DisplayValue(9)=   "/////4SGhP///////////wD///////////+EhoT///8AAAAAAAD///8AAAAAAAAAAAD///////+E"
         Columns(5).ValueItems(0).DisplayValue(10)=   "hoT///////////8A////////////hIaE////AAAA////////////AAAAAAAAAAAA////hIaE////"
         Columns(5).ValueItems(0).DisplayValue(11)=   "////////AP///////////4SGhP///////////////////////wAAAAAAAP///4SGhP//////////"
         Columns(5).ValueItems(0).DisplayValue(12)=   "/wD///////////+EhoT///////////////////////////8AAAD///+EhoT///////////8A////"
         Columns(5).ValueItems(0).DisplayValue(13)=   "////////hIaE////////////////////////////////////hIaE////////////AP//////////"
         Columns(5).ValueItems(0).DisplayValue(14)=   "/4SGhISGhISGhISGhISGhISGhISGhISGhISGhISGhISGhP///////////wD/////////////////"
         Columns(5).ValueItems(0).DisplayValue(15)=   "//////////////////////////////////////////////////8A////////////////////////"
         Columns(5).ValueItems(0).DisplayValue(16)=   "////////////////////////////////////////////AP//////////////////////////////"
         Columns(5).ValueItems(0).DisplayValue(17)=   "/////////////////////////////////////wD/////////////////////////////////////"
         Columns(5).ValueItems(0).DisplayValue(18)=   "//////////////////////////////8A"
         Columns(5).ValueItems(0).DisplayValue.vt=   9
         Columns(5).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
         Columns(5).ValueItems(1)._DefaultItem=   0
         Columns(5).ValueItems(1).Value=   "N"
         Columns(5).ValueItems(1).Value.vt=   8
         Columns(5).ValueItems(1).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
         Columns(5).ValueItems(1).DisplayValue(0)=   "bHQAACYEAABCTSYEAAAAAAAANgAAACgAAAASAAAAEgAAAAEAGAAAAAAA8AMAAAAAAAAAAAAAAAAA"
         Columns(5).ValueItems(1).DisplayValue(1)=   "AAAAAAD/////////////////////////////////////////////////////////////////////"
         Columns(5).ValueItems(1).DisplayValue(2)=   "//8AAP//////////////////////////////////////////////////////////////////////"
         Columns(5).ValueItems(1).DisplayValue(3)=   "/wAA////////////////////////////////////////////////////////////////////////"
         Columns(5).ValueItems(1).DisplayValue(4)=   "AAD///////////////////////////////////////////////////////////////////////8A"
         Columns(5).ValueItems(1).DisplayValue(5)=   "AP///////////4SGhISGhISGhISGhISGhISGhISGhISGhISGhISGhISGhP///////////////wAA"
         Columns(5).ValueItems(1).DisplayValue(6)=   "////////////hIaE////////////////////////////////////hIaE////////////////AAD/"
         Columns(5).ValueItems(1).DisplayValue(7)=   "//////////+EhoT///////////////////////////////////+EhoT///////////////8AAP//"
         Columns(5).ValueItems(1).DisplayValue(8)=   "/////////4SGhP///////////////////////////////////4SGhP///////////////wAA////"
         Columns(5).ValueItems(1).DisplayValue(9)=   "////////hIaE////////////////////////////////////hIaE////////////////AAD/////"
         Columns(5).ValueItems(1).DisplayValue(10)=   "//////+EhoT///////////////////////////////////+EhoT///////////////8AAP//////"
         Columns(5).ValueItems(1).DisplayValue(11)=   "/////4SGhP///////////////////////////////////4SGhP///////////////wAA////////"
         Columns(5).ValueItems(1).DisplayValue(12)=   "////hIaE////////////////////////////////////hIaE////////////////AAD/////////"
         Columns(5).ValueItems(1).DisplayValue(13)=   "//+EhoT///////////////////////////////////+EhoT///////////////8AAP//////////"
         Columns(5).ValueItems(1).DisplayValue(14)=   "/4SGhP///////////////////////////////////4SGhP///////////////wAA////////////"
         Columns(5).ValueItems(1).DisplayValue(15)=   "hIaEhIaEhIaEhIaEhIaEhIaEhIaEhIaEhIaEhIaEhIaE////////////////AAD/////////////"
         Columns(5).ValueItems(1).DisplayValue(16)=   "//////////////////////////////////////////////////////////8AAP//////////////"
         Columns(5).ValueItems(1).DisplayValue(17)=   "/////////////////////////////////////////////////////////wAA////////////////"
         Columns(5).ValueItems(1).DisplayValue(18)=   "////////////////////////////////////////////////////////AAA="
         Columns(5).ValueItems(1).DisplayValue.vt=   9
         Columns(5).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
         Columns(5).ValueItems(2)._DefaultItem=   0
         Columns(5).ValueItems(2).Value=   ""
         Columns(5).ValueItems(2).Value.vt=   8
         Columns(5).ValueItems(2).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
         Columns(5).ValueItems(2).DisplayValue(0)=   "bHQAACYEAABCTSYEAAAAAAAANgAAACgAAAASAAAAEgAAAAEAGAAAAAAA8AMAAAAAAAAAAAAAAAAA"
         Columns(5).ValueItems(2).DisplayValue(1)=   "AAAAAAD/////////////////////////////////////////////////////////////////////"
         Columns(5).ValueItems(2).DisplayValue(2)=   "//8AAP//////////////////////////////////////////////////////////////////////"
         Columns(5).ValueItems(2).DisplayValue(3)=   "/wAA////////////////////////////////////////////////////////////////////////"
         Columns(5).ValueItems(2).DisplayValue(4)=   "AAD///////////////////////////////////////////////////////////////////////8A"
         Columns(5).ValueItems(2).DisplayValue(5)=   "AP///////////4SGhISGhISGhISGhISGhISGhISGhISGhISGhISGhISGhP///////////////wAA"
         Columns(5).ValueItems(2).DisplayValue(6)=   "////////////hIaE////////////////////////////////////hIaE////////////////AAD/"
         Columns(5).ValueItems(2).DisplayValue(7)=   "//////////+EhoT///////////////////////////////////+EhoT///////////////8AAP//"
         Columns(5).ValueItems(2).DisplayValue(8)=   "/////////4SGhP///////////////////////////////////4SGhP///////////////wAA////"
         Columns(5).ValueItems(2).DisplayValue(9)=   "////////hIaE////////////////////////////////////hIaE////////////////AAD/////"
         Columns(5).ValueItems(2).DisplayValue(10)=   "//////+EhoT///////////////////////////////////+EhoT///////////////8AAP//////"
         Columns(5).ValueItems(2).DisplayValue(11)=   "/////4SGhP///////////////////////////////////4SGhP///////////////wAA////////"
         Columns(5).ValueItems(2).DisplayValue(12)=   "////hIaE////////////////////////////////////hIaE////////////////AAD/////////"
         Columns(5).ValueItems(2).DisplayValue(13)=   "//+EhoT///////////////////////////////////+EhoT///////////////8AAP//////////"
         Columns(5).ValueItems(2).DisplayValue(14)=   "/4SGhP///////////////////////////////////4SGhP///////////////wAA////////////"
         Columns(5).ValueItems(2).DisplayValue(15)=   "hIaEhIaEhIaEhIaEhIaEhIaEhIaEhIaEhIaEhIaEhIaE////////////////AAD/////////////"
         Columns(5).ValueItems(2).DisplayValue(16)=   "//////////////////////////////////////////////////////////8AAP//////////////"
         Columns(5).ValueItems(2).DisplayValue(17)=   "/////////////////////////////////////////////////////////wAA////////////////"
         Columns(5).ValueItems(2).DisplayValue(18)=   "////////////////////////////////////////////////////////AAA="
         Columns(5).ValueItems(2).DisplayValue.vt=   9
         Columns(5).ValueItems(2)._PropDict=   "_DefaultItem,517,2"
         Columns(5).ValueItems.Count=   3
         Columns(5).Caption=   "Incluir ?"
         Columns(5).DataField=   ""
         Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(6)._VlistStyle=   0
         Columns(6)._MaxComboItems=   5
         Columns(6).Caption=   "CodReduzido"
         Columns(6).DataField=   ""
         Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   7
         Splits(0)._UserFlags=   0
         Splits(0).ExtendRightColumn=   -1  'True
         Splits(0).Locked=   -1  'True
         Splits(0).MarqueeStyle=   3
         Splits(0).RecordSelectorWidth=   503
         Splits(0).AllowColSelect=   0   'False
         Splits(0).DividerColor=   12632256
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=7"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=5292"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=5212"
         Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=74256"
         Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
         Splits(0)._ColumnProps(7)=   "Column(0).FetchStyle=1"
         Splits(0)._ColumnProps(8)=   "Column(0).AllowFocus=0"
         Splits(0)._ColumnProps(9)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(10)=   "Column(1).Width=1852"
         Splits(0)._ColumnProps(11)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(12)=   "Column(1)._WidthInPix=1773"
         Splits(0)._ColumnProps(13)=   "Column(1)._EditAlways=0"
         Splits(0)._ColumnProps(14)=   "Column(1)._ColStyle=66065"
         Splits(0)._ColumnProps(15)=   "Column(1).WrapText=1"
         Splits(0)._ColumnProps(16)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(17)=   "Column(2).Width=2566"
         Splits(0)._ColumnProps(18)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(19)=   "Column(2)._WidthInPix=2487"
         Splits(0)._ColumnProps(20)=   "Column(2)._EditAlways=0"
         Splits(0)._ColumnProps(21)=   "Column(2)._ColStyle=66064"
         Splits(0)._ColumnProps(22)=   "Column(2).WrapText=1"
         Splits(0)._ColumnProps(23)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(24)=   "Column(3).Width=1402"
         Splits(0)._ColumnProps(25)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(26)=   "Column(3)._WidthInPix=1323"
         Splits(0)._ColumnProps(27)=   "Column(3)._EditAlways=0"
         Splits(0)._ColumnProps(28)=   "Column(3)._ColStyle=66065"
         Splits(0)._ColumnProps(29)=   "Column(3).WrapText=1"
         Splits(0)._ColumnProps(30)=   "Column(3).FetchStyle=1"
         Splits(0)._ColumnProps(31)=   "Column(3).Order=4"
         Splits(0)._ColumnProps(32)=   "Column(4).Width=1905"
         Splits(0)._ColumnProps(33)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(34)=   "Column(4)._WidthInPix=1826"
         Splits(0)._ColumnProps(35)=   "Column(4)._EditAlways=0"
         Splits(0)._ColumnProps(36)=   "Column(4).AllowSizing=0"
         Splits(0)._ColumnProps(37)=   "Column(4)._ColStyle=74258"
         Splits(0)._ColumnProps(38)=   "Column(4).WrapText=1"
         Splits(0)._ColumnProps(39)=   "Column(4).FetchStyle=1"
         Splits(0)._ColumnProps(40)=   "Column(4).AllowFocus=0"
         Splits(0)._ColumnProps(41)=   "Column(4).Order=5"
         Splits(0)._ColumnProps(42)=   "Column(5).Width=1058"
         Splits(0)._ColumnProps(43)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(44)=   "Column(5)._WidthInPix=979"
         Splits(0)._ColumnProps(45)=   "Column(5)._EditAlways=0"
         Splits(0)._ColumnProps(46)=   "Column(5)._ColStyle=66065"
         Splits(0)._ColumnProps(47)=   "Column(5).WrapText=1"
         Splits(0)._ColumnProps(48)=   "Column(5).Order=6"
         Splits(0)._ColumnProps(49)=   "Column(6).Width=714"
         Splits(0)._ColumnProps(50)=   "Column(6).DividerColor=0"
         Splits(0)._ColumnProps(51)=   "Column(6)._WidthInPix=635"
         Splits(0)._ColumnProps(52)=   "Column(6)._EditAlways=0"
         Splits(0)._ColumnProps(53)=   "Column(6)._ColStyle=66064"
         Splits(0)._ColumnProps(54)=   "Column(6).Visible=0"
         Splits(0)._ColumnProps(55)=   "Column(6).WrapText=1"
         Splits(0)._ColumnProps(56)=   "Column(6).Order=7"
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
         _StyleDefs(41)  =   "Splits(0).Columns(1).Style:id=24,.parent=43,.alignment=2"
         _StyleDefs(42)  =   "Splits(0).Columns(1).HeadingStyle:id=21,.parent=44"
         _StyleDefs(43)  =   "Splits(0).Columns(1).FooterStyle:id=22,.parent=45"
         _StyleDefs(44)  =   "Splits(0).Columns(1).EditorStyle:id=23,.parent=47"
         _StyleDefs(45)  =   "Splits(0).Columns(2).Style:id=28,.parent=43"
         _StyleDefs(46)  =   "Splits(0).Columns(2).HeadingStyle:id=25,.parent=44"
         _StyleDefs(47)  =   "Splits(0).Columns(2).FooterStyle:id=26,.parent=45"
         _StyleDefs(48)  =   "Splits(0).Columns(2).EditorStyle:id=27,.parent=47"
         _StyleDefs(49)  =   "Splits(0).Columns(3).Style:id=16,.parent=43,.alignment=2"
         _StyleDefs(50)  =   "Splits(0).Columns(3).HeadingStyle:id=13,.parent=44"
         _StyleDefs(51)  =   "Splits(0).Columns(3).FooterStyle:id=14,.parent=45"
         _StyleDefs(52)  =   "Splits(0).Columns(3).EditorStyle:id=15,.parent=47"
         _StyleDefs(53)  =   "Splits(0).Columns(4).Style:id=70,.parent=43,.alignment=1,.valignment=2"
         _StyleDefs(54)  =   ":id=70,.wraptext=-1,.locked=-1"
         _StyleDefs(55)  =   "Splits(0).Columns(4).HeadingStyle:id=67,.parent=44,.alignment=2"
         _StyleDefs(56)  =   "Splits(0).Columns(4).FooterStyle:id=68,.parent=45"
         _StyleDefs(57)  =   "Splits(0).Columns(4).EditorStyle:id=69,.parent=47"
         _StyleDefs(58)  =   "Splits(0).Columns(5).Style:id=62,.parent=43,.alignment=2"
         _StyleDefs(59)  =   "Splits(0).Columns(5).HeadingStyle:id=59,.parent=44"
         _StyleDefs(60)  =   "Splits(0).Columns(5).FooterStyle:id=60,.parent=45"
         _StyleDefs(61)  =   "Splits(0).Columns(5).EditorStyle:id=61,.parent=47"
         _StyleDefs(62)  =   "Splits(0).Columns(6).Style:id=20,.parent=43"
         _StyleDefs(63)  =   "Splits(0).Columns(6).HeadingStyle:id=17,.parent=44"
         _StyleDefs(64)  =   "Splits(0).Columns(6).FooterStyle:id=18,.parent=45"
         _StyleDefs(65)  =   "Splits(0).Columns(6).EditorStyle:id=19,.parent=47"
         _StyleDefs(66)  =   "Named:id=33:Normal"
         _StyleDefs(67)  =   ":id=33,.parent=0"
         _StyleDefs(68)  =   "Named:id=34:Heading"
         _StyleDefs(69)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(70)  =   ":id=34,.wraptext=-1"
         _StyleDefs(71)  =   "Named:id=35:Footing"
         _StyleDefs(72)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(73)  =   "Named:id=36:Selected"
         _StyleDefs(74)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(75)  =   "Named:id=37:Caption"
         _StyleDefs(76)  =   ":id=37,.parent=34,.alignment=2"
         _StyleDefs(77)  =   "Named:id=38:HighlightRow"
         _StyleDefs(78)  =   ":id=38,.parent=33,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(79)  =   "Named:id=39:EvenRow"
         _StyleDefs(80)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
         _StyleDefs(81)  =   "Named:id=40:OddRow"
         _StyleDefs(82)  =   ":id=40,.parent=33"
         _StyleDefs(83)  =   "Named:id=41:RecordSelector"
         _StyleDefs(84)  =   ":id=41,.parent=34"
         _StyleDefs(85)  =   "Named:id=42:FilterBar"
         _StyleDefs(86)  =   ":id=42,.parent=33"
      End
   End
   Begin Threed.SSPanel PanCotacao 
      Height          =   4620
      Left            =   240
      TabIndex        =   20
      Top             =   350
      Visible         =   0   'False
      Width           =   9495
      _Version        =   65536
      _ExtentX        =   16748
      _ExtentY        =   8149
      _StockProps     =   15
      ForeColor       =   8388608
      BackColor       =   14737632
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
      Alignment       =   0
      Begin VB.TextBox txtDesconto 
         Height          =   285
         Left            =   1320
         TabIndex        =   47
         Top             =   4200
         Width           =   615
      End
      Begin VB.CommandButton CmdTodos 
         Caption         =   "&Todos"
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
         Left            =   3105
         TabIndex        =   25
         Top             =   360
         Width           =   690
      End
      Begin VB.TextBox TxtPrazoEntregaPadrao 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   2070
         TabIndex        =   24
         Text            =   "0"
         Top             =   360
         Width           =   495
      End
      Begin VB.CommandButton CmdGravaCotacao 
         Caption         =   "&Gravar"
         Height          =   300
         Left            =   7020
         TabIndex        =   23
         Top             =   4200
         Width           =   1110
      End
      Begin VB.CommandButton CmdDesisteCotacao 
         Caption         =   "&Desistir"
         Height          =   300
         Left            =   8250
         TabIndex        =   22
         Top             =   4200
         Width           =   1110
      End
      Begin VB.CommandButton CmdFabricante 
         Caption         =   "&Fabricante"
         Height          =   300
         Left            =   5775
         TabIndex        =   21
         Top             =   4200
         Width           =   1110
      End
      Begin TrueDBGrid70.TDBGrid GrdCotacao 
         Height          =   3390
         Left            =   60
         TabIndex        =   26
         Top             =   705
         Width           =   9360
         _ExtentX        =   16510
         _ExtentY        =   5980
         _LayoutType     =   4
         _RowHeight      =   33
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Material"
         Columns(0).DataField=   ""
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Un."
         Columns(1).DataField=   ""
         Columns(1).NumberFormat=   "General Number"
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   80
         Columns(2)._MaxComboItems=   5
         Columns(2).ValueItems(0)._DefaultItem=   0
         Columns(2).ValueItems(0).Value=   "S"
         Columns(2).ValueItems(0).Value.vt=   8
         Columns(2).ValueItems(0).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
         Columns(2).ValueItems(0).DisplayValue(0)=   "bHQAADYFAABCTTYFAAAAAAAANgAAACgAAAAVAAAAFAAAAAEAGAAAAAAAAAUAAAAAAAAAAAAAAAAA"
         Columns(2).ValueItems(0).DisplayValue(1)=   "AAAAAAC9vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29"
         Columns(2).ValueItems(0).DisplayValue(2)=   "vr29vr29vr29vr0Avb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69"
         Columns(2).ValueItems(0).DisplayValue(3)=   "vb69vb69vb69vb69vb69vb69AL2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+"
         Columns(2).ValueItems(0).DisplayValue(4)=   "vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vQC9vr29vr29vr29vr29vr17eXt7eXt7eXt7eXt7eXt7"
         Columns(2).ValueItems(0).DisplayValue(5)=   "eXt7eXt7eXt7eXt7eXt7eXt7eXu9vr29vr29vr29vr0Avb69vb69vb69vb69////vb69vb69vb69"
         Columns(2).ValueItems(0).DisplayValue(6)=   "vb69vb69vb69vb69vb69vb69vb69vb69e3l7vb69vb69vb69vb69AL2+vb2+vb2+vb2+vf///72+"
         Columns(2).ValueItems(0).DisplayValue(7)=   "vQAAAAAAAL2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vXt5e72+vb2+vb2+vb2+vQC9vr29vr29vr29"
         Columns(2).ValueItems(0).DisplayValue(8)=   "vr3///+9vr0AAAAAAAAAAAC9vr29vr29vr29vr29vr29vr29vr17eXu9vr29vr29vr29vr0Avb69"
         Columns(2).ValueItems(0).DisplayValue(9)=   "vb69vb69vb69////vb69AAAAAAAAAAAAAAAAvb69vb69vb69vb69vb69vb69e3l7vb69vb69vb69"
         Columns(2).ValueItems(0).DisplayValue(10)=   "vb69AL2+vb2+vb2+vb2+vf///72+vQAAAAAAAL2+vQAAAAAAAL2+vb2+vb2+vb2+vb2+vXt5e72+"
         Columns(2).ValueItems(0).DisplayValue(11)=   "vb2+vb2+vb2+vQC9vr29vr29vr29vr3///+9vr0AAAAAAAC9vr29vr0AAAAAAAC9vr29vr29vr29"
         Columns(2).ValueItems(0).DisplayValue(12)=   "vr17eXu9vr29vr29vr29vr0Avb69vb69vb69vb69////vb69vb69AAAAvb69vb69vb69AAAAAAAA"
         Columns(2).ValueItems(0).DisplayValue(13)=   "vb69vb69vb69e3l7vb69vb69vb69vb69AL2+vb2+vb2+vb2+vf///72+vb2+vb2+vb2+vb2+vb2+"
         Columns(2).ValueItems(0).DisplayValue(14)=   "vb2+vQAAAAAAAL2+vb2+vXt5e72+vb2+vb2+vb2+vQC9vr29vr29vr29vr3///+9vr29vr29vr29"
         Columns(2).ValueItems(0).DisplayValue(15)=   "vr29vr29vr29vr29vr0AAAAAAAC9vr17eXu9vr29vr29vr29vr0Avb69vb69vb69vb69////vb69"
         Columns(2).ValueItems(0).DisplayValue(16)=   "vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69e3l7vb69vb69vb69vb69AL2+vb2+vb2+vb2+"
         Columns(2).ValueItems(0).DisplayValue(17)=   "vf///72+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vXt5e72+vb2+vb2+vb2+vQC9vr29"
         Columns(2).ValueItems(0).DisplayValue(18)=   "vr29vr29vr3///////////////////////////////////////////////+9vr29vr29vr29vr29"
         Columns(2).ValueItems(0).DisplayValue(19)=   "vr0Avb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69"
         Columns(2).ValueItems(0).DisplayValue(20)=   "vb69vb69vb69AL2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+"
         Columns(2).ValueItems(0).DisplayValue(21)=   "vb2+vb2+vb2+vb2+vb2+vQC9vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29"
         Columns(2).ValueItems(0).DisplayValue(22)=   "vr29vr29vr29vr29vr29vr29vr29vr0Avb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69"
         Columns(2).ValueItems(0).DisplayValue(23)=   "vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69AA=="
         Columns(2).ValueItems(0).DisplayValue.vt=   9
         Columns(2).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
         Columns(2).ValueItems(1)._DefaultItem=   0
         Columns(2).ValueItems(1).Value=   "N"
         Columns(2).ValueItems(1).Value.vt=   8
         Columns(2).ValueItems(1).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
         Columns(2).ValueItems(1).DisplayValue(0)=   "bHQAADYFAABCTTYFAAAAAAAANgAAACgAAAAVAAAAFAAAAAEAGAAAAAAAAAUAAAAAAAAAAAAAAAAA"
         Columns(2).ValueItems(1).DisplayValue(1)=   "AAAAAAC9vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29"
         Columns(2).ValueItems(1).DisplayValue(2)=   "vr29vr29vr29vr0Avb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69"
         Columns(2).ValueItems(1).DisplayValue(3)=   "vb69vb69vb69vb69vb69vb69AL2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+"
         Columns(2).ValueItems(1).DisplayValue(4)=   "vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vQC9vr29vr29vr29vr29vr17eXt7eXt7eXt7eXt7eXt7"
         Columns(2).ValueItems(1).DisplayValue(5)=   "eXt7eXt7eXt7eXt7eXt7eXt7eXu9vr29vr29vr29vr0Avb69vb69vb69vb69////vb69vb69vb69"
         Columns(2).ValueItems(1).DisplayValue(6)=   "vb69vb69vb69vb69vb69vb69vb69vb69e3l7vb69vb69vb69vb69AL2+vb2+vb2+vb2+vf///72+"
         Columns(2).ValueItems(1).DisplayValue(7)=   "vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vXt5e72+vb2+vb2+vb2+vQC9vr29vr29vr29"
         Columns(2).ValueItems(1).DisplayValue(8)=   "vr3///+9vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr17eXu9vr29vr29vr29vr0Avb69"
         Columns(2).ValueItems(1).DisplayValue(9)=   "vb69vb69vb69////vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69e3l7vb69vb69vb69"
         Columns(2).ValueItems(1).DisplayValue(10)=   "vb69AL2+vb2+vb2+vb2+vf///72+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vXt5e72+"
         Columns(2).ValueItems(1).DisplayValue(11)=   "vb2+vb2+vb2+vQC9vr29vr29vr29vr3///+9vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29"
         Columns(2).ValueItems(1).DisplayValue(12)=   "vr17eXu9vr29vr29vr29vr0Avb69vb69vb69vb69////vb69vb69vb69vb69vb69vb69vb69vb69"
         Columns(2).ValueItems(1).DisplayValue(13)=   "vb69vb69vb69e3l7vb69vb69vb69vb69AL2+vb2+vb2+vb2+vf///72+vb2+vb2+vb2+vb2+vb2+"
         Columns(2).ValueItems(1).DisplayValue(14)=   "vb2+vb2+vb2+vb2+vb2+vXt5e72+vb2+vb2+vb2+vQC9vr29vr29vr29vr3///+9vr29vr29vr29"
         Columns(2).ValueItems(1).DisplayValue(15)=   "vr29vr29vr29vr29vr29vr29vr29vr17eXu9vr29vr29vr29vr0Avb69vb69vb69vb69////vb69"
         Columns(2).ValueItems(1).DisplayValue(16)=   "vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69e3l7vb69vb69vb69vb69AL2+vb2+vb2+vb2+"
         Columns(2).ValueItems(1).DisplayValue(17)=   "vf///72+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vXt5e72+vb2+vb2+vb2+vQC9vr29"
         Columns(2).ValueItems(1).DisplayValue(18)=   "vr29vr29vr3///////////////////////////////////////////////+9vr29vr29vr29vr29"
         Columns(2).ValueItems(1).DisplayValue(19)=   "vr0Avb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69"
         Columns(2).ValueItems(1).DisplayValue(20)=   "vb69vb69vb69AL2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+"
         Columns(2).ValueItems(1).DisplayValue(21)=   "vb2+vb2+vb2+vb2+vb2+vQC9vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29"
         Columns(2).ValueItems(1).DisplayValue(22)=   "vr29vr29vr29vr29vr29vr29vr29vr0Avb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69"
         Columns(2).ValueItems(1).DisplayValue(23)=   "vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69AA=="
         Columns(2).ValueItems(1).DisplayValue.vt=   9
         Columns(2).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
         Columns(2).ValueItems.Count=   2
         Columns(2).Caption=   "Qtd."
         Columns(2).DataField=   ""
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   "Preço Unitário"
         Columns(3).DataField=   ""
         Columns(3).NumberFormat=   "Standard"
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   0
         Columns(4)._MaxComboItems=   5
         Columns(4).Caption=   "Desconto (%)"
         Columns(4).DataField=   ""
         Columns(4).NumberFormat=   "General Number"
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   0
         Columns(5)._MaxComboItems=   5
         Columns(5).Caption=   "Total"
         Columns(5).DataField=   ""
         Columns(5).NumberFormat=   "Standard"
         Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(6)._VlistStyle=   0
         Columns(6)._MaxComboItems=   5
         Columns(6).Caption=   "Prazo Entrega"
         Columns(6).DataField=   ""
         Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(7)._VlistStyle=   0
         Columns(7)._MaxComboItems=   5
         Columns(7).Caption=   "Nº Parcelas"
         Columns(7).DataField=   ""
         Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(8)._VlistStyle=   0
         Columns(8)._MaxComboItems=   5
         Columns(8).Caption=   "Prazo das Parcelas"
         Columns(8).DataField=   ""
         Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(9)._VlistStyle=   0
         Columns(9)._MaxComboItems=   5
         Columns(9).Caption=   "CodReduzido"
         Columns(9).DataField=   ""
         Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(10)._VlistStyle=   0
         Columns(10)._MaxComboItems=   5
         Columns(10).Caption=   "Fabricante"
         Columns(10).DataField=   ""
         Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(11)._VlistStyle=   0
         Columns(11)._MaxComboItems=   5
         Columns(11).Caption=   "CodFabricante"
         Columns(11).DataField=   ""
         Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   12
         Splits(0)._UserFlags=   0
         Splits(0).ExtendRightColumn=   -1  'True
         Splits(0).MarqueeStyle=   4
         Splits(0).RecordSelectorWidth=   503
         Splits(0).AllowColSelect=   0   'False
         Splits(0).DividerColor=   12632256
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=12"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=5186"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=5106"
         Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=74256"
         Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
         Splits(0)._ColumnProps(7)=   "Column(0).FetchStyle=1"
         Splits(0)._ColumnProps(8)=   "Column(0).AllowFocus=0"
         Splits(0)._ColumnProps(9)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(10)=   "Column(1).Width=873"
         Splits(0)._ColumnProps(11)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(12)=   "Column(1)._WidthInPix=794"
         Splits(0)._ColumnProps(13)=   "Column(1)._EditAlways=0"
         Splits(0)._ColumnProps(14)=   "Column(1)._ColStyle=74257"
         Splits(0)._ColumnProps(15)=   "Column(1).WrapText=1"
         Splits(0)._ColumnProps(16)=   "Column(1).FetchStyle=1"
         Splits(0)._ColumnProps(17)=   "Column(1).AllowFocus=0"
         Splits(0)._ColumnProps(18)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(19)=   "Column(2).Width=1376"
         Splits(0)._ColumnProps(20)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(21)=   "Column(2)._WidthInPix=1296"
         Splits(0)._ColumnProps(22)=   "Column(2)._EditAlways=0"
         Splits(0)._ColumnProps(23)=   "Column(2).AllowSizing=0"
         Splits(0)._ColumnProps(24)=   "Column(2)._ColStyle=74258"
         Splits(0)._ColumnProps(25)=   "Column(2).WrapText=1"
         Splits(0)._ColumnProps(26)=   "Column(2).FetchStyle=1"
         Splits(0)._ColumnProps(27)=   "Column(2).AllowFocus=0"
         Splits(0)._ColumnProps(28)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(29)=   "Column(3).Width=1614"
         Splits(0)._ColumnProps(30)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(31)=   "Column(3)._WidthInPix=1535"
         Splits(0)._ColumnProps(32)=   "Column(3)._EditAlways=0"
         Splits(0)._ColumnProps(33)=   "Column(3)._ColStyle=66066"
         Splits(0)._ColumnProps(34)=   "Column(3).WrapText=1"
         Splits(0)._ColumnProps(35)=   "Column(3).Order=4"
         Splits(0)._ColumnProps(36)=   "Column(4).Width=1667"
         Splits(0)._ColumnProps(37)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(38)=   "Column(4)._WidthInPix=1588"
         Splits(0)._ColumnProps(39)=   "Column(4)._EditAlways=0"
         Splits(0)._ColumnProps(40)=   "Column(4)._ColStyle=66066"
         Splits(0)._ColumnProps(41)=   "Column(4).WrapText=1"
         Splits(0)._ColumnProps(42)=   "Column(4).Order=5"
         Splits(0)._ColumnProps(43)=   "Column(5).Width=1667"
         Splits(0)._ColumnProps(44)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(45)=   "Column(5)._WidthInPix=1588"
         Splits(0)._ColumnProps(46)=   "Column(5)._EditAlways=0"
         Splits(0)._ColumnProps(47)=   "Column(5)._ColStyle=74258"
         Splits(0)._ColumnProps(48)=   "Column(5).WrapText=1"
         Splits(0)._ColumnProps(49)=   "Column(5).AllowFocus=0"
         Splits(0)._ColumnProps(50)=   "Column(5).Order=6"
         Splits(0)._ColumnProps(51)=   "Column(6).Width=1349"
         Splits(0)._ColumnProps(52)=   "Column(6).DividerColor=0"
         Splits(0)._ColumnProps(53)=   "Column(6)._WidthInPix=1270"
         Splits(0)._ColumnProps(54)=   "Column(6)._EditAlways=0"
         Splits(0)._ColumnProps(55)=   "Column(6)._ColStyle=66066"
         Splits(0)._ColumnProps(56)=   "Column(6).WrapText=1"
         Splits(0)._ColumnProps(57)=   "Column(6).Order=7"
         Splits(0)._ColumnProps(58)=   "Column(7).Width=1455"
         Splits(0)._ColumnProps(59)=   "Column(7).DividerColor=0"
         Splits(0)._ColumnProps(60)=   "Column(7)._WidthInPix=1376"
         Splits(0)._ColumnProps(61)=   "Column(7)._EditAlways=0"
         Splits(0)._ColumnProps(62)=   "Column(7)._ColStyle=66066"
         Splits(0)._ColumnProps(63)=   "Column(7).WrapText=1"
         Splits(0)._ColumnProps(64)=   "Column(7).Order=8"
         Splits(0)._ColumnProps(65)=   "Column(8).Width=1826"
         Splits(0)._ColumnProps(66)=   "Column(8).DividerColor=0"
         Splits(0)._ColumnProps(67)=   "Column(8)._WidthInPix=1746"
         Splits(0)._ColumnProps(68)=   "Column(8)._EditAlways=0"
         Splits(0)._ColumnProps(69)=   "Column(8)._ColStyle=66066"
         Splits(0)._ColumnProps(70)=   "Column(8).WrapText=1"
         Splits(0)._ColumnProps(71)=   "Column(8).Order=9"
         Splits(0)._ColumnProps(72)=   "Column(9).Width=2725"
         Splits(0)._ColumnProps(73)=   "Column(9).DividerColor=0"
         Splits(0)._ColumnProps(74)=   "Column(9)._WidthInPix=2646"
         Splits(0)._ColumnProps(75)=   "Column(9)._EditAlways=0"
         Splits(0)._ColumnProps(76)=   "Column(9)._ColStyle=66064"
         Splits(0)._ColumnProps(77)=   "Column(9).Visible=0"
         Splits(0)._ColumnProps(78)=   "Column(9).WrapText=1"
         Splits(0)._ColumnProps(79)=   "Column(9).Order=10"
         Splits(0)._ColumnProps(80)=   "Column(10).Width=5106"
         Splits(0)._ColumnProps(81)=   "Column(10).DividerColor=0"
         Splits(0)._ColumnProps(82)=   "Column(10)._WidthInPix=5027"
         Splits(0)._ColumnProps(83)=   "Column(10)._EditAlways=0"
         Splits(0)._ColumnProps(84)=   "Column(10)._ColStyle=66064"
         Splits(0)._ColumnProps(85)=   "Column(10).WrapText=1"
         Splits(0)._ColumnProps(86)=   "Column(10).Order=11"
         Splits(0)._ColumnProps(87)=   "Column(11).Width=2725"
         Splits(0)._ColumnProps(88)=   "Column(11).DividerColor=0"
         Splits(0)._ColumnProps(89)=   "Column(11)._WidthInPix=2646"
         Splits(0)._ColumnProps(90)=   "Column(11)._EditAlways=0"
         Splits(0)._ColumnProps(91)=   "Column(11)._ColStyle=66064"
         Splits(0)._ColumnProps(92)=   "Column(11).Visible=0"
         Splits(0)._ColumnProps(93)=   "Column(11).WrapText=1"
         Splits(0)._ColumnProps(94)=   "Column(11).Order=12"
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
         _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=34,.alignment=2,.bold=0,.fontsize=825"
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
         _StyleDefs(29)  =   "Splits(0).SelectedStyle:id=48,.parent=6,.namedParent=38"
         _StyleDefs(30)  =   "Splits(0).EditorStyle:id=47,.parent=7"
         _StyleDefs(31)  =   "Splits(0).HighlightRowStyle:id=49,.parent=8,.namedParent=38,.wraptext=-1"
         _StyleDefs(32)  =   ":id=49,.appearance=0"
         _StyleDefs(33)  =   "Splits(0).EvenRowStyle:id=50,.parent=9"
         _StyleDefs(34)  =   "Splits(0).OddRowStyle:id=51,.parent=10"
         _StyleDefs(35)  =   "Splits(0).RecordSelectorStyle:id=53,.parent=11"
         _StyleDefs(36)  =   "Splits(0).FilterBarStyle:id=54,.parent=12"
         _StyleDefs(37)  =   "Splits(0).Columns(0).Style:id=66,.parent=43,.alignment=0,.valignment=2"
         _StyleDefs(38)  =   ":id=66,.wraptext=-1,.locked=-1"
         _StyleDefs(39)  =   "Splits(0).Columns(0).HeadingStyle:id=63,.parent=44,.alignment=2"
         _StyleDefs(40)  =   "Splits(0).Columns(0).FooterStyle:id=64,.parent=45"
         _StyleDefs(41)  =   "Splits(0).Columns(0).EditorStyle:id=65,.parent=47"
         _StyleDefs(42)  =   "Splits(0).Columns(1).Style:id=16,.parent=43,.alignment=2,.locked=-1"
         _StyleDefs(43)  =   "Splits(0).Columns(1).HeadingStyle:id=13,.parent=44"
         _StyleDefs(44)  =   "Splits(0).Columns(1).FooterStyle:id=14,.parent=45"
         _StyleDefs(45)  =   "Splits(0).Columns(1).EditorStyle:id=15,.parent=47"
         _StyleDefs(46)  =   "Splits(0).Columns(2).Style:id=70,.parent=43,.alignment=1,.valignment=2"
         _StyleDefs(47)  =   ":id=70,.wraptext=-1,.locked=-1"
         _StyleDefs(48)  =   "Splits(0).Columns(2).HeadingStyle:id=67,.parent=44,.alignment=2"
         _StyleDefs(49)  =   "Splits(0).Columns(2).FooterStyle:id=68,.parent=45"
         _StyleDefs(50)  =   "Splits(0).Columns(2).EditorStyle:id=69,.parent=47"
         _StyleDefs(51)  =   "Splits(0).Columns(3).Style:id=24,.parent=43,.alignment=1"
         _StyleDefs(52)  =   "Splits(0).Columns(3).HeadingStyle:id=21,.parent=44"
         _StyleDefs(53)  =   "Splits(0).Columns(3).FooterStyle:id=22,.parent=45"
         _StyleDefs(54)  =   "Splits(0).Columns(3).EditorStyle:id=23,.parent=47"
         _StyleDefs(55)  =   "Splits(0).Columns(4).Style:id=74,.parent=43,.alignment=1"
         _StyleDefs(56)  =   "Splits(0).Columns(4).HeadingStyle:id=71,.parent=44"
         _StyleDefs(57)  =   "Splits(0).Columns(4).FooterStyle:id=72,.parent=45"
         _StyleDefs(58)  =   "Splits(0).Columns(4).EditorStyle:id=73,.parent=47"
         _StyleDefs(59)  =   "Splits(0).Columns(5).Style:id=62,.parent=43,.alignment=1,.locked=-1"
         _StyleDefs(60)  =   "Splits(0).Columns(5).HeadingStyle:id=59,.parent=44"
         _StyleDefs(61)  =   "Splits(0).Columns(5).FooterStyle:id=60,.parent=45"
         _StyleDefs(62)  =   "Splits(0).Columns(5).EditorStyle:id=61,.parent=47"
         _StyleDefs(63)  =   "Splits(0).Columns(6).Style:id=28,.parent=43,.alignment=1"
         _StyleDefs(64)  =   "Splits(0).Columns(6).HeadingStyle:id=25,.parent=44"
         _StyleDefs(65)  =   "Splits(0).Columns(6).FooterStyle:id=26,.parent=45"
         _StyleDefs(66)  =   "Splits(0).Columns(6).EditorStyle:id=27,.parent=47"
         _StyleDefs(67)  =   "Splits(0).Columns(7).Style:id=32,.parent=43,.alignment=1"
         _StyleDefs(68)  =   "Splits(0).Columns(7).HeadingStyle:id=29,.parent=44"
         _StyleDefs(69)  =   "Splits(0).Columns(7).FooterStyle:id=30,.parent=45"
         _StyleDefs(70)  =   "Splits(0).Columns(7).EditorStyle:id=31,.parent=47"
         _StyleDefs(71)  =   "Splits(0).Columns(8).Style:id=58,.parent=43,.alignment=1"
         _StyleDefs(72)  =   "Splits(0).Columns(8).HeadingStyle:id=55,.parent=44"
         _StyleDefs(73)  =   "Splits(0).Columns(8).FooterStyle:id=56,.parent=45"
         _StyleDefs(74)  =   "Splits(0).Columns(8).EditorStyle:id=57,.parent=47"
         _StyleDefs(75)  =   "Splits(0).Columns(9).Style:id=20,.parent=43"
         _StyleDefs(76)  =   "Splits(0).Columns(9).HeadingStyle:id=17,.parent=44"
         _StyleDefs(77)  =   "Splits(0).Columns(9).FooterStyle:id=18,.parent=45"
         _StyleDefs(78)  =   "Splits(0).Columns(9).EditorStyle:id=19,.parent=47"
         _StyleDefs(79)  =   "Splits(0).Columns(10).Style:id=82,.parent=43"
         _StyleDefs(80)  =   "Splits(0).Columns(10).HeadingStyle:id=79,.parent=44"
         _StyleDefs(81)  =   "Splits(0).Columns(10).FooterStyle:id=80,.parent=45"
         _StyleDefs(82)  =   "Splits(0).Columns(10).EditorStyle:id=81,.parent=47"
         _StyleDefs(83)  =   "Splits(0).Columns(11).Style:id=86,.parent=43"
         _StyleDefs(84)  =   "Splits(0).Columns(11).HeadingStyle:id=83,.parent=44"
         _StyleDefs(85)  =   "Splits(0).Columns(11).FooterStyle:id=84,.parent=45"
         _StyleDefs(86)  =   "Splits(0).Columns(11).EditorStyle:id=85,.parent=47"
         _StyleDefs(87)  =   "Named:id=33:Normal"
         _StyleDefs(88)  =   ":id=33,.parent=0"
         _StyleDefs(89)  =   "Named:id=34:Heading"
         _StyleDefs(90)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(91)  =   ":id=34,.wraptext=-1"
         _StyleDefs(92)  =   "Named:id=35:Footing"
         _StyleDefs(93)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(94)  =   "Named:id=36:Selected"
         _StyleDefs(95)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(96)  =   "Named:id=37:Caption"
         _StyleDefs(97)  =   ":id=37,.parent=34,.alignment=2"
         _StyleDefs(98)  =   "Named:id=38:HighlightRow"
         _StyleDefs(99)  =   ":id=38,.parent=33,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(100) =   "Named:id=39:EvenRow"
         _StyleDefs(101) =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
         _StyleDefs(102) =   "Named:id=40:OddRow"
         _StyleDefs(103) =   ":id=40,.parent=33"
         _StyleDefs(104) =   "Named:id=41:RecordSelector"
         _StyleDefs(105) =   ":id=41,.parent=34"
         _StyleDefs(106) =   "Named:id=42:FilterBar"
         _StyleDefs(107) =   ":id=42,.parent=33"
      End
      Begin VB.Label lblTotal 
         BackColor       =   &H00E0E0E0&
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
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   2760
         TabIndex        =   49
         Top             =   4200
         Width           =   975
      End
      Begin VB.Label Label2 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Total:"
         Height          =   255
         Left            =   2160
         TabIndex        =   48
         Top             =   4200
         Width           =   495
      End
      Begin VB.Label Label1 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Desconto (%):"
         Height          =   375
         Left            =   240
         TabIndex        =   46
         Top             =   4200
         Width           =   1095
      End
      Begin VB.Label LblPrazoEntrega 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Prazo de Entrega Padrão:               (dias)"
         Height          =   255
         Left            =   150
         TabIndex        =   28
         Top             =   390
         Width           =   3015
      End
      Begin VB.Label LblFornecedor 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Cotações de: "
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   255
         Left            =   360
         TabIndex        =   27
         Top             =   -960
         Width           =   8955
      End
   End
End
Attribute VB_Name = "FrmPedidos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim XFL_CODPEDIDO As Long     'Armazena a chave
'Variáveis para viabilizar utilização dos grids unbound
Dim VFV_ITENS As New XArray        'Vetor do grid de itens de um Pedido
Dim VFV_PENDENTES As New XArray    'Vetor do grid de Pendentes para inserção nos itens de um Pedido
Dim VFV_FORNECEDORES As New XArray 'Vetor do grid de fornecedores de um Pedido
Dim VFV_COTACOES As New XArray     'Vetor do grid de Cotações de um Fornecedores
Dim XFL_COMPRADOR As Long          'codigo do Comprador para alteração
Dim XFT_STATUS As String           'Status do Pedido - deverá ser avaliado para gravação do status da solicitação
Dim XFT_SAIRSISTEMA As String      'Variável para setar a saída do formulário (usado na rotina de apagar cotação)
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
  Dim XVisualizar As Boolean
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
  
  'Pegando o Email do Solicitante quando o pedido é elaborado
  XLT_EMAIL = ""
  If CboStatus.BoundText = "S05" Then
        SubQOpenRecordset XLO_RECORDSET, "SELECT func_tx_nome, func_tx_email FROM " & _
              "Funcionarios WHERE func_cd_Operador IN (SELECT func_cd_solicitante " & _
              " FROM Solicitacoes WHERE soli_cd_codigo IN (SELECT DISTINCT soli_cd_codigo  " & _
              " FROM ItensSolicitacoes WHERE pedi_cd_pedido = " & CStr(Chave) & "))", Estatico
        
        SubQOpenRecordset XLO_RECORDSET, XLT_SQL, Estatico
        
        While Not XLO_RECORDSET.EOF
            If Not IsNull(XLO_RECORDSET!func_tx_Email) Then
               XLT_EMAIL = XLT_EMAIL + XLO_RECORDSET!func_tx_Email + ";"
               XLO_RECORDSET.MoveNext
            End If
        Wend
        
        XLO_RECORDSET.Close
  End If

'Alteração 23/07/2013
'Consulta o e-mail do gestor do centro de custo que foi emitido o pedido
  XLT_SQL = "SELECT DISTINCT Gestor.func_tx_Nome, Gestor.func_tx_Email FROM Solicitacoes " & _
            "INNER JOIN ItensSolicitacoes ON ItensSolicitacoes.soli_cd_Codigo = Solicitacoes.soli_cd_codigo " & _
            "INNER JOIN Funcionarios ON Funcionarios.func_cd_Operador = Solicitacoes.func_cd_Solicitante " & _
            "INNER JOIN CentroResultados ON CentroResultados.cere_cd_Pcr = Solicitacoes.cere_cd_Pcr " & _
            "INNER JOIN Funcionarios Gestor on Gestor.func_cd_Operador = CentroResultados.func_cd_gestor " & _
            "WHERE ItensSolicitacoes.pedi_cd_Pedido = " & CStr(Chave)
  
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
'  SubQOpenRecordset XLO_RECORDSET, "SELECT func_tx_nome, func_tx_email FROM " & _
'        "Funcionarios WHERE func_cd_Operador in (SELECT func_cd_Autorizador " & _
'        " FROM Solicitacoes WHERE soli_cd_codigo in (SELECT DISTINCT soli_cd_codigo  " & _
'        " FROM ItensSolicitacoes WHERE pedi_cd_pedido = " & CStr(Chave) & "))", Estatico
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
  
  If CboStatus.BoundText = "S08" Then
        XLT_MENSAGEM = "Status: " & CboStatus.Text & ". As cotações para o pedido com as solicitações nº: " & XLT_SOLICITACAO & " já foram cadastradas. Favor definir os vencedores."
  Else
        XLT_MENSAGEM = "Status: " & CboStatus.Text & ". Pedido com as solicitações nº: " & XLT_SOLICITACAO
  End If
  
  With FrmEnviarEmail
       .Servidor = XLT_SERVIDOR
       .Porta = XLT_PORTA
       .Assunto = "PEDIDO DE COTAÇÃO nº " & Chave
       .Mensagem = XLT_MENSAGEM
       .Destinatario = XLT_EMAIL
       .Remetente = XLT_REMETENTE
       .Show vbModal
  End With
  
  Me.MousePointer = vbDefault

End Sub
'alimenta o grid de itens
Sub subAlimentaGridForn(XLV_CODIGO As Variant)
    Dim XLT_SQL As String
    XLT_SQL = "SELECT FornecedoresPedidos.*, FornClientes.focl_tx_RazaoSocial, FornClientes.focl_tx_Fone, FornClientes.focl_tx_Fax, FornClientes.focl_tx_EMail FROM FornClientes RIGHT JOIN FornecedoresPedidos ON FornClientes.focl_cd_FornCli = FornecedoresPedidos.focl_cd_FornCli WHERE pedi_cd_Pedido = " & CStr(XLV_CODIGO) & " ORDER BY focl_tx_RazaoSocial"
    subCarregaVetor XLT_SQL, Array("focl_tx_RazaoSocial", "focl_tx_Fone", "focl_tx_FAX", _
                                         "focl_tx_Email", "", "focl_cd_FornCli", "fope_dt_Cotacao"), _
                    VFV_FORNECEDORES, GrdFornecedores
End Sub

'alimenta o grid de itens
Sub subAlimentaGrid(XLV_CODIGO As Variant)
    Dim XLT_SQL As String
    
    'XLT_SQL = "SELECT ItensSolicitacoes.*, Materiais.mate_tx_NomeBase, ControleStatus.cost_tx_Descricao FROM (Materiais INNER JOIN ItensSolicitacoes ON Materiais.mate_cd_Reduzido = ItensSolicitacoes.mate_cd_Reduzido) LEFT JOIN ControleStatus ON ItensSolicitacoes.itso_tx_Status = ControleStatus.cost_cd_Codigo WHERE pedi_cd_Pedido = " & CStr(XLV_CODIGO) & " ORDER BY mate_tx_NomeBase"
    
    ' Alterado em 14/06/2022 - Paulo Garcia
    ' Retornado o SQL anterior, descartando o JOIN com a tabela de cotações, substituindo o campo cofo_me_Justificativa por ''
    ' -----------------------------------------------------------------------
    'XLT_SQL = "SELECT ItensSolicitacoes.*, Materiais.mate_tx_NomeBase, ControleStatus.cost_tx_Descricao, cofo_me_Justificativa FROM (Materiais INNER JOIN ItensSolicitacoes ON Materiais.mate_cd_Reduzido = ItensSolicitacoes.mate_cd_Reduzido) LEFT JOIN ControleStatus ON ItensSolicitacoes.itso_tx_Status = ControleStatus.cost_cd_Codigo INNER JOIN CotacoesFornecedores ON CotacoesFornecedores.pedi_cd_Pedido = ItensSolicitacoes.pedi_cd_Pedido AND CotacoesFornecedores.mate_cd_Reduzido = ItensSolicitacoes.mate_cd_Reduzido WHERE ItensSolicitacoes.pedi_cd_Pedido = " & CStr(XLV_CODIGO) & " ORDER BY mate_tx_NomeBase"
    
    XLT_SQL = "SELECT ItensSolicitacoes.*, Materiais.mate_tx_NomeBase, ControleStatus.cost_tx_Descricao, '' AS cofo_me_Justificativa FROM (Materiais INNER JOIN ItensSolicitacoes ON Materiais.mate_cd_Reduzido = ItensSolicitacoes.mate_cd_Reduzido) LEFT JOIN ControleStatus ON ItensSolicitacoes.itso_tx_Status = ControleStatus.cost_cd_Codigo WHERE pedi_cd_Pedido = " & CStr(XLV_CODIGO) & " ORDER BY mate_tx_NomeBase"
    
    subCarregaVetor XLT_SQL, Array("mate_tx_nomebase", "soli_cd_codigo", "unfo_cd_UnidadeFornecimento", _
                                         "itso_nr_Quantidade", "cofo_me_Justificativa", "", "cost_tx_Descricao", "mate_cd_reduzido"), _
                    VFV_ITENS, FrmPedidos.TDBGrid1
End Sub

Sub subGravaFornecedores()
    Dim XLT_STATUS As String
    Dim XLT_SQL As String
    
    GrdFornecedores.MoveFirst
    Do While Not GrdFornecedores.EOF
        XLT_STATUS = GrdFornecedores.Columns("Situacao")
        If XLT_STATUS = "E" Then   'Exclusão do registro
            XLT_SQL = "DELETE FROM FornecedoresPedidos WHERE pedi_cd_Pedido = " & Str(Chave) & " AND focl_cd_FornCli = " & GrdFornecedores.Columns("CodFornecedor")
            Conexao.Execute XLT_SQL
        ElseIf XLT_STATUS <> "" Then
            XLT_SQL = "INSERT INTO FornecedoresPedidos (pedi_cd_Pedido, focl_cd_FornCli) VALUES (" & Str(Chave) & ", " & GrdFornecedores.Columns("CodFornecedor") & ")"
            Conexao.Execute XLT_SQL
        End If
        
        GrdFornecedores.MoveNext
    Loop
End Sub

Private Sub CboFornecedor_Change()
    If CboFornecedor.Text <> "" Then
        DatCboFornecedor.Recordset.Bookmark = CboFornecedor.SelectedItem
    End If
End Sub

'desabilita botoes de unidades
Sub subDesabilitaBotoes()
    CmdInserirItem.Enabled = False
    CmdExcluirItem.Enabled = False
End Sub

Private Sub CmdApagarCotacoes_Click()
    Dim XLS_EXISTECOTACAO As String

    If Not FunVerifica_Permissao("FrmPedidos", 5) Then Exit Sub
    
    If GrdFornecedores.Columns("Fornecedor").Text <> "" Then
        If GrdFornecedores.Columns("Situacao").Text <> "E" Then
            If MsgBox("Confirma exclusão das cotações do fornecedor selecionado?", vbYesNo + vbCritical, "CUIDADO") = vbNo Then 'Confirma exclusão
                Exit Sub
            End If
            Conexao.Execute "DELETE FROM CotacoesFornecedores WHERE pedi_cd_Pedido = " & CStr(Chave) & " AND focl_cd_FornCli = " & GrdFornecedores.Columns("CodFornecedor").Text
            GrdFornecedores.Columns("Data da Cotação").Text = ""
            Conexao.Execute "UPDATE FornecedoresPedidos SET fope_dt_Cotacao = Null WHERE pedi_cd_Pedido = " & CStr(Chave) & " AND focl_cd_FornCli = " & GrdFornecedores.Columns("CodFornecedor").Text
            GrdFornecedores.MoveFirst
            XLS_EXISTECOTACAO = "N"
            Do While Not GrdFornecedores.EOF
                If GrdFornecedores.Columns("Data da Cotação").Text <> "" Then
                    XLS_EXISTECOTACAO = "S"
                End If
                GrdFornecedores.MoveNext
            Loop
            
            'O Status e a data de cotação em branco devem ser gravadas logo pois não há
            'botão de gravação
            If XLS_EXISTECOTACAO = "S" Then
                CboStatus.BoundText = "S07"
            Else
                CboStatus.BoundText = "S05"
            End If
            XFT_SAIRSISTEMA = "N"
            Call CmdGravar_Click
            GrdFornecedores.SetFocus
            GrdFornecedores.MoveFirst
        Else
            MsgBox "Este registro está marcado para exclusão, inclusive as suas cotações.", vbCritical + vbOKOnly, "CUIDADO"
            Exit Sub
        End If
        GrdFornecedores.Update
    End If
End Sub

Private Sub CmdCarta_Click()
    Dim XLT_SQL As String
    Dim XLO_CHECK As Object
    'Gravando a data do envio da cotação
    If MsgBox("Confirma o registro da data de envio da Carta de Cotação para o fornecedor selecionado?", vbYesNo + vbCritical, "CUIDADO") = vbNo Then 'Confirma exclusão
        Exit Sub
    End If
    Conexao.Execute _
      "UPDATE FornecedoresPedidos SET " & _
      "fope_dt_envioPCotacao = " & FunNuloData(Now, NomeSgbd) & _
      " WHERE pedi_cd_pedido = " & CStr(Chave) & _
      " AND focl_cd_forncli = " & GrdFornecedores.Columns("CodFornecedor").Value
    
    'Atualizando Status do Pedido
    SubQOpenRecordset XLO_CHECK, "SELECT * FROM Pedidos WHERE pedi_cd_Pedido = " & CStr(Chave), Dinamico
    If Val(Right(XLO_CHECK!pedi_tx_Status, 2)) < 6 Then
        XLO_CHECK!pedi_tx_Status = "S06"
        XLO_CHECK.Update
        CboStatus.BoundText = "S06"
    End If
    XLO_CHECK.Close
    'Atualizando Status da Solicitação
    TDBGrid1.MoveFirst
    Do While Not TDBGrid1.EOF
        SubQOpenRecordset XLO_CHECK, "SELECT * FROM Solicitacoes WHERE soli_cd_Codigo = " & TDBGrid1.Columns("Solicitação"), Dinamico
        If Val(Right(XLO_CHECK!soli_tx_Status, 2)) < 6 Then
            XLO_CHECK!soli_tx_Status = "S06"
            XLO_CHECK.Update
        End If
        XLO_CHECK.Close
        TDBGrid1.MoveNext
    Loop
    TDBGrid1.MoveFirst
    
    If XGB_EMAIL Then
        Call subEnviarEmailMudancaStatus
    End If
    
End Sub

Private Sub CmdConsultaFornecedor_Click()
    Dim XLT_XINSERIRANT As String
    Dim XLV_CHAVEANT As Variant
    
    FrmPedidos.MousePointer = vbHourglass
    XLT_XINSERIRANT = XInserir
    XLV_CHAVEANT = Chave
    Chave = GrdFornecedores.Columns("CodFornecedor")
    XInserir = "C"
    FornClie = "F"
    Pessoa = "J"
    FrmFornecedores.Show 1
    XInserir = XLT_XINSERIRANT
    Chave = XLV_CHAVEANT
    FrmPedidos.MousePointer = vbDefault
End Sub

Private Sub CmdCotacoes_Click()
  'Preparação dos dados que comporão o grid de cotações
  Dim XLO_ITENS As Object
  Dim XLO_UNIDADE As Object
  Dim XLL_X As Integer
  Dim XLT_ACHOU As String
  Dim XLT_CODUNIDADE As String
  Dim XLS_QTDFORNECIMENTO As Single
  Dim XLT_SQL As String
  Dim TOTALCOTACAO As Double
  
  CmdGravar.Enabled = False
  CmdDesistir.Enabled = False
  txtDesconto.Text = ""
  
  'Avisar se não tiver itens de solicitações cadastradas
  TDBGrid1.MoveFirst
  If TDBGrid1.Columns("Material") = "" Then
    MsgBox "Não existem materiais cadastrados para serem cotados.", vbCritical + vbOKOnly, "ATENÇÃO"
    CmdGravar.Enabled = True
    CmdDesistir.Enabled = True
    Exit Sub
  End If
  
  XLT_SQL = "SELECT * FROM ConsCOMitensCotacao WHERE pedi_cd_Pedido = " & CStr(Chave) & " AND focl_cd_FornCli = " & GrdFornecedores.Columns("CodFornecedor") & " ORDER BY mate_tx_NomeBase"
  SubQOpenRecordset XLO_ITENS, XLT_SQL, "Estatico"
  If Not XLO_ITENS.EOF Then
    'Se já existir registros em CotacoesFornecedores deve preencher
    'o grid a partir de um SQL
    subCarregaVetor XLT_SQL, Array("mate_tx_nomebase", "cofo_cd_UnidadeFornecimento", "cofo_nr_Quantidade", _
                                   "cofo_vl_Valor", "cofo_nr_PercDesconto", "TOTAL", "cofo_nr_PrazoEntrega", "cofo_nr_Parcelas", _
                                   "cofo_nr_PrazoParcela1", "mate_cd_Reduzido", "fabr_tx_RazaoSocial", "fabr_cd_Codigo", "cofo_nr_PercDescontoCompra"), _
                    VFV_COTACOES, GrdCotacao
     
    'Cássio 26/07/13
    'Totalizar valor da cotação
    TOTALCOTACAO = 0
    XLO_ITENS.MoveFirst
    Do While Not XLO_ITENS.EOF
        TOTALCOTACAO = TOTALCOTACAO + XLO_ITENS!total
        XLO_ITENS.MoveNext
    Loop
    XLO_ITENS.MoveFirst
    
    If Not IsNull(XLO_ITENS!cofo_nr_PercDescontoCompra) Then
        txtDesconto.Text = XLO_ITENS!cofo_nr_PercDescontoCompra
        lblTotal.Caption = Format(TOTALCOTACAO * (1 - (XLO_ITENS!cofo_nr_PercDescontoCompra / 100)), "standard")
    Else
        lblTotal.Caption = Format(TOTALCOTACAO, "standard")
    End If
    
  Else
    'Este caso é para quando ainda não existir registros em CotacoesFornecedores
    'para o fornecedor selecionado
    VFV_COTACOES.ReDim 0, 0, 0, GrdCotacao.Columns.Count - 1
    VFV_COTACOES.Clear
    GrdCotacao.Array = VFV_COTACOES
    SubQOpenRecordset XLO_ITENS, "SELECT * FROM ConsCOMitensSolicitacoes WHERE pedi_cd_Pedido = " & CStr(Chave) & " ORDER BY mate_tx_NomeBase", "Estatico"
    XLO_ITENS.MoveFirst
    Do While Not XLO_ITENS.EOF
      XLS_QTDFORNECIMENTO = Val(FunNulo(XLO_ITENS!QTDFORNECIMENTO)) 'Patrícia- Linha alterada em 28/05/08- Foram inseridas as funções "Val(FunNulo(" para não gerar erro quando o valor de XLO_ITENS!QTDFORNECIMENTO for nulo.
      SubQOpenRecordset XLO_UNIDADE, "SELECT * FROM UnidadesFornecimento WHERE mate_cd_Reduzido = " & CStr(XLO_ITENS!mate_cd_Reduzido) & " AND unfo_bl_UnidadeFornecimento = 'S'", "Estatico"
      If Not (XLO_UNIDADE.EOF) Then 'If inserido em 19/08/08 - Patrícia
        XLT_CODUNIDADE = XLO_UNIDADE!unfo_cd_UnidadeFornecimento
        XLO_UNIDADE.Close
      Else
        MsgBox "A unidade de Controle Padrão e/ou Fornecimento do material " & CStr(XLO_ITENS!mate_cd_Reduzido) & " Não foi definida!.", vbCritical + vbOKOnly, "ATENÇÃO"
        XLO_UNIDADE.Close
        Exit Sub
      End If
      
      XLT_ACHOU = "N"
      For XLL_X = 0 To VFV_COTACOES.UpperBound(1)
        If XLO_ITENS!mate_cd_Reduzido = Val(VFV_COTACOES(XLL_X, 9)) Then
            subSetaVal VFV_COTACOES, XLL_X, 2, (VFV_COTACOES(XLL_X, 2) + XLS_QTDFORNECIMENTO)
            XLT_ACHOU = "S"
        End If
      Next
      If XLT_ACHOU = "N" Then
        'Acrescentar novo item no vetor
        If VFV_COTACOES.UpperBound(1) <> 0 Or VFV_COTACOES(0, 0) <> Empty Then
            VFV_COTACOES.Insert 1, VFV_COTACOES.UpperBound(1) + 1
        End If
        XLL_X = VFV_COTACOES.UpperBound(1)
'        subSetaVal VFV_COTACOES, XLL_X, 0, XLO_ITENS!mate_tx_NomeBase
'        subSetaVal VFV_COTACOES, XLL_X, 1, CStr(XLT_CODUNIDADE)
'        subSetaVal VFV_COTACOES, XLL_X, 2, CStr(XLS_QTDFORNECIMENTO)
'        subSetaVal VFV_COTACOES, XLL_X, 3, "0"
'        subSetaVal VFV_COTACOES, XLL_X, 4, "0"
'        subSetaVal VFV_COTACOES, XLL_X, 5, "0"
'        subSetaVal VFV_COTACOES, XLL_X, 6, "1"
'        subSetaVal VFV_COTACOES, XLL_X, 7, "0"
'        subSetaVal VFV_COTACOES, XLL_X, 8, CStr(XLO_ITENS!mate_cd_Reduzido)
         
         subSetaVal VFV_COTACOES, XLL_X, 0, XLO_ITENS!mate_tx_NomeBase
         subSetaVal VFV_COTACOES, XLL_X, 1, CStr(XLT_CODUNIDADE)
         subSetaVal VFV_COTACOES, XLL_X, 2, CStr(XLS_QTDFORNECIMENTO)
         subSetaVal VFV_COTACOES, XLL_X, 3, "0"
         subSetaVal VFV_COTACOES, XLL_X, 4, "0"
         subSetaVal VFV_COTACOES, XLL_X, 5, "0"
         subSetaVal VFV_COTACOES, XLL_X, 6, "0"
         subSetaVal VFV_COTACOES, XLL_X, 7, "1"
         subSetaVal VFV_COTACOES, XLL_X, 8, "0"
         subSetaVal VFV_COTACOES, XLL_X, 9, CStr(XLO_ITENS!mate_cd_Reduzido)
         
      End If
      XLO_ITENS.MoveNext
    Loop
    GrdCotacao.ReBind
    GrdCotacao.MoveFirst
  End If
  
  LblFornecedor.Caption = "Cotações de: " & GrdFornecedores.Columns("Fornecedor")
  subCentralizaPainel PanCotacao, Me
  PanCotacao.Visible = True
  PanCotacao.Enabled = True
  
  GrdCotacao.SetFocus
End Sub

Private Sub CmdDesisteCotacao_Click()
    CmdGravar.Enabled = True
    CmdDesistir.Enabled = True
    
    PanCotacao.Visible = False
    PanCotacao.Enabled = False
    
    GrdFornecedores.SetFocus
End Sub

Private Sub CmdDesisteFab_Click()
  CmdFabricante.Enabled = True
  CmdGravaCotacao.Enabled = True
  CmdDesisteCotacao.Enabled = True
  PanFabricante.Visible = False
End Sub

' Cancela operacao
Private Sub CmdDesistir_Click()
  If XInserir = "F" Then
    Call subGravaFornecedores
  End If
  XGB_RESPOSTA = False
  Unload Me
End Sub

Private Sub CmdDesmarcar_Click()
    GrdPendentes.MoveFirst
    Do While Not GrdPendentes.EOF
        GrdPendentes.Columns("Incluir ?") = "N"
        GrdPendentes.MoveNext
    Loop
    GrdPendentes.MoveFirst
End Sub

Private Sub CmdExcluirFornecedor_Click()
    If GrdFornecedores.Columns("Fornecedor").Text <> "" Then
        GrdFornecedores.Enabled = False
        If GrdFornecedores.Columns("Situacao").Text <> "E" Then
            If MsgBox("Confirma Remoção do Registro ?", vbYesNo + vbCritical, "CUIDADO") = vbYes Then 'Confirma exclusão
                If GrdFornecedores.Columns("Situacao").Text <> "" Then
                    GrdFornecedores.Delete
                Else
                    GrdFornecedores.Columns("Situacao").Text = "E"
                End If
            End If
        Else
            If MsgBox("Cancela Remoção do Registro ?", vbYesNo + vbCritical, "CUIDADO") = vbYes Then 'Confirma exclusão
                GrdFornecedores.Columns("Situacao").Text = ""
            End If
        End If
        GrdFornecedores.Enabled = True
        GrdFornecedores.Update
    End If
End Sub

Private Sub CmdExcluirItem_Click()
    If Len(Trim(TDBGrid1.Columns("Material").Text)) <> 0 Then
        subDesabilitaBotoes
        TDBGrid1.Enabled = False
        If TDBGrid1.Columns("Situacao").Text <> "E" Then
            If MsgBox("Confirma Remoção do Registro ?", vbYesNo + vbCritical, "CUIDADO") = vbYes Then 'Confirma exclusão
                TDBGrid1.Columns("Situacao").Text = "E"
            End If
        Else
            If MsgBox("Cancela Remoção do Registro ?", vbYesNo + vbCritical, "CUIDADO") = vbYes Then 'Confirma exclusão
                TDBGrid1.Columns("Situacao").Text = ""
            End If
        End If
        TDBGrid1.Enabled = True
        TDBGrid1.Update
        subHabilitaBotoes
    End If
End Sub

'habilita botoes de Itens
Sub subHabilitaBotoes()
  CmdInserirItem.Enabled = True
  CmdExcluirItem.Enabled = True
End Sub

Private Sub CmdFabricante_Click()
  CmdFabricante.Enabled = False
  CmdGravaCotacao.Enabled = False
  CmdDesisteCotacao.Enabled = False
  CboFabricante.BoundText = GrdCotacao.Columns("CodFabricante")
  subCentralizaPainel PanFabricante, Me
  PanFabricante.Visible = True
End Sub

Private Sub CmdGravaCotacao_Click()
    Dim XLT_SQL As String
    Dim XLT_CODFORNECEDOR As String
    Dim XLO_CHECK As Object
    Dim XLT_ACHOU As String
    Dim XLT_STATUSPEDIDO As String
    
    Conexao.BeginTrans
    
    'Checar se fornecedor já foi gravado em FornecedoresPedido
    'Se não estiver gravado, grava e faz Status = "" (no vetor) para não gravar de novo
    XLT_CODFORNECEDOR = GrdFornecedores.Columns("CodFornecedor")
    If GrdFornecedores.Columns("Situacao") <> "E" And GrdFornecedores.Columns("Situacao") <> "" Then
        XLT_SQL = "INSERT INTO FornecedoresPedidos (pedi_cd_Pedido, focl_cd_FornCli, fope_dt_Cotacao) VALUES (" & Str(Chave) & ", " & XLT_CODFORNECEDOR & ", " & FunNuloData(Now, NomeSgbd) & ")"
        GrdFornecedores.Columns("Situacao") = ""
    Else
        XLT_SQL = "UPDATE FornecedoresPedidos SET fope_dt_Cotacao = " & FunNuloData(Now, NomeSgbd) & " WHERE pedi_cd_Pedido = " & CStr(Chave) & " AND focl_cd_FornCli = " & XLT_CODFORNECEDOR
    End If
    GrdFornecedores.Columns("Data da Cotação") = Format(Now, "dd/mm/yyyy")
    Conexao.Execute XLT_SQL
    
    'Para cada material deve checar existencia do registro e INSERT ou UPDATE
    GrdCotacao.MoveFirst
    Do While Not GrdCotacao.EOF
       SubQOpenRecordset XLO_CHECK, "SELECT * FROM CotacoesFornecedores WHERE pedi_cd_Pedido = " & CStr(Chave) & " AND focl_cd_FornCli = " & XLT_CODFORNECEDOR & " AND mate_cd_Reduzido = " & GrdCotacao.Columns("CodReduzido"), Dinamico
       
       If XLO_CHECK.EOF Then
            XLO_CHECK.AddNew
            XLO_CHECK!mate_cd_Reduzido = CLng(GrdCotacao.Columns("CodReduzido"))
            XLO_CHECK!pedi_cd_Pedido = Chave
            XLO_CHECK!focl_cd_forncli = CLng(XLT_CODFORNECEDOR)
       End If
       XLO_CHECK!cofo_vl_valor = CSng(GrdCotacao.Columns("Preço Unitário"))
       XLO_CHECK!cofo_nr_PrazoEntrega = CLng(GrdCotacao.Columns("Prazo Entrega"))
       XLO_CHECK!cofo_nr_parcelas = CLng(GrdCotacao.Columns("Nº Parcelas"))
       XLO_CHECK!cofo_nr_PrazoParcela1 = CLng(GrdCotacao.Columns("Prazo das Parcelas"))
       XLO_CHECK!cofo_nr_Quantidade = CSng(GrdCotacao.Columns("Qtd."))
       XLO_CHECK!cofo_cd_UnidadeFornecimento = GrdCotacao.Columns("Un.")
       If GrdCotacao.Columns("CodFabricante") <> "" Then
           XLO_CHECK!fabr_cd_Codigo = CLng(GrdCotacao.Columns("CodFabricante"))
       Else
           XLO_CHECK!fabr_cd_Codigo = Null
       End If
       If GrdCotacao.Columns("Desconto (%)") <> "" Then
            XLO_CHECK!cofo_nr_PercDesconto = CDbl(GrdCotacao.Columns("Desconto (%)"))
       End If
       If txtDesconto.Text <> "" And IsNumeric(txtDesconto.Text) Then
            XLO_CHECK!cofo_nr_PercDescontoCompra = CDbl(txtDesconto.Text)
       End If
       XLO_CHECK.Update
       XLO_CHECK.Close
        
       GrdCotacao.MoveNext
    Loop
    
    'Atualizar o Status do Pedido e da Solicitação de acordo com as cotações já cadastradas
    XLT_ACHOU = "N"
    GrdFornecedores.MoveFirst
    Do While Not GrdFornecedores.EOF
        If GrdFornecedores.Columns("Data da Cotação") = "" Then
            XLT_ACHOU = "S"
        End If
        GrdFornecedores.MoveNext
    Loop
    GrdFornecedores.MoveFirst
    'Atualizando Status do Pedido
    SubQOpenRecordset XLO_CHECK, "SELECT * FROM Pedidos WHERE pedi_cd_Pedido = " & CStr(Chave), Dinamico
    XLT_STATUSPEDIDO = ""
    If Val(Right(XLO_CHECK!pedi_tx_Status, 2)) < 13 Then
        If XLT_ACHOU = "S" Then
            XLO_CHECK!pedi_tx_Status = "S07"
            XLT_STATUSPEDIDO = "S07"
        Else
            XLO_CHECK!pedi_tx_Status = "S08"
            XLT_STATUSPEDIDO = "S08"
        End If
        XLO_CHECK.Update
    End If
    XLO_CHECK.Close
    'Atualizando Status da Solicitação
    TDBGrid1.MoveFirst
    Do While Not TDBGrid1.EOF
        'Gravar o Status nos itens
        If XLT_STATUSPEDIDO <> "" Then
            XLT_SQL = "UPDATE ItensSolicitacoes SET itso_tx_Status = '" & XLT_STATUSPEDIDO & "' WHERE soli_cd_Codigo = " & TDBGrid1.Columns("Solicitação") & " AND mate_cd_Reduzido = " & TDBGrid1.Columns("CodReduzido")
            Conexao.Execute XLT_SQL
        End If
        'Gravar o Status na Solicitacao
        SubQOpenRecordset XLO_CHECK, "SELECT * FROM Solicitacoes WHERE soli_cd_Codigo = " & TDBGrid1.Columns("Solicitação"), Dinamico
        If Val(Right(XLO_CHECK!soli_tx_Status, 2)) < 9 Then
            XLO_CHECK!soli_tx_Status = "S08"
            CboStatus.BoundText = "S08"
            XLO_CHECK.Update
        End If
        XLO_CHECK.Close
        TDBGrid1.MoveNext
    Loop
    TDBGrid1.MoveFirst

    Conexao.CommitTrans
    
    CmdGravar.Enabled = True
    CmdDesistir.Enabled = True
    
    PanCotacao.Visible = False
    PanCotacao.Enabled = False
    
    GrdFornecedores.SetFocus
    
    If XGB_EMAIL Then
        Call subEnviarEmailMudancaStatus
    End If
    
End Sub

Private Sub CmdGravaFab_Click()
    GrdCotacao.Columns("CodFabricante") = CboFabricante.BoundText
    GrdCotacao.Columns("Fabricante") = CboFabricante.Text
    Call CmdDesisteFab_Click
End Sub

Private Sub CmdInserirFornecedor_Click()
  If CboFornecedor.Text <> "" Then
    If Not funAchouNoGridFornecedores(CboFornecedor.BoundText) Then
        subInsereRegistroVetor Array(DatCboFornecedor.Recordset.Fields("focl_tx_RazaoSocial").Value, _
                           DatCboFornecedor.Recordset.Fields("focl_tx_Fone").Value, _
                           DatCboFornecedor.Recordset.Fields("focl_tx_FAX").Value, _
                           DatCboFornecedor.Recordset.Fields("focl_tx_EMail").Value, _
                           "I", _
                           DatCboFornecedor.Recordset.Fields("focl_cd_FornCli").Value, ""), _
                       VFV_FORNECEDORES, GrdFornecedores
    End If
    CmdExcluirFornecedor.Enabled = True
    CmdConsultaFornecedor.Enabled = True
    CmdCarta.Enabled = True
    CmdProtocolo.Enabled = True
    CmdCotacoes.Enabled = True
  End If
End Sub

Private Sub CmdInserirItem_Click()
    Dim XLT_SQL As String
    
    subDesabilitaBotoes
    TDBGrid1.Enabled = False
    
    'Só mostrar as solicitações aprovadas, pendentes
    'e da empresa que se esta trabalhando
    XLT_SQL = "SELECT * FROM ConsCOMitensPedidos WHERE pedi_cd_pedido is null AND STATUS > 2 AND empr_cd_Empresa = " & CStr(PCodEmpresa) & " ORDER BY soli_cd_codigo, mate_tx_nomebase"
    subCarregaVetor XLT_SQL, Array("mate_tx_nomebase", "soli_cd_codigo", "cere_tx_Descricao", "unfo_cd_UnidadeFornecimento", _
                                         "itso_nr_Quantidade", "", "mate_cd_reduzido"), _
                    VFV_PENDENTES, FrmPedidos.GrdPendentes

    GrdPendentes.MoveFirst
    If GrdPendentes.Columns("Material") = "" Then
        MsgBox "Não existem Solicitações pendentes para composição de Pedido.", vbInformation + vbOKOnly, "ATENÇÃO"
        subHabilitaBotoes
        Exit Sub
    End If
    PanSolicitacoes.Visible = True
    PanSolicitacoes.Enabled = True
    PanSolicitacoes.Top = 500
    PanSolicitacoes.Left = 300
    
    CmdDesistirPendentes.SetFocus
End Sub

Private Sub CmddesistirPendentes_Click()
    PanSolicitacoes.Visible = False
    PanSolicitacoes.Enabled = False
    TDBGrid1.Enabled = True
    subHabilitaBotoes
    TDBGrid1.SetFocus
    Exit Sub
End Sub

Private Sub CmdInserirPendentes_Click()
    GrdPendentes.MoveFirst
    Do While Not GrdPendentes.EOF
        If GrdPendentes.Columns("Incluir ?").Value = "S" Then
            'Checar se já foi inserido no grid
            If Not funAchouNoGridItens(GrdPendentes.Columns("Solicitação"), GrdPendentes.Columns("CodReduzido")) Then
            
                ' Alterado em 14/06/2022 - Paulo Garcia
                ' Inserção de um conteúdo vazio para a coluna "Justificativa" no Grid TDBGrid1 alterado anteriormente (???)
                ' --------------------------------------------------------------------------------------------------------
                subInsereRegistroVetor Array(GrdPendentes.Columns("Material").Text, GrdPendentes.Columns("Solicitação"), _
                                   GrdPendentes.Columns("Unidade"), GrdPendentes.Columns("Quantidade"), "", "I", "", _
                                   GrdPendentes.Columns("CodReduzido")), _
                               VFV_ITENS, TDBGrid1
                               
            End If
        End If
        GrdPendentes.MoveNext
    Loop
    
    PanSolicitacoes.Enabled = False
    PanSolicitacoes.Visible = False
    If VFV_ITENS(0, 0) <> Empty Then
        subHabilitaBotoes
    Else
        CmdInserirItem.Enabled = True
    End If
    TDBGrid1.Enabled = True
    TDBGrid1.SetFocus

End Sub

Function funAchouNoGridItens(XLL_SOLICITACAO, XLL_CODMATERIAL) As Boolean
    funAchouNoGridItens = False
    TDBGrid1.MoveFirst
    If TDBGrid1.Columns("Solicitação") <> "" Then
        Do While Not TDBGrid1.EOF
            If CLng(TDBGrid1.Columns("Solicitação")) = XLL_SOLICITACAO And CLng(TDBGrid1.Columns("CodReduzido")) = XLL_CODMATERIAL Then
                funAchouNoGridItens = True
                Exit Do
            End If
            TDBGrid1.MoveNext
        Loop
    End If
    TDBGrid1.MoveFirst
End Function

Function funAchouNoGridFornecedores(XLL_CODFORNECEDOR) As Boolean
    funAchouNoGridFornecedores = False
    GrdFornecedores.MoveFirst
    If GrdFornecedores.Columns("Fornecedor") <> "" Then
        Do While Not GrdFornecedores.EOF
            If CLng(GrdFornecedores.Columns("CodFornecedor")) = XLL_CODFORNECEDOR Then
                funAchouNoGridFornecedores = True
                Exit Do
            End If
            GrdFornecedores.MoveNext
        Loop
    End If
    GrdFornecedores.MoveFirst
End Function

Private Sub CmdLimparCategoria_Click()
    CboFabricante.BoundText = ""
End Sub

Private Sub CmdMarcar_Click()
    GrdPendentes.MoveFirst
    Do While Not GrdPendentes.EOF
        GrdPendentes.Columns("Incluir ?") = "S"
        GrdPendentes.MoveNext
    Loop
    GrdPendentes.MoveFirst
End Sub

Private Sub CmdSolicitacoes_Click()
   Dim Status As String
   Status = XInserir
   XInserir = "A"
  Chave = TDBGrid1.Columns("Solicitação")
  MdiPrincipal.MousePointer = vbHourglass
  MdiPrincipal.MousePointer = vbDefault
  FrmSolicitacoes.CmdAlterarItem.Enabled = False
  FrmSolicitacoes.CmdInserirItem.Enabled = False
  FrmSolicitacoes.CmdExcluirItem.Enabled = False
  With FrmSolicitacoes
       FrmSolicitacoes.CmdGravar.Enabled = False
       .Show vbModal
  End With
 
 XInserir = Status
 Chave = TelaPedidos.Adodc1.Recordset.Fields("pedi_cd_Pedido")
 
End Sub

Private Sub CmdTodos_Click()
    GrdCotacao.MoveFirst
    Do While Not GrdCotacao.EOF
        GrdCotacao.Columns("Prazo Entrega") = TxtPrazoEntregaPadrao.Text
        GrdCotacao.MoveNext
    Loop
    GrdCotacao.MoveFirst
    GrdCotacao.SetFocus
End Sub

'Carregando Formulario
Private Sub Form_Load()
    Set Formulario = FrmPedidos
    XFT_SAIRSISTEMA = "S"
    subConectarControleDadosNV DatCboStatus, "SELECT * FROM ControleStatus", Estatico
    subConectarControleDadosNV DatFabCotacao, "SELECT * FROM Fabricantes ORDER BY fabr_tx_RazaoSocial", Estatico
    If XInserir = "I" Then
        XFL_CODPEDIDO = Chave
        subPrepararInsercao
        subHabilitaBotoes
'        TabPedidos.TabVisible(2) = False
    ElseIf XInserir = "A" Or XInserir = "C" Or XInserir = "V" Then
        XFL_CODPEDIDO = Chave
        subPreencheCampos
        subHabilitaBotoes
        If XInserir = "C" Then
            PanPedido.Enabled = False
            'PanItens.Enabled = False
            TDBGrid1.Width = 9150
            TDBGrid1.Splits(0).Columns("Status").Visible = True
            panFornecedores.Enabled = False
        End If
'        TabPedidos.TabVisible(2) = False
    ElseIf XInserir = "F" Then
        XFL_CODPEDIDO = Chave
        subPreencheCampos
        subHabilitaBotoes
'        TabPedidos.TabVisible(2) = True
        PanPedido.Enabled = False
        PanItens.Enabled = False
        CmdCarta.Visible = True
        'CmdProtocolo.Visible = True
        CmdCotacoes.Visible = True
        CmdGravar.Visible = False
        CmdDesistir.Caption = "&Retornar"
        CmdDesistir.Left = 8025
    End If
    
    If XFT_STATUS = "S13" Then
        CmdCotacoes.Visible = True
        CmdGravaCotacao.Enabled = False
        CmdFabricante.Enabled = False
    End If
End Sub
' Prepara para inclusão
Sub subPrepararInsercao()
    XFL_COMPRADOR = func_cd_operador
    TxtComprador.Text = XGT_USUARIO
    TxtDtPedido.Text = Format(Now(), "dd/mm/yyyy")
    XFT_STATUS = "S05"
    CboStatus.BoundText = "S05"
    
    subAlimentaGrid 0
    subAlimentaGridForn -1
    
End Sub

'preenche campos
Sub subPreencheCampos()
    Dim XLO_PEDIDO As Object
    
    SubQOpenRecordset XLO_PEDIDO, "SELECT * FROM ConsCOMpedidos WHERE pedi_cd_Pedido = " & CStr(Chave), "Estatico"
    
    'preenchimento dos campos
    XFL_COMPRADOR = XLO_PEDIDO!func_cd_Comprador
    TxtComprador.Text = FunNulo(XLO_PEDIDO!Comprador)
    TxtDtPedido.Text = Format(FunNulo(XLO_PEDIDO!pedi_dt_Elaboracao), "dd/mm/yyyy")
    XFT_STATUS = FunNulo(XLO_PEDIDO!pedi_tx_Status)
    CboStatus.BoundText = XFT_STATUS
    
    subAlimentaGrid Chave
    subAlimentaGridForn Chave
End Sub

' gravação de registro
Private Sub CmdGravar_Click()
    Dim XLT_SQL As String
    Dim XLO_PEDIDOS As Object
    Dim XLT_STATUS As String
    Dim XLT_STATUSSOLICITACAO As String
    Dim XLO_CHECK As Object
    Dim XLT_PARCIAL As String

    If VFV_ITENS(0, 0) = Empty Then
        MsgBox "Não houve composição de itens para este Pedido. Insira itens ou cancele o pedido.", vbCritical + vbOKOnly, "ATENÇÃO"
        Exit Sub
    End If

    On Error GoTo TrataErro
    Conexao.BeginTrans

    If XInserir = "I" Then
        'Abre o banco de Dados
        SubQOpenRecordset XLO_PEDIDOS, "SELECT * FROM Pedidos WHERE pedi_cd_Pedido = -1", Dinamico
        XLO_PEDIDOS.AddNew
        'Os campos que só serão gravados uma vez podem ser colocados aqui
    Else    'Alteração
        SubQOpenRecordset XLO_PEDIDOS, "SELECT * FROM Pedidos WHERE pedi_cd_Pedido = " & XFL_CODPEDIDO, Dinamico
    End If
    XLO_PEDIDOS!func_cd_Comprador = XFL_COMPRADOR
    XLO_PEDIDOS!pedi_dt_Elaboracao = Format(TxtDtPedido.Text, "dd/mm/yyyy")
    XLO_PEDIDOS!empr_cd_empresa = PCodEmpresa
    
    'O Status estará atualizado no combo do formulário
    XLO_PEDIDOS!pedi_tx_Status = CboStatus.BoundText
    
    XLO_PEDIDOS.Update

    'Colocar esta condição se precisar setar o registro criado
    'por alguma razão. Ex.: Pegar a chave quando for auto numeração
    If XInserir = "I" Then
        XFL_CODPEDIDO = XLO_PEDIDOS!pedi_cd_Pedido
        Chave = XLO_PEDIDOS!pedi_cd_Pedido
    End If

    XLO_PEDIDOS.Close

    'Gravar dados dos Itens selecionados em ItensSolicitacoes
    TDBGrid1.MoveFirst
    Do While Not TDBGrid1.EOF
        XLT_STATUS = TDBGrid1.Columns("Situacao")
        XLT_SQL = "SELECT * FROM ItensSolicitacoes WHERE soli_cd_Codigo = " & TDBGrid1.Columns("Solicitação") & " AND mate_cd_Reduzido = " & TDBGrid1.Columns("CodReduzido")
        SubQOpenRecordset XLO_CHECK, XLT_SQL, Dinamico
        
        If Not XLO_CHECK.EOF Then
            If Not IsNull(XLO_CHECK!pedi_cd_Pedido) And XLO_CHECK!pedi_cd_Pedido <> Chave Then
                MsgBox "A gravação será cancelada, pois o item abaixo já foi usado em outro pedido:" + Chr(13) + "   Solicitação: " + TDBGrid1.Columns("Solicitação") + Chr(13) + "   Material: " + TDBGrid1.Columns("Material"), vbCritical + vbOKOnly, "ATENÇÃO"
                Conexao.RollbackTrans
                Exit Sub
            End If
        End If
        
        If XLT_STATUS = "E" Then   'Exclusão do registro
            XLO_CHECK!pedi_cd_Pedido = Null
            XLO_CHECK!itso_tx_status = "S03"
        Else
            XLO_CHECK!pedi_cd_Pedido = Chave
            XLO_CHECK!itso_tx_status = CboStatus.BoundText
        End If
        
        XLO_CHECK.Update
        XLO_CHECK.Close
        
        '----------------------------------------------------------------------
        'Gravar Status da Solicitação que está sendo usada para compor o Pedido
        XLT_SQL = "SELECT * FROM ItensSolicitacoes WHERE soli_cd_Codigo = " & TDBGrid1.Columns("Solicitação")
        SubQOpenRecordset XLO_CHECK, XLT_SQL, Estatico
        XLT_PARCIAL = "N"
        Do While Not XLO_CHECK.EOF
            If IsNull(XLO_CHECK!pedi_cd_Pedido) Then
                XLT_PARCIAL = "S"
                Exit Do
            End If
            XLO_CHECK.MoveNext
        Loop
        XLO_CHECK.Close
        'Definir Status da Solicitação
        XLT_STATUSSOLICITACAO = CboStatus.BoundText
        If CboStatus.BoundText = "S05" And XLT_PARCIAL = "S" Then
            XLT_STATUSSOLICITACAO = "S04"
        ElseIf CboStatus.BoundText = "S08" And XLT_PARCIAL = "S" Then
            XLT_STATUSSOLICITACAO = "S07"
        ElseIf CboStatus.BoundText = "S14" And XLT_PARCIAL = "S" Then
            XLT_STATUSSOLICITACAO = "S13"
        ElseIf CboStatus.BoundText = "S14" And XLT_PARCIAL = "N" Then
            XLT_STATUSSOLICITACAO = "S14"
        ElseIf CboStatus.BoundText = "S12" And XLT_PARCIAL = "S" Then
            XLT_STATUSSOLICITACAO = "S11"
        ElseIf CboStatus.BoundText = "S12" And XLT_PARCIAL = "N" Then
            XLT_STATUSSOLICITACAO = "S12"
        End If
        XLT_SQL = "UPDATE Solicitacoes SET soli_tx_Status = '" & XLT_STATUSSOLICITACAO & "' WHERE soli_cd_Codigo = " & TDBGrid1.Columns("Solicitação")
        Conexao.Execute XLT_SQL
        '----------------------------------------------------------------------
        
        TDBGrid1.MoveNext
    Loop
    
    'Gravar dados do Vetor de Fornecedores
    Call subGravaFornecedores
    
    Conexao.CommitTrans

    If XFT_SAIRSISTEMA = "S" Then
      XGB_RESPOSTA = True
      Unload Formulario
    Else
      XFT_SAIRSISTEMA = "S"
    End If
    
    If XGB_EMAIL Then
        Call subEnviarEmailMudancaStatus
    End If
    
    Exit Sub

TrataErro:
  Conexao.RollbackTrans
  funTrataErros (ComMensagem)
End Sub
'quando ativa o formulario
Private Sub Form_Activate()
    Set Formulario = FrmPedidos
    If XInserir = "F" Then
        TabPedidos.Tab = 1
    End If
End Sub

Private Sub GrdCotacao_BeforeColUpdate(ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)
  
  
  If ColIndex = 3 Or ColIndex = 4 Or ColIndex = 5 Or ColIndex = 6 Or ColIndex = 7 Then
    If Not IsNumeric(GrdCotacao.Columns(ColIndex)) Then
      MsgBox "O conteúdo de " & GrdCotacao.Columns(ColIndex).Caption & " deve ser numérico", vbCritical, "ATENÇÃO"
      Cancel = True
    Else
        If GrdCotacao.Columns(4) <> "" Then
            GrdCotacao.Columns(5) = GrdCotacao.Columns(2) * GrdCotacao.Columns(3) * (1 - (GrdCotacao.Columns(4) / 100))
        Else
            GrdCotacao.Columns(5) = GrdCotacao.Columns(2) * GrdCotacao.Columns(3)
        End If
    End If
  End If
End Sub

Private Sub GrdCotacao_AfterColUpdate(ByVal ColIndex As Integer)
    TotalizarCotacao
End Sub

Private Sub TotalizarCotacao()
    Dim total As Double
    
    GrdCotacao.MoveFirst
    Do While Not GrdCotacao.EOF
        total = total + GrdCotacao.Columns(5)
        GrdCotacao.MoveNext
    Loop
    
    If txtDesconto.Text <> "" Then
        lblTotal.Caption = Format(total * (1 - (CDbl(txtDesconto.Text) / 100)), "standard")
    Else
        lblTotal.Caption = Format(total, "standard")
    End If

End Sub

Private Sub txtDesconto_Change()
    If txtDesconto.Text = "" Then
        txtDesconto.Text = "0"
    End If
    If IsNumeric(txtDesconto.Text) Then
        If CDbl(txtDesconto.Text) >= 0 And CDbl(txtDesconto.Text) <= 100 Then
            TotalizarCotacao
        Else
            MsgBox "O desconto deve ser entre 0 e 100%", vbCritical, "ATENÇÃO"
            txtDesconto.Text = "0"
        End If
    Else
        MsgBox "O conteúdo deve ser numérico.", vbCritical, "ATENÇÃO"
    End If
End Sub


Private Sub GrdFornecedores_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueDBGrid70.StyleDisp)
  If GrdFornecedores.Columns("Situacao").CellValue(Bookmark) = "E" Then
    CellStyle.ForeColor = vbRed
  End If
End Sub

Private Sub GrdFornecedores_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
  If GrdFornecedores.Columns("Data da Cotação") <> "" Then
    CmdApagarCotacoes.Enabled = True
  Else
    CmdApagarCotacoes.Enabled = False
  End If
  
  If XInserir = "V" Then
      CmdApagarCotacoes.Enabled = False
  End If
End Sub

Private Sub GrdPendentes_DblClick()
  If Not GrdPendentes.EOF And Not GrdPendentes.BOF Then
      If GrdPendentes.Columns("Incluir ?").Value = "S" Then
         GrdPendentes.Columns("Incluir ?").Value = "N"
      Else
         GrdPendentes.Columns("Incluir ?").Value = "S"
      End If
      GrdPendentes.Refresh
  End If
End Sub

Private Sub TabPedidos_Click(PreviousTab As Integer)
    If TabPedidos.Tab = 1 Then
        If DatCboFornecedor.Recordset Is Nothing Then
            FrmPedidos.MousePointer = vbHourglass
            subConectarControleDadosNV DatCboFornecedor, "SELECT * FROM FornClientes WHERE focl_tx_Classe = 'F' ORDER BY focl_tx_fantasia", Estatico
            FrmPedidos.MousePointer = vbDefault
        End If
        GrdFornecedores.MoveFirst
        If GrdFornecedores.Columns("Fornecedor") = "" Then
            CmdExcluirFornecedor.Enabled = False
            CmdConsultaFornecedor.Enabled = False
            CmdCotacoes.Enabled = False
            CmdCarta.Enabled = False
            CmdProtocolo.Enabled = False
        End If
        If XInserir <> "C" Then
            CboFornecedor.SetFocus
        End If
    End If
End Sub

Private Sub TDBGrid1_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueDBGrid70.StyleDisp)
    If TDBGrid1.Columns("Situacao").CellValue(Bookmark) = "E" Then
        CellStyle.ForeColor = vbRed
    End If
End Sub

Private Sub TDBGrid1_GotFocus()
    TabPedidos.Tab = 0
End Sub


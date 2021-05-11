VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Begin VB.Form TelaCodAglutinacao 
   Caption         =   "Tabela de Manutenção de Categorias"
   ClientHeight    =   4575
   ClientLeft      =   1410
   ClientTop       =   2145
   ClientWidth     =   9495
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   4575
   ScaleMode       =   0  'User
   ScaleWidth      =   9495
   WindowState     =   2  'Maximized
   Begin Threed.SSPanel PanGeral 
      Align           =   2  'Align Bottom
      Height          =   975
      Left            =   0
      TabIndex        =   9
      Top             =   3600
      Width           =   9495
      _Version        =   65536
      _ExtentX        =   16748
      _ExtentY        =   1720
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
      BorderWidth     =   0
      BevelOuter      =   0
      Begin Threed.SSPanel PanBotoes 
         Height          =   465
         Left            =   960
         TabIndex        =   10
         Top             =   465
         Width           =   7980
         _Version        =   65536
         _ExtentX        =   14076
         _ExtentY        =   820
         _StockProps     =   15
         ForeColor       =   -2147483640
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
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
            Left            =   7005
            TabIndex        =   8
            Top             =   90
            Width           =   945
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
            Left            =   5865
            TabIndex        =   7
            Top             =   90
            Width           =   1050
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
            Left            =   4755
            TabIndex        =   6
            Top             =   90
            Width           =   1035
         End
         Begin VB.CommandButton CmdRemoverFiltro 
            Caption         =   "&Seleções"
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
            Left            =   3570
            TabIndex        =   5
            Top             =   90
            Width           =   1095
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
            Left            =   2400
            TabIndex        =   4
            Top             =   90
            Width           =   1080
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
            Left            =   45
            TabIndex        =   2
            Top             =   90
            Width           =   1050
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
            Left            =   1200
            TabIndex        =   3
            Top             =   90
            Width           =   1080
         End
      End
      Begin Threed.SSPanel PanLocalizar 
         Height          =   375
         Left            =   1020
         TabIndex        =   11
         Top             =   120
         Width           =   7875
         _Version        =   65536
         _ExtentX        =   13891
         _ExtentY        =   661
         _StockProps     =   15
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.24
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelOuter      =   0
         Begin MSDataListLib.DataCombo cboLocalizar 
            Height          =   315
            Left            =   2340
            TabIndex        =   1
            Top             =   0
            Width           =   5160
            _ExtentX        =   9102
            _ExtentY        =   556
            _Version        =   393216
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "capa_cd_Estruturado"
            BoundColumn     =   "capa_cd_Estruturado"
            Text            =   ""
         End
         Begin VB.Label lblLocalizar 
            Alignment       =   1  'Right Justify
            Caption         =   "Localizar Código  Estruturado:"
            ForeColor       =   &H00800000&
            Height          =   255
            Left            =   -1980
            TabIndex        =   12
            Top             =   60
            Width           =   4290
         End
      End
   End
   Begin MSAdodcLib.Adodc adodc1 
      Height          =   330
      Left            =   6660
      Top             =   3060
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
      Caption         =   "adodc1"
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
      Height          =   3540
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   9495
      _ExtentX        =   16748
      _ExtentY        =   6244
      _LayoutType     =   4
      _RowHeight      =   24
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Código"
      Columns(0).DataField=   "capa_cd_Estruturado"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Nível"
      Columns(1).DataField=   "capa_tx_tipo"
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Descrição"
      Columns(2).DataField=   "capa_tx_Descricao"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Grupo de Balanço"
      Columns(3).DataField=   "DescDespesa"
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "Situação do valor na conta"
      Columns(4).DataField=   "DescAtivo"
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   5
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   3
      Splits(0).RecordSelectorWidth=   503
      Splits(0)._SavedRecordSelectors=   0   'False
      Splits(0).AllowColMove=   -1  'True
      Splits(0).DividerColor=   12632256
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=5"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=2328"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2249"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=2097680"
      Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
      Splits(0)._ColumnProps(7)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(8)=   "Column(1).Width=1402"
      Splits(0)._ColumnProps(9)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(10)=   "Column(1)._WidthInPix=1323"
      Splits(0)._ColumnProps(11)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(12)=   "Column(1)._ColStyle=2097681"
      Splits(0)._ColumnProps(13)=   "Column(1).WrapText=1"
      Splits(0)._ColumnProps(14)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(15)=   "Column(2).Width=5027"
      Splits(0)._ColumnProps(16)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(17)=   "Column(2)._WidthInPix=4948"
      Splits(0)._ColumnProps(18)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(19)=   "Column(2)._ColStyle=528"
      Splits(0)._ColumnProps(20)=   "Column(2).WrapText=1"
      Splits(0)._ColumnProps(21)=   "Column(2).AllowFocus=0"
      Splits(0)._ColumnProps(22)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(23)=   "Column(3).Width=4842"
      Splits(0)._ColumnProps(24)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(25)=   "Column(3)._WidthInPix=4763"
      Splits(0)._ColumnProps(26)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(27)=   "Column(3)._ColStyle=2097680"
      Splits(0)._ColumnProps(28)=   "Column(3).WrapText=1"
      Splits(0)._ColumnProps(29)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(30)=   "Column(4).Width=5001"
      Splits(0)._ColumnProps(31)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(32)=   "Column(4)._WidthInPix=4921"
      Splits(0)._ColumnProps(33)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(34)=   "Column(4)._ColStyle=2097680"
      Splits(0)._ColumnProps(35)=   "Column(4).WrapText=1"
      Splits(0)._ColumnProps(36)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(37)=   "Column(4)._MinWidth=64010080"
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
      _StyleDefs(32)  =   "Splits(0).Columns(0).Style:id=32,.parent=13,.alignment=0"
      _StyleDefs(33)  =   "Splits(0).Columns(0).HeadingStyle:id=29,.parent=14"
      _StyleDefs(34)  =   "Splits(0).Columns(0).FooterStyle:id=30,.parent=15"
      _StyleDefs(35)  =   "Splits(0).Columns(0).EditorStyle:id=31,.parent=17"
      _StyleDefs(36)  =   "Splits(0).Columns(1).Style:id=54,.parent=13"
      _StyleDefs(37)  =   "Splits(0).Columns(1).HeadingStyle:id=51,.parent=14"
      _StyleDefs(38)  =   "Splits(0).Columns(1).FooterStyle:id=52,.parent=15"
      _StyleDefs(39)  =   "Splits(0).Columns(1).EditorStyle:id=53,.parent=17"
      _StyleDefs(40)  =   "Splits(0).Columns(2).Style:id=28,.parent=13,.alignment=0,.locked=0"
      _StyleDefs(41)  =   "Splits(0).Columns(2).HeadingStyle:id=25,.parent=14,.alignment=2"
      _StyleDefs(42)  =   "Splits(0).Columns(2).FooterStyle:id=26,.parent=15,.alignment=3"
      _StyleDefs(43)  =   "Splits(0).Columns(2).EditorStyle:id=27,.parent=17,.alignment=3"
      _StyleDefs(44)  =   "Splits(0).Columns(3).Style:id=50,.parent=13,.alignment=0"
      _StyleDefs(45)  =   "Splits(0).Columns(3).HeadingStyle:id=47,.parent=14"
      _StyleDefs(46)  =   "Splits(0).Columns(3).FooterStyle:id=48,.parent=15"
      _StyleDefs(47)  =   "Splits(0).Columns(3).EditorStyle:id=49,.parent=17"
      _StyleDefs(48)  =   "Splits(0).Columns(4).Style:id=46,.parent=13,.alignment=0"
      _StyleDefs(49)  =   "Splits(0).Columns(4).HeadingStyle:id=43,.parent=14"
      _StyleDefs(50)  =   "Splits(0).Columns(4).FooterStyle:id=44,.parent=15"
      _StyleDefs(51)  =   "Splits(0).Columns(4).EditorStyle:id=45,.parent=17"
      _StyleDefs(52)  =   "Named:id=33:Normal"
      _StyleDefs(53)  =   ":id=33,.parent=0,.alignment=2"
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
End
Attribute VB_Name = "TelaCodAglutinacao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Tipos() As String * 1
'Dim Quantid As Long
Dim xQuantANT As Long
Dim xNumRegANT As Long
Dim ResFormulario As Object
Dim CodigoDocumento As Long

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

Private Sub subHabilitaBotoes()
    
    Dim SN As Boolean
    If FunTabelaVazia(adodc1) Then
        SN = False
    Else
        SN = True
    End If
    
    'Objetivo: Habilita os Botões da Tela
    CmdInserir.Enabled = True
    CmdAlterar.Enabled = SN
    CmdExcluir.Enabled = SN
    CmdOrdem.Enabled = SN
    CmdImprimir.Enabled = SN
    
    'Verifica se tem Filtro Ativo
    If ContFil = 0 Then
       CmdRemoverFiltro.Enabled = False
    Else
       CmdRemoverFiltro.Enabled = True
    End If
    
End Sub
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

Private Sub subDesabilitaBotoes()
    
    'Objetivo: Desabilita os Botões da Tela
    CmdInserir.Enabled = False
    CmdExcluir.Enabled = False
    CmdRemoverFiltro.Enabled = False
    CmdAlterar.Enabled = False
    CmdImprimir.Enabled = False
    CmdOrdem.Enabled = False
    
End Sub

Private Sub cboLocalizar_Change()

  If cboLocalizar.BoundText <> "" Then
      adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
  End If

End Sub

Private Sub CmdAlterar_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Altera o registro selecionado na tabela"
End Sub

Private Sub CmdPreventiva_Click()
    'If Not FunVerifica_Permissao("FrmManPatrimonio", 1) Then Exit Sub
    On Error GoTo TrataErro
    TelaCadPatrimonio.MousePointer = vbHourglass
    TelaMovPrevPatrimonio.Show
    TelaCadPatrimonio.MousePointer = vbDefault
Exit Sub

TrataErro:
    funTrataErros (ComMensagem)
End Sub

Private Sub CmdRemoverFiltro_Click()
    
    Dim XLI_FIL As Integer
    
    subDesabilitaBotoes

    Set Formulario = TelaCadCategoria
    subTelaValoresGlobais "P"
    TelaFiltro.Show 1 'Mostra a tela de filtros no modo modal
    subTelaValoresGlobais "G"
    
    If Filtrou = True Then
        XLI_FIL = ContFil
        subContaReg adodc1
        subrecarregadadosNV adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
        ContFil = XLI_FIL
    End If

    subHabilitaBotoes
    
    If FunTabelaVazia(adodc1) Then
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

Private Sub CmdAlterar_Click()

    If Not FunVerifica_Permissao(Me.Name, 3) Then Exit Sub
    
    Dim XLI_BOOKMARK As Integer
    
    On Error GoTo TrataErro

    TelaCadCategoria.MousePointer = vbHourglass
    XInserir = "A"
    Chave = adodc1.Recordset.Fields("capa_cd_categoria")
    xChave = adodc1.Recordset.Bookmark
    XLI_BOOKMARK = TDBGrid1.Bookmark
    FrmCadCategoria.Show 1
    subDesabilitaBotoes
    TelaCadCategoria.MousePointer = vbDefault
    subrecarregadadosNV adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
    TDBGrid1.Bookmark = XLI_BOOKMARK
    cboLocalizar.BoundText = Chave
    If Not IsNull(cboLocalizar.SelectedItem) Then adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
    subHabilitaBotoes
  
Exit Sub
TrataErro:
    
    funTrataErros (ComMensagem)
    
End Sub

Private Sub CmdImprimir_Click()
  Call subImprimeListagemGRID(1, TDBGrid1.PrintInfo, "Listagem Categorias")
End Sub

Private Sub CmdImprimir_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Imprime os dados da tabela"
End Sub

Private Sub CmdSair_Click()
  
    MdiPrincipal.MousePointer = vbDefault
    Unload Me
    
End Sub

Private Sub CmdSair_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Retorna à tela principal"
End Sub

Private Sub CmdOrdem_Click()
    
    subDesabilitaBotoes
    Set Formulario = TelaCadCategoria
    subTelaValoresGlobais "P"
    TelaOrdem.Show 1
    subTelaValoresGlobais "G"
    subHabilitaBotoes
         
    lblLocalizar.Caption = "Localizar " & xLocalDescricao & ": "
    cboLocalizar.ListField = xLocalCampo
    cboLocalizar.Text = ""
    
    TDBGrid1.Enabled = True
    TDBGrid1.SetFocus
    
End Sub

Private Sub CmdOrdem_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Ordena os registros atuais da tabela"
End Sub

Private Sub CmdExcluir_Click()
        
    If Not FunVerifica_Permissao(Me.Name, 4) Then Exit Sub
    
    Dim XLI_BOOKMARK As Integer
    Dim XLO_VERIFICACAO As New ADODB.Recordset
    Dim XLT_SQL As String
    Dim XLT_CAR As String
    Dim XLL_CONTADOR As Integer
    Dim XLT_CONTA As String
    
    On Error GoTo TrataErro
    
    If MsgBox("Todos os Patrimonios associados a esta categoria serão apagados. Confirma Remoção do Registro ?", vbCritical + vbYesNo, "CUIDADO") = vbNo Then
       Exit Sub
    End If
    
    Me.MousePointer = vbHourglass
    
    XLT_CAR = ""
    XLT_CONTA = adodc1.Recordset.Fields("capa_cd_estruturado")
    XLL_CONTADOR = 1
    Do While XLL_CONTADOR <= Len(XLT_CONTA)
      If Mid(XLT_CONTA, XLL_CONTADOR, 1) = " " Then
          Exit Do
      Else
          XLT_CAR = XLT_CAR & Mid(XLT_CONTA, XLL_CONTADOR, 1)
      End If
      XLL_CONTADOR = XLL_CONTADOR + 1
    Loop
    
    XLT_SQL = "SELECT capa_cd_estruturado FROM CategoriaPatrimonio WHERE capa_cd_estruturado LIKE '" & XLT_CAR & "%' AND capa_cd_estruturado <> '" & XLT_CONTA & "'"
    SubQOpenRecordset XLO_VERIFICACAO, XLT_SQL, Estatico
    If Not XLO_VERIFICACAO.EOF Then
      MsgBox "Existe cadastro de uma categoria de nível inferior que necessita ser excluída antes desta exclusão.", vbCritical + vbOKOnly, "ATENÇÃO"
      XLO_VERIFICACAO.Close
      Me.MousePointer = vbDefault
      subHabilitaBotoes
      Exit Sub
    End If
    XLO_VERIFICACAO.Close
    
    Conexao.Execute "DELETE FROM CategoriaPatrimonio WHERE capa_cd_Categoria = '" & adodc1.Recordset.Fields("capa_cd_categoria") & "'"
    XLI_BOOKMARK = TDBGrid1.Bookmark
    FRM_Quantid = funOperacaoQuantid("-")
    subrecarregadadosNV adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
    
    If Not adodc1.Recordset.EOF Then
      If XLI_BOOKMARK <= adodc1.Recordset.RecordCount Then
        TDBGrid1.Bookmark = XLI_BOOKMARK
      Else
        TDBGrid1.Bookmark = XLI_BOOKMARK - 1
      End If
    End If

    TDBGrid1.SetFocus
    Me.MousePointer = vbDefault
    subHabilitaBotoes
    Exit Sub

TrataErro:
    MsgBox Err.Description, vbCritical, "ERRO"
    
End Sub

Private Sub CmdExcluir_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Remove da tabela o registro selecionado"
End Sub
Private Sub CmdInserir_Click()
        
    If Not FunVerifica_Permissao(Me.Name, 2) Then Exit Sub
    
    Dim XLI_CONT As Integer
    
    Me.MousePointer = vbHourglass
    cboLocalizar.Text = ""
    subDesabilitaBotoes
    XInserir = "I"
    Chave = -1
    FrmCadCategoria.Show 1
    
    If Chave <> -1 Then
      For XLI_CONT = 1 To FrmCadCategoria.QuantidadeInserida
        FRM_Quantid = funOperacaoQuantid("+")
      Next
      subrecarregadadosNV adodc1, FRM_Ordem, "capa_cd_Estruturado", "capa_cd_categoria", FRM_FiltroAtual
      cboLocalizar.BoundText = Chave
      If Not IsNull(cboLocalizar.SelectedItem) Then
        adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
      End If
    End If
        
    Me.MousePointer = vbDefault
    subHabilitaBotoes
    
End Sub

Private Sub CmdInserir_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Insere um novo registro na tabela"
End Sub

Private Sub Form_Activate()
    
    Set Formulario = TelaCadCategoria
    
    subManutencaoJanelasAtivas "I", "TelaCadCategoria"
    
    subHabilitaBotoes
    
    If Not PrimeiraVez Then
        subTelaValoresGlobais "P"
    End If
    PrimeiraVez = False
   
End Sub
Private Sub Form_Load()
    
    Set Formulario = TelaCodAglutinacao
    
    Call SubAjustaTela

    subManutencaoJanelasAtivas "I", "TelaCodAglutinacao"
   
    XGT_SQL = "SELECT * FROM CodigosAglutinacao WHERE empr_cd_empresa = " & PCodEmpresa
    
    subCarregaDadosNV adodc1, "CodigosAglutinacao", "", "coag_tx_Codigo ", XGT_SQL
                        
    filtra_especial = True

    subHabilitaBotoes
    
    subTelaValoresGlobais "G"
    PrimeiraVez = True
    
End Sub

Private Sub Form_Resize()
  Call subAjustaTelaLoc
End Sub

Private Sub Form_Unload(Cancel As Integer)
    
    MdiPrincipal.BarraStatus.Panels(3).Text = ""
    MdiPrincipal.BarraStatus.Panels(1).Text = ""
    subManutencaoJanelasAtivas "R", "TelaCadPatrimonio"
    
End Sub

Private Sub PanGeral_Click()

End Sub

Private Sub TDBGrid1_DblClick()
    If adodc1.Recordset.RecordCount <> 0 Then
        CmdAlterar_Click
    End If

End Sub

Private Sub TDBGrid1_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
  
  cboLocalizar.BoundText = ""
  If Button = 2 And CmdInserir.Caption = "&Inserir" Then  'Verifica se o botão da direita foi pressionado
        Set Formulario = TelaCadCategoria
        subTelaValoresGlobais "P"
        FunExecutaFiltro adodc1, Formulario, x
        subTelaValoresGlobais "G"
    End If
    
    subHabilitaBotoes
    
    If FunTabelaVazia(adodc1) = True Then
       CmdAlterar.Enabled = False
       CmdExcluir.Enabled = False
       CmdImprimir.Enabled = False
       CmdOrdem.Enabled = False
    End If
    
End Sub

Private Sub subAjustaTelaNV()
  If (Me.Width >= 9180) And (Me.Height >= 5025) Then
    TDBGrid1.Height = Me.ScaleHeight - PanBotoes.Height
  Else
    If Me.Width < 9180 Then
      Me.Width = 9180
    Else
      Me.Height = 5025
    End If
  End If
End Sub

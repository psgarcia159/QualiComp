VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmGerenciarMeses 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Controle de Meses"
   ClientHeight    =   6600
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8550
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmGerenciarMeses.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6600
   ScaleWidth      =   8550
   StartUpPosition =   2  'CenterScreen
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   345
      Left            =   3240
      Top             =   360
      Visible         =   0   'False
      Width           =   1515
      _ExtentX        =   2672
      _ExtentY        =   609
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   1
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
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin VB.Frame Frame4 
      Caption         =   " Meses: "
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5835
      Left            =   60
      TabIndex        =   10
      Top             =   60
      Width           =   4815
      Begin VB.CommandButton cmdExcluirMes 
         Caption         =   "Excluir Mês"
         Height          =   315
         Left            =   1680
         TabIndex        =   22
         Top             =   5280
         Width           =   1395
      End
      Begin VB.CommandButton cmdCriarMes 
         Caption         =   "Criar Mês"
         Height          =   315
         Left            =   120
         TabIndex        =   21
         Top             =   5280
         Width           =   1395
      End
      Begin MSComCtl2.DTPicker dtpMes 
         Height          =   315
         Left            =   1620
         TabIndex        =   11
         Top             =   300
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "MM/yyyy"
         Format          =   85917699
         UpDown          =   -1  'True
         CurrentDate     =   37560
      End
      Begin TrueOleDBGrid70.TDBGrid TDBGrid 
         Bindings        =   "FrmGerenciarMeses.frx":0442
         Height          =   4155
         Left            =   180
         TabIndex        =   12
         Top             =   960
         Width           =   4455
         _ExtentX        =   7858
         _ExtentY        =   7329
         _LayoutType     =   4
         _RowHeight      =   16
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Mês"
         Columns(0).DataField=   "fech_dt_extenso"
         Columns(0).DataWidth=   19
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Status"
         Columns(1).DataField=   "fech_tx_Status"
         Columns(1).DataWidth=   1
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "Exp. Pl. Seg."
         Columns(2).DataField=   "fech_tx_exportado"
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   3
         Splits(0)._UserFlags=   0
         Splits(0).ExtendRightColumn=   -1  'True
         Splits(0).MarqueeStyle=   3
         Splits(0).RecordSelectorWidth=   503
         Splits(0)._SavedRecordSelectors=   0   'False
         Splits(0).ScrollBars=   2
         Splits(0).DividerColor=   13160660
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=3"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=2223"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2143"
         Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=1"
         Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(7)=   "Column(0)._AlignLeft=0"
         Splits(0)._ColumnProps(8)=   "Column(1).Width=1879"
         Splits(0)._ColumnProps(9)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(10)=   "Column(1)._WidthInPix=1799"
         Splits(0)._ColumnProps(11)=   "Column(1)._EditAlways=0"
         Splits(0)._ColumnProps(12)=   "Column(1)._ColStyle=512"
         Splits(0)._ColumnProps(13)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(14)=   "Column(2).Width=2725"
         Splits(0)._ColumnProps(15)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(16)=   "Column(2)._WidthInPix=2646"
         Splits(0)._ColumnProps(17)=   "Column(2)._EditAlways=0"
         Splits(0)._ColumnProps(18)=   "Column(2).Order=3"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   3
         PrintInfos(0).Name=   "piInternal 0"
         PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=Tahoma"
         PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=Tahoma"
         PrintInfos(0).PageHeaderHeight=   0
         PrintInfos(0).PageFooterHeight=   0
         PrintInfos.Count=   1
         AllowUpdate     =   0   'False
         DefColWidth     =   0
         HeadLines       =   1
         FootLines       =   1
         MultipleLines   =   0
         CellTipsWidth   =   0
         DeadAreaBackColor=   13160660
         ScrollTrack     =   -1  'True
         RowDividerColor =   13160660
         RowSubDividerColor=   13160660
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
         _StyleDefs(5)   =   ":id=0,.fontname=Tahoma"
         _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33,.bgcolor=&H80000005&,.bold=0,.fontsize=825"
         _StyleDefs(7)   =   ":id=1,.italic=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(8)   =   ":id=1,.fontname=Tahoma"
         _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37"
         _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=34,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(11)  =   ":id=2,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(12)  =   ":id=2,.fontname=Tahoma"
         _StyleDefs(13)  =   "FooterStyle:id=3,.parent=1,.namedParent=35,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(14)  =   ":id=3,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(15)  =   ":id=3,.fontname=Tahoma"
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
         _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=28,.parent=13,.alignment=2"
         _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=14"
         _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=15"
         _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=17"
         _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=32,.parent=13,.alignment=0"
         _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=29,.parent=14,.alignment=2"
         _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=30,.parent=15"
         _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=31,.parent=17"
         _StyleDefs(44)  =   "Splits(0).Columns(2).Style:id=46,.parent=13"
         _StyleDefs(45)  =   "Splits(0).Columns(2).HeadingStyle:id=43,.parent=14"
         _StyleDefs(46)  =   "Splits(0).Columns(2).FooterStyle:id=44,.parent=15"
         _StyleDefs(47)  =   "Splits(0).Columns(2).EditorStyle:id=45,.parent=17"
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
      Begin VB.Label Label1 
         Caption         =   "Meses com lançamentos:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   180
         TabIndex        =   14
         Top             =   720
         Width           =   2655
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Ir para o mês:"
         Height          =   195
         Left            =   300
         TabIndex        =   13
         Top             =   420
         Width           =   1215
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Informações sobre o mês :"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5835
      Left            =   4920
      TabIndex        =   2
      Top             =   60
      Width           =   3495
      Begin VB.Frame Frame5 
         Caption         =   " Total: "
         Height          =   1035
         Left            =   120
         TabIndex        =   26
         Top             =   360
         Width           =   3135
         Begin VB.Label Label13 
            Alignment       =   1  'Right Justify
            Caption         =   "Credito:"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   300
            TabIndex        =   30
            Top             =   600
            Width           =   675
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            Caption         =   "Debito:"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   360
            TabIndex        =   29
            Top             =   360
            Width           =   615
         End
         Begin VB.Label lblCredito 
            Caption         =   "Label11"
            Height          =   195
            Left            =   1080
            TabIndex        =   28
            Top             =   600
            Width           =   1215
         End
         Begin VB.Label lblDebito 
            Caption         =   "Label10"
            Height          =   195
            Left            =   1080
            TabIndex        =   27
            Top             =   360
            Width           =   1215
         End
      End
      Begin VB.CommandButton CmdExportarPlanoSegmentado 
         Caption         =   "Exportar Plano Segmentado"
         Enabled         =   0   'False
         Height          =   315
         Left            =   360
         TabIndex        =   23
         Top             =   4680
         Width           =   2595
      End
      Begin VB.CommandButton Command2 
         Caption         =   "Exibir &Mapa de Fechamento"
         Height          =   375
         Left            =   360
         TabIndex        =   20
         Top             =   3720
         Width           =   2595
      End
      Begin VB.CommandButton cmdAtual 
         Caption         =   "&Definir como mês atual"
         Height          =   375
         Left            =   360
         TabIndex        =   15
         Top             =   4200
         Width           =   2595
      End
      Begin VB.CommandButton cmdFechar 
         Caption         =   "&Fechar Mês"
         Height          =   375
         Left            =   1740
         TabIndex        =   9
         Top             =   3240
         Width           =   1215
      End
      Begin VB.CommandButton cmdAbrir 
         Caption         =   "&Abrir Mês"
         Height          =   375
         Left            =   360
         TabIndex        =   8
         Top             =   3240
         Width           =   1215
      End
      Begin VB.Frame Frame3 
         Caption         =   "Documento SPED com divergência:"
         Height          =   1395
         Left            =   180
         TabIndex        =   3
         Top             =   1620
         Width           =   3075
         Begin VB.Label lblDocumento 
            Caption         =   "Label7"
            Height          =   195
            Left            =   960
            TabIndex        =   25
            Top             =   360
            Width           =   1935
         End
         Begin VB.Label label7 
            Alignment       =   1  'Right Justify
            Caption         =   "Nº Doc:"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   315
            Left            =   120
            TabIndex        =   24
            Top             =   360
            Width           =   675
         End
         Begin VB.Label lblDebitoSPED 
            Caption         =   "Label7"
            Height          =   195
            Left            =   1080
            TabIndex        =   17
            Top             =   720
            Width           =   1215
         End
         Begin VB.Label lblCreditoSPED 
            Caption         =   "Label7"
            Height          =   195
            Left            =   1080
            TabIndex        =   16
            Top             =   960
            Width           =   1215
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            Caption         =   "Debito:"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   240
            TabIndex        =   5
            Top             =   720
            Width           =   615
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            Caption         =   "Credito:"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   240
            TabIndex        =   4
            Top             =   960
            Width           =   675
         End
      End
      Begin VB.Label lblStatus 
         Height          =   435
         Left            =   720
         TabIndex        =   7
         Top             =   5280
         Width           =   2535
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         Caption         =   "Status:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   60
         TabIndex        =   6
         Top             =   5280
         Width           =   615
      End
   End
   Begin VB.CommandButton cmdSair 
      Caption         =   "&Sair"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   6960
      TabIndex        =   1
      Top             =   6120
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   75
      Left            =   0
      TabIndex        =   0
      Top             =   6000
      Width           =   8415
   End
   Begin VB.Label lblMes 
      BackStyle       =   0  'Transparent
      Caption         =   "mes"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   1320
      TabIndex        =   19
      Top             =   6120
      Width           =   3855
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Mês Atual:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   120
      TabIndex        =   18
      Top             =   6120
      Width           =   1095
   End
End
Attribute VB_Name = "FrmGerenciarMeses"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim XFO_RSTOTAL1 As ADODB.Recordset    'Recordset que indica o total de débitos e créditos por Documento SPED
Dim XFO_RSTOTAL As ADODB.Recordset    'Recordset que indica o total de débitos e créditos do mês selecionado




Private Sub cmdAbrir_Click()
  Dim XLV_Mes As Variant
  Dim XLT_DESCRICAO As String
  Dim XLO_EMPRESAVINCULADA As ADODB.Recordset
  Dim XLO_FECHAMENTO As ADODB.Recordset

  If Not FunVerifica_Permissao("AbrirMes", "1") Then Exit Sub
  
  If MsgBox("Confirma a abertura do mês " & Format(dtpMes.Value, "mm/yyyy") & "?", _
    vbQuestion + vbYesNo, "Abrir Mês") = vbYes Then
      On Error GoTo Erro
     
    'Pesquisa empresa vinculada
    SubQOpenRecordset XLO_EMPRESAVINCULADA, "SELECT empr_cd_empresaVinculada FROM Empresas WHERE empr_cd_empresa = " & PCodEmpresa & "", Estatico
    If XLO_EMPRESAVINCULADA.EOF = False And Not IsNull(XLO_EMPRESAVINCULADA!empr_cd_empresaVinculada) Then
        
        'Pesquisa a situação do mês selecionado para a empresa vinculada
        SubQOpenRecordset XLO_FECHAMENTO, "SELECT * FROM Fechamento " & _
                " WHERE month(fech_dt_mes) = " & Month(CDate(dtpMes.Value)) & "" & _
                " AND year(fech_dt_mes) = " & Year(CDate(dtpMes.Value)) & "" & _
                " AND empr_cd_empresa = " & XLO_EMPRESAVINCULADA!empr_cd_empresaVinculada & "", Estatico
        
        'Verifica se o mês está fechado
        If XLO_FECHAMENTO.EOF = False And XLO_FECHAMENTO!fech_tx_Status = "F" Then
            MsgBox "É necessário abrir o mês " & Format(dtpMes.Value, "mm/yyyy") & " da empresa vinculada para o sistema concluir esse processo.", vbInformation, "Informação"
            Exit Sub
        End If
    
        'Deleta os lançamentos que foram copiados para a empresa vinculada para o mês informado caso não esteja fechado
        Conexao.Execute "DELETE FROM Lancamentos WHERE empr_cd_empresa = " & XLO_EMPRESAVINCULADA!empr_cd_empresaVinculada & " AND lanc_nr_Lote = 10 AND lanc_dt_data >='" & Format(CDate("01/" & Format(dtpMes.Value, "mm/yyyy")), "MM/DD/YYYY") & "' AND lanc_dt_data <='" & Format(DateAdd("D", -1, DateAdd("M", 1, CDate("01/" & Format(dtpMes.Value, "mm/yyyy")))), "MM/DD/YYYY") & "'", Estatico

        XLO_FECHAMENTO.Close
        
    End If
    
    XLO_EMPRESAVINCULADA.Close
      
    Conexao.Execute "UPDATE Fechamento SET fech_tx_status = 'A' " & _
      "WHERE fech_dt_mes = " & FunNuloData(dtpMes.Value, NomeSgbd) & " AND " & _
      " empr_cd_empresa = " & PCodEmpresa
      
    Conexao.Execute "DELETE FROM LancamentosPlanoSegmentado WHERE expl_cd_exportacaoplanosegmentado in (SELECT expl_cd_exportacaoplanosegmentado FROM ExportacaoPlanoSegmentado WHERE expl_dt_mes = " & FunNuloData(dtpMes.Value, NomeSgbd) & " AND empr_cd_empresa = " & PCodEmpresa & ")"
    
    Conexao.Execute "DELETE FROM ExportacaoPlanoSegmentado WHERE expl_dt_mes = " & FunNuloData(dtpMes.Value, NomeSgbd) & " AND empr_cd_empresa = " & PCodEmpresa
      
    XLV_Mes = Adodc1.Recordset.Bookmark
    Adodc1.Recordset.Requery adCmdText
    Adodc1.Recordset.Bookmark = XLV_Mes
    
    'REGISTRO DO LOG
    XLT_DESCRICAO = "Abertura do mês " & Format(dtpMes.Value, "mm/yyyy") & " Empresa:" & PFantasia
    Call subGravaLog(func_cd_operador, "AbrirMes", "1", Now(), XLT_DESCRICAO)

  End If
  Exit Sub
  
Erro:
  MsgBox Err.Number & " - " & Err.Description, vbCritical, "Operação Inválida"

End Sub

Private Sub cmdAtual_Click()
  If Not FunVerifica_Permissao("DefinirMesAtual", "1") Then Exit Sub
  subDefinirMesAtual dtpMes.Value
  lblMes = FunMesExtenso(Month(XGD_MESATUAL)) & " de " & Year(XGD_MESATUAL)
  cmdAtual.Enabled = False
End Sub

Private Sub cmdCriarMes_Click()
  Dim XLT_SQL As String
  Dim XLO_RSMES As ADODB.Recordset
  Dim XLI_MES As Integer
  
  
  SubQOpenRecordset XLO_RSMES, "SELECT Max(fech_dt_mes) as mes FROM Fechamento WHERE empr_cd_empresa = " & PCodEmpresa, Estatico
  
  If (Not XLO_RSMES.EOF And Not XLO_RSMES.BOF) Then
    XLT_SQL = _
        "INSERT INTO Fechamento VALUES(" & _
        FunNuloData(DateAdd("m", 1, XLO_RSMES("mes").Value), NomeSgbd) & ", " & _
        PCodEmpresa & ", " & _
        "'A', " & _
        "0)"
        Conexao.Execute XLT_SQL
  End If
  
  
  
  XLO_RSMES.Close
  
  XLI_MES = TDBGrid.Bookmark
  Adodc1.Refresh
  TDBGrid.Bookmark = XLI_MES
End Sub

Private Sub cmdExcluirMes_Click()
  Dim XLT_SQL As String
  
  On Error GoTo RotuloErro:
  
  If XGD_MESATUAL <> Adodc1.Recordset("fech_dt_mes").Value Then
    If MsgBox("A exclusão deste mês implicará na exclusão de todos seus lançamentos" & _
     Chr(13) & "Tem certeza que deseja excluir o mês " & _
     Adodc1.Recordset("fech_dt_extenso").Value & "?", vbQuestion + vbYesNo, _
     "Confirmação de Exclusão") = vbYes Then
      XLT_SQL = _
        "DELETE FROM Lancamentos " & _
        "WHERE lanc_dt_data >= " & FunNuloData(Adodc1.Recordset("fech_dt_mes").Value, NomeSgbd) & " AND " & _
        " lanc_dt_data < " & FunNuloData(DateAdd("m", 1, Adodc1.Recordset("fech_dt_mes").Value), NomeSgbd) & " AND " & _
        " empr_cd_empresa = " & PCodEmpresa
      Conexao.Execute XLT_SQL
      XLT_SQL = "DELETE FROM Fechamento WHERE fech_dt_mes = " & _
        FunNuloData(Adodc1.Recordset("fech_dt_mes").Value, NomeSgbd)
      Conexao.Execute XLT_SQL
      Adodc1.Refresh
    End If
  Else
    MsgBox "Você não pode excluir este mês pois ele está definido como o mês atual", vbCritical, "Mês Atual"
  End If
  Exit Sub
  
RotuloErro:
  MsgBox "Ocorreu um erro ao tentar excluir o mês selecionado", vbCritical, "Exclusão de Mês"
  Resume Next
  
End Sub

Private Sub CmdExportarPlanoSegmentado_Click()
On Error GoTo RotuloErro:

  Dim XLV_Mes As Variant
  Dim XLT_DESCRICAO As String
  
  If Not FunVerifica_Permissao("FecharMes", "1") Then Exit Sub
  
  XLV_Mes = funMesesExportados(dtpMes.Value)
  If Not IsNull(XLV_Mes) Then
    MsgBox "Não é possível exportar o mês atual pois ainda" & Chr(13) & _
      "existem meses anteriores sem exportar.", vbCritical, "Meses sem exportar"
    Exit Sub
  Else
    If MsgBox("Confirma exportação do mês " & Format(dtpMes.Value, "mm/yyyy") & "?", _
      vbQuestion + vbYesNo, "Exportar Mês") = vbYes Then
      
      Dim XLO_COMANDO As New ADODB.Command

      With XLO_COMANDO
        .CommandTimeout = 0
        .CommandText = "sp_CONExportarPlanoContasSegmentado"
        .CommandType = adCmdStoredProc
        Set XLO_COMANDO.ActiveConnection = ConexaoRelatorio
        .Parameters.Refresh
      End With
    
      'FILTRO DO PERÍODO
      XLO_COMANDO.Parameters(1).Value = CInt(PCodEmpresa)
      XLO_COMANDO.Parameters(2).Value = dtpMes.Value
      XLO_COMANDO.Parameters(3).Value = DateAdd("d", -1, DateAdd("m", 1, dtpMes.Value))
                  
    XLO_COMANDO.Execute
      
      XLV_Mes = Adodc1.Recordset.Bookmark
      Adodc1.Recordset.Requery adCmdText
      Adodc1.Recordset.Bookmark = XLV_Mes
      
      'REGISTRO DO LOG
      XLT_DESCRICAO = "Exportação do mês " & Format(dtpMes.Value, "mm/yyyy") & " Empresa:" & PFantasia
      Call subGravaLog(func_cd_operador, "FecharMes", "1", Now(), XLT_DESCRICAO)
    End If
  End If
  
  
  Exit Sub
RotuloErro:
  MsgBox "Ocorreu um erro ao tentar exportar o mês selecionado", vbCritical, "Exclusão de Mês"
  Resume Next
  
End Sub

Private Sub cmdFechar_Click()
  Dim XLV_Mes As Variant
  Dim XLT_DESCRICAO As String
  Dim XLO_EMPRESAVINCULADA As ADODB.Recordset
  Dim XLT_SQL As String
  Dim XLI_EMPRESAVINCULADA As Integer
  Dim XLO_LANCAMENTOS As ADODB.Recordset
  Dim XLO_CONTASCONTABEIS As ADODB.Recordset 'Empresa Vinculada
  Dim XLO_CENTROCUSTOS As ADODB.Recordset 'Empresa Vinculada
  Dim XLO_FECHAMENTO As ADODB.Recordset 'Fechamento Empresa Vinculada
  Dim ContaCredito As String
  Dim ContaDebito As String
  Dim CRCredito As String
  Dim CRDebito As String
  Dim Documento As String
  
  Documento = ""
  
  If Not FunVerifica_Permissao("FecharMes", "1") Then Exit Sub
  
  XLV_Mes = funMesesAbertos(dtpMes.Value)
  If Not IsNull(XLV_Mes) Then
    MsgBox "Não é possível fechar o mês atual pois ainda" & Chr(13) & _
      "existem meses anteriores em aberto.", vbCritical, "Meses em aberto"
    Exit Sub
  Else
    If MsgBox("Confirma o fechamento do mês " & Format(dtpMes.Value, "mm/yyyy") & "?", _
      vbQuestion + vbYesNo, "Fechar Mês") = vbYes Then
      'On Error GoTo Erro
      Screen.MousePointer = vbHourglass
      
      'Copia Lançamentos para a empresa vinculada (RET)
      '------------------------------------------------
      SubQOpenRecordset XLO_EMPRESAVINCULADA, "SELECT empr_cd_empresaVinculada FROM Empresas WHERE empr_cd_empresa = " & PCodEmpresa & "", Estatico
      If XLO_EMPRESAVINCULADA.EOF = False And Not IsNull(XLO_EMPRESAVINCULADA!empr_cd_empresaVinculada) Then
        XLI_EMPRESAVINCULADA = XLO_EMPRESAVINCULADA!empr_cd_empresaVinculada
        
        'Pesquisa a situação do mês selecionado para a empresa vinculada
        SubQOpenRecordset XLO_FECHAMENTO, "SELECT * FROM Fechamento " & _
                " WHERE month(fech_dt_mes) = " & Month(CDate(dtpMes.Value)) & "" & _
                " AND year(fech_dt_mes) = " & Year(CDate(dtpMes.Value)) & "" & _
                " AND empr_cd_empresa = " & XLO_EMPRESAVINCULADA!empr_cd_empresaVinculada & "", Estatico
        
        'Verifica se o mês está fechado
        If XLO_FECHAMENTO.EOF = False And XLO_FECHAMENTO!fech_tx_Status = "F" Then
            MsgBox "É necessário abrir o mês " & Format(dtpMes.Value, "mm/yyyy") & " da empresa vinculada para o sistema concluir esse processo.", vbInformation, "Informação"
            Screen.MousePointer = Default
            Exit Sub
        End If
        
        XLO_FECHAMENTO.Close

        'Contas Contábeis Empresa Vinculada
        SubQOpenRecordset XLO_CONTASCONTABEIS, "SELECT plco_cd_Conta, plco_cd_Estruturado, plco_tx_DescContabil FROM PlanoContas WHERE empr_cd_Empresa = " & XLO_EMPRESAVINCULADA!empr_cd_empresaVinculada & " AND plco_tx_Tipo = 'A' ORDER BY plco_cd_Estruturado", Estatico
        
        'Centros de Custo Empresa Vincula
        SubQOpenRecordset XLO_CENTROCUSTOS, "SELECT cere_cd_Pcr, cere_cd_Estruturado, cere_tx_Descricao FROM CentroResultados WHERE empr_cd_empresa = " & XLO_EMPRESAVINCULADA!empr_cd_empresaVinculada & "", Estatico
        
        'Lançamentos Empresa RET
        SubQOpenRecordset XLO_LANCAMENTOS, "SELECT * FROM ConsCONLanc WHERE empr_cd_empresa = " & PCodEmpresa & " AND lanc_dt_data >='" & Format(CDate("01/" & Format(dtpMes.Value, "mm/yyyy")), "MM/DD/YYYY") & "' AND lanc_dt_data <='" & Format(DateAdd("D", -1, DateAdd("M", 1, CDate("01/" & Format(dtpMes.Value, "mm/yyyy")))), "MM/DD/YYYY") & "'", Estatico
        
        If Not XLO_LANCAMENTOS.EOF Then
          XLO_LANCAMENTOS.MoveFirst
          
          Conexao.BeginTrans
          
          While Not XLO_LANCAMENTOS.EOF
          
              ContaCredito = ""
              ContaDebito = ""
              CRCredito = ""
              CRDebito = ""
          
              'Pesquisa contas contábeis da empresa vinculada com o mesmo código estruturado da empresa RET
              XLO_CONTASCONTABEIS.MoveFirst
              While Not XLO_CONTASCONTABEIS.EOF
              
                  If XLO_CONTASCONTABEIS!plco_cd_estruturado = XLO_LANCAMENTOS!CodEstContaCredito Then
                      'Conta Contábil Crédito
                      ContaCredito = XLO_CONTASCONTABEIS!plco_cd_conta
                  End If
              
                  If XLO_CONTASCONTABEIS!plco_cd_estruturado = XLO_LANCAMENTOS!CodEstContaDebito Then
                      'Conta Contábil Debito
                      ContaDebito = XLO_CONTASCONTABEIS!plco_cd_conta
                  End If
              
                  XLO_CONTASCONTABEIS.MoveNext
              Wend
              
              'Pesquisa centros de custo da empresa vinculada com o mesmo código estruturado da empresa RET
              XLO_CENTROCUSTOS.MoveFirst
              While Not XLO_CENTROCUSTOS.EOF
              
                  If XLO_CENTROCUSTOS!cere_cd_Estruturado = XLO_LANCAMENTOS!PcrCredito Then
                      'Centro de Custo CRédito
                      CRCredito = XLO_CENTROCUSTOS!cere_cd_Pcr
                  End If
              
                  If XLO_CENTROCUSTOS!cere_cd_Estruturado = XLO_LANCAMENTOS!PcrDebito Then
                      'Centro de Custo CRédito
                      CRDebito = XLO_CENTROCUSTOS!cere_cd_Pcr
                  End If
                  XLO_CENTROCUSTOS.MoveNext
              Wend
              
              If ContaCredito <> "" Or ContaDebito <> "" Then
                            
               Documento = Replace(Replace(Replace(Replace(Replace(XLO_LANCAMENTOS!Documento, "-", ""), Format(XLO_LANCAMENTOS!lanc_dt_data, "MMYYYY"), ""), "A", ""), " ", ""), "O", "")
               
               If Len(Documento) > 7 Then
                    Documento = Mid(Documento, 1, 6)
               End If
               
                'Cópia do Lançamento da Empresa RET para a empresa vinculada
                XLT_SQL = "INSERT INTO Lancamentos " & _
                           "(" & _
                                "lanc_dt_data, lanc_nr_Lote, " & _
                                "lanc_cd_Lanc, empr_cd_empresa, " & _
                                "plco_cd_Debito, cere_cd_PcrDebitar, " & _
                                "plco_cd_Credito, cere_cd_PcrCreditar, " & _
                                "lanc_vl_valor, lanc_tx_Historico, " & _
                                "lanc_tx_DescCustos, iden_cd_Projeto, " & _
                                "lanc_cd_OrigemFin, lanc_tx_Origem, " & _
                                "lanc_cd_estoque, lanc_cd_Patrimonio, " & _
                                "lanc_tx_Encerramento" & _
                             ") VALUES " & _
                             "(" & _
                                "'" & Format(XLO_LANCAMENTOS!lanc_dt_data, "MM/DD/YYYY") & "', 10," & funDefinirCodigoLancPorEmpresa(XLO_LANCAMENTOS!lanc_dt_data, 10, XLI_EMPRESAVINCULADA) & "," & _
                                "" & XLI_EMPRESAVINCULADA & "," & IIf(ContaDebito <> "", ContaDebito, "Null") & "," & IIf(CRDebito <> "", CRDebito, "Null") & "," & _
                                "" & IIf(ContaCredito <> "", ContaCredito, "Null") & ", " & IIf(CRCredito <> "", CRCredito, "Null") & ", " & Str(CDbl(XLO_LANCAMENTOS!lanc_vl_valor)) & "," & _
                                "'" & Replace(XLO_LANCAMENTOS!lanc_tx_Historico, "'", " ") & "', '" & Replace(XLO_LANCAMENTOS!lanc_tx_DescCustos, "'", " ") & "'," & _
                                "" & FunNuloBanco(XLO_LANCAMENTOS!iden_cd_Projeto) & "," & _
                                "" & Documento & ", Null, " & FunNuloBanco(XLO_LANCAMENTOS!lanc_cd_estoque) & "," & _
                                "" & FunNuloBanco(XLO_LANCAMENTOS!lanc_cd_Patrimonio) & "," & _
                                "" & FunNuloBanco(XLO_LANCAMENTOS!lanc_tx_Encerramento) & "" & _
                              ")"
                '"" & IIf(XLO_LANCAMENTOS!Origem <> "QualiCapi", FunNuloBanco(XLO_LANCAMENTOS!lanc_cd_origemfin), Replace(Replace(XLO_LANCAMENTOS!Documento, "-", ""), Format(XLO_LANCAMENTOS!lanc_dt_data, "MMYYYY"), "")) & ", Null, " & FunNuloBanco(XLO_LANCAMENTOS!lanc_cd_estoque) & ","
                Conexao.Execute XLT_SQL
              
              End If
          
              XLO_LANCAMENTOS.MoveNext
          Wend
            Conexao.CommitTrans
        End If
        
        XLO_CENTROCUSTOS.Close
        XLO_CONTASCONTABEIS.Close
        XLO_LANCAMENTOS.Close
        XLO_EMPRESAVINCULADA.Close
      
      End If
      
      SubFecharMes dtpMes.Value
      XLV_Mes = Adodc1.Recordset.Bookmark
      Adodc1.Recordset.Requery adCmdText
      Adodc1.Recordset.Bookmark = XLV_Mes
      
      'REGISTRO DO LOG
      XLT_DESCRICAO = "Fechamento do mês " & Format(dtpMes.Value, "mm/yyyy") & " Empresa:" & PFantasia
      Call subGravaLog(func_cd_operador, "FecharMes", "1", Now(), XLT_DESCRICAO)
      
      Screen.MousePointer = Default
    End If
  End If
  Exit Sub
  
Erro:
  MsgBox Err.Number & " - " & Err.Description, vbCritical, "Operação Inválida"
  Conexao.RollbackTrans
  Screen.MousePointer = Default
End Sub

Private Sub CmdSair_Click()
  Unload Me
End Sub

Private Sub Command2_Click()
  If Not FunVerifica_Permissao("TelaMapaFechamento", "1") Then Exit Sub
  XGD_MESMAPA = dtpMes.Value
  TelaMapaFechamento.Show
End Sub

Private Sub dtpMes_LostFocus()
  dtpMes.Value = Format(dtpMes.Value, "\01/mm/yyyy")
  Adodc1.Recordset.MoveFirst
  Adodc1.Recordset.Find "fech_dt_mes = " & Format(dtpMes.Value, "\01/mm/yyyy")
  
  
  If IsNull(TDBGrid.Bookmark) Then
  
    If MsgBox("Mês não existe. Criar?", vbYesNo, "Aviso") = vbYes Then
        Dim XLI_MES As Integer
        
        Conexao.Execute "INSERT INTO Fechamento VALUES(" & _
              FunNuloData(Format(dtpMes.Value, "\01/mm/yyyy"), NomeSgbd) & ", " & _
              PCodEmpresa & ", " & _
              "'A', " & _
              "0)"
                     
        Adodc1.Refresh
        Adodc1.Recordset.MoveFirst
        Adodc1.Recordset.Find "fech_dt_mes = " & Format(dtpMes.Value, "\01/mm/yyyy")
        
    End If
  End If
End Sub

Private Sub Form_Load()
  subConectarControleDados Adodc1, _
    "SELECT * FROM ConsCONFechamento WHERE empr_cd_empresa = " & PCodEmpresa, Estatico
  lblMes = FunMesExtenso(Month(XGD_MESATUAL)) & " de " & Year(XGD_MESATUAL)
  dtpMes.Value = XGD_MESATUAL
  dtpMes_LostFocus
End Sub

Private Sub TDBGrid_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
  If Not Adodc1.Recordset.EOF Then
    dtpMes.Value = Adodc1.Recordset("fech_dt_mes").Value
    If Adodc1.Recordset("fech_tx_status").Value = "Fechado" Then
      cmdFechar.Enabled = False
      cmdAbrir.Enabled = True
    Else
      cmdFechar.Enabled = True
      cmdAbrir.Enabled = False
    End If
    
    If Adodc1.Recordset("fech_dt_mes").Value = XGD_MESATUAL Then
      cmdAtual.Enabled = False
    Else
      cmdAtual.Enabled = True
    End If

    SubQOpenRecordset XFO_RSTOTAL, _
      "SELECT Isnull(Sum(CASE WHEN plco_cd_debito IS NOT NULL THEN lanc_vl_valor END),0) TotDebito, " & _
      " IsNull(Sum(CASE WHEN plco_cd_credito IS NOT NULL THEN lanc_vl_valor END),0) TotCredito " & _
      " FROM Lancamentos " & _
      " WHERE lanc_dt_data >= " & FunNuloData(dtpMes.Value, NomeSgbd) & _
      " AND lanc_dt_data < " & FunNuloData(DateAdd("m", 1, dtpMes.Value), NomeSgbd) & _
      " AND empr_cd_empresa = " & PCodEmpresa, Estatico
      
        lblDebito.Caption = Format(XFO_RSTOTAL("TotDebito").Value, "Standard")
        lblCredito.Caption = Format(XFO_RSTOTAL("TotCredito").Value, "Standard")
      
    SubQOpenRecordset XFO_RSTOTAL1, _
        " select Documento, CONVERT(VARCHAR, lanc_dt_data, 103) data, Isnull(sum(debitos),0) TotDebito, Isnull(sum(creditos),0) TotCredito " & _
        " FROM " & _
        " ( " & _
        "   select empr_cd_empresa, Documento, lanc_dt_data, sum(lanc_vl_valor) debitos, 0 as creditos " & _
        "   from [ConsCONLanc] " & _
        "   WHERE lanc_dt_data >= " & FunNuloData(dtpMes.Value, NomeSgbd) & _
        "   AND lanc_dt_data < " & FunNuloData(DateAdd("m", 1, dtpMes.Value), NomeSgbd) & _
        "   AND empr_cd_empresa = " & PCodEmpresa & _
        "   and not plco_cd_Debito is null " & _
        "   group by [ConsCONLanc].empr_cd_Empresa, Documento,lanc_dt_data, empr_cd_empresa" & _
        "   union " & _
        "   select empr_cd_empresa, Documento, lanc_dt_data, 0 as debitos, sum(lanc_vl_valor) as creditos " & _
        "   from [ConsCONLanc] " & _
        "   WHERE lanc_dt_data >= " & FunNuloData(dtpMes.Value, NomeSgbd) & _
        "   AND lanc_dt_data < " & FunNuloData(DateAdd("m", 1, dtpMes.Value), NomeSgbd) & _
        "   AND empr_cd_empresa = " & PCodEmpresa & _
        "   and not plco_cd_Credito is null " & _
        "   group by [ConsCONLanc].empr_cd_Empresa, Documento, lanc_dt_data,empr_cd_empresa " & _
        " ) T " & _
        " GROUP BY empr_cd_empresa, Documento, lanc_dt_data " & _
        " having abs(sum(debitos) - sum(creditos)) >= 0.01 ", "Estatico"

    If XFO_RSTOTAL1.RecordCount = 0 And _
    CCur(lblDebito.Caption) = CCur(lblCredito.Caption) And _
    CCur(lblDebito.Caption) <> 0 Then
        lblDebitoSPED.Visible = False
        lblCreditoSPED.Visible = False
        lblDocumento.Visible = False
        
        lblStatus.Caption = "Conferência Realizada"
        lblStatus.ForeColor = &H80000012
    
        CmdExportarPlanoSegmentado.Enabled = (Adodc1.Recordset("fech_tx_status").Value = "Fechado" And Adodc1.Recordset("fech_tx_exportado").Value = "N")
    
    ElseIf XFO_RSTOTAL1.RecordCount >= 1 And _
    CCur(lblDebito.Caption) <> CCur(lblCredito.Caption) Then
        lblDebitoSPED.Visible = True
        lblCreditoSPED.Visible = True
        lblDocumento.Visible = True
        lblDebitoSPED.Caption = Format(XFO_RSTOTAL1("TotDebito").Value, "Standard")
        lblCreditoSPED.Caption = Format(XFO_RSTOTAL1("TotCredito").Value, "Standard")
        lblDocumento.Caption = XFO_RSTOTAL1("Documento").Value
        cmdFechar.Enabled = False
        lblStatus.Caption = "Conferência não realizada"
        lblStatus.ForeColor = &HFF&
        
        CmdExportarPlanoSegmentado.Enabled = False
      
     Else
      lblStatus.Caption = "Não existem lançamentos para este mês"
      lblDocumento.Caption = ""
      lblDebitoSPED.Caption = "0,00"
      lblCreditoSPED.Caption = "0,00"
      
      CmdExportarPlanoSegmentado.Enabled = (Adodc1.Recordset("fech_tx_status").Value = "Fechado" And Adodc1.Recordset("fech_tx_exportado").Value = "N")
    End If
    
'    If CCur(lblDebito.Caption) = CCur(lblCredito.Caption) And _
'      CCur(lblDebito.Caption) <> 0 Then
'      lblStatus.Caption = "Conferência Realizada"
'      lblStatus.ForeColor = &H80000012
'
'      CmdExportarPlanoSegmentado.Enabled = (Adodc1.Recordset("fech_tx_status").Value = "Fechado" And Adodc1.Recordset("fech_tx_exportado").Value = "N")
'    ElseIf CCur(lblDebito.Caption) <> CCur(lblCredito.Caption) Then
'      cmdFechar.Enabled = False
'      lblStatus.Caption = "Conferência não realizada"
'      lblStatus.ForeColor = &HFF&
'
'      CmdExportarPlanoSegmentado.Enabled = False
'    Else
'      lblStatus.Caption = "Não existem lançamentos para este mês"
'
'      CmdExportarPlanoSegmentado.Enabled = (Adodc1.Recordset("fech_tx_status").Value = "Fechado" And Adodc1.Recordset("fech_tx_exportado").Value = "N")
'    End If
    XFO_RSTOTAL.Close
  End If
End Sub

Function funDefinirCodigoLancPorEmpresa(XLD_DATA As Date, XLI_NrLote As Integer, XLI_EMPRESA As Integer) As Integer
  '**********************************************************************
  'Encontra o próximo cod. livre de lancamento para a data e o lote atual
  '*****************************************************************************
  Dim XLO_RSLANC As New ADODB.Recordset

  XLO_RSLANC.Open _
    "SELECT max(lanc_cd_lanc) as lanc_cd_lanc " & _
    "FROM Lancamentos " & _
    "WHERE lanc_dt_data = " & FunNuloData(XLD_DATA, NomeSgbd) & _
    " AND lanc_nr_Lote = " & XLI_NrLote & _
    " AND empr_cd_empresa = " & XLI_EMPRESA, Conexao
      
  If Not IsNull(XLO_RSLANC("lanc_cd_Lanc").Value) Then
    funDefinirCodigoLancPorEmpresa = XLO_RSLANC("lanc_cd_Lanc").Value + 1
  Else
    funDefinirCodigoLancPorEmpresa = 1
  End If
  
  XLO_RSLANC.Close
  'Set XLO_RSLANC = Nothing
End Function

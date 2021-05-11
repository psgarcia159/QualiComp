VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmExercicioMensal 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Fechamento / Abertura de Exercício (Mensal)"
   ClientHeight    =   4455
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7320
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4455
   ScaleWidth      =   7320
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   345
      Left            =   420
      Top             =   2940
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
   Begin VB.Frame Frame1 
      Height          =   75
      Left            =   120
      TabIndex        =   11
      Top             =   3720
      Width           =   7275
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
      Left            =   6000
      TabIndex        =   10
      Top             =   3960
      Width           =   1215
   End
   Begin VB.Frame fraInformacoes 
      Caption         =   " Informações sobre o exercício: "
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3615
      Left            =   3360
      TabIndex        =   2
      Top             =   0
      Width           =   3915
      Begin VB.Frame fraPeriodoMes 
         Caption         =   "Periodo:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   795
         Left            =   180
         TabIndex        =   12
         Top             =   2025
         Width           =   3555
         Begin MSComCtl2.DTPicker dtpPeriodoIni 
            Height          =   315
            Left            =   675
            TabIndex        =   13
            Top             =   300
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            CustomFormat    =   "MM/yyyy"
            Format          =   20709379
            UpDown          =   -1  'True
            CurrentDate     =   37575
         End
         Begin MSComCtl2.DTPicker dtpPeriodoFim 
            Height          =   315
            Left            =   2310
            TabIndex        =   14
            Top             =   300
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            CustomFormat    =   "MM/yyyy"
            Format          =   20709379
            UpDown          =   -1  'True
            CurrentDate     =   37575
         End
         Begin VB.Label lblInicio 
            Alignment       =   1  'Right Justify
            Caption         =   "Inicio:"
            Height          =   195
            Left            =   180
            TabIndex        =   16
            Top             =   360
            Width           =   435
         End
         Begin VB.Label lblFim 
            Alignment       =   1  'Right Justify
            Caption         =   "Fim:"
            Height          =   195
            Left            =   1935
            TabIndex        =   15
            Top             =   360
            Width           =   315
         End
      End
      Begin VB.Frame Frame3 
         Caption         =   " Total: "
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1095
         Left            =   180
         TabIndex        =   5
         Top             =   300
         Width           =   3555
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
            Left            =   300
            TabIndex        =   9
            Top             =   720
            Width           =   675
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
            Left            =   360
            TabIndex        =   8
            Top             =   360
            Width           =   615
         End
         Begin VB.Label lblCredito 
            Caption         =   "Label7"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   1080
            TabIndex        =   7
            Top             =   720
            Width           =   2295
         End
         Begin VB.Label lblDebito 
            Caption         =   "Label7"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   1080
            TabIndex        =   6
            Top             =   360
            Width           =   2295
         End
      End
      Begin VB.CommandButton cmdAbrir 
         Caption         =   "&Abrir Exercício"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   180
         TabIndex        =   4
         Top             =   1560
         Width           =   3555
      End
      Begin VB.CommandButton cmdFechar 
         Caption         =   "&Fechar Exercício"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   180
         TabIndex        =   3
         Top             =   3045
         Width           =   3555
      End
   End
   Begin VB.Frame fraExercicios 
      Caption         =   " Exercícios: "
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3615
      Left            =   60
      TabIndex        =   0
      Top             =   0
      Width           =   3255
      Begin TrueOleDBGrid70.TDBGrid grdExercicios 
         Bindings        =   "frmExercicioMensal.frx":0000
         Height          =   3135
         Left            =   180
         TabIndex        =   1
         Top             =   300
         Width           =   2895
         _ExtentX        =   5106
         _ExtentY        =   5530
         _LayoutType     =   4
         _RowHeight      =   16
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Ano"
         Columns(0).DataField=   "feex_nr_ano"
         Columns(0).DataWidth=   19
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Fechado"
         Columns(1).DataField=   "status"
         Columns(1).DataWidth=   1
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   2
         Splits(0)._UserFlags=   0
         Splits(0).MarqueeStyle=   3
         Splits(0).RecordSelectorWidth=   503
         Splits(0)._SavedRecordSelectors=   0   'False
         Splits(0).ScrollBars=   2
         Splits(0).DividerColor=   13160660
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=2"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=2461"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2381"
         Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=1"
         Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(7)=   "Column(0)._AlignLeft=0"
         Splits(0)._ColumnProps(8)=   "Column(1).Width=1508"
         Splits(0)._ColumnProps(9)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(10)=   "Column(1)._WidthInPix=1429"
         Splits(0)._ColumnProps(11)=   "Column(1)._EditAlways=0"
         Splits(0)._ColumnProps(12)=   "Column(1)._ColStyle=513"
         Splits(0)._ColumnProps(13)=   "Column(1).Order=2"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   0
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
         _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33,.bgcolor=&H80000005&"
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
         _StyleDefs(18)  =   "Splits(0).Style:id=13,.parent=1"
         _StyleDefs(19)  =   "Splits(0).CaptionStyle:id=22,.parent=4"
         _StyleDefs(20)  =   "Splits(0).HeadingStyle:id=14,.parent=2"
         _StyleDefs(21)  =   "Splits(0).FooterStyle:id=15,.parent=3"
         _StyleDefs(22)  =   "Splits(0).InactiveStyle:id=16,.parent=5"
         _StyleDefs(23)  =   "Splits(0).SelectedStyle:id=18,.parent=6"
         _StyleDefs(24)  =   "Splits(0).EditorStyle:id=17,.parent=7"
         _StyleDefs(25)  =   "Splits(0).HighlightRowStyle:id=19,.parent=8"
         _StyleDefs(26)  =   "Splits(0).EvenRowStyle:id=20,.parent=9"
         _StyleDefs(27)  =   "Splits(0).OddRowStyle:id=21,.parent=10"
         _StyleDefs(28)  =   "Splits(0).RecordSelectorStyle:id=23,.parent=11"
         _StyleDefs(29)  =   "Splits(0).FilterBarStyle:id=24,.parent=12"
         _StyleDefs(30)  =   "Splits(0).Columns(0).Style:id=28,.parent=13,.alignment=2"
         _StyleDefs(31)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=14"
         _StyleDefs(32)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=15"
         _StyleDefs(33)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=17"
         _StyleDefs(34)  =   "Splits(0).Columns(1).Style:id=32,.parent=13,.alignment=2,.bold=0,.fontsize=975"
         _StyleDefs(35)  =   ":id=32,.italic=0,.underline=0,.strikethrough=0,.charset=2"
         _StyleDefs(36)  =   ":id=32,.fontname=Wingdings"
         _StyleDefs(37)  =   "Splits(0).Columns(1).HeadingStyle:id=29,.parent=14,.alignment=2"
         _StyleDefs(38)  =   "Splits(0).Columns(1).FooterStyle:id=30,.parent=15"
         _StyleDefs(39)  =   "Splits(0).Columns(1).EditorStyle:id=31,.parent=17"
         _StyleDefs(40)  =   "Named:id=33:Normal"
         _StyleDefs(41)  =   ":id=33,.parent=0"
         _StyleDefs(42)  =   "Named:id=34:Heading"
         _StyleDefs(43)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(44)  =   ":id=34,.wraptext=-1"
         _StyleDefs(45)  =   "Named:id=35:Footing"
         _StyleDefs(46)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(47)  =   "Named:id=36:Selected"
         _StyleDefs(48)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(49)  =   "Named:id=37:Caption"
         _StyleDefs(50)  =   ":id=37,.parent=34,.alignment=2"
         _StyleDefs(51)  =   "Named:id=38:HighlightRow"
         _StyleDefs(52)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(53)  =   "Named:id=39:EvenRow"
         _StyleDefs(54)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
         _StyleDefs(55)  =   "Named:id=40:OddRow"
         _StyleDefs(56)  =   ":id=40,.parent=33"
         _StyleDefs(57)  =   "Named:id=41:RecordSelector"
         _StyleDefs(58)  =   ":id=41,.parent=34"
         _StyleDefs(59)  =   "Named:id=42:FilterBar"
         _StyleDefs(60)  =   ":id=42,.parent=33"
      End
   End
End
Attribute VB_Name = "frmExercicioMensal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdFechar_Click()
  'Verificações
  If funPodeFecharExerc(Adodc1.Recordset("feex_nr_ano").Value) Then
    'Fecha o exercício
    FrmMudExerc.Ano = Adodc1.Recordset("feex_nr_ano").Value
    FrmMudExerc.Show vbModal
    If XGB_RESPOSTA = True Then AtualizarDados
  Else
    MsgBox "Não é possível fechar o exercício escolhido." & Chr(13) & _
      "Existem meses ou exercícios anteriores em aberto.", _
      vbCritical, "Exercícios em aberto"
  End If
End Sub

Private Sub cmdSair_Click()
  Unload Me
End Sub

Private Sub Form_Load()
  subConectarControleDados Adodc1, _
    "SELECT * FROM ConsCONFechamentoExercicio WHERE empr_cd_empresa = " & PCodEmpresa, Estatico
End Sub

Private Sub cmdAbrir_Click()
  Dim XLD_DATA As Date

  On Error GoTo Erro
  If MsgBox("Confirma a abertura do exercício de " & Adodc1.Recordset("feex_nr_ano").Value & "?", _
    vbQuestion + vbYesNo, "Abrir Exercício") = vbYes Then
    'Abre
    Conexao.BeginTrans
    '----------------------------------------
    XLD_DATA = DateSerial(Adodc1.Recordset("feex_nr_ano").Value, 12, 31)
    'Apaga o último lote de 31 de Dezembro
    Conexao.Execute _
      "DELETE FROM lancamentos " & _
      "WHERE lanc_nr_lote = (SELECT max(lanc_nr_lote) FROM lancamentos WHERE lanc_dt_data = " & FunNuloData(XLD_DATA, NomeSgbd) & ")" & _
      "  AND lanc_dt_data = " & FunNuloData(XLD_DATA, NomeSgbd) & _
      "  AND empr_cd_empresa = " & PCodEmpresa
    'Apaga o penúltimo lote de 31 de Dezembro
    Conexao.Execute _
      "DELETE FROM lancamentos " & _
      "WHERE lanc_nr_lote = (SELECT max(lanc_nr_lote) FROM lancamentos WHERE lanc_dt_data = " & FunNuloData(XLD_DATA, NomeSgbd) & ")" & _
      "  AND lanc_dt_data = " & FunNuloData(XLD_DATA, NomeSgbd) & _
      "  AND empr_cd_empresa = " & PCodEmpresa
    'Define o exercicio atual como aberto
    Conexao.Execute _
      "UPDATE FechamentoExercicio SET " & _
      "feex_tx_status = 'A' " & _
      "WHERE feex_nr_ano = " & Year(XLD_DATA) & _
      "  AND empr_cd_empresa = " & PCodEmpresa
    '----------------------------------------
    Conexao.CommitTrans
    AtualizarDados
  End If
  Exit Sub
  
Erro:
  Conexao.RollbackTrans
  MsgBox Err.Number & " - " & Err.Description
End Sub

Private Sub grdExercicios_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
  If Not Adodc1.Recordset.EOF Then
    If Adodc1.Recordset("feex_tx_status").Value = "F" Then
      cmdFechar.Enabled = False
      cmdAbrir.Enabled = True
    Else
      cmdFechar.Enabled = True
      cmdAbrir.Enabled = False
    End If
    lblDebito.Caption = Format(Adodc1.Recordset("debito").Value, "Standard")
    lblCredito.Caption = Format(Adodc1.Recordset("credito").Value, "Standard")
  End If
End Sub

Private Sub AtualizarDados()
  Dim XLV_BOOKMARK As Variant
  
  XLV_BOOKMARK = Adodc1.Recordset.bookmark
  Adodc1.Refresh
  Adodc1.Recordset.bookmark = XLV_BOOKMARK
  If Adodc1.Recordset("feex_tx_status").Value = "A" Then
    cmdAbrir.Enabled = False
    cmdFechar.Enabled = True
  Else
    cmdAbrir.Enabled = True
    cmdFechar.Enabled = False
  End If
End Sub

Function funPodeFecharExerc(Ano As Integer) As Boolean
  Dim XLO_RSEXERC As ADODB.Recordset
  Dim XLB_FECHADO As Boolean
  
  SubQOpenRecordset XLO_RSEXERC, _
    "SELECT * FROM fechamentoexercicio " & _
    "WHERE feex_nr_ano < " & Ano, _
    Estatico
  XLB_FECHADO = True
  While (Not XLO_RSEXERC.EOF) And XLB_FECHADO
    If XLO_RSEXERC("feex_tx_status").Value = "A" Then XLB_FECHADO = False
    XLO_RSEXERC.MoveNext
  Wend
  XLO_RSEXERC.Close
  
  SubQOpenRecordset XLO_RSEXERC, _
    "SELECT * " & _
    "FROM fechamento " & _
    "WHERE fech_dt_mes = (SELECT max(fech_dt_mes) FROM fechamento WHERE year(fech_dt_mes) = " & Ano & ")", _
    Estatico
  If XLO_RSEXERC("fech_tx_status").Value = "A" Then XLB_FECHADO = False

  funPodeFecharExerc = XLB_FECHADO
End Function

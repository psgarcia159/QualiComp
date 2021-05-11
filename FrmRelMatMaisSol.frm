VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelMatMaisSol 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Materiais Mais Solicitados"
   ClientHeight    =   2805
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5790
   Icon            =   "FrmRelMatMaisSol.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2805
   ScaleWidth      =   5790
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdGrafico 
      Caption         =   "Tipo do Gráfico..."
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
      Left            =   60
      TabIndex        =   16
      Top             =   2340
      Width           =   1575
   End
   Begin MSAdodcLib.Adodc datCategoria 
      Height          =   330
      Left            =   2040
      Top             =   1920
      Visible         =   0   'False
      Width           =   1515
      _ExtentX        =   2672
      _ExtentY        =   582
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
   Begin VB.CommandButton cmdLimparCat 
      Height          =   285
      Left            =   5340
      Picture         =   "FrmRelMatMaisSol.frx":2AFA
      Style           =   1  'Graphical
      TabIndex        =   13
      Top             =   1860
      Width           =   315
   End
   Begin MSAdodcLib.Adodc DatSolicitante 
      Height          =   330
      Left            =   2040
      Top             =   1500
      Visible         =   0   'False
      Width           =   1515
      _ExtentX        =   2672
      _ExtentY        =   582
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
   Begin VB.CommandButton cmdImprimir 
      Caption         =   "&Imprimir"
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
      Left            =   3120
      TabIndex        =   12
      Top             =   2340
      Width           =   1215
   End
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "&Cancelar"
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
      Left            =   4500
      TabIndex        =   11
      Top             =   2340
      Width           =   1215
   End
   Begin VB.CommandButton cmdLimparSol 
      Height          =   285
      Left            =   5340
      Picture         =   "FrmRelMatMaisSol.frx":2BFC
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   1500
      Width           =   315
   End
   Begin MSAdodcLib.Adodc datCC 
      Height          =   330
      Left            =   2040
      Top             =   1140
      Visible         =   0   'False
      Width           =   1515
      _ExtentX        =   2672
      _ExtentY        =   582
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
   Begin VB.CommandButton cmdLimparCC 
      Height          =   285
      Left            =   5340
      Picture         =   "FrmRelMatMaisSol.frx":2CFE
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   1140
      Width           =   315
   End
   Begin VB.Frame fraPeriodo 
      Caption         =   "Período da Solicitação:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   60
      TabIndex        =   0
      Top             =   60
      Width           =   5595
      Begin MSComCtl2.DTPicker dtpInicio 
         Height          =   315
         Left            =   1020
         TabIndex        =   1
         Top             =   420
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CheckBox        =   -1  'True
         Format          =   60227585
         CurrentDate     =   37520
      End
      Begin MSComCtl2.DTPicker dtpFim 
         Height          =   315
         Left            =   3540
         TabIndex        =   2
         Top             =   420
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CheckBox        =   -1  'True
         Format          =   60227585
         CurrentDate     =   37520
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Inicio:"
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
         Left            =   300
         TabIndex        =   4
         Top             =   480
         Width           =   615
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         Caption         =   "Fim:"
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
         Left            =   2820
         TabIndex        =   3
         Top             =   480
         Width           =   615
      End
   End
   Begin MSDataListLib.DataCombo cboCC 
      Bindings        =   "FrmRelMatMaisSol.frx":2E00
      Height          =   315
      Left            =   1380
      TabIndex        =   6
      Top             =   1140
      Width           =   3975
      _ExtentX        =   7011
      _ExtentY        =   556
      _Version        =   393216
      Style           =   2
      ListField       =   "cere_tx_Descricao"
      BoundColumn     =   "cere_cd_Pcr"
      Text            =   ""
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin MSDataListLib.DataCombo cboSolicitante 
      Bindings        =   "FrmRelMatMaisSol.frx":2E14
      Height          =   315
      Left            =   1380
      TabIndex        =   10
      Top             =   1500
      Width           =   3975
      _ExtentX        =   7011
      _ExtentY        =   556
      _Version        =   393216
      Style           =   2
      ListField       =   "func_tx_nome"
      BoundColumn     =   "func_cd_operador"
      Text            =   ""
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin MSDataListLib.DataCombo cboCategoria 
      Bindings        =   "FrmRelMatMaisSol.frx":2E31
      Height          =   315
      Left            =   1380
      TabIndex        =   14
      Top             =   1860
      Width           =   3975
      _ExtentX        =   7011
      _ExtentY        =   556
      _Version        =   393216
      Style           =   2
      ListField       =   "DESCCAT"
      BoundColumn     =   "cate_cd_estruturado"
      Text            =   ""
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Label lblCategoria 
      Alignment       =   1  'Right Justify
      Caption         =   "Categoria:"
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
      Left            =   360
      TabIndex        =   15
      Top             =   1980
      Width           =   975
   End
   Begin VB.Label lblSol 
      Alignment       =   1  'Right Justify
      Caption         =   "Solicitante:"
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
      Left            =   360
      TabIndex        =   9
      Top             =   1620
      Width           =   975
   End
   Begin VB.Label lblCC 
      Alignment       =   1  'Right Justify
      Caption         =   "Centro de Custo:"
      Height          =   195
      Left            =   60
      TabIndex        =   7
      Top             =   1260
      Width           =   1275
   End
End
Attribute VB_Name = "FrmRelMatMaisSol"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim XFO_RSGRAFICO As ADODB.Recordset
Dim XFI_GRAFICO As Integer

Private Sub CmdCancelar_Click()
  Unload Me
End Sub

Private Sub cmdGrafico_Click()
  XFI_GRAFICO = funEscolherGrafico(crStackedBarGraph, 1)
End Sub

Private Sub cmdImprimir_Click()
  If XFormulario = "Materiais Mais Solicitados" Then
    subImprimir_MaisSolicitados
  Else
    subImprimir_MaisComprados
  End If
End Sub

Private Sub subImprimir_MaisComprados()
  Dim FiltroData As String, FiltroCategoria As String
  Dim XLO_RSSUBRELATORIO As ADODB.Recordset
  
  FiltroData = "Período: Geral"
  FiltroCategoria = "Categoria: Geral"
  
  XGT_SELECAO = ""
  XGT_CONJUNCAO = ""
  
  'Período da Autorização
  If (Not IsNull(dtpInicio.Value)) And IsNull(dtpFim.Value) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "aufo_dt_emissao >= '" & Format(dtpInicio.Value, "mm/dd/yyyy") & "'"
    XGT_CONJUNCAO = " AND "
    FiltroData = "Período: A partir de " & Format(dtpInicio.Value, "dd/mm/yyyy")
  ElseIf (IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "aufo_dt_emissao <= '" & Format(dtpFim.Value, "mm/dd/yyyy") & "'"
    XGT_CONJUNCAO = " AND "
    FiltroData = "Período: Até " & Format(dtpFim.Value, "dd/mm/yyyy")
  ElseIf (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "aufo_dt_emissao >= '" & Format(dtpInicio.Value, "mm/dd/yyyy") & _
      "' AND aufo_dt_emissao <= '" & Format(dtpFim.Value, "mm/dd/yyyy") & "'"
    XGT_CONJUNCAO = " AND "
    FiltroData = "Período: De " & Format(dtpInicio.Value, "dd/mm/yyyy") & " até " & _
      Format(dtpFim.Value, "dd/mm/yyyy")
  End If
  
  'Categoria
  If cboCategoria.Text <> "" Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "cate_cd_estruturado LIKE '" & _
      Left(cboCategoria.BoundText, datCategoria.Recordset("cate_nr_tamnivel").Value) & "%'"
    XGT_CONJUNCAO = " AND "
    FiltroCategoria = "Categoria: " & datCategoria.Recordset("cate_cd_estruturado").Value & _
      " - " & datCategoria.Recordset("cate_tx_descricao").Value
  End If

  'Prepara o recordset do relatorio
  If XGT_SELECAO = "" Then
    Set XGO_RSRELATORIO = Conexao.Execute("SELECT * FROM ConsCOMRelMatMaisCompr")
    Set XLO_RSSUBRELATORIO = Conexao.Execute("SELECT TOP 10 * FROM ConsCOMRelMatMaisCompr")
  Else
    Set XGO_RSRELATORIO = Conexao.Execute("SELECT * FROM ConsCOMRelMatMaisCompr WHERE " & XGT_SELECAO)
    Set XLO_RSSUBRELATORIO = Conexao.Execute("SELECT TOP 10 * FROM ConsCOMRelMatMaisCompr WHERE " & XGT_SELECAO)
  End If
  If XGO_RSRELATORIO.EOF Then
    MsgBox "Não existem registros a serem impressos", vbInformation, "Relatório sem dados"
    Exit Sub
  End If
  Set XGO_RSCABECALHO = Conexao.Execute("SELECT * FROM Empresas")
  
  'Abre o relatório
  Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path & "\Relatorios\RelMatMaisCompr.rpt")
  
  'Passa o recordset para o relatorio
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
  
  'Ativa o relatório
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("Codigo").Text = PCodEmpresa
    .GetItemByName("FiltroData").Text = Chr(34) & FiltroData & Chr(34)
    .GetItemByName("FiltroCategoria").Text = Chr(34) & FiltroCategoria & Chr(34)
  End With
  With FrmVisRelatorios
    .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XLO_RSSUBRELATORIO, "Grafico"
    .subAlterarTipoGrafico XGR_RELATORIO, "Grafico", XFI_GRAFICO
    .SubVerRelatorio XGR_RELATORIO, ""
  End With
End Sub

Private Sub subImprimir_MaisSolicitados()
  Dim FiltroData As String, FiltroCC As String, FiltroSolicitante As String, FiltroCategoria As String
  
  FiltroData = "Período: Geral"
  FiltroCC = "Centro de Custo: Geral"
  FiltroSolicitante = "Solicitante: Geral"
  FiltroCategoria = "Categoria: Geral"

  XGT_SELECAO = ""
  XGT_CONJUNCAO = ""
  
  'Período da Solicitação
  If (Not IsNull(dtpInicio.Value)) And IsNull(dtpFim.Value) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "soli_dt_solicitacao >= '" & Format(dtpInicio.Value, "mm/dd/yyyy") & "'"
    XGT_CONJUNCAO = " AND "
    FiltroData = "Período: A partir de " & Format(dtpInicio.Value, "dd/mm/yyyy")
  ElseIf (IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "soli_dt_solicitacao <= '" & Format(dtpFim.Value, "mm/dd/yyyy") & "'"
    XGT_CONJUNCAO = " AND "
    FiltroData = "Período: Até " & Format(dtpFim.Value, "dd/mm/yyyy")
  ElseIf (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "soli_dt_solicitacao >= '" & Format(dtpInicio.Value, "mm/dd/yyyy") & _
      "' AND soli_dt_solicitacao <= '" & Format(dtpFim.Value, "mm/dd/yyyy") & "'"
    XGT_CONJUNCAO = " AND "
    FiltroData = "Período: De " & Format(dtpInicio.Value, "dd/mm/yyyy") & " até " & _
      Format(dtpFim.Value, "dd/mm/yyyy")
  End If
  
  'Centro de Custo
  If cboCC.Text <> "" Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "cere_cd_pcr = " & cboCC.BoundText
    XGT_CONJUNCAO = " AND "
    FiltroCC = "Centro de Custo: " & cboCC.Text
  End If
  
  'Solicitante
  If cboSolicitante.Text <> "" Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "func_cd_solicitante = " & cboSolicitante.BoundText
    XGT_CONJUNCAO = " AND "
    FiltroSolicitante = "Solicitante: " & cboSolicitante.Text
  End If
  
  'Categoria
  If cboCategoria.Text <> "" Then
    datCategoria.Recordset.Bookmark = cboCategoria.SelectedItem
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "cate_cd_estruturado LIKE '" & _
      Left(cboCategoria.BoundText, datCategoria.Recordset("cate_nr_tamnivel").Value) & "%'"
    XGT_CONJUNCAO = " AND "
    FiltroCategoria = "Categoria: " & datCategoria.Recordset("cate_cd_estruturado").Value & _
      " - " & datCategoria.Recordset("cate_tx_descricao").Value
  End If

  'Empresa Ativa
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "empr_cd_empresa = " & CStr(PCodEmpresa)

  'Prepara o recordset do relatorio
  Set XGO_RSRELATORIO = Conexao.Execute("SELECT * FROM ConsCOMRelMatMaisSolicitados WHERE " & XGT_SELECAO)
  If XGO_RSRELATORIO.EOF Then
    MsgBox "Não existem registros a serem impressos", vbInformation, "Relatório sem dados"
    Exit Sub
  End If
  Set XFO_RSGRAFICO = Conexao.Execute("SELECT TOP 10 * FROM ConsCOMRelMatMaisSolicitados WHERE " & XGT_SELECAO)
  Set XGO_RSCABECALHO = Conexao.Execute("SELECT * FROM Empresas")
  
  'Abre o relatório
  Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path & "\Relatorios\RelMatMaisSolicitados.rpt")
  
  'Passa o recordset para o relatorio
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
  
  'Ativa o relatório
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("Codigo").Text = PCodEmpresa
    .GetItemByName("FiltroPeriodo").Text = Chr(34) & FiltroData & Chr(34)
    .GetItemByName("FiltroCC").Text = Chr(34) & FiltroCC & Chr(34)
    .GetItemByName("FiltroSolicitante").Text = Chr(34) & FiltroSolicitante & Chr(34)
    .GetItemByName("FiltroCategoria").Text = Chr(34) & FiltroCategoria & Chr(34)
  End With
  With FrmVisRelatorios
    .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XFO_RSGRAFICO, "grafico"
    .subAlterarTipoGrafico XGR_RELATORIO, "Grafico", XFI_GRAFICO
    .SubVerRelatorio XGR_RELATORIO, ""
  End With
End Sub

Private Sub cmdLimparCat_Click()
  cboCategoria.BoundText = ""
End Sub

Private Sub cmdLimparCC_Click()
  cboCC.BoundText = ""
End Sub

Private Sub cmdLimparSol_Click()
  cboSolicitante.BoundText = ""
End Sub

Private Sub Form_Load()
  Dim XLI_DIF As Integer
    
  Set Formulario = Me
  If XFormulario = "Materiais Mais Comprados" Then
    lblCC.Visible = False
    cboCC.Visible = False
    cmdLimparCC = False
    lblSol.Visible = False
    cboSolicitante.Visible = False
    cmdLimparSol.Visible = False
    XLI_DIF = cboCategoria.Top - cboCC.Top
    Me.Height = Me.Height - XLI_DIF
    lblCategoria.Top = lblCategoria.Top - XLI_DIF
    cboCategoria.Top = cboCategoria.Top - XLI_DIF
    cmdLimparCat.Top = cmdLimparCat.Top - XLI_DIF
    cmdImprimir.Top = cmdImprimir.Top - XLI_DIF
    cmdCancelar.Top = cmdCancelar.Top - XLI_DIF
    cmdGrafico.Top = cmdGrafico.Top - XLI_DIF
    fraPeriodo.Caption = "Período da Autorização"
  ElseIf XFormulario = "Materiais Mais Solicitados" Then
    subConectarControleDadosNV DatSolicitante, _
      "SELECT func_cd_operador, func_tx_nome FROM Funcionarios ORDER BY func_tx_nome", Estatico
    subConectarControleDadosNV datCC, _
      "SELECT cere_cd_Pcr, cere_tx_Descricao FROM CentroResultados WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY cere_tx_Descricao", Estatico
    fraPeriodo.Caption = "Período da Solicitação"
  End If
  subConectarControleDadosNV datCategoria, _
    "SELECT cate_tx_descricao, cate_cd_estruturado, cate_nr_tamnivel, cate_cd_estruturado + ' - ' + cate_tx_descricao as DESCCAT FROM Categorias ORDER BY DESCCAT", Estatico
  Me.Caption = XFormulario
  dtpInicio.Value = DateAdd("m", -1, Now)
  dtpFim.Value = Now
End Sub

Private Sub Form_Unload(Cancel As Integer)
  Set XFO_RSGRAFICO = Nothing
End Sub

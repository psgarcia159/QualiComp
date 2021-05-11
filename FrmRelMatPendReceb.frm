VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelMatPendReceb 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Materiais Pendentes de Recebimento"
   ClientHeight    =   3570
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5835
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmRelMatPendReceb.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3570
   ScaleWidth      =   5835
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame2 
      Caption         =   "Período de Recebimento do Material:"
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
      Left            =   120
      TabIndex        =   16
      Top             =   0
      Width           =   5595
      Begin MSComCtl2.DTPicker dtpInicio 
         Height          =   315
         Left            =   1020
         TabIndex        =   0
         Top             =   420
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         Format          =   60293121
         CurrentDate     =   37520
      End
      Begin MSComCtl2.DTPicker dtpFim 
         Height          =   315
         Left            =   3540
         TabIndex        =   1
         Top             =   420
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         Format          =   60293121
         CurrentDate     =   37520
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         Caption         =   "Fim:"
         Height          =   195
         Left            =   2820
         TabIndex        =   18
         Top             =   480
         Width           =   615
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Inicio:"
         Height          =   195
         Left            =   300
         TabIndex        =   17
         Top             =   480
         Width           =   615
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Status do Material:"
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
      Left            =   120
      TabIndex        =   15
      Top             =   2220
      Width           =   5595
      Begin VB.CheckBox chkNAtrasado 
         Caption         =   "Não Atrasados"
         Height          =   255
         Left            =   3000
         TabIndex        =   6
         Top             =   360
         Value           =   1  'Checked
         Width           =   1515
      End
      Begin VB.CheckBox chkAtrasado 
         Caption         =   "Atrasados"
         Height          =   255
         Left            =   1380
         TabIndex        =   5
         Top             =   360
         Value           =   1  'Checked
         Width           =   1215
      End
   End
   Begin VB.CommandButton cmdImprimir 
      Caption         =   "Imprimir..."
      Height          =   375
      Left            =   3120
      TabIndex        =   7
      Top             =   3120
      Width           =   1215
   End
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   4500
      TabIndex        =   8
      Top             =   3120
      Width           =   1215
   End
   Begin VB.CommandButton Command1 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   5340
      Picture         =   "FrmRelMatPendReceb.frx":2AFA
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   1440
      Width           =   315
   End
   Begin VB.CommandButton btnLimparSol 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   5340
      Picture         =   "FrmRelMatPendReceb.frx":2BFC
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   1080
      Width           =   315
   End
   Begin VB.CommandButton Command2 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   5340
      Picture         =   "FrmRelMatPendReceb.frx":2CFE
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   1800
      Width           =   315
   End
   Begin MSDataListLib.DataCombo cboCC 
      Bindings        =   "FrmRelMatPendReceb.frx":2E00
      Height          =   315
      Left            =   1680
      TabIndex        =   2
      Top             =   1080
      Width           =   3675
      _ExtentX        =   6482
      _ExtentY        =   556
      _Version        =   393216
      Style           =   2
      ListField       =   "cere_tx_Descricao"
      BoundColumn     =   "cere_cd_Pcr"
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
   Begin MSDataListLib.DataCombo cboFornecedor 
      Bindings        =   "FrmRelMatPendReceb.frx":2E14
      Height          =   315
      Left            =   1680
      TabIndex        =   3
      Top             =   1440
      Width           =   3675
      _ExtentX        =   6482
      _ExtentY        =   556
      _Version        =   393216
      Style           =   2
      ListField       =   "focl_tx_Fantasia"
      BoundColumn     =   "focl_cd_FornCli"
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
   Begin MSDataListLib.DataCombo cboMaterial 
      Bindings        =   "FrmRelMatPendReceb.frx":2E30
      Height          =   315
      Left            =   1680
      TabIndex        =   4
      Top             =   1800
      Width           =   3675
      _ExtentX        =   6482
      _ExtentY        =   556
      _Version        =   393216
      Style           =   2
      ListField       =   "mate_tx_nomegenerico"
      BoundColumn     =   "mate_cd_reduzido"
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
   Begin MSAdodcLib.Adodc datCC 
      Height          =   330
      Left            =   120
      Top             =   3060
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
   Begin MSAdodcLib.Adodc datFornecedor 
      Height          =   330
      Left            =   120
      Top             =   3420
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
   Begin MSAdodcLib.Adodc datMaterial 
      Height          =   330
      Left            =   120
      Top             =   3780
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
   Begin VB.Label Label6 
      Alignment       =   1  'Right Justify
      Caption         =   "Fornecedor:"
      Height          =   195
      Left            =   60
      TabIndex        =   14
      Top             =   1500
      Width           =   1515
   End
   Begin VB.Label Label4 
      Alignment       =   1  'Right Justify
      Caption         =   "Centro de Custo:"
      Height          =   195
      Left            =   60
      TabIndex        =   13
      Top             =   1200
      Width           =   1515
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Material:"
      Height          =   195
      Left            =   60
      TabIndex        =   12
      Top             =   1860
      Width           =   1515
   End
End
Attribute VB_Name = "FrmRelMatPendReceb"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnLimparSol_Click()
  cboCC.BoundText = ""
End Sub

Private Sub cmdCancelar_Click()
  Unload Me
End Sub

Private Sub cmdImprimir_Click()
  Dim FiltroData As String, FiltroCC As String, FiltroFornecedor As String, _
    FiltroMaterial As String, FiltroStatus As String
  Dim FlagAtrasado As Boolean
  
  FiltroData = "Periodo: Geral"
  FiltroCC = "Centro de Custo: Geral"
  FiltroFornecedor = "Fornecedor: Geral"
  FiltroMaterial = "Material: Geral"
  FiltroStatus = "Status: Geral"
  FlagAtrasado = False

  XGT_SELECAO = ""
  XGT_CONJUNCAO = ""
  
  'Período de Recebimento do Material
  If (Not IsNull(dtpInicio.Value)) And IsNull(dtpFim.Value) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "aufo_dt_entrega >= '" & Format(dtpInicio.Value, "mm/dd/yyyy") & "'"
    XGT_CONJUNCAO = " AND "
    FiltroData = "Período de Recebimento: A partir de " & Format(dtpInicio.Value, "dd/mm/yyyy")
  ElseIf (IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "aufo_dt_entrega <= '" & Format(dtpFim.Value, "mm/dd/yyyy") & "'"
    XGT_CONJUNCAO = " AND "
    FiltroData = "Período de Recebimento: Até " & Format(dtpFim.Value, "dd/mm/yyyy")
  ElseIf (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "aufo_dt_entrega >= '" & Format(dtpInicio.Value, "mm/dd/yyyy") & _
      "' AND aufo_dt_entrega <= '" & Format(dtpFim.Value, "mm/dd/yyyy") & "'"
    XGT_CONJUNCAO = " AND "
    FiltroData = "Período de Recebimento: De " & Format(dtpInicio.Value, "dd/mm/yyyy") & " até " & _
      Format(dtpFim.Value, "dd/mm/yyyy")
  End If
  
  'Centro de Custo
  If cboCC.Text <> "" Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "cere_cd_pcr = " & cboCC.BoundText
    XGT_CONJUNCAO = " AND "
    FiltroCC = "Centro de Custo: " & cboCC.Text
  End If
  
  'Fornecedor
  If cboFornecedor.Text <> "" Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "focl_cd_forncli = " & cboFornecedor.BoundText
    XGT_CONJUNCAO = " AND "
    FiltroEmitente = "Fornecedor: " & cboFornecedor.Text
  End If
  
  'Material
  If cboMaterial.Text <> "" Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "mate_cd_reduzido = " & cboMaterial.BoundText
    XGT_CONJUNCAO = " AND "
    
    If InStr(cboMaterial.Text, Chr(34)) <> 0 Then
       FiltroMaterial = "Material: " & Mid(cboMaterial.Text, 1, (InStr(cboMaterial.Text, Chr(34)) - 1)) & "''" & Mid(cboMaterial.Text, (InStr(cboMaterial.Text, Chr(34)) + 1), Len(cboMaterial.Text)) '08/07/09 - Patrícia. Substitui o caracter "" por '' na descrição do Material.
    Else
       FiltroMaterial = "Material: " & cboMaterial.Text
    End If
  End If
  
  'Status
  If chkAtrasado.Value = 0 And chkNAtrasado.Value = 1 Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "(aufo_dt_entrega > '" & Format(Date, "mm/dd/yyyy") & "' or aufo_dt_entrega = '" & Format(Date, "mm/dd/yyyy") & "')"
    XGT_CONJUNCAO = " AND "
    FiltroStatus = "Status: Materiais dentro do prazo"
  ElseIf chkAtrasado.Value = 1 And chkNAtrasado.Value = 0 Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "aufo_dt_entrega < '" & Format(Date, "mm/dd/yyyy") & "'"
    XGT_CONJUNCAO = " AND "
    FiltroStatus = "Status: Materiais atrasados"
    FlagAtrasado = True
  End If
  
  'Materiais ainda não recebidos
  XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "aufo_dt_fechamento IS NULL"
  XGT_CONJUNCAO = " AND "
  
  'Empresa Ativa
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "empr_cd_empresa = " & CStr(PCodEmpresa)

  'Prepara o recordset do relatorio
  Set XGO_RSCABECALHO = Conexao.Execute("SELECT * FROM Empresas")
  Set XGO_RSRELATORIO = Conexao.Execute("SELECT * FROM ConsCOMRelMatPendReceb WHERE " & XGT_SELECAO)
  If XGO_RSRELATORIO.EOF Then
    MsgBox "Não existem registros a serem impressos", vbInformation, "Relatório sem dados"
    Exit Sub
  End If
  
  'Abre o relatório
  If FlagAtrasado = True Then
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path & "\Relatorios\RelMateriaisPendReceb_Atrasados.rpt")
  Else
        If (chkAtrasado.Value = 0 And chkNAtrasado.Value = 1) Then
            Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path & "\Relatorios\RelMateriaisPendReceb_Atrasados.rpt")
        Else
            Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path & "\Relatorios\RelMateriaisPendReceb.rpt")
        End If
  End If
  
  
  'Passa o recordset para o relatorio
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
  
  'Ativa o relatório
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("Codigo").Text = PCodEmpresa
    .GetItemByName("FiltroData").Text = Chr(34) & FiltroData & Chr(34)
    .GetItemByName("FiltroCC").Text = Chr(34) & FiltroCC & Chr(34)
    .GetItemByName("FiltroFornecedor").Text = Chr(34) & FiltroFornecedor & Chr(34)
    .GetItemByName("FiltroMaterial").Text = Chr(34) & FiltroMaterial & Chr(34)
    .GetItemByName("FiltroStatus").Text = Chr(34) & FiltroStatus & Chr(34)
    .GetItemByName("FlagAtrasado").Text = FlagAtrasado
  End With
  FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
  FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
End Sub

Private Sub Command1_Click()
  cboFornecedor.BoundText = ""
End Sub

Private Sub Command2_Click()
  cboMaterial.BoundText = ""
End Sub

Private Sub Form_Load()
    Set Formulario = Me
    Call subCentralizaFormulario(Formulario)
  dtpInicio.Value = Date - 30
  dtpFim.Value = Date
  
  subConectarControleDadosNV datCC, _
    "SELECT cere_cd_Pcr, cere_tx_Descricao " & _
    "FROM CentroResultados " & _
    "WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY cere_tx_Descricao", _
    Estatico
  subConectarControleDadosNV datFornecedor, _
    "SELECT focl_cd_FornCli, focl_tx_Fantasia " & _
    "FROM FornClientes " & _
    "WHERE focl_tx_Tipo <> 'F' ORDER BY focl_tx_Fantasia", _
    Estatico
  subConectarControleDadosNV datMaterial, _
    "SELECT mate_cd_reduzido, mate_tx_nomegenerico " & _
    "FROM Materiais ORDER BY mate_tx_nomegenerico", _
    Estatico
End Sub

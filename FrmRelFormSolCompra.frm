VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form FrmRelFormSolCompra 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Formulário de Solicitação de Compra de Material"
   ClientHeight    =   1575
   ClientLeft      =   3450
   ClientTop       =   4155
   ClientWidth     =   5850
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmRelFormSolCompra.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1575
   ScaleWidth      =   5850
   StartUpPosition =   1  'CenterOwner
   Begin MSAdodcLib.Adodc DatSolicitacao 
      Height          =   330
      Left            =   60
      Top             =   1200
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
      Caption         =   "Imprimir..."
      Height          =   375
      Left            =   3180
      TabIndex        =   2
      Top             =   1140
      Width           =   1215
   End
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   4560
      TabIndex        =   3
      Top             =   1140
      Width           =   1215
   End
   Begin Threed.SSPanel SSPanel1 
      Align           =   1  'Align Top
      Height          =   1035
      Left            =   0
      TabIndex        =   4
      Top             =   0
      Width           =   5850
      _Version        =   65536
      _ExtentX        =   10319
      _ExtentY        =   1826
      _StockProps     =   15
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Begin VB.TextBox edtNumero 
         Height          =   315
         Left            =   120
         TabIndex        =   0
         Top             =   480
         Width           =   915
      End
      Begin MSDataListLib.DataCombo cboDescricao 
         Bindings        =   "FrmRelFormSolCompra.frx":2AFA
         Height          =   315
         Left            =   1140
         TabIndex        =   1
         Top             =   480
         Width           =   4575
         _ExtentX        =   8070
         _ExtentY        =   556
         _Version        =   393216
         Style           =   2
         ListField       =   "soli_tx_descricao"
         BoundColumn     =   "soli_cd_codigo"
         Text            =   ""
      End
      Begin VB.Label Label2 
         Caption         =   "Descrição da Solicitação:"
         Height          =   195
         Left            =   1140
         TabIndex        =   6
         Top             =   240
         Width           =   1875
      End
      Begin VB.Label Label1 
         Caption         =   "Número:"
         Height          =   195
         Left            =   180
         TabIndex        =   5
         Top             =   240
         Width           =   795
      End
   End
End
Attribute VB_Name = "FrmRelFormSolCompra"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cboDescricao_Change()
  If cboDescricao.Text <> "" Then
    DatSolicitacao.Recordset.Bookmark = cboDescricao.SelectedItem
    edtNumero.Text = cboDescricao.BoundText
  End If
End Sub

Private Sub CmdCancelar_Click()
  Unload Me
End Sub

Private Sub cmdImprimir_Click()
  'Verificações
  If cboDescricao.Text = "" Then
    MsgBox "Você deve escolher uma solicitação", vbCritical, "Erro"
    cboDescricao.SetFocus
    Exit Sub
  End If
  subImprimirFormSolicitacao cboDescricao.BoundText
End Sub

' Alterado de Integer para Long em 12/05/2023
' -------------------------------------------
Sub subImprimirFormSolicitacao(XLI_CODSOLICITACAO As Long)
  'Prepara o recordset do relatorio
  Set XGO_RSCABECALHO = Conexao.Execute("SELECT * FROM Empresas")
  Set XGO_RSRELATORIO = Conexao.Execute("SELECT * FROM ConsCOMFrmSolicitacoes WHERE Soli_cd_codigo = " & XLI_CODSOLICITACAO)
  If XGO_RSRELATORIO.EOF Then
    MsgBox "Não existem registros a serem impressos", vbInformation, "Relatório sem dados"
    Exit Sub
  End If
  
  'Abre o relatório
  Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path & "\Relatorios\FrmSolicitacaoCompra.rpt")
  
  'Passa o recordset para o relatorio
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
  
  'Ativa o relatório
  XGR_RELATORIO.FormulaFields.GetItemByName("Codigo").Text = PCodEmpresa
  FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
  FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
End Sub

Private Sub edtNumero_LostFocus()
  If edtNumero.Text <> "" Then
    cboDescricao.BoundText = edtNumero.Text
    If cboDescricao.Text = "" Then
      MsgBox "Não existe solicitacao com este código", vbCritical, "Erro"
      Exit Sub
    End If
  End If
End Sub

Private Sub Form_Load()
    Set Formulario = Me
    Call subCentralizaFormulario(Formulario)
    subConectarControleDadosNV DatSolicitacao, "SELECT soli_cd_codigo, soli_tx_descricao FROM ConsCOMSolicitacoes WHERE Empr_cd_empresa = " & PCodEmpresa & " ORDER BY soli_tx_descricao", Estatico
End Sub

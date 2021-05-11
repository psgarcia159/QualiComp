VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelFormPedCot 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Formulário de Pedido de Cotação"
   ClientHeight    =   4080
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7275
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmRelFormPedCot.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4080
   ScaleWidth      =   7275
   StartUpPosition =   1  'CenterOwner
   Begin MSAdodcLib.Adodc datCC 
      Height          =   330
      Left            =   60
      Top             =   3840
      Visible         =   0   'False
      Width           =   1545
      _ExtentX        =   2725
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
      Caption         =   "DatCC"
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
   Begin VB.Frame Frame2 
      Caption         =   "Informações sobre o Pedido:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1755
      Left            =   60
      TabIndex        =   0
      Top             =   60
      Width           =   7155
      Begin VB.CommandButton btnLimpar 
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
         Left            =   6660
         Picture         =   "FrmRelFormPedCot.frx":2AFA
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   1260
         Width           =   315
      End
      Begin VB.TextBox edtPedido 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1350
         TabIndex        =   1
         Top             =   240
         Width           =   855
      End
      Begin VB.TextBox edtData 
         BackColor       =   &H00E0E0E0&
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1350
         TabIndex        =   2
         Top             =   840
         Width           =   1245
      End
      Begin VB.TextBox edtComprador 
         BackColor       =   &H00E0E0E0&
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   2700
         TabIndex        =   3
         Top             =   840
         Width           =   4305
      End
      Begin MSDataListLib.DataCombo cboFornecedor 
         Bindings        =   "FrmRelFormPedCot.frx":2BFC
         Height          =   315
         Left            =   1350
         TabIndex        =   4
         Top             =   1260
         Width           =   5310
         _ExtentX        =   9366
         _ExtentY        =   556
         _Version        =   393216
         Style           =   2
         ListField       =   "focl_tx_fantasia"
         BoundColumn     =   "focl_cd_forncli"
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
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Nr. do Pedido:"
         Height          =   195
         Left            =   180
         TabIndex        =   20
         Top             =   330
         Width           =   1095
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Fornecedor:"
         Height          =   195
         Left            =   180
         TabIndex        =   19
         Top             =   1380
         Width           =   1095
      End
      Begin VB.Label Label3 
         Caption         =   "Data do Pedido:"
         Height          =   195
         Left            =   1350
         TabIndex        =   18
         Top             =   600
         Width           =   1185
      End
      Begin VB.Label Label4 
         Caption         =   "Comprador:"
         Height          =   195
         Left            =   2700
         TabIndex        =   17
         Top             =   600
         Width           =   1185
      End
   End
   Begin MSAdodcLib.Adodc DatFornecedor 
      Height          =   330
      Left            =   75
      Top             =   3495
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
   Begin VB.Frame Frame1 
      Caption         =   " Cotação de Preços: "
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1515
      Left            =   75
      TabIndex        =   6
      Top             =   1875
      Width           =   7125
      Begin VB.TextBox edtLocal 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1620
         TabIndex        =   10
         Top             =   1080
         Width           =   5235
      End
      Begin VB.TextBox edtModalidade 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1395
         TabIndex        =   7
         Text            =   "COTAÇÃO DE PREÇOS"
         Top             =   285
         Width           =   5475
      End
      Begin MSComCtl2.DTPicker dtpDevolucao 
         Height          =   315
         Left            =   2460
         TabIndex        =   8
         Top             =   690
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
         Format          =   60162049
         CurrentDate     =   37474
      End
      Begin MSComCtl2.DTPicker dtpHorario 
         Height          =   315
         Left            =   5325
         TabIndex        =   9
         Top             =   690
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
         Format          =   60162050
         CurrentDate     =   37474
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Local da Abertura:"
         Height          =   195
         Left            =   180
         TabIndex        =   16
         Top             =   1170
         Width           =   1335
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Horário:"
         Height          =   195
         Left            =   4680
         TabIndex        =   15
         Top             =   765
         Width           =   585
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Data de Devolução / Abertura:"
         Height          =   195
         Left            =   180
         TabIndex        =   14
         Top             =   765
         Width           =   2220
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Modalidade:"
         Height          =   195
         Left            =   420
         TabIndex        =   13
         Top             =   390
         Width           =   870
      End
   End
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   5940
      TabIndex        =   12
      Top             =   3555
      Width           =   1215
   End
   Begin VB.CommandButton cmdImprimir 
      Caption         =   "Imprimir..."
      Height          =   375
      Left            =   4560
      TabIndex        =   11
      Top             =   3555
      Width           =   1215
   End
End
Attribute VB_Name = "FrmRelFormPedCot"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btnLimpar_Click()
  cboFornecedor.Text = ""
End Sub

Private Sub CmdCancelar_Click()
  edtPedido.Text = ""
  Unload Me
End Sub

Private Sub cmdImprimir_Click()
  XGT_SELECAO = ""
  XGT_CONJUNCAO = ""
  
  'Verificações
  If edtPedido.Text = "" Then
    MsgBox "Você deve definir um pedido", vbCritical, "Erro"
    edtPedido.SetFocus
    Exit Sub
  End If
  
  'Pedido
  XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "pedi_cd_pedido = " & edtPedido.Text
  XGT_CONJUNCAO = " AND "
  
  'Fornecedor
  If cboFornecedor.Text <> "" Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "focl_cd_forncli = " & cboFornecedor.BoundText
    XGT_CONJUNCAO = " AND "
  End If
  
  'Prepara o recordset do relatorio
  Set XGO_RSCABECALHO = Conexao.Execute("SELECT * FROM Empresas")
  Set XGO_RSRELATORIO = Conexao.Execute("SELECT * FROM ConsCOMFrmPedidoCotacao WHERE " & XGT_SELECAO)
  If XGO_RSRELATORIO.EOF Then
    MsgBox "Não existem registros a serem impressos", vbInformation, "Relatório sem dados"
    Exit Sub
  End If
  
  'Abre o relatório
  Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path & "\Relatorios\FrmPedidoCotacao.rpt")
  
  'Passa o recordset para o relatorio
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
  
  'Ativa o relatório
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("Codigo").Text = PCodEmpresa
    .GetItemByName("FModalidade").Text = Chr(34) & edtModalidade.Text & Chr(34)
    .GetItemByName("FDtDevolucao").Text = Chr(34) & Format(dtpDevolucao, "dd/mm/yy") & Chr(34)
    .GetItemByName("FHorario").Text = Chr(34) & Format(dtpHorario, "hh:mm") & Chr(34)
    .GetItemByName("FLocal").Text = Chr(34) & edtLocal.Text & Chr(34)
    .GetItemByName("FCidade").Text = Chr(34) & XGO_RSCABECALHO("empr_tx_cidade").Value & Chr(34)
  End With
  FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
  FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
End Sub

Sub edtPedido_LostFocus()
  Dim rsPedido As ADODB.Recordset
  Dim XLT_SQL As String
  
  If edtPedido.Text = "" Then
    edtData.Text = ""
    edtComprador.Text = ""
    Exit Sub
  End If
  If IsNumeric(edtPedido.Text) Then
    XLT_SQL = "SELECT pedi_cd_pedido, pedi_dt_elaboracao, func_tx_nome " & _
      "FROM Pedidos " & _
      "  INNER JOIN Funcionarios " & _
      "  ON (Funcionarios.func_cd_operador = Pedidos.func_cd_comprador) " & _
      "WHERE pedi_cd_pedido = " & edtPedido.Text & _
      " AND ((Pedidos.pedi_tx_Status = 'S04') OR (Pedidos.pedi_tx_Status = 'S05'))"
    SubQOpenRecordset rsPedido, XLT_SQL, Estatico
    If Not rsPedido.EOF Then
      edtData.Text = Format(rsPedido("pedi_dt_elaboracao").Value, "dd/mm/yy")
      edtComprador.Text = rsPedido("func_tx_nome").Value
      XLT_SQL = "SELECT FornecedoresPedidos.focl_cd_forncli, focl_tx_fantasia " & _
        "FROM FornecedoresPedidos " & _
        "  INNER JOIN FornClientes " & _
        "  ON (FornClientes.focl_cd_forncli = FornecedoresPedidos.focl_cd_forncli) " & _
        "WHERE pedi_cd_pedido = " & rsPedido("pedi_cd_pedido").Value & "ORDER BY focl_tx_fantasia"
      subConectarControleDadosNV DatFornecedor, XLT_SQL, Estatico
    Else
      MsgBox "Não existe pedido com este número ou já foram emitidas cartas de cotação para este pedido.", _
        vbCritical, "Pedido inválido"
      edtPedido.Text = ""
      edtPedido.SetFocus
      Exit Sub
    End If
  Else
    MsgBox "O número digitado não é válido", vbCritical, "Erro"
    edtPedido.SetFocus
    Exit Sub
  End If
End Sub

Private Sub Form_Load()
  Set Formulario = Me
  Call subCentralizaFormulario(Formulario)
  
  dtpDevolucao.Value = Now
End Sub



VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form FrmRelSavingFornecedores 
   Caption         =   "Indicador Saving de Fornecedores"
   ClientHeight    =   1710
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   4605
   LinkTopic       =   "Form1"
   ScaleHeight     =   1710
   ScaleWidth      =   4605
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtMeta 
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "0,0"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   1046
         SubFormatType   =   1
      EndProperty
      Height          =   315
      Left            =   960
      LinkItem        =   "txtMeta"
      TabIndex        =   2
      Top             =   720
      Width           =   1095
   End
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   3360
      TabIndex        =   4
      Top             =   1200
      Width           =   1095
   End
   Begin VB.CommandButton cmdImprimir 
      Caption         =   "Imprimir"
      Height          =   375
      Left            =   2160
      TabIndex        =   3
      Top             =   1200
      Width           =   1095
   End
   Begin MSComCtl2.DTPicker dtpMes 
      BeginProperty DataFormat 
         Type            =   0
         Format          =   "mmm-yy"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   1046
         SubFormatType   =   0
      EndProperty
      Height          =   375
      Left            =   960
      TabIndex        =   1
      Top             =   240
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   661
      _Version        =   393216
      CustomFormat    =   "MM/yyyy"
      Format          =   127533059
      CurrentDate     =   43326
   End
   Begin VB.Label lblMeta 
      Caption         =   "Meta (%)"
      Height          =   255
      Left            =   120
      TabIndex        =   5
      Top             =   720
      Width           =   615
   End
   Begin VB.Label lblMes 
      Caption         =   "Mês"
      Height          =   255
      Left            =   120
      TabIndex        =   0
      Top             =   360
      Width           =   375
   End
End
Attribute VB_Name = "FrmRelSavingFornecedores"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdImprimir_Click()
Dim FiltroData As String
        
    If Not IsNumeric(txtMeta.Text) = True Then
        MsgBox "Favor informar apenas números no campo meta.", vbInformation, "ATENÇÃO"
    Exit Sub
    End If
        
    FiltroData = "Período: Geral"
  
    'Período do relatório
    XGT_SELECAO = ""
    
    XGT_SELECAO = XGT_SELECAO & _
        "aufo_dt_Emissao = '" & Format(dtpMes.Value, "mm/dd/yyyy") & "'"
        
     XGT_SELECAO = Replace(XGT_SELECAO, Mid(XGT_SELECAO, 23, 2), "01")
    
        
    If Not IsNull(dtpMes.Value) Then
        FiltroData = "Período: " & Format(dtpMes, "mm/yyyy")
    Else
        MsgBox "Selecione o mês.", vbInformation, "ATENÇÃO"
    End If
    
    'Empresa 1 ou 2
    XGT_SELECAO = XGT_SELECAO & " AND Empresa = " & CStr(PCodEmpresa)

    'Prepara o recordset do relatório
    Set XGO_RSCABECALHO = Conexao.Execute("SELECT * FROM Empresas")
    Set XGO_RSRELATORIO = Conexao.Execute("SELECT * FROM ConsCompSaving WHERE " & XGT_SELECAO & " order by focl_tx_Fantasia ")
    
    If XGO_RSRELATORIO.EOF Then
        MsgBox "Não existem registros a serem impressos.", vbInformation, "ATENÇÃO"
    Exit Sub
    End If
    
    'Abre o relatório
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path & "\Relatorios\RelSavingFornecedores.rpt")
  
    'Passa o recordset para o relatório
    XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
    XGR_RELATORIO.ParameterFields.GetItemByName("Meta").AddCurrentValue (CDbl(txtMeta.Text))
        
    'Ativa o relatório
    With XGR_RELATORIO.FormulaFields
    .GetItemByName("Codigo").Text = PCodEmpresa
    .GetItemByName("FiltroData").Text = Chr(34) & FiltroData & Chr(34)

    End With
    FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
    
End Sub

Private Sub CmdCancelar_Click()
    Unload Me
End Sub

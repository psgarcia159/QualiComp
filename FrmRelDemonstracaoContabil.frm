VERSION 5.00
Begin VB.Form FrmRelDemonstracaoContabil 
   Caption         =   "Demonstração Contábil"
   ClientHeight    =   1920
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5670
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1920
   ScaleWidth      =   5670
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "&Confirmar"
      Height          =   345
      Left            =   3360
      TabIndex        =   2
      Top             =   1440
      Width           =   1020
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "&Cancelar"
      Height          =   345
      Left            =   4500
      TabIndex        =   1
      Top             =   1440
      Width           =   1020
   End
   Begin VB.Frame Frame1 
      Height          =   1215
      Left            =   120
      TabIndex        =   0
      Top             =   60
      Width           =   5400
      Begin VB.Frame Frame2 
         Caption         =   "Plano de Contas"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   750
         Left            =   200
         TabIndex        =   3
         Top             =   200
         Width           =   5000
         Begin VB.OptionButton optPlanoNormal 
            Caption         =   "Normal"
            Height          =   375
            Left            =   1000
            TabIndex        =   5
            Top             =   240
            Value           =   -1  'True
            Width           =   975
         End
         Begin VB.OptionButton optPlanoSegmentado 
            Caption         =   "Segmentado"
            Height          =   375
            Left            =   2800
            TabIndex        =   4
            Top             =   240
            Width           =   1425
         End
      End
   End
End
Attribute VB_Name = "FrmRelDemonstracaoContabil"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub CmdCancelar_Click()
    Unload Me
End Sub

Private Sub CmdImprimir_Click()
    
    Dim XLO_COMANDO As New ADODB.Command
    Dim XLI_CODIGODEMONSTRACAO As Integer
    Dim XLB_TIPOCONTA As Boolean
    Dim XLB_SALDOENCERRAMENTO As Boolean
    Dim XLT_DESCRICAO As String
    Dim XLT_ANO As Integer
    
    Screen.MousePointer = vbHourglass
    
    With XLO_COMANDO
      .CommandTimeout = 0
      .CommandText = "sp_DemonstracoesContabeis"
      .CommandType = adCmdStoredProc
      Set XLO_COMANDO.ActiveConnection = ConexaoRelatorio
      'Cria automaticamente todos os parâmetros dentro do objeto Comando
      .Parameters.Refresh
    End With
    
    XLI_CODIGODEMONSTRACAO = TelaDREAlternativos.Adodc1.Recordset.Fields("dre_cd_dre")
    XLT_DESCRICAO = TelaDREAlternativos.Adodc1.Recordset.Fields("dre_tx_descricao")
    XLT_ANO = TelaDREAlternativos.Adodc1.Recordset.Fields("dre_vl_ano")
    
    If optPlanoNormal.Value Then
        XLB_TIPOCONTA = False
    Else
        XLB_TIPOCONTA = True
    End If
    
    If XLT_DESCRICAO = "DRE" Then
        XLB_SALDOENCERRAMENTO = True
    Else
        XLB_SALDOENCERRAMENTO = False
    End If
    
    'FILTRO DO PERÍODO
    XLO_COMANDO.Parameters(1).Value = PCodEmpresa
    XLO_COMANDO.Parameters(2).Value = XLI_CODIGODEMONSTRACAO
    XLO_COMANDO.Parameters(3).Value = XLB_TIPOCONTA
    XLO_COMANDO.Parameters(4).Value = XLB_SALDOENCERRAMENTO
    
    'Abre o recordset
    Set XGO_RSRELATORIO = XLO_COMANDO.Execute
    If XGO_RSRELATORIO.EOF Then
      MsgBox "Não existem lançamentos para o período escolhido", vbInformation, "Relatório sem dados"
      Me.MousePointer = vbDefault
      Exit Sub
    End If
    
    Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas WHERE empr_cd_empresa = " + CStr(PCodEmpresa))
    
    'Carrega o relatório
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelDemonstracaoContabil.rpt")
    
    'Passa o recordset para o relatório
    XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
    
    'Ativa os Relatórios
     With XGR_RELATORIO.FormulaFields
       .GetItemByName("CodEmpresa").Text = PCodEmpresa
       .GetItemByName("Descricao").Text = Chr(34) & XLT_DESCRICAO & Chr(34)
       .GetItemByName("Ano").Text = Chr(34) & XLT_ANO & Chr(34)
     End With
    
    FrmVisRelatorios.Caption = "Demonstração Contábil"
    
    With FrmVisRelatorios
      .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
      .SubVerRelatorio XGR_RELATORIO, ""
    End With
    
    Screen.MousePointer = vbDefault
      
End Sub

Private Sub Form_Load()

    If PCliente = "APAE" Then
        optPlanoSegmentado.Enabled = True
    Else
        optPlanoSegmentado.Enabled = False
    End If
    
End Sub

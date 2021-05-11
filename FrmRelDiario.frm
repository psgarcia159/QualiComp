VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelDiario 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Diario Geral"
   ClientHeight    =   6255
   ClientLeft      =   1740
   ClientTop       =   2760
   ClientWidth     =   6840
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmRelDiario.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6255
   ScaleWidth      =   6840
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame fraEmpresa 
      Caption         =   "Empresas"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1695
      Left            =   120
      TabIndex        =   23
      Top             =   1580
      Width           =   6615
      Begin VB.ListBox lsbEmpresas 
         Height          =   960
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   25
         Top             =   550
         Width           =   6375
      End
      Begin VB.CheckBox ChkSelecionarEmpresas 
         Caption         =   "Selecionar todas"
         Height          =   255
         Left            =   160
         TabIndex        =   24
         Top             =   240
         Width           =   2415
      End
   End
   Begin VB.Frame FraTipoPlano 
      Caption         =   "Tipo de Plano de Contas"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   120
      TabIndex        =   20
      Top             =   880
      Width           =   6615
      Begin VB.OptionButton optPlanoNormal 
         Caption         =   "Plano Normal"
         Height          =   255
         Left            =   480
         TabIndex        =   22
         Top             =   240
         Value           =   -1  'True
         Width           =   1575
      End
      Begin VB.OptionButton optPlanoSegmentado 
         Caption         =   "Plano Segmentado"
         Height          =   255
         Left            =   3840
         TabIndex        =   21
         Top             =   240
         Width           =   1695
      End
   End
   Begin VB.TextBox TxtNumDiario 
      Enabled         =   0   'False
      Height          =   285
      Left            =   4080
      TabIndex        =   18
      Top             =   3720
      Width           =   1995
   End
   Begin VB.Frame FraLivro 
      BackColor       =   &H00D8E9EC&
      Caption         =   "Paginação especial"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   840
      Left            =   360
      TabIndex        =   14
      Top             =   4440
      Width           =   2415
      Begin VB.TextBox TxtNumPagina 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1680
         TabIndex        =   16
         Top             =   360
         Width           =   555
      End
      Begin VB.Label LblNumPagina 
         BackColor       =   &H00D8E9EC&
         Caption         =   "Nº da 1ª página:"
         Enabled         =   0   'False
         Height          =   240
         Left            =   240
         TabIndex        =   15
         Top             =   360
         Width           =   1230
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00D8E9EC&
      Caption         =   "Modo Impressão"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   840
      Left            =   2880
      TabIndex        =   11
      Top             =   4440
      Width           =   3615
      Begin VB.OptionButton optRetrato 
         BackColor       =   &H00D8E9EC&
         Caption         =   "Retrato"
         Height          =   255
         Left            =   120
         TabIndex        =   13
         Top             =   360
         Value           =   -1  'True
         Width           =   975
      End
      Begin VB.OptionButton optPaisagem 
         BackColor       =   &H00D8E9EC&
         Caption         =   "Paisagem"
         Height          =   255
         Left            =   1680
         TabIndex        =   12
         Top             =   360
         Width           =   975
      End
      Begin VB.Image Image1 
         Height          =   375
         Left            =   2760
         Picture         =   "FrmRelDiario.frx":2AFA
         Top             =   280
         Width           =   480
      End
      Begin VB.Image Image2 
         Height          =   480
         Left            =   1200
         Picture         =   "FrmRelDiario.frx":2EC2
         Top             =   240
         Width           =   390
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   " Formato do Relatório: "
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2235
      Left            =   120
      TabIndex        =   7
      Top             =   3360
      Width           =   6615
      Begin VB.CheckBox ChkApresentaCNPJ 
         Caption         =   "Apresenta CNPJ"
         Enabled         =   0   'False
         Height          =   255
         Left            =   3000
         TabIndex        =   17
         Top             =   600
         Width           =   2175
      End
      Begin Threed.SSPanel PanPaginaInicial 
         Height          =   1140
         Left            =   120
         TabIndex        =   10
         Top             =   960
         Width           =   6375
         _Version        =   65536
         _ExtentX        =   11245
         _ExtentY        =   2011
         _StockProps     =   15
         BackColor       =   14215660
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
      Begin VB.OptionButton optLivro 
         Caption         =   "Livro"
         Height          =   300
         Left            =   1860
         TabIndex        =   9
         Top             =   390
         Width           =   840
      End
      Begin VB.OptionButton optNormal 
         Caption         =   "Normal"
         Height          =   300
         Left            =   495
         TabIndex        =   8
         Top             =   390
         Value           =   -1  'True
         Width           =   930
      End
      Begin VB.Label LblNumDiario 
         BackColor       =   &H00D8E9EC&
         Caption         =   "Nº do Diário:"
         Enabled         =   0   'False
         Height          =   240
         Left            =   3000
         TabIndex        =   19
         Top             =   240
         Width           =   975
      End
   End
   Begin VB.Frame fraPeriodoIF 
      Caption         =   "Periodo"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   825
      Left            =   120
      TabIndex        =   2
      Top             =   0
      Width           =   6615
      Begin MSComCtl2.DTPicker dtpInicio 
         Height          =   315
         Left            =   840
         TabIndex        =   3
         Top             =   300
         Width           =   1500
         _ExtentX        =   2646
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
         CustomFormat    =   "MM/yyyy"
         DateIsNull      =   -1  'True
         Format          =   102891521
         CurrentDate     =   37460
      End
      Begin MSComCtl2.DTPicker dtpFim 
         Height          =   315
         Left            =   3300
         TabIndex        =   4
         Top             =   300
         Width           =   1500
         _ExtentX        =   2646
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
         CustomFormat    =   "MM/yyyy"
         DateIsNull      =   -1  'True
         Format          =   102891521
         CurrentDate     =   37460
      End
      Begin VB.Label LblMA 
         Alignment       =   1  'Right Justify
         Caption         =   "Inicio:"
         Height          =   195
         Left            =   180
         TabIndex        =   6
         Top             =   360
         Width           =   555
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Fim:"
         Height          =   195
         Left            =   2760
         TabIndex        =   5
         Top             =   360
         Width           =   435
      End
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "&Cancelar"
      Height          =   380
      Left            =   5620
      TabIndex        =   1
      Top             =   5760
      Width           =   1110
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "&Imprimir"
      Height          =   380
      Left            =   4410
      TabIndex        =   0
      Top             =   5760
      Width           =   1110
   End
End
Attribute VB_Name = "FrmRelDiario"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim XLT_FILTROEMPRESA As String

Private Sub CmdCancelar_Click()
  Unload Me
End Sub

Private Sub CmdImprimir_Click()
  Dim XLT_FILTROPERIODO As String
  Dim XLT_APRESENTACNPJ As String
  Dim XLT_EMPRESASSELECIONADAS As String

  Me.MousePointer = vbHourglass
  
  XGT_SELECAO = ""
  XGT_CONJUNCAO = ""

  'PanDadosAdicionais.Visible = False

  'FILTRO DO PERÍODO
  If (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "lanc_dt_data >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & _
      " AND lanc_dt_data <= " & FunNuloData(dtpFim.Value, NomeSgbd)
    XLT_FILTROPERIODO = "De " & dtpInicio.Value & " até " & dtpFim.Value
    XGT_CONJUNCAO = " AND "
  ElseIf (Not IsNull(dtpInicio.Value)) And (IsNull(dtpFim.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "lanc_dt_data >= " & FunNuloData(dtpInicio.Value, NomeSgbd)
    XLT_FILTROPERIODO = "A partir de " & dtpInicio.Value
    XGT_CONJUNCAO = " AND "
  ElseIf (IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      " lanc_dt_data <= " & FunNuloData(dtpFim.Value, NomeSgbd)
    XLT_FILTROPERIODO = "Até " & dtpFim.Value
    XGT_CONJUNCAO = " AND "
  Else
    XLT_FILTROPERIODO = "Geral"
  End If
  
  '----------Alteração: 02/09/2016 - Filipe Roger----------
  XLT_EMPRESASSELECIONADAS = BuscaEmpresasSelecionadas
  'SELEÇÃO DA EMPRESA
  XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "empr_cd_empresa IN(" & XLT_EMPRESASSELECIONADAS & ")"
  '--------------------------------------------------------
  'Abre o recordset
  
  If optPlanoNormal.Value = True Then
    Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsCONRelDiarioGeral WHERE " & XGT_SELECAO & " ORDER BY lanc_nr_Lote, lanc_cd_Lanc")
  Else
    Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsCONRelDiarioGeralSegmentado WHERE " & XGT_SELECAO & " ORDER BY lanc_nr_Lote, lanc_cd_Lanc")
  End If
  
  Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas WHERE empr_cd_empresa = " & PCodEmpresa)
  
  'Verifica se o recordset possui registros
  If XGO_RSRELATORIO.EOF Then
    MsgBox "Não existem lançamentos cadastrados para o período escolhido", vbInformation
    Me.MousePointer = vbDefault
    Exit Sub
  End If
  
  'Carrega o relatório
  If optNormal.Value Then
    If optRetrato.Value Then
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelDiarioGeralRetrato.rpt")
    Else
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelDiarioGeralPaisagem.rpt")
    End If
  Else
    If optRetrato.Value Then
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelDiarioGeralLivroRetrato.rpt")
    Else
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelDiarioGeralLivroPaisagem.rpt")
    End If
  End If
  
  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
  XGR_RELATORIO.Database.SetDataSource XGO_RSCABECALHO, 3, 2
  
  If ChkApresentaCNPJ = 1 Then
    XLT_APRESENTACNPJ = "S"
  Else
    XLT_APRESENTACNPJ = "N"
  End If
  
  'Ativa os Relatórios
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("CodEmpresa").Text = PCodEmpresa
    .GetItemByName("FiltroPeriodo").Text = Chr(34) & XLT_FILTROPERIODO & Chr(34)
    '----------Alteração: 02/09/2016 - Filipe Roger----------
    .GetItemByName("FiltroEmpresa").Text = Chr(34) & "Empresas: " & XLT_FILTROEMPRESA & Chr(34)
    '--------------------------------------------------------
    If optLivro.Value Then
'        .GetItemByName("NomeTitular").Text = Chr(34) & TxtNomeTitular.Text & Chr(34)
'        .GetItemByName("CPFTitular").Text = Chr(34) & MskCPF.Text & Chr(34)
'        .GetItemByName("CargoTitular").Text = Chr(34) & TxtCargo.Text & Chr(34)
'        .GetItemByName("NomeContador").Text = Chr(34) & TxtContador.Text & Chr(34)
'        .GetItemByName("CRCContador").Text = Chr(34) & TxtCRC.Text & Chr(34)
'        .GetItemByName("CEB_NIRC").Text = Chr(34) & TxtCeb.Text & Chr(34)
'        .GetItemByName("NumDiario").Text = Chr(34) & TxtNumLivro.Text & Chr(34)
'        .GetItemByName("JuntaComercial").Text = Chr(34) & Format(DtpJComercial.Value, "dd/MM/yy") & Chr(34)
'        .GetItemByName("DtImpressao").Text = Chr(34) & Str(Day(DtpDtImpressao.Value)) + " de " + MonthName(Month(DtpDtImpressao.Value)) + " de " + Str(Year(DtpDtImpressao.Value)) & Chr(34)
'        .GetItemByName("PaginasAcrescimo").Text = Chr(34) & TxtlPagAcrecimo.Text & Chr(34)
        .GetItemByName("NumPagina1").Text = Chr(34) & TxtNumPagina.Text & Chr(34)
        .GetItemByName("NumDiario").Text = Chr(34) & TxtNumDiario.Text & Chr(34)
        .GetItemByName("ApresentaCNPJ").Text = Chr(34) & XLT_APRESENTACNPJ & Chr(34)
    End If
  End With
  With FrmVisRelatorios
    .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    .SubVerRelatorio XGR_RELATORIO, ""
  End With

  Me.MousePointer = vbDefault
End Sub

Private Sub CmdSair_Click()
    'PanDadosAdicionais.Visible = False
    'CmdDadosCompl.Enabled = True
End Sub

Private Sub CmdDadosCompl_Click()
    'PanDadosAdicionais.Visible = True
End Sub

Private Sub Form_Load()
  Set Formulario = Me
  dtpInicio.Value = XGD_MESATUAL
  dtpFim.Value = DateAdd("d", -1, DateAdd("m", 1, XGD_MESATUAL))
  
  '----------Alteração: 02/09/2016 - Filipe Roger----------
   CarregaListaEmpresas
  '--------------------------------------------------------
End Sub

Private Sub optLivro_Click()
    LblNumPagina.Enabled = True
    TxtNumPagina.Enabled = True
    LblNumDiario.Enabled = True
    TxtNumDiario.Enabled = True
    ChkApresentaCNPJ.Enabled = True
    'PanDadosAdicionais.Visible = True
    'DtpDtImpressao.Value = dtpFim.Value
    'DtpJComercial.Value = dtpFim.Value
End Sub

Private Sub optNormal_Click()
    LblNumPagina.Enabled = False
    TxtNumPagina.Enabled = False
    TxtNumPagina.Text = ""
    LblNumDiario.Enabled = False
    TxtNumDiario.Enabled = False
    TxtNumDiario.Text = ""
    ChkApresentaCNPJ.Enabled = False
End Sub

Private Sub Text1_Change()

End Sub

Private Sub CarregaListaEmpresas()
    Dim XLO_EMPRESA As ADODB.Recordset
    Dim XLT_SQL As String
    Dim XLI_INDICEEMPRESAATUAL As Integer
    Dim XLI_I As Integer

    XLT_SQL = "SELECT Empresas.empr_cd_Empresa, empr_tx_Fantasia, empr_tx_RazaoSocial, empr_tx_CGC " & _
               "FROM Empresas INNER JOIN FuncionarioEmpresa ON FuncionarioEmpresa.empr_cd_empresa = Empresas.empr_cd_empresa " & _
               "WHERE FuncionarioEmpresa.func_cd_operador = " & func_cd_operador & " " & _
               "ORDER BY empr_tx_Fantasia "

    SubQOpenRecordset XLO_EMPRESA, XLT_SQL, Estatico

    If Not XLO_EMPRESA.EOF Then
       XLI_INDICEEMPRESAATUAL = 0
        XLO_EMPRESA.MoveFirst
        While Not XLO_EMPRESA.EOF

          'Adiciona a empresa à lista
          lsbEmpresas.AddItem (XLO_EMPRESA.Fields("empr_cd_Empresa").Value & " - " & XLO_EMPRESA.Fields("empr_tx_Fantasia").Value & " (" & XLO_EMPRESA.Fields("empr_tx_CGC").Value & ")")

          'Guarda o indice da empresa atual que foi adiciona na lista
          If XLO_EMPRESA.Fields("empr_cd_Empresa").Value = PCodEmpresa Then
              XLI_INDICEEMPRESAATUAL = XLI_I
          End If

          XLI_I = XLI_I + 1
          XLO_EMPRESA.MoveNext

        Wend

        'Seleciona a empresa atual na lista
        lsbEmpresas.Selected(XLI_INDICEEMPRESAATUAL) = True

    End If

  XLO_EMPRESA.Close
  Set XLO_EMPRESA = Nothing

End Sub

Public Function BuscaEmpresasSelecionadas() As String
    Dim XLT_CODEMPRESAS As String
    Dim XLI_I As Integer

    XLT_CODEMPRESAS = ""
    XLT_FILTROEMPRESA = ""

    For XLI_I = 0 To lsbEmpresas.ListCount - 1
        If lsbEmpresas.Selected(XLI_I) Then
              XLT_CODEMPRESAS = XLT_CODEMPRESAS & RTrim(LTrim(Split(lsbEmpresas.List(XLI_I), "-")(0))) & ", "
              XLT_FILTROEMPRESA = XLT_FILTROEMPRESA & RTrim(Split(lsbEmpresas.List(XLI_I), "(")(0)) & ", "
        End If

    Next XLI_I

    If XLT_CODEMPRESAS = "" Then
        XLT_CODEMPRESAS = "0"
    Else
        XLT_CODEMPRESAS = Mid(XLT_CODEMPRESAS, 1, Len(XLT_CODEMPRESAS) - 2)
        XLT_FILTROEMPRESA = Mid(XLT_FILTROEMPRESA, 1, Len(XLT_FILTROEMPRESA) - 2)
    End If

    BuscaEmpresasSelecionadas = XLT_CODEMPRESAS

End Function

Private Sub ChkSelecionarEmpresas_Click()

    Dim XLI_I As Integer
    For XLI_I = 0 To lsbEmpresas.ListCount - 1
        lsbEmpresas.Selected(XLI_I) = ChkSelecionarEmpresas.Value
    Next XLI_I

    If ChkSelecionarEmpresas.Value = 1 Then
        ChkSelecionarEmpresas.Caption = "Remover seleção"
    Else
        ChkSelecionarEmpresas.Caption = "Selecionar todas"
    End If
End Sub

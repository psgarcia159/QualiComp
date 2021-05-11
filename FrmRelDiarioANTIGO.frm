VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelDiario 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Diario Geral"
   ClientHeight    =   2790
   ClientLeft      =   1740
   ClientTop       =   2760
   ClientWidth     =   5325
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
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2790
   ScaleWidth      =   5325
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton CmdDadosCompl 
      Caption         =   "Dados Complementares"
      Enabled         =   0   'False
      Height          =   315
      Left            =   1035
      TabIndex        =   30
      Top             =   2445
      Width           =   1875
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
      Height          =   795
      Left            =   60
      TabIndex        =   7
      Top             =   1215
      Width           =   5175
      Begin VB.OptionButton optLivro 
         Caption         =   "Livro"
         Height          =   255
         Left            =   3165
         TabIndex        =   9
         Top             =   330
         Width           =   1695
      End
      Begin VB.OptionButton optNormal 
         Caption         =   "Normal"
         Height          =   255
         Left            =   990
         TabIndex        =   8
         Top             =   330
         Value           =   -1  'True
         Width           =   1695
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
      Left            =   60
      TabIndex        =   2
      Top             =   180
      Width           =   5175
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
         Format          =   20709377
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
         Format          =   20709377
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
      Height          =   315
      Left            =   4140
      TabIndex        =   1
      Top             =   2445
      Width           =   1110
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "&Imprimir"
      Height          =   315
      Left            =   2970
      TabIndex        =   0
      Top             =   2445
      Width           =   1110
   End
   Begin Threed.SSPanel PanDadosAdicionais 
      Height          =   2355
      Left            =   60
      TabIndex        =   10
      Top             =   30
      Visible         =   0   'False
      Width           =   5205
      _Version        =   65536
      _ExtentX        =   9181
      _ExtentY        =   4154
      _StockProps     =   15
      Caption         =   " Dados Complementares"
      ForeColor       =   8388608
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   0
      Begin VB.TextBox TxtlPagAcrecimo 
         Height          =   300
         Left            =   3555
         MaxLength       =   3
         TabIndex        =   19
         Top             =   1620
         Width           =   510
      End
      Begin MSMask.MaskEdBox MskCPF 
         Height          =   300
         Left            =   840
         TabIndex        =   13
         Top             =   615
         Width           =   1680
         _ExtentX        =   2963
         _ExtentY        =   529
         _Version        =   393216
         PromptChar      =   "_"
      End
      Begin VB.TextBox TxtNumLivro 
         Height          =   300
         Left            =   840
         MaxLength       =   100
         TabIndex        =   18
         Top             =   1635
         Width           =   585
      End
      Begin VB.TextBox TxtCeb 
         Height          =   300
         Left            =   3555
         MaxLength       =   100
         TabIndex        =   17
         Top             =   1290
         Width           =   1545
      End
      Begin VB.TextBox TxtCRC 
         Height          =   300
         Left            =   840
         MaxLength       =   100
         TabIndex        =   16
         Top             =   1290
         Width           =   1755
      End
      Begin VB.TextBox TxtContador 
         Height          =   300
         Left            =   840
         MaxLength       =   100
         TabIndex        =   15
         Top             =   945
         Width           =   4260
      End
      Begin VB.TextBox TxtCargo 
         Height          =   300
         Left            =   3165
         MaxLength       =   100
         TabIndex        =   14
         Top             =   615
         Width           =   1935
      End
      Begin VB.TextBox TxtNomeTitular 
         Height          =   300
         Left            =   840
         MaxLength       =   100
         TabIndex        =   12
         Top             =   270
         Width           =   4260
      End
      Begin Threed.SSCommand CmdSair 
         Height          =   330
         Left            =   4755
         TabIndex        =   22
         Top             =   1980
         Width           =   345
         _Version        =   65536
         _ExtentX        =   609
         _ExtentY        =   582
         _StockProps     =   78
         MouseIcon       =   "FrmRelDiario.frx":2AFA
         Picture         =   "FrmRelDiario.frx":2F4C
      End
      Begin MSComCtl2.DTPicker DtpJComercial 
         Height          =   315
         Left            =   1095
         TabIndex        =   20
         Top             =   1980
         Width           =   1305
         _ExtentX        =   2302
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
         CustomFormat    =   "MM/yyyy"
         Format          =   20709377
         CurrentDate     =   38168.6137615741
      End
      Begin MSComCtl2.DTPicker DtpDtImpressao 
         Height          =   315
         Left            =   3105
         TabIndex        =   21
         Top             =   1980
         Width           =   1305
         _ExtentX        =   2302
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
         CustomFormat    =   "MM/yyyy"
         Format          =   20709377
         CurrentDate     =   38168.6137615741
      End
      Begin VB.Label LblPagAcrecimo 
         Alignment       =   1  'Right Justify
         Caption         =   "Páginas em Acréscimo:"
         Height          =   225
         Left            =   1830
         TabIndex        =   32
         Top             =   1665
         Width           =   1695
      End
      Begin VB.Label LblDtImpressao 
         Alignment       =   1  'Right Justify
         Caption         =   "Data:"
         Height          =   210
         Left            =   2325
         TabIndex        =   31
         Top             =   2040
         Width           =   765
      End
      Begin VB.Label LblNumLivro 
         Alignment       =   1  'Right Justify
         Caption         =   "Livro nº:"
         Height          =   225
         Left            =   15
         TabIndex        =   29
         Top             =   1680
         Width           =   780
      End
      Begin VB.Label LblJuntacomercial 
         Alignment       =   1  'Right Justify
         Caption         =   "J. Comercial:"
         Height          =   225
         Left            =   150
         TabIndex        =   28
         Top             =   2025
         Width           =   930
      End
      Begin VB.Label LblCer 
         Alignment       =   1  'Right Justify
         Caption         =   "CEB NIRC:"
         Height          =   225
         Left            =   2685
         TabIndex        =   27
         Top             =   1335
         Width           =   840
      End
      Begin VB.Label LblCRC 
         Alignment       =   1  'Right Justify
         Caption         =   "CRC:"
         Height          =   225
         Left            =   45
         TabIndex        =   26
         Top             =   1335
         Width           =   750
      End
      Begin VB.Label LblContador 
         Alignment       =   1  'Right Justify
         Caption         =   "Contador:"
         Height          =   225
         Left            =   30
         TabIndex        =   25
         Top             =   990
         Width           =   765
      End
      Begin VB.Label LblCargo 
         Alignment       =   1  'Right Justify
         Caption         =   "Cargo:"
         Height          =   225
         Left            =   2475
         TabIndex        =   24
         Top             =   645
         Width           =   660
      End
      Begin VB.Label LblCPF 
         Alignment       =   1  'Right Justify
         Caption         =   "CPF:"
         Height          =   225
         Left            =   225
         TabIndex        =   23
         Top             =   645
         Width           =   570
      End
      Begin VB.Label LblNomeTitular 
         Alignment       =   1  'Right Justify
         Caption         =   "Titular:"
         Height          =   225
         Left            =   165
         TabIndex        =   11
         Top             =   300
         Width           =   630
      End
   End
End
Attribute VB_Name = "FrmRelDiario"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub CmdCancelar_Click()
  Unload Me
End Sub

Private Sub CmdImprimir_Click()
  Dim XLT_FILTROPERIODO As String

  Me.MousePointer = vbHourglass
  
  XGT_SELECAO = ""
  XGT_CONJUNCAO = ""

  PanDadosAdicionais.Visible = False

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
  
  'SELEÇÃO DA EMPRESA
  XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "empr_cd_empresa = " & PCodEmpresa
  
  'Abre o recordset
  Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsCONRelDiarioGeral WHERE " & XGT_SELECAO)
  Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas WHERE empr_cd_empresa = " & PCodEmpresa)
  
  'Verifica se o recordset possui registros
  If XGO_RSRELATORIO.EOF Then
    MsgBox "Não existem lançamentos cadastrados para o período escolhido", vbCritical
    Me.MousePointer = vbDefault
    Exit Sub
  End If
  
  'Carrega o relatório
  If optNormal.Value Then
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelDiarioGeral.rpt")
  Else
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelDiarioGeralLivro.rpt")
  End If
  
  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
  XGR_RELATORIO.Database.SetDataSource XGO_RSCABECALHO, 3, 2
  
  'Ativa os Relatórios
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("CodEmpresa").Text = PCodEmpresa
    .GetItemByName("FiltroPeriodo").Text = Chr(34) & XLT_FILTROPERIODO & Chr(34)
    If optLivro.Value Then
        .GetItemByName("NomeTitular").Text = Chr(34) & TxtNomeTitular.Text & Chr(34)
        .GetItemByName("CPFTitular").Text = Chr(34) & MskCPF.Text & Chr(34)
        .GetItemByName("CargoTitular").Text = Chr(34) & TxtCargo.Text & Chr(34)
        .GetItemByName("NomeContador").Text = Chr(34) & TxtContador.Text & Chr(34)
        .GetItemByName("CRCContador").Text = Chr(34) & TxtCRC.Text & Chr(34)
        .GetItemByName("CEB_NIRC").Text = Chr(34) & TxtCeb.Text & Chr(34)
        .GetItemByName("NumDiario").Text = Chr(34) & TxtNumLivro.Text & Chr(34)
        .GetItemByName("JuntaComercial").Text = Chr(34) & Format(DtpJComercial.Value, "dd/MM/yy") & Chr(34)
        .GetItemByName("DtImpressao").Text = Chr(34) & Str(Day(DtpDtImpressao.Value)) + " de " + MonthName(Month(DtpDtImpressao.Value)) + " de " + Str(Year(DtpDtImpressao.Value)) & Chr(34)
        .GetItemByName("PaginasAcrescimo").Text = Chr(34) & TxtlPagAcrecimo.Text & Chr(34)
    End If
  End With
  With FrmVisRelatorios
    .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    .SubVerRelatorio XGR_RELATORIO, ""
  End With

  Me.MousePointer = vbDefault
End Sub

Private Sub cmdSair_Click()
    PanDadosAdicionais.Visible = False
    CmdDadosCompl.Enabled = True
End Sub

Private Sub CmdDadosCompl_Click()
    PanDadosAdicionais.Visible = True
End Sub

Private Sub Form_Load()
  Set Formulario = Me
  dtpInicio.Value = XGD_MESATUAL
  dtpFim.Value = DateAdd("d", -1, DateAdd("m", 1, XGD_MESATUAL))
End Sub





Private Sub optLivro_Click()
    PanDadosAdicionais.Visible = True
    DtpDtImpressao.Value = dtpFim.Value
    DtpJComercial.Value = dtpFim.Value
End Sub

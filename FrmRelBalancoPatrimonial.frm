VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelBalancoPatrimonial 
   Caption         =   "Balanço Patrimonial"
   ClientHeight    =   1680
   ClientLeft      =   1815
   ClientTop       =   2835
   ClientWidth     =   4800
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   9.75
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   ScaleHeight     =   1680
   ScaleWidth      =   4800
   Begin VB.CommandButton CmdCancelar 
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
      Left            =   3360
      TabIndex        =   6
      Top             =   1200
      Width           =   1215
   End
   Begin VB.CommandButton CmdImprimir 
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
      Left            =   1920
      TabIndex        =   5
      Top             =   1200
      Width           =   1215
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
      Height          =   795
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   4455
      Begin MSComCtl2.DTPicker dtpInicio 
         Height          =   315
         Left            =   720
         TabIndex        =   1
         Top             =   300
         Width           =   1380
         _ExtentX        =   2434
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
         DateIsNull      =   -1  'True
         Format          =   42991617
         CurrentDate     =   37460
      End
      Begin MSComCtl2.DTPicker dtpFim 
         Height          =   315
         Left            =   2820
         TabIndex        =   2
         Top             =   300
         Width           =   1380
         _ExtentX        =   2434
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
         DateIsNull      =   -1  'True
         Format          =   42991617
         CurrentDate     =   37460
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Fim:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   2280
         TabIndex        =   4
         Top             =   360
         Width           =   435
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Inicio:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   180
         TabIndex        =   3
         Top             =   360
         Width           =   495
      End
   End
End
Attribute VB_Name = "FrmRelBalancoPatrimonial"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Sub Form_Activate()
    Set Formulario = FrmRelBalancoPatrimonial
End Sub

Private Sub Form_Load()
    subManutencaoJanelasAtivas "I", "FrmRelBalancoPatrimonial"
    XControle = ""
    Set Formulario = FrmRelBalancoPatrimonial
    
    dtpInicio.Value = "01/01/" & Year(Now)
    dtpFim.Value = "31/12/" & Year(Now)
    
End Sub

Private Sub CmdCancelar_Click()
    Unload Me
End Sub


Private Sub CmdImprimir_Click()
  Dim XLO_COMANDO As New ADODB.Command

  With XLO_COMANDO
    .CommandTimeout = 0
    .CommandText = "pr_sel_balanco"
    .CommandType = adCmdStoredProc
    Set XLO_COMANDO.ActiveConnection = ConexaoRelatorio
    'Cria automaticamente todos os parâmetros dentro do objeto Comando
    .Parameters.Refresh
  End With

  'FILTRO DO PERÍODO
  XLO_COMANDO.Parameters(1).Value = PCodEmpresa
  XLO_COMANDO.Parameters(2).Value = dtpInicio.Value
  XLO_COMANDO.Parameters(3).Value = dtpFim.Value
  
  'Abre o recordset
  Set XGO_RSRELATORIO = XLO_COMANDO.Execute
'  If XGO_RSRELATORIO.EOF Then
'    MsgBox "Não existem lançamentos para o período escolhido", vbInformation, "Relatório sem dados"
'    Me.MousePointer = vbDefault
'    Exit Sub
'  End If
  
  Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas WHERE empr_cd_empresa = " + CStr(PCodEmpresa))
 
  'Carrega o relatório
  Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelBalancoPatrimonial.rpt")

  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO

  XGR_RELATORIO.ParameterFields(1).AddCurrentValue (dtpInicio & "  a  " & dtpFim)
  
  With FrmVisRelatorios
    .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    .SubVerRelatorio XGR_RELATORIO, ""
  End With
  
End Sub

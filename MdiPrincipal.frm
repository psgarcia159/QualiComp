VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{6FBA474E-43AC-11CE-9A0E-00AA0062BB4C}#1.0#0"; "SYSINFO.OCX"
Begin VB.MDIForm MdiPrincipal 
   BackColor       =   &H00C0C0C0&
   Caption         =   "QualiCont"
   ClientHeight    =   4515
   ClientLeft      =   1500
   ClientTop       =   2190
   ClientWidth     =   9480
   Icon            =   "MdiPrincipal.frx":0000
   LinkTopic       =   "MDIForm1"
   NegotiateToolbars=   0   'False
   WindowState     =   2  'Maximized
   Begin ComctlLib.Toolbar BarraFerramentas 
      Align           =   1  'Align Top
      Height          =   420
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   9480
      _ExtentX        =   16722
      _ExtentY        =   741
      ButtonWidth     =   635
      ButtonHeight    =   582
      Appearance      =   1
      ImageList       =   "ListaImagens"
      _Version        =   327682
      BeginProperty Buttons {0713E452-850A-101B-AFC0-4210102A8DA7} 
         NumButtons      =   12
         BeginProperty Button1 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
            Style           =   3
            MixedState      =   -1  'True
         EndProperty
         BeginProperty Button2 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "lancamento"
            Object.ToolTipText     =   "Inserir Lançamento"
            Object.Tag             =   ""
            ImageIndex      =   4
         EndProperty
         BeginProperty Button3 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
            Style           =   3
            MixedState      =   -1  'True
         EndProperty
         BeginProperty Button4 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "gerenciar"
            Object.ToolTipText     =   "Controle de Mêses"
            Object.Tag             =   ""
            ImageIndex      =   3
         EndProperty
         BeginProperty Button5 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "mapa"
            Object.ToolTipText     =   "Mapa de Fechamento"
            Object.Tag             =   ""
            ImageIndex      =   6
         EndProperty
         BeginProperty Button6 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "exercicio"
            Object.ToolTipText     =   "Mudança de Exercício"
            Object.Tag             =   ""
            ImageIndex      =   7
         EndProperty
         BeginProperty Button7 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "impressora"
            Object.ToolTipText     =   "Configurar Impressora"
            Object.Tag             =   ""
            ImageIndex      =   5
         EndProperty
         BeginProperty Button8 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
            Style           =   3
            MixedState      =   -1  'True
         EndProperty
         BeginProperty Button9 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "calculadora"
            Object.ToolTipText     =   "Calculadora"
            Object.Tag             =   ""
            ImageIndex      =   8
         EndProperty
         BeginProperty Button10 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
            Style           =   3
            MixedState      =   -1  'True
         EndProperty
         BeginProperty Button11 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "sobre"
            Object.ToolTipText     =   "Sobre"
            Object.Tag             =   ""
            ImageIndex      =   1
         EndProperty
         BeginProperty Button12 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "sair"
            Object.ToolTipText     =   "Sair"
            Object.Tag             =   "Sair"
            ImageIndex      =   2
         EndProperty
      EndProperty
      Begin VB.PictureBox Picture1 
         BorderStyle     =   0  'None
         Height          =   375
         HelpContextID   =   10
         Left            =   6975
         Picture         =   "MdiPrincipal.frx":1782
         ScaleHeight     =   375
         ScaleWidth      =   1755
         TabIndex        =   3
         Top             =   45
         Width           =   1755
      End
      Begin Threed.SSPanel Label1 
         Height          =   420
         Left            =   8640
         TabIndex        =   4
         Top             =   0
         Width           =   1005
         _Version        =   65536
         _ExtentX        =   1764
         _ExtentY        =   741
         _StockProps     =   15
         Caption         =   "R 1.00"
         BackColor       =   -2147483633
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelOuter      =   0
      End
   End
   Begin ComctlLib.StatusBar BarraStatus 
      Align           =   2  'Align Bottom
      Height          =   300
      Left            =   0
      TabIndex        =   1
      Top             =   4185
      Width           =   9480
      _ExtentX        =   16722
      _ExtentY        =   529
      SimpleText      =   ""
      _Version        =   327682
      BeginProperty Panels {0713E89E-850A-101B-AFC0-4210102A8DA7} 
         NumPanels       =   8
         BeginProperty Panel1 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            AutoSize        =   1
            Object.Width           =   6175
            MinWidth        =   6175
            TextSave        =   ""
            Key             =   ""
            Object.Tag             =   ""
            Object.ToolTipText     =   "Mensagens do Sistema"
         EndProperty
         BeginProperty Panel2 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            AutoSize        =   1
            Object.Width           =   2646
            MinWidth        =   2646
            TextSave        =   ""
            Key             =   ""
            Object.Tag             =   ""
            Object.ToolTipText     =   "Empresa Atual"
         EndProperty
         BeginProperty Panel3 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Alignment       =   1
            AutoSize        =   1
            Object.Width           =   2117
            MinWidth        =   2117
            TextSave        =   ""
            Key             =   ""
            Object.Tag             =   ""
            Object.ToolTipText     =   "Informações sobre o Banco de Dados"
         EndProperty
         BeginProperty Panel4 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Alignment       =   1
            Object.Width           =   2646
            MinWidth        =   2646
            TextSave        =   ""
            Key             =   "mes_atual"
            Object.Tag             =   ""
            Object.ToolTipText     =   "Mês Atual"
         EndProperty
         BeginProperty Panel5 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Style           =   1
            Alignment       =   1
            Enabled         =   0   'False
            Object.Width           =   970
            MinWidth        =   970
            TextSave        =   "CAPS"
            Key             =   ""
            Object.Tag             =   ""
            Object.ToolTipText     =   "Caps Lock"
         EndProperty
         BeginProperty Panel6 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Style           =   2
            Alignment       =   1
            Enabled         =   0   'False
            Object.Width           =   882
            MinWidth        =   882
            TextSave        =   "NUM"
            Key             =   ""
            Object.Tag             =   ""
            Object.ToolTipText     =   "Num Lock"
         EndProperty
         BeginProperty Panel7 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Style           =   3
            Alignment       =   1
            Enabled         =   0   'False
            Object.Width           =   882
            MinWidth        =   882
            TextSave        =   "INS"
            Key             =   ""
            Object.Tag             =   ""
            Object.ToolTipText     =   "Modo Insert"
         EndProperty
         BeginProperty Panel8 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Object.Width           =   3528
            MinWidth        =   3528
            TextSave        =   ""
            Key             =   ""
            Object.Tag             =   ""
            Object.ToolTipText     =   "Usuário Atual"
         EndProperty
      EndProperty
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
   Begin ComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   30
      Left            =   0
      TabIndex        =   0
      Top             =   4485
      Width           =   9480
      _ExtentX        =   16722
      _ExtentY        =   53
      SimpleText      =   ""
      _Version        =   327682
      BeginProperty Panels {0713E89E-850A-101B-AFC0-4210102A8DA7} 
         NumPanels       =   1
         BeginProperty Panel1 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComDlg.CommonDialog CdbImpressora 
      Left            =   150
      Top             =   1950
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin SysInfoLib.SysInfo SysInfo1 
      Left            =   150
      Top             =   630
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
   End
   Begin ComctlLib.ImageList ListaImagens 
      Left            =   180
      Top             =   1320
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   327682
      BeginProperty Images {0713E8C2-850A-101B-AFC0-4210102A8DA7} 
         NumListImages   =   8
         BeginProperty ListImage1 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":1FD9
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":20EB
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":2405
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":271F
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":2A39
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":2B4B
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":309D
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":3CEF
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Menu MnuManut 
      Caption         =   "&Manutenção"
      Begin VB.Menu MnuManLancamentos 
         Caption         =   "&Lançamentos"
      End
      Begin VB.Menu MnuManSep1 
         Caption         =   "-"
      End
      Begin VB.Menu MnuManPlaContas 
         Caption         =   "Plano de C&ontas"
      End
      Begin VB.Menu MnuCodAglutinacao 
         Caption         =   "Códigos de &Aglutinação"
      End
      Begin VB.Menu MnuComposicaoDRE 
         Caption         =   "Demonstrações Contábeis"
      End
      Begin VB.Menu MnuManSep 
         Caption         =   "-"
      End
      Begin VB.Menu MnuManPcr 
         Caption         =   "Centros de &Custo"
      End
      Begin VB.Menu MnuManHistoricos 
         Caption         =   "&Históricos Padrões"
      End
      Begin VB.Menu MnuManSep2 
         Caption         =   "-"
         Visible         =   0   'False
      End
      Begin VB.Menu mniSep 
         Caption         =   "-"
      End
      Begin VB.Menu mniPlanoContasSegmentado 
         Caption         =   "Plano de Contas Segmentado"
      End
      Begin VB.Menu mniLinhaNegocio 
         Caption         =   "&Linha de Negócio"
      End
   End
   Begin VB.Menu MnuRelatorios 
      Caption         =   "&Relatórios"
      Begin VB.Menu MnuRelRazAnalitico 
         Caption         =   "&Razão Analitico"
      End
      Begin VB.Menu MnuRelBalAnalitico 
         Caption         =   "Balancete &Analítico"
      End
      Begin VB.Menu MnuBalanceteAnaliticoPlanoReferencial 
         Caption         =   "Balancete Analítico (Plano Referencial)"
      End
      Begin VB.Menu MnuRelBalExercicio 
         Caption         =   "Balancete do &Exercício"
      End
      Begin VB.Menu MnuRelBalanco 
         Caption         =   "&Balanço"
      End
      Begin VB.Menu MnuRelDiaGeral 
         Caption         =   "&Diário Geral"
      End
      Begin VB.Menu MnuAberturaFechamento 
         Caption         =   "Termo de Abertura/&Fechamento"
      End
      Begin VB.Menu MnuRelConfLanc 
         Caption         =   "&Conferência de Lançamentos"
      End
      Begin VB.Menu MnuRelCCGerencial 
         Caption         =   "Centro de Custos &Gerencial"
      End
      Begin VB.Menu MnuRelPlanoContas 
         Caption         =   "Plano de Contas"
      End
      Begin VB.Menu MnuRelDRE 
         Caption         =   "Demonstração de Resultado do Exercício"
         Visible         =   0   'False
      End
      Begin VB.Menu MnuRelEntrSep1 
         Caption         =   "-"
         Visible         =   0   'False
      End
   End
   Begin VB.Menu MnuControle 
      Caption         =   "&Controle"
      Begin VB.Menu mniSeparador 
         Caption         =   "-"
      End
      Begin VB.Menu MnuConMapFechamento 
         Caption         =   "&Mapa de Fechamento"
      End
      Begin VB.Menu mnuConSepar04 
         Caption         =   "-"
      End
      Begin VB.Menu mnuGerenciarMeses 
         Caption         =   "&Controle de Meses"
      End
      Begin VB.Menu MnuConMudExercicio 
         Caption         =   "Fechamento / Abertura de Exercício"
      End
      Begin VB.Menu mnuConSepar02 
         Caption         =   "-"
      End
      Begin VB.Menu mniSpedContabil 
         Caption         =   "SPED Contábil"
      End
      Begin VB.Menu LineSeparator01 
         Caption         =   "-"
      End
      Begin VB.Menu MnuExpDIRF 
         Caption         =   "Exportação da &DIRF"
      End
      Begin VB.Menu mniSep999 
         Caption         =   "-"
      End
      Begin VB.Menu MnuConPadEmpresa 
         Caption         =   "&Padrões da Empresa"
      End
      Begin VB.Menu MnuAtiva 
         Caption         =   "&Alterar Empresa Ativa"
      End
      Begin VB.Menu MnuConSenhas 
         Caption         =   "&Usuários"
      End
      Begin VB.Menu MnuConLog 
         Caption         =   "&Log"
      End
      Begin VB.Menu mnuConSepar03 
         Caption         =   "-"
      End
      Begin VB.Menu MnuAtualizar 
         Caption         =   "A&tualizar QualiCont"
      End
      Begin VB.Menu Sepz 
         Caption         =   "-"
      End
      Begin VB.Menu MnuConBanco 
         Caption         =   "Configurar &Banco de Dados"
      End
      Begin VB.Menu MnuConImpressora 
         Caption         =   "Configurar &Impressora"
      End
   End
   Begin VB.Menu MnuJanelas 
      Caption         =   "&Janelas"
      WindowList      =   -1  'True
   End
   Begin VB.Menu MnuFinalizar 
      Caption         =   "&Finalizar"
   End
   Begin VB.Menu MnuAjuda 
      Caption         =   "&Ajuda"
      Begin VB.Menu MnuAjuSobre 
         Caption         =   "Sobre QualiCont"
      End
   End
End
Attribute VB_Name = "MdiPrincipal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Declare Function Beep Lib "kernel32" (ByVal dwFreq As Long, ByVal dwDuration As Long) As Long

Option Explicit

Private Sub BalancoPatrimonial_Click()
FrmRelBalancoPatrimonial.Show
End Sub

Private Sub BarraFerramentas_ButtonClick(ByVal Button As ComctlLib.Button)
  Dim XLO_RSMES As ADODB.Recordset
  Select Case Button.Key
  Case "lancamento"
    Set XLO_RSMES = Conexao.Execute( _
      "SELECT * FROM Fechamento WHERE fech_dt_mes = " & FunNuloData(XGD_MESATUAL, NomeSgbd) & _
      " AND empr_cd_empresa = " & PCodEmpresa)
    If XLO_RSMES("fech_tx_status").Value = "F" Then
      MsgBox "O mês " & Format(XGD_MESATUAL, "mm/yyyy") & " está fechado." & Chr(13) & _
        "Você deve abri-lo antes de inserir um lançamento."
      Exit Sub
    Else
      XInserir = "I"
      FrmCadLanc.Show 1
    End If
  Case "gerenciar"
    mnuGerenciarMeses_Click
  Case "mapa"
    MnuConMapFechamento_Click
  Case "exercicio"
    MnuConMudExercicio_Click
  Case "impressora"
    MnuConImpressora_Click
  Case "calculadora"
    ShellExecute Me.hwnd, "open", "calc.exe", "", "", 1
  Case "sobre"
    FrmSobre.Show 1
  Case "sair"
    Unload Me
  End Select
End Sub

Private Sub MDIForm_Activate()
  Dim XLV_Mes As Variant
    
  ' Carrega formulario para entrada da senha do usuário
  If func_cd_operador = 0 Then
    func_cd_operador = 9999
    MdiPrincipal.MousePointer = vbHourglass
    FrmSenha.Show 1
    MdiPrincipal.MousePointer = vbDefault
    'Calcula o mês atual
    subDefinirMesAtual
      
  'Aviso na tela sobre meses em aberto
  XLV_Mes = funMesesAbertos(XGD_MESATUAL)
  If Not IsNull(XLV_Mes) Then
    MsgBox "Existem meses em aberto, favor realizar o fechamento do exercício." & Chr(13) & _
    "Controle -> Controle de Meses.", vbInformation, "Meses em aberto"
  End If
  End If
  
'  'Aviso na tela sobre meses em aberto
'  XLV_Mes = funMesesAbertos(XGD_MESATUAL)
'  If Not IsNull(XLV_Mes) Then
'    MsgBox "Existem meses em aberto, favor realizar o fechamento do exercício." & Chr(13) & _
'    "Controle -> Controle de Meses.", vbInformation, "Meses em aberto"
'  End If
End Sub

Private Sub MDIForm_Load()
  Dim Diretorio As String 'Diretório onde os sistemas QualiPro estão instalados. Ex: C:\QualiAdmFin
  
  
    'Apresenta a versão do sistema ( Executavel )
    MdiPrincipal.Label1.Caption = "R " & Format(App.Major, "#0") & "." & _
    Format(App.Revision, "00")
    
    ReDim VetorJanelas(0) As Variant
    
    'TestaProtecao
    XGT_NomeAplic = "ADMFIN"
    XGT_IdAplic = "QUALIADMFIN-NIFMDAILAUQ"
    pTipoCopia = "Multi"
  
    If UCase(PCliente) = "COSTA ANDRADE" Then
        pTipoCopia = "Multi"
        XGB_PQUALIFIN = True
        XGB_PCAPI = True
        XGB_PQUALIEST = True
        XGB_PCOMPRAS = True
        XGB_PQUALIFATS = True
        XGB_PQUALICONT = True
    ElseIf UCase(PCliente) = "EBISA" Then
        pTipoCopia = "Multi"
        XGB_PQUALIFIN = True
        XGB_PCAPI = True
        XGB_PQUALICONT = True
    Else
        subTestaProtecao XGT_NomeAplic, XGT_IdAplic, XGT_DirPadrao
    End If
  
    XGT_NomeAplic = "QUALICONT"
    Diretorio = Mid(App.Path, 1, (Len(App.Path) - Len("\QualiCont")))
  
    If FunVerificaVersao = False Then
        Dim Res As VbMsgBoxResult
        
        Res = MsgBox("Máquina desatualizada! Deseja atualizar o QualiCont nesta máquina?", VbMsgBoxStyle.vbYesNo + vbQuestion, "Aviso")
         
        'Encerra a conexão com o banco
        Conexao.Close
        ConexaoRelatorio.Close
        
        If (Res = vbYes) Then
           Call Shell(Diretorio & "\Atualizador\Atualizador.exe QualiCont """, vbNormalFocus)
            End
        Else
            MsgBox "A aplicação não será executada até ser atualiazada", VbMsgBoxStyle.vbInformation, "Aviso"
            End
        End If
    End If
    
    'Verifica se há atualização para o Atualizador Qualipro:
    If (Dir(App.Path & "\Atualizador.ini") = "Atualizador.ini") Then
        If (Dir(Diretorio & "\Atualizador\Atualizador.ini") = "Atualizador.ini") Then
            Kill Diretorio & "\Atualizador\Atualizador.ini"
        End If
        
        'Copia o arquivo Atualizador.ini para a pasta do Atualizador
        Name App.Path & "\Atualizador.ini" As Diretorio & "\Atualizador\Atualizador.ini"
        
        'Exclui a versão antiga do atualizador
        Kill Diretorio & "\Atualizador\Atualizador.exe"
        
        'Muda a extenção do arquivo Atualizador.ini para .exe
        Name Diretorio & "\Atualizador\Atualizador.ini" As Diretorio & "\Atualizador\Atualizador.exe"
    
    ElseIf (Dir(Diretorio & "\Atualizador\Atualizador.ini") = "Atualizador.ini") Then
        Kill Diretorio & "\Atualizador\Atualizador.exe"
        Name Diretorio & "\Atualizador\Atualizador.ini" As Diretorio & "\Atualizador\Atualizador.exe"
    End If
  
    'Escreve na barra de status o nome da empresa atual
    MdiPrincipal.BarraStatus.Panels(2).Text = PFantasia
      
End Sub

Private Sub MDIForm_QueryUnload(Cancel As Integer, UnloadMode As Integer)
  Finaliza = False
  MdiPrincipal.MousePointer = vbHourglass
  FrmFinalizar.Show 1
  MdiPrincipal.MousePointer = vbDefault
  Cancel = Finaliza
End Sub

Private Sub MDIForm_Unload(Cancel As Integer)
  MnuFinalizar_Click
  Cancel = True
End Sub

Private Sub MnuContas_Click()
  If Not FunVerifica_Permissao("TelaPlanoContas", "1") Then
    Exit Sub
  End If
  MdiPrincipal.MousePointer = vbHourglass
  'TelaPlanoContas.Show
  MdiPrincipal.MousePointer = vbDefault
  If FunLocalizaJanelasAtivas("TelaPlanoContas") <> -1 Then
    'TelaPlanoContas.SetFocus
  End If
End Sub

Private Sub MnuControleImpressora_Click()
  ' Inicia caixa de diálogo de configuração de Impressora
  CdbImpressora.ShowPrinter
End Sub

Private Sub MnuControleSenhas_Click()
  If Not FunVerifica_Permissao("TelaOperador", "4") Then
    Exit Sub
  End If
  MdiPrincipal.MousePointer = vbHourglass
  TelaOperador.Show 1
  MdiPrincipal.MousePointer = vbDefault
End Sub

Private Sub MnuCr_Click()
  If Not FunVerifica_Permissao("TelaPcr", "1") Then
    Exit Sub
  End If
  MdiPrincipal.MousePointer = vbHourglass
  TelaPCR.Show
  MdiPrincipal.MousePointer = vbDefault
  If FunLocalizaJanelasAtivas("TelaPCR") <> -1 Then
    TelaPCR.SetFocus
  End If
End Sub

Private Sub mniLinhaNegocio_Click()
If Not FunVerifica_Permissao("TelaLinhaNegocio", "1") Then Exit Sub
  TelaLinhaNegocio.Show
End Sub

Private Sub mniPlanoContasSegmentado_Click()
If Not FunVerifica_Permissao("TelaPlanoContasSegmentado", "1") Then Exit Sub
  TelaPlanoContasSegmentado.Show
  
End Sub

Private Sub mniSpedContabil_Click()
  FrmExpSpedContabil.Show
End Sub

Private Sub MnuAberturaFechamento_Click()
  FrmRelAberturaFechamento.Show
End Sub

Private Sub MnuAjuSobre_Click()
  FrmSobre.Show 1
End Sub

Private Sub MnuAtiva_Click()
    Dim XLV_Mes As Variant
    
    FrmMultiEmpresa.Show 1
    subDefinirMesAtual
   
    'Aviso na tela sobre meses em aberto
    XLV_Mes = funMesesAbertos(XGD_MESATUAL)
    If Not IsNull(XLV_Mes) Then
      MsgBox "Existem meses em aberto, favor realizar o fechamento do exercício." & Chr(13) & _
      "Controle -> Controle de Meses.", vbInformation, "Meses em aberto"
    End If
   
End Sub

Private Sub MnuAtualizarRel_Click()
  FrmAtualizarRel.Show
End Sub

Private Sub MnuAtualizar_Click()
    Conexao.Close
    ConexaoRelatorio.Close
    
    Call Shell(Mid(App.Path, 1, (Len(App.Path) - Len("\QualiCont"))) & "\Atualizador\Atualizador.exe QualiCont """, vbNormalFocus)
    End
End Sub

Private Sub MnuBalanceteAnaliticoPlanoReferencial_Click()
    FrmRelBalancetePlanoReferencial.Show
End Sub

Private Sub MnuCodAglutinacao_Click()
  TelaCodigosAglutinacao.Show
End Sub

Private Sub MnuComposicaoDRE_Click()
    TelaDREAlternativos.Show
End Sub

Private Sub MnuConBanco_Click()
  FrmConfBanco.Show 1
End Sub

Private Sub MnuConImpressora_Click()
  ' Inicia caixa de diálogo de configuração de Impressora
  CdbImpressora.Action = 5
End Sub

Private Sub MnuConLog_Click()
  MdiPrincipal.MousePointer = vbHourglass
  FrmRelLog.Show
  MdiPrincipal.MousePointer = vbDefault
End Sub

Private Sub MnuConMapFechamento_Click()
  If Not FunVerifica_Permissao("TelaMapaFechamento", "1") Then Exit Sub
  XGD_MESMAPA = XGD_MESATUAL
  TelaMapaFechamento.Show
End Sub

Private Sub MnuConMudExercicio_Click()
  frmExercicio.Show vbModal
End Sub

Private Sub MnuConPadEmpresa_Click()
  MdiPrincipal.MousePointer = vbHourglass
  If pTipoCopia = "Mono" Then
    XInserir = "A"
    FrmPadraoEmpresa.Show 1
  Else
    TelaEmpresas.Show
  End If
  MdiPrincipal.MousePointer = vbDefault
End Sub

Private Sub MnuConSenhas_Click()
  If Not FunVerifica_Permissao("TelaOperador", "4") Then
      Exit Sub
  End If
  MdiPrincipal.MousePointer = vbHourglass
  TelaOperador.Show 1
  MdiPrincipal.MousePointer = vbDefault
End Sub

Private Sub MnuExpDIRF_Click()
    FrmExpDIRF.Show
    If FunLocalizaJanelasAtivas("FrmExpDIRF") <> -1 Then
        FrmExpDIRF.SetFocus
    End If
End Sub

Private Sub MnuFinalizar_Click()
  Unload Me
End Sub

Private Sub MnuPadEmpresa_Click()
  MdiPrincipal.MousePointer = vbHourglass
  If pTipoCopia = "Mono" Then
    XInserir = "A"
    MdiPrincipal.MousePointer = vbHourglass
    FrmPadraoEmpresa.Show 1
    MdiPrincipal.MousePointer = vbDefault
  Else
    MdiPrincipal.MousePointer = vbHourglass
    TelaEmpresas.Show
    MdiPrincipal.MousePointer = vbDefault
  End If
  MdiPrincipal.MousePointer = vbDefault
End Sub

Private Sub MnuSobre_Click()
  MdiPrincipal.MousePointer = vbHourglass
  FrmSobre.Show 1
  MdiPrincipal.MousePointer = vbDefault
End Sub

Private Sub mnuGerenciarMeses_Click()
  If Not FunVerifica_Permissao("FrmGerenciarMeses", "1") Then Exit Sub
  FrmGerenciarMeses.Show
End Sub

Private Sub MnuManHistoricos_Click()
  If Not FunVerifica_Permissao("TelaHistoricos", "1") Then Exit Sub
  TelaHistoricos.Show
End Sub

Private Sub MnuManLancamentos_Click()
  TelaLancamentos.Show
End Sub

Private Sub MnuManPcr_Click()
  If Not FunVerifica_Permissao("TelaPcr", "1") Then Exit Sub
  TelaPCR.Show
End Sub

Private Sub MnuManPlaContas_Click()
  If Not FunVerifica_Permissao("TelaPlanoContas", "1") Then Exit Sub
  'TelaPlanoContas.Show
End Sub

Private Sub MnuRelBalAnalitico_Click()
  If Not FunVerifica_Permissao("FrmRelBalAnalitico", "1") Then Exit Sub
  XFormulario = "Balancete Analítico"
  FrmRelRazao.Show
End Sub

Private Sub MnuRelBalExercicio_Click()
  If Not FunVerifica_Permissao("FrmRelBalExerc", "1") Then Exit Sub
  XFormulario = "Balancete do Exercício"
  FrmRelRazao.Show
End Sub

Private Sub MnuRelBalanco_Click()
  If Not FunVerifica_Permissao("FrmRelBalanco", "1") Then Exit Sub
  XFormulario = "Balanço"
  FrmRelRazao.Show
End Sub

Private Sub MnuRelCCGerencial_Click()
  If Not FunVerifica_Permissao("FrmRelCCGerencial", "1") Then Exit Sub
  FrmRelCCGerencial.Show
End Sub

Private Sub MnuRelConfLanc_Click()
  FrmRelConfLanc.Show
End Sub

Private Sub MnuRelDiaGeral_Click()
  If Not FunVerifica_Permissao("FrmRelDiario", "1") Then Exit Sub
  FrmRelDiario.Show
End Sub

Private Sub MnuRelPlanoContas_Click()
 FrmRelPlanoContas.Show
End Sub

Private Sub MnuRelRazAnalitico_Click()
  If Not FunVerifica_Permissao("FrmRelRazao", "1") Then Exit Sub
  XFormulario = "Razão Analítico"
  FrmRelRazao.Show
End Sub

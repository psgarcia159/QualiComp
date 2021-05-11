VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{6FBA474E-43AC-11CE-9A0E-00AA0062BB4C}#1.0#0"; "SYSINFO.OCX"
Begin VB.MDIForm MdiPrincipal 
   BackColor       =   &H8000000F&
   Caption         =   "Compras"
   ClientHeight    =   6000
   ClientLeft      =   1065
   ClientTop       =   3270
   ClientWidth     =   9480
   Icon            =   "MdiPrincipal.frx":0000
   LinkTopic       =   "MDIForm1"
   LockControls    =   -1  'True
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
         NumButtons      =   11
         BeginProperty Button1 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
            Style           =   3
            MixedState      =   -1  'True
         EndProperty
         BeginProperty Button2 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "Solicitacao"
            Object.ToolTipText     =   "Cadastrar uma Solicitação de Compras"
            Object.Tag             =   ""
            ImageIndex      =   7
         EndProperty
         BeginProperty Button3 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "Pedidos"
            Object.ToolTipText     =   "Pedidos de Cotação"
            Object.Tag             =   ""
            ImageIndex      =   3
         EndProperty
         BeginProperty Button4 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "AFs"
            Object.ToolTipText     =   "Autorizações de Fornecimento"
            Object.Tag             =   ""
            ImageIndex      =   10
         EndProperty
         BeginProperty Button5 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
            Style           =   3
            MixedState      =   -1  'True
         EndProperty
         BeginProperty Button6 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "Pendencias"
            Object.ToolTipText     =   "Pendências"
            Object.Tag             =   ""
            ImageIndex      =   9
         EndProperty
         BeginProperty Button7 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
            Style           =   3
         EndProperty
         BeginProperty Button8 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "Impressoras"
            Object.ToolTipText     =   "Impressoras"
            Object.Tag             =   ""
            ImageIndex      =   12
         EndProperty
         BeginProperty Button9 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
            Style           =   3
            MixedState      =   -1  'True
         EndProperty
         BeginProperty Button10 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "Sobre"
            Object.ToolTipText     =   "Sobre"
            Object.Tag             =   ""
            ImageIndex      =   11
         EndProperty
         BeginProperty Button11 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "Sair"
            Object.Tag             =   "Sair"
            ImageIndex      =   13
         EndProperty
      EndProperty
      Begin VB.PictureBox Picture1 
         BorderStyle     =   0  'None
         Height          =   375
         HelpContextID   =   10
         Left            =   6960
         Picture         =   "MdiPrincipal.frx":08CA
         ScaleHeight     =   375
         ScaleMode       =   0  'User
         ScaleWidth      =   1695
         TabIndex        =   5
         Top             =   0
         Width           =   1695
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
         Caption         =   "versão"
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
      Begin VB.PictureBox p_hlp_indice 
         BorderStyle     =   0  'None
         Height          =   330
         Left            =   5895
         ScaleHeight     =   330
         ScaleWidth      =   390
         TabIndex        =   3
         Top             =   15
         Width           =   390
      End
   End
   Begin ComctlLib.StatusBar BarraStatus 
      Align           =   2  'Align Bottom
      Height          =   300
      Left            =   0
      TabIndex        =   1
      Top             =   5700
      Width           =   9480
      _ExtentX        =   16722
      _ExtentY        =   529
      SimpleText      =   ""
      _Version        =   327682
      BeginProperty Panels {0713E89E-850A-101B-AFC0-4210102A8DA7} 
         NumPanels       =   7
         BeginProperty Panel1 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Object.Width           =   10585
            MinWidth        =   10585
            TextSave        =   ""
            Key             =   ""
            Object.Tag             =   ""
            Object.ToolTipText     =   "Mensagens do Sistema"
         EndProperty
         BeginProperty Panel2 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Object.Width           =   3069
            MinWidth        =   3069
            TextSave        =   ""
            Key             =   ""
            Object.Tag             =   ""
            Object.ToolTipText     =   "Empresa Atual"
         EndProperty
         BeginProperty Panel3 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Alignment       =   1
            Object.Width           =   2822
            MinWidth        =   2822
            TextSave        =   ""
            Key             =   ""
            Object.Tag             =   ""
            Object.ToolTipText     =   "Informações sobre o Banco de Dados"
         EndProperty
         BeginProperty Panel4 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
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
         BeginProperty Panel5 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Style           =   2
            Alignment       =   1
            Object.Width           =   882
            MinWidth        =   882
            TextSave        =   "NUM"
            Key             =   ""
            Object.Tag             =   ""
            Object.ToolTipText     =   "Num Lock"
         EndProperty
         BeginProperty Panel6 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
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
         BeginProperty Panel7 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Object.Width           =   3528
            MinWidth        =   3528
            Key             =   ""
            Object.Tag             =   ""
            Object.ToolTipText     =   "Usuário Atual"
         EndProperty
      EndProperty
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
   Begin ComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   30
      Left            =   0
      TabIndex        =   0
      Top             =   5670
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
      Left            =   1440
      Top             =   660
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin SysInfoLib.SysInfo SysInfo1 
      Left            =   150
      Top             =   600
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
   End
   Begin ComctlLib.ImageList ListaImagens 
      Left            =   795
      Top             =   600
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   327682
      BeginProperty Images {0713E8C2-850A-101B-AFC0-4210102A8DA7} 
         NumListImages   =   14
         BeginProperty ListImage1 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":1121
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":143B
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":1755
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":1A6F
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":1D89
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":20A3
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":23BD
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":26D7
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":28B1
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":2BCB
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":2EE5
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":2FF7
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":3109
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":3423
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Menu MnuManut 
      Caption         =   "&Manutenção"
      Begin VB.Menu MnuCr 
         Caption         =   "C&entros de Custos"
      End
      Begin VB.Menu MnuManTabCategorias 
         Caption         =   "&Categorias"
      End
      Begin VB.Menu MnuContratos 
         Caption         =   "Contratos"
      End
      Begin VB.Menu MnuManTabMateriais 
         Caption         =   "&Materiais"
      End
      Begin VB.Menu MnuFornecedores 
         Caption         =   "&Fornecedores"
         Begin VB.Menu MnuPessoaFisica 
            Caption         =   "Pessoa Física"
         End
         Begin VB.Menu MnuPessoaJuridica 
            Caption         =   "Pessoa Jurídica"
         End
      End
      Begin VB.Menu MnuManTabFabricantes 
         Caption         =   "F&abricantes"
      End
      Begin VB.Menu MnuRamosAtividades 
         Caption         =   "Ramos de Atividades"
      End
      Begin VB.Menu MnuRequisitosLegais 
         Caption         =   "Requisitos Legais"
      End
      Begin VB.Menu MnuRamosdeAtividadesRequisitosLegais 
         Caption         =   "Ramos de Atividades x Requisitos Legais"
      End
   End
   Begin VB.Menu MnuMovimentacoes 
      Caption         =   "M&ovimentações"
      Begin VB.Menu MnuSolicitacao 
         Caption         =   "&Solicitações de Compra"
      End
      Begin VB.Menu MnuPedido 
         Caption         =   "&Pedido de Cotação"
      End
      Begin VB.Menu MnuAF 
         Caption         =   "&Autorizações de Fornecimento"
      End
      Begin VB.Menu MnuControleRequisitosLegais 
         Caption         =   "Controle de Requisitos Legais"
      End
   End
   Begin VB.Menu MnuRel 
      Caption         =   "Consultas/&Relatórios"
      Begin VB.Menu MnuRelFormularios 
         Caption         =   "&Formulários"
         Begin VB.Menu MnuRelFrmSolicitacaoMateriais 
            Caption         =   "&Solicitação de Compras"
         End
         Begin VB.Menu MnuRelFrmPedidoCotacao 
            Caption         =   "&Pedido de Cotação"
         End
         Begin VB.Menu MnuRelFrmResColPrecos 
            Caption         =   "Resumo de &Coleta de Preços"
         End
         Begin VB.Menu MnuRelFrmAF 
            Caption         =   "&Autorização de Fornecimento"
         End
      End
      Begin VB.Menu MnuRelLst 
         Caption         =   "&Listas"
         Begin VB.Menu MnuRelLstSoli 
            Caption         =   "Solicitações"
         End
         Begin VB.Menu MnuRelLstPedidos 
            Caption         =   "Pedidos"
         End
         Begin VB.Menu MnuRelLstAFs 
            Caption         =   "Autorizações de Fornecimento"
         End
      End
      Begin VB.Menu Sep0 
         Caption         =   "-"
      End
      Begin VB.Menu MnuRelMatMaisComprados 
         Caption         =   "Materiais Mais &Comprados"
      End
      Begin VB.Menu MnuRelMatMaisSol 
         Caption         =   "&Materiais Mais Solicitados"
      End
      Begin VB.Menu MnuRelMatSolCC 
         Caption         =   "Materiais &Solicitados por Centro Custo"
      End
      Begin VB.Menu Sep1 
         Caption         =   "-"
      End
      Begin VB.Menu MnuRelHistAquisMat 
         Caption         =   "&Histórico de Aquisição de Material"
      End
      Begin VB.Menu MnuRelMatPendReceb 
         Caption         =   "Materiais Pendentes de &Recebimento"
      End
      Begin VB.Menu MnuItensNF 
         Caption         =   "Acompanhamento AF"
      End
      Begin VB.Menu Sep2 
         Caption         =   "-"
      End
      Begin VB.Menu MnuRelPrecoVenda 
         Caption         =   "Preço de &Venda dos Fornecedores"
      End
      Begin VB.Menu MnuRelPendForn 
         Caption         =   "&Pendências por Fornecedor"
      End
      Begin VB.Menu MnuRelPagtoAfsAprov 
         Caption         =   "P&agamento de AFs Aprovadas"
      End
      Begin VB.Menu Sep3 
         Caption         =   "-"
      End
      Begin VB.Menu MnuRelTempo 
         Caption         =   "&Tempo dos Processos"
      End
      Begin VB.Menu MnuRelControleRequisitosLegais 
         Caption         =   "Controle de Requisitos Legais"
      End
      Begin VB.Menu MnuFornecedoresAtivosInativos 
         Caption         =   "Fornecedores Ativos e Inativos"
      End
      Begin VB.Menu MnuIndicadorSavingFornecedores 
         Caption         =   "Indicador Saving de Fornecedores"
      End
   End
   Begin VB.Menu MnuControle 
      Caption         =   "&Controle"
      Begin VB.Menu MnuPendencias 
         Caption         =   "&Pendências"
      End
      Begin VB.Menu Sep4 
         Caption         =   "-"
      End
      Begin VB.Menu MnuControleImpressora 
         Caption         =   "&Configurar Impressora"
      End
      Begin VB.Menu MnuControleSenhas 
         Caption         =   "&Usuários"
      End
      Begin VB.Menu MnuPadEmpresa 
         Caption         =   "&Padrões da Empresa"
      End
      Begin VB.Menu MnuConAlterarEmpresa 
         Caption         =   "Alterar a Empresa Ativa"
      End
      Begin VB.Menu MnuConMargemAF 
         Caption         =   "Definir Margens da AF"
      End
      Begin VB.Menu Sep5 
         Caption         =   "-"
      End
      Begin VB.Menu MnuAtualizar 
         Caption         =   "A&tualizar QualiComp"
      End
      Begin VB.Menu Sepz 
         Caption         =   "-"
      End
      Begin VB.Menu MnuConConfBanco 
         Caption         =   "Configurar Sistema"
      End
   End
   Begin VB.Menu MnuJanelas 
      Caption         =   "&Janelas"
      WindowList      =   -1  'True
   End
   Begin VB.Menu MnuFinalizar 
      Caption         =   "&Finalizar"
   End
   Begin VB.Menu mnuAjuda 
      Caption         =   "&Ajuda"
      Begin VB.Menu mnuAjudaContexto 
         Caption         =   "&Contexto"
      End
      Begin VB.Menu mnuAjudaSep01 
         Caption         =   "-"
      End
      Begin VB.Menu mnuAjudaSobre 
         Caption         =   "&Sobre"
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

Private Sub BarraFerramentas_ButtonClick(ByVal Button As ComctlLib.Button)
    BarraFerramentasPressionada = True
    Select Case Button.Key
        Case "Solicitacao"
            If Not FunVerifica_Permissao("FrmSolicitacoes", 1) Then Exit Sub
            Chave = -1
            XInserir = "I"
            MdiPrincipal.MousePointer = vbHourglass
            FrmSolicitacoes.Show 1
            MdiPrincipal.MousePointer = vbDefault
        Case "Pedidos"
            If Not FunVerifica_Permissao("TelaPedidos", 1) Then Exit Sub
            
            TelaPedidos.Show
            If FunLocalizaJanelasAtivas("TelaPedidos") <> -1 Then
                TelaPedidos.SetFocus
            End If
        Case "AFs"
            If Not FunVerifica_Permissao("TelaAF", 1) Then Exit Sub
            
            TelaAF.Show
            If FunLocalizaJanelasAtivas("TelaAF") <> -1 Then
                TelaAF.SetFocus
            End If
        Case "Pendencias"
            TelaPendencias.Show
            If FunLocalizaJanelasAtivas("TelaPendencias") <> -1 Then
                TelaPendencias.SetFocus
            End If
        Case "Impressoras"
            MnuControleImpressora_Click
        Case "Sobre"
            mnuAjudaSobre_Click
        Case "Sair"
            Unload Me
    End Select
    BarraFerramentasPressionada = False
    MdiPrincipal.MousePointer = vbDefault
End Sub

Private Sub Image1_Click()

End Sub

Private Sub MDIForm_Activate()
    ' Carrega formulario para entrada da senha do usuário
    If func_cd_operador = 0 Then
       func_cd_operador = 9999
       FrmSenha.Show 1
    End If

End Sub

Private Sub MDIForm_Load()
    Dim Diretorio As String 'Diretório onde os sistemas QualiPro estão instalados. Ex: C:\QualiAdmFin

    ReDim VetorJanelas(0) As Variant
    
    'Apresenta a versão do sistema ( Executavel )
    MdiPrincipal.Label1.Caption = "R " & Format(App.Major, "#0") & "." & _
    Format(App.Revision, "00")
    
    'Testa a proteção do sistema
    XGT_NomeAplic = "ADMFIN"
    XGT_IdAplic = "QUALIADMFIN-NIFMDAILAUQ"
  
    If UCase(PCliente) = "EBISA" Then
        pTipoCopia = "Multi"
        XGB_PQUALIFIN = True
        XGB_PCAPI = True
        XGB_PQUALICONT = True
    ElseIf UCase(PCliente) = "RJ" Then
        pTipoCopia = "Multi"
        XGB_PQUALIFIN = True
        XGB_PQUALIEST = True
        XGB_PCOMPRAS = True
        XGB_PCAPI = True
    ElseIf UCase(PCliente) = "JHSF" Then
        pTipoCopia = "Multi"
        XGB_PQUALIFIN = True
        XGB_PQUALIEST = True
        XGB_PCOMPRAS = True
    Else
        subTestaProtecao XGT_NomeAplic, XGT_IdAplic, XGT_DirPadrao
        If UCase(PCliente) = "COSTA ANDRADE" Then XGB_PQUALICONT = True
    End If
   
    XGT_NomeAplic = "COMPRAS"
    Diretorio = Mid(App.Path, 1, (Len(App.Path) - Len("\Qualicomp")))
  
    If FunVerificaVersao = False Then
        Dim res As VbMsgBoxResult
        
        res = MsgBox("Máquina desatualizada! Deseja atualizar o QualiComp nesta máquina?", VbMsgBoxStyle.vbYesNo + vbQuestion, "Aviso")
        
        'Encerra a conexão com o banco
        Conexao.Close
        ConexaoRelatorio.Close
                
        If (res = vbYes) Then
            Call Shell(Diretorio & "\Atualizador\Atualizador.exe QualiComp """, vbNormalFocus)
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
    
    MdiPrincipal.BarraStatus.Panels(2).Text = PFantasia
End Sub

Private Sub MDIForm_QueryUnload(Cancel As Integer, UnloadMode As Integer)
  Finaliza = False
  FrmFinalizar.Show 1
  Cancel = Finaliza
End Sub

Private Sub MnuAF_Click()
  'If Not FunVerifica_Permissao("TelaAF", 1) Then Exit Sub
  
  TelaAF.Show
  If FunLocalizaJanelasAtivas("TelaAF") <> -1 Then
    TelaAF.SetFocus
  End If
End Sub

Private Sub mnuAjudaSobre_Click()
  FrmSobre.Show 1
End Sub

Private Sub MnuBancoDados_Click()
  MdiPrincipal.MousePointer = vbHourglass
  FrmBancoDados.Show
  MdiPrincipal.MousePointer = vbDefault
End Sub

Private Sub MnuAtualizar_Click()
    Conexao.Close
    ConexaoRelatorio.Close
    
    Call Shell(Mid(App.Path, 1, (Len(App.Path) - Len("\Qualicomp"))) & "\Atualizador\Atualizador.exe QualiComp """, vbNormalFocus)
    End
End Sub

Private Sub MnuConAlterarEmpresa_Click()
    FrmMultiEmpresa.Show 1
End Sub

Private Sub MnuConConfBanco_Click()
  FrmConfBanco.Show vbModal
End Sub

Private Sub MnuConMargemAF_Click()
  FrmMargensForms.NomeForm = "Autorização de Fornecimento"
  FrmMargensForms.Show vbModal
End Sub

Private Sub MnuContratos_Click()
    MdiPrincipal.MousePointer = vbHourglass
    TelaContratos.Show
    If FunLocalizaJanelasAtivas("TelaContratos") <> -1 Then
        TelaContratos.SetFocus
    End If
    MdiPrincipal.MousePointer = vbDefault
End Sub

Private Sub MnuControleImpressora_Click()
    ' Inicia caixa de diálogo de configuração de Impressora
    CdbImpressora.Action = 5
End Sub

Private Sub MnuControleRequisitosLegais_Click()
TelaControleRequisitosLegais.Show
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
    If FunLocalizaJanelasAtivas("TelaPCR") <> -1 Then
        TelaPCR.SetFocus
    End If
    MdiPrincipal.MousePointer = vbDefault
End Sub

Private Sub MnuFinalizar_Click()
    Unload Me
End Sub

Private Sub MnuFornecedoresAtivosInativos_Click()
    FrmRelFornecedoresAtivos.Show
End Sub

Private Sub MnuIndicadorSavingFornecedores_Click()
    FrmRelSavingFornecedores.Show
End Sub

Private Sub MnuItensNF_Click()
    FrmRelPedidos.Show
    If FunLocalizaJanelasAtivas("FrmRelPedidos") <> -1 Then
        FrmRelPedidos.SetFocus
    End If
End Sub

Private Sub MnuManTabCategorias_Click()
    If Not FunVerifica_Permissao("TelaCategorias", "1") Then
        Exit Sub
    End If
    
    TelaCategorias.Show
    If FunLocalizaJanelasAtivas("TelaCategorias") <> -1 Then
        TelaCategorias.SetFocus
    End If
End Sub

Private Sub MnuManTabFabricantes_Click()
    If Not FunVerifica_Permissao("TelaFabricantes", "1") Then
        Exit Sub
    End If
    
    TelaFabricantes.Show
    If FunLocalizaJanelasAtivas("TelaFabricantes") <> -1 Then
        TelaFabricantes.SetFocus
    End If
End Sub

Private Sub MnuManTabMateriais_Click()
    If Not FunVerifica_Permissao("TelaMateriais", "1") Then
        Exit Sub
    End If
    
    TelaMateriais.Show
    If FunLocalizaJanelasAtivas("TelaMateriais") <> -1 Then
        TelaMateriais.SetFocus
    End If
End Sub

Private Sub MnuPadEmpresa_Click()
    MdiPrincipal.MousePointer = vbHourglass
    If pTipoCopia = "Mono" Then
        XInserir = "A"
        FrmPadraoEmpresa.Show
    Else
        TelaEmpresas.Show
    End If
    MdiPrincipal.MousePointer = vbDefault
End Sub

Private Sub MnuPedido_Click()
    If Not FunVerifica_Permissao("TelaPedidos", 1) Then Exit Sub
    
    TelaPedidos.Show
    If FunLocalizaJanelasAtivas("TelaPedidos") <> -1 Then
        TelaPedidos.SetFocus
    End If
End Sub

Private Sub MnuPendencias_Click()
    TelaPendencias.Show
    If FunLocalizaJanelasAtivas("TelaPendencias") <> -1 Then
        TelaPendencias.SetFocus
    End If
End Sub

Private Sub MnuPessoaFisica_Click()
    If Not FunVerifica_Permissao("TelaFornecedores", "1") Then
        Exit Sub
    End If
    
    FornClie = "F"
    Pessoa = "F"
    TelaFornecedores.Show
    If FunLocalizaJanelasAtivas("TelaFornecedores") <> -1 Then
        TelaFornecedores.SetFocus
    End If
End Sub

Private Sub MnuPessoaJuridica_Click()
    If Not FunVerifica_Permissao("TelaFornecedores", "1") Then
        Exit Sub
    End If
    FornClie = "F"
    Pessoa = "J"
    TelaFornecedores.Show
    If FunLocalizaJanelasAtivas("TelaFornecedores") <> -1 Then
        TelaFornecedores.SetFocus
    End If
End Sub

Private Sub MnuRamosAtividades_Click()
    TelaRamosAtividades.Show
End Sub

Private Sub MnuRamosdeAtividadesRequisitosLegais_Click()
TelaRamosAtividadesRequisitosLegais.Show
End Sub

Private Sub MnuRelControleRequisitosLegais_Click()
FrmRelControleRequisitosLegais.Show
End Sub

Private Sub MnuRelFrmAF_Click()
    If Not FunVerifica_Permissao("FrmAF", 1) Then Exit Sub
    FrmRelFormAF.Show
    If FunLocalizaJanelasAtivas("FrmRelFormAF") <> -1 Then
        FrmRelFormAF.SetFocus
    End If
End Sub

Private Sub MnuRelFrmPedidoCotacao_Click()
    If Not FunVerifica_Permissao("FrmPedidos", 1) Then Exit Sub
    FrmRelFormPedCot.Show
    If FunLocalizaJanelasAtivas("FrmRelFormPedCot") <> -1 Then
        FrmRelFormPedCot.SetFocus
    End If
End Sub

Private Sub MnuRelFrmResColPrecos_Click()
    If Not FunVerifica_Permissao("FrmRelFormResColPrc", 1) Then Exit Sub
    FrmRelFormResColPrc.Show
    If FunLocalizaJanelasAtivas("FrmRelFormResColPrc") <> -1 Then
        FrmRelFormResColPrc.SetFocus
    End If
End Sub

Private Sub MnuRelFrmSolicitacaoMateriais_Click()
    If Not FunVerifica_Permissao("FrmSolicitacoes", 1) Then Exit Sub
    FrmRelFormSolCompra.Show
    If FunLocalizaJanelasAtivas("FrmRelFormSolCompra") <> -1 Then
        FrmRelFormSolCompra.SetFocus
    End If
End Sub

Private Sub MnuRelHistAquisMat_Click()
    If Not FunVerifica_Permissao("FrmRelHistAquisMat", 1) Then Exit Sub
    FrmRelHistAquisMat.Show
    If FunLocalizaJanelasAtivas("FrmRelHistAquisMat") <> -1 Then
        FrmRelHistAquisMat.SetFocus
    End If
End Sub

Private Sub MnuRelLstAFs_Click()
  If Not FunVerifica_Permissao("FrmRelLstAF", 1) Then Exit Sub
  FrmRelLstAF.Show
  If FunLocalizaJanelasAtivas("FrmRelLstAF") <> -1 Then
    FrmRelLstAF.SetFocus
  End If
End Sub

Private Sub MnuRelLstPedidos_Click()
    If Not FunVerifica_Permissao("FrmRelLstPed", 1) Then Exit Sub
    FrmRelLstPed.Show
    If FunLocalizaJanelasAtivas("FrmRelLstPed") <> -1 Then
        FrmRelLstPed.SetFocus
    End If
End Sub

Private Sub MnuRelLstSoli_Click()
    If Not FunVerifica_Permissao("FrmRelLstSol", 1) Then Exit Sub
    FrmRelLstSol.Show
    If FunLocalizaJanelasAtivas("FrmRelLstSol") <> -1 Then
        FrmRelLstSol.SetFocus
    End If
End Sub

Private Sub MnuRelMatMaisComprados_Click()
  If Not FunVerifica_Permissao("FrmRelMatMaisSol", 1) Then Exit Sub
  XFormulario = "Materiais Mais Comprados"
  FrmRelMatMaisSol.Show
End Sub

Private Sub MnuRelMatMaisSol_Click()
  If Not FunVerifica_Permissao("FrmRelMatMaisSol", 1) Then Exit Sub
  XFormulario = "Materiais Mais Solicitados"
  FrmRelMatMaisSol.Show
End Sub

Private Sub MnuRelMatPendReceb_Click()
  If Not FunVerifica_Permissao("FrmRelMatPendReceb", 1) Then Exit Sub
  FrmRelMatPendReceb.Show
  If FunLocalizaJanelasAtivas("FrmRelMatPendReceb") <> -1 Then
      FrmRelMatPendReceb.SetFocus
  End If
End Sub

Private Sub MnuRelMatSolCC_Click()
  If Not FunVerifica_Permissao("FrmRelMatSolCC", 1) Then Exit Sub
  FrmRelMatSolCC.Show
  If FunLocalizaJanelasAtivas("FrmRelMatSolCC") <> -1 Then
      FrmRelMatSolCC.SetFocus
  End If
End Sub

Private Sub MnuRelPagtoAfsAprov_Click()
    If Not FunVerifica_Permissao("FrmRelPagtoAfsAprov", 1) Then Exit Sub
    FrmRelPagtoAfsAprov.Show
    If FunLocalizaJanelasAtivas("FrmRelPagtoAfsAprov") <> -1 Then
        FrmRelPagtoAfsAprov.SetFocus
    End If
End Sub

Private Sub MnuRelPendForn_Click()
    If Not FunVerifica_Permissao("FrmRelPendForn", 1) Then Exit Sub
    FrmRelPendForn.Show
    If FunLocalizaJanelasAtivas("FrmRelPendForn") <> -1 Then
        FrmRelPendForn.SetFocus
    End If
End Sub

Private Sub MnuRelPrecoVenda_Click()
    If Not FunVerifica_Permissao("FrmRelPrcVendaForn", 1) Then Exit Sub
    FrmRelPrcVendaForn.Show
    If FunLocalizaJanelasAtivas("FrmRelPrcVendaForn") <> -1 Then
        FrmRelPrcVendaForn.SetFocus
    End If
End Sub

Private Sub MnuRelTempo_Click()
    If Not FunVerifica_Permissao("FrmRelTempo", 1) Then Exit Sub
    FrmRelTempo.Show
    If FunLocalizaJanelasAtivas("FrmRelTempo") <> -1 Then
        FrmRelTempo.SetFocus
    End If
End Sub

Private Sub MnuRequisitosLegais_Click()
TelaRequisitosLegais.Show
End Sub

Private Sub MnuSolicitacao_Click()
    'If Not FunVerifica_Permissao("TelaSolicitacoes", 1) Then Exit Sub
    TelaSolicitacoes.Show
    If FunLocalizaJanelasAtivas("TelaSolicitacoes") <> -1 Then
        TelaSolicitacoes.SetFocus
    End If
End Sub

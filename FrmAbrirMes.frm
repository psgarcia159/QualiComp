VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmMudaMes 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Escolher Mês Atual"
   ClientHeight    =   1305
   ClientLeft      =   1740
   ClientTop       =   2760
   ClientWidth     =   3180
   Icon            =   "FrmAbrirMes.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   1305
   ScaleWidth      =   3180
   Begin VB.CommandButton CmdConfirma 
      Caption         =   "Confirmar"
      Height          =   375
      Left            =   420
      TabIndex        =   1
      Top             =   780
      Width           =   1095
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   1920
      TabIndex        =   0
      Top             =   780
      Width           =   1095
   End
   Begin MSComCtl2.DTPicker DTPData 
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "dd/MM/yyyy"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   1046
         SubFormatType   =   3
      EndProperty
      Height          =   315
      Left            =   1380
      TabIndex        =   2
      Top             =   180
      Width           =   1260
      _ExtentX        =   2223
      _ExtentY        =   556
      _Version        =   393216
      CheckBox        =   -1  'True
      CustomFormat    =   "MM/yyyy"
      DateIsNull      =   -1  'True
      Format          =   24510467
      CurrentDate     =   37460
   End
   Begin VB.Label LblMA 
      Caption         =   "Mês/Ano"
      Height          =   255
      Left            =   480
      TabIndex        =   3
      Top             =   240
      Width           =   975
   End
End
Attribute VB_Name = "FrmMudaMes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit




Private Sub Adodc1_WillMove(ByVal adReason As adodb.EventReasonEnum, adStatus As adodb.EventStatusEnum, ByVal pRecordset As adodb.Recordset)

End Sub


Private Sub CmdCancelar_Click()
    Unload Me
End Sub

Private Sub CmdConfirma_Click()
Dim XLD_Data As Date
Dim XLO_RsMes As adodb.Recordset

XLD_Data = Format(DTPData.Value, "MM/YYYY")
'SubQOpenRecordset XLO_RsMes, _
'"select * from fechamento where fech_dt_mes= " '" & Format(XLD_Data, "mm/dd/yyyy") & "', Estatico


   SubQOpenRecordset XLO_RsMes, _
      "SELECT * From Fechamento " & _
      "WHERE   fech_dt_mes = '" & Format(XLD_Data, "MM/DD/YYYY") & "' ", Estatico
      
If Not XLO_RsMes.EOF Then
  
If MsgBox(" Abrir Mes Contábil " & Format(DTPData.Value, "MM/YYYY"), vbYesNo, "Abrindo Mês Contábil") = 6 Then
    Conexao.BeginTrans
    XLO_RsMes!fech_tx_Status = "A"
    XLO_RsMes.Update
    Conexao.CommitTrans
    Unload Me
  End If
  
Else
  MsgBox "Este mês contabil ainda não foi Fechado", vbQuestion, "Erro"
  Exit Sub
  
End If

  


End Sub

Private Sub Form_Load()
'verificar permisao de usuario

 Set Formulario = FrmAbreMes
End Sub

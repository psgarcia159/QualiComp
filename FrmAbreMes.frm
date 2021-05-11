VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmAbreMes 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Abrir Mês"
   ClientHeight    =   1470
   ClientLeft      =   1740
   ClientTop       =   2760
   ClientWidth     =   3255
   Icon            =   "FrmAbreMes.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   1470
   ScaleWidth      =   3255
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   2040
      TabIndex        =   2
      Top             =   960
      Width           =   1095
   End
   Begin VB.CommandButton CmdConfirma 
      Caption         =   "Confirmar"
      Height          =   375
      Left            =   780
      TabIndex        =   1
      Top             =   960
      Width           =   1095
   End
   Begin VB.Frame Frame1 
      Height          =   75
      Left            =   60
      TabIndex        =   0
      Top             =   720
      Width           =   3315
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
      Left            =   1500
      TabIndex        =   3
      Top             =   180
      Width           =   1260
      _ExtentX        =   2223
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
      Format          =   22740995
      CurrentDate     =   37460
   End
   Begin VB.Label LblMA 
      Alignment       =   1  'Right Justify
      Caption         =   "Abrir Mês:"
      Height          =   195
      Left            =   540
      TabIndex        =   4
      Top             =   300
      Width           =   855
   End
End
Attribute VB_Name = "FrmAbreMes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub CmdCancelar_Click()
  Unload Me
End Sub

Private Sub CmdConfirma_Click()
  Dim XLD_Data As Date
  Dim XLO_RsMes As adodb.Recordset

  XLD_Data = Format(DTPData.Value, "MM/YYYY")

  SubQOpenRecordset XLO_RsMes, _
     "SELECT * From Fechamento " & _
     "WHERE   fech_dt_mes = '" & Format(XLD_Data, "MM/DD/YYYY") & "' ", Dinamico
      
  If Not XLO_RsMes.EOF Then
    If (XLO_RsMes!fech_tx_Status = "A") Then
      MsgBox "Mes Contábil " & Format(DTPData.Value, "MM/YYYY") & " ja esta Aberto", vbExclamation, "Abrindo Mês Contábil"
      Exit Sub
    Else
      If MsgBox("Abrir mes contábil " & Format(DTPData.Value, "MM/YYYY"), vbQuestion + vbYesNo, "Abrir Mês Contábil") = vbYes Then
        Conexao.BeginTrans
        XLO_RsMes!fech_tx_Status = "A"
        XLO_RsMes.Update
        Conexao.CommitTrans
        Unload Me
      End If
    End If
  Else
    MsgBox "Este mês contabil não Existe", vbQuestion, "Erro"
    Exit Sub
  End If
End Sub

Private Sub Form_Load()
  'verificar permisao de usuario
  DTPData.Value = XGD_MESATUAL
End Sub

VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmFecharMes 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Fechar Mês"
   ClientHeight    =   1515
   ClientLeft      =   1740
   ClientTop       =   2760
   ClientWidth     =   3225
   Icon            =   "FrmFecharMes.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1515
   ScaleWidth      =   3225
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   1800
      TabIndex        =   2
      Top             =   900
      Width           =   1095
   End
   Begin VB.CommandButton CmdConfirma 
      Caption         =   "Confirmar"
      Height          =   375
      Left            =   420
      TabIndex        =   1
      Top             =   900
      Width           =   1095
   End
   Begin VB.Frame Frame1 
      Height          =   75
      Left            =   0
      TabIndex        =   0
      Top             =   660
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
      Left            =   1800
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
      Format          =   24444931
      CurrentDate     =   37460
   End
   Begin VB.Label LblMA 
      Alignment       =   1  'Right Justify
      Caption         =   "Fechar o Mês Contabil:"
      Height          =   195
      Left            =   60
      TabIndex        =   4
      Top             =   240
      Width           =   1635
   End
End
Attribute VB_Name = "FrmFecharMes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub CmdCancelar_Click()
  Unload Me
End Sub

Private Sub CmdConfirma_Click()
  Dim XLD_Data As Variant


  If IsNull(funMesesAbertos(XGD_MESATUAL)) Then
    
    SubFecharMes XGD_MESATUAL
    subDefinirMesAtual
    MdiPrincipal.Caption = "QualiCont - Mês Contabil Atual: " & Format(XGD_MESATUAL, "MM/YYYY")
    Unload Me
  Else
    XLD_Data = funMesesAbertos(XGD_MESATUAL)
    MsgBox "Você precissa fechar o mês " & Format(XLD_Data, "MM/YYYY") & " antes", vbCritical, "Mes anterior Aberto"
    Unload Me
    Exit Sub
  End If
End Sub

Private Sub Form_Load()
  DTPData.Value = Format(XGD_MESATUAL, "MM/YYYY")
End Sub

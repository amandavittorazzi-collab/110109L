VERSION 5.00
Begin VB.Form FrmSelMsgBox 
   BorderStyle     =   0  'None
   Caption         =   "390"
   ClientHeight    =   6375
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4680
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6375
   ScaleWidth      =   4680
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   6345
      Left            =   30
      TabIndex        =   0
      Top             =   0
      Width           =   4605
      Begin VB.ListBox Lista 
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   5325
         Index           =   3
         Left            =   810
         Sorted          =   -1  'True
         Style           =   1  'Checkbox
         TabIndex        =   7
         Top             =   1230
         Visible         =   0   'False
         Width           =   4400
      End
      Begin VB.ListBox Lista 
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   5340
         Index           =   2
         Left            =   510
         Sorted          =   -1  'True
         TabIndex        =   8
         Top             =   960
         Visible         =   0   'False
         Width           =   4400
      End
      Begin VB.ListBox Lista 
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   5325
         Index           =   1
         Left            =   300
         Style           =   1  'Checkbox
         TabIndex        =   4
         Top             =   570
         Visible         =   0   'False
         Width           =   4400
      End
      Begin VB.CheckBox ChkTodos 
         Caption         =   "Check1"
         Height          =   210
         Left            =   150
         TabIndex        =   3
         ToolTipText     =   "Marcar e Desmarcar Todos"
         Top             =   150
         Visible         =   0   'False
         Width           =   160
      End
      Begin VB.CommandButton CmdCancelar 
         Caption         =   "&Cancelar"
         Height          =   450
         Left            =   2300
         TabIndex        =   6
         Top             =   5790
         Width           =   2200
      End
      Begin VB.CommandButton CmdOk 
         Caption         =   "&Ok"
         Height          =   450
         Left            =   100
         TabIndex        =   5
         Top             =   5790
         Width           =   2200
      End
      Begin VB.ListBox Lista 
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   5340
         Index           =   0
         Left            =   100
         TabIndex        =   1
         Top             =   390
         Visible         =   0   'False
         Width           =   4400
      End
      Begin VB.Label LblSelecao 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         Caption         =   "LblSelecao"
         ForeColor       =   &H80000005&
         Height          =   225
         Left            =   100
         TabIndex        =   2
         Top             =   150
         Width           =   4400
      End
   End
End
Attribute VB_Name = "FrmSelMsgBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Glass As Boolean
Dim LstIdx As Integer
Private Sub Form_Load()
    Me.Height = 6375
    Me.Width = 4680
    Move (Screen.Width - Width) / 2, (Screen.Height - Height) / 2 - 180
End Sub
Private Sub Form_Activate()
    For LoopMsg = 0 To 3
        Lista(LoopMsg).Top = 390
        Lista(LoopMsg).Left = 100
        If Lista(LoopMsg).ListCount <> 0 Then
           Lista(LoopMsg).Visible = True
           LstIdx = LoopMsg
        End If
    Next LoopMsg
    If Lista(1).ListCount <> 0 Or Lista(3).ListCount <> 0 Then ChkTodos.Visible = True
    '********************************************************************************************************
    If Screen.MousePointer = vbHourglass Then Glass = True
    Screen.MousePointer = 0
End Sub
Private Sub ChkTodos_Click()
    If ChkTodos.Value = 0 Then
        For LoopMsg = 0 To Lista(LstIdx).ListCount - 1
            Lista(LstIdx).Selected(LoopMsg) = False
        Next LoopMsg
    Else
        For LoopMsg = 0 To Lista(LstIdx).ListCount - 1
            Lista(LstIdx).Selected(LoopMsg) = True
        Next LoopMsg
    End If
    Lista(LstIdx).TopIndex = 0
    Lista(LstIdx).ListIndex = -1
End Sub
Private Sub CmdOk_Click()
    If LstIdx = 0 Or LstIdx = 2 Then
        If Lista(LstIdx).ListIndex < 0 Then
           Lista(LstIdx).SetFocus
           MsgBox "Selecione : " + LblSelecao, vbExclamation, "Atenção  !!!"
           Exit Sub
        End If
        Transfer = Trim(MLeft(Lista(LstIdx).List(Lista(LstIdx).ListIndex), " "))
        Unload Me
        Exit Sub
    End If
    If LstIdx = 1 Or LstIdx = 3 Then
        If PLstCount(Lista(LstIdx)) = 0 Then
           Lista(LstIdx).SetFocus
           MsgBox "Selecione : " + LblSelecao, vbExclamation, "Atenção  !!!"
           Exit Sub
        End If
        Transfer = ""
        For LoopMsg = 0 To Lista(LstIdx).ListCount - 1
            If Lista(LstIdx).Selected(LoopMsg) = True Then
               Transfer = Transfer + " " + Trim(MLeft(Lista(LstIdx).List(LoopMsg), " "))
            End If
        Next LoopMsg
        Transfer = Trim(Transfer)
        Unload Me
        Exit Sub
    End If
End Sub
Private Sub CmdCancelar_Click()
    Transfer = ""
    Unload Me
    Exit Sub
End Sub
Private Sub Form_Unload(Cancel As Integer)
    For LoopMsg = 0 To 3
        Lista(LoopMsg).Clear
    Next LoopMsg
    If Glass = True Then Screen.MousePointer = vbHourglass
End Sub

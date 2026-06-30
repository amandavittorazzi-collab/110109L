VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Begin VB.Form frmLivOperLibSuperus 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Liberação de Importações"
   ClientHeight    =   5880
   ClientLeft      =   4740
   ClientTop       =   3330
   ClientWidth     =   10425
   Icon            =   "frmLivOperLibSuperus.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   5880
   ScaleWidth      =   10425
   Begin VB.TextBox txtEmpresa 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   375
      Left            =   6000
      Locked          =   -1  'True
      TabIndex        =   16
      Top             =   720
      Width           =   495
   End
   Begin VB.CommandButton cmdLiberar 
      Caption         =   "Liberar Módulo"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   7800
      TabIndex        =   13
      Top             =   4920
      Width           =   2415
   End
   Begin Threed.SSOption OptTipo 
      Height          =   195
      Index           =   2
      Left            =   2040
      TabIndex        =   0
      Top             =   2400
      Width           =   3795
      _Version        =   65536
      _ExtentX        =   6703
      _ExtentY        =   353
      _StockProps     =   78
      Caption         =   "02 - Vendas e Faturamento   (PEDIDOS)     "
      ForeColor       =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin Threed.SSOption OptTipo 
      Height          =   195
      Index           =   1
      Left            =   2040
      TabIndex        =   1
      Top             =   2040
      Width           =   3795
      _Version        =   65536
      _ExtentX        =   6694
      _ExtentY        =   344
      _StockProps     =   78
      Caption         =   "01 - Compras e Entradas Diversas  (GEMS)    "
      ForeColor       =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin Threed.SSOption OptTipo 
      Height          =   195
      Index           =   3
      Left            =   2040
      TabIndex        =   2
      Top             =   2760
      Width           =   3795
      _Version        =   65536
      _ExtentX        =   6703
      _ExtentY        =   353
      _StockProps     =   78
      Caption         =   "03 - Vendas e Faturamento   (ECFs)     "
      ForeColor       =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin Threed.SSOption OptTipo 
      Height          =   195
      Index           =   4
      Left            =   2040
      TabIndex        =   3
      Top             =   3120
      Width           =   3795
      _Version        =   65536
      _ExtentX        =   6703
      _ExtentY        =   353
      _StockProps     =   78
      Caption         =   "04 - Outras Entradas/Saidas (MIP)"
      ForeColor       =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin Threed.SSOption OptTipo 
      Height          =   195
      Index           =   5
      Left            =   2040
      TabIndex        =   4
      Top             =   3480
      Width           =   3795
      _Version        =   65536
      _ExtentX        =   6694
      _ExtentY        =   344
      _StockProps     =   78
      Caption         =   "05 - Cartões (Débito/Crédito) (CCC)"
      ForeColor       =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin Threed.SSOption OptTipo 
      Height          =   225
      Index           =   6
      Left            =   2040
      TabIndex        =   5
      Top             =   3840
      Width           =   3795
      _Version        =   65536
      _ExtentX        =   6694
      _ExtentY        =   406
      _StockProps     =   78
      Caption         =   "06 - Inventário (Estoque) (LIVESTINV)"
      ForeColor       =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Label lblEmpresa 
      Caption         =   "Módulos bloqueados na empresa:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   2040
      TabIndex        =   15
      Top             =   840
      Width           =   3975
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      Caption         =   "Nome do Usuário:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   6240
      TabIndex        =   14
      Top             =   1560
      Width           =   2295
   End
   Begin VB.Label lblLivEstInv 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   255
      Left            =   6240
      TabIndex        =   12
      Top             =   3840
      Width           =   2295
   End
   Begin VB.Label lblCCC 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   255
      Left            =   6240
      TabIndex        =   11
      Top             =   3480
      Width           =   2295
   End
   Begin VB.Label lblMIP 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   255
      Left            =   6240
      TabIndex        =   10
      Top             =   3120
      Width           =   2295
   End
   Begin VB.Label lblECFs 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   255
      Left            =   6240
      TabIndex        =   9
      Top             =   2760
      Width           =   2295
   End
   Begin VB.Label lblPedidos 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   255
      Left            =   6240
      TabIndex        =   8
      Top             =   2400
      Width           =   2295
   End
   Begin VB.Label lblGems 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   255
      Left            =   6240
      TabIndex        =   7
      Top             =   2040
      Width           =   2295
   End
   Begin VB.Label Label1 
      Caption         =   "Selecione o módulo a ser liberado:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   2040
      TabIndex        =   6
      Top             =   1560
      Width           =   3735
   End
End
Attribute VB_Name = "frmLivOperLibSuperus"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Modulo As String
Dim Usuario As String

Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    
    OptTipo(1).Value = False
    OptTipo(2).Value = False
    OptTipo(3).Value = False
    OptTipo(4).Value = False
    OptTipo(5).Value = False
    OptTipo(6).Value = False
    TxtEmpresa.Text = TblWorkEmp("Empresa")
    Usuario = ""
    Modulo = ""
    
    SQL = "SELECT * FROM CargaSuperusUso where Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not TblCons.EOF Then
        OptTipo(1).Enabled = True
        OptTipo(2).Enabled = True
        OptTipo(3).Enabled = True
        OptTipo(4).Enabled = True
        OptTipo(5).Enabled = True
        OptTipo(6).Enabled = True
        lblGems.Enabled = True
        lblPedidos.Enabled = True
        lblECFs.Enabled = True
        lblMIP.Enabled = True
        lblCCC.Enabled = True
        lblLivEstInv.Enabled = True
        cmdLiberar.Enabled = True
    Else
        OptTipo(1).Enabled = False
        OptTipo(2).Enabled = False
        OptTipo(3).Enabled = False
        OptTipo(4).Enabled = False
        OptTipo(5).Enabled = False
        OptTipo(6).Enabled = False
        lblGems.Enabled = False
        lblPedidos.Enabled = False
        lblECFs.Enabled = False
        lblMIP.Enabled = False
        lblCCC.Enabled = False
        lblLivEstInv.Enabled = False
        cmdLiberar.Enabled = False
        TxtEmpresa.Enabled = False
        MsgBox "Não existem cargas em andamento nesta empresa", vbExclamation, "Atenção !!!"
    End If
End Sub



Private Sub LimpaLbl()
        lblLivEstInv.Caption = ""
        lblGems.Caption = ""
        lblPedidos.Caption = ""
        lblECFs.Caption = ""
        lblMIP.Caption = ""
        lblCCC.Caption = ""
        cmdLiberar.Enabled = False
End Sub



Private Sub cmdLiberar_Click()
    SQL = "DELETE CargaSuperusUso where Usuario = " + MSqlStr(Usuario) + " and Modulo = " + MSqlStr(Modulo) + Chr(13)
    SQL = SQL + " and Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    AbreTabela.SqlSELECT (SQL)
    MsgBox "Modulo " + Modulo + " foi liberado com sucesso", vbExclamation, "Atenção !!!"
    LimpaLbl
End Sub



Private Sub OptTipo_Click(Index As Integer, Value As Integer)
    
    If OptTipo(1).Value = True Then Modulo = "GEMS"
    If OptTipo(2).Value = True Then Modulo = "PEDIDO"
    If OptTipo(3).Value = True Then Modulo = "ECF"
    If OptTipo(4).Value = True Then Modulo = "MIPS"
    If OptTipo(5).Value = True Then Modulo = "CARTAO"
    If OptTipo(6).Value = True Then Modulo = "INVENTARIO"
    

    SQL = "SELECT Usuario FROM CargaSuperusUso where Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "and Modulo = " + MSqlStr(Modulo)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not TblCons.EOF Then
        cmdLiberar.Enabled = True
        Usuario = TblCons("Usuario")
        If OptTipo(1).Value = True Then
            lblGems.Caption = TblCons("Usuario")
            lblPedidos.Caption = ""
            lblECFs.Caption = ""
            lblMIP.Caption = ""
            lblCCC.Caption = ""
            lblLivEstInv.Caption = ""
        End If
        If OptTipo(2).Value = True Then
            lblPedidos.Caption = TblCons("Usuario")
            lblGems.Caption = ""
            lblECFs.Caption = ""
            lblMIP.Caption = ""
            lblCCC.Caption = ""
            lblLivEstInv.Caption = ""
        End If
        If OptTipo(3).Value = True Then
            lblECFs.Caption = TblCons("Usuario")
            lblGems.Caption = ""
            lblPedidos.Caption = ""
            lblMIP.Caption = ""
            lblCCC.Caption = ""
            lblLivEstInv.Caption = ""
        End If
        If OptTipo(4).Value = True Then
            lblMIP.Caption = TblCons("Usuario")
            lblGems.Caption = ""
            lblPedidos.Caption = ""
            lblECFs.Caption = ""
            lblCCC.Caption = ""
            lblLivEstInv.Caption = ""
        End If
        If OptTipo(5).Value = True Then
            lblCCC.Caption = TblCons("Usuario")
            lblGems.Caption = ""
            lblPedidos.Caption = ""
            lblECFs.Caption = ""
            lblMIP.Caption = ""
            lblLivEstInv.Caption = ""
        End If
        If OptTipo(6).Value = True Then
            lblLivEstInv.Caption = TblCons("Usuario")
            lblGems.Caption = ""
            lblPedidos.Caption = ""
            lblECFs.Caption = ""
            lblMIP.Caption = ""
            lblCCC.Caption = ""
       End If
    Else
        LimpaLbl
    End If
End Sub

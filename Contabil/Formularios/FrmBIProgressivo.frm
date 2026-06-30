VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form FrmBIProgressivo 
   Caption         =   "Form1"
   ClientHeight    =   10080
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   14520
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
   MDIChild        =   -1  'True
   ScaleHeight     =   10080
   ScaleWidth      =   14520
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   765
      Left            =   270
      Top             =   8970
      Width           =   13725
      _ExtentX        =   24209
      _ExtentY        =   1349
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   ""
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGrid1 
      Height          =   8025
      Left            =   240
      TabIndex        =   0
      Top             =   600
      Width           =   13815
      _ExtentX        =   24368
      _ExtentY        =   14155
      _Version        =   393216
      MergeCells      =   1
      AllowUserResizing=   1
      _NumberOfBands  =   2
      _Band(0).Cols   =   2
      _Band(0).GridLinesBand=   1
      _Band(0).TextStyleBand=   0
      _Band(0).TextStyleHeader=   0
      _Band(1).BandIndent=   1
      _Band(1).Cols   =   4
      _Band(1).GridLinesBand=   1
      _Band(1).TextStyleBand=   0
      _Band(1).TextStyleHeader=   0
   End
End
Attribute VB_Name = "FrmBIProgressivo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub iniciar_conexao()
Dim conexao As String
Dim sql As String


conexao = "Provider=MSDataShape; Data Provider=OraOLEDB.Oracle.1;Password=" + SenhaOracle + ";Persist Security Info=True;User ID=" + UsuarioOracle + ";Data Source=" + ServicoOracle



sql = "SHAPE {SELECT CODIGO, NOME FROM CADTIPOMOVIMENTO ORDER BY CODIGO} AS Command1 "
sql = sql + "    APPEND (( SHAPE {SELECT L.TIPOMOVIMENTO AS TPM, P.REDUTOR as RED, P.CLASSIFICACAO, P.DESCRICAO FROM CONTPLANO P, CONTLANCAMENTO L WHERE P.REDUTOR = L.DEBITE AND L.DATA  > TO_DATE('01/12/2007','DD/MM/RRRR') ORDER BY CLASSIFICACAO}  AS Command2 "
sql = sql + "    APPEND ({SELECT REGISTRO, TO_CHAR(DATA, 'DD/MM/RRRR') AS DATA ,DEBITE, TO_CHAR(VALOR, '9999990,00') AS VALOR FROM CONTLANCAMENTO WHERE DATA > TO_DATE('01/12/2007','DD/MM/RRRR')}  AS Command3"
sql = sql + "    RELATE RED TO DEBITE) AS Command3) AS Command2 "
sql = sql + "    RELATE CODIGO TO TPM) AS Command2"





With Adodc1
  .ConnectionString = conexao
  .CursorLocation = adUseServer
  .RecordSource = sql
End With

 Adodc1.Refresh
 Set MSHFlexGrid1.DataSource = Adodc1
 MSHFlexGrid1.CollapseAll
 
End Sub

Private Sub Form_Click()


 MSHFlexGrid1.ColAlignment(1) = flexAlignCenterCenter
 MSHFlexGrid1.ColAlignment(6) = flexAlignRightCenter
  
  'Banda 0
  MSHFlexGrid1.ColWidth(0, 0) = 250
  MSHFlexGrid1.ColWidth(1, 0) = 1000
  MSHFlexGrid1.ColWidth(2, 0) = 3000
  
  'Banda 1
  MSHFlexGrid1.ColWidth(0, 1) = 250
  
  'Banda 2
  MSHFlexGrid1.ColWidth(2, 2) = 0
  
 MSHFlexGrid1.Refresh
 
End Sub

Private Sub Form_Load()
iniciar_conexao
End Sub

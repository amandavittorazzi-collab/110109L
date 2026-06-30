VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form FrmContLancamentos 
   Caption         =   "Cadastro de Lançamentos Contábeis"
   ClientHeight    =   6375
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11475
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmContLancamentos.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame Frame1 
      Height          =   5895
      Left            =   60
      TabIndex        =   0
      Top             =   420
      Width           =   11355
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10650
         TabIndex        =   57
         ToolTipText     =   "Efetivar"
         Top             =   4500
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AutoSize        =   1
         Picture         =   "FrmContLancamentos.frx":08CA
      End
      Begin TabDlg.SSTab TabNavegacao 
         Height          =   4275
         Left            =   90
         TabIndex        =   3
         Top             =   180
         Width           =   11085
         _ExtentX        =   19553
         _ExtentY        =   7541
         _Version        =   393216
         Tabs            =   2
         TabsPerRow      =   2
         TabHeight       =   520
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TabCaption(0)   =   "Cadastros"
         TabPicture(0)   =   "FrmContLancamentos.frx":11A4
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "LblSequencial"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).Control(1)=   "LblRegContabil"
         Tab(0).Control(1).Enabled=   0   'False
         Tab(0).Control(2)=   "LblRegContabilTit"
         Tab(0).Control(2).Enabled=   0   'False
         Tab(0).Control(3)=   "LblSistema"
         Tab(0).Control(3).Enabled=   0   'False
         Tab(0).Control(4)=   "LblCCustoCrediteDescricao"
         Tab(0).Control(4).Enabled=   0   'False
         Tab(0).Control(5)=   "Label3"
         Tab(0).Control(5).Enabled=   0   'False
         Tab(0).Control(6)=   "LblCCustoDebiteDescricao"
         Tab(0).Control(6).Enabled=   0   'False
         Tab(0).Control(7)=   "Label1"
         Tab(0).Control(7).Enabled=   0   'False
         Tab(0).Control(8)=   "LblRegistro"
         Tab(0).Control(8).Enabled=   0   'False
         Tab(0).Control(9)=   "LblData"
         Tab(0).Control(9).Enabled=   0   'False
         Tab(0).Control(10)=   "LblLote"
         Tab(0).Control(10).Enabled=   0   'False
         Tab(0).Control(11)=   "LblDebite"
         Tab(0).Control(11).Enabled=   0   'False
         Tab(0).Control(12)=   "LblDebiteDescricao"
         Tab(0).Control(12).Enabled=   0   'False
         Tab(0).Control(13)=   "LblCredite"
         Tab(0).Control(13).Enabled=   0   'False
         Tab(0).Control(14)=   "LblCrediteDescricao"
         Tab(0).Control(14).Enabled=   0   'False
         Tab(0).Control(15)=   "LblHistorico"
         Tab(0).Control(15).Enabled=   0   'False
         Tab(0).Control(16)=   "LblValor"
         Tab(0).Control(16).Enabled=   0   'False
         Tab(0).Control(17)=   "LblEfetivado"
         Tab(0).Control(17).Enabled=   0   'False
         Tab(0).Control(18)=   "LblRateio"
         Tab(0).Control(18).Enabled=   0   'False
         Tab(0).Control(19)=   "TxtCCustoCredite"
         Tab(0).Control(19).Enabled=   0   'False
         Tab(0).Control(20)=   "TxtCCustoDebite"
         Tab(0).Control(20).Enabled=   0   'False
         Tab(0).Control(21)=   "TxtRegistro"
         Tab(0).Control(21).Enabled=   0   'False
         Tab(0).Control(22)=   "TxtData"
         Tab(0).Control(22).Enabled=   0   'False
         Tab(0).Control(23)=   "TxtLote"
         Tab(0).Control(23).Enabled=   0   'False
         Tab(0).Control(24)=   "TxtDebite"
         Tab(0).Control(24).Enabled=   0   'False
         Tab(0).Control(25)=   "TxtCredite"
         Tab(0).Control(25).Enabled=   0   'False
         Tab(0).Control(26)=   "TxtHistoricoCodigo"
         Tab(0).Control(26).Enabled=   0   'False
         Tab(0).Control(27)=   "TxtHistorico"
         Tab(0).Control(27).Enabled=   0   'False
         Tab(0).Control(28)=   "TxtValor"
         Tab(0).Control(28).Enabled=   0   'False
         Tab(0).Control(29)=   "TxtEfetivado"
         Tab(0).Control(29).Enabled=   0   'False
         Tab(0).ControlCount=   30
         TabCaption(1)   =   "Dados Auxiliares"
         TabPicture(1)   =   "FrmContLancamentos.frx":11C0
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "LblReferencia"
         Tab(1).Control(0).Enabled=   0   'False
         Tab(1).Control(1)=   "LblOrigem"
         Tab(1).Control(1).Enabled=   0   'False
         Tab(1).Control(2)=   "LblOrigemDescricao"
         Tab(1).Control(2).Enabled=   0   'False
         Tab(1).Control(3)=   "LblDocumento"
         Tab(1).Control(3).Enabled=   0   'False
         Tab(1).Control(4)=   "LblCapprocesso"
         Tab(1).Control(4).Enabled=   0   'False
         Tab(1).Control(5)=   "LblReferenciatipo"
         Tab(1).Control(5).Enabled=   0   'False
         Tab(1).Control(6)=   "LblDocumentoespecie"
         Tab(1).Control(6).Enabled=   0   'False
         Tab(1).Control(7)=   "TxtReferencia"
         Tab(1).Control(7).Enabled=   0   'False
         Tab(1).Control(8)=   "TxtReferenciadesc"
         Tab(1).Control(8).Enabled=   0   'False
         Tab(1).Control(9)=   "TxtOrigem"
         Tab(1).Control(9).Enabled=   0   'False
         Tab(1).Control(10)=   "TxtDocumento"
         Tab(1).Control(10).Enabled=   0   'False
         Tab(1).Control(11)=   "TxtCapprocesso"
         Tab(1).Control(11).Enabled=   0   'False
         Tab(1).Control(12)=   "TxtReferenciatipo"
         Tab(1).Control(12).Enabled=   0   'False
         Tab(1).Control(13)=   "TxtDocumentoespecie"
         Tab(1).Control(13).Enabled=   0   'False
         Tab(1).ControlCount=   14
         Begin VB.TextBox TxtDocumentoespecie 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   -67300
            MaxLength       =   2
            TabIndex        =   40
            Top             =   2050
            Width           =   420
         End
         Begin VB.TextBox TxtReferenciatipo 
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   -73200
            MaxLength       =   20
            TabIndex        =   33
            Top             =   1350
            Width           =   2400
         End
         Begin VB.TextBox TxtCapprocesso 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   -73200
            MaxLength       =   9
            TabIndex        =   42
            Top             =   2400
            Width           =   1080
         End
         Begin VB.TextBox TxtDocumento 
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   -73200
            MaxLength       =   11
            TabIndex        =   38
            Top             =   2050
            Width           =   1320
         End
         Begin VB.TextBox TxtOrigem 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   -73200
            MaxLength       =   2
            TabIndex        =   35
            Top             =   1700
            Width           =   420
         End
         Begin VB.TextBox TxtReferenciadesc 
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   -72000
            MaxLength       =   30
            TabIndex        =   31
            Top             =   1000
            Width           =   5150
         End
         Begin VB.TextBox TxtReferencia 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   -73200
            MaxLength       =   10
            TabIndex        =   30
            Top             =   1000
            Width           =   1200
         End
         Begin VB.TextBox TxtEfetivado 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   8340
            Locked          =   -1  'True
            MaxLength       =   1
            TabIndex        =   28
            Top             =   3700
            Width           =   250
         End
         Begin VB.TextBox TxtValor 
            Alignment       =   1  'Right Justify
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Left            =   1800
            MaxLength       =   16
            TabIndex        =   26
            Top             =   3700
            Width           =   2500
         End
         Begin VB.TextBox TxtHistorico 
            Height          =   1455
            Left            =   1800
            MaxLength       =   512
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   24
            Top             =   2200
            Width           =   6800
         End
         Begin VB.TextBox TxtHistoricoCodigo 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1300
            MaxLength       =   4
            TabIndex        =   23
            Top             =   2200
            Width           =   480
         End
         Begin VB.TextBox TxtCredite 
            Alignment       =   2  'Center
            ForeColor       =   &H00000080&
            Height          =   315
            Left            =   1800
            MaxLength       =   7
            TabIndex        =   17
            Top             =   1500
            Width           =   840
         End
         Begin VB.TextBox TxtDebite 
            Alignment       =   2  'Center
            ForeColor       =   &H00800000&
            Height          =   315
            Left            =   1800
            MaxLength       =   7
            TabIndex        =   11
            Top             =   800
            Width           =   840
         End
         Begin VB.TextBox TxtLote 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   7680
            MaxLength       =   6
            TabIndex        =   9
            Top             =   450
            Width           =   920
         End
         Begin VB.TextBox TxtData 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   4785
            MaxLength       =   10
            TabIndex        =   7
            Top             =   450
            Width           =   1300
         End
         Begin VB.TextBox TxtRegistro 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1800
            MaxLength       =   10
            TabIndex        =   5
            Top             =   450
            Width           =   1500
         End
         Begin VB.TextBox TxtCCustoDebite 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1800
            MaxLength       =   7
            TabIndex        =   14
            Top             =   1150
            Width           =   840
         End
         Begin VB.TextBox TxtCCustoCredite 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1800
            MaxLength       =   7
            TabIndex        =   20
            Top             =   1850
            Width           =   840
         End
         Begin VB.Label LblDocumentoespecie 
            AutoSize        =   -1  'True
            Caption         =   "&Espécie :"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   -68100
            TabIndex        =   39
            Top             =   2050
            Width           =   660
         End
         Begin VB.Label LblReferenciatipo 
            AutoSize        =   -1  'True
            Caption         =   "&Tipo :"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   -74730
            TabIndex        =   32
            Top             =   1350
            Width           =   390
         End
         Begin VB.Label LblCapprocesso 
            AutoSize        =   -1  'True
            Caption         =   "&Processo :"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   -74730
            TabIndex        =   41
            Top             =   2400
            Width           =   780
         End
         Begin VB.Label LblDocumento 
            AutoSize        =   -1  'True
            Caption         =   "&Documento :"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   -74730
            TabIndex        =   37
            Top             =   2050
            Width           =   900
         End
         Begin VB.Label LblOrigemDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   -72780
            TabIndex        =   36
            Top             =   1700
            Width           =   5895
         End
         Begin VB.Label LblOrigem 
            AutoSize        =   -1  'True
            Caption         =   "&Origem :"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   -74730
            TabIndex        =   34
            Top             =   1700
            Width           =   600
         End
         Begin VB.Label LblReferencia 
            AutoSize        =   -1  'True
            Caption         =   "&Referência :"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   -74730
            TabIndex        =   29
            Top             =   1000
            Width           =   885
         End
         Begin VB.Label LblRateio 
            Alignment       =   2  'Center
            BackColor       =   &H00FFC0C0&
            Caption         =   "Lançamento Rateio"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   8900
            TabIndex        =   56
            Top             =   3840
            Visible         =   0   'False
            Width           =   1995
         End
         Begin VB.Label LblEfetivado 
            AutoSize        =   -1  'True
            Caption         =   "&Efetivado :"
            Height          =   210
            Left            =   7395
            TabIndex        =   27
            Top             =   3700
            Width           =   765
         End
         Begin VB.Label LblValor 
            AutoSize        =   -1  'True
            Caption         =   "&Valor :"
            Height          =   210
            Left            =   270
            TabIndex        =   25
            Top             =   3700
            Width           =   480
         End
         Begin VB.Label LblHistorico 
            Alignment       =   2  'Center
            AutoSize        =   -1  'True
            Caption         =   "&Histórico :"
            Height          =   210
            Left            =   270
            TabIndex        =   22
            Top             =   2200
            Width           =   735
         End
         Begin VB.Label LblCrediteDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            ForeColor       =   &H00000080&
            Height          =   315
            Left            =   2685
            TabIndex        =   18
            Top             =   1500
            Width           =   5895
         End
         Begin VB.Label LblCredite 
            AutoSize        =   -1  'True
            Caption         =   "&Credite-Conta :"
            Height          =   210
            Left            =   270
            TabIndex        =   16
            Top             =   1500
            Width           =   1080
         End
         Begin VB.Label LblDebiteDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            ForeColor       =   &H00800000&
            Height          =   315
            Left            =   2685
            TabIndex        =   12
            Top             =   800
            Width           =   5895
         End
         Begin VB.Label LblDebite 
            AutoSize        =   -1  'True
            Caption         =   "&Debite-Conta :"
            Height          =   210
            Left            =   270
            TabIndex        =   10
            Top             =   800
            Width           =   1020
         End
         Begin VB.Label LblLote 
            AutoSize        =   -1  'True
            Caption         =   "&Lote :"
            Height          =   210
            Left            =   7140
            TabIndex        =   8
            Top             =   450
            Width           =   405
         End
         Begin VB.Label LblData 
            AutoSize        =   -1  'True
            Caption         =   "&Data :"
            Height          =   210
            Left            =   4185
            TabIndex        =   6
            Top             =   450
            Width           =   420
         End
         Begin VB.Label LblRegistro 
            AutoSize        =   -1  'True
            Caption         =   "&Registro :"
            Height          =   210
            Left            =   270
            TabIndex        =   4
            Top             =   450
            Width           =   690
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "&Debite-C.Custo :"
            Height          =   210
            Left            =   270
            TabIndex        =   13
            Top             =   1150
            Width           =   1170
         End
         Begin VB.Label LblCCustoDebiteDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   2685
            TabIndex        =   15
            Top             =   1150
            Width           =   5895
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "Credite-C.Custo :"
            Height          =   210
            Left            =   270
            TabIndex        =   19
            Top             =   1850
            Width           =   1230
         End
         Begin VB.Label LblCCustoCrediteDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   2685
            TabIndex        =   21
            Top             =   1850
            Width           =   5895
         End
         Begin VB.Label LblSistema 
            Alignment       =   2  'Center
            BackColor       =   &H0000FFFF&
            Caption         =   "LblSistema"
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
            Left            =   8900
            TabIndex        =   55
            ToolTipText     =   "Duplo Click para Localizar o Documento"
            Top             =   1395
            Visible         =   0   'False
            Width           =   1995
         End
         Begin VB.Label LblRegContabilTit 
            Alignment       =   2  'Center
            BackColor       =   &H00C00000&
            Caption         =   "Registro Contabil"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   285
            Left            =   8900
            TabIndex        =   54
            Top             =   1995
            Visible         =   0   'False
            Width           =   1995
         End
         Begin VB.Label LblRegContabil 
            Alignment       =   2  'Center
            BackColor       =   &H000000FF&
            Caption         =   "LblRegContabil"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   255
            Left            =   8900
            TabIndex        =   53
            Top             =   2265
            Visible         =   0   'False
            Width           =   1995
         End
         Begin VB.Label LblSequencial 
            Alignment       =   2  'Center
            BackColor       =   &H0000C000&
            Caption         =   "LblSequencial"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   255
            Left            =   8900
            TabIndex        =   52
            ToolTipText     =   "Duplo Click para Localizar o Documento"
            Top             =   1665
            Visible         =   0   'False
            Width           =   1995
         End
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   1
         Top             =   5100
         Width           =   11115
         _Version        =   65536
         _ExtentX        =   19288
         _ExtentY        =   873
         _StockProps     =   78
         Caption         =   "&Gravar"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelWidth      =   5
      End
      Begin Threed.SSCommand Primeiro 
         Height          =   360
         Left            =   240
         TabIndex        =   2
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AutoSize        =   2
         Picture         =   "FrmContLancamentos.frx":11DC
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   43
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AutoSize        =   2
         Picture         =   "FrmContLancamentos.frx":192E
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   44
         Top             =   5160
         Width           =   2955
         _ExtentX        =   5212
         _ExtentY        =   688
         _Version        =   393216
         TickStyle       =   3
      End
      Begin Threed.SSCommand Proximo 
         Height          =   360
         Left            =   4020
         TabIndex        =   45
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AutoSize        =   2
         Picture         =   "FrmContLancamentos.frx":2080
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   46
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AutoSize        =   2
         Picture         =   "FrmContLancamentos.frx":27D2
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   47
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "FrmContLancamentos.frx":2F24
      End
      Begin VB.OptionButton OptRegistro 
         Caption         =   "Registro"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   5535
         TabIndex        =   48
         Top             =   5220
         Value           =   -1  'True
         Width           =   1200
      End
      Begin VB.OptionButton OptData 
         Caption         =   "Data"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   7360
         TabIndex        =   49
         Top             =   5220
         Width           =   1200
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10920
         Top             =   5580
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   348160
         WindowControlBox=   -1  'True
         WindowMaxButton =   -1  'True
         WindowMinButton =   -1  'True
         WindowState     =   2
         PrintFileLinesPerPage=   60
         WindowShowPrintSetupBtn=   -1  'True
      End
      Begin MSComctlLib.ImageList ImlOpcoes 
         Left            =   30
         Top             =   5580
         _ExtentX        =   1005
         _ExtentY        =   1005
         BackColor       =   -2147483643
         ImageWidth      =   16
         ImageHeight     =   16
         MaskColor       =   12632256
         _Version        =   393216
         BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
            NumListImages   =   8
            BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContLancamentos.frx":34BE
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContLancamentos.frx":37DA
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContLancamentos.frx":3AF6
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContLancamentos.frx":3E12
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContLancamentos.frx":46EE
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContLancamentos.frx":4A0A
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContLancamentos.frx":4E5E
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContLancamentos.frx":52B2
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin VB.OptionButton OptLote 
         Caption         =   "Lote"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   8940
         TabIndex        =   50
         Top             =   5220
         Width           =   1200
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   51
      Top             =   0
      Width           =   11475
      _ExtentX        =   20241
      _ExtentY        =   635
      ButtonWidth     =   609
      ButtonHeight    =   582
      Appearance      =   1
      Style           =   1
      ImageList       =   "ImlOpcoes"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   9
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdIncluir"
            Object.ToolTipText     =   "Incluir"
            ImageIndex      =   1
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdExcluir"
            Object.ToolTipText     =   "Excluir"
            ImageIndex      =   2
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdAlterar"
            Object.ToolTipText     =   "Alterar"
            ImageIndex      =   3
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdVerificar"
            Object.ToolTipText     =   "Verificar"
            ImageIndex      =   4
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdConsultar"
            Object.ToolTipText     =   "Consultar"
            ImageIndex      =   5
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdGrid"
            Object.ToolTipText     =   "Grid"
            ImageIndex      =   6
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdListar"
            Object.ToolTipText     =   "Listar"
            ImageIndex      =   7
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdSair"
            Object.ToolTipText     =   "Sair"
            ImageIndex      =   8
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
End
Attribute VB_Name = "FrmContLancamentos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A
Dim Opcao As String
Dim TblContLancamento As Recordset
Dim TblContLancamentoAux As Recordset
Dim Registro As String
Dim DebiteAnterior As String
Dim CrediteAnterior As String
Dim CCustoDebiteAnterior As String
Dim CCustoCrediteAnterior As String
Dim ValorAnterior As String
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Ativa_Botao
End Sub
Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1).Text = Me.Caption
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub Frame1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1).Text = Me.Caption
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub Ativa_Botao()
    Opcao = ""
    MensStatusBar ""
    CmdAtualizar.Visible = False
    TlbOpcoes.Buttons(1).Enabled = True
    TlbOpcoes.Buttons(2).Enabled = True
    TlbOpcoes.Buttons(3).Enabled = True
    TlbOpcoes.Buttons(4).Enabled = True
    TlbOpcoes.Buttons(5).Enabled = True
    TlbOpcoes.Buttons(6).Enabled = True
    TlbOpcoes.Buttons(7).Enabled = True
    TlbOpcoes.Buttons(9).Enabled = True
    Gravar.Caption = ""
    Gravar.Visible = True
    Gravar.Enabled = False
    Gravar.Enabled = False
    Primeiro.Visible = False
    Anterior.Visible = False
    Proximo.Visible = False
    Ultimo.Visible = False
    Navega.Visible = False
    OptRegistro.Visible = False
    OptData.Visible = False
    OptLote.Visible = False
    OptRegistro.Value = False
    OptData.Value = False
    OptLote.Value = False
    Limpa_Campos
    Desativa_Campos
End Sub
Private Sub Desativa_Botao()
    TlbOpcoes.Buttons(1).Enabled = False
    TlbOpcoes.Buttons(2).Enabled = False
    TlbOpcoes.Buttons(3).Enabled = False
    TlbOpcoes.Buttons(4).Enabled = False
    TlbOpcoes.Buttons(5).Enabled = False
    TlbOpcoes.Buttons(6).Enabled = False
    TlbOpcoes.Buttons(7).Enabled = False
    TlbOpcoes.Buttons(9).Enabled = False
    Ativa_Campos
End Sub
Private Sub Ativa_Campos()
    TxtRegistro.Enabled = True
    TxtData.Enabled = True
    TxtLote.Enabled = True
    TxtDebite.Enabled = True
    TxtCcustodebite.Enabled = True
    TxtCredite.Enabled = True
    TxtCcustocredite.Enabled = True
    TxtHistoricocodigo.Enabled = True
    TxtHistorico.Enabled = True
    TxtValor.Enabled = True
    TxtEfetivado.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtRegistro.Enabled = False
    TxtData.Enabled = False
    TxtLote.Enabled = False
    TxtDebite.Enabled = False
    TxtCcustodebite.Enabled = False
    TxtCredite.Enabled = False
    TxtCcustocredite.Enabled = False
    TxtHistoricocodigo.Enabled = False
    TxtHistorico.Enabled = False
    TxtValor.Enabled = False
    TxtEfetivado.Enabled = False
End Sub
Private Sub Ler_Tabela()
    Limpa_Campos
    SQL = "SELECT * FROM ContLancamento WHERE Registro = " + AspTip + TblContLancamento("Registro") + AspTip
    SQL = SQL + " AND Empresa = " + AspTip + TblWorkEmp("Empresa") + AspTip
    Set TblContLancamentoAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblContLancamentoAux("Registro"))) Then TxtRegistro.Text = Trim(TblContLancamentoAux("Registro")) Else TxtRegistro.Text = ""
    If Not (IsNull(TblContLancamentoAux("Data"))) Then TxtData.Text = Trim(TblContLancamentoAux("Data")) Else TxtData.Text = ""
    If Not (IsNull(TblContLancamentoAux("Lote"))) Then TxtLote.Text = Trim(TblContLancamentoAux("Lote")) Else TxtLote.Text = ""
    If Not (IsNull(TblContLancamentoAux("Debite"))) Then TxtDebite.Text = Trim(TblContLancamentoAux("Debite")) Else TxtDebite.Text = ""
    If Not (IsNull(TblContLancamentoAux("CCustoDebite"))) Then TxtCcustodebite.Text = Trim(TblContLancamentoAux("CCustoDebite")) Else TxtCcustodebite.Text = ""
    If Not (IsNull(TblContLancamentoAux("Credite"))) Then TxtCredite.Text = Trim(TblContLancamentoAux("Credite")) Else TxtCredite.Text = ""
    If Not (IsNull(TblContLancamentoAux("CCustoCredite"))) Then TxtCcustocredite.Text = Trim(TblContLancamentoAux("CCustoCredite")) Else TxtCcustocredite.Text = ""
    If Not (IsNull(TblContLancamentoAux("HistoricoCodigo"))) Then TxtHistoricocodigo.Text = Trim(TblContLancamentoAux("HistoricoCodigo")) Else TxtHistoricocodigo.Text = ""
    If Not (IsNull(TblContLancamentoAux("Historico"))) Then TxtHistorico.Text = Trim(TblContLancamentoAux("Historico")) Else TxtHistorico.Text = ""
    If Not (IsNull(TblContLancamentoAux("Valor"))) Then
        MascTip = "999999999999#,##": MascCpo = MascVal(TblContLancamentoAux("Valor")): Mascara: TxtValor.Text = MascRet
    End If
    If Not (IsNull(TblContLancamentoAux("Efetivado"))) Then TxtEfetivado.Text = Trim(TblContLancamentoAux("Efetivado")) Else TxtEfetivado.Text = ""
    DescricaoDebite
    DescricaoCredite
    DescricaoCcustodebite
    DescricaoCcustocredite
    DescricaoHistoricocodigo
    Registro = TxtRegistro.Text
    If Not (IsNull(TblContLancamentoAux("Sistema"))) Then
        LblSistema.Visible = True
        LblSistema.Caption = TblContLancamentoAux("Sistema")
    End If
    If Not (IsNull(TblContLancamentoAux("Sequencial"))) Then
        LblSequencial.Visible = True
        LblSequencial.Caption = TblContLancamentoAux("Sequencial")
    End If
    If Not (IsNull(TblContLancamentoAux("RegContabil"))) Then
        LblRegContabilTit.Visible = True
        LblRegContabil.Visible = True: LblRegContabil.Caption = TblContLancamentoAux("RegContabil")
    End If
    If Not (IsNull(TblContLancamentoAux("Rateio"))) Then
       LblRateio.Visible = True
    Else
       LblRateio.Visible = False
    End If
    DebiteAnterior = TxtDebite
    CrediteAnterior = TxtCredite
    CCustoDebiteAnterior = TxtCcustodebite
    CCustoCrediteAnterior = TxtCcustocredite
    ValorAnterior = TxtValor
End Sub
Private Sub Gravar_Tabela()
    Dim Mult As Boolean
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    NCpo = 0
    NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = TblWorkEmp("Empresa"): CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = TxtRegistro: CpoMas(NCpo) = "##########"
    NCpo = NCpo + 1: Cpo(NCpo) = "Data": CpoTxt(NCpo) = TxtData: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Lote": CpoTxt(NCpo) = TxtLote: CpoMas(NCpo) = "######"
    NCpo = NCpo + 1: Cpo(NCpo) = "Debite": CpoTxt(NCpo) = TxtDebite: CpoMas(NCpo) = "#####-#"
    NCpo = NCpo + 1: Cpo(NCpo) = "CCustoDebite": CpoTxt(NCpo) = TxtCcustodebite: CpoMas(NCpo) = "#####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Credite": CpoTxt(NCpo) = TxtCredite: CpoMas(NCpo) = "#####-#"
    NCpo = NCpo + 1: Cpo(NCpo) = "CCustoCredite": CpoTxt(NCpo) = TxtCcustocredite: CpoMas(NCpo) = "#####"
    NCpo = NCpo + 1: Cpo(NCpo) = "HistoricoCodigo": CpoTxt(NCpo) = TxtHistoricocodigo: CpoMas(NCpo) = "####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Historico": CpoTxt(NCpo) = TxtHistorico: CpoMas(NCpo) = "A512"
    NCpo = NCpo + 1: Cpo(NCpo) = "Valor": CpoTxt(NCpo) = TxtValor: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Efetivado": CpoTxt(NCpo) = TxtEfetivado: CpoMas(NCpo) = "A1"
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
       '**************************************************
        SQL = "DELETE FROM ContLancamento WHERE Registro=" + AspTip + TxtRegistro.Text + AspTip
        SQL = SQL + " AND Empresa = " + AspTip + TblWorkEmp("Empresa") + AspTip
        AbreTabela.SqlSELECT (SQL)
       '**************************************************
        SQL = "SELECT COUNT(*) FROM ContLancamento "
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " RegContabil = " + AspTip + LblRegContabil + AspTip + Chr(13)
        SQL = SQL + " AND Empresa = " + AspTip + TblWorkEmp("Empresa") + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        Qtd = TblCons(0) - 1
        Set TblCons = Nothing
        If Qtd > 0 Then
           Msg = MsgBox("Existem " + CStr(Qtd) + " vinculado além deste... " + Chr(13) + "Deseja exclui-los também ???", vbQuestion + vbYesNo + vbDefaultButton2, "Atenção!")
           If Msg = vbYes Then
                SQL = "DELETE ContLancamento " + Chr(13)
                SQL = SQL + " WHERE " + Chr(13)
                SQL = SQL + " RegContabil = " + AspTip + LblRegContabil + AspTip + Chr(13)
                SQL = SQL + " AND Empresa = " + AspTip + TblWorkEmp("Empresa") + AspTip
                AbreTabela.SqlSELECT (SQL)
                Exit Sub
           End If
       End If
       '**************************************************
        Screen.MousePointer = 0
        If LblSistema = "GEMS" Then
                Msg = MsgBox("Desmarcar a GEMS " + LblSequencial + " para carregar novamente ???", vbQuestion + vbYesNo + vbDefaultButton1, "Atenção!")
                If Msg = vbYes Then
                    SQL = "UPDATE EstGems SET" + Chr(13)
                    SQL = SQL + " RegContabil = NULL" + Chr(13)
                    SQL = SQL + " WHERE" + Chr(13)
                    SQL = SQL + " Registro =  " + AspTip + LblSequencial + AspTip + Chr(13)
                    SQL = SQL + " AND Empresa = " + AspTip + TblWorkEmp("Empresa") + AspTip
                    AbreTabela.SqlSELECT (SQL)
                End If
        End If
        If LblSistema = "FINANCEIRO" Then
                Msg = MsgBox("Desmarcar o FINANCEIRO " + LblSequencial + " para carregar novamente ???", vbQuestion + vbYesNo + vbDefaultButton1, "Atenção!")
                If Msg = vbYes Then
                    SQL = "UPDATE FinMovimento SET" + Chr(13)
                    SQL = SQL + " RegContabil = NULL" + Chr(13)
                    SQL = SQL + " WHERE" + Chr(13)
                    SQL = SQL + " Registro =  " + AspTip + LblSequencial + AspTip + Chr(13)
                    SQL = SQL + " AND Empresa = " + AspTip + TblWorkEmp("Empresa") + AspTip
                    AbreTabela.SqlSELECT (SQL)
                End If
        End If
        Exit Sub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
      '  Arquivo.BeginTrans
       '******************* MULTIUSUARIO *****************
        SQL = "SELECT Max(Registro) FROM ContLancamento"
        SQL = SQL + " WHERE Empresa = " + AspTip + TblWorkEmp("Empresa") + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        MaxRegistro = 0
        If Not (TblCons.EOF) Then MaxRegistro = TblCons(0)
        Set TblCons = Nothing
       '**************************************************
        Mult = False
10
        SQL = "SELECT * FROM ContLancamento WHERE Registro = " + AspTip + TxtRegistro.Text + AspTip
        SQL = SQL + " AND Empresa = " + AspTip + TblWorkEmp("Empresa") + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Set TblCons = Nothing
            Mult = True
            If Val(TxtRegistro.Text) < Val(MaxRegistro) Then TxtRegistro.Text = MaxRegistro: GoTo 10
            TxtRegistro.Text = CStr(Val(TxtRegistro.Text) + 1)
            MascTip = "##########": MascCpo = TxtRegistro.Text: Mascara: TxtRegistro.Text = MascRet
            CpoTxt(2) = TxtRegistro.Text
            GoTo 10
        End If
        Set TblCons = Nothing
        SQL = "INSERT INTO ContLancamento(" + Chr(13)
        CpoOk = False
        For A = 1 To NCpo
            If Trim(CpoTxt(A)) <> "" Then
                If CpoOk = True Then SQL = SQL + " , " + Chr(13)
                CpoOk = True
                SQL = SQL + Cpo(A)
            End If
        Next A
        SQL = SQL + " )" + Chr(13)
        SQL = SQL + "VALUES( " + Chr(13)
        CpoOk = False
        For A = 1 To NCpo
            If Trim(CpoTxt(A)) <> "" Then
                If CpoOk = True Then SQL = SQL + " , " + Chr(13)
                CpoOk = True
                If Not (Left(CpoMas(A), 1) = "A" Or CpoMas(A) = "##/##/####") Then
                    MascTip = CpoMas(A): MascCpo = CpoTxt(A): Mascara
                    CpoDad = AspTip + Trim(MascRet) + AspTip
                    SQL = SQL + CpoDad
                End If
                If Left(CpoMas(A), 1) = "A" Then
                    CpoTxt(A) = Left(CpoTxt(A), Val(Mid(CpoMas(A), 2)))
                    CpoDad = AspTip + CpoTxt(A) + AspTip
                    SQL = SQL + CpoDad
                End If
                If CpoMas(A) = "##/##/####" Then
                    MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CpoTxt(A): Mascara
                    CpoDad = MascRetSql
                    SQL = SQL + CpoDad
                End If
            End If
        Next A
        SQL = SQL + " )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        If Mult = True Then MsgBox "Código Alterado ...", vbExclamation, "Atenção"
        Exit Sub
    End If
    If Opcao <> "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE ContLancamento SET " + Chr(13)
        For A = 1 To NCpo
            If Trim(CpoTxt(A)) <> "" Then
                If Not (Left(CpoMas(A), 1) = "A" Or CpoMas(A) = "##/##/####") Then
                    MascTip = CpoMas(A): MascCpo = CpoTxt(A): Mascara
                    CpoDad = AspTip + MascRet + AspTip
                End If
                If Left(CpoMas(A), 1) = "A" Then
                    CpoTxt(A) = Left(CpoTxt(A), Val(Mid(CpoMas(A), 2)))
                    CpoDad = AspTip + Trim(CpoTxt(A)) + AspTip
                End If
                If CpoMas(A) = "##/##/####" Then
                    MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CpoTxt(A): Mascara
                    CpoDad = MascRetSql
                End If
                If A <> NCpo Then
                    SQL = SQL + Cpo(A) + " = " + CpoDad + " ," + Chr(13)
                Else
                    SQL = SQL + Cpo(A) + " = " + CpoDad
                End If
            Else
                If A <> NCpo Then
                    SQL = SQL + Cpo(A) + " = NULL , " + Chr(13)
                Else
                    SQL = SQL + Cpo(A) + " = NULL"
                End If
            End If
        Next A
        SQL = SQL + Chr(13) + "WHERE Registro=" + AspTip + Registro + AspTip
        SQL = SQL + " AND Empresa = " + AspTip + TblWorkEmp("Empresa") + AspTip
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
    End If
End Sub
Private Sub Limpa_Campos()
    LblSequencial.Visible = False
    LblSistema.Visible = False
    LblRegContabil.Visible = False
    LblRegContabilTit.Visible = False
    TxtRegistro.Text = ""
    TxtData.Text = ""
    TxtLote.Text = ""
    TxtDebite.Text = ""
    TxtCcustodebite.Text = ""
    TxtCredite.Text = ""
    TxtCcustocredite.Text = ""
    TxtHistoricocodigo.Text = ""
    TxtHistorico.Text = ""
    TxtValor.Text = ""
    TxtEfetivado.Text = ""
    LblDebiteDescricao.Caption = ""
    LblCcustodebiteDescricao.Caption = ""
    LblCrediteDescricao.Caption = ""
    LblCcustocrediteDescricao.Caption = ""
    FocoPoint = False
    TxtRegistro.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
    If TxtRegistro.Text = "" Then TxtRegistro.SetFocus: Exit Sub
    If TxtData.Text = "" Then TxtData.SetFocus: Exit Sub
    If TxtLote.Text = "" Then TxtLote.SetFocus: Exit Sub
    If TxtHistoricocodigo.Text <> "0001" Then
        If TxtDebite.Text = "" Then TxtDebite.SetFocus: Exit Sub
        If TxtCredite.Text = "" Then TxtCredite.SetFocus: Exit Sub
    End If
   '******************************************************
    If TxtDebite.Text = "" Then TxtDebite = "00000-0"
    If TxtCredite.Text = "" Then TxtCredite = "00000-0"
   '******************************************************
    If TxtCcustodebite.Text = "" Then TxtCcustodebite = "00000"
    If TxtCcustocredite.Text = "" Then TxtCcustocredite = "00000"
   '******************************************************
    If TxtHistorico.Text <> "" And TxtHistoricocodigo.Text = "" Then TxtHistoricocodigo.Text = "0000"
    If TxtHistoricocodigo.Text = "" Then TxtHistoricocodigo.SetFocus: Exit Sub
    If TxtHistorico.Text = "" Then TxtHistorico.SetFocus: Exit Sub
    If TxtValor.Text = "" Then TxtValor.SetFocus: Exit Sub
    If MascVal(TxtValor.Text) = 0 Then TxtValor.SetFocus: Exit Sub
   'If TxtEfetivado.Text = "" Then TxtEfetivado.SetFocus: Exit Sub
    If Opcao <> "C" Then
        Gravar.Enabled = True
        Gravar.SetFocus
    End If
End Sub
Private Sub TlbOpcoes_ButtonClick(ByVal Button As MSComctlLib.Button)
    If Button.Key = "CmdIncluir" Then
        Opcao = "I"
        Desativa_Botao
        Gravar.Caption = "&Incluir"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtRegistro.SetFocus
    End If
    If Button.Key = "CmdExcluir" Then
        Opcao = "E"
        Desativa_Botao
        Gravar.Caption = "&Excluir"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtRegistro.SetFocus
    End If
    If Button.Key = "CmdAlterar" Then
        Opcao = "A"
        Desativa_Botao
        Gravar.Caption = "&Alterar"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtRegistro.SetFocus
    End If
    If Button.Key = "CmdVerificar" Then
        Opcao = "V"
        Desativa_Botao
        Gravar.Caption = "&Ok"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtRegistro.SetFocus
    End If
    If Button.Key = "CmdConsultar" Then
        CmdAtualizar.Visible = True
        Opcao = "C"
        Desativa_Botao
        Gravar.Visible = False
        Primeiro.Visible = True
        Anterior.Visible = True
        Proximo.Visible = True
        Ultimo.Visible = True
        OptRegistro.Visible = True
        OptData.Visible = True
        OptLote.Visible = True
        Navega.Visible = True
        OptRegistro.SetFocus
    End If
    If Button.Key = "CmdListar" Then
        Me.Show
        FrmContLancamentoRel.Show
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridContLancamento.Show
    End If
    If Button.Key = "CmdSair" Then
        Unload Me
    End If
End Sub
Private Sub CmdAtualizar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    FocoPoint = True
End Sub
Private Sub CmdAtualizar_Click()
    Msg = MsgBox("Deseja validar suas alterações feitas nesta consulta ???", vbQuestion + vbYesNo, "Atenção!")
    If Msg = vbYes Then
        If Registro <> TxtRegistro.Text Then
            SQL = "SELECT Registro FROM ContLancamento Where Registro = " + AspTip + TxtRegistro.Text + AspTip
            SQL = SQL + " AND Empresa = " + AspTip + TblWorkEmp("Empresa") + AspTip
            Set TblContLancamento = AbreTabela.SqlSELECT(SQL)
            If Not (TblContLancamento.EOF) Then
                MsgBox "Já Cadastrado", vbInformation, "Atenção"
                TxtRegistro.SetFocus
                Exit Sub
            End If
            Msg = MsgBox("Será feita a alteração em uma CHAVE PRIMÁRIA que" + Chr(13) + "PODERÁ INTERFERIR nos RELACIONAMENTOS do Sistema ..." + Chr(13) + Chr(13) + "Deseja validar mesmo assim  ???", vbQuestion + vbYesNo + vbDefaultButton2, "Atenção!")
            If Msg = vbNo Then
                Proximo.SetFocus
                Exit Sub
            End If
        End If
        Gravar_Tabela
    End If
    'OptRegistro_Click
    Proximo.SetFocus
    Exit Sub
End Sub
Private Sub Gravar_Click()
    If Opcao = "V" Then
        Limpa_Campos
        GoTo 10
    End If
    Gravar_Tabela
    If Opcao <> "I" Then
        Limpa_Campos
    Else
       'TxtRegistro.Text = ""
       'TxtData.Text = ""
       'TxtLote.Text = ""
    '   TxtDebite.Text = ""
    '   TxtCCustoDebite.Text = ""
    '   TxtCredite.Text = ""
    '   TxtCCustoCredite.Text = ""
    '   If TxtHistoricoCodigo.Text <> "0001" Then
    '       TxtHistoricoCodigo.Text = ""
    '       TxtHistorico.Text = ""
    '   End If
        TxtValor.Text = ""
    '   TxtEfetivado.Text = ""
    '   LblDebiteDescricao.Caption = ""
    '   LblCCustoDebiteDescricao.Caption = ""
    '   LblCrediteDescricao.Caption = ""
    '   LblCCustoCrediteDescricao.Caption = ""
    End If
10
    Gravar.Enabled = False
    TxtRegistro.SetFocus
End Sub
Private Sub Gravar_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub Primeiro_Click()
    On Error GoTo 10
    TblContLancamento.MoveFirst
    Ler_Tabela
    Navega.Value = 0
10
End Sub
Private Sub Primeiro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub Anterior_Click()
    If TblContLancamento.BOF Then Exit Sub
    TblContLancamento.MovePrevious
    If TblContLancamento.BOF Then Exit Sub
    Ler_Tabela
    NavegaPosicao -1
End Sub
Private Sub Anterior_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub Proximo_Click()
    If TblContLancamento.EOF Then Exit Sub
    TblContLancamento.MoveNext
    If TblContLancamento.EOF Then Exit Sub
    Ler_Tabela
    NavegaPosicao 1
End Sub
Private Sub Proximo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub Ultimo_Click()
    On Error GoTo 10
    TblContLancamento.MoveLast
    Ler_Tabela
    Navega.Value = Navega.Max
10
End Sub
Private Sub Ultimo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub NavegaPosicao(Optional Valor As Integer = 0)
    On Error Resume Next
    If Navega.Value + Valor >= 0 Or Navega.Value + Valor <= Navega.Max Then
        Navega.SelStart = Navega.Value + Valor
    End If
    Navega.SelStart = TblContLancamento.AbsolutePosition
End Sub
Private Sub Navega_Change()
    NavegaPosicao
End Sub
Private Sub Navega_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub Navega_Scroll()
    On Error GoTo 10
    TblContLancamento.MoveFirst
    TblContLancamento.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
10
End Sub
Private Sub OptRegistro_Click()
    Screen.MousePointer = vbHourglass
    On Error Resume Next
    Navega.Min = 1
    SQL = "SELECT Count(*) FROM ContLancamento"
    SQL = SQL + " WHERE Empresa = " + AspTip + TblWorkEmp("Empresa") + AspTip
   '******************************************************
    DataIni = "01/" + Format(CDate(TblWorkEmp("Data")), "MM/YYYY")
    MaxData = Format(CDate(TblWorkEmp("Data")), "DD/MM/YYYY")
    For A = 1 To 31
        If Format(CDate(TblWorkEmp("Data") + A), "MMYY") <> Format(CDate(TblWorkEmp("Data")), "MMYY") Then Exit For
        MaxData = Format(CDate(TblWorkEmp("Data") + A), "DD/MM/YYYY")
    Next A
    MascTip = "##/##/####": MascCpo = MaxData: Mascara: DataFin = MascRet
   '******************************************************
    SQL = SQL + "AND " + Chr(13)
    MascTip = "##/##/####": MascCpo = DataIni: Mascara
    SQL = SQL + " Data BETWEEN " + MascRetSql + " AND "
    MascTip = "##/##/####": MascCpo = DataFin: Mascara
    SQL = SQL + MascRetSql
   '******************************************************
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
   '******************************************************
    SQL = "SELECT Registro FROM ContLancamento "
    SQL = SQL + " WHERE Empresa = " + AspTip + TblWorkEmp("Empresa") + AspTip
   '******************************************************
    DataIni = "01/" + Format(CDate(TblWorkEmp("Data")), "MM/YYYY")
    MaxData = Format(CDate(TblWorkEmp("Data")), "DD/MM/YYYY")
    For A = 1 To 31
        If Format(CDate(TblWorkEmp("Data") + A), "MMYY") <> Format(CDate(TblWorkEmp("Data")), "MMYY") Then Exit For
        MaxData = Format(CDate(TblWorkEmp("Data") + A), "DD/MM/YYYY")
    Next A
    MascTip = "##/##/####": MascCpo = MaxData: Mascara: DataFin = MascRet
   '******************************************************
    SQL = SQL + "AND " + Chr(13)
    MascTip = "##/##/####": MascCpo = DataIni: Mascara
    SQL = SQL + " Data BETWEEN " + MascRetSql + " AND "
    MascTip = "##/##/####": MascCpo = DataFin: Mascara
    SQL = SQL + MascRetSql
   '******************************************************
    SQL = SQL + " ORDER BY Registro"
    Set TblContLancamento = AbreTabela.SqlSELECT(SQL)
    TblContLancamento.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptRegistro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub OptData_Click()
    Screen.MousePointer = vbHourglass
    On Error Resume Next
    Navega.Min = 1
    SQL = "SELECT Count(*) FROM ContLancamento"
    SQL = SQL + " WHERE Empresa = " + AspTip + TblWorkEmp("Empresa") + AspTip
   '******************************************************
    DataIni = "01/" + Format(CDate(TblWorkEmp("Data")), "MM/YYYY")
    MaxData = Format(CDate(TblWorkEmp("Data")), "DD/MM/YYYY")
    For A = 1 To 31
        If Format(CDate(TblWorkEmp("Data") + A), "MMYY") <> Format(CDate(TblWorkEmp("Data")), "MMYY") Then Exit For
        MaxData = Format(CDate(TblWorkEmp("Data") + A), "DD/MM/YYYY")
    Next A
    MascTip = "##/##/####": MascCpo = MaxData: Mascara: DataFin = MascRet
   '******************************************************
    SQL = SQL + "AND " + Chr(13)
    MascTip = "##/##/####": MascCpo = DataIni: Mascara
    SQL = SQL + " Data BETWEEN " + MascRetSql + " AND "
    MascTip = "##/##/####": MascCpo = DataFin: Mascara
    SQL = SQL + MascRetSql
   '******************************************************
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
   '******************************************************
    SQL = "SELECT Registro FROM ContLancamento "
    SQL = SQL + " WHERE Empresa = " + AspTip + TblWorkEmp("Empresa") + AspTip
   '******************************************************
    DataIni = "01/" + Format(CDate(TblWorkEmp("Data")), "MM/YYYY")
    MaxData = Format(CDate(TblWorkEmp("Data")), "DD/MM/YYYY")
    For A = 1 To 31
        If Format(CDate(TblWorkEmp("Data") + A), "MMYY") <> Format(CDate(TblWorkEmp("Data")), "MMYY") Then Exit For
        MaxData = Format(CDate(TblWorkEmp("Data") + A), "DD/MM/YYYY")
    Next A
    MascTip = "##/##/####": MascCpo = MaxData: Mascara: DataFin = MascRet
   '******************************************************
    SQL = SQL + "AND " + Chr(13)
    MascTip = "##/##/####": MascCpo = DataIni: Mascara
    SQL = SQL + " Data BETWEEN " + MascRetSql + " AND "
    MascTip = "##/##/####": MascCpo = DataFin: Mascara
    SQL = SQL + MascRetSql
   '******************************************************
    SQL = SQL + " ORDER BY Data"
    Set TblContLancamento = AbreTabela.SqlSELECT(SQL)
    TblContLancamento.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptData_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub OptLote_Click()
    Screen.MousePointer = vbHourglass
    On Error Resume Next
    Navega.Min = 1
    SQL = "SELECT Count(*) FROM ContLancamento"
    SQL = SQL + " WHERE Empresa = " + AspTip + TblWorkEmp("Empresa") + AspTip
   '******************************************************
    DataIni = "01/" + Format(CDate(TblWorkEmp("Data")), "MM/YYYY")
    MaxData = Format(CDate(TblWorkEmp("Data")), "DD/MM/YYYY")
    For A = 1 To 31
        If Format(CDate(TblWorkEmp("Data") + A), "MMYY") <> Format(CDate(TblWorkEmp("Data")), "MMYY") Then Exit For
        MaxData = Format(CDate(TblWorkEmp("Data") + A), "DD/MM/YYYY")
    Next A
    MascTip = "##/##/####": MascCpo = MaxData: Mascara: DataFin = MascRet
   '******************************************************
    SQL = SQL + "AND " + Chr(13)
    MascTip = "##/##/####": MascCpo = DataIni: Mascara
    SQL = SQL + " Data BETWEEN " + MascRetSql + " AND "
    MascTip = "##/##/####": MascCpo = DataFin: Mascara
    SQL = SQL + MascRetSql
   '******************************************************
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
   '******************************************************
    SQL = "SELECT Registro FROM ContLancamento "
    SQL = SQL + " WHERE Empresa = " + AspTip + TblWorkEmp("Empresa") + AspTip
   '******************************************************
    DataIni = "01/" + Format(CDate(TblWorkEmp("Data")), "MM/YYYY")
    MaxData = Format(CDate(TblWorkEmp("Data")), "DD/MM/YYYY")
    For A = 1 To 31
        If Format(CDate(TblWorkEmp("Data") + A), "MMYY") <> Format(CDate(TblWorkEmp("Data")), "MMYY") Then Exit For
        MaxData = Format(CDate(TblWorkEmp("Data") + A), "DD/MM/YYYY")
    Next A
    MascTip = "##/##/####": MascCpo = MaxData: Mascara: DataFin = MascRet
   '******************************************************
    SQL = SQL + "AND " + Chr(13)
    MascTip = "##/##/####": MascCpo = DataIni: Mascara
    SQL = SQL + " Data BETWEEN " + MascRetSql + " AND "
    MascTip = "##/##/####": MascCpo = DataFin: Mascara
    SQL = SQL + MascRetSql
   '******************************************************
    SQL = SQL + " ORDER BY Lote"
    Set TblContLancamento = AbreTabela.SqlSELECT(SQL)
    TblContLancamento.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptLote_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub TxtRegistro_GotFocus()
    If Opcao = "I" Then
        SQL = "SELECT Max(ContLancamento.Registro) AS Registro FROM ContLancamento"
        SQL = SQL + " WHERE Empresa = " + AspTip + TblWorkEmp("Empresa") + AspTip
        Set TblContLancamento = AbreTabela.SqlSELECT(SQL)
        If IsNull(TblContLancamento("Registro")) Then
            TxtRegistro.Text = "1"
        Else
            TxtRegistro.Text = CStr(Val(TblContLancamento("Registro")) + 1)
        End If
        MascTip = "##########": MascCpo = TxtRegistro.Text: Mascara: TxtRegistro.Text = MascRet
    Else
        If Opcao = "A" Or Opcao = "V" Then
            SQL = "SELECT Max(ContLancamento.Registro) AS Registro FROM ContLancamento"
            SQL = SQL + " WHERE Empresa = " + AspTip + TblWorkEmp("Empresa") + AspTip
            '--------------------------------------------------------------------------
            DataIni = "01/" + Format(CDate(TblWorkEmp("Data")), "MM/YYYY")
            MaxData = Format(CDate(TblWorkEmp("Data")), "DD/MM/YYYY")
            For A = 1 To 31
                If Format(CDate(TblWorkEmp("Data") + A), "MMYY") <> Format(CDate(TblWorkEmp("Data")), "MMYY") Then Exit For
                MaxData = Format(CDate(TblWorkEmp("Data") + A), "DD/MM/YYYY")
            Next A
            MascTip = "##/##/####": MascCpo = MaxData: Mascara: DataFin = MascRet
            '--------------------------------------------------------------------------
            SQL = SQL + "AND " + Chr(13)
            MascTip = "##/##/####": MascCpo = DataIni: Mascara
            SQL = SQL + " Data BETWEEN " + MascRetSql + " AND "
            MascTip = "##/##/####": MascCpo = DataFin: Mascara
            SQL = SQL + MascRetSql
            '--------------------------------------------------------------------------
            Set TblContLancamento = AbreTabela.SqlSELECT(SQL)
            If IsNull(TblContLancamento("Registro")) Then
                TxtRegistro.Text = "0"
            Else
                TxtRegistro.Text = CStr(Val(TblContLancamento("Registro")))
            End If
            MascTip = "##########": MascCpo = TxtRegistro.Text: Mascara: TxtRegistro.Text = MascRet
        End If
    End If
    MensStatusBar "[F1]-Grid"
    TxtRegistro.SelStart = 0
    TxtRegistro.SelLength = Len(TxtRegistro.Text)
    TxtRegistro.BackColor = &H80000016
End Sub
Private Sub TxtRegistro_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtRegistro.Text = ""
        FocoPoint = True
        Set Foco = Me.TxtRegistro
        FrmGridContLancamento.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtRegistro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtRegistro_LostFocus()
    TxtRegistro.BackColor = &H80000005
    MensStatusBar ""
    If Opcao = "C" Then
        Exit Sub
    End If
    If FocoPoint = True Then Exit Sub
    If TxtRegistro.Text = "" Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If TxtRegistro.Text = "" Then Exit Sub
    MascTip = "##########": MascCpo = TxtRegistro.Text: Mascara: TxtRegistro.Text = MascRet
    SQL = "SELECT Registro,Data, Efetivado FROM ContLancamento Where Registro = " + AspTip + TxtRegistro.Text + AspTip
    SQL = SQL + " AND Empresa = " + AspTip + TblWorkEmp("Empresa") + AspTip
    Set TblContLancamento = AbreTabela.SqlSELECT(SQL)
    If Not (TblContLancamento.EOF) Then
        If Opcao = "I" Then
            Ler_Tabela
            MsgBox "Já Cadastrado", vbInformation, "Atenção"
            Limpa_Campos
            TxtRegistro.SetFocus
            Exit Sub
        End If
        If Opcao = "V" Then
            Ler_Tabela
            Gravar.Enabled = True
            Gravar.SetFocus
            Exit Sub
        End If
        If TblContLancamento("Efetivado") = "X" Then
            Ler_Tabela
            MsgBox "Já Efetivado !!! Não pode ser modificado ... ", vbExclamation, "Atenção"
            TxtRegistro.SetFocus
            Exit Sub
        End If
        If Right(Format(TblContLancamento("Data"), "MM/YYYY"), 7) <> Right(Format(TblWorkEmp("Data"), "MM/YYYY"), 7) Then
            Ler_Tabela
            MsgBox "Não Pertence ao Mes de Referência ! ! !", vbExclamation, "Atenção"
            Limpa_Campos
            TxtRegistro.SetFocus
            Exit Sub
        End If
        If Opcao = "A" Then Ler_Tabela: Exit Sub
        If Opcao = "E" Then Ler_Tabela: Gravar.Enabled = True: Gravar.SetFocus: Exit Sub
        If Opcao = "C" Then Ler_Tabela: Proximo.SetFocus: Exit Sub
    Else
        If Opcao = "A" Or Opcao = "E" Or Opcao = "V" Then
            MsgBox "Não Cadastrado", vbInformation, "Atenção"
            TxtRegistro.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub TxtData_GotFocus()
    If Opcao = "I" Or (TxtData.Text = "" Or Val(TxtData.Text) = 0) Then
        If TxtRegistro <> "" Then TxtData.Text = CStr(TblWorkEmp("Data"))
    End If
    TxtData.SelStart = 0
    TxtData.SelLength = Len(TxtData.Text)
    TxtData.BackColor = &H80000016
End Sub
Private Sub TxtData_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtData_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtData_LostFocus()
    TxtData.BackColor = &H80000005
    If Len(TxtData.Text) <> 0 Then
        Set Foco = Me.TxtData
        MascTip = "##/##/####": MascCpo = TxtData.Text: Mascara: TxtData.Text = MascRet
        If Opcao <> "I" And CaminhoCLiente = "SAVEG" Then Exit Sub
        If Right(TxtData, 7) <> Format(TblWorkEmp("Data"), "MM/YYYY") Then TxtData.SetFocus
    End If
End Sub
Private Sub TxtLote_GotFocus()
    TxtLote.SelStart = 0
    TxtLote.SelLength = Len(TxtLote.Text)
    TxtLote.BackColor = &H80000016
End Sub
Private Sub TxtLote_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtLote_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtLote_LostFocus()
    TxtLote.BackColor = &H80000005
    If Len(TxtLote.Text) <> 0 Then
        MascTip = "######": MascCpo = TxtLote.Text: Mascara: TxtLote.Text = MascRet
        If TxtLote.Text = "999999" Then
            MsgBox "Lote reservado para apuração de resultado do exercício", vbExclamation, "Atenção"
        End If
    End If
End Sub
Private Sub TxtDebite_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtDebite.SelStart = 0
    TxtDebite.SelLength = Len(TxtDebite.Text)
    TxtDebite.BackColor = &H80000016
End Sub
Private Sub TxtDebite_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtDebite.Text = ""
        FocoPoint = True
        Set Foco = Me.TxtDebite
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDebite_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If TxtHistoricocodigo.Text <> "0001" Then
            SendKeys "{TAB}"
        Else
            If TxtDebite.Text <> "" Then
                TxtValor.SetFocus
            Else
                TxtCredite.SetFocus
            End If
        End If
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDebite_LostFocus()
    TxtDebite.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtDebite.Text) <> 0 Then
        MascTip = "#####-#": MascCpo = TxtDebite.Text: Mascara: TxtDebite.Text = MascRet
        DescricaoDebite
    End If
End Sub
Private Sub DescricaoDebite()
    On Error Resume Next
    SQL = "SELECT * FROM ContPlano WHERE Redutor = " + AspTip + TxtDebite.Text + AspTip
    SQL = SQL + " AND Empresa = " + MascStrSql(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblDebiteDescricao.Caption = TblCons("Classificacao") + "-" + TblCons("Descricao")
        If TblCons("Elementar") = "B" Then
            MsgBox "Conta básica não recebe lançamento", vbExclamation, "Atenção"
            TxtDebite = ""
            LblDebiteDescricao.Caption = ""
            TxtDebite.SetFocus
        End If
    Else
        LblDebiteDescricao.Caption = ""
        If TxtDebite.Text <> "" Then
            MsgBox "Debite Não Cadastrado", vbExclamation, "Atenção"
            TxtDebite = ""
            TxtDebite.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtCcustodebite_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCcustodebite.SelStart = 0
    TxtCcustodebite.SelLength = Len(TxtCcustodebite.Text)
    TxtCcustodebite.BackColor = &H80000016
End Sub
Private Sub TxtCcustodebite_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCcustodebite.Text = ""
        FocoPoint = True
        Set Foco = Me.TxtCcustodebite
        FrmGridCadCCusto.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCcustodebite_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCcustodebite_LostFocus()
    TxtCcustodebite.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCcustodebite.Text) <> 0 Then
        MascTip = "#####": MascCpo = TxtCcustodebite.Text: Mascara: TxtCcustodebite.Text = MascRet
        DescricaoCcustodebite
    End If
End Sub
Private Sub DescricaoCcustodebite()
    If TxtCcustodebite.Text = "00000" Then LblCcustodebiteDescricao.Caption = "": Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM CadCCusto WHERE Codigo = " + AspTip + TxtCcustodebite.Text + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCcustodebiteDescricao.Caption = TblCons("Nome") + "/Ref:" + TblCons("Referencia")
    Else
        LblCcustodebiteDescricao.Caption = ""
        If TxtCcustodebite.Text <> "" Then
            MsgBox "C.Custo Debite Não Cadastrado", vbExclamation, "Atenção"
            TxtCcustodebite.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtCredite_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCredite.SelStart = 0
    TxtCredite.SelLength = Len(TxtCredite.Text)
    TxtCredite.BackColor = &H80000016
End Sub
Private Sub TxtCredite_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCredite.Text = ""
        FocoPoint = True
        Set Foco = Me.TxtCredite
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCredite_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If TxtHistoricocodigo.Text <> "0001" Then
            SendKeys "{TAB}"
        Else
            If TxtCredite.Text <> "" Then
                TxtValor.SetFocus
            Else
                TxtHistoricocodigo.SetFocus
            End If
        End If
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCredite_LostFocus()
    TxtCredite.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCredite.Text) <> 0 Then
        MascTip = "#####-#": MascCpo = TxtCredite.Text: Mascara: TxtCredite.Text = MascRet
        DescricaoCredite
    End If
End Sub
Private Sub DescricaoCredite()
    On Error Resume Next
    SQL = "SELECT * FROM ContPlano WHERE Redutor = " + AspTip + TxtCredite.Text + AspTip
    SQL = SQL + " AND Empresa = " + MascStrSql(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCrediteDescricao.Caption = TblCons("Classificacao") + "-" + TblCons("Descricao")
        If TblCons("Elementar") = "B" Then
            MsgBox "Conta básica não recebe lançamento", vbExclamation, "Atenção"
            TxtCredite = ""
            LblCrediteDescricao.Caption = ""
            TxtCredite.SetFocus
        End If
    Else
        LblCrediteDescricao.Caption = ""
        If TxtCredite.Text <> "" Then
            MsgBox "Credite Não Cadastrado", vbExclamation, "Atenção"
            TxtCredite = ""
            TxtCredite.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtCcustocredite_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCcustocredite.SelStart = 0
    TxtCcustocredite.SelLength = Len(TxtCcustocredite.Text)
    TxtCcustocredite.BackColor = &H80000016
End Sub
Private Sub TxtCcustocredite_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCcustocredite.Text = ""
        FocoPoint = True
        Set Foco = Me.TxtCcustocredite
        FrmGridCadCCusto.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCcustocredite_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCcustocredite_LostFocus()
    TxtCcustocredite.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCcustocredite.Text) <> 0 Then
        MascTip = "#####": MascCpo = TxtCcustocredite.Text: Mascara: TxtCcustocredite.Text = MascRet
        DescricaoCcustocredite
    End If
End Sub
Private Sub DescricaoCcustocredite()
    If TxtCcustocredite.Text = "00000" Then LblCcustocrediteDescricao.Caption = "": Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM CadCCusto WHERE Codigo = " + AspTip + TxtCcustocredite.Text + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCcustocrediteDescricao.Caption = TblCons("Nome") + "/Ref:" + TblCons("Referencia")
    Else
        LblCcustocrediteDescricao.Caption = ""
        If TxtCcustocredite.Text <> "" Then
            MsgBox "C.Custo Credite Não Cadastrado", vbExclamation, "Atenção"
            TxtCcustocredite.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtHistoricocodigo_GotFocus()
    If TxtDebite <> "" And TxtCredite <> "" Then
        If TxtDebite = TxtCredite Then
            MsgBox "Conta debite igual a credite", vbCritical, "Atenção"
            TxtDebite.SetFocus
            Exit Sub
        End If
    End If
    MensStatusBar "[F1]-Grid"
    TxtHistoricocodigo.SelStart = 0
    TxtHistoricocodigo.SelLength = Len(TxtHistoricocodigo.Text)
    TxtHistoricocodigo.BackColor = &H80000016
End Sub
Private Sub TxtHistoricocodigo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtHistoricocodigo.Text = ""
        FocoPoint = True
        Set Foco = Me.TxtHistoricocodigo
        FrmGridContHistorico.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtHistoricocodigo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtHistoricocodigo_LostFocus()
    TxtHistoricocodigo.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtHistoricocodigo.Text) <> 0 Then
        MascTip = "####": MascCpo = TxtHistoricocodigo.Text: Mascara: TxtHistoricocodigo.Text = MascRet
        DescricaoHistoricocodigo
    End If
End Sub
Private Sub DescricaoHistoricocodigo()
    On Error Resume Next
    If Val(TxtHistoricocodigo) = 0 Then Exit Sub
    SQL = "SELECT * FROM ContHistorico WHERE CODIGO = " + AspTip + TxtHistoricocodigo.Text + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        If TxtHistorico = "" Then
            TxtHistorico = TblCons("Descricao")
        End If
    Else
        LblHistoricocodigoDescricao.Caption = ""
        If TxtHistoricocodigo.Text <> "" Then
            MsgBox "Historico Não Cadastrado", vbExclamation, "Atenção"
            TxtHistoricocodigo.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtHistorico_GotFocus()
    TxtHistorico.SelStart = 0
    TxtHistorico.SelLength = Len(TxtHistorico.Text)
    TxtHistorico.BackColor = &H80000016
End Sub
Private Sub TxtHistorico_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtHistorico_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtHistorico_LostFocus()
    TxtHistorico.BackColor = &H80000005
    MontarHistorico
End Sub
Private Sub MontarHistorico()
    If InStr(TxtHistorico, "*") = 0 Then Exit Sub
    Historico = TxtHistorico
10
    For A = 1 To Len(Historico)
        If Mid(Historico, A, 1) = "*" Then
            Cpo = UCase(InputBox(Left(Historico, A - 1), "FAVOR COMPLETAR O HISTÓRICO ...", "", MDIForm1.Width / 2 - 2900, MDIForm1.Height / 2 - 900))
            Historico = Left(Historico, A - 1) + Cpo + Mid(Historico, A + 1)
            TxtHistorico = Historico
            GoTo 10
        End If
    Next A
End Sub
Private Sub TxtValor_GotFocus()
    TxtValor.SelStart = 0
    TxtValor.SelLength = Len(TxtValor.Text)
    TxtValor.BackColor = &H80000016
End Sub
Private Sub TxtValor_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtValor_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Botao_Gravar: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtValor_LostFocus()
    TxtValor.BackColor = &H80000005
    If Len(TxtValor.Text) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtValor.Text: Mascara: TxtValor.Text = MascRet
    End If
End Sub
Private Sub TxtEfetivado_DblClick()
    If Trim(TxtEfetivado) = "" Then TxtEfetivado = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtEfetivado) = "X" Then TxtEfetivado = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtEfetivado_GotFocus()
    TxtEfetivado.SelStart = 0
    TxtEfetivado.SelLength = Len(TxtEfetivado.Text)
    TxtEfetivado.BackColor = &H80000016
End Sub
Private Sub TxtEfetivado_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEfetivado_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Botao_Gravar: Exit Sub
    If KeyAscii <> Asc("0") Then TxtEfetivado_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEfetivado_LostFocus()
    TxtEfetivado.BackColor = &H80000005
End Sub
Private Sub LblSistema_DblClick()
    LocalizaRegistro
End Sub
Private Sub LblSequencial_DblClick()
    LocalizaRegistro
End Sub

Private Sub LocalizaRegistro()
    If LblSistema = "GEMS" Then
        Transfer = "CONTABIL"
        FrmEstGems.Show
        FrmEstGems.TxtRegistro = LblSequencial
    End If
    If LblSistema = "FINANCEIRO" Then
        Transfer = "CONTABIL"
        FrmFinMovimento.Show
        FrmFinMovimento.TxtRegistro = LblSequencial
    End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
    '****************************************************************************
    SQL = "SELECT COUNT(*) AS OK" + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " ContLancamentoAlterado" + Chr(13)
    SQL = SQL + " WHERE" + Chr(13)
    SQL = SQL + " Empresa = " + MascStrSql(TblWorkEmp("Empresa")) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************
    If TblCons("OK") <> 0 Then
       MDIForm1.CmdContAjuste.Picture = MDIForm1.ImgNao
    End If
    Set TblCons = Nothing
   '****************************************************************************
End Sub

VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "Threed32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmContImportacao 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Importações de Lançamentos Contábeis"
   ClientHeight    =   6405
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   11610
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmContImportacao.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11610
   Begin Threed.SSFrame FraImprimir 
      Height          =   6345
      Left            =   60
      TabIndex        =   0
      Top             =   0
      Width           =   11415
      _Version        =   65536
      _ExtentX        =   20135
      _ExtentY        =   11192
      _StockProps     =   14
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   2
      Begin Threed.SSFrame FraOpt 
         Height          =   2550
         Left            =   4530
         TabIndex        =   28
         Top             =   1905
         Width           =   6705
         _Version        =   65536
         _ExtentX        =   11818
         _ExtentY        =   4498
         _StockProps     =   14
         Caption         =   "FraOpt"
         ForeColor       =   -2147483635
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         Alignment       =   2
         Begin VB.Frame FraBase 
            Caption         =   "FraBase"
            Height          =   2200
            Left            =   60
            TabIndex        =   30
            Top             =   200
            Width           =   6285
            Begin VB.Frame FraNavega 
               Caption         =   "FraNavega"
               Height          =   15000
               Left            =   90
               TabIndex        =   31
               Top             =   0
               Width           =   6195
               Begin Threed.SSFrame FraFase 
                  Height          =   795
                  Index           =   101
                  Left            =   3500
                  TabIndex        =   32
                  Top             =   3870
                  Width           =   6015
                  _Version        =   65536
                  _ExtentX        =   10610
                  _ExtentY        =   1402
                  _StockProps     =   14
                  Caption         =   "FORMAS DE RATEIO"
                  ForeColor       =   -2147483635
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "Arial"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Alignment       =   2
                  Begin VB.OptionButton Opt 
                     Caption         =   "102"
                     Height          =   210
                     Index           =   102
                     Left            =   100
                     TabIndex        =   34
                     Top             =   450
                     Width           =   5850
                  End
                  Begin VB.OptionButton Opt 
                     Caption         =   "101"
                     Height          =   225
                     Index           =   101
                     Left            =   100
                     TabIndex        =   33
                     Top             =   225
                     Value           =   -1  'True
                     Width           =   5850
                  End
               End
               Begin Threed.SSFrame FraFase 
                  Height          =   795
                  Index           =   301
                  Left            =   3500
                  TabIndex        =   35
                  Top             =   540
                  Width           =   6015
                  _Version        =   65536
                  _ExtentX        =   10610
                  _ExtentY        =   1402
                  _StockProps     =   14
                  Caption         =   "DATA DE LANÇAMENTO"
                  ForeColor       =   -2147483635
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "Arial"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Alignment       =   2
                  Begin VB.OptionButton Opt 
                     Caption         =   "302"
                     Height          =   210
                     Index           =   302
                     Left            =   100
                     TabIndex        =   37
                     Top             =   460
                     Width           =   5850
                  End
                  Begin VB.OptionButton Opt 
                     Caption         =   "301"
                     Height          =   225
                     Index           =   301
                     Left            =   100
                     TabIndex        =   36
                     Top             =   225
                     Value           =   -1  'True
                     Width           =   5850
                  End
               End
               Begin Threed.SSFrame FraFase 
                  Height          =   1305
                  Index           =   401
                  Left            =   90
                  TabIndex        =   38
                  Top             =   3690
                  Width           =   6015
                  _Version        =   65536
                  _ExtentX        =   10610
                  _ExtentY        =   2293
                  _StockProps     =   14
                  Caption         =   "SISTEMAS"
                  ForeColor       =   -2147483635
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "Arial"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Alignment       =   2
                  Begin VB.OptionButton Opt 
                     Caption         =   "404"
                     Height          =   210
                     Index           =   404
                     Left            =   100
                     TabIndex        =   42
                     Top             =   900
                     Width           =   5850
                  End
                  Begin VB.OptionButton Opt 
                     Caption         =   "401"
                     Height          =   225
                     Index           =   401
                     Left            =   100
                     TabIndex        =   39
                     Top             =   225
                     Value           =   -1  'True
                     Width           =   5850
                  End
                  Begin VB.OptionButton Opt 
                     Caption         =   "402"
                     Height          =   210
                     Index           =   402
                     Left            =   100
                     TabIndex        =   40
                     Top             =   460
                     Width           =   5850
                  End
                  Begin VB.OptionButton Opt 
                     Caption         =   "403"
                     Height          =   210
                     Index           =   403
                     Left            =   100
                     TabIndex        =   41
                     Top             =   695
                     Width           =   5850
                  End
               End
               Begin Threed.SSFrame FraFase 
                  Height          =   795
                  Index           =   241
                  Left            =   3500
                  TabIndex        =   43
                  Top             =   2190
                  Width           =   6015
                  _Version        =   65536
                  _ExtentX        =   10610
                  _ExtentY        =   1402
                  _StockProps     =   14
                  Caption         =   "CONTAS A PAGAR"
                  ForeColor       =   -2147483635
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "Arial"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Alignment       =   2
                  Begin VB.OptionButton Opt 
                     Caption         =   "242"
                     Height          =   210
                     Index           =   242
                     Left            =   100
                     TabIndex        =   45
                     Top             =   460
                     Width           =   5850
                  End
                  Begin VB.OptionButton Opt 
                     Caption         =   "241"
                     Height          =   225
                     Index           =   241
                     Left            =   100
                     TabIndex        =   44
                     Top             =   225
                     Value           =   -1  'True
                     Width           =   5850
                  End
               End
               Begin Threed.SSFrame FraFase 
                  Height          =   795
                  Index           =   221
                  Left            =   3500
                  TabIndex        =   46
                  Top             =   1350
                  Width           =   6015
                  _Version        =   65536
                  _ExtentX        =   10610
                  _ExtentY        =   1402
                  _StockProps     =   14
                  Caption         =   "BANCO NO HISTÓRICO"
                  ForeColor       =   -2147483635
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "Arial"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Alignment       =   2
                  Begin VB.OptionButton Opt 
                     Caption         =   "222"
                     Height          =   210
                     Index           =   222
                     Left            =   100
                     TabIndex        =   48
                     Top             =   460
                     Width           =   5850
                  End
                  Begin VB.OptionButton Opt 
                     Caption         =   "221"
                     Height          =   225
                     Index           =   221
                     Left            =   100
                     TabIndex        =   47
                     Top             =   225
                     Value           =   -1  'True
                     Width           =   5850
                  End
               End
               Begin Threed.SSFrame FraFase 
                  Height          =   795
                  Index           =   201
                  Left            =   90
                  TabIndex        =   49
                  Top             =   2820
                  Width           =   6015
                  _Version        =   65536
                  _ExtentX        =   10610
                  _ExtentY        =   1402
                  _StockProps     =   14
                  Caption         =   "VALOR TOTAL NO HISTÓRICO"
                  ForeColor       =   -2147483635
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "Arial"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Alignment       =   2
                  Begin VB.OptionButton Opt 
                     Caption         =   "202"
                     Height          =   210
                     Index           =   202
                     Left            =   100
                     TabIndex        =   51
                     Top             =   460
                     Width           =   5850
                  End
                  Begin VB.OptionButton Opt 
                     Caption         =   "201"
                     Height          =   225
                     Index           =   201
                     Left            =   100
                     TabIndex        =   50
                     Top             =   225
                     Value           =   -1  'True
                     Width           =   5850
                  End
               End
               Begin Threed.SSFrame FraFase 
                  Height          =   1245
                  Index           =   311
                  Left            =   120
                  TabIndex        =   52
                  Top             =   990
                  Width           =   6015
                  _Version        =   65536
                  _ExtentX        =   10610
                  _ExtentY        =   2196
                  _StockProps     =   14
                  Caption         =   "CENTRO DE CUSTO"
                  ForeColor       =   -2147483635
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "Arial"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Alignment       =   2
                  Begin VB.OptionButton Opt 
                     Caption         =   "314"
                     Height          =   210
                     Index           =   314
                     Left            =   100
                     TabIndex        =   56
                     Top             =   930
                     Width           =   5850
                  End
                  Begin VB.OptionButton Opt 
                     Caption         =   "313"
                     Height          =   210
                     Index           =   313
                     Left            =   100
                     TabIndex        =   55
                     Top             =   695
                     Width           =   5850
                  End
                  Begin VB.OptionButton Opt 
                     Caption         =   "311"
                     Height          =   225
                     Index           =   311
                     Left            =   100
                     TabIndex        =   53
                     Top             =   225
                     Value           =   -1  'True
                     Width           =   5850
                  End
                  Begin VB.OptionButton Opt 
                     Caption         =   "312"
                     Height          =   210
                     Index           =   312
                     Left            =   100
                     TabIndex        =   54
                     Top             =   460
                     Width           =   5850
                  End
               End
               Begin Threed.SSFrame FraFase 
                  Height          =   795
                  Index           =   321
                  Left            =   60
                  TabIndex        =   57
                  Top             =   1830
                  Width           =   6015
                  _Version        =   65536
                  _ExtentX        =   10610
                  _ExtentY        =   1402
                  _StockProps     =   14
                  Caption         =   "EMPRESA NO HISTÓRICO"
                  ForeColor       =   -2147483635
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "Arial"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Alignment       =   2
                  Begin VB.OptionButton Opt 
                     Caption         =   "321"
                     Height          =   225
                     Index           =   321
                     Left            =   100
                     TabIndex        =   59
                     Top             =   210
                     Value           =   -1  'True
                     Width           =   5850
                  End
                  Begin VB.OptionButton Opt 
                     Caption         =   "322"
                     Height          =   210
                     Index           =   322
                     Left            =   100
                     TabIndex        =   58
                     Top             =   460
                     Width           =   5850
                  End
               End
               Begin Threed.SSFrame FraFase 
                  Height          =   795
                  Index           =   211
                  Left            =   90
                  TabIndex        =   60
                  Top             =   180
                  Width           =   6015
                  _Version        =   65536
                  _ExtentX        =   10610
                  _ExtentY        =   1402
                  _StockProps     =   14
                  Caption         =   "NÚMERO DE DOCUMENTO"
                  ForeColor       =   -2147483635
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "Arial"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Alignment       =   2
                  Begin VB.OptionButton Opt 
                     Caption         =   "212"
                     Height          =   210
                     Index           =   212
                     Left            =   100
                     TabIndex        =   62
                     Top             =   460
                     Width           =   5850
                  End
                  Begin VB.OptionButton Opt 
                     Caption         =   "211"
                     Height          =   225
                     Index           =   211
                     Left            =   100
                     TabIndex        =   61
                     Top             =   225
                     Value           =   -1  'True
                     Width           =   5850
                  End
               End
            End
         End
         Begin MSComCtl2.FlatScrollBar HScroll 
            Height          =   2295
            Left            =   6360
            TabIndex        =   29
            Top             =   180
            Width           =   285
            _ExtentX        =   503
            _ExtentY        =   4048
            _Version        =   393216
            Appearance      =   0
            Orientation     =   1245184
         End
      End
      Begin VB.CommandButton CmdTxt 
         Caption         =   "&Inconsistência"
         Height          =   750
         Index           =   0
         Left            =   4400
         MaskColor       =   &H00FFFFFF&
         Picture         =   "FrmContImportacao.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   26
         Top             =   5450
         Width           =   1300
      End
      Begin VB.CommandButton CmdTxt 
         Caption         =   "&Não Contabeis"
         Height          =   750
         Index           =   1
         Left            =   5750
         Picture         =   "FrmContImportacao.frx":0614
         Style           =   1  'Graphical
         TabIndex        =   25
         Top             =   5450
         Width           =   1300
      End
      Begin VB.Frame FraEmp 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   178
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1755
         Left            =   4550
         TabIndex        =   9
         Top             =   150
         Width           =   6700
         Begin VB.PictureBox CmdTodosEmpresa 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3200
            Picture         =   "FrmContImportacao.frx":091E
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   12
            ToolTipText     =   "Selecionar Todos"
            Top             =   660
            Width           =   300
         End
         Begin VB.PictureBox CmdNenhumEmpresa 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3200
            Picture         =   "FrmContImportacao.frx":0AE8
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   13
            ToolTipText     =   "RemoverTodos da Seleção"
            Top             =   960
            Width           =   300
         End
         Begin VB.ListBox ListaEmpresaSelecionado 
            Height          =   900
            Left            =   3520
            Sorted          =   -1  'True
            TabIndex        =   15
            Top             =   495
            Width           =   3100
         End
         Begin VB.ListBox ListaEmpresa 
            Height          =   900
            Left            =   60
            Sorted          =   -1  'True
            TabIndex        =   11
            Top             =   495
            Width           =   3100
         End
         Begin VB.Label Label9 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADAS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   3520
            TabIndex        =   14
            Top             =   240
            Width           =   3100
         End
         Begin VB.Label Label8 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "EMPRESAS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   60
            TabIndex        =   10
            Top             =   240
            Width           =   3100
         End
      End
      Begin VB.Frame FraData 
         ForeColor       =   &H000000C0&
         Height          =   600
         Left            =   150
         TabIndex        =   16
         Top             =   4500
         Width           =   11115
         Begin VB.TextBox TxtLote 
            Alignment       =   2  'Center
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
            Height          =   360
            Left            =   7110
            Locked          =   -1  'True
            MaxLength       =   6
            TabIndex        =   22
            Top             =   150
            Width           =   2520
         End
         Begin VB.TextBox TxtDataIni 
            Alignment       =   2  'Center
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
            Height          =   360
            Left            =   2040
            MaxLength       =   10
            TabIndex        =   18
            Top             =   150
            Width           =   1150
         End
         Begin VB.TextBox TxtDataFin 
            Alignment       =   2  'Center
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
            Height          =   360
            Left            =   3390
            MaxLength       =   10
            TabIndex        =   20
            Top             =   150
            Width           =   1150
         End
         Begin VB.Label LblLote 
            AutoSize        =   -1  'True
            Caption         =   "&Lote :"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   6420
            TabIndex        =   21
            Top             =   210
            Width           =   465
         End
         Begin VB.Label Label12 
            AutoSize        =   -1  'True
            Caption         =   "Data :"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   192
            Left            =   1296
            TabIndex        =   17
            Top             =   216
            Width           =   468
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            Caption         =   "à"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   3240
            TabIndex        =   19
            Top             =   210
            Width           =   90
         End
      End
      Begin VB.CommandButton CmdCancel 
         Caption         =   "&Cancelar"
         Height          =   1000
         Left            =   7290
         Picture         =   "FrmContImportacao.frx":0CB2
         Style           =   1  'Graphical
         TabIndex        =   24
         Top             =   5190
         Width           =   4000
      End
      Begin VB.CommandButton CmdOK 
         Caption         =   "&Importar"
         Height          =   1000
         Left            =   150
         Picture         =   "FrmContImportacao.frx":157C
         Style           =   1  'Graphical
         TabIndex        =   23
         Top             =   5200
         Width           =   4000
      End
      Begin Threed.SSFrame FraCod 
         Height          =   4300
         Left            =   150
         TabIndex        =   1
         Top             =   150
         Width           =   4320
         _Version        =   65536
         _ExtentX        =   7620
         _ExtentY        =   7585
         _StockProps     =   14
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.24
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin Threed.SSOption OptTipo 
            Height          =   195
            Index           =   2
            Left            =   180
            TabIndex        =   3
            Top             =   350
            Width           =   3795
            _Version        =   65536
            _ExtentX        =   6703
            _ExtentY        =   353
            _StockProps     =   78
            Caption         =   "02 - Financeiro "
            ForeColor       =   -2147483635
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.47
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSOption OptTipo 
            Height          =   195
            Index           =   6
            Left            =   180
            TabIndex        =   6
            Top             =   1150
            Width           =   3795
            _Version        =   65536
            _ExtentX        =   6703
            _ExtentY        =   353
            _StockProps     =   78
            Caption         =   "06 - Vendas e Faturamento   (PEDIDOS)     "
            ForeColor       =   -2147483635
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.47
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
            Left            =   180
            TabIndex        =   2
            Top             =   150
            Width           =   3795
            _Version        =   65536
            _ExtentX        =   6703
            _ExtentY        =   353
            _StockProps     =   78
            Caption         =   "01 - Compras e Entradas Diversas  (GEMS)    "
            ForeColor       =   -2147483635
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.47
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Value           =   -1  'True
         End
         Begin Threed.SSOption OptTipo 
            Height          =   195
            Index           =   5
            Left            =   180
            TabIndex        =   5
            Top             =   950
            Width           =   3795
            _Version        =   65536
            _ExtentX        =   6703
            _ExtentY        =   353
            _StockProps     =   78
            Caption         =   "05 - Ativo Fixo e Patrimônio "
            ForeColor       =   -2147483635
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.47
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
            Left            =   180
            TabIndex        =   4
            Top             =   750
            Width           =   4095
            _Version        =   65536
            _ExtentX        =   7223
            _ExtentY        =   344
            _StockProps     =   78
            Caption         =   "04 - Movimentação de Estoques/Almoxarifados"
            ForeColor       =   -2147483635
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
            Left            =   180
            TabIndex        =   8
            Top             =   550
            Width           =   3795
            _Version        =   65536
            _ExtentX        =   6703
            _ExtentY        =   353
            _StockProps     =   78
            Caption         =   "03 - Folha de Pagamento"
            ForeColor       =   -2147483635
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.47
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSOption OptTipo 
            Height          =   195
            Index           =   7
            Left            =   180
            TabIndex        =   7
            Top             =   1350
            Width           =   3795
            _Version        =   65536
            _ExtentX        =   6703
            _ExtentY        =   353
            _StockProps     =   78
            Caption         =   "07 - Vendas e Faturamento   (ECFs)     "
            ForeColor       =   -2147483635
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.47
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin VBUProgressBarControl.VBUProgress Termometro 
            Height          =   225
            Left            =   350
            Top             =   3990
            Visible         =   0   'False
            Width           =   3500
            _ExtentX        =   6165
            _ExtentY        =   397
            ForeColor       =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            FillColor       =   -2147483635
            Picture         =   "FrmContImportacao.frx":1E46
            FillStyle       =   1
            Value           =   50
            CaptionStyle    =   1
         End
         Begin VB.Image Image1 
            BorderStyle     =   1  'Fixed Single
            Height          =   2295
            Left            =   350
            Picture         =   "FrmContImportacao.frx":1E62
            Stretch         =   -1  'True
            Top             =   1650
            Width           =   3500
         End
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         Caption         =   "ULTIMA"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000005&
         Height          =   255
         Left            =   4400
         TabIndex        =   27
         Top             =   5205
         Width           =   2650
      End
   End
End
Attribute VB_Name = "FrmContImportacao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Cofins As String
Dim ContaRed As String
Dim Contabilidade As String
Dim Credite As String
Dim DataFin As String
Dim DataIni As String
Dim Debite As String
Dim EmpresaSimples As Boolean
Dim FezLancamento As Boolean
Dim HScrolPico(10) As Integer
Dim HisEmpresa As String
Dim Historico As String
Dim Icms As String
Dim Inss As String
Dim Ipi As String
Dim Irrf As String
Dim Lote As String
Dim Pis As String
Dim RegContabil As String
Dim Sequencia As Variant
Dim TabelaDestinatario As String
Dim Valor As Double
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '****************************************************************************************************************************
    DataIni = MDataPri(TblWorkEmp("Data"))
    DataFin = MDataUlt(TblWorkEmp("Data"))
    '****************************************************************************************************************************
    TxtDataIni = DataIni
    TxtDataFin = DataFin
    '****************************************************************************************************************************
    TxtLote = "100000"
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO" Then
        TabelaDestinatario = "CadDestinatario@Matriz"
    Else
        TabelaDestinatario = "CadCliente"
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaEmpresa.Clear
    ListaEmpresaSelecionado.Clear
    '****************************************************************************************************************************
    SQL = " SELECT * FROM CadEmpresa " + Chr(13)
    SQL = SQL + " WHERE Codigo <='50'" + Chr(13)
    If EmpresaContabilOk = True Then SQL = SQL + " AND   Codigo IN (SELECT Associacao FROM CadEmpresaGrupo WHERE Sistema = " + MSqlStr(UCase("Contabilidade")) + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + ")" + Chr(13)
    SQL = SQL + " ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        ListaEmpresa.AddItem (TblCons("Codigo") + "-" + TblCons("Fantasia"))
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Selecao
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    If RegistroExiste("ContLancamentoVinc", "Registro", "00") = False Then SQL = "INSERT INTO ContLancamentoVinc(Registro,Nome) VALUES ('00','LANÇAMENTO DIRETO')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("ContLancamentoVinc", "Registro", "10") = False Then SQL = "INSERT INTO ContLancamentoVinc(Registro,Nome) VALUES ('10','COMPRAS E GEMS ENTRADAS(COMPRA))')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("ContLancamentoVinc", "Registro", "11") = False Then SQL = "INSERT INTO ContLancamentoVinc(Registro,Nome) VALUES ('11','COMPRAS E GEMS ENTRADAS(ICMS)')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("ContLancamentoVinc", "Registro", "12") = False Then SQL = "INSERT INTO ContLancamentoVinc(Registro,Nome) VALUES ('12','COMPRAS E GEMS ENTRADAS(IPI)')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("ContLancamentoVinc", "Registro", "13") = False Then SQL = "INSERT INTO ContLancamentoVinc(Registro,Nome) VALUES ('13','COMPRAS E GEMS ENTRADAS(PIS)')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("ContLancamentoVinc", "Registro", "14") = False Then SQL = "INSERT INTO ContLancamentoVinc(Registro,Nome) VALUES ('14','COFINS S/COMPRAS E ENTRADAS DIVERSAS(GEMS)')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("ContLancamentoVinc", "Registro", "20") = False Then SQL = "INSERT INTO ContLancamentoVinc(Registro,Nome) VALUES ('20','FINANCEIRO/DIRETO')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("ContLancamentoVinc", "Registro", "21") = False Then SQL = "INSERT INTO ContLancamentoVinc(Registro,Nome) VALUES ('21','FINANCEIRO/FOLHA')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("ContLancamentoVinc", "Registro", "22") = False Then SQL = "INSERT INTO ContLancamentoVinc(Registro,Nome) VALUES ('22','FINANCEIRO/PAGAR-PAGAMENTO')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("ContLancamentoVinc", "Registro", "23") = False Then SQL = "INSERT INTO ContLancamentoVinc(Registro,Nome) VALUES ('23','FINANCEIRO/PAGAR-JUROS')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("ContLancamentoVinc", "Registro", "24") = False Then SQL = "INSERT INTO ContLancamentoVinc(Registro,Nome) VALUES ('24','FINANCEIRO/PAGAR-DESCONTOS')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("ContLancamentoVinc", "Registro", "25") = False Then SQL = "INSERT INTO ContLancamentoVinc(Registro,Nome) VALUES ('25','FINANCEIRO/RECEBER-RECEBIMENTO')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("ContLancamentoVinc", "Registro", "26") = False Then SQL = "INSERT INTO ContLancamentoVinc(Registro,Nome) VALUES ('26','FINANCEIRO/RECEBER-JUROS')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("ContLancamentoVinc", "Registro", "27") = False Then SQL = "INSERT INTO ContLancamentoVinc(Registro,Nome) VALUES ('27','FINANCEIRO/RECEBER-DESCONTOS')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("ContLancamentoVinc", "Registro", "28") = False Then SQL = "INSERT INTO ContLancamentoVinc(Registro,Nome) VALUES ('28','FINANCEIRO/CPC')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("ContLancamentoVinc", "Registro", "30") = False Then SQL = "INSERT INTO ContLancamentoVinc(Registro,Nome) VALUES ('30','FOLHA DE PAGAMENTO')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("ContLancamentoVinc", "Registro", "31") = False Then SQL = "INSERT INTO ContLancamentoVinc(Registro,Nome) VALUES ('31','PROVISÃO FERIAS')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("ContLancamentoVinc", "Registro", "32") = False Then SQL = "INSERT INTO ContLancamentoVinc(Registro,Nome) VALUES ('32','PROVISÃO 13.SALARIO')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("ContLancamentoVinc", "Registro", "33") = False Then SQL = "INSERT INTO ContLancamentoVinc(Registro,Nome) VALUES ('33','1/3 S/PROVISÃO FERIAS')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("ContLancamentoVinc", "Registro", "34") = False Then SQL = "INSERT INTO ContLancamentoVinc(Registro,Nome) VALUES ('34','PROVISÃO FERIAS PROPORC.')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("ContLancamentoVinc", "Registro", "40") = False Then SQL = "INSERT INTO ContLancamentoVinc(Registro,Nome) VALUES ('40','MOVIMENTAÇÃO ESTOQUES(GEMS)')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("ContLancamentoVinc", "Registro", "50") = False Then SQL = "INSERT INTO ContLancamentoVinc(Registro,Nome) VALUES ('50','ATIVO FIXO E PATRIMÔNIO')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("ContLancamentoVinc", "Registro", "60") = False Then SQL = "INSERT INTO ContLancamentoVinc(Registro,Nome) VALUES ('60','VENDAS E PEDIDOS(FATURAMENTO)')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("ContLancamentoVinc", "Registro", "61") = False Then SQL = "INSERT INTO ContLancamentoVinc(Registro,Nome) VALUES ('61','VENDAS E PEDIDOS(ICMS')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("ContLancamentoVinc", "Registro", "62") = False Then SQL = "INSERT INTO ContLancamentoVinc(Registro,Nome) VALUES ('62','VENDAS E PEDIDOS(IPI)')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("ContLancamentoVinc", "Registro", "63") = False Then SQL = "INSERT INTO ContLancamentoVinc(Registro,Nome) VALUES ('63','VENDAS E PEDIDOS(PIS)')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("ContLancamentoVinc", "Registro", "64") = False Then SQL = "INSERT INTO ContLancamentoVinc(Registro,Nome) VALUES ('64','VENDAS E PEDIDOS(COFINS)')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("ContLancamentoVinc", "Registro", "70") = False Then SQL = "INSERT INTO ContLancamentoVinc(Registro,Nome) VALUES ('70','VENDAS E ECFS(FATURAMENTO)')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("ContLancamentoVinc", "Registro", "71") = False Then SQL = "INSERT INTO ContLancamentoVinc(Registro,Nome) VALUES ('71','VENDAS E ECFS(ICMS)')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("ContLancamentoVinc", "Registro", "72") = False Then SQL = "INSERT INTO ContLancamentoVinc(Registro,Nome) VALUES ('72','VENDAS E ECFS(IPI)')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("ContLancamentoVinc", "Registro", "73") = False Then SQL = "INSERT INTO ContLancamentoVinc(Registro,Nome) VALUES ('73','VENDAS E ECFS(PIS)')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("ContLancamentoVinc", "Registro", "74") = False Then SQL = "INSERT INTO ContLancamentoVinc(Registro,Nome) VALUES ('74','VENDAS E ECFS(COFINS)')": AbreTabela.SqlSELECT (SQL)
    If RegistroExiste("ContLancamentoVinc", "Registro", "99") = False Then SQL = "INSERT INTO ContLancamentoVinc(Registro,Nome) VALUES ('99','APURAÇÃO DE RESULTADO')": AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Termometro.Visible = False
    Me.Show
    DoEvents
End Sub
Private Sub CmdTxt_Click(Index As Integer)
    If Index = 0 Then
        '************************************************************************************************************************
        Arq = "F:\Integrado\" + CaminhoOracle + "\Tmp\Contabil_" + Usuariooracle + ".Txt"
    End If
    If Index = 1 Then
        '************************************************************************************************************************
        Arq = "F:\Integrado\" + CaminhoOracle + "\Tmp\ContabilNc_" + Usuariooracle + ".Txt"
    End If
    RetVal = Shell("NotePad " + Arq, vbNormalFocus)
End Sub
Private Sub CmdCancel_Click()
    Unload Me
End Sub
Private Sub OptTipo_Click(Index As Integer, Value As Integer)
    MascTip = "######": MascCpo = CStr(Index) + "00000": Mascara
    TxtLote = MascRet
    Selecao
End Sub
Private Sub Selecao()
    Dim Idx As Integer
    '****************************************************************************************************************************
    SQL = "SELECT Nome FROM CadEmpresa WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    EmpNome = Left(MMsn(TblCons("Nome"), 1), 50)
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Opt(101).Caption = "Tipo de Movimento Fiscais/Aplicações"
    Opt(102).Caption = "Tipo de Movimento Principal"
    Opt(201).Caption = "Colocar no Histórico o Valor Total do Documento"
    Opt(202).Caption = "Não Colocar no Histórico o Valor Total"
    Opt(211).Caption = "Colocar no Histórico o Numero do Documento"
    Opt(212).Caption = "Não Colocar no Histórico o Numero do Documento"
    Opt(221).Caption = "Colocar o Nome do Banco no Histórico"
    Opt(222).Caption = "Não Colocar o Nome do Banco no Histórico"
    Opt(241).Caption = "Concatenar os Lançamentos do Contas a Pagar por Tipo (Analítico)"
    Opt(242).Caption = "Não Concatenar os Lançamentos do Contas a Pagar (Igual Financeiro)"
    Opt(301).Caption = "Data do Lançamento Igual ao Lançado no Movimento"
    Opt(302).Caption = "Data do Lançamento Igual " + MDataUlt(TblWorkEmp("Data"))
    Opt(311).Caption = "Centro de Custo Igual ao Existente no Lançamento "
    Opt(312).Caption = "Centro de Custo Igual ao Codigo da Empresa"
    Opt(313).Caption = "Não Utilizar Centro de Custo"
    Opt(314).Caption = "Centro de Custo Igual do Lançamento com Contra Partida Invertida"
    Opt(321).Caption = "Colocar no Histórico a Empresa (" + EmpNome + ")"
    Opt(322).Caption = "Não Colocar no Histórico o Nome da Empresa"
    Opt(401).Caption = "Todos os Sistemas"
    Opt(402).Caption = "Direto"
    Opt(403).Caption = "Pagar"
    Opt(404).Caption = "Receber"
    '****************************************************************************************************************************
    FraFase(101).Left = 90
    FraFase(201).Left = 90
    FraFase(211).Left = 90
    FraFase(221).Left = 90
    FraFase(241).Left = 90
    FraFase(301).Left = 90
    FraFase(311).Left = 90
    FraFase(321).Left = 90
    FraFase(401).Left = 90
    FraFase(101).Visible = False
    FraFase(201).Visible = False
    FraFase(211).Visible = False
    FraFase(221).Visible = False
    FraFase(241).Visible = False
    FraFase(301).Visible = False
    FraFase(311).Visible = False
    FraFase(321).Visible = False
    FraFase(401).Visible = False
    '****************************************************************************************************************************
    SQL = "SELECT * FROM ContImpOpt WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Opt(TblCons("Opcao")).Value = 1
            TblCons.MoveNext
        Wend
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    FraBase.Top = 250
    FraBase.Left = 80
    FraBase.BorderStyle = 0
    FraNavega.Top = 0
    FraNavega.Left = 0
    FraNavega.BorderStyle = 0
    '****************************************************************************************************************************
    HScroll.Min = 0
    HScroll.Value = 0
    Pico = 0
    '****************************************************************************************************************************
    If OptTipo(1).Value = True Then
        FraOpt.Caption = "CONFIRME PARAMETROS PARA AS [GEMS]"
        FraFase(301).Visible = True: FraFase(301).Top = 200: HScrolPico(0) = FraFase(301).Top                                           'Data
        FraFase(311).Visible = True: FraFase(311).Top = FraFase(301).Height + FraFase(301).Top + 200: HScrolPico(1) = FraFase(311).Top  'CCusto
        FraFase(321).Visible = True: FraFase(321).Top = FraFase(311).Height + FraFase(311).Top + 200: HScrolPico(2) = FraFase(321).Top  'Empresa Hist
        FraFase(101).Visible = True: FraFase(101).Top = FraFase(321).Height + FraFase(321).Top + 200: HScrolPico(3) = FraFase(101).Top  'Rateio
        HScroll.Max = 3
    End If
    '****************************************************************************************************************************
    If OptTipo(2).Value = True Then
        FraOpt.Caption = "CONFIRME PARAMETROS PARA O [FINANCEIRO]"
        FraFase(301).Visible = True: FraFase(301).Top = 200: HScrolPico(0) = FraFase(301).Top                                           'Data
        FraFase(311).Visible = True: FraFase(311).Top = FraFase(301).Height + FraFase(301).Top + 200: HScrolPico(1) = FraFase(311).Top  'CCusto
        FraFase(321).Visible = True: FraFase(321).Top = FraFase(311).Height + FraFase(311).Top + 200: HScrolPico(2) = FraFase(321).Top  'Empresa Hist
        FraFase(201).Visible = True: FraFase(201).Top = FraFase(321).Height + FraFase(321).Top + 200: HScrolPico(3) = FraFase(201).Top  'Vr.Total Hist
        FraFase(211).Visible = True: FraFase(211).Top = FraFase(201).Height + FraFase(201).Top + 200: HScrolPico(4) = FraFase(211).Top  'Num.Doc.Hist
        FraFase(221).Visible = True: FraFase(221).Top = FraFase(211).Height + FraFase(211).Top + 200: HScrolPico(5) = FraFase(221).Top  'Nome Bco.Hist
        FraFase(241).Visible = True: FraFase(241).Top = FraFase(241).Height + FraFase(221).Top + 200: HScrolPico(7) = FraFase(241).Top  'Concatenar Pagar
        FraFase(401).Visible = True: FraFase(401).Top = FraFase(241).Height + FraFase(241).Top + 200: HScrolPico(8) = FraFase(401).Top  'Todos os Sistema
        HScroll.Max = 8
    End If
    If OptTipo(3).Value = True Then
        FraOpt.Caption = "CONFIRME PARAMETROS PARA A [FOLHA]"
        FraFase(311).Visible = True: FraFase(311).Top = 200: HScrolPico(0) = FraFase(311).Top                                           'CCusto
        FraFase(321).Visible = True: FraFase(321).Top = FraFase(311).Height + FraFase(311).Top + 200: HScrolPico(1) = FraFase(321).Top  'Empresa Hist
        HScroll.Max = 1
    End If
    '****************************************************************************************************************************
    If OptTipo(4).Value = True Then
        FraOpt.Caption = "CONFIRME PARAMETROS PARA O [ALMOXARIFADO]"
        FraFase(301).Visible = True: FraFase(301).Top = 200: HScrolPico(0) = FraFase(301).Top                                           'Data
        FraFase(311).Visible = True: FraFase(311).Top = FraFase(301).Height + FraFase(301).Top + 200: HScrolPico(1) = FraFase(311).Top  'CCusto
        FraFase(321).Visible = True: FraFase(321).Top = FraFase(311).Height + FraFase(311).Top + 200: HScrolPico(2) = FraFase(321).Top  'Empresa Hist
        HScroll.Max = 2
    End If
    '****************************************************************************************************************************
    If OptTipo(5).Value = True Then
        FraOpt.Caption = "CONFIRME PARAMETROS PARA O [CAF]"
        FraFase(301).Visible = True: FraFase(301).Top = 200: HScrolPico(0) = FraFase(301).Top                                           'Data
        FraFase(311).Visible = True: FraFase(311).Top = FraFase(301).Height + FraFase(301).Top + 200: HScrolPico(1) = FraFase(311).Top  'CCusto
        FraFase(321).Visible = True: FraFase(321).Top = FraFase(311).Height + FraFase(311).Top + 200: HScrolPico(2) = FraFase(321).Top  'Empresa Hist
        HScroll.Max = 2
    End If
    '****************************************************************************************************************************
    If OptTipo(6).Value = True Then
        FraOpt.Caption = "CONFIRME PARAMETROS PARA AS [VENDAS]"
        FraFase(301).Visible = True: FraFase(301).Top = 200: HScrolPico(0) = FraFase(301).Top                                           'Data
        FraFase(311).Visible = True: FraFase(311).Top = FraFase(301).Height + FraFase(301).Top + 200: HScrolPico(1) = FraFase(311).Top  'CCusto
        FraFase(321).Visible = True: FraFase(321).Top = FraFase(311).Height + FraFase(311).Top + 200: HScrolPico(2) = FraFase(321).Top  'Empresa Hist
        HScroll.Max = 2
    End If
    '****************************************************************************************************************************
    If OptTipo(7).Value = True Then
        FraOpt.Caption = "CONFIRME PARAMETROS PARA AS [ECFS]"
        FraFase(301).Visible = True: FraFase(301).Top = 200: HScrolPico(0) = FraFase(301).Top                                           'Data
        FraFase(311).Visible = True: FraFase(311).Top = FraFase(301).Height + FraFase(301).Top + 200: HScrolPico(1) = FraFase(311).Top  'CCusto
        FraFase(321).Visible = True: FraFase(321).Top = FraFase(311).Height + FraFase(311).Top + 200: HScrolPico(2) = FraFase(321).Top  'Empresa Hist
        HScroll.Max = 2
    End If
End Sub
Private Sub HScroll_Change()
    FraNavega.Top = -HScrolPico(HScroll.Value) + 200
End Sub
Private Sub CmdOk_Click()
    If ListaEmpresaSelecionado.ListCount = 0 Then
        Me.Hide
        MsgBox "Selecione pelo menos uma Empresa ...", vbExclamation, "Atenção"
        Me.Show
        ListaEmpresa.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    SQL = "DELETE  ContImpOpt WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    AbreTabela.SqlSELECT (SQL)
    For A = 101 To 999
        On Error GoTo 100
        If Opt(A).Value = True Then
            SQL = "INSERT INTO ContImpOpt (Empresa,Opcao) VALUES("
            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ","
            SQL = SQL + AspTip + MFormat(A, "###") + AspTip + ")"
            AbreTabela.SqlSELECT (SQL)
            GoTo 200
        End If
100
        Resume 200
200
        On Error GoTo 0
    Next A
    '****************************************************************************************************************************
    CmdOk.Enabled = False
    FraCod.Enabled = False
    FraData.Enabled = False
    FraBase.Enabled = False
    FraEmp.Enabled = False
    '****************************************************************************************************************************
    If OptTipo(1).Value = True Then Tipo = "[GEMS]"
    If OptTipo(2).Value = True Then Tipo = "[FINANCEIRO]"
    If OptTipo(3).Value = True Then Tipo = "[FOLHA]"
    If OptTipo(4).Value = True Then Tipo = "[ALMOXARIFADO]"
    If OptTipo(5).Value = True Then Tipo = "[CAF]"
    If OptTipo(6).Value = True Then Tipo = "[VENDAS]"
    If OptTipo(7).Value = True Then Tipo = "[ECFS]"
    '****************************************************************************************************************************
    '********************************************* EMPRESA SIMPLES 01RPA 02RES 03RPA/DISPENSADO 04SIMPLES ***********************
    '****************************************************************************************************************************
    SQL = " SELECT RegTrib FROM LivCadEmpresa WHERE Codigo = " + AspTip + Left(ListaEmpresaSelecionado.List(0), 2) + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    EmpresaSimples = False: If TblCons("RegTrib") = "03" Or TblCons("RegTrib") = "04" Then EmpresaSimples = True
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Close #1
    Open "F:\Integrado\" + CaminhoOracle + "\Tmp\Contabil_" + Usuariooracle + ".Txt" For Output As #1
    Print #1, UCase("Lançamentos INVALIDOS PARA O LOTE :" + TxtLote)
    Print #1,
    '****************************************************************************************************************************
    Close #2
    Open "F:\Integrado\" + CaminhoOracle + "\Tmp\ContabilNC_" + Usuariooracle + ".Txt" For Output As #2
    Print #2, UCase("Lançamentos Não Contábeis PARA O LOTE :" + TxtLote)
    Print #2,
    '****************************************************************************************************************************
    '********************************************* GEMS *************************************************************************
    '****************************************************************************************************************************
    If OptTipo(1).Value = True Then Gems
    '****************************************************************************************************************************
    '********************************************* FINANCEIRO *******************************************************************
    '****************************************************************************************************************************
    If OptTipo(2).Value = True Then Financeiro
    '****************************************************************************************************************************
    '********************************************* FOLHA ************************************************************************
    '****************************************************************************************************************************
    If OptTipo(3).Value = True Then
        Folha
        FolhaFerias
        Folha13Sal
    End If
    '****************************************************************************************************************************
    '********************************************* ALMOXARIFADO *****************************************************************
    '****************************************************************************************************************************
    If OptTipo(4).Value = True Then Almoxarifado
    '****************************************************************************************************************************
    '********************************************* PATRIMONIO *******************************************************************
    '****************************************************************************************************************************
    If OptTipo(5).Value = True Then Patrimonio
    '****************************************************************************************************************************
    '********************************************* FATURAMENTO ******************************************************************
    '****************************************************************************************************************************
    If OptTipo(6).Value = True Then Faturamento
    '****************************************************************************************************************************
    '********************************************* ECFS *************************************************************************
    '****************************************************************************************************************************
    If OptTipo(7).Value = True Then Ecfs
    '****************************************************************************************************************************
    Vinculo_ContLancamento (TblWorkEmp("Data"))
    '****************************************************************************************************************************
    Unload Me
End Sub
Private Sub TxtDataIni_GotFocus()
    TxtDataIni.SelStart = 0
    TxtDataIni.SelLength = Len(TxtDataIni)
End Sub
Private Sub TxtDataIni_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDataIni_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataIni_LostFocus()
    If TxtDataIni <> "" Then
        MascTip = "##/##/####": MascCpo = TxtDataIni: Mascara: TxtDataIni = MascRet
        If Format(TxtDataIni, "MMYYYY") <> Format(TblWorkEmp("Data"), "MMYYYY") Then TxtDataIni = DataIni: TxtDataIni.SetFocus
    End If
End Sub
Private Sub TxtDataFin_GotFocus()
    TxtDataFin.SelStart = 0
    TxtDataFin.SelLength = Len(TxtDataFin)
End Sub
Private Sub TxtDataFin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDataFin_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataFin_LostFocus()
    If TxtDataFin <> "" Then
        MascTip = "##/##/####": MascCpo = TxtDataFin: Mascara: TxtDataFin = MascRet
        If Format(TxtDataFin, "MMYYYY") <> Format(TblWorkEmp("Data"), "MMYYYY") Then TxtDataFin = DataFin: TxtDataFin.SetFocus
        If Right(TxtDataIni, 7) <> Right(TxtDataFin, 7) Then
            TxtDataIni.SetFocus
        End If
    End If
End Sub
Private Sub TxtLote_GotFocus()
    TxtLote.SelStart = 0
    TxtLote.SelLength = Len(TxtLote)
    TxtLote.BackColor = &H80000016
End Sub
Private Sub TxtLote_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtLote_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtLote_LostFocus()
    TxtLote.BackColor = &H80000005
    If Len(TxtLote) <> 0 Then
        MascTip = "######": MascCpo = TxtLote: Mascara: TxtLote = MascRet
    End If
End Sub
Private Sub Gems()
    '****************************************************************************************************************************
    Dim OkkLancamento As Boolean
    Dim Valor  As Double
    '****************************************************************************************************************************
    Sistema = "GEMS"
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "SELECT COUNT(*) FROM EstGems " + Chr(13)
    SQL = SQL + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "Empresa") + Chr(13)
    SQL = SQL + " AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13) ' PARA TESTE
    SQL = SQL + " AND  (" + Chr(13)
    SQL = SQL + "       TipoGems = " + AspTip + "1" + AspTip + Chr(13)
    SQL = SQL + "       OR  " + Chr(13)
    SQL = SQL + "       (TipoGems = " + AspTip + "2" + AspTip + " AND EmpresaEntrada = Empresa )" + Chr(13)
    SQL = SQL + "      )" + Chr(13)
    SQL = SQL + " AND   ValorContabil > " + MSqlNum(0) + Chr(13)
    SQL = SQL + " AND   NVL(RegContabil,'0000000000') = '0000000000'" + Chr(13)                           ' PARA TESTE
    'SQL = SQL + " AND   Registro = '48########013628'"                                                           ' PARA TESTE
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If TblCons(0) <> 0 Then
        Termometro.Visible = True
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = TblCons(0)
    Else
        Me.Hide
        Screen.MousePointer = 0
        MsgBox "Não existe Lançamentos para serem efetivados", vbExclamation, "Atenção ..."
        Exit Sub
    End If
    '****************************************************************************************************************************
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + Usuariooracle + ".RateioTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "CREATE TABLE " + Usuariooracle + ".RateioTmp" + Chr(13)
    SQL = SQL + " (" + Chr(13)
    SQL = SQL + "  TipoMovimento      VARCHAR2(3)," + Chr(13)
    SQL = SQL + "  Valor              NUMBER(16,2)," + Chr(13)
    SQL = SQL + "  Ipi                NUMBER(16,2)" + Chr(13)
    SQL = SQL + " )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    RegContabil = TblWorkEmp("Empresa") + Mid(PFormat(MVal(PSqlMaxReg("ContLancamento", , True)), "##########"), 3)
    '****************************************************************************************************************************
    Titulo = Me.Caption: DoEvents
    '****************************************************************************************************************************
    SQL = "SELECT * FROM EstGems " + Chr(13)
    SQL = SQL + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "Empresa") + Chr(13)
    SQL = SQL + " AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13) ' PARA TESTE
    SQL = SQL + " AND  (" + Chr(13)
    SQL = SQL + "       TipoGems = " + AspTip + "1" + AspTip + Chr(13)
    SQL = SQL + "       OR  " + Chr(13)
    SQL = SQL + "       (TipoGems = " + AspTip + "2" + AspTip + " AND EmpresaEntrada = Empresa )" + Chr(13)
    SQL = SQL + "      )" + Chr(13)
    SQL = SQL + " AND   ValorContabil > " + MSqlNum(0) + Chr(13)
    SQL = SQL + " AND   NVL(RegContabil,'0000000000') = '0000000000'"                                    ' PARA TESTE
   'SQL = SQL + " AND   Registro = '48########013628'"                                                           ' PARA TESTE
    SQL = SQL + " ORDER BY Data , Registro"
    '****************************************************************************************************************************
    Set TblConsGems = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsGems.EOF) Then
        TblConsGems.MoveFirst
        While Not (TblConsGems.EOF)
            '********************************************************************************************************************
            Arquivo.BeginTrans
            '********************************************************************************************************************
            OkkLancamento = True
            Me.Caption = "CARREGANDO GEMS : " + Format(TblConsGems("Data"), "DD/MM/YYYY") + "  " + TblConsGems("Registro")
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            If Opt(312).Value = True Then
               CCustoEmpresa = "000" + TblConsGems("Empresa")
            End If
           '********************************************************************************************************************
            HisEmpresa = ""
            If Opt(321).Value = True Then
                For A = 0 To ListaEmpresaSelecionado.ListCount - 1
                    If Left(ListaEmpresaSelecionado.List(A), 2) = TblConsGems("Empresa") Then
                        HisEmpresa = " " + ListaEmpresaSelecionado.List(A)
                        Exit For
                    End If
                Next A
            End If
            '********************************************************************************************************************
            '************************************* EMITENTE *********************************************************************
            '********************************************************************************************************************
            SQL = "SELECT Razao,ContaContabil FROM CadFornecedor "
            SQL = SQL + " WHERE Codigo = " + AspTip + TblConsGems("DocumentoEmitente") + AspTip
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            Emitente = TblCons("Razao")
            ContaContabil = TblCons("ContaContabil")
            Set TblCons = Nothing
            '********************************************************************************************************************
            '************************************* DATA DO LANCAMENTO ***********************************************************
            '********************************************************************************************************************
            If Opt(301).Value = True Then DataLcto = TblConsGems("Data")
            If Opt(302).Value = True Then DataLcto = MDataUlt(TblWorkEmp("Data"))
            '********************************************************************************************************************
            Total = MVal(TblConsGems("ValorContabil"))
            '********************************************************************************************************************
            '************************************* APLICACOES *******************************************************************
            '********************************************************************************************************************
            SQL = " DELETE " + Usuariooracle + ".RateioTmp"
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            '********************************************************************************************************************
            '************************************* PROPORCIONAL DE PAUTA FISCAL *************************************************
            '********************************************************************************************************************
            PerPauta = 1
            If TblConsGems("PautaFiscal") <> 0 Then
                PerPauta = 1 + ((TblConsGems("PautaFiscal") - TblConsGems("BaseIcms")) / TblConsGems("BaseIcms"))
            End If
            '********************************************************************************************************************
            If Opt(101).Value = True Then
                SQL = "SELECT COUNT(*) FROM EstGemsFiscais" + Chr(13)
                SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsGems("Registro"))
                Set TblConsTp = AbreTabela.SqlSELECT(SQL)
                If TblConsTp(0) <> 0 Then
                    SQL = " INSERT INTO " + Usuariooracle + ".RateioTmp" + Chr(13)
                    SQL = SQL + " SELECT " + Chr(13)
                    SQL = SQL + " TipoMovimento," + Chr(13)
                    SQL = SQL + " ROUND(SUM((IcmsBase / " + MSqlNum(PerPauta) + ") + IcmsIsento + IcmsOutras + IcmsSt + IpiCredito),2)," + Chr(13)
                    SQL = SQL + " ROUND(Sum(IpiCredito),2)" + Chr(13)
                    SQL = SQL + " FROM EstGemsFiscais" + Chr(13)
                    SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsGems("Registro")) + Chr(13)
                    SQL = SQL + " GROUP BY TipoMovimento" + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                Else
                    SQL = "SELECT COUNT(*) FROM EstGemsAplicacao" + Chr(13)
                    SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsGems("Registro"))
                    Set TblConsApl = AbreTabela.SqlSELECT(SQL)
                    If TblConsApl(0) <> 0 Then
                        SQL = " INSERT INTO " + Usuariooracle + ".RateioTmp" + Chr(13)
                        SQL = SQL + " SELECT " + Chr(13)
                        SQL = SQL + " TipoMovimento," + Chr(13)
                        SQL = SQL + " SUM(Valor)," + Chr(13)
                        SQL = SQL + " 0 AS Ipi" + Chr(13)
                        SQL = SQL + " FROM EstGemsAplicacao" + Chr(13)
                        SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsGems("Registro"))
                        SQL = SQL + " GROUP BY TipoMovimento"
                        AbreTabela.SqlSELECT (SQL)
                    Else
                        SQL = " INSERT INTO " + Usuariooracle + ".RateioTmp" + Chr(13)
                        SQL = SQL + " SELECT " + Chr(13)
                        SQL = SQL + " TipoMovimento," + Chr(13)
                        SQL = SQL + " ValorContabil,Ipi" + Chr(13)
                        SQL = SQL + " FROM EstGems" + Chr(13)
                        SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsGems("Registro"))
                        AbreTabela.SqlSELECT (SQL)
                    End If
                End If
            End If
            If Opt(102).Value = True Then
                SQL = " INSERT INTO " + Usuariooracle + ".RateioTmp" + Chr(13)
                SQL = SQL + " SELECT " + Chr(13)
                SQL = SQL + " TipoMovimento," + Chr(13)
                SQL = SQL + " ValorContabil,Ipi" + Chr(13)
                SQL = SQL + " FROM EstGems" + Chr(13)
                SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsGems("Registro"))
                AbreTabela.SqlSELECT (SQL)
            End If
            '********************************************************************************************************************
            SQL = " SELECT TipoMovimento,SUM(Valor) AS Valor,SUM(Ipi) AS ValorIpi " + Chr(13)
            SQL = SQL + " FROM " + Usuariooracle + ".RateioTmp" + Chr(13)
            SQL = SQL + " GROUP BY TipoMovimento"
            Set TblConsApl = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsApl.EOF) Then
                TblConsApl.MoveFirst
                While Not (TblConsApl.EOF)
                    TipoMovimento = TblConsApl("TipoMovimento")
                    TipoMovimentoValor = TblConsApl("Valor")
                    TipoMovimentoValorIpi = TblConsApl("ValorIpi")
                    '************************************************************************************************************
                    '***************************** TIPO DE MOVIMENTO FISCAL *****************************************************
                    '************************************************************************************************************
                    SQL = "SELECT Nome, Contabilidade, Debite, Credite, Icms, Pis, Cofins, Ipi, Irrf , Inss,Codigo FROM CadTipoMovimento " + Chr(13)
                    SQL = SQL + " WHERE Codigo = " + MSqlStr(TipoMovimento) + Chr(13)
                    Set TblCons = AbreTabela.SqlSELECT(SQL)
                    ContabilLancamento = TblCons("Contabilidade"): ContabilTipoCodigo = TblCons("Codigo")
                    Contabilidade = "": If Not (IsNull(TblCons("Contabilidade"))) Then Contabilidade = TblCons("Contabilidade")
                    Debite = "0000000000000": If Not (IsNull(TblCons("Debite"))) Then Debite = TblCons("Debite")
                    Credite = "0000000000000": If Not (IsNull(TblCons("Credite"))) Then Credite = TblCons("Credite")
                    If MVal(ContaContabil) <> 0 Then
                        SQL = "SELECT Classificacao From ContPlano Where Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " And SubStr(Redutor,1,5) = " + MSqlStr(ContaContabil)
                        Set TblConsPL = AbreTabela.SqlSELECT(SQL)
                        Credite = TblConsPL("Classificacao")
                        Set TblConsPL = Nothing
                    End If
                    Historico = "": If Not (IsNull(TblCons("Nome"))) Then Historico = Trim(TblCons("Nome"))
                    Icms = "": If Not (IsNull(TblCons("Icms"))) Then Icms = Trim(TblCons("Icms"))
                    Pis = "": If Not (IsNull(TblCons("Pis"))) Then Pis = Trim(TblCons("Pis"))
                    Cofins = "": If Not (IsNull(TblCons("Cofins"))) Then Cofins = Trim(TblCons("Cofins"))
                    Ipi = "": If Not (IsNull(TblCons("Ipi"))) Then Ipi = Trim(TblCons("Ipi"))
                    Irrf = "": If Not (IsNull(TblCons("Irrf"))) Then Irrf = Trim(TblCons("Irrf"))
                    Inss = "": If Not (IsNull(TblCons("Inss"))) Then Inss = Trim(TblCons("Inss"))
                    Set TblCons = Nothing
                    '************************************************************************************************************
                    If EmpresaSimples = True Then Icms = "": Pis = "": Cofins = ""
                    '************************************************************************************************************
                    '***************************** LOTE DO LANCAMENTO ***********************************************************
                    '************************************************************************************************************
                    Lote = Left(TxtLote, 3) + TipoMovimento
                    '************************************************************************************************************
                    '***************************** HISTORICO DO LANCAMENTO ******************************************************
                    '************************************************************************************************************
                    HistLcto = Historico + " DOC.N." + TblConsGems("DocumentoEspecie") + "-" + TblConsGems("Documento") + " EMISSÃO:" + Format(TblConsGems("DocumentoData"), "DD/MM/YY") + " DE " + Emitente + HisEmpresa
                    '************************************************************************************************************
                    '***************************** VALOR DO LANCAMENTO **********************************************************
                    '************************************************************************************************************
                    Valor = MVal(TipoMovimentoValor)
                    '************************************************************************************************************
                    Vinculo = "10"
                    FezLancamento = False
                    GoSub Lancamento
                    '************************************************************************************************************
                    If FezLancamento = True Then
                        '********************************************************************************************************
                        '************************* ICMS *************************************************************************
                        '********************************************************************************************************
                        SQL = "SELECT Nome, Debite, Credite,Contabilidade ,Codigo FROM CadTipoMovimento "
                        SQL = SQL + " WHERE Codigo = " + MSqlStr(Icms)
                        Set TblCons = AbreTabela.SqlSELECT(SQL)
                        If Not (TblCons.EOF) Then
                            ContabilLancamento = TblCons("Contabilidade"): ContabilTipoCodigo = TblCons("Codigo")
                            Debite = "0000000000000": If Not (IsNull(TblCons("Debite"))) Then Debite = TblCons("Debite")
                            Credite = "0000000000000": If Not (IsNull(TblCons("Credite"))) Then Credite = TblCons("Credite")
                            Historico = "": If Not (IsNull(TblCons("Nome"))) Then Historico = Trim(TblCons("Nome"))
                            '****************************************************************************************************
                            '********************* LOTE DO LANCAMENTO ***********************************************************
                            '****************************************************************************************************
                            Lote = Left(TxtLote, 3) + Icms
                            '****************************************************************************************************
                            '********************* HISTORICO DO LANCAMENTO ******************************************************
                            '****************************************************************************************************
                            HistLcto = Historico + " DOC.N." + TblConsGems("DocumentoEspecie") + "-" + TblConsGems("Documento") + " EMISSÃO:" + Format(TblConsGems("DocumentoData"), "DD/MM/YY") + " DE " + Emitente + HisEmpresa
                            '****************************************************************************************************
                            '********************* VALOR DO LANCAMENTO **********************************************************
                            '****************************************************************************************************
                            Valor = MVal(TblConsGems("Icms"))
                            '****************************************************************************************************
                            Vinculo = "11"
                            GoSub Lancamento
                            '****************************************************************************************************
                        End If
                        Set TblCons = Nothing
                        '********************************************************************************************************
                        '************************* IPI **************************************************************************
                        '********************************************************************************************************
                        SQL = "SELECT Nome, Debite, Credite,Contabilidade ,Codigo FROM CadTipoMovimento "
                        SQL = SQL + " WHERE Codigo = " + MSqlStr(Ipi)
                        Set TblCons = AbreTabela.SqlSELECT(SQL)
                        If Not (TblCons.EOF) Then
                            ContabilLancamento = TblCons("Contabilidade"): ContabilTipoCodigo = TblCons("Codigo")
                            Debite = "0000000000000": If Not (IsNull(TblCons("Debite"))) Then Debite = TblCons("Debite")
                            Credite = "0000000000000": If Not (IsNull(TblCons("Credite"))) Then Credite = TblCons("Credite")
                            Historico = "": If Not (IsNull(TblCons("Nome"))) Then Historico = Trim(TblCons("Nome"))
                            '****************************************************************************************************
                            '********************* LOTE DO LANCAMENTO ***********************************************************
                            '****************************************************************************************************
                            Lote = Left(TxtLote, 3) + Ipi
                            '****************************************************************************************************
                            '********************* HISTORICO DO LANCAMENTO ******************************************************
                            '****************************************************************************************************
                            HistLcto = Historico + " DOC.N." + TblConsGems("DocumentoEspecie") + "-" + TblConsGems("Documento") + " EMISSÃO:" + Format(TblConsGems("DocumentoData"), "DD/MM/YY") + " DE " + Emitente + HisEmpresa
                            '****************************************************************************************************
                            '********************* VALOR DO LANCAMENTO **********************************************************
                            '****************************************************************************************************
                            Valor = MVal(TblConsGems("Ipi"))
                            '****************************************************************************************************
                            Vinculo = "12"
                            GoSub Lancamento
                            '****************************************************************************************************
                        End If
                        Set TblCons = Nothing
                        '********************************************************************************************************
                        '************************* PIS **************************************************************************
                        '********************************************************************************************************
                        If Val(Pis) <> 0 Then
                            SQL = "SELECT SUM(LivPisCofinsGems.PisBase) AS PisBase, SUM(LivPisCofinsGems.PisImposto) AS PisImposto FROM LivPisCofinsGems " + Chr(13)
                            SQL = SQL + " WHERE LivPisCofinsGems.Gems  = " + MSqlStr(TblConsGems("Registro"))
                            Set TblConsTmp = AbreTabela.SqlSELECT(SQL)
                            If Not (TblConsTmp.EOF) Then
                                '************************************************************************************************
                                PisBase = MVal(TblConsTmp("PisBase"))
                                PisImposto = MVal(MFormat(TblConsTmp("PisImposto"), "99999999999999#,##"))
                                Set TblConsTmp = Nothing
                                '************************************************************************************************
                                If PisImposto > 0 Then
                                    '************************************************************************************************
                                    PerPis = (TipoMovimentoValor - TipoMovimentoValorIpi) / (Total - MVal(TblConsGems("Ipi")))
                                    '************************************************************************************************
                                    SQL = "SELECT Nome, Debite, Credite,Contabilidade ,Codigo FROM CadTipoMovimento "
                                    SQL = SQL + " WHERE Codigo = " + AspTip + Pis + AspTip
                                    Set TblConsTmp = AbreTabela.SqlSELECT(SQL)
                                    If Not (TblConsTmp.EOF) Then
                                        ContabilLancamento = TblConsTmp("Contabilidade"): ContabilTipoCodigo = TblConsTmp("Codigo")
                                        Debite = "0000000000000": If Not (IsNull(TblConsTmp("Debite"))) Then Debite = TblConsTmp("Debite")
                                        Credite = "0000000000000": If Not (IsNull(TblConsTmp("Credite"))) Then Credite = TblConsTmp("Credite")
                                        Historico = "": If Not (IsNull(TblConsTmp("Nome"))) Then Historico = Trim(TblConsTmp("Nome"))
                                        MascTip = "9999.99#,##": MascCpo = TotalPis: Mascara: BaseCalc = Trim(MascRet)
                                        MascTip = "9999.99#,##": MascCpo = TotalBaseContabil: Mascara: BaseCont = Trim(MascRet)
                                        MascTip = "9999.99#,##": MascCpo = PisBase: Mascara
                                        Historico = Historico + " BASE R$" + Trim(MascRet)
                                        Valor = MVal(Int(PisImposto * PerPis * 100 + 0.5) / 100)
                                        Lote = Left(TxtLote, 3) + Pis
                                        '****************************************************************************************
                                        '********* HISTORICO DO LANCAMENTO ******************************************************
                                        '****************************************************************************************
                                        HistLcto = Historico + " DOC.N." + TblConsGems("DocumentoEspecie") + "-" + TblConsGems("Documento") + " EMISSÃO:" + Format(TblConsGems("DocumentoData"), "DD/MM/YY") + " DE " + Emitente + HisEmpresa
                                        '****************************************************************************************
                                        Vinculo = "13"
                                        GoSub Lancamento
                                    End If
                                    Set TblConsTmp = Nothing
                                End If
                            End If
                        End If
                        '********************************************************************************************************
                        '************************* COFINS ***********************************************************************
                        '********************************************************************************************************
                        If Val(Cofins) <> 0 Then
                            SQL = "SELECT SUM(CofinsBase) AS CofinsBase, SUM(CofinsImposto) AS CofinsImposto, SUM(CofinsImposto) AS CofinsImposto FROM LivPisCofinsGems "
                            SQL = SQL + " WHERE LivPisCofinsGems.Gems  = " + MSqlStr(TblConsGems("Registro"))
                            Set TblConsTmp = AbreTabela.SqlSELECT(SQL)
                            If Not (TblConsTmp.EOF) Then
                                '************************************************************************************************
                                CofinsBase = MVal(TblConsTmp("CofinsBase"))
                                CofinsImposto = MVal(MFormat(TblConsTmp("CofinsImposto"), "99999999999999#,##"))
                                Set TblConsTmp = Nothing
                                '************************************************************************************************
                                If CofinsImposto > 0 Then
                                    '************************************************************************************************
                                    PerCofins = (TipoMovimentoValor - TipoMovimentoValorIpi) / (Total - MVal(TblConsGems("Ipi")))
                                    '************************************************************************************************
                                    SQL = "SELECT Nome, Debite, Credite,Contabilidade ,Codigo FROM CadTipoMovimento "
                                    SQL = SQL + " WHERE Codigo = " + AspTip + Cofins + AspTip
                                    Set TblConsTmp = AbreTabela.SqlSELECT(SQL)
                                    If Not (TblConsTmp.EOF) Then
                                        ContabilLancamento = TblConsTmp("Contabilidade"): ContabilTipoCodigo = TblConsTmp("Codigo")
                                        Debite = "0000000000000": If Not (IsNull(TblConsTmp("Debite"))) Then Debite = TblConsTmp("Debite")
                                        Credite = "0000000000000": If Not (IsNull(TblConsTmp("Credite"))) Then Credite = TblConsTmp("Credite")
                                        Historico = "": If Not (IsNull(TblConsTmp("Nome"))) Then Historico = Trim(TblConsTmp("Nome"))
                                        MascTip = "9999.99#,##": MascCpo = TotalCofins: Mascara: BaseCalc = Trim(MascRet)
                                        MascTip = "9999.99#,##": MascCpo = TotalBaseContabil: Mascara: BaseCont = Trim(MascRet)
                                        MascTip = "9999.99#,##": MascCpo = CofinsBase: Mascara
                                        Historico = Historico + " BASE R$" + Trim(MascRet)
                                        Valor = MVal(Int(CofinsImposto * PerCofins * 100 + 0.5) / 100)
                                        Lote = Left(TxtLote, 3) + Cofins
                                        '****************************************************************************************
                                        '********* HISTORICO DO LANCAMENTO ******************************************************
                                        '****************************************************************************************
                                        HistLcto = Historico + " DOC.N." + TblConsGems("DocumentoEspecie") + "-" + TblConsGems("Documento") + " EMISSÃO:" + Format(TblConsGems("DocumentoData"), "DD/MM/YY") + " DE " + Emitente + HisEmpresa
                                        '****************************************************************************************
                                        Vinculo = "14"
                                        GoSub Lancamento
                                    End If
                                    Set TblConsTmp = Nothing
                                End If
                            End If
                        End If
                        '********************************************************************************************************
                        '************************* IRRF *************************************************************************
                        '********************************************************************************************************
                        '************************* INSS *************************************************************************
                        '********************************************************************************************************
                        '********************************************************************************************************
                        '************************* DESCONTOS ********************************************************************
                        '********************************************************************************************************
                        SQL = " SELECT TipoMovimento , Valor " + Chr(13)
                        SQL = SQL + " FROM EstGemsDesc " + Chr(13)
                        SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsGems("Registro"))
                        SQL = SQL + " AND   TipoMovimento NOT IN (SELECT TipoMovimento FROM EstGemsAplicacao WHERE Registro = " + MSqlStr(TblConsGems("Registro")) + ")" + Chr(13)
                        Set TblEstGemsDesc = AbreTabela.SqlSELECT(SQL)
                        If Not (TblEstGemsDesc.EOF) Then
                            SQL = " SELECT SUM(Valor) AS Valor "
                            SQL = SQL + " FROM  EstGemsDesc "
                            SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsGems("Registro"))
                            Set TblCons = AbreTabela.SqlSELECT(SQL)
                            ValorDescRat = TblCons("Valor")
                            Set TblCons = Nothing
                            TblEstGemsDesc.MoveFirst
                            While Not (TblEstGemsDesc.EOF)
                                '************************************************************************************************
                                '***************** CLASSIFICACAO DO CREDITE *****************************************************
                                '************************************************************************************************
                                SQL = "SELECT Debite, Nome, Credite,Contabilidade ,Codigo FROM CadTipoMovimento "
                                SQL = SQL + " WHERE Codigo = " + AspTip + TblEstGemsDesc("TipoMovimento") + AspTip
                                Set TblCons = AbreTabela.SqlSELECT(SQL)
                                ContabilLancamento = TblCons("Contabilidade"): ContabilTipoCodigo = TblCons("Codigo")
                                Debite = "0000000000000": If Not (IsNull(TblCons("Debite"))) Then Debite = TblCons("Debite")
                                Credite = "0000000000000": If Not (IsNull(TblCons("Credite"))) Then Credite = TblCons("Credite")
                                Historico = "": If Not (IsNull(TblCons("Nome"))) Then Historico = Trim(TblCons("Nome"))
                                '************************************************************************************************
                                '***************** LOTE DO LANCAMENTO ***********************************************************
                                '************************************************************************************************
                                Lote = Left(TxtLote, 3) + TblEstGemsDesc("TipoMovimento")
                                '************************************************************************************************
                                '***************** HISTORICO DO LANCAMENTO ******************************************************
                                '************************************************************************************************
                                HistLcto = Historico + " DOC.N." + TblConsGems("DocumentoEspecie") + "-" + TblConsGems("Documento") + " EMISSÃO:" + Format(TblConsGems("DocumentoData"), "DD/MM/YY") + " DE " + Emitente + HisEmpresa
                                '************************************************************************************************
                                '***************** VALOR DO LANCAMENTO **********************************************************
                                '************************************************************************************************
                                Valor = MVal(TblEstGemsDesc("Valor"))
                                '************************************************************************************************
                                GoSub Lancamento
                                '************************************************************************************************
                                Set TblCons = Nothing
                                TblEstGemsDesc.MoveNext
                            Wend
                        End If
                        Set TblEstGemsDesc = Nothing
                    End If
                    TblConsApl.MoveNext
                Wend
            End If
            Set TblConsApl = Nothing
1000
            '********************************************************************************************************************
            SQL = "UPDATE EstGems SET " + Chr(13)
            SQL = SQL + " RegContabil = " + MSqlStr("0000000000") + Chr(13)
            SQL = SQL + " WHERE Registro IN (" + Chr(13)
            SQL = SQL + "                   SELECT Registro FROM EstGems " + Chr(13)
            SQL = SQL + "                   " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "Empresa") + Chr(13)
            SQL = SQL + "                   AND   Data =  " + MSqlDat(TblConsGems("Data")) + Chr(13)
            SQL = SQL + "                   AND  (" + Chr(13)
            SQL = SQL + "                         TipoGems = " + AspTip + "1" + AspTip + Chr(13)
            SQL = SQL + "                         OR  " + Chr(13)
            SQL = SQL + "                        (TipoGems = " + AspTip + "2" + AspTip + " AND EmpresaEntrada = Empresa)" + Chr(13)
            SQL = SQL + "                         )" + Chr(13)
            SQL = SQL + "                   AND   ValorContabil > " + MSqlNum(0) + Chr(13)
            SQL = SQL + "                   AND   NVL(RegContabil,'0000000000') = '0000000000'" + Chr(13)
            SQL = SQL + "                   )" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            Arquivo.CommitTrans
            '********************************************************************************************************************
            TblConsGems.MoveNext
        Wend
    End If
    Set TblConsGems = Nothing
    Termometro.Visible = False
    Me.Caption = Titulo
    Screen.MousePointer = 0
    Close #1
    Close #2
    Exit Sub
Lancamento:
    If Valor < 0.01 Then Return
    Valor = Round(Valor, 2)
    If Val(Mid(Debite, 7, 5)) = 0 Or Val(Mid(Credite, 7, 5)) = 0 Then
        If ContabilTipoCodigo = "000" Then Return
        If ContabilLancamento = "X" Then
            Print #1, "TIPO : "; ContabilTipoCodigo; "/"; Right(Lote, 3); " ";
            Print #1, "GEMS : "; TblConsGems("Registro"); " ";
            MascTip = "#####-#": MascCpo = Debite: Mascara
            Print #1, "DEBITE  : "; MascRet; " ";
            MascTip = "#####-#": MascCpo = Credite: Mascara
            Print #1, "CREDITE : "; MascRet; " ";
            Print #1, "Debito ou Credito Zerado       ";
            Print #1, HistLcto
        Else
            Print #2, "TIPO : "; ContabilTipoCodigo; "/"; Right(Lote, 3); " ";
            Print #2, "GEMS : "; TblConsGems("Registro"); " ";
            MascTip = "#####-#": MascCpo = Debite: Mascara
            Print #2, "DEBITE  : "; MascRet; " ";
            MascTip = "#####-#": MascCpo = Credite: Mascara
            Print #2, "CREDITE : "; MascRet; " ";
            Print #2, "Debito ou Credito Zerado       ";
            Print #2, HistLcto
        End If
        Return
    End If
    '****************************************************************************************************************************
    ClassDebite = Debite
    ClassCredite = Credite
    '****************************************************************************************************************************
    SQL = "SELECT Redutor FROM ContPlano "
    SQL = SQL + " WHERE Classificacao = " + MSqlStr(Debite)
    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsOk = AbreTabela.SqlSELECT(SQL)
    If TblConsOk.EOF Then
        If ContabilTipoCodigo = "000" Then GoTo 1000
        If ContabilLancamento = "X" Then
            Print #1, "TIPO : "; ContabilTipoCodigo; "/"; Right(Lote, 3); " ";
            Print #1, "GEMS : "; TblConsGems("Registro"); " ";
            MascTip = "#####-#": MascCpo = Debite: Mascara
            Print #1, "DEBITE  : "; MascRet; " ";
            MascTip = "#####-#": MascCpo = Credite: Mascara
            Print #1, "CREDITE : "; MascRet; " ";
            Print #1, "Debito Não Cadastrado          ";
            Print #1, HistLcto
        Else
            Print #2, "TIPO : "; ContabilTipoCodigo; "/"; Right(Lote, 3); " ";
            Print #2, "GEMS : "; TblConsGems("Registro"); " ";
            MascTip = "#####-#": MascCpo = Debite: Mascara
            Print #2, "DEBITE  : "; MascRet; " ";
            MascTip = "#####-#": MascCpo = Credite: Mascara
            Print #2, "CREDITE : "; MascRet; " ";
            Print #2, "Debito Não Cadastrado          ";
            Print #2, HistLcto
        End If
        Set TblConsOk = Nothing
        GoTo 1000
    Else
        Debite = TblConsOk("Redutor")
    End If
    Set TblConsOk = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Redutor FROM ContPlano "
    SQL = SQL + " WHERE Classificacao = " + MSqlStr(Credite)
    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsOk = AbreTabela.SqlSELECT(SQL)
    If TblConsOk.EOF Then
        If ContabilTipoCodigo = "000" Then GoTo 1000
        If ContabilLancamento = "X" Then
            Print #1, "TIPO : "; ContabilTipoCodigo; "/"; Right(Lote, 3); " ";
            Print #1, "GEMS : "; TblConsGems("Registro"); " ";
            MascTip = "#####-#": MascCpo = Debite: Mascara
            Print #1, "DEBITE  : "; MascRet; " ";
            MascTip = "#####-#": MascCpo = Credite: Mascara
            Print #1, "CREDITE : "; MascRet; " ";
            Print #1, "Credito Não Cadastrado          ";
            Print #1, HistLcto
        Else
            Print #2, "TIPO : "; ContabilTipoCodigo; "/"; Right(Lote, 3); " ";
            Print #2, "GEMS : "; TblConsGems("Registro"); " ";
            MascTip = "#####-#": MascCpo = Debite: Mascara
            Print #2, "DEBITE  : "; MascRet; " ";
            MascTip = "#####-#": MascCpo = Credite: Mascara
            Print #2, "CREDITE : "; MascRet; " ";
            Print #2, "Credito Não Cadastrado          ";
            Print #2, HistLcto
        End If
        Set TblConsOk = Nothing
        GoTo 1000
    Else
        Credite = TblConsOk("Redutor")
    End If
    Set TblConsOk = Nothing
    '****************************************************************************************************************************
    '********************************************* LANCAMENTO *******************************************************************
    '****************************************************************************************************************************
    RegContabil = PFormat(RegContabil + 1, "{##########}")
    '****************************************************************************************************************************
    SQL = "INSERT INTO ContLancamento (" + Chr(13)
    SQL = SQL + "Empresa ," + Chr(13)
    SQL = SQL + "Registro ," + Chr(13)
    SQL = SQL + "TipoMovimento ," + Chr(13)
    SQL = SQL + "Data ," + Chr(13)
    SQL = SQL + "Lote ," + Chr(13)
    SQL = SQL + "Debite ," + Chr(13)
    SQL = SQL + "Credite ," + Chr(13)
    SQL = SQL + "HistoricoCodigo ," + Chr(13)
    SQL = SQL + "Historico ," + Chr(13)
    SQL = SQL + "Valor ," + Chr(13)
    SQL = SQL + "Efetivado ," + Chr(13)
    SQL = SQL + "Vinculado ," + Chr(13)
    SQL = SQL + "Rateio)" + Chr(13)
    SQL = SQL + "VALUES (" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlStr(RegContabil) + " ," + Chr(13)
    SQL = SQL + MSqlStr(Right(Lote, 3)) + " ," + Chr(13)
    SQL = SQL + MSqlDat(DataLcto) + " ," + Chr(13)
    SQL = SQL + MSqlStr(Lote) + " ," + Chr(13)
    SQL = SQL + MSqlStr(Debite) + " ," + Chr(13)
    SQL = SQL + MSqlStr(Credite) + " ," + Chr(13)
    SQL = SQL + MSqlStr("0000") + " ," + Chr(13)
    SQL = SQL + MSqlStr(HistLcto) + " , " + Chr(13)
    SQL = SQL + MSqlNum(Valor) + " ," + Chr(13)
    SQL = SQL + " NULL" + " ," + Chr(13)
    SQL = SQL + MSqlStr("1") + " ," + Chr(13)
    SQL = SQL + " NULL" + " )"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* VINCULO **********************************************************************
    '****************************************************************************************************************************
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " E.ValorContabil              AS ValorDoc," + Chr(13)
    SQL = SQL + " E.Empresa                    AS Empresa," + Chr(13)
    SQL = SQL + " E.DocumentoEspecie||' '||E.Documento||'/'||NVL(E.DocumentoSerie,'0') AS Documento," + Chr(13)
    SQL = SQL + " E.DocumentoEmitente          AS RefCod," + Chr(13)
    SQL = SQL + " F.Nome                       AS RefNom," + Chr(13)
    SQL = SQL + " F.CnpjCpf                    AS RefCpf," + Chr(13)
    SQL = SQL + " E.TipoGems||'-'||T.Descricao AS RefAux," + Chr(13)
    SQL = SQL + " F.Tipo||'-'||P.Nome          AS RefTipo" + Chr(13)
    SQL = SQL + " FROM EstGems E,CadFornecedor F,EstTipoGems T,CadFornecedorTipo P" + Chr(13)
    SQL = SQL + " WHERE E.DocumentoEmitente = F.Codigo" + Chr(13)
    SQL = SQL + " AND   E.TipoGems = T.Codigo" + Chr(13)
    SQL = SQL + " AND   P.Codigo = F.Tipo" + Chr(13)
    SQL = SQL + " AND   E.Registro = " + MSqlStr(TblConsGems("Registro")) + Chr(13)
    Set TblConsVinc = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO ContLancamentoVinculo (" + Chr(13)
    SQL = SQL + "Registro" + ", " + Chr(13)
    SQL = SQL + "Empresa" + ", " + Chr(13)
    SQL = SQL + "Sequencia" + ", " + Chr(13)
    SQL = SQL + "Tipo" + ", " + Chr(13)
    SQL = SQL + "RefReg" + ", " + Chr(13)
    SQL = SQL + "Valor" + ", " + Chr(13)
    SQL = SQL + "ValorDoc" + ", " + Chr(13)
    SQL = SQL + "EmprReg" + ", " + Chr(13)
    SQL = SQL + "Documento" + ", " + Chr(13)
    SQL = SQL + "RefCod" + ", " + Chr(13)
    SQL = SQL + "RefNom" + ", " + Chr(13)
    SQL = SQL + "RefCpf" + ", " + Chr(13)
    SQL = SQL + "RefAux" + ", " + Chr(13)
    SQL = SQL + "RefTipo" + ") " + Chr(13)
    SQL = SQL + "VALUES ( " + Chr(13)
    SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
    SQL = SQL + MSqlStr("00001") + ", " + Chr(13)                           'Sequencia
    SQL = SQL + MSqlStr(Vinculo) + ", " + Chr(13)                           'Tipo
    SQL = SQL + MSqlStr(TblConsGems("Registro")) + ", " + Chr(13)           'RefReg
    SQL = SQL + MSqlNum(Valor) + ", " + Chr(13)                             'Valor
    SQL = SQL + MSqlNum(TblConsVinc("ValorDoc")) + ", " + Chr(13)           'ValorDoc
    SQL = SQL + MSqlStr(TblConsVinc("Empresa")) + ", " + Chr(13)            'EmprReg
    SQL = SQL + MSqlStr(TblConsVinc("Documento")) + ", " + Chr(13)          'Documento
    SQL = SQL + MSqlStr(TblConsVinc("RefCod")) + ", " + Chr(13)             'RefCod
    SQL = SQL + MSqlStr(TblConsVinc("RefNom")) + ", " + Chr(13)             'RefNom
    SQL = SQL + MSqlStr(TblConsVinc("RefCpf")) + ", " + Chr(13)             'RefCpf
    SQL = SQL + MSqlStr(TblConsVinc("RefAux")) + ", " + Chr(13)             'RefAux
    SQL = SQL + MSqlStr(TblConsVinc("RefTipo")) + ") " + Chr(13)            'RefTipo
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Set TblConsVinc = Nothing
    '****************************************************************************************************************************
    '********************************************* CCUSTO ***********************************************************************
    '****************************************************************************************************************************
    Okk = False: Sequencia = 0
    '****************************************************************************************************************************
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " COUNT(*)                     AS Items," + Chr(13)
    SQL = SQL + " SUM(Valor)                   AS Total" + Chr(13)
    SQL = SQL + " FROM EstGemsAplicacao" + Chr(13)
    SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsGems("Registro")) + Chr(13)
    Set TblConsCCusto = AbreTabela.SqlSELECT(SQL)
    Items = TblConsCCusto("Items")
    Total = TblConsCCusto("Total")
    TotalBase = MVal(Valor)
    Set TblConsCCusto = Nothing
    If Total <> 0 Then
        Okk = True
        '************************************************************************************************************************
        DC = "C": If Left(ClassDebite, 1) = "3" Then DC = "D"
        '************************************************************************************************************************
        SQL = "SELECT " + Chr(13)
        If Opt(312).Value = True Then
               SQL = SQL + " '000'||SUBSTR(Registro,1,2) AS CCusto," + Chr(13)
        Else
               SQL = SQL + " CCusto                       AS CCusto," + Chr(13)
        End If
        SQL = SQL + " SUM(Valor)                   AS Total" + Chr(13)
        SQL = SQL + " FROM EstGemsAplicacao" + Chr(13)
        SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsGems("Registro")) + Chr(13)
        If Opt(312).Value = True Then
               SQL = SQL + " GROUP BY  '000'||SUBSTR(Registro,1,2)"
        Else
               SQL = SQL + " GROUP BY CCusto"
        End If
        Set TblConsCCusto = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsCCusto.EOF) Then
            TblConsCCusto.MoveFirst
            While Not (TblConsCCusto.EOF)
                Sequencia = MFormat(Sequencia + 1, "#####")
                '****************************************************************************************************************
                If MVal(Sequencia) <> MVal(Items) Then
                    ValorRateio = MFormat(Valor * (TblConsCCusto("Total") / Total), "9999999999#.##")
                Else
                    ValorRateio = TotalBase
                End If
                '****************************************************************************************************************
                TotalBase = TotalBase - MVal(ValorRateio)
                '****************************************************************************************************************
                CCustoEmpresa = TblConsCCusto("CCusto")
                '****************************************************************************************************************
                SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
                SQL = SQL + "Registro" + ", " + Chr(13)
                SQL = SQL + "Empresa" + ", " + Chr(13)
                SQL = SQL + "Sequencia" + ", " + Chr(13)
                SQL = SQL + "CCusto" + ", " + Chr(13)
                SQL = SQL + "Valor" + ", " + Chr(13)
                SQL = SQL + "DC" + ") " + Chr(13)
                SQL = SQL + "VALUES ( " + Chr(13)
                SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
                SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
                SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
                SQL = SQL + MSqlStr(TblConsCCusto("CCusto")) + ", " + Chr(13)           'CCusto
                SQL = SQL + MSqlNum(ValorRateio) + ", " + Chr(13)                       'Valor
                SQL = SQL + MSqlStr(DC) + ") " + Chr(13)                                'DC
                AbreTabela.SqlSELECT (SQL)
                TblConsCCusto.MoveNext
            Wend
        End If
        Set TblConsCCusto = Nothing
        '************************************************************************************************************************
        If DC = "D" Then DC = "C" Else DC = "D"
        '************************************************************************************************************************
        Sequencia = MFormat(Sequencia + 1, "#####")
        '************************************************************************************************************************
        SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
        SQL = SQL + "Registro" + ", " + Chr(13)
        SQL = SQL + "Empresa" + ", " + Chr(13)
        SQL = SQL + "Sequencia" + ", " + Chr(13)
        SQL = SQL + "CCusto" + ", " + Chr(13)
        SQL = SQL + "Valor" + ", " + Chr(13)
        SQL = SQL + "DC" + ") " + Chr(13)
        SQL = SQL + "VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
        SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
        If Opt(312).Value = True Then
            SQL = SQL + MSqlStr(CCustoEmpresa) + ", " + Chr(13)                 'CCusto
        Else
            SQL = SQL + MSqlStr("00000") + ", " + Chr(13)                       'CCusto
        End If
        SQL = SQL + MSqlNum(Valor) + ", " + Chr(13)                             'Valor
        SQL = SQL + MSqlStr(DC) + ") " + Chr(13)                                'DC
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
    End If
    If Okk = False Then
        '************************************************************************************************************************
        Sequencia = MFormat(Sequencia + 1, "#####")
        '************************************************************************************************************************
        SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
        SQL = SQL + "Registro" + ", " + Chr(13)
        SQL = SQL + "Empresa" + ", " + Chr(13)
        SQL = SQL + "Sequencia" + ", " + Chr(13)
        SQL = SQL + "CCusto" + ", " + Chr(13)
        SQL = SQL + "Valor" + ", " + Chr(13)
        SQL = SQL + "DC" + ") " + Chr(13)
        SQL = SQL + "VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
        SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
        If Opt(312).Value = True Then
            SQL = SQL + MSqlStr(CCustoEmpresa) + ", " + Chr(13)                 'CCusto
        Else
            SQL = SQL + MSqlStr("00000") + ", " + Chr(13)                       'CCusto
        End If
        SQL = SQL + MSqlNum(Valor) + ", " + Chr(13)                             'Valor
        SQL = SQL + MSqlStr("D") + ") " + Chr(13)                               'DC
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        Sequencia = MFormat(Sequencia + 1, "#####")
        '************************************************************************************************************************
        SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
        SQL = SQL + "Registro" + ", " + Chr(13)
        SQL = SQL + "Empresa" + ", " + Chr(13)
        SQL = SQL + "Sequencia" + ", " + Chr(13)
        SQL = SQL + "CCusto" + ", " + Chr(13)
        SQL = SQL + "Valor" + ", " + Chr(13)
        SQL = SQL + "DC" + ") " + Chr(13)
        SQL = SQL + "VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
        SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
        If Opt(312).Value = True Then
            SQL = SQL + MSqlStr(CCustoEmpresa) + ", " + Chr(13)                 'CCusto
        Else
            SQL = SQL + MSqlStr("00000") + ", " + Chr(13)                       'CCusto
        End If
        SQL = SQL + MSqlNum(Valor) + ", " + Chr(13)                             'Valor
        SQL = SQL + MSqlStr("C") + ") " + Chr(13)                               'DC
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    If OkkLancamento = True Then
        SQL = "UPDATE EstGems SET " + Chr(13)
        SQL = SQL + " RegContabil = " + MSqlStr(RegContabil)
        SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsGems("Registro"))
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        OkkLancamento = False
    End If
    '****************************************************************************************************************************
    FezLancamento = True
    '****************************************************************************************************************************
    Return
End Sub
Private Sub Financeiro()
    '20       FINANCEIRO/DIRETO
    '21       FINANCEIRO/FOLHA
    '22       FINANCEIRO/PAGAR-PAGAMENTO
    '23       FINANCEIRO/PAGAR-JUROS
    '24       FINANCEIRO/PAGAR-DESCONTOS
    '25       FINANCEIRO/RECEBER-RECEBIMENTO
    '26       FINANCEIRO/RECEBER-JUROS
    '27       FINANCEIRO/RECEBER-DESCONTOS
    '28       FINANCEIRO/CPC
    '****************************************************************************************************************************
    Dim CCusto As String
    Dim Credite As String
    Dim Debite As String
    Dim OkkLancamento As Boolean
    Dim RegFinanceiro As String
    Dim Sistema As String
    '****************************************************************************************************************************
    Sistema = "FINANCEIRO"
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "SELECT COUNT(*) FROM FinMovimento " + Chr(13)
    SQL = SQL + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "Empresa") + Chr(13)
    SQL = SQL + " AND   NVL(Efetivar,Data) BETWEEN " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + " AND   Nvl(Debite,'00000000000-0') <> '00000000000-0'" + Chr(13)
    SQL = SQL + " AND   Nvl(Credite,'00000000000-0') <> '00000000000-0'" + Chr(13)
    SQL = SQL + " AND   Valor <> 0" + Chr(13)
    SQL = SQL + " AND   Registro = RegistroPartida" + Chr(13)
    SQL = SQL + " AND   Nvl(RegContabil,'0000000000') = '0000000000'" + Chr(13)
    If Opt(402).Value = True Then SQL = SQL + " AND   Sistema IN ('DIRETO','CANC.PAGAR') " + Chr(13)
    If Opt(403).Value = True Then SQL = SQL + " AND   Sistema = 'PAGAR'" + Chr(13)
    If Opt(404).Value = True Then SQL = SQL + " AND   Sistema IN ('RECEBER','REC.JUROS','REC.DESC')" + Chr(13)
    Set TblConsFinMov = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If TblConsFinMov(0) <> 0 Then
        Termometro.Visible = True
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = TblConsFinMov(0)
    Else
        Screen.MousePointer = 0
        Me.Hide
        MsgBox "Não existe Lançamentos para serem efetivados", vbExclamation, "Atenção ..."
        Exit Sub
    End If
    '****************************************************************************************************************************
    Set TblConsFinMov = Nothing
    '****************************************************************************************************************************
    RegContabil = TblWorkEmp("Empresa") + Mid(PFormat(MVal(PSqlMaxReg("ContLancamento", , True)), "##########"), 3)
    '****************************************************************************************************************************
    SQL = " SELECT" + Chr(13)
    SQL = SQL + " Registro," + Chr(13)
    SQL = SQL + " Empresa," + Chr(13)
    SQL = SQL + " CCusto," + Chr(13)
    SQL = SQL + " Credite," + Chr(13)
    SQL = SQL + " Debite," + Chr(13)
    SQL = SQL + " Sistema," + Chr(13)
    SQL = SQL + " Banco," + Chr(13)
    SQL = SQL + " Documento," + Chr(13)
    SQL = SQL + " Tipo," + Chr(13)
    SQL = SQL + " NVL(Efetivar,Data) AS Data," + Chr(13)
    SQL = SQL + " Historico," + Chr(13)
    SQL = SQL + " Valor" + Chr(13)
    SQL = SQL + " FROM FinMovimento " + Chr(13)
    SQL = SQL + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "Empresa") + Chr(13)
    SQL = SQL + " AND   NVL(Efetivar,Data) BETWEEN " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)        ' PARA TESTE REMARQUE
    SQL = SQL + " AND   Nvl(Debite,'00000000000-0') <> '00000000000-0'" + Chr(13)
    SQL = SQL + " AND   Nvl(Credite,'00000000000-0') <> '00000000000-0'" + Chr(13)
    SQL = SQL + " AND   Valor <> 0" + Chr(13)
    SQL = SQL + " AND   Registro = RegistroPartida" + Chr(13)
    SQL = SQL + " AND   Nvl(RegContabil,'0000000000') = '0000000000'" + Chr(13)                                             ' PARA TESTE REMARQUE
   'SQL = SQL + " AND   Registro = '196794'" + Chr(13)                                                                      ' PARA TESTE DESMARQUE
    If Opt(402).Value = True Then SQL = SQL + " AND Sistema NOT IN ('PAGAR','RECEBER','REC.JUROS','REC.DESC')" + Chr(13)
    If Opt(403).Value = True Then SQL = SQL + " AND Sistema IN ('PAGAR')" + Chr(13)
    If Opt(403).Value = True Then SQL = SQL + " AND Sistema IN ('RECEBER','REC.JUROS','REC.DESC')" + Chr(13)
    SQL = SQL + " ORDER BY Data,Registro"
    Set TblConsFinMov = AbreTabela.SqlSELECT(SQL)
    Titulo = Me.Caption
    If Not (TblConsFinMov.EOF) Then
        TblConsFinMov.MoveFirst
        While Not (TblConsFinMov.EOF)
            '********************************************************************************************************************
            Arquivo.BeginTrans
            '********************************************************************************************************************
            OkkLancamento = True
            Me.Caption = "CARREGANDO FINANCEIRO : " + Format(TblConsFinMov("Data"), "DD/MM/YYYY") + "  " + TblConsFinMov("Registro") + "  " + TblConsFinMov("Sistema")
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            HisEmpresa = ""
            If Opt(321).Value = True Then
                For A = 0 To ListaEmpresaSelecionado.ListCount - 1
                    If Left(ListaEmpresaSelecionado.List(A), 2) = TblConsFinMov("Empresa") Then
                        HisEmpresa = " " + ListaEmpresaSelecionado.List(A)
                        Exit For
                    End If
                Next A
            End If
            '********************************************************************************************************************
            CCusto = TblConsFinMov("CCusto")
            LcCrediteFin = TblConsFinMov("Credite")
            LcDebiteFin = TblConsFinMov("Debite")
            RegFinanceiro = TblConsFinMov("Registro")
            Sistema = TblConsFinMov("Sistema")
            TipoMovimento = TblConsFinMov("Tipo")
            VlrFinanceiro = TblConsFinMov("Valor")
            '********************************************************************************************************************
            '************************************* PAGAR ************************************************************************
            '********************************************************************************************************************
            '********************************************************************************************************************
            If TblConsFinMov("Sistema") = "PAGAR" Or TblConsFinMov("Sistema") = "CANC.PAGAR" Then
                '****************************************************************************************************************
                If Opt(241).Value = True Then
                    SQL = " SELECT  TipoPagamento,COUNT(*) AS Items FROM CapProcesso " + Chr(13)
                    If TblConsFinMov("Sistema") = "PAGAR" Then
                        SQL = SQL + " WHERE Financeiro = " + MSqlStr(TblConsFinMov("Registro"))
                    Else
                        SQL = SQL + " WHERE FinanceiroCanc = " + MSqlStr(TblConsFinMov("Registro"))
                    End If
                    SQL = SQL + " GROUP BY TipoPagamento"
                End If
                If Opt(242).Value = True Then
                    SQL = " SELECT " + MSqlStr(TipoMovimento) + " AS TipoPagamento, COUNT(*) AS Items FROM CapProcesso " + Chr(13)
                    SQL = SQL + " WHERE Financeiro = " + MSqlStr(TblConsFinMov("Registro"))
                    If TblConsFinMov("Sistema") = "PAGAR" Then
                        SQL = SQL + " WHERE Financeiro = " + MSqlStr(TblConsFinMov("Registro"))
                    Else
                        SQL = SQL + " WHERE FinanceiroCanc = " + MSqlStr(TblConsFinMov("Registro"))
                    End If
                    SQL = SQL + " GROUP BY " + MSqlStr(TipoMovimento)
                End If
                Set TblConsCapItem = AbreTabela.SqlSELECT(SQL)
                If Not (TblConsCapItem.EOF) Then
                    TblConsCapItem.MoveFirst
                    While Not (TblConsCapItem.EOF)
                        If Opt(241).Value = True Then
                            SQL = " SELECT " + Chr(13)
                            SQL = SQL + " TipoPagamento," + Chr(13)
                            SQL = SQL + " PagamentoData," + Chr(13)
                            SQL = SQL + " PagamentoBanco," + Chr(13)
                            SQL = SQL + " SUM(VlrJuros) AS PagamentoJuros," + Chr(13)
                            SQL = SQL + " SUM(VlrDesconto) AS PagamentoDesconto," + Chr(13)
                            SQL = SQL + " SUM(PagamentoValor - VlrJuros + VlrDesconto) AS PagamentoValor" + Chr(13)
                            SQL = SQL + " FROM CapProcesso " + Chr(13)
                            If TblConsFinMov("Sistema") = "PAGAR" Then
                                SQL = SQL + " WHERE Financeiro = " + MSqlStr(TblConsFinMov("Registro")) + Chr(13)
                            Else
                                SQL = SQL + " WHERE FinanceiroCanc = " + MSqlStr(TblConsFinMov("Registro")) + Chr(13)
                            End If
                            SQL = SQL + " AND   TipoPagamento = " + MSqlStr(TblConsCapItem("TipoPagamento")) + Chr(13)
                            SQL = SQL + " GROUP BY" + Chr(13)
                            SQL = SQL + " TipoPagamento," + Chr(13)
                            SQL = SQL + " PagamentoData," + Chr(13)
                            SQL = SQL + " PagamentoBanco" + Chr(13)
                        End If
                        If Opt(242).Value = True Then
                            SQL = " SELECT " + Chr(13)
                            SQL = SQL + MSqlStr(TipoMovimento) + " AS TipoPagamento ," + Chr(13)
                            SQL = SQL + " PagamentoData," + Chr(13)
                            SQL = SQL + " PagamentoBanco," + Chr(13)
                            SQL = SQL + " SUM(VlrJuros) AS PagamentoJuros," + Chr(13)
                            SQL = SQL + " SUM(VlrDesconto) AS PagamentoDesconto," + Chr(13)
                            SQL = SQL + " SUM(PagamentoValor - VlrJuros + VlrDesconto) AS PagamentoValor" + Chr(13)
                            SQL = SQL + " FROM CapProcesso " + Chr(13)
                            If TblConsFinMov("Sistema") = "PAGAR" Then
                                SQL = SQL + " WHERE Financeiro = " + MSqlStr(TblConsFinMov("Registro")) + Chr(13)
                            Else
                                SQL = SQL + " WHERE FinanceiroCanc = " + MSqlStr(TblConsFinMov("Registro")) + Chr(13)
                            End If
                            SQL = SQL + " GROUP BY" + Chr(13)
                            SQL = SQL + MSqlStr(TipoMovimento) + " ," + Chr(13)
                            SQL = SQL + " PagamentoData," + Chr(13)
                            SQL = SQL + " PagamentoBanco" + Chr(13)
                        End If
                        Set TblConsCap = AbreTabela.SqlSELECT(SQL)
                        If Not (TblConsCap.EOF) Then
                            TblConsCap.MoveFirst
                            While Not (TblConsCap.EOF)
                                '************************************************************************************************
                                '***************** LANCAMENTO PRINCIPAL *********************************************************
                                '************************************************************************************************
                                If Opt(241).Value = True Then TipoMovimento = TblConsCap("TipoPagamento")
                                '************************************************************************************************
                                SQL = "SELECT Nome, Contabilidade, Debite, Credite, Icms, Pis, Cofins, Ipi, Irrf , Inss,Codigo FROM CadTipoMovimento " + Chr(13)
                                SQL = SQL + " WHERE Codigo = " + MSqlStr(TipoMovimento) + Chr(13)
                                Set TblCons = AbreTabela.SqlSELECT(SQL)
                                ContabilLancamento = TblCons("Contabilidade"): ContabilTipoCodigo = TblCons("Codigo")
                                Contabilidade = "": If Not (IsNull(TblCons("Contabilidade"))) Then Contabilidade = TblCons("Contabilidade")
                                Debite = "0000000000000": If Not (IsNull(TblCons("Debite"))) Then Debite = TblCons("Debite")
                                Credite = "0000000000000": If Not (IsNull(TblCons("Credite"))) Then Credite = TblCons("Credite")
                                Historico = "": If Not (IsNull(TblCons("Nome"))) Then Historico = Trim(TblCons("Nome"))
                                Set TblCons = Nothing
                                '************************************************************************************************
                                If TblConsFinMov("Sistema") = "PAGAR" Then
                                    If Right(Debite, 7) = "00000-0" Then Debite = LcDebiteFin
                                    If Right(Credite, 7) = "00000-0" Then Credite = LcCrediteFin
                                Else
                                    Debite = LcDebiteFin
                                    Credite = LcCrediteFin
                                End If
                                '************************************************************************************************
                                LcValor = MVal(TblConsCap("PagamentoValor"))
                                '************************************************************************************************
                                Lote = Left(TxtLote, 3) + TipoMovimento
                                '************************************************************************************************
                                'Historico = TblConsFinMov("Historico")
                                If Opt(201).Value = True And Opt(241).Value = True Then
                                    Historico = Historico + " CONF. LANÇAMENTO LIQUIDO NO FINANCEIRO :" + " VR:" + Trim(MFormat(LcValor - TblConsCap("PagamentoDesconto") + TblConsCap("PagamentoJuros"), "99999.99#,##"))
                                    If TblConsCap("PagamentoJuros") <> 0 Then
                                        Historico = Historico + " COM JUROS:" + Trim(MFormat(TblConsCap("PagamentoJuros"), "99999.99#,##"))
                                    End If
                                    If TblConsCap("PagamentoDesconto") <> 0 Then
                                        Historico = Historico + " COM DESCONTO:" + Trim(MFormat(TblConsCap("PagamentoDesconto"), "99999.99#,##"))
                                    End If
                                End If
                                ValorJuros = TblConsCap("PagamentoJuros")
                                ValorDesconto = TblConsCap("PagamentoDesconto")
                                '************************************************************************************************
                                FezLancamento = False
                                GoSub Lancamento
                                '************************************************************************************************
                                If Opt(241).Value = True And FezLancamento = True Then
                                    '********************************************************************************************
                                    Me.Caption = "CARREGANDO FINANCEIRO : " + Format(TblConsFinMov("Data"), "DD/MM/YYYY") + "  " + TblConsFinMov("Registro") + "  " + TblConsFinMov("Sistema") + "  " + TipoMovimento
                                    DoEvents
                                    '********************************************************************************************
                                    SQL = " SELECT" + Chr(13)
                                    SQL = SQL + " P.Processo AS RefReg," + Chr(13)
                                    SQL = SQL + " P.Origem AS Empresa," + Chr(13)
                                    SQL = SQL + " P.Fornecedor AS RefCod," + Chr(13)
                                    SQL = SQL + " F.Nome AS RefNom," + Chr(13)
                                    SQL = SQL + " F.CnpjCpf AS RefCpf," + Chr(13)
                                    SQL = SQL + " P.Especie||'-'||P.Documento AS Documento," + Chr(13)
                                    SQL = SQL + " P.VlrJuros AS VlrJuros," + Chr(13)
                                    SQL = SQL + " P.PagamentoValor - P.VlrJuros AS Valor," + Chr(13)
                                    SQL = SQL + " P.VlrProcesso AS ValorDoc," + Chr(13)
                                    SQL = SQL + " P.GemRegistro AS Gems," + Chr(13)
                                    SQL = SQL + " F.Tipo||'-'||T.Nome AS RefTipo" + Chr(13)
                                    SQL = SQL + " FROM CapProcesso P,CadFornecedor F,CadFornecedorTipo T" + Chr(13)
                                    SQL = SQL + " WHERE P.Fornecedor = F.Codigo" + Chr(13)
                                    SQL = SQL + " AND   F.Tipo = T.Codigo" + Chr(13)
                                    If TblConsFinMov("Sistema") = "PAGAR" Then
                                        SQL = SQL + " AND   P.Financeiro = " + MSqlStr(TblConsFinMov("Registro")) + Chr(13)
                                    Else
                                        SQL = SQL + " AND   P.FinanceiroCanc = " + MSqlStr(TblConsFinMov("Registro")) + Chr(13)
                                    End If
                                    SQL = SQL + " AND   P.TipoPagamento = " + MSqlStr(TblConsCapItem("TipoPagamento")) + Chr(13)
                                    SQL = SQL + " ORDER BY P.Processo" + Chr(13)
                                    Set TblConsVinc = AbreTabela.SqlSELECT(SQL)
                                    If Not (TblConsFinMov.EOF) Then
                                        '****************************************************************************************
                                        Sequencia = 0
                                        '****************************************************************************************
                                        TblConsVinc.MoveFirst
                                        While Not (TblConsVinc.EOF)
                                            '************************************************************************************
                                            Sequencia = MFormat(Sequencia + 1, "#####")
                                            '************************************************************************************
                                            SQL = "INSERT INTO ContLancamentoVinculo (" + Chr(13)
                                            SQL = SQL + "Registro" + ", " + Chr(13)
                                            SQL = SQL + "Empresa" + ", " + Chr(13)
                                            SQL = SQL + "Sequencia" + ", " + Chr(13)
                                            SQL = SQL + "Tipo" + ", " + Chr(13)
                                            SQL = SQL + "RefReg" + ", " + Chr(13)
                                            SQL = SQL + "Valor" + ", " + Chr(13)
                                            SQL = SQL + "ValorDoc" + ", " + Chr(13)
                                            SQL = SQL + "EmprReg" + ", " + Chr(13)
                                            SQL = SQL + "Documento" + ", " + Chr(13)
                                            SQL = SQL + "RefCod" + ", " + Chr(13)
                                            SQL = SQL + "RefNom" + ", " + Chr(13)
                                            SQL = SQL + "RefCpf" + ", " + Chr(13)
                                            SQL = SQL + "RefAux" + ", " + Chr(13)
                                            SQL = SQL + "RefTipo" + ") " + Chr(13)
                                            SQL = SQL + "VALUES ( " + Chr(13)
                                            SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                                             'Registro
                                            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                                   'Empresa
                                            SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                                               'Sequencia
                                            SQL = SQL + MSqlStr("22") + ", " + Chr(13)                                                    'Tipo
                                            SQL = SQL + MSqlStr(TblConsVinc("RefReg")) + ", " + Chr(13)                                   'RefReg
                                            SQL = SQL + MSqlNum(TblConsVinc("Valor")) + ", " + Chr(13)                                    'Valor
                                            SQL = SQL + MSqlNum(TblConsVinc("ValorDoc")) + ", " + Chr(13)                                 'ValorDoc
                                            SQL = SQL + MSqlStr(TblConsVinc("Empresa")) + ", " + Chr(13)                                  'EmprReg
                                            SQL = SQL + MSqlStr(TblConsVinc("Documento")) + ", " + Chr(13)                                'Documento
                                            SQL = SQL + MSqlStr(TblConsVinc("RefCod")) + ", " + Chr(13)                                   'RefCod
                                            SQL = SQL + MSqlStr(TblConsVinc("RefNom")) + ", " + Chr(13)                                   'RefNom
                                            SQL = SQL + MSqlStr(TblConsVinc("RefCpf")) + ", " + Chr(13)                                   'RefCpf
                                            If TblConsVinc("VlrJuros") > 0 Then
                                                SQL = SQL + MSqlStr("JR:" + MFormat(TblConsVinc("VlrJuros"), "999.99#,##") + " FIN:" + RegFinanceiro + " GEMS:" + TblConsVinc("Gems"))                      'RefAux
                                            Else
                                                SQL = SQL + MSqlStr("FIN:" + RegFinanceiro + " GEMS:" + TblConsVinc("Gems"))              'RefAux
                                            End If
                                            SQL = SQL + ", " + Chr(13)                                                                     'RefAux
                                            SQL = SQL + MSqlStr(TblConsVinc("RefTipo")) + ") " + Chr(13)                                  'RefTipo
                                            AbreTabela.SqlSELECT (SQL)
                                            TblConsVinc.MoveNext
                                        Wend
                                    End If
                                    Set TblConsVinc = Nothing
                                End If
                                If Opt(242).Value = True Then
                                    '********************************************************************************************
                                    SQL = "SELECT " + Chr(13)
                                    SQL = SQL + " F.Valor               AS Valor," + Chr(13)
                                    SQL = SQL + " F.Empresa             AS Empresa," + Chr(13)
                                    SQL = SQL + " F.Documento           AS Documento," + Chr(13)
                                    SQL = SQL + " F.Banco               AS RefCod," + Chr(13)
                                    SQL = SQL + " B.Nome                AS RefNom," + Chr(13)
                                    SQL = SQL + " B.Conta               AS RefCpf" + Chr(13)
                                    SQL = SQL + " FROM FinMovimento F,CadBanco B" + Chr(13)
                                    SQL = SQL + " WHERE F.Banco = B.Codigo" + Chr(13)
                                    SQL = SQL + " AND   F.Registro = " + MSqlStr(RegFinanceiro)
                                    Set TblConsVinc = AbreTabela.SqlSELECT(SQL)
                                    '********************************************************************************************
                                    Sequencia = MFormat(1, "#####")
                                    '********************************************************************************************
                                    SQL = "INSERT INTO ContLancamentoVinculo (" + Chr(13)
                                    SQL = SQL + "Registro" + ", " + Chr(13)
                                    SQL = SQL + "Empresa" + ", " + Chr(13)
                                    SQL = SQL + "Sequencia" + ", " + Chr(13)
                                    SQL = SQL + "Tipo" + ", " + Chr(13)
                                    SQL = SQL + "RefReg" + ", " + Chr(13)
                                    SQL = SQL + "Valor" + ", " + Chr(13)
                                    SQL = SQL + "ValorDoc" + ", " + Chr(13)
                                    SQL = SQL + "EmprReg" + ", " + Chr(13)
                                    SQL = SQL + "Documento" + ", " + Chr(13)
                                    SQL = SQL + "RefCod" + ", " + Chr(13)
                                    SQL = SQL + "RefNom" + ", " + Chr(13)
                                    SQL = SQL + "RefCpf" + ", " + Chr(13)
                                    SQL = SQL + "RefAux" + ", " + Chr(13)
                                    SQL = SQL + "RefTipo" + ") " + Chr(13)
                                    SQL = SQL + "VALUES ( " + Chr(13)
                                    SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                        'Registro
                                    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)              'Empresa
                                    SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                          'Sequencia
                                    SQL = SQL + MSqlStr("20") + ", " + Chr(13)                               'Tipo
                                    SQL = SQL + MSqlStr(RegFinanceiro) + ", " + Chr(13)                      'RefReg
                                    SQL = SQL + MSqlNum(TblConsVinc("Valor")) + ", " + Chr(13)               'Valor
                                    SQL = SQL + MSqlNum(TblConsVinc("Valor")) + ", " + Chr(13)               'ValorDoc
                                    SQL = SQL + MSqlStr(TblConsVinc("Empresa")) + ", " + Chr(13)             'EmprReg
                                    SQL = SQL + MSqlStr(TblConsVinc("Documento")) + ", " + Chr(13)           'Documento
                                    SQL = SQL + MSqlStr(TblConsVinc("RefCod")) + ", " + Chr(13)              'RefCod
                                    SQL = SQL + MSqlStr(TblConsVinc("RefNom")) + ", " + Chr(13)              'RefNom
                                    SQL = SQL + MSqlStr(TblConsVinc("RefCpf")) + ", " + Chr(13)              'RefCpf
                                    SQL = SQL + MSqlStr("FIN:" + RegFinanceiro) + ", " + Chr(13)             'RefAux
                                    SQL = SQL + MSqlStr("") + ") " + Chr(13)                                 'RefTipo
                                    AbreTabela.SqlSELECT (SQL)
                                    Set TblConsVinc = Nothing
                                End If
                                TblConsCap.MoveNext
                            Wend
                        End If
                        Set TblConsCap = Nothing
                        TblConsCapItem.MoveNext
                    Wend
                End If
                Set TblConsCapItem = Nothing
                '************************************************************************************************************
                'JUROS NO PAGAR
                '************************************************************************************************************
                SQL = "SELECT " + Chr(13)
                SQL = SQL + " J.Tipo AS TipoMovimento," + Chr(13)
                SQL = SQL + " SUM(J.Valor) AS Valor" + Chr(13)
                SQL = SQL + " FROM  CapProcesso P, CapProcessoJurTipo J" + Chr(13)
                SQL = SQL + " WHERE P.Processo = J.Processo " + Chr(13)
                If TblConsFinMov("Sistema") = "PAGAR" Then
                    SQL = SQL + " AND   P.Financeiro = " + MSqlStr(TblConsFinMov("Registro")) + Chr(13)
                Else
                    SQL = SQL + " AND   P.FinanceiroCanc = " + MSqlStr(TblConsFinMov("Registro")) + Chr(13)
                End If
                SQL = SQL + " AND   P.TipoPagamento = " + MSqlStr(TblConsFinMov("Tipo")) + Chr(13)
                SQL = SQL + " GROUP BY J.Tipo"
                Set TblConsJur = AbreTabela.SqlSELECT(SQL)
                If Not (TblConsJur.EOF) Then
                    TblConsJur.MoveFirst
                    While Not (TblConsJur.EOF)
                        '****************************************************************************************************
                        '********************* CLASSIFICACAO DO CREDITE *****************************************************
                        '****************************************************************************************************
                        SQL = "SELECT Debite,Nome,Contabilidade,Codigo FROM CadTipoMovimento" + Chr(13)
                        SQL = SQL + " WHERE Codigo = " + AspTip + TblConsJur("TipoMovimento") + AspTip + Chr(13)
                        Set TblConsTipo = AbreTabela.SqlSELECT(SQL)
                        ContabilLancamento = TblConsTipo("Contabilidade"): ContabilTipoCodigo = TblConsTipo("Codigo")
                        Debite = TblConsTipo("Debite")
                        Credite = LcCrediteFin            'SEMPRE BANCO
                        TipoMovimento = TblConsJur("TipoMovimento")
                        Historico = TblConsTipo("Nome")
                        Set TblConsTipo = Nothing
                        '****************************************************************************************************
                        SQL = " SELECT" + Chr(13)
                        SQL = SQL + " SUM(J.Valor) AS Valor" + Chr(13)
                        SQL = SQL + " FROM CapProcesso P,CadFornecedor F,CadFornecedorTipo T,CapProcessoJurTipo J" + Chr(13)
                        SQL = SQL + " WHERE P.Fornecedor = F.Codigo" + Chr(13)
                        SQL = SQL + " AND   F.Tipo = T.Codigo" + Chr(13)
                        SQL = SQL + " AND   P.Processo = J.Processo" + Chr(13)
                        If TblConsFinMov("Sistema") = "PAGAR" Then
                            SQL = SQL + " AND   P.Financeiro = " + MSqlStr(TblConsFinMov("Registro")) + Chr(13)
                        Else
                            SQL = SQL + " AND   P.FinanceiroCanc = " + MSqlStr(TblConsFinMov("Registro")) + Chr(13)
                        End If
                        SQL = SQL + " AND   J.Tipo = " + MSqlStr(TipoMovimento) + Chr(13)
                        Set TblConsTot = AbreTabela.SqlSELECT(SQL)
                        LcValor = MVal(TblConsTot("Valor"))
                        Set TblConsTot = Nothing
                        '****************************************************************************************************
                        Lote = Left(TxtLote, 3) + TipoMovimento
                        '****************************************************************************************************
                        FezLancamento = False
                        GoSub Lancamento
                        '****************************************************************************************************
                        If FezLancamento = True Then
                            '************************************************************************************************
                            SQL = " SELECT" + Chr(13)
                            SQL = SQL + " P.Processo AS RefReg," + Chr(13)
                            SQL = SQL + " P.Origem AS Empresa," + Chr(13)
                            SQL = SQL + " P.Fornecedor AS RefCod," + Chr(13)
                            SQL = SQL + " F.Nome AS RefNom," + Chr(13)
                            SQL = SQL + " F.CnpjCpf AS RefCpf," + Chr(13)
                            SQL = SQL + " P.Especie||'-'||P.Documento AS Documento," + Chr(13)
                            SQL = SQL + " J.Valor  AS Valor," + Chr(13)
                            SQL = SQL + " P.VlrProcesso AS ValorDoc," + Chr(13)
                            SQL = SQL + " P.GemRegistro AS Gems," + Chr(13)
                            SQL = SQL + " F.Tipo||'-'||T.Nome AS RefTipo" + Chr(13)
                            SQL = SQL + " FROM CapProcesso P,CadFornecedor F,CadFornecedorTipo T,CapProcessoJurTipo J" + Chr(13)
                            SQL = SQL + " WHERE P.Fornecedor = F.Codigo" + Chr(13)
                            SQL = SQL + " AND   F.Tipo = T.Codigo" + Chr(13)
                            SQL = SQL + " AND   P.Processo = J.Processo" + Chr(13)
                            If TblConsFinMov("Sistema") = "PAGAR" Then
                                SQL = SQL + " AND   P.Financeiro = " + MSqlStr(TblConsFinMov("Registro")) + Chr(13)
                            Else
                                SQL = SQL + " AND   P.FinanceiroCanc = " + MSqlStr(TblConsFinMov("Registro")) + Chr(13)
                            End If
                            SQL = SQL + " AND   J.Tipo = " + MSqlStr(TipoMovimento) + Chr(13)
                            SQL = SQL + " ORDER BY P.Processo" + Chr(13)
                            Set TblConsVinc = AbreTabela.SqlSELECT(SQL)
                            If Not (TblConsVinc.EOF) Then
                                TblConsVinc.MoveFirst
                                Sequencia = 0
                                While Not (TblConsVinc.EOF)
                                    '****************************************************************************************
                                    Sequencia = MFormat(Sequencia + 1, "#####")
                                    '****************************************************************************************
                                    SQL = "INSERT INTO ContLancamentoVinculo (" + Chr(13)
                                    SQL = SQL + "Registro" + ", " + Chr(13)
                                    SQL = SQL + "Empresa" + ", " + Chr(13)
                                    SQL = SQL + "Sequencia" + ", " + Chr(13)
                                    SQL = SQL + "Tipo" + ", " + Chr(13)
                                    SQL = SQL + "RefReg" + ", " + Chr(13)
                                    SQL = SQL + "Valor" + ", " + Chr(13)
                                    SQL = SQL + "ValorDoc" + ", " + Chr(13)
                                    SQL = SQL + "EmprReg" + ", " + Chr(13)
                                    SQL = SQL + "Documento" + ", " + Chr(13)
                                    SQL = SQL + "RefCod" + ", " + Chr(13)
                                    SQL = SQL + "RefNom" + ", " + Chr(13)
                                    SQL = SQL + "RefCpf" + ", " + Chr(13)
                                    SQL = SQL + "RefAux" + ", " + Chr(13)
                                    SQL = SQL + "RefTipo" + ") " + Chr(13)
                                    SQL = SQL + "VALUES ( " + Chr(13)
                                    SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                                             'Registro
                                    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                                   'Empresa
                                    SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                                               'Sequencia
                                    SQL = SQL + MSqlStr("23") + ", " + Chr(13)                                                    'Tipo
                                    SQL = SQL + MSqlStr(TblConsVinc("RefReg")) + ", " + Chr(13)                                   'RefReg
                                    SQL = SQL + MSqlNum(TblConsVinc("Valor")) + ", " + Chr(13)                                    'Valor
                                    SQL = SQL + MSqlNum(TblConsVinc("ValorDoc")) + ", " + Chr(13)                                 'ValorDoc
                                    SQL = SQL + MSqlNum(TblConsVinc("Empresa")) + ", " + Chr(13)                                  'Empresa
                                    SQL = SQL + MSqlStr(TblConsVinc("Documento")) + ", " + Chr(13)                                'Documento
                                    SQL = SQL + MSqlStr(TblConsVinc("RefCod")) + ", " + Chr(13)                                   'RefCod
                                    SQL = SQL + MSqlStr(TblConsVinc("RefNom")) + ", " + Chr(13)                                   'RefNom
                                    SQL = SQL + MSqlStr(TblConsVinc("RefCpf")) + ", " + Chr(13)                                   'RefCpf
                                    SQL = SQL + MSqlStr("FIN:" + RegFinanceiro + " GEMS:" + TblConsVinc("Gems")) + ", " + Chr(13) 'RefAux
                                    SQL = SQL + MSqlStr(TblConsVinc("RefTipo")) + ") " + Chr(13)                                  'RefTipo
                                    AbreTabela.SqlSELECT (SQL)
                                    '****************************************************************************************
                                    TblConsVinc.MoveNext
                                Wend
                            End If
                            Set TblConsVinc = Nothing
                        End If
                        TblConsJur.MoveNext
                    Wend
                End If
                Set TblConsJur = Nothing
                '************************************************************************************************************
                'DESCONTOS NO PAGAR
                '************************************************************************************************************
                SQL = "SELECT " + Chr(13)
                SQL = SQL + " D.Tipo AS TipoMovimento," + Chr(13)
                SQL = SQL + " SUM(D.Valor) AS Valor" + Chr(13)
                SQL = SQL + " FROM  CapProcesso P, CapProcessoDescTipo D" + Chr(13)
                SQL = SQL + " WHERE P.Processo = D.Processo " + Chr(13)
                If TblConsFinMov("Sistema") = "PAGAR" Then
                    SQL = SQL + " AND   P.Financeiro = " + MSqlStr(TblConsFinMov("Registro")) + Chr(13)
                Else
                    SQL = SQL + " AND   P.FinanceiroCanc = " + MSqlStr(TblConsFinMov("Registro")) + Chr(13)
                End If
                SQL = SQL + " AND   P.TipoPagamento = " + MSqlStr(TblConsFinMov("Tipo")) + Chr(13)
                SQL = SQL + " AND  (P.GemRegistro, D.Tipo) NOT IN (SELECT Registro,TipoMovimento FROM  EstGemsDesc)" + Chr(13)
                SQL = SQL + " GROUP BY D.Tipo"
                Set TblConsDesc = AbreTabela.SqlSELECT(SQL)
                If Not (TblConsDesc.EOF) Then
                    TblConsDesc.MoveFirst
                    While Not (TblConsDesc.EOF)
                        '****************************************************************************************************
                        '********************* CLASSIFICACAO DO CREDITE *****************************************************
                        '****************************************************************************************************
                        SQL = "SELECT Debite,Credite,Nome,Contabilidade,Codigo FROM CadTipoMovimento" + Chr(13)
                        SQL = SQL + " WHERE Codigo = " + AspTip + TblConsDesc("TipoMovimento") + AspTip + Chr(13)
                        Set TblConsTipo = AbreTabela.SqlSELECT(SQL)
                        ContabilLancamento = TblConsTipo("Contabilidade"): ContabilTipoCodigo = TblConsTipo("Codigo")
                        Debite = LcCrediteFin            'SEMPRE BANCO
                        Credite = TblConsTipo("Credite")
                        TipoMovimento = TblConsDesc("TipoMovimento")
                        Historico = TblConsTipo("Nome")
                        Set TblConsTipo = Nothing
                        '****************************************************************************************************
                        SQL = " SELECT" + Chr(13)
                        SQL = SQL + " SUM(D.Valor) AS Valor" + Chr(13)
                        SQL = SQL + " FROM CapProcesso P,CadFornecedor F,CadFornecedorTipo T,CapProcessoDescTipo D" + Chr(13)
                        SQL = SQL + " WHERE P.Fornecedor = F.Codigo" + Chr(13)
                        SQL = SQL + " AND   F.Tipo = T.Codigo" + Chr(13)
                        SQL = SQL + " AND   P.Processo = D.Processo" + Chr(13)
                        If TblConsFinMov("Sistema") = "PAGAR" Then
                            SQL = SQL + " AND   P.Financeiro = " + MSqlStr(TblConsFinMov("Registro")) + Chr(13)
                        Else
                            SQL = SQL + " AND   P.FinanceiroCanc = " + MSqlStr(TblConsFinMov("Registro")) + Chr(13)
                        End If
                        SQL = SQL + " AND   D.Tipo = " + MSqlStr(TipoMovimento) + Chr(13)
                        SQL = SQL + " AND  (P.GemRegistro, D.Tipo) NOT IN (SELECT Registro,TipoMovimento FROM  EstGemsDesc)" + Chr(13)
                        Set TblConsTot = AbreTabela.SqlSELECT(SQL)
                        LcValor = MVal(TblConsTot("Valor"))
                        Set TblConsTot = Nothing
                        '****************************************************************************************************
                        Lote = Left(TxtLote, 3) + TipoMovimento
                        '****************************************************************************************************
                        FezLancamento = False
                        GoSub Lancamento
                        '****************************************************************************************************
                        If FezLancamento = True Then
                            '************************************************************************************************
                            SQL = " SELECT" + Chr(13)
                            SQL = SQL + " P.Processo AS RefReg," + Chr(13)
                            SQL = SQL + " P.Origem AS Empresa," + Chr(13)
                            SQL = SQL + " P.Fornecedor AS RefCod," + Chr(13)
                            SQL = SQL + " F.Nome AS RefNom," + Chr(13)
                            SQL = SQL + " F.CnpjCpf AS RefCpf," + Chr(13)
                            SQL = SQL + " P.Especie||'-'||P.Documento AS Documento," + Chr(13)
                            SQL = SQL + " D.Valor  AS Valor," + Chr(13)
                            SQL = SQL + " P.VlrProcesso AS ValorDoc," + Chr(13)
                            SQL = SQL + " P.GemRegistro AS Gems," + Chr(13)
                            SQL = SQL + " F.Tipo||'-'||T.Nome AS RefTipo" + Chr(13)
                            SQL = SQL + " FROM CapProcesso P,CadFornecedor F,CadFornecedorTipo T,CapProcessoDescTipo D" + Chr(13)
                            SQL = SQL + " WHERE P.Fornecedor = F.Codigo" + Chr(13)
                            SQL = SQL + " AND   F.Tipo = T.Codigo" + Chr(13)
                            SQL = SQL + " AND   P.Processo = D.Processo" + Chr(13)
                            If TblConsFinMov("Sistema") = "PAGAR" Then
                                SQL = SQL + " AND   P.Financeiro = " + MSqlStr(TblConsFinMov("Registro")) + Chr(13)
                            Else
                                SQL = SQL + " AND   P.FinanceiroCanc = " + MSqlStr(TblConsFinMov("Registro")) + Chr(13)
                            End If
                            SQL = SQL + " AND   D.Tipo = " + MSqlStr(TipoMovimento) + Chr(13)
                            SQL = SQL + " AND  (P.GemRegistro, D.Tipo) NOT IN (SELECT Registro,TipoMovimento FROM  EstGemsDesc)" + Chr(13)
                            SQL = SQL + " ORDER BY P.Processo" + Chr(13)
                            Set TblConsVinc = AbreTabela.SqlSELECT(SQL)
                            If Not (TblConsVinc.EOF) Then
                                TblConsVinc.MoveFirst
                                Sequencia = 0
                                While Not (TblConsVinc.EOF)
                                    '****************************************************************************************
                                    Sequencia = MFormat(Sequencia + 1, "#####")
                                    '****************************************************************************************
                                    SQL = " SELECT SUM(Valor) AS Valor FROM  EstGemsDesc" + Chr(13)
                                    SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsVinc("Gems"))
                                    Set TblConsDescGems = AbreTabela.SqlSELECT(SQL)
                                    VrDescGems = TblConsDescGems("Valor")
                                    Set TblConsDescGems = Nothing
                                    '****************************************************************************************
                                    SQL = "INSERT INTO ContLancamentoVinculo (" + Chr(13)
                                    SQL = SQL + "Registro" + ", " + Chr(13)
                                    SQL = SQL + "Empresa" + ", " + Chr(13)
                                    SQL = SQL + "Sequencia" + ", " + Chr(13)
                                    SQL = SQL + "Tipo" + ", " + Chr(13)
                                    SQL = SQL + "RefReg" + ", " + Chr(13)
                                    SQL = SQL + "Valor" + ", " + Chr(13)
                                    SQL = SQL + "ValorDoc" + ", " + Chr(13)
                                    SQL = SQL + "EmprReg" + ", " + Chr(13)
                                    SQL = SQL + "Documento" + ", " + Chr(13)
                                    SQL = SQL + "RefCod" + ", " + Chr(13)
                                    SQL = SQL + "RefNom" + ", " + Chr(13)
                                    SQL = SQL + "RefCpf" + ", " + Chr(13)
                                    SQL = SQL + "RefAux" + ", " + Chr(13)
                                    SQL = SQL + "RefTipo" + ") " + Chr(13)
                                    SQL = SQL + "VALUES ( " + Chr(13)
                                    SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                                             'Registro
                                    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                                   'Empresa
                                    SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                                               'Sequencia
                                    SQL = SQL + MSqlStr("24") + ", " + Chr(13)                                                    'Tipo
                                    SQL = SQL + MSqlStr(TblConsVinc("RefReg")) + ", " + Chr(13)                                   'RefReg
                                    ' OBSERVAR AQUI SE TA PEGANDO CERTO
                                    SQL = SQL + MSqlNum(TblConsVinc("Valor")) + ", " + Chr(13)                                    'Valor
                                    SQL = SQL + MSqlNum(TblConsVinc("ValorDoc")) + ", " + Chr(13)                                 'ValorDoc
                                    SQL = SQL + MSqlNum(TblConsVinc("Empresa")) + ", " + Chr(13)                                  'Empresa
                                    SQL = SQL + MSqlStr(TblConsVinc("Documento")) + ", " + Chr(13)                                'Documento
                                    SQL = SQL + MSqlStr(TblConsVinc("RefCod")) + ", " + Chr(13)                                   'RefCod
                                    SQL = SQL + MSqlStr(TblConsVinc("RefNom")) + ", " + Chr(13)                                   'RefNom
                                    SQL = SQL + MSqlStr(TblConsVinc("RefCpf")) + ", " + Chr(13)                                   'RefCpf
                                    If VrDescGems > 0 Then
                                        SQL = SQL + MSqlStr("DESGEM:" + MFormat(VrDescGems, "999.99#,##") + " FIN:" + RegFinanceiro + " GEMS:" + TblConsVinc("Gems"))                      'RefAux
                                    Else
                                        SQL = SQL + MSqlStr("FIN:" + RegFinanceiro + " GEMS:" + TblConsVinc("Gems"))              'RefAux
                                    End If
                                    SQL = SQL + ", " + Chr(13)                                                                    'RefAux
                                    SQL = SQL + MSqlStr(TblConsVinc("RefTipo")) + ") " + Chr(13)                                  'RefTipo
                                    AbreTabela.SqlSELECT (SQL)
                                    '****************************************************************************************
                                    TblConsVinc.MoveNext
                                Wend
                            End If
                            Set TblConsVinc = Nothing
                        End If
                        TblConsDesc.MoveNext
                    Wend
                End If
                Set TblConsDesc = Nothing
                GoTo 1000
            End If
            '********************************************************************************************************************
            '************************************* RECEBER **********************************************************************
            '********************************************************************************************************************
            If TblConsFinMov("Sistema") = "RECEBER" Then
                '****************************************************************************************************************
                TipoMovimentoRec = TipoMovimento
                '****************************************************************************************************************
                SQL = "SELECT SUM(R.Valor-R.ValorDescontos) AS Valor,SUM(R.ValorJuros) AS ValorJuros,SUM(R.ValorDescontos) AS ValorDescontos" + Chr(13)
                SQL = SQL + " FROM RecDocumento R,CadCliente C,CadLocCobranca L,CadClienteTipo T" + Chr(13)
                SQL = SQL + " WHERE R.Cliente = C.Codigo" + Chr(13)
                SQL = SQL + " AND   C.Tipo = T.Codigo" + Chr(13)
                SQL = SQL + " AND   R.Local = L.Codigo " + Chr(13)
                SQL = SQL + " AND   L.Banco = " + MSqlStr(TblConsFinMov("Banco")) + Chr(13)
                SQL = SQL + " AND   R.TipoRecebimento = " + MSqlStr(TipoMovimentoRec) + Chr(13)
                SQL = SQL + " AND   R.FinanceiroOK IS NOT NULL" + Chr(13)
                SQL = SQL + " AND   R.Financeiro  = " + MSqlStr(RegFinanceiro)
                Set TblConsRecVlr = AbreTabela.SqlSELECT(SQL)
                LcValor = MVal(TblConsRecVlr("Valor"))
                ValorJuros = MVal(TblConsRecVlr("ValorJuros"))
                ValorDescontos = MVal(TblConsRecVlr("ValorDescontos"))
                If LcValor = 0 Then LcValor = VlrFinanceiro
                Set TblConsRecVlr = Nothing
                '****************************************************************************************************************
                '********************************* LANCAMENTO PRINCIPAL *********************************************************
                '****************************************************************************************************************
                SQL = "SELECT Nome, Contabilidade, Debite, Credite, Icms, Pis, Cofins, Ipi, Irrf , Inss,Codigo FROM CadTipoMovimento " + Chr(13)
                SQL = SQL + " WHERE Codigo = " + MSqlStr(TipoMovimento) + Chr(13)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                ContabilLancamento = TblCons("Contabilidade"): ContabilTipoCodigo = TblCons("Codigo")
                Contabilidade = "": If Not (IsNull(TblCons("Contabilidade"))) Then Contabilidade = TblCons("Contabilidade")
                Debite = "0000000000000": If Not (IsNull(TblCons("Debite"))) Then Debite = TblCons("Debite")
                Credite = "0000000000000": If Not (IsNull(TblCons("Credite"))) Then Credite = TblCons("Credite")
                Historico = "": If Not (IsNull(TblCons("Nome"))) Then Historico = Trim(TblCons("Nome"))
                Set TblCons = Nothing
                '****************************************************************************************************************
                If Right(Debite, 7) = "00000-0" Then Debite = LcDebiteFin
                If Right(Credite, 7) = "00000-0" Then Credite = LcCrediteFin
                '****************************************************************************************************************
                LcValor = LcValor
                '****************************************************************************************************************
                Lote = Left(TxtLote, 3) + TipoMovimento
                '****************************************************************************************************************
                Historico = TblConsFinMov("Historico")
                If Opt(201).Value = True And Opt(241).Value = True Then
                    Historico = Historico + " TOTAL LANÇAMENTO FINANCEIRO :" + " VR:" + Trim(MFormat(TblConsFinMov("Valor"), "99999.99#,##"))
                End If
                '****************************************************************************************************************
                FezLancamento = False
                GoSub Lancamento
                '****************************************************************************************************************
                If FezLancamento = True Then
                    '************************************************************************************************************
                    Me.Caption = "CARREGANDO FINANCEIRO : " + Format(TblConsFinMov("Data"), "DD/MM/YYYY") + "  " + TblConsFinMov("Registro") + "  " + TblConsFinMov("Sistema") + "  " + TipoMovimento
                    DoEvents
                    '************************************************************************************************************
                    SQL = " SELECT" + Chr(13)
                    SQL = SQL + " R.Registro AS RefReg," + Chr(13)
                    SQL = SQL + " R.Empresa AS Empresa," + Chr(13)
                    SQL = SQL + " R.Cliente AS RefCod," + Chr(13)
                    SQL = SQL + " C.Nome AS RefNom," + Chr(13)
                    SQL = SQL + " C.CnpjCpf AS RefCpf," + Chr(13)
                    SQL = SQL + " R.Especie||'-'||R.Documento AS Documento," + Chr(13)
                    SQL = SQL + " R.Valor-R.ValorDescontos AS Valor," + Chr(13)
                    SQL = SQL + " R.Valor AS ValorDoc," + Chr(13)
                    SQL = SQL + " C.Tipo||'-'||T.Nome AS RefTipo" + Chr(13)
                    SQL = SQL + " FROM RecDocumento R,CadCliente C,CadLocCobranca L,CadClienteTipo T" + Chr(13)
                    SQL = SQL + " WHERE R.Cliente = C.Codigo" + Chr(13)
                    SQL = SQL + " AND   C.Tipo = T.Codigo" + Chr(13)
                    SQL = SQL + " AND   R.Local = L.Codigo " + Chr(13)
                    SQL = SQL + " AND   L.Banco = " + MSqlStr(TblConsFinMov("Banco")) + Chr(13)
                    SQL = SQL + " AND   R.TipoRecebimento = " + MSqlStr(TipoMovimentoRec) + Chr(13)
                    SQL = SQL + " AND   R.FinanceiroOK IS NOT NULL" + Chr(13)
                    SQL = SQL + " AND   R.Financeiro  = " + MSqlStr(RegFinanceiro) + Chr(13)
                    Set TblConsVinc = AbreTabela.SqlSELECT(SQL)
                    If Not (TblConsVinc.EOF) Then
                        '********************************************************************************************************
                        Sequencia = 0
                        '********************************************************************************************************
                        TblConsVinc.MoveFirst
                        While Not (TblConsVinc.EOF)
                            '****************************************************************************************************
                            Sequencia = MFormat(Sequencia + 1, "#####")
                            '****************************************************************************************************
                            SQL = "INSERT INTO ContLancamentoVinculo (" + Chr(13)
                            SQL = SQL + "Registro" + ", " + Chr(13)
                            SQL = SQL + "Empresa" + ", " + Chr(13)
                            SQL = SQL + "Sequencia" + ", " + Chr(13)
                            SQL = SQL + "Tipo" + ", " + Chr(13)
                            SQL = SQL + "RefReg" + ", " + Chr(13)
                            SQL = SQL + "Valor" + ", " + Chr(13)
                            SQL = SQL + "ValorDoc" + ", " + Chr(13)
                            SQL = SQL + "EmprReg" + ", " + Chr(13)
                            SQL = SQL + "Documento" + ", " + Chr(13)
                            SQL = SQL + "RefCod" + ", " + Chr(13)
                            SQL = SQL + "RefNom" + ", " + Chr(13)
                            SQL = SQL + "RefCpf" + ", " + Chr(13)
                            SQL = SQL + "RefAux" + ", " + Chr(13)
                            SQL = SQL + "RefTipo" + ") " + Chr(13)
                            SQL = SQL + "VALUES ( " + Chr(13)
                            SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                        'Registro
                            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)              'Empresa
                            SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                          'Sequencia
                            SQL = SQL + MSqlStr("25") + ", " + Chr(13)                               'Tipo
                            SQL = SQL + MSqlStr(TblConsVinc("RefReg")) + ", " + Chr(13)              'RefReg
                            SQL = SQL + MSqlNum(TblConsVinc("Valor")) + ", " + Chr(13)               'Valor
                            SQL = SQL + MSqlNum(TblConsVinc("ValorDoc")) + ", " + Chr(13)            'ValorDoc
                            SQL = SQL + MSqlStr(TblConsVinc("Empresa")) + ", " + Chr(13)             'EmprReg
                            SQL = SQL + MSqlStr(TblConsVinc("Documento")) + ", " + Chr(13)           'Documento
                            SQL = SQL + MSqlStr(TblConsVinc("RefCod")) + ", " + Chr(13)              'RefCod
                            SQL = SQL + MSqlStr(TblConsVinc("RefNom")) + ", " + Chr(13)              'RefNom
                            SQL = SQL + MSqlStr(TblConsVinc("RefCpf")) + ", " + Chr(13)              'RefCpf
                            SQL = SQL + MSqlStr("FIN:" + RegFinanceiro) + ", " + Chr(13)             'RefAux
                            SQL = SQL + MSqlStr(TblConsVinc("RefTipo")) + ") " + Chr(13)             'RefTipo
                            AbreTabela.SqlSELECT (SQL)
                            TblConsVinc.MoveNext
                        Wend
                    End If
                    Set TblConsVinc = Nothing
                End If
                '****************************************************************************************************************
                '********************************* LANCAMENTO JUROS *************************************************************
                '****************************************************************************************************************
                If ValorJuros > 0 Then
                    SQL = "SELECT ReceberJuros FROM FinTipoJurDesc "
                    Set TblConsRec = AbreTabela.SqlSELECT(SQL)
                    TipoMovimento = TblConsRec("ReceberJuros")
                    Set TblConsRec = Nothing
                    '************************************************************************************************************
                    SQL = "SELECT Nome, Contabilidade, Debite, Credite, Icms, Pis, Cofins, Ipi, Irrf , Inss,Codigo FROM CadTipoMovimento " + Chr(13)
                    SQL = SQL + " WHERE Codigo = " + MSqlStr(TipoMovimento) + Chr(13)
                    Set TblCons = AbreTabela.SqlSELECT(SQL)
                    ContabilLancamento = TblCons("Contabilidade"): ContabilTipoCodigo = TblCons("Codigo")
                    Contabilidade = "": If Not (IsNull(TblCons("Contabilidade"))) Then Contabilidade = TblCons("Contabilidade")
                    Debite = "0000000000000": If Not (IsNull(TblCons("Debite"))) Then Debite = TblCons("Debite")
                    Credite = "0000000000000": If Not (IsNull(TblCons("Credite"))) Then Credite = TblCons("Credite")
                    Historico = "": If Not (IsNull(TblCons("Nome"))) Then Historico = Trim(TblCons("Nome"))
                    Set TblCons = Nothing
                    '************************************************************************************************************
                    Debite = LcDebiteFin          ' SEMPRE BANCO
                    If Right(Credite, 7) = "00000-0" Then Credite = LcCrediteFin
                    '************************************************************************************************************
                    LcValor = ValorJuros
                    '************************************************************************************************************
                    Lote = Left(TxtLote, 3) + TipoMovimento
                    '************************************************************************************************************
                    If Opt(201).Value = True And Opt(241).Value = True Then
                        Historico = Historico + " TOTAL LANÇAMENTO FINANCEIRO :" + " VR:" + Trim(MFormat(TblConsFinMov("Valor"), "99999.99#,##"))
                    End If
                    '************************************************************************************************************
                    FezLancamento = False
                    GoSub Lancamento
                    '************************************************************************************************************
                    If FezLancamento = True Then
                        '********************************************************************************************************
                        Me.Caption = "CARREGANDO FINANCEIRO : " + Format(TblConsFinMov("Data"), "DD/MM/YYYY") + "  " + TblConsFinMov("Registro") + "  " + TblConsFinMov("Sistema") + "  " + TipoMovimento
                        DoEvents
                        SQL = " SELECT" + Chr(13)
                        SQL = SQL + " R.Registro AS RefReg," + Chr(13)
                        SQL = SQL + " R.Empresa AS Empresa," + Chr(13)
                        SQL = SQL + " R.Cliente AS RefCod," + Chr(13)
                        SQL = SQL + " C.Nome AS RefNom," + Chr(13)
                        SQL = SQL + " C.CnpjCpf AS RefCpf," + Chr(13)
                        SQL = SQL + " R.Especie||'-'||R.Documento AS Documento," + Chr(13)
                        SQL = SQL + " R.ValorJuros AS Valor," + Chr(13)
                        SQL = SQL + " R.Valor AS ValorDoc," + Chr(13)
                        SQL = SQL + " C.Tipo||'-'||T.Nome AS RefTipo" + Chr(13)
                        SQL = SQL + " FROM RecDocumento R,CadCliente C,CadLocCobranca L,CadClienteTipo T" + Chr(13)
                        SQL = SQL + " WHERE R.Cliente = C.Codigo" + Chr(13)
                        SQL = SQL + " AND   C.Tipo = T.Codigo" + Chr(13)
                        SQL = SQL + " AND   R.Local = L.Codigo " + Chr(13)
                        SQL = SQL + " AND   L.Banco = " + MSqlStr(TblConsFinMov("Banco")) + Chr(13)
                        SQL = SQL + " AND   R.TipoRecebimento = " + MSqlStr(TipoMovimentoRec) + Chr(13)
                        SQL = SQL + " AND   R.FinanceiroOK IS NOT NULL" + Chr(13)
                        SQL = SQL + " AND   R.Financeiro  = " + MSqlStr(RegFinanceiro) + Chr(13)
                        SQL = SQL + " AND   R.ValorJuros > 0"
                        Set TblConsVinc = AbreTabela.SqlSELECT(SQL)
                        If Not (TblConsVinc.EOF) Then
                            '****************************************************************************************************
                            Sequencia = 0
                            '****************************************************************************************************
                            TblConsVinc.MoveFirst
                            While Not (TblConsVinc.EOF)
                                '************************************************************************************************
                                Sequencia = MFormat(Sequencia + 1, "#####")
                                '************************************************************************************************
                                SQL = "INSERT INTO ContLancamentoVinculo (" + Chr(13)
                                SQL = SQL + "Registro" + ", " + Chr(13)
                                SQL = SQL + "Empresa" + ", " + Chr(13)
                                SQL = SQL + "Sequencia" + ", " + Chr(13)
                                SQL = SQL + "Tipo" + ", " + Chr(13)
                                SQL = SQL + "RefReg" + ", " + Chr(13)
                                SQL = SQL + "Valor" + ", " + Chr(13)
                                SQL = SQL + "ValorDoc" + ", " + Chr(13)
                                SQL = SQL + "EmprReg" + ", " + Chr(13)
                                SQL = SQL + "Documento" + ", " + Chr(13)
                                SQL = SQL + "RefCod" + ", " + Chr(13)
                                SQL = SQL + "RefNom" + ", " + Chr(13)
                                SQL = SQL + "RefCpf" + ", " + Chr(13)
                                SQL = SQL + "RefAux" + ", " + Chr(13)
                                SQL = SQL + "RefTipo" + ") " + Chr(13)
                                SQL = SQL + "VALUES ( " + Chr(13)
                                SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                        'Registro
                                SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)              'Empresa
                                SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                          'Sequencia
                                SQL = SQL + MSqlStr("26") + ", " + Chr(13)                               'Tipo
                                SQL = SQL + MSqlStr(TblConsVinc("RefReg")) + ", " + Chr(13)              'RefReg
                                SQL = SQL + MSqlNum(TblConsVinc("Valor")) + ", " + Chr(13)               'Valor
                                SQL = SQL + MSqlNum(TblConsVinc("ValorDoc")) + ", " + Chr(13)            'ValorDoc
                                SQL = SQL + MSqlStr(TblConsVinc("Empresa")) + ", " + Chr(13)             'EmprReg
                                SQL = SQL + MSqlStr(TblConsVinc("Documento")) + ", " + Chr(13)           'Documento
                                SQL = SQL + MSqlStr(TblConsVinc("RefCod")) + ", " + Chr(13)              'RefCod
                                SQL = SQL + MSqlStr(TblConsVinc("RefNom")) + ", " + Chr(13)              'RefNom
                                SQL = SQL + MSqlStr(TblConsVinc("RefCpf")) + ", " + Chr(13)              'RefCpf
                                SQL = SQL + MSqlStr("FIN:" + RegFinanceiro) + ", " + Chr(13)             'RefAux
                                SQL = SQL + MSqlStr(TblConsVinc("RefTipo")) + ") " + Chr(13)             'RefTipo
                                AbreTabela.SqlSELECT (SQL)
                                TblConsVinc.MoveNext
                            Wend
                        End If
                        Set TblConsVinc = Nothing
                    End If
                End If
                '****************************************************************************************************************
                '********************************* LANCAMENTO DESCONTOS *********************************************************
                '****************************************************************************************************************
                If ValorDescontos > 0 Then
                    SQL = "SELECT ReceberDesconto FROM FinTipoJurDesc "
                    Set TblConsRec = AbreTabela.SqlSELECT(SQL)
                    TipoMovimento = TblConsRec("ReceberDesconto")
                    Set TblConsRec = Nothing
                    '************************************************************************************************************
                    SQL = "SELECT Nome, Contabilidade, Debite, Credite, Icms, Pis, Cofins, Ipi, Irrf , Inss,Codigo FROM CadTipoMovimento " + Chr(13)
                    SQL = SQL + " WHERE Codigo = " + MSqlStr(TipoMovimento) + Chr(13)
                    Set TblCons = AbreTabela.SqlSELECT(SQL)
                    ContabilLancamento = TblCons("Contabilidade"): ContabilTipoCodigo = TblCons("Codigo")
                    Contabilidade = "": If Not (IsNull(TblCons("Contabilidade"))) Then Contabilidade = TblCons("Contabilidade")
                    Debite = "0000000000000": If Not (IsNull(TblCons("Debite"))) Then Debite = TblCons("Debite")
                    Credite = "0000000000000": If Not (IsNull(TblCons("Credite"))) Then Credite = TblCons("Credite")
                    Historico = "": If Not (IsNull(TblCons("Nome"))) Then Historico = Trim(TblCons("Nome"))
                    Set TblCons = Nothing
                    '************************************************************************************************************
                    If Right(Debite, 7) = "00000-0" Then Debite = LcDebiteFin
                    If Right(Credite, 7) = "00000-0" Then Credite = LcCrediteFin
                    '************************************************************************************************************
                    LcValor = ValorDescontos
                    '************************************************************************************************************
                    Lote = Left(TxtLote, 3) + TipoMovimento
                    '************************************************************************************************************
                    If Opt(201).Value = True And Opt(241).Value = True Then
                        Historico = Historico + " TOTAL LANÇAMENTO FINANCEIRO :" + " VR:" + Trim(MFormat(TblConsFinMov("Valor"), "99999.99#,##"))
                    End If
                    '************************************************************************************************************
                    FezLancamento = False
                    GoSub Lancamento
                    '************************************************************************************************************
                    If FezLancamento = True Then
                        '********************************************************************************************************
                        Me.Caption = "CARREGANDO FINANCEIRO : " + Format(TblConsFinMov("Data"), "DD/MM/YYYY") + "  " + TblConsFinMov("Registro") + "  " + TblConsFinMov("Sistema") + "  " + TipoMovimento
                        DoEvents
                        SQL = " SELECT" + Chr(13)
                        SQL = SQL + " R.Registro AS RefReg," + Chr(13)
                        SQL = SQL + " R.Empresa AS Empresa," + Chr(13)
                        SQL = SQL + " R.Cliente AS RefCod," + Chr(13)
                        SQL = SQL + " C.Nome AS RefNom," + Chr(13)
                        SQL = SQL + " C.CnpjCpf AS RefCpf," + Chr(13)
                        SQL = SQL + " R.Especie||'-'||R.Documento AS Documento," + Chr(13)
                        SQL = SQL + " R.ValorDescontos AS Valor," + Chr(13)
                        SQL = SQL + " R.Valor AS ValorDoc," + Chr(13)
                        SQL = SQL + " C.Tipo||'-'||T.Nome AS RefTipo" + Chr(13)
                        SQL = SQL + " FROM RecDocumento R,CadCliente C,CadLocCobranca L,CadClienteTipo T" + Chr(13)
                        SQL = SQL + " WHERE R.Cliente = C.Codigo" + Chr(13)
                        SQL = SQL + " AND   C.Tipo = T.Codigo" + Chr(13)
                        SQL = SQL + " AND   R.Local = L.Codigo " + Chr(13)
                        SQL = SQL + " AND   L.Banco = " + MSqlStr(TblConsFinMov("Banco")) + Chr(13)
                        SQL = SQL + " AND   R.TipoRecebimento = " + MSqlStr(TipoMovimentoRec) + Chr(13)
                        SQL = SQL + " AND   R.FinanceiroOK IS NOT NULL" + Chr(13)
                        SQL = SQL + " AND   R.Financeiro  = " + MSqlStr(RegFinanceiro) + Chr(13)
                        SQL = SQL + " AND   R.ValorDescontos > 0"
                        Set TblConsVinc = AbreTabela.SqlSELECT(SQL)
                        If Not (TblConsVinc.EOF) Then
                            '****************************************************************************************************
                            Sequencia = 0
                            '****************************************************************************************************
                            TblConsVinc.MoveFirst
                            While Not (TblConsVinc.EOF)
                                '************************************************************************************************
                                Sequencia = MFormat(Sequencia + 1, "#####")
                                '************************************************************************************************
                                SQL = "INSERT INTO ContLancamentoVinculo (" + Chr(13)
                                SQL = SQL + "Registro" + ", " + Chr(13)
                                SQL = SQL + "Empresa" + ", " + Chr(13)
                                SQL = SQL + "Sequencia" + ", " + Chr(13)
                                SQL = SQL + "Tipo" + ", " + Chr(13)
                                SQL = SQL + "RefReg" + ", " + Chr(13)
                                SQL = SQL + "Valor" + ", " + Chr(13)
                                SQL = SQL + "ValorDoc" + ", " + Chr(13)
                                SQL = SQL + "EmprReg" + ", " + Chr(13)
                                SQL = SQL + "Documento" + ", " + Chr(13)
                                SQL = SQL + "RefCod" + ", " + Chr(13)
                                SQL = SQL + "RefNom" + ", " + Chr(13)
                                SQL = SQL + "RefCpf" + ", " + Chr(13)
                                SQL = SQL + "RefAux" + ", " + Chr(13)
                                SQL = SQL + "RefTipo" + ") " + Chr(13)
                                SQL = SQL + "VALUES ( " + Chr(13)
                                SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                        'Registro
                                SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)              'Empresa
                                SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                          'Sequencia
                                SQL = SQL + MSqlStr("26") + ", " + Chr(13)                               'Tipo
                                SQL = SQL + MSqlStr(TblConsVinc("RefReg")) + ", " + Chr(13)              'RefReg
                                SQL = SQL + MSqlNum(TblConsVinc("Valor")) + ", " + Chr(13)               'Valor
                                SQL = SQL + MSqlNum(TblConsVinc("ValorDoc")) + ", " + Chr(13)            'ValorDoc
                                SQL = SQL + MSqlStr(TblConsVinc("Empresa")) + ", " + Chr(13)             'EmprReg
                                SQL = SQL + MSqlStr(TblConsVinc("Documento")) + ", " + Chr(13)           'Documento
                                SQL = SQL + MSqlStr(TblConsVinc("RefCod")) + ", " + Chr(13)              'RefCod
                                SQL = SQL + MSqlStr(TblConsVinc("RefNom")) + ", " + Chr(13)              'RefNom
                                SQL = SQL + MSqlStr(TblConsVinc("RefCpf")) + ", " + Chr(13)              'RefCpf
                                SQL = SQL + MSqlStr("FIN:" + RegFinanceiro) + ", " + Chr(13)             'RefAux
                                SQL = SQL + MSqlStr(TblConsVinc("RefTipo")) + ") " + Chr(13)             'RefTipo
                                AbreTabela.SqlSELECT (SQL)
                                TblConsVinc.MoveNext
                            Wend
                        End If
                        Set TblConsVinc = Nothing
                    End If
                End If
                GoTo 1000
            End If
            '********************************************************************************************************************
            '************************************* DIRETO ***********************************************************************
            '********************************************************************************************************************
            LcValor = TblConsFinMov("Valor")
            '********************************************************************************************************************
            Lote = Left(TxtLote, 3) + TblConsFinMov("Tipo")
            TipoMovimento = TblConsFinMov("Tipo")
            CCusto = TblConsFinMov("CCusto")
            Debite = LcDebiteFin
            Credite = LcCrediteFin
            '********************************************************************************************************************
            Historico = TblConsFinMov("Historico")
            '********************************************************************************************************************
            If Opt(201).Value = True And Opt(241).Value = True Then
                Historico = Historico + " TOTAL LANÇAMENTO FINANCEIRO :" + " VR:" + Trim(MFormat(TblConsFinMov("Valor"), "99999.99#,##"))
            End If
            '********************************************************************************************************************
            FezLancamento = False
            GoSub Lancamento
            '********************************************************************************************************************
            If FezLancamento = True Then
                SQL = "SELECT " + Chr(13)
                SQL = SQL + " F.Valor               AS Valor," + Chr(13)
                SQL = SQL + " F.Empresa             AS Empresa," + Chr(13)
                SQL = SQL + " F.Documento           AS Documento," + Chr(13)
                SQL = SQL + " F.Banco               AS RefCod," + Chr(13)
                SQL = SQL + " B.Nome                AS RefNom," + Chr(13)
                SQL = SQL + " B.Conta               AS RefCpf," + Chr(13)
                SQL = SQL + " CASE WHEN F.BancoTransf IS NOT NULL THEN" + Chr(13)
                SQL = SQL + "      'DT:'||TO_CHAR(Data,'DD/MM/YY')||DECODE(Conciliado,NULL,' NÃO CONC',' CONC:'||TO_CHAR(Conciliado,'DD/MM/YY'))||' TR:'||F.RegistroPartida||' BCO:'||F.BancoTransf"
                SQL = SQL + " ELSE"
                SQL = SQL + "      'DT:'||TO_CHAR(Data,'DD/MM/YY')||DECODE(Conciliado,NULL,' NÃO CONC',' CONC:'||TO_CHAR(Conciliado,'DD/MM/YY'))"
                SQL = SQL + " END                   AS RefAux" + Chr(13)
                SQL = SQL + " FROM FinMovimento F,CadBanco B" + Chr(13)
                SQL = SQL + " WHERE F.Banco = B.Codigo" + Chr(13)
                SQL = SQL + " AND   F.Registro = " + MSqlStr(RegFinanceiro)
                Set TblConsFin = AbreTabela.SqlSELECT(SQL)
                '****************************************************************************************************************
                Sequencia = MFormat(1, "#####")
                '****************************************************************************************************************
                SQL = "INSERT INTO ContLancamentoVinculo (" + Chr(13)
                SQL = SQL + "Registro" + ", " + Chr(13)
                SQL = SQL + "Empresa" + ", " + Chr(13)
                SQL = SQL + "Sequencia" + ", " + Chr(13)
                SQL = SQL + "Tipo" + ", " + Chr(13)
                SQL = SQL + "RefReg" + ", " + Chr(13)
                SQL = SQL + "Valor" + ", " + Chr(13)
                SQL = SQL + "ValorDoc" + ", " + Chr(13)
                SQL = SQL + "EmprReg" + ", " + Chr(13)
                SQL = SQL + "Documento" + ", " + Chr(13)
                SQL = SQL + "RefCod" + ", " + Chr(13)
                SQL = SQL + "RefNom" + ", " + Chr(13)
                SQL = SQL + "RefCpf" + ", " + Chr(13)
                SQL = SQL + "RefAux" + ", " + Chr(13)
                SQL = SQL + "RefTipo" + ") " + Chr(13)
                SQL = SQL + "VALUES ( " + Chr(13)
                SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
                SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
                SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
                SQL = SQL + MSqlStr("20") + ", " + Chr(13)                              'Tipo
                SQL = SQL + MSqlStr(RegFinanceiro) + ", " + Chr(13)                     'RefReg
                SQL = SQL + MSqlNum(TblConsFin("Valor")) + ", " + Chr(13)               'Valor
                SQL = SQL + MSqlNum(TblConsFin("Valor")) + ", " + Chr(13)               'ValorDoc
                SQL = SQL + MSqlStr(TblConsFin("Empresa")) + ", " + Chr(13)             'EmprReg
                SQL = SQL + MSqlStr(TblConsFin("Documento")) + ", " + Chr(13)           'Documento
                SQL = SQL + MSqlStr(TblConsFin("RefCod")) + ", " + Chr(13)              'RefCod
                SQL = SQL + MSqlStr(TblConsFin("RefNom")) + ", " + Chr(13)              'RefNom
                SQL = SQL + MSqlStr(TblConsFin("RefCpf")) + ", " + Chr(13)              'RefCpf
                SQL = SQL + MSqlStr(TblConsFin("RefAux")) + ", " + Chr(13)              'RefAux
                SQL = SQL + MSqlStr("") + ") " + Chr(13)                                'RefTipo
                AbreTabela.SqlSELECT (SQL)
                Set TblConsFin = Nothing
                '****************************************************************************************************************
            End If
1000
            '********************************************************************************************************************
            SQL = "UPDATE FinMovimento SET " + Chr(13)
            SQL = SQL + " RegContabil = " + MSqlStr("0000000000") + Chr(13)
            SQL = SQL + " WHERE Registro IN (" + Chr(13)
            SQL = SQL + "                    SELECT Registro FROM FinMovimento " + Chr(13)
            SQL = SQL + "                    " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "Empresa") + Chr(13)
            SQL = SQL + "                    AND   Data = " + MSqlDat(TblConsFinMov("Data")) + Chr(13)
            SQL = SQL + "                    AND   Debite IS NOT NULL " + Chr(13)
            SQL = SQL + "                    AND   Credite IS NOT NULL " + Chr(13)
            SQL = SQL + "                    AND   Valor <> 0" + Chr(13)
            SQL = SQL + "                    AND   Registro = RegistroPartida" + Chr(13)
            SQL = SQL + "                    AND   NVL(RegContabil,'0000000000') = '0000000000'" + Chr(13)
            If Opt(402).Value = True Then SQL = SQL + "                    AND   Sistema = 'DIRETO'" + Chr(13)
            If Opt(403).Value = True Then SQL = SQL + "                    AND   Sistema = 'PAGAR'" + Chr(13)
            If Opt(404).Value = True Then SQL = SQL + "                    AND   Sistema IN ('RECEBER','REC.JUROS','REC.DESC')" + Chr(13)
            SQL = SQL + "                   )" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            Arquivo.CommitTrans
            '********************************************************************************************************************
            TblConsFinMov.MoveNext
        Wend
    End If
    Set TblConsFinMov = Nothing
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
    Me.Caption = Titulo
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    Close #1
    Close #2
    Exit Sub
Lancamento:
    If LcValor < 0.01 Then Return
    If IsNull(Debite) Then Return
    If IsNull(Credite) Then Return
    If Val(Mid(Debite, 7, 5)) = 0 Or Val(Mid(Credite, 7, 5)) = 0 Then Return
    '****************************************************************************************************************************
    ClassDebite = Debite
    ClassCredite = Credite
    '****************************************************************************************************************************
    If Debite <> "" Then
        SQL = "SELECT Redutor FROM ContPlano "
        SQL = SQL + " WHERE "
        SQL = SQL + " Classificacao = " + MSqlStr(Debite)
        SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        Set TblConsOk = AbreTabela.SqlSELECT(SQL)
        '************************************************************************************************************************
        If Opt(222).Value = True Then
            If Opt(211).Value = True Then
                Historico = Historico + " DOC.N." + TblConsFinMov("Documento")
            End If
        Else
            SQL = "SELECT Nome FROM CadBanco "
            SQL = SQL + " WHERE "
            SQL = SQL + " Codigo = " + AspTip + TblConsFinMov("Banco") + AspTip
            Set TblConsBco = AbreTabela.SqlSELECT(SQL)
            If Opt(211).Value = True Then
                Historico = Historico + " CF.DOC.N." + TblConsFinMov("Documento") + " " + TblConsBco("Nome")
            Else
                Historico = Historico + " " + TblConsBco("Nome")
            End If
            Set TblConsBco = Nothing
        End If
        '************************************************************************************************************************
        If TblConsOk.EOF Then
            If ContabilTipoCodigo = "000" Then GoTo 1000
            If ContabilLancamento = "X" Then
                Print #1, "TIPO : "; ContabilTipoCodigo; "/"; Right(TxtLote, 3); " ";
                Print #1, "REGISTRO : "; PFormat(DataLcto, "##/##/####") + "   " + TblConsFinMov("Registro"); " ";
                MascTip = "###########-#": MascCpo = Debite: Mascara
                Print #1, "DEBITE  : "; MascRet; " ";
                MascTip = "###########-#": MascCpo = Credite: Mascara
                Print #1, "CREDITE : "; MascRet; " ";
                Print #1, "Debito Não Cadastrado          ";
                Print #1, Historico + HisEmpresa
            Else
                Print #2, "TIPO : "; ContabilTipoCodigo; "/"; Right(TxtLote, 3); " ";
                Print #2, "REGISTRO : "; PFormat(DataLcto, "##/##/####") + "   " + TblConsFinMov("Registro"); " ";
                MascTip = "###########-#": MascCpo = Debite: Mascara
                Print #2, "DEBITE  : "; MascRet; " ";
                MascTip = "###########-#": MascCpo = Credite: Mascara
                Print #2, "CREDITE : "; MascRet; " ";
                Print #2, "Debito Não Cadastrado          ";
                Print #2, Historico + HisEmpresa
            End If
            Set TblConsOk = Nothing
            GoTo 1000
        Else
            Debite = TblConsOk("Redutor")
            If Opt(311).Value = True Or Opt(314).Value = True Then
                CCustoDebite = TblConsFinMov("CCusto")
            End If
            If Opt(312).Value = True Then
                CCustoDebite = "000" + TblConsFinMov("Empresa")
            End If
            If Opt(313).Value = True Then
                CCustoDebite = "00000"
            End If
        End If
        Set TblConsOk = Nothing
    End If
    If Credite <> "" Then
        '************************************************************************************************************************
        SQL = "SELECT Redutor FROM ContPlano "
        SQL = SQL + " WHERE "
        SQL = SQL + " Classificacao = " + MSqlStr(Credite)
        SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        Set TblConsOk = AbreTabela.SqlSELECT(SQL)
        If TblConsOk.EOF Then
            If ContabilTipoCodigo = "000" Then GoTo 1000
            If ContabilLancamento = "X" Then
                Print #1, "TIPO : "; ContabilTipoCodigo; "/"; Right(TxtLote, 3); " ";
                Print #1, "REGISTRO : "; PFormat(DataLcto, "##/##/####") + "   " + TblConsFinMov("Registro"); " ";
                MascTip = "###########-#": MascCpo = Debite: Mascara
                Print #1, "DEBITE  : "; MascRet; " ";
                MascTip = "###########-#": MascCpo = Credite: Mascara
                Print #1, "CREDITE : "; MascRet; " ";
                Print #1, "Credito Não Cadastrado         ";
                Print #1, TblConsFinMov("Historico") + " DOC.N." + TblConsFinMov("Documento") + HisEmpresa
            Else
                Print #2, "TIPO : "; ContabilTipoCodigo; "/"; Right(TxtLote, 3); " ";
                Print #2, "REGISTRO : "; PFormat(DataLcto, "##/##/####") + "   " + TblConsFinMov("Registro"); " ";
                MascTip = "###########-#": MascCpo = Debite: Mascara
                Print #2, "DEBITE  : "; MascRet; " ";
                MascTip = "###########-#": MascCpo = Credite: Mascara
                Print #2, "CREDITE : "; MascRet; " ";
                Print #2, "Credito Não Cadastrado         ";
                Print #2, TblConsFinMov("Historico") + " DOC.N." + TblConsFinMov("Documento") + HisEmpresa
            End If
            Set TblConsOk = Nothing
            GoTo 1000
        Else
            Credite = TblConsOk("Redutor")
            If Opt(311).Value = True Or Opt(314).Value = True Then
                CCustoCredite = TblConsFinMov("CCusto")
            End If
            If Opt(312).Value = True Then
                CCustoCredite = "000" + TblConsFinMov("Empresa")
            End If
            If Opt(313).Value = True Then
                CCustoCredite = "00000"
            End If
        End If
        Set TblConsOk = Nothing
    End If
    '****************************************************************************************************************************
    RegContabil = PFormat(RegContabil + 1, "{##########}")
    '****************************************************************************************************************************
    SQL = "INSERT INTO ContLancamento (" + Chr(13)
    SQL = SQL + "Empresa ," + Chr(13)
    SQL = SQL + "Registro ," + Chr(13)
    SQL = SQL + "TipoMovimento ," + Chr(13)
    SQL = SQL + "Data ," + Chr(13)
    SQL = SQL + "Lote ," + Chr(13)
    SQL = SQL + "Debite ," + Chr(13)
    SQL = SQL + "Credite ," + Chr(13)
    SQL = SQL + "HistoricoCodigo ," + Chr(13)
    SQL = SQL + "Historico ," + Chr(13)
    SQL = SQL + "Valor ," + Chr(13)
    SQL = SQL + "Efetivado ," + Chr(13)
    SQL = SQL + "Vinculado ," + Chr(13)
    SQL = SQL + "Rateio)" + Chr(13)
    SQL = SQL + "VALUES (" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlStr(RegContabil) + " ," + Chr(13)
    SQL = SQL + AspTip + TipoMovimento + AspTip + " ," + Chr(13)
    If Opt(301).Value = True Then SQL = SQL + MSqlDat(TblConsFinMov("Data")) + " ," + Chr(13)
    If Opt(302).Value = True Then SQL = SQL + MSqlDat(MDataUlt(TblWorkEmp("Data"))) + " ," + Chr(13)
    SQL = SQL + MSqlStr(Lote) + " ," + Chr(13)
    SQL = SQL + MSqlStr(Debite) + " ," + Chr(13)
    SQL = SQL + MSqlStr(Credite) + " ," + Chr(13)
    SQL = SQL + MSqlStr("0000") + " ," + Chr(13)
    SQL = SQL + AspTip + Historico + HisEmpresa + AspTip + " ," + Chr(13)
    MascTip = "9999999#.##": MascCpo = LcValor: Mascara
    SQL = SQL + MSqlStr(MascRet) + " ," + Chr(13)
    SQL = SQL + " NULL" + " ," + Chr(13)
    SQL = SQL + MSqlStr("2") + " ," + Chr(13)
    SQL = SQL + " NULL" + " )"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* CCUSTO ***********************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    DC = "C": If Left(ClassDebite, 1) = "3" Then DC = "D"
    '****************************************************************************************************************************
    Sequencia = MFormat(1, "#####")
    '****************************************************************************************************************************
    SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
    SQL = SQL + "Registro" + ", " + Chr(13)
    SQL = SQL + "Empresa" + ", " + Chr(13)
    SQL = SQL + "Sequencia" + ", " + Chr(13)
    SQL = SQL + "CCusto" + ", " + Chr(13)
    SQL = SQL + "Valor" + ", " + Chr(13)
    SQL = SQL + "DC" + ") " + Chr(13)
    SQL = SQL + "VALUES ( " + Chr(13)
    SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
    SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
    SQL = SQL + MSqlStr(CCusto) + ", " + Chr(13)                            'CCusto
    SQL = SQL + MSqlNum(LcValor) + ", " + Chr(13)                           'Valor
    SQL = SQL + MSqlStr(DC) + ") " + Chr(13)                                'DC
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If DC = "D" Then DC = "C" Else DC = "D"
    '****************************************************************************************************************************
    Sequencia = MFormat(Sequencia + 1, "#####")
    '****************************************************************************************************************************
    SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
    SQL = SQL + "Registro" + ", " + Chr(13)
    SQL = SQL + "Empresa" + ", " + Chr(13)
    SQL = SQL + "Sequencia" + ", " + Chr(13)
    SQL = SQL + "CCusto" + ", " + Chr(13)
    SQL = SQL + "Valor" + ", " + Chr(13)
    SQL = SQL + "DC" + ") " + Chr(13)
    SQL = SQL + "VALUES ( " + Chr(13)
    SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
    SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
    If Opt(312).Value = True Then
        SQL = SQL + MSqlStr(CCusto) + ", " + Chr(13)                        'CCusto
    Else
        SQL = SQL + MSqlStr("00000") + ", " + Chr(13)                       'CCusto
    End If
    SQL = SQL + MSqlNum(LcValor) + ", " + Chr(13)                           'Valor
    SQL = SQL + MSqlStr(DC) + ") " + Chr(13)                                'DC
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If Opt(314).Value = True Then CC_Invertido
    '****************************************************************************************************************************
    If OkkLancamento = True Then
        SQL = "UPDATE FinMovimento SET " + Chr(13)
        SQL = SQL + " RegContabil = " + MSqlStr(RegContabil)
        SQL = SQL + " WHERE  " + Chr(13)
        SQL = SQL + " Registro = " + AspTip + TblConsFinMov("Registro") + AspTip
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        OkkLancamento = False
    End If
    '****************************************************************************************************************************
    FezLancamento = True
    Return
End Sub
Private Sub Folha()
    '****************************************************************************************************************************
    'P91    FGTS DA FOLHA MENSAL
    'P92    FGTS DO 13.SALÁRIO
    'P95    INSS EMP-INSS/AC/TERC/ED/ENTID
    '****************************************************************************************************************************
    Sistema = "FOLHA"
    '****************************************************************************************************************************
    MesAno = Format(TblWorkEmp("Data"), "MMYY")
    DataLcto = MDataUlt(MesAno)
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "SELECT COUNT(*) FROM (" + Chr(13)
    SQL = SQL + " SELECT E.Evento AS Evento" + Chr(13)
    SQL = SQL + " FROM   FpgMovEvento E,FpgCadFuncionario F" + Chr(13)
    SQL = SQL + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
    SQL = SQL + " AND    E.MesAno = " + MSqlStr(MesAno) + Chr(13)
    SQL = SQL + " AND    E.Chapa = F.Chapa" + Chr(13)
    SQL = SQL + " GROUP BY E.Evento" + Chr(13)
    SQL = SQL + " )"
    Set TblConsFolha = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If TblConsFolha(0) <> 0 Then
        Termometro.Visible = True
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = TblConsFolha(0)
    Else
        Me.Hide
        MsgBox "Não existe Lançamentos para serem efetivados", vbExclamation, "Atenção ..."
        Me.Show
        Screen.MousePointer = 0
        Exit Sub
    End If
    '****************************************************************************************************************************
    Set TblConsFolha = Nothing
    '****************************************************************************************************************************
    Me.Show
    DoEvents
    '****************************************************************************************************************************
    RegContabil = TblWorkEmp("Empresa") + Mid(PFormat(MVal(PSqlMaxReg("ContLancamento", , True)), "##########"), 3)
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " M.Evento AS Evento," + Chr(13)
    SQL = SQL + " SUM(M.Valor) AS Valor" + Chr(13)
    SQL = SQL + " FROM  FpgMovEvento M," + Chr(13)
    SQL = SQL + " FpgCadFuncionario F," + Chr(13)
    SQL = SQL + " FpgCadEvento E" + Chr(13)
    SQL = SQL + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
    SQL = SQL + " AND   M.MesAno = " + MSqlStr(MesAno) + Chr(13)
    SQL = SQL + " AND   M.Chapa = F.Chapa " + Chr(13)
    SQL = SQL + " AND   M.Evento = E.Codigo " + Chr(13)
    SQL = SQL + " AND   E.HVD IN(" + MSqlStr("V") + "," + MSqlStr("D") + ")"
    SQL = SQL + " AND   M.Valor > 0" + Chr(13)
    SQL = SQL + " GROUP BY M.Evento" + Chr(13)
    Set TblConsFolha = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    TblConsFolha.MoveFirst
    '****************************************************************************************************************************
    Arquivo.BeginTrans
    '****************************************************************************************************************************
    While Not (TblConsFolha.EOF)
        Termometro.Value = Termometro.Value + 1: DoEvents
        '************************************************************************************************************************
        HisEmpresa = ""
        If Opt(321).Value = True Then
            HisEmpresa = "EMPRESAS:" + PLstSel("T", ListaEmpresaSelecionado, 2, "L", False) + " "
        End If
        '************************************************************************************************************************
        SQL = " SELECT E.Descricao AS Nome,"
        SQL = SQL + " T.Debite AS Debite,P.Classificacao AS DebClas,T.Credite AS Credite,T.TipoMovimento AS TipoMovimento" + Chr(13)
        SQL = SQL + " FROM  FpgCadEvento E,ContFolha T,ContPlano P" + Chr(13)
        SQL = SQL + " WHERE E.Codigo = T.Evento" + Chr(13)
        SQL = SQL + " AND   P.Redutor = T.Debite" + Chr(13)
        SQL = SQL + " AND   P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   T.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   T.Evento  = " + MSqlStr(TblConsFolha("Evento")) + Chr(13)
        SQL = SQL + " AND   E.HVD IN(" + MSqlStr("V") + "," + MSqlStr("D") + ")"
        Set TblConsTipo = AbreTabela.SqlSELECT(SQL)
        '************************************************************************************************************************
        If Not (TblConsTipo.EOF) Then
            LcDebite = TblConsTipo("Debite")
            DebClas = Left(TblConsTipo("DebClas"), 1)
            LcCredite = TblConsTipo("Credite")
            TipoMovimento = TblConsTipo("TipoMovimento")
            TipoMovimentoNome = Left(TblConsTipo("Nome"), 30)
            LcValor = Abs(MVal(TblConsFolha("Valor")))
            Historico = TblConsTipo("Nome") + " CONFORME RESUMO DA FOLHA DE PAGAMENTO DO MES "
            Set TblConsTipo = Nothing
            '********************************************************************************************************************
            TipoMovimento = PFormat(MNull(TipoMovimento), "###")
            Lote = Left(TxtLote, 3) + TipoMovimento
            '********************************************************************************************************************
            FezLancamento = False
            GoSub Lancamento
            '********************************************************************************************************************
            If FezLancamento = True Then
                '****************************************************************************************************************
                SQL = " SELECT " + Chr(13)
                SQL = SQL + " F.Empresa AS Empresa," + Chr(13)
                SQL = SQL + " SUM(M.Valor) AS Valor" + Chr(13)
                SQL = SQL + " FROM  FpgMovEvento M," + Chr(13)
                SQL = SQL + " FpgCadFuncionario F " + Chr(13)
                SQL = SQL + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
                SQL = SQL + " AND   M.MesAno = " + MSqlStr(MesAno) + Chr(13)
                SQL = SQL + " AND   M.Chapa = F.Chapa " + Chr(13)
                SQL = SQL + " AND   M.Evento = " + MSqlStr(TblConsFolha("Evento")) + Chr(13)
                SQL = SQL + " AND   M.Valor > 0" + Chr(13)
                SQL = SQL + " GROUP BY F.Empresa" + Chr(13)
                Set TblConsVinc = AbreTabela.SqlSELECT(SQL)
                If Not (TblConsVinc.EOF) Then
                    '************************************************************************************************************
                    Sequencia = 0
                    '************************************************************************************************************
                    TblConsVinc.MoveFirst
                    While Not (TblConsVinc.EOF)
                        '********************************************************************************************************
                        Sequencia = MFormat(Sequencia + 1, "#####")
                        '********************************************************************************************************
                        SQL = "INSERT INTO ContLancamentoVinculo (" + Chr(13)
                        SQL = SQL + "Registro" + ", " + Chr(13)
                        SQL = SQL + "Empresa" + ", " + Chr(13)
                        SQL = SQL + "Sequencia" + ", " + Chr(13)
                        SQL = SQL + "Tipo" + ", " + Chr(13)
                        SQL = SQL + "RefReg" + ", " + Chr(13)
                        SQL = SQL + "Valor" + ", " + Chr(13)
                        SQL = SQL + "ValorDoc" + ", " + Chr(13)
                        SQL = SQL + "EmprReg" + ", " + Chr(13)
                        SQL = SQL + "Documento" + ", " + Chr(13)
                        SQL = SQL + "RefCod" + ", " + Chr(13)
                        SQL = SQL + "RefNom" + ", " + Chr(13)
                        SQL = SQL + "RefCpf" + ", " + Chr(13)
                        SQL = SQL + "RefAux" + ", " + Chr(13)
                        SQL = SQL + "RefTipo" + ") " + Chr(13)
                        SQL = SQL + "VALUES ( " + Chr(13)
                        SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                                             'Registro
                        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                                   'Empresa
                        SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                                               'Sequencia
                        SQL = SQL + MSqlStr("30") + ", " + Chr(13)                                                    'Tipo
                        SQL = SQL + MSqlStr(TblConsFolha("Evento")) + ", " + Chr(13)                                  'RefReg
                        SQL = SQL + MSqlNum(TblConsVinc("Valor")) + ", " + Chr(13)                                    'Valor
                        SQL = SQL + MSqlNum(TblConsVinc("Valor")) + ", " + Chr(13)                                    'ValorDoc
                        SQL = SQL + MSqlStr(TblConsVinc("Empresa")) + ", " + Chr(13)                                  'EmprReg
                        SQL = SQL + MSqlStr(MesAno) + ", " + Chr(13)                                                  'Documento
                        SQL = SQL + MSqlStr(TblConsFolha("Evento")) + ", " + Chr(13)                                  'RefCod
                        SQL = SQL + MSqlStr(TipoMovimentoNome) + ", " + Chr(13)                                       'RefNom
                        SQL = SQL + MSqlStr("") + ", " + Chr(13)                                                      'RefCpf
                        SQL = SQL + MSqlStr("") + ", " + Chr(13)                                                      'RefAux
                        SQL = SQL + MSqlStr("") + ") "                                                                'RefTipo
                        AbreTabela.SqlSELECT (SQL)
                        TblConsVinc.MoveNext
                    Wend
                    Set TblConsVinc = Nothing
                End If
                '****************************************************************************************************************
                If Opt(311).Value = True Or Opt(314).Value = True Then
                    SQL = " SELECT " + Chr(13)
                    SQL = SQL + " F.CCusto  AS CCusto," + Chr(13)
                    SQL = SQL + " SUM(M.Valor) AS Valor" + Chr(13)
                    SQL = SQL + " FROM  FpgMovEvento M,FpgBase F " + Chr(13)
                    SQL = SQL + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
                    SQL = SQL + " AND   F.MesAno = " + MSqlStr(MesAno) + Chr(13)
                    SQL = SQL + " AND   M.MesAno = " + MSqlStr(MesAno) + Chr(13)
                    SQL = SQL + " AND   M.Chapa = F.Chapa " + Chr(13)
                    SQL = SQL + " AND   M.Evento = " + MSqlStr(TblConsFolha("Evento")) + Chr(13)
                    SQL = SQL + " AND   M.Valor > 0" + Chr(13)
                    SQL = SQL + " GROUP BY F.CCusto " + Chr(13)
                End If
                If Opt(312).Value = True Then
                    SQL = " SELECT " + Chr(13)
                    SQL = SQL + " '000'||F.Empresa AS CCusto," + Chr(13)
                    SQL = SQL + " SUM(M.Valor) AS Valor" + Chr(13)
                    SQL = SQL + " FROM  FpgMovEvento M,FpgBase F " + Chr(13)
                    SQL = SQL + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
                    SQL = SQL + " AND   F.MesAno = " + MSqlStr(MesAno) + Chr(13)
                    SQL = SQL + " AND   M.MesAno = " + MSqlStr(MesAno) + Chr(13)
                    SQL = SQL + " AND   M.Chapa = F.Chapa " + Chr(13)
                    SQL = SQL + " AND   M.Evento = " + MSqlStr(TblConsFolha("Evento")) + Chr(13)
                    SQL = SQL + " AND   M.Valor > 0" + Chr(13)
                    SQL = SQL + " GROUP BY F.Empresa" + Chr(13)
                End If
                If Opt(313).Value = True Then
                    SQL = " SELECT " + Chr(13)
                    SQL = SQL + " '00000' AS CCusto," + Chr(13)
                    SQL = SQL + MSqlNum(LcValor) + " AS Valor" + Chr(13)
                    SQL = SQL + " FROM  DUAL"
                End If
                Set TblConsCCusto = AbreTabela.SqlSELECT(SQL)
                If Not (TblConsCCusto.EOF) Then
                    '************************************************************************************************************
                    Sequencia = 0
                    Total = 0
                    '************************************************************************************************************
                    TblConsCCusto.MoveFirst
                    '************************************************************************************************************
                    While Not (TblConsCCusto.EOF)
                        '********************************************************************************************************
                        Sequencia = MFormat(Sequencia + 1, "#####")
                        '********************************************************************************************************
                        SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
                        SQL = SQL + "Registro" + ", " + Chr(13)
                        SQL = SQL + "Empresa" + ", " + Chr(13)
                        SQL = SQL + "Sequencia" + ", " + Chr(13)
                        SQL = SQL + "CCusto" + ", " + Chr(13)
                        SQL = SQL + "Valor" + ", " + Chr(13)
                        SQL = SQL + "DC" + ") " + Chr(13)
                        SQL = SQL + "VALUES ( " + Chr(13)
                        SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
                        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
                        SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
                        SQL = SQL + MSqlStr(TblConsCCusto("CCusto")) + ", " + Chr(13)           'CCusto
                        SQL = SQL + MSqlNum(TblConsCCusto("Valor")) + ", " + Chr(13)            'Valor
                        If DebClas >= "3" Then
                            SQL = SQL + MSqlStr("D") + ") " + Chr(13)                            'DC
                        Else
                            SQL = SQL + MSqlStr("C") + ") " + Chr(13)
                        End If
                        AbreTabela.SqlSELECT (SQL)
                        '********************************************************************************************************
                        Total = Total + MVal(TblConsCCusto("Valor"))
                        CCustoEmpresa = TblConsCCusto("CCusto")
                        '********************************************************************************************************
                        TblConsCCusto.MoveNext
                    Wend
                End If
                Set TblConsCCusto = Nothing
                '****************************************************************************************************************
                Sequencia = MFormat(Sequencia + 1, "#####")
                '****************************************************************************************************************
                SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
                SQL = SQL + "Registro" + ", " + Chr(13)
                SQL = SQL + "Empresa" + ", " + Chr(13)
                SQL = SQL + "Sequencia" + ", " + Chr(13)
                SQL = SQL + "CCusto" + ", " + Chr(13)
                SQL = SQL + "Valor" + ", " + Chr(13)
                SQL = SQL + "DC" + ") " + Chr(13)
                SQL = SQL + "VALUES ( " + Chr(13)
                SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
                SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
                SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
                If Opt(312).Value = True Then
                     SQL = SQL + MSqlStr(CCustoEmpresa) + ", " + Chr(13)                'CCusto
                Else
                     SQL = SQL + MSqlStr("00000") + ", " + Chr(13)                      'CCusto
                End If
                SQL = SQL + MSqlNum(Total) + ", " + Chr(13)                             'Valor
                If DebClas >= "3" Then
                    SQL = SQL + MSqlStr("C") + ") " + Chr(13)                           'DC
                Else
                    SQL = SQL + MSqlStr("D") + ") " + Chr(13)
                End If
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************************************************************
            End If
        End If
        TblConsFolha.MoveNext
    Wend
    Set TblConsFolha = Nothing
    '****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = 3
    Set TblConsFolha = Nothing
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    'P91    FGTS DA FOLHA MENSAL
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " SUM(B.Fgts) AS Valor " + Chr(13)
    SQL = SQL + " FROM FpgBase B" + Chr(13)
    SQL = SQL + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "B.Empresa") + Chr(13)
    SQL = SQL + " AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
    SQL = SQL + " AND   B.Fgts > 0" + Chr(13)
    Set TblConsFolha = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    Termometro.Value = Termometro.Value + 1: DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT E.Descricao AS Nome,T.Debite AS Debite,T.Credite AS Credite,T.TipoMovimento AS TipoMovimento" + Chr(13)
    SQL = SQL + " FROM  FpgCadEvento E,ContFolha T" + Chr(13)
    SQL = SQL + " WHERE E.Codigo = T.Evento" + Chr(13)
    SQL = SQL + " AND   T.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   T.Evento  = " + MSqlStr("P91") + Chr(13)
    Set TblConsTipo = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If Not (TblConsTipo.EOF) Then
        LcDebite = TblConsTipo("Debite")
        LcCredite = TblConsTipo("Credite")
        TipoMovimento = TblConsTipo("TipoMovimento")
        TipoMovimentoNome = Left(TblConsTipo("Nome"), 30)
        LcValor = Abs(MVal(TblConsFolha("Valor")))
        Historico = TblConsTipo("Nome") + " CONFORME RESUMO DA FOLHA DE PAGAMENTO DO MES "
        Set TblConsTipo = Nothing
        '************************************************************************************************************************
        Lote = Left(TxtLote, 3) + TipoMovimento
        '************************************************************************************************************************
        FezLancamento = False
        GoSub Lancamento
        '************************************************************************************************************************
        If FezLancamento = True Then
            '********************************************************************************************************************
            SQL = " SELECT " + Chr(13)
            SQL = SQL + " B.Empresa AS Empresa," + Chr(13)
            SQL = SQL + " SUM(B.Fgts) AS Valor " + Chr(13)
            SQL = SQL + " FROM FpgBase B" + Chr(13)
            SQL = SQL + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "B.Empresa") + Chr(13)
            SQL = SQL + " AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
            SQL = SQL + " AND   B.Fgts > 0" + Chr(13)
            SQL = SQL + " GROUP BY B.Empresa" + Chr(13)
            Set TblConsVinc = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsVinc.EOF) Then
                '****************************************************************************************************************
                Sequencia = 0
                '****************************************************************************************************************
                TblConsVinc.MoveFirst
                While Not (TblConsVinc.EOF)
                    '************************************************************************************************************
                    Sequencia = MFormat(Sequencia + 1, "#####")
                    '************************************************************************************************************
                    SQL = "INSERT INTO ContLancamentoVinculo (" + Chr(13)
                    SQL = SQL + "Registro" + ", " + Chr(13)
                    SQL = SQL + "Empresa" + ", " + Chr(13)
                    SQL = SQL + "Sequencia" + ", " + Chr(13)
                    SQL = SQL + "Tipo" + ", " + Chr(13)
                    SQL = SQL + "RefReg" + ", " + Chr(13)
                    SQL = SQL + "Valor" + ", " + Chr(13)
                    SQL = SQL + "ValorDoc" + ", " + Chr(13)
                    SQL = SQL + "EmprReg" + ", " + Chr(13)
                    SQL = SQL + "Documento" + ", " + Chr(13)
                    SQL = SQL + "RefCod" + ", " + Chr(13)
                    SQL = SQL + "RefNom" + ", " + Chr(13)
                    SQL = SQL + "RefCpf" + ", " + Chr(13)
                    SQL = SQL + "RefAux" + ", " + Chr(13)
                    SQL = SQL + "RefTipo" + ") " + Chr(13)
                    SQL = SQL + "VALUES ( " + Chr(13)
                    SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                                             'Registro
                    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                                   'Empresa
                    SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                                               'Sequencia
                    SQL = SQL + MSqlStr("30") + ", " + Chr(13)                                                    'Tipo
                    SQL = SQL + MSqlStr("P91") + ", " + Chr(13)                                                   'RefReg
                    SQL = SQL + MSqlNum(TblConsVinc("Valor")) + ", " + Chr(13)                                    'Valor
                    SQL = SQL + MSqlNum(TblConsVinc("Valor")) + ", " + Chr(13)                                    'ValorDoc
                    SQL = SQL + MSqlStr(TblConsVinc("Empresa")) + ", " + Chr(13)                                  'EmprReg
                    SQL = SQL + MSqlStr(MesAno) + ", " + Chr(13)                                                  'Documento
                    SQL = SQL + MSqlStr("P91") + ", " + Chr(13)                                                   'RefCod
                    SQL = SQL + MSqlStr(TipoMovimentoNome) + ", " + Chr(13)                                       'RefNom
                    SQL = SQL + MSqlStr("") + ", " + Chr(13)                                                      'RefCpf
                    SQL = SQL + MSqlStr("") + ", " + Chr(13)                                                      'RefAux
                    SQL = SQL + MSqlStr("") + ") "                                                                'RefTipo
                    AbreTabela.SqlSELECT (SQL)
                    TblConsVinc.MoveNext
                Wend
                Set TblConsVinc = Nothing
            End If
            '********************************************************************************************************************
            If Opt(311).Value = True Or Opt(314).Value = True Then
                SQL = " SELECT " + Chr(13)
                SQL = SQL + " B.CCusto  AS CCusto," + Chr(13)
                SQL = SQL + " SUM(B.Fgts) AS Valor " + Chr(13)
                SQL = SQL + " FROM FpgBase B" + Chr(13)
                SQL = SQL + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "B.Empresa") + Chr(13)
                SQL = SQL + " AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
                SQL = SQL + " AND   B.Fgts > 0" + Chr(13)
                SQL = SQL + " GROUP BY B.CCusto" + Chr(13)
            End If
            If Opt(312).Value = True Then
                SQL = " SELECT " + Chr(13)
                SQL = SQL + " '000'||B.Empresa AS CCusto," + Chr(13)
                SQL = SQL + " SUM(B.Fgts) AS Valor " + Chr(13)
                SQL = SQL + " FROM FpgBase B" + Chr(13)
                SQL = SQL + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "B.Empresa") + Chr(13)
                SQL = SQL + " AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
                SQL = SQL + " AND   B.Fgts > 0" + Chr(13)
                SQL = SQL + " GROUP BY B.Empresa" + Chr(13)
            End If
            If Opt(313).Value = True Then
                SQL = " SELECT " + Chr(13)
                SQL = SQL + " '00000' AS CCusto," + Chr(13)
                SQL = SQL + MSqlNum(LcValor) + " AS Valor" + Chr(13)
                SQL = SQL + " FROM  DUAL"
            End If
            Set TblConsCCusto = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsCCusto.EOF) Then
                '****************************************************************************************************************
                Sequencia = 0
                Total = 0
                '****************************************************************************************************************
                TblConsCCusto.MoveFirst
                '****************************************************************************************************************
                While Not (TblConsCCusto.EOF)
                    '************************************************************************************************************
                    Sequencia = MFormat(Sequencia + 1, "#####")
                    '************************************************************************************************************
                    SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
                    SQL = SQL + "Registro" + ", " + Chr(13)
                    SQL = SQL + "Empresa" + ", " + Chr(13)
                    SQL = SQL + "Sequencia" + ", " + Chr(13)
                    SQL = SQL + "CCusto" + ", " + Chr(13)
                    SQL = SQL + "Valor" + ", " + Chr(13)
                    SQL = SQL + "DC" + ") " + Chr(13)
                    SQL = SQL + "VALUES ( " + Chr(13)
                    SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
                    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
                    SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
                    SQL = SQL + MSqlStr(TblConsCCusto("CCusto")) + ", " + Chr(13)           'CCusto
                    SQL = SQL + MSqlNum(TblConsCCusto("Valor")) + ", " + Chr(13)            'Valor
                    SQL = SQL + MSqlStr("D") + ") " + Chr(13)                               'DC
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                    Total = Total + MVal(TblConsCCusto("Valor"))
                    CCustoEmpresa = TblConsCCusto("CCusto")
                    '************************************************************************************************************
                    TblConsCCusto.MoveNext
                Wend
            End If
            Set TblConsCCusto = Nothing
            '********************************************************************************************************************
            Sequencia = MFormat(Sequencia + 1, "#####")
            '********************************************************************************************************************
            SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
            SQL = SQL + "Registro" + ", " + Chr(13)
            SQL = SQL + "Empresa" + ", " + Chr(13)
            SQL = SQL + "Sequencia" + ", " + Chr(13)
            SQL = SQL + "CCusto" + ", " + Chr(13)
            SQL = SQL + "Valor" + ", " + Chr(13)
            SQL = SQL + "DC" + ") " + Chr(13)
            SQL = SQL + "VALUES ( " + Chr(13)
            SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
            SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
            If Opt(312).Value = True Then
                  SQL = SQL + MSqlStr(CCustoEmpresa) + ", " + Chr(13)               'CCusto
            Else
                  SQL = SQL + MSqlStr("00000") + ", " + Chr(13)                     'CCusto
            End If
            SQL = SQL + MSqlNum(Total) + ", " + Chr(13)                             'Valor
            SQL = SQL + MSqlStr("C") + ") " + Chr(13)                               'DC
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
        End If
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    'P92    FGTS DO 13.SALÁRIO
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " SUM(B.Fgts13Salario + B.Fgts13SalFolha) AS Valor " + Chr(13)
    SQL = SQL + " FROM FpgBase B" + Chr(13)
    SQL = SQL + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "B.Empresa") + Chr(13)
    SQL = SQL + " AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
    SQL = SQL + " AND   B.Fgts13Salario + B.Fgts13SalFolha > 0" + Chr(13)
    Set TblConsFolha = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    Termometro.Value = Termometro.Value + 1: DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT E.Descricao AS Nome,T.Debite AS Debite,T.Credite AS Credite,T.TipoMovimento AS TipoMovimento" + Chr(13)
    SQL = SQL + " FROM  FpgCadEvento E,ContFolha T" + Chr(13)
    SQL = SQL + " WHERE E.Codigo = T.Evento" + Chr(13)
    SQL = SQL + " AND   T.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   T.Evento  = " + MSqlStr("P92") + Chr(13)
    Set TblConsTipo = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If Not (TblConsTipo.EOF) Then
        LcDebite = TblConsTipo("Debite")
        LcCredite = TblConsTipo("Credite")
        TipoMovimento = TblConsTipo("TipoMovimento")
        TipoMovimentoNome = Left(TblConsTipo("Nome"), 30)
        LcValor = Abs(MVal(TblConsFolha("Valor")))
        Historico = TblConsTipo("Nome") + " CONFORME RESUMO DA FOLHA DE PAGAMENTO DO MES "
        Set TblConsTipo = Nothing
        '************************************************************************************************************************
        Lote = Left(TxtLote, 3) + TipoMovimento
        '************************************************************************************************************************
        FezLancamento = False
        GoSub Lancamento
        '************************************************************************************************************************
        If FezLancamento = True Then
            '********************************************************************************************************************
            SQL = " SELECT " + Chr(13)
            SQL = SQL + " B.Empresa AS Empresa," + Chr(13)
            SQL = SQL + " SUM(B.Fgts13Salario + B.Fgts13SalFolha) AS Valor " + Chr(13)
            SQL = SQL + " FROM FpgBase B" + Chr(13)
            SQL = SQL + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "B.Empresa") + Chr(13)
            SQL = SQL + " AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
            SQL = SQL + " AND   B.Fgts13Salario + B.Fgts13SalFolha > 0" + Chr(13)
            SQL = SQL + " GROUP BY B.Empresa" + Chr(13)
            Set TblConsVinc = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsVinc.EOF) Then
                '****************************************************************************************************************
                Sequencia = 0
                '****************************************************************************************************************
                TblConsVinc.MoveFirst
                While Not (TblConsVinc.EOF)
                    '************************************************************************************************************
                    Sequencia = MFormat(Sequencia + 1, "#####")
                    '************************************************************************************************************
                    SQL = "INSERT INTO ContLancamentoVinculo (" + Chr(13)
                    SQL = SQL + "Registro" + ", " + Chr(13)
                    SQL = SQL + "Empresa" + ", " + Chr(13)
                    SQL = SQL + "Sequencia" + ", " + Chr(13)
                    SQL = SQL + "Tipo" + ", " + Chr(13)
                    SQL = SQL + "RefReg" + ", " + Chr(13)
                    SQL = SQL + "Valor" + ", " + Chr(13)
                    SQL = SQL + "ValorDoc" + ", " + Chr(13)
                    SQL = SQL + "EmprReg" + ", " + Chr(13)
                    SQL = SQL + "Documento" + ", " + Chr(13)
                    SQL = SQL + "RefCod" + ", " + Chr(13)
                    SQL = SQL + "RefNom" + ", " + Chr(13)
                    SQL = SQL + "RefCpf" + ", " + Chr(13)
                    SQL = SQL + "RefAux" + ", " + Chr(13)
                    SQL = SQL + "RefTipo" + ") " + Chr(13)
                    SQL = SQL + "VALUES ( " + Chr(13)
                    SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                                             'Registro
                    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                                   'Empresa
                    SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                                               'Sequencia
                    SQL = SQL + MSqlStr("30") + ", " + Chr(13)                                                    'Tipo
                    SQL = SQL + MSqlStr("P92") + ", " + Chr(13)                                                   'RefReg
                    SQL = SQL + MSqlNum(TblConsVinc("Valor")) + ", " + Chr(13)                                    'Valor
                    SQL = SQL + MSqlNum(TblConsVinc("Valor")) + ", " + Chr(13)                                    'ValorDoc
                    SQL = SQL + MSqlStr(TblConsVinc("Empresa")) + ", " + Chr(13)                                  'EmprReg
                    SQL = SQL + MSqlStr(MesAno) + ", " + Chr(13)                                                  'Documento
                    SQL = SQL + MSqlStr("P92") + ", " + Chr(13)                                                   'RefCod
                    SQL = SQL + MSqlStr(TipoMovimentoNome) + ", " + Chr(13)                                       'RefNom
                    SQL = SQL + MSqlStr("") + ", " + Chr(13)                                                      'RefCpf
                    SQL = SQL + MSqlStr("") + ", " + Chr(13)                                                      'RefAux
                    SQL = SQL + MSqlStr("") + ") "                                                                'RefTipo
                    AbreTabela.SqlSELECT (SQL)
                    TblConsVinc.MoveNext
                Wend
                Set TblConsVinc = Nothing
            End If
            '********************************************************************************************************************
            If Opt(311).Value = True Or Opt(314).Value = True Then
                SQL = " SELECT " + Chr(13)
                SQL = SQL + " B.CCusto  AS CCusto," + Chr(13)
                SQL = SQL + " SUM(B.Fgts13Salario + B.Fgts13SalFolha) AS Valor " + Chr(13)
                SQL = SQL + " FROM FpgBase B" + Chr(13)
                SQL = SQL + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "B.Empresa") + Chr(13)
                SQL = SQL + " AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
                SQL = SQL + " AND   B.Fgts13Salario + B.Fgts13SalFolha > 0" + Chr(13)
                SQL = SQL + " GROUP BY B.CCusto" + Chr(13)
            End If
            If Opt(312).Value = True Then
                SQL = " SELECT " + Chr(13)
                SQL = SQL + " '000'||B.Empresa AS CCusto," + Chr(13)
                SQL = SQL + " SUM(B.Fgts13Salario + B.Fgts13SalFolha) AS Valor " + Chr(13)
                SQL = SQL + " FROM FpgBase B" + Chr(13)
                SQL = SQL + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "B.Empresa") + Chr(13)
                SQL = SQL + " AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
                SQL = SQL + " AND   B.Fgts13Salario + B.Fgts13SalFolha > 0" + Chr(13)
                SQL = SQL + " GROUP BY B.Empresa" + Chr(13)
            End If
            If Opt(313).Value = True Then
                SQL = " SELECT " + Chr(13)
                SQL = SQL + " '00000' AS CCusto," + Chr(13)
                SQL = SQL + MSqlNum(LcValor) + " AS Valor" + Chr(13)
                SQL = SQL + " FROM  DUAL"
            End If
            Set TblConsCCusto = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsCCusto.EOF) Then
                '****************************************************************************************************************
                Sequencia = 0
                Total = 0
                '****************************************************************************************************************
                TblConsCCusto.MoveFirst
                '****************************************************************************************************************
                While Not (TblConsCCusto.EOF)
                    '************************************************************************************************************
                    Sequencia = MFormat(Sequencia + 1, "#####")
                    '************************************************************************************************************
                    SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
                    SQL = SQL + "Registro" + ", " + Chr(13)
                    SQL = SQL + "Empresa" + ", " + Chr(13)
                    SQL = SQL + "Sequencia" + ", " + Chr(13)
                    SQL = SQL + "CCusto" + ", " + Chr(13)
                    SQL = SQL + "Valor" + ", " + Chr(13)
                    SQL = SQL + "DC" + ") " + Chr(13)
                    SQL = SQL + "VALUES ( " + Chr(13)
                    SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
                    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
                    SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
                    SQL = SQL + MSqlStr(TblConsCCusto("CCusto")) + ", " + Chr(13)           'CCusto
                    SQL = SQL + MSqlNum(TblConsCCusto("Valor")) + ", " + Chr(13)            'Valor
                    SQL = SQL + MSqlStr("D") + ") " + Chr(13)                               'DC
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                    Total = Total + MVal(TblConsCCusto("Valor"))
                    CCustoEmpresa = TblConsCCusto("CCusto")
                    '************************************************************************************************************
                    TblConsCCusto.MoveNext
                Wend
            End If
            Set TblConsCCusto = Nothing
            '********************************************************************************************************************
            Sequencia = MFormat(Sequencia + 1, "#####")
            '********************************************************************************************************************
            SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
            SQL = SQL + "Registro" + ", " + Chr(13)
            SQL = SQL + "Empresa" + ", " + Chr(13)
            SQL = SQL + "Sequencia" + ", " + Chr(13)
            SQL = SQL + "CCusto" + ", " + Chr(13)
            SQL = SQL + "Valor" + ", " + Chr(13)
            SQL = SQL + "DC" + ") " + Chr(13)
            SQL = SQL + "VALUES ( " + Chr(13)
            SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
            SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
            If Opt(312).Value = True Then
                  SQL = SQL + MSqlStr(CCustoEmpresa) + ", " + Chr(13)               'CCusto
            Else
                  SQL = SQL + MSqlStr("00000") + ", " + Chr(13)                     'CCusto
            End If
            SQL = SQL + MSqlNum(Total) + ", " + Chr(13)                             'Valor
            SQL = SQL + MSqlStr("C") + ") " + Chr(13)                               'DC
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
        End If
    End If
    '****************************************************************************************************************************
    Set TblConsFolha = Nothing
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    'P95    INSS EMP-INSS/AC/TERC/ED/ENTID
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " SUM(B.InssTotalEmpresa) AS Valor " + Chr(13)
    SQL = SQL + " FROM FpgBase B" + Chr(13)
    SQL = SQL + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "B.Empresa") + Chr(13)
    SQL = SQL + " AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
    SQL = SQL + " AND   B.InssTotalEmpresa > 0" + Chr(13)
    Set TblConsFolha = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    Termometro.Value = Termometro.Value + 1: DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT E.Descricao AS Nome,T.Debite AS Debite,T.Credite AS Credite,T.TipoMovimento AS TipoMovimento" + Chr(13)
    SQL = SQL + " FROM  FpgCadEvento E,ContFolha T" + Chr(13)
    SQL = SQL + " WHERE E.Codigo = T.Evento" + Chr(13)
    SQL = SQL + " AND   T.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   T.Evento  = " + MSqlStr("P95") + Chr(13)
    Set TblConsTipo = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If Not (TblConsTipo.EOF) Then
        LcDebite = TblConsTipo("Debite")
        LcCredite = TblConsTipo("Credite")
        TipoMovimento = TblConsTipo("TipoMovimento")
        TipoMovimentoNome = Left(TblConsTipo("Nome"), 30)
        LcValor = Abs(MVal(TblConsFolha("Valor")))
        Historico = TblConsTipo("Nome") + " CONFORME RESUMO DA FOLHA DE PAGAMENTO DO MES "
        Set TblConsTipo = Nothing
        '************************************************************************************************************************
        Lote = Left(TxtLote, 3) + TipoMovimento
        '************************************************************************************************************************
        FezLancamento = False
        GoSub Lancamento
        '************************************************************************************************************************
        If FezLancamento = True Then
            '********************************************************************************************************************
            SQL = " SELECT " + Chr(13)
            SQL = SQL + " B.Empresa AS Empresa," + Chr(13)
            SQL = SQL + " SUM(B.InssTotalEmpresa) AS Valor " + Chr(13)
            SQL = SQL + " FROM FpgBase B" + Chr(13)
            SQL = SQL + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "B.Empresa") + Chr(13)
            SQL = SQL + " AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
            SQL = SQL + " AND   B.InssTotalEmpresa > 0" + Chr(13)
            SQL = SQL + " GROUP BY B.Empresa" + Chr(13)
            Set TblConsVinc = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsVinc.EOF) Then
                '****************************************************************************************************************
                Sequencia = 0
                '****************************************************************************************************************
                TblConsVinc.MoveFirst
                While Not (TblConsVinc.EOF)
                    '************************************************************************************************************
                    Sequencia = MFormat(Sequencia + 1, "#####")
                    '************************************************************************************************************
                    SQL = "INSERT INTO ContLancamentoVinculo (" + Chr(13)
                    SQL = SQL + "Registro" + ", " + Chr(13)
                    SQL = SQL + "Empresa" + ", " + Chr(13)
                    SQL = SQL + "Sequencia" + ", " + Chr(13)
                    SQL = SQL + "Tipo" + ", " + Chr(13)
                    SQL = SQL + "RefReg" + ", " + Chr(13)
                    SQL = SQL + "Valor" + ", " + Chr(13)
                    SQL = SQL + "ValorDoc" + ", " + Chr(13)
                    SQL = SQL + "EmprReg" + ", " + Chr(13)
                    SQL = SQL + "Documento" + ", " + Chr(13)
                    SQL = SQL + "RefCod" + ", " + Chr(13)
                    SQL = SQL + "RefNom" + ", " + Chr(13)
                    SQL = SQL + "RefCpf" + ", " + Chr(13)
                    SQL = SQL + "RefAux" + ", " + Chr(13)
                    SQL = SQL + "RefTipo" + ") " + Chr(13)
                    SQL = SQL + "VALUES ( " + Chr(13)
                    SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                                             'Registro
                    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                                   'Empresa
                    SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                                               'Sequencia
                    SQL = SQL + MSqlStr("30") + ", " + Chr(13)                                                    'Tipo
                    SQL = SQL + MSqlStr("P95") + ", " + Chr(13)                                                   'RefReg
                    SQL = SQL + MSqlNum(TblConsVinc("Valor")) + ", " + Chr(13)                                    'Valor
                    SQL = SQL + MSqlNum(TblConsVinc("Valor")) + ", " + Chr(13)                                    'ValorDoc
                    SQL = SQL + MSqlStr(TblConsVinc("Empresa")) + ", " + Chr(13)                                  'EmprReg
                    SQL = SQL + MSqlStr(MesAno) + ", " + Chr(13)                                                  'Documento
                    SQL = SQL + MSqlStr("P95") + ", " + Chr(13)                                                   'RefCod
                    SQL = SQL + MSqlStr(TipoMovimentoNome) + ", " + Chr(13)                                       'RefNom
                    SQL = SQL + MSqlStr("") + ", " + Chr(13)                                                      'RefCpf
                    SQL = SQL + MSqlStr("") + ", " + Chr(13)                                                      'RefAux
                    SQL = SQL + MSqlStr("") + ") "                                                                'RefTipo
                    AbreTabela.SqlSELECT (SQL)
                    TblConsVinc.MoveNext
                Wend
                Set TblConsVinc = Nothing
            End If
            '********************************************************************************************************************
            If Opt(311).Value = True Or Opt(314).Value = True Then
                SQL = " SELECT " + Chr(13)
                SQL = SQL + " B.CCusto  AS CCusto," + Chr(13)
                SQL = SQL + " SUM(B.InssTotalEmpresa) AS Valor " + Chr(13)
                SQL = SQL + " FROM FpgBase B" + Chr(13)
                SQL = SQL + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "B.Empresa") + Chr(13)
                SQL = SQL + " AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
                SQL = SQL + " AND   B.InssTotalEmpresa > 0" + Chr(13)
                SQL = SQL + " GROUP BY B.CCusto" + Chr(13)
            End If
            If Opt(312).Value = True Then
                SQL = " SELECT " + Chr(13)
                SQL = SQL + " '000'||B.Empresa AS CCusto," + Chr(13)
                SQL = SQL + " SUM(B.InssTotalEmpresa) AS Valor " + Chr(13)
                SQL = SQL + " FROM FpgBase B" + Chr(13)
                SQL = SQL + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "B.Empresa") + Chr(13)
                SQL = SQL + " AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
                SQL = SQL + " AND   B.InssTotalEmpresa > 0" + Chr(13)
                SQL = SQL + " GROUP BY B.Empresa" + Chr(13)
            End If
            If Opt(313).Value = True Then
                SQL = " SELECT " + Chr(13)
                SQL = SQL + " '00000' AS CCusto," + Chr(13)
                SQL = SQL + MSqlNum(LcValor) + " AS Valor" + Chr(13)
                SQL = SQL + " FROM  DUAL"
            End If
            Set TblConsCCusto = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsCCusto.EOF) Then
                '****************************************************************************************************************
                Sequencia = 0
                Total = 0
                '****************************************************************************************************************
                TblConsCCusto.MoveFirst
                '****************************************************************************************************************
                While Not (TblConsCCusto.EOF)
                    '************************************************************************************************************
                    Sequencia = MFormat(Sequencia + 1, "#####")
                    '************************************************************************************************************
                    SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
                    SQL = SQL + "Registro" + ", " + Chr(13)
                    SQL = SQL + "Empresa" + ", " + Chr(13)
                    SQL = SQL + "Sequencia" + ", " + Chr(13)
                    SQL = SQL + "CCusto" + ", " + Chr(13)
                    SQL = SQL + "Valor" + ", " + Chr(13)
                    SQL = SQL + "DC" + ") " + Chr(13)
                    SQL = SQL + "VALUES ( " + Chr(13)
                    SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
                    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
                    SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
                    SQL = SQL + MSqlStr(TblConsCCusto("CCusto")) + ", " + Chr(13)           'CCusto
                    SQL = SQL + MSqlNum(TblConsCCusto("Valor")) + ", " + Chr(13)            'Valor
                    SQL = SQL + MSqlStr("D") + ") " + Chr(13)                               'DC
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                    Total = Total + MVal(TblConsCCusto("Valor"))
                    CCustoEmpresa = TblConsCCusto("CCusto")
                    '************************************************************************************************************
                    TblConsCCusto.MoveNext
                Wend
            End If
            Set TblConsCCusto = Nothing
            '********************************************************************************************************************
            Sequencia = MFormat(Sequencia + 1, "#####")
            '********************************************************************************************************************
            SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
            SQL = SQL + "Registro" + ", " + Chr(13)
            SQL = SQL + "Empresa" + ", " + Chr(13)
            SQL = SQL + "Sequencia" + ", " + Chr(13)
            SQL = SQL + "CCusto" + ", " + Chr(13)
            SQL = SQL + "Valor" + ", " + Chr(13)
            SQL = SQL + "DC" + ") " + Chr(13)
            SQL = SQL + "VALUES ( " + Chr(13)
            SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
            SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
            If Opt(312).Value = True Then
                SQL = SQL + MSqlStr(CCustoEmpresa) + ", " + Chr(13)                 'CCusto
            Else
                SQL = SQL + MSqlStr("00000") + ", " + Chr(13)                       'CCusto
            End If
            SQL = SQL + MSqlNum(Total) + ", " + Chr(13)                             'Valor
            SQL = SQL + MSqlStr("C") + ") " + Chr(13)                               'DC
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
        End If
    End If
    '****************************************************************************************************************************
    Set TblConsFolha = Nothing
    '****************************************************************************************************************************
    Arquivo.CommitTrans
    Termometro.Visible = False
    Screen.MousePointer = 0
    Close #1
    Close #2
    Exit Sub
Lancamento:
    If Abs(LcValor) < 0.01 Then Return
    If Val(LcDebite) = 0 Or Val(LcCredite) = 0 Then Return
    If LcValor < 0 Then
        SWAP cDebite, LcCredite
        LcValor = Abs(LcValor)
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '********************************************* LANCAMENTO *******************************************************************
    '****************************************************************************************************************************
    RegContabil = PFormat(RegContabil + 1, "{##########}")
    '****************************************************************************************************************************
    SQL = "INSERT INTO ContLancamento (" + Chr(13)
    SQL = SQL + "Empresa ," + Chr(13)
    SQL = SQL + "Registro ," + Chr(13)
    SQL = SQL + "TipoMovimento ," + Chr(13)
    SQL = SQL + "Data ," + Chr(13)
    SQL = SQL + "Lote ," + Chr(13)
    SQL = SQL + "Debite ," + Chr(13)
    SQL = SQL + "Credite ," + Chr(13)
    SQL = SQL + "HistoricoCodigo ," + Chr(13)
    SQL = SQL + "Historico ," + Chr(13)
    SQL = SQL + "Valor ," + Chr(13)
    SQL = SQL + "Efetivado ," + Chr(13)
    SQL = SQL + "Vinculado ," + Chr(13)
    SQL = SQL + "Rateio)" + Chr(13)
    SQL = SQL + "VALUES (" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlStr(RegContabil) + " ," + Chr(13)
    SQL = SQL + AspTip + TipoMovimento + AspTip + " ," + Chr(13)
    SQL = SQL + MSqlDat(DataLcto) + " ," + Chr(13)
    SQL = SQL + MSqlStr(Lote) + " ," + Chr(13)
    SQL = SQL + AspTip + LcDebite + AspTip + " ," + Chr(13)
    SQL = SQL + AspTip + LcCredite + AspTip + " ," + Chr(13)
    SQL = SQL + MSqlStr("0000") + " ," + Chr(13)
    SQL = SQL + AspTip + Historico + HisEmpresa + AspTip + " , " + Chr(13)
    SQL = SQL + AspTip + MStr(Int(LcValor * 100 + 0.5) / 100) + AspTip + " ," + Chr(13)
    SQL = SQL + " NULL" + " ," + Chr(13)
    SQL = SQL + MSqlStr("3") + " ," + Chr(13)
    SQL = SQL + " NULL" + " )"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    FezLancamento = True
    '****************************************************************************************************************************
    Return
End Sub
Private Sub Patrimonio()
    '****************************************************************************************************************************
    Sistema = "PATRIMONIO"
    '****************************************************************************************************************************
    MesAno = Format(TblWorkEmp("Data"), "MMYY")
    DataLcto = MDataUlt(MesAno)
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " SELECT C.Empresa,C.Classe AS Classe" + Chr(13)
    SQL = SQL + " FROM  CafBensCalc C,ContCaf V" + Chr(13)
    SQL = SQL + " WHERE C.Classe = V.Classe" + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "C.Empresa") + Chr(13)
    SQL = SQL + " AND    C.Data = " + MSqlDat(MDataPri(MesAno)) + Chr(13)
    SQL = SQL + " GROUP BY C.Classe,C.Empresa" + Chr(13)
    '****************************************************************************************************************************
    Termometro.Visible = True
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    If Termometro.Max = 0 Then
        Me.Hide
        MsgBox "Não existe Lançamentos para serem efetivados", vbExclamation, "Atenção ..."
        Me.Show
        Screen.MousePointer = 0
        Exit Sub
    End If
    '****************************************************************************************************************************
    Me.Show
    DoEvents
    '****************************************************************************************************************************
    RegContabil = TblWorkEmp("Empresa") + Mid(PFormat(MVal(PSqlMaxReg("ContLancamento", , True)), "##########"), 3)
    '****************************************************************************************************************************
    Set TblConsPatrimonio = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    TblConsPatrimonio.MoveFirst
    '****************************************************************************************************************************
    Arquivo.BeginTrans
    '****************************************************************************************************************************
    While Not (TblConsPatrimonio.EOF)
        Termometro.Value = Termometro.Value + 1: DoEvents
        '************************************************************************************************************************
        HisEmpresa = ""
        If Opt(321).Value = True Then
            HisEmpresa = "EMPRESAS:" + PLstSel("T", ListaEmpresaSelecionado, 2, "L", False) + " "
        End If
        '************************************************************************************************************************
        SQL = " SELECT T.Empresa AS Empresa," + Chr(13)
        SQL = SQL + " C.Codigo AS Classe," + Chr(13)
        SQL = SQL + " C.Nome AS Nome," + Chr(13)
        SQL = SQL + " C.Nome AS Nome," + Chr(13)
        SQL = SQL + " V.DebiteCorr AS DebCorr," + Chr(13)
        SQL = SQL + " P.Classificacao AS DebClas," + Chr(13)
        SQL = SQL + " V.CrediteCorr AS CreCorr," + Chr(13)
        SQL = SQL + " V.DebiteDepr AS DebDepr," + Chr(13)
        SQL = SQL + " V.CrediteDepr AS CreDepr," + Chr(13)
        SQL = SQL + " SUM(T.VrMesAquisicao) AS Aquisicao," + Chr(13)
        SQL = SQL + " SUM(T.VrMesBaixa) AS Baixa," + Chr(13)
        SQL = SQL + " SUM(T.VrMesCorr) AS Correcao," + Chr(13)
        SQL = SQL + " SUM(T.VrMesDepr + VrMesCDepr) AS Depreciacao" + Chr(13)
        SQL = SQL + " FROM CafClasse C,CafBensCalc T,ContCaf V,ContPlano P" + Chr(13)
        SQL = SQL + " WHERE C.Codigo = T.Classe" + Chr(13)
        SQL = SQL + " AND   V.Empresa = P.Empresa" + Chr(13)
        SQL = SQL + " AND   V.DebiteCorr = P.Redutor" + Chr(13)
        SQL = SQL + " AND   V.Classe = T.Classe" + Chr(13)
        SQL = SQL + " AND   V.Empresa = P.Empresa" + Chr(13)
        SQL = SQL + " AND   P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   T.Empresa = " + MSqlStr(TblConsPatrimonio("Empresa")) + Chr(13)
        SQL = SQL + " AND   T.Classe = " + MSqlStr(TblConsPatrimonio("Classe")) + Chr(13)
        SQL = SQL + " AND   T.Data = " + MSqlDat(MDataPri(MesAno)) + Chr(13)
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " C.Codigo," + Chr(13)
        SQL = SQL + " T.Empresa," + Chr(13)
        SQL = SQL + " C.Nome," + Chr(13)
        SQL = SQL + " V.DebiteCorr," + Chr(13)
        SQL = SQL + " P.Classificacao," + Chr(13)
        SQL = SQL + " V.CrediteCorr," + Chr(13)
        SQL = SQL + " V.DebiteDepr," + Chr(13)
        SQL = SQL + " V.CrediteDepr" + Chr(13)
        Set TblConsCaf = AbreTabela.SqlSELECT(SQL)
        '************************************************************************************************************************
        If Not (TblConsCaf.EOF) Then
            '********************************************************************************************************************
            '************************* CORREÇÃO *********************************************************************************
            '********************************************************************************************************************
            LcDebite = TblConsCaf("DebCorr")
            LcCredite = TblConsCaf("CreCorr")
            DebClas = Left(TblConsCaf("DebClas"), 1)
            TipoMovimento = "000"
            LcValor = Abs(MVal(TblConsCaf("Correcao")))
            Historico = "CORREÇÃO DO MES EMPRESA : " + TblConsCaf("Empresa") + " CLASSE : " + TblConsCaf("Classe") + "-" + TblConsCaf("Nome")
            Lote = Left(TxtLote, 3) + TipoMovimento
            '********************************************************************************************************************
            FezLancamento = False
            GoSub Lancamento
            '********************************************************************************************************************
            If FezLancamento = True Then
                '****************************************************************************************************************
                SQL = " SELECT " + Chr(13)
                SQL = SQL + " Empresa," + Chr(13)
                SQL = SQL + " Registro," + Chr(13)
                SQL = SQL + " VrMesDepr + VrMesCDepr AS Valor" + Chr(13)
                SQL = SQL + " FROM  CafBensCalc" + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblConsCaf("Empresa")) + Chr(13)
                SQL = SQL + " AND   Classe = " + MSqlStr(TblConsCaf("Classe")) + Chr(13)
                SQL = SQL + " AND   Data = " + MSqlDat(MDataPri(MesAno)) + Chr(13)
                SQL = SQL + " AND   VrMesDepr + VrMesCDepr > 0" + Chr(13)
                SQL = SQL + " ORDER BY Empresa,Registro" + Chr(13)
                Set TblConsVinc = AbreTabela.SqlSELECT(SQL)
                If Not (TblConsVinc.EOF) Then
                    '************************************************************************************************************
                    Sequencia = 0
                    '************************************************************************************************************
                    TblConsVinc.MoveFirst
                    While Not (TblConsVinc.EOF)
                        '********************************************************************************************************
                        Sequencia = MFormat(Sequencia + 1, "#####")
                        '********************************************************************************************************
                        SQL = "INSERT INTO ContLancamentoVinculo (" + Chr(13)
                        SQL = SQL + "Registro" + ", " + Chr(13)
                        SQL = SQL + "Empresa" + ", " + Chr(13)
                        SQL = SQL + "Sequencia" + ", " + Chr(13)
                        SQL = SQL + "Tipo" + ", " + Chr(13)
                        SQL = SQL + "RefReg" + ", " + Chr(13)
                        SQL = SQL + "Valor" + ", " + Chr(13)
                        SQL = SQL + "ValorDoc" + ", " + Chr(13)
                        SQL = SQL + "EmprReg" + ", " + Chr(13)
                        SQL = SQL + "Documento" + ", " + Chr(13)
                        SQL = SQL + "RefCod" + ", " + Chr(13)
                        SQL = SQL + "RefNom" + ", " + Chr(13)
                        SQL = SQL + "RefCpf" + ", " + Chr(13)
                        SQL = SQL + "RefAux" + ", " + Chr(13)
                        SQL = SQL + "RefTipo" + ") " + Chr(13)
                        SQL = SQL + "VALUES ( " + Chr(13)
                        SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                                             'Registro
                        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                                   'Empresa
                        SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                                               'Sequencia
                        SQL = SQL + MSqlStr("50") + ", " + Chr(13)                                                    'Tipo
                        SQL = SQL + MSqlStr(TblConsVinc("Registro")) + ", " + Chr(13)                                 'RefReg
                        SQL = SQL + MSqlNum(TblConsVinc("Valor")) + ", " + Chr(13)                                    'Valor
                        SQL = SQL + MSqlNum(TblConsVinc("Valor")) + ", " + Chr(13)                                    'ValorDoc
                        SQL = SQL + MSqlStr(TblConsVinc("Empresa")) + ", " + Chr(13)                                  'EmprReg
                        SQL = SQL + MSqlStr(MesAno) + ", " + Chr(13)                                                  'Documento
                        SQL = SQL + MSqlStr(TblConsCaf("Classe")) + ", " + Chr(13)                                    'RefCod
                        SQL = SQL + MSqlStr("DEPRECIAÇÃO") + ", " + Chr(13)                                           'RefNom
                        SQL = SQL + MSqlStr("") + ", " + Chr(13)                                                      'RefCpf
                        SQL = SQL + MSqlStr("") + ", " + Chr(13)                                                      'RefAux
                        SQL = SQL + MSqlStr("") + ") "                                                                'RefTipo
                        AbreTabela.SqlSELECT (SQL)
                        TblConsVinc.MoveNext
                    Wend
                    Set TblConsVinc = Nothing
                End If
                '****************************************************************************************************************
                If Opt(311).Value = True Or Opt(314).Value = True Then
                    SQL = " SELECT " + Chr(13)
                    SQL = SQL + " F.CCusto  AS CCusto," + Chr(13)
                    SQL = SQL + " SUM(M.VrMesCorr + Corr) AS Valor" + Chr(13)
                    SQL = SQL + " FROM  CafBensCalc M,CafBens F " + Chr(13)
                    SQL = SQL + " WHERE M.Empresa = F.Empresa " + Chr(13)
                    SQL = SQL + " AND   M.Registro = F.Registro " + Chr(13)
                    SQL = SQL + " AND   M.Empresa = " + MSqlStr(TblConsCaf("Empresa")) + Chr(13)
                    SQL = SQL + " AND   M.Classe = " + MSqlStr(TblConsCaf("Classe")) + Chr(13)
                    SQL = SQL + " AND   M.Data = " + MSqlDat(MDataPri(MesAno)) + Chr(13)
                    SQL = SQL + " AND   M.VrMesDepr + M.VrMesCDepr > 0" + Chr(13)
                    SQL = SQL + " GROUP BY F.CCusto " + Chr(13)
                End If
                If Opt(312).Value = True Then
                    SQL = " SELECT " + Chr(13)
                    SQL = SQL + " '000'||F.Empresa AS CCusto," + Chr(13)
                    SQL = SQL + " SUM(M.VrMesCorr + Corr) AS Valor) AS Valor" + Chr(13)
                    SQL = SQL + " FROM  CafBensCalc M,CafBens F " + Chr(13)
                    SQL = SQL + " WHERE M.Empresa = F.Empresa " + Chr(13)
                    SQL = SQL + " AND   M.Registro = F.Registro " + Chr(13)
                    SQL = SQL + " AND   M.Empresa = " + MSqlStr(TblConsCaf("Empresa")) + Chr(13)
                    SQL = SQL + " AND   M.Classe = " + MSqlStr(TblConsCaf("Classe")) + Chr(13)
                    SQL = SQL + " AND   M.Data = " + MSqlDat(MDataPri(MesAno)) + Chr(13)
                    SQL = SQL + " AND   M.VrMesDepr + M.VrMesCDepr > 0" + Chr(13)
                    SQL = SQL + " GROUP BY F.Empresa" + Chr(13)
                End If
                If Opt(313).Value = True Then
                    SQL = " SELECT " + Chr(13)
                    SQL = SQL + " '00000' AS CCusto," + Chr(13)
                    SQL = SQL + MSqlNum(LcValor) + " AS Valor" + Chr(13)
                    SQL = SQL + " FROM  DUAL"
                End If
                Set TblConsCCusto = AbreTabela.SqlSELECT(SQL)
                If Not (TblConsCCusto.EOF) Then
                    '************************************************************************************************************
                    Sequencia = 0
                    Total = 0
                    '************************************************************************************************************
                    TblConsCCusto.MoveFirst
                    '************************************************************************************************************
                    While Not (TblConsCCusto.EOF)
                        '********************************************************************************************************
                        Sequencia = MFormat(Sequencia + 1, "#####")
                        '********************************************************************************************************
                        SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
                        SQL = SQL + "Registro" + ", " + Chr(13)
                        SQL = SQL + "Empresa" + ", " + Chr(13)
                        SQL = SQL + "Sequencia" + ", " + Chr(13)
                        SQL = SQL + "CCusto" + ", " + Chr(13)
                        SQL = SQL + "Valor" + ", " + Chr(13)
                        SQL = SQL + "DC" + ") " + Chr(13)
                        SQL = SQL + "VALUES ( " + Chr(13)
                        SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
                        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
                        SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
                        SQL = SQL + MSqlStr(TblConsCCusto("CCusto")) + ", " + Chr(13)           'CCusto
                        SQL = SQL + MSqlNum(TblConsCCusto("Valor")) + ", " + Chr(13)            'Valor
                        If DebClas >= "3" Then
                            SQL = SQL + MSqlStr("D") + ") " + Chr(13)                           'DC
                        Else
                            SQL = SQL + MSqlStr("C") + ") " + Chr(13)
                        End If
                        AbreTabela.SqlSELECT (SQL)
                        '********************************************************************************************************
                        Total = Total + MVal(TblConsCCusto("Valor"))
                        CCustoEmpresa = TblConsCCusto("CCusto")
                        '********************************************************************************************************
                        TblConsCCusto.MoveNext
                    Wend
                End If
                Set TblConsCCusto = Nothing
                '****************************************************************************************************************
                Sequencia = MFormat(Sequencia + 1, "#####")
                '****************************************************************************************************************
                SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
                SQL = SQL + "Registro" + ", " + Chr(13)
                SQL = SQL + "Empresa" + ", " + Chr(13)
                SQL = SQL + "Sequencia" + ", " + Chr(13)
                SQL = SQL + "CCusto" + ", " + Chr(13)
                SQL = SQL + "Valor" + ", " + Chr(13)
                SQL = SQL + "DC" + ") " + Chr(13)
                SQL = SQL + "VALUES ( " + Chr(13)
                SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
                SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
                SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
                If Opt(312).Value = True Then
                     SQL = SQL + MSqlStr(CCustoEmpresa) + ", " + Chr(13)                'CCusto
                Else
                     SQL = SQL + MSqlStr("00000") + ", " + Chr(13)                      'CCusto
                End If
                SQL = SQL + MSqlNum(Total) + ", " + Chr(13)                             'Valor
                If DebClas >= "3" Then
                    SQL = SQL + MSqlStr("C") + ") " + Chr(13)                           'DC
                Else
                    SQL = SQL + MSqlStr("D") + ") " + Chr(13)
                End If
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************************************************************
            End If
            '********************************************************************************************************************
            '************************* DEPRECIAÇÃO ******************************************************************************
            '********************************************************************************************************************
            LcDebite = TblConsCaf("DebDepr")
            LcCredite = TblConsCaf("CreDepr")
            TipoMovimento = "000"
            LcValor = Abs(MVal(TblConsCaf("Depreciacao")))
            Historico = "DEPRECIAÇÃO DO MES EMPRESA : " + TblConsCaf("Empresa") + " CLASSE : " + TblConsCaf("Classe") + "-" + TblConsCaf("Nome")
            Lote = Left(TxtLote, 3) + TipoMovimento
            '********************************************************************************************************************
            FezLancamento = False
            GoSub Lancamento
            '********************************************************************************************************************
            If FezLancamento = True Then
                '****************************************************************************************************************
                SQL = " SELECT " + Chr(13)
                SQL = SQL + " Empresa," + Chr(13)
                SQL = SQL + " Registro," + Chr(13)
                SQL = SQL + " VrMesDepr + VrMesCDepr AS Valor" + Chr(13)
                SQL = SQL + " FROM  CafBensCalc" + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblConsCaf("Empresa")) + Chr(13)
                SQL = SQL + " AND   Classe = " + MSqlStr(TblConsCaf("Classe")) + Chr(13)
                SQL = SQL + " AND   Data = " + MSqlDat(MDataPri(MesAno)) + Chr(13)
                SQL = SQL + " AND   VrMesDepr + VrMesCDepr > 0" + Chr(13)
                SQL = SQL + " ORDER BY Empresa,Registro" + Chr(13)
                Set TblConsVinc = AbreTabela.SqlSELECT(SQL)
                If Not (TblConsVinc.EOF) Then
                    '************************************************************************************************************
                    Sequencia = 0
                    '************************************************************************************************************
                    TblConsVinc.MoveFirst
                    While Not (TblConsVinc.EOF)
                        '********************************************************************************************************
                        Sequencia = MFormat(Sequencia + 1, "#####")
                        '********************************************************************************************************
                        SQL = "INSERT INTO ContLancamentoVinculo (" + Chr(13)
                        SQL = SQL + "Registro" + ", " + Chr(13)
                        SQL = SQL + "Empresa" + ", " + Chr(13)
                        SQL = SQL + "Sequencia" + ", " + Chr(13)
                        SQL = SQL + "Tipo" + ", " + Chr(13)
                        SQL = SQL + "RefReg" + ", " + Chr(13)
                        SQL = SQL + "Valor" + ", " + Chr(13)
                        SQL = SQL + "ValorDoc" + ", " + Chr(13)
                        SQL = SQL + "EmprReg" + ", " + Chr(13)
                        SQL = SQL + "Documento" + ", " + Chr(13)
                        SQL = SQL + "RefCod" + ", " + Chr(13)
                        SQL = SQL + "RefNom" + ", " + Chr(13)
                        SQL = SQL + "RefCpf" + ", " + Chr(13)
                        SQL = SQL + "RefAux" + ", " + Chr(13)
                        SQL = SQL + "RefTipo" + ") " + Chr(13)
                        SQL = SQL + "VALUES ( " + Chr(13)
                        SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                                             'Registro
                        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                                   'Empresa
                        SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                                               'Sequencia
                        SQL = SQL + MSqlStr("50") + ", " + Chr(13)                                                    'Tipo
                        SQL = SQL + MSqlStr(TblConsVinc("Registro")) + ", " + Chr(13)                                 'RefReg
                        SQL = SQL + MSqlNum(TblConsVinc("Valor")) + ", " + Chr(13)                                    'Valor
                        SQL = SQL + MSqlNum(TblConsVinc("Valor")) + ", " + Chr(13)                                    'ValorDoc
                        SQL = SQL + MSqlStr(TblConsVinc("Empresa")) + ", " + Chr(13)                                  'EmprReg
                        SQL = SQL + MSqlStr(MesAno) + ", " + Chr(13)                                                  'Documento
                        SQL = SQL + MSqlStr(TblConsCaf("Classe")) + ", " + Chr(13)                                    'RefCod
                        SQL = SQL + MSqlStr("DEPRECIAÇÃO") + ", " + Chr(13)                                           'RefNom
                        SQL = SQL + MSqlStr("") + ", " + Chr(13)                                                      'RefCpf
                        SQL = SQL + MSqlStr("") + ", " + Chr(13)                                                      'RefAux
                        SQL = SQL + MSqlStr("") + ") "                                                                'RefTipo
                        AbreTabela.SqlSELECT (SQL)
                        TblConsVinc.MoveNext
                    Wend
                    Set TblConsVinc = Nothing
                End If
                '****************************************************************************************************************
                If Opt(311).Value = True Or Opt(314).Value = True Then
                    SQL = " SELECT " + Chr(13)
                    SQL = SQL + " F.CCusto  AS CCusto," + Chr(13)
                    SQL = SQL + " SUM(M.VrMesDepr + VrMesCDepr) AS Valor" + Chr(13)
                    SQL = SQL + " FROM  CafBensCalc M,CafBens F " + Chr(13)
                    SQL = SQL + " WHERE M.Empresa = F.Empresa " + Chr(13)
                    SQL = SQL + " AND   M.Registro = F.Registro " + Chr(13)
                    SQL = SQL + " AND   M.Empresa = " + MSqlStr(TblConsCaf("Empresa")) + Chr(13)
                    SQL = SQL + " AND   M.Classe = " + MSqlStr(TblConsCaf("Classe")) + Chr(13)
                    SQL = SQL + " AND   M.Data = " + MSqlDat(MDataPri(MesAno)) + Chr(13)
                    SQL = SQL + " AND   M.VrMesDepr + M.VrMesCDepr > 0" + Chr(13)
                    SQL = SQL + " GROUP BY F.CCusto " + Chr(13)
                End If
                If Opt(312).Value = True Then
                    SQL = " SELECT " + Chr(13)
                    SQL = SQL + " '000'||F.Empresa AS CCusto," + Chr(13)
                    SQL = SQL + " SUM(M.VrMesDepr + VrMesCDepr) AS Valor" + Chr(13)
                    SQL = SQL + " FROM  CafBensCalc M,CafBens F " + Chr(13)
                    SQL = SQL + " WHERE M.Empresa = F.Empresa " + Chr(13)
                    SQL = SQL + " AND   M.Registro = F.Registro " + Chr(13)
                    SQL = SQL + " AND   M.Empresa = " + MSqlStr(TblConsCaf("Empresa")) + Chr(13)
                    SQL = SQL + " AND   M.Classe = " + MSqlStr(TblConsCaf("Classe")) + Chr(13)
                    SQL = SQL + " AND   M.Data = " + MSqlDat(MDataPri(MesAno)) + Chr(13)
                    SQL = SQL + " AND   M.VrMesDepr + M.VrMesCDepr > 0" + Chr(13)
                    SQL = SQL + " GROUP BY F.Empresa" + Chr(13)
                End If
                If Opt(313).Value = True Then
                    SQL = " SELECT " + Chr(13)
                    SQL = SQL + " '00000' AS CCusto," + Chr(13)
                    SQL = SQL + MSqlNum(LcValor) + " AS Valor" + Chr(13)
                    SQL = SQL + " FROM  DUAL"
                End If
                Set TblConsCCusto = AbreTabela.SqlSELECT(SQL)
                If Not (TblConsCCusto.EOF) Then
                    '************************************************************************************************************
                    Sequencia = 0
                    Total = 0
                    '************************************************************************************************************
                    TblConsCCusto.MoveFirst
                    '************************************************************************************************************
                    While Not (TblConsCCusto.EOF)
                        '********************************************************************************************************
                        Sequencia = MFormat(Sequencia + 1, "#####")
                        '********************************************************************************************************
                        SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
                        SQL = SQL + "Registro" + ", " + Chr(13)
                        SQL = SQL + "Empresa" + ", " + Chr(13)
                        SQL = SQL + "Sequencia" + ", " + Chr(13)
                        SQL = SQL + "CCusto" + ", " + Chr(13)
                        SQL = SQL + "Valor" + ", " + Chr(13)
                        SQL = SQL + "DC" + ") " + Chr(13)
                        SQL = SQL + "VALUES ( " + Chr(13)
                        SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
                        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
                        SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
                        SQL = SQL + MSqlStr(TblConsCCusto("CCusto")) + ", " + Chr(13)           'CCusto
                        SQL = SQL + MSqlNum(TblConsCCusto("Valor")) + ", " + Chr(13)            'Valor
                        If DebClas >= "3" Then
                            SQL = SQL + MSqlStr("D") + ") " + Chr(13)                           'DC
                        Else
                            SQL = SQL + MSqlStr("C") + ") " + Chr(13)
                        End If
                        AbreTabela.SqlSELECT (SQL)
                        '********************************************************************************************************
                        Total = Total + MVal(TblConsCCusto("Valor"))
                        CCustoEmpresa = TblConsCCusto("CCusto")
                        '********************************************************************************************************
                        TblConsCCusto.MoveNext
                    Wend
                End If
                Set TblConsCCusto = Nothing
                '****************************************************************************************************************
                Sequencia = MFormat(Sequencia + 1, "#####")
                '****************************************************************************************************************
                SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
                SQL = SQL + "Registro" + ", " + Chr(13)
                SQL = SQL + "Empresa" + ", " + Chr(13)
                SQL = SQL + "Sequencia" + ", " + Chr(13)
                SQL = SQL + "CCusto" + ", " + Chr(13)
                SQL = SQL + "Valor" + ", " + Chr(13)
                SQL = SQL + "DC" + ") " + Chr(13)
                SQL = SQL + "VALUES ( " + Chr(13)
                SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
                SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
                SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
                If Opt(312).Value = True Then
                     SQL = SQL + MSqlStr(CCustoEmpresa) + ", " + Chr(13)                'CCusto
                Else
                     SQL = SQL + MSqlStr("00000") + ", " + Chr(13)                      'CCusto
                End If
                SQL = SQL + MSqlNum(Total) + ", " + Chr(13)                             'Valor
                If DebClas >= "3" Then
                    SQL = SQL + MSqlStr("C") + ") " + Chr(13)                           'DC
                Else
                    SQL = SQL + MSqlStr("D") + ") " + Chr(13)
                End If
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************************************************************
            End If
        End If
        TblConsPatrimonio.MoveNext
    Wend
    Set TblConsPatrimonio = Nothing
    '****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = 3
    Set TblConsPatrimonio = Nothing
    '****************************************************************************************************************************
    Arquivo.CommitTrans
    Termometro.Visible = False
    Screen.MousePointer = 0
    Close #1
    Close #2
    Exit Sub
Lancamento:
    If Abs(LcValor) < 0.01 Then Return
    If Val(LcDebite) = 0 Or Val(LcCredite) = 0 Then Return
    If LcValor < 0 Then
        SWAP cDebite, LcCredite
        LcValor = Abs(LcValor)
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '********************************************* LANCAMENTO *******************************************************************
    '****************************************************************************************************************************
    RegContabil = PFormat(RegContabil + 1, "{##########}")
    '****************************************************************************************************************************
    SQL = "INSERT INTO ContLancamento (" + Chr(13)
    SQL = SQL + "Empresa ," + Chr(13)
    SQL = SQL + "Registro ," + Chr(13)
    SQL = SQL + "TipoMovimento ," + Chr(13)
    SQL = SQL + "Data ," + Chr(13)
    SQL = SQL + "Lote ," + Chr(13)
    SQL = SQL + "Debite ," + Chr(13)
    SQL = SQL + "Credite ," + Chr(13)
    SQL = SQL + "HistoricoCodigo ," + Chr(13)
    SQL = SQL + "Historico ," + Chr(13)
    SQL = SQL + "Valor ," + Chr(13)
    SQL = SQL + "Efetivado ," + Chr(13)
    SQL = SQL + "Vinculado ," + Chr(13)
    SQL = SQL + "Rateio)" + Chr(13)
    SQL = SQL + "VALUES (" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlStr(RegContabil) + " ," + Chr(13)
    SQL = SQL + AspTip + TipoMovimento + AspTip + " ," + Chr(13)
    SQL = SQL + MSqlDat(DataLcto) + " ," + Chr(13)
    SQL = SQL + MSqlStr(Lote) + " ," + Chr(13)
    SQL = SQL + AspTip + LcDebite + AspTip + " ," + Chr(13)
    SQL = SQL + AspTip + LcCredite + AspTip + " ," + Chr(13)
    SQL = SQL + MSqlStr("0000") + " ," + Chr(13)
    SQL = SQL + AspTip + Historico + HisEmpresa + AspTip + " , " + Chr(13)
    SQL = SQL + AspTip + MStr(Int(LcValor * 100 + 0.5) / 100) + AspTip + " ," + Chr(13)
    SQL = SQL + " NULL" + " ," + Chr(13)
    SQL = SQL + MSqlStr("5") + " ," + Chr(13)
    SQL = SQL + " NULL" + " )"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    FezLancamento = True
    '****************************************************************************************************************************
    Return
End Sub

Private Sub FolhaFerias()
    '****************************************************************************************************************************
    'P01    PROVISÃO DE FÉRIAS
    'P02    INSS DA PROVISÃO DE FÉRIAS
    'P03    FGTS DA PROVISÃO DE FÉRIAS
    '****************************************************************************************************************************
    Sistema = "FOLHA"
    '****************************************************************************************************************************
    MesAno = Format(TblWorkEmp("Data"), "MMYY")
    DataLcto = MDataUlt(MesAno)
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Arquivo.BeginTrans
    '****************************************************************************************************************************
    'P01    PROVISÃO DE FÉRIAS
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " SUM(ValorFerias)  AS Valor" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "       SELECT " + Chr(13)
    SQL = SQL + "       SUM(B.ValorVencido + B.ValorProporcional + B.Valor1_3)  AS ValorFerias" + Chr(13)
    SQL = SQL + "       FROM FpgProvFerias B,FpgBase F" + Chr(13)
    SQL = SQL + "      " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
    SQL = SQL + "       AND   F.MesAno = " + MSqlStr(MesAno) + Chr(13)
    SQL = SQL + "       AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
    SQL = SQL + "       AND   B.Chapa = F.Chapa " + Chr(13)
    SQL = SQL + "       AND   B.ValorVencido + B.ValorProporcional + B.Valor1_3 > 0" + Chr(13)
    SQL = SQL + "       GROUP BY F.Empresa" + Chr(13)
    SQL = SQL + "       UNION ALL" + Chr(13)
    SQL = SQL + "       SELECT " + Chr(13)
    SQL = SQL + "      -SUM(B.ValorVencido + B.ValorProporcional + B.Valor1_3)  AS ValorFerias" + Chr(13)
    SQL = SQL + "       FROM FpgProvFerias B,FpgBase F" + Chr(13)
    SQL = SQL + "       " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
    SQL = SQL + "       AND   F.MesAno = " + MSqlStr(MDataAnt(MesAno)) + Chr(13)
    SQL = SQL + "       AND   B.MesAno = " + MSqlStr(MDataAnt(MesAno)) + Chr(13)
    SQL = SQL + "       AND   B.Chapa = F.Chapa " + Chr(13)
    SQL = SQL + "       AND   B.ValorVencido + B.ValorProporcional + B.Valor1_3 > 0" + Chr(13)
    SQL = SQL + "       AND   (F.Chapa,F.CCusto) IN (" + Chr(13)
    SQL = SQL + "                                    SELECT F.Chapa,F.CCusto" + Chr(13)
    SQL = SQL + "                                    FROM FpgProvFerias B,FpgBase F" + Chr(13)
    SQL = SQL + "                                    " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
    SQL = SQL + "                                    AND   F.MesAno = " + MSqlStr(MesAno) + Chr(13)
    SQL = SQL + "                                    AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
    SQL = SQL + "                                    AND   B.Chapa = F.Chapa " + Chr(13)
    SQL = SQL + "                                    AND   B.Valorvencido + B.Valorproporcional + B.Valor1_3 > 0" + Chr(13)
    SQL = SQL + "                                   )"
    SQL = SQL + "      )" + Chr(13)
    Set TblConsFolha = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    SQL = " SELECT E.Descricao AS Nome,T.Debite AS Debite,T.Credite AS Credite,T.TipoMovimento AS TipoMovimento" + Chr(13)
    SQL = SQL + " FROM  FpgCadEvento E,ContFolha T" + Chr(13)
    SQL = SQL + " WHERE E.Codigo = T.Evento" + Chr(13)
    SQL = SQL + " AND   T.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   T.Evento  = " + MSqlStr("P01") + Chr(13)
    Set TblConsTipo = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    Termometro.Value = Termometro.Value + 1: DoEvents
    '****************************************************************************************************************************
    If Not (TblConsTipo.EOF) Then
        LcDebite = TblConsTipo("Debite")
        LcCredite = TblConsTipo("Credite")
        TipoMovimento = TblConsTipo("TipoMovimento")
        TipoMovimentoNome = Left(TblConsTipo("Nome"), 30)
        LcValor = Abs(MVal(TblConsFolha("Valor")))
        Historico = TblConsTipo("Nome") + " CONFORME RESUMO DA FOLHA DE PAGAMENTO DO MES "
        Set TblConsTipo = Nothing
        '************************************************************************************************************************
        Lote = Left(TxtLote, 3) + TipoMovimento
        '************************************************************************************************************************
        FezLancamento = False
        GoSub Lancamento
        '************************************************************************************************************************
        If FezLancamento = True Then
            '********************************************************************************************************************
            SQL = " SELECT " + Chr(13)
            SQL = SQL + " Empresa," + Chr(13)
            SQL = SQL + " SUM(ValorFerias)  AS ValorFerias," + Chr(13)
            SQL = SQL + " SUM(Valor1_3)  AS Valor1_3," + Chr(13)
            SQL = SQL + " SUM(ValorProporcional)  AS ValorProporcional" + Chr(13)
            SQL = SQL + " FROM (" + Chr(13)
            SQL = SQL + "       SELECT " + Chr(13)
            SQL = SQL + "       F.Empresa AS Empresa," + Chr(13)
            SQL = SQL + "       SUM(NVL(B.ValorVencido,0))  AS ValorFerias," + Chr(13)
            SQL = SQL + "       SUM(NVL(B.Valor1_3,0))  AS Valor1_3," + Chr(13)
            SQL = SQL + "       SUM(NVL(B.ValorProporcional,0))  AS ValorProporcional" + Chr(13)
            SQL = SQL + "       FROM FpgProvFerias B,FpgBase F" + Chr(13)
            SQL = SQL + "       " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
            SQL = SQL + "       AND   F.MesAno = " + MSqlStr(MesAno) + Chr(13)
            SQL = SQL + "       AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
            SQL = SQL + "       AND   B.Chapa = F.Chapa " + Chr(13)
            SQL = SQL + "       AND   B.ValorVencido + B.ValorProporcional + B.Valor1_3 > 0" + Chr(13)
            SQL = SQL + "       GROUP BY F.Empresa" + Chr(13)
            SQL = SQL + "       UNION ALL" + Chr(13)
            SQL = SQL + "       SELECT " + Chr(13)
            SQL = SQL + "       F.Empresa AS Empresa," + Chr(13)
            SQL = SQL + "      -SUM(B.ValorVencido)  AS ValorFerias," + Chr(13)
            SQL = SQL + "      -SUM(B.Valor1_3)  AS Valor1_3," + Chr(13)
            SQL = SQL + "      -SUM(B.ValorProporcional)  AS ValorProporcional" + Chr(13)
            SQL = SQL + "       FROM FpgProvFerias B,FpgBase F" + Chr(13)
            SQL = SQL + "       " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
            SQL = SQL + "       AND   F.MesAno = " + MSqlStr(MDataAnt(MesAno)) + Chr(13)
            SQL = SQL + "       AND   B.MesAno = " + MSqlStr(MDataAnt(MesAno)) + Chr(13)
            SQL = SQL + "       AND   B.Chapa = F.Chapa " + Chr(13)
            SQL = SQL + "       AND   B.ValorVencido + B.ValorProporcional + B.Valor1_3 > 0" + Chr(13)
            SQL = SQL + "       AND   (F.Chapa,F.CCusto) IN (" + Chr(13)
            SQL = SQL + "                                    SELECT F.Chapa,F.CCusto" + Chr(13)
            SQL = SQL + "                                    FROM FpgProvFerias B,FpgBase F" + Chr(13)
            SQL = SQL + "                                    " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
            SQL = SQL + "                                    AND   F.MesAno = " + MSqlStr(MesAno) + Chr(13)
            SQL = SQL + "                                    AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
            SQL = SQL + "                                    AND   B.Chapa = F.Chapa " + Chr(13)
            SQL = SQL + "                                    AND   B.ValorVencido + B.ValorProporcional + B.Valor1_3 > 0" + Chr(13)
            SQL = SQL + "                                   )"
            SQL = SQL + "       GROUP BY F.Empresa" + Chr(13)
            SQL = SQL + "      )" + Chr(13)
            SQL = SQL + " GROUP BY Empresa" + Chr(13)
            Set TblConsVinc = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsVinc.EOF) Then
                '****************************************************************************************************************
                Sequencia = 0
                '****************************************************************************************************************
                TblConsVinc.MoveFirst
                While Not (TblConsVinc.EOF)
                    If TblConsVinc("ValorFerias") > 0 Then
                        '********************************************************************************************************
                        Sequencia = MFormat(Sequencia + 1, "#####")
                        '********************************************************************************************************
                        SQL = "INSERT INTO ContLancamentoVinculo (" + Chr(13)
                        SQL = SQL + "Registro" + ", " + Chr(13)
                        SQL = SQL + "Empresa" + ", " + Chr(13)
                        SQL = SQL + "Sequencia" + ", " + Chr(13)
                        SQL = SQL + "Tipo" + ", " + Chr(13)
                        SQL = SQL + "RefReg" + ", " + Chr(13)
                        SQL = SQL + "Valor" + ", " + Chr(13)
                        SQL = SQL + "ValorDoc" + ", " + Chr(13)
                        SQL = SQL + "EmprReg" + ", " + Chr(13)
                        SQL = SQL + "Documento" + ", " + Chr(13)
                        SQL = SQL + "RefCod" + ", " + Chr(13)
                        SQL = SQL + "RefNom" + ", " + Chr(13)
                        SQL = SQL + "RefCpf" + ", " + Chr(13)
                        SQL = SQL + "RefAux" + ", " + Chr(13)
                        SQL = SQL + "RefTipo" + ") " + Chr(13)
                        SQL = SQL + "VALUES ( " + Chr(13)
                        SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                                             'Registro
                        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                                   'Empresa
                        SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                                               'Sequencia
                        SQL = SQL + MSqlStr("31") + ", " + Chr(13)                                                    'Tipo
                        SQL = SQL + MSqlStr("P01") + ", " + Chr(13)                                                   'RefReg
                        SQL = SQL + MSqlNum(TblConsVinc("ValorFerias")) + ", " + Chr(13)                              'Valor
                        SQL = SQL + MSqlNum(TblConsVinc("ValorFerias")) + ", " + Chr(13)                              'ValorDoc
                        SQL = SQL + MSqlStr(TblConsVinc("Empresa")) + ", " + Chr(13)                                  'EmprReg
                        SQL = SQL + MSqlStr(MesAno) + ", " + Chr(13)                                                  'Documento
                        SQL = SQL + MSqlStr("P01") + ", " + Chr(13)                                                   'RefCod
                        SQL = SQL + MSqlStr(TipoMovimentoNome) + ", " + Chr(13)                                       'RefNom
                        SQL = SQL + MSqlStr("") + ", " + Chr(13)                                                      'RefCpf
                        SQL = SQL + MSqlStr("") + ", " + Chr(13)                                                      'RefAux
                        SQL = SQL + MSqlStr("") + ") "                                                                'RefTipo
                        AbreTabela.SqlSELECT (SQL)
                    End If
                    If TblConsVinc("Valor1_3") > 0 Then
                        '********************************************************************************************************
                        Sequencia = MFormat(Sequencia + 1, "#####")
                        '********************************************************************************************************
                        SQL = "INSERT INTO ContLancamentoVinculo (" + Chr(13)
                        SQL = SQL + "Registro" + ", " + Chr(13)
                        SQL = SQL + "Empresa" + ", " + Chr(13)
                        SQL = SQL + "Sequencia" + ", " + Chr(13)
                        SQL = SQL + "Tipo" + ", " + Chr(13)
                        SQL = SQL + "RefReg" + ", " + Chr(13)
                        SQL = SQL + "Valor" + ", " + Chr(13)
                        SQL = SQL + "ValorDoc" + ", " + Chr(13)
                        SQL = SQL + "EmprReg" + ", " + Chr(13)
                        SQL = SQL + "Documento" + ", " + Chr(13)
                        SQL = SQL + "RefCod" + ", " + Chr(13)
                        SQL = SQL + "RefNom" + ", " + Chr(13)
                        SQL = SQL + "RefCpf" + ", " + Chr(13)
                        SQL = SQL + "RefAux" + ", " + Chr(13)
                        SQL = SQL + "RefTipo" + ") " + Chr(13)
                        SQL = SQL + "VALUES ( " + Chr(13)
                        SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                                             'Registro
                        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                                   'Empresa
                        SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                                               'Sequencia
                        SQL = SQL + MSqlStr("33") + ", " + Chr(13)                                                    'Tipo
                        SQL = SQL + MSqlStr("P01") + ", " + Chr(13)                                                   'RefReg
                        SQL = SQL + MSqlNum(TblConsVinc("Valor1_3")) + ", " + Chr(13)                                 'Valor
                        SQL = SQL + MSqlNum(TblConsVinc("Valor1_3")) + ", " + Chr(13)                                 'ValorDoc
                        SQL = SQL + MSqlStr(TblConsVinc("Empresa")) + ", " + Chr(13)                                  'EmprReg
                        SQL = SQL + MSqlStr(MesAno) + ", " + Chr(13)                                                  'Documento
                        SQL = SQL + MSqlStr("P01") + ", " + Chr(13)                                                   'RefCod
                        SQL = SQL + MSqlStr(TipoMovimentoNome) + ", " + Chr(13)                                       'RefNom
                        SQL = SQL + MSqlStr("") + ", " + Chr(13)                                                      'RefCpf
                        SQL = SQL + MSqlStr("") + ", " + Chr(13)                                                      'RefAux
                        SQL = SQL + MSqlStr("") + ") "                                                                'RefTipo
                        AbreTabela.SqlSELECT (SQL)
                    End If
                    If TblConsVinc("ValorProporcional") > 0 Then
                        '********************************************************************************************************
                        Sequencia = MFormat(Sequencia + 1, "#####")
                        '********************************************************************************************************
                        SQL = "INSERT INTO ContLancamentoVinculo (" + Chr(13)
                        SQL = SQL + "Registro" + ", " + Chr(13)
                        SQL = SQL + "Empresa" + ", " + Chr(13)
                        SQL = SQL + "Sequencia" + ", " + Chr(13)
                        SQL = SQL + "Tipo" + ", " + Chr(13)
                        SQL = SQL + "RefReg" + ", " + Chr(13)
                        SQL = SQL + "Valor" + ", " + Chr(13)
                        SQL = SQL + "ValorDoc" + ", " + Chr(13)
                        SQL = SQL + "EmprReg" + ", " + Chr(13)
                        SQL = SQL + "Documento" + ", " + Chr(13)
                        SQL = SQL + "RefCod" + ", " + Chr(13)
                        SQL = SQL + "RefNom" + ", " + Chr(13)
                        SQL = SQL + "RefCpf" + ", " + Chr(13)
                        SQL = SQL + "RefAux" + ", " + Chr(13)
                        SQL = SQL + "RefTipo" + ") " + Chr(13)
                        SQL = SQL + "VALUES ( " + Chr(13)
                        SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                                             'Registro
                        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                                   'Empresa
                        SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                                               'Sequencia
                        SQL = SQL + MSqlStr("34") + ", " + Chr(13)                                                    'Tipo
                        SQL = SQL + MSqlStr("P01") + ", " + Chr(13)                                                   'RefReg
                        SQL = SQL + MSqlNum(TblConsVinc("ValorProporcional")) + ", " + Chr(13)                        'Valor
                        SQL = SQL + MSqlNum(TblConsVinc("ValorProporcional")) + ", " + Chr(13)                        'ValorDoc
                        SQL = SQL + MSqlStr(TblConsVinc("Empresa")) + ", " + Chr(13)                                  'EmprReg
                        SQL = SQL + MSqlStr(MesAno) + ", " + Chr(13)                                                  'Documento
                        SQL = SQL + MSqlStr("P01") + ", " + Chr(13)                                                   'RefCod
                        SQL = SQL + MSqlStr(TipoMovimentoNome) + ", " + Chr(13)                                       'RefNom
                        SQL = SQL + MSqlStr("") + ", " + Chr(13)                                                      'RefCpf
                        SQL = SQL + MSqlStr("") + ", " + Chr(13)                                                      'RefAux
                        SQL = SQL + MSqlStr("") + ") "                                                                'RefTipo
                        AbreTabela.SqlSELECT (SQL)
                    End If
                    TblConsVinc.MoveNext
                Wend
                Set TblConsVinc = Nothing
            End If
            '********************************************************************************************************************
            If Opt(311).Value = True Or Opt(314).Value = True Then
                '****************************************************************************************************************
                SQL = " SELECT " + Chr(13)
                SQL = SQL + " CCusto," + Chr(13)
                SQL = SQL + " SUM(ValorFerias)+SUM(Valor1_3)+SUM(ValorProporcional) AS Valor" + Chr(13)
                SQL = SQL + " FROM (" + Chr(13)
                SQL = SQL + "       SELECT " + Chr(13)
                SQL = SQL + "       F.CCusto  AS CCusto," + Chr(13)
                SQL = SQL + "       SUM(NVL(B.ValorVencido,0))  AS ValorFerias," + Chr(13)
                SQL = SQL + "       SUM(NVL(B.Valor1_3,0))  AS Valor1_3," + Chr(13)
                SQL = SQL + "       SUM(NVL(B.ValorProporcional,0))  AS ValorProporcional" + Chr(13)
                SQL = SQL + "       FROM FpgProvFerias B,FpgBase F" + Chr(13)
                SQL = SQL + "       " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
                SQL = SQL + "       AND   F.MesAno = " + MSqlStr(MesAno) + Chr(13)
                SQL = SQL + "       AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
                SQL = SQL + "       AND   B.Chapa = F.Chapa " + Chr(13)
                SQL = SQL + "       AND   B.ValorVencido + B.ValorProporcional + B.Valor1_3 > 0" + Chr(13)
                SQL = SQL + "       GROUP BY F.CCusto" + Chr(13)
                SQL = SQL + "       UNION ALL" + Chr(13)
                SQL = SQL + "       SELECT " + Chr(13)
                SQL = SQL + "       F.CCusto  AS CCusto," + Chr(13)
                SQL = SQL + "      -SUM(NVL(B.ValorVencido,0))  AS ValorFerias," + Chr(13)
                SQL = SQL + "      -SUM(NVL(B.Valor1_3,0))  AS Valor1_3," + Chr(13)
                SQL = SQL + "      -SUM(NVL(B.ValorProporcional,0))  AS ValorProporcional" + Chr(13)
                SQL = SQL + "       FROM FpgProvFerias B,FpgBase F" + Chr(13)
                SQL = SQL + "       " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
                SQL = SQL + "       AND   F.MesAno = " + MSqlStr(MDataAnt(MesAno)) + Chr(13)
                SQL = SQL + "       AND   B.MesAno = " + MSqlStr(MDataAnt(MesAno)) + Chr(13)
                SQL = SQL + "       AND   B.Chapa = F.Chapa " + Chr(13)
                SQL = SQL + "       AND   B.ValorVencido + B.ValorProporcional + B.Valor1_3 > 0" + Chr(13)
                SQL = SQL + "       AND   (F.Chapa,F.CCusto) IN (" + Chr(13)
                SQL = SQL + "                                    SELECT F.Chapa,F.CCusto" + Chr(13)
                SQL = SQL + "                                    FROM FpgProvFerias B,FpgBase F" + Chr(13)
                SQL = SQL + "                                    " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
                SQL = SQL + "                                    AND   F.MesAno = " + MSqlStr(MesAno) + Chr(13)
                SQL = SQL + "                                    AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
                SQL = SQL + "                                    AND   B.Chapa = F.Chapa " + Chr(13)
                SQL = SQL + "                                    AND   B.ValorVencido + B.ValorProporcional + B.Valor1_3 > 0" + Chr(13)
                SQL = SQL + "                                   )"
                SQL = SQL + "       GROUP BY F.CCusto" + Chr(13)
                SQL = SQL + "      )" + Chr(13)
                SQL = SQL + " GROUP BY CCusto" + Chr(13)
            End If
            If Opt(312).Value = True Then
                SQL = " SELECT " + Chr(13)
                SQL = SQL + " CCusto," + Chr(13)
                SQL = SQL + " SUM(ValorFerias)+SUM(Valor1_3)+SUM(ValorProporcional) AS Valor" + Chr(13)
                SQL = SQL + " FROM (" + Chr(13)
                SQL = SQL + "       SELECT " + Chr(13)
                SQL = SQL + "       '000'||F.Empresa AS CCusto," + Chr(13)
                SQL = SQL + "       SUM(NVL(B.ValorVencido,0))  AS ValorFerias," + Chr(13)
                SQL = SQL + "       SUM(NVL(B.Valor1_3,0))  AS Valor1_3," + Chr(13)
                SQL = SQL + "       SUM(NVL(B.ValorProporcional,0))  AS ValorProporcional" + Chr(13)
                SQL = SQL + "       FROM FpgProvFerias B,FpgBase F" + Chr(13)
                SQL = SQL + "       " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
                SQL = SQL + "       AND   F.MesAno = " + MSqlStr(MesAno) + Chr(13)
                SQL = SQL + "       AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
                SQL = SQL + "       AND   B.Chapa = F.Chapa " + Chr(13)
                SQL = SQL + "       AND   B.ValorVencido + B.ValorProporcional + B.Valor1_3  > 0" + Chr(13)
                SQL = SQL + "       GROUP BY '000'||F.Empresa" + Chr(13)
                SQL = SQL + "       UNION ALL" + Chr(13)
                SQL = SQL + "       SELECT " + Chr(13)
                SQL = SQL + "       '000'||F.Empresa AS CCusto," + Chr(13)
                SQL = SQL + "      -SUM(NVL(B.ValorVencido,0))  AS ValorFerias," + Chr(13)
                SQL = SQL + "      -SUM(NVL(B.Valor1_3,0))  AS Valor1_3," + Chr(13)
                SQL = SQL + "      -SUM(NVL(B.ValorProporcional,0))  AS ValorProporcional" + Chr(13)
                SQL = SQL + "       FROM FpgProvFerias B,FpgBase F" + Chr(13)
                SQL = SQL + "       " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
                SQL = SQL + "       AND   F.MesAno = " + MSqlStr(MDataAnt(MesAno)) + Chr(13)
                SQL = SQL + "       AND   B.MesAno = " + MSqlStr(MDataAnt(MesAno)) + Chr(13)
                SQL = SQL + "       AND   B.Chapa = F.Chapa " + Chr(13)
                SQL = SQL + "       AND   B.ValorVencido + B.ValorProporcional + B.Valor1_3 > 0" + Chr(13)
                SQL = SQL + "       AND   (F.Chapa,F.CCusto) IN (" + Chr(13)
                SQL = SQL + "                                    SELECT F.Chapa,F.CCusto" + Chr(13)
                SQL = SQL + "                                    FROM FpgProvFerias B,FpgBase F" + Chr(13)
                SQL = SQL + "                                    " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
                SQL = SQL + "                                    AND   F.MesAno = " + MSqlStr(MesAno) + Chr(13)
                SQL = SQL + "                                    AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
                SQL = SQL + "                                    AND   B.Chapa = F.Chapa " + Chr(13)
                SQL = SQL + "                                    AND   B.ValorVencido + B.ValorProporcional + B.Valor1_3 > 0" + Chr(13)
                SQL = SQL + "                                   )"
                SQL = SQL + "       GROUP BY '000'||F.Empresa" + Chr(13)
                SQL = SQL + "      )" + Chr(13)
                SQL = SQL + " GROUP BY CCusto" + Chr(13)
            End If
            If Opt(313).Value = True Then
                SQL = " SELECT " + Chr(13)
                SQL = SQL + " '00000' AS CCusto," + Chr(13)
                SQL = SQL + MSqlNum(LcValor) + " AS Valor" + Chr(13)
                SQL = SQL + " FROM  DUAL"
            End If
            Set TblConsCCusto = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsCCusto.EOF) Then
                '****************************************************************************************************************
                Sequencia = 0
                Total = 0
                '****************************************************************************************************************
                TblConsCCusto.MoveFirst
                '****************************************************************************************************************
                While Not (TblConsCCusto.EOF)
                    '************************************************************************************************************
                    Sequencia = MFormat(Sequencia + 1, "#####")
                    '************************************************************************************************************
                    SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
                    SQL = SQL + "Registro" + ", " + Chr(13)
                    SQL = SQL + "Empresa" + ", " + Chr(13)
                    SQL = SQL + "Sequencia" + ", " + Chr(13)
                    SQL = SQL + "CCusto" + ", " + Chr(13)
                    SQL = SQL + "Valor" + ", " + Chr(13)
                    SQL = SQL + "DC" + ") " + Chr(13)
                    SQL = SQL + "VALUES ( " + Chr(13)
                    SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
                    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
                    SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
                    SQL = SQL + MSqlStr(TblConsCCusto("CCusto")) + ", " + Chr(13)           'CCusto
                    If TblConsCCusto("Valor") > 0 Then
                        SQL = SQL + MSqlNum(TblConsCCusto("Valor")) + ", " + Chr(13)        'Valor
                        SQL = SQL + MSqlStr("D") + ") " + Chr(13)                           'DC
                    Else
                        SQL = SQL + MSqlNum(Abs(TblConsCCusto("Valor"))) + ", " + Chr(13)   'Valor
                        SQL = SQL + MSqlStr("C") + ") " + Chr(13)                           'DC
                    End If
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                    Total = Total + MVal(TblConsCCusto("Valor"))
                    CCustoEmpresa = TblConsCCusto("CCusto")
                    '************************************************************************************************************
                    TblConsCCusto.MoveNext
                Wend
            End If
            Set TblConsCCusto = Nothing
            '********************************************************************************************************************
            Sequencia = MFormat(Sequencia + 1, "#####")
            '********************************************************************************************************************
            SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
            SQL = SQL + "Registro" + ", " + Chr(13)
            SQL = SQL + "Empresa" + ", " + Chr(13)
            SQL = SQL + "Sequencia" + ", " + Chr(13)
            SQL = SQL + "CCusto" + ", " + Chr(13)
            SQL = SQL + "Valor" + ", " + Chr(13)
            SQL = SQL + "DC" + ") " + Chr(13)
            SQL = SQL + "VALUES ( " + Chr(13)
            SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
            SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
            If Opt(312).Value = True Then
                SQL = SQL + MSqlStr(CCustoEmpresa) + ", " + Chr(13)                 'CCusto
            Else
                SQL = SQL + MSqlStr("00000") + ", " + Chr(13)                       'CCusto
            End If
            If Total > 0 Then
                SQL = SQL + MSqlNum(Abs(Total)) + ", " + Chr(13)                    'Valor
                SQL = SQL + MSqlStr("C") + ") " + Chr(13)                           'DC
            Else
                SQL = SQL + MSqlNum(Abs(Total)) + ", " + Chr(13)                    'Valor
                SQL = SQL + MSqlStr("D") + ") " + Chr(13)                           'DC
            End If
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
        End If
    End If
    '****************************************************************************************************************************
    'P02    INSS DA PROVISÃO DE FÉRIAS
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " SUM(InssTotal)  AS Valor" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "       SELECT " + Chr(13)
    SQL = SQL + "       SUM(B.InssTotal)  AS InssTotal" + Chr(13)
    SQL = SQL + "       FROM FpgProvFerias B,FpgBase F" + Chr(13)
    SQL = SQL + "       " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
    SQL = SQL + "       AND   F.MesAno = " + MSqlStr(MesAno) + Chr(13)
    SQL = SQL + "       AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
    SQL = SQL + "       AND   B.Chapa = F.Chapa " + Chr(13)
    SQL = SQL + "       AND   B.InssTotal  > 0" + Chr(13)
    SQL = SQL + "       GROUP BY F.Empresa" + Chr(13)
    SQL = SQL + "       UNION ALL" + Chr(13)
    SQL = SQL + "       SELECT " + Chr(13)
    SQL = SQL + "      -SUM(B.InssTotal)  AS InssTotal" + Chr(13)
    SQL = SQL + "       FROM FpgProvFerias B,FpgBase F" + Chr(13)
    SQL = SQL + "       " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
    SQL = SQL + "       AND   F.MesAno = " + MSqlStr(MDataAnt(MesAno)) + Chr(13)
    SQL = SQL + "       AND   B.MesAno = " + MSqlStr(MDataAnt(MesAno)) + Chr(13)
    SQL = SQL + "       AND   B.Chapa = F.Chapa " + Chr(13)
    SQL = SQL + "       AND   B.InssTotal  > 0" + Chr(13)
    SQL = SQL + "       AND   (F.Chapa,F.CCusto) IN (" + Chr(13)
    SQL = SQL + "                                    SELECT F.Chapa,F.CCusto" + Chr(13)
    SQL = SQL + "                                    FROM FpgProvFerias B,FpgBase F" + Chr(13)
    SQL = SQL + "                                    " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
    SQL = SQL + "                                    AND   F.MesAno = " + MSqlStr(MesAno) + Chr(13)
    SQL = SQL + "                                    AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
    SQL = SQL + "                                    AND   B.Chapa = F.Chapa " + Chr(13)
    SQL = SQL + "                                    AND   B.InssTotal  > 0" + Chr(13)
    SQL = SQL + "                                   )"
    SQL = SQL + "      )" + Chr(13)
    Set TblConsFolha = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    SQL = " SELECT E.Descricao AS Nome,T.Debite AS Debite,T.Credite AS Credite,T.TipoMovimento AS TipoMovimento" + Chr(13)
    SQL = SQL + " FROM  FpgCadEvento E,ContFolha T" + Chr(13)
    SQL = SQL + " WHERE E.Codigo = T.Evento" + Chr(13)
    SQL = SQL + " AND   T.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   T.Evento  = " + MSqlStr("P02") + Chr(13)
    Set TblConsTipo = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    Termometro.Value = Termometro.Value + 1: DoEvents
    '****************************************************************************************************************************
    If Not (TblConsTipo.EOF) Then
        LcDebite = TblConsTipo("Debite")
        LcCredite = TblConsTipo("Credite")
        TipoMovimento = TblConsTipo("TipoMovimento")
        TipoMovimentoNome = Left(TblConsTipo("Nome"), 30)
        LcValor = Abs(MVal(TblConsFolha("Valor")))
        Historico = TblConsTipo("Nome") + " CONFORME RESUMO DA FOLHA DE PAGAMENTO DO MES "
        Set TblConsTipo = Nothing
        '************************************************************************************************************************
        Lote = Left(TxtLote, 3) + TipoMovimento
        '************************************************************************************************************************
        FezLancamento = False
        GoSub Lancamento
        '************************************************************************************************************************
        If FezLancamento = True Then
            '********************************************************************************************************************
            SQL = " SELECT " + Chr(13)
            SQL = SQL + " Empresa," + Chr(13)
            SQL = SQL + " SUM(InssTotal) AS Valor" + Chr(13)
            SQL = SQL + " FROM (" + Chr(13)
            SQL = SQL + "       SELECT " + Chr(13)
            SQL = SQL + "       F.Empresa AS Empresa," + Chr(13)
            SQL = SQL + "       SUM(InssTotal) AS InssTotal" + Chr(13)
            SQL = SQL + "       FROM FpgProvFerias B,FpgBase F" + Chr(13)
            SQL = SQL + "       " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
            SQL = SQL + "       AND   F.MesAno = " + MSqlStr(MesAno) + Chr(13)
            SQL = SQL + "       AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
            SQL = SQL + "       AND   B.Chapa = F.Chapa " + Chr(13)
            SQL = SQL + "       AND   B.InssTotal > 0" + Chr(13)
            SQL = SQL + "       GROUP BY F.Empresa" + Chr(13)
            SQL = SQL + "       UNION ALL" + Chr(13)
            SQL = SQL + "       SELECT " + Chr(13)
            SQL = SQL + "       F.Empresa AS Empresa," + Chr(13)
            SQL = SQL + "      -SUM(InssTotal) AS InssTotal" + Chr(13)
            SQL = SQL + "       FROM FpgProvFerias B,FpgBase F" + Chr(13)
            SQL = SQL + "       " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
            SQL = SQL + "       AND   F.MesAno = " + MSqlStr(MDataAnt(MesAno)) + Chr(13)
            SQL = SQL + "       AND   B.MesAno = " + MSqlStr(MDataAnt(MesAno)) + Chr(13)
            SQL = SQL + "       AND   B.Chapa = F.Chapa " + Chr(13)
            SQL = SQL + "       AND   B.InssTotal > 0" + Chr(13)
            SQL = SQL + "       AND   (F.Chapa,F.CCusto) IN (" + Chr(13)
            SQL = SQL + "                                    SELECT F.Chapa,F.CCusto" + Chr(13)
            SQL = SQL + "                                    FROM FpgProvFerias B,FpgBase F" + Chr(13)
            SQL = SQL + "                                    " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
            SQL = SQL + "                                    AND   F.MesAno = " + MSqlStr(MesAno) + Chr(13)
            SQL = SQL + "                                    AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
            SQL = SQL + "                                    AND   B.Chapa = F.Chapa " + Chr(13)
            SQL = SQL + "                                    AND   B.InssTotal  > 0" + Chr(13)
            SQL = SQL + "                                   )"
            SQL = SQL + "       GROUP BY F.Empresa" + Chr(13)
            SQL = SQL + "      )" + Chr(13)
            SQL = SQL + " GROUP BY Empresa" + Chr(13)
            Set TblConsVinc = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsVinc.EOF) Then
                '****************************************************************************************************************
                Sequencia = 0
                '****************************************************************************************************************
                TblConsVinc.MoveFirst
                While Not (TblConsVinc.EOF)
                    '************************************************************************************************************
                    Sequencia = MFormat(Sequencia + 1, "#####")
                    '************************************************************************************************************
                    SQL = "INSERT INTO ContLancamentoVinculo (" + Chr(13)
                    SQL = SQL + "Registro" + ", " + Chr(13)
                    SQL = SQL + "Empresa" + ", " + Chr(13)
                    SQL = SQL + "Sequencia" + ", " + Chr(13)
                    SQL = SQL + "Tipo" + ", " + Chr(13)
                    SQL = SQL + "RefReg" + ", " + Chr(13)
                    SQL = SQL + "Valor" + ", " + Chr(13)
                    SQL = SQL + "ValorDoc" + ", " + Chr(13)
                    SQL = SQL + "EmprReg" + ", " + Chr(13)
                    SQL = SQL + "Documento" + ", " + Chr(13)
                    SQL = SQL + "RefCod" + ", " + Chr(13)
                    SQL = SQL + "RefNom" + ", " + Chr(13)
                    SQL = SQL + "RefCpf" + ", " + Chr(13)
                    SQL = SQL + "RefAux" + ", " + Chr(13)
                    SQL = SQL + "RefTipo" + ") " + Chr(13)
                    SQL = SQL + "VALUES ( " + Chr(13)
                    SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                                             'Registro
                    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                                   'Empresa
                    SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                                               'Sequencia
                    SQL = SQL + MSqlStr("31") + ", " + Chr(13)                                                    'Tipo
                    SQL = SQL + MSqlStr("P02") + ", " + Chr(13)                                                   'RefReg
                    SQL = SQL + MSqlNum(TblConsVinc("Valor")) + ", " + Chr(13)                                    'Valor
                    SQL = SQL + MSqlNum(TblConsVinc("Valor")) + ", " + Chr(13)                                    'ValorDoc
                    SQL = SQL + MSqlStr(TblConsVinc("Empresa")) + ", " + Chr(13)                                  'EmprReg
                    SQL = SQL + MSqlStr(MesAno) + ", " + Chr(13)                                                  'Documento
                    SQL = SQL + MSqlStr("P02") + ", " + Chr(13)                                                   'RefCod
                    SQL = SQL + MSqlStr(TipoMovimentoNome) + ", " + Chr(13)                                       'RefNom
                    SQL = SQL + MSqlStr("") + ", " + Chr(13)                                                      'RefCpf
                    SQL = SQL + MSqlStr("") + ", " + Chr(13)                                                      'RefAux
                    SQL = SQL + MSqlStr("") + ") "                                                                'RefTipo
                    AbreTabela.SqlSELECT (SQL)
                    TblConsVinc.MoveNext
                Wend
                Set TblConsVinc = Nothing
            End If
            '********************************************************************************************************************
            If Opt(311).Value = True Or Opt(314).Value = True Then
                '****************************************************************************************************************
                SQL = " SELECT " + Chr(13)
                SQL = SQL + " CCusto," + Chr(13)
                SQL = SQL + " SUM(InssTotal) AS Valor" + Chr(13)
                SQL = SQL + " FROM (" + Chr(13)
                SQL = SQL + "       SELECT " + Chr(13)
                SQL = SQL + "       F.CCusto  AS CCusto," + Chr(13)
                SQL = SQL + "       SUM(InssTotal) AS InssTotal" + Chr(13)
                SQL = SQL + "       FROM FpgProvFerias B,FpgBase F" + Chr(13)
                SQL = SQL + "       " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
                SQL = SQL + "       AND   F.MesAno = " + MSqlStr(MesAno) + Chr(13)
                SQL = SQL + "       AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
                SQL = SQL + "       AND   B.Chapa = F.Chapa " + Chr(13)
                SQL = SQL + "       AND   B.InssTotal > 0" + Chr(13)
                SQL = SQL + "       GROUP BY F.CCusto" + Chr(13)
                SQL = SQL + "       UNION ALL" + Chr(13)
                SQL = SQL + "       SELECT " + Chr(13)
                SQL = SQL + "       F.CCusto  AS CCusto," + Chr(13)
                SQL = SQL + "      -SUM(InssTotal) AS InssTotal" + Chr(13)
                SQL = SQL + "       FROM FpgProvFerias B,FpgBase F" + Chr(13)
                SQL = SQL + "       " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
                SQL = SQL + "       AND   F.MesAno = " + MSqlStr(MDataAnt(MesAno)) + Chr(13)
                SQL = SQL + "       AND   B.MesAno = " + MSqlStr(MDataAnt(MesAno)) + Chr(13)
                SQL = SQL + "       AND   B.Chapa = F.Chapa " + Chr(13)
                SQL = SQL + "       AND   B.InssTotal > 0" + Chr(13)
                SQL = SQL + "       AND   (F.Chapa,F.CCusto) IN (" + Chr(13)
                SQL = SQL + "                                    SELECT F.Chapa,F.CCusto" + Chr(13)
                SQL = SQL + "                                    FROM FpgProvFerias B,FpgBase F" + Chr(13)
                SQL = SQL + "                                    " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
                SQL = SQL + "                                    AND   F.MesAno = " + MSqlStr(MesAno) + Chr(13)
                SQL = SQL + "                                    AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
                SQL = SQL + "                                    AND   B.Chapa = F.Chapa " + Chr(13)
                SQL = SQL + "                                    AND   B.InssTotal  > 0" + Chr(13)
                SQL = SQL + "                                   )"
                SQL = SQL + "       GROUP BY F.CCusto" + Chr(13)
                SQL = SQL + "      )" + Chr(13)
                SQL = SQL + " GROUP BY CCusto" + Chr(13)
            End If
            If Opt(312).Value = True Then
                SQL = " SELECT " + Chr(13)
                SQL = SQL + " CCusto," + Chr(13)
                SQL = SQL + " SUM(InssTotal) AS Valor" + Chr(13)
                SQL = SQL + " FROM (" + Chr(13)
                SQL = SQL + "       SELECT " + Chr(13)
                SQL = SQL + "       '000'||F.Empresa AS CCusto," + Chr(13)
                SQL = SQL + "       SUM(InssTotal) AS InssTotal" + Chr(13)
                SQL = SQL + "       FROM FpgProvFerias B,FpgBase F" + Chr(13)
                SQL = SQL + "       " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
                SQL = SQL + "       AND   F.MesAno = " + MSqlStr(MesAno) + Chr(13)
                SQL = SQL + "       AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
                SQL = SQL + "       AND   B.Chapa = F.Chapa " + Chr(13)
                SQL = SQL + "       AND   B.InssTotal > 0" + Chr(13)
                SQL = SQL + "       GROUP BY '000'||F.Empresa" + Chr(13)
                SQL = SQL + "       UNION ALL" + Chr(13)
                SQL = SQL + "       SELECT " + Chr(13)
                SQL = SQL + "       '000'||F.Empresa AS CCusto," + Chr(13)
                SQL = SQL + "      -SUM(InssTotal) AS InssTotal" + Chr(13)
                SQL = SQL + "       FROM FpgProvFerias B,FpgBase F" + Chr(13)
                SQL = SQL + "       " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
                SQL = SQL + "       AND   F.MesAno = " + MSqlStr(MDataAnt(MesAno)) + Chr(13)
                SQL = SQL + "       AND   B.MesAno = " + MSqlStr(MDataAnt(MesAno)) + Chr(13)
                SQL = SQL + "       AND   B.Chapa = F.Chapa " + Chr(13)
                SQL = SQL + "       AND   B.InssTotal > 0" + Chr(13)
                SQL = SQL + "       AND   (F.Chapa,F.CCusto) IN (" + Chr(13)
                SQL = SQL + "                                    SELECT F.Chapa,F.CCusto" + Chr(13)
                SQL = SQL + "                                    FROM FpgProvFerias B,FpgBase F" + Chr(13)
                SQL = SQL + "                                    " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
                SQL = SQL + "                                    AND   F.MesAno = " + MSqlStr(MesAno) + Chr(13)
                SQL = SQL + "                                    AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
                SQL = SQL + "                                    AND   B.Chapa = F.Chapa " + Chr(13)
                SQL = SQL + "                                    AND   B.InssTotal  > 0" + Chr(13)
                SQL = SQL + "                                   )"
                SQL = SQL + "       GROUP BY '000'||F.Empresa" + Chr(13)
                SQL = SQL + "      )" + Chr(13)
                SQL = SQL + " GROUP BY CCusto" + Chr(13)
            End If
            If Opt(313).Value = True Then
                SQL = " SELECT " + Chr(13)
                SQL = SQL + " '00000' AS CCusto," + Chr(13)
                SQL = SQL + MSqlNum(LcValor) + " AS Valor" + Chr(13)
                SQL = SQL + " FROM  DUAL"
            End If
            Set TblConsCCusto = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsCCusto.EOF) Then
                '****************************************************************************************************************
                Sequencia = 0
                Total = 0
                '****************************************************************************************************************
                TblConsCCusto.MoveFirst
                '****************************************************************************************************************
                While Not (TblConsCCusto.EOF)
                    '************************************************************************************************************
                    Sequencia = MFormat(Sequencia + 1, "#####")
                    '************************************************************************************************************
                    SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
                    SQL = SQL + "Registro" + ", " + Chr(13)
                    SQL = SQL + "Empresa" + ", " + Chr(13)
                    SQL = SQL + "Sequencia" + ", " + Chr(13)
                    SQL = SQL + "CCusto" + ", " + Chr(13)
                    SQL = SQL + "Valor" + ", " + Chr(13)
                    SQL = SQL + "DC" + ") " + Chr(13)
                    SQL = SQL + "VALUES ( " + Chr(13)
                    SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
                    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
                    SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
                    SQL = SQL + MSqlStr(TblConsCCusto("CCusto")) + ", " + Chr(13)           'CCusto
                    If TblConsCCusto("Valor") > 0 Then
                        SQL = SQL + MSqlNum(TblConsCCusto("Valor")) + ", " + Chr(13)        'Valor
                        SQL = SQL + MSqlStr("D") + ") " + Chr(13)                           'DC
                    Else
                        SQL = SQL + MSqlNum(Abs(TblConsCCusto("Valor"))) + ", " + Chr(13)   'Valor
                        SQL = SQL + MSqlStr("C") + ") " + Chr(13)                           'DC
                    End If
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                    Total = Total + MVal(TblConsCCusto("Valor"))
                    CCustoEmpresa = TblConsCCusto("CCusto")
                    '************************************************************************************************************
                    TblConsCCusto.MoveNext
                Wend
            End If
            Set TblConsCCusto = Nothing
            '********************************************************************************************************************
            Sequencia = MFormat(Sequencia + 1, "#####")
            '********************************************************************************************************************
            SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
            SQL = SQL + "Registro" + ", " + Chr(13)
            SQL = SQL + "Empresa" + ", " + Chr(13)
            SQL = SQL + "Sequencia" + ", " + Chr(13)
            SQL = SQL + "CCusto" + ", " + Chr(13)
            SQL = SQL + "Valor" + ", " + Chr(13)
            SQL = SQL + "DC" + ") " + Chr(13)
            SQL = SQL + "VALUES ( " + Chr(13)
            SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
            SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
            If Opt(312).Value = True Then
                SQL = SQL + MSqlStr(CCustoEmpresa) + ", " + Chr(13)                 'CCusto
            Else
                SQL = SQL + MSqlStr("00000") + ", " + Chr(13)                       'CCusto
            End If
            If Total > 0 Then
                SQL = SQL + MSqlNum(Abs(Total)) + ", " + Chr(13)                    'Valor
                SQL = SQL + MSqlStr("C") + ") " + Chr(13)                           'DC
            Else
                SQL = SQL + MSqlNum(Abs(Total)) + ", " + Chr(13)                    'Valor
                SQL = SQL + MSqlStr("D") + ") " + Chr(13)                           'DC
            End If
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
        End If
    End If
    '****************************************************************************************************************************
    'P03    FGTS DA PROVISÃO DE FÉRIAS
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " SUM(Fgts)  AS Valor" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "       SELECT " + Chr(13)
    SQL = SQL + "       SUM(B.Fgts)  AS Fgts" + Chr(13)
    SQL = SQL + "       FROM FpgProvFerias B,FpgBase F" + Chr(13)
    SQL = SQL + "       " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
    SQL = SQL + "       AND   F.MesAno = " + MSqlStr(MesAno) + Chr(13)
    SQL = SQL + "       AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
    SQL = SQL + "       AND   B.Chapa = F.Chapa " + Chr(13)
    SQL = SQL + "       AND   B.Fgts  > 0" + Chr(13)
    SQL = SQL + "       GROUP BY F.Empresa" + Chr(13)
    SQL = SQL + "       UNION ALL" + Chr(13)
    SQL = SQL + "       SELECT " + Chr(13)
    SQL = SQL + "      -SUM(B.Fgts)  AS Fgts" + Chr(13)
    SQL = SQL + "       FROM FpgProvFerias B,FpgBase F" + Chr(13)
    SQL = SQL + "       " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
    SQL = SQL + "       AND   F.MesAno = " + MSqlStr(MDataAnt(MesAno)) + Chr(13)
    SQL = SQL + "       AND   B.MesAno = " + MSqlStr(MDataAnt(MesAno)) + Chr(13)
    SQL = SQL + "       AND   B.Chapa = F.Chapa " + Chr(13)
    SQL = SQL + "       AND   B.Fgts  > 0" + Chr(13)
    SQL = SQL + "       AND   (F.Chapa,F.CCusto) IN (" + Chr(13)
    SQL = SQL + "                                    SELECT F.Chapa,F.CCusto" + Chr(13)
    SQL = SQL + "                                    FROM FpgProvFerias B,FpgBase F" + Chr(13)
    SQL = SQL + "                                    " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
    SQL = SQL + "                                    AND   F.MesAno = " + MSqlStr(MesAno) + Chr(13)
    SQL = SQL + "                                    AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
    SQL = SQL + "                                    AND   B.Chapa = F.Chapa " + Chr(13)
    SQL = SQL + "                                    AND   B.Fgts  > 0" + Chr(13)
    SQL = SQL + "                                   )"
    SQL = SQL + "      )" + Chr(13)
    Set TblConsFolha = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    SQL = " SELECT E.Descricao AS Nome,T.Debite AS Debite,T.Credite AS Credite,T.TipoMovimento AS TipoMovimento" + Chr(13)
    SQL = SQL + " FROM  FpgCadEvento E,ContFolha T" + Chr(13)
    SQL = SQL + " WHERE E.Codigo = T.Evento" + Chr(13)
    SQL = SQL + " AND   T.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   T.Evento  = " + MSqlStr("P03") + Chr(13)
    Set TblConsTipo = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    Termometro.Value = Termometro.Value + 1: DoEvents
    '****************************************************************************************************************************
    If Not (TblConsTipo.EOF) Then
        LcDebite = TblConsTipo("Debite")
        LcCredite = TblConsTipo("Credite")
        TipoMovimento = TblConsTipo("TipoMovimento")
        TipoMovimentoNome = Left(TblConsTipo("Nome"), 30)
        LcValor = Abs(MVal(TblConsFolha("Valor")))
        Historico = TblConsTipo("Nome") + " CONFORME RESUMO DA FOLHA DE PAGAMENTO DO MES "
        Set TblConsTipo = Nothing
        '************************************************************************************************************************
        Lote = Left(TxtLote, 3) + TipoMovimento
        '************************************************************************************************************************
        FezLancamento = False
        GoSub Lancamento
        '************************************************************************************************************************
        If FezLancamento = True Then
            '********************************************************************************************************************
            SQL = " SELECT " + Chr(13)
            SQL = SQL + " Empresa," + Chr(13)
            SQL = SQL + " SUM(ValorFgts) AS Valor" + Chr(13)
            SQL = SQL + " FROM (" + Chr(13)
            SQL = SQL + "       SELECT " + Chr(13)
            SQL = SQL + "       F.Empresa AS Empresa," + Chr(13)
            SQL = SQL + "       SUM(B.Fgts) AS ValorFgts" + Chr(13)
            SQL = SQL + "       FROM FpgProvFerias B,FpgBase F" + Chr(13)
            SQL = SQL + "       " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
            SQL = SQL + "       AND   F.MesAno = " + MSqlStr(MesAno) + Chr(13)
            SQL = SQL + "       AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
            SQL = SQL + "       AND   B.Chapa = F.Chapa " + Chr(13)
            SQL = SQL + "       AND   B.Fgts > 0" + Chr(13)
            SQL = SQL + "       GROUP BY F.Empresa" + Chr(13)
            SQL = SQL + "       UNION ALL" + Chr(13)
            SQL = SQL + "       SELECT " + Chr(13)
            SQL = SQL + "       F.Empresa AS Empresa," + Chr(13)
            SQL = SQL + "      -SUM(B.Fgts) AS ValorFgts" + Chr(13)
            SQL = SQL + "       FROM FpgProvFerias B,FpgBase F" + Chr(13)
            SQL = SQL + "       " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
            SQL = SQL + "       AND   F.MesAno = " + MSqlStr(MDataAnt(MesAno)) + Chr(13)
            SQL = SQL + "       AND   B.MesAno = " + MSqlStr(MDataAnt(MesAno)) + Chr(13)
            SQL = SQL + "       AND   B.Chapa = F.Chapa " + Chr(13)
            SQL = SQL + "       AND   B.Fgts > 0" + Chr(13)
            SQL = SQL + "       AND   (F.Chapa,F.CCusto) IN (" + Chr(13)
            SQL = SQL + "                                    SELECT F.Chapa,F.CCusto" + Chr(13)
            SQL = SQL + "                                    FROM FpgProvFerias B,FpgBase F" + Chr(13)
            SQL = SQL + "                                    " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
            SQL = SQL + "                                    AND   F.MesAno = " + MSqlStr(MesAno) + Chr(13)
            SQL = SQL + "                                    AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
            SQL = SQL + "                                    AND   B.Chapa = F.Chapa " + Chr(13)
            SQL = SQL + "                                    AND   B.Fgts  > 0" + Chr(13)
            SQL = SQL + "                                   )"
            SQL = SQL + "       GROUP BY F.Empresa" + Chr(13)
            SQL = SQL + "      )" + Chr(13)
            SQL = SQL + " GROUP BY Empresa" + Chr(13)
            Set TblConsVinc = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsVinc.EOF) Then
                '****************************************************************************************************************
                Sequencia = 0
                '****************************************************************************************************************
                TblConsVinc.MoveFirst
                While Not (TblConsVinc.EOF)
                    '************************************************************************************************************
                    Sequencia = MFormat(Sequencia + 1, "#####")
                    '************************************************************************************************************
                    SQL = "INSERT INTO ContLancamentoVinculo (" + Chr(13)
                    SQL = SQL + "Registro" + ", " + Chr(13)
                    SQL = SQL + "Empresa" + ", " + Chr(13)
                    SQL = SQL + "Sequencia" + ", " + Chr(13)
                    SQL = SQL + "Tipo" + ", " + Chr(13)
                    SQL = SQL + "RefReg" + ", " + Chr(13)
                    SQL = SQL + "Valor" + ", " + Chr(13)
                    SQL = SQL + "ValorDoc" + ", " + Chr(13)
                    SQL = SQL + "EmprReg" + ", " + Chr(13)
                    SQL = SQL + "Documento" + ", " + Chr(13)
                    SQL = SQL + "RefCod" + ", " + Chr(13)
                    SQL = SQL + "RefNom" + ", " + Chr(13)
                    SQL = SQL + "RefCpf" + ", " + Chr(13)
                    SQL = SQL + "RefAux" + ", " + Chr(13)
                    SQL = SQL + "RefTipo" + ") " + Chr(13)
                    SQL = SQL + "VALUES ( " + Chr(13)
                    SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                                             'Registro
                    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                                   'Empresa
                    SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                                               'Sequencia
                    SQL = SQL + MSqlStr("31") + ", " + Chr(13)                                                    'Tipo
                    SQL = SQL + MSqlStr("P03") + ", " + Chr(13)                                                   'RefReg
                    SQL = SQL + MSqlNum(TblConsVinc("Valor")) + ", " + Chr(13)                                    'Valor
                    SQL = SQL + MSqlNum(TblConsVinc("Valor")) + ", " + Chr(13)                                    'ValorDoc
                    SQL = SQL + MSqlStr(TblConsVinc("Empresa")) + ", " + Chr(13)                                  'EmprReg
                    SQL = SQL + MSqlStr(MesAno) + ", " + Chr(13)                                                  'Documento
                    SQL = SQL + MSqlStr("P03") + ", " + Chr(13)                                                   'RefCod
                    SQL = SQL + MSqlStr(TipoMovimentoNome) + ", " + Chr(13)                                       'RefNom
                    SQL = SQL + MSqlStr("") + ", " + Chr(13)                                                      'RefCpf
                    SQL = SQL + MSqlStr("") + ", "                                                                'RefAux
                    SQL = SQL + MSqlStr("") + ") "                                                                'RefTipo
                    AbreTabela.SqlSELECT (SQL)
                    TblConsVinc.MoveNext
                Wend
                Set TblConsVinc = Nothing
            End If
            '********************************************************************************************************************
            If Opt(311).Value = True Or Opt(314).Value = True Then
                '****************************************************************************************************************
                SQL = " SELECT " + Chr(13)
                SQL = SQL + " CCusto," + Chr(13)
                SQL = SQL + " SUM(ValorFgts) AS Valor" + Chr(13)
                SQL = SQL + " FROM (" + Chr(13)
                SQL = SQL + "       SELECT " + Chr(13)
                SQL = SQL + "       F.CCusto  AS CCusto," + Chr(13)
                SQL = SQL + "       SUM(B.Fgts) AS ValorFgts" + Chr(13)
                SQL = SQL + "       FROM FpgProvFerias B,FpgBase F" + Chr(13)
                SQL = SQL + "       " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
                SQL = SQL + "       AND   F.MesAno = " + MSqlStr(MesAno) + Chr(13)
                SQL = SQL + "       AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
                SQL = SQL + "       AND   B.Chapa = F.Chapa " + Chr(13)
                SQL = SQL + "       AND   B.Fgts > 0" + Chr(13)
                SQL = SQL + "       GROUP BY F.CCusto" + Chr(13)
                SQL = SQL + "       UNION ALL" + Chr(13)
                SQL = SQL + "       SELECT " + Chr(13)
                SQL = SQL + "       F.CCusto  AS CCusto," + Chr(13)
                SQL = SQL + "      -SUM(B.Fgts) AS ValorFgts" + Chr(13)
                SQL = SQL + "       FROM FpgProvFerias B,FpgBase F" + Chr(13)
                SQL = SQL + "       " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
                SQL = SQL + "       AND   F.MesAno = " + MSqlStr(MDataAnt(MesAno)) + Chr(13)
                SQL = SQL + "       AND   B.MesAno = " + MSqlStr(MDataAnt(MesAno)) + Chr(13)
                SQL = SQL + "       AND   B.Chapa = F.Chapa " + Chr(13)
                SQL = SQL + "       AND   B.Fgts > 0" + Chr(13)
                SQL = SQL + "       AND   (F.Chapa,F.CCusto) IN (" + Chr(13)
                SQL = SQL + "                                    SELECT F.Chapa,F.CCusto" + Chr(13)
                SQL = SQL + "                                    FROM FpgProvFerias B,FpgBase F" + Chr(13)
                SQL = SQL + "                                    " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
                SQL = SQL + "                                    AND   F.MesAno = " + MSqlStr(MesAno) + Chr(13)
                SQL = SQL + "                                    AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
                SQL = SQL + "                                    AND   B.Chapa = F.Chapa " + Chr(13)
                SQL = SQL + "                                    AND   B.Fgts  > 0" + Chr(13)
                SQL = SQL + "                                   )"
                SQL = SQL + "       GROUP BY F.CCusto" + Chr(13)
                SQL = SQL + "      )" + Chr(13)
                SQL = SQL + " GROUP BY CCusto" + Chr(13)
            End If
            If Opt(312).Value = True Then
                SQL = " SELECT " + Chr(13)
                SQL = SQL + " CCusto," + Chr(13)
                SQL = SQL + " SUM(ValorFgts) AS Valor" + Chr(13)
                SQL = SQL + " FROM (" + Chr(13)
                SQL = SQL + "       SELECT " + Chr(13)
                SQL = SQL + "       '000'||F.Empresa AS CCusto," + Chr(13)
                SQL = SQL + "       SUM(B.Fgts) AS ValorFgts" + Chr(13)
                SQL = SQL + "       FROM FpgProvFerias B,FpgBase F" + Chr(13)
                SQL = SQL + "       " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
                SQL = SQL + "       AND   F.MesAno = " + MSqlStr(MesAno) + Chr(13)
                SQL = SQL + "       AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
                SQL = SQL + "       AND   B.Chapa = F.Chapa " + Chr(13)
                SQL = SQL + "       AND   B.Fgts > 0" + Chr(13)
                SQL = SQL + "       GROUP BY '000'||F.Empresa" + Chr(13)
                SQL = SQL + "       UNION ALL" + Chr(13)
                SQL = SQL + "       SELECT " + Chr(13)
                SQL = SQL + "       '000'||F.Empresa AS CCusto," + Chr(13)
                SQL = SQL + "      -SUM(B.Fgts) AS ValorFgts" + Chr(13)
                SQL = SQL + "       FROM FpgProvFerias B,FpgBase F" + Chr(13)
                SQL = SQL + "       " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
                SQL = SQL + "       AND   F.MesAno = " + MSqlStr(MesAno) + Chr(13)
                SQL = SQL + "       AND   B.MesAno = " + MSqlStr(MDataAnt(MesAno)) + Chr(13)
                SQL = SQL + "       AND   B.Chapa = F.Chapa " + Chr(13)
                SQL = SQL + "       AND   B.Fgts > 0" + Chr(13)
                SQL = SQL + "       AND   (F.Chapa,F.CCusto) IN (" + Chr(13)
                SQL = SQL + "                                    SELECT F.Chapa,F.CCusto" + Chr(13)
                SQL = SQL + "                                    FROM FpgProvFerias B,FpgBase F" + Chr(13)
                SQL = SQL + "                                    " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
                SQL = SQL + "                                    AND   F.MesAno = " + MSqlStr(MesAno) + Chr(13)
                SQL = SQL + "                                    AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
                SQL = SQL + "                                    AND   B.Chapa = F.Chapa " + Chr(13)
                SQL = SQL + "                                    AND   B.Fgts  > 0" + Chr(13)
                SQL = SQL + "                                   )"
                SQL = SQL + "       GROUP BY '000'||F.Empresa" + Chr(13)
                SQL = SQL + "      )" + Chr(13)
                SQL = SQL + " GROUP BY CCusto" + Chr(13)
            End If
            If Opt(313).Value = True Then
                SQL = " SELECT " + Chr(13)
                SQL = SQL + " '00000' AS CCusto," + Chr(13)
                SQL = SQL + MSqlNum(LcValor) + " AS Valor" + Chr(13)
                SQL = SQL + " FROM  DUAL"
            End If
            Set TblConsCCusto = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsCCusto.EOF) Then
                '****************************************************************************************************************
                Sequencia = 0
                Total = 0
                '****************************************************************************************************************
                TblConsCCusto.MoveFirst
                '****************************************************************************************************************
                While Not (TblConsCCusto.EOF)
                    '************************************************************************************************************
                    Sequencia = MFormat(Sequencia + 1, "#####")
                    '************************************************************************************************************
                    SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
                    SQL = SQL + "Registro" + ", " + Chr(13)
                    SQL = SQL + "Empresa" + ", " + Chr(13)
                    SQL = SQL + "Sequencia" + ", " + Chr(13)
                    SQL = SQL + "CCusto" + ", " + Chr(13)
                    SQL = SQL + "Valor" + ", " + Chr(13)
                    SQL = SQL + "DC" + ") " + Chr(13)
                    SQL = SQL + "VALUES ( " + Chr(13)
                    SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
                    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
                    SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
                    SQL = SQL + MSqlStr(TblConsCCusto("CCusto")) + ", " + Chr(13)           'CCusto
                    If TblConsCCusto("Valor") > 0 Then
                        SQL = SQL + MSqlNum(TblConsCCusto("Valor")) + ", " + Chr(13)        'Valor
                        SQL = SQL + MSqlStr("D") + ") " + Chr(13)                           'DC
                    Else
                        SQL = SQL + MSqlNum(Abs(TblConsCCusto("Valor"))) + ", " + Chr(13)   'Valor
                        SQL = SQL + MSqlStr("C") + ") " + Chr(13)                           'DC
                    End If
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                    Total = Total + MVal(TblConsCCusto("Valor"))
                    CCustoEmpresa = TblConsCCusto("CCusto")
                    '************************************************************************************************************
                    TblConsCCusto.MoveNext
                Wend
            End If
            Set TblConsCCusto = Nothing
            '********************************************************************************************************************
            Sequencia = MFormat(Sequencia + 1, "#####")
            '********************************************************************************************************************
            SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
            SQL = SQL + "Registro" + ", " + Chr(13)
            SQL = SQL + "Empresa" + ", " + Chr(13)
            SQL = SQL + "Sequencia" + ", " + Chr(13)
            SQL = SQL + "CCusto" + ", " + Chr(13)
            SQL = SQL + "Valor" + ", " + Chr(13)
            SQL = SQL + "DC" + ") " + Chr(13)
            SQL = SQL + "VALUES ( " + Chr(13)
            SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
            SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
            If Opt(312).Value = True Then
                SQL = SQL + MSqlStr(CCustoEmpresa) + ", " + Chr(13)                 'CCusto
            Else
                SQL = SQL + MSqlStr("00000") + ", " + Chr(13)                       'CCusto
            End If
            If Total > 0 Then
                SQL = SQL + MSqlNum(Abs(Total)) + ", " + Chr(13)                    'Valor
                SQL = SQL + MSqlStr("C") + ") " + Chr(13)                           'DC
            Else
                SQL = SQL + MSqlNum(Abs(Total)) + ", " + Chr(13)                    'Valor
                SQL = SQL + MSqlStr("D") + ") " + Chr(13)                           'DC
            End If
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
        End If
    End If
    '****************************************************************************************************************************
    Set TblConsFolha = Nothing
    Arquivo.CommitTrans
    Termometro.Visible = False
    Screen.MousePointer = 0
    Close #1
    Close #2
    Exit Sub
Lancamento:
    If Abs(LcValor) < 0.01 Then Return
    If Val(LcDebite) = 0 Or Val(LcCredite) = 0 Then Return
    If LcValor < 0 Then
        SWAP cDebite, LcCredite
        LcValor = Abs(LcValor)
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '********************************************* LANCAMENTO *******************************************************************
    '****************************************************************************************************************************
    RegContabil = PFormat(RegContabil + 1, "{##########}")
    '****************************************************************************************************************************
    SQL = "INSERT INTO ContLancamento (" + Chr(13)
    SQL = SQL + "Empresa ," + Chr(13)
    SQL = SQL + "Registro ," + Chr(13)
    SQL = SQL + "TipoMovimento ," + Chr(13)
    SQL = SQL + "Data ," + Chr(13)
    SQL = SQL + "Lote ," + Chr(13)
    SQL = SQL + "Debite ," + Chr(13)
    SQL = SQL + "Credite ," + Chr(13)
    SQL = SQL + "HistoricoCodigo ," + Chr(13)
    SQL = SQL + "Historico ," + Chr(13)
    SQL = SQL + "Valor ," + Chr(13)
    SQL = SQL + "Efetivado ," + Chr(13)
    SQL = SQL + "Vinculado ," + Chr(13)
    SQL = SQL + "Rateio)" + Chr(13)
    SQL = SQL + "VALUES (" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlStr(RegContabil) + " ," + Chr(13)
    SQL = SQL + AspTip + TipoMovimento + AspTip + " ," + Chr(13)
    SQL = SQL + MSqlDat(DataLcto) + " ," + Chr(13)
    SQL = SQL + MSqlStr(Lote) + " ," + Chr(13)
    SQL = SQL + AspTip + LcDebite + AspTip + " ," + Chr(13)
    SQL = SQL + AspTip + LcCredite + AspTip + " ," + Chr(13)
    SQL = SQL + MSqlStr("0000") + " ," + Chr(13)
    SQL = SQL + AspTip + Historico + HisEmpresa + AspTip + " , " + Chr(13)
    SQL = SQL + AspTip + MStr(Int(LcValor * 100 + 0.5) / 100) + AspTip + " ," + Chr(13)
    SQL = SQL + " NULL" + " ," + Chr(13)
    SQL = SQL + MSqlStr("3") + " ," + Chr(13)
    SQL = SQL + " NULL" + " )"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    FezLancamento = True
    '****************************************************************************************************************************
    Return
End Sub
Private Sub Folha13Sal()
    'P11    PROVISÃO DO 13.SALÁRIO
    'P12    INSS DA PROVISÃO DO 13.SALÁRIO
    'P13    FGTS DA PROVISÃO DO 13.SALÁRIO
    '****************************************************************************************************************************
    Sistema = "FOLHA"
    '****************************************************************************************************************************
    MesAno = Format(TblWorkEmp("Data"), "MMYY")
    DataLcto = MDataUlt(MesAno)
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    'P11    PROVISÃO DE 13.SALÁRIO
    '****************************************************************************************************************************
    SQL = " SELECT SUM(Valor) AS Valor" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "       SELECT " + Chr(13)
    SQL = SQL + "       SUM(B.Valor) AS Valor" + Chr(13)
    SQL = SQL + "       FROM FpgProv13Sal B,FpgBase F" + Chr(13)
    SQL = SQL + "       " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
    SQL = SQL + "       AND   F.MesAno = " + MSqlStr(MesAno) + Chr(13)
    SQL = SQL + "       AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
    SQL = SQL + "       AND   B.Chapa = F.Chapa " + Chr(13)
    SQL = SQL + "       AND   B.Valor  > 0" + Chr(13)
    SQL = SQL + "       UNION ALL" + Chr(13)
    SQL = SQL + "       SELECT " + Chr(13)
    SQL = SQL + "      -SUM(B.Valor) AS Valor" + Chr(13)
    SQL = SQL + "       FROM FpgProv13Sal B,FpgBase F" + Chr(13)
    SQL = SQL + "       " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
    SQL = SQL + "       AND   F.MesAno = " + MSqlStr(MesAno) + Chr(13)
    SQL = SQL + "       AND   B.MesAno = " + MSqlStr(MDataAnt(MesAno)) + Chr(13)
    SQL = SQL + "       AND   B.Chapa = F.Chapa " + Chr(13)
    SQL = SQL + "       AND   B.Valor  > 0" + Chr(13)
    SQL = SQL + "       AND   (F.Chapa,F.CCusto) IN (" + Chr(13)
    SQL = SQL + "                                    SELECT F.Chapa,F.CCusto" + Chr(13)
    SQL = SQL + "                                    FROM FpgProv13Sal B,FpgBase F" + Chr(13)
    SQL = SQL + "                                    " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
    SQL = SQL + "                                    AND   F.MesAno = " + MSqlStr(MesAno) + Chr(13)
    SQL = SQL + "                                    AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
    SQL = SQL + "                                    AND   B.Chapa = F.Chapa " + Chr(13)
    SQL = SQL + "                                    AND   B.Valor  > 0" + Chr(13)
    SQL = SQL + "                                   )"
    SQL = SQL + "      )" + Chr(13)
    Set TblConsFolha = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    SQL = " SELECT E.Descricao AS Nome,T.Debite AS Debite,T.Credite AS Credite,T.TipoMovimento AS TipoMovimento" + Chr(13)
    SQL = SQL + " FROM  FpgCadEvento E,ContFolha T" + Chr(13)
    SQL = SQL + " WHERE E.Codigo = T.Evento" + Chr(13)
    SQL = SQL + " AND   T.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   T.Evento  = " + MSqlStr("P11") + Chr(13)
    Set TblConsTipo = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    Termometro.Value = Termometro.Value + 1: DoEvents: DoEvents
    '****************************************************************************************************************************
    If Not (TblConsTipo.EOF) Then
        LcDebite = TblConsTipo("Debite")
        LcCredite = TblConsTipo("Credite")
        TipoMovimento = TblConsTipo("TipoMovimento")
        TipoMovimentoNome = Left(TblConsTipo("Nome"), 30)
        LcValor = Abs(MVal(TblConsFolha("Valor")))
        Historico = TblConsTipo("Nome") + " CONFORME RESUMO DA FOLHA DE PAGAMENTO DO MES "
        Set TblConsTipo = Nothing
        '************************************************************************************************************************
        Lote = Left(TxtLote, 3) + TipoMovimento
        '************************************************************************************************************************
        FezLancamento = False
        GoSub Lancamento
        '************************************************************************************************************************
        If FezLancamento = True Then
            '********************************************************************************************************************
            SQL = " SELECT Empresa,SUM(Valor) AS Valor" + Chr(13)
            SQL = SQL + " FROM (" + Chr(13)
            SQL = SQL + "       SELECT " + Chr(13)
            SQL = SQL + "       F.Empresa AS Empresa," + Chr(13)
            SQL = SQL + "       SUM(B.Valor) AS Valor" + Chr(13)
            SQL = SQL + "       FROM FpgProv13Sal B,FpgBase F" + Chr(13)
            SQL = SQL + "       " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
            SQL = SQL + "       AND   F.MesAno = " + MSqlStr(MesAno) + Chr(13)
            SQL = SQL + "       AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
            SQL = SQL + "       AND   B.Chapa = F.Chapa " + Chr(13)
            SQL = SQL + "       AND   B.Valor  > 0" + Chr(13)
            SQL = SQL + "       GROUP BY F.Empresa" + Chr(13)
            SQL = SQL + "       UNION ALL" + Chr(13)
            SQL = SQL + "       SELECT " + Chr(13)
            SQL = SQL + "       F.Empresa AS Empresa," + Chr(13)
            SQL = SQL + "      -SUM(B.Valor) AS Valor" + Chr(13)
            SQL = SQL + "       FROM FpgProv13Sal B,FpgBase F" + Chr(13)
            SQL = SQL + "       " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
            SQL = SQL + "       AND   F.MesAno = " + MSqlStr(MesAno) + Chr(13)
            SQL = SQL + "       AND   B.MesAno = " + MSqlStr(MDataAnt(MesAno)) + Chr(13)
            SQL = SQL + "       AND   B.Chapa = F.Chapa " + Chr(13)
            SQL = SQL + "       AND   B.Valor  > 0" + Chr(13)
            SQL = SQL + "       AND   (F.Chapa,F.CCusto) IN (" + Chr(13)
            SQL = SQL + "                                    SELECT F.Chapa,F.CCusto" + Chr(13)
            SQL = SQL + "                                    FROM FpgProv13Sal B,FpgBase F" + Chr(13)
            SQL = SQL + "                                    " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
            SQL = SQL + "                                    AND   F.MesAno = " + MSqlStr(MesAno) + Chr(13)
            SQL = SQL + "                                    AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
            SQL = SQL + "                                    AND   B.Chapa = F.Chapa " + Chr(13)
            SQL = SQL + "                                    AND   B.Valor  > 0" + Chr(13)
            SQL = SQL + "                                   )"
            SQL = SQL + "       GROUP BY F.Empresa" + Chr(13)
            SQL = SQL + "       )" + Chr(13)
            SQL = SQL + " GROUP BY Empresa" + Chr(13)
            Set TblConsVinc = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsVinc.EOF) Then
                '****************************************************************************************************************
                Sequencia = 0
                '****************************************************************************************************************
                TblConsVinc.MoveFirst
                While Not (TblConsVinc.EOF)
                    '************************************************************************************************************
                    Sequencia = MFormat(Sequencia + 1, "#####")
                    '************************************************************************************************************
                    SQL = "INSERT INTO ContLancamentoVinculo (" + Chr(13)
                    SQL = SQL + "Registro" + ", " + Chr(13)
                    SQL = SQL + "Empresa" + ", " + Chr(13)
                    SQL = SQL + "Sequencia" + ", " + Chr(13)
                    SQL = SQL + "Tipo" + ", " + Chr(13)
                    SQL = SQL + "RefReg" + ", " + Chr(13)
                    SQL = SQL + "Valor" + ", " + Chr(13)
                    SQL = SQL + "ValorDoc" + ", " + Chr(13)
                    SQL = SQL + "EmprReg" + ", " + Chr(13)
                    SQL = SQL + "Documento" + ", " + Chr(13)
                    SQL = SQL + "RefCod" + ", " + Chr(13)
                    SQL = SQL + "RefNom" + ", " + Chr(13)
                    SQL = SQL + "RefCpf" + ", " + Chr(13)
                    SQL = SQL + "RefAux" + ", " + Chr(13)
                    SQL = SQL + "RefTipo" + ") " + Chr(13)
                    SQL = SQL + "VALUES ( " + Chr(13)
                    SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                                             'Registro
                    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                                   'Empresa
                    SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                                               'Sequencia
                    SQL = SQL + MSqlStr("32") + ", " + Chr(13)                                                    'Tipo
                    SQL = SQL + MSqlStr("P11") + ", " + Chr(13)                                                   'RefReg
                    SQL = SQL + MSqlNum(TblConsVinc("Valor")) + ", " + Chr(13)                                    'Valor
                    SQL = SQL + MSqlNum(TblConsVinc("Valor")) + ", " + Chr(13)                                    'ValorDoc
                    SQL = SQL + MSqlStr(TblConsVinc("Empresa")) + ", " + Chr(13)                                  'EmprReg
                    SQL = SQL + MSqlStr(MesAno) + ", " + Chr(13)                                                  'Documento
                    SQL = SQL + MSqlStr("P11") + ", " + Chr(13)                                                   'RefCod
                    SQL = SQL + MSqlStr(TipoMovimentoNome) + ", " + Chr(13)                                       'RefNom
                    SQL = SQL + MSqlStr("") + ", " + Chr(13)                                                      'RefCpf
                    SQL = SQL + MSqlStr("") + ", " + Chr(13)                                                      'RefAux
                    SQL = SQL + MSqlStr("") + ") "                                                                'RefTipo
                    AbreTabela.SqlSELECT (SQL)
                    TblConsVinc.MoveNext
                Wend
                Set TblConsVinc = Nothing
            End If
            '********************************************************************************************************************
            If Opt(311).Value = True Then
                '****************************************************************************************************************
                SQL = " SELECT CCusto,SUM(Valor) AS Valor" + Chr(13)
                SQL = SQL + " FROM (" + Chr(13)
                SQL = SQL + "       SELECT " + Chr(13)
                SQL = SQL + "       F.CCusto AS CCusto," + Chr(13)
                SQL = SQL + "       SUM(B.Valor) AS Valor" + Chr(13)
                SQL = SQL + "       FROM FpgProv13Sal B,FpgBase F" + Chr(13)
                SQL = SQL + "       " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
                SQL = SQL + "       AND   F.MesAno = " + MSqlStr(MesAno) + Chr(13)
                SQL = SQL + "       AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
                SQL = SQL + "       AND   B.Chapa = F.Chapa " + Chr(13)
                SQL = SQL + "       AND   B.Valor  > 0" + Chr(13)
                SQL = SQL + "       GROUP BY F.CCusto" + Chr(13)
                SQL = SQL + "       UNION ALL" + Chr(13)
                SQL = SQL + "       SELECT " + Chr(13)
                SQL = SQL + "       F.CCusto AS CCusto," + Chr(13)
                SQL = SQL + "      -SUM(B.Valor) AS Valor" + Chr(13)
                SQL = SQL + "       FROM FpgProv13Sal B,FpgBase F" + Chr(13)
                SQL = SQL + "       " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
                SQL = SQL + "       AND   F.MesAno = " + MSqlStr(MesAno) + Chr(13)
                SQL = SQL + "       AND   B.MesAno = " + MSqlStr(MDataAnt(MesAno)) + Chr(13)
                SQL = SQL + "       AND   B.Chapa = F.Chapa " + Chr(13)
                SQL = SQL + "       AND   B.Valor  > 0" + Chr(13)
                SQL = SQL + "       AND   (F.Chapa,F.CCusto) IN (" + Chr(13)
                SQL = SQL + "                                    SELECT F.Chapa,F.CCusto" + Chr(13)
                SQL = SQL + "                                    FROM FpgProv13Sal B,FpgBase F" + Chr(13)
                SQL = SQL + "                                    " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
                SQL = SQL + "                                    AND   F.MesAno = " + MSqlStr(MesAno) + Chr(13)
                SQL = SQL + "                                    AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
                SQL = SQL + "                                    AND   B.Chapa = F.Chapa " + Chr(13)
                SQL = SQL + "                                    AND   B.Valor  > 0" + Chr(13)
                SQL = SQL + "                                   )"
                SQL = SQL + "       GROUP BY F.CCusto" + Chr(13)
                SQL = SQL + "      )" + Chr(13)
                SQL = SQL + " GROUP BY CCusto" + Chr(13)
            End If
            Set TblConsCCusto = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsCCusto.EOF) Then
                '****************************************************************************************************************
                Sequencia = 0
                Total = 0
                '****************************************************************************************************************
                TblConsCCusto.MoveFirst
                '****************************************************************************************************************
                While Not (TblConsCCusto.EOF)
                    '************************************************************************************************************
                    CCusto = "00000"  ' somente ccusto 00000 -  TblConsCCusto("CCusto")
                    Sequencia = MFormat(Sequencia + 1, "#####")
                    '************************************************************************************************************
                    SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
                    SQL = SQL + "Registro" + ", " + Chr(13)
                    SQL = SQL + "Empresa" + ", " + Chr(13)
                    SQL = SQL + "Sequencia" + ", " + Chr(13)
                    SQL = SQL + "CCusto" + ", " + Chr(13)
                    SQL = SQL + "Valor" + ", " + Chr(13)
                    SQL = SQL + "DC" + ") " + Chr(13)
                    SQL = SQL + "VALUES ( " + Chr(13)
                    SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
                    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
                    SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
                    SQL = SQL + MSqlStr(CCusto) + ", " + Chr(13)                            'CCusto
                    If TblConsCCusto("Valor") > 0 Then
                        SQL = SQL + MSqlNum(TblConsCCusto("Valor")) + ", " + Chr(13)        'Valor
                        SQL = SQL + MSqlStr("D") + ") " + Chr(13)                           'DC
                    Else
                        SQL = SQL + MSqlNum(Abs(TblConsCCusto("Valor"))) + ", " + Chr(13)   'Valor
                        SQL = SQL + MSqlStr("C") + ") " + Chr(13)                           'DC
                    End If
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                    Total = Total + MVal(TblConsCCusto("Valor"))
                    CCustoEmpresa = TblConsCCusto("CCusto")
                    '************************************************************************************************************
                    TblConsCCusto.MoveNext
                Wend
            End If
            Set TblConsCCusto = Nothing
            '********************************************************************************************************************
            Sequencia = MFormat(Sequencia + 1, "#####")
            '********************************************************************************************************************
            SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
            SQL = SQL + "Registro" + ", " + Chr(13)
            SQL = SQL + "Empresa" + ", " + Chr(13)
            SQL = SQL + "Sequencia" + ", " + Chr(13)
            SQL = SQL + "CCusto" + ", " + Chr(13)
            SQL = SQL + "Valor" + ", " + Chr(13)
            SQL = SQL + "DC" + ") " + Chr(13)
            SQL = SQL + "VALUES ( " + Chr(13)
            SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
            SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
            SQL = SQL + MSqlStr("00000") + ", " + Chr(13)                           'CCusto
            If Total > 0 Then
                SQL = SQL + MSqlNum(Abs(Total)) + ", " + Chr(13)                    'Valor
                SQL = SQL + MSqlStr("C") + ") " + Chr(13)                           'DC
            Else
                SQL = SQL + MSqlNum(Abs(Total)) + ", " + Chr(13)                    'Valor
                SQL = SQL + MSqlStr("D") + ") " + Chr(13)                           'DC
            End If
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
        End If
    End If
    '****************************************************************************************************************************
    'P12    INSS DA PROVISÃO DE 13.SALÁRIO
    '****************************************************************************************************************************
    SQL = " SELECT SUM(Valor) AS Valor " + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "       SELECT " + Chr(13)
    SQL = SQL + "       SUM(B.InssTotal) AS Valor" + Chr(13)
    SQL = SQL + "       FROM FpgProv13Sal B,FpgBase F" + Chr(13)
    SQL = SQL + "       " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
    SQL = SQL + "       AND   F.MesAno = " + MSqlStr(MesAno) + Chr(13)
    SQL = SQL + "       AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
    SQL = SQL + "       AND   B.Chapa = F.Chapa " + Chr(13)
    SQL = SQL + "       AND   B.InssTotal  > 0" + Chr(13)
    SQL = SQL + "       UNION ALL" + Chr(13)
    SQL = SQL + "       SELECT " + Chr(13)
    SQL = SQL + "      -SUM(B.InssTotal) AS Valor" + Chr(13)
    SQL = SQL + "       FROM FpgProv13Sal B,FpgBase F" + Chr(13)
    SQL = SQL + "       " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
    SQL = SQL + "       AND   F.MesAno = " + MSqlStr(MDataAnt(MesAno)) + Chr(13)
    SQL = SQL + "       AND   B.MesAno = " + MSqlStr(MDataAnt(MesAno)) + Chr(13)
    SQL = SQL + "       AND   B.Chapa = F.Chapa " + Chr(13)
    SQL = SQL + "       AND   B.InssTotal  > 0" + Chr(13)
    SQL = SQL + "       AND   (F.Chapa,F.CCusto) IN (" + Chr(13)
    SQL = SQL + "                                    SELECT F.Chapa,F.CCusto" + Chr(13)
    SQL = SQL + "                                    FROM FpgProv13Sal B,FpgBase F" + Chr(13)
    SQL = SQL + "                                    " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
    SQL = SQL + "                                    AND   F.MesAno = " + MSqlStr(MesAno) + Chr(13)
    SQL = SQL + "                                    AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
    SQL = SQL + "                                    AND   B.Chapa = F.Chapa " + Chr(13)
    SQL = SQL + "                                    AND   B.InssTotal  > 0" + Chr(13)
    SQL = SQL + "                                    )"
    SQL = SQL + "      )" + Chr(13)
    Set TblConsFolha = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    SQL = " SELECT E.Descricao AS Nome,T.Debite AS Debite,T.Credite AS Credite,T.TipoMovimento AS TipoMovimento" + Chr(13)
    SQL = SQL + " FROM  FpgCadEvento E,ContFolha T" + Chr(13)
    SQL = SQL + " WHERE E.Codigo = T.Evento" + Chr(13)
    SQL = SQL + " AND   T.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   T.Evento  = " + MSqlStr("P12") + Chr(13)
    Set TblConsTipo = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    Termometro.Value = Termometro.Value + 1: DoEvents: DoEvents
    '****************************************************************************************************************************
    If Not (TblConsTipo.EOF) Then
        LcDebite = TblConsTipo("Debite")
        LcCredite = TblConsTipo("Credite")
        TipoMovimento = TblConsTipo("TipoMovimento")
        TipoMovimentoNome = Left(TblConsTipo("Nome"), 30)
        LcValor = Abs(MVal(TblConsFolha("Valor")))
        Historico = TblConsTipo("Nome") + " CONFORME RESUMO DA FOLHA DE PAGAMENTO DO MES "
        Set TblConsTipo = Nothing
        '************************************************************************************************************************
        Lote = Left(TxtLote, 3) + TipoMovimento
        '************************************************************************************************************************
        FezLancamento = False
        GoSub Lancamento
        '************************************************************************************************************************
        If FezLancamento = True Then
            '********************************************************************************************************************
            SQL = " SELECT Empresa, SUM(Valor) AS Valor " + Chr(13)
            SQL = SQL + " FROM (" + Chr(13)
            SQL = SQL + "       SELECT " + Chr(13)
            SQL = SQL + "       F.Empresa AS Empresa," + Chr(13)
            SQL = SQL + "       SUM(B.InssTotal) AS Valor" + Chr(13)
            SQL = SQL + "       FROM FpgProv13Sal B,FpgBase F" + Chr(13)
            SQL = SQL + "       " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
            SQL = SQL + "       AND   F.MesAno = " + MSqlStr(MesAno) + Chr(13)
            SQL = SQL + "       AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
            SQL = SQL + "       AND   B.Chapa = F.Chapa " + Chr(13)
            SQL = SQL + "       AND   B.InssTotal  > 0" + Chr(13)
            SQL = SQL + "       GROUP BY F.Empresa" + Chr(13)
            SQL = SQL + "       UNION ALL" + Chr(13)
            SQL = SQL + "       SELECT " + Chr(13)
            SQL = SQL + "       F.Empresa AS Empresa," + Chr(13)
            SQL = SQL + "      -SUM(B.InssTotal) AS Valor" + Chr(13)
            SQL = SQL + "       FROM FpgProv13Sal B,FpgBase F" + Chr(13)
            SQL = SQL + "       " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
            SQL = SQL + "       AND   F.MesAno = " + MSqlStr(MDataAnt(MesAno)) + Chr(13)
            SQL = SQL + "       AND   B.MesAno = " + MSqlStr(MDataAnt(MesAno)) + Chr(13)
            SQL = SQL + "       AND   B.Chapa = F.Chapa " + Chr(13)
            SQL = SQL + "       AND   B.InssTotal  > 0" + Chr(13)
            SQL = SQL + "       AND   (F.Chapa,F.CCusto) IN (" + Chr(13)
            SQL = SQL + "                                    SELECT F.Chapa,F.CCusto" + Chr(13)
            SQL = SQL + "                                    FROM FpgProv13Sal B,FpgBase F" + Chr(13)
            SQL = SQL + "                                    " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
            SQL = SQL + "                                    AND   F.MesAno = " + MSqlStr(MesAno) + Chr(13)
            SQL = SQL + "                                    AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
            SQL = SQL + "                                    AND   B.Chapa = F.Chapa " + Chr(13)
            SQL = SQL + "                                    AND   B.InssTotal  > 0" + Chr(13)
            SQL = SQL + "                                    )"
            SQL = SQL + "       GROUP BY F.Empresa" + Chr(13)
            SQL = SQL + "      )" + Chr(13)
            SQL = SQL + " GROUP BY Empresa"
            Set TblConsVinc = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsVinc.EOF) Then
                '****************************************************************************************************************
                Sequencia = 0
                '****************************************************************************************************************
                TblConsVinc.MoveFirst
                While Not (TblConsVinc.EOF)
                    '************************************************************************************************************
                    Sequencia = MFormat(Sequencia + 1, "#####")
                    '************************************************************************************************************
                    SQL = "INSERT INTO ContLancamentoVinculo (" + Chr(13)
                    SQL = SQL + "Registro" + ", " + Chr(13)
                    SQL = SQL + "Empresa" + ", " + Chr(13)
                    SQL = SQL + "Sequencia" + ", " + Chr(13)
                    SQL = SQL + "Tipo" + ", " + Chr(13)
                    SQL = SQL + "RefReg" + ", " + Chr(13)
                    SQL = SQL + "Valor" + ", " + Chr(13)
                    SQL = SQL + "ValorDoc" + ", " + Chr(13)
                    SQL = SQL + "EmprReg" + ", " + Chr(13)
                    SQL = SQL + "Documento" + ", " + Chr(13)
                    SQL = SQL + "RefCod" + ", " + Chr(13)
                    SQL = SQL + "RefNom" + ", " + Chr(13)
                    SQL = SQL + "RefCpf" + ", " + Chr(13)
                    SQL = SQL + "RefAux" + ", " + Chr(13)
                    SQL = SQL + "RefTipo" + ") " + Chr(13)
                    SQL = SQL + "VALUES ( " + Chr(13)
                    SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                                             'Registro
                    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                                   'Empresa
                    SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                                               'Sequencia
                    SQL = SQL + MSqlStr("32") + ", " + Chr(13)                                                    'Tipo
                    SQL = SQL + MSqlStr("P12") + ", " + Chr(13)                                                   'RefReg
                    SQL = SQL + MSqlNum(TblConsVinc("Valor")) + ", " + Chr(13)                                    'Valor
                    SQL = SQL + MSqlNum(TblConsVinc("Valor")) + ", " + Chr(13)                                    'ValorDoc
                    SQL = SQL + MSqlStr(TblConsVinc("Empresa")) + ", " + Chr(13)                                  'EmprReg
                    SQL = SQL + MSqlStr(MesAno) + ", " + Chr(13)                                                  'Documento
                    SQL = SQL + MSqlStr("P12") + ", " + Chr(13)                                                   'RefCod
                    SQL = SQL + MSqlStr(TipoMovimentoNome) + ", " + Chr(13)                                       'RefNom
                    SQL = SQL + MSqlStr("") + ", " + Chr(13)                                                      'RefCpf
                    SQL = SQL + MSqlStr("") + ", " + Chr(13)                                                      'RefAux
                    SQL = SQL + MSqlStr("") + ") "                                                                'RefTipo
                    AbreTabela.SqlSELECT (SQL)
                    TblConsVinc.MoveNext
                Wend
                Set TblConsVinc = Nothing
            End If
            '********************************************************************************************************************
            If Opt(311).Value = True Then
                '****************************************************************************************************************
                SQL = " SELECT " + Chr(13)
                SQL = SQL + " CCusto," + Chr(13)
                SQL = SQL + " SUM(InssTotal) AS Valor " + Chr(13)
                SQL = SQL + " FROM (" + Chr(13)
                SQL = SQL + "       SELECT " + Chr(13)
                SQL = SQL + "       F.CCusto  AS CCusto," + Chr(13)
                SQL = SQL + "       SUM(B.InssTotal) AS InssTotal" + Chr(13)
                SQL = SQL + "       FROM FpgProv13Sal B,FpgBase F" + Chr(13)
                SQL = SQL + "       " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
                SQL = SQL + "       AND   F.MesAno = " + MSqlStr(MesAno) + Chr(13)
                SQL = SQL + "       AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
                SQL = SQL + "       AND   B.Chapa = F.Chapa " + Chr(13)
                SQL = SQL + "       AND   B.InssTotal > 0" + Chr(13)
                SQL = SQL + "       GROUP BY F.CCusto" + Chr(13)
                SQL = SQL + "       UNION ALL" + Chr(13)
                SQL = SQL + "       SELECT " + Chr(13)
                SQL = SQL + "       F.CCusto  AS CCusto," + Chr(13)
                SQL = SQL + "      -SUM(B.InssTotal) AS InssTotal" + Chr(13)
                SQL = SQL + "       FROM FpgProv13Sal B,FpgBase F" + Chr(13)
                SQL = SQL + "       " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
                SQL = SQL + "       AND   F.MesAno = " + MSqlStr(MDataAnt(MesAno)) + Chr(13)
                SQL = SQL + "       AND   B.MesAno = " + MSqlStr(MDataAnt(MesAno)) + Chr(13)
                SQL = SQL + "       AND   B.Chapa = F.Chapa " + Chr(13)
                SQL = SQL + "       AND   B.InssTotal > 0" + Chr(13)
                SQL = SQL + "       AND   (F.Chapa,F.CCusto) IN (" + Chr(13)
                SQL = SQL + "                                    SELECT F.Chapa,F.CCusto" + Chr(13)
                SQL = SQL + "                                    FROM FpgProv13Sal B,FpgBase F" + Chr(13)
                SQL = SQL + "                                    " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
                SQL = SQL + "                                    AND   F.MesAno = " + MSqlStr(MesAno) + Chr(13)
                SQL = SQL + "                                    AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
                SQL = SQL + "                                    AND   B.Chapa = F.Chapa " + Chr(13)
                SQL = SQL + "                                    AND   B.InssTotal  > 0" + Chr(13)
                SQL = SQL + "                                    )"
                SQL = SQL + "       GROUP BY F.CCusto" + Chr(13)
                SQL = SQL + "      )" + Chr(13)
                SQL = SQL + " GROUP BY CCusto" + Chr(13)
            End If
            Set TblConsCCusto = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsCCusto.EOF) Then
                '****************************************************************************************************************
                Sequencia = 0
                Total = 0
                '****************************************************************************************************************
                TblConsCCusto.MoveFirst
                '****************************************************************************************************************
                While Not (TblConsCCusto.EOF)
                    '************************************************************************************************************
                    CCusto = "00000"  ' somente ccusto 00000 -  TblConsCCusto("CCusto")
                    Sequencia = MFormat(Sequencia + 1, "#####")
                    '************************************************************************************************************
                    SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
                    SQL = SQL + "Registro" + ", " + Chr(13)
                    SQL = SQL + "Empresa" + ", " + Chr(13)
                    SQL = SQL + "Sequencia" + ", " + Chr(13)
                    SQL = SQL + "CCusto" + ", " + Chr(13)
                    SQL = SQL + "Valor" + ", " + Chr(13)
                    SQL = SQL + "DC" + ") " + Chr(13)
                    SQL = SQL + "VALUES ( " + Chr(13)
                    SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
                    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
                    SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
                    SQL = SQL + MSqlStr(CCusto) + ", " + Chr(13)                            'CCusto
                    If TblConsCCusto("Valor") > 0 Then
                        SQL = SQL + MSqlNum(TblConsCCusto("Valor")) + ", " + Chr(13)        'Valor
                        SQL = SQL + MSqlStr("D") + ") " + Chr(13)                           'DC
                    Else
                        SQL = SQL + MSqlNum(Abs(TblConsCCusto("Valor"))) + ", " + Chr(13)   'Valor
                        SQL = SQL + MSqlStr("C") + ") " + Chr(13)                           'DC
                    End If
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                    Total = Total + MVal(TblConsCCusto("Valor"))
                    CCustoEmpresa = TblConsCCusto("CCusto")
                    '************************************************************************************************************
                    TblConsCCusto.MoveNext
                Wend
            End If
            Set TblConsCCusto = Nothing
            '********************************************************************************************************************
            Sequencia = MFormat(Sequencia + 1, "#####")
            '********************************************************************************************************************
            SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
            SQL = SQL + "Registro" + ", " + Chr(13)
            SQL = SQL + "Empresa" + ", " + Chr(13)
            SQL = SQL + "Sequencia" + ", " + Chr(13)
            SQL = SQL + "CCusto" + ", " + Chr(13)
            SQL = SQL + "Valor" + ", " + Chr(13)
            SQL = SQL + "DC" + ") " + Chr(13)
            SQL = SQL + "VALUES ( " + Chr(13)
            SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
            SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
            SQL = SQL + MSqlStr("00000") + ", " + Chr(13)                           'CCusto
            If Total > 0 Then
                SQL = SQL + MSqlNum(Abs(Total)) + ", " + Chr(13)                    'Valor
                SQL = SQL + MSqlStr("C") + ") " + Chr(13)                           'DC
            Else
                SQL = SQL + MSqlNum(Abs(Total)) + ", " + Chr(13)                    'Valor
                SQL = SQL + MSqlStr("D") + ") " + Chr(13)                           'DC
            End If
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
        End If
    End If
    '****************************************************************************************************************************
    'P13    FGTS DA PROVISÃO DE 13.SALÁRIO
    '****************************************************************************************************************************
    SQL = " SELECT SUM(Valor) AS Valor " + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "       SELECT " + Chr(13)
    SQL = SQL + "       SUM(B.Fgts) AS Valor" + Chr(13)
    SQL = SQL + "       FROM FpgProv13Sal B,FpgBase F" + Chr(13)
    SQL = SQL + "       " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
    SQL = SQL + "       AND   F.MesAno = " + MSqlStr(MesAno) + Chr(13)
    SQL = SQL + "       AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
    SQL = SQL + "       AND   B.Chapa = F.Chapa " + Chr(13)
    SQL = SQL + "       AND   B.Fgts  > 0" + Chr(13)
    SQL = SQL + "       UNION ALL" + Chr(13)
    SQL = SQL + "       SELECT " + Chr(13)
    SQL = SQL + "      -SUM(B.Fgts) AS Valor" + Chr(13)
    SQL = SQL + "       FROM FpgProv13Sal B,FpgBase F" + Chr(13)
    SQL = SQL + "       " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
    SQL = SQL + "       AND   F.MesAno = " + MSqlStr(MDataAnt(MesAno)) + Chr(13)
    SQL = SQL + "       AND   B.MesAno = " + MSqlStr(MDataAnt(MesAno)) + Chr(13)
    SQL = SQL + "       AND   B.Chapa = F.Chapa " + Chr(13)
    SQL = SQL + "       AND   B.Fgts  > 0" + Chr(13)
    SQL = SQL + "       AND   (F.Chapa,F.CCusto) IN (" + Chr(13)
    SQL = SQL + "                                    SELECT F.Chapa,F.CCusto" + Chr(13)
    SQL = SQL + "                                    FROM FpgProv13Sal B,FpgBase F" + Chr(13)
    SQL = SQL + "                                    " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
    SQL = SQL + "                                    AND   F.MesAno = " + MSqlStr(MesAno) + Chr(13)
    SQL = SQL + "                                    AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
    SQL = SQL + "                                    AND   B.Chapa = F.Chapa " + Chr(13)
    SQL = SQL + "                                    AND   B.Fgts  > 0" + Chr(13)
    SQL = SQL + "                                    )"
    SQL = SQL + "      )"
    Set TblConsFolha = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    SQL = " SELECT E.Descricao AS Nome,T.Debite AS Debite,T.Credite AS Credite,T.TipoMovimento AS TipoMovimento" + Chr(13)
    SQL = SQL + " FROM  FpgCadEvento E,ContFolha T" + Chr(13)
    SQL = SQL + " WHERE E.Codigo = T.Evento" + Chr(13)
    SQL = SQL + " AND   T.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   T.Evento  = " + MSqlStr("P13") + Chr(13)
    Set TblConsTipo = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    Termometro.Value = Termometro.Value + 1: DoEvents: DoEvents
    '****************************************************************************************************************************
    If Not (TblConsTipo.EOF) Then
        LcDebite = TblConsTipo("Debite")
        LcCredite = TblConsTipo("Credite")
        TipoMovimento = TblConsTipo("TipoMovimento")
        TipoMovimentoNome = Left(TblConsTipo("Nome"), 30)
        LcValor = Abs(MVal(TblConsFolha("Valor")))
        Historico = TblConsTipo("Nome") + " CONFORME RESUMO DA FOLHA DE PAGAMENTO DO MES "
        Set TblConsTipo = Nothing
        '************************************************************************************************************************
        Lote = Left(TxtLote, 3) + TipoMovimento
        '************************************************************************************************************************
        FezLancamento = False
        GoSub Lancamento
        '************************************************************************************************************************
        If FezLancamento = True Then
            '********************************************************************************************************************
            SQL = " SELECT " + Chr(13)
            SQL = SQL + " Empresa," + Chr(13)
            SQL = SQL + " SUM(ValorFgts) AS Valor " + Chr(13)
            SQL = SQL + " FROM (" + Chr(13)
            SQL = SQL + "       SELECT " + Chr(13)
            SQL = SQL + "       F.Empresa AS Empresa," + Chr(13)
            SQL = SQL + "       SUM(B.Fgts) AS ValorFgts" + Chr(13)
            SQL = SQL + "       FROM FpgProv13Sal B,FpgBase F" + Chr(13)
            SQL = SQL + "       " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
            SQL = SQL + "       AND   F.MesAno = " + MSqlStr(MesAno) + Chr(13)
            SQL = SQL + "       AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
            SQL = SQL + "       AND   B.Chapa = F.Chapa " + Chr(13)
            SQL = SQL + "       AND   B.Fgts  > 0" + Chr(13)
            SQL = SQL + "       GROUP BY F.Empresa" + Chr(13)
            SQL = SQL + "       UNION ALL" + Chr(13)
            SQL = SQL + "       SELECT " + Chr(13)
            SQL = SQL + "       F.Empresa AS Empresa," + Chr(13)
            SQL = SQL + "      -SUM(B.Fgts) AS ValorFgts" + Chr(13)
            SQL = SQL + "       FROM FpgProv13Sal B,FpgBase F" + Chr(13)
            SQL = SQL + "       " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
            SQL = SQL + "       AND   F.MesAno = " + MSqlStr(MDataAnt(MesAno)) + Chr(13)
            SQL = SQL + "       AND   B.MesAno = " + MSqlStr(MDataAnt(MesAno)) + Chr(13)
            SQL = SQL + "       AND   B.Chapa = F.Chapa " + Chr(13)
            SQL = SQL + "       AND   B.Fgts  > 0" + Chr(13)
            SQL = SQL + "       AND   (F.Chapa,F.CCusto) IN (" + Chr(13)
            SQL = SQL + "                                    SELECT F.Chapa,F.CCusto" + Chr(13)
            SQL = SQL + "                                    FROM FpgProv13Sal B,FpgBase F" + Chr(13)
            SQL = SQL + "                                    " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
            SQL = SQL + "                                    AND   F.MesAno = " + MSqlStr(MesAno) + Chr(13)
            SQL = SQL + "                                    AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
            SQL = SQL + "                                    AND   B.Chapa = F.Chapa " + Chr(13)
            SQL = SQL + "                                    AND   B.Fgts  > 0" + Chr(13)
            SQL = SQL + "                                    )"
            SQL = SQL + "       GROUP BY F.Empresa" + Chr(13)
            SQL = SQL + "      )" + Chr(13)
            SQL = SQL + " GROUP BY Empresa" + Chr(13)
            Set TblConsVinc = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsVinc.EOF) Then
                '****************************************************************************************************************
                Sequencia = 0
                '****************************************************************************************************************
                TblConsVinc.MoveFirst
                While Not (TblConsVinc.EOF)
                    '************************************************************************************************************
                    Sequencia = MFormat(Sequencia + 1, "#####")
                    '************************************************************************************************************
                    SQL = "INSERT INTO ContLancamentoVinculo (" + Chr(13)
                    SQL = SQL + "Registro" + ", " + Chr(13)
                    SQL = SQL + "Empresa" + ", " + Chr(13)
                    SQL = SQL + "Sequencia" + ", " + Chr(13)
                    SQL = SQL + "Tipo" + ", " + Chr(13)
                    SQL = SQL + "RefReg" + ", " + Chr(13)
                    SQL = SQL + "Valor" + ", " + Chr(13)
                    SQL = SQL + "ValorDoc" + ", " + Chr(13)
                    SQL = SQL + "EmprReg" + ", " + Chr(13)
                    SQL = SQL + "Documento" + ", " + Chr(13)
                    SQL = SQL + "RefCod" + ", " + Chr(13)
                    SQL = SQL + "RefNom" + ", " + Chr(13)
                    SQL = SQL + "RefCpf" + ", " + Chr(13)
                    SQL = SQL + "RefAux" + ", " + Chr(13)
                    SQL = SQL + "RefTipo" + ") " + Chr(13)
                    SQL = SQL + "VALUES ( " + Chr(13)
                    SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                                             'Registro
                    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                                   'Empresa
                    SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                                               'Sequencia
                    SQL = SQL + MSqlStr("32") + ", " + Chr(13)                                                    'Tipo
                    SQL = SQL + MSqlStr("P13") + ", " + Chr(13)                                                   'RefReg
                    SQL = SQL + MSqlNum(TblConsVinc("Valor")) + ", " + Chr(13)                                    'Valor
                    SQL = SQL + MSqlNum(TblConsVinc("Valor")) + ", " + Chr(13)                                    'ValorDoc
                    SQL = SQL + MSqlStr(TblConsVinc("Empresa")) + ", " + Chr(13)                                  'EmprReg
                    SQL = SQL + MSqlStr(MesAno) + ", " + Chr(13)                                                  'Documento
                    SQL = SQL + MSqlStr("P13") + ", " + Chr(13)                                                   'RefCod
                    SQL = SQL + MSqlStr(TipoMovimentoNome) + ", " + Chr(13)                                       'RefNom
                    SQL = SQL + MSqlStr("") + ", " + Chr(13)                                                      'RefCpf
                    SQL = SQL + MSqlStr("") + ", "                                                                'RefAux
                    SQL = SQL + MSqlStr("") + ") "                                                                'RefTipo
                    AbreTabela.SqlSELECT (SQL)
                    TblConsVinc.MoveNext
                Wend
                Set TblConsVinc = Nothing
            End If
            '********************************************************************************************************************
            If Opt(311).Value = True Then
                '****************************************************************************************************************
                SQL = " SELECT " + Chr(13)
                SQL = SQL + " CCusto," + Chr(13)
                SQL = SQL + " SUM(ValorFgts) AS Valor " + Chr(13)
                SQL = SQL + " FROM (" + Chr(13)
                SQL = SQL + "       SELECT " + Chr(13)
                SQL = SQL + "       F.CCusto  AS CCusto," + Chr(13)
                SQL = SQL + "       SUM(B.Fgts) AS ValorFgts" + Chr(13)
                SQL = SQL + "       FROM FpgProv13Sal B,FpgBase F" + Chr(13)
                SQL = SQL + "       " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
                SQL = SQL + "       AND   F.MesAno = " + MSqlStr(MesAno) + Chr(13)
                SQL = SQL + "       AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
                SQL = SQL + "       AND   B.Chapa = F.Chapa " + Chr(13)
                SQL = SQL + "       AND   B.Fgts  > 0" + Chr(13)
                SQL = SQL + "       GROUP BY F.CCusto" + Chr(13)
                SQL = SQL + "       UNION ALL" + Chr(13)
                SQL = SQL + "       SELECT " + Chr(13)
                SQL = SQL + "       F.CCusto  AS CCusto," + Chr(13)
                SQL = SQL + "      -SUM(B.Fgts) AS ValorFgts" + Chr(13)
                SQL = SQL + "       FROM FpgProv13Sal B,FpgBase F" + Chr(13)
                SQL = SQL + "       " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
                SQL = SQL + "       AND   F.MesAno = " + MSqlStr(MDataAnt(MesAno)) + Chr(13)
                SQL = SQL + "       AND   B.MesAno = " + MSqlStr(MDataAnt(MesAno)) + Chr(13)
                SQL = SQL + "       AND   B.Chapa = F.Chapa " + Chr(13)
                SQL = SQL + "       AND   B.Fgts  > 0" + Chr(13)
                SQL = SQL + "       AND   (F.Chapa,F.CCusto) IN (" + Chr(13)
                SQL = SQL + "                                    SELECT F.Chapa,F.CCusto" + Chr(13)
                SQL = SQL + "                                    FROM FpgProv13Sal B,FpgBase F" + Chr(13)
                SQL = SQL + "                                    " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "F.Empresa") + Chr(13)
                SQL = SQL + "                                    AND   F.MesAno = " + MSqlStr(MesAno) + Chr(13)
                SQL = SQL + "                                    AND   B.MesAno = " + MSqlStr(MesAno) + Chr(13)
                SQL = SQL + "                                    AND   B.Chapa = F.Chapa " + Chr(13)
                SQL = SQL + "                                    AND   B.Fgts  > 0" + Chr(13)
                SQL = SQL + "                                    )"
                SQL = SQL + "       GROUP BY F.CCusto" + Chr(13)
                SQL = SQL + "      )" + Chr(13)
                SQL = SQL + " GROUP BY CCusto" + Chr(13)
            End If
            Set TblConsCCusto = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsCCusto.EOF) Then
                '****************************************************************************************************************
                Sequencia = 0
                Total = 0
                '****************************************************************************************************************
                TblConsCCusto.MoveFirst
                '****************************************************************************************************************
                While Not (TblConsCCusto.EOF)
                    '************************************************************************************************************
                    CCusto = "00000"  ' somente ccusto 00000 -  TblConsCCusto("CCusto")
                    Sequencia = MFormat(Sequencia + 1, "#####")
                    '************************************************************************************************************
                    SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
                    SQL = SQL + "Registro" + ", " + Chr(13)
                    SQL = SQL + "Empresa" + ", " + Chr(13)
                    SQL = SQL + "Sequencia" + ", " + Chr(13)
                    SQL = SQL + "CCusto" + ", " + Chr(13)
                    SQL = SQL + "Valor" + ", " + Chr(13)
                    SQL = SQL + "DC" + ") " + Chr(13)
                    SQL = SQL + "VALUES ( " + Chr(13)
                    SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
                    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
                    SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
                    SQL = SQL + MSqlStr(CCusto) + ", " + Chr(13)                            'CCusto
                    If TblConsCCusto("Valor") > 0 Then
                        SQL = SQL + MSqlNum(TblConsCCusto("Valor")) + ", " + Chr(13)        'Valor
                        SQL = SQL + MSqlStr("D") + ") " + Chr(13)                           'DC
                    Else
                        SQL = SQL + MSqlNum(Abs(TblConsCCusto("Valor"))) + ", " + Chr(13)   'Valor
                        SQL = SQL + MSqlStr("C") + ") " + Chr(13)                           'DC
                    End If
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                    Total = Total + MVal(TblConsCCusto("Valor"))
                    CCustoEmpresa = TblConsCCusto("CCusto")
                    '************************************************************************************************************
                    TblConsCCusto.MoveNext
                Wend
            End If
            Set TblConsCCusto = Nothing
            '********************************************************************************************************************
            Sequencia = MFormat(Sequencia + 1, "#####")
            '********************************************************************************************************************
            SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
            SQL = SQL + "Registro" + ", " + Chr(13)
            SQL = SQL + "Empresa" + ", " + Chr(13)
            SQL = SQL + "Sequencia" + ", " + Chr(13)
            SQL = SQL + "CCusto" + ", " + Chr(13)
            SQL = SQL + "Valor" + ", " + Chr(13)
            SQL = SQL + "DC" + ") " + Chr(13)
            SQL = SQL + "VALUES ( " + Chr(13)
            SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
            SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
            SQL = SQL + MSqlStr("00000") + ", " + Chr(13)                           'CCusto
            If Total > 0 Then
                SQL = SQL + MSqlNum(Abs(Total)) + ", " + Chr(13)                    'Valor
                SQL = SQL + MSqlStr("C") + ") " + Chr(13)                           'DC
            Else
                SQL = SQL + MSqlNum(Abs(Total)) + ", " + Chr(13)                    'Valor
                SQL = SQL + MSqlStr("D") + ") " + Chr(13)                           'DC
            End If
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
        End If
    End If
    '****************************************************************************************************************************
    Set TblConsFolha = Nothing
    Termometro.Visible = False
    Screen.MousePointer = 0
    Close #1
    Close #2
    Exit Sub
Lancamento:
    If Abs(LcValor) < 0.01 Then Return
    If Val(LcDebite) = 0 Or Val(LcCredite) = 0 Then Return
    If LcValor < 0 Then
        SWAP cDebite, LcCredite
        LcValor = Abs(LcValor)
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '********************************************* LANCAMENTO *******************************************************************
    '****************************************************************************************************************************
    RegContabil = PFormat(RegContabil + 1, "{##########}")
    '****************************************************************************************************************************
    SQL = "INSERT INTO ContLancamento (" + Chr(13)
    SQL = SQL + "Empresa ," + Chr(13)
    SQL = SQL + "Registro ," + Chr(13)
    SQL = SQL + "TipoMovimento ," + Chr(13)
    SQL = SQL + "Data ," + Chr(13)
    SQL = SQL + "Lote ," + Chr(13)
    SQL = SQL + "Debite ," + Chr(13)
    SQL = SQL + "Credite ," + Chr(13)
    SQL = SQL + "HistoricoCodigo ," + Chr(13)
    SQL = SQL + "Historico ," + Chr(13)
    SQL = SQL + "Valor ," + Chr(13)
    SQL = SQL + "Efetivado ," + Chr(13)
    SQL = SQL + "Vinculado ," + Chr(13)
    SQL = SQL + "Rateio)" + Chr(13)
    SQL = SQL + "VALUES (" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlStr(RegContabil) + " ," + Chr(13)
    SQL = SQL + AspTip + TipoMovimento + AspTip + " ," + Chr(13)
    SQL = SQL + MSqlDat(DataLcto) + " ," + Chr(13)
    SQL = SQL + MSqlStr(Lote) + " ," + Chr(13)
    SQL = SQL + AspTip + LcDebite + AspTip + " ," + Chr(13)
    SQL = SQL + AspTip + LcCredite + AspTip + " ," + Chr(13)
    SQL = SQL + MSqlStr("0000") + " ," + Chr(13)
    SQL = SQL + AspTip + Historico + HisEmpresa + AspTip + " , " + Chr(13)
    SQL = SQL + AspTip + MStr(Int(LcValor * 100 + 0.5) / 100) + AspTip + " ," + Chr(13)
    SQL = SQL + " NULL" + " ," + Chr(13)
    SQL = SQL + MSqlStr("3") + " ," + Chr(13)
    SQL = SQL + " NULL" + " )"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    FezLancamento = True
    '****************************************************************************************************************************
    Return
End Sub

Private Sub Almoxarifado()
    '****************************************************************************************************************************
    Dim OkkLancamento As Boolean
    Dim Valor  As Double
    '****************************************************************************************************************************
    Sistema = "ALMOXARIFADO"
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "SELECT COUNT(*) FROM EstGems " + Chr(13)
    SQL = SQL + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "Empresa") + Chr(13)
    SQL = SQL + " AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + " AND   TipoGems IN ('3','4')" + Chr(13)
    SQL = SQL + " AND   ValorContabil > " + MSqlNum(0) + Chr(13)
    SQL = SQL + " AND   NVL(RegContabil,'0000000000') = '0000000000'" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If TblCons(0) <> 0 Then
        Termometro.Visible = True
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = TblCons(0)
    Else
        Me.Hide
        Screen.MousePointer = 0
        MsgBox "Não existe Lançamentos para serem efetivados", vbExclamation, "Atenção ..."
        Exit Sub
    End If
    '****************************************************************************************************************************
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Arquivo.BeginTrans
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + Usuariooracle + ".RateioTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "CREATE TABLE " + Usuariooracle + ".RateioTmp" + Chr(13)
    SQL = SQL + " (" + Chr(13)
    SQL = SQL + "  TipoMovimento      VARCHAR2(3)," + Chr(13)
    SQL = SQL + "  Valor              NUMBER(16,2)" + Chr(13)
    SQL = SQL + " )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    RegContabil = TblWorkEmp("Empresa") + Mid(PFormat(MVal(PSqlMaxReg("ContLancamento", , True)), "##########"), 3)
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    SQL = "SELECT * FROM EstGems "
    SQL = SQL + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "Empresa") + Chr(13)
    SQL = SQL + " AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + " AND   TipoGems IN ('3','4')" + Chr(13)
    SQL = SQL + " AND   ValorContabil > " + MSqlNum(0)
    SQL = SQL + " AND   NVL(RegContabil,'0000000000') = '0000000000'"
   'SQL = SQL + " AND   Registro = '01204926'"                ' PARA TESTE
    SQL = SQL + " ORDER BY Data , Registro"
    '****************************************************************************************************************************
    Set TblConsGems = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsGems.EOF) Then
        TblConsGems.MoveFirst
        While Not (TblConsGems.EOF)
            '********************************************************************************************************************
            OkkLancamento = True
            Me.Caption = "CARREGANDO GEMS : " + Format(TblConsGems("Data"), "DD/MM/YYYY") + "  " + TblConsGems("Registro")
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            HisEmpresa = ""
            If Opt(321).Value = True Then
                For A = 0 To ListaEmpresaSelecionado.ListCount - 1
                    If Left(ListaEmpresaSelecionado.List(A), 2) = TblConsGems("Empresa") Then
                        HisEmpresa = " " + ListaEmpresaSelecionado.List(A)
                        Exit For
                    End If
                Next A
            End If
            '********************************************************************************************************************
            '************************************* EMITENTE *********************************************************************
            '********************************************************************************************************************
            SQL = "SELECT Razao,ContaContabil FROM CadFornecedor "
            SQL = SQL + " WHERE Codigo = " + AspTip + TblConsGems("DocumentoEmitente") + AspTip
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            Emitente = MNull(TblCons("Razao"))
            ContaContabil = TblCons("ContaContabil")
            Set TblCons = Nothing
            '********************************************************************************************************************
            '************************************* DATA DO LANCAMENTO ***********************************************************
            '********************************************************************************************************************
            If Opt(301).Value = True Then DataLcto = TblConsGems("Data")
            If Opt(302).Value = True Then DataLcto = MDataUlt(TblWorkEmp("Data"))
            '********************************************************************************************************************
            Total = MVal(TblConsGems("ValorContabil"))
            '********************************************************************************************************************
            '************************************* APLICACOES *******************************************************************
            '********************************************************************************************************************
            SQL = " DELETE " + Usuariooracle + ".RateioTmp"
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            If Opt(101).Value = True Then
                SQL = "SELECT COUNT(*) FROM EstGemsAplicacao" + Chr(13)
                SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsGems("Registro"))
                Set TblConsApl = AbreTabela.SqlSELECT(SQL)
                If TblConsApl(0) <> 0 Then
                    SQL = " INSERT INTO " + Usuariooracle + ".RateioTmp" + Chr(13)
                    SQL = SQL + " SELECT " + Chr(13)
                    SQL = SQL + " NVL(A.TipoMovimento,G.TipoMovimento)," + Chr(13)
                    SQL = SQL + " NVL(SUM(Valor),0)" + Chr(13)
                    SQL = SQL + " FROM EstGemsAplicacao A,EstGems G" + Chr(13)
                    SQL = SQL + " WHERE G.Registro = A.Registro" + Chr(13)
                    SQL = SQL + " AND   G.Registro = " + MSqlStr(TblConsGems("Registro")) + Chr(13)
                    SQL = SQL + " AND   NVL(A.Valor,0 ) > 0" + Chr(13)
                    SQL = SQL + " GROUP BY " + Chr(13)
                    SQL = SQL + " NVL(A.TipoMovimento,G.TipoMovimento)"
                    AbreTabela.SqlSELECT (SQL)
                Else
                    SQL = " INSERT INTO " + Usuariooracle + ".RateioTmp" + Chr(13)
                    SQL = SQL + " SELECT " + Chr(13)
                    SQL = SQL + " TipoMovimento," + Chr(13)
                    SQL = SQL + " ValorContabil" + Chr(13)
                    SQL = SQL + " FROM EstGems" + Chr(13)
                    SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsGems("Registro"))
                    AbreTabela.SqlSELECT (SQL)
                End If
            End If
            If Opt(102).Value = True Then
                SQL = " INSERT INTO " + Usuariooracle + ".RateioTmp" + Chr(13)
                SQL = SQL + " SELECT " + Chr(13)
                SQL = SQL + " TipoMovimento," + Chr(13)
                SQL = SQL + " NVL(ValorContabil , 0)" + Chr(13)
                SQL = SQL + " FROM EstGems" + Chr(13)
                SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsGems("Registro"))
                AbreTabela.SqlSELECT (SQL)
            End If
            '********************************************************************************************************************
            SQL = " SELECT TipoMovimento,NVL(SUM(Valor),0) AS Valor " + Chr(13)
            SQL = SQL + " FROM " + Usuariooracle + ".RateioTmp" + Chr(13)
            SQL = SQL + " GROUP BY TipoMovimento"
            Set TblConsApl = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsApl.EOF) Then
                TblConsApl.MoveFirst
                While Not (TblConsApl.EOF)
                    TipoMovimento = TblConsApl("TipoMovimento")
                    TipoMovimentoValor = TblConsApl("Valor")
                    '************************************************************************************************************
                    '***************************** TIPO DE MOVIMENTO FISCAL *****************************************************
                    '************************************************************************************************************
                    SQL = "SELECT Nome, Contabilidade, Debite, Credite,Codigo FROM CadTipoMovimento " + Chr(13)
                    SQL = SQL + " WHERE Codigo = " + MSqlStr(TipoMovimento) + Chr(13)
                    Set TblCons = AbreTabela.SqlSELECT(SQL)
                    ContabilLancamento = TblCons("Contabilidade"): ContabilTipoCodigo = TblCons("Codigo")
                    Contabilidade = "": If Not (IsNull(TblCons("Contabilidade"))) Then Contabilidade = TblCons("Contabilidade")
                    Debite = "0000000000000": If Not (IsNull(TblCons("Debite"))) Then Debite = TblCons("Debite")
                    Credite = "0000000000000": If Not (IsNull(TblCons("Credite"))) Then Credite = TblCons("Credite")
                    Historico = "": If Not (IsNull(TblCons("Nome"))) Then Historico = Trim(TblCons("Nome"))
                    Set TblCons = Nothing
                    '************************************************************************************************************
                    '***************************** LOTE DO LANCAMENTO ***********************************************************
                    '************************************************************************************************************
                    Lote = Left(TxtLote, 3) + TipoMovimento
                    '************************************************************************************************************
                    '***************************** HISTORICO DO LANCAMENTO ******************************************************
                    '************************************************************************************************************
                    HistLcto = Historico + " DOC.N." + TblConsGems("DocumentoEspecie") + "-" + TblConsGems("Documento") + " EMISSÃO:" + Format(TblConsGems("DocumentoData"), "DD/MM/YY") + " DE " + Emitente + HisEmpresa
                    '************************************************************************************************************
                    '***************************** VALOR DO LANCAMENTO **********************************************************
                    '************************************************************************************************************
                    Valor = MVal(TipoMovimentoValor)
                    '************************************************************************************************************
                    GoSub Lancamento
                    '************************************************************************************************************
                    TblConsApl.MoveNext
                Wend
            End If
            Set TblConsApl = Nothing
1000
            TblConsGems.MoveNext
        Wend
    End If
    Set TblConsGems = Nothing
    '****************************************************************************************************************************
    SQL = "UPDATE EstGems SET " + Chr(13)
    SQL = SQL + " RegContabil = " + MSqlStr("0000000000") + Chr(13)
    SQL = SQL + " WHERE Registro IN (" + Chr(13)
    SQL = SQL + "                   SELECT Registro FROM EstGems " + Chr(13)
    SQL = SQL + "                   " + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "Empresa") + Chr(13)
    SQL = SQL + "                   AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + "                   AND   TipoGems IN ('3','4')" + Chr(13)
    SQL = SQL + "                   AND   ValorContabil > " + MSqlNum(0) + Chr(13)
    SQL = SQL + "                   AND   NVL(RegContabil,'0000000000') = '0000000000'" + Chr(13)
    SQL = SQL + "                   )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Arquivo.CommitTrans
    Termometro.Visible = False
    Me.Caption = Titulo
    Screen.MousePointer = 0
    Close #1
    Close #2
    Exit Sub
Lancamento:
    If Valor < 0.01 Then Return
    Valor = Round(Valor, 2)
    If Val(Mid(Debite, 7, 5)) = 0 Or Val(Mid(Credite, 7, 5)) = 0 Then
        If ContabilTipoCodigo = "000" Then Return
        If ContabilLancamento = "X" Then
            Print #1, "TIPO : "; ContabilTipoCodigo; "/"; Right(Lote, 3); " ";
            Print #1, "GEMS : "; TblConsGems("Registro"); " ";
            MascTip = "#####-#": MascCpo = Debite: Mascara
            Print #1, "DEBITE  : "; MascRet; " ";
            MascTip = "#####-#": MascCpo = Credite: Mascara
            Print #1, "CREDITE : "; MascRet; " ";
            Print #1, "Debito ou Credito Zerado       ";
            Print #1, HistLcto
        Else
            Print #2, "TIPO : "; ContabilTipoCodigo; "/"; Right(Lote, 3); " ";
            Print #2, "GEMS : "; TblConsGems("Registro"); " ";
            MascTip = "#####-#": MascCpo = Debite: Mascara
            Print #2, "DEBITE  : "; MascRet; " ";
            MascTip = "#####-#": MascCpo = Credite: Mascara
            Print #2, "CREDITE : "; MascRet; " ";
            Print #2, "Debito ou Credito Zerado       ";
            Print #2, HistLcto
        End If
        Return
    End If
    '****************************************************************************************************************************
    ClassDebite = Debite
    ClassCredite = Credite
    '****************************************************************************************************************************
    SQL = "SELECT Redutor FROM ContPlano "
    SQL = SQL + " WHERE Classificacao = " + MSqlStr(Debite)
    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsOk = AbreTabela.SqlSELECT(SQL)
    If TblConsOk.EOF Then
        If ContabilTipoCodigo = "000" Then GoTo 1000
        If ContabilLancamento = "X" Then
            Print #1, "TIPO : "; ContabilTipoCodigo; "/"; Right(Lote, 3); " ";
            Print #1, "GEMS : "; TblConsGems("Registro"); " ";
            MascTip = "#####-#": MascCpo = Debite: Mascara
            Print #1, "DEBITE  : "; MascRet; " ";
            MascTip = "#####-#": MascCpo = Credite: Mascara
            Print #1, "CREDITE : "; MascRet; " ";
            Print #1, "Debito Não Cadastrado          ";
            Print #1, HistLcto
        Else
            Print #2, "TIPO : "; ContabilTipoCodigo; "/"; Right(Lote, 3); " ";
            Print #2, "GEMS : "; TblConsGems("Registro"); " ";
            MascTip = "#####-#": MascCpo = Debite: Mascara
            Print #2, "DEBITE  : "; MascRet; " ";
            MascTip = "#####-#": MascCpo = Credite: Mascara
            Print #2, "CREDITE : "; MascRet; " ";
            Print #2, "Debito Não Cadastrado          ";
            Print #2, HistLcto
        End If
        Set TblConsOk = Nothing
        GoTo 1000
    Else
        Debite = TblConsOk("Redutor")
    End If
    Set TblConsOk = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Redutor FROM ContPlano "
    SQL = SQL + " WHERE Classificacao = " + MSqlStr(Credite)
    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsOk = AbreTabela.SqlSELECT(SQL)
    If TblConsOk.EOF Then
        If ContabilTipoCodigo = "000" Then GoTo 1000
        If ContabilLancamento = "X" Then
            Print #1, "TIPO : "; ContabilTipoCodigo; "/"; Right(Lote, 3); " ";
            Print #1, "GEMS : "; TblConsGems("Registro"); " ";
            MascTip = "#####-#": MascCpo = Debite: Mascara
            Print #1, "DEBITE  : "; MascRet; " ";
            MascTip = "#####-#": MascCpo = Credite: Mascara
            Print #1, "CREDITE : "; MascRet; " ";
            Print #1, "Credito Não Cadastrado          ";
            Print #1, HistLcto
        Else
            Print #2, "TIPO : "; ContabilTipoCodigo; "/"; Right(Lote, 3); " ";
            Print #2, "GEMS : "; TblConsGems("Registro"); " ";
            MascTip = "#####-#": MascCpo = Debite: Mascara
            Print #2, "DEBITE  : "; MascRet; " ";
            MascTip = "#####-#": MascCpo = Credite: Mascara
            Print #2, "CREDITE : "; MascRet; " ";
            Print #2, "Credito Não Cadastrado          ";
            Print #2, HistLcto
        End If
        Set TblConsOk = Nothing
        GoTo 1000
    Else
        Credite = TblConsOk("Redutor")
    End If
    Set TblConsOk = Nothing
    '****************************************************************************************************************************
    '********************************************* LANCAMENTO *******************************************************************
    '****************************************************************************************************************************
    RegContabil = PFormat(RegContabil + 1, "{##########}")
    '****************************************************************************************************************************
    SQL = "INSERT INTO ContLancamento (" + Chr(13)
    SQL = SQL + "Empresa ," + Chr(13)
    SQL = SQL + "Registro ," + Chr(13)
    SQL = SQL + "TipoMovimento ," + Chr(13)
    SQL = SQL + "Data ," + Chr(13)
    SQL = SQL + "Lote ," + Chr(13)
    SQL = SQL + "Debite ," + Chr(13)
    SQL = SQL + "Credite ," + Chr(13)
    SQL = SQL + "HistoricoCodigo ," + Chr(13)
    SQL = SQL + "Historico ," + Chr(13)
    SQL = SQL + "Valor ," + Chr(13)
    SQL = SQL + "Efetivado ," + Chr(13)
    SQL = SQL + "Vinculado ," + Chr(13)
    SQL = SQL + "Rateio)" + Chr(13)
    SQL = SQL + "VALUES (" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlStr(RegContabil) + " ," + Chr(13)
    SQL = SQL + AspTip + TipoMovimento + AspTip + " ," + Chr(13)
    SQL = SQL + MSqlDat(DataLcto) + " ," + Chr(13)
    SQL = SQL + MSqlStr(Lote) + " ," + Chr(13)
    SQL = SQL + MSqlStr(Debite) + " ," + Chr(13)
    SQL = SQL + MSqlStr(Credite) + " ," + Chr(13)
    SQL = SQL + MSqlStr("0000") + " ," + Chr(13)
    SQL = SQL + AspTip + MNull(HistLcto) + AspTip + " , " + Chr(13)
    SQL = SQL + MSqlNum(Valor) + " ," + Chr(13)
    SQL = SQL + " NULL" + " ," + Chr(13)
    SQL = SQL + MSqlStr("4") + " ," + Chr(13)
    SQL = SQL + " NULL" + " )"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* VINCULO **********************************************************************
    '****************************************************************************************************************************
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " E.ValorContabil              AS Valor," + Chr(13)
    SQL = SQL + " E.Empresa                    AS Empresa," + Chr(13)
    SQL = SQL + " E.DocumentoEspecie||' '||E.Documento||'/'||NVL(E.DocumentoSerie,'0') AS Documento," + Chr(13)
    SQL = SQL + " E.DocumentoEmitente          AS RefCod," + Chr(13)
    SQL = SQL + " F.Nome                       AS RefNom," + Chr(13)
    SQL = SQL + " F.CnpjCpf                    AS RefCpf," + Chr(13)
    SQL = SQL + " E.TipoGems||'-'||T.Descricao AS RefAux" + Chr(13)
    SQL = SQL + " FROM EstGems E,CadFornecedor F,EstTipoGems T" + Chr(13)
    SQL = SQL + " WHERE E.DocumentoEmitente = F.Codigo" + Chr(13)
    SQL = SQL + " AND   E.TipoGems = T.Codigo" + Chr(13)
    SQL = SQL + " AND   E.Registro = " + MSqlStr(TblConsGems("Registro")) + Chr(13)
    Set TblConsVinc = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO ContLancamentoVinculo (" + Chr(13)
    SQL = SQL + "Registro" + ", " + Chr(13)
    SQL = SQL + "Empresa" + ", " + Chr(13)
    SQL = SQL + "Sequencia" + ", " + Chr(13)
    SQL = SQL + "Tipo" + ", " + Chr(13)
    SQL = SQL + "RefReg" + ", " + Chr(13)
    SQL = SQL + "Valor" + ", " + Chr(13)
    SQL = SQL + "ValorDoc" + ", " + Chr(13)
    SQL = SQL + "EmprReg" + ", " + Chr(13)
    SQL = SQL + "Documento" + ", " + Chr(13)
    SQL = SQL + "RefCod" + ", " + Chr(13)
    SQL = SQL + "RefNom" + ", " + Chr(13)
    SQL = SQL + "RefCpf" + ", " + Chr(13)
    SQL = SQL + "RefAux" + ", " + Chr(13)
    SQL = SQL + "RefTipo" + ") " + Chr(13)
    SQL = SQL + "VALUES ( " + Chr(13)
    SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
    SQL = SQL + MSqlStr("00001") + ", " + Chr(13)                           'Sequencia
    SQL = SQL + MSqlStr("40") + ", " + Chr(13)                              'Tipo
    SQL = SQL + MSqlStr(TblConsGems("Registro")) + ", " + Chr(13)           'RefReg
    SQL = SQL + MSqlNum(TblConsVinc("Valor")) + ", " + Chr(13)              'Valor
    SQL = SQL + MSqlNum(TblConsVinc("Valor")) + ", " + Chr(13)              'ValorDoc
    SQL = SQL + MSqlStr(TblConsVinc("Empresa")) + ", " + Chr(13)            'EmprReg
    SQL = SQL + MSqlStr(TblConsVinc("Documento")) + ", " + Chr(13)          'Documento
    SQL = SQL + MSqlStr(TblConsVinc("RefCod")) + ", " + Chr(13)             'RefCod
    SQL = SQL + MSqlStr(TblConsVinc("RefNom")) + ", " + Chr(13)             'RefNom
    SQL = SQL + MSqlStr(TblConsVinc("RefCpf")) + ", " + Chr(13)             'RefCpf
    SQL = SQL + MSqlStr(TblConsVinc("RefAux")) + ", " + Chr(13)             'RefAux
    SQL = SQL + MSqlStr("") + ") " + Chr(13)                                'RefTipo
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Set TblConsVinc = Nothing
    '****************************************************************************************************************************
    '********************************************* CCUSTO ***********************************************************************
    '****************************************************************************************************************************
    Okk = False: Sequencia = 0
    '****************************************************************************************************************************
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " COUNT(*)                     AS Items," + Chr(13)
    SQL = SQL + " SUM(Valor)                   AS Total" + Chr(13)
    SQL = SQL + " FROM EstGemsAplicacao" + Chr(13)
    SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsGems("Registro")) + Chr(13)
    Set TblConsCCusto = AbreTabela.SqlSELECT(SQL)
    Items = TblConsCCusto("Items")
    Total = TblConsCCusto("Total")
    TotalBase = Valor
    Set TblConsCCusto = Nothing
    If Total <> 0 Then
        Okk = True
        '************************************************************************************************************************
        DC = "C": If Left(ClassDebite, 1) = "3" Then DC = "D"
        '************************************************************************************************************************
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " CCusto                       AS CCusto," + Chr(13)
        SQL = SQL + " SUM(Valor)                   AS Total" + Chr(13)
        SQL = SQL + " FROM EstGemsAplicacao" + Chr(13)
        SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsGems("Registro")) + Chr(13)
        SQL = SQL + " GROUP BY CCusto" + Chr(13)
        Set TblConsCCusto = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsCCusto.EOF) Then
            TblConsCCusto.MoveFirst
            While Not (TblConsCCusto.EOF)
                Sequencia = MFormat(Sequencia + 1, "#####")
                '****************************************************************************************************************
                If MVal(Sequencia) <> MVal(Items) Then
                    ValorRateio = MFormat(Valor * (TblConsCCusto("Total") / Total), "9999999999#.##")
                Else
                    ValorRateio = TotalBase
                End If
                '****************************************************************************************************************
                TotalBase = TotalBase - MVal(ValorRateio)
                '****************************************************************************************************************
                CCustoEmpresa = TblConsCCusto("CCusto")
                '****************************************************************************************************************
                SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
                SQL = SQL + "Registro" + ", " + Chr(13)
                SQL = SQL + "Empresa" + ", " + Chr(13)
                SQL = SQL + "Sequencia" + ", " + Chr(13)
                SQL = SQL + "CCusto" + ", " + Chr(13)
                SQL = SQL + "Valor" + ", " + Chr(13)
                SQL = SQL + "DC" + ") " + Chr(13)
                SQL = SQL + "VALUES ( " + Chr(13)
                SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
                SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
                SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
                SQL = SQL + MSqlStr(TblConsCCusto("CCusto")) + ", " + Chr(13)           'CCusto
                SQL = SQL + MSqlNum(ValorRateio) + ", " + Chr(13)                       'Valor
                SQL = SQL + MSqlStr(DC) + ") " + Chr(13)                                'DC
                AbreTabela.SqlSELECT (SQL)
                TblConsCCusto.MoveNext
            Wend
        End If
        Set TblConsCCusto = Nothing
        '************************************************************************************************************************
        If DC = "D" Then DC = "C" Else DC = "D"
        '************************************************************************************************************************
        Sequencia = MFormat(Sequencia + 1, "#####")
        '************************************************************************************************************************
        SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
        SQL = SQL + "Registro" + ", " + Chr(13)
        SQL = SQL + "Empresa" + ", " + Chr(13)
        SQL = SQL + "Sequencia" + ", " + Chr(13)
        SQL = SQL + "CCusto" + ", " + Chr(13)
        SQL = SQL + "Valor" + ", " + Chr(13)
        SQL = SQL + "DC" + ") " + Chr(13)
        SQL = SQL + "VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
        SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
        If Opt(312).Value = True Then
            SQL = SQL + MSqlStr(CCustoEmpresa) + ", " + Chr(13)                 'CCusto
        Else
            SQL = SQL + MSqlStr("00000") + ", " + Chr(13)                       'CCusto
        End If
        SQL = SQL + MSqlNum(Valor) + ", " + Chr(13)                             'Valor
        SQL = SQL + MSqlStr(DC) + ") " + Chr(13)                                'DC
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
    End If
    If Okk = False Then
        '************************************************************************************************************************
        Sequencia = MFormat(Sequencia + 1, "#####")
        '************************************************************************************************************************
        SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
        SQL = SQL + "Registro" + ", " + Chr(13)
        SQL = SQL + "Empresa" + ", " + Chr(13)
        SQL = SQL + "Sequencia" + ", " + Chr(13)
        SQL = SQL + "CCusto" + ", " + Chr(13)
        SQL = SQL + "Valor" + ", " + Chr(13)
        SQL = SQL + "DC" + ") " + Chr(13)
        SQL = SQL + "VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
        SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
        If Opt(312).Value = True Then
            SQL = SQL + MSqlStr(CCustoEmpresa) + ", " + Chr(13)                 'CCusto
        Else
            SQL = SQL + MSqlStr("00000") + ", " + Chr(13)                       'CCusto
        End If
        SQL = SQL + MSqlNum(Valor) + ", " + Chr(13)                             'Valor
        SQL = SQL + MSqlStr("D") + ") " + Chr(13)                               'DC
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        Sequencia = MFormat(Sequencia + 1, "#####")
        '************************************************************************************************************************
        SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
        SQL = SQL + "Registro" + ", " + Chr(13)
        SQL = SQL + "Empresa" + ", " + Chr(13)
        SQL = SQL + "Sequencia" + ", " + Chr(13)
        SQL = SQL + "CCusto" + ", " + Chr(13)
        SQL = SQL + "Valor" + ", " + Chr(13)
        SQL = SQL + "DC" + ") " + Chr(13)
        SQL = SQL + "VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
        SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
        If Opt(312).Value = True Then
            SQL = SQL + MSqlStr(CCustoEmpresa) + ", " + Chr(13)                 'CCusto
        Else
            SQL = SQL + MSqlStr("00000") + ", " + Chr(13)                       'CCusto
        End If
        SQL = SQL + MSqlNum(Valor) + ", " + Chr(13)                             'Valor
        SQL = SQL + MSqlStr("C") + ") " + Chr(13)                               'DC
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    If OkkLancamento = True Then
        SQL = "UPDATE EstGems SET " + Chr(13)
        SQL = SQL + " RegContabil = " + MSqlStr(RegContabil)
        SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsGems("Registro"))
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        OkkLancamento = False
    End If
    '****************************************************************************************************************************
    Return
End Sub
Private Sub Faturamento()
    '****************************************************************************************************************************
    Sistema = "VENDA"
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "SELECT COUNT(*) FROM " + Chr(13)
    SQL = SQL + " VendaPedido " + Chr(13)
    SQL = SQL + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "Empresa") + Chr(13)
    SQL = SQL + " AND   DataPedido BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)  ' PARA TESTE
    SQL = SQL + " AND   ValorContabil > " + MSqlNum(0) + Chr(13)
    SQL = SQL + " AND   EntSai = 'S'" + Chr(13)
    SQL = SQL + " AND   Nota IS NOT NULL " + Chr(13)
    SQL = SQL + " AND   Serie IS NOT NULL " + Chr(13)
    SQL = SQL + " AND   NVL(RegContabil,'0000000000') = '0000000000'" + Chr(13)                                ' PARA TESTE
  ' SQL = SQL + " AND   Registro = '02061870'"                                                                 ' PARA TESTE
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If TblCons(0) <> 0 Then
        Termometro.Visible = True
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = TblCons(0)
    Else
        Me.Hide
        MsgBox "Não existe Lançamentos para serem efetivados", vbExclamation, "Atenção ..."
        Me.Show
        Screen.MousePointer = 0
        Exit Sub
    End If
    '****************************************************************************************************************************
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + Usuariooracle + ".RateioTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "CREATE TABLE " + Usuariooracle + ".RateioTmp" + Chr(13)
    SQL = SQL + " (" + Chr(13)
    SQL = SQL + "  Registro           VARCHAR2(8)," + Chr(13)
    SQL = SQL + "  TipoMovimento      VARCHAR2(3)," + Chr(13)
    SQL = SQL + "  ValorContabil      NUMBER(16,2)," + Chr(13)
    SQL = SQL + "  BaseIcms           NUMBER(16,2)," + Chr(13)
    SQL = SQL + "  Icms               NUMBER(16,2)," + Chr(13)
    SQL = SQL + "  BaseIpi            NUMBER(16,2)," + Chr(13)
    SQL = SQL + "  Ipi                NUMBER(16,2)" + Chr(13)
    SQL = SQL + " )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "CREATE INDEX Registro ON " + Usuariooracle + ".RateioTmp (Registro,TipoMovimento)"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "CREATE INDEX TipoMovimento ON " + Usuariooracle + ".RateioTmp (Empresa,TipoMovimento)"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + Usuariooracle + ".RateioCCTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "CREATE TABLE " + Usuariooracle + ".RateioCCTmp" + Chr(13)
    SQL = SQL + " (" + Chr(13)
    SQL = SQL + "  Empresa            VARCHAR2(2)," + Chr(13)
    SQL = SQL + "  Setor              VARCHAR2(3)," + Chr(13)
    SQL = SQL + "  CCusto             VARCHAR2(5)," + Chr(13)
    SQL = SQL + "  Valor              NUMBER(16,2)" + Chr(13)
    SQL = SQL + " )"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "CREATE INDEX ESC ON " + Usuariooracle + ".RateioTmp (Empresa,Setor,CCusto)"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "CREATE INDEX ECS ON " + Usuariooracle + ".RateioTmp (Empresa,CCusto,Setor)"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "CREATE INDEX SEC ON " + Usuariooracle + ".RateioTmp (Setor,Empresa,Empresa)"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "CREATE INDEX SCE ON " + Usuariooracle + ".RateioTmp (Setor,CCusto,Empresa)"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "CREATE INDEX CES ON " + Usuariooracle + ".RateioTmp (CCusto,Empresa,Setor)"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "CREATE INDEX CSE ON " + Usuariooracle + ".RateioTmp (CCusto,Setor,Empresa)"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    RegContabil = TblWorkEmp("Empresa") + Mid(PFormat(MVal(PSqlMaxReg("ContLancamento", , True)), "##########"), 3)
    '****************************************************************************************************************************
    HisEmpresa = ""
    If Opt(321).Value = True Then
        HisEmpresa = "EMPRESAS:" + PLstSel("T", ListaEmpresaSelecionado, 2, "L", False) + " "
    End If
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " P.DataPedido AS Data,"
    SQL = SQL + " NVL(TRIM(D.ContaContabil),'00000') AS ContaContabil" + Chr(13)
    SQL = SQL + " FROM VendaPedido P," + TabelaDestinatario + " D" + Chr(13)
    SQL = SQL + " WHERE P.Destinatario = D.Codigo" + Chr(13)
    SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "P.Empresa") + Chr(13)
    SQL = SQL + " AND   P.DataPedido BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13) ' PARA TESTE REMARQUE
    SQL = SQL + " AND   P.ValorContabil > " + MSqlNum(0) + Chr(13)
    SQL = SQL + " AND   EntSai = 'S'" + Chr(13)
    SQL = SQL + " AND   P.Nota IS NOT NULL " + Chr(13)
    SQL = SQL + " AND   P.Serie IS NOT NULL " + Chr(13)
    SQL = SQL + " AND   NVL(P.RegContabil,'0000000000') = '0000000000'" + Chr(13)                               ' PARA TESTE REMARQUE
   'SQL = SQL + " AND   P.Registro = '01009926'"                                                                ' PARA TESTE DESMARQUE
    SQL = SQL + " GROUP BY P.DataPedido,D.ContaContabil "
    Set TblConsAgrup = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsAgrup.EOF) Then
        TblConsAgrup.MoveFirst
        '************************************************************************************************************************
        Arquivo.BeginTrans
        '************************************************************************************************************************
        CCustoEmpresa = "000" + Left(ListaEmpresaSelecionado.List(0), 2)
        '************************************************************************************************************************
        '***************************************** APLICACOES *******************************************************************
        '************************************************************************************************************************
        While Not (TblConsAgrup.EOF)
            '********************************************************************************************************************
            SQL = " TRUNCATE TABLE " + Usuariooracle + ".RateioTmp"
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = "SELECT " + Chr(13)
            SQL = SQL + " P.Registro," + Chr(13)
            SQL = SQL + " P.DataPedido AS Data" + Chr(13)
            SQL = SQL + " FROM VendaPedido P," + TabelaDestinatario + " D" + Chr(13)
            SQL = SQL + " WHERE P.Destinatario = D.Codigo" + Chr(13)
            SQL = SQL + PLstSel("A", ListaEmpresaSelecionado, 2, "L", False, "P.Empresa") + Chr(13)
            SQL = SQL + " AND   P.DataPedido = " + MSqlDat(TblConsAgrup("Data")) + Chr(13)
            SQL = SQL + " AND   P.EntSai = 'S'" + Chr(13)
            SQL = SQL + " AND   P.ValorContabil > " + MSqlNum(0) + Chr(13)
            SQL = SQL + " AND   P.Nota IS NOT NULL" + Chr(13)
            SQL = SQL + " AND   P.Serie IS NOT NULL" + Chr(13)
            SQL = SQL + " AND   NVL(TRIM(D.ContaContabil),'00000') = " + MSqlStr(TblConsAgrup("ContaContabil")) + Chr(13)
            SQL = SQL + " AND   NVL(P.RegContabil,'0000000000') = '0000000000'" + Chr(13)    ' PARA TESTE REMARQUE
          ' SQL = SQL + " AND   P.Registro = '01009926'"                                     ' PARA TESTE DESMARQUE
            SQL = SQL + " ORDER BY P.DataPedido,P.Serie,P.Nota,P.Registro"
            '********************************************************************************************************************
            Set TblConsPed = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsPed.EOF) Then
                TblConsPed.MoveFirst
                '********************************* DATA DO LANCAMENTO ***********************************************************
                DataBase = TblConsPed("Data")
                If Opt(301).Value = True Then DataLcto = TblConsPed("Data")
                If Opt(302).Value = True Then DataLcto = MDataUlt(TblWorkEmp("Data"))
                '****************************************************************************************************************
                While Not (TblConsPed.EOF)
                    '************************************************************************************************************
                    Me.Caption = "CARREGANDO PEDIDO : " + Format(TblConsPed("Data"), "DD/MM/YYYY") + "  " + TblConsPed("Registro")
                    Tit = Me.Caption + " "
                    '************************************************************************************************************
                    Termometro.Value = Termometro.Value + 1: DoEvents
                    '************************************************************************************************************
                    '***************************** APLICACOES *******************************************************************
                    '************************************************************************************************************
                    SQL = "SELECT COUNT(*) FROM VendaPedidoFiscais" + Chr(13)
                    SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsPed("Registro")) + Chr(13)
                    Set TblConsTp = AbreTabela.SqlSELECT(SQL)
                    If TblConsTp(0) <> 0 Then
                        SQL = " INSERT INTO " + Usuariooracle + ".RateioTmp" + Chr(13)
                        SQL = SQL + " SELECT " + Chr(13)
                        SQL = SQL + " Registro," + Chr(13)
                        SQL = SQL + " TipoMovimento," + Chr(13)
                        'SQL = SQL + " (IcmsBase + IcmsIsento + IcmsOutras + IcmsSt + IpiCredito) AS ValorContabil," + Chr(13)
                        SQL = SQL + " (IcmsBase + IcmsIsento +  IcmsOutras + IpiCredito) AS ValorContabil," + Chr(13)
                        SQL = SQL + " (IcmsBase) AS BaseIcms," + Chr(13)
                        SQL = SQL + " (IcmsImposto) AS Icms," + Chr(13)
                        SQL = SQL + " (IpiBase) AS BaseIpi," + Chr(13)
                        SQL = SQL + " (IpiImposto) AS Ipi" + Chr(13)
                        SQL = SQL + " FROM VendaPedidoFiscais" + Chr(13)
                        SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsPed("Registro")) + Chr(13)
                        SQL = SQL + " AND   SUBSTR(Cfop,2) <> " + MSqlStr("929")
                        AbreTabela.SqlSELECT (SQL)
                    Else
                        SQL = " INSERT INTO " + Usuariooracle + ".RateioTmp" + Chr(13)
                        SQL = SQL + " SELECT " + Chr(13)
                        SQL = SQL + " Registro," + Chr(13)
                        SQL = SQL + " TipoMovimento," + Chr(13)
                        SQL = SQL + " ValorContabil," + Chr(13)
                        SQL = SQL + " BaseIcms," + Chr(13)
                        SQL = SQL + " Icms," + Chr(13)
                        SQL = SQL + " BaseIpi," + Chr(13)
                        SQL = SQL + " Ipi" + Chr(13)
                        SQL = SQL + " FROM VendaPedido" + Chr(13)
                        SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsPed("Registro"))
                        SQL = SQL + " AND   SUBSTR(Cfop,2) <> " + MSqlStr("929")
                        AbreTabela.SqlSELECT (SQL)
                    End If
                    Set TblConsTp = Nothing
                    TblConsPed.MoveNext
                Wend
            End If
            Set TblConsPed = Nothing
            '********************************************************************************************************************
            SQL = "ANALYZE TABLE " + Usuariooracle + ".RateioTmp ESTIMATE STATISTICS SAMPLE 15 PERCENT"
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            '************************************* PRINCIPAL ********************************************************************
            '********************************************************************************************************************
            SQL = " SELECT TipoMovimento," + Chr(13)
            SQL = SQL + " SUM(ValorContabil) AS ValorContabil" + Chr(13)
            SQL = SQL + " FROM " + Usuariooracle + ".RateioTmp" + Chr(13)
            SQL = SQL + " GROUP BY TipoMovimento"
            Set TblConsApl = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsApl.EOF) Then
                TblConsApl.MoveFirst
                While Not (TblConsApl.EOF)
                    TipoMovimento = TblConsApl("TipoMovimento")
                    ValorContabil = TblConsApl("ValorContabil")
                    '************************************************************************************************************
                    '***************************** TIPO DE MOVIMENTO FISCAL *****************************************************
                    '************************************************************************************************************
                    SQL = "SELECT Nome, Contabilidade, Debite, Credite, Icms, Pis, Cofins, Ipi, Irrf , Inss,Codigo FROM CadTipoMovimento " + Chr(13)
                    SQL = SQL + " WHERE Codigo = " + MSqlStr(TipoMovimento) + Chr(13)
                    Set TblCons = AbreTabela.SqlSELECT(SQL)
                    ContabilLancamento = TblCons("Contabilidade"): ContabilTipoCodigo = TblCons("Codigo")
                    Contabilidade = "": If Not (IsNull(TblCons("Contabilidade"))) Then Contabilidade = TblCons("Contabilidade")
                    Debite = "0000000000000": If Not (IsNull(TblCons("Debite"))) Then Debite = TblCons("Debite")
                    Credite = "0000000000000": If Not (IsNull(TblCons("Credite"))) Then Credite = TblCons("Credite")
                    Historico = "": If Not (IsNull(TblCons("Nome"))) Then Historico = Trim(TblCons("Nome"))
                    Set TblCons = Nothing
                    If TblConsAgrup("ContaContabil") <> "00000" Then
                        SQL = "SELECT Classificacao FROM ContPlano WHERE SUBSTR(Redutor,1,5) = " + MSqlStr(TblConsAgrup("ContaContabil"))
                        SQL = SQL + " AND Empresa  = " + MSqlStr(TblWorkEmp("Empresa"))
                        Set TblCons = AbreTabela.SqlSELECT(SQL)
                        If Not (TblCons.EOF) Then Debite = TblCons("Classificacao")
                        Set TblCons = Nothing
                    End If
                    '************************************************************************************************************
                    If EmpresaSimples = True Then Icms = "": Pis = "": Cofins = ""
                    '************************************************************************************************************
                    '***************************** LOTE DO LANCAMENTO ***********************************************************
                    '************************************************************************************************************
                    Lote = Left(TxtLote, 3) + TipoMovimento
                    '************************************************************************************************************
                    '***************************** HISTORICO DO LANCAMENTO ******************************************************
                    '************************************************************************************************************
                    HistLcto = Historico + " CONFORME DOCUMENTOS EMITIDOS EM " + Format(DataBase, "DD/MM/YY") + " " + HisEmpresa
                    '************************************************************************************************************
                    '***************************** VALOR DO LANCAMENTO **********************************************************
                    '************************************************************************************************************
                    Valor = MVal(ValorContabil)
                    '************************************************************************************************************
                    FezLancamento = False
                    GoSub Lancamento
                    '************************************************************************************************************
                    If FezLancamento = True Then
                        '********************************************************************************************************
                        Me.Caption = Tit + "  SELECIONANDO VÍNCULOS ..."
                        '********************************************************************************************************
                        SQL = " SELECT " + Chr(13)
                        SQL = SQL + " P.Registro AS RefReg," + Chr(13)
                        SQL = SQL + " R.ValorContabil AS Valor," + Chr(13)
                        SQL = SQL + " P.ValorContabil AS ValorContabil," + Chr(13)
                        SQL = SQL + " P.Empresa AS EmprReg," + Chr(13)
                        SQL = SQL + " P.Nota||'-'||P.Serie AS Documento," + Chr(13)
                        SQL = SQL + " D.Codigo   AS RefCod," + Chr(13)
                        SQL = SQL + " D.Nome     AS RefNom," + Chr(13)
                        SQL = SQL + " D.CnpjCpf  AS RefCpf," + Chr(13)
                        SQL = SQL + " T.Nome     AS RefAux " + Chr(13)
                        SQL = SQL + " FROM  VendaPedido P," + Chr(13)
                        SQL = SQL + " " + TabelaDestinatario + " D," + Chr(13)
                        SQL = SQL + " CadTipoMovimento T," + Chr(13)
                        SQL = SQL + Usuariooracle + ".RateioTmp R " + Chr(13)
                        SQL = SQL + " WHERE P.TipoMovimento = T.Codigo" + Chr(13)
                        SQL = SQL + " AND   P.Registro = R.Registro" + Chr(13)
                        SQL = SQL + " AND   R.TipoMovimento = " + MSqlStr(TipoMovimento) + Chr(13)
                        SQL = SQL + " AND   P.Destinatario = D.Codigo" + Chr(13)
                        SQL = SQL + " ORDER BY P.DataPedido,P.Serie,P.Nota,P.Registro"
                        Set TblConsVinc = AbreTabela.SqlSELECT(SQL)
                        If Not (TblConsVinc.EOF) Then
                            '****************************************************************************************************
                            Sequencia = 0
                            Total = 0
                            '****************************************************************************************************
                            TblConsVinc.MoveFirst
                            While Not (TblConsVinc.EOF)
                                '************************************************************************************************
                                Sequencia = MFormat(Sequencia + 1, "#####")
                                '************************************************************************************************
                                Me.Caption = Tit + "  INCLUINDO VÍNCULOS ...   " + Sequencia
                                '************************************************************************************************
                                SQL = "INSERT INTO ContLancamentoVinculo (" + Chr(13)
                                SQL = SQL + "Registro" + ", " + Chr(13)
                                SQL = SQL + "Empresa" + ", " + Chr(13)
                                SQL = SQL + "Sequencia" + ", " + Chr(13)
                                SQL = SQL + "Tipo" + ", " + Chr(13)
                                SQL = SQL + "RefReg" + ", " + Chr(13)
                                SQL = SQL + "Valor" + ", " + Chr(13)
                                SQL = SQL + "ValorDoc" + ", " + Chr(13)
                                SQL = SQL + "EmprReg" + ", " + Chr(13)
                                SQL = SQL + "Documento" + ", " + Chr(13)
                                SQL = SQL + "RefCod" + ", " + Chr(13)
                                SQL = SQL + "RefNom" + ", " + Chr(13)
                                SQL = SQL + "RefCpf" + ", " + Chr(13)
                                SQL = SQL + "RefAux" + ", " + Chr(13)
                                SQL = SQL + "RefTipo" + ") " + Chr(13)
                                SQL = SQL + "VALUES ( " + Chr(13)
                                SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                                                                          'Registro
                                SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                                                                'Empresa
                                SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                                                                            'Sequencia
                                SQL = SQL + MSqlStr("60") + ", " + Chr(13)                                                                                 'Tipo
                                SQL = SQL + MSqlStr(TblConsVinc("RefReg")) + ", " + Chr(13)                                                                'RefReg
                                SQL = SQL + MSqlNum(TblConsVinc("Valor")) + ", " + Chr(13)                                                                 'Valor
                                SQL = SQL + MSqlNum(TblConsVinc("Valor")) + ", " + Chr(13)                                                                 'ValorDoc
                                SQL = SQL + MSqlStr(TblConsVinc("EmprReg")) + ", " + Chr(13)                                                               'EmprReg
                                SQL = SQL + MSqlStr(TblConsVinc("Documento")) + ", " + Chr(13)                                                             'Documento
                                SQL = SQL + MSqlStr(TblConsVinc("RefCod")) + ", " + Chr(13)                                                                'RefCod
                                SQL = SQL + MSqlStr(TblConsVinc("RefNom")) + ", " + Chr(13)                                                                'RefNom
                                SQL = SQL + MSqlStr(TblConsVinc("RefCpf")) + ", " + Chr(13)                                                                'RefCpf
                                SQL = SQL + MSqlStr(TblConsVinc("RefAux") + " VR:" + Trim(MFormat(TblConsVinc("ValorContabil"), "999.999.99#,##"))) + ","  'RefAux
                                SQL = SQL + MSqlStr("") + ") " + Chr(13)                                                                                   'RefTipo
                                AbreTabela.SqlSELECT (SQL)
                                Total = Total + MVal(TblConsVinc("Valor"))
                                TblConsVinc.MoveNext
                            Wend
                        End If
                        Set TblConsVinc = Nothing
                        '********************************************************************************************************
                        '************************* REGISTRO CONTABIL OK *********************************************************
                        '********************************************************************************************************
                        Me.Caption = Tit + "  AJUSTANDO O REGCONTABIL NO VENDAPEDIDO ..."
                        '********************************************************************************************************
                        SQL = "UPDATE VendaPedido SET " + Chr(13)
                        SQL = SQL + " RegContabil = " + MSqlStr(RegContabil) + Chr(13)
                        SQL = SQL + " WHERE Registro IN (" + Chr(13)
                        SQL = SQL + "                    SELECT RefReg FROM ContLancamentoVinculo " + Chr(13)
                        SQL = SQL + "                    WHERE Registro = " + MSqlStr(RegContabil) + Chr(13)
                        SQL = SQL + "                    )" + Chr(13)
                        AbreTabela.SqlSELECT (SQL)
                        '********************************************************************************************************
                        '************************* RATEIO C.CUSTO POR SETOR *****************************************************
                        '********************************************************************************************************
                        Me.Caption = Tit + "  RATEIO DE C.CUSTO ..."
                        '********************************************************************************************************
                        SQL = " TRUNCATE TABLE " + Usuariooracle + ".RateioCCTmp" + Chr(13)
                        AbreTabela.SqlSELECT (SQL)
                        '********************************************************************************************************
                        If Opt(312).Value = False Then
                            SQL = " INSERT INTO " + Usuariooracle + ".RateioCCTmp" + Chr(13)
                            SQL = SQL + " SELECT" + Chr(13)
                            SQL = SQL + " C.Origem," + Chr(13)
                            SQL = SQL + " P.Setor," + Chr(13)
                            If Opt(311).Value = True Or Opt(314).Value = True Then
                                SQL = SQL + " C.CCusto," + Chr(13)
                            End If
                            If Opt(313).Value = True Then
                                SQL = SQL + " '00000'," + Chr(13)
                            End If
                            SQL = SQL + " SUM (V.Total)" + Chr(13)
                            SQL = SQL + " FROM" + Chr(13)
                            SQL = SQL + " VendaPedidoItem V," + Chr(13)
                            SQL = SQL + " CadProduto P," + Chr(13)
                            SQL = SQL + " ContSetor C," + Chr(13)
                            SQL = SQL + Usuariooracle + ".RateioTmp R" + Chr(13)
                            SQL = SQL + " WHERE V.Produto = P.Codigo" + Chr(13)
                            SQL = SQL + " AND   V.Registro = R.Registro" + Chr(13)
                            SQL = SQL + " AND   SUBSTR(V.Registro, 1, 2) = C.Origem" + Chr(13)
                            SQL = SQL + " AND   P.Setor=C.Setor" + Chr(13)
                            SQL = SQL + " AND   R.TipoMovimento = " + MSqlStr(TipoMovimento) + Chr(13)
                            SQL = SQL + " GROUP BY C.Origem,P.Setor,"
                            If Opt(311).Value = True Or Opt(314).Value = True Then
                                SQL = SQL + " C.CCusto" + Chr(13)
                            End If
                            If Opt(313).Value = True Then
                                SQL = SQL + " '00000'" + Chr(13)
                            End If
                        Else
                            SQL = " INSERT INTO " + Usuariooracle + ".RateioCCTmp" + Chr(13)
                            SQL = SQL + " SELECT" + Chr(13)
                            SQL = SQL + " SUBSTR(V.Registro,1,2) AS Empresa," + Chr(13)
                            SQL = SQL + " '00' AS Setor," + Chr(13)
                            SQL = SQL + " '000'||SUBSTR(V.Registro,1,2) AS CCusto," + Chr(13)
                            SQL = SQL + " SUM (V.Total)" + Chr(13)
                            SQL = SQL + " FROM" + Chr(13)
                            SQL = SQL + " VendaPedidoItem V," + Chr(13)
                            SQL = SQL + " CadProduto P," + Chr(13)
                            SQL = SQL + Usuariooracle + ".RateioTmp R" + Chr(13)
                            SQL = SQL + " WHERE V.Registro = R.Registro" + Chr(13)
                            SQL = SQL + " AND   R.TipoMovimento = " + MSqlStr(TipoMovimento) + Chr(13)
                            SQL = SQL + " GROUP BY SUBSTR(V.Registro,1,2),"
                            SQL = SQL + " '000'||SUBSTR(V.Registro,1,2)"
                        End If
                        AbreTabela.SqlSELECT (SQL)
                        '********************************************************************************************************
                        SQL = "ANALYZE TABLE " + Usuariooracle + ".RateioCCTmp ESTIMATE STATISTICS SAMPLE 15 PERCENT"
                        AbreTabela.SqlSELECT (SQL)
                        '********************************************************************************************************
                        SQL = " SELECT COUNT(*) AS Item,SUM(Total) AS Total FROM ("
                        SQL = SQL + " SELECT SUM(Valor) AS Total FROM " + Usuariooracle + ".RateioCCTmp GROUP BY CCusto)"
                        Set TblConsTot = AbreTabela.SqlSELECT(SQL)
                        ItemCCusto = TblConsTot("Item")
                        TotalCCusto = TblConsTot("Total")
                        Set TblConsTot = Nothing
                        '********************************************************************************************************
                        Sequencia = 0
                        TotalCredito = 0
                        '********************************************************************************************************
                        SQL = " SELECT CCusto, SUM(Valor) AS TotalCC FROM " + Usuariooracle + ".RateioCCTmp GROUP BY CCusto"
                        Set TblConsTot = AbreTabela.SqlSELECT(SQL)
                        If Not (TblConsTot.EOF) Then
                            TotalPer = 100
                            Saldo = Total
                            TblConsTot.MoveFirst
                            While Not (TblConsTot.EOF)
                                '************************************************************************************************
                                Sequencia = MFormat(Sequencia + 1, "#####")
                                '************************************************************************************************
                                Me.Caption = Tit + "  INCLUINDO RATEIO DE C.CUSTO ...   " + Sequencia
                                '************************************************************************************************
                                CCusto = TblConsTot("CCusto")
                                '************************************************************************************************
                                If MVal(Sequencia) = MVal(ItemCCusto) Then
                                    ValorBase = Saldo
                                Else
                                    ValorBase = Int(Total * (TblConsTot("TotalCC") / TotalCCusto) * 100)
                                    ValorBase = ValorBase / 100
                                    Saldo = Saldo - ValorBase
                                End If
                                If ValorBase > 0 Then
                                    '********************************************************************************************
                                    SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
                                    SQL = SQL + "Registro" + ", " + Chr(13)
                                    SQL = SQL + "Empresa" + ", " + Chr(13)
                                    SQL = SQL + "Sequencia" + ", " + Chr(13)
                                    SQL = SQL + "CCusto" + ", " + Chr(13)
                                    SQL = SQL + "Valor" + ", " + Chr(13)
                                    SQL = SQL + "DC" + ") " + Chr(13)
                                    SQL = SQL + "VALUES ( " + Chr(13)
                                    SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
                                    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
                                    SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
                                    SQL = SQL + MSqlStr(CCusto) + ", " + Chr(13)                            'CCusto
                                    SQL = SQL + MSqlNum(ValorBase) + ", " + Chr(13)                         'Valor
                                    SQL = SQL + MSqlStr("C") + ") " + Chr(13)                               'DC
                                    AbreTabela.SqlSELECT (SQL)
                                    '********************************************************************************************
                                    TotalCredito = TotalCredito + ValorBase
                                    '********************************************************************************************
                                End If
                                TblConsTot.MoveNext
                            Wend
                        End If
                        Set TblConsTot = Nothing
                        If TotalCredito = 0 Then
                            '********************************************************************************************************
                            Sequencia = MFormat(Sequencia + 1, "#####")
                            '********************************************************************************************************
                            SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
                            SQL = SQL + "Registro" + ", " + Chr(13)
                            SQL = SQL + "Empresa" + ", " + Chr(13)
                            SQL = SQL + "Sequencia" + ", " + Chr(13)
                            SQL = SQL + "CCusto" + ", " + Chr(13)
                            SQL = SQL + "Valor" + ", " + Chr(13)
                            SQL = SQL + "DC" + ") " + Chr(13)
                            SQL = SQL + "VALUES ( " + Chr(13)
                            SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
                            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
                            SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
                            If Opt(312).Value = True Then
                                SQL = SQL + MSqlStr(CCustoEmpresa) + ", " + Chr(13)                 'CCusto
                            Else
                                SQL = SQL + MSqlStr("00000") + ", " + Chr(13)                       'CCusto
                            End If
                            SQL = SQL + MSqlNum(Total) + ", " + Chr(13)                             'Valor
                            SQL = SQL + MSqlStr("C") + ") " + Chr(13)                               'DC
                            AbreTabela.SqlSELECT (SQL)
                        End If
                        '********************************************************************************************************
                        Sequencia = MFormat(Sequencia + 1, "#####")
                        '********************************************************************************************************
                        SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
                        SQL = SQL + "Registro" + ", " + Chr(13)
                        SQL = SQL + "Empresa" + ", " + Chr(13)
                        SQL = SQL + "Sequencia" + ", " + Chr(13)
                        SQL = SQL + "CCusto" + ", " + Chr(13)
                        SQL = SQL + "Valor" + ", " + Chr(13)
                        SQL = SQL + "DC" + ") " + Chr(13)
                        SQL = SQL + "VALUES ( " + Chr(13)
                        SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
                        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
                        SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
                        If Opt(312).Value = True Then
                            SQL = SQL + MSqlStr(CCustoEmpresa) + ", " + Chr(13)                 'CCusto
                        Else
                            SQL = SQL + MSqlStr("00000") + ", " + Chr(13)                       'CCusto
                        End If
                        SQL = SQL + MSqlNum(Total) + ", " + Chr(13)                             'Valor
                        SQL = SQL + MSqlStr("D") + ") " + Chr(13)                               'DC
                        AbreTabela.SqlSELECT (SQL)
                    End If
                    TblConsApl.MoveNext
                Wend
            End If
            Set TblConsApl = Nothing
            '********************************************************************************************************************
            '************************************* ICMS *************************************************************************
            '********************************************************************************************************************
            Me.Caption = Tit + "  INCLUINDO ICMS ..."
            '********************************************************************************************************************
            SQL = " SELECT TipoMovimento AS TipoMovimento," + Chr(13)
            SQL = SQL + " SUM(BaseIcms) AS  ValorBaseIcms," + Chr(13)
            SQL = SQL + " SUM(Icms) AS  ValorIcms " + Chr(13)
            SQL = SQL + " FROM " + Usuariooracle + ".RateioTmp" + Chr(13)
            SQL = SQL + " WHERE ValorContabil > 0 " + Chr(13)
            SQL = SQL + " GROUP BY TipoMovimento"
            Set TblConsApl = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsApl.EOF) Then
                TblConsApl.MoveFirst
                While Not (TblConsApl.EOF)
                    TipoMovimentoBase = TblConsApl("TipoMovimento")
                    ValorBaseIcms = TblConsApl("ValorBaseIcms")
                    ValorIcms = TblConsApl("ValorIcms")
                    If ValorIcms > 0 And EmpresaSimples = False Then
                        '********************************************************************************************************
                        '************************* TIPO DE MOVIMENTO FISCAL *****************************************************
                        '********************************************************************************************************
                        SQL = "SELECT Nome, Contabilidade, Debite, Credite, Icms, Pis, Cofins, Ipi, Irrf , Inss,Codigo FROM CadTipoMovimento " + Chr(13)
                        SQL = SQL + " WHERE Codigo = " + MSqlStr(TipoMovimentoBase) + Chr(13)
                        Set TblCons = AbreTabela.SqlSELECT(SQL)
                        Icms = "": If Not (IsNull(TblCons("Icms"))) Then Icms = Trim(TblCons("Icms"))
                        Set TblCons = Nothing
                        '********************************************************************************************************
                        TipoMovimento = Icms
                        '********************************************************************************************************
                        '************************* LOTE DO LANCAMENTO ***********************************************************
                        '********************************************************************************************************
                        Lote = Left(TxtLote, 3) + TipoMovimento
                        '********************************************************************************************************
                        '************************* HISTORICO DO LANCAMENTO ******************************************************
                        '********************************************************************************************************
                        SQL = "SELECT Nome, Contabilidade, Debite, Credite, Icms, Pis, Cofins, Ipi, Irrf , Inss,Codigo FROM CadTipoMovimento " + Chr(13)
                        SQL = SQL + " WHERE Codigo = " + MSqlStr(TipoMovimento) + Chr(13)
                        Set TblCons = AbreTabela.SqlSELECT(SQL)
                        HistLcto = TblCons("Nome") + " VR.BASE:" + Trim(MFormat(ValorBaseIcms, "999.999.99#,##")) + " CONFORME DOCUMENTOS EMITIDOS EM " + Format(DataBase, "DD/MM/YY") + " " + HisEmpresa
                        ContabilLancamento = TblCons("Contabilidade"): ContabilTipoCodigo = TblCons("Codigo")
                        Contabilidade = "": If Not (IsNull(TblCons("Contabilidade"))) Then Contabilidade = TblCons("Contabilidade")
                        Debite = "0000000000000": If Not (IsNull(TblCons("Debite"))) Then Debite = TblCons("Debite")
                        Credite = "0000000000000": If Not (IsNull(TblCons("Credite"))) Then Credite = TblCons("Credite")
                        Historico = "": If Not (IsNull(TblCons("Nome"))) Then Historico = Trim(TblCons("Nome"))
                        Set TblCons = Nothing
                        '********************************************************************************************************
                        '************************* VALOR DO LANCAMENTO **********************************************************
                        '********************************************************************************************************
                        Valor = MVal(ValorIcms)
                        '********************************************************************************************************
                        FezLancamento = False
                        GoSub Lancamento
                        '********************************************************************************************************
                        If FezLancamento = True Then
                            '****************************************************************************************************
                            SQL = " SELECT " + Chr(13)
                            SQL = SQL + " P.Registro AS RefReg," + Chr(13)
                            SQL = SQL + " R.Icms AS Valor," + Chr(13)
                            SQL = SQL + " R.BaseIcms AS ValorBaseIcms," + Chr(13)
                            SQL = SQL + " P.ValorContabil AS ValorContabil," + Chr(13)
                            SQL = SQL + " P.Empresa AS EmprReg," + Chr(13)
                            SQL = SQL + " P.Nota||'-'||P.Serie AS Documento," + Chr(13)
                            SQL = SQL + " D.Codigo   AS RefCod," + Chr(13)
                            SQL = SQL + " D.Nome     AS RefNom," + Chr(13)
                            SQL = SQL + " D.CnpjCpf  AS RefCpf " + Chr(13)
                            SQL = SQL + " FROM  VendaPedido P," + Chr(13)
                            SQL = SQL + " " + TabelaDestinatario + " D," + Chr(13)
                            SQL = SQL + Usuariooracle + ".RateioTmp R " + Chr(13)
                            SQL = SQL + " WHERE P.Registro = R.Registro" + Chr(13)
                            SQL = SQL + " AND   R.Registro  IN (SELECT Registro FROM " + Usuariooracle + ".RateioTmp)" + Chr(13)
                            SQL = SQL + " AND   R.ValorContabil > 0" + Chr(13)
                            SQL = SQL + " AND   R.TipoMovimento = " + MSqlStr(TipoMovimentoBase) + Chr(13)
                            SQL = SQL + " AND   P.Destinatario = D.Codigo" + Chr(13)
                            SQL = SQL + " ORDER BY P.DataPedido,P.Serie,P.Nota,P.Registro"
                            Set TblConsVinc = AbreTabela.SqlSELECT(SQL)
                            If Not (TblConsVinc.EOF) Then
                                '************************************************************************************************
                                Sequencia = 0
                                Total = 0
                                '************************************************************************************************
                                TblConsVinc.MoveFirst
                                While Not (TblConsVinc.EOF)
                                    '********************************************************************************************
                                    Sequencia = MFormat(Sequencia + 1, "#####")
                                    '********************************************************************************************
                                    SQL = "INSERT INTO ContLancamentoVinculo (" + Chr(13)
                                    SQL = SQL + "Registro" + ", " + Chr(13)
                                    SQL = SQL + "Empresa" + ", " + Chr(13)
                                    SQL = SQL + "Sequencia" + ", " + Chr(13)
                                    SQL = SQL + "Tipo" + ", " + Chr(13)
                                    SQL = SQL + "RefReg" + ", " + Chr(13)
                                    SQL = SQL + "Valor" + ", " + Chr(13)
                                    SQL = SQL + "ValorDoc" + ", " + Chr(13)
                                    SQL = SQL + "EmprReg" + ", " + Chr(13)
                                    SQL = SQL + "Documento" + ", " + Chr(13)
                                    SQL = SQL + "RefCod" + ", " + Chr(13)
                                    SQL = SQL + "RefNom" + ", " + Chr(13)
                                    SQL = SQL + "RefCpf" + ", " + Chr(13)
                                    SQL = SQL + "RefAux" + ", " + Chr(13)
                                    SQL = SQL + "RefTipo" + ") " + Chr(13)
                                    SQL = SQL + "VALUES ( " + Chr(13)
                                    SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                                                                          'Registro
                                    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                                                                'Empresa
                                    SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                                                                            'Sequencia
                                    SQL = SQL + MSqlStr("61") + ", " + Chr(13)                                                                                 'Tipo
                                    SQL = SQL + MSqlStr(TblConsVinc("RefReg")) + ", " + Chr(13)                                                                'RefReg
                                    SQL = SQL + MSqlNum(TblConsVinc("Valor")) + ", " + Chr(13)                                                                 'Valor
                                    SQL = SQL + MSqlNum(TblConsVinc("ValorContabil")) + ", " + Chr(13)                                                         'ValorDoc
                                    SQL = SQL + MSqlStr(TblConsVinc("EmprReg")) + ", " + Chr(13)                                                               'EmprReg
                                    SQL = SQL + MSqlStr(TblConsVinc("Documento")) + ", " + Chr(13)                                                             'Documento
                                    SQL = SQL + MSqlStr(TblConsVinc("RefCod")) + ", " + Chr(13)                                                                'RefCod
                                    SQL = SQL + MSqlStr(TblConsVinc("RefNom")) + ", " + Chr(13)                                                                'RefNom
                                    SQL = SQL + MSqlStr(TblConsVinc("RefCpf")) + ", " + Chr(13)                                                                'RefCpf
                                    SQL = SQL + MSqlStr("VR.BASE:" + Trim(MFormat(TblConsVinc("ValorBaseIcms"), "999.999.99#,##"))) + ","                      'RefAux
                                    SQL = SQL + MSqlStr("") + ") " + Chr(13)                                                                                   'RefTipo
                                    AbreTabela.SqlSELECT (SQL)
                                    Total = Total + MVal(TblConsVinc("Valor"))
                                    TblConsVinc.MoveNext
                                Wend
                            End If
                            Set TblConsVinc = Nothing
                            '****************************************************************************************************
                            Sequencia = 0
                            TotalCredito = 0
                            '****************************************************************************************************
                            SQL = " SELECT CCusto, SUM(Valor) AS TotalCC FROM " + Usuariooracle + ".RateioCCTmp GROUP BY CCusto"
                            Set TblConsTot = AbreTabela.SqlSELECT(SQL)
                            If Not (TblConsTot.EOF) Then
                                TotalPer = 100
                                Saldo = Total
                                TblConsTot.MoveFirst
                                While Not (TblConsTot.EOF)
                                    '********************************************************************************************
                                    Sequencia = MFormat(Sequencia + 1, "#####")
                                    '********************************************************************************************
                                    CCusto = TblConsTot("CCusto")
                                    '********************************************************************************************
                                    If MVal(Sequencia) = MVal(ItemCCusto) Then
                                        ValorBase = Saldo
                                    Else
                                        ValorBase = Int(Total * (TblConsTot("TotalCC") / TotalCCusto) * 100)
                                        ValorBase = ValorBase / 100
                                        Saldo = Saldo - ValorBase
                                    End If
                                    If ValorBase > 0 Then
                                        '****************************************************************************************
                                        SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
                                        SQL = SQL + "Registro" + ", " + Chr(13)
                                        SQL = SQL + "Empresa" + ", " + Chr(13)
                                        SQL = SQL + "Sequencia" + ", " + Chr(13)
                                        SQL = SQL + "CCusto" + ", " + Chr(13)
                                        SQL = SQL + "Valor" + ", " + Chr(13)
                                        SQL = SQL + "DC" + ") " + Chr(13)
                                        SQL = SQL + "VALUES ( " + Chr(13)
                                        SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
                                        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
                                        SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
                                        SQL = SQL + MSqlStr(CCusto) + ", " + Chr(13)                            'CCusto
                                        SQL = SQL + MSqlNum(ValorBase) + ", " + Chr(13)                         'Valor
                                        SQL = SQL + MSqlStr("C") + ") " + Chr(13)                               'DC
                                        AbreTabela.SqlSELECT (SQL)
                                        '****************************************************************************************
                                        TotalCredito = TotalCredito + ValorBase
                                        '****************************************************************************************
                                    End If
                                    TblConsTot.MoveNext
                                Wend
                            End If
                            Set TblConsTot = Nothing
                            If TotalCredito = 0 Then
                                '****************************************************************************************************
                                Sequencia = MFormat(Sequencia + 1, "#####")
                                '****************************************************************************************************
                                SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
                                SQL = SQL + "Registro" + ", " + Chr(13)
                                SQL = SQL + "Empresa" + ", " + Chr(13)
                                SQL = SQL + "Sequencia" + ", " + Chr(13)
                                SQL = SQL + "CCusto" + ", " + Chr(13)
                                SQL = SQL + "Valor" + ", " + Chr(13)
                                SQL = SQL + "DC" + ") " + Chr(13)
                                SQL = SQL + "VALUES ( " + Chr(13)
                                SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
                                SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
                                SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
                                If Opt(312).Value = True Then
                                    SQL = SQL + MSqlStr(CCustoEmpresa) + ", " + Chr(13)                 'CCusto
                                Else
                                    SQL = SQL + MSqlStr("00000") + ", " + Chr(13)                       'CCusto
                                End If
                                SQL = SQL + MSqlNum(Total) + ", " + Chr(13)                             'Valor
                                SQL = SQL + MSqlStr("C") + ") " + Chr(13)                               'DC
                                AbreTabela.SqlSELECT (SQL)
                            End If
                            '****************************************************************************************************
                            Sequencia = MFormat(Sequencia + 1, "#####")
                            '****************************************************************************************************
                            SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
                            SQL = SQL + "Registro" + ", " + Chr(13)
                            SQL = SQL + "Empresa" + ", " + Chr(13)
                            SQL = SQL + "Sequencia" + ", " + Chr(13)
                            SQL = SQL + "CCusto" + ", " + Chr(13)
                            SQL = SQL + "Valor" + ", " + Chr(13)
                            SQL = SQL + "DC" + ") " + Chr(13)
                            SQL = SQL + "VALUES ( " + Chr(13)
                            SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
                            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
                            SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
                            If Opt(312).Value = True Then
                                SQL = SQL + MSqlStr(CCustoEmpresa) + ", " + Chr(13)                 'CCusto
                            Else
                                SQL = SQL + MSqlStr("00000") + ", " + Chr(13)                       'CCusto
                            End If
                            SQL = SQL + MSqlNum(Total) + ", " + Chr(13)                             'Valor
                            SQL = SQL + MSqlStr("D") + ") " + Chr(13)                               'DC
                            AbreTabela.SqlSELECT (SQL)
                        End If
                    End If
                    TblConsApl.MoveNext
                Wend
            End If
            Set TblConsApl = Nothing
            '********************************************************************************************************************
            '************************************* IPI **************************************************************************
            '********************************************************************************************************************
            Me.Caption = Tit + "  INCLUINDO IPI ..."
            '********************************************************************************************************************
            SQL = " SELECT MIN(TipoMovimento) AS TipoMovimento," + Chr(13)
            SQL = SQL + " SUM(BaseIpi) AS  ValorBaseIpi," + Chr(13)
            SQL = SQL + " SUM(Ipi) AS  ValorIpi " + Chr(13)
            SQL = SQL + " FROM " + Usuariooracle + ".RateioTmp" + Chr(13)
            SQL = SQL + " GROUP BY TipoMovimento"
            Set TblConsApl = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsApl.EOF) Then
                TblConsApl.MoveFirst
                While Not (TblConsApl.EOF)
                    TipoMovimentoBase = TblConsApl("TipoMovimento")
                    ValorBaseIpi = TblConsApl("ValorBaseIpi")
                    ValorIpi = TblConsApl("ValorIpi")
                    If ValorIpi > 0 And EmpresaSimples = False Then
                        '********************************************************************************************************
                        '************************* HISTORICO DO LANCAMENTO  *****************************************************
                        '********************************************************************************************************
                        SQL = "SELECT Nome, Contabilidade, Debite, Credite, Ipi, Pis, Cofins, Ipi, Irrf , Inss,Codigo FROM CadTipoMovimento " + Chr(13)
                        SQL = SQL + " WHERE Codigo = " + MSqlStr(TipoMovimentoBase) + Chr(13)
                        Set TblCons = AbreTabela.SqlSELECT(SQL)
                        ContabilLancamento = TblCons("Contabilidade"): ContabilTipoCodigo = TblCons("Codigo")
                        Contabilidade = "": If Not (IsNull(TblCons("Contabilidade"))) Then Contabilidade = TblCons("Contabilidade")
                        Debite = "0000000000000": If Not (IsNull(TblCons("Debite"))) Then Debite = TblCons("Debite")
                        Credite = "0000000000000": If Not (IsNull(TblCons("Credite"))) Then Credite = TblCons("Credite")
                        HistLcto = TblCons("Nome") + " VR.BASE:" + Trim(MFormat(ValorBaseIpi, "999.999.99#,##")) + " CONFORME DOCUMENTOS EMITIDOS EM " + Format(DataBase, "DD/MM/YY") + " " + HisEmpresa
                        Ipi = "": If Not (IsNull(TblCons("Ipi"))) Then Ipi = Trim(TblCons("Ipi"))
                        Set TblCons = Nothing
                        '********************************************************************************************************
                        TipoMovimento = Ipi
                        '********************************************************************************************************
                        '************************* LOTE DO LANCAMENTO ***********************************************************
                        '********************************************************************************************************
                        Lote = Left(TxtLote, 3) + TipoMovimento
                        '********************************************************************************************************
                        '************************* VALOR DO LANCAMENTO **********************************************************
                        '********************************************************************************************************
                        Valor = MVal(ValorIpi)
                        '********************************************************************************************************
                        FezLancamento = False
                        GoSub Lancamento
                        '********************************************************************************************************
                        If FezLancamento = True Then
                            '****************************************************************************************************
                            SQL = " SELECT " + Chr(13)
                            SQL = SQL + " P.Registro AS RefReg," + Chr(13)
                            SQL = SQL + " R.Ipi AS Valor," + Chr(13)
                            SQL = SQL + " R.BaseIpi AS ValorBaseIpi," + Chr(13)
                            SQL = SQL + " P.ValorContabil AS ValorContabil," + Chr(13)
                            SQL = SQL + " P.Empresa AS EmprReg," + Chr(13)
                            SQL = SQL + " P.Nota||'-'||P.Serie AS Documento," + Chr(13)
                            SQL = SQL + " D.Codigo   AS RefCod," + Chr(13)
                            SQL = SQL + " D.Nome     AS RefNom," + Chr(13)
                            SQL = SQL + " D.CnpjCpf  AS RefCpf " + Chr(13)
                            SQL = SQL + " FROM  VendaPedido P," + Chr(13)
                            SQL = SQL + " " + TabelaDestinatario + " D," + Chr(13)
                            SQL = SQL + Usuariooracle + ".RateioTmp R " + Chr(13)
                            SQL = SQL + " WHERE P.Registro = R.Registro" + Chr(13)
                            SQL = SQL + " AND   R.Registro  IN (SELECT Registro FROM " + Usuariooracle + ".RateioTmp)" + Chr(13)
                            SQL = SQL + " AND   R.Ipi > 0" + Chr(13)
                            SQL = SQL + " AND   P.Destinatario = D.Codigo" + Chr(13)
                            SQL = SQL + " ORDER BY P.DataPedido,P.Serie,P.Nota,P.Registro"
                            Set TblConsVinc = AbreTabela.SqlSELECT(SQL)
                            If Not (TblConsVinc.EOF) Then
                                '************************************************************************************************
                                Sequencia = 0
                                Total = 0
                                '************************************************************************************************
                                TblConsVinc.MoveFirst
                                While Not (TblConsVinc.EOF)
                                    '********************************************************************************************
                                    Sequencia = MFormat(Sequencia + 1, "#####")
                                    '********************************************************************************************
                                    SQL = "INSERT INTO ContLancamentoVinculo (" + Chr(13)
                                    SQL = SQL + "Registro" + ", " + Chr(13)
                                    SQL = SQL + "Empresa" + ", " + Chr(13)
                                    SQL = SQL + "Sequencia" + ", " + Chr(13)
                                    SQL = SQL + "Tipo" + ", " + Chr(13)
                                    SQL = SQL + "RefReg" + ", " + Chr(13)
                                    SQL = SQL + "Valor" + ", " + Chr(13)
                                    SQL = SQL + "ValorDoc" + ", " + Chr(13)
                                    SQL = SQL + "EmprReg" + ", " + Chr(13)
                                    SQL = SQL + "Documento" + ", " + Chr(13)
                                    SQL = SQL + "RefCod" + ", " + Chr(13)
                                    SQL = SQL + "RefNom" + ", " + Chr(13)
                                    SQL = SQL + "RefCpf" + ", " + Chr(13)
                                    SQL = SQL + "RefAux" + ", " + Chr(13)
                                    SQL = SQL + "RefTipo" + ") " + Chr(13)
                                    SQL = SQL + "VALUES ( " + Chr(13)
                                    SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                                                                          'Registro
                                    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                                                                'Empresa
                                    SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                                                                            'Sequencia
                                    SQL = SQL + MSqlStr("61") + ", " + Chr(13)                                                                                 'Tipo
                                    SQL = SQL + MSqlStr(TblConsVinc("RefReg")) + ", " + Chr(13)                                                                'RefReg
                                    SQL = SQL + MSqlNum(TblConsVinc("Valor")) + ", " + Chr(13)                                                                 'Valor
                                    SQL = SQL + MSqlNum(TblConsVinc("ValorContabil")) + ", " + Chr(13)                                                         'ValorDoc
                                    SQL = SQL + MSqlStr(TblConsVinc("EmprReg")) + ", " + Chr(13)                                                               'EmprReg
                                    SQL = SQL + MSqlStr(TblConsVinc("Documento")) + ", " + Chr(13)                                                             'Documento
                                    SQL = SQL + MSqlStr(TblConsVinc("RefCod")) + ", " + Chr(13)                                                                'RefCod
                                    SQL = SQL + MSqlStr(TblConsVinc("RefNom")) + ", " + Chr(13)                                                                'RefNom
                                    SQL = SQL + MSqlStr(TblConsVinc("RefCpf")) + ", " + Chr(13)                                                                'RefCpf
                                    SQL = SQL + MSqlStr("VR.BASE:" + Trim(MFormat(TblConsVinc("ValorBaseIpi"), "999.999.99#,##"))) + ","                       'RefAux
                                    SQL = SQL + MSqlStr("") + ") " + Chr(13)                                                                                   'RefTipo
                                    AbreTabela.SqlSELECT (SQL)
                                    Total = Total + MVal(TblConsVinc("Valor"))
                                    TblConsVinc.MoveNext
                                Wend
                            End If
                            Set TblConsVinc = Nothing
                            '****************************************************************************************************
                            Sequencia = 0
                            TotalCredito = 0
                            '****************************************************************************************************
                            SQL = " SELECT CCusto, SUM(Valor) AS TotalCC FROM " + Usuariooracle + ".RateioCCTmp GROUP BY CCusto"
                            Set TblConsTot = AbreTabela.SqlSELECT(SQL)
                            If Not (TblConsTot.EOF) Then
                                TotalPer = 100
                                Saldo = Total
                                TblConsTot.MoveFirst
                                While Not (TblConsTot.EOF)
                                    '********************************************************************************************
                                    Sequencia = MFormat(Sequencia + 1, "#####")
                                    '********************************************************************************************
                                    CCusto = TblConsTot("CCusto")
                                    '********************************************************************************************
                                    If MVal(Sequencia) = MVal(ItemCCusto) Then
                                        ValorBase = Saldo
                                    Else
                                        ValorBase = Int(Total * (TblConsTot("TotalCC") / TotalCCusto) * 100)
                                        ValorBase = ValorBase / 100
                                        Saldo = Saldo - ValorBase
                                    End If
                                    If ValorBase > 0 Then
                                        '****************************************************************************************
                                        SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
                                        SQL = SQL + "Registro" + ", " + Chr(13)
                                        SQL = SQL + "Empresa" + ", " + Chr(13)
                                        SQL = SQL + "Sequencia" + ", " + Chr(13)
                                        SQL = SQL + "CCusto" + ", " + Chr(13)
                                        SQL = SQL + "Valor" + ", " + Chr(13)
                                        SQL = SQL + "DC" + ") " + Chr(13)
                                        SQL = SQL + "VALUES ( " + Chr(13)
                                        SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
                                        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
                                        SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
                                        SQL = SQL + MSqlStr(CCusto) + ", " + Chr(13)                            'CCusto
                                        SQL = SQL + MSqlNum(ValorBase) + ", " + Chr(13)                         'Valor
                                        SQL = SQL + MSqlStr("C") + ") " + Chr(13)                               'DC
                                        AbreTabela.SqlSELECT (SQL)
                                        '****************************************************************************************
                                        TotalCredito = TotalCredito + ValorBase
                                        '****************************************************************************************
                                    End If
                                    TblConsTot.MoveNext
                                Wend
                            End If
                            Set TblConsTot = Nothing
                            If TotalCredito > 0 Then
                                '****************************************************************************************************
                                Sequencia = MFormat(Sequencia + 1, "#####")
                                '****************************************************************************************************
                                SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
                                SQL = SQL + "Registro" + ", " + Chr(13)
                                SQL = SQL + "Empresa" + ", " + Chr(13)
                                SQL = SQL + "Sequencia" + ", " + Chr(13)
                                SQL = SQL + "CCusto" + ", " + Chr(13)
                                SQL = SQL + "Valor" + ", " + Chr(13)
                                SQL = SQL + "DC" + ") " + Chr(13)
                                SQL = SQL + "VALUES ( " + Chr(13)
                                SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
                                SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
                                SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
                                If Opt(312).Value = True Then
                                    SQL = SQL + MSqlStr(CCustoEmpresa) + ", " + Chr(13)                 'CCusto
                                Else
                                    SQL = SQL + MSqlStr("00000") + ", " + Chr(13)                       'CCusto
                                End If
                                SQL = SQL + MSqlNum(Total) + ", " + Chr(13)                             'Valor
                                SQL = SQL + MSqlStr("D") + ") " + Chr(13)                               'DC
                                AbreTabela.SqlSELECT (SQL)
                            End If
                            '****************************************************************************************************
                            Sequencia = MFormat(Sequencia + 1, "#####")
                            '****************************************************************************************************
                            SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
                            SQL = SQL + "Registro" + ", " + Chr(13)
                            SQL = SQL + "Empresa" + ", " + Chr(13)
                            SQL = SQL + "Sequencia" + ", " + Chr(13)
                            SQL = SQL + "CCusto" + ", " + Chr(13)
                            SQL = SQL + "Valor" + ", " + Chr(13)
                            SQL = SQL + "DC" + ") " + Chr(13)
                            SQL = SQL + "VALUES ( " + Chr(13)
                            SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
                            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
                            SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
                            If Opt(312).Value = True Then
                                SQL = SQL + MSqlStr(CCustoEmpresa) + ", " + Chr(13)                 'CCusto
                            Else
                                SQL = SQL + MSqlStr("00000") + ", " + Chr(13)                       'CCusto
                            End If
                            SQL = SQL + MSqlNum(Total) + ", " + Chr(13)                             'Valor
                            SQL = SQL + MSqlStr("D") + ") " + Chr(13)                               'DC
                            AbreTabela.SqlSELECT (SQL)
                        End If
                    End If
                    TblConsApl.MoveNext
                Wend
            End If
            Set TblConsApl = Nothing
            '********************************************************************************************************************
            '************************************* PIS **************************************************************************
            '********************************************************************************************************************
            SQL = " SELECT COUNT(*) FROM " + Usuariooracle + ".RateioTmp"
            Set TblConsApl = AbreTabela.SqlSELECT(SQL)
            If TblConsApl(0) > 0 Then
                '****************************************************************************************************************
                Me.Caption = Tit + "  INCLUINDO PIS ..."
                '****************************************************************************************************************
                SQL = " SELECT MIN(TipoMovimento) AS TipoMovimento " + Chr(13)
                SQL = SQL + " FROM " + Usuariooracle + ".RateioTmp" + Chr(13)
                Set TblConsApl = AbreTabela.SqlSELECT(SQL)
                TipoMovimentoBase = TblConsApl(0)
                Set TblConsApl = Nothing
                '****************************************************************************************************************
                '********************************* TIPO DE MOVIMENTO FISCAL *****************************************************
                '****************************************************************************************************************
                SQL = "SELECT Nome, Contabilidade, Debite, Credite, Icms, Pis, Cofins, Pis, Irrf , Inss,Codigo FROM CadTipoMovimento " + Chr(13)
                SQL = SQL + " WHERE Codigo = " + MSqlStr(TipoMovimentoBase) + Chr(13)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                ContabilLancamento = TblCons("Contabilidade"): ContabilTipoCodigo = TblCons("Codigo")
                Contabilidade = "": If Not (IsNull(TblCons("Contabilidade"))) Then Contabilidade = TblCons("Contabilidade")
                Debite = "0000000000000": If Not (IsNull(TblCons("Debite"))) Then Debite = TblCons("Debite")
                Credite = "0000000000000": If Not (IsNull(TblCons("Credite"))) Then Credite = TblCons("Credite")
                Historico = "": If Not (IsNull(TblCons("Nome"))) Then Historico = Trim(TblCons("Nome"))
                Pis = "": If Not (IsNull(TblCons("Pis"))) Then Pis = Trim(TblCons("Pis"))
                Set TblCons = Nothing
                '****************************************************************************************************************
                TipoMovimento = Pis
                '****************************************************************************************************************
                If Val(Pis) <> 0 And EmpresaSimples = False Then
                    SQL = "SELECT SUM(ROUND(LivPisCofinsPedido.PisBase,2)) AS PisBase,SUM(ROUND(LivPisCofinsPedido.Tributado,2)) AS PisTributado, SUM(ROUND(LivPisCofinsPedido.PisImposto,2)) AS PisImposto FROM LivPisCofinsPedido " + Chr(13)
                    SQL = SQL + " WHERE LivPisCofinsPedido.Pedido  IN (SELECT Registro FROM " + Usuariooracle + ".RateioTmp)" + Chr(13)
                    Set TblConsTmp = AbreTabela.SqlSELECT(SQL)
                    If Not (TblConsTmp.EOF) Then
                        '********************************************************************************************************
                        PisBase = MVal(TblConsTmp("PisBase"))
                        PisTributado = MVal(TblConsTmp("PisTributado"))
                        PisImposto = MVal(MFormat(TblConsTmp("PisImposto"), "99999999999999#,##"))
                        Set TblConsTmp = Nothing
                        '********************************************************************************************************
                        If PisImposto > 0 Then
                            SQL = "SELECT Nome, Debite, Credite,Contabilidade ,Codigo FROM CadTipoMovimento "
                            SQL = SQL + " WHERE Codigo = " + AspTip + TipoMovimento + AspTip
                            Set TblConsTmp = AbreTabela.SqlSELECT(SQL)
                            If Not (TblConsTmp.EOF) Then
                                ContabilLancamento = TblConsTmp("Contabilidade"): ContabilTipoCodigo = TblConsTmp("Codigo")
                                Debite = "0000000000000": If Not (IsNull(TblConsTmp("Debite"))) Then Debite = TblConsTmp("Debite")
                                Credite = "0000000000000": If Not (IsNull(TblConsTmp("Credite"))) Then Credite = TblConsTmp("Credite")
                                Historico = "": If Not (IsNull(TblConsTmp("Nome"))) Then Historico = Trim(TblConsTmp("Nome"))
                                MascTip = "9999.99#,##": MascCpo = PisBase: Mascara:  BaseCont = Trim(MascRet)
                                MascTip = "9999.99#,##": MascCpo = PisTributado: Mascara: BaseCalc = Trim(MascRet)
                                Historico = Historico + " VR.CONTABIL:" + BaseCont + " VR.TRIBUTADO:" + BaseCalc
                                Valor = MVal(Int(PisImposto * 100 + 0.5) / 100)
                                Lote = Left(TxtLote, 3) + TipoMovimento
                                '************************************************************************************************
                                '***************** HISTORICO DO LANCAMENTO ******************************************************
                                '************************************************************************************************
                                HistLcto = Historico + " " + HisEmpresa
                                '************************************************************************************************
                                FezLancamento = False
                                GoSub Lancamento
                                '************************************************************************************************
                                If FezLancamento = True Then
                                    '********************************************************************************************
                                    SQL = " SELECT " + Chr(13)
                                    SQL = SQL + " P.Registro AS RefReg," + Chr(13)
                                    SQL = SQL + " ROUND(R.PisImposto,2) AS Valor," + Chr(13)
                                    SQL = SQL + " ROUND(R.PisBase,2) AS ValorBasePis," + Chr(13)
                                    SQL = SQL + " ROUND(P.ValorContabil,2) AS ValorContabil," + Chr(13)
                                    SQL = SQL + " ROUND(R.Tributado,2) AS ValorTributado," + Chr(13)
                                    SQL = SQL + " P.Empresa AS EmprReg," + Chr(13)
                                    SQL = SQL + " P.Nota||'-'||P.Serie AS Documento," + Chr(13)
                                    SQL = SQL + " D.Codigo   AS RefCod," + Chr(13)
                                    SQL = SQL + " D.Nome     AS RefNom," + Chr(13)
                                    SQL = SQL + " D.CnpjCpf  AS RefCpf " + Chr(13)
                                    SQL = SQL + " FROM  VendaPedido P," + Chr(13)
                                    SQL = SQL + " " + TabelaDestinatario + " D," + Chr(13)
                                    SQL = SQL + " LivPisCofinsPedido R " + Chr(13)
                                    SQL = SQL + " WHERE P.Registro = R.Pedido" + Chr(13)
                                    SQL = SQL + " AND   R.Pedido  IN (SELECT Registro FROM " + Usuariooracle + ".RateioTmp)" + Chr(13)
                                    SQL = SQL + " AND   P.Destinatario = D.Codigo" + Chr(13)
                                    SQL = SQL + " AND   R.PisImposto > 0 " + Chr(13)
                                    SQL = SQL + " ORDER BY P.DataPedido,P.Serie,P.Nota,P.Registro"
                                    Set TblConsVinc = AbreTabela.SqlSELECT(SQL)
                                    If Not (TblConsVinc.EOF) Then
                                        '****************************************************************************************
                                        Sequencia = 0
                                        Total = 0
                                        '****************************************************************************************
                                        TblConsVinc.MoveFirst
                                        While Not (TblConsVinc.EOF)
                                            '************************************************************************************
                                            Sequencia = MFormat(Sequencia + 1, "#####")
                                            '************************************************************************************
                                            SQL = "INSERT INTO ContLancamentoVinculo (" + Chr(13)
                                            SQL = SQL + "Registro" + ", " + Chr(13)
                                            SQL = SQL + "Empresa" + ", " + Chr(13)
                                            SQL = SQL + "Sequencia" + ", " + Chr(13)
                                            SQL = SQL + "Tipo" + ", " + Chr(13)
                                            SQL = SQL + "RefReg" + ", " + Chr(13)
                                            SQL = SQL + "Valor" + ", " + Chr(13)
                                            SQL = SQL + "ValorDoc" + ", " + Chr(13)
                                            SQL = SQL + "EmprReg" + ", " + Chr(13)
                                            SQL = SQL + "Documento" + ", " + Chr(13)
                                            SQL = SQL + "RefCod" + ", " + Chr(13)
                                            SQL = SQL + "RefNom" + ", " + Chr(13)
                                            SQL = SQL + "RefCpf" + ", " + Chr(13)
                                            SQL = SQL + "RefAux" + ", " + Chr(13)
                                            SQL = SQL + "RefTipo" + ") " + Chr(13)
                                            SQL = SQL + "VALUES ( " + Chr(13)
                                            SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                                                                          'Registro
                                            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                                                                'Empresa
                                            SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                                                                            'Sequencia
                                            SQL = SQL + MSqlStr("63") + ", " + Chr(13)                                                                                 'Tipo
                                            SQL = SQL + MSqlStr(TblConsVinc("RefReg")) + ", " + Chr(13)                                                                'RefReg
                                            SQL = SQL + MSqlNum(TblConsVinc("Valor")) + ", " + Chr(13)                                                                 'Valor
                                            SQL = SQL + MSqlNum(TblConsVinc("ValorContabil")) + ", " + Chr(13)                                                         'ValorDoc
                                            SQL = SQL + MSqlStr(TblConsVinc("EmprReg")) + ", " + Chr(13)                                                               'EmprReg
                                            SQL = SQL + MSqlStr(TblConsVinc("Documento")) + ", " + Chr(13)                                                             'Documento
                                            SQL = SQL + MSqlStr(TblConsVinc("RefCod")) + ", " + Chr(13)                                                                'RefCod
                                            SQL = SQL + MSqlStr(TblConsVinc("RefNom")) + ", " + Chr(13)                                                                'RefNom
                                            SQL = SQL + MSqlStr(TblConsVinc("RefCpf")) + ", " + Chr(13)                                                                'RefCpf
                                            SQL = SQL + MSqlStr("VR.CONT:" + Trim(MFormat(TblConsVinc("ValorBasePis"), "999.999.99#,##") + " VR.TRIB:" + Trim(MFormat(TblConsVinc("ValorTributado"), "999.999.99#,##")))) + ","     'RefAux
                                            SQL = SQL + MSqlStr("") + ") " + Chr(13)                                                                                   'RefTipo
                                            AbreTabela.SqlSELECT (SQL)
                                            Total = Total + MVal(TblConsVinc("Valor"))
                                            TblConsVinc.MoveNext
                                        Wend
                                        Set TblConsVinc = Nothing
                                    End If
                                    '********************************************************************************************
                                    Sequencia = 0
                                    '********************************************************************************************
                                    SQL = " SELECT CCusto, SUM(Valor) AS TotalCC FROM " + Usuariooracle + ".RateioCCTmp GROUP BY CCusto"
                                    Set TblConsTot = AbreTabela.SqlSELECT(SQL)
                                    If Not (TblConsTot.EOF) Then
                                        TotalPer = 100
                                        Saldo = Total
                                        TblConsTot.MoveFirst
                                        While Not (TblConsTot.EOF)
                                            '************************************************************************************
                                            Sequencia = MFormat(Sequencia + 1, "#####")
                                            '************************************************************************************
                                            CCusto = TblConsTot("CCusto")
                                            '************************************************************************************
                                            If MVal(Sequencia) = MVal(ItemCCusto) Then
                                                ValorBase = Saldo
                                            Else
                                                ValorBase = Int(Total * (TblConsTot("TotalCC") / TotalCCusto) * 100)
                                                ValorBase = ValorBase / 100
                                                Saldo = Saldo - ValorBase
                                            End If
                                            If ValorBase > 0 Then
                                                '********************************************************************************
                                                SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
                                                SQL = SQL + "Registro" + ", " + Chr(13)
                                                SQL = SQL + "Empresa" + ", " + Chr(13)
                                                SQL = SQL + "Sequencia" + ", " + Chr(13)
                                                SQL = SQL + "CCusto" + ", " + Chr(13)
                                                SQL = SQL + "Valor" + ", " + Chr(13)
                                                SQL = SQL + "DC" + ") " + Chr(13)
                                                SQL = SQL + "VALUES ( " + Chr(13)
                                                SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
                                                SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
                                                SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
                                                SQL = SQL + MSqlStr(CCusto) + ", " + Chr(13)                            'CCusto
                                                SQL = SQL + MSqlNum(ValorBase) + ", " + Chr(13)                         'Valor
                                                SQL = SQL + MSqlStr("C") + ") " + Chr(13)                               'DC
                                                AbreTabela.SqlSELECT (SQL)
                                            End If
                                            TblConsTot.MoveNext
                                        Wend
                                    End If
                                    Set TblConsTot = Nothing
                                    '********************************************************************************************
                                    Sequencia = MFormat(Sequencia + 1, "#####")
                                    '********************************************************************************************
                                    SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
                                    SQL = SQL + "Registro" + ", " + Chr(13)
                                    SQL = SQL + "Empresa" + ", " + Chr(13)
                                    SQL = SQL + "Sequencia" + ", " + Chr(13)
                                    SQL = SQL + "CCusto" + ", " + Chr(13)
                                    SQL = SQL + "Valor" + ", " + Chr(13)
                                    SQL = SQL + "DC" + ") " + Chr(13)
                                    SQL = SQL + "VALUES ( " + Chr(13)
                                    SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
                                    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
                                    SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
                                    If Opt(312).Value = True Then
                                        SQL = SQL + MSqlStr(CCustoEmpresa) + ", " + Chr(13)                 'CCusto
                                    Else
                                        SQL = SQL + MSqlStr("00000") + ", " + Chr(13)                       'CCusto
                                    End If
                                    SQL = SQL + MSqlNum(Total) + ", " + Chr(13)                             'Valor
                                    SQL = SQL + MSqlStr("D") + ") " + Chr(13)                               'DC
                                    AbreTabela.SqlSELECT (SQL)
                                End If
                            End If
                            Set TblConsTmp = Nothing
                        End If
                    End If
                End If
                '****************************************************************************************************************
                '********************************* COFINS ***********************************************************************
                '****************************************************************************************************************
                Me.Caption = Tit + "  INCLUINDO COFINS ..."
                '****************************************************************************************************************
                SQL = " SELECT MIN(TipoMovimento) AS TipoMovimento " + Chr(13)
                SQL = SQL + " FROM " + Usuariooracle + ".RateioTmp" + Chr(13)
                Set TblConsApl = AbreTabela.SqlSELECT(SQL)
                TipoMovimentoBase = TblConsApl(0)
                Set TblConsApl = Nothing
                '****************************************************************************************************************
                '********************************* TIPO DE MOVIMENTO FISCAL *****************************************************
                '****************************************************************************************************************
                SQL = "SELECT Nome, Contabilidade, Debite, Credite, Icms, Cofins, Cofins, Cofins, Irrf , Inss,Codigo FROM CadTipoMovimento " + Chr(13)
                SQL = SQL + " WHERE Codigo = " + MSqlStr(TipoMovimentoBase) + Chr(13)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                ContabilLancamento = TblCons("Contabilidade"): ContabilTipoCodigo = TblCons("Codigo")
                Contabilidade = "": If Not (IsNull(TblCons("Contabilidade"))) Then Contabilidade = TblCons("Contabilidade")
                Debite = "0000000000000": If Not (IsNull(TblCons("Debite"))) Then Debite = TblCons("Debite")
                Credite = "0000000000000": If Not (IsNull(TblCons("Credite"))) Then Credite = TblCons("Credite")
                Historico = "": If Not (IsNull(TblCons("Nome"))) Then Historico = Trim(TblCons("Nome"))
                Cofins = "": If Not (IsNull(TblCons("Cofins"))) Then Cofins = Trim(TblCons("Cofins"))
                Set TblCons = Nothing
                '****************************************************************************************************************
                TipoMovimento = Cofins
                '****************************************************************************************************************
                If Val(Cofins) <> 0 And EmpresaSimples = False Then
                    SQL = "SELECT SUM(ROUND(LivPisCofinsPedido.CofinsBase,2)) AS CofinsBase,SUM(ROUND(LivPisCofinsPedido.Tributado,2)) AS CofinsTributado, SUM(ROUND(LivPisCofinsPedido.CofinsImposto,2)) AS CofinsImposto FROM LivPisCofinsPedido " + Chr(13)
                    SQL = SQL + " WHERE LivPisCofinsPedido.Pedido  IN (SELECT Registro FROM " + Usuariooracle + ".RateioTmp)" + Chr(13)
                    Set TblConsTmp = AbreTabela.SqlSELECT(SQL)
                    If Not (TblConsTmp.EOF) Then
                        '********************************************************************************************************
                        CofinsBase = MVal(TblConsTmp("CofinsBase"))
                        CofinsTributado = MVal(TblConsTmp("CofinsTributado"))
                        CofinsImposto = MVal(MFormat(TblConsTmp("CofinsImposto"), "99999999999999#,##"))
                        Set TblConsTmp = Nothing
                        '********************************************************************************************************
                        If CofinsImposto > 0 Then
                            SQL = "SELECT Nome, Debite, Credite,Contabilidade ,Codigo FROM CadTipoMovimento "
                            SQL = SQL + " WHERE Codigo = " + AspTip + TipoMovimento + AspTip
                            Set TblConsTmp = AbreTabela.SqlSELECT(SQL)
                            If Not (TblConsTmp.EOF) Then
                                ContabilLancamento = TblConsTmp("Contabilidade"): ContabilTipoCodigo = TblConsTmp("Codigo")
                                Debite = "0000000000000": If Not (IsNull(TblConsTmp("Debite"))) Then Debite = TblConsTmp("Debite")
                                Credite = "0000000000000": If Not (IsNull(TblConsTmp("Credite"))) Then Credite = TblConsTmp("Credite")
                                Historico = "": If Not (IsNull(TblConsTmp("Nome"))) Then Historico = Trim(TblConsTmp("Nome"))
                                MascTip = "9999.99#,##": MascCpo = CofinsBase: Mascara:  BaseCont = Trim(MascRet)
                                MascTip = "9999.99#,##": MascCpo = CofinsTributado: Mascara: BaseCalc = Trim(MascRet)
                                Historico = Historico + " VR.CONTABIL:" + BaseCont + " VR.TRIBUTADO:" + BaseCalc
                                Valor = MVal(Int(CofinsImposto * 100 + 0.5) / 100)
                                Lote = Left(TxtLote, 3) + TipoMovimento
                                '************************************************************************************************
                                '***************** HISTORICO DO LANCAMENTO ******************************************************
                                '************************************************************************************************
                                HistLcto = Historico + " " + HisEmpresa
                                '************************************************************************************************
                                FezLancamento = False
                                GoSub Lancamento
                                '************************************************************************************************
                                If FezLancamento = True Then
                                    '********************************************************************************************
                                    SQL = " SELECT " + Chr(13)
                                    SQL = SQL + " P.Registro AS RefReg," + Chr(13)
                                    SQL = SQL + " ROUND(R.CofinsImposto,2) AS Valor," + Chr(13)
                                    SQL = SQL + " ROUND(R.CofinsBase,2) AS ValorBaseCofins," + Chr(13)
                                    SQL = SQL + " ROUND(P.ValorContabil,2) AS ValorContabil," + Chr(13)
                                    SQL = SQL + " ROUND(R.Tributado,2) AS ValorTributado," + Chr(13)
                                    SQL = SQL + " P.Empresa AS EmprReg," + Chr(13)
                                    SQL = SQL + " P.Nota||'-'||P.Serie AS Documento," + Chr(13)
                                    SQL = SQL + " D.Codigo   AS RefCod," + Chr(13)
                                    SQL = SQL + " D.Nome     AS RefNom," + Chr(13)
                                    SQL = SQL + " D.CnpjCpf  AS RefCpf " + Chr(13)
                                    SQL = SQL + " FROM  VendaPedido P," + Chr(13)
                                    SQL = SQL + " " + TabelaDestinatario + " D," + Chr(13)
                                    SQL = SQL + " LivPisCofinsPedido R " + Chr(13)
                                    SQL = SQL + " WHERE P.Registro = R.Pedido" + Chr(13)
                                    SQL = SQL + " AND   R.Pedido  IN (SELECT Registro FROM " + Usuariooracle + ".RateioTmp)" + Chr(13)
                                    SQL = SQL + " AND   P.Destinatario = D.Codigo" + Chr(13)
                                    SQL = SQL + " AND   R.CofinsImposto > 0" + Chr(13)
                                    SQL = SQL + " ORDER BY P.DataPedido,P.Serie,P.Nota,P.Registro"
                                    Set TblConsVinc = AbreTabela.SqlSELECT(SQL)
                                    If Not (TblConsVinc.EOF) Then
                                        '****************************************************************************************
                                        Sequencia = 0
                                        Total = 0
                                        '****************************************************************************************
                                        TblConsVinc.MoveFirst
                                        While Not (TblConsVinc.EOF)
                                            '************************************************************************************
                                            Sequencia = MFormat(Sequencia + 1, "#####")
                                            '************************************************************************************
                                            SQL = "INSERT INTO ContLancamentoVinculo (" + Chr(13)
                                            SQL = SQL + "Registro" + ", " + Chr(13)
                                            SQL = SQL + "Empresa" + ", " + Chr(13)
                                            SQL = SQL + "Sequencia" + ", " + Chr(13)
                                            SQL = SQL + "Tipo" + ", " + Chr(13)
                                            SQL = SQL + "RefReg" + ", " + Chr(13)
                                            SQL = SQL + "Valor" + ", " + Chr(13)
                                            SQL = SQL + "ValorDoc" + ", " + Chr(13)
                                            SQL = SQL + "EmprReg" + ", " + Chr(13)
                                            SQL = SQL + "Documento" + ", " + Chr(13)
                                            SQL = SQL + "RefCod" + ", " + Chr(13)
                                            SQL = SQL + "RefNom" + ", " + Chr(13)
                                            SQL = SQL + "RefCpf" + ", " + Chr(13)
                                            SQL = SQL + "RefAux" + ", " + Chr(13)
                                            SQL = SQL + "RefTipo" + ") " + Chr(13)
                                            SQL = SQL + "VALUES ( " + Chr(13)
                                            SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                                                                          'Registro
                                            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                                                                'Empresa
                                            SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                                                                            'Sequencia
                                            SQL = SQL + MSqlStr("64") + ", " + Chr(13)                                                                                 'Tipo
                                            SQL = SQL + MSqlStr(TblConsVinc("RefReg")) + ", " + Chr(13)                                                                'RefReg
                                            SQL = SQL + MSqlNum(TblConsVinc("Valor")) + ", " + Chr(13)                                                                 'Valor
                                            SQL = SQL + MSqlNum(TblConsVinc("ValorContabil")) + ", " + Chr(13)                                                         'ValorDoc
                                            SQL = SQL + MSqlStr(TblConsVinc("EmprReg")) + ", " + Chr(13)                                                               'EmprReg
                                            SQL = SQL + MSqlStr(TblConsVinc("Documento")) + ", " + Chr(13)                                                             'Documento
                                            SQL = SQL + MSqlStr(TblConsVinc("RefCod")) + ", " + Chr(13)                                                                'RefCod
                                            SQL = SQL + MSqlStr(TblConsVinc("RefNom")) + ", " + Chr(13)                                                                'RefNom
                                            SQL = SQL + MSqlStr(TblConsVinc("RefCpf")) + ", " + Chr(13)                                                                'RefCpf
                                            SQL = SQL + MSqlStr("VR.CONT:" + Trim(MFormat(TblConsVinc("ValorBaseCofins"), "999.999.99#,##") + " VR.TRIB:" + Trim(MFormat(TblConsVinc("ValorTributado"), "999.999.99#,##")))) + ","     'RefAux
                                            SQL = SQL + MSqlStr("") + ") " + Chr(13)                                                                                   'RefTipo
                                            AbreTabela.SqlSELECT (SQL)
                                            Total = Total + MVal(TblConsVinc("Valor"))
                                            TblConsVinc.MoveNext
                                        Wend
                                        Set TblConsVinc = Nothing
                                    End If
                                    '********************************************************************************************
                                    Sequencia = 0
                                    '********************************************************************************************
                                    SQL = " SELECT CCusto, SUM(Valor) AS TotalCC FROM " + Usuariooracle + ".RateioCCTmp GROUP BY CCusto"
                                    Set TblConsTot = AbreTabela.SqlSELECT(SQL)
                                    If Not (TblConsTot.EOF) Then
                                        TotalPer = 100
                                        Saldo = Total
                                        TblConsTot.MoveFirst
                                        While Not (TblConsTot.EOF)
                                            '************************************************************************************
                                            Sequencia = MFormat(Sequencia + 1, "#####")
                                            '************************************************************************************
                                            CCusto = TblConsTot("CCusto")
                                            '************************************************************************************
                                            If MVal(Sequencia) = MVal(ItemCCusto) Then
                                                ValorBase = Saldo
                                            Else
                                                ValorBase = Int(Total * (TblConsTot("TotalCC") / TotalCCusto) * 100)
                                                ValorBase = ValorBase / 100
                                                Saldo = Saldo - ValorBase
                                            End If
                                            If ValorBase > 0 Then
                                                '********************************************************************************
                                                SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
                                                SQL = SQL + "Registro" + ", " + Chr(13)
                                                SQL = SQL + "Empresa" + ", " + Chr(13)
                                                SQL = SQL + "Sequencia" + ", " + Chr(13)
                                                SQL = SQL + "CCusto" + ", " + Chr(13)
                                                SQL = SQL + "Valor" + ", " + Chr(13)
                                                SQL = SQL + "DC" + ") " + Chr(13)
                                                SQL = SQL + "VALUES ( " + Chr(13)
                                                SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
                                                SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
                                                SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
                                                SQL = SQL + MSqlStr(CCusto) + ", " + Chr(13)                            'CCusto
                                                SQL = SQL + MSqlNum(ValorBase) + ", " + Chr(13)                         'Valor
                                                SQL = SQL + MSqlStr("C") + ") " + Chr(13)                               'DC
                                                AbreTabela.SqlSELECT (SQL)
                                            End If
                                            TblConsTot.MoveNext
                                        Wend
                                    End If
                                    Set TblConsTot = Nothing
                                    '********************************************************************************************
                                    Sequencia = MFormat(Sequencia + 1, "#####")
                                    '********************************************************************************************
                                    SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
                                    SQL = SQL + "Registro" + ", " + Chr(13)
                                    SQL = SQL + "Empresa" + ", " + Chr(13)
                                    SQL = SQL + "Sequencia" + ", " + Chr(13)
                                    SQL = SQL + "CCusto" + ", " + Chr(13)
                                    SQL = SQL + "Valor" + ", " + Chr(13)
                                    SQL = SQL + "DC" + ") " + Chr(13)
                                    SQL = SQL + "VALUES ( " + Chr(13)
                                    SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
                                    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
                                    SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
                                    If Opt(312).Value = True Then
                                        SQL = SQL + MSqlStr(CCustoEmpresa) + ", " + Chr(13)                 'CCusto
                                    Else
                                        SQL = SQL + MSqlStr("00000") + ", " + Chr(13)                       'CCusto
                                    End If
                                    SQL = SQL + MSqlNum(Total) + ", " + Chr(13)                             'Valor
                                    SQL = SQL + MSqlStr("D") + ") " + Chr(13)                               'DC
                                    AbreTabela.SqlSELECT (SQL)
                                End If
                            End If
                            Set TblConsTmp = Nothing
                        End If
                    End If
                End If
            End If
            Set TblConsApl = Nothing
            '********************************************************************************************************************
            '********************************************************************************************************************
            '********************************************************************************************************************
            TblConsAgrup.MoveNext
        Wend
        '************************************************************************************************************************
        Arquivo.CommitTrans
        '************************************************************************************************************************
    End If
    Set TblConsAgrup = Nothing
    '****************************************************************************************************************************
    Termometro.Visible = False
    Me.Caption = Titulo
    Screen.MousePointer = 0
    Close #1
    Close #2
    Exit Sub
Lancamento:
    If Valor < 0.01 Then Return
    If Val(Mid(Debite, 7, 5)) = 0 Or Val(Mid(Credite, 7, 5)) = 0 Then
        If ContabilTipoCodigo = "000" Then Return
        If ContabilLancamento = "X" Then
            Print #1, "TIPO : "; ContabilTipoCodigo; "/"; Right(Lote, 3); " ";
            MascTip = "#####-#": MascCpo = Debite: Mascara
            Print #1, "DEBITE  : "; MascRet; " ";
            MascTip = "#####-#": MascCpo = Credite: Mascara
            Print #1, "CREDITE : "; MascRet; " ";
            Print #1, "Debito ou Credito Zerado       ";
            Print #1, HistLcto
        Else
            Print #2, "TIPO : "; ContabilTipoCodigo; "/"; Right(Lote, 3); " ";
            MascTip = "#####-#": MascCpo = Debite: Mascara
            Print #2, "DEBITE  : "; MascRet; " ";
            MascTip = "#####-#": MascCpo = Credite: Mascara
            Print #2, "CREDITE : "; MascRet; " ";
            Print #2, "Debito ou Credito Zerado       ";
            Print #2, HistLcto
        End If
        Return
    End If
    '****************************************************************************************************************************
    ClassDebite = Debite
    ClassCredite = Credite
    '****************************************************************************************************************************
    SQL = "SELECT Redutor FROM ContPlano "
    SQL = SQL + " WHERE Classificacao = " + MSqlStr(Debite)
    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsOk = AbreTabela.SqlSELECT(SQL)
    If TblConsOk.EOF Then
        If ContabilTipoCodigo = "000" Then GoTo 1000
        If ContabilLancamento = "X" Then
            Print #1, "TIPO : "; ContabilTipoCodigo; "/"; Right(Lote, 3); " ";
            MascTip = "#####-#": MascCpo = Debite: Mascara
            Print #1, "DEBITE  : "; MascRet; " ";
            MascTip = "#####-#": MascCpo = Credite: Mascara
            Print #1, "CREDITE : "; MascRet; " ";
            Print #1, "Debito Não Cadastrado          ";
            Print #1, HistLcto
        Else
            Print #2, "TIPO : "; ContabilTipoCodigo; "/"; Right(Lote, 3); " ";
            MascTip = "#####-#": MascCpo = Debite: Mascara
            Print #2, "DEBITE  : "; MascRet; " ";
            MascTip = "#####-#": MascCpo = Credite: Mascara
            Print #2, "CREDITE : "; MascRet; " ";
            Print #2, "Debito Não Cadastrado          ";
            Print #2, HistLcto
        End If
        Set TblConsOk = Nothing
        GoTo 1000
    Else
        Debite = TblConsOk("Redutor")
    End If
    Set TblConsOk = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Redutor FROM ContPlano "
    SQL = SQL + " WHERE Classificacao = " + MSqlStr(Credite)
    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsOk = AbreTabela.SqlSELECT(SQL)
    If TblConsOk.EOF Then
        If ContabilTipoCodigo = "000" Then GoTo 1000
        If ContabilLancamento = "X" Then
            Print #1, "TIPO : "; ContabilTipoCodigo; "/"; Right(Lote, 3); " ";
            MascTip = "#####-#": MascCpo = Debite: Mascara
            Print #1, "DEBITE  : "; MascRet; " ";
            MascTip = "#####-#": MascCpo = Credite: Mascara
            Print #1, "CREDITE : "; MascRet; " ";
            Print #1, "Credito Não Cadastrado          ";
            Print #1, HistLcto
        Else
            Print #2, "TIPO : "; ContabilTipoCodigo; "/"; Right(Lote, 3); " ";
            MascTip = "#####-#": MascCpo = Debite: Mascara
            Print #2, "DEBITE  : "; MascRet; " ";
            MascTip = "#####-#": MascCpo = Credite: Mascara
            Print #2, "CREDITE : "; MascRet; " ";
            Print #2, "Credito Não Cadastrado          ";
            Print #2, HistLcto
        End If
        Set TblConsOk = Nothing
        GoTo 1000
    Else
        Credite = TblConsOk("Redutor")
    End If
    Set TblConsOk = Nothing
    '****************************************************************************************************************************
    '********************************************* LANCAMENTO *******************************************************************
    '****************************************************************************************************************************
    RegContabil = PFormat(RegContabil + 1, "{##########}")
    '****************************************************************************************************************************
    SQL = "INSERT INTO ContLancamento (" + Chr(13)
    SQL = SQL + "Empresa ," + Chr(13)
    SQL = SQL + "Registro ," + Chr(13)
    SQL = SQL + "TipoMovimento ," + Chr(13)
    SQL = SQL + "Data ," + Chr(13)
    SQL = SQL + "Lote ," + Chr(13)
    SQL = SQL + "Debite ," + Chr(13)
    SQL = SQL + "Credite ," + Chr(13)
    SQL = SQL + "HistoricoCodigo ," + Chr(13)
    SQL = SQL + "Historico ," + Chr(13)
    SQL = SQL + "Valor ," + Chr(13)
    SQL = SQL + "Efetivado ," + Chr(13)
    SQL = SQL + "Vinculado ," + Chr(13)
    SQL = SQL + "Rateio)" + Chr(13)
    SQL = SQL + "VALUES (" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlStr(RegContabil) + " ," + Chr(13)
    SQL = SQL + AspTip + TipoMovimento + AspTip + " ," + Chr(13)
    SQL = SQL + MSqlDat(DataLcto) + " ," + Chr(13)
    SQL = SQL + MSqlStr(Lote) + " ," + Chr(13)
    SQL = SQL + MSqlStr(Debite) + " ," + Chr(13)
    SQL = SQL + MSqlStr(Credite) + " ," + Chr(13)
    SQL = SQL + MSqlStr("0000") + " ," + Chr(13)
    SQL = SQL + MSqlStr(HistLcto) + " , " + Chr(13)
    SQL = SQL + AspTip + MStr(Round(Valor, 2)) + AspTip + " ," + Chr(13)
    SQL = SQL + " NULL" + " ," + Chr(13)
    SQL = SQL + MSqlStr("6") + " ," + Chr(13)
    SQL = SQL + " NULL" + " )"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    FezLancamento = True
    '****************************************************************************************************************************
1000
    Return
End Sub
Private Sub Ecfs()
    '****************************************************************************************************************************
    Sistema = "ECF"
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "SELECT COUNT(*) FROM " + Chr(13)
    SQL = SQL + " VendaEcf " + Chr(13)
    SQL = SQL + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "Empresa") + Chr(13)
    SQL = SQL + " AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + " AND   ValorContabil > " + MSqlNum(0) + Chr(13)
    SQL = SQL + " AND   Ecf IS NOT NULL" + Chr(13)
    SQL = SQL + " AND   Ecf <='50'" + Chr(13)
    SQL = SQL + " AND   Inicial IS NOT NULL " + Chr(13)
    SQL = SQL + " AND   GerencialOk IS NULL " + Chr(13)
    SQL = SQL + " AND   NVL(RegContabil,'0000000000') = '0000000000'" + Chr(13)
  ' SQL = SQL + " AND REGISTRO ='03002886'"                         'TESTE
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If TblCons(0) <> 0 Then
        Termometro.Visible = True
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = TblCons(0)
    Else
        Me.Hide
        MsgBox "Não existe Lançamentos para serem efetivados", vbExclamation, "Atenção ..."
        Me.Show
        Screen.MousePointer = 0
        Exit Sub
    End If
    '****************************************************************************************************************************
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + Usuariooracle + ".RateioTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "CREATE TABLE " + Usuariooracle + ".RateioTmp" + Chr(13)
    SQL = SQL + " (" + Chr(13)
    SQL = SQL + "  Registro           VARCHAR2(8)," + Chr(13)
    SQL = SQL + "  TipoMovimento      VARCHAR2(3)," + Chr(13)
    SQL = SQL + "  ValorContabil      NUMBER(16,2)," + Chr(13)
    SQL = SQL + "  BaseIcms           NUMBER(16,2)," + Chr(13)
    SQL = SQL + "  Icms               NUMBER(16,2)," + Chr(13)
    SQL = SQL + "  BaseIpi            NUMBER(16,2)," + Chr(13)
    SQL = SQL + "  Ipi                NUMBER(16,2)" + Chr(13)
    SQL = SQL + " )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "CREATE INDEX Registro ON " + Usuariooracle + ".RateioTmp (Registro,TipoMovimento)"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "CREATE INDEX TipoMovimento ON " + Usuariooracle + ".RateioTmp (Empresa,TipoMovimento)"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + Usuariooracle + ".RateioCCTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "CREATE TABLE " + Usuariooracle + ".RateioCCTmp" + Chr(13)
    SQL = SQL + " (" + Chr(13)
    SQL = SQL + "  Empresa            VARCHAR2(2)," + Chr(13)
    SQL = SQL + "  Setor              VARCHAR2(3)," + Chr(13)
    SQL = SQL + "  CCusto             VARCHAR2(5)," + Chr(13)
    SQL = SQL + "  Valor              NUMBER(16,2)" + Chr(13)
    SQL = SQL + " )"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "CREATE INDEX ESC ON " + Usuariooracle + ".RateioTmp (Empresa,Setor,CCusto)"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "CREATE INDEX ECS ON " + Usuariooracle + ".RateioTmp (Empresa,CCusto,Setor)"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "CREATE INDEX SEC ON " + Usuariooracle + ".RateioTmp (Setor,Empresa,Empresa)"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "CREATE INDEX SCE ON " + Usuariooracle + ".RateioTmp (Setor,CCusto,Empresa)"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "CREATE INDEX CES ON " + Usuariooracle + ".RateioTmp (CCusto,Empresa,Setor)"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "CREATE INDEX CSE ON " + Usuariooracle + ".RateioTmp (CCusto,Setor,Empresa)"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    
    '****************************************************************************************************************************
    HisEmpresa = ""
    If Opt(321).Value = True Then
        HisEmpresa = "EMPRESAS:" + PLstSel("T", ListaEmpresaSelecionado, 2, "L", False) + " "
    End If
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " P.Data AS Data"
    SQL = SQL + " FROM VendaEcf P" + Chr(13)
    SQL = SQL + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "P.Empresa") + Chr(13)
    SQL = SQL + " AND   P.Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + " AND   P.ValorContabil > " + MSqlNum(0) + Chr(13)
    SQL = SQL + " AND   Ecf IS NOT NULL" + Chr(13)
    SQL = SQL + " AND   P.Ecf <='50'" + Chr(13)
    SQL = SQL + " AND   P.Inicial IS NOT NULL " + Chr(13)
    SQL = SQL + " AND   P.GerencialOk IS NULL " + Chr(13)
    SQL = SQL + " AND   NVL(P.RegContabil,'0000000000') = '0000000000'" + Chr(13)
  ' SQL = SQL + " AND   P.REGISTRO ='03002886'"                                  'TESTE
    SQL = SQL + " GROUP BY P.Data"
    Set TblConsAgrup = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsAgrup.EOF) Then
        TblConsAgrup.MoveFirst
        '************************************************************************************************************************
        Arquivo.BeginTrans
        '************************************************************************************************************************
        '************************************************************************************************************************
        '***************************************** APLICACOES *******************************************************************
        '************************************************************************************************************************
        While Not (TblConsAgrup.EOF)
            '********************************************************************************************************************
            SQL = " TRUNCATE TABLE " + Usuariooracle + ".RateioTmp"
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = "SELECT " + Chr(13)
            SQL = SQL + " P.Registro," + Chr(13)
            SQL = SQL + " P.Data AS Data" + Chr(13)
            SQL = SQL + " FROM VendaEcf P" + Chr(13)
            SQL = SQL + PLstSel("W", ListaEmpresaSelecionado, 2, "L", False, "P.Empresa") + Chr(13)
            SQL = SQL + " AND   P.Data = " + MSqlDat(TblConsAgrup("Data")) + Chr(13)
            SQL = SQL + " AND   P.ValorContabil > " + MSqlNum(0) + Chr(13)
            SQL = SQL + " AND   P.Ecf IS NOT NULL" + Chr(13)
            SQL = SQL + " AND   P.Inicial IS NOT NULL " + Chr(13)
            SQL = SQL + " AND   P.GerencialOk IS NULL " + Chr(13)
            SQL = SQL + " AND   NVL(P.RegContabil,'0000000000') = '0000000000'" + Chr(13)
           'SQL = SQL + " AND   P.REGISTRO ='03002886'"                                   'TESTE
            SQL = SQL + " ORDER BY P.Data,P.Inicial,P.Registro"
            '********************************************************************************************************************
            Set TblConsEcf = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsEcf.EOF) Then
                TblConsEcf.MoveFirst
                '********************************* DATA DO LANCAMENTO ***********************************************************
                DataBase = TblConsEcf("Data")
                If Opt(301).Value = True Then DataLcto = TblConsEcf("Data")
                If Opt(302).Value = True Then DataLcto = MDataUlt(TblWorkEmp("Data"))
                '****************************************************************************************************************
                While Not (TblConsEcf.EOF)
                    '************************************************************************************************************
                    Me.Caption = "CARREGANDO ECF : " + Format(TblConsEcf("Data"), "DD/MM/YYYY") + "  " + TblConsEcf("Registro")
                    Tit = Me.Caption + " "
                    '************************************************************************************************************
                    Termometro.Value = Termometro.Value + 1: DoEvents
                    '************************************************************************************************************
                    '***************************** APLICACOES *******************************************************************
                    '************************************************************************************************************
                    SQL = "SELECT COUNT(*) FROM VendaEcfFiscais" + Chr(13)
                    SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsEcf("Registro"))
                    Set TblConsTp = AbreTabela.SqlSELECT(SQL)
                    If TblConsTp(0) <> 0 Then
                        SQL = " INSERT INTO " + Usuariooracle + ".RateioTmp" + Chr(13)
                        SQL = SQL + " SELECT " + Chr(13)
                        SQL = SQL + " Registro," + Chr(13)
                        SQL = SQL + " TipoMovimento," + Chr(13)
                        'SQL = SQL + " (IcmsBase + IcmsIsento + IcmsOutras + IcmsSt + IpiCredito) AS ValorContabil," + Chr(13)
                        SQL = SQL + " (IcmsBase + IcmsIsento +  IcmsOutras + IpiCredito) AS ValorContabil," + Chr(13)
                        SQL = SQL + " (IcmsBase) AS BaseIcms," + Chr(13)
                        SQL = SQL + " (IcmsImposto) AS Icms," + Chr(13)
                        SQL = SQL + " (IpiBase) AS BaseIpi," + Chr(13)
                        SQL = SQL + " (IpiImposto) AS Ipi" + Chr(13)
                        SQL = SQL + " FROM VendaEcfFiscais" + Chr(13)
                        SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsEcf("Registro")) + Chr(13)
                        AbreTabela.SqlSELECT (SQL)
                    Else
                        SQL = " INSERT INTO " + Usuariooracle + ".RateioTmp" + Chr(13)
                        SQL = SQL + " SELECT " + Chr(13)
                        SQL = SQL + " Registro," + Chr(13)
                        SQL = SQL + " TipoMovimento," + Chr(13)
                        SQL = SQL + " ValorContabil," + Chr(13)
                        SQL = SQL + " BaseIcms," + Chr(13)
                        SQL = SQL + " Icms," + Chr(13)
                        SQL = SQL + " BaseIpi," + Chr(13)
                        SQL = SQL + " Ipi" + Chr(13)
                        SQL = SQL + " FROM VendaEcf" + Chr(13)
                        SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsEcf("Registro"))
                        AbreTabela.SqlSELECT (SQL)
                    End If
                    Set TblConsTp = Nothing
                    TblConsEcf.MoveNext
                Wend
            End If
            Set TblConsEcf = Nothing
            '********************************************************************************************************************
            SQL = "ANALYZE TABLE " + Usuariooracle + ".RateioTmp ESTIMATE STATISTICS SAMPLE 15 PERCENT"
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            '************************************* PRINCIPAL ********************************************************************
            '********************************************************************************************************************
            SQL = " SELECT TipoMovimento," + Chr(13)
            SQL = SQL + " SUM(ValorContabil) AS ValorContabil" + Chr(13)
            SQL = SQL + " FROM " + Usuariooracle + ".RateioTmp" + Chr(13)
            SQL = SQL + " GROUP BY TipoMovimento"
            Set TblConsApl = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsApl.EOF) Then
                TblConsApl.MoveFirst
                While Not (TblConsApl.EOF)
                    TipoMovimento = TblConsApl("TipoMovimento")
                    ValorContabil = TblConsApl("ValorContabil")
                    '************************************************************************************************************
                    '***************************** TIPO DE MOVIMENTO FISCAL *****************************************************
                    '************************************************************************************************************
                    SQL = "SELECT Nome, Contabilidade, Debite, Credite, Icms, Pis, Cofins, Ipi, Irrf , Inss,Codigo FROM CadTipoMovimento " + Chr(13)
                    SQL = SQL + " WHERE Codigo = " + MSqlStr(TipoMovimento) + Chr(13)
                    Set TblCons = AbreTabela.SqlSELECT(SQL)
                    ContabilLancamento = TblCons("Contabilidade"): ContabilTipoCodigo = TblCons("Codigo")
                    Contabilidade = "": If Not (IsNull(TblCons("Contabilidade"))) Then Contabilidade = TblCons("Contabilidade")
                    Debite = "0000000000000": If Not (IsNull(TblCons("Debite"))) Then Debite = TblCons("Debite")
                    Credite = "0000000000000": If Not (IsNull(TblCons("Credite"))) Then Credite = TblCons("Credite")
                    Historico = "": If Not (IsNull(TblCons("Nome"))) Then Historico = Trim(TblCons("Nome"))
                    Set TblCons = Nothing
                    '************************************************************************************************************
                    If EmpresaSimples = True Then Icms = "": Pis = "": Cofins = ""
                    '************************************************************************************************************
                    '***************************** LOTE DO LANCAMENTO ***********************************************************
                    '************************************************************************************************************
                    Lote = Left(TxtLote, 3) + TipoMovimento
                    '************************************************************************************************************
                    '***************************** HISTORICO DO LANCAMENTO ******************************************************
                    '************************************************************************************************************
                    HistLcto = Historico + " CONFORME DOCUMENTOS EMITIDOS EM " + Format(DataBase, "DD/MM/YY") + " " + HisEmpresa
                    '************************************************************************************************************
                    '***************************** VALOR DO LANCAMENTO **********************************************************
                    '************************************************************************************************************
                    Valor = MVal(ValorContabil)
                    '************************************************************************************************************
                    FezLancamento = False
                    GoSub Lancamento
                    '************************************************************************************************************
                    If FezLancamento = True Then
                        '********************************************************************************************************
                        Me.Caption = Tit + "  SELECIONANDO VÍNCULOS ..."
                        '********************************************************************************************************
                        SQL = " SELECT " + Chr(13)
                        SQL = SQL + " P.Registro AS RefReg," + Chr(13)
                        SQL = SQL + " R.ValorContabil AS Valor," + Chr(13)
                        SQL = SQL + " P.ValorContabil AS ValorContabil," + Chr(13)
                        SQL = SQL + " P.Empresa AS EmprReg," + Chr(13)
                        SQL = SQL + " P.Inicial||'/'||P.Final AS Documento," + Chr(13)
                        SQL = SQL + " P.Empresa  AS RefCod," + Chr(13)
                        SQL = SQL + " T.Nome     AS RefAux " + Chr(13)
                        SQL = SQL + " FROM  VendaEcf P," + Chr(13)
                        SQL = SQL + " CadTipoMovimento T," + Chr(13)
                        SQL = SQL + Usuariooracle + ".RateioTmp R " + Chr(13)
                        SQL = SQL + " WHERE P.TipoMovimento = T.Codigo" + Chr(13)
                        SQL = SQL + " AND   P.Registro = R.Registro" + Chr(13)
                        SQL = SQL + " AND   R.TipoMovimento = " + MSqlStr(TipoMovimento) + Chr(13)
                        SQL = SQL + " ORDER BY P.Data,P.Inicial,P.Registro"
                        Set TblConsVinc = AbreTabela.SqlSELECT(SQL)
                        If Not (TblConsVinc.EOF) Then
                            '****************************************************************************************************
                            Sequencia = 0
                            Total = 0
                            '****************************************************************************************************
                            TblConsVinc.MoveFirst
                            While Not (TblConsVinc.EOF)
                                '************************************************************************************************
                                Sequencia = MFormat(Sequencia + 1, "#####")
                                '************************************************************************************************
                                Me.Caption = Tit + "  INCLUINDO VÍNCULOS ...   " + Sequencia
                                '************************************************************************************************
                                SQL = "INSERT INTO ContLancamentoVinculo (" + Chr(13)
                                SQL = SQL + "Registro" + ", " + Chr(13)
                                SQL = SQL + "Empresa" + ", " + Chr(13)
                                SQL = SQL + "Sequencia" + ", " + Chr(13)
                                SQL = SQL + "Tipo" + ", " + Chr(13)
                                SQL = SQL + "RefReg" + ", " + Chr(13)
                                SQL = SQL + "Valor" + ", " + Chr(13)
                                SQL = SQL + "ValorDoc" + ", " + Chr(13)
                                SQL = SQL + "EmprReg" + ", " + Chr(13)
                                SQL = SQL + "Documento" + ", " + Chr(13)
                                SQL = SQL + "RefCod" + ", " + Chr(13)
                                SQL = SQL + "RefNom" + ", " + Chr(13)
                                SQL = SQL + "RefCpf" + ", " + Chr(13)
                                SQL = SQL + "RefAux" + ", " + Chr(13)
                                SQL = SQL + "RefTipo" + ") " + Chr(13)
                                SQL = SQL + "VALUES ( " + Chr(13)
                                SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                                                                          'Registro
                                SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                                                                'Empresa
                                SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                                                                            'Sequencia
                                SQL = SQL + MSqlStr("70") + ", " + Chr(13)                                                                                 'Tipo
                                SQL = SQL + MSqlStr(TblConsVinc("RefReg")) + ", " + Chr(13)                                                                'RefReg
                                SQL = SQL + MSqlNum(TblConsVinc("Valor")) + ", " + Chr(13)                                                                 'Valor
                                SQL = SQL + MSqlNum(TblConsVinc("ValorContabil")) + ", " + Chr(13)                                                         'ValorDoc
                                SQL = SQL + MSqlStr(TblConsVinc("EmprReg")) + ", " + Chr(13)                                                               'EmprReg
                                SQL = SQL + MSqlStr(TblConsVinc("Documento")) + ", " + Chr(13)                                                             'Documento
                                SQL = SQL + MSqlStr("00001-9") + ", " + Chr(13)                                                                            'RefCod
                                SQL = SQL + MSqlStr("CONSUMIDOR") + ", " + Chr(13)                                                                         'RefNom
                                SQL = SQL + MSqlStr("00.000.000-00") + ", " + Chr(13)                                                                      'RefCpf
                                SQL = SQL + MSqlStr(TblConsVinc("RefAux") + " VR:" + Trim(MFormat(TblConsVinc("ValorContabil"), "999.999.99#,##"))) + ","  'RefAux
                                SQL = SQL + MSqlStr("") + ") " + Chr(13)                                                                                   'RefTipo
                                AbreTabela.SqlSELECT (SQL)
                                Total = Total + MVal(TblConsVinc("Valor"))
                                TblConsVinc.MoveNext
                            Wend
                        End If
                        Set TblConsVinc = Nothing
                        '********************************************************************************************************
                        '************************* REGISTRO CONTABIL OK *********************************************************
                        '********************************************************************************************************
                        Me.Caption = Tit + "  AJUSTANDO O REGCONTABIL NO VENDAECF ..."
                        '********************************************************************************************************
                        SQL = "UPDATE VendaEcf SET " + Chr(13)
                        SQL = SQL + " RegContabil = " + MSqlStr(RegContabil) + Chr(13)
                        SQL = SQL + " WHERE Registro IN (" + Chr(13)
                        SQL = SQL + "                   SELECT RefReg FROM ContLancamentoVinculo " + Chr(13)
                        SQL = SQL + "                   WHERE Registro = " + MSqlStr(RegContabil) + Chr(13)
                        SQL = SQL + "                   )" + Chr(13)
                        AbreTabela.SqlSELECT (SQL)
                        '********************************************************************************************************
                        '************************* RATEIO C.CUSTO POR SETOR *****************************************************
                        '********************************************************************************************************
                        Me.Caption = Tit + "  RATEIO DE C.CUSTO ..."
                        '********************************************************************************************************
                        SQL = " TRUNCATE TABLE " + Usuariooracle + ".RateioCCTmp" + Chr(13)
                        AbreTabela.SqlSELECT (SQL)
                        '********************************************************************************************************
                        If Opt(312).Value = False Then
                            SQL = " INSERT INTO " + Usuariooracle + ".RateioCCTmp" + Chr(13)
                            SQL = SQL + " SELECT" + Chr(13)
                            SQL = SQL + " C.Origem," + Chr(13)
                            SQL = SQL + " P.Setor," + Chr(13)
                            If Opt(311).Value = True Or Opt(314).Value = True Then
                                SQL = SQL + " C.CCusto," + Chr(13)
                            End If
                            If Opt(313).Value = True Then
                                SQL = SQL + " '00000'," + Chr(13)
                            End If
                            SQL = SQL + " SUM (V.Total)" + Chr(13)
                            SQL = SQL + " FROM" + Chr(13)
                            SQL = SQL + " VendaEcfProd V," + Chr(13)
                            SQL = SQL + " CadProduto P," + Chr(13)
                            SQL = SQL + " ContSetor C," + Chr(13)
                            SQL = SQL + Usuariooracle + ".RateioTmp R" + Chr(13)
                            SQL = SQL + " WHERE V.Produto = P.Codigo" + Chr(13)
                            SQL = SQL + " AND   V.Registro = R.Registro" + Chr(13)
                            SQL = SQL + " AND   SUBSTR(V.Registro, 1, 2) = C.Origem" + Chr(13)
                            SQL = SQL + " AND   P.Setor=C.Setor" + Chr(13)
                            SQL = SQL + " AND   R.TipoMovimento = " + MSqlStr(TipoMovimento) + Chr(13)
                            SQL = SQL + " GROUP BY C.Origem,P.Setor,"
                            If Opt(311).Value = True Or Opt(314).Value = True Then
                                SQL = SQL + " C.CCusto" + Chr(13)
                            End If
                            If Opt(313).Value = True Then
                                SQL = SQL + " '00000'" + Chr(13)
                            End If
                        Else
                            SQL = " INSERT INTO " + Usuariooracle + ".RateioCCTmp" + Chr(13)
                            SQL = SQL + " SELECT" + Chr(13)
                            SQL = SQL + " SUBSTR(V.Registro,1,2) AS Empresa," + Chr(13)
                            SQL = SQL + " '00' AS Setor," + Chr(13)
                            SQL = SQL + " '000'||SUBSTR(V.Registro,1,2) AS CCusto," + Chr(13)
                            SQL = SQL + " SUM (V.Total)" + Chr(13)
                            SQL = SQL + " FROM" + Chr(13)
                            SQL = SQL + " VendaEcfProd V," + Chr(13)
                            SQL = SQL + " CadProduto P," + Chr(13)
                            SQL = SQL + Usuariooracle + ".RateioTmp R" + Chr(13)
                            SQL = SQL + " WHERE V.Registro = R.Registro" + Chr(13)
                            SQL = SQL + " AND   R.TipoMovimento = " + MSqlStr(TipoMovimento) + Chr(13)
                            SQL = SQL + " GROUP BY SUBSTR(V.Registro,1,2),"
                            SQL = SQL + " '000'||SUBSTR(V.Registro,1,2)"
                        End If
                        AbreTabela.SqlSELECT (SQL)
                        '********************************************************************************************************
                        SQL = "ANALYZE TABLE " + Usuariooracle + ".RateioCCTmp ESTIMATE STATISTICS SAMPLE 15 PERCENT"
                        AbreTabela.SqlSELECT (SQL)
                        '********************************************************************************************************
                        SQL = " SELECT COUNT(*) AS Item,SUM(Total) AS Total FROM ("
                        SQL = SQL + " SELECT SUM(Valor) AS Total FROM " + Usuariooracle + ".RateioCCTmp GROUP BY CCusto)"
                        Set TblConsTot = AbreTabela.SqlSELECT(SQL)
                        ItemCCusto = TblConsTot("Item")
                        TotalCCusto = TblConsTot("Total")
                        Set TblConsTot = Nothing
                        '********************************************************************************************************
                        Sequencia = 0
                        '********************************************************************************************************
                        SQL = " SELECT CCusto, SUM(Valor) AS TotalCC FROM " + Usuariooracle + ".RateioCCTmp GROUP BY CCusto"
                        Set TblConsTot = AbreTabela.SqlSELECT(SQL)
                        If Not (TblConsTot.EOF) Then
                            TotalPer = 100
                            Saldo = Total
                            TblConsTot.MoveFirst
                            While Not (TblConsTot.EOF)
                                '************************************************************************************************
                                Sequencia = MFormat(Sequencia + 1, "#####")
                                '************************************************************************************************
                                Me.Caption = Tit + "  INCLUINDO RATEIO DE C.CUSTO ...   " + Sequencia
                                '************************************************************************************************
                                CCusto = TblConsTot("CCusto")
                                '************************************************************************************************
                                CCustoEmpresa = TblConsTot("CCusto")
                                '************************************************************************************************
                                If MVal(Sequencia) = MVal(ItemCCusto) Then
                                    ValorBase = Saldo
                                Else
                                    ValorBase = Int(Total * (TblConsTot("TotalCC") / TotalCCusto) * 100)
                                    ValorBase = ValorBase / 100
                                    Saldo = Saldo - ValorBase
                                End If
                                If ValorBase > 0 Then
                                    '********************************************************************************************
                                    SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
                                    SQL = SQL + "Registro" + ", " + Chr(13)
                                    SQL = SQL + "Empresa" + ", " + Chr(13)
                                    SQL = SQL + "Sequencia" + ", " + Chr(13)
                                    SQL = SQL + "CCusto" + ", " + Chr(13)
                                    SQL = SQL + "Valor" + ", " + Chr(13)
                                    SQL = SQL + "DC" + ") " + Chr(13)
                                    SQL = SQL + "VALUES ( " + Chr(13)
                                    SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
                                    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
                                    SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
                                    SQL = SQL + MSqlStr(CCusto) + ", " + Chr(13)                            'CCusto
                                    SQL = SQL + MSqlNum(ValorBase) + ", " + Chr(13)                         'Valor
                                    SQL = SQL + MSqlStr("C") + ") " + Chr(13)                               'DC
                                    AbreTabela.SqlSELECT (SQL)
                                End If
                                TblConsTot.MoveNext
                            Wend
                        End If
                        Set TblConsTot = Nothing
                        '********************************************************************************************************
                        Sequencia = MFormat(Sequencia + 1, "#####")
                        '********************************************************************************************************
                        SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
                        SQL = SQL + "Registro" + ", " + Chr(13)
                        SQL = SQL + "Empresa" + ", " + Chr(13)
                        SQL = SQL + "Sequencia" + ", " + Chr(13)
                        SQL = SQL + "CCusto" + ", " + Chr(13)
                        SQL = SQL + "Valor" + ", " + Chr(13)
                        SQL = SQL + "DC" + ") " + Chr(13)
                        SQL = SQL + "VALUES ( " + Chr(13)
                        SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
                        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
                        SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
                        If Opt(312).Value = True Then
                            SQL = SQL + MSqlStr(CCustoEmpresa) + ", " + Chr(13)                 'CCusto
                        Else
                            SQL = SQL + MSqlStr("00000") + ", " + Chr(13)                       'CCusto
                        End If
                        SQL = SQL + MSqlNum(Total) + ", " + Chr(13)                             'Valor
                        SQL = SQL + MSqlStr("D") + ") " + Chr(13)                               'DC
                        AbreTabela.SqlSELECT (SQL)
                    End If
                    TblConsApl.MoveNext
                Wend
            End If
            Set TblConsApl = Nothing
            '********************************************************************************************************************
            '************************************* ICMS *************************************************************************
            '********************************************************************************************************************
            Me.Caption = Tit + "  INCLUINDO ICMS ..."
            '********************************************************************************************************************
            SQL = " SELECT TipoMovimento AS TipoMovimento," + Chr(13)
            SQL = SQL + " SUM(BaseIcms) AS  ValorBaseIcms," + Chr(13)
            SQL = SQL + " SUM(Icms) AS  ValorIcms " + Chr(13)
            SQL = SQL + " FROM " + Usuariooracle + ".RateioTmp" + Chr(13)
            SQL = SQL + " WHERE ValorContabil > 0 " + Chr(13)
            SQL = SQL + " GROUP BY TipoMovimento"
            Set TblConsApl = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsApl.EOF) Then
                TblConsApl.MoveFirst
                While Not (TblConsApl.EOF)
                    TipoMovimentoBase = TblConsApl("TipoMovimento")
                    ValorBaseIcms = TblConsApl("ValorBaseIcms")
                    ValorIcms = TblConsApl("ValorIcms")
                    If ValorIcms > 0 And EmpresaSimples = False Then
                        '********************************************************************************************************
                        '************************* TIPO DE MOVIMENTO FISCAL *****************************************************
                        '********************************************************************************************************
                        SQL = "SELECT Nome, Contabilidade, Debite, Credite, Icms, Pis, Cofins, Ipi, Irrf , Inss,Codigo FROM CadTipoMovimento " + Chr(13)
                        SQL = SQL + " WHERE Codigo = " + MSqlStr(TipoMovimentoBase) + Chr(13)
                        Set TblCons = AbreTabela.SqlSELECT(SQL)
                        Icms = "": If Not (IsNull(TblCons("Icms"))) Then Icms = Trim(TblCons("Icms"))
                        Set TblCons = Nothing
                        '********************************************************************************************************
                        TipoMovimento = Icms
                        '********************************************************************************************************
                        '************************* LOTE DO LANCAMENTO ***********************************************************
                        '********************************************************************************************************
                        Lote = Left(TxtLote, 3) + TipoMovimento
                        '********************************************************************************************************
                        '************************* HISTORICO DO LANCAMENTO ******************************************************
                        '********************************************************************************************************
                        SQL = "SELECT Nome FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TipoMovimento) + Chr(13)
                        Set TblCons = AbreTabela.SqlSELECT(SQL)
                        HistLcto = TblCons("Nome") + " VR.BASE:" + Trim(MFormat(ValorBaseIcms, "999.999.99#,##")) + " CONFORME DOCUMENTOS EMITIDOS EM " + Format(DataBase, "DD/MM/YY") + " " + HisEmpresa
                        Set TblCons = Nothing
                        '********************************************************************************************************
                        SQL = "SELECT Nome, Contabilidade, Debite, Credite, Icms, Pis, Cofins, Ipi, Irrf , Inss,Codigo FROM CadTipoMovimento " + Chr(13)
                        SQL = SQL + " WHERE Codigo = " + MSqlStr(TipoMovimento) + Chr(13)
                        Set TblCons = AbreTabela.SqlSELECT(SQL)
                        ContabilLancamento = TblCons("Contabilidade"): ContabilTipoCodigo = TblCons("Codigo")
                        Contabilidade = "": If Not (IsNull(TblCons("Contabilidade"))) Then Contabilidade = TblCons("Contabilidade")
                        Debite = "0000000000000": If Not (IsNull(TblCons("Debite"))) Then Debite = TblCons("Debite")
                        Credite = "0000000000000": If Not (IsNull(TblCons("Credite"))) Then Credite = TblCons("Credite")
                        Historico = "": If Not (IsNull(TblCons("Nome"))) Then Historico = Trim(TblCons("Nome"))
                        Set TblCons = Nothing
                        '********************************************************************************************************
                        '************************* VALOR DO LANCAMENTO **********************************************************
                        '********************************************************************************************************
                        Valor = MVal(ValorIcms)
                        '********************************************************************************************************
                        FezLancamento = False
                        GoSub Lancamento
                        '********************************************************************************************************
                        If FezLancamento = True Then
                            '****************************************************************************************************
                            SQL = " SELECT " + Chr(13)
                            SQL = SQL + " P.Registro AS RefReg," + Chr(13)
                            SQL = SQL + " R.Icms AS Valor," + Chr(13)
                            SQL = SQL + " R.BaseIcms AS ValorBaseIcms," + Chr(13)
                            SQL = SQL + " P.ValorContabil AS ValorContabil," + Chr(13)
                            SQL = SQL + " P.Empresa AS EmprReg," + Chr(13)
                            SQL = SQL + " P.Inicial||'/'||P.Final AS Documento" + Chr(13)
                            SQL = SQL + " FROM  VendaEcf P," + Chr(13)
                            SQL = SQL + Usuariooracle + ".RateioTmp R " + Chr(13)
                            SQL = SQL + " WHERE P.Registro = R.Registro" + Chr(13)
                            SQL = SQL + " AND   R.Registro  IN (SELECT Registro FROM " + Usuariooracle + ".RateioTmp)" + Chr(13)
                            SQL = SQL + " AND   R.ValorContabil > 0" + Chr(13)
                            SQL = SQL + " ORDER BY P.Data,P.Inicial,P.Registro"
                            Set TblConsVinc = AbreTabela.SqlSELECT(SQL)
                            If Not (TblConsVinc.EOF) Then
                                '************************************************************************************************
                                Sequencia = 0
                                Total = 0
                                '************************************************************************************************
                                TblConsVinc.MoveFirst
                                While Not (TblConsVinc.EOF)
                                    '********************************************************************************************
                                    Sequencia = MFormat(Sequencia + 1, "#####")
                                    '********************************************************************************************
                                    SQL = "INSERT INTO ContLancamentoVinculo (" + Chr(13)
                                    SQL = SQL + "Registro" + ", " + Chr(13)
                                    SQL = SQL + "Empresa" + ", " + Chr(13)
                                    SQL = SQL + "Sequencia" + ", " + Chr(13)
                                    SQL = SQL + "Tipo" + ", " + Chr(13)
                                    SQL = SQL + "RefReg" + ", " + Chr(13)
                                    SQL = SQL + "Valor" + ", " + Chr(13)
                                    SQL = SQL + "ValorDoc" + ", " + Chr(13)
                                    SQL = SQL + "EmprReg" + ", " + Chr(13)
                                    SQL = SQL + "Documento" + ", " + Chr(13)
                                    SQL = SQL + "RefCod" + ", " + Chr(13)
                                    SQL = SQL + "RefNom" + ", " + Chr(13)
                                    SQL = SQL + "RefCpf" + ", " + Chr(13)
                                    SQL = SQL + "RefAux" + ", " + Chr(13)
                                    SQL = SQL + "RefTipo" + ") " + Chr(13)
                                    SQL = SQL + "VALUES ( " + Chr(13)
                                    SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                                                                          'Registro
                                    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                                                                'Empresa
                                    SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                                                                            'Sequencia
                                    SQL = SQL + MSqlStr("71") + ", " + Chr(13)                                                                                 'Tipo
                                    SQL = SQL + MSqlStr(TblConsVinc("RefReg")) + ", " + Chr(13)                                                                'RefReg
                                    SQL = SQL + MSqlNum(TblConsVinc("Valor")) + ", " + Chr(13)                                                                 'Valor
                                    SQL = SQL + MSqlNum(TblConsVinc("ValorContabil")) + ", " + Chr(13)                                                         'ValorDoc
                                    SQL = SQL + MSqlStr(TblConsVinc("EmprReg")) + ", " + Chr(13)                                                               'EmprReg
                                    SQL = SQL + MSqlStr(TblConsVinc("Documento")) + ", " + Chr(13)                                                             'Documento
                                    SQL = SQL + MSqlStr("00001-9") + ", " + Chr(13)                                                                            'RefCod
                                    SQL = SQL + MSqlStr("CONSUMIDOR") + ", " + Chr(13)                                                                         'RefNom
                                    SQL = SQL + MSqlStr("00.000.000-00") + ", " + Chr(13)                                                                      'RefCpf
                                    SQL = SQL + MSqlStr("VR.BASE:" + Trim(MFormat(TblConsVinc("ValorBaseIcms"), "999.999.99#,##"))) + ","                      'RefAux
                                    SQL = SQL + MSqlStr("") + ") " + Chr(13)                                                                                   'RefTipo
                                    AbreTabela.SqlSELECT (SQL)
                                    Total = Total + MVal(TblConsVinc("Valor"))
                                    TblConsVinc.MoveNext
                                Wend
                            End If
                            Set TblConsVinc = Nothing
                            '****************************************************************************************************
                            Sequencia = 0
                            '****************************************************************************************************
                            SQL = " SELECT CCusto, SUM(Valor) AS TotalCC FROM " + Usuariooracle + ".RateioCCTmp GROUP BY CCusto"
                            Set TblConsTot = AbreTabela.SqlSELECT(SQL)
                            If Not (TblConsTot.EOF) Then
                                TotalPer = 100
                                Saldo = Total
                                TblConsTot.MoveFirst
                                While Not (TblConsTot.EOF)
                                    '********************************************************************************************
                                    Sequencia = MFormat(Sequencia + 1, "#####")
                                    '********************************************************************************************
                                    CCusto = TblConsTot("CCusto")
                                    '********************************************************************************************
                                    CCustoEmpresa = TblConsTot("CCusto")
                                    '********************************************************************************************
                                    If MVal(Sequencia) = MVal(ItemCCusto) Then
                                        ValorBase = Saldo
                                    Else
                                        ValorBase = Int(Total * (TblConsTot("TotalCC") / TotalCCusto) * 100)
                                        ValorBase = ValorBase / 100
                                        Saldo = Saldo - ValorBase
                                    End If
                                    If ValorBase > 0 Then
                                        '****************************************************************************************
                                        SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
                                        SQL = SQL + "Registro" + ", " + Chr(13)
                                        SQL = SQL + "Empresa" + ", " + Chr(13)
                                        SQL = SQL + "Sequencia" + ", " + Chr(13)
                                        SQL = SQL + "CCusto" + ", " + Chr(13)
                                        SQL = SQL + "Valor" + ", " + Chr(13)
                                        SQL = SQL + "DC" + ") " + Chr(13)
                                        SQL = SQL + "VALUES ( " + Chr(13)
                                        SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
                                        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
                                        SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
                                        SQL = SQL + MSqlStr(CCusto) + ", " + Chr(13)                            'CCusto
                                        SQL = SQL + MSqlNum(ValorBase) + ", " + Chr(13)                         'Valor
                                        SQL = SQL + MSqlStr("C") + ") " + Chr(13)                               'DC
                                        AbreTabela.SqlSELECT (SQL)
                                    End If
                                    TblConsTot.MoveNext
                                Wend
                            End If
                            Set TblConsTot = Nothing
                            '****************************************************************************************************
                            Sequencia = MFormat(Sequencia + 1, "#####")
                            '****************************************************************************************************
                            SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
                            SQL = SQL + "Registro" + ", " + Chr(13)
                            SQL = SQL + "Empresa" + ", " + Chr(13)
                            SQL = SQL + "Sequencia" + ", " + Chr(13)
                            SQL = SQL + "CCusto" + ", " + Chr(13)
                            SQL = SQL + "Valor" + ", " + Chr(13)
                            SQL = SQL + "DC" + ") " + Chr(13)
                            SQL = SQL + "VALUES ( " + Chr(13)
                            SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
                            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
                            SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
                            If Opt(312).Value = True Then
                                SQL = SQL + MSqlStr(CCustoEmpresa) + ", " + Chr(13)                 'CCusto
                            Else
                                SQL = SQL + MSqlStr("00000") + ", " + Chr(13)                       'CCusto
                            End If
                            SQL = SQL + MSqlNum(Total) + ", " + Chr(13)                             'Valor
                            SQL = SQL + MSqlStr("D") + ") " + Chr(13)                               'DC
                            AbreTabela.SqlSELECT (SQL)
                        End If
                    End If
                    TblConsApl.MoveNext
                Wend
            End If
            Set TblConsApl = Nothing
            '********************************************************************************************************************
            '************************************* IPI **************************************************************************
            '********************************************************************************************************************
            Me.Caption = Tit + "  INCLUINDO IPI ..."
            '********************************************************************************************************************
            SQL = " SELECT MIN(TipoMovimento) AS TipoMovimento," + Chr(13)
            SQL = SQL + " SUM(BaseIpi) AS  ValorBaseIpi," + Chr(13)
            SQL = SQL + " SUM(Ipi) AS  ValorIpi " + Chr(13)
            SQL = SQL + " FROM " + Usuariooracle + ".RateioTmp" + Chr(13)
            SQL = SQL + " GROUP BY TipoMovimento"
            Set TblConsApl = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsApl.EOF) Then
                TblConsApl.MoveFirst
                While Not (TblConsApl.EOF)
                    TipoMovimentoBase = TblConsApl("TipoMovimento")
                    ValorBaseIpi = TblConsApl("ValorBaseIpi")
                    ValorIpi = TblConsApl("ValorIpi")
                    If ValorIpi > 0 And EmpresaSimples = False Then
                        '********************************************************************************************************
                        '************************* TIPO DE MOVIMENTO FISCAL *****************************************************
                        '********************************************************************************************************
                        SQL = "SELECT Nome, Contabilidade, Debite, Credite, Ipi, Pis, Cofins, Ipi, Irrf , Inss,Codigo FROM CadTipoMovimento " + Chr(13)
                        SQL = SQL + " WHERE Codigo = " + MSqlStr(TipoMovimentoBase) + Chr(13)
                        Set TblCons = AbreTabela.SqlSELECT(SQL)
                        ContabilLancamento = TblCons("Contabilidade"): ContabilTipoCodigo = TblCons("Codigo")
                        Contabilidade = "": If Not (IsNull(TblCons("Contabilidade"))) Then Contabilidade = TblCons("Contabilidade")
                        Debite = "0000000000000": If Not (IsNull(TblCons("Debite"))) Then Debite = TblCons("Debite")
                        Credite = "0000000000000": If Not (IsNull(TblCons("Credite"))) Then Credite = TblCons("Credite")
                        Historico = "": If Not (IsNull(TblCons("Nome"))) Then Historico = Trim(TblCons("Nome"))
                        Ipi = "": If Not (IsNull(TblCons("Ipi"))) Then Ipi = Trim(TblCons("Ipi"))
                        Set TblCons = Nothing
                        '********************************************************************************************************
                        TipoMovimento = Ipi
                        '********************************************************************************************************
                        '************************* LOTE DO LANCAMENTO ***********************************************************
                        '********************************************************************************************************
                        Lote = Left(TxtLote, 3) + TipoMovimento
                        '********************************************************************************************************
                        '************************* HISTORICO DO LANCAMENTO ******************************************************
                        '********************************************************************************************************
                        '********************************************************************************************************
                        SQL = "SELECT Nome FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TipoMovimento) + Chr(13)
                        Set TblCons = AbreTabela.SqlSELECT(SQL)
                        HistLcto = TblCons("Nome") + " VR.BASE:" + Trim(MFormat(ValorBaseIpi, "999.999.99#,##")) + " CONFORME DOCUMENTOS EMITIDOS EM " + Format(DataBase, "DD/MM/YY") + " " + HisEmpresa
                        Set TblCons = Nothing
                        '********************************************************************************************************
                        '************************* VALOR DO LANCAMENTO **********************************************************
                        '********************************************************************************************************
                        Valor = MVal(ValorIpi)
                        '********************************************************************************************************
                        FezLancamento = False
                        GoSub Lancamento
                        '********************************************************************************************************
                        If FezLancamento = True Then
                            '****************************************************************************************************
                            SQL = " SELECT " + Chr(13)
                            SQL = SQL + " P.Registro AS RefReg," + Chr(13)
                            SQL = SQL + " R.Ipi AS Valor," + Chr(13)
                            SQL = SQL + " R.BaseIpi AS ValorBaseIpi," + Chr(13)
                            SQL = SQL + " P.ValorContabil AS ValorContabil," + Chr(13)
                            SQL = SQL + " P.Empresa AS EmprReg," + Chr(13)
                            SQL = SQL + " P.Inicial||'/'||P.Final AS Documento " + Chr(13)
                            SQL = SQL + " FROM  VendaEcf P," + Chr(13)
                            SQL = SQL + Usuariooracle + ".RateioTmp R " + Chr(13)
                            SQL = SQL + " WHERE P.Registro = R.Registro" + Chr(13)
                            SQL = SQL + " AND   R.Registro  IN (SELECT Registro FROM " + Usuariooracle + ".RateioTmp)" + Chr(13)
                            SQL = SQL + " AND   R.Ipi > 0" + Chr(13)
                            SQL = SQL + " ORDER BY P.Data,P.Inicial,P.Registro"
                            Set TblConsVinc = AbreTabela.SqlSELECT(SQL)
                            If Not (TblConsVinc.EOF) Then
                                '************************************************************************************************
                                Sequencia = 0
                                Total = 0
                                '************************************************************************************************
                                TblConsVinc.MoveFirst
                                While Not (TblConsVinc.EOF)
                                    '********************************************************************************************
                                    Sequencia = MFormat(Sequencia + 1, "#####")
                                    '********************************************************************************************
                                    SQL = "INSERT INTO ContLancamentoVinculo (" + Chr(13)
                                    SQL = SQL + "Registro" + ", " + Chr(13)
                                    SQL = SQL + "Empresa" + ", " + Chr(13)
                                    SQL = SQL + "Sequencia" + ", " + Chr(13)
                                    SQL = SQL + "Tipo" + ", " + Chr(13)
                                    SQL = SQL + "RefReg" + ", " + Chr(13)
                                    SQL = SQL + "Valor" + ", " + Chr(13)
                                    SQL = SQL + "ValorDoc" + ", " + Chr(13)
                                    SQL = SQL + "EmprReg" + ", " + Chr(13)
                                    SQL = SQL + "Documento" + ", " + Chr(13)
                                    SQL = SQL + "RefCod" + ", " + Chr(13)
                                    SQL = SQL + "RefNom" + ", " + Chr(13)
                                    SQL = SQL + "RefCpf" + ", " + Chr(13)
                                    SQL = SQL + "RefAux" + ", " + Chr(13)
                                    SQL = SQL + "RefTipo" + ") " + Chr(13)
                                    SQL = SQL + "VALUES ( " + Chr(13)
                                    SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                                                                          'Registro
                                    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                                                                'Empresa
                                    SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                                                                            'Sequencia
                                    SQL = SQL + MSqlStr("71") + ", " + Chr(13)                                                                                 'Tipo
                                    SQL = SQL + MSqlStr(TblConsVinc("RefReg")) + ", " + Chr(13)                                                                'RefReg
                                    SQL = SQL + MSqlNum(TblConsVinc("Valor")) + ", " + Chr(13)                                                                 'Valor
                                    SQL = SQL + MSqlNum(TblConsVinc("ValorContabil")) + ", " + Chr(13)                                                         'ValorDoc
                                    SQL = SQL + MSqlStr(TblConsVinc("EmprReg")) + ", " + Chr(13)                                                               'EmprReg
                                    SQL = SQL + MSqlStr(TblConsVinc("Documento")) + ", " + Chr(13)                                                             'Documento
                                    SQL = SQL + MSqlStr("00001-9") + ", " + Chr(13)                                                                            'RefCod
                                    SQL = SQL + MSqlStr("CONSUMIDOR") + ", " + Chr(13)                                                                         'RefNom
                                    SQL = SQL + MSqlStr("00.000.000-00") + ", " + Chr(13)                                                                      'RefCpf
                                    SQL = SQL + MSqlStr("VR.BASE:" + Trim(MFormat(TblConsVinc("ValorBaseIpi"), "999.999.99#,##"))) + ","                       'RefAux
                                    SQL = SQL + MSqlStr("") + ")"                                                                                              'RefTipo
                                    AbreTabela.SqlSELECT (SQL)
                                    Total = Total + MVal(TblConsVinc("Valor"))
                                    TblConsVinc.MoveNext
                                Wend
                            End If
                            Set TblConsVinc = Nothing
                            '****************************************************************************************************
                            Sequencia = 0
                            '****************************************************************************************************
                            SQL = " SELECT CCusto, SUM(Valor) AS TotalCC FROM " + Usuariooracle + ".RateioCCTmp GROUP BY CCusto"
                            Set TblConsTot = AbreTabela.SqlSELECT(SQL)
                            If Not (TblConsTot.EOF) Then
                                TotalPer = 100
                                Saldo = Total
                                TblConsTot.MoveFirst
                                While Not (TblConsTot.EOF)
                                    '********************************************************************************************
                                    Sequencia = MFormat(Sequencia + 1, "#####")
                                    '********************************************************************************************
                                    CCusto = TblConsTot("CCusto")
                                    '********************************************************************************************
                                    CCustoEmpresa = TblConsTot("CCusto")
                                    '********************************************************************************************
                                    If MVal(Sequencia) = MVal(ItemCCusto) Then
                                        ValorBase = Saldo
                                    Else
                                        ValorBase = Int(Total * (TblConsTot("TotalCC") / TotalCCusto) * 100)
                                        ValorBase = ValorBase / 100
                                        Saldo = Saldo - ValorBase
                                    End If
                                    If ValorBase > 0 Then
                                        '****************************************************************************************
                                        SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
                                        SQL = SQL + "Registro" + ", " + Chr(13)
                                        SQL = SQL + "Empresa" + ", " + Chr(13)
                                        SQL = SQL + "Sequencia" + ", " + Chr(13)
                                        SQL = SQL + "CCusto" + ", " + Chr(13)
                                        SQL = SQL + "Valor" + ", " + Chr(13)
                                        SQL = SQL + "DC" + ") " + Chr(13)
                                        SQL = SQL + "VALUES ( " + Chr(13)
                                        SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
                                        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
                                        SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
                                        SQL = SQL + MSqlStr(CCusto) + ", " + Chr(13)                            'CCusto
                                        SQL = SQL + MSqlNum(ValorBase) + ", " + Chr(13)                         'Valor
                                        SQL = SQL + MSqlStr("C") + ") " + Chr(13)                               'DC
                                        AbreTabela.SqlSELECT (SQL)
                                    End If
                                    TblConsTot.MoveNext
                                Wend
                            End If
                            Set TblConsTot = Nothing
                            '****************************************************************************************************
                            Sequencia = MFormat(Sequencia + 1, "#####")
                            '****************************************************************************************************
                            SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
                            SQL = SQL + "Registro" + ", " + Chr(13)
                            SQL = SQL + "Empresa" + ", " + Chr(13)
                            SQL = SQL + "Sequencia" + ", " + Chr(13)
                            SQL = SQL + "CCusto" + ", " + Chr(13)
                            SQL = SQL + "Valor" + ", " + Chr(13)
                            SQL = SQL + "DC" + ") " + Chr(13)
                            SQL = SQL + "VALUES ( " + Chr(13)
                            SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
                            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
                            SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
                            If Opt(312).Value = True Then
                                SQL = SQL + MSqlStr(CCustoEmpresa) + ", " + Chr(13)                 'CCusto
                            Else
                                SQL = SQL + MSqlStr("00000") + ", " + Chr(13)                       'CCusto
                            End If
                            SQL = SQL + MSqlNum(Total) + ", " + Chr(13)                             'Valor
                            SQL = SQL + MSqlStr("D") + ") " + Chr(13)                               'DC
                            AbreTabela.SqlSELECT (SQL)
                        End If
                    End If
                    TblConsApl.MoveNext
                Wend
            End If
            Set TblConsApl = Nothing
            '********************************************************************************************************************
            '************************************* PIS **************************************************************************
            '********************************************************************************************************************
            Me.Caption = Tit + "  INCLUINDO PIS ..."
            '********************************************************************************************************************
            SQL = " SELECT MIN(TipoMovimento) AS TipoMovimento " + Chr(13)
            SQL = SQL + " FROM " + Usuariooracle + ".RateioTmp" + Chr(13)
            Set TblConsApl = AbreTabela.SqlSELECT(SQL)
            TipoMovimentoBase = TblConsApl(0)
            Set TblConsApl = Nothing
            '********************************************************************************************************************
            '************************************* TIPO DE MOVIMENTO FISCAL *****************************************************
            '********************************************************************************************************************
            SQL = "SELECT Nome, Contabilidade, Debite, Credite, Icms, Pis, Cofins, Pis, Irrf , Inss,Codigo FROM CadTipoMovimento " + Chr(13)
            SQL = SQL + " WHERE Codigo = " + MSqlStr(TipoMovimentoBase) + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            ContabilLancamento = TblCons("Contabilidade"): ContabilTipoCodigo = TblCons("Codigo")
            Contabilidade = "": If Not (IsNull(TblCons("Contabilidade"))) Then Contabilidade = TblCons("Contabilidade")
            Debite = "0000000000000": If Not (IsNull(TblCons("Debite"))) Then Debite = TblCons("Debite")
            Credite = "0000000000000": If Not (IsNull(TblCons("Credite"))) Then Credite = TblCons("Credite")
            Historico = "": If Not (IsNull(TblCons("Nome"))) Then Historico = Trim(TblCons("Nome"))
            Pis = "": If Not (IsNull(TblCons("Pis"))) Then Pis = Trim(TblCons("Pis"))
            Set TblCons = Nothing
            '********************************************************************************************************************
            TipoMovimento = Pis
            '********************************************************************************************************************
            If Val(Pis) <> 0 And EmpresaSimples = False Then
                SQL = "SELECT SUM(ROUND(LivPisCofinsEcf.PisBase,2)) AS PisBase,SUM(ROUND(LivPisCofinsEcf.Tributado,2)) AS PisTributado, SUM(ROUND(LivPisCofinsEcf.PisImposto,2)) AS PisImposto FROM LivPisCofinsEcf " + Chr(13)
                SQL = SQL + " WHERE LivPisCofinsEcf.Ecf  IN (SELECT Registro FROM " + Usuariooracle + ".RateioTmp)" + Chr(13)
                Set TblConsTmp = AbreTabela.SqlSELECT(SQL)
                If Not (TblConsTmp.EOF) Then
                    '************************************************************************************************************
                    PisBase = MVal(TblConsTmp("PisBase"))
                    PisTributado = MVal(TblConsTmp("PisTributado"))
                    PisImposto = MVal(MFormat(TblConsTmp("PisImposto"), "99999999999999#,##"))
                    Set TblConsTmp = Nothing
                    '************************************************************************************************************
                    If PisImposto > 0 Then
                        SQL = "SELECT Nome, Debite, Credite,Contabilidade ,Codigo FROM CadTipoMovimento "
                        SQL = SQL + " WHERE Codigo = " + AspTip + TipoMovimento + AspTip
                        Set TblConsTmp = AbreTabela.SqlSELECT(SQL)
                        If Not (TblConsTmp.EOF) Then
                            ContabilLancamento = TblConsTmp("Contabilidade"): ContabilTipoCodigo = TblConsTmp("Codigo")
                            Debite = "0000000000000": If Not (IsNull(TblConsTmp("Debite"))) Then Debite = TblConsTmp("Debite")
                            Credite = "0000000000000": If Not (IsNull(TblConsTmp("Credite"))) Then Credite = TblConsTmp("Credite")
                            Historico = "": If Not (IsNull(TblConsTmp("Nome"))) Then Historico = Trim(TblConsTmp("Nome"))
                            MascTip = "9999.99#,##": MascCpo = PisBase: Mascara:  BaseCont = Trim(MascRet)
                            MascTip = "9999.99#,##": MascCpo = PisTributado: Mascara: BaseCalc = Trim(MascRet)
                            Historico = Historico + " VR.CONTABIL:" + BaseCont + " VR.TRIBUTADO:" + BaseCalc
                            Valor = MVal(Int(PisImposto * 100 + 0.5) / 100)
                            Lote = Left(TxtLote, 3) + TipoMovimento
                            '****************************************************************************************************
                            '********************* HISTORICO DO LANCAMENTO ******************************************************
                            '****************************************************************************************************
                            HistLcto = Historico + " " + HisEmpresa
                            '****************************************************************************************************
                            FezLancamento = False
                            GoSub Lancamento
                            '****************************************************************************************************
                            If FezLancamento = True Then
                                '************************************************************************************************
                                SQL = " SELECT " + Chr(13)
                                SQL = SQL + " P.Registro AS RefReg," + Chr(13)
                                SQL = SQL + " ROUND(R.PisImposto,2) AS Valor," + Chr(13)
                                SQL = SQL + " ROUND(R.PisBase,2) AS ValorBasePis," + Chr(13)
                                SQL = SQL + " ROUND(R.Tributado,2) AS ValorTributado," + Chr(13)
                                SQL = SQL + " ROUND(P.ValorContabil,2) AS ValorContabil," + Chr(13)
                                SQL = SQL + " P.Empresa AS EmprReg," + Chr(13)
                                SQL = SQL + " P.Inicial||'/'||P.Final AS Documento" + Chr(13)
                                SQL = SQL + " FROM  VendaEcf P," + Chr(13)
                                SQL = SQL + " LivPisCofinsEcf R " + Chr(13)
                                SQL = SQL + " WHERE P.Registro = R.Ecf" + Chr(13)
                                SQL = SQL + " AND   R.Ecf  IN (SELECT Registro FROM " + Usuariooracle + ".RateioTmp)" + Chr(13)
                                SQL = SQL + " AND   R.PisImposto > 0" + Chr(13)
                                SQL = SQL + " ORDER BY P.Data,P.Inicial,P.Registro"
                                Set TblConsVinc = AbreTabela.SqlSELECT(SQL)
                                If Not (TblConsVinc.EOF) Then
                                    '********************************************************************************************
                                    Sequencia = 0
                                    Total = 0
                                    '********************************************************************************************
                                    TblConsVinc.MoveFirst
                                    While Not (TblConsVinc.EOF)
                                        '****************************************************************************************
                                        Sequencia = MFormat(Sequencia + 1, "#####")
                                        '****************************************************************************************
                                        SQL = "INSERT INTO ContLancamentoVinculo (" + Chr(13)
                                        SQL = SQL + "Registro" + ", " + Chr(13)
                                        SQL = SQL + "Empresa" + ", " + Chr(13)
                                        SQL = SQL + "Sequencia" + ", " + Chr(13)
                                        SQL = SQL + "Tipo" + ", " + Chr(13)
                                        SQL = SQL + "RefReg" + ", " + Chr(13)
                                        SQL = SQL + "Valor" + ", " + Chr(13)
                                        SQL = SQL + "ValorDoc" + ", " + Chr(13)
                                        SQL = SQL + "EmprReg" + ", " + Chr(13)
                                        SQL = SQL + "Documento" + ", " + Chr(13)
                                        SQL = SQL + "RefCod" + ", " + Chr(13)
                                        SQL = SQL + "RefNom" + ", " + Chr(13)
                                        SQL = SQL + "RefCpf" + ", " + Chr(13)
                                        SQL = SQL + "RefAux" + ", " + Chr(13)
                                        SQL = SQL + "RefTipo" + ") " + Chr(13)
                                        SQL = SQL + "VALUES ( " + Chr(13)
                                        SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                                                                          'Registro
                                        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                                                                'Empresa
                                        SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                                                                            'Sequencia
                                        SQL = SQL + MSqlStr("73") + ", " + Chr(13)                                                                                 'Tipo
                                        SQL = SQL + MSqlStr(TblConsVinc("RefReg")) + ", " + Chr(13)                                                                'RefReg
                                        SQL = SQL + MSqlNum(TblConsVinc("Valor")) + ", " + Chr(13)                                                                 'Valor
                                        SQL = SQL + MSqlNum(TblConsVinc("ValorContabil")) + ", " + Chr(13)                                                         'ValorDoc
                                        SQL = SQL + MSqlStr(TblConsVinc("EmprReg")) + ", " + Chr(13)                                                               'EmprReg
                                        SQL = SQL + MSqlStr(TblConsVinc("Documento")) + ", " + Chr(13)                                                             'Documento
                                        SQL = SQL + MSqlStr("00001-9") + ", " + Chr(13)                                                                            'RefCod
                                        SQL = SQL + MSqlStr("CONSUMIDOR") + ", " + Chr(13)                                                                         'RefNom
                                        SQL = SQL + MSqlStr("00.000.000-00") + ", " + Chr(13)                                                                      'RefCpf
                                        SQL = SQL + MSqlStr("VR.CONT:" + Trim(MFormat(TblConsVinc("ValorBasePis"), "999.999.99#,##") + " VR.TRIB:" + Trim(MFormat(TblConsVinc("ValorTributado"), "999.999.99#,##")))) + ","     'RefAux
                                        SQL = SQL + MSqlStr("") + ")"                                                                                                                                                           'RefTipo
                                        AbreTabela.SqlSELECT (SQL)
                                        Total = Total + MVal(TblConsVinc("Valor"))
                                        TblConsVinc.MoveNext
                                    Wend
                                    Set TblConsVinc = Nothing
                                End If
                                '************************************************************************************************
                                Sequencia = 0
                                '************************************************************************************************
                                SQL = " SELECT CCusto, SUM(Valor) AS TotalCC FROM " + Usuariooracle + ".RateioCCTmp GROUP BY CCusto"
                                Set TblConsTot = AbreTabela.SqlSELECT(SQL)
                                If Not (TblConsTot.EOF) Then
                                    TotalPer = 100
                                    Saldo = Total
                                    TblConsTot.MoveFirst
                                    While Not (TblConsTot.EOF)
                                        '****************************************************************************************
                                        Sequencia = MFormat(Sequencia + 1, "#####")
                                        '****************************************************************************************
                                        CCusto = TblConsTot("CCusto")
                                        '********************************************************************************************
                                        CCustoEmpresa = TblConsTot("CCusto")
                                        '****************************************************************************************
                                        If MVal(Sequencia) = MVal(ItemCCusto) Then
                                            ValorBase = Saldo
                                        Else
                                            ValorBase = Int(Total * (TblConsTot("TotalCC") / TotalCCusto) * 100)
                                            ValorBase = ValorBase / 100
                                            Saldo = Saldo - ValorBase
                                        End If
                                        If ValorBase > 0 Then
                                            '************************************************************************************
                                            SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
                                            SQL = SQL + "Registro" + ", " + Chr(13)
                                            SQL = SQL + "Empresa" + ", " + Chr(13)
                                            SQL = SQL + "Sequencia" + ", " + Chr(13)
                                            SQL = SQL + "CCusto" + ", " + Chr(13)
                                            SQL = SQL + "Valor" + ", " + Chr(13)
                                            SQL = SQL + "DC" + ") " + Chr(13)
                                            SQL = SQL + "VALUES ( " + Chr(13)
                                            SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
                                            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
                                            SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
                                            SQL = SQL + MSqlStr(CCusto) + ", " + Chr(13)                            'CCusto
                                            SQL = SQL + MSqlNum(ValorBase) + ", " + Chr(13)                         'Valor
                                            SQL = SQL + MSqlStr("C") + ") " + Chr(13)                               'DC
                                            AbreTabela.SqlSELECT (SQL)
                                        End If
                                        TblConsTot.MoveNext
                                    Wend
                                End If
                                Set TblConsTot = Nothing
                                '************************************************************************************************
                                Sequencia = MFormat(Sequencia + 1, "#####")
                                '************************************************************************************************
                                SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
                                SQL = SQL + "Registro" + ", " + Chr(13)
                                SQL = SQL + "Empresa" + ", " + Chr(13)
                                SQL = SQL + "Sequencia" + ", " + Chr(13)
                                SQL = SQL + "CCusto" + ", " + Chr(13)
                                SQL = SQL + "Valor" + ", " + Chr(13)
                                SQL = SQL + "DC" + ") " + Chr(13)
                                SQL = SQL + "VALUES ( " + Chr(13)
                                SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
                                SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
                                SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
                                If Opt(312).Value = True Then
                                    SQL = SQL + MSqlStr(CCustoEmpresa) + ", " + Chr(13)                 'CCusto
                                Else
                                    SQL = SQL + MSqlStr("00000") + ", " + Chr(13)                       'CCusto
                                End If
                                SQL = SQL + MSqlNum(Total) + ", " + Chr(13)                             'Valor
                                SQL = SQL + MSqlStr("D") + ") " + Chr(13)                               'DC
                                AbreTabela.SqlSELECT (SQL)
                            End If
                        End If
                        Set TblConsTmp = Nothing
                    End If
                End If
            End If
            '********************************************************************************************************************
            '************************************* COFINS ***********************************************************************
            '********************************************************************************************************************
            Me.Caption = Tit + "  INCLUINDO COFINS ..."
            '********************************************************************************************************************
            SQL = " SELECT MIN(TipoMovimento) AS TipoMovimento " + Chr(13)
            SQL = SQL + " FROM " + Usuariooracle + ".RateioTmp" + Chr(13)
            Set TblConsApl = AbreTabela.SqlSELECT(SQL)
            TipoMovimentoBase = TblConsApl(0)
            Set TblConsApl = Nothing
            '********************************************************************************************************************
            '************************************* TIPO DE MOVIMENTO FISCAL *****************************************************
            '********************************************************************************************************************
            SQL = "SELECT Nome, Contabilidade, Debite, Credite, Icms, Cofins, Cofins, Cofins, Irrf , Inss,Codigo FROM CadTipoMovimento " + Chr(13)
            SQL = SQL + " WHERE Codigo = " + MSqlStr(TipoMovimentoBase) + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            ContabilLancamento = TblCons("Contabilidade"): ContabilTipoCodigo = TblCons("Codigo")
            Contabilidade = "": If Not (IsNull(TblCons("Contabilidade"))) Then Contabilidade = TblCons("Contabilidade")
            Debite = "0000000000000": If Not (IsNull(TblCons("Debite"))) Then Debite = TblCons("Debite")
            Credite = "0000000000000": If Not (IsNull(TblCons("Credite"))) Then Credite = TblCons("Credite")
            Historico = "": If Not (IsNull(TblCons("Nome"))) Then Historico = Trim(TblCons("Nome"))
            Cofins = "": If Not (IsNull(TblCons("Cofins"))) Then Cofins = Trim(TblCons("Cofins"))
            Set TblCons = Nothing
            '********************************************************************************************************************
            TipoMovimento = Cofins
            '********************************************************************************************************************
            If Val(Cofins) <> 0 And EmpresaSimples = False Then
                SQL = "SELECT SUM(ROUND(LivPisCofinsEcf.CofinsBase,2)) AS CofinsBase,SUM(ROUND(LivPisCofinsEcf.Tributado,2)) AS CofinsTributado, SUM(ROUND(LivPisCofinsEcf.CofinsImposto,2)) AS CofinsImposto FROM LivPisCofinsEcf " + Chr(13)
                SQL = SQL + " WHERE LivPisCofinsEcf.Ecf  IN (SELECT Registro FROM " + Usuariooracle + ".RateioTmp)" + Chr(13)
                Set TblConsTmp = AbreTabela.SqlSELECT(SQL)
                If Not (TblConsTmp.EOF) Then
                    '************************************************************************************************************
                    CofinsBase = MVal(TblConsTmp("CofinsBase"))
                    CofinsTributado = MVal(TblConsTmp("CofinsTributado"))
                    CofinsImposto = MVal(MFormat(TblConsTmp("CofinsImposto"), "99999999999999#,##"))
                    Set TblConsTmp = Nothing
                    '************************************************************************************************************
                    If CofinsImposto > 0 Then
                        SQL = "SELECT Nome, Debite, Credite,Contabilidade ,Codigo FROM CadTipoMovimento "
                        SQL = SQL + " WHERE Codigo = " + AspTip + TipoMovimento + AspTip
                        Set TblConsTmp = AbreTabela.SqlSELECT(SQL)
                        If Not (TblConsTmp.EOF) Then
                            ContabilLancamento = TblConsTmp("Contabilidade"): ContabilTipoCodigo = TblConsTmp("Codigo")
                            Debite = "0000000000000": If Not (IsNull(TblConsTmp("Debite"))) Then Debite = TblConsTmp("Debite")
                            Credite = "0000000000000": If Not (IsNull(TblConsTmp("Credite"))) Then Credite = TblConsTmp("Credite")
                            Historico = "": If Not (IsNull(TblConsTmp("Nome"))) Then Historico = Trim(TblConsTmp("Nome"))
                            MascTip = "9999.99#,##": MascCpo = CofinsBase: Mascara:  BaseCont = Trim(MascRet)
                            MascTip = "9999.99#,##": MascCpo = CofinsTributado: Mascara: BaseCalc = Trim(MascRet)
                            Historico = Historico + " VR.CONTABIL:" + BaseCont + " VR.TRIBUTADO:" + BaseCalc
                            Valor = MVal(Int(CofinsImposto * 100 + 0.5) / 100)
                            Lote = Left(TxtLote, 3) + TipoMovimento
                            '****************************************************************************************************
                            '********************* HISTORICO DO LANCAMENTO ******************************************************
                            '****************************************************************************************************
                            HistLcto = Historico + " " + HisEmpresa
                            '****************************************************************************************************
                            FezLancamento = False
                            GoSub Lancamento
                            '****************************************************************************************************
                            If FezLancamento = True Then
                                '************************************************************************************************
                                SQL = " SELECT " + Chr(13)
                                SQL = SQL + " P.Registro AS RefReg," + Chr(13)
                                SQL = SQL + " ROUND(R.CofinsImposto,2) AS Valor," + Chr(13)
                                SQL = SQL + " ROUND(R.CofinsBase,2) AS ValorBaseCofins," + Chr(13)
                                SQL = SQL + " ROUND(R.Tributado,2) AS ValorTributado," + Chr(13)
                                SQL = SQL + " ROUND(P.ValorContabil,2) AS ValorContabil," + Chr(13)
                                SQL = SQL + " P.Empresa AS EmprReg," + Chr(13)
                                SQL = SQL + " P.Inicial||'/'||P.Final AS Documento" + Chr(13)
                                SQL = SQL + " FROM  VendaEcf P," + Chr(13)
                                SQL = SQL + " LivPisCofinsEcf R " + Chr(13)
                                SQL = SQL + " WHERE P.Registro = R.Ecf" + Chr(13)
                                SQL = SQL + " AND   R.Ecf  IN (SELECT Registro FROM " + Usuariooracle + ".RateioTmp)" + Chr(13)
                                SQL = SQL + " AND   R.CofinsImposto > 0" + Chr(13)
                                SQL = SQL + " ORDER BY P.Data,P.Inicial,P.Registro"
                                Set TblConsVinc = AbreTabela.SqlSELECT(SQL)
                                If Not (TblConsVinc.EOF) Then
                                    '********************************************************************************************
                                    Sequencia = 0
                                    Total = 0
                                    '********************************************************************************************
                                    TblConsVinc.MoveFirst
                                    While Not (TblConsVinc.EOF)
                                        '****************************************************************************************
                                        Sequencia = MFormat(Sequencia + 1, "#####")
                                        '****************************************************************************************
                                        SQL = "INSERT INTO ContLancamentoVinculo (" + Chr(13)
                                        SQL = SQL + "Registro" + ", " + Chr(13)
                                        SQL = SQL + "Empresa" + ", " + Chr(13)
                                        SQL = SQL + "Sequencia" + ", " + Chr(13)
                                        SQL = SQL + "Tipo" + ", " + Chr(13)
                                        SQL = SQL + "RefReg" + ", " + Chr(13)
                                        SQL = SQL + "Valor" + ", " + Chr(13)
                                        SQL = SQL + "ValorDoc" + ", " + Chr(13)
                                        SQL = SQL + "EmprReg" + ", " + Chr(13)
                                        SQL = SQL + "Documento" + ", " + Chr(13)
                                        SQL = SQL + "RefCod" + ", " + Chr(13)
                                        SQL = SQL + "RefNom" + ", " + Chr(13)
                                        SQL = SQL + "RefCpf" + ", " + Chr(13)
                                        SQL = SQL + "RefAux" + ", " + Chr(13)
                                        SQL = SQL + "RefTipo" + ") " + Chr(13)
                                        SQL = SQL + "VALUES ( " + Chr(13)
                                        SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                                                                          'Registro
                                        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                                                                'Empresa
                                        SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                                                                            'Sequencia
                                        SQL = SQL + MSqlStr("74") + ", " + Chr(13)                                                                                 'Tipo
                                        SQL = SQL + MSqlStr(TblConsVinc("RefReg")) + ", " + Chr(13)                                                                'RefReg
                                        SQL = SQL + MSqlNum(TblConsVinc("Valor")) + ", " + Chr(13)                                                                 'Valor
                                        SQL = SQL + MSqlNum(TblConsVinc("ValorContabil")) + ", " + Chr(13)                                                         'ValorDoc
                                        SQL = SQL + MSqlStr(TblConsVinc("EmprReg")) + ", " + Chr(13)                                                               'EmprReg
                                        SQL = SQL + MSqlStr(TblConsVinc("Documento")) + ", " + Chr(13)                                                             'Documento
                                        SQL = SQL + MSqlStr("00001-9") + ", " + Chr(13)                                                                            'RefCod
                                        SQL = SQL + MSqlStr("CONSUMIDOR") + ", " + Chr(13)                                                                         'RefNom
                                        SQL = SQL + MSqlStr("00.000.000-00") + ", " + Chr(13)                                                                      'RefCpf
                                        SQL = SQL + MSqlStr("VR.CONT:" + Trim(MFormat(TblConsVinc("ValorBaseCofins"), "999.999.99#,##") + " VR.TRIB:" + Trim(MFormat(TblConsVinc("ValorTributado"), "999.999.99#,##")))) + ","     'RefAux
                                        SQL = SQL + MSqlStr("") + ") " + Chr(13)                                                                                   'RefTipo
                                        AbreTabela.SqlSELECT (SQL)
                                        Total = Total + MVal(TblConsVinc("Valor"))
                                        TblConsVinc.MoveNext
                                    Wend
                                    Set TblConsVinc = Nothing
                                End If
                                '************************************************************************************************
                                Sequencia = 0
                                '************************************************************************************************
                                SQL = " SELECT CCusto, SUM(Valor) AS TotalCC FROM " + Usuariooracle + ".RateioCCTmp GROUP BY CCusto"
                                Set TblConsTot = AbreTabela.SqlSELECT(SQL)
                                If Not (TblConsTot.EOF) Then
                                    TotalPer = 100
                                    Saldo = Total
                                    TblConsTot.MoveFirst
                                    While Not (TblConsTot.EOF)
                                        '****************************************************************************************
                                        Sequencia = MFormat(Sequencia + 1, "#####")
                                        '****************************************************************************************
                                        CCusto = TblConsTot("CCusto")
                                        '****************************************************************************************
                                        CCustoEmpresa = TblConsTot("CCusto")
                                        '****************************************************************************************
                                        If MVal(Sequencia) = MVal(ItemCCusto) Then
                                            ValorBase = Saldo
                                        Else
                                            ValorBase = Int(Total * (TblConsTot("TotalCC") / TotalCCusto) * 100)
                                            ValorBase = ValorBase / 100
                                            Saldo = Saldo - ValorBase
                                        End If
                                        If ValorBase > 0 Then
                                            '************************************************************************************
                                            SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
                                            SQL = SQL + "Registro" + ", " + Chr(13)
                                            SQL = SQL + "Empresa" + ", " + Chr(13)
                                            SQL = SQL + "Sequencia" + ", " + Chr(13)
                                            SQL = SQL + "CCusto" + ", " + Chr(13)
                                            SQL = SQL + "Valor" + ", " + Chr(13)
                                            SQL = SQL + "DC" + ") " + Chr(13)
                                            SQL = SQL + "VALUES ( " + Chr(13)
                                            SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
                                            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
                                            SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
                                            SQL = SQL + MSqlStr(CCusto) + ", " + Chr(13)                            'CCusto
                                            SQL = SQL + MSqlNum(ValorBase) + ", " + Chr(13)                             'Valor
                                            SQL = SQL + MSqlStr("C") + ") " + Chr(13)                               'DC
                                            AbreTabela.SqlSELECT (SQL)
                                        End If
                                        TblConsTot.MoveNext
                                    Wend
                                End If
                                Set TblConsTot = Nothing
                                '************************************************************************************************
                                Sequencia = MFormat(Sequencia + 1, "#####")
                                '************************************************************************************************
                                SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
                                SQL = SQL + "Registro" + ", " + Chr(13)
                                SQL = SQL + "Empresa" + ", " + Chr(13)
                                SQL = SQL + "Sequencia" + ", " + Chr(13)
                                SQL = SQL + "CCusto" + ", " + Chr(13)
                                SQL = SQL + "Valor" + ", " + Chr(13)
                                SQL = SQL + "DC" + ") " + Chr(13)
                                SQL = SQL + "VALUES ( " + Chr(13)
                                SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                       'Registro
                                SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)             'Empresa
                                SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                         'Sequencia
                                If Opt(312).Value = True Then
                                    SQL = SQL + MSqlStr(CCustoEmpresa) + ", " + Chr(13)                 'CCusto
                                Else
                                    SQL = SQL + MSqlStr("00000") + ", " + Chr(13)                       'CCusto
                                End If
                                SQL = SQL + MSqlNum(Total) + ", " + Chr(13)                             'Valor
                                SQL = SQL + MSqlStr("D") + ") " + Chr(13)                               'DC
                                AbreTabela.SqlSELECT (SQL)
                            End If
                        End If
                        Set TblConsTmp = Nothing
                    End If
                End If
            End If
            '********************************************************************************************************************
            '********************************************************************************************************************
            '********************************************************************************************************************
            TblConsAgrup.MoveNext
        Wend
        '************************************************************************************************************************
        Arquivo.CommitTrans
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    Set TblConsAgrup = Nothing
    '****************************************************************************************************************************
    Termometro.Visible = False
    Me.Caption = Titulo
    Screen.MousePointer = 0
    Close #1
    Close #2
    Exit Sub
Lancamento:
    If Valor < 0.01 Then Return
    If Val(Mid(Debite, 7, 5)) = 0 Or Val(Mid(Credite, 7, 5)) = 0 Then
        If ContabilTipoCodigo = "000" Then Return
        If ContabilLancamento = "X" Then
            Print #1, "TIPO : "; ContabilTipoCodigo; "/"; Right(Lote, 3); " ";
            MascTip = "#####-#": MascCpo = Debite: Mascara
            Print #1, "DEBITE  : "; MascRet; " ";
            MascTip = "#####-#": MascCpo = Credite: Mascara
            Print #1, "CREDITE : "; MascRet; " ";
            Print #1, "Debito ou Credito Zerado       ";
            Print #1, HistLcto
        Else
            Print #2, "TIPO : "; ContabilTipoCodigo; "/"; Right(Lote, 3); " ";
            MascTip = "#####-#": MascCpo = Debite: Mascara
            Print #2, "DEBITE  : "; MascRet; " ";
            MascTip = "#####-#": MascCpo = Credite: Mascara
            Print #2, "CREDITE : "; MascRet; " ";
            Print #2, "Debito ou Credito Zerado       ";
            Print #2, HistLcto
        End If
        Return
    End If
    '****************************************************************************************************************************
    ClassDebite = Debite
    ClassCredite = Credite
    '****************************************************************************************************************************
    SQL = "SELECT Redutor FROM ContPlano "
    SQL = SQL + " WHERE Classificacao = " + MSqlStr(Debite)
    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsOk = AbreTabela.SqlSELECT(SQL)
    If TblConsOk.EOF Then
        If ContabilTipoCodigo = "000" Then GoTo 1000
        If ContabilLancamento = "X" Then
            Print #1, "TIPO : "; ContabilTipoCodigo; "/"; Right(Lote, 3); " ";
            MascTip = "#####-#": MascCpo = Debite: Mascara
            Print #1, "DEBITE  : "; MascRet; " ";
            MascTip = "#####-#": MascCpo = Credite: Mascara
            Print #1, "CREDITE : "; MascRet; " ";
            Print #1, "Debito Não Cadastrado          ";
            Print #1, HistLcto
        Else
            Print #2, "TIPO : "; ContabilTipoCodigo; "/"; Right(Lote, 3); " ";
            MascTip = "#####-#": MascCpo = Debite: Mascara
            Print #2, "DEBITE  : "; MascRet; " ";
            MascTip = "#####-#": MascCpo = Credite: Mascara
            Print #2, "CREDITE : "; MascRet; " ";
            Print #2, "Debito Não Cadastrado          ";
            Print #2, HistLcto
        End If
        Set TblConsOk = Nothing
        GoTo 1000
    Else
        Debite = TblConsOk("Redutor")
    End If
    Set TblConsOk = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Redutor FROM ContPlano "
    SQL = SQL + " WHERE Classificacao = " + MSqlStr(Credite)
    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsOk = AbreTabela.SqlSELECT(SQL)
    If TblConsOk.EOF Then
        If ContabilTipoCodigo = "000" Then GoTo 1000
        If ContabilLancamento = "X" Then
            Print #1, "TIPO : "; ContabilTipoCodigo; "/"; Right(Lote, 3); " ";
            MascTip = "#####-#": MascCpo = Debite: Mascara
            Print #1, "DEBITE  : "; MascRet; " ";
            MascTip = "#####-#": MascCpo = Credite: Mascara
            Print #1, "CREDITE : "; MascRet; " ";
            Print #1, "Credito Não Cadastrado          ";
            Print #1, HistLcto
        Else
            Print #2, "TIPO : "; ContabilTipoCodigo; "/"; Right(Lote, 3); " ";
            MascTip = "#####-#": MascCpo = Debite: Mascara
            Print #2, "DEBITE  : "; MascRet; " ";
            MascTip = "#####-#": MascCpo = Credite: Mascara
            Print #2, "CREDITE : "; MascRet; " ";
            Print #2, "Credito Não Cadastrado          ";
            Print #2, HistLcto
        End If
        Set TblConsOk = Nothing
        GoTo 1000
    Else
        Credite = TblConsOk("Redutor")
    End If
    Set TblConsOk = Nothing
    '****************************************************************************************************************************
    '********************************************* LANCAMENTO *******************************************************************
    '****************************************************************************************************************************
    RegContabil = PFormat(RegContabil + 1, "{##########}")
    '****************************************************************************************************************************
    SQL = "INSERT INTO ContLancamento (" + Chr(13)
    SQL = SQL + "Empresa ," + Chr(13)
    SQL = SQL + "Registro ," + Chr(13)
    SQL = SQL + "TipoMovimento ," + Chr(13)
    SQL = SQL + "Data ," + Chr(13)
    SQL = SQL + "Lote ," + Chr(13)
    SQL = SQL + "Debite ," + Chr(13)
    SQL = SQL + "Credite ," + Chr(13)
    SQL = SQL + "HistoricoCodigo ," + Chr(13)
    SQL = SQL + "Historico ," + Chr(13)
    SQL = SQL + "Valor ," + Chr(13)
    SQL = SQL + "Efetivado ," + Chr(13)
    SQL = SQL + "Vinculado ," + Chr(13)
    SQL = SQL + "Rateio)" + Chr(13)
    SQL = SQL + "VALUES (" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlStr(RegContabil) + " ," + Chr(13)
    SQL = SQL + AspTip + TipoMovimento + AspTip + " ," + Chr(13)
    SQL = SQL + MSqlDat(DataLcto) + " ," + Chr(13)
    SQL = SQL + MSqlStr(Lote) + " ," + Chr(13)
    SQL = SQL + MSqlStr(Debite) + " ," + Chr(13)
    SQL = SQL + MSqlStr(Credite) + " ," + Chr(13)
    SQL = SQL + MSqlStr("0000") + " ," + Chr(13)
    SQL = SQL + MSqlStr(HistLcto) + " , " + Chr(13)
    SQL = SQL + AspTip + MStr(Round(Valor, 2)) + AspTip + " ," + Chr(13)
    SQL = SQL + " NULL" + " ," + Chr(13)
    SQL = SQL + MSqlStr("7") + " ," + Chr(13)
    SQL = SQL + " NULL" + " )"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    FezLancamento = True
    '****************************************************************************************************************************
1000
    Return
End Sub
Private Sub CC_Invertido()
     '****************************************************************************************************************************
     '********************************** CENTRO DE CUSTO IGUAL DO LANÇAMENTO COM CONTRA PARTIDA INVERTIDA ************************
     '****************************************************************************************************************************
    SQL = "DELETE ContLancamentoCCusto"
    SQL = SQL + " WHERE Registro = " + MSqlStr(RegContabil) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   CCusto = " + MSqlStr("00000")
    AbreTabela.SqlSELECT (SQL)
    '************************************************************************************************************************
    SQL = " SELECT CCusto,DC,Valor FROM ContLancamentoCCusto"
    SQL = SQL + " WHERE Registro = " + MSqlStr(RegContabil) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    Set TblConsCCusto = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsCCusto.EOF) Then
        TblConsCCusto.MoveFirst
        While Not (TblConsCCusto.EOF)
            Sequencia = MFormat(Sequencia + 1, "#####")
            '****************************************************************************************************************
            SQL = "INSERT INTO ContLancamentoCCusto (" + Chr(13)
            SQL = SQL + "Registro" + ", " + Chr(13)
            SQL = SQL + "Empresa" + ", " + Chr(13)
            SQL = SQL + "Sequencia" + ", " + Chr(13)
            SQL = SQL + "CCusto" + ", " + Chr(13)
            SQL = SQL + "Valor" + ", " + Chr(13)
            SQL = SQL + "DC" + ") " + Chr(13)
            SQL = SQL + "VALUES ( " + Chr(13)
            SQL = SQL + MSqlStr(RegContabil) + ", " + Chr(13)                                                                'REGISTRO
            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)                                                      'EMPRESA
            SQL = SQL + MSqlStr(Sequencia) + ", " + Chr(13)                                                                  'SEQUENCIA
            SQL = SQL + MSqlStr(TblConsCCusto("CCusto")) + ", " + Chr(13)                                                    'CCUSTO
            SQL = SQL + MSqlNum(TblConsCCusto("Valor")) + ", " + Chr(13)                                                     'VALOR
            If TblConsCCusto("DC") = "D" Then
                SQL = SQL + MSqlStr("C") + ") " + Chr(13)                                                                    'DC
            Else
                SQL = SQL + MSqlStr("D") + ") " + Chr(13)                                                                    'DC
            End If
            AbreTabela.SqlSELECT (SQL)
            '****************************************************************************************************************
            TblConsCCusto.MoveNext
        Wend
    End If
    Set TblConsCCusto = Nothing
    '************************************************************************************************************************
    Sequencia = 0
    '************************************************************************************************************************
    SQL = " SELECT ROWID FROM ContLancamentoCCusto"
    SQL = SQL + " WHERE Registro = " + MSqlStr(RegContabil) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    Set TblConsCCusto = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsCCusto.EOF) Then
        TblConsCCusto.MoveFirst
        While Not (TblConsCCusto.EOF)
            Sequencia = MFormat(Sequencia + 1, "#####")
            '****************************************************************************************************************
            SQL = " UPDATE ContLancamentoCCusto SET"
            SQL = SQL + " Sequencia = " + MSqlStr(Sequencia)
            SQL = SQL + " WHERE ROWID = " + MSqlStr(TblConsCCusto("ROWID"))
            AbreTabela.SqlSELECT (SQL)
            TblConsCCusto.MoveNext
        Wend
    End If
    Set TblConsCCusto = Nothing
    '****************************************************************************************************************************
End Sub
Private Sub ListaEmpresa_DblClick()
    Lista = ListaEmpresa
    Posicao = ListaEmpresa.ListIndex
    If Lista = "" Then Exit Sub
    ListaEmpresaSelecionado.AddItem (Lista)
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaEmpresa.ListCount - 1
        If ListaEmpresa.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaEmpresa.List(A)
        End If
    Next A
    ListaEmpresa.Clear
    For A = 1 To AA
        ListaEmpresa.AddItem (Cpo(A))
    Next A
    If Posicao > ListaEmpresa.ListCount - 1 Then Posicao = ListaEmpresa.ListCount - 1
    ListaEmpresa.ListIndex = Posicao
    ListaEmpresa.SetFocus
End Sub
Private Sub ListaEmpresaSelecionado_DblClick()
    Posicao = ListaEmpresaSelecionado.ListIndex
    Lista = ListaEmpresaSelecionado
    If Lista = "" Then Exit Sub
    ListaEmpresa.AddItem (Lista)
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        If ListaEmpresaSelecionado.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaEmpresaSelecionado.List(A)
        End If
    Next A
    ListaEmpresaSelecionado.Clear
    For A = 1 To AA
        ListaEmpresaSelecionado.AddItem (Cpo(A))
    Next A
    If Posicao > ListaEmpresaSelecionado.ListCount - 1 Then Posicao = ListaEmpresaSelecionado.ListCount - 1
    ListaEmpresaSelecionado.ListIndex = Posicao
    ListaEmpresaSelecionado.SetFocus
End Sub
Private Sub CmdTodosEmpresa_Click()
    For A = 0 To ListaEmpresa.ListCount - 1
        ListaEmpresaSelecionado.AddItem (ListaEmpresa.List(A))
    Next A
    ListaEmpresa.Clear
    ListaEmpresaSelecionado.SetFocus
End Sub
Private Sub CmdNenhumEmpresa_Click()
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        ListaEmpresa.AddItem (ListaEmpresaSelecionado.List(A))
    Next A
    ListaEmpresaSelecionado.Clear
    ListaEmpresa.SetFocus
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
    '****************************************************************************************************************************
    SQL = "SELECT COUNT(*) AS OK" + Chr(13)
    SQL = SQL + " FROM  ContLancamentoAlterado" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If TblCons("OK") <> 0 Then
        MDIForm1.CmdContAjuste.Picture = MDIForm1.ImgNao
    End If
    Set TblCons = Nothing
    Close
    '****************************************************************************************************************************
End Sub



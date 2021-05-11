VERSION 5.00
Object = "{0D623638-DBA2-11D1-B5DF-0060976089D0}#7.0#0"; "TDBG7.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form TelaCheques 
   Caption         =   "Relação de Pagamentos Pendentes"
   ClientHeight    =   4575
   ClientLeft      =   945
   ClientTop       =   1230
   ClientWidth     =   8925
   Icon            =   "TelaCheques.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   4575
   ScaleWidth      =   8925
   Begin Threed.SSPanel PanBordero 
      Height          =   1500
      Left            =   810
      TabIndex        =   44
      Top             =   1065
      Visible         =   0   'False
      Width           =   7350
      _Version        =   65536
      _ExtentX        =   12965
      _ExtentY        =   2646
      _StockProps     =   15
      Caption         =   "Borderô"
      ForeColor       =   12582912
      BackColor       =   14737632
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelInner      =   1
      Alignment       =   0
      Begin VB.CommandButton CmdEfetivar 
         Caption         =   "&Efetivar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   3900
         TabIndex        =   50
         Top             =   1050
         Width           =   1065
      End
      Begin VB.CommandButton CmdImpBordero 
         Caption         =   "I&mprimir"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   5025
         TabIndex        =   46
         Top             =   1050
         Width           =   1065
      End
      Begin VB.CommandButton CmdRetBordero 
         Caption         =   "&Retornar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   6150
         TabIndex        =   45
         Top             =   1050
         Width           =   1065
      End
      Begin MSDataListLib.DataCombo CboCCBordero 
         Bindings        =   "TelaCheques.frx":0442
         Height          =   330
         Left            =   1485
         TabIndex        =   47
         Top             =   555
         Width           =   5745
         _ExtentX        =   10134
         _ExtentY        =   582
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "desccombo"
         BoundColumn     =   "coco_cd_codigo"
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label LblCCBordero 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Conta Corrente:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   270
         Left            =   90
         TabIndex        =   48
         Top             =   585
         Width           =   1365
      End
   End
   Begin Threed.SSPanel PanCheque 
      Height          =   2760
      Left            =   840
      TabIndex        =   17
      Top             =   1065
      Visible         =   0   'False
      Width           =   7350
      _Version        =   65536
      _ExtentX        =   12965
      _ExtentY        =   4868
      _StockProps     =   15
      Caption         =   "Impressão de Cheque"
      ForeColor       =   12582912
      BackColor       =   14737632
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelInner      =   1
      Alignment       =   0
      Begin MSAdodcLib.Adodc Datnominal 
         Height          =   330
         Left            =   3315
         Top             =   1545
         Visible         =   0   'False
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   582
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
         Caption         =   "Datnominal"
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
      Begin VB.TextBox TxtCidade 
         Height          =   300
         Left            =   1485
         MaxLength       =   30
         TabIndex        =   11
         Top             =   840
         Width           =   2355
      End
      Begin VB.TextBox TxtNroCheque 
         Height          =   300
         Left            =   1485
         MaxLength       =   7
         TabIndex        =   10
         Top             =   510
         Width           =   945
      End
      Begin VB.TextBox TxtVerso 
         Enabled         =   0   'False
         Height          =   300
         Left            =   1485
         MaxLength       =   130
         TabIndex        =   14
         Top             =   1905
         Width           =   5730
      End
      Begin VB.CommandButton CmdRetornar 
         Caption         =   "&Retornar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   6105
         TabIndex        =   16
         Top             =   2280
         Width           =   1110
      End
      Begin VB.CommandButton CmdImpCheque 
         Caption         =   "I&mprimir"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   4920
         TabIndex        =   15
         Top             =   2280
         Width           =   1110
      End
      Begin MSDataListLib.DataCombo CboNominal 
         Bindings        =   "TelaCheques.frx":0459
         Height          =   315
         Left            =   1485
         TabIndex        =   13
         Top             =   1545
         Width           =   5745
         _ExtentX        =   10134
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         ListField       =   "banc_tx_descricao"
         BoundColumn     =   "banc_cd_codigo"
         Text            =   ""
      End
      Begin MSDataListLib.DataCombo CboCCorrente2 
         Bindings        =   "TelaCheques.frx":0472
         Height          =   330
         Left            =   1485
         TabIndex        =   12
         Top             =   1170
         Width           =   5745
         _ExtentX        =   10134
         _ExtentY        =   582
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "desccombo"
         BoundColumn     =   "coco_cd_codigo"
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSComCtl2.DTPicker DtpEmissao 
         Height          =   315
         Left            =   3900
         TabIndex        =   39
         Top             =   480
         Width           =   1245
         _ExtentX        =   2196
         _ExtentY        =   556
         _Version        =   393216
         DateIsNull      =   -1  'True
         Format          =   24772609
         CurrentDate     =   37460
      End
      Begin VB.Label LblVlCons2 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   "999.999,99"
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   6255
         TabIndex        =   43
         Top             =   495
         Visible         =   0   'False
         Width           =   945
      End
      Begin VB.Label LblVlCons 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Valor:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5520
         TabIndex        =   42
         Top             =   510
         Visible         =   0   'False
         Width           =   705
      End
      Begin VB.Label LblEmissao 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Emissão:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3105
         TabIndex        =   26
         Top             =   525
         Width           =   765
      End
      Begin VB.Label LblCCorrente 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Conta Corrente:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   270
         Left            =   90
         TabIndex        =   25
         Top             =   1200
         Width           =   1365
      End
      Begin VB.Label LblNominal 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Nominal:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   300
         TabIndex        =   21
         Top             =   1590
         Width           =   1155
      End
      Begin VB.Label LblCidade 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Cidade:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   720
         TabIndex        =   20
         Top             =   870
         Width           =   735
      End
      Begin VB.Label LblNroCheque 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Nº do Cheque:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   150
         TabIndex        =   19
         Top             =   525
         Width           =   1320
      End
      Begin VB.Label LblVerso 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Verso:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   150
         TabIndex        =   18
         Top             =   1935
         Width           =   1305
      End
   End
   Begin Threed.SSPanel PanVerso 
      Height          =   2520
      Left            =   945
      TabIndex        =   29
      Top             =   1170
      Visible         =   0   'False
      Width           =   7155
      _Version        =   65536
      _ExtentX        =   12621
      _ExtentY        =   4445
      _StockProps     =   15
      Caption         =   "Impressão de Versos"
      ForeColor       =   12582912
      BackColor       =   14737632
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelInner      =   1
      Alignment       =   0
      Begin VB.Frame FraNumCheque 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Nº do Cheque"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   750
         Left            =   1200
         TabIndex        =   34
         Top             =   555
         Width           =   4935
         Begin VB.TextBox TxtFim 
            Alignment       =   1  'Right Justify
            Height          =   285
            Left            =   3120
            TabIndex        =   36
            Top             =   300
            Width           =   825
         End
         Begin VB.TextBox TxtInicio 
            Alignment       =   1  'Right Justify
            Height          =   285
            Left            =   1440
            TabIndex        =   35
            Top             =   300
            Width           =   825
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
            Caption         =   "De:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   1005
            TabIndex        =   38
            Top             =   315
            Width           =   390
         End
         Begin VB.Label Label2 
            Alignment       =   2  'Center
            BackColor       =   &H00E0E0E0&
            Caption         =   "Até:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   2715
            TabIndex        =   37
            Top             =   315
            Width           =   375
         End
      End
      Begin VB.CommandButton CmdImprimeVerso 
         Caption         =   "I&mprimir"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   4680
         TabIndex        =   31
         Top             =   2010
         Width           =   1110
      End
      Begin VB.CommandButton CmdRetornaVerso 
         Caption         =   "&Retornar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   5865
         TabIndex        =   30
         Top             =   2010
         Width           =   1110
      End
      Begin MSDataListLib.DataCombo CboCCorrente 
         Bindings        =   "TelaCheques.frx":0489
         Height          =   330
         Left            =   930
         TabIndex        =   32
         Top             =   1530
         Width           =   6045
         _ExtentX        =   10663
         _ExtentY        =   582
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "desccombo"
         BoundColumn     =   "coco_cd_codigo"
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label LblStatus 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Banco:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   210
         TabIndex        =   33
         Top             =   1575
         Width           =   660
      End
   End
   Begin MSAdodcLib.Adodc DatConta 
      Height          =   330
      Left            =   8265
      Top             =   3555
      Visible         =   0   'False
      Width           =   2010
      _ExtentX        =   3545
      _ExtentY        =   582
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
      Caption         =   "DatConta"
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
   Begin Threed.SSPanel PanBotoes 
      Height          =   690
      Left            =   45
      TabIndex        =   22
      Top             =   3900
      Width           =   8790
      _Version        =   65536
      _ExtentX        =   15505
      _ExtentY        =   1217
      _StockProps     =   15
      BackColor       =   12632256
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
      Begin VB.CommandButton CmdNominal 
         Caption         =   "&Nominal"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   165
         TabIndex        =   0
         Top             =   15
         Width           =   1500
      End
      Begin VB.CommandButton CmdVerso 
         Caption         =   "&Verso"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   1886
         TabIndex        =   7
         Top             =   15
         Width           =   1500
      End
      Begin VB.CommandButton CmdImpVerso 
         Caption         =   "Im&p. Verso"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   165
         TabIndex        =   5
         Top             =   360
         Width           =   1500
      End
      Begin VB.CommandButton CmdSelTodos 
         Caption         =   "Sel. &Todos"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   3607
         TabIndex        =   4
         Top             =   360
         Width           =   1500
      End
      Begin VB.CommandButton CmdImprimir 
         Caption         =   "&Imprimir"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   5328
         TabIndex        =   8
         Top             =   360
         Width           =   1500
      End
      Begin VB.CommandButton CmdChConsol 
         Caption         =   "C&onsolidado"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   5328
         TabIndex        =   3
         Top             =   15
         Width           =   1500
      End
      Begin VB.CommandButton CmdChSel 
         Caption         =   "Se&quência"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   7050
         TabIndex        =   2
         Top             =   15
         Width           =   1500
      End
      Begin VB.CommandButton CmdCopia 
         BackColor       =   &H00000000&
         Caption         =   "&Cópia"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   1886
         TabIndex        =   6
         Top             =   360
         Width           =   1500
      End
      Begin VB.CommandButton CmdSair 
         Caption         =   "&Sair"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   7050
         TabIndex        =   9
         Top             =   360
         Width           =   1500
      End
      Begin VB.CommandButton CmdCheque 
         Caption         =   "&Único"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   3607
         TabIndex        =   1
         Top             =   15
         Width           =   1500
      End
      Begin VB.Label LblTotBordero1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Total:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   7110
         TabIndex        =   52
         Top             =   30
         Visible         =   0   'False
         Width           =   705
      End
      Begin VB.Label LblTotBordero2 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   "999.999,99"
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   7845
         TabIndex        =   51
         Top             =   15
         Visible         =   0   'False
         Width           =   945
      End
   End
   Begin Threed.SSFrame SSFrame1 
      Height          =   900
      Left            =   30
      TabIndex        =   23
      Top             =   -270
      Width           =   8790
      _Version        =   65536
      _ExtentX        =   15505
      _ExtentY        =   1587
      _StockProps     =   14
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Begin VB.CommandButton CmdPesquisar 
         Caption         =   "Pesquisar"
         Height          =   330
         Left            =   4485
         TabIndex        =   28
         Top             =   195
         Width           =   1020
      End
      Begin MSComCtl2.DTPicker DtpData 
         Height          =   315
         Left            =   3135
         TabIndex        =   40
         Top             =   210
         Width           =   1290
         _ExtentX        =   2275
         _ExtentY        =   556
         _Version        =   393216
         DateIsNull      =   -1  'True
         Format          =   24772609
         CurrentDate     =   37460
      End
      Begin MSComCtl2.DTPicker DtpEmissao2 
         Height          =   315
         Left            =   6030
         TabIndex        =   41
         Top             =   195
         Visible         =   0   'False
         Width           =   1365
         _ExtentX        =   2408
         _ExtentY        =   556
         _Version        =   393216
         DateIsNull      =   -1  'True
         Format          =   24772609
         CurrentDate     =   37460
      End
      Begin VB.Label LblEmissao2 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "EMISSÃO:"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400040&
         Height          =   195
         Index           =   2
         Left            =   5100
         TabIndex        =   27
         Top             =   255
         Visible         =   0   'False
         Width           =   915
      End
      Begin VB.Label LblPendentes 
         BackStyle       =   0  'Transparent
         Caption         =   "PAGAMENTOS PENDENTES ATÉ:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400040&
         Height          =   255
         Index           =   0
         Left            =   180
         TabIndex        =   24
         Top             =   255
         Width           =   3030
      End
   End
   Begin TrueDBGrid70.TDBGrid TDBGrid1 
      Height          =   3180
      Left            =   45
      TabIndex        =   49
      Top             =   675
      Width           =   8805
      _ExtentX        =   15531
      _ExtentY        =   5609
      _LayoutType     =   4
      _RowHeight      =   28
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Vencimento"
      Columns(0).DataField=   ""
      Columns(0).NumberFormat=   "dd/mm/yy"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Favorecido/Nominal"
      Columns(1).DataField=   ""
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Descrição"
      Columns(2).DataField=   ""
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Valor"
      Columns(3).DataField=   ""
      Columns(3).NumberFormat=   "Standard"
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "Desconto/Acréscimo"
      Columns(4).DataField=   ""
      Columns(4).NumberFormat=   "Standard"
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   80
      Columns(5)._MaxComboItems=   5
      Columns(5).ValueItems(0)._DefaultItem=   0
      Columns(5).ValueItems(0).Value=   "N"
      Columns(5).ValueItems(0).Value.vt=   8
      Columns(5).ValueItems(0).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
      Columns(5).ValueItems(0).DisplayValue(0)=   "bHQAACYEAABCTSYEAAAAAAAANgAAACgAAAASAAAAEgAAAAEAGAAAAAAA8AMAAAAAAAAAAAAAAAAA"
      Columns(5).ValueItems(0).DisplayValue(1)=   "AAAAAAD/////////////////////////////////////////////////////////////////////"
      Columns(5).ValueItems(0).DisplayValue(2)=   "//8AAP//////////////////////////////////////////////////////////////////////"
      Columns(5).ValueItems(0).DisplayValue(3)=   "/wAA////////////////////////////////////////////////////////////////////////"
      Columns(5).ValueItems(0).DisplayValue(4)=   "AAD///////////////////////////////////////////////////////////////////////8A"
      Columns(5).ValueItems(0).DisplayValue(5)=   "AP///////////4CAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgP///////////////wAA"
      Columns(5).ValueItems(0).DisplayValue(6)=   "////////////gICA////////////////////////////////////gICA////////////////AAD/"
      Columns(5).ValueItems(0).DisplayValue(7)=   "//////////+AgID///////////////////////////////////+AgID///////////////8AAP//"
      Columns(5).ValueItems(0).DisplayValue(8)=   "/////////4CAgP///////////////////////////////////4CAgP///////////////wAA////"
      Columns(5).ValueItems(0).DisplayValue(9)=   "////////gICA////////////////////////////////////gICA////////////////AAD/////"
      Columns(5).ValueItems(0).DisplayValue(10)=   "//////+AgID///////////////////////////////////+AgID///////////////8AAP//////"
      Columns(5).ValueItems(0).DisplayValue(11)=   "/////4CAgP///////////////////////////////////4CAgP///////////////wAA////////"
      Columns(5).ValueItems(0).DisplayValue(12)=   "////gICA////////////////////////////////////gICA////////////////AAD/////////"
      Columns(5).ValueItems(0).DisplayValue(13)=   "//+AgID///////////////////////////////////+AgID///////////////8AAP//////////"
      Columns(5).ValueItems(0).DisplayValue(14)=   "/4CAgP///////////////////////////////////4CAgP///////////////wAA////////////"
      Columns(5).ValueItems(0).DisplayValue(15)=   "gICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICA////////////////AAD/////////////"
      Columns(5).ValueItems(0).DisplayValue(16)=   "//////////////////////////////////////////////////////////8AAP//////////////"
      Columns(5).ValueItems(0).DisplayValue(17)=   "/////////////////////////////////////////////////////////wAA////////////////"
      Columns(5).ValueItems(0).DisplayValue(18)=   "////////////////////////////////////////////////////////AAA="
      Columns(5).ValueItems(0).DisplayValue.vt=   9
      Columns(5).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(5).ValueItems(1)._DefaultItem=   0
      Columns(5).ValueItems(1).Value=   "S"
      Columns(5).ValueItems(1).Value.vt=   8
      Columns(5).ValueItems(1).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
      Columns(5).ValueItems(1).DisplayValue(0)=   "bHQAABIEAABCTRIEAAAAAAAANgAAACgAAAARAAAAEwAAAAEAGAAAAAAA3AMAAAAAAAAAAAAAAAAA"
      Columns(5).ValueItems(1).DisplayValue(1)=   "AAAAAAD///////////////////////////////////////////////////////////////////8A"
      Columns(5).ValueItems(1).DisplayValue(2)=   "////////////////////////////////////////////////////////////////////AP//////"
      Columns(5).ValueItems(1).DisplayValue(3)=   "/////////////////////////////////////////////////////////////wD/////////////"
      Columns(5).ValueItems(1).DisplayValue(4)=   "//////////////////////////////////////////////////////8A////////////gICAgICA"
      Columns(5).ValueItems(1).DisplayValue(5)=   "gICAgICAgICAgICAgICAgICAgICAgICAgICA////////////AP///////////4CAgP//////////"
      Columns(5).ValueItems(1).DisplayValue(6)=   "/////////////////////////4CAgP///////////wD///////////+AgID///////////8AAAD/"
      Columns(5).ValueItems(1).DisplayValue(7)=   "//////////////////+AgID///////////8A////////////gICA////////AAAAAAAAAAAA////"
      Columns(5).ValueItems(1).DisplayValue(8)=   "////////////gICA////////////AP///////////4CAgP///wAAAAAAAAAAAAAAAAAAAP//////"
      Columns(5).ValueItems(1).DisplayValue(9)=   "/////4CAgP///////////wD///////////+AgID///8AAAAAAAD///8AAAAAAAAAAAD///////+A"
      Columns(5).ValueItems(1).DisplayValue(10)=   "gID///////////8A////////////gICA////AAAA////////////AAAAAAAAAAAA////gICA////"
      Columns(5).ValueItems(1).DisplayValue(11)=   "////////AP///////////4CAgP///////////////////////wAAAAAAAP///4CAgP//////////"
      Columns(5).ValueItems(1).DisplayValue(12)=   "/wD///////////+AgID///////////////////////////8AAAD///+AgID///////////8A////"
      Columns(5).ValueItems(1).DisplayValue(13)=   "////////gICA////////////////////////////////////gICA////////////AP//////////"
      Columns(5).ValueItems(1).DisplayValue(14)=   "/4CAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgP///////////wD/////////////////"
      Columns(5).ValueItems(1).DisplayValue(15)=   "//////////////////////////////////////////////////8A////////////////////////"
      Columns(5).ValueItems(1).DisplayValue(16)=   "////////////////////////////////////////////AP//////////////////////////////"
      Columns(5).ValueItems(1).DisplayValue(17)=   "/////////////////////////////////////wD/////////////////////////////////////"
      Columns(5).ValueItems(1).DisplayValue(18)=   "//////////////////////////////8A"
      Columns(5).ValueItems(1).DisplayValue.vt=   9
      Columns(5).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(5).ValueItems.Count=   2
      Columns(5).Caption=   "Seleção"
      Columns(5).DataField=   ""
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   0
      Columns(6)._MaxComboItems=   5
      Columns(6).Caption=   "Cód. Duplicata"
      Columns(6).DataField=   ""
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(7)._VlistStyle=   0
      Columns(7)._MaxComboItems=   5
      Columns(7).Caption=   "Banco Fornecedor"
      Columns(7).DataField=   ""
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(8)._VlistStyle=   0
      Columns(8)._MaxComboItems=   5
      Columns(8).Caption=   "Agência Fornecedor"
      Columns(8).DataField=   ""
      Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(9)._VlistStyle=   0
      Columns(9)._MaxComboItems=   5
      Columns(9).Caption=   "Nº Agência Fornecedor"
      Columns(9).DataField=   ""
      Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(10)._VlistStyle=   0
      Columns(10)._MaxComboItems=   5
      Columns(10).Caption=   "C/C Fornecedor"
      Columns(10).DataField=   ""
      Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(11)._VlistStyle=   0
      Columns(11)._MaxComboItems=   5
      Columns(11).Caption=   "Nota Fiscal"
      Columns(11).DataField=   ""
      Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(12)._VlistStyle=   0
      Columns(12)._MaxComboItems=   5
      Columns(12).Caption=   "Duplicata"
      Columns(12).DataField=   ""
      Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(13)._VlistStyle=   0
      Columns(13)._MaxComboItems=   5
      Columns(13).Caption=   "Fatura"
      Columns(13).DataField=   ""
      Columns(13)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(14)._VlistStyle=   0
      Columns(14)._MaxComboItems=   5
      Columns(14).Caption=   "Nº Doc. Pagto."
      Columns(14).DataField=   ""
      Columns(14)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(15)._VlistStyle=   0
      Columns(15)._MaxComboItems=   5
      Columns(15).Caption=   "CodContaCorrente"
      Columns(15).DataField=   ""
      Columns(15)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(16)._VlistStyle=   0
      Columns(16)._MaxComboItems=   5
      Columns(16).Caption=   "Conta Corrente"
      Columns(16).DataField=   ""
      Columns(16)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(17)._VlistStyle=   0
      Columns(17)._MaxComboItems=   5
      Columns(17).Caption=   "TipoDoc"
      Columns(17).DataField=   ""
      Columns(17)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(18)._VlistStyle=   0
      Columns(18)._MaxComboItems=   5
      Columns(18).Caption=   "Verso"
      Columns(18).DataField=   ""
      Columns(18)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(19)._VlistStyle=   0
      Columns(19)._MaxComboItems=   5
      Columns(19).Caption=   "Consolidado"
      Columns(19).DataField=   ""
      Columns(19)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   20
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   3
      Splits(0).RecordSelectorWidth=   503
      Splits(0).AllowColMove=   -1  'True
      Splits(0).FetchRowStyle=   -1  'True
      Splits(0).DividerColor=   12632256
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=20"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=1905"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1826"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=1049105"
      Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
      Splits(0)._ColumnProps(7)=   "Column(0).AllowFocus=0"
      Splits(0)._ColumnProps(8)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(9)=   "Column(1).Width=3863"
      Splits(0)._ColumnProps(10)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(11)=   "Column(1)._WidthInPix=3784"
      Splits(0)._ColumnProps(12)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(13)=   "Column(1)._ColStyle=1049104"
      Splits(0)._ColumnProps(14)=   "Column(1).WrapText=1"
      Splits(0)._ColumnProps(15)=   "Column(1).AllowFocus=0"
      Splits(0)._ColumnProps(16)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(17)=   "Column(2).Width=3916"
      Splits(0)._ColumnProps(18)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(19)=   "Column(2)._WidthInPix=3836"
      Splits(0)._ColumnProps(20)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(21)=   "Column(2)._ColStyle=1049104"
      Splits(0)._ColumnProps(22)=   "Column(2).WrapText=1"
      Splits(0)._ColumnProps(23)=   "Column(2).AllowFocus=0"
      Splits(0)._ColumnProps(24)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(25)=   "Column(3).Width=1958"
      Splits(0)._ColumnProps(26)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(27)=   "Column(3)._WidthInPix=1879"
      Splits(0)._ColumnProps(28)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(29)=   "Column(3)._ColStyle=1049362"
      Splits(0)._ColumnProps(30)=   "Column(3).WrapText=1"
      Splits(0)._ColumnProps(31)=   "Column(3).AllowFocus=0"
      Splits(0)._ColumnProps(32)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(33)=   "Column(4).Width=1826"
      Splits(0)._ColumnProps(34)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(35)=   "Column(4)._WidthInPix=1746"
      Splits(0)._ColumnProps(36)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(37)=   "Column(4)._ColStyle=1049362"
      Splits(0)._ColumnProps(38)=   "Column(4).WrapText=1"
      Splits(0)._ColumnProps(39)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(40)=   "Column(5).Width=1402"
      Splits(0)._ColumnProps(41)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(42)=   "Column(5)._WidthInPix=1323"
      Splits(0)._ColumnProps(43)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(44)=   "Column(5)._ColStyle=1049105"
      Splits(0)._ColumnProps(45)=   "Column(5).WrapText=1"
      Splits(0)._ColumnProps(46)=   "Column(5).AllowFocus=0"
      Splits(0)._ColumnProps(47)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(48)=   "Column(6).Width=2725"
      Splits(0)._ColumnProps(49)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(50)=   "Column(6)._WidthInPix=2646"
      Splits(0)._ColumnProps(51)=   "Column(6)._EditAlways=0"
      Splits(0)._ColumnProps(52)=   "Column(6)._ColStyle=1048848"
      Splits(0)._ColumnProps(53)=   "Column(6).Visible=0"
      Splits(0)._ColumnProps(54)=   "Column(6).WrapText=1"
      Splits(0)._ColumnProps(55)=   "Column(6).Order=7"
      Splits(0)._ColumnProps(56)=   "Column(7).Width=2725"
      Splits(0)._ColumnProps(57)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(58)=   "Column(7)._WidthInPix=2646"
      Splits(0)._ColumnProps(59)=   "Column(7)._EditAlways=0"
      Splits(0)._ColumnProps(60)=   "Column(7)._ColStyle=1048848"
      Splits(0)._ColumnProps(61)=   "Column(7).Visible=0"
      Splits(0)._ColumnProps(62)=   "Column(7).WrapText=1"
      Splits(0)._ColumnProps(63)=   "Column(7).Order=8"
      Splits(0)._ColumnProps(64)=   "Column(8).Width=2725"
      Splits(0)._ColumnProps(65)=   "Column(8).DividerColor=0"
      Splits(0)._ColumnProps(66)=   "Column(8)._WidthInPix=2646"
      Splits(0)._ColumnProps(67)=   "Column(8)._EditAlways=0"
      Splits(0)._ColumnProps(68)=   "Column(8)._ColStyle=1048848"
      Splits(0)._ColumnProps(69)=   "Column(8).Visible=0"
      Splits(0)._ColumnProps(70)=   "Column(8).WrapText=1"
      Splits(0)._ColumnProps(71)=   "Column(8).Order=9"
      Splits(0)._ColumnProps(72)=   "Column(9).Width=2725"
      Splits(0)._ColumnProps(73)=   "Column(9).DividerColor=0"
      Splits(0)._ColumnProps(74)=   "Column(9)._WidthInPix=2646"
      Splits(0)._ColumnProps(75)=   "Column(9)._EditAlways=0"
      Splits(0)._ColumnProps(76)=   "Column(9)._ColStyle=1048848"
      Splits(0)._ColumnProps(77)=   "Column(9).Visible=0"
      Splits(0)._ColumnProps(78)=   "Column(9).WrapText=1"
      Splits(0)._ColumnProps(79)=   "Column(9).Order=10"
      Splits(0)._ColumnProps(80)=   "Column(10).Width=2725"
      Splits(0)._ColumnProps(81)=   "Column(10).DividerColor=0"
      Splits(0)._ColumnProps(82)=   "Column(10)._WidthInPix=2646"
      Splits(0)._ColumnProps(83)=   "Column(10)._EditAlways=0"
      Splits(0)._ColumnProps(84)=   "Column(10)._ColStyle=1048848"
      Splits(0)._ColumnProps(85)=   "Column(10).Visible=0"
      Splits(0)._ColumnProps(86)=   "Column(10).WrapText=1"
      Splits(0)._ColumnProps(87)=   "Column(10).Order=11"
      Splits(0)._ColumnProps(88)=   "Column(11).Width=2725"
      Splits(0)._ColumnProps(89)=   "Column(11).DividerColor=0"
      Splits(0)._ColumnProps(90)=   "Column(11)._WidthInPix=2646"
      Splits(0)._ColumnProps(91)=   "Column(11)._EditAlways=0"
      Splits(0)._ColumnProps(92)=   "Column(11)._ColStyle=1048848"
      Splits(0)._ColumnProps(93)=   "Column(11).Visible=0"
      Splits(0)._ColumnProps(94)=   "Column(11).WrapText=1"
      Splits(0)._ColumnProps(95)=   "Column(11).Order=12"
      Splits(0)._ColumnProps(96)=   "Column(12).Width=2725"
      Splits(0)._ColumnProps(97)=   "Column(12).DividerColor=0"
      Splits(0)._ColumnProps(98)=   "Column(12)._WidthInPix=2646"
      Splits(0)._ColumnProps(99)=   "Column(12)._EditAlways=0"
      Splits(0)._ColumnProps(100)=   "Column(12)._ColStyle=1048848"
      Splits(0)._ColumnProps(101)=   "Column(12).Visible=0"
      Splits(0)._ColumnProps(102)=   "Column(12).WrapText=1"
      Splits(0)._ColumnProps(103)=   "Column(12).Order=13"
      Splits(0)._ColumnProps(104)=   "Column(13).Width=2725"
      Splits(0)._ColumnProps(105)=   "Column(13).DividerColor=0"
      Splits(0)._ColumnProps(106)=   "Column(13)._WidthInPix=2646"
      Splits(0)._ColumnProps(107)=   "Column(13)._EditAlways=0"
      Splits(0)._ColumnProps(108)=   "Column(13)._ColStyle=1048848"
      Splits(0)._ColumnProps(109)=   "Column(13).Visible=0"
      Splits(0)._ColumnProps(110)=   "Column(13).WrapText=1"
      Splits(0)._ColumnProps(111)=   "Column(13).Order=14"
      Splits(0)._ColumnProps(112)=   "Column(14).Width=1667"
      Splits(0)._ColumnProps(113)=   "Column(14).DividerColor=0"
      Splits(0)._ColumnProps(114)=   "Column(14)._WidthInPix=1588"
      Splits(0)._ColumnProps(115)=   "Column(14)._EditAlways=0"
      Splits(0)._ColumnProps(116)=   "Column(14)._ColStyle=1049104"
      Splits(0)._ColumnProps(117)=   "Column(14).WrapText=1"
      Splits(0)._ColumnProps(118)=   "Column(14).Order=15"
      Splits(0)._ColumnProps(119)=   "Column(15).Width=2725"
      Splits(0)._ColumnProps(120)=   "Column(15).DividerColor=0"
      Splits(0)._ColumnProps(121)=   "Column(15)._WidthInPix=2646"
      Splits(0)._ColumnProps(122)=   "Column(15)._EditAlways=0"
      Splits(0)._ColumnProps(123)=   "Column(15)._ColStyle=1048848"
      Splits(0)._ColumnProps(124)=   "Column(15).Visible=0"
      Splits(0)._ColumnProps(125)=   "Column(15).WrapText=1"
      Splits(0)._ColumnProps(126)=   "Column(15).Order=16"
      Splits(0)._ColumnProps(127)=   "Column(16).Width=2725"
      Splits(0)._ColumnProps(128)=   "Column(16).DividerColor=0"
      Splits(0)._ColumnProps(129)=   "Column(16)._WidthInPix=2646"
      Splits(0)._ColumnProps(130)=   "Column(16)._EditAlways=0"
      Splits(0)._ColumnProps(131)=   "Column(16)._ColStyle=1048848"
      Splits(0)._ColumnProps(132)=   "Column(16).WrapText=1"
      Splits(0)._ColumnProps(133)=   "Column(16).Order=17"
      Splits(0)._ColumnProps(134)=   "Column(17).Width=2725"
      Splits(0)._ColumnProps(135)=   "Column(17).DividerColor=0"
      Splits(0)._ColumnProps(136)=   "Column(17)._WidthInPix=2646"
      Splits(0)._ColumnProps(137)=   "Column(17)._EditAlways=0"
      Splits(0)._ColumnProps(138)=   "Column(17).AllowSizing=0"
      Splits(0)._ColumnProps(139)=   "Column(17)._ColStyle=1048848"
      Splits(0)._ColumnProps(140)=   "Column(17).Visible=0"
      Splits(0)._ColumnProps(141)=   "Column(17).WrapText=1"
      Splits(0)._ColumnProps(142)=   "Column(17).AllowFocus=0"
      Splits(0)._ColumnProps(143)=   "Column(17).Order=18"
      Splits(0)._ColumnProps(144)=   "Column(18).Width=2725"
      Splits(0)._ColumnProps(145)=   "Column(18).DividerColor=0"
      Splits(0)._ColumnProps(146)=   "Column(18)._WidthInPix=2646"
      Splits(0)._ColumnProps(147)=   "Column(18)._EditAlways=0"
      Splits(0)._ColumnProps(148)=   "Column(18)._ColStyle=1048848"
      Splits(0)._ColumnProps(149)=   "Column(18).Visible=0"
      Splits(0)._ColumnProps(150)=   "Column(18).WrapText=1"
      Splits(0)._ColumnProps(151)=   "Column(18).Order=19"
      Splits(0)._ColumnProps(152)=   "Column(19).Width=2725"
      Splits(0)._ColumnProps(153)=   "Column(19).DividerColor=0"
      Splits(0)._ColumnProps(154)=   "Column(19)._WidthInPix=2646"
      Splits(0)._ColumnProps(155)=   "Column(19)._EditAlways=0"
      Splits(0)._ColumnProps(156)=   "Column(19)._ColStyle=1048848"
      Splits(0)._ColumnProps(157)=   "Column(19).Visible=0"
      Splits(0)._ColumnProps(158)=   "Column(19).WrapText=1"
      Splits(0)._ColumnProps(159)=   "Column(19).Order=20"
      Splits.Count    =   1
      PrintInfos(0)._StateFlags=   0
      PrintInfos(0).Name=   "piInternal 0"
      PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageHeaderHeight=   0
      PrintInfos(0).PageFooterHeight=   0
      PrintInfos.Count=   1
      DataMode        =   4
      DefColWidth     =   1,134
      HeadLines       =   2
      FootLines       =   1
      MultipleLines   =   0
      CellTipsWidth   =   0
      DeadAreaBackColor=   12632256
      RowDividerColor =   12632256
      RowSubDividerColor=   12632256
      DirectionAfterEnter=   1
      MaxRows         =   250000
      _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
      _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=0,.valignment=0,.bgcolor=&H80000005&"
      _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
      _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
      _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=0,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
      _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33"
      _StyleDefs(7)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37"
      _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=34,.bold=-1,.fontsize=825,.italic=0"
      _StyleDefs(9)   =   ":id=2,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(10)  =   ":id=2,.fontname=MS Sans Serif"
      _StyleDefs(11)  =   "FooterStyle:id=3,.parent=1,.namedParent=35"
      _StyleDefs(12)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(13)  =   "SelectedStyle:id=6,.parent=1,.namedParent=36"
      _StyleDefs(14)  =   "EditorStyle:id=7,.parent=1"
      _StyleDefs(15)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=38"
      _StyleDefs(16)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=39"
      _StyleDefs(17)  =   "OddRowStyle:id=10,.parent=1,.namedParent=40"
      _StyleDefs(18)  =   "RecordSelectorStyle:id=11,.parent=2,.namedParent=41"
      _StyleDefs(19)  =   "FilterBarStyle:id=12,.parent=1,.namedParent=42"
      _StyleDefs(20)  =   "Splits(0).Style:id=43,.parent=1,.valignment=2,.wraptext=-1"
      _StyleDefs(21)  =   "Splits(0).CaptionStyle:id=52,.parent=4"
      _StyleDefs(22)  =   "Splits(0).HeadingStyle:id=44,.parent=2"
      _StyleDefs(23)  =   "Splits(0).FooterStyle:id=45,.parent=3"
      _StyleDefs(24)  =   "Splits(0).InactiveStyle:id=46,.parent=5"
      _StyleDefs(25)  =   "Splits(0).SelectedStyle:id=48,.parent=6"
      _StyleDefs(26)  =   "Splits(0).EditorStyle:id=47,.parent=7"
      _StyleDefs(27)  =   "Splits(0).HighlightRowStyle:id=49,.parent=8"
      _StyleDefs(28)  =   "Splits(0).EvenRowStyle:id=50,.parent=9"
      _StyleDefs(29)  =   "Splits(0).OddRowStyle:id=51,.parent=10"
      _StyleDefs(30)  =   "Splits(0).RecordSelectorStyle:id=53,.parent=11"
      _StyleDefs(31)  =   "Splits(0).FilterBarStyle:id=54,.parent=12"
      _StyleDefs(32)  =   "Splits(0).Columns(0).Style:id=28,.parent=43,.alignment=2,.valignment=2"
      _StyleDefs(33)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=44,.alignment=2"
      _StyleDefs(34)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=45"
      _StyleDefs(35)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=47"
      _StyleDefs(36)  =   "Splits(0).Columns(1).Style:id=32,.parent=43,.alignment=0,.valignment=2"
      _StyleDefs(37)  =   "Splits(0).Columns(1).HeadingStyle:id=29,.parent=44,.alignment=2"
      _StyleDefs(38)  =   "Splits(0).Columns(1).FooterStyle:id=30,.parent=45"
      _StyleDefs(39)  =   "Splits(0).Columns(1).EditorStyle:id=31,.parent=47"
      _StyleDefs(40)  =   "Splits(0).Columns(2).Style:id=58,.parent=43,.alignment=0,.valignment=2"
      _StyleDefs(41)  =   "Splits(0).Columns(2).HeadingStyle:id=55,.parent=44,.alignment=2"
      _StyleDefs(42)  =   "Splits(0).Columns(2).FooterStyle:id=56,.parent=45"
      _StyleDefs(43)  =   "Splits(0).Columns(2).EditorStyle:id=57,.parent=47"
      _StyleDefs(44)  =   "Splits(0).Columns(3).Style:id=66,.parent=43,.alignment=1,.valignment=2"
      _StyleDefs(45)  =   "Splits(0).Columns(3).HeadingStyle:id=63,.parent=44,.alignment=1"
      _StyleDefs(46)  =   "Splits(0).Columns(3).FooterStyle:id=64,.parent=45"
      _StyleDefs(47)  =   "Splits(0).Columns(3).EditorStyle:id=65,.parent=47"
      _StyleDefs(48)  =   "Splits(0).Columns(4).Style:id=82,.parent=43,.alignment=1"
      _StyleDefs(49)  =   "Splits(0).Columns(4).HeadingStyle:id=79,.parent=44,.alignment=1"
      _StyleDefs(50)  =   "Splits(0).Columns(4).FooterStyle:id=80,.parent=45"
      _StyleDefs(51)  =   "Splits(0).Columns(4).EditorStyle:id=81,.parent=47"
      _StyleDefs(52)  =   "Splits(0).Columns(5).Style:id=70,.parent=43,.alignment=2,.valignment=2"
      _StyleDefs(53)  =   "Splits(0).Columns(5).HeadingStyle:id=67,.parent=44,.alignment=2"
      _StyleDefs(54)  =   "Splits(0).Columns(5).FooterStyle:id=68,.parent=45"
      _StyleDefs(55)  =   "Splits(0).Columns(5).EditorStyle:id=69,.parent=47"
      _StyleDefs(56)  =   "Splits(0).Columns(6).Style:id=78,.parent=43,.alignment=0,.valignment=2"
      _StyleDefs(57)  =   "Splits(0).Columns(6).HeadingStyle:id=75,.parent=44"
      _StyleDefs(58)  =   "Splits(0).Columns(6).FooterStyle:id=76,.parent=45"
      _StyleDefs(59)  =   "Splits(0).Columns(6).EditorStyle:id=77,.parent=47"
      _StyleDefs(60)  =   "Splits(0).Columns(7).Style:id=86,.parent=43,.alignment=0,.valignment=2"
      _StyleDefs(61)  =   "Splits(0).Columns(7).HeadingStyle:id=83,.parent=44"
      _StyleDefs(62)  =   "Splits(0).Columns(7).FooterStyle:id=84,.parent=45"
      _StyleDefs(63)  =   "Splits(0).Columns(7).EditorStyle:id=85,.parent=47"
      _StyleDefs(64)  =   "Splits(0).Columns(8).Style:id=16,.parent=43"
      _StyleDefs(65)  =   "Splits(0).Columns(8).HeadingStyle:id=13,.parent=44"
      _StyleDefs(66)  =   "Splits(0).Columns(8).FooterStyle:id=14,.parent=45"
      _StyleDefs(67)  =   "Splits(0).Columns(8).EditorStyle:id=15,.parent=47"
      _StyleDefs(68)  =   "Splits(0).Columns(9).Style:id=20,.parent=43"
      _StyleDefs(69)  =   "Splits(0).Columns(9).HeadingStyle:id=17,.parent=44"
      _StyleDefs(70)  =   "Splits(0).Columns(9).FooterStyle:id=18,.parent=45"
      _StyleDefs(71)  =   "Splits(0).Columns(9).EditorStyle:id=19,.parent=47"
      _StyleDefs(72)  =   "Splits(0).Columns(10).Style:id=24,.parent=43"
      _StyleDefs(73)  =   "Splits(0).Columns(10).HeadingStyle:id=21,.parent=44"
      _StyleDefs(74)  =   "Splits(0).Columns(10).FooterStyle:id=22,.parent=45"
      _StyleDefs(75)  =   "Splits(0).Columns(10).EditorStyle:id=23,.parent=47"
      _StyleDefs(76)  =   "Splits(0).Columns(11).Style:id=94,.parent=43,.alignment=0,.valignment=2"
      _StyleDefs(77)  =   "Splits(0).Columns(11).HeadingStyle:id=91,.parent=44"
      _StyleDefs(78)  =   "Splits(0).Columns(11).FooterStyle:id=92,.parent=45"
      _StyleDefs(79)  =   "Splits(0).Columns(11).EditorStyle:id=93,.parent=47"
      _StyleDefs(80)  =   "Splits(0).Columns(12).Style:id=98,.parent=43,.alignment=0,.valignment=2"
      _StyleDefs(81)  =   "Splits(0).Columns(12).HeadingStyle:id=95,.parent=44"
      _StyleDefs(82)  =   "Splits(0).Columns(12).FooterStyle:id=96,.parent=45"
      _StyleDefs(83)  =   "Splits(0).Columns(12).EditorStyle:id=97,.parent=47"
      _StyleDefs(84)  =   "Splits(0).Columns(13).Style:id=62,.parent=43"
      _StyleDefs(85)  =   "Splits(0).Columns(13).HeadingStyle:id=59,.parent=44"
      _StyleDefs(86)  =   "Splits(0).Columns(13).FooterStyle:id=60,.parent=45"
      _StyleDefs(87)  =   "Splits(0).Columns(13).EditorStyle:id=61,.parent=47"
      _StyleDefs(88)  =   "Splits(0).Columns(14).Style:id=74,.parent=43"
      _StyleDefs(89)  =   "Splits(0).Columns(14).HeadingStyle:id=71,.parent=44,.alignment=2"
      _StyleDefs(90)  =   "Splits(0).Columns(14).FooterStyle:id=72,.parent=45"
      _StyleDefs(91)  =   "Splits(0).Columns(14).EditorStyle:id=73,.parent=47"
      _StyleDefs(92)  =   "Splits(0).Columns(15).Style:id=90,.parent=43"
      _StyleDefs(93)  =   "Splits(0).Columns(15).HeadingStyle:id=87,.parent=44"
      _StyleDefs(94)  =   "Splits(0).Columns(15).FooterStyle:id=88,.parent=45"
      _StyleDefs(95)  =   "Splits(0).Columns(15).EditorStyle:id=89,.parent=47"
      _StyleDefs(96)  =   "Splits(0).Columns(16).Style:id=102,.parent=43"
      _StyleDefs(97)  =   "Splits(0).Columns(16).HeadingStyle:id=99,.parent=44"
      _StyleDefs(98)  =   "Splits(0).Columns(16).FooterStyle:id=100,.parent=45"
      _StyleDefs(99)  =   "Splits(0).Columns(16).EditorStyle:id=101,.parent=47"
      _StyleDefs(100) =   "Splits(0).Columns(17).Style:id=114,.parent=43"
      _StyleDefs(101) =   "Splits(0).Columns(17).HeadingStyle:id=111,.parent=44"
      _StyleDefs(102) =   "Splits(0).Columns(17).FooterStyle:id=112,.parent=45"
      _StyleDefs(103) =   "Splits(0).Columns(17).EditorStyle:id=113,.parent=47"
      _StyleDefs(104) =   "Splits(0).Columns(18).Style:id=106,.parent=43"
      _StyleDefs(105) =   "Splits(0).Columns(18).HeadingStyle:id=103,.parent=44"
      _StyleDefs(106) =   "Splits(0).Columns(18).FooterStyle:id=104,.parent=45"
      _StyleDefs(107) =   "Splits(0).Columns(18).EditorStyle:id=105,.parent=47"
      _StyleDefs(108) =   "Splits(0).Columns(19).Style:id=110,.parent=43"
      _StyleDefs(109) =   "Splits(0).Columns(19).HeadingStyle:id=107,.parent=44"
      _StyleDefs(110) =   "Splits(0).Columns(19).FooterStyle:id=108,.parent=45"
      _StyleDefs(111) =   "Splits(0).Columns(19).EditorStyle:id=109,.parent=47"
      _StyleDefs(112) =   "Named:id=33:Normal"
      _StyleDefs(113) =   ":id=33,.parent=0"
      _StyleDefs(114) =   "Named:id=34:Heading"
      _StyleDefs(115) =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(116) =   ":id=34,.wraptext=-1"
      _StyleDefs(117) =   "Named:id=35:Footing"
      _StyleDefs(118) =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(119) =   "Named:id=36:Selected"
      _StyleDefs(120) =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(121) =   "Named:id=37:Caption"
      _StyleDefs(122) =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(123) =   "Named:id=38:HighlightRow"
      _StyleDefs(124) =   ":id=38,.parent=33,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
      _StyleDefs(125) =   "Named:id=39:EvenRow"
      _StyleDefs(126) =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(127) =   "Named:id=40:OddRow"
      _StyleDefs(128) =   ":id=40,.parent=33"
      _StyleDefs(129) =   "Named:id=41:RecordSelector"
      _StyleDefs(130) =   ":id=41,.parent=34"
      _StyleDefs(131) =   "Named:id=42:FilterBar"
      _StyleDefs(132) =   ":id=42,.parent=33"
   End
End
Attribute VB_Name = "TelaCheques"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Vetor1 As New XArray
Dim ResForm As Object
Dim TipoCh As String 'Indica o tipo de impressão do cheque
                     'U:somente um cheque será impresso
                     'S:somente os cheques selecionados serão impressos
                     'C:será impresso um cheque consolidado
Dim XContCorrente As Integer 'Armazena o código da conta corrente
Dim XCidade As String, XVerso As String
Dim CarregouGrid As Boolean 'Indica se o grid já foi carregado ou não
Dim XFT_BORDERO As String
'*****************************************************************************************
'Variaveis que guardarão valores específicos de cada formulário
Dim PrimeiraVez As Boolean

Dim FRM_ContFil As Integer ' Contador que armazena o número de filtros ativos
Dim FRM_Ordem As String ' Nome do Campo que tem a chave da Tabela ativa
Dim FRM_Campos_Obrig As String ' Lista dos campos que são obrigatórios na tabela
Dim FRM_TipoVar As String ' Tipo do campo a ser filtrado
Dim FRM_FiltroOrig As String ' Indica os filtros determinados pelo próprio sistema
Dim FRM_FiltroAtual As String ' Indica o filtro atual da tabela corrente
Dim FRM_filtra_especial As Integer ' Indica se a tabela utilizada possui filtros pré-definidos pelo sistema em FiltroOrig
Dim FRM_Tem_Filtro As Boolean ' Informa se já foi relizado um filtro na tabela pelo usuário
Dim FRM_ConTelaOrdem As Integer ' Indica o número de chaves utilizados para ordenação
Dim FRM_Quantid As Long  ' Quantidade de registros da tabela
Dim FRM_Filtrou As Boolean ' Informa se Algum campo foi filtrado
Dim FRM_Ordens() As Integer    ' Vetor que mantem a ordem dos campos
Dim FRM_Filtros() As String ' Array para armazenar os Filtros da Tabela

Dim FRM_BarraFerramentasPressionada As Boolean
Dim FRM_VariasVezes As Boolean    'Indica se vai executar a insercao na TelaPadrao varias ou uma vez
Dim FRM_XInserir As String        'Flag para identificar se entrou na rotina para inserir ou alterar ('I'Inserir, 'A'Alterar, 'C'Consultar)
Dim FRM_XOrigem As String         'Identifica a origem (que formulario) chamou o formulário ativo
Dim FRM_SQLAtivo As String        'Atualizar o SQL Ativo após modificações de filtro e ordem

Sub subAjustarTela()
    Formulario.Top = 1015
    Formulario.Height = Resolucaoy - 1380
    Formulario.Width = ResolucaoX - 50
    Formulario.Left = 5
    Formulario.TDBGrid1.Top = Formulario.SSFrame1.Top + Formulario.SSFrame1.Height + 45
    Formulario.TDBGrid1.Left = 75
    Formulario.TDBGrid1.Width = Formulario.Width - 300
    Formulario.TDBGrid1.Height = Formulario.Height - Formulario.TDBGrid1.Top - Formulario.PanBotoes.Height - 450
    Formulario.PanBotoes.Top = Formulario.TDBGrid1.Top + Formulario.TDBGrid1.Height + 50
    Formulario.PanBotoes.Left = 75 + (Formulario.TDBGrid1.Width - Formulario.PanBotoes.Width) / 2
    'Formulario.SSFrame1.Left = 75 + (Formulario.TDBGrid1.Width - Formulario.SSFrame1.Width) / 2
    Formulario.SSFrame1.Left = 75
    Formulario.SSFrame1.Width = Formulario.Width - 300
End Sub

Sub subCarregaVetorGrid(Sql As String, VetorCampos As Variant, Vetor As XArray, Grid As TDBGrid)   'Carrega o vetores
    Dim ResAvaliacao As Object
    Dim Cont As Integer
    Dim x As Integer
    
    'Carrega os valores no vetor
    
    'sql - string sql com a tabela ou consulta para carregar o vetor e o grid
    'VetorCampos - vetor simples com os campos na respectiva ordem do grid
    'Vetor - vetor que será preenchido
    'Grid - grid que será preenchido
    
    SubQOpenRecordset ResAvaliacao, Sql, Estatico
    Vetor.ReDim 0, 0, 0, Grid.Columns.Count - 1
    Vetor.Clear
    Grid.Array = Vetor
    i = 0
    
    If Not (ResAvaliacao.EOF And ResAvaliacao.BOF) Then
        ResAvaliacao.MoveFirst
        Do While Not ResAvaliacao.EOF
            If Vetor.UpperBound(1) <> 0 Or Vetor(0, 0) <> Empty Then
                Vetor.Insert 1, Vetor.UpperBound(1) + 1
            End If
            Cont = Vetor.UpperBound(1)
            For x = 0 To Grid.Columns.Count - 3
                subSetaVal Vetor, Cont, x, FunNulo(ResAvaliacao(VetorCampos(x)))
            Next
            ResAvaliacao.MoveNext
        Loop
        
        With Grid
            .ReBind
        End With
        
    End If
    ResAvaliacao.Close
End Sub




Sub subImpChCons()
   'Essa função imprime um cheque consolidado, contendo o valor total de todos os
   'cheques selecionados

    On Error GoTo TrataErro:
    Dim TamanhoPapel As Single
    Dim LargPapel As Single, AltPapel As Single
    Dim VlTotal As Double 'Valor total dos cheques consolidados
    Dim XLL_CODDUPL As Long
    
    Printer.ScaleMode = 7  'vbCentimeters

    Printer.Orientation = 1  'Portrait
 
    TamanhoPapel = Printer.PaperSize
    LargPapel = 17.5 / 567 'Convertendo Twips para Cms
    AltPapel = 7.6 / 567 'Convertendo Twips para Cms
    
    VlTotal = 0
    
    '***************CONTABILIDADE*******************
    'possui o módulo de contabilidade
    If XGB_PQUALICONT Then
        If funMesFechado(DtpEmissao.Value) <> "A" Then
            MsgBox "Não é possível efetivar o pagamento nessa data, pois o mês contábil já foi fechado. " _
                + Chr(13) + "Entre em contato com a Contabilidade.", vbCritical, "ATENÇÃO"
            Exit Sub
        End If
    End If
    '***********************************************
    TDBGrid1.MoveFirst
    While Not (TDBGrid1.EOF)
        If (TDBGrid1.Columns("Seleção").Value = "S") And (TDBGrid1.Columns("Nº Doc. Pagto.") = "") Then
            If TDBGrid1.Columns("Desconto/Acréscimo") <> "" Then
                VlTotal = VlTotal + (CDbl(TDBGrid1.Columns("valor").Value) + CDbl(TDBGrid1.Columns("Desconto/Acréscimo").Value))
            Else
                VlTotal = VlTotal + CDbl(TDBGrid1.Columns("Valor").Value)
            End If
            Conexao.Execute "UPDATE Duplicatas SET dupl_tx_docpagrec = '" & Format(TxtNroCheque.Text, "0000000") & "',dupl_tx_status = 'R', dupl_dt_pagrec = " & FunNuloData(DtpEmissao.Value, NomeSgbd) & "," & _
                            "coco_cd_codigo='" & CboCCorrente2.BoundText & "' WHERE  dupl_cd_duplicata= " & TDBGrid1.Columns("Cód. Duplicata").Value
            TDBGrid1.Columns("Nº Doc. Pagto.") = TxtNroCheque.Text
            TDBGrid1.Columns("CodContaCorrente") = CboCCorrente2.BoundText
            TDBGrid1.Columns("Conta Corrente") = CboCCorrente2.Text
            TDBGrid1.Columns("Consolidado") = "S"
            'TDBGrid1.Columns(18) = "S"
            subAtualizaNotasFiscais (TDBGrid1.Columns("Fatura"))
            XLL_CODDUPL = TDBGrid1.Columns("Cód. Duplicata").Value
        End If
        TDBGrid1.MoveNext
    Wend
    
    '***************CONTABILIDADE*******************
'    If XGT_TIPOEXPORTACAO = "PC" Then 'Provisão e Caixa
'        SubBaseCaixaProvisionado XLL_CODDUPL, DtpEmissao.Value, True
'    Else 'Base Caixa
'        SubBaseCaixa XLL_CODDUPL, DtpEmissao.Value, True
'    End If
    SubContabilizarParcela XLL_CODDUPL, DtpEmissao.Value, True
    '***********************************************
    
    funImprimeCheque Formulario, VlTotal, DatConta.Recordset.Fields("banc_cd_codigo"), FunNulo(TxtCidade.Text), FunNulo(CboNominal.Text), Format(DtpEmissao.Value, "dd/mm/yy")

    Printer.PaperSize = TamanhoPapel
    
    If TxtVerso.Text <> "" Then
        Conexao.Execute "INSERT INTO VersoCheques(coco_cd_codigo,vech_tx_numcheque,vech_tx_descricaonominal,vech_tx_descricaoverso) " & _
        " VALUES (" & CboCCorrente2.BoundText & ",'" & Format(TxtNroCheque.Text, "0000000") & "','" & FunNulo(CboNominal.Text) & "','" & TxtVerso.Text & "')"
        
        TDBGrid1.MoveFirst
        While Not (TDBGrid1.EOF)
            If (TDBGrid1.Columns("Nº Doc. Pagto.")) = TxtNroCheque.Text Then
                'TDBGrid1.Columns("NumDocPagto") = Format(TxtNroCheque.Text, "V0000000")
                TDBGrid1.Columns("Verso") = "S"
            End If
            TDBGrid1.MoveNext
        Wend
    End If
Exit Sub

TrataErro:
    funTrataErros (ComMensagem)
    Exit Sub
End Sub

Sub subImpCheque()
'Imprime o cheque referente ao registro corrente
    On Error GoTo TrataErro:
    Dim TamanhoPapel As Single
    Dim LargPapel As Single, AltPapel As Single
    Dim VlTotal As Double
    
    If TDBGrid1.Columns("Desconto/Acréscimo").Value <> "" Then
        VlTotal = CDbl(TDBGrid1.Columns("Valor").Value) + CDbl(TDBGrid1.Columns("Desconto/Acréscimo").Value)
    Else
        VlTotal = CDbl(TDBGrid1.Columns("Valor").Value)
    End If
    
    Printer.ScaleMode = 7  'vbCentimeters

    Printer.Orientation = 1  'Portrait
    
    TamanhoPapel = Printer.PaperSize
    LargPapel = 17.5 / 567 'Convertendo Twips para Cms
    AltPapel = 7.6 / 567 'Convertendo Twips para Cms
    
    '***************CONTABILIDADE*******************
    'possui o módulo de contabilidade
    If XGB_PQUALICONT Then
        If funMesFechado(DtpEmissao.Value) <> "A" Then
            MsgBox "Não é possível efetivar o pagamento nessa data, pois o mês contábil já foi fechado. " _
                + Chr(13) + "Entre em contato com a Contabilidade.", vbCritical, "ATENÇÃO"
            Exit Sub
        End If
    End If
    '***********************************************
    
    funImprimeCheque Formulario, VlTotal, DatConta.Recordset.Fields("banc_cd_codigo"), TxtCidade.Text, CboNominal.Text, Format(DtpEmissao.Value, "dd/mm/yy")

    Printer.PaperSize = TamanhoPapel
    
    Conexao.Execute "UPDATE Duplicatas SET dupl_tx_docpagrec = '" & Format(TxtNroCheque.Text, "0000000") & "', dupl_tx_status='R',dupl_dt_pagrec = " & FunNuloData(DtpEmissao.Value, NomeSgbd) & ", " & _
                    "coco_cd_codigo='" & CboCCorrente2.BoundText & "' WHERE  dupl_cd_duplicata= " & TDBGrid1.Columns("Cód. Duplicata").Value
    TDBGrid1.Columns("Nº Doc. Pagto.") = TxtNroCheque.Text
    TDBGrid1.Columns("CodContaCorrente") = CboCCorrente2.BoundText
    TDBGrid1.Columns("Conta Corrente") = CboCCorrente2.Text
    
    subAtualizaNotasFiscais (TDBGrid1.Columns("Fatura"))
    
    If TxtVerso.Text <> "" Then
        Conexao.Execute "INSERT INTO VersoCheques(coco_cd_codigo,vech_tx_numcheque,vech_tx_descricaonominal,vech_tx_descricaoverso) " & _
        " VALUES (" & CboCCorrente2.BoundText & ",'" & Format(TxtNroCheque.Text, "0000000") & "','" & FunNulo(CboNominal.Text) & "','" & FunNulo(TxtVerso.Text) & "')"
        'TDBGrid1.Columns("NumDocPagto") = Format(TxtNroCheque.Text, "V0000000")
        TDBGrid1.Columns("Verso") = "S"
    End If

Exit Sub

TrataErro:
    funTrataErros (ComMensagem)
    Exit Sub
End Sub

Sub subAtualizaNotasFiscais(FaturaDupl As Integer)
    Dim StatusDupl As String
    Dim ResNF As Object
    Dim XLB_CONSOLIDADO As Boolean  'Indica se o pag/Rec é consolidado
    Dim XLD_PAGREC As Date          'Data do pagto/rec
    
    StatusDupl = ""
    'Verifica Se todas as duplicatas de uma nota já forma pagas. Se sim atualiza a nota
    SubQOpenRecordset ResNF, "SELECT dupl_tx_status FROM Duplicatas where dupl_nr_fatura =" & FaturaDupl, "Estatico"
    ResNF.MoveFirst
    While Not ResNF.EOF
        If ResNF!dupl_tx_status <> "R" Then
            StatusDupl = ResNF!dupl_tx_status
        End If
        ResNF.MoveNext
    Wend
    ResNF.Close
    If StatusDupl = "" Then
        StatusDupl = "R"
    End If
    
    SubQOpenRecordset ResNF, "SELECT nofi_tx_controle,nofi_tx_status,tido_tx_sigla FROM ConsFINNotasFiscais where nofi_nr_fatura =" & FaturaDupl, "Estatico"
    ResNF.MoveFirst
    xsigla = FunNulo(ResNF!tido_tx_Sigla)
    XControle = FunNulo(ResNF!nofi_tx_controle)
    If StatusDupl = "R" Then
        While Not ResNF.EOF
            ResNF!nofi_tx_status = StatusDupl
            ResNF.MoveNext
        Wend
    End If
    ResNF.Close
     
    'Atualizar as partes da transferência bancária
    If TDBGrid1.Columns("Favorecido/Nominal").Value = "" Then 'Se não existe fornecedor o registro é uma transferencia bancária ou um recolhimento
       If xsigla = "TB" Then
            SubQOpenRecordset ResNF, "SELECT * FROM NotasFiscais WHERE nofi_tx_controle = " & XControle, "Estatico"
            ResNF.MoveFirst
            Do While Not ResNF.EOF
                'Atualiza a tabela de Duplicatas
                'Conexao.Execute "UPDATE Duplicatas SET dupl_tx_docpagrec = '" & TxtNroCheque.Text & "', dupl_tx_status='R',dupl_dt_pagrec = " & funNuloData(MskEmissao, NomeSgbd) & ", " & _
                '"coco_cd_codigo='" & CboCCorrente2.BoundText & "' where dupl_nr_fatura = " & ResNF!nofi_nr_fatura
                Conexao.Execute "UPDATE Duplicatas SET dupl_tx_docpagrec = '" & Format(TxtNroCheque.Text, "0000000") & "', dupl_tx_status='R',dupl_dt_pagrec = " & FunNuloData(DtpEmissao.Value, NomeSgbd) & " " & _
                " where dupl_nr_fatura = " & ResNF!nofi_nr_fatura
                ResNF.MoveNext
            Loop
            ResNF.Close
            'Atualiza a tabela de NotasFiscais
            Conexao.Execute "UPDATE NotasFiscais SET nofi_tx_status = '" & StatusDupl & "' where nofi_tx_controle = " & XControle
        End If
    End If
       
    '***************CONTABILIDADE*******************
    If TipoPagto = "Ch" Then
        XLD_PAGREC = DtpEmissao.Value
        If TipoCh = "C" Then 'Consolidado
            XLB_CONSOLIDADO = True
        Else
            XLB_CONSOLIDADO = False
        End If
    Else 'Borderôs, crédito ou débito em conta
        XLD_PAGREC = DtpEmissao2.Value
        XLB_CONSOLIDADO = True
    End If

    If Not XLB_CONSOLIDADO Then
'        If XGT_TIPOEXPORTACAO = "PC" Then 'Provisão e Caixa
'            SubBaseCaixaProvisionado TDBGrid1.Columns("Cód. Duplicata"), XLD_PAGREC, XLB_CONSOLIDADO
'        Else 'Base Caixa
'            SubBaseCaixa TDBGrid1.Columns("Cód. Duplicata"), XLD_PAGREC, XLB_CONSOLIDADO
'        End If
        SubContabilizarParcela TDBGrid1.Columns("Cód. Duplicata"), XLD_PAGREC, XLB_CONSOLIDADO
    End If
    '***********************************************
End Sub


Sub subImpChSel(NumCh As Double)

'Essa função imprime todos os cheques que foram selecionados

    On Error GoTo TrataErro:
    Dim TamanhoPapel As Single
    Dim LargPapel As Single, AltPapel As Single
    Dim contch As Double
    
    contch = NumCh 'auxiliar na emissao dos versos
        
    Printer.ScaleMode = 7  'vbCentimeters

    Printer.Orientation = 1  'Portrait
    
    TamanhoPapel = Printer.PaperSize
    LargPapel = 17.5 / 567 'Convertendo Twips para Cms
    AltPapel = 7.6 / 567 'Convertendo Twips para Cms
    
    Dim RecebeCampo As String
    Dim ResPadrao As Object
    Dim GuardaY, GuardaX As Single
    Dim XValPag As Double 'Armazena o valor total do pagamento, com os acréscimos e saldos incluídos
 
    '***************CONTABILIDADE*******************
    'possui o módulo de contabilidade
    If XGB_PQUALICONT Then
        If funMesFechado(DtpEmissao.Value) <> "A" Then
            MsgBox "Não é possível efetivar o pagamento nessa data, pois o mês contábil já foi fechado. " _
                + Chr(13) + "Entre em contato com a Contabilidade.", vbCritical, "ATENÇÃO"
            Exit Sub
        End If
    End If
    '***********************************************
    TDBGrid1.MoveFirst
    While Not (TDBGrid1.EOF)
        If (TDBGrid1.Columns("Seleção").Value = "S") And (TDBGrid1.Columns("Nº Doc. Pagto.") = "") Then
            'ImprimeCheque Formulario, TDBGrid1.Columns("Valor").Value, DatConta.Recordset.Fields("banc_cd_codigo"), TxtCidade.Text, TDBGrid1.Columns("Favorecido/Nominal").Value, MskEmissao.Text
            '***** Impressão do Cheque *****
                           
            If TDBGrid1.Columns("Desconto/Acréscimo").Value <> "" Then
                XValPag = CDbl(TDBGrid1.Columns("Valor").Value) + CDbl(TDBGrid1.Columns("Desconto/Acréscimo").Value)
            Else
                XValPag = TDBGrid1.Columns("Valor").Value
            End If

            SubQOpenRecordset ResPadrao, "SELECT * FROM Bancos WHERE banc_cd_codigo=" & DatConta.Recordset.Fields("banc_cd_codigo"), "Estatico"
           
            If ResPadrao.EOF And ResPadrao.BOF Then
                If MsgBox("O banco deve estar cadastrado!", vbInformation + vbOK, "ATENÇÃO") = vbOK Then
                    Exit Sub
                End If
            End If
            
            'Valor do cheque
            Printer.CurrentY = ResPadrao!banc_vl_linvalor - 0.5
            RecebeCampo = FunNulo(Format$(XValPag, "standard"))
            subQuebraTexto RecebeCampo, ResPadrao!banc_vl_colvalor, 4, 8, "ARIAL", False, False
        
            'Valor do cheque por extenso
            Printer.CurrentY = ResPadrao!banc_vl_linext - 0.5
            GuardaY = Printer.CurrentY
            RecebeCampo = funExtenso(XValPag)
    
            Dim XFim As Single, final As Integer, x As Integer
            Dim linha1 As String
            Dim linha2 As String
            
            XFim = 17 - ResPadrao!banc_vl_colext 'em centimetros
            final = Len(RecebeCampo)
            If Printer.TextWidth(RecebeCampo) > XFim Then
               Do While Mid(RecebeCampo, final, 1) <> " " And (Printer.TextWidth(Left(RecebeCampo, (Len(RecebeCampo) - final))) > XFim)
                  final = final - 1
               Loop
               linha1 = Mid(RecebeCampo, 1, final)
               linha2 = Mid(RecebeCampo, final + 1, Len(RecebeCampo) - final)
            Else
               linha1 = RecebeCampo
               linha2 = ""
            End If
            linha1 = Trim(linha1)
            linha2 = Trim(linha2)
            If Printer.TextWidth(linha1) < XFim And linha2 = "" Then
                While Printer.TextWidth(linha1) < XFim
                    linha1 = linha1 + "*"
                Wend
            End If
            If Printer.TextWidth(linha2) < (XFim + 2) Then
                While Printer.TextWidth(linha2) < (XFim + 2)
                    linha2 = linha2 + "*"
                Wend
            End If
            
            subImprimeTexto linha1, ResPadrao!banc_vl_colext, Printer.CurrentY, 8, "arial", False, False
            
            'Continuacao do cheque
            Printer.CurrentY = GuardaY + 0.7
            GuardaY = Printer.CurrentY
            subImprimeTexto linha2, ResPadrao!banc_vl_colext - 2, Printer.CurrentY, 8, "arial", False, False
                    
            'Texto para cheque nominal
            Printer.CurrentY = GuardaY + 0.5 '= 2.4
            RecebeCampo = FunNulo(UCase(TDBGrid1.Columns("Favorecido/Nominal").Value))
            subQuebraTexto RecebeCampo, 0.6, 15, 8, "ARIAL", False, False
            
            'CidadeDia
            Printer.CurrentY = ResPadrao!banc_vl_lindata - 0.5
            GuardaY = Printer.CurrentY
            Printer.CurrentX = ResPadrao!banc_vl_coldata
            GuardaX = Printer.CurrentX
            RecebeCampo = FunNulo(UCase(TxtCidade.Text))
            subQuebraTexto RecebeCampo, GuardaX, 2.8, 8, "Arial", False, False
            
            'Dia
            Printer.CurrentY = GuardaY
            GuardaX = GuardaX + 3
            RecebeCampo = Format$(DtpEmissao.Value, "DD")
            subQuebraTexto RecebeCampo, GuardaX, 1, 8, "Arial", False, False
            
            'Mes
            Printer.CurrentY = GuardaY
            GuardaX = GuardaX + 1.5
            RecebeCampo = funCalculaMes(Format$(DtpEmissao.Value, "MM"))
            subQuebraTexto RecebeCampo, GuardaX, 3.3, 8, "Arial", False, False
            
            'Ano
            Printer.CurrentY = GuardaY
            GuardaY = Printer.CurrentY
            GuardaX = GuardaX + 3.7
            RecebeCampo = Format$(DtpEmissao.Value, "YYYY")
            subQuebraTexto RecebeCampo, GuardaX, 1.2, 8, "ARIAL", False, False
            
            ResPadrao.Close
            '********
            Printer.EndDoc
            
            Printer.PaperSize = TamanhoPapel

            Conexao.Execute "UPDATE Duplicatas SET dupl_tx_docpagrec = '" & Format(NumCh, "0000000") & "', dupl_tx_status='R',dupl_dt_pagrec = " & FunNuloData(DtpEmissao.Value, NomeSgbd) & "," & _
                            "coco_cd_codigo='" & CboCCorrente2.BoundText & "' WHERE  dupl_cd_duplicata= " & TDBGrid1.Columns("Cód. Duplicata").Value
            TDBGrid1.Columns("Nº Doc. Pagto.") = Format(NumCh, "0000000")
            TDBGrid1.Columns("CodContaCorrente") = CboCCorrente2.BoundText
            TDBGrid1.Columns("Conta Corrente") = CboCCorrente2.Text
            
            subAtualizaNotasFiscais (TDBGrid1.Columns("Fatura"))
            If TxtVerso.Text <> "" Then
                Conexao.Execute "INSERT INTO VersoCheques(coco_cd_codigo,vech_tx_numcheque,vech_tx_descricaonominal,vech_tx_descricaoverso) " & _
                " VALUES (" & CboCCorrente2.BoundText & ",'" & Format(TxtNroCheque.Text, "0000000") & "','" & FunNulo(CboNominal.Text) & "','" & FunNulo(TxtVerso.Text) & "')"
                
                TDBGrid1.MoveFirst
                While Not (TDBGrid1.EOF)
                    If (TDBGrid1.Columns("Nº Doc. Pagto.")) = TxtNroCheque.Text Then
                        'TDBGrid1.Columns("NumDocPagto") = Format(TxtNroCheque.Text, "V0000000")
                        TDBGrid1.Columns("Verso") = "S"
                    End If
                    TDBGrid1.MoveNext
                Wend
            End If

            NumCh = NumCh + 1
        End If
        TDBGrid1.MoveNext
    Wend
    
    '**** Impressão do Verso ******
    TDBGrid1.MoveFirst
    While Not (TDBGrid1.EOF)
        If (TDBGrid1.Columns("Seleção").Value = "S") And (TDBGrid1.Columns("Nº Doc. Pagto.") = "") Then
            'Verso
            If Formulario.TxtVerso.Text <> "" Then
                Printer.EndDoc
                If MsgBox("Confirma impressão dos versos dos cheques?", vbQuestion + vbYesNo, "ATENÇÃO") = vbYes Then
                    'Printer.NewPage
                    Printer.CurrentY = Printer.CurrentY + 0.5
                    RecebeCampo = Formulario.TxtVerso.Text
                    subQuebraTexto RecebeCampo, 4, 13.5, 8, "ARIAL", False, False
                    Printer.EndDoc
                End If
            'Else
            '    Printer.EndDoc
            End If
        End If
        TDBGrid1.MoveNext
    Wend
Exit Sub

TrataErro:
    funTrataErros (ComMensagem)
    Exit Sub
End Sub

Sub subImpBordero1(XNumBordero As String)

    'Essa função imprime um Borderô para os registros selecionados

    On Error GoTo TrataErro:
    Dim GuardaY As Single
    Dim LargPapel As Single, AltPapel As Single, AreaImpressao As Single
    'Dim XNumBordero As String
    Dim TitRel As String
    Dim RecebeCampo As Variant
    Dim GuardaX As Single, GuardaYInicial As Single
    Dim QuebraY As Single
    Dim ImprimirLinha As Boolean
    Dim Xvalor As Double
        
    'XNumBordero = CStr(FunPegaGuardaUltimo("B"))
    TitRel = "Borderô Nº: " + XNumBordero
    
    Printer.ScaleMode = 7  'vbCentimeters
    
    Printer.Orientation = 1  'Portrait
    LargPapel = Printer.Width / 567   'Convertendo Twips para Cms
    AltPapel = Printer.Height / 567   'Convertendo Twips para Cms
    
    subRodape 2, AltPapel, TitRel
    subCabecalho_Listagem_Relatorio TitRel
    GuardaY = Printer.CurrentY
    GuardaYInicial = Printer.CurrentY
    
    AreaImpressao = AltPapel - AltRodape      ' Variável setada em Rodape()
    
    'subImprimeTexto "Solicitamos a emissão de DOC abaixo discriminado através de Débito em nossa Conta Corrente em: " & Format(DtpEmissao2.Value, "dd/mm/yy"), 2, GuardaY, 10, "Arial", False, False
    subImprimeTexto "Autorizamos Solicitamos a emissão de DOC abaixo discriminado através de Débito em nossa Conta Corrente em: " & Format(DtpEmissao2.Value, "dd/mm/yy"), 2, GuardaY, 10, "Arial", False, False
    
    GuardaY = Printer.CurrentY + 0.1
    'DatConta.Recordset.Bookmark = cboCCorrente.SelectedItem
    'subImprimeTexto "BANCO: " + DatConta.Recordset.Fields("banc_tx_descricao") + "  -  " + "AGÊNCIA: " + DatConta.Recordset.Fields("coco_nm_agencia") + "  -  " + "C/C: " + DatConta.Recordset.Fields("coco_tx_conta"), 2, GuardaY, 10, "Arial", False, False
    subImprimeTexto TDBGrid1.Columns("Conta Corrente"), 2, GuardaY, 10, "Arial", False, False
    
    GuardaY = Printer.CurrentY + 0.6
    Printer.CurrentY = GuardaY
    GuardaY = Printer.CurrentY + 0.2
    subImprimeLinha 2, 20, 3
    subImprimeTexto "NUM. DOC.", 2, GuardaY, 9, "Arial", True, False
    subImprimeTexto "PARCELA", 6.2, GuardaY, 9, "Arial", True, False
    subImprimeTexto "FAVORECIDO/NOMINAL", 9.2, GuardaY, 9, "Arial", True, False
    subImprimeTexto "VALOR", 17.2, GuardaY, 9, "Arial", True, False
    subImprimeLinha 11.6, 15.7, 1
    subImprimeLinha 15.9, 20, 1
    GuardaY = Printer.CurrentY + 0.2
    subImprimeLinha 2, 20, 3
    Printer.Print ""
    
    If Not (TDBGrid1.EOF And TDBGrid1.BOF) Then
        TDBGrid1.MoveFirst
        While Not (TDBGrid1.EOF)
            If (TDBGrid1.Columns("Seleção").Value = "S") Then
                If Printer.CurrentY >= (AreaImpressao - 0.35) Then
                    Printer.NewPage
                    subRodape 2, AltPapel, TitRel
                    subCabecalho_Listagem (TitRel)
                    
                    subImprimeLinha 2, 20, 3
                    GuardaY = Printer.CurrentY + 0.1
                    subImprimeTexto "NUM. DOC.", 2, GuardaY, 9, "Arial", True, False
                    subImprimeTexto "PARCELA", 6.2, GuardaY, 9, "Arial", True, False
                    subImprimeTexto "FAVORECIDO/NOMINAL", 9.2, GuardaY, 9, "Arial", True, False
                    subImprimeTexto "VALOR", 17.2, GuardaY, 9, "Arial", True, False
                    subImprimeLinha 11.6, 15.7, 1
                    subImprimeLinha 15.9, 20, 1
                    GuardaY = Printer.CurrentY + 0.1
                    subImprimeLinha 2, 20, 3
                    Printer.Print ""
                End If
                
                GuardaY = Printer.CurrentY
                RecebeCampo = TDBGrid1.Columns("Nota Fiscal")
                subQuebraTexto FunNulo(RecebeCampo), 2, 1.6, 8, "Arial", False, False
                QuebraY = Printer.CurrentY
    
                Printer.CurrentY = GuardaY
                RecebeCampo = TDBGrid1.Columns("Duplicata")
                subQuebraTexto FunNulo(RecebeCampo), 6.2, 4, 8, "Arial", False, False
                
                Printer.CurrentY = GuardaY
'                If TDBGrid1.Columns("Razão Social") <> "" Then
'                    RecebeCampo = TDBGrid1.Columns("Razão Social")
'                Else
                RecebeCampo = TDBGrid1.Columns("Favorecido/Nominal")
                'End If
                subQuebraTexto FunNulo(RecebeCampo), 9.2, 4, 8, "Arial", False, False
                If QuebraY < Printer.CurrentY Then
                    QuebraY = Printer.CurrentY
                End If
                
                Printer.CurrentY = GuardaY
                If TDBGrid1.Columns("Desconto/Acréscimo") <> "" Then
                    RecebeCampo = Format$((CDbl(TDBGrid1.Columns("valor")) + CDbl(TDBGrid1.Columns("Desconto/Acréscimo"))), "STANDARD")
                    Xvalor = Xvalor + (CDbl(TDBGrid1.Columns("valor")) + CDbl(TDBGrid1.Columns("Desconto/Acréscimo")))
                Else
                    RecebeCampo = Format$(TDBGrid1.Columns("valor"), "STANDARD")
                    Xvalor = Xvalor + CDbl(TDBGrid1.Columns("valor"))
                End If
                subQuebraTexto FunNulo(RecebeCampo), 17.2, 4, 8, "Arial", False, False
                
                Printer.CurrentY = QuebraY + 0.2
            End If
            TDBGrid1.MoveNext
        Wend
        GuardaY = Printer.CurrentY + 0.4
        subImprimeLinha 2, 20, 3
        GuardaY = Printer.CurrentY + 0.2
        Printer.CurrentY = GuardaY
        RecebeCampo = "TOTAL: "
        subQuebraTexto FunNulo(RecebeCampo), 2, 1.6, 9, "Arial", True, False
        QuebraY = Printer.CurrentY

        Printer.CurrentY = GuardaY
        RecebeCampo = Format$(Xvalor, "STANDARD")
        subQuebraTexto FunNulo(RecebeCampo), 17.2, 4, 8, "Arial", True, False
        If QuebraY < Printer.CurrentY Then
            QuebraY = Printer.CurrentY
        End If
        GuardaY = Printer.CurrentY + 1#
        Printer.CurrentY = GuardaY
    
        subImprimeLinha 12, 20, 3
        GuardaY = Printer.CurrentY + 0.3
        subImprimeTexto "ASSINATURA AUTORIZADA", 14, GuardaY, 9, "Arial", True, False
        TDBGrid1.MoveFirst
    Else
        Printer.Print ""
    End If
    Printer.EndDoc

'Separei as linhas abaixo para que seja possível efetivar sem precisar imprimir
'    TDBGrid1.MoveFirst
'    While Not (TDBGrid1.EOF)
'        If (TDBGrid1.Columns("Seleção").Value = "S") Then
'            Conexao.Execute "UPDATE Duplicatas SET dupl_tx_docpagrec = '" & XNumBordero & "', dupl_tx_status='R',dupl_dt_pagrec = " & FunNuloData(DtpEmissao2.Value, NomeSgbd) & "" & _
'                            " WHERE  dupl_cd_duplicata= " & TDBGrid1.Columns("Cód. Duplicata").Value
'            subAtualizaNotasFiscais (TDBGrid1.Columns("Fatura"))
'        End If
'        TDBGrid1.MoveNext
'    Wend
    
Exit Sub

TrataErro:
    funTrataErros (ComMensagem)
    Exit Sub
End Sub

Sub subImpBordero3(XLT_BORDERO As String)
    'Dim XLT_BORDERO As String
    Dim XLT_BANCO As String
    
    'XLT_BORDERO = CStr(FunPegaGuardaUltimo("B"))
       
    TelaCheques.MousePointer = vbHourglass
 
    XGT_SELECAO = ""
    XGT_CONJUNCAO = ""
    TDBGrid1.MoveFirst
    While Not TDBGrid1.EOF
        If TDBGrid1.Columns("Seleção").Value = "S" Then
            XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + "(ConsFINRelFinanceiros.dupl_cd_duplicata = " & TDBGrid1.Columns("Cód. Duplicata").Value & ")"
            XGT_CONJUNCAO = " OR "

'            Conexao.Execute "UPDATE Duplicatas SET dupl_tx_docpagrec = '" & XLT_BORDERO & "', dupl_tx_status='R',dupl_dt_pagrec = " & FunNuloData(DtpEmissao2.Value, NomeSgbd) & "" & _
'            "WHERE  dupl_cd_duplicata= " & TDBGrid1.Columns("Cód. Duplicata").Value
'            subAtualizaNotasFiscais (TDBGrid1.Columns("Fatura"))

            XLT_BANCO = TDBGrid1.Columns("Conta Corrente") '"BANCO: " + DatConta.Recordset.Fields("banc_tx_descricao") + "  -  " + "AG: " + DatConta.Recordset.Fields("coco_cd_agencia") + "  -  " + "C/C: " + DatConta.Recordset.Fields("coco_tx_conta")
        End If
        TDBGrid1.MoveNext
    Wend
          
    'Abre os recordsets e verifica se eles possuem dados
    Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelFinanceiros WHERE " & XGT_SELECAO)
    If XGO_RSRELATORIO.EOF Then
        MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
        FrmRelPagtoRealizar.MousePointer = vbDefault
        Exit Sub
    End If
    Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
  
    'Carrega os relatórios
    FrmVisRelatorios.Caption = "Borderô 3"
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\Bordero3.rpt")
  
    'Passa o recordset para o relatório
    XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
  
    'Ativa os Relatórios
    With XGR_RELATORIO.FormulaFields
        .GetItemByName("NumBordero").Text = Chr(34) & XLT_BORDERO & Chr(34)
        .GetItemByName("CodEmpresa").Text = Chr(34) & CStr(PCodEmpresa) & Chr(34)
        .GetItemByName("Banco").Text = Chr(34) & CStr(XLT_BANCO) & Chr(34)
    End With
    FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
    TelaCheques.MousePointer = vbDefault
End Sub

Sub subCreditoConta()
    Dim XLL_CODDUPL As Long

    TelaCheques.MousePointer = vbHourglass
    
    '***************CONTABILIDADE*******************
    'possui o módulo de contabilidade
    If XGB_PQUALICONT Then
        If funMesFechado(DtpEmissao2.Value) <> "A" Then
            MsgBox "Não é possível efetivar o pagto/recebimento nessa data, pois o mês contábil já foi fechado. " _
                + Chr(13) + "Entre em contato com a Contabilidade.", vbCritical, "ATENÇÃO"
            Exit Sub
        End If
    End If
    '***********************************************
    TDBGrid1.MoveFirst
    While Not TDBGrid1.EOF
        If TDBGrid1.Columns("Seleção").Value = "S" Then
            Conexao.Execute "UPDATE Duplicatas SET dupl_tx_docpagrec = '" & TxtNroCheque.Text & "', dupl_tx_status='R',dupl_dt_pagrec = " & FunNuloData(DtpEmissao2.Value, NomeSgbd) & "," & _
                            "coco_cd_codigo='" & CboCCorrente2.BoundText & "' WHERE  dupl_cd_duplicata= " & TDBGrid1.Columns("Cód. Duplicata").Value
            subAtualizaNotasFiscais (TDBGrid1.Columns("Fatura"))
            XLL_CODDUPL = TDBGrid1.Columns("Cód. Duplicata").Value
        End If
        TDBGrid1.MoveNext
    Wend
    
    '***************CONTABILIDADE*******************
'    If XGT_TIPOEXPORTACAO = "PC" Then 'Provisão e Caixa
'        SubBaseCaixaProvisionado XLL_CODDUPL, DtpEmissao.Value, True
'    Else 'Base Caixa
'        SubBaseCaixa XLL_CODDUPL, DtpEmissao.Value, True
'    End If
    SubContabilizarParcela XLL_CODDUPL, DtpEmissao.Value, True
    '***********************************************
    
    MsgBox "Efetivação realizada com sucesso!", vbInformation + vbOKOnly, "ATENÇÃO"

    TelaCheques.MousePointer = vbDefault
End Sub



Sub subImpBordero2(XNumBordero As String)
    'Essa função imprime um Borderô para os registros selecionados

    On Error GoTo TrataErro:
    Dim GuardaY As Single
    Dim LargPapel As Single, AltPapel As Single, AreaImpressao As Single
    'Dim XNumBordero As String
    Dim TitRel As String
    Dim RecebeCampo As Variant
    Dim GuardaX As Single, GuardaYInicial As Single
    Dim QuebraY As Single
    Dim ImprimirLinha As Boolean
    Dim Xvalor As Double
        
    'XNumBordero = CStr(FunPegaGuardaUltimo("B"))
    TitRel = "Borderô Nº: " + XNumBordero
    
    Printer.ScaleMode = 7  'vbCentimeters
    
    Printer.Orientation = 2  'Landscape
    LargPapel = Printer.Width / 567   'Convertendo Twips para Cms
    AltPapel = Printer.Height / 567   'Convertendo Twips para Cms
    
    subRodape 2, AltPapel, TitRel
    subCabecalho_Listagem_Relatorio TitRel
    GuardaY = Printer.CurrentY
    GuardaYInicial = Printer.CurrentY
    
    AreaImpressao = AltPapel - AltRodape      ' Variável setada em Rodape()
    
    subImprimeTexto "Solicitamos a emissão de DOC abaixo discriminado através de Débito em nossa Conta Corrente em: " & Format(DtpEmissao2.Value, "dd/mm/yy"), 2, GuardaY, 10, "Arial", False, False
    
    GuardaY = Printer.CurrentY + 0.1
    'DatConta.Recordset.Bookmark = cboCCorrente.SelectedItem
    'subImprimeTexto "BANCO: " + DatConta.Recordset.Fields("banc_tx_descricao") + "  -  " + "AGÊNCIA: " + DatConta.Recordset.Fields("coco_nm_agencia") + "  -  " + "C/C: " + DatConta.Recordset.Fields("coco_tx_conta"), 2, GuardaY, 10, "Arial", False, False
    subImprimeTexto TDBGrid1.Columns("Conta Corrente"), 2, GuardaY, 10, "Arial", False, False

    GuardaY = Printer.CurrentY + 0.6
    Printer.CurrentY = GuardaY
    GuardaY = Printer.CurrentY + 0.2
    subImprimeLinha 2, 27.5, 3
    subImprimeTexto "NUM. DOC.", 2, GuardaY, 9, "Arial", True, False
    subImprimeTexto "PARCELA", 4.2, GuardaY, 9, "Arial", True, False
    subImprimeTexto "FAVORECIDO/NOMINAL", 6.4, GuardaY, 9, "Arial", True, False
    subImprimeTexto "BANCO", 13.6, GuardaY, 9, "Arial", True, False
    subImprimeTexto "AGÊNCIA", 17.4, GuardaY, 9, "Arial", True, False
    subImprimeTexto "Nº AGÊNCIA", 20.2, GuardaY, 9, "Arial", True, False
    subImprimeTexto "C/CORRENTE", 22.7, GuardaY, 9, "Arial", True, False
    subImprimeTexto "VALOR", 25.7, GuardaY, 9, "Arial", True, False
    subImprimeLinha 11.6, 15.7, 1
    subImprimeLinha 15.9, 20, 1
    GuardaY = Printer.CurrentY + 0.2
    subImprimeLinha 2, 27.5, 3
    Printer.Print ""
    
    If Not (TDBGrid1.EOF And TDBGrid1.BOF) Then
        TDBGrid1.MoveFirst
        While Not (TDBGrid1.EOF)
            If (TDBGrid1.Columns("Seleção").Value = "S") Then
                If Printer.CurrentY >= (AreaImpressao - 0.35) Then
                    Printer.NewPage
                    subRodape 2, AltPapel, TitRel
                    subCabecalho_Listagem (TitRel)
                    
                    subImprimeLinha 2, 27.5, 3
                    GuardaY = Printer.CurrentY + 0.1
                    subImprimeTexto "NUM. DOC.", 2, GuardaY, 9, "Arial", True, False
                    subImprimeTexto "PARCELA", 4.2, GuardaY, 9, "Arial", True, False
                    subImprimeTexto "FAVORECIDO/NOMINAL", 6.4, GuardaY, 9, "Arial", True, False
                    subImprimeTexto "BANCO", 13.6, GuardaY, 9, "Arial", True, False
                    subImprimeTexto "AGÊNCIA", 17.4, GuardaY, 9, "Arial", True, False
                    subImprimeTexto "Nº AGÊNCIA", 20.2, GuardaY, 9, "Arial", True, False
                    subImprimeTexto "C/CORRENTE", 22.7, GuardaY, 9, "Arial", True, False
                    subImprimeTexto "VALOR", 25.7, GuardaY, 9, "Arial", True, False
                    subImprimeLinha 11.6, 15.7, 1
                    subImprimeLinha 15.9, 20, 1
                    GuardaY = Printer.CurrentY + 0.1
                    subImprimeLinha 2, 27.5, 3
                    Printer.Print ""
                End If
                
                GuardaY = Printer.CurrentY
                RecebeCampo = TDBGrid1.Columns("Nota Fiscal")
                subQuebraTexto FunNulo(RecebeCampo), 2, 1.6, 8, "Arial", False, False
                QuebraY = Printer.CurrentY
    
                Printer.CurrentY = GuardaY
                RecebeCampo = TDBGrid1.Columns("Duplicata")
                subQuebraTexto FunNulo(RecebeCampo), 4.2, 4, 8, "Arial", False, False
                
                Printer.CurrentY = GuardaY
'                If TDBGrid1.Columns("Razão Social") <> "" Then
'                    RecebeCampo = TDBGrid1.Columns("Razão Social")
'                Else
                RecebeCampo = TDBGrid1.Columns("Favorecido/Nominal")
               ' End If
                subQuebraTexto FunNulo(RecebeCampo), 6.4, 4, 8, "Arial", False, False
                If QuebraY < Printer.CurrentY Then
                    QuebraY = Printer.CurrentY
                End If
                
                Printer.CurrentY = GuardaY
                RecebeCampo = TDBGrid1.Columns("Banco Fornecedor")
                subQuebraTexto FunNulo(RecebeCampo), 13.6, 4, 8, "Arial", False, False
                If QuebraY < Printer.CurrentY Then
                    QuebraY = Printer.CurrentY
                End If

                Printer.CurrentY = GuardaY
                RecebeCampo = TDBGrid1.Columns("Agência Fornecedor")
                subQuebraTexto FunNulo(RecebeCampo), 17.4, 4, 8, "Arial", False, False
                If QuebraY < Printer.CurrentY Then
                    QuebraY = Printer.CurrentY
                End If

                Printer.CurrentY = GuardaY
                RecebeCampo = TDBGrid1.Columns("Nº Agência Fornecedor")
                subQuebraTexto FunNulo(RecebeCampo), 20.2, 4, 8, "Arial", False, False
                If QuebraY < Printer.CurrentY Then
                    QuebraY = Printer.CurrentY
                End If
                
                Printer.CurrentY = GuardaY
                RecebeCampo = TDBGrid1.Columns("C/C Fornecedor")
                subQuebraTexto FunNulo(RecebeCampo), 22.7, 4, 8, "Arial", False, False
                If QuebraY < Printer.CurrentY Then
                    QuebraY = Printer.CurrentY
                End If
                
                Printer.CurrentY = GuardaY
                If TDBGrid1.Columns("Desconto/Acréscimo") <> "" Then
                    RecebeCampo = Format$((CDbl(TDBGrid1.Columns("valor")) + CDbl(TDBGrid1.Columns("Desconto/Acréscimo"))), "STANDARD")
                    Xvalor = Xvalor + (CDbl(TDBGrid1.Columns("valor")) + CDbl(TDBGrid1.Columns("Desconto/Acréscimo")))
                Else
                    RecebeCampo = Format$(TDBGrid1.Columns("valor"), "STANDARD")
                    Xvalor = Xvalor + TDBGrid1.Columns("valor")
                End If
                subQuebraTexto FunNulo(RecebeCampo), 25.7, 4, 8, "Arial", False, False
                If QuebraY < Printer.CurrentY Then
                    QuebraY = Printer.CurrentY
                End If
                
                Printer.CurrentY = QuebraY + 0.2
                TDBGrid1.MoveNext
            End If
        Wend
        GuardaY = Printer.CurrentY + 0.4
        subImprimeLinha 2, 27.5, 3
        GuardaY = Printer.CurrentY + 0.2
        Printer.CurrentY = GuardaY
        RecebeCampo = "TOTAL: "
        subQuebraTexto FunNulo(RecebeCampo), 2, 1.6, 9, "Arial", True, False
        QuebraY = Printer.CurrentY

        Printer.CurrentY = GuardaY
        RecebeCampo = Format$(Xvalor, "STANDARD")
        subQuebraTexto FunNulo(RecebeCampo), 25.7, 4, 8, "Arial", True, False

        GuardaY = Printer.CurrentY + 1#
        Printer.CurrentY = GuardaY
    
        subImprimeLinha 15, 23, 3
        GuardaY = Printer.CurrentY + 0.3
        subImprimeTexto "ASSINATURA AUTORIZADA", 16, GuardaY, 9, "Arial", True, False
        TDBGrid1.MoveFirst
    Else
        Printer.Print ""
    End If
    Printer.EndDoc

'    TDBGrid1.MoveFirst
'    While Not (TDBGrid1.EOF)
'        If (TDBGrid1.Columns("Seleção").Value = "S") Then
'            Conexao.Execute "UPDATE Duplicatas SET dupl_tx_docpagrec = '" & XNumBordero & "', dupl_tx_status='R',dupl_dt_pagrec = " & FunNuloData(DtpEmissao2.Value, NomeSgbd) & "" & _
'                            "WHERE  dupl_cd_duplicata= " & TDBGrid1.Columns("Cód. Duplicata").Value
'            subAtualizaNotasFiscais (TDBGrid1.Columns("Fatura"))
'        End If
'        TDBGrid1.MoveNext
'    Wend
    
Exit Sub

TrataErro:
    funTrataErros (ComMensagem)
    Exit Sub
End Sub






Sub subTelaValoresGlobais(GuardaOUPegaValores As String)
    Dim Count As Integer, Count2 As Integer
    If GuardaOUPegaValores = "G" Then 'Guardando variáveis de definição da tela
        FRM_ContFil = ContFil
        FRM_Ordem = Ordem
        FRM_Campos_Obrig = Campos_Obrig
        FRM_TipoVar = TipoVar
        FRM_FiltroOrig = FiltroOrig
        FRM_FiltroAtual = FiltroAtual
        FRM_filtra_especial = filtra_especial
        FRM_Tem_Filtro = Tem_Filtro
        FRM_ConTelaOrdem = ConTelaOrdem
        FRM_Quantid = Quantid
        FRM_Filtrou = Filtrou
        FRM_BarraFerramentasPressionada = BarraFerramentasPressionada
        FRM_VariasVezes = VariasVezes
        FRM_XInserir = XInserir
        FRM_XOrigem = XOrigem
        FRM_SQLAtivo = SQLAtivo
        
        ReDim FRM_Filtros(UBound(Filtros, 1), UBound(Filtros, 2))
        ReDim FRM_Ordens(UBound(Ordens, 1)) As Integer
        
        For Count = LBound(Filtros, 1) To UBound(Filtros, 1)
            For Count2 = LBound(Filtros, 2) To UBound(Filtros, 2)
                FRM_Filtros(Count, Count2) = Filtros(Count, Count2)
            Next Count2
        Next Count
        For Count = LBound(Ordens) To UBound(Ordens)
            FRM_Ordens(Count) = Ordens(Count)
        Next Count
    ElseIf GuardaOUPegaValores = "P" Then  'Regravando os valores relativos a tela atual variáveis de definição da tela
        ContFil = FRM_ContFil
        Ordem = FRM_Ordem
        Campos_Obrig = FRM_Campos_Obrig
        TipoVar = FRM_TipoVar
        FiltroOrig = FRM_FiltroOrig
        FiltroAtual = FRM_FiltroAtual
        filtra_especial = FRM_filtra_especial
        Tem_Filtro = FRM_Tem_Filtro
        ConTelaOrdem = FRM_ConTelaOrdem
        Quantid = FRM_Quantid
        Filtrou = FRM_Filtrou
        BarraFerramentasPressionada = FRM_BarraFerramentasPressionada
        VariasVezes = FRM_VariasVezes
        XInserir = FRM_XInserir
        XOrigem = FRM_XOrigem
        SQLAtivo = FRM_SQLAtivo

        ReDim Filtros(UBound(FRM_Filtros, 1), UBound(FRM_Filtros, 2))
        ReDim Ordens(UBound(FRM_Ordens, 1))
        
        For Count = LBound(FRM_Filtros, 1) To UBound(FRM_Filtros, 1)
            For Count2 = LBound(FRM_Filtros, 2) To UBound(FRM_Filtros, 2)
                Filtros(Count, Count2) = FRM_Filtros(Count, Count2)
            Next Count2
        Next Count
        For Count = LBound(FRM_Ordens) To UBound(FRM_Ordens)
            Ordens(Count) = FRM_Ordens(Count)
        Next Count
    End If
End Sub

Private Sub subHabilitaBotoes()
    Dim SN As Boolean
    If (TDBGrid1.BOF And TDBGrid1.EOF) Then
    'If funTabelaVazia(Adodc1) Then
        SN = False
    Else
        SN = True
    End If
    'Objetivo: Habilita os Botões da Tela
    CmdCheque.Enabled = SN
    CmdImprimir.Enabled = SN
    CmdSelTodos.Enabled = SN
    CmdImpVerso.Enabled = SN
    CmdVerso.Enabled = SN
    If TipoPagto = "Ch" Then
        CmdNominal.Enabled = SN
        CmdCopia.Enabled = SN
        CmdChSel.Enabled = SN
        CmdChConsol.Enabled = SN
    End If
    
    'Verifica se tem Filtro Ativo
'    If ContFil = 0 Then
'       CmdRemoverFiltro.Enabled = False
'    Else
'       CmdRemoverFiltro.Enabled = True
'    End If
End Sub
Private Sub subDesabilitaBotoes()
    'Objetivo: Desabilita os Botões da Tela
    CmdCheque.Enabled = False
    CmdImprimir.Enabled = False
    CmdSelTodos.Enabled = False
    CmdImpVerso.Enabled = False
    CmdVerso.Enabled = False
    If TipoPagto = "Ch" Then
        CmdCopia.Enabled = False
        CmdChSel.Enabled = False
        CmdChConsol.Enabled = False
        CmdNominal.Enabled = False
    End If
End Sub





Private Sub CboNominal_KeyPress(KeyAscii As Integer)
    If Len(CboNominal) = 50 Then
        If KeyAscii <> 8 And CboNominal.SelLength = 0 Then
            KeyAscii = 0
            Beep
        End If
    End If
End Sub

Private Sub CmdChConsol_Click()
    Dim ExisteSel As Boolean, XLB_TEMDIFERENTE As Boolean
    Dim ValorCons As Double
    Dim XLT_NOMINAL As String, XLT_PROXNOMINAL As String
        
    ExisteSel = False
    XLB_TEMDIFERENTE = False
    XLT_NOMINAL = "Primeiro"
    
    TDBGrid1.MoveFirst
    'While Not (TDBGrid1.EOF) And ExisteSel <> True
    While Not (TDBGrid1.EOF)
        If TDBGrid1.Columns("Seleção").Value = "S" And TDBGrid1.Columns("Nº Doc. Pagto.") = "" Then
            'Apresentar o nominal quando for o mesmo fornecedor e a Empresa quando for Transf. Bancária
            If XLT_NOMINAL = "Primeiro" Then
                If TDBGrid1.Columns("TipoDoc") = "TB" Then
                    XLT_NOMINAL = PEmpresa
                Else
                    XLT_NOMINAL = TDBGrid1.Columns("Favorecido/Nominal")
                End If
            Else
                If TDBGrid1.Columns("TipoDoc") = "TB" Then
                    XLT_PROXNOMINAL = PEmpresa
                Else
                    XLT_PROXNOMINAL = TDBGrid1.Columns("Favorecido/Nominal")
                End If
                If XLT_NOMINAL <> XLT_PROXNOMINAL And XLB_TEMDIFERENTE = False Then
                    XLT_NOMINAL = ""
                    XLB_TEMDIFERENTE = True
                End If
            End If
            If TDBGrid1.Columns("Desconto/Acréscimo") <> "" Then
                ValorCons = ValorCons + (CDbl(TDBGrid1.Columns("valor").Value) + CDbl(TDBGrid1.Columns("Desconto/Acréscimo").Value))
            Else
                ValorCons = ValorCons + CDbl(TDBGrid1.Columns("Valor").Value)
            End If
            ExisteSel = True
        End If
        TDBGrid1.MoveNext
    Wend
    
    TDBGrid1.MoveFirst
    If Not ExisteSel Then
        MsgBox "Não existem pagamentos selecionados.", vbCritical, "ATENÇÃO"
        subHabilitaBotoes
        CmdPesquisar.Enabled = True
        CmdSair.Enabled = True
        TDBGrid1.Enabled = True
        Exit Sub
    End If
    
    TipoCh = "C"
    
    TDBGrid1.Enabled = False
    DtpData.Enabled = False
    CmdPesquisar.Enabled = False
    CmdSair.Enabled = False
    subDesabilitaBotoes
    
    PanCheque.Height = 2760
    PanCheque.Left = (TDBGrid1.Width - PanCheque.Width) / 2
    PanCheque.Top = (TDBGrid1.Height - PanCheque.Height) / 2
    
    PanCheque.Enabled = True
    
    TxtVerso.Visible = True
    TxtVerso.Enabled = True
    TxtVerso.Text = ""
    TxtCidade.Visible = True
    TxtNroCheque.Visible = True
    CboNominal.Visible = True
    CboNominal.Top = 1545
    CboCCorrente2.Visible = True
    CboCCorrente2.Top = 1170
    CboCCorrente2.BoundText = TDBGrid1.Columns("CodContaCorrente")
    LblVerso.Visible = True
    LblCidade.Visible = True
    LblNominal.Visible = True
    LblNominal.Top = 1590
    LblNroCheque.Visible = True
    LblCCorrente.Visible = True
    LblCCorrente.Top = 1200
    
    CmdImpCheque.Top = 2280
    CmdImpCheque.Left = 4920
    CmdRetornar.Top = 2280
    CmdRetornar.Left = 6105
    
    PanCheque.Caption = "Impressão do Cheque Consolidado"
    TxtCidade.Text = XCidade
    CboNominal.Text = XLT_NOMINAL
    LblEmissao.Visible = True
    DtpEmissao.Visible = True
    TxtNroCheque.Text = ""
    
    LblVlCons.Visible = True
    LblVlCons2.Visible = True
    LblVlCons2.Caption = Format(ValorCons, "standard")
    
    PanCheque.Visible = True
    TxtNroCheque.SetFocus
End Sub

Private Sub CmdCheque_Click()
    
    If TipoPagto = "Ch" Then
        If TDBGrid1.Columns("Nº Doc. Pagto.") <> "" Then
            MsgBox "Este cheque já foi emitido.", vbCritical, "ATENÇÃO"
            Exit Sub
        End If
            
        TipoCh = "U"
        
        TDBGrid1.Enabled = False
        DtpData.Enabled = False
        CmdPesquisar.Enabled = False
        CmdSair.Enabled = False
        
        subDesabilitaBotoes
        PanCheque.Height = 2760
        PanCheque.Left = (TDBGrid1.Width - PanCheque.Width) / 2
        PanCheque.Top = (TDBGrid1.Height - PanCheque.Height) / 2
        LblVlCons.Visible = False
        LblVlCons2.Visible = False
        PanCheque.Enabled = True
        PanCheque.Visible = True
        PanCheque.Caption = "Painel de Impressão do Cheque"
        
        CmdImpCheque.Top = 2280
        CmdImpCheque.Left = 4920
        CmdRetornar.Top = 2280
        CmdRetornar.Left = 6105
        
        LblNroCheque.Visible = True
        LblNroCheque.Top = 510
        TxtNroCheque.Visible = True
        TxtNroCheque.Enabled = True
        TxtNroCheque.Text = ""
        TxtNroCheque.Top = 525
        TxtNroCheque.SetFocus
   
        LblEmissao.Visible = True
        LblEmissao.Top = 525
        DtpEmissao.Visible = True
        DtpEmissao.Top = 510

        TxtCidade.Visible = True
        TxtCidade.Text = XCidade
        TxtCidade.Top = 840
        LblCidade.Visible = True
        LblCidade.Top = 870
        
        LblCCorrente.Visible = True
        LblCCorrente.Top = 1200
        CboCCorrente2.Visible = True
        CboCCorrente2.Top = 1170
        'CboCCorrente2.BoundText = CboCCorrente.BoundText
        CboCCorrente2.BoundText = TDBGrid1.Columns("CodContaCorrente")
        
        LblNominal.Visible = True
        LblNominal.Top = 1590
        CboNominal.Visible = True
        CboNominal.Top = 1545
        If TDBGrid1.Columns("TipoDoc") = "TB" Then
            CboNominal.Text = PEmpresa
        Else
            CboNominal.Text = TDBGrid1.Columns("Favorecido/Nominal")
        End If
        
        TxtVerso.Visible = True
        TxtVerso.Enabled = True
        TxtVerso.Top = 1905
        TxtVerso.Text = TDBGrid1.Columns("Favorecido/Nominal") + " - " + TDBGrid1.Columns("Nota Fiscal") + " - " + TDBGrid1.Columns("Descrição")
        LblVerso.Visible = True
        LblVerso.Top = 1935
    Else
        TDBGrid1.MoveFirst
        While Not (TDBGrid1.EOF) And ExisteSel <> True
            If TDBGrid1.Columns("Seleção").Value = "S" And TDBGrid1.Columns("Nº Doc. Pagto.") = "" Then
                ExisteSel = True
            End If
            TDBGrid1.MoveNext
        Wend
        TDBGrid1.MoveFirst
        If Not ExisteSel Then
            MsgBox "Não existem pagamentos selecionados.", vbCritical, "ATENÇÃO"
            'PanCheque.Visible = False
            subHabilitaBotoes
            CmdPesquisar.Enabled = True
            CmdSair.Enabled = True
            TDBGrid1.Enabled = True
            Exit Sub
        End If
    
        Select Case TipoPagto
            Case "B1"
                PanBordero.Left = (TDBGrid1.Width - PanBordero.Width) / 2
                PanBordero.Top = (TDBGrid1.Height - PanBordero.Height) / 2
                PanBordero.Enabled = True
                PanBordero.Visible = True
                CboCCBordero.BoundText = TDBGrid1.Columns("CodContaCorrente")
'                If MsgBox("Confirma emissao do Borderô ?", vbYesNo + vbQuestion + vbDefaultButton1, "Atenção") = vbYes Then
'                    Call subImpBordero1
'                Else
'                    Exit Sub
'                End If
                CmdCheque.Enabled = False
            Case "B2"
                PanBordero.Left = (TDBGrid1.Width - PanBordero.Width) / 2
                PanBordero.Top = (TDBGrid1.Height - PanBordero.Height) / 2
                PanBordero.Enabled = True
                PanBordero.Visible = True
                CboCCBordero.BoundText = TDBGrid1.Columns("CodContaCorrente")
'                If MsgBox("Confirma emissao do Borderô ?", vbYesNo + vbQuestion + vbDefaultButton1, "Atenção") = vbYes Then
'                    Call subImpBordero2
'                Else
'                    Exit Sub
'                End If
                CmdCheque.Enabled = False
            Case "B3"
                PanBordero.Left = (TDBGrid1.Width - PanBordero.Width) / 2
                PanBordero.Top = (TDBGrid1.Height - PanBordero.Height) / 2
                PanBordero.Enabled = True
                PanBordero.Visible = True
                CboCCBordero.BoundText = TDBGrid1.Columns("CodContaCorrente")
'                If MsgBox("Confirma emissao do Borderô ?", vbYesNo + vbQuestion + vbDefaultButton1, "Atenção") = vbYes Then
'                    Call subImpBordero3
'                Else
'                    Exit Sub
'                End If
                CmdCheque.Enabled = False
            Case "DC" 'Débito em conta
                LblNroCheque.Caption = "Nº Doc:"
                LblCCorrente.Top = 930
                CboCCorrente2.Top = 900
                LblEmissao.Visible = False
                DtpEmissao.Visible = False
                LblCidade.Visible = False
                TxtCidade.Visible = False
                LblNominal.Visible = False
                CboNominal.Visible = False
                LblVerso.Visible = False
                TxtVerso.Visible = False
                LblVlCons.Visible = False
                LblVlCons2.Visible = False
                CmdImpCheque.Top = 1300
                CmdRetornar.Top = 1300
                PanCheque.Caption = "Efetivar Débito em Conta Corrente"
                PanCheque.Height = 1800
                PanCheque.Left = (TDBGrid1.Width - PanCheque.Width) / 2
                PanCheque.Top = (TDBGrid1.Height - PanCheque.Height) / 2
                PanCheque.Visible = True
                PanCheque.Enabled = True
                TipoCh = "DC"
            Case "CC" 'crédito em conta
                LblNroCheque.Caption = "Nº Doc:"
                LblCCorrente.Top = 930
                CboCCorrente2.Top = 900
                LblEmissao.Visible = False
                DtpEmissao.Visible = False
                LblCidade.Visible = False
                TxtCidade.Visible = False
                LblNominal.Visible = False
                CboNominal.Visible = False
                LblVerso.Visible = False
                TxtVerso.Visible = False
                LblVlCons.Visible = False
                LblVlCons2.Visible = False
                CmdImpCheque.Top = 1300
                CmdRetornar.Top = 1300
                PanCheque.Caption = "Efetivar Crédito em Conta Corrente"
                PanCheque.Height = 1800
                PanCheque.Left = (TDBGrid1.Width - PanCheque.Width) / 2
                PanCheque.Top = (TDBGrid1.Height - PanCheque.Height) / 2
                PanCheque.Visible = True
                PanCheque.Enabled = True
                TipoCh = "CC"
        End Select
    End If
End Sub

Private Sub CmdChSel_Click()
    Dim ExisteSel As Boolean

    ExisteSel = False
    TDBGrid1.MoveFirst
    While Not (TDBGrid1.EOF) And ExisteSel <> True
        If TDBGrid1.Columns("Seleção").Value = "S" And TDBGrid1.Columns("Nº Doc. Pagto.") = "" Then
            ExisteSel = True
        End If
        TDBGrid1.MoveNext
    Wend
    TDBGrid1.MoveFirst
    If Not ExisteSel Then
        MsgBox "Não existem pagamentos selecionados.", vbCritical, "ATENÇÃO"
        subHabilitaBotoes
        CmdPesquisar.Enabled = True
        CmdSair.Enabled = True
        TDBGrid1.Enabled = True
        Exit Sub
    End If
        
    TipoCh = "S"
    
    TDBGrid1.Enabled = False
    DtpData.Enabled = False
    CmdSair.Enabled = False
    CmdPesquisar.Enabled = False
    
    subDesabilitaBotoes
    
    PanCheque.Height = 2100
    PanCheque.Left = (TDBGrid1.Width - PanCheque.Width) / 2
    PanCheque.Top = (TDBGrid1.Height - PanCheque.Height) / 2
    PanCheque.Caption = "Impressão Cheques Selecionados"
    
    CmdImpCheque.Top = 1620
    CmdImpCheque.Left = 4920
    CmdRetornar.Top = 1620
    CmdRetornar.Left = 6105
    
    CboNominal.Visible = False
    LblNominal.Visible = False
    
    TxtVerso.Visible = False
    LblVerso.Visible = False
 
    TxtNroCheque.Visible = True
    LblNroCheque.Visible = True
    LblNroCheque.Top = 525
    TxtNroCheque.Enabled = True
    TxtNroCheque.Top = 510
       
    LblEmissao.Visible = True
    LblEmissao.Top = 525
    DtpEmissao.Visible = True
    DtpEmissao.Top = 510
    'dtpEmissao.value = Format$(dtpData.value, "DD/MM/YY")
    
    TxtCidade.Visible = True
    TxtCidade.Text = XCidade
    TxtCidade.Top = 840
    LblCidade.Visible = True
    LblCidade.Top = 870
    
    LblCCorrente.Visible = True
    LblCCorrente.Top = 1200
    CboCCorrente2.Visible = True
    CboCCorrente2.Top = 1170
    'CboCCorrente2.BoundText = CboCCorrente.BoundText
    CboCCorrente2.BoundText = TDBGrid1.Columns("CodContaCorrente")
    
    LblVlCons.Visible = False
    LblVlCons2.Visible = False
    PanCheque.Visible = True
    PanCheque.Enabled = True
    TxtNroCheque.SetFocus
End Sub

Private Sub CmdCopia_Click()
  Dim Sql As String
  Dim NroCheque As String
  Dim XNominal As String
  Dim SelecaoCons, ConjuncaoCons As String
  Dim CodConta As Integer
  Dim ChSimples As Boolean, ChCons As Boolean
  Dim Posicao As Variant
  Dim XLA_SUBRELATORIO As ADODB.Recordset
  Dim XLO_SUBRELATORIO2 As ADODB.Recordset
  
  'Verificações
  If MsgBox("Confirma emissão da cópia do cheque?", vbQuestion + vbYesNo, "ATENÇÃO") = vbNo Then Exit Sub

  TelaCheques.MousePointer = vbHourglass

'  If Not ChSimples And Not ChCons Then
'    MsgBox "Este nº de cheque não existe.", vbCritical, "ATENÇÃO!"
'    Exit Sub
'  End If
  
    XGT_SELECAO = ""
    XGT_CONJUNCAO = ""
    SelecaoCons = ""
    ConjuncaoCons = ""
  
  TDBGrid1.MoveFirst
  While Not TDBGrid1.EOF
    If TDBGrid1.Columns("Nº Doc. Pagto.") <> "" Then
      If TDBGrid1.Columns("Consolidado") = "" Then
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
          "(ConsFINCheques.dupl_tx_docpagrec = '" & Format(TDBGrid1.Columns("Nº Doc. Pagto."), "0000000") & _
          "' and ConsFINCheques.coco_cd_codigo = " & TDBGrid1.Columns("CodContaCorrente") & ")"
        XGT_CONJUNCAO = " OR "
        ChSimples = True
      ElseIf TDBGrid1.Columns("Consolidado") = "S" Then
        Posicao = TDBGrid1.Bookmark 'Posição do 1º cheque consolidado
        NroCheque = Format(TDBGrid1.Columns("Nº Doc. Pagto."), "0000000")
        CodConta = CInt(TDBGrid1.Columns("CodContaCorrente"))
        While Not (TDBGrid1.EOF)
          If NroCheque = Format(TDBGrid1.Columns("Nº Doc. Pagto."), "0000000") And _
             TDBGrid1.Columns("Consolidado") = "S" Then
            TDBGrid1.Columns("Consolidado") = "I" 'Marcar "I" para cheque que foi incluso na cópia
          End If
          TDBGrid1.MoveNext
        Wend
        SelecaoCons = SelecaoCons & ConjuncaoCons & _
          "(ConsFINCopiaConsolidado.dupl_tx_docpagrec = '" & NroCheque & _
          "' and ConsFINCopiaConsolidado.coco_cd_codigo = " & CodConta & " and ConsFINCopiaConsolidado.dupl_tx_debcred='D')"
        ConjuncaoCons = " OR "
        ChCons = True
        TDBGrid1.Bookmark = Posicao
      End If
    End If
    TDBGrid1.MoveNext
  Wend
  
  'Existem cheques simples
  If ChSimples Then
    XNominal = TDBGrid1.Columns("Favorecido/Nominal")
    
    'Abre os recordsets e verifica se eles possuem dados
    Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINCheques WHERE " & XGT_SELECAO)
    If XGO_RSRELATORIO.EOF Then
      MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
      Me.MousePointer = vbDefault
      Exit Sub
    End If
    Set XLA_SUBRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINDistribCopiaCheque")
    Set XLO_SUBRELATORIO2 = ConexaoRelatorio.Execute("SELECT * FROM ConsFINCChequeDescAcresc")
    
    'Abre o relatório
    FrmVisRelatoriosEXT.Caption = "Cópia de Cheque Simples"
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\CopiaCheque.rpt")
    
    'Passa o recordset para o relatório
    XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1

    'Ativa os Relatórios
    XGR_RELATORIO.FormulaFields.GetItemByName("Cidade").Text = Chr(34) + PCidade + Chr(34)
    XGR_RELATORIO.FormulaFields.GetItemByName("Nominal").Text = Chr(34) + XNominal + Chr(34)
    FrmVisRelatoriosEXT.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XLA_SUBRELATORIO, "ConsDistribCopiaCheque"
    FrmVisRelatoriosEXT.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XLO_SUBRELATORIO2, "DescAcresc"
    FrmVisRelatoriosEXT.SubVerRelatorio XGR_RELATORIO, ""
    TelaCheques.MousePointer = vbDefault
  End If
  
  'Existem cheques consolidados
  If ChCons Then
    'Abre os recordsets e verifica se eles possuem dados
    Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINCopiaConsolidado WHERE " & SelecaoCons)
    If XGO_RSRELATORIO.EOF Then
      MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
      Me.MousePointer = vbDefault
      Exit Sub
    End If
    Set XLO_SUBRELATORIO2 = ConexaoRelatorio.Execute("SELECT * FROM ConsFINCChequeDescAcresc")

    'Abre o relatório
    FrmVisRelatorios_2.Caption = "Cópia de Cheque Consolidado"
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\CopiaChequeCons.rpt")

    'Passa o recordset para o relatório
    XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1

    'Ativa os Relatórios
    XGR_RELATORIO.FormulaFields.GetItemByName("Cidade").Text = Chr(34) + XCidade + Chr(34)
    FrmVisRelatorios_2.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XLO_SUBRELATORIO2, "DescAcresc"
    FrmVisRelatorios_2.SubVerRelatorio XGR_RELATORIO, ""
  End If
  
  TelaCheques.MousePointer = vbDefault
End Sub


Function funChecarCampos(Tipo As String) As Boolean
    funChecarCampos = True
    
    If Tipo = "U" Or Tipo = "S" Or Tipo = "C" Then
        If FunObrigatorioTXT(TxtNroCheque, "Nº do cheque é obrigatório.") Then Exit Function
        If FunObrigatorioTXT(TxtCidade, "O campo Cidade é obrigatório.") Then Exit Function
        'If funObrigatorioCBO(CboCCorrente, "A Conta Corrente é obrigatória.") Then Exit Function
    ElseIf Tipo = "N" Then
        If FunObrigatorioCBO(CboNominal, "O campo Nominal é obrigatório.") Then Exit Function
    End If
    
    funChecarCampos = False
End Function

Private Sub CmdEfetivar_Click()
    Dim XLL_CODDUPL As Long

    XFT_BORDERO = CStr(FunPegaGuardaUltimo("B"))
    '***************CONTABILIDADE*******************
    'possui o módulo de contabilidade
    If XGB_PQUALICONT Then
        If funMesFechado(DtpEmissao2.Value) <> "A" Then
            MsgBox "Não é possível efetivar o pagamento nessa data, pois o mês contábil já foi fechado. " _
                + Chr(13) + "Entre em contato com a Contabilidade.", vbCritical, "ATENÇÃO"
            Exit Sub
        End If
    End If
    '***********************************************
    TDBGrid1.MoveFirst
    While Not TDBGrid1.EOF
        If TDBGrid1.Columns("Seleção").Value = "S" Then
            Conexao.Execute "UPDATE Duplicatas SET dupl_tx_docpagrec = '" & XFT_BORDERO & "', dupl_tx_status='R',dupl_dt_pagrec = " & FunNuloData(DtpEmissao2.Value, NomeSgbd) & "," & _
                            "coco_cd_codigo='" & CboCCBordero.BoundText & "' WHERE  dupl_cd_duplicata= " & TDBGrid1.Columns("Cód. Duplicata").Value
            subAtualizaNotasFiscais (TDBGrid1.Columns("Fatura"))
            XLL_CODDUPL = TDBGrid1.Columns("Cód. Duplicata").Value
        End If
        TDBGrid1.MoveNext
    Wend
    
    '***************CONTABILIDADE*******************
'    If XGT_TIPOEXPORTACAO = "PC" Then 'Provisão e Caixa
'        SubBaseCaixaProvisionado XLL_CODDUPL, DtpEmissao2.Value, True
'    Else 'Base Caixa
'        SubBaseCaixa XLL_CODDUPL, DtpEmissao2.Value, True
'    End If
    SubContabilizarParcela XLL_CODDUPL, DtpEmissao2.Value, True
    '***********************************************
    
    Select Case TipoPagto
        Case "B1"
            If MsgBox("Borderô efetivado com sucesso. Deseja imprimir o Borderô ?", vbYesNo + vbQuestion + vbDefaultButton1, "Atenção") = vbYes Then
               Call subImpBordero1(XFT_BORDERO)
            End If
        Case "B2"
            If MsgBox("Borderô efetivado com sucesso. Deseja imprimir o Borderô ?", vbYesNo + vbQuestion + vbDefaultButton1, "Atenção") = vbYes Then
               Call subImpBordero2(XFT_BORDERO)
            End If
        Case "B3"
             Call subImpBordero3(XFT_BORDERO)
    End Select
    
    CmdEfetivar.Enabled = False
End Sub

Private Sub CmdImpBordero_Click()
    XFT_BORDERO = ""
    Select Case TipoPagto
        Case "B1"
             Call subImpBordero1(XFT_BORDERO)
        Case "B2"
             Call subImpBordero2(XFT_BORDERO)
        Case "B3"
             Call subImpBordero3(XFT_BORDERO)
    End Select
End Sub

Private Sub CmdImpCheque_Click()
    'On Error GoTo TrataErro:
    Dim GuardY, GuardX As Single
    Dim TamanhoPapel As Single
    Dim Campo As String
    Dim LargPapel As Single, AltPapel As Single
    Dim XNominal As String
    Dim ResDoc As Object
    
    If funChecarCampos(TipoCh) Then Exit Sub
    
    If TipoCh = "N" Then
        TDBGrid1.Columns("Favorecido/Nominal") = CboNominal.Text
        CmdRetornar_Click
        Exit Sub
    End If
    
    If TipoCh = "U" Or TipoCh = "S" Or TipoCh = "C" Then
        If FunObrigatorioTXT(TxtNroCheque, "O preenchimento do Número do Cheque é Obrigatório!") Then
            TxtNroCheque.SetFocus
            Exit Sub
        End If
    
        'Verifica se o cheque já foi emitido
        SubQOpenRecordset ResDoc, "select dupl_cd_duplicata from duplicatas where dupl_tx_debcred='D' and coco_cd_codigo = " & CboCCorrente2.BoundText & " and dupl_tx_TipoPagRec = '1' and dupl_tx_docpagrec ='" & TxtNroCheque.Text & "'", "Estatico"
        If Not ResDoc.EOF Then
            MsgBox "Este cheque já foi emitido!", vbCritical, "ATENÇÃO!"
            Exit Sub
        End If
        ResDoc.Close
        
        If MsgBox("Prepare o formulário e confirme a impressão.", vbOKCancel, "ATENÇÃO") = vbCancel Then Exit Sub
    ElseIf TipoCh = "CC" Or TipoCh = "DC" Then
        If FunObrigatorioTXT(TxtNroCheque, "O preenchimento do Número do Documento é Obrigatório!") Then
            TxtNroCheque.SetFocus
            Exit Sub
        End If
    End If
    
    Select Case TipoCh
        Case "U"
            Call subImpCheque
        Case "S"
            Call subImpChSel(CDbl(TxtNroCheque.Text))
        Case "C"
            Call subImpChCons
        Case "V"
            If FunObrigatorioTXT(TxtVerso, "O preenchimento do Verso é Obrigatório!") Then
                TxtVerso.Text = TDBGrid1.Columns("Favorecido/Nominal") + " - " + TDBGrid1.Columns("Nota Fiscal") + " - " + TDBGrid1.Columns("Descrição")
                TxtVerso.SetFocus
                Exit Sub
            End If
            'If Mid(TDBGrid1.Columns("NumDocPagto"), 1, 1) <> "V" Then
            If TDBGrid1.Columns("Verso") <> "S" Then
                Conexao.Execute "INSERT INTO VersoCheques(coco_cd_codigo,vech_tx_numcheque,vech_tx_descricaonominal,vech_tx_descricaoverso) " & _
                " VALUES (" & TDBGrid1.Columns("CodContaCorrente") & ",'" & Format(TxtNroCheque.Text, "0000000") & "','" & FunNulo(TDBGrid1.Columns("Favorecido/Nominal")) & "','" & FunNulo(TxtVerso.Text) & "')"
                'TDBGrid1.Columns("NumDocPagto") = Format(TxtNroCheque.Text, "V0000000")
                TDBGrid1.Columns("Verso") = "S"
            Else
                Conexao.Execute "UPDATE VersoCheques SET vech_tx_descricaoverso = '" & TxtVerso.Text & "' WHERE  coco_cd_codigo= " & TDBGrid1.Columns("CodContaCorrente") & " and vech_tx_numcheque = '" & Format(TxtNroCheque.Text, "0000000") & "'"
            End If
        Case "CC"
            subCreditoConta
        Case "DC"
            subCreditoConta
    End Select
    
    CmdRetornar_Click

Exit Sub

TrataErro:
    funTrataErros (ComMensagem)
    Exit Sub
End Sub



Private Sub CmdImprimeVerso_Click()
    On Error GoTo TrataErro:
    Dim TamanhoPapel As Single
    Dim RecebeCampo As String
    Dim LargPapel As Single, AltPapel As Single
    Dim ResVersoCheques As Object
    
    Printer.ScaleMode = 7  'vbCentimeters
    
    TamanhoPapel = Printer.PaperSize
    
    Printer.Orientation = 1  'Portrait
    LargPapel = 17.6 / 567 'Convertendo Twips para Cms
    AltPapel = 7.6 / 567 'Convertendo Twips para Cms
    
    If FunObrigatorioTXT(TxtInicio, "O número do cheque é obrigatório!") Then
        TxtInicio.SetFocus
        Exit Sub
    End If
    
    If FunObrigatorioTXT(TxtFim, "O número do cheque é obrigatório!") Then
        TxtFim.SetFocus
        Exit Sub
    End If
    
    If FunObrigatorioCBO(CboCCorrente, "O Banco é obrigatório!") Then
        CboCCorrente.SetFocus
        Exit Sub
    End If
         
    SubQOpenRecordset ResVersoCheques, "SELECT * FROM ConsFINVersoCheques WHERE coco_cd_codigo = " & CboCCorrente.BoundText & " AND vech_tx_numcheque >='" & TxtInicio.Text & "' AND vech_tx_numcheque <= '" & TxtFim.Text & "'", "Estatico"
    
    'Printer.CurrentY = 0
    If Not (ResVersoCheques.EOF And ResVersoCheques.BOF) Then
        If MsgBox("Confirma emissão dos versos dos cheques?", vbQuestion + vbYesNo, "ATENÇÃO") = vbNo Then Exit Sub
        ResVersoCheques.MoveFirst
        While Not (ResVersoCheques.EOF)
            Printer.CurrentY = 0
            Printer.CurrentY = Printer.CurrentY + 0.5
            RecebeCampo = FunNulo(ResVersoCheques!vech_tx_descricaoverso)
            subQuebraTexto RecebeCampo, 4, 13.5, 8, "ARIAL", False, False
            Printer.EndDoc
            ResVersoCheques.MoveNext
     '       Printer.CurrentY = Printer.CurrentY + 7.1
        Wend
    Else
        MsgBox "Não existe cheque para este banco com essa numeração.", vbCritical, "ATENÇÃO"
        Exit Sub
    End If
    ResVersoCheques.Close
    CmdRetornaVerso_Click
    Exit Sub

TrataErro:
    funTrataErros (ComMensagem)
    Exit Sub
End Sub

Private Sub CmdImprimir_Click()
    If TipoPagto <> "B3" Then
        Call subImprimeListagemGRIDUnBound(2, TDBGrid1.PrintInfo, "Listagem de Pagamentos a Realizar")
    Else
       Dim XLT_BORDERO As String, XLT_BANCO As String
       'XLT_BORDERO = CStr(FunPegaGuardaUltimo("B"))

        While Not (TDBGrid1.EOF) And ExisteSel <> True
            If TDBGrid1.Columns("Seleção").Value = "S" And TDBGrid1.Columns("Nº Doc. Pagto.") = "" Then
                ExisteSel = True
            End If
            TDBGrid1.MoveNext
        Wend
        TDBGrid1.MoveFirst
        If Not ExisteSel Then
            MsgBox "Não existem pagamentos selecionados.", vbCritical, "ATENÇÃO"
            'PanCheque.Visible = False
            subHabilitaBotoes
            CmdPesquisar.Enabled = True
            CmdSair.Enabled = True
            TDBGrid1.Enabled = True
            Exit Sub
        End If
        
       TelaCheques.MousePointer = vbHourglass

       XGT_SELECAO = ""
       XGT_CONJUNCAO = ""
       TDBGrid1.MoveFirst
       While Not TDBGrid1.EOF
           If TDBGrid1.Columns("Seleção").Value = "S" Then
               XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + "(ConsFINRelFinanceiros.dupl_cd_duplicata = " & TDBGrid1.Columns("Cód. Duplicata").Value & ")"
               XGT_CONJUNCAO = " OR "

               'Conexao.Execute "UPDATE Duplicatas SET dupl_tx_docpagrec = '" & XLT_BORDERO & "', dupl_tx_status='R',dupl_dt_pagrec = " & FunNuloData(DtpEmissao2.Value, NomeSgbd) & "" & _
               '"WHERE  dupl_cd_duplicata= " & TDBGrid1.Columns("Cód. Duplicata").Value
               'subAtualizaNotasFiscais (TDBGrid1.Columns("Fatura"))

               XLT_BANCO = TDBGrid1.Columns("Conta Corrente") '"BANCO: " + DatConta.Recordset.Fields("banc_tx_descricao") + "  -  " + "AG: " + DatConta.Recordset.Fields("coco_cd_agencia") + "  -  " + "C/C: " + DatConta.Recordset.Fields("coco_tx_conta")
           End If
           TDBGrid1.MoveNext
       Wend

       'Abre os recordsets e verifica se eles possuem dados
       Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelFinanceiros WHERE " & XGT_SELECAO)
       
       If XGO_RSRELATORIO.EOF Then
           MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
           FrmRelPagtoRealizar.MousePointer = vbDefault
           Exit Sub
       End If
       Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")

       'Carrega os relatórios
       FrmVisRelatorios.Caption = "Borderô 3"
       Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\Bordero3.rpt")

       'Passa o recordset para o relatório
       XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO

       'Ativa os Relatórios
       With XGR_RELATORIO.FormulaFields
           .GetItemByName("NumBordero").Text = Chr(34) & XLT_BORDERO & Chr(34)
           .GetItemByName("CodEmpresa").Text = Chr(34) & CStr(PCodEmpresa) & Chr(34)
           .GetItemByName("Banco").Text = Chr(34) & CStr(XLT_BANCO) & Chr(34)
       End With
       FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
       FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
       TelaCheques.MousePointer = vbDefault
    End If
End Sub




Private Sub CmdImpVerso_Click()
   PanVerso.Left = (TDBGrid1.Width - PanVerso.Width) / 2
   PanVerso.Top = (TDBGrid1.Height - PanVerso.Height) / 2
   TxtInicio.Text = ""
   TxtFim.Text = ""
   CboCCorrente.Text = ""
   PanVerso.Enabled = True
   PanVerso.Visible = True
End Sub

Private Sub CmdNominal_Click()
'    If TDBGrid1.Columns("NumDocPagto") <> "" Then
'        MsgBox "Este cheque já foi emitido.", vbCritical, "ATENÇÃO"
'        Exit Sub
'    End If
'
    TipoCh = "N"

    TDBGrid1.Enabled = False
    DtpData.Enabled = False
    CmdPesquisar.Enabled = False
    CmdSair.Enabled = False
        
    subDesabilitaBotoes
    PanCheque.Height = 1560
    PanCheque.Left = (TDBGrid1.Width - PanCheque.Width) / 2
    PanCheque.Top = (TDBGrid1.Height - PanCheque.Height) / 2
        
    CmdImpCheque.Top = 1050
    CmdImpCheque.Left = 4920
    CmdImpCheque.Caption = "&Confimar"
    CmdRetornar.Top = 1050
    CmdRetornar.Left = 6105
    
    LblVlCons.Visible = False
    LblVlCons2.Visible = False
    PanCheque.Enabled = True
    PanCheque.Visible = True
    
    TxtNroCheque.Visible = False
    DtpEmissao.Visible = False
    CboCCorrente2.Visible = False
    TxtVerso.Visible = False
    TxtVerso.Text = TDBGrid1.Columns("Favorecido/Nominal") + " - " + TDBGrid1.Columns("Nota Fiscal") + " - " + TDBGrid1.Columns("Descrição")
    TxtCidade.Visible = False
    CboNominal.Visible = True
    CboNominal.Top = 600
    LblNroCheque.Visible = False
    LblEmissao.Visible = False
    LblCCorrente.Visible = False
    LblVerso.Visible = False
    LblCidade.Visible = False
    LblNominal.Visible = True
    LblNominal.Top = 615
       
    PanCheque.Caption = "Alteração do Nominal"
    
    CboNominal.Text = TDBGrid1.Columns("Favorecido/Nominal")
    CboNominal.SetFocus
            
End Sub

Private Sub CmdPesquisar_Click()
    Dim Sql As String
    Dim teste As Integer
    
    'If funObrigatorioCBO(CboCCorrente, "O Banco deve ser selecionado!") Then Exit Sub

'    If TipoPagto = "Ch" Then
'        sql = "SELECT * FROM ConsFINCheques WHERE dupl_tx_status = 'C' AND dupl_tx_debcred = 'D' AND dupl_tx_tipopagrec = '1' AND dupl_dt_vencimento <= '" & Format$(dtpData.value, "MM/DD/YY") & "' AND coco_cd_codigo=" & CboCCorrente.BoundText & " AND dupl_tx_estorno is null ORDER BY dupl_dt_vencimento ASC"
'    ElseIf TipoPagto = "B1" Then
'        sql = "SELECT * FROM ConsFINCheques WHERE dupl_tx_status = 'C' AND dupl_tx_debcred = 'D' AND dupl_tx_tipopagrec = '2' AND dupl_dt_vencimento <= '" & Format$(dtpData.value, "MM/DD/YY") & "' AND coco_cd_codigo=" & CboCCorrente.BoundText & " AND dupl_tx_estorno is null ORDER BY dupl_dt_vencimento ASC"
'    ElseIf TipoPagto = "B2" Then
'        sql = "SELECT * FROM ConsFINCheques WHERE dupl_tx_status = 'C' AND dupl_tx_debcred = 'D' AND dupl_tx_tipopagrec = '3' AND dupl_dt_vencimento <= '" & Format$(dtpData.value, "MM/DD/YY") & "' AND coco_cd_codigo=" & CboCCorrente.BoundText & " AND dupl_tx_estorno is null ORDER BY dupl_dt_vencimento ASC"
'    End If
    
    Select Case TipoPagto
        Case "Ch"
            Sql = "SELECT * FROM ConsFINCheques WHERE empr_cd_empresa = " & PCodEmpresa & " and dupl_tx_status = 'C' AND dupl_tx_debcred = 'D' AND dupl_tx_tipopagrec = '1' AND dupl_dt_vencimento <= " & FunNuloData(DtpData.Value, NomeSgbd) & " AND dupl_tx_estorno is null and (Estoque is null or Estoque='N') ORDER BY dupl_dt_vencimento ASC"
        Case "B1"
            Sql = "SELECT * FROM ConsFINCheques WHERE empr_cd_empresa = " & PCodEmpresa & " and dupl_tx_status = 'C' AND dupl_tx_debcred = 'D' AND dupl_tx_tipopagrec = '2' AND dupl_dt_vencimento <= " & FunNuloData(DtpData.Value, NomeSgbd) & " AND dupl_tx_estorno is null and (Estoque is null or Estoque='N') ORDER BY dupl_dt_vencimento ASC"
        Case "B2"
            Sql = "SELECT * FROM ConsFINCheques WHERE empr_cd_empresa = " & PCodEmpresa & " and dupl_tx_status = 'C' AND dupl_tx_debcred = 'D' AND dupl_tx_tipopagrec = '3' AND dupl_dt_vencimento <= " & FunNuloData(DtpData.Value, NomeSgbd) & " AND dupl_tx_estorno is null and (Estoque is null or Estoque='N') ORDER BY dupl_dt_vencimento ASC"
        Case "B3"
            Sql = "SELECT * FROM ConsFINCheques WHERE empr_cd_empresa = " & PCodEmpresa & " and dupl_tx_status = 'C' AND dupl_tx_debcred = 'D' AND dupl_tx_tipopagrec = '7' AND dupl_dt_vencimento <= " & FunNuloData(DtpData.Value, NomeSgbd) & " AND dupl_tx_estorno is null and (Estoque is null or Estoque='N') ORDER BY dupl_dt_vencimento ASC"
        Case "DC"
            Sql = "SELECT * FROM ConsFINCheques WHERE empr_cd_empresa = " & PCodEmpresa & " and dupl_tx_status = 'C' AND dupl_tx_debcred = 'D' AND dupl_tx_tipopagrec = '4' AND dupl_dt_vencimento <= " & FunNuloData(DtpData.Value, NomeSgbd) & " AND dupl_tx_estorno is null and (Estoque is null or Estoque='N') ORDER BY dupl_dt_vencimento ASC"
        Case "CC"
            Sql = "SELECT * FROM ConsFINCheques WHERE empr_cd_empresa = " & PCodEmpresa & " and dupl_tx_status = 'C' AND dupl_tx_debcred = 'C' AND dupl_tx_tipopagrec = '5' AND dupl_dt_vencimento <= " & FunNuloData(DtpData.Value, NomeSgbd) & " AND dupl_tx_estorno is null and (Estoque is null or Estoque='N') ORDER BY dupl_dt_vencimento ASC"
    End Select
    
    subCarregaVetorGrid Sql, Array("dupl_dt_vencimento", "focl_tx_razaosocial", "historico", "dupl_vl_valor", "DA", "selecao", "dupl_cd_duplicata", "bancofornecedor", "bafo_nm_agencia", "bafo_cd_agencia", "bafo_nr_conta", "NumDocumento", "dupl_nr_duplicata", "dupl_nr_fatura", "dupl_tx_docpagrec", "coco_cd_codigo", "BAEmpresa", "tido_tx_Sigla"), Vetor1, TDBGrid1
    
    If Vetor1(0, 0) = Empty Then
       TDBGrid1.Refresh
       subDesabilitaBotoes
       CmdSair.Enabled = True
    Else
        TDBGrid1.MoveFirst
        Do While Not TDBGrid1.EOF
           TDBGrid1.Columns("Seleção").Value = "N"
           TDBGrid1.MoveNext
        Loop
    End If
    
    TDBGrid1.SetFocus
    
    filtra_especial = True
    
    If Vetor1(0, 0) <> Empty Then
        subHabilitaBotoes
        TDBGrid1.MoveFirst
    End If
    
    'TelaCheques.Caption = "Relação de Pagamentos em Atraso até " & Format$(dtpData.value, "DD/MM/YY")
    TelaCheques.Caption = "Relação de Pagamentos até " & Format$(DtpData.Value, "DD/MM/YY")
    
    CarregouGrid = True
        
End Sub



Private Sub CmdRetBordero_Click()
    TDBGrid1.Enabled = True
    DtpData.Enabled = True
    CmdPesquisar.Enabled = True
    PanBordero.Visible = False
    PanBordero.Enabled = False
    subHabilitaBotoes
    CmdSair.Enabled = True
End Sub

Private Sub CmdRetornar_Click()
    TDBGrid1.Enabled = True
    DtpData.Enabled = True
    CmdPesquisar.Enabled = True
    PanCheque.Visible = False
    PanCheque.Enabled = False
    subHabilitaBotoes
    TxtNroCheque.Text = ""
    TxtCidade.Text = ""
    CboNominal.Text = ""
    TxtVerso.Text = ""
    CmdSair.Enabled = True
End Sub

Private Sub CmdRetornaVerso_Click()
    TDBGrid1.Enabled = True
    DtpData.Enabled = True
    CmdPesquisar.Enabled = True
    PanVerso.Visible = False
    PanVerso.Enabled = False
    subHabilitaBotoes
    CmdSair.Enabled = True
End Sub

Private Sub CmdSair_Click()
    Unload TelaCheques

End Sub


Private Sub CmdSelTodos_Click()
  TDBGrid1.MoveFirst
  If Not TDBGrid1.EOF And Not TDBGrid1.BOF Then
     While Not TDBGrid1.EOF
         If CmdSelTodos.Caption = "Limpa &Todos" Then
             TDBGrid1.Columns("Seleção").Value = "N"
             LblTotBordero2 = Format(CDbl(FunNuloVal(LblTotBordero2)) - (CDbl(TDBGrid1.Columns("valor").Value) + CDbl(FunNuloVal(TDBGrid1.Columns("Desconto/Acréscimo").Value))), "standard")
         Else
             TDBGrid1.Columns("Seleção").Value = "S"
             LblTotBordero2 = Format(CDbl(FunNuloVal(LblTotBordero2)) + (CDbl(TDBGrid1.Columns("valor").Value) + CDbl(FunNuloVal(TDBGrid1.Columns("Desconto/Acréscimo").Value))), "standard")
         End If
         TDBGrid1.Refresh
         TDBGrid1.MoveNext
     Wend
  End If
  TDBGrid1.MoveFirst
  If CmdSelTodos.Caption = "Sel. &Todos" Then
    CmdSelTodos.Caption = "Limpa &Todos"
  Else
    CmdSelTodos.Caption = "Sel. &Todos"
  End If
End Sub

Private Sub CmdVerso_Click()
Dim ResVerso As Object
    If TDBGrid1.Columns("Nº Doc. Pagto.") <> "" Then
        TipoCh = "V"
        
        PanCheque.Enabled = True
        PanCheque.Height = 1890
        PanCheque.Left = (TDBGrid1.Width - PanCheque.Width) / 2
        PanCheque.Top = (TDBGrid1.Height - PanCheque.Height) / 2
        PanCheque.Caption = "Cadastro de Verso do Cheque"
        
        CmdImpCheque.Top = 1430
        CmdImpCheque.Left = 4650
        CmdImpCheque.Caption = "Confirmar"
        CmdRetornar.Top = 1430
        CmdRetornar.Left = 5930
        
        LblEmissao.Visible = False
        DtpEmissao.Visible = False
        CboNominal.Visible = False
        LblNominal.Visible = False
        TxtCidade.Visible = False
        LblCidade.Visible = False
        LblCCorrente.Visible = False
        CboCCorrente2.Visible = False
        TxtVerso.Visible = True
        TxtVerso.Enabled = True
        
        SubQOpenRecordset ResVerso, "SELECT vech_tx_descricaoverso from VersoCheques WHERE coco_cd_codigo= " & TDBGrid1.Columns("CodContaCorrente") & " and vech_tx_numcheque = '" & TDBGrid1.Columns("Nº Doc. Pagto.") & "'", "Estatico"
        If Not ResVerso.EOF Then TxtVerso.Text = ResVerso!vech_tx_descricaoverso
        ResVerso.Close
        
        'TxtVerso.Text = TDBGrid1.Columns("Favorecido/Nominal") + " - " + TDBGrid1.Columns("Nota Fiscal") + " - " + TDBGrid1.Columns("Descrição")
        
        TxtVerso.Top = 1005
        LblVerso.Top = 1035
        LblVerso.Visible = True
        TxtNroCheque.Text = Right(TDBGrid1.Columns("Nº Doc. Pagto."), 7)
        TxtNroCheque.Enabled = False
        
        LblVlCons.Visible = False
        LblVlCons2.Visible = False
        PanCheque.Visible = True
        TxtVerso.SetFocus
    Else
        MsgBox "Este cheque ainda não foi emitido.", vbCritical, "ATENÇÃO"
        Exit Sub
    End If
End Sub




Private Sub TDBGrid1_DblClick()
  If Not TDBGrid1.EOF And Not TDBGrid1.BOF Then
      If TDBGrid1.Columns("Seleção").Value = "N" Then
         TDBGrid1.Columns("Seleção").Value = "S"
         LblTotBordero2 = Format(CDbl(FunNuloVal(LblTotBordero2)) + (CDbl(TDBGrid1.Columns("valor").Value) + CDbl(FunNuloVal(TDBGrid1.Columns("Desconto/Acréscimo").Value))), "standard")
      Else
         TDBGrid1.Columns("Seleção").Value = "N"
         LblTotBordero2 = Format(CDbl(FunNuloVal(LblTotBordero2)) - (CDbl(TDBGrid1.Columns("valor").Value) + CDbl(FunNuloVal(TDBGrid1.Columns("Desconto/Acréscimo").Value))), "standard")
      End If
      TDBGrid1.Refresh
  End If
End Sub




Private Sub TDBGrid1_FetchRowStyle(ByVal Split As Integer, Bookmark As Variant, ByVal RowStyle As TrueDBGrid70.StyleDisp)
    If TDBGrid1.Columns("Nº Doc. Pagto.").CellText(Bookmark) <> "" Then
    'If TDBGrid1.Columns("NumDocPagto").Text <> "" Then
        RowStyle.ForeColor = &HFF&
    End If
End Sub

Private Sub TDBGrid1_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    If Button = 2 Then   'Verifica se o botão da direita foi pressionado
        MsgBox "Esta tela não pode ser filtrada."
'        Set Formulario = TelaCheques
'        subTelaValoresGlobais "P"
'        funExecutaFiltro Adodc1, TDBGrid1, X
'        subTelaValoresGlobais "G"
    End If
    
    subHabilitaBotoes

End Sub


Private Sub Form_Activate()
'    Set Formulario = TelaCheques
'
'    Call subAjustarTela
'
''    If CarregouGrid Then
''        If Not PrimeiraVez Then
''            subTelaValoresGlobais "P"
''        End If
''
''        PrimeiraVez = False
''    End If
'
'    MskEmissao.Text = Format$(Now, "DD/MM/YY")
'
'    'PrimeiraVez = False
'
'    subHabilitaBotoes
End Sub

Private Sub Form_Load()
    Dim ResPadrao As Object
    
    Set Formulario = TelaCheques
    
    If TipoPagto <> "Ch" Then
        LblTotBordero1.Visible = True
        LblTotBordero2.Caption = ""
        LblTotBordero2.Visible = True
        CmdCopia.Visible = False
        CmdChSel.Visible = False
        CmdChConsol.Visible = False
        CmdNominal.Visible = False
        CmdVerso.Visible = False
        CmdImpVerso.Visible = False
        CmdCheque.Caption = "&Borderô"
        CmdCheque.Top = 15
        'CmdCheque.Left = 450
        CmdCheque.Left = 50
        CmdSelTodos.Top = 15
        'CmdSelTodos.Left = 2550
        CmdSelTodos.Left = 1750
        CmdImprimir.Top = 15
        'CmdImprimir.Left = 4650
        CmdImprimir.Left = 3450
        CmdSair.Top = 15
        'CmdSair.Left = 6765
        CmdSair.Left = 5165
        LblTotBordero1.Left = CmdSair.Left + 1500
        LblTotBordero2.Left = CmdSair.Left + 2200
        PanBotoes.Height = 420
        PanBotoes.Top = 4215
        LblEmissao2(2).Visible = True
        LblEmissao2(2).Enabled = True
        DtpEmissao2.Visible = True
        DtpEmissao2.Enabled = True
        DtpEmissao2.Value = Format$(Now, "DD/MM/YY")
        CmdPesquisar.Left = 7545
        If TipoPagto = "DC" Then
            CmdCheque.Caption = "&Efetivar"
        ElseIf TipoPagto = "CC" Then
            CmdCheque.Caption = "&Efetivar"
            LblPendentes(0).Caption = "   CRÉDITOS PENDENTES ATÉ:"
            TelaCheques.Caption = "Relação de Créditos Pendentes"
        End If
    End If
    
    Call subAjustarTela
    
    'MdiPrincipal.Enabled = False
    subManutencaoJanelasAtivas "I", "TelaCheques"
    
    subConectarControleDadosNV DatConta, "SELECT * FROM ConsGENCCcombo where empr_cd_empresa=" & PCodEmpresa & " ORDER BY coco_tx_Descricao", Estatico
    subConectarControleDadosNV Datnominal, "SELECT banc_tx_descricao FROM Bancos ", Estatico
    
    DtpData.Value = Format$(Now, "DD/MM/YY")
    
    SubQOpenRecordset ResPadrao, "SELECT Empr_tx_cidade FROM Empresas", "Estatico"
    XCidade = ResPadrao!empr_tx_cidade
    ResPadrao.Close
    
    subDesabilitaBotoes
    
    CarregouGrid = False
    
    
    'activ
    DtpEmissao.Value = Format$(Now, "DD/MM/YY")
    
    subHabilitaBotoes
    
End Sub

Private Sub Form_Unload(Cancel As Integer)
   'MdiPrincipal.Enabled = True
   subManutencaoJanelasAtivas "R", "TelaCheques"
   Unload Me
End Sub

Private Sub TxtNroCheque_LostFocus()
    If TipoCh <> "CC" And TipoCh <> "DC" Then
        TxtNroCheque.Text = Format(TxtNroCheque, "0000000")
    End If
End Sub



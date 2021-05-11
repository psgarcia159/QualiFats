VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form TelaDuplicatas 
   Caption         =   "Manutenção e Consulta de Duplicatas"
   ClientHeight    =   4545
   ClientLeft      =   60
   ClientTop       =   1335
   ClientWidth     =   8910
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   4545
   ScaleWidth      =   8910
   WindowState     =   2  'Maximized
   Begin Threed.SSPanel PanPagamento 
      Height          =   1950
      Left            =   630
      TabIndex        =   19
      Top             =   855
      Visible         =   0   'False
      Width           =   7680
      _Version        =   65536
      _ExtentX        =   13547
      _ExtentY        =   3440
      _StockProps     =   15
      Caption         =   "Pagamento"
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
      Enabled         =   0   'False
      Begin VB.ComboBox CboTipoPag 
         Height          =   315
         ItemData        =   "TelaDuplicatas.frx":0000
         Left            =   3270
         List            =   "TelaDuplicatas.frx":0019
         Style           =   2  'Dropdown List
         TabIndex        =   20
         Top             =   510
         Width           =   2400
      End
      Begin MSAdodcLib.Adodc DatContaCorrente 
         Height          =   330
         Left            =   2520
         Top             =   990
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
         Caption         =   "DatContaCorrente"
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
      Begin VB.CommandButton CmdRetornar 
         Caption         =   "Retornar"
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
         Left            =   6495
         TabIndex        =   24
         Top             =   1455
         Width           =   1005
      End
      Begin VB.CommandButton CmdConfirmar 
         Caption         =   "&Confirmar"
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
         Left            =   5400
         TabIndex        =   23
         Top             =   1470
         Width           =   1005
      End
      Begin VB.TextBox TxtNumDoc 
         Height          =   315
         Left            =   6555
         MaxLength       =   7
         TabIndex        =   21
         Top             =   510
         Width           =   945
      End
      Begin MSDataListLib.DataCombo CboCCorrente 
         Bindings        =   "TelaDuplicatas.frx":0073
         Height          =   330
         Left            =   1590
         TabIndex        =   22
         Top             =   990
         Width           =   5940
         _ExtentX        =   10478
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
      Begin MSComCtl2.DTPicker DtpDtPagto 
         Height          =   315
         Left            =   1200
         TabIndex        =   18
         Top             =   510
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         DateIsNull      =   -1  'True
         Format          =   20709377
         CurrentDate     =   37460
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
         Height          =   300
         Left            =   165
         TabIndex        =   35
         Top             =   1020
         Width           =   1365
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Pagamento:"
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
         Left            =   120
         TabIndex        =   28
         Top             =   540
         Width           =   1050
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Nº Doc.:"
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
         Left            =   5670
         TabIndex        =   27
         Top             =   540
         Width           =   855
      End
      Begin VB.Label Labe1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Tipo:"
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
         Left            =   2745
         TabIndex        =   26
         Top             =   540
         Width           =   465
      End
   End
   Begin Threed.SSPanel PanCheque 
      Height          =   2580
      Left            =   885
      TabIndex        =   11
      Top             =   660
      Visible         =   0   'False
      Width           =   7305
      _Version        =   65536
      _ExtentX        =   12885
      _ExtentY        =   4551
      _StockProps     =   15
      Caption         =   "Painel de Impressão do Cheque"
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
         Left            =   2880
         Top             =   1245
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
      Begin VB.CommandButton CmdImpCheque 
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
         Height          =   345
         Left            =   4725
         TabIndex        =   16
         Top             =   2085
         Width           =   1110
      End
      Begin VB.CommandButton CmdRetorna 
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
         Left            =   5925
         TabIndex        =   17
         Top             =   2085
         Width           =   1110
      End
      Begin VB.TextBox TxtVerso 
         Height          =   300
         Left            =   1485
         MaxLength       =   50
         TabIndex        =   15
         Top             =   1605
         Width           =   5550
      End
      Begin VB.TextBox TxtNroCheque 
         Height          =   300
         Left            =   1485
         MaxLength       =   9
         TabIndex        =   12
         Top             =   540
         Width           =   900
      End
      Begin VB.TextBox TxtCidade 
         Height          =   300
         Left            =   1485
         MaxLength       =   30
         TabIndex        =   13
         Top             =   880
         Width           =   2550
      End
      Begin MSDataListLib.DataCombo CboNominal 
         Bindings        =   "TelaDuplicatas.frx":0092
         Height          =   315
         Left            =   1485
         TabIndex        =   14
         Top             =   1230
         Width           =   5565
         _ExtentX        =   9816
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         ListField       =   "banc_tx_descricao"
         BoundColumn     =   "banc_cd_codigo"
         Text            =   ""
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
         TabIndex        =   32
         Top             =   1620
         Width           =   1305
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
         Left            =   135
         TabIndex        =   31
         Top             =   548
         Width           =   1320
      End
      Begin VB.Label Label6 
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
         Left            =   105
         TabIndex        =   30
         Top             =   915
         Width           =   1350
      End
      Begin VB.Label Label23 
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
         Left            =   150
         TabIndex        =   29
         Top             =   1275
         Width           =   1305
      End
   End
   Begin Threed.SSPanel PanCopia 
      Height          =   2190
      Left            =   930
      TabIndex        =   36
      Top             =   795
      Visible         =   0   'False
      Width           =   7170
      _Version        =   65536
      _ExtentX        =   12647
      _ExtentY        =   3863
      _StockProps     =   15
      Caption         =   "Cópia de Cheque"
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
      Begin VB.CommandButton CmdRetornar2 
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
         Left            =   5910
         TabIndex        =   42
         Top             =   1710
         Width           =   1110
      End
      Begin VB.CommandButton CmdImpCopia 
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
         Left            =   4725
         TabIndex        =   41
         Top             =   1710
         Width           =   1110
      End
      Begin VB.Frame Frame1 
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
         Height          =   675
         Left            =   1605
         TabIndex        =   37
         Top             =   480
         Width           =   4110
         Begin VB.TextBox TxtNroCheque3 
            Alignment       =   1  'Right Justify
            Height          =   285
            Left            =   2820
            TabIndex        =   39
            Top             =   270
            Width           =   855
         End
         Begin VB.TextBox TxtNroCheque2 
            Alignment       =   1  'Right Justify
            Height          =   285
            Left            =   1125
            TabIndex        =   38
            Top             =   270
            Width           =   855
         End
         Begin VB.Label Label5 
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
            Left            =   690
            TabIndex        =   44
            Top             =   285
            Width           =   390
         End
         Begin VB.Label Label4 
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
            Left            =   2415
            TabIndex        =   43
            Top             =   285
            Width           =   375
         End
      End
      Begin MSDataListLib.DataCombo CboCCorrente2 
         Bindings        =   "TelaDuplicatas.frx":00B1
         Height          =   330
         Left            =   1605
         TabIndex        =   40
         Top             =   1290
         Width           =   5430
         _ExtentX        =   9578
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
      Begin VB.Label Label7 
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
         Height          =   300
         Left            =   150
         TabIndex        =   45
         Top             =   1320
         Width           =   1365
      End
   End
   Begin MSDataListLib.DataCombo cboLocalizar 
      Bindings        =   "TelaDuplicatas.frx":00D0
      Height          =   315
      Left            =   2400
      TabIndex        =   25
      Top             =   3510
      Width           =   5160
      _ExtentX        =   9102
      _ExtentY        =   556
      _Version        =   393216
      MatchEntry      =   -1  'True
      Style           =   2
      ListField       =   "dupl_dt_vencimento"
      BoundColumn     =   "dupl_cd_duplicata"
      Text            =   ""
   End
   Begin TrueOleDBGrid70.TDBGrid TDBGrid1 
      Bindings        =   "TelaDuplicatas.frx":00E5
      Height          =   3450
      Left            =   45
      TabIndex        =   33
      Top             =   15
      Width           =   8805
      _ExtentX        =   15531
      _ExtentY        =   6085
      _LayoutType     =   4
      _RowHeight      =   25
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Vencimento"
      Columns(0).DataField=   "dupl_dt_vencimento"
      Columns(0).NumberFormat=   "dd/mm/yy"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Nº Proc. Pag./Rec."
      Columns(1).DataField=   "Parcela"
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Nº Doc."
      Columns(2).DataField=   "Numdocumento"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "A Receber"
      Columns(3).DataField=   "entrada"
      Columns(3).NumberFormat=   "Standard"
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "A Pagar"
      Columns(4).DataField=   "saida"
      Columns(4).NumberFormat=   "Standard"
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).Caption=   "Desconto/Acréscimo"
      Columns(5).DataField=   "DA"
      Columns(5).NumberFormat=   "Standard"
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   0
      Columns(6)._MaxComboItems=   5
      Columns(6).Caption=   "Pagto./Rec."
      Columns(6).DataField=   "dupl_dt_pagrec"
      Columns(6).NumberFormat=   "dd/mm/yy"
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(7)._VlistStyle=   0
      Columns(7)._MaxComboItems=   5
      Columns(7).Caption=   "Status"
      Columns(7).DataField=   "status"
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(8)._VlistStyle=   0
      Columns(8)._MaxComboItems=   5
      Columns(8).Caption=   "Cliente/Fornecedor"
      Columns(8).DataField=   "focl_tx_fantasia"
      Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(9)._VlistStyle=   0
      Columns(9)._MaxComboItems=   5
      Columns(9).Caption=   "Tipo Doc."
      Columns(9).DataField=   "TipoDocDesc"
      Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(10)._VlistStyle=   0
      Columns(10)._MaxComboItems=   5
      Columns(10).Caption=   "Processo Pagamento"
      Columns(10).DataField=   "dupl_dt_procpagamento"
      Columns(10).NumberFormat=   "dd/mm/yy"
      Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(11)._VlistStyle=   0
      Columns(11)._MaxComboItems=   5
      Columns(11).Caption=   "Data Conciliação"
      Columns(11).DataField=   "dupl_dt_concilia"
      Columns(11).NumberFormat=   "dd/mm/yy"
      Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(12)._VlistStyle=   0
      Columns(12)._MaxComboItems=   5
      Columns(12).Caption=   "Tipo Pagto./Rec."
      Columns(12).DataField=   "tipopagto"
      Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(13)._VlistStyle=   0
      Columns(13)._MaxComboItems=   5
      Columns(13).Caption=   "Nº Doc. Pagto./Rec."
      Columns(13).DataField=   "dupl_tx_docpagrec"
      Columns(13)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(14)._VlistStyle=   0
      Columns(14)._MaxComboItems=   5
      Columns(14).Caption=   "Conta Corrente (Empresa)"
      Columns(14).DataField=   "baempresa"
      Columns(14)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(15)._VlistStyle=   0
      Columns(15)._MaxComboItems=   5
      Columns(15).Caption=   "Conta Corrente (Fornecedor)"
      Columns(15).DataField=   "bafornecedor"
      Columns(15)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(16)._VlistStyle=   0
      Columns(16)._MaxComboItems=   5
      Columns(16).Caption=   "Exp. Cont."
      Columns(16).DataField=   "exporta"
      Columns(16)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(17)._VlistStyle=   16
      Columns(17)._MaxComboItems=   5
      Columns(17).ValueItems(0)._DefaultItem=   0
      Columns(17).ValueItems(0).Value=   "S"
      Columns(17).ValueItems(0).Value.vt=   8
      Columns(17).ValueItems(0).DisplayValue=   "Sim"
      Columns(17).ValueItems(0).DisplayValue.vt=   8
      Columns(17).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(17).ValueItems.Count=   1
      Columns(17).Caption=   "Estorno"
      Columns(17).DataField=   "dupl_tx_Estorno"
      Columns(17)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(18)._VlistStyle=   0
      Columns(18)._MaxComboItems=   5
      Columns(18).Caption=   "Codigo"
      Columns(18).DataField=   "dupl_cd_duplicata"
      Columns(18)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(19)._VlistStyle=   0
      Columns(19)._MaxComboItems=   5
      Columns(19).Caption=   "fatura"
      Columns(19).DataField=   "dupl_nr_fatura"
      Columns(19)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(20)._VlistStyle=   16
      Columns(20)._MaxComboItems=   5
      Columns(20).ValueItems(0)._DefaultItem=   0
      Columns(20).ValueItems(0).Value=   "N"
      Columns(20).ValueItems(0).Value.vt=   8
      Columns(20).ValueItems(0).DisplayValue=   "Normal"
      Columns(20).ValueItems(0).DisplayValue.vt=   8
      Columns(20).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(20).ValueItems(1)._DefaultItem=   0
      Columns(20).ValueItems(1).Value=   "P"
      Columns(20).ValueItems(1).Value.vt=   8
      Columns(20).ValueItems(1).DisplayValue=   "Pendente"
      Columns(20).ValueItems(1).DisplayValue.vt=   8
      Columns(20).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(20).ValueItems.Count=   2
      Columns(20).Caption=   "Estoque"
      Columns(20).DataField=   "Estoque"
      Columns(20)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   21
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   3
      Splits(0).RecordSelectorWidth=   503
      Splits(0)._SavedRecordSelectors=   0   'False
      Splits(0).AllowColMove=   -1  'True
      Splits(0).FetchRowStyle=   -1  'True
      Splits(0).DividerColor=   12632256
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=21"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=2011"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1931"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=17"
      Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
      Splits(0)._ColumnProps(7)=   "Column(0).AllowFocus=0"
      Splits(0)._ColumnProps(8)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(9)=   "Column(0)._MinWidth=64"
      Splits(0)._ColumnProps(10)=   "Column(1).Width=1614"
      Splits(0)._ColumnProps(11)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(12)=   "Column(1)._WidthInPix=1535"
      Splits(0)._ColumnProps(13)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(14)=   "Column(1)._ColStyle=529"
      Splits(0)._ColumnProps(15)=   "Column(1).WrapText=1"
      Splits(0)._ColumnProps(16)=   "Column(1).AllowFocus=0"
      Splits(0)._ColumnProps(17)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(18)=   "Column(1)._MinWidth=56372864"
      Splits(0)._ColumnProps(19)=   "Column(2).Width=1773"
      Splits(0)._ColumnProps(20)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(21)=   "Column(2)._WidthInPix=1693"
      Splits(0)._ColumnProps(22)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(23)=   "Column(2)._ColStyle=20"
      Splits(0)._ColumnProps(24)=   "Column(2).WrapText=1"
      Splits(0)._ColumnProps(25)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(26)=   "Column(2)._MinWidth=55182876"
      Splits(0)._ColumnProps(27)=   "Column(3).Width=1773"
      Splits(0)._ColumnProps(28)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(29)=   "Column(3)._WidthInPix=1693"
      Splits(0)._ColumnProps(30)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(31)=   "Column(3)._ColStyle=18"
      Splits(0)._ColumnProps(32)=   "Column(3).WrapText=1"
      Splits(0)._ColumnProps(33)=   "Column(3).AllowFocus=0"
      Splits(0)._ColumnProps(34)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(35)=   "Column(3)._MinWidth=55182876"
      Splits(0)._ColumnProps(36)=   "Column(4).Width=1693"
      Splits(0)._ColumnProps(37)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(38)=   "Column(4)._WidthInPix=1614"
      Splits(0)._ColumnProps(39)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(40)=   "Column(4)._ColStyle=18"
      Splits(0)._ColumnProps(41)=   "Column(4).WrapText=1"
      Splits(0)._ColumnProps(42)=   "Column(4).AllowFocus=0"
      Splits(0)._ColumnProps(43)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(44)=   "Column(4)._MinWidth=24637548"
      Splits(0)._ColumnProps(45)=   "Column(5).Width=1799"
      Splits(0)._ColumnProps(46)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(47)=   "Column(5)._WidthInPix=1720"
      Splits(0)._ColumnProps(48)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(49)=   "Column(5)._ColStyle=530"
      Splits(0)._ColumnProps(50)=   "Column(5).WrapText=1"
      Splits(0)._ColumnProps(51)=   "Column(5).AllowFocus=0"
      Splits(0)._ColumnProps(52)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(53)=   "Column(6).Width=2037"
      Splits(0)._ColumnProps(54)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(55)=   "Column(6)._WidthInPix=1958"
      Splits(0)._ColumnProps(56)=   "Column(6)._EditAlways=0"
      Splits(0)._ColumnProps(57)=   "Column(6)._ColStyle=529"
      Splits(0)._ColumnProps(58)=   "Column(6).WrapText=1"
      Splits(0)._ColumnProps(59)=   "Column(6).AllowFocus=0"
      Splits(0)._ColumnProps(60)=   "Column(6).Order=7"
      Splits(0)._ColumnProps(61)=   "Column(7).Width=2355"
      Splits(0)._ColumnProps(62)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(63)=   "Column(7)._WidthInPix=2275"
      Splits(0)._ColumnProps(64)=   "Column(7)._EditAlways=0"
      Splits(0)._ColumnProps(65)=   "Column(7)._ColStyle=528"
      Splits(0)._ColumnProps(66)=   "Column(7).WrapText=1"
      Splits(0)._ColumnProps(67)=   "Column(7).AllowFocus=0"
      Splits(0)._ColumnProps(68)=   "Column(7).Order=8"
      Splits(0)._ColumnProps(69)=   "Column(7)._MinWidth=55229656"
      Splits(0)._ColumnProps(70)=   "Column(8).Width=5106"
      Splits(0)._ColumnProps(71)=   "Column(8).DividerColor=0"
      Splits(0)._ColumnProps(72)=   "Column(8)._WidthInPix=5027"
      Splits(0)._ColumnProps(73)=   "Column(8)._EditAlways=0"
      Splits(0)._ColumnProps(74)=   "Column(8)._ColStyle=528"
      Splits(0)._ColumnProps(75)=   "Column(8).WrapText=1"
      Splits(0)._ColumnProps(76)=   "Column(8).AllowFocus=0"
      Splits(0)._ColumnProps(77)=   "Column(8).Order=9"
      Splits(0)._ColumnProps(78)=   "Column(8)._MinWidth=10"
      Splits(0)._ColumnProps(79)=   "Column(9).Width=2593"
      Splits(0)._ColumnProps(80)=   "Column(9).DividerColor=0"
      Splits(0)._ColumnProps(81)=   "Column(9)._WidthInPix=2514"
      Splits(0)._ColumnProps(82)=   "Column(9)._EditAlways=0"
      Splits(0)._ColumnProps(83)=   "Column(9)._ColStyle=528"
      Splits(0)._ColumnProps(84)=   "Column(9).WrapText=1"
      Splits(0)._ColumnProps(85)=   "Column(9).Order=10"
      Splits(0)._ColumnProps(86)=   "Column(10).Width=1905"
      Splits(0)._ColumnProps(87)=   "Column(10).DividerColor=0"
      Splits(0)._ColumnProps(88)=   "Column(10)._WidthInPix=1826"
      Splits(0)._ColumnProps(89)=   "Column(10)._EditAlways=0"
      Splits(0)._ColumnProps(90)=   "Column(10)._ColStyle=17"
      Splits(0)._ColumnProps(91)=   "Column(10).WrapText=1"
      Splits(0)._ColumnProps(92)=   "Column(10).AllowFocus=0"
      Splits(0)._ColumnProps(93)=   "Column(10).Order=11"
      Splits(0)._ColumnProps(94)=   "Column(11).Width=2011"
      Splits(0)._ColumnProps(95)=   "Column(11).DividerColor=0"
      Splits(0)._ColumnProps(96)=   "Column(11)._WidthInPix=1931"
      Splits(0)._ColumnProps(97)=   "Column(11)._EditAlways=0"
      Splits(0)._ColumnProps(98)=   "Column(11)._ColStyle=529"
      Splits(0)._ColumnProps(99)=   "Column(11).WrapText=1"
      Splits(0)._ColumnProps(100)=   "Column(11).Order=12"
      Splits(0)._ColumnProps(101)=   "Column(12).Width=2064"
      Splits(0)._ColumnProps(102)=   "Column(12).DividerColor=0"
      Splits(0)._ColumnProps(103)=   "Column(12)._WidthInPix=1984"
      Splits(0)._ColumnProps(104)=   "Column(12)._EditAlways=0"
      Splits(0)._ColumnProps(105)=   "Column(12)._ColStyle=528"
      Splits(0)._ColumnProps(106)=   "Column(12).WrapText=1"
      Splits(0)._ColumnProps(107)=   "Column(12).AllowFocus=0"
      Splits(0)._ColumnProps(108)=   "Column(12).Order=13"
      Splits(0)._ColumnProps(109)=   "Column(12)._MinWidth=8"
      Splits(0)._ColumnProps(110)=   "Column(13).Width=2223"
      Splits(0)._ColumnProps(111)=   "Column(13).DividerColor=0"
      Splits(0)._ColumnProps(112)=   "Column(13)._WidthInPix=2143"
      Splits(0)._ColumnProps(113)=   "Column(13)._EditAlways=0"
      Splits(0)._ColumnProps(114)=   "Column(13)._ColStyle=528"
      Splits(0)._ColumnProps(115)=   "Column(13).WrapText=1"
      Splits(0)._ColumnProps(116)=   "Column(13).AllowFocus=0"
      Splits(0)._ColumnProps(117)=   "Column(13).Order=14"
      Splits(0)._ColumnProps(118)=   "Column(14).Width=3096"
      Splits(0)._ColumnProps(119)=   "Column(14).DividerColor=0"
      Splits(0)._ColumnProps(120)=   "Column(14)._WidthInPix=3016"
      Splits(0)._ColumnProps(121)=   "Column(14)._EditAlways=0"
      Splits(0)._ColumnProps(122)=   "Column(14)._ColStyle=528"
      Splits(0)._ColumnProps(123)=   "Column(14).WrapText=1"
      Splits(0)._ColumnProps(124)=   "Column(14).AllowFocus=0"
      Splits(0)._ColumnProps(125)=   "Column(14).Order=15"
      Splits(0)._ColumnProps(126)=   "Column(15).Width=2858"
      Splits(0)._ColumnProps(127)=   "Column(15).DividerColor=0"
      Splits(0)._ColumnProps(128)=   "Column(15)._WidthInPix=2778"
      Splits(0)._ColumnProps(129)=   "Column(15)._EditAlways=0"
      Splits(0)._ColumnProps(130)=   "Column(15)._ColStyle=529"
      Splits(0)._ColumnProps(131)=   "Column(15).WrapText=1"
      Splits(0)._ColumnProps(132)=   "Column(15).Order=16"
      Splits(0)._ColumnProps(133)=   "Column(16).Width=1429"
      Splits(0)._ColumnProps(134)=   "Column(16).DividerColor=0"
      Splits(0)._ColumnProps(135)=   "Column(16)._WidthInPix=1349"
      Splits(0)._ColumnProps(136)=   "Column(16)._EditAlways=0"
      Splits(0)._ColumnProps(137)=   "Column(16)._ColStyle=528"
      Splits(0)._ColumnProps(138)=   "Column(16).WrapText=1"
      Splits(0)._ColumnProps(139)=   "Column(16).AllowFocus=0"
      Splits(0)._ColumnProps(140)=   "Column(16).Order=17"
      Splits(0)._ColumnProps(141)=   "Column(17).Width=1402"
      Splits(0)._ColumnProps(142)=   "Column(17).DividerColor=0"
      Splits(0)._ColumnProps(143)=   "Column(17)._WidthInPix=1323"
      Splits(0)._ColumnProps(144)=   "Column(17)._EditAlways=0"
      Splits(0)._ColumnProps(145)=   "Column(17)._ColStyle=528"
      Splits(0)._ColumnProps(146)=   "Column(17).WrapText=1"
      Splits(0)._ColumnProps(147)=   "Column(17).AllowFocus=0"
      Splits(0)._ColumnProps(148)=   "Column(17).Order=18"
      Splits(0)._ColumnProps(149)=   "Column(18).Width=1244"
      Splits(0)._ColumnProps(150)=   "Column(18).DividerColor=0"
      Splits(0)._ColumnProps(151)=   "Column(18)._WidthInPix=1164"
      Splits(0)._ColumnProps(152)=   "Column(18)._EditAlways=0"
      Splits(0)._ColumnProps(153)=   "Column(18)._ColStyle=20"
      Splits(0)._ColumnProps(154)=   "Column(18).Visible=0"
      Splits(0)._ColumnProps(155)=   "Column(18).WrapText=1"
      Splits(0)._ColumnProps(156)=   "Column(18).Order=19"
      Splits(0)._ColumnProps(157)=   "Column(19).Width=2725"
      Splits(0)._ColumnProps(158)=   "Column(19).DividerColor=0"
      Splits(0)._ColumnProps(159)=   "Column(19)._WidthInPix=2646"
      Splits(0)._ColumnProps(160)=   "Column(19)._EditAlways=0"
      Splits(0)._ColumnProps(161)=   "Column(19)._ColStyle=20"
      Splits(0)._ColumnProps(162)=   "Column(19).Visible=0"
      Splits(0)._ColumnProps(163)=   "Column(19).WrapText=1"
      Splits(0)._ColumnProps(164)=   "Column(19).Order=20"
      Splits(0)._ColumnProps(165)=   "Column(20).Width=1482"
      Splits(0)._ColumnProps(166)=   "Column(20).DividerColor=0"
      Splits(0)._ColumnProps(167)=   "Column(20)._WidthInPix=1402"
      Splits(0)._ColumnProps(168)=   "Column(20)._EditAlways=0"
      Splits(0)._ColumnProps(169)=   "Column(20)._ColStyle=528"
      Splits(0)._ColumnProps(170)=   "Column(20).Visible=0"
      Splits(0)._ColumnProps(171)=   "Column(20).WrapText=1"
      Splits(0)._ColumnProps(172)=   "Column(20).Order=21"
      Splits.Count    =   1
      PrintInfos(0)._StateFlags=   0
      PrintInfos(0).Name=   "piInternal 0"
      PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageHeaderHeight=   0
      PrintInfos(0).PageFooterHeight=   0
      PrintInfos.Count=   1
      DefColWidth     =   0
      HeadLines       =   2
      FootLines       =   1
      MultipleLines   =   0
      CellTipsWidth   =   0
      DeadAreaBackColor=   12632256
      RowDividerColor =   12632256
      RowSubDividerColor=   12632256
      DirectionAfterEnter=   1
      MaxRows         =   250000
      ViewColumnCaptionWidth=   0
      ViewColumnWidth =   0
      _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
      _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=3,.valignment=0,.bgcolor=&H80000005&"
      _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
      _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
      _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=104,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
      _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33,.fgcolor=&H0&"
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
      _StyleDefs(20)  =   "Splits(0).Style:id=111,.parent=1,.valignment=2,.wraptext=-1"
      _StyleDefs(21)  =   "Splits(0).CaptionStyle:id=120,.parent=4"
      _StyleDefs(22)  =   "Splits(0).HeadingStyle:id=112,.parent=2"
      _StyleDefs(23)  =   "Splits(0).FooterStyle:id=113,.parent=3"
      _StyleDefs(24)  =   "Splits(0).InactiveStyle:id=114,.parent=5"
      _StyleDefs(25)  =   "Splits(0).SelectedStyle:id=116,.parent=6"
      _StyleDefs(26)  =   "Splits(0).EditorStyle:id=115,.parent=7"
      _StyleDefs(27)  =   "Splits(0).HighlightRowStyle:id=117,.parent=8"
      _StyleDefs(28)  =   "Splits(0).EvenRowStyle:id=118,.parent=9"
      _StyleDefs(29)  =   "Splits(0).OddRowStyle:id=119,.parent=10"
      _StyleDefs(30)  =   "Splits(0).RecordSelectorStyle:id=121,.parent=11"
      _StyleDefs(31)  =   "Splits(0).FilterBarStyle:id=122,.parent=12"
      _StyleDefs(32)  =   "Splits(0).Columns(0).Style:id=126,.parent=111,.alignment=2"
      _StyleDefs(33)  =   "Splits(0).Columns(0).HeadingStyle:id=123,.parent=112"
      _StyleDefs(34)  =   "Splits(0).Columns(0).FooterStyle:id=124,.parent=113"
      _StyleDefs(35)  =   "Splits(0).Columns(0).EditorStyle:id=125,.parent=115"
      _StyleDefs(36)  =   "Splits(0).Columns(1).Style:id=130,.parent=111,.alignment=2"
      _StyleDefs(37)  =   "Splits(0).Columns(1).HeadingStyle:id=127,.parent=112,.alignment=2"
      _StyleDefs(38)  =   "Splits(0).Columns(1).FooterStyle:id=128,.parent=113"
      _StyleDefs(39)  =   "Splits(0).Columns(1).EditorStyle:id=129,.parent=115"
      _StyleDefs(40)  =   "Splits(0).Columns(2).Style:id=28,.parent=111"
      _StyleDefs(41)  =   "Splits(0).Columns(2).HeadingStyle:id=25,.parent=112"
      _StyleDefs(42)  =   "Splits(0).Columns(2).FooterStyle:id=26,.parent=113"
      _StyleDefs(43)  =   "Splits(0).Columns(2).EditorStyle:id=27,.parent=115"
      _StyleDefs(44)  =   "Splits(0).Columns(3).Style:id=134,.parent=111,.alignment=1"
      _StyleDefs(45)  =   "Splits(0).Columns(3).HeadingStyle:id=131,.parent=112"
      _StyleDefs(46)  =   "Splits(0).Columns(3).FooterStyle:id=132,.parent=113"
      _StyleDefs(47)  =   "Splits(0).Columns(3).EditorStyle:id=133,.parent=115"
      _StyleDefs(48)  =   "Splits(0).Columns(4).Style:id=138,.parent=111,.alignment=1"
      _StyleDefs(49)  =   "Splits(0).Columns(4).HeadingStyle:id=135,.parent=112"
      _StyleDefs(50)  =   "Splits(0).Columns(4).FooterStyle:id=136,.parent=113"
      _StyleDefs(51)  =   "Splits(0).Columns(4).EditorStyle:id=137,.parent=115"
      _StyleDefs(52)  =   "Splits(0).Columns(5).Style:id=142,.parent=111,.alignment=1"
      _StyleDefs(53)  =   "Splits(0).Columns(5).HeadingStyle:id=139,.parent=112,.alignment=2"
      _StyleDefs(54)  =   "Splits(0).Columns(5).FooterStyle:id=140,.parent=113"
      _StyleDefs(55)  =   "Splits(0).Columns(5).EditorStyle:id=141,.parent=115"
      _StyleDefs(56)  =   "Splits(0).Columns(6).Style:id=146,.parent=111,.alignment=2"
      _StyleDefs(57)  =   "Splits(0).Columns(6).HeadingStyle:id=143,.parent=112,.alignment=2"
      _StyleDefs(58)  =   "Splits(0).Columns(6).FooterStyle:id=144,.parent=113"
      _StyleDefs(59)  =   "Splits(0).Columns(6).EditorStyle:id=145,.parent=115"
      _StyleDefs(60)  =   "Splits(0).Columns(7).Style:id=150,.parent=111,.alignment=0"
      _StyleDefs(61)  =   "Splits(0).Columns(7).HeadingStyle:id=147,.parent=112,.alignment=2"
      _StyleDefs(62)  =   "Splits(0).Columns(7).FooterStyle:id=148,.parent=113"
      _StyleDefs(63)  =   "Splits(0).Columns(7).EditorStyle:id=149,.parent=115"
      _StyleDefs(64)  =   "Splits(0).Columns(8).Style:id=154,.parent=111,.alignment=0"
      _StyleDefs(65)  =   "Splits(0).Columns(8).HeadingStyle:id=151,.parent=112,.alignment=2"
      _StyleDefs(66)  =   "Splits(0).Columns(8).FooterStyle:id=152,.parent=113"
      _StyleDefs(67)  =   "Splits(0).Columns(8).EditorStyle:id=153,.parent=115"
      _StyleDefs(68)  =   "Splits(0).Columns(9).Style:id=24,.parent=111,.alignment=0"
      _StyleDefs(69)  =   "Splits(0).Columns(9).HeadingStyle:id=21,.parent=112,.alignment=2"
      _StyleDefs(70)  =   "Splits(0).Columns(9).FooterStyle:id=22,.parent=113"
      _StyleDefs(71)  =   "Splits(0).Columns(9).EditorStyle:id=23,.parent=115"
      _StyleDefs(72)  =   "Splits(0).Columns(10).Style:id=162,.parent=111,.alignment=2"
      _StyleDefs(73)  =   "Splits(0).Columns(10).HeadingStyle:id=159,.parent=112"
      _StyleDefs(74)  =   "Splits(0).Columns(10).FooterStyle:id=160,.parent=113"
      _StyleDefs(75)  =   "Splits(0).Columns(10).EditorStyle:id=161,.parent=115"
      _StyleDefs(76)  =   "Splits(0).Columns(11).Style:id=20,.parent=111,.alignment=2"
      _StyleDefs(77)  =   "Splits(0).Columns(11).HeadingStyle:id=17,.parent=112,.alignment=2"
      _StyleDefs(78)  =   "Splits(0).Columns(11).FooterStyle:id=18,.parent=113"
      _StyleDefs(79)  =   "Splits(0).Columns(11).EditorStyle:id=19,.parent=115"
      _StyleDefs(80)  =   "Splits(0).Columns(12).Style:id=166,.parent=111,.alignment=0"
      _StyleDefs(81)  =   "Splits(0).Columns(12).HeadingStyle:id=163,.parent=112,.alignment=2"
      _StyleDefs(82)  =   "Splits(0).Columns(12).FooterStyle:id=164,.parent=113"
      _StyleDefs(83)  =   "Splits(0).Columns(12).EditorStyle:id=165,.parent=115"
      _StyleDefs(84)  =   "Splits(0).Columns(13).Style:id=170,.parent=111,.alignment=0"
      _StyleDefs(85)  =   "Splits(0).Columns(13).HeadingStyle:id=167,.parent=112,.alignment=2"
      _StyleDefs(86)  =   "Splits(0).Columns(13).FooterStyle:id=168,.parent=113"
      _StyleDefs(87)  =   "Splits(0).Columns(13).EditorStyle:id=169,.parent=115"
      _StyleDefs(88)  =   "Splits(0).Columns(14).Style:id=174,.parent=111,.alignment=0"
      _StyleDefs(89)  =   "Splits(0).Columns(14).HeadingStyle:id=171,.parent=112,.alignment=2"
      _StyleDefs(90)  =   "Splits(0).Columns(14).FooterStyle:id=172,.parent=113"
      _StyleDefs(91)  =   "Splits(0).Columns(14).EditorStyle:id=173,.parent=115"
      _StyleDefs(92)  =   "Splits(0).Columns(15).Style:id=16,.parent=111,.alignment=2"
      _StyleDefs(93)  =   "Splits(0).Columns(15).HeadingStyle:id=13,.parent=112,.alignment=2"
      _StyleDefs(94)  =   "Splits(0).Columns(15).FooterStyle:id=14,.parent=113"
      _StyleDefs(95)  =   "Splits(0).Columns(15).EditorStyle:id=15,.parent=115"
      _StyleDefs(96)  =   "Splits(0).Columns(16).Style:id=178,.parent=111,.alignment=0"
      _StyleDefs(97)  =   "Splits(0).Columns(16).HeadingStyle:id=175,.parent=112,.alignment=2"
      _StyleDefs(98)  =   "Splits(0).Columns(16).FooterStyle:id=176,.parent=113"
      _StyleDefs(99)  =   "Splits(0).Columns(16).EditorStyle:id=177,.parent=115"
      _StyleDefs(100) =   "Splits(0).Columns(17).Style:id=182,.parent=111,.alignment=0"
      _StyleDefs(101) =   "Splits(0).Columns(17).HeadingStyle:id=179,.parent=112,.alignment=2"
      _StyleDefs(102) =   "Splits(0).Columns(17).FooterStyle:id=180,.parent=113"
      _StyleDefs(103) =   "Splits(0).Columns(17).EditorStyle:id=181,.parent=115"
      _StyleDefs(104) =   "Splits(0).Columns(18).Style:id=190,.parent=111"
      _StyleDefs(105) =   "Splits(0).Columns(18).HeadingStyle:id=187,.parent=112"
      _StyleDefs(106) =   "Splits(0).Columns(18).FooterStyle:id=188,.parent=113"
      _StyleDefs(107) =   "Splits(0).Columns(18).EditorStyle:id=189,.parent=115"
      _StyleDefs(108) =   "Splits(0).Columns(19).Style:id=194,.parent=111"
      _StyleDefs(109) =   "Splits(0).Columns(19).HeadingStyle:id=191,.parent=112"
      _StyleDefs(110) =   "Splits(0).Columns(19).FooterStyle:id=192,.parent=113"
      _StyleDefs(111) =   "Splits(0).Columns(19).EditorStyle:id=193,.parent=115"
      _StyleDefs(112) =   "Splits(0).Columns(20).Style:id=32,.parent=111,.alignment=0"
      _StyleDefs(113) =   "Splits(0).Columns(20).HeadingStyle:id=29,.parent=112,.alignment=2"
      _StyleDefs(114) =   "Splits(0).Columns(20).FooterStyle:id=30,.parent=113"
      _StyleDefs(115) =   "Splits(0).Columns(20).EditorStyle:id=31,.parent=115"
      _StyleDefs(116) =   "Named:id=33:Normal"
      _StyleDefs(117) =   ":id=33,.parent=0"
      _StyleDefs(118) =   "Named:id=34:Heading"
      _StyleDefs(119) =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(120) =   ":id=34,.wraptext=-1"
      _StyleDefs(121) =   "Named:id=35:Footing"
      _StyleDefs(122) =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(123) =   "Named:id=36:Selected"
      _StyleDefs(124) =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(125) =   "Named:id=37:Caption"
      _StyleDefs(126) =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(127) =   "Named:id=38:HighlightRow"
      _StyleDefs(128) =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(129) =   "Named:id=39:EvenRow"
      _StyleDefs(130) =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(131) =   "Named:id=40:OddRow"
      _StyleDefs(132) =   ":id=40,.parent=33"
      _StyleDefs(133) =   "Named:id=41:RecordSelector"
      _StyleDefs(134) =   ":id=41,.parent=34"
      _StyleDefs(135) =   "Named:id=42:FilterBar"
      _StyleDefs(136) =   ":id=42,.parent=33"
   End
   Begin Threed.SSPanel PanBotoes 
      Height          =   690
      Left            =   60
      TabIndex        =   10
      Top             =   3870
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
      Begin VB.CommandButton CmdCopia 
         Caption         =   "&Cópia Cheque"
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
         Left            =   0
         TabIndex        =   46
         Top             =   375
         Width           =   1395
      End
      Begin VB.CommandButton CmdProcPagto 
         Caption         =   "P&roc. Pagto."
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
         Left            =   1470
         TabIndex        =   5
         Top             =   375
         Width           =   1395
      End
      Begin VB.CommandButton CmdEstorno 
         BackColor       =   &H00000000&
         Caption         =   "Es&torno"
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
         Left            =   5865
         TabIndex        =   4
         Top             =   30
         Width           =   1395
      End
      Begin VB.CommandButton CmdPagamento 
         BackColor       =   &H00000000&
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
         Height          =   300
         Left            =   0
         TabIndex        =   0
         Top             =   30
         Width           =   1395
      End
      Begin VB.CommandButton CmdDescAcresc 
         BackColor       =   &H00000000&
         Caption         =   "&Desc/Acrésc"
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
         Left            =   1470
         TabIndex        =   1
         Top             =   30
         Width           =   1395
      End
      Begin VB.CommandButton CmdAlterar 
         BackColor       =   &H00000000&
         Caption         =   "&Alterar"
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
         Left            =   2940
         TabIndex        =   2
         Top             =   30
         Width           =   1395
      End
      Begin VB.CommandButton CmdCancelar 
         Caption         =   "Pe&ndente"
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
         Left            =   4410
         TabIndex        =   3
         Top             =   30
         Width           =   1395
      End
      Begin VB.CommandButton Botao_Fil 
         Caption         =   "Se&leções"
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
         Left            =   2940
         TabIndex        =   6
         Top             =   375
         Width           =   1395
      End
      Begin VB.CommandButton CmdOrdem 
         Caption         =   "&Ordem"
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
         Left            =   4410
         TabIndex        =   7
         Top             =   375
         Width           =   1395
      End
      Begin VB.CommandButton CmdImprimir 
         Caption         =   "Im&primir"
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
         Left            =   5880
         TabIndex        =   8
         Top             =   375
         Width           =   1395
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
         Left            =   7335
         TabIndex        =   9
         Top             =   375
         Width           =   1395
      End
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   330
      Left            =   7605
      Top             =   3525
      Width           =   1200
      _ExtentX        =   2117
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
   Begin VB.Label lblLocalizar 
      Alignment       =   1  'Right Justify
      Caption         =   "Localizar Vencimento:"
      ForeColor       =   &H00800000&
      Height          =   255
      Left            =   75
      TabIndex        =   34
      Top             =   3555
      Width           =   2295
   End
End
Attribute VB_Name = "TelaDuplicatas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Contador As Double 'Conta o número de saldos calculados
Dim VetorSaldo() As Single 'Esse vetor irá conter o saldo de cada linha e coluna
Dim Filtro As Boolean 'Verifica se existe filtro, caso exista é dado um refresh no controle para atualizar os dados
Dim XFT_DOCPAGREC As String

'Variáveis para a impressão do cheque
Dim XNumCheque As String
Dim XDtPagamento As Date
Dim xnota As String, Xhistorico As String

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

Sub subImprimeCopia()
  Dim Total As String
  Dim Data As String
  Dim Xmes As String
  Dim Dia As Integer, Ano As Integer, Mes As Integer
  Dim xChave As Variant
  Dim XExtenso As String
  Dim XLA_SUBRELATORIO As ADODB.Recordset
  Dim XLO_SUBRELATORIO2 As ADODB.Recordset
  
  xChave = TDBGrid1.Bookmark
  TelaDuplicatas.MousePointer = vbHourglass
  
  If Adodc1.Recordset.Fields("da") <> "" Then
    Total = CStr(Format((Adodc1.Recordset.Fields("valor") + Adodc1.Recordset.Fields("da")), "standard"))
  Else
    Total = CStr(Format(Adodc1.Recordset.Fields("valor"), "standard"))
  End If
  Ano = Year(DtpDtPagto.Value)
  Mes = Month(DtpDtPagto.Value)
  Dia = Day(DtpDtPagto.Value)
  Xmes = MonthName(Mes, False)
  Data = (CStr(Dia) + " de " + Xmes + " de " + CStr(Ano))
  XExtenso = funExtenso(CDbl(Total))
  
  'Abre os recordsets e verifica se eles possuem dados
  Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINCheques where (dupl_tx_debcred='D' and " & _
    "coco_cd_codigo = " & CboCCorrente.BoundText & " and dupl_tx_TipoPagRec = '1' and " & _
    "dupl_tx_docpagrec = '" & TxtNroCheque.Text & "' and (dupl_tx_Estorno<>'S' or (dupl_tx_estorno is null)))")
  If XGO_RSRELATORIO.EOF Then
    MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
    Me.MousePointer = vbDefault
    Exit Sub
  End If
  
  Set XLA_SUBRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINDistribCopiaCheque")
  Set XLO_SUBRELATORIO2 = ConexaoRelatorio.Execute("SELECT * FROM ConsFINCChequeDescAcresc")

  'Abre o relatório
  FrmVisRelatoriosEXT.Caption = "Cópia de Cheque"
  Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\CopiaCheque.rpt")
  
  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
  
  'Ativa os Relatórios
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("Valor").Text = Chr(34) + Format(Total, "standard") + Chr(34)
    .GetItemByName("Extenso").Text = Chr(34) + XExtenso + Chr(34)
    .GetItemByName("Cidade").Text = Chr(34) + TxtCidade.Text + Chr(34)
    .GetItemByName("NumDoc").Text = Chr(34) + TxtNroCheque.Text + Chr(34)
    .GetItemByName("Banco").Text = Chr(34) + CboCCorrente.Text + Chr(34)
    .GetItemByName("Historico").Text = Chr(34) + Xhistorico + Chr(34)
    .GetItemByName("NotaFiscal").Text = Chr(34) + xnota + Chr(34)
    .GetItemByName("Nominal").Text = Chr(34) + CboNominal.Text + Chr(34)
    .GetItemByName("Data").Text = Chr(34) + Data + Chr(34)
    .GetItemByName("NumFatura").Text = Chr(34) + TDBGrid1.Columns("Fatura") + Chr(34)
  End With
  FrmVisRelatoriosEXT.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XLA_SUBRELATORIO, "ConsDistribCopiaCheque"
  FrmVisRelatoriosEXT.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XLO_SUBRELATORIO2, "DescAcresc"
  FrmVisRelatoriosEXT.SubVerRelatorio XGR_RELATORIO, ""
  TelaDuplicatas.MousePointer = vbDefault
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
    'Objetivo: Habilita os Botões da Tela
    CmdPagamento.Enabled = True
    CmdDescAcresc.Enabled = True
    CmdAlterar.Enabled = True
    CmdCancelar.Enabled = True
    CmdSair.Enabled = True
    CmdImprimir.Enabled = True
    CmdOrdem.Enabled = True
    CmdEstorno.Enabled = True
    CmdProcPagto.Enabled = True
    CmdCopia.Enabled = True
    cboLocalizar.Enabled = True
    'Verifica se tem Filtro Ativo
    If ContFil = 0 Then
       Botao_Fil.Enabled = False
    Else
       Botao_Fil.Enabled = True
    End If
End Sub

Private Sub subDesabilitaBotoes()
    'Objetivo: Desabilita os Botões da Tela
    CmdPagamento.Enabled = False
    CmdAlterar.Enabled = False
    CmdCancelar.Enabled = False
    Botao_Fil.Enabled = False
    CmdSair.Enabled = False
    CmdImprimir.Enabled = False
    CmdOrdem.Enabled = False
    CmdDescAcresc.Enabled = False
    CmdEstorno.Enabled = False
    CmdProcPagto.Enabled = False
    CmdCopia.Enabled = False
    cboLocalizar.Enabled = False
End Sub

Private Sub Botao_Fil_Click()
    subDesabilitaBotoes
    
    Set Formulario = TelaDuplicatas
    
    subTelaValoresGlobais "P"
    TelaFiltro.Show 1 'Mostra a tela de filtros no modo modal
    subTelaValoresGlobais "G"
    
    subHabilitaBotoes

    If Filtrou = True Then
        subContaReg Adodc1
        'Adodc1.Refresh  TesteSubrecarregadadosNV
'        SQLAtivo = Adodc1.RecordSource
        subrecarregadadosNV Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
        Filtro = False
    End If
    
    If FunTabelaVazia(Adodc1) Then
       CmdAlterar.Enabled = False
       CmdCancelar.Enabled = False
       CmdPagamento.Enabled = False
       CmdDescAcresc.Enabled = False
       CmdOrdem.Enabled = False
       CmdImprimir.Enabled = False
    End If
    
    TDBGrid1.SetFocus
End Sub

Private Sub CboCCorrente_Change()
    If CboCCorrente.Text <> "" Then
        DatContaCorrente.Recordset.Bookmark = CboCCorrente.SelectedItem
    End If
End Sub

Private Sub cboLocalizar_Change()
    If cboLocalizar.BoundText <> "" Then
        Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
    End If
End Sub

Private Sub cboLocalizar_KeyUp(KeyCode As Integer, Shift As Integer)
'    If cboLocalizar.BoundText <> "" Then
'        Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
'    End If
End Sub


Private Sub cboLocalizar_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
'    If cboLocalizar.BoundText <> "" Then
'        Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
'    End If
End Sub

Private Sub CboNominal_KeyPress(KeyAscii As Integer)
    If Len(CboNominal) = 50 Then
        If KeyAscii <> 8 And CboNominal.SelLength = 0 Then
            KeyAscii = 0
            Beep
        End If
    End If
End Sub


Private Sub CboTipoPag_LostFocus()
    'If CboTipoPag.ListIndex <> 0 And CboTipoPag.ListIndex <> 1 And CboTipoPag.ListIndex <> 2 Then
    If CboTipoPag.ItemData(CboTipoPag.ListIndex) = 6 Then
        TxtNumDoc.Text = ""
        TxtNumDoc.Enabled = False
    Else
        TxtNumDoc.Enabled = True
    End If
End Sub

Private Sub CmdAlterar_Click()
    Dim ResFat As Object
    Dim XTipoFatura As String
    Dim ResTipoDoc As Object
    Dim xsigla As String
    
    If Not FunVerifica_Permissao("TelaDuplicatas", "1") Then
        Exit Sub
    End If
    
    XFormulario = "TelaDuplicatas"
    'Chave = Adodc1.Recordset.Fields("nofi_cd_notafiscal")
    NFatura = Adodc1.Recordset.Fields("dupl_nr_fatura")
    xChave = Adodc1.Recordset.Bookmark
    ChaveDp = Adodc1.Recordset.Fields("dupl_cd_duplicata")

    'Os registros frutos de um estorno não devem atender a nenhuma solicitação
    If Adodc1.Recordset.Fields("dupl_tx_Estorno") = "S" Then
        MsgBox "Não é permitido alterar um estorno!", vbCritical, "ATENÇÃO!"
        Exit Sub
    End If

    SubQOpenRecordset ResFat, "SELECT nofi_tx_controle,nofi_cd_notafiscal,nofi_tx_tipofatura FROM NotasFiscais where nofi_nr_fatura =" & NFatura, "Estatico"
    If Not (ResFat.BOF And ResFat.EOF) Then
        If Not IsNull(ResFat!nofi_tx_controle) Then
            XControleTransf = ResFat!nofi_tx_controle
        End If
        XTipoFatura = ResFat!nofi_tx_tipofatura
        If XTipoFatura <> "3" Then
            Chave = ResFat!nofi_cd_notafiscal
        End If
    End If
    ResFat.Close
    
    If IsNull(Adodc1.Recordset.Fields("focl_tx_fantasia")) Then
    'Se não existe fornecedor o registro é uma transferencia bancária ou recolhimento
        SubQOpenRecordset ResTipoDoc, "SELECT TipoDocumentos.tido_tx_sigla FROM TipoDocumentos,NotasFiscais WHERE NotasFiscais.nofi_nr_fatura = " & NFatura & " and notasfiscais.tido_cd_tipodoc = TipoDocumentos.tido_cd_tipodoc ", "Estatico"
        xsigla = ResTipoDoc!tido_tx_Sigla
        ResTipoDoc.Close
    End If
    
    XInserir = "A"
    If Adodc1.Recordset.Fields("Saida") <> 0 Then
        EntSaida = "S"
    ElseIf Adodc1.Recordset.Fields("Entrada") <> 0 Then
        EntSaida = "E"
    End If
'    If XTipoFatura = "3" Then
'        FrmFatura.Show 1
'    Else
        FrmNotasFiscais.Show 1
'    End If
    'Adodc1.Refresh TesteSubRecarregaDados
    subrecarregadadosNV Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
    TDBGrid1.Refresh
    Adodc1.Recordset.Bookmark = xChave
End Sub

Private Sub CmdCancelar_Click()
    'If Not Verifica_Permissao("FrmClientes", 1) Then Exit Sub
    'On Error GoTo TrataErro
    Dim Sql As String
    Dim TotChConsolidado As String
    Dim XTipo As String, xsigla As String
    Dim Xdoc As String
    Dim XConta As String
    Dim XFat As Integer
    Dim xcod As Integer
    Dim XData As Date
    Dim ResTransf As Object
    Dim Controle As Integer
    
    If Not FunVerifica_Permissao("TelaDuplicatas", "2") Then
        Exit Sub
    End If
    
    '***************CONTABILIDADE*******************
    'possui o módulo de contabilidade
    If XGB_PQUALICONT Then
        If funMesFechado(Adodc1.Recordset.Fields("dupl_dt_PagRec")) <> "A" Then
            If Adodc1.Recordset.Fields("dupl_tx_debcred") = "D" Then
                MsgBox "Não é possível cancelar o Pagamento, pois o mês contábil já foi fechado. " _
                    + Chr(13) + "Entre em contato com a Contabilidade.", vbCritical, "ATENÇÃO"
            Else
                MsgBox "Não é possível cancelar o Recebimento nessa data, pois o mês contábil já foi fechado. " _
                    + Chr(13) + "Entre em contato com a Contabilidade.", vbCritical, "ATENÇÃO"
            End If
            Exit Sub
        End If
    End If
    '***********************************************
    
    subDesabilitaBotoes
    
    'Os registros frutos de um estorno não devem atender a nenhuma solicitação
    If Adodc1.Recordset.Fields("dupl_tx_Estorno") = "S" Then
        MsgBox "Esta opção não é permitida para um estorno!", vbCritical, "ATENÇÃO!"
        Exit Sub
    End If
    
    If Adodc1.Recordset.Fields("dupl_tx_status") <> "R" Then
        MsgBox "Só é possível cancelar entradas/saídas cujos pagamentos já tenham sido realizados.", vbCritical, "ATENÇÃO !!"
        subHabilitaBotoes
        Exit Sub
    End If
    
    If MsgBox("Confirma Cancelamento do Pag./Rec. ?", vbCritical + vbYesNo, "CUIDADO") = vbNo Then
        subHabilitaBotoes
        Exit Sub
    End If
    TelaDuplicatas.MousePointer = vbHourglass
            
    xChave = TDBGrid1.Bookmark

    XTipo = Adodc1.Recordset.Fields("dupl_tx_tipopagrec")
    
    'Verifica se é uma transf. Bancária
    If TDBGrid1.Columns("Cliente/Fornecedor") = "" Then
        SubQOpenRecordset ResTransf, "SELECT nofi_tx_controle,tido_tx_sigla FROM ConsFINNotasFiscais where nofi_nr_fatura =" & Adodc1.Recordset.Fields("dupl_nr_fatura"), "Estatico"
        ResTransf.MoveFirst
        xsigla = ResTransf!tido_tx_Sigla
        Controle = FunNuloVal(ResTransf!nofi_tx_controle)
        ResTransf.Close
    End If
        
    Conexao.BeginTrans
    If xsigla = "TB" Then
        Xdoc = Adodc1.Recordset.Fields("dupl_tx_docpagrec")
        XConta = Adodc1.Recordset.Fields("coco_cd_codigo")
        XData = Adodc1.Recordset.Fields("dupl_dt_pagrec")
        
        SubQOpenRecordset ResTransf, "SELECT dupl_tx_docpagrec,dupl_dt_pagrec," & _
                " dupl_dt_concilia,dupl_tx_status,dupl_cd_Duplicata" & _
                " FROM NotasFiscais left join duplicatas ON duplicatas.dupl_nr_fatura = NotasFiscais.nofi_nr_fatura where nofi_tx_controle ='" & Controle & "'", "Dinamico"
        ResTransf.MoveFirst
        Do While Not ResTransf.EOF
            'Atualiza a tabela de duplicatas
            ResTransf!dupl_tx_DocPagRec = Null
            ResTransf!dupl_dt_pagrec = Null
            ResTransf!dupl_dt_concilia = Null
            ResTransf!dupl_tx_status = "C"
                                         
            If XTipo = "1" Then
                TotChConsolidado = Adodc1.Recordset.Fields("valor")
            End If
            
            '***************CONTABILIDADE*******************
            'Exclui a parte da contabilidade
            'If Adodc1.Recordset.Fields("dupl_tx_Status") = "R" Then
                Conexao.Execute "DELETE FROM Lancamentos " & _
                            " WHERE lanc_cd_OrigemFin= " & ResTransf!dupl_cd_Duplicata & "" & _
                            " AND lanc_tx_Origem = 'FD'" & _
                            " AND empr_cd_empresa = " & PCodEmpresa & ""
            'End If
            '***********************************************
            ResTransf.MoveNext
        Loop
        'Atualiza a tabela de notas fiscais
        Sql = "UPDATE NotasFiscais SET nofi_tx_status='C' WHERE nofi_tx_controle=" & Controle
        Conexao.Execute Sql
        
        ResTransf.Close
    ElseIf xsigla = "TRCC" Then 'Transferência de Custo
        MsgBox "Esta opção não é permitida para uma Transferência de Custo!", vbCritical, "ATENÇÃO!"
        Exit Sub
    'ElseIf XTipo = "1" Or XTipo = "2" Or XTipo = "3" Or XTipo = "7" Then
    ElseIf XTipo <> "6" Then
        Xdoc = Adodc1.Recordset.Fields("dupl_tx_docpagrec")
        XConta = Adodc1.Recordset.Fields("coco_cd_codigo")
        xcod = Adodc1.Recordset.Fields("dupl_cd_duplicata")
        If Not IsNull(Adodc1.Recordset.Fields("dupl_dt_pagrec")) Then XData = Adodc1.Recordset.Fields("dupl_dt_pagrec")
        XFat = Adodc1.Recordset.Fields("dupl_nr_fatura")
        
        'Tornar Pendentes documentos consolidados
        SubQOpenRecordset ResTransf, "SELECT dupl_tx_docpagrec,dupl_dt_pagrec,dupl_tx_status," & _
                " dupl_nr_Fatura,dupl_vl_Valor,dupl_dt_concilia,dupl_cd_Duplicata " & _
                " FROM Duplicatas WHERE dupl_tx_tipopagrec ='" & XTipo & "' and  dupl_tx_docPagRec='" & Xdoc & "' and dupl_tx_status='R' " & _
                " and coco_cd_codigo=" & XConta & " and dupl_dt_PagRec=" & FunNuloData(XData, NomeSgbd) & " AND(dupl_tx_Estorno<>'S' or dupl_tx_Estorno is null)", Dinamico
        ResTransf.MoveFirst
        Do While Not ResTransf.EOF
            'Atualiza a tabela de duplicatas
            ResTransf!dupl_tx_DocPagRec = Null
            ResTransf!dupl_dt_pagrec = Null
            ResTransf!dupl_dt_concilia = Null
            ResTransf!dupl_tx_status = "C"
                                         
            '***************CONTABILIDADE*******************
            'Exclui a parte da contabilidade
            'If Adodc1.Recordset.Fields("dupl_tx_Status") = "R" Then
                Conexao.Execute "DELETE FROM Lancamentos " & _
                            " WHERE lanc_cd_OrigemFin= " & ResTransf!dupl_cd_Duplicata & "" & _
                            " AND lanc_tx_Origem = 'FD'" & _
                            " AND empr_cd_empresa = " & PCodEmpresa & ""
            'End If
            '***********************************************
            
            'Atualiza a tabela de notas fiscais
            Sql = "UPDATE NotasFiscais SET nofi_tx_status='C' WHERE nofi_nr_fatura=" & ResTransf!dupl_nr_fatura
            Conexao.Execute Sql

            If XTipo = "1" Then
                If TotChConsolidado = "" Then
                    TotChConsolidado = CStr(ResTransf!dupl_vl_valor)
                Else
                    TotChConsolidado = CStr(CDbl(TotChConsolidado) + ResTransf!dupl_vl_valor)
                End If
            End If
            ResTransf.MoveNext
        Loop
        ResTransf.Close
        
'        Adodc1.Recordset.MoveFirst
'        Do While Not Adodc1.Recordset.EOF
'            If Adodc1.Recordset.Fields("dupl_tx_tipopagrec") = Xtipo And Adodc1.Recordset.Fields("coco_cd_codigo") = XConta And Adodc1.Recordset.Fields("dupl_tx_docpagrec") = Xdoc Then
'                 'Atualiza a tabela de duplicatas
'                 Sql = "UPDATE Duplicatas SET dupl_tx_docpagrec=null,dupl_dt_pagrec=null,dupl_tx_status='C' WHERE dupl_cd_duplicata=" & Adodc1.Recordset.Fields("dupl_cd_duplicata") & " and (dupl_tx_Estorno<>'S' or dupl_tx_Estorno is null)"
'                 Conexao.Execute Sql
'
'                 'Atualiza a tabela de notas fiscais
'                 Sql = "UPDATE NotasFiscais SET nofi_tx_status='C' WHERE nofi_nr_fatura=" & Adodc1.Recordset.Fields("dupl_nr_fatura")
'                 Conexao.Execute Sql
'                 If Xtipo = "1" Then
'                    If TotChConsolidado <> "" Then
'                        TotChConsolidado = CStr(CDbl(TotChConsolidado) + CDbl(Adodc1.Recordset.Fields("valor")))
'                    Else
'                        TotChConsolidado = Adodc1.Recordset.Fields("valor")
'                    End If
'                 End If
'            End If
'            Adodc1.Recordset.MoveNext
'        Loop
    Else
        'Atualiza a tabela de duplicatas
        Sql = "UPDATE Duplicatas SET dupl_tx_docpagrec=null,dupl_dt_pagrec=null,dupl_tx_status='C' WHERE dupl_cd_duplicata=" & Adodc1.Recordset.Fields("dupl_cd_duplicata")
        Conexao.Execute Sql
        
        'Atualiza a tabela de notas fiscais
        Sql = "UPDATE NotasFiscais SET nofi_tx_status='C' WHERE nofi_nr_fatura=" & Adodc1.Recordset.Fields("dupl_nr_fatura")
        Conexao.Execute Sql
        
        '***************CONTABILIDADE*******************
        'Exclui a parte da contabilidade
        'If Adodc1.Recordset.Fields("dupl_tx_Status") = "R" Then
            Conexao.Execute "DELETE FROM Lancamentos " & _
                        " WHERE lanc_cd_OrigemFin= " & Adodc1.Recordset.Fields("dupl_cd_duplicata") & "" & _
                        " AND lanc_tx_Origem = 'FD'" & _
                        " AND empr_cd_empresa = " & PCodEmpresa & ""
        'End If
        '***********************************************
    End If
            
    If XTipo = "1" Then
    'Insere os dados referentes ao cheque cancelado na tabela ChequesCancelados
        Sql = "INSERT INTO ChequesCancelados (chca_tx_numcheque,coco_cd_codigo,chca_dt_emissao,chca_vl_valor)" & _
              " VALUES ('" & Xdoc & "'," & XConta & "," & FunNuloData((XData), NomeSgbd) & "," & FunTrataFloat(TotChConsolidado) & ")"
        Conexao.Execute Sql
    
        Conexao.Execute "DELETE FROM VersoCheques where vech_tx_numcheque= '" & Xdoc & "' and coco_cd_codigo = " & XConta
    End If
    
    Conexao.CommitTrans
            
    Quantid = Quantid - 1
    MdiPrincipal.BarraStatus.Panels(3).Text = Str(Quantid) + "/" + Str(Quantid)
    If ContFil <> 0 Then
       subContaReg Adodc1
    End If

    subHabilitaBotoes
'    SQLAtivo = Adodc1.RecordSource
    subrecarregadadosNV Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
    If Not IsNull(TDBGrid1.Bookmark) Then
        TDBGrid1.MoveLast
        If TDBGrid1.Bookmark >= xChave Then
            'Se houve um filtro anteriormente pode ser que este registro não esteja mais no grid
            'Por exemplo se houve um filtro de Realizado e foi cancelado nesse momento o registro não mais estará na tela
            TDBGrid1.Bookmark = xChave
        End If
    End If
    TelaDuplicatas.MousePointer = vbDefault
Exit Sub

ResumoDoErro:
    TDBGrid1.SetFocus
    TelaDuplicatas.MousePointer = vbDefault
    Adodc1.Refresh
    TDBGrid1.Bookmark = xChave
    Exit Sub

TrataErro:
    funTrataErros (ComMensagem)
    Resume ResumoDoErro

End Sub

Private Sub CmdConfirmar_Click()
    Dim Houve_Erro As Integer  'Indica se Houve Erro
    Dim Sql As String
    Dim ResPadrao As Object
    Dim StatusDupl As String

    Houve_Erro = False
    
'    On Error GoTo RotuloErro        'Habilita a rotina de erro
    
    '***************CONTABILIDADE*******************
    'possui o módulo de contabilidade
    If XGB_PQUALICONT Then
        If funMesFechado(DtpDtPagto.Value) <> "A" Then
            If Adodc1.Recordset.Fields("dupl_tx_debcred") = "D" Then
                MsgBox "Não é possível efetivar o Pagamento nessa data, pois o mês contábil já foi fechado. " _
                    + Chr(13) + "Entre em contato com a Contabilidade.", vbCritical, "ATENÇÃO"
            Else
                MsgBox "Não é possível efetivar o Recebimento nessa data, pois o mês contábil já foi fechado. " _
                    + Chr(13) + "Entre em contato com a Contabilidade.", vbCritical, "ATENÇÃO"
            End If
            Exit Sub
        End If
    End If
    '***********************************************
    
    'Checa se os campos do painel foram preenchidos
    xChave = TDBGrid1.Bookmark
    XFT_DOCPAGREC = ""
    'If CboTipoPag.ListIndex = 0 Or CboTipoPag.ListIndex = 1 Or CboTipoPag.ListIndex = 2 Or CboTipoPag.ListIndex = 7 Then
    If CboTipoPag.ItemData(CboTipoPag.ListIndex) = 1 Then 'cheque
        If FunObrigatorioTXT(TxtNumDoc, "O número do documento é obrigatório!") Then
            TxtNumDoc.SetFocus
            Exit Sub
        End If
        
        XFT_DOCPAGREC = TxtNumDoc.Text
        'If CboTipoPag.ListIndex = 0 Then
            'Verifica se o cheque já foi emitido
            SubQOpenRecordset ResPadrao, "select dupl_cd_duplicata from duplicatas where dupl_tx_debcred='D' and coco_cd_codigo = " & CboCCorrente.BoundText & " and dupl_tx_TipoPagRec = '1' and dupl_tx_docpagrec ='" & TxtNumDoc.Text & "'", "Estatico"
            If Not ResPadrao.EOF Then
                MsgBox "Este cheque já foi emitido!", vbCritical, "ATENÇÃO!"
                Exit Sub
            End If
            ResPadrao.Close
        'End If
    ElseIf CboTipoPag.ItemData(CboTipoPag.ListIndex) = 2 Or CboTipoPag.ItemData(CboTipoPag.ListIndex) = 3 Or CboTipoPag.ItemData(CboTipoPag.ListIndex) = 7 Then 'Borderô
        If FunObrigatorioTXT(TxtNumDoc, "O número do documento é obrigatório!") Then
            TxtNumDoc.SetFocus
            Exit Sub
        End If
        XFT_DOCPAGREC = TxtNumDoc.Text
    'ElseIf CboTipoPag.ItemData(CboTipoPag.ListIndex) = 4 Or CboTipoPag.ItemData(CboTipoPag.ListIndex) = 5 Then 'crédito ou débito em conta
    Else 'crédito, débito em conta ou dinheiro
        If TxtNumDoc.Text = "" Then
            XFT_DOCPAGREC = Format(CStr(FunPegaGuardaUltimo("PR")), "A00000")
        Else
            XFT_DOCPAGREC = TxtNumDoc.Text
        End If
    End If
    
    Sql = "UPDATE Duplicatas SET dupl_tx_tipopagrec='" & CStr(CboTipoPag.ItemData(CboTipoPag.ListIndex)) & "', " & _
          "dupl_dt_pagrec =" & FunNuloData(DtpDtPagto.Value, NomeSgbd) & ", " & _
          "dupl_tx_docpagrec = '" & FunNulo(XFT_DOCPAGREC) & "', dupl_tx_status='R', " & _
          "coco_cd_codigo='" & CboCCorrente.BoundText & "' WHERE dupl_cd_duplicata=" & Chave
    Conexao.Execute Sql
    subAtualizaNotasFiscais (Adodc1.Recordset.Fields("dupl_nr_fatura"))
    
    XNumCheque = FunNulo(TxtNumDoc.Text)
    XDtPagamento = DtpDtPagto.Value
    
    PanPagamento.Enabled = False
    PanPagamento.Visible = False
    
    If CboTipoPag.ListIndex = 0 And Adodc1.Recordset.Fields("dupl_tx_DebCred") = "D" Then '1:Cheque
        If MsgBox("Deseja imprimir o cheque ?", vbInformation + vbYesNo, "ATENÇÃO!") = vbYes Then
            'Chama a rotina de impressão do cheque
            PanCheque.Enabled = True
            PanCheque.Visible = True
            PanCheque.Left = (TDBGrid1.Width - PanCheque.Width) / 2
            PanCheque.Top = (TDBGrid1.Height - PanCheque.Height) / 2
            TxtNroCheque.Text = XNumCheque
            TxtNroCheque.Enabled = False
            
            SubQOpenRecordset ResPadrao, "SELECT Empr_tx_cidade FROM Empresas", "Estatico"
            TxtCidade.Text = ResPadrao!empr_tx_cidade
            ResPadrao.Close
            
            If Not IsNull(Adodc1.Recordset.Fields("focl_tx_razaosocial")) Then CboNominal.Text = Adodc1.Recordset.Fields("focl_tx_razaosocial")
            TxtVerso.Text = TDBGrid1.Columns("Cliente/Fornecedor") + " - " + xnota + " - " + Xhistorico
            TxtCidade.SetFocus
            Exit Sub
        Else
            TDBGrid1.Enabled = True
            subHabilitaBotoes
            
            'Adodc1.Refresh TestesubrecarregadadosNV
'            SQLAtivo = Adodc1.RecordSource
            subrecarregadadosNV Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
            TDBGrid1.Bookmark = xChave
            Exit Sub
        End If
    End If
    
    TDBGrid1.Enabled = True
    subHabilitaBotoes
    
    'Adodc1.Refresh TestesubrecarregadadosNV
'    SQLAtivo = Adodc1.RecordSource
    subrecarregadadosNV Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
    TDBGrid1.Bookmark = xChave
    TDBGrid1.SetFocus
Exit Sub
    
RotuloErro:

    subDesabilitaBotoes
    Houve_Erro = True
    Select Case funTrataErros(ComMensagem)

      Case 3000
         MsgBox Campos_Obrig + " são obrigatórios", 48, "ERRO"
          Resume Next

      Case ErrChaveDuplicada
            Resume Next

      Case ErrRegistroExcluido
            Adodc1.Refresh
            Resume Next

      Case 3200
         MsgBox "Código não pode ser alterado pois existem outras tabelas vinculadas a ele.", 64, "ERRO"
          Resume Next

    End Select
End Sub

Sub subAtualizaNotasFiscais(FaturaDupl As Integer)
    Dim StatusDupl As String
    Dim ResNF As Object
    Dim xsigla As String, XControle As String
    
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
    
    SubQOpenRecordset ResNF, "SELECT nofi_tx_controle,nofi_tx_status,tido_tx_sigla,nofi_tx_tipofatura,nofi_tx_historico,nofi_nr_documento,nofi_nr_fatura FROM ConsFINNotasFiscais where nofi_nr_fatura =" & FaturaDupl, "Estatico"
    ResNF.MoveFirst
    xsigla = FunNulo(ResNF!tido_tx_Sigla)
    XControle = FunNulo(ResNF!nofi_tx_controle)
    If ResNF!nofi_tx_tipofatura = "3" Then
        Xhistorico = "Fatura"
        xnota = CStr(ResNF!nofi_nr_fatura)
    ElseIf ResNF!nofi_tx_tipofatura = "1" Or ResNF!nofi_tx_tipofatura = "2" Then
        Xhistorico = FunNulo(ResNF!nofi_tx_historico)
        xnota = ResNF!nofi_nr_documento
    End If
    If StatusDupl = "R" Then
        While Not ResNF.EOF
            ResNF!nofi_tx_status = StatusDupl
            ResNF.MoveNext
        Wend
    End If
    ResNF.Close
     
    'Atualizar as partes da transferência bancária
    If TDBGrid1.Columns("Cliente/Fornecedor").Value = "" Then 'Se não existe fornecedor o registro é uma transferencia bancária ou um recolhimento
       If xsigla = "TB" Then
            SubQOpenRecordset ResNF, "SELECT * FROM NotasFiscais WHERE nofi_tx_controle = '" & XControle & "'", "Estatico"
            ResNF.MoveFirst
            Do While Not ResNF.EOF
                'Atualiza a tabela de Duplicatas
                If CboTipoPag.ListIndex = 0 Then
                    Conexao.Execute "UPDATE Duplicatas SET dupl_tx_docpagrec = '" & XFT_DOCPAGREC & "', dupl_tx_status='R',dupl_dt_pagrec = " & FunNuloData(DtpDtPagto.Value, NomeSgbd) & " " & _
                    " where dupl_nr_fatura = " & ResNF!nofi_nr_fatura
                Else
                    Conexao.Execute "UPDATE Duplicatas SET dupl_tx_status='R',dupl_dt_pagrec = " & FunNuloData(DtpDtPagto.Value, NomeSgbd) & " " & _
                    " where dupl_nr_fatura = " & ResNF!nofi_nr_fatura
                End If
                ResNF.MoveNext
            Loop
            ResNF.Close
            'Atualiza a tabela de NotasFiscais
            Conexao.Execute "UPDATE NotasFiscais SET nofi_tx_status = '" & StatusDupl & "' where nofi_tx_controle = '" & XControle & "'"
       End If
    End If
    
    '***************CONTABILIDADE*******************
'    If XGT_TIPOEXPORTACAO = "PC" Then 'Provisão e Caixa
'        SubBaseCaixaProvisionado Adodc1.Recordset.Fields("dupl_cd_Duplicata"), DtpDtPagto.Value, False
'    Else 'Base Caixa
'        SubBaseCaixa Adodc1.Recordset.Fields("dupl_cd_Duplicata"), DtpDtPagto.Value, False
'    End If
    SubContabilizarParcela Adodc1.Recordset.Fields("dupl_cd_Duplicata"), DtpDtPagto.Value, False, False
    '***********************************************
End Sub

Private Sub CmdCopia_Click()
    If FunTabelaVazia(Adodc1) Then
        MsgBox "Não pode ser emitida nenhuma cópia, pois a tabela está vazia", vbCritical, "ATENÇÃO!"
        Exit Sub
    End If
    TDBGrid1.Enabled = False
    subDesabilitaBotoes
    CmdSair.Enabled = False
        
    PanCopia.Left = (TDBGrid1.Width - PanCopia.Width) / 2
    PanCopia.Top = (TDBGrid1.Height - PanCopia.Height) / 2
    PanCopia.Visible = True
    PanCopia.Enabled = True
    
    TxtNroCheque2.Text = TDBGrid1.Columns("Nº Doc. Pagto./Rec.").Value
    
    TxtNroCheque2.SetFocus
End Sub

Private Sub CmdDescAcresc_Click()
    Dim ResNF As Object
    
    'Os registros frutos de um estorno não devem atender a nenhuma solicitação
    If Adodc1.Recordset.Fields("dupl_tx_Estorno") = "S" Then
        MsgBox "Não é possível cadatrar um Desconto/Acréscimo para um estorno!", vbCritical, "ATENÇÃO!"
        Exit Sub
    End If
    
    Chave = Adodc1.Recordset.Fields("dupl_cd_duplicata")
    If Not IsNull(Adodc1.Recordset.Fields("Valor")) Then
        XVlDupl = Adodc1.Recordset.Fields("Valor")
    Else
        XVlDupl = 0
    End If
    xChave = Adodc1.Recordset.Bookmark
    'PanBotoes.Enabled = False
    'TDBGrid1.Enabled = False
    TelaDescAcresc.Show 1
    
    Set Formulario = TelaDuplicatas
    'Adodc1.Refresh
    TDBGrid1.Refresh
    Adodc1.Recordset.Bookmark = xChave
    subrecarregadadosNV Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
    
    'subrecarregadadosNV Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
    'subConectarControleDados Adodc1, "SELECT * FROM ConsFINDuplicatas ORDER BY dupl_dt_vencimento", Estatico
    
End Sub

Private Sub CmdEstorno_Click()
    Dim Sql As String
    Dim codbancoforn As Integer
    Dim Posicao As Variant
    
    If Not FunVerifica_Permissao("TelaDuplicatas", "1") Then
        Exit Sub
    End If
    
    Posicao = Adodc1.Recordset.Bookmark
    If TDBGrid1.Columns("status").Text = "Realizado" And TDBGrid1.Columns("Tipo Pagto./Rec.").Text <> "Dinheiro" Then
    'If TDBGrid1.Columns("status").Text = "Realizado" And TDBGrid1.Columns("Tipo Pagto./Rec.").Text = "Cheque" Then
        If Adodc1.Recordset.Fields("dupl_tx_Estorno") = "S" Then
            If MsgBox("Parcela já estornada! Deseja cancelar o estorno?", vbYesNo + vbCritical, "ATENÇÃO") = vbYes Then
               Conexao.Execute "DELETE FROM Duplicatas WHERE dupl_nr_fatura = " & CStr(TDBGrid1.Columns("Fatura")) & " And dupl_tx_Estorno = 'S'"
            Else
               Exit Sub
            End If
        Else
            If MsgBox("Confirma o estorno da parcela?", vbYesNo + vbCritical, "ATENÇÃO") = vbYes Then
                'A função TrataFloat para tentar solucionar um erro ocorrido na APAE onde o valor foi multiplicado por dez
                'Sql = "INSERT INTO Duplicatas(dupl_nr_duplicata,dupl_dt_vencimento,dupl_vl_valor,dupl_tx_status,dupl_tx_tipopagrec,dupl_tx_docpagrec,coco_cd_codigo,bafo_cd_codigo,dupl_tx_debcred,dupl_nr_fatura,dupl_dt_pagrec,dupl_tx_Estorno)" & _
                      " VALUES ('" & Right(Adodc1.Recordset.Fields("parcela"), 1) & "'," & FunNuloData(TDBGrid1.Columns("Vencimento"), NomeSgbd) & "," & -(FunTrataFloat(Adodc1.Recordset.Fields("Valor"))) & ",'" & Adodc1.Recordset.Fields("dupl_tx_Status") & "'," & _
                      "'" & CStr(Adodc1.Recordset.Fields("dupl_tx_tipopagrec")) & "','" & FunNulo(TDBGrid1.Columns("Nº Doc. Pagto./Rec.")) & "'," & Adodc1.Recordset.Fields("coco_cd_codigo") & "," & FunNuloVal(Adodc1.Recordset.Fields("bafo_cd_codigo")) & "," & _
                      "'" & Adodc1.Recordset.Fields("dupl_tx_debcred") & "'," & CStr(TDBGrid1.Columns("Fatura")) & "," & FunNuloData(TDBGrid1.Columns("Pagto./Rec."), NomeSgbd) & ", 'S')"
                Sql = "INSERT INTO Duplicatas(dupl_nr_duplicata,dupl_dt_vencimento,dupl_vl_valor,dupl_tx_status,dupl_tx_tipopagrec,dupl_tx_docpagrec,coco_cd_codigo,bafo_cd_codigo,dupl_tx_debcred,dupl_nr_fatura,dupl_dt_pagrec,dupl_tx_Estorno)" & _
                      " VALUES ('" & Right(Adodc1.Recordset.Fields("parcela"), 1) & "'," & FunNuloData(TDBGrid1.Columns("Vencimento"), NomeSgbd) & ", " & (Str(-Adodc1.Recordset.Fields("Valor"))) & ",'" & Adodc1.Recordset.Fields("dupl_tx_Status") & "'," & _
                      "'" & Trim(Str(Adodc1.Recordset.Fields("dupl_tx_tipopagrec"))) & "','" & FunNulo(TDBGrid1.Columns("Nº Doc. Pagto./Rec.")) & "'," & Adodc1.Recordset.Fields("coco_cd_codigo") & "," & FunNuloVal(Adodc1.Recordset.Fields("bafo_cd_codigo")) & "," & _
                      "'" & Adodc1.Recordset.Fields("dupl_tx_debcred") & "'," & Str(TDBGrid1.Columns("Fatura")) & "," & FunNuloData(TDBGrid1.Columns("Pagto./Rec."), NomeSgbd) & ", 'S')"
                Conexao.Execute Sql
                
                Sql = "INSERT INTO Duplicatas(dupl_nr_duplicata,dupl_dt_vencimento,dupl_vl_valor,dupl_tx_status,dupl_tx_tipopagrec,dupl_tx_docpagrec,coco_cd_codigo,bafo_cd_codigo,dupl_tx_debcred,dupl_nr_fatura,dupl_dt_pagrec,dupl_tx_Estorno)" & _
                      " VALUES ('" & Right(Adodc1.Recordset.Fields("parcela"), 1) & "'," & FunNuloData(TDBGrid1.Columns("Vencimento"), NomeSgbd) & "," & Str(Adodc1.Recordset.Fields("Valor")) & ",'" & Adodc1.Recordset.Fields("dupl_tx_Status") & "'," & _
                      "'" & Trim(Str(Adodc1.Recordset.Fields("dupl_tx_tipopagrec"))) & "','" & FunNulo(TDBGrid1.Columns("Nº Doc. Pagto./Rec.")) & "'," & Adodc1.Recordset.Fields("coco_cd_codigo") & "," & FunNuloVal(Adodc1.Recordset.Fields("bafo_cd_codigo")) & "," & _
                      "'" & Adodc1.Recordset.Fields("dupl_tx_debcred") & "'," & Str(TDBGrid1.Columns("Fatura")) & "," & FunNuloData(TDBGrid1.Columns("Pagto./Rec."), NomeSgbd) & ", 'S')"
                Conexao.Execute Sql
             Else
                 Exit Sub
             End If
        End If
    ElseIf TDBGrid1.Columns("status").Text <> "Realizado" Then
        MsgBox "Não é possível estornar uma parcela cujo satus não seja 'Realizado'!", vbCritical, "ATENÇÃO!"
    'ElseIf TDBGrid1.Columns("Tipo Pagto./Rec.").Text <> "Cheque" Then"Dinheiro"
    ElseIf TDBGrid1.Columns("Tipo Pagto./Rec.").Text = "Dinheiro" Then
        MsgBox "Não é possível estornar uma parcela cujo Tipo de Pagto./Rec. seja 'Dinheiro'!", vbCritical, "ATENÇÃO!"
    End If
    subrecarregadadosNV Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
    
    If Not IsNull(TDBGrid1.Bookmark) Then
        If Sql <> "" Then 'ou seja, não é um cancelamento e sim geração de estorno
            TDBGrid1.Bookmark = Posicao
        ElseIf Posicao > 2 Then
            'se tiver sido cancelado o bookmark será apontado para dois registros (positivo e negativo) acima, já que estes serão excluidos da tela
            TDBGrid1.Bookmark = (Posicao - 2)
        End If
    End If
    'Adodc1.Recordset.Bookmark = Posicao

End Sub

Private Sub CmdImpCheque_Click()
    On Error GoTo TrataErro:
    Dim GuardY, GuardX As Single
    Dim TamanhoPapel As Single
    Dim Campo As String
    Dim LargPapel As Single, AltPapel As Single
    Dim ResCheque As Object
    Dim Sql As String
        
    Dim VlTotal As Double
    Dim XCodBanco As Integer 'Armazena o código do banco

    XCodBanco = DatContaCorrente.Recordset.Fields("banc_cd_codigo")
    
    If Adodc1.Recordset.Fields("da") <> "" Then
        VlTotal = CDbl(Adodc1.Recordset.Fields("Valor")) + CDbl(Adodc1.Recordset.Fields("da"))
    Else
        VlTotal = CDbl(Adodc1.Recordset.Fields("Valor"))
    End If
   
    If MsgBox("Prepare o formulário e confirme a impressão.", vbQuestion + vbYesNo, "ATENÇÃO") = vbNo Then Exit Sub
    
    Printer.ScaleMode = 7  'vbCentimeters
    
    Printer.Orientation = 1  'Portrait
    
    TamanhoPapel = Printer.PaperSize
    LargPapel = 17.5 / 567 'Convertendo Twips para Cms
    AltPapel = 7.6 / 567 'Convertendo Twips para Cms
    
    'ImprimeCheque "Cheque", Formulario
    funImprimeCheque Formulario, VlTotal, XCodBanco, FunNulo(TxtCidade.Text), FunNulo(CboNominal.Text), Format(DtpDtPagto.Value, "dd/mm/yyyy")
    
    'Insere a descricao nominal e a descricao verso na tabela VersoCheques
    If TxtVerso.Text <> "" Then
        Conexao.Execute "INSERT INTO VersoCheques(coco_cd_codigo,vech_tx_numcheque,vech_tx_descricaonominal,vech_tx_descricaoverso) " & _
        " VALUES (" & CboCCorrente.BoundText & ",'" & TxtNroCheque.Text & "','" & FunNulo(CboNominal.Text) & "','" & FunNulo(TxtVerso.Text) & "')"
        'TDBGrid1.Columns("NumDocPagto") = Format(TxtNroCheque.Text, "V0000000")
    End If
    
    'Printer.EndDoc
    Printer.PaperSize = TamanhoPapel
    
    If MsgBox("Confirma emissão da cópia do cheque?", vbQuestion + vbYesNo, "ATENÇÃO") = vbNo Then
        Exit Sub
    Else
        subImprimeCopia
    End If

    CmdRetorna_Click
    
Exit Sub

TrataErro:
    funTrataErros (ComMensagem)
End Sub

Private Sub CmdImpCopia_Click()
  Dim VlTotal As Double, vlpercent As Double
  Dim xnota As String, Sql As String
  Dim Total As String, Banco As String, nroChCons As String
  Dim XNominal As String, Data As String, ProxCheque As String
  Dim NroCheque As String
  Dim xChave As Variant
  Dim Posicao As Integer, Cont As Integer
  Dim TemCondicao As Boolean, TemCondicaoCons As Boolean, ChSimples As Boolean, ChCons As Boolean
  Dim ResDistrib As Object, ResCheques As Object
  Dim XCidade As String
  Dim VlDistrib As String, percent As String
  Dim SelecaoCons, ConjuncaoCons As String
  Dim XLA_SUBRELATORIO As ADODB.Recordset
  Dim XLO_SUBRELATORIO2 As ADODB.Recordset

  
  XNominal = ""
  XCidade = "Salvador"
  
  'Verificações
  If TxtNroCheque2.Text = "" Then
    MsgBox "O nº do cheque é obrigatório!", vbCritical, "ATENÇÃO!"
    TxtNroCheque2.SetFocus
    Exit Sub
  End If
  If CboCCorrente2.Text = "" Then
    MsgBox "O campo Conta Corrente é obrigatório!", vbCritical, "ATENÇÃO!"
    CboCCorrente2.SetFocus
    Exit Sub
  End If
  If MsgBox("Confirma emissão da cópia do cheque?", vbQuestion + vbYesNo, "ATENÇÃO") = vbNo Then Exit Sub
  
  XGT_SELECAO = ""
  XGT_CONJUNCAO = ""
  SelecaoCons = ""
  ConjuncaoCons = ""
  XNominal = ""
  XCidade = "Salvador"
  xChave = TDBGrid1.Bookmark
  TelaDuplicatas.MousePointer = vbHourglass
  Cont = 0
  Sql = "select * from ConsFINCheques where (dupl_tx_debcred='D' and coco_cd_codigo = " & _
    CboCCorrente2.BoundText & " and dupl_tx_TipoPagRec = '1' and (dupl_tx_docpagrec >= '" & _
    TxtNroCheque2.Text & "' And dupl_tx_docpagrec <= '" & TxtNroCheque3.Text & _
    "') and (dupl_tx_Estorno<>'S' or (dupl_tx_estorno is null))) ORDER BY dupl_tx_docpagrec"
  
  SubQOpenRecordset ResCheques, Sql, "Estatico"
  While Not ResCheques.EOF
    NroCheque = ResCheques!dupl_tx_DocPagRec
    ResCheques.MoveNext
    If Not ResCheques.EOF Then
      ProxCheque = ResCheques!dupl_tx_DocPagRec
    Else
      ProxCheque = ""
    End If
    If Cont = 0 Then nroChCons = ""
    If NroCheque <> ProxCheque And NroCheque <> nroChCons Then
      XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
        "(ConsFINCheques.dupl_tx_docpagrec = '" & NroCheque & "')"
      XGT_CONJUNCAO = " OR "
      ChSimples = True
    Else
      If Cont = 0 Then
        nroChCons = NroCheque
        SelecaoCons = SelecaoCons & ConjuncaoCons & _
          "(ConsFINCopiaConsolidado.dupl_tx_docpagrec = '" & NroCheque & "')"
        
        ConjuncaoCons = " OR "
        'TemCondicaoCons = True
        ChCons = True
      End If
      If Not ResCheques.EOF Then ResCheques.MoveNext
      If Not ResCheques.EOF Then
        If NroCheque = ResCheques!dupl_tx_DocPagRec Then
          Cont = Cont + 1
        Else
          Cont = 0
        End If
      End If
    End If
  Wend
  ResCheques.Close
  
  'Não existem cheques
  If Not ChSimples And Not ChCons Then
    MsgBox "Este nº de cheque não existe.", vbCritical, "ATENÇÃO!"
    TelaDuplicatas.MousePointer = vbDefault
    CmdRetornar2_Click
    Exit Sub
  End If
  
  'Existem cheques simples
  If ChSimples Then
    XGT_SELECAO = XGT_SELECAO + " and (ConsFINCheques.coco_cd_codigo = " & _
      CboCCorrente2.BoundText & ")"
    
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
    XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO

    'Imprime o relatório
    XGR_RELATORIO.FormulaFields.GetItemByName("Cidade").Text = Chr(34) + XCidade + Chr(34)
    XGR_RELATORIO.FormulaFields.GetItemByName("Nominal").Text = Chr(34) + XNominal + Chr(34)
    FrmVisRelatoriosEXT.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XLA_SUBRELATORIO, "ConsDistribCopiaCheque"
    FrmVisRelatoriosEXT.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XLO_SUBRELATORIO2, "DescAcresc"
    FrmVisRelatoriosEXT.SubVerRelatorio XGR_RELATORIO, ""
    TelaDuplicatas.MousePointer = vbDefault
  End If
  
  'Existem cheques consolidados
  If ChCons Then
    SelecaoCons = SelecaoCons + " and (ConsFINCopiaConsolidado.coco_cd_codigo = " & CboCCorrente2.BoundText & ")"
    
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
    XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
    
    'Imprime o relatório
    XGR_RELATORIO.FormulaFields.GetItemByName("Cidade").Text = Chr(34) + XCidade + Chr(34)
    FrmVisRelatorios_2.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XLO_SUBRELATORIO2, "DescAcresc"
    FrmVisRelatorios_2.SubVerRelatorio XGR_RELATORIO, ""
    TelaDuplicatas.MousePointer = vbDefault
  End If
  
  TelaDuplicatas.MousePointer = vbDefault
  CmdRetornar2_Click
End Sub

Private Sub CmdImprimir_Click()
    Call subImprimeListagemGRID(2, TDBGrid1.PrintInfo, "Listagem de Duplicatas")
End Sub

Private Sub CmdOrdem_Click()
    subDesabilitaBotoes
    subTelaValoresGlobais "P"
    TelaOrdem.Show 1
    subTelaValoresGlobais "G"
'    SQLAtivo = Adodc1.RecordSource
    subrecarregadadosNV Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
    subHabilitaBotoes
    lblLocalizar.Caption = "Localizar " & xLocalDescricao & ": "
    cboLocalizar.ListField = xLocalCampo
    cboLocalizar.Text = ""
    TDBGrid1.SetFocus
End Sub

Private Sub CmdPagamento_Click()
    Dim x As Integer
    
    If Not FunVerifica_Permissao("TelaDuplicatas", "1") Then
        Exit Sub
    End If
    
    If FunTabelaVazia(Adodc1) Then
        MsgBox "Não pode ser efetivado nenhum pagamento, pois a tabela está vazia", vbCritical, "ATENÇÃO!"
        Exit Sub
    End If
    If Not IsNull(Adodc1.Recordset.Fields("dupl_dt_pagrec")) And Adodc1.Recordset.Fields("dupl_dt_pagrec") <> "" Then
        MsgBox "O pagamento desta duplicata já foi realizado.", vbInformation, "ATENÇÃO!"
        Exit Sub
    End If
    
    'Os registros frutos de um estorno não devem atender a nenhuma solicitação
    If Adodc1.Recordset.Fields("dupl_tx_Estorno") = "S" Then
        MsgBox "Não é possível efetivar um pagamento para um estorno!", vbCritical, "ATENÇÃO!"
        Exit Sub
    End If

    Chave = Adodc1.Recordset.Fields("dupl_cd_duplicata")
    PanPagamento.Left = (TDBGrid1.Width - PanPagamento.Width) / 2
    PanPagamento.Top = (TDBGrid1.Height - PanPagamento.Height) / 2
    'If Adodc1.Recordset.Fields("Entrada") = 0 Then
    If IsNull(Adodc1.Recordset.Fields("Entrada")) Then
        PanPagamento.Caption = "Efetivar Pagamento"
        Label3.Caption = "Pagamento:"
    Else
        PanPagamento.Caption = "Efetivar Recebimento"
        Label3.Caption = "Recebimento:"
    End If
    PanPagamento.Visible = True
    PanPagamento.Enabled = True
    subDesabilitaBotoes
    TDBGrid1.Enabled = False
    For x = 0 To CboTipoPag.ListCount - 1
        If CboTipoPag.ItemData(x) = CInt(Adodc1.Recordset.Fields("dupl_tx_tipopagrec")) Then
            CboTipoPag.ListIndex = x
        End If
    Next
    
    DtpDtPagto.Value = Format$(Now, "DD/MM/YY")
    TxtNumDoc.Text = ""
    CboCCorrente.BoundText = Adodc1.Recordset.Fields("coco_cd_codigo")
    DtpDtPagto.SetFocus
End Sub

Private Sub CmdProcPagto_Click()
  Dim FiltroCCusto As String
  Dim ResNF As Object
  Dim NumFat As Integer
  Dim CodDupl As Integer
  
  TelaDuplicatas.MousePointer = vbHourglass
  
  'Verificações
  If Adodc1.Recordset.Fields("dupl_tx_debcred") = "C" Then
    MsgBox "Não existe Processo de Pagamento para um Crédito!", vbCritical, "ATENÇÃO"
    TelaDuplicatas.MousePointer = vbDefault
    Exit Sub
  ElseIf Adodc1.Recordset.Fields("dupl_tx_status") <> "C" Then
    MsgBox "O Status da Duplicata deve ser 'Compromissado'.", vbCritical, "ATENÇÃO"
    TelaDuplicatas.MousePointer = vbDefault
    Exit Sub
  End If
  
  XGT_SELECAO = ""
  XGT_CONJUNCAO = ""
  NumFat = Adodc1.Recordset.Fields("dupl_nr_fatura")
  CodDupl = Adodc1.Recordset.Fields("dupl_cd_duplicata")
  FiltroCCusto = ""
  
  'Pegar Centro de Custo.
  'Para registros de comp. de fatura será apresentado distribuido também.
  SubQOpenRecordset ResNF, "SELECT NotasFiscais.nofi_nr_fatura,Distribuicao.cere_cd_pcr, CentroResultados.cere_cd_estruturado, CentroResultados.cere_tx_descricao FROM NotasFiscais LEFT JOIN Distribuicao ON Distribuicao.nofi_cd_notafiscal = NotasFiscais.nofi_cd_notafiscal LEFT JOIN CentroResultados ON CentroResultados.cere_cd_pcr = Distribuicao.cere_cd_pcr where NotasFiscais.nofi_nr_fatura =" & NumFat, "Estatico"
  ResNF.MoveFirst
  While Not ResNF.EOF And FiltroCCusto <> "Distribuído"
    FiltroCCusto = ResNF!cere_cd_estruturado + " - " + ResNF!cere_tx_descricao
    ResNF.MoveNext
    If Not ResNF.EOF Then
      If FiltroCCusto = (ResNF!cere_cd_estruturado + " - " + ResNF!cere_tx_descricao) Then
        ResNF.MoveNext
      Else
        FiltroCCusto = "Distribuído"
      End If
    End If
  Wend
  ResNF.Close
        
  'Verifica a quantidade de parcelas
  SubQOpenRecordset ResNF, "SELECT dupl_cd_duplicata FROM Duplicatas where dupl_nr_fatura =" & NumFat, "Estatico"
  ResNF.MoveFirst
  Dim Cont As String
  Dim Parcela As String
  Cont = "0"
  While Not ResNF.EOF
    Cont = CStr(CInt(Cont) + 1)
    If ResNF!dupl_cd_Duplicata = CodDupl Then
      Parcela = Cont
    End If
    ResNF.MoveNext
  Wend
  ResNF.Close
        
  XGT_SELECAO = "(ConsFINFluxoCaixa.dupl_cd_duplicata = " & CodDupl & _
    ") AND ConsFINFluxoCaixa.dupl_tx_status = 'C' "
  
  'Abre os recordsets e verifica se eles possuem dados
  Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINFluxoCaixa WHERE " & XGT_SELECAO)
  If XGO_RSRELATORIO.EOF Then
    MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
    Me.MousePointer = vbDefault
    Exit Sub
  End If
  
  'Set XGO_RSCABECALHO = Conexao.Execute("SELECT * FROM Empresas")
  
  'Abre o Relatório
  FrmVisRelatorios.Caption = "Processo de Pagamento"
  Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\ProcPagtoUnico.rpt")
  
  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
  
  'Ativa os Relatórios
  With XGR_RELATORIO.FormulaFields
  .GetItemByName("CCusto").Text = Chr(34) + FiltroCCusto + Chr(34)
  .GetItemByName("QuantParcela").Text = Chr(34) + Cont + Chr(34)
  .GetItemByName("Parcela").Text = Chr(34) + Parcela + Chr(34)
  .GetItemByName("Empresa").Text = Chr(34) + PEmpresa + Chr(34)
  End With
  'FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
  FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
  TelaDuplicatas.MousePointer = vbDefault
  
  'Atualiza a tabela de Duplicatas
  SubQOpenRecordset ResNF, "SELECT dupl_dt_ProcPagamento FROM Duplicatas where dupl_nr_fatura =" & NumFat, "Estatico"
  ResNF.MoveFirst
  While Not ResNF.EOF
    If Not IsDate(ResNF!dupl_dt_ProcPagamento = FunNuloData(Now, NomeSgbd)) Then
      ResNF!dupl_dt_ProcPagamento = Format(Now, "DD/MM/YY")
      ResNF.MoveNext
    End If
  Wend
  ResNF.Close
End Sub

Private Sub CmdRetorna_Click()
    PanCheque.Left = 9375
    PanCheque.Enabled = False
    PanCheque.Visible = False
    
    TDBGrid1.Enabled = True
    subHabilitaBotoes
    
    'Adodc1.Refresh TestesubrecarregadadosNV
'    SQLAtivo = Adodc1.RecordSource
    subrecarregadadosNV Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
    TDBGrid1.Bookmark = xChave
End Sub

Private Sub cmdRetornar_Click()
    PanPagamento.Visible = False
    PanPagamento.Enabled = False
    subHabilitaBotoes
    TDBGrid1.Enabled = True
    TDBGrid1.SetFocus
End Sub

Private Sub CmdRetornar2_Click()
    TDBGrid1.Enabled = True
    PanCopia.Visible = False
    PanCopia.Enabled = False
    subHabilitaBotoes
    TxtNroCheque2.Text = ""
    TxtNroCheque3.Text = ""
    CboCCorrente2.Text = ""
    CmdSair.Enabled = True
End Sub

Private Sub CmdSair_Click()
    MdiPrincipal.BarraStatus.Panels(3).Text = ""
    MdiPrincipal.BarraStatus.Panels(1).Text = ""
    MdiPrincipal.MousePointer = vbDefault
    Unload Me
End Sub

Private Sub TDBGrid1_Click()
   If Not Adodc1.Recordset.EOF Then
        If Adodc1.Recordset.Fields("dupl_tx_status") <> "R" Then
             CmdEstorno.Enabled = False
             CmdPagamento.Enabled = True
             CmdCancelar.Enabled = False
         Else
             CmdPagamento.Enabled = False
             CmdCancelar.Enabled = True
         End If
         
         If Adodc1.Recordset.Fields("dupl_tx_Estorno") = "S" Then
             CmdCancelar.Enabled = False
             CmdPagamento.Enabled = False
         End If
         
         'If TDBGrid1.Columns("Tipo Pagto./Rec.").Text <> "Cheque" Then
         If TDBGrid1.Columns("Tipo Pagto./Rec.").Text = "Dinheiro" Then
             CmdEstorno.Enabled = False
         End If
                
         If Adodc1.Recordset.Fields("dupl_tx_debcred") = "C" Or (Adodc1.Recordset.Fields("dupl_tx_debcred") = "D" And Adodc1.Recordset.Fields("dupl_tx_status") <> "C") Then
             CmdProcPagto.Enabled = False
         ElseIf (Adodc1.Recordset.Fields("dupl_tx_debcred") = "D" And Adodc1.Recordset.Fields("dupl_tx_status") = "C") Then
            CmdProcPagto.Enabled = True
         End If
         
         If TDBGrid1.Columns("Estoque").Text = "Pendente" Then
             CmdPagamento.Enabled = False
             CmdProcPagto.Enabled = False
         End If
    End If

End Sub

Private Sub TDBGrid1_FetchRowStyle(ByVal Split As Integer, Bookmark As Variant, ByVal RowStyle As TrueOleDBGrid70.StyleDisp)
    If TDBGrid1.Columns("A Pagar").CellText(Bookmark) <> "" Then
        RowStyle.ForeColor = &HFF&
    ElseIf TDBGrid1.Columns("A Receber").CellText(Bookmark) <> "" Then
        RowStyle.ForeColor = &H0&
    End If
End Sub

Private Sub TDBGrid1_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    cboLocalizar.Text = ""
    If Button = 2 Then  'Verifica se o botão da direita foi pressionado
        Set Formulario = TelaDuplicatas
        subTelaValoresGlobais "P"
        FunExecutaFiltro Adodc1, Formulario, x
        subTelaValoresGlobais "G"
        Filtro = True
    End If
    
    subHabilitaBotoes
    
    If Filtro = True Then
'        SQLAtivo = Adodc1.RecordSource
        subrecarregadadosNV Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
        Filtro = False 'Para o refresh
    End If
        
    If FunTabelaVazia(Adodc1) = True Then
        CmdAlterar.Enabled = False
        CmdPagamento.Enabled = False
        CmdDescAcresc.Enabled = False
        CmdCancelar.Enabled = False 'Desabilita o botão Cancelar
        CmdImprimir.Enabled = False
        CmdOrdem.Enabled = False
    End If
End Sub

Private Sub Form_Activate()
     Set Formulario = TelaDuplicatas
     If Not PrimeiraVez Then
          subTelaValoresGlobais "P"
     Else
          Adodc1.Recordset.Find "dupl_dt_vencimento >=" & Format$(Now, "DD/MM/YY")
          If Adodc1.Recordset.EOF And Not FunTabelaVazia(Adodc1) Then
             Adodc1.Recordset.MoveLast
          End If
     End If
     
     PrimeiraVez = False
     
     subHabilitaBotoes
    
    If XGB_PQUALIEST = True Then
        TDBGrid1.Columns("Estoque").Visible = True
    End If

    MdiPrincipal.BarraStatus.Panels(3).Text = CStr(Adodc1.Recordset.RecordCount) + "/" + CStr(Adodc1.Recordset.RecordCount)
End Sub

Private Sub Form_Load()
    Set Formulario = TelaDuplicatas
    Call subAjustaTelaLoc
    subManutencaoJanelasAtivas "I", "TelaDuplicatas"
'    SQLAtivo = "SELECT * FROM ConsFINDuplicatas ORDER BY dupl_dt_vencimento,dupl_tx_status"
    subCarregaDadosNV Adodc1, "ConsFINDuplicatas", "dupl_dt_vencimento", "", "SELECT * FROM ConsFINDuplicatas where empr_cd_empresa =" & PCodEmpresa
'    SQLAtivo = Adodc1.RecordSource
    filtra_especial = True
    Filtro = False
    subHabilitaBotoes
    
    subConectarControleDadosNV DatContaCorrente, "SELECT * FROM ConsGENCCcombo where empr_cd_empresa=" & PCodEmpresa & " ORDER BY coco_tx_Descricao", Estatico
    subConectarControleDadosNV Datnominal, "SELECT banc_tx_descricao FROM Bancos ", Estatico
    
    subTelaValoresGlobais "G"
    PrimeiraVez = True
    If FunTabelaVazia(Adodc1) Then
       CmdAlterar.Enabled = False
       CmdCancelar.Enabled = False
       CmdPagamento.Enabled = False
       CmdDescAcresc.Enabled = False
       CmdImprimir.Enabled = False
       CmdOrdem.Enabled = False
       CmdEstorno.Enabled = False
    Else
        If Adodc1.Recordset.EOF Then
            Adodc1.Recordset.MoveLast
        End If
    End If
    
End Sub

Private Sub Form_Unload(Cancel As Integer)
    subManutencaoJanelasAtivas "R", "TelaDuplicatas"
End Sub

Private Sub TDBGrid1_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
   If Not Adodc1.Recordset.EOF Then
        If Adodc1.Recordset.Fields("dupl_tx_status") <> "R" Then
             CmdEstorno.Enabled = False
             CmdPagamento.Enabled = True
             CmdCancelar.Enabled = False
         Else
             CmdPagamento.Enabled = False
             CmdCancelar.Enabled = True
         End If
         
         If Adodc1.Recordset.Fields("dupl_tx_Estorno") = "S" Then
             CmdCancelar.Enabled = False
             CmdPagamento.Enabled = False
         End If
         
         'If TDBGrid1.Columns("Tipo Pagto./Rec.").Text <> "Cheque" Then
         If TDBGrid1.Columns("Tipo Pagto./Rec.").Text = "Dinheiro" Then
             CmdEstorno.Enabled = False
         End If
         
         If Adodc1.Recordset.Fields("dupl_tx_debcred") = "C" Or (Adodc1.Recordset.Fields("dupl_tx_debcred") = "D" And Adodc1.Recordset.Fields("dupl_tx_status") <> "C") Then
             CmdProcPagto.Enabled = False
         ElseIf (Adodc1.Recordset.Fields("dupl_tx_debcred") = "D" And Adodc1.Recordset.Fields("dupl_tx_status") = "C") Then
            CmdProcPagto.Enabled = True
         End If
         
         If TDBGrid1.Columns("Estoque").Text = "Pendente" Then
             CmdPagamento.Enabled = False
             CmdProcPagto.Enabled = False
         End If
    End If
End Sub

Private Sub TxtNroCheque_LostFocus()
    TxtNroCheque.Text = Format(TxtNroCheque, "0000000")
End Sub

Private Sub TxtNroCheque2_LostFocus()
    TxtNroCheque2.Text = Format(TxtNroCheque2, "0000000")
    TxtNroCheque3.Text = TxtNroCheque2.Text
End Sub

Private Sub TxtNroCheque3_LostFocus()
    TxtNroCheque3.Text = Format(TxtNroCheque3, "0000000")
End Sub

Private Sub TxtNumDoc_LostFocus()
    If CboTipoPag.ListIndex = 0 Then
        TxtNumDoc.Text = Format(TxtNumDoc, "0000000")
    End If
End Sub



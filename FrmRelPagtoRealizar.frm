VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelPagtoRealizar 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Relatório de Pagamentos a Realizar"
   ClientHeight    =   6105
   ClientLeft      =   1815
   ClientTop       =   2895
   ClientWidth     =   8685
   Icon            =   "FrmRelPagtoRealizar.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6105
   ScaleWidth      =   8685
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame fraEmpresa 
      Caption         =   "Empresas"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1880
      Left            =   60
      TabIndex        =   31
      Top             =   960
      Width           =   8550
      Begin VB.ListBox lsbEmpresas 
         Height          =   1185
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   33
         Top             =   550
         Width           =   8325
      End
      Begin VB.CheckBox ChkSelecionarEmpresas 
         Caption         =   "Selecionar todas"
         Height          =   255
         Left            =   160
         TabIndex        =   32
         Top             =   240
         Width           =   2415
      End
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   7560
      TabIndex        =   11
      Top             =   5640
      Width           =   1035
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "Imprimir..."
      Height          =   375
      Left            =   6420
      TabIndex        =   10
      Top             =   5640
      Width           =   1035
   End
   Begin VB.Frame FraEmissao 
      Caption         =   "Período (Emissão)"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   765
      Left            =   60
      TabIndex        =   23
      Top             =   60
      Visible         =   0   'False
      Width           =   4230
      Begin MSComCtl2.DTPicker dtpFimEmissao 
         Height          =   315
         Left            =   2580
         TabIndex        =   1
         Top             =   300
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         DateIsNull      =   -1  'True
         Format          =   83623937
         CurrentDate     =   37459
      End
      Begin MSComCtl2.DTPicker dtpIniEmissao 
         Height          =   315
         Left            =   600
         TabIndex        =   0
         Top             =   300
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         DateIsNull      =   -1  'True
         Format          =   83623937
         CurrentDate     =   37459
      End
      Begin VB.Label LblFimEmissao 
         Alignment       =   1  'Right Justify
         Caption         =   "Fim:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   2160
         TabIndex        =   25
         Top             =   330
         Width           =   375
      End
      Begin VB.Label LblIniEmissao 
         Alignment       =   1  'Right Justify
         Caption         =   "Início:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   60
         TabIndex        =   24
         Top             =   360
         Width           =   510
      End
   End
   Begin VB.Frame FraEscopo 
      Caption         =   "Escopo"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2550
      Left            =   60
      TabIndex        =   17
      Top             =   2985
      Width           =   8550
      Begin MSAdodcLib.Adodc DatBanco 
         Height          =   330
         Left            =   3060
         Top             =   900
         Visible         =   0   'False
         Width           =   2325
         _ExtentX        =   4101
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
         Caption         =   "DatBanco"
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
      Begin MSAdodcLib.Adodc DatConta 
         Height          =   330
         Left            =   3060
         Top             =   2040
         Visible         =   0   'False
         Width           =   2355
         _ExtentX        =   4154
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
      Begin MSAdodcLib.Adodc DatPcr 
         Height          =   330
         Left            =   3060
         Top             =   1650
         Visible         =   0   'False
         Width           =   2355
         _ExtentX        =   4154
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
         Caption         =   "DatPcr"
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
      Begin Threed.SSFrame FraStatus 
         Height          =   615
         Left            =   1650
         TabIndex        =   18
         Top             =   195
         Width           =   5370
         _Version        =   65536
         _ExtentX        =   9472
         _ExtentY        =   1085
         _StockProps     =   14
         Caption         =   "Status"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin VB.CheckBox ChkPrevisto 
            Caption         =   "Previsto"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   225
            Left            =   645
            TabIndex        =   30
            Top             =   270
            Value           =   1  'Checked
            Width           =   885
         End
         Begin VB.CheckBox ChkCompromissado 
            Caption         =   "Compromissado"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   1957
            TabIndex        =   29
            Top             =   285
            Value           =   1  'Checked
            Width           =   1425
         End
         Begin VB.CheckBox ChkRealizado 
            Caption         =   "Realizado"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   3810
            TabIndex        =   28
            Top             =   285
            Value           =   1  'Checked
            Width           =   990
         End
      End
      Begin MSAdodcLib.Adodc DatFornecedor 
         Height          =   330
         Left            =   3060
         Top             =   1290
         Visible         =   0   'False
         Width           =   2355
         _ExtentX        =   4154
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
         Caption         =   "DatFornecedor"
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
      Begin MSDataListLib.DataCombo CboFornecedor 
         Bindings        =   "FrmRelPagtoRealizar.frx":2AFA
         Height          =   315
         Left            =   1320
         TabIndex        =   5
         Top             =   1260
         Width           =   6690
         _ExtentX        =   11800
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "focl_tx_fantasia"
         BoundColumn     =   "focl_cd_forncli"
         Text            =   ""
      End
      Begin Threed.SSCommand CmdLimparBcInicio 
         Height          =   315
         Left            =   8040
         TabIndex        =   12
         Top             =   900
         Width           =   315
         _Version        =   65536
         _ExtentX        =   556
         _ExtentY        =   556
         _StockProps     =   78
         MouseIcon       =   "FrmRelPagtoRealizar.frx":2B16
         Picture         =   "FrmRelPagtoRealizar.frx":2F68
      End
      Begin Threed.SSCommand CmdLimparForn 
         Height          =   315
         Left            =   8040
         TabIndex        =   13
         Top             =   1260
         Width           =   315
         _Version        =   65536
         _ExtentX        =   556
         _ExtentY        =   556
         _StockProps     =   78
         MouseIcon       =   "FrmRelPagtoRealizar.frx":307A
         Picture         =   "FrmRelPagtoRealizar.frx":3096
      End
      Begin MSMask.MaskEdBox MskPcr 
         Height          =   330
         Left            =   1320
         TabIndex        =   6
         Top             =   1635
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   582
         _Version        =   393216
         MaxLength       =   20
         PromptChar      =   " "
      End
      Begin MSDataListLib.DataCombo CboPcr 
         Bindings        =   "FrmRelPagtoRealizar.frx":31A8
         Height          =   330
         Left            =   2205
         TabIndex        =   7
         Top             =   1635
         Width           =   5805
         _ExtentX        =   10239
         _ExtentY        =   582
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "desccombo"
         BoundColumn     =   "cere_cd_estruturado"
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
      Begin MSMask.MaskEdBox MskConta 
         Height          =   330
         Left            =   1320
         TabIndex        =   8
         Top             =   2030
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   582
         _Version        =   393216
         MaxLength       =   20
         PromptChar      =   " "
      End
      Begin MSDataListLib.DataCombo CboConta 
         Bindings        =   "FrmRelPagtoRealizar.frx":31BD
         Height          =   330
         Left            =   2205
         TabIndex        =   9
         Top             =   2025
         Width           =   5805
         _ExtentX        =   10239
         _ExtentY        =   582
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "desccombo"
         BoundColumn     =   "plco_cd_codreduzido"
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
      Begin MSDataListLib.DataCombo CboCCorrente 
         Bindings        =   "FrmRelPagtoRealizar.frx":31D4
         Height          =   315
         Left            =   1320
         TabIndex        =   4
         Top             =   900
         Width           =   6690
         _ExtentX        =   11800
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         ListField       =   "desccombo"
         BoundColumn     =   "coco_cd_codigo"
         Text            =   ""
      End
      Begin Threed.SSCommand cmdLimpaPcr 
         Height          =   315
         Left            =   8040
         TabIndex        =   14
         Top             =   1635
         Width           =   315
         _Version        =   65536
         _ExtentX        =   556
         _ExtentY        =   556
         _StockProps     =   78
         MouseIcon       =   "FrmRelPagtoRealizar.frx":31EB
         Picture         =   "FrmRelPagtoRealizar.frx":3207
      End
      Begin Threed.SSCommand cmdLimpaConta 
         Height          =   315
         Left            =   8040
         TabIndex        =   15
         Top             =   2025
         Width           =   315
         _Version        =   65536
         _ExtentX        =   556
         _ExtentY        =   556
         _StockProps     =   78
         MouseIcon       =   "FrmRelPagtoRealizar.frx":3319
         Picture         =   "FrmRelPagtoRealizar.frx":3335
      End
      Begin VB.Label LblConta 
         Alignment       =   1  'Right Justify
         Caption         =   "Conta Contábil:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   60
         TabIndex        =   27
         Top             =   2160
         Width           =   1200
      End
      Begin VB.Label LblPcr 
         Alignment       =   1  'Right Justify
         Caption         =   "Centro Custo:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   60
         TabIndex        =   26
         Top             =   1740
         Width           =   1200
      End
      Begin VB.Label LblNomeFantasia 
         Alignment       =   1  'Right Justify
         Caption         =   "Fornecedor:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   60
         TabIndex        =   22
         Top             =   1320
         Width           =   1200
      End
      Begin VB.Label LblBanco 
         Alignment       =   1  'Right Justify
         Caption         =   "Banco:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   60
         TabIndex        =   21
         Top             =   960
         Width           =   1200
      End
   End
   Begin VB.Frame FraPeriodo 
      Caption         =   "Período (Pagamento)"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   765
      Left            =   1560
      TabIndex        =   16
      Top             =   60
      Width           =   5490
      Begin MSComCtl2.DTPicker dtpInicio 
         Height          =   315
         Left            =   1080
         TabIndex        =   2
         Top             =   300
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         DateIsNull      =   -1  'True
         Format          =   83623937
         CurrentDate     =   37459
      End
      Begin MSComCtl2.DTPicker dtpFim 
         Height          =   315
         Left            =   3480
         TabIndex        =   3
         Top             =   300
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         DateIsNull      =   -1  'True
         Format          =   83623937
         CurrentDate     =   37459
      End
      Begin VB.Label LblInicio 
         Alignment       =   1  'Right Justify
         Caption         =   "Início:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   540
         TabIndex        =   20
         Top             =   345
         Width           =   495
      End
      Begin VB.Label LblFim 
         Alignment       =   1  'Right Justify
         Caption         =   "Fim:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   2940
         TabIndex        =   19
         Top             =   345
         Width           =   495
      End
   End
End
Attribute VB_Name = "FrmRelPagtoRealizar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim XLT_FILTROEMPRESA As String

Private Sub CboConta_Change()
  If CboConta.Text <> "" Then
    DatConta.Recordset.bookmark = CboConta.SelectedItem
    If DatConta.Recordset.Fields("plco_tx_tipo") <> "A" Then
      MsgBox "Este item do Plano de Contas não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
      CboConta.BoundText = MskConta.Text
      CboConta.SetFocus
      Exit Sub
    End If
    MskConta.Text = CboConta.BoundText
  End If
End Sub

Private Sub CboPcr_Change()
  If CboPcr.Text <> "" Then
    DatPcr.Recordset.bookmark = CboPcr.SelectedItem
    If DatPcr.Recordset.Fields("cere_tx_tipo") <> "A" Then
        MsgBox "Este item do Centro de Custo não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
        CboPcr.BoundText = MskPcr.Text
        CboPcr.SetFocus
        Exit Sub
    End If
    MskPcr.Text = CboPcr.BoundText
  End If
End Sub

Private Sub CmdCancelar_Click()
    Unload Me
End Sub

Private Sub CmdImprimir_Click()
    Dim FiltroStatus As String          'Filtro do Status que será apresentado no Relatório
    Dim FiltroPeriodo As String         'Filtro do Período que será apresentado no Relatório
    Dim FiltroBanco As String           'Filtro do Banco que será apresentado no Relatório
    Dim FiltroFornCli As String         'Filtro do Fonrcliente que será apresentado no Relatório
    Dim FiltroEmissao As String         'Filtro da Dt Emissão que será apresentado no Relatório
    Dim FiltroContaContabil As String   'Filtro da C.Contábil que será apresentado no Relatório
    Dim FiltroCentroCusto As String     'Filtro do C.Custo que será apresentado no Relatório
    Dim XStatus As String               'Status Escolhido
    Dim XStatus2 As String              'Status Escolhido
    Dim XLT_TITULO As String            'Título enviado para o relatório
    Dim XLT_EMPRESASSELECIONADAS As String

    FrmRelPagtoRealizar.MousePointer = vbHourglass
    
    'Pagamento ou Recebimento
    If XFormulario = "RelPagtoAnalitico" Or XFormulario = "RelPagtoSintetico" Then
        XGT_SELECAO = "(ConsFINRelFinanceiros.dupl_tx_debcred = 'D')"
    Else
        XGT_SELECAO = "(ConsFINRelFinanceiros.dupl_tx_debcred = 'C')"
    End If
    XGT_CONJUNCAO = " AND "
    
    'Período
    If (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
            "((ConsFINRelFinanceiros.dupl_dt_vencimento >= '" & Format(dtpInicio.Value, "mm/dd/yyyy") & _
            "' AND ConsFINRelFinanceiros.dupl_dt_vencimento <= '" & Format(dtpFim.Value, "mm/dd/yyyy") & _
            "' AND ConsFINRelFinanceiros.dupl_tx_status <> 'R')" & _
            " OR (ConsFINRelFinanceiros.dupl_dt_pagrec >= '" & Format(dtpInicio.Value, "mm/dd/yyyy") & _
            "' AND ConsFINRelFinanceiros.dupl_dt_pagrec <= '" & Format(dtpFim.Value, "mm/dd/yyyy") & _
            "' AND ConsFINRelFinanceiros.dupl_tx_status = 'R'))"
        XGT_CONJUNCAO = " AND "
        FiltroPeriodo = "Período: " & Format$(dtpInicio.Value, "dd/mm/yy") & " a " & Format$(dtpFim.Value, "dd/mm/yy")
    ElseIf (Not IsNull(dtpInicio.Value) And IsNull(dtpFim.Value)) Then
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
            "((ConsFINRelFinanceiros.dupl_dt_vencimento >= '" & Format(dtpInicio.Value, "mm/dd/yyyy") & _
            "' AND ConsFINRelFinanceiros.dupl_tx_status <> 'R')" & _
            " OR (ConsFINRelFinanceiros.dupl_dt_pagrec >= '" & Format(dtpInicio.Value, "mm/dd/yyyy") & _
            "' AND ConsFINRelFinanceiros.dupl_tx_status = 'R'))"
        XGT_CONJUNCAO = " AND "
        FiltroPeriodo = "Período: A partir de " & Format$(dtpInicio.Value, "dd/mm/yy")
    ElseIf (IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
            "((ConsFINRelFinanceiros.dupl_dt_vencimento <= '" & Format(dtpFim.Value, "mm/dd/yyyy") & _
            "' AND ConsFINRelFinanceiros.dupl_tx_status <> 'R')" & _
            " OR (ConsFINRelFinanceiros.dupl_dt_pagrec <= '" & Format(dtpFim.Value, "mm/dd/yyyy") & _
            "' AND ConsFINRelFinanceiros.dupl_tx_status = 'R'))"
        XGT_CONJUNCAO = " AND "
        FiltroPeriodo = "Período: Até " & Format$(dtpFim.Value, "dd/mm/yy")
    Else
        FiltroPeriodo = "Período: Geral"
    End If
            
    'Emissao (Apenas para os relatórios de Contas a Receber)
    If XFormulario = "RelRecebAnalitico" Or XFormulario = "RelRecebSintetico" Then
        If (Not IsNull(dtpIniEmissao.Value)) And (Not IsNull(dtpFimEmissao.Value)) Then
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
                "(ConsFINRelFinanceiros.nofi_dt_emissao >= '" & Format(dtpIniEmissao.Value, "mm/dd/yyyy") & _
                "' AND ConsFINRelFinanceiros.nofi_dt_emissao <= '" & Format(dtpFimEmissao.Value, "mm/dd/yyyy") & "')"
            XGT_CONJUNCAO = " AND "
            FiltroEmissao = "Emissão: " & Format$(dtpIniEmissao.Value, "dd/mm/yy") & " a " & _
            Format$(dtpFimEmissao.Value, "dd/mm/yy")
        ElseIf (Not IsNull(dtpIniEmissao.Value)) And (IsNull(dtpFimEmissao.Value)) Then
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
                "(ConsFINRelFinanceiros.nofi_dt_emissao >= '" & Format(dtpIniEmissao.Value, "mm/dd/yyyy") & "')"
                XGT_CONJUNCAO = " AND "
                FiltroEmissao = "Emissão: A partir de " & Format$(dtpIniEmissao.Value, "dd/mm/yy")
        ElseIf (IsNull(dtpIniEmissao.Value)) And (Not IsNull(dtpFimEmissao.Value)) Then
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
                "(ConsFINRelFinanceiros.nofi_dt_emissao <= '" & Format(dtpFimEmissao.Value, "mm/dd/yyyy") & "')"
            XGT_CONJUNCAO = " AND "
            FiltroEmissao = "Emissão: Até " & Format$(dtpFimEmissao.Value, "dd/mm/yy")
        Else
            FiltroEmissao = "Emissão: Geral"
        End If
    End If
                    
    'Status
    If ChkPrevisto.Value = ChkCompromissado.Value And ChkPrevisto.Value = ChkRealizado.Value Then
        FiltroStatus = "Status: Geral"
        XStatus = "T" 'Todos
    Else
        If ChkPrevisto.Value = 1 Then
            If ChkCompromissado.Value = 1 Then  'Previsto e Compromissado
                XStatus = "P"
                XStatus2 = "C"
                FiltroStatus = "Status: Previsto e Compromissado"
                XLT_TITULO = "a Realizar"
            ElseIf ChkRealizado.Value = 1 Then  'Previsto e Realizado
                XStatus = "P"
                XStatus2 = "R"
                FiltroStatus = "Status: Previsto e Realizado"
                XLT_TITULO = "Previsto e Realizado"
            Else
                XStatus = "P" 'Previsto
                FiltroStatus = "Status: Previsto"
                XLT_TITULO = "a Realizar"
            End If
        ElseIf ChkCompromissado.Value = 1 Then
            If ChkRealizado.Value = 1 Then   'Compromissado e Realizado
                XStatus = "C"
                XStatus2 = "R"
                FiltroStatus = "Status: Compromissado e Realizado"
                XLT_TITULO = "Compromissado e Realizado"
            Else
                XStatus = "C" 'Compromissado
                FiltroStatus = "Status: Compromissado"
                XLT_TITULO = "a Realizar"
            End If
        ElseIf ChkRealizado.Value = 1 Then
            XStatus = "R" 'Realizado
            FiltroStatus = "Status: Realizado"
            XLT_TITULO = "Realizados"
        End If
        If XStatus2 <> "" Then 'Foi escolhido dois status
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "(ConsFINRelFinanceiros.dupl_tx_status = '" & XStatus & _
                "' OR ConsFINRelFinanceiros.dupl_tx_status = '" & XStatus2 & "')"
        Else
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFINRelFinanceiros.dupl_tx_status = '" & XStatus & "'"
        End If
    End If
            
    'Fornecedor
    If Trim$(CboFornecedor.Text) <> "" Then
        XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + "ConsFINRelFinanceiros.focl_tx_fantasia = '" & CboFornecedor.Text & "'"
        If DatFornecedor.Recordset.Fields("focl_tx_classe") = "F" Then
            FiltroFornCli = "Fornecedor: " & Trim$(CboFornecedor.Text)
        Else
            FiltroFornCli = "Cliente: " & Trim$(CboFornecedor.Text)
        End If
    Else
        If DatFornecedor.Recordset.Fields("focl_tx_classe") = "F" Then
            FiltroFornCli = "Fornecedor: Geral"
        Else
            FiltroFornCli = "Cliente: Geral"
        End If
    End If
            
    'Banco
    If Trim$(CboCCorrente.Text) <> "" Then
        DatBanco.Recordset.bookmark = CboCCorrente.SelectedItem
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
            "ConsFINRelFinanceiros.coco_cd_codigo = " + CStr(CboCCorrente.BoundText)
        FiltroBanco = "Banco Início: " & Trim$(DatBanco.Recordset.Fields("banc_tx_descricao")) & _
            " Agência: " & Trim$(DatBanco.Recordset.Fields("coco_nm_agencia")) & " Conta: " _
            & Trim$(DatBanco.Recordset.Fields("coco_tx_conta")) & ""
    Else
        FiltroBanco = "Banco, Agência e Conta: Geral"
    End If
    
    'Centro de Custo
    If Trim$(CboPcr.Text) <> "" Then
        DatPcr.Recordset.bookmark = CboPcr.SelectedItem
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
            "ConsFINRelFinanceiros.cere_cd_pcr = '" & DatPcr.Recordset.Fields("cere_cd_pcr") & "'"
        FiltroCentroCusto = "Centro de Custo: " + DatPcr.Recordset.Fields("cere_cd_estruturado") + _
            " - " + DatPcr.Recordset.Fields("cere_tx_descricao")
    Else
        FiltroCentroCusto = "Centro de Custo: Geral"
    End If
    
    'Conta Contábil
    If Trim$(CboConta.Text) <> "" Then
        DatConta.Recordset.bookmark = CboConta.SelectedItem
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
            "ConsFINRelFinanceiros.plco_cd_conta = '" & DatConta.Recordset.Fields("plco_cd_conta") & "'"
        FiltroContaContabil = "Conta Contábil: " + DatConta.Recordset.Fields("plco_tx_desccontabil").Value
    Else
        FiltroContaContabil = "Conta Contábil: Geral"
    End If
    
    'Filtra a empresa Ativa
    '----------Alteração: 24/08/2016 - Filipe Roger----------
    XLT_EMPRESASSELECIONADAS = BuscaEmpresasSelecionadas
    XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + "ConsFINRelFinanceiros.empr_cd_empresa IN (" & XLT_EMPRESASSELECIONADAS & ")"
    '--------------------------------------------------------
    
    'Abre os recordsets e verifica se eles possuem dados
    Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelFinanceiros WHERE " & XGT_SELECAO)
    If XGO_RSRELATORIO.EOF Then
        MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
        FrmRelPagtoRealizar.MousePointer = vbDefault
        Exit Sub
    End If
    Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
    
    'Carrega os relatórios
    If XFormulario = "RelPagtoAnalitico" Then
        FrmVisRelatorios.Caption = "Relação de Pagamentos - Analítico"
        If XGB_PQUALIEST Then
            Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelPagtoRealizarCEstoque.rpt")
        Else
            Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelPagtoRealizar.rpt")
        End If
    ElseIf XFormulario = "RelPagtoSintetico" Then
        FrmVisRelatorios.Caption = "Relação de Pagamentos - Sintético"
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelPagtoRealizarSintetico.rpt")
    ElseIf XFormulario = "RelRecebAnalitico" Then
        FrmVisRelatorios.Caption = "Relação de Recebimentos - Analítico"
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelRecebRealizar.rpt")
    ElseIf XFormulario = "RelRecebSintetico" Then
        FrmVisRelatorios.Caption = "Relação de Recebimentos - Sintético"
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelRecebRealizarSintetico.rpt")
    End If
    
    'Passa o recordset para o relatório
    XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
    
    'Ativa os Relatórios
    With XGR_RELATORIO.FormulaFields
        .GetItemByName("Periodo").Text = Chr(34) & FiltroPeriodo & Chr(34)
        '----------Alteração: 24/08/2016 - Filipe Roger----------
'        .GetItemByName("FiltroEmpresa").Text = Chr(34) & "Empresas: " & XLT_FILTROEMPRESA & Chr(34)
        '--------------------------------------------------------
        .GetItemByName("Banco").Text = Chr(34) & FiltroBanco & Chr(34)
        .GetItemByName("Fornecedor").Text = Chr(34) & FiltroFornCli & Chr(34)
        .GetItemByName("CodEmpresa").Text = PCodEmpresa
        .GetItemByName("FiltroCentroCusto").Text = Chr(34) + FiltroCentroCusto + Chr(34)
        .GetItemByName("FiltroContaContabil").Text = Chr(34) & FiltroContaContabil & Chr(34)
        .GetItemByName("Titulo").Text = Chr(34) & XLT_TITULO & Chr(34)
        If FraStatus.Visible = True Then
            .GetItemByName("Status").Text = Chr(34) & FiltroStatus & Chr(34)
        End If
        If XFormulario = "RelRecebRealizarAnalitico" Or XFormulario = "RelRecebRealizarSintetico" Or _
            XFormulario = "RelRecebRealizadosSintetico" Or XFormulario = "RelRecebRealizadosAnalitico" Then
            .GetItemByName("Emissao").Text = Chr(34) & FiltroEmissao & Chr(34)
        End If
    End With
    FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
    FrmRelPagtoRealizar.MousePointer = vbDefault
End Sub

Private Sub CmdLimpaConta_Click()
  CboConta.BoundText = 0
  CboConta.Text = ""
  MskConta = ""
End Sub

Private Sub cmdLimpaPcr_Click()
  CboPcr.BoundText = 0
  CboPcr.Text = ""
  MskPcr.Text = ""
End Sub

Private Sub CmdLimparBcInicio_Click()
    CboCCorrente.BoundText = 0
    CboCCorrente.Text = ""
End Sub

Private Sub CmdLimparForn_Click()
    CboFornecedor.BoundText = 0
    CboFornecedor.Text = ""
End Sub

Private Sub Form_Load()
  Dim Diferencial As Integer

  subManutencaoJanelasAtivas "I", "FrmRelPagtoRealizar"
  'subConectarControleDadosNV DatBanco, "SELECT * FROM ConsGENCCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY coco_tx_Descricao", Estatico
  'subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and cere_tx_tipo = 'A' ORDER BY cere_cd_estruturado", Estatico
  'subConectarControleDadosNV DatConta, "SELECT * FROM ConsGENPCcombo where empr_cd_empresa = " & PCodEmpresa & " and plco_tx_tipo = 'A' ORDER BY plco_tx_desccontabil", Estatico
  
  '----------Alteração: 24/08/2016 - Filipe Roger----------
  CarregaListaEmpresas
  CarregaFiltros (PCodEmpresa)
  '--------------------------------------------------------
  
  Set Formulario = FrmRelPagtoRealizar
  Diferencial = 0
  
  'Pagamentos
  If XFormulario = "RelPagtoAnalitico" Then
    FrmRelPagtoRealizar.Caption = "Relação de Pagamentos - Analítico"
    subConectarControleDadosNV DatFornecedor, "SELECT * FROM FornClientes WHERE focl_tx_classe = 'F' ORDER BY focl_tx_fantasia ", Estatico
    FraPeriodo.Caption = "Período (Vencimento/Pagamento)"
  ElseIf XFormulario = "RelPagtoSintetico" Then
    FrmRelPagtoRealizar.Caption = "Relação de Pagamentos - Sintético"
    subConectarControleDadosNV DatFornecedor, "SELECT * FROM FornClientes WHERE focl_tx_classe = 'F' ORDER BY focl_tx_fantasia ", Estatico
    FraPeriodo.Caption = "Período (Vencimento/Pagamento)"
  'Recebimentos
  ElseIf XFormulario = "RelRecebAnalitico" Then
    subConectarControleDadosNV DatFornecedor, "SELECT * FROM FornClientes WHERE focl_tx_classe = 'C' ORDER BY focl_tx_fantasia ", Estatico
    FrmRelPagtoRealizar.Caption = "Relação de Recebimentos - Analítico"
    FraPeriodo.Caption = "Período (Vencimento/Recebimento)"
    LblNomeFantasia.Caption = "Cliente: "
    FraEmissao.Visible = True
    FraPeriodo.Left = FraEmissao.Left + FraEmissao.Width + 90
    FraPeriodo.Width = FraEmissao.Width
    LblInicio.Left = LblIniEmissao.Left
    LblFim.Left = LblFimEmissao.Left
    dtpInicio.Left = dtpIniEmissao.Left
    dtpFim.Left = dtpFimEmissao.Left
  ElseIf XFormulario = "RelRecebSintetico" Then
    subConectarControleDadosNV DatFornecedor, "SELECT * FROM FornClientes WHERE focl_tx_classe = 'C' ORDER BY focl_tx_fantasia ", Estatico
    FrmRelPagtoRealizar.Caption = "Relação de Recebimentos - Sintético"
    FraPeriodo.Caption = "Período (Vencimento/Recebimento)"
    LblNomeFantasia.Caption = "Cliente: "
    FraEmissao.Visible = True
    FraPeriodo.Left = FraEmissao.Left + FraEmissao.Width + 90
    FraPeriodo.Width = FraEmissao.Width
    LblInicio.Left = LblIniEmissao.Left
    LblFim.Left = LblFimEmissao.Left
    dtpInicio.Left = dtpIniEmissao.Left
    dtpFim.Left = dtpFimEmissao.Left
  End If
  
  LblBanco.Top = LblBanco.Top - Diferencial
  CboCCorrente.Top = CboCCorrente.Top - Diferencial
  CmdLimparBcInicio.Top = CmdLimparBcInicio.Top - Diferencial
  LblNomeFantasia.Top = LblNomeFantasia.Top - Diferencial
  CboFornecedor.Top = CboFornecedor.Top - Diferencial
  CmdLimparForn.Top = CmdLimparForn.Top - Diferencial
  LblPcr.Top = LblPcr.Top - Diferencial
  MskPcr.Top = MskPcr.Top - Diferencial
  CboPcr.Top = CboPcr.Top - Diferencial
  cmdLimpaPcr.Top = cmdLimpaPcr.Top - Diferencial
  CmdImprimir.Top = CmdImprimir.Top - Diferencial
  CmdCancelar.Top = CmdCancelar.Top - Diferencial
  LblConta.Top = LblConta.Top - Diferencial
  MskConta.Top = MskConta.Top - Diferencial
  CboConta.Top = CboConta.Top - Diferencial
  cmdLimpaConta.Top = cmdLimpaConta.Top - Diferencial
  FraEscopo.Height = FraEscopo.Height - Diferencial
  FrmRelPagtoRealizar.Height = FrmRelPagtoRealizar.Height - Diferencial
  
  
End Sub

Private Sub MskConta_GotFocus()
'  Call SelecionaMSK(Mskconta)
End Sub

Private Sub MskConta_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then MskConta_LostFocus
End Sub

Private Sub MskConta_LostFocus()
  If MskConta.Text <> "" Then
    CboConta.BoundText = MskConta.Text
    If CboConta.Text = "" Then
      MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
      MskConta.SetFocus
    End If
  End If
End Sub

Private Sub MskPcr_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then MskPcr_LostFocus
End Sub

Private Sub MskPcr_LostFocus()
  MskPcr.PromptInclude = False
  If MskPcr.Text <> "" Then
    MskPcr.Mask = pPCRmascara
    MskPcr.PromptInclude = True
    CboPcr.BoundText = MskPcr.Text
    If CboPcr.Text = "" Then
        MsgBox "Não existe item do Centro de Custo com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
        If MskPcr.Visible = True Then MskPcr.SetFocus
    End If
  End If
  MskPcr.PromptInclude = True
End Sub

Private Sub CarregaListaEmpresas()
    Dim XLO_EMPRESA As ADODB.Recordset
    Dim XLT_SQL As String
    Dim XLI_INDICEEMPRESAATUAL As Integer
    Dim XLI_I As Integer
    
    XLT_SQL = "SELECT Empresas.empr_cd_Empresa, empr_tx_Fantasia, empr_tx_RazaoSocial, empr_tx_CGC " & _
               "FROM Empresas INNER JOIN FuncionarioEmpresa ON FuncionarioEmpresa.empr_cd_empresa = Empresas.empr_cd_empresa " & _
               "WHERE FuncionarioEmpresa.func_cd_operador = " & func_cd_operador & " " & _
               "ORDER BY empr_tx_Fantasia "
  
    SubQOpenRecordset XLO_EMPRESA, XLT_SQL, Estatico
    
    If Not XLO_EMPRESA.EOF Then
       XLI_INDICEEMPRESAATUAL = 0
        XLO_EMPRESA.MoveFirst
        While Not XLO_EMPRESA.EOF
          
          'Adiciona a empresa à lista
          lsbEmpresas.AddItem (XLO_EMPRESA.Fields("empr_cd_Empresa").Value & " - " & XLO_EMPRESA.Fields("empr_tx_Fantasia").Value & " (" & XLO_EMPRESA.Fields("empr_tx_CGC").Value & ")")
          
          'Guarda o indice da empresa atual que foi adiciona na lista
          If XLO_EMPRESA.Fields("empr_cd_Empresa").Value = PCodEmpresa Then
              XLI_INDICEEMPRESAATUAL = XLI_I
          End If
        
          XLI_I = XLI_I + 1
          XLO_EMPRESA.MoveNext
          
        Wend
        
        'Seleciona a empresa atual na lista
        lsbEmpresas.Selected(XLI_INDICEEMPRESAATUAL) = True
        
    End If

  XLO_EMPRESA.Close
  Set XLO_EMPRESA = Nothing
  
End Sub

Public Function BuscaEmpresasSelecionadas() As String
    Dim XLT_CODEMPRESAS As String
    Dim XLI_I As Integer
    
    XLT_CODEMPRESAS = ""
    XLT_FILTROEMPRESA = ""

    For XLI_I = 0 To lsbEmpresas.ListCount - 1
        If lsbEmpresas.Selected(XLI_I) Then
              XLT_CODEMPRESAS = XLT_CODEMPRESAS & RTrim(LTrim(Split(lsbEmpresas.List(XLI_I), "-")(0))) & ", "
              XLT_FILTROEMPRESA = XLT_FILTROEMPRESA & RTrim(Split(lsbEmpresas.List(XLI_I), "(")(0)) & ", "
        End If
            
    Next XLI_I
    
    If XLT_CODEMPRESAS = "" Then
        XLT_CODEMPRESAS = "0"
    Else
        XLT_CODEMPRESAS = Mid(XLT_CODEMPRESAS, 1, Len(XLT_CODEMPRESAS) - 2)
        XLT_FILTROEMPRESA = Mid(XLT_FILTROEMPRESA, 1, Len(XLT_FILTROEMPRESA) - 2)
    End If
    
    BuscaEmpresasSelecionadas = XLT_CODEMPRESAS

End Function

Private Sub lsbEmpresas_Click()

    CarregaFiltros (BuscaEmpresasSelecionadas)
    
End Sub

Private Sub CarregaFiltros(XLT_EMPRESAS As String)
     Dim XLI_I As Integer
     Dim XLI_COUNT As Integer
 
     For XLI_I = 0 To lsbEmpresas.ListCount - 1
         If lsbEmpresas.Selected(XLI_I) Then
            XLI_COUNT = XLI_COUNT + 1
         End If
     Next XLI_I
     
     If XLI_COUNT = 1 Then
        CboCCorrente.Enabled = True
        CboPcr.Enabled = True
        MskPcr.Enabled = True
        CboConta.Enabled = True
        MskConta.Enabled = True
        subConectarControleDadosNV DatBanco, "SELECT * FROM ConsGENCCcombo WHERE empr_cd_empresa IN (" & XLT_EMPRESAS & ") ORDER BY coco_tx_Descricao", Estatico
        subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa IN (" & XLT_EMPRESAS & ") and cere_tx_tipo = 'A' ORDER BY cere_cd_estruturado", Estatico
        subConectarControleDadosNV DatConta, "SELECT * FROM ConsGENPCcombo where empr_cd_empresa IN (" & XLT_EMPRESAS & ") and plco_tx_tipo = 'A' ORDER BY plco_tx_desccontabil", Estatico
    Else
        CboCCorrente.Enabled = False
        CboPcr.Enabled = False
        MskPcr.Enabled = False
        CboConta.Enabled = False
        MskConta.Enabled = False
    End If
End Sub

Private Sub ChkSelecionarEmpresas_Click()
    
    Dim XLI_I As Integer
    For XLI_I = 0 To lsbEmpresas.ListCount - 1
        lsbEmpresas.Selected(XLI_I) = ChkSelecionarEmpresas.Value
    Next XLI_I
    
    If ChkSelecionarEmpresas.Value = 1 Then
        ChkSelecionarEmpresas.Caption = "Remover seleção"
    Else
        ChkSelecionarEmpresas.Caption = "Selecionar todas"
    End If
    
    CboCCorrente.Enabled = False
    CboPcr.Enabled = False
    MskPcr.Enabled = False
    CboConta.Enabled = False
    MskConta.Enabled = False
End Sub

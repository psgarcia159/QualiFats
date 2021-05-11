VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelContratosItemLc 
   Caption         =   "Relatório de Contratos por Lei Complementar"
   ClientHeight    =   3885
   ClientLeft      =   60
   ClientTop       =   3240
   ClientWidth     =   9165
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3885
   ScaleWidth      =   9165
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame3 
      Height          =   1095
      Left            =   120
      TabIndex        =   13
      Top             =   2100
      Width           =   8895
      Begin MSDataListLib.DataCombo CboLC 
         Bindings        =   "FrmRelContratosItemLc.frx":0000
         Height          =   315
         Left            =   1440
         TabIndex        =   14
         Top             =   630
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "leco_tx_item"
         BoundColumn     =   "leco_cd_codigo"
         Text            =   ""
      End
      Begin MSDataListLib.DataCombo CboIdentificador 
         Bindings        =   "FrmRelContratosItemLc.frx":0014
         Height          =   315
         Left            =   1440
         TabIndex        =   15
         Top             =   240
         Width           =   6765
         _ExtentX        =   11933
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "descricao"
         BoundColumn     =   "iden_cd_Projeto"
         Text            =   ""
      End
      Begin Threed.SSCommand CmdLimparIdentif 
         Height          =   330
         Left            =   8280
         TabIndex        =   16
         Top             =   240
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   582
         _StockProps     =   78
         MouseIcon       =   "FrmRelContratosItemLc.frx":0033
         Picture         =   "FrmRelContratosItemLc.frx":0485
      End
      Begin Threed.SSCommand CmdLimparLC 
         Height          =   330
         Left            =   3120
         TabIndex        =   17
         Top             =   630
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   582
         _StockProps     =   78
         MouseIcon       =   "FrmRelContratosItemLc.frx":0597
         Picture         =   "FrmRelContratosItemLc.frx":09E9
      End
      Begin MSComCtl2.DTPicker DtpFim 
         Height          =   315
         Left            =   7200
         TabIndex        =   18
         Top             =   630
         Width           =   1440
         _ExtentX        =   2540
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         DateIsNull      =   -1  'True
         Format          =   62586881
         CurrentDate     =   37603
      End
      Begin MSComCtl2.DTPicker dtpInicio 
         Height          =   315
         Left            =   4920
         TabIndex        =   19
         Top             =   630
         Width           =   1440
         _ExtentX        =   2540
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         DateIsNull      =   -1  'True
         Format          =   62586881
         CurrentDate     =   37603
      End
      Begin VB.Label LblFim 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         BackStyle       =   0  'Transparent
         Caption         =   "Fim:"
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
         Height          =   240
         Left            =   6645
         TabIndex        =   23
         Top             =   630
         Width           =   450
      End
      Begin VB.Label LblInicio 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         BackStyle       =   0  'Transparent
         Caption         =   "Início:"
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
         Height          =   315
         Left            =   4080
         TabIndex        =   22
         Top             =   630
         Width           =   720
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         Caption         =   "Item L.C:"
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
         Left            =   120
         TabIndex        =   21
         Top             =   630
         Width           =   1260
      End
      Begin VB.Label LblIdentificador2 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Identificador:"
         DataField       =   "c"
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
         Left            =   120
         TabIndex        =   20
         Top             =   240
         Width           =   1230
      End
   End
   Begin VB.Frame Frame1 
      Height          =   1935
      Left            =   120
      TabIndex        =   2
      Top             =   120
      Width           =   8895
      Begin VB.CheckBox chkAtivo 
         Caption         =   "Ativo"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1440
         TabIndex        =   25
         Top             =   1440
         Value           =   1  'Checked
         Width           =   855
      End
      Begin VB.CheckBox chkInativo 
         Caption         =   "Inativo"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   2520
         TabIndex        =   24
         Top             =   1440
         Value           =   1  'Checked
         Width           =   1815
      End
      Begin MSDataListLib.DataCombo CboContrato 
         Bindings        =   "FrmRelContratosItemLc.frx":0AFB
         Height          =   330
         Left            =   1440
         TabIndex        =   3
         Top             =   630
         Width           =   6780
         _ExtentX        =   11959
         _ExtentY        =   582
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "DESCRICAO"
         BoundColumn     =   "cofa_cd_Codigo"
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
      Begin Threed.SSCommand CmdLimparContrato 
         Height          =   315
         Left            =   8280
         TabIndex        =   4
         Top             =   630
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   556
         _StockProps     =   78
         MouseIcon       =   "FrmRelContratosItemLc.frx":0B15
         Picture         =   "FrmRelContratosItemLc.frx":0B31
      End
      Begin MSMask.MaskEdBox MskPcr 
         Height          =   330
         Left            =   1440
         TabIndex        =   5
         Top             =   240
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   582
         _Version        =   393216
         MaxLength       =   20
         PromptChar      =   " "
      End
      Begin MSDataListLib.DataCombo CboPcr 
         Bindings        =   "FrmRelContratosItemLc.frx":0C43
         Height          =   330
         Left            =   2400
         TabIndex        =   6
         Top             =   240
         Width           =   5835
         _ExtentX        =   10292
         _ExtentY        =   582
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "desccombo"
         BoundColumn     =   "cere_cd_Estruturado"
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
      Begin Threed.SSCommand CmdLimparCR 
         Height          =   330
         Left            =   8280
         TabIndex        =   7
         Top             =   240
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   582
         _StockProps     =   78
         MouseIcon       =   "FrmRelContratosItemLc.frx":0C58
         Picture         =   "FrmRelContratosItemLc.frx":10AA
      End
      Begin MSDataListLib.DataCombo CboFilial 
         Bindings        =   "FrmRelContratosItemLc.frx":11BC
         DataSource      =   "DatFilial"
         Height          =   315
         Left            =   1440
         TabIndex        =   10
         Top             =   1050
         Width           =   6780
         _ExtentX        =   11959
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "fili_tx_descricao"
         BoundColumn     =   "fili_cd_filial"
         Text            =   ""
      End
      Begin Threed.SSCommand CmdLimparFilial 
         Height          =   330
         Left            =   8280
         TabIndex        =   11
         Top             =   1050
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   582
         _StockProps     =   78
         MouseIcon       =   "FrmRelContratosItemLc.frx":11D4
         Picture         =   "FrmRelContratosItemLc.frx":1626
      End
      Begin VB.Label Label2 
         Caption         =   "Status:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   720
         TabIndex        =   26
         Top             =   1500
         Width           =   735
      End
      Begin VB.Label Label1 
         Caption         =   "Filial:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   910
         TabIndex        =   12
         Top             =   1095
         Width           =   495
      End
      Begin VB.Label LblContrato 
         Alignment       =   1  'Right Justify
         Caption         =   "Contrato:"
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
         Height          =   180
         Left            =   500
         TabIndex        =   9
         Top             =   630
         Width           =   855
      End
      Begin VB.Label LblPcr 
         Alignment       =   1  'Right Justify
         Caption         =   "Centro Custo:"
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
         Left            =   120
         TabIndex        =   8
         Top             =   240
         Width           =   1245
      End
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "&Cancelar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   7800
      TabIndex        =   1
      Top             =   3360
      Width           =   1215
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
      Height          =   375
      Left            =   6480
      TabIndex        =   0
      Top             =   3360
      Width           =   1215
   End
   Begin MSAdodcLib.Adodc DatFilial 
      Height          =   375
      Left            =   2640
      Top             =   3360
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   661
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
   Begin MSAdodcLib.Adodc DatIdentificador 
      Height          =   375
      Left            =   1440
      Top             =   3360
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   661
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
   Begin MSAdodcLib.Adodc DatContrato 
      Height          =   375
      Left            =   240
      Top             =   3360
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   661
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
   Begin MSAdodcLib.Adodc DatPcr 
      Height          =   375
      Left            =   3720
      Top             =   3360
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   661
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
   Begin MSAdodcLib.Adodc DatLC 
      Height          =   375
      Left            =   5040
      Top             =   3360
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   661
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
End
Attribute VB_Name = "FrmRelContratosItemLc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Private Sub CmdCancelar_Click()
    MdiPrincipal.MousePointer = vbDefault
    Unload Me
End Sub

Private Sub CmdImprimir_Click()
    Set XGR_RELATORIO = Nothing
    Dim XLO_COMANDO As New ADODB.Command
    Dim FiltroPeriodo As String
    Dim FiltroCR As String
    Dim FiltroLC As String
    Dim FiltroContrato As String
    Dim FiltroIdentificador As String
    Dim FiltroFilial As String
    Dim FiltroStatus As String
          
    With XLO_COMANDO
        .CommandText = "sp_selLeiComplementarContratosFats"
        .CommandType = adCmdStoredProc
        Set XLO_COMANDO.ActiveConnection = ConexaoRelatorio
        .Parameters.Refresh
    End With
    
    XLO_COMANDO.Parameters(1).Value = PCodEmpresa
     
    If CboLC.BoundText <> "" Then
        XLO_COMANDO.Parameters(2).Value = CboLC.BoundText
        FiltroLC = "Lei Complementa:" & CboLC.Text
    Else
        FiltroLC = "Lei Complementar: Geral"
    End If
    If CboContrato.BoundText <> "" Then
        XLO_COMANDO.Parameters(3).Value = CboContrato.BoundText
        FiltroContrato = "Contrato: " & DatContrato.Recordset.Fields("cofa_tx_contrato")
    Else
        FiltroContrato = "Contrato: Geral"
    End If
    If CboPcr.BoundText <> "" Then
        XLO_COMANDO.Parameters(4).Value = DatPcr.Recordset.Fields("cere_cd_pcr")
        FiltroCR = "Centro de Custo: " & DatPcr.Recordset.Fields("cere_tx_descricao")
    Else
        FiltroCR = "Centro de Custo: Geral"
    End If
    If CboIdentificador.BoundText <> "" Then
        XLO_COMANDO.Parameters(5).Value = CboIdentificador.BoundText
        FiltroIdentificador = "Identificador: " & DatIdentificador.Recordset.Fields("iden_tx_descricao")
    Else
        FiltroIdentificador = "Identificador: Geral"
    End If
    If dtpInicio.Value Then
        XLO_COMANDO.Parameters(6).Value = Format(dtpInicio.Value, "dd/mm/yyyy")
    End If
    If DtpFim.Value Then
        XLO_COMANDO.Parameters(7).Value = Format(DtpFim.Value, "dd/mm/yyyy")
    End If
    If CboFilial.BoundText <> "" Then
        XLO_COMANDO.Parameters(8).Value = CboFilial.BoundText
        FiltroFilial = "Filial: " & CboFilial.Text
    Else
        FiltroFilial = "Filial: Geral"
    End If
    If chkAtivo.Value = Checked And chkInativo.Value = Unchecked Then
        XLO_COMANDO.Parameters(9).Value = "A"
        FiltroStatus = "Status: Ativo"
    ElseIf chkAtivo.Value = Unchecked And chkInativo.Value = Checked Then
        XLO_COMANDO.Parameters(9).Value = "I"
        FiltroStatus = "Status: Inativo"
    Else
        FiltroStatus = "Status: Ativo e Inativo"
    End If
    
    'Período
    If (Not IsNull(dtpInicio.Value)) And (Not IsNull(DtpFim.Value)) Then
        FiltroPeriodo = "Período: " & Format$(dtpInicio.Value, "dd/mm/yy") & " a " & Format$(DtpFim.Value, "dd/mm/yy")
    ElseIf (Not IsNull(dtpInicio.Value) And IsNull(DtpFim.Value)) Then
        FiltroPeriodo = "Período: A partir de " & Format$(dtpInicio.Value, "dd/mm/yy")
    ElseIf (IsNull(dtpInicio.Value)) And (Not IsNull(DtpFim.Value)) Then
        FiltroPeriodo = "Período: Até " & Format$(DtpFim.Value, "dd/mm/yy")
    Else
        FiltroPeriodo = "Período: Geral"
    End If
    
    'Abre o recordset
    Set XGO_RSRELATORIO = XLO_COMANDO.Execute
    If XGO_RSRELATORIO.EOF Then
      MsgBox "Não foram encontrados lançamentos.", vbInformation, _
        "Relatório sem dados"
      Exit Sub
    End If
    Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
    
    'Carrega o relatório
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelLeiComplementarContratosFATS.rpt")
    FrmVisRelatorios.Caption = FrmRelContratosItemLc.Caption
    
    'Passa o recordset para o relatório
    XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
    
    With XGR_RELATORIO.FormulaFields
        .GetItemByName("CodEmpresa").Text = PCodEmpresa
        .GetItemByName("FiltroContrato").Text = Chr(34) & FiltroContrato & Chr(34)
        .GetItemByName("FiltroIdentificador").Text = Chr(34) + FiltroIdentificador + Chr(34)
        .GetItemByName("FiltroPeriodo").Text = Chr(34) & FiltroPeriodo & Chr(34)
        .GetItemByName("FiltroCR").Text = Chr(34) & FiltroCR & Chr(34)
        .GetItemByName("FiltroLC").Text = Chr(34) & FiltroLC & Chr(34)
        .GetItemByName("FiltroFilial").Text = Chr(34) & FiltroFilial & Chr(34)
        .GetItemByName("FiltroStatus").Text = Chr(34) & FiltroStatus & Chr(34)
    End With
    
    With FrmVisRelatorios
        .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
        FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
    End With
    
End Sub

Private Sub CmdLimparContrato_Click()
    CboContrato.Text = ""
    CboContrato.BoundText = ""
End Sub

Private Sub CmdLimparGerente_Click()
    CboGerente.Text = ""
    CboGerente.BoundText = ""
End Sub

Private Sub CmdLimparFilial_Click()
    CboFilial.Text = ""
    CboFilial.BoundText = ""
End Sub

Private Sub CmdLimparIdentif_Click()
    CboIdentificador.Text = ""
    CboIdentificador.BoundText = ""
End Sub

Private Sub CmdLimparLC_Click()
    CboLC.Text = ""
    CboLC.BoundText = ""
End Sub



Private Sub Form_Load()
    
    subConectarControleDadosNV DatContrato, "SELECT * FROM ConsFATContratosFats WHERE (cofa_dt_fimaditivos >= CAST(FLOOR(CAST(getDate() AS FLOAT)) AS DATETIME) or cofa_dt_fimaditivos is null) AND cofa_dt_inicio IS NOT NULL AND empr_cd_empresa = " & PCodEmpresa & " ORDER BY descricao ", Estatico
    
    subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & " AND cere_tx_status = 'A' ORDER BY cere_cd_estruturado", Estatico
    
    subConectarControleDadosNV DatLC, "SELECT * FROM LeiComplementar ORDER BY leco_tx_item", Estatico
    
    subConectarControleDadosNV DatIdentificador, "SELECT *, iden_tx_Descricao + ' - ' + REPLACE(CONVERT(varchar, iden_vl_valor), '.', ',') Descricao FROM Identificadores ORDER BY iden_tx_descricao", Estatico
    
    subConectarControleDadosNV DatFilial, "SELECT * FROM Filiais WHERE empr_cd_empresa = " & CStr(PCodEmpresa) & "  ORDER BY funcionarios.fili_tx_descricao", Estatico
    
                                            
    dtpInicio.Value = Format(Now, "dd/mm/yyyy")
    DtpFim.Value = Format(Now, "dd/mm/yyyy")

End Sub

Private Sub MskPcr_GotFocus()
    Call subSelecionaMSK(MskPcr)
End Sub


Private Sub MskPcr_LostFocus()
    MskPcr.PromptInclude = False
    If MskPcr.Text <> "" Then
        If Len(MskPcr.Text) <> Len(pPCRmascara) And pPCRnivel = 1 Then
            MskPcr.Text = funFormataCCusto(MskPcr.Text)
        End If
    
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

Private Sub CmdLimparCR_Click()
    MskPcr.Mask = ""
    MskPcr.Text = ""
    CboPcr.BoundText = 0
    CboPcr.Text = ""
    MskPcr.Mask = pPCRmascara
End Sub

Private Sub CboPcr_Change()
    Dim XLO_CHECAR As ADODB.Recordset
    If CboPcr.Text <> "" Then
        DatPcr.Recordset.Bookmark = CboPcr.SelectedItem
        If DatPcr.Recordset.Fields("cere_tx_tipo") <> "A" Then
            MsgBox "Este item do Centro de Custo não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
            CboPcr.BoundText = MskPcr.Text
            CboPcr.SetFocus
            Exit Sub
        End If
     MskPcr.Text = CboPcr.BoundText
    End If
End Sub




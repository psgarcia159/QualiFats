VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelGuiaISSINSS 
   Caption         =   "Relatório de Controle de Guias de ISS e INSS"
   ClientHeight    =   4155
   ClientLeft      =   60
   ClientTop       =   3240
   ClientWidth     =   9165
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4155
   ScaleWidth      =   9165
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Caption         =   "Emissão"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   120
      TabIndex        =   18
      Top             =   960
      Width           =   8895
      Begin MSComCtl2.DTPicker dtpFimEmissao 
         Height          =   315
         Left            =   6135
         TabIndex        =   19
         Top             =   240
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         DateIsNull      =   -1  'True
         Format          =   122028033
         CurrentDate     =   37459
      End
      Begin MSComCtl2.DTPicker dtpInicioEmissao 
         Height          =   315
         Left            =   1440
         TabIndex        =   20
         Top             =   240
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         DateIsNull      =   -1  'True
         Format          =   122028033
         CurrentDate     =   37459
      End
      Begin VB.Label Label3 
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
         Height          =   255
         Left            =   5655
         TabIndex        =   22
         Top             =   240
         Width           =   615
      End
      Begin VB.Label Label2 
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
         Height          =   255
         Left            =   720
         TabIndex        =   21
         Top             =   240
         Width           =   615
      End
   End
   Begin VB.Frame FrmPeriodo 
      Caption         =   "Competência"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   120
      TabIndex        =   13
      Top             =   120
      Width           =   8895
      Begin MSComCtl2.DTPicker dtPFim 
         Height          =   315
         Left            =   6120
         TabIndex        =   14
         Top             =   240
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         DateIsNull      =   -1  'True
         Format          =   122028033
         CurrentDate     =   37459
      End
      Begin MSComCtl2.DTPicker dtPInicio 
         Height          =   315
         Left            =   1440
         TabIndex        =   15
         Top             =   240
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         DateIsNull      =   -1  'True
         Format          =   122028033
         CurrentDate     =   37459
      End
      Begin VB.Label LblDtInicio 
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
         Height          =   255
         Left            =   820
         TabIndex        =   17
         Top             =   240
         Width           =   615
      End
      Begin VB.Label LblDtFim 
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
         Height          =   255
         Left            =   5640
         TabIndex        =   16
         Top             =   240
         Width           =   615
      End
   End
   Begin VB.Frame Frame1 
      Height          =   1575
      Left            =   120
      TabIndex        =   2
      Top             =   1800
      Width           =   8895
      Begin MSDataListLib.DataCombo CboContrato 
         Bindings        =   "FrmRelGuiaISSINSS.frx":0000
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
         MouseIcon       =   "FrmRelGuiaISSINSS.frx":001A
         Picture         =   "FrmRelGuiaISSINSS.frx":0036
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
         Bindings        =   "FrmRelGuiaISSINSS.frx":0148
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
         MouseIcon       =   "FrmRelGuiaISSINSS.frx":015D
         Picture         =   "FrmRelGuiaISSINSS.frx":05AF
      End
      Begin MSDataListLib.DataCombo CboFilial 
         Bindings        =   "FrmRelGuiaISSINSS.frx":06C1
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
         MouseIcon       =   "FrmRelGuiaISSINSS.frx":06D9
         Picture         =   "FrmRelGuiaISSINSS.frx":0B2B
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
      Top             =   3600
      Width           =   1215
   End
   Begin VB.CommandButton CmdExportar 
      Caption         =   "&Exportar"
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
      Top             =   3600
      Width           =   1215
   End
   Begin MSAdodcLib.Adodc DatFilial 
      Height          =   375
      Left            =   1560
      Top             =   3480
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
      Top             =   3480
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
      Left            =   2880
      Top             =   3480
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
   Begin MSComDlg.CommonDialog DlgSalvar 
      Left            =   5040
      Top             =   3480
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
End
Attribute VB_Name = "FrmRelGuiaISSINSS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Private Sub CmdCancelar_Click()
    MdiPrincipal.MousePointer = vbDefault
    Unload Me
End Sub


Private Sub CmdExportar_Click()
    Set XGR_RELATORIO = Nothing
    Dim XLO_COMANDO As New ADODB.Command
    Dim oXLApp As Object
    Dim oXLBook As Object
    Dim oXLSheet As Object
    
    XGT_SELECAO = ""

    XGT_SELECAO = "focl_tx_Classe = 'C' AND ConsFATSFaturamento.tido_tx_sigla = 'NFFS' AND empr_cd_empresa = " & PCodEmpresa

    If CboContrato.BoundText <> "" Then
        XGT_SELECAO = XGT_SELECAO & " AND cofa_cd_codigo = " & CboContrato.BoundText
    End If
    
    If CboPcr.BoundText <> "" Then
         XGT_SELECAO = XGT_SELECAO & " AND cere_cd_pcr = " & DatPcr.Recordset.Fields("cere_cd_pcr")
    End If
    
    If CboFilial.BoundText <> "" Then
         XGT_SELECAO = XGT_SELECAO & " AND fili_cd_filial = " & CboFilial.BoundText
    End If
    
    'Competência
    If (Not IsNull(dtPInicio.Value)) And (Not IsNull(dtPFim.Value)) Then
       XGT_SELECAO = XGT_SELECAO & _
         " AND nofi_dt_entrada >= " & FunNuloData(dtPInicio.Value, NomeSgbd) & _
         " AND nofi_dt_entrada <= " & FunNuloData(dtPFim.Value, NomeSgbd)
    ElseIf (Not IsNull(dtPInicio.Value) And IsNull(dtPFim.Value)) Then
        XGT_SELECAO = XGT_SELECAO & _
         " AND nofi_dt_entrada >= " & FunNuloData(dtPInicio.Value, NomeSgbd)
    ElseIf (IsNull(dtPInicio.Value)) And (Not IsNull(dtPFim.Value)) Then
        XGT_SELECAO = XGT_SELECAO & _
         " AND nofi_dt_entrada <= " & FunNuloData(dtPFim.Value, NomeSgbd)
    End If
    
    'Emissão
    If (Not IsNull(dtpInicioEmissao.Value)) And (Not IsNull(dtpFimEmissao.Value)) Then
       XGT_SELECAO = XGT_SELECAO & _
         " AND nofi_dt_emissao >= " & FunNuloData(dtpInicioEmissao.Value, NomeSgbd) & _
         " AND nofi_dt_emissao <= " & FunNuloData(dtpFimEmissao.Value, NomeSgbd)
    ElseIf (Not IsNull(dtpInicioEmissao.Value) And IsNull(dtpFimEmissao.Value)) Then
        XGT_SELECAO = XGT_SELECAO & _
         " AND nofi_dt_emissao >= " & FunNuloData(dtpInicioEmissao.Value, NomeSgbd)
    ElseIf (IsNull(dtpInicioEmissao.Value)) And (Not IsNull(dtpFimEmissao.Value)) Then
        XGT_SELECAO = XGT_SELECAO & _
         " AND nofi_dt_emissao <= " & FunNuloData(dtpFimEmissao.Value, NomeSgbd)
    End If
    
    XGT_SELECAO = XGT_SELECAO & " AND (ValorINSSRetido > 0 OR ValorISSRetido > 0)"
    
    Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFATSFaturamento WHERE " & XGT_SELECAO)
    If XGO_RSRELATORIO.EOF Then
      MsgBox "Não foram encontrados resultados para a sua pesquisa.", vbInformation, _
        "Relatório sem dados"
      Exit Sub
    End If
    
    DlgSalvar.DialogTitle = "Arquivo de Exportação Excel"
    DlgSalvar.Filter = "Arquivo de Exportação (*.xls)|*.xls"
    DlgSalvar.DefaultExt = ".xls"
    DlgSalvar.CancelError = False
    DlgSalvar.ShowSave
    
    If DlgSalvar.FileName = "" Then
        Exit Sub
    End If
        
    Set oXLApp = CreateObject("Excel.Application")
    If Dir(DlgSalvar.FileName) = "" Then
        Set oXLBook = oXLApp.Workbooks.Add
    Else
        Set oXLBook = oXLApp.Workbooks.Open(DlgSalvar.FileName)
    End If

    Screen.MousePointer = vbHourglass
    
    Set oXLSheet = oXLBook.Worksheets(1)
    
    oXLSheet.UsedRange.Clear
    
    oXLSheet.Cells(1, 7).Value = "ISS"
    oXLSheet.Cells(1, 15).Value = "INSS"
    
    oXLSheet.Range("A1:F1").MergeCells = True
    oXLSheet.Range("G1:N1").Font.Bold = True
    oXLSheet.Range("G1:N1").Interior.Color = RGB(153, 51, 102)
    oXLSheet.Range("G1:N1").MergeCells = True
    oXLSheet.Range("G1:N1").HorizontalAlignment = Excel.Constants.xlCenter
    oXLSheet.Range("G1:N1").Font.Size = 12
    oXLSheet.Range("G1:N1").Font.Color = RGB(255, 255, 255)
    
    oXLSheet.Range("O1:U1").Font.Bold = True
    oXLSheet.Range("O1:U1").Interior.Color = RGB(247, 212, 165)
    oXLSheet.Range("O1:U1").MergeCells = True
    oXLSheet.Range("O1:U1").HorizontalAlignment = Excel.Constants.xlCenter
    oXLSheet.Range("O1:U1").Font.Size = 12
    
    oXLSheet.Cells(2, 1).Value = "Item"
    oXLSheet.Cells(2, 2).Value = "Origem da NF"
    oXLSheet.Cells(2, 3).Value = "Contrato"
    oXLSheet.Cells(2, 4).Value = "Data de Emissão"
    oXLSheet.Cells(2, 5).Value = "Nº Nota Fiscal"
    oXLSheet.Cells(2, 6).Value = "Valor Total"
    oXLSheet.Cells(2, 7).Value = "Valor Devido (A)"
    oXLSheet.Cells(2, 8).Value = "Valor Retido (B)"
    oXLSheet.Cells(2, 9).Value = "Valor Guia (C)"
    oXLSheet.Cells(2, 10).Value = "Diferença (A-B)"
    oXLSheet.Cells(2, 11).Value = "Diferença (B-C)"
    oXLSheet.Cells(2, 12).Value = "Recolhido para"
    oXLSheet.Cells(2, 13).Value = "Recolhimento da guia"
    oXLSheet.Cells(2, 14).Value = "Observação"
    oXLSheet.Cells(2, 15).Value = "Valor Devido(D)"
    oXLSheet.Cells(2, 16).Value = "Valor Retido (E)"
    oXLSheet.Cells(2, 17).Value = "Valor Guia (F)"
    oXLSheet.Cells(2, 18).Value = "Diferença (D-E)"
    oXLSheet.Cells(2, 19).Value = "Diferença (E-F)"
    oXLSheet.Cells(2, 20).Value = "Recebimento da Guia"
    oXLSheet.Cells(2, 21).Value = "Data de Emissão"
    oXLSheet.Range("A2:U2").Font.Bold = True
    oXLSheet.Range("A2:U2").Interior.Color = RGB(235, 229, 229)
    
    Dim item As Integer
    Dim row As Integer
    
    item = 1
    row = 3
    
    XGO_RSRELATORIO.MoveFirst
    
    While Not XGO_RSRELATORIO.EOF
            
        oXLSheet.Cells(row, 1).Value = item
        oXLSheet.Cells(row, 2).Value = XGO_RSRELATORIO!fili_tx_descricao
        oXLSheet.Cells(row, 3).Value = XGO_RSRELATORIO!cofa_tx_contrato
        oXLSheet.Cells(row, 4).Value = CDate(XGO_RSRELATORIO!nofi_dt_emissao)
        oXLSheet.Cells(row, 5).Value = XGO_RSRELATORIO!nofi_nr_documento
        oXLSheet.Cells(row, 6).Value = XGO_RSRELATORIO!nofi_vl_valor
        oXLSheet.Cells(row, 7).Value = XGO_RSRELATORIO!ValorISSDevido
        oXLSheet.Cells(row, 8).Value = XGO_RSRELATORIO!ValorISSRetido
        oXLSheet.Cells(row, 9).Value = 0
        oXLSheet.Cells(row, 10).Formula = "=G" & row & "-H" & row
        oXLSheet.Cells(row, 11).Formula = "=H" & row & "-I" & row
        oXLSheet.Cells(row, 12).Value = XGO_RSRELATORIO!iden_tx_descricao
        oXLSheet.Cells(row, 15).Value = 0
        oXLSheet.Cells(row, 16).Value = XGO_RSRELATORIO!ValorINSSRetido
        oXLSheet.Cells(row, 17).Value = 0
        oXLSheet.Cells(row, 18).Value = "=O" & row & "-P" & row
        oXLSheet.Cells(row, 19).Value = "=P" & row & "-Q" & row
        
        row = row + 1
        item = item + 1
        XGO_RSRELATORIO.MoveNext
        
    Wend
    
    XGO_RSRELATORIO.Close
    
    oXLSheet.Range("A2:U2").HorizontalAlignment = Excel.Constants.xlCenter
    oXLSheet.Range("D" & row & ":D3").HorizontalAlignment = Excel.Constants.xlCenter
    oXLSheet.Range("K" & row & ":F3").NumberFormat = "###,##0.00"
    oXLSheet.Range("S" & row & ":O3").NumberFormat = "###,##0.00"
    oXLSheet.Range("U" & row - 1 & ":A1").Borders.LineStyle = xlContinuous
    oXLSheet.Range("U" & row - 1 & ":A1").Font.Name = "Arial"
    oXLSheet.Range("A:U").Columns.AutoFit
    
    oXLBook.SaveAs DlgSalvar.FileName
    oXLBook.Close SaveChanges:=False
    oXLApp.Quit
  
    Screen.MousePointer = Default
    
    MsgBox "Exportação Realizada com Sucesso!", vbInformation, "Informação"
    
End Sub

Private Sub CmdLimparContrato_Click()
    CboContrato.Text = ""
    CboContrato.BoundText = ""
End Sub

Private Sub CmdLimparFilial_Click()
    CboFilial.Text = ""
    CboFilial.BoundText = ""
End Sub

Private Sub DatDiretor_WillMove(ByVal adReason As ADODB.EventReasonEnum, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)

End Sub



Private Sub Form_Load()
    
    subConectarControleDadosNV DatContrato, "SELECT * FROM ConsFATContratosFats WHERE (cofa_dt_fimaditivos >= CAST(FLOOR(CAST(getDate() AS FLOAT)) AS DATETIME) or cofa_dt_fimaditivos is null) AND cofa_dt_inicio IS NOT NULL AND empr_cd_empresa = " & PCodEmpresa & " ORDER BY descricao ", Estatico
    
    subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & " AND cere_tx_status = 'A' ORDER BY cere_cd_estruturado", Estatico
    
    subConectarControleDadosNV DatFilial, "SELECT * FROM Filiais WHERE empr_cd_empresa = " & CStr(PCodEmpresa) & "  ORDER BY fili_tx_descricao", Estatico
                               
    dtPInicio.Value = Format(Now, "dd/mm/yyyy")
    dtPFim.Value = Format(Now, "dd/mm/yyyy")
    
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




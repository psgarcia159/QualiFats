VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelNotasFiscaisFiscalizacao 
   Caption         =   "Notas Fiscais Fiscalização"
   ClientHeight    =   7050
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7680
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7050
   ScaleWidth      =   7680
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdExport 
      Height          =   375
      Left            =   4440
      Picture         =   "FrmRelNotasFiscaisFiscalizacao.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   25
      Top             =   6600
      Width           =   375
   End
   Begin MSComDlg.CommonDialog DlgExportar 
      Left            =   1560
      Top             =   6600
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   6420
      TabIndex        =   10
      Top             =   6600
      Width           =   1275
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "&Imprimir"
      Height          =   375
      Left            =   5040
      TabIndex        =   9
      Top             =   6600
      Width           =   1275
   End
   Begin VB.Frame Frame1 
      Height          =   6495
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   7695
      Begin VB.Frame Frame3 
         Caption         =   "Status"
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
         TabIndex        =   21
         Top             =   5520
         Width           =   7455
         Begin VB.CheckBox ChkCompromissado 
            Caption         =   "Compromissado"
            Height          =   375
            Left            =   600
            TabIndex        =   24
            Top             =   240
            Value           =   1  'Checked
            Width           =   1455
         End
         Begin VB.CheckBox ChkRealizado 
            Caption         =   "Realizado"
            Height          =   375
            Left            =   3240
            TabIndex        =   23
            Top             =   240
            Value           =   1  'Checked
            Width           =   1215
         End
         Begin VB.CheckBox ChkCancelado 
            Caption         =   "Cancelado"
            Height          =   375
            Left            =   5520
            TabIndex        =   22
            Top             =   240
            Value           =   1  'Checked
            Width           =   1095
         End
      End
      Begin VB.Frame Frame4 
         Caption         =   "Filial"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   120
         TabIndex        =   17
         Top             =   4560
         Width           =   7455
         Begin MSDataListLib.DataCombo CboFilial 
            Bindings        =   "FrmRelNotasFiscaisFiscalizacao.frx":01AF
            DataSource      =   "DatFilial"
            Height          =   315
            Left            =   960
            TabIndex        =   18
            Top             =   375
            Width           =   5775
            _ExtentX        =   10186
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
            Left            =   6840
            TabIndex        =   19
            Top             =   360
            Width           =   360
            _Version        =   65536
            _ExtentX        =   635
            _ExtentY        =   582
            _StockProps     =   78
            MouseIcon       =   "FrmRelNotasFiscaisFiscalizacao.frx":01C7
            Picture         =   "FrmRelNotasFiscaisFiscalizacao.frx":0619
         End
         Begin VB.Label Label1 
            Caption         =   "Nome:"
            Height          =   210
            Left            =   380
            TabIndex        =   20
            Top             =   450
            Width           =   525
         End
      End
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
         Height          =   1695
         Left            =   120
         TabIndex        =   14
         Top             =   2800
         Width           =   7455
         Begin VB.CheckBox ChkSelecionarEmpresas 
            Caption         =   "Selecionar todas"
            Height          =   255
            Left            =   160
            TabIndex        =   16
            Top             =   240
            Width           =   2415
         End
         Begin VB.ListBox lsbEmpresas 
            Height          =   960
            Left            =   120
            Style           =   1  'Checkbox
            TabIndex        =   15
            Top             =   550
            Width           =   7245
         End
      End
      Begin VB.Frame Frame5 
         Caption         =   "Fatumento"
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
         TabIndex        =   11
         Top             =   195
         Width           =   7455
         Begin VB.OptionButton OptCaixa 
            Caption         =   "Pagamento"
            Height          =   255
            Left            =   4800
            TabIndex        =   13
            Top             =   360
            Width           =   1335
         End
         Begin VB.OptionButton OptCompetencia 
            Caption         =   "Competência"
            Height          =   255
            Left            =   1920
            TabIndex        =   12
            Top             =   360
            Value           =   -1  'True
            Width           =   1935
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Cliente"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   120
         TabIndex        =   6
         Top             =   1840
         Width           =   7455
         Begin MSMask.MaskEdBox TxtCnpj 
            Height          =   315
            Left            =   960
            TabIndex        =   7
            Top             =   300
            Width           =   2295
            _ExtentX        =   4048
            _ExtentY        =   556
            _Version        =   393216
            MaxLength       =   18
            Mask            =   "##.###.###/####-##"
            PromptChar      =   "_"
         End
         Begin VB.Label LblCNPJ 
            Caption         =   "CNPJ:"
            Height          =   210
            Left            =   360
            TabIndex        =   8
            Top             =   360
            Width           =   525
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
         TabIndex        =   1
         Top             =   1020
         Width           =   7455
         Begin MSComCtl2.DTPicker dtPFim 
            Height          =   315
            Left            =   4800
            TabIndex        =   2
            Top             =   240
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   105447425
            CurrentDate     =   37459
         End
         Begin MSComCtl2.DTPicker dtPInicio 
            Height          =   315
            Left            =   1920
            TabIndex        =   3
            Top             =   240
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   105447425
            CurrentDate     =   37459
         End
         Begin VB.Label LblDtFim 
            Caption         =   "Fim:"
            Height          =   255
            Left            =   4320
            TabIndex        =   5
            Top             =   240
            Width           =   615
         End
         Begin VB.Label LblDtInicio 
            Caption         =   "Início:"
            Height          =   255
            Left            =   1320
            TabIndex        =   4
            Top             =   240
            Width           =   615
         End
      End
   End
   Begin MSAdodcLib.Adodc DatFilial 
      Height          =   375
      Left            =   120
      Top             =   6600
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
      Caption         =   "Adodc2"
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
Attribute VB_Name = "FrmRelNotasFiscaisFiscalizacao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim XLT_FILTROEMPRESA As String

Private Sub CmdCancelar_Click()
    Unload Me
End Sub

Private Sub cmdExport_Click()
    Dim oExcel As Object
    Dim oBook As Object
    Dim oSheet As Object

    Dim XLT_EMPRESASSELECIONADAS As String
    Dim XLT_FILTRO As String
    Dim XLO_SUBRELATORIO As ADODB.Recordset

    FrmRelNotasFiscaisFiscalizacao.MousePointer = vbHourglass
    XGT_CONJUNCAO = ""
    XGT_SELECAO = ""
              
    'Período
    If OptCompetencia.Value = True Then
        If (Not IsNull(dtPInicio.Value)) And (Not IsNull(dtPFim.Value)) Then
             XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
             "ConsFATSFiscalizacao.ENTRADA >= " & FunNuloData(dtPInicio.Value, NomeSgbd) & _
             " AND ConsFATSFiscalizacao.ENTRADA <= " & FunNuloData(dtPFim.Value, NomeSgbd)
            XGT_CONJUNCAO = " AND "
        ElseIf (Not IsNull(dtPInicio.Value) And IsNull(dtPFim.Value)) Then
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
             "ConsFATSFiscalizacao.ENTRADA >= " & FunNuloData(dtPInicio.Value, NomeSgbd)
            XGT_CONJUNCAO = " AND "
        ElseIf (IsNull(dtPInicio.Value)) And (Not IsNull(dtPFim.Value)) Then
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
             "ConsFATSFiscalizacao.ENTRADA <= " & FunNuloData(dtPFim.Value, NomeSgbd)
            XGT_CONJUNCAO = " AND "
        End If
    Else
        If (Not IsNull(dtPInicio.Value)) And (Not IsNull(dtPFim.Value)) Then
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
             "ConsFATSFiscalizacao.PAGAMENTO >= " & FunNuloData(dtPInicio.Value, NomeSgbd) & _
             " AND ConsFATSFiscalizacao.PAGAMENTO <= " & FunNuloData(dtPFim.Value, NomeSgbd)
            XGT_CONJUNCAO = " AND "
        ElseIf (Not IsNull(dtPInicio.Value) And IsNull(dtPFim.Value)) Then
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
             "ConsFATSFiscalizacao.PAGAMENTO >= " & FunNuloData(dtPInicio.Value, NomeSgbd)
            XGT_CONJUNCAO = " AND "
        ElseIf (IsNull(dtPInicio.Value)) And (Not IsNull(dtPFim.Value)) Then
            XGT_CONJUNCAO = " AND "
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
             "ConsFATSFiscalizacao.PAGAMENTO <= " & FunNuloData(dtPFim.Value, NomeSgbd)
            XGT_CONJUNCAO = " AND "
        End If
    End If
    
    'Status
    If (ChkCompromissado.Value = 1 And ChkRealizado.Value = 1 And ChkCancelado.Value = 1) Or (ChkCompromissado.Value = 0 And ChkRealizado.Value = 0 And ChkCancelado.Value = 0) Then
        XLT_FILTRO = "'R','C', 'X', 'X4', 'X5', 'Z', 'X8'"
        
    ElseIf ChkCompromissado.Value = 1 And ChkRealizado = 1 And ChkCancelado = 0 Then
        XLT_FILTRO = "'C', 'R'"

    ElseIf ChkCompromissado.Value = 1 And ChkCancelado.Value = 1 And ChkRealizado.Value = 0 Then
        XLT_FILTRO = "'C','X', 'X4', 'X5', 'Z', 'X8'"

    ElseIf ChkRealizado.Value = 1 And ChkCancelado.Value = 1 And ChkCompromissado.Value = 0 Then
        XLT_FILTRO = "'R','X', 'X4', 'X5', 'Z', 'X8'"

    ElseIf ChkCompromissado.Value = 1 And ChkRealizado = 0 And ChkCancelado = 0 Then
        XLT_FILTRO = "'C'"

    ElseIf ChkRealizado = 1 And ChkCompromissado.Value = 0 And ChkCancelado = 0 Then
        XLT_FILTRO = "'R'"

    ElseIf ChkCancelado.Value = 1 And ChkCompromissado.Value = 0 And ChkRealizado = 0 Then
        XLT_FILTRO = "'X', 'X4', 'X5', 'Z', 'X8'"
    End If
            
    XGT_CONJUNCAO = " AND "
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFATSFiscalizacao.STATUS in (" & XLT_FILTRO & ")"
    
    'CNPJ
    If Len(Trim(Replace(Replace(Replace(Replace(TxtCnpj.Text, ".", ""), "/", ""), "-", ""), "_", ""))) > 0 Then
        
        XGT_CONJUNCAO = " AND "
        
        If Len(Trim(Replace(Replace(Replace(Replace(TxtCnpj.Text, ".", ""), "/", ""), "-", ""), "_", ""))) = 14 Then
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFATSFiscalizacao.CGCCPF like '%" & TxtCnpj.Text & "%'"
        Else
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFATSFiscalizacao.CGCCPF like '%" & Mid(TxtCnpj.Text, 1, InStr(1, TxtCnpj.Text, "_") - 1) & "%'"
        End If
        
    End If
    
    If Trim$(CboFilial.Text) <> "" Then
        XGT_CONJUNCAO = " AND "
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "  IDFILIAL = '" & Trim$(CboFilial.BoundText) & "'"
    End If
    
    'Filtra a empresa Ativa
    XLT_EMPRESASSELECIONADAS = BuscaEmpresasSelecionadas
    XGT_CONJUNCAO = " AND "
    XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + "ConsFATSFiscalizacao.EMPRESA IN (" & XLT_EMPRESASSELECIONADAS & ")"
    
    'Ordenação
    If OptCompetencia.Value = True Then
        XGT_SELECAO = XGT_SELECAO + " ORDER BY ENTRADA, DOCUMENTO, CGCCPF"
    Else
        XGT_SELECAO = XGT_SELECAO + " ORDER BY PAGAMENTO, DOCUMENTO, CGCCPF"
    End If

    Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFATSFiscalizacao WHERE " & XGT_SELECAO)

    If XGO_RSRELATORIO.EOF Then
          MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
          FrmRelNotasFiscaisFiscalizacao.MousePointer = vbDefault
       Exit Sub
    End If
    
    Dim sLine As String
    Dim tmpFile As String
    Dim outFile As String
    Dim i As Integer
    
    DlgExportar.DialogTitle = "Salvar arquivo"
    DlgExportar.Filter = "Arquivo CSV (*.csv)|*.csv"
    DlgExportar.FilterIndex = 1
    DlgExportar.Flags = cdlOFNHideReadOnly + cdlOFNOverwritePrompt + cdlOFNPathMustExist
    DlgExportar.CancelError = True

    On Error Resume Next

    DlgExportar.ShowSave
    
    If Err Then
        Exit Sub
    End If
    
    outFile = DlgExportar.FileName
    tmpFile = outFile & ".tmp"
 
    Close tmpFile
    
    Open outFile For Output As #1
 
    For i = 0 To XGO_RSRELATORIO.RecordCount - 1
        If i = 0 Then
            Print #1, _
                Chr(34) & "NOTA FISCAL" & Chr(34) & ";" & _
                Chr(34) & "FILIAL" & Chr(34) & ";" & _
                Chr(34) & "DT. EMISSÃO" & Chr(34) & ";" & _
                Chr(34) & "DT. PAGTO." & Chr(34) & ";" & _
                Chr(34) & "TRIMESTRE" & Chr(34) & ";" & _
                Chr(34) & "CLIENTES" & Chr(34) & ";" & _
                Chr(34) & "Nº CONTRATO" & Chr(34) & ";" & _
                Chr(34) & "VLR. BRUTO" & Chr(34) & ";" & _
                Chr(34) & "PIS" & Chr(34) & ";" & _
                Chr(34) & "COFINS" & Chr(34) & ";" & _
                Chr(34) & "CSLL" & Chr(34) & ";" & _
                Chr(34) & "IRPJ" & Chr(34) & ";" & _
                Chr(34) & "INSS" & Chr(34) & ";" & _
                Chr(34) & "ISS" & Chr(34) & ";" & _
                Chr(34) & "OUTROS DESCONTOS" & Chr(34) & ";" & _
                Chr(34) & "TOTAL RETIDO" & Chr(34) & ";" & _
                Chr(34) & "VLR. LÍQUIDO" & Chr(34) & ";"
        End If
        Print #1, _
            XGO_RSRELATORIO!DOCUMENTO & ";" & _
            XGO_RSRELATORIO!FILIAL & ";" & _
            XGO_RSRELATORIO!EMISSAO & ";" & _
            XGO_RSRELATORIO!PAGAMENTO & ";" & _
            XGO_RSRELATORIO!TRIMESTRE & ";" & _
            XGO_RSRELATORIO!CLIENTE & ";" & _
            XGO_RSRELATORIO!CONTRATO & ";" & _
            XGO_RSRELATORIO!VALOR_BRUTO & ";" & _
            XGO_RSRELATORIO!PIS & ";" & _
            XGO_RSRELATORIO!COFINS & ";" & _
            XGO_RSRELATORIO!CSLL & ";" & _
            XGO_RSRELATORIO!IRRF & ";" & _
            XGO_RSRELATORIO!INSS & ";" & _
            XGO_RSRELATORIO!ISS & ";" & _
            XGO_RSRELATORIO!DESCONTOS_TOTAIS - XGO_RSRELATORIO!PIS + XGO_RSRELATORIO!COFINS + XGO_RSRELATORIO!CSLL + XGO_RSRELATORIO!IRRF + XGO_RSRELATORIO!INSS + XGO_RSRELATORIO!ISS & ";" & _
            XGO_RSRELATORIO!PIS + XGO_RSRELATORIO!COFINS + XGO_RSRELATORIO!CSLL + XGO_RSRELATORIO!IRRF + XGO_RSRELATORIO!INSS + XGO_RSRELATORIO!ISS & ";" & _
            XGO_RSRELATORIO!VALOR_BRUTO - (XGO_RSRELATORIO!PIS + XGO_RSRELATORIO!COFINS + XGO_RSRELATORIO!CSLL + XGO_RSRELATORIO!IRRF + XGO_RSRELATORIO!INSS + XGO_RSRELATORIO!ISS) & ";"
            
            XGO_RSRELATORIO.MoveNext
    Next
 
    Close #1
 
    Kill tmpFile
          
    Screen.MousePointer = vbDefault
    
    MsgBox "Total exportado: " & XGO_RSRELATORIO.RecordCount & " registros", vbInformation, "Informação"

    'Start a new workbook in Excel
'    Set oExcel = CreateObject("Excel.Application")
'    Set oBook = oExcel.Workbooks.Add
'
'    Set oSheet = oBook.Worksheets(1)
'    oSheet.Range("A1:Q1").Value = Array("NOTA FISCAL", "FILIAL", "EMISSÃO", "PAGTO.", "TRIMESTRE", "CLIENTE", "CONTRATO", "VALOR", "PIS", "COFINS", "CSLL", "IRPJ", "INSS", "ISS", "OUTROS DESCONTOS", "TOTAL RETIDO", "LÍQUIDO")
'    oSheet.Range("A1:Q1").Font.Bold = True
'
'    Dim i, x As Integer
'
'    For i = 0 To XGO_RSRELATORIO.RecordCount
'         If Not XGO_RSRELATORIO.EOF Then
'
'            oSheet.Range("A" & 2 + i).Value = XGO_RSRELATORIO!DOCUMENTO
'            oSheet.Range("B" & 2 + i).Value = XGO_RSRELATORIO!FILIAL
'            oSheet.Range("C" & 2 + i).Value = XGO_RSRELATORIO!EMISSAO
'            oSheet.Range("D" & 2 + i).Value = XGO_RSRELATORIO!PAGAMENTO
'            oSheet.Range("E" & 2 + i).Value = XGO_RSRELATORIO!TRIMESTRE
'            oSheet.Range("F" & 2 + i).Value = XGO_RSRELATORIO!CLIENTE
'            oSheet.Range("G" & 2 + i).Value = XGO_RSRELATORIO!CONTRATO
'            oSheet.Range("H" & 2 + i).Value = XGO_RSRELATORIO!VALOR_BRUTO
'            oSheet.Range("I" & 2 + i).Value = XGO_RSRELATORIO!PIS
'            oSheet.Range("J" & 2 + i).Value = XGO_RSRELATORIO!COFINS
'            oSheet.Range("K" & 2 + i).Value = XGO_RSRELATORIO!CSLL
'            oSheet.Range("L" & 2 + i).Value = XGO_RSRELATORIO!IRRF
'            oSheet.Range("M" & 2 + i).Value = XGO_RSRELATORIO!INSS
'            oSheet.Range("N" & 2 + i).Value = XGO_RSRELATORIO!ISS
'            oSheet.Range("O" & 2 + i).Value = XGO_RSRELATORIO!OUTROS_DESCONTOS
'            oSheet.Range("P" & 2 + i).Value = XGO_RSRELATORIO!TOTAL_RETIDO
'            oSheet.Range("Q" & 2 + i).Value = XGO_RSRELATORIO!LIQUIDO
'
'            XGO_RSRELATORIO.MoveNext
'        End If
'    Next i
'
'    If XGO_RSRELATORIO.RecordCount > 0 Then
'        oSheet.Range("A:Q").Columns.AutoFit
'        oSheet.Range("A1:Q1").Interior.Color = RGB(198, 224, 180)
'        oSheet.Range("A1:Q1").Font.Bold = True
'
'        oSheet.Range("A1:Q" & 2 + (i - 1)).Borders(xlEdgeLeft).LineStyle = xlContinuous
'        oSheet.Range("A1:Q" & 2 + (i - 1)).Borders(xlEdgeLeft).Weight = xlThin
'        oSheet.Range("A1:Q" & 2 + (i - 1)).Borders(xlEdgeRight).LineStyle = xlContinuous
'        oSheet.Range("A1:Q" & 2 + (i - 1)).Borders(xlEdgeRight).Weight = xlThin
'        oSheet.Range("A1:Q" & 2 + (i - 1)).Borders(xlEdgeTop).LineStyle = xlContinuous
'        oSheet.Range("A1:Q" & 2 + (i - 1)).Borders(xlEdgeTop).Weight = xlThin
'        oSheet.Range("A1:Q" & 2 + (i - 1)).Borders(xlEdgeBottom).LineStyle = xlContinuous
'        oSheet.Range("A1:Q" & 2 + (i - 1)).Borders(xlEdgeBottom).Weight = xlThin
'        oSheet.Range("A1:Q" & 2 + (i - 1)).Borders(xlInsideVertical).LineStyle = xlContinuous
'        oSheet.Range("A1:Q" & 2 + (i - 1)).Borders(xlInsideVertical).Weight = xlThin
'        oSheet.Range("A1:Q" & 2 + (i - 1)).Borders(xlInsideHorizontal).LineStyle = xlContinuous
'        oSheet.Range("A1:Q" & 2 + (i - 1)).Borders(xlInsideHorizontal).Weight = xlThin
'
'        oSheet.Range("A" & 2 + (i - 1)).Value = "TOTAL"
'
'        oSheet.Range("H" & 2 + (i - 1)).FormulaLocal = "=SOMA(H2:H" & i & ")"
'        oSheet.Range("I" & 2 + (i - 1)).FormulaLocal = "=SOMA(I2:I" & i & ")"
'        oSheet.Range("J" & 2 + (i - 1)).FormulaLocal = "=SOMA(J2:J" & i & ")"
'        oSheet.Range("K" & 2 + (i - 1)).FormulaLocal = "=SOMA(K2:K" & i & ")"
'        oSheet.Range("L" & 2 + (i - 1)).FormulaLocal = "=SOMA(L2:L" & i & ")"
'        oSheet.Range("M" & 2 + (i - 1)).FormulaLocal = "=SOMA(M2:M" & i & ")"
'        oSheet.Range("N" & 2 + (i - 1)).FormulaLocal = "=SOMA(N2:N" & i & ")"
'        oSheet.Range("O" & 2 + (i - 1)).FormulaLocal = "=SOMA(O2:O" & i & ")"
'        oSheet.Range("P" & 2 + (i - 1)).FormulaLocal = "=SOMA(P2:P" & i & ")"
'        oSheet.Range("Q" & 2 + (i - 1)).FormulaLocal = "=SOMA(Q2:Q" & i & ")"
'
'        oSheet.Range("C2:D" & 2 + (i - 1)).NumberFormat = "dd/MM/yyyy"
'        oSheet.Range("H2:Q" & 2 + (i - 1)).NumberFormat = "#,##0.00_ ;-#,##0.00;_-* \0,00_-"
'        oSheet.Range("A" & 2 + (i - 1) & ":Q" & 2 + (i - 1)).Font.Bold = True
'
'        oBook.SaveAs "C:\Notas_Fiscalização_" & Format(dtPInicio.Value, "dd-MM-yyyy") & "_" & Format(dtPFim.Value, "dd-MM-yyyy") & ".xlsx"
'        oExcel.Quit
'        MsgBox CStr(XGO_RSRELATORIO.RecordCount) + " registro(s) exportados(s) com sucesso.", vbInformation, "INFORMAÇÃO"
'    Else
'        MsgBox "Não houve exportação de registros.", vbInformation, "INFORMAÇÃO"
'    End If
    
    FrmRelNotasFiscaisFiscalizacao.MousePointer = Default
End Sub

Private Sub CmdImprimir_Click()
    Dim FiltroCR As String
    Dim FiltroStatus As String  'Armazenar filtro do status p/ relatório
    Dim FiltroPeriodo As String
    Dim XLT_FILTROCNPJ As String
    Dim XLT_FILTRO As String
    Dim XLT_STATUS As String
    Dim XLT_EMPRESASSELECIONADAS As String
    Dim XLO_SUBRELATORIO As ADODB.Recordset

    FrmRelNotasFiscaisFiscalizacao.MousePointer = vbHourglass
    XGT_CONJUNCAO = ""
    XGT_SELECAO = ""
    XGT_SELECAO = "focl_tx_Classe = 'C' AND ConsFATSFaturamentoFiscalizacao.tido_tx_sigla = 'NFFS' "
          
    'Período
    If OptCompetencia.Value = True Then
        If (Not IsNull(dtPInicio.Value)) And (Not IsNull(dtPFim.Value)) Then
            XGT_CONJUNCAO = " AND "
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
             "ConsFATSFaturamentoFiscalizacao.nofi_dt_entrada >= " & FunNuloData(dtPInicio.Value, NomeSgbd) & _
             " AND ConsFATSFaturamentoFiscalizacao.nofi_dt_entrada <= " & FunNuloData(dtPFim.Value, NomeSgbd)
            XGT_CONJUNCAO = " AND "
            FiltroPeriodo = "Comp.: " & Format$(dtPInicio.Value, "dd/mm/yy") & " a " & Format$(dtPFim.Value, "dd/mm/yy")
        ElseIf (Not IsNull(dtPInicio.Value) And IsNull(dtPFim.Value)) Then
            XGT_CONJUNCAO = " AND "
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
             "ConsFATSFaturamentoFiscalizacao.nofi_dt_entrada >= " & FunNuloData(dtPInicio.Value, NomeSgbd)
            XGT_CONJUNCAO = " AND "
            FiltroPeriodo = "Comp.: A partir de " & Format$(dtPInicio.Value, "dd/mm/yy")
        ElseIf (IsNull(dtPInicio.Value)) And (Not IsNull(dtPFim.Value)) Then
            XGT_CONJUNCAO = " AND "
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
             "ConsFATSFaturamentoFiscalizacao.nofi_dt_entrada <= " & FunNuloData(dtPFim.Value, NomeSgbd)
            XGT_CONJUNCAO = " AND "
            FiltroPeriodo = "Comp.: Até " & Format$(dtPFim.Value, "dd/mm/yy")
        Else
            FiltroPeriodo = "Comp.: Geral"
        End If
    
'    ElseIf OptCaixa.Value = True Then
    Else
        If (Not IsNull(dtPInicio.Value)) And (Not IsNull(dtPFim.Value)) Then
            XGT_CONJUNCAO = " AND "
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
             "ConsFATSFaturamentoFiscalizacao.dupl_dt_PagRec >= " & FunNuloData(dtPInicio.Value, NomeSgbd) & _
             " AND ConsFATSFaturamentoFiscalizacao.dupl_dt_PagRec <= " & FunNuloData(dtPFim.Value, NomeSgbd)
            XGT_CONJUNCAO = " AND "
            FiltroPeriodo = "Pagto.: " & Format$(dtPInicio.Value, "dd/mm/yy") & " a " & Format$(dtPFim.Value, "dd/mm/yy")
        ElseIf (Not IsNull(dtPInicio.Value) And IsNull(dtPFim.Value)) Then
            XGT_CONJUNCAO = " AND "
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
             "ConsFATSFaturamentoFiscalizacao.dupl_dt_PagRec >= " & FunNuloData(dtPInicio.Value, NomeSgbd)
            XGT_CONJUNCAO = " AND "
            FiltroPeriodo = "Pagto.: A partir de " & Format$(dtPInicio.Value, "dd/mm/yy")
        ElseIf (IsNull(dtPInicio.Value)) And (Not IsNull(dtPFim.Value)) Then
            XGT_CONJUNCAO = " AND "
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
             "ConsFATSFaturamentoFiscalizacao.dupl_dt_PagRec <= " & FunNuloData(dtPFim.Value, NomeSgbd)
            XGT_CONJUNCAO = " AND "
            FiltroPeriodo = "Pagto.: Até " & Format$(dtPFim.Value, "dd/mm/yy")
        Else
            FiltroPeriodo = "Pagto.: Geral"
        End If
    
    End If
    'Filipe Roger: Correções 01/03/2016
    'Status
    If (ChkCompromissado.Value = 1 And ChkRealizado.Value = 1 And ChkCancelado.Value = 1) Or (ChkCompromissado.Value = 0 And ChkRealizado.Value = 0 And ChkCancelado.Value = 0) Then
        XLT_FILTRO = "'R','C', 'X', 'X4', 'X5', 'Z', 'X8'"
        FiltroStatus = "Status: Compromissado, Realizado e Cancelado"

    ElseIf ChkCompromissado.Value = 1 And ChkRealizado = 1 And ChkCancelado = 0 Then
        XLT_FILTRO = "'C', 'R'"
        FiltroStatus = "Status: Compromissado e Realizado"

    ElseIf ChkCompromissado.Value = 1 And ChkCancelado.Value = 1 And ChkRealizado.Value = 0 Then
        XLT_FILTRO = "'C','X', 'X4', 'X5', 'Z', 'X8'"
        FiltroStatus = "Status: Compromissado e Cancelado"

    ElseIf ChkRealizado.Value = 1 And ChkCancelado.Value = 1 And ChkCompromissado.Value = 0 Then
        XLT_FILTRO = "'R','X', 'X4', 'X5', 'Z', 'X8'"
        FiltroStatus = "Status: Realizado e Cancelado"

    ElseIf ChkCompromissado.Value = 1 And ChkRealizado = 0 And ChkCancelado = 0 Then
        XLT_FILTRO = "'C'"
        FiltroStatus = "Status: Compromissado"

    ElseIf ChkRealizado = 1 And ChkCompromissado.Value = 0 And ChkCancelado = 0 Then
        XLT_FILTRO = "'R'"
        FiltroStatus = "Status: Realizado"

    'Filipe Roger: Inclusão do Checkbox Cancelado 25/02/16
    ElseIf ChkCancelado.Value = 1 And ChkCompromissado.Value = 0 And ChkRealizado = 0 Then
        XLT_FILTRO = "'X', 'X4', 'X5', 'Z', 'X8'"
        FiltroStatus = "Status: Cancelado"
    End If
            
    XGT_CONJUNCAO = " AND "
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFATSFaturamentoFiscalizacao.nofi_tx_status in (" & XLT_FILTRO & ")"
    
    'CNPJ
    If Len(Trim(Replace(Replace(Replace(Replace(TxtCnpj.Text, ".", ""), "/", ""), "-", ""), "_", ""))) > 0 Then
        
        XGT_CONJUNCAO = " AND "
        
        If Len(Trim(Replace(Replace(Replace(Replace(TxtCnpj.Text, ".", ""), "/", ""), "-", ""), "_", ""))) = 14 Then
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFATSFaturamentoFiscalizacao.focl_tx_CgcCpf like '%" & TxtCnpj.Text & "%'"
             XLT_FILTROCNPJ = "CNPJ: " & TxtCnpj.Text
        Else
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFATSFaturamentoFiscalizacao.focl_tx_CgcCpf like '%" & Mid(TxtCnpj.Text, 1, InStr(1, TxtCnpj.Text, "_") - 1) & "%'"
             XLT_FILTROCNPJ = "CNPJ: " & Mid(TxtCnpj.Text, 1, InStr(1, TxtCnpj.Text, "_") - 1) & "..."
        End If
    Else
        XLT_FILTROCNPJ = "CNPJ: Geral"
    End If
    
    If Trim$(CboFilial.Text) <> "" Then
        XGT_CONJUNCAO = " AND "
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "  fili_cd_filial = '" & Trim$(CboFilial.BoundText) & "'"
    End If
    
    'Filtra a empresa Ativa
    '----------Alteração: 29/08/2016 - Filipe Roger----------
    XLT_EMPRESASSELECIONADAS = BuscaEmpresasSelecionadas
    XGT_CONJUNCAO = " AND "
    XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + "ConsFATSFaturamentoFiscalizacao.empr_cd_empresa IN (" & XLT_EMPRESASSELECIONADAS & ")"
    '--------------------------------------------------------
    'Abre os recordsets e verifica se eles possuem dados
    Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
    
    'Carrega as informações do subreport
    Set XLO_SUBRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFATSFaturamentoObservacoes WHERE nofi_cd_notafiscal IN (SELECT nofi_cd_notafiscal FROM ConsFATSFaturamentoFiscalizacao WHERE " & XGT_SELECAO & ") ORDER BY nofi_nr_documento")

    'Ordenação
    If OptCompetencia.Value = True Then
        XGT_SELECAO = XGT_SELECAO + " ORDER BY nofi_dt_entrada, nofi_nr_documento, focl_tx_CgcCpf"
    Else
        XGT_SELECAO = XGT_SELECAO + " ORDER BY dupl_dt_PagRec, nofi_nr_documento, focl_tx_CgcCpf"
    End If

    Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFATSFaturamentoFiscalizacao WHERE " & XGT_SELECAO)

    If XGO_RSRELATORIO.EOF Then
          MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
          FrmRelNotasFiscaisFiscalizacao.MousePointer = vbDefault
       Exit Sub
    End If

    'Carrega os relatórios
    FrmVisRelatorios.Caption = "Notas Fiscais Fiscalização"

    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelNotasFiscaisFiscalizacao.rpt")

    'Passa o recordset para o relatório
    XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1

    'Ativa os Relatórios
    With XGR_RELATORIO.FormulaFields

      .GetItemByName("CodEmpresa").Text = PCodEmpresa
      .GetItemByName("FiltroStatus").Text = Chr(34) & FiltroStatus & Chr(34)
      .GetItemByName("FiltroCNPJ").Text = Chr(34) + XLT_FILTROCNPJ + Chr(34)
      .GetItemByName("FiltroPeriodo").Text = Chr(34) & FiltroPeriodo & Chr(34)
      
    If CboFilial.Text <> "" Then
        .GetItemByName("FiltroFilial").Text = Chr(34) & "Filial: " & CboFilial.Text & Chr(34)
    Else
        .GetItemByName("FiltroFilial").Text = Chr(34) & "Filial: Geral" & Chr(34)
    End If
    
    '----------Alteração: 29/08/2016 - Filipe Roger----------
    .GetItemByName("FiltroEmpresa").Text = Chr(34) & "Empresas: " & XLT_FILTROEMPRESA & Chr(34)
    '--------------------------------------------------------

    End With

    FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XLO_SUBRELATORIO, "ado"
    FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
    Me.MousePointer = vbDefault
End Sub

Private Sub Form_Load()
       
'----------Alteração: 29/08/2016 - Filipe Roger----------
'subConectarControleDadosNV DatFilial, "SELECT * FROM Filiais WHERE empr_cd_empresa = " & CStr(PCodEmpresa) & "  ORDER BY fili_tx_descricao", Estatico
 CarregaListaEmpresas
 CarregaFiltros (PCodEmpresa)
'--------------------------------------------------------
End Sub

Private Sub CmdLimparFilial_Click()
    CboFilial.BoundText = 0
    CboFilial.Text = ""
End Sub

Private Sub optCaixa_Click()
    If OptCaixa.Value = True Then
        FrmPeriodo.Caption = "Pagamento"
    End If
End Sub

Private Sub OptCompetencia_Click()
    If OptCompetencia.Value = True Then
        FrmPeriodo.Caption = "Competência"
    End If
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
        CboFilial.Enabled = True
        subConectarControleDadosNV DatFilial, "SELECT * FROM Filiais WHERE empr_cd_empresa IN (" & XLT_EMPRESAS & ")  ORDER BY fili_tx_descricao", Estatico
    Else
        CboFilial.Enabled = False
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
    
    CboFilial.Enabled = False
End Sub


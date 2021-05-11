VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelExtratoIssFilial 
   Caption         =   "Extrato ISS Filial"
   ClientHeight    =   10185
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7890
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   10185
   ScaleWidth      =   7890
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame FrmRelFaturamento 
      Height          =   9615
      Left            =   120
      TabIndex        =   2
      Top             =   0
      Width           =   7695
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
         Height          =   1700
         Left            =   120
         TabIndex        =   23
         Top             =   1920
         Width           =   7455
         Begin VB.CheckBox ChkSelecionarEmpresas 
            Caption         =   "Selecionar todas"
            Height          =   255
            Left            =   160
            TabIndex        =   25
            Top             =   240
            Width           =   2415
         End
         Begin VB.ListBox lsbEmpresas 
            Height          =   960
            Left            =   120
            Style           =   1  'Checkbox
            TabIndex        =   24
            Top             =   550
            Width           =   7200
         End
      End
      Begin VB.Frame Frame1 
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
         Top             =   1080
         Width           =   7455
         Begin MSComCtl2.DTPicker dtpFimEmissao 
            Height          =   315
            Left            =   4800
            TabIndex        =   19
            Top             =   240
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   12255233
            CurrentDate     =   37459
         End
         Begin MSComCtl2.DTPicker dtpInicioEmissao 
            Height          =   315
            Left            =   1920
            TabIndex        =   20
            Top             =   240
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   12255233
            CurrentDate     =   37459
         End
         Begin VB.Label Label3 
            Caption         =   "Fim:"
            Height          =   255
            Left            =   4320
            TabIndex        =   22
            Top             =   240
            Width           =   615
         End
         Begin VB.Label Label2 
            Caption         =   "Início:"
            Height          =   255
            Left            =   1320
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
         TabIndex        =   10
         Top             =   240
         Width           =   7455
         Begin MSComCtl2.DTPicker dtPFim 
            Height          =   315
            Left            =   4800
            TabIndex        =   11
            Top             =   240
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   12255233
            CurrentDate     =   37459
         End
         Begin MSComCtl2.DTPicker dtPInicio 
            Height          =   315
            Left            =   1920
            TabIndex        =   12
            Top             =   240
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   12255233
            CurrentDate     =   37459
         End
         Begin VB.Label LblDtInicio 
            Caption         =   "Início:"
            Height          =   255
            Left            =   1320
            TabIndex        =   14
            Top             =   240
            Width           =   615
         End
         Begin VB.Label LblDtFim 
            Caption         =   "Fim:"
            Height          =   255
            Left            =   4320
            TabIndex        =   13
            Top             =   240
            Width           =   615
         End
      End
      Begin VB.CommandButton CmdLimparTodos 
         Caption         =   "Limpar Todos"
         Height          =   375
         Left            =   1500
         TabIndex        =   9
         Top             =   9120
         Width           =   1275
      End
      Begin VB.CommandButton CmdMarcarTodos 
         Caption         =   "Marcar Todos"
         Height          =   375
         Left            =   120
         TabIndex        =   8
         Top             =   9120
         Width           =   1275
      End
      Begin VB.ListBox lsbCR 
         Height          =   3885
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   6
         Top             =   5160
         Width           =   7455
      End
      Begin Threed.SSCommand CmdLimparIdentif 
         Height          =   315
         Left            =   7200
         TabIndex        =   3
         Top             =   3915
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   556
         _StockProps     =   78
         MouseIcon       =   "FrmRelExtratoIssFilial.frx":0000
         Picture         =   "FrmRelExtratoIssFilial.frx":0452
      End
      Begin MSDataListLib.DataCombo CboIdentificador 
         Bindings        =   "FrmRelExtratoIssFilial.frx":0564
         Height          =   315
         Left            =   1440
         TabIndex        =   4
         Top             =   3915
         Width           =   5760
         _ExtentX        =   10160
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "iden_tx_descricao"
         BoundColumn     =   "iden_cd_Projeto"
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSAdodcLib.Adodc DatCR 
         Height          =   330
         Left            =   4560
         Top             =   9120
         Visible         =   0   'False
         Width           =   1995
         _ExtentX        =   3519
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
         Caption         =   "DatCR"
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
      Begin MSDataListLib.DataCombo CboFilial 
         Bindings        =   "FrmRelExtratoIssFilial.frx":0583
         DataSource      =   "DatFilial"
         Height          =   315
         Left            =   1440
         TabIndex        =   16
         Top             =   4425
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
         Left            =   7200
         TabIndex        =   17
         Top             =   4425
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   582
         _StockProps     =   78
         MouseIcon       =   "FrmRelExtratoIssFilial.frx":059B
         Picture         =   "FrmRelExtratoIssFilial.frx":09ED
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
         Left            =   795
         TabIndex        =   15
         Top             =   4425
         Width           =   495
      End
      Begin VB.Label Label5 
         Caption         =   "Centro de Resultado:"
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
         TabIndex        =   7
         Top             =   4920
         Width           =   2415
      End
      Begin VB.Label Label4 
         Caption         =   "Identificador:"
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
         Left            =   120
         TabIndex        =   5
         Top             =   3915
         Width           =   1095
      End
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "&Imprimir"
      Height          =   375
      Left            =   5160
      TabIndex        =   1
      Top             =   9720
      Width           =   1275
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   6540
      TabIndex        =   0
      Top             =   9720
      Width           =   1275
   End
   Begin MSAdodcLib.Adodc DatPcr 
      Height          =   375
      Left            =   3480
      Top             =   10320
      Visible         =   0   'False
      Width           =   1455
      _ExtentX        =   2566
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
      Height          =   330
      Left            =   480
      Top             =   10440
      Visible         =   0   'False
      Width           =   2415
      _ExtentX        =   4260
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
      Caption         =   ""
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
   Begin MSAdodcLib.Adodc DatFilial 
      Height          =   375
      Left            =   2880
      Top             =   10440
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
Attribute VB_Name = "FrmRelExtratoIssFilial"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim XLT_FILTROEMPRESA As String

Private Sub CboFilial_Change()
    Dim ResCR As ADODB.Recordset
    Dim XLI_I As Integer
    
    If CboFilial.Text <> "" Then
        
        'Busca os Centroa de Resultados para a filial selecionada
        SubQOpenRecordset ResCR, "SELECT cere_cd_estruturado FROM CentroResultados WHERE fili_cd_filial = '" & CboFilial.BoundText & "'", Dinamico
        
        'Remover seleções
        If lsbCR.SelCount > 0 Then
            DatCR.Recordset.MoveFirst
            For XLI_I = 0 To lsbCR.ListCount - 1
                lsbCR.Selected(XLI_I) = False
            Next XLI_I
        End If
        
        If Not ResCR.EOF Then
            
            ResCR.MoveFirst
    
            While Not ResCR.EOF
    
                DatCR.Recordset.MoveFirst
                For XLI_I = 0 To lsbCR.ListCount - 1
                       
                    'Seleciona os Centros de Resultados da Filial
                    If ResCR!cere_cd_Estruturado = RTrim(LTrim(Split(lsbCR.List(XLI_I), "-")(0))) Then
                         lsbCR.Selected(XLI_I) = True
                    End If
    
                Next XLI_I
              
              ResCR.MoveNext
              
            Wend
        
        End If
    
        ResCR.Close
        
    End If
    
End Sub

Private Sub CmdCancelar_Click()
    Unload Me
End Sub

Private Sub CmdImprimir_Click()
  Dim FiltroCR As String
  Dim FiltroStatus As String  'Armazenar filtro do status p/ relatório
  Dim FiltroPeriodo As String
  Dim FiltroPeriodoPagamento As String
  Dim FiltroIdentificador As String
  Dim XLI_STATUS As Integer
  Dim XLT_FILTRO As String
  Dim XLT_STATUS As String
  Dim XLT_CR As String
  Dim XLI_I As Integer
  Dim XGO_RSEXTRATOISS As ADODB.Recordset
  Dim XLT_EMPRESASSELECIONADAS As String
    
    
  FrmRelExtratoIssFilial.MousePointer = vbHourglass
  XGT_CONJUNCAO = ""
  XGT_SELECAO = ""
  XGT_SELECAO = "focl_tx_Classe = 'C' AND tido_tx_sigla = 'NFFS' "
    
   
    DatCR.Recordset.MoveFirst
    For XLI_I = 0 To lsbCR.ListCount - 1
        If lsbCR.Selected(XLI_I) Then
              XLT_CR = XLT_CR & RTrim(LTrim(Split(lsbCR.List(XLI_I), "-")(0))) & "','"
              FiltroCR = FiltroCR & RTrim(LTrim(Split(lsbCR.List(XLI_I), "-")(0))) & ", "
              If lsbCR.SelCount = 1 Then
                 DatCR.Recordset.Move (XLI_I)
              End If
        End If
            
    Next XLI_I
 
    If (XLT_CR <> "") Then
        XLT_CR = Mid(XLT_CR, 1, Len(XLT_CR) - 2)
        FiltroCR = Mid(FiltroCR, 1, Len(FiltroCR) - 2)
        XGT_CONJUNCAO = " AND "
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "cere_cd_Estruturado IN ('" & XLT_CR & ")"
    Else
        FiltroCR = "Geral"
    End If

    If Trim$(CboIdentificador.Text) <> "" Then
        XGT_CONJUNCAO = " AND "
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "  iden_cd_projeto = '" & Trim$(CboIdentificador.BoundText) & "'"
        FiltroIdentificador = "Identificador: " & Trim$(CboIdentificador.Text)
    Else
        FiltroIdentificador = "Identificador: Geral"
    End If
    
    If Trim$(CboFilial.Text) <> "" Then
        XGT_CONJUNCAO = " AND "
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "  fili_cd_filial = '" & Trim$(CboFilial.BoundText) & "'"
    End If
    
  'Período
  If (Not IsNull(dtPInicio.Value)) And (Not IsNull(dtPFim.Value)) Then
     XGT_CONJUNCAO = " AND "
     XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
       "nofi_dt_entrada >= " & FunNuloData(dtPInicio.Value, NomeSgbd) & _
       " AND nofi_dt_entrada <= " & FunNuloData(dtPFim.Value, NomeSgbd)
            
      XGT_CONJUNCAO = " AND "
      FiltroPeriodo = "Comp.: " & Format$(dtPInicio.Value, "dd/mm/yy") & " a " & Format$(dtPFim.Value, "dd/mm/yy")
  ElseIf (Not IsNull(dtPInicio.Value) And IsNull(dtPFim.Value)) Then
      XGT_CONJUNCAO = " AND "
      XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
       "nofi_dt_entrada >= " & FunNuloData(dtPInicio.Value, NomeSgbd)
      XGT_CONJUNCAO = " AND "
      FiltroPeriodo = "Comp.: A partir de " & Format$(dtPInicio.Value, "dd/mm/yy")
  ElseIf (IsNull(dtPInicio.Value)) And (Not IsNull(dtPFim.Value)) Then
      XGT_CONJUNCAO = " AND "
      XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
       "nofi_dt_entrada <= " & FunNuloData(dtPFim.Value, NomeSgbd)
      XGT_CONJUNCAO = " AND "
      FiltroPeriodo = "Comp.: Até " & Format$(dtPFim.Value, "dd/mm/yy")
 ElseIf IsNull(dtpInicioEmissao.Value) And IsNull(dtpFimEmissao.Value) Then
      FiltroPeriodo = "Comp.: Geral"
  End If
  
  'Período Emissão
  If (Not IsNull(dtpInicioEmissao.Value)) And (Not IsNull(dtpFimEmissao.Value)) Then
     XGT_CONJUNCAO = " AND "
     XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
       "nofi_dt_emissao >= " & FunNuloData(dtpInicioEmissao.Value, NomeSgbd) & _
       " AND nofi_dt_emissao <= " & FunNuloData(dtpFimEmissao.Value, NomeSgbd)
      XGT_CONJUNCAO = " AND "
      FiltroPeriodo = "Emissão: " & Format$(dtpInicioEmissao.Value, "dd/mm/yy") & " a " & Format$(dtpFimEmissao.Value, "dd/mm/yy")
  ElseIf (Not IsNull(dtpInicioEmissao.Value) And IsNull(dtpFimEmissao.Value)) Then
      XGT_CONJUNCAO = " AND "
      XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
       "nofi_dt_emissao >= " & FunNuloData(dtpInicioEmissao.Value, NomeSgbd)
      XGT_CONJUNCAO = " AND "
      FiltroPeriodo = "Emissão: A partir de " & Format$(dtpInicioEmissao.Value, "dd/mm/yy")
  ElseIf (IsNull(dtpInicioEmissao.Value)) And (Not IsNull(dtpFimEmissao.Value)) Then
      XGT_CONJUNCAO = " AND "
      XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
       "nofi_dt_emissao <= " & FunNuloData(dtpFimEmissao.Value, NomeSgbd)
      XGT_CONJUNCAO = " AND "
      FiltroPeriodo = "Emissão: Até " & Format$(dtpFimEmissao.Value, "dd/mm/yy")
  ElseIf IsNull(dtPInicio.Value) And IsNull(dtPFim.Value) Then
      FiltroPeriodo = "Emissão: Geral"
  End If
  
'  Status
    XLI_STATUS = 0
    XLT_FILTRO = ""
    XLT_STATUS = ""
    
    XLI_STATUS = XLI_STATUS + 2
    XLI_STATUS = XLI_STATUS + 4
    
    'Tipo do Status: Realizado
    If (XLI_STATUS And 4) = 4 Then
        XLT_FILTRO = XLT_FILTRO + "'R', "
        XLI_STATUS = XLI_STATUS - 4
        
        If XLI_STATUS = 0 Then
            XLT_STATUS = XLT_STATUS & " e Realizado"
        Else
            XLT_STATUS = XLT_STATUS & ", Realizado"
        End If
    End If
    
    'Tipo do Status: Compromissado
    If (XLI_STATUS And 2) = 2 Then
        XLT_FILTRO = XLT_FILTRO + "'C', "
        XLI_STATUS = XLI_STATUS - 2
        
        If XLI_STATUS = 0 Then
            XLT_STATUS = XLT_STATUS & " e Compromissado"
        Else
            XLT_STATUS = XLT_STATUS & ", Compromissado"
        End If
        
    End If
            
    XLI_STATUS = 0
    
    XLI_STATUS = XLI_STATUS + 2
    XLI_STATUS = XLI_STATUS + 4
            
    If (XLI_STATUS > 0) Then
    
        XLT_STATUS = Mid(XLT_STATUS, 3)
        XLT_FILTRO = Mid(XLT_FILTRO, 1, Len(XLT_FILTRO) - 2)
    
        XGT_CONJUNCAO = " AND "
        
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "nofi_tx_status in (" & XLT_FILTRO & ")"
        FiltroStatus = "Status: " & XLT_STATUS
    Else
        FiltroStatus = "Status: Geral"
    End If
    

  'Filtra a empresa Ativa
  '----------Alteração: 29/08/2016 - Filipe Roger----------
   XLT_EMPRESASSELECIONADAS = BuscaEmpresasSelecionadas
   XGT_CONJUNCAO = " AND "
   XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + "empr_cd_empresa IN (" & XLT_EMPRESASSELECIONADAS & ")"
  '--------------------------------------------------------
  'Abre os recordsets e verifica se eles possuem dados
   Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
 

   'Ordenação
   If Not IsNull(dtPInicio.Value) And Not IsNull(dtPFim.Value) Then
        XGT_SELECAO = XGT_SELECAO + " ORDER BY nofi_dt_entrada, nofi_nr_documento"
   Else
        XGT_SELECAO = XGT_SELECAO + " ORDER BY nofi_dt_emissao, nofi_nr_documento"
   End If
   
   Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT DISTINCT focl_tx_RazaoSocial, nofi_nr_documento, nofi_tx_historico, nofi_tx_status, nofi_vl_valor, focl_cd_FornCli, nofi_nr_fatura, tido_tx_Sigla, " & _
    "nofi_dt_entrada, nofi_dt_emissao, Mes, MesAno, MesEmissao, Ano, deen_vl_valor, focl_tx_Classe, empr_cd_Empresa, focl_tx_Estado, iden_cd_Projeto, nofi_cd_notafiscal, PercISSDevido, iden_tx_descricao, " & _
    "ValorISSDevido, PercISSRetido, ValorISSRetido, PercINSSRetido, ValorINSSRetido, cere_cd_Pcr, cere_cd_Estruturado, cere_tx_Descricao, fili_cd_filial, fili_tx_descricao, cofa_cd_Codigo, cofa_tx_Contrato, cofa_tx_Descricao, LeiISS " & _
    " FROM ConsFATSFaturamentoExtrato WHERE " & XGT_SELECAO)
   
   Set XGO_RSEXTRATOISS = XGO_RSRELATORIO
  
   If XGO_RSRELATORIO.EOF Then
        MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
        FrmRelFaturamento.MousePointer = vbDefault
     Exit Sub
  End If
             
  'Carrega os relatórios
  FrmVisRelatorios.Caption = "Faturamento"
      
  If Not IsNull(dtPInicio.Value) And Not IsNull(dtPFim.Value) Then
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelExtratoISSFilial.rpt")
  Else
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelExtratoISSFilialEmissao.rpt")
  End If
                

  'Passa o recordset para o relatório
  
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
  
  'Ativa os Relatórios
  With XGR_RELATORIO.FormulaFields
    
    .GetItemByName("CodEmpresa").Text = PCodEmpresa
    .GetItemByName("FiltroStatus").Text = Chr(34) & FiltroStatus & Chr(34)
    .GetItemByName("FiltroIdentificador").Text = Chr(34) + FiltroIdentificador + Chr(34)
    .GetItemByName("FiltroPeriodo").Text = Chr(34) & FiltroPeriodo & Chr(34)

    If lsbCR.SelCount = 1 Then
        .GetItemByName("FiltroCR").Text = Chr(34) + "Centro de Resultado: " & FiltroCR & Chr(34)
    End If
    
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
  FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSEXTRATOISS, "ADO"
  FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
  Me.MousePointer = vbDefault
End Sub

Private Sub CmdLimparFilial_Click()
    CboFilial.BoundText = 0
    CboFilial.Text = ""
End Sub

Private Sub CmdMarcarTodos_Click()
    Dim XLI_I As Integer
    For XLI_I = 0 To lsbCR.ListCount - 1
        lsbCR.Selected(XLI_I) = True
    Next XLI_I
End Sub

Private Sub CmdLimparTodos_Click()
    Dim XLI_I As Integer
    For XLI_I = 0 To lsbCR.ListCount - 1
        lsbCR.Selected(XLI_I) = False
    Next XLI_I

End Sub

Private Sub Form_Load()
    
    dtPInicio.Value = CDate("01/" & Format(Now, "MM/yyyy"))
    dtPFim.Value = CDate("01/" & Format(Now, "MM/yyyy"))

    '----------Alteração: 26/08/2016 - Filipe Roger----------
    'subConectarControleDadosNV DatCR, "SELECT cere_cd_pcr, cere_cd_Estruturado, cere_tx_Descricao, cere_cd_estrutsm FROM CentroResultados WHERE cere_tx_Tipo = 'A' AND empr_cd_Empresa = " & PCodEmpresa & " ORDER BY cere_cd_Estruturado", Estatico
    'subConectarControleDadosNV DatFilial, "SELECT * FROM Filiais WHERE empr_cd_empresa = " & CStr(PCodEmpresa) & "  ORDER BY fili_tx_descricao", Estatico
    CarregaListaEmpresas
    CarregaCR (PCodEmpresa)
    CarregaFilial (PCodEmpresa)
    '--------------------------------------------------------
    
    
'    If Not DatCR.Recordset.EOF Then
'
'        DatCR.Recordset.MoveFirst
'        While Not DatCR.Recordset.EOF
'
'          lsbCR.AddItem (DatCR.Recordset("cere_cd_Estruturado") & " - " & DatCR.Recordset("cere_tx_Descricao"))
'
'          DatCR.Recordset.MoveNext
'        Wend
'    End If
    
    subConectarControleDadosNV DatIdentificador, "SELECT * FROM Identificadores ORDER BY iden_tx_descricao", Estatico
    
End Sub

Private Sub CmdLimparIdentif_Click()
 CboIdentificador.Text = ""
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

    CarregaCR (BuscaEmpresasSelecionadas)
    CarregaFilial (BuscaEmpresasSelecionadas)
    
End Sub

Private Sub CarregaCR(XLT_EMPRESAS As String)
    Dim XLI_I As Integer
    Dim XLI_COUNT As Integer
    
     For XLI_I = 0 To lsbEmpresas.ListCount - 1
         If lsbEmpresas.Selected(XLI_I) Then
            XLI_COUNT = XLI_COUNT + 1
         End If
     Next XLI_I
    
    If XLI_COUNT = 1 Then
        subConectarControleDadosNV DatCR, "SELECT cere_cd_pcr, cere_cd_Estruturado, cere_tx_Descricao, cere_cd_estrutsm FROM CentroResultados WHERE cere_tx_Tipo = 'A' AND empr_cd_Empresa IN (" & XLT_EMPRESAS & ") ORDER BY cere_cd_Estruturado", Estatico
        
        lsbCR.Clear
        If Not DatCR.Recordset.EOF Then
            DatCR.Recordset.MoveFirst
            While Not DatCR.Recordset.EOF
                lsbCR.AddItem (DatCR.Recordset("cere_cd_Estruturado") & " - " & DatCR.Recordset("cere_tx_Descricao"))
                DatCR.Recordset.MoveNext
            Wend
        End If
    Else
        lsbCR.Clear
    End If
End Sub

Private Sub CarregaFilial(XLT_EMPRESAS As String)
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
        CboFilial.Enabled = False
        CarregaCR (BuscaEmpresasSelecionadas)
    Else
        ChkSelecionarEmpresas.Caption = "Selecionar todas"
        CboFilial.Enabled = False
        CarregaCR ("0")
    End If
    
End Sub

VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{6FBA474E-43AC-11CE-9A0E-00AA0062BB4C}#1.0#0"; "SYSINFO.OCX"
Begin VB.MDIForm MdiPrincipal 
   BackColor       =   &H00C0C0C0&
   Caption         =   "QualiFats"
   ClientHeight    =   3930
   ClientLeft      =   870
   ClientTop       =   3180
   ClientWidth     =   9480
   Icon            =   "MdiPrincipal.frx":0000
   LinkTopic       =   "MDIForm1"
   LockControls    =   -1  'True
   NegotiateToolbars=   0   'False
   WindowState     =   2  'Maximized
   Begin ComctlLib.Toolbar BarraFerramentas 
      Align           =   1  'Align Top
      Height          =   420
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   9480
      _ExtentX        =   16722
      _ExtentY        =   741
      ButtonWidth     =   635
      ButtonHeight    =   582
      Appearance      =   1
      ImageList       =   "ListaImagens"
      _Version        =   327682
      BeginProperty Buttons {0713E452-850A-101B-AFC0-4210102A8DA7} 
         NumButtons      =   9
         BeginProperty Button1 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
            Style           =   3
            MixedState      =   -1  'True
         EndProperty
         BeginProperty Button2 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "ContaReceber"
            Object.ToolTipText     =   "Contas a Receber"
            Object.Tag             =   ""
            ImageIndex      =   12
         EndProperty
         BeginProperty Button3 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "Duplicatas"
            Object.ToolTipText     =   "Duplicatas"
            Object.Tag             =   ""
            ImageIndex      =   9
         EndProperty
         BeginProperty Button4 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
            Style           =   3
            MixedState      =   -1  'True
         EndProperty
         BeginProperty Button5 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "Impressora"
            Object.ToolTipText     =   "Impressoras"
            Object.Tag             =   ""
            ImageIndex      =   14
         EndProperty
         BeginProperty Button6 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "Calculadora"
            Object.ToolTipText     =   "Calculadora"
            Object.Tag             =   ""
            ImageIndex      =   3
         EndProperty
         BeginProperty Button7 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
            Style           =   3
            MixedState      =   -1  'True
         EndProperty
         BeginProperty Button8 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "Sobre"
            Object.ToolTipText     =   "Sobre"
            Object.Tag             =   ""
            ImageIndex      =   13
         EndProperty
         BeginProperty Button9 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "Sair"
            Object.Tag             =   "Sair"
            ImageIndex      =   15
         EndProperty
      EndProperty
      Begin VB.PictureBox Picture1 
         BorderStyle     =   0  'None
         Height          =   375
         HelpContextID   =   10
         Left            =   6960
         Picture         =   "MdiPrincipal.frx":08D2
         ScaleHeight     =   375
         ScaleWidth      =   1815
         TabIndex        =   5
         Top             =   0
         Width           =   1815
      End
      Begin Threed.SSPanel Label1 
         Height          =   420
         Left            =   8640
         TabIndex        =   4
         Top             =   -30
         Width           =   750
         _Version        =   65536
         _ExtentX        =   1323
         _ExtentY        =   741
         _StockProps     =   15
         Caption         =   "versao"
         BackColor       =   -2147483633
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
      End
      Begin VB.PictureBox p_hlp_indice 
         BorderStyle     =   0  'None
         Height          =   330
         Left            =   5775
         ScaleHeight     =   330
         ScaleWidth      =   390
         TabIndex        =   3
         Top             =   15
         Width           =   390
      End
   End
   Begin ComctlLib.StatusBar BarraStatus 
      Align           =   2  'Align Bottom
      Height          =   300
      Left            =   0
      TabIndex        =   1
      Top             =   3600
      Width           =   9480
      _ExtentX        =   16722
      _ExtentY        =   529
      SimpleText      =   ""
      _Version        =   327682
      BeginProperty Panels {0713E89E-850A-101B-AFC0-4210102A8DA7} 
         NumPanels       =   7
         BeginProperty Panel1 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Object.Width           =   10585
            MinWidth        =   10585
            TextSave        =   ""
            Key             =   ""
            Object.Tag             =   ""
            Object.ToolTipText     =   "Mensagens do Sistema"
         EndProperty
         BeginProperty Panel2 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Object.Width           =   3069
            MinWidth        =   3069
            TextSave        =   ""
            Key             =   ""
            Object.Tag             =   ""
            Object.ToolTipText     =   "Empresa Atual"
         EndProperty
         BeginProperty Panel3 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Alignment       =   1
            Object.Width           =   2822
            MinWidth        =   2822
            TextSave        =   ""
            Key             =   ""
            Object.Tag             =   ""
            Object.ToolTipText     =   "Informações sobre o Banco de Dados"
         EndProperty
         BeginProperty Panel4 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Style           =   1
            Alignment       =   1
            Enabled         =   0   'False
            Object.Width           =   970
            MinWidth        =   970
            TextSave        =   "CAPS"
            Key             =   ""
            Object.Tag             =   ""
            Object.ToolTipText     =   "Caps Lock"
         EndProperty
         BeginProperty Panel5 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Style           =   2
            Alignment       =   1
            Object.Width           =   882
            MinWidth        =   882
            TextSave        =   "NUM"
            Key             =   ""
            Object.Tag             =   ""
            Object.ToolTipText     =   "Num Lock"
         EndProperty
         BeginProperty Panel6 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Style           =   3
            Alignment       =   1
            Enabled         =   0   'False
            Object.Width           =   882
            MinWidth        =   882
            TextSave        =   "INS"
            Key             =   ""
            Object.Tag             =   ""
            Object.ToolTipText     =   "Modo Insert"
         EndProperty
         BeginProperty Panel7 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Object.Width           =   3528
            MinWidth        =   3528
            Key             =   ""
            Object.Tag             =   ""
            Object.ToolTipText     =   "Usuário Atual"
         EndProperty
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin ComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   30
      Left            =   0
      TabIndex        =   0
      Top             =   3900
      Width           =   9480
      _ExtentX        =   16722
      _ExtentY        =   53
      SimpleText      =   ""
      _Version        =   327682
      BeginProperty Panels {0713E89E-850A-101B-AFC0-4210102A8DA7} 
         NumPanels       =   1
         BeginProperty Panel1 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComDlg.CommonDialog CdbImpressora 
      Left            =   150
      Top             =   1950
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin SysInfoLib.SysInfo SysInfo1 
      Left            =   150
      Top             =   630
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
   End
   Begin ComctlLib.ImageList ListaImagens 
      Left            =   165
      Top             =   1290
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   327682
      BeginProperty Images {0713E8C2-850A-101B-AFC0-4210102A8DA7} 
         NumListImages   =   15
         BeginProperty ListImage1 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":1129
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":1443
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":175D
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":1A77
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":1D91
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":20AB
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":23C5
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":26DF
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":29F9
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":2D13
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":2EED
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":3207
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":3521
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":3633
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":3745
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Menu MnuManut 
      Caption         =   "&Manutenção"
      Begin VB.Menu MnuClientes 
         Caption         =   "&Clientes"
         Begin VB.Menu MnuClientesPessoaFisica 
            Caption         =   "Pessoa &Física"
         End
         Begin VB.Menu MnuClientesPessoaJuridica 
            Caption         =   "Pessoa &Juridica"
         End
      End
      Begin VB.Menu MnuCr 
         Caption         =   "C&entros de Custos"
      End
      Begin VB.Menu MnuContas 
         Caption         =   "Plano de C&ontas"
      End
      Begin VB.Menu MnuManutTab 
         Caption         =   "&Tabelas"
         Begin VB.Menu MnuBancos 
            Caption         =   "&Bancos"
         End
         Begin VB.Menu MnuContasCorrente 
            Caption         =   "&Contas Corrente"
         End
         Begin VB.Menu MnuCotacoes 
            Caption         =   "C&otações"
         End
         Begin VB.Menu MnuManContratos 
            Caption         =   "Cont&ratos"
         End
         Begin VB.Menu MnuHistoricos 
            Caption         =   "&Históricos"
         End
         Begin VB.Menu MnuImpostos 
            Caption         =   "&Impostos sobre Faturas (Contas a Receber)"
         End
         Begin VB.Menu MnuIndexadores 
            Caption         =   "In&dexadores"
         End
         Begin VB.Menu MnuTipoDocumentos 
            Caption         =   "&Tipos de Documentos"
         End
         Begin VB.Menu MnuLeisComplementares 
            Caption         =   "&Leis Complementares"
         End
      End
   End
   Begin VB.Menu MnuMovimentacoes 
      Caption         =   "Mo&vimentações"
      Begin VB.Menu MnuMovimentoContasReceber 
         Caption         =   "Contas a &Receber"
      End
      Begin VB.Menu MnuEmissaoBM 
         Caption         =   "Emissão do &BM"
      End
   End
   Begin VB.Menu MnuRel 
      Caption         =   "Consultas/&Relatórios"
      Begin VB.Menu MnuRelRecebRealizar 
         Caption         =   "&Recebimentos"
         Begin VB.Menu MnuRelRecebAnalitico 
            Caption         =   "&Analítico"
         End
         Begin VB.Menu MnuRelRecebSintetico 
            Caption         =   "&Sintético"
         End
      End
      Begin VB.Menu mnuRelResfatura 
         Caption         =   "Resumo de &Faturamento Anual"
         Begin VB.Menu mnuRelResumoFaturam 
            Caption         =   "Resumo por Cliente"
         End
         Begin VB.Menu mnuRelResumoFatAnual 
            Caption         =   "Resumo por Centro de Resultado"
         End
      End
      Begin VB.Menu MnuRelResumoFaturamentoMensal 
         Caption         =   "Resumo de Faturamento &Mensal"
      End
      Begin VB.Menu MnuRelFaturamento 
         Caption         =   "Faturamento"
         Begin VB.Menu MnuRelFaturamentoComp 
            Caption         =   "Base Competência"
         End
         Begin VB.Menu MnuRelFaturamentoCompDescr 
            Caption         =   "Base Competência Descriminado"
         End
         Begin VB.Menu MnuRelFaturamentoCaixa 
            Caption         =   "Base Caixa"
         End
      End
      Begin VB.Menu MnuRelISS 
         Caption         =   "ISS"
      End
      Begin VB.Menu MnuExtratoIssFilial 
         Caption         =   "Extrato de ISS por Filial"
      End
      Begin VB.Menu MnuBoletimMedicao 
         Caption         =   "Boletim de Medição"
      End
      Begin VB.Menu MnuContratosItensLC 
         Caption         =   "&Contratos por Lei Complementar"
      End
      Begin VB.Menu MnuGuiaISSINSS 
         Caption         =   "Controle de Guias de ISS e INSS"
      End
      Begin VB.Menu MnuImpostosRetidosFaturamento 
         Caption         =   "Impostos Retidos sobre o Faturamento"
      End
      Begin VB.Menu MnuInformeRendimentos 
         Caption         =   "Informe de Rendimentos"
      End
      Begin VB.Menu MnuControleFaturamento 
         Caption         =   "Controle de Faturamento"
      End
      Begin VB.Menu MnuNotasFiscaisFiscalizacao 
         Caption         =   "Notas Fiscais Fiscalização"
      End
      Begin VB.Menu mniSeparador 
         Caption         =   "-"
      End
      Begin VB.Menu mniRelacaoContratos 
         Caption         =   "Relação de &Contratos"
      End
      Begin VB.Menu mniStatusContratos 
         Caption         =   "Status dos Contratos"
      End
      Begin VB.Menu MnuNotasCanceladas 
         Caption         =   "Notas Canceladas"
      End
   End
   Begin VB.Menu MnuControle 
      Caption         =   "&Controle"
      Begin VB.Menu MnuControleImpressora 
         Caption         =   "&Configurar Impressora"
      End
      Begin VB.Menu MnuControleSenhas 
         Caption         =   "&Senhas"
      End
      Begin VB.Menu MnuPadEmpresa 
         Caption         =   "&Padrões da Empresa"
      End
      Begin VB.Menu MnuAtiva 
         Caption         =   "&Alterar Empresa Ativa"
      End
      Begin VB.Menu MnuConfigurarBanco 
         Caption         =   "Configura &Banco de Dados"
      End
      Begin VB.Menu Sepz 
         Caption         =   "-"
      End
      Begin VB.Menu MnuAtualizar 
         Caption         =   "A&tualizar QualiFats"
      End
      Begin VB.Menu MNUSEPARA 
         Caption         =   "-"
      End
      Begin VB.Menu mnuConFormularios 
         Caption         =   "Configuração de &Notas Fiscais"
      End
      Begin VB.Menu MnuDefMargens 
         Caption         =   "&Definir Margens da NF"
      End
      Begin VB.Menu MnuConExpDMS 
         Caption         =   "Exportação da DMS"
      End
   End
   Begin VB.Menu MnuJanelas 
      Caption         =   "&Janelas"
      WindowList      =   -1  'True
   End
   Begin VB.Menu MnuFinalizar 
      Caption         =   "&Finalizar"
   End
   Begin VB.Menu MnuAjuda 
      Caption         =   "&Ajuda"
      Visible         =   0   'False
   End
End
Attribute VB_Name = "MdiPrincipal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Declare Function Beep Lib "kernel32" (ByVal dwFreq As Long, ByVal dwDuration As Long) As Long

Option Explicit

Private Sub BarraFerramentas_ButtonClick(ByVal Button As ComctlLib.Button)
    BarraFerramentasPressionada = True
    Select Case Button.Key
    Case "ContaReceber"
        EntSaida = "E"
        Chave = -1
        ChaveD = -1
        ChaveDp = -1
        NFatura = -1
        XInserir = "I"
        FrmNotasFiscais.Show 1
    Case "Duplicatas"
        TelaDuplicatas.Show
        If FunLocalizaJanelasAtivas("TelaDuplicatas") <> -1 Then
            TelaDuplicatas.SetFocus
        End If
    Case "Impressora"
        CdbImpressora.Action = 5
    Case "Calculadora"
        Shell "c:\windows\calc.exe", vbNormalFocus
    Case "Sobre"
        FrmSobre.Show 1
    Case "Sair"
        Unload Me
    End Select
    BarraFerramentasPressionada = False
    MdiPrincipal.MousePointer = vbDefault
    
End Sub

Private Sub MDIForm_Activate()
    
    ' Carrega formulario para entrada da senha do usuário
    If func_cd_operador = 0 Then
       func_cd_operador = 9999
       FrmSenha.Show 1
    End If

End Sub

Private Sub mniRelacaoContratos_Click()
    XFormulario = "RelRelacaoContratos"
    If FunLocalizaJanelasAtivas("RelRelacaoContratos") <> -1 Then Unload FrmRelRelacaoContratos
    FrmRelRelacaoContratos.Show
End Sub

Private Sub mniStatusContratos_Click()
    
    XFormulario = "RelStatusContratos"
    If FunLocalizaJanelasAtivas("RelStatusContratos") <> -1 Then Unload FrmRelStatusContratos
    FrmRelStatusContratos.Show
    
End Sub

Private Sub MnuAtiva_Click()
    FrmMultiEmpresa.Show 1
End Sub

Private Sub MDIForm_Load()
    Dim Diretorio As String 'Diretório onde os sistemas QualiPro estão instalados. Ex: C:\QualiAdmFin
    
    ReDim VetorJanelas(0) As Variant
    
    'Apresenta a versão do sistema ( Executavel )
    MdiPrincipal.Label1.Caption = "R " & Format(App.Major, "#0") & "." & _
    Format(App.Revision, "00")
  
    'TestaProtecao
    XGT_NomeAplic = "ADMFIN"
    XGT_IdAplic = "QUALIADMFIN-NIFMDAILAUQ"
    
    subTestaProtecao XGT_NomeAplic, XGT_IdAplic, XGT_DirPadrao
    If UCase(PCliente) = "COSTA ANDRADE" Then XGB_PQUALICONT = True
    
    XGT_NomeAplic = "QUALIFATS"
    Diretorio = Mid(App.Path, 1, (Len(App.Path) - Len("\QualiFats")))
    
    If FunVerificaVersao = False Then
        Dim res As VbMsgBoxResult
        
        res = MsgBox("Máquina desatualizada! Deseja atualizar o QualiFats nesta máquina?", VbMsgBoxStyle.vbYesNo + vbQuestion, "Aviso")
        
        'Encerra a conexão com o banco
        Conexao.Close
        ConexaoRelatorio.Close
        
        If (res = vbYes) Then
            Call Shell(Diretorio & "\Atualizador\Atualizador.exe QualiFats """, vbNormalFocus)
            End
        Else
            MsgBox "A aplicação não será executada até ser atualiazada", VbMsgBoxStyle.vbInformation, "Aviso"
            End
        End If
    End If
    
    'Verifica se há atualização para o Atualizador Qualipro:
    If (Dir(App.Path & "\Atualizador.ini") = "Atualizador.ini") Then
        If (Dir(Diretorio & "\Atualizador\Atualizador.ini") = "Atualizador.ini") Then
            Kill Diretorio & "\Atualizador\Atualizador.ini"
        End If
        
        'Copia o arquivo Atualizador.ini para a pasta do Atualizador
        Name App.Path & "\Atualizador.ini" As Diretorio & "\Atualizador\Atualizador.ini"
        
        'Exclui a versão antiga do atualizador
        Kill Diretorio & "\Atualizador\Atualizador.exe"
        
        'Muda a extenção do arquivo Atualizador.ini para .exe
        Name Diretorio & "\Atualizador\Atualizador.ini" As Diretorio & "\Atualizador\Atualizador.exe"
    
    ElseIf (Dir(Diretorio & "\Atualizador\Atualizador.ini") = "Atualizador.ini") Then
        Kill Diretorio & "\Atualizador\Atualizador.exe"
        Name Diretorio & "\Atualizador\Atualizador.ini" As Diretorio & "\Atualizador\Atualizador.exe"
    End If
        
    MdiPrincipal.BarraStatus.Panels(2).Text = PFantasia
End Sub

Private Sub MDIForm_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    Finaliza = False
    FrmFinalizar.Show 1
    Cancel = Finaliza
End Sub



Private Sub MnuAtualizar_Click()
    Conexao.Close
    ConexaoRelatorio.Close
    
    Call Shell(Mid(App.Path, 1, (Len(App.Path) - Len("\QualiFats"))) & "\Atualizador\Atualizador.exe QualiFats """, vbNormalFocus)
    End
End Sub

Private Sub MnuBoletimMedicao_Click()
    FrmRelBoletimMedicao.Show
End Sub

Private Sub MnuConExpDMS_Click()
  Shell App.Path + "\ExpDMS\ExpDMS.exe" + Str(PCodEmpresa), vbNormalFocus
End Sub

Private Sub MnuConfigurarBanco_Click()
  
  FrmConfBanco.Show vbModal
  
End Sub

Private Sub mnuConFormularios_Click()
    XFormulario = "FrmconConfigDoc"
    If FunLocalizaJanelasAtivas("FrmconConfigDoc") <> -1 Then Unload FrmConConfigDoc
    FrmConConfigDoc.Show
End Sub


Private Sub MnuBancos_Click()
    If Not FunVerifica_Permissao("TelaBancos", "1") Then
        Exit Sub
    End If
    
    TelaBancos.Show
    If FunLocalizaJanelasAtivas("TelaBancos") <> -1 Then
        TelaBancos.SetFocus
    End If
End Sub



Private Sub MnuClientesPessoaFisica_Click()
    If Not FunVerifica_Permissao("TelaFornecedores", "2") Then
        Exit Sub
    End If
    
    FornClie = "C"
    Pessoa = "F"
    TelaFornecedores.Show
    If FunLocalizaJanelasAtivas("TelaFornecedores") <> -1 Then
        TelaFornecedores.SetFocus
    End If
End Sub

Private Sub MnuClientesPessoaJuridica_Click()
    If Not FunVerifica_Permissao("TelaFornecedores", "2") Then
        Exit Sub
    End If
    
    FornClie = "C"
    Pessoa = "J"
    TelaFornecedores.Show
    If FunLocalizaJanelasAtivas("TelaFornecedores") <> -1 Then
        TelaFornecedores.SetFocus
    End If
End Sub

Private Sub MnuContas_Click()
    If Not FunVerifica_Permissao("TelaPlanoContas", "1") Then
        Exit Sub
    End If
    
    MdiPrincipal.MousePointer = vbHourglass
    TelaPlanoContas.Show
    If FunLocalizaJanelasAtivas("TelaPlanoContas") <> -1 Then
        TelaPlanoContas.SetFocus
    End If
    MdiPrincipal.MousePointer = vbDefault
End Sub

Private Sub MnuContasCorrente_Click()
    If Not FunVerifica_Permissao("TelaContaCorrente", "1") Then
        Exit Sub
    End If
    
    TelaContaCorrente.Show
    If FunLocalizaJanelasAtivas("TelaContaCorrente") <> -1 Then
        TelaContaCorrente.SetFocus
    End If
End Sub

Private Sub MnuContratosItensLC_Click()
    FrmRelContratosItemLc.Show
End Sub

Private Sub MnuControleFaturamento_Click()
    If Not FunVerifica_Permissao("FrmRelControleFaturamento", "1") Then
        Exit Sub
    End If
    FrmRelControleFaturamento.Show
End Sub

Private Sub MnuControleImpressora_Click()
    ' Inicia caixa de diálogo de configuração de Impressora
    CdbImpressora.Action = 5
End Sub

Private Sub MnuControleSenhas_Click()
    
    If Not FunVerifica_Permissao("TelaOperador", "4") Then
        Exit Sub
    End If
    
    MdiPrincipal.MousePointer = vbHourglass
    TelaOperador.Show 1
    MdiPrincipal.MousePointer = vbDefault

End Sub

Private Sub MnuCotacoes_Click()

    If Not FunVerifica_Permissao("TelaCotacoes", "1") Then
        Exit Sub
    End If
    
    TelaCotacoes.Show
    If FunLocalizaJanelasAtivas("TelaCotacoes") <> -1 Then
        TelaCotacoes.SetFocus
    End If

End Sub

Private Sub MnuCr_Click()

    If Not FunVerifica_Permissao("TelaPcr", "1") Then
        Exit Sub
    End If
    
    MdiPrincipal.MousePointer = vbHourglass
    TelaPCR.Show
    If FunLocalizaJanelasAtivas("TelaPCR") <> -1 Then
        TelaPCR.SetFocus
    End If
    MdiPrincipal.MousePointer = vbDefault
    
End Sub

Private Sub MnuDefMargens_Click()

  FrmMargensForms.NomeForm = "Nota Fiscal"
  FrmMargensForms.Show vbModal
  
End Sub

Private Sub MnuEmissaoBM_Click()
    TelaEmissaoBM.Show
End Sub

Private Sub MnuExtratoIssFilial_Click()
    FrmRelExtratoIssFilial.Show
End Sub

Private Sub MnuFinalizar_Click()
    Unload Me
End Sub

Private Sub MnuGuiaISSINSS_Click()
    FrmRelGuiaISSINSS.Show
End Sub

Private Sub MnuHistoricos_Click()
    If Not FunVerifica_Permissao("TelaHistoricos", "1") Then
        Exit Sub
    End If
    
    MdiPrincipal.MousePointer = vbHourglass
    TelaHistoricos.Show
    If FunLocalizaJanelasAtivas("TelaHistoricos") <> -1 Then
        TelaHistoricos.SetFocus
    End If
    MdiPrincipal.MousePointer = vbDefault
End Sub

Private Sub MnuImpostos_Click()
    If Not FunVerifica_Permissao("TelaImpostos", "1") Then
        Exit Sub
    End If
    
    TelaImpostos.Show
    If FunLocalizaJanelasAtivas("TelaImpostos") <> -1 Then
        TelaImpostos.SetFocus
    End If
End Sub

Private Sub MnuImpostosRetidosFaturamento_Click()
    FrmRelImpostosRetidosFaturamento.Show
End Sub

Private Sub MnuIndexadores_Click()
 
    If Not FunVerifica_Permissao("TelaMoedas", "1") Then
        Exit Sub
    End If
    
    TelaMoedas.Show
    If FunLocalizaJanelasAtivas("Telamoedas") <> -1 Then
        TelaMoedas.SetFocus
    End If
 
End Sub

Private Sub MnuInformeRendimentos_Click()
    FrmRelInformeRendimentos.Show
End Sub

Private Sub MnuLeisComplementares_Click()
    TelaLeiComplementar.Show
End Sub

Private Sub MnuManContratos_Click()
'    If Not FunVerifica_Permissao("TelaIdentificadores", "1") Then
'        Exit Sub
'    End If

    MdiPrincipal.MousePointer = vbHourglass
    TelaContratos.Show
    If FunLocalizaJanelasAtivas("TelaContratos") <> -1 Then
        TelaContratos.SetFocus
    End If
    MdiPrincipal.MousePointer = vbDefault
End Sub


Private Sub MnuMovimentoContasReceber_Click()
    If Not FunVerifica_Permissao("TelaNotasFiscais", "1") Then
        Exit Sub
    End If
    
    EntSaida = "E"
    TelaNotasFiscais.Show
    If FunLocalizaJanelasAtivas("TelaNotasFiscais") <> -1 Then
        TelaNotasFiscais.SetFocus
    End If
End Sub



Private Sub MnuNotasCanceladas_Click()
    FrmRelNotasCanceladas.Show
End Sub

Private Sub MnuNotasFiscaisFiscalizacao_Click()
    FrmRelNotasFiscaisFiscalizacao.Show
End Sub

Private Sub MnuPadEmpresa_Click()
    MdiPrincipal.MousePointer = vbHourglass
    If pTipoCopia = "Mono" Then
        XInserir = "A"
        FrmPadraoEmpresa.Show
    Else
        TelaEmpresas.Show
    End If
    MdiPrincipal.MousePointer = vbDefault
End Sub



Private Sub mnuRelAcomp_Click()
'  If Not FunVerifica_Permissao("FrmRelAcomp", "1") Then Exit Sub
  FrmRelAcomp.Show
End Sub

Private Sub MnuRelFaturamentoCaixa_Click()

If Not FunVerifica_Permissao("FrmRelFaturamentoCaixa", "1") Then Exit Sub
  XFormulario = "FrmRelFaturamentoCaixa"
  If FunLocalizaJanelasAtivas("FrmRelFaturamentoCaixa") <> -1 Then Unload FrmRelFaturamento
  FrmRelFaturamentoCaixa.Show
End Sub

Private Sub MnuRelFaturamentoComp_Click()
 If Not FunVerifica_Permissao("FrmRelFaturamento", "1") Then Exit Sub
  XFormulario = "FrmRelFaturamento"
  If FunLocalizaJanelasAtivas("FrmRelFaturamento") <> -1 Then Unload FrmRelFaturamento
  FrmRelFaturamento.Show
End Sub

Private Sub MnuRelFaturamentoCompDescr_Click()
 If Not FunVerifica_Permissao("FrmRelFaturamento", "1") Then Exit Sub
  XFormulario = "FrmRelFaturamentoNew"
  If FunLocalizaJanelasAtivas("FrmRelFaturamentoNew") <> -1 Then Unload FrmRelFaturamentoNew
  FrmRelFaturamentoNew.Show
End Sub

Private Sub MnuRelISS_Click()
  'Criação do menu em 27/02/09 - Patrícia
  'If Not FunVerifica_Permissao("FrmRelISS", "2") Then Exit Sub
    XFormulario = "FrmRelISS"
  If FunLocalizaJanelasAtivas("FrmRelISS") <> -1 Then Unload FrmRelISS
    FrmRelISS.Show

End Sub

Private Sub MnuRelRecebAnalitico_Click()
  If Not FunVerifica_Permissao("FrmRelPagtoRealizar", "3") Then Exit Sub
  XFormulario = "RelRecebAnalitico"
  If FunLocalizaJanelasAtivas("FrmRelPagtoRealizar") <> -1 Then Unload FrmRelPagtoRealizar
  FrmRelPagtoRealizar.Show
End Sub

Private Sub MnuRelRecebSintetico_Click()
  If Not FunVerifica_Permissao("FrmRelPagtoRealizar", "3") Then Exit Sub
  XFormulario = "RelRecebSintetico"
  If FunLocalizaJanelasAtivas("FrmRelPagtoRealizar") <> -1 Then Unload FrmRelPagtoRealizar
  FrmRelPagtoRealizar.Show
End Sub

Private Sub mnuRelResumoFatAnual_Click()

'If Not FunVerifica_Permissao("FrmRelResumoFaturamento", "2") Then Exit Sub
    XFormulario = "FrmRelResumoFaturaPcr"
  If FunLocalizaJanelasAtivas("FrmRelResumoFaturaPcr") <> -1 Then Unload FrmRelResumoFaturaPcr
    FrmRelResumoFaturaPcr.Show
End Sub

Private Sub mnuRelResumoFaturam_Click()
'If Not FunVerifica_Permissao("FrmRelResumoFaturamento", "2") Then Exit Sub
    XFormulario = "FrmRelResumoFaturaCliente"
  If FunLocalizaJanelasAtivas("FrmRelResumoFaturaCliente") <> -1 Then Unload FrmRelResumoFaturaCliente
    FrmRelResumoFaturaCliente.Show
End Sub

Private Sub MnuRelResumoFaturamentoMensal_Click()
  
  'If Not FunVerifica_Permissao("FrmRelResumoFaturamento", "2") Then Exit Sub
    XFormulario = "FrmRelResumoFaturaMensal"
  If FunLocalizaJanelasAtivas("FrmRelResumoFaturaMensal") <> -1 Then Unload FrmRelResumoFaturaMensal
    FrmRelResumoFaturaMensal.Show
  
End Sub

Private Sub MnuTipoDocumentos_Click()
    If Not FunVerifica_Permissao("TelaTipoDocumento", "1") Then
        Exit Sub
    End If
    
    TelaTipoDocumento.Show
    If FunLocalizaJanelasAtivas("TelaTipoDocumento") <> -1 Then
        TelaTipoDocumento.SetFocus
    End If

End Sub


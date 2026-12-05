Attribute VB_Name = "SignDocsBrasilPlanilha"
'==============================================================================
' SignDocs Brasil - macros da planilha (Excel para Windows)
'
' Cada linha da aba "SignDocsBrasil" é um documento para UM signatário. As macros:
'
'   SignDocsBrasil_Configurar      credencial da API, ambiente e remetente
'   SignDocsBrasil_CriarPlanilha   cria a aba "SignDocsBrasil" com as colunas certas
'   SignDocsBrasil_Enviar          envia as linhas novas (e as que deram erro)
'   SignDocsBrasil_Atualizar       atualiza o status e baixa os PDFs assinados
'   SignDocsBrasil_Reenviar        linhas selecionadas: reenvia o convite, ou cria
'                            uma sessão nova se a anterior expirou
'   SignDocsBrasil_Cancelar        linhas selecionadas: cancela a assinatura
'
' Requer o módulo SignDocsBrasil.bas. Licença MIT.
'==============================================================================
Option Explicit

Private Const NOME_ABA As String = "SignDocsBrasil"

Private Const COL_NOME As Long = 1
Private Const COL_EMAIL As Long = 2
Private Const COL_DOC As Long = 3
Private Const COL_ARQUIVO As Long = 4
Private Const COL_PERFIL As Long = 5
Private Const COL_STATUS As Long = 6
Private Const COL_ENVIADO As Long = 7
Private Const COL_CONCLUIDO As Long = 8
Private Const COL_ASSINADO As Long = 9
Private Const COL_OBS As Long = 10
Private Const COL_SESSAO As Long = 11
Private Const COL_TRANSACAO As Long = 12
Private Const COL_CHAVE As Long = 13
Private Const ULTIMA_COL As Long = 13

Private Const ST_AGUARDANDO As String = "Aguardando assinatura"
Private Const ST_ASSINADO As String = "Assinado"
Private Const ST_CANCELADO As String = "Cancelado"
Private Const ST_EXPIRADO As String = "Expirado"
Private Const ST_FALHOU As String = "Falhou"
Private Const ST_ERRO As String = "Erro"

Private Const PERFIS_LISTA As String = "Clique|Clique + código por e-mail|Certificado digital ICP-Brasil"

'------------------------------------------------------------------------------
' Macros públicas
'------------------------------------------------------------------------------
Public Sub SignDocsBrasil_Configurar()
    Dim v As String

    MsgBox "Você vai informar a credencial da API (client_id e client_secret), o ambiente e o remetente." & vbCrLf & vbCrLf & _
           "Os dados ficam no registro do Windows deste usuário, não dentro da planilha." & vbCrLf & _
           "Atenção: a caixa de texto mostra o client_secret enquanto você digita.", vbInformation, "SignDocs Brasil"

    v = InputBox("Ambiente: HML (testes) ou PROD (produção)", "SignDocs Brasil", SignDocsBrasil.Ambiente())
    If StrPtr(v) = 0 Then Exit Sub
    v = UCase$(Trim$(v))
    If v <> "HML" And v <> "PROD" Then
        MsgBox "Digite HML ou PROD.", vbExclamation, "SignDocs Brasil"
        Exit Sub
    End If
    SignDocsBrasil.ConfigGravar "Ambiente", v

    v = InputBox("client_id da credencial de " & v, "SignDocs Brasil", SignDocsBrasil.ConfigLer("ClientId"))
    If StrPtr(v) = 0 Then Exit Sub
    SignDocsBrasil.ConfigGravar "ClientId", Trim$(v)

    v = InputBox("client_secret (deixe em branco para manter o atual)", "SignDocs Brasil", "")
    If StrPtr(v) = 0 Then Exit Sub
    If Len(Trim$(v)) > 0 Then SignDocsBrasil.ConfigGravar "ClientSecret", Trim$(v)

    v = InputBox("Seu nome (aparece no convite que o signatário recebe)", "SignDocs Brasil", SignDocsBrasil.ConfigLer("RemetenteNome"))
    If StrPtr(v) = 0 Then Exit Sub
    SignDocsBrasil.ConfigGravar "RemetenteNome", Trim$(v)

    v = InputBox("Seu e-mail (recebe o aviso de conclusão)." & vbCrLf & vbCrLf & _
                 "Sem ele a SignDocs não envia o convite ao signatário.", "SignDocs Brasil", SignDocsBrasil.ConfigLer("RemetenteEmail"))
    If StrPtr(v) = 0 Then Exit Sub
    SignDocsBrasil.ConfigGravar "RemetenteEmail", LCase$(Trim$(v))

    v = InputBox("Prazo para assinar, em minutos (5 a 1440; 1440 = 24 horas)", "SignDocs Brasil", CStr(SignDocsBrasil.ExpiraMinutos()))
    If StrPtr(v) = 0 Then Exit Sub
    SignDocsBrasil.ConfigGravar "ExpiraMinutos", CStr(Val(v))

    On Error GoTo Falha
    Application.Cursor = xlWait
    SignDocsBrasil.InvalidarToken
    SignDocsBrasil.TokenAcesso
    Application.Cursor = xlDefault
    MsgBox "Credencial testada com sucesso em " & SignDocsBrasil.Ambiente() & ".", vbInformation, "SignDocs Brasil"
    Exit Sub
Falha:
    Application.Cursor = xlDefault
    MsgBox "Configuração salva, mas o teste falhou:" & vbCrLf & vbCrLf & Err.Description, vbExclamation, "SignDocs Brasil"
End Sub

Public Sub SignDocsBrasil_CriarPlanilha()
    Dim ws As Worksheet, cab As Variant, i As Long, larguras As Variant

    On Error Resume Next
    Set ws = ActiveWorkbook.Worksheets(NOME_ABA)
    On Error GoTo 0
    If Not ws Is Nothing Then
        MsgBox "Esta pasta de trabalho já tem uma aba """ & NOME_ABA & """.", vbInformation, "SignDocs Brasil"
        ws.Activate
        Exit Sub
    End If

    Set ws = ActiveWorkbook.Worksheets.Add(Before:=ActiveWorkbook.Worksheets(1))
    ws.Name = NOME_ABA

    cab = Array("Nome do signatário", "E-mail", "CPF ou CNPJ", "Arquivo", "Tipo de assinatura", "Status", _
                "Enviado em", "Concluído em", "Arquivo assinado", "Observação", "ID da sessão", "Transação", "Chave (não editar)")
    larguras = Array(28, 30, 18, 40, 30, 22, 17, 17, 40, 50, 30, 30, 38)
    For i = 0 To ULTIMA_COL - 1
        ws.Cells(1, i + 1).Value = cab(i)
        ws.Columns(i + 1).ColumnWidth = larguras(i)
    Next

    With ws.Range(ws.Cells(1, 1), ws.Cells(1, ULTIMA_COL))
        .Font.Bold = True
        .Interior.Color = RGB(30, 58, 138)
        .Font.Color = RGB(255, 255, 255)
    End With
    ' Colunas preenchidas pela macro em cinza
    ws.Range(ws.Cells(1, COL_STATUS), ws.Cells(1, ULTIMA_COL)).Interior.Color = RGB(75, 85, 99)

    ' CPF/CNPJ como texto: senão o Excel come os zeros à esquerda
    ws.Columns(COL_DOC).NumberFormat = "@"
    ws.Columns(COL_ENVIADO).NumberFormat = "dd/mm/yyyy hh:mm"
    ws.Columns(COL_CONCLUIDO).NumberFormat = "dd/mm/yyyy hh:mm"
    ws.Columns(COL_CHAVE).Hidden = True

    With ws.Range(ws.Cells(2, COL_PERFIL), ws.Cells(5000, COL_PERFIL)).Validation
        .Delete
        ' O separador da lista segue o idioma do Excel (vírgula ou ponto e vírgula)
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, _
             Formula1:=Replace(PERFIS_LISTA, "|", Application.International(xlListSeparator))
        .IgnoreBlank = True
        .InCellDropdown = True
        .ErrorMessage = "Escolha um tipo de assinatura da lista."
    End With

    ws.Cells(1, COL_ARQUIVO).AddComment "Caminho completo do arquivo (C:\Contratos\joao.pdf) ou só o nome, se estiver na mesma pasta desta planilha. Até 10 MB."
    ws.Cells(1, COL_PERFIL).AddComment "A escolha do tipo de assinatura é sua. Veja os níveis legais em docs.signdocs.com.br/guias/perfis-assinatura-niveis-legais.html"

    ws.Activate
    ws.Range("A2").Select
    ActiveWindow.FreezePanes = True
    ws.Range(ws.Cells(1, 1), ws.Cells(1, ULTIMA_COL)).AutoFilter
    MsgBox "Aba """ & NOME_ABA & """ criada. Preencha uma linha por signatário e rode SignDocsBrasil_Enviar.", vbInformation, "SignDocs Brasil"
End Sub

Public Sub SignDocsBrasil_Enviar()
    Dim ws As Worksheet, r As Long, ultima As Long, enviados As Long, erros As Long, status As String

    Set ws = AbaSignDocs()
    If ws Is Nothing Then Exit Sub
    If Not PreparadoParaEnviar() Then Exit Sub

    ultima = UltimaLinha(ws)
    If MsgBox("Enviar para assinatura as linhas novas de """ & NOME_ABA & """ em " & SignDocsBrasil.Ambiente() & "?", _
              vbQuestion + vbOKCancel, "SignDocs Brasil") <> vbOK Then Exit Sub

    Application.Cursor = xlWait
    For r = 2 To ultima
        status = CStr(ws.Cells(r, COL_STATUS).Value)
        If Len(Trim$(CStr(ws.Cells(r, COL_NOME).Value))) > 0 _
           And Len(CStr(ws.Cells(r, COL_SESSAO).Value)) = 0 _
           And (status = "" Or status = ST_ERRO) Then
            Application.StatusBar = "SignDocs Brasil: enviando linha " & r & " de " & ultima & "..."
            If EnviarLinha(ws, r) Then enviados = enviados + 1 Else erros = erros + 1
            DoEvents
        End If
    Next
    Application.StatusBar = False
    Application.Cursor = xlDefault

    MsgBox "Enviados: " & enviados & vbCrLf & "Com erro: " & erros & IIf(erros > 0, " (veja a coluna Observação)", "") & vbCrLf & vbCrLf & _
           "Salve a planilha para guardar os IDs das sessões.", IIf(erros > 0, vbExclamation, vbInformation), "SignDocs Brasil"
End Sub

Public Sub SignDocsBrasil_Atualizar()
    Dim ws As Worksheet, r As Long, ultima As Long, n As Long, assinados As Long, erros As Long, status As String

    Set ws = AbaSignDocs()
    If ws Is Nothing Then Exit Sub

    ultima = UltimaLinha(ws)
    Application.Cursor = xlWait
    For r = 2 To ultima
        status = CStr(ws.Cells(r, COL_STATUS).Value)
        If Len(CStr(ws.Cells(r, COL_SESSAO).Value)) > 0 Then
            If status = ST_AGUARDANDO Or status = ST_ERRO _
               Or (status = ST_ASSINADO And Len(CStr(ws.Cells(r, COL_ASSINADO).Value)) = 0) Then
                Application.StatusBar = "SignDocs Brasil: atualizando linha " & r & " de " & ultima & "..."
                n = n + 1
                If AtualizarLinha(ws, r) Then
                    If ws.Cells(r, COL_STATUS).Value = ST_ASSINADO Then assinados = assinados + 1
                Else
                    erros = erros + 1
                End If
                DoEvents
            End If
        End If
    Next
    Application.StatusBar = False
    Application.Cursor = xlDefault

    MsgBox "Linhas consultadas: " & n & vbCrLf & "Assinadas: " & assinados & vbCrLf & "Com erro: " & erros, _
           IIf(erros > 0, vbExclamation, vbInformation), "SignDocs Brasil"
End Sub

Public Sub SignDocsBrasil_Reenviar()
    Dim ws As Worksheet, r As Variant, linhas As Collection, status As String, ok As Long, erros As Long

    Set ws = AbaSignDocs()
    If ws Is Nothing Then Exit Sub
    Set linhas = LinhasSelecionadas(ws)
    If linhas.Count = 0 Then
        MsgBox "Selecione as linhas que quer reenviar.", vbInformation, "SignDocs Brasil"
        Exit Sub
    End If
    If Not PreparadoParaEnviar() Then Exit Sub

    Application.Cursor = xlWait
    For Each r In linhas
        status = CStr(ws.Cells(r, COL_STATUS).Value)
        If status = ST_AGUARDANDO Then
            If ReenviarConviteLinha(ws, CLng(r)) Then ok = ok + 1 Else erros = erros + 1
        ElseIf status = ST_EXPIRADO Or status = ST_CANCELADO Or status = ST_FALHOU Then
            ' Sessão anterior morreu: cria outra, com chave nova
            LimparEnvio ws, CLng(r)
            If EnviarLinha(ws, CLng(r)) Then ok = ok + 1 Else erros = erros + 1
        ElseIf status = ST_ERRO And Len(CStr(ws.Cells(r, COL_SESSAO).Value)) = 0 Then
            ' Envio anterior falhou: tenta de novo mantendo a chave (não duplica)
            If EnviarLinha(ws, CLng(r)) Then ok = ok + 1 Else erros = erros + 1
        End If
        DoEvents
    Next
    Application.Cursor = xlDefault
    MsgBox "Reenviados: " & ok & vbCrLf & "Com erro: " & erros, IIf(erros > 0, vbExclamation, vbInformation), "SignDocs Brasil"
End Sub

Public Sub SignDocsBrasil_Cancelar()
    Dim ws As Worksheet, r As Variant, linhas As Collection, alvo As Long, ok As Long, erros As Long

    Set ws = AbaSignDocs()
    If ws Is Nothing Then Exit Sub
    Set linhas = LinhasSelecionadas(ws)
    For Each r In linhas
        If ws.Cells(r, COL_STATUS).Value = ST_AGUARDANDO Then alvo = alvo + 1
    Next
    If alvo = 0 Then
        MsgBox "Selecione linhas com status """ & ST_AGUARDANDO & """.", vbInformation, "SignDocs Brasil"
        Exit Sub
    End If
    If MsgBox("Cancelar " & alvo & " assinatura(s) pendente(s)? Os links enviados deixam de funcionar.", _
              vbQuestion + vbYesNo + vbDefaultButton2, "SignDocs Brasil") <> vbYes Then Exit Sub

    Application.Cursor = xlWait
    For Each r In linhas
        If ws.Cells(r, COL_STATUS).Value = ST_AGUARDANDO Then
            If CancelarLinha(ws, CLng(r)) Then ok = ok + 1 Else erros = erros + 1
        End If
    Next
    Application.Cursor = xlDefault
    MsgBox "Cancelados: " & ok & vbCrLf & "Com erro: " & erros, IIf(erros > 0, vbExclamation, vbInformation), "SignDocs Brasil"
End Sub

'------------------------------------------------------------------------------
' Uma linha
'------------------------------------------------------------------------------
Private Function EnviarLinha(ByVal ws As Worksheet, ByVal r As Long) As Boolean
    Dim nome As String, email As String, documento As String, arquivo As String, perfil As String
    Dim msg As String, resp As Object, numErro As Long, descErro As String, st As Long

    On Error GoTo Falha

    nome = Trim$(CStr(ws.Cells(r, COL_NOME).Value))
    email = LCase$(Trim$(CStr(ws.Cells(r, COL_EMAIL).Value)))
    documento = DigitosDocumento(ws.Cells(r, COL_DOC))
    arquivo = CaminhoArquivo(ws, CStr(ws.Cells(r, COL_ARQUIVO).Value))
    perfil = CodigoPerfil(CStr(ws.Cells(r, COL_PERFIL).Value))

    If Len(nome) = 0 Then
        msg = "Informe o nome do signatário."
    ElseIf InStr(email, "@") < 2 Or InStr(email, " ") > 0 Then
        msg = "E-mail inválido."
    ElseIf email = LCase$(SignDocsBrasil.ConfigLer("RemetenteEmail")) Then
        msg = "O signatário é você (mesmo e-mail do remetente): o convite não seria enviado. Assine seus próprios documentos pelo app ou pelo painel."
    ElseIf Len(documento) <> 11 And Len(documento) <> 14 Then
        msg = "CPF (11 dígitos) ou CNPJ (14 dígitos) inválido."
    ElseIf Len(arquivo) = 0 Then
        msg = "Informe o arquivo."
    ElseIf Len(Dir$(arquivo)) = 0 Then
        msg = "Arquivo não encontrado: " & arquivo
    ElseIf Len(perfil) = 0 Then
        msg = "Escolha o tipo de assinatura na lista."
    End If
    If Len(msg) > 0 Then
        MarcarErro ws, r, msg
        Exit Function
    End If

    ' A chave fica gravada ANTES da chamada: se a rede cair depois que a API
    ' criou a sessão, rodar a macro de novo devolve a mesma sessão em vez de
    ' mandar um segundo convite.
    If Len(CStr(ws.Cells(r, COL_CHAVE).Value)) = 0 Then ws.Cells(r, COL_CHAVE).Value = SignDocsBrasil.NovoUuid()

    Set resp = SignDocsBrasil.CriarSessao(nome, email, documento, perfil, arquivo, _
                                    CStr(ws.Cells(r, COL_CHAVE).Value), ws.Parent.Name & "!" & r)

    ws.Cells(r, COL_SESSAO).Value = SignDocsBrasil.Campo(resp, "sessionId")
    ws.Cells(r, COL_TRANSACAO).Value = SignDocsBrasil.Campo(resp, "transactionId")
    ws.Cells(r, COL_STATUS).Value = ST_AGUARDANDO
    ws.Cells(r, COL_ENVIADO).Value = Now
    If SignDocsBrasil.Campo(resp, "inviteSent") = "true" Then
        ws.Cells(r, COL_OBS).Value = "Convite enviado para " & email & ". Prazo: " & PrazoTexto(SignDocsBrasil.Campo(resp, "expiresAt")) & "."
    Else
        ws.Cells(r, COL_OBS).Value = "Sessão criada, mas o envio do convite não foi confirmado. Use SignDocsBrasil_Reenviar nesta linha."
    End If
    PintarLinha ws, r, ST_AGUARDANDO
    EnviarLinha = True
    Exit Function

Falha:
    numErro = Err.Number
    descErro = Err.Description
    st = SignDocsBrasil.StatusDoErro(numErro)
    ' Erro de validação (4xx): a próxima tentativa terá dados corrigidos, então
    ' precisa de chave nova. Falha de rede ou 5xx: mantém a chave para não duplicar.
    If st >= 400 And st < 500 And st <> 429 Then ws.Cells(r, COL_CHAVE).ClearContents
    MarcarErro ws, r, descErro
End Function

Private Function AtualizarLinha(ByVal ws As Worksheet, ByVal r As Long) As Boolean
    Dim resp As Object, apiStatus As String, novo As String, tx As String

    On Error GoTo Falha
    Set resp = SignDocsBrasil.StatusSessao(CStr(ws.Cells(r, COL_SESSAO).Value))
    apiStatus = SignDocsBrasil.Campo(resp, "status")
    novo = StatusLegivel(apiStatus)
    ws.Cells(r, COL_STATUS).Value = novo
    tx = SignDocsBrasil.Campo(resp, "transactionId")
    If Len(tx) > 0 Then ws.Cells(r, COL_TRANSACAO).Value = tx

    Select Case apiStatus
    Case "COMPLETED"
        If Len(SignDocsBrasil.Campo(resp, "completedAt")) > 0 Then
            ws.Cells(r, COL_CONCLUIDO).Value = SignDocsBrasil.IsoParaDataLocal(SignDocsBrasil.Campo(resp, "completedAt"))
        End If
        If Len(CStr(ws.Cells(r, COL_ASSINADO).Value)) = 0 Then BaixarAssinado ws, r
        ws.Cells(r, COL_OBS).Value = "Assinado."
    Case "EXPIRED"
        ws.Cells(r, COL_OBS).Value = "Prazo esgotado sem assinatura. Selecione a linha e rode SignDocsBrasil_Reenviar para mandar de novo."
    Case "CANCELLED"
        ws.Cells(r, COL_OBS).Value = "Cancelado."
    Case "FAILED"
        ws.Cells(r, COL_OBS).Value = "A assinatura falhou. Selecione a linha e rode SignDocsBrasil_Reenviar para tentar de novo."
    End Select
    PintarLinha ws, r, novo
    AtualizarLinha = True
    Exit Function
Falha:
    ws.Cells(r, COL_OBS).Value = "Não foi possível atualizar: " & Err.Description
    ws.Cells(r, COL_OBS).Font.Color = RGB(185, 28, 28)
End Function

Private Sub BaixarAssinado(ByVal ws As Worksheet, ByVal r As Long)
    Dim urls As Object, pasta As String, base As String, destino As String, url As String, ext As String

    pasta = ws.Parent.Path
    If Len(pasta) = 0 Then Err.Raise SignDocsBrasil.ERR_CONFIG, "SignDocsBrasil", "Salve a planilha antes: os PDFs assinados vão para a pasta ""Assinados"" ao lado dela."
    pasta = pasta & "\Assinados"
    If Len(Dir$(pasta, vbDirectory)) = 0 Then MkDir pasta

    Set urls = SignDocsBrasil.UrlsDownload(CStr(ws.Cells(r, COL_TRANSACAO).Value))
    If SignDocsBrasil.Campo(urls, "documentFormat") = "pdf" And Len(SignDocsBrasil.Campo(urls, "signedUrl")) > 0 Then
        url = SignDocsBrasil.Campo(urls, "signedUrl")
        ext = ".pdf"
    Else
        ' Documento que não é PDF: assinatura CAdES em .p7s, com o conteúdo dentro
        url = SignDocsBrasil.Campo(urls, "signatureUrl")
        ext = ".p7s"
    End If
    If Len(url) = 0 Then Err.Raise SignDocsBrasil.ERR_REDE, "SignDocsBrasil", "A API ainda não disponibilizou o arquivo assinado. Rode SignDocsBrasil_Atualizar mais tarde."

    base = SignDocsBrasil.NomeDoArquivo(CStr(ws.Cells(r, COL_ARQUIVO).Value))
    If ext = ".pdf" And LCase$(Right$(base, 4)) = ".pdf" Then base = Left$(base, Len(base) - 4)
    destino = pasta & "\" & NomeSeguro(base & " - " & CStr(ws.Cells(r, COL_NOME).Value) & " - assinado") & ext

    SignDocsBrasil.BaixarParaArquivo url, destino
    ws.Hyperlinks.Add Anchor:=ws.Cells(r, COL_ASSINADO), Address:=destino, TextToDisplay:=SignDocsBrasil.NomeDoArquivo(destino)
End Sub

Private Function ReenviarConviteLinha(ByVal ws As Worksheet, ByVal r As Long) As Boolean
    On Error GoTo Falha
    SignDocsBrasil.ReenviarConvite CStr(ws.Cells(r, COL_SESSAO).Value)
    ws.Cells(r, COL_OBS).Value = "Convite reenviado em " & Format$(Now, "dd/mm/yyyy hh:mm") & "."
    ws.Cells(r, COL_OBS).Font.Color = RGB(0, 0, 0)
    ReenviarConviteLinha = True
    Exit Function
Falha:
    If SignDocsBrasil.StatusDoErro(Err.Number) = 429 Then
        ws.Cells(r, COL_OBS).Value = "Convite reenviado há menos de 1 minuto. Aguarde e tente de novo."
    Else
        ws.Cells(r, COL_OBS).Value = "Não foi possível reenviar: " & Err.Description
    End If
    ws.Cells(r, COL_OBS).Font.Color = RGB(185, 28, 28)
End Function

Private Function CancelarLinha(ByVal ws As Worksheet, ByVal r As Long) As Boolean
    On Error GoTo Falha
    SignDocsBrasil.CancelarSessao CStr(ws.Cells(r, COL_SESSAO).Value)
    ws.Cells(r, COL_STATUS).Value = ST_CANCELADO
    ws.Cells(r, COL_OBS).Value = "Cancelado em " & Format$(Now, "dd/mm/yyyy hh:mm") & "."
    PintarLinha ws, r, ST_CANCELADO
    CancelarLinha = True
    Exit Function
Falha:
    ws.Cells(r, COL_OBS).Value = "Não foi possível cancelar: " & Err.Description
    ws.Cells(r, COL_OBS).Font.Color = RGB(185, 28, 28)
End Function

'------------------------------------------------------------------------------
' Auxiliares
'------------------------------------------------------------------------------
Private Function AbaSignDocs() As Worksheet
    On Error Resume Next
    Set AbaSignDocs = ActiveWorkbook.Worksheets(NOME_ABA)
    On Error GoTo 0
    If AbaSignDocs Is Nothing Then
        MsgBox "Não há aba """ & NOME_ABA & """ nesta pasta de trabalho. Rode SignDocsBrasil_CriarPlanilha.", vbExclamation, "SignDocs Brasil"
    End If
End Function

Private Function PreparadoParaEnviar() As Boolean
    If Len(SignDocsBrasil.ConfigLer("ClientId")) = 0 Or Len(SignDocsBrasil.ConfigLer("ClientSecret")) = 0 Then
        MsgBox "Configure a credencial da API primeiro (macro SignDocsBrasil_Configurar).", vbExclamation, "SignDocs Brasil"
    ElseIf Len(SignDocsBrasil.ConfigLer("RemetenteEmail")) = 0 Then
        MsgBox "Configure seu e-mail de remetente (macro SignDocsBrasil_Configurar). Sem ele a SignDocs não envia o convite ao signatário.", _
               vbExclamation, "SignDocs Brasil"
    Else
        PreparadoParaEnviar = True
    End If
End Function

Private Function UltimaLinha(ByVal ws As Worksheet) As Long
    UltimaLinha = ws.Cells(ws.Rows.Count, COL_NOME).End(xlUp).Row
    If ws.Cells(ws.Rows.Count, COL_SESSAO).End(xlUp).Row > UltimaLinha Then
        UltimaLinha = ws.Cells(ws.Rows.Count, COL_SESSAO).End(xlUp).Row
    End If
End Function

Private Function LinhasSelecionadas(ByVal ws As Worksheet) As Collection
    Dim c As Collection, area As Range, linha As Range, vistas As Object, ultima As Long
    Set c = New Collection
    ultima = UltimaLinha(ws)
    Set vistas = CreateObject("Scripting.Dictionary")
    If Not ActiveSheet Is ws Then
        Set LinhasSelecionadas = c
        Exit Function
    End If
    If TypeName(Selection) <> "Range" Then
        Set LinhasSelecionadas = c
        Exit Function
    End If
    For Each area In Selection.Areas
        For Each linha In Intersect(area.EntireRow, ws.Columns(COL_NOME)).Cells
            If linha.Row > ultima Then Exit For
            If linha.Row > 1 And Not vistas.Exists(linha.Row) Then
                If Len(CStr(ws.Cells(linha.Row, COL_NOME).Value)) > 0 Then
                    vistas.Add linha.Row, True
                    c.Add linha.Row
                End If
            End If
        Next
    Next
    Set LinhasSelecionadas = c
End Function

Private Sub LimparEnvio(ByVal ws As Worksheet, ByVal r As Long)
    Dim col As Variant
    For Each col In Array(COL_STATUS, COL_ENVIADO, COL_CONCLUIDO, COL_ASSINADO, COL_OBS, COL_SESSAO, COL_TRANSACAO, COL_CHAVE)
        ws.Cells(r, col).ClearContents
    Next
    ws.Cells(r, COL_ASSINADO).Hyperlinks.Delete
End Sub

Private Sub MarcarErro(ByVal ws As Worksheet, ByVal r As Long, ByVal msg As String)
    ws.Cells(r, COL_STATUS).Value = ST_ERRO
    ws.Cells(r, COL_OBS).Value = msg
    PintarLinha ws, r, ST_ERRO
End Sub

Private Sub PintarLinha(ByVal ws As Worksheet, ByVal r As Long, ByVal status As String)
    Dim cor As Long
    Select Case status
    Case ST_ASSINADO: cor = RGB(220, 252, 231)
    Case ST_AGUARDANDO: cor = RGB(254, 249, 195)
    Case ST_ERRO, ST_FALHOU: cor = RGB(254, 226, 226)
    Case Else: cor = RGB(243, 244, 246)
    End Select
    ws.Cells(r, COL_STATUS).Interior.Color = cor
    If status = ST_ERRO Or status = ST_FALHOU Then
        ws.Cells(r, COL_OBS).Font.Color = RGB(185, 28, 28)
    Else
        ws.Cells(r, COL_OBS).Font.Color = RGB(0, 0, 0)
    End If
End Sub

Private Function StatusLegivel(ByVal apiStatus As String) As String
    Select Case apiStatus
    Case "ACTIVE": StatusLegivel = ST_AGUARDANDO
    Case "COMPLETED": StatusLegivel = ST_ASSINADO
    Case "CANCELLED": StatusLegivel = ST_CANCELADO
    Case "EXPIRED": StatusLegivel = ST_EXPIRADO
    Case "FAILED": StatusLegivel = ST_FALHOU
    Case Else: StatusLegivel = apiStatus
    End Select
End Function

' Aceita o rótulo da lista ou o código da API.
Private Function CodigoPerfil(ByVal texto As String) As String
    Select Case LCase$(Trim$(texto))
    Case "clique", "click_only": CodigoPerfil = "CLICK_ONLY"
    Case "clique + código por e-mail", "click_plus_otp": CodigoPerfil = "CLICK_PLUS_OTP"
    Case "certificado digital icp-brasil", "digital_certificate": CodigoPerfil = "DIGITAL_CERTIFICATE"
    End Select
End Function

' Só os dígitos. Se a célula for número (o Excel apagou os zeros à esquerda),
' completa até 11 (CPF) ou 14 (CNPJ).
Private Function DigitosDocumento(ByVal celula As Range) As String
    Dim s As String, i As Long, c As String, d As String
    If VarType(celula.Value) = vbDouble Then s = Format$(celula.Value, "0") Else s = CStr(celula.Value)
    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        If c >= "0" And c <= "9" Then d = d & c
    Next
    If VarType(celula.Value) = vbDouble Then
        If Len(d) < 11 Then
            d = Right$(String$(11, "0") & d, 11)
        ElseIf Len(d) < 14 Then
            d = Right$(String$(14, "0") & d, 14)
        End If
    End If
    DigitosDocumento = d
End Function

' Caminho absoluto, ou relativo à pasta da planilha.
Private Function CaminhoArquivo(ByVal ws As Worksheet, ByVal texto As String) As String
    texto = Trim$(texto)
    If Len(texto) = 0 Then Exit Function
    If Mid$(texto, 2, 1) = ":" Or Left$(texto, 2) = "\\" Then
        CaminhoArquivo = texto
    ElseIf Len(ws.Parent.Path) > 0 Then
        CaminhoArquivo = ws.Parent.Path & "\" & texto
    Else
        CaminhoArquivo = texto
    End If
End Function

Private Function NomeSeguro(ByVal s As String) As String
    Dim c As Variant
    For Each c In Array("\", "/", ":", "*", "?", """", "<", ">", "|")
        s = Replace(s, c, "-")
    Next
    NomeSeguro = Trim$(s)
End Function

Private Function PrazoTexto(ByVal iso As String) As String
    Dim d As Variant
    d = SignDocsBrasil.IsoParaDataLocal(iso)
    If IsEmpty(d) Then PrazoTexto = "?" Else PrazoTexto = Format$(d, "dd/mm/yyyy hh:mm")
End Function

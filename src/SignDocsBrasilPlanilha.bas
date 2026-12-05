Attribute VB_Name = "SignDocsBrasilPlanilha"
'==============================================================================
' SignDocs Brasil - macros da planilha (Excel para Windows)
'
' Cada linha da aba "SignDocsBrasil" é UM signatário.
'
'   - Coluna Envelope em branco: envio simples (um documento, um signatário).
'   - Mesmo nome de Envelope em várias linhas: um documento para todos esses
'     signatários (2 a 100), com um PDF final com todas as assinaturas.
'     Coluna Ordem preenchida (1, 2, 3...): assinam nessa ordem. Em branco:
'     todos assinam ao mesmo tempo.
'
'   SignDocsBrasil_Configurar      credencial da API, ambiente, remetente, prazos
'   SignDocsBrasil_CriarPlanilha   cria a aba "SignDocsBrasil" com as colunas
'   SignDocsBrasil_Enviar          envia as linhas novas (e retoma as com erro)
'   SignDocsBrasil_Atualizar       atualiza o status e baixa os PDFs assinados
'   SignDocsBrasil_Reenviar        linhas selecionadas: reenvia o convite, ou
'                                  cria de novo o que expirou
'   SignDocsBrasil_Cancelar        linhas selecionadas: cancela
'   SignDocsBrasil_EsquecerCredencial  apaga client_id e client_secret deste usuário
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
Private Const COL_ENVELOPE As Long = 6
Private Const COL_ORDEM As Long = 7
Private Const COL_STATUS As Long = 8
Private Const COL_ENVIADO As Long = 9
Private Const COL_CONCLUIDO As Long = 10
Private Const COL_ASSINADO As Long = 11
Private Const COL_OBS As Long = 12
Private Const COL_SESSAO As Long = 13
Private Const COL_TRANSACAO As Long = 14
Private Const COL_ENVELOPE_ID As Long = 15
Private Const COL_CHAVE As Long = 16
Private Const COL_CHAVE_ENV As Long = 17
Private Const ULTIMA_COL As Long = 17

Private Const ST_AGUARDANDO As String = "Aguardando assinatura"
Private Const ST_ASSINADO As String = "Assinado"
Private Const ST_CANCELADO As String = "Cancelado"
Private Const ST_EXPIRADO As String = "Expirado"
Private Const ST_FALHOU As String = "Falhou"
Private Const ST_ERRO As String = "Erro"

Private Const PERFIS_LISTA As String = "Clique|Clique + código por e-mail|Certificado digital ICP-Brasil"
Private Const MAX_SIGNATARIOS As Long = 100

'------------------------------------------------------------------------------
' Macros públicas
'------------------------------------------------------------------------------
Public Sub SignDocsBrasil_Configurar()
    Dim v As String

    MsgBox "Você vai informar a credencial da API (client_id e client_secret), o ambiente, o remetente e os prazos." & vbCrLf & vbCrLf & _
           "Os dados ficam no registro do Windows deste usuário, não dentro da planilha. O client_secret é " & _
           "gravado cifrado pelo Windows: só você, neste computador, consegue lê-lo." & vbCrLf & vbCrLf & _
           "Use uma credencial só para este módulo, com os escopos transactions:read e transactions:write, " & _
           "e revogue-a se o computador for compartilhado, trocar de usuário ou for perdido." & vbCrLf & vbCrLf & _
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

    v = InputBox("Prazo para assinar um envio simples, em minutos (5 a 1440; 1440 = 24 horas)", "SignDocs Brasil", CStr(SignDocsBrasil.ExpiraMinutos()))
    If StrPtr(v) = 0 Then Exit Sub
    SignDocsBrasil.ConfigGravar "ExpiraMinutos", CStr(Val(v))

    v = InputBox("Prazo para assinar um envelope (vários signatários), em dias (1 a 7)", "SignDocs Brasil", _
                 CStr(SignDocsBrasil.ExpiraMinutosEnvelope() \ 1440))
    If StrPtr(v) = 0 Then Exit Sub
    If Val(v) < 1 Then v = "1"
    If Val(v) > 7 Then v = "7"
    SignDocsBrasil.ConfigGravar "ExpiraMinutosEnvelope", CStr(CLng(Val(v)) * 1440)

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

Public Sub SignDocsBrasil_EsquecerCredencial()
    If MsgBox("Apagar o client_id e o client_secret gravados para este usuário do Windows?" & vbCrLf & vbCrLf & _
              "Faça isso em computador compartilhado, ao trocar de usuário ou depois de revogar a credencial no painel. " & _
              "Apagar aqui não revoga a credencial na SignDocs: se ela pode ter vazado, revogue-a também no painel.", _
              vbQuestion + vbYesNo, "SignDocs Brasil") <> vbYes Then Exit Sub
    SignDocsBrasil.EsquecerCredencial
    MsgBox "Credencial apagada deste computador.", vbInformation, "SignDocs Brasil"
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

    cab = Array("Nome do signatário", "E-mail", "CPF ou CNPJ", "Arquivo", "Tipo de assinatura", "Envelope", "Ordem", _
                "Status", "Enviado em", "Concluído em", "Arquivo assinado", "Observação", _
                "ID da sessão", "Transação", "ID do envelope", "Chave (não editar)", "Chave do envelope (não editar)")
    larguras = Array(28, 30, 18, 40, 30, 22, 8, 22, 17, 17, 40, 50, 30, 30, 30, 38, 38)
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
    ws.Columns(COL_ORDEM).NumberFormat = "0"
    ws.Columns(COL_ENVIADO).NumberFormat = "dd/mm/yyyy hh:mm"
    ws.Columns(COL_CONCLUIDO).NumberFormat = "dd/mm/yyyy hh:mm"
    ws.Columns(COL_CHAVE).Hidden = True
    ws.Columns(COL_CHAVE_ENV).Hidden = True

    With ws.Range(ws.Cells(2, COL_PERFIL), ws.Cells(5000, COL_PERFIL)).Validation
        .Delete
        ' O separador da lista segue o idioma do Excel (vírgula ou ponto e vírgula)
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, _
             Formula1:=Replace(PERFIS_LISTA, "|", Application.International(xlListSeparator))
        .IgnoreBlank = True
        .InCellDropdown = True
        .ErrorMessage = "Escolha um tipo de assinatura da lista."
    End With
    With ws.Range(ws.Cells(2, COL_ORDEM), ws.Cells(5000, COL_ORDEM)).Validation
        .Delete
        .Add Type:=xlValidateWholeNumber, AlertStyle:=xlValidAlertStop, Operator:=xlBetween, Formula1:="1", Formula2:=CStr(MAX_SIGNATARIOS)
        .IgnoreBlank = True
        .ErrorMessage = "Ordem é um número de 1 a " & MAX_SIGNATARIOS & "."
    End With

    ws.Cells(1, COL_ARQUIVO).AddComment "Caminho completo do arquivo (C:\Contratos\joao.pdf) ou só o nome, se estiver na mesma pasta desta planilha. Até 10 MB."
    ws.Cells(1, COL_PERFIL).AddComment "A escolha do tipo de assinatura é sua. Veja os níveis legais em docs.signdocs.com.br/guias/perfis-assinatura-niveis-legais.html"
    ws.Cells(1, COL_ENVELOPE).AddComment "Vários signatários no MESMO documento: dê o mesmo nome de envelope a todas as linhas dele (2 a 100), com o mesmo arquivo. Em branco: envio simples."
    ws.Cells(1, COL_ORDEM).AddComment "Opcional, só para envelopes. Preencha 1, 2, 3... em todas as linhas do envelope para que assinem nessa ordem. Em branco: todos assinam ao mesmo tempo."

    ws.Activate
    ws.Range("A2").Select
    ActiveWindow.FreezePanes = True
    ws.Range(ws.Cells(1, 1), ws.Cells(1, ULTIMA_COL)).AutoFilter
    MsgBox "Aba """ & NOME_ABA & """ criada. Preencha uma linha por signatário e rode SignDocsBrasil_Enviar.", vbInformation, "SignDocs Brasil"
End Sub

Public Sub SignDocsBrasil_Enviar()
    Dim ws As Worksheet, r As Long, ultima As Long, enviados As Long, erros As Long
    Dim grupos As Object, chave As Variant, grupo As Collection

    Set ws = AbaSignDocs()
    If ws Is Nothing Then Exit Sub
    If Not PreparadoParaEnviar() Then Exit Sub

    ultima = UltimaLinha(ws)
    If SignDocsBrasil.Ambiente() = "HML" Then
        If MsgBox("AMBIENTE DE TESTES (HML) — SEM VALIDADE JURÍDICA" & vbCrLf & vbCrLf & _
                  "Os convites são enviados de verdade, mas documentos assinados em HML não produzem efeitos. " & _
                  "Use só dados fictícios (nomes, CPFs e documentos de teste) e e-mails seus ou da sua equipe para receber os convites." & vbCrLf & vbCrLf & _
                  "Enviar as linhas novas de """ & NOME_ABA & """ em HML?", _
                  vbExclamation + vbOKCancel + vbDefaultButton2, "SignDocs Brasil — TESTES") <> vbOK Then Exit Sub
    ElseIf MsgBox("Enviar para assinatura as linhas novas de """ & NOME_ABA & """ em PRODUÇÃO?", _
              vbQuestion + vbOKCancel, "SignDocs Brasil") <> vbOK Then
        Exit Sub
    End If

    Application.Cursor = xlWait

    ' Envios simples
    For r = 2 To ultima
        If Len(RotuloEnvelope(ws, r)) = 0 And LinhaPendente(ws, r) Then
            Application.StatusBar = "SignDocs Brasil: enviando linha " & r & " de " & ultima & "..."
            If EnviarLinha(ws, r) Then enviados = enviados + 1 Else erros = erros + 1
            DoEvents
        End If
    Next

    ' Envelopes
    Set grupos = GruposDeEnvelope(ws)
    For Each chave In grupos.Keys
        Set grupo = grupos(chave)
        If GrupoTemPendente(ws, grupo) Then
            Application.StatusBar = "SignDocs Brasil: enviando o envelope """ & CStr(ws.Cells(grupo(1), COL_ENVELOPE).Value) & """..."
            EnviarGrupo ws, grupo, enviados, erros
            DoEvents
        End If
    Next

    Application.StatusBar = False
    Application.Cursor = xlDefault

    MsgBox "Signatários enviados: " & enviados & vbCrLf & "Com erro: " & erros & IIf(erros > 0, " (veja a coluna Observação)", "") & vbCrLf & vbCrLf & _
           "Salve a planilha para guardar os IDs.", IIf(erros > 0, vbExclamation, vbInformation), "SignDocs Brasil"
End Sub

Public Sub SignDocsBrasil_Atualizar()
    Dim ws As Worksheet, r As Long, ultima As Long, n As Long, assinados As Long, erros As Long, status As String
    Dim envelopes As Object, envId As Variant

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

    ' Envelopes em que todos assinaram: um PDF com todas as assinaturas
    Set envelopes = LinhasPorEnvelopeId(ws)
    For Each envId In envelopes.Keys
        If EnvelopeConcluidoSemArquivo(ws, envelopes(envId)) Then
            Application.StatusBar = "SignDocs Brasil: baixando o PDF do envelope..."
            If Not BaixarEnvelope(ws, envelopes(envId), CStr(envId)) Then erros = erros + 1
            DoEvents
        End If
    Next

    Application.StatusBar = False
    Application.Cursor = xlDefault

    MsgBox "Linhas consultadas: " & n & vbCrLf & "Assinadas: " & assinados & vbCrLf & "Com erro: " & erros, _
           IIf(erros > 0, vbExclamation, vbInformation), "SignDocs Brasil"
End Sub

Public Sub SignDocsBrasil_Reenviar()
    Dim ws As Worksheet, r As Variant, linhas As Collection, status As String, ok As Long, erros As Long
    Dim grupos As Object, recriar As Object, retomar As Object, chave As Variant, rotulo As String, linha As Variant

    Set ws = AbaSignDocs()
    If ws Is Nothing Then Exit Sub
    Set linhas = LinhasSelecionadas(ws)
    If linhas.Count = 0 Then
        MsgBox "Selecione as linhas que quer reenviar.", vbInformation, "SignDocs Brasil"
        Exit Sub
    End If
    If Not PreparadoParaEnviar() Then Exit Sub

    Set recriar = CreateObject("Scripting.Dictionary")
    Set retomar = CreateObject("Scripting.Dictionary")

    Application.Cursor = xlWait
    For Each r In linhas
        status = CStr(ws.Cells(r, COL_STATUS).Value)
        rotulo = RotuloEnvelope(ws, CLng(r))
        If status = ST_AGUARDANDO Then
            ' Simples ou envelope: reenvia o e-mail daquele signatário
            If ReenviarConviteLinha(ws, CLng(r)) Then ok = ok + 1 Else erros = erros + 1
        ElseIf Len(rotulo) = 0 Then
            If status = ST_EXPIRADO Or status = ST_CANCELADO Or status = ST_FALHOU Then
                ' Sessão anterior morreu: cria outra, com chave nova
                LimparEnvio ws, CLng(r)
                If EnviarLinha(ws, CLng(r)) Then ok = ok + 1 Else erros = erros + 1
            ElseIf status = ST_ERRO And Len(CStr(ws.Cells(r, COL_SESSAO).Value)) = 0 Then
                ' Envio anterior falhou: tenta de novo mantendo a chave (não duplica)
                If EnviarLinha(ws, CLng(r)) Then ok = ok + 1 Else erros = erros + 1
            End If
        Else
            If status = ST_EXPIRADO Or status = ST_CANCELADO Or status = ST_FALHOU Then
                recriar(LCase$(rotulo)) = rotulo
            ElseIf status = ST_ERRO And Len(CStr(ws.Cells(r, COL_SESSAO).Value)) = 0 Then
                retomar(LCase$(rotulo)) = rotulo
            End If
        End If
        DoEvents
    Next
    Application.Cursor = xlDefault

    Set grupos = GruposDeEnvelope(ws)

    If recriar.Count > 0 Then
        If MsgBox("Estes envelopes serão criados de novo, do zero: " & Join(recriar.Items, ", ") & "." & vbCrLf & vbCrLf & _
                  "Todos os signatários deles recebem um convite novo e assinam de novo, inclusive quem já tinha assinado. Continuar?", _
                  vbQuestion + vbYesNo + vbDefaultButton2, "SignDocs Brasil") = vbYes Then
            Application.Cursor = xlWait
            For Each chave In recriar.Keys
                If grupos.Exists(chave) Then
                    For Each linha In grupos(chave)
                        LimparEnvio ws, CLng(linha)
                    Next
                    EnviarGrupo ws, grupos(chave), ok, erros
                End If
                If retomar.Exists(chave) Then retomar.Remove chave
            Next
            Application.Cursor = xlDefault
        End If
    End If

    Application.Cursor = xlWait
    For Each chave In retomar.Keys
        If grupos.Exists(chave) Then EnviarGrupo ws, grupos(chave), ok, erros
    Next
    Application.Cursor = xlDefault

    MsgBox "Reenviados: " & ok & vbCrLf & "Com erro: " & erros, IIf(erros > 0, vbExclamation, vbInformation), "SignDocs Brasil"
End Sub

Public Sub SignDocsBrasil_Cancelar()
    Dim ws As Worksheet, r As Variant, linhas As Collection, simples As Long, ok As Long, erros As Long
    Dim envs As Object, envId As String, chave As Variant, porEnvelope As Object, linha As Variant

    Set ws = AbaSignDocs()
    If ws Is Nothing Then Exit Sub
    Set linhas = LinhasSelecionadas(ws)
    Set envs = CreateObject("Scripting.Dictionary")
    For Each r In linhas
        If ws.Cells(r, COL_STATUS).Value = ST_AGUARDANDO Then
            envId = CStr(ws.Cells(r, COL_ENVELOPE_ID).Value)
            If Len(envId) > 0 Then
                envs(envId) = CStr(ws.Cells(r, COL_ENVELOPE).Value)
            Else
                simples = simples + 1
            End If
        End If
    Next
    If simples = 0 And envs.Count = 0 Then
        MsgBox "Selecione linhas com status """ & ST_AGUARDANDO & """.", vbInformation, "SignDocs Brasil"
        Exit Sub
    End If
    If MsgBox("Cancelar " & simples & " envio(s) simples e " & envs.Count & " envelope(s) inteiro(s)?" & vbCrLf & vbCrLf & _
              "Em um envelope, todos os signatários pendentes são cancelados; as assinaturas já feitas ficam preservadas. " & _
              "Os links enviados deixam de funcionar.", vbQuestion + vbYesNo + vbDefaultButton2, "SignDocs Brasil") <> vbYes Then Exit Sub

    Application.Cursor = xlWait
    For Each r In linhas
        If ws.Cells(r, COL_STATUS).Value = ST_AGUARDANDO And Len(CStr(ws.Cells(r, COL_ENVELOPE_ID).Value)) = 0 Then
            If CancelarLinha(ws, CLng(r)) Then ok = ok + 1 Else erros = erros + 1
        End If
    Next
    Set porEnvelope = LinhasPorEnvelopeId(ws)
    For Each chave In envs.Keys
        If CancelarEnvelopeLinhas(ws, porEnvelope(chave), CStr(chave)) Then ok = ok + 1 Else erros = erros + 1
    Next
    Application.Cursor = xlDefault
    MsgBox "Cancelados: " & ok & vbCrLf & "Com erro: " & erros, IIf(erros > 0, vbExclamation, vbInformation), "SignDocs Brasil"
End Sub

'------------------------------------------------------------------------------
' Envio simples (uma linha)
'------------------------------------------------------------------------------
Private Function EnviarLinha(ByVal ws As Worksheet, ByVal r As Long) As Boolean
    Dim nome As String, email As String, documento As String, arquivo As String, perfil As String
    Dim msg As String, resp As Object, numErro As Long, descErro As String, st As Long

    On Error GoTo Falha

    msg = ValidarLinha(ws, r, nome, email, documento, arquivo, perfil)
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

    RegistrarEnvio ws, r, resp, email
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

'------------------------------------------------------------------------------
' Envelope (várias linhas com o mesmo nome na coluna Envelope)
'
' Pode ser retomado: se a rede cair no meio, rodar de novo reaproveita o
' envelope já criado (ID gravado nas linhas) e só adiciona quem faltou, com a
' mesma chave de idempotência de cada linha.
'------------------------------------------------------------------------------
Private Sub EnviarGrupo(ByVal ws As Worksheet, ByVal linhas As Collection, ByRef enviados As Long, ByRef erros As Long)
    Dim r As Variant, n As Long, msgGrupo As String, msgLinha As String, invalidas As Long
    Dim nome As String, email As String, documento As String, arquivo As String, perfil As String
    Dim arquivoGrupo As String, emails As Object, ordens As Object, comOrdem As Long, sequencial As Boolean
    Dim envId As String, posicao As Long, ordem As Long, rotulo As String, linhasInvalidas As Object

    n = linhas.Count
    Set linhasInvalidas = CreateObject("Scripting.Dictionary")
    rotulo = CStr(ws.Cells(linhas(1), COL_ENVELOPE).Value)
    Set emails = CreateObject("Scripting.Dictionary")
    Set ordens = CreateObject("Scripting.Dictionary")

    ' 1. Cada linha precisa ser válida sozinha
    For Each r In linhas
        If Len(CStr(ws.Cells(r, COL_SESSAO).Value)) = 0 Then
            msgLinha = ValidarLinha(ws, CLng(r), nome, email, documento, arquivo, perfil)
            If Len(msgLinha) > 0 Then
                MarcarErro ws, CLng(r), msgLinha
                linhasInvalidas(CLng(r)) = True
                invalidas = invalidas + 1
            End If
        End If
    Next

    ' 2. Regras do envelope
    If n < 2 Then
        msgGrupo = "O envelope """ & rotulo & """ tem um só signatário. Apague o nome do envelope para um envio simples, ou adicione os outros signatários."
    ElseIf n > MAX_SIGNATARIOS Then
        msgGrupo = "O envelope """ & rotulo & """ tem " & n & " signatários; o máximo é " & MAX_SIGNATARIOS & ". Divida em vários envelopes."
    End If

    If Len(msgGrupo) = 0 Then
        For Each r In linhas
            arquivo = LCase$(CaminhoArquivo(ws, CStr(ws.Cells(r, COL_ARQUIVO).Value)))
            If Len(arquivoGrupo) = 0 Then arquivoGrupo = arquivo
            If arquivo <> arquivoGrupo Then
                msgGrupo = "Todas as linhas do envelope """ & rotulo & """ precisam ter o mesmo arquivo."
                Exit For
            End If
            email = LCase$(Trim$(CStr(ws.Cells(r, COL_EMAIL).Value)))
            If emails.Exists(email) Then
                msgGrupo = "O e-mail " & email & " aparece duas vezes no envelope """ & rotulo & """."
                Exit For
            End If
            emails(email) = True
            If Len(Trim$(CStr(ws.Cells(r, COL_ORDEM).Value))) > 0 Then
                comOrdem = comOrdem + 1
                ordem = CLng(Val(CStr(ws.Cells(r, COL_ORDEM).Value)))
                If ordem < 1 Or ordem > n Or ordens.Exists(ordem) Then
                    msgGrupo = "No envelope """ & rotulo & """, a Ordem deve usar cada número de 1 a " & n & " uma única vez."
                    Exit For
                End If
                ordens(ordem) = True
            End If
        Next
    End If
    If Len(msgGrupo) = 0 And comOrdem > 0 And comOrdem < n Then
        msgGrupo = "No envelope """ & rotulo & """, preencha a Ordem em todas as linhas ou em nenhuma."
    End If
    sequencial = (comOrdem = n)

    If Len(msgGrupo) > 0 Or invalidas > 0 Then
        For Each r In linhas
            If Len(CStr(ws.Cells(r, COL_SESSAO).Value)) = 0 Then
                If Len(msgGrupo) > 0 Then
                    MarcarErro ws, CLng(r), msgGrupo
                ElseIf Not linhasInvalidas.Exists(CLng(r)) Then
                    MarcarErro ws, CLng(r), "Não enviado: corrija a(s) outra(s) linha(s) com erro do envelope """ & rotulo & """."
                End If
                erros = erros + 1
            End If
        Next
        Exit Sub
    End If

    ' 3. Cria o envelope (ou reaproveita o que já foi criado)
    For Each r In linhas
        If Len(CStr(ws.Cells(r, COL_ENVELOPE_ID).Value)) > 0 Then
            envId = CStr(ws.Cells(r, COL_ENVELOPE_ID).Value)
            Exit For
        End If
    Next
    If Len(envId) = 0 Then
        envId = CriarEnvelopeDoGrupo(ws, linhas, CaminhoArquivo(ws, CStr(ws.Cells(linhas(1), COL_ARQUIVO).Value)), sequencial)
        If Len(envId) = 0 Then
            erros = erros + n
            Exit Sub
        End If
    End If

    ' 4. Adiciona cada signatário que ainda não está no envelope
    posicao = 0
    For Each r In linhas
        posicao = posicao + 1
        If Len(CStr(ws.Cells(r, COL_SESSAO).Value)) = 0 Then
            If sequencial Then ordem = CLng(Val(CStr(ws.Cells(r, COL_ORDEM).Value))) Else ordem = posicao
            If AdicionarLinhaAoEnvelope(ws, CLng(r), envId, ordem) Then enviados = enviados + 1 Else erros = erros + 1
            DoEvents
        End If
    Next
End Sub

Private Function CriarEnvelopeDoGrupo(ByVal ws As Worksheet, ByVal linhas As Collection, ByVal arquivo As String, _
                                      ByVal sequencial As Boolean) As String
    Dim r As Variant, chaveEnv As String, resp As Object, envId As String, st As Long, descErro As String

    On Error GoTo Falha

    For Each r In linhas
        If Len(CStr(ws.Cells(r, COL_CHAVE_ENV).Value)) > 0 Then
            chaveEnv = CStr(ws.Cells(r, COL_CHAVE_ENV).Value)
            Exit For
        End If
    Next
    If Len(chaveEnv) = 0 Then chaveEnv = SignDocsBrasil.NovoUuid()
    For Each r In linhas
        ws.Cells(r, COL_CHAVE_ENV).Value = chaveEnv
    Next

    Set resp = SignDocsBrasil.CriarEnvelope(arquivo, linhas.Count, sequencial, chaveEnv, _
                                            ws.Parent.Name & "!" & CStr(ws.Cells(linhas(1), COL_ENVELOPE).Value))
    envId = SignDocsBrasil.Campo(resp, "envelopeId")
    For Each r In linhas
        ws.Cells(r, COL_ENVELOPE_ID).Value = envId
    Next
    CriarEnvelopeDoGrupo = envId
    Exit Function

Falha:
    st = SignDocsBrasil.StatusDoErro(Err.Number)
    descErro = Err.Description
    For Each r In linhas
        If st >= 400 And st < 500 And st <> 429 Then ws.Cells(r, COL_CHAVE_ENV).ClearContents
        MarcarErro ws, CLng(r), "Não foi possível criar o envelope: " & descErro
    Next
End Function

Private Function AdicionarLinhaAoEnvelope(ByVal ws As Worksheet, ByVal r As Long, ByVal envId As String, ByVal ordem As Long) As Boolean
    Dim nome As String, email As String, documento As String, arquivo As String, perfil As String
    Dim msg As String, resp As Object, st As Long, descErro As String

    On Error GoTo Falha

    msg = ValidarLinha(ws, r, nome, email, documento, arquivo, perfil)
    If Len(msg) > 0 Then
        MarcarErro ws, r, msg
        Exit Function
    End If
    If Len(CStr(ws.Cells(r, COL_CHAVE).Value)) = 0 Then ws.Cells(r, COL_CHAVE).Value = SignDocsBrasil.NovoUuid()

    Set resp = SignDocsBrasil.AdicionarSignatarioEnvelope(envId, nome, email, documento, perfil, ordem, _
                                                          CStr(ws.Cells(r, COL_CHAVE).Value), ws.Parent.Name & "!" & r)
    RegistrarEnvio ws, r, resp, email
    AdicionarLinhaAoEnvelope = True
    Exit Function

Falha:
    st = SignDocsBrasil.StatusDoErro(Err.Number)
    descErro = Err.Description
    If st >= 400 And st < 500 And st <> 429 Then ws.Cells(r, COL_CHAVE).ClearContents
    If st = 409 Then
        descErro = descErro & " O envelope já foi criado com outro número de signatários: para mudar quem assina, cancele-o e reenvie."
    End If
    MarcarErro ws, r, descErro
End Function

' Grava o resultado de uma criação (sessão simples ou signatário de envelope).
Private Sub RegistrarEnvio(ByVal ws As Worksheet, ByVal r As Long, ByVal resp As Object, ByVal email As String)
    ws.Cells(r, COL_SESSAO).Value = SignDocsBrasil.Campo(resp, "sessionId")
    ws.Cells(r, COL_TRANSACAO).Value = SignDocsBrasil.Campo(resp, "transactionId")
    ws.Cells(r, COL_STATUS).Value = ST_AGUARDANDO
    ws.Cells(r, COL_ENVIADO).Value = Now
    If SignDocsBrasil.Campo(resp, "inviteDeferred") = "true" Then
        ws.Cells(r, COL_OBS).Value = "Na fila: o convite vai para " & email & " quando o signatário " & _
            SignDocsBrasil.Campo(resp, "invitedAfterSigner") & " assinar. Prazo: " & PrazoTexto(SignDocsBrasil.Campo(resp, "expiresAt")) & "."
    ElseIf SignDocsBrasil.Campo(resp, "inviteSent") = "true" Then
        ws.Cells(r, COL_OBS).Value = "Convite enviado para " & email & ". Prazo: " & PrazoTexto(SignDocsBrasil.Campo(resp, "expiresAt")) & "."
    Else
        ws.Cells(r, COL_OBS).Value = "Enviado, mas o envio do convite não foi confirmado. Use SignDocsBrasil_Reenviar nesta linha."
    End If
    PintarLinha ws, r, ST_AGUARDANDO
End Sub

'------------------------------------------------------------------------------
' Atualização, download, reenvio, cancelamento
'------------------------------------------------------------------------------
Private Function AtualizarLinha(ByVal ws As Worksheet, ByVal r As Long) As Boolean
    Dim resp As Object, apiStatus As String, novo As String, tx As String, ehEnvelope As Boolean

    On Error GoTo Falha
    ehEnvelope = (Len(CStr(ws.Cells(r, COL_ENVELOPE_ID).Value)) > 0)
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
        If ehEnvelope Then
            If Len(CStr(ws.Cells(r, COL_ASSINADO).Value)) = 0 Then
                ws.Cells(r, COL_OBS).Value = "Assinado. O PDF com todas as assinaturas é baixado quando todos do envelope assinarem."
            End If
        Else
            If Len(CStr(ws.Cells(r, COL_ASSINADO).Value)) = 0 Then BaixarAssinado ws, r
            ws.Cells(r, COL_OBS).Value = "Assinado."
        End If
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
    Dim urls As Object, base As String, destino As String, url As String, ext As String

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

    base = NomeBase(CStr(ws.Cells(r, COL_ARQUIVO).Value), ext)
    destino = PastaAssinados(ws) & "\" & NomeSeguro(base & " - " & CStr(ws.Cells(r, COL_NOME).Value) & " - assinado") & ext

    SignDocsBrasil.BaixarParaArquivo url, destino
    ws.Hyperlinks.Add Anchor:=ws.Cells(r, COL_ASSINADO), Address:=destino, TextToDisplay:=SignDocsBrasil.NomeDoArquivo(destino)
End Sub

' Todos do envelope assinaram: baixa o PDF com o carimbo de todas as
' assinaturas e liga o arquivo em todas as linhas. Documento que não é PDF:
' cada signatário tem seu .p7s, baixado linha a linha.
Private Function BaixarEnvelope(ByVal ws As Worksheet, ByVal linhas As Collection, ByVal envId As String) As Boolean
    Dim resp As Object, url As String, destino As String, r As Variant, base As String, arquivo As String

    On Error GoTo Falha
    arquivo = CStr(ws.Cells(linhas(1), COL_ARQUIVO).Value)
    If LCase$(Right$(Trim$(arquivo), 4)) <> ".pdf" Then
        For Each r In linhas
            If Len(CStr(ws.Cells(r, COL_ASSINADO).Value)) = 0 Then BaixarAssinado ws, CLng(r)
        Next
    Else
        Set resp = SignDocsBrasil.DocumentoCombinado(envId)
        url = SignDocsBrasil.Campo(resp, "downloadUrl")
        If Len(url) = 0 Then Err.Raise SignDocsBrasil.ERR_REDE, "SignDocsBrasil", "A API ainda não gerou o PDF do envelope. Rode SignDocsBrasil_Atualizar mais tarde."
        base = NomeBase(arquivo, ".pdf")
        destino = PastaAssinados(ws) & "\" & NomeSeguro(base & " - " & CStr(ws.Cells(linhas(1), COL_ENVELOPE).Value) & " - assinado") & ".pdf"
        SignDocsBrasil.BaixarParaArquivo url, destino
        For Each r In linhas
            ws.Hyperlinks.Add Anchor:=ws.Cells(r, COL_ASSINADO), Address:=destino, TextToDisplay:=SignDocsBrasil.NomeDoArquivo(destino)
        Next
    End If
    For Each r In linhas
        ws.Cells(r, COL_OBS).Value = "Assinado por todos do envelope."
        ws.Cells(r, COL_OBS).Font.Color = RGB(0, 0, 0)
    Next
    BaixarEnvelope = True
    Exit Function
Falha:
    For Each r In linhas
        ws.Cells(r, COL_OBS).Value = "Todos assinaram, mas o download falhou: " & Err.Description
        ws.Cells(r, COL_OBS).Font.Color = RGB(185, 28, 28)
    Next
End Function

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

Private Function CancelarEnvelopeLinhas(ByVal ws As Worksheet, ByVal linhas As Collection, ByVal envId As String) As Boolean
    Dim r As Variant
    On Error GoTo Falha
    SignDocsBrasil.CancelarEnvelope envId
    For Each r In linhas
        If ws.Cells(r, COL_STATUS).Value = ST_AGUARDANDO Then
            ws.Cells(r, COL_STATUS).Value = ST_CANCELADO
            ws.Cells(r, COL_OBS).Value = "Envelope cancelado em " & Format$(Now, "dd/mm/yyyy hh:mm") & "."
            PintarLinha ws, CLng(r), ST_CANCELADO
        End If
    Next
    CancelarEnvelopeLinhas = True
    Exit Function
Falha:
    For Each r In linhas
        If ws.Cells(r, COL_STATUS).Value = ST_AGUARDANDO Then
            ws.Cells(r, COL_OBS).Value = "Não foi possível cancelar o envelope: " & Err.Description
            ws.Cells(r, COL_OBS).Font.Color = RGB(185, 28, 28)
        End If
    Next
End Function

'------------------------------------------------------------------------------
' Auxiliares
'------------------------------------------------------------------------------

' Valida uma linha e devolve os valores normalizados. Devolve "" se estiver ok.
Private Function ValidarLinha(ByVal ws As Worksheet, ByVal r As Long, ByRef nome As String, ByRef email As String, _
        ByRef documento As String, ByRef arquivo As String, ByRef perfil As String) As String
    nome = Trim$(CStr(ws.Cells(r, COL_NOME).Value))
    email = LCase$(Trim$(CStr(ws.Cells(r, COL_EMAIL).Value)))
    documento = DigitosDocumento(ws.Cells(r, COL_DOC))
    arquivo = CaminhoArquivo(ws, CStr(ws.Cells(r, COL_ARQUIVO).Value))
    perfil = CodigoPerfil(CStr(ws.Cells(r, COL_PERFIL).Value))

    If Len(nome) = 0 Then
        ValidarLinha = "Informe o nome do signatário."
    ElseIf InStr(email, "@") < 2 Or InStr(email, " ") > 0 Then
        ValidarLinha = "E-mail inválido."
    ElseIf email = LCase$(SignDocsBrasil.ConfigLer("RemetenteEmail")) Then
        ValidarLinha = "O signatário é você (mesmo e-mail do remetente): o convite não seria enviado. Assine seus próprios documentos pelo app ou pelo painel."
    ElseIf Len(documento) <> 11 And Len(documento) <> 14 Then
        ValidarLinha = "CPF (11 dígitos) ou CNPJ (14 dígitos) inválido."
    ElseIf Len(arquivo) = 0 Then
        ValidarLinha = "Informe o arquivo."
    ElseIf Len(Dir$(arquivo)) = 0 Then
        ValidarLinha = "Arquivo não encontrado: " & arquivo
    ElseIf Len(perfil) = 0 Then
        ValidarLinha = "Escolha o tipo de assinatura na lista."
    End If
End Function

Private Function LinhaPendente(ByVal ws As Worksheet, ByVal r As Long) As Boolean
    Dim status As String
    status = CStr(ws.Cells(r, COL_STATUS).Value)
    LinhaPendente = Len(Trim$(CStr(ws.Cells(r, COL_NOME).Value))) > 0 _
                    And Len(CStr(ws.Cells(r, COL_SESSAO).Value)) = 0 _
                    And (status = "" Or status = ST_ERRO)
End Function

Private Function RotuloEnvelope(ByVal ws As Worksheet, ByVal r As Long) As String
    RotuloEnvelope = Trim$(CStr(ws.Cells(r, COL_ENVELOPE).Value))
End Function

' nome do envelope (minúsculas) -> Collection de linhas, na ordem da planilha
Private Function GruposDeEnvelope(ByVal ws As Worksheet) As Object
    Dim d As Object, r As Long, ultima As Long, k As String
    Set d = CreateObject("Scripting.Dictionary")
    ultima = UltimaLinha(ws)
    For r = 2 To ultima
        k = LCase$(RotuloEnvelope(ws, r))
        If Len(k) > 0 And Len(Trim$(CStr(ws.Cells(r, COL_NOME).Value))) > 0 Then
            If Not d.Exists(k) Then d.Add k, New Collection
            d(k).Add r
        End If
    Next
    Set GruposDeEnvelope = d
End Function

' ID do envelope -> Collection de linhas
Private Function LinhasPorEnvelopeId(ByVal ws As Worksheet) As Object
    Dim d As Object, r As Long, ultima As Long, k As String
    Set d = CreateObject("Scripting.Dictionary")
    ultima = UltimaLinha(ws)
    For r = 2 To ultima
        k = CStr(ws.Cells(r, COL_ENVELOPE_ID).Value)
        If Len(k) > 0 Then
            If Not d.Exists(k) Then d.Add k, New Collection
            d(k).Add r
        End If
    Next
    Set LinhasPorEnvelopeId = d
End Function

Private Function GrupoTemPendente(ByVal ws As Worksheet, ByVal linhas As Collection) As Boolean
    Dim r As Variant
    For Each r In linhas
        If LinhaPendente(ws, CLng(r)) Then
            GrupoTemPendente = True
            Exit Function
        End If
    Next
End Function

Private Function EnvelopeConcluidoSemArquivo(ByVal ws As Worksheet, ByVal linhas As Collection) As Boolean
    Dim r As Variant, faltaArquivo As Boolean
    For Each r In linhas
        If ws.Cells(r, COL_STATUS).Value <> ST_ASSINADO Then Exit Function
        If Len(CStr(ws.Cells(r, COL_ASSINADO).Value)) = 0 Then faltaArquivo = True
    Next
    EnvelopeConcluidoSemArquivo = faltaArquivo
End Function

Private Function AbaSignDocs() As Worksheet
    On Error Resume Next
    Set AbaSignDocs = ActiveWorkbook.Worksheets(NOME_ABA)
    On Error GoTo 0
    If AbaSignDocs Is Nothing Then
        MsgBox "Não há aba """ & NOME_ABA & """ nesta pasta de trabalho. Rode SignDocsBrasil_CriarPlanilha.", vbExclamation, "SignDocs Brasil"
    End If
End Function

Private Function PreparadoParaEnviar() As Boolean
    If Not SignDocsBrasil.CredencialConfigurada() Then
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
    For Each col In Array(COL_STATUS, COL_ENVIADO, COL_CONCLUIDO, COL_ASSINADO, COL_OBS, COL_SESSAO, COL_TRANSACAO, _
                          COL_ENVELOPE_ID, COL_CHAVE, COL_CHAVE_ENV)
        ws.Cells(r, col).ClearContents
    Next
    ws.Cells(r, COL_ASSINADO).Hyperlinks.Delete
    ws.Cells(r, COL_STATUS).Interior.Pattern = xlNone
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

Private Function PastaAssinados(ByVal ws As Worksheet) As String
    Dim pasta As String
    pasta = ws.Parent.Path
    If Len(pasta) = 0 Then Err.Raise SignDocsBrasil.ERR_CONFIG, "SignDocsBrasil", "Salve a planilha antes: os arquivos assinados vão para a pasta ""Assinados"" ao lado dela."
    pasta = pasta & "\Assinados"
    If Len(Dir$(pasta, vbDirectory)) = 0 Then MkDir pasta
    PastaAssinados = pasta
End Function

' Nome do arquivo sem a extensão .pdf, quando o destino também é .pdf
Private Function NomeBase(ByVal caminho As String, ByVal ext As String) As String
    NomeBase = SignDocsBrasil.NomeDoArquivo(Trim$(caminho))
    If ext = ".pdf" And LCase$(Right$(NomeBase, 4)) = ".pdf" Then NomeBase = Left$(NomeBase, Len(NomeBase) - 4)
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

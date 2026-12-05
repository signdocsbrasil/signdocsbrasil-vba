Attribute VB_Name = "SignDocsBrasil"
'==============================================================================
' SignDocs Brasil - cliente VBA da API (núcleo)
'
' Funciona no Excel e no Access para Windows (usa WinHTTP, ADODB e MSXML, que
' vêm com o Windows). Não exige nenhuma referência marcada em
' Ferramentas > Referências: tudo é criado com CreateObject.
'
' Este módulo não depende do Excel. As macros da planilha ficam em
' SignDocsBrasilPlanilha.bas.
'
' Licença MIT - https://github.com/signdocsbrasil/signdocsbrasil-vba
'==============================================================================
Option Explicit
Option Private Module

Public Const SIGNDOCS_VBA_VERSION As String = "0.3.0"

Private Const APP_REGISTRO As String = "SignDocsBrasil"
Private Const SECAO_REGISTRO As String = "Config"
Private Const CHAVE_SEGREDO As String = "ClientSecretDpapi"      ' client_secret cifrado (DPAPI)
Private Const CHAVE_SEGREDO_LEGADO As String = "ClientSecret"    ' texto puro, até a 0.2.0
Private Const DPAPI_ENTROPIA As String = "SignDocsBrasil-VBA/client_secret"
Private Const CRYPTPROTECT_UI_FORBIDDEN As Long = 1
Private Const URL_PROD As String = "https://api.signdocs.com.br"
Private Const URL_HML As String = "https://api-hml.signdocs.com.br"
Private Const ESCOPOS As String = "transactions:read transactions:write"
Private Const MAX_TENTATIVAS As Long = 4
Private Const TAMANHO_MAX_DOC As Long = 10485760   ' 10 MB, limite da API

' Números de erro levantados por este módulo
Public Const ERR_CONFIG As Long = vbObjectError + 100
Public Const ERR_REDE As Long = vbObjectError + 101
Public Const ERR_JSON As Long = vbObjectError + 102
Public Const ERR_ARQUIVO As Long = vbObjectError + 103
Private Const ERR_HTTP_BASE As Long = vbObjectError + 512   ' + status HTTP

Private Type GUID_T
    Data1 As Long
    Data2 As Integer
    Data3 As Integer
    Data4(0 To 7) As Byte
End Type

' Estrutura DATA_BLOB da DPAPI (crypt32)
Private Type DATA_BLOB
    cbData As Long
#If VBA7 Then
    pbData As LongPtr
#Else
    pbData As Long
#End If
End Type

#If VBA7 Then
Private Declare PtrSafe Function CoCreateGuid Lib "ole32" (ByRef pguid As GUID_T) As Long
Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Private Declare PtrSafe Function CryptProtectData Lib "crypt32" (ByRef pDataIn As DATA_BLOB, ByVal szDataDescr As LongPtr, _
    ByRef pOptionalEntropy As DATA_BLOB, ByVal pvReserved As LongPtr, ByVal pPromptStruct As LongPtr, _
    ByVal dwFlags As Long, ByRef pDataOut As DATA_BLOB) As Long
Private Declare PtrSafe Function CryptUnprotectData Lib "crypt32" (ByRef pDataIn As DATA_BLOB, ByVal ppszDataDescr As LongPtr, _
    ByRef pOptionalEntropy As DATA_BLOB, ByVal pvReserved As LongPtr, ByVal pPromptStruct As LongPtr, _
    ByVal dwFlags As Long, ByRef pDataOut As DATA_BLOB) As Long
Private Declare PtrSafe Function LocalFree Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByRef Destination As Any, ByVal Source As LongPtr, ByVal Length As LongPtr)
#Else
Private Declare Function CoCreateGuid Lib "ole32" (ByRef pguid As GUID_T) As Long
Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Private Declare Function CryptProtectData Lib "crypt32" (ByRef pDataIn As DATA_BLOB, ByVal szDataDescr As Long, _
    ByRef pOptionalEntropy As DATA_BLOB, ByVal pvReserved As Long, ByVal pPromptStruct As Long, _
    ByVal dwFlags As Long, ByRef pDataOut As DATA_BLOB) As Long
Private Declare Function CryptUnprotectData Lib "crypt32" (ByRef pDataIn As DATA_BLOB, ByVal ppszDataDescr As Long, _
    ByRef pOptionalEntropy As DATA_BLOB, ByVal pvReserved As Long, ByVal pPromptStruct As Long, _
    ByVal dwFlags As Long, ByRef pDataOut As DATA_BLOB) As Long
Private Declare Function LocalFree Lib "kernel32" (ByVal hMem As Long) As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByRef Destination As Any, ByVal Source As Long, ByVal Length As Long)
#End If

' Token em memória (some quando o projeto VBA é reiniciado, o que é o desejado)
Private mToken As String
Private mTokenExpira As Date
Private mTokenChave As String

' Estado do leitor de JSON
Private jTxt As String
Private jPos As Long
Private jLen As Long

'------------------------------------------------------------------------------
' Configuração
'
' Fica no registro do Windows do usuário (HKCU\Software\VB and VBA Program
' Settings\SignDocsBrasil), NUNCA dentro da planilha: planilhas são copiadas,
' anexadas em e-mail e compartilhadas, e a credencial iria junto.
'
' O client_secret é gravado cifrado com a DPAPI do Windows (CryptProtectData,
' escopo do usuário): só o mesmo usuário, no mesmo computador, consegue
' decifrá-lo. Copiar a chave do registro para outra máquina ou outro login não
' revela o segredo. Versões até a 0.2.0 gravavam em texto; o valor antigo é
' cifrado e apagado na primeira leitura.
'------------------------------------------------------------------------------
Public Function ConfigLer(ByVal chave As String, Optional ByVal padrao As String = "") As String
    If chave = "ClientSecret" Then
        ConfigLer = SegredoLer()
    Else
        ConfigLer = GetSetting(APP_REGISTRO, SECAO_REGISTRO, chave, padrao)
    End If
End Function

Public Sub ConfigGravar(ByVal chave As String, ByVal valor As String)
    If chave = "ClientSecret" Then
        SegredoGravar valor
    Else
        SaveSetting APP_REGISTRO, SECAO_REGISTRO, chave, valor
    End If
    If chave = "ClientId" Or chave = "ClientSecret" Or chave = "Ambiente" Then InvalidarToken
End Sub

' Há credencial gravada? Não decifra o segredo.
Public Function CredencialConfigurada() As Boolean
    CredencialConfigurada = Len(GetSetting(APP_REGISTRO, SECAO_REGISTRO, "ClientId", "")) > 0 And _
        (Len(GetSetting(APP_REGISTRO, SECAO_REGISTRO, CHAVE_SEGREDO, "")) > 0 Or _
         Len(GetSetting(APP_REGISTRO, SECAO_REGISTRO, CHAVE_SEGREDO_LEGADO, "")) > 0)
End Function

' Apaga client_id e client_secret deste usuário (computador compartilhado,
' troca de funcionário, credencial revogada). Remetente e prazos ficam.
Public Sub EsquecerCredencial()
    ApagarConfig "ClientId"
    ApagarConfig CHAVE_SEGREDO
    ApagarConfig CHAVE_SEGREDO_LEGADO
    InvalidarToken
End Sub

Private Function SegredoLer() As String
    Dim protegido As String, legado As String

    protegido = GetSetting(APP_REGISTRO, SECAO_REGISTRO, CHAVE_SEGREDO, "")
    If Len(protegido) > 0 Then
        SegredoLer = DpapiAbrir(protegido)
        Exit Function
    End If

    legado = GetSetting(APP_REGISTRO, SECAO_REGISTRO, CHAVE_SEGREDO_LEGADO, "")
    If Len(legado) > 0 Then
        SegredoGravar legado     ' cifra e apaga o texto puro
        SegredoLer = legado
    End If
End Function

Private Sub SegredoGravar(ByVal valor As String)
    If Len(valor) = 0 Then
        ApagarConfig CHAVE_SEGREDO
    Else
        SaveSetting APP_REGISTRO, SECAO_REGISTRO, CHAVE_SEGREDO, DpapiProteger(valor)
    End If
    ApagarConfig CHAVE_SEGREDO_LEGADO
End Sub

Private Sub ApagarConfig(ByVal chave As String)
    On Error Resume Next    ' DeleteSetting falha quando a chave não existe
    DeleteSetting APP_REGISTRO, SECAO_REGISTRO, chave
    On Error GoTo 0
End Sub

Private Function DpapiProteger(ByVal texto As String) As String
    Dim entrada() As Byte, entropia() As Byte, saida() As Byte
    Dim bEntrada As DATA_BLOB, bEntropia As DATA_BLOB, bSaida As DATA_BLOB, erro As Long

    ExigirWindows
    entrada = texto              ' UTF-16LE, sem perda
    entropia = DPAPI_ENTROPIA
    bEntrada.cbData = UBound(entrada) + 1
    bEntrada.pbData = VarPtr(entrada(0))
    bEntropia.cbData = UBound(entropia) + 1
    bEntropia.pbData = VarPtr(entropia(0))

    If CryptProtectData(bEntrada, 0, bEntropia, 0, 0, CRYPTPROTECT_UI_FORBIDDEN, bSaida) = 0 Then
        erro = Err.LastDllError
        Err.Raise ERR_CONFIG, "SignDocsBrasil", "O Windows não conseguiu proteger o client_secret (DPAPI, erro " & erro & "). Nada foi gravado."
    End If
    ReDim saida(0 To bSaida.cbData - 1)
    CopyMemory saida(0), bSaida.pbData, bSaida.cbData
    LocalFree bSaida.pbData
    DpapiProteger = BytesParaBase64(saida)
End Function

Private Function DpapiAbrir(ByVal base64 As String) As String
    Dim entrada() As Byte, entropia() As Byte, saida() As Byte
    Dim bEntrada As DATA_BLOB, bEntropia As DATA_BLOB, bSaida As DATA_BLOB, ok As Boolean

    ExigirWindows
    On Error Resume Next
    entrada = Base64ParaBytes(base64)
    ok = (Err.Number = 0)
    On Error GoTo 0
    If ok Then
        entropia = DPAPI_ENTROPIA
        bEntrada.cbData = UBound(entrada) + 1
        bEntrada.pbData = VarPtr(entrada(0))
        bEntropia.cbData = UBound(entropia) + 1
        bEntropia.pbData = VarPtr(entropia(0))
        ok = (CryptUnprotectData(bEntrada, 0, bEntropia, 0, 0, CRYPTPROTECT_UI_FORBIDDEN, bSaida) <> 0)
    End If
    If Not ok Then
        Err.Raise ERR_CONFIG, "SignDocsBrasil", "O client_secret gravado não pode ser lido por este usuário neste computador " & _
            "(ele é protegido pelo Windows). Rode SignDocsBrasil_Configurar e informe o client_secret de novo."
    End If

    If bSaida.cbData > 0 Then
        ReDim saida(0 To bSaida.cbData - 1)
        CopyMemory saida(0), bSaida.pbData, bSaida.cbData
        DpapiAbrir = saida
    End If
    LocalFree bSaida.pbData
End Function

Private Function NovoXmlBase64() As Object
    Dim xml As Object
    On Error Resume Next
    Set xml = CreateObject("MSXML2.DOMDocument.6.0")
    If xml Is Nothing Then Set xml = CreateObject("MSXML2.DOMDocument")
    On Error GoTo 0
    Set NovoXmlBase64 = xml.createElement("b64")
    NovoXmlBase64.DataType = "bin.base64"
End Function

Private Function BytesParaBase64(ByRef b() As Byte) As String
    Dim el As Object
    Set el = NovoXmlBase64()
    el.nodeTypedValue = b
    BytesParaBase64 = Replace(Replace(el.Text, vbLf, ""), vbCr, "")
End Function

Private Function Base64ParaBytes(ByVal s As String) As Byte()
    Dim el As Object
    Set el = NovoXmlBase64()
    el.Text = s
    Base64ParaBytes = el.nodeTypedValue
End Function

Public Function Ambiente() As String
    If UCase$(ConfigLer("Ambiente", "HML")) = "PROD" Then Ambiente = "PROD" Else Ambiente = "HML"
End Function

Public Function UrlBase() As String
    If Ambiente() = "PROD" Then UrlBase = URL_PROD Else UrlBase = URL_HML
End Function

' Prazo dos envelopes (vários signatários): até 7 dias. Padrão 7 dias.
Public Function ExpiraMinutosEnvelope() As Long
    Dim v As Long
    v = Val(ConfigLer("ExpiraMinutosEnvelope", "10080"))
    If v < 5 Then v = 5
    If v > 10080 Then v = 10080
    ExpiraMinutosEnvelope = v
End Function

Public Function ExpiraMinutos() As Long
    Dim v As Long
    v = Val(ConfigLer("ExpiraMinutos", "1440"))
    If v < 5 Then v = 5
    If v > 1440 Then v = 1440
    ExpiraMinutos = v
End Function

'------------------------------------------------------------------------------
' API: sessões de assinatura (assinatura expressa)
'------------------------------------------------------------------------------

' Cria uma sessão de assinatura para UM signatário e UM documento.
' documento = CPF (11 dígitos) ou CNPJ (14 dígitos), só números.
' perfil = CLICK_ONLY, CLICK_PLUS_OTP ou DIGITAL_CERTIFICATE (entre outros da API).
' chaveIdempotencia = UUID; repetir a mesma chave com o mesmo conteúdo em 24h
'   devolve a sessão original em vez de criar outra.
' Devolve o JSON da resposta (Scripting.Dictionary).
'
' A resposta traz "url" e "clientSecret". Juntos, eles são a credencial de
' assinatura do signatário: não grave nem exiba esses valores. O convite vai
' por e-mail ao signatário quando o remetente (owner) está configurado.
Public Function CriarSessao(ByVal nome As String, ByVal email As String, ByVal documento As String, _
        ByVal perfil As String, ByVal caminhoArquivo As String, ByVal chaveIdempotencia As String, _
        Optional ByVal referencia As String = "") As Object
    Dim corpo As String

    corpo = "{""purpose"":""DOCUMENT_SIGNATURE""" & _
            ",""policy"":{""profile"":" & JsonStr(perfil) & "}" & _
            ",""signer"":" & JsonSignatario(nome, email, documento) & JsonRemetente() & _
            "," & JsonDocumento(caminhoArquivo) & _
            ",""locale"":""pt-BR""" & _
            ",""expiresInMinutes"":" & CStr(ExpiraMinutos()) & _
            "," & JsonMetadados(referencia) & _
            "}"

    Set CriarSessao = Chamar("POST", "/v1/signing-sessions", corpo, chaveIdempotencia, True)
End Function

'------------------------------------------------------------------------------
' API: envelopes (um documento, de 2 a 100 signatários)
'
' Fluxo: CriarEnvelope (sobe o documento uma vez) e depois uma chamada de
' AdicionarSignatarioEnvelope por signatário. O número de signatários é fixado
' na criação. Em envelope sequencial, a própria SignDocs segura o convite de
' cada signatário até o anterior assinar.
'------------------------------------------------------------------------------
Public Function CriarEnvelope(ByVal caminhoArquivo As String, ByVal totalSignatarios As Long, _
        ByVal sequencial As Boolean, ByVal chaveIdempotencia As String, _
        Optional ByVal referencia As String = "") As Object
    Dim corpo As String
    corpo = "{""signingMode"":" & IIf(sequencial, """SEQUENTIAL""", """PARALLEL""") & _
            ",""totalSigners"":" & CStr(totalSignatarios) & _
            "," & JsonDocumento(caminhoArquivo) & JsonRemetente() & _
            ",""locale"":""pt-BR""" & _
            ",""expiresInMinutes"":" & CStr(ExpiraMinutosEnvelope()) & _
            "," & JsonMetadados(referencia) & _
            "}"
    Set CriarEnvelope = Chamar("POST", "/v1/envelopes", corpo, chaveIdempotencia, True)
End Function

' ordem = signerIndex (1..N). Em envelope sequencial define quem assina primeiro.
Public Function AdicionarSignatarioEnvelope(ByVal envelopeId As String, ByVal nome As String, _
        ByVal email As String, ByVal documento As String, ByVal perfil As String, _
        ByVal ordem As Long, ByVal chaveIdempotencia As String, _
        Optional ByVal referencia As String = "") As Object
    Dim corpo As String
    corpo = "{""purpose"":""DOCUMENT_SIGNATURE""" & _
            ",""policy"":{""profile"":" & JsonStr(perfil) & "}" & _
            ",""signer"":" & JsonSignatario(nome, email, documento) & _
            ",""signerIndex"":" & CStr(ordem) & _
            "," & JsonMetadados(referencia) & _
            "}"
    Set AdicionarSignatarioEnvelope = Chamar("POST", "/v1/envelopes/" & UrlEncode(envelopeId) & "/sessions", _
                                             corpo, chaveIdempotencia, True)
End Function

Public Function ConsultarEnvelope(ByVal envelopeId As String) As Object
    Set ConsultarEnvelope = Chamar("GET", "/v1/envelopes/" & UrlEncode(envelopeId), "", "", True)
End Function

' Cancela os signatários pendentes; assinaturas já feitas são preservadas.
Public Function CancelarEnvelope(ByVal envelopeId As String) As Object
    Set CancelarEnvelope = Chamar("POST", "/v1/envelopes/" & UrlEncode(envelopeId) & "/cancel", "", "", False)
End Function

' Gera (ou recupera) o PDF com as assinaturas de todos. Só depois que todos
' assinaram. Devolve downloadUrl, válida por 1 hora.
Public Function DocumentoCombinado(ByVal envelopeId As String) As Object
    Set DocumentoCombinado = Chamar("POST", "/v1/envelopes/" & UrlEncode(envelopeId) & "/combined-stamp", "", "", True)
End Function

'------------------------------------------------------------------------------
' Pedaços de JSON compartilhados
'------------------------------------------------------------------------------
Private Function JsonSignatario(ByVal nome As String, ByVal email As String, ByVal documento As String) As String
    Dim s As String
    s = "{""name"":" & JsonStr(nome) & ",""email"":" & JsonStr(email) & _
        ",""userExternalId"":" & JsonStr(documento)
    If Len(documento) = 14 Then
        s = s & ",""cnpj"":" & JsonStr(documento)
    Else
        s = s & ",""cpf"":" & JsonStr(documento)
    End If
    JsonSignatario = s & "}"
End Function

' ",owner:{...}" quando o remetente está configurado; vazio caso contrário.
' Sem owner a SignDocs não manda convite por e-mail.
Private Function JsonRemetente() As String
    Dim remEmail As String
    remEmail = ConfigLer("RemetenteEmail")
    If Len(remEmail) > 0 Then
        JsonRemetente = ",""owner"":{""name"":" & JsonStr(ConfigLer("RemetenteNome")) & ",""email"":" & JsonStr(remEmail) & "}"
    End If
End Function

Private Function JsonDocumento(ByVal caminhoArquivo As String) As String
    JsonDocumento = """document"":{""content"":""" & ArquivoBase64(caminhoArquivo) & _
                    """,""filename"":" & JsonStr(NomeDoArquivo(caminhoArquivo)) & "}"
End Function

Private Function JsonMetadados(ByVal referencia As String) As String
    JsonMetadados = """metadata"":{""origem"":""signdocsbrasil-vba""" & _
                    IIf(Len(referencia) > 0, ",""referencia"":" & JsonStr(referencia), "") & "}"
End Function

' Consulta leve de status: sessionId, transactionId, status, completedAt, evidenceId.
Public Function StatusSessao(ByVal sessionId As String) As Object
    Set StatusSessao = Chamar("GET", "/v1/signing-sessions/" & UrlEncode(sessionId) & "/status", "", "", True)
End Function

' Reenvia o convite por e-mail (só sessões ACTIVE; a API limita a 1 por minuto por sessão).
Public Function ReenviarConvite(ByVal sessionId As String) As Object
    Set ReenviarConvite = Chamar("POST", "/v1/signing-sessions/" & UrlEncode(sessionId) & "/resend-invite", "", "", False)
End Function

' Cancela uma sessão ainda não assinada.
Public Function CancelarSessao(ByVal sessionId As String) As Object
    Set CancelarSessao = Chamar("POST", "/v1/signing-sessions/" & UrlEncode(sessionId) & "/cancel", "", "", False)
End Function

' URLs temporárias de download: signedUrl (PDF assinado), signatureUrl (.p7s),
' originalUrl. Os endereços expiram em poucos minutos: baixe logo.
Public Function UrlsDownload(ByVal transactionId As String) As Object
    Set UrlsDownload = Chamar("GET", "/v1/transactions/" & UrlEncode(transactionId) & "/download", "", "", True)
End Function

' Baixa uma URL pré-assinada para um arquivo local (sem cabeçalho Authorization:
' a URL já carrega a autorização e o armazenamento recusaria um segundo).
Public Sub BaixarParaArquivo(ByVal url As String, ByVal destino As String)
    Dim h As Object, st As Object, tentativa As Long, ok As Boolean, msg As String
    ExigirWindows
    For tentativa = 1 To MAX_TENTATIVAS
        On Error Resume Next
        Set h = NovaRequisicao("GET", url)
        h.Send
        If Err.Number <> 0 Then
            msg = Err.Description
            Err.Clear
        ElseIf h.Status = 200 Then
            ok = True
        Else
            msg = "HTTP " & h.Status
        End If
        On Error GoTo 0
        If ok Then Exit For
        If tentativa < MAX_TENTATIVAS Then Pausa 2 ^ tentativa
    Next
    If Not ok Then Err.Raise ERR_REDE, "SignDocsBrasil", "Falha ao baixar o arquivo: " & msg

    Set st = CreateObject("ADODB.Stream")
    st.Type = 1
    st.Open
    st.Write h.ResponseBody
    st.SaveToFile destino, 2
    st.Close
End Sub

'------------------------------------------------------------------------------
' Autenticação (OAuth2 client_credentials com client_secret)
'------------------------------------------------------------------------------
Public Sub InvalidarToken()
    mToken = ""
    mTokenChave = ""
End Sub

Public Function TokenAcesso() As String
    Dim clientId As String, clientSecret As String, chave As String
    Dim corpo As String, txt As String, status As Long, retryAfter As Long, erroRede As String
    Dim tentativa As Long, d As Object, expira As Double

    ExigirWindows
    clientId = ConfigLer("ClientId")
    clientSecret = ConfigLer("ClientSecret")
    If Len(clientId) = 0 Or Len(clientSecret) = 0 Then
        Err.Raise ERR_CONFIG, "SignDocsBrasil", "Credencial da API não configurada. Rode a macro SignDocsBrasil_Configurar."
    End If

    chave = UrlBase() & "|" & clientId
    If Len(mToken) > 0 And chave = mTokenChave And Now < mTokenExpira Then
        TokenAcesso = mToken
        Exit Function
    End If

    corpo = "grant_type=client_credentials" & _
            "&client_id=" & UrlEncode(clientId) & _
            "&client_secret=" & UrlEncode(clientSecret) & _
            "&scope=" & UrlEncode(ESCOPOS)

    For tentativa = 1 To MAX_TENTATIVAS
        txt = TentarHttp("POST", UrlBase() & "/oauth2/token", corpo, "application/x-www-form-urlencoded", "", "", status, retryAfter, erroRede)
        If Len(erroRede) = 0 And status = 200 Then Exit For
        If Len(erroRede) = 0 And Not EhTemporario(status) Then Exit For
        If tentativa < MAX_TENTATIVAS Then Pausa TempoEspera(tentativa, retryAfter)
    Next

    If Len(erroRede) > 0 Then Err.Raise ERR_REDE, "SignDocsBrasil", "Falha de rede ao autenticar: " & erroRede
    If status <> 200 Then
        If status = 400 Or status = 401 Then
            Err.Raise ERR_HTTP_BASE + status, "SignDocsBrasil", "Credencial recusada pela API (" & Ambiente() & "): " & _
                MensagemErro(status, txt) & ". Confira client_id, client_secret e o ambiente em SignDocsBrasil_Configurar."
        End If
        Err.Raise ERR_HTTP_BASE + status, "SignDocsBrasil", "Falha ao autenticar: " & MensagemErro(status, txt)
    End If

    Set d = JsonParse(txt)
    mToken = Campo(d, "access_token")
    expira = Val(Campo(d, "expires_in"))
    If expira < 120 Then expira = 120
    mTokenExpira = Now + (expira - 60) / 86400#
    mTokenChave = chave
    TokenAcesso = mToken
End Function

'------------------------------------------------------------------------------
' Chamada HTTP com tentativas
'
' Repete em falha de rede, 429 e 502/503/504. Escritas só são repetidas quando
' podeRepetir = True, o que o chamador só deve pedir se houver chave de
' idempotência (ou se a operação for uma leitura). Um 429 sempre pode ser
' repetido: a API recusa antes de gravar qualquer coisa.
'------------------------------------------------------------------------------
Private Function Chamar(ByVal metodo As String, ByVal caminho As String, ByVal corpoJson As String, _
        ByVal chaveIdempotencia As String, ByVal podeRepetir As Boolean) As Object
    Dim tentativa As Long, status As Long, retryAfter As Long, txt As String, erroRede As String
    Dim renovouToken As Boolean, repetir As Boolean, token As String

    tentativa = 0
    Do
        tentativa = tentativa + 1
        token = TokenAcesso()
        txt = TentarHttp(metodo, UrlBase() & caminho, corpoJson, "application/json", token, chaveIdempotencia, status, retryAfter, erroRede)

        repetir = False
        If Len(erroRede) > 0 Then
            repetir = podeRepetir
        ElseIf status >= 200 And status < 300 Then
            If Len(Trim$(txt)) > 0 Then Set Chamar = JsonParse(txt)
            Exit Function
        ElseIf status = 401 And Not renovouToken Then
            ' Token expirou entre a leitura do cache e a chamada: pede outro, uma vez.
            renovouToken = True
            InvalidarToken
            repetir = True
            tentativa = tentativa - 1
        ElseIf status = 429 Then
            repetir = True
        ElseIf status = 502 Or status = 503 Or status = 504 Then
            repetir = podeRepetir
        End If

        If Not repetir Or tentativa >= MAX_TENTATIVAS Then Exit Do
        If Not (status = 401) Then Pausa TempoEspera(tentativa, retryAfter)
    Loop

    If Len(erroRede) > 0 Then Err.Raise ERR_REDE, "SignDocsBrasil", "Falha de rede: " & erroRede
    Err.Raise ERR_HTTP_BASE + status, "SignDocsBrasil", MensagemErro(status, txt)
End Function

' Status HTTP de um erro levantado por este módulo (0 se não for erro HTTP).
Public Function StatusDoErro(ByVal numeroErro As Long) As Long
    Dim s As Long
    s = numeroErro - ERR_HTTP_BASE
    If s >= 100 And s <= 599 Then StatusDoErro = s
End Function

Private Function EhTemporario(ByVal status As Long) As Boolean
    EhTemporario = (status = 429 Or status = 502 Or status = 503 Or status = 504)
End Function

Private Function TempoEspera(ByVal tentativa As Long, ByVal retryAfter As Long) As Long
    If retryAfter > 0 Then
        TempoEspera = IIf(retryAfter > 60, 60, retryAfter)
    Else
        TempoEspera = 2 ^ tentativa
    End If
End Function

' Faz uma requisição e devolve o corpo da resposta. Falhas de transporte
' (DNS, conexão, tempo esgotado) vão para erroRede em vez de levantar erro.
Private Function TentarHttp(ByVal metodo As String, ByVal url As String, ByVal corpo As String, _
        ByVal tipoConteudo As String, ByVal token As String, ByVal chaveIdempotencia As String, _
        ByRef status As Long, ByRef retryAfter As Long, ByRef erroRede As String) As String
    Dim h As Object
    status = 0
    retryAfter = 0
    erroRede = ""
    On Error GoTo Falha
    Set h = NovaRequisicao(metodo, url)
    h.SetRequestHeader "Accept", "application/json"
    If Len(token) > 0 Then h.SetRequestHeader "Authorization", "Bearer " & token
    If Len(chaveIdempotencia) > 0 Then h.SetRequestHeader "X-Idempotency-Key", chaveIdempotencia
    If Len(corpo) > 0 Then
        h.SetRequestHeader "Content-Type", tipoConteudo
        h.Send Utf8Bytes(corpo)
    Else
        h.Send
    End If
    status = h.Status
    retryAfter = Val(CabecalhoResposta(h, "Retry-After"))
    TentarHttp = Utf8Texto(h.ResponseBody)
    Exit Function
Falha:
    erroRede = Err.Description
    If Len(erroRede) = 0 Then erroRede = "erro " & Err.Number
End Function

Private Function NovaRequisicao(ByVal metodo As String, ByVal url As String) As Object
    Dim h As Object
    Set h = CreateObject("WinHttp.WinHttpRequest.5.1")
    h.SetTimeouts 15000, 15000, 120000, 120000
    ' WinHttpRequestOption_SecureProtocols (9): TLS 1.2 (&H800) + TLS 1.3 (&H2000).
    ' Windows sem TLS 1.3 recusa o valor combinado; aí fica só o 1.2. Se nem isso
    ' for aceito, vale o padrão do sistema (que no Windows 10+ já inclui o 1.2).
    On Error Resume Next
    h.Option(9) = &H2800
    If Err.Number <> 0 Then
        Err.Clear
        h.Option(9) = &H800
    End If
    On Error GoTo 0
    h.Open metodo, url, False
    h.SetRequestHeader "User-Agent", "signdocs-brasil-vba/" & SIGNDOCS_VBA_VERSION & " (" & Application.Name & ")"
    Set NovaRequisicao = h
End Function

Private Function CabecalhoResposta(ByVal h As Object, ByVal nome As String) As String
    On Error Resume Next
    CabecalhoResposta = h.GetResponseHeader(nome)
End Function

Private Function MensagemErro(ByVal status As Long, ByVal txt As String) As String
    Dim d As Object, detalhe As String
    On Error Resume Next
    Set d = JsonParse(txt)
    On Error GoTo 0
    If Not d Is Nothing Then
        detalhe = Campo(d, "detail")
        If Len(detalhe) = 0 Then detalhe = Campo(d, "title")
    End If
    If Len(detalhe) = 0 Then detalhe = Left$(Trim$(txt), 200)
    Select Case status
    Case 429: If Len(detalhe) = 0 Then detalhe = "limite de requisições atingido; tente de novo em instantes"
    Case 409: detalhe = detalhe & " (se você alterou a linha, limpe a coluna da chave e envie de novo)"
    End Select
    MensagemErro = "HTTP " & status & ": " & detalhe
End Function

'------------------------------------------------------------------------------
' Utilitários
'------------------------------------------------------------------------------
Public Sub ExigirWindows()
#If Mac Then
    Err.Raise ERR_CONFIG, "SignDocsBrasil", "O módulo SignDocs Brasil para VBA funciona apenas no Office para Windows."
#End If
End Sub

Public Sub Pausa(ByVal segundos As Double)
    Dim fim As Double
    fim = Timer + segundos
    Do While Timer < fim
        Sleep 100
        DoEvents
        If Timer < fim - segundos - 1 Then Exit Do   ' virou a meia-noite
    Loop
End Sub

' UUID v4 aleatório (CoCreateGuid), em minúsculas.
Public Function NovoUuid() As String
    Dim g As GUID_T, i As Long, s As String
    If CoCreateGuid(g) <> 0 Then Err.Raise ERR_CONFIG, "SignDocsBrasil", "Não foi possível gerar um UUID."
    s = Right$("00000000" & Hex$(g.Data1), 8) & "-" & _
        Right$("0000" & Hex$(g.Data2), 4) & "-" & _
        Right$("0000" & Hex$(g.Data3), 4) & "-"
    For i = 0 To 1
        s = s & Right$("0" & Hex$(g.Data4(i)), 2)
    Next
    s = s & "-"
    For i = 2 To 7
        s = s & Right$("0" & Hex$(g.Data4(i)), 2)
    Next
    NovoUuid = LCase$(s)
End Function

Public Function NomeDoArquivo(ByVal caminho As String) As String
    Dim p As Long
    p = InStrRev(caminho, "\")
    If p = 0 Then p = InStrRev(caminho, "/")
    NomeDoArquivo = Mid$(caminho, p + 1)
End Function

' Lê o arquivo e devolve o conteúdo em base64 (sem quebras de linha).
Public Function ArquivoBase64(ByVal caminho As String) As String
    Dim st As Object, xml As Object, el As Object, tamanho As Long

    If Len(Dir$(caminho)) = 0 Then Err.Raise ERR_ARQUIVO, "SignDocsBrasil", "Arquivo não encontrado: " & caminho
    tamanho = FileLen(caminho)
    If tamanho = 0 Then Err.Raise ERR_ARQUIVO, "SignDocsBrasil", "Arquivo vazio: " & caminho
    If tamanho > TAMANHO_MAX_DOC Then Err.Raise ERR_ARQUIVO, "SignDocsBrasil", "Arquivo maior que 10 MB: " & caminho

    Set st = CreateObject("ADODB.Stream")
    st.Type = 1
    st.Open
    st.LoadFromFile caminho

    On Error Resume Next
    Set xml = CreateObject("MSXML2.DOMDocument.6.0")
    If xml Is Nothing Then Set xml = CreateObject("MSXML2.DOMDocument")
    On Error GoTo 0
    Set el = xml.createElement("b64")
    el.DataType = "bin.base64"
    el.nodeTypedValue = st.Read
    st.Close

    ArquivoBase64 = Replace(Replace(el.Text, vbLf, ""), vbCr, "")
End Function

Private Function Utf8Bytes(ByVal s As String) As Byte()
    Dim st As Object, b() As Byte
    If Len(s) = 0 Then
        Utf8Bytes = b
        Exit Function
    End If
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.WriteText s
    st.Position = 0
    st.Type = 1
    st.Position = 3   ' pula o BOM que o ADODB escreve
    b = st.Read
    st.Close
    Utf8Bytes = b
End Function

Private Function Utf8Texto(ByVal bytes As Variant) As String
    Dim st As Object
    If Not IsArray(bytes) Then Exit Function
    On Error GoTo Vazio
    If UBound(bytes) < LBound(bytes) Then Exit Function
    Set st = CreateObject("ADODB.Stream")
    st.Type = 1
    st.Open
    st.Write bytes
    st.Position = 0
    st.Type = 2
    st.Charset = "utf-8"
    Utf8Texto = st.ReadText
    st.Close
Vazio:
End Function

' Percent-encoding (RFC 3986) sobre os bytes UTF-8.
Public Function UrlEncode(ByVal s As String) As String
    Dim b() As Byte, i As Long, c As Long, out As String
    If Len(s) = 0 Then Exit Function
    b = Utf8Bytes(s)
    For i = LBound(b) To UBound(b)
        c = b(i)
        Select Case c
        Case 48 To 57, 65 To 90, 97 To 122, 45, 46, 95, 126
            out = out & Chr$(c)
        Case Else
            out = out & "%" & Right$("0" & Hex$(c), 2)
        End Select
    Next
    UrlEncode = out
End Function

' Converte "2026-12-04T13:22:11.123Z" (UTC) em data/hora local.
Public Function IsoParaDataLocal(ByVal iso As String) As Variant
    Dim d As Date, w As Object
    If Len(iso) < 19 Then
        IsoParaDataLocal = Empty
        Exit Function
    End If
    d = DateSerial(CInt(Mid$(iso, 1, 4)), CInt(Mid$(iso, 6, 2)), CInt(Mid$(iso, 9, 2))) + _
        TimeSerial(CInt(Mid$(iso, 12, 2)), CInt(Mid$(iso, 15, 2)), CInt(Mid$(iso, 18, 2)))
    IsoParaDataLocal = d
    On Error Resume Next
    Set w = CreateObject("WbemScripting.SWbemDateTime")
    w.SetVarDate d, False
    IsoParaDataLocal = w.GetVarDate(True)
End Function

'------------------------------------------------------------------------------
' JSON
'
' Leitor mínimo: objetos viram Scripting.Dictionary, listas viram Collection,
' null vira Null. Suficiente para as respostas da API; não é um parser geral.
'------------------------------------------------------------------------------
Public Function Campo(ByVal d As Object, ByVal chave As String) As String
    If d Is Nothing Then Exit Function
    If Not d.Exists(chave) Then Exit Function
    If IsObject(d(chave)) Then Exit Function
    If IsNull(d(chave)) Then Exit Function
    If VarType(d(chave)) = vbBoolean Then
        Campo = IIf(d(chave), "true", "false")
    ElseIf VarType(d(chave)) = vbDouble Then
        Campo = Trim$(Str$(d(chave)))   ' Str$ usa ponto decimal em qualquer idioma
    Else
        Campo = CStr(d(chave))
    End If
End Function

Public Function JsonStr(ByVal s As String) As String
    Dim i As Long, c As String, codigo As Long, out As String
    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        codigo = AscW(c)
        Select Case codigo
        Case 34: out = out & "\"""
        Case 92: out = out & "\\"
        Case 8: out = out & "\b"
        Case 9: out = out & "\t"
        Case 10: out = out & "\n"
        Case 12: out = out & "\f"
        Case 13: out = out & "\r"
        Case 0 To 31: out = out & "\u" & Right$("000" & Hex$(codigo), 4)
        Case Else: out = out & c
        End Select
    Next
    JsonStr = """" & out & """"
End Function

Public Function JsonParse(ByVal s As String) As Object
    jTxt = s
    jPos = 1
    jLen = Len(s)
    PularEspacos
    If Mid$(jTxt, jPos, 1) <> "{" Then ErroJson
    Set JsonParse = JsonObjeto()
End Function

Private Function JsonObjeto() As Object
    Dim d As Object, k As String
    Set d = CreateObject("Scripting.Dictionary")
    jPos = jPos + 1
    PularEspacos
    If Mid$(jTxt, jPos, 1) = "}" Then
        jPos = jPos + 1
        Set JsonObjeto = d
        Exit Function
    End If
    Do
        PularEspacos
        k = JsonString()
        PularEspacos
        If Mid$(jTxt, jPos, 1) <> ":" Then ErroJson
        jPos = jPos + 1
        JsonValorEm d, k
        PularEspacos
        Select Case Mid$(jTxt, jPos, 1)
        Case ",": jPos = jPos + 1
        Case "}": jPos = jPos + 1: Exit Do
        Case Else: ErroJson
        End Select
    Loop
    Set JsonObjeto = d
End Function

Private Function JsonLista() As Object
    Dim c As Collection
    Set c = New Collection
    jPos = jPos + 1
    PularEspacos
    If Mid$(jTxt, jPos, 1) = "]" Then
        jPos = jPos + 1
        Set JsonLista = c
        Exit Function
    End If
    Do
        JsonValorEm c, Empty
        PularEspacos
        Select Case Mid$(jTxt, jPos, 1)
        Case ",": jPos = jPos + 1
        Case "]": jPos = jPos + 1: Exit Do
        Case Else: ErroJson
        End Select
    Loop
    Set JsonLista = c
End Function

' Lê um valor e o guarda direto no destino (Dictionary com chave, ou Collection).
Private Sub JsonValorEm(ByVal alvo As Object, ByVal chave As Variant)
    PularEspacos
    Select Case Mid$(jTxt, jPos, 1)
    Case "{": GuardarObjeto alvo, chave, JsonObjeto()
    Case "[": GuardarObjeto alvo, chave, JsonLista()
    Case """": GuardarValor alvo, chave, JsonString()
    Case "t": ExigirLiteral "true": GuardarValor alvo, chave, True
    Case "f": ExigirLiteral "false": GuardarValor alvo, chave, False
    Case "n": ExigirLiteral "null": GuardarValor alvo, chave, Null
    Case Else: GuardarValor alvo, chave, JsonNumero()
    End Select
End Sub

Private Sub GuardarObjeto(ByVal alvo As Object, ByVal chave As Variant, ByVal valor As Object)
    If TypeName(alvo) = "Collection" Then alvo.Add valor Else Set alvo(chave) = valor
End Sub

Private Sub GuardarValor(ByVal alvo As Object, ByVal chave As Variant, ByVal valor As Variant)
    If TypeName(alvo) = "Collection" Then alvo.Add valor Else alvo(chave) = valor
End Sub

Private Sub ExigirLiteral(ByVal literal As String)
    If Mid$(jTxt, jPos, Len(literal)) <> literal Then ErroJson
    jPos = jPos + Len(literal)
End Sub

Private Function JsonString() As String
    Dim sb As String, c As String, i As Long
    If Mid$(jTxt, jPos, 1) <> """" Then ErroJson
    jPos = jPos + 1
    Do While jPos <= jLen
        c = Mid$(jTxt, jPos, 1)
        If c = """" Then
            jPos = jPos + 1
            JsonString = sb
            Exit Function
        ElseIf c = "\" Then
            c = Mid$(jTxt, jPos + 1, 1)
            Select Case c
            Case """", "\", "/": sb = sb & c
            Case "b": sb = sb & Chr$(8)
            Case "f": sb = sb & Chr$(12)
            Case "n": sb = sb & vbLf
            Case "r": sb = sb & vbCr
            Case "t": sb = sb & vbTab
            Case "u"
                sb = sb & ChrW$(CLng("&H" & Mid$(jTxt, jPos + 2, 4)) And &HFFFF&)
                jPos = jPos + 4
            Case Else: ErroJson
            End Select
            jPos = jPos + 2
        Else
            i = jPos
            Do While i <= jLen
                c = Mid$(jTxt, i, 1)
                If c = """" Or c = "\" Then Exit Do
                i = i + 1
            Loop
            sb = sb & Mid$(jTxt, jPos, i - jPos)
            jPos = i
        End If
    Loop
    ErroJson
End Function

Private Function JsonNumero() As Double
    Dim i As Long
    i = jPos
    Do While i <= jLen
        If InStr(1, "+-0123456789.eE", Mid$(jTxt, i, 1), vbBinaryCompare) = 0 Then Exit Do
        i = i + 1
    Loop
    If i = jPos Then ErroJson
    JsonNumero = Val(Mid$(jTxt, jPos, i - jPos))   ' Val usa ponto decimal em qualquer idioma
    jPos = i
End Function

Private Sub PularEspacos()
    Do While jPos <= jLen
        Select Case Mid$(jTxt, jPos, 1)
        Case " ", vbTab, vbCr, vbLf: jPos = jPos + 1
        Case Else: Exit Do
        End Select
    Loop
End Sub

Private Sub ErroJson()
    Err.Raise ERR_JSON, "SignDocsBrasil", "Resposta inesperada da API (JSON inválido perto da posição " & jPos & ")."
End Sub

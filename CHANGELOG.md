# Changelog

## [0.3.0] - não publicado

- `client_secret` gravado cifrado com a DPAPI do Windows (só o mesmo usuário, no mesmo computador, decifra).
  O valor em texto das versões anteriores é cifrado e apagado na primeira leitura, sem reconfigurar.
- Nova macro `SignDocsBrasil_EsquecerCredencial`: apaga client_id e client_secret deste usuário.
- `SignDocsBrasil_Configurar` orienta a usar credencial exclusiva, com os escopos `transactions:read` e
  `transactions:write`, e a revogá-la em computador compartilhado ou perdido.
- `SignDocsBrasil_Enviar` em HML pede confirmação explícita: ambiente de testes, sem validade jurídica,
  só com e-mails próprios e documentos de teste.
- README: conferência por SHA-256, ambiente HML, papéis na LGPD (tratamento local pelo cliente como
  controlador), trilha do servidor como registro probatório e aviso de marca.

## [0.2.0] - não publicado

- Envelopes: linhas com o mesmo nome na nova coluna **Envelope** viram um documento com vários signatários
  (2 a 100); coluna **Ordem** opcional para assinatura sequencial. Prazo de até 7 dias (nova configuração).
- PDF com todas as assinaturas baixado quando o envelope é concluído.
- Envio de envelope retomável (idempotência por envelope e por signatário).
- Reenviar/Cancelar entendem envelopes.
- Novas colunas mudam a posição das colunas de status: crie a aba de novo com `SignDocsBrasil_CriarPlanilha`.
- Núcleo: `CriarEnvelope`, `AdicionarSignatarioEnvelope`, `ConsultarEnvelope`, `CancelarEnvelope`, `DocumentoCombinado`.

## [0.1.0] - não publicado

- Primeira versão: núcleo (`SignDocsBrasil.bas`) e macros de planilha (`SignDocsBrasilPlanilha.bas`).
- Sessões de assinatura com convite por e-mail, status, reenvio, cancelamento e download do PDF assinado.

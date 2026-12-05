# Changelog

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

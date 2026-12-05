# signdocsbrasil-vba

Módulo VBA oficial da SignDocs Brasil: envie documentos para assinatura **em lote a partir do Excel**
(uma linha por signatário) e receba de volta o status e os PDFs assinados. O núcleo também funciona
no Access e no Word.

Official VBA module for the SignDocs Brasil e-signature API (Excel/Access for Windows).

Tutorial completo: https://www.signdocs.com.br/integracao-excel-vba-assinatura.html

## Arquivos

| Arquivo | O que é |
|---|---|
| `SignDocsBrasil.bas` | Núcleo: autenticação OAuth2, HTTP com novas tentativas, JSON, base64, sessões de assinatura. Sem dependência do Excel. |
| `SignDocsBrasilPlanilha.bas` | Macros prontas para o Excel: `SignDocsBrasil_Configurar`, `SignDocsBrasil_CriarPlanilha`, `SignDocsBrasil_Enviar`, `SignDocsBrasil_Atualizar`, `SignDocsBrasil_Reenviar`, `SignDocsBrasil_Cancelar`, `SignDocsBrasil_EsquecerCredencial`. |

## Instalação

1. Baixe o ZIP da [última versão](https://github.com/signdocsbrasil/signdocsbrasil-vba/releases/latest),
   sempre deste repositório oficial. Confira os arquivos com o `SHA256SUMS` publicado na versão
   (no PowerShell: `Get-FileHash .\SignDocsBrasil.bas -Algorithm SHA256`). Não use cópias recebidas
   por e-mail ou de outros sites: o módulo guarda e usa a sua credencial da API.
2. No Excel, `Alt+F11` → **Arquivo › Importar arquivo…** para cada `.bas`.
3. Salve como `.xlsm` (ou importe na PERSONAL.XLSB para usar em qualquer planilha).
4. `Alt+F8` → `SignDocsBrasil_Configurar`, depois `SignDocsBrasil_CriarPlanilha`.

Requisitos: Office para Windows (2016 ou mais novo, 32 ou 64 bits). Nenhuma referência precisa ser
marcada em Ferramentas › Referências. Não funciona no Mac.

## Vários signatários no mesmo documento (envelopes)

Dê o mesmo nome, na coluna **Envelope**, a todas as linhas do mesmo documento (2 a 100 signatários,
mesmo arquivo). Coluna **Ordem** preenchida (1, 2, 3…) em todas elas: assinam nessa ordem, e a SignDocs
só manda o convite de cada um quando o anterior assina. Em branco: todos assinam ao mesmo tempo.
Linhas sem envelope continuam sendo envios simples.

- Prazo de até 7 dias (envio simples: até 24 horas).
- Quando todos assinam, `SignDocsBrasil_Atualizar` baixa um PDF com todas as assinaturas e liga o arquivo em todas as linhas.
- O envio é retomável: se a rede cair no meio, rodar de novo reaproveita o envelope já criado e só adiciona quem faltou.
- `SignDocsBrasil_Cancelar` numa linha de envelope cancela o envelope inteiro (assinaturas já feitas são preservadas).
- O número de signatários é fixado quando o envelope é criado. Para mudar quem assina, cancele e reenvie.

## Uso do núcleo em código

```vb
Dim resp As Object
Set resp = SignDocsBrasil.CriarSessao("Maria Souza", "maria@exemplo.com.br", "12345678909", _
                                "CLICK_PLUS_OTP", "C:\Contratos\maria.pdf", SignDocsBrasil.NovoUuid())
Debug.Print SignDocsBrasil.Campo(resp, "sessionId")
Debug.Print SignDocsBrasil.Campo(SignDocsBrasil.StatusSessao(SignDocsBrasil.Campo(resp, "sessionId")), "status")
```

Envelopes: `CriarEnvelope`, `AdicionarSignatarioEnvelope`, `ConsultarEnvelope`, `CancelarEnvelope`,
`DocumentoCombinado`.

Erros da API viram erros do VBA; `SignDocsBrasil.StatusDoErro(Err.Number)` devolve o status HTTP.

## Ambiente de testes (HML)

Em HML os convites são enviados de verdade, mas documentos assinados em HML **não produzem efeitos
jurídicos** e saem marcados como "AMBIENTE DE TESTES — SEM VALIDADE JURÍDICA". Os Termos de Uso da API
admitem em HML apenas dados fictícios ou sintéticos: use nomes, CPFs e documentos de teste, e e-mails
seus ou da sua equipe só para receber os convites. A macro `SignDocsBrasil_Enviar`
pede confirmação explícita em HML.

## Decisões de segurança

- A credencial fica no registro do Windows do usuário (`HKCU\Software\VB and VBA Program Settings\SignDocsBrasil`), nunca na planilha.
  O `client_secret` é gravado **cifrado pela DPAPI do Windows** (`CryptProtectData`, escopo do usuário): só o mesmo usuário,
  no mesmo computador, consegue decifrá-lo. Versões até a 0.2.0 gravavam em texto; o valor antigo é cifrado e apagado na primeira leitura.
- A DPAPI protege contra cópia do registro e contra outros usuários do Windows, não contra programas rodando com o seu próprio login.
  Por isso: crie uma credencial **só para este módulo**, com os escopos `transactions:read` e `transactions:write` (os únicos que ele pede),
  rotacione-a periodicamente e revogue-a no painel se o computador for compartilhado, trocar de usuário ou for perdido.
  `SignDocsBrasil_EsquecerCredencial` apaga a credencial deste computador (não revoga na SignDocs).
- O link de assinatura (`url` + `clientSecret`) nunca é gravado em célula: ele é a credencial do signatário. O convite vai por e-mail, por isso o e-mail do remetente (`owner`) é obrigatório.
- Cada linha recebe uma chave de idempotência (`X-Idempotency-Key`) gravada antes do envio; rodar a macro de novo não duplica o convite.

## Dados pessoais (LGPD)

A planilha e a pasta `Assinados` ficam no seu computador, fora da custódia da SignDocs. Nesse
tratamento local (nomes, e-mails, CPF/CNPJ e PDFs assinados), o cliente atua como controlador
e responde pela guarda, pelo acesso e pela eliminação desses dados. A SignDocs atua como operadora
apenas sobre os dados enviados à API. Veja a [Política de Privacidade](https://www.signdocs.com.br/politica-de-privacidade.html).

O registro probatório é a trilha de evidências mantida pela SignDocs, não a planilha: as datas da
planilha seguem o relógio do computador e servem só para controle operacional. Guarde cada arquivo
não PDF junto com o seu `.p7s` (a assinatura sozinha não serve sem o arquivo original).

## Desenvolvimento

Os fontes em `src/` ficam em UTF-8 com LF. O Editor do VBA importa Windows-1252 com CRLF, então os
arquivos de release saem de `./build.sh` (gera `dist/`). Nunca publique os arquivos de `src/` direto:
os acentos ficariam corrompidos no editor.

## Licença

Código sob licença MIT (veja `LICENSE`). O módulo é uma ferramenta opcional de integração; o serviço
contratado é a API da SignDocs Brasil, regido pelos Termos de Uso e pelo contrato.

**Marca:** a licença MIT cobre o código, não o nome nem a marca SignDocs Brasil. Versões modificadas
ou redistribuídas não podem usar o nome SignDocs Brasil, o prefixo `SignDocsBrasil` nos arquivos ou
o logotipo de forma que sugira que são oficiais.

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
| `SignDocsBrasilPlanilha.bas` | Macros prontas para o Excel: `SignDocsBrasil_Configurar`, `SignDocsBrasil_CriarPlanilha`, `SignDocsBrasil_Enviar`, `SignDocsBrasil_Atualizar`, `SignDocsBrasil_Reenviar`, `SignDocsBrasil_Cancelar`. |

## Instalação

1. Baixe o ZIP da [última versão](https://github.com/signdocsbrasil/signdocsbrasil-vba/releases/latest).
2. No Excel, `Alt+F11` → **Arquivo › Importar arquivo…** para cada `.bas`.
3. Salve como `.xlsm` (ou importe na PERSONAL.XLSB para usar em qualquer planilha).
4. `Alt+F8` → `SignDocsBrasil_Configurar`, depois `SignDocsBrasil_CriarPlanilha`.

Requisitos: Office para Windows (2016 ou mais novo, 32 ou 64 bits). Nenhuma referência precisa ser
marcada em Ferramentas › Referências. Não funciona no Mac.

## Uso do núcleo em código

```vb
Dim resp As Object
Set resp = SignDocsBrasil.CriarSessao("Maria Souza", "maria@exemplo.com.br", "12345678909", _
                                "CLICK_PLUS_OTP", "C:\Contratos\maria.pdf", SignDocsBrasil.NovoUuid())
Debug.Print SignDocsBrasil.Campo(resp, "sessionId")
Debug.Print SignDocsBrasil.Campo(SignDocsBrasil.StatusSessao(SignDocsBrasil.Campo(resp, "sessionId")), "status")
```

Erros da API viram erros do VBA; `SignDocsBrasil.StatusDoErro(Err.Number)` devolve o status HTTP.

## Decisões de segurança

- A credencial fica no registro do Windows do usuário (`HKCU\Software\VB and VBA Program Settings\SignDocsBrasil`), nunca na planilha.
- O link de assinatura (`url` + `clientSecret`) nunca é gravado em célula: ele é a credencial do signatário. O convite vai por e-mail, por isso o e-mail do remetente (`owner`) é obrigatório.
- Cada linha recebe uma chave de idempotência (`X-Idempotency-Key`) gravada antes do envio; rodar a macro de novo não duplica o convite.

## Desenvolvimento

Os fontes em `src/` ficam em UTF-8 com LF. O Editor do VBA importa Windows-1252 com CRLF, então os
arquivos de release saem de `./build.sh` (gera `dist/`). Nunca publique os arquivos de `src/` direto:
os acentos ficariam corrompidos no editor.

## Licença

MIT. O nome e a marca SignDocs Brasil não estão incluídos na licença do código.

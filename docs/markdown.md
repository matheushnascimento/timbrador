# Texto em Markdown para o Timbrador

Instruções para quem escreve o texto, pessoa ou IA. Valem para `.md`, `.txt` e texto colado na página.

## Configuração

Bloco no começo do arquivo, antes do título. Preenche o formulário e não aparece no documento. Todos os campos são opcionais.

```
---
empresa: ACME
tipo: PLN
area: ADM
projeto: Nome do projeto
estado: MINUTA
classificacao: Interno
elaborado_por: Nome de quem elaborou
data_emissao: 31/12/2026
---
```

| Campo | Valores |
|---|---|
| `empresa` | Sigla ou nome de uma empresa da marca |
| `tipo` | Sem capa: CI, COM, OFI, DEC, TER, ATA, RO, AUT, NOT, CTR, PRO, FOR, REC. Com capa e sumário: MAN, POP, POL, REG, REL, PLN, PRJ, INS |
| `area` | ADM, DIR, FIN, FIS, JUR, RH, VEN, ECO, EST, EXP, CMP, OFC, MKT, TI |
| `projeto` | Nome do projeto. Obrigatório em PLN |
| `estado` | MINUTA ou EM_APROVACAO |
| `classificacao` | Público, Interno ou Confidencial |
| `elaborado_por` | Nome |
| `data_emissao` | dd/mm/aaaa |

- Tipo, área e classificação aceitam a sigla ou o nome ("PLN" ou "Plano"). Valem só os que a marca oferece.
- Valor inválido gera aviso, e o campo fica como estava.
- OFICIAL e OBSOLETO não entram pelo arquivo: escolha na página, com os dados da aprovação ou da substituição.
- Número, versão, assinaturas e anexos também são da página.
- Ao atualizar um documento existente, empresa, tipo, área e projeto continuam os dele.

## Formatação

- Um único `# Título`, só com o assunto, sem o tipo. Depois, `##` para seção e `###` para subseção, sem pular nível.
- Não numere os títulos: o Timbrador numera.
- Separe parágrafos, listas e tabelas com uma linha em branco.
- `**negrito**`, `*itálico*`, `***ambos***`.
- `1.` para passos em ordem; `a)` para alíneas; `-` para marcadores. Subitem com 2 espaços de recuo, num só nível.
- Tabela com `|`: a primeira linha é o cabeçalho. Com 2 colunas e rótulos de até 30 caracteres, vira quadro de campos, e a primeira linha também é campo.
- Dado que falta: `[definir]`.

Saem como texto comum, com os símbolos: citação `>`, linha `---` no meio do texto, `- [ ]`, link `[texto](url)`, imagem, código entre crases, `__negrito__` e HTML.

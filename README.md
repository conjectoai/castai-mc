# Precificação de carteira de carnê

Aplicação web estática da Conjecto Analytics para analisar e precificar carteiras de carnê.
Roda inteira no navegador: a planilha enviada é lida e processada na máquina de quem usa, sem servidor.

**Acesse:**
- Versão 3 (atual): https://conjectoai.github.io/castai-mc/v3/
- Versão 2: https://conjectoai.github.io/castai-mc/v2/
- Versão 1 (anterior, mantida): https://conjectoai.github.io/castai-mc/

A versão 2 lê várias abas (ex.: Layout CPF e Layout CNPJ), usa a data de corte da planilha, não gera recuperação negativa quando o contrato repete o número da parcela e avisa quando a carteira não tem histórico de pagamento. Detalhes em `v2/LEIAME.txt`.

A versão 3 estima a recuperação de carteiras sem histórico de pagamento com taxas de referência por faixa do score (por padrão, as medidas na Base 3), usa o perfil de prazo da Base 3 quando não há pagamentos para medir e permite excluir multas, taxas e renegociações. Detalhes em `v3/LEIAME.txt`.

## O que gera
1. Relatório de uma página (PDF) com a logo da Mendes & Cunha
2. Planilha de simulação (XLSX) com a aba de títulos
3. Apresentação dos resultados (PPTX)
4. Dashboard da análise descritiva (na tela e em HTML)
5. DRE da aquisição no modelo de referência (XLSX), ao preço sugerido e ao preço em definição, com o tempo estimado de recuperação

## Como funciona
- Score de regras (7 critérios) e recuperação por faixa medida na própria carteira
- Modelos já treinados nas bases de cartão e de veículos, aplicados sem retreino (`models.js`)
- Preço pela DRE de referência, com e sem prazo de recebimento

Detalhes dos arquivos em `LEIAME.txt`.

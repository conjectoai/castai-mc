# Precificação de carteira de carnê

Aplicação web estática da Conjecto Analytics para analisar e precificar carteiras de carnê.
Roda inteira no navegador: a planilha enviada é lida e processada na máquina de quem usa, sem servidor.

**Acesse:** https://conjectoai.github.io/castai-mc/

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

# 📊 Simulador de Investimento em Fundos Imobiliários (FIIs)

Ferramenta educativa criada no Excel para simular aportes mensais em FIIs, projetar o patrimônio ao longo dos anos e dividir o investimento conforme o perfil do investidor.

> ⚠️ **Aviso importante**: Os valores, taxas e percentuais usados são **apenas exemplos didáticos**. Esta planilha **não constitui recomendação de investimento**.

---

## 🎯 Perguntas que a ferramenta responde

| # | Pergunta | Onde aparece na planilha |
|---|----------|--------------------------|
| 1 | Quanto investir por mês? | Célula amarela `D11` (input) |
| 2 | Por quantos anos? | Célula amarela `D12` (input) |
| 3 | Qual a taxa de rendimento mensal? | Célula amarela `D13` (input) |
| 4 | Quanto de patrimônio vai acumular? | Célula verde `D14` (calculado com `FV`) |
| 5 | Quanto vai receber de dividendos por mês? | Célula verde `D15` (calculado) |

Além disso, a planilha mostra:

- **Projeção de cenários** (2, 5, 10, 20 e 30 anos) — tabela abaixo das 5 perguntas
- **Divisão do aporte por tipo de FII** de acordo com o perfil escolhido (Conservador / Moderado / Agressivo)

---

## 🧮 Como as fórmulas funcionam

### Função `FV` (Valor Futuro / VF)

```excel
=FV(taxa_mensal; qtd_anos*12; aporte*-1)
```

| Argumento | Significado | Exemplo |
|-----------|-------------|---------|
| `taxa` | Taxa de juros por período | `taxa_mensal` (ex: 0,85% a.m.) |
| `nper` | Número total de períodos | `qtd_anos * 12` (meses) |
| `pgto` | Pagamento por período | `aporte * -1` (negativo porque é saída de caixa) |

O valor futuro representa o **patrimônio acumulado** ao final do prazo, considerando aportes mensais e rendimento composto.

Os **dividendos mensais** são estimados multiplicando o patrimônio pelo rendimento médio da carteira:

```excel
=patrimonio * rendimento_carteira
```

### Função `VLOOKUP` (PROCV) com chave composta

Na aba **Dados** existe uma coluna `CHAVE` que une Perfil + Tipo de FII:

```excel
=B3&"-"&C3   →   resulta em "Moderado-TIJOLO"
```

No Simulador, a fórmula busca o percentual assim:

```excel
=VLOOKUP($C$27&"-"&B31; Dados!$A:$D; 4; FALSE)
```

- `$C$27` = perfil selecionado (ex: Moderado)
- `B31` = tipo de FII da linha (ex: TIJOLO)
- A chave montada (`Moderado-TIJOLO`) é procurada na coluna A da aba Dados
- O 4º argumento pede a 4ª coluna (o percentual)
- `FALSE` = correspondência exata

---

## 📌 Intervalos nomeados criados

| Nome | Célula | Uso |
|------|--------|-----|
| `salario` | `Simulador!$D$6` | Salário de exemplo |
| `rendimento_carteira` | `Simulador!$D$7` | % de rendimento mensal da carteira |
| `sugestao_investimento` | `Simulador!$D$8` | 30% do salário (sugestão) |
| `aporte` | `Simulador!$D$11` | Valor investido por mês |
| `qtd_anos` | `Simulador!$D$12` | Prazo em anos |
| `taxa_mensal` | `Simulador!$D$13` | Taxa de rendimento mensal |
| `patrimonio` | `Simulador!$D$14` | Resultado do FV |

Usar nomes em vez de endereços de célula torna as fórmulas mais legíveis e reduz erros ao arrastar.

---

## 👤 Percentuais por perfil (exemplos educativos)

| Tipo de FII | Conservador | Moderado | Agressivo |
|-------------|-------------|----------|-----------|
| PAPEL | 40% | 30% | 15% |
| TIJOLO | 45% | 35% | 20% |
| HÍBRIDOS | 10% | 10% | 10% |
| FOFs | 5% | 10% | 10% |
| DESENVOLVIMENTO | 0% | 10% | 30% |
| HOTELARIA | 0% | 5% | 15% |
| **TOTAL** | **100%** | **100%** | **100%** |

**Lógica dos percentuais** (criados para o exercício):

- **Conservador**: prioriza PAPEL (recebíveis) e TIJOLO (imóveis físicos) — menor volatilidade.
- **Moderado**: equilíbrio entre renda e crescimento, com pequena exposição a desenvolvimento.
- **Agressivo**: maior peso em DESENVOLVIMENTO e HOTELARIA — potencial de valorização maior, risco também.

---

## 🆚 O que mudou em relação à ferramenta do Expert

| Item | Expert | Esta versão |
|------|--------|-------------|
| Nome da aba principal | APP | Simulador |
| Nome da aba de apoio | Planilha2 | Dados |
| Valores de exemplo | Salário R$ 2.000 / Aporte R$ 200 | Salário R$ 3.500 / Aporte R$ 500 |
| Taxa de rendimento | 1,079% a.m. | 0,85% a.m. |
| Percentuais dos perfis | Valores do Expert | Percentuais próprios (ainda somam 100%) |
| Formatação | Estilo do Expert | Layout mais limpo, cores por seção, inputs em amarelo, resultados em verde |
| Comentários | Poucos | Explicações inline sobre VF e chave composta |
| Nome "HOTELARIAS" | HOTELARIAS | HOTELARIA (singular, mais comum) |

---

## 📁 Estrutura do repositório

```
simulador-fiis/
├── README.md                 ← este arquivo
└── simulador_fiis.xlsx       ← a planilha
```

---

## 🚀 Como usar

1. Abra o arquivo `simulador_fiis.xlsx` no Excel ou Google Sheets (compatível).
2. Altere os valores **amarelos** (inputs): salário, rendimento da carteira, aporte mensal, anos e taxa.
3. Escolha o **perfil** na lista suspensa (célula C27).
4. Observe automaticamente:
   - Patrimônio e dividendos atualizados
   - Projeção dos cenários
   - Divisão do aporte por tipo de FII

---

## 📤 Como enviar no desafio DIO

1. Crie um repositório **público** no GitHub com nome legível, em minúsculas e sem acento, por exemplo:
   ```
   simulador-fiis
   ```
2. Faça upload deste `README.md` e do arquivo `simulador_fiis.xlsx`.
3. No formulário do desafio, envie o **link do repositório** (não o link direto da planilha).

Exemplo de link correto:
```
https://github.com/seu-usuario/simulador-fiis
```

---

## 🖼️ Evidências recomendadas (prints)

Tire prints mostrando:

1. A tela principal preenchida com os valores de exemplo.
2. A mesma simulação trocando o perfil de **Moderado** para **Conservador** e depois **Agressivo** — a divisão dos percentuais deve mudar e continuar somando 100%.
3. A aba **Dados** com a tabela de percentuais e as chaves compostas.

Essas evidências mostram que a planilha realmente funciona.

---

**Bons estudos e bom projeto!** 🚀

# 💰 Saving Logístico por Antecipação de Coletas

![Python](https://img.shields.io/badge/Python-3.10+-3776AB?logo=python&logoColor=white)
![Pandas](https://img.shields.io/badge/Pandas-dados-150458?logo=pandas&logoColor=white)
![Geopy](https://img.shields.io/badge/Geopy-dist%C3%A2ncias-4CAF50)
![Excel](https://img.shields.io/badge/sa%C3%ADda-Excel%20formatado-217346)

Quando uma carga é coletada **antes do necessário**, ela fica parada: em diárias de veículo ou em armazenagem e transbordo na transportadora. Este projeto calcula, carga a carga, **quantos dias a coleta foi antecipada e quanto isso custaria**, para mostrar onde está a oportunidade de economia.

> No exemplo do repositório (20 cargas fictícias, 6 transportadoras), o saving identificado é de **R$ 73.798**.

![Aba RESUMO do relatório gerado com os dados de exemplo](images/relatorio_resumo.png)

*Aba RESUMO do `saving_exemplo.xlsx`, gerado pelo script a partir dos dados fictícios de `data/exemplo/`.*

---

## 🧠 Como funciona

Para cada ordem de coleta:

1. **Distância:** geocodifica origem e destino (Geopy/Nominatim, com cache local) e calcula a distância em linha reta (Haversine) × **fator de rota** para estimar o trajeto rodoviário.
2. **Trânsito:** dias de viagem = distância ÷ **km por dia**.
3. **Data limite de coleta:** `data da agenda − dias de trânsito`.
4. **Dias antecipados:** `data limite − data da coleta realizada`.
5. **Custo evitado**, pela tabela comercial de cada transportadora:
   - **Armazenagem:** `transbordo + paletes do veículo × valor por palete`
   - **Diária:** `valor da diária × dias antecipados`

```
saving = armazenagem   se a transportadora tem tabela de armazenagem
         diárias       caso contrário
```

### Casando dados de sistemas diferentes
Os dados reais vêm de exportações diferentes, cada uma com seu jeito de escrever as coisas. O código padroniza tudo antes de calcular:

| Problema | Exemplo | Solução |
|---|---|---|
| Mesmo fornecedor com nomes diferentes | `TRANSPORTES ALFA LTDA` × `TRANSP ALFA S/A` | Tabela de nomes equivalentes + comparação pelo "núcleo" do nome |
| Datas em vários formatos | `22-JAN-26 08:27:00`, `22/01/2026`, nº serial do Excel | Conversor único de datas |
| UF com prefixo do sistema | `BSP` | Normalizada para `SP` |
| Perfil do veículo em outra aba | aba `PÁTIO`, pelo Nº da OC | Busca automática pelo número da OC |
| Custo sem combinação exata | transportadora sem preço para aquele CD/veículo | Busca do mais específico ao mais genérico, informando **como** o custo foi encontrado |

---

## 📥 Entrada → 📤 Saída

| Arquivo | O que é |
|---|---|
| `cargas_*.xlsx` | Cargas antecipadas (aba `ANTECIPADAS`) e o perfil do veículo de cada OC (aba `PÁTIO`) |
| `parametros_*.xlsx` | **Toda a regra de negócio, editável no Excel**: transportadoras, origens, perfis de veículo (paletes), tabelas de armazenagem e diária, parâmetros gerais e histórico de alterações. Tem listas suspensas e uma aba LEIA-ME para outros times |
| `saving_*.xlsx` | Resultado formatado: **RESUMO** (indicadores, por transportadora e por mês), **CARGAS** (detalhe carga a carga) e **PENDENCIAS** (o que falta cadastrar) |

Trecho da aba CARGAS do exemplo:

| Nº OC | Transportadora | Destino | Veículo | Dias antecipados | Armazenagem | Diárias | Regra | Saving |
|---|---|---|---|---|---|---|---|---|
| 70000101 | ALFA | Santos/SP | Carreta 28 plt | 5 | R$ 2.680 | R$ 4.000 | Armazenagem | R$ 2.680 |
| 70000110 | DELTA | Santos/SP | Carreta 28 plt | 9 | — | R$ 5.580 | Diária | R$ 5.580 |
| 70000120 | OMEGA | São Paulo/SP | Carreta 28 plt | 3 | — | — | Sem custo | R$ 0 → vai para PENDENCIAS |

---

## ▶️ Como usar

```bash
git clone https://github.com/LeonardCoelho/saving-logistica.git
cd saving-logistica
pip install -r requirements.txt
python src/saving_calculator.py
```

Sem dados reais na pasta `data/`, o script usa automaticamente os dados **fictícios** de `data/exemplo/`.
Com dados próprios:

```bash
python src/saving_calculator.py data/cargas.xlsx data/resultado.xlsx --parametros data/parametros.xlsx
```

> 🔒 Os dados reais da operação ficam só na máquina local (`.gitignore`). Tudo em `data/exemplo/` é **fictício**: transportadoras, OCs e valores.

---

## 🗂️ Estrutura

```
src/
  saving_calculator.py   # leitura, padronização, cálculo e relatório
  formatacao_excel.py    # tabelas do Excel, formatos, listas suspensas, LEIA-ME
images/
  relatorio_resumo.png     # print do relatório de exemplo
data/exemplo/
  cargas_exemplo.xlsx      # entrada fictícia
  parametros_exemplo.xlsx  # custos e cadastros fictícios
  saving_exemplo.xlsx      # resultado gerado
```

## 🛠️ Tecnologias

Python · Pandas · Geopy · openpyxl · truststore

## ✅ Evolução

- [x] Regras das transportadoras em um arquivo de parâmetros editável (antes estavam fixas no código)
- [x] Quantidade de paletes pelo perfil real do veículo (antes era fixa em 30)
- [x] Diária e armazenagem com a regra de negócio correta (sem contar em dobro)
- [x] Relatório formatado com resumo e lista de pendências
- [ ] Trocar a distância estimada por uma API de rotas

---

📫 [LinkedIn](https://www.linkedin.com/in/leoscoelho)

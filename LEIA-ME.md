# Correção do robô de frota — Senatran

## Instalar em Gazeta-Dados/frota-de-ve-culos

1. Extraia o pacote. Não apague a pasta `dados` existente.
2. No GitHub, envie para a raiz estes três arquivos, substituindo o coletor antigo:
   - `coletor_frota_senatran.py`
   - `planejar_frota.py`
   - `consolidar_frota.py`
3. Substitua **todo** o conteúdo de `.github/workflows/atualizar_frota_senatran.yml`
   pelo arquivo de mesmo nome da pasta `.github/workflows` do pacote.
4. Confirme as alterações na mesma branch. Nenhuma chave nova é necessária.
5. Abra **Actions → Atualizar Frota de Veículos (Senatran) → Run workflow**:
   - Bloco: `todos`.
   - Modo: `historico_completo`.
   - Primeiro ano: `2020` (mantém o início do robô já instalado).
   - Ignorar checkpoint: **desmarcado**.
6. Inicie uma execução nova; não use “Re-run jobs” da execução antiga.

O histórico de 2020–2026 tem até 84 tarefas mensais, com seis em paralelo.
Cada tarefa processa só um mês; cada bloco concluído é gravado antes de passar ao próximo.
O mês em curso ou uma modalidade sem arquivo publicado pode não ter dados; isso não é estimativa.
As ações oficiais usadas são compatíveis com Node.js 24.

## Arquivos para o DataDash

Depois de **Publicar**, consulte `dados/frota_catalogo.json`: mostra as bases existentes,
quantidade de registros, competências, colunas e nomes dos JSONs. O catálogo é um índice,
não uma tabela para importar.

Para a frota municipal por tipo, importe:
`dados/frota_municipio_tipo_tabular.json`.

Outras modalidades têm `frota_uf_tipo_tabular.json`, `frota_combustivel_tabular.json`,
`frota_ano_fabricacao_tabular.json` e `frota_marca_modelo_tabular.json`, **quando existirem séries**.
Esses JSONs preservam os registros e colunas dos CSVs, incluindo municípios, datas e fonte;
não são apenas um resumo estadual ou top 100.

Se um JSON ultrapassar 90 MB, ele é dividido em arquivos `_parte_001.json`, `_parte_002.json`, etc.;
o catálogo lista todas as partes. Nenhuma linha é descartada. Importe as partes juntas quando necessário.
As séries antigas e o resumo de combustível já publicado continuam preservados.
Os resumos antigos não são recalculados por este publicador; os JSONs tabulares são a saída atualizada.

**Não some meses nem modalidades entre si:** frota é um estoque mensal, e combustível,
tipo, marca e ano de fabricação são visões dos mesmos veículos.

## Interrupções e retomada

Os workers não fazem `git push`. Eles entregam resultados parciais; um único job consolida
e publica os meses concluídos, mesmo se algum worker falhar. A execução fica sinalizada como
incompleta quando isso ocorre, em vez de aparentar coleta completa.

Repita com os mesmos campos e checkpoint desmarcado: os meses publicados são pulados.
Um download interrompido antes de concluir seu mês precisa ser repetido; não há retomada
no meio de uma planilha. Os artifacts ficam disponíveis por sete dias para recuperação caso
o job de publicação falhe. Uma execução cancelada manualmente inteira pode impedir essa publicação.

O portal atual não oferece necessariamente todas as modalidades em todos os anos.
O coletor não confunde “Ano de Fabricação Modelo” com “Marca/Modelo”, nem mistura
restrições ou eixos com a tabela principal por tipo; ausências aparecem nos avisos e no catálogo.

## Testes locais

Instale `requests beautifulsoup4 pandas openpyxl xlrd odfpy` e execute:
`python -m unittest discover -s scripts/frota -p 'test_*.py'` no código do DataDash,
ou `python -m unittest test_frota.py` se os arquivos estiverem juntos na raiz.

Este pacote prepara a correção, mas não altera o repositório remoto nem inicia uma coleta automaticamente.
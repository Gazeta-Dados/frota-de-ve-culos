import importlib.util
import json
import sys
import tempfile
import unittest
from datetime import date
from pathlib import Path
from unittest.mock import patch

import pandas as pd
from openpyxl import Workbook

sys.path.insert(0, str(Path(__file__).parent))
import coletor_frota_senatran as c
from consolidar_frota import consolidar, exportar_json, gerar_catalogo
from planejar_frota import planejar


def registros(comp, quantidade, municipio="Vitoria"):
    return pd.DataFrame([{"fonte": c.FONTE, "bloco": "municipio_tipo", "competencia": comp,
                          "ano_ref": comp[:4], "mes_ref": str(int(comp[5:])), "uf": "ES",
                          "municipio": municipio, "categoria": "automovel", "quantidade": quantidade}])


class FrotaTests(unittest.TestCase):
    def test_historico_2020_2026_por_mes(self):
        tarefas = planejar("todos", "historico_completo", 2020, date(2026, 12, 6))
        self.assertEqual(len(tarefas), 84)
        self.assertEqual(tarefas[0], {"bloco": "todos", "ano": 2020, "mes": 1})
        self.assertEqual(tarefas[-1], {"bloco": "todos", "ano": 2026, "mes": 12})

    def test_atualizacao_na_virada(self):
        tarefas = planejar("municipio_tipo", "mensal", hoje=date(2026, 1, 3))
        self.assertEqual([(t["ano"], t["mes"]) for t in tarefas],
                         [(2026, 1), (2025, 12), (2025, 11), (2025, 10)])

    def test_fabricacao_nao_e_marca_modelo(self):
        self.assertEqual(c.classificar_bloco("Quantidade de Veículos por UF Município Ano de Fabricação Modelo"),
                         "ano_fabricacao")

    def test_detalhe_eixos_nao_duplica_tabela_tipo(self):
        self.assertIsNone(c.classificar_bloco("Quantidade por UF Município Tipo Espécie e Eixos"))
        self.assertEqual(c.classificar_bloco("Frota por Município e Tipo"), "municipio_tipo")

    def test_checkpoint_apenas_apos_mes_gravado(self):
        with tempfile.TemporaryDirectory() as tmp:
            itens = [{"competencia": "2026-10", "ano": 2026, "mes_num": 10, "bloco": "municipio_tipo",
                      "url": "https://example.org/frota.csv", "arquivo": "frota.csv", "titulo": "Frota", "ext": ".csv"}]
            with patch.object(c, "PASTA_DADOS", tmp), patch.object(c, "WORKER", True), \
                 patch.object(c, "baixar_arquivo", return_value=("unused", "sha")), \
                 patch.object(c, "detectar_formato", return_value="csv"), \
                 patch.object(c, "ler_tabelas", return_value=[("arquivo", pd.DataFrame([
                     {"uf": "ES", "municipio": "Vitoria", "automovel": 100}]), "ES")]):
                c.processar_bloco("municipio_tipo", itens)
            controle = json.loads((Path(tmp) / "frota_municipio_tipo_controle.json").read_text())
            self.assertEqual(controle["arquivos"][itens[0]["url"]]["competencia"], "2026-10")
            self.assertEqual(pd.read_csv(Path(tmp) / "frota_municipio_tipo_serie_2026.csv")["quantidade"].tolist(), [100])

    def test_falha_de_gravacao_nao_marca_checkpoint(self):
        with tempfile.TemporaryDirectory() as tmp:
            itens = [{"competencia": "2026-10", "ano": 2026, "mes_num": 10, "bloco": "municipio_tipo",
                      "url": "https://example.org/frota.csv", "arquivo": "frota.csv", "titulo": "Frota", "ext": ".csv"}]
            with patch.object(c, "PASTA_DADOS", tmp), patch.object(c, "WORKER", True), \
                 patch.object(c, "baixar_arquivo", return_value=("unused", "sha")), \
                 patch.object(c, "detectar_formato", return_value="csv"), \
                 patch.object(c, "ler_tabelas", return_value=[("arquivo", pd.DataFrame([
                     {"uf": "ES", "municipio": "Vitoria", "automovel": 100}]), "ES")]), \
                 patch.object(c, "atualizar_serie", side_effect=OSError("disk full")):
                with self.assertRaises(OSError):
                    c.processar_bloco("municipio_tipo", itens)
            self.assertFalse((Path(tmp) / "frota_municipio_tipo_controle.json").exists())

    def test_preserva_mes_concluido_antes_de_interrupcao(self):
        with tempfile.TemporaryDirectory() as tmp:
            itens = [{"competencia": f"2026-{mes}", "ano": 2026, "mes_num": int(mes), "bloco": "municipio_tipo",
                      "url": f"https://example.org/{mes}.csv", "arquivo": f"{mes}.csv", "titulo": "Frota", "ext": ".csv"}
                     for mes in ("10", "09")]
            with patch.object(c, "PASTA_DADOS", tmp), patch.object(c, "WORKER", True), \
                 patch.object(c, "baixar_arquivo", side_effect=[("unused", "sha"), KeyboardInterrupt()]), \
                 patch.object(c, "detectar_formato", return_value="csv"), \
                 patch.object(c, "ler_tabelas", return_value=[("arquivo", pd.DataFrame([
                     {"uf": "ES", "municipio": "Vitoria", "automovel": 100}]), "ES")]):
                with self.assertRaises(KeyboardInterrupt):
                    c.processar_bloco("municipio_tipo", itens)
            controle = json.loads((Path(tmp) / "frota_municipio_tipo_controle.json").read_text())
            self.assertEqual(list(controle["arquivos"]), [itens[0]["url"]])

    def test_consolidacao_preserva_historico_e_substitui_mes_sem_somar(self):
        with tempfile.TemporaryDirectory() as tmp:
            dados, parciais = Path(tmp) / "dados", Path(tmp) / "parciais"
            dados.mkdir()
            pasta = parciais / "frota-teste"
            pasta.mkdir(parents=True)
            with patch.object(c, "PASTA_DADOS", str(dados)):
                c.atualizar_serie("municipio_tipo", 2026, pd.concat([
                    registros("2026-09", 90), registros("2026-10", 95)]))
            c.salvar_df_csv(str(pasta / "frota_municipio_tipo_serie_2026.csv"), registros("2026-10", 100))
            with patch.object(c, "PASTA_DADOS", str(dados)):
                consolidar(parciais, dados)
                consolidar(parciais, dados)
            df = pd.read_csv(dados / "frota_municipio_tipo_serie_2026.csv")
            self.assertEqual(df["quantidade"].tolist(), [90, 100])

    def test_json_sem_perder_colunas_municipios_ou_fonte(self):
        with tempfile.TemporaryDirectory() as tmp:
            dados = Path(tmp)
            c.salvar_df_csv(str(dados / "frota_municipio_tipo_serie_2026.csv"),
                            pd.concat([registros("2026-10", 100), registros("2026-10", 250, "Serra")]))
            saida = exportar_json("municipio_tipo", dados)
            rows = json.loads((dados / "frota_municipio_tipo_tabular.json").read_text())
            self.assertEqual(saida["linhas"], 2)
            self.assertEqual(rows[1]["municipio"], "Serra")
            self.assertEqual(rows[1]["quantidade"], 250)
            self.assertEqual(rows[0]["fonte"], c.FONTE)

    def test_json_grande_se_divide_sem_cortar_dados(self):
        with tempfile.TemporaryDirectory() as tmp:
            dados = Path(tmp)
            df = pd.concat([registros("2026-10", n, f"Cidade {n}") for n in range(10)])
            c.salvar_df_csv(str(dados / "frota_municipio_tipo_serie_2026.csv"), df)
            saida = exportar_json("municipio_tipo", dados, limite=600)
            self.assertGreater(len(saida["arquivos"]), 1)
            rows = [r for parte in saida["arquivos"] for r in json.loads((dados / parte["arquivo"]).read_text())]
            self.assertEqual([r["quantidade"] for r in rows], list(range(10)))

    def test_catalogo_informa_bloco_ausente(self):
        with tempfile.TemporaryDirectory() as tmp:
            dados = Path(tmp)
            gerar_catalogo(dados)
            x = json.loads((dados / "frota_catalogo.json").read_text())
            self.assertIn("marca_modelo", x["blocos_sem_serie"])
            self.assertEqual(x["bases"], [])

    def test_leitura_excel_filtra_es_preserva_valores(self):
        with tempfile.TemporaryDirectory() as tmp:
            wb = Workbook()
            ws = wb.active
            ws.append(["Frota por município", None, None])
            ws.append(["UF", "Município", "Automóvel"])
            ws.append(["ES", "Vitoria", 100])
            ws.append(["RJ", "Rio de Janeiro", 900])
            ws.append(["ES", "Serra", 250])
            arquivo = Path(tmp) / "planilha.xlsx"
            wb.save(arquivo)
            partes = list(c.ler_tabelas(str(arquivo), "xlsx", "planilha"))
            self.assertEqual(partes[0][1]["municipio"].tolist(), ["Vitoria", "Serra"])
            self.assertEqual(partes[0][1]["automovel"].tolist(), [100, 250])

    def test_cabecalho_nacional_oficial(self):
        cabecalho = ["Grandes Regiões e\nUnidades da Federação", "TOTAL", "AUTOMÓVEL"]
        self.assertTrue(c.eh_linha_cabecalho([c.normalizar_chave(v) for v in cabecalho]))
        self.assertEqual(c.nomes_colunas(cabecalho), ["uf", "total", "automovel"])


if __name__ == "__main__":
    unittest.main()
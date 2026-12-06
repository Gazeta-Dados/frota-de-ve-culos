"""Matriz de coleta por mês; cada worker salva os blocos completos daquele período."""
import json
import os
from datetime import date

BLOCOS = ("uf_tipo", "municipio_tipo", "combustivel", "ano_fabricacao", "marca_modelo")


def planejar(bloco="todos", modo="mensal", inicio=2020, hoje=None):
    hoje = hoje or date.today()
    if bloco != "todos" and bloco not in BLOCOS:
        raise ValueError("Bloco de frota desconhecido")
    if modo not in ("mensal", "historico_completo", "teste_rapido", "apenas_tabular"):
        raise ValueError("Modo desconhecido")
    if not 2000 <= inicio <= hoje.year:
        raise ValueError("Ano inicial inválido")
    tarefas = []
    if modo == "apenas_tabular":
        return [{"bloco": bloco, "ano": hoje.year, "mes": 0}]
    if modo == "historico_completo":
        for ano in range(inicio, hoje.year + 1):
            meses = range(1, (hoje.month if ano == hoje.year else 12) + 1)
            tarefas.extend({"bloco": bloco, "ano": ano, "mes": mes} for mes in meses)
    else:
        # Olha quatro meses, incluindo a virada do ano e o atraso de publicação.
        for atraso in range(4):
            indice = hoje.year * 12 + hoje.month - 1 - atraso
            ano, mes = divmod(indice, 12)
            tarefas.append({"bloco": bloco, "ano": ano, "mes": mes + 1})
    if len(tarefas) > 256:
        raise ValueError("Mais de 256 meses; escolha um ano inicial mais recente")
    return tarefas


if __name__ == "__main__":
    tarefas = planejar(os.getenv("BLOCO_FROTA", "todos"), os.getenv("MODO_EXECUCAO", "mensal"),
                       int(os.getenv("ANO_INICIAL_HISTORICO", "2020")))
    print(json.dumps({"include": tarefas}))
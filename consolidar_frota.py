"""Consolidação única dos workers; JSON tabular sem truncar linhas ou colunas."""
import argparse
import csv
import gzip
import json
import os
import tempfile
from pathlib import Path

import pandas as pd
import coletor_frota_senatran as coletor


def unir_controle(destino, recebido, competencias):
    atual = coletor.carregar_json(str(destino), {"arquivos": {}})
    novo = json.loads(recebido.read_text(encoding="utf-8"))
    atual.setdefault("arquivos", {}).update({
        url: registro for url, registro in novo.get("arquivos", {}).items()
        if registro["competencia"] in competencias
    })
    for chave in ("bloco", "titulo"):
        if chave in novo:
            atual[chave] = novo[chave]
    if competencias:
        atual["ultimo_mes_competencia"] = max(atual.get("ultimo_mes_competencia", ""), max(competencias))
    coletor.salvar_json(str(destino), atual)


def consolidar(parciais, dados):
    dados.mkdir(parents=True, exist_ok=True)
    coletor.PASTA_DADOS = str(dados)
    afetados = set()
    for bloco in coletor.BLOCOS:
        for pasta in sorted(parciais.iterdir()) if parciais.exists() else []:
            if not pasta.is_dir():
                continue
            competencias = set()
            for arquivo in sorted(pasta.glob(f"frota_{bloco}_serie_*.csv*")):
                df = pd.read_csv(arquivo, dtype=str, keep_default_na=False)
                if df.empty:
                    continue
                competencias.update(df["competencia"])
                for ano, parte in df.groupby("ano_ref"):
                    parte["quantidade"] = pd.to_numeric(parte["quantidade"], errors="raise").astype("Int64")
                    coletor.atualizar_serie(bloco, int(ano), parte)
                afetados.add(bloco)
            controle = pasta / f"frota_{bloco}_controle.json"
            if controle.exists() and competencias:
                unir_controle(dados / controle.name, controle, competencias)
    return afetados


def exportar_json(bloco, dados, limite=90 * 1024 * 1024):
    """Fluxo incremental: mantém todas as colunas e UFs, não soma categorias diferentes.

    Arquivos muito grandes viram JSONs numerados, com índice explícito; nunca corta dados.
    """
    arquivos = sorted(dados.glob(f"frota_{bloco}_serie_*.csv*"))
    if not arquivos:
        return None
    # staging evita substituir o JSON anterior se uma série estiver corrompida.
    with tempfile.TemporaryDirectory(dir=dados) as temp:
        staging = Path(temp)
        base = f"frota_{bloco}_tabular"
        partes, competencias, municipios, colunas = [], set(), set(), []
        stream = None
        tamanho, linhas, total = 0, 0, 0

        def abrir():
            nonlocal stream, tamanho, linhas
            stream = (staging / f"{base}_parte_{len(partes) + 1:03d}.json").open("wb")
            stream.write(b"[")
            tamanho, linhas = 1, 0

        def fechar():
            nonlocal stream
            if stream is not None:
                stream.write(b"]\n")
                nome = Path(stream.name).name
                stream.close()
                partes.append({"arquivo": nome, "linhas": linhas})
                stream = None

        abrir()
        try:
            for arquivo in arquivos:
                opener = gzip.open if arquivo.suffix == ".gz" else open
                with opener(arquivo, "rt", encoding="utf-8-sig", newline="") as entrada:
                    leitor = csv.DictReader(entrada)
                    if not leitor.fieldnames or "quantidade" not in leitor.fieldnames:
                        raise ValueError(f"Série inválida: {arquivo}")
                    for chave in leitor.fieldnames:
                        if chave not in colunas:
                            colunas.append(chave)
                    for registro in leitor:
                        registro["quantidade"] = int(registro["quantidade"])
                        payload = json.dumps(registro, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
                        if tamanho + len(payload) + 3 > limite and linhas:
                            fechar()
                            abrir()
                        if stream is None:
                            raise RuntimeError("Saída JSON não aberta")
                        stream.write((b",\n" if linhas else b"") + payload)
                        tamanho += len(payload) + 2
                        linhas += 1
                        total += 1
                        competencias.add(registro["competencia"])
                        for chave, valor in registro.items():
                            if chave.startswith("municipio") and valor:
                                municipios.add(valor)
            fechar()
        except BaseException:
            if stream is not None:
                stream.close()
            raise
        if len(partes) == 1:
            nome = base + ".json"
            (staging / partes[0]["arquivo"]).rename(staging / nome)
            partes[0]["arquivo"] = nome
        for parte in partes:
            os.replace(staging / parte["arquivo"], dados / parte["arquivo"])
        nomes = {p["arquivo"] for p in partes}
        for antigo in list(dados.glob(base + "_parte_*.json")) + [dados / (base + ".json")]:
            if antigo.exists() and antigo.name not in nomes:
                antigo.unlink()
    return {"bloco": bloco, "fonte": coletor.FONTE, "linhas": total,
            "competencias": sorted(competencias), "municipios": len(municipios),
            "colunas": colunas, "arquivos": partes}


def gerar_catalogo(dados):
    saidas = [saida for b in coletor.BLOCOS if (saida := exportar_json(b, dados)) is not None]
    coletor.salvar_json(str(dados / "frota_catalogo.json"), {
        "observacao": "Cada bloco é uma visão da mesma frota; não somar blocos nem estoques mensais.",
        "bases": saidas, "blocos_sem_serie": [b for b in coletor.BLOCOS if b not in {s["bloco"] for s in saidas}]
    })
    return saidas


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--parciais", type=Path, default=Path("parciais"))
    parser.add_argument("--dados", type=Path, default=Path("dados"))
    args = parser.parse_args()
    consolidar(args.parciais, args.dados)
    print(json.dumps(gerar_catalogo(args.dados), ensure_ascii=False, indent=2))
"""Confere pedidos contra entregas e gera um relatório de divergências em Excel."""

import argparse
from pathlib import Path

import pandas as pd
from openpyxl.styles import Font, PatternFill

CORES = {
    "OK": "C6EFCE",
    "Faltou": "FFC7CE",
    "Não entregue": "FFC7CE",
    "Sobrou": "FFEB9C",
    "Entregue sem pedido": "FFEB9C",
}


def carregar(caminho_pedidos, caminho_entregas):
    # sep=None deixa o pandas descobrir se o CSV usa vírgula ou ponto e vírgula
    pedidos = pd.read_csv(caminho_pedidos, sep=None, engine="python")
    entregas = pd.read_csv(caminho_entregas, sep=None, engine="python")
    return pedidos, entregas


def conferir(pedidos, entregas):
    # Se o mesmo item aparecer em mais de uma linha, soma as quantidades
    entregas = entregas.groupby(["pedido_id", "produto"], as_index=False)[
        "qtd_entregue"
    ].sum()

    base = pedidos.merge(
        entregas, on=["pedido_id", "produto"], how="outer", indicator=True
    )
    base["cliente"] = base["cliente"].fillna("(sem pedido)")
    base["qtd_pedida"] = base["qtd_pedida"].fillna(0).astype(int)
    base["qtd_entregue"] = base["qtd_entregue"].fillna(0).astype(int)
    base["diferenca"] = base["qtd_entregue"] - base["qtd_pedida"]

    def classificar(linha):
        if linha["_merge"] == "left_only":
            return "Não entregue"
        if linha["_merge"] == "right_only":
            return "Entregue sem pedido"
        if linha["diferenca"] < 0:
            return "Faltou"
        if linha["diferenca"] > 0:
            return "Sobrou"
        return "OK"

    base["situacao"] = base.apply(classificar, axis=1)

    colunas = [
        "pedido_id", "cliente", "produto",
        "qtd_pedida", "qtd_entregue", "diferenca", "situacao",
    ]
    return base[colunas].sort_values(["pedido_id", "produto"]).reset_index(drop=True)


def montar_resumo(todos):
    resumo = (
        todos["situacao"]
        .value_counts()
        .rename_axis("situacao")
        .reset_index(name="total")
    )
    return resumo


def formatar_planilha(planilha):
    for celula in planilha[1]:
        celula.font = Font(bold=True)
        celula.fill = PatternFill("solid", fgColor="D9D9D9")

    for coluna in planilha.columns:
        maior = max(len(str(c.value)) if c.value is not None else 0 for c in coluna)
        planilha.column_dimensions[coluna[0].column_letter].width = maior + 3

    # Pinta a linha inteira conforme a situação
    cabecalho = [c.value for c in planilha[1]]
    if "situacao" in cabecalho:
        indice = cabecalho.index("situacao")
        for linha in planilha.iter_rows(min_row=2):
            cor = CORES.get(linha[indice].value)
            if cor:
                for celula in linha:
                    celula.fill = PatternFill("solid", fgColor=cor)


def exportar(todos, resumo, caminho_saida):
    divergencias = todos[todos["situacao"] != "OK"]

    caminho_saida.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(caminho_saida, engine="openpyxl") as escritor:
        resumo.to_excel(escritor, sheet_name="Resumo", index=False)
        divergencias.to_excel(escritor, sheet_name="Divergências", index=False)
        todos.to_excel(escritor, sheet_name="Todos os itens", index=False)
        for planilha in escritor.book.worksheets:
            formatar_planilha(planilha)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--pedidos", default="dados/pedidos.csv")
    parser.add_argument("--entregas", default="dados/entregas.csv")
    parser.add_argument("--saida", default="saida/relatorio_divergencias.xlsx")
    args = parser.parse_args()

    pedidos, entregas = carregar(args.pedidos, args.entregas)
    todos = conferir(pedidos, entregas)
    resumo = montar_resumo(todos)
    exportar(todos, resumo, Path(args.saida))

    total = len(todos)
    divergentes = int((todos["situacao"] != "OK").sum())
    print(f"{total} itens conferidos, {divergentes} com divergência.")
    print()
    print(resumo.to_string(index=False))
    print()
    print(f"Relatório salvo em {args.saida}")


if __name__ == "__main__":
    main()

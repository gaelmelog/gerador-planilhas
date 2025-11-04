
### `gerador.py`
#!/usr/bin/env python3
import argparse
import pandas as pd
from pathlib import Path

def gerar_demo_csv(path: Path):
    df = pd.DataFrame({
        "Produto": ["Café","Chá","Leite","Café","Chá","Achocolatado","Café","Leite","Chá","Café"],
        "Categoria": ["A","B","A","A","C","B","A","A","B","C"],
        "Quantidade": [10,5,8,7,4,3,12,6,9,2],
        "Preço": [12.5,9.9,6.5,12.5,8.0,13.0,12.5,6.5,9.9,12.5]
    })
    df.to_csv(path, index=False, encoding="utf-8")
    print(f"✓ Demo criado em: {path}")

def carregar_csv(path: Path) -> pd.DataFrame:
    if not path.exists():
        raise FileNotFoundError(f"Arquivo não encontrado: {path}")
    return pd.read_csv(path)

def gerar_resumo(df: pd.DataFrame) -> pd.DataFrame:
    resumo = {}
    resumo["Linhas"] = [len(df)]
    resumo["Colunas"] = [len(df.columns)]
    # estatísticas numéricas básicas
    nums = df.select_dtypes(include="number")
    for col in nums.columns:
        resumo[f"{col}_soma"] = [float(nums[col].sum())]
        resumo[f"{col}_média"] = [float(nums[col].mean())]
        resumo[f"{col}_mín"] = [float(nums[col].min())]
        resumo[f"{col}_máx"] = [float(nums[col].max())]
    return pd.DataFrame(resumo)

def filtrar(df: pd.DataFrame, coluna: str, valor: str) -> pd.DataFrame:
    if coluna not in df.columns:
        raise ValueError(f"Coluna '{coluna}' não existe no CSV.")
    return df[df[coluna].astype(str) == str(valor)]

def salvar_excel(dados: pd.DataFrame, resumo: pd.DataFrame, filtrado: pd.DataFrame, saida: Path):
    with pd.ExcelWriter(saida, engine="openpyxl") as writer:
        dados.to_excel(writer, index=False, sheet_name="Dados")
        resumo.to_excel(writer, index=False, sheet_name="Resumo")
        filtrado.to_excel(writer, index=False, sheet_name="Filtrado")
    print(f"✓ Excel gerado: {saida}")

def main():
    ap = argparse.ArgumentParser(description="Gerador de planilhas Excel a partir de CSV.")
    ap.add_argument("--input", "-i", type=Path, help="Caminho do CSV de entrada (ex: dados.csv)")
    ap.add_argument("--saida", "-o", type=Path, default=Path("relatorio.xlsx"), help="Arquivo .xlsx de saída")
    ap.add_argument("--coluna", "-c", type=str, default=None, help="Coluna para filtrar (opcional)")
    ap.add_argument("--filtro", "-f", type=str, default=None, help="Valor do filtro (opcional)")
    ap.add_argument("--demo", action="store_true", help="Gera um CSV de demo chamado dados.csv")
    args = ap.parse_args()

    if args.demo:
        gerar_demo_csv(Path("dados.csv"))
        return

    if not args.input:
        ap.error("Você deve informar --input <arquivo.csv> ou usar --demo.")

    df = carregar_csv(args.input)
    resumo = gerar_resumo(df)

    if args.coluna and args.filtro is not None:
        df_filtrado = filtrar(df, args.coluna, args.filtro)
    else:
        # sem filtro → retorna DataFrame vazio com mensagem amigável
        df_filtrado = pd.DataFrame({"Info": ["Sem filtro aplicado"]})

    salvar_excel(df, resumo, df_filtrado, args.saida)

if __name__ == "__main__":
    main()

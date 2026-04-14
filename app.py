from __future__ import annotations

import json
import subprocess
import sys
import tempfile
from datetime import date, datetime
from pathlib import Path

import pandas as pd
import streamlit as st


PROJECT_DIR = Path(__file__).resolve().parent
COLLECTOR_PATH = PROJECT_DIR / "collector.py"

FRONT_COLUMN_LABELS = {
    "date_label": "Data",
    "adults": "Adultos",
    "children": "Criancas",
    "children_ages": "Idades das criancas",
    "rooms": "Quartos",
    "tariff_rule": "Regra tarifaria",
    "include_taxes": "Incluir impostos",
    "price_source": "Origem do preco",
    "hotel_role": "Tipo de hotel",
    "searched_hotel": "Hotel pesquisado",
    "search_term": "Termo de busca",
    "search_attempts": "Tentativas de busca",
    "found_hotel_name": "Hotel encontrado",
    "price_text": "Tarifa coletada",
    "price_value": "Valor numerico",
    "rating_text": "Avaliacao",
    "matched": "Match",
    "match_score": "Score de match",
    "status_code": "Codigo de status",
}


def normalize_table(df: pd.DataFrame) -> pd.DataFrame:
    cleaned = df.copy()
    for column in cleaned.columns:
        cleaned[column] = cleaned[column].apply(
            lambda value: "-" if value is None or str(value).strip() == "" or str(value).lower() == "nan" else value
        )
    return cleaned


def localize_front_columns(df: pd.DataFrame) -> pd.DataFrame:
    return df.rename(columns={column: FRONT_COLUMN_LABELS.get(column, column) for column in df.columns})


def run_collector(config: dict[str, object]) -> tuple[Path, dict[str, object]]:
    temp_dir = Path(tempfile.mkdtemp(prefix="rate_shopper_"))
    config_path = temp_dir / "config.json"
    output_file = temp_dir / "rate_shopper_booking.xlsx"

    payload = {
        **config,
        "output_file": str(output_file),
    }
    config_path.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")

    result = subprocess.run(
        [sys.executable, str(COLLECTOR_PATH), str(config_path)],
        cwd=str(PROJECT_DIR),
        capture_output=True,
        text=True,
        encoding="utf-8",
    )

    if result.returncode != 0:
        error_message = result.stderr.strip() or result.stdout.strip() or "Erro desconhecido ao executar collector.py"
        raise RuntimeError(error_message)

    if not output_file.exists():
        raise RuntimeError("O arquivo Excel nao foi gerado.")

    metadata: dict[str, object] = {}
    stdout_lines = [line.strip() for line in result.stdout.splitlines() if line.strip()]
    if stdout_lines:
        try:
            metadata = json.loads(stdout_lines[-1])
        except json.JSONDecodeError:
            metadata = {"message": stdout_lines[-1]}

    return output_file, metadata


def load_excel_views(output_file: Path) -> tuple[pd.DataFrame, pd.DataFrame]:
    workbook = pd.ExcelFile(output_file)
    raw_df = normalize_table(pd.read_excel(workbook, sheet_name="Dados Coletados"))
    grid_df = normalize_table(pd.read_excel(workbook, sheet_name="Grade Tarifaria"))
    return raw_df, grid_df


def compute_summary(raw_df: pd.DataFrame, metadata: dict[str, object]) -> dict[str, int]:
    matched_count = int((raw_df.get("matched", pd.Series(dtype=str)) == "SIM").sum())
    no_match_count = int((raw_df.get("matched", pd.Series(dtype=str)) == "NAO").sum())
    with_rate_count = int(pd.to_numeric(raw_df.get("price_value", pd.Series(dtype=float)), errors="coerce").notna().sum())
    low_confidence_count = int((pd.to_numeric(raw_df.get("match_score", pd.Series(dtype=float)), errors="coerce").fillna(0) < 88).sum())

    return {
        "rows_raw": int(metadata.get("rows_raw", len(raw_df))),
        "matched_count": int(metadata.get("matched_count", matched_count)),
        "no_match_count": int(metadata.get("no_match_count", no_match_count)),
        "with_rate_count": int(metadata.get("with_rate_count", with_rate_count)),
        "low_confidence_count": int(metadata.get("low_confidence_count", low_confidence_count)),
    }


def parse_children_ages_input(children_ages_text: str) -> list[int]:
    raw_tokens = [token.strip() for token in children_ages_text.split(",") if token.strip()]
    if not raw_tokens:
        return []

    try:
        return [int(token) for token in raw_tokens]
    except ValueError as exc:
        raise ValueError("Informe as idades das criancas separadas por virgula, usando apenas numeros.") from exc


def render_sidebar() -> tuple[bool, dict[str, object]]:
    with st.sidebar:
        st.header("Configuracoes")

        destino = st.text_input("Destino", value="Natal")
        hotel_principal = st.text_input("Hotel principal", value="Hotel Senac Barreira Roxa")
        concorrentes_texto = st.text_area(
            "Concorrentes (um por linha)",
            value="\n".join(
                [
                    "Golden Tulip Natal Ponta Negra",
                    "Majestic Ponta Negra Beach",
                    "Praiamar Express Hotel",
                    "Quality Hotel And Suites Natal",
                    "Transamerica Executive Natal",
                    "Visual Praia Hotel",
                ]
            ),
            height=220,
        )
        data_inicial = st.date_input("Data inicial", value=date.today())
        num_dias = st.number_input("Quantidade de dias", min_value=1, max_value=60, value=7, step=1)
        adultos = st.number_input("Adultos", min_value=1, max_value=10, value=2, step=1)
        criancas = st.number_input("Criancas", min_value=0, max_value=6, value=0, step=1)
        idades_criancas = st.text_input("Idades das criancas", value="", placeholder="Ex.: 5, 8")
        quartos = st.number_input("Quartos", min_value=1, max_value=5, value=1, step=1)
        tarifa_regra = st.selectbox(
            "Tipo de tarifa",
            options=[
                "Menor tarifa disponivel",
                "Menor tarifa com cafe da manha",
                "Menor tarifa com cancelamento gratis",
            ],
            index=0,
        )
        incluir_impostos = st.checkbox("Incluir impostos no valor final", value=True)
        headless = st.checkbox("Rodar navegador oculto", value=True)
        gerar = st.button("Gerar comparacao", use_container_width=True)

    concorrentes = [item.strip() for item in concorrentes_texto.splitlines() if item.strip()]
    config = {
        "destination": destino.strip(),
        "hotel_principal": hotel_principal.strip(),
        "competitors": concorrentes,
        "start_date": datetime.combine(data_inicial, datetime.min.time()).strftime("%Y-%m-%d"),
        "num_days": int(num_dias),
        "adults": int(adultos),
        "children": int(criancas),
        "children_ages": idades_criancas.strip(),
        "rooms": int(quartos),
        "tariff_rule": tarifa_regra,
        "include_taxes": bool(incluir_impostos),
        "headless": bool(headless),
    }
    return gerar, config


def validate_config(config: dict[str, object]) -> None:
    if not str(config["destination"]).strip():
        raise ValueError("Preencha o destino.")

    if not str(config["hotel_principal"]).strip():
        raise ValueError("Preencha o hotel principal.")

    if not config["competitors"]:
        raise ValueError("Adicione pelo menos um concorrente.")

    children = int(config["children"])
    children_ages = parse_children_ages_input(str(config["children_ages"]))

    if children == 0 and children_ages:
        raise ValueError("Remova as idades das criancas ou informe a quantidade de criancas.")

    if children > 0 and len(children_ages) != children:
        raise ValueError("A quantidade de idades informadas deve ser igual ao numero de criancas.")

    config["children_ages"] = children_ages


def show_results(raw_df: pd.DataFrame, grid_df: pd.DataFrame, metadata: dict[str, object], output_file: Path) -> None:
    summary = compute_summary(raw_df, metadata)

    st.success("Coleta concluida com sucesso.")

    metric_columns = st.columns(5)
    metric_columns[0].metric("Registros", summary["rows_raw"])
    metric_columns[1].metric("Matches", summary["matched_count"])
    metric_columns[2].metric("Sem match", summary["no_match_count"])
    metric_columns[3].metric("Com tarifa", summary["with_rate_count"])
    metric_columns[4].metric("Baixa confianca", summary["low_confidence_count"])

    occupancy_text = (
        f"Busca configurada para {metadata.get('adults', 2)} adulto(s), "
        f"{metadata.get('children', 0)} crianca(s), "
        f"{metadata.get('rooms', 1)} quarto(s), "
        f"regra '{metadata.get('tariff_rule', '-')}', "
        f"impostos {metadata.get('include_taxes', '-')}, "
        f"origem principal do preco: {metadata.get('price_source', '-')}"
    )
    if metadata.get("children_ages", "-") != "-":
        occupancy_text += f", idades: {metadata.get('children_ages')}"
    st.caption(occupancy_text)
    st.info(
        "O sistema prioriza a tarifa encontrada na pagina do hotel e usa o preco do card da busca apenas como fallback."
    )

    preferred_raw_columns = [
        "date_label",
        "adults",
        "children",
        "children_ages",
        "rooms",
        "tariff_rule",
        "include_taxes",
        "price_source",
        "hotel_role",
        "searched_hotel",
        "search_term",
        "search_attempts",
        "found_hotel_name",
        "price_text",
        "price_value",
        "rating_text",
        "matched",
        "match_score",
        "status_code",
    ]
    available_raw_columns = [column for column in preferred_raw_columns if column in raw_df.columns]

    low_confidence_df = raw_df.copy()
    low_confidence_df["match_score_numeric"] = pd.to_numeric(low_confidence_df.get("match_score"), errors="coerce").fillna(0)
    low_confidence_df = low_confidence_df[
        (low_confidence_df.get("matched", pd.Series(dtype=str)) == "NAO")
        | (low_confidence_df["match_score_numeric"] < 88)
    ]
    low_confidence_df = low_confidence_df[available_raw_columns]
    raw_front_df = localize_front_columns(raw_df[available_raw_columns])
    low_confidence_front_df = localize_front_columns(low_confidence_df)
    grid_front_df = localize_front_columns(grid_df)

    tabs = st.tabs(["Resumo", "Dados coletados", "Grade tarifaria"])

    with tabs[0]:
        st.subheader("Visao geral")
        st.write(
            "A coleta agora destaca score de match, termo usado na busca e tentativas executadas por hotel. "
            "Os casos abaixo merecem revisao manual porque ficaram sem match ou com score abaixo do limite alto."
        )

        if low_confidence_df.empty:
            st.info("Nenhum caso de baixa confianca foi encontrado nesta execucao.")
        else:
            st.dataframe(low_confidence_front_df, use_container_width=True, height=360)

    with tabs[1]:
        st.subheader("Dados coletados")
        st.dataframe(raw_front_df, use_container_width=True, height=500)

    with tabs[2]:
        st.subheader("Grade tarifaria")
        st.dataframe(grid_front_df, use_container_width=True, height=500)

    with open(output_file, "rb") as file:
        st.download_button(
            label="Baixar Excel",
            data=file.read(),
            file_name="rate_shopper_booking.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )


def main() -> None:
    st.set_page_config(page_title="Rate Shopper Hoteleiro", page_icon="🏨", layout="wide")
    st.title("Rate Shopper Hoteleiro")
    st.caption("Comparador de tarifas com coleta na Booking e exportacao automatica para Excel.")

    gerar, config = render_sidebar()
    if not gerar:
        st.info("Preencha os campos na lateral e clique em Gerar comparacao.")
        return

    try:
        validate_config(config)
    except ValueError as exc:
        st.error(str(exc))
        return

    try:
        with st.spinner("Coletando dados e montando o Excel..."):
            output_file, metadata = run_collector(config)
            raw_df, grid_df = load_excel_views(output_file)

        show_results(raw_df, grid_df, metadata, output_file)
    except Exception as exc:
        st.error("Erro ao executar a coleta.")
        st.code(str(exc))



if __name__ == '__main__':
    main()



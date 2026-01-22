
import pandas as pd
from openpyxl import Workbook
from datetime import datetime
import sys
import os
import logging
import zipfile
import json
from pathlib import Path


logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s - %(levelname)s - %(message)s",
    handlers=[logging.StreamHandler(sys.stdout)],
)

BASE_DIR = Path(__file__).resolve().parent



DEFAULT_VALUES = {
    
    "contact_name": os.getenv("CONTACT_NAME", "SEU_NOME"),
    "contact_phone": os.getenv("CONTACT_PHONE", "SEU_TELEFONE"),
    "contact_email": os.getenv("CONTACT_EMAIL", "seu@email.com"),
    
    "vendor_code": os.getenv("VENDOR_CODE", "VENDOR"),
    "currency": os.getenv("CURRENCY", "USD"),
    "lead_time": int(os.getenv("LEAD_TIME_DAYS", "35")),
    
    "default_exp_date": os.getenv("DEFAULT_EXP_DATE", "02-02-2026 00:00:00"),
    "default_effective_date": os.getenv("DEFAULT_EFFECTIVE_DATE", "01-01-2025 00:00:00"),
    "default_certificate": os.getenv("DEFAULT_CERTIFICATE", "ARC"),
    "default_description": os.getenv("DEFAULT_DESCRIPTION", "Descrição não fornecida"),
    "default_uom": os.getenv("DEFAULT_UOM", "NOT FOUND"),
}


BUYER_IDS = {
    "cliente_1": 24196,
    "cliente_2": 29079,
    "cliente_3": 30776,
    "cliente_4": 30777,
    "cliente_5": 30779,
    "cliente_6": 30780,
    "cliente_7": 30781,
    "cliente_8": 30782,
    "cliente_9": 30783,
    "cliente_10": 30784,
    "cliente_11": 30785,
    "cliente_12": 30786,
    "cliente_13": 30787,
    "cliente_14": 30788,
    "cliente_15": 30789,
    "cliente_16": 30790,
    "cliente_17": 30791,
    "cliente_18": 30792,
    "cliente_19": 30897,
}


def _load_special_buyer_ids_from_env() -> set[int]:
    raw = os.getenv("SPECIAL_BUYER_IDS", "").strip()
    if not raw:
        return set()
    out: set[int] = set()
    for part in raw.split(","):
        part = part.strip()
        if not part:
            continue
        if part.isdigit():
            out.add(int(part))
    return out


SPECIAL_BUYER_IDS_SET = _load_special_buyer_ids_from_env()



def normalize_company_name(name: str) -> str:
    """Normaliza comandos do usuário para bater com chaves tipo 'cliente_4'."""
    return str(name).strip().lower().replace(" ", "_")


def validate_input_file(file_path: str) -> bool:
    if not os.path.exists(file_path):
        raise FileNotFoundError(f"Arquivo não encontrado: {file_path}")
    if not file_path.lower().endswith(".xlsx"):
        raise ValueError("O arquivo deve ser um XLSX")
    return True


def load_config_from_env():
    """
    Carrega .env se existir (opcional).
    Se python-dotenv não estiver instalado, segue sem travar.
    """
    try:
        from dotenv import load_dotenv  # type: ignore
    except Exception:
        logging.warning("python-dotenv não instalado. Ignorando .env e usando variáveis de ambiente/valores padrão.")
        return

    env_path = BASE_DIR / ".env"
    if env_path.exists():
        load_dotenv(dotenv_path=env_path)
        
        DEFAULT_VALUES["contact_name"] = os.getenv("CONTACT_NAME", DEFAULT_VALUES["contact_name"])
        DEFAULT_VALUES["contact_phone"] = os.getenv("CONTACT_PHONE", DEFAULT_VALUES["contact_phone"])
        DEFAULT_VALUES["contact_email"] = os.getenv("CONTACT_EMAIL", DEFAULT_VALUES["contact_email"])
        DEFAULT_VALUES["vendor_code"] = os.getenv("VENDOR_CODE", DEFAULT_VALUES["vendor_code"])
        DEFAULT_VALUES["currency"] = os.getenv("CURRENCY", DEFAULT_VALUES["currency"])
        DEFAULT_VALUES["lead_time"] = int(os.getenv("LEAD_TIME_DAYS", str(DEFAULT_VALUES["lead_time"])))
        DEFAULT_VALUES["default_exp_date"] = os.getenv("DEFAULT_EXP_DATE", DEFAULT_VALUES["default_exp_date"])
        DEFAULT_VALUES["default_effective_date"] = os.getenv("DEFAULT_EFFECTIVE_DATE", DEFAULT_VALUES["default_effective_date"])
        DEFAULT_VALUES["default_certificate"] = os.getenv("DEFAULT_CERTIFICATE", DEFAULT_VALUES["default_certificate"])
        DEFAULT_VALUES["default_description"] = os.getenv("DEFAULT_DESCRIPTION", DEFAULT_VALUES["default_description"])
        DEFAULT_VALUES["default_uom"] = os.getenv("DEFAULT_UOM", DEFAULT_VALUES["default_uom"])
        logging.info(".env carregado com sucesso.")
    else:
        logging.warning("Arquivo .env não encontrado. Usando variáveis de ambiente/valores padrão.")


def load_buyers_from_json_if_exists() -> None:
    """
    Se existir buyers.json na pasta do script, ele substitui BUYER_IDS.
    Isso é ótimo pra GitHub (você commita buyers.example.json e mantém buyers.json fora do git).
    """
    global BUYER_IDS
    buyers_path = BASE_DIR / "buyers.json"
    if not buyers_path.exists():
        return
    try:
        with open(buyers_path, "r", encoding="utf-8") as f:
            data = json.load(f)
        if not isinstance(data, dict):
            raise ValueError("buyers.json precisa ser um objeto JSON (dict).")
        # normaliza chaves
        new_map = {}
        for k, v in data.items():
            nk = normalize_company_name(k)
            if v == "" or v is None:
                continue
            if isinstance(v, int):
                new_map[nk] = v
            elif isinstance(v, str) and v.strip().isdigit():
                new_map[nk] = int(v.strip())
        if new_map:
            BUYER_IDS = new_map
            logging.info("buyers.json carregado e aplicado.")
    except Exception as e:
        logging.warning(f"Falha ao ler buyers.json (seguindo com BUYER_IDS do código): {e}")


def make_buyer_list() -> list[tuple[str, int | str]]:
    """Lista final com buyers + geral."""
    items = list(BUYER_IDS.items())
    items.append(("geral", ""))  
    return items


def processar_stockrecords(input_file: str, uom_file: str):
    try:
        validate_input_file(input_file)
        validate_input_file(uom_file)

        logging.info(f"Lendo arquivo XLSX: {input_file}")
        df_base = pd.read_excel(input_file)

        logging.info(f"Lendo arquivo XLSX: {uom_file}")
        df_uom = pd.read_excel(uom_file)

        logging.info("Realizando limpeza e filtragem dos dados...")

        # Tipos numéricos
        df_base["Price"] = pd.to_numeric(df_base.get("Price"), errors="coerce")
        df_base["Qty Avl"] = pd.to_numeric(df_base.get("Qty Avl"), errors="coerce")

        
        if "Part Number" not in df_base.columns:
            raise KeyError("Coluna obrigatória não encontrada em stockrecords.xlsx: 'Part Number'")
        df_base["Part_Normalizado"] = df_base["Part Number"].astype(str).str.strip().str.upper()

        duplicatas = df_base[df_base.duplicated(subset=["Part_Normalizado"], keep=False)]
        if not duplicatas.empty:
            logging.warning(f"Encontradas {len(duplicatas)} linhas com Part Number duplicado.")
            logging.warning(f"Part Numbers duplicados: {duplicatas['Part_Normalizado'].unique().tolist()}")

        linhas_antes = len(df_base)
        df_base = df_base.drop_duplicates(subset=["Part_Normalizado"], keep="first")
        linhas_depois = len(df_base)
        logging.info(f"Removidas {linhas_antes - linhas_depois} linhas duplicatas.")
        df_base = df_base.drop(columns=["Part_Normalizado"])

        
        df_base = df_base[
            (df_base["Price"] != 0)
            & (df_base["Price"].notna())
            & (df_base["Qty Avl"] != 0)
            & (df_base["Qty Avl"].notna())
        ]

        # Data de expiração
        if "Exp Date" in df_base.columns:
            df_base["Exp Date"] = pd.to_datetime(df_base["Exp Date"], format="%m/%d/%Y", errors="coerce")
            df_base = df_base[
                (df_base["Exp Date"].isna())
                | (df_base["Exp Date"] >= pd.to_datetime("2025-05-01"))
            ]
        else:
            
            df_base["Exp Date"] = pd.NaT

        
        df_base["Preço Corrigido"] = (df_base["Price"].astype(float) * 1.10)
        df_base["Preço Corrigido"] = (df_base["Preço Corrigido"] * 1000).astype(int) / 1000

        
        conversao_aeroxchange = {
            "C.O.C.": "AAC",
            "ATA 106": "AAD",
            "FAA": "AB1",
            "EASA": "AB2",
            "JAA": "AB6",
            "FORM ONE": "AB2",
            "SEG VOO": "AAZ",
            "C.O.A": "AAZ",
            "SV TAG": "AAZ",
            "CALIBRATION": "AAD",
            "I.E.": "AAZ",
            "AR": "AAZ",
            "T.R.": "AAZ",
            "WO": "AAZ",
            "CAAC": "AB5",
            "CAA": "AB4",
            "PMCF": "AAZ",
            "C.O.M.": "AAC",
            "CTR": "AAZ",
        }
        if "Tag Type" not in df_base.columns:
            df_base["Tag Type"] = ""
        df_base["Conversão Aeroxchange"] = df_base["Tag Type"].map(conversao_aeroxchange)

        # Merge com UOM
        if "Part Number" not in df_uom.columns or "UOM" not in df_uom.columns:
            raise KeyError("UOM.xlsx precisa ter as colunas: 'Part Number' e 'UOM'")

        df_base["Part_Normalizado"] = df_base["Part Number"].astype(str).str.strip().str.upper()
        df_uom["Part_Normalizado"] = df_uom["Part Number"].astype(str).str.strip().str.upper()

        df_base = pd.merge(
            df_base,
            df_uom[["Part_Normalizado", "UOM"]],
            on="Part_Normalizado",
            how="left",
        )
        df_base = df_base.drop(columns=["Part_Normalizado"])

        # Condições
        if "Cond" not in df_base.columns:
            df_base["Cond"] = ""
        regras_cond = {"AI": "AR", "UNK": "AR", "UNS": "AR", "INS": "AR", "NEW": "NE"}
        df_base["Cond"] = df_base["Cond"].replace(regras_cond)

        # Garantir Part Description
        if "Part Description" not in df_base.columns:
            df_base["Part Description"] = DEFAULT_VALUES["default_description"]

        colunas_necessarias = [
            "Part Number",
            "Price",
            "Preço Corrigido",
            "Exp Date",
            "Qty Avl",
            "Part Description",
            "Tag Type",
            "Conversão Aeroxchange",
            "Cond",
            "UOM",
        ]
        
        for c in colunas_necessarias:
            if c not in df_base.columns:
                df_base[c] = ""
        df_base = df_base[colunas_necessarias]

        
        df_base.fillna(
            {
                "Part Description": DEFAULT_VALUES["default_description"],
                "UOM": DEFAULT_VALUES["default_uom"],
                "Conversão Aeroxchange": "",
            },
            inplace=True,
        )

        
        pn_sem_uom = df_base[df_base["UOM"] == DEFAULT_VALUES["default_uom"]]
        if not pn_sem_uom.empty:
            logging.warning(f"Encontrados {len(pn_sem_uom)} PNs sem UOM. Salvando em 'PNs_sem_UOM.xlsx'")
            pn_sem_uom[["Part Number", "Part Description"]].drop_duplicates().to_excel(
                "PNs_sem_UOM.xlsx", index=False
            )

        df_base = df_base[df_base["UOM"] != DEFAULT_VALUES["default_uom"]]

        
        df_base["Part_Normalizado"] = df_base["Part Number"].astype(str).str.strip().str.upper()
        duplicatas_finais = df_base[df_base.duplicated(subset=["Part_Normalizado"], keep=False)]
        df_base = df_base.drop(columns=["Part_Normalizado"])

        if not duplicatas_finais.empty:
            logging.error(f"ERRO: ainda existem {len(duplicatas_finais)} Part Numbers duplicados!")
            df_base = df_base.drop_duplicates(subset=["Part Number"], keep="first")
        else:
            logging.info("Verificação final: nenhum Part Number duplicado.")

        logging.info(f"Processamento concluído. {len(df_base)} linhas válidas.")
        return df_base

    except Exception as e:
        logging.error(f"Erro ao processar stockrecords: {str(e)}", exc_info=True)
        return None


def preencher_modelo(dados_df: pd.DataFrame, buyer_id, output_file: str):
    try:
        if dados_df is None or dados_df.empty:
            raise ValueError("DataFrame vazio - nada para processar")

        workbook = Workbook()
        sheet = workbook.active

        data_atual = datetime.now().strftime("%d-%m-%Y")
        primeira_linha = [
            "5.00R",
            data_atual,
            DEFAULT_VALUES["vendor_code"],  
            "Y",
            buyer_id,
            DEFAULT_VALUES["contact_email"],
        ]
        for col, valor in enumerate(primeira_linha, start=1):
            sheet.cell(row=1, column=col, value=valor)

        
        try:
            buyer_id_int = int(buyer_id) if str(buyer_id).strip() != "" else None
        except Exception:
            buyer_id_int = None
        is_cliente_especial = buyer_id_int in SPECIAL_BUYER_IDS_SET if buyer_id_int is not None else False

        for linha_atual, (_, row) in enumerate(dados_df.iterrows(), start=2):
            sheet.cell(row=linha_atual, column=1, value="C")

            # Part Number até 32 chars
            sheet.cell(row=linha_atual, column=2, value=str(row["Part Number"])[:32])

            sheet.cell(row=linha_atual, column=3, value="H")
            sheet.cell(row=linha_atual, column=4, value=0)
            sheet.cell(row=linha_atual, column=5, value="D")
            sheet.cell(row=linha_atual, column=6, value=row["Cond"])
            sheet.cell(row=linha_atual, column=7, value=row["Part Description"])

            # Qty como int seguro
            qty = row["Qty Avl"]
            try:
                qty_int = int(float(qty))
            except Exception:
                qty_int = 0
            sheet.cell(row=linha_atual, column=8, value=qty_int)

            # Coluna I (9): 0 para especiais, 1 para demais
            sheet.cell(row=linha_atual, column=9, value=(0 if is_cliente_especial else 1))

            sheet.cell(row=linha_atual, column=10, value=row["UOM"])
            sheet.cell(row=linha_atual, column=13, value=DEFAULT_VALUES["lead_time"])

            # Preço em texto com 3 casas truncadas
            valor = float(row["Preço Corrigido"])
            if valor.is_integer():
                preco_texto = str(int(valor))
            else:
                preco_texto = f"{int(valor * 1000) / 1000:.3f}"
            sheet.cell(row=linha_atual, column=14, value=preco_texto)

            sheet.cell(row=linha_atual, column=15, value=DEFAULT_VALUES["currency"])
            sheet.cell(row=linha_atual, column=16, value=DEFAULT_VALUES["default_effective_date"])
            sheet.cell(row=linha_atual, column=17, value=DEFAULT_VALUES["contact_name"])
            sheet.cell(row=linha_atual, column=18, value=DEFAULT_VALUES["contact_phone"])
            sheet.cell(row=linha_atual, column=19, value=DEFAULT_VALUES["contact_email"])
            sheet.cell(row=linha_atual, column=21, value=DEFAULT_VALUES["default_exp_date"])
            sheet.cell(row=linha_atual, column=22, value=DEFAULT_VALUES["default_certificate"])
            sheet.cell(row=linha_atual, column=23, value=row["Conversão Aeroxchange"])

        # Remove todas as barras "/"
        for r in sheet.iter_rows(min_row=2, max_row=sheet.max_row):
            for cell in r:
                if isinstance(cell.value, str):
                    cell.value = cell.value.replace("/", "")

        workbook.save(output_file)
        logging.info(f"Modelo salvo com sucesso em: {output_file}")

    except Exception as e:
        logging.error(f"Erro ao preencher modelo: {str(e)}", exc_info=True)
        raise


def gerar_todos_catalogos(input_file: str, uom_file: str):
    """Gera catálogos para todos os buyer IDs + CATÁLOGO GERAL, cada um compactado em um ZIP"""
    try:
        logging.info("Processando dados base...")
        dados_df = processar_stockrecords(input_file, uom_file)

        if dados_df is None or dados_df.empty:
            logging.error("Nenhum dado válido para processar.")
            return

        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_dir = BASE_DIR / f"catalogos_gerados_{timestamp}"
        output_dir.mkdir(parents=True, exist_ok=True)

        arquivos_zipados = []

        buyers_list = make_buyer_list()
        total_buyers = len(buyers_list)

        for idx, (nome_empresa, buyer_id) in enumerate(buyers_list, start=1):
            try:
                nome_arquivo = f"ABT_Catalog_{DEFAULT_VALUES['vendor_code']}_{timestamp}_{idx}.xlsx"
                caminho_xlsx = output_dir / nome_arquivo

                logging.info(
                    f"Gerando catálogo {idx}/{total_buyers} para {nome_empresa} (ID: {buyer_id or 'VAZIO'})..."
                )
                preencher_modelo(dados_df, buyer_id, str(caminho_xlsx))

                caminho_zip = output_dir / nome_arquivo.replace(".xlsx", ".zip")
                with zipfile.ZipFile(caminho_zip, "w", zipfile.ZIP_DEFLATED) as zipf:
                    zipf.write(caminho_xlsx, arcname=caminho_xlsx.name)

                arquivos_zipados.append(str(caminho_zip))
                logging.info(f"ZIP criado: {caminho_zip}")

            except Exception as e:
                logging.error(f"Erro ao gerar catálogo para {nome_empresa}: {str(e)}")
                continue

        print("\n=== PROCESSO CONCLUÍDO ===")
        print(f"Diretório de saída: {output_dir}")
        print(f"Total de ZIPs criados: {len(arquivos_zipados)}")
        print("Catálogo GERAL gerado como último da lista com ID VAZIO")

    except Exception as e:
        logging.error(f"Erro ao gerar todos os catálogos: {str(e)}", exc_info=True)
        raise


def print_help():
    print(
        f"""
Uso: python catalog_generator.py <stockrecords.xlsx> [comando/buyer_id]

Arquivos esperados na mesma pasta:
  - UOM.xlsx

Comandos:
  - 'all' ou 'gerar all': Gera catálogos para TODOS os buyer IDs + GERAL
  - buyer_id numérico: Gera catálogo para um buyer ID específico
  - nome_empresa: Gera catálogo para uma empresa específica (ex: cliente_4 ou "cliente 4")
  - 'geral': Gera catálogo GERAL com ID vazio

Exemplos:
  python catalog_generator.py stockrecords.xlsx all
  python catalog_generator.py stockrecords.xlsx 30777
  python catalog_generator.py stockrecords.xlsx cliente_4
  python catalog_generator.py stockrecords.xlsx "cliente 4"
  python catalog_generator.py stockrecords.xlsx geral

Dicas:
  - Você pode criar buyers.json (opcional) para carregar os buyer IDs fora do código.
  - Você pode usar .env para CONTACT_NAME/PHONE/EMAIL, VENDOR_CODE, SPECIAL_BUYER_IDS etc.
"""
    )


# ---------- EXECUÇÃO ----------
if __name__ == "__main__":
    try:
        # 1) .env (opcional)
        load_config_from_env()

        # 2) buyers.json (opcional)
        load_buyers_from_json_if_exists()

        if len(sys.argv) < 2:
            print_help()
            sys.exit(1)

        nome_arquivo_stockrecords = sys.argv[1]
        nome_arquivo_uom = str((BASE_DIR / "UOM.xlsx").resolve())

        validate_input_file(nome_arquivo_stockrecords)
        validate_input_file(nome_arquivo_uom)

        comando = sys.argv[2] if len(sys.argv) > 2 else None

        if comando and comando.lower() in ["all", "gerar all"]:
            logging.info("Iniciando geração de todos os catálogos...")
            gerar_todos_catalogos(nome_arquivo_stockrecords, nome_arquivo_uom)

        elif comando and comando.lower() == "geral":
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            nome_arquivo_relatorio_preenchido = (
                BASE_DIR / f"ABT_Catalog_{DEFAULT_VALUES['vendor_code']}_{timestamp}_GERAL.xlsx"
            )

            logging.info("Iniciando processamento do CATÁLOGO GERAL (ID vazio)...")
            dados_df = processar_stockrecords(nome_arquivo_stockrecords, nome_arquivo_uom)

            if dados_df is not None and not dados_df.empty:
                logging.info("Preenchendo modelo GERAL...")
                preencher_modelo(dados_df, "", str(nome_arquivo_relatorio_preenchido))
                logging.info("Catálogo GERAL concluído com sucesso!")
            else:
                logging.warning("Nenhum dado válido para processar.")
                sys.exit(1)

        elif comando:
            cmd_norm = normalize_company_name(comando)

            if cmd_norm.isdigit():
                buyer_id = int(cmd_norm)
            else:
                # garante que as chaves no dict estão normalizadas
                buyer_map_norm = {normalize_company_name(k): v for k, v in BUYER_IDS.items()}
                buyer_id = buyer_map_norm.get(cmd_norm)
                if not buyer_id:
                    raise ValueError(f"Buyer ID não encontrado para: {comando}")

            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            nome_arquivo_relatorio_preenchido = (
                BASE_DIR / f"ABT_Catalog_{DEFAULT_VALUES['vendor_code']}_{timestamp}_{buyer_id}.xlsx"
            )

            logging.info("Iniciando processamento dos arquivos...")
            dados_df = processar_stockrecords(nome_arquivo_stockrecords, nome_arquivo_uom)

            if dados_df is not None and not dados_df.empty:
                logging.info(f"Preenchendo modelo para buyer ID: {buyer_id}")
                preencher_modelo(dados_df, buyer_id, str(nome_arquivo_relatorio_preenchido))
                logging.info("Processo concluído com sucesso!")
            else:
                logging.warning("Nenhum dado válido para processar.")
                sys.exit(1)

        else:
            print_help()
            sys.exit(1)

    except Exception as e:
        logging.error(f"Erro durante a execução: {str(e)}", exc_info=True)
        sys.exit(1)

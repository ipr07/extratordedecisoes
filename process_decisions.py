# -*- coding: utf-8 -*-
"""
process_decisions.py
Extrai dados de decisões (PDF) e gera planilhas (Excel/TSV) e logs.
- Magistrado por vara (com detecção de "em substituição")
- Extração robusta de Polos (Autor × Réu)
- Suporte a TSV "colável no Sheets" e impressão TSV no terminal
- Modo debug para salvar textos OCR/extraídos
- NOVO: Data por arquivo (lida do nome do PDF no formato DD.MM.AA)
"""

import re
import io
import sys
import argparse
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import pandas as pd
import fitz  # PyMuPDF
from PIL import Image
import pytesseract

# ====== CONFIGURAÇÕES ======
# Ajuste se o Tesseract estiver em outro caminho:
pytesseract.pytesseract.tesseract_cmd = r"C:\Program Files\Tesseract-OCR\tesseract.exe"

DEFAULT_TERM = "AgInt no AREsp n. 1.968.508/PE"

# Onde salvar o log de “em substituição”
LOG_DIR = Path("logs")
SUBS_LOG = LOG_DIR / "substituicoes.txt"

# ====== MAPA: Magistrados por Vara ======
MAGISTRADO_POR_VARA = {
    "1ª Vara Cível da Comarca de Mossoró": "Edino Jales de Almeida Júnior",
    "2ª Vara Cível da Comarca de Mossoró": "Carla Virgínia Portela da Silva Araújo",
    "3ª Vara Cível de Mossoró": "Flávio César Barbalho de Mello",
    "4ª Vara Cível de Mossoró": "Manoel Padre Neto",
    "5ª Vara Cível de Mossoró": "Uefla Fernanda Duarte Fernandes",
}

# ====== PADRÕES (regex) ======
RE_NUM_PROCESSO = re.compile(r"\b\d{7}-\d{2}\.\d{4}\.\d\.\d{2}\.\d{4}\b")
RE_DATA_TEXTO   = re.compile(r"(?<!\d)(0?[1-9]|[12]\d|3[01])/(0?[1-9]|1[0-2])/(20\d{2})(?!\d)")
RE_SUBSTITUICAO = re.compile(r"\bem\s+substituiç[aã]o\b", re.IGNORECASE)

# Data a partir do nome do arquivo: “DD.MM.AA …”
RE_DATA_FILENAME = re.compile(r"(?<!\d)(\d{2})\.(\d{2})\.(\d{2,4})\b")

# Ação
RE_ACAO = re.compile(
    r"(obrigação de fazer.*?|revisional.*?|despejo.*?|declara[çc][aã]o.*?d[ée]bito.*?|indeniza[cç][aã]o.*?|repeti[cç][aã]o.*?|nulidade.*?|procedimento comum c[ií]vel)",
    re.IGNORECASE | re.DOTALL
)

# Polos
RE_LINHA_PARTES_X = re.compile(r"^\s*(.+?)\s+[x×]\s+(.+?)\s*$", re.IGNORECASE)
RE_EM_FACE_DE     = re.compile(r"\bem\s+face\s+de\s+(.+)", re.IGNORECASE)
RE_AUTOR_REU      = re.compile(r"^\s*(autor[ea]?|parte autora)\s*[:\-–]\s*(.+)$", re.IGNORECASE | re.MULTILINE)
RE_REU_LINHA      = re.compile(r"^\s*(r[eé]u[a]?|parte r[eé]|\br[eé]u)\s*[:\-–]?\s*(.+)$", re.IGNORECASE | re.MULTILINE)

# Classificação das justificativas
RE_M2 = re.compile(
    r"dezenas de a[cç][oõ]es.*?audi[êe]ncia.*?cejusc.*?81 processos.*?22/01/2025.*?GPSJus\\SGE\\TJRN",
    re.IGNORECASE | re.DOTALL
)
RE_M3 = re.compile(
    r"dura[cç][aã]o razo[aá]vel do processo.*?art\.\s*5[ºo].*?LXXVIII.*?art\.\s*4[ºo].*?C[óo]digo de Processo Civil.*?GPSJUS.*?dispenso a realiza[cç][aã]o do ato.*?(AgInt no AREsp n\.?\s*1\.968\.508/PE).*?(AgInt no AREsp n\.?\s*2\.034\.229/GO)",
    re.IGNORECASE | re.DOTALL
)

# Pedido de não designação + réu citado?
RE_PEDIDO_NAO_DESIGNACAO = re.compile(
    r"(autor[a]?|parte autora).{0,60}requer.{0,40}(n[aã]o\s+designa[cç][aã]o|dispensa)\s+da\s+aud[ií]encia",
    re.IGNORECASE | re.DOTALL
)
RE_REU_CITADO = re.compile(r"\br[eé]u[a]?\b.{0,30}\b(citado|cita[cç][aã]o)\b", re.IGNORECASE)

# ====== DATA PELO ARQUIVO ======
def date_from_filename(path: Path) -> Optional[str]:
    """
    Extrai data no padrão DD.MM.AA(AA) do nome do arquivo e devolve no formato DD/MM/AAAA.
    Ex.: '09.06.25 1.pdf' -> '09/06/2025'
    """
    m = RE_DATA_FILENAME.search(path.stem)
    if not m:
        return None
    dd, mm, yy = m.group(1), m.group(2), m.group(3)
    # ano 2 dígitos -> 2000+yy
    if len(yy) == 2:
        year = 2000 + int(yy)
    else:
        year = int(yy)
    return f"{dd}/{mm}/{year:04d}"

# ====== FUNÇÕES DE NORMALIZAÇÃO / EXTRAÇÃO ======
def normalizar_vara(texto_linha: str) -> Optional[str]:
    """Normaliza formas como '1º/1ª Vara Cível ... Mossoró' para '1ª Vara Cível da Comarca de Mossoró'."""
    t = re.sub(r"\s+", " ", texto_linha.strip())
    padroes = [
        r"(?:ju[ií]zo de direito da\s*)?(\d+)[ºª]?\s*vara\s*c[ií]vel(?:\s*da\s*comarca\s*de\s*mossor[oó])?",
        r"(\d+)[ºª]?\s*vara\s*c[ií]vel\s*da\s*comarca\s*de\s*mossor[oó]",
        r"(\d+)[ºª]?\s*vara\s*c[ií]vel\b",
    ]
    for p in padroes:
        m = re.search(p, t, flags=re.IGNORECASE)
        if m:
            try:
                n = int(m.group(1))
            except Exception:
                continue
            return f"{n}ª Vara Cível da Comarca de Mossoró"
    return None

def extrair_vara(texto: str) -> Optional[str]:
    for ln in texto.splitlines():
        out = normalizar_vara(ln)
        if out:
            return out
    m = re.search(r"\b(\d+)[ºª]?\s*vara\s*c[ií]vel.*?(mossor[oó])?", texto, re.IGNORECASE | re.DOTALL)
    if m:
        n = int(m.group(1))
        return f"{n}ª Vara Cível da Comarca de Mossoró"
    return None

def extrair_magistrado(texto: str, vara_norm: Optional[str]) -> Tuple[str, bool]:
    """Retorna (magistrado, em_substituicao: bool)."""
    em_substituicao = bool(RE_SUBSTITUICAO.search(texto))
    if vara_norm and vara_norm in MAGISTRADO_POR_VARA:
        nome = MAGISTRADO_POR_VARA[vara_norm]
        return (f"{nome} ⚠️ Em substituição", True) if em_substituicao else (nome, False)

    # fallback textual
    m = re.search(r"Ju[ií]z[a]?\s*(?:de Direito)?\s*[:\-–]\s*(.+)", texto, re.IGNORECASE)
    if m:
        val = m.group(1).split("\n")[0].strip()
        if 3 <= len(val) <= 120:
            return (f"{val} ⚠️ Em substituição", True) if em_substituicao else (val, False)

    return ("Não informado", em_substituicao)

def _limpar_nome_parte(s: str) -> str:
    s = s.strip()
    s = re.split(
        r"\b(observa-se|a concess[aã]o|a invers[aã]o|contratou|teria|embora|liminarmente|alega que|que )\b",
        s, maxsplit=1, flags=re.IGNORECASE
    )[0]
    s = re.sub(r"\s*[-—–]\s*[A-Z]{2}\d{4,}[A-Z0-9/]*", "", s)  # remove OAB/UF como "- RN012345"
    s = re.sub(r"\s*\([^)]+\)", "", s)                         # remove "(Agência ...)", "(4º Réu)" etc.
    s = re.sub(r"\s+", " ", s)
    return s.strip(" -–—.,;:")

def extrair_polos(texto: str) -> Optional[str]:
    linhas = [ln.strip() for ln in texto.splitlines() if ln.strip()]

    # 1) “Autor × Réu” em linha única
    for ln in linhas[:100]:
        m = RE_LINHA_PARTES_X.match(ln)
        if m:
            a, b = _limpar_nome_parte(m.group(1)), _limpar_nome_parte(m.group(2))
            if a and b:
                return f"{a} × {b}"

    # 2) “Autor: … / Réu: …”
    autor = RE_AUTOR_REU.search(texto)
    reu   = RE_REU_LINHA.search(texto)
    if autor and reu:
        a = _limpar_nome_parte(autor.group(2).split("\n")[0])
        b = _limpar_nome_parte(reu.group(2).split("\n")[0])
        if a and b:
            return f"{a} × {b}"

    # 3) “em face de …”
    m = RE_EM_FACE_DE.search(texto)
    if m:
        b = _limpar_nome_parte(m.group(1).split("\n")[0])
        cab = "\n".join(linhas[:25])
        a = re.split(r"\bem face de\b", cab, flags=re.IGNORECASE)[0]
        a = _limpar_nome_parte(a.split("\n")[-1])
        if a and b:
            return f"{a} × {b}"

    return None

def extrair_acao(texto: str) -> str:
    m = RE_ACAO.search(texto)
    if not m:
        return "PROCEDIMENTO COMUM CÍVEL"
    acao = m.group(0).strip()
    return re.sub(r"\s+", " ", acao)[:180]

def extrair_dispensa(texto: str) -> str:
    pediu = bool(RE_PEDIDO_NAO_DESIGNACAO.search(texto))
    reu_citado = bool(RE_REU_CITADO.search(texto))
    if pediu and not reu_citado:
        return "Sim, e o réu ainda não tinha sido citado."
    if pediu:
        return "Sim"
    return "Não informado"

def classificar_justificativa(texto: str) -> str:
    if RE_M2.search(texto):
        return "M2"
    if RE_M3.search(texto):
        return "M3"
    return "M1"

# ====== OCR / LEITURA PDF ======
def ler_pdf_texto(caminho_pdf: Path) -> str:
    """
    Tenta extrair texto nativo com PyMuPDF; se vier vazio/curto, faz OCR (Tesseract).
    """
    texto_total: List[str] = []
    with fitz.open(caminho_pdf) as doc:
        for page in doc:
            txt = page.get_text("text") or ""
            if len(txt.strip()) >= 25:
                texto_total.append(txt)
                continue

            # OCR (renderiza imagem 300dpi e reconhece)
            pix = page.get_pixmap(dpi=300)
            img = Image.open(io.BytesIO(pix.tobytes("png")))
            try:
                ocr_txt = pytesseract.image_to_string(img, lang="por")
            except Exception:
                ocr_txt = pytesseract.image_to_string(img)
            texto_total.append(ocr_txt or "")
    return "\n".join(texto_total)

# ====== EXTRAÇÃO POR DOCUMENTO ======
def extrair_primeiro(rex: re.Pattern, texto: str) -> Optional[str]:
    m = rex.search(texto)
    return m.group(0).strip() if m else None

def extrair_campos_de_texto(
    texto: str,
    termo: str,
    data_do_arquivo: Optional[str],
    data_fallback_global: Optional[str],
) -> Tuple[Dict[str, str], bool]:
    """
    Precedência da data:
    1) data_do_arquivo (vinda do nome do PDF)
    2) data encontrada no texto
    3) data_fallback_global (--date)
    """
    nproc = extrair_primeiro(RE_NUM_PROCESSO, texto) or ""
    data_texto = extrair_primeiro(RE_DATA_TEXTO, texto)
    data = data_do_arquivo or data_texto or (data_fallback_global or "")

    vara  = extrair_vara(texto) or "Não informado"
    mag, flag_subs = extrair_magistrado(texto, vara)
    acao  = extrair_acao(texto)
    polos = extrair_polos(texto) or "Não informado"
    dispensa = extrair_dispensa(texto)
    justificativa = classificar_justificativa(texto)

    registro = {
        "Nº do processo": nproc,
        "Data da decisão": data,
        "Termo usado no buscador": termo,
        "Magistrado(a)": mag,
        "Órgão julgador": vara,
        "Ação": acao,
        "Polos": polos,
        "O autor requereu a dispensa?": dispensa,
        "Justificativa": justificativa,
    }
    return registro, flag_subs

# ====== PIPELINE (pasta) ======
def processar_pasta(
    pasta_pdf: Path,
    data_padrao_global: Optional[str],
    termo: str = DEFAULT_TERM,
    debug: bool = False
) -> List[Dict[str, str]]:
    linhas: List[Dict[str, str]] = []

    LOG_DIR.mkdir(parents=True, exist_ok=True)
    if not SUBS_LOG.exists():
        SUBS_LOG.write_text("# Casos detectados de 'em substituição'\n", encoding="utf-8")

    debug_dir = Path("debug_textos")
    if debug:
        debug_dir.mkdir(parents=True, exist_ok=True)

    for pdf in sorted(pasta_pdf.glob("*.pdf")):
        print(f"[LENDO] {pdf.name}", flush=True)
        try:
            # 1) extrai data do nome do arquivo
            data_arquivo = date_from_filename(pdf)

            # 2) extrai texto (nativo/OCR)
            texto = ler_pdf_texto(pdf)

            # 3) extrai campos (usando data_arquivo como prioridade)
            registro, flag_subs = extrair_campos_de_texto(
                texto=texto,
                termo=termo,
                data_do_arquivo=data_arquivo,
                data_fallback_global=data_padrao_global,
            )

            # anexa o texto bruto ao registro para debug opcional
            registro["__texto_bruto"] = texto
            linhas.append(registro)

            # Loga casos de substituição
            if flag_subs:
                linha_log = (
                    f"- Arquivo: {pdf.name} | Processo: {registro.get('Nº do processo') or '—'} | "
                    f"Vara: {registro.get('Órgão julgador')} | Magistrado: {registro.get('Magistrado(a)')}\n"
                )
                with SUBS_LOG.open("a", encoding="utf-8") as f:
                    f.write(linha_log)

            # Salva texto bruto para depuração (um .txt por PDF/processo)
            if debug:
                proc_id = registro.get("Nº do processo") or pdf.stem
                safe_name = re.sub(r"[^\w\-.]", "_", proc_id)
                (debug_dir / f"{safe_name}.txt").write_text(texto, encoding="utf-8")

            print(
                f"[OK] {pdf.name} | Data: {registro.get('Data da decisão')} | CNJ: {registro.get('Nº do processo') or '—'}",
                flush=True
            )

        except Exception as e:
            print(f"[ERRO] {pdf.name}: {e}", flush=True)
            linhas.append({
                "Nº do processo": f"ERRO ao ler {pdf.name}",
                "Data da decisão": date_from_filename(pdf) or (data_padrao_global or ""),
                "Termo usado no buscador": termo,
                "Magistrado(a)": "—",
                "Órgão julgador": "—",
                "Ação": f"Falha: {e}",
                "Polos": "—",
                "O autor requereu a dispensa?": "—",
                "Justificativa": "—",
                "__texto_bruto": "",
            })
    return linhas

# ====== EXPORTAÇÕES ======
COLUNAS_SAIDA = [
    "Nº do processo",
    "Data da decisão",
    "Termo usado no buscador",
    "Magistrado(a)",
    "Órgão julgador",
    "Ação",
    "Polos",
    "O autor requereu a dispensa?",
    "Justificativa",
]

def salvar_excel(df: pd.DataFrame, caminho: Path):
    caminho.parent.mkdir(parents=True, exist_ok=True)
    df.to_excel(caminho, index=False)

def salvar_tsv(df: pd.DataFrame, caminho: Path):
    caminho.parent.mkdir(parents=True, exist_ok=True)
    df.to_csv(caminho, sep="\t", index=False, encoding="utf-8")

def imprimir_tsv_stdout(df: pd.DataFrame):
    # imprime no stdout em formato TSV (bom para colar direto no Sheets)
    out = df.to_csv(sep="\t", index=False, encoding="utf-8")
    sys.stdout.write(out if isinstance(out, str) else out.decode("utf-8"))

# ====== CLI ======
def main():
    parser = argparse.ArgumentParser(
        description="Extrai dados de decisões de PDFs e gera Excel/TSV (com log de substituição, data por arquivo e debug opcional)."
    )
    parser.add_argument("--input", required=True, help="Pasta com PDFs.")
    parser.add_argument("--date", default=None, help="Data padrão das decisões (fallback, ex.: 16/10/2025).")
    parser.add_argument("--term", default=DEFAULT_TERM, help="Termo usado no buscador.")
    parser.add_argument("--out-xlsx", default=None, help="Arquivo Excel de saída (ex.: resultado.xlsx).")
    parser.add_argument("--out-tsv", default=None, help="Arquivo TSV de saída (ex.: resultado.tsv).")
    parser.add_argument("--stdout-tsv", action="store_true",
                        help="Imprime o TSV no terminal (copiar e colar no Google Sheets).")
    parser.add_argument("--debug", action="store_true",
                        help="Salva textos extraídos/OCR em debug_textos/*.txt")

    args = parser.parse_args()
    pasta = Path(args.input)
    if not pasta.exists():
        raise SystemExit(f"Pasta não encontrada: {pasta}")

    linhas = processar_pasta(pasta, args.date, args.term, debug=args.debug)

    # monta DataFrame e remove coluna interna de debug
    df = pd.DataFrame(linhas)
    if "__texto_bruto" in df.columns:
        df = df.drop(columns=["__texto_bruto"])
        # garante ordem de colunas
    df = df.reindex(columns=COLUNAS_SAIDA)

    # 🔹 ORDENAR: data mais recente → mais antiga
    df["__dt"] = pd.to_datetime(df["Data da decisão"], dayfirst=True, errors="coerce")
    df["__ord"] = df["__dt"].fillna(pd.Timestamp("1900-01-01"))  # datas inválidas no final
    df = df.sort_values(["__ord", "Nº do processo"], ascending=[False, True], kind="stable") \
       .drop(columns=["__dt", "__ord"]) \
       .reset_index(drop=True)


    # gravações
    if args.out_xlsx:
        salvar_excel(df, Path(args.out_xlsx))
        print(f"[OK] Excel salvo em: {Path(args.out_xlsx).resolve()}")

    if args.out_tsv:
        salvar_tsv(df, Path(args.out_tsv))
        print(f"[OK] TSV salvo em: {Path(args.out_tsv).resolve()}")

    if args.stdout_tsv:
        imprimir_tsv_stdout(df)

    print(f"[OK] Registros: {len(df)}")
    print(f"[LOG] Substituições (se houver): {SUBS_LOG.resolve()}")
    if args.debug:
        print(f"[DEBUG] Textos em: {Path('debug_textos').resolve()}")

if __name__ == "__main__":
    main()
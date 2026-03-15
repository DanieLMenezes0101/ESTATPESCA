from __future__ import annotations

import json
import shutil
import sqlite3
import tempfile
import unittest
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, List, Tuple
from urllib.parse import parse_qs, urlparse

import pandas as pd

APP_NAME = "ESTATPESCA by HORA, D. M."
DEFAULT_DB_PATH = "estatpesca_hora.db"
ERROR_REPORT_PATH = "relatorio_erros_importacao.xlsx"

# -----------------------------------------------------------------------------
# Importação opcional do FastAPI.
# Alguns ambientes Python podem não ter o módulo ssl disponível, o que quebra a
# importação de anyio/fastapi logo no import do arquivo. Para evitar isso, o
# backend passa a funcionar em dois modos:
# 1) FastAPI, quando disponível.
# 2) Servidor HTTP padrão da biblioteca padrão, quando FastAPI não puder ser
#    importado.
# -----------------------------------------------------------------------------
FASTAPI_AVAILABLE = True
FASTAPI_IMPORT_ERROR = ""

try:
    from fastapi import FastAPI, File, HTTPException, UploadFile

    app = FastAPI()


    @app.get("/")
    def raiz():
        return {"mensagem": "Sistema online"}
    from fastapi.middleware.cors import CORSMiddleware
    from fastapi.responses import FileResponse
except Exception as exc:  # pragma: no cover - depende do ambiente
    FASTAPI_AVAILABLE = False
    FASTAPI_IMPORT_ERROR = str(exc)
    FastAPI = None  # type: ignore[assignment]
    File = None  # type: ignore[assignment]
    UploadFile = None  # type: ignore[assignment]
    CORSMiddleware = None  # type: ignore[assignment]
    FileResponse = None  # type: ignore[assignment]


@dataclass(frozen=True)
class TableSpec:
    excel_file: str
    table_name: str
    required_columns: List[str]
    column_types: Dict[str, str]


TABLE_SPECS: List[TableSpec] = [
    TableSpec(
        "NOMEORG.xlsx",
        "nomeorg",
        ["ESTCOD", "ESTNOM", "ESTSIG", "NOMORG", "UNIDAD", "ANOTRA", "ACESSO"],
        {
            "ESTCOD": "texto",
            "ESTNOM": "texto",
            "ESTSIG": "texto",
            "NOMORG": "texto",
            "UNIDAD": "texto",
            "ANOTRA": "ano",
            "ACESSO": "texto",
        },
    ),
    TableSpec("CADMUNI.xlsx", "cadmuni", ["CODMUN", "NOMMUN", "AREMUN"], {"CODMUN": "texto", "NOMMUN": "texto", "AREMUN": "texto"}),
    TableSpec("CADLOCA.xlsx", "cadloca", ["CODLOC", "NOMLOC", "NOMMUN", "ARELOC", "ESTIMA"], {"CODLOC": "texto", "NOMLOC": "texto", "NOMMUN": "texto", "ARELOC": "texto", "ESTIMA": "texto"}),
    TableSpec("CADBARC.xlsx", "cadbarc", ["CODBAR", "NOMBAR", "BARCOD", "SIGBAR"], {"CODBAR": "texto", "NOMBAR": "texto", "BARCOD": "texto", "SIGBAR": "texto"}),
    TableSpec("CADPESQ.xlsx", "cadpesq", ["CODPES", "NOMPES"], {"CODPES": "texto", "NOMPES": "texto"}),
    TableSpec("CADESPE.xlsx", "cadespe", ["CODESP", "NOMESP"], {"CODESP": "texto", "NOMESP": "texto"}),
    TableSpec("CADCIEN.xlsx", "cadcien", ["CODESP", "NOMCIE"], {"CODESP": "texto", "NOMCIE": "texto"}),
    TableSpec("CADEMBA.xlsx", "cademba", ["NOMEMB", "PROPRI", "NOMMUN", "NOMLOC"], {"NOMEMB": "texto", "PROPRI": "texto", "NOMMUN": "texto", "NOMLOC": "texto"}),
    TableSpec("DESCONT.xlsx", "descont", ["ANO", "MES"], {"ANO": "ano", "MES": "mes"}),
    TableSpec("ESFDIAR.xlsx", "esfdiar", ["ANO", "MES"], {"ANO": "ano", "MES": "mes"}),
    TableSpec("ARTEMES.xlsx", "artemes", ["ANO", "MES"], {"ANO": "ano", "MES": "mes"}),
    TableSpec("ESTMUNI.xlsx", "estmuni", ["ANO", "MES"], {"ANO": "ano", "MES": "mes"}),
    TableSpec("PREPESC.xlsx", "prepesc", ["ANO", "MES"], {"ANO": "ano", "MES": "mes"}),
    TableSpec("CADAREA.xlsx", "cadarea", ["CODARE", "NOMARE"], {"CODARE": "texto", "NOMARE": "texto"}),
    TableSpec("CADARTE.xlsx", "cadarte", ["CODART", "NOMART"], {"CODART": "texto", "NOMART": "texto"}),
    TableSpec("CADBACI.xlsx", "cadbaci", ["CODBAC", "NOMBAC"], {"CODBAC": "texto", "NOMBAC": "texto"}),
    TableSpec("CADCATE.xlsx", "cadcate", ["CODCAT", "NOMCAT"], {"CODCAT": "texto", "NOMCAT": "texto"}),
    TableSpec("CADMATE.xlsx", "cadmate", ["CODMAT", "NOMMAT"], {"CODMAT": "texto", "NOMMAT": "texto"}),
    TableSpec("CADMUNI_AUX.xlsx", "cadmuni_aux", ["CODMUN", "NOMMUN"], {"CODMUN": "texto", "NOMMUN": "texto"}),
    TableSpec("CADPORT.xlsx", "cadport", ["CODPOR", "NOMPOR"], {"CODPOR": "texto", "NOMPOR": "texto"}),
    TableSpec("CADPROP.xlsx", "cadprop", ["CODPRO", "NOMPRO"], {"CODPRO": "texto", "NOMPRO": "texto"}),
]

FILENAME_ALIASES: Dict[str, List[str]] = {
    "NOMEORG.xlsx": ["organizacao.xlsx"],
    "CADMUNI.xlsx": ["municipios.xlsx"],
    "CADLOCA.xlsx": ["localidades.xlsx"],
    "CADBARC.xlsx": ["tipos_barco.xlsx"],
    "CADPESQ.xlsx": ["pescarias.xlsx"],
    "CADESPE.xlsx": ["especies.xlsx"],
    "CADCIEN.xlsx": ["nomes_cientificos.xlsx"],
    "CADEMBA.xlsx": ["embarcacoes.xlsx"],
    "DESCONT.xlsx": ["desembarques.xlsx"],
    "ESFDIAR.xlsx": ["esforco_diario.xlsx"],
    "ARTEMES.xlsx": ["barcos_ativos_mes.xlsx"],
    "ESTMUNI.xlsx": ["estimativa_municipio.xlsx"],
    "PREPESC.xlsx": ["precos_pescado.xlsx"],
}


class ImportErrorReport(Exception):
    pass


class EstatpescaExcelImporter:
    def __init__(self, db_path: str = DEFAULT_DB_PATH) -> None:
        self.db_path = db_path
        self.conn = sqlite3.connect(db_path)
        self.conn.execute("PRAGMA foreign_keys = OFF")
        self.errors: List[Dict[str, str]] = []

    def close(self) -> None:
        self.conn.close()

    def run(self, import_dir: str) -> Dict[str, object]:
        base = Path(import_dir)
        if not base.exists() or not base.is_dir():
            raise FileNotFoundError(f"Pasta de importação não encontrada: {base}")

        self.errors = []
        self._create_meta_tables()
        imported, missing = self._import_all(base)
        self._save_import_log(imported, missing)

        report_path = ""
        if self.errors:
            report_path = self._export_error_report()

        return {
            "app_name": APP_NAME,
            "backend_mode": "fastapi" if FASTAPI_AVAILABLE else "stdlib_http",
            "fastapi_available": FASTAPI_AVAILABLE,
            "fastapi_import_error": FASTAPI_IMPORT_ERROR,
            "db_path": str(Path(self.db_path).resolve()),
            "import_dir": str(base.resolve()),
            "imported": [{"table_name": table_name, "row_count": row_count} for table_name, row_count in imported],
            "missing": missing,
            "errors": self.errors,
            "error_report_path": str(Path(report_path).resolve()) if report_path else "",
        }

    def _create_meta_tables(self) -> None:
        self.conn.execute(
            """
            CREATE TABLE IF NOT EXISTS import_log (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                excel_file TEXT NOT NULL,
                table_name TEXT NOT NULL,
                row_count INTEGER NOT NULL,
                imported_at TEXT DEFAULT CURRENT_TIMESTAMP
            )
            """
        )
        self.conn.commit()

    def _import_all(self, base: Path) -> Tuple[List[Tuple[str, int]], List[str]]:
        imported: List[Tuple[str, int]] = []
        missing: List[str] = []

        for spec in TABLE_SPECS:
            file_path = self._resolve_file(base, spec.excel_file)
            if file_path is None:
                missing.append(spec.excel_file)
                continue

            try:
                df = self._read_excel(file_path)
                df = self._normalize_columns(df)
                self._validate_columns(df, spec)
                self._validate_types(df, spec)
                self._write_table(spec.table_name, df)
                imported.append((spec.table_name, len(df.index)))
            except Exception as exc:
                self.errors.append({
                    "arquivo": file_path.name,
                    "tabela": spec.table_name,
                    "erro": str(exc),
                })

        return imported, missing

    def _resolve_file(self, base: Path, expected_name: str) -> Path | None:
        candidates = [expected_name]
        candidates.extend(FILENAME_ALIASES.get(expected_name, []))

        indexed_files = {item.name.lower(): item for item in base.iterdir() if item.is_file()}
        for name in candidates:
            direct_path = base / name
            if direct_path.exists():
                return direct_path
            matched = indexed_files.get(name.lower())
            if matched is not None:
                return matched
        return None

    def _read_excel(self, file_path: Path) -> pd.DataFrame:
        try:
            df = pd.read_excel(file_path)
        except Exception as exc:
            raise ImportErrorReport(f"Falha ao ler {file_path.name}: {exc}") from exc
        if df.empty:
            return pd.DataFrame(columns=[str(c).strip() for c in df.columns])
        return df

    def _normalize_columns(self, df: pd.DataFrame) -> pd.DataFrame:
        df = df.copy()
        df.columns = [self._normalize_name(col) for col in df.columns]
        return df

    def _validate_columns(self, df: pd.DataFrame, spec: TableSpec) -> None:
        expected = [self._normalize_name(col) for col in spec.required_columns]
        received = list(df.columns)
        if not expected:
            return
        missing_cols = [col for col in expected if col not in received]
        extra_cols = [col for col in received if col not in expected]
        if missing_cols or extra_cols:
            msg_parts = [f"Validação estrutural falhou em {spec.excel_file}."]
            if missing_cols:
                msg_parts.append("Colunas ausentes: " + ", ".join(missing_cols))
            if extra_cols:
                msg_parts.append("Colunas extras: " + ", ".join(extra_cols))
            msg_parts.append("Esperado: " + ", ".join(expected))
            msg_parts.append("Recebido: " + ", ".join(received))
            raise ImportErrorReport(" | ".join(msg_parts))

    def _validate_types(self, df: pd.DataFrame, spec: TableSpec) -> None:
        errors: List[str] = []
        for raw_col, expected_type in spec.column_types.items():
            col = self._normalize_name(raw_col)
            if col not in df.columns:
                continue
            invalid_rows: List[int] = []
            for idx, value in df[col].items():
                if self._is_empty(value):
                    continue
                if not self._value_matches_type(value, expected_type):
                    invalid_rows.append(int(idx) + 2)
            if invalid_rows:
                preview = ", ".join(map(str, invalid_rows[:10]))
                more = "..." if len(invalid_rows) > 10 else ""
                errors.append(f"Coluna {col} esperava tipo {expected_type}, mas falhou nas linhas: {preview}{more}")
        if errors:
            raise ImportErrorReport(f"Validação de tipos falhou em {spec.excel_file}. " + " | ".join(errors))

    def _value_matches_type(self, value: object, expected_type: str) -> bool:
        if expected_type == "texto":
            return True
        if expected_type == "numero":
            try:
                float(str(value).replace(",", "."))
                return True
            except ValueError:
                return False
        if expected_type == "inteiro":
            try:
                return float(str(value).replace(",", ".")).is_integer()
            except ValueError:
                return False
        if expected_type == "mes":
            try:
                month = int(float(str(value).replace(",", ".")))
                return 1 <= month <= 12
            except ValueError:
                return False
        if expected_type == "ano":
            try:
                year = int(float(str(value).replace(",", ".")))
                return 1900 <= year <= 2100
            except ValueError:
                return False
        if expected_type == "data":
            try:
                pd.to_datetime(value)
                return True
            except Exception:
                return False
        return True

    @staticmethod
    def _is_empty(value: object) -> bool:
        if value is None:
            return True
        if isinstance(value, float) and pd.isna(value):
            return True
        return str(value).strip() == ""

    def _write_table(self, table_name: str, df: pd.DataFrame) -> None:
        df = df.fillna("")
        df.to_sql(table_name, self.conn, if_exists="replace", index=False)
        self._create_index_if_possible(table_name, df)
        self.conn.commit()

    def _create_index_if_possible(self, table_name: str, df: pd.DataFrame) -> None:
        normalized_columns = {self._normalize_name(col): col for col in df.columns}
        possible_keys = [
            "codigo",
            "cod",
            "codmun",
            "codloc",
            "codbar",
            "codpes",
            "codesp",
            "codemb",
            "codare",
            "codart",
            "codbac",
            "codcat",
            "codmat",
            "codpor",
            "codpro",
            "mes",
            "ano",
        ]
        for key in possible_keys:
            actual_column = normalized_columns.get(key)
            if actual_column:
                index_name = f"idx_{table_name}_{key}"
                self.conn.execute(
                    f'CREATE INDEX IF NOT EXISTS "{index_name}" ON "{table_name}" ("{actual_column}")'
                )

    def _export_error_report(self) -> str:
        if not self.errors:
            return ""
        df = pd.DataFrame(self.errors)
        df.to_excel(ERROR_REPORT_PATH, index=False)
        return ERROR_REPORT_PATH

    def _save_import_log(self, imported: List[Tuple[str, int]], missing: List[str]) -> None:
        self.conn.execute("DELETE FROM import_log")
        spec_map = {spec.table_name: spec.excel_file for spec in TABLE_SPECS}
        for table_name, row_count in imported:
            self.conn.execute(
                "INSERT INTO import_log (excel_file, table_name, row_count) VALUES (?, ?, ?)",
                (spec_map.get(table_name, table_name + ".xlsx"), table_name, row_count),
            )
        for filename in missing:
            self.conn.execute(
                "INSERT INTO import_log (excel_file, table_name, row_count) VALUES (?, ?, ?)",
                (filename, "NAO_IMPORTADO", 0),
            )
        self.conn.commit()

    @staticmethod
    def _normalize_name(value: object) -> str:
        text = str(value).strip().lower()
        replacements = {" ": "_", "-": "_", "/": "_", "(": "", ")": "", ".": "", ",": ""}
        for old, new in replacements.items():
            text = text.replace(old, new)
        return text


# -----------------------------------------------------------------------------
# Implementação FastAPI quando disponível
# -----------------------------------------------------------------------------
if FASTAPI_AVAILABLE:  # pragma: no branch
    app = FastAPI(title=APP_NAME)
    app.add_middleware(
        CORSMiddleware,
        allow_origins=["*"],
        allow_credentials=True,
        allow_methods=["*"],
        allow_headers=["*"],
    )

    @app.get("/health")
    def health() -> Dict[str, str]:
        return {"status": "ok", "app_name": APP_NAME, "backend_mode": "fastapi"}

    @app.get("/expected-files")
    def expected_files() -> Dict[str, List[str]]:
        return {"files": [spec.excel_file for spec in TABLE_SPECS]}

    @app.post("/import-excel")
    async def import_excel(files: List[UploadFile] = File(...)) -> Dict[str, object]:
        if not files:
            raise HTTPException(status_code=400, detail="Nenhum arquivo foi enviado.")

        temp_dir = Path(tempfile.mkdtemp(prefix="estatpesca_import_"))
        saved_files = 0
        try:
            for upload in files:
                filename = Path(upload.filename or "arquivo.xlsx").name
                if not filename.lower().endswith(".xlsx"):
                    continue
                destination = temp_dir / filename
                with destination.open("wb") as buffer:
                    shutil.copyfileobj(upload.file, buffer)
                saved_files += 1

            if saved_files == 0:
                raise HTTPException(status_code=400, detail="Nenhum arquivo .xlsx válido foi enviado.")

            importer = EstatpescaExcelImporter()
            try:
                result = importer.run(str(temp_dir))
            finally:
                importer.close()
            return result
        finally:
            shutil.rmtree(temp_dir, ignore_errors=True)

    @app.get("/download-error-report")
    def download_error_report() -> FileResponse:
        report = Path(ERROR_REPORT_PATH)
        if not report.exists():
            raise HTTPException(status_code=404, detail="Relatório de erros não encontrado.")
        return FileResponse(report, filename=report.name)

else:
    app = None


# -----------------------------------------------------------------------------
# Servidor fallback usando biblioteca padrão, sem dependência de ssl/fastapi.
# Rotas:
#   GET  /health
#   GET  /expected-files
#   POST /import-from-dir?path=/caminho/da/pasta
#   GET  /download-error-report
# -----------------------------------------------------------------------------
def _json_bytes(payload: Dict[str, object]) -> bytes:
    return json.dumps(payload, ensure_ascii=False, indent=2).encode("utf-8")


def create_fallback_handler():
    from http.server import BaseHTTPRequestHandler

    class FallbackHandler(BaseHTTPRequestHandler):
        server_version = "EstatpescaStdlib/1.0"

        def _send_json(self, payload: Dict[str, object], status: int = 200) -> None:
            body = _json_bytes(payload)
            self.send_response(status)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.send_header("Access-Control-Allow-Origin", "*")
            self.end_headers()
            self.wfile.write(body)

        def _send_file(self, file_path: Path, content_type: str) -> None:
            data = file_path.read_bytes()
            self.send_response(200)
            self.send_header("Content-Type", content_type)
            self.send_header("Content-Length", str(len(data)))
            self.send_header("Access-Control-Allow-Origin", "*")
            self.end_headers()
            self.wfile.write(data)

        def do_OPTIONS(self) -> None:  # noqa: N802
            self.send_response(204)
            self.send_header("Access-Control-Allow-Origin", "*")
            self.send_header("Access-Control-Allow-Methods", "GET, POST, OPTIONS")
            self.send_header("Access-Control-Allow-Headers", "Content-Type")
            self.end_headers()

        def do_GET(self) -> None:  # noqa: N802
            parsed = urlparse(self.path)
            if parsed.path == "/health":
                self._send_json({
                    "status": "ok",
                    "app_name": APP_NAME,
                    "backend_mode": "stdlib_http",
                    "fastapi_available": FASTAPI_AVAILABLE,
                    "fastapi_import_error": FASTAPI_IMPORT_ERROR,
                })
                return

            if parsed.path == "/expected-files":
                self._send_json({"files": [spec.excel_file for spec in TABLE_SPECS]})
                return

            if parsed.path == "/download-error-report":
                report = Path(ERROR_REPORT_PATH)
                if not report.exists():
                    self._send_json({"detail": "Relatório de erros não encontrado."}, status=404)
                    return
                self._send_file(report, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                return

            self._send_json({"detail": "Rota não encontrada."}, status=404)

        def do_POST(self) -> None:  # noqa: N802
            parsed = urlparse(self.path)
            if parsed.path != "/import-from-dir":
                self._send_json({"detail": "Rota não encontrada."}, status=404)
                return

            params = parse_qs(parsed.query)
            raw_path = params.get("path", [""])[0].strip()
            if not raw_path:
                self._send_json({"detail": "Parâmetro 'path' é obrigatório."}, status=400)
                return

            try:
                importer = EstatpescaExcelImporter()
                try:
                    result = importer.run(raw_path)
                finally:
                    importer.close()
                self._send_json(result, status=200)
            except FileNotFoundError as exc:
                self._send_json({"detail": str(exc)}, status=404)
            except Exception as exc:
                self._send_json({"detail": str(exc)}, status=500)

        def log_message(self, format: str, *args) -> None:  # noqa: A003
            return

    return FallbackHandler


def run_stdlib_server(host: str = "127.0.0.1", port: int = 8000) -> None:
    from http.server import ThreadingHTTPServer

    handler = create_fallback_handler()
    server = ThreadingHTTPServer((host, port), handler)
    print(f"{APP_NAME} rodando em modo stdlib_http: http://{host}:{port}")
    print("Rotas disponíveis: GET /health, GET /expected-files, POST /import-from-dir?path=..., GET /download-error-report")
    server.serve_forever()


# -----------------------------------------------------------------------------
# Testes
# -----------------------------------------------------------------------------
class ImporterTests(unittest.TestCase):
    def test_normalize_name(self) -> None:
        self.assertEqual(EstatpescaExcelImporter._normalize_name("COD MUN"), "cod_mun")
        self.assertEqual(EstatpescaExcelImporter._normalize_name("NOM-ESP"), "nom_esp")

    def test_validate_month_type(self) -> None:
        importer = EstatpescaExcelImporter(":memory:")
        try:
            self.assertTrue(importer._value_matches_type(1, "mes"))
            self.assertTrue(importer._value_matches_type(12, "mes"))
            self.assertFalse(importer._value_matches_type(0, "mes"))
            self.assertFalse(importer._value_matches_type(13, "mes"))
        finally:
            importer.close()

    def test_validate_year_type(self) -> None:
        importer = EstatpescaExcelImporter(":memory:")
        try:
            self.assertTrue(importer._value_matches_type(2024, "ano"))
            self.assertFalse(importer._value_matches_type(1899, "ano"))
            self.assertFalse(importer._value_matches_type("abcd", "ano"))
        finally:
            importer.close()

    def test_validate_columns_exact_match(self) -> None:
        importer = EstatpescaExcelImporter(":memory:")
        try:
            spec = TableSpec("CADMUNI.xlsx", "cadmuni", ["CODMUN", "NOMMUN", "AREMUN"], {})
            df = pd.DataFrame(columns=["codmun", "nommun", "aremun"])
            importer._validate_columns(df, spec)
        finally:
            importer.close()

    def test_validate_columns_rejects_extra_column(self) -> None:
        importer = EstatpescaExcelImporter(":memory:")
        try:
            spec = TableSpec("CADMUNI.xlsx", "cadmuni", ["CODMUN", "NOMMUN", "AREMUN"], {})
            df = pd.DataFrame(columns=["codmun", "nommun", "aremun", "extra"])
            with self.assertRaises(ImportErrorReport):
                importer._validate_columns(df, spec)
        finally:
            importer.close()

    def test_resolve_file_case_insensitive(self) -> None:
        with tempfile.TemporaryDirectory() as tmp_dir:
            path = Path(tmp_dir) / "cadmuni.xlsx"
            path.write_bytes(b"teste")
            importer = EstatpescaExcelImporter(":memory:")
            try:
                resolved = importer._resolve_file(Path(tmp_dir), "CADMUNI.xlsx")
                self.assertIsNotNone(resolved)
                self.assertEqual(resolved.name, "cadmuni.xlsx")
            finally:
                importer.close()

    def test_save_import_log_uses_excel_filename(self) -> None:
        importer = EstatpescaExcelImporter(":memory:")
        try:
            importer._create_meta_tables()
            importer._save_import_log([("cadmuni", 10)], [])
            row = importer.conn.execute("SELECT excel_file, table_name, row_count FROM import_log").fetchone()
            self.assertEqual(row, ("CADMUNI.xlsx", "cadmuni", 10))
        finally:
            importer.close()

    def test_fallback_health_payload(self) -> None:
        payload = {
            "status": "ok",
            "app_name": APP_NAME,
            "backend_mode": "stdlib_http",
        }
        body = _json_bytes(payload)
        parsed = json.loads(body.decode("utf-8"))
        self.assertEqual(parsed["backend_mode"], "stdlib_http")


def run_tests() -> None:
    suite = unittest.defaultTestLoader.loadTestsFromTestCase(ImporterTests)
    runner = unittest.TextTestRunner(verbosity=2)
    result = runner.run(suite)
    if not result.wasSuccessful():
        raise SystemExit(1)


if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(description=APP_NAME)
    parser.add_argument("--host", default="127.0.0.1")
    parser.add_argument("--port", type=int, default=8000)
    parser.add_argument("--test", action="store_true", help="Executa os testes locais.")
    parser.add_argument(
        "--mode",
        choices=["auto", "fastapi", "stdlib"],
        default="auto",
        help="Define o modo do backend.",
    )
    args = parser.parse_args()

    if args.test:
        run_tests()
    elif args.mode == "stdlib" or (args.mode == "auto" and not FASTAPI_AVAILABLE):
        run_stdlib_server(args.host, args.port)
    elif args.mode == "fastapi":
        if not FASTAPI_AVAILABLE:
            raise SystemExit(f"FastAPI indisponível neste ambiente: {FASTAPI_IMPORT_ERROR}")
        raise SystemExit(
            "Use um servidor ASGI para iniciar o modo FastAPI, por exemplo: uvicorn estatpesca_by_hora_d_m_corrigido:app --reload"
        )
    else:
        raise SystemExit(
            "FastAPI disponível. Inicie com: uvicorn estatpesca_by_hora_d_m_corrigido:app --reload  |  ou use --mode stdlib"
        )

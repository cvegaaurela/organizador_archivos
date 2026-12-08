"""Organiza facturas electrónicas por mes y proveedor y genera un índice en Excel.

Entrada: data/ (ZIP del correo, XML o PDF, también en subcarpetas).
Salida: salida/AÑO-MES/FECHA_PROVEEDOR_NUMERO.xml|pdf (orden por fecha) e indice.xlsx
Los originales nunca se mueven ni se borran.
"""
import re
import unicodedata
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

RAIZ = Path(__file__).resolve().parent.parent
ENTRADA = RAIZ / "data"
SALIDA = RAIZ / "salida"
PENDIENTES = SALIDA / "sin_clasificar"
# True = además separa por proveedor dentro de cada mes
AGRUPAR_POR_PROVEEDOR = False
MAXIMO = 20 * 1024 * 1024  # tamaño máximo por archivo dentro de un ZIP
TIPOS = {"Invoice": "Factura", "CreditNote": "Nota crédito", "DebitNote": "Nota débito"}
NS = {
    "cac": "urn:oasis:names:specification:ubl:schema:xsd:CommonAggregateComponents-2",
    "cbc": "urn:oasis:names:specification:ubl:schema:xsd:CommonBasicComponents-2",
}


def _abrir(contenido: bytes) -> ET.Element:
    if b"<!DOCTYPE" in contenido:
        raise ValueError("XML con DOCTYPE: se rechaza por seguridad")
    return ET.fromstring(contenido)


def leer_xml(contenido: bytes) -> dict:
    """Datos básicos de un documento electrónico DIAN, suelto o en AttachedDocument."""
    doc = _abrir(contenido)
    if doc.tag.endswith("AttachedDocument"):
        texto = doc.findtext("cac:Attachment/cac:ExternalReference/cbc:Description", "", NS).strip()
        if texto.startswith("<?xml"):
            texto = texto.split("?>", 1)[1].strip()
        doc = _abrir(texto.encode("utf-8"))
    tipo = TIPOS.get(doc.tag.split("}")[-1])
    if not tipo:
        raise ValueError("No es factura ni nota electrónica")

    def t(ruta: str) -> str:
        return doc.findtext(ruta, "", NS).strip()

    emisor = "cac:AccountingSupplierParty/cac:Party/cac:PartyTaxScheme/"
    cliente = "cac:AccountingCustomerParty/cac:Party/cac:PartyTaxScheme/"
    totales = "cac:RequestedMonetaryTotal/" if tipo == "Nota débito" else "cac:LegalMonetaryTotal/"
    iva = sum(
        float(s.findtext("cbc:TaxAmount", "0", NS))
        for s in doc.findall("cac:TaxTotal/cac:TaxSubtotal", NS)
        if s.findtext("cac:TaxCategory/cac:TaxScheme/cbc:ID", "", NS) == "01"
    )
    datos = {
        "tipo": tipo,
        "numero": t("cbc:ID"),
        "fecha": t("cbc:IssueDate"),
        "cufe": t("cbc:UUID"),
        "proveedor": t(emisor + "cbc:RegistrationName"),
        "nit": t(emisor + "cbc:CompanyID"),
        "nit_cliente": t(cliente + "cbc:CompanyID"),
        "subtotal": float(t(totales + "cbc:LineExtensionAmount") or 0),
        "iva": iva,
        "total": float(t(totales + "cbc:PayableAmount") or 0),
    }
    if not re.fullmatch(r"\d{4}-\d{2}-\d{2}", datos["fecha"]) or not datos["numero"]:
        raise ValueError("El XML no trae fecha o número válidos")
    return datos


def limpiar(texto: str, largo: int = 40) -> str:
    """Nombre válido en Windows y corto, para no pasar el límite de ruta."""
    plano = unicodedata.normalize("NFKD", texto).encode("ascii", "ignore").decode()
    return re.sub(r"[^A-Za-z0-9-]+", "_", plano).strip("_")[:largo].strip("_") or "sin_nombre"


def guardar(destino: Path, contenido: bytes) -> Path:
    """Nunca sobrescribe: si el nombre existe con otro contenido, agrega _2, _3..."""
    destino.parent.mkdir(parents=True, exist_ok=True)
    final, n = destino, 2
    while final.exists() and final.read_bytes() != contenido:
        final = destino.with_name(f"{destino.stem}_{n}{destino.suffix}")
        n += 1
    if not final.exists():
        final.write_bytes(contenido)
    return final


def paquetes():
    """Agrupa los archivos que van juntos: (origen, {nombre: contenido})."""
    sueltos: dict[tuple[Path, str], dict[str, bytes]] = {}
    for ruta in sorted(ENTRADA.rglob("*")):
        if not ruta.is_file():
            continue
        extension = ruta.suffix.lower()
        if extension == ".zip":
            try:
                with zipfile.ZipFile(ruta) as z:
                    # Solo se usa el nombre base: un ZIP no puede escribir fuera de salida/
                    archivos = {
                        Path(i.filename).name: z.read(i)
                        for i in z.infolist()
                        if not i.is_dir() and i.file_size <= MAXIMO
                        and Path(i.filename).suffix.lower() in (".xml", ".pdf")
                    }
                yield ruta.name, archivos
            except (zipfile.BadZipFile, RuntimeError, NotImplementedError) as error:
                print(f"  - No se pudo abrir {ruta.name}: {error}")
        elif extension in (".xml", ".pdf"):
            # Sueltos: van juntos si tienen el mismo nombre en la misma carpeta
            sueltos.setdefault((ruta.parent, ruta.stem.lower()), {})[ruta.name] = ruta.read_bytes()
    for (_, nombre), archivos in sueltos.items():
        yield nombre, archivos


def ya_organizados() -> dict[str, Path]:
    """CUFE -> XML de lo que ya está en salida/."""
    encontrados = {}
    for ruta in sorted(SALIDA.rglob("*.xml")):
        if PENDIENTES in ruta.parents:
            continue
        try:
            datos = leer_xml(ruta.read_bytes())
        except (ValueError, ET.ParseError):
            continue
        encontrados[datos["cufe"] or f"{datos['nit']}-{datos['numero']}"] = ruta
    return encontrados


def organizar() -> tuple[int, int, int]:
    conocidos = ya_organizados()
    nuevos = repetidos = pendientes = 0
    for origen, archivos in paquetes():
        xmls = {n: c for n, c in archivos.items() if n.lower().endswith(".xml")}
        pdfs = [c for n, c in sorted(archivos.items()) if n.lower().endswith(".pdf")]
        base = None
        for nombre, contenido in xmls.items():
            try:
                d = leer_xml(contenido)
            except (ValueError, ET.ParseError) as error:
                print(f"  - {origen} / {nombre}: {error}")
                guardar(PENDIENTES / nombre, contenido)
                pendientes += 1
                continue
            clave = d["cufe"] or f"{d['nit']}-{d['numero']}"
            if clave in conocidos:
                base = conocidos[clave]
                repetidos += 1
                continue
            proveedor = limpiar(d["proveedor"])
            carpeta = SALIDA / d["fecha"][:7]
            if AGRUPAR_POR_PROVEEDOR:
                carpeta /= f"{proveedor}_{limpiar(d['nit'], 15)}"
            base = guardar(carpeta / f"{d['fecha']}_{proveedor}_{limpiar(d['numero'], 20)}.xml", contenido)
            conocidos[clave] = base
            nuevos += 1
        for i, contenido in enumerate(pdfs):
            if base:
                sufijo = f"_anexo{i}" if i else ""
                guardar(base.with_name(f"{base.stem}{sufijo}.pdf"), contenido)
            else:
                guardar(PENDIENTES / f"{limpiar(origen.rsplit('.', 1)[0], 60)}.pdf", contenido)
                pendientes += 1
    return nuevos, repetidos, pendientes


def _seguro(valor):
    """Evita que un texto del XML se ejecute como fórmula en Excel."""
    return "'" + valor if isinstance(valor, str) and valor.startswith(("=", "+", "-", "@")) else valor


def indice() -> int:
    """Se arma leyendo salida/, así siempre incluye lo de ejecuciones anteriores."""
    columnas = ["fecha", "tipo", "numero", "proveedor", "nit", "nit_cliente", "subtotal", "iva", "total", "cufe"]
    filas = sorted(((leer_xml(r.read_bytes()), r) for r in ya_organizados().values()), key=lambda f: f[0]["fecha"])
    wb = Workbook()
    ws = wb.active
    ws.title = "Indice"
    ws.append(columnas + ["xml", "pdf"])
    for datos, ruta in filas:
        ws.append([_seguro(datos[c]) for c in columnas])
        for columna, archivo in ((len(columnas) + 1, ruta), (len(columnas) + 2, ruta.with_suffix(".pdf"))):
            if archivo.exists():
                celda = ws.cell(ws.max_row, columna, "Abrir")
                celda.hyperlink = archivo.relative_to(SALIDA).as_posix()
                celda.style = "Hyperlink"
        for columna in (7, 8, 9):
            ws.cell(ws.max_row, columna).number_format = "#,##0.00"
    for celda in ws[1]:
        celda.font = Font(bold=True, color="FFFFFF")
        celda.fill = PatternFill("solid", fgColor="1F4E78")
    for letra, ancho in zip("ABCDEFGHIJKL", (12, 13, 14, 38, 14, 14, 15, 13, 15, 24, 8, 8)):
        ws.column_dimensions[letra].width = ancho
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    wb.save(SALIDA / "indice.xlsx")
    return len(filas)


def main() -> None:
    ENTRADA.mkdir(exist_ok=True)
    SALIDA.mkdir(exist_ok=True)
    nuevos, repetidos, pendientes = organizar()
    try:
        total = indice()
    except PermissionError:
        raise SystemExit("Cierra salida/indice.xlsx en Excel y vuelve a ejecutar.")
    print(f"Nuevos: {nuevos} | Ya estaban: {repetidos} | Sin clasificar: {pendientes} | En el índice: {total}")
    print(f"Resultado en: {SALIDA}")


if __name__ == "__main__":
    main()

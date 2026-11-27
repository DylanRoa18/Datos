"""
============================================================
 SINCRONIZAR ROTACIÓN DE PERSONAL · CUENTA ALQUERÍA
============================================================
Lee ACTIVOS.xlsx (hoja ACTIVO) y RETIROS.xlsx, deja solo la cuenta
Alquería (cliente PRODUCTOS NATURALES DE LA SABANA), quita los datos
personales y sube a Supabase la tabla "rotacion_personal", que en el
tablero solo pueden leer los administradores.

Qué se sube: cédula y nombre (para el buscador y los pendientes del
retiro), cargo, regional, ciudad, fechas, causa y motivo,
paz y salvo y estado de la liquidación. Solo lo ven los administradores.

Qué NO se sube (se queda en tu computador):
  fecha de expedición, teléfonos, correos, dirección, EPS / AFP / ARL /
  caja, salario y fecha de nacimiento exacta (se convierte en rango de edad).


Cada fila de la tabla es un vínculo (contrato):
  - Retirado: viene de RETIROS (fecha de ingreso y de retiro).
  - Activo:   viene de ACTIVOS y no tiene retiro con la misma fecha de
              ingreso (si ya aparece en RETIROS, cuenta como retirado).

Uso (en la carpeta donde están ACTIVOS.xlsx, RETIROS.xlsx y el .env):
  python sincronizar_rotacion.py            -> revisa y sube
  python sincronizar_rotacion.py --revisar  -> solo revisa y guarda
                                               rotacion_revision.xlsx
                                               (sin subir nada)

Archivo .env (el mismo de sincronizar_supabase.py):
  SUPABASE_URL=https://bfbcplixcousebflrosx.supabase.co
  SUPABASE_KEY=<service_role key>   (nunca la pongas en el HTML)
  ROTACION_SAL=<una frase secreta cualquiera>   (opcional, recomendado)

Requiere haber ejecutado antes supabase_rotacion.sql en Supabase.
============================================================
"""

import hashlib
import os
import sys
import time
from datetime import date, datetime
from pathlib import Path

import pandas as pd

CARPETA = Path(__file__).resolve().parent
ARCHIVO_ACTIVOS = CARPETA / "ACTIVOS.xlsx"
HOJA_ACTIVOS = "ACTIVO"
ARCHIVO_RETIROS = CARPETA / "RETIROS.xlsx"

TABLA = "rotacion_personal"
CLIENTE_ALQUERIA = ("SABANA", "ALQUERIA")   # texto que identifica a la cuenta
BATCH_SIZE = 500
MAX_INTENTOS = 3

# Clasificación de la causa de retiro
VOLUNTARIAS = ("RENUNCIA", "ABANDONO")
INVOLUNTARIAS = ("DESPIDO", "PERIODO DE PRUEBA", "FIN DE OBRA", "TERMINACION")


# ============================================================
# LIMPIEZA
# ============================================================

def texto(v):
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return None
    s = " ".join(str(v).split())
    return s or None


def titulo(v):
    s = texto(v)
    return s.capitalize() if s else None


def sin_tildes(s):
    return (s or "").upper().translate(str.maketrans("ÁÉÍÓÚÜÑ", "AEIOUUN"))


def fecha(v, desde=1990):
    """Convierte fechas escritas de muchas formas (dd/mm/aaaa, datetime,
    número de Excel). Lo que no parezca una fecha válida queda vacío
    (p. ej. celdas con números de documento en formato fecha)."""
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return None
    if isinstance(v, (datetime, pd.Timestamp)):
        d = v.date()
    elif isinstance(v, date):
        d = v
    elif isinstance(v, (int, float)):
        if not 10000 < v < 60000:          # número de Excel razonable (1927-2064)
            return None
        d = (pd.Timestamp("1899-12-30") + pd.Timedelta(days=int(v))).date()
    else:
        s = str(v).strip()
        if not s:
            return None
        try:
            d = pd.to_datetime(s, dayfirst=True, errors="raise").date()
        except Exception:
            return None
    return d if desde <= d.year <= 2100 else None


def documento(v):
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return None
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return "".join(ch for ch in str(v) if ch.isalnum()).lstrip("0") or None


def nombre(v):
    s = texto(v)
    return s.title() if s else None


def hash_persona(documento_, sal):
    doc = documento(documento_)
    if not doc:
        return None
    return hashlib.sha256(f"{sal}|{doc}".encode()).hexdigest()[:16]


def rango_edad(nacimiento, referencia):
    if not nacimiento or not referencia:
        return None
    edad = referencia.year - nacimiento.year - ((referencia.month, referencia.day) < (nacimiento.month, nacimiento.day))
    if edad < 16 or edad > 90:
        return None
    for tope, etiqueta in ((24, "18 a 24"), (34, "25 a 34"), (44, "35 a 44"), (54, "45 a 54")):
        if edad <= tope:
            return etiqueta
    return "55 o más"


def tipo_retiro(causa):
    c = sin_tildes(causa)
    if not c:
        return None
    if any(p in c for p in VOLUNTARIAS):
        return "Voluntario"
    if any(p in c for p in INVOLUNTARIAS):
        return "Involuntario"
    return "Otro"


def es_alqueria(v):
    return any(p in sin_tildes(texto(v)) for p in CLIENTE_ALQUERIA)


# ============================================================
# LECTURA
# ============================================================

def leer(ruta, hoja=0):
    if not ruta.exists():
        raise FileNotFoundError(f"No encuentro {ruta.name} en {ruta.parent}")
    import warnings
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        df = pd.read_excel(ruta, sheet_name=hoja, dtype=object)
    df.columns = [" ".join(str(c).split()).upper() for c in df.columns]
    return df


def liquidacion(estado):
    e = sin_tildes(texto(estado))
    if not e:
        return None
    return "Cerrada" if "CERRADO" in e else "Pendiente"


def construir(sal, log=print):
    retiros = leer(ARCHIVO_RETIROS)
    activos = leer(ARCHIVO_ACTIVOS, HOJA_ACTIVOS)

    total_r, total_a = len(retiros), len(activos)
    retiros = retiros[retiros["CLIENTE"].map(es_alqueria)]
    activos = activos[activos["COD_CLIENTE"].map(es_alqueria)]
    log(f"   RETIROS: {len(retiros)} de {total_r} filas son de Alquería")
    log(f"   ACTIVOS: {len(activos)} de {total_a} filas son de Alquería")

    filas, vistos, avisos = [], set(), []

    # --- Retirados ---
    for _, r in retiros.iterrows():
        persona = hash_persona(r.get("N_DOCUMENTO"), sal)
        ing, ret = fecha(r.get("FECHA_INGRESO")), fecha(r.get("FECHA_RETIRO"))
        if not persona or not ret:
            avisos.append(f"Retiro sin documento o sin fecha de retiro ({texto(r.get('CARGO_CLIENTE'))})")
            continue
        clave = (persona, ing, ret)
        if clave in vistos:
            continue                       # misma persona, mismo vínculo repetido
        vistos.add(clave)
        causa = texto(r.get("CAUSA_RETIRO"))
        doc = documento(r.get("N_DOCUMENTO"))
        filas.append({
            "persona": persona,
            "cedula": doc,
            "nombre": nombre(r.get("NOMBRE")),
            "paz_y_salvo": titulo(r.get("PAZ_Y_SALVO")),
            "liquidacion": liquidacion(r.get("ESTADO")),
            "estado": "Retirado",
            "fecha_ingreso": ing,
            "fecha_retiro": ret,
            "cargo_cliente": texto(r.get("CARGO_CLIENTE")),
            "cargo_corporativo": texto(r.get("CARGO_CORPORATIVO")),
            "regional": titulo(r.get("REGIONAL")),
            "ciudad": texto(r.get("CIUDAD_LABOR")),
            "negocio": texto(r.get("NEGOCIO")),
            "linea_servicio": texto(r.get("LINEA_SERVICIO")),
            "tipo_contrato": texto(r.get("TIPO_CONTRATO")),
            "genero": titulo(r.get("GENERO")),
            "rango_edad": rango_edad(fecha(r.get("FECHA_NACIMIENTO"), 1930), ret),
            "causa_retiro": causa,
            "motivo_retiro": texto(r.get("MOTIVO_RETIRO")),
            "tipo_retiro": tipo_retiro(causa),
        })

    ingresos_retirados = {(f["persona"], f["fecha_ingreso"]) for f in filas}
    corte = max([f["fecha_retiro"] for f in filas] + [date(1990, 1, 1)])

    # --- Activos ---
    ya_retirados = 0
    activos_filas = []
    for _, a in activos.iterrows():
        persona = hash_persona(a.get("CEDULA"), sal)
        ing = fecha(a.get("FECHA_INGRESO"))
        if not persona:
            continue
        if not ing:
            avisos.append(f"Activo sin fecha de ingreso válida ({texto(a.get('CARGO_CLIENTE'))})")
        if (persona, ing) in ingresos_retirados:
            ya_retirados += 1              # el retiro llegó después del corte de ACTIVOS
            continue
        if ing:
            corte = max(corte, ing)
        activos_filas.append((a, persona, ing))

    for a, persona, ing in activos_filas:
        doc = documento(a.get("CEDULA"))
        filas.append({
            "persona": persona,
            "cedula": doc,
            "nombre": nombre(a.get("NOMBRE")),
            "paz_y_salvo": None,
            "liquidacion": None,
            "estado": "Activo",
            "fecha_ingreso": ing,
            "fecha_retiro": None,
            "cargo_cliente": texto(a.get("CARGO_CLIENTE")),
            "cargo_corporativo": texto(a.get("CARGO_CORPORATIVO")),
            "regional": titulo(a.get("REGIONAL")),
            "ciudad": texto(a.get("CIUDAD_LABORAL")),
            "negocio": texto(a.get("NEGOCIO")),
            "linea_servicio": texto(a.get("LINEA_SERVICIO")),
            "tipo_contrato": texto(a.get("DESCRIPCION_RELACION")),
            "genero": titulo(a.get("SEXO")),
            "rango_edad": rango_edad(fecha(a.get("FECHA_NACIMIENTO"), 1930), corte),
            "causa_retiro": None,
            "motivo_retiro": None,
            "tipo_retiro": None,
        })

    for f in filas:
        fin = f["fecha_retiro"] or corte
        f["dias_vinculo"] = (fin - f["fecha_ingreso"]).days if f["fecha_ingreso"] else None

    log(f"   {ya_retirados} personas de ACTIVOS ya aparecen retiradas en RETIROS (cuentan como retiro)")
    if avisos:
        log(f"   ⚠️  {len(avisos)} filas con datos incompletos, por ejemplo: {avisos[0]}")
    return filas, corte


def resumen(filas, corte, log=print):
    df = pd.DataFrame(filas)
    ret = df[df.estado == "Retirado"]
    log(f"\n   Vínculos: {len(df)}  ·  Activos: {(df.estado == 'Activo').sum()}  ·  Retirados: {len(ret)}")
    log(f"   Fecha de corte: {corte:%d/%m/%Y}")
    meses = pd.to_datetime(ret.fecha_retiro).dt.to_period("M").value_counts().sort_index()
    log("   Retiros por mes: " + ", ".join(f"{p.strftime('%b-%y')}: {n}" for p, n in meses.items()))
    log("   Tipo de retiro: " + ", ".join(f"{k}: {v}" for k, v in ret.tipo_retiro.value_counts().items()))
    log(f"   Pendientes del retiro: {(ret.paz_y_salvo == 'No').sum()} sin paz y salvo · {(ret.liquidacion == 'Pendiente').sum()} con liquidación pendiente")


def guardar_revision(filas):
    ruta = CARPETA / "rotacion_revision.xlsx"
    df = pd.DataFrame(filas).drop(columns=["persona"])
    df.to_excel(ruta, index=False)
    print(f"\n   📄 Revisión guardada en {ruta.name}")


# ============================================================
# SUBIDA
# ============================================================

def con_reintentos(accion, descripcion):
    for intento in range(1, MAX_INTENTOS + 1):
        try:
            return accion()
        except Exception as error:
            print(f"   ❌ {descripcion} (intento {intento}/{MAX_INTENTOS}): {error}")
            if intento == MAX_INTENTOS:
                raise
            time.sleep(intento * 2)


def subir(filas):
    from dotenv import load_dotenv
    from supabase import create_client
    load_dotenv(CARPETA / ".env")
    url, key = os.getenv("SUPABASE_URL"), os.getenv("SUPABASE_KEY")
    if not url or not key:
        raise RuntimeError("Faltan SUPABASE_URL o SUPABASE_KEY en el archivo .env")
    cliente = create_client(url, key)

    registros = [{k: (v.isoformat() if isinstance(v, date) else v) for k, v in f.items()} for f in filas]

    print(f"\n   🧹 Vaciando {TABLA}…")
    con_reintentos(lambda: cliente.table(TABLA).delete().gte("id", 0).execute(), "Vaciar tabla")
    for i in range(0, len(registros), BATCH_SIZE):
        lote = registros[i:i + BATCH_SIZE]
        con_reintentos(lambda: cliente.table(TABLA).insert(lote).execute(), f"Lote {i // BATCH_SIZE + 1}")
        print(f"   ⬆️  {min(i + BATCH_SIZE, len(registros))}/{len(registros)}")
    print(f"   ✅ {TABLA} actualizada")


def main():
    from dotenv import load_dotenv
    load_dotenv(CARPETA / ".env")
    sal = os.getenv("ROTACION_SAL") or "rotacion-alqueria"
    if not os.getenv("ROTACION_SAL"):
        print("   ℹ️  Sin ROTACION_SAL en el .env: se usa una sal por defecto (agrega una para más privacidad)")

    print("=" * 60 + "\n ROTACIÓN DE PERSONAL · ALQUERÍA\n" + "=" * 60)
    filas, corte = construir(sal)
    resumen(filas, corte)

    if "--revisar" in sys.argv:
        guardar_revision(filas)
        return
    subir(filas)


if __name__ == "__main__":
    main()
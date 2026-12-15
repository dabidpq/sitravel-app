"""Carga viajeros FICTICIOS para la demostración de la defensa (solo entorno local).

Uso:
    python seed_demo.py            # inserta 24 viajeros de prueba marcados con [DEMO]
    python seed_demo.py --borrar   # elimina únicamente los registros marcados con [DEMO]

Los registros llevan la etiqueta [DEMO] en "observaciones": en modo demostración
(SITRAVEL_DEMO_MODE=1) se muestran completos, mientras que los datos reales se enmascaran.
No toca Dropbox ni modifica el esquema de la base de datos.
"""
import os
import sys
from datetime import date, timedelta

from dotenv import load_dotenv

load_dotenv()

from database import get_connection  # noqa: E402  (después de cargar .env)

ETIQUETA = "[DEMO]"

# Nombres inventados; teléfonos con prefijo 555 y correos en el dominio reservado example.com.
VIAJEROS = [
    ("Ana Lucía", "Martínez Rivas", "Salvadoreña"),
    ("Carlos Eduardo", "Hernández Paz", "Salvadoreña"),
    ("María José", "Flores Cañas", "Salvadoreña"),
    ("José Alberto", "Ramírez Soto", "Guatemalteca"),
    ("Sofía Isabel", "Castillo Mejía", "Salvadoreña"),
    ("Luis Fernando", "Guzmán Ortiz", "Hondureña"),
    ("Gabriela", "Morales Duarte", "Costarricense"),
    ("Ricardo Antonio", "Vásquez Lemus", "Salvadoreña"),
    ("Daniela", "Peña Zelaya", "Salvadoreña"),
    ("Andrés Felipe", "Navarro Cruz", "Colombiana"),
    ("Valeria", "Romero Aguilar", "Salvadoreña"),
    ("Jorge Mario", "Escobar Linares", "Salvadoreña"),
    ("Paola Andrea", "Molina Quintanilla", "Nicaragüense"),
    ("Fernando José", "Arévalo Campos", "Salvadoreña"),
    ("Camila", "Rosales Menjívar", "Salvadoreña"),
    ("Héctor Manuel", "Portillo Durán", "Salvadoreña"),
    ("Natalia", "Sandoval Chávez", "Mexicana"),
    ("Óscar René", "Alvarado Pineda", "Salvadoreña"),
    ("Lucía Fernanda", "Barrera Solís", "Salvadoreña"),
    ("Miguel Ángel", "Cornejo Rivera", "Guatemalteca"),
    ("Elena Beatriz", "Fuentes Galdámez", "Salvadoreña"),
    ("Roberto Carlos", "Mendoza Henríquez", "Salvadoreña"),
    ("Karla Patricia", "Orellana Bonilla", "Costarricense"),
    ("Diego Alejandro", "Serrano Ayala", "Salvadoreña"),
]

OBSERVACIONES = [
    "Trámite de prior notice FDA pendiente de revisión.",
    "Cliente frecuente; enviar lista de productos actualizada.",
    "Documentación completa, en espera de confirmación.",
    "Solicitó cotización para viaje de negocios.",
    "Actualizar teléfono en la próxima visita.",
]


def _correo(nombres, apellidos, i):
    import unicodedata

    base = f"{nombres.split()[0]}.{apellidos.split()[0]}".lower()
    base = unicodedata.normalize("NFKD", base).encode("ascii", "ignore").decode()
    return f"{base}{i:02d}@example.com"


def cargar():
    conn = get_connection()
    try:
        existentes = conn.execute(
            "SELECT COUNT(*) FROM viajeros WHERE observaciones LIKE ?", (f"%{ETIQUETA}%",)
        ).fetchone()[0]
        if existentes:
            print(f"Ya hay {existentes} viajeros {ETIQUETA}. Usa --borrar primero si quieres recargarlos.")
            return
        admin = conn.execute("SELECT id FROM usuarios ORDER BY id LIMIT 1").fetchone()
        creado_por = admin[0] if admin else None
        hoy = date.today()
        for i, (nombres, apellidos, nacionalidad) in enumerate(VIAJEROS, start=1):
            conn.execute(
                """INSERT INTO viajeros
                   (nombres, apellidos, nacionalidad, telefono, email, observaciones, creado_por, fecha_registro)
                   VALUES (?, ?, ?, ?, ?, ?, ?, ?)""",
                (
                    nombres,
                    apellidos,
                    nacionalidad,
                    f"+503 555-{1000 + i * 37:04d}",
                    _correo(nombres, apellidos, i),
                    f"{ETIQUETA} {OBSERVACIONES[i % len(OBSERVACIONES)]}",
                    creado_por,
                    (hoy - timedelta(days=(len(VIAJEROS) - i) * 2)).isoformat(),
                ),
            )
        conn.commit()
        print(f"Se cargaron {len(VIAJEROS)} viajeros ficticios {ETIQUETA}.")
    finally:
        conn.close()


def borrar():
    conn = get_connection()
    try:
        ids = [r[0] for r in conn.execute(
            "SELECT id FROM viajeros WHERE observaciones LIKE ?", (f"%{ETIQUETA}%",)
        ).fetchall()]
        for vid in ids:
            conn.execute("DELETE FROM documentos WHERE viajero_id = ?", (vid,))
            conn.execute("DELETE FROM viajeros WHERE id = ?", (vid,))
        conn.commit()
        print(f"Se eliminaron {len(ids)} viajeros {ETIQUETA}.")
    finally:
        conn.close()


if __name__ == "__main__":
    entorno = (os.getenv("FLASK_ENV") or "").strip().casefold()
    if entorno == "production" and "--forzar" not in sys.argv:
        sys.exit("FLASK_ENV=production: este script es solo para el entorno local. Usa --forzar si estás seguro.")
    borrar() if "--borrar" in sys.argv else cargar()

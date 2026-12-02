# -*- coding: utf-8 -*-
"""
Envío de certificados por correo (LOCAL) · Seguimiento académico UCC
====================================================================
Lee el "paquete de envío" que genera el dashboard (pestaña Certificados) y envía:
  1) un correo a cada profesor, con su certificado en PDF;
  2) un correo a cada jefe de programa, con el ZIP de los certificados de sus programas.

Se ejecuta SOLO en su computador: usa la sesión de Outlook ya abierta, por lo que NO guarda ni pide contraseñas.

Requisitos (Windows):
    pip install pywin32
    Outlook CLÁSICO abierto, con el buzón campusvirtual.bog@ucc.edu.co
    (si usa el "Nuevo Outlook", apague el interruptor «Nuevo Outlook» de la esquina superior derecha)

Uso:
    python enviar_certificados.py "C:\\ruta\\paquete_envio_extendida_2620_20261125_1030.zip"

Opciones:
    --correo-prueba tu@ucc.edu.co   correo que recibe la PRUEBA (si no, se pregunta)
    --simular                       no envía nada: solo muestra qué haría
    --solo-prueba                   envía únicamente la prueba y termina
    --omitir-prueba                 salta la prueba (útil para reanudar un envío interrumpido)
    --limite N                      envía solo a los primeros N profesores (envío escalonado)
    --pausa 3                       segundos entre correos (por defecto 3)

Seguridad: siempre envía primero una PRUEBA (a su correo) y solo continúa si usted escribe ENVIAR.
Si se interrumpe, vuelva a ejecutarlo: lee registro_envio.csv y NO repite los correos ya enviados.
"""
from __future__ import annotations

import argparse
import csv
import json
import os
import sys
import time
import zipfile
from datetime import datetime
from pathlib import Path

# ----------------------------------------------------------------------------
# Texto de los correos (edite aquí si cambia algo)
# ----------------------------------------------------------------------------
FIRMA_HTML = """
<p style="margin-top:14px">
<b>Jeisson Alejandro<br>Gonzalez Díaz</b><br>
Coordinador Innovación Educativa<br>
Av. Caracas No 37 - 63 Bloque 14 Piso 2<br>
jeisson.gonzalezd@ucc.edu.co / <a href="https://www.ucc.edu.co">www.ucc.edu.co</a><br>
Bogotá - Colombia
</p>
"""

PLANTILLA_PROFESOR = """
<div style="font-size:12pt; line-height:1.0; font-family:Tahoma; color:#000;">
  <p>{saludo}</p>
  <p>Le saludo cordialmente en nombre de la <b>Subdirección Académica</b> y la <b>Coordinación de E-learning</b>.</p>
  <br>
  <p>Adjunto a este correo, encontrará un anexo que hemos determinado como la única evidencia válida para evaluar el PT en el ítem correspondiente al <b>uso de {tipo_aula} (Campus Virtual)</b>.</p>
  <br>
  <p>Esta decisión se basa en el seguimiento realizado a las aulas implementadas en el Campus Virtual desde la sede, así como en el informe nacional de usabilidad de Campus Virtual, elaborado tanto por profesores como por estudiantes.</p>
  <br>
  <p>Confiamos en que este documento proporcionará una visión completa y precisa del uso de las {tipo_aula} en el entorno del Campus Virtual, lo que permitirá una evaluación exhaustiva y justa del proceso de enseñanza y aprendizaje.</p>
  <br>
  <p>Quedamos a disposición para cualquier consulta o aclaración adicional que pueda necesitar.</p>
  <br>
  <p>Le deseamos muchos éxitos.</p>
  <br>
  <p>Atentamente,</p>
</div>
"""

PLANTILLA_JEFE = """
<div style="font-size:12pt; line-height:1.0; font-family:Tahoma; color:#000;">
  <p>{saludo}</p>
  <p>Cordial saludo.</p>
  <br>
  <p>Adjunto a este correo, encontrará un archivo comprimido (ZIP) con los certificados de usabilidad de <b>{tipo_aula} (Campus Virtual)</b> de los profesores de su programa ({programas}), correspondientes al ciclo {ciclo}.</p>
  <br>
  <p>Estos certificados ya fueron enviados individualmente a cada profesor y constituyen la evidencia válida para evaluar el PT en el ítem correspondiente al uso de {tipo_aula}.</p>
  <br>
  <p>Quedamos a disposición para cualquier consulta o aclaración adicional que pueda necesitar.</p>
  <br>
  <p>Atentamente,</p>
</div>
"""


# ----------------------------------------------------------------------------
# Utilidades
# ----------------------------------------------------------------------------
def leer_csv(ruta: Path) -> list[dict]:
    with open(ruta, newline="", encoding="utf-8-sig") as f:
        return list(csv.DictReader(f))


def preparar_paquete(arg: str) -> Path:
    """Acepta el ZIP del paquete o la carpeta ya descomprimida."""
    p = Path(arg).expanduser()
    if p.is_dir():
        return p
    if p.is_file() and p.suffix.lower() == ".zip":
        destino = p.with_suffix("")
        if not (destino / "config_envio.json").exists():
            print(f"Descomprimiendo {p.name} en {destino} ...")
            with zipfile.ZipFile(p) as z:
                z.extractall(destino)
        return destino
    sys.exit(f"No se encontró el paquete: {arg}")


def correo_valido(c: str) -> bool:
    c = (c or "").strip()
    return "@" in c and "." in c.split("@")[-1] and " " not in c


class Registro:
    """registro_envio.csv: permite reanudar sin repetir correos."""
    CAMPOS = ["fecha", "tipo", "clave", "nombre", "correo", "estado", "detalle"]

    def __init__(self, ruta: Path):
        self.ruta = ruta
        self.enviados = set()
        if ruta.exists():
            for r in leer_csv(ruta):
                if r["estado"] == "enviado":
                    self.enviados.add((r["tipo"], r["clave"]))
        else:
            with open(ruta, "w", newline="", encoding="utf-8-sig") as f:
                csv.DictWriter(f, self.CAMPOS).writeheader()

    def anotar(self, tipo, clave, nombre, correo, estado, detalle=""):
        with open(self.ruta, "a", newline="", encoding="utf-8-sig") as f:
            csv.DictWriter(f, self.CAMPOS).writerow({
                "fecha": datetime.now().strftime("%d/%m/%Y %H:%M:%S"), "tipo": tipo, "clave": clave,
                "nombre": nombre, "correo": correo, "estado": estado, "detalle": detalle})
        if estado == "enviado":
            self.enviados.add((tipo, clave))


# ----------------------------------------------------------------------------
# Outlook
# ----------------------------------------------------------------------------
class Outlook:
    def __init__(self, remitente: str):
        try:
            import win32com.client  # type: ignore
        except ImportError:
            sys.exit("Falta pywin32. Instálelo con:  pip install pywin32")
        try:
            self.app = win32com.client.Dispatch("Outlook.Application")
            self.app.Session.Accounts  # fuerza la conexión
        except Exception as e:
            sys.exit("No se pudo conectar con Outlook (" + str(e) + ").\n"
                     "Abra Outlook CLÁSICO y apague el interruptor «Nuevo Outlook» (el Nuevo Outlook no permite "
                     "automatización).")
        self.remitente = remitente
        self.cuenta = None
        for cta in self.app.Session.Accounts:
            if str(cta.SmtpAddress).strip().lower() == remitente.lower():
                self.cuenta = cta
                break
        if self.cuenta is not None:
            print(f"Enviando desde la cuenta: {remitente}")
        else:
            print(f"AVISO: {remitente} no aparece como cuenta de Outlook; se enviará «en nombre de» ese buzón "
                  "(requiere permiso «Enviar como»). Si falla, agregue el buzón a Outlook.")

    def enviar(self, para: str, asunto: str, html: str, adjunto: str | None):
        mail = self.app.CreateItem(0)
        mail.To = para
        mail.Subject = asunto
        mail.HTMLBody = html
        if self.cuenta is not None:
            try:
                mail.SendUsingAccount = self.cuenta
            except Exception:
                mail._oleobj_.Invoke(*(64209, 0, 8, 0, self.cuenta))
        else:
            mail.SentOnBehalfOfName = self.remitente
        if adjunto:
            mail.Attachments.Add(os.path.abspath(adjunto))
        mail.Send()


# ----------------------------------------------------------------------------
# Programa principal
# ----------------------------------------------------------------------------
def main():
    ap = argparse.ArgumentParser(description="Envía los certificados con Outlook usando el paquete del dashboard.")
    ap.add_argument("paquete", help="ZIP del paquete de envío (o carpeta descomprimida)")
    ap.add_argument("--correo-prueba")
    ap.add_argument("--simular", action="store_true")
    ap.add_argument("--solo-prueba", action="store_true")
    ap.add_argument("--omitir-prueba", action="store_true")
    ap.add_argument("--limite", type=int)
    ap.add_argument("--pausa", type=float, default=3.0)
    a = ap.parse_args()

    base = preparar_paquete(a.paquete)
    cfg = json.loads((base / "config_envio.json").read_text(encoding="utf-8"))
    profes = leer_csv(base / "envio_profesores.csv")
    jefes = leer_csv(base / "envio_jefes.csv")
    reg = Registro(base / "registro_envio.csv")

    tipo, ciclo, remitente = cfg["tipo_aula"], cfg["ciclo"], cfg["remitente"]
    con_correo = [p for p in profes if correo_valido(p["Correo"])]
    sin_correo = [p for p in profes if not correo_valido(p["Correo"])]
    pend_prof = [p for p in con_correo if ("profesor", p["ID"]) not in reg.enviados]
    quedan = 0
    if a.limite and len(pend_prof) > a.limite:   # envío escalonado: los jefes reciben su ZIP al terminar con todos los profesores
        quedan = len(pend_prof) - a.limite
        pend_prof = pend_prof[:a.limite]
    pend_jefe = [j for j in jefes if correo_valido(j["Correo"]) and ("jefe", j["Correo"]) not in reg.enviados]
    if quedan:
        pend_jefe_diferidos, pend_jefe = len(pend_jefe), []
    else:
        pend_jefe_diferidos = 0

    print("=" * 66)
    print(f" PAQUETE: {tipo} · ciclo {ciclo} · generado {cfg.get('generado', '')}")
    print(f" Remitente: {remitente}")
    print(f" Profesores: {len(profes)} en el listado | {len(con_correo)} con correo válido | "
          f"{len(sin_correo)} sin correo (se omiten)")
    print(f" Por enviar ahora: {len(pend_prof)} profesores y {len(pend_jefe)} jefes de programa "
          f"(ya enviados antes: {len(reg.enviados)})")
    if quedan:
        print(f" Quedarán {quedan} profesores para otra tanda; los {pend_jefe_diferidos} correos a jefes se envían "
              "cuando se termine con todos los profesores.")
    print("=" * 66)
    for p in sin_correo:
        print(f"  [sin correo] {p['Profesor']} (ID {p['ID']}) - {p['Programa']}")
        reg.anotar("profesor", p["ID"], p["Profesor"], p["Correo"], "omitido", "sin correo válido")
    if not pend_prof and not pend_jefe:
        print("No hay nada pendiente por enviar.")
        return

    def correo_profesor(p):
        html = PLANTILLA_PROFESOR.format(saludo=p["Saludo"], tipo_aula=tipo) + FIRMA_HTML
        return cfg["asunto_profesores"], html, str(base / Path(*p["Archivo"].split("/")))

    def correo_jefe(j):
        html = PLANTILLA_JEFE.format(saludo=j["Saludo"], tipo_aula=tipo, ciclo=ciclo, programas=j["Programas"]) + FIRMA_HTML
        return cfg["asunto_jefes"], html, str(base / Path(*j["Archivo"].split("/")))

    if a.simular:
        print("\nSIMULACIÓN (no se envía nada):")
        for p in pend_prof[:5]:
            print(f"  profesor -> {p['Correo']:<40} {p['Saludo']}  [{p['Archivo']}]")
        for j in pend_jefe[:5]:
            print(f"  jefe     -> {j['Correo']:<40} {j['Saludo']}  [{j['Archivo']}]")
        return

    outlook = Outlook(remitente)

    # ---------------- PRUEBA ----------------
    if not a.omitir_prueba:
        prueba = a.correo_prueba or input(f"\nCorreo que recibirá la PRUEBA [{remitente}]: ").strip() or remitente
        if not correo_valido(prueba):
            sys.exit("Correo de prueba no válido.")
        muestras = []
        if pend_prof:
            muestras.append(("profesor", pend_prof[0], correo_profesor(pend_prof[0])))
        if pend_jefe:
            muestras.append(("jefe", pend_jefe[0], correo_jefe(pend_jefe[0])))
        for tipo_m, fila, (asunto, html, adj) in muestras:
            outlook.enviar(prueba, "[PRUEBA] " + asunto, html, adj)
            print(f"  Prueba enviada a {prueba}: ejemplo de correo a {tipo_m} ({fila.get('Profesor') or fila.get('Jefe')})")
        print("\nRevise en su bandeja los correos [PRUEBA]: saludo, texto, firma y adjunto.")
        if a.solo_prueba:
            return
        if input("Si todo está bien escriba ENVIAR para enviar los correos reales (otra cosa cancela): ").strip() != "ENVIAR":
            print("Cancelado. No se envió ningún correo real.")
            return

    # ---------------- ENVÍO REAL ----------------
    ok = fallos = 0
    print(f"\nEnviando a {len(pend_prof)} profesores ...")
    for i, p in enumerate(pend_prof, 1):
        try:
            asunto, html, adj = correo_profesor(p)
            if not os.path.exists(adj):
                raise FileNotFoundError(adj)
            outlook.enviar(p["Correo"].strip(), asunto, html, adj)
            reg.anotar("profesor", p["ID"], p["Profesor"], p["Correo"], "enviado")
            ok += 1
            print(f"  [{i:3d}/{len(pend_prof)}] OK    {p['Profesor']} <{p['Correo']}>")
        except Exception as e:
            fallos += 1
            reg.anotar("profesor", p["ID"], p["Profesor"], p["Correo"], "error", str(e)[:200])
            print(f"  [{i:3d}/{len(pend_prof)}] ERROR {p['Profesor']}: {e}")
        time.sleep(a.pausa)

    print(f"\nEnviando a {len(pend_jefe)} jefes de programa ...")
    for i, j in enumerate(pend_jefe, 1):
        try:
            asunto, html, adj = correo_jefe(j)
            if not os.path.exists(adj):
                raise FileNotFoundError(adj)
            outlook.enviar(j["Correo"].strip(), asunto, html, adj)
            reg.anotar("jefe", j["Correo"], j["Jefe"], j["Correo"], "enviado")
            ok += 1
            print(f"  [{i:2d}/{len(pend_jefe)}] OK    {j['Jefe']} <{j['Correo']}>")
        except Exception as e:
            fallos += 1
            reg.anotar("jefe", j["Correo"], j["Jefe"], j["Correo"], "error", str(e)[:200])
            print(f"  [{i:2d}/{len(pend_jefe)}] ERROR {j['Jefe']}: {e}")
        time.sleep(a.pausa)

    print("\n" + "=" * 66)
    print(f" Enviados: {ok} | Con error: {fallos} | Sin correo: {len(sin_correo)}")
    print(f" Registro: {reg.ruta}")
    print(" Revise «Elementos enviados» y la bandeja por posibles rebotes (correos inexistentes).")
    if fallos:
        print(" Para reintentar solo los fallidos vuelva a ejecutar el script con --omitir-prueba.")


if __name__ == "__main__":
    main()

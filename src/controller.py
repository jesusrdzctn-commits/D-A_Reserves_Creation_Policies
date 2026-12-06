"""RDA Pólizas D&A — controller.py: wires the GUI to the consolidation modules (confirm, run,
summarise in a popup, always re-enable the buttons in a `finally`).
Actions: execute_traspaso (step 1), execute_consolidacion (2), execute_poliza_sap (3: 'PÓLIZA SAP' of every template + ONE batch),
execute_subida_sap (4: opens the upload in SAP, no F8 yet). The processes share no state, except that step 3
hands the batch file(s) it produced to step 4 through the GUI.
"""

import os
from datetime import datetime
from tkinter import filedialog, messagebox

from Comparativos import HOJA_COMPARATIVO_AGRUPADOR, HOJA_COMPARATIVO_BU
from Consolidacion import GRUPOS, HOJA_VARIACIONES, construir_variaciones, resolver_grupo
from Create_Poliza_Batch import MAX_LINEAS_POR_POLIZA, fecha_contable, generar_poliza_batch
from Create_Poliza_SAP import NOMBRES_HOJAS_LAYOUT, generar_poliza_sap
from Reservas_Manuales import previsualizar_pegado, traspasar_templates
from send_emails import (
    MODO_BORRADOR,
    MODO_ENVIAR,
    cargar_destinatarios,
    enviar_correos,
    guardar_destinatarios,
    previsualizar_correos,
    ruta_destinatarios,
)
from Upload_SAP import SOCIEDAD, TIPO_DOC, TRANSACCION, preparar_subida_sap
from utils import claves_mes_actual_y_anterior, etiqueta_mes_es

# How many unmatched concepts to list inside the popup before trimming, so the message box never grows taller than the screen.
MAX_NO_MAPEADOS_EN_POPUP = 8
# Same idea for the files of a split 'Póliza Carga Batch'.
MAX_POLIZAS_EN_POPUP = 6


class ReservasController:
    """Connects the GUI with the two consolidations and the SAP upload."""

    def __init__(self, gui):
        self.gui = gui
        self.gui.on_traspasar  = self.execute_traspaso
        self.gui.on_consolidar = self.execute_consolidacion
        self.gui.on_poliza     = self.execute_poliza_sap
        self.gui.on_subir      = self.execute_subida_sap
        self.gui.on_enviar_correos = self.execute_enviar_correos
        self.gui.on_destinatarios  = self.execute_destinatarios
        # The last 'Variaciones' file built in THIS session (never restored from disk) and whether its e-mails went out.
        self._ultima_variaciones = None
        # Files loaded into SAP in THIS session; kept across step 3 runs so a possible double upload is always warned.
        self._archivos_cargados = set()
        # The step 1 checklist lights a channel from the template FILE NAME (alphabetical order).
        self.gui.configurar_canales(sorted(g["canal"] for g in GRUPOS), self._canal_por_nombre)

    @staticmethod
    def _canal_por_nombre(ruta):
        """Channel a template FILE NAME points at ('ECOMM', 'HD'...), or None; only a hint for the GUI checklist."""
        indice = resolver_grupo(os.path.splitext(os.path.basename(ruta))[0])
        return None if indice is None else GRUPOS[indice]["canal"]

    @staticmethod
    def _claves_o_error(mes):
        """(previous, current) month keys, or None after telling the user the month is invalid."""
        try:
            return claves_mes_actual_y_anterior(mes)
        except ValueError as e:
            messagebox.showerror("Periodo de cierre inválido", str(e))
            return None

    @staticmethod
    def _fecha_archivo(ruta):
        """Last-modified time of a file as 'dd.mm.yyyy hh:mm' ('?' if it cannot be read)."""
        try:
            return datetime.fromtimestamp(os.path.getmtime(ruta)).strftime("%d.%m.%Y %H:%M")
        except OSError:
            return "?"

    # --- Shared runner ---
    def _ejecutar(self, funcion):
        """Run one consolidation -> (True, resumen) | (False, mensaje); touches no buttons or popups."""
        try:
            return True, funcion()

        except (FileNotFoundError, ValueError) as e:
            # Expected, actionable problems: the message already says what to fix.
            return False, str(e)

        except PermissionError:
            return False, (
                "No pude escribir el resultado porque el archivo está abierto "
                "en Excel.\n\nCiérralo y vuelve a intentar."
            )

        except RuntimeError as e:
            # Raised when pywin32 / Excel / SAP GUI are not available, or SAP refuses a step.
            return False, str(e)

        except Exception as e:
            return False, f"Ocurrió un error inesperado:\n\n{e}"

    def _poliza_de_layout(self, ruta, k, total):
        """'PÓLIZA SAP' of template number k of `total`; its status lines carry the (k/total) counter."""
        return self._ejecutar(lambda: generar_poliza_sap(
            ruta, callback_status=lambda m: self.gui.set_status(f"({k}/{total}) {m}"),
        ))

    def _ejecutar_poliza(self, templates, ruta_plantilla, mes=None):
        """Step 3 end to end: 'PÓLIZA SAP' of EVERY template, then ONE 'Póliza Carga Batch' from all of them.
        (True, {'layouts', 'batch', 'batch_error'}) when every layout worked, (False, mensaje) when one did not
        (the batch is not attempted: a policy without that channel would be silently incomplete)."""
        layouts = []
        total = len(templates)
        for i, ruta in enumerate(templates, start=1):
            nombre = os.path.basename(ruta)
            ok, resumen = self._poliza_de_layout(ruta, i, total)
            if not ok:
                hechos = f"\n\n({len(layouts)} template(s) anterior(es) sí quedaron listos en 'Output'.)" if layouts else ""
                return False, f"No se pudo llenar la 'PÓLIZA SAP' de '{nombre}':\n\n{resumen}{hechos}"
            layouts.append(resumen)

        self.gui.set_status("📦 Armando la 'Póliza Carga Batch' de todos los canales...")
        # Each resumen['ruta'] is the processed copy in 'Output': the batch reads them and lands there too.
        ok_batch, payload_batch = self._ejecutar(lambda: generar_poliza_batch(
            [r["ruta"] for r in layouts], ruta_plantilla, callback_status=self.gui.set_status, mes=mes,
        ))
        return True, {
            "layouts":     layouts,
            "batch":       payload_batch if ok_batch else None,
            "batch_error": None if ok_batch else payload_batch,
        }

    def _finalizar(self):
        """Re-enable the buttons and reset the status line if nothing succeeded."""
        self.gui.enable_buttons()
        if "completad" not in self.gui.status_var.get():
            self.gui.set_status("✓ Listo para comenzar")

    # --- PROCESO 1 — pestaña 'Variaciones' ---
    def _revisar_templates(self, ruta_libro, templates, mes):
        """Dry run of the template paste: validates everything, writes nothing, returns (ok, confirmation text | error).
        Runs BEFORE the confirmation so the person sees how many rows are pasted and how many 'Base' rows are replaced."""
        if not templates:
            return True, ""

        self.gui.set_status("🔎 Revisando los templates de Reservas Manuales...")
        ok, plan = self._ejecutar(
            lambda: previsualizar_pegado(ruta_libro, templates, mes)
        )
        if not ok:
            return False, plan
        return True, self._texto_confirmacion_pegado(plan)

    def execute_traspaso(self):
        """Paste the templates into 'Base' of a copy; the pivots are NOT built here."""
        if not self.gui.validate_traspaso():
            return

        ruta_libro = self.gui.get_archivo()
        mes        = self.gui.get_mes()
        templates  = self.gui.get_templates()

        # Buttons stay off for the whole thing, the review included, so a second click cannot start a second run.
        self.gui.disable_buttons()
        try:
            ok, texto_pegado = self._revisar_templates(ruta_libro, templates, mes)
            if not ok:
                self.gui.marcar_paso("traspaso", "error")
                self.gui.set_status("❌ Los templates no pasaron la validación")
                messagebox.showerror("No se puede traspasar", texto_pegado)
                return

            confirm = messagebox.askyesno(
                "Confirmar traspaso",
                f"¿Traspasar los templates a 'Base'?\n\n"
                f"  📄 Archivo : {os.path.basename(ruta_libro)}\n"
                f"{texto_pegado}\n"
                f"Se trabajará sobre una COPIA en la subcarpeta 'Output',\n"
                f"así que el archivo original no se toca."
            )
            if not confirm:
                return

            self.gui.marcar_paso("traspaso", "en_curso")
            ok, payload = self._ejecutar(lambda: traspasar_templates(
                ruta_libro, templates, mes=mes, callback_status=self.gui.set_status,
            ))
            if ok:
                self.gui.marcar_paso("traspaso", "listo")
                # The consolidation must run on the copy holding the pasted rows: point the file field at it.
                self.gui.set_archivo(payload["ruta"])
                self.gui.set_status("✅ ¡Traspaso completado!")
                messagebox.showinfo(
                    "Traspaso completado",
                    f"Archivo generado:\n{payload['ruta']}"
                    f"{self._texto_pegado(payload)}\n\n"
                    f"ℹ️ El campo del archivo ahora apunta a esta copia: el botón\n"
                    f"'Consolidar Variaciones' trabajará sobre ella.",
                )
            else:
                self.gui.marcar_paso("traspaso", "error")
                self.gui.set_status("❌ Error en el traspaso")
                messagebox.showerror("Error en el traspaso", payload)
        finally:
            self._finalizar()

    def execute_consolidacion(self):
        if not self.gui.validate_variaciones():
            return

        ruta_libro = self.gui.get_archivo()
        mes        = self.gui.get_mes()
        anterior, actual = claves_mes_actual_y_anterior(mes)

        # The layouts of card 1 feed the 'Cifra Control' only (read-only here; the paste itself is step 1).
        layouts = self.gui.get_templates()
        if layouts:
            linea_control = f"  🚦 Cifra Control: Σ RESERVA ($) de {len(layouts)} layout(s) vs Σ Grand Total\n"
        else:
            linea_control = ("  🚦 Cifra Control: sin layouts en la tarjeta 1 saldrá 'n/d'\n"
                             "               (agrégalos allá si quieres el semáforo)\n")

        confirm = messagebox.askyesno(
            "Confirmar consolidación",
            f"¿Generar la pestaña '{HOJA_VARIACIONES}'?\n\n"
            f"  📄 Archivo : {os.path.basename(ruta_libro)}\n"
            f"  📅 Compara : {anterior} vs {actual}\n"
            f"               ({etiqueta_mes_es(anterior)} vs {etiqueta_mes_es(actual)})\n"
            f"  📊 Además  : '{HOJA_COMPARATIVO_BU}' y\n"
            f"               '{HOJA_COMPARATIVO_AGRUPADOR}'\n"
            f"               (tablas dinámicas: año pasado arriba, año actual abajo)\n"
            f"{linea_control}\n"
            f"Se trabajará sobre una COPIA en la subcarpeta 'Output',\n"
            f"así que el archivo original no se toca."
        )
        if not confirm:
            return

        self.gui.disable_buttons()
        try:
            self.gui.marcar_paso("consolidacion", "en_curso")
            ok, payload = self._ejecutar(lambda: construir_variaciones(
                ruta_libro, mes=mes, callback_status=self.gui.set_status,
                layouts_control=layouts or None,
            ))
            if ok:
                self.gui.marcar_paso("consolidacion", "listo")
                self._ultima_variaciones = {
                    "ruta": payload["ruta"], "cifra": payload.get("cifra_control"), "enviado": False,
                }
                self.gui.set_status("✅ ¡Consolidación completada!")
                messagebox.showinfo(
                    "Consolidación completada",
                    self._texto_variaciones(payload)
                    + "\n\n✉️ Cuando la revises, 'Enviar variaciones por correo' las manda a cada stakeholder.",
                )
            else:
                self.gui.marcar_paso("consolidacion", "error")
                self.gui.set_status("❌ Error en la consolidación")
                messagebox.showerror("Error en la consolidación", payload)
        finally:
            self._finalizar()

    # --- PROCESO 2 (cont.) — correos de variaciones ---
    def execute_destinatarios(self):
        """Recipients window: the addresses are saved per user, outside the project (see send_emails.ruta_destinatarios)."""
        try:
            actuales = cargar_destinatarios()
        except ValueError as e:
            messagebox.showwarning(
                "Destinatarios guardados dañados",
                f"{e}\n\nPuedes capturarlos de nuevo: al guardar se reemplaza ese archivo.",
            )
            actuales = {}

        guardados = self.gui.editar_destinatarios(
            [(g["canal"], g["titulo"]) for g in GRUPOS], actuales, guardar_destinatarios,
            ubicacion=ruta_destinatarios(),
        )
        if guardados is not None:
            con_correo = sum(1 for v in guardados.values() if v["para"])
            self.gui.set_status(f"✅ Destinatarios guardados ({con_correo} de {len(GRUPOS)} canales con correo)")

    @staticmethod
    def _texto_confirmacion_correos(ruta, bloques, correos, omitidos, cifra):
        """Confirmation box of the e-mails: who gets what, who is skipped, and whether the control figure matches."""
        bloque = next(iter(bloques.values()))
        lineas = "\n".join(
            f"     • {c['titulo']:<16} → {'; '.join(c['para'])}" + (f"  (+{len(c['cc'])} CC)" if c["cc"] else "")
            for c in correos
        )
        texto = (
            f"¿Mandar las variaciones a los stakeholders?\n\n"
            f"  📄 Archivo : {os.path.basename(ruta)}\n"
            f"  📅 Compara : {bloque['mes_anterior']} vs {bloque['mes_actual']}\n"
            f"  ✉️ Correos ({len(correos)}):\n{lineas}\n"
        )
        if omitidos:
            texto += "\n  ⚠️ Sin correo: " + "; ".join(f"{c} ({m})" for c, m in omitidos) + "\n"
        if cifra and cifra.get("cuadra") is False:
            texto += (f"\n  🔴 La Cifra Control NO cuadra (Var {cifra['var']:,.2f}): "
                      f"revisa antes de mandar números a los canales.\n")
        elif cifra and cifra.get("cuadra") is None:
            texto += "\n  🟡 La Cifra Control quedó sin dato (n/d).\n"
        return texto + (
            "\n  Sí = ENVIAR ahora\n"
            "  No = guardar como BORRADORES en Outlook, para revisarlos y mandarlos tú\n"
            "  Cancelar = no hacer nada"
        )

    def execute_enviar_correos(self):
        ultima = self._ultima_variaciones
        if ultima and os.path.exists(ultima["ruta"]):
            ruta, cifra = ultima["ruta"], ultima["cifra"]
        else:
            ultima, cifra = None, None
            ruta = filedialog.askopenfilename(
                title="Archivo con la pestaña 'Variaciones'",
                filetypes=[("Libros de Excel", "*.xlsx *.xlsm"), ("Todos los archivos", "*.*")],
            )
            if not ruta:
                return

        try:
            destinatarios = cargar_destinatarios()
        except ValueError as e:
            messagebox.showerror("Destinatarios", str(e))
            return

        ok, previa = self._ejecutar(lambda: previsualizar_correos(ruta, destinatarios))
        if not ok:
            messagebox.showerror("No se pueden preparar los correos", previa)
            return
        bloques, correos, omitidos = previa
        if not correos:
            detalle = "\n".join(f"  • {c}: {m}" for c, m in omitidos)
            messagebox.showwarning(
                "Sin destinatarios",
                f"No hay ningún correo que mandar:\n{detalle}\n\nCaptura los correos con '👥 Destinatarios'.",
            )
            return

        decision = messagebox.askyesnocancel(
            "Enviar variaciones",
            self._texto_confirmacion_correos(ruta, bloques, correos, omitidos, cifra),
        )
        if decision is None:
            return
        modo = MODO_ENVIAR if decision else MODO_BORRADOR

        # A second click on 'Sí' would e-mail every stakeholder twice.
        if modo == MODO_ENVIAR and ultima and ultima["enviado"]:
            if not messagebox.askyesno(
                "Ya se enviaron",
                "Los correos de este archivo ya se enviaron en esta sesión.\n\n¿Enviarlos OTRA VEZ?",
                default="no",
            ):
                return

        self.gui.disable_buttons()
        try:
            ok, payload = self._ejecutar(lambda: enviar_correos(
                ruta, destinatarios, modo=modo, callback_status=self.gui.set_status,
            ))
            if not ok:
                self.gui.set_status("❌ No se enviaron los correos")
                messagebox.showerror("Error con los correos", payload)
                return

            if modo == MODO_ENVIAR and ultima and any(r["estado"] == "enviado" for r in payload["resultados"]):
                ultima["enviado"] = True
            con_error = [r for r in payload["resultados"] if r["estado"] == "error"]
            self.gui.set_status(
                "✅ Correos completados" if not con_error else "⚠️ Correos completados con errores"
            )
            mostrar = messagebox.showwarning if con_error else messagebox.showinfo
            mostrar("Correos", self._texto_correos(payload))
        finally:
            self._finalizar()

    @staticmethod
    def _texto_correos(resumen):
        """Result popup of the e-mails: one line per channel, errors spelled out."""
        iconos = {"enviado": "✅ enviado", "borrador": "📝 borrador", "error": "❌ error"}
        texto = ("Correos ENVIADOS:" if resumen["modo"] == MODO_ENVIAR
                 else "Borradores guardados en Outlook (revísalos y envíalos tú):") + "\n"
        texto += "\n".join(
            f"  • {r['titulo']:<16} {iconos[r['estado']]}" + (f": {r['detalle']}" if r["estado"] == "error" else "")
            for r in resumen["resultados"]
        )
        if resumen["omitidos"]:
            texto += "\n\n⚠️ Sin correo: " + "; ".join(f"{c} ({m})" for c, m in resumen["omitidos"])
        return texto

    # --- PROCESO 2 — sección 'PÓLIZA SAP' ---
    @staticmethod
    def _canales_de_templates(templates):
        """([(template name, channel hint or None)], {channel: [names]} for any channel hinted twice, [channels not hinted]).
        Hints come from the FILE NAMES only; the batch step reads the real channel from the tab titles too.
        A list, not a dict: two templates may share a name when they live in different folders."""
        pistas = [(os.path.basename(r), ReservasController._canal_por_nombre(r)) for r in templates]
        por_canal = {}
        for nombre, canal in pistas:
            if canal:
                por_canal.setdefault(canal, []).append(nombre)
        repetidos = {c: ns for c, ns in por_canal.items() if len(ns) > 1}
        faltantes = [g["canal"] for g in GRUPOS if g["canal"] not in por_canal]
        return pistas, repetidos, faltantes

    def execute_poliza_sap(self):
        if not self.gui.validate_poliza():
            return

        templates      = self.gui.get_templates()
        ruta_plantilla = self.gui.get_archivo_batch()
        mes            = self.gui.get_mes()
        claves         = self._claves_o_error(mes)
        if claves is None:
            return
        actual = claves[1]

        pistas, repetidos, faltantes = self._canales_de_templates(templates)
        if repetidos:
            detalle = "\n".join(f"  • {canal}: {', '.join(ns)}" for canal, ns in repetidos.items())
            messagebox.showerror(
                "Canal repetido",
                f"Hay más de un template del mismo canal (la póliza lleva uno por canal):\n\n{detalle}\n\n"
                f"Quita el que sobre en la tarjeta 1.",
            )
            return

        lista = "\n".join(f"     • {n}  →  {c or 'canal por su título'}" for n, c in pistas)
        # Warn, never block: a month without one channel is legitimate. Only claimed when every name gave its channel.
        falta = ""
        if faltantes and all(c for _, c in pistas):
            falta = f"\n⚠️ Sin template de: {', '.join(faltantes)}. La póliza saldrá SIN esos canales.\n"

        # A new run offers every row to step 4 again: say so when files already went into SAP.
        aviso_cargadas = ""
        if self._archivos_cargados:
            aviso_cargadas = (f"\n⚠️ En esta sesión ya cargaste en SAP {len(self._archivos_cargados)} archivo(s): si "
                              f"ejecutaste (F8) alguno de este mismo cierre, subir los nuevos duplicaría renglones.\n")

        confirm = messagebox.askyesno(
            "Confirmar póliza SAP",
            f"¿Llenar 'PÓLIZA SAP' en los templates y armar la Póliza Carga Batch?\n\n"
            f"  📄 Templates ({len(templates)}):\n{lista}\n"
            f"  📑 Pestañas: {' + '.join(NOMBRES_HOJAS_LAYOUT)}\n"
            f"  🚫 Se dejan fuera los renglones con RESERVA ($) en 0, en blanco o en '-'\n"
            f"  📦 Plantilla: {os.path.basename(ruta_plantilla)}\n"
            f"  ✂️ Si pasa de {MAX_LINEAS_POR_POLIZA:,} líneas se divide en varios archivos "
            f"(cargo y abono con los mismos renglones)\n"
            f"  📊 Incluye la hoja 'Validación - Cifras Control' (2 tablas dinámicas)\n"
            f"  📅 Cierre   : {actual} ({etiqueta_mes_es(actual)})\n"
            f"     Posting Date {fecha_contable(mes)}, Period {int(actual[1:3])}\n"
            f"{falta}{aviso_cargadas}\n"
            f"Se abrirá Excel en segundo plano y se trabajará sobre COPIAS\n"
            f"en la subcarpeta 'Output'. Los originales no se tocan."
        )
        if not confirm:
            return

        # A new run replaces the batch files step 4 would upload: disarm it until this run succeeds.
        self.gui.set_archivos_subida(None)
        self.gui.marcar_paso("subida", "pendiente")

        self.gui.disable_buttons()
        try:
            self.gui.marcar_paso("poliza", "en_curso")
            ok, payload = self._ejecutar_poliza(templates, ruta_plantilla, mes)
            if ok and not payload["batch_error"]:
                self.gui.marcar_paso("poliza", "listo")
                # Step 4 uploads exactly the files this run produced, in order.
                self.gui.set_archivos_subida(payload["batch"]["rutas"])
                self.gui.set_status("✅ ¡Póliza SAP completada!")
                messagebox.showinfo(
                    "Póliza SAP completada", self._texto_poliza(payload)
                )
            elif ok:
                # The layouts are done and saved; only the batch step failed.
                self.gui.marcar_paso("poliza", "parcial")
                self.gui.set_status(
                    "⚠️ Póliza SAP completada, pero la Póliza Carga Batch falló"
                )
                messagebox.showwarning(
                    "Póliza SAP completada a medias", self._texto_poliza(payload)
                )
            else:
                self.gui.marcar_paso("poliza", "error")
                self.gui.set_status("❌ Error generando la póliza SAP")
                messagebox.showerror("Error generando la póliza SAP", payload)
        finally:
            self._finalizar()

    # --- PROCESO 3 — subida a SAP ---
    @staticmethod
    def _siguiente_poliza(total, cargadas):
        """Position of the file step 4 should load now (None = do nothing). With several files it first asks about F8:
        opening the transaction again throws away a screen that was not executed."""
        if total == 1 or cargadas == 0:
            return 0
        siguiente = f"se carga la {cargadas + 1}" if cargadas < total else "ya no queda ninguna pendiente"
        ejecutada = messagebox.askyesnocancel(
            "¿Ya ejecutaste la anterior?",
            f"¿Ya ejecutaste (F8) en SAP la póliza {cargadas} de {total}?\n\n"
            f"  • Sí       : {siguiente}.\n"
            f"  • No       : se vuelve a cargar la {cargadas}.\n"
            f"  • Cancelar : no se hace nada.\n\n"
            f"Al abrir otra vez la transacción se pierde lo que no hayas ejecutado.",
            icon="warning", default="cancel",
        )
        if ejecutada is None:
            return None
        if not ejecutada:
            return cargadas - 1
        if cargadas < total:
            return cargadas
        reiniciar = messagebox.askyesno(
            "Pólizas ya cargadas",
            f"Ya cargaste las {total} pólizas.\n\n¿Empezar otra vez desde la 1? Si ya las ejecutaste, "
            f"los renglones se duplicarían.",
            icon="warning", default="no",
        )
        return 0 if reiniciar else None

    def execute_subida_sap(self):
        if not self.gui.validate_subida():
            return

        rutas, cargadas = self.gui.get_archivos_subida(), self.gui.get_indice_subida()
        total = len(rutas)
        posicion = self._siguiente_poliza(total, cargadas)
        if posicion is None:
            return
        ruta = rutas[posicion]
        if not self.gui.validate_subida(ruta):
            return

        parte = f"  🔢 Póliza   : {posicion + 1} de {total}\n" if total > 1 else ""
        repetida = ""
        if ruta in self._archivos_cargados:
            repetida = ("⚠️ En esta sesión ya cargaste en SAP un archivo con este nombre: si lo ejecutaste (F8) "
                        "con estos mismos renglones, subirlo otra vez los duplicaría.\n\n")
        confirm = messagebox.askyesno(
            "Confirmar subida a SAP",
            f"¿Cargar la Póliza Carga Batch en SAP?\n\n"
            f"{repetida}{parte}"
            f"  📦 Archivo  : {os.path.basename(ruta)}\n"
            f"  🕒 Generado : {self._fecha_archivo(ruta)}\n"
            f"  📁 Carpeta  : {os.path.dirname(ruta)}\n"
            f"  🖥️  SAP      : transacción {TRANSACCION}\n"
            f"  🏢 Sociedad : {SOCIEDAD} · clase de documento {TIPO_DOC}\n\n"
            f"Se usa tu sesión de SAP abierta. Por ahora se detiene antes de\n"
            f"ejecutar (F8): la revisas y la ejecutas tú en SAP."
        )
        if not confirm:
            return

        self.gui.disable_buttons()
        try:
            self.gui.marcar_paso("subida", "en_curso")
            ok, payload = self._ejecutar(lambda: preparar_subida_sap(
                ruta, callback_status=self.gui.set_status,
            ))
            if ok:
                # The queue only moves after a load that worked: a failed attempt must not forget what is in SAP.
                self._archivos_cargados.add(ruta)
                self.gui.set_indice_subida(posicion + 1)
                # Without F8 nothing is posted yet, so the step stays 'A medias' until the last file really executes.
                completo = payload["ejecutado"] and posicion + 1 == total
                self.gui.marcar_paso("subida", "listo" if completo else "parcial")
                cual = f" (póliza {posicion + 1} de {total})" if total > 1 else ""
                self.gui.set_status(
                    f"✅ ¡Subida a SAP completada!{cual}" if payload["ejecutado"]
                    else f"⚠️ Preparación en SAP completada{cual}: falta ejecutar (F8)"
                )
                messagebox.showinfo("Subida a SAP", self._texto_subida(payload, posicion + 1, total))
            else:
                self.gui.marcar_paso("subida", "error")
                self.gui.set_status("❌ Error preparando la subida a SAP")
                messagebox.showerror(
                    "Error en la subida a SAP",
                    f"{payload}\n\n⚠️ Antes de reintentar: si llegaste a ejecutar (F8) este archivo en SAP, "
                    f"no lo vuelvas a subir (duplicaría renglones).",
                )
        finally:
            self._finalizar()

    # --- Summary popups ---
    @staticmethod
    def _texto_variaciones(resumen):
        """Build the 'Variaciones' popup text."""
        bloques = "\n".join(
            f"     • {titulo}: {n} concepto(s)"
            for titulo, n in resumen["conceptos_por_bloque"].items()
        )

        texto = (
            f"Archivo generado:\n{resumen['ruta']}\n\n"
            f"  • Meses comparados : {resumen['mes_anterior']} vs {resumen['mes_actual']}\n"
            f"  • Filas leídas     : {resumen['filas_base']:,}\n"
            f"  • Matrices         : {resumen['bloques']}\n"
            f"{bloques}\n"
            f"  • Σ {resumen['mes_anterior']}        : {resumen['total_anterior']:,.2f}\n"
            f"  • Σ {resumen['mes_actual']}        : {resumen['total_actual']:,.2f}"
        )

        texto += ReservasController._texto_cifra_control(resumen.get("cifra_control"))
        texto += ReservasController._texto_pegado(resumen.get("pegado"))
        texto += ReservasController._texto_comparativos(resumen)

        no_mapeados = resumen.get("conceptos_no_mapeados") or []
        if no_mapeados:
            mostrados = no_mapeados[:MAX_NO_MAPEADOS_EN_POPUP]
            resto = len(no_mapeados) - len(mostrados)
            texto += (
                f"\n\n⚠️ {len(no_mapeados)} valor(es) de 'Agrupador' no empataron "
                f"con el catálogo de conceptos.\n"
                f"Salieron como renglón propio al final de su matriz, con su "
                f"nombre original (los totales sí cuadran):\n"
                + "\n".join(f"     • {c}" for c in mostrados)
                + (f"\n     • ...y {resto} más" if resto > 0 else "")
            )

        sin_bloque = resumen.get("canales_sin_bloque") or []
        if sin_bloque:
            mostrados = sin_bloque[:MAX_NO_MAPEADOS_EN_POPUP]
            resto = len(sin_bloque) - len(mostrados)
            texto += (
                f"\n\n⚠️ Canal(es) de la Base sin matriz asignada "
                f"({resumen['mes_anterior']} y {resumen['mes_actual']}):\n"
                + "\n".join(f"     • {c}" for c in mostrados)
                + (f"\n     • ...y {resto} más" if resto > 0 else "")
                + "\nSus importes NO aparecen en ninguna matriz."
            )

        return texto

    @staticmethod
    def _desglose_hojas(hojas):
        """'Manuales 2 + Rentas 1': rows taken from each tab of a template."""
        return " + ".join(f"{h['etiqueta']} {h['filas']}" for h in hojas)

    @staticmethod
    def _texto_confirmacion_pegado(plan):
        """Template half of the confirmation box: what will be pasted and what it will REPLACE (from a dry-run plan)."""
        lineas = "\n".join(
            f"     • {a['canal']:<11} {len(a['filas']):>4} fila(s)  Σ {a['total']:>16,.2f}"
            f"   [{ReservasController._desglose_hojas(a['hojas'])}]   ({a['nombre']})"
            for a in plan["archivos"]
        )
        texto = (
            f"\n  📥 Se pegarán en 'Base' ({plan['mes']}):\n{lineas}\n"
            f"     Total: {len(plan['filas_nuevas']):,} fila(s)  Σ {plan['total_nuevo']:,.2f}\n"
        )

        if plan["filas_a_reemplazar"]:
            por_canal = ", ".join(
                f"{canal} {n}" for canal, n in plan["reemplazo_por_canal"].items() if n
            )
            texto += (
                f"\n  ♻️  Se REEMPLAZARÁN {len(plan['filas_a_reemplazar']):,} fila(s) que ya "
                f"están en 'Base'\n"
                f"     para {plan['mes']} y esos mismos canales (Σ {plan['total_reemplazado']:,.2f}):\n"
                f"     {por_canal}\n"
            )
        else:
            texto += (
                f"\n  ✅ 'Base' todavía no tiene {plan['mes']} de estos canales: "
                f"no se reemplaza nada.\n"
            )

        for aviso in plan["advertencias"]:
            texto += f"  ⚠️ {aviso}\n"
        return texto

    @staticmethod
    def _texto_pegado(pegado):
        """The 'templates pasted' section of the result popup ('' if none)."""
        if not pegado:
            return ""

        lineas = "\n".join(
            f"     • {a['canal']}: {a['filas']:,} fila(s), Σ {a['total']:,.2f}"
            f"   [{ReservasController._desglose_hojas(a['hojas'])}]"
            for a in pegado["archivos"]
        )
        texto = (
            f"\n\n📥 Templates pegados en 'Base' ({pegado['mes']}):\n{lineas}\n"
            f"  • Filas pegadas     : {pegado['filas_pegadas']:,} "
            f"(filas {pegado['fila_inicio']}–{pegado['fila_fin']}), "
            f"Σ {pegado['total_pegado']:,.2f}\n"
            f"  • Filas reemplazadas: {pegado['filas_reemplazadas']:,}"
        )
        if pegado["filas_reemplazadas"]:
            texto += f" (Σ {pegado['total_reemplazado']:,.2f})"
        if pegado.get("verificado"):
            texto += "\n  ✅ Verificado: lo pegado coincide con los templates, celda por celda."
        for aviso in pegado["advertencias"]:
            texto += f"\n  ⚠️ {aviso}"
        return texto

    @staticmethod
    def _texto_cifra_control(control):
        """'Cifra Control' part of the popup: 🟢 cuadra, 🔴 per-channel detail, 🟡 no layouts (n/d)."""
        if not control:
            return ""
        if control["cuadra"] is None:
            return f"\n\n🟡 Cifra Control: n/d — {control['motivo']}"

        texto = (
            f"\n\n{'🟢' if control['cuadra'] else '🔴'} Cifra Control:\n"
            f"  • Monto Layouts : {control['layouts']:,.2f}\n"
            f"  • Monto RDA     : {control['rda']:,.2f}\n"
            f"  • Var           : {control['var']:,.2f}"
        )
        if not control["cuadra"]:
            for canal in control["por_canal"]:
                if canal["var"]:
                    layouts = "sin layout" if canal["layouts"] is None else f"{canal['layouts']:,.2f}"
                    texto += f"\n     ⚠️ {canal['canal']}: {layouts} vs RDA {canal['rda']:,.2f} (Var {canal['var']:,.2f})"
        return texto

    @staticmethod
    def _texto_comparativos(resumen):
        """PivotTable half of the 'Variaciones' popup: built, skipped on purpose, or failed.
        A failure is not an error dialog (the sheet is already saved) but must not be silent either."""
        error = resumen.get("comparativos_error")
        if error:
            return (
                f"\n\n⚠️ Las tablas dinámicas comparativas NO se crearon:\n"
                f"{error}\n"
                f"La pestaña 'Variaciones' sí quedó lista en el archivo de arriba.\n"
                f"(Ese paso necesita Excel instalado y el archivo cerrado.)"
            )

        comparativos = resumen.get("comparativos")
        if not comparativos:
            return ""

        lineas = []
        for tabla in comparativos["tablas"]:
            if tabla["tabla"] is None:
                lineas.append(
                    f"     • {tabla['hoja']} — {tabla['anio']}: sin movimientos"
                )
            else:
                meses = tabla["meses"]
                total = tabla["total"]
                lineas.append(
                    f"     • {tabla['hoja']} — {tabla['anio']}: "
                    f"{len(meses)} mes(es) ({meses[0]}–{meses[-1]})"
                    + (f", Σ {total:,.2f}" if total is not None else "")
                )

        texto = (
            f"\n\n📊 Tablas dinámicas creadas "
            f"({comparativos['anio_anterior']} arriba / "
            f"{comparativos['anio_actual']} abajo):\n"
            + "\n".join(lineas)
        )

        for resumen_analisis in comparativos.get("analisis") or []:
            texto += (
                f"\n     ➕ '{resumen_analisis['hoja']}': filas %, B/W, % VS YAGO e INDEX de "
                f"{resumen_analisis['elementos']} valor(es) de '{resumen_analisis['campo']}' (agrupadas) y colores por Q"
            )

        for aviso in comparativos.get("advertencias") or []:
            texto += f"\n     ⚠️ {aviso}"

        return texto

    @staticmethod
    def _texto_poliza(payload):
        """Build the step 3 popup text. The #N/A warning is the important half: those rows go up to SAP,
        so an unknown account, cost centre or description in 'Catalogo' must be fixed BEFORE the upload."""
        layouts = payload["layouts"]
        lineas = []
        for lay in layouts:
            o = lay.get("omitidas") or {}
            fuera = sum(o.values())
            lineas.append(
                f"     • {os.path.basename(lay['ruta'])}: {lay['filas']:,} renglón(es), "
                f"Σ {lay['columna_control']} {lay['total_control']:,.2f}"
                + (f" · {fuera:,} sin importe" if fuera else "")
            )

        texto = (
            f"'PÓLIZA SAP' llenada en {len(layouts)} template(s) (copias en 'Output'):\n"
            + "\n".join(lineas) + "\n"
        )

        errores = [(os.path.basename(lay["ruta"]), e) for lay in layouts for e in lay.get("errores") or []]
        if errores:
            total = sum(lay.get("total_errores", 0) for lay in layouts)
            texto += (
                f"\n\n⚠️ {total} celda(s) con error en los "
                f"VLOOKUP — hay que corregirlas ANTES de subir a SAP:\n"
            )
            for archivo, e in errores:
                celdas = ", ".join(f"{c['celda']} {c['error']}" for c in e["celdas"])
                resto = e["total"] - len(e["celdas"])
                texto += (
                    f"     • {archivo} — {e['hoja']} — {e['columna']} ({e['titulo']}): "
                    f"{e['total']} error(es)\n"
                    f"       {celdas}"
                    + (f", ...y {resto} más" if resto > 0 else "")
                    + "\n"
                )
            texto += (
                "\nNormalmente significa que el valor no existe en la pestaña "
                "'Catalogo'."
            )
        else:
            texto += "\n\n✅ Sin errores: todos los VLOOKUP empataron."

        avisos = [(os.path.basename(lay["ruta"]), a) for lay in layouts for a in lay.get("advertencias") or []]
        if avisos:
            texto += "\n\nℹ️ Avisos:\n" + "\n".join(f"     • {archivo}: {a}" for archivo, a in avisos)

        texto += ReservasController._texto_batch(payload)

        return texto

    @staticmethod
    def _texto_naranjas(batch):
        """Fixed fields and credit-block accounts the batch step filled, for the popup."""
        n = batch["naranjas"]
        cuentas = ", ".join(f"{cuenta} × {total:,}" for cuenta, total in batch["cuentas_credito"].items())
        return (
            f"  • Fechas / Period  : {n['Posting Date']} / {n['Period']}\n"
            f"  • Reference        : {n['Reference']}\n"
            f"  • Fijos            : Seq {n['Document Sequence #']} · {n['Posting Company Code']} · "
            f"{n['Currency']} · {n['Document Type']} · {n['Document Header']}\n"
            f"  • GL Account crédito: {cuentas or '(ninguna celda vacía)'}"
        )

    @staticmethod
    def _texto_partes(polizas):
        """One entry per file of a split policy (trimmed so the popup never grows taller than the screen)."""
        lineas = []
        for p in polizas[:MAX_POLIZAS_EN_POPUP]:
            lineas.append(
                f"  📄 {os.path.basename(p['ruta'])}\n"
                f"       {p['lineas']:,} líneas ({p['filas']:,} cargo + {p['filas']:,} abono) · "
                f"Debit {p['total_debito']:,.2f} · Credit {p['total_credito']:,.2f}"
            )
        if len(polizas) > MAX_POLIZAS_EN_POPUP:
            lineas.append(f"  ...y {len(polizas) - MAX_POLIZAS_EN_POPUP} archivo(s) más en la misma carpeta.")
        return "\n".join(lineas) + "\n  👉 En el paso 4 se cargan en SAP una por una."

    @staticmethod
    def _texto_batch(payload):
        """'Póliza Carga Batch' half of the popup: produced (with its warnings) or not.
        Not producing it is no error dialog (the layouts are already saved) but must not be silent."""
        error = payload.get("batch_error")
        if error:
            return (
                f"\n\n❌ La Póliza Carga Batch NO se generó:\n\n{error}\n\n"
                f"La 'PÓLIZA SAP' de los templates sí quedó lista en los archivos de arriba."
            )

        batch = payload.get("batch")
        if not batch:
            return ""

        polizas = batch["polizas"]
        varias = len(polizas) > 1
        por_canal = {}
        for h in batch["hojas_origen"]:
            por_canal[h["canal"]] = por_canal.get(h["canal"], 0) + h["filas"]
        origen = " · ".join(f"{canal} {filas:,}" for canal, filas in por_canal.items())
        o = batch["omitidas"]
        fuera = (f"{o['total']:,} sin importe fuera ({o['cero']:,} en 0, {o['blanco']:,} en blanco, "
                 f"{o['guion']:,} con '-', {o['redondeo']:,} por redondeo)")

        if varias:
            encabezado = (f"📦 Póliza Carga Batch generada en {len(polizas)} archivos (todos los canales, máximo "
                          f"{batch['max_lineas']:,} líneas cada uno), en:\n{os.path.dirname(polizas[0]['ruta'])}")
            bloques = ""
        else:
            encabezado = f"📦 Póliza Carga Batch generada (una sola, todos los canales):\n{polizas[0]['ruta']}"
            d_ini, d_fin = polizas[0]["bloque_debito"]
            c_ini, c_fin = polizas[0]["bloque_credito"]
            bloques = (f"  • Bloque débito    : filas {d_ini}–{d_fin} ({batch['filas_origen']:,})\n"
                       f"  • Bloque crédito   : filas {c_ini}–{c_fin} ({batch['filas_origen']:,})\n")

        texto = (
            f"\n\n{encabezado}\n\n"
            f"  • Pestaña          : {batch['hoja']}\n"
            f"  • Canales / filas  : {origen}\n"
            f"  • Renglones        : {batch['filas_leidas']:,} leídos → {batch['filas_origen']:,} en la póliza; {fuera}\n"
            f"{bloques}"
            f"  • Σ Debit Amount   : {batch['total_debito']:,.2f}\n"
            f"  • Σ Credit Amount  : {batch['total_credito']:,.2f}\n"
            f"{ReservasController._texto_naranjas(batch)}\n"
        )
        if varias:
            texto += ReservasController._texto_partes(polizas) + "\n"
        texto += "  ✅ Verificado: lo pegado y los campos fijos se leyeron de vuelta y coinciden."

        con_cifras = [p["cifras_control"] for p in polizas if p["cifras_control"]]
        if con_cifras:
            donde = f" en {len(con_cifras)} de {len(polizas)} archivos" if varias else ""
            texto += (
                f"\n  📊 '{con_cifras[0]['hoja']}'{donde}: {len(con_cifras[0]['pivotes'])} tablas dinámicas, "
                f"leídas de vuelta y cuadradas con la póliza."
            )

        advertencias = batch.get("advertencias") or []
        if advertencias:
            texto += "\n\n⚠️ Revisa antes de subir a SAP:\n" + "\n".join(
                f"     • {a}" for a in advertencias
            )

        return texto

    @staticmethod
    def _texto_subida(resumen, numero=1, total=1):
        """Popup text of the SAP upload: what was loaded and, while F8 is not sent, that nothing is posted yet."""
        texto = (
            f"La transacción {resumen['transaccion']} quedó abierta en SAP con el archivo cargado:\n"
            f"{resumen['ruta']}\n\n"
            f"  • Sociedad / clase : {resumen['sociedad']} / {resumen['clase_documento']}\n"
            f"  • Opción           : procesar"
        )
        if resumen.get("aviso_sap"):
            texto += f"\n  • Mensaje de SAP   : {resumen['aviso_sap']}"
        if not resumen["ejecutado"]:
            texto += (
                "\n\n⚠️ Todavía NO se ejecutó (F8): revisa la pantalla en SAP y ejecútala tú. "
                "Hasta entonces no se ha subido nada."
            )
        if total > 1:
            texto += f"\n\n🔢 Esta fue la póliza {numero} de {total}."
            if numero < total:
                texto += (f" Ejecútala (F8) y DESPUÉS vuelve a presionar 'Subir a SAP' para cargar la {numero + 1}.")
        return texto

import argparse
import os
import re
import smtplib
from email.message import EmailMessage
from pathlib import Path
from typing import Optional, Tuple, List

from dotenv import load_dotenv
from openpyxl import load_workbook


def find_excel_file(explicit_path: Optional[str] = None) -> Path:
	if explicit_path:
		p = Path(explicit_path)
		if not p.exists() or p.suffix.lower() != ".xlsx":
			raise FileNotFoundError(f"No se encontró el archivo .xlsx en la ruta indicada: {explicit_path}")
		return p

	# Buscar el primer .xlsx en el directorio actual (ignorando archivos temporales ~)$
	cwd = Path.cwd()
	for f in sorted(cwd.glob("*.xlsx")):
		if not f.name.startswith("~$"):
			return f
	raise FileNotFoundError("No se encontró ningún archivo .xlsx en la carpeta actual.")


def parse_alumno_nombre(alumno: str) -> Tuple[str, str]:
	# Esperado: "Apellido, Nombres" -> devolvemos (nombres, apellido)
	if not alumno:
		return ("", "")
	partes = [s.strip() for s in str(alumno).split(",")]
	if len(partes) >= 2:
		apellido = partes[0]
		nombres = ",".join(partes[1:]).strip()
		return (nombres, apellido)
	# Si no cumple el formato, devolvemos todo como nombres
	return (str(alumno).strip(), "")


def validar_email(email: str) -> bool:
	if not email:
		return False
	# Validación básica de email
	patron = r"^[^@\s]+@[^@\s]+\.[^@\s]+$"
	return re.match(patron, str(email).strip()) is not None


def cargar_env() -> dict:
	load_dotenv()
	cfg = {
		"SENDER_EMAIL": os.getenv("SENDER_EMAIL", "").strip(),
		"SENDER_PASSWORD": os.getenv("SENDER_PASSWORD", ""),
		"MATERIA": os.getenv("MATERIA", "").strip(),
		"SMTP_SERVER": os.getenv("SMTP_SERVER", "smtp.gmail.com").strip(),
		"SMTP_PORT": int(os.getenv("SMTP_PORT", "587")),
		"ASUNTO": os.getenv("ASUNTO", "Recordatorio de actividades pendientes"),
	}
	faltantes = [k for k in ("SENDER_EMAIL", "SENDER_PASSWORD", "MATERIA") if not cfg[k]]
	if faltantes:
		falt_str = ", ".join(faltantes)
		raise RuntimeError(
			f"Faltan variables en .env: {falt_str}. Editá el archivo .env y completá los datos."
		)
	return cfg


def leer_planilla(path: Path) -> List[Tuple[str, str, int]]:
	wb = load_workbook(filename=str(path), data_only=True)
	ws = wb.active

	# Identificar encabezados
	headers = {}
	for col in range(1, ws.max_column + 1):
		val = ws.cell(row=1, column=col).value
		if val is None:
			continue
		key = str(val).strip().lower()
		headers[key] = col

	# Buscar columnas por palabras clave
	def col_for(*candidatos: str) -> Optional[int]:
		for k, c in headers.items():
			for cand in candidatos:
				if cand in k:
					return c
		return None

	col_alumno = col_for("alumno")
	col_email = col_for("email")
	col_pend = col_for("pendiente")

	if not all([col_alumno, col_email, col_pend]):
		raise ValueError(
			"La planilla debe contener columnas que incluyan 'Alumno', 'Email' y 'Pendientes' en el encabezado."
		)

	filas = []
	for row in range(2, ws.max_row + 1):
		alumno = ws.cell(row=row, column=col_alumno).value
		email = ws.cell(row=row, column=col_email).value
		pendientes = ws.cell(row=row, column=col_pend).value

		if alumno is None and email is None and pendientes is None:
			continue

		try:
			pend_int = int(pendientes) if pendientes is not None else 0
		except Exception:
			pend_int = 0

		filas.append((str(alumno) if alumno is not None else "", str(email) if email is not None else "", pend_int))
	return filas


def construir_mensaje_texto(nombres: str, apellido: str, pendientes: int, materia: str) -> str:
	nombre_completo = f"{nombres} {apellido}".strip()
	lineas = [
		f"Hola {nombre_completo},",
		"",
		f"Detectamos que tenés {pendientes} actividades pendientes en la materia {materia}.",
		"Por favor, ingresá al campus y completá las tareas para mantenerte al día.",
		"",
		"-Quedamos a disposición, Saludos,",
		"-------------------------------------",
		"",
		"UTN-TUP AD",
		"Equipo docente",
	]
	return "\n".join(lineas)


def construir_mensaje_html(nombres: str, apellido: str, pendientes: int, materia: str) -> str:
	nombre_completo = f"{nombres} {apellido}".strip()
	html = f"""
<p>Hola <b>{nombre_completo}</b>,</p>

<p>Detectamos que tenés {pendientes} actividades pendientes en la materia <strong>{materia}</strong>.</p>
<p>Por favor, ingresá al campus y completá las tareas para mantenerte al día.</p>
<hr>

<p>-Quedamos a disposición, Saludos,<br>
-------------------------------------<br>
</p>
<p><b>UTN-TUP AD</b></p>
<p>Equipo docente</p>
""".strip()
	return html


def enviar_emails(
	datos: List[Tuple[str, str, int]],
	cfg: dict,
	dry_run: bool = False,
	limit: Optional[int] = None,
) -> None:
	smtp_server = cfg["SMTP_SERVER"]
	smtp_port = cfg["SMTP_PORT"]
	sender = cfg["SENDER_EMAIL"]
	password = cfg["SENDER_PASSWORD"]
	materia = cfg["MATERIA"]
	asunto_base = cfg["ASUNTO"]

	enviados = 0
	errores = 0

	server = None
	try:
		if not dry_run:
			server = smtplib.SMTP(smtp_server, smtp_port, timeout=30)
			server.ehlo()
			server.starttls()
			server.ehlo()
			try:
				server.login(sender, password)
			except smtplib.SMTPAuthenticationError as e:
				msg = str(e)
				print("[ERROR] Falló la autenticación SMTP del remitente.")
				# Pista específica para Office 365 / Exchange Online
				if "SmtpClientAuthentication is disabled" in msg or "5.7.139" in msg:
					print(
						"Motivo: La autenticación SMTP está deshabilitada para el tenant o el buzón en Microsoft 365."
					)
					print(
						"Soluciones: 1) Pedir al admin habilitar SMTP AUTH a nivel organización o buzón; "
						"2) Usar Microsoft Graph (OAuth) o un conector de retransmisión; "
						"3) Usar otra cuenta/servidor SMTP permitido (ej. Gmail con contraseña de aplicación)."
					)
					print("Más info: https://aka.ms/smtp_auth_disabled")
				else:
					print(
						"Verificá usuario/contraseña, servidor y puerto. En Gmail suele requerirse una contraseña de aplicación."
					)
				try:
					server.quit()
				except Exception:
					pass
				return

		for idx, (alumno_raw, email, pendientes) in enumerate(datos, start=1):
			if limit is not None and enviados >= limit:
				break

			if not validar_email(email):
				errores += 1
				print(f"[SKIP] Email inválido en fila {idx+1}: '{email}'")
				continue
			if pendientes <= 0:
				# No enviar si no tiene pendientes
				continue

			nombres, apellido = parse_alumno_nombre(alumno_raw)
			cuerpo_texto = construir_mensaje_texto(nombres, apellido, pendientes, materia)
			cuerpo_html = construir_mensaje_html(nombres, apellido, pendientes, materia)
			asunto = f"{asunto_base} - {materia}"

			if dry_run:
				print("----- PREVIEW -----")
				print(f"Para: {email}")
				print(f"Asunto: {asunto}")
				print("\n--- Texto plano ---\n")
				print(cuerpo_texto)
				print("\n--- HTML ---\n")
				print(cuerpo_html)
				print("-------------------\n")
				enviados += 1
				continue

			try:
				msg = EmailMessage()
				msg["From"] = sender
				msg["To"] = email
				msg["Subject"] = asunto
				msg.set_content(cuerpo_texto)
				msg.add_alternative(cuerpo_html, subtype="html")
				server.send_message(msg)
				enviados += 1
				print(f"[OK] Enviado a {email}")
			except Exception as e:
				errores += 1
				print(f"[ERROR] No se pudo enviar a {email}: {e}")

	finally:
		if server is not None:
			try:
				server.quit()
			except Exception:
				pass

	print(f"\nResumen: enviados={enviados}, errores={errores}")


def main():
	parser = argparse.ArgumentParser(description="Envío de recordatorios de pendientes por email desde planilla .xlsx")
	parser.add_argument("--file", "-f", help="Ruta al archivo .xlsx (opcional). Si se omite, busca el primero en la carpeta.")
	parser.add_argument("--dry-run", action="store_true", help="No envía emails, solo muestra una vista previa.")
	parser.add_argument("--limit", type=int, default=None, help="Cantidad máxima de correos a procesar.")
	parser.add_argument("--materia", type=str, default=None, help="Override del nombre de la materia (opcional).")
	args = parser.parse_args()

	xlsx = find_excel_file(args.file)
	print(f"Usando planilla: {xlsx}")
	datos = leer_planilla(xlsx)
	if not datos:
		print("La planilla no contiene datos para procesar.")
		return

	cfg: Optional[dict] = None
	if args.dry_run and args.materia:
		# Permitir dry-run sin credenciales si se proporciona la materia
		cfg = {
			"SENDER_EMAIL": "dryrun@example.com",
			"SENDER_PASSWORD": "",
			"MATERIA": args.materia,
			"SMTP_SERVER": "smtp.example.com",
			"SMTP_PORT": 587,
			"ASUNTO": "Recordatorio de actividades pendientes",
		}
	else:
		try:
			cfg = cargar_env()
		except RuntimeError as e:
			# Si es dry-run y falta MATERIA, podemos aceptar --materia
			if args.dry_run and args.materia:
				cfg = {
					"SENDER_EMAIL": "dryrun@example.com",
					"SENDER_PASSWORD": "",
					"MATERIA": args.materia,
					"SMTP_SERVER": "smtp.example.com",
					"SMTP_PORT": 587,
					"ASUNTO": "Recordatorio de actividades pendientes",
				}
			else:
				print(str(e))
				print("Tip: completá el archivo .env o usá --materia con --dry-run para previsualizar.")
				return

	enviar_emails(datos, cfg, dry_run=args.dry_run, limit=args.limit)


if __name__ == "__main__":
	main()


# data/input/

Acá van los archivos que Valeria descarga manualmente de SharePoint mientras
esperamos la aprobación de TI para el acceso automático (Microsoft Graph).

Guardar con estos nombres EXACTOS:

- `formulario_auditoria.xlsx`  (descargado de la ruta del "Formulario Auditoria")
- `base_ofsc.xlsx`             (descargado de "Base_OFSC.xlsx")

Cómo descargar: abrir el link de SharePoint en el navegador → Archivo → 
"Guardar como copia" / "Descargar una copia" → guardar en esta carpeta con 
el nombre de arriba.

Estos archivos NO se suben a GitHub (están en .gitignore) porque tienen datos
reales de operación.

Cuando TI apruebe el consentimiento de administrador, `scripts/download_formulario.py`
puede escribir directamente acá con el mismo nombre, y este paso manual deja de
ser necesario -- el resto del pipeline no cambia.

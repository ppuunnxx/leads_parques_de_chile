# Dashboard de leads · Parques de Chile

Página pública: `index.html` (un solo archivo, sin dependencias externas). Vercel la publica desde la raíz.

## Actualización automática

De lunes a viernes, después del envío del correo de leads PM, una tarea programada de Claude:

1. Busca en Gmail los correos "Formularios Parques de Chile" (y "FORM-Pan de Azúcar") que aún no están en `datos/correos_procesados.txt`.
2. Descarga sus adjuntos y corre `python3 -I scripts/ingest.py <carpeta>`, que suma los conteos a `datos/`.
3. Corre `python3 -I scripts/build.py`, que regenera `index.html` desde `scripts/plantilla.html`.
4. Hace commit y push; Vercel despliega solo.

`datos/` guarda solo conteos agregados (fecha, fuente, turno, plataforma, ciudad), nunca nombres, correos, teléfonos ni RUT. `ids_meta.txt` guarda hashes de los ID de lead de Meta para no contar dos veces un lead reenviado.

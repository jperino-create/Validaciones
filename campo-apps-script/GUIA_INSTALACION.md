# TT Campo — instalación (10 minutos)

Hacerlo con la **cuenta de Google de la empresa** (@tt-global.net), no con la de Claude.

1. **Planilla.** En Google Drive: Nuevo → Subir archivo → `TT_Campo_Base.xlsx`. Abrirlo con Google Sheets y usar Archivo → Guardar como Hoja de cálculo de Google. Nombre sugerido: `TT Campo - Base`.
2. **Script.** En la planilla: Extensiones → Apps Script. Borrar lo que haya en `Código.gs` y pegar el contenido de `Code.gs`. Con el botón + (Archivos) agregar un archivo HTML llamado exactamente `Index` y pegar el contenido de `Index.html`.
3. **Preparar.** En el editor elegir la función `setup` y tocar Ejecutar. Aceptar los permisos. Esto verifica las hojas y te carga como administrador (rol gerencia) en la hoja `Usuarios`.
4. **Publicar.** Implementar → Nueva implementación → tipo Aplicación web.
   - Ejecutar como: **Yo**
   - Quién tiene acceso: **Cualquier persona de tt-global.net**
   Copiar la URL que termina en `/exec`.
5. **Dar acceso.** Para que alguien entre, agregar su correo de la empresa en la hoja `Usuarios` con rol `gerencia`, `coordinador` o `tecnico` (activo = SI). Solo vos editás esa hoja: no compartas la planilla con nadie.
6. **Celular.** Abrir la URL en Chrome → menú → Añadir a pantalla de inicio.

Cada vez que cambies el código: Implementar → Administrar implementaciones → editar → Nueva versión.

Roles: `gerencia` y `coordinador` cambian estados (arrastrar) y cargan manuales. `tecnico` solo ve y crea novedades.

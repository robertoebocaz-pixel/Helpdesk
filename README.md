# Helpdesk TI — Correo por Área (Gmail / Outlook)

Proyecto listo para subir a **GitHub** y desplegar en **Render** con **Supabase**.

## Pasos de instalación

1. **Supabase**: Ejecuta `supabase_schema.sql` en el SQL Editor de tu proyecto.
2. **Render**: Sube estos archivos a tu repositorio de GitHub y verifica que en Render tengas estas variables de entorno:
   - `SUPABASE_URL`
   - `SUPABASE_SERVICE_ROLE_KEY`
3. **Build & Start en Render**:
   - Build Command: `npm install`
   - Start Command: `node server.js`
4. **Uso**: Abre tu URL de Render, crea tus áreas (ej. Soporte TI, RRHH) y configura el SMTP/IMAP de Gmail u Outlook (usando **Contraseña de Aplicación**) para cada área.

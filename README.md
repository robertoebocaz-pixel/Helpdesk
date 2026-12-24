# Mesa de Ayuda v1.0.2 + Support Wrapped

Este paquete incluye el proyecto listo para subir a **GitHub** y desplegar en **Render** con **Supabase**.

## 1. Configurar Supabase
1. Abre **SQL Editor** en tu proyecto de Supabase.
2. Ejecuta todo el contenido de `supabase_setup.sql`.

## 2. Variables de entorno en Render
Configura en Render → **Environment**:
- `SUPABASE_URL`
- `SUPABASE_SERVICE_ROLE_KEY` (o `SUPABASE_ANON_KEY`)
- `SMTP_HOST` (ej. `smtp.office365.com` o `smtp.gmail.com`)
- `SMTP_PORT` (`587`)
- `SMTP_SECURE` (`false`)
- `SMTP_USER` (tu correo)
- `SMTP_PASS` (tu contraseña de aplicación)
- `PUBLIC_URL` (ej. `https://tu-app.onrender.com`)

## 3. Cómo funciona el Support Wrapped (Manual + Automático)
- **Manual:** En el portal tienes los botones **Ver Wrapped ahora** (modal interactivo tipo stories) y **Enviar al correo ahora**.
- **Automático interno (`node-cron`):** Se ejecuta automáticamente el **1 de enero y el 1 de julio a las 09:00 hrs (America/Santiago)** leyendo la configuración guardada en la tabla `settings` de Supabase.
- **Automático externo (opcional para plan gratuito de Render):** Como Render duerme los servicios gratuitos sin tráfico, puedes crear un cron gratis en **cron-job.org** que haga un `POST` a `https://tu-app.onrender.com/api/wrapped/send`.

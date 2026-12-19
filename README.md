# Mesa de Servicio TI (Genérica / Multiempresa)

Este archivo ZIP contiene el proyecto completo listo para subir a GitHub y desplegar en Render o en un servidor local:
- `index.html`: Interfaz web completa (portal público de tickets, seguimiento con chat, dashboard analítico con recomendaciones IA, gráficos, reporte ejecutivo PDF, gestión de áreas con correo, asignación de múltiples áreas por agente, configuración de base de datos y correo).
- `server.js`: Servidor Node.js/Express con:
  - Auto-reparación de contraseña `admin` usando `INITIAL_ADMIN_PASS`.
  - Enrutamiento de correos entrantes y salientes por área.
  - Filtrado automático de tickets según las áreas asignadas a cada agente (los administradores ven todos).
- `package.json`: Dependencias de Node.js.
- `supabase_schema.sql`: Esquema SQL de referencia para Supabase.

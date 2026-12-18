# Control presupuestario Provagro Pack

Página web (GitHub Pages) para conciliar órdenes de compra Softland, libro de compras SII, boletas de honorarios y pagos, y armar el flujo presupuestario.
Los datos se guardan en Supabase y se comparten entre los usuarios con correo y contraseña.

## Estructura

- `docs/`: la página publicada (GitHub Pages → rama `main`, carpeta `/docs`).
- `docs/config.js`: URL del proyecto Supabase y clave pública `anon`.
- `supabase.sql`: tablas y reglas de acceso. Se ejecuta una vez en Supabase → SQL Editor.

## Puesta en marcha de Supabase

1. Crear un proyecto gratis en https://supabase.com.
2. En **SQL Editor**, pegar el contenido de `supabase.sql` y ejecutarlo.
3. En **Authentication → Sign In / Providers**, desactivar "Allow new users to sign up".
4. En **Authentication → Users → Add user**, crear a cada persona con correo y contraseña.
5. En **Authentication → URL Configuration**, poner como Site URL la dirección de la página de GitHub Pages.
6. En **Project Settings → API**, copiar "Project URL" y la clave "anon public" en `docs/config.js`.

La clave `anon` es pública por diseño. Los datos solo se leen y escriben con una sesión iniciada (reglas RLS en `supabase.sql`).

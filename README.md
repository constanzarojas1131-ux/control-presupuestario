# Control presupuestario Provagro Pack

Página web (GitHub Pages) para conciliar órdenes de compra Softland, libro de compras SII, boletas de honorarios y pagos, y armar el flujo presupuestario.
Los datos se guardan en Supabase y se comparten entre los usuarios con correo y contraseña.

## Estructura

- `docs/`: la página publicada (GitHub Pages → rama `main`, carpeta `/docs`).
- `docs/config.js`: URL del proyecto Supabase y clave pública (publishable), la misma de Cuentas por pagar.
- `supabase.sql`: tablas y reglas de acceso. Se ejecuta una vez en Supabase → SQL Editor.

## Puesta en marcha

Es una página aparte, con sus propios datos y su propia lista de usuarios (`cp_miembros`). Se instala dentro del proyecto de Supabase que ya existe para Cuentas por pagar, porque el plan gratis permite solo 2 proyectos; no comparte tablas ni accesos con esa página.

1. En Supabase → **SQL Editor**, pegar y ejecutar `supabase.sql`. Crea solo tablas nuevas (`cp_...`) y no toca las de Cuentas por pagar. Luego ejecutar la línea final (`insert into public.cp_miembros …`) con el correo de cada persona autorizada.
2. Publicar: en GitHub → Settings → Pages, rama `main`, carpeta `/docs`. También funciona en Vercel importando el repositorio (`vercel.json` ya indica la carpeta).
3. En Supabase → Authentication → URL Configuration, agregar la dirección de la página en *Redirect URLs* (para "olvidé mi contraseña").

Para dar acceso a otra persona: crearla en Authentication → Users (si no existe) y agregar su correo a la tabla `cp_miembros`.

# Control presupuestario Provagro Pack

Página web (GitHub Pages) para conciliar órdenes de compra Softland, libro de compras SII, boletas de honorarios y pagos, y armar el flujo presupuestario.
Los datos se guardan en Supabase y se comparten entre los usuarios con correo y contraseña.

## Estructura

- `docs/`: la página publicada (GitHub Pages → rama `main`, carpeta `/docs`).
- `docs/config.js`: URL del proyecto Supabase y clave pública (publishable), la misma de Cuentas por pagar.
- `supabase.sql`: tablas y reglas de acceso. Se ejecuta una vez en Supabase → SQL Editor.

## Puesta en marcha

Usa el mismo proyecto de Supabase que **Cuentas por pagar**: mismos usuarios y misma tabla `miembros` (roles admin, editor y lector).

1. En Supabase → **SQL Editor**, pegar y ejecutar `supabase.sql`. Crea solo tablas nuevas (`cp_docs`, `cp_blobs`, `cp_perfiles`) y no toca las de Cuentas por pagar.
2. Publicar: en GitHub → Settings → Pages, rama `main`, carpeta `/docs`. También funciona en Vercel importando el repositorio (`vercel.json` ya indica la carpeta).
3. En Supabase → Authentication → URL Configuration, agregar la dirección de la página en *Redirect URLs* (para "olvidé mi contraseña").

Para dar acceso a otra persona: crearla en Authentication → Users y agregar su correo a la tabla `miembros`.

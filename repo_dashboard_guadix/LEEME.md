# Visor de partes · Zonas verdes Guadix

Cada hora, GitHub Actions descarga `Infraestruc_Verde.gpkg` del proyecto de QFieldCloud, regenera el visor en `docs/` y GitHub Pages lo publica en una dirección web.

El visor solo **lee** de QFieldCloud. No escribe nada en el proyecto, así que no afecta a la sincronización de QField.

## Puesta en marcha (una vez)

1. **Crea el repositorio** en GitHub, por ejemplo `visor-guadix`, y sube todo el contenido de esta carpeta tal cual. La carpeta `.github` también tiene que subirse.
2. **Crea los secrets** en *Settings → Secrets and variables → Actions → New repository secret*:

   | Nombre | Valor |
   |---|---|
   | `QFC_USER` | Usuario (o email) de una cuenta de QFieldCloud con acceso al proyecto de Guadix |
   | `QFC_PASSWORD` | Su contraseña |
   | `QFC_PROJECT_ID` | ID del proyecto en QFieldCloud. Es el código largo que aparece en la dirección del proyecto en app.qfield.cloud, del tipo `1a2b3c4d-....` |
   | `VISOR_USUARIO` | Usuario con el que se entrará al visor, por ejemplo `tecnico` (no distingue mayúsculas) |
   | `VISOR_CLAVE` | Contraseña del visor. Larga y no reutilizada, por ejemplo 4 palabras + números |

3. **Primera ejecución:** en *Actions*, abre «Actualizar visor partes Guadix» y pulsa **Run workflow**. Tarda alrededor de un minuto. Si sale en verde, la carpeta `docs/` ya tiene `index.html`.
4. **Activa la web:** en *Settings → Pages*, elige «Deploy from a branch», rama `main` y carpeta `/docs`, y pulsa Save. Al cabo de un par de minutos te da la dirección, del tipo `https://TU_USUARIO.github.io/visor-guadix/`.

A partir de ahí se actualiza solo cada hora. El visor abierto se refresca solo cada 2 minutos y también tiene el botón ⟳ Actualizar.

## Acceso con usuario y contraseña

El visor pide usuario y contraseña al abrirse. **Ni la contraseña ni los datos aparecen en el HTML**: en cada actualización los datos se cifran con AES-256-GCM, usando una clave derivada del usuario y la contraseña (PBKDF2-SHA256, 310.000 iteraciones). Quien abra el código de la página o descargue `dashboard_datos.js` solo verá texto cifrado.

- Una vez dentro, la sesión dura hasta que se cierra la pestaña.
- **Para cambiar la contraseña**, cambia el secret `VISOR_CLAVE` y lanza «Run workflow». Desde ese momento, la contraseña anterior deja de funcionar.
- El repositorio puede ser público (necesario para Pages gratis) sin exponer los datos. Lo único que se ve es el código del generador, que no contiene nada privado.
- Es tan seguro como la contraseña que elijas: usa una larga.

## Probar en local

```
pip install shapely pyproj openpyxl
python generar_dashboard.py --gpkg ruta/Infraestruc_Verde.gpkg --out docs --sin-excel
```

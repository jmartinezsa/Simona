# App de Simona (agenda, frase del día y gastos) — versión 1.0

App web instalable (PWA) para Android. No pasa por Google Play.
Mientras `config.js` no tenga `clientId`, funciona en **modo ejemplo** (datos de prueba, no envía nada).

## Archivos
- `index.html`, `app.js`: la app.
- `config.js`: lo único que hay que tocar (clientId y carpeta de OneDrive).
- `manifest.webmanifest`, `sw.js`, iconos: lo que la hace instalable y que abra sin internet.
- `ejemplo/datos_app.json`: ejemplo del archivo que escribe el Excel (y datos del modo ejemplo).

## Cómo se habla con el Excel (carpeta de OneDrive)
```
<carpeta del Excel>/App/
    datos_app.json      ← lo escribe el Excel (categorías, agenda, frases)
    Entrada/            ← la app deja aquí un archivo por gasto
    Importados/         ← el Excel mueve aquí los gastos ya apuntados
```
**datos_app.json** (UTF-8): `nombre`, `generado`, `categorias` [{cat, subs[]}],
`agenda` [{f: aaaa-mm-dd, h: hh:mm, d: minutos, t: texto, n: «3/5», k: GRUPO/ALUMNO/PERSONAL/FESTIVO,
bg/fg: colores, x: ""/movida/cancelada, imp: true si es Importante}],
`frases` [{f, t: frase, a: autor, tr: traducción}]. Ver `ejemplo/datos_app.json`.

**Gasto** (`Entrada/gasto_aaaammdd-hhmmss_xxxxxx.txt`, UTF-8, una clave por línea):
```
formato=1
id=<único>
creado=2026-12-04T11:26:11
fecha=2026-12-04
tipo=Gasto
categoria=Comida
subcategoria=Supermercado
importe=85.50
moneda=RON        (o EUR)
nota=
origen=telefono
```
El Excel no apunta dos veces el mismo `id` (lo guarda en la Clave del movimiento: `APP|<id>`).

## Paso 1 — Publicar la app (Jesús, una vez)
1. Crear una cuenta gratuita en https://github.com.
2. Nuevo repositorio **público** llamado, por ejemplo, `simona`.
   Solo contiene el programa; los datos de Simona siguen en su OneDrive.
3. «Add file › Upload files»: subir todos los archivos de esta carpeta (también la carpeta `ejemplo`).
4. «Settings › Pages»: Source «Deploy from a branch», rama `main`, carpeta `/ (root)`, Save.
5. A los pocos minutos la app está en `https://<tu-usuario>.github.io/simona/`.
   Abrirla en el móvil: tiene que salir en modo ejemplo.

## Paso 2 — Registrar la app en Microsoft (Jesús, una vez)
1. Entrar en https://portal.azure.com con **tu** cuenta de Microsoft. Si lo pide, crear la cuenta
   gratuita de Azure (pide tarjeta para verificar la identidad; registrar una app no cuesta nada).
2. «Microsoft Entra ID › Registros de aplicaciones › Nuevo registro»:
   - Nombre: `App Simona`.
   - Tipos de cuenta: **Solo cuentas personales de Microsoft**.
   - URI de redirección: plataforma **Aplicación de página única (SPA)**,
     `https://<tu-usuario>.github.io/simona/`.
3. En «Autenticación», añadir también `https://<tu-usuario>.github.io/simona/index.html`.
4. En «Permisos de API › Agregar un permiso › Microsoft Graph › Permisos delegados»: `Files.ReadWrite`
   (`User.Read` ya viene puesto).
5. Copiar el «Id. de aplicación (cliente)» y pegarlo en `config.js` → `clientId: "…"`.
   Subir `config.js` otra vez a GitHub. (El clientId no es secreto.)

## Paso 3 — Con Simona (mañana)
1. En su ordenador: abrir el Excel nuevo desde la carpeta de OneDrive. Crea solo la carpeta `App`
   y el archivo `datos_app.json`. Apuntar la ruta de la carpeta desde la raíz de OneDrive
   (por ejemplo `Documentos/Clases/App`).
2. En su Android, con Chrome: abrir `https://<tu-usuario>.github.io/simona/`.
3. «Entrar con Microsoft» con **su** cuenta (la del OneDrive) y aceptar el permiso a sus archivos.
4. «Ajustes»: escribir la carpeta del paso 1, «Guardar carpeta» y «Comprobar» (debe salir ✓).
   Elegir idioma y moneda por defecto.
5. Instalar: botón «Instalar la app», o menú ⋮ de Chrome › «Añadir a pantalla de inicio / Instalar».
6. Prueba: apuntar un gasto de 1 lei, abrir el Excel en el ordenador y ver que llega. Borrarlo.

## Próxima versión de la app (1.1) — elegido por el usuario el 04/12
Cada acción del teléfono se deja como archivo en `Entrada/` y el Excel la recoge al abrirse (como los gastos).
- **Pasar lista:** en Inicio/Agenda, al tocar una clase de hoy (o de días pasados), lista de alumnos del grupo
  o el alumno individual, para marcar C / A (y C2 / A2). Archivo `asist_*.txt`. El Excel necesita mandar en
  `datos_app.json` los alumnos de cada clase (ID, nombre) y lo que ya esté marcado.
- **Apuntar cobro:** elegir alumno con clases A pendientes, ver cuáles e importe, marcar las que paga (A → C).
  Archivo `cobro_*.txt`; en el Excel equivale a «Cambiar A por C» con la fecha del cobro.
- **Foto del ticket:** botón cámara en Nuevo gasto; la foto (reducida) se sube a `App/Tickets/` y el gasto
  lleva `foto=<nombre>`. El Excel guarda el enlace en el movimiento.
- **Puntuar la frase del día:** cinco estrellas en Inicio (hoy y ayer), como en el Menú de la 2.5a. Archivo
  `nota_*.txt`; el Excel la guarda en BD_Frases (no pisa una nota más reciente).

## Cosas a saber
- Sin internet se puede apuntar: el gasto queda «por enviar» y se manda al volver la conexión.
- Microsoft puede pedir volver a entrar de vez en cuando (sale un aviso con el botón).
- Actualizar la app = subir los archivos nuevos a GitHub. En el teléfono se actualiza sola al abrirla.
- La agenda y la frase son las del último `datos_app.json` que dejó el Excel.

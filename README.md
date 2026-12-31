# Home Budget

Una app de finanzas del hogar que vive en **tu propia** hoja de cálculo de Google. Registras desde el celular o el computador; la hoja guarda todo y hace las cuentas. Es gratis, no usa servidores y tus datos no salen de tu cuenta de Google.

<p>
<img src="docs/img/inicio.png" width="24%" alt="Inicio">
<img src="docs/img/presupuesto.png" width="24%" alt="Presupuesto">
<img src="docs/img/cuentas.png" width="24%" alt="Cuentas">
<img src="docs/img/ahorro.png" width="24%" alt="Ahorro">
</p>

<details><summary>Ver el resumen del año</summary><br><img src="docs/img/anual.png" width="45%" alt="Ingresos, gastos, deuda y ahorro por mes"></details>

*Capturas con un hogar inventado.*

**Qué puedes hacer:** presupuesto por mes, cuentas y bolsillos en pesos y dólares, tarjetas con fechas de corte y compras a cuotas, créditos y simulación de abonos, ahorro por metas, inversiones con precio en vivo, patrimonio, resumen del año mes a mes y reparto de gastos entre dos personas.

**Contenido:** [Instalar](#instalar) · [Primeros pasos](#primeros-pasos) · [Uso diario](#uso-diario) · [Compartir con tu pareja](#compartir-con-otra-persona) · [Actualizar](#actualizar-a-una-versión-nueva) · [Actualizar con clasp](#opcional-actualizar-con-clasp-para-usuarios-técnicos) · [Problemas comunes](#problemas-comunes) · [Privacidad](#privacidad)

---

## Instalar

Se hace **una sola vez**, desde un **computador**, y toma unos 15 minutos. No necesitas saber programar: es copiar y pegar. Necesitas una cuenta de Google; es más fácil si en ese navegador tienes abierta solo esa cuenta.

### Paso 1 · Baja los archivos

En esta página, toca el botón verde **Code → Download ZIP** y descomprime el archivo. Vas a usar tres:

| Archivo | Para qué |
|---|---|
| `plantilla/Home-Budget-plantilla.xlsx` | La hoja de cálculo vacía |
| `Code.gs` | El código que lee y escribe la hoja |
| `Index.html` | Las pantallas de la app |

### Paso 2 · Convierte la plantilla en una hoja de Google

1. Entra a [drive.google.com](https://drive.google.com) y toca **Nuevo → Subir archivo**. Escoge `Home-Budget-plantilla.xlsx`.
2. Haz doble clic en el archivo para abrirlo con Hojas de cálculo.
3. Toca **Archivo → Guardar como Hoja de cálculo de Google**. Se abre una copia nueva.
4. **Sigue solo en esa copia.** Ponle el nombre que quieras y borra el `.xlsx` de tu Drive para no confundirte.

> **Cómo saber que vas bien:** al lado del nombre ya **no** aparece la etiqueta verde `.XLSX`. Si aparece, sigues en el archivo original y el código no va a funcionar.

### Paso 3 · Ajusta la región y la zona horaria

En la hoja: **Archivo → Configuración**.

- **Configuración regional:** Estados Unidos. Evita problemas con comas y puntos en las fórmulas. La app muestra los pesos en formato colombiano de todos modos.
- **Zona horaria:** la tuya, por ejemplo Bogotá.

Toca **Guardar configuración**.

### Paso 4 · Pega el código

1. En la hoja: **Extensiones → Apps Script**. Se abre otra pestaña.
2. A la izquierda hay un archivo llamado `Código.gs` (o `Code.gs`). Ábrelo y **borra todo** lo que trae.
3. Abre el `Code.gs` que bajaste con un editor de texto (Bloc de notas en Windows, TextEdit en Mac). Selecciona todo, copia y pégalo ahí.
4. Al lado de **Archivos**, toca **+ → HTML**. Escribe el nombre **`Index`**, con I mayúscula y sin `.html`.
5. Borra lo que trae ese archivo. Abre el `Index.html` que bajaste **con un editor de texto**, copia todo y pégalo.
6. Guarda con el ícono del disquete.

> **Más fácil:** en GitHub, abre [`Code.gs`](Code.gs) o [`Index.html`](Index.html) y toca el botón **Copy raw file** (dos cuadritos). Copia el archivo completo sin abrirlo en tu computador.

### Paso 5 · Dale permiso

1. Vuelve a la pestaña de la hoja y **recárgala**. Tras unos segundos aparece el menú **Home Budget**, al lado de Ayuda.
2. Toca **Home Budget → Actualizar hoja**.
3. Google pide autorización. Escoge tu cuenta.
4. Es normal que diga **"Google no ha verificado esta app"**: la app es tu propia copia, no una publicada en la tienda de Google. Toca **Configuración avanzada → Ir a … (no seguro)** y luego **Permitir**.
5. Si no pasó nada más, toca otra vez **Home Budget → Actualizar hoja**. Puede tardar un par de minutos. Al final dice **"Hoja actualizada"**.

### Paso 6 · Publica la app

1. En la pestaña de Apps Script, toca **Implementar → Nueva implementación**.
2. En el engranaje junto a *Seleccionar tipo*, escoge **Aplicación web**.
3. Llena así:

   | Campo | Valor |
   |---|---|
   | Ejecutar como | **Usuario que accede a la aplicación web** |
   | Quién tiene acceso | **Cualquier usuario con cuenta de Google** |

4. Toca **Implementar** y, si vuelve a pedir permiso, repite lo del paso 5.
5. Copia la dirección que termina en **`/exec`**. **Esa es tu app.**

> **¿"Cualquier usuario" no es peligroso?** No, si *Ejecutar como* quedó como arriba. Cada persona entra con sus propios permisos, y la app solo deja pasar al dueño y a los editores de tu hoja. **No escojas "Yo"** en *Ejecutar como*.

### Paso 7 · Ponla en tu celular

Abre la dirección en el celular, con la misma cuenta de Google:

- **iPhone (Safari):** Compartir → **Agregar a inicio**.
- **Android (Chrome):** menú ⋮ → **Agregar a pantalla principal**.

Si pierdes la dirección, está en el menú de la hoja: **Home Budget → Abrir la app**.

---

## Primeros pasos

Todo se hace **desde la app**, en este orden:

1. **⚙ Ajustes** (arriba a la derecha): nombres de las personas, tasa del dólar, meta de ahorro y meses del fondo de emergencia.
2. **Mes de arranque**, también en ⚙ Ajustes: escoge el mes y toca **Empezar aquí**. Hazlo **antes del primer movimiento**; después ya no se puede cambiar.
3. **Cuentas → + Cuenta:** una por cada banco o efectivo, con el saldo de hoy. Usa **+ Bolsillo** para plata apartada dentro de una cuenta.
4. **Tarjetas → Mis tarjetas → + Agregar tarjeta:** cupo, día de corte, día de pago y lo que debes hoy. Si el extracto ya traía compras a cuotas, agrégalas debajo.
5. **Créditos → Mis créditos → + Agregar crédito:** saldo, cuota, frecuencia y tasa.
6. **Presupuesto:** toca cada categoría y ponle su monto. "De aquí en adelante" lo aplica también a los meses siguientes.
7. **Ahorro → + Nueva meta:** escoge qué cuentas de ahorro van para esa meta.
8. **Inversiones** y **Bienes**, si tienes.

## Uso diario

Toca **+ Registrar** y escoge:

| Opción | Cuándo |
|---|---|
| Gasto o compra | Pagaste algo, con cuenta o con tarjeta |
| Ingreso | Te entró plata: salario u otro |
| Traslado entre cuentas | Moviste plata entre tus cuentas, incluso de dólares a pesos |
| Pago de tarjeta | Abonaste a una tarjeta. **No** lo registres como gasto: la compra ya se contó |
| Abonar o pagar un crédito | Pagaste de más o cancelaste un crédito |
| Ahorrar | Apartaste plata |
| Me devolvieron | Alguien te repuso parte de un gasto |
| Gasto con ahorros | Pagaste algo con lo ahorrado y no debe contar en el presupuesto |

Para corregir algo, tócalo en **Movimientos**.

**Cada semana:** compara el saldo de cada cuenta en la app con el del banco. Si no coinciden, falta o sobra un movimiento.
**Cada mes:** cuando llegue el extracto, tócalo en Tarjetas y escribe lo que pide pagar.

## Compartir con otra persona

1. En la hoja, toca **Compartir** y agrega su correo como **Editor**.
2. Envíale la dirección `/exec`. La primera vez acepta los permisos, como en el paso 5.

Para quitarle el acceso, deja de compartirle la hoja; puede tardar hasta 10 minutos. Ten en cuenta que un editor también puede abrir la hoja y ver todo.

## Actualizar a una versión nueva

**Tus datos no se tocan:** están en la hoja, y solo cambias el código. Por seguridad, haz antes una copia con **Archivo → Hacer una copia**.

1. Mira la versión en el encabezado de la app desde un computador, y los cambios en [CHANGELOG.md](CHANGELOG.md).
2. En Apps Script, reemplaza **todo** el contenido de `Código.gs` y de `Index` con los archivos nuevos. Siempre los dos.
3. Guarda. Luego **Implementar → Gestionar implementaciones → ✏️ → Versión: Nueva versión → Implementar**.
4. Recarga la app. La dirección es la misma.

**No** uses "Nueva implementación" para actualizar: crea otra dirección y la de tu celular se queda en la versión vieja. No vuelvas a subir la plantilla: viene vacía.

## Opcional: actualizar con clasp (para usuarios técnicos)

[`clasp`](https://github.com/google/clasp) es la herramienta oficial de Google para subir código a Apps Script desde la terminal. Reemplaza el copiar y pegar **al actualizar**. No la necesitas para usar la app, y la primera instalación se hace igual con los pasos 1 a 7.

**Preparación, una sola vez.** Necesitas [Git](https://git-scm.com) y [Node.js](https://nodejs.org) 20 o superior.

1. Activa la **API de Google Apps Script** en [script.google.com/home/usersettings](https://script.google.com/home/usersettings).
2. Baja el repositorio, instala clasp e inicia sesión con la cuenta dueña de tu hoja:

   ```bash
   git clone https://github.com/franciscopedroza030595/home-budget.git
   cd home-budget
   npm install -g @google/clasp
   clasp login
   ```

3. Copia el **ID de la secuencia de comandos**: Apps Script → ⚙ Configuración del proyecto. Crea en la carpeta un archivo llamado `.clasp.json` con esto:

   ```json
   { "scriptId": "PEGA_AQUÍ_TU_ID", "scriptExtensions": [".gs", ".js"] }
   ```

4. Copia el **ID de implementación** de tu app: Apps Script → Implementar → Gestionar implementaciones. Empieza por `AKfyc` y es el mismo código que aparece en tu dirección `/exec`.
5. Ejecuta `clasp show-file-status`. Deben aparecer solo `Code.gs`, `Index.html` y `appsscript.json`.

**Cada vez que quieras actualizar:**

```bash
git pull
clasp push
clasp update-deployment TU_ID_DE_IMPLEMENTACIÓN -d "versión nueva"
```

Si pregunta si quieres reemplazar el manifiesto (`appsscript.json`), responde que sí. Después recarga la app; la dirección es la misma.

**Ten cuidado:**

- `clasp push` **reemplaza todo el código** que haya en Apps Script. Si lo modificaste allá, guarda antes una copia.
- `appsscript.json` trae la zona horaria de Bogotá. Si vives en otra, cámbiala ahí antes de subir.
- `clasp login` guarda una llave de acceso en `~/.clasprc.json`. No la compartas ni la subas a ningún repositorio. Para cerrar la sesión: `clasp logout`.
- **Para volver atrás:** `clasp list-versions` muestra las versiones y `clasp update-deployment TU_ID_DE_IMPLEMENTACIÓN -V NÚMERO` publica la que escojas.

## Problemas comunes

| Qué pasa | Qué hacer |
|---|---|
| No aparece el menú **Home Budget** | Recarga la hoja y espera unos segundos. Si no sale, el código quedó sin guardar o sigues en el `.xlsx` (paso 2) |
| *Extensiones → Apps Script* no está disponible | Sigues en el `.xlsx`: haz **Archivo → Guardar como Hoja de cálculo de Google** |
| "No se encontró el archivo HTML Index" | El archivo HTML debe llamarse exactamente `Index` |
| "No puedo identificar tu cuenta de Google" | *Ejecutar como* quedó en "Yo". Cámbialo en **Gestionar implementaciones** (paso 6) |
| "Esta app es privada" | Entraste con otra cuenta, o falta compartirte la hoja como editor |
| "No se puede abrir el archivo en este momento" | Suele pasar con varias cuentas de Google abiertas. Prueba en una ventana privada, solo con la cuenta correcta |
| Actualicé y sigue igual | Faltó publicar **Nueva versión** (paso 3 de Actualizar) |
| Error con los periodos | En la hoja: **Home Budget → Reparar periodos** |

**No insertes ni borres filas** en las pestañas Settings, Transactions, Debt ni Budget: la app lee posiciones fijas. Cambia todo desde la app.

## Privacidad

- Tus datos están en tu hoja, en tu Drive. El autor de este proyecto no los recibe ni puede verlos.
- El código no se conecta a ningún servidor externo. Los precios y la tasa del dólar los trae Google Finance dentro de la hoja.
- La app guarda en el navegador el último resumen para abrir más rápido. En un computador prestado, borra los datos de navegación al terminar.
- Si pides ayuda aquí, **no publiques capturas con tus saldos** ni el enlace de tu hoja.

## Limitaciones

- Está pensada para Colombia: pesos, dólares y tarjetas con cuotas. Está en español, aunque la hoja tiene algunos títulos en inglés.
- Hasta 24 meses, 48 categorías, 24 cuentas y bolsillos, 6 tarjetas, 5 créditos, 6 metas y 2 personas.
- Necesita internet y no se conecta a los bancos: los movimientos se registran a mano.
- Es una herramienta para organizarse, no asesoría financiera. Revisa los números contra tus extractos.

## Licencia

[PolyForm Noncommercial 1.0.0](LICENSE.md). En resumen: puedes usarla gratis en tu hogar, modificarla y compartirla, conservando el aviso de autoría y la licencia. **No** puedes venderla ni usarla con fines comerciales sin permiso del autor. Se entrega tal cual, sin garantía. Este resumen no reemplaza el texto de la licencia.

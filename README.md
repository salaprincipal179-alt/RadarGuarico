# Radar Guárico — Sistema Satelital 3D y Auditoría Geoespacial

Sistema ejecutivo para auditar datos georreferenciados de los **15 municipios del estado Guárico (Venezuela)**, visualizarlos en un globo satelital 3D con relieve, filtrar por sector con iconos vectoriales, corregir puntos sobre el mapa y exportar a **`.kmz`** y **`.xlsx`** auditado.

## Acceso inicial

- **Usuario:** `admin`
- **Clave:** `guarico2026`

*(Una vez dentro, ve a **⚙️ Gestión** para cambiar tu clave o crear usuarios por sector).*

---

## Uso local (Windows)

1. Haz **doble clic** en **`ABRIR_SISTEMA.bat`** (o ejecuta `python app.py`).
2. Se abrirá automáticamente `http://127.0.0.1:5000`.
3. Arrastra tus archivos Excel (`.xlsx`) en **⚙️ Gestión** o usa el botón de ejemplo para probar al instante.

---

## Subir a GitHub y desplegar en Vercel

### 1. Subir a GitHub

```bash
git add .
git commit -m "Radar Guárico listo para GitHub y Vercel"
git branch -M main
git remote add origin https://github.com/TU_USUARIO/radar-guarico.git
git push -u origin main
```

### 2. Desplegar en Vercel

1. Entra a [vercel.com](https://vercel.com) e inicia sesión con GitHub.
2. Haz clic en **Add New → Project** y selecciona tu repositorio `radar-guarico`.
3. *(Opcional recomendado)* En **Environment Variables**, agrega:
   - `FLASK_SECRET_KEY`: una clave secreta larga aleatoria para mantener las sesiones activas.
   - `FIREBASE_SERVICE_ACCOUNT_JSON`: el contenido completo del archivo JSON de cuenta de servicio de Firebase (para guardar datos y usuarios en Firestore de forma permanente).
4. Haz clic en **Deploy**. Vercel usará `vercel.json` y `api/index.py` automáticamente.

### 3. Conectar Firebase (Cloud Firestore)

1. Crea un proyecto en [console.firebase.google.com](https://console.firebase.google.com) y activa **Firestore Database** (modo producción).
2. Ve a **Configuración del proyecto (⚙️) → Cuentas de servicio → Generar nueva clave privada** (descargará un `.json`).
3. **En Vercel:** pega todo el contenido de ese `.json` en la variable de entorno `FIREBASE_SERVICE_ACCOUNT_JSON` y redespliega.
4. **En local (opcional):** guarda ese archivo como `firebase-credentials.json` en la raíz del proyecto (está ignorado en `.gitignore` para no subir claves a GitHub).

> Con Firebase conectado, cada vez que subas un Excel, edites un punto, pulses **💾 Guardar lo que llevo** o crees usuarios, todo quedará guardado en la base de datos en la nube.

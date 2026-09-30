# Recalculo Nómina (Gemini + CasaOS)

App local/web para recalcular nómina a partir de PDFs: **extrae datos con la API de Gemini**, marca PDFs y genera Excel (modos 70-2_4, 70-2_7, 70-2_8).

## Dónde poner la API key

1. Copia el ejemplo:
   ```bash
   cp .env.example .env
   ```
2. Edita `.env` y pega tu clave de [Google AI Studio](https://aistudio.google.com/apikey):
   ```bash
   GEMINI_API_KEY=tu_clave_aqui
   GEMINI_MODEL=gemini-2.0-flash
   ```
3. **No subas `.env` a Git** (ya está en `.gitignore`).

En CasaOS puedes pegar la misma variable `GEMINI_API_KEY` en el panel del contenedor.

## Correr en local (Linux)

```bash
cd /home/ti/Documentos/Recalculo-Nomina
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
cp .env.example .env   # luego edita la key
PYTHONPATH=src python src/entry_flet.py
```

- Sin Docker: intenta ventana de escritorio; si falla, abre navegador.
- Con `FLET_WEB=1`: siempre web en `http://0.0.0.0:8080/`.

## Llevarlo a CasaOS (otra computadora)

Esta laptop no se queda como servidor. En la máquina con CasaOS haz esto, en orden.

### 1. En esta laptop, arma la copia

Abre una terminal y corre:

```bash
cd /home/ti/Documentos
tar -czf Recalculo-Nomina-casaos.tar.gz \
  --exclude='Recalculo-Nomina/.venv' \
  --exclude='Recalculo-Nomina/venv' \
  --exclude='Recalculo-Nomina/data' \
  --exclude='Recalculo-Nomina/.git' \
  Recalculo-Nomina
```

Eso crea `/home/ti/Documentos/Recalculo-Nomina-casaos.tar.gz`.

El archivo `.env` (con `GEMINI_API_KEY`) sí entra en ese paquete porque está dentro de la carpeta. No lo subas a internet ni a un chat. Llévalo en USB o por la red de tu casa.

### 2. En la PC de CasaOS

1. CasaOS ya trae Docker. Compruébalo en una terminal de esa PC: `docker --version` y `docker compose version`. Si `docker compose` no existe, prueba `docker-compose version`.
2. Copia el `.tar.gz` a esa PC, por ejemplo a `/DATA/AppData/`.
3. Descomprímelo:

```bash
cd /DATA/AppData
tar -xzf Recalculo-Nomina-casaos.tar.gz
cd Recalculo-Nomina
```

4. Revisa que exista `.env` y que `GEMINI_API_KEY=` no esté vacío:

```bash
grep GEMINI_API_KEY .env
```

Si no hay `.env`:

```bash
cp .env.example .env
nano .env
```

Pega la clave, guarda (Ctrl+O, Enter, Ctrl+X).

5. Construye y arranca (tarda varios minutos la primera vez; esa PC necesita internet):

```bash
mkdir -p data/input data/uploads data/output data/downloads
docker compose up -d --build
```

6. Mira que quedó corriendo:

```bash
docker compose ps
```

La columna de estado debe decir `Up`.

7. Anota la IP de esa PC:

```bash
hostname -I
```

8. En cualquier equipo de la misma Wi‑Fi abre:

```text
http://IP-DE-CASAOS:8080/
```

Ejemplo: `http://192.168.100.50:8080/`

### 3. Cómo se usa ahí

1. **Cargar datos (PDF)**, elegir los PDF y **Abrir**.
2. Dejar **Modo 4** si quieres 70-2-4, 70-2-7 y 70-2-8 juntos.
3. **Ejecutar proceso**.
4. A la derecha salen botones **Descargar** de cada PDF, de `Resultado.xlsx` y del ZIP.

Los archivos también quedan en la PC de CasaOS, dentro de `Recalculo-Nomina/data/output` y `Recalculo-Nomina/data/downloads`.

### 4. Si algo falla

- Página no abre: `docker compose logs --tail 80` en la carpeta del proyecto.
- Puerto ocupado: cambia en `docker-compose.yml` la línea `"8080:8080"` por `"8081:8080"` y entra por el puerto 8080 de la izquierda cambiado, es decir `http://IP:8081/`.
- Para apagarlo: `docker compose down` dentro de la carpeta.
- Para volver a prenderlo después de un reinicio: `docker compose up -d` (no hace falta `--build` si no cambiaste código).

## Qué hace Gemini vs qué sigue en Python

| Paso | Motor |
| --- | --- |
| Extraer empleado, percepciones, deducciones | **Gemini API** |
| Marcar PDF (texto rojo/azul) | PyMuPDF |
| Excel consolidado | openpyxl / xlsxwriter |

## Rama

Trabajo de esta integración: `feature/gemini-casaos`.

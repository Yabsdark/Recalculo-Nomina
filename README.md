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

## Docker / CasaOS

```bash
cp .env.example .env   # pega GEMINI_API_KEY
mkdir -p data/input data/output
docker compose up -d --build
```

Abre: `http://IP-DE-TU-CASAOS:8080/`

### CasaOS (Custom App)

1. Copia este repo a la máquina CasaOS (o clónalo).
2. Crea `.env` con `GEMINI_API_KEY`.
3. En CasaOS → **App Store** → **Install a customized app** / Compose, usa el `docker-compose.yml` de este repo.
4. Publica el puerto **8080**.
5. Sube PDFs desde la UI (o colócalos en `data/input` si montas volúmenes) y mira salidas en `data/output`.

## Qué hace Gemini vs qué sigue en Python

| Paso | Motor |
| --- | --- |
| Extraer empleado, percepciones, deducciones | **Gemini API** |
| Marcar PDF (texto rojo/azul) | PyMuPDF |
| Excel consolidado | openpyxl / xlsxwriter |

## Rama

Trabajo de esta integración: `feature/gemini-casaos`.

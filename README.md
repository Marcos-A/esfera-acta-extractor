[Read this in English](README.en.md)

# Esfer@ Acta Extractor

[![pytest](https://github.com/Marcos-A/esfera2excel/actions/workflows/pytest.yml/badge.svg)](https://github.com/Marcos-A/esfera2excel/actions/workflows/pytest.yml)

Aplicació per convertir actes d'Esfer@ en PDF a fitxers Excel. El projecte inclou:

- una aplicació web per pujar un o diversos PDFs, o un ZIP amb diversos PDFs
- una àrea d'administració a `/admin` per consultar conversions, errors i artefactes conservats
- una via CLI antiga per processar lots locals des del repositori

La forma recomanada d'ús i desplegament és la versió web amb Docker.

## Què fa

La web accepta:

- un únic fitxer `.pdf`, i retorna un únic `.xlsx`
- diversos fitxers `.pdf` seleccionats alhora, i retorna un únic `.zip` amb un `.xlsx` per cada PDF convertit
- un fitxer `.zip` amb diversos PDFs, i retorna un `.zip` amb un `.xlsx` per cada PDF convertit

Cada `.xlsx` s'anomena a partir de la capçalera de l'acta (cicle, curs, grup i curs acadèmic), per exemple `AG11 - Gestió Administrativa (àmbit jurídic) - 2n curs - grup 201 - 2026-27.xlsx`. A les actes antigues, que només mostren el codi del cicle, el nom es pren de `src/data/cycle_names.json`. Si la capçalera no es pot llegir, es fa servir el nom del PDF.

La conversió reutilitza la lògica històrica del projecte per:

- extreure taules del PDF d'Esfer@
- identificar alumnes, codis MP, RA i EM
- generar un Excel amb l'estructura del directori `02_extracted_data`

Els valors literals `NA` es conserven tal com surten a l'acta i es mostren amb text vermell. Si es marca l'opció «Deixa en blanc els NA», aquestes cel·les queden buides.

## Captures

Pàgina de pujada, amb les opcions de conversió:

![Pàgina de pujada amb dos PDFs seleccionats i el panell d'opcions](docs/screenshots/upload-page.png)

Full `Acta` exportat (dades d'exemple). Cada MP queda emmarcat amb una vora negra, la nota del MP va en negreta, i les qualificacions pendents o suspeses es ressalten:

![Full Acta exportat amb tres MP emmarcats](docs/screenshots/exported-workbook.png)

## Característiques principals

### Aplicació web

- Interfície pública en català
- Pujada d'un o diversos PDFs, o d'un ZIP
- Selecció acumulativa de fitxers des del navegador abans d'iniciar la conversió, amb el botó o arrossegant-los al requadre de pujada
- Suport per als dos formats d'acta d'Esfer@: el clàssic (una fila per alumne) i el nou de 2026-2027 (una pàgina per alumne amb una fitxa per MP); el format es detecta automàticament i el resultat té la mateixa estructura
- Opció per afegir un segon full `Resum` al fitxer Excel exportat
- Opció per deixar en blanc les qualificacions `NA` (per defecte es conserven)
- El navegador recorda les opcions triades per a la propera visita (només en aquell navegador)
- Full `Resum` amb RA pendents per alumne i columna d'observacions
- Noms amigables de MP al `Resum` quan existeixen al catàleg intern; si no, es mostra només el codi
- Seguiment asíncron del progrés de conversió
- Missatges d'estat intermedis, com ara descompressió, conversió i compressió final
- Missatges d'error públics pensats per a usuaris finals
- Descàrrega automàtica del fitxer convertit quan el procés acaba

### Administració

- Accés protegit amb usuari i contrasenya a `/admin`
- Tauler amb històric recent de treballs i fitxers convertits
- Descàrrega del fitxer font fallit i del `failure.log`
- Eliminació manual dels artefactes conservats d'un error
- Registre persistent en SQLite

### Operació i manteniment

- Eliminació automàtica dels fitxers pujats quan la conversió té èxit
- Conservació dels errors només per a depuració
- Notificacions d'error via Telegram, SMTP o webhook
- Script de neteja automàtica per antiguitat i/o mida total
- Desplegament pensat per a contenidor Docker darrere d'un proxy invers

## Arquitectura funcional

1. L'usuari puja un PDF, diversos PDFs o un ZIP.
2. La web desa temporalment el fitxer en un directori de treball.
3. Un fil en segon pla processa la conversió.
4. La UI consulta l'estat via API i mostra una barra de progrés.
5. En èxit:
   - la pàgina descarrega el fitxer i, uns segons després, confirma que la conversió ha acabat i indica on trobar el fitxer
   - el fitxer temporal es neteja després de servir-lo
6. En error:
   - es conserva una còpia del fitxer font i qualsevol sortida parcial a `FAILURE_ROOT/<job_id>`
   - es genera un `failure.log`
   - es registra el cas a SQLite
   - s'envia una notificació al propietari si està configurada

## Sortides generades

La sortida principal és un fitxer Excel amb el mateix tipus d'estructura que el projecte ja generava al directori `02_extracted_data`.

Al full `Acta`, les columnes de cada MP (els seus RA, `CENTRE`/`EMPRESA` si n'hi ha, i la nota del MP) queden emmarcades amb una vora negra sobre una quadrícula gris clar, i la nota del MP va en negreta. La columna `ESTUDIANT` s'ajusta a l'amplada del nom més llarg.

Opcionalment, la web també pot afegir un segon full `Resum` dins del mateix `.xlsx`:

- pestanya principal `Acta` amb l'exportació detallada
- pestanya `Resum` amb els RA pendents agrupats per MP; els RA amb `NA` a l'acta es mostren amb text vermell, encara que s'hagi marcat «Deixa en blanc els NA»
- capçaleres amb estil específic per a lectura i seguiment manual
- etiquetes de MP en format `Codi. Nom amigable` quan existeix correspondència a `src/data/mp_code_names.json`

Addicionalment, el codi històric encara pot generar resums de qualificacions al directori `03_final_grade_summaries` quan s'executa per CLI.

Per a la web actual, els directoris rellevants en execució són principalment `data/` i `failed_uploads/`. Els directoris `01_source_pdfs/`, `02_extracted_data/` i `03_final_grade_summaries/` es mantenen només per compatibilitat amb la via CLI antiga.

## Requisits

- Docker
- Python 3.9+ només si vols executar scripts locals fora del contenidor

## Tests públics

Hi ha una suite pública de regressió pensada per protegir la lògica de transformació, l'exportació a Excel, l'empaquetat ZIP i alguns fluxos HTTP bàsics sense incloure PDFs privats al repositori.

Execució ràpida:

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements-dev.txt
pytest
```

La fidelitat real de l'extracció de PDFs d'Esfer@ continua requerint proves manuals o un corpus privat fora del repositori públic.

## Estructura del projecte

```text
.
├── app.py                                # Aplicació web Flask
├── Dockerfile                            # Imatge Docker de la web
├── requirements.txt                      # Dependències Python
├── templates/                            # Plantilles HTML de la web i /admin
│   ├── index.html                        # Interfície pública de conversió
│   ├── admin_login.html                  # Pantalla de login d'administració
│   └── admin_dashboard.html              # Tauler d'administració
├── src/
│   ├── audit.py                          # Registre SQLite de treballs i fitxers
│   ├── conversion_service.py             # Flux reutilitzable de conversió
│   ├── notifier.py                       # Notificacions d'error
│   ├── pdf_processor.py                  # Extracció de taules i metadades del PDF; detecció del format d'acta
│   ├── card_layout_processor.py          # Lectura del format d'acta 2026-2027 (fitxes per MP)
│   ├── data_processor.py                 # Neteja i transformació de dades
│   ├── grade_processor.py                # Lògica de qualificacions
│   ├── excel_processor.py                # Generació del fitxer Excel principal i del full Resum opcional
│   ├── summary_generator.py              # Generació de resums per CLI
│   └── data/
│       └── mp_code_names.json            # Catàleg intern de codis MP i noms amigables per al full Resum
├── scripts/
│   ├── cleanup_failed_uploads.py         # Neteja automàtica de fallades conservades
│   ├── run-local-web.sh.example          # Plantilla d'arrencada local
│   ├── run-retention-cleanup.sh.example  # Helper de neteja per a servidor
│   ├── install-retention-cron.sh.example # Instal·lador de cron per a neteja
│   └── esfera2excel-retention.logrotate.example # Rotació del log de neteja
├── .env.local.example                    # Variables d'entorn locals de mostra
├── data/                                 # Base SQLite i dades persistides de la web
├── failed_uploads/                       # Errors conservats temporalment per la web
├── 01_source_pdfs/                       # Entrada de compatibilitat per a la via CLI antiga
├── 02_extracted_data/                    # Sortida Excel de compatibilitat per a la via CLI antiga
├── 03_final_grade_summaries/             # Resums de compatibilitat per a la via CLI antiga
├── original_pdf_files/                   # Carpeta opcional per a proves manuals, ignorada per Git
└── esfera-acta-extractor.py              # Punt d'entrada de la via CLI antiga
```

## Inici ràpid local amb Docker

### Opció recomanada

1. Crea el fitxer local privat:

```bash
cp .env.local.example .env.local
```

2. Crea el script local privat:

```bash
cp scripts/run-local-web.sh.example run-local-web.sh
chmod +x run-local-web.sh
```

3. Executa'l:

```bash
./run-local-web.sh
```

4. Obre:

- `http://127.0.0.1:8000/`
- `http://127.0.0.1:8000/admin/login`

Comportament del primer llançament:

- si `TELEGRAM_BOT_TOKEN` o `TELEGRAM_CHAT_ID` encara tenen el valor de plantilla, l'script te'ls demanarà i els desarà a `.env.local`
- el contenidor local creat per aquest script s'anomena `esfera2excel-web-local`

Els fitxers `run-local-web.sh` i `.env.local` estan ignorats per Git.

### Execució Docker manual

També pots arrencar la web sense el helper:

```bash
docker build -t esfera2excel-web .

docker run --rm -p 8000:8000 \
  -e SECRET_KEY=canvia-aquesta-clau \
  -e ADMIN_USERNAME=marcos \
  -e ADMIN_PASSWORD=canvia-aquesta-contrasenya \
  -e TELEGRAM_BOT_TOKEN=123456:ABCDEF \
  -e TELEGRAM_CHAT_ID=123456789 \
  -e AUDIT_DB_PATH=/app/data/conversion_audit.sqlite3 \
  -e FAILURE_ROOT=/app/failed_uploads \
  -v "$(pwd)/data:/app/data" \
  -v "$(pwd)/failed_uploads:/app/failed_uploads" \
  esfera2excel-web
```

## Configuració

Variables principals:

| Variable | Descripció | Valor per defecte |
|---|---|---|
| `SECRET_KEY` | Clau de sessió de Flask per a `/admin` | `change-me-before-production` |
| `ADMIN_USERNAME` | Usuari de l'àrea `/admin` | `admin` |
| `ADMIN_PASSWORD` | Contrasenya de l'àrea `/admin` | `change-me` |
| `MAX_UPLOAD_SIZE_MB` | Mida màxima de pujada | `50` |
| `AUDIT_DB_PATH` | Ruta de la base SQLite | `./data/conversion_audit.sqlite3` |
| `FAILURE_ROOT` | Directori on es conserven errors | `./failed_uploads` |
| `UPLOAD_ROOT` | Directori temporal de treball | `/tmp/esfera-acta-extractor` |

Notificacions:

| Variable | Ús |
|---|---|
| `TELEGRAM_BOT_TOKEN` | Token del bot de Telegram |
| `TELEGRAM_CHAT_ID` | Chat ID receptor |
| `SMTP_HOST`, `SMTP_PORT`, `SMTP_USERNAME`, `SMTP_PASSWORD` | Configuració SMTP |
| `SMTP_USE_TLS`, `SMTP_USE_SSL` | Transport SMTP |
| `ALERT_FROM_EMAIL`, `ALERT_TO_EMAIL` | Remitent i destinatari de correu |
| `ALERT_WEBHOOK_URL` | Webhook genèric alternatiu |

Política de retenció:

| Variable | Ús | Valor recomanat |
|---|---|---|
| `FAILURE_RETENTION_DAYS` | Dies màxims de conservació | `30` |
| `FAILURE_MAX_SIZE_MB` | Límit de mida total de `failed_uploads` | `1024` |

## Com funciona la web

### Per a un PDF

- es rep el fitxer
- es converteix a un únic Excel
- si l'usuari ho marca al formulari, el `.xlsx` inclou també un full `Resum`
- l'usuari descarrega el `.xlsx`
- el fitxer pujat i el directori temporal s'eliminen després

### Per a un ZIP

- es descomprimeixen només els PDFs vàlids
- es converteix cada PDF a Excel
- es genera un ZIP final amb tots els `.xlsx`
- el ZIP original i el directori temporal s'eliminen després

### Per a diversos PDFs seleccionats

- la UI permet afegir fitxers en diverses vegades abans d'enviar-los
- els PDFs seleccionats es processen com un únic lot
- el resultat es descarrega com a `selected_files-converted.zip`
- si alguns fitxers fallen però n'hi ha d'altres que es poden convertir, es retorna el ZIP amb els fitxers correctes i la UI mostra l'avís corresponent
- si fallen tots els fitxers del lot, no es genera cap ZIP i es mostra un missatge d'error

### En cas d'error

- la interfície pública mostra un missatge genèric i amigable
- l'error tècnic queda registrat a l'àrea `/admin`
- es conserva un directori de depuració amb:
  - el fitxer font fallit
  - qualsevol sortida parcial
  - `failure.log`

## Àrea d'administració

La ruta és `/admin`.

Inclou:

- resum de treballs i fitxers
- estat de les conversions
- hora de creació i retorn
- errors registrats
- descàrrega del fitxer font conservat
- descàrrega del `failure.log`
- eliminació manual dels artefactes d'un error

Observacions:

- la interfície d'administració està en anglès
- els timestamps registrats es desen en UTC

## Notificacions d'error

L'opció recomanada és Telegram.

Flux mínim:

1. crea un bot amb `@BotFather`
2. obtén el token
3. envia un missatge al bot
4. obtén el `chat_id`
5. defineix `TELEGRAM_BOT_TOKEN` i `TELEGRAM_CHAT_ID`

Quan falla una conversió, l'aplicació pot enviar:

- `job_id`
- nom del fitxer
- tipus de petició
- error principal
- ruta del directori de depuració

## Conservació i neteja de fallades

### Esborrat manual

Des de `/admin` pots esborrar els artefactes conservats d'un error una vegada revisat.

### Script de neteja

Pots executar:

```bash
python3 scripts/cleanup_failed_uploads.py --retention-days 30 --max-size-mb 1024
```

Mode de prova:

```bash
python3 scripts/cleanup_failed_uploads.py --dry-run
```

### Execució dins del contenidor en producció

```bash
docker exec esfera2excel-web python scripts/cleanup_failed_uploads.py --retention-days 30 --max-size-mb 1024
```

### Helper i cron

Helper per a servidor:

```bash
cp scripts/run-retention-cleanup.sh.example /usr/local/bin/esfera2excel-retention-cleanup
chmod +x /usr/local/bin/esfera2excel-retention-cleanup
```

Instal·lador de `cron` a partir del mateix `.env.local`:

```bash
cp scripts/install-retention-cron.sh.example /usr/local/bin/esfera2excel-install-retention-cron
chmod +x /usr/local/bin/esfera2excel-install-retention-cron
ENV_FILE=/ruta/al/.env.local CONTAINER_NAME=esfera2excel-web /usr/local/bin/esfera2excel-install-retention-cron
```

Exemple de cron diari:

```cron
30 3 * * * CONTAINER_NAME=esfera2excel-web FAILURE_RETENTION_DAYS=30 FAILURE_MAX_SIZE_MB=1024 /usr/local/bin/esfera2excel-retention-cleanup >> /var/log/esfera2excel-retention.log 2>&1
```

Recomanació operativa:

- usa `FAILURE_RETENTION_DAYS` com a regla principal
- usa `FAILURE_MAX_SIZE_MB` com a límit de seguretat
- conserva l'esborrat manual per als casos que ja hagis investigat

Per evitar que el log del `cron` cresca sense límit, pots instal·lar també una regla de `logrotate`:

```bash
cp scripts/esfera2excel-retention.logrotate.example /etc/logrotate.d/esfera2excel-retention
```

## Desplegament recomanat

### Objectiu

Desplegar la web a `https://esfera2excel.marcos-a.com` darrere d'un proxy invers, amb el contenidor escoltant a `127.0.0.1:8000`.

### Persistència

Munta com a volums persistents:

- `/app/data`
- `/app/failed_uploads`

Configura també:

- `AUDIT_DB_PATH=/app/data/conversion_audit.sqlite3`
- `FAILURE_ROOT=/app/failed_uploads`

### Proxy invers

Exemple mínim amb Nginx:

```nginx
server {
    server_name esfera2excel.marcos-a.com;

    location / {
        proxy_pass http://127.0.0.1:8000;
        proxy_set_header Host $host;
        proxy_set_header X-Forwarded-For $proxy_add_x_forwarded_for;
        proxy_set_header X-Forwarded-Proto $scheme;
    }
}
```

El proxy ha de:

- servir `https://esfera2excel.marcos-a.com/`
- servir també `https://esfera2excel.marcos-a.com/admin`
- acabar TLS
- propagar `X-Forwarded-For`

### Comanda tipus de producció

El repositori inclou un `docker-compose.yml` per a producció:

```bash
cp .env.local.example .env.prod
# edita .env.prod amb els secrets reals (SECRET_KEY, ADMIN_PASSWORD, etc.)

docker compose up -d --build
```

Per defecte publica el servei a `127.0.0.1:8088` i persisteix les dades a
`/srv/data/esfera2excel/{data,failed_uploads}`. Es pot sobreescriure:

```bash
HOST_PORT=8000 \
DATA_DIR=/ruta/persistent/data \
FAILED_UPLOADS_DIR=/ruta/persistent/failed_uploads \
ENV_FILE=/ruta/al/.env.prod \
docker compose up -d --build
```

El `docker-compose.yml` ja defineix `restart: unless-stopped`, un
`healthcheck` contra `/health`, i un driver de logs `json-file` limitat a
`max-size: 10m` / `max-file: 5`, per garantir que el contenidor es recupera
sol després d'un reinici del host o d'un penjat del procés, i que els logs
no creixen sense límit.

Bones pràctiques:

- no incrustis secrets a la imatge
- no exposis el port directament a internet si hi ha proxy invers
- canvia sempre `SECRET_KEY` i `ADMIN_PASSWORD`
- desplega sempre amb `docker compose`, no amb `docker run` manual: sense una
  política de reinici declarada, el contenidor no torna a arrencar sol
  després d'un reinici del host (això va causar una caiguda real el
  2026-07-08)

## Rutes HTTP útils

| Ruta | Ús |
|---|---|
| `/` | Interfície pública |
| `/health` | Comprovació bàsica de salut |
| `/convert` | Inici de la conversió |
| `/convert/status/<job_id>` | Estat i progrés |
| `/convert/download/<job_id>` | Descàrrega del resultat |
| `/admin/login` | Accés d'administració |
| `/admin` | Tauler d'administració |

## Resolució de problemes

### El contenidor arrenca però no es pot iniciar sessió a `/admin`

Comprova:

- `ADMIN_USERNAME`
- `ADMIN_PASSWORD`
- `SECRET_KEY`

### Les alertes de Telegram no arriben

Comprova:

- que el bot existeix
- que li has enviat un missatge
- que `TELEGRAM_BOT_TOKEN` és correcte
- que `TELEGRAM_CHAT_ID` és correcte

### Els errors no desapareixen mai del servidor

Comprova:

- si has programat la neteja automàtica
- si `FAILURE_RETENTION_DAYS` i `FAILURE_MAX_SIZE_MB` estan definits
- si el `cron` s'està executant realment

## Via CLI antiga

El projecte manté la via CLI original per processar carpetes locals.

Entrades i sortides:

- entrada: `01_source_pdfs`
- sortida principal: `02_extracted_data`
- resums: `03_final_grade_summaries`

Execució amb Docker:

```bash
docker build -t esfera2excel .
docker run --rm -v "$(pwd):/app" esfera2excel python esfera-acta-extractor.py
```

La via CLI és útil per a proves o ús local tècnic, però no és la via recomanada per a desplegament.

## Desenvolupament

Llibreries principals:

- `Flask`
- `gunicorn`
- `pandas`
- `pdfplumber`
- `openpyxl`
- `rich`

## Contribució

1. Fes un fork del repositori.
2. Crea una branca de treball.
3. Fes els canvis.
4. Obre una pull request.

## Llicència

Aquest projecte es distribueix sota la llicència GNU GPL-3.0. Consulta [`LICENSE`](LICENSE).

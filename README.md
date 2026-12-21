# Survey_bot

Script, der laver et første overblik over et SurveyXact-spørgeskema som en KU-PowerPoint. Scriptet virker på alle SurveyXact-eksporter, og intet er knyttet til et bestemt spørgeskema. Fritekstsvar kan valgfrit behandles lokalt med en sprogmodel. De bruges i REKSTAB Analyse som et hurtigt udgangspunkt, før resultaterne videre bearbejdes. 

| Fil | Indhold |
|---|---|
| `survey_to_pptx.py` | Læser eksporten og laver PowerPoint-filen |
| `fritekst_llm.py` | Emner og citater fra fritekst (kun med `--fritekst`) |

## Hent scriptet

Scriptet ligger i dette repo. Du kan få det på to måder.

### Med Git
I Positron: tryk `Ctrl+Shift+P`, vælg `Git: Clone`, indsæt `https://github.com/REKSTAB-analyse/Survey_bot`, vælg en mappe, og åbn den bagefter. Eller i en terminal:

```
git clone https://github.com/REKSTAB-analyse/Survey_bot
```

Hent senere rettelser med `Git: Pull` i Positron eller `git pull` i terminalen.

### Uden Git

Klik på den grønne knap **Code** øverst på repo-siden, og vælg **Download ZIP**. Pak filen ud i en mappe. Er repoet privat, skal du være logget ind på GitHub og have adgang til REKSTAB-analyse. Vil du have en nyere version senere, så hent ZIP-filen igen og erstat scriptfilerne (`survey_to_pptx.py` og `fritekst_llm.py`).

### Installér pakkerne (én gang)

Skriv i en terminal (i Positron: `Ctrl+Shift+P` og vælg `Terminal: Create New Terminal`):

```
python -m pip install python-pptx matplotlib
```

Bruger du `--fritekst`, skal du også følge opsætningen under "Fritekst med lokal LLM" længere nede.

PowerPoint-skabelonen følger ikke med repoet. Den hentes automatisk fra [KU_skabeloner](https://github.com/REKSTAB-analyse/KU_skabeloner) første gang, du kører scriptet.

PowerPoint-skabelonen følger ikke med repoet. Den hentes automatisk fra [KU_skabeloner](https://github.com/REKSTAB-analyse/KU_skabeloner) første gang, du kører scriptet.

## Krav 
- Python 3 og pakkerne fra "Installér pakkerne" ovenfor. Der bruges ikke pandas.
- KU's PowerPoint-skabelon (`ku_skabelon.pptx`). Den hentes automatisk første gang (kræver internet) og gemmes ved siden af scriptet. Kan den ikke hentes, bruges en tom præsentation. Hent den nyeste version med `--opdater-skabelon`.
- Kun til fritekst: `numpy` og [Ollama](https://ollama.com) med to modeller.

## Data 

Eksportér tre filer fra SurveyXact, og vælg **CSV EU Unicode** som filformat. Læg dem i samme mappe. Scriptet læser tab-separerede filer i UTF-16 eller UTF-8:

- `structure.csv`: spørgsmålstyper, spørgsmålstekster og svarmuligheder
- `labels.csv`: kode og svartekst
- `dataset.csv`: selve besvarelserne som koder

Scriptet leder efter filerne i den mappe, du kører det fra, i en undermappe kaldet `csv`, og i en mappe kaldet `csv` ved siden af scriptets mappe (som SurveyXact-eksporten hedder). Angiv en anden mappe med `--input`.

## Kom i gang
```
python survey_to_pptx.py --input data --output resultater.pptx
```
Kør scriptet i en terminal (ikke i Positrons konsol, hvor valgene ikke kan angives) og stå i mappen med SurveyXact-filerne. Ligger scriptet et andet sted, skriv hele stien til det, f.eks. `python C:\sti\til\survey_to_pptx.py`.



| Valg | Betydning |
|---|---|
| `--input` | Mappe med de tre filer (standard: se "Data") |
| `--output` | PowerPoint-filen (standard: `Survey_resultater.pptx` i input-mappen) |
| `--titel`, `--undertitel` | Teksten på forsiden |
| `--skabelon` | Anden skabelon end standarden |
| `--opdater-skabelon` | Hent seneste skabelon fra GitHub (overskriver den lokale) |
| `--config` | JSON-fil med survey-specifikke rettelser (se nedenfor) |
| `--kun-fuldfoerte` | Medtag kun besvarelser med status "Gennemført" |
| `--fritekst` | Analysér fritekst lokalt (se nedenfor) |
| `--fritekst-mappe` | Hvor `fritekst_*.json` gemmes (standard: ved output) |

Uden `--kun-fuldfoerte` medtages alle besvarelser med mindst ét svar.
Antallet står på sliden "Om besvarelserne".

## Sådan genkendes spørgsmålene

Spørgsmålstyperne findes automatisk ud fra `structure.csv` og `labels.csv`:

| Type | Genkendes som | Slide |
|---|---|---|
| batteri | Lukkede spørgsmål med samme skala og fælles indledning | Stablede søjler |
| enkelt | Ét lukket spørgsmål | Søjler pr. svarmulighed |
| flere | Flervalgsspørgsmål | Søjler med andel pr. svar |
| tal | Åbent talfelt | Antal, gennemsnit, median, min. og maks. |
| fritekst | Åbent tekstfelt | Emner med citater (kun med `--fritekst`) |

Skalaer, hvor retningen kan genkendes (fx "uenig" til "enig"), får rød-blå farver med rød som den negative ende. Øvrige får én farve. Titlen på hvert slide er spørgsmålets første sætning. Hele spørgsmålsteksten står i notefeltet.

## Config

Survey-specifikke rettelser lægges i en valgfri JSON-fil, aldrig i scriptet:

```json
{
  "titler": {"s_1_1_oko": "Serviceniveau"},
  "label_rettelser": {"s_1_*": {"5": "Meget enig"}},
  "ved_ikke_koder": [99],
  "ekskluder": ["intern_variabel"],
  "maks_citater": 3,
  "fritekst": {"llm_model": "gemma4:e4b", "antal_temaer": 5}
}
```
- `titler`: egen slide-titel, med spørgsmålets første variabel som nøgle
- `label_rettelser`: ret forkerte svartekster, variabelnavnet må indeholde `*`
- `ekskluder`: variabler, der ikke skal med

Hvis to koder har samme tekst  i `labels.csv`, skriver scriptet en advarsel og sætter koden i parentes efter teksten. Ret i så fald med `label_rettelser`.

## Fritekst med lokal LLM

Opsætning (én gang):

```
ollama pull embeddinggemma
ollama pull gemma4:e4b
python -m pip install numpy
```

Kør derefter med `--fritekst`. Alt kører på maskinen, og intet sendes til eksterne tjenester. Scriptet nægter at bruge en Ollama-adresse, der ikke er lokal. 

Sådan virker det: 

1. Svarene deles i sætninger. Meget korte sætninger udelades.
2. Hver sætning omsættes til en vektor (`embeddinggemma`)
3. Vektorerene grupperes med k-means, og antal emner (3-8) vælges automatisk.
4. De tre sætninger nærmest hvert emnes midte vises ordret som citater, højest et citat pr. respondent.
5. Sprogmodellen giver kun emnet en kort titel. Den vælger ikke citater.

Er der under 30 sætninger, laves der ingen emner. Så vises de tre mest typiske sætninger under en samlet titel. Sætninger, der kun er skrevet med versaler, gøres til normal skrift. Det er den eneste ændringer af citaternes ordlyd. 

Resultatet gemmes som `fritekst_<variabel>.json`. Ret titler og citater i filen, før du kører scriptet igen. Findes filen, bruges den i stedet for en ny analyse. Slet den for at køre analysen forfra. Alle indstillinger (modeller, antal emner, grænser) står øverst i `fritekst_llm.py` og kan overskrives under `"fritekst"` i config.

## Brug på en ny survey

1. Eksportér `structure.csv`, `labels.csv` og `dataset.csv` fra SurveyXact med filformatet **CSV EU Unicode**.
2. Kør scriptet og læs advarslerne.
3. Opret en config-fil, hvis titler eller labels skal rettes, og kør igen med `--config`.








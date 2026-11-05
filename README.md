# Survey_bot

Script, der laver et første overblik over et SurveyXact-spørgeskema som en KU-PowerPoint. Scriptet virker på alle SurveyXact-eksporter, og intet er knyttet til et bestemt spørgeskema. Fritekstsvar kan valgfrit behandles lokalt med en sprogmodel. De bruges i REKSTAB Analyse som et hurtigt udgangspunkt, før resultaterne videre bearbejdes. 

| Fil | Indhold |
|---|---|
| `survey_to_pptx.py` | Læser eksporten og laver PowerPoint-filen |
| `fritekst_llm.py` | Emner og citater fra fritekst (kun med `--fritekst`) |

## Krav 

- Python 3 og de pakker, der importeres øverst i `survey_to_pptx.py`
  (bl.a. `python-pptx`). Der bruges ikke pandas.
- KU's PowerPoint-skabelon (`ku_skabelon.pptx`, stien står i `TEMPLATE`).
  Findes den ikke, bruges en tom præsentation.
- Kun til fritekst: `numpy` og [Ollama](https://ollama.com) med to modeller.

## Data 

Eksportér tre filer fra SurveyXact og læg dem i samme mappe (tab-separeret,
UTF-16 eller UTF-8):

- `structure.csv`: spørgsmålstyper, spørgsmålstekster og svarmuligheder
- `labels.csv`: kode og svartekst
- `dataset.csv`: selve besvarelserne som koder

Standardmappen står i `DATA_MAPPE`. Koden `99` behandles som "ved ikke" og indgår ikke i procentberegningerne (kan ændres i config).

## Kom i gang
```
python survey_to_pptx.py --input data --output resultater.pptx
```
| Valg | Betydning |
|---|---|
| `--input` | Mappe med de tre filer |
| `--output` | Navn på PowerPoint-filen |
| `--titel`, `--undertitel` | Teksten på forsiden |
| `--skabelon` | Anden skabelon end standarden |
| `--config` | JSON-fil med survey-specifikke rettelser (se nedenfor) |
| `--kun-fuldfoerte` | Medtag kun besvarelser med status "Gennemført" |
| `--fritekst` | Analysér fritekst lokalt (se nedenfor) |
| `--fritekst-mappe` | Hvor `fritekst_*.json` gemmes (standard: ved output) |
| `--proces-slide` | Lav kun ét slide, der viser fritekstprocessen |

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
pip install numpy
```

Kør derefter med `--fritekst`. Alt kører på maskinen, og intet sendes til eksterne tjenester. Scriptet nægter at bruge en Ollama-adresse, der ikke er lokal. 

Sådan virker det: 

1. Svarene deles i sætninger. Meget korte sætninger udelades.
2. Hver sætning omsættes til en vektor (`embeddinggemms`)
3. Vektorerene grupperes med k-means, og antal emner (3-8) vælges automatisk.
4. De tre sætninger nærmest hvert emnes midte vises ordret som citater, højest et citat pr. respondent.
5. Sprogmodellen giver kun emnet en kort titel. Den vælger ikke citater.

Er der under 30 sætninger, laves der ingen emner. Så vises de tre mest typiske sætninger under en samlet titel. Sætninger, der kun er skrevet med versaler, gøres til normal skrift. Det er den eneste ændringer af citaternes ordlyd. 

Resultatet gemmes som `fritekst_<variabel>.json`. Ret titler og citater i filen, før du kører scriptet igen. Findes filen, bruges den i stedet for en ny analyse. Slet den for at køre analysen forfra. Alle indstillinger (modeller, antal emner, grænser) står øverst i `fritekst_llm.py` og kan overskrives under `"fritekst"` i config.

## Brug på en ny survey

1. Eksportér `structure.csv`, `labels.csv` og `dataset.csv` fra SurveyXact.
2. Kør scriptet og læs advarslerne.
3. Opret en config-fil, hvis titler eller labels skal rettes, og kør igen med `--config`.








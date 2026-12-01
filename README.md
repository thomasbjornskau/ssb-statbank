# Statistikkbanken – systemer og dataflyt

En interaktiv nettside for alle som jobber med Statistikkbanken i SSB. Den viser hvilke systemer som inngår, hvordan tallene flyter mellom dem, og hvordan bildet har endret seg over tid og hva som er planlagt.

Utgangspunktet er tegningen *Statistikkbanken struktur v1.2*, supplert med åpne kilder (ssb.no, scb.se, GitHub) og tiltakene i *Veikart for utvikling i SSB*.

## Fire visninger

| Visning | Hva den viser |
|---|---|
| **Oversikt** | Seks soner fra innlasting til bruk, med systemene i hver sone og antall dataflyter mellom sonene. Pek på et system for å se hvor dataene går. |
| **Sone** | Systemene i én sone, med naboene de henter fra og leverer til, og hva som flyter langs hver pil. |
| **Tidslinje** | Når systemene har vært i bruk, hendelser fra 1993 til i dag og to be-løsninger fram mot 2032. |
| **Forvaltning** | Hva som mangler eller må sjekkes, alle komponenter i en tabell og endringsloggen. |

Årsvelgeren viser systemene slik de var (eller er planlagt) et gitt år. «Vis to be» tar med planlagte løsninger.

## Filer

| Fil | Hva |
|---|---|
| `index.html` | Hele appen. Ingen byggesteg. |
| `statbank.xlsx` | Datasettet. Appen leser denne fila. |
| `kilde/` | Skript som bygger startdatasettet og `index.html` på nytt. Trengs ikke til vanlig. |

## Slik endrer du innholdet

1. Gjør endringene i appen (+ Ny komponent, Endre, Slett, + Ny dataflyt, + Hendelse) eller direkte i Excel.
2. Endringer i appen lagres foreløpig **bare i din nettleser**.
3. Trykk **Last ned Excel** og erstatt `statbank.xlsx` i repoet med en kort commit-melding.
4. Trykk **Forkast lokale endringer** for å se den publiserte versjonen.

Hver endring i appen skrives i arket *Endringslogg* med navn og tidspunkt.

## Datamodell

| Ark | Innhold |
|---|---|
| Soner | De seks sonene. Endres bare av forvalter. |
| Komponenter | Ett system eller brukerperspektiv per rad. Felter: ID, navn, sone, type, status, i bruk fra/til, erstattes av, beskrivelse, brukere, grensesnitt, teknologi, tilgang, eier, dokumentasjon, kildekode, kilde, sikkerhet, merknad. |
| Dataflyt | Én pil per rad: fra, til, retning, hva som flyter, status, år, sikkerhet. |
| Hendelser | Tidslinjen. Dato kan være år, måned eller dag. Komponent er valgfri. |
| Endringslogg | Fylles av appen. |

**Status:** I drift · Under utfasing · Planlagt (to be) · Avviklet
**Sikkerhet:** Bekreftet · Antatt · Må sjekkes. Oppgi alltid kilde.

ID-ene (f.eks. `PXWEB2`, `DB`) er stabile og brukes på tvers av arkene. Ikke endre en ID som er i bruk.

## Viktig: siden er offentlig

GitHub Pages er åpent for alle. Ikke legg inn servernavn, adresser, brukernavn, tilgangsdetaljer eller andre opplysninger som ikke tåler å være offentlige.

## Teknisk

Én HTML-fil med vanlig JavaScript. Excel leses og skrives med [SheetJS](https://sheetjs.com) fra CDN. Uten nettverk viser appen et innebygd startdatasett. Farger, soner og lister justeres i `CONFIG` øverst i skriptet.

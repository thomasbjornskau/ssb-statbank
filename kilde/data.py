"""Startdatasett for ssb-statbank. Bygger statbank.xlsx og data.json.

Kilder: tegningen «Statistikkbanken struktur v1.2» (retningsgivende), ssb.no og GitHub (åpne kilder),
og «Veikart for utvikling i SSB» for to be-tiltak. Usikre opplysninger er merket «Antatt» eller «Må sjekkes».
"""
import json, sys
from datetime import date
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation

TODAY = date.today().isoformat()
TEGNING = "Tegningen Statistikkbanken struktur v1.2"
VEIKART = "Veikart for utvikling i SSB (2026)"

SONER = [
 ("INN", 1, "Innlasting og transport", "Der tallene kommer inn: fra produksjonsløpene i fagseksjonene, fra KOSTRA og fra Dapla. SOS ruter data inn og ut av basen."),
 ("ADM", 2, "Administrasjon og metadata", "Der tabeller, menyer, klassifikasjoner og variabeldefinisjoner opprettes og kobles til tallene."),
 ("LAGRING", 3, "Lagring", "Databasen som holder tall og metadata for alle statistikkbanktabeller, både intern og ekstern bank."),
 ("UTTAK", 4, "Uttak og tjenester", "Kode og API-er som henter tall og metadata ut av basen og leverer dem videre."),
 ("FORMIDLING", 5, "Formidling", "Grensesnittene og kanalene der brukerne møter tallene: Statistikkbanken, ssb.no og feeder."),
 ("BRUK", 6, "Bruk og mottakere", "Hvordan tallene faktisk brukes – av personer, av systemer og av Eurostat."),
]

UTEN, MED, UTENFOR, BRUKER = "System uten brukergrensesnitt", "System med brukergrensesnitt", "Utenforliggende system", "Brukerperspektiv"

# (ID, Navn, Sone, Type, Status, Fra, Til, Erstattes av, Beskrivelse, Brukere, Grensesnitt, Teknologi, Tilgang, Eier, Dokumentasjon, Kildekode, Kilde, Sikkerhet, Merknad)
K = [
 ("DB","Databasen","LAGRING",UTEN,"I drift","2002","","STATBANK-DAPLA",
  "Oracle-database der tall og metadata til alle statistikker lagres. Inneholder skjema, intern bank (kun ansatte har tilgang) og ekstern bank (publiserte statistikkbanktabeller).",
  "Alle systemer i Statistikkbanken","Ingen (leses via PCAxis.SQL og Statbank service)","Oracle","Intern","","https://www.ssb.no/statbank","",
  TEGNING+"; ssb.no (teknologien i SSB: Statistikkbanken etablert 2002)","Bekreftet","Tegningen oppgir ca. 8 000 tabeller; ssb.no oppgir 7 500 publiserte tabeller (2025)."),
 ("ADM","Adm. grensesnitt","ADM",MED,"I drift","","","",
  "Her opprettes tabeller og kodelister. Kobling av tabeller mot emner, og visningsmodus for internt og eksternt oppdateres. Manuell innlasting av tall kan gjøres direkte her. Metadatahåndtering.",
  "Statistikkansvarlige, forvaltere av Statistikkbanken","Brukergrensesnitt","","Intern","","","",TEGNING,"Bekreftet",""),
 ("KLASS","KLASS","ADM",UTENFOR,"I drift","","","",
  "Klassifikasjoner (offisielle kodeverk) og kodelister. Unik ID knyttes til tabell i Adm. grensesnitt for visning i PxWeb.",
  "Statistikkprodusenter, eksterne brukere via API","Web + REST-API (JSON, XML, CSV)","Spring Boot, Vaadin (forvaltning)","Begge","Metadata (metadata@ssb.no)",
  "https://www.ssb.no/klass","https://github.com/statisticsnorway/klass",TEGNING+"; ssb.no/metadata/om-klass; GitHub statisticsnorway/klass","Bekreftet",""),
 ("VARDOK","Vardok","ADM",UTENFOR,"Under utfasing","","","VARDEF",
  "Variabeldefinisjoner. Unik ID legges på statbank-variabel i tabell i Adm. grensesnitt for visning i PxWeb.",
  "Statistikkprodusenter, eksterne lesere","Web","","Begge","Metadata","https://www.ssb.no/metadata/om-ssbs-variabelsystem","",
  TEGNING+"; ssb.no (sidene migreres til SSB Dataportal)","Antatt","At Vardok er under utfasing bygger på at Vardef har kobling Vardok→Vardef og at sidene migreres."),
 ("VARDEF","Vardef","ADM",UTENFOR,"I drift","","","",
  "Variabeldefinisjoner på Dapla, eid av Dapla-team. Har kobling fra Vardok-ID til Vardef.",
  "Dapla-team i SSB","Python-klient (dapla-toolbelt-metadata)","Dapla","Intern","Metadata",
  "https://statisticsnorway.github.io/dapla-toolbelt-metadata/dapla_metadata.variable_definitions.html","",
  "Dokumentasjon for dapla-toolbelt-metadata","Må sjekkes","Ikke med i tegningen. Startår og kobling mot Statistikkbanken må bekreftes."),
 ("MENY","Meny adm","ADM",MED,"I drift","","","",
  "Kobler statbank-tabeller til strukturen for visning i PxWeb og PxWebApi.",
  "Forvaltere av Statistikkbanken","Brukergrensesnitt","","Intern","","","",TEGNING,"Bekreftet",""),
 ("LASTELOGG","Lastelogg","ADM",MED,"I drift","","","",
  "Sender status på innlasting til statistikkansvarlig per e-post via Statbank service.",
  "Statistikkansvarlige","Brukergrensesnitt + e-post","","Intern","","","",TEGNING,"Bekreftet",""),
 ("INNLAST","Innlastingssystemer","INN",UTENFOR,"I drift","","","",
  "Selvbetjente innlastingsrutiner fra SAS-skript for å laste inn nye perioder av statbank-tabeller. Det jobbes med nye formater (R og Python).",
  "Statistikkansvarlige i fagseksjonene","Skript","SAS, R, Python","Intern","Fagseksjonene","","",TEGNING,"Bekreftet",""),
 ("KOMPIS","KOMPIS KOSTRA","INN",UTENFOR,"I drift","","","",
  "Behandlingssystem for KOSTRA-tall fra kommunene.",
  "KOSTRA-teamet","","","Intern","","","",TEGNING+"; ssb.no (KOSTRA i ordinær drift fra 2002)","Bekreftet",""),
 ("DAPLAFAG","Dapla fag","INN",UTENFOR,"I drift","","","",
  "Fagseksjonene kan laste data på eksisterende tabeller fra Dapla. Python-pakken dapla-statbank-client validerer og overfører data fra Dapla til Statistikkbanken.",
  "Statistikkansvarlige på Dapla","Python-klient","Python (dapla-statbank-client)","Intern","Fagseksjonene",
  "https://statisticsnorway.github.io/dapla-statbank-client/","https://github.com/statisticsnorway/dapla-statbank-client",
  TEGNING+"; PyPI dapla-statbank-client","Bekreftet",""),
 ("SOS","SOS","INN",UTEN,"I drift","","","",
  "Kan ses på som et API som sender og mottar data til riktig sted: enten til databasen fra KOMPIS, eller ut av Statistikkbanken til SDMX.",
  "Andre systemer","API","","Intern","","","",TEGNING,"Bekreftet",""),
 ("PCAXISSQL","Bibliotek .NET (PCAxis.SQL)","UTTAK",UTEN,"I drift","","","",
  "Kode som henter ut data fra databasen til brukergrensesnittet PxWeb og PxWebApi, både mot intern og ekstern Statistikkbank.",
  "PxWeb og PxWebApi","Kodebibliotek",".NET","Intern","","","",TEGNING+"; PxTools (nordisk samarbeid)","Bekreftet","Felles kodebase i PxTools-samarbeidet med SCB."),
 ("SBSERVICE","Statbank service","UTTAK",UTEN,"I drift","","","",
  "Vårt interne API for å lese i Statistikkbanken. Leverer data til bl.a. Tabellbygger, RSS og ssb.no.",
  "Interne systemer","Internt API","","Intern","","","",TEGNING,"Bekreftet",""),
 ("PXAPI1","PxWebApi v1","UTTAK",UTEN,"Under utfasing","","","PXAPI2",
  "API-et som er en del av PxWeb. Åpent API som eksterne bruker til å laste ned datasett maskin-til-maskin med POST-spørringer.",
  "Eksterne utviklere og systemer","REST-API (POST)","","Ekstern","","https://www.ssb.no/api/pxwebapi","",
  TEGNING+"; ssb.no/api (v1 tilgjengelig i en overgangsperiode)","Bekreftet","Startår og sluttdato er ikke fastsatt i kildene."),
 ("PXAPI2","PxWebApi v2","UTTAK",UTEN,"I drift","2025","","",
  "Statistikkbankens primære API, utviklet sammen med SCB. Støtter GET- og POST-spørringer, kraftigere filtrering og mer metadata. Gir tilgang til alle tabeller.",
  "Eksterne utviklere og systemer, PxWeb 2","REST-API (GET og POST)",".NET (PxTools)","Ekstern","",
  "https://www.ssb.no/api/pxwebapiv2","https://github.com/PxTools/PxWebApi","ssb.no/api; scb.se","Bekreftet","Lansert 1. oktober 2025."),
 ("APIFERDIG","API: ferdige datasett","UTTAK",UTEN,"Avviklet","2013","2025","PXAPI2",
  "Det første API-et til Statistikkbanken, med ferdige datasett av de mest brukte tabellene. Både fra admin, webvisning og API.",
  "Eksterne brukere","REST-API (JSON-stat 1)","","Ekstern","","https://www.ssb.no/api/ferdige-datasett--utfasing","",
  TEGNING+"; ssb.no/api (avviklet 31.12.2025)","Bekreftet","Startår 2013 bygger på at SSB har hatt åpne API-er siden 2013."),
 ("SDMX","SDMX-rapportering","UTTAK",MED,"I drift","","","",
  "Oppretter rapporteringstabeller i databasen via SOS. Henter tall fra basen og sender dem til Eurostat i SDMX-format.",
  "Seksjoner med rapporteringsplikt til Eurostat","Brukergrensesnitt","SDMX","Intern","","","",TEGNING,"Bekreftet",""),
 ("PXWEB1","PxWeb (2018)","FORMIDLING",MED,"Under utfasing","2018","","PXWEB2",
  "Det forrige brukergrensesnittet for å hente tall fra Statistikkbanken: opplisting, valgskjermbilde, tabellvisning og ulike funksjoner. Fortsatt tilgjengelig til PxWeb 2 har nok funksjonalitet.",
  "Alle brukere av Statistikkbanken","Web","PxWeb (SCB/SSB)","Ekstern","","https://www.ssb.no/statbank","",
  "ssb.no (nytt grensesnitt 9. januar 2018; PxWeb 2 primært fra 29.01.2026)","Bekreftet",""),
 ("PXWEB2","PxWeb 2","FORMIDLING",MED,"I drift","2025","","",
  "Statistikkbankens primære brukergrensesnitt, utviklet sammen med SCB. Lansert høsten 2025 og primært grensesnitt fra 29. januar 2026. Henter data via PxWebApi v2.",
  "Alle brukere av Statistikkbanken","Web","React/TypeScript (PxWeb2)","Ekstern","",
  "https://www.ssb.no/statbank/hvordan-bruke-statistikkbanken/pxweb2","https://github.com/PxTools/PxWeb2",
  "ssb.no; SSBs årsrapport 2025; scb.se","Bekreftet",""),
 ("APIKONSOLL","API-konsoll","FORMIDLING",MED,"I drift","","","",
  "Brukergrensesnitt for å bygge og teste spørringer mot PxWebApi.",
  "Eksterne utviklere","Web","","Ekstern","","","",TEGNING,"Må sjekkes","Uklart om konsollen videreføres for v2, eller om API-spørringen i PxWeb 2 tar over rollen."),
 ("CMS","CMS ssb.no","FORMIDLING",UTENFOR,"I drift","2013","","",
  "Mastersystem for hovedemner og delemner på ssb.no. Får oppdaterte tabeller ved hver frigiving via Tabellbygger og Statbank service.",
  "Redaktører i SSB (over 100), alle lesere av ssb.no","Web","Enonic XP","Ekstern","",
  "https://www.ssb.no","https://github.com/statisticsnorway/mimir",
  TEGNING+"; ssb.no (Nye ssb.no på Enonic, 2013); enonic.com","Bekreftet",""),
 ("TABELLBYGGER","Tabellbygger","FORMIDLING",UTENFOR,"I drift","2013","","",
  "Lager tabeller og diagrammer til CMS-et basert på ID fra lagret spørring i PxWeb. Oppdateres automatisk ved publisering.",
  "Redaktører og statistikkansvarlige","Brukergrensesnitt","","Intern","","","",TEGNING+"; ssb.no (teknologien i SSB, 2010–13)","Bekreftet",""),
 ("RSS","RSS","FORMIDLING",UTENFOR,"I drift","","","",
  "Genererer tre feeder, blant annet en feed over hvilke statbank-tabeller som er oppdatert.",
  "Eksterne abonnenter","RSS-feed","","Ekstern","","","",TEGNING,"Bekreftet",""),
 ("SB2002","Statistikkbanken, første grensesnitt","FORMIDLING",MED,"Avviklet","2002","2018","PXWEB1",
  "Det opprinnelige webgrensesnittet til Statistikkbanken, der brukere kunne definere egne tabeller.",
  "Alle brukere av Statistikkbanken","Web","","Ekstern","","","","ssb.no (teknologien i SSB; nytt grensesnitt 9. januar 2018)","Antatt","Navn og teknologi på det første grensesnittet bør bekreftes."),
 # Brukerperspektiver
 ("U-SKREDDERSOM","Skreddersøm","BRUK",BRUKER,"I drift","","","","Person velger variabler, lager tabell og tilpasser den.","Alle","","","Ekstern","","","",TEGNING,"Bekreftet",""),
 ("U-TABELL","Tabell i kontekst","BRUK",BRUKER,"I drift","","","","Person leser ferdig tabell eller diagram i kontekst på ssb.no.","Alle","","","Ekstern","","","",TEGNING,"Bekreftet",""),
 ("U-LAGRET","Lagret spørring","BRUK",BRUKER,"I drift","","","","Person lager tabell selv og lagrer uttrekket for senere eller annen bruk.","Alle","","","Ekstern","","","",TEGNING,"Bekreftet",""),
 ("U-APISPORRING","API-spørring","BRUK",BRUKER,"I drift","","","","Person velger variabler og bruker en definert API-spørring.","Alle","","","Ekstern","","","",TEGNING,"Bekreftet",""),
 ("U-APIKALL","API-kall","BRUK",BRUKER,"I drift","","","","Et system bruker en definert API-spørring til å hente data til en tjeneste.","Systemer","","","Ekstern","","","",TEGNING,"Bekreftet",""),
 ("U-EUROSTAT","Eurostat","BRUK",BRUKER,"I drift","","","","SSB-ansatt laster nye tall i databasen, som sendes videre til Eurostat i SDMX-format.","Eurostat","","","Ekstern","","","",TEGNING,"Bekreftet",""),
 # To be
 ("PX-DAPLA","PX-filer fra Dapla","INN",UTEN,"Planlagt","2026","","",
  "Lage PX-filer til Statistikkbanken direkte fra produksjonsløpene på Dapla.",
  "Statistikkansvarlige på Dapla","","Dapla, PX-formatet","Intern","","","",VEIKART+": «Lage PX-filer» (Formidling, 2026)","Antatt","Teknisk løsning er ikke beskrevet i veikartet."),
 ("STATBANK-DAPLA","Statistikkbanken i Dapla","LAGRING",UTEN,"Planlagt","2027","","",
  "Lagre nødvendige data og metadata for Statistikkbanken i Dapla (skylagring).",
  "Alle systemer i Statistikkbanken","","Dapla","Intern","","","",VEIKART+": «Støtte for skylagring i Statistikkbanken» (Formidling, 2027)","Antatt","Om Oracle-basen erstattes helt eller delvis, må avklares."),
]
KCOLS = ["ID","Navn","Sone","Type","Status","I bruk fra","I bruk til","Erstattes av","Beskrivelse","Brukere","Grensesnitt","Teknologi","Tilgang","Eier","Dokumentasjon","Kildekode","Kilde","Sikkerhet","Merknad","Sist endret","Endret av"]

# (Fra, Til, Retning, Hva flyter, Status, Fra år, Til år, Sikkerhet)
F = [
 ("INNLAST","DB","En vei","Nye perioder av statbank-tabeller (SAS, R, Python)","I drift","","","Bekreftet"),
 ("KOMPIS","SOS","En vei","KOSTRA-tall","I drift","","","Bekreftet"),
 ("DAPLAFAG","SOS","En vei","Data til eksisterende tabeller (dapla-statbank-client)","I drift","","","Bekreftet"),
 ("SOS","DB","En vei","Data til riktig tabell i basen","I drift","","","Bekreftet"),
 ("SDMX","SOS","Begge veier","Rapporteringstabeller og tall til SDMX","I drift","","","Bekreftet"),
 ("DB","SDMX","En vei","Tall til rapportering","I drift","","","Bekreftet"),
 ("SDMX","U-EUROSTAT","En vei","SDMX-filer","I drift","","","Bekreftet"),
 ("ADM","DB","Begge veier","Tabelldefinisjoner, kodelister og manuell innlasting","I drift","","","Bekreftet"),
 ("KLASS","ADM","En vei","Klassifikasjons-ID knyttet til tabell","I drift","","","Bekreftet"),
 ("VARDOK","ADM","En vei","Variabeldefinisjons-ID knyttet til variabel","Under utfasing","","","Bekreftet"),
 ("VARDEF","ADM","En vei","Variabeldefinisjoner (erstatter Vardok)","Planlagt","","","Må sjekkes"),
 ("MENY","DB","En vei","Menystruktur for tabellene","I drift","","","Bekreftet"),
 ("DB","LASTELOGG","En vei","Status på innlasting","I drift","","","Bekreftet"),
 ("LASTELOGG","SBSERVICE","En vei","E-postvarsel til statistikkansvarlig","I drift","","","Antatt"),
 ("DB","PCAXISSQL","En vei","Tall og metadata","I drift","","","Bekreftet"),
 ("DB","SBSERVICE","En vei","Tall og metadata","I drift","","","Bekreftet"),
 ("PCAXISSQL","PXWEB1","En vei","Tabeller til visning","Under utfasing","","","Bekreftet"),
 ("PCAXISSQL","PXAPI1","En vei","Tabeller til API","Under utfasing","","","Bekreftet"),
 ("PCAXISSQL","PXAPI2","En vei","Tabeller til API","I drift","2025","","Antatt"),
 ("PXAPI2","PXWEB2","En vei","Data og metadata til PxWeb 2","I drift","2025","","Bekreftet"),
 ("PXAPI1","APIKONSOLL","En vei","Spørringer og svar","I drift","","","Bekreftet"),
 ("SBSERVICE","CMS","En vei","Oppdaterte tabeller ved frigiving","I drift","2013","","Bekreftet"),
 ("SBSERVICE","TABELLBYGGER","En vei","Data til tabeller og diagrammer","I drift","2013","","Bekreftet"),
 ("TABELLBYGGER","CMS","En vei","Tabeller og diagrammer","I drift","2013","","Bekreftet"),
 ("SBSERVICE","APIFERDIG","En vei","Ferdige datasett","Avviklet","2013","2025","Bekreftet"),
 ("SBSERVICE","RSS","En vei","Oppdaterte tabeller","I drift","","","Bekreftet"),
 ("PXWEB1","U-SKREDDERSOM","En vei","Egendefinerte tabeller","Under utfasing","2018","","Bekreftet"),
 ("PXWEB2","U-SKREDDERSOM","En vei","Egendefinerte tabeller","I drift","2025","","Bekreftet"),
 ("PXWEB2","U-LAGRET","En vei","Lagrede spørringer","I drift","2025","","Bekreftet"),
 ("PXWEB1","U-LAGRET","En vei","Lagrede spørringer","Under utfasing","2018","","Bekreftet"),
 ("CMS","U-TABELL","En vei","Tabeller og diagrammer i artikler og statistikksider","I drift","2013","","Bekreftet"),
 ("APIKONSOLL","U-APISPORRING","En vei","API-spørringer","I drift","","","Bekreftet"),
 ("PXWEB2","U-APISPORRING","En vei","API-spørring for hver tabell kan lastes ned","I drift","2026","","Bekreftet"),
 ("PXAPI2","U-APIKALL","En vei","Data maskin-til-maskin","I drift","2025","","Bekreftet"),
 ("PXAPI1","U-APIKALL","En vei","Data maskin-til-maskin","Under utfasing","","","Bekreftet"),
 ("APIFERDIG","U-APIKALL","En vei","Ferdige datasett","Avviklet","2013","2025","Bekreftet"),
 ("SB2002","U-SKREDDERSOM","En vei","Egendefinerte tabeller","Avviklet","2002","2018","Antatt"),
 ("DB","SB2002","En vei","Tabeller til visning","Avviklet","2002","2018","Antatt"),
 ("PX-DAPLA","STATBANK-DAPLA","En vei","PX-filer og metadata","Planlagt","2027","","Antatt"),
 ("STATBANK-DAPLA","PXAPI2","En vei","Tall og metadata","Planlagt","2027","","Antatt"),
]
FCOLS = ["ID","Fra","Til","Retning","Hva flyter","Status","Fra år","Til år","Sikkerhet","Merknad","Sist endret","Endret av"]

# (Dato, Komponent, Type, Tittel, Beskrivelse, Kilde, Sikkerhet)
H = [
 ("1993","","Milepæl","Statistikk på diskett og CD-ROM i PC-AXIS","SSB distribuerer statistikk i PC-AXIS-formatet, utviklet av SCB. PX-formatet lever videre i Statistikkbanken.","https://www.ssb.no/a/histstat/div/div_45.pdf","Bekreftet"),
 ("1995-02","","Milepæl","ssb.no går på lufta","SSB er blant de første statistikkbyråene med eget nettsted.","https://www.ssb.no/omssb/ssbs-virksomhet/statistisk-sentralbyra-feirer-150-ar/tidslinje/artikler/ssb.no-30-ar","Bekreftet"),
 ("1998","","Milepæl","Fast publisering kl. 08.00","Ny statistikk publiseres på et fast tidspunkt, slik at alle får tilgang samtidig.","https://www.ssb.no/omssb/ssbs-virksomhet/statistisk-sentralbyra-feirer-150-ar/tidslinje/artikler/ssb.no-30-ar","Bekreftet"),
 ("2002","DB","Innført","Statistikkbanken etableres","Database med tabellene fra all SSB-statistikk, der brukerne kan definere egne tabeller. Utviklet sammen med svenske og danske kolleger.","https://www.ssb.no/omssb/ssbs-virksomhet/statistisk-sentralbyra-feirer-150-ar/teknologien-i-ssb","Bekreftet"),
 ("2013","CMS","Innført","Nye ssb.no","Ny teknisk infrastruktur med Enonic CMS, tabellbygger og statistikkregister. Statistikkbanken blir kilde for tallene på ssb.no, og SSB får åpne API-er.","https://www.ssb.no/omssb/ssbs-virksomhet/statistisk-sentralbyra-feirer-150-ar/teknologien-i-ssb","Bekreftet"),
 ("2018-01-09","PXWEB1","Innført","Nytt grensesnitt for Statistikkbanken","Ny teknisk plattform (PxWeb) og nytt design. API-spørringen vises i Statistikkbanken.","https://www.ssb.no/en/befolkning/artikler-og-publikasjoner/quicker-to-extract-the-figures-you-need","Bekreftet"),
 ("2018","","Milepæl","Arbeidet med skyplattform starter","SSB begynner å bygge en skyplattform på Google Cloud – det som blir Dapla.","https://www.ssb.no/omssb/ssbs-virksomhet/statistisk-sentralbyra-feirer-150-ar/teknologien-i-ssb","Bekreftet"),
 ("2025-10-01","PXAPI2","Innført","PxWebApi v2 lanseres","Nytt primært API, utviklet med SCB. Støtter GET-spørringer.","https://www.ssb.no/en/api","Bekreftet"),
 ("2025-10","PXWEB2","Innført","PxWeb 2 lanseres","Nytt brukergrensesnitt for Statistikkbanken, utviklet med SCB.","https://www.scb.se/px-web","Bekreftet"),
 ("2025-12-31","APIFERDIG","Avviklet","API med ferdige datasett avvikles","Erstattes av GET-spørringer i PxWebApi v2.","https://www.ssb.no/en/api","Bekreftet"),
 ("2026-01-29","PXWEB2","Endret","PxWeb 2 blir primært grensesnitt","Alle lenker til tabeller og lagrede spørringer går til det nye grensesnittet. Det gamle er fortsatt tilgjengelig.","https://www.ssb.no/statbank/hvordan-bruke-statistikkbanken/pxweb2","Bekreftet"),
 ("2026-05-26","PXWEB2","Endret","Lenker til klassifikasjoner og variabeldefinisjoner","Tabellene i PxWeb 2 lenker til statistikksiden, klassifikasjonsstandarder og variabeldefinisjoner.","https://www.ssb.no/statbank/hvordan-bruke-statistikkbanken/pxweb2","Bekreftet"),
 ("2026","PX-DAPLA","Plan","Lage PX-filer til Statistikkbanken","Tiltak i veikartet (Formidling, 2026).",VEIKART,"Antatt"),
 ("2027","STATBANK-DAPLA","Plan","Støtte for skylagring i Statistikkbanken","Lagre nødvendige data og metadata for banken i Dapla. Tiltak i veikartet (Formidling, 2027).",VEIKART,"Antatt"),
 ("2027","PXWEB1","Plan","Gammelt grensesnitt slås av","Når PxWeb 2 har fått nok funksjonalitet. Dato er ikke fastsatt.","https://www.ssb.no/statbank/hvordan-bruke-statistikkbanken/pxweb2","Må sjekkes"),
 ("2027","PXAPI1","Plan","PxWebApi v1 avvikles","SSB oppgir en overgangsperiode uten dato. SCB holder v1 åpent til årsskiftet 2026/2027.","https://www.ssb.no/omssb/tjenester-og-verktoy/api/px-api","Må sjekkes"),
 ("2028","","Plan","Publisering av PX-filer i Statistikkbanken","Tiltak i veikartet (Formidling, etter 2027).",VEIKART,"Antatt"),
 ("2028","","Plan","Statistikkbanken som nasjonal felleskomponent","Tiltak i veikartet (Formidling, etter 2027).",VEIKART,"Antatt"),
 ("2028","","Plan","Visuell Statistikkbank","Tiltak i veikartet (Formidling, etter 2027).",VEIKART,"Antatt"),
]
HCOLS = ["ID","Dato","Komponent","Type","Tittel","Beskrivelse","Kilde","Sikkerhet","Sist endret","Endret av"]
SCOLS = ["ID","Rekkefølge","Navn","Beskrivelse"]
LCOLS = ["Tidspunkt","Hvem","Handling","Objekt","ID","Detalj"]

LISTS = {
 "Type": [UTEN, MED, UTENFOR, BRUKER],
 "Status": ["I drift","Under utfasing","Planlagt","Avviklet"],
 "Tilgang": ["Intern","Ekstern","Begge"],
 "Sikkerhet": ["Bekreftet","Antatt","Må sjekkes"],
 "Retning": ["En vei","Begge veier"],
 "Hendelsestype": ["Innført","Endret","Utfaset","Avviklet","Plan","Milepæl"],
}

soner = [dict(zip(SCOLS, s)) for s in SONER]
komp = [dict(zip(KCOLS, list(k) + [TODAY, "Startdatasett"])) for k in K]
flyt = [dict(zip(FCOLS, [f"F{i+1:03d}", *f, "", TODAY, "Startdatasett"])) for i, f in enumerate(F)]
hend = [dict(zip(HCOLS, [f"H{i+1:03d}", *h, TODAY, "Startdatasett"])) for i, h in enumerate(H)]
logg = [dict(zip(LCOLS, [TODAY, "Startdatasett", "Opprettet", "Datasett", "", "Første versjon bygd fra tegningen v1.2, ssb.no og veikartet"]))]

# Konsistenssjekk
ids = {k["ID"] for k in komp}
for f in flyt: assert f["Fra"] in ids and f["Til"] in ids, f
for k in komp: assert not k["Erstattes av"] or k["Erstattes av"] in ids, k["ID"]
for h in hend: assert not h["Komponent"] or h["Komponent"] in ids, h

out = sys.argv[1] if len(sys.argv) > 1 else "."
json.dump({"soner": soner, "komponenter": komp, "dataflyt": flyt, "hendelser": hend, "endringslogg": logg},
          open(f"{out}/data.json", "w"), ensure_ascii=False)

# ---------- Excel ----------
FONT = "Arial"
HEAD = PatternFill("solid", fgColor="263F44")
thin = Side(style="thin", color="D9D3B5")
wb = Workbook()
def sheet(title, cols, rows, widths, wrap=()):
    ws = wb.create_sheet(title)
    ws.append(cols)
    for c in ws[1]:
        c.font = Font(name=FONT, bold=True, color="FFFFFF"); c.fill = HEAD
        c.alignment = Alignment(vertical="center")
    for r in rows: ws.append([r.get(c, "") for c in cols])
    for i, w in enumerate(widths):
        ws.column_dimensions[ws.cell(1, i+1).column_letter].width = w
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.font = Font(name=FONT); c.border = Border(bottom=thin)
            c.alignment = Alignment(vertical="top", wrap_text=cols[c.column-1] in wrap)
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = ws.dimensions
    ws.row_dimensions[1].height = 22
    return ws
wb.remove(wb.active)
ws_s = sheet("Soner", SCOLS, soner, [14, 12, 28, 90], wrap={"Beskrivelse"})
ws_k = sheet("Komponenter", KCOLS, komp, [16,28,13,26,15,10,10,15,70,30,26,24,10,22,40,40,40,12,50,12,16], wrap={"Beskrivelse","Merknad","Kilde"})
ws_f = sheet("Dataflyt", FCOLS, flyt, [8,16,16,12,50,15,8,8,12,30,12,16], wrap={"Hva flyter"})
ws_h = sheet("Hendelser", HCOLS, hend, [8,12,16,12,44,70,50,12,12,16], wrap={"Tittel","Beskrivelse"})
ws_l = sheet("Endringslogg", LCOLS, logg, [20,18,14,14,16,80])

lv = wb.create_sheet("Verdilister")
names = list(LISTS) + ["Sone", "Komponent-ID"]
lv.append(names)
cols_data = list(LISTS.values()) + [[s["ID"] for s in soner], [k["ID"] for k in komp]]
for i in range(max(map(len, cols_data))):
    lv.append([c[i] if i < len(c) else None for c in cols_data])
for c in lv[1]: c.font = Font(name=FONT, bold=True, color="FFFFFF"); c.fill = HEAD
for i in range(len(names)): lv.column_dimensions[lv.cell(1, i+1).column_letter].width = 26

def dv(ws, col_letter, list_idx, n):
    L = lv.cell(1, list_idx+1).column_letter
    v = DataValidation(type="list", formula1=f"=Verdilister!${L}$2:${L}${n+1}", allow_blank=True,
                       showErrorMessage=True, errorTitle="Ugyldig verdi", error="Velg fra listen (arket Verdilister).")
    ws.add_data_validation(v); v.add(f"{col_letter}2:{col_letter}1000")
dv(ws_k, "C", 6, len(soner)); dv(ws_k, "D", 0, 4); dv(ws_k, "E", 1, 4); dv(ws_k, "M", 2, 3); dv(ws_k, "R", 3, 3)
dv(ws_f, "D", 4, 2); dv(ws_f, "F", 1, 4); dv(ws_f, "I", 3, 3)
dv(ws_h, "D", 5, 6); dv(ws_h, "H", 3, 3)

g = wb.create_sheet("Veiledning", 0)
txt = [
 ("Statistikkbanken – systemer og dataflyt", True),
 ("Datasettet bak nettsiden ssb-statbank. Appen leser denne fila; endringer gjort i appen lastes ned som ny fil og legges i repoet av forvalter.", False),
 ("", False),
 ("Arkene", True),
 ("Soner – de seks sonene i oversikten. Endres sjelden, og bare av forvalter.", False),
 ("Komponenter – ett system eller brukerperspektiv per rad. ID er kort og stabil (f.eks. PXWEB2) og brukes i de andre arkene.", False),
 ("Dataflyt – én pil per rad. Fra og Til er komponent-ID-er. Retning: En vei / Begge veier.", False),
 ("Hendelser – tidslinjen. Dato kan være år (2027), måned (2025-10) eller dag (2026-01-29). Komponent er valgfri.", False),
 ("Endringslogg – fylles av appen. Ikke rediger tidligere rader.", False),
 ("", False),
 ("Regler for forvaltning", True),
 ("Status: I drift · Under utfasing · Planlagt · Avviklet. Planlagte komponenter er to be-løsninger.", False),
 ("Sikkerhet: Bekreftet (kjent kilde) · Antatt (rimelig, men ikke dokumentert) · Må sjekkes (bør avklares av fagperson).", False),
 ("Kilde: oppgi alltid hvor opplysningen kommer fra – tegning, nettside, person.", False),
 ("Ikke legg inn servernavn, adresser, brukernavn eller andre detaljer som ikke tåler å være offentlige. Nettsiden ligger åpent på GitHub Pages.", False),
 ("ID endres ikke etter at den er tatt i bruk. Slett heller og lag ny, og husk å rette dataflyt og hendelser.", False),
]
for t, b in txt:
    g.append([t]); g.cell(g.max_row, 1).font = Font(name=FONT, bold=b, size=13 if g.max_row == 1 else 11)
g.column_dimensions["A"].width = 130
wb.save(f"{out}/statbank.xlsx")
print(len(soner), "soner,", len(komp), "komponenter,", len(flyt), "flyter,", len(hend), "hendelser")

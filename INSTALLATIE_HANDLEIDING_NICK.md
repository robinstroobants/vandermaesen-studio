# 📘 Complete Handleiding & Installatie: VDM Studio (Prijslijsten, Pakbonnen & Weekplanning)

**Versie:** VDM Studio v1.3+ (HP EliteBook / Windows & Mac)  
**Voor:** Nick (Vandermaesen NV — Tessenderlo-Ham)

Deze handleiding legt stap voor stap — zonder technisch jargon — uit hoe je **VDM Studio** opstart en hoe je alle drie de modules gebruikt:
1. **Prijslijsten & Outlook Mails** (klantprijslijsten, conceptmails & Dynamics 365 F&O export)
2. **Magazijn Pakbon & Picklijst** (orderregels met RAL-kleuren voor het magazijn)
3. **Weekplanning Vrachtwagen (Ma–Vr)** (6-vakjes vrachtwagen, chauffeurs, feestdagen, verlof, dag-uitzonderingen, centrale klant-leveringsuren & chauffeurs-ritbladen)

> **💡 Tip voor nieuwe gebruikers:** Wil je liever direct leren aan de hand van concrete voorbeelden uit de dagelijkse praktijk (bv. *Raster om 06:00*, *dinsdag pas om 09:00 vertrekken*, *verlofdag*, *feestdag met brugdag*)? Open dan de aparte gids **`SCENARIOGIDS_VDM_STUDIO_NICK.pdf`**!

> **🔒 100% Veilig & Lokaal:**  
> VDM Studio draait volledig op jouw eigen laptop. Al jouw gevoelige bestanden (prijslijsten, klantenconfig, backorders, leveringsadressen én alle gegenereerde output) staan samen in één afgeschermde map **`confidential/`** en worden nooit ergens op het internet gepubliceerd.

---

## Deel 1: Installatie, Mappenstructuur & Opstarten

### 1.1 Eenmalig Python installeren op je HP EliteBook (Windows — 1 minuut)
Om VDM Studio op je Windows-laptop te laten draaien heb je één gratis hulpprogramma van Microsoft nodig (**Python**):
1. Klik linksonder op het **Windows Start-icoontje** (of druk op de Windows-toets).
2. Typ **`Microsoft Store`** en druk op *Enter*.
3. Zoek bovenaan op **`Python 3.12`** en druk op *Enter*.
4. Klik op de blauwe knop **Downloaden** (of **Installeren**) en wacht ~30 seconden tot er *"Geïnstalleerd"* staat.
5. Sluit de Microsoft Store — hier hoef je nooit meer naar om te kijken.

### 1.2 Zo zit jouw map `vandermaesen` in elkaar
Zet de map **`vandermaesen`** op een vaste plek op je laptop (bv. op je Bureaublad of in `Documenten`):

```text
📁 vandermaesen/
 ├── 🚀 Start_VDM_Studio_Windows.bat             <-- HIER DUBBELKLIK JE OP OM TE STARTEN (Windows)
 ├── 🚀 Start_VDM_Studio_Mac.command             <-- Opstartbestand voor Mac
 ├── 📘 INSTALLATIE_HANDLEIDING_NICK.pdf         <-- Deze volledige handleiding
 ├── 🧭 SCENARIOGIDS_VDM_STUDIO_NICK.pdf         <-- Aparte praktijkgids met 10 voorbeelden + spiekbrief
 │
 ├── 🔒 confidential/                            <-- ÉÉN MAP VOOR AL JOUW VERTROUWELIJKE DATA:
 │    ├── 📊 00_MASTER_KLANTENCONFIG.xlsx            (Klantenlijst, kortingen & mail-aansprekingen)
 │    ├── 📊 Art. Prijzen_BRON_YYYYMMDD.xlsx         (Actuele NL bron-prijslijst met formules)
 │    ├── 📊 Art. Prijzen_BRON_FRANS_YYYYMMDD.xlsx   (Optioneel: FR bron-prijslijst)
 │    ├── 📁 pickinglists/                           (Optioneel: orderregels voor Pakbon/Picklijst)
 │    ├── 📁 weekplanning/                           (Drop-map voor Dynamics backorder-Excels Ma–Vr)
 │    ├── 📁 data/                                   (Adresboek, chauffeurs & instellingen)
 │    └── 📁 output/                                 (Alle kant-en-klare resultaten rollen hier uit!)
 │         ├── 📁 01_Prijslijsten_Klanten/           (Opgeschoonde klant-Excels, 0 formules)
 │         ├── 📁 02_Outlook_Conceptmails/           (Kant-en-klare Outlook .eml mails met bijlage)
 │         ├── 📁 03_Dynamics_FO_Export/             (Dynamics 365 F&O importbestand)
 │         ├── 📁 04_Pakbonnen_Picklijsten/          (Magazijn PDF & Excel picklijsten)
 │         └── 📁 05_Weekplanning/                   (PDF Weekoverzicht + Chauffeurs-Ritbladen + JSON)
 │
 └── 📁 assets/ & 📁 templates/mails/            <-- Vandermaesen-logo & standaard e-mailsjablonen
```

### 1.3 Opstarten & Navigeren
1. Dubbelklik op **`Start_VDM_Studio_Windows.bat`** (of op Mac: `Start_VDM_Studio_Mac.command`).
2. Je browser (Edge of Chrome) opent automatisch **VDM Studio** op `http://127.0.0.1:8107`.
   - **Let op:** Laat het kleine zwarte venstertje op de achtergrond openstaan zolang je werkt. Sluit je dat venster, dan stopt de app netjes.
   - *Automatische updates:* Bij het opstarten kijkt de app stil op de achtergrond of Robin een verbetering heeft klaargezet. Enkel als er een update is binnengehaald, zie je bovenaan een groene melding.
3. **Navigeren tussen de 3 modules:**
   - Op het **Startscherm (Hub)** klik je op één van de 3 tegels: **Prijslijsten**, **Pakbon & Picklijst** of **Weekplanning**.
   - Rechtsboven vind je ook altijd de knop **`☰ Menu`** om snel te wisselen én het **zon/maan-icoon** om te schakelen tussen licht en donker thema.

---

## Deel 2: Module 1 — Prijslijsten, Outlook-mails & Dynamics 365 F&O

### 2.1 De 2 bronbestanden toevoegen in `confidential/`
Zolang de prijslijst-bronbestanden ontbreken, toont Module 1 bovenaan een gele balk met 3 kaartjes:
- **Optie A (Makkelijkst):** Klik op **`📤 Selecteer Bronfile (NL)`** (`Art. Prijzen_BRON_...xlsx`), daarna op **`📤 Selecteer Master Klantenconfig`** (`00_MASTER_KLANTENCONFIG.xlsx`), en optioneel op **`📤 Selecteer Bronfile (FR)`**.
- **Optie B:** Sleep ze zelf in `confidential/`.

> **Goed om te weten:**
> - In jouw bronfile mogen alle formules, koppelingen naar `V:\...`, basis-meterprijzen en verborgen kolommen gewoon blijven staan — VDM Studio stript die er automatisch **100% uit** voor elke klant.
> - Klantvoorwaarden, contactpersonen, e-mailadressen en aansprekingen kan je zowel in het scherm aanpassen als rechtstreeks in `confidential/00_MASTER_KLANTENCONFIG.xlsx` (gebruik `/` in de kolom *Aanspreking Mail* voor een nieuwe regel, bv. `Goedemiddag Anja, / Goedemiddag Mario`).

### 2.2 Een prijswijziging genereren & verzenden
1. Kies bovenaan de **Ingangsdatum** (bv. `01/06/2026`). Alle teksten (`1 juni 2026`, `1/6/26`) en bestandsnamen passen zich automatisch aan.
2. *(Optioneel)* Klik rechtsboven op **`✉️ Markdown Mailer ↗`** om de e-mailtekst te verfijnen of tijdelijk een ander logo/kerstlogo te kiezen (**`🖼️ Andere afbeelding kiezen`** → breedte aanpassen → live voorbeeld rechts → later met **`↩️ Standaard logo`** weer terugzetten).
3. Klik op **`⚡ Genereer`**. Na ~10 seconden staan alle bestanden klaar in `confidential/output/`:
   - **`01_Prijslijsten_Klanten/`**: alle opgeschoonde Excel-prijslijsten per klant (harde waarden, 0 formules).
   - **`02_Outlook_Conceptmails/`**: dubbelklik op een `.eml`-bestand → Outlook opent de volledige mail inclusief ontvanger, onderwerp, aanspreking, logo en de juiste klant-Excel als bijlage. Enkel nog op **Verzenden** klikken.
   - **`03_Dynamics_FO_Export/`**: `Dynamics_FO_Importlijst_prijzen_YYYYMMDD.xlsx` met 3 tabbladen (`1_D365FO_Importlijst`, `2_Brutoprijzen_Staffels`, `3_D365FO_Klantkortingen`).

---

## Deel 3: Module 2 — Magazijn Pakbon & Picklijst (Dynamics F&O)

Met deze module maak je in seconden een overzichtelijke **A4 PDF-pakbon / picklijst** én Excel-lijst op basis van Dynamics F&O orderregels — mét duidelijke **RAL-kleurbadges** (zodat het magazijn zich niet vergist tussen bv. `RAL 7016S` en `RAL 9005B`).

### Stappenplan:
1. Open **Magazijn Pakbon & Picklijst (F&O)**.
2. Laad een Dynamics-export (`.xlsx`) in op één van twee manieren:
   - Klik op **`Selecteer Orderregels Excel`** (of sleep het bestand in het scherm), **óf**
   - Stuur een klant met 1 klik rechtstreeks door vanuit **Weekplanning** via de knop **`Naar Pakbon`** op de klantkaart of op het weekbord!
3. Controleer de regels op het scherm:
   - Elke regel toont Verkooporder, RAL-kleurbadge, Artikelomschrijving, Aantal, Productiestatus (`KL`), Klantverwijzing en retours.
   - Markeer eventuele **niet-gelakte** artikelen aan/uit (met **`Alles terug op Gelakt`** zet je alles in één keer terug).
4. Klik op **`Exporteer PDF`** (voor het magazijn / op de heftruck) of **`Exporteer Excel`**. Alle bestanden belanden in `confidential/output/04_Pakbonnen_Picklijsten/`.

---

## Deel 4: Module 3 — Weekplanning Vrachtwagen (Ma–Vr)

De Weekplanning-module berekent automatisch de slimste weekindeling voor de vrachtwagen (**Maandag t/m Vrijdag**) op basis van:
- de **6-vakjes vrachtwagenvulling** per klant (`1/6` t/m `6/6 = VOL`),
- het **VDM Leveringsadresboek** (exacte losadressen, vaste sluitingsdagen én **centrale leveringsuren**),
- de **Week- & Chauffeursbalk** (gekozen week, automatische Belgische feestdagen, brugdagen, chauffeurs, invallers, verlof en afwijkende daguren),
- **herladen op het depot** (Rit 2 op dezelfde dag voor kortere ritten dichtbij Tessenderlo),
- en de wettelijke **EU 561/2006 tachograafregels** (rijtijden, 45 min pauze na 4u30 rijden en nachtrust tussen opeenvolgende dagen — **per chauffeur** berekend).

---

### 4.1 Status-badge `route-optimizer` (Online vs. Offline JSON)
Bovenaan links naast de titel zie je een gekleurd bolletje:
- **🟢 `route-optimizer online (http://127.0.0.1:8104)`**: de slimme OR-Tools rekenmotor draait en je kunt direct op **`Bereken Weekplanning`** klikken én stops verslepen met live herberekening.
- **🟠 `route-optimizer offline`**: de rekenmotor is niet opgestart. Je kunt wel alles voorbereiden (laadniveaus, adressen, leveringsuren, uitzonderingen) en via **`Exporteer JSON`** / **`Importeer JSON`** een planning uitwisselen met een andere computer waar de rekenmotor wel draait.

---

### 4.2 Eenmalig inrichten: Instellingen (Depot, Klanturen, Chauffeurs & Sluitingsdagen)
Klik rechtsboven op **`Instellingen`**. Hier regel je alle vaste spelregels één keer goed:

#### A. Depot (Vertrek & Herladen)
Standaard ingesteld op **Vandermaesen NV, Hulsterweg 19, 3980 Tessenderlo-Ham**. Van hieruit vertrekt elke rit en hier komt de vrachtwagen eventueel tussendoor herladen.

#### B. Werkvenster, Standaard Klanturen, Herladen & Lostijd
| Instelling | Standaard | Wat doet het? |
| :--- | :---: | :--- |
| **Vroegste vertrek** | `04:00` | Vroegste tijdstip waarop de vrachtwagen mag vertrekken van het depot. |
| **Voorkeurstart** | `06:00` | Gewenste normale vertrektijd (als er geen vroege stop eerder nodig is). |
| **Laatste vertrek** | `09:00` | Uiterlijke vertrektijd op een normale dag (bij een late uitzondering op een specifieke dag, bv. dinsdag vanaf `09:00`, geeft de planner automatisch extra ruimte). |
| **Uiterlijk terug** | `19:00` | Uiterlijke aankomst terug op het depot. |
| **Standaard klant open vanaf / tot** | `08:00` – `16:30` | **Belangrijk!** Geldt automatisch voor álle klanten waar je in het Adresboek géén eigen leveringsuren hebt ingevuld. Zo hoef je in het Adresboek enkel de uitzonderingen (zoals vroege klanten om `06:00`) in te vullen! |
| **Herladen op dezelfde dag toestaan (Rit 2)** | Aan | Laat de vrachtwagen na Rit 1 terugkeren naar Tessenderlo om opnieuw te laden voor een 2e rit op dezelfde dag. |
| **Herlaadtijd depot (min)** | `45` | Aantal minuten nodig op het depot tussen Rit 1 en Rit 2. |
| **EU-rijpauze na 4u30 (min)** | `45` | Verplichte pauze na 4u30 zuivere rijtijd. |
| **Lostijd vast per stop + per 1/6e lading** | `30` + `0` (of bv. `15` + `10`) | Berekent hoe lang de chauffeur bij elke klant bezig is met lossen. |

#### C. Chauffeurs & Vaste Voorkeuren
Je plant **1 vrachtwagen**, maar je kunt hier al je chauffeurs beheren (bv. vaste chauffeur + één of meerdere invallers):
1. Klik op **`+ Chauffeur toevoegen`** om een extra chauffeur aan te maken.
2. Vul per chauffeur in:
   - **Naam chauffeur** (komt automatisch op het weekbord en op het PDF Chauffeurs-Ritblad)
   - **GSM / Tel** *(optioneel, verschijnt op het ritblad)*
   - **Vroegst / Voorkeur / Terug max** *(optioneel — laat leeg om de globale tijden te volgen; vul in als deze chauffeur bv. altijd pas om `07:00` start)*
   - **Std (rondje)**: duidt aan wie de standaard weekchauffeur is.
3. Klik op **`▼ Regels`** achter een chauffeur om **vaste wekelijkse voorkeuren (Ma–Vr)** in te stellen:
   - Bijvoorbeeld: *Dinsdag* → `Rijden`, *Vertrek vanaf* `09:00`, *Notitie* `"Pas vanaf 9u"`.
   - Of: *Woensdag* → `Vrij (niet rijden)`.
   - Deze vaste regels worden voortaan **elke week automatisch vooringevuld** wanneer die chauffeur gekozen is, maar je kunt ze per week nog steeds eenmalig aanpassen!

#### D. Extra Sluitingsdagen (Brugdagen & Bouwverlof)
- Alle **10 wettelijke Belgische feestdagen** (Nieuwjaar, Paasmaandag, 1 mei, O.H. Hemelvaart, Pinkstermaandag, 21 juli, 15 augustus, 1 november, 11 november, Kerstmis) worden voor elk jaar **volledig automatisch herkend** — daar hoef je niets voor in te vullen!
- Hebben jullie daarnaast een **brugdag** (bv. de vrijdag na Hemelvaart) of **collectief bouwverlof** (bv. 20 juli t/m 31 juli)?
  1. Kies **Van datum** (en bij een periode ook **Tot en met**).
  2. Typ een korte **Omschrijving** (bv. `Brugdag Hemelvaart` of `Bouwverlof`).
  3. Klik op **`+ Toevoegen`** en onderaan op **`Instellingen opslaan`**.

#### E. EU 561/2006 Tachograaf Uitzonderingen
- Standaard rekent de planner strikt veilig: **max 9u rijden/dag** en **min 11u nachtrust** (max 13u diensttijd).
- Alleen als je de vakjes aanvinkt staat de planner de wettelijke uitzonderingen toe (**10u rijden** max 2×/week per chauffeur; **9u verkorte nachtrust / 15u diensttijd** max 3×/week per chauffeur).

---

### 4.3 Centraal beheer: VDM Leveringsadresboek & Leveringsuren Klanten
Klik bovenaan op **`Adresboek`** (of op **`Wijzig`** / de uren-badge op een klantkaart).

Het Adresboek is de **enige centrale bron van waarheid** voor elke klant:
- **Exact losadres** (Straat + nr, Postcode, Gemeente, Land)
- **Dynamics Leveringsnaam / Alias** (bv. `LENAERS` gekoppeld aan `Lenaers Afsluitingen BV`, zodat backorders automatisch matchen)
- **Leverbaar van / Leverbaar tot (centrale leveringsuren)**:
  - **Laat beide velden leeg** als de klant gewone openingsuren heeft (dan geldt automatisch de globale standaard uit Instellingen, bv. `08:00–16:30`).
  - **Vul eigen uren in voor afwijkende klanten**, bijvoorbeeld **Raster: `06:00` tot `16:00`**, of een klant die om `15:00` sluit (`08:00` tot `15:00`).
  - **Belangrijk:** Leveringsuren zijn bewust *altijd* centraal geldig voor die klant. Verandert er iets bij een klant? Pas het één keer aan in het Adresboek en klik op **`Adres opslaan`** — het geldt direct overal.
- **Vaste sluitingsdagen (Ma–Vr)**: vink aan op welke vaste weekdagen een klant nooit leveringen ontvangt (bv. `Wo` bij Lenaers).
- **Losnotitie**: vaste instructie voor de chauffeur (bv. *"Heftruck aanwezig op koer"* of *"Bellen 15 min op voorhand"*).

> **📥 Veel klanten tegelijk importeren uit MS Dynamics?**  
> Klik rechtsboven in het Adresboek op **`Importeer Dynamics Klantenlijst (.xlsx / .csv)`**. De app herkent automatisch kolommen zoals `Klantnr`, `Klantnaam`, `Leveringsnaam`, `Straat`, `Postcode`, `Gemeente`, `Land`, `Sluitingsdagen`, `Leveringsuren` (bv. `06:00-16:00` of aparte kolommen `Leverbaar van` / `Leverbaar tot`) en `Losnotitie`.

---

### 4.4 De Week- & Chauffeursbalk (Ma–Vr · Feestdagen, Verlof & Uitzonderingen)
Bovenaan de Weekplanning-tab (vlak boven de klantkaarten) zie je altijd de **Week- & Chauffeursbalk**:

1. **Kies de juiste week:**
   - Gebruik **`◀`** (vorige week), **`▶`** (volgende week), het **datumveld** of de knop **`Huidige week`**.
   - Automatische Belgische feestdagen en ingestelde brugdagen/bouwverlof lichten meteen op in het rood (bv. `🇧🇪 O.H. Hemelvaart — Niet rijden`).
   - **Handig:** Uitzonderingen die je voor deze week instelt blijven **alleen aan deze week gekoppeld**. Klik je door naar volgende week, dan begin je daar weer netjes met een schone lei!
2. **Kies de weekchauffeur:**
   - Kies rechts bij **`Chauffeur:`** wie deze week standaard rijdt. Zijn vaste weekdagvoorkeuren worden meteen toegepast.
3. **Een uitzondering instellen op één dag (bv. dinsdag pas vanaf 09:00 of woensdag verlof):**
   - Klik op de dagkaart (bv. **`Di 8/12`**). Onder de 5 dagkaarten klapt het instelpaneel voor die dag open:
     - **Status**: kies **`Rijden`**, **`Verlof`**, **`Feestdag`** of **`Geen rit`**.
     - Bij **`Rijden`** kun je aanpassen:
       - **Vertrek vanaf** (bv. `09:00` i.p.v. `04:00`)
       - **Uiterlijk terug** (bv. `15:00` als de chauffeur vroeg terug moet zijn)
       - **Chauffeur deze dag** (kies een **invaller** voor die ene dag!)
       - **Herladen (Rit 2)** aan- of uitzetten voor die specifieke dag
     - **Dagnotitie**: korte melding die op het weekbord én het PDF-ritblad verschijnt (bv. *"Tandarts tot 08:30"*).
   - Klik op **`Opslaan (Di 8/12)`**. De dagkaart kleurt direct op met duidelijke badges (bv. `Vanaf 09:00`, `Invaller: Piet`, `Verlof`).
   - Wil je een aanpassing ongedaan maken? Klik opnieuw op de dagkaart en klik op **`Herstel standaard`**.

---

### 4.5 Stap 1: Backorders inladen & beoordelen
1. **Inladen:** Sleep één of meer MS Dynamics backorder-Excels (`.xlsx`) naar het scherm, klik op **`Uploaden`**, of zet ze rechtstreeks in `confidential/weekplanning/` en klik op **`Herladen`**.
   - Zowel losse bestanden per klant als één grote verzamel-Excel worden automatisch per **Leveringsnaam** gegroepeerd.
2. **Per klantkaart instellen:**
   - **Adres & leveringsuren controleren:**
     - Staat er een rode knop **`Leveradres aanvullen`**? Klik erop, vul het adres één keer in en sla op — vanaf dan kent de app deze klant voor altijd.
     - Naast het adres staat de leveringsuren-badge:
       - **`⚡ 06:00–16:00 (vroeg)`** (groen): vroege klant (vroeger open dan de standaard)
       - **`08:00–15:00`** (blauw): aangepaste klanturen
       - **`08:00–16:30 (std)`** (grijs): globale standaard uit Instellingen
       - Klik op de badge of op **`Wijzig`** als je de uren van die klant in het Adresboek wilt aanpassen.
   - **Vrachtwagenvulling (6 vakjes):** klik op vakje **`1/6`** (klein), **`1/3`** (2/6), **`1/2`** (3/6), **`2/3`** (4/6), **`5/6`** of **`VOL`** (`6/6`).
   - **Dagen dat men NIET mag leveren (Ma–Vr):** klik op een dag om die voor deze week te blokkeren (vaste klant-sluitingsdagen uit het Adresboek staan al rood aangekruist).
   - **Prioriteit:**
     - **`Moet deze week`**: de planner doet er alles aan om deze klant in te plannen.
     - **`Flexibel`**: mag naar volgende week doorschuiven als de vrachtwagen vol zit.
     - **`Overslaan`**: deze klant wordt deze week even niet meegenomen.
   - **Extra knoppen:** **`Regels (X)`** klapt alle onderliggende Dynamics-orderregels open; **`Naar Pakbon`** stuurt de klant met 1 klik naar Module 2.

---

### 4.6 Stap 2: Weekplanning berekenen, verfijnen & PDF afdrukken
1. Klik rechtsboven op de blauwe knop **`Bereken Weekplanning`**.
2. Na enkele seconden verschijnen:
   - **Het Weekbord (Ma–Vr)** met per dag de exacte datum, gekozen chauffeur, dagnotitie, vertrek- en terugkomsttijd, kilometers, rijtijd, laadgraad-balkjes, verplichte **EU-pauzes** (geel balkje) en eventuele **wachttijden** vóór openingstijd van een klant (blauw balkje `⏳ Xm wachten`).
   - **De Interactieve Route-kaart (Ma–Vr)** met alle ritten in dagkleur (volle lijn = Rit 1, stippellijn = Rit 2 Herladen) en filterknoppen per dag.
3. **Handmatig bijsturen (slepen of dropdown):**
   - Sleep een klantkaartje op het weekbord naar een andere dag of naar **Rit 2 (Herladen)**, of gebruik de dropdown onderaan het kaartje.
   - De app herberekent direct de beste volgorde, kilometers, tijden en EU-controles.
   - Overtreedt een handmatige verplaatsing een regel (bv. >6/6 vracht, verboden dag, buiten leveringsuren of op een verlofdag)? Dan blokkeert de app je **niet**, maar toont ze een duidelijke rode waarschuwing zodat jij zelf de eindbeslissing houdt.
   - **Vastpinnen (📌):** Klik op het punaise-icoontje op een stop om die klant vast te zetten op die dag/rit. Als je daarna opnieuw op **`Bereken Weekplanning`** klikt, blijft die klant staan waar je hem vastpinde.
4. **Afdrukken / Delen met de chauffeur:**
   - Klik op **`Exporteer PDF & Ritbladen`**. Je krijgt één strakke A4-liggende PDF in `confidential/output/05_Weekplanning/`:
     - **Pagina 1:** volledig Ma–Vr Weekoverzicht (incl. weeknummer, chauffeurs, feestdagen/verlof en KPI's).
     - **Vervolgpagina's:** 1 los **Chauffeurs-Ritblad per rit** met naam chauffeur, dagnotitie, exacte volgorde, aankomst/vertrek, leveringsuren, eventuele wachttijd/EU-pauzes, adressen, ordernummers, losnotities én klikbare Google Maps-link!
5. **Nieuwe week starten:**
   - Klik op **`Nieuwe week (map leegmaken)`** om de oude backorder-Excels uit `confidential/weekplanning/` te wissen. **Jouw Adresboek, leveringsuren, chauffeurs en instellingen blijven altijd 100% bewaard!**

---

## Deel 5: Veelgestelde vragen & Probleemoplossing (FAQ)

| Situatie | Oplossing |
| :--- | :--- |
| **Er staat `route-optimizer offline`** | Start de route-optimizer service (poort `8104`) of gebruik **`Exporteer JSON`** / **`Importeer JSON`** voor offline uitwisseling. |
| **Een klant staat bij *Niet ingepland*** | Controleer de reden onder de klantnaam: (1) ontbreekt het leveradres? Vul het aan in het Adresboek. (2) Zijn alle beschikbare rijdagen geblokkeerd (bv. combinatie van verboden klantdag + verlof/feestdag)? (3) Zit de weekcapaciteit vol? Zet minder dringende klanten op **`Flexibel`** of controleer of **Herladen** aan staat. |
| **Ik pas leveringsuren aan, maar het Weekbord verandert nog niet** | Na een wijziging in het Adresboek of op de Week- & Chauffeursbalk klik je nog even op **`Bereken Weekplanning`** om het bord met de nieuwe regels te laten herrekenen. |
| **De kaart laadt niet (grijze melding)** | De interactieve OpenStreetMap-kaart vraagt een internetverbinding. Alle berekeningen, het weekbord en de PDF-ritbladen werken ook zonder kaartweergave. |
| **Ik zie een rode EU- of tijdvenster-waarschuwing op het Weekbord** | Dat betekent dat er na een handmatige sleepactie iets over de limiet gaat (bv. 7/6 lading, aankomst na sluitingsuur of te korte nachtrust). Verplaats 1 klant of druk opnieuw op **`Bereken Weekplanning`** voor een 100% conform voorstel. |

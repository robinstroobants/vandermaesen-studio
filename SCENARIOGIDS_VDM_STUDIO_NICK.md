# 🧭 Praktijkgids & Scenario's: VDM Studio in gewone mensentaal

**Voor:** Nick (en elke collega die zonder technische kennis met VDM Studio aan de slag wil)  
**Gebruik deze gids naast het scherm:** kies het scenario dat bij jouw situatie past en volg de genummerde stapjes. Elk scenario duurt 1 tot 3 minuten.

---

## Inhoud van de 10 praktijkscenario's

1. [Een gewone weekplanning maken (van backorder tot PDF-ritblad)](#scenario-1-een-gewone-weekplanning-maken-van-backorder-tot-pdf-ritblad)
2. [Een vroege klant instellen — voorbeeld: Raster (leveren vanaf 06:00)](#scenario-2-een-vroege-klant-instellen--voorbeeld-raster-leveren-vanaf-0600)
3. [Chauffeur vertrekt op dinsdag pas vanaf 09:00 (bv. tandarts)](#scenario-3-chauffeur-vertrekt-op-dinsdag-pas-vanaf-0900-bv-tandarts)
4. [Chauffeur heeft een dag verlof (of vrachtwagen in de garage)](#scenario-4-chauffeur-heeft-een-dag-verlof-of-vrachtwagen-in-de-garage)
5. [Een week met een Belgische feestdag + brugdag (bv. O.H. Hemelvaart)](#scenario-5-een-week-met-een-belgische-feestdag--brugdag-bv-oh-hemelvaart)
6. [Een invaller-chauffeur voor 1 dag + vaste chauffeursvoorkeuren](#scenario-6-een-invaller-chauffeur-voor-1-dag--vaste-chauffeursvoorkeuren)
7. [Klant belt last-minute: "Donderdag gesloten" of "Moet vrijdag geleverd worden"](#scenario-7-klant-belt-last-minute-donderdag-gesloten-of-moet-vrijdag-geleverd-worden)
8. [Meer vracht dan in 5 ritten past (herladen & Flexibel gebruiken)](#scenario-8-meer-vracht-dan-in-5-ritten-past-herladen--flexibel-gebruiken)
9. [Van Weekplanning met 1 klik naar Magazijn Pakbon & Picklijst](#scenario-9-van-weekplanning-met-1-klik-naar-magazijn-pakbon--picklijst)
10. [Jaarlijkse prijsstijging & Outlook-mails uitsturen (incl. kerstlogo)](#scenario-10-jaarlijkse-prijsstijging--outlook-mails-uitsturen-incl-kerstlogo)
- [📋 Spiekbrief voor naast het scherm (1 pagina)](#spiekbrief-voor-naast-het-scherm)

---

## Scenario 1: Een gewone weekplanning maken (van backorder tot PDF-ritblad)

**Wanneer gebruik je dit?** Elke week wanneer de nieuwe MS Dynamics backorder-Excels klaarstaan en je de ritten voor maandag t/m vrijdag wilt inplannen.

### Stap voor stap:
1. Dubbelklik op **`Start_VDM_Studio_Windows.bat`** en klik op het startscherm op **Weekplanning**.
2. Controleer bovenaan in de **Week- & Chauffeursbalk** of de juiste week geselecteerd staat (bv. `Week 50 · ma 7 – vr 11 dec 2026`). Zo niet, klik op **`▶`** voor de volgende week.
3. Klik op **`Uploaden`** (of sleep je MS Dynamics `.xlsx`-bestanden rechtstreeks in het scherm).
   - *Wat gebeurt er?* Alle klanten verschijnen netjes onder elkaar als kaarten.
4. Loop rustig elke klantkaart na:
   - **Geen adres?** Klik op de oranje knop **`Leveradres aanvullen`**, vul straat, postcode en gemeente in en klik **`Adres opslaan`**. *(Eenmalig: de volgende keer herkent de app de klant vanzelf.)*
   - **Hoeveel plek op de vrachtwagen?** Klik op het vrachtwagen-balkje op het juiste vakje: **`1/6`** (klein), **`1/3`**, **`1/2`**, **`2/3`**, **`5/6`** of **`VOL`** (`6/6`).
   - **Mag een klant op een bepaalde dag niet?** Klik op die dag onder *Dagen dat men NIET mag leveren* (bv. `Wo` wordt rood met een kruisje `✕ Wo`).
5. Klik rechtsboven op de blauwe knop **`Bereken Weekplanning`**.
6. Scroll naar beneden naar het **Weekbord (Ma–Vr)**:
   - Controleer of bovenaan de groene badge **`EU 561/2006 & Capaciteit Conform`** staat.
   - Bekijk de routes eventueel ook op de kaart eronder.
7. Tevreden? Klik op **`Exporteer PDF & Ritbladen`**.
   - Pagina 1 is het weekoverzicht voor op bureau; de vervolgpagina's zijn losse **Chauffeurs-Ritbladen** (1 blad per rit) om af te drukken of door te sturen.

---

## Scenario 2: Een vroege klant instellen — voorbeeld: Raster (leveren vanaf 06:00)

**Situatie:** De meeste klanten gaan pas om **08:00** open, maar bij **Raster** kan de chauffeur al om **06:00** lossen. Je wilt dat de planner Raster automatisch als eerste vroege stop plant, en gewone klanten pas vanaf 08:00.

### Waarom dit zo makkelijk werkt:
VDM Studio heeft in **Instellingen** een globale standaard voor alle klanten (**`08:00 – 16:30`**). Je hoeft dus **niet** bij 70 klanten "08:00" in te vullen — je vult alleen de uitzonderingen (zoals Raster) één keer in het **Adresboek** in!

### Stap voor stap:
1. Klik bovenaan op **`Adresboek`** (of klik op de klantkaart van Raster op **`Wijzig`** of op de uren-badge `08:00–16:30 (std)`).
2. Zoek **Raster** in de lijst en klik rechts op het **potloodje (`✎`)** om te bewerken (of vul een nieuwe klant in als hij er nog niet staat).
3. Vul bovenaan in het formulier in:
   - **Leverbaar van:** `06:00`
   - **Leverbaar tot:** `16:00` *(of laat leeg als het standaard sluitingsuur 16:30 goed is)*
4. Klik op **`Adres opslaan`** en sluit het Adresboek.
5. **Wat zie je direct gebeuren?**
   - Op de kaart van Raster verschijnt nu de groene badge **`⚡ 06:00–16:00 (vroeg)`**.
   - Dit blijft **voor altijd** bewaard voor Raster. Als Raster ooit zijn uren verandert, pas je het gewoon opnieuw aan via **`Wijzig`**.
6. Klik op **`Bereken Weekplanning`**:
   - De vrachtwagen vertrekt vroeg van het depot, levert eerst bij **Raster rond 06:00**, en rijdt daarna pas naar gewone klanten zodat hij daar rond **08:00** aankomt (zonder nodeloos voor een gesloten poort te staan wachten!).

> **💡 Ook handig voor vroege sluiters:** Heb je een klant waar je enkel in de voormiddag mag lossen? Vul in het Adresboek bij die klant `Leverbaar van: 08:00` en `Leverbaar tot: 12:00` in. De planner zorgt er dan automatisch voor dat de chauffeur vóór 12:00 aankomt!

---

## Scenario 3: Chauffeur vertrekt op dinsdag pas vanaf 09:00 (bv. tandarts)

**Situatie:** Op dinsdag heeft de chauffeur 's morgens een afspraak (bv. tandarts) en kan hij pas vanaf **09:00** vertrekken op het depot. De rest van de week werkt hij normaal.

### Stap voor stap:
1. Kijk bovenaan in de **Week- & Chauffeursbalk** en klik op het kaartje van **`Di`** (bv. `Di 8/12`).
2. Onder de 5 dagen klapt het instelpaneel voor dinsdag open:
   - Laat de status op **`Rijden`** (groen) staan.
   - Verander **Vertrek vanaf** naar **`09:00`**.
   - *(Optioneel)* Als hij dinsdag ook geen 2e rit mag rijden, vink **`Herladen (Rit 2)`** uit.
   - Typ bij **Dagnotitie**: `Tandarts tot 08:30` *(verschijnt ook netjes op het weekbord en het PDF-ritblad!)*.
3. Klik op **`Opslaan (Di 8/12)`**.
   - Het dinsdag-kaartje licht nu op met de blauwe badges **`Vanaf 09:00`** en **`Tandarts tot 08:30`**.
4. Klik op **`Bereken Weekplanning`**:
   - Op het weekbord vertrekt dinsdag gegarandeerd pas om **`09:00`** (of later), en plant de optimizer de langere ritten automatisch op de andere dagen.
5. **En volgende week?** Daar hoef je niets voor terug te zetten — deze uitzondering geldt enkel voor déze specifieke dinsdag! *(Wil je het toch nog ongedaan maken? Klik op `Di` → **`Herstel standaard`**).*

---

## Scenario 4: Chauffeur heeft een dag verlof (of vrachtwagen in de garage)

**Situatie:** De chauffeur neemt woensdag een dag verlof (of de vrachtwagen moet donderdag naar de keuring/garage). Er wordt die dag dus niet gereden.

### Stap voor stap:
1. Klik in de **Week- & Chauffeursbalk** op **`Wo`**.
2. Klik op de knop **`Verlof`** (oranje) — of bij garage/onderhoud op **`Geen rit`** (grijs).
3. *(Optioneel)* Typ bij **Reden / Label** bv. `Verlof chauffeur` of `Onderhoud vrachtwagen`.
4. Klik op **`Opslaan (Wo ...)`**.
   - Het woensdag-kaartje kleurt meteen oranje met **`Verlof`**.
   - Bovenaan bij *Geschatte Vracht* zie je direct het aantal rijdagen dalen van `5 rijdagen` naar **`4 rijdagen = 24 basis-vakjes`**.
5. Klik op **`Bereken Weekplanning`**:
   - Woensdag blijft volledig leeg met de melding **Verlof — Niet rijden**.
   - Alle klanten worden automatisch slim verdeeld over Maandag, Dinsdag, Donderdag en Vrijdag (indien nodig met een 2e rit via herladen).

---

## Scenario 5: Een week met een Belgische feestdag + brugdag (bv. O.H. Hemelvaart)

**Situatie:** Je plant de week van **O.H. Hemelvaart** (donderdag is een wettelijke feestdag) en het bedrijf maakt vrijdag de brug.

### Stap voor stap:
1. Gebruik in de **Week- & Chauffeursbalk** de knop **`▶`** (of het datumveld) om naar de week van Hemelvaart te gaan (bv. `Week 20 · ma 11 – vr 15 mei 2026`).
2. **Kijk eens naar donderdag (`Do 14/5`):**
   - Je hoeft niets te doen! Donderdag staat **automatisch in het rood** met **`🇧🇪 O.H. Hemelvaart — Niet rijden`**. Dat werkt automatisch voor alle 10 Belgische feestdagen (ook variabele dagen zoals Paasmaandag en Pinkstermaandag).
3. **Vrijdag als brugdag instellen (2 mogelijkheden):**
   - **Snel voor deze week:** Klik op `Vr 15/5` → kies **`Feestdag`** → typ bij Reden `Brugdag Hemelvaart` → **`Opslaan`**.
   - **Of vooraf voor heel het jaar (handig voor bouwverlof!):** Klik op **`Instellingen`** → scroll naar **Extra Sluitingsdagen (Brugdagen & Bouwverlof)** → kies *Van datum* (`2026-05-15`), optioneel *Tot en met* (bv. 2 weken bouwverlof in juli), typ de omschrijving → **`+ Toevoegen`** → **`Instellingen opslaan`**.
4. Klik op **`Bereken Weekplanning`**:
   - Enkel Maandag, Dinsdag en Woensdag worden ingepland; Donderdag en Vrijdag staan netjes gemarkeerd op het weekbord én in de PDF!

---

## Scenario 6: Een invaller-chauffeur voor 1 dag + vaste chauffeursvoorkeuren

**Situatie A (Eenmalige invaller):** Normaal rijdt *Jan*, maar deze woensdag springt *Piet* in.  
**Situatie B (Vaste voorkeur):** *Jan* begint elke dinsdag standaard pas om `09:00` (of rijdt nooit op vrijdag).

### Stap voor stap — Chauffeurs & vaste regels eenmalig instellen:
1. Klik in de Week- & Chauffeursbalk op **`Beheer chauffeurs & sluitingsdagen`** (opent **Instellingen** direct op de juiste plek).
2. Geef de eerste chauffeur een echte naam (bv. `Jan Peeters`) en optioneel zijn GSM-nummer (komt mee op het ritblad).
3. Klik op **`+ Chauffeur toevoegen`** en vul `Piet De Smet` in.
4. *(Voor Situatie B — vaste voorkeur)*: klik achter `Jan Peeters` op **`▼ Regels`**:
   - Zet op rij **`Di`** bij *Vertrek vanaf* `09:00` (of zet op **`Vr`** de status op `Vrij (niet rijden)`).
5. Klik onderaan op **`Instellingen opslaan`**.

### Stap voor stap — Invaller kiezen op woensdag:
1. Zorg dat bovenaan bij **`Chauffeur:`** `Jan Peeters` geselecteerd staat (zijn vaste dinsdag-regel is nu direct actief!).
2. Klik op het kaartje **`Wo`** → verander **Chauffeur deze dag** naar **`Piet De Smet`** → klik **`Opslaan`**.
3. Klik op **`Bereken Weekplanning`**:
   - Op het weekbord en op het PDF-ritblad van woensdag staat nu **👤 Piet De Smet**, en op de andere dagen **👤 Jan Peeters**.
   - **Extra slim:** De EU 561/2006 nachtrust (11u) wordt **per chauffeur** berekend! Als Jan dinsdag laat thuiskomt en Piet woensdag vroeg om 05:00 vertrekt, geeft de planner daar dus géén valse waarschuwing over.

---

## Scenario 7: Klant belt last-minute: "Donderdag gesloten" of "Moet vrijdag geleverd worden"

**Situatie A — Een klant mag deze week niet op donderdag:**
1. Ga naar de klantkaart bij *1. Backorders beoordelen*.
2. Klik bij *Dagen dat men NIET mag leveren* op **`Do`** (wordt rood `✕ Do`).
3. Klik opnieuw op **`Bereken Weekplanning`**. *(Is de klant élke week donderdag gesloten? Vink `Do` dan beter één keer vast aan in het **Adresboek**!)*

**Situatie B — Een klant belt en vraagt of het zeker vrijdag kan (terwijl het plan al gemaakt is):**
1. Zoek de klant op het **Weekbord (Ma–Vr)** onderaan.
2. Sleep het klantkaartje rechtstreeks naar de kolom **Vrijdag** (of kies **`Vr Rit 1`** in het uitklapmenuutje op het kaartje).
   - *Wat gebeurt er?* Binnen 1 seconde herberekent de app de kilometers, aankomsttijden en EU-pauzes voor de gewijzigde dagen!
3. Klik op het **punaise-icoontje (`📌`)** op dat klantkaartje zodat het vastgepind wordt.
   - Als je later nog eens op **`Bereken Weekplanning`** klikt (bv. omdat er een extra klant bijkomt), blijft deze klant gegarandeerd op **Vrijdag** staan!

---

## Scenario 8: Meer vracht dan in 5 ritten past (herladen & Flexibel gebruiken)

**Situatie:** Je hebt deze week **36 vakjes** aan bestellingen, terwijl 5 enkele ritten maar `5 × 6 = 30 vakjes` aankunnen.

### Hoe los je dat in 30 seconden op?
1. **Controleer of Herladen aan staat:**
   - Bovenaan bij *Geschatte Vracht* zie je staan `Herladen actief`. Zo niet: ga naar **`Instellingen`** en vink **`Herladen op dezelfde dag toestaan (Rit 2)`** aan.
   - Voor klanten dichtbij Tessenderlo (bv. Geel, Hasselt, Diest, Genk) plant de optimizer dan automatisch een korte Rit 1 + 45 min herladen op het depot + Rit 2 op dezelfde dag!
2. **Duid minder dringende klanten aan als `Flexibel`:**
   - Op klanten die eventueel volgende week mee mogen als de vrachtwagen echt vol zit, klik je op de klantkaart op **`Flexibel`** (in plaats van `Moet deze week`).
   - Klik op **`Bereken Weekplanning`**: alle **`Moet deze week`**-klanten krijgen altijd voorrang; enkel als er echt niets meer bij kan, verschijnt een flexibele klant onderaan in het rode vak **Niet ingepland** (waar je hem alsnog handmatig kunt toewijzen als je dat wilt).

---

## Scenario 9: Van Weekplanning met 1 klik naar Magazijn Pakbon & Picklijst

**Situatie:** De weekplanning is klaar en het magazijn wil nu een duidelijke picklijst/pakbon met RAL-kleuren voor een klant die maandag meegaat (bv. *Lenaers*).

### Stap voor stap:
1. Zoek de klant op het **Weekbord** (of op zijn backorderkaart erboven).
2. Klik op het kleine **doos-icoontje (`📦`)** of de knop **`Naar Pakbon`**.
3. Je springt direct naar Module 2 (**Magazijn Pakbon & Picklijst**) met álle orderregels van die klant al netjes ingeladen!
4. Controleer de RAL-kleuren en klik op **`Exporteer PDF`** (of **`Exporteer Excel`**) om de magazijnlijst uit te printen.

---

## Scenario 10: Jaarlijkse prijsstijging & Outlook-mails uitsturen (incl. kerstlogo)

**Situatie:** Er komt een prijsaanpassing aan per `01/06/2026` (of rond Kerstmis wil je tijdelijk een feestlogo in de mail gebruiken).

### Stap voor stap:
1. Open vanaf het startscherm Module 1 (**Prijslijsten**).
2. Controleer dat je nieuwste bron-Excel (`Art. Prijzen_BRON_...xlsx`) en `00_MASTER_KLANTENCONFIG.xlsx` geladen zijn (zo niet: klik **`📁 Bronbestanden Beheren`**).
3. Stel bovenaan de **Ingangsdatum** in (bv. `01/06/2026`).
4. *(Optioneel — tekst of kerstlogo aanpassen)*:
   - Klik rechtsboven op **`✉️ Markdown Mailer ↗`**.
   - Klik op **`🖼️ Andere afbeelding kiezen`** om een kerstlogo of banner te kiezen en bekijk rechts direct het live resultaat.
   - *(Na de feestdagen zet je met **`↩️ Standaard logo`** het gewone logo weer terug.)*
5. Klik op **`⚡ Genereer`** en wacht ~10 seconden.
6. Klik op **`📂 Open Output Map`**:
   - **`02_Outlook_Conceptmails/`**: dubbelklik een `.eml` bestand → Outlook opent met tekst, aanspreking, logo én de juiste Excel-prijslijst als bijlage → druk op **Verzenden**.
   - **`03_Dynamics_FO_Export/`**: klaar om te importeren in Microsoft Dynamics 365 F&O.

---

## Spiekbrief voor naast het scherm

### Wekelijkse routine in 5 klikken (Weekplanning)
1. **Start** `Start_VDM_Studio_Windows.bat` → kies **Weekplanning**
2. **Weekbalk:** check de week (`◀ / ▶`), kies **Chauffeur**, klik op een dag als er **verlof / feestdag / later vertrek** is
3. **Uploaden:** sleep je Dynamics backorder-Excels in het scherm
4. **Kaarten:** klik per klant de **vrachtwagenvulling (1/6–6/6)** en eventuele verboden dagen aan
5. **Bereken Weekplanning** → controleer het weekbord → **Exporteer PDF & Ritbladen**

### Wat betekenen de kleuren & badges?

| Badge / Kleur | Betekenis |
| :--- | :--- |
| **🟢 `route-optimizer online`** | De slimme route-berekening werkt live. |
| **🟢 `⚡ 06:00–16:00 (vroeg)`** | Vroege klant uit het Adresboek (vroeger open dan de standaard `08:00–16:30`). |
| **🔵 `08:00–15:00`** | Aangepaste klanturen uit het Adresboek. |
| **⚪ `08:00–16:30 (std)`** | Klant volgt de globale standaarduren uit Instellingen. |
| **🔴 `🇧🇪 O.H. Hemelvaart`** | Automatisch herkende Belgische feestdag of brugdag/bouwverlof (niet rijden). |
| **🟠 `Verlof`** | Handmatig ingestelde verlofdag (niet rijden). |
| **🔵 `Vanaf 09:00` / `Invaller: ...`** | Dag-uitzondering of invaller voor déze week. |
| **⏳ `15m wachten`** | Chauffeur komt iets vóór openingstijd aan en wacht tot de poort opengaat. |
| **🕒 `45m EU-pauze`** | Verplichte wettelijke tachograafpauze na 4u30 rijden. |
| **📌 (vastgepind)** | Klant blijft op die dag/rit staan bij een volgende herberekening. |
| **🔴 Waarschuwing op dagkaart** | Controleer even: bv. >6/6 lading, verboden leverdag, buiten leveringsuren of EU-rusttijd. |

### Waar pas ik wat aan? (Gouden vuistregel)
- **Iets dat áltijd geldt voor een klant** (adres, leveringsuren zoals Raster 06:00, vaste sluitingsdag, losnotitie) → **Adresboek**
- **Iets dat áltijd geldt voor het bedrijf of een chauffeur** (chauffeurs, vaste weekvoorkeur, brugdagen/bouwverlof, standaard klanturen 08:00–16:30) → **Instellingen**
- **Iets dat enkel déze week geldt** (dinsdag tandarts 09:00, woensdag verlof, invaller voor 1 dag) → **Week- & Chauffeursbalk**
- **Iets dat enkel déze bestelling geldt** (laadvolume 1/6–6/6, eenmalig verboden dag, Flexibel/Overslaan) → **Klantkaart**

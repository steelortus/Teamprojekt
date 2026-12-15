# TEAMPROJEKT OOXML-Forensik

Powershell Skripte für OOXML-Forensik

## How tu run:
Launcher im Repository-Rootverzeichnis starten:

```powershell
pwsh -File ./scripts/main.ps1
```

Alternativ `./main.ps1` direkt im Ordner `scripts/` starten. Der Launcher findet alle Aufgaben-Skripte in `scripts/scripts/` automatisch und zeigt sie in einem Menü an, sodass keine Pfade eingetippt werden müssen. Das zu analysierende Dokument neben `main.ps1` (in `scripts/`) ablegen; Dokument und zugehöriger `result-<name>`-Ordner werden dann dort zur Auswahl angeboten.

## Current Features:
- Office-/OpenDocument-Dateien in ihre XML-Teile entpacken und wieder zu einem Dokument packen
- Metadaten per XSLT nach CSV konvertieren
- Autor, Anwendungs-/Versionsinformationen und Dokumenteigenschaften auslesen
- Zeichen und Absätze zählen und mit den Metadatenwerten vergleichen
- Verwendete Sprachen mit ihrem Anteil auflisten und gegen ihre Einführungsdaten prüfen
- Schriftnutzung gegen Schrift-Release-Daten prüfen
- RSIDs aus `settings.xml` mit denen in den Dokumentteilen vergleichen
- Alles hervorheben, was eine einzelne RSID in Word berührt
- Aus RSIDs eine Timeline der Bearbeitungssitzungen mit Konfidenzstufen und CSV-Export schätzen

## TODOs:

### Current Tasks:
- [x] Script um OO dokumente in Folder zu konvertieren
- [x] Word Excel PP where metadata? (Abgesehen davon erstmal nur Word)
- [x] metadata xml to csv via xslt
- [x] Abweichende Metadaten von MSOffice LibreOffice OpenOffice
- [ ] Metadaten auswerten in Bezug auf Datierung (Daten Created/Modified/Printed, Revision, Releasetermin Softwareversion, Releasetermine Fonts, Language)
- [x] In RSIDs einarbeiten
- [x] Anzahl Zeichen im Dokument ermitteln (mit und ohne Leerzeichen) Ermittelte Anzahl Zeichen im Dokument vergleichen mit zugehörigem Wert in Metadaten
- [x] Anzahl Absätze im Dokumentermitteln und vergleichen mit Metadaten
- [x] Im Dokument gekennzeichnete Sprachen für Textabschnitte ermitteln
- [x] In welchen Zeiträumen wurden diese Sprachkennzeichnungen verwendet (ab welchem Zeitpunkt eingeführt/veraltet?)
- [ ] Ermittlung RSIDs für Dokument, paragraphs, runs
- [x] Abgleich RSIDs in Dokument mit RSIDs in Metadaten (List all RSIDs only on one of them both)
- [x] Relation zwischen RSID von Paragraph und Run in Paragraph (zeitliche abfolge)
- [x] language und office release check jetzt auch noch für fonts
- [ ] Check RSID to track changes
- [x] highlight.ps1 (doc, RSID) show everything that RSID touches, with word as viewer
- [ ] Skript zum hinzufügen von Kommentaren für jeden run mit seiner zugehörigen RSID.
- [x] Skripte Optimieren für einen besseren Workflow
- [x] Anhand der Relation der RSIDs in Paragraphen und runs eine art timeline von veränderungen aufbauen (meist geht das nicht ganz, aber sollen wir trotzdem versuchen)
- [ ] terminal-tool to turn ooxml-to-pdf (exportPDF.ps1)
- [ ] Implementierung für Powerpoint
- [ ] Test for powerpoints: get info about wether AI generated that Powerpoint (isAI.ps1 -> Percentage)

### Optional Tasks:
- [x] dateiendung nicht verwenden um die richtige auslese zu finden
- [x] datastructure for versions, releases, fontreleases, also: fontrelease vs fontrelease in software
- [ ] rsid (revision safe identifiers) nutzen finden. verleich word vs libreoffice
- [x] change main to scan for ps1 scripts instead of manually saving them.
- [x] Dev-script to automatically test multiple files
- [?] What counts as a word (Absätze)
- [?] What characters are counted by docx that are not counted by script?
- [x] Compare RSIDs from settings.xml to document.xml
- [x] Do Word and Writer count differently - no
- [x] Change a file multiple times and compare the RSIDs (independent `RSID-Test/exportRsids.ps1`, see below)
- [x] Get list of languages and percentages how many percent are that language
- [x] Where are all the RSIDs
- [x] Are all RSIDs (p/r/etc) checked in the compare RSIDs script (all `rsid*` attributes, incl. rsidSect/rsidTr, recursively in word/*.xml)
- [ ] Wie ändern sich RSIDs, wenn Dokumente verändert werden. (neues zeichen, zeichen löschen, neuer paragraph, etc)
- [x] subsskripte sollen in einem unterordner neben main liegen (decluttering)
- [ ] RSID für copierten text (word-file ctrl+c word-file-2 ctrl+v)
- [ ] RSIDdefault eines Paragraphen wird verwendet, um Platz zu sparen, wenn runs innerhalb dieses Paragraphen die gleiche RSID hätten

### Thinking for later:
- [-] Was ist versionsnummer? Intern öffentlich identisch? Wann auf den markt gekommen
- [x] Datastructure for changes across versions and versions across time -> multiple CSVs
- [x] change metadata to test calculations vs read (number of words)
- [x] dev-script to auto tell all RSIDs with one click
- [x] script um die datei wieder zu zippen
- [ ] docx -> odt -> docx



### Next Possible Task:
- [ ] Implementierung für Excel


### Out of Scope:
- [ ] GUI additional to existing TUI




## Issues:
- [ ] No Idea, how things are being counted. Absätze sollten <w:p> sein aber sind nicht.
    - `test_long.docx` 133/35
    - `ProccessorAgreement.docx` 579/58
    - `SoftwareOrder.docx` 43/1
- [x] RSID sind zu unterschiedlich `ProccessorAgreement.docx`: 170 settings.xml vs 48 document parts -> daher auch keine ermittlung der RSIDs : Gewollt

## Information:
### RSID change over time:
`RSID-Test/exportRsids.ps1` is independent of `main.ps1`. Run
`pwsh -File RSID-Test/exportRsids.ps1` after each save of `RSID-Test/changefile.docx`.
It writes a timestamped `rsids-<time>.csv` (every RSID occurrence with kind, part,
element path and text snippet) and appends to `rsid-history.csv`, where each RSID
is marked `new`, `doc-added`, `doc-removed`, `unchanged` or `gone` relative to the
previous snapshot. `doc-removed` means the RSID is still in settings.xml but no
longer used in any document part - the normal signal for deleted text.

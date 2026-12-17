# Datosjekker

Sammenligner datokolonner fra to eller flere Excel-arbeidsbøker og skriver en tekstrapport med datoer som går igjen i hvert filpar.

## Kom i gang

Klon prosjektet, gå til prosjektmappen og bruk Python 3.11 eller nyere:

```sh
git clone https://github.com/mblystad/Datosjekker.git
cd Datosjekker
python -m venv .venv
```

Aktiver miljøet med `source .venv/bin/activate` på macOS/Linux eller `.\.venv\Scripts\Activate.ps1` i Windows PowerShell. Installer pakkene og prøv de syntetiske demoarbeidsbøkene:

```sh
python -m pip install -r requirements.txt
python examples/create_demo.py
python main.py examples/demo-1.xlsx examples/demo-2.xlsx
```

Rapporten `rapport_over_dato_kraesjer.txt` opprettes i arbeidsmappen og skal vise én felles dato, `2026-01-15`. Bruk `--output sti/rapport.txt` for et annet filnavn i en mappe som allerede finnes. Rapporter med samme filnavn blir overskrevet.

## Bruk egne filer

- Bruk `.xlsx`-filer med overskriften `Dato` i første regneark. Kolonnen kan stå hvor som helst, også først eller alene.
- Datoer kan være Excel-datoer eller tekst skrevet som `ÅÅÅÅ-MM-DD` eller `DD.MM.ÅÅÅÅ`. Klokkeslett i Excel-datoer blir ignorert. Tomme celler hoppes over, og hver felles dato vises én gang per filpar.
- Kjør `python main.py` for å velge to eller tre filer i grafisk visning. Det krever Tk (vanligvis `python3-tk` på Debian/Ubuntu) og et grafisk skrivebord. Med filnavn på kommandolinjen trenger du ikke Tk eller Excel.

Kjør kontrollene med `python -m unittest discover -s tests -v`.

## Lisens

Den eksisterende prosjektdokumentasjonen oppgir MIT-lisensen.

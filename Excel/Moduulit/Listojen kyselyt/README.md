# Listojen kyselyt – testauksen vertailuversio 1.5.4

Tämä versio on tarkoitettu eri Excel-listapohjien vertailuun. Koodin ja lokien tunniste on `1.5.4-rc1`. Käytä samoja moduuleja koko testikierroksen ajan. [Muutosloki](Logs/ListojenKyselyt_changelog.md) kuvaa rajaukset.

## Asennus Windowsissa

Aja komennot tämän tiedoston hakemistossa. Python 3 ja tkinter tarvitaan testityökaluihin. VBA-moduulien vienti käyttää vain Pythonin vakiokirjastoa.

```powershell
py -3 export_vba.py
py -3 -m pip install -r tools/requirements.txt
```

Lähdetiedostot ovat UTF-8-muodossa. Vientiskripti lisää moduulin nimen ja tuottaa Windows-1252-tiedostot CRLF-rivinvaihdoilla uuteen `vba-import`-hakemistoon. Olemassa olevaa hakemistoa ei korvata. Voit antaa uuden hakemistopolun parametrina.

1. Tee makrotyökirjasta testikopio. Ota alkuperäiset moduulit talteen VBA-editorin **File → Export File** -toiminnolla.
2. Tarkista erityisesti Module2:n mahdolliset listakohtaiset muutokset. Korvaa vastaavat yhteiset moduulit käyttäen **Remove Module** ja **File → Import File**. Tuo tiedostot vientihakemistosta. Säilytä Module3, ThisWorkbook, painikkeet ja listakohtaiset moduulit.
3. Valitse **Debug → Compile VBAProject**. Käytä luotettua makrotyökirjaa ja tarkista etusivun Access-polku ja kyselyt ennen ajoa. Älä oleta, että vanhassa muutoslokissa mainittu SQL-tarkistus on käytössä.
4. Aja **HaeData → Checkout → GenPrintout**. DB1-kysely määrää mukaan tulevat tietueet. Mahdollinen poistettujen tietueiden rajaus tehdään Accessissa.
5. Tallenna tuloste yksilöllisellä nimellä ja lähdekopio saman ajon DB1- ja DB2-tiedoilla. Älä nimeä tulostetta uudelleen ennen paketointia.

## Ajon tarkistus

Käynnistä `tools/Testipaketti.cmd`. Valitse lähdekopio, uusi tuloste ja mahdollinen oikeaksi tunnettu vertailutuloste. Vertailun voi ohittaa Peruuta-painikkeella. Ilmoita AddFooter-asetus ja kirjaa havainnot. Tarkista erikseen DB2-metatiedot, Info ja Revisions sekä esikatselussa rivien ja sarakkeiden rajat, viimeinen sarake ja yhteenveto.

Työkalu yhdistää tiedostonimen ja ajotunnuksen avulla lokirivit tiedostosta `%TEMP%\Proense-1.5.4-rc1.log`. Se tekee tulosteen viereen Testi-alkuisen ZIP-paketin, jossa ovat tuloste, kolme JSON-raporttia ja yksilöidyn ajon loki, jos se löytyi. Säilytä aineisto repon ulkopuolella. Tiedostot voivat sisältää asiakastietoja.

- **PASS** tarkoittaa, että suoritetut automaattiset tarkistukset läpäistiin.
- **REVIEW** vaatii havaintojen tarkistuksen. Syynä voi olla esimerkiksi puuttuva vertailukirja, sivunvaihto, varasuodatus tai vertailuero.
- **FAIL** kertoo lähdetarkistuksen tai raportoinnin virheestä. Katso yksittäisten raporttien virheet.

`tools/Tarkista.cmd` vertaa tallennettua tulostetta DB1-tietoihin ja TEMPLATEen. `tools/Vertaa.cmd` vertaa kahta tulostetta. Käytä valitsinta `--strict`, jos haluat mukaan myös normaalisti huomioiksi luokiteltavat erot. Tarkistimet eivät suorita makroja tai Access-kyselyjä.

## Testit ilman Officea tai projektitiedostoja

```powershell
py -3 tools/check_structure.py
py -3 tools/test_export.py
py -3 tools/test_patch.py
py -3 tools/test15.py
py -3 tools/test_baseline.py
```

Vientitesti tarkistaa molemmat moduulit lukitun testiversion SHA-256-tunnisteilla. Päivitä tunnisteet vain tarkoituksellisen versionvaihdon yhteydessä. Rakennetesti ei korvaa VBA-käännöstä. Valinnaiset testit `test_select.py` ja `test_controls.py` tarvitsevat paikalliset vertailuaineistot. Ensimmäinen käyttää instrumentti- ja piiriluettelotulosteita, jälkimmäinen vanhaa kontrollilähdettä ja sitä vastaavaa version 1.4 piiriluetteloa.

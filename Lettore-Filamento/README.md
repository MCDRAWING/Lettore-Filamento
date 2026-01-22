# Filament Reader (Lettore Filamento)

Tool Windows (C++/Win32) per analizzare i **G-code di Bambu Studio** e generare report (giornalieri/mensili) sull’utilizzo dei filamenti.

## Download
Vai nella sezione **Releases** del repository per scaricare la versione pronta (EXE + DLL). *(L’eseguibile è già compilato e distribuito come “portable”, senza installazione.)*

## Compatibilità
- Windows 10/11
- Input: file `.gcode` esportati da **Bambu Studio**

## Come usare
1. Metti i file `.gcode` in una cartella qualsiasi
2. Avvia `Lettore Filamento.exe`
3. Premi **Scegli cartella…** e seleziona la cartella dei `.gcode`
4. Premi **Analizza**
5. Premi **Apri report** per aprire i file creati

### Note
- Se “Mensile” è attivo, i report finiscono in `Report\YYYY-MM`
- Altrimenti finiscono in `Report\YYYY-MM-DD`
- Puoi trascinare un `.gcode` sulla finestra per analizzarlo velocemente

## Build da sorgenti (Visual Studio)
> Il progetto include i sorgenti, ma per compilare serve **libxlsxwriter** (header + libreria) e le sue dipendenze.

### Opzione A (consigliata): vcpkg
1. Installa vcpkg (una volta sola) e integra con Visual Studio:
   - `vcpkg integrate install`
2. Installa la libreria:
   - `vcpkg install libxlsxwriter:x64-windows`
3. Apri `Lettore Filamento.slnx` con Visual Studio
4. Seleziona **x64 / Release** e compila.

> Se Visual Studio non “vede” automaticamente le librerie di vcpkg, verifica che l’integrazione sia attiva oppure imposta manualmente:
> - **C/C++ → Generale → Directory di inclusione aggiuntive**
> - **Linker → Generale → Directory librerie aggiuntive**

### Opzione B: librerie in locale
Se preferisci non usare vcpkg, devi:
- avere `xlsxwriter.h` disponibile nelle include path
- linkare `xlsxwriter.lib`
- distribuire a runtime le DLL richieste (zlib/minizip/xlsxwriter, ecc.) insieme all’EXE

## Segnalazione problemi
Se qualcosa non funziona:
- fai uno screenshot
- indica la versione (scritta nel titolo)
- allega (se possibile) un `.gcode` di esempio o descrivi da quale stampa proviene

## Licenza
Scegli una licenza (es. MIT) prima di rendere pubblico il repository.

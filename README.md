# Provider Lookup (Excel -> EXE)

Jednostavna desktop aplikacija za pretragu providera i integracija iz Excel tablice.

## Ocekivani format Excela

- Podaci providera pocinju od reda 6.
- `A`: provider
- `B`: integracije odvojene zarezom
- `C`: link 1
- `D`: user 1
- `E`: password 1
- `F`: link 2
- `G`: user 2
- `H`: password 2

Ako `C` sadrzi tekst `no direct link check aggregator bo`, aplikacija koristi aggregator template iz gornjeg bloka:

- Kolone `C`, `D`, `E` predstavljaju razlicite agregatore
- Red `1`: opis integracije
- Red `2` ili `3`: link (podrzana oba formata)
- Red `4`: user
- Red `5`: password

## Pokretanje lokalno

```powershell
python -m pip install -r requirements.txt
python app.py
```

## Build standalone EXE

```powershell
./build_exe.ps1
```

Nakon builda rezultat je u `dist/ProviderLookup.exe`.

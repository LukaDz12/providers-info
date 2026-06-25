$ErrorActionPreference = 'Stop'

python -m pip install --upgrade pip
python -m pip install -r requirements.txt
python -m pip install pyinstaller

pyinstaller --noconfirm --onefile --windowed --name ProviderLookup app.py

Write-Host "EXE je generiran u dist/ProviderLookup.exe"

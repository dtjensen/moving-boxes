# Moving boxes

QR labels on each box open a phone page showing its room, destination, contents and photos.
Destination is where the box goes now (Storage or Temp Housing). Room is where it goes in the permanent house,
so storage boxes should have both.
Data lives in your personal OneDrive folder `MovingBoxes`; `inventory.xlsx` is generated from it.

## One-time setup (Windows, PowerShell)

1. Install Python 3 and Git. In this folder:
   `py -m venv .venv` then `.venv\Scripts\activate` then `pip install -r requirements.txt`
2. On GitHub, create a **public** repository `dtjensen/moving-boxes` (empty). Under Settings > Pages, set Source to **GitHub Actions**.
   The code and room names are public; box contents and photos are not in the repository.
3. Register the app at https://portal.azure.com > App registrations > New registration
   - Name: Moving Boxes. Supported accounts: **Personal Microsoft accounts only**.
   - Authentication > Add a platform > **Single-page application**, redirect URI `https://dtjensen.github.io/moving-boxes/` (keep the final slash).
   - Authentication > **Allow public client flows: Yes** (lets the script sign in).
   - API permissions > Microsoft Graph > Delegated > `Files.ReadWrite.All`.
   - Copy the **Application (client) ID**.
   If the portal says you need a directory, you have to create one (a free Azure account does this; signup may ask for a payment card).
4. `python box.py setup --client-id YOUR-ID`
5. `git init -b main`, `git remote add origin https://github.com/dtjensen/moving-boxes.git`, `python box.py deploy`
6. In OneDrive, share the `MovingBoxes` folder with each family member's Microsoft account, **Can edit**.

## Test before printing real labels

1. `python box.py new 1`
2. On your iPhone open https://dtjensen.github.io/moving-boxes/?b=001, sign in, save text, add a photo.
3. Do the same on a family member's phone with their own account. This is the riskiest step.
4. `python box.py labels 1 --outline`, print on plain paper at **Actual size**, hold it against a label sheet, and scan it.

## Everyday commands

| Command | Does |
|---|---|
| `python box.py new 20` | Creates the next 20 boxes |
| `python box.py labels 1-20` | PDF, default 2 labels per box |
| `python box.py labels 7 --copies 4 --start 5` | Reprint box 7, four labels, starting at label 5 |
| `python box.py set 3 --room Kitchen --dest Storage` | Edit (also `--contents`, `--copies`) |
| `python box.py set 1-6 --dest Storage` | Edit many at once |
| `python box.py list mixer` | Search |
| `python box.py set 3 --fragile --heavy` | Flags: `--open-first`, `--fragile`, `--heavy` (`--no-...` clears) |
| `python box.py list --open-first` | Show flagged boxes |
| `python box.py remove 7` / `restore 7` | Remove or bring back a box (number is never reused, photos kept) |
| `python box.py ai-key` | Turn on item lists from photos (`--remove` turns off) |
| `python box.py rooms add "Guest Room"` | Change room list, then `deploy` |
| `python box.py export` | Rebuild `inventory.xlsx` |
| `python box.py deploy` | Publish changes to the phone page |

Label positions run left to right, top to bottom (1-10). If print is off, use `--dx` / `--dy` (mm).
Edits made directly in Excel are overwritten by the next export.
The phone page needs a connection (check the signal at the storage unit) and may ask you to sign in again after a day or so.

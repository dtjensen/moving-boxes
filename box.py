#!/usr/bin/env python3
"""Moving box inventory: create boxes, print labels, edit, export, deploy."""
import argparse, io, json, subprocess, sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
CONFIG = ROOT / "web" / "config.json"
TOKEN_CACHE = Path.home() / ".moving-boxes-token.json"
GRAPH = "https://graph.microsoft.com/v1.0"
SCOPES = ["Files.ReadWrite.All"]
FOLDER = "MovingBoxes"
FLAGS = {"openFirst": "Open first", "fragile": "Fragile", "heavy": "Heavy"}


def load_config():
    return json.loads(CONFIG.read_text(encoding="utf-8"))


def save_config(cfg):
    CONFIG.write_text(json.dumps(cfg, indent=2) + "\n", encoding="utf-8")


def pad(n):
    return f"{int(n):03d}"


def parse_boxes(text):
    """'3', '1-20', '1-5,9' -> [ints]"""
    out = []
    for part in text.split(","):
        a, _, b = part.strip().partition("-")
        lo, hi = int(a), int(b or a)
        if lo < 1 or hi < lo:
            sys.exit(f"Bad box range: {part}")
        out.extend(range(lo, hi + 1))
    return list(dict.fromkeys(out))


class Drive:
    def __init__(self, cfg):
        import requests
        if not cfg["clientId"]:
            sys.exit("Run first: python box.py setup --client-id <id>   (see README)")
        self.cfg = cfg
        self.http = requests.Session()
        self.http.headers["Authorization"] = "Bearer " + self._token(cfg["clientId"])

    @staticmethod
    def _token(client_id):
        import msal
        cache = msal.SerializableTokenCache()
        if TOKEN_CACHE.exists():
            cache.deserialize(TOKEN_CACHE.read_text())
        app = msal.PublicClientApplication(
            client_id, authority="https://login.microsoftonline.com/consumers", token_cache=cache)
        accounts = app.get_accounts()
        result = app.acquire_token_silent(SCOPES, account=accounts[0]) if accounts else None
        if not result:
            flow = app.initiate_device_flow(scopes=SCOPES)
            if "message" not in flow:
                sys.exit(f"Sign-in could not start: {flow.get('error_description', flow)}")
            print(flow["message"], flush=True)
            result = app.acquire_token_by_device_flow(flow)
        if "access_token" not in result:
            sys.exit(f"Sign-in failed: {result.get('error_description', result)}")
        if cache.has_state_changed:
            TOKEN_CACHE.write_text(cache.serialize())
        return result["access_token"]

    def req(self, method, url, ok=(200, 201), **kw):
        r = self.http.request(method, url if url.startswith("http") else GRAPH + url, timeout=60, **kw)
        if r.status_code not in ok:
            sys.exit(f"OneDrive error {r.status_code} on {method} {url}\n{r.text[:500]}")
        return r

    def path(self, rel):
        return f"/drives/{self.cfg['driveId']}/items/{self.cfg['folderId']}:/{rel}"

    def box_numbers(self):
        url, found = self.path("boxes:/children"), []
        while url:
            r = self.req("GET", url, ok=(200, 404))
            if r.status_code == 404:
                break
            data = r.json()
            found += [int(i["name"]) for i in data["value"] if i["name"].isdigit()]
            url = data.get("@odata.nextLink")
        return sorted(found)

    def read_box(self, n):
        r = self.req("GET", self.path(f"boxes/{pad(n)}/box.json:/content"), ok=(200, 404))
        return r.json() if r.status_code == 200 else None

    def write_box(self, box):
        self.req("PUT", self.path(f"boxes/{pad(box['box'])}/box.json:/content"),
                 data=json.dumps(box, indent=2).encode(), headers={"Content-Type": "application/json"})

    def all_boxes(self):
        boxes = (self.read_box(n) for n in self.box_numbers())
        return [b for b in boxes if b and not b.get("removed")]

    def photos(self, n):
        r = self.req("GET", self.path(f"boxes/{pad(n)}/photos:/children"), ok=(200, 404))
        return r.json()["value"] if r.status_code == 200 else []


def blank_box(n, copies):
    return {"box": n, "room": "", "destination": "", "contents": "", "copies": copies}


def cmd_setup(a, cfg):
    if a.client_id:
        cfg["clientId"] = a.client_id.strip()
        save_config(cfg)
    d = Drive(cfg)
    r = d.req("GET", f"/me/drive/root:/{FOLDER}", ok=(200, 404))
    if r.status_code == 404:
        r = d.req("POST", "/me/drive/root/children", json={"name": FOLDER, "folder": {}})
    item = r.json()
    cfg["folderId"], cfg["driveId"] = item["id"], item["parentReference"]["driveId"]
    save_config(cfg)
    print(f"OneDrive folder '{FOLDER}' is ready. Now run: python box.py deploy")
    print("Then share that folder (Can edit) with your family from OneDrive.")


def cmd_new(a, cfg):
    d = Drive(cfg)
    start = max(d.box_numbers(), default=0) + 1
    copies = a.copies or cfg["defaultCopies"]
    for n in range(start, start + a.count):
        d.write_box(blank_box(n, copies))
        print(f"Created box {pad(n)}")
    print(f"Print them: python box.py labels {start}-{start + a.count - 1}")


def cmd_set(a, cfg):
    if a.room and a.room not in cfg["rooms"]:
        sys.exit(f"Unknown room. Choose from: {', '.join(cfg['rooms'])}  (add with: box.py rooms add NAME)")
    d = Drive(cfg)
    for n in parse_boxes(a.boxes):
        box = d.read_box(n)
        if not box or box.get("removed"):
            print(f"Box {pad(n)} does not exist or was removed, skipped")
            continue
        for key, val in (("room", a.room), ("destination", a.dest), ("contents", a.contents), ("copies", a.copies)):
            if val is not None:
                box[key] = val
        for key in FLAGS:
            if getattr(a, key) is not None:
                box[key] = getattr(a, key)
        d.write_box(box)
        print(f"Updated box {pad(n)}")


def flag_text(b):
    return ", ".join(label for key, label in FLAGS.items() if b.get(key))


def describe(b):
    flags = f"[{flag_text(b)}] " if flag_text(b) else ""
    return (f"{pad(b['box'])}  {b['room'] or '-':<18} {b['destination'] or '-':<13} "
            f"{flags}{b['contents'].replace(chr(10), '; ')}")


def cmd_remove(a, cfg):
    """Hide a box (or bring it back). Its number is never reused and its photos are kept."""
    removing = a.cmd == "remove"
    d = Drive(cfg)
    for n in parse_boxes(a.boxes):
        box = d.read_box(n)
        if not box or bool(box.get("removed")) == removing:
            print(f"Box {pad(n)}: nothing to do")
            continue
        if removing and not a.yes and input(f"Remove box {describe(box)}? [y/N] ").strip().lower() != "y":
            continue
        box["removed"] = removing
        d.write_box(box)
        print(f"{'Removed' if removing else 'Restored'} box {pad(n)}")


cmd_restore = cmd_remove


def cmd_list(a, cfg):
    boxes = Drive(cfg).all_boxes()
    words = [w.lower() for w in a.find]
    for b in boxes:
        if any(getattr(a, key) and not b.get(key) for key in FLAGS):
            continue
        if (a.room and b["room"] != a.room) or (a.dest and b["destination"] != a.dest):
            continue
        if all(w in describe(b).lower() for w in words):
            print(describe(b))


def cmd_ai_key(a, cfg):
    """Store (or remove) the Claude API key the phone page uses to list items in photos."""
    from getpass import getpass
    d = Drive(cfg)
    if a.remove:
        d.req("DELETE", d.path("ai.json").rstrip(), ok=(204, 404))
        print("Key removed. Photos will upload without item lists.")
        return
    key = getpass("Paste the API key (nothing will show), then press Enter: ").strip()
    if not key.startswith("sk-ant-"):
        sys.exit("That does not look like a Claude API key. Nothing was saved.")
    d.req("PUT", d.path("ai.json:/content"), data=json.dumps({"key": key}).encode(),
          headers={"Content-Type": "application/json"})
    print(f"Saved in your OneDrive {FOLDER} folder. Anyone you share that folder with can read it.")


def cmd_rooms(a, cfg):
    if a.action != "list":
        if not a.name:
            sys.exit("Give a room name")
        if a.action == "add" and a.name not in cfg["rooms"]:
            cfg["rooms"].append(a.name)
        if a.action == "remove" and a.name in cfg["rooms"]:
            cfg["rooms"].remove(a.name)
        save_config(cfg)
        print("Saved. Run 'python box.py deploy' to update the phone page.")
    print("\n".join(cfg["rooms"]))


def cmd_labels(a, cfg):
    from labels import make_pdf
    numbers = parse_boxes(a.boxes)
    drive = None if a.offline else Drive(cfg)
    jobs = []
    for n in numbers:
        box = drive.read_box(n) if drive else blank_box(n, cfg["defaultCopies"])
        if box is None:
            sys.exit(f"Box {pad(n)} does not exist. Create it with 'box.py new', or use --offline.")
        if box.get("removed"):
            print(f"Box {pad(n)} was removed, skipped")
            continue
        copies = a.copies or box.get("copies") or cfg["defaultCopies"]
        jobs += [box] * min(5, max(1, int(copies)))
    if not jobs:
        sys.exit("Nothing to print.")
    out = Path(a.out or ROOT / "out" / f"labels-{pad(min(numbers))}-{pad(max(numbers))}.pdf")
    out.parent.mkdir(parents=True, exist_ok=True)
    sheets, next_pos = make_pdf(out, jobs, cfg["siteUrl"], a.start, a.dx, a.dy, a.outline)
    print(f"{len(jobs)} labels on {sheets} sheet(s): {out}")
    print(f"Next unused position on the last sheet: {next_pos}" if next_pos else "Last sheet is full.")


def cmd_export(a, cfg):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font
    d = Drive(cfg)
    wb = Workbook()
    ws = wb.active
    ws.title = "Boxes"
    ws.append(["Box", "Permanent house room", "Now in", "Contents", "Photos", "Open", "Flags"])
    for b in d.all_boxes():
        ws.append([b["box"], b["room"], b["destination"], b["contents"], len(d.photos(b["box"])), "Open box", flag_text(b)])
        row = ws.max_row
        for col in (2, 3, 4):  # keep typed text from being read as a formula
            ws.cell(row, col).data_type = "s"
        link = ws.cell(row, 6)
        link.hyperlink, link.style = f"{cfg['siteUrl']}?b={pad(b['box'])}", "Hyperlink"
        ws.cell(row, 1).number_format = "000"
        ws.cell(row, 4).alignment = Alignment(wrap_text=True, vertical="top")
    for letter, width in zip("ABCDEFG", (8, 20, 15, 60, 9, 12, 28)):
        ws.column_dimensions[letter].width = width
    for cell in ws[1]:
        cell.font = Font(bold=True)
    ws.freeze_panes = "B2"
    ws.auto_filter.ref = ws.dimensions
    buf = io.BytesIO()
    wb.save(buf)
    r = d.req("PUT", d.path("inventory.xlsx:/content"), ok=(200, 201, 423), data=buf.getvalue())
    if r.status_code == 423:
        sys.exit("inventory.xlsx is open somewhere. Close it and run export again.")
    print(f"Wrote {FOLDER}/inventory.xlsx ({ws.max_row - 1} boxes)")


def cmd_deploy(a, cfg):
    def git(*args, check=True):
        return subprocess.run(["git", "-C", str(ROOT), *args], check=check)
    git("add", "-A")
    if git("diff", "--cached", "--quiet", check=False).returncode:
        git("commit", "-m", a.message)
    git("push", "-u", "origin", "main")
    print(f"Pushed. The page updates in a minute or two: {cfg['siteUrl']}")


def main():
    p = argparse.ArgumentParser(description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    cfg = load_config()
    copies = dict(type=int, choices=range(1, 6), help="labels per box, 1-5")

    c = s.add_parser("setup", help="sign in and create the OneDrive folder"); c.add_argument("--client-id")
    c = s.add_parser("new", help="create N more boxes"); c.add_argument("count", type=int); c.add_argument("--copies", **copies)
    c = s.add_parser("labels", help="make an Avery 5163 PDF"); c.add_argument("boxes")
    c.add_argument("--copies", **copies)
    c.add_argument("--start", type=int, default=1, choices=range(1, 11), help="first free label on the sheet")
    c.add_argument("--dx", type=float, default=0, help="nudge right, mm")
    c.add_argument("--dy", type=float, default=0, help="nudge down, mm")
    c.add_argument("--outline", action="store_true", help="draw label edges for a test print")
    c.add_argument("--offline", action="store_true", help="blank labels without OneDrive")
    c.add_argument("--out")
    c = s.add_parser("set", help="edit one or more boxes"); c.add_argument("boxes")
    c.add_argument("--room"); c.add_argument("--dest", choices=cfg["destinations"]); c.add_argument("--contents")
    c.add_argument("--copies", **copies)
    for key, label in FLAGS.items():  # --fragile / --no-fragile
        c.add_argument("--" + label.lower().replace(" ", "-"), dest=key, action=argparse.BooleanOptionalAction)
    c = s.add_parser("list", help="list or search boxes"); c.add_argument("find", nargs="*")
    c.add_argument("--room"); c.add_argument("--dest", choices=cfg["destinations"])
    for key, label in FLAGS.items():
        c.add_argument("--" + label.lower().replace(" ", "-"), dest=key, action="store_true")
    c = s.add_parser("remove", help="remove boxes"); c.add_argument("boxes"); c.add_argument("--yes", action="store_true")
    c = s.add_parser("restore", help="bring back removed boxes"); c.add_argument("boxes")
    c = s.add_parser("ai-key", help="turn photo item lists on or off"); c.add_argument("--remove", action="store_true")
    c = s.add_parser("rooms", help="list/add/remove rooms")
    c.add_argument("action", nargs="?", default="list", choices=["list", "add", "remove"]); c.add_argument("name", nargs="?")
    s.add_parser("export", help="rebuild inventory.xlsx in OneDrive")
    c = s.add_parser("deploy", help="publish the phone page"); c.add_argument("-m", "--message", default="Update moving box app")

    a = p.parse_args()
    if a.cmd == "new" and not 1 <= a.count <= 200:
        p.error("count must be 1-200")
    globals()[f"cmd_{a.cmd.replace('-', '_')}"](a, cfg)


if __name__ == "__main__":
    main()

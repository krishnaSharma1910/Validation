"""Download the photos linked in a worksheet (SharePoint / OneDrive sharing links) to a local folder.

Separate from the checkers, under the CLAUDE.md exception for SharePoint photo links:
  - Microsoft Graph, signed in with the user's OWN Microsoft 365 login (they sign in themselves in
    the browser; read-only scope Files.Read.All). The sign-in token is cached in cache/ (gitignored).
  - Photos are saved only into a gitignored folder (default: real data/from_links/<worksheet name>/).
  - Nothing is uploaded. The console shows counts and file names only, never links or IDs.
  - Re-runs skip photos already downloaded (same name and size), so only new links are fetched.

A link to a folder downloads every photo inside it (subfolders included). A manifest.csv next to the
photos records, per worksheet row, which file(s) came from that row (no links stored).

Usage:
    python tools/fetch_from_links.py --excel "real data/Partial Data worksheet.xlsx" --column "Photo URL"
    python tools/fetch_from_links.py ... --device-code      # sign in with a code instead of a browser window
"""

import argparse
import base64
import csv
import re
import sys
import time
from pathlib import Path

import msal
import openpyxl
import requests

ROOT = Path(__file__).resolve().parents[1]
# Microsoft's own public sign-in app for Graph scripts ("Microsoft Graph Command Line Tools").
CLIENT_ID = "14d82eec-204b-4c2f-b7e8-296a70dab67e"
AUTHORITY = "https://login.microsoftonline.com/organizations"
SCOPES = ["Files.Read.All"]
GRAPH = "https://graph.microsoft.com/v1.0"
TOKEN_CACHE = ROOT / "cache" / "graph_token.json"
PHOTO_EXTS = {".jpg", ".jpeg", ".png", ".webp", ".heic"}


def sign_in(device_code: bool) -> str:
    cache = msal.SerializableTokenCache()
    if TOKEN_CACHE.is_file():
        cache.deserialize(TOKEN_CACHE.read_text(encoding="utf-8"))
    app = msal.PublicClientApplication(CLIENT_ID, authority=AUTHORITY, token_cache=cache)
    result = None
    accounts = app.get_accounts()
    if accounts:
        result = app.acquire_token_silent(SCOPES, account=accounts[0])
    if not result:
        if device_code:
            flow = app.initiate_device_flow(scopes=SCOPES)
            if "user_code" not in flow:
                raise SystemExit("Could not start sign-in with a code: " + flow.get("error_description", "unknown"))
            print(flow["message"], flush=True)  # tells the user where to go and the one-time code
            result = app.acquire_token_by_device_flow(flow)
        else:
            print("A browser window will open: sign in with your own Microsoft 365 account.", flush=True)
            result = app.acquire_token_interactive(SCOPES, prompt="select_account")
    if "access_token" not in result:
        desc = (result.get("error_description") or "").split("\n")[0]
        raise SystemExit(f"Sign-in failed: {result.get('error')}: {desc}")
    TOKEN_CACHE.parent.mkdir(parents=True, exist_ok=True)
    if cache.has_state_changed:
        TOKEN_CACHE.write_text(cache.serialize(), encoding="utf-8")
    print("Signed in.", flush=True)
    return result["access_token"]


def share_id(url: str) -> str:
    """Graph's id for a sharing link: 'u!' + unpadded base64url of the link."""
    return "u!" + base64.urlsafe_b64encode(url.strip().encode()).decode().rstrip("=")


class Graph:
    def __init__(self, token: str):
        self.s = requests.Session()
        self.s.headers["Authorization"] = f"Bearer {token}"

    def get(self, url: str, **kw) -> requests.Response:
        for _ in range(5):
            r = self.s.get(url if url.startswith("http") else GRAPH + url, timeout=60, **kw)
            if r.status_code in (429, 503):  # throttled: wait as told
                time.sleep(int(r.headers.get("Retry-After", "5")))
                continue
            return r
        return r

    def children(self, drive_id: str, item_id: str):
        url = f"/drives/{drive_id}/items/{item_id}/children?$select=id,name,size,file,folder,parentReference"
        while url:
            r = self.get(url)
            r.raise_for_status()
            data = r.json()
            yield from data.get("value", [])
            url = data.get("@odata.nextLink")


def safe_name(name: str) -> str:
    return re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", name).strip() or "unnamed"


def why(code: int) -> str:
    return {401: "sign-in expired", 403: "no access with this account", 404: "not found (deleted or moved?)"}.get(
        code, f"HTTP {code}")


def link_cells(excel: Path, column: str, sheet: str | None):
    wb = openpyxl.load_workbook(excel)
    ws = wb[sheet] if sheet else wb.worksheets[0]
    col = next((c.column for c in ws[1] if c.value and column.lower() in str(c.value).lower()), None)
    if col is None:
        raise SystemExit(f"No column whose header contains '{column}' in sheet '{ws.title}'.")
    for row in ws.iter_rows(min_row=2):
        c = row[col - 1]
        url = c.hyperlink.target if c.hyperlink and c.hyperlink.target else (
            str(c.value) if c.value and str(c.value).startswith("http") else None)
        yield c.row, (str(c.value) if c.value else ""), url


def main():
    ap = argparse.ArgumentParser(description="Download photos linked in a worksheet (read-only, your own login).")
    ap.add_argument("--excel", type=Path, required=True)
    ap.add_argument("--column", required=True, help="Text in the header of the link column, e.g. 'Photo URL'")
    ap.add_argument("--sheet", help="Sheet name (default: first sheet)")
    ap.add_argument("--out-dir", type=Path, help="Default: real data/from_links/<worksheet name>")
    ap.add_argument("--device-code", action="store_true", help="Sign in with a code instead of a browser window")
    args = ap.parse_args()

    out = args.out_dir or ROOT / "real data" / "from_links" / safe_name(args.excel.stem)
    out.mkdir(parents=True, exist_ok=True)
    cells = list(link_cells(args.excel, args.column, args.sheet))
    links = [(r, t, u) for r, t, u in cells if u]
    print(f"{len(links)} links found ({len(cells) - len(links)} rows without a link).", flush=True)
    if not links:
        return
    g = Graph(sign_in(args.device_code))

    manifest, tally = [], {"downloaded": 0, "already there": 0, "failed": 0}

    def save(item: dict, row: int, text: str) -> None:
        name = safe_name(item["name"])
        if Path(name).suffix.lower() not in PHOTO_EXTS:
            manifest.append([row, text, name, "skipped: not a photo"])
            return
        dest = out / name
        if dest.exists() and dest.stat().st_size != item.get("size"):
            dest = out / f"{Path(name).stem} (row {row}){Path(name).suffix}"  # same name, different photo
        if dest.exists() and dest.stat().st_size == item.get("size"):
            tally["already there"] += 1
            manifest.append([row, text, dest.name, "already there"])
            return
        drive = item["parentReference"]["driveId"]
        r = g.get(f"/drives/{drive}/items/{item['id']}/content", stream=True)
        if r.status_code != 200:
            tally["failed"] += 1
            manifest.append([row, text, name, "failed: " + why(r.status_code)])
            print(f"  row {row}: {name}: failed ({why(r.status_code)})", flush=True)
            return
        tmp = dest.with_suffix(dest.suffix + ".part")
        with tmp.open("wb") as f:
            for chunk in r.iter_content(1 << 20):
                f.write(chunk)
        tmp.replace(dest)
        tally["downloaded"] += 1
        manifest.append([row, text, dest.name, "downloaded"])

    for k, (row, text, url) in enumerate(links, 1):
        r = g.get(f"/shares/{share_id(url)}/driveItem?$select=id,name,size,file,folder,parentReference")
        if r.status_code != 200:
            tally["failed"] += 1
            manifest.append([row, text, "", "failed: " + why(r.status_code)])
            print(f"[{k}/{len(links)}] row {row}: link failed ({why(r.status_code)}), link: [hidden]", flush=True)
            if r.status_code == 401:
                break
            continue
        item = r.json()
        if "folder" in item:
            stack, n = [item], 0
            while stack:
                for child in g.children(item["parentReference"]["driveId"], stack.pop()["id"]):
                    if "folder" in child:
                        stack.append(child)
                    else:
                        save(child, row, text)
                        n += 1
            print(f"[{k}/{len(links)}] row {row}: folder link, {n} files", flush=True)
        else:
            save(item, row, text)
            print(f"[{k}/{len(links)}] row {row}: {manifest[-1][2]} ({manifest[-1][3]})", flush=True)

    with (out / "manifest.csv").open("w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["excel_row", "cell_text", "saved_as", "status"])
        w.writerows(manifest)
    print(f"Done: {tally['downloaded']} downloaded, {tally['already there']} already there, "
          f"{tally['failed']} failed. Saved in: {out.relative_to(ROOT) if out.is_relative_to(ROOT) else out.name}",
          flush=True)
    sys.exit(1 if tally["failed"] else 0)


if __name__ == "__main__":
    main()

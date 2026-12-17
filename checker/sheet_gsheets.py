"""Google Sheets: the same interface as XlsxSheet.

Coloring is done on a Drive copy of the spreadsheet by default, with
batchUpdate repeatCell requests whose field mask is ONLY
"userEnteredFormat.backgroundColor" -- the API then cannot change values,
formulas, number formats or anything else. Before coloring, the target
cells are read again from the copy and any cell whose value changed is
skipped; afterwards all values/formulas of the copy are compared with the
snapshot the decisions were made on.

Needs (only when a Google Sheet is used):
  .venv/bin/pip install google-api-python-client google-auth-oauthlib
and an OAuth client file ("google_credentials" in the config). The token is
kept in the Checker cache folder.
"""
import hashlib
import json
import re
from pathlib import Path

SCOPES = ["https://www.googleapis.com/auth/spreadsheets", "https://www.googleapis.com/auth/drive"]


def spreadsheet_id(src: str) -> str:
    if src.startswith("gsheet:"):
        return src[len("gsheet:"):]
    m = re.search(r"/spreadsheets/d/([A-Za-z0-9_-]+)", src)
    if not m:
        raise SystemExit(f"not a Google Sheets URL: {src}")
    return m.group(1)


def build_services(cfg: dict):
    try:
        from google.auth.transport.requests import Request
        from google.oauth2.credentials import Credentials
        from google_auth_oauthlib.flow import InstalledAppFlow
        from googleapiclient.discovery import build
    except ImportError:
        raise SystemExit("Google Sheets support needs: .venv/bin/pip install google-api-python-client "
                         "google-auth-oauthlib  (or download the sheet as .xlsx and check that)")
    token = Path(cfg["cache_dir"]) / "google_token.json"
    creds = Credentials.from_authorized_user_file(str(token), SCOPES) if token.is_file() else None
    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
        else:
            secrets = cfg.get("google_credentials")
            if not secrets:
                raise SystemExit('set "google_credentials" in the config to your OAuth client JSON file')
            creds = InstalledAppFlow.from_client_secrets_file(secrets, SCOPES).run_local_server(port=0)
        token.parent.mkdir(parents=True, exist_ok=True)
        token.write_text(creds.to_json())
    return build("sheets", "v4", credentials=creds), build("drive", "v3", credentials=creds)


def _hex_to_color(rgb: str) -> dict:
    return {"red": int(rgb[0:2], 16) / 255, "green": int(rgb[2:4], 16) / 255, "blue": int(rgb[4:6], 16) / 255}


def _color_desc(c) -> str:
    if not c:
        return "none"
    return "solid:" + "".join(f"{round(c.get(k, 0) * 255):02X}" for k in ("red", "green", "blue"))


def _a1(r, c):
    s = ""
    while c:
        c, rem = divmod(c - 1, 26)
        s = chr(65 + rem) + s
    return f"{s}{r}"


class GoogleSheet:
    kind = "gsheets"

    def __init__(self, src, sheet=0, header_row=1, cfg=None, sheets_service=None, drive_service=None):
        self.id = spreadsheet_id(src)
        if sheets_service is None:
            sheets_service, drive_service = build_services(cfg or {})
        self.svc, self.drive = sheets_service, drive_service
        meta = self.svc.spreadsheets().get(
            spreadsheetId=self.id,
            fields="properties.title,sheets(properties(sheetId,title,index),conditionalFormats)").execute()
        self.title = meta["properties"]["title"]
        sheets = sorted(meta["sheets"], key=lambda s: s["properties"]["index"])
        if isinstance(sheet, int):
            chosen = sheets[sheet]
        else:
            chosen = next((s for s in sheets if s["properties"]["title"] == sheet), None)
            if chosen is None:
                raise SystemExit(f"no sheet named {sheet!r}")
        self.sheet_name = chosen["properties"]["title"]
        self.sheet_gid = chosen["properties"]["sheetId"]
        self.header_row = header_row
        self.cf = chosen.get("conditionalFormats", [])
        self.formulas = self._values(self.id, "FORMULA")
        self.shown = self._values(self.id, "FORMATTED_VALUE")
        self.fingerprint = hashlib.sha256(json.dumps(self.formulas).encode()).hexdigest()
        grid = self.svc.spreadsheets().get(
            spreadsheetId=self.id, ranges=[self._range()],
            fields="sheets(data(rowData(values(userEnteredFormat(backgroundColor)))))").execute()
        self.fills = {}
        for ri, row in enumerate(((grid.get("sheets") or [{}])[0].get("data") or [{}])[0].get("rowData", []), 1):
            for ci, v in enumerate(row.get("values", []), 1):
                bg = (v.get("userEnteredFormat") or {}).get("backgroundColor")
                if bg and bg != {"red": 1, "green": 1, "blue": 1}:
                    self.fills[(ri, ci)] = bg
        hdr = self.shown[header_row - 1] if len(self.shown) >= header_row else []
        self.headers = {}
        for ci, v in enumerate(hdr, 1):
            if isinstance(v, str) and v.strip() and v.strip() not in self.headers:
                self.headers[v.strip()] = ci
        self.last_row = header_row
        for ri in range(len(self.shown), header_row, -1):
            row = self.shown[ri - 1]
            if any(str(row[c - 1]).strip() for c in self.headers.values() if c - 1 < len(row)):
                self.last_row = ri
                break

    def _range(self):
        return f"'{self.sheet_name}'"

    def _values(self, sid, render):
        res = self.svc.spreadsheets().values().get(spreadsheetId=sid, range=self._range(),
                                                   valueRenderOption=render).execute()
        return res.get("values", [])

    @staticmethod
    def _at(grid, r, c):
        if r - 1 < len(grid) and c - 1 < len(grid[r - 1]):
            v = grid[r - 1][c - 1]
            return None if v == "" else v
        return None

    def rows(self):
        return range(self.header_row + 1, self.last_row + 1)

    def is_formula(self, r, c):
        v = self._at(self.formulas, r, c)
        return isinstance(v, str) and v.startswith("=")

    def value(self, r, c):
        return self._at(self.shown, r, c)

    def raw(self, r, c):
        return self._at(self.formulas, r, c)

    def fill(self, r, c):
        return _color_desc(self.fills.get((r, c)))

    def fill_rgb(self, r, c):
        bg = self.fills.get((r, c))
        return _color_desc(bg)[6:] if bg else None

    def cf_for(self, r, c):
        out = []
        for rule in self.cf:
            has_fill = bool(((rule.get("booleanRule") or {}).get("format") or {}).get("backgroundColor")) or \
                "gradientRule" in rule
            for g in rule.get("ranges", []):
                if g.get("startRowIndex", 0) < r <= g.get("endRowIndex", 10 ** 7) and \
                        g.get("startColumnIndex", 0) < c <= g.get("endColumnIndex", 10 ** 5):
                    out.append((f"rows {g.get('startRowIndex', 0) + 1}-{g.get('endRowIndex', '')}", has_fill))
        return out

    def colors_in_use(self):
        return {_color_desc(c)[6:] for c in self.fills.values()}

    def apply_colors(self, colors: dict, expected_raw: dict, in_place=False, copy_name=None) -> dict:
        """colors: {(row, col): "RRGGBB"}; expected_raw: {(row, col): repr of
        the value decided on}. Returns {"url", "skipped": [A1 refs]}."""
        target = self.id
        if not in_place:
            target = self.drive.files().copy(fileId=self.id, body={"name": copy_name or f"{self.title} (Checker)"},
                                             supportsAllDrives=True).execute()["id"]
            meta = self.svc.spreadsheets().get(spreadsheetId=target, fields="sheets(properties(sheetId,title))").execute()
            gid = next(s["properties"]["sheetId"] for s in meta["sheets"]
                       if s["properties"]["title"] == self.sheet_name)
        else:
            gid = self.sheet_gid
        current = self._values(target, "FORMULA")
        skipped, requests = [], []
        for (r, c), rgb in sorted(colors.items()):
            if repr(self._at(current, r, c)) != expected_raw[(r, c)]:
                skipped.append(_a1(r, c))
                continue
            requests.append({"repeatCell": {
                "range": {"sheetId": gid, "startRowIndex": r - 1, "endRowIndex": r,
                          "startColumnIndex": c - 1, "endColumnIndex": c},
                "cell": {"userEnteredFormat": {"backgroundColor": _hex_to_color(rgb)}},
                "fields": "userEnteredFormat.backgroundColor"}})
        for i in range(0, len(requests), 500):
            self.svc.spreadsheets().batchUpdate(spreadsheetId=target,
                                                body={"requests": requests[i:i + 500]}).execute()
        after = self._values(target, "FORMULA")
        if after != current:
            raise SystemExit("Verification FAILED: values or formulas in the Google Sheet changed during coloring. "
                             "Check its version history.")
        return {"url": f"https://docs.google.com/spreadsheets/d/{target}/edit", "skipped": skipped}

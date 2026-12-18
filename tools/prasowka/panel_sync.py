#!/usr/bin/env python3
"""Synchronizacja Panel/klienci.json i Panel/prasowka.json z SharePoint (CRMSystemPOC) przez Microsoft Graph.

Logowanie: device code flow na TEJ SAMEJ aplikacji Entra, co webowy CRM (ten sam client_id,
te same uprawnienia Sites.ReadWrite.All już przyznane przez logujących się użytkowników) —
bez zakładania nowej aplikacji i bez sekretów. Wymaga jednak, żeby w Entra, na istniejącej
aplikacji (App registrations -> CRM web -> Authentication -> Advanced settings), było włączone
"Allow public client flows" = Yes. To jedyna zmiana ustawień, jaką trzeba zrobić ręcznie.

Użycie:
    python3 panel_sync.py pull <plik_wyjsciowy.json>   # pobiera Panel/klienci.json
    python3 panel_sync.py push <plik_wejsciowy.json>   # wysyła plik jako Panel/prasowka.json
"""
from __future__ import annotations

import json
import pathlib
import sys

import msal
import requests

CLIENT_ID = "7277cae3-d05a-4a6f-8afe-2edb6b9b6365"
TENANT_ID = "4ad84be0-f918-4dfa-8006-a408554ec666"
SITE_HOST = "mescocompl.sharepoint.com"
SITE_PATH = "/sites/CRMSystemPOC"
SCOPES = ["Sites.ReadWrite.All"]
CACHE_PATH = pathlib.Path(__file__).parent / ".token_cache.json"
GRAPH = "https://graph.microsoft.com/v1.0"


def get_token() -> str:
    cache = msal.SerializableTokenCache()
    if CACHE_PATH.exists():
        cache.deserialize(CACHE_PATH.read_text(encoding="utf-8"))
    app = msal.PublicClientApplication(
        CLIENT_ID, authority=f"https://login.microsoftonline.com/{TENANT_ID}", token_cache=cache
    )
    accounts = app.get_accounts()
    result = app.acquire_token_silent(SCOPES, account=accounts[0]) if accounts else None
    if not result:
        flow = app.initiate_device_flow(scopes=SCOPES)
        if "user_code" not in flow:
            raise RuntimeError(f"Nie udało się rozpocząć logowania: {flow}")
        print(flow["message"])
        result = app.acquire_token_by_device_flow(flow)
    if cache.has_state_changed:
        CACHE_PATH.write_text(cache.serialize(), encoding="utf-8")
    if "access_token" not in result:
        raise RuntimeError(f"Logowanie nieudane: {result.get('error_description', result)}")
    return result["access_token"]


def graph_request(method: str, url: str, token: str, **kwargs) -> requests.Response:
    full_url = url if url.startswith("http") else f"{GRAPH}{url}"
    headers = {"Authorization": f"Bearer {token}", **kwargs.pop("headers", {})}
    r = requests.request(method, full_url, headers=headers, timeout=30, **kwargs)
    if not r.ok:
        raise RuntimeError(f"Graph {r.status_code} przy {method} {url}: {r.text[:300]}")
    return r


def site_id(token: str) -> str:
    r = graph_request("GET", f"/sites/{SITE_HOST}:{SITE_PATH}?$select=id", token)
    return r.json()["id"]


def pull(out_path: str) -> None:
    token = get_token()
    sid = site_id(token)
    r = graph_request("GET", f"/sites/{sid}/drive/root:/Panel/klienci.json:/content", token)
    data = r.json()
    out = pathlib.Path(out_path)
    out.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"Zapisano {out} ({len(data.get('clients', []))} firm, wygenerowano {data.get('generatedAt', '?')})")


def push(in_path: str) -> None:
    """Scala lokalny plik z aktualnym Panel/prasowka.json w SharePoint (klucz = GUID firmy),
    żeby wielu handlowców mogło niezależnie dopisywać swoje firmy bez nadpisywania cudzej pracy."""
    token = get_token()
    sid = site_id(token)
    local = json.loads(pathlib.Path(in_path).read_text(encoding="utf-8"))  # walidacja + dane do scalenia
    try:
        remote = graph_request("GET", f"/sites/{sid}/drive/root:/Panel/prasowka.json:/content", token).json()
    except RuntimeError as e:
        if "Graph 404" not in str(e):
            raise
        remote = {}
    merged = {**remote, **local}  # lokalne wpisy (te same GUID-y) nadpisują tylko swoje firmy
    graph_request(
        "PUT", f"/sites/{sid}/drive/root:/Panel/prasowka.json:/content", token,
        data=json.dumps(merged, ensure_ascii=False).encode("utf-8"), headers={"Content-Type": "application/json"},
    )
    print(f"Zapisano Panel/prasowka.json ({len(local)} firm z tego pliku scalone z {len(remote)} już istniejącymi, razem {len(merged)})")


def main() -> None:
    if len(sys.argv) != 3 or sys.argv[1] not in ("pull", "push"):
        print(__doc__)
        sys.exit(1)
    try:
        (pull if sys.argv[1] == "pull" else push)(sys.argv[2])
    except RuntimeError as e:
        print(f"Błąd: {e}", file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()

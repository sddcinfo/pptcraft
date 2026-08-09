# Sideloading the ppt-craft taskpane

This walks you through getting the local taskpane in front of a real
PowerPoint host. The backend (FastAPI + Qwen3.6) runs on the GB10; the
add-in shows up inside whichever PowerPoint you're running, talking back
over HTTPS.

## Prerequisites on the GB10

```bash
# 1. Install ppt-craft (from the repo root, ideally into a virtualenv)
pip install -e .

# 2. Install mkcert (one-time; needed for trusted local HTTPS)
mise use -g mkcert@latest # or apt install mkcert

# 3. Provision local-CA HTTPS certificates
ppt-craft cert init
# → installs the local CA into the system trust store
# → issues a SAN cert for localhost / 127.0.0.1 / gb10.local under
# ~/.local/share/ppt-craft/tls/

# 4. Build the baked theme templates (3 themes + manifest icons)
ppt-craft themes build

# 5. Boot the server (loopback only by default)
ppt-craft serve
# Prints:
# ppt-craft - auth token: <random>
# qwen backend: http://localhost:8010
# taskpane: https://127.0.0.1:3030/taskpane.html
# manifest: https://127.0.0.1:3030/manifest.xml
# standalone: https://127.0.0.1:3030/standalone
```

For a remote PowerPoint (Mac/Win on the LAN), bind to the LAN interface:

```bash
ppt-craft serve --host 0.0.0.0
# Then on the PowerPoint machine, trust the server's mkcert CA. Find the
# root CA on the server with `mkcert -CAROOT` (the `rootCA.pem` inside),
# copy it to the client, and import it as a trusted root certificate
# (Keychain on Mac, certmgr on Windows).
```

## Emit a manifest

The manifest's URLs must match where the PowerPoint host can reach the
GB10. Pick the right host:

```bash
# Loopback (PowerPoint Online running in a browser ON the GB10):
ppt-craft manifest --host localhost --port 3030 --out manifest.xml

# LAN demo (PowerPoint on a separate machine that reaches the GB10):
ppt-craft manifest --host gb10.local --port 3030 --out manifest.xml
# (or the GB10's LAN IP, if `gb10.local` isn't resolvable)
```

The manifest pins a UUID under `~/.local/share/ppt-craft/install.id` so
re-emitting produces a byte-identical `<Id>` (PowerPoint pins state to
the Id; rotating it forces re-sideloading).

## Sideload - PowerPoint Online (Linux/Mac/Windows browser)

1. Open <https://powerpoint.office.com> and create or open a deck.
2. **Home → Add-ins → More Settings → Upload My Add-in.**
3. Browse to `manifest.xml` and click **Upload**.
4. The "Claude" button appears on the Home ribbon.
5. Click it - the taskpane loads from the GB10.
6. Paste the bearer token (printed when you ran `ppt-craft serve`) when
   prompted; it's persisted in browser localStorage thereafter.

The manifest is stored per-browser-localStorage on PowerPoint Online -
clearing the cache or switching browsers means a one-time re-sideload.

## Sideload - PowerPoint Desktop (Mac)

1. Drop `manifest.xml` into `~/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef/`.
   Create the path if it doesn't exist.
2. Open PowerPoint, **Insert → My Add-ins → MY ADD-INS → Claude (local Qwen)**.
3. Authorise the local CA cert (one-time): in Keychain Access, find the
   GB10's mkcert root CA and set it to **Always Trust**.

## Sideload - PowerPoint Desktop (Windows)

1. Set up a [shared folder catalog](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/create-a-network-shared-folder-catalog-for-task-pane-and-content-add-ins).
2. Drop `manifest.xml` in the shared folder.
3. Trust the local-CA cert: import `mkcert -CAROOT`'s `rootCA.pem` via
   `certutil -addstore -f Root rootCA.pem`.

## End-to-end demo flow

Once the taskpane is live in PowerPoint:

1. **Click in the chat box. Type:** *"build me a 6-slide internal
   review of GB10 Q2 capacity for engineering directors"*.
2. The bridge sends `{kind:"draft"}` over the WS.
3. The taskpane shows: `qwen model: …` → `storyline (6 slides):` → one
   `+ <slide title>` per build → `done - 6 slides built`.
4. Each `slide_ready` event drives `context.presentation.insertSlidesFromBase64(b64, options)` + (on replace mode) `slides.getItem(id).delete()`.
5. Click any slide and type *"convert bullets into a 4-bar chart with
   Q1=12 Q2=18 Q3=22 Q4=27"*. The bridge sends `{kind:"edit_slide"}`
   with `target_slide_id`. A new slide replaces the original; right-click
   the chart → **Edit Data** opens the embedded Excel grid.

## Troubleshooting

**`ppt-craft cert init` fails with "mkcert not found"**
Install mkcert first: `mise use -g mkcert@latest`.

**"Not Secure" warning in PowerPoint Online**
The browser hasn't trusted mkcert's CA. Re-run `mkcert -install` on the
GB10, then restart the browser.

**Taskpane loads but everything errors with 401**
The bearer token is missing or wrong. The token is persisted and stays
stable across restarts by default, so a plain restart keeps it valid; it
only changes if you boot with `--rotate-token` or pass a different
`--token`. Either:
- Refresh the taskpane, paste the token printed at boot.
- Boot with a fixed token: `ppt-craft serve --token my-stable-secret`.

**Backend rejects requests with 403 origin**
The server only accepts requests from `https://*.officeapps.live.com`,
`https://www.office.com`, `https://localhost:*`, `https://127.0.0.1:*`,
and `https://gb10.local:*`. Add your hostname to
`ALLOWED_ORIGIN_GLOBS` in `server.py` if you're testing from elsewhere.

**`Slide.id` errors: "PowerPointApi 1.8 not supported"**
Update PowerPoint. The add-in needs `PowerPointApi 1.8` for
`getImageAsBase64` and the current shape APIs. PowerPoint Online tracks
the latest; older desktop builds may need a Microsoft 365 update.

**Chart shows but `Edit Data` is greyed out**
Should not happen - the python-pptx chart path always emits the
embedded `Microsoft_Excel_Worksheet.xlsx` part and the `c:externalData`
link required by PowerPoint. If it does, file a bug with the .pptx
attached.

# dsh-endnote-cwyw

Use your local **EndNote** library from DeepSeek Harness (DSH): search references and insert them into Word as **live Cite While You Write fields**, with EndNote formatting the citation numbers and the bibliography.

## Features

- `endnote_refresh` — read the EndNote library (`.Data/sdb/sdb.eni`) into a local index (read-only, hot copy via `esentutl`);
- `endnote_search` / `endnote_get` — search title, authors, journal, keywords, abstract, DOI, year;
- `endnote_cite` — write an EndNote temporary citation `{Author, Year #RecNum}`, then run `ENFormatBibliography` so CWYW converts it into a real, refreshable `ADDIN EN.CITE` field and builds the bibliography;
- `endnote_docs` — list open Word documents;
- `endnote_format` — re-run EndNote formatting;
- `endnote_status` — backend, library path, index size, Word state.

## Backends

| Backend | When | Config |
|---|---|---|
| `local` | DSH, Word and EndNote on the same Windows machine | default; no SSH needed |
| `ssh` | DSH runs on Linux/macOS/server, Word on a Windows machine | set `ssh.host` etc.; Windows needs OpenSSH Server |

There is no EndNote or Word for Linux, so a Linux DSH can only use the `ssh` backend against a Windows host. **macOS is not supported yet** (EndNote for Mac uses a different automation interface).

## Requirements

- EndNote 21+ (ships the EndNote CWYW Word template);
- Microsoft Word on Windows;
- DSH `>= 0.2.2-rc.2` (uses DSH's bundled Node 24; no Python required).

## Install

```bash
dsh plugin --profile <profile> add dsh-endnote-cwyw
```

or add the package from the DSH **Plugins** page, then restart the profile.

## Configuration

```yaml
- id: dsh-endnote-cwyw
  config:
    backend: auto
    library:
      dataPath: 'C:\Users\you\Documents\My EndNote Library.Data'
                                      # Leave empty to auto-discover: EndNote's own
                                      # "Recent Libraries" list first (any drive),
                                      # then the system Documents folder (follows
                                      # OneDrive redirection automatically).
    ssh:
      host: 192.168.1.10
      port: 22
      user: yourname
      keyPath: ''
      knownHosts: ''
      extraArgs: []
    word:
      cwywTemplate: 'C:\Program Files\Common Files\ResearchSoft\Cwyw\21\EndNote Cwyw.dotm'
      autoFormat: true
```

## Usage

> Refresh my EndNote library, search for Dravet, and cite that record at the end of the open Word document.

The agent calls `endnote_refresh` → `endnote_search` → `endnote_cite`. Word then shows the citation in your current output style (for example `[1]` for numeric styles) plus a generated bibliography entry.

## Usage notes

Every pitfall we hit is written up in [docs/使用须知.md](https://github.com/WentaoLi-Med/dsh-endnote-cwyw/blob/main/docs/使用须知.md) (Chinese): multiple EndNote libraries open, Word started before EndNote, Word launched by automation (formatting macro becomes a no-op), `{Author, Year #N}` left unconverted, repeated formatting, and more - symptom → cause → fix.

## Limitations

- Start EndNote with the target library open before starting Word; CWYW's connection is established when Word starts.
- Keep **only the target library window** open in EndNote (close the others via File → Close Library); with several libraries open CWYW keeps asking "Select a Reference Library" and temporary citations never match.

- Only open Word documents can be targeted; EndNote must be running with the library open when formatting.
- Citations are fields created by EndNote itself, so re-running `endnote_format` (or Word's "Update Citations and Bibliography") is safe and idempotent; verified with three consecutive formats on 2026-12-03.
- The `ssh` backend creates a Windows scheduled task named `DSH-ENDNOTE-CWYW` (interactive session) to reach Word COM across sessions.
- Temporary citations match the record number inside the library EndNote currently has open: it must be the one in `library.dataPath`, otherwise CWYW stops on a "Select Matching Reference" dialog and nothing is converted (`endnote_status` reports EndNote's window title for a quick check, and `endnote_cite` warns when the libraries differ).
- macOS unsupported; Linux only through the `ssh` backend.

## Privacy

- Library snapshots and the index stay under `$DSH_HOME/storages/dsh-endnote-cwyw/`;
- Nothing is sent anywhere beyond your normal conversation with the model;
- The plugin never modifies or deletes anything in your EndNote library.

## License

MIT

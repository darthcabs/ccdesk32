# ccdesk32

A native Win32 client for Claude Code, written in Visual Basic 6: one 32-bit
EXE that runs on Windows 2000 through Windows 11. It is a small sibling of
[ccdesk](https://github.com/darthcabs/ccdesk) (Go + Gio) and speaks the same
Agent Client Protocol to `claude-agent-acp`.

- Pure Win32, no OCXs: CreateWindowExW, a RichEdit transcript (msftedit 4.1,
  or riched20 as a fallback) with line-by-line Markdown, a session sidebar
  (session/list + session/load), MessageBox permission prompts.
- Two ways to reach the connector:
  - **pipe**: automatic when `claude-agent-acp.exe` (and `claude.exe`) sit next
    to `ccdesk32.exe`, as with the official Windows release of the connector;
  - **tcp**: raw Winsock to a connector bridged onto the network (for Windows
    2000/XP, which can't run the connector), set in `ccdesk32.ini`.
- `ccdesk32.ini` (next to the EXE) also holds `cwd=`, `fontsize=` (points) and
  the remembered transcript `zoom=`.

## Building

1. Run `make_res.py` (needs `rsvg-convert` and Pillow) to write
   `ccdesk32.res`: the manifest (visual styles, DPI awareness) and the icon.
   Rerun it after editing `ccdesk32.manifest` or `ccdesk32.svg`.
2. Open `ccdesk32.vbp` in Visual Basic 6 and use File > Make ccdesk32.exe, or
   `VB6.EXE /make ccdesk32.vbp`.

Sources are ASCII with CRLF line endings, as VB6 expects (see `.gitattributes`).

## Tests

`tests/fake-agent.vbs` is a scripted ACP agent for trying pipe mode without a
real connector (`tests/pipe/ccdesk32.ini` points at it). Windows 2000's WSH 5.1
can't read StdIn properly, so run it on XP or later.

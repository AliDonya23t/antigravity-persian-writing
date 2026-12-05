# Persian Writing Antigravity Plugin

Natural, human-sounding Persian (Farsi) writing, orthography/ZWNJ linting, and low-token RTL Word (`.docx`) and PDF (`.pdf`) generation.

## Toggle On / Off (Zero Tokens When Off)

- **Default state**: Installed **disabled** (`"disabled": true` in `plugin.json`), so it consumes **0 tokens** until you turn it on.
- **Toggle in UI**: Open **Customizations → Installed → Persian Writing** in Antigravity and flip the switch **ON** or **OFF**.
- **Toggle in Chat / CLI**:
  - `/plugin enable persian-writing` / `/plugin disable persian-writing`
  - `agy plugin enable persian-writing` / `agy plugin disable persian-writing`
- **Per-project toggle** (activates only in one project via `.agents/skills/persian-writing/`):
  - `npx antigravity-persian-writing enable --project`
  - `npx antigravity-persian-writing disable --project`

## Python Dependencies (for DOCX / PDF generation)

```bash
pip install -r requirements.txt
```

# PPTX Retheme Workspace

Workspace repo for rebranding PowerPoint presentations. Uses the `pptx-retheme-skill`.

## Setup (one-time)

```bash
python3 -m venv .venv
.venv/bin/pip install -r requirements.txt
.venv/bin/playwright install chromium
```

## Usage

Just tell Claude what to retheme:

```
"Retheme data-governance-proposal/people-cert/proposal.pptx for https://www.ethnikiasfalistiki.gr/"
```

The skill handles everything - reads PPTX to name folders, discovers brand, and rebrands.

## Folder Structure (auto-managed)

```
{project}/                          # Named after PPTX content
├── people-cert/                    # Original client (from filename)
│   └── People Cert Proposal.pptx
├── ethniki/                        # Rebranded for Ethniki
│   ├── Ethniki_proposal.pptx       # Final output at root
│   └── assets/                     # All supporting files
│       ├── config.json
│       └── images/
│           └── logo.png
```

All folders named after clients - original and all rebrand targets.
Only the final PPTX at root, assets in subfolder.

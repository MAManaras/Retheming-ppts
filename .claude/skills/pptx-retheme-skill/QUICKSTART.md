# PPTX Retheme Skill

Rebrands PowerPoint files with a new client's colors, logo, and text.

## Trigger

```
"Retheme {file.pptx} for {client website or name}"
```

## What It Does

1. **Reads PPTX** to derive project name (e.g., "data-governance-proposal")
2. **Detects original client** from filename (e.g., "people-cert")
3. **Discovers new brand** from client website using `--auto`
4. **Creates config** at `{project}/{new-client}/config.json`
5. **Rebrands PPTX** - replaces colors, logos, text
6. **Outputs** to `{project}/{new-client}/`

## Folder Structure

```
{project}/
├── people-cert/      # Original client (auto-detected from filename)
├── ethniki/          # Rebranded for client 1
├── piraeus/          # Rebranded for client 2
```

All folders named after clients - original and targets.

## Examples

```
"Retheme proposal.pptx for https://www.piraeus.gr/"
"Rebrand template.pptx for Ethniki Asfalistiki"
```

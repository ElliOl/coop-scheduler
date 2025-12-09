# Clasp Quick Reference

**clasp** (Command Line Apps Script Projects) lets you edit Google Apps Script code locally and push it directly to Google.

## Setup (One Time)

```bash
npm install -g @google/clasp
clasp login
```

## Commands

### Deploy Code
```bash
clasp push              # Push all files from src/ to Apps Script
clasp status            # See what files will be pushed
```

### View & Edit
```bash
clasp open-script       # Open Apps Script editor in browser
```

### Pull Code
```bash
clasp pull              # Download code from Apps Script (if edited there)
```

### Logs & Debugging
```bash
clasp logs              # View execution logs
clasp run myFunction    # Run a function remotely
```

## Workflow

1. Edit files locally in `src/`
2. Run `clasp push` to deploy
3. Test in spreadsheet or Apps Script editor
4. Repeat!

## Notes

- Only files in `src/` are pushed (see `.claspignore`)
- Changes push instantly - no copy/paste needed
- Use your editor's features (autocomplete, git, etc.)


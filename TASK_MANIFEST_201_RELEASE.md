# Trade Format 2.0.1 release

Goal: release Trade Format independently after Bond Centre 5.1.1.
Scope: app.js, index.html, styles.css and release documentation.
Validation: JavaScript syntax, targeted field-validation assertions, diff check, production static-resource comparison.
Deployment: existing GitHub main / Cloudflare Pages pipeline.
Excluded: LOCAL_PREVIEW.md, sample data, Gateway and other worktrees.
Known scope: validation detects missing required fields, invalid numeric values and settlement speed; it does not verify transaction facts against external market data.

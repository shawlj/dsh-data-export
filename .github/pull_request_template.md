# Pull request

## Summary

<!-- One or two sentences describing the change and why it is needed. -->

## Related issues

<!-- Link issues with "Closes #123" where applicable. -->

## Type of change

- [ ] Bug fix
- [ ] New feature
- [ ] Documentation update
- [ ] Refactor or build change

## Checklist

- [ ] The change is covered by an issue or prior discussion.
- [ ] `node --check client.js`, `node --check index.js` and `node --check lib/*.js` pass.
- [ ] Lint reports no undefined or redeclared identifiers in modified files.
- [ ] The dialog was exercised against a running host, including the affected worksheet, filter or export format.
- [ ] `npm pack --dry-run` was reviewed: every referenced file (docs, locale, icons, `asserts/` images) is included.
- [ ] `README.md`, `README.en.md` and `CHANGELOG.md` describe the change where it is user-visible.
- [ ] Version numbers stay consistent across `package.json`, `CHANGELOG.md` and the `engines.dsh` range.

## Testing notes

<!-- Commands run, sessions or datasets used, and screenshots of the resulting UI or workbook. -->

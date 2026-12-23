# Contributing to StyleSweep

Thanks for your interest! This is a small public-domain project; contributions
of any size are welcome.

## Reporting bugs

Open an issue and include:

- Word version and platform (Windows / Mac / web)
- Which macro or add-in button you ran
- A small sample document (or description) that reproduces the problem
- What you expected vs. what happened

## Making changes

1. Fork and branch from `main`.
2. VBA code lives in `src/StyleSweep.bas`. Keep `Option Explicit`, declare
   all variables, and prefer named constants over magic values.
3. The task-pane add-in lives in `docs/addin/` (HTML/CSS/JS, no build step)
   with its manifest in `addin/office-js/`.
4. Test on a real document containing: plain paragraphs, bullets, numbered
   lists, bold/italic/bold-italic words, and at least one table.
5. If you changed the task pane, run `node --test tests/taskpane.test.js`.
6. Update `CHANGELOG.md` and open a pull request describing the change.

## Code of conduct

Be kind. That's the whole code.

## License

By contributing you agree your contribution is released into the public
domain under the same terms as the project (see LICENSE).

# Contributing

Thanks for helping. xlsx-base's value is that it behaves like Excel and keeps
files intact, so changes are judged on that first.

## Before you start

- Read [AGENTS.md](AGENTS.md): the layout, the commands and the rules (tests
  with every feature, fidelity, Excel's semantics, untrusted input).
- For anything larger than a fix, open an issue first so we can agree on the
  approach.
- Check [ROADMAP.md](ROADMAP.md) for what's wanted.

## Sending a change

1. Fork, branch from `main`, and keep the change to one subject.
2. Add tests: Rust tests for engine behaviour, fixture tests for anything that
   reads or writes files, Vitest for the grid's pure logic.
3. Run what CI runs:
   ```bash
   cd engine && cargo clippy --all-targets -- -D warnings && cargo test
   cd ../web && npm ci && npm run test:web && npm run build
   ```
4. If your change affects exported files, open the result in Excel and say in
   the pull request what you checked and in which version.
5. Open a pull request saying what changed and why.

## License

By contributing, you agree that your contribution is licensed under the
[Apache License 2.0](LICENSE), as section 5 of that license describes.

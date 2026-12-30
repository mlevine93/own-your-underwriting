# Contributing

Thanks for helping. Right now the project isn't accepting outside pull requests while the contributor agreement is reviewed. Bug reports are welcome: open an issue describing what broke.

**Never attach a real rent roll, T-12, or any confidential file to an issue or pull request.** Describe the layout instead (column headers, how subtotals look, how negative numbers are shown), or build a synthetic copy with made-up numbers.

## When pull requests open

- Every contributor will sign the [Contributor License Agreement](CLA.md) once, by posting a comment on their first pull request. The CLA lets the project be offered under both the AGPLv3 and a commercial license (see [COMMERCIAL.md](COMMERCIAL.md)). You keep ownership of your work.
- Every change to parsing or mapping needs a test. Expected values come from the synthetic sample data, not from running the parser.
- Test files must be synthetic. No real deal data, and nothing from any employer's or client's files, templates, or models.
- Run `pytest` before you open the pull request.

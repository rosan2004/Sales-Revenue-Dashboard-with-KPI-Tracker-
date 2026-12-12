# Contributing

Contributions that improve the workbook, screenshots, or project documentation are welcome.

## Fork and branch

1. Fork this repository on GitHub.
2. Clone your fork and configure the original repository as `upstream`:

   ```bash
   git clone https://github.com/<your-username>/Sales-Revenue-Dashboard-with-KPI-Tracker-.git
   cd Sales-Revenue-Dashboard-with-KPI-Tracker-
   git remote add upstream https://github.com/rosan2004/Sales-Revenue-Dashboard-with-KPI-Tracker-.git
   ```

3. Create a focused branch from the default branch:

   ```bash
   git switch main
   git pull upstream main
   git switch -c docs/describe-your-change
   ```

## Make and verify your changes

- Keep changes focused and explain user-visible workbook or documentation changes.
- Do not include real customer or other sensitive data in sample workbooks or screenshots.
- For workbook changes, open the file in a compatible version of Excel and check that it is valid before submitting it.
- This repository has no automated test suite; document the manual checks you performed.

## Commit and submit a pull request

1. Review the files you changed:

   ```bash
   git status --short
   git diff --check
   git diff
   ```

2. Commit with a clear message:

   ```bash
   git add <changed-files>
   git commit -m "docs: describe workbook usage"
   ```

3. Push your branch to your fork:

   ```bash
   git push -u origin docs/describe-your-change
   ```

4. Open a pull request from your branch to `rosan2004/Sales-Revenue-Dashboard-with-KPI-Tracker-` on GitHub. Describe the purpose of the change, list the files affected, and include relevant screenshots or validation notes.

Please keep pull requests focused and avoid committing temporary Excel lock files or unrelated generated files.

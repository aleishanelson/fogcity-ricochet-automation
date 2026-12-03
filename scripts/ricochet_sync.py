name: Ricochet Daily Sales Sync

on:
  schedule:
    - cron: '0 8 * * *'   # 1am PDT (UTC-7) = 08:00 UTC — runs AFTER midnight so the previous day's sales are included
    - cron: '0 19 * * *'  # 12pm PDT (UTC-7) = 19:00 UTC — midday refresh
  workflow_dispatch:      # Allow manual run from GitHub Actions tab

jobs:
  sync:
    runs-on: ubuntu-latest
    timeout-minutes: 15
    permissions:
      contents: write   # needed to push data.json back to the repo
      issues: write     # needed to open an issue if the sync fails, so a missed run doesn't go unnoticed

    steps:
      - name: Checkout repo
        uses: actions/checkout@v4

      - name: Set up Python
        uses: actions/setup-python@v5
        with:
          python-version: '3.12'

      - name: Install dependencies
        run: pip install playwright requests google-auth google-auth-httplib2 google-api-python-client
          && playwright install chromium --with-deps

      - name: Run sync script
        env:
          RICOCHET_EMAIL: ${{ secrets.RICOCHET_EMAIL }}
          RICOCHET_PASSWORD: ${{ secrets.RICOCHET_PASSWORD }}
          GOOGLE_SA_JSON: ${{ secrets.GOOGLE_SA_JSON }}
          SPREADSHEET_ID: ${{ secrets.SPREADSHEET_ID }}
        run: python scripts/ricochet_sync.py

      - name: Commit and push data.json
        run: |
          git config user.name "github-actions[bot]"
          git config user.email "github-actions[bot]@users.noreply.github.com"
          git add data.json
          git diff --staged --quiet || git commit -m "chore: update dashboard data [skip ci]"
          git push

      - name: Upload log on failure
        if: failure()
        uses: actions/upload-artifact@v4
        with:
          name: sync-log
          path: sync.log
      - name: Open issue on failure
        if: failure()
        uses: actions/github-script@v7
        with:
          script: |
            const runUrl = `${context.serverUrl}/${context.repo.owner}/${context.repo.repo}/actions/runs/${context.runId}`;
            await github.rest.issues.create({
              owner: context.repo.owner,
              repo: context.repo.repo,
              title: `Ricochet sync failed on ${new Date().toISOString().slice(0,10)}`,
              body: `The Ricochet daily sales sync workflow failed.\n\nWorkflow run: ${runUrl}\n\nCheck the "sync-log" artifact attached to this run for details. Note: because the date window is computed from the last entry in column F, a missed run is normally backfilled automatically the next time the sync succeeds -- but please verify Fog City Sales doesn't have a gap.`
            });

# GitHub Actions Workflows

This directory contains GitHub Actions workflows for the Draw.io Skills project.

## Pull request quality checks

[Quality](workflows/ci.yml) runs on pull requests with read-only access to repository contents.
Ubuntu and Windows each install locked npm dependencies and the parser and test packages.
Both jobs run the editable typography tests, native PowerPoint and rendered-region tests, and the same npm quality gate. The PDF fixtures here are generated with PyMuPDF. A separate Ubuntu job runs LibreOffice exports and vector readback with CJK fonts. Repeat these checks on the intended platform before accepting a figure.
Checkout does not persist credentials. No publishing credentials are needed.

## Release documentation deployment

[Deploy Documentation](workflows/deploy-docs.yml) runs when a GitHub Release is published.
Enable GitHub Actions as the source in the repository's Pages settings.
The read-only build job runs the same checks as the pull request workflow before uploading
the documentation artifact from `docs/.vitepress/dist`. Only the dependent deployment job
has Pages and OIDC write permissions. Pull requests and ordinary pushes cannot deploy.

## GitHub Pages Setup

To enable GitHub Pages deployment, follow these steps:

### 1. Enable GitHub Pages

1. Go to your repository settings
2. Navigate to **Pages** section (under "Code and automation")
3. Under **Source**, select **GitHub Actions**

### 2. Configure Base URL (if needed)

If your repository is not at the root of your GitHub Pages site, update the `base` configuration in `docs/.vitepress/config.ts`:

```typescript
export default defineConfig({
  base: '/drawio-skills/', // Replace with your repository name
  // ... other config
})
```

## Troubleshooting

### Build Fails

If the build fails, check:

1. **Dependencies:** Ensure `package.json` and `package-lock.json` are up to date
2. **Node version:** The workflows use Node 24
3. **Build command:** Run the full checks below

### Deployment Fails

If deployment fails, check:

1. **GitHub Pages is enabled** in repository settings
2. **Workflow permissions** are set correctly
3. **GITHUB_TOKEN** has necessary permissions

### Documentation Not Updating

If documentation doesn't update after deployment:

1. **Clear browser cache**
2. **Wait a few minutes** for GitHub Pages to propagate changes
3. **Check workflow logs** for any errors

## Run the checks locally

Use Node 24 and an activated Python 3.12 virtual environment. From the repository root run

```sh
npm ci
python -m pip install -r skills/drawio/scripts/adapters/python/requirements.txt -r tests/requirements-ci.txt
export DRAWIO_TEST_PYTHON="$(python -c 'import sys; print(sys.executable)')"
export DRAWIO_TEST_CODE_PARSERS=1
export PYTHONUTF8=1
python -B skills/drawio/scripts/academic/test_calibrate_type.py
python -B -m unittest discover -s tests -p "pptx_*_tests.py" -v
npm run ci
```

The npm gate checks versions, Markdown, the default test suite, parser integrations and the
documentation build. Verify that no test was skipped. The CLI fallback test disables Desktop
discovery only in its own subprocess. Other exports keep their usual Desktop detection.

## Workflow Status

You can check the status of workflows:

- **Actions tab:** View all workflow runs
- **Badges:** Add workflow status badges to README
- **Notifications:** Configure email notifications for workflow failures

## Adding Workflow Badges

Add these badges to your README to show workflow status:

```markdown
[![Deploy Docs](https://github.com/CDUTAKL/drawio-skills/actions/workflows/deploy-docs.yml/badge.svg)](https://github.com/CDUTAKL/drawio-skills/actions/workflows/deploy-docs.yml)
```

## Security

- Workflows use `GITHUB_TOKEN` which is automatically provided by GitHub
- No secrets or credentials need to be configured
- Builds use read-only access. Only the deployment job can write Pages and request an OIDC token.

## Contributing

When modifying workflows:

1. Test changes in a fork first
2. Test the release trigger only when publication is authorized
3. Document any new workflows in this README
4. Follow GitHub Actions best practices

## Local renderer verification

The Python discovery pattern runs every native presentation test module on both platforms and in the release build. Add new files under `tests/pptx_*_tests.py`. Both smoke scripts require fresh output directories.

`python -B tests/pptx_print_smoke.py .drawio-tmp/print-smoke` checks editable CJK text, vector output, script positions and stale-file rejection. It needs rsvg-convert, fontconfig and an installed Noto Sans CJK SC, PingFang SC or Source Han Sans SC family.

`python -B tests/pptx_render_smoke.py .drawio-tmp/pptx-smoke` exercises real LibreOffice and independent reference PNGs from rsvg-convert. Use a new directory on each run. The [PowerPoint guide](../skills/drawio/references/docs/editable-pptx.md) describes the manual checks. The hosted workflow does not claim to test the PowerPoint desktop app.

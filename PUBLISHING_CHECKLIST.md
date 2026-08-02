# Publishing Checklist

Use this checklist before publishing a release package.

- [ ] No real buyer data in repository.
- [ ] No real shop export files in repository.
- [ ] No competitor images in repository.
- [ ] No `__pycache__/` or `.pyc` files.
- [ ] `README.md` explains inputs, outputs, usage, and test command.
- [ ] `DISCLAIMER.md` explains data and business boundaries.
- [ ] `LICENSE` exists.
- [ ] `python tests/run_min_regression.py` passes.
- [ ] `SKILL.md` does not contain channel-specific publishing copy.
- [ ] Default script output does not create CSV tables unless `--export-csv` is used.

Current public version: `v1.0.0`

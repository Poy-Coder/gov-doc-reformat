# 启用 CI

`tests.yml` 是 GitHub Actions 配置。放在这里是因为首次推送时 token 没有 `workflow` 权限。

启用方式（二选一）：

1. 授权后启用（推荐）

   ```bash
   gh auth refresh -s workflow
   ```

   然后把 `tests.yml` 移回 `.github/workflows/` 并推送：

   ```bash
   mkdir -p .github/workflows
   git mv docs/ci/tests.yml .github/workflows/tests.yml
   git commit -m "启用 CI"
   git push
   ```

2. 在 GitHub 网页上手动创建 `.github/workflows/tests.yml`，内容照抄本文件。

未启用前，本地测试照常可用：

```bash
python -m unittest discover -s tests -v
```

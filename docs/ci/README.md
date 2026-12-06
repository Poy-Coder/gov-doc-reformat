# CI

`tests.yml` 曾放在这里，因为首次推送时 token 没有 `workflow` 权限，无法直接写
`.github/workflows/`。现已启用，正式配置在 [`.github/workflows/tests.yml`](../../.github/workflows/tests.yml)。

跑什么：

- 语法检查：`python -m compileall -q scripts tests`
- 单元测试：`python -m unittest discover -s tests -v`
- 矩阵：Python 3.10 与 3.12（`fail-fast: false`，一个版本失败不取消另一个）

本地复现：

```bash
pip install -r requirements.txt
python -m compileall -q scripts tests
python -m unittest discover -s tests -v
```

这个目录保留是为了记住「token 缺 `workflow` 权限」这个坑：新建仓库后如果 `gh repo create` 或
`git push` 报 `refusing to allow … workflow`，先跑 `gh auth refresh -s workflow`，再推 workflow 文件。

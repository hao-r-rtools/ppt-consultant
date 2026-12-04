# PPT 顾问

用本机收藏的模板制作可编辑的科研 PPT。仓库包含 Skill、制作脚本、说明和项目配置样例。每台电脑从自己的模板目录建立索引。

## 上传到 GitHub

在 GitHub 建立一个空的私有仓库，例如 `ppt-consultant`。从本目录运行以下命令，并把 `YOUR-USER` 换成你的 GitHub 用户名。也可以用 GitHub 的网页上传该目录内的文件和子目录。仓库首页应直接看到 `SKILL.md`。

```sh
git init -b main
git add .
git commit -m "Add ppt-consultant skill"
git remote add origin "git@github.com:YOUR-USER/ppt-consultant.git"
git push -u origin main
```

## 在 Linux 服务器安装

准备 Git、Python 3.10 及以上版本和已登录的 Codex CLI。这个公开仓库可以通过 HTTPS 直接克隆。预览用 LibreOffice 和模板需要的字体。把 PPT 模板放到你指定的目录，下面用 `~/ppt-templates` 举例。

```sh
mkdir -p "$HOME/.agents/skills"
git clone "https://github.com/hao-r-rtools/ppt-consultant.git" "$HOME/.agents/skills/ppt-consultant"
cd "$HOME/.agents/skills/ppt-consultant"
python3 -m venv .venv
.venv/bin/python -m pip install -r requirements.txt
.venv/bin/python scripts/library_manager.py set-dir "$HOME/ppt-templates"
.venv/bin/python scripts/library_manager.py learn
.venv/bin/python scripts/library_manager.py status
```

在你的项目目录启动 Codex，说「使用 `$ppt-consultant`，从这台服务器的模板库选版式制作文献汇报」。后续更新源码可在 Skill 目录运行 `git pull`，添加或更新模板后运行 `learn`。

在 Windows 上用该账号的 `.agents/skills/ppt-consultant` 目录，并用 `.venv/Scripts/python.exe` 运行上面的 Python 脚本。

## 迁移已积累的版式偏好

在原电脑用 `scripts/memory_store.py sync-export --out <模板目录>/.ppt-consultant-memory.json` 导出，随模板一起复制到服务器。服务器用 `scripts/memory_store.py sync-import --src <模板目录>/.ppt-consultant-memory.json` 合并。可用 `set-dir <模板目录> --preferred <模板文件名>` 设置默认偏爱的模板。

[Codex Skill 安装目录](https://learn.chatgpt.com/docs/build-skills#where-codex-loads-local-skills) · [GitHub 仓库复制说明](https://docs.github.com/en/repositories/creating-and-managing-repositories/cloning-a-repository)

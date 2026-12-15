# 真实操作记录 — ppt-710fbc72

本记录只包含实际执行的 Playground CLI、资源审计和公开发布步骤；凭据仅来自现有环境，不写入文件。

1. 验证 CLI 和现有会话身份。

   ```powershell
   playground.cmd --version
   playground.cmd auth status
   ```

   实际结果：CLI `0.1.61`，账号 `gelan`。

2. 下载并读取正式任务。

   ```powershell
   playground.cmd task download --challenge-id ppt-710fbc72 --out <downloaded-task-directory>
   ```

   实际结果：成功取得 `task.md`、`challenge.json`、`config.json`；`datasets=[]`。确认输出为 Agent 针对固定案例运行时生成的 PPTX、PDF/PNG、模板/内容/版本/渲染证据与动态 `result.json`。

3. 实现标准库 OOXML 模板适配资源。保留真实 master/layout/theme、placeholder、notes 和受保护部件；新增格式审计、旧稿→目标模板完整页账、显式字体与真实渲染字体检查，以及 `set_shape_geometry` 受控版心/标题/图表位置修复。生产代码不导入 `python-pptx`、PyMuPDF、lxml、Pillow、NumPy 或 Matplotlib。

4. 真实生成和负例测试。

   ```powershell
   python tests\run_full_suite.py --out work\inspection\format-run-04
   ```

   已完成的运行记录：**66/66 passed，28 positive / 38 negative**；六个 runner 返回码均为 0。包含真实 PPTX、LibreOffice PDF、Poppler PNG、第三方 import poison、只读 foreign-reader crosscheck。实测缺失字体、20% 图片拉伸、标题错位、模板 byte 改动、迁移漏页/重复/错误 hash、越界/遮挡/过期前置均按预期 non-pass 或拒绝。另一个主流程复跑因 10 分钟工具上限中断，未记为通过；没有将其计入上述结果，也没有残留 Python/LibreOffice 进程。

5. 整理干净文本提交目录并进行资源审计。

   ```powershell
   # Audit the explicit deliverable whitelist, not test-output directories.
   # Decode every file as UTF-8; parse every .py with ast and every .json with json.
   # Enforce <=50 files, <=500000 bytes/file, <=2000000 bytes total.
   ```

   初始干净目录结果：32 files，581,228 bytes；只有 `.md/.py/.json/.txt`，无二进制 PPT/PDF、cache、个人路径或凭据。追加本记录后在 dry-run 前重新计数。

6. 新建并公开独立 GitHub 仓库，未覆盖前两题仓库。

   ```powershell
   gh repo create gelandema/ppt-710fbc72-template-format-adapter --public --description <actual-description> --source <new-repository> --remote origin
   git push --set-upstream origin main
   gh api repos/gelandema/ppt-710fbc72-template-format-adapter/commits/main --jq .sha
   ```

   实际公开 URL：`https://github.com/gelandema/ppt-710fbc72-template-format-adapter`。首个公开提交：`93c89759fb9bda5fb84f271c975fbd315ceae707`。使用非交互 GitHub CLI 凭据 helper 后推送成功，远端 `main` hash 与本地一致。

7. 校验真实 conversation-record trace 并执行 Playground dry-run。

   ```powershell
   playground.cmd trace validate --trace <conversation-record.jsonl>
   playground.cmd submit --challenge-id ppt-710fbc72 --outputs <clean-deliverable> --skill <clean-deliverable> --trace <conversation-record.jsonl> --bundle-out <preflight.zip> --dry-run
   ```

   实际结果：JSONL 14 events、14 usable、`valid=true`；dry-run bundle 1,823,284 bytes，SHA-256 `cfaf16d033c3e5897c123d7e9a80d184b9a3e52f0ca0691395fbff7d2aa12128`。33 个 outputs 文本文件全部进入 manifest，Skill 通过 `--skill` 打包。

8. 正式提交与首次官方状态查询。

   ```powershell
   playground.cmd submit --challenge-id ppt-710fbc72 --outputs <clean-deliverable> --skill <clean-deliverable> --trace <conversation-record.jsonl> --bundle-out <submitted.zip>
   playground.cmd status --attempt-id 165751
   ```

   实际提交成功：Attempt `165751`，worker job `135887`，bundle 1,824,889 bytes，SHA-256 `3eb182e7aec9e2e423bc879db2f4b5278d7b8128afc992e9d725d2a7f4cb1244`。Skill manifest 为 1 个 Skill、33 文件、585,017 bytes。首次状态查询为 `queued`，queue position `1477`，`resultsJson=null`、`displayScore=null`、`scoreIsFinal=false`。当前官方成绩为 **pending**；API 的非最终 `score:0` 不解释为最终 0 分，也不据此推算成绩。

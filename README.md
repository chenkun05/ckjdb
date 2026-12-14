# ckjdb

存放 DeepSeek Harness 使用说明与文档生成脚本。

## 内容

| 文件 | 说明 |
|---|---|
| `DeepSeek Harness 使用说明.docx` | 面向 Windows 桌面端的中文用户手册（DSH 0.2.2-rc.5），约 20 页 |
| `build_dsh_manual.py` | 生成上述文档的脚本，基于 python-docx |
| `.gitignore` | 忽略本地临时文件与凭据 |

## 重新生成文档

需要 Python 3 和 python-docx：

```powershell
pip install python-docx
python build_dsh_manual.py
```

脚本会在当前目录输出 `DeepSeek Harness 使用说明.docx`。

## 说明

- 手册内容依据 DSH 0.2.2-rc.5 的安装文档与运行时行为编写，界面文字与配置项以实际运行的版本为准。
- 本仓库为公开仓库，请勿提交密钥、令牌或个人信息。

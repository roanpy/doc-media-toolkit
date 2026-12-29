# Dependency rationale / 依赖说明

The default installation represents the complete desktop product. It intentionally installs every Python dependency required by any shipped workspace so a user does not discover a missing extra only after dropping a supported file. CLI-only or feature-sliced packages are not published today.

默认安装代表完整桌面产品，主动安装四个工作区真实需要的全部 Python 依赖，避免用户拖入已声明支持的文件后才发现缺少 extra。目前不单独发布“仅 CLI”或按功能拆分的安装包。

## Python support / Python 支持范围

The project supports Python 3.11–3.13. [Pillow 13.0.0](https://pillow.readthedocs.io/en/stable/releasenotes/13.0.0.html) dropped Python 3.10.

项目支持 Python 3.11–3.13。[Pillow 13.0.0](https://pillow.readthedocs.io/en/stable/releasenotes/13.0.0.html) 已停止支持 Python 3.10。

### Pillow ImageMath

The locked Pillow 13.0.0 still includes the modules affected by [GHSA-rr9w-vmjp-9cg9](https://github.com/python-pillow/Pillow/security/advisories/GHSA-rr9w-vmjp-9cg9). The application does not use them. Standalone builds exclude both modules and check the executable and bundled files before distribution. This does not patch source installations. Once the upstream fix (13.1.0) is available on PyPI, raise the minimum version, refresh the lock and retest both platforms.

锁定的 Pillow 13.0.0 仍含受影响的模块，应用不使用它们。独立打包时排除这两个模块，并检查可执行文件和随包文件。该措施不修复从源码安装的 Pillow。待 PyPI 发布官方修复版（13.1.0）后，应提高最低依赖版本、更新锁文件，并在两个平台复测。

## Direct runtime dependencies / 直接运行时依赖

| Dependency | Required for | Decision |
| --- | --- | --- |
| defusedxml | Safe parsing of user-supplied Office XML parts | Required at the document/PPTX parsing trust boundary / 文档与 PPTX 解析边界必需 |
| Pillow | image decode/encode, previews, fingerprints, watermarks, all image compression paths | Required by most workspaces / 多数工作区必需 |
| PySide6 | desktop GUI, media playback, dialogs, settings | Required for the desktop app; not conceptually required by CLI-only use / 桌面应用必需，纯 CLI 理论上可不装 |
| python-pptx | PPTX structure and media operations | Required / 必需 |
| pypdf | PDF structure, metadata, and page operations | Required for PDF workflows / PDF 功能必需 |
| pypdfium2 | PDF rendering and validation | Required for PDF/document validation / PDF 与文档校验必需 |
| ReportLab | PDF/image-page generation and watermark output | Required for PDF generation / PDF 生成必需 |
| pikepdf | PDF embedded-image compression | Used only by the PDF compression branch, but included so the advertised PDF input works without a second install / 只服务 PDF 压缩，但为保证公开功能开箱可用而默认安装 |
| comtypes | Microsoft Office/WPS COM automation | Windows-only through an environment marker; never installed on macOS/Linux / 仅 Windows 条件安装 |

`lxml`, `packaging`, `charset-normalizer`, `typing-extensions`, `XlsxWriter`, the split PySide6 packages, Shiboken6, and PDFium component libraries are transitive dependencies selected by the direct packages. They must not be manually removed or pinned independently without testing the parent package. `defusedxml` is intentionally direct because it protects the user-file XML parsing boundary.

`lxml`、`packaging`、`charset-normalizer`、`typing-extensions`、`XlsxWriter`、拆分的 PySide6 包、Shiboken6 及 PDFium 内部组件均由直接依赖带入，不应脱离上游父包单独删除或随意锁版本。`defusedxml` 因位于用户文件 XML 解析信任边界而作为直接依赖保留。

## Non-runtime dependencies / 非运行时依赖

- `PyInstaller`: `build` extra; used to create standalone apps. Its bootloader becomes part of the artifact, so its exception notice is bundled.
- `Ruff`: `dev` extra; lint and formatting only.
- `setuptools >= 77.0.3`: `dev` extra and PEP 517 build backend. This is the
  minimum that supports the project's PEP 639 SPDX `license` and `license-files`
  metadata; locking it lets CI install the editable project with
  `--no-build-isolation` instead of fetching an unreviewed build-tool version.
- FFmpeg/FFprobe, LibreOffice, Microsoft Office, WPS Office, Keynote, Pages, and Poppler are native runtimes rather than Python package dependencies. Formal desktop packages bundle the pinned FFmpeg 8.1.2/x264/zlib build; source runs may use configured or system FFmpeg. The office engines and Poppler remain external unless an explicit offline LibreOffice build is requested.
- The manual Windows release workflow retrieves Poppler `26.02.0-0` from the upstream Windows packaging project and verifies its SHA-256 before running PDF tests; this pinned test input is not redistributed with the app.

- `PyInstaller` 属于 `build` extra，用于生成独立应用；bootloader 会进入产物，因此打包其例外条款。
- `Ruff` 属于 `dev` extra，只用于检查与格式化。
- `setuptools >= 77.0.3` 属于 `dev` extra 和 PEP 517 构建后端；这是支持本项目
  PEP 639 SPDX `license` 与 `license-files` 元数据的最低版本。将其锁定后，CI 可用
  `--no-build-isolation` 安装项目，避免临时下载未经锁定的构建工具版本。
- FFmpeg/FFprobe、LibreOffice、Microsoft Office、WPS Office、Keynote、Pages、Poppler 是原生运行时，不属于 Python 包依赖。正式桌面包内置固定源码构建的 FFmpeg 8.1.2/x264/zlib；源码运行可使用显式配置或系统 FFmpeg。办公引擎与 Poppler 仍是外部程序，除非显式构建完整离线 LibreOffice 版本。
- 手动 Windows 发布工作流从上游 Windows 打包项目下载 Poppler `26.02.0-0`，先校验 SHA-256 再运行 PDF 测试；该固定测试依赖不会随应用分发。

## Future split / 未来拆分条件

Do not split optional extras merely to reduce the dependency list. Add a separate `cli` or `pdf` extra only when the project publishes and tests a genuinely separate distribution whose supported feature set and error messages are clear. Until then, one complete dependency set is smaller operationally and safer for users.

不要只为缩短依赖列表就拆 extras。只有真正发布并持续测试独立 CLI/功能包，且支持范围和缺失提示明确时，才增加 `cli`、`pdf` 等拆分；在此之前，一套完整依赖对用户更稳定，工程维护成本也更低。

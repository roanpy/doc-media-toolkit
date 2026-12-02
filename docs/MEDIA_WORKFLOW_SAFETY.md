# Media workflow safety / 媒体整理安全边界

## Desktop task artifacts / 桌面过程文件

The desktop compressor writes reports and batch summaries into a private,
per-session temporary directory, with a separate subdirectory for each input.
Quality assessment and incremental optimization use the exact report returned
by the operation, not a guessed filename beside the source. Closing the
compression page after its workers finish removes that session's temporary data.
An abrupt process termination may leave temporary data for OS cleanup; it does
not leave reports or extracted working videos beside the source document.

桌面压缩的报告和批量摘要保存在独立会话临时目录中，每个输入拥有单独任务目录。
评估与增量提档使用实际报告路径。工作线程结束并关闭压缩页面后清理本会话临时数据。
异常退出可能留下系统临时文件，但不会将报告或过程视频写在源文档旁。

Existing source-adjacent reports, media folders and original backups are never
deleted by guessing their names. CLI report locations remain backward-compatible;
explicit CLI artifact retention still works. Historical sidecars are readable,
but the desktop app does not take ownership of or delete them.

For scripted workflows, pass `compact --report-dir <task-directory>` to keep
reports and default failure artifacts away from source files. Use a fresh
directory for each task to avoid same-stem report collisions.

不会通过文件名猜测并删除源目录中的历史报告、视频目录或原始备份。
CLI 默认报告位置和显式保留产物的行为保持兼容；历史报告可读取，但不会被桌面端认领或清理。
脚本调用可指定 `compact --report-dir <任务目录>`，将报告和默认失败产物与源文件分离；
每个任务使用独立目录，避免同名文件的报告冲突。

In-place compression retains a temporary original snapshot for the current
session's quality comparison and retry. This snapshot consumes additional disk
space until the page closes; it is **not a permanent original backup**.
Library hash aliases identify media; they do not prove original bytes are stored.
Keep original document backups when exact, byte-for-byte recovery is required.

覆盖压缩会临时保留原文件副本，供本会话的画质对比和提档使用，因此关闭页面前需额外磁盘空间。
此临时副本不是永久备份。哈希别名仅证明身份关联，不代表原始字节已保存；
需要逐字节还原时必须保留原始文档备份。

## Import naming and AI / 入库命名与 AI

Images and videos share portable naming/category rules. New embedded resources
with generic names such as `media1`, `image1`, numeric IDs or replacement
characters use factual document/part context as a fallback. Descriptive names
and existing libraries are not silently renamed. This fallback is not visual
recognition and cannot reliably repair every form of mojibake.

图片与视频共用跨平台命名和分类规则。新入库内嵌资源若只有 `media1`、`image1`、
数字 ID 或编码替代字符，则使用文档和媒体位置作为有依据的兜底名称。
不会自动改名已有库或已有明确业务名称；兜底命名不代表视觉识别，也不能可靠修复所有乱码。

AI naming/category suggestions remain optional and require review. Exact hashes
take precedence over visual similarity; similar topics are not proof of identity.
Source paths and original occurrence records remain separate from display names.

AI 命名和分类仍为可选建议，需要人工核对；精确哈希优先，题材相似不等于相同内容。
来源路径与原始引用记录独立于显示名称保留。

Audio matching also requires a decoded spectral intensity profile; a small
perceptual hash alone is insufficient. A decoding failure is "unavailable",
not "silent". Legacy fingerprints without sufficient audio evidence remain
readable, but cannot authorize automatic content matching. Exact registered
SHA-256 matches and existing PPTX associations are unaffected. Cleanup-only
legacy candidates still require decoded PCM verification before a family merge.

音轨匹配同时核对频谱强度特征，不能只依赖小型感知哈希；解码失败标记为不可用，
不能当作无音轨。旧记录缺乏充分音频证据时仍可读取，但不能用于自动同源判断。
已登记 SHA-256 的精确匹配及现有 PPTX 关联不受影响；整理中的旧指纹候选还须通过
解码后的 PCM 核验，才能确认跨族合并。

## Local verification / 本地验证

```sh
QT_QPA_PLATFORM=offscreen PYTHONPATH=src:tests .venv/bin/python -m unittest test_compression_report_lifecycle test_media_rules
QT_QPA_PLATFORM=offscreen PYTHONPATH=src:tests .venv/bin/python scripts/run_tests_isolated.py
.venv/bin/ruff check src tests scripts
.venv/bin/ruff format --check src tests scripts
.venv/bin/python scripts/check_public_safety.py
```

No Actions run, remote upload, library migration or public release is required
for this local validation and deployment workflow.

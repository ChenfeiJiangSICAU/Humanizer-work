#!/usr/bin/env python3
"""校验 humanizer-work 仓库包文件、版本号、模式同步及相对引用完整性（零外部依赖）。"""

from __future__ import annotations

import json
import re
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent


def read_text(path: Path) -> str:
    try:
        return path.read_text(encoding="utf-8")
    except OSError as error:
        raise SystemExit(f"无法读取 {path.relative_to(ROOT)}: {error}")


def require_match(match: re.Match[str] | None, message: str) -> re.Match[str]:
    if match is None:
        raise SystemExit(message)
    return match


def main() -> None:
    skill_path = ROOT / "SKILL.md"
    readme_path = ROOT / "README.md"
    plugin_path = ROOT / ".claude-plugin" / "plugin.json"
    marketplace_path = ROOT / ".claude-plugin" / "marketplace.json"
    openai_yaml_path = ROOT / "agents" / "openai.yaml"

    skill = read_text(skill_path)
    readme = read_text(readme_path)

    try:
        plugin = json.loads(read_text(plugin_path))
    except json.JSONDecodeError as error:
        raise SystemExit(f".claude-plugin/plugin.json JSON 格式错误: {error}")

    try:
        marketplace = json.loads(read_text(marketplace_path))
    except json.JSONDecodeError as error:
        raise SystemExit(f".claude-plugin/marketplace.json JSON 格式错误: {error}")

    # 1. YAML frontmatter 校验
    yaml_meta = require_match(
        re.match(r"\A---\r?\n(.*?)\r?\n---\r?\n", skill, re.DOTALL),
        "SKILL.md 必须以合法的 YAML frontmatter 开头",
    ).group(1)

    skill_name = require_match(
        re.search(r'(?m)^name:\s*["\']?([a-z0-9-]+)["\']?\s*$', yaml_meta),
        "SKILL.md YAML frontmatter 缺少合法的 name 字段",
    ).group(1)
    if skill_name != "humanizer-work":
        raise SystemExit(f"SKILL.md name 必须为 'humanizer-work'，实际为: {skill_name!r}")

    for unsupported in ("version:", "compatibility:", "allowed-tools:"):
        if re.search(rf"(?m)^{re.escape(unsupported)}", yaml_meta):
            raise SystemExit(f"SKILL.md 不应包含顶层不支持字段: {unsupported[:-1]}")

    # 2. 三处版本号一致校验
    skill_ver = require_match(
        re.search(r'(?m)^\s+version:\s*["\']?([0-9]+\.[0-9]+\.[0-9]+)["\']?\s*$', yaml_meta),
        "SKILL.md metadata.version 必须为三段式版本号",
    ).group(1)
    readme_ver = require_match(
        re.search(r"(?m)^- \*\*([0-9]+\.[0-9]+\.[0-9]+)\*\*", readme),
        "README.md 缺少版本历史条目（- **x.y.z**）",
    ).group(1)
    plugin_ver = str(plugin.get("version", ""))

    versions = {skill_ver, readme_ver, plugin_ver}
    if len(versions) != 1:
        raise SystemExit(
            f"三处版本号不一致: SKILL.md={skill_ver!r}, README.md={readme_ver!r}, plugin.json={plugin_ver!r}"
        )

    # 3. SKILL.md 唯一性、plugin.json 与 marketplace.json 校验
    skill_files = {p.relative_to(ROOT) for p in ROOT.rglob("SKILL.md")}
    if skill_path.is_symlink() or skill_files != {Path("SKILL.md")}:
        raise SystemExit(f"仓库根目录必须仅存在唯一正规 SKILL.md，实际发现: {sorted(map(str, skill_files))}")

    if plugin.get("name") != "humanizer-work":
        raise SystemExit(f"plugin.json name 必须为 'humanizer-work'，实际为: {plugin.get('name')!r}")
    if plugin.get("skills") != ["./"]:
        raise SystemExit("plugin.json 中的 skills 必须指向 ['./']")

    mkt_plugins = marketplace.get("plugins", [])
    if not any(isinstance(p, dict) and p.get("name") == "humanizer-work" for p in mkt_plugins):
        raise SystemExit("marketplace.json 中缺少 name='humanizer-work' 的插件条目")

    # 4. agents/openai.yaml 校验
    openai_yaml = read_text(openai_yaml_path)
    if "humanizer-work" not in openai_yaml:
        raise SystemExit("agents/openai.yaml 必须引用 $humanizer-work")

    # 5. 模式编号连续性与 README 汇总表同步校验
    pattern_numbers = [int(n) for n in re.findall(r"(?m)^### ([0-9]+)\. ", skill)]
    pattern_count = len(pattern_numbers)
    if pattern_count == 0 or pattern_numbers != list(range(1, pattern_count + 1)):
        raise SystemExit(f"SKILL.md 模式编号必须从 1 起连续递增无跳号: {pattern_numbers}")

    readme_numbers = [int(n) for n in re.findall(r"(?m)^\| ([0-9]+) \|", readme)]
    if sorted(readme_numbers) != pattern_numbers:
        raise SystemExit(
            f"README.md 表格须准确列出模式 1..{pattern_count} 各一次，实际为: {sorted(readme_numbers)}"
        )

    expected_heading = f"## {pattern_count} 条中文工作文档去 AI 味模式"
    if expected_heading not in readme:
        raise SystemExit(f"README.md 必须包含章节标题: {expected_heading!r}")

    # 6. 行数限制校验
    line_count = len(skill.splitlines())
    if line_count > 400:
        raise SystemExit(f"SKILL.md 总行数不得超过 400 行，当前为 {line_count} 行")

    # 7. SKILL.md 内引用的相对文件路径全部存在且非空，且已清除旧风格残留
    rel_links = set(re.findall(r"\]\(\./([^)]+)\)", skill))
    required_refs = {
        "references/format-formal-bw.md",
        "references/ppt-copy-and-structure.md",
        "templates/work_report_bw.sty",
        "templates/lab_report_bw.sty",
        "examples/work-report-formal-bw.pdf",
        "examples/work-report-formal-bw.docx",
        "examples/lab-report-formal-bw.pdf",
        "examples/lab-report-formal-bw.docx",
    }
    missing_refs = required_refs - rel_links
    if missing_refs:
        raise SystemExit(f"SKILL.md 缺少对必要参考文件/模板/样例的引用: {sorted(missing_refs)}")

    for rel in sorted(rel_links):
        target = ROOT / rel
        if not target.is_file() or target.stat().st_size == 0:
            raise SystemExit(f"SKILL.md 引用的相对文件不存在或为空: {rel}")

    deprecated_paths = (
        "references/format-academic-lab.md",
        "references/format-official-gbt9704.md",
        "references/format-gaokao-bw.md",
        "templates/work_report_gaokao.sty",
        "templates/lab_report_gaokao.sty",
        "examples/style-academic-lab.pdf",
        "examples/style-official-gbt9704.pdf",
        "examples/work-report-gaokao-bw.pdf",
        "examples/work-report-gaokao-bw.docx",
        "examples/lab-report-gaokao-bw.pdf",
        "examples/lab-report-gaokao-bw.docx",
        "gaokao-style-review",
    )
    for old_rel in deprecated_paths:
        if (ROOT / old_rel).exists():
            raise SystemExit(f"检测到应已移除的旧模板或临时目录: {old_rel}")

    # 8. 防回潮检查：所有文件路径与文本内容（排除校验脚本自身）不得出现 gaokao / 高考
    self_path = Path(__file__).resolve()
    text_exts = {".md", ".py", ".sty", ".tex", ".json", ".yaml", ".yml", ".txt"}
    for path in ROOT.rglob("*"):
        if ".git" in path.parts:
            continue
        rel_str = path.relative_to(ROOT).as_posix()
        if re.search(r"gaokao|高考", rel_str, re.IGNORECASE):
            raise SystemExit(f"检测到禁止的旧风格路径命名: {rel_str}")
        if path.is_file() and path.resolve() != self_path and path.suffix.lower() in text_exts:
            content = read_text(path)
            if re.search(r"gaokao|高考", content, re.IGNORECASE):
                raise SystemExit(f"文件 {rel_str} 仍包含旧风格命名关键字")

    print(
        f"humanizer-work v{skill_ver} 校验通过"
        f"（SKILL.md={line_count} 行，模式={pattern_count} 条，引用={len(rel_links)} 个文件）"
    )


if __name__ == "__main__":
    main()

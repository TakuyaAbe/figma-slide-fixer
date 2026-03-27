#!/usr/bin/env python3
"""
Figma Slides PPTX Font Fixer

Figma SlidesからエクスポートしたPPTXファイルのフォントを修正するスクリプト。
Figmaはエクスポート時にすべてのフォントを「Inter」に置換してしまうため、
このスクリプトで正しいフォントに戻します。

Usage:
    python fix_fonts.py input.pptx [output.pptx] [--font FONT] [--map MAP_JSON]

Examples:
    # すべてのInterを游ゴシックに置換
    python fix_fonts.py slides.pptx --font "游ゴシック"

    # フォントマッピングファイルを使用
    python fix_fonts.py slides.pptx --map font_map.json

    # 出力ファイル名を指定
    python fix_fonts.py slides.pptx fixed.pptx --font "Meiryo UI"
"""

import argparse
import json
import os
import re
import shutil
import sys
import tempfile
import zipfile
from pathlib import Path


# デフォルトのフォントマッピング
DEFAULT_FONT_MAP = {
    "Inter": "游ゴシック",
}

# テーマフォント用のマッピング（latin/ea/csそれぞれ指定可能）
DEFAULT_THEME_FONTS = {
    "majorFont": {
        "latin": "游ゴシック",
        "ea": "游ゴシック",
        "cs": "游ゴシック",
    },
    "minorFont": {
        "latin": "游ゴシック",
        "ea": "游ゴシック",
        "cs": "游ゴシック",
    },
}


def replace_fonts_in_xml(xml_content: str, font_map: dict[str, str]) -> str:
    """XML内のtypeface属性のフォント名を置換する。"""
    for old_font, new_font in font_map.items():
        # typeface="OldFont" → typeface="NewFont"
        xml_content = xml_content.replace(
            f'typeface="{old_font}"',
            f'typeface="{new_font}"',
        )
    return xml_content


def update_theme_fonts(xml_content: str, theme_fonts: dict) -> str:
    """テーマXML内のfontSchemeを更新する。

    テーマファイルのmajorFont/minorFont内のlatin/ea/csフォントを更新。
    """
    for font_role in ("majorFont", "minorFont"):
        if font_role not in theme_fonts:
            continue
        role_tag = f"a:{font_role}"
        fonts = theme_fonts[font_role]

        for script, typeface in fonts.items():
            tag = f"a:{script}"
            # <a:latin typeface="Inter"/> のようなパターンを置換
            pattern = rf'(<{tag}\s+typeface=")([^"]*?)(")'
            replacement = rf'\g<1>{typeface}\3'

            # font_role ブロック内のみ置換するため、ブロックを探す
            role_pattern = rf'(<{role_tag}>)(.*?)(</{role_tag}>)'
            match = re.search(role_pattern, xml_content, re.DOTALL)
            if match:
                block = match.group(2)
                new_block = re.sub(pattern, replacement, block)
                xml_content = xml_content.replace(
                    match.group(0),
                    f"{match.group(1)}{new_block}{match.group(3)}",
                )

    return xml_content


def fix_pptx(
    input_path: str,
    output_path: str,
    font_map: dict[str, str],
    theme_fonts: dict | None = None,
    dry_run: bool = False,
) -> dict:
    """PPTXファイル内のフォントを修正する。

    Args:
        input_path: 入力PPTXファイルパス
        output_path: 出力PPTXファイルパス
        font_map: {旧フォント名: 新フォント名} の辞書
        theme_fonts: テーマフォント設定（Noneの場合はfont_mapのみ使用）
        dry_run: Trueの場合、実際の変更を行わず差分のみ表示

    Returns:
        変更統計情報の辞書
    """
    stats = {
        "files_processed": 0,
        "files_modified": 0,
        "replacements": 0,
        "details": [],
    }

    with tempfile.TemporaryDirectory() as tmp_dir:
        # PPTXを展開
        with zipfile.ZipFile(input_path, "r") as zin:
            zin.extractall(tmp_dir)
            file_list = zin.namelist()

        # 各XMLファイルを処理
        for file_name in file_list:
            file_path = os.path.join(tmp_dir, file_name)
            if not file_name.endswith((".xml", ".rels")):
                continue

            stats["files_processed"] += 1

            with open(file_path, "r", encoding="utf-8") as f:
                original = f.read()

            modified = original

            # テーマファイルの場合は特別処理
            if "theme" in file_name and theme_fonts:
                modified = update_theme_fonts(modified, theme_fonts)

            # 全XMLでフォント置換
            modified = replace_fonts_in_xml(modified, font_map)

            if modified != original:
                stats["files_modified"] += 1
                # 置換回数をカウント
                count = 0
                for old_font in font_map:
                    count += original.count(f'typeface="{old_font}"')
                stats["replacements"] += count
                stats["details"].append(
                    {"file": file_name, "replacements": count}
                )

                if not dry_run:
                    with open(file_path, "w", encoding="utf-8") as f:
                        f.write(modified)

        if not dry_run:
            # 修正済みファイルを再ZIP
            with zipfile.ZipFile(output_path, "w", zipfile.ZIP_DEFLATED) as zout:
                for file_name in file_list:
                    file_path = os.path.join(tmp_dir, file_name)
                    if os.path.isfile(file_path):
                        zout.write(file_path, file_name)

    return stats


def load_font_map(map_path: str) -> tuple[dict[str, str], dict | None]:
    """JSONファイルからフォントマッピングを読み込む。

    JSONフォーマット例:
    {
        "fontMap": {
            "Inter": "游ゴシック",
            "Roboto": "Noto Sans JP"
        },
        "themeFonts": {
            "majorFont": {"latin": "游ゴシック", "ea": "游ゴシック", "cs": "游ゴシック"},
            "minorFont": {"latin": "游ゴシック", "ea": "游ゴシック", "cs": "游ゴシック"}
        }
    }
    """
    with open(map_path, "r", encoding="utf-8") as f:
        data = json.load(f)

    font_map = data.get("fontMap", data)
    theme_fonts = data.get("themeFonts")

    # トップレベルが直接マッピングの場合
    if "fontMap" not in data and "themeFonts" not in data:
        font_map = data
        theme_fonts = None

    return font_map, theme_fonts


def print_stats(stats: dict, font_map: dict[str, str]) -> None:
    """変更統計を表示する。"""
    print("\n=== フォント修正結果 ===")
    print(f"処理ファイル数: {stats['files_processed']}")
    print(f"変更ファイル数: {stats['files_modified']}")
    print(f"置換回数: {stats['replacements']}")
    print(f"\nフォントマッピング:")
    for old, new in font_map.items():
        print(f"  {old} → {new}")
    if stats["details"]:
        print(f"\n変更されたファイル:")
        for detail in stats["details"]:
            print(f"  {detail['file']}: {detail['replacements']}箇所")


def main():
    parser = argparse.ArgumentParser(
        description="Figma Slides PPTX フォント修正ツール",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
使用例:
  python fix_fonts.py slides.pptx --font "游ゴシック"
  python fix_fonts.py slides.pptx fixed.pptx --font "Meiryo UI"
  python fix_fonts.py slides.pptx --map font_map.json
  python fix_fonts.py slides.pptx --dry-run --font "Noto Sans JP"
        """,
    )
    parser.add_argument("input", help="入力PPTXファイル")
    parser.add_argument("output", nargs="?", help="出力PPTXファイル（省略時は _fixed を付与）")
    parser.add_argument(
        "--font",
        help="Interの置換先フォント名（例: '游ゴシック'）",
    )
    parser.add_argument(
        "--font-latin",
        help="Latin文字用フォント（--fontと併用で分けたい場合）",
    )
    parser.add_argument(
        "--font-ja",
        help="日本語用フォント（--fontと併用で分けたい場合）",
    )
    parser.add_argument(
        "--map",
        help="フォントマッピングJSONファイルのパス",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="変更をプレビューのみ（ファイルを書き出さない）",
    )
    parser.add_argument(
        "--source-font",
        default="Inter",
        help="置換元のフォント名（デフォルト: Inter）",
    )

    args = parser.parse_args()

    # 入力ファイルの確認
    if not os.path.exists(args.input):
        print(f"エラー: ファイルが見つかりません: {args.input}", file=sys.stderr)
        sys.exit(1)

    if not args.input.lower().endswith(".pptx"):
        print("警告: .pptx以外のファイルが指定されています", file=sys.stderr)

    # 出力パス
    if args.output:
        output_path = args.output
    else:
        stem = Path(args.input).stem
        suffix = Path(args.input).suffix
        output_path = str(Path(args.input).parent / f"{stem}_fixed{suffix}")

    # フォントマッピングの構築
    font_map = {}
    theme_fonts = None

    if args.map:
        font_map, theme_fonts = load_font_map(args.map)
    elif args.font:
        font_map = {args.source_font: args.font}
        target = args.font
        theme_fonts = {
            "majorFont": {
                "latin": args.font_latin or target,
                "ea": args.font_ja or target,
                "cs": target,
            },
            "minorFont": {
                "latin": args.font_latin or target,
                "ea": args.font_ja or target,
                "cs": target,
            },
        }
    elif args.font_latin or args.font_ja:
        # latin/jaのみ指定された場合
        latin = args.font_latin or "Inter"
        ja = args.font_ja or "Inter"
        font_map = {}
        if latin != "Inter":
            font_map["Inter"] = latin
        theme_fonts = {
            "majorFont": {"latin": latin, "ea": ja, "cs": latin},
            "minorFont": {"latin": latin, "ea": ja, "cs": latin},
        }
        # Interをjaフォントにも置換（ea属性はXMLで別途処理されるが、
        # typeface="Inter"という文字列自体は置換が必要）
        if ja != "Inter" and "Inter" not in font_map:
            font_map["Inter"] = ja
    else:
        # デフォルト設定を使用
        font_map = DEFAULT_FONT_MAP.copy()
        theme_fonts = DEFAULT_THEME_FONTS.copy()
        print("デフォルト設定を使用: Inter → 游ゴシック")

    if not font_map and not theme_fonts:
        print("エラー: フォントマッピングが指定されていません", file=sys.stderr)
        sys.exit(1)

    # 実行
    print(f"入力: {args.input}")
    if not args.dry_run:
        print(f"出力: {output_path}")

    stats = fix_pptx(
        input_path=args.input,
        output_path=output_path,
        font_map=font_map,
        theme_fonts=theme_fonts,
        dry_run=args.dry_run,
    )

    print_stats(stats, font_map)

    if args.dry_run:
        print("\n(ドライラン: ファイルは書き出されていません)")
    elif stats["files_modified"] > 0:
        print(f"\n✅ 修正済みファイルを保存しました: {output_path}")
    else:
        print("\n変更箇所はありませんでした。")


if __name__ == "__main__":
    main()

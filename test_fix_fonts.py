"""fix_fonts.py のテスト"""

import os
import tempfile
import zipfile

from fix_fonts import fix_pptx, replace_fonts_in_xml, update_theme_fonts

# テスト用のスライドXML（Figmaエクスポートを模擬）
SAMPLE_SLIDE_XML = """\
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
       xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:sp>
        <p:txBody>
          <a:p>
            <a:r>
              <a:rPr lang="ja-JP" sz="2400" dirty="0">
                <a:latin typeface="Inter"/>
                <a:ea typeface="Inter"/>
                <a:cs typeface="Inter"/>
              </a:rPr>
              <a:t>テストテキスト</a:t>
            </a:r>
          </a:p>
          <a:p>
            <a:r>
              <a:rPr lang="en-US" sz="1800">
                <a:latin typeface="Inter"/>
                <a:ea typeface="Inter"/>
              </a:rPr>
              <a:t>English text</a:t>
            </a:r>
          </a:p>
        </p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
</p:sld>"""

SAMPLE_THEME_XML = """\
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Theme">
  <a:themeElements>
    <a:fontScheme name="Inter">
      <a:majorFont>
        <a:latin typeface="Inter"/>
        <a:ea typeface="Inter"/>
        <a:cs typeface="Inter"/>
      </a:majorFont>
      <a:minorFont>
        <a:latin typeface="Inter"/>
        <a:ea typeface="Inter"/>
        <a:cs typeface="Inter"/>
      </a:minorFont>
    </a:fontScheme>
  </a:themeElements>
</a:theme>"""


def create_test_pptx(path: str) -> None:
    """テスト用のPPTXファイルを作成する。"""
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("ppt/slides/slide1.xml", SAMPLE_SLIDE_XML)
        zf.writestr("ppt/theme/theme1.xml", SAMPLE_THEME_XML)
        zf.writestr(
            "[Content_Types].xml",
            '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"></Types>',
        )


def test_replace_fonts_in_xml():
    """XML内のフォント置換テスト"""
    font_map = {"Inter": "游ゴシック"}
    result = replace_fonts_in_xml(SAMPLE_SLIDE_XML, font_map)

    assert 'typeface="Inter"' not in result
    assert 'typeface="游ゴシック"' in result
    assert result.count('typeface="游ゴシック"') == 5
    print("✅ test_replace_fonts_in_xml passed")


def test_update_theme_fonts():
    """テーマフォント更新テスト"""
    theme_fonts = {
        "majorFont": {"latin": "Arial", "ea": "游ゴシック", "cs": "Arial"},
        "minorFont": {"latin": "Arial", "ea": "游ゴシック", "cs": "Arial"},
    }
    result = update_theme_fonts(SAMPLE_THEME_XML, theme_fonts)

    # majorFont内のlatinがArialに変わっている
    assert 'typeface="Arial"' in result
    assert 'typeface="游ゴシック"' in result
    print("✅ test_update_theme_fonts passed")


def test_fix_pptx_end_to_end():
    """PPTXファイルのE2Eテスト"""
    with tempfile.TemporaryDirectory() as tmp_dir:
        input_path = os.path.join(tmp_dir, "test.pptx")
        output_path = os.path.join(tmp_dir, "test_fixed.pptx")

        create_test_pptx(input_path)

        font_map = {"Inter": "游ゴシック"}
        theme_fonts = {
            "majorFont": {"latin": "游ゴシック", "ea": "游ゴシック", "cs": "游ゴシック"},
            "minorFont": {"latin": "游ゴシック", "ea": "游ゴシック", "cs": "游ゴシック"},
        }

        stats = fix_pptx(input_path, output_path, font_map, theme_fonts)

        assert stats["files_modified"] > 0
        assert stats["replacements"] > 0
        assert os.path.exists(output_path)

        # 出力ファイルを検証
        with zipfile.ZipFile(output_path, "r") as zf:
            slide_xml = zf.read("ppt/slides/slide1.xml").decode("utf-8")
            theme_xml = zf.read("ppt/theme/theme1.xml").decode("utf-8")

        assert 'typeface="Inter"' not in slide_xml
        assert 'typeface="游ゴシック"' in slide_xml
        assert 'typeface="Inter"' not in theme_xml

        print("✅ test_fix_pptx_end_to_end passed")
        print(f"   変更ファイル数: {stats['files_modified']}, 置換回数: {stats['replacements']}")


def test_dry_run():
    """ドライランテスト（ファイルを書き出さない）"""
    with tempfile.TemporaryDirectory() as tmp_dir:
        input_path = os.path.join(tmp_dir, "test.pptx")
        output_path = os.path.join(tmp_dir, "test_fixed.pptx")

        create_test_pptx(input_path)

        font_map = {"Inter": "Meiryo UI"}
        stats = fix_pptx(input_path, output_path, font_map, dry_run=True)

        assert stats["files_modified"] > 0
        assert not os.path.exists(output_path)
        print("✅ test_dry_run passed")


def test_no_match():
    """置換対象がない場合のテスト"""
    xml = '<a:latin typeface="Arial"/>'
    font_map = {"Inter": "游ゴシック"}
    result = replace_fonts_in_xml(xml, font_map)
    assert result == xml
    print("✅ test_no_match passed")


if __name__ == "__main__":
    test_replace_fonts_in_xml()
    test_update_theme_fonts()
    test_fix_pptx_end_to_end()
    test_dry_run()
    test_no_match()
    print("\n🎉 All tests passed!")

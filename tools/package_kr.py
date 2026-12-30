"""Reproducible Codex bundle. Only explicitly released files may be included."""
from pathlib import Path
from zipfile import ZipFile, ZipInfo, ZIP_DEFLATED

ROOT = Path(__file__).resolve().parents[1]
FILES = '''LICENSE README.md SKILL.md agents/openai.yaml requirements-kr.txt
company_docs.py mck_kr.py example-kr.json test_kr.py
renderer/__init__.py renderer/__main__.py renderer/grade.py renderer/korean.py
renderer/measure.py renderer/pptx_render.py renderer/tokens.py renderer/xlsx_render.py
renderer/geo/us_states.json renderer/geo/world.json templates/themes.json
renderer/examples/freshcart.json renderer/examples/cobalt-ledger-deep.json
skill/references/archetypes.md skill/references/compile.md skill/references/deep-deck.md
skill/references/principles.md skill/references/spec-guide.md skill/references/style.md
docs/spec/storyline.schema.json tools/spec/check.py tools/spec/verify.py'''.split()


def build():
    dest = ROOT / 'dist' / 'hire-your-mck-kr.zip'
    dest.parent.mkdir(exist_ok=True)
    with ZipFile(dest, 'w') as z:
        for path in sorted(FILES):
            src = ROOT / path
            if src.resolve() != src:
                raise ValueError(path)
            z.writestr(ZipInfo('hire-your-mck-kr/' + path), src.read_bytes(), compress_type=ZIP_DEFLATED)
    print(dest)


if __name__ == '__main__':
    build()

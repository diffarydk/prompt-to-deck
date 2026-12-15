import json
import os
import subprocess
import sys
from pathlib import Path

import win32com.client as win32

ROOT = Path(__file__).resolve().parent
ENGINE = ROOT / "animation-engine" / "engine.py"
WORKSPACE = ROOT / "workspace"
OUTPUT = ROOT / "output"
SPEC = WORKSPACE / "animation_spec.json"

BASE_VALID = OUTPUT / "morph_test_base.pptx"
BASE_INVALID = OUTPUT / "morph_test_missing_pair_base.pptx"
RESULT_VALID = OUTPUT / "morph_test_result.pptx"
RESULT_INVALID = OUTPUT / "morph_test_missing_pair_result.pptx"

PP_LAYOUT_BLANK = 12
PP_SLIDE_SIZE_WIDE = 16
MSO_SHAPE_RECTANGLE = 1


def add_morph_shape(slide, name, left, top, width, height, text):
    shape = slide.Shapes.AddShape(
        MSO_SHAPE_RECTANGLE,
        left,
        top,
        width,
        height,
    )
    shape.Name = name
    shape.TextFrame.TextRange.Text = text
    shape.TextFrame.TextRange.Font.Size = 28
    shape.TextFrame.TextRange.Font.Bold = True
    shape.TextFrame.TextRange.ParagraphFormat.Alignment = 2
    shape.TextFrame.VerticalAnchor = 3
    shape.Fill.ForeColor.RGB = 0xD97706
    shape.Line.Visible = 0
    return shape


def create_deck(path, previous_name, target_name):
    app = win32.DispatchEx("PowerPoint.Application")
    presentation = None
    try:
        app.Visible = True
        presentation = app.Presentations.Add()
        presentation.PageSetup.SlideSize = PP_SLIDE_SIZE_WIDE

        slide1 = presentation.Slides.Add(1, PP_LAYOUT_BLANK)
        slide2 = presentation.Slides.Add(2, PP_LAYOUT_BLANK)

        add_morph_shape(
            slide1,
            previous_name,
            90,
            150,
            260,
            130,
            "MORPH TEST",
        )
        add_morph_shape(
            slide2,
            target_name,
            570,
            260,
            360,
            180,
            "MORPH WORKED",
        )

        presentation.SaveAs(str(path))
        print(f"Created test deck: {path}")
    finally:
        if presentation is not None:
            presentation.Close()
        app.Quit()


def write_test_spec():
    return {
        "version": 3,
        "global": {
            "transition": "fade",
            "transition_duration": 0.8,
        },
        "slides": [
            {
                "slide": 1,
                "transition": "none",
                "animations": [],
            },
            {
                "slide": 2,
                "transition": {
                    "effect": "morph",
                    "duration": 1.2,
                },
                "animations": [],
            },
        ],
    }


def run_engine(input_path, output_path):
    command = [
        sys.executable,
        str(ENGINE),
        str(input_path),
        str(output_path),
    ]

    result = subprocess.run(
        command,
        cwd=str(ROOT),
        text=True,
        capture_output=True,
    )

    print("Exit code:", result.returncode)
    print("Output exists:", output_path.is_file())
    print("STDOUT:")
    print(result.stdout or "(empty)")
    print("STDERR:")
    print(result.stderr or "(empty)")

    return result


def main():
    if not ENGINE.is_file():
        raise FileNotFoundError(
            f"Cannot find engine: {ENGINE}\n"
            "Run this script from the project root or place it in the project root."
        )

    WORKSPACE.mkdir(parents=True, exist_ok=True)
    OUTPUT.mkdir(parents=True, exist_ok=True)

    original_spec = SPEC.read_bytes() if SPEC.exists() else None
    positive_ok = False
    negative_rejected = False

    try:
        # Positive case: the same forced-Morph name exists on both slides.
        create_deck(BASE_VALID, "!!MORPH_HERO", "!!MORPH_HERO")
        SPEC.write_text(
            json.dumps(write_test_spec(), indent=2),
            encoding="utf-8",
        )

        print("\n=== POSITIVE TEST: matching Morph pair ===")
        positive = run_engine(BASE_VALID, RESULT_VALID)
        print(positive.stdout)
        if positive.stderr:
            print(positive.stderr, file=sys.stderr)
        positive_ok = positive.returncode == 0 and RESULT_VALID.is_file()

        # Negative case: names differ, so the engine must reject Morph.
        create_deck(BASE_INVALID, "!!MORPH_OLD", "!!MORPH_HERO")
        negative = run_engine(BASE_INVALID, RESULT_INVALID)
        print("\n=== NEGATIVE TEST: missing Morph pair ===")
        print(negative.stdout)
        if negative.stderr:
            print(negative.stderr, file=sys.stderr)

        negative_rejected = negative.returncode != 0 and "Morph validation failed" in (
            negative.stdout + negative.stderr
        )

    finally:
        # Restore the user's real animation specification exactly.
        if original_spec is None:
            SPEC.unlink(missing_ok=True)
        else:
            SPEC.write_bytes(original_spec)

    print("\n" + "=" * 58)
    print("MORPH ENGINE TEST SUMMARY")
    print("=" * 58)
    print("Valid Morph pair accepted:", "PASS" if positive_ok else "FAIL")
    print(
        "Missing Morph pair rejected:",
        "PASS" if negative_rejected else "FAIL",
    )
    print("Original animation_spec.json restored:", "YES")
    if positive_ok:
        print("Valid output:", RESULT_VALID)
    if not positive_ok or not negative_rejected:
        raise SystemExit(1)


if __name__ == "__main__":
    main()


import os
import win32com.client as win32


BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUTPUT = os.path.join(BASE_DIR, "output", "animation_input.pptx")


# PowerPoint constants
PP_LAYOUT_BLANK = 12
PP_SLIDE_SIZE_WIDE = 16

MSO_TEXT_ORIENTATION_HORIZONTAL = 1

MSO_ANIM_EFFECT_FADE = 10
MSO_ANIM_TRIGGER_ON_CLICK = 1
MSO_ANIM_TRIGGER_AFTER_PREVIOUS = 3

PP_EFFECT_FADE = 1793


def add_text(
    slide,
    name,
    text,
    left,
    top,
    width,
    height,
    font_size,
    bold=False,
):
    """Create a textbox with a stable object name."""

    shape = slide.Shapes.AddTextbox(
        MSO_TEXT_ORIENTATION_HORIZONTAL,
        left,
        top,
        width,
        height,
    )

    # Assign a unique identifier for the animation engine.
    shape.Name = name

    text_range = shape.TextFrame.TextRange
    text_range.Text = text
    text_range.Font.Name = "Aptos Display"
    text_range.Font.Size = font_size
    text_range.Font.Bold = bold

    return shape


def add_fade_animation(
    slide,
    shape,
    trigger,
    duration=0.7,
    delay=0,
):
    """Apply a Fade entrance animation."""

    effect = slide.TimeLine.MainSequence.AddEffect(
        shape,
        MSO_ANIM_EFFECT_FADE,
        0,
        trigger,
    )

    effect.Timing.Duration = duration
    effect.Timing.TriggerDelayTime = delay

    return effect


def add_slide_one(presentation):
    """Create the opening slide."""

    slide = presentation.Slides.Add(
        1,
        PP_LAYOUT_BLANK,
    )

    title = add_text(
        slide,
        "TITLE",
        "THE FUTURE OF TECHNOLOGY",
        70,
        170,
        850,
        90,
        34,
        True,
    )

    subtitle = add_text(
        slide,
        "SUBTITLE",
        "A cinematic PowerPoint animation prototype",
        75,
        270,
        800,
        50,
        19,
    )

    add_fade_animation(
        slide,
        title,
        MSO_ANIM_TRIGGER_ON_CLICK,
        duration=0.8,
    )

    add_fade_animation(
        slide,
        subtitle,
        MSO_ANIM_TRIGGER_AFTER_PREVIOUS,
        duration=0.7,
        delay=0.3,
    )

    return slide


def add_slide_two(presentation):
    """Create the second slide."""

    slide = presentation.Slides.Add(
        2,
        PP_LAYOUT_BLANK,
    )

    title = add_text(
        slide,
        "TITLE",
        "A NEW CHAPTER",
        70,
        170,
        850,
        90,
        34,
        True,
    )

    subtitle = add_text(
        slide,
        "SUBTITLE",
        "The next generation starts here.",
        75,
        270,
        800,
        50,
        19,
    )

    add_fade_animation(
        slide,
        title,
        MSO_ANIM_TRIGGER_ON_CLICK,
        duration=0.8,
    )

    add_fade_animation(
        slide,
        subtitle,
        MSO_ANIM_TRIGGER_AFTER_PREVIOUS,
        duration=0.7,
        delay=0.3,
    )

    return slide


def apply_slide_transitions(presentation):
    """Apply Fade transitions to all slides."""

    for slide in presentation.Slides:
        transition = slide.SlideShowTransition

        transition.EntryEffect = PP_EFFECT_FADE
        transition.Speed = 2
        transition.AdvanceOnClick = True


def main():
    os.makedirs(
        os.path.dirname(OUTPUT),
        exist_ok=True,
    )

    app = None
    presentation = None

    try:
        print("Starting PowerPoint...")

        app = win32.DispatchEx(
            "PowerPoint.Application"
        )

        app.Visible = True

        presentation = app.Presentations.Add()

        # Set widescreen 16:9.
        presentation.PageSetup.SlideSize = (
            PP_SLIDE_SIZE_WIDE
        )

        # Build slides.
        add_slide_one(presentation)
        add_slide_two(presentation)

        # Apply transitions.
        apply_slide_transitions(presentation)

        # Save presentation.
        presentation.SaveAs(OUTPUT)

        print("\nSUCCESS: Prototype created")
        print("File:", OUTPUT)
        print("Slides:", presentation.Slides.Count)

        print("\nObjects:")
        for slide in presentation.Slides:
            for shape in slide.Shapes:
                print(
                    f"Slide {slide.SlideIndex}: "
                    f"{shape.Name}"
                )

    except Exception as error:
        print("\nERROR:", error)
        raise

    finally:
        if presentation is not None:
            presentation.Close()

        if app is not None:
            app.Quit()


if __name__ == "__main__":
    main()


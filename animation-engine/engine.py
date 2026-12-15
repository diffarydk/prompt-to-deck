import json
import os
import sys

import win32com.client as win32

# ============================================================
# CONFIGURATION
# ============================================================

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SPEC_PATH = os.path.join(BASE_DIR, "workspace", "animation_spec.json")

# PowerPoint animation effects: MsoAnimEffect
EFFECTS = {
    "fade": 10,
    "fly": 2,
    "wipe": 22,
    "zoom": 23,
    "custom": 0,
}

# Animation triggers: MsoAnimTriggerType
TRIGGERS = {
    "on_click": 1,
    "with_previous": 2,
    "after_previous": 3,
}

# PowerPoint animation directions: MsoAnimDirection
DIRECTIONS = {
    "up": 1,
    "right": 2,
    "down": 3,
    "left": 4,
    "up_left": 6,
    "up_right": 7,
    "down_right": 8,
    "down_left": 9,
    "top": 10,
    "bottom": 11,
    "top_left": 12,
    "top_right": 13,
    "bottom_right": 14,
    "bottom_left": 15,
    "horizontal": 16,
    "vertical": 17,
    "across": 18,
    "in": 19,
    "out": 20,
    "in_center": 30,
    "out_bottom": 34,
}

# PowerPoint slide transitions: PpEntryEffect
TRANSITIONS = {
    "none": 0,
    "fade": 1793,
    "morph": 3954,
}

MSO_ANIM_TYPE_MOTION = 1
MSO_SHAPE_TYPE_GROUP = 6
MORPH_PREFIX = "!!MORPH_"


# ============================================================
# SPECIFICATION
# ============================================================


def load_spec():
    if not os.path.isfile(SPEC_PATH):
        raise FileNotFoundError(f"Animation specification not found: {SPEC_PATH}")

    with open(SPEC_PATH, "r", encoding="utf-8") as file:
        spec = json.load(file)

    if not isinstance(spec, dict):
        raise ValueError("Animation specification must be a JSON object.")

    global_config = spec.get("global", {})
    slides_config = spec.get("slides", [])

    if not isinstance(global_config, dict):
        raise ValueError("'global' must be an object.")

    if not isinstance(slides_config, list):
        raise ValueError("'slides' must be an array.")

    seen_slide_numbers = set()
    for index, slide_config in enumerate(slides_config, start=1):
        if not isinstance(slide_config, dict):
            raise ValueError(f"Slide entry #{index} must be an object.")

        slide_number = slide_config.get("slide")
        if not isinstance(slide_number, int) or isinstance(slide_number, bool):
            raise ValueError(
                f"Slide entry #{index} requires an integer 'slide' number."
            )

        if slide_number in seen_slide_numbers:
            raise ValueError(f"Duplicate slide configuration for slide {slide_number}.")
        seen_slide_numbers.add(slide_number)

        animations = slide_config.get("animations", [])
        if not isinstance(animations, list):
            raise ValueError(f"Animations on slide {slide_number} must be an array.")

    return spec


def validate_positive_number(value, label):
    if not isinstance(value, (int, float)) or isinstance(value, bool) or value <= 0:
        raise ValueError(f"{label} must be a number greater than zero.")


def validate_timing(animation):
    duration = animation.get("duration", 0.7)
    delay = animation.get("delay", 0)

    validate_positive_number(duration, "Animation duration")

    if not isinstance(delay, (int, float)) or isinstance(delay, bool) or delay < 0:
        raise ValueError("Animation delay must be a non-negative number.")


# ============================================================
# SHAPE MANAGEMENT
# ============================================================


def iter_slide_shapes(slide):
    """Yield top-level shapes and shapes nested inside groups."""
    for index in range(1, slide.Shapes.Count + 1):
        shape = slide.Shapes(index)
        yield shape

        try:
            is_group = shape.Type == MSO_SHAPE_TYPE_GROUP
        except Exception:
            is_group = False

        if is_group:
            yield from iter_group_items(shape)


def iter_group_items(group_shape):
    """Yield group children recursively."""
    group_items = group_shape.GroupItems

    for index in range(1, group_items.Count + 1):
        shape = group_items(index)
        yield shape

        try:
            is_group = shape.Type == MSO_SHAPE_TYPE_GROUP
        except Exception:
            is_group = False

        if is_group:
            yield from iter_group_items(shape)


def find_shape(slide, target):
    matches = [shape for shape in iter_slide_shapes(slide) if shape.Name == target]

    if not matches:
        raise ValueError(f"Shape '{target}' not found on slide {slide.SlideIndex}.")

    if len(matches) > 1:
        raise ValueError(
            f"Multiple shapes named '{target}' found " f"on slide {slide.SlideIndex}."
        )

    return matches[0]


def collect_morph_shapes(slide):
    """
    Return {shape_name: shape} for names beginning with !!MORPH_.
    Duplicate names are rejected because Morph requires a 1:1 mapping.
    """
    morph_shapes = {}

    for shape in iter_slide_shapes(slide):
        name = str(shape.Name)

        if not name.startswith(MORPH_PREFIX):
            continue

        if name in morph_shapes:
            raise ValueError(
                f"Duplicate Morph object name '{name}' on slide "
                f"{slide.SlideIndex}. Each !!MORPH_ name must be unique "
                "within a slide."
            )

        morph_shapes[name] = shape

    return morph_shapes


def validate_morph_pair(previous_slide, target_slide):
    """
    Validate the explicitly named Morph objects between adjacent slides.

    Every !!MORPH_ object on either slide must have exactly one counterpart
    with the same name on the other slide. Matching object types are also
    required because PowerPoint's forced name matching is type-sensitive.
    """
    previous_shapes = collect_morph_shapes(previous_slide)
    target_shapes = collect_morph_shapes(target_slide)

    previous_names = set(previous_shapes)
    target_names = set(target_shapes)

    missing_on_previous = sorted(target_names - previous_names)
    missing_on_target = sorted(previous_names - target_names)

    errors = []

    for name in missing_on_previous:
        errors.append(
            f"{name!r} exists on slide {target_slide.SlideIndex} "
            f"but is missing from previous slide {previous_slide.SlideIndex}."
        )

    for name in missing_on_target:
        errors.append(
            f"{name!r} exists on previous slide {previous_slide.SlideIndex} "
            f"but is missing from target slide {target_slide.SlideIndex}."
        )

    for name in sorted(previous_names & target_names):
        previous_type = previous_shapes[name].Type
        target_type = target_shapes[name].Type

        if previous_type != target_type:
            errors.append(
                f"{name!r} has incompatible PowerPoint shape types: "
                f"slide {previous_slide.SlideIndex} type={previous_type}, "
                f"slide {target_slide.SlideIndex} type={target_type}."
            )

    if errors:
        details = "\n  - ".join(errors)
        raise ValueError(
            f"Morph validation failed for transition "
            f"{previous_slide.SlideIndex} -> {target_slide.SlideIndex}:\n"
            f"  - {details}"
        )

    if not previous_names:
        raise ValueError(
            f"Slide {target_slide.SlideIndex} is configured for Morph, "
            f"but no '{MORPH_PREFIX}' objects were found on either slide. "
            "Add matching !!MORPH_ names to the adjacent slides."
        )

    print(
        f"Morph validation: slides {previous_slide.SlideIndex} -> "
        f"{target_slide.SlideIndex}: OK "
        f"({len(previous_names)} matched object(s))."
    )


# ============================================================
# ANIMATION TIMING
# ============================================================


def apply_timing(effect, animation):
    validate_timing(animation)
    effect.Timing.Duration = animation.get("duration", 0.7)
    effect.Timing.TriggerDelayTime = animation.get("delay", 0)


# ============================================================
# STANDARD ENTRANCE ANIMATIONS
# ============================================================


def apply_standard_animation(slide, shape, animation):
    effect_name = animation["effect"].lower()

    if effect_name not in EFFECTS:
        raise ValueError(f"Unsupported animation effect: {effect_name}")

    if effect_name == "custom":
        raise ValueError("'custom' is reserved for motion_path animations.")

    trigger_name = animation.get("trigger", "on_click")
    if trigger_name not in TRIGGERS:
        raise ValueError(f"Unsupported trigger: {trigger_name}")

    effect = slide.TimeLine.MainSequence.AddEffect(
        shape,
        EFFECTS[effect_name],
        0,
        TRIGGERS[trigger_name],
    )

    direction_name = animation.get("direction")
    if direction_name is not None:
        if direction_name not in DIRECTIONS:
            raise ValueError(f"Unsupported direction: {direction_name}")

        if effect_name not in ("fly", "wipe", "zoom"):
            raise ValueError(f"Direction is not supported for {effect_name}.")

        effect.EffectParameters.Direction = DIRECTIONS[direction_name]

    apply_timing(effect, animation)
    return effect


# ============================================================
# MOTION PATH
# ============================================================


def require_numeric_fields(data, fields, label):
    for key in fields:
        if key not in data:
            raise ValueError(f"{label} is missing '{key}'.")

        value = data[key]
        if not isinstance(value, (int, float)) or isinstance(value, bool):
            raise ValueError(f"{label} value '{key}' must be numeric.")


def apply_motion_path(slide, shape, animation):
    trigger_name = animation.get("trigger", "on_click")
    if trigger_name not in TRIGGERS:
        raise ValueError(f"Unsupported trigger: {trigger_name}")

    motion = animation.get("path")
    if not isinstance(motion, dict):
        raise ValueError("motion_path requires a 'path' object.")

    path_type = motion.get("type", "line")

    effect = slide.TimeLine.MainSequence.AddEffect(
        shape,
        EFFECTS["custom"],
        0,
        TRIGGERS[trigger_name],
    )

    behavior = effect.Behaviors.Add(MSO_ANIM_TYPE_MOTION)
    motion_effect = behavior.MotionEffect

    if path_type == "line":
        required = ("from_x", "from_y", "to_x", "to_y")
        require_numeric_fields(motion, required, "Motion path")

        for key in required:
            if not 0 <= motion[key] <= 1:
                raise ValueError(f"Motion coordinate '{key}' must be between 0 and 1.")

        motion_effect.FromX = motion["from_x"]
        motion_effect.FromY = motion["from_y"]
        motion_effect.ToX = motion["to_x"]
        motion_effect.ToY = motion["to_y"]

    elif path_type == "relative":
        required = ("by_x", "by_y")
        require_numeric_fields(motion, required, "Relative motion path")

        motion_effect.ByX = motion["by_x"]
        motion_effect.ByY = motion["by_y"]

    elif path_type == "custom":
        path_string = motion.get("path_string")
        if not isinstance(path_string, str) or not path_string.strip():
            raise ValueError("Custom motion path requires a non-empty path_string.")
        motion_effect.Path = path_string

    else:
        raise ValueError(f"Unsupported motion path type: {path_type}")

    apply_timing(effect, animation)
    return effect


# ============================================================
# SLIDE ANIMATIONS
# ============================================================


def apply_animations(presentation, spec):
    processed = 0

    for slide_config in spec.get("slides", []):
        slide_index = slide_config["slide"]

        if not 1 <= slide_index <= presentation.Slides.Count:
            raise ValueError(f"Invalid slide number: {slide_index}")

        animations = slide_config.get("animations", [])
        slide = presentation.Slides(slide_index)

        if slide.TimeLine.MainSequence.Count > 0:
            raise RuntimeError(
                f"Slide {slide_index} already contains animations. "
                "Create an unanimated base PPTX first."
            )

        for animation in animations:
            if not isinstance(animation, dict):
                raise ValueError(
                    f"Every animation on slide {slide_index} must be an object."
                )

            target = animation.get("target")
            effect_name = animation.get("effect")

            if not isinstance(target, str) or not target.strip():
                raise ValueError("Every animation requires a target name.")

            if not isinstance(effect_name, str):
                raise ValueError(f"Animation target '{target}' requires an effect.")

            shape = find_shape(slide, target)

            if effect_name.lower() == "motion_path":
                effect = apply_motion_path(slide, shape, animation)
            else:
                effect = apply_standard_animation(slide, shape, animation)

            processed += 1
            print(
                f"Slide {slide_index}: {target} -> {effect_name} "
                f"(duration={effect.Timing.Duration}s)"
            )

    return processed


# ============================================================
# SLIDE TRANSITIONS
# ============================================================


def resolve_slide_transition(slide_config, global_config):
    """
    Resolve transition settings for one slide.

    Supported per-slide forms:
      "transition": "morph"
      "transition": {"effect": "morph", "duration": 1.0}

    Legacy global.transition / global.transition_duration remain supported.
    A per-slide transition always overrides the global default.
    """
    default_effect = global_config.get("transition", "fade")
    default_duration = global_config.get("transition_duration", 0.8)

    slide_transition = slide_config.get("transition")

    if slide_transition is None:
        effect_name = default_effect
        duration = slide_config.get(
            "transition_duration",
            default_duration,
        )
    elif isinstance(slide_transition, str):
        effect_name = slide_transition
        duration = slide_config.get(
            "transition_duration",
            default_duration,
        )
    elif isinstance(slide_transition, dict):
        effect_name = slide_transition.get("effect", default_effect)
        duration = slide_transition.get(
            "duration",
            slide_config.get("transition_duration", default_duration),
        )
    else:
        raise ValueError(
            f"Invalid transition configuration on slide "
            f"{slide_config.get('slide')}. Use a string or an object."
        )

    if not isinstance(effect_name, str):
        raise ValueError(
            f"Transition effect on slide {slide_config.get('slide')} "
            "must be a string."
        )

    effect_name = effect_name.lower()
    if effect_name not in TRANSITIONS:
        raise ValueError(
            f"Unsupported slide transition on slide "
            f"{slide_config.get('slide')}: {effect_name}"
        )

    validate_positive_number(
        duration,
        f"Transition duration on slide {slide_config.get('slide')}",
    )

    return effect_name, duration


def apply_transitions(presentation, spec):
    global_config = spec.get("global", {})
    slide_configs = {item["slide"]: item for item in spec.get("slides", [])}

    # Apply a transition to every slide. Unspecified slides inherit the
    # legacy global default (or Fade if no global default is provided).
    for slide_index in range(1, presentation.Slides.Count + 1):
        slide = presentation.Slides(slide_index)
        slide_config = slide_configs.get(slide_index, {})

        transition_name, duration = resolve_slide_transition(
            slide_config,
            global_config,
        )

        if transition_name == "morph":
            if slide_index == 1:
                raise ValueError(
                    "Morph cannot be configured on slide 1 because there "
                    "is no preceding slide to morph from."
                )

            previous_slide = presentation.Slides(slide_index - 1)
            validate_morph_pair(previous_slide, slide)

        transition = slide.SlideShowTransition
        transition.EntryEffect = TRANSITIONS[transition_name]
        transition.AdvanceOnClick = True

        if transition_name == "morph":
            transition.Duration = duration
        elif transition_name == "fade":
            transition.Speed = 2

        print(
            f"Slide {slide_index}: transition={transition_name}, "
            f"duration={duration}s"
        )


# ============================================================
# POWERPOINT ENGINE
# ============================================================


def main():
    if len(sys.argv) != 3:
        print(
            "Usage:\n"
            "py -3.13 animation-engine/engine.py "
            "<input.pptx> <output.pptx>"
        )
        sys.exit(1)

    input_path = os.path.abspath(sys.argv[1])
    output_path = os.path.abspath(sys.argv[2])

    if not os.path.isfile(input_path):
        raise FileNotFoundError(input_path)

    if os.path.normcase(input_path) == os.path.normcase(output_path):
        raise ValueError("Input and output paths must be different.")

    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    spec = load_spec()

    app = None
    presentation = None

    try:
        print("Starting PowerPoint COM...")
        app = win32.DispatchEx("PowerPoint.Application")
        app.Visible = True

        presentation = app.Presentations.Open(
            input_path,
            False,
            False,
            True,
        )

        print("PowerPoint presentation opened.")
        print("Slides:", presentation.Slides.Count)

        animation_count = apply_animations(presentation, spec)
        apply_transitions(presentation, spec)

        presentation.SaveAs(output_path)

        if not os.path.isfile(output_path):
            raise RuntimeError("PowerPoint did not create the output file.")

        if os.path.getsize(output_path) == 0:
            raise RuntimeError("Output PPTX is empty.")

        print("\n" + "=" * 50)
        print("ANIMATION ENGINE: SUCCESS")
        print("=" * 50)
        print("Input:", input_path)
        print("Output:", output_path)
        print("Slides:", presentation.Slides.Count)
        print("Animations:", animation_count)

    except Exception as error:
        print("\nANIMATION ENGINE: FAILED")
        print("Reason:", error)
        raise

    finally:
        if presentation is not None:
            presentation.Close()

        if app is not None:
            app.Quit()


if __name__ == "__main__":
    main()

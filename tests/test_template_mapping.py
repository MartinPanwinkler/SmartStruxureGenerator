from config import load_json_config
from template_analyzer import load_templates, select_template


def test_ui8_aov4_uses_its_asymmetric_template() -> None:
    config = load_json_config()
    templates = load_templates(config)

    selected = select_template(
        "UI-8.AO-V-4",
        templates,
        config["template_mapping"],
        config["default_template"],
    )

    assert selected.name == "io_ui8_aov4"
    assert selected.max_channels == 12
    assert selected.height == 9
    assert selected.data_slots[8]["description"] == "J311"
    assert selected.data_slots[11]["description"] == "J317"

import os


def normalize_path(path):
    return os.path.normcase(os.path.abspath(os.fspath(path)))


def is_same_or_descendant(path, parent):
    path_key = normalize_path(path)
    parent_key = normalize_path(parent)
    try:
        return os.path.commonpath((path_key, parent_key)) == parent_key
    except ValueError:
        return False


def is_selected(path, rules):
    matching_rules = [
        (len(rule_key), selected)
        for rule_key, (rule_path, selected) in rules.items()
        if is_same_or_descendant(path, rule_path)
    ]
    return max(matching_rules)[1] if matching_rules else False


def item_state(path, rules):
    selected = is_selected(path, rules)
    for rule_path, rule_value in rules.values():
        if (
            normalize_path(rule_path) != normalize_path(path)
            and is_same_or_descendant(rule_path, path)
            and rule_value != selected
        ):
            return "partial"
    return "checked" if selected else "unchecked"


def selected_roots(rules):
    selected_paths = sorted(
        (rule_path for rule_path, selected in rules.values() if selected),
        key=lambda path: len(normalize_path(path)),
    )
    roots = []
    for path in selected_paths:
        if not any(is_same_or_descendant(path, root) for root in roots):
            roots.append(path)
    return roots

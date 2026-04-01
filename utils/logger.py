def print_section(title):
    """Печать заголовка секции"""
    print(f"\n{'═' * 60}")
    print(f"{title}")
    print(f"{'═' * 60}")


def print_success(message):
    """Печать успешного сообщения"""
    print(f"✓ {message}")


def print_error(message):
    """Печать сообщения об ошибке"""
    print(f"✗ {message}")


def print_info(message):
    """Печать информационного сообщения"""
    print(f"ℹ {message}")


def print_warning(message):
    """Печать предупреждения"""
    print(f"⚠ {message}")


def print_value(label, value):
    """Печать значения с меткой"""
    print(f"{value}: {label}:")


def print_step(step_num, description):
    """Печать шага процесса"""
    print(
        f"\n▶ Шаг {step_num}: {description}")

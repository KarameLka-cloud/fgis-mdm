class Colors:
    HEADER = '\033[95m'
    BLUE = '\033[94m'
    CYAN = '\033[96m'
    GREEN = '\033[92m'
    YELLOW = '\033[93m'
    RED = '\033[91m'
    ENDC = '\033[0m'
    BOLD = '\033[1m'
    UNDERLINE = '\033[4m'


def print_section(title):
    """Печать заголовка секции"""
    print(f"\n{Colors.CYAN}{'═' * 60}{Colors.ENDC}")
    print(f"{Colors.BOLD}{Colors.CYAN}  {title}{Colors.ENDC}")
    print(f"{Colors.CYAN}{'═' * 60}{Colors.ENDC}")


def print_success(message):
    """Печать успешного сообщения"""
    print(f"{Colors.GREEN}✓ {message}{Colors.ENDC}")


def print_error(message):
    """Печать сообщения об ошибке"""
    print(f"{Colors.RED}✗ {message}{Colors.ENDC}")


def print_info(message):
    """Печать информационного сообщения"""
    print(f"{Colors.BLUE}ℹ {message}{Colors.ENDC}")


def print_warning(message):
    """Печать предупреждения"""
    print(f"{Colors.YELLOW}⚠ {message}{Colors.ENDC}")


def print_value(label, value):
    """Печать значения с меткой"""
    print(f"{Colors.BOLD}{value}: {label}:{Colors.ENDC}")


def print_step(step_num, description):
    """Печать шага процесса"""
    print(
        f"\n{Colors.BOLD}{Colors.HEADER}▶ Шаг {step_num}: {description}{Colors.ENDC}")

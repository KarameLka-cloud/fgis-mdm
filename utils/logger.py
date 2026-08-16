import sys
from typing import Callable

Listener = Callable[[str, str], None]

_listeners: list[Listener] = []


def subscribe(listener: Listener) -> None:
    if listener not in _listeners:
        _listeners.append(listener)


def unsubscribe(listener: Listener) -> None:
    if listener in _listeners:
        _listeners.remove(listener)


def _safe_print(message: str) -> None:
    try:
        print(message, flush=True)
    except UnicodeEncodeError:
        encoding = getattr(sys.stdout, 'encoding', None) or 'utf-8'
        buffer = getattr(sys.stdout, 'buffer', None)
        if buffer is not None:
            buffer.write((message + '\n').encode(encoding, errors='replace'))
            buffer.flush()


def _emit(level: str, message: str) -> None:
    for listener in list(_listeners):
        try:
            listener(level, message)
        except Exception:
            pass
    _safe_print(message)


def print_section(title):
    """Печать заголовка секции"""
    line = '═' * 60
    _emit('section', '')
    _emit('section', line)
    _emit('section', title)
    _emit('section', line)


def print_success(message):
    """Печать успешного сообщения"""
    _emit('success', f'✓ {message}')


def print_error(message):
    """Печать сообщения об ошибке"""
    _emit('error', f'✗ {message}')


def print_info(message):
    """Печать информационного сообщения"""
    _emit('info', f'ℹ {message}')


def print_warning(message):
    """Печать предупреждения"""
    _emit('warning', f'⚠ {message}')


def print_value(label, value):
    """Печать значения с меткой"""
    _emit('info', f'{value}: {label}:')


def print_step(step_num, description):
    """Печать шага процесса"""
    _emit('info', f'▶ Шаг {step_num}: {description}')

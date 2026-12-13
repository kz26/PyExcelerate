import six
from typing import Any


def nonboolean_or(left: Any, right: Any, default: Any = False) -> Any:
    if default == False:
        return left | right
    if left == default:
        return right
    if right == default or left == right:
        return left
    return (
        left | right
    )  # this scenario doesn't actually make sense, but it might be implemented


def nonboolean_and(left: Any, right: Any, default: Any = False) -> Any:
    if default == False:
        return left & right
    if left == right:
        return left
    return default


def nonboolean_xor(left: Any, right: Any, default: Any = False) -> Any:
    if default == False:
        return left ^ right
    if left == default:
        return right
    if right == default:
        return left
    return default


def lazy_get(self: Any, attribute: str, default: Any) -> Any:
    value = getattr(self, attribute)
    if not value:
        setattr(self, attribute, default)
        return default
    else:
        return value


def lazy_set(self: Any, attribute: str, default: Any, value: Any) -> None:
    if value == default:
        setattr(self, attribute, default)
    else:
        setattr(self, attribute, value)


if six.PY2:

    def to_unicode(s: Any) -> Any:
        if type(s) == unicode:
            return s
        else:
            return unicode(s, "utf-8")


else:

    def to_unicode(s: Any) -> Any:
        return s


YOLO: bool = False  # are we aligning?

def normalize_point(point, precision: float = 0.001):
    return tuple(round(float(value) / precision) * precision for value in point[:2])


def unique_sorted(values, precision: float = 0.001):
    unique = []
    for value in sorted(float(item) for item in values):
        if not unique or abs(unique[-1] - value) > precision:
            unique.append(value)
    return unique


def point_in_rect(point, x1: float, y1: float, x2: float, y2: float) -> bool:
    x, y = point[:2]
    left = min(x1, x2)
    right = max(x1, x2)
    bottom = min(y1, y2)
    top = max(y1, y2)
    return left <= x <= right and bottom <= y <= top
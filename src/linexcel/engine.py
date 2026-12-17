"""What the native engine needs around it: a guard, and one function corrected."""

from __future__ import annotations

import re
import threading
from typing import TYPE_CHECKING, Any

import formualizer as fz

from linexcel.refs import a1

#: Deepest formula parse tree the engine is trusted with. The evaluator
#: walks the tree recursively, and past roughly 1,000 nested operations that
#: walk overflows the stack and *aborts the process*, a hard exit no
#: try/except sees (upstream: https://github.com/PSU3D0/formualizer/issues/411).
#: A formula deeper than this is never given to it. Newer parser releases can
#: impose a lower AST-height limit; those parser errors are also detected,
#: without imposing that lower cap on versions that accept deeper trees.
MAX_AST_DEPTH = 900
#: A formula this short cannot exceed Formualizer 0.11's smallest parser
#: budget (72 nested frames); its node, token, byte and AST-height budgets are
#: larger. Longer formulas are checked natively and refused only when a
#: parser complexity error confirms rejection.
FORMUALIZER_PARSER_SAFE_LENGTH = 64
_NATIVE_FORMULA_LIMIT_RE = re.compile(
    r"(?:AST height limit exceeded|Formula nesting too deep|"
    r"(?:Formula )?(?:AST )?node limit exceeded|Formula token limit exceeded|"
    r"Formula source byte limit exceeded) \(max (\d+)\)"
)


def _lexical_depth_bound(formula: str) -> int:
    """Conservative nesting bound without invoking a native formula parser.

    Operators in an argument can form a chain; sibling function arguments
    cannot. Frames retain the longest argument and deepest child. Strings,
    quoted sheet names and structured references are atomic. Whitespace is
    counted conservatively because it can denote reference intersection.
    This is an admission guard, not a measurement of actual AST depth.
    """
    # Each frame: operators, deepest child, completed argument, separator flag.
    frames = [[0, 1, 0, False]]
    index = 1 if formula.startswith("=") else 0
    while index < len(formula):
        char = formula[index]
        if char in {'"', "'"}:
            quote = char
            index += 1
            while index < len(formula):
                if formula[index] == quote:
                    index += 1
                    if index < len(formula) and formula[index] == quote:
                        index += 1
                        continue
                    break
                index += 1
            continue
        if char == "[":
            nesting = 1
            index += 1
            while index < len(formula) and nesting:
                nesting += (formula[index] == "[") - (formula[index] == "]")
                if nesting > MAX_AST_DEPTH:
                    return MAX_AST_DEPTH + 1
                index += 1
            continue
        frame = frames[-1]
        if char in "({":
            previous = index - 1
            while previous >= 0 and formula[previous].isspace():
                previous -= 1
            is_function = previous >= 0 and (
                formula[previous].isalnum() or formula[previous] in "_."
            )
            frames.append([0, 1, 0, char == "{" or is_function])
        elif char in ")}" and len(frames) > 1:
            depth = max(frame[2], frame[0] + frame[1]) + 2
            frames.pop()
            frames[-1][1] = max(frames[-1][1], depth)
        elif char in ",;" and frame[3]:
            frame[2] = max(frame[2], frame[0] + frame[1])
            frame[0], frame[1] = 0, 1
        elif char in "+-*/^&=<>%:,;" or char.isspace():
            frame[0] += 1
            if char.isspace():
                while index + 1 < len(formula) and formula[index + 1].isspace():
                    index += 1
        # Bound unfinished nesting as well; very deep parentheses must never
        # reach even parse(), regardless of how to_dict() represents them.
        if (
            len(frames) * 2 > MAX_AST_DEPTH
            or max(frames[-1][2], frames[-1][0] + frames[-1][1]) > MAX_AST_DEPTH
        ):
            return MAX_AST_DEPTH + 1
        index += 1
    return max(frames[0][2], frames[0][0] + frames[0][1])


def ast_depth(formula: str) -> int | None:
    """AST depth, or ``None`` when parsing is unsafe or unsuccessful.

    The walk is iterative: a recursive one would hit Python's own recursion
    limit on exactly the formulas this exists to measure. ``fz.parse`` itself
    and its ``to_dict`` conversion can themselves abort on long chains.
    A lexical guard runs before either native operation.
    """
    return _ast_depth_and_parser_limit(formula)[0]


def _ast_depth_and_parser_limit(
    formula: str, lexical_depth: int | None = None
) -> tuple[int | None, bool]:
    """Return AST depth and whether a native parser budget rejected it."""
    if lexical_depth is None:
        lexical_depth = _lexical_depth_bound(formula)
    if lexical_depth > MAX_AST_DEPTH:
        return None, False
    try:
        root = fz.parse(formula if formula.startswith("=") else "=" + formula).to_dict()
    except Exception as exc:
        return None, bool(_NATIVE_FORMULA_LIMIT_RE.search(str(exc)))
    depth = 0
    stack: list[tuple[object, int]] = [(root, 1)]
    while stack:
        node, level = stack.pop()
        depth = max(depth, level)
        if isinstance(node, dict):
            children = node.values()
        elif isinstance(node, list):
            children = node
        else:
            continue
        stack.extend((v, level + 1) for v in children if isinstance(v, (dict, list)))
    return depth, False


def is_too_deep(formula: str, max_depth: int = MAX_AST_DEPTH) -> bool:
    """Whether parsing or evaluating ``formula`` exceeds a native depth limit.

    Lexically shallow formulas avoid native parsing. Deeper formulas are parsed
    once; a parser-reported AST-height limit is distinct from an unrelated
    syntax/unsupported-formula error. The latter remains the importer's
    responsibility as before.
    """
    lexical_depth = _lexical_depth_bound(formula)
    if lexical_depth > MAX_AST_DEPTH:
        return True
    if len(formula) <= FORMUALIZER_PARSER_SAFE_LENGTH and lexical_depth <= max_depth:
        return False
    depth, parser_limit = _ast_depth_and_parser_limit(formula, lexical_depth)
    if depth is not None:
        return depth > max_depth
    return parser_limit


def _register_legacy_normal_functions(workbook, date_system: str) -> None:
    """Enforce Excel's one-argument arity on legacy ``NORMSDIST``.

    Formualizer 0.17.0 exposes both ``NORMDIST`` and ``NORMSDIST`` natively.
    ``NORMDIST`` matches Excel's 4-argument contract natively, whereas
    ``NORMSDIST`` still accepts surplus arguments (e.g. ``NORMSDIST(1,2)``).
    Override only ``NORMSDIST`` using a separate helper workbook that delegates
    valid inputs to native ``NORM.S.DIST``.
    """
    native = None
    lock = threading.Lock()

    def evaluate(arguments: tuple) -> Any:
        nonlocal native
        with lock:
            if native is None:
                config = fz.EvaluationConfig()
                config.enable_parallel = False
                config.date_system = date_system
                native = fz.Workbook(config=fz.WorkbookConfig(eval_config=config))
                for name in ("Result", "Arg1"):
                    native.add_sheet(name)
            references = []
            for index, argument in enumerate(arguments, 1):
                sheet = f"Arg{index}"
                if isinstance(argument, list):
                    rows = argument or [[None]]
                    height, width = len(rows), len(rows[0])
                    native.sheet(sheet).set_values(1, 1, rows)
                    references.append(f"{sheet}!A1:{a1(height, width)}")
                else:
                    native.set_value(sheet, 1, 1, argument)
                    references.append(f"{sheet}!A1")
            references.append("TRUE")
            native.set_formula("Result", 1, 1, f"=NORM.S.DIST({','.join(references)})")
            return native.evaluate_cell("Result", 1, 1)

    workbook.register_function(
        "NORMSDIST",
        lambda *args: evaluate(args),
        min_args=1,
        max_args=1,
        thread_safe=False,
        allow_override_builtin=True,
    )


if not TYPE_CHECKING:  # A type checker still refuses the names that are gone.

    def __getattr__(name):
        from linexcel._removed import find

        return find(__name__, name)

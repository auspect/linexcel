"""Step-by-step decomposition of a composite formula into evaluated steps.

Extracted mechanically from analyzer.py: the pure formula side of value
recovery. Each function walks the AST of a composite formula, renders a
subtree back to the text the engine can parse again, and evaluates a step on
its own in a scratch sheet. Everything here is driven by a passed-in
``resolver`` and returns plain dicts; nothing reaches back into the analyzer.

The scratch constants live here because the scratch sheet exists *for* step
decomposition. It is the engine sheet where guarded evaluations happen.
"""

from __future__ import annotations

import itertools
from collections.abc import Callable
from typing import TYPE_CHECKING, Any

if TYPE_CHECKING:  # type annotations only; never executed, so no import cycle
    pass


MAX_STEPS_PER_FORMULA = 48

_STEP_KINDS = {"Function", "BinaryOp", "UnaryOp"}
_LOCAL_SCOPE_FUNCTIONS = {"LET", "LAMBDA", "_XLFN.LET", "_XLFN.LAMBDA"}
#: Excel operator precedence, loosest first. An unknown operator scores 0 and
#: is therefore always parenthesized, which is the safe way to be wrong.
_PRECEDENCE = {
    "=": 1,
    "<": 1,
    ">": 1,
    "<=": 1,
    ">=": 1,
    "<>": 1,
    "&": 2,
    "+": 3,
    "-": 3,
    "*": 4,
    "/": 4,
    "^": 5,
}
#: Unary minus binds tighter than any binary operator: ``-2^2`` is 4 in Excel,
#: and the parser agrees, reading ``-A1^2`` as ``(-A1)^2``.
_UNARY_PRECEDENCE = 6


def typed_ast_dict(ast) -> dict:
    """Preserve error-token versus text-literal spelling for scratch evaluation."""
    result = ast.to_dict()

    def annotate(node, mapping):
        kind = mapping.get("node_type")
        if kind in {"Literal", "Array"}:
            written = node.to_formula().removeprefix("=")
            # In lower case, Excel's own spelling is what tells it from a name.
            boolean = isinstance(mapping.get("value"), bool)
            mapping["source_literal"] = written.upper() if boolean else written
        if kind == "Function":
            mappings = mapping.get("args", [])
        elif kind == "BinaryOp":
            mappings = [mapping["left"], mapping["right"]]
        elif kind == "UnaryOp":
            mappings = [mapping.get("operand") or mapping.get("expr")]
        else:
            mappings = []
        for child, child_mapping in zip(node.children(), mappings):
            annotate(child, child_mapping)

    annotate(ast, result)
    return result


def _collect_step_exprs(ast_dict: dict, *, skip_root: bool = False) -> list[str]:
    """First pass: collect every step expression ``_decompose`` will evaluate.

    The counter and ``_STEP_KINDS`` filter mirror ``_decompose`` exactly so
    the expressions batch-evaluated here are the same ones looked up later
    in ``_eval_raw``.  Order is pre-order (parent before children). It does
    not match the post-order evaluation in ``_decompose`` but that is fine:
    the batch evaluates all at once and the cache is order-independent.

    ``skip_root`` leaves out the whole-formula expression, which the caller
    passes to ``_decompose`` as ``root_value`` instead. The counter still
    counts it, so both passes keep budgeting the same steps.
    """
    exprs: list[str] = []
    counter = itertools.count()

    def walk(node: dict, is_root: bool, local_scope: bool = False) -> None:
        ntype = node.get("node_type")
        if ntype not in _STEP_KINDS:
            return
        if next(counter) >= MAX_STEPS_PER_FORMULA:
            return
        if not local_scope and not (is_root and skip_root):
            exprs.append(_render_expr(node))
        child_scope = local_scope or (
            ntype == "Function"
            and str(node.get("name", "")).upper() in _LOCAL_SCOPE_FUNCTIONS
        )
        if ntype == "Function":
            children = node.get("args", [])
        elif ntype == "BinaryOp":
            children = [node.get("left"), node.get("right")]
        else:
            children = [node.get("operand") or node.get("expr")]
        for c in children:
            if c:
                walk(c, False, child_scope)

    walk(ast_dict, True)
    return exprs


def step_expressions(ast_dict: dict) -> list[str]:
    """The parts of a formula that ``decompose`` asks the value of."""
    return list(dict.fromkeys(_collect_step_exprs(ast_dict, skip_root=True)))


def decompose(
    ast_dict: dict,
    evaluate: Callable[[str], tuple[Any, bool]],
    preview: Callable[[str], tuple[Any, str | None]],
    root_value: Any = None,
) -> dict | None:
    """Step tree: each function / operator becomes an evaluated step.

    ``root_value`` is the value the engine already computed for the cell
    itself. The root step *is* the whole formula, so re-evaluating it in the
    scratch sheet recomputes a value the workbook already holds, and a root
    such as ``SUM(Calculs!H2:H200001)`` makes the engine walk 200,000 formula
    cells again, which measured 29 s on one node. Pass it only when it came
    from the engine: a value read from the file, or an error-guarded fallback,
    is not what evaluating this expression yields.
    """
    counter = itertools.count()

    def expr_of(node: dict) -> str:
        return _render_expr(node)

    def walk(node: dict, depth: int, local_scope: bool = False) -> dict | None:
        ntype = node.get("node_type")
        if ntype not in _STEP_KINDS:
            return None
        if next(counter) >= MAX_STEPS_PER_FORMULA:
            return None
        expr = expr_of(node)
        if ntype == "Function":
            label = node.get("name", "?")
            children_ast = node.get("args", [])
        elif ntype == "BinaryOp":
            label = node.get("operator", "?")
            children_ast = [node.get("left"), node.get("right")]
        else:
            label = node.get("operator", "?")
            children_ast = [node.get("operand") or node.get("expr")]
        children_ast = [c for c in children_ast if c]

        inputs = []
        children = []
        child_scope = local_scope or (
            ntype == "Function" and str(label).upper() in _LOCAL_SCOPE_FUNCTIONS
        )
        for child in children_ast:
            sub = walk(child, depth + 1, child_scope)
            if sub is not None:
                children.append(sub)
            else:
                ctype = child.get("node_type")
                if ctype == "Reference":
                    ref = child.get("reference", "?")
                    read, date_text = (None, None) if child_scope else preview(ref)
                    entry: dict[str, Any] = {"ref": ref, "value": read}
                    if child_scope:
                        entry["evaluationReason"] = "local-scope"
                    if date_text is not None:
                        entry["date"] = date_text
                    inputs.append(entry)
                elif ctype == "Literal":
                    inputs.append({"literal": child.get("value")})

        if local_scope:
            # LET bindings and LAMBDA parameters belong to their enclosing
            # expression. Moving a subtree to scratch can resolve a different
            # workbook name, or invent #NAME? for a valid local variable.
            value, evaluated = None, False
        elif depth == 0 and root_value is not None:
            value, evaluated = root_value, True
        else:
            value, evaluated = evaluate(expr)
        result = {
            "kind": ntype,
            "label": label,
            "expr": expr,
            "value": value,
            "evaluated": evaluated,
            "inputs": inputs,
            "children": children,
        }
        if local_scope:
            result["evaluationReason"] = "local-scope"
        return result

    return walk(ast_dict, 0)


def _render_expr(node: dict) -> str:
    """Reconstruct the expression of an AST subtree (readable form)."""
    ntype = node.get("node_type")
    if ntype == "Function":
        args = ", ".join(_render_expr(a) for a in node.get("args", []))
        return f"{node.get('name', '?')}({args})"
    if ntype == "BinaryOp":
        operator = node.get("operator", "?")
        precedence = _PRECEDENCE.get(operator, 0)
        left_node, right_node = node.get("left", {}), node.get("right", {})
        # Rendered inline rather than through a helper: one Python frame per
        # AST level, and the stress workbook carries a 700-term chain of
        # additions. Two frames per level exhausts the interpreter on it.
        left = _render_expr(left_node)
        if _needs_parens(left_node, precedence, right_side=False):
            left = f"({left})"
        right = _render_expr(right_node)
        if _needs_parens(right_node, precedence, right_side=True):
            right = f"({right})"
        return f"{left} {operator} {right}"
    if ntype == "UnaryOp":
        operator = node.get("operator", "?")
        operand = node.get("operand") or node.get("expr") or {}
        rendered = _render_expr(operand)
        if _needs_parens(operand, _UNARY_PRECEDENCE, right_side=True):
            rendered = f"({rendered})"
        # Percent and spill-range are postfix operators: 25%, A1#.
        return (
            f"{rendered}{operator}"
            if operator in {"%", "#"}
            else f"{operator}{rendered}"
        )
    if ntype == "Reference":
        return str(node.get("reference", "?"))
    if ntype == "Literal":
        if "source_literal" in node:
            return node["source_literal"]
        v = node.get("value")
        if isinstance(v, str):
            return '"' + v.replace('"', '""') + '"'
        if isinstance(v, bool):
            return "TRUE" if v else "FALSE"
        if isinstance(v, float) and v.is_integer():
            return str(int(v))
        return str(v)
    if ntype == "Array":
        return node.get("source_literal", "{...}")
    if ntype == "Paren":
        inner = node.get("expr") or node.get("inner") or {}
        return f"({_render_expr(inner)})"
    return "?"


def _needs_parens(node: dict, parent_precedence: int, right_side: bool) -> bool:
    """Whether a child operand has to be parenthesized under its parent.

    The parser keeps grouping in the *shape* of the tree and drops the
    parentheses themselves, so rendering a subtree flat changes what the text
    means: ``=D2*(1-Rate)`` came back as ``D2 * 1 - Rate``. That is not only
    misread by a human. Each step is evaluated by re-parsing its own rendered
    text, so the step reported 2470.06 for a cell holding 1976.208.

    A right operand of *equal* precedence is parenthesized too: ``A - (B - C)``
    and ``A - B - C`` are different sums, and spelling the grouping out keeps
    the text re-parsing to the very tree it was rendered from, whichever way
    the parser happens to associate.
    """
    if node.get("node_type") != "BinaryOp":
        return False
    precedence = _PRECEDENCE.get(node.get("operator", ""), 0)
    return precedence < parent_precedence or (
        right_side and precedence == parent_precedence
    )


if not TYPE_CHECKING:  # A type checker still refuses the names that are gone.

    def __getattr__(name):
        from linexcel._removed import find

        return find(__name__, name)

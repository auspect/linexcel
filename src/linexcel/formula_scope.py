"""Distinguish local declarations and uses from workbook references."""

from collections import defaultdict
from collections.abc import Iterator

import formualizer as fz

from linexcel.refs import parse_ref


def reference_occurrences(ast: dict) -> Iterator[tuple[str, bool]]:
    """Yield (reference, local) in source order, including declarations.

    LET values see the enclosing scope and earlier pairs. A LAMBDA's arguments
    at the call site are outside the body. Keep Excel's _xlpm. on identifiers
    so a bare workbook name stays distinct from a prefixed parameter.
    """

    def walk(node, bound):
        if isinstance(node, list):
            for child in node:
                yield from walk(child, bound)
        if not isinstance(node, dict):
            return
        kind = node.get("node_type")
        if kind == "Reference":
            if ref := node.get("reference"):
                yield ref, ref.casefold() in bound
            return
        if kind == "Function":
            name = node["name"].upper().removeprefix("_XLFN.")
            args = node["args"]
            if (name == "LET" and len(args) >= 3 and len(args) % 2) or (
                name == "LAMBDA" and args
            ):
                scope = set(bound)
                step = 2 if name == "LET" else 1
                for i in range(0, len(args) - 1, step):
                    ref = args[i].get("reference")
                    if ref and "!" not in ref and parse_ref(ref) is None:
                        yield ref, True
                    else:
                        yield from walk(args[i], scope)
                        ref = None
                    if name == "LET":
                        yield from walk(args[i + 1], scope)
                    if ref:
                        scope.add(ref.casefold())
                yield from walk(args[-1], scope)
                return
        for child in node.values():
            yield from walk(child, bound)

    yield from walk(ast, set())


def local_tokens(tokens) -> set:
    """Map AST bindings to the exact openpyxl operands used for substitution.

    Only match occurrences of the bound spelling. The parsers can represent
    other operands (e.g. range endpoints) differently. Refuse an ambiguous
    match instead of substituting a workbook name into a declaration.
    """
    if not any(
        t.type == "FUNC"
        and t.subtype == "OPEN"
        and t.value[:-1].upper().removeprefix("_XLFN.") in {"LET", "LAMBDA"}
        for t in tokens
    ):
        return set()
    from linexcel.engine import is_too_deep

    formula = "=" + "".join(token.value for token in tokens)
    if is_too_deep(formula):
        raise ValueError("Formula exceeds the lexical scope depth limit.")
    occurrences = defaultdict(list)
    for ref, local in reference_occurrences(fz.parse(formula).to_dict()):
        occurrences[ref.casefold()].append(local)
    operands = defaultdict(list)
    for token in tokens:
        if token.type == "OPERAND" and token.subtype == "RANGE":
            operands[token.value.casefold()].append(token)
    bound = set()
    for ref, flags in occurrences.items():
        if not any(flags):
            continue
        # A combined operand such as first:last can account for two AST
        # references. Only mixed local and outer reads need exact positions.
        if all(flags):
            bound.update(operands[ref])
        elif len(operands[ref]) != len(flags):
            raise ValueError(f"Ambiguous local and outer references to {ref}.")
        else:
            for token, local in zip(operands[ref], flags, strict=True):
                if local:
                    bound.add(token)
    return bound

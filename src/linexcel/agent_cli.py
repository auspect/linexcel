"""Command line of the agent-facing questions: arguments in, one JSON line out.

Everything a question means is in ``linexcel.queries``; the shape of its reply
is in ``linexcel.contract``. Nothing is written to stderr: an error is an
envelope too, on stdout, with a status that says what kind it is.
"""

from __future__ import annotations

import argparse
import json
import os
import signal
import sys
from contextlib import suppress
from typing import Any, NoReturn

from linexcel.contract import (
    DEFAULT_BYTES,
    DEFAULT_DEPTH,
    DEFAULT_ITEMS,
    DEFAULT_NODES,
    DEFAULT_SECONDS,
    DIRECTIONS,
    MAX_BYTES,
    MAX_ITEMS,
    MAX_NODES,
    MEANINGS,
    Code,
    QueryError,
    Reply,
    Request,
    encode,
)
from linexcel.queries import OPERATIONS, answer
from linexcel.web_limits import MAX_TASK_SECONDS


def _names(text: str) -> tuple[str, ...]:
    return tuple(name.strip() for name in text.split(","))


def add_commands(commands: Any) -> None:
    """Add the questions to a parser's commands."""
    for op, operation in OPERATIONS.items():
        summary = operation.summary
        source = (
            "Calculates this cell and what it depends on, in an isolated process;"
            if operation.calculates
            else "Reads saved facts only, but for --kind stale, which calculates;"
            if "stale" in operation.kinds
            else "Reads saved facts only: nothing is calculated,"
        )
        parser = commands.add_parser(
            op,
            help=summary,
            description=f"{summary} Prints one JSON line. {source} no macro runs, "
            "no other workbook is opened but those of --refs-dir, and the workbook "
            "is never modified.",
        )
        path = "Path of the workbook"
        parser.add_argument(
            "workbook",
            help=f"{path}, or @SNAPSHOT for an index already built."
            if operation.snapshots
            else f"{path}.",
        )
        if "new_workbook" in operation.parameters:
            parser.add_argument(
                "new_workbook", help="Path of the newer version, or its @SNAPSHOT."
            )
        if "renamed" in operation.parameters:
            parser.add_argument(
                "--renamed",
                action="append",
                metavar="OLD=NEW",
                help="Compare a sheet with the one that has another name in the "
                "newer version. Can be repeated.",
            )
        if "refs" in operation.parameters and not operation.one_ref:
            parser.add_argument(
                "refs",
                nargs="+",
                metavar="SHEET!A1",
                help="A cell or a range with its sheet: Sheet1!B2, "
                "\"'My sheet'!A1:C9\", Sheet1!A:A.",
            )
        elif operation.one_ref:
            parser.add_argument(
                "refs",
                nargs=1,
                metavar="SHEET!A1",
                help="A cell with its sheet: Sheet1!B2, \"'My sheet'!A1\"."
                + ("" if operation.calculates else " A range asks for all its cells."),
            )
        if "direction" in operation.parameters:
            parser.add_argument(
                "--direction",
                choices=DIRECTIONS,
                default=DIRECTIONS[0],
                help=f"{MEANINGS['direction']} (default {DIRECTIONS[0]}).",
            )
            parser.add_argument(
                "--depth",
                type=int,
                default=DEFAULT_DEPTH,
                help=f"{MEANINGS['depth']} "
                f"(default {DEFAULT_DEPTH}, at most {MAX_NODES}).",
            )
            parser.add_argument(
                "--nodes",
                type=int,
                default=DEFAULT_NODES,
                help=f"{MEANINGS['nodes']} "
                f"(default {DEFAULT_NODES}, at most {MAX_NODES}).",
            )
        if "source" in operation.parameters:
            parser.add_argument(
                "--from",
                dest="source",
                metavar="NAME",
                help=MEANINGS["source"],
            )
        if operation.kinds:
            listed = "; ".join(f"{k}, {text}" for k, text in operation.kinds.items())
            default = "all"
            if operation.on_request:
                default += f" but {', '.join(operation.on_request)}"
            parser.add_argument(
                "--kind",
                type=_names,
                metavar="KINDS",
                help="Comma-separated kinds to look for "
                f"(default {default}). {listed}.",
            )
        shown, others = operation.shown, operation.others
        listed = ", ".join(shown) + ("; also " + ", ".join(others) if others else "")
        parser.add_argument(
            "--fields",
            type=_names,
            metavar="NAMES",
            help=f"Comma-separated facts to show for each item ({listed}). "
            "Identifiers, warnings, coverage and paging always stay.",
        )
        if "limit" in operation.parameters:
            parser.add_argument(
                "--limit",
                type=int,
                default=DEFAULT_ITEMS,
                help=f"Most items in a reply (default {DEFAULT_ITEMS}, "
                f"at most {MAX_ITEMS}).",
            )
        if "cursor" in operation.parameters:
            parser.add_argument(
                "--cursor", help="Continue after a reply, with its page.cursor."
            )
        parser.add_argument(
            "--bytes",
            dest="max_bytes",
            type=int,
            default=DEFAULT_BYTES,
            help=f"Most bytes in a reply (default {DEFAULT_BYTES}, "
            f"at most {MAX_BYTES}).",
        )
        if "rebuild" in operation.parameters:
            parser.add_argument(
                "--rebuild",
                action="store_true",
                help="Build the index again even when the workbook has not changed.",
            )
        parser.add_argument(
            "--refs-dir",
            help="Folder of the workbooks and add-ins this one refers to. It is "
            "part of what is indexed: give it to every command that needs it.",
        )
        parser.add_argument(
            "--data-dir", help="Where the indexes are kept (default ~/.linexcel)."
        )
        parser.add_argument(
            "--seconds",
            type=float,
            help="Time allowed to the command, most of it to build an index "
            f"(default {DEFAULT_SECONDS}, at most {MAX_TASK_SECONDS}). A build that "
            "runs out of it keeps the sheets it has read.",
        )
        parser.add_argument(
            "--memory-mb",
            type=int,
            help="Memory allowed to build an index or to calculate, in MiB "
            "(default: a quarter of this machine's, at least 1024).",
        )
        parser.add_argument(
            "--storage-mb",
            type=int,
            help="Most the data directory may hold, in MiB (default: what it holds "
            "and the free space of its disk, less a reserve).",
        )


class _Parser(argparse.ArgumentParser):
    """Reports a usage error as an envelope instead of text on stderr."""

    def error(self, message: str) -> NoReturn:
        op = self.prog.split()[-1]
        message = f"{message}. See: {self.prog} --help"
        raise QueryError(op, Code.USAGE, message, "request")


def main(argv: list[str]) -> int:
    """Answer one question; ``argv`` starts with its name."""
    parser = _Parser(prog="linexcel")
    add_commands(parser.add_subparsers(dest="op", required=True))
    previous = _stop_on_termination()
    outcome: Reply | QueryError
    try:
        # A subparser reports unknown options through the main parser.
        arguments, unknown = parser.parse_known_args(argv)
        if unknown:
            raise QueryError(
                argv[0],
                Code.USAGE,
                f"Unknown arguments: {' '.join(unknown)}. "
                f"See: linexcel {argv[0]} --help",
                "request",
            )
        values = {k: v for k, v in vars(arguments).items() if v is not None}
        for name in ("refs", "renamed"):
            values[name] = tuple(values.get(name, ()))
        outcome = answer(Request(**values))
    except QueryError as error:
        outcome = error
    except KeyboardInterrupt:
        outcome = QueryError(
            argv[0],
            Code.CANCELLED,
            "Interrupted. An index published before is intact.",
            "command",
        )
    except Exception as exc:
        outcome = QueryError.internal(argv[0], exc)
    finally:
        for number, handler in previous.items():
            signal.signal(number, handler)
    try:
        line = encode(outcome.to_dict())
    except Exception as exc:  # Out of memory, most of all.
        outcome = QueryError.internal(argv[0], exc)
        line = _plain(outcome)
    try:
        _write(line)
    except (OSError, ValueError) as exc:
        # A full disk, or a reader that left: what was found is lost, not why.
        error = QueryError(
            argv[0], Code.INTERNAL, f"The reply cannot be written: {exc}", "reply"
        )
        _discard_stdout()
        with suppress(OSError, ValueError, AttributeError):
            sys.stderr.write(_plain(error).decode("utf-8"))
            sys.stderr.flush()
        return int(error.exit)
    return int(outcome.exit)


def _plain(error: QueryError) -> bytes:
    """An error as a line of JSON, with next to nothing to make it from."""
    try:
        return (json.dumps(error.to_dict()) + "\n").encode("ascii")
    except MemoryError:
        return _NO_MEMORY


#: Made before memory runs out.
_NO_MEMORY = (
    b'{"v":1,"ok":false,"op":"","snapshot":null,"error":{"code":"internal",'
    b'"phase":"reply","message":"This machine has no memory left to write the '
    b'reply. Close other programs, or ask for less.","retry":null}}\n'
)


def _discard_stdout() -> None:
    """Drop what could not be written: Python would try again, and fail, at exit."""
    with suppress(OSError, ValueError, AttributeError):
        null = os.open(os.devnull, os.O_WRONLY)
        try:
            os.dup2(null, sys.stdout.fileno())
        finally:
            os.close(null)


def _write(line: bytes) -> None:
    binary = getattr(sys.stdout, "buffer", None)
    if binary is None:  # Captured as text, in the same process.
        sys.stdout.write(line.decode("utf-8"))
    else:
        binary.write(line)
        binary.flush()


def _stop_on_termination() -> dict[int, Any]:
    """Make a polite kill an interruption, so that a build cleans up after itself."""

    def interrupt(*_: object) -> None:
        raise KeyboardInterrupt

    previous = {}
    for name in ("SIGTERM", "SIGBREAK"):
        number = getattr(signal, name, None)
        try:
            if number is not None:
                previous[number] = signal.signal(number, interrupt)
        except ValueError:
            pass  # Not the main thread: whoever called owns the signals.
    return previous

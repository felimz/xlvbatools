"""Shared VBA built-in identifiers used by static rules and call-graph analysis."""

from __future__ import annotations

VBA_BUILTIN_FUNCTIONS: frozenset[str] = frozenset({
    "abs", "asc", "atn", "cbool", "cbyte", "ccur", "cdate", "cdbl", "chr",
    "cint", "clng", "cos", "csng", "cstr", "cvar", "date", "dateadd",
    "datediff", "datepart", "dateserial", "datevalue", "day", "dir", "eof",
    "err", "exp", "fix", "format", "freefile", "hex", "hour", "iif",
    "instr", "instrrev", "int", "isarray", "isdate", "isempty", "iserror",
    "ismissing", "isnull", "isnumeric", "isobject", "join", "lbound",
    "lcase", "left", "len", "log", "ltrim", "mid", "minute", "month",
    "msgbox", "now", "oct", "replace", "right", "rnd", "round", "rtrim",
    "second", "sgn", "sin", "space", "split", "sqr", "str", "strcomp",
    "string", "strreverse", "switch", "tab", "tan", "time", "timer",
    "timeserial", "timevalue", "trim", "typename", "ubound", "ucase",
    "val", "vartype", "weekday", "year",
})

VBA_STATEMENTS_AND_KEYWORDS: frozenset[str] = frozenset({
    "debug", "print", "open", "close", "get", "put", "input", "write",
    "redim", "erase", "set", "let", "call", "exit", "on", "resume",
    "goto", "gosub", "return", "stop", "end",
    "if", "then", "else", "elseif", "select", "case", "for", "each",
    "next", "do", "loop", "while", "wend", "with", "and", "or", "not",
    "mod", "is", "like", "nothing", "true", "false", "new", "me",
    "dim", "as", "byval", "byref", "optional", "paramarray",
})

VBA_EXCEL_OBJECTS: frozenset[str] = frozenset({
    "application", "thisworkbook", "activeworkbook", "activesheet",
    "activecell", "sheets", "worksheets", "range", "cells",
    "selection", "columns", "rows", "names",
})

VBA_CALL_GRAPH_BUILTINS: frozenset[str] = VBA_BUILTIN_FUNCTIONS | VBA_STATEMENTS_AND_KEYWORDS
VBA_RULE_BUILTINS: frozenset[str] = (
    (VBA_BUILTIN_FUNCTIONS - {"msgbox"})
    | {
        "debug", "print", "open", "close", "get", "put", "input", "write",
        "redim", "erase", "set", "let", "call", "exit", "on", "resume",
        "goto", "gosub", "return", "stop", "end", "nothing", "true", "false",
        "me", "new", "byval", "byref",
    }
    | VBA_EXCEL_OBJECTS
)

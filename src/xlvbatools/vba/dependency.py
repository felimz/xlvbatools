"""
VBA Dependency / Call-Graph Analyzer
=====================================
Parses Sub/Function definitions and call sites across all VBA modules
to build a call dependency graph. Outputs as Mermaid, JSON adjacency list,
or DOT format.

Works without COM -- operates on extracted .bas/.cls files.

Usage:
    from xlvbatools.vba.dependency import build_call_graph, render_mermaid

    graph = build_call_graph("vba_source/")
    print(render_mermaid(graph))
"""

import logging
import os
import re
from dataclasses import dataclass, field
from typing import List, Dict, Set
from collections import defaultdict

from xlvbatools.analysis._builtins import VBA_CALL_GRAPH_BUILTINS as _BUILTINS
from xlvbatools.analysis.project_context import STANDARD_MODULE, VBAModuleSource, module_kind_from_path
from xlvbatools.vba._io import read_vba_lines

logger = logging.getLogger(__name__)

# Patterns
_PROC_DEF_RE = re.compile(
    r"^(Public\s+|Private\s+|Friend\s+)?(?:Static\s+)?"
    r"(Sub|Function|Property\s+(?:Get|Let|Set))\s+"
    r"(\w+)",
    re.IGNORECASE,
)
_PROC_END_RE = re.compile(r"^End\s+(Sub|Function|Property)\b", re.IGNORECASE)
_REM_COMMENT_RE = re.compile(r"(?:^|:)\s*Rem\b", re.IGNORECASE)
_DECL_STMT_RE = re.compile(
    r"^(?:Dim|Private|Public|Global|Const|Static|ReDim|Declare|Enum|Type)\b",
    re.IGNORECASE,
)
_AS_TYPE_RE = re.compile(r"\bAs\s+(?:New\s+)?(?:\w+\.)?\w+\b", re.IGNORECASE)
_TOKEN_CALL_RE = re.compile(r"(?<![\w.])(?P<callee>(?:\w+\.)?\w+)\b")
_ACCESS_RANK = {"public": 3, "friend": 2, "private": 1}




@dataclass
class ProcedureInfo:
    """Information about a VBA procedure."""
    name: str
    module: str
    kind: str  # "Sub", "Function", "Property Get", etc.
    access: str  # "Public", "Private", "Friend"
    line_num: int
    calls: Set[str] = field(default_factory=set)


@dataclass
class CallGraph:
    """Directed call graph for a VBA project."""
    procedures: Dict[str, ProcedureInfo] = field(default_factory=dict)  # qualified name -> info
    edges: List[tuple] = field(default_factory=list)  # (caller, callee)
    modules: Set[str] = field(default_factory=set)

    def to_dict(self) -> dict:
        nodes = []
        for qname, proc in sorted(self.procedures.items()):
            nodes.append({
                "name": proc.name,
                "module": proc.module,
                "kind": proc.kind,
                "access": proc.access,
                "line": proc.line_num,
                "calls": sorted(proc.calls),
            })
        return {
            "modules": sorted(self.modules),
            "procedures": nodes,
            "edges": [{"from": a, "to": b} for a, b in self.edges],
            "node_count": len(self.procedures),
            "edge_count": len(self.edges),
        }


def build_call_graph(
    source_dir: str,
    extensions: tuple = (".bas", ".cls", ".frm"),
) -> CallGraph:
    """
    Build a call dependency graph from VBA source files.

    Parameters
    ----------
    source_dir : str
        Path to the vba_source/ directory.

    Returns
    -------
    CallGraph
        The constructed call graph.
    """
    src_dir = os.path.abspath(source_dir)
    lowered_exts = tuple(ext.casefold() for ext in extensions)
    modules = []
    for root, dirs, files in os.walk(src_dir):
        dirs.sort()
        for fname in sorted(files):
            if fname.casefold().endswith(lowered_exts):
                path = os.path.join(root, fname)
                relative = os.path.relpath(path, src_dir)
                modules.append(VBAModuleSource.create(
                    name=os.path.splitext(fname)[0], rel_path=relative,
                    module_kind=module_kind_from_path(relative), lines=read_vba_lines(path),
                ))
    return _module_call_graph(modules)


def _module_call_graph(modules: list[VBAModuleSource]) -> CallGraph:
    """Index definitions first, then resolve calls against the same source snapshot."""
    graph = CallGraph()
    qualified: dict[str, str] = {}
    public: dict[str, set[str]] = defaultdict(set)

    for source in modules:
        module = source.name
        graph.modules.add(module)
        for i, line in enumerate(source.lines, start=1):
            stripped = line.strip()
            m = _PROC_DEF_RE.match(stripped)
            if m:
                access = (m.group(1) or "Public").strip()
                kind = m.group(2).strip()
                name = m.group(3)
                qname = f"{module}.{name}"

                existing = graph.procedures.get(qname)
                if existing is None:
                    graph.procedures[qname] = ProcedureInfo(
                        name=name,
                        module=module,
                        kind=kind,
                        access=access,
                        line_num=i,
                    )
                else:
                    # Property Get/Let/Set share a symbol name; preserve the
                    # broadest visibility and prefer Property Get metadata.
                    if _ACCESS_RANK.get(access.casefold(), 0) > _ACCESS_RANK.get(
                        existing.access.casefold(), 0
                    ):
                        existing.access = access
                    if kind.casefold() == "property get":
                        existing.kind = kind
                        existing.line_num = i

                qualified[qname.casefold()] = qname
                if (
                    graph.procedures[qname].access.casefold() == "public"
                    and source.module_kind == STANDARD_MODULE
                ):
                    public[name.casefold()].add(qname)

    for source in modules:
        module = source.name
        current_proc = None
        for line in source.lines:
            stripped = line.strip()

            # Track current procedure
            m = _PROC_DEF_RE.match(stripped)
            if m:
                current_proc = f"{module}.{m.group(3)}"
                continue

            if _PROC_END_RE.match(stripped):
                current_proc = None
                continue

            if current_proc is None:
                continue

            # Skip comments
            if stripped.startswith("'") or stripped.lower().startswith("rem "):
                continue

            # Find potential call sites
            # Remove string literals to avoid false positives
            clean = _remove_strings(stripped)

            # Remove inline comments starting with ' to prevent matching calls in comments
            clean = clean.partition("'")[0]
            clean = _REM_COMMENT_RE.split(clean, maxsplit=1)[0].strip()
            if not clean or _DECL_STMT_RE.match(clean):
                continue
            clean = _AS_TYPE_RE.sub("", clean)

            for match in _TOKEN_CALL_RE.finditer(clean):
                callee = match.group("callee")
                key = callee.casefold()
                if key in _BUILTINS:
                    continue
                if "." in key:
                    callee_qname = qualified.get(key)
                else:
                    callee_qname = qualified.get(f"{module}.{callee}".casefold())
                    if callee_qname is None and len(public[key]) == 1:
                        callee_qname = next(iter(public[key]))
                if callee_qname and callee_qname != current_proc:
                    graph.procedures[current_proc].calls.add(callee_qname)
                    graph.edges.append((current_proc, callee_qname))

    # Deduplicate edges
    graph.edges = sorted(set(graph.edges))

    logger.info(
        f"Call graph: {len(graph.procedures)} procedures, "
        f"{len(graph.edges)} edges, {len(graph.modules)} modules"
    )
    return graph


def _graph_node_id(qname: str) -> str:
    """Return a collision-free identifier for a module.procedure qualified name."""
    module, _, proc = qname.partition(".")
    return f"{module.replace('_', '__')}__{proc.replace('_', '__')}"


def render_mermaid(graph: CallGraph, direction: str = "TD") -> str:
    """Render the call graph as a Mermaid flowchart."""
    lines = [f"graph {direction}"]

    procs_by_module: dict[str, list[ProcedureInfo]] = defaultdict(list)
    for proc in graph.procedures.values():
        procs_by_module[proc.module].append(proc)

    # Group nodes by module
    for module in sorted(graph.modules):
        procs = procs_by_module.get(module)
        if not procs:
            continue
        lines.append(f"    subgraph {module}")
        for proc in sorted(procs, key=lambda p: p.name):
            qname = f"{module}.{proc.name}"
            node_id = _graph_node_id(qname)
            label = f"{proc.kind} {proc.name}"
            lines.append(f'        {node_id}["{label}"]')
        lines.append("    end")

    # Edges
    for caller, callee in graph.edges:
        caller_id = _graph_node_id(caller)
        callee_id = _graph_node_id(callee)
        lines.append(f"    {caller_id} --> {callee_id}")

    return "\n".join(lines)


def render_dot(graph: CallGraph) -> str:
    """Render the call graph as a Graphviz DOT file."""
    lines = ["digraph call_graph {", "    rankdir=LR;", "    node [shape=box];"]

    procs_by_module: dict[str, list[ProcedureInfo]] = defaultdict(list)
    for proc in graph.procedures.values():
        procs_by_module[proc.module].append(proc)

    for module in sorted(graph.modules):
        procs = procs_by_module.get(module)
        if not procs:
            continue
        lines.append(f"    subgraph cluster_{module} {{")
        lines.append(f'        label="{module}";')
        for proc in sorted(procs, key=lambda p: p.name):
            qname = f"{module}.{proc.name}"
            node_id = _graph_node_id(qname)
            lines.append(f'        {node_id} [label="{proc.name}"];')
        lines.append("    }")

    for caller, callee in graph.edges:
        caller_id = _graph_node_id(caller)
        callee_id = _graph_node_id(callee)
        lines.append(f"    {caller_id} -> {callee_id};")

    lines.append("}")
    return "\n".join(lines)


# ── Helpers ──

def _remove_strings(line: str) -> str:
    """Remove string literals from a VBA line."""
    return re.sub(r'"[^"]*"', '""', line)

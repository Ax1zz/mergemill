"""Building the render context for each document.

This lives in its own module so that preflight and render share one definition.
If the two ever computed contexts differently, preflight would be validating
something other than what gets generated - which would make the whole tool
untrustworthy.
"""

import datetime
import os

#: Names available to every document that do not come from the spreadsheet.
#: A data column with one of these names would be shadowed, so preflight warns.
RESERVED_CONTEXT = frozenset([
    "row_number",
    "row_index",
    "total_rows",
    "rows",
    "group_value",
    "group_count",
    "source_file",
    "sheet_name",
    "generated_at",
    "generated_on",
    "today",
])

#: Reserved names that only apply when --group-by is in use.
GROUP_ONLY_CONTEXT = frozenset(["rows", "group_value", "group_count"])


def builtin_context(dataset, now=None):
    """Values every document can use regardless of the spreadsheet's contents."""
    now = now or datetime.datetime.now()
    return {
        "generated_on": now.date(),
        "generated_at": now,
        "today": now.date(),
        "source_file": os.path.basename(dataset.source),
        "sheet_name": dataset.sheet or "",
    }


def build_contexts(dataset, groups=None, group_by=None, extra=None, now=None):
    """Produce ``(context, source_row_numbers)`` pairs, one per document.

    Without grouping there is one document per row. With grouping there is one
    per distinct value, whose shared fields come from the group's first row and
    whose full row list is exposed as ``{{ rows }}``.
    """
    contexts = []
    extra = extra or {}
    builtins = builtin_context(dataset, now)

    if groups is None:
        total = len(dataset.rows)
        for index, (row, number) in enumerate(zip(dataset.rows, dataset.row_numbers)):
            context = dict(builtins)
            context.update(row)
            context.update({
                "row_number": number,
                "row_index": index + 1,
                "total_rows": total,
            })
            context.update(extra)
            contexts.append((context, [number]))
    else:
        total = len(groups)
        for index, (value, rows, numbers) in enumerate(groups):
            context = dict(builtins)
            context.update(rows[0])
            context.update({
                "rows": rows,
                "group_value": value,
                "group_count": len(rows),
                "row_number": numbers[0],
                "row_index": index + 1,
                "total_rows": total,
            })
            context.update(extra)
            contexts.append((context, numbers))
    return contexts


def shadowed_columns(dataset, group_by=None):
    """Columns whose name collides with a built-in, so their data is unreachable.

    A spreadsheet column literally called ``rows`` or ``row_number`` would be
    silently overwritten by the built-in of the same name. Rare, but it loses
    data without a word, so it is worth naming.
    """
    reserved = set(RESERVED_CONTEXT)
    if not group_by:
        reserved -= GROUP_ONLY_CONTEXT
    return [column for column in dataset.columns if column.key in reserved]

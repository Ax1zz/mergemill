"""mergemill - batch document generation with a preflight check.

Turn a spreadsheet and a Word template into hundreds of finished documents, and
catch the mistakes before generating them rather than after.

Typical library use::

    from mergemill import data, template, preflight, render

    dataset = data.load("clients.xlsx")
    info = template.inspect("letter.docx")
    result = preflight.run(dataset, info, "{{ client_name }}", output_dir="out")
    if result.ok:
        plan = render.build_plan(dataset, info.path, "{{ client_name }}", "out")
        render.execute(plan)
"""

__version__ = "0.1.0"

__all__ = [
    "__version__",
    "data",
    "template",
    "preflight",
    "render",
    "naming",
    "jinjaenv",
    "errors",
]

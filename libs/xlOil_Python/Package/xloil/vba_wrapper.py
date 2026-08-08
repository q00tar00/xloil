"""
xloil.vba_wrapper
=================

Generate *natural* VBA wrappers for python functions and classes and inject
them into an Excel workbook's VBA project.

Motivation
----------

xlOil lets you call a registered python function from VBA with::

    Application.Run("MyFunc", arg1, arg2)

and reach python object members with the built-in ``xloAttr`` UDF::

    Application.Run("xloAttr", cacheRef, "method_name", arg)

This works but is not *natural*: there is no IntelliSense, no argument names,
no types and no object syntax.  This module closes that gap.  Given a python
callable or class it will:

1. Register the object with xlOil (so ``Application.Run`` can reach it).
2. Generate hand-written-quality VBA:
     * a plain function becomes a typed ``Public Function`` whose parameter
       names and types match the python signature, so the VBA editor shows
       Auto-Quick-Info exactly as for a native procedure;
     * a class becomes a VBA *class module* whose ``Create`` method builds the
       python object and whose methods / properties forward to ``xloAttr``,
       giving natural ``obj.Method(x)`` / ``obj.Prop`` syntax.
3. Write that VBA into a named component of the workbook's VBProject, creating
   or overwriting the component as required.

Argument descriptions
----------------------

* Function-level help (from the python docstring or an explicit
  ``description``) is emitted as a leading comment above each procedure.  A
  comment is used rather than a hidden ``Attribute VB_Description`` line
  because attribute statements do not reliably compile when inserted through
  ``CodeModule.AddFromString``.
* Per-argument descriptions for the *Insert Function* (fx) wizard can be
  produced with :func:`macro_options_sub`, which builds an
  ``Application.MacroOptions`` registration ``Sub``.  Run that sub once (e.g.
  from ``Workbook_Open``) to populate the wizard.

Requirements
------------

* Windows desktop Excel with xlOil loaded.
* "Trust access to the VBA object model" must be enabled
  (File > Options > Trust Center > Macro Settings), the same requirement as
  xlOil's own local-function stubs.
* The target workbook must be macro-enabled (``.xlsm``) to keep the generated
  code when saved.

Example
-------

::

    import xloil.vba_wrapper as vba

    def add(x: float, y: float = 1.0) -> float:
        "Adds two numbers"
        return x + y

    class Accumulator:
        def __init__(self, start: float = 0.0):
            self._total = start
        def add(self, x: float) -> float:
            self._total += x
            return self._total
        @property
        def total(self) -> float:
            return self._total

    # Emit a Function into the standard module "xlOilPy"
    vba.export_function(add, module="xlOilPy")

    # Emit a class module "Accumulator"
    vba.export_class(Accumulator)

In VBA you can then write::

    x = add(2, 3)                 ' natural, typed, with Auto-Quick-Info

    Dim a As New Accumulator
    a.Create 100
    Debug.Print a.Add(5)          ' 105
    Debug.Print a.Total           ' 105
"""

import inspect

import xloil as xlo

__all__ = [
    "function_wrapper_code",
    "class_wrapper_code",
    "macro_options_sub",
    "export_function",
    "export_class",
    "export",
    "export_module",
]

# ---------------------------------------------------------------------------
# VBA VBProject component types (vbext_ComponentType)
# ---------------------------------------------------------------------------
_VBEXT_CT_STD_MODULE = 1
_VBEXT_CT_CLASS_MODULE = 2

# The built-in xlOil UDF used to reach python object members from VBA.
_XLO_ATTR = "xloAttr"

_EMPTY = inspect.Parameter.empty

# Mapping from python scalar types (or their names) to VBA types.  Anything not
# listed - including containers, arrays and arbitrary objects - maps to Variant.
_VBA_SCALAR_TYPES = {
    int: "Long",
    float: "Double",
    str: "String",
    bool: "Boolean",
    "int": "Long",
    "float": "Double",
    "str": "String",
    "bool": "Boolean",
}

# A small set of VBA reserved words we may collide with when reusing python
# identifiers.  Colliding names are suffixed with an underscore.
_VBA_KEYWORDS = frozenset(x.lower() for x in (
    "As", "ByRef", "ByVal", "Call", "Case", "Class", "Const", "Dim", "Do",
    "Each", "Else", "ElseIf", "End", "Enum", "Error", "Event", "Exit", "False",
    "For", "Function", "Get", "GoTo", "If", "In", "Is", "Let", "Loop", "Me",
    "Mod", "New", "Next", "Not", "Nothing", "Object", "On", "Optional", "Or",
    "Private", "Property", "Public", "ReDim", "Resume", "Return", "Select",
    "Set", "Static", "Sub", "Then", "To", "True", "Type", "Variant", "While",
    "With",
))


# ---------------------------------------------------------------------------
# Small helpers
# ---------------------------------------------------------------------------
def _vba_ident(name: str) -> str:
    """Return a valid, non-colliding VBA identifier derived from *name*."""
    cleaned = "".join(c if (c.isalnum() or c == "_") else "_" for c in str(name))
    if not cleaned:
        cleaned = "arg"
    if cleaned[0].isdigit():
        cleaned = "_" + cleaned
    if cleaned.lower() in _VBA_KEYWORDS:
        cleaned += "_"
    return cleaned


def _vba_string_literal(text: str) -> str:
    """Quote *text* as a VBA string literal (doubling embedded quotes)."""
    return '"' + str(text).replace('"', '""') + '"'


def _vba_type(annotation) -> str:
    """Map a python annotation to a VBA type name, defaulting to Variant."""
    if annotation is _EMPTY or annotation is None:
        return "Variant"
    return _VBA_SCALAR_TYPES.get(annotation, "Variant")


def _first_doc_line(obj) -> str:
    doc = inspect.getdoc(obj)
    if not doc:
        return ""
    return doc.strip().splitlines()[0].strip()


def _signature_of(obj):
    """Return an ``inspect.Signature`` for *obj* or an empty one on failure."""
    try:
        return inspect.signature(obj)
    except (TypeError, ValueError):
        return inspect.Signature()


def _ctor_signature(cls):
    """Signature of ``cls.__init__`` with the leading ``self`` removed."""
    try:
        sig = inspect.signature(cls.__init__)
    except (TypeError, ValueError):
        return inspect.Signature()
    params = list(sig.parameters.values())
    if params and params[0].name in ("self", "cls"):
        params = params[1:]
    return inspect.Signature(params)


def _build_param_lists(signature, star_expand: int = 8):
    """
    Turn a python signature into two parallel VBA fragments.

    Returns ``(decl, call)`` where *decl* is the list of parameter declarations
    for the VBA procedure header and *call* is the list of identifiers to
    forward to ``Application.Run``.

    * A required parameter becomes ``ByVal name As <VbaType>``.
    * A parameter with a default becomes ``Optional name As Variant`` - Variant
      is required so that an omitted argument stays *Missing* when forwarded,
      letting xlOil substitute the python default.
    * ``*args`` is expanded into ``star_expand`` trailing optional Variants.
    * ``**kwargs`` cannot be expressed naturally in VBA and is skipped.
    """
    decl, call = [], []
    for param in signature.parameters.values():
        kind = param.kind
        if kind == inspect.Parameter.VAR_KEYWORD:
            # No natural VBA representation for **kwargs - skip it.
            continue
        if kind == inspect.Parameter.VAR_POSITIONAL:
            for i in range(star_expand):
                ident = _vba_ident(f"{param.name}{i + 1}")
                decl.append(f"Optional {ident} As Variant")
                call.append(ident)
            continue

        ident = _vba_ident(param.name)
        if param.default is _EMPTY:
            decl.append(f"ByVal {ident} As {_vba_type(param.annotation)}")
        else:
            decl.append(f"Optional {ident} As Variant")
        call.append(ident)
    return decl, call


def _call_suffix(call):
    """Render forwarded arguments as a trailing ``, a, b, c`` fragment."""
    return (", " + ", ".join(call)) if call else ""


# ---------------------------------------------------------------------------
# Code generation
# ---------------------------------------------------------------------------
def function_wrapper_code(fn, excel_name: str, vba_name: str = None,
                          description: str = None) -> str:
    """
    Generate VBA source for a single ``Public Function`` wrapping the xlOil UDF
    registered as *excel_name*.

    Parameters
    ----------
    fn:
        The python callable whose signature drives the wrapper.
    excel_name:
        The name the function is registered under with xlOil (the target of
        ``Application.Run``).
    vba_name:
        The VBA function name.  Defaults to *excel_name*.
    description:
        Function help emitted as ``Attribute VB_Description``.  Defaults to the
        first line of the callable's docstring.
    """
    vba_name = _vba_ident(vba_name or excel_name)
    if description is None:
        description = _first_doc_line(fn)

    decl, call = _build_param_lists(_signature_of(fn))
    ret_type = _vba_type(_signature_of(fn).return_annotation)

    lines = []
    if description:
        lines.append(f"' {description}")
    lines.append(f"Public Function {vba_name}({', '.join(decl)}) As {ret_type}")
    lines.append(f"    {vba_name} = Application.Run("
                 f"{_vba_string_literal(excel_name)}{_call_suffix(call)})")
    lines.append("End Function")
    return "\n".join(lines)


def _member_wrapper_code(vba_member: str, py_member: str, signature,
                         description: str = None, is_property: bool = False):
    """Generate a class-module method or read-only property backed by xloAttr."""
    ref = _vba_string_literal(py_member)
    if is_property:
        header = f"Public Property Get {vba_member}() As Variant"
        body = (f"    {vba_member} = Application.Run("
                f"{_vba_string_literal(_XLO_ATTR)}, mRef, {ref})")
        footer = "End Property"
    else:
        decl, call = _build_param_lists(signature)
        header = f"Public Function {vba_member}({', '.join(decl)}) As Variant"
        body = (f"    {vba_member} = Application.Run("
                f"{_vba_string_literal(_XLO_ATTR)}, mRef, {ref}"
                f"{_call_suffix(call)})")
        footer = "End Function"

    lines = []
    if description:
        lines.append(f"' {description}")
    lines.append(header)
    lines.append(body)
    lines.append(footer)
    return "\n".join(lines)


def class_wrapper_code(cls, factory_excel_name: str,
                       vba_class_name: str = None,
                       members: list = None) -> str:
    """
    Generate the full source of a VBA class module wrapping *cls*.

    The class module exposes:

    * ``Create(...)`` - builds a new python instance via the registered factory
      UDF (*factory_excel_name*) and stores its cache reference.
    * ``Attach(cacheRef)`` - wraps an object reference produced elsewhere (e.g.
      returned from another xlOil function) without constructing a new one.
    * ``Ref`` - the underlying xlOil cache reference string.
    * One method / property per public member of *cls*.

    Parameters
    ----------
    cls:
        The python class to wrap.
    factory_excel_name:
        The xlOil UDF name that constructs an instance of *cls*.
    vba_class_name:
        The VBA class-module name.  Defaults to the python class name.
    members:
        Optional explicit list of member names to expose.  By default all
        public (non-underscore) callables and properties are exported.
    """
    vba_class_name = _vba_ident(vba_class_name or cls.__name__)

    lines = [
        "' Auto-generated by xloil.vba_wrapper - do not edit by hand.",
        f"' Natural VBA wrapper for the python class '{cls.__name__}'.",
        "Option Explicit",
        "",
        "Private mRef As String",
        "",
    ]

    # Create: construct a fresh python instance.
    ctor_decl, ctor_call = _build_param_lists(_ctor_signature(cls))
    class_doc = _first_doc_line(cls)
    if class_doc:
        lines.append(f"' {class_doc}")
    lines.append(f"Public Sub Create({', '.join(ctor_decl)})")
    lines.append(f"    mRef = Application.Run("
                 f"{_vba_string_literal(factory_excel_name)}"
                 f"{_call_suffix(ctor_call)})")
    lines.append("End Sub")
    lines.append("")

    # Attach: adopt an existing cache reference.
    lines += [
        "Public Sub Attach(ByVal cacheRef As String)",
        "    mRef = cacheRef",
        "End Sub",
        "",
        "Public Property Get Ref() As String",
        "    Ref = mRef",
        "End Property",
        "",
    ]

    # One wrapper per public member.
    for name, static_attr, is_property in _iter_public_members(cls, members):
        vba_member = _vba_ident(name)
        if is_property:
            code = _member_wrapper_code(
                vba_member, name, None,
                description=_first_doc_line(static_attr.fget),
                is_property=True)
        else:
            code = _member_wrapper_code(
                vba_member, name, _method_signature(static_attr),
                description=_first_doc_line(static_attr),
                is_property=False)
        lines.append(code)
        lines.append("")

    return "\n".join(lines).rstrip() + "\n"


def _method_signature(func):
    """Signature of an unbound method with the leading ``self`` removed."""
    sig = _signature_of(func)
    params = list(sig.parameters.values())
    if params and params[0].name in ("self", "cls"):
        params = params[1:]
    return inspect.Signature(params)


def _iter_public_members(cls, members):
    """
    Yield ``(name, static_attr, is_property)`` for the members to wrap.

    Uses ``inspect.getattr_static`` to avoid triggering descriptors, and only
    considers plain functions (methods) and ``property`` objects.
    """
    names = members if members is not None else [
        n for n in dir(cls) if not n.startswith("_")
    ]
    for name in names:
        try:
            static_attr = inspect.getattr_static(cls, name)
        except AttributeError:
            continue
        if isinstance(static_attr, property):
            if static_attr.fget is not None:
                yield name, static_attr, True
        elif inspect.isfunction(static_attr):
            yield name, static_attr, False
        # staticmethod / classmethod / data attributes are skipped: they have
        # no natural per-instance VBA representation.


def macro_options_sub(sub_name: str, entries: list) -> str:
    """
    Generate a ``Sub`` that registers Insert-Function-wizard descriptions via
    ``Application.MacroOptions``.

    *entries* is a list of ``(vba_name, description, arg_help_list)`` tuples,
    where *arg_help_list* holds one help string per declared argument, in order.
    Run the generated sub once (e.g. from ``Workbook_Open``) to populate the
    function wizard for VBA-callable worksheet functions.

    Note that ``MacroOptions`` applies to worksheet functions; it has no effect
    on class-module methods.
    """
    lines = [f"Public Sub {sub_name}()", "    On Error Resume Next"]
    for vba_name, description, arg_help in entries:
        parts = [f'Macro:={_vba_string_literal(vba_name)}']
        if description:
            parts.append(f'Description:={_vba_string_literal(description)}')
        if arg_help:
            arr = ", ".join(_vba_string_literal(h or "") for h in arg_help)
            parts.append(f'ArgumentDescriptions:=Array({arr})')
        lines.append("    Application.MacroOptions " + ", _\n        ".join(parts))
    lines.append("End Sub")
    return "\n".join(lines)


# ---------------------------------------------------------------------------
# xlOil registration
# ---------------------------------------------------------------------------
def _register(fn, excel_name: str):
    """Register *fn* with xlOil under *excel_name* (idempotent per name)."""
    spec = xlo.func(fn=fn, name=excel_name, register=False)
    xlo.register_functions([spec], module=None)


def _make_factory(cls):
    """
    Build a factory callable that constructs *cls*, carrying the constructor
    signature and docstring so xlOil registers it with correct argument names.
    """
    def factory(*args, **kwargs):
        return cls(*args, **kwargs)

    factory.__name__ = cls.__name__
    factory.__qualname__ = cls.__name__
    factory.__doc__ = cls.__doc__
    try:
        factory.__signature__ = _ctor_signature(cls)
    except (TypeError, ValueError):
        pass
    return factory


# ---------------------------------------------------------------------------
# VBProject access and injection
# ---------------------------------------------------------------------------
def _workbook_com(workbook=None):
    """
    Return the raw win32com Workbook object for *workbook*.

    *workbook* may be ``None`` (the active workbook), a workbook name, an xlOil
    ``Workbook`` object, or an already-marshalled COM workbook.
    """
    app = xlo.app().to_com("win32com")
    if workbook is None:
        return app.ActiveWorkbook
    if isinstance(workbook, str):
        return app.Workbooks(workbook)
    to_com = getattr(workbook, "to_com", None)
    if to_com is not None:
        return to_com("win32com")
    return workbook


def _get_vbproject(workbook_com):
    try:
        return workbook_com.VBProject
    except Exception as exc:  # pragma: no cover - depends on Excel settings
        raise RuntimeError(
            "Could not access the VBProject. Enable 'Trust access to the VBA "
            "object model' in Excel's Trust Center macro settings."
        ) from exc


def _find_component(vbproject, name: str):
    for comp in vbproject.VBComponents:
        if comp.Name == name:
            return comp
    return None


def _ensure_component(vbproject, name: str, component_type: int):
    """Return the named component, creating it with *component_type* if absent."""
    comp = _find_component(vbproject, name)
    if comp is None:
        comp = vbproject.VBComponents.Add(component_type)
        comp.Name = name
    return comp


def _write_code(component, code: str, overwrite: bool = True):
    """Write *code* into a component's CodeModule."""
    code_module = component.CodeModule
    if overwrite and code_module.CountOfLines > 0:
        code_module.DeleteLines(1, code_module.CountOfLines)
    code_module.AddFromString(code if code.endswith("\n") else code + "\n")


# ---------------------------------------------------------------------------
# High-level API
# ---------------------------------------------------------------------------
def export_function(fn, *, excel_name: str = None, vba_name: str = None,
                    module: str = "xlOilPy", workbook=None,
                    register: bool = True, description: str = None,
                    overwrite: bool = True) -> str:
    """
    Register *fn* with xlOil and write a natural VBA function wrapper into a
    standard module of the workbook's VBA project.

    Parameters
    ----------
    fn:
        The python callable to expose.
    excel_name:
        xlOil registration name.  Defaults to ``fn.__name__``.
    vba_name:
        VBA function name.  Defaults to *excel_name*.
    module:
        Name of the standard VBA module to write into (created if missing).
        Successive calls append to this module.
    workbook:
        Target workbook (name, xlOil ``Workbook`` or ``None`` for the active
        one).
    register:
        If True (default), register *fn* with xlOil.  Set False if it is
        already registered.
    description:
        Overrides the docstring-derived function help.
    overwrite:
        If True, replace the module's existing contents; if False, append.

    Returns
    -------
    str
        The generated VBA source.
    """
    excel_name = excel_name or fn.__name__
    if register:
        _register(fn, excel_name)

    code = function_wrapper_code(fn, excel_name, vba_name, description)

    comp = _ensure_component(
        _get_vbproject(_workbook_com(workbook)), module, _VBEXT_CT_STD_MODULE)
    _write_code(comp, code, overwrite=overwrite)
    return code


def export_class(cls, *, vba_class_name: str = None,
                 factory_excel_name: str = None, workbook=None,
                 register: bool = True, members: list = None,
                 overwrite: bool = True) -> str:
    """
    Register a constructor for *cls* with xlOil and write a natural VBA class
    module wrapping its members.

    Parameters
    ----------
    cls:
        The python class to expose.
    vba_class_name:
        VBA class-module name.  Defaults to ``cls.__name__``.
    factory_excel_name:
        xlOil name for the constructor UDF.  Defaults to ``cls.__name__ + 'New'``.
    workbook:
        Target workbook (see :func:`export_function`).
    register:
        If True (default), register the constructor factory with xlOil.
    members:
        Optional explicit list of member names to expose.
    overwrite:
        If True, replace an existing class module of the same name.

    Returns
    -------
    str
        The generated VBA source.
    """
    vba_class_name = vba_class_name or cls.__name__
    factory_excel_name = factory_excel_name or (cls.__name__ + "New")

    if register:
        _register(_make_factory(cls), factory_excel_name)

    code = class_wrapper_code(cls, factory_excel_name, vba_class_name, members)

    comp = _ensure_component(
        _get_vbproject(_workbook_com(workbook)),
        vba_class_name, _VBEXT_CT_CLASS_MODULE)
    _write_code(comp, code, overwrite=overwrite)
    return code


def export(*objects, module: str = "xlOilPy", workbook=None,
           register: bool = True):
    """
    Export a mixture of functions and classes.

    Functions are written into the shared standard *module* (appended in call
    order); each class gets its own class module.  Returns a dict mapping each
    object to its generated VBA source.
    """
    result = {}
    first_function = True
    for obj in objects:
        if inspect.isclass(obj):
            result[obj] = export_class(
                obj, workbook=workbook, register=register)
        else:
            # Overwrite on the first function so re-runs don't accumulate stale
            # copies, then append the rest into the same module.
            result[obj] = export_function(
                obj, module=module, workbook=workbook, register=register,
                overwrite=first_function)
            first_function = False
    return result


def export_module(py_module, *, module: str = "xlOilPy", workbook=None,
                  register: bool = True, include_private: bool = False):
    """
    Export all public functions and classes defined in a python module.

    Only objects whose ``__module__`` matches *py_module* are considered, so
    imported names are ignored.  Underscore-prefixed names are skipped unless
    *include_private* is True.
    """
    targets = []
    module_name = getattr(py_module, "__name__", None)
    for name in dir(py_module):
        if name.startswith("_") and not include_private:
            continue
        obj = getattr(py_module, name)
        if not (inspect.isclass(obj) or inspect.isfunction(obj)):
            continue
        if module_name is not None and getattr(obj, "__module__", None) != module_name:
            continue
        targets.append(obj)
    return export(*targets, module=module, workbook=workbook, register=register)

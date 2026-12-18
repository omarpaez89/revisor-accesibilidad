"""Comprobaciones de que un PDF etiquetado es coherente (PDF/UA, a nivel de estructura)."""

from __future__ import annotations

import io

import pikepdf


def problemas_estructura(datos: bytes) -> list[str]:
    """Cada MCID del contenido debe estar en el ParentTree apuntando al elemento que lo contiene, y viceversa."""
    problemas = []
    pdf = pikepdf.open(io.BytesIO(datos))
    raiz = pdf.Root.get("/StructTreeRoot")
    if raiz is None:
        return ["sin StructTreeRoot"]
    nums = {}
    pt = raiz.get("/ParentTree")
    pila = [pt]
    while pila:
        n = pila.pop()
        if isinstance(n, pikepdf.Dictionary):
            arr = n.get("/Nums")
            if arr is not None:
                for i in range(0, len(arr), 2):
                    nums[int(arr[i])] = arr[i + 1]
            pila.extend(list(n.get("/Kids", [])))
    for i, pagina in enumerate(pdf.pages):
        mcids = []
        profundidad = 0
        for ins in pikepdf.parse_content_stream(pagina):
            op = str(ins.operator)
            if op in ("BMC", "BDC"):
                profundidad += 1
                if op == "BDC" and isinstance(ins.operands[1], pikepdf.Dictionary) and "/MCID" in ins.operands[1]:
                    mcids.append(int(ins.operands[1].MCID))
            elif op == "EMC":
                profundidad -= 1
                if profundidad < 0:
                    problemas.append(f"página {i + 1}: EMC sin BMC/BDC")
        if profundidad != 0:
            problemas.append(f"página {i + 1}: contenido marcado sin cerrar")
        if len(set(mcids)) != len(mcids):
            problemas.append(f"página {i + 1}: MCID repetidos")
        if not mcids:
            continue
        clave = pagina.obj.get("/StructParents")
        arr = nums.get(int(clave)) if clave is not None else None
        if arr is None:
            problemas.append(f"página {i + 1}: sin entrada en ParentTree")
            continue
        for m in mcids:
            if m >= len(arr) or not isinstance(arr[m], pikepdf.Dictionary):
                problemas.append(f"página {i + 1}: MCID {m} sin elemento en ParentTree")
                continue
            el = arr[m]
            kids = el.get("/K")
            kids = list(kids) if isinstance(kids, pikepdf.Array) else [kids]
            ok = any((isinstance(k, int) and k == m) or (isinstance(k, pikepdf.Dictionary) and int(k.get("/MCID", -1)) == m) for k in kids)
            if not ok:
                problemas.append(f"página {i + 1}: el ParentTree del MCID {m} apunta a un elemento que no lo contiene")
    return problemas

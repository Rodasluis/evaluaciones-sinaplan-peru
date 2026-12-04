"""Copia con control de cambios en capas: los cambios que propuso el revisor conservan su autor y su fecha, y los del
equipo evaluador se marcan encima, a nombre de quien se indique al comparar.

Word no lo resuelve solo: «Comparar» trata los cambios pendientes como aceptados y pierde a su autor, y «Combinar» los
conserva, pero no registra que el equipo rechazó una propuesta (al aceptar todo no se obtiene la versión final). Por
eso el flujo tiene tres pasos:
  1. `aceptar`: acepta en el XML los cambios de texto del revisado (y los de formato, que no se comparan). El resultado
     (A0) es el texto que quedaría si se aceptara todo lo que propuso el revisor;
  2. `comparar_word.ps1 -Revisado A0 -Final <final> -Autor "<quien firma>"`: Word marca, a ese nombre, lo que cambió el
     equipo frente a A0 y responde los comentarios;
  3. `inyectar`: vuelve a poner en la copia comparada cada cambio de texto del revisor, con su autor y su fecha, en la
     posición que le corresponde. Una inserción del revisor que el equipo no adoptó queda como inserción del revisor
     eliminada por el equipo; una eliminación del revisor, como texto eliminado por el revisor; las filas de tabla que
     eliminó el revisor se reinsertan como filas eliminadas; una marca de párrafo eliminada parte el párrafo.
Al aceptar todo, la copia da la versión final; al rechazar todo, el texto que se envió a revisión. `inyectar` lo
comprueba e informa los cambios que no pudo ubicar (por ejemplo, los de notas al pie que el revisor eliminó).

Los cambios de formato del revisor no se reinyectan: el formato de la versión final es otro.

Uso (desde la raíz del repositorio):
    uv run python src/nucleo/capas_revisiones.py aceptar <revisado.docx> <A0.docx>
    uv run python src/nucleo/capas_revisiones.py inyectar <revisado.docx> <comparado.docx> <salida.docx>
"""
import copy
import difflib
import re
import sys
import zipfile
from collections import Counter

from lxml import etree

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_ESPACIO = "{http://www.w3.org/XML/1998/namespace}space"
FORMATO = ("rPrChange", "pPrChange", "sectPrChange", "tblPrChange", "tblPrExChange", "trPrChange", "tcPrChange",
           "tblGridChange", "numberingChange")
HISTORIAS = ("word/document.xml", "word/footnotes.xml")
CONTENEDORES = ("ins", "del")   # envolturas de revisión de nivel de run
# marcadores de los elementos que no son texto (se comparan como un carácter)
NOTA, DIBUJO, SIMBOLO, NOTA_FIN, REF_NOTA = "", "", "", "", ""
SALTO_LINEA, PARRAFO = "\v", "\n"


def q(tag):
    return "{%s}%s" % (W, tag)


def nombre(e):
    return etree.QName(e).localname if isinstance(e.tag, str) else ""


# ------------------------------------------------------------------------------------------------ 1. aceptar
ANCLAS = ("commentRangeStart", "commentRangeEnd", "bookmarkStart", "bookmarkEnd")


def _rescatar_anclas(e, destino):
    """Antes de quitar el contenido eliminado `e`, deja delante de `destino` sus marcas de comentario y de marcador, para
    que los comentarios anclados en texto eliminado no se pierdan."""
    for m in list(e.iter(*[q(a) for a in ANCLAS])):
        destino.addprevious(m)
    for ref in list(e.iter(q("commentReference"))):
        r = etree.Element(q("r"))
        r.append(ref)
        destino.addprevious(r)


def _aceptar_parte(raiz, conteo):
    for tag in FORMATO:
        for e in list(raiz.iter(q(tag))):
            e.getparent().remove(e)
            conteo["formato"] += 1
    # filas eliminadas: se quitan (sus anclas pasan al primer párrafo de la fila siguiente o de la anterior);
    # filas insertadas: se quita la marca
    for tr in list(raiz.iter(q("tr"))):
        trpr = tr.find(q("trPr"))
        if trpr is None:
            continue
        if trpr.find(q("del")) is not None:
            vecina = tr.getnext() if tr.getnext() is not None else tr.getprevious()
            p = next(vecina.iter(q("p")), None) if vecina is not None else None
            if p is not None:
                destino = next((h for h in p if h.tag != q("pPr")), None)
                if destino is None:
                    destino = etree.SubElement(p, q("r"))
                _rescatar_anclas(tr, destino)
            tr.getparent().remove(tr)
            conteo["filas eliminadas"] += 1
        for m in trpr.findall(q("ins")):
            trpr.remove(m)
    # contenido eliminado fuera (con sus anclas rescatadas); contenido insertado, sin envoltura
    for e in list(raiz.iter(q("del"), q("moveFrom"))):
        padre = e.getparent()
        if padre is not None and nombre(padre) not in ("rPr", "trPr"):
            _rescatar_anclas(e, e)
            padre.remove(e)
            conteo["eliminaciones"] += 1
    for e in list(raiz.iter(q("ins"), q("moveTo"))):
        padre = e.getparent()
        if padre is None:
            continue
        if nombre(padre) == "rPr":
            padre.remove(e)
            continue
        i = padre.index(e)
        for hijo in list(e):
            padre.insert(i, hijo)
            i += 1
        padre.remove(e)
        conteo["inserciones"] += 1
    # marcas de párrafo eliminadas: el párrafo se une al siguiente, que conserva sus propiedades (como en Word)
    for p in list(raiz.iter(q("p"))):
        rpr = p.find(q("pPr") + "/" + q("rPr"))
        marca = rpr.find(q("del")) if rpr is not None else None
        if marca is None:
            continue
        rpr.remove(marca)
        sig = p.getnext()
        if sig is not None and sig.tag == q("p"):
            ppr_sig = sig.find(q("pPr"))
            pos = 0 if ppr_sig is None else 1
            for hijo in [h for h in p if h.tag != q("pPr")]:
                sig.insert(pos, hijo)
                pos += 1
            p.getparent().remove(p)
            conteo["párrafos unidos"] += 1


def aceptar(entrada, salida):
    conteo = Counter()
    with zipfile.ZipFile(entrada) as zin, zipfile.ZipFile(salida, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            datos = zin.read(item.filename)
            if re.match(r"word/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$", item.filename):
                raiz = etree.fromstring(datos)
                _aceptar_parte(raiz, conteo)
                datos = etree.tostring(raiz, xml_declaration=True, encoding="UTF-8", standalone=True)
            zout.writestr(item, datos)
    return conteo


# ------------------------------------------------------------------------------------------------ 2. texto con posiciones
def _parrafo_de(e):
    while e is not None and e.tag != q("p"):
        e = e.getparent()
    return e


def _revision(r, p):
    """Envoltura de revisión de un run hasta su párrafo: (tipo, elemento) del más externo, o (None, None)."""
    salida = (None, None)
    e = r.getparent()
    while e is not None and e is not p:
        if e.tag in (q("ins"), q("del"), q("moveTo"), q("moveFrom")):
            salida = ("ins" if e.tag in (q("ins"), q("moveTo")) else "del", e)
        e = e.getparent()
    return salida


def _fila_eliminada(e):
    while e is not None:
        if e.tag == q("tr"):
            trpr = e.find(q("trPr"))
            return trpr is not None and trpr.find(q("del")) is not None
        e = e.getparent()
    return False


def _atomos(r):
    """Caracteres de un run: (carácter, hijo, desplazamiento dentro del texto del hijo)."""
    for h in r:
        n = nombre(h)
        if n in ("t", "delText"):
            for k, c in enumerate(h.text or ""):
                yield c, h, k
        elif n == "tab":
            yield "\t", h, 0
        elif n in ("br", "cr"):
            if h.get(q("type")) in (None, "textWrapping"):
                yield SALTO_LINEA, h, 0
        elif n == "noBreakHyphen":
            yield "-", h, 0
        elif n == "sym":
            yield SIMBOLO, h, 0
        elif n == "footnoteReference":
            yield NOTA, h, 0
        elif n == "endnoteReference":
            yield NOTA_FIN, h, 0
        elif n == "footnoteRef":
            yield REF_NOTA, h, 0
        elif n in ("drawing", "pict", "object"):
            yield DIBUJO, h, 0


def indexar(raiz, vista):
    """Texto de una historia con la posición de cada carácter.

    vista «aceptada» (revisado): texto normal e insertado, sin lo eliminado ni las filas eliminadas;
    vista «base» (comparado): texto normal y eliminado por el equipo, sin lo que el equipo insertó.
    Devuelve (texto, posiciones, revisiones); cada posición es ("run", r, hijo, k) o ("marca", p); revisiones, solo en
    la vista aceptada: una lista de (tipo, autor, fecha, inicio, fin o texto, contexto) en orden."""
    texto, pos, revs = [], [], []
    for p in raiz.iter(q("p")):
        for r in p.iter(q("r")):
            if _parrafo_de(r) is not p:
                continue
            tipo, env = _revision(r, p)
            if vista == "base" and tipo == "ins":
                continue
            fila_del = vista == "aceptada" and _fila_eliminada(p)
            for c, h, k in _atomos(r):
                if vista == "aceptada" and (tipo == "del" or fila_del):
                    if not fila_del:
                        revs.append(("del", env.get(q("author")), env.get(q("date")), len(texto), c))
                    continue
                if vista == "aceptada" and tipo == "ins":
                    revs.append(("ins", env.get(q("author")), env.get(q("date")), len(texto), c))
                texto.append(c)
                pos.append(("run", r, h, k))
        rpr = p.find(q("pPr") + "/" + q("rPr"))
        m_ins = rpr.find(q("ins")) if rpr is not None else None
        m_del = rpr.find(q("del")) if rpr is not None else None
        if vista == "base" and m_ins is not None:
            continue
        if vista == "aceptada" and (m_del is not None or _fila_eliminada(p)):
            if m_del is not None and not _fila_eliminada(p):
                revs.append(("del", m_del.get(q("author")), m_del.get(q("date")), len(texto), PARRAFO))
            continue
        if vista == "aceptada" and m_ins is not None:
            revs.append(("ins", m_ins.get(q("author")), m_ins.get(q("date")), len(texto), PARRAFO))
        texto.append(PARRAFO)
        pos.append(("marca", p))
    return "".join(texto), pos, _agrupar(revs)


def _agrupar(revs):
    """Une los caracteres contiguos de una misma revisión: inserciones como (inicio, fin) y eliminaciones como el texto
    eliminado en un punto."""
    salida = []
    for tipo, autor, fecha, i, c in revs:
        if salida:
            t0, a0, f0, i0, dato = salida[-1]
            if t0 == tipo == "ins" and (a0, f0) == (autor, fecha) and dato == i:
                salida[-1] = (t0, a0, f0, i0, i + 1)
                continue
            if t0 == tipo == "del" and (a0, f0) == (autor, fecha) and i0 == i:
                salida[-1] = (t0, a0, f0, i0, dato + c)
                continue
        salida.append((tipo, autor, fecha, i, i + 1 if tipo == "ins" else c))
    return salida


def alinear(x, y):
    """Correspondencia de posiciones de x en y (párrafo por párrafo y, en los párrafos distintos, carácter por
    carácter). Devuelve una lista: para cada posición de x, la de y o None."""
    mapa = [None] * (len(x) + 1)
    xp, yp = x.split(PARRAFO), y.split(PARRAFO)
    xi = [0]
    for s in xp:
        xi.append(xi[-1] + len(s) + 1)
    yi = [0]
    for s in yp:
        yi.append(yi[-1] + len(s) + 1)
    sm = difflib.SequenceMatcher(None, xp, yp, autojunk=False)
    for op, a0, a1, b0, b1 in sm.get_opcodes():
        if op == "equal":
            for k in range(a1 - a0):
                for j in range(len(xp[a0 + k]) + 1):
                    mapa[xi[a0 + k] + j] = yi[b0 + k] + j
        elif op == "replace":
            xs, ys = PARRAFO.join(xp[a0:a1]), PARRAFO.join(yp[b0:b1])
            m2 = difflib.SequenceMatcher(None, xs, ys, autojunk=False)
            for a, b, n in m2.get_matching_blocks():
                for j in range(n):
                    mapa[xi[a0] + a + j] = yi[b0] + b + j
    mapa[len(x)] = len(y)
    return mapa


# ------------------------------------------------------------------------------------------------ 3. inyectar
class Inyector:
    def __init__(self, raiz, pos, siguiente_id):
        self.raiz, self.pos, self.id = raiz, pos, siguiente_id
        # autores de las revisiones que ya trae la copia comparada (las del equipo)
        self.equipo = {e.get(q("author")) for e in raiz.iter(q("ins"), q("del"))}

    def _nuevo_id(self):
        self.id += 1
        return str(self.id)

    def _envoltura(self, tipo, autor, fecha):
        e = etree.Element(q(tipo))
        e.set(q("id"), self._nuevo_id())
        e.set(q("author"), autor)
        if fecha:
            e.set(q("date"), fecha)
        return e

    def _partir_run(self, r, h, k):
        """Parte el run r para que el carácter (h, k) empiece un run nuevo; devuelve ese run. El run original conserva
        lo anterior (las posiciones anteriores siguen válidas)."""
        hijos = [x for x in r if x.tag != q("rPr")]
        i = hijos.index(h)
        if i == 0 and k == 0:
            return r
        nuevo = etree.Element(q("r"))
        rpr = r.find(q("rPr"))
        if rpr is not None:
            nuevo.append(copy.deepcopy(rpr))
        if k > 0:
            resto = etree.SubElement(nuevo, h.tag)
            resto.set(XML_ESPACIO, "preserve")
            resto.text = h.text[k:]
            h.text = h.text[:k]
            h.set(XML_ESPACIO, "preserve")
            mover = hijos[i + 1:]
        else:
            mover = hijos[i:]
        for x in mover:
            nuevo.append(x)
        r.addnext(nuevo)
        # los caracteres movidos apuntan ahora al run nuevo
        return nuevo

    def _reubicar(self, desde, r_viejo, r_nuevo, h, k):
        """Actualiza las posiciones posteriores a un corte de run."""
        for j in range(desde, len(self.pos)):
            p = self.pos[j]
            if p[0] != "run" or p[1] is not r_viejo:
                if p[0] == "run" and p[1] is not r_viejo:
                    break
                continue
            _, _, hh, kk = p
            if hh is h and k > 0:
                if kk >= k:
                    nuevo_t = next(x for x in r_nuevo if x.tag == h.tag)
                    self.pos[j] = ("run", r_nuevo, nuevo_t, kk - k)
            else:
                self.pos[j] = ("run", r_nuevo, hh, kk)

    def run_desde(self, y):
        """Run que empieza en el carácter y (partiendo el run si hace falta)."""
        _, r, h, k = self.pos[y]
        nuevo = self._partir_run(r, h, k)
        if nuevo is not r:
            self._reubicar(y, r, nuevo, h, k)
        return nuevo

    def _partir_contenedor(self, cont, desde):
        """Parte una envoltura (ins o del) para que `desde` y lo que le sigue queden en una copia nueva."""
        if desde is cont[0]:
            return cont
        copia = etree.Element(cont.tag, attrib=dict(cont.attrib))
        copia.set(q("id"), self._nuevo_id())
        hermanos = list(cont)
        for x in hermanos[hermanos.index(desde):]:
            copia.append(x)
        cont.addnext(copia)
        return copia

    def _tope(self, r):
        """Sube por las envolturas de revisión partiéndolas, para que r quede al comienzo de su envoltura más externa;
        devuelve el elemento de nivel de párrafo que empieza en r."""
        e = r
        while e.getparent().tag in (q("ins"), q("del")):
            e = self._partir_contenedor(e.getparent(), e)
        return e

    def insertar_antes(self, y, elemento):
        if self.pos[y][0] == "marca":
            p = self.pos[y][1]
            p.append(elemento)   # al final del párrafo, antes de su marca
            return
        r = self.run_desde(y)
        tope = self._tope(r)
        # lo eliminado por el revisor va antes de lo que el equipo insertó en el mismo punto
        while tope.getprevious() is not None and tope.getprevious().tag == q("ins")                 and tope.getprevious().get(q("author")) in self.equipo:
            tope = tope.getprevious()
        tope.addprevious(elemento)

    def eliminado(self, texto, autor, fecha, modelo_rpr):
        d = self._envoltura("del", autor, fecha)
        r = etree.SubElement(d, q("r"))
        if modelo_rpr is not None:
            r.append(copy.deepcopy(modelo_rpr))
        for trozo in re.split(f"([\t{SALTO_LINEA}])", texto):
            if trozo == "\t":
                etree.SubElement(r, q("tab"))
            elif trozo == SALTO_LINEA:
                etree.SubElement(r, q("br"))
            elif trozo:
                t = etree.SubElement(r, q("delText"))
                t.set(XML_ESPACIO, "preserve")
                t.text = trozo
        return d

    def _rpr_cerca(self, y):
        for j in (y, y - 1):
            if 0 <= j < len(self.pos) and self.pos[j][0] == "run":
                return self.pos[j][1].find(q("rPr"))
        return None

    def partir_parrafo(self, y, autor, fecha):
        """Parte el párrafo antes del carácter y; la primera parte lleva la marca de párrafo eliminada."""
        if self.pos[y][0] == "marca":
            p = self.pos[y][1]
            primero = []
        else:
            r = self.run_desde(y)
            tope = self._tope(r)
            p = _parrafo_de(tope)
            while tope.getparent() is not p:   # dentro de un hipervínculo u otro contenedor: se parte antes de él
                tope = tope.getparent()
            hijos = list(p)
            primero = [x for x in hijos[:hijos.index(tope)] if x.tag != q("pPr")]
        nuevo = etree.Element(q("p"))
        ppr = p.find(q("pPr"))
        ppr_n = copy.deepcopy(ppr) if ppr is not None else etree.Element(q("pPr"))
        for s in ppr_n.findall(q("sectPr")):
            ppr_n.remove(s)
        nuevo.append(ppr_n)
        rpr = ppr_n.find(q("rPr"))
        if rpr is None:
            rpr = etree.SubElement(ppr_n, q("rPr"))
        rpr.insert(0, self._envoltura("del", autor, fecha))
        for x in primero:
            nuevo.append(x)
        p.addprevious(nuevo)
        return nuevo

    def marcar_insercion(self, y0, y1, autor, fecha):
        """Envuelve en una inserción del revisor los caracteres [y0, y1) (de atrás hacia adelante)."""
        y = y1
        while y > y0:
            y -= 1
            if self.pos[y][0] == "marca":
                p = self.pos[y][1]
                ppr = p.find(q("pPr"))
                if ppr is None:
                    ppr = etree.Element(q("pPr"))
                    p.insert(0, ppr)
                rpr = ppr.find(q("rPr"))
                if rpr is None:
                    rpr = etree.SubElement(ppr, q("rPr"))
                rpr.insert(0, self._envoltura("ins", autor, fecha))
                continue
            # primer carácter del mismo run dentro del tramo
            r = self.pos[y][1]
            z = y
            while z > y0 and self.pos[z - 1][0] == "run" and self.pos[z - 1][1] is r:
                z -= 1
            fin = y + 1
            if fin < len(self.pos) and self.pos[fin][0] == "run" and self.pos[fin][1] is r:
                self.run_desde(fin)   # lo que sigue al tramo queda en otro run
            pieza = self.run_desde(z)
            padre = pieza.getparent()
            if padre.tag == q("del"):   # eliminado por el equipo: inserción del revisor > eliminación > run
                d = self._partir_contenedor(padre, pieza)
                if pieza.getnext() is not None:
                    self._partir_contenedor(d, pieza.getnext())
                envoltura = self._envoltura("ins", autor, fecha)
                d.addprevious(envoltura)
                envoltura.append(d)
            elif padre.tag == q("ins"):
                pass   # ya está dentro de una inserción (no ocurre: la vista base no tiene inserciones del equipo)
            else:
                envoltura = self._envoltura("ins", autor, fecha)
                pieza.addprevious(envoltura)
                envoltura.append(pieza)
            y = z


def _max_id(*raices):
    ids = [int(v) for raiz in raices for e in raiz.iter() if isinstance(e.tag, str)
           for v in [e.get(q("id"))] if v and v.lstrip("-").isdigit()]
    return max(ids + [0])


def _vista(raiz, aceptar_todo):
    """Texto de la historia con todo aceptado o todo rechazado (para comprobar)."""
    partes = []
    for p in raiz.iter(q("p")):
        fila_del = _fila_eliminada(p)
        fila_ins = False
        e = p
        while e is not None and e.tag != q("tr"):
            e = e.getparent()
        if e is not None:
            trpr = e.find(q("trPr"))
            fila_ins = trpr is not None and trpr.find(q("ins")) is not None
        if (aceptar_todo and fila_del) or (not aceptar_todo and fila_ins):
            continue
        for r in p.iter(q("r")):
            if _parrafo_de(r) is not p:
                continue
            dentro = set()
            x = r.getparent()
            while x is not None and x is not p:
                if x.tag in (q("ins"), q("del")):
                    dentro.add(nombre(x))
                x = x.getparent()
            if (aceptar_todo and "del" in dentro) or (not aceptar_todo and "ins" in dentro):
                continue
            partes.extend(c for c, _, _ in _atomos(r))
        rpr = p.find(q("pPr") + "/" + q("rPr"))
        marca = {nombre(m) for m in rpr if nombre(m) in ("ins", "del")} if rpr is not None else set()
        if (aceptar_todo and "del" in marca) or (not aceptar_todo and "ins" in marca):
            continue
        partes.append(PARRAFO)
    return "".join(partes)


def _filas_eliminadas(raiz_d, x_pos_d, mapa, pos_c, iny, informe):
    """Reinserta en la copia las filas que el revisor eliminó, como filas eliminadas, delante de la fila que las sigue."""
    marca_de = {id(p[1]): j for j, p in enumerate(x_pos_d) if p[0] == "marca"}
    for tr in list(raiz_d.iter(q("tr"))):
        trpr = tr.find(q("trPr"))
        if trpr is None or trpr.find(q("del")) is None:
            continue
        sig = tr.getnext()
        while sig is not None and (sig.tag != q("tr") or _fila_eliminada(sig)):
            sig = sig.getnext()
        destino = None
        if sig is not None:
            p0 = next(sig.iter(q("p")), None)
            # primera posición de esa fila en la vista aceptada: la marca del primer párrafo menos su texto
            j = marca_de.get(id(p0))
            if j is not None:
                inicio = j - len("".join(c for r in p0.iter(q("r")) for c, _, _ in _atomos(r)))
                y = mapa[max(inicio, 0)]
                if y is not None and y < len(pos_c):
                    e = pos_c[y][1] if pos_c[y][0] == "marca" else pos_c[y][1]
                    while e is not None and e.tag != q("tr"):
                        e = e.getparent()
                    destino = e
        if destino is None:
            informe["filas eliminadas sin ubicar"] += 1
            continue
        copia = copy.deepcopy(tr)
        for m in list(copia.iter(q("commentRangeStart"), q("commentRangeEnd"), q("commentReference"),
                                 q("bookmarkStart"), q("bookmarkEnd"))):
            m.getparent().remove(m)
        for e in copia.iter(q("ins"), q("del")):
            e.set(q("id"), iny._nuevo_id())
        destino.addprevious(copia)
        informe["filas eliminadas reinsertadas"] += 1


def inyectar(revisado, comparado, salida):
    informe = Counter()
    zd, zc = zipfile.ZipFile(revisado), zipfile.ZipFile(comparado)
    partes = {n: zc.read(n) for n in zc.namelist()}
    raices_c = {h: etree.fromstring(partes[h]) for h in HISTORIAS if h in partes}
    siguiente = _max_id(*raices_c.values()) + 1000
    for historia in HISTORIAS:
        if historia not in partes or historia not in zd.namelist():
            continue
        raiz_d = etree.fromstring(zd.read(historia))
        for tag in FORMATO:
            for e in list(raiz_d.iter(q(tag))):
                e.getparent().remove(e)
        raiz_c = raices_c[historia]
        aceptada_antes = _vista(raiz_c, True)
        x, x_pos, revs = indexar(raiz_d, "aceptada")
        y, y_pos, _ = indexar(raiz_c, "base")
        mapa = alinear(x, y)
        iny = Inyector(raiz_c, y_pos, siguiente)
        # filas eliminadas primero: no mueven posiciones de caracteres de la vista base
        if historia == "word/document.xml":
            _filas_eliminadas(raiz_d, x_pos, mapa, y_pos, iny, informe)
        # operaciones de atrás hacia adelante; en un mismo punto, la eliminación queda antes que la inserción
        ops = []
        for tipo, autor, fecha, i, dato in revs:
            if tipo == "ins":
                ys = [mapa[k] for k in range(i, dato) if mapa[k] is not None]
                if not ys:
                    informe["inserciones sin ubicar"] += 1
                    continue
                informe["caracteres insertados sin ubicar"] += (dato - i) - len(ys)
                # tramos contiguos en la copia
                tramos, t0, prev = [], ys[0], ys[0]
                for v in ys[1:]:
                    if v != prev + 1:
                        tramos.append((t0, prev + 1))
                        t0 = v
                    prev = v
                tramos.append((t0, prev + 1))
                for a, b in tramos:
                    ops.append((a, 1, "ins", autor, fecha, b))
            else:
                yy = mapa[i] if i < len(mapa) else None
                if yy is None:
                    k = i - 1
                    while k >= 0 and mapa[k] is None:
                        k -= 1
                    yy = mapa[k] + 1 if k >= 0 else None
                if yy is None or yy >= len(y_pos):
                    informe["eliminaciones sin ubicar"] += 1
                    continue
                ops.append((yy, 0, "del", autor, fecha, dato))
        for yy, _, tipo, autor, fecha, dato in sorted(ops, key=lambda o: (o[0], o[1]), reverse=True):
            if tipo == "ins":
                iny.marcar_insercion(yy, dato, autor, fecha)
                informe["inserciones"] += 1
                continue
            texto = dato.replace(NOTA, "").replace(DIBUJO, "").replace(SIMBOLO, "").replace(REF_NOTA, "")
            trozos = texto.split(PARRAFO)
            modelo = iny._rpr_cerca(yy)
            # el último trozo va delante del carácter; cada marca eliminada parte el párrafo
            if trozos[-1]:
                iny.insertar_antes(yy, iny.eliminado(trozos[-1], autor, fecha, modelo))
            for trozo in reversed(trozos[:-1]):
                nuevo = iny.partir_parrafo(yy, autor, fecha)
                if trozo:
                    nuevo.append(iny.eliminado(trozo, autor, fecha, modelo))
                informe["marcas de párrafo eliminadas"] += 1
            informe["eliminaciones"] += 1
        siguiente = iny.id + 1
        # comprobaciones: aceptar todo da la versión final; rechazar todo, el texto revisado
        if _vista(raiz_c, True) != aceptada_antes:
            raise AssertionError(f"{historia}: la inyección cambió el texto aceptado")
        # párrafo por párrafo (la comparación carácter por carácter de todo el informe es demasiado lenta)
        rechazada = _vista(raiz_c, False).split(PARRAFO)
        original = _vista(raiz_d, False).split(PARRAFO)
        sm = difflib.SequenceMatcher(None, rechazada, original, autojunk=False)
        iguales = sum(len(original[b]) + 1 for a, b, n in sm.get_matching_blocks() for b in range(b, b + n))
        informe[f"{historia}: texto revisado reproducido al rechazar todo (%)"] = round(
            100 * iguales / max(1, sum(len(x) + 1 for x in original)), 2)
        informe[f"{historia}: párrafos del revisado que difieren al rechazar todo"] = len(original) - sum(
            n for _, _, n in sm.get_matching_blocks())
        partes[historia] = etree.tostring(raiz_c, xml_declaration=True, encoding="UTF-8", standalone=True)
    with zipfile.ZipFile(salida, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zc.infolist():
            zout.writestr(item, partes[item.filename])
    return informe


if __name__ == "__main__":
    if len(sys.argv) >= 4 and sys.argv[1] == "aceptar":
        c = aceptar(sys.argv[2], sys.argv[3])
    elif len(sys.argv) >= 5 and sys.argv[1] == "inyectar":
        c = inyectar(sys.argv[2], sys.argv[3], sys.argv[4])
    else:
        sys.exit(__doc__)
    for k, v in c.items():
        print(f"{k}: {v}")

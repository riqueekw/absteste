from collections import defaultdict
from io import BytesIO, StringIO
from math import floor
from pathlib import Path
from tempfile import TemporaryDirectory
from time import monotonic


import ezdxf
from ezdxf.path import make_path
import hashlib
import json
import math
import pandas as pd
import streamlit as st
from laser_browser import read_browser_profiles
from shapely import affinity
from shapely.geometry import LineString, Polygon
from shapely.ops import polygonize_full


def read_part(data, scale, layers):
    with TemporaryDirectory() as folder:
        path = Path(folder) / "part.dxf"
        path.write_bytes(data)
        doc = ezdxf.readfile(path)
    lines = []
    for entity in doc.modelspace():
        if layers and entity.dxf.layer not in layers:
            continue
        kind = entity.dxftype()
        if kind in {"TEXT", "MTEXT", "DIMENSION", "POINT"}:
            continue
        if kind not in {"LINE", "ARC", "CIRCLE", "SPLINE", "ELLIPSE", "POLYLINE", "LWPOLYLINE"}:
            raise ValueError(f"Entidade {kind} na camada {entity.dxf.layer}. Exporte apenas contornos 2D.")
        vertices = make_path(entity).flattening(0.05 / scale)
        lines.append(LineString([(round(v.x * scale, 4), round(v.y * scale, 4)) for v in vertices]))
    faces, cuts, dangling, invalid = polygonize_full(lines)
    if any(not group.is_empty for group in (cuts, dangling, invalid)):
        raise ValueError("Há linhas abertas, duplicadas ou inválidas nas camadas de corte.")
    rings = [Polygon(face.exterior) for face in faces.geoms]
    outer = [p for p in rings if not any(q.contains(p) for q in rings if q is not p)]
    if len(outer) != 1:
        raise ValueError("Use um DXF por modelo, com um único contorno externo fechado.")
    holes = [p for p in rings if p is not outer[0]]
    part = Polygon(outer[0].exterior.coords, [p.exterior.coords for p in holes])
    if not part.is_valid or part.area <= 0:
        raise ValueError("Contornos sobrepostos ou aninhados. Revise as camadas.")
    return part


def arrange(parts, width, height, margin, gap, step, angles, deadline):
    placed = []
    buckets = defaultdict(list)
    cell = max(10, min(width, height) / 15)
    def keys(bounds):
        x, y, u, v = bounds
        for i in range(floor((x-gap)/cell), floor((u+gap)/cell)+1):
            for j in range(floor((y-gap)/cell), floor((v+gap)/cell)+1):
                yield i, j
    for name, part, limit in parts:
        variants = []
        for angle in angles:
            rotated = affinity.rotate(part, angle, origin=(0, 0))
            x, y, u, v = rotated.bounds
            variants.append((affinity.translate(rotated, -x, -y), u-x, v-y))
        count = 0
        for row in range(1 + floor((height-2*margin)/step)):
            y = margin + row*step
            for col in range(1 + floor((width-2*margin)/step)):
                if monotonic() > deadline:
                    return placed, True
                x = margin + col*step
                for shape, w, h in variants:
                    if x+w > width-margin+1e-8 or y+h > height-margin+1e-8:
                        continue
                    cells = list(keys((x,y,x+w,y+h)))
                    nearby = {idx for key in cells for idx in buckets.get(key, ())}
                    candidate = affinity.translate(shape,x,y)
                    if any(candidate.distance(placed[i][1]) < gap-1e-9 or
                           candidate.relate_pattern(placed[i][1], "T********") for i in nearby):
                        continue
                    for key in cells:
                        buckets[key].append(len(placed))
                    placed.append((name,candidate))
                    count += 1
                    break
                if count >= limit:
                    break
            if count >= limit:
                break
    return placed, False


def search_layout(parts, width, height, margin, gap, step, angles, seconds):
    """Compare repeated row patterns and grid searches within one time budget."""
    start = monotonic()
    deadline = start + seconds
    best = []
    best_score = (0, 0)
    def keep(items):
        nonlocal best, best_score
        score = (sum(p.area for _, p in items), len(items))
        if score > best_score:
            best, best_score = list(items), score

    # For a single model, horizontal rows may alternate orientations and offset.
    # Find pitches by testing the actual polygons, including all nearby copies.
    if len(parts) == 1:
        name, part, quantity = parts[0]
        variants = []
        for angle in angles:
            shape = affinity.rotate(part, angle, origin=(0, 0))
            x,y,u,v = shape.bounds
            shape = affinity.translate(shape,-x,-y)
            if not any(shape.equals_exact(other,1e-7) for other in variants):
                variants.append(shape)
        pattern_end = start + seconds * .5
        def clear(candidate, others):
            return all(candidate.distance(other) >= gap and
                       (gap > 0 or not candidate.relate_pattern(other,"T********")) for other in others)
        def settle(shape, others, axis, maximum):
            # Keep a verified feasible upper bound throughout the bisection.
            lo, hi = 0., maximum
            def shifted(d):
                return affinity.translate(shape, d if axis==0 else 0, d if axis==1 else 0)
            if not clear(shifted(hi), others):
                hi += 1e-7
            if clear(shape, others):
                return 0.
            for _ in range(20):
                mid = (lo+hi)/2
                if clear(shifted(mid), others):
                    hi = mid
                else:
                    lo = mid
            return hi
        usable_w,usable_h = width-2*margin,height-2*margin
        for first in variants:
            for second in [first]+[p for p in variants if p is not first]:
                if monotonic() >= pattern_end:
                    break
                b = settle(second,[first],0,first.bounds[2]+gap)
                neighbor = affinity.translate(second,b,0)
                pitch = settle(first,[first,neighbor],0,max(first.bounds[2],neighbor.bounds[2])+gap)
                # Repeating a pair must also clear its second member and older pairs.
                pitch = max(pitch,first.bounds[2]+gap,second.bounds[2]+gap,
                            neighbor.bounds[2]+gap-b, b+1e-7)
                while monotonic()<pattern_end:
                    pair = [first,neighbor]
                    span = max(p.bounds[2] for p in pair)
                    older = [affinity.translate(p,-i*pitch,0) for i in range(1,2+int((span+gap)/pitch)) for p in pair]
                    if all(clear(p,older) for p in pair):
                        break
                    pitch += max(step,span*.02)
                if monotonic()>=pattern_end:
                    break
                for offset in (0.,pitch/4,pitch/2):
                    if monotonic()>=pattern_end:
                        break
                    row_h = max(first.bounds[3],second.bounds[3])
                    nearby = [affinity.translate(p,i*pitch,0) for i in range(-3,4) for p in pair]
                    dy = max(settle(affinity.translate(p,offset,0),nearby,1,row_h+gap) for p in pair)
                    # Adjacent rows alternate offset; verify both directions.
                    dy = max(dy, *(settle(affinity.translate(p,-offset,0),nearby,1,row_h+gap) for p in pair),
                             (row_h+gap)/2)
                    # Larger of two feasible shifts may collide again for concave parts.
                    if not all(clear(affinity.translate(p,dx,dy),nearby) for dx in (offset,-offset) for p in pair):
                        dy = row_h+gap
                    layout = []
                    for row in range(1+floor(usable_h/dy)):
                        y = row*dy
                        # Include the last piece of a pair straddling the left edge.
                        for col in range(-1,1+floor(usable_w/pitch)):
                            if monotonic()>=pattern_end or len(layout)>=quantity:
                                break
                            x = col*pitch + (offset if row%2 else 0)
                            for shape in pair:
                                l,_,r,t = shape.bounds
                                if len(layout)<quantity and x+l>=-1e-9 and x+r<=usable_w+1e-9 and y+t<=usable_h+1e-9:
                                    layout.append((name,affinity.translate(shape,margin+x,margin+y)))
                        if monotonic()>=pattern_end or len(layout)>=quantity:
                            break
                    keep(layout)
                    if len(best)>=quantity:
                        return best,False
    # Try several model orders and orientation priorities, retaining the best sheet.
    trials = [(parts,angles),(parts,list(reversed(angles))),
              (sorted(parts,key=lambda item:item[1].length,reverse=True),angles),
              (list(reversed(parts)),list(reversed(angles)))]
    for index,(order,rotations) in enumerate(trials):
        now = monotonic()
        if now >= deadline:
            break
        stop = deadline if index==len(trials)-1 else now+(deadline-now)/(2 if index==0 else len(trials)-index)
        result,timed = arrange(order,width,height,margin,gap,step,rotations,stop)
        keep(result)
        if len(best)==sum(q for _,_,q in parts):
            return best,False
    return best,monotonic()>=deadline


PROFILES = [
    ('12 kW', 'Aço carbono', 1.2, 'Ar', '1.5 ou 2.0 S', 'CC-1,20mm-1.5 ou 2.0 S-Air'),
    ('12 kW', 'Aço carbono', 1.5, 'Ar', '2.0S', 'CC-1,5mm-2.0S-Air'),
    ('12 kW', 'Aço carbono', 12.0, 'Oxigênio', '1.2E', 'CC-12mm-1.2E-O2'),
    ('12 kW', 'Aço carbono', 17.0, 'Oxigênio', '1.4E', 'CC-17mm-1.4E-O2'),
    ('12 kW', 'Aço carbono', 1.0, 'Ar', '1.5S', 'CC-1mm-1.5S-Air'),
    ('12 kW', 'Aço carbono', 2.5, 'Ar', '2.0S', 'CC-2,5mm-2.0S-Air'),
    ('12 kW', 'Aço carbono', 2.0, 'Ar', '2.0S', 'CC-2mm-2.0S-Air'),
    ('12 kW', 'Aço carbono', 3.75, 'Ar', '2,5S', 'CC-3,75mm-2,5S-AR'),
    ('12 kW', 'Aço carbono', 30.0, 'Oxigênio', '1.7SP', 'CC-30mm-1.7SP-O2'),
    ('12 kW', 'Aço carbono', 3.0, 'Ar', '2.0S', 'CC-3mm-2.0S-Air'),
    ('12 kW', 'Aço carbono', 4.25, 'Oxigênio', '1.2E', 'CC-4,25mm-1.2E-O2'),
    ('12 kW', 'Aço carbono', 4.75, 'Oxigênio', '1.2E', 'CC-4,75mm-1.2E-O2'),
    ('12 kW', 'Aço carbono', 4.75, 'Ar', '3.0S', 'CC-4,75mm-3.0S-AIR'),
    ('12 kW', 'Aço carbono', 4.0, 'Ar', '2.5S', 'CC-4mm-2.5S-Air'),
    ('12 kW', 'Aço carbono', 5.0, 'Ar', '2.5S', 'CC-5mm-2.5S-Air'),
    ('12 kW', 'Aço carbono', 6.0, 'Oxigênio', '1.2E', 'CC-6mm-1.2E-O2'),
    ('12 kW', 'Aço carbono', 6.0, 'Ar', '3.0S', 'CC-6mm-3.0S-Air'),
    ('12 kW', 'Aço carbono', 8.0, 'Oxigênio', '1.2E', 'CC-8mm-1.2E-O2'),
    ('12 kW', 'Aço carbono', 8.0, 'Ar', '3.0S', 'CC-8mm-3.0S-Air'),
    ('12 kW', 'Galvanizado', 2.0, 'Ar', '2.0S', 'GALVANIZADO-2mm-2.0S-Air'),
    ('3 kW', 'Galvanizado', 1.0, '', 'S2.0', '1,00mm GALVANIZADO S2.0'),
    ('3 kW', 'Aço carbono', 3.0, 'Nitrogênio', 'S2.0', 'aco carbono 3mm nitrogenio-bico-S2.0'),
    ('3 kW', 'Aço carbono', 1.2, '', 'S2.0', 'aco corbono 1,20MM BICO S2.0'),
    ('3 kW', 'Aço carbono', 1.5, '', 'S2.0', 'aco corbono 1,50MM BICO S2.0'),
    ('3 kW', 'Aço carbono', 1.9, '', 'S2.0', 'aco corbono 1,90MM BICO S2.0'),
    ('3 kW', 'Aço carbono', 2.25, '', 'S2.0', 'aco corbono 2,25mm S2.0'),
    ('3 kW', 'Aço carbono', 2.5, '', 'S2.0', 'aco corbono 2,50mm S2.0'),
    ('3 kW', 'Aço carbono', 2.0, '', 'S2.0', 'aco corbono 2mm S2.0'),
    ('3 kW', 'Aço carbono', 12.7, '', '', 'Carbono 12.7mm'),
    ('3 kW', 'Aço carbono', 3.75, '', '', 'carbono 3,75mm'),
    ('3 kW', 'Aço carbono', 3.0, 'Oxigênio', 'D1.2', 'carbono 3mm oxigenio bicoD1.2'),
    ('3 kW', 'Aço carbono', 5.0, '', '', 'Carbono 5.0mm'),
    ('3 kW', 'Aço carbono', 6.35, '', '', 'Carbono 6.35mm'),
    ('3 kW', 'Aço carbono', 8.0, '', '', 'Carbono 8.0mm'),
    ('3 kW', 'Aço carbono', 9.5, '', '', 'Carbono 9.5mm'),
    ('3 kW', 'Aço carbono', 1.0, '', 'S2.0', 'Carbono1,0mm-bico-S2.0'),
    ('3 kW', 'Galvanizado', 1.25, '', 'S2.0', 'galvanizado 1,25mm bBICOS2.0'),
    ('3 kW', 'Galvanizado', 1.5, '', 'S2.0', 'galvanizado 1,50mm bBICOS2.0'),
    ('3 kW', 'Galvanizado', 2.0, '', 'S2.0', 'galvanizado 2mm BICO S2.0'),
]
st.set_page_config(page_title="Nesting laser", layout="wide")
st.title("Nesting laser")
st.subheader("Perfil de corte")
a,b,c = st.columns(3)
machine = a.radio("Laser", ["3 kW","12 kW"], horizontal=True)
rows = [r for r in PROFILES if r[0] == machine]
material = b.selectbox("Material", sorted({r[1] for r in rows}))
rows = [r for r in rows if r[1] == material]
thickness = c.selectbox("Espessura", sorted({r[2] for r in rows}),
                        format_func=lambda x: f"{x:g} mm".replace(".", ","))
variants = [r for r in rows if r[2] == thickness]
profile = variants[0] if len(variants)==1 else st.radio(
    "Variante de corte", variants, format_func=lambda r: f"{r[3]} · {r[4]}".strip(" ·"), horizontal=True)
profile_id = machine + "/" + profile[5]
st.caption(" · ".join(filter(None,[profile[5]+".fsm",profile[3],"Bico "+profile[4] if profile[4] else ""])))

catalog = st.session_state.setdefault("laser_profiles", {})
remembered = read_browser_profiles(dict(catalog))
if isinstance(remembered,dict):
    for name, values in remembered.items():
        if (isinstance(values,list) and len(values)==2 and
            all(type(v) in (float,int) and math.isfinite(v) for v in values) and values[0]>0 and values[1]>=0):
            catalog.setdefault(name,values)
if remembered == "blocked":
    st.caption("Armazenamento local indisponível. Os tempos continuam disponíveis nesta sessão. Exporte o JSON para guardá-los.")
with st.expander("Biblioteca de tempos do CypCut"):
    st.caption("Os valores ficam salvos neste navegador. Use o JSON para transferir o cadastro a outro computador.")
    imported = st.file_uploader("Importar cadastro JSON",type="json")
    if imported and st.button("Aplicar cadastro"):
        try:
            data = json.loads(imported.getvalue())
            known = {r[0]+"/"+r[5] for r in PROFILES}
            if not isinstance(data,dict) or any(
                k not in known or not isinstance(v,list) or len(v)!=2 or
                any(type(x) not in (int,float) or not math.isfinite(x) for x in v) or
                v[0]<=0 or v[1]<0 for k,v in data.items()):
                raise ValueError
            catalog.update(data)
            for k in data:
                for prefix in ("speed_", "pierce_"):
                    st.session_state.pop(prefix+k,None)
            st.rerun()
        except (TypeError, ValueError, OverflowError):
            st.error("Cadastro inválido. Use um JSON exportado nesta tela.")
    saved = catalog.get(profile_id,[None,None])
    a,b = st.columns(2)
    if saved[0] is not None:
        for prefix,val in zip(("speed_","pierce_"),saved):
            if st.session_state.get(prefix+profile_id) is None:
                st.session_state[prefix+profile_id] = float(val)
    new_speed = a.number_input("Velocidade (m/min)", min_value=0., value=None, key="speed_"+profile_id)
    new_pierce = b.number_input("Perfuração por contorno (s)", min_value=0., value=None, key="pierce_"+profile_id)
    if st.button("Guardar valores deste perfil", disabled=not new_speed or new_pierce is None):
        catalog[profile_id] = [new_speed,new_pierce]
        st.rerun()
    st.download_button("Exportar cadastro para a próxima sessão", json.dumps(catalog,ensure_ascii=False),
                       "tempos-laser.json", "application/json")
speed,pierce = catalog.get(profile_id,[None,None])
if speed:
    st.success(f"{speed:g} m/min · {pierce:g} s por perfuração")
else:
    st.info("Tempo pendente. Cadastre os valores do CypCut na biblioteca de tempos para esta espessura.")
st.subheader("Peças e chapa")
files = st.file_uploader("Adicionar DXFs · um modelo por arquivo", type="dxf", accept_multiple_files=True)
a,b,c = st.columns(3)
extra = c.number_input("Tempo adicional por chapa (s)", min_value=0.0)
time_limit = st.slider("Tempo máximo de busca (s)", 30, 300, 120, step=30, help="Mais tempo permite testar mais posições. O resultado pode melhorar, mas não garante o encaixe ótimo.")
w = a.number_input("Largura da chapa (mm)", min_value=1., value=3000.)
h = b.number_input("Altura da chapa (mm)", min_value=1., value=1500.)
margin = c.number_input("Margem por borda (mm)", min_value=0., value=5.)
gap = a.number_input("Folga entre peças (mm)", min_value=0., value=2.)
step = b.number_input("Passo de busca (mm)", min_value=0.1, value=5.)
angles = c.multiselect("Rotações (°)", list(range(0,360,45)), default=[0,90,180,270])
unit = st.selectbox("Unidade de todos os desenhos", ["mm","cm","polegadas"])
layers = st.text_input("Camadas de corte, separadas por vírgula (vazio usa todas)")
fill = st.checkbox("Preencher uma chapa com o mesmo modelo", value=len(files)==1)
jobs = []
for idx, f in enumerate(files):
    qty = None if fill else st.number_input("Quantidade de "+f.name, 1, key=f"qty{idx}{f.name}")
    jobs.append((f,qty))

@st.cache_data(show_spinner=False, max_entries=4)
def calculate(inputs, scale, layer_names, width, height, border, spacing, grid, rotations, time_limit):
    parts = [(name,read_part(data,scale,layer_names),qty) for name,data,qty in inputs]
    ordered = sorted(parts,key=lambda p:p[1].area,reverse=True)
    return search_layout(ordered,width,height,border,spacing,grid,rotations,time_limit)

geometry_key = (tuple((f.name,hashlib.sha256(f.getbuffer()).hexdigest(),qty) for f,qty in jobs),
                unit,layers,w,h,margin,gap,step,tuple(angles),fill,time_limit)
if st.button("Gerar nesting", type="primary", disabled=not files):
    if not jobs or not angles or 2*margin >= min(w,h) or (fill and len(jobs)!=1):
        st.error("Confira arquivos, rotações e margem. O preenchimento automático usa um único DXF.")
        st.stop()
    try:
        inputs = [(f.name,f.getvalue(),qty or float("inf")) for f,qty in jobs]
        with st.spinner("Buscando encaixes…"):
            placed, timed = calculate(inputs, {"mm":1,"cm":10,"polegadas":25.4}[unit],
                tuple(s.strip() for s in layers.split(",") if s.strip()), w,h,margin,gap,step,angles,time_limit)
    except Exception as exc:
        st.error(f"Não foi possível calcular o nesting. {exc}")
        st.stop()
    st.session_state["laser_result"] = (geometry_key, placed, timed)
if st.session_state.get("laser_result",(None,))[0] == geometry_key:
    _,placed,timed = st.session_state["laser_result"]
    if timed:
        st.warning("Busca interrompida ao atingir o limite selecionado. O resultado é parcial.")
    st.caption("Melhor aproveitamento encontrado entre os arranjos avaliados.")
    counts = defaultdict(int)
    for name,shape in placed:
        counts[name]+=1
    st.table([{"Modelo": f.name, "Na chapa": counts[f.name], "Restantes": qty-counts[f.name] if qty else "—"} for f,qty in jobs])
    if not placed:
        st.stop()
    length = sum(p.length for _,p in placed)/1000
    starts = sum(1+len(p.interiors) for _,p in placed)
    a,b,c = st.columns(3)
    a.metric("Peças",len(placed))
    b.metric("Aproveitamento líquido",f"{100*sum(p.area for _,p in placed)/(w*h):.1f}%")
    if speed and pierce is not None:
        c.metric("Tempo estimado",f"{length/speed+(starts*pierce+extra)/60:.2f} min")
    st.caption(f"{length:.3f} m de corte · {starts} perfurações · curvas aproximadas em segmentos de reta.")
    st.subheader("Mapa da chapa")
    records = []
    doc = ezdxf.new()
    doc.units = 4
    doc.layers.new("CORTE")
    for piece,(name,p) in enumerate(placed,1):
        for idx,ring in enumerate([p.exterior,*p.interiors]):
            coords = list(ring.coords)
            doc.modelspace().add_lwpolyline(coords[:-1],close=True,dxfattribs={"layer":"CORTE"})
            records.extend((x,y,name,piece,f"{piece}/{idx}",order)
                           for order,(x,y) in enumerate(coords))
    frame = pd.DataFrame(records,columns=["X","Y","Modelo","Peça","Contorno","Ordem"])
    st.vega_lite_chart(frame, {
        "height": max(220,min(550,round(800*h/w))),
        "params":[{"name":"zoom","select":"interval","bind":"scales"}],
        "mark":{"type":"line","clip":True},
        "encoding":{"x":{"field":"X","type":"quantitative","scale":{"domain":[0,w]},"title":"X (mm)"},
                    "y":{"field":"Y","type":"quantitative","scale":{"domain":[0,h]},"title":"Y (mm)"},
                    "order":{"field":"Ordem","type":"quantitative"},
                    "detail":{"field":"Contorno","type":"nominal"},
                    "color":{"field":"Modelo","type":"nominal"},
                    "tooltip":[{"field":"Modelo"},{"field":"Peça","type":"ordinal"}]}
    },use_container_width=True)
    out = StringIO()
    doc.write(out)
    st.download_button("Baixar layout DXF (mm)",out.getvalue().encode(doc.output_encoding,errors="dxfreplace"),"nesting.dxf")

from collections import defaultdict
from io import BytesIO, StringIO
from math import floor
from pathlib import Path
from tempfile import TemporaryDirectory
from time import monotonic
from zipfile import ZipFile, BadZipFile

import ezdxf
from ezdxf.path import make_path
import matplotlib.pyplot as plt
import streamlit as st
from shapely import affinity
from shapely.geometry import LineString, Polygon
from shapely.ops import polygonize_full, unary_union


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


st.title("Nesting de corte laser")
files = st.file_uploader("DXFs planos · um modelo por arquivo", type="dxf", accept_multiple_files=True)
profiles = st.file_uploader("ZIP de camadas da máquina (opcional)", type="zip")
profile = "Manual"
if profiles:
    try:
        with ZipFile(profiles) as archive:
            names = sorted(n for n in archive.namelist() if n.lower().endswith(".fsm"))
        if names:
            profile = st.selectbox("Perfil FSM", names)
        else:
            st.warning("Nenhum FSM encontrado no ZIP.")
    except BadZipFile:
        st.error("ZIP inválido.")
st.caption("Informe os valores do perfil no CypCut. A velocidade e o tempo de perfuração são usados apenas na estimativa.")
a,b,c = st.columns(3)
speed = a.number_input("Velocidade de corte (m/min)", min_value=0.0, key="v"+profile)
pierce = b.number_input("Perfuração por contorno (s)", min_value=0.0, value=None, key="p"+profile)
extra = c.number_input("Deslocamentos e outros tempos por chapa (s)", min_value=0.0)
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
def calculate(inputs, scale, layer_names, width, height, border, spacing, grid, rotations):
    parts = [(name,read_part(data,scale,layer_names),qty) for name,data,qty in inputs]
    ordered = sorted(parts,key=lambda p:p[1].area,reverse=True)
    return arrange(ordered,width,height,border,spacing,grid,rotations,monotonic()+30)

if st.button("Gerar nesting", type="primary"):
    if not jobs or not angles or 2*margin >= min(w,h) or (fill and len(jobs)!=1):
        st.error("Confira arquivos, rotações e margem. O preenchimento automático usa um único DXF.")
        st.stop()
    try:
        inputs = [(f.name,f.getvalue(),qty or float("inf")) for f,qty in jobs]
        with st.spinner("Buscando encaixes…"):
            placed, timed = calculate(inputs, {"mm":1,"cm":10,"polegadas":25.4}[unit],
                tuple(s.strip() for s in layers.split(",") if s.strip()), w,h,margin,gap,step,angles)
    except Exception as exc:
        st.error(f"Não foi possível calcular o nesting. {exc}")
        st.stop()
    if timed:
        st.warning("Busca limitada a 30 s. O resultado é parcial.")
    st.caption("Melhor ocupação encontrada nesta busca em grade. Um passo menor permite outras posições.")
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
    fig,ax = plt.subplots()
    ax.set(xlim=(0,w),ylim=(0,h),aspect="equal",xlabel="mm",ylabel="mm")
    doc = ezdxf.new()
    doc.units = 4
    doc.layers.new("CORTE")
    for name,p in placed:
        ax.fill(*p.exterior.xy,color="#117c72")
        for ring in p.interiors:
            ax.fill(*ring.xy,color="white")
        for ring in [p.exterior,*p.interiors]:
            doc.modelspace().add_lwpolyline(list(ring.coords)[:-1],close=True,dxfattribs={"layer":"CORTE"})
    st.pyplot(fig)
    plt.close(fig)
    out = StringIO()
    doc.write(out)
    st.download_button("Baixar layout DXF (mm)",out.getvalue().encode(doc.output_encoding,errors="dxfreplace"),"nesting.dxf")

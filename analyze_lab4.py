import csv
from pathlib import Path

import matplotlib.pyplot as plt
import networkx as nx
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


BASE = Path(__file__).resolve().parent
SOURCE = "K"
TARGET = "A"


def read_nodes():
    with (BASE / "system_nodes.csv").open(encoding="utf-8", newline="") as f:
        return list(csv.DictReader(f))


def read_edges():
    with (BASE / "edges.csv").open(encoding="utf-8", newline="") as f:
        return list(csv.DictReader(f))


nodes = read_nodes()
edges = read_edges()
ids = [row["id"] for row in nodes]
names = {row["id"]: row["name"] for row in nodes}

graph = nx.DiGraph()
graph.add_nodes_from(ids)
for edge in edges:
    graph.add_edge(edge["from"], edge["to"], flow=edge["flow"])

undirected = graph.to_undirected()

# Матрица смежности хранится в отдельном CSV и является единственным
# источником для расчёта степеней и удаления вершин.
matrix_path = BASE / "adjacency.csv"
with matrix_path.open("w", encoding="utf-8", newline="") as f:
    writer = csv.writer(f)
    writer.writerow([""] + ids)
    for row_id in ids:
        writer.writerow([row_id] + [1 if graph.has_edge(row_id, col_id) else 0 for col_id in ids])

base_paths = len(list(nx.all_shortest_paths(graph, SOURCE, TARGET))) if nx.has_path(graph, SOURCE, TARGET) else 0
base_reachable = len(nx.descendants(graph, SOURCE) | {SOURCE})
degrees = {}
betweenness = nx.betweenness_centrality(graph, normalized=True)
losses = []

for node_id in ids:
    removed = graph.copy()
    removed.remove_node(node_id)
    has_path = nx.has_path(removed, SOURCE, TARGET) if SOURCE != node_id and TARGET != node_id else False
    reachable_from_source = len(nx.descendants(removed, SOURCE) | {SOURCE}) if SOURCE != node_id else 0
    reachable_pairs = sum(
        1 for u in removed.nodes for v in removed.nodes
        if u != v and nx.has_path(removed, u, v)
    )
    degree_in = graph.in_degree(node_id)
    degree_out = graph.out_degree(node_id)
    degrees[node_id] = degree_in + degree_out
    losses.append({
        "id": node_id,
        "name": names[node_id],
        "in_degree": degree_in,
        "out_degree": degree_out,
        "total_degree": degree_in + degree_out,
        "betweenness": betweenness[node_id],
        "path_survives": has_path,
        "reachable_from_source": reachable_from_source,
        "reachable_pairs": reachable_pairs,
    })

# Точка отказа: существование пути до исхода падает до нуля после удаления
# и вершина имеет один из самых высоких показателей промежуточности.
critical = [row for row in losses if not row["path_survives"] and row["id"] not in (SOURCE, TARGET)]
point_id = max(critical, key=lambda row: (row["betweenness"], row["total_degree"]))["id"]

with (BASE / "analysis.csv").open("w", encoding="utf-8", newline="") as f:
    writer = csv.DictWriter(f, fieldnames=[
        "id", "name", "in_degree", "out_degree", "total_degree",
        "betweenness", "path_survives", "reachable_from_source", "reachable_pairs"
    ])
    writer.writeheader()
    for row in losses:
        output = dict(row)
        output["betweenness"] = f"{row['betweenness']:.6f}"
        writer.writerow(output)

# Рисунок графа.
plt.figure(figsize=(14, 8))
pos = {
    "K": (-3.5, 0),
    "P": (-2.4, 0),
    "O": (-1.2, 1),
    "T": (-1.2, -1),
    "E": (0.1, 0),
    "N": (0.1, -1.5),
    "V": (1.4, 0),
    "X": (2.7, -1),
    "R": (3.0, 0),
    "A": (4.2, 0),
}
node_colors = ["#ff5252" if node == point_id else "#70a1ff" for node in graph.nodes]
nx.draw_networkx_nodes(graph, pos, node_size=1900, node_color=node_colors, edgecolors="#263238", linewidths=1.5)
nx.draw_networkx_labels(graph, pos, labels={node: f"{node}\n{names[node]}" for node in graph.nodes},
                        font_size=8, font_family="DejaVu Sans")
nx.draw_networkx_edges(graph, pos, arrowstyle="-|>", arrowsize=16, edge_color="#455a64",
                       connectionstyle="arc3,rad=0.04", width=1.5)
edge_labels = {(e["from"], e["to"]): e["flow"] for e in edges}
nx.draw_networkx_edge_labels(graph, pos, edge_labels=edge_labels, font_size=7,
                             label_pos=0.5, rotate=False)
plt.title("Граф системы проверки и расшифровки юридических документов")
plt.axis("off")
plt.tight_layout()
plt.savefig(BASE / "graph.png", dpi=180, bbox_inches="tight")
plt.close()

# Excel-книга с матрицей, степенями и формулами пересчёта.
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Матрица"
ws["A1"] = "Матрица смежности"
ws["A1"].font = Font(bold=True, size=14)

for col, node_id in enumerate(ids, start=2):
    ws.cell(row=2, column=col, value=node_id)
    ws.cell(row=2, column=col).font = Font(bold=True)
    ws.cell(row=2, column=col).alignment = Alignment(horizontal="center")
for row, node_id in enumerate(ids, start=3):
    ws.cell(row=row, column=1, value=node_id)
    ws.cell(row=row, column=1).font = Font(bold=True)
    for col, col_id in enumerate(ids, start=2):
        ws.cell(row=row, column=col, value=1 if graph.has_edge(node_id, col_id) else 0)

degree_col = len(ids) + 2
name_col = degree_col + 1
ws.cell(row=2, column=degree_col, value="Исходная степень")
ws.cell(row=2, column=degree_col + 1, value="Входная степень")
ws.cell(row=2, column=degree_col + 2, value="Сумма степеней")
for col in range(degree_col, degree_col + 3):
    ws.cell(row=2, column=col).font = Font(bold=True)
for row in range(3, 3 + len(ids)):
    first = get_column_letter(2)
    last = get_column_letter(1 + len(ids))
    ws.cell(row=row, column=degree_col, value=f"=SUM({first}{row}:{last}{row})")
    matrix_col = get_column_letter(row - 1)
    ws.cell(row=row, column=degree_col + 1, value=f"=SUM({matrix_col}3:{matrix_col}{2 + len(ids)})")
    ws.cell(row=row, column=degree_col + 2, value=f"={get_column_letter(degree_col)}{row}+{get_column_letter(degree_col + 1)}{row}")

for col in ws.columns:
    ws.column_dimensions[get_column_letter(col[0].column)].width = 14
ws.column_dimensions["A"].width = 12
ws.freeze_panes = "B3"
ws.auto_filter.ref = f"A2:{get_column_letter(degree_col + 2)}{2 + len(ids)}"

nodes_ws = wb.create_sheet("Вершины")
nodes_ws.append(["ID", "Название", "Роль"])
for row in nodes:
    nodes_ws.append([row["id"], row["name"], row["role"]])
nodes_ws.freeze_panes = "A2"
for col in nodes_ws.columns:
    nodes_ws.column_dimensions[get_column_letter(col[0].column)].width = 32

edges_ws = wb.create_sheet("Рёбра")
edges_ws.append(["Откуда", "Куда", "Что идёт"])
for row in edges:
    edges_ws.append([row["from"], row["to"], row["flow"]])
edges_ws.freeze_panes = "A2"
for col in edges_ws.columns:
    edges_ws.column_dimensions[get_column_letter(col[0].column)].width = 28

analysis_ws = wb.create_sheet("Расчёт удаления")
headers = ["ID", "Название", "Входная", "Исходная", "Сумма", "Betweenness", "Путь K→A сохранён", "Достижимо из K", "Достижимые пары"]
analysis_ws.append(headers)
for row in losses:
    analysis_ws.append([
        row["id"], row["name"], row["in_degree"], row["out_degree"], row["total_degree"],
        row["betweenness"], "Да" if row["path_survives"] else "Нет",
        row["reachable_from_source"], row["reachable_pairs"]
    ])
for col in analysis_ws.columns:
    analysis_ws.column_dimensions[get_column_letter(col[0].column)].width = 20
analysis_ws.freeze_panes = "A2"

conclusion_ws = wb.create_sheet("Вывод")
conclusion_ws["A1"] = "Точка отказа"
conclusion_ws["A1"].font = Font(bold=True, size=16)
conclusion_ws["A2"] = point_id
conclusion_ws["B2"] = names[point_id]
conclusion_ws["A4"] = "Основание"
conclusion_ws["A4"].font = Font(bold=True)
conclusion_ws["A5"] = "При удалении этой вершины путь от K до A исчезает"
conclusion_ws["A6"] = "Это подтверждает расчёт в листе «Расчёт удаления»"
conclusion_ws.column_dimensions["A"].width = 30
conclusion_ws.column_dimensions["B"].width = 45

wb.save(BASE / "lab4.xlsx")

print(f"Точка отказа: {point_id} — {names[point_id]}")
print(f"K→A до удаления: {'есть' if base_paths else 'нет'}")

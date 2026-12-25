# -*- coding: utf-8 -*-
"""
Serviço puro de Mapas Internos e Rotas Dijkstra (sem dependência do Streamlit).
"""

import heapq
import math
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from PIL import Image

PROJECT_ROOT = Path(__file__).resolve().parent.parent.parent
UPLOADS_DIR = (PROJECT_ROOT / "uploads").resolve()


def resolve_safe_map_image(rel_path: str) -> Optional[Path]:
    """Resolve caminho de imagem dentro de `uploads/` barrando Path Traversal."""
    raw = str(rel_path or "").strip().lstrip("/\\")
    if not raw:
        return None
    candidate = (PROJECT_ROOT / raw).resolve()
    try:
        candidate.relative_to(UPLOADS_DIR)
    except ValueError:
        return None
    if not candidate.is_file():
        return None
    if candidate.suffix.lower() not in {".png", ".jpg", ".jpeg", ".webp"}:
        return None
    return candidate


def get_image_dimensions(image_path: Path) -> Tuple[int, int]:
    """Retorna (width, height) da planta baixa."""
    try:
        with Image.open(image_path) as img:
            return int(img.size[0]), int(img.size[1])
    except Exception:
        return 1920, 1080


def calculate_dijkstra_route(caminhos: dict, start_pin: dict, end_pin: dict) -> List[Dict[str, Any]]:
    """Calcula a rota mais curta entre origem e destino via algoritmo de Dijkstra."""
    nos = (caminhos or {}).get("nós", [])
    if not nos:
        return []

    start_no = None
    min_start_dist = float("inf")
    for no in nos:
        if no.get("pavimento_id") == start_pin.get("pavimento_id"):
            dist = math.hypot(no["x"] - start_pin["x"], no["y"] - start_pin["y"])
            if dist < min_start_dist:
                min_start_dist = dist
                start_no = no

    end_no = None
    min_end_dist = float("inf")
    for no in nos:
        if no.get("pavimento_id") == end_pin.get("pavimento_id"):
            dist = math.hypot(no["x"] - end_pin["x"], no["y"] - end_pin["y"])
            if dist < min_end_dist:
                min_end_dist = dist
                end_no = no

    if not start_no or not end_no:
        return []

    nodes_map = {n["id"]: n for n in nos}
    adj: Dict[Any, List[Tuple[Any, float]]] = {nid: [] for nid in nodes_map}

    for edge in (caminhos or {}).get("arestas", []):
        u = edge.get("de")
        v = edge.get("para")
        if u in nodes_map and v in nodes_map:
            n1 = nodes_map[u]
            n2 = nodes_map[v]
            if n1.get("pavimento_id") != n2.get("pavimento_id"):
                weight = 300.0
            else:
                weight = math.hypot(n1["x"] - n2["x"], n1["y"] - n2["y"])
            adj[u].append((v, weight))
            adj[v].append((u, weight))

    queue = [(0.0, start_no["id"], [start_no["id"]])]
    visited = set()

    while queue:
        dist, curr, path = heapq.heappop(queue)
        if curr in visited:
            continue
        visited.add(curr)
        if curr == end_no["id"]:
            return [nodes_map[nid] for nid in path]
        for neighbor, weight in adj[curr]:
            if neighbor not in visited:
                heapq.heappush(queue, (dist + weight, neighbor, path + [neighbor]))

    return []


def compute_route_distance_meters(route_nodes: List[Dict[str, Any]], start_pin: dict, end_pin: dict, px_per_meter: float = 22.0) -> float:
    """Estima distância total em metros ao longo da rota calculada."""
    if not route_nodes:
        return 0.0
    total_px = 0.0
    first = route_nodes[0]
    if first.get("pavimento_id") == start_pin.get("pavimento_id"):
        total_px += math.hypot(first["x"] - start_pin["x"], first["y"] - start_pin["y"])
    for i in range(len(route_nodes) - 1):
        a, b = route_nodes[i], route_nodes[i + 1]
        if a.get("pavimento_id") == b.get("pavimento_id"):
            total_px += math.hypot(b["x"] - a["x"], b["y"] - a["y"])
        else:
            total_px += 120.0
    last = route_nodes[-1]
    if last.get("pavimento_id") == end_pin.get("pavimento_id"):
        total_px += math.hypot(end_pin["x"] - last["x"], end_pin["y"] - last["y"])
    return round(total_px / max(1.0, px_per_meter), 1)

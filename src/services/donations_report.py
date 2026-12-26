# -*- coding: utf-8 -*-
"""Gerador puro de relatórios HTML de Doações/Redistribuição e Entrega DMP (sem Streamlit)."""

import pandas as pd


def _pluralize_equip(name: str, count: int) -> str:
    n_lower = name.lower().strip()
    if count == 1:
        return f"1 {n_lower}"
    # Regras simples de plural em português
    if n_lower.endswith(('r', 's', 'z')):
        return f"{count} {n_lower}es"
    elif n_lower.endswith('m'):
        return f"{count} {n_lower[:-1]}ns"
    elif n_lower.endswith('l'):
        return f"{count} {n_lower[:-1]}is"
    elif n_lower.endswith(('a', 'e', 'i', 'o', 'u')):
        return f"{count} {n_lower}s"
    return f"{count} {n_lower}s"


def _format_equip_breakdown(grp_df: pd.DataFrame) -> str:
    raw_items = [str(x).strip() for x in grp_df['equipamento'].fillna('Equipamento').tolist() if str(x).strip()]
    counts = {}
    for item in raw_items:
        counts[item] = counts.get(item, 0) + 1
    sorted_items = sorted(counts.items(), key=lambda kv: (-kv[1], kv[0]))
    parts = [_pluralize_equip(eq_name, c) for eq_name, c in sorted_items if eq_name]
    if not parts:
        return ""
    if len(parts) == 1:
        return f"sendo {parts[0]}"
    return f"sendo {', '.join(parts[:-1])} e {parts[-1]}"


def _build_grouped_report_html(date_str: str, df_date: pd.DataFrame, mode: str = "preparo") -> tuple[str, str, bool]:
    """
    Constrói assunto, corpo HTML e indicador de máquinas para relatórios de movimentação:
      - mode="preparo": saída/preparo da Bancada para o DMP (subtab Visão Geral).
      - mode="entrega_dmp": recebimento na Bancada de equipamentos trazidos pelo DMP.
    """
    from datetime import datetime
    import html as html_lib

    try:
        dt_obj = datetime.strptime(date_str, "%Y-%m-%d")
        formatted_date = dt_obj.strftime("%d/%m/%Y")
    except Exception:
        formatted_date = date_str

    is_entrega = mode == "entrega_dmp"
    obs_col = "observacoes" if is_entrega and "observacoes" in df_date.columns else "motivo_baixa"

    raw_movs = [str(m).strip() for m in df_date.get('tipo_movimentacao', pd.Series(dtype=object)).tolist() if str(m).strip()]
    movs = sorted(list(set(raw_movs)))
    movs_clean = [m.capitalize() for m in movs]
    if len(movs_clean) == 1:
        movs_str = movs_clean[0]
    elif len(movs_clean) > 1:
        movs_str = ", ".join(movs_clean[:-1]) + " e " + movs_clean[-1]
    else:
        movs_str = "Movimentação"

    total_prep = len(df_date)
    equip_word = "equipamento" if total_prep == 1 else "equipamentos"
    if is_entrega:
        subject = f"[DMP -> BANCADA] - Recebimento de {movs_str} de equipamentos ({total_prep} {equip_word}) do dia {formatted_date}"
    else:
        subject = f"[DOAÇÃO] - Preparação de {movs_str} de equipamentos ({total_prep} {equip_word}) do dia {formatted_date}"

    global_breakdown = _format_equip_breakdown(df_date)
    intro_breakdown_str = f" ({global_breakdown})" if global_breakdown else ""

    html_parts = []
    html_parts.append("<div style='font-family: Arial, Helvetica, sans-serif; color: #000000; line-height: 1.5;'>")
    html_parts.append("<p>Prezados, boa tarde.</p>")
    if is_entrega:
        html_parts.append(
            f"<p>Registramos o recebimento na Bancada STI na data de <strong>{formatted_date}</strong> "
            f"de um total de <strong>{total_prep} {equip_word}</strong>{intro_breakdown_str} encaminhado(s) pelo DMP, sendo eles:</p>"
        )
    else:
        html_parts.append(
            f"<p>Na tarde de hoje (<strong>{formatted_date}</strong>), preparamos um total de "
            f"<strong>{total_prep} {equip_word}</strong>{intro_breakdown_str}, sendo eles:</p>"
        )

    has_machines_in_batch = False
    mov_types_with_machines = []
    machine_keywords = ("computador", "notebook", "workstation", "desktop", "microcomputador", "all in one", "pc", "servidor")
    non_machine_types = ("ssd", "hdd", "hd", "leitor biométrico", "leitor biometrico", "telefone", "monitor", "switch", "nobreak", "estabilizador")

    for mov_type, grp in df_date.groupby('tipo_movimentacao'):
        qtd_grp = len(grp)
        qtd_word = "equipamento" if qtd_grp == 1 else "equipamentos"
        grp_breakdown = _format_equip_breakdown(grp)
        grp_breakdown_str = f", {grp_breakdown}" if grp_breakdown else ""

        prefix_grp = "Equipamentos recebidos para" if is_entrega else "Equipamentos para"
        html_parts.append(f"<p style='margin-top: 20px; margin-bottom: 8px;'><strong>🔹 {prefix_grp} {mov_type.upper()} ({qtd_grp} {qtd_word}{grp_breakdown_str}):</strong></p>")

        # Na entrega do DMP, a conferência física de RAM e HD/SSD é feita apenas durante os trabalhos técnicos
        ram_vals = [] if is_entrega else [str(v).strip() for v in grp.get('memoria_ram', pd.Series(dtype=object)).tolist() if v is not None and str(v).strip() not in ("", "nan", "None")]
        ssd_vals = [] if is_entrega else [str(v).strip() for v in grp.get('ssd', pd.Series(dtype=object)).tolist() if v is not None and str(v).strip() not in ("", "nan", "None")]
        origem_vals = [str(v).strip() for v in grp.get('origem_unidade', pd.Series(dtype=object)).tolist() if v is not None and str(v).strip() not in ("", "nan", "None")] if is_entrega else []
        obs_vals = [str(v).strip() for v in grp.get(obs_col, pd.Series(dtype=object)).tolist() if v is not None and str(v).strip() not in ("", "nan", "None")]
        has_ram = len(ram_vals) > 0
        has_ssd = len(ssd_vals) > 0
        has_origem = len(origem_vals) > 0
        has_obs = len(obs_vals) > 0

        table_html = [
            "<table border='2' cellpadding='6' cellspacing='0' style='border-collapse: collapse; width: 100%; border: 2px solid #cccccc; font-family: Arial, Helvetica, sans-serif; font-size: 13px; color: #000000;'>"
        ]
        th_style = "background-color: #2f5597; border: 2px solid #cccccc; padding: 6px 10px; text-align: left;"

        headers_html = [
            "<tr>",
            f"<th style='{th_style}'><span style=\"color:#ffffff\">#</span></th>",
            f"<th style='{th_style}'><span style=\"color:#ffffff\">Patrimônio</span></th>",
            f"<th style='{th_style}'><span style=\"color:#ffffff\">Modelo</span></th>",
            f"<th style='{th_style}'><span style=\"color:#ffffff\">Serial Number PC</span></th>",
            f"<th style='{th_style}'><span style=\"color:#ffffff\">Equipamento</span></th>"
        ]
        if has_ram:
            headers_html.append(f"<th style='{th_style}'><span style=\"color:#ffffff\">Memória RAM</span></th>")
        if has_ssd:
            headers_html.append(f"<th style='{th_style}'><span style=\"color:#ffffff\">SSD/HD</span></th>")
        if has_origem:
            headers_html.append(f"<th style='{th_style}'><span style=\"color:#ffffff\">Origem / Setor</span></th>")
        if has_obs:
            headers_html.append(f"<th style='{th_style}'><span style=\"color:#ffffff\">Motivo/Obs</span></th>")
        headers_html.append("</tr>")

        table_html.append("".join(headers_html))

        def _clean_cell(val) -> str:
            s = str(val or "").strip()
            return "" if s.lower() in ("nan", "none", "null") else html_lib.escape(s)

        for idx, (_, row) in enumerate(grp.iterrows()):
            item_num = idx + 1
            pat = _clean_cell(row.get('patrimonio', ''))
            mod = _clean_cell(row.get('modelo', ''))
            ser = _clean_cell(row.get('serial_number', ''))
            eqp = _clean_cell(row.get('equipamento', ''))
            ram = _clean_cell(row.get('memoria_ram', ''))
            ssd = _clean_cell(row.get('ssd', ''))
            origem = _clean_cell(row.get('origem_unidade', '')) if is_entrega else ""
            obs = _clean_cell(row.get(obs_col, ''))

            bg_style = "background-color: #d9e1f2;" if idx % 2 == 1 else ""

            row_html = [
                "<tr>",
                f"<td style='border: 2px solid #cccccc; padding: 6px 10px; text-align: center; font-weight: bold; {bg_style}'>{item_num}</td>",
                f"<td style='border: 2px solid #cccccc; padding: 6px 10px; {bg_style}'>{pat}</td>",
                f"<td style='border: 2px solid #cccccc; padding: 6px 10px; {bg_style}'>{mod}</td>",
                f"<td style='border: 2px solid #cccccc; padding: 6px 10px; {bg_style}'>{ser}</td>",
                f"<td style='border: 2px solid #cccccc; padding: 6px 10px; {bg_style}'>{eqp}</td>"
            ]
            if has_ram:
                row_html.append(f"<td style='border: 2px solid #cccccc; padding: 6px 10px; {bg_style}'>{ram}</td>")
            if has_ssd:
                row_html.append(f"<td style='border: 2px solid #cccccc; padding: 6px 10px; {bg_style}'>{ssd}</td>")
            if has_origem:
                row_html.append(f"<td style='border: 2px solid #cccccc; padding: 6px 10px; {bg_style}'>{origem}</td>")
            if has_obs:
                row_html.append(f"<td style='border: 2px solid #cccccc; padding: 6px 10px; {bg_style}'>{obs}</td>")
            row_html.append("</tr>")

            table_html.append("".join(row_html))

        colspan_extra = int(has_ram) + int(has_ssd) + int(has_origem) + int(has_obs)
        total_cols = 5 + colspan_extra
        footer_text = f"Total {mov_type}: {qtd_grp} {qtd_word}{grp_breakdown_str}"
        footer_html = f"<tr><td colspan='{total_cols}' style='border: 2px solid #cccccc; padding: 6px 10px; background-color: #e9ecef; font-weight: bold; text-align: right;'>{footer_text}</td></tr>"
        table_html.append(footer_html)

        table_html.append("</table>")
        html_parts.append("".join(table_html))

        eq_list_lower = [str(e).strip().lower() for e in grp['equipamento'].fillna('').tolist() if str(e).strip()]
        has_machine_in_grp = any(
            any(k in eq for k in machine_keywords) or (eq and eq not in non_machine_types)
            for eq in eq_list_lower
        ) or not eq_list_lower

        if has_machine_in_grp:
            has_machines_in_batch = True
            label_mov = str(mov_type).strip().capitalize()
            if label_mov not in mov_types_with_machines:
                mov_types_with_machines.append(label_mov)
            if is_entrega:
                html_parts.append(
                    f"<p style='margin-top: 6px; margin-bottom: 14px; font-size: 12.5px; color: #1f2937;'>"
                    f"ℹ️ <em><strong>Observação de Recebimento ({label_mov}):</strong> Os equipamentos relacionados acima foram recebidos do DMP "
                    f"para triagem e preparo; a conferência física de memória RAM e dispositivos de armazenamento (HD/SSD) será realizada durante a execução dos devidos trabalhos técnicos.</em></p>"
                )
            else:
                html_parts.append(
                    f"<p style='margin-top: 6px; margin-bottom: 14px; font-size: 12.5px; color: #1f2937;'>"
                    f"ℹ️ <em><strong>Observação ({label_mov}):</strong> As máquinas relacionadas acima foram conferidas e entregues completas, "
                    f"acompanhadas de seus respectivos dispositivos de armazenamento (HD/SSD) e pentes de memória RAM instalados.</em></p>"
                )

    if has_machines_in_batch:
        tipos_label = " e ".join(mov_types_with_machines)
        if is_entrega:
            html_parts.append(
                f"<div style='margin-top: 18px; padding: 10px 14px; background-color: #f8fafc; border-left: 4px solid #2f5597; border: 1px solid #cbd5e1; font-size: 13px; color: #000000;'>"
                f"<strong>📌 Nota de Recebimento ({tipos_label}):</strong> "
                f"Registramos que os equipamentos destinados a <strong>{tipos_label.lower()}</strong> listados acima foram entregues pelo DMP à Bancada STI "
                f"na data de <strong>{formatted_date}</strong>. A conferência física detalhada de <strong>memória RAM e dispositivos de armazenamento (HD/SSD)</strong> será realizada oportunamente durante a execução dos devidos trabalhos técnicos."
                f"</div>"
            )
        else:
            html_parts.append(
                f"<div style='margin-top: 18px; padding: 10px 14px; background-color: #f8fafc; border-left: 4px solid #2f5597; border: 1px solid #cbd5e1; font-size: 13px; color: #000000;'>"
                f"<strong>📌 Nota de Conferência e Entrega ({tipos_label}):</strong> "
                f"Registramos que todas as máquinas destinadas a <strong>{tipos_label.lower()}</strong> relacionadas neste chamado saíram da bancada técnica "
                f"e foram entregues <strong>completas</strong> ao setor responsável, devidamente montadas com seus respectivos <strong>discos de armazenamento (HD/SSD) e memórias RAM</strong>."
                f"</div>"
            )

    html_parts.append("</div>")
    full_html = "\n".join(html_parts)
    return subject, full_html, has_machines_in_batch


def build_preparo_report_html(date_str: str, df_date: pd.DataFrame) -> tuple[str, str, bool]:
    """
    Constrói o assunto, o corpo HTML do relatório de preparo de equipamentos
    e um booleano indicando se houve inclusão de observação de entrega completa.
    """
    return _build_grouped_report_html(date_str, df_date, mode="preparo")


def build_entrega_dmp_report_html(date_str: str, df_date: pd.DataFrame) -> tuple[str, str, bool]:
    """
    Constrói o assunto, o corpo HTML do relatório de recebimento na Bancada STI
    dos equipamentos entregues pelo DMP.
    """
    return _build_grouped_report_html(date_str, df_date, mode="entrega_dmp")



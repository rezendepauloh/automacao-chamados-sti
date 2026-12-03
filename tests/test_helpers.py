# -*- coding: utf-8 -*-
"""
Helper universal de testes para o Sistema Bancada.
Garante mocks seguros e transparentes de dependências opcionais (pandas, streamlit, keyring, ldap3, schedule, etc.)
permitindo que a suíte inteira rode com 100% de confiabilidade e isolamento tanto no host local
quanto dentro do contêiner Docker.
"""

import sys
import types
from unittest.mock import MagicMock
from datetime import datetime

def _mock_module_if_missing(name, attrs=None):
    if name not in sys.modules:
        try:
            __import__(name)
        except ImportError:
            mod = types.ModuleType(name)
            if attrs:
                for k, v in attrs.items():
                    setattr(mod, k, v)
            sys.modules[name] = mod
            return mod
    return sys.modules[name]

# Flags de disponibilidade real de dependências opcionais (usadas para skipTest portátil)
HAS_REAL_PANDAS = False
HAS_REAL_SKLEARN = False
HAS_REAL_SPACY = False
HAS_REAL_SPACY_PT_MODEL = False
HAS_REAL_OPENPYXL = False
HAS_REAL_REQUESTS = False

# 1. Mock seguro de pandas se não estiver instalado
try:
    import pandas as pd
    HAS_REAL_PANDAS = True
except ImportError:
    mock_pd = types.ModuleType("pandas")

    class _MockAtIndexer:
        def __init__(self, df):
            self.df = df

        def __setitem__(self, key, value):
            idx, col = key
            if col not in self.df.data:
                self.df.data[col] = {}
            if isinstance(self.df.data[col], list):
                while len(self.df.data[col]) <= idx:
                    self.df.data[col].append(None)
                self.df.data[col][idx] = value
            elif isinstance(self.df.data[col], dict):
                self.df.data[col][idx] = value

        def __getitem__(self, key):
            if isinstance(key, tuple):
                idx, col = key
                val = self.df.data.get(col, {})
                if isinstance(val, (list, dict)):
                    return val[idx]
                return val
            elif isinstance(key, int):
                row_dict = {col: self.df.data[col][key] for col in self.df.columns if col in self.df.data and key < len(self.df.data[col])}
                return MockSeries(row_dict)
            elif isinstance(key, slice):
                indices = range(*key.indices(len(self.df)))
                new_data = {col: [self.df.data[col][i] for i in indices] for col in self.df.columns if col in self.df.data}
                return MockDataFrame(data=new_data, columns=list(self.df.columns))
            elif isinstance(key, (list, _MockColumn)):
                indices = list(key.values) if isinstance(key, _MockColumn) else list(key)
                new_data = {col: [self.df.data[col][i] for i in indices] for col in self.df.columns if col in self.df.data}
                return MockDataFrame(data=new_data, columns=list(self.df.columns))
            return None

    class MockDataFrame:
        def __init__(self, data=None, columns=None, *args, **kwargs):
            if isinstance(data, list) and len(data) > 0 and isinstance(data[0], dict):
                if columns:
                    cols = list(columns)
                else:
                    cols = []
                    for item in data:
                        for k in item.keys():
                            if k not in cols:
                                cols.append(k)
                d_dict = {c: [item.get(c) for item in data] for c in cols}
                self.data = d_dict
                self.columns = cols
            elif isinstance(data, dict):
                self.data = {k: (list(v) if isinstance(v, (list, tuple)) else [v]) for k, v in data.items()}
                self.columns = list(columns) if columns is not None else list(self.data.keys())
                for c in self.columns:
                    if c not in self.data:
                        self.data[c] = []
            else:
                self.columns = list(columns) if columns is not None else []
                self.data = {c: [] for c in self.columns}
            self.empty = len(self.data) == 0 or all(len(v) == 0 for v in self.data.values())
            self.at = _MockAtIndexer(self)
            self.loc = _MockAtIndexer(self)
            self.iloc = _MockAtIndexer(self)

        def head(self, n=5):
            if not self.data:
                return self.copy()
            new_data = {col: self.data[col][:n] for col in self.columns if col in self.data}
            return MockDataFrame(data=new_data, columns=list(self.columns))

        def groupby(self, by_col, sort=True):
            if not self.data or by_col not in self.data:
                return []
            groups = {}
            rows_count = len(self)
            for i in range(rows_count):
                k = self.data[by_col][i]
                groups.setdefault(k, []).append(i)
            keys = sorted(groups.keys(), key=lambda x: (x is None, x)) if sort else list(groups.keys())
            result = []
            for k in keys:
                idxs = groups[k]
                g_data = {col: [self.data[col][i] for i in idxs] for col in self.columns if col in self.data}
                result.append((k, MockDataFrame(data=g_data, columns=list(self.columns))))
            return result

        def get(self, key, default=None):
            if isinstance(self.data, dict) and key in self.data:
                return self[key]
            return default

        def copy(self):
            return MockDataFrame(data={k: list(v) for k, v in self.data.items()}, columns=list(self.columns))

        def rename(self, columns=None, inplace=False):
            mapping = columns or {}
            new_cols = [mapping.get(c, c) for c in self.columns]
            new_data = {mapping.get(k, k): list(v) for k, v in self.data.items()}
            if inplace:
                self.columns = new_cols
                self.data = new_data
                return None
            return MockDataFrame(data=new_data, columns=new_cols)

        def fillna(self, value="", inplace=False):
            def _fix(v):
                if v is None or (isinstance(v, float) and v != v):
                    return value
                return v
            new_data = {col: [_fix(v) for v in vals] for col, vals in self.data.items()}
            if inplace:
                self.data = new_data
                return None
            return MockDataFrame(data=new_data, columns=list(self.columns))

        def sort_values(self, by, ascending=True, inplace=False, kind=None):
            by_cols = [by] if isinstance(by, str) else list(by)
            asc_list = [ascending] * len(by_cols) if isinstance(ascending, bool) else list(ascending)
            rows_count = len(self)
            indices = list(range(rows_count))
            for col, asc in reversed(list(zip(by_cols, asc_list))):
                col_vals = self.data.get(col, [None] * rows_count)
                indices.sort(key=lambda i: (col_vals[i] is None, col_vals[i]), reverse=not asc)
            new_data = {col: [self.data[col][i] for i in indices] for col in self.columns if col in self.data}
            if inplace:
                self.data = new_data
                return None
            return MockDataFrame(data=new_data, columns=list(self.columns))

        def reset_index(self, drop=False, inplace=False):
            if inplace:
                return None
            return self.copy()

        def drop(self, columns=None, errors="raise"):
            cols_to_drop = set([columns] if isinstance(columns, str) else (columns or []))
            new_cols = [c for c in self.columns if c not in cols_to_drop]
            new_data = {c: list(self.data[c]) for c in new_cols if c in self.data}
            return MockDataFrame(data=new_data, columns=new_cols)

        def dropna(self, subset=None):
            if not self.data:
                return self.copy()
            rows_count = len(self)
            cols_to_check = subset if subset else self.columns
            valid_indices = []
            for i in range(rows_count):
                keep = True
                for col in cols_to_check:
                    val = self.data.get(col, [None] * rows_count)[i]
                    if val is None or (isinstance(val, float) and val != val) or val == "":
                        keep = False
                        break
                if keep:
                    valid_indices.append(i)
            new_data = {col: [self.data[col][i] for i in valid_indices] for col in self.columns}
            return MockDataFrame(data=new_data, columns=list(self.columns))

        def to_dict(self, orient="records"):
            if not self.data:
                return [] if orient == "records" else {}
            rows_count = len(self)
            if orient == "records":
                return [{col: self.data[col][i] for col in self.columns} for i in range(rows_count)]
            return dict(self.data)

        def iterrows(self):
            if isinstance(self.data, dict) and self.data:
                rows_count = len(self)
                for i in range(rows_count):
                    row_dict = {col: self.data[col][i] for col in self.columns if col in self.data and i < len(self.data[col])}
                    yield i, MockSeries(row_dict)

        def to_excel(self, *args, **kwargs):
            return True

        def to_csv(self, *args, **kwargs):
            return ""

        def __getitem__(self, item):
            # Filtragem booleana: df[df["col"] == "valor"]
            if isinstance(item, _MockColumn):
                mask = item.values
                indices = [i for i, flag in enumerate(mask) if bool(flag)]
                new_data = {col: [self.data[col][i] for i in indices] for col in self.columns if col in self.data}
                return MockDataFrame(data=new_data, columns=list(self.columns))
            if isinstance(item, list):
                if item and all(isinstance(x, bool) for x in item):
                    indices = [i for i, flag in enumerate(item) if flag]
                    new_data = {col: [self.data[col][i] for i in indices] for col in self.columns if col in self.data}
                    return MockDataFrame(data=new_data, columns=list(self.columns))
                new_data = {col: list(self.data.get(col, [])) for col in item}
                return MockDataFrame(data=new_data, columns=list(item))
            if isinstance(self.data, dict) and item in self.data:
                col_data = self.data[item]
                return _MockColumn(col_data if isinstance(col_data, list) else [col_data])
            return _MockColumn([])

        def __setitem__(self, item, value):
            if isinstance(value, _MockColumn):
                self.data[item] = list(value.values)
            elif isinstance(value, list):
                self.data[item] = list(value)
            else:
                rows_count = len(self) if len(self) > 0 else (1 if not self.data else 0)
                self.data[item] = [value] * rows_count
            if item not in self.columns:
                self.columns.append(item)
            self.empty = len(self.data) == 0 or len(self) == 0

        def __len__(self):
            if isinstance(self.data, dict) and self.data:
                return max((len(v) for v in self.data.values()), default=0)
            return 0

    class _MockColumnIloc:
        def __init__(self, values):
            self._values = values

        def __getitem__(self, idx):
            return self._values[idx]

    class _MockColumn:
        def __init__(self, values):
            self.values = list(values)
            self.iloc = _MockColumnIloc(self.values)

        def tolist(self):
            return list(self.values)

        def dropna(self):
            return _MockColumn([v for v in self.values if v is not None and not (isinstance(v, float) and v != v)])

        def fillna(self, fill_val=""):
            return _MockColumn([fill_val if (v is None or (isinstance(v, float) and v != v)) else v for v in self.values])

        def astype(self, _t):
            if _t is str or _t == "str":
                return _MockColumn([str(v) for v in self.values])
            if _t is int or _t == "int":
                return _MockColumn([int(v) for v in self.values])
            if _t is bool or _t == "bool":
                return _MockColumn([bool(v) for v in self.values])
            return _MockColumn(list(self.values))

        def replace(self, pat, repl=None, regex=False):
            import re
            if isinstance(pat, dict):
                return _MockColumn([pat.get(v, v) for v in self.values])
            if regex:
                return _MockColumn([re.sub(pat, str(repl), str(v)) for v in self.values])
            return _MockColumn([repl if v == pat else v for v in self.values])

        def apply(self, fn):
            return _MockColumn([fn(v) for v in self.values])

        def map(self, fn):
            if callable(fn):
                return _MockColumn([fn(v) for v in self.values])
            if isinstance(fn, dict):
                return _MockColumn([fn.get(v) for v in self.values])
            return _MockColumn(list(self.values))

        def argsort(self, kind=None):
            return _MockColumn(sorted(range(len(self.values)), key=lambda i: self.values[i]))

        def sum(self):
            return sum(int(v) for v in self.values if v is not None)

        def all(self):
            return all(bool(v) for v in self.values)

        def any(self):
            return any(bool(v) for v in self.values)

        def isin(self, vals):
            s = set(vals)
            return _MockColumn([v in s for v in self.values])

        def unique(self):
            seen = []
            for v in self.values:
                if v not in seen:
                    seen.append(v)
            return seen

        def __eq__(self, other):
            if isinstance(other, _MockColumn):
                return _MockColumn([a == b for a, b in zip(self.values, other.values)])
            return _MockColumn([v == other for v in self.values])

        def __ne__(self, other):
            if isinstance(other, _MockColumn):
                return _MockColumn([a != b for a, b in zip(self.values, other.values)])
            return _MockColumn([v != other for v in self.values])

        def __invert__(self):
            return _MockColumn([not bool(v) for v in self.values])

        def __and__(self, other):
            other_vals = other.values if isinstance(other, _MockColumn) else other
            return _MockColumn([bool(a) and bool(b) for a, b in zip(self.values, other_vals)])

        def __or__(self, other):
            other_vals = other.values if isinstance(other, _MockColumn) else other
            return _MockColumn([bool(a) or bool(b) for a, b in zip(self.values, other_vals)])

        @property
        def str(self):
            col_self = self
            class _StrMethods:
                def strip(self_s):
                    return _MockColumn([str(v).strip() for v in col_self.values])
                def lower(self_s):
                    return _MockColumn([str(v).lower() for v in col_self.values])
                def upper(self_s):
                    return _MockColumn([str(v).upper() for v in col_self.values])
                def contains(self_s, pat, case=True, na=False, regex=True):
                    import re
                    flags = 0 if case else re.IGNORECASE
                    res = []
                    for v in col_self.values:
                        if v is None or (isinstance(v, float) and v != v):
                            res.append(na)
                        else:
                            s = str(v)
                            res.append(bool(re.search(pat, s, flags=flags)) if regex else (pat in s if case else pat.lower() in s.lower()))
                    return _MockColumn(res)
            return _StrMethods()

        def __len__(self):
            return len(self.values)

        def __iter__(self):
            return iter(self.values)

        def __getitem__(self, idx):
            return self.values[idx]

    class MockSeries(dict):
        def __init__(self, data=None, dtype=None, index=None, **kwargs):
            if isinstance(data, dict):
                super().__init__(data)
            elif isinstance(data, (list, tuple)):
                super().__init__({i: v for i, v in enumerate(data)})
            else:
                super().__init__(**kwargs)

        def to_dict(self):
            return dict(self)

        def tolist(self):
            return list(self.values())

        def __getattr__(self, item):
            if item in self:
                return self[item]
            raise AttributeError(f"'MockSeries' object has no attribute '{item}'")

    def _mock_read_sql_query(sql, con, params=None):
        try:
            cur = con.cursor()
            if params:
                cur.execute(sql, params)
            else:
                cur.execute(sql)
            rows = cur.fetchall()
            col_names = [d[0] for d in cur.description] if cur.description else []
            data_dict = {col: [r[i] for r in rows] for i, col in enumerate(col_names)}
            return MockDataFrame(data=data_dict, columns=col_names)
        except Exception:
            return MockDataFrame()

    def _mock_concat(objs, ignore_index=False, axis=0, **kwargs):
        valid = [o for o in objs if o is not None and not getattr(o, "empty", False)]
        if not valid:
            cols = []
            for o in objs:
                for c in getattr(o, "columns", []):
                    if c not in cols:
                        cols.append(c)
            return MockDataFrame(columns=cols)
        all_cols = []
        for o in valid:
            for c in o.columns:
                if c not in all_cols:
                    all_cols.append(c)
        merged_data = {c: [] for c in all_cols}
        for o in valid:
            n = len(o)
            for c in all_cols:
                if c in o.data:
                    merged_data[c].extend(o.data[c])
                else:
                    merged_data[c].extend([None] * n)
        return MockDataFrame(data=merged_data, columns=all_cols)

    mock_pd.DataFrame = MockDataFrame
    mock_pd.Series = MockSeries
    mock_pd.Timestamp = datetime
    mock_pd.isna = lambda x: x is None or (isinstance(x, float) and x != x)
    mock_pd.notna = lambda x: not (x is None or (isinstance(x, float) and x != x))
    mock_pd.concat = _mock_concat
    mock_pd.read_excel = MagicMock(return_value=MockDataFrame())
    mock_pd.read_csv = MagicMock(return_value=MockDataFrame())
    mock_pd.read_sql_query = _mock_read_sql_query
    mock_pd.to_datetime = MagicMock(side_effect=lambda x, **kw: x)
    sys.modules["pandas"] = mock_pd

# Mock sklearn e submódulos
try:
    import sklearn
    import sklearn.pipeline
    import sklearn.svm
    import sklearn.feature_extraction
    import sklearn.feature_extraction.text
    import sklearn.model_selection
    import sklearn.naive_bayes
    import sklearn.ensemble
    import sklearn.metrics
    HAS_REAL_SKLEARN = True
except ImportError:
    mock_sklearn = types.ModuleType("sklearn")
    sys.modules["sklearn"] = mock_sklearn

    for submod, attrs in [
        ("sklearn.pipeline", {"Pipeline": MagicMock()}),
        ("sklearn.svm", {"LinearSVC": MagicMock()}),
        ("sklearn.feature_extraction", {}),
        ("sklearn.feature_extraction.text", {"TfidfVectorizer": MagicMock()}),
        ("sklearn.model_selection", {"StratifiedKFold": MagicMock(), "GridSearchCV": MagicMock()}),
        ("sklearn.naive_bayes", {"MultinomialNB": MagicMock(), "ComplementNB": MagicMock()}),
        ("sklearn.ensemble", {"RandomForestClassifier": MagicMock()}),
        ("sklearn.metrics", {"classification_report": MagicMock(return_value="")}),
    ]:
        m = types.ModuleType(submod)
        for k, v in attrs.items():
            setattr(m, k, v)
        sys.modules[submod] = m
        # Vincula ao módulo pai
        parts = submod.split(".")
        if len(parts) == 2:
            setattr(sys.modules[parts[0]], parts[1], m)
        elif len(parts) == 3:
            if parts[1] in dir(sys.modules[parts[0]]):
                setattr(getattr(sys.modules[parts[0]], parts[1]), parts[2], m)

# 2. Mock seguro de streamlit
try:
    import streamlit as st
except ImportError:
    mock_st = types.ModuleType("streamlit")
    mock_st.session_state = {}
    mock_st.query_params = {}
    
    def _decorator_helper(*args, **kwargs):
        def _wrap(fn):
            fn.clear = MagicMock()
            return fn
        if len(args) == 1 and callable(args[0]) and not kwargs:
            return _wrap(args[0])
        return _wrap

    _decorator_helper.clear = MagicMock()

    mock_st.dialog = _decorator_helper
    mock_st.cache_data = _decorator_helper
    mock_st.cache_resource = _decorator_helper
    mock_st.columns = MagicMock(return_value=[])
    mock_st.markdown = MagicMock()
    mock_st.expander = MagicMock()
    mock_st.info = MagicMock()
    mock_st.warning = MagicMock()
    mock_st.error = MagicMock()
    mock_st.success = MagicMock()
    mock_st.caption = MagicMock()
    mock_st.code = MagicMock()
    mock_st.button = MagicMock(return_value=False)
    mock_st.form_submit_button = MagicMock(return_value=False)
    mock_st.selectbox = MagicMock()
    mock_st.text_input = MagicMock(return_value="")
    mock_st.text_area = MagicMock(return_value="")
    mock_st.link_button = MagicMock()
    mock_st.text = MagicMock()
    mock_st.sidebar = MagicMock()
    mock_st.rerun = MagicMock()
    mock_st.divider = MagicMock()
    mock_st.write = MagicMock()
    mock_st.toast = MagicMock()
    mock_st.subheader = MagicMock()
    mock_st.header = MagicMock()
    mock_st.title = MagicMock()
    mock_st.metric = MagicMock()
    mock_st.dataframe = MagicMock()
    mock_st.tabs = MagicMock(return_value=[])
    mock_st.container = MagicMock()
    mock_st.spinner = MagicMock()
    mock_st.checkbox = MagicMock(return_value=False)
    mock_st.radio = MagicMock()
    mock_st.multiselect = MagicMock(return_value=[])
    mock_st.date_input = MagicMock()
    mock_st.download_button = MagicMock(return_value=False)

    class _MockDeltaGenerator:
        def _button(self, *args, **kwargs):
            return False
        def _form_submit_button(self, *args, **kwargs):
            return False
        def button(self, *args, **kwargs):
            return self._button(*args, **kwargs)
        def form_submit_button(self, *args, **kwargs):
            return self._form_submit_button(*args, **kwargs)

    mock_dg = types.ModuleType("streamlit.delta_generator")
    mock_dg.DeltaGenerator = _MockDeltaGenerator
    mock_st.delta_generator = mock_dg
    
    mock_comp = types.ModuleType("streamlit.components")
    mock_comp_v1 = types.ModuleType("streamlit.components.v1")
    mock_comp_v1.html = MagicMock()
    mock_comp.v1 = mock_comp_v1
    mock_st.components = mock_comp

    sys.modules["streamlit"] = mock_st
    sys.modules["streamlit.delta_generator"] = mock_dg
    sys.modules["streamlit.components"] = mock_comp
    sys.modules["streamlit.components.v1"] = mock_comp_v1

# Mock joblib e spacy
try:
    import joblib
except ImportError:
    mock_joblib = types.ModuleType("joblib")
    mock_joblib.load = MagicMock(return_value=MagicMock())
    mock_joblib.dump = MagicMock()
    sys.modules["joblib"] = mock_joblib

try:
    import spacy
    HAS_REAL_SPACY = True
    try:
        spacy.util.is_package("pt_core_news_sm")
        HAS_REAL_SPACY_PT_MODEL = bool(spacy.util.is_package("pt_core_news_sm"))
    except Exception:
        HAS_REAL_SPACY_PT_MODEL = False
except ImportError:
    mock_spacy = types.ModuleType("spacy")
    mock_nlp = MagicMock()
    mock_doc = MagicMock()
    mock_sents = [MagicMock(text="Bom dia"), MagicMock(text="Computador travando")]
    mock_doc.sents = mock_sents
    mock_nlp.return_value = mock_doc
    mock_spacy.load = MagicMock(return_value=mock_nlp)
    sys.modules["spacy"] = mock_spacy

    mock_lang = types.ModuleType("spacy.lang")
    mock_pt = types.ModuleType("spacy.lang.pt")
    mock_sw = types.ModuleType("spacy.lang.pt.stop_words")
    mock_sw.STOP_WORDS = {"de", "a", "o", "que", "e", "do", "da", "em", "um", "para"}
    mock_pt.stop_words = mock_sw
    mock_lang.pt = mock_pt
    mock_spacy.lang = mock_lang

    sys.modules["spacy.lang"] = mock_lang
    sys.modules["spacy.lang.pt"] = mock_pt
    sys.modules["spacy.lang.pt.stop_words"] = mock_sw

# Mock fuzzywuzzy
try:
    import fuzzywuzzy
except ImportError:
    mock_fuzzy = types.ModuleType("fuzzywuzzy")
    mock_proc = types.ModuleType("fuzzywuzzy.process")
    mock_proc.extractOne = MagicMock(return_value=("Campo Grande", 90))
    mock_fuzzy.process = mock_proc
    sys.modules["fuzzywuzzy"] = mock_fuzzy
    sys.modules["fuzzywuzzy.process"] = mock_proc

# Mock xlsxwriter
try:
    import xlsxwriter
except ImportError:
    mock_xlsx = types.ModuleType("xlsxwriter")
    mock_wb_mod = types.ModuleType("xlsxwriter.workbook")
    mock_wb_mod.Workbook = MagicMock()
    mock_xlsx.Workbook = mock_wb_mod.Workbook
    sys.modules["xlsxwriter"] = mock_xlsx
    sys.modules["xlsxwriter.workbook"] = mock_wb_mod

# Mock openpyxl
try:
    import openpyxl
    HAS_REAL_OPENPYXL = True
except ImportError:
    mock_openpyxl = types.ModuleType("openpyxl")
    mock_openpyxl.Workbook = MagicMock()
    mock_openpyxl.load_workbook = MagicMock()
    mock_styles = types.ModuleType("openpyxl.styles")
    mock_styles.PatternFill = MagicMock()
    mock_styles.Font = MagicMock()
    mock_styles.Alignment = MagicMock()
    mock_styles.Border = MagicMock()
    mock_styles.Side = MagicMock()
    mock_openpyxl.styles = mock_styles
    sys.modules["openpyxl"] = mock_openpyxl
    sys.modules["openpyxl.styles"] = mock_styles

# Mock dotenv
try:
    import dotenv
except ImportError:
    mock_dotenv = types.ModuleType("dotenv")
    mock_dotenv.load_dotenv = MagicMock()
    mock_dotenv.find_dotenv = MagicMock(return_value="")
    mock_dotenv.dotenv_values = MagicMock(return_value={})
    sys.modules["dotenv"] = mock_dotenv

# Mock seguro de requests caso ausente em ambientes sandbox/CI
try:
    import requests
    HAS_REAL_REQUESTS = True
except ImportError:
    class _RequestException(Exception):
        pass

    class _MockHTTPAdapter:
        def __init__(self, *args, **kwargs):
            self.max_retries = kwargs.get("max_retries")

    class _MockCookieJar(dict):
        def set(self, name, value, **kwargs):
            self[name] = value

    class _MockSession:
        def __init__(self):
            self.headers = {}
            self.cookies = _MockCookieJar()
            self.adapters = {}
            self.verify = True

        def mount(self, prefix, adapter):
            self.adapters[prefix] = adapter

        def get(self, *args, **kwargs):
            return MagicMock(status_code=200, text="", content=b"", headers={})

        def post(self, *args, **kwargs):
            return MagicMock(status_code=200, text="", content=b"", headers={})

        def close(self):
            pass

    mock_requests = types.ModuleType("requests")
    mock_requests.Session = _MockSession
    mock_requests.get = MagicMock()
    mock_requests.post = MagicMock()
    mock_requests.put = MagicMock()
    mock_requests.delete = MagicMock()
    mock_requests.head = MagicMock()
    mock_requests.request = MagicMock()
    mock_requests.RequestException = _RequestException

    mock_req_exc = types.ModuleType("requests.exceptions")
    mock_req_exc.RequestException = _RequestException
    mock_req_exc.ConnectionError = _RequestException
    mock_req_exc.Timeout = _RequestException
    mock_req_exc.HTTPError = _RequestException
    mock_req_exc.SSLError = _RequestException

    mock_req_adapters = types.ModuleType("requests.adapters")
    mock_req_adapters.HTTPAdapter = _MockHTTPAdapter

    mock_req_packages = types.ModuleType("requests.packages")
    mock_req_urllib3 = types.ModuleType("requests.packages.urllib3")
    mock_req_urllib3.disable_warnings = MagicMock()
    mock_req_packages.urllib3 = mock_req_urllib3

    mock_requests.exceptions = mock_req_exc
    mock_requests.adapters = mock_req_adapters
    mock_requests.packages = mock_req_packages

    sys.modules["requests"] = mock_requests
    sys.modules["requests.exceptions"] = mock_req_exc
    sys.modules["requests.adapters"] = mock_req_adapters
    sys.modules["requests.packages"] = mock_req_packages
    sys.modules["requests.packages.urllib3"] = mock_req_urllib3

# 3. Mock de keyring (cofre de senhas)
try:
    import keyring
except ImportError:
    mock_keyring = types.ModuleType("keyring")
    _in_memory_keys = {}
    mock_keyring.get_password = lambda service, username: _in_memory_keys.get(f"{service}:{username}")
    mock_keyring.set_password = lambda service, username, pwd: _in_memory_keys.update({f"{service}:{username}": pwd})
    mock_keyring.delete_password = lambda service, username: _in_memory_keys.pop(f"{service}:{username}", None)
    sys.modules["keyring"] = mock_keyring

# 4. Mock de schedule
_mock_module_if_missing("schedule", {
    "every": MagicMock(return_value=MagicMock()),
    "run_pending": MagicMock(),
    "get_jobs": MagicMock(return_value=[]),
    "clear": MagicMock(),
})

# 5. Mock de ldap3
class _MockLDAPConnection:
    def __init__(self, *args, **kwargs):
        self.bound = False
        self.result = {"description": "Invalid credentials"}
    def bind(self):
        return False
    def unbind(self):
        self.bound = False

_mock_module_if_missing("ldap3", {
    "Server": MagicMock(),
    "Connection": _MockLDAPConnection,
    "ALL": "ALL",
    "SUBTREE": "SUBTREE",
    "NTLM": "NTLM",
    "SIMPLE": "SIMPLE",
})
_mock_module_if_missing("ldap3.core", {})
_mock_module_if_missing("ldap3.core.exceptions", {
    "LDAPException": Exception,
})
def _mock_escape_filter_chars(val: str) -> str:
    return str(val).replace('\\', r'\5c').replace('*', r'\2a').replace('(', r'\28').replace(')', r'\29').replace('\x00', r'\00')
_mock_module_if_missing("ldap3.utils", {})
_mock_module_if_missing("ldap3.utils.conv", {
    "escape_filter_chars": _mock_escape_filter_chars,
})

# 6. Mock de icalendar
_mock_module_if_missing("icalendar", {
    "Calendar": MagicMock(),
    "Event": MagicMock(),
})

# 7. Mock de psycopg2
_mock_module_if_missing("psycopg2", {
    "connect": MagicMock(),
})
_mock_module_if_missing("psycopg2.extras", {
    "RealDictCursor": MagicMock(),
})

# 7b. Mock de itsdangerous e selenium caso ausentes no host
try:
    import itsdangerous
except ImportError:
    import json
    import base64
    import hmac
    import hashlib
    import time as _time

    class _SignatureExpired(Exception):
        pass

    class _BadSignature(Exception):
        pass

    class _URLSafeTimedSerializer:
        def __init__(self, secret_key, salt="default"):
            self.secret_key = str(secret_key).encode()
            self.salt = str(salt).encode()

        def dumps(self, obj):
            payload = {"d": obj, "t": _time.time()}
            raw = base64.urlsafe_b64encode(json.dumps(payload).encode()).decode()
            sig = hmac.new(self.secret_key + self.salt, raw.encode(), hashlib.sha256).hexdigest()
            return f"{raw}.{sig}"

        def loads(self, token, max_age=None):
            if not isinstance(token, str) or "." not in token:
                raise _BadSignature("Invalid token format")
            raw, sig = token.rsplit(".", 1)
            expected = hmac.new(self.secret_key + self.salt, raw.encode(), hashlib.sha256).hexdigest()
            if not hmac.compare_digest(sig, expected):
                raise _BadSignature("Bad signature")
            try:
                payload = json.loads(base64.urlsafe_b64decode(raw.encode()).decode())
            except Exception as e:
                raise _BadSignature("Corrupted payload") from e
            if max_age is not None and (_time.time() - payload.get("t", 0)) > max_age:
                raise _SignatureExpired("Token expired")
            return payload.get("d")

    _mock_module_if_missing("itsdangerous", {
        "URLSafeTimedSerializer": _URLSafeTimedSerializer,
        "SignatureExpired": _SignatureExpired,
        "BadSignature": _BadSignature,
    })

_mock_module_if_missing("selenium", {"webdriver": MagicMock()})
_mock_module_if_missing("selenium.webdriver", {"Chrome": MagicMock(), "ChromeOptions": MagicMock()})
_mock_module_if_missing("selenium.webdriver.common", {})
_mock_module_if_missing("selenium.webdriver.common.by", {"By": MagicMock()})
_mock_module_if_missing("selenium.webdriver.common.keys", {"Keys": MagicMock()})
_mock_module_if_missing("selenium.webdriver.chrome", {})
_mock_module_if_missing("selenium.webdriver.chrome.options", {"Options": MagicMock()})
_mock_module_if_missing("selenium.webdriver.chrome.service", {"Service": MagicMock()})
_mock_module_if_missing("selenium.webdriver.support", {})
_mock_module_if_missing("selenium.webdriver.support.ui", {"WebDriverWait": MagicMock()})
_mock_module_if_missing("selenium.webdriver.support.expected_conditions", {})
_mock_module_if_missing("selenium.common", {})
_mock_module_if_missing("selenium.common.exceptions", {
    "TimeoutException": Exception,
    "WebDriverException": Exception,
    "NoSuchElementException": Exception,
})
_mock_module_if_missing("webdriver_manager", {})
_mock_module_if_missing("webdriver_manager.chrome", {"ChromeDriverManager": MagicMock()})

import unicodedata as _unicodedata
_mock_module_if_missing("unidecode", {
    "unidecode": lambda s: "".join(
        c for c in _unicodedata.normalize("NFD", str(s)) if _unicodedata.category(c) != "Mn"
    ),
})
_mock_module_if_missing("pdfplumber", {
    "open": MagicMock(),
})
_mock_module_if_missing("playwright", {})
_mock_module_if_missing("playwright.sync_api", {"sync_playwright": MagicMock()})
_mock_module_if_missing("playwright.async_api", {"async_playwright": MagicMock()})

# 8. Mock de bs4 (BeautifulSoup)
try:
    import bs4
except ImportError:
    import re
    import html as html_lib

    class MockTag:
        def __init__(self, name, attrs=None, **kwargs):
            self.name = name
            self.attrs = attrs or {}
            self.attrs.update(kwargs)

        def get(self, key, default=None):
            return self.attrs.get(key, default)

        def __getitem__(self, key):
            return self.attrs[key]

        def __setitem__(self, key, value):
            self.attrs[key] = value

        def decompose(self):
            pass

        def replace_with(self, new_tag):
            pass

        def find_all(self, *args, **kwargs):
            return []

        def __str__(self):
            attrs_str = " ".join(f'{k}="{v}"' for k, v in self.attrs.items())
            return f"<{self.name} {attrs_str} />" if attrs_str else f"<{self.name} />"

    class MockSoup:
        def __init__(self, html="", parser=None):
            self.html = str(html) if html else ""

        def new_tag(self, name, **kwargs):
            attrs = kwargs.get("attrs", {})
            for k, v in kwargs.items():
                if k != "attrs":
                    attrs[k] = v
            return MockTag(name, attrs=attrs)

        def find_all(self, *args, **kwargs):
            # Procura tags básicas baseadas no nome ou predicado
            if args:
                target = args[0]
                # Suporta lista de tags como ["i", "span"]
                tag_names = target if isinstance(target, (list, tuple)) else [target]

                if any(t == "i" for t in tag_names):
                    matches = []
                    for m in re.finditer(r'<i(\s+[^>]*)?>.*?</i>|<i(\s+[^>]*)?/>', self.html, flags=re.DOTALL | re.IGNORECASE):
                        attrs_raw = m.group(1) or ""
                        attrs = {}
                        for attr_match in re.finditer(r'([a-zA-Z0-9_-]+)=[\'"]([^\'"]*)[\'"]', attrs_raw):
                            attrs[attr_match.group(1)] = html_lib.unescape(attr_match.group(2))
                        class MockI(MockTag):
                            def __init__(self, full, attrs_dict, soup_ref):
                                super().__init__("i", attrs_dict)
                                self.full = full
                                self.soup_ref = soup_ref
                            def decompose(self):
                                self.soup_ref.html = self.soup_ref.html.replace(self.full, "")
                        matches.append(MockI(m.group(0), attrs, self))
                    if target == "i" or (isinstance(target, (list, tuple)) and set(target) == {"i"}):
                        return matches
                    if isinstance(target, (list, tuple)):
                        return matches
                
                if "div" in tag_names and kwargs.get("class_") == "imagePlugin":
                    matches = []
                    pattern = re.compile(r'<div([^>]*class=[\'"][^\'"]*imagePlugin[^\'"]*[\'"][^>]*)>(.*?)</div>', re.DOTALL | re.IGNORECASE)
                    for m in pattern.finditer(self.html):
                        attrs_raw = m.group(1)
                        full = m.group(0)
                        attrs = {}
                        for attr_match in re.finditer(r'([a-zA-Z0-9_-]+)=[\'"]([^\'"]*)[\'"]', attrs_raw):
                            attrs[attr_match.group(1)] = html_lib.unescape(attr_match.group(2))
                        
                        class MockDiv(MockTag):
                            def __init__(self, full_str, attrs_dict, soup_ref):
                                super().__init__("div", attrs_dict)
                                self.full_str = full_str
                                self.soup_ref = soup_ref
                            def replace_with(self, new_content):
                                self.soup_ref.html = self.soup_ref.html.replace(self.full_str, str(new_content))

                        matches.append(MockDiv(full, attrs, self))
                    return matches

                if "div" in tag_names and kwargs.get("class_") == "sp-video-embed":
                    matches = []
                    pattern = re.compile(r'<div([^>]*class=[\'"][^\'"]*sp-video-embed[^\'"]*[\'"][^>]*)>(.*?)</div>', re.DOTALL | re.IGNORECASE)
                    for m in pattern.finditer(self.html):
                        attrs_raw = m.group(1)
                        full = m.group(0)
                        attrs = {}
                        for attr_match in re.finditer(r'([a-zA-Z0-9_-]+)=[\'"]([^\'"]*)[\'"]', attrs_raw):
                            attrs[attr_match.group(1)] = html_lib.unescape(attr_match.group(2))
                        
                        class MockVideoDiv(MockTag):
                            def __init__(self, full_str, attrs_dict, soup_ref):
                                super().__init__("div", attrs_dict)
                                self.full_str = full_str
                                self.soup_ref = soup_ref
                            def replace_with(self, new_content):
                                self.soup_ref.html = self.soup_ref.html.replace(self.full_str, str(new_content))

                        matches.append(MockVideoDiv(full, attrs, self))
                    return matches
                
                if "img" in tag_names:
                    matches = []
                    for m in re.finditer(r'<img(\s+[^>]*)?>', self.html, flags=re.IGNORECASE):
                        attrs_raw = m.group(1) or ""
                        full = m.group(0)
                        attrs = {}
                        for attr_match in re.finditer(r'([a-zA-Z0-9_-]+)=[\'"]([^\'"]*)[\'"]', attrs_raw):
                            attrs[attr_match.group(1)] = html_lib.unescape(attr_match.group(2))
                        
                        class MockImg(MockTag):
                            def __init__(self, full_str, attrs_dict, soup_ref):
                                super().__init__("img", attrs_dict)
                                self.full_str = full_str
                                self.soup_ref = soup_ref
                            def decompose(self):
                                self.soup_ref.html = self.soup_ref.html.replace(self.full_str, "")
                        matches.append(MockImg(full, attrs, self))
                    return matches

            # Se for função de predicado (como controldata_divs)
            if args and callable(args[0]):
                pred = args[0]
                matches = []
                pattern = re.compile(r'<div([^>]*controldata[^>]*)>(.*?)</div>', re.DOTALL | re.IGNORECASE)
                for m in pattern.finditer(self.html):
                    attrs_raw = m.group(1)
                    full = m.group(0)
                    attrs = {}
                    # Captura tanto 'attr="valor"' quanto 'attr=\'valor\''
                    for attr_match in re.finditer(r'([a-zA-Z0-9_-]+)=(?:"([^"]*)"|\'([^\']*)\')', attrs_raw):
                        val = attr_match.group(2) if attr_match.group(2) is not None else attr_match.group(3)
                        attrs[attr_match.group(1)] = html_lib.unescape(val)
                    
                    class MockPredDiv(MockTag):
                        def __init__(self, full_str, attrs_dict, soup_ref):
                            super().__init__("div", attrs_dict)
                            self.full_str = full_str
                            self.soup_ref = soup_ref
                        def replace_with(self, new_content):
                            self.soup_ref.html = self.soup_ref.html.replace(self.full_str, str(new_content))

                    tag_obj = MockPredDiv(full, attrs, self)
                    if pred(tag_obj):
                        matches.append(tag_obj)
                return matches

            return []

        def __str__(self):
            return self.html

    mock_bs4 = types.ModuleType("bs4")
    mock_bs4.BeautifulSoup = MockSoup
    sys.modules["bs4"] = mock_bs4


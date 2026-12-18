🌐 **Language / Idioma:** **English** | [Português (PT-BR)](pipeline_ia_classificacao_tags.pt-BR.md)

# Artificial Intelligence Pipeline and TAG Classification

> **Main Module:** [`src/tag_classifier.py`](../../src/tag_classifier.py)  
> **Unit Tests:** [`tests/unit/test_ml_champion_pipeline.py`](../../tests/unit/test_ml_champion_pipeline.py) | [`tests/unit/test_tag_classifier.py`](../../tests/unit/test_tag_classifier.py)

<!-- doc-ref: src/tag_classifier.py::preclean_raw_text -->
<!-- doc-ref: src/tag_classifier.py::clean_texts_batch -->
<!-- doc-ref: src/tag_classifier.py::compose_ticket_text -->
<!-- doc-ref: src/tag_classifier.py::train_champion_model -->
<!-- doc-ref: src/tag_classifier.py::train_and_tune_model -->
<!-- doc-ref: src/tag_classifier.py::predict_tags -->

---

## 🎯 1. AI Engine Overview

The Bancada STI System uses supervised Machine Learning to automatically categorize IT tickets (assigning technical TAGs such as `IMPRESSORA`, `HARDWARE`, `REDE`, `SISTEMAS`, `SENHAS`, `TELEFONIA`, etc.).

The pipeline was designed with a two-tier architecture:
1. **Tier 1 — Fast Routine Training (Champion Model):** Direct instantiation of the best architecture found by GridSearchCV. Runs on every orchestrator cycle in ~0.1s to 0.5s, eliminating the old multi-minute bottleneck per cycle.
2. **Tier 2 — Periodic Deep Recalibration (GridSearchCV):** Exhaustive sweep of hyperparameters and competing algorithms executed monthly by `BancadaCronDaemon` or on demand manually via the UI.

---

## 🏎️ 2. Batch spaCy Preprocessing Acceleration

Text preprocessing uses spaCy's `pt_core_news_sm` model, applying the following high-performance optimizations:

- **Disabling Heavy Components:**
  ```python
  nlp = spacy.load("pt_core_news_sm", disable=["parser", "ner"])
  ```
- **Batch Processing (`nlp.pipe`):**
  The `clean_texts_batch(texts, batch_size=256)` function processes hundreds of texts simultaneously in spaCy's internal C loop, instead of lemmatizing text by text via individual calls.
- **Preservation of IT Jargon and Technical Entities:**
  Smart regex substitutions protect IP addresses (`enderecoip`), hardware components (`ssd`, `memoriaram`, `placadevideo`), supplies (`toner`, `fusor`), and error codes before punctuation removal.

---

## 🧬 3. Feature Enrichment (`compose_ticket_text`)

To prevent misclassifications caused by short descriptions (e.g., *"não funciona"* or *"trocar"*), the `compose_ticket_text()` function unifies multiple dimensions of the ticket:

```python
def compose_ticket_text(row: dict) -> str:
    titulo = str(row.get("Título") or "").strip()
    unidade = str(row.get("Unidade") or "").strip()
    descricao = str(row.get("Descrição") or "").strip()
    comentarios = str(row.get("Comentarios_Limpos") or "").strip()
    
    parts = []
    if titulo:
        parts.append(titulo)
    if unidade:
        parts.append(unidade)
    if descricao:
        parts.append(descricao)
    if comentarios:
        parts.append(comentarios)
        
    return " ".join(parts)
```

This combination provides crucial context to the classifier (for example, the presence of the unit *"Cartório da 1ª Vara"* or *"Gráfica"* helps disambiguate printer or network tickets).

---

## 🏆 4. Champion Model Architecture (`train_champion_model`)

Empirical results from continuous tuning revealed that the winning model with the highest accuracy (*weighted F1-Score ~ 0.8423*) consists of:

```python
from sklearn.pipeline import Pipeline
from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.svm import LinearSVC

champion_pipeline = Pipeline([
    ('tfidf', TfidfVectorizer(
        ngram_range=(1, 2),
        max_df=0.7,
        min_df=1,
        strip_accents='unicode'
    )),
    ('clf', LinearSVC(
        C=1.0,
        class_weight='balanced',
        random_state=42,
        dual=False
    ))
])
```

### Technical Characteristics:
- **`ngram_range=(1, 2)`:** Captures essential unigrams and bigrams (e.g., *"tela azul"*, *"cabo de rede"*, *"troca de toner"*).
- **`class_weight='balanced'`:** Compensates for natural class imbalance (classes with few tickets are not ignored by the classifier).
- **`dual=False`:** Preferred for problems with more instances than features, reducing convergence time.

---

## ⚙️ 5. Monthly Deep Recalibration (`--tune` / Cron Daemon)

Exhaustive fine-tuning runs via `retrain_and_tune_model_job()`:
- Compares 4 algorithm families: `LinearSVC`, `RandomForestClassifier`, `MultinomialNB`, and `ComplementNB`.
- Cross-validation with `StratifiedKFold(n_splits=5)`.
- Parallelism with dynamic `n_jobs` based on the CPU cores available in the container.
- Saves the trained model to `models/champion_model.joblib` and performance metrics to the database.

### How to Trigger Manually via Terminal:
```bash
docker exec bancada_streamlit_app python src/tag_classifier.py --tune
```

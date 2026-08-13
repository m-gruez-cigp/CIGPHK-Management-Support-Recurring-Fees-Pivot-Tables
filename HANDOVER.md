# Handover (2026-08-11, état courant)

## État global vérifié
- Dernier run complet: **`198 passed`**.
- EXE rebuild + smoke-launch confirmés après les derniers changements.
- La formule active reste: **`HKD Equiv = Trade Amount × FX (Mapping.xlsx / Sheet1 / HKD per 1 unit)`**.
- Cette formule s’applique de façon cohérente dans:
  - `Table Export (enriched)` (colonne `HKD Equiv`)
  - le pivot `Output` (colonnes B/C et G/I)
- L’ancienne logique **FX × Cashflow** est supersedée.

## Boutons GUI (état actuel)
- **Generate Output**:
  1. exécute Check + Generate,
  2. écrit le workbook Issues,
  3. génère/écrase le workbook de sortie dans `03_Output`,
  4. conserve les messages Fatal/Reviewable/Warning/Info + résumés manuels.
- **Apply Control Splits**:
  - relit uniquement le workbook déjà présent en `03_Output`,
  - reprend les `Split %` actuellement écrits dans `Control`,
  - applique l’auto-balance 2-RM si nécessaire,
  - réécrit `Control` **et** `Output` en place,
  - laisse `Table Export (enriched)` et `Sheet1` inchangés.

## Header resolution (robustesse)
- Matching primaire: exact normalisé (insensible casse/espaces, synonymes).
- Fallback fuzzy activé si exact introuvable.
- Règle de sûreté: fuzzy accepté seulement si un seul candidat.
- Si ambigu (>=2 candidats à même distance): pas de guess.
- Quand un fuzzy est utilisé, un message visible est émis (Warning sur mandatory, sinon Info).

## Règle Control splits
- Portfolio partagé par exactement 2 RMs:
  - le 2e split est auto-calculé `100 - premier`.
- Portfolio partagé par 3+ RMs:
  - pas d’auto-balance.
- Somme != 100% reste **Reviewable**, jamais Fatal, et est maintenant visible à l’utilisateur.
- Les groupes de splits dans `Control` ont maintenant une bordure bleue sous la dernière ligne de chaque portefeuille.

## Workbook de sortie (tabs exacts + rôle)
1. **Table Export (enriched)**: copie enrichie (colonnes source + colonnes générées, dont `HKD Equiv`).
2. **Sheet1**: snapshot de `Mapping.xlsx` post-append.
3. **Control**: table éditable des splits RM par portfolio partagé.
4. **Output**: pivot final (RM en A:C, Mandate en G:I).

## État courant pour reprise rapide (source unique)
- **Pivot 1 (RM)**: A=`Row Labels`, B=`Sum of HKD Equiv`, C=`Sum of HKD Equiv (RM Split)`.
- **Pivot 2 (Mandate)**: structure **Mandate -> RM -> Fee type** avec colonnes:
  - G=`Mandate`
  - H=`RM`
  - I=`Fee type`
  - J=`Sum of HKD Equiv`
  - K=`Sum of HKD Equiv (RM Split)`
- Ordre Mandate fixe: **Advisory, Discretionary, Execution Only**.
- Ordre RM (dans les deux pivots): **une seule liste alphabétique** mélangeant noms solo et labels partagés (aucun tiering solo/shared), avec exception absolue: **Sebastien Waefler (Sebastien W.)** toujours dernier.
- Table de priorité des labels partagés: constante **`_RM_LABEL_PRIORITY`** dans **`src/splits.py`** (en haut de fichier).
  - Entrées actuelles:
    - Nicolas Staerkle (Nicolas St.) avant Xuan-Lam Nguyen Tang (Xuan-Lam NT)
    - Xuan-Lam Nguyen Tang (Xuan-Lam NT) avant Philippe Herminjard (Philippe Herminjard)
  - Fallback pour paires non listées: **ordre alphabétique**.
  - Séparateur exact du label combiné: **`" & "`** (via `config.RM_GROUP_SEPARATOR`).
- Correctif split Pivot 2 appliqué: les lignes partagées alimentent désormais **uniquement K (`Sum of HKD Equiv (RM Split)`)** au niveau RM/Fee, et **n’alimentent plus J** à ce niveau (suppression de l’effet de soustraction perçu lors d’une modif de split dans Control).
- Exclusion Withdrawal: confirmée end-to-end; exclue des deux pivots, conservée dans **Table Export (enriched)**, et une ligne Info reporte le nombre exclu.
- Tests: **209 passed** (suite complète).

## Points déjà clos
1. Références Cashflow restantes auditées; elles ne pilotent pas le calcul pivot/HKD Equiv.
2. Lecture fixe `column=1` dans `validate.py` confirmée diagnostic only.
3. Mandate pivot ajouté et testé.
4. Apply Control Splits recontruit maintenant les deux pivots avec les valeurs actuelles de `Control`.
5. Les écarts de split `!= 100%` sont visibles et non bloquants.
6. Le libellé de fee type a été rendu plus robuste aux variantes casse/espaces.
7. Les lignes sans `Transaction type` dans les données sont désormais bloquées plus tôt.

## Outstanding explicite pour prochain chat (non résolu)
1. **Blank Counter portfolio réel** (hors trailing totals row) est encore classé **Fatal** et bloque `Generate Output`; attendu: **Reviewable**, routage vers `UNASSIGNED`, et présence dans une section **Problem Rows** du tab `Control`.
2. **Pivot 2 labels partagés par Mandate**: objectif = afficher le label combiné 2-RM sous chaque Mandate comme Pivot 1; **état actuel: non atteint** (Pivot 2 affiche des lignes RM membre individuelles, pas le label combiné partagé).
3. **Invariant Grand Total B == Grand Total C après correctif Pivot 2**: à documenter/valider explicitement côté logique métier Pivot 2; le grand total reste réconcilié au niveau report, mais la contribution J/K au niveau RM partagé a changé et doit être confirmée selon la règle attendue.

## Current state (2026-08-12, latest session)
- Full suite last run: **214 passed**. EXE was rebuilt and smoke-launched successfully.
- Currency resolution chain: populated `Currency (price)` -> three-letter ISO token from `Account` -> Reviewable Problem Row and `UNASSIGNED` routing when unresolved. An Info issue reports the number of Account-fallback rows.
- The only file-level source requirement is an amount source: `Trade Amount`, or both `Amount` and `Unit price`. `Counter portfolio`, `Transaction date`, `Transaction type`, `Currency (price)`, and `Account` are optional; blank values on populated rows are Reviewable and create Problem Rows.
- Pivot 2 is `Mandate -> RM -> Fee type`: G=`Mandate`, H=`RM`, I=`Fee type`, J=`Sum of HKD Equiv`, K=`Sum of HKD Equiv (RM Split)`. RM ordering is a single alphabetical solo/shared list; `Sebastien Waefler (Sebastien W.)` is pinned last. Shared labels use `canonical_group_label` / `split_group_label` in `src/splits.py`, `_RM_LABEL_PRIORITY`, and exact separator `" & "` (`config.RM_GROUP_SEPARATOR`).
- Withdrawal rows are excluded from both pivots and retained in `Table Export (enriched)`; trailing totals-row detection and skipping work.
- HKD Equiv has one calculation point: `src/enrich.py`, `build_enriched_row` (`hkd_equivalent = local_amount * fx`).
- Per-row Counter portfolio resolution: `src/enrich.py`, `build_enriched_row`, via `parse_counter_portfolio`. Control Problem Rows writer: `src/writer.py`, `_write_control_problem_rows`.

## Inconclusive / unverified
- Month B's visible-column-E Counter portfolio non-detection could not be reproduced because only one workbook is available in `01_Input` at a time. The available workbook has a literal visible, unmerged E1 header.
- Month C's missing-`Currency (price)` layout and Account format are unavailable; both remain unexplained and unverified.

## Outstanding (not started)
1. Counter portfolio fallback chain via `Tags`, then `Portfolio name`.
2. Negate amounts for rows whose `Description` contains `Reversal`.

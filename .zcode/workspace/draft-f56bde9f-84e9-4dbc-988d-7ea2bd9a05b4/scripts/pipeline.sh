#!/usr/bin/env bash
# Full pipeline of the 2027 business plan: model -> verification -> three deliverable workbooks -> three Word documents
# (the growth justification, the text of the business plan with its sections 2-6 written in, and the speech for its defence)
# -> the branch form «ТЭП (2)» with the revised headcount of 2027.
# usage: bash scripts/pipeline.sh     (from the root of the workspace)
set -euo pipefail
PY=/c/Users/ilayl/.zcode/preinstalled-tools/production/bin/zcode-python
"$PY" -I scripts/bp_build.py inputs/bp2027.xlsx inputs/calc4/calc_v2.xlsx work/build.xlsx inputs/dop/mz_analiz.xlsx > work/build_log.txt 2>&1
# the hand edits of the branch in the delivered main workbook (the signatures, the tail of ВП2026) go over the new model
"$PY" -I scripts/branch_edits.py inputs/branch_edits_2026-12-13/delivered_2026-12-09.xlsx inputs/branch_edits_2026-12-13/returned_2026-12-13.xlsx work/build.xlsx work/branch_edits.txt > work/branch_edits_stdout.txt 2>&1
"$PY" -I scripts/recalc.py work/build.xlsx work/build_recalc.xlsx > work/recalc_log.txt 2>&1
"$PY" -I scripts/bp/verify.py work/build_recalc.xlsx work/build.registry.json work/verify_final.txt > work/verify_stdout.txt 2>&1
"$PY" -I scripts/split_workbook.py work/build.xlsx work/build_recalc.xlsx inputs/bp2027.xlsx work/main_raw.xlsx work/calc_raw.xlsx work/mz_raw.xlsx > work/split_log.txt 2>&1
"$PY" -I scripts/inject_cache.py work/calc_raw.xlsx work/build_recalc.xlsx work/calc_final.xlsx > work/inject_log.txt 2>&1
"$PY" -I scripts/inject_cache.py work/mz_raw.xlsx work/build_recalc.xlsx work/mz_final.xlsx >> work/inject_log.txt 2>&1
"$PY" -I scripts/recalc.py work/main_raw.xlsx work/main_recalc.xlsx > work/recalc_main_log.txt 2>&1
"$PY" -I scripts/inject_cache.py work/main_raw.xlsx work/main_recalc.xlsx work/main_final.xlsx >> work/inject_log.txt 2>&1
"$PY" -I scripts/check_split.py work/main_final.xlsx work/build.xlsx work/build_recalc.xlsx inputs/bp2027.xlsx work/check_split.txt > work/check_split_stdout.txt 2>&1
"$PY" -I scripts/doc_content.py work/build_recalc.xlsx work/build.registry.json work/doc_content.json > work/doc_log.txt 2>&1
node scripts/docx/render.js work/doc_content.json "out/Обоснование_темпов_роста_2027_Бубны.docx" > work/render_log.txt 2>&1
"$PY" -I scripts/bp_text.py inputs/v3/bp2027_text_v3.docx work/build_recalc.xlsx "out/Бизнес план 2027 год в3_updated.docx" > work/bp_text_log.txt 2>&1
"$PY" -I scripts/speech_doc.py work/build_recalc.xlsx work/speech_content.json > work/speech_log.txt 2>&1
node scripts/docx/speech.js work/speech_content.json "out/Речь_защита_БП_2027_Бубны.docx" >> work/speech_log.txt 2>&1
cp work/main_final.xlsx "out/БП_2027_Бубны.xlsx"
cp work/calc_final.xlsx "out/БП_2027_Бубны_расчёт.xlsx"
cp work/mz_final.xlsx "out/Расчёт_материальных_затрат_2027_Бубны.xlsx"
# the branch form with the headcount of 2027 of the revision (one cell: the revenue and the value added per a worker follow)
"$PY" -I scripts/revise_form.py inputs/forma4/forma_sh_2026-2030_filled.xlsx work/form_final.xlsx > work/form_log.txt 2>&1
cp work/form_final.xlsx "out/Форма_сх_ТЭП2_2026-2030_Бубны.xlsx"
echo "pipeline OK: verify $(grep -c '^OK' work/verify_final.txt) OK / $(grep -c '^FAIL' work/verify_final.txt) FAIL; $(tail -1 work/check_split.txt); $(head -1 work/speech_log.txt)"
echo "hand edits of the branch: $(sed -n 2p work/branch_edits.txt); form: $(cat work/form_log.txt)"

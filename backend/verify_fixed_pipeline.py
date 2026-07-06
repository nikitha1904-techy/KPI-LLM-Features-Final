from pathlib import Path
import pandas as pd

from pipeline import SAMPLE_DIR, TOP_N, load_ontology_file, run_dynamic_pipeline, validate_reference_output


def main() -> None:
    output_dir = Path('runs/verification_output')
    excel_path, _, metadata = run_dynamic_pipeline(
        [SAMPLE_DIR / 'report_a.json', SAMPLE_DIR / 'report_b.json'],
        SAMPLE_DIR / 'life_annuity_actuarial_reserving_kpi_ontology.xlsx',
        output_dir,
        run_llm=False,
    )

    xls = pd.ExcelFile(excel_path)
    print('Generated:', excel_path)
    print('Metadata:', metadata)

    checks = validate_reference_output(excel_path)
    print('Dynamic workbook checks:', checks)

    required_final_sheets = {
        '1. Summary', '2. All Comparisons', '3. Best Mapping', '4. Common Ontology',
        '5. Step4 Definition Validation', '6. Step5 Pairwise Check', 'LLM Pairwise Formula Check',
        'Best Mapping - EB Details', 'Best Mapping - Worksite', 'RW Missing KPI Summary',
        'EB Mapped Ontology KPIs', 'EB Missing Ontology KPIs', 'EB LLM Missing KPI Recs',
        'Worksite Mapped Ontology KPIs', 'Worksite Missing Ontology KPIs',
        'Worksite LLM Missing KPI Recs',
    }
    missing = sorted(required_final_sheets - set(xls.sheet_names))
    assert not missing, f'Missing final workflow sheets: {missing}'

    extracted = pd.read_excel(excel_path, sheet_name='Extracted_Report_KPIs')
    ontology = load_ontology_file(SAMPLE_DIR / 'life_annuity_actuarial_reserving_kpi_ontology.xlsx')
    formula_mapping = pd.read_excel(excel_path, sheet_name='Formula_Mapping')
    best5 = pd.read_excel(excel_path, sheet_name='Best_5_Matches')
    best = pd.read_excel(excel_path, sheet_name='3. Best Mapping')

    assert len(formula_mapping) == len(extracted) * len(ontology), 'Formula_Mapping row count is not Cartesian.'
    assert len(best5) == len(extracted) * min(TOP_N, len(ontology)), 'Best_5_Matches row count is wrong.'
    assert len(best) == len(extracted), 'Best Mapping row count does not equal extracted KPI count.'
    assert not best['Report Col Name'].astype(str).str.contains('>').any(), 'Output KPI names should not use > hierarchy prefixes.'

    reference = SAMPLE_DIR / 'final_output_with_all_steps_reference.xlsx'
    if reference.exists():
        old = pd.read_excel(reference, sheet_name='3. Best Mapping')
        merged = best.merge(old, on=['Report A', 'Report Col Name'], how='inner', suffixes=('_new', '_old'))
        same_ontology = (merged['Ontology KPI Name_new'] == merged['Ontology KPI Name_old']).sum()
        same_score = (merged['similarity_score_new'].astype(float).round(1) == merged['similarity_score_old'].astype(float).round(1)).sum()
        assert len(merged) == len(old), f'Only {len(merged)}/{len(old)} reference best-mapping keys matched.'
        assert same_ontology == len(old), f'Ontology match mismatch: {same_ontology}/{len(old)}.'
        assert same_score == len(old), f'Score mismatch: {same_score}/{len(old)}.'
        print(f'Reference best mapping match: ontology={same_ontology}/{len(old)}, score={same_score}/{len(old)}')

    print('PASS: fixed pipeline generated the full final workflow workbook and matched the sample reference best mappings.')


if __name__ == '__main__':
    main()

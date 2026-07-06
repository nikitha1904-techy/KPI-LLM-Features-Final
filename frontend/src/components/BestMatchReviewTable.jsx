import React, { useMemo, useState } from 'react';
import { Search, Save, Check, Download } from 'lucide-react';

export default function BestMatchReviewTable({
  title = 'Best Match Review',
  description = 'Review auto-selected ontology mappings, override the ontology KPI when required, add human notes, and submit final mappings.',
  rows = [],
  ontologyOptions = [],
  onRowUpdate,
  onSubmit,
  onDownloadFeedback,
  submitStatus = ''
}) {
  const [search, setSearch] = useState('');

  const filteredRows = useMemo(() => {
    const term = search.trim().toLowerCase();
    if (!term) return rows;
    return rows.filter((row) => {
      return [
        row.reportName,
        row.reportKpi,
        row.autoOntologyKpi,
        row.finalOntologyKpi,
        row.reviewerStatus,
        row.reviewerNotes
      ].some((value) => String(value || '').toLowerCase().includes(term));
    });
  }, [rows, search]);

  const handleOntologyChange = (id, value) => {
    onRowUpdate(id, 'humanSelectedOntologyKpi', value);
    onRowUpdate(id, 'finalOntologyKpi', value || rows.find(r => r.id === id)?.autoOntologyKpi || '');
  };

  return (
    <div className="output-table-container">
      <div className="table-meta-header">
        <div className="title-desc-block">
          <h2 className="workspace-tab-title">{title}</h2>
          <p className="workspace-tab-desc">{description}</p>
        </div>

        <div className="table-actions-row">
          <div className="search-box-react">
            <Search className="search-icon-react" size={16} />
            <input
              type="text"
              placeholder="Search best mappings..."
              value={search}
              onChange={(e) => setSearch(e.target.value)}
            />
          </div>
          <button type="button" className="btn btn-primary btn-sm" onClick={onSubmit} disabled={!rows.length}>
            <Save size={14} />
            <span>Submit Final Mappings</span>
          </button>
          <button type="button" className="btn btn-secondary btn-sm" onClick={onDownloadFeedback} disabled={!rows.length}>
            <Download size={14} />
            <span>Feedback CSV</span>
          </button>
        </div>
      </div>

      {submitStatus && (
        <div className="card instructions-panel mt-2" style={{ padding: '10px 14px', backgroundColor: '#f0fdf4', borderColor: '#86efac' }}>
          <div style={{ display: 'flex', alignItems: 'center', gap: '8px', color: '#166534', fontSize: '13px', fontWeight: 600 }}>
            <Check size={15} />
            <span>{submitStatus}</span>
          </div>
        </div>
      )}

      <div className="table-responsive card">
        <table className="enterprise-table">
          <thead>
            <tr>
              <th style={{ width: '10%' }}>Report</th>
              <th style={{ width: '13%' }}>Report KPI</th>
              <th style={{ width: '12%' }}>Auto Ontology KPI</th>
              <th style={{ width: '7%' }} className="text-center">Score</th>
              <th style={{ width: '18%' }}>Rationale</th>
              <th style={{ width: '16%' }}>Human Override Ontology KPI</th>
              <th style={{ width: '10%' }}>Final Ontology KPI</th>
              <th style={{ width: '9%' }}>Status</th>
              <th style={{ width: '16%' }}>Human Notes</th>
            </tr>
          </thead>
          <tbody>
            {filteredRows.map((row) => (
              <tr key={row.id}>
                <td className="font-medium">{row.reportName}</td>
                <td>{row.reportKpi}</td>
                <td>{row.autoOntologyKpi}</td>
                <td className="text-center"><span className="badge-score badge-high">{row.autoSimilarityScore}%</span></td>
                <td>{row.autoRationale}</td>
                <td>
                  <select
                    className="custom-select-react"
                    value={row.humanSelectedOntologyKpi || ''}
                    onChange={(e) => handleOntologyChange(row.id, e.target.value)}
                  >
                    <option value="">Keep auto match</option>
                    {ontologyOptions.map((opt) => (
                      <option key={opt} value={opt}>{opt}</option>
                    ))}
                  </select>
                </td>
                <td className="font-medium">{row.finalOntologyKpi || row.autoOntologyKpi}</td>
                <td>
                  <select
                    className="custom-select-react"
                    value={row.reviewerStatus || 'Not Reviewed'}
                    onChange={(e) => onRowUpdate(row.id, 'reviewerStatus', e.target.value)}
                  >
                    <option value="Not Reviewed">Not Reviewed</option>
                    <option value="Correct">Correct</option>
                    <option value="Partially Correct">Partially Correct</option>
                    <option value="Incorrect">Incorrect</option>
                  </select>
                </td>
                <td>
                  <input
                    type="text"
                    className="table-input-text"
                    placeholder="Reason for override / incorrect mapping..."
                    value={row.reviewerNotes || ''}
                    onChange={(e) => onRowUpdate(row.id, 'reviewerNotes', e.target.value)}
                  />
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>

      <div className="table-footer-status">
        Showing {filteredRows.length} of {rows.length} best mapping rows. Human overrides do not call the LLM again; submitted Final Ontology KPI values are saved for downstream processing.
      </div>
    </div>
  );
}

import * as React from 'react';
import { DefaultButton } from '@fluentui/react/lib/Button';
import ReactDropdown from '../Common/ReactSelectDropdown';
import { MemoizedDataGridComponent, ICustomColumn } from '../Common/DetailList/DataGridComponent';
import type { DmsGridRecord } from './Models';
import './style.css';

interface PageShellProps {
  title: string;
  subtitle: string;
  records: DmsGridRecord[];
  searchText: string;
  onSearchTextChange: (value: string) => void;
  filterValue: string;
  onFilterChange: (value: string) => void;
  onReset: () => void;
}

export const PageShell: React.FC<PageShellProps> = ({
  title,
  subtitle,
  records,
  searchText,
  onSearchTextChange,
  filterValue,
  onFilterChange,
  onReset
}) => {
  const columns: ICustomColumn[] = [
    { key: 'name', name: 'Name', fieldName: 'name', minWidth: 180, isSortingRequired: true },
    { key: 'status', name: 'Status', fieldName: 'status', minWidth: 120, isSortingRequired: true },
    { key: 'createdDate', name: 'Created Date', fieldName: 'createdDate', minWidth: 140, isSortingRequired: true }
  ];

  const filterOptions = [
    { label: 'All Status', value: 'All' },
    { label: 'Active', value: 'Active' },
    { label: 'Inactive', value: 'Inactive' }
  ];

  return (
    <div>
      <div className="dmsv2-page-header">
        <h1 className="dmsv2-title">{title}</h1>
        <p className="dmsv2-subtitle">{subtitle}</p>
      </div>

      <div className="dmsv2-cards">
        <div className="dmsv2-card"><div className="dmsv2-card-title">Total</div><div className="dmsv2-card-value">{records.length}</div></div>
        <div className="dmsv2-card"><div className="dmsv2-card-title">Active</div><div className="dmsv2-card-value">{records.filter(r => r.status === 'Active').length}</div></div>
        <div className="dmsv2-card"><div className="dmsv2-card-title">Inactive</div><div className="dmsv2-card-value">{records.filter(r => r.status === 'Inactive').length}</div></div>
      </div>

      <div className="boxCard" style={{ marginBottom: 16, padding: 16 }}>
        <div className="dmsv2-filter-row">
          <div className="dmsv2-filter-item">
            <label style={{ fontSize: 12, color: '#666', display: 'block', marginBottom: 4 }}>Status</label>
            <ReactDropdown
              name="status"
              options={filterOptions}
              defaultOption={filterOptions.find(o => o.value === filterValue) || filterOptions[0]}
              onChange={(opt) => onFilterChange(opt?.value ?? 'All')}
              isClearable={false}
              isCloseMenuOnSelect={true}
            />
          </div>
          <DefaultButton onClick={onReset} style={{ marginBottom: 4 }}>Reset Filters</DefaultButton>
        </div>
      </div>

      <div className="dmsv2-grid-wrap boxCard" style={{ padding: 0 }}>
        <MemoizedDataGridComponent
          items={records}
          columns={columns}
          reRenderComponent={true}
          isSearchable={true}
          searchText={searchText}
          onSearchTextChange={onSearchTextChange}
          isPagination={true}
          isAddNew={false}
        />
      </div>
    </div>
  );
};

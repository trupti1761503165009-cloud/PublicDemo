import * as React from 'react';
import { PageShell } from '../PageShell';

const baseRecords = [
  { id: 1, name: 'Sample A', status: 'Active', createdDate: '2026-01-10' },
  { id: 2, name: 'Sample B', status: 'Inactive', createdDate: '2026-01-11' }
];

export const DashboardPage: React.FC = () => {
  const [searchText, setSearchText] = React.useState('');
  const [status, setStatus] = React.useState('All');

  const records = React.useMemo(
    () => baseRecords.filter(r => status === 'All' ? true : r.status === status),
    [status]
  );

  return (
    <PageShell
      title="DMS V2 Dashboard"
      subtitle="New architecture scaffold with reusable common controls"
      records={records}
      searchText={searchText}
      onSearchTextChange={setSearchText}
      filterValue={status}
      onFilterChange={setStatus}
      onReset={() => { setStatus('All'); setSearchText(''); }}
    />
  );
};

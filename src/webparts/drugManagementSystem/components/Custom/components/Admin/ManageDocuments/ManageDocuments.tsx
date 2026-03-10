import * as React from 'react';
import type { CTDFolder, Document } from '../../../types';
import { DefaultButton, PrimaryButton, IconButton } from '@fluentui/react/lib/Button';
import { TextField } from '@fluentui/react/lib/TextField';
import { DatePicker } from '@fluentui/react/lib/DatePicker';
import { getFileTypeIcon } from '../../../../Common/utils';
import { Link } from '@fluentui/react/lib/Link';
import { TooltipHost } from '@fluentui/react/lib/Tooltip';
import '../ManageDocuments.css';
import { ICustomColumn, MemoizedDataGridComponent } from '../../../../Common/DetailList/DataGridComponent';
import { ManageDocumentsData, type DateFilter } from './ManageDocumentsData';
import ReactDropdown, { type IReactDropOptionProps } from '../../../../Common/ReactSelectDropdown';
import { CustomModal } from '../../../../Common/CustomModal';
import { FontAwesomeIcon } from '@fortawesome/react-fontawesome';
import { faArrowLeft, faChevronRight, faClockRotateLeft, faDownload, faEye, faFileExport, faFolder, faFolderOpen, faPenToSquare, faPlus, faTrashCan, faFileLines, faClock, faCheckDouble, faFileSignature, faArrowsRotate } from '@fortawesome/free-solid-svg-icons';
import { CreateDocumentPage } from '../CreateDocumentPage/CreateDocumentPage';
import { Loader } from '../../../../Common/Loader/Loader';
import { MessageDialog, type MessageType } from '../../../../Common/Dialogs/MessageDialog';
import { FileIconHelper } from '../../../utils/fileIconHelper';
import { Panel, PanelType } from '@fluentui/react/lib/Panel';
import { Breadcrumb } from '../../../../Common/Breadcrumb/Breadcrumb';
import { SummaryCard } from '../../../../Common/SummaryCard/SummaryCard';

import { ComponentNameEnum } from '../../../../../models/ComponentNameEnum';

export const ManageDocuments: React.FC<any> = (props) => {
  const {
    drugs,
    documents,
    selectedDrugId,
    categories,
    filteredDocuments,
    activeTab,
    ctdFolders,
    selectedIds,
    currentPage,
    searchTerm,
    isDocPanelOpen,
    isAddModalOpen,
    isEditModalOpen,
    isDeleteDialogOpen,
    isSignatureModalOpen,
    viewingDocument,
    editingDocument,
    versionHistory,
    compareVersion,
    editForm,
    signature,
    canApprove,
    canEdit,
    canDelete,
    ctdStructure,
    isStructureDisabled,
    filters,
    itemsPerPage,
    errorMessage,
    successMessage,
    isLoading,
    reviewerComments,
    reviewerCommentError,

    setSelectedIds,
    setCurrentPage,
    setSearchTerm,
    setIsDocPanelOpen,
    setIsAddModalOpen,
    setIsEditModalOpen,
    setIsDeleteDialogOpen,
    setIsSignatureModalOpen,
    setCompareVersion,
    setEditForm,
    setSignature,
    setEditingDocument,
    setFilters,
    setReviewerComments,
    setReviewerCommentError,
    setSelectedDrugId,
    setActiveTab,

    handleStructureChange,
    handleViewDocument,
    openDocumentInReviewMode,
    handleApprove,
    handleFinalApprove,
    handleReject,
    handleBulkDelete,
    handleExport,
    loadData,
    openEditModal,
    handleSaveEdit,
    handleCompareVersion,
    resetFilters,
    getWorkflowSteps,
    canCreate,
  } = ManageDocumentsData();

  const selectedDrug = React.useMemo(
    () => (selectedDrugId !== null ? drugs.find(d => d.id === selectedDrugId) : undefined),
    [drugs, selectedDrugId]
  );

  // Message Dialog State (replaces toasts)
  const [messageDialog, setMessageDialog] = React.useState<{
    hidden: boolean;
    type: MessageType;
    title: string;
    message: string;
    fields: string[];
  }>({ hidden: true, type: 'info', title: '', message: '', fields: [] });

  const showMessage = (type: MessageType, title: string, message: string, fields: string[] = []) => {
    setMessageDialog({ hidden: false, type, title, message, fields });
  };

  const hideMessage = () => {
    setMessageDialog(prev => ({ ...prev, hidden: true }));
  };

  React.useEffect(() => {
    if (successMessage) showMessage('success', 'Success', successMessage);
  }, [successMessage]);
  React.useEffect(() => {
    if (errorMessage) showMessage('error', 'Error', errorMessage);
  }, [errorMessage]);

  const categoryOptions: IReactDropOptionProps[] = React.useMemo(
    () => [{ label: 'All Categories', value: '' }, ...categories.map(cat => ({ label: cat.name, value: cat.name }))],
    [categories]
  );
  const editCategoryOptions: IReactDropOptionProps[] = React.useMemo(
    () => categories.map(cat => ({ label: cat.name, value: cat.id })),
    [categories]
  );

  const statusOptions: IReactDropOptionProps[] = React.useMemo(
    () => [
      { label: 'All Status', value: 'All' },
      { label: 'Draft', value: 'Draft' },
      { label: 'Pending Approval', value: 'Pending Approval' },
      { label: 'Signed', value: 'Signed' },
      { label: 'Final', value: 'Final' },
      { label: 'In Review', value: 'In Review' },
      { label: 'Revision', value: 'Revision' },
      { label: 'Initiate for Signature', value: 'Initiate for Signature' },
      { label: 'Approved', value: 'Approved' },
      { label: 'Rejected', value: 'Rejected' }
    ],
    []
  );

  const dateOptions: IReactDropOptionProps[] = React.useMemo(
    () => [
      { label: 'All Dates', value: 'all' },
      { label: 'Today', value: 'today' },
      { label: 'Yesterday', value: 'yesterday' },
      { label: 'Last 7 Days', value: 'last7days' },
      { label: 'Last 30 Days', value: 'last30days' },
      { label: 'Last Month', value: 'lastmonth' },
      { label: 'This Month', value: 'thismonth' },
      { label: 'Year To Date', value: 'yeartodate' },
      { label: 'Custom Date Range', value: 'daterange' }
    ],
    []
  );

  const structureOptions: IReactDropOptionProps[] = React.useMemo(
    () => [
      { label: 'eCTD', value: 'ectd' },
      { label: 'DIA reference', value: 'dossier' }
    ],
    []
  );

  const categoryDefault = React.useMemo(
    () => categoryOptions.find(o => o.value === filters.category) ?? categoryOptions[0],
    [categoryOptions, filters.category]
  );
  const statusDefault = React.useMemo(
    () => statusOptions.find(o => o.value === filters.status) ?? statusOptions[0],
    [statusOptions, filters.status]
  );
  const dateDefault = React.useMemo(
    () => dateOptions.find(o => o.value === filters.dateFilter) ?? dateOptions[0],
    [dateOptions, filters.dateFilter]
  );
  const structureDefault = React.useMemo(
    () => structureOptions.find(o => o.value === ctdStructure) ?? structureOptions[0],
    [structureOptions, ctdStructure]
  );

  const folderLabelMap = React.useMemo(() => {
    const map = new Map<string, string>();
    const traverse = (nodes: CTDFolder[]) => {
      nodes.forEach((node: any) => {
        map.set(node.id, node.name);
        if (node.children) traverse(node.children);
      });
    };
    traverse(ctdFolders);
    return map;
  }, [ctdFolders]);

  // Summary stats calculations
  const totalDocCount = filteredDocuments.length;
  const pendingCount = filteredDocuments.filter(d => d.status === 'Pending Approval' || d.status === 'In Review').length;
  const draftCount = filteredDocuments.filter(d => d.status === 'Draft' || d.status === 'Revision').length;
  const finalCount = filteredDocuments.filter(d => d.status === 'Final' || d.status === 'Signed' || d.status === 'Approved').length;

  // Folder-wise drilldown (grid + breadcrumb) after Drug selection
  const [folderTrail, setFolderTrail] = React.useState<string[]>([]);
  const [folderSearchTerm, setFolderSearchTerm] = React.useState('');
  const [isDetailSidebarCompact, setIsDetailSidebarCompact] = React.useState(false);

  React.useEffect(() => {
    // Reset folder navigation when changing drug
    setFolderTrail([]);
    setFolderSearchTerm('');
  }, [selectedDrugId]);

  const findFolderNode = React.useCallback((nodes: CTDFolder[], id: any): CTDFolder | undefined => {
    for (const n of nodes) {
      if (n.id === id) return n;
      if (n.children?.length) {
        const hit = findFolderNode(n.children, id);
        if (hit) return hit;
      }
    }
    return undefined;
  }, []);

  const currentFolderNode = React.useMemo(
    () => (folderTrail.length ? findFolderNode(ctdFolders, folderTrail[folderTrail.length - 1]) : undefined),
    [ctdFolders, folderTrail, findFolderNode]
  );

  const currentFolderChildren = React.useMemo(() => {
    if (!folderTrail.length) return ctdFolders;
    return currentFolderNode?.children || [];
  }, [ctdFolders, currentFolderNode, folderTrail.length]);

  const isShowingFolders = currentFolderChildren.length > 0;
  const currentFolderId = folderTrail.length ? folderTrail[folderTrail.length - 1] : undefined;

  const docsForCurrentFolder = React.useMemo(() => {
    if (!currentFolderId) return filteredDocuments;
    return filteredDocuments.filter((d) => d.ctdFolder === currentFolderId || d.ctdModule === currentFolderId || d.submodule === currentFolderId);
  }, [currentFolderId, filteredDocuments]);

  React.useEffect(() => {
    setCurrentPage(1);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [currentFolderId]);

  const folderTotalPages = React.useMemo(
    () => Math.ceil(docsForCurrentFolder.length / itemsPerPage),
    [docsForCurrentFolder.length, itemsPerPage]
  );

  const folderCurrentPageData = React.useMemo(() => {
    const startIndex = (currentPage - 1) * itemsPerPage;
    const endIndex = startIndex + itemsPerPage;
    return docsForCurrentFolder.slice(startIndex, endIndex);
  }, [currentPage, docsForCurrentFolder, itemsPerPage]);

  const folderGridItems = React.useMemo(() => {
    const normalized = (v?: string) => (v ? String(v) : '');
    const getDescendantIds = (node: CTDFolder): string[] => {
      const ids: string[] = [node.id];
      (node.children || []).forEach((c) => ids.push(...getDescendantIds(c)));
      return ids;
    };

    return currentFolderChildren.map((f) => {
      const descendantIds = new Set(getDescendantIds(f));
      const count = filteredDocuments.filter(
        (d) =>
          descendantIds.has(normalized(d.ctdFolder)) ||
          descendantIds.has(normalized(d.ctdModule)) ||
          descendantIds.has(normalized(d.submodule))
      ).length;
      return { id: f.id, name: f.name, count };
    });
  }, [currentFolderChildren, filteredDocuments]);

  const folderColumns: ICustomColumn[] = React.useMemo(
    () => [
      {
        key: 'name',
        name: 'FOLDER',
        fieldName: 'name',
        minWidth: 260,
        maxWidth: 520,
        isSortingRequired: true,
        onRender: (item: any) => (
          <div className="doc-name-cell">
            <img
              className="doc-icon"
              src={getFileTypeIcon('folder')}
              alt=""
              style={{ width: 16, height: 16, marginRight: 8 }}
            />
            <span>{item.name}</span>
          </div>
        )
      },
      { key: 'count', name: 'DOCUMENTS', fieldName: 'count', minWidth: 110, maxWidth: 140, isSortingRequired: true }
    ],
    []
  );

  const documentColumns: ICustomColumn[] = [
    {
      key: 'name',
      name: 'DOCUMENT NAME',
      fieldName: 'name',
      minWidth: 220,
      maxWidth: 340,
      isSortingRequired: true,
      onRender: (doc: Document) => {
        const iconInfo = FileIconHelper.getFileIcon(doc.fileName || doc.name);
        return (
          <div style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
            <div style={{
              fontSize: 16,
              width: 28,
              height: 28,
              display: 'flex',
              alignItems: 'center',
              justifyContent: 'center',
              background: iconInfo.bgColor,
              borderRadius: 4,
              color: iconInfo.color
            }}>
              <FontAwesomeIcon icon={iconInfo.icon} />
            </div>
            <span>{doc.name}</span>
          </div>
        );
      }
    },
    {
      key: 'category',
      name: 'CATEGORY',
      fieldName: 'category',
      minWidth: 140,
      maxWidth: 220,
      isSortingRequired: true
    },
    {
      key: 'ctdFolder',
      name: 'CTD FOLDER',
      fieldName: 'ctdFolder',
      minWidth: 140,
      maxWidth: 220,
      isSortingRequired: true,
      onRender: (doc: Document) => <span>{folderLabelMap.get(doc.ctdFolder || '') || doc.ctdFolder || 'N/A'}</span>
    },
    {
      key: 'status',
      name: 'STATUS',
      fieldName: 'status',
      minWidth: 140,
      maxWidth: 200,
      isSortingRequired: true,
      onRender: (doc: Document) => (
        <span className={`status-badge status-${doc.status.toLowerCase().replace(/\s+/g, '-')}`}>{doc.status}</span>
      )
    },
    {
      key: 'version',
      name: 'VERSION',
      fieldName: 'version',
      minWidth: 90,
      maxWidth: 120,
      isSortingRequired: true,
      onRender: (doc: Document) => <span>v{doc.version || 1}</span>
    },
    {
      key: 'lastModified',
      name: 'LAST MODIFIED',
      fieldName: 'lastModified',
      minWidth: 140,
      maxWidth: 180,
      isSortingRequired: true
    },
  ];



  // DRUG SELECTED VIEW (inside a specific drug folder)
  return (
    <div className="documents-page" data-testid="manage-documents-inner-view">
      {isLoading && <Loader />}

      {/* Message Dialog */}
      <MessageDialog
        hidden={messageDialog.hidden}
        onDismiss={hideMessage}
        type={messageDialog.type}
        title={messageDialog.title}
        message={messageDialog.message}
        fields={messageDialog.fields}
      />

      {/* Breadcrumbs at the top */}
      <div style={{ marginBottom: 20 }}>
        <Breadcrumb
          items={[
            { label: 'Home', onClick: () => { } },
            { label: 'Documents', onClick: () => setSelectedDrugId(null) },
            selectedDrugId !== null ? { label: selectedDrug?.name || 'Drug Folder', isActive: true } : { label: 'Explore Documents', isActive: true }
          ]}
        />
      </div>

      {/* Page Header */}
      <div className="page-header" style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 20 }}>
        <div>
          <h1 className="mainTitle">{selectedDrugId === null ? 'Manage Documents' : `Documents - ${selectedDrug?.name}`}</h1>
          <p className="ms-fontSize-14 ms-fontWeight-regular" style={{ color: '#666', marginTop: 4 }}>
            {selectedDrugId === null
              ? 'Select a drug folder to manage its documents and CTD structure.'
              : `Manage documents and folders for ${selectedDrug?.name}.`}
          </p>
        </div>
      </div>

      {/* Summary Cards */}
      <div className="summary-cards-container" style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(200px, 1fr))', gap: '16px', marginBottom: '24px' }}>
        <SummaryCard
          title="Total Documents"
          count={totalDocCount}
          icon={faFileLines}
          color="blue"
        />
        <SummaryCard
          title="Pending Approval"
          count={pendingCount}
          icon={faClock}
          color="orange"
        />
        <SummaryCard
          title="Drafts"
          count={draftCount}
          icon={faPenToSquare}
          color="purple"
        />
        <SummaryCard
          title="Final / Signed"
          count={finalCount}
          icon={faCheckDouble}
          color="green"
        />
      </div>

      {/* Tabs - Only show when drug is selected */}
      {selectedDrugId !== null && (
        <div className="doc-tabs-container" style={{
          display: 'flex',
          borderBottom: '2px solid #e0e0e0',
          marginBottom: 20
        }}>
          <button
            className={`doc-tab-btn ${activeTab === 'myRequests' ? 'active' : ''}`}
            onClick={() => {
              setActiveTab('myRequests');
              setFolderTrail([]);
            }}
            type="button"
            style={{
              padding: '12px 24px',
              border: 'none',
              background: activeTab === 'myRequests' ? '#fff' : 'transparent',
              borderBottom: activeTab === 'myRequests' ? '3px solid #1E88E5' : '3px solid transparent',
              color: activeTab === 'myRequests' ? '#1E88E5' : '#666',
              fontWeight: activeTab === 'myRequests' ? 600 : 400,
              cursor: 'pointer',
              marginBottom: '-2px',
              transition: 'all 0.2s ease'
            }}
          >
            My Requests
          </button>
          <button
            className={`doc-tab-btn ${activeTab === 'pendingApprovals' ? 'active' : ''}`}
            onClick={() => {
              setActiveTab('pendingApprovals');
              setFolderTrail([]);
            }}
            type="button"
            style={{
              padding: '12px 24px',
              border: 'none',
              background: activeTab === 'pendingApprovals' ? '#fff' : 'transparent',
              borderBottom: activeTab === 'pendingApprovals' ? '3px solid #1E88E5' : '3px solid transparent',
              color: activeTab === 'pendingApprovals' ? '#1E88E5' : '#666',
              fontWeight: activeTab === 'pendingApprovals' ? 600 : 400,
              cursor: 'pointer',
              marginBottom: '-2px',
              transition: 'all 0.2s ease'
            }}
          >
            Pending Approvals
          </button>
        </div>
      )}

      {/* Filters Section - Above Grid */}
      <div className="boxCard" style={{ marginBottom: 20, padding: '16px' }}>
        <div className="ms-Grid">
          <div className="ms-Grid-row" style={{ alignItems: 'flex-end', display: 'flex', flexWrap: 'wrap', gap: 16 }}>
            <div style={{ width: 180 }}>
              <label style={{ fontSize: 12, color: '#666', marginBottom: 4, display: 'block' }}>Structure</label>
              <ReactDropdown
                name="ctdStructure"
                options={structureOptions}
                defaultOption={structureDefault}
                onChange={(opt) => handleStructureChange((opt?.value as 'ectd' | 'dossier') ?? 'ectd')}
                isCloseMenuOnSelect={true}
                isSorted={false}
                isClearable={false}
                isDisabled={isStructureDisabled}
              />
            </div>
            <div style={{ width: 180 }}>
              <label style={{ fontSize: 12, color: '#666', marginBottom: 4, display: 'block' }}>Category</label>
              <ReactDropdown
                name="category"
                options={categoryOptions}
                defaultOption={categoryDefault}
                onChange={(opt) => setFilters({ ...filters, category: opt?.value ?? '' })}
                isCloseMenuOnSelect={true}
                isSorted={true}
                isClearable={false}
              />
            </div>
            <div style={{ width: 180 }}>
              <label style={{ fontSize: 12, color: '#666', marginBottom: 4, display: 'block' }}>Status</label>
              <ReactDropdown
                name="status"
                options={statusOptions}
                defaultOption={statusDefault}
                onChange={(opt) => setFilters({ ...filters, status: opt?.value ?? 'All' })}
                isCloseMenuOnSelect={true}
                isSorted={false}
                isClearable={false}
              />
            </div>
            <div style={{ width: 180 }}>
              <label style={{ fontSize: 12, color: '#666', marginBottom: 4, display: 'block' }}>Date Range</label>
              <ReactDropdown
                name="dateFilter"
                options={dateOptions}
                defaultOption={dateDefault}
                onChange={(opt) =>
                  setFilters({ ...filters, dateFilter: (opt?.value as DateFilter) ?? 'all', dateFrom: '', dateTo: '' })
                }
                isCloseMenuOnSelect={true}
                isSorted={false}
                isClearable={false}
              />
            </div>
            <div>
              <DefaultButton
                onClick={resetFilters}
                style={{ marginBottom: 4 }}
              >
                Reset Filters
              </DefaultButton>
            </div>
          </div>

          {filters.dateFilter === 'daterange' && (
            <div className="ms-Grid-row" style={{ marginTop: 16, display: 'flex', gap: 16 }}>
              <div style={{ width: 180 }}>
                <label style={{ fontSize: 12, color: '#666', marginBottom: 4, display: 'block' }}>From</label>
                <DatePicker
                  placeholder="Select start date"
                  value={filters.dateFrom ? new Date(filters.dateFrom) : undefined}
                  onSelectDate={(d) => {
                    const value = d ? d.toISOString().split('T')[0] : '';
                    setFilters({ ...filters, dateFrom: value });
                  }}
                />
              </div>
              <div style={{ width: 180 }}>
                <label style={{ fontSize: 12, color: '#666', marginBottom: 4, display: 'block' }}>To</label>
                <DatePicker
                  placeholder="Select end date"
                  value={filters.dateTo ? new Date(filters.dateTo) : undefined}
                  onSelectDate={(d) => {
                    const value = d ? d.toISOString().split('T')[0] : '';
                    setFilters({ ...filters, dateTo: value });
                  }}
                />
              </div>
            </div>
          )}
        </div>
      </div>

      {/* Folder Breadcrumb - for subfolder navigation */}
      {selectedDrug && folderTrail.length > 0 && (
        <div className="breadcrumb-nav boxCard" style={{
          marginBottom: 20,
          padding: '12px 16px',
          display: 'flex',
          alignItems: 'center',
          background: '#f9f9f9',
          borderLeft: '4px solid #1E88E5'
        }}>
          <span
            className="breadcrumb-item"
            onClick={() => setFolderTrail([])}
            style={{ cursor: 'pointer', color: '#1E88E5', display: 'flex', alignItems: 'center', fontWeight: 500 }}
          >
            <FontAwesomeIcon icon={faFolderOpen} style={{ marginRight: 8 }} />
            {selectedDrug.name}
          </span>
          {folderTrail.map((id, idx) => (
            <React.Fragment key={id}>
              <span className="breadcrumb-separator" style={{ margin: '0 10px', color: '#999' }}>›</span>
              <span
                className={idx === folderTrail.length - 1 ? 'breadcrumb-current' : 'breadcrumb-item'}
                style={idx === folderTrail.length - 1 ? { color: '#333', fontWeight: 600 } : { cursor: 'pointer', color: '#1E88E5' }}
                onClick={() => idx < folderTrail.length - 1 && setFolderTrail(folderTrail.slice(0, idx + 1))}
              >
                {folderLabelMap.get(id) || id}
              </span>
            </React.Fragment>
          ))}
        </div>
      )}

      {/* Main Content Area: Drugs Grid or Documents/Folders Grid */}
      <div className="boxCard" style={{ padding: 0 }}>
        {selectedDrugId === null ? (
          <MemoizedDataGridComponent
            items={drugs}
            columns={[
              {
                key: 'name',
                name: 'DRUG FOLDER',
                fieldName: 'name',
                minWidth: 350,
                isSortingRequired: true,
                onRender: (drug: any) => {
                  const drugDocs = documents.filter(d => d.drugId === drug.id);
                  return (
                    <div
                      className="folder-row-clickable"
                      style={{ display: 'flex', alignItems: 'center', gap: 12, cursor: 'pointer', padding: '8px 0' }}
                      onClick={() => setSelectedDrugId(drug.id)}
                    >
                      <FontAwesomeIcon icon={faFolder} style={{ fontSize: 22, color: '#FFA000' }} />
                      <div style={{ flex: 1 }}>
                        <span style={{ fontWeight: 600, fontSize: 14, color: '#333' }}>{drug.name}</span>
                        <span style={{ marginLeft: 12, fontSize: 12, color: '#666' }}>({drugDocs.length} {drugDocs.length === 1 ? 'item' : 'items'})</span>
                      </div>
                      <FontAwesomeIcon icon={faChevronRight} style={{ fontSize: 14, color: '#999' }} />
                    </div>
                  );
                }
              },
              {
                key: 'folderCount',
                name: 'DOCUMENT FOLDERS',
                fieldName: 'folderCount',
                minWidth: 160,
                onRender: (drug: any) => {
                  const drugDocs = documents.filter(d => d.drugId === drug.id);
                  const folderCount = new Set(drugDocs.map(d => d.ctdFolder || d.ctdModule).filter(Boolean)).size;
                  return <span>{folderCount} Folders</span>;
                }
              },
              {
                key: 'category',
                name: 'CATEGORY',
                fieldName: 'category',
                minWidth: 150
              },
              {
                key: 'status',
                name: 'STATUS',
                fieldName: 'status',
                minWidth: 120,
                onRender: (drug: any) => <span className={`status-badge status-${drug.status?.toLowerCase() || 'active'}`}>{drug.status || 'Active'}</span>
              }
            ]}
            reRenderComponent={true}
            searchable={true}
            searchText={searchTerm}
            onSearchTextChange={(text: string) => setSearchTerm(text)}
            isPagination={true}
            onItemInvoked={(item?: any) => item?.id && setSelectedDrugId(item.id)}
            isAddNew={true}
            addNewContent={
              <div className="dflex pb-1">
                <Link
                  className="actionBtn iconSize btnRefresh icon-mr"
                  onClick={loadData}
                >
                  <TooltipHost content={"Refresh Grid"}>
                    <FontAwesomeIcon icon={faArrowsRotate} />
                  </TooltipHost>
                </Link>
                <PrimaryButton
                  text="Add Document"
                  className="btn btn-primary"
                  onClick={() => {
                    props.manageComponentView({
                      currentComponentName: ComponentNameEnum.AddDocument
                    });
                  }}
                />
              </div>
            }
          />
        ) : (
          isShowingFolders ? (
            <MemoizedDataGridComponent
              items={folderGridItems}
              columns={folderColumns}
              reRenderComponent={true}
              searchable={true}
              searchText={folderSearchTerm}
              onSearchTextChange={(text: string) => setFolderSearchTerm(text)}
              isPagination={true}
              isDisplayScrollablePane={false}
              isHeaderVisible={true}
              onItemInvoked={(item?: any) => {
                if (item?.id) {
                  setFolderTrail([...folderTrail, item.id]);
                  setCurrentPage(1);
                  setFolderSearchTerm('');
                }
              }}
              isAddNew={true}
              addNewContent={
                <div className="dflex pb-1">
                  <Link
                    className="actionBtn iconSize btnRefresh icon-mr"
                    onClick={loadData}
                  >
                    <TooltipHost content={"Refresh Grid"}>
                      <FontAwesomeIcon icon={faArrowsRotate} />
                    </TooltipHost>
                  </Link>
                  <PrimaryButton
                    text="Add Document"
                    className="btn btn-primary"
                    onClick={() => {
                      props.manageComponentView({
                        currentComponentName: ComponentNameEnum.AddDocument,
                        componentProps: { drugId: selectedDrugId }
                      });
                    }}
                  />
                </div>
              }
            />
          ) : (
            <MemoizedDataGridComponent
              items={folderCurrentPageData}
              columns={documentColumns}
              reRenderComponent={true}
              searchable={true}
              searchText={searchTerm}
              onSearchTextChange={(text: string) => setSearchTerm(text)}
              isPagination={true}
              isDisplayScrollablePane={false}
              isHeaderVisible={true}
              onItemInvoked={(item?: Document) => {
                if (item) void handleViewDocument(item);
              }}
              onSelectedItem={(items: Document[]) => setSelectedIds(items.map(i => i.id))}
              isAddNew={true}
              addNewContent={
                <div className="dflex pb-1">
                  <Link
                    className="actionBtn iconSize btnRefresh icon-mr"
                    onClick={loadData}
                  >
                    <TooltipHost content={"Refresh Grid"}>
                      <FontAwesomeIcon icon={faArrowsRotate} />
                    </TooltipHost>
                  </Link>
                  <PrimaryButton
                    text="Add Document"
                    className="btn btn-primary"
                    onClick={() => {
                      props.manageComponentView({
                        currentComponentName: ComponentNameEnum.AddDocument,
                        componentProps: { drugId: selectedDrugId }
                      });
                    }}
                  />
                </div>
              }
              addEDButton={
                selectedIds.length > 0 && (
                  <div className="dflex">
                    {selectedIds.length === 1 && (
                      <>
                        <Link
                          className="actionBtn iconSize btnView"
                          onClick={() => {
                            const doc = folderCurrentPageData.find(d => d.id === selectedIds[0]);
                            if (doc) void handleViewDocument(doc);
                          }}
                        >
                          <TooltipHost content={"View Detail"}>
                            <FontAwesomeIcon icon={faEye} />
                          </TooltipHost>
                        </Link>
                        {canEdit && (
                          <Link
                            className="actionBtn iconSize btnEdit ml-10"
                            onClick={() => {
                              const doc = folderCurrentPageData.find(d => d.id === selectedIds[0]);
                              if (doc) openEditModal(doc);
                            }}
                          >
                            <TooltipHost content={"Edit Detail"}>
                              <FontAwesomeIcon icon={faPenToSquare} />
                            </TooltipHost>
                          </Link>
                        )}
                      </>
                    )}
                    {canDelete && (
                      <Link
                        className="actionBtn iconSize btnDanger ml-10"
                        onClick={() => setIsDeleteDialogOpen(true)}
                      >
                        <TooltipHost content={"Delete"}>
                          <FontAwesomeIcon icon={faTrashCan} />
                        </TooltipHost>
                      </Link>
                    )}
                    <Link
                      className="actionBtn iconSize btnGreen ml-10"
                      onClick={() => handleExport('pdf')}
                    >
                      <TooltipHost content={"Export"}>
                        <FontAwesomeIcon icon={faFileExport} />
                      </TooltipHost>
                    </Link>
                  </div>
                )
              }
            />
          )
        )}
      </div>
      {!isShowingFolders && folderCurrentPageData.length === 0 && (
        <div className="empty-state-modern" style={{ padding: 40, textAlign: 'center', color: '#666' }}>
          <p>No documents found. Try adjusting your filters or add a new document.</p>
        </div>
      )}

      {/* Document View Panel */}
      <Panel
        isOpen={isDocPanelOpen}
        onDismiss={() => {
          setIsDocPanelOpen(false);
          setReviewerComments([]);
          setReviewerCommentError('');
        }}
        type={PanelType.custom}
        customWidth={isDetailSidebarCompact ? '420px' : '62vw'}
        isLightDismiss={true}
        headerText={viewingDocument ? `Document: ${viewingDocument.name}` : 'Document Details'}
        closeButtonAriaLabel="Close"
        onRenderNavigation={() => (
          <div style={{ display: 'flex', justifyContent: 'flex-end', alignItems: 'center', padding: '8px 8px 0' }}>
            <IconButton
              iconProps={{ iconName: isDetailSidebarCompact ? 'BackToWindow' : 'ChromeMinimize' }}
              title={isDetailSidebarCompact ? 'Expand sidebar' : 'Compact sidebar'}
              ariaLabel={isDetailSidebarCompact ? 'Expand sidebar' : 'Compact sidebar'}
              onClick={() => setIsDetailSidebarCompact((prev) => !prev)}
            />
          </div>
        )}
        data-testid="document-view-panel"
      >
        {isLoading && <Loader />}
        {viewingDocument && (
          <div style={{ padding: '20px 0' }}>
            {/* Workflow Status */}
            <div className="workflow-breadcrumb" style={{ marginBottom: 24 }}>
              {getWorkflowSteps(viewingDocument.status).map((step, index) => (
                <React.Fragment key={step.label}>
                  <div className={`workflow-step ${step.completed ? 'completed' : ''} ${step.active ? 'active' : ''}`}>
                    {step.completed && <span className="step-check">✓</span>}
                    <span className="step-label">{step.label}</span>
                  </div>
                  {index < getWorkflowSteps(viewingDocument.status).length - 1 && <div className="workflow-arrow">→</div>}
                </React.Fragment>
              ))}
            </div>

            {/* Document Details using ms-Grid */}
            <div className="ms-Grid">
              <div className="ms-Grid-row">
                <div className="ms-Grid-col ms-sm12">
                  <div className="form-section-header">Document Information</div>
                </div>
              </div>

              <div className="ms-Grid-row" style={{ marginTop: 16 }}>
                <div className="ms-Grid-col ms-sm12 ms-md6 ms-lg6">
                  <div className="detail-item">
                    <div className="detail-label">Document Name</div>
                    <div className="detail-value">{viewingDocument.name}</div>
                  </div>
                </div>
                <div className="ms-Grid-col ms-sm12 ms-md6 ms-lg6">
                  <div className="detail-item">
                    <div className="detail-label">Category</div>
                    <div className="detail-value">{viewingDocument.category}</div>
                  </div>
                </div>
              </div>

              <div className="ms-Grid-row" style={{ marginTop: 16 }}>
                <div className="ms-Grid-col ms-sm12 ms-md6 ms-lg6">
                  <div className="detail-item">
                    <div className="detail-label">CTD Folder</div>
                    <div className="detail-value">{viewingDocument.ctdFolder || 'N/A'}</div>
                  </div>
                </div>
                <div className="ms-Grid-col ms-sm12 ms-md6 ms-lg6">
                  <div className="detail-item">
                    <div className="detail-label">Status</div>
                    <div className="detail-value">
                      <span className={`status-badge status-${viewingDocument.status.toLowerCase().replace(/\s+/g, '-')}`}>
                        {viewingDocument.status}
                      </span>
                    </div>
                  </div>
                </div>
              </div>

              <div className="ms-Grid-row" style={{ marginTop: 16 }}>
                <div className="ms-Grid-col ms-sm12 ms-md6 ms-lg6">
                  <div className="detail-item">
                    <div className="detail-label">Version</div>
                    <div className="detail-value">v{viewingDocument.version || 1}</div>
                  </div>
                </div>
                <div className="ms-Grid-col ms-sm12 ms-md6 ms-lg6">
                  <div className="detail-item">
                    <div className="detail-label">Author</div>
                    <div className="detail-value">{viewingDocument.author || 'N/A'}</div>
                  </div>
                </div>
              </div>

              <div className="ms-Grid-row" style={{ marginTop: 16 }}>
                <div className="ms-Grid-col ms-sm12 ms-md6 ms-lg6">
                  <div className="detail-item">
                    <div className="detail-label">Last Modified</div>
                    <div className="detail-value">{viewingDocument.lastModified}</div>
                  </div>
                </div>
              </div>

              {/* Comments Section */}
              <div className="ms-Grid-row" style={{ marginTop: 24 }}>
                <div className="ms-Grid-col ms-sm12">
                  <div className="form-section-header">Comments</div>
                </div>
              </div>

              <div className="ms-Grid-row" style={{ marginTop: 16 }}>
                <div className="ms-Grid-col ms-sm12 ms-md6 ms-lg6">
                  <div className="detail-item">
                    <div className="detail-label">Document Comments</div>
                    <div className="detail-value">
                      {viewingDocument.comments && viewingDocument.comments.length > 0 ? (
                        <ul style={{ margin: 0, paddingLeft: 16 }}>
                          {viewingDocument.comments.map((comment) => (
                            <li key={comment.id}>
                              <strong>{comment.author}:</strong> {comment.text}
                            </li>
                          ))}
                        </ul>
                      ) : (
                        'No comments'
                      )}
                    </div>
                  </div>
                </div>
                <div className="ms-Grid-col ms-sm12 ms-md6 ms-lg6">
                  <div className="detail-item">
                    <div className="detail-label">Reviewer Comments</div>
                    <div className="detail-value">
                      {reviewerCommentError && <div className="field-error">{reviewerCommentError}</div>}
                      {reviewerComments.length > 0 ? (
                        <ul style={{ margin: 0, paddingLeft: 16 }}>
                          {reviewerComments.map((comment) => (
                            <li key={comment.id}>
                              <strong>{comment.author}:</strong> {comment.text}
                            </li>
                          ))}
                        </ul>
                      ) : (
                        'No reviewer comments'
                      )}
                    </div>
                  </div>
                </div>
              </div>

              {/* Version History */}
              <div className="ms-Grid-row" style={{ marginTop: 24 }}>
                <div className="ms-Grid-col ms-sm12">
                  <div className="form-section-header">
                    <FontAwesomeIcon icon={faClockRotateLeft} style={{ marginRight: 8 }} />
                    Version History
                  </div>
                </div>
              </div>

              <div className="ms-Grid-row" style={{ marginTop: 16 }}>
                <div className="ms-Grid-col ms-sm12">
                  <div className="table-wrapper">
                    <table className="version-table">
                      <thead>
                        <tr>
                          <th>Version</th>
                          <th>Modified By</th>
                          <th>Modified Date</th>
                          <th>Changes</th>
                          <th>Actions</th>
                        </tr>
                      </thead>
                      <tbody>
                        {versionHistory.map(version => (
                          <tr key={version.id ?? version.version}>
                            <td>v{version.version}</td>
                            <td>{version.modifiedBy}</td>
                            <td>{version.modifiedDate}</td>
                            <td>{version.changes}</td>
                            <td>
                              <DefaultButton onClick={() => version.id !== undefined && handleCompareVersion(version.id)}>
                                <FontAwesomeIcon icon={faEye} style={{ marginRight: 6 }} />
                                Compare
                              </DefaultButton>
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>
              </div>

              {/* Action Buttons */}
              <div className="ms-Grid-row" style={{ marginTop: 24, paddingTop: 20, borderTop: '1px solid #E0E0E0' }}>
                <div className="ms-Grid-col ms-sm12" style={{ display: 'flex', gap: 12, justifyContent: 'flex-end' }}>
                  <DefaultButton
                    onClick={() => {
                      setIsDocPanelOpen(false);
                      setReviewerComments([]);
                      setReviewerCommentError('');
                    }}
                  >
                    Close
                  </DefaultButton>
                  {canApprove && viewingDocument.status !== 'Final' && viewingDocument.status !== 'Rejected' && (
                    <>
                      <DefaultButton
                        onClick={handleReject}
                        styles={{
                          root: { background: '#d32f2f', borderColor: '#d32f2f', color: '#fff' },
                          rootHovered: { background: '#c62828', borderColor: '#c62828', color: '#fff' }
                        }}
                      >
                        Reject
                      </DefaultButton>
                      <PrimaryButton
                        onClick={handleApprove}
                        styles={{
                          root: { background: '#43A047', borderColor: '#43A047' },
                          rootHovered: { background: '#388E3C', borderColor: '#388E3C' }
                        }}
                      >
                        Approve / Move Forward
                      </PrimaryButton>
                    </>
                  )}
                </div>
              </div>
            </div>
          </div>
        )}
      </Panel>

      <CustomModal
        isModalOpenProps={isDeleteDialogOpen}
        setModalpopUpFalse={setIsDeleteDialogOpen}
        subject="Confirm Delete"
        isLoading={isLoading}
        message={`Are you sure you want to delete ${selectedIds.length} document(s)? This action cannot be undone.`}
        yesButtonText="Delete"
        onClickOfYes={handleBulkDelete}
        closeButtonText="Cancel"
      />

      <CustomModal
        isModalOpenProps={isEditModalOpen}
        setModalpopUpFalse={(open) => {
          setIsEditModalOpen(open);
          if (!open) {
            setEditingDocument(null);
            setEditForm({
              name: '',
              categoryId: 0,
              status: 'Draft',
              ctdModule: '',
              submodule: '',
              approverId: 0
            });
          }
        }}
        subject={`Edit Document${editingDocument ? ` - ${editingDocument.name}` : ''}`}
        closeButtonText="Cancel"
        isLoading={isLoading}
        message={
          <div>
            <div className="form-group">
              <TextField
                label="Document Name"
                value={editForm.name}
                onChange={(_e, v) => setEditForm({ ...editForm, name: v ?? '' })}
              />
            </div>
            <div className="form-group">
              <label className="form-label">Category</label>
              <ReactDropdown
                name="editCategory"
                options={editCategoryOptions}
                defaultOption={editCategoryOptions.find(o => o.value === editForm.categoryId) || null}
                onChange={(opt) => setEditForm({ ...editForm, categoryId: Number(opt?.value) || 0 })}
                isCloseMenuOnSelect={true}
                isSorted={true}
                isClearable={false}
              />
            </div>
            <div className="form-group">
              <label className="form-label">Status</label>
              <ReactDropdown
                name="status"
                options={statusOptions.filter(opt => opt.value !== 'All')}
                defaultOption={statusOptions.find(o => o.value === editForm.status) ?? statusOptions[1]}
                onChange={(opt) => setEditForm({ ...editForm, status: (opt?.value as any) ?? 'Draft' })}
                isCloseMenuOnSelect={true}
                isSorted={false}
                isClearable={false}
              />
            </div>
            <div className="form-group">
              <TextField
                label="CTD Module"
                value={editForm.ctdModule}
                onChange={(_e, v) => setEditForm({ ...editForm, ctdModule: v ?? '' })}
              />
            </div>
            <div className="form-group">
              <TextField
                label="Submodule"
                value={editForm.submodule}
                onChange={(_e, v) => setEditForm({ ...editForm, submodule: v ?? '' })}
              />
            </div>
          </div>
        }
        yesButtonText="Save Changes"
        onClickOfYes={handleSaveEdit}
      />

      <CustomModal
        isModalOpenProps={isSignatureModalOpen}
        setModalpopUpFalse={setIsSignatureModalOpen}
        subject="Adobe Signature"
        isLoading={isLoading}
        message={
          <div>
            <TextField
              label="Signature"
              placeholder="Type your name to sign"
              value={signature}
              onChange={(_e, v) => setSignature(v ?? '')}
            />
            <p style={{ fontSize: 12, color: '#666', marginTop: 8 }}>
              Applying signature will create Commented and Final Signed documents.
            </p>
          </div>
        }
        yesButtonText="Apply Signature"
        onClickOfYes={handleFinalApprove}
        isYesButtonDisbale={!signature.trim()}
        closeButtonText="Cancel"
      />

      <CustomModal
        isModalOpenProps={!!compareVersion}
        setModalpopUpFalse={(open) => {
          if (!open) setCompareVersion(null);
        }}
        subject="Compare Metadata"
        closeButtonText="Close"
        isLoading={isLoading}
        message={
          compareVersion && viewingDocument ? (
            <div className="document-details">
              <div className="detail-item">
                <div className="detail-label">Status</div>
                <div className="detail-value">
                  <div>Current: {viewingDocument.status}</div>
                  <div>Previous: {compareVersion.Status || '-'}</div>
                </div>
              </div>
              <div className="detail-item">
                <div className="detail-label">Category</div>
                <div className="detail-value">
                  <div>Current: {viewingDocument.category || '-'}</div>
                  <div>Previous: {compareVersion.Category || '-'}</div>
                </div>
              </div>
              <div className="detail-item">
                <div className="detail-label">CTD Module</div>
                <div className="detail-value">
                  <div>Current: {viewingDocument.ctdModule || '-'}</div>
                  <div>Previous: {compareVersion.CTDModule || '-'}</div>
                </div>
              </div>
              <div className="detail-item">
                <div className="detail-label">Submodule</div>
                <div className="detail-value">
                  <div>Current: {viewingDocument.submodule || '-'}</div>
                  <div>Previous: {compareVersion.Submodule || '-'}</div>
                </div>
              </div>
            </div>
          ) : (
            ''
          )
        }
      />

    </div >
  );
};


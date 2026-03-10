/* eslint-disable @typescript-eslint/no-use-before-define */
/* eslint-disable @typescript-eslint/no-floating-promises */
import * as React from 'react';
import type { Template } from '../../../types';
import { DefaultButton, PrimaryButton, IconButton } from '@fluentui/react/lib/Button';
import { Link, Panel, PanelType, TooltipHost } from '@fluentui/react';
import { CustomModal } from '../../../../Common/CustomModal';
import { FontAwesomeIcon } from '@fortawesome/react-fontawesome';
import { faDownload, faEye, faFileExcel, faPenToSquare, faTrashCan, faUpload, faFileAlt, faCheckCircle, faClock, faBan, faPlus, faArrowsRotate } from '@fortawesome/free-solid-svg-icons';
import { Loader } from '../../../../Common/Loader/Loader';
import { UploadTemplatePage } from './UploadTemplatePage';
import { ExcelUploadModal } from './ExcelUploadModal';
import { MemoizedDataGridComponent } from '../../../../Common/DetailList/DataGridComponent';
import { ManageTemplatesData } from './ManageTemplatesData';
import ReactDropdown from '../../../../Common/ReactSelectDropdown';
import { MessageDialog, type MessageType } from '../../../../Common/Dialogs/MessageDialog';
import { TextField } from '@fluentui/react/lib/TextField';
import { FileIconHelper } from '../../../utils/fileIconHelper';
import { StatusBadge } from '../../../../Common/StatusBadge/StatusBadge';
import { SummaryCard } from '../../../../Common/SummaryCard/SummaryCard';
import { Breadcrumb } from '../../../../Common/Breadcrumb/Breadcrumb';

// Or define it locally if not exported from Util
const OFFICE_DOC_TYPES = ["doc", "docx", "rtf", "xls", "xlsx", "ppt", "pptx", "ods"];

import { ComponentNameEnum } from '../../../../../models/ComponentNameEnum';

export const ManageTemplates: React.FC<any> = (props) => {
  const {
    filteredTemplates,
    searchTerm,
    statusFilter,
    selectedIds,
    isDeleteDialogOpen,
    deleteIds,
    isCreatePageOpen,
    errorMessage,
    successMessage,
    isLoading,
    provider,
    categories,
    countries,
    ctdFolders,
    ectdSections,
    setSearchTerm,
    setStatusFilter,
    setSelectedIds,
    setIsDeleteDialogOpen,
    setIsCreatePageOpen,
    setSuccessMessage,
    loadTemplates,
    openDeleteDialog,
    handleDeleteConfirm,
    updateTemplate,
    buildAbsoluteFileUrl,
    gmpModels,
    tmfFolders,
    context
  } = ManageTemplatesData();

  const [isPreviewOpen, setIsPreviewOpen] = React.useState(false);
  const [previewingTemplate, setPreviewingTemplate] = React.useState<Template | null>(null);
  const [isEditMappingOpen, setIsEditMappingOpen] = React.useState(false);
  const [editingTemplate, setEditingTemplate] = React.useState<Template | null>(null);
  const [isExcelUploadOpen, setIsExcelUploadOpen] = React.useState(false);
  const [isPreviewSidebarCompact, setIsPreviewSidebarCompact] = React.useState(false);
  const [editForm, setEditForm] = React.useState({
    categoryId: 0,
    countryId: 0,
    status: 'Active' as 'Active' | 'Inactive',
    mappingType: 'None' as 'eCTD' | 'GMP' | 'TMF' | 'None',
    mappedCTDFolderId: 0,
    ectdSectionId: 0,
    ectdSubsection: '',
    mappedGMPModelId: 0,
    mappedTMFFolderId: 0
  });

  const categoryOptions = React.useMemo(() => categories.map((c) => ({ label: c.name, value: c.id })), [categories]);
  const countryOptions = React.useMemo(() => countries.map((c) => ({ label: c.name, value: c.id })), [countries]);
  const ctdFolderOptions = React.useMemo(() => ctdFolders.map((f) => ({ label: f.name, value: f.id })), [ctdFolders]);
  const ectdSectionOptionsList = React.useMemo(() => ectdSections.map((s) => ({ label: s.name, value: s.id })), [ectdSections]);
  const gmpModelOptions = React.useMemo(() => gmpModels.map((m) => ({ label: m.name, value: m.id })), [gmpModels]);
  const tmfFolderOptions = React.useMemo(() => tmfFolders.map((t) => ({ label: t.name, value: t.id })), [tmfFolders]);

  const statusOptions = React.useMemo(() => [
    { value: 'All', label: 'All Status' },
    { value: 'Active', label: 'Active' },
    { value: 'Inactive', label: 'Inactive' }
  ], []);

  const editStatusOptions = React.useMemo(() => [
    { label: 'Active', value: 'Active' },
    { label: 'Inactive', value: 'Inactive' }
  ], []);

  const mappingTypeOptions = React.useMemo(() => [
    { label: 'None', value: 'None' },
    { label: 'eCTD', value: 'eCTD' },
    { label: 'GMP', value: 'GMP' },
    { label: 'TMF', value: 'TMF' }
  ], []);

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
    if (successMessage) {
      showMessage('success', 'Success', successMessage);
    }
  }, [successMessage]);

  React.useEffect(() => {
    if (errorMessage) {
      showMessage('error', 'Error', errorMessage);
    }
  }, [errorMessage]);

  const openPreview = (t: Template) => {
    setPreviewingTemplate(t);
    setIsPreviewOpen(true);
  };

  const openEditMapping = (t: Template) => {
    setEditingTemplate(t);
    setEditForm({
      categoryId: (t as any).categoryId || 0,
      countryId: (t as any).countryId || 0,
      status: t.status || 'Active',
      mappingType: (t as any).mappingType || 'None',
      mappedCTDFolderId: (t as any).mappedCTDFolderId || 0,
      ectdSectionId: (t as any).ectdSectionId || (t as any).eCTDSectionId || 0,
      ectdSubsection: (t as any).eCTDSubsection || (t as any).ectdSubsection || t.ectdSubsection || '',
      mappedGMPModelId: (t as any).mappedGMPModelId || (t as any).MappedGMPModelId || 0,
      mappedTMFFolderId: (t as any).mappedTMFFolderId || (t as any).MappedTMFFolderId || 0
    });
    setIsEditMappingOpen(true);
  };

  const [isDownloading, setIsDownloading] = React.useState(false);

  const downloadTemplate = async (t: Template) => {
    const abs = buildAbsoluteFileUrl((t as any).fileRef || '');
    if (!abs || isDownloading) return;

    try {
      setIsDownloading(true);
      const response = await fetch(abs, {
        credentials: "include"
      });
      if (!response.ok) {
        throw new Error("Network response was not ok");
      }
      const blob = await response.blob();
      const blobUrl = window.URL.createObjectURL(blob);
      const link = document.createElement("a");
      link.href = blobUrl;
      link.download = t.name || "template.docx";
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
      window.URL.revokeObjectURL(blobUrl);
    } catch (error) {
      console.error("Download failed:", error);
      showMessage('error', 'Download Failed', 'Unable to download the template file.');
    } finally {
      setIsDownloading(false);
    }
  };

  const saveMapping = async () => {
    if (!editingTemplate) return;
    const updates: any = {
      ...(editForm.categoryId ? { CategoryId: editForm.categoryId } : {}),
      ...(editForm.countryId ? { CountryId: editForm.countryId } : {}),
      Status: editForm.status,
      MappingType: editForm.mappingType,
      IsEctdMapped: editForm.mappingType === 'eCTD'
    };
    if (editForm.mappingType === 'eCTD') {
      updates.MappedCTDFolderId = editForm.mappedCTDFolderId || null;
      updates.eCTDSectionId = editForm.ectdSectionId || null;
      updates.eCTDSubsection = (editForm.ectdSubsection || '').trim();
      updates.MappedGMPModelId = null;
      updates.MappedTMFFolderId = null;
    } else if (editForm.mappingType === 'GMP') {
      updates.MappedGMPModelId = (editForm as any).mappedGMPModelId || null;
      updates.MappedCTDFolderId = null;
      updates.eCTDSectionId = null;
      updates.eCTDSubsection = '';
      updates.MappedTMFFolderId = null;
    } else if (editForm.mappingType === 'TMF') {
      updates.MappedTMFFolderId = (editForm as any).mappedTMFFolderId || null;
      updates.MappedCTDFolderId = null;
      updates.eCTDSectionId = null;
      updates.eCTDSubsection = '';
      updates.MappedGMPModelId = null;
    } else {
      updates.MappedCTDFolderId = null;
      updates.eCTDSectionId = null;
      updates.eCTDSubsection = '';
      updates.MappedGMPModelId = null;
      updates.MappedTMFFolderId = null;
    }
    await updateTemplate(editingTemplate.id, updates);
    setIsEditMappingOpen(false);
    setEditingTemplate(null);
  };

  const columns: any[] = [
    {
      key: 'name',
      name: 'Template Name',
      fieldName: 'name',
      minWidth: 200,
      maxWidth: 350,
      isResizable: true,
      isSortingRequired: true,
      onRender: (item: Template) => {
        const iconInfo = FileIconHelper.getFileIcon(item.name);
        return (
          <TooltipHost content={item.name}>
            <div style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
              <div style={{
                fontSize: 16,
                width: 32,
                height: 32,
                display: 'flex',
                alignItems: 'center',
                justifyContent: 'center',
                background: iconInfo.bgColor,
                borderRadius: 4,
                color: iconInfo.color,
                flexShrink: 0
              }}>
                <FontAwesomeIcon icon={iconInfo.icon} />
              </div>
              <span style={{
                overflow: 'hidden',
                textOverflow: 'ellipsis',
                whiteSpace: 'nowrap'
              }}>
                {item.name}
              </span>
            </div>
          </TooltipHost>
        );
      }
    },
    {
      key: 'category',
      name: 'CATEGORY',
      fieldName: 'category',
      minWidth: 140,
      maxWidth: 220,
      isResizable: true,
      isSortingRequired: true,
      onRender: (item: Template) => (
        <TooltipHost content={item.category || 'N/A'}>
          <span className="grid-cell-content">{item.category || 'N/A'}</span>
        </TooltipHost>
      )
    },
    {
      key: 'country',
      name: 'COUNTRY',
      fieldName: 'country',
      minWidth: 110,
      maxWidth: 160,
      isResizable: true,
      isSortingRequired: true,
      onRender: (item: Template) => (
        <TooltipHost content={item.country || 'N/A'}>
          <span className="grid-cell-content">{item.country || 'N/A'}</span>
        </TooltipHost>
      )
    },
    {
      key: 'mappingType',
      name: 'Mapping Type',
      fieldName: 'mappingType',
      minWidth: 110,
      maxWidth: 140,
      isResizable: true,
      isSortingRequired: true,
      onRender: (item: Template) => {
        const mappingType = (item as any).mappingType || 'None';
        const bgColors: any = { eCTD: '#E8EAF6', GMP: '#FFF3E0', TMF: '#E0F2F1', None: '#F5F5F5' };
        const textColors: any = { eCTD: '#3949AB', GMP: '#E65100', TMF: '#00796B', None: '#666' };
        return (
          <span style={{
            background: bgColors[mappingType] || '#F5F5F5',
            color: textColors[mappingType] || '#666',
            padding: '4px 10px',
            borderRadius: '12px',
            fontSize: 12,
            fontWeight: 600,
            display: 'inline-block'
          }}>
            {mappingType}
          </span>
        );
      }
    },
    {
      key: 'mappedCTDFolder',
      name: 'CTD Folder',
      fieldName: 'mappedCTDFolder',
      minWidth: 130,
      maxWidth: 200,
      isResizable: true,
      isSortingRequired: false,
      onRender: (item: Template) => {
        const folder = item.mappedCTDFolder || 'Not Mapped';
        return (
          <TooltipHost content={folder}>
            <span className="grid-cell-content">{folder}</span>
          </TooltipHost>
        );
      }
    },
    {
      key: 'eCTDSection',
      name: 'eCTD Section',
      fieldName: 'eCTDSection',
      minWidth: 110,
      maxWidth: 150,
      isResizable: true,
      isSortingRequired: false,
      onRender: (item: Template) => {
        const section = item.eCTDSection || '-';
        return (
          <TooltipHost content={section}>
            <span className="grid-cell-content">{section}</span>
          </TooltipHost>
        );
      }
    },
    {
      key: 'uploadDate',
      name: 'Upload Date',
      fieldName: 'uploadDate',
      minWidth: 120,
      maxWidth: 160,
      isResizable: true,
      isSortingRequired: true
    },
    {
      key: 'status',
      name: 'STATUS',
      fieldName: 'status',
      minWidth: 100,
      maxWidth: 130,
      isResizable: true,
      isSortingRequired: true,
      onRender: (item: Template) => {
        const status = item.status ?? 'Inactive';
        return <StatusBadge status={status.toLowerCase()} size="small" />;
      }
    },
  ];

  // Calculate summary stats
  const totalTemplates = filteredTemplates.length;
  const activeTemplates = filteredTemplates.filter(t => t.status === 'Active').length;
  const inactiveTemplates = filteredTemplates.filter(t => t.status === 'Inactive').length;
  const ectdMapped = filteredTemplates.filter(t => (t as any).mappingType === 'eCTD').length;

  return (
    <div>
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
            { label: 'Manage Templates', isActive: true }
          ]}
        />
      </div>

      <div className="page-header" style={{ marginBottom: 20 }}>
        <div>
          <h1 className="mainTitle">Manage Templates</h1>
          <p className="ms-fontSize-14 ms-fontWeight-regular" style={{ color: '#666', marginTop: 4 }}>
            Track and manage document templates across categories and countries.
          </p>
        </div>
      </div>

      <>
        {/* Summary Cards */}
        <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(200px, 1fr))', gap: 16, marginBottom: 24 }}>
          <SummaryCard
            title="Total Templates"
            count={totalTemplates}
            icon={faFileAlt}
            color="blue"
          />
          <SummaryCard
            title="Active"
            count={activeTemplates}
            icon={faCheckCircle}
            color="green"
          />
          <SummaryCard
            title="Inactive"
            count={inactiveTemplates}
            icon={faBan}
            color="red"
          />
          <SummaryCard
            title="eCTD Mapped"
            count={ectdMapped}
            icon={faClock}
            color="orange"
          />
        </div>

        {/* Filters Section - Above Grid */}
        <div className="boxCard" style={{ marginBottom: 20, padding: '16px' }}>
          <div style={{ display: 'flex', gap: 16, alignItems: 'flex-end', flexWrap: 'wrap' }}>
            <div style={{ width: 220 }}>
              <label style={{ fontSize: 12, color: '#666', marginBottom: 4, display: 'block' }}>Status Filter</label>
              <ReactDropdown
                name="status"
                options={[
                  { label: 'All Status', value: 'All' },
                  { label: 'Active', value: 'Active' },
                  { label: 'Inactive', value: 'Inactive' }
                ]}
                defaultOption={{ value: statusFilter, label: statusFilter === 'All' ? 'All Status' : statusFilter }}
                onChange={(opt: any) => setStatusFilter(opt.value)}
              />
            </div>
            <DefaultButton
              onClick={() => {
                setStatusFilter('All');
                setSearchTerm('');
              }}
              style={{ marginBottom: 4 }}
            >
              Reset Filters
            </DefaultButton>
          </div>
        </div>

        {/* Templates Grid */}
        <div className="boxCard" style={{ padding: 0 }}>
          <MemoizedDataGridComponent
            items={filteredTemplates}
            columns={columns}
            reRenderComponent={true}
            isPagination={true}
            searchable={true}
            searchText={searchTerm}
            onSearchTextChange={(text: string) => setSearchTerm(text)}
            onSelectedItem={(items: Template[]) => setSelectedIds(items.map(i => i.id))}
            isAddNew={true}
            addNewContent={
              <div className="dflex pb-1">
                <Link
                  className="actionBtn iconSize btnRefresh icon-mr"
                  style={{ paddingBottom: "2px" }}
                  onClick={() => {
                    setSearchTerm('');
                    setStatusFilter('All');
                    loadTemplates();
                  }}
                >
                  <TooltipHost content={"Reset & Refresh Grid"}>
                    <FontAwesomeIcon icon={faArrowsRotate} />
                  </TooltipHost>
                </Link>
                <DefaultButton
                  key="excelUpload"
                  onClick={() => setIsExcelUploadOpen(true)}
                  className="btn btn-success icon-mr"
                  styles={{
                    root: { background: '#217346', borderColor: '#217346', color: '#fff' },
                    rootHovered: { background: '#1a5c37', borderColor: '#1a5c37', color: '#fff' }
                  }}
                >
                  <FontAwesomeIcon icon={faFileExcel} style={{ marginRight: 8 }} />
                  Excel Upload
                </DefaultButton>
                <PrimaryButton
                  key="add"
                  text="Upload Template"
                  className="btn btn-primary"
                  onClick={() => {
                    props.manageComponentView({
                      currentComponentName: ComponentNameEnum.AddTemplate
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
                          const t = filteredTemplates.find(i => i.id === selectedIds[0]);
                          if (t) openPreview(t);
                        }}
                      >
                        <TooltipHost content="Preview">
                          <FontAwesomeIcon icon={faEye} />
                        </TooltipHost>
                      </Link>
                      <Link
                        className="actionBtn iconSize btnGreen ml-10"
                        onClick={() => {
                          const t = filteredTemplates.find(i => i.id === selectedIds[0]);
                          if (t) void downloadTemplate(t);
                        }}
                      >
                        <TooltipHost content="Download">
                          <FontAwesomeIcon icon={faDownload} />
                        </TooltipHost>
                      </Link>
                      <Link
                        className="actionBtn iconSize btnEdit ml-10"
                        onClick={() => {
                          const item = filteredTemplates.find(i => i.id === selectedIds[0]);
                          if (item) {
                            props.manageComponentView({
                              currentComponentName: ComponentNameEnum.EditTemplate,
                              componentProps: { item }
                            });
                          }
                        }}
                      >
                        <TooltipHost content="Edit Mapping">
                          <FontAwesomeIcon icon={faPenToSquare} />
                        </TooltipHost>
                      </Link>
                    </>
                  )}
                  <Link
                    className="actionBtn iconSize btnDanger ml-10"
                    onClick={() => openDeleteDialog(selectedIds)}
                  >
                    <TooltipHost content="Delete">
                      <FontAwesomeIcon icon={faTrashCan} />
                    </TooltipHost>
                  </Link>
                </div>
              )
            }
          />
        </div>
      </>

      <CustomModal
        isModalOpenProps={isDeleteDialogOpen}
        setModalpopUpFalse={setIsDeleteDialogOpen}
        subject="Confirm Delete"
        isLoading={isLoading}
        message={`Are you sure you want to delete ${deleteIds.length} template(s)? This action cannot be undone.`}
        yesButtonText="Delete"
        onClickOfYes={handleDeleteConfirm}
        closeButtonText="Cancel"
      />

      <Panel
        isOpen={isPreviewOpen}
        onDismiss={() => {
          setIsPreviewOpen(false);
          setPreviewingTemplate(null);
        }}
        type={PanelType.custom}
        customWidth={isPreviewSidebarCompact ? '440px' : '62vw'}
        headerText={previewingTemplate ? `Template Preview - ${previewingTemplate.name}` : 'Template Preview'}
        closeButtonAriaLabel="Close"
        isLightDismiss
        onRenderNavigation={() => (
          <div style={{ display: 'flex', justifyContent: 'flex-end', alignItems: 'center', padding: '8px 8px 0' }}>
            <IconButton
              iconProps={{ iconName: isPreviewSidebarCompact ? 'BackToWindow' : 'ChromeMinimize' }}
              title={isPreviewSidebarCompact ? 'Expand sidebar' : 'Compact sidebar'}
              ariaLabel={isPreviewSidebarCompact ? 'Expand sidebar' : 'Compact sidebar'}
              onClick={() => setIsPreviewSidebarCompact((prev) => !prev)}
            />
          </div>
        )}
      >
        {previewingTemplate ? (
          <div>
            <div className="document-details" style={{ marginBottom: 12 }}>
              <div className="detail-item">
                <div className="detail-label">Category</div>
                <div className="detail-value">{previewingTemplate.category || '-'}</div>
              </div>
              <div className="detail-item">
                <div className="detail-label">Country</div>
                <div className="detail-value">{(previewingTemplate as any).country || '-'}</div>
              </div>
              <div className="detail-item">
                <div className="detail-label">Mapping</div>
                <div className="detail-value">{(previewingTemplate as any).mappingType || '-'}</div>
              </div>
            </div>

            <div style={{ display: 'flex', gap: 8, marginBottom: 12 }}>
              <PrimaryButton
                className="btn btn-primary"
                onClick={() => downloadTemplate(previewingTemplate)}
                styles={{
                  root: { background: '#1E88E5', border: '1px solid rgb(30, 136, 229)' },
                  rootHovered: { background: '#1565C0', border: '1px solid rgb(30, 136, 229)' },
                  rootPressed: { background: '#0D47A1', border: '1px solid rgb(30, 136, 229)' }
                }}
              >
                <FontAwesomeIcon icon={faDownload} style={{ marginRight: 8 }} />
                Download
              </PrimaryButton>
              <DefaultButton onClick={() => { setIsPreviewOpen(false); openEditMapping(previewingTemplate); }}>
                <FontAwesomeIcon icon={faPenToSquare} style={{ marginRight: 8 }} />
                Edit
              </DefaultButton>
              <DefaultButton
                onClick={() => openDeleteDialog([previewingTemplate.id])}
                styles={{
                  root: { background: '#d32f2f', borderColor: '#d32f2f', color: '#fff' },
                  rootHovered: { background: '#c62828', borderColor: '#c62828', color: '#fff' }
                }}
              >
                <FontAwesomeIcon icon={faTrashCan} style={{ marginRight: 8 }} />
                Delete
              </DefaultButton>
            </div>

            {(() => {
              const items = previewingTemplate as any;
              const webUrl = context.pageContext.web.absoluteUrl;
              const filePath = items.serverRedirectedEmbedUrl ? items.serverRedirectedEmbedUrl : (items.fileRef ? window.location.origin + items.fileRef : "");

              if (!filePath) return <div className="field-error">Template preview URL not available.</div>;

              const embedFullFilePath = `${webUrl}/_layouts/15/Doc.aspx?sourcedoc=${items.serverRedirectedEmbedUrl || ""}&action=embedview`;
              const fileType = filePath.split('.').pop()?.toLowerCase();

              const isOfficeDoc = OFFICE_DOC_TYPES.indexOf(fileType || '') >= 0;
              const documentPath = isOfficeDoc ? embedFullFilePath : (fileType === "zip" ? `${filePath}?web=1&action=embedview` : filePath);

              return (
                <iframe
                  title={previewingTemplate.name}
                  src={documentPath}
                  style={{ width: '100%', height: '75vh', border: '1px solid #e5e5e5', borderRadius: '4px' }}
                />
              );
            })()}
          </div>
        ) : null}
      </Panel>

      <CustomModal
        isModalOpenProps={isEditMappingOpen}
        setModalpopUpFalse={(open) => {
          setIsEditMappingOpen(open);
          if (!open) setEditingTemplate(null);
        }}
        subject={`Edit Template Mapping${editingTemplate ? ` - ${editingTemplate.name}` : ''}`}
        isLoading={isLoading}
        closeButtonText="Cancel"
        yesButtonText="Save"
        onClickOfYes={() => void saveMapping()}
        message={
          <div>
            <div className="ms-Grid">
              <div className="ms-Grid-row mt-10">
                <div className="ms-Grid-col ms-sm12 ms-md6 ms-lg6">
                  <label className="form-label">Category</label>
                  <ReactDropdown
                    name="category"
                    options={categoryOptions}
                    defaultOption={categoryOptions.find((o) => o.value === editForm.categoryId) ?? null}
                    placeholder="-- Select Category --"
                    onChange={(opt) => setEditForm({ ...editForm, categoryId: Number(opt?.value) || 0 })}
                    isCloseMenuOnSelect={true}
                    isSorted={true}
                    isClearable={false}
                  />
                </div>
                <div className="ms-Grid-col ms-sm12 ms-md6 ms-lg6">
                  <label className="form-label">Country</label>
                  <ReactDropdown
                    name="country"
                    options={countryOptions}
                    defaultOption={countryOptions.find((o) => o.value === editForm.countryId) ?? null}
                    placeholder="-- Select Country --"
                    onChange={(opt) => setEditForm({ ...editForm, countryId: Number(opt?.value) || 0 })}
                    isCloseMenuOnSelect={true}
                    isSorted={true}
                    isClearable={false}
                  />
                </div>
              </div>

              <div className="ms-Grid-row mt-10">
                <div className="ms-Grid-col ms-sm12 ms-md6 ms-lg6">
                  <label className="form-label">Status</label>
                  <ReactDropdown
                    name="status"
                    options={editStatusOptions}
                    defaultOption={editStatusOptions.find((o) => o.value === editForm.status) ?? null}
                    onChange={(opt) => setEditForm({ ...editForm, status: ((opt?.value) ?? 'Active') as any })}
                    isCloseMenuOnSelect={true}
                    isSorted={false}
                    isClearable={false}
                  />
                </div>
                <div className="ms-Grid-col ms-sm12 ms-md6 ms-lg6">
                  <label className="form-label">Mapping Type</label>
                  <ReactDropdown
                    name="mappingType"
                    options={mappingTypeOptions}
                    defaultOption={mappingTypeOptions.find((o) => o.value === editForm.mappingType) ?? null}
                    onChange={(opt) => {
                      const next = ((opt?.value as any) ?? 'None') as any;
                      setEditForm({
                        ...editForm,
                        mappingType: next,
                        mappedCTDFolderId: next === 'eCTD' ? editForm.mappedCTDFolderId : 0,
                        ectdSectionId: next === 'eCTD' ? editForm.ectdSectionId : 0,
                        ectdSubsection: next === 'eCTD' ? editForm.ectdSubsection : '',
                        mappedGMPModelId: next === 'GMP' ? (editForm as any).mappedGMPModelId : 0,
                        mappedTMFFolderId: next === 'TMF' ? (editForm as any).mappedTMFFolderId : 0
                      });
                    }}
                    isCloseMenuOnSelect={true}
                    isSorted={false}
                    isClearable={false}
                  />
                </div>
              </div>

              {editForm.mappingType === 'GMP' && (
                <div className="ms-Grid-row mt-10">
                  <div className="ms-Grid-col ms-sm12">
                    <label className="form-label">Mapped GMP Model</label>
                    <ReactDropdown
                      name="mappedGMPModel"
                      options={gmpModelOptions}
                      defaultOption={gmpModelOptions.find((o) => o.value === (editForm as any).mappedGMPModelId) ?? null}
                      placeholder="-- Select GMP Model --"
                      onChange={(opt) => setEditForm({ ...editForm, mappedGMPModelId: Number(opt?.value) || 0 } as any)}
                      isCloseMenuOnSelect={true}
                      isSorted={true}
                      isClearable={false}
                    />
                  </div>
                </div>
              )}

              {editForm.mappingType === 'TMF' && (
                <div className="ms-Grid-row mt-10">
                  <div className="ms-Grid-col ms-sm12">
                    <label className="form-label">Mapped TMF Folder</label>
                    <ReactDropdown
                      name="mappedTMFFolder"
                      options={tmfFolderOptions}
                      defaultOption={tmfFolderOptions.find((o) => o.value === (editForm as any).mappedTMFFolderId) ?? null}
                      placeholder="-- Select TMF Folder --"
                      onChange={(opt) => setEditForm({ ...editForm, mappedTMFFolderId: Number(opt?.value) || 0 } as any)}
                      isCloseMenuOnSelect={true}
                      isSorted={true}
                      isClearable={false}
                    />
                  </div>
                </div>
              )}

              {editForm.mappingType === 'eCTD' && (
                <>
                  <div className="ms-Grid-row mt-10">
                    <div className="ms-Grid-col ms-sm12 ms-md6 ms-lg6">
                      <label className="form-label">Mapped CTD Folder</label>
                      <ReactDropdown
                        name="mappedCTDFolder"
                        options={ctdFolderOptions}
                        defaultOption={ctdFolderOptions.find((o) => o.value === editForm.mappedCTDFolderId) ?? null}
                        placeholder="-- Select CTD Folder --"
                        onChange={(opt) => setEditForm({ ...editForm, mappedCTDFolderId: Number(opt?.value) || 0 })}
                        isCloseMenuOnSelect={true}
                        isSorted={true}
                        isClearable={false}
                      />
                    </div>
                    <div className="ms-Grid-col ms-sm12 ms-md6 ms-lg6">
                      <label className="form-label">eCTD Section</label>
                      <ReactDropdown
                        name="ectdSection"
                        options={ectdSectionOptionsList}
                        defaultOption={ectdSectionOptionsList.find((o) => o.value === editForm.ectdSectionId) ?? null}
                        placeholder="-- Select eCTD Section --"
                        onChange={(opt) => setEditForm({ ...editForm, ectdSectionId: Number(opt?.value) || 0 })}
                        isCloseMenuOnSelect={true}
                        isSorted={true}
                        isClearable={false}
                      />
                    </div>
                  </div>
                  <div className="ms-Grid-row mt-10">
                    <div className="ms-Grid-col ms-sm12 ms-md12 ms-lg12">
                      <TextField
                        label="eCTD Subsection (Optional)"
                        value={editForm.ectdSubsection}
                        onChange={(_e, v) => setEditForm({ ...editForm, ectdSubsection: v ?? '' })}
                      />
                    </div>
                  </div>
                </>
              )}
            </div>
          </div>
        }
      />
      <ExcelUploadModal
        isOpen={isExcelUploadOpen}
        onClose={() => setIsExcelUploadOpen(false)}
        onSuccess={() => {
          void loadTemplates();
          setIsExcelUploadOpen(false);
          setSuccessMessage('Templates uploaded from Excel successfully.');
        }}
        provider={provider}
        categories={categories}
        countries={countries}
        ctdFolders={ctdFolders}
        ectdSections={ectdSections}
      />

    </div>
  );
};

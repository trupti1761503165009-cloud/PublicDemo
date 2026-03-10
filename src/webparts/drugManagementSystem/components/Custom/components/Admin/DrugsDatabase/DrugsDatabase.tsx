import * as React from 'react';
import { DefaultButton, PrimaryButton } from '@fluentui/react/lib/Button';
import { TextField } from '@fluentui/react/lib/TextField';
import { Link, TooltipHost } from '@fluentui/react';
import { FontAwesomeIcon } from '@fortawesome/react-fontawesome';
import { faArrowLeft, faEye, faPenToSquare, faPlus, faTrashCan, faCapsules, faCheckCircle, faFlask, faClock, faArrowsRotate } from '@fortawesome/free-solid-svg-icons';
import { CustomModal } from '../../../../Common/CustomModal';
import ReactDropdown, { type IReactDropOptionProps } from '../../../../Common/ReactSelectDropdown';
import { ICustomColumn, MemoizedDataGridComponent } from '../../../../Common/DetailList/DataGridComponent';
import { Loader } from '../../../../Common/Loader/Loader';
import { MessageDialog, type MessageType } from '../../../../Common/Dialogs/MessageDialog';
import '../DrugsDatabase.css';
import { DrugsDatabaseData, type DrugItem } from './DrugsDatabaseData';
import { FormActions } from '../../../../Common/FormActions/FormActions';
import { StatusBadge } from '../../../../Common/StatusBadge/StatusBadge';
import { Breadcrumb } from '../../../../Common/Breadcrumb/Breadcrumb';
import { SummaryCard } from '../../../../Common/SummaryCard/SummaryCard';

import { ComponentNameEnum } from '../../../../../models/ComponentNameEnum';

export const DrugsDatabase: React.FC<any> = (props) => {
  const {
    filteredDrugs,
    searchTerm,
    statusFilter,
    statusOptions,
    selectedIds,
    isDeleteDialogOpen,
    formData,
    fieldErrors,
    isLoading,
    setSearchTerm,
    setStatusFilter,
    setSelectedIds,
    setIsDeleteDialogOpen,
    setFormData,
    resetForm,
    handleAddDrug,
    openEditDrug,
    handleEditDrug,
    handleDeleteDrug,
    confirmDeleteDrug,
    handleBulkDelete,
    totalDrugs,
    activeDrugs,
    inactiveDrugs,
    inDevelopmentDrugs
  } = DrugsDatabaseData();

  // Message Dialog State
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

  const statusOptionsList: IReactDropOptionProps[] = React.useMemo(
    () => [{ label: 'All Status', value: 'All' }, ...statusOptions.map(option => ({ label: option, value: option }))],
    [statusOptions]
  );

  const statusDefault = React.useMemo(
    () => statusOptionsList.find(o => o.value === statusFilter) ?? statusOptionsList[0],
    [statusFilter, statusOptionsList]
  );

  const columns: ICustomColumn[] = [
    {
      key: 'name',
      name: 'Drug Name',
      fieldName: 'name',
      minWidth: 200,
      maxWidth: 280,
      isSortingRequired: true,
      onRender: (item: DrugItem) => (
        <TooltipHost content={item.name}>
          <span style={{ display: 'block', overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>
            {item.name}
          </span>
        </TooltipHost>
      )
    },
    {
      key: 'category',
      name: 'CATEGORY',
      fieldName: 'category',
      minWidth: 160,
      maxWidth: 220,
      isSortingRequired: true,
      onRender: (item: DrugItem) => (
        <TooltipHost content={item.category || '-'}>
          <span style={{ display: 'block', overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>
            {item.category || '-'}
          </span>
        </TooltipHost>
      )
    },
    {
      key: 'status',
      name: 'Status',
      fieldName: 'status',
      minWidth: 120,
      maxWidth: 160,
      isSortingRequired: true,
      onRender: (item: DrugItem) => (
        <span className={`status-badge status-${item.status.toLowerCase().replace(/\s+/g, '-')}`}>
          {item.status}
        </span>
      )
    },
    {
      key: 'description',
      name: 'Description',
      fieldName: 'description',
      minWidth: 220,
      maxWidth: 320,
      isSortingRequired: false,
      onRender: (item: DrugItem) => (
        <TooltipHost content={item.description || '-'}>
          <span style={{ display: 'block', overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>
            {item.description || '-'}
          </span>
        </TooltipHost>
      )
    },
  ];




  // LIST VIEW
  return (
    <div className="drugs-database" data-testid="drugs-database-page">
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

      <Breadcrumb
        items={[
          { label: 'Home', onClick: () => { } },
          { label: 'Drugs Database', isActive: true }
        ]}
      />
      <div className="page-header">
        <h1 className="page-title">Drugs Database</h1>
        <p className="page-subtitle">Manage drug records and associated metadata</p>
      </div>

      <div className="summary-cards-container" style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(240px, 1fr))', gap: '20px', marginBottom: '24px' }}>
        <SummaryCard
          title="Total Drugs"
          count={totalDrugs}
          icon={faCapsules}
          color="blue"
        />
        <SummaryCard
          title="Active"
          count={activeDrugs}
          icon={faCheckCircle}
          color="green"
        />
        <SummaryCard
          title="In Development"
          count={inDevelopmentDrugs}
          icon={faFlask}
          color="purple"
        />
        <SummaryCard
          title="Inactive"
          count={inactiveDrugs}
          icon={faClock}
          color="orange"
        />
      </div>

      <div className="boxCard" style={{ marginBottom: 20, padding: '16px' }}>
        <div style={{ display: 'flex', gap: 16, alignItems: 'flex-end', flexWrap: 'wrap' }}>
          <div style={{ width: 220 }}>
            <label style={{ fontSize: 12, color: '#666', marginBottom: 4, display: 'block' }}>Status Filter</label>
            <ReactDropdown
              name="statusFilter"
              options={statusOptionsList}
              defaultOption={statusDefault}
              onChange={(opt) => setStatusFilter(opt?.value ?? 'All')}
              isCloseMenuOnSelect={true}
              isSorted={false}
              isClearable={false}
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

      <div className="boxCard" style={{ padding: 0 }}>
        <MemoizedDataGridComponent
          items={filteredDrugs}
          columns={columns}
          reRenderComponent={true}
          isSearchable={true}
          searchText={searchTerm}
          onSearchTextChange={setSearchTerm}
          isPagination={true}
          isDisplayScrollablePane={true}
          isRefresh={false}
          isHeaderVisible={true}
          isselectedItem={true}
          onSelectedItem={(items: DrugItem[]) => setSelectedIds(items.map(i => i.id))}
          isAddNew={true}
          addNewContent={
            <div className="dflex pb-1">
              <Link
                className="actionBtn iconSize btnRefresh icon-mr"
                style={{ paddingBottom: "2px" }}
                onClick={() => {
                  setStatusFilter('All');
                  setSearchTerm('');
                }}
              >
                <TooltipHost content={"Reset & Refresh Grid"}>
                  <FontAwesomeIcon icon={faArrowsRotate} />
                </TooltipHost>
              </Link>
              <PrimaryButton
                key="addDrug"
                text="Add Drug"
                className="btn btn-primary"
                onClick={() => {
                  props.manageComponentView({
                    currentComponentName: ComponentNameEnum.AddDrug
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
                        const item = filteredDrugs.find(i => i.id === selectedIds[0]);
                        if (item) {
                          props.manageComponentView({
                            currentComponentName: ComponentNameEnum.EditDrug,
                            componentProps: { item, mode: 'view' }
                          });
                        }
                      }}
                    >
                      <TooltipHost content="View Detail">
                        <FontAwesomeIcon icon={faEye} />
                      </TooltipHost>
                    </Link>
                    <Link
                      className="actionBtn iconSize btnEdit ml-10"
                      onClick={() => {
                        const item = filteredDrugs.find(i => i.id === selectedIds[0]);
                        if (item) {
                          props.manageComponentView({
                            currentComponentName: ComponentNameEnum.EditDrug,
                            componentProps: { item, mode: 'edit' }
                          });
                        }
                      }}
                    >
                      <TooltipHost content="Edit Detail">
                        <FontAwesomeIcon icon={faPenToSquare} />
                      </TooltipHost>
                    </Link>
                  </>
                )}
                <Link
                  className="actionBtn iconSize btnDanger ml-10"
                  onClick={handleBulkDelete}
                >
                  <TooltipHost content="Delete Selected">
                    <FontAwesomeIcon icon={faTrashCan} />
                  </TooltipHost>
                </Link>
              </div>
            )
          }
        />
      </div>

      {/* Delete Confirmation Modal */}
      <CustomModal
        isModalOpenProps={isDeleteDialogOpen}
        setModalpopUpFalse={(open) => {
          if (!open) setIsDeleteDialogOpen(false);
        }}
        subject="Delete Drug"
        isLoading={isLoading}
        message="Are you sure you want to delete this drug? This action cannot be undone."
        yesButtonText="Delete"
        onClickOfYes={confirmDeleteDrug}
        closeButtonText="Cancel"
        onClose={() => setIsDeleteDialogOpen(false)}
      />
    </div>
  );
};

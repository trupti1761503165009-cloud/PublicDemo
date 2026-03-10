/* eslint-disable @typescript-eslint/no-floating-promises */
import * as React from 'react';
import { DefaultButton, PrimaryButton } from '@fluentui/react/lib/Button';
import { TextField } from '@fluentui/react/lib/TextField';
import ReactDropdown from '../../../../Common/ReactSelectDropdown';
import DragandDropFilePicker from '../../../../Common/dragandDrop/DragandDropFilePicker';
import { Loader } from '../../../../Common/Loader/Loader';
import { RequiredLabel } from '../../../../Common/RequiredLabel';
import { MessageDialog, type MessageType } from '../../../../Common/Dialogs/MessageDialog';
import { UploadTemplateModalData } from '../UploadTemplateModal/UploadTemplateModalData';
import { FontAwesomeIcon } from '@fortawesome/react-fontawesome';
import { faSave, faTimes } from '@fortawesome/free-solid-svg-icons';

interface UploadTemplatePageProps {
  onCancel: () => void;
  onSuccess: () => void;
  editMode?: boolean;
  editData?: any;
}

export const UploadTemplatePage: React.FC<UploadTemplatePageProps> = ({ onCancel, onSuccess, editMode = false, editData }) => {
  const {
    formData,
    setFormData,
    categories,
    countries,
    ctdFolders,
    ectdSections,
    selectedFiles,
    errorMessage,
    fieldErrors,
    isUploading,
    canUpload,
    handleFileSelection,
    handleUpload,
    closeAndReset,
    gmpModels,
    tmfFolders
  } = UploadTemplateModalData({ onClose: onCancel, onSuccess });

  // Local validation state
  const [localErrors, setLocalErrors] = React.useState<Record<string, string>>({});
  const [messageDialog, setMessageDialog] = React.useState<{
    hidden: boolean;
    type: MessageType;
    title: string;
    message: string;
    fields: string[];
  }>({ hidden: true, type: 'info', title: '', message: '', fields: [] });

  // Initialize edit data
  React.useEffect(() => {
    if (editMode && editData) {
      setFormData({
        name: editData.name || '',
        categoryId: editData.categoryId || 0,
        countryId: editData.countryId || 0,
        status: editData.status || 'Active',
        mappingType: editData.mappingType || 'None',
        mappedCTDFolderId: editData.mappedCTDFolderId || 0,
        ectdSectionId: editData.ectdSectionId || 0,
        ectdSubsection: editData.ectdSubsection || editData.eCTDSubsection || '',
        mappedGMPModelId: editData.mappedGMPModelId || 0,
        mappedTMFFolderId: editData.mappedTMFFolderId || 0
      });
    }
  }, [editMode, editData]);

  const showMessage = (type: MessageType, title: string, message: string, fields: string[] = []) => {
    setMessageDialog({ hidden: false, type, title, message, fields });
  };

  const hideMessage = () => {
    setMessageDialog(prev => ({ ...prev, hidden: true }));
  };

  const categoryOptions = React.useMemo(() => categories.map(category => ({ label: category.name, value: category.id })), [categories]);
  const countryOptions = React.useMemo(() => countries.map(c => ({ label: c.name, value: c.id })), [countries]);
  const ctdFolderOptions = React.useMemo(() => ctdFolders.map(f => ({ label: f.name, value: f.id })), [ctdFolders]);
  const ectdSectionOptions = React.useMemo(() => ectdSections.map(s => ({ label: s.name, value: s.id })), [ectdSections]);
  const gmpModelOptions = React.useMemo(() => (gmpModels || []).map(m => ({ label: m.name, value: m.id })), [gmpModels]);
  const tmfFolderOptions = React.useMemo(() => (tmfFolders || []).map(f => ({ label: f.name, value: f.id })), [tmfFolders]);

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

  const categoryDefault = React.useMemo(
    () => categoryOptions.find(o => o.value === formData.categoryId) ?? null,
    [categoryOptions, formData.categoryId]
  );
  const countryDefault = React.useMemo(
    () => countryOptions.find(o => o.value === formData.countryId) ?? null,
    [countryOptions, formData.countryId]
  );
  const ctdFolderDefault = React.useMemo(
    () => ctdFolderOptions.find(o => o.value === formData.mappedCTDFolderId) ?? null,
    [ctdFolderOptions, formData.mappedCTDFolderId]
  );
  const ectdSectionDefault = React.useMemo(
    () => ectdSectionOptions.find(o => o.value === formData.ectdSectionId) ?? null,
    [ectdSectionOptions, formData.ectdSectionId]
  );
  const gmpModelDefault = React.useMemo(
    () => gmpModelOptions.find(o => o.value === (formData as any).mappedGMPModelId) ?? null,
    [gmpModelOptions, (formData as any).mappedGMPModelId]
  );
  const tmfFolderDefault = React.useMemo(
    () => tmfFolderOptions.find(o => o.value === (formData as any).mappedTMFFolderId) ?? null,
    [tmfFolderOptions, (formData as any).mappedTMFFolderId]
  );

  React.useEffect(() => {
    if (errorMessage) {
      showMessage('error', 'Error', errorMessage);
    }
  }, [errorMessage]);

  // Validate before submit
  const validateForm = (): boolean => {
    const errors: Record<string, string> = {};

    if (!formData.name?.trim()) {
      errors.name = 'Template Name is required';
    }

    if (!editMode && selectedFiles.length === 0) {
      errors.file = 'Please upload a file';
    }

    if (formData.mappingType === 'eCTD') {
      if (!formData.mappedCTDFolderId) errors.mappedCTDFolderId = 'CTD Folder is required for eCTD mapping';
      if (!formData.ectdSectionId) errors.ectdSectionId = 'eCTD Section is required';
    } else if (formData.mappingType === 'GMP') {
      if (!(formData as any).mappedGMPModelId) errors.mappedGMPModelId = 'GMP Model is required';
    } else if (formData.mappingType === 'TMF') {
      if (!(formData as any).mappedTMFFolderId) errors.mappedTMFFolderId = 'TMF Folder is required';
    }

    setLocalErrors(errors);

    if (Object.keys(errors).length > 0) {
      return false;
    }

    return true;
  };

  const handleSave = () => {
    if (validateForm()) {
      handleUpload();
    }
  };

  const getFieldErrorStyle = (fieldName: string) => {
    const hasError = localErrors[fieldName] || (fieldErrors as Record<string, string> | undefined)?.[fieldName];
    return hasError ? { borderColor: '#d32f2f', borderWidth: 2 } : undefined;
  };

  return (
    <div className="ms-Grid">
      {isUploading && <Loader />}

      <MessageDialog
        hidden={messageDialog.hidden}
        onDismiss={hideMessage}
        type={messageDialog.type}
        title={messageDialog.title}
        message={messageDialog.message}
        fields={messageDialog.fields}
      />

      <div className="ms-Grid-row mt-10">
        <div className="ms-Grid-col ms-sm12 ms-md12 ms-lg12">
          <RequiredLabel text="Template Name" />
          <TextField
            label=""
            placeholder="e.g., Clinical Trial Protocol v3.0"
            value={formData.name}
            onChange={(_e, v) => {
              setFormData({ ...formData, name: v ?? '' });
              if (localErrors.name) setLocalErrors({ ...localErrors, name: '' });
            }}
            required
            errorMessage={localErrors.name || fieldErrors?.name}
            styles={{
              fieldGroup: getFieldErrorStyle('name')
            }}
          />
        </div>
      </div>

      <div className="ms-Grid-row mt-10">
        <div className="ms-Grid-col ms-sm12 ms-md4 ms-lg4">
          <label style={{ fontSize: 14, fontWeight: 500, display: 'block', marginBottom: 4 }}>Category</label>
          <ReactDropdown
            name="templateCategory"
            options={categoryOptions}
            defaultOption={categoryDefault}
            placeholder="-- Select Category --"
            onChange={(opt) => setFormData({ ...formData, categoryId: Number(opt?.value) || 0 })}
            isCloseMenuOnSelect={true}
            isSorted={true}
            isClearable={false}
          />
        </div>
        <div className="ms-Grid-col ms-sm12 ms-md4 ms-lg4">
          <label style={{ fontSize: 14, fontWeight: 500, display: 'block', marginBottom: 4 }}>Country</label>
          <ReactDropdown
            name="templateCountry"
            options={countryOptions}
            defaultOption={countryDefault}
            placeholder="-- Select Country --"
            onChange={(opt) => setFormData({ ...formData, countryId: Number(opt?.value) || 0 })}
            isCloseMenuOnSelect={true}
            isSorted={true}
            isClearable={false}
          />
        </div>
        <div className="ms-Grid-col ms-sm12 ms-md4 ms-lg4">
          <label style={{ fontSize: 14, fontWeight: 500, display: 'block', marginBottom: 4 }}>Status</label>
          <ReactDropdown
            name="templateStatus"
            options={editStatusOptions}
            defaultOption={editStatusOptions.find(o => o.value === formData.status) ?? editStatusOptions[0]}
            onChange={(opt) => setFormData({ ...formData, status: (opt?.value as 'Active' | 'Inactive') ?? 'Active' })}
            isCloseMenuOnSelect={true}
            isSorted={false}
            isClearable={false}
          />
        </div>
      </div>

      <div className="ms-Grid-row mt-10">
        <div className="ms-Grid-col ms-sm12 ms-md4 ms-lg4">
          <label style={{ fontSize: 14, fontWeight: 500, display: 'block', marginBottom: 4 }}>Mapping Type</label>
          <ReactDropdown
            name="mappingType"
            options={mappingTypeOptions}
            defaultOption={mappingTypeOptions.find(o => o.value === formData.mappingType) ?? mappingTypeOptions[0]}
            onChange={(opt) => {
              const next = ((opt?.value as any) ?? 'None') as any;
              setFormData({
                ...formData,
                mappingType: next,
                mappedCTDFolderId: next === 'eCTD' ? formData.mappedCTDFolderId : 0,
                ectdSectionId: next === 'eCTD' ? formData.ectdSectionId : 0,
                ectdSubsection: next === 'eCTD' ? formData.ectdSubsection : '',
                mappedGMPModelId: next === 'GMP' ? (formData as any).mappedGMPModelId : 0,
                mappedTMFFolderId: next === 'TMF' ? (formData as any).mappedTMFFolderId : 0
              });
            }}
            isCloseMenuOnSelect={true}
            isSorted={false}
            isClearable={false}
          />
        </div>

        {formData.mappingType === 'GMP' && (
          <div className="ms-Grid-col ms-sm12 ms-md8 ms-lg8">
            <label style={{ fontSize: 14, fontWeight: 500, display: 'block', marginBottom: 4, color: localErrors.mappedGMPModelId ? '#d32f2f' : undefined }}>Mapped GMP Model *</label>
            <ReactDropdown
              name="mappedGMPModel"
              options={gmpModelOptions}
              defaultOption={gmpModelDefault}
              placeholder="-- Select GMP Model --"
              onChange={(opt) => {
                setFormData({ ...formData, mappedGMPModelId: Number(opt?.value) || 0 } as any);
                if (localErrors.mappedGMPModelId) setLocalErrors({ ...localErrors, mappedGMPModelId: '' });
              }}
              isCloseMenuOnSelect={true}
              isSorted={true}
              isClearable={false}
            />
            {localErrors.mappedGMPModelId && <div style={{ color: '#d32f2f', fontSize: 12, marginTop: 4 }}>{localErrors.mappedGMPModelId}</div>}
          </div>
        )}

        {formData.mappingType === 'TMF' && (
          <div className="ms-Grid-col ms-sm12 ms-md8 ms-lg8">
            <label style={{ fontSize: 14, fontWeight: 500, display: 'block', marginBottom: 4, color: localErrors.mappedTMFFolderId ? '#d32f2f' : undefined }}>Mapped TMF Folder *</label>
            <ReactDropdown
              name="mappedTMFFolder"
              options={tmfFolderOptions}
              defaultOption={tmfFolderDefault}
              placeholder="-- Select TMF Folder --"
              onChange={(opt) => {
                setFormData({ ...formData, mappedTMFFolderId: Number(opt?.value) || 0 } as any);
                if (localErrors.mappedTMFFolderId) setLocalErrors({ ...localErrors, mappedTMFFolderId: '' });
              }}
              isCloseMenuOnSelect={true}
              isSorted={true}
              isClearable={false}
            />
            {localErrors.mappedTMFFolderId && <div style={{ color: '#d32f2f', fontSize: 12, marginTop: 4 }}>{localErrors.mappedTMFFolderId}</div>}
          </div>
        )}

        {formData.mappingType === 'eCTD' && (
          <>
            <div className="ms-Grid-col ms-sm12 ms-md4 ms-lg4">
              <label style={{ fontSize: 14, fontWeight: 500, display: 'block', marginBottom: 4, color: localErrors.mappedCTDFolderId ? '#d32f2f' : undefined }}>Mapped CTD Folder *</label>
              <ReactDropdown
                name="mappedCTDFolder"
                options={ctdFolderOptions}
                defaultOption={ctdFolderDefault}
                placeholder="-- Select CTD Folder --"
                onChange={(opt) => {
                  setFormData({ ...formData, mappedCTDFolderId: Number(opt?.value) || 0 });
                  if (localErrors.mappedCTDFolderId) setLocalErrors({ ...localErrors, mappedCTDFolderId: '' });
                }}
                isCloseMenuOnSelect={true}
                isSorted={true}
                isClearable={false}
              />
              {localErrors.mappedCTDFolderId && <div style={{ color: '#d32f2f', fontSize: 12, marginTop: 4 }}>{localErrors.mappedCTDFolderId}</div>}
            </div>
            <div className="ms-Grid-col ms-sm12 ms-md4 ms-lg4">
              <label style={{ fontSize: 14, fontWeight: 500, display: 'block', marginBottom: 4, color: localErrors.ectdSectionId ? '#d32f2f' : undefined }}>eCTD Section *</label>
              <ReactDropdown
                name="ectdSection"
                options={ectdSectionOptions}
                defaultOption={ectdSectionDefault}
                placeholder="-- Select eCTD Section --"
                onChange={(opt) => {
                  setFormData({ ...formData, ectdSectionId: Number(opt?.value) || 0 });
                  if (localErrors.ectdSectionId) setLocalErrors({ ...localErrors, ectdSectionId: '' });
                }}
                isCloseMenuOnSelect={true}
                isSorted={true}
                isClearable={false}
              />
              {localErrors.ectdSectionId && <div style={{ color: '#d32f2f', fontSize: 12, marginTop: 4 }}>{localErrors.ectdSectionId}</div>}
            </div>
          </>
        )}
      </div>

      {formData.mappingType === 'eCTD' && (
        <div className="ms-Grid-row mt-10">
          <div className="ms-Grid-col ms-sm12 ms-md12 ms-lg12">
            <TextField
              label="eCTD Subsection (Optional)"
              value={formData.ectdSubsection}
              onChange={(_e, v) => setFormData({ ...formData, ectdSubsection: v ?? '' })}
            />
          </div>
        </div>
      )}

      {!editMode && (
        <div className="ms-Grid-row mt-10">
          <div className="ms-Grid-col ms-sm12 ms-md12 ms-lg12">
            <label style={{ fontSize: 14, fontWeight: 500, display: 'block', marginBottom: 4, color: localErrors.file ? '#d32f2f' : undefined }}>Upload File *</label>
            <div style={{ border: localErrors.file ? '2px solid #d32f2f' : '1px solid #e0e0e0', borderRadius: 4, padding: 8 }}>
              <DragandDropFilePicker setFilesToState={handleFileSelection} isMultiple={false} />
            </div>
            {localErrors.file && <div style={{ color: '#d32f2f', fontSize: 12, marginTop: 4 }}>{localErrors.file}</div>}
            {selectedFiles.length > 0 && (
              <div style={{ marginTop: 10, fontSize: 13 }}>
                <strong>{selectedFiles[0].name}</strong> ({(selectedFiles[0].size / 1024).toFixed(2)} KB)
              </div>
            )}
            <p style={{ fontSize: '12px', color: '#666', marginTop: '8px' }}>
              Accepted formats: DOC, DOCX, PDF, XLS, XLSX
            </p>
          </div>
        </div>
      )}


      <div style={{ marginTop: 24, display: 'flex', gap: 12, justifyContent: 'flex-end' }}>
        <DefaultButton
          onClick={closeAndReset}
          className="btn btn-danger"
          styles={{
            root: { color: '#fff' },
            rootHovered: { color: '#fff' },
            rootPressed: { color: '#fff' }
          }}
        >
          <FontAwesomeIcon icon={faTimes} style={{ marginRight: 8 }} />
          Cancel
        </DefaultButton>
        <PrimaryButton
          onClick={handleSave}
          disabled={isUploading}
          className="btn btn-primary"
        >
          <FontAwesomeIcon icon={faSave} style={{ marginRight: 8 }} />
          {isUploading ? 'Saving...' : editMode ? 'Update Template' : 'Save Template'}
        </PrimaryButton>
      </div>
    </div >
  );
};

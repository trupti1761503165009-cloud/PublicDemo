import * as React from 'react';
import { PrimaryButton } from '@fluentui/react';
import { UploadTemplatePage } from './UploadTemplatePage';
import { ComponentNameEnum } from '../../../../../models/ComponentNameEnum';
import { Breadcrumb } from '../../../../Common/Breadcrumb/Breadcrumb';

export const AddTemplate: React.FC<any> = (props) => {
    const handleCancel = () => {
        props.manageComponentView({
            currentComponentName: ComponentNameEnum.ManageTemplates
        });
    };

    const handleSuccess = () => {
        handleCancel();
    };

    return (
        <div className="add-template-wrapper">
            <div className="boxCard">
                <div className="formGroup">
                    <div className="ms-Grid">
                        {/* Header Row */}
                        <div className="ms-Grid-row">
                            <div className="ms-Grid-col ms-sm12 ms-md12 ms-lg12 dFlex justifyContentBetween alignItemsCenter">
                                <div>
                                    <h1 className="mainTitle">Upload Template</h1>
                                </div>
                                <div>
                                    <PrimaryButton
                                        className="btn btn-danger"
                                        text="Close"
                                        onClick={handleCancel}
                                    />
                                </div>
                            </div>
                        </div>

                        {/* Breadcrumb Row */}
                        <div className="ms-Grid-row">
                            <div className="ms-Grid-col ms-sm12">
                                <div className="customebreadcrumb">
                                    <Breadcrumb
                                        items={[
                                            { label: 'Home', onClick: () => { } },
                                            { label: 'Manage Templates', onClick: handleCancel },
                                            { label: 'Upload Template', isActive: true }
                                        ]}
                                    />
                                </div>
                            </div>
                        </div>

                        <div className="ms-Grid-row mt-20">
                            <div className="ms-Grid-col ms-sm12">
                                <UploadTemplatePage
                                    onCancel={handleCancel}
                                    onSuccess={handleSuccess}
                                />
                            </div>
                        </div>
                    </div>
                </div>
            </div>
        </div>
    );
};

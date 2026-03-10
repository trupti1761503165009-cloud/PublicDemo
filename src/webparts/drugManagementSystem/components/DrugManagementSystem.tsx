/* eslint-disable @typescript-eslint/no-var-requires */
/* eslint-disable @typescript-eslint/no-floating-promises */
import * as React from 'react';
import { Provider, useAtomValue, useSetAtom } from 'jotai';
import 'office-ui-fabric-react/dist/css/fabric.css';
import { PermissionService } from '../services/PermissionService';
import { IDrugManagementSystemProps } from './IDrugManagementSystemProps';
import { appGlobalStateAtom } from '../jotai/appGlobalStateAtom';
import { appDescriptionAtom, currentUserAtom, roleMappingAtom, sharePointGroupsAtom, siteAdminAtom } from '../jotai/adminAtoms';
import { ToastHost } from './Common/Toast/ToastHost';
import { ComponentContainer } from './ComponentContainer';
import { ComponentNameEnum } from '../models/ComponentNameEnum';
require('../assets/css/styles.css');
require('./Custom/styles/app.css');

type UserRole = 'Admin' | 'Author' | 'Reviewer' | 'Approver' | 'HR';

const AppStateInitializer: React.FC<IDrugManagementSystemProps> = (props) => {
  const setAppGlobalState = useSetAtom(appGlobalStateAtom);
  const setCurrentUser = useSetAtom(currentUserAtom);
  const setSharePointGroups = useSetAtom(sharePointGroupsAtom);
  const setRoleMapping = useSetAtom(roleMappingAtom);
  const setSiteAdmin = useSetAtom(siteAdminAtom);
  const setDescription = useSetAtom(appDescriptionAtom);

  React.useEffect(() => {
    setAppGlobalState({
      provider: props.provider,
      context: props.context,
      currentUser: props.currentUser,
      currentUserRoleDetail: {} as any,
      description: props.description
    });
    setCurrentUser(props.currentUser);
    setDescription(props.description);
    setSiteAdmin(!!props.currentUser?.isAdmin);

    const checkPermissions = async () => {
      try {
        const details = await PermissionService.checkUserPermissions(props.provider, props.currentUser);
        const roleLabel: UserRole = details.isAdmin
          ? 'Admin'
          : details.isHR
            ? 'HR'
            : details.isApprover
              ? 'Approver'
              : details.isReviewer
                ? 'Reviewer'
                : 'Author';

        setAppGlobalState({
          provider: props.provider,
          context: props.context,
          currentUser: props.currentUser,
          currentUserRoleDetail: details,
          description: props.description
        });
        setSharePointGroups(details.sharePointGroups);
        setRoleMapping({ ...details, roleLabel });
      } catch (error) {
        console.error('Error checking permissions:', error);
        setRoleMapping({
          isAdmin: false,
          isHR: false,
          isAuthor: true,
          isApprover: true,
          isReviewer: true,
          title: props.currentUser.displayName,
          email: props.currentUser.email,
          Id: props.currentUser.userId,
          sharePointGroups: [],
          permissions: ['CreateDocuments', 'ViewDocumentCreatedTab', 'ViewApproverTab', 'ApproveDocuments'],
          roleLabel: 'Author'
        });
      }
    };

    void checkPermissions();
  }, [
    props.provider,
    props.context,
    props.currentUser,
    props.description,
    setAppGlobalState,
    setCurrentUser,
    setDescription,
    setRoleMapping,
    setSharePointGroups,
    setSiteAdmin
  ]);

  return <DmsShell />;
};

const DmsShell: React.FC = () => {
  const roleMapping = useAtomValue(roleMappingAtom);
  const siteAdmin = useAtomValue(siteAdminAtom);
  const currentUser = useAtomValue(currentUserAtom);

  const [componentName, setComponentName] = React.useState<string>(ComponentNameEnum.AdminDashboard);
  const [componentProps, setComponentProps] = React.useState<any>({});

  React.useEffect(() => {
    if (!roleMapping) return;

    const defaultComponent = siteAdmin || roleMapping.isAdmin
      ? ComponentNameEnum.AdminDashboard
      : roleMapping.isHR
        ? ComponentNameEnum.UserPermissions
        : roleMapping.isApprover
          ? ComponentNameEnum.ApproverDashboard
          : roleMapping.isReviewer
            ? ComponentNameEnum.ReviewerDashboard
            : ComponentNameEnum.AuthorDashboard;

    setComponentName(defaultComponent);
    setComponentProps({});
  }, [roleMapping, siteAdmin]);

  const manageComponentView = React.useCallback((next: any) => {
    const nextName = next?.currentComponentName || next?.componentName || ComponentNameEnum.AdminDashboard;
    setComponentName(nextName);
    setComponentProps(next || {});
  }, []);

  const handleNavClick = React.useCallback((currentNav: string, id: string) => {
    setComponentProps((prev: any) => ({ ...prev, currentNav, currentNavId: id }));
  }, []);

  if (!roleMapping || !currentUser) {
    return <div>Loading...</div>;
  }

  return (
    <div className="app top-nav-layout">
      <ToastHost />
      <ComponentContainer
        componentName={componentName}
        componentProps={componentProps}
        manageComponentView={manageComponentView}
        onClickNav={handleNavClick}
      />
    </div>
  );
};

export const DrugManagementSystem: React.FC<IDrugManagementSystemProps> = (props) => (
  <Provider>
    <AppStateInitializer {...props} />
  </Provider>
);

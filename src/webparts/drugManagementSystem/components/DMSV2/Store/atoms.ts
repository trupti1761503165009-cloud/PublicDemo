import { atom } from 'jotai';

export const currentUserAtom = atom<string>('');
export const userRoleAtom = atom<'Admin' | 'HR' | 'Member' | 'Approver'>('Member');
export const permissionAtom = atom<string[]>([]);
export const selectedDrugAtom = atom<number | null>(null);
export const selectedTemplateAtom = atom<number | null>(null);

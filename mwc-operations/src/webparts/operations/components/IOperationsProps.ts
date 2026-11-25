import type { OperationsConfig, OperationsData } from '../data/models';
export interface IOperationsProps {
  config: OperationsConfig;
  service: OperationsData;
  mode: 'home' | 'workspace';
  editingEnabled: boolean;
  userDisplayName: string;
}

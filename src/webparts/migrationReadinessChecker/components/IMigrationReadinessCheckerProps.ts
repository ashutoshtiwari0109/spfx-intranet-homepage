import { WebPartContext } from '@microsoft/sp-webpart-base';

export interface IMigrationReadinessCheckerProps {
  context: WebPartContext;
  policyLimitGb: number;
}

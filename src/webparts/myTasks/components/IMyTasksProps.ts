import { WebPartContext } from '@microsoft/sp-webpart-base';

export interface IMyTasksProps {
  context: WebPartContext;
  listName: string;
}
import { WebPartContext } from "@microsoft/sp-webpart-base";

export interface IEventsManagerProps {
  description: string;
  isDarkTheme: boolean;
  environmentMessage: string;
  hasTeamsContext: boolean;
  userDisplayName: string;
  context: WebPartContext;
}

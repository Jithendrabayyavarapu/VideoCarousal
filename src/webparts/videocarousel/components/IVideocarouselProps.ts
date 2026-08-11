/* eslint-disable @typescript-eslint/no-explicit-any */

import { WebPartContext } from "@microsoft/sp-webpart-base";

export interface IVideocarouselProps {
  description: string;
  isDarkTheme: boolean;
  environmentMessage: string;
  hasTeamsContext: boolean;
  userDisplayName: string;
  autoScroll: boolean;
  scrollInterval: number;
  selectedLibraryTitle: string;
  libraryName?: any;
  sp:any;
  context:WebPartContext;
}

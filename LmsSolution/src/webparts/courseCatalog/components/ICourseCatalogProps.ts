import { WebPartContext } from "@microsoft/sp-webpart-base";
import { DisplayMode } from "@microsoft/sp-core-library";

export interface ICourseCatalogProps {
  title: string;
  showFilters: boolean;
  context: WebPartContext;
  displayMode: DisplayMode;
  updateTitle: (value: string) => void;
}
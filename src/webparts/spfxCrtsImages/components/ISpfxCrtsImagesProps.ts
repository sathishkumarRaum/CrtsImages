import { WebPartContext } from "@microsoft/sp-webpart-base";
export interface ISpfxCrtsImagesProps {
  context: WebPartContext;
}
export interface ISpfxCrudState {
  items: any[];
  currentIndex: number;
}

import * as React from "react";
import * as ReactDom from "react-dom";
import { BaseClientSideWebPart } from "@microsoft/sp-webpart-base";
import SpfxCrtsImages from "./components/SpfxCrtsImages";
import { ISpfxCrtsImagesProps } from "./components/ISpfxCrtsImagesProps";

export default class SpfxCrtsImagesWebPart extends BaseClientSideWebPart<ISpfxCrtsImagesProps> {
  public render(): void {
    const element: React.ReactElement<ISpfxCrtsImagesProps> =
      React.createElement(SpfxCrtsImages, {
        context: this.context,
      });

    ReactDom.render(element, this.domElement);
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }
}

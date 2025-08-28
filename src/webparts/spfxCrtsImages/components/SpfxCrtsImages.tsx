import * as React from "react";
import "./SpfxCrtsImages.scss";
import type {
  ISpfxCrtsImagesProps,
  ISpfxCrudState,
} from "./ISpfxCrtsImagesProps";
import { SPHttpClient, SPHttpClientResponse } from "@microsoft/sp-http";

export default class SpfxCrtsImages extends React.Component<
  ISpfxCrtsImagesProps,
  ISpfxCrudState
> {
  private listname = "CrtsImages";

  public componentDidMount(): void {
    this.getlistitems();
  }

  constructor(props: ISpfxCrtsImagesProps) {
    super(props);
    this.state = {
      items: [],
      currentIndex: 0,
    };
  }

  public async getlistitems(): Promise<void> {
    const siteurl = `${this.props.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('${this.listname}')/items`;
    const response: SPHttpClientResponse =
      await this.props.context.spHttpClient.get(
        siteurl,
        SPHttpClient.configurations.v1
      );
    const data = await response.json();
    this.setState({ items: data.value });
    console.log(data.value);
  }

  private prevSlide = () => {
    this.setState((prev) => ({
      currentIndex:
        prev.currentIndex === 0 ? prev.items.length - 1 : prev.currentIndex - 1,
    }));
  };

  private nextSlide = () => {
    this.setState((prev) => ({
      currentIndex:
        prev.currentIndex === prev.items.length - 1 ? 0 : prev.currentIndex + 1,
    }));
  };

  public render(): React.ReactElement<ISpfxCrtsImagesProps> {
    const { items, currentIndex } = this.state;

    if (items.length === 0) {
      return <div>Loading...</div>;
    }

    const currentItem = items[currentIndex];

    return (
      <div className="carousel-container">
        <div id={currentItem.Id}>
          <img
            src={`https://intertecsystemsllc.sharepoint.com/sites/Intertecsat/CrtsImages/${currentItem.FileName}`}
            alt="Home Image"
          />

          <div className="carousel-caption">{currentItem.Caption}</div>

          <div className="carousel-nav">
            <button onClick={this.prevSlide}>&lt;</button>
            <button onClick={this.nextSlide}>&gt;</button>
          </div>
        </div>
      </div>
    );
  }
}

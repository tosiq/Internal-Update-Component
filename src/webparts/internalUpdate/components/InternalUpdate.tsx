import * as React from 'react';
import { WebPartContext } from "@microsoft/sp-webpart-base";
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import "./style.css";

export interface IInternalUpdateProps {
  description: string;
  context: WebPartContext;
  siteurl: string;
}

export interface IInternalUpdateState {
  items: any[];
  headerTitle: string; // Dynamic title
}

export default class InternalUpdate
  extends React.Component<IInternalUpdateProps, IInternalUpdateState> {

  constructor(props: IInternalUpdateProps) {
    super(props);
    this.state = { 
      items: [],
      headerTitle: "Internal Update" // default fallback
    };
  }

  public componentDidMount(): void {
    this.getInternalUpdates();
    this.loadTitleFromConfig();
  }

  private getInternalUpdates(): void {
    const url =
      `${this.props.siteurl}/_api/web/lists/getbytitle('Internal Updates')/items` +
      `?$select=Id,Summary,Details,Order0,IsActive,Link,Category/Title` +
      `&$expand=Category` +
      `&$filter=IsActive eq 1` +
      `&$orderby=Order0 asc` +
      `&$top=3`;

    this.props.context.spHttpClient
      .get(url, SPHttpClient.configurations.v1)
      .then((response: SPHttpClientResponse) => response.json())
      .then((data) => {
        this.setState({ items: data.value });
      })
      .catch(err => console.error(err));
  }

  // ---------------- LOAD TITLE FROM CONFIG ----------------
  private loadTitleFromConfig(): void {
    const url = `${this.props.siteurl}/_api/web/lists/getbytitle('Configuration')/items` +
                `?$filter=Title eq 'InternalUpdate'&$top=1`;

    this.props.context.spHttpClient
      .get(url, SPHttpClient.configurations.v1)
      .then((response: SPHttpClientResponse) => response.json())
      .then((data) => {
        if (data.value.length > 0 && data.value[0].Value) {
          this.setState({ headerTitle: data.value[0].Value });
        }
      })
      .catch(err => console.error("Config Error:", err));
  }

  public render(): React.ReactElement<IInternalUpdateProps> {
    return (
      <div className="container-fluid">

        {/* ✅ Dynamic title */}
        <h4>{this.state.headerTitle}</h4>

        <div className="row g-2">
          {this.state.items.map(item => (
            <div className="col-lg-4" key={item.Id}>

              {/* SAME box-white wrapper */}
              <div className="box-white px-0 pb-0 pt-1 mb-3 h-100">

                {/* SAME list-group structure */}
                <ul className="list-group list-group-flush rounded-3">
                  <li className="list-group-item">
                    <div className="fw-medium mb-1">
                      {item.Category?.Title}
                    </div>

                    <div className="fw-medium mb-1">
                      {item.Summary}
                    </div>

                    <div className="small text-muted">
                      {item.Details}
                    </div>
                  </li>
                </ul>

              </div>
            </div>
          ))}
        </div>
      </div>
    );
  }
}

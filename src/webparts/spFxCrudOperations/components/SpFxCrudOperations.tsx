import * as React from 'react';
// import styles from './SpFxCrudOperations.module.scss';
import type { ISpFxCrudOperationsProps } from './ISpFxCrudOperationsProps';
import CrudOperationsCom from './CrudOperationsCom';
// import { escape } from '@microsoft/sp-lodash-subset';

export default class SpFxCrudOperations extends React.Component<ISpFxCrudOperationsProps, {}> {
  public render(): React.ReactElement<ISpFxCrudOperationsProps> {
    return (
      <>
        <h3>{this.props.context.pageContext.user.email}</h3>
        <CrudOperationsCom props={this.props} />
      </>
    );
  }
}

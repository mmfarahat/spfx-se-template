import * as React from 'react';
import * as ReactDOM from 'react-dom';

import { Log } from '@microsoft/sp-core-library';
import { override } from '@microsoft/decorators';
import {
    BaseFieldCustomizer,
    IFieldCustomizerCellEventParameters
} from '@microsoft/sp-listview-extensibility';

import * as strings from 'StatusRendererFieldCustomizerStrings';
import StatusRenderer, { IStatusRendererProps } from './components/StatusRenderer';

const LOG_SOURCE: string = 'StatusRendererFieldCustomizer';

export interface IStatusRendererFieldCustomizerProperties {
    sampleText?: string;
}

export default class StatusRendererFieldCustomizer
    extends BaseFieldCustomizer<IStatusRendererFieldCustomizerProperties> {

    @override
    public onInit(): Promise<void> {
        Log.info(LOG_SOURCE, 'Initialized ' + strings.Title);
        return Promise.resolve();
    }

    @override
    public onRenderCell(event: IFieldCustomizerCellEventParameters): void {
        // Use React to render the cell
        const text: string = `${event.fieldValue}`;

        const statusRenderer: React.ReactElement<{}> =
            React.createElement(StatusRenderer, { text: text } as IStatusRendererProps);

        ReactDOM.render(statusRenderer, event.domElement);
    }

    @override
    public onDisposeCell(event: IFieldCustomizerCellEventParameters): void {
        // Determine which element to unmount
        ReactDOM.unmountComponentAtNode(event.domElement);
        super.onDisposeCell(event);
    }
}

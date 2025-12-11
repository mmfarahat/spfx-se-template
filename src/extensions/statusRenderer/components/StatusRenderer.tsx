import * as React from 'react';
import { Log } from '@microsoft/sp-core-library';

export interface IStatusRendererProps {
    text: string;
}

const LOG_SOURCE: string = 'StatusRenderer';

export default class StatusRenderer extends React.Component<IStatusRendererProps, {}> {
    @override
    public componentDidMount(): void {
        Log.info(LOG_SOURCE, 'React Element Attached.');
    }

    public render(): React.ReactElement<{}> {
        const { text } = this.props;

        let color = '#333';
        let backgroundColor = '#e1e1e1';

        // Simple logic to demonstrate customization
        if (text.toLowerCase() === 'approved') {
            color = '#107c10';
            backgroundColor = '#dff6dd';
        } else if (text.toLowerCase() === 'rejected') {
            color = '#a80000';
            backgroundColor = '#fde7e9';
        } else if (text.toLowerCase() === 'pending') {
            color = '#5c2d91';
            backgroundColor = '#e6dbf5';
        }

        const style: React.CSSProperties = {
            color: color,
            backgroundColor: backgroundColor,
            padding: '4px 8px',
            borderRadius: '4px',
            fontWeight: 600
        };

        return (
            <div style={style}>
                {text}
            </div>
        );
    }
}

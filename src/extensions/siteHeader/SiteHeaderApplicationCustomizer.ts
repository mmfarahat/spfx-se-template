import { override } from '@microsoft/decorators';
import { Log } from '@microsoft/sp-core-library';
import {
    BaseApplicationCustomizer,
    PlaceholderContent,
    PlaceholderName
} from '@microsoft/sp-application-base';
import { Dialog } from '@microsoft/sp-dialog';

import * as strings from 'SiteHeaderApplicationCustomizerStrings';
import styles from './SiteHeaderApplicationCustomizer.module.scss'; // Assuming we create this later, or inline styles for now.

const LOG_SOURCE: string = 'SiteHeaderApplicationCustomizer';

/**
 * If your command set uses the ClientSideComponentProperties JSON input,
 * it will be deserialized into the BaseExtension.properties object.
 * You can define an interface to describe it.
 */
export interface ISiteHeaderApplicationCustomizerProperties {
    // This is an example; state the properties you wish to use here
    testMessage: string;
}

/** A Custom Action which can be run during execution of a Client Side Application */
export default class SiteHeaderApplicationCustomizer
    extends BaseApplicationCustomizer<ISiteHeaderApplicationCustomizerProperties> {

    private _topPlaceholder: PlaceholderContent | undefined;

    @override
    public onInit(): Promise<void> {
        Log.info(LOG_SOURCE, `Initialized ${strings.Title}`);

        this.context.placeholderProvider.changedEvent.add(this, this._renderPlaceHolders);
        this._renderPlaceHolders();

        return Promise.resolve();
    }

    private _renderPlaceHolders(): void {
        console.log("Rendering placeholders");

        // Handling the top placeholder
        if (!this._topPlaceholder) {
            this._topPlaceholder = this.context.placeholderProvider.tryCreateContent(
                PlaceholderName.Top,
                { onDispose: this._onDispose }
            );

            // The extension should not assume that the expected placeholder is available.
            if (!this._topPlaceholder) {
                console.error("The expected placeholder (Top) was not found.");
                return;
            }

            if (this.properties) {
                let message: string = this.properties.testMessage;
                if (!message) {
                    message = '(No properties were provided.)';
                }

                if (this._topPlaceholder.domElement) {
                    this._topPlaceholder.domElement.innerHTML = `
            <div style="background-color: #0078d4; color: white; padding: 10px; text-align: center; font-family: 'Segoe UI', sans-serif;">
              <strong>Global Header</strong>: ${message}
            </div>`;
                }
            }
        }
    }

    private _onDispose(): void {
        console.log('[SiteHeaderApplicationCustomizer._onDispose] Disposed custom top placeholders.');
    }
}

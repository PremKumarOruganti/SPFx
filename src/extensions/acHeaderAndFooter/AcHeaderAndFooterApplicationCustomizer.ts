//import { Log } from '@microsoft/sp-core-library';
import {
  BaseApplicationCustomizer
} from '@microsoft/sp-application-base';
//import { Dialog } from '@microsoft/sp-dialog';

//import * as strings from 'AcHeaderAndFooterApplicationCustomizerStrings';
import { override } from '@microsoft/decorators';

//const LOG_SOURCE: string = 'AcHeaderAndFooterApplicationCustomizer';

/**
 * If your command set uses the ClientSideComponentProperties JSON input,
 * it will be deserialized into the BaseExtension.properties object.
 * You can define an interface to describe it.
 */
export interface IAcHeaderAndFooterApplicationCustomizerProperties {
  // This is an example; replace with your own property
  testMessage: string;
  HeaderColor?: string;
}

/** A Custom Action which can be run during execution of a Client Side Application */
export default class AcHeaderAndFooterApplicationCustomizer
  extends BaseApplicationCustomizer<IAcHeaderAndFooterApplicationCustomizerProperties> {

  @override
  public onInit(): Promise<void> {
    console.log('Header Customizer Loaded');
    alert("🎉 SPFx Extension Loaded Successfully!");

    this.changeHeaderColor(this.properties.HeaderColor || 'green') // !! from serve.json file
    // Log.info(LOG_SOURCE, `Initialized ${strings.Title}`);

    // let message: string = this.properties.testMessage;
    // if (!message) {
    //   message = '(No properties were provided.)';

    // }

    // Dialog.alert(`Hello from ${strings.Title}:\n\n${message}`).catch(() => {
    //   /* handle error */
    // });

    return Promise.resolve();
  }

  private changeHeaderColor(color: string): void {
    setTimeout(() => {
      const header = document.querySelector(".o365sx-navbar") as HTMLElement


      if (header) {
        header.style.backgroundColor = color;
      }
    }, 2000);
  }
}

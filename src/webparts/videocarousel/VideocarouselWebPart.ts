/* eslint-disable @typescript-eslint/no-floating-promises */
/* eslint-disable @typescript-eslint/no-explicit-any */
import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IReadonlyTheme } from '@microsoft/sp-component-base';
import * as strings from 'VideocarouselWebPartStrings';
import Videocarousel from './components/Videocarousel';
import { IVideocarouselProps } from './components/IVideocarouselProps';
import {
  PropertyPaneToggle,
  PropertyPaneSlider,
  IPropertyPaneDropdownOption
} from '@microsoft/sp-property-pane';
import {
  PropertyFieldListPicker, PropertyFieldListPickerOrderBy
} from '@pnp/spfx-property-controls/lib/PropertyFieldListPicker';


export interface IVideocarouselWebPartProps {
  [x: string]: unknown;
  description: string;
  autoScroll: boolean;
  scrollInterval: number;
  libraryName:string;
  selectedLibraryTitle: string;
}

export default class VideocarouselWebPart extends BaseClientSideWebPart<IVideocarouselWebPartProps> {

  private _isDarkTheme: boolean = false;
  private _environmentMessage: string = '';
  private _libraryOptions: IPropertyPaneDropdownOption[] = [];

  public render(): void {
    const element: React.ReactElement<IVideocarouselProps> = React.createElement(
      Videocarousel,
      {
        description: this.properties.description,
        isDarkTheme: this._isDarkTheme,
        environmentMessage: this._environmentMessage,
        hasTeamsContext: !!this.context.sdks.microsoftTeams,
        userDisplayName: this.context.pageContext.user.displayName,
        autoScroll: this.properties.autoScroll || false,
        scrollInterval: this.properties.scrollInterval || 5,
        libraryName: this.properties.libraryName || '',
        selectedLibraryTitle: this.properties.selectedLibraryTitle || '',
        sp:this.properties.sp,
        context: this.context 
      }
    );

    ReactDom.render(element, this.domElement);
  }

  protected async onInit(): Promise<void> {
    await this._getEnvironmentMessage().then(message => {
      
      this._environmentMessage = message;
    });
    
  }


  private async _getEnvironmentMessage(): Promise<string> {
    if (!!this.context.sdks.microsoftTeams) {
      const context = await this.context.sdks.microsoftTeams.teamsJs.app.getContext();
      let environmentMessage: string = '';
      switch (context.app.host.name) {
        case 'Office':
          environmentMessage = this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentOffice : strings.AppOfficeEnvironment;
          break;
        case 'Outlook':
          environmentMessage = this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentOutlook : strings.AppOutlookEnvironment;
          break;
        case 'Teams':
        case 'TeamsModern':
          environmentMessage = this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentTeams : strings.AppTeamsTabEnvironment;
          break;
        default:
          environmentMessage = strings.UnknownEnvironment;
      }
      return environmentMessage;
    }

    return Promise.resolve(this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentSharePoint : strings.AppSharePointEnvironment);
  }

  protected onThemeChanged(currentTheme: IReadonlyTheme | undefined): void {
    if (!currentTheme) {
      return;
    }

    this._isDarkTheme = !!currentTheme.isInverted;
    const {
      semanticColors
    } = currentTheme;

    if (semanticColors) {
      this.domElement.style.setProperty('--bodyText', semanticColors.bodyText || null);
      this.domElement.style.setProperty('--link', semanticColors.link || null);
      this.domElement.style.setProperty('--linkHovered', semanticColors.linkHovered || null);
    }
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }


  protected onPropertyPaneFieldChanged(propertyPath: string, oldValue: any, newValue: any): void {
    console.log("Property Changed:", propertyPath, oldValue, newValue);
  
    if (propertyPath === 'selectedLibrary' && newValue) {
      const selectedLib = this._libraryOptions.find(opt => opt.key === newValue);
      if (selectedLib) {
        console.log("Selected Library:", selectedLib); 
        this.properties.selectedLibraryTitle = selectedLib.text;
      }
    }
  
    super.onPropertyPaneFieldChanged(propertyPath, oldValue, newValue);
  }
  

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: {
            description: strings.PropertyPaneDescription
          },
          groups: [
            {
              groupName: strings.BasicGroupName,
              groupFields: [
                PropertyPaneTextField('description', {
                  label: strings.DescriptionFieldLabel
                }),
                PropertyPaneToggle('autoScroll', {
                  label: 'Auto Scroll',
                  onText: 'On',
                  offText: 'Off'
                }),
                PropertyPaneSlider('scrollInterval', {
                  label: 'Time Interval for Scroll (in seconds)',
                  min: 1,
                  max: 60,
                  step: 1,
                  showValue: true,
                  value: this.properties.scrollInterval,
                  disabled: !this.properties.autoScroll
                }),
                PropertyFieldListPicker('libraryName', {
                  label: 'Select a Library',
                  selectedList: this.properties.libraryName,
                  includeHidden: false,
                  includeListTitleAndUrl: true,
                  orderBy: PropertyFieldListPickerOrderBy.Title,
                  disabled: false,
                  onPropertyChange: this.onPropertyPaneFieldChanged.bind(this),
                  properties: this.properties,
                  context: this.context,
                  baseTemplate: 101,
                  deferredValidationTime: 0,
                  key: 'libraryPickerPickerFieldId'
                }),
              ]
            }
          ]
        }
      ]
    };
  }
}
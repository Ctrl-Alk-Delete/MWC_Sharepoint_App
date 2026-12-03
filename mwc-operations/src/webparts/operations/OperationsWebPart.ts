import { canEditOnDevice } from './data/device';
import * as React from 'react';
import { createRoot, type Root } from 'react-dom/client';
import { Version } from '@microsoft/sp-core-library';
import { SPHttpClient } from '@microsoft/sp-http';
import { type IPropertyPaneConfiguration, PropertyPaneDropdown, PropertyPaneTextField, PropertyPaneToggle } from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import type { IReadonlyTheme } from '@microsoft/sp-component-base';
import Operations from './components/Operations';
import { OperationsService } from './data/OperationsService';
import type { OperationsConfig, Transport } from './data/models';
import { defaultConfig } from './data/defaultConfig';
import { isNarrowLayout, validateConfig } from './data/rules';

export interface IOperationsWebPartProps { mode: 'home' | 'workspace'; configuration: string; enableEditing: boolean; enablePdfAppPilot: boolean; }
export default class OperationsWebPart extends BaseClientSideWebPart<IOperationsWebPartProps> {
  private root: Root | undefined;
  private service: OperationsService | undefined;
  private configKey: string = '';
  public render(): void {
    if (!this.root) this.root = createRoot(this.domElement);
    try {
      const raw = this.properties.configuration || JSON.stringify(defaultConfig);
      const config = JSON.parse(raw) as OperationsConfig;
      validateConfig(config);
      if (new URL(config.siteUrl).origin !== window.location.origin) throw new Error('Configure a data site on this SharePoint tenant.');
      const key = `${raw}:${this.properties.enableEditing}:${!!this.properties.enablePdfAppPilot}`;
      if (!this.service || this.configKey !== key) {
        this.configKey = key;
        const transport: Transport = { request: (url, method, headers, body) => method === 'GET'
          ? this.context.spHttpClient.get(url, SPHttpClient.configurations.v1, { headers })
          : this.context.spHttpClient.post(url, SPHttpClient.configurations.v1, { headers, body }) };
        this.service = new OperationsService(config, transport, () => !canEditOnDevice(!!this.properties.enableEditing), {
          enabled: !!this.properties.enablePdfAppPilot,
          eligible: () => /^Win/i.test(navigator.platform) && !isNarrowLayout(),
          email: this.context.pageContext.user.email,
          userId: this.context.pageContext.aadInfo?.userId.toString()
        });
      }
      this.root.render(React.createElement(Operations, {
        key: this.configKey, config, service: this.service, mode: this.properties.mode === 'workspace' ? 'workspace' : 'home',
        editingEnabled: !!this.properties.enableEditing,
        userDisplayName: this.context.pageContext.user.displayName
      }));
    } catch (error) {
      this.root.render(React.createElement('div', { role: 'alert' }, `Operations configuration needs attention: ${error instanceof Error ? error.message : 'Invalid configuration'}`));
    }
  }
  protected onThemeChanged(theme: IReadonlyTheme | undefined): void {
    if (!theme?.semanticColors) return;
    const colors = theme.semanticColors;
    const values: Record<string, string | undefined> = {
      '--bodyText': colors.bodyText, '--bodyBackground': colors.bodyBackground,
      '--panel': colors.bodyBackground, '--muted': colors.bodySubtext, '--border': colors.variantBorder,
      '--link': colors.link, '--linkHovered': colors.linkHovered, '--tableHeader': colors.bodyStandoutBackground,
      '--errorText': colors.errorText
    };
    Object.keys(values).forEach(key => { if (values[key]) this.domElement.style.setProperty(key, values[key]!); });
  }
  protected onDispose(): void { this.root?.unmount(); this.root = undefined; }
  protected get dataVersion(): Version { return Version.parse('1.0'); }
  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return { pages: [{ header: { description: 'Configure separate Home and Job Workspace pages. Editing starts disabled; enable only after checking environment settings.' }, groups: [{ groupName: 'Operations', groupFields: [
      PropertyPaneDropdown('mode', { label: 'Page mode', options: [{ key: 'home', text: 'Operations Home' }, { key: 'workspace', text: 'Job Workspace' }] }),
      PropertyPaneToggle('enableEditing', { label: 'Enable desktop editing', checked: !!this.properties.enableEditing }),
      PropertyPaneToggle('enablePdfAppPilot', { label: 'Enable PDF app-launch pilot', checked: !!this.properties.enablePdfAppPilot }),
      PropertyPaneTextField('configuration', { label: 'Environment configuration (JSON)', multiline: true, rows: 18, value: this.properties.configuration || JSON.stringify(defaultConfig, null, 2) })
    ] }] }] };
  }
}

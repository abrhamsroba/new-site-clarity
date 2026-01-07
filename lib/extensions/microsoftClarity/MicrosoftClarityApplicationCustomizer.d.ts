import { BaseApplicationCustomizer } from '@microsoft/sp-application-base';
export interface IUsageLoggerFredApplicationCustomizerProperties {
    LoggingSiteUrl?: string;
    ListTitle: string;
    ThrottleMs?: number;
}
export default class UsageLoggerFredApplicationCustomizer extends BaseApplicationCustomizer<IUsageLoggerFredApplicationCustomizerProperties> {
    onInit(): Promise<void>;
    private _getClientInfo;
    private _ensureSessionId;
    private _isHomePage;
    private _addItem;
}
//# sourceMappingURL=MicrosoftClarityApplicationCustomizer.d.ts.map
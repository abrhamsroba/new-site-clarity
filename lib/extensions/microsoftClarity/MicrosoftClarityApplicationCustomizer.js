var __extends = (this && this.__extends) || (function () {
    var extendStatics = function (d, b) {
        extendStatics = Object.setPrototypeOf ||
            ({ __proto__: [] } instanceof Array && function (d, b) { d.__proto__ = b; }) ||
            function (d, b) { for (var p in b) if (Object.prototype.hasOwnProperty.call(b, p)) d[p] = b[p]; };
        return extendStatics(d, b);
    };
    return function (d, b) {
        if (typeof b !== "function" && b !== null)
            throw new TypeError("Class extends value " + String(b) + " is not a constructor or null");
        extendStatics(d, b);
        function __() { this.constructor = d; }
        d.prototype = b === null ? Object.create(b) : (__.prototype = b.prototype, new __());
    };
})();
var __awaiter = (this && this.__awaiter) || function (thisArg, _arguments, P, generator) {
    function adopt(value) { return value instanceof P ? value : new P(function (resolve) { resolve(value); }); }
    return new (P || (P = Promise))(function (resolve, reject) {
        function fulfilled(value) { try { step(generator.next(value)); } catch (e) { reject(e); } }
        function rejected(value) { try { step(generator["throw"](value)); } catch (e) { reject(e); } }
        function step(result) { result.done ? resolve(result.value) : adopt(result.value).then(fulfilled, rejected); }
        step((generator = generator.apply(thisArg, _arguments || [])).next());
    });
};
var __generator = (this && this.__generator) || function (thisArg, body) {
    var _ = { label: 0, sent: function() { if (t[0] & 1) throw t[1]; return t[1]; }, trys: [], ops: [] }, f, y, t, g;
    return g = { next: verb(0), "throw": verb(1), "return": verb(2) }, typeof Symbol === "function" && (g[Symbol.iterator] = function() { return this; }), g;
    function verb(n) { return function (v) { return step([n, v]); }; }
    function step(op) {
        if (f) throw new TypeError("Generator is already executing.");
        while (_) try {
            if (f = 1, y && (t = op[0] & 2 ? y["return"] : op[0] ? y["throw"] || ((t = y["return"]) && t.call(y), 0) : y.next) && !(t = t.call(y, op[1])).done) return t;
            if (y = 0, t) op = [op[0] & 2, t.value];
            switch (op[0]) {
                case 0: case 1: t = op; break;
                case 4: _.label++; return { value: op[1], done: false };
                case 5: _.label++; y = op[1]; op = [0]; continue;
                case 7: op = _.ops.pop(); _.trys.pop(); continue;
                default:
                    if (!(t = _.trys, t = t.length > 0 && t[t.length - 1]) && (op[0] === 6 || op[0] === 2)) { _ = 0; continue; }
                    if (op[0] === 3 && (!t || (op[1] > t[0] && op[1] < t[3]))) { _.label = op[1]; break; }
                    if (op[0] === 6 && _.label < t[1]) { _.label = t[1]; t = op; break; }
                    if (t && _.label < t[2]) { _.label = t[2]; _.ops.push(op); break; }
                    if (t[2]) _.ops.pop();
                    _.trys.pop(); continue;
            }
            op = body.call(thisArg, _);
        } catch (e) { op = [6, e]; y = 0; } finally { f = t = 0; }
        if (op[0] & 5) throw op[1]; return { value: op[0] ? op[1] : void 0, done: true };
    }
};
import { Log } from '@microsoft/sp-core-library';
import { BaseApplicationCustomizer } from '@microsoft/sp-application-base';
import { SPHttpClient } from '@microsoft/sp-http';
var LOG_SOURCE = 'UsageLoggerFredApplicationCustomizer';
var UsageLoggerFredApplicationCustomizer = /** @class */ (function (_super) {
    __extends(UsageLoggerFredApplicationCustomizer, _super);
    function UsageLoggerFredApplicationCustomizer() {
        return _super !== null && _super.apply(this, arguments) || this;
    }
    UsageLoggerFredApplicationCustomizer.prototype.onInit = function () {
        var _a, _b, _c, _d;
        return __awaiter(this, void 0, void 0, function () {
            var clarityScript, pageKey, delay_1, pageUrl, pageTitle, referrer, siteUrl, webUrl, userDisp, clientInfo, sessionId, isHome, targetSite, listTitle, e_1;
            return __generator(this, function (_e) {
                switch (_e.label) {
                    case 0:
                        _e.trys.push([0, 4, , 5]);
                        clarityScript = document.createElement("script");
                        clarityScript.type = "text/javascript";
                        clarityScript.text = "\n    (function(c,l,a,r,i,t,y){\n        c[a]=c[a]||function(){(c[a].q=c[a].q||[]).push(arguments)};\n        t=l.createElement(r);t.async=1;t.src=\"https://www.clarity.ms/tag/\"+i;\n        y=l.getElementsByTagName(r)[0];y.parentNode.insertBefore(t,y);\n    })(window, document, \"clarity\", \"script\", \"ut6fmbc8eg\");\n    ";
                        document.head.appendChild(clarityScript);
                        pageKey = "usageLogged:".concat(location.href);
                        if (sessionStorage.getItem(pageKey))
                            return [2 /*return*/];
                        delay_1 = (_b = (_a = this.properties) === null || _a === void 0 ? void 0 : _a.ThrottleMs) !== null && _b !== void 0 ? _b : 0;
                        if (!(delay_1 > 0)) return [3 /*break*/, 2];
                        return [4 /*yield*/, new Promise(function (r) { return setTimeout(r, delay_1); })];
                    case 1:
                        _e.sent();
                        _e.label = 2;
                    case 2:
                        pageUrl = location.href.split('?')[0];
                        pageTitle = (document.title || '').substring(0, 255);
                        referrer = (document.referrer || '').substring(0, 255);
                        siteUrl = this.context.pageContext.site.absoluteUrl;
                        webUrl = this.context.pageContext.web.absoluteUrl;
                        userDisp = (this.context.pageContext.user.displayName || '').substring(0, 255);
                        clientInfo = this._getClientInfo().substring(0, 255);
                        sessionId = this._ensureSessionId();
                        isHome = this._isHomePage();
                        targetSite = ((_c = this.properties) === null || _c === void 0 ? void 0 : _c.LoggingSiteUrl) || webUrl;
                        listTitle = ((_d = this.properties) === null || _d === void 0 ? void 0 : _d.ListTitle) || 'Site Usage Data';
                        return [4 /*yield*/, this._addItem(targetSite, listTitle, {
                                PageUrl: pageUrl,
                                PageTitle: pageTitle,
                                Referrer: referrer,
                                SiteUrl: siteUrl,
                                WebUrl: webUrl,
                                UserDisplayName: userDisp,
                                SessionId: sessionId,
                                IsHomePage: isHome,
                                ClientInfo: clientInfo,
                                TimeStamp: new Date().toISOString()
                            })];
                    case 3:
                        _e.sent();
                        sessionStorage.setItem(pageKey, '1');
                        Log.info(LOG_SOURCE, 'Usage item created.');
                        return [3 /*break*/, 5];
                    case 4:
                        e_1 = _e.sent();
                        Log.warn(LOG_SOURCE, e_1);
                        return [3 /*break*/, 5];
                    case 5: return [2 /*return*/];
                }
            });
        });
    };
    UsageLoggerFredApplicationCustomizer.prototype._getClientInfo = function () {
        var w = window, s = screen;
        var dpr = w.devicePixelRatio || 1;
        return "ua:".concat(navigator.userAgent, "|wh:").concat(w.innerWidth, "x").concat(w.innerHeight, "|scr:").concat(s === null || s === void 0 ? void 0 : s.width, "x").concat(s === null || s === void 0 ? void 0 : s.height, "|dpr:").concat(dpr);
    };
    UsageLoggerFredApplicationCustomizer.prototype._ensureSessionId = function () {
        var id = sessionStorage.getItem('usageSessionId');
        if (!id) {
            id = Math.random().toString(36).slice(2) + Date.now().toString(36);
            sessionStorage.setItem('usageSessionId', id);
        }
        return id;
    };
    UsageLoggerFredApplicationCustomizer.prototype._isHomePage = function () {
        var _a, _b;
        try {
            var serverRel = ((_a = this.context.pageContext.site.serverRelativeUrl) === null || _a === void 0 ? void 0 : _a.replace(/\/$/, '')) || '';
            var current = ((_b = this.context.pageContext.site.serverRequestPath) === null || _b === void 0 ? void 0 : _b.replace(/\/$/, ''))
                || location.pathname.replace(/\/$/, '');
            return current === '' || current === '/' || current === serverRel;
        }
        catch (_c) {
            return false;
        }
    };
    UsageLoggerFredApplicationCustomizer.prototype._addItem = function (targetSiteUrl, listTitle, payload) {
        return __awaiter(this, void 0, void 0, function () {
            var endpoint, resp, text;
            return __generator(this, function (_a) {
                switch (_a.label) {
                    case 0:
                        endpoint = "".concat(targetSiteUrl, "/_api/web/lists/getbytitle('").concat(encodeURIComponent(listTitle), "')/items");
                        return [4 /*yield*/, this.context.spHttpClient.post(endpoint, SPHttpClient.configurations.v1, {
                                headers: {
                                    'Accept': 'application/json;odata=nometadata',
                                    'Content-type': 'application/json;odata=nometadata'
                                },
                                body: JSON.stringify(payload)
                            })];
                    case 1:
                        resp = _a.sent();
                        if (!!resp.ok) return [3 /*break*/, 3];
                        return [4 /*yield*/, resp.text()];
                    case 2:
                        text = _a.sent();
                        throw new Error("Usage log failed: ".concat(resp.status, " ").concat(resp.statusText, " - ").concat(text));
                    case 3: return [2 /*return*/];
                }
            });
        });
    };
    return UsageLoggerFredApplicationCustomizer;
}(BaseApplicationCustomizer));
export default UsageLoggerFredApplicationCustomizer;
//# sourceMappingURL=MicrosoftClarityApplicationCustomizer.js.map
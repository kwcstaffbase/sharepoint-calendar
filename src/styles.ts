export const WIDGET_STYLES = `
  :host { display: block; font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif; }
  .root { padding: 16px; }
  .title { margin: 0 0 16px; font-size: 18px; font-weight: 600; color: #1a1a1a; }
  .loading { display: flex; align-items: center; gap: 8px; color: #666; font-size: 14px; padding: 12px 0; }
  .spinner {
    width: 18px; height: 18px;
    border: 2px solid #e0e0e0; border-top-color: #0078d4;
    border-radius: 50%; animation: spin 0.8s linear infinite;
  }
  @keyframes spin { to { transform: rotate(360deg); } }
  .login-card {
    background: #f8f9fa; border: 1px solid #e0e0e0; border-radius: 12px;
    padding: 24px; text-align: center;
  }
  .login-card p { margin: 0 0 16px; color: #444; font-size: 14px; }
  .ms-login-btn {
    display: inline-flex; align-items: center; gap: 10px;
    background: #0078d4; color: #fff; font-size: 14px; font-weight: 500;
    border: none; border-radius: 6px; padding: 10px 20px; cursor: pointer;
    transition: background 0.15s;
  }
  .ms-login-btn:hover { background: #106ebe; }
  .ms-login-btn svg { flex-shrink: 0; }
  .error-card {
    background: #fef2f2; border: 1px solid #fecaca; border-radius: 12px;
    padding: 20px; color: #991b1b; font-size: 14px;
  }
  .error-card strong { display: block; margin-bottom: 8px; font-size: 15px; }
  .error-card p { margin: 0 0 8px; }
  .error-card code {
    font-family: monospace; font-size: 12px;
    background: #fee2e2; padding: 1px 4px; border-radius: 3px;
  }
  .error-card .scopes { font-size: 12px; color: #b91c1c; word-break: break-all; }
  .unavailable-card {
    background: #fffbeb; border: 1px solid #fde68a; border-radius: 12px;
    padding: 20px; color: #92400e; font-size: 14px;
  }
  .config-error {
    background: #fffbeb; border: 1px solid #fde68a; border-radius: 12px;
    padding: 20px; color: #92400e; font-size: 14px;
  }
  .config-error strong { display: block; margin-bottom: 8px; font-size: 15px; }
  .config-error p { margin: 0; }
  .calendar-container { display: flex; flex-direction: column; gap: 12px; }
  .toolbar { display: flex; align-items: center; justify-content: flex-end; }
  .download-btn {
    display: inline-flex; align-items: center; gap: 7px;
    background: #0078d4; color: #fff; font-size: 13px; font-weight: 500;
    border: none; border-radius: 6px; padding: 8px 16px; cursor: pointer;
    transition: background 0.15s;
  }
  .download-btn:hover:not(:disabled) { background: #106ebe; }
  .download-btn:disabled { background: #b0c4d8; cursor: not-allowed; }
  .download-btn svg { flex-shrink: 0; }
  .events-area { display: flex; flex-direction: column; }
  .events-list { display: flex; flex-direction: column; gap: 8px; }
  .event-item {
    padding: 14px 16px; border: 1px solid #e5e7eb; border-radius: 8px;
    background: #fff; display: flex; flex-direction: column; gap: 6px;
  }
  .event-title { font-size: 14px; font-weight: 600; color: #1a1a1a; }
  .event-dates {
    display: flex; align-items: center; flex-wrap: wrap; gap: 5px;
    font-size: 13px; color: #555;
  }
  .event-dates svg { flex-shrink: 0; color: #0078d4; }
  .date-sep { color: #aaa; }
  .event-location {
    display: flex; align-items: center; gap: 5px;
    font-size: 12px; color: #666;
  }
  .event-location svg { flex-shrink: 0; }
  .event-desc-details { font-size: 13px; }
  .event-desc-summary {
    cursor: pointer; color: #0078d4; font-size: 12px;
    list-style: none; user-select: none; display: inline;
  }
  .event-desc-summary::-webkit-details-marker { display: none; }
  .event-desc-text { margin: 6px 0 0; color: #555; line-height: 1.5; }
  .empty-state { padding: 20px 0; color: #666; font-size: 14px; text-align: center; }
  .fetch-error {
    padding: 12px; color: #991b1b; font-size: 13px;
    background: #fef2f2; border-radius: 8px;
  }
`;

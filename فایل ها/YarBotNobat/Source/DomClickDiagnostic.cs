using System;
using System.Text.Json;
using System.Threading.Tasks;
using Microsoft.Web.WebView2.WinForms;

/// <summary>
/// Diagnostic helper for testing whether a normal DOM click works
/// on a selector inside one initialized WebView2 instance.
/// Call this method on the UI thread after CoreWebView2 initialization.
/// </summary>
public static class DomClickDiagnostic
{
    /// <summary>
    /// Finds the first matching element, checks its visibility, dispatches
    /// HTMLElement.click(), and returns a JSON diagnostic result.
    ///
    /// Note: success means the click event was dispatched and observed.
    /// It does not prove that the website accepted or completed the action.
    /// HTMLElement.click() produces an untrusted event (isTrusted == false).
    /// </summary>
    public static async Task<string> TestDomClickAsync(
        WebView2 webView,
        string selector = "div.xxx")
    {
        ArgumentNullException.ThrowIfNull(webView);

        if (string.IsNullOrWhiteSpace(selector))
            throw new ArgumentException("CSS selector cannot be empty.", nameof(selector));

        var core = webView.CoreWebView2;
        if (core is null)
            throw new InvalidOperationException(
                "WebView2 is not initialized. Ensure CoreWebView2InitializationCompleted has completed.");

        string selectorJson = JsonSerializer.Serialize(selector);

        string script = """
        (() => {
            const selector = __SELECTOR__;
            const element = document.querySelector(selector);

            if (!element) {
                return {
                    success: false,
                    reason: "element_not_found",
                    selector
                };
            }

            const rect = element.getBoundingClientRect();
            const style = window.getComputedStyle(element);
            const visible =
                rect.width > 0 &&
                rect.height > 0 &&
                style.display !== "none" &&
                style.visibility !== "hidden";

            if (!visible) {
                return {
                    success: false,
                    reason: "element_not_visible",
                    selector,
                    width: rect.width,
                    height: rect.height
                };
            }

            const x = rect.left + rect.width / 2;
            const y = rect.top + rect.height / 2;
            const hit = document.elementFromPoint(x, y);
            const receivesPointer = !!hit &&
                (hit === element || element.contains(hit));

            let clickObserved = false;
            let isTrusted = null;

            const onClick = (event) => {
                clickObserved = true;
                isTrusted = event.isTrusted;
            };

            element.addEventListener("click", onClick, {
                capture: true,
                once: true
            });

            try {
                element.click();
            } catch (error) {
                element.removeEventListener("click", onClick, true);
                return {
                    success: false,
                    reason: "click_threw_exception",
                    selector,
                    error: String(error)
                };
            }

            element.removeEventListener("click", onClick, true);

            return {
                success: clickObserved,
                reason: clickObserved
                    ? "dom_click_dispatched"
                    : "click_event_not_observed",
                selector,
                x,
                y,
                width: rect.width,
                height: rect.height,
                receivesPointer,
                isTrusted
            };
        })()
        """.Replace("__SELECTOR__", selectorJson, StringComparison.Ordinal);

        return await core.ExecuteScriptAsync(script);
    }
}

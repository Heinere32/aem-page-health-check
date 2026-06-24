# AEM Page Health Check

Browser-based JavaScript audit tool for Adobe Experience Manager pages.

It analyzes the current browser page and generates a floating report panel with SEO, accessibility, metadata, AEM, performance, image, link, form, security, and publish readiness checks.

## Features

- SEO checks
- AEM detection and publish readiness
- Metadata governance checks
- Accessibility checks
- Accessibility coverage metrics
- Image and performance checks
- Link and security checks
- JSON export
- HTML export
- Copilot prompt export

## Accessibility Coverage

The report includes positive and negative accessibility counts:

- Images with alt attribute
- Images without alt attribute
- Inputs with accessible label
- Inputs without accessible label
- Buttons with accessible name
- Buttons without accessible name
- Links with accessible text
- Links without accessible text
- Iframes with title
- Iframes without title
- ARIA reference errors
- Invalid ARIA roles
- Skip links
- Generic links
- Suspicious image alt text

## Usage

### Browser Console

1. Open the page you want to audit.
2. Open DevTools.
3. Go to Console.
4. Paste the contents of:

```txt
src/aem-page-health-check.js
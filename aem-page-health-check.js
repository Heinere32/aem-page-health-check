(function () {
  'use strict';

  const CONFIG = {
    version: '5.4.1-aem-publish-readiness-metadata-plus',
    lockKey: '__PAGE_ANALYSIS_AEM_LOCK_V5__',
    runningKey: '__PAGE_ANALYSIS_AEM_RUNNING_V5__',
    doneKey: '__PAGE_ANALYSIS_AEM_DONE_V5__',
    resultKey: '__PAGE_ANALYSIS_AEM_RESULT_V5__',
    panelId: '__page_analysis_aem_panel_v5__',

    /**
     * Copilot configuration.
     *
     * Public Copilot:
     * https://copilot.microsoft.com/
     *
     * Microsoft 365 Copilot for enterprise environments:
     * https://m365.cloud.microsoft/chat/
     */
    copilotUrl: 'https://copilot.microsoft.com/',
    maxCopilotIssues: 15,
    maxCopilotExamples: 12,

    forceRun: true,
    allowIframes: false,
    debounceMs: 1500,

    maxHeadings: 100,
    maxTexts: 50,
    maxCta: 50,
    maxExamples: 40,

    largeImageWidth: 1200,
    largeImageArea: 1000000,
    oversizeImageRatio: 2,

    minTitleLength: 30,
    maxTitleLength: 65,
    minDescriptionLength: 70,
    maxDescriptionLength: 165,
    minWordCount: 250,

    longUrlLimit: 115,
    manyExternalScriptsLimit: 20,

    requiredWMetadataEnabled: true,
    customMetadataPrefixes: [
    'w-',
    'article:',
    'product:',
    'profile:',
    'fb:',
    'msapplication-'
  ],

    deepDomThreshold: 18,
    crowdedContainerThreshold: 20,
    highZIndexThreshold: 1000
  };

  const now = Date.now();

  try {
    if (!CONFIG.allowIframes && window.top !== window.self) return;
  } catch {
    if (!CONFIG.allowIframes) return;
  }

  const $ = selector => document.querySelector(selector);
  const $$ = selector => Array.from(document.querySelectorAll(selector));

  const cleanText = value =>
    String(value || '')
      .replace(/\s+/g, ' ')
      .trim();
  const redactSensitiveText = value => {
    return String(value || '')
      .replace(/[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}/gi, '[email-redacted]')
      .replace(/([?&](token|access_token|id_token|apikey|api_key|key|secret|password|pwd|session|sid|auth|authorization)=)[^&#\s]+/gi, '$1[redacted]')
      .replace(/\b(Bearer\s+)[A-Za-z0-9._~+/=-]+/gi, '$1[redacted]')
      .replace(/\b[A-Za-z0-9_-]{24,}\.[A-Za-z0-9_-]{24,}\.[A-Za-z0-9_-]{24,}\b/g, '[jwt-redacted]')
      .replace(/\b(client_secret|client_id|api_key|apikey|access_token|refresh_token)\s*[:=]\s*["']?[^"',\s}]+/gi, '$1=[redacted]');
  };

  const escapeHtml = value =>
    String(value ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#039;');

  const truncate = (text, max = 160) => {
    text = cleanText(text);
    return text.length > max ? `${text.slice(0, max)}…` : text;
  };

  const unique = arr => Array.from(new Set(arr));
  const parseSrcsetUrls = srcset =>
    String(srcset || '')
      .split(',')
      .map(part => cleanText(part).split(/\s+/)[0])
      .filter(Boolean);

  const toNumber = value => {
    const number = Number(value);
    return Number.isFinite(number) ? number : 0;
  };

  const safeCssEscape = value => {
    if (window.CSS && typeof CSS.escape === 'function') {
      return CSS.escape(value);
    }

    return String(value).replace(/[^a-zA-Z0-9_-]/g, '\\$&');
  };

  const isOwnPanelElement = el =>
    Boolean(el?.closest?.(`#${safeCssEscape(CONFIG.panelId)}`));

  const isAriaHidden = el =>
    Boolean(el?.closest?.('[aria-hidden="true"]'));

  const isInert = el =>
    Boolean(el?.closest?.('[inert]'));

  const isDisabledLike = el =>
    Boolean(
      el?.disabled ||
      el?.getAttribute?.('aria-disabled') === 'true' ||
      isInert(el)
    );

  const visible = el => {
    if (!el || !(el instanceof Element)) return false;
    if (isOwnPanelElement(el)) return false;

    const style = getComputedStyle(el);
    const rect = el.getBoundingClientRect();

    return (
      style.display !== 'none' &&
      style.visibility !== 'hidden' &&
      Number(style.opacity) !== 0 &&
      rect.width > 0 &&
      rect.height > 0
    );
  };

  const isAuditable = el =>
    visible(el) &&
    !isAriaHidden(el) &&
    !isInert(el);

  const isVoidOrMediaElement = el =>
    /^(area|base|br|col|embed|hr|img|input|link|meta|param|source|track|wbr|svg|canvas|video|audio|picture|iframe)$/i.test(el?.tagName || '');

  const isInsideNativeInteractive = el =>
    Boolean(el?.closest?.('a[href], button, input, select, textarea, summary, details, [role="button"], [role="link"]'));
  
  const isInViewport = el => {
    if (!el || !el.getBoundingClientRect) return false;

    const rect = el.getBoundingClientRect();

    return (
      rect.bottom > 0 &&
      rect.right > 0 &&
      rect.top < window.innerHeight &&
      rect.left < window.innerWidth
    );
  };

  const getText = (el, max = 500) => {
    if (!el) return '';

    const ariaLabel = el.getAttribute?.('aria-label');
    if (ariaLabel) return truncate(ariaLabel, max);

    const labelledBy = el.getAttribute?.('aria-labelledby');

    if (labelledBy) {
      const text = labelledBy
        .split(/\s+/)
        .map(id => document.getElementById(id))
        .map(labelEl => cleanText(labelEl?.innerText || labelEl?.textContent))
        .filter(Boolean)
        .join(' ');

      if (text) return truncate(text, max);
    }

    const alt = el.getAttribute?.('alt');
    if (alt) return truncate(alt, max);

    const value = el.getAttribute?.('value');
    if (value && /^(input|button)$/i.test(el.tagName)) {
      return truncate(value, max);
    }

    const title = el.getAttribute?.('title');
    const text = cleanText(el.innerText || el.textContent || '');

    return truncate(text || cleanText(title), max);
  };
  const getAccessibleText = (el, max = 500) => {
    const directText = getText(el, max);
    if (directText) return directText;

    const imageAltText = Array.from(el.querySelectorAll?.('img[alt]') || [])
      .map(img => cleanText(img.getAttribute('alt')))
      .filter(Boolean)
      .join(' ');

    if (imageAltText) return truncate(imageAltText, max);

    const svgTitleText = Array.from(el.querySelectorAll?.('svg title') || [])
      .map(title => cleanText(title.textContent))
      .filter(Boolean)
      .join(' ');

     if (svgTitleText) return truncate(svgTitleText, max);

  return '';
};

  const getSelector = el => {
    if (!el || !el.tagName) return null;

    const tag = el.tagName.toLowerCase();

    if (el.id) return `${tag}#${safeCssEscape(el.id)}`;

    const classes = Array.from(el.classList || [])
      .slice(0, 3)
      .map(cls => `.${safeCssEscape(cls)}`)
      .join('');

    const name = el.getAttribute?.('name');
    if (name) return `${tag}[name="${String(name).replace(/"/g, '\\"')}"]`;

    return `${tag}${classes}`;
  };

  const countWords = text => {
    const normalized = cleanText(text).replace(/[^\p{L}\p{N}\s'-]/gu, ' ');
    if (!normalized) return 0;
    return normalized.split(/\s+/).filter(Boolean).length;
  };

  const getDomDepth = el => {
    let depth = 0;
    let current = el;

    while (current && current !== document.documentElement) {
      depth++;
      current = current.parentElement;
    }

    return depth;
  };

  const getMetaContent = name => {
    const lowered = String(name).toLowerCase();

    const el = $$('meta').find(meta => {
      const metaName = String(meta.getAttribute('name') || '').toLowerCase();
      const property = String(meta.getAttribute('property') || '').toLowerCase();
      return metaName === lowered || property === lowered;
    });

    return el ? cleanText(el.getAttribute('content')) : null;
  };

  const getAllMeta = prefix => {
    const lowered = String(prefix).toLowerCase();

    return $$('meta')
      .map(meta => ({
        key: meta.getAttribute('property') || meta.getAttribute('name'),
        content: cleanText(meta.getAttribute('content'))
      }))
      .filter(item => {
        const key = String(item.key || '').toLowerCase();
        return key.startsWith(lowered) && item.content;
      });
  };

  const getRobotsTags = () => {
    return $$('meta')
      .map(meta => ({
        name: String(meta.getAttribute('name') || '').toLowerCase(),
        content: cleanText(meta.getAttribute('content'))
      }))
      .filter(item =>
        ['robots', 'googlebot', 'bingbot'].includes(item.name) &&
        item.content
      );
  };

  const robotsHasDirective = (robotsTags, directive) => {
    const regex = new RegExp(`(^|,|\\s)${directive}($|,|\\s)`, 'i');
    return robotsTags.some(tag => regex.test(tag.content));
  };

  const normalizeComparableUrl = url =>
    String(url || '')
      .split('#')[0]
      .replace(/\/$/, '');

  const getCanonical = () => {
    const canonicalEl = $('link[rel="canonical"]');
    const raw = canonicalEl?.getAttribute('href') || null;

    if (!raw) {
      return {
        raw: null,
        href: null,
        valid: false
      };
    }

    try {
      return {
        raw,
        href: new URL(raw, location.href).href,
        valid: true
      };
    } catch {
      return {
        raw,
        href: raw,
        valid: false
      };
    }
  };

  const getUrlInfo = href => {
    const rawHref = String(href || '');

    try {
      const url = new URL(rawHref, location.href);
      const currentBase = normalizeComparableUrl(location.href);
      const targetBase = normalizeComparableUrl(url.href);

      return {
        href: url.href,
        rawHref,
        protocol: url.protocol,
        origin: url.origin,
        host: url.host,
        pathname: url.pathname,
        isInternal: url.origin === location.origin,
        isHash: targetBase === currentBase && Boolean(url.hash),
        isJavascript: /^\s*javascript:/i.test(rawHref) || url.protocol === 'javascript:',
        isMail: url.protocol === 'mailto:',
        isTel: url.protocol === 'tel:'
      };
    } catch {
      return {
        href: rawHref,
        rawHref,
        protocol: null,
        origin: null,
        host: null,
        pathname: null,
        isInternal: null,
        isHash: false,
        isJavascript: /^\s*javascript:/i.test(rawHref),
        isMail: false,
        isTel: false
      };
    }
  };

  const getLabelForInput = input => {
    if (!input) return null;

    if (input.labels && input.labels.length) {
      const text = Array.from(input.labels)
        .map(label => getText(label, 300))
        .filter(Boolean)
        .join(' ');

      if (text) return text;
    }

    const wrappingLabel = input.closest?.('label');
    if (wrappingLabel) {
      const text = getText(wrappingLabel, 300);
      if (text) return text;
    }

    const ariaLabel = input.getAttribute('aria-label');
    if (ariaLabel) return cleanText(ariaLabel);

    const labelledBy = input.getAttribute('aria-labelledby');

    if (labelledBy) {
      const text = labelledBy
        .split(/\s+/)
        .map(id => document.getElementById(id))
        .map(labelEl => getText(labelEl, 300))
        .filter(Boolean)
        .join(' ');

      if (text) return text;
    }

    return null;
  };

  const getJsonLdTypes = parsed => {
    const types = [];

    const collect = node => {
      if (!node) return;

      if (Array.isArray(node)) {
        node.forEach(collect);
        return;
      }

      if (typeof node === 'object') {
        const type = node['@type'];

        if (Array.isArray(type)) {
          types.push(...type.filter(Boolean));
        } else if (type) {
          types.push(type);
        }

        if (node['@graph']) {
          collect(node['@graph']);
        }
      }
    };

    collect(parsed);

    return unique(types).join(', ');
  };

  const getScoreStatus = score => {
    if (score >= 85) return 'good';
    if (score >= 60) return 'warning';
    return 'bad';
  };
    const getPublishReadiness = issues => {
    const critical = issues.filter(issue => issue.severity === 'critical').length;
    const high = issues.filter(issue => issue.severity === 'high').length;
    const medium = issues.filter(issue => issue.severity === 'medium').length;
    const blocking = issues.filter(issue => issue.blocking).length;

    if (blocking > 0 || critical > 0 || high > 2) {
      return {
        status: 'not-ready',
        badgeStatus: 'bad',
        label: 'Not ready for publish',
        description: 'Blocking, critical, or multiple high-priority issues were detected. Review before publishing.',
        critical,
        high,
        medium,
        blocking
      };
    }

    if (high > 0 || medium > 0) {
      return {
        status: 'review',
        badgeStatus: 'warning',
        label: 'Review before publish',
        description: 'Some issues should be reviewed before publishing.',
        critical,
        high,
        medium,
        blocking
      };
    }

    return {
      status: 'ready',
      badgeStatus: 'good',
      label: 'Looks ready',
      description: 'No blocking issues were detected by this automated check.',
      critical,
      high,
      medium,
      blocking
    };
  };

  const calculateScore = issues => {
    const weights = {
      critical: 18,
      high: 12,
      medium: 7,
      low: 3,
      info: 0
    };

    const caps = {
      critical: 45,
      high: 40,
      medium: 35,
      low: 15,
      info: 0
    };

    const penalties = {};

    for (const issue of issues) {
      const severity = issue.severity;
      const current = penalties[severity] || 0;

      penalties[severity] = Math.min(
        caps[severity] || 0,
        current + (weights[severity] || 0)
      );
    }

    const totalPenalty = Object.values(penalties)
      .reduce((sum, value) => sum + value, 0);

    return Math.max(0, Math.min(100, 100 - totalPenalty));
  };

  const downloadFile = (filename, content, type = 'application/json') => {
    const blob = new Blob([content], { type });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');

    a.href = url;
    a.download = filename;
    a.style.display = 'none';

    document.body.appendChild(a);
    a.click();
    a.remove();

    setTimeout(() => URL.revokeObjectURL(url), 1000);
  };

  const copyText = async text => {
    try {
      if (navigator.clipboard?.writeText) {
        await navigator.clipboard.writeText(text);
        return true;
      }
    } catch {
      // Fallback below.
    }

    const textarea = document.createElement('textarea');

    textarea.value = text;
    textarea.style.position = 'fixed';
    textarea.style.left = '-9999px';
    textarea.style.top = '0';
    textarea.setAttribute('readonly', '');

    document.body.appendChild(textarea);
    textarea.select();

    let ok = false;

    try {
      ok = document.execCommand('copy');
    } catch {
      ok = false;
    }

    textarea.remove();
    return ok;
  };

  /**
   * AEM detection helpers
   */

  const detectAemMode = () => {
    const href = location.href;

    const isAuthorUrl =
      /author|localhost:4502|editor\.html|cf#|mnt\/overlay/i.test(href);

    const hasEditorShell = Boolean(
      document.querySelector(
        [
          '.foundation-authoring-ui',
          '.cq-Overlay',
          '.cq-droptarget',
          '[data-cq-editor]',
          '[data-path]',
          '[data-cq-resource-type]',
          '.editor-GlobalBar',
          '.ContentFrame'
        ].join(',')
      )
    );

    const hasAemRuntimeHints = Boolean(
      document.querySelector(
        [
          '.aem-Grid',
          '.responsivegrid',
          '.parsys',
          '.cmp-title',
          '.cmp-text',
          '.cmp-image',
          '.cmp-container',
          '.cmp-teaser',
          '.cmp-experiencefragment',
          '.cmp-contentfragment',
          '[class*="cmp-"]',
          '[data-cq-resource-type]',
          '[data-cq-data-path]'
        ].join(',')
      )
    );

    const isEditorHtml = href.includes('/editor.html/');
    const isPreview = href.includes('wcmmode=preview');
    const isDisabled = href.includes('wcmmode=disabled');

    return {
      isAemLikely: isAuthorUrl || hasEditorShell || hasAemRuntimeHints || isEditorHtml,
      isAuthorLikely: isAuthorUrl || hasEditorShell || isEditorHtml,
      isPublishLikely: !isAuthorUrl && !hasEditorShell && hasAemRuntimeHints,
      isEditorHtml,
      isPreview,
      isDisabled,
      hasEditorShell,
      hasAemRuntimeHints
    };
  };

  const isAemComponent = el => {
    if (!el || !(el instanceof Element)) return false;

    const className = String(el.className || '').toLowerCase();

    return Boolean(
      el.hasAttribute('data-cq-resource-type') ||
      el.hasAttribute('data-cq-data-path') ||
      el.hasAttribute('data-path') ||
      className.includes('cmp-') ||
      className.includes('aem-grid') ||
      className.includes('responsivegrid') ||
      className.includes('parsys') ||
      className.includes('experiencefragment') ||
      className.includes('contentfragment')
    );
  };

  const isAemContainer = el => {
    if (!el || !(el instanceof Element)) return false;

    const className = String(el.className || '').toLowerCase();
    const resourceType = String(el.getAttribute('data-cq-resource-type') || '').toLowerCase();

    return Boolean(
      className.includes('responsivegrid') ||
      className.includes('parsys') ||
      className.includes('aem-grid') ||
      className.includes('cmp-container') ||
      className.includes('container') ||
      className.includes('layout') ||
      className.includes('root') ||
      className.includes('xf-content-height') ||
      resourceType.includes('container') ||
      resourceType.includes('responsivegrid') ||
      resourceType.includes('parsys')
    );
  };

  const isAemPlaceholder = el => {
    if (!el || !(el instanceof Element)) return false;

    const className = String(el.className || '').toLowerCase();

    return Boolean(
      className.includes('cq-placeholder') ||
      className.includes('cq-droptarget') ||
      el.hasAttribute('data-emptytext')
    );
  };

  const getAemComponentType = el => {
    const resourceType =
      el.getAttribute('data-cq-resource-type') ||
      el.getAttribute('data-resource-type') ||
      null;

    const className = String(el.className || '').toLowerCase();

    if (resourceType) return resourceType;

    if (className.includes('cmp-title')) return 'core/title';
    if (className.includes('cmp-text')) return 'core/text';
    if (className.includes('cmp-image')) return 'core/image';
    if (className.includes('cmp-button')) return 'core/button';
    if (className.includes('cmp-teaser')) return 'core/teaser';
    if (className.includes('cmp-carousel')) return 'core/carousel';
    if (className.includes('cmp-tabs')) return 'core/tabs';
    if (className.includes('cmp-accordion')) return 'core/accordion';
    if (className.includes('cmp-container')) return 'core/container';
    if (className.includes('cmp-navigation')) return 'core/navigation';
    if (className.includes('cmp-breadcrumb')) return 'core/breadcrumb';
    if (className.includes('cmp-list')) return 'core/list';
    if (className.includes('cmp-search')) return 'core/search';
    if (className.includes('cmp-form')) return 'core/form';
    if (className.includes('cmp-experiencefragment')) return 'core/experience-fragment';
    if (className.includes('cmp-contentfragment')) return 'core/content-fragment';
    if (className.includes('experiencefragment')) return 'experience-fragment';
    if (className.includes('contentfragment')) return 'content-fragment';
    if (className.includes('responsivegrid')) return 'responsivegrid';
    if (className.includes('parsys')) return 'parsys';
    if (className.includes('aem-grid')) return 'aem-grid';

    const cmpClass = Array.from(el.classList || []).find(cls =>
      cls.startsWith('cmp-')
    );

    return cmpClass || el.tagName.toLowerCase();
  };

  const getAemComponentInfo = el => {
    const style = getComputedStyle(el);
    const rect = el.getBoundingClientRect();

    const children = Array.from(el.children || []);
    const visibleChildren = children.filter(visible);

    return {
      selector: getSelector(el),
      tag: el.tagName.toLowerCase(),
      type: getAemComponentType(el),
      resourceType:
        el.getAttribute('data-cq-resource-type') ||
        el.getAttribute('data-resource-type') ||
        null,
      path:
        el.getAttribute('data-cq-data-path') ||
        el.getAttribute('data-path') ||
        null,
      id: el.id || null,
      classes: Array.from(el.classList || []).slice(0, 10).join(' '),
      textPreview: truncate(getText(el), 220),
      isContainer: isAemContainer(el),
      isPlaceholder: isAemPlaceholder(el),
      childCount: children.length,
      visibleChildCount: visibleChildren.length,
      depth: getDomDepth(el),
      display: style.display,
      position: style.position,
      overflowX: style.overflowX,
      overflowY: style.overflowY,
      width: Math.round(rect.width),
      height: Math.round(rect.height),
      inViewport: isInViewport(el)
    };
  };
  
  const analyzeAemClientLibs = () => {
    const resources = [
      ...$$('script[src]').map(el => ({
        type: 'script',
        url: el.src,
        raw: el.getAttribute('src') || ''
      })),
      ...$$('link[rel="stylesheet"][href]').map(el => ({
        type: 'stylesheet',
        url: el.href,
        raw: el.getAttribute('href') || ''
      }))
    ];

    const clientLibs = resources.filter(item =>
      /\/etc\.clientlibs\/|\/etc\/designs\/|\/libs\/|\/apps\//i.test(item.raw) ||
      /\/etc\.clientlibs\/|\/etc\/designs\/|\/libs\/|\/apps\//i.test(item.url)
    );

    const appClientLibs = clientLibs.filter(item =>
      /\/etc\.clientlibs\/[^/]+\/clientlibs|\/apps\//i.test(item.raw) ||
      /\/etc\.clientlibs\/[^/]+\/clientlibs|\/apps\//i.test(item.url)
    );

    const legacyDesignClientLibs = clientLibs.filter(item =>
      /\/etc\/designs\//i.test(item.raw) ||
      /\/etc\/designs\//i.test(item.url)
    );

    const libsExposed = clientLibs.filter(item =>
      /\/libs\//i.test(item.raw) ||
      /\/libs\//i.test(item.url)
    );

    const categories = unique(
      clientLibs
        .map(item => {
          const match =
            item.raw.match(/clientlibs\/([^./?#]+)/i) ||
            item.url.match(/clientlibs\/([^./?#]+)/i);

          return match ? match[1] : null;
        })
        .filter(category => category && !['clientlibs', 'etc.clientlibs'].includes(category.toLowerCase()))
    );

    return {
      totalResources: resources.length,
      totalClientLibs: clientLibs.length,
      appClientLibsCount: appClientLibs.length,
      legacyDesignClientLibsCount: legacyDesignClientLibs.length,
      libsExposedCount: libsExposed.length,
      categories,
      items: clientLibs.slice(0, CONFIG.maxExamples),
      legacyDesignClientLibs: legacyDesignClientLibs.slice(0, CONFIG.maxExamples),
      libsExposed: libsExposed.slice(0, CONFIG.maxExamples)
    };
  };

  const analyzeAemDataLayer = () => {
    const dataLayer = window.adobeDataLayer;
    const hasAdobeDataLayer = Array.isArray(dataLayer);
    const dataLayerSize = hasAdobeDataLayer ? dataLayer.length : 0;

    const componentEvents = hasAdobeDataLayer
      ? dataLayer.filter(item =>
          item &&
          typeof item === 'object' &&
          (
            item.event ||
            item.component ||
            item['xdm:component'] ||
            item.page ||
            item['cmp:show'] ||
            item['cmp:click']
          )
        )
      : [];

    const scriptsWithDataLayer = $$('script')
      .map(script => script.src || script.textContent || '')
      .filter(text => /adobeDataLayer|cmp:show|cmp:click|dataLayer/i.test(text))
      .slice(0, CONFIG.maxExamples)
      .map(text => truncate(text, 300));

    return {
      hasAdobeDataLayer,
      dataLayerSize,
      componentEventCount: componentEvents.length,
      sampleEvents: componentEvents.slice(0, CONFIG.maxExamples),
      scriptsWithDataLayer
    };
  };

  const analyzeAemUrls = () => {
    const urls = unique([
      location.href,
      ...$$('a[href]').map(a => a.href),
      ...$$('img[src]').map(img => img.currentSrc || img.src),
      ...$$('img[srcset]').flatMap(img => parseSrcsetUrls(img.getAttribute('srcset'))),
      ...$$('source[src]').map(source => source.src),
      ...$$('source[srcset]').flatMap(source => parseSrcsetUrls(source.getAttribute('srcset'))),
      ...$$('script[src]').map(script => script.src),
      ...$$('link[href]').map(link => link.href)
    ].filter(Boolean));

    const contentUrls = urls.filter(url =>
      /\/content\/[^?#]+/i.test(url)
    );

    const damUrls = urls.filter(url =>
      /\/content\/dam\//i.test(url)
    );

    const experienceFragmentUrls = urls.filter(url =>
      /\/content\/experience-fragments\//i.test(url)
    );

    const contentPageUrls = contentUrls.filter(url =>
      !/\/content\/dam\//i.test(url) &&
      !/\/content\/experience-fragments\//i.test(url) &&
      !/\/content\/campaigns\//i.test(url)
    );

    const queryWcmModeUrls = urls.filter(url =>
      /[?&]wcmmode=/i.test(url)
    );

    return {
      totalUrlsChecked: urls.length,

      contentUrlsCount: contentUrls.length,
      contentPageUrlsCount: contentPageUrls.length,
      damUrlsCount: damUrls.length,
      experienceFragmentUrlsCount: experienceFragmentUrls.length,
      queryWcmModeUrlsCount: queryWcmModeUrls.length,

      contentUrls: contentUrls.slice(0, CONFIG.maxExamples),
      contentPageUrls: contentPageUrls.slice(0, CONFIG.maxExamples),
      damUrls: damUrls.slice(0, CONFIG.maxExamples),
      experienceFragmentUrls: experienceFragmentUrls.slice(0, CONFIG.maxExamples),
      queryWcmModeUrls: queryWcmModeUrls.slice(0, CONFIG.maxExamples)
    };
  };

  const analyzeAemAuthoringLeakage = () => {
    const leakageElements = $$('body *')
      .filter(el => {
        if (!isAuditable(el)) return false;

        const className = String(el.className || '');
        const id = String(el.id || '');

        const hasExplicitAuthoringAttribute = Boolean(
          el.hasAttribute('data-cq-editor') ||
          el.hasAttribute('data-cq-data-path') ||
          el.hasAttribute('data-cq-resource-type') ||
          el.hasAttribute('data-foundation-collection-item-id') ||
          el.hasAttribute('data-granite-coral-multifield-name') ||
          el.hasAttribute('data-emptytext')
        );

        const hasAuthoringClass = /(^|\s)(cq-Overlay|cq-droptarget|cq-placeholder|foundation-authoring-ui|editor-GlobalBar|ContentFrame)(\s|$)/i.test(className);

        const hasGraniteOrCoralClass = /(^|\s)(coral-|granite-|foundation-)/i.test(className);

        const hasAuthoringId = /^(ContentFrame|editor-|cq-)/i.test(id);

        return (
          hasExplicitAuthoringAttribute ||
          hasAuthoringClass ||
          hasGraniteOrCoralClass ||
          hasAuthoringId
        );
      })
      .map(el => ({
        selector: getSelector(el),
        tag: el.tagName.toLowerCase(),
        id: el.id || null,
        classes: Array.from(el.classList || []).slice(0, 10).join(' '),
        textPreview: truncate(getText(el), 160),
        inViewport: isInViewport(el)
      }))
      .slice(0, CONFIG.maxExamples);

    return {
      count: leakageElements.length,
      items: leakageElements
    };
  };

  const analyzeAemDamAssets = imageInfo => {
    const damImages = imageInfo.filter(img =>
      /\/content\/dam\//i.test(String(img.src || ''))
    );

    const dynamicMediaImages = imageInfo.filter(img =>
      /scene7\.com|\/is\/image\/|\/is\/content\//i.test(String(img.src || ''))
    );

    const damImagesWithoutDynamicMedia = damImages.filter(img =>
      !/scene7\.com|\/is\/image\/|\/is\/content\//i.test(String(img.src || ''))
    );

    const originalRenditionLikeImages = damImages.filter(img =>
      /\/jcr:content\/renditions\/original|\/_jcr_content\/renditions\/original/i.test(String(img.src || ''))
    );

    return {
      damImagesCount: damImages.length,
      dynamicMediaImagesCount: dynamicMediaImages.length,
      damImagesWithoutDynamicMediaCount: damImagesWithoutDynamicMedia.length,
      originalRenditionLikeImagesCount: originalRenditionLikeImages.length,
      damImages: damImages.slice(0, CONFIG.maxExamples),
      damImagesWithoutDynamicMedia: damImagesWithoutDynamicMedia.slice(0, CONFIG.maxExamples),
      originalRenditionLikeImages: originalRenditionLikeImages.slice(0, CONFIG.maxExamples)
    };
  };
   
  /**
   * Generic container detection
   */

  const isContainerLike = el => {
    if (!el || !(el instanceof Element)) return false;

    const tag = el.tagName.toLowerCase();
    const role = String(el.getAttribute('role') || '').toLowerCase();
    const className = String(el.className || '').toLowerCase();
    const id = String(el.id || '').toLowerCase();

    const semanticTags = [
      'header',
      'nav',
      'main',
      'section',
      'article',
      'aside',
      'footer'
    ];

    const structuralRoles = [
      'banner',
      'navigation',
      'main',
      'region',
      'article',
      'complementary',
      'contentinfo'
    ];

    const commonNames = [
      'container',
      'wrapper',
      'content',
      'layout',
      'grid',
      'row',
      'column',
      'col',
      'section',
      'block',
      'module',
      'card',
      'panel',
      'sidebar',
      'main',
      'header',
      'footer',
      'nav',
      'responsivegrid',
      'parsys',
      'aem-grid',
      'cmp-container'
    ];

    if (semanticTags.includes(tag)) return true;
    if (structuralRoles.includes(role)) return true;

    return commonNames.some(name =>
      className.includes(name) || id.includes(name)
    );
  };

  const isEmptyContainer = el => {
    if (!el || isVoidOrMediaElement(el)) return false;

    const rect = el.getBoundingClientRect();

    const text = cleanText(el.innerText || el.textContent || '');
    const hasMedia = Boolean(el.querySelector('img, video, svg, canvas, iframe, picture, source'));
    const hasInteractive = Boolean(el.querySelector('a, button, input, textarea, select, summary, details, [role="button"], [role="link"]'));

    return (
      !text &&
      !hasMedia &&
      !hasInteractive &&
      rect.width > 0 &&
      rect.height > 8
    );
  };

  const getContainerType = el => {
    const tag = el.tagName.toLowerCase();
    const style = getComputedStyle(el);
    const role = el.getAttribute('role');

    if (tag !== 'div') return tag;
    if (role) return `div[role="${role}"]`;
    if (style.display === 'grid' || style.display === 'inline-grid') return 'grid';
    if (style.display === 'flex' || style.display === 'inline-flex') return 'flex';

    return 'div';
  };

  const getContainerInfo = el => {
    const style = getComputedStyle(el);
    const rect = el.getBoundingClientRect();

    const children = Array.from(el.children || []);
    const visibleChildren = children.filter(visible);

    const hasClickHandler =
      typeof el.onclick === 'function' ||
      el.getAttribute('onclick') !== null;

    const isClickable =
      hasClickHandler ||
      style.cursor === 'pointer';

    const role = String(el.getAttribute('role') || '').toLowerCase().trim();

    const hasInteractiveRole = [
      'button',
      'link',
      'tab',
      'menuitem',
      'checkbox',
      'switch'
    ].includes(role);

    const overflowDelta = Math.max(0, el.scrollWidth - el.clientWidth);
    const verticalOverflowDelta = Math.max(0, el.scrollHeight - el.clientHeight);

    const scrollHorizontal =
      overflowDelta > 8 &&
      style.overflowX !== 'hidden' &&
      style.overflowX !== 'clip';

    const scrollVertical =
      verticalOverflowDelta > 8 &&
      style.overflowY !== 'hidden' &&
      style.overflowY !== 'clip';

    return {
      tag: el.tagName.toLowerCase(),
      type: getContainerType(el),
      selector: getSelector(el),
      id: el.id || null,
      classes: Array.from(el.classList || []).slice(0, 8).join(' '),
      role: el.getAttribute('role') || null,
      textPreview: truncate(getText(el), 180),
      childCount: children.length,
      visibleChildCount: visibleChildren.length,
      depth: getDomDepth(el),
      display: style.display,
      position: style.position,
      overflowX: style.overflowX,
      overflowY: style.overflowY,
      overflowDelta,
      verticalOverflowDelta,
      zIndex: style.zIndex,
      width: Math.round(rect.width),
      height: Math.round(rect.height),
      top: Math.round(rect.top),
      left: Math.round(rect.left),
      isEmpty: isEmptyContainer(el),
      isClickable,
      hasInteractiveRole,
      scrollHorizontal,
      scrollVertical,
      inViewport: isInViewport(el)
    };
  };

  /**
   * Rendering helpers
   */

  const renderBadge = (label, status = 'neutral') =>
    `<span class="pa-badge ${escapeHtml(status)}">${escapeHtml(label)}</span>`;

  const renderTable = (rows, columns) => {
    if (!rows || !rows.length) return '<p class="pa-muted">No data.</p>';

    return `
      <div class="pa-table-wrap">
        <table>
          <thead>
            <tr>
              ${columns.map(col => `<th>${escapeHtml(col.label)}</th>`).join('')}
            </tr>
          </thead>
          <tbody>
            ${rows.map(row => `
              <tr>
                ${columns.map(col => {
                  const value = typeof col.value === 'function'
                    ? col.value(row)
                    : row[col.value];

                  return `<td>${escapeHtml(value ?? '')}</td>`;
                }).join('')}
              </tr>
            `).join('')}
          </tbody>
        </table>
      </div>
    `;
  };

  const renderIssues = issues => {
    if (!issues.length) {
      return '<p class="pa-muted">No major issues detected.</p>';
    }

    return `
      <ul class="pa-issues">
        ${issues.map(issue => `
          <li class="${escapeHtml(issue.severity)}">
            <div>
              ${renderBadge(issue.severity.toUpperCase(), issue.severity)}
              <strong>${escapeHtml(issue.title)}</strong>
            </div>
            <p>${escapeHtml(issue.description)}</p>
            ${issue.category ? `<small>Category: ${escapeHtml(issue.category)}</small>` : ''}
            ${issue.impact ? `<small>Impact: ${escapeHtml(issue.impact)}</small>` : ''}
            ${issue.recommendation ? `<small>Recommendation: ${escapeHtml(issue.recommendation)}</small>` : ''}
            ${issue.blocking ? `<small>Blocking: Yes</small>` : ''}
          </li>
        `).join('')}
      </ul>
    `;
  };

  const makeExecutiveSummary = result => {
    const topIssues = result.issues
      .slice(0, 10)
      .map(issue => `- [${issue.severity}] ${issue.title}: ${issue.description}`)
      .join('\n');

    return [
      'AEM Page Health Check Report',
      `Version: ${result.tool.version}`,
      `URL: ${result.meta.url}`,
      `Analyzed at: ${result.meta.analyzedAt}`,
      `Page Health Score: ${result.seo.score}/100 (${result.seo.status})`,
      `Publish Readiness: ${result.publishReadiness?.label || 'Not calculated'}`,
      `Publish Readiness Details: ${result.publishReadiness?.description || 'Not available'}`,
      `Critical: ${result.publishReadiness?.critical ?? 0} | High: ${result.publishReadiness?.high ?? 0} | Medium: ${result.publishReadiness?.medium ?? 0}`,
      `Issues: ${result.issues.length}`,
      `Blocking issues: ${result.issueCounts?.blocking ?? 0}`,
      `Issues by severity: ${JSON.stringify(result.issueCounts?.bySeverity || {})}`, 
      `Issues by category: ${JSON.stringify(result.issueCounts?.byCategory || {})}`,
      '', 
      'AEM:',
      `Likely AEM: ${result.aem.mode.isAemLikely ? 'Yes' : 'No'}`,
      `Author likely: ${result.aem.mode.isAuthorLikely ? 'Yes' : 'No'}`,
      `Publish likely: ${result.aem.mode.isPublishLikely ? 'Yes' : 'No'}`,
      `Components: ${result.aem.totalComponents}`,
      `Containers: ${result.aem.totalContainers}`,
      `Placeholders: ${result.aem.totalPlaceholders}`,
      `Responsive grids / parsys: ${result.aem.totalResponsiveGrids}`,
      `ClientLibs: ${result.aem.clientLibs?.totalClientLibs ?? 0}`,
      `Adobe Data Layer: ${result.aem.dataLayer?.hasAdobeDataLayer ? 'Yes' : 'No'}`,
      `/content URLs: ${result.aem.urls?.contentUrlsCount ?? 0}`,
      `DAM images: ${result.aem.damAssets?.damImagesCount ?? 0}`,
      `Authoring leakage markers: ${result.aem.authoringLeakage?.count ?? 0}`,
      '',
      'Metadata:',
      `Meta tags: ${result.metadata?.counts?.totalMetaTags ?? 0}`,
      `Open Graph tags: ${result.metadata?.counts?.openGraphTags ?? 0}`,
      `Twitter/X tags: ${result.metadata?.counts?.twitterTags ?? 0}`,
      `w-* metadata tags: ${result.metadata?.counts?.wTags ?? 0}`,
      `Missing OG tags: ${(result.metadata?.missingOgTags || []).join(', ') || 'None'}`,
      `Missing Twitter/X tags: ${(result.metadata?.missingTwitterTags || []).join(', ') || 'None'}`,
      `Missing w-* metadata: ${(result.metadata?.missingWMeta || []).join(', ') || 'None'}`,
      `Duplicate metadata keys: ${result.metadata?.counts?.duplicateKeys ?? 0}`,
      `Invalid structured data blocks: ${result.metadata?.counts?.invalidStructuredDataBlocks ?? 0}`,
      '',
      'SEO / UX:',
`Headings: ${result.summary.headings} | H1: ${result.summary.h1Count}`,
`Words: ${result.content.wordCount}`,
`Images: ${result.summary.images} | Missing alt: ${result.summary.issues.imagesWithoutAlt} | Decorative: ${result.summary.issues.decorativeImages}`,
`Links: ${result.summary.links} | External: ${result.summary.externalLinks}`,
`Inputs: ${result.summary.inputs} | Without label: ${result.summary.issues.inputsWithoutLabel}`,
'',
'Accessibility:',
`Accessibility issues: ${result.issueCounts?.byCategory?.Accessibility ?? 0}`,
`Images with alt attribute: ${result.accessibilityCoverage?.imagesWithAltAttribute ?? 0}/${result.accessibilityCoverage?.imagesTotal ?? 0}`,
`Inputs with accessible label: ${result.accessibilityCoverage?.inputsWithAccessibleLabel ?? 0}/${result.accessibilityCoverage?.inputsTotal ?? 0}`,
`Buttons with accessible name: ${result.accessibilityCoverage?.buttonsWithAccessibleName ?? 0}/${result.accessibilityCoverage?.buttonsTotal ?? 0}`,
`Links with accessible text: ${result.accessibilityCoverage?.linksWithAccessibleText ?? 0}/${result.accessibilityCoverage?.linksTotal ?? 0}`,
`Iframes with title: ${result.accessibilityCoverage?.iframesWithTitle ?? 0}/${result.accessibilityCoverage?.iframesTotal ?? 0}`,
`Main landmarks: ${result.accessibility?.mainLandmarks ?? 0}`,
`Skip links: ${result.accessibility?.skipLinksCount ?? 0}`,
`Inputs without label: ${result.summary?.issues?.inputsWithoutLabel ?? 0}`,
`Buttons without accessible name: ${result.accessibility?.buttonsWithoutTextCount ?? 0}`,
`Links without text: ${result.summary?.issues?.linksWithoutText ?? 0}`,
`Iframes without title: ${result.accessibility?.iframesWithoutTitleCount ?? 0}`,
`Positive tabindex: ${result.accessibility?.positiveTabindexCount ?? 0}`,
`Focusable inside aria-hidden: ${result.accessibility?.focusableInsideAriaHiddenCount ?? 0}`,
`Invalid aria-labelledby: ${result.accessibility?.invalidAriaLabelledbyCount ?? 0}`,
`Invalid aria-describedby: ${result.accessibility?.invalidAriaDescribedbyCount ?? 0}`,
`Invalid ARIA roles: ${result.accessibility?.invalidRolesCount ?? 0}`,
`Generic link text: ${result.accessibility?.genericLinksCount ?? 0}`,
`Suspicious image alt text: ${result.accessibility?.suspiciousAltImagesCount ?? 0}`,
'',
'Top issues:',
      topIssues || 'No major issues.'
    ].join('\n');
  };
  const makeCopilotPrompt = result => {
    const executiveSummary = makeExecutiveSummary(result);

    const compactResult = {
      tool: result.tool,
      page: {
        url: result.meta.url,
        analyzedAt: result.meta.analyzedAt,
        title: result.meta.title,
        lang: result.meta.lang,
        viewportSize: result.meta.viewportSize
      },
      score: {
       value: result.seo.score,
       status: result.seo.status,
       totalIssues: result.issues.length
      },
      publishReadiness: result.publishReadiness,
      aem: {
        isAemLikely: result.aem.mode.isAemLikely,
        isAuthorLikely: result.aem.mode.isAuthorLikely,
        isPublishLikely: result.aem.mode.isPublishLikely,
        isEditorHtml: result.aem.mode.isEditorHtml,
        isPreview: result.aem.mode.isPreview,
        isDisabled: result.aem.mode.isDisabled,
        hasEditorShell: result.aem.mode.hasEditorShell,
        hasAemRuntimeHints: result.aem.mode.hasAemRuntimeHints,
        totalComponents: result.aem.totalComponents,
        totalContainers: result.aem.totalContainers,
        totalPlaceholders: result.aem.totalPlaceholders,
        totalEmptyComponents: result.aem.totalEmptyComponents,
        totalDeepComponents: result.aem.totalDeepComponents,
        totalResponsiveGrids: result.aem.totalResponsiveGrids,
        totalCoreComponents: result.aem.totalCoreComponents,
        clientLibs: result.aem.clientLibs,
        dataLayer: result.aem.dataLayer,
        urls: result.aem.urls,
        authoringLeakage: result.aem.authoringLeakage,
        damAssets: result.aem.damAssets,
        mostUsedComponents: result.aem.mostUsedComponents.slice(0, CONFIG.maxCopilotExamples),
        samplePlaceholders: result.aem.placeholders.slice(0, CONFIG.maxCopilotExamples),
        sampleEmptyComponents: result.aem.emptyComponents.slice(0, CONFIG.maxCopilotExamples)
      },
      seo: {
        title: result.seo.title,
        description: result.seo.description,
        canonical: result.seo.canonical,
        canonicalRaw: result.seo.canonicalRaw,
        canonicalValid: result.seo.canonicalValid,
        canonicalMatchesCurrent: result.seo.canonicalMatchesCurrent,
        robots: result.seo.robots,
        noindex: result.seo.noindex,
        nofollow: result.seo.nofollow,
        viewport: result.seo.viewport,
        lang: result.seo.lang,
        urlLength: result.seo.urlLength,
        h1Count: result.seo.h1Count,
        h1Texts: result.seo.h1Texts,
        headingJumps: result.seo.headingJumps.slice(0, CONFIG.maxCopilotExamples),
        openGraphCount: result.seo.ogTags.length,
        twitterTagsCount: result.seo.twitterTags.length,
        hreflangCount: result.seo.hreflang.length,
        jsonLd: {
          total: result.seo.jsonLd.total,
          valid: result.seo.jsonLd.valid,
          invalid: result.seo.jsonLd.invalid,
          items: result.seo.jsonLd.items.slice(0, CONFIG.maxCopilotExamples)
        }
      },
      metadata: {
      counts: result.metadata?.counts,
      basic: result.metadata?.basic,
      missingOgTags: result.metadata?.missingOgTags,
      missingTwitterTags: result.metadata?.missingTwitterTags,
      missingWMeta: result.metadata?.missingWMeta,
      duplicateMetaKeys: result.metadata?.duplicateMetaKeys,
      significantDuplicateKeys: result.metadata?.significantDuplicateKeys,
      invalidMetadataImages: result.metadata?.invalidMetadataImages?.slice(0, CONFIG.maxCopilotExamples),
      metadataOriginalRenditions: result.metadata?.metadataOriginalRenditions?.slice(0, CONFIG.maxCopilotExamples),
      wMetadata: result.metadata?.wMetadata?.slice(0, CONFIG.maxCopilotExamples),
      openGraph: result.metadata?.openGraph?.slice(0, CONFIG.maxCopilotExamples),
      twitterCards: result.metadata?.twitterCards?.slice(0, CONFIG.maxCopilotExamples),
      structuredData: result.metadata?.structuredData?.slice(0, CONFIG.maxCopilotExamples)
      },
      content: {
        wordCount: result.content.wordCount,
        mainTextSamples: result.content.mainTexts.slice(0, 5),
        ctaCandidates: result.ctaCandidates.slice(0, CONFIG.maxCopilotExamples)
      },
      accessibility: {
        accessibilityIssuesCount: result.issueCounts?.byCategory?.Accessibility ?? 0,
        coverage: result.accessibilityCoverage,

  mainLandmarks: result.accessibility?.mainLandmarks ?? 0,
  skipLinksCount: result.accessibility?.skipLinksCount ?? 0,

  inputsWithoutLabelCount: result.summary?.issues?.inputsWithoutLabel ?? 0,
  buttonsWithoutTextCount: result.accessibility?.buttonsWithoutTextCount ?? 0,
  linksWithoutTextCount: result.summary?.issues?.linksWithoutText ?? 0,
  iframesWithoutTitleCount: result.accessibility?.iframesWithoutTitleCount ?? 0,
  positiveTabindexCount: result.accessibility?.positiveTabindexCount ?? 0,

  focusableInsideAriaHiddenCount: result.accessibility?.focusableInsideAriaHiddenCount ?? 0,
  invalidAriaLabelledbyCount: result.accessibility?.invalidAriaLabelledbyCount ?? 0,
  invalidAriaDescribedbyCount: result.accessibility?.invalidAriaDescribedbyCount ?? 0,
  invalidAriaReferenceCount:
    (result.accessibility?.invalidAriaLabelledbyCount ?? 0) +
    (result.accessibility?.invalidAriaDescribedbyCount ?? 0),
  invalidRolesCount: result.accessibility?.invalidRolesCount ?? 0,
  genericLinksCount: result.accessibility?.genericLinksCount ?? 0,
  suspiciousAltImagesCount: result.accessibility?.suspiciousAltImagesCount ?? 0,

  sampleInputsWithoutLabel: (result.inputSummary?.inputsWithoutLabel || []).slice(0, CONFIG.maxCopilotExamples),
  sampleButtonsWithoutText: (result.accessibility?.buttonsWithoutText || []).slice(0, CONFIG.maxCopilotExamples),
  sampleLinksWithoutText: (result.linkSummary?.linksWithoutText || []).slice(0, CONFIG.maxCopilotExamples),
  sampleIframesWithoutTitle: (result.accessibility?.iframesWithoutTitle || []).slice(0, CONFIG.maxCopilotExamples),
  samplePositiveTabindex: (result.accessibility?.positiveTabindex || []).slice(0, CONFIG.maxCopilotExamples),
  sampleFocusableInsideAriaHidden: (result.accessibility?.focusableInsideAriaHidden || []).slice(0, CONFIG.maxCopilotExamples),
  sampleInvalidAriaLabelledby: (result.accessibility?.invalidAriaLabelledby || []).slice(0, CONFIG.maxCopilotExamples),
  sampleInvalidAriaDescribedby: (result.accessibility?.invalidAriaDescribedby || []).slice(0, CONFIG.maxCopilotExamples),
  sampleInvalidRoles: (result.accessibility?.invalidRoles || []).slice(0, CONFIG.maxCopilotExamples),
  sampleGenericLinks: (result.accessibility?.genericLinks || []).slice(0, CONFIG.maxCopilotExamples),
  sampleSkipLinks: (result.accessibility?.skipLinks || []).slice(0, CONFIG.maxCopilotExamples),
  sampleSuspiciousAltImages: (result.accessibility?.suspiciousAltImages || []).slice(0, CONFIG.maxCopilotExamples)
},
media: {
  totalImages: result.mediaSummary.imagesTotal,
  imagesWithoutAltCount: result.summary.issues.imagesWithoutAlt,
  decorativeImagesCount: result.summary.issues.decorativeImages,
  largeImagesCount: result.summary.issues.largeImages,
  oversizedImagesCount: result.summary.issues.oversizedImages,
  imagesWithoutSrcsetCount: result.summary.issues.imagesWithoutSrcset,
  lazyImagesCount: result.mediaSummary.lazyImagesCount,
  lazyImagesInViewportCount: result.mediaSummary.lazyImagesInViewportCount,
  imagesWithoutDimensionsCount: result.mediaSummary.imagesWithoutDimensionsCount,
  suspiciousAltImagesCount: result.summary.issues.suspiciousAltImages,

  sampleImagesWithoutAlt: result.mediaSummary.imagesWithoutAlt.slice(0, CONFIG.maxCopilotExamples),
  sampleLargeImages: result.mediaSummary.largeImages.slice(0, CONFIG.maxCopilotExamples),
  sampleOversizedImages: result.mediaSummary.oversizedImages.slice(0, CONFIG.maxCopilotExamples),
  sampleLazyImagesInViewport: result.mediaSummary.lazyImagesInViewport.slice(0, CONFIG.maxCopilotExamples),
  sampleImagesWithoutDimensions: result.mediaSummary.imagesWithoutDimensions.slice(0, CONFIG.maxCopilotExamples),
  sampleSuspiciousAltImages: result.mediaSummary.suspiciousAltImages.slice(0, CONFIG.maxCopilotExamples)
},
      links: {
        total: result.linkSummary.total,
        internal: result.linkSummary.internal,
        external: result.linkSummary.external,
        externalHosts: result.linkSummary.externalHosts,
        unsafeBlankLinksCount: result.summary.issues.externalBlankWithoutRel,
        javascriptLinksCount: result.summary.issues.javascriptLinks,
        linksWithoutTextCount: result.summary.issues.linksWithoutText,
        sampleUnsafeBlankLinks: result.linkSummary.externalBlankWithoutRel.slice(0, CONFIG.maxCopilotExamples),
        sampleJavascriptLinks: result.linkSummary.javascriptLinks.slice(0, CONFIG.maxCopilotExamples),
        sampleLinksWithoutText: result.linkSummary.linksWithoutText.slice(0, CONFIG.maxCopilotExamples)
      },
      containers: {
        total: result.containerSummary.total,
        semantic: result.containerSummary.semantic,
        generic: result.containerSummary.generic,
        flex: result.containerSummary.flex,
        grid: result.containerSummary.grid,
        emptyCount: result.containerSummary.emptyCount,
        deepCount: result.containerSummary.deepCount,
        crowdedCount: result.containerSummary.crowdedCount,
        horizontalOverflowCount: result.containerSummary.horizontalOverflowCount,
        clickableDivsWithoutRoleCount: result.containerSummary.clickableDivsWithoutRoleCount,
        highZIndexCount: result.containerSummary.highZIndexCount,
        sampleHorizontalOverflow: result.containerSummary.horizontalOverflow.slice(0, CONFIG.maxCopilotExamples),
        sampleClickableDivsWithoutRole: result.containerSummary.clickableDivsWithoutRole.slice(0, CONFIG.maxCopilotExamples)
      },
      performance: result.performance,
      prioritizedIssues: result.issues.slice(0, CONFIG.maxCopilotIssues)
    };

    return redactSensitiveText([
      'Act as a senior consultant in technical SEO, web accessibility, frontend performance, Adobe Experience Manager AEM, and publish readiness governance.',
      '',
      'I will provide a technical report generated automatically from a web page.',
      '',
      'Objective:',
      'Analyze the report and produce a prioritized, actionable assessment for technical, content, SEO, accessibility, performance, and AEM stakeholders.',
      'Important rules:',
      '- Do not invent information.',
      '- Base your answer only on the data included in the report.',
      '- If there is not enough information to reach a conclusion, state that clearly.',
      '- Prioritize issues by real production impact.',
      '- Separate findings into critical, high, medium, and low priority.',
      '- Use clear language for both technical and non-technical audiences.',
      '- If something may be a false positive, call it out as a possible false positive.',
      '- Do not assume every finding is a defect; some findings may require manual validation.',
      '',
      'Please structure your answer as follows:',
      '',
      '1. Executive summary',
      '2. Overall page diagnosis',
      '3. Top 5 most important issues',
      '4. Recommendations for frontend development',
      '5. Recommendations for content authors / SEO',
      '6. AEM-specific recommendations',
      '7. Publish readiness assessment and risks if this page is published in production',
      '8. Quick wins',
      '9. Possible false positives',
      '10. Open questions or pending validations',
      '',
      'Additional context:',
      'This report was generated in the browser using JavaScript. Some metrics may depend on the visible page state, permissions, lazy loading, personalization, cookies, author/publish mode, A/B testing, or content loaded after the analysis.',
      '',
      '=== EXECUTIVE SUMMARY GENERATED BY THE TOOL ===',
      executiveSummary,
      '',
      '=== STRUCTURED REPORT TO ANALYZE ===',
      JSON.stringify(compactResult, null, 2)
    ].join('\n'));
  };
  const makeStaticHtmlReport = result => {
    const json = JSON.stringify(result, null, 2);
    const summary = makeExecutiveSummary(result);

    return `<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <title>AEM Page Health Check Report</title>
  <style>
    body {
      margin: 0;
      padding: 24px;
      background: #020617;
      color: #e5e7eb;
      font-family: system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
    }

    h1, h2 {
      color: #f8fafc;
    }

    .card {
      background: #0f172a;
      border: 1px solid #334155;
      border-radius: 14px;
      padding: 16px;
      margin-bottom: 16px;
    }

    pre {
      white-space: pre-wrap;
      word-break: break-word;
      background: #020617;
      border: 1px solid #334155;
      border-radius: 12px;
      padding: 14px;
      overflow: auto;
      color: #bfdbfe;
    }

    .score {
      font-size: 42px;
      font-weight: 900;
    }

    .good { color: #22c55e; }
    .warning { color: #f59e0b; }
    .bad { color: #ef4444; }
  </style>
</head>
<body>
  <h1>AEM Page Health Check Report</h1>

  <div class="card">
  <h2>Page Health Score</h2>
  <div class="score ${escapeHtml(result.seo.status)}">${escapeHtml(result.seo.score)}/100</div>
  <p>${escapeHtml(result.meta.url)}</p>
</div>

<div class="card">
  <h2>Publish Readiness</h2>
  <div class="score ${escapeHtml(result.publishReadiness?.badgeStatus || 'warning')}">
    ${escapeHtml(result.publishReadiness?.label || 'Not calculated')}
  </div>
  <p>${escapeHtml(result.publishReadiness?.description || '')}</p>
</div>

  <div class="card">
    <h2>Executive Summary</h2>
    <pre>${escapeHtml(summary)}</pre>
  </div>

  <div class="card">
    <h2>JSON</h2>
    <pre>${escapeHtml(json)}</pre>
  </div>
</body>
</html>`;
  };

  const resetState = () => {
    window[CONFIG.runningKey] = false;
    window[CONFIG.doneKey] = false;

    sessionStorage.removeItem(CONFIG.lockKey);
    sessionStorage.removeItem(`${CONFIG.lockKey}_time`);

    const panel = document.getElementById(CONFIG.panelId);
    if (panel) panel.remove();
  };

  const renderErrorPanel = error => {
    const existing = document.getElementById(CONFIG.panelId);
    if (existing) existing.remove();

    const panel = document.createElement('div');
    panel.id = CONFIG.panelId;

    panel.innerHTML = `
      <style>
        #${CONFIG.panelId} {
          position: fixed;
          inset: 20px;
          z-index: 2147483647;
          background: #111827;
          color: #fff;
          border: 1px solid #ef4444;
          border-radius: 14px;
          padding: 20px;
          font-family: system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
          overflow: auto;
        }

        #${CONFIG.panelId} button {
          background: #ef4444;
          color: #fff;
          border: 0;
          padding: 8px 12px;
          border-radius: 8px;
          cursor: pointer;
          font-weight: 700;
        }

        #${CONFIG.panelId} pre {
          white-space: pre-wrap;
          word-break: break-word;
          background: #020617;
          border: 1px solid #374151;
          padding: 12px;
          border-radius: 8px;
        }
      </style>

      <h2>Analysis Error</h2>
      <p>The script encountered an unexpected error.</p>
      <pre>${escapeHtml(error?.stack || error?.message || String(error))}</pre>
      <button type="button" data-pa-action="close">Close</button>
    `;

    document.documentElement.appendChild(panel);

    panel.querySelector('[data-pa-action="close"]').addEventListener('click', () => {
      panel.remove();
    });
  };

  function renderPanel(result) {
    const existing = document.getElementById(CONFIG.panelId);
    if (existing) existing.remove();

    const json = JSON.stringify(result, null, 2);
    const executiveSummary = makeExecutiveSummary(result);

    const panel = document.createElement('div');
    panel.id = CONFIG.panelId;

    panel.innerHTML = `
      <style>
        #${CONFIG.panelId} {
          position: fixed;
          inset: 12px;
          z-index: 2147483647;
          background: #020617;
          color: #e5e7eb;
          border: 1px solid #334155;
          border-radius: 18px;
          box-shadow: 0 30px 120px rgba(0, 0, 0, 0.65);
          font-family: Inter, system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
          overflow: hidden;
          display: flex;
          flex-direction: column;
        }
         
          #${CONFIG.panelId}.pa-minimized {
          inset: auto 16px 16px auto;
          width: min(360px, calc(100vw - 32px));
          height: auto;
          max-height: 64px;
          overflow: hidden;
          border-radius: 14px;
        }

          #${CONFIG.panelId}.pa-minimized .pa-body,
          #${CONFIG.panelId}.pa-minimized .pa-tabs {
          display: none;

        }

          #${CONFIG.panelId}.pa-minimized .pa-url {
          display: none;
        }

          #${CONFIG.panelId}.pa-minimized .pa-header {
          padding: 10px 12px;
          align-items: center;
          min-height: 0;
        }

          #${CONFIG.panelId}.pa-minimized .pa-title {
          font-size: 14px;
          line-height: 1.2;
          margin: 0;
          white-space: nowrap;
          overflow: hidden;
          text-overflow: ellipsis;
        }

          #${CONFIG.panelId}.pa-minimized .pa-actions {
          flex-wrap: nowrap;
          gap: 6px;
          align-items: center;
        }

        #${CONFIG.panelId}.pa-minimized .pa-actions button:not([data-pa-action="minimize"]):not([data-pa-action="close"]) {
          display: none;
        }

        #${CONFIG.panelId}.pa-minimized button {
          padding: 6px 9px;
          font-size: 11px;
          border-radius: 8px;
          white-space: nowrap;
        }

        #${CONFIG.panelId} * {
          box-sizing: border-box;
        }

        #${CONFIG.panelId} .pa-header {
          display: flex;
          align-items: flex-start;
          justify-content: space-between;
          gap: 12px;
          padding: 14px 16px;
          background: #0f172a;
          border-bottom: 1px solid #334155;
          flex-shrink: 0;
        }

        #${CONFIG.panelId} .pa-title {
          margin: 0;
          font-size: 18px;
          color: #f8fafc;
        }

        #${CONFIG.panelId} .pa-url {
          margin: 6px 0 0;
          color: #94a3b8;
          font-size: 12px;
          word-break: break-all;
        }

        #${CONFIG.panelId} .pa-actions {
          display: flex;
          gap: 8px;
          flex-wrap: wrap;
          justify-content: flex-end;
        }

        #${CONFIG.panelId} button {
          border: 0;
          border-radius: 10px;
          padding: 8px 11px;
          font-weight: 700;
          cursor: pointer;
          background: #38bdf8;
          color: #020617;
          font-size: 12px;
        }

        #${CONFIG.panelId} button.pa-secondary {
          background: #1e293b;
          color: #e5e7eb;
          border: 1px solid #475569;
        }
         #${CONFIG.panelId} button[data-pa-action="copy-copilot"] {
          background: #a855f7;
          color: #fff;
        }

        #${CONFIG.panelId} button[data-pa-action="open-copilot"] {
          background: #2563eb;
          color: #fff;
          border-color: #60a5fa;
        }

        #${CONFIG.panelId} button[data-pa-action="download-copilot"] {
          background: #312e81;
          color: #e0e7ff;
          border-color: #6366f1;
        }

        #${CONFIG.panelId} .pa-warning-note {
          margin-top: 10px;
          padding: 10px 12px;
          border-radius: 10px;
          background: rgba(168, 85, 247, 0.12);
          border: 1px solid rgba(168, 85, 247, 0.35);
          color: #ddd6fe;
          font-size: 12px;
          line-height: 1.45;
        }

        #${CONFIG.panelId} .pa-tabs {
          display: flex;
          gap: 8px;
          overflow-x: auto;
          padding: 10px 18px;
          background: #020617;
          border-bottom: 1px solid #334155;
          flex-shrink: 0;
        }

        #${CONFIG.panelId} .pa-tab-btn {
          background: #1e293b;
          color: #cbd5e1;
          border: 1px solid #334155;
          white-space: nowrap;
        }

        #${CONFIG.panelId} .pa-tab-btn.active {
          background: #38bdf8;
          color: #020617;
        }

        #${CONFIG.panelId} .pa-body {
          flex: 1;
          min-height: 0;
          overflow: auto;
          padding: 18px;
        }

        #${CONFIG.panelId} .pa-tab {
          display: none;
        }

        #${CONFIG.panelId} .pa-tab.active {
          display: block;
        }

        #${CONFIG.panelId} .pa-grid {
          display: grid;
          grid-template-columns: repeat(12, 1fr);
          gap: 14px;
        }

        #${CONFIG.panelId} .pa-card {
          background: #0f172a;
          border: 1px solid #334155;
          border-radius: 14px;
          padding: 16px;
        }

        #${CONFIG.panelId} .pa-span-12 { grid-column: span 12; }
        #${CONFIG.panelId} .pa-span-8 { grid-column: span 8; }
        #${CONFIG.panelId} .pa-span-6 { grid-column: span 6; }
        #${CONFIG.panelId} .pa-span-4 { grid-column: span 4; }
        #${CONFIG.panelId} .pa-span-3 { grid-column: span 3; }

@media (max-width: 900px) {
  #${CONFIG.panelId} {
    inset: 6px;
    border-radius: 12px;
  }

  #${CONFIG.panelId} .pa-body {
    flex: 1;
    min-height: 0;
    padding: 12px;
  }

  #${CONFIG.panelId} .pa-header {
    flex-direction: column;
    padding: 12px;
  }

  #${CONFIG.panelId} .pa-actions {
    justify-content: flex-start;
  }

  #${CONFIG.panelId} .pa-tabs {
    padding: 8px 12px;
  }

  #${CONFIG.panelId} .pa-span-8,
  #${CONFIG.panelId} .pa-span-6,
  #${CONFIG.panelId} .pa-span-4,
  #${CONFIG.panelId} .pa-span-3 {
    grid-column: span 12;
  }

  #${CONFIG.panelId} .pa-kv div {
    grid-template-columns: 1fr;
    gap: 3px;
  }

  #${CONFIG.panelId} table {
    min-width: 680px;
  }
}

        #${CONFIG.panelId} h2 {
          margin: 0 0 12px;
          font-size: 16px;
          color: #f8fafc;
        }

        #${CONFIG.panelId} .pa-muted {
          color: #94a3b8;
          margin: 0;
        }

        #${CONFIG.panelId} .pa-score-row {
          display: flex;
          align-items: center;
          gap: 14px;
        }

        #${CONFIG.panelId} .pa-score {
          width: 76px;
          height: 76px;
          border-radius: 999px;
          display: grid;
          place-items: center;
          font-size: 26px;
          font-weight: 900;
          border: 4px solid currentColor;
        }

        #${CONFIG.panelId} .pa-score.good { color: #22c55e; }
        #${CONFIG.panelId} .pa-score.warning { color: #f59e0b; }
        #${CONFIG.panelId} .pa-score.bad { color: #ef4444; }

        #${CONFIG.panelId} .pa-metric {
          background: #1e293b;
          border: 1px solid #334155;
          border-radius: 14px;
          padding: 14px;
        }

        #${CONFIG.panelId} .pa-metric-value {
          font-size: 26px;
          font-weight: 900;
          color: #f8fafc;
        }

        #${CONFIG.panelId} .pa-metric-label {
          color: #94a3b8;
          font-size: 12px;
          margin-top: 4px;
        }

        #${CONFIG.panelId} .pa-badge {
          display: inline-flex;
          padding: 4px 9px;
          border-radius: 999px;
          font-size: 11px;
          font-weight: 800;
          border: 1px solid transparent;
          margin-right: 8px;
        }

        #${CONFIG.panelId} .pa-badge.good {
          color: #22c55e;
          background: rgba(34, 197, 94, 0.12);
          border-color: rgba(34, 197, 94, 0.35);
        }

        #${CONFIG.panelId} .pa-badge.warning,
        #${CONFIG.panelId} .pa-badge.medium {
          color: #f59e0b;
          background: rgba(245, 158, 11, 0.12);
          border-color: rgba(245, 158, 11, 0.35);
        }

        #${CONFIG.panelId} .pa-badge.bad,
        #${CONFIG.panelId} .pa-badge.high,
        #${CONFIG.panelId} .pa-badge.critical {
          color: #ef4444;
          background: rgba(239, 68, 68, 0.12);
          border-color: rgba(239, 68, 68, 0.35);
        }

        #${CONFIG.panelId} .pa-badge.neutral,
        #${CONFIG.panelId} .pa-badge.low,
        #${CONFIG.panelId} .pa-badge.info {
          color: #cbd5e1;
          background: rgba(100, 116, 139, 0.12);
          border-color: rgba(100, 116, 139, 0.35);
        }

        #${CONFIG.panelId} .pa-kv {
          display: grid;
          gap: 8px;
        }

        #${CONFIG.panelId} .pa-kv div {
          display: grid;
          grid-template-columns: 190px 1fr;
          gap: 12px;
          padding-bottom: 8px;
          border-bottom: 1px solid #334155;
        }

        #${CONFIG.panelId} .pa-kv strong {
          color: #f8fafc;
        }

        #${CONFIG.panelId} .pa-kv span {
          color: #cbd5e1;
          word-break: break-word;
        }

        #${CONFIG.panelId} .pa-table-wrap {
          overflow: auto;
          border: 1px solid #334155;
          border-radius: 10px;
          max-height: 460px;
        }

        #${CONFIG.panelId} table {
          width: 100%;
          min-width: 760px;
          border-collapse: collapse;
          font-size: 12px;
        }

        #${CONFIG.panelId} th,
        #${CONFIG.panelId} td {
          padding: 9px 10px;
          border-bottom: 1px solid #334155;
          text-align: left;
          vertical-align: top;
        }

        #${CONFIG.panelId} th {
          position: sticky;
          top: 0;
          background: #020617;
          color: #f8fafc;
        }

        #${CONFIG.panelId} td {
          color: #d1d5db;
          word-break: break-word;
        }

        #${CONFIG.panelId} .pa-issues {
          list-style: none;
          padding: 0;
          margin: 0;
          display: grid;
          gap: 10px;
        }

        #${CONFIG.panelId} .pa-issues li {
          background: #1e293b;
          border: 1px solid #334155;
          border-radius: 12px;
          padding: 12px;
        }

        #${CONFIG.panelId} .pa-issues li.critical,
        #${CONFIG.panelId} .pa-issues li.high,
        #${CONFIG.panelId} .pa-issues li.bad {
          border-color: rgba(239, 68, 68, 0.6);
        }

        #${CONFIG.panelId} .pa-issues li.medium,
        #${CONFIG.panelId} .pa-issues li.warning {
          border-color: rgba(245, 158, 11, 0.6);
        }

        #${CONFIG.panelId} .pa-issues li.low,
        #${CONFIG.panelId} .pa-issues li.info {
          border-color: rgba(100, 116, 139, 0.6);
        }

        #${CONFIG.panelId} .pa-issues strong {
          color: #f8fafc;
        }

        #${CONFIG.panelId} .pa-issues p {
          margin: 7px 0 0;
          color: #94a3b8;
        }

        #${CONFIG.panelId} .pa-issues small {
          display: block;
          margin-top: 6px;
          color: #64748b;
        }
        #${CONFIG.panelId} .pa-badge.ready {
           color: #22c55e;
           background: rgba(34, 197, 94, 0.12);
           border-color: rgba(34, 197, 94, 0.35);
        }

        #${CONFIG.panelId} .pa-badge.review {
           color: #f59e0b;
           background: rgba(245, 158, 11, 0.12);
           border-color: rgba(245, 158, 11, 0.35);
        }

         #${CONFIG.panelId} .pa-badge.not-ready {
           color: #ef4444;
           background: rgba(239, 68, 68, 0.12);
          border-color: rgba(239, 68, 68, 0.35);
        }

        #${CONFIG.panelId} pre {
          white-space: pre-wrap;
          word-break: break-word;
          background: #020617;
          border: 1px solid #334155;
          border-radius: 12px;
          padding: 14px;
          max-height: 520px;
          overflow: auto;
          color: #bfdbfe;
          font-size: 12px;
        }
      </style>

      <div class="pa-header">
        <div>
          <h1 class="pa-title">AEM Page Health Check</h1>
          <p class="pa-url">
           ${escapeHtml(result.meta.url)}
          <br>
           Analyzed: ${escapeHtml(result.meta.analyzedAt)}
          </p>
        </div>

      <div class="pa-actions">
        <button type="button" data-pa-action="summary">Copy summary</button>
        <button type="button" data-pa-action="copy-copilot">Copy Copilot prompt</button>
        <button type="button" data-pa-action="open-copilot" class="pa-secondary">Open Copilot</button>
        <button type="button" data-pa-action="download-copilot" class="pa-secondary">Copilot TXT</button>
        <button type="button" data-pa-action="copy-json" class="pa-secondary">Copy JSON</button>
        <button type="button" data-pa-action="download-json" class="pa-secondary">JSON</button>
        <button type="button" data-pa-action="download-html" class="pa-secondary">HTML</button>
        <button type="button" data-pa-action="minimize" class="pa-secondary">Minimize</button>
        <button type="button" data-pa-action="rerun" class="pa-secondary">Re-run</button>
        <button type="button" data-pa-action="close" class="pa-secondary">Close</button>
      </div>
      </div>

      <div class="pa-tabs">
        <button class="pa-tab-btn active" data-pa-tab-target="summary">Summary</button>
        <button class="pa-tab-btn" data-pa-tab-target="aem">AEM</button>
        <button class="pa-tab-btn" data-pa-tab-target="containers">Containers</button>
        <button class="pa-tab-btn" data-pa-tab-target="seo">SEO</button>
        <button class="pa-tab-btn" data-pa-tab-target="metadata">Metadata</button>
        <button class="pa-tab-btn" data-pa-tab-target="accessibility">Accessibility</button>
        <button class="pa-tab-btn" data-pa-tab-target="media">Images</button>
        <button class="pa-tab-btn" data-pa-tab-target="links">Links</button>
        <button class="pa-tab-btn" data-pa-tab-target="forms">Forms</button>
        <button class="pa-tab-btn" data-pa-tab-target="performance">Performance</button>
        <button class="pa-tab-btn" data-pa-tab-target="json">JSON</button>
      </div>

      <div class="pa-body">
        <section class="pa-tab active" data-pa-tab="summary">
          <div class="pa-grid">
            <section class="pa-card pa-span-4">
  <h2>Page Health Score</h2>
  <div class="pa-score-row">
    <div class="pa-score ${escapeHtml(result.seo.status)}">${escapeHtml(result.seo.score)}</div>
    <div>
      ${renderBadge(result.seo.status.toUpperCase(), result.seo.status)}
      <p class="pa-muted" style="margin-top:8px;">Estimated technical audit.</p>
    </div>
  </div>
</section>

<section class="pa-card pa-span-4">
  <h2>Publish Readiness</h2>
  <div class="pa-score-row">
    <div>
      ${renderBadge(result.publishReadiness?.label || 'Not calculated', result.publishReadiness?.badgeStatus || 'warning')}
      <p class="pa-muted" style="margin-top:8px;">
        ${escapeHtml(result.publishReadiness?.description || '')}
      </p>
      <p class="pa-muted" style="margin-top:8px;">
        Blocking: ${escapeHtml(result.publishReadiness?.blocking ?? 0)} |
        Critical: ${escapeHtml(result.publishReadiness?.critical ?? 0)} |
        High: ${escapeHtml(result.publishReadiness?.high ?? 0)} |
        Medium: ${escapeHtml(result.publishReadiness?.medium ?? 0)}
      </p>
    </div>
  </div>
</section>

<section class="pa-card pa-span-4">
  <h2>AEM Mode</h2>
  <div class="pa-kv">
    <div><strong>AEM</strong><span>${result.aem.mode.isAemLikely ? 'Yes' : 'No'}</span></div>
    <div><strong>Author</strong><span>${result.aem.mode.isAuthorLikely ? 'Yes' : 'No'}</span></div>
    <div><strong>Publish</strong><span>${result.aem.mode.isPublishLikely ? 'Yes' : 'No'}</span></div>
  </div>
</section>

<section class="pa-card pa-span-12">
   <h2>Executive Summary</h2>
            <pre>${escapeHtml(executiveSummary)}</pre>
            <div class="pa-warning-note">
             Copilot tip: use "Copy Copilot prompt" or "Open Copilot" to request an executive analysis with actionable recommendations.
             Before pasting the content into Copilot, review whether the report contains internal URLs, sensitive data, or confidential information.
              </div>
            </section>

              ${[
  ['Issues', result.issues.length],
  ['Blocking', result.issueCounts?.blocking ?? 0],
  ['Critical', result.issueCounts?.bySeverity?.critical ?? 0],
  ['High', result.issueCounts?.bySeverity?.high ?? 0],
  ['Medium', result.issueCounts?.bySeverity?.medium ?? 0],
  ['Low', result.issueCounts?.bySeverity?.low ?? 0],

  ['Accessibility Issues', result.issueCounts?.byCategory?.Accessibility ?? 0],
  ['Images w/ Alt', `${result.accessibilityCoverage?.imagesWithAltAttribute ?? 0}/${result.accessibilityCoverage?.imagesTotal ?? 0}`],
  ['Inputs w/ Label', `${result.accessibilityCoverage?.inputsWithAccessibleLabel ?? 0}/${result.accessibilityCoverage?.inputsTotal ?? 0}`],
  ['Buttons w/ Name', `${result.accessibilityCoverage?.buttonsWithAccessibleName ?? 0}/${result.accessibilityCoverage?.buttonsTotal ?? 0}`],
  ['Links w/ Text', `${result.accessibilityCoverage?.linksWithAccessibleText ?? 0}/${result.accessibilityCoverage?.linksTotal ?? 0}`],
  ['Iframes w/ Title', `${result.accessibilityCoverage?.iframesWithTitle ?? 0}/${result.accessibilityCoverage?.iframesTotal ?? 0}`],
  ['Inputs w/o Label', result.summary?.issues?.inputsWithoutLabel ?? 0],
  ['Buttons w/o Name', result.accessibility?.buttonsWithoutTextCount ?? 0],
  ['Links w/o Text', result.summary?.issues?.linksWithoutText ?? 0],
  ['ARIA Ref Errors',
    (result.accessibility?.invalidAriaLabelledbyCount ?? 0) +
    (result.accessibility?.invalidAriaDescribedbyCount ?? 0)
  ],
  ['Invalid ARIA Roles', result.accessibility?.invalidRolesCount ?? 0],
  ['Focusable Hidden', result.accessibility?.focusableInsideAriaHiddenCount ?? 0],
  ['Generic Links', result.accessibility?.genericLinksCount ?? 0],
  ['Suspicious Alt', result.accessibility?.suspiciousAltImagesCount ?? 0],
  ['Skip Links', result.accessibility?.skipLinksCount ?? 0],

  ['Metadata Issues', result.issueCounts?.byCategory?.Metadata ?? 0],
  ['AEM Issues', result.issueCounts?.byCategory?.AEM ?? 0],
  ['Performance Issues', result.issueCounts?.byCategory?.Performance ?? 0],
  ['AEM Components', result.aem.totalComponents],
  ['ClientLibs', result.aem.clientLibs?.totalClientLibs ?? 0],
  ['Data Layer', result.aem.dataLayer?.hasAdobeDataLayer ? 'Yes' : 'No'],
  ['Placeholders', result.aem.totalPlaceholders],
  ['/content Pages', result.aem.urls?.contentPageUrlsCount ?? 0],
  ['/content DAM', result.aem.urls?.damUrlsCount ?? 0],
  ['DAM Images', result.aem.damAssets?.damImagesCount ?? 0],
  ['Images', result.summary.images],
  ['Links', result.summary.links]
].map(([label, value]) => `
              <section class="pa-metric pa-span-3">
                <div class="pa-metric-value">${escapeHtml(value)}</div>
                <div class="pa-metric-label">${escapeHtml(label)}</div>
              </section>
            `).join('')}

            <section class="pa-card pa-span-12">
              <h2>Prioritized Issues</h2>
              ${renderIssues(result.issues)}
            </section>
          </div>
        </section>

        <section class="pa-tab" data-pa-tab="aem">
          <div class="pa-grid">
            <section class="pa-card pa-span-12">
              <h2>AEM Detection</h2>
              <div class="pa-kv">
                <div><strong>Likely AEM</strong><span>${result.aem.mode.isAemLikely ? 'Yes' : 'No'}</span></div>
                <div><strong>Likely Author</strong><span>${result.aem.mode.isAuthorLikely ? 'Yes' : 'No'}</span></div>
                <div><strong>Likely Publish</strong><span>${result.aem.mode.isPublishLikely ? 'Yes' : 'No'}</span></div>
                <div><strong>Editor HTML</strong><span>${result.aem.mode.isEditorHtml ? 'Yes' : 'No'}</span></div>
                <div><strong>Preview mode</strong><span>${result.aem.mode.isPreview ? 'Yes' : 'No'}</span></div>
                <div><strong>WCM disabled</strong><span>${result.aem.mode.isDisabled ? 'Yes' : 'No'}</span></div>
                <div><strong>Editor shell detected</strong><span>${result.aem.mode.hasEditorShell ? 'Yes' : 'No'}</span></div>
                <div><strong>AEM runtime hints</strong><span>${result.aem.mode.hasAemRuntimeHints ? 'Yes' : 'No'}</span></div>
              </div>
            </section>

              ${[
              ['Components', result.aem.totalComponents],
              ['Containers', result.aem.totalContainers],
              ['Placeholders', result.aem.totalPlaceholders],
              ['Empty Components', result.aem.totalEmptyComponents],
              ['Responsive Grids', result.aem.totalResponsiveGrids],
              ['Core Components', result.aem.totalCoreComponents],
              ['ClientLibs', result.aem.clientLibs?.totalClientLibs ?? 0],
              ['Data Layer', result.aem.dataLayer?.hasAdobeDataLayer ? 'Yes' : 'No'],
              ['/content URLs', result.aem.urls?.contentUrlsCount ?? 0],
              ['DAM Images', result.aem.damAssets?.damImagesCount ?? 0],
              ['Authoring Leakage', result.aem.authoringLeakage?.count ?? 0],
              ['Component Types', result.aem.mostUsedComponents.length]
            ].map(([label, value]) => `
              <section class="pa-metric pa-span-3">
                <div class="pa-metric-value">${escapeHtml(value)}</div>
                <div class="pa-metric-label">${escapeHtml(label)}</div>
              </section>
            `).join('')}

            <section class="pa-card pa-span-6">
              <h2>Most Used Components</h2>
              ${renderTable(result.aem.mostUsedComponents, [
                { label: 'Type', value: 'type' },
                { label: 'Count', value: 'count' }
              ])}
            </section>
               <section class="pa-card pa-span-6">
              <h2>AEM ClientLib Health</h2>
              <div class="pa-kv">
                <div><strong>Total resources</strong><span>${result.aem.clientLibs?.totalResources ?? 0}</span></div>
                <div><strong>Total ClientLibs</strong><span>${result.aem.clientLibs?.totalClientLibs ?? 0}</span></div>
                <div><strong>App ClientLibs</strong><span>${result.aem.clientLibs?.appClientLibsCount ?? 0}</span></div>
                <div><strong>Legacy /etc/designs</strong><span>${result.aem.clientLibs?.legacyDesignClientLibsCount ?? 0}</span></div>
                <div><strong>/libs exposed</strong><span>${result.aem.clientLibs?.libsExposedCount ?? 0}</span></div>
              </div>
            </section>
                 <section class="pa-card pa-span-6">
              <h2>AEM ClientLibs</h2>
              ${renderTable(result.aem.clientLibs?.items || [], [
                { label: 'Type', value: 'type' },
                { label: 'URL', value: 'url' }
              ])}
            </section>

            <section class="pa-card pa-span-6">
              <h2>AEM /content URLs</h2>
              ${renderTable((result.aem.urls?.contentUrls || []).map(url => ({ url })), [
                { label: 'URL', value: 'url' }
              ])}
            </section>
             <section class="pa-card pa-span-6">
              <h2>AEM /content Page URLs</h2>
              ${renderTable((result.aem.urls?.contentPageUrls || []).map(url => ({ url })), [
                { label: 'URL', value: 'url' }
              ])}
            </section>

            <section class="pa-card pa-span-6">
              <h2>AEM DAM Images Using Local Asset URLs</h2>
              ${renderTable(result.aem.damAssets?.damImagesWithoutDynamicMedia || [], [
                { label: 'Src', value: 'src' },
                { label: 'Natural', value: row => `${row.naturalWidth || '-'} x ${row.naturalHeight || '-'}` },
                { label: 'Rendered', value: row => `${row.renderedWidth || '-'} x ${row.renderedHeight || '-'}` }
              ])}
            </section>

            <section class="pa-card pa-span-6">
              <h2>Potential Authoring Leakage</h2>
              ${renderTable(result.aem.authoringLeakage?.items || [], [
                { label: 'Selector', value: 'selector' },
                { label: 'Tag', value: 'tag' },
                { label: 'Classes', value: 'classes' },
                { label: 'In viewport', value: row => row.inViewport ? 'Yes' : 'No' }
              ])}
            </section>

            <section class="pa-card pa-span-6">
              <h2>Adobe Client Data Layer</h2>
              <div class="pa-kv">
                <div><strong>Detected</strong><span>${result.aem.dataLayer?.hasAdobeDataLayer ? 'Yes' : 'No'}</span></div>
                <div><strong>Data layer size</strong><span>${result.aem.dataLayer?.dataLayerSize ?? 0}</span></div>
                <div><strong>Component events</strong><span>${result.aem.dataLayer?.componentEventCount ?? 0}</span></div>
              </div>
            </section>

            <section class="pa-card pa-span-6">
              <h2>AEM URL Signals</h2>
              <div class="pa-kv">
                <div><strong>URLs checked</strong><span>${result.aem.urls?.totalUrlsChecked ?? 0}</span></div>
                <div><strong>/content URLs</strong><span>${result.aem.urls?.contentUrlsCount ?? 0}</span></div>
                <div><strong>/content page URLs</strong><span>${result.aem.urls?.contentPageUrlsCount ?? 0}</span></div>
                <div><strong>/content/dam URLs</strong><span>${result.aem.urls?.damUrlsCount ?? 0}</span></div>
                <div><strong>Experience Fragment URLs</strong><span>${result.aem.urls?.experienceFragmentUrlsCount ?? 0}</span></div>
                <div><strong>wcmmode URLs</strong><span>${result.aem.urls?.queryWcmModeUrlsCount ?? 0}</span></div>
              </div>
            </section>

            <section class="pa-card pa-span-6">
              <h2>AEM Placeholders</h2>
              ${renderTable(result.aem.placeholders, [
                { label: 'Selector', value: 'selector' },
                { label: 'Type', value: 'type' },
                { label: 'Path', value: 'path' },
                { label: 'In viewport', value: row => row.inViewport ? 'Yes' : 'No' }
              ])}
            </section>

            <section class="pa-card pa-span-6">
              <h2>Empty AEM Components</h2>
              ${renderTable(result.aem.emptyComponents, [
                { label: 'Selector', value: 'selector' },
                { label: 'Type', value: 'type' },
                { label: 'Path', value: 'path' },
                { label: 'Depth', value: 'depth' }
              ])}
            </section>

            <section class="pa-card pa-span-6">
              <h2>Responsive Grid / Parsys</h2>
              ${renderTable(result.aem.responsiveGrids, [
                { label: 'Selector', value: 'selector' },
                { label: 'Type', value: 'type' },
                { label: 'Visible children', value: 'visibleChildCount' },
                { label: 'Depth', value: 'depth' }
              ])}
            </section>

            <section class="pa-card pa-span-12">
              <h2>AEM Component Sample</h2>
              ${renderTable(result.aem.components, [
                { label: 'Selector', value: 'selector' },
                { label: 'Type', value: 'type' },
                { label: 'Resource Type', value: 'resourceType' },
                { label: 'Path', value: 'path' },
                { label: 'Children', value: 'visibleChildCount' },
                { label: 'Text', value: 'textPreview' }
              ])}
            </section>
          </div>
        </section>

        <section class="pa-tab" data-pa-tab="containers">
          <div class="pa-grid">
            ${[
              ['Containers', result.containerSummary.total],
              ['Semantic', result.containerSummary.semantic],
              ['Generic divs', result.containerSummary.generic],
              ['Flex', result.containerSummary.flex],
              ['Grid', result.containerSummary.grid],
              ['Empty', result.containerSummary.emptyCount],
              ['Horizontal Overflow', result.containerSummary.horizontalOverflowCount],
              ['Clickable Divs', result.containerSummary.clickableDivsWithoutRoleCount]
            ].map(([label, value]) => `
              <section class="pa-metric pa-span-3">
                <div class="pa-metric-value">${escapeHtml(value)}</div>
                <div class="pa-metric-label">${escapeHtml(label)}</div>
              </section>
            `).join('')}

            <section class="pa-card pa-span-6">
              <h2>Horizontal Overflow Containers</h2>
              ${renderTable(result.containerSummary.horizontalOverflow, [
                { label: 'Selector', value: 'selector' },
                { label: 'Type', value: 'type' },
                { label: 'Size', value: row => `${row.width} x ${row.height}` },
                { label: 'Delta', value: row => `${row.overflowDelta || 0}px` },
                { label: 'Overflow', value: row => `${row.overflowX} / ${row.overflowY}` }
              ])}
            </section>

            <section class="pa-card pa-span-6">
              <h2>Clickable Divs Without Role</h2>
              ${renderTable(result.containerSummary.clickableDivsWithoutRole, [
                { label: 'Selector', value: 'selector' },
                { label: 'Text', value: 'textPreview' },
                { label: 'Type', value: 'type' }
              ])}
            </section>

            <section class="pa-card pa-span-6">
              <h2>Deep Containers</h2>
              ${renderTable(result.containerSummary.deep, [
                { label: 'Selector', value: 'selector' },
                { label: 'Depth', value: 'depth' },
                { label: 'Type', value: 'type' },
                { label: 'Text', value: 'textPreview' }
              ])}
            </section>

            <section class="pa-card pa-span-6">
              <h2>Empty Containers</h2>
              ${renderTable(result.containerSummary.empty, [
                { label: 'Selector', value: 'selector' },
                { label: 'Type', value: 'type' },
                { label: 'Size', value: row => `${row.width} x ${row.height}` },
                { label: 'In viewport', value: row => row.inViewport ? 'Yes' : 'No' }
              ])}
            </section>

            <section class="pa-card pa-span-12">
              <h2>Container Sample</h2>
              ${renderTable(result.containerSummary.sample, [
                { label: 'Selector', value: 'selector' },
                { label: 'Type', value: 'type' },
                { label: 'Display', value: 'display' },
                { label: 'Position', value: 'position' },
                { label: 'Children', value: 'visibleChildCount' },
                { label: 'Depth', value: 'depth' },
                { label: 'Text', value: 'textPreview' }
              ])}
            </section>
          </div>
        </section>

        <section class="pa-tab" data-pa-tab="seo">
          <div class="pa-grid">
            <section class="pa-card pa-span-12">
              <h2>SEO Overview</h2>
              <div class="pa-kv">
                <div><strong>Title</strong><span>${escapeHtml(result.seo.title.value || 'Not found')} (${result.seo.title.length})</span></div>
                <div><strong>Description</strong><span>${escapeHtml(result.seo.description.value || 'Not found')} (${result.seo.description.length})</span></div>
                <div><strong>Canonical</strong><span>${escapeHtml(result.seo.canonical || 'Not found')}</span></div>
                <div><strong>Canonical valid</strong><span>${result.seo.canonicalValid ? 'Yes' : 'No / not found'}</span></div>
                <div><strong>Canonical matches current</strong><span>${result.seo.canonicalMatchesCurrent ? 'Yes' : 'No / not found'}</span></div>
                <div><strong>Robots</strong><span>${escapeHtml(result.seo.robots || 'Not found')}</span></div>
                <div><strong>Noindex</strong><span>${result.seo.noindex ? 'Yes' : 'No'}</span></div>
                <div><strong>Nofollow</strong><span>${result.seo.nofollow ? 'Yes' : 'No'}</span></div>
                <div><strong>Viewport</strong><span>${escapeHtml(result.seo.viewport || 'Not found')}</span></div>
                <div><strong>Language</strong><span>${escapeHtml(result.seo.lang || 'Not defined')}</span></div>
                <div><strong>URL length</strong><span>${result.seo.urlLength}</span></div>
              </div>
            </section>

            <section class="pa-card pa-span-6">
              <h2>Headings</h2>
              ${renderTable(result.headingOutline, [
                { label: 'Level', value: row => `H${row.level}` },
                { label: 'Text', value: 'text' },
                { label: 'In viewport', value: row => row.inViewport ? 'Yes' : 'No' }
              ])}
            </section>

            <section class="pa-card pa-span-6">
              <h2>Heading Jumps</h2>
              ${renderTable(result.seo.headingJumps, [
                { label: 'From', value: row => `H${row.from}` },
                { label: 'To', value: row => `H${row.to}` },
                { label: 'Text', value: 'text' }
              ])}
            </section>

            <section class="pa-card pa-span-6">
              <h2>Open Graph</h2>
              ${renderTable(result.seo.ogTags, [
                { label: 'Property', value: 'key' },
                { label: 'Content', value: 'content' }
              ])}
            </section>

            <section class="pa-card pa-span-6">
              <h2>JSON-LD</h2>
              ${renderTable(result.seo.jsonLd.items, [
                { label: 'Index', value: 'index' },
                { label: 'Valid', value: row => row.valid ? 'Yes' : 'No' },
                { label: 'Type', value: 'type' },
                { label: 'Preview', value: 'preview' }
              ])}
            </section>
          </div>
                </section>

        <section class="pa-tab" data-pa-tab="metadata">
          <div class="pa-grid">
            <section class="pa-card pa-span-12">
              <h2>Metadata Overview</h2>
              <div class="pa-kv">
                <div><strong>Total meta tags</strong><span>${result.metadata?.counts?.totalMetaTags ?? 0}</span></div>
                <div><strong>Open Graph tags</strong><span>${result.metadata?.counts?.openGraphTags ?? 0}</span></div>
                <div><strong>Twitter/X tags</strong><span>${result.metadata?.counts?.twitterTags ?? 0}</span></div>
                <div><strong>w-* metadata</strong><span>${result.metadata?.counts?.wTags ?? 0}</span></div>
                <div><strong>Custom metadata</strong><span>${result.metadata?.counts?.customMetadataTags ?? 0}</span></div>
                <div><strong>Verification tags</strong><span>${result.metadata?.counts?.verificationTags ?? 0}</span></div>
                <div><strong>Duplicate keys</strong><span>${result.metadata?.counts?.duplicateKeys ?? 0}</span></div>
                <div><strong>Structured data blocks</strong><span>${result.metadata?.counts?.structuredDataBlocks ?? 0}</span></div>
                <div><strong>Invalid structured data</strong><span>${result.metadata?.counts?.invalidStructuredDataBlocks ?? 0}</span></div>
              </div>
            </section>

            <section class="pa-card pa-span-6">
              <h2>Basic Metadata</h2>
              <div class="pa-kv">
                <div><strong>Title</strong><span>${escapeHtml(result.metadata?.basic?.title || 'Not found')}</span></div>
                <div><strong>Description</strong><span>${escapeHtml(result.metadata?.basic?.description || 'Not found')}</span></div>
                <div><strong>Canonical</strong><span>${escapeHtml(result.metadata?.basic?.canonicalAbsolute || result.metadata?.basic?.canonical || 'Not found')}</span></div>
                <div><strong>Robots</strong><span>${escapeHtml(result.metadata?.basic?.robots || 'Not found')}</span></div>
                <div><strong>Viewport</strong><span>${escapeHtml(result.metadata?.basic?.viewport || 'Not found')}</span></div>
                <div><strong>HTML lang</strong><span>${escapeHtml(result.metadata?.basic?.htmlLang || 'Not found')}</span></div>
              </div>
            </section>

            <section class="pa-card pa-span-6">
              <h2>Metadata Gaps</h2>
              <div class="pa-kv">
                <div><strong>Missing OG</strong><span>${escapeHtml((result.metadata?.missingOgTags || []).join(', ') || 'None')}</span></div>
                <div><strong>Missing Twitter/X</strong><span>${escapeHtml((result.metadata?.missingTwitterTags || []).join(', ') || 'None')}</span></div>
                <div><strong>Missing w-*</strong><span>${escapeHtml((result.metadata?.missingWMeta || []).join(', ') || 'None')}</span></div>
                <div><strong>w-language</strong><span>${escapeHtml(result.metadata?.wLanguage || 'Not found')}</span></div>
                <div><strong>w-published-date</strong><span>${escapeHtml(result.metadata?.publishedDateRaw || 'Not found')}</span></div>
              </div>
            </section>

            <section class="pa-card pa-span-6">
              <h2>Open Graph</h2>
              ${renderTable(result.metadata?.openGraph || [], [
                { label: 'Key', value: 'key' },
                { label: 'Content', value: 'content' }
              ])}
            </section>

            <section class="pa-card pa-span-6">
              <h2>Twitter/X Cards</h2>
              ${renderTable(result.metadata?.twitterCards || [], [
                { label: 'Key', value: 'key' },
                { label: 'Content', value: 'content' }
              ])}
            </section>

            <section class="pa-card pa-span-12">
              <h2>w-* Custom Metadata</h2>
              ${renderTable(result.metadata?.wMetadata || [], [
                { label: 'Key', value: 'key' },
                { label: 'Content', value: 'content' }
              ])}
            </section>
            <section class="pa-card pa-span-12">
             <h2>Custom Metadata</h2>
              ${renderTable(result.metadata?.customMetadata || [], [
                { label: 'Type', value: 'keyType' },
                { label: 'Key', value: 'key' },
                { label: 'Content', value: 'content' }
             ])}
            </section>

            <section class="pa-card pa-span-6">
              <h2>Duplicate Metadata Keys</h2>
              ${renderTable(result.metadata?.duplicateMetaKeys || [], [
                { label: 'Key', value: 'key' },
                { label: 'Count', value: 'count' }
              ])}
            </section>

            <section class="pa-card pa-span-6">
              <h2>Metadata Images</h2>
              ${renderTable(result.metadata?.metadataImages || [], [
                { label: 'Key', value: 'key' },
                { label: 'Content', value: 'content' }
              ])}
            </section>

            <section class="pa-card pa-span-12">
              <h2>Structured Data</h2>
              ${renderTable(result.metadata?.structuredData || [], [
                { label: 'Index', value: 'index' },
                { label: 'Valid', value: row => row.valid ? 'Yes' : 'No' },
                { label: 'Types', value: 'types' },
                { label: 'Error', value: 'error' },
                { label: 'Preview', value: 'preview' }
              ])}
            </section>

            <section class="pa-card pa-span-12">
              <h2>All Meta Tags</h2>
              ${renderTable(result.metadata?.allMetaTags || [], [
                { label: 'Type', value: 'keyType' },
                { label: 'Key', value: 'key' },
                { label: 'Content', value: 'content' }
              ])}
            </section>
          </div>
        </section>

        <section class="pa-tab" data-pa-tab="accessibility">
  <div class="pa-grid">

    <section class="pa-card pa-span-12">
      <h2>Accessibility Overview</h2>
      <div class="pa-kv">
        <div><strong>Accessibility issues</strong><span>${result.issueCounts?.byCategory?.Accessibility ?? 0}</span></div>
        <div><strong>Images with alt attribute</strong><span>${result.accessibilityCoverage?.imagesWithAltAttribute ?? 0} / ${result.accessibilityCoverage?.imagesTotal ?? 0}</span></div>
        <div><strong>Inputs with accessible label</strong><span>${result.accessibilityCoverage?.inputsWithAccessibleLabel ?? 0} / ${result.accessibilityCoverage?.inputsTotal ?? 0}</span></div>
        <div><strong>Buttons with accessible name</strong><span>${result.accessibilityCoverage?.buttonsWithAccessibleName ?? 0} / ${result.accessibilityCoverage?.buttonsTotal ?? 0}</span></div>
        <div><strong>Links with accessible text</strong><span>${result.accessibilityCoverage?.linksWithAccessibleText ?? 0} / ${result.accessibilityCoverage?.linksTotal ?? 0}</span></div>
        <div><strong>Iframes with title</strong><span>${result.accessibilityCoverage?.iframesWithTitle ?? 0} / ${result.accessibilityCoverage?.iframesTotal ?? 0}</span></div>
        <div><strong>Main landmarks</strong><span>${result.accessibility?.mainLandmarks ?? 0}</span></div>
        <div><strong>Skip links</strong><span>${result.accessibility?.skipLinksCount ?? 0}</span></div>
        <div><strong>Inputs without label</strong><span>${result.summary?.issues?.inputsWithoutLabel ?? 0}</span></div>
        <div><strong>Buttons without accessible name</strong><span>${result.accessibility?.buttonsWithoutTextCount ?? 0}</span></div>
        <div><strong>Links without text</strong><span>${result.summary?.issues?.linksWithoutText ?? 0}</span></div>
        <div><strong>Iframes without title</strong><span>${result.accessibility?.iframesWithoutTitleCount ?? 0}</span></div>
        <div><strong>Positive tabindex</strong><span>${result.accessibility?.positiveTabindexCount ?? 0}</span></div>
        <div><strong>Focusable inside aria-hidden</strong><span>${result.accessibility?.focusableInsideAriaHiddenCount ?? 0}</span></div>
        <div><strong>Invalid aria-labelledby</strong><span>${result.accessibility?.invalidAriaLabelledbyCount ?? 0}</span></div>
        <div><strong>Invalid aria-describedby</strong><span>${result.accessibility?.invalidAriaDescribedbyCount ?? 0}</span></div>
        <div><strong>Total ARIA reference errors</strong><span>${
          (result.accessibility?.invalidAriaLabelledbyCount ?? 0) +
          (result.accessibility?.invalidAriaDescribedbyCount ?? 0)
        }</span></div>
        <div><strong>Invalid ARIA roles</strong><span>${result.accessibility?.invalidRolesCount ?? 0}</span></div>
        <div><strong>Generic link text</strong><span>${result.accessibility?.genericLinksCount ?? 0}</span></div>
        <div><strong>Suspicious image alt text</strong><span>${result.accessibility?.suspiciousAltImagesCount ?? 0}</span></div>
      </div>
    </section>
          
            <section class="pa-card pa-span-6">
              <h2>Inputs Without Label</h2>
              ${renderTable(result.inputSummary.inputsWithoutLabel, [
                { label: 'Type', value: 'type' },
                { label: 'Name', value: 'name' },
                { label: 'ID', value: 'id' },
                { label: 'Placeholder', value: 'placeholder' }
              ])}
            </section>

            <section class="pa-card pa-span-6">
              <h2>Buttons Without Accessible Name</h2>
              ${renderTable(result.accessibility.buttonsWithoutText, [
                { label: 'Type', value: 'type' },
                { label: 'Disabled', value: row => row.disabled ? 'Yes' : 'No' },
                { label: 'In viewport', value: row => row.inViewport ? 'Yes' : 'No' }
              ])}
            </section>

            <section class="pa-card pa-span-6">
              <h2>Iframes Without Title</h2>
              ${renderTable(result.accessibility.iframesWithoutTitle, [
                { label: 'Src', value: 'src' },
                { label: 'Selector', value: 'selector' }
              ])}
            </section>

            <section class="pa-card pa-span-6">
              <h2>Positive Tabindex</h2>
              ${renderTable(result.accessibility.positiveTabindex, [
                { label: 'Selector', value: 'selector' },
                { label: 'Tabindex', value: 'tabindex' },
                { label: 'Text', value: 'text' }
              ])}
            </section>
            <section class="pa-card pa-span-6">
  <h2>Focusable Inside aria-hidden</h2>
  ${renderTable(result.accessibility.focusableInsideAriaHidden || [], [
    { label: 'Selector', value: 'selector' },
    { label: 'Tag', value: 'tag' },
    { label: 'Text', value: 'text' },
    { label: 'In viewport', value: row => row.inViewport ? 'Yes' : 'No' }
  ])}
</section>

<section class="pa-card pa-span-6">
  <h2>Invalid aria-labelledby</h2>
  ${renderTable(result.accessibility.invalidAriaLabelledby || [], [
    { label: 'Selector', value: 'selector' },
    { label: 'IDs', value: row => Array.isArray(row.ids) ? row.ids.join(', ') : row.ids },
    { label: 'Missing IDs', value: row => Array.isArray(row.missingIds) ? row.missingIds.join(', ') : row.missingIds },
    { label: 'Text', value: 'text' }
  ])}
</section>

<section class="pa-card pa-span-6">
  <h2>Invalid aria-describedby</h2>
  ${renderTable(result.accessibility.invalidAriaDescribedby || [], [
    { label: 'Selector', value: 'selector' },
    { label: 'IDs', value: row => Array.isArray(row.ids) ? row.ids.join(', ') : row.ids },
    { label: 'Missing IDs', value: row => Array.isArray(row.missingIds) ? row.missingIds.join(', ') : row.missingIds },
    { label: 'Text', value: 'text' }
  ])}
</section>

<section class="pa-card pa-span-6">
  <h2>Invalid ARIA Roles</h2>
  ${renderTable(result.accessibility.invalidRoles || [], [
    { label: 'Selector', value: 'selector' },
    { label: 'Role', value: 'role' },
    { label: 'Text', value: 'text' }
  ])}
</section>

<section class="pa-card pa-span-6">
  <h2>Generic Link Text</h2>
  ${renderTable(result.accessibility.genericLinks || [], [
    { label: 'Text', value: 'text' },
    { label: 'Href', value: 'href' },
    { label: 'In viewport', value: row => row.inViewport ? 'Yes' : 'No' }
  ])}
</section>
<section class="pa-card pa-span-6">
  <h2>Skip Links</h2>
  ${renderTable(result.accessibility?.skipLinks || [], [
    { label: 'Text', value: 'text' },
    { label: 'Href', value: 'href' },
    { label: 'In viewport', value: row => row.inViewport ? 'Yes' : 'No' }
  ])}
</section>

<section class="pa-card pa-span-6">
  <h2>Suspicious Image Alt Text</h2>
  ${renderTable(result.accessibility.suspiciousAltImages || [], [
    { label: 'Alt', value: 'alt' },
    { label: 'Src', value: 'src' },
    { label: 'In viewport', value: row => row.inViewport ? 'Yes' : 'No' }
  ])}
</section>
          </div>
        </section>

        <section class="pa-tab" data-pa-tab="media">
          <div class="pa-grid">
            <section class="pa-card pa-span-6">
              <h2>Images Missing Alt Attribute</h2>
              ${renderTable(result.mediaSummary.imagesWithoutAlt, [
                { label: 'Src', value: 'src' },
                { label: 'Natural', value: row => `${row.naturalWidth || '-'} x ${row.naturalHeight || '-'}` },
                { label: 'In viewport', value: row => row.inViewport ? 'Yes' : 'No' }
              ])}
            </section>

            <section class="pa-card pa-span-6">
              <h2>Decorative Images alt=""</h2>
              ${renderTable(result.mediaSummary.decorativeImages, [
                { label: 'Src', value: 'src' },
                { label: 'Natural', value: row => `${row.naturalWidth || '-'} x ${row.naturalHeight || '-'}` },
                { label: 'In viewport', value: row => row.inViewport ? 'Yes' : 'No' }
              ])}
            </section>

            <section class="pa-card pa-span-6">
              <h2>Large Images</h2>
              ${renderTable(result.mediaSummary.largeImages, [
                { label: 'Src', value: 'src' },
                { label: 'Natural', value: row => `${row.naturalWidth || '-'} x ${row.naturalHeight || '-'}` },
                { label: 'Rendered', value: row => `${row.renderedWidth || '-'} x ${row.renderedHeight || '-'}` },
                { label: 'Lazy', value: row => row.loading === 'lazy' ? 'Yes' : 'No' }
              ])}
            </section>

            <section class="pa-card pa-span-6">
              <h2>Oversized Images</h2>
              ${renderTable(result.mediaSummary.oversizedImages, [
                { label: 'Src', value: 'src' },
                { label: 'Ratio', value: 'oversizeRatio' },
                { label: 'Natural', value: row => `${row.naturalWidth || '-'} x ${row.naturalHeight || '-'}` },
                { label: 'Rendered', value: row => `${row.renderedWidth || '-'} x ${row.renderedHeight || '-'}` }
              ])}
            </section>
            <section class="pa-card pa-span-6">
  <h2>Lazy-loaded Images in Viewport</h2>
  ${renderTable(result.mediaSummary.lazyImagesInViewport || [], [
    { label: 'Src', value: 'src' },
    { label: 'Natural', value: row => `${row.naturalWidth || '-'} x ${row.naturalHeight || '-'}` },
    { label: 'Rendered', value: row => `${row.renderedWidth || '-'} x ${row.renderedHeight || '-'}` },
    { label: 'Loading', value: 'loading' }
  ])}
</section>

<section class="pa-card pa-span-6">
  <h2>Images Without Dimensions</h2>
  ${renderTable(result.mediaSummary.imagesWithoutDimensions || [], [
    { label: 'Src', value: 'src' },
    { label: 'Width attr', value: 'widthAttr' },
    { label: 'Height attr', value: 'heightAttr' },
    { label: 'Rendered', value: row => `${row.renderedWidth || '-'} x ${row.renderedHeight || '-'}` }
  ])}
</section>

<section class="pa-card pa-span-6">
  <h2>Suspicious Alt Text</h2>
  ${renderTable(result.mediaSummary.suspiciousAltImages || [], [
    { label: 'Alt', value: 'alt' },
    { label: 'Src', value: 'src' },
    { label: 'Natural', value: row => `${row.naturalWidth || '-'} x ${row.naturalHeight || '-'}` }
  ])}
</section>
          </div>
        </section>

        <section class="pa-tab" data-pa-tab="links">
          <div class="pa-grid">
            <section class="pa-card pa-span-6">
              <h2>External Links</h2>
              ${renderTable(result.linkSummary.sampleExternalLinks, [
                { label: 'Text', value: 'text' },
                { label: 'Host', value: 'host' },
                { label: 'Target', value: 'target' },
                { label: 'Rel', value: 'rel' }
              ])}
            </section>

            <section class="pa-card pa-span-6">
              <h2>Links Without Text</h2>
              ${renderTable(result.linkSummary.linksWithoutText, [
                { label: 'Href', value: 'href' },
                { label: 'Host', value: 'host' },
                { label: 'In viewport', value: row => row.inViewport ? 'Yes' : 'No' }
              ])}
            </section>
            <section class="pa-card pa-span-6">
             <h2>Generic Link Text</h2>
             ${renderTable(result.linkSummary.genericLinks || [], [
             { label: 'Text', value: 'text' },
             { label: 'Href', value: 'href' },
             { label: 'In viewport', value: row => row.inViewport ? 'Yes' : 'No' }
             ])}
            </section>

            <section class="pa-card pa-span-6">
              <h2>target="_blank" Without Safe rel</h2>
              ${renderTable(result.linkSummary.externalBlankWithoutRel, [
                { label: 'Text', value: 'text' },
                { label: 'Href', value: 'href' },
                { label: 'Rel', value: 'rel' }
              ])}
            </section>

            <section class="pa-card pa-span-6">
              <h2>javascript: Links</h2>
              ${renderTable(result.linkSummary.javascriptLinks, [
                { label: 'Text', value: 'text' },
                { label: 'Href', value: 'href' }
              ])}
            </section>
          </div>
        </section>

        <section class="pa-tab" data-pa-tab="forms">
          <div class="pa-grid">
            <section class="pa-card pa-span-12">
              <h2>Forms</h2>
              ${renderTable(result.formsSummary, [
                { label: 'Action', value: 'action' },
                { label: 'Method', value: 'method' },
                { label: 'Inputs', value: 'inputCount' },
                { label: 'Required', value: 'requiredInputs' }
              ])}
            </section>

            <section class="pa-card pa-span-12">
              <h2>Inputs</h2>
              ${renderTable(result.inputSummary.sampleInputs, [
                { label: 'Type', value: 'type' },
                { label: 'Name', value: 'name' },
                { label: 'Label', value: 'label' },
                { label: 'Placeholder', value: 'placeholder' },
                { label: 'Autocomplete', value: 'autocomplete' },
                { label: 'Required', value: row => row.required ? 'Yes' : 'No' }
              ])}
            </section>
          </div>
        </section>

        <section class="pa-tab" data-pa-tab="performance">
          <div class="pa-grid">
            <section class="pa-card pa-span-6">
              <h2>Resources</h2>
              <div class="pa-kv">
                <div><strong>Total scripts</strong><span>${result.performance.scripts.total}</span></div>
                <div><strong>External scripts</strong><span>${result.performance.scripts.external}</span></div>
                <div><strong>Stylesheets</strong><span>${result.performance.stylesheets.total}</span></div>
                <div><strong>Preloads</strong><span>${result.performance.preloads.total}</span></div>
                <div><strong>Videos</strong><span>${result.performance.videos.total}</span></div>
                <div><strong>Autoplay videos</strong><span>${result.performance.videos.autoplay}</span></div>
                <div><strong>Autoplay without muted</strong><span>${result.performance.videos.autoplayWithoutMuted}</span></div>
              </div>
            </section>

            <section class="pa-card pa-span-6">
              <h2>Preloads</h2>
              ${renderTable(result.performance.preloads.items, [
                { label: 'As', value: 'as' },
                { label: 'Href', value: 'href' }
              ])}
            </section>
            <section class="pa-card pa-span-6">
  <h2>Autoplay Videos Without Muted</h2>
  ${renderTable(result.performance.videos.autoplayWithoutMutedItems || [], [
    { label: 'Selector', value: 'selector' },
    { label: 'Src', value: 'src' }
  ])}
</section>
          </div>
        </section>

        <section class="pa-tab" data-pa-tab="json">
          <pre>${escapeHtml(json)}</pre>
        </section>
      </div>
    `;

    document.documentElement.appendChild(panel);

    panel.querySelectorAll('[data-pa-tab-target]').forEach(button => {
      button.addEventListener('click', () => {
        const target = button.getAttribute('data-pa-tab-target');

        panel.querySelectorAll('[data-pa-tab-target]').forEach(btn => {
          btn.classList.toggle('active', btn === button);
        });

        panel.querySelectorAll('[data-pa-tab]').forEach(tab => {
          tab.classList.toggle('active', tab.getAttribute('data-pa-tab') === target);
        });
      });
    });

   
    const flashButton = (button, temporaryText, originalText, delay = 1400) => {
      if (!button) return;

      button.textContent = temporaryText;

      setTimeout(() => {
        button.textContent = originalText;
      }, delay);
    };

    panel.querySelector('[data-pa-action="close"]').addEventListener('click', () => {
      panel.remove();
    });

    panel.querySelector('[data-pa-action="minimize"]').addEventListener('click', event => {
      panel.classList.toggle('pa-minimized');
      event.currentTarget.textContent = panel.classList.contains('pa-minimized') ? 'Restore' : 'Minimize';
    });

    panel.querySelector('[data-pa-action="summary"]').addEventListener('click', async event => {
      const ok = await copyText(executiveSummary);

      flashButton(
        event.currentTarget,
        ok ? 'Copied' : 'Copy failed',
        'Copy summary'
      );
    });

    panel.querySelector('[data-pa-action="copy-copilot"]').addEventListener('click', async event => {
      const prompt = makeCopilotPrompt(result);
      const ok = await copyText(prompt);

      flashButton(
        event.currentTarget,
        ok ? 'Copilot prompt copied' : 'Copy failed',
        'Copy Copilot prompt',
        1600
      );
    });

    panel.querySelector('[data-pa-action="open-copilot"]').addEventListener('click', async event => {
      const prompt = makeCopilotPrompt(result);
      const ok = await copyText(prompt);

      flashButton(
        event.currentTarget,
        ok ? 'Copied. Opening...' : 'Opening Copilot...',
        'Open Copilot',
        1600
      );

      window.open(CONFIG.copilotUrl, '_blank', 'noopener,noreferrer');
    });

    panel.querySelector('[data-pa-action="download-copilot"]').addEventListener('click', () => {
      downloadFile(
        `aem-page-health-check-copilot-prompt-${Date.now()}.txt`,
        makeCopilotPrompt(result),
        'text/plain'
      );
    });

    panel.querySelector('[data-pa-action="copy-json"]').addEventListener('click', async event => {
      const ok = await copyText(JSON.stringify(result, null, 2));

      flashButton(
        event.currentTarget,
        ok ? 'JSON copied' : 'Copy failed',
        'Copy JSON'
      );
    });

    panel.querySelector('[data-pa-action="download-json"]').addEventListener('click', () => {
      downloadFile(
        `aem-page-health-check-${Date.now()}.json`,
        JSON.stringify(result, null, 2),
        'application/json'
      );
    });

    panel.querySelector('[data-pa-action="download-html"]').addEventListener('click', () => {
      downloadFile(
        `aem-page-health-check-report-${Date.now()}.html`,
        makeStaticHtmlReport(result),
        'text/html'
      );
    });

    panel.querySelector('[data-pa-action="rerun"]').addEventListener('click', () => {
      resetState();
      setTimeout(() => runAnalysis(), 50);
    });
  }
const isValidUrl = value => {
  try {
    new URL(value, location.href);
    return true;
  } catch {
    return false;
  }
};

const toAbsoluteUrl = value => {
  try {
    return new URL(value, location.href).href;
  } catch {
    return value || '';
  }
};

const parseDateSafe = value => {
  if (!value) return null;
  const date = new Date(value);
  return Number.isNaN(date.getTime()) ? null : date;
};

const normalizeLanguage = value =>
  String(value || '').trim().toLowerCase().replace('-', '_');

const getFirstHeadLinkHref = rel => {
  const targetRel = String(rel || '').toLowerCase();

  const el = $$('head link').find(link => {
    const relValue = String(link.getAttribute('rel') || '').toLowerCase();
    return relValue.split(/\s+/).includes(targetRel);
  });

  return el ? String(el.getAttribute('href') || '').trim() : '';
};

const getMetaContentStrict = name => {
  const target = String(name || '').toLowerCase();

  const el = $$('head meta').find(meta =>
    String(meta.getAttribute('name') || '').toLowerCase() === target
  );

  return el ? cleanText(el.getAttribute('content')) : '';
};

const getMetaPropertyStrict = property => {
  const target = String(property || '').toLowerCase();

  const el = $$('head meta').find(meta =>
    String(meta.getAttribute('property') || '').toLowerCase() === target
  );

  return el ? cleanText(el.getAttribute('content')) : '';
};

const metaContent = meta =>
  String(meta?.getAttribute?.('content') || '').trim();

const isAuthorLikeUrl = url =>
  /author|localhost:4502|editor\.html|\/cf#|\/mnt\/overlay/i.test(String(url || ''));

const isSensitiveAemUrl = url =>
  /\/crx\/|\/system\/console|\/bin\/querybuilder|\/libs\/granite|\/etc\/replication|\/miscadmin|\/siteadmin/i.test(String(url || ''));

const isAemJsonEndpoint = url =>
  /\.(infinity|model|childrenlist|tidy|sysview)\.json/i.test(String(url || ''));

const getFocusableElements = root => {
  return Array.from(root.querySelectorAll(`
    a[href],
    button,
    input,
    textarea,
    select,
    summary,
    iframe,
    audio[controls],
    video[controls],
    [tabindex],
    [contenteditable="true"],
    [role="button"],
    [role="link"]
  `)).filter(el => {
    const tabindex = el.getAttribute('tabindex');

    return (
      visible(el) &&
      !isDisabledLike(el) &&
      tabindex !== '-1'
    );
  });
};
  const analyzeMetadata = () => {
  const allMetaTags = $$('head meta').map((meta, index) => {
    const name = meta.getAttribute('name') || '';
    const property = meta.getAttribute('property') || '';
    const httpEquiv = meta.getAttribute('http-equiv') || '';
    const itemprop = meta.getAttribute('itemprop') || '';
    const content = meta.getAttribute('content') || '';
    const key = name || property || httpEquiv || itemprop || '';

    return {
      index,
      key,
      keyNormalized: key.toLowerCase(),
      keyType: name
        ? 'name'
        : property
          ? 'property'
          : httpEquiv
            ? 'http-equiv'
            : itemprop
              ? 'itemprop'
              : 'unknown',
      name,
      property,
      httpEquiv,
      itemprop,
      content: cleanText(content),
      contentLength: cleanText(content).length
    };
  });

  const allHeadLinks = $$('head link').map((link, index) => ({
    index,
    rel: link.getAttribute('rel') || '',
    href: link.getAttribute('href') || '',
    hrefAbsolute: link.href || '',
    hreflang: link.getAttribute('hreflang') || '',
    type: link.getAttribute('type') || '',
    sizes: link.getAttribute('sizes') || '',
    as: link.getAttribute('as') || ''
  }));

  const title = cleanText(document.title || '');
  const description = getMetaContentStrict('description');
  const canonical = getFirstHeadLinkHref('canonical');
  const viewport = getMetaContentStrict('viewport');
  const htmlLang = document.documentElement.getAttribute('lang') || '';

  const robotsTags = allMetaTags.filter(meta =>
    ['robots', 'googlebot', 'bingbot'].includes(meta.keyNormalized)
  );

  const robotsContent = robotsTags
    .map(meta => `${meta.keyNormalized}: ${meta.content}`)
    .join(' | ');

  const openGraph = allMetaTags.filter(meta =>
    meta.keyNormalized.startsWith('og:')
  );

  const twitterCards = allMetaTags.filter(meta =>
    meta.keyNormalized.startsWith('twitter:')
  );

  const wMetadata = allMetaTags.filter(meta =>
    meta.keyNormalized.startsWith('w-')
  );
  const customMetadata = allMetaTags.filter(meta =>
  CONFIG.customMetadataPrefixes.some(prefix =>
    meta.keyNormalized.startsWith(prefix)
  )
 );

  const verificationMetadata = allMetaTags.filter(meta =>
    [
      'google-site-verification',
      'msvalidate.01',
      'yandex-verification',
      'facebook-domain-verification',
      'p:domain_verify'
    ].includes(meta.keyNormalized)
  );

  const duplicateMetaKeys = Object.entries(
    allMetaTags.reduce((acc, meta) => {
      if (!meta.keyNormalized) return acc;
      acc[meta.keyNormalized] = (acc[meta.keyNormalized] || 0) + 1;
      return acc;
    }, {})
  )
    .filter(([, count]) => count > 1)
    .map(([key, count]) => ({ key, count }));

  const metadataImageKeys = [
    'og:image',
    'twitter:image',
    'w-thumbnail-image'
  ];

  const metadataImages = allMetaTags.filter(meta =>
    metadataImageKeys.includes(meta.keyNormalized)
  );

  const structuredData = $$('script[type="application/ld+json"]').map((script, index) => {
    const raw = script.textContent || '';

    try {
      const parsed = JSON.parse(raw);

      return {
        index,
        valid: true,
        rawLength: raw.length,
        types: getJsonLdTypes(parsed) || null,
        preview: truncate(cleanText(raw), 300)
      };
    } catch (error) {
      return {
        index,
        valid: false,
        rawLength: raw.length,
        types: null,
        error: error.message,
        preview: truncate(cleanText(raw), 300)
      };
    }
  });

  const requiredOgTags = [
    'og:title',
    'og:description',
    'og:image',
    'og:url',
    'og:type'
  ];

  const missingOgTags = requiredOgTags.filter(tag =>
    !openGraph.some(meta => meta.keyNormalized === tag && meta.content)
  );

  const requiredTwitterTags = [
    'twitter:card',
    'twitter:title',
    'twitter:description',
    'twitter:image'
  ];

  const missingTwitterTags = requiredTwitterTags.filter(tag =>
    !twitterCards.some(meta => meta.keyNormalized === tag && meta.content)
  );

    const requiredWMeta = [
    'w-internal-title',
    'w-search-type',
    'w-language',
    'w-page-type-id',
    'w-page-type',
    'w-published-date',
    'w-business-unit-id',
    'w-business-unit',
    'w-sector-id',
    'w-sector',
    'w-discipline-id',
    'w-discipline',
    'w-thumbnail-image',
    'w-site-id',
    'w-sitename'
  ];

  const missingWMeta = CONFIG.requiredWMetadataEnabled
    ? requiredWMeta.filter(requiredKey =>
        !allMetaTags.some(meta =>
          meta.keyNormalized === requiredKey &&
          cleanText(meta.content)
        )
      )
    : [];

  const wLanguage = getMetaContentStrict('w-language');
  const publishedDateRaw = getMetaContentStrict('w-published-date');
  const publishedDate = parseDateSafe(publishedDateRaw);

  const invalidMetadataImages = metadataImages.filter(meta => {
    const value = cleanText(meta.content);

    if (!value) return true;

    try {
      const url = new URL(value, location.href);

      return (
        url.protocol !== 'https:' ||
        isAuthorLikeUrl(url.href)
      );
    } catch {
      return true;
    }
  });

  const metadataOriginalRenditions = metadataImages.filter(meta =>
    /\/jcr:content\/renditions\/original|\/_jcr_content\/renditions\/original/i.test(meta.content)
  );

  const significantDuplicateKeys = duplicateMetaKeys.filter(item =>
    [
      'description',
      'robots',
      'og:title',
      'og:description',
      'og:image',
      'og:url',
      'twitter:title',
      'twitter:description',
      'twitter:image',
      'w-internal-title',
      'w-language',
      'w-published-date',
      'w-thumbnail-image'
    ].includes(item.key)
  );

  const invalidStructuredData = structuredData.filter(item => !item.valid);

  return {
    counts: {
      totalMetaTags: allMetaTags.length,
      namedMetaTags: allMetaTags.filter(meta => meta.name).length,
      propertyMetaTags: allMetaTags.filter(meta => meta.property).length,
      httpEquivMetaTags: allMetaTags.filter(meta => meta.httpEquiv).length,
      itempropMetaTags: allMetaTags.filter(meta => meta.itemprop).length,
      openGraphTags: openGraph.length,
      twitterTags: twitterCards.length,
      wTags: wMetadata.length,
      customMetadataTags: customMetadata.length,
      verificationTags: verificationMetadata.length,
      duplicateKeys: duplicateMetaKeys.length,
      structuredDataBlocks: structuredData.length,
      invalidStructuredDataBlocks: invalidStructuredData.length
    },
    basic: {
      title,
      titleLength: title.length,
      description,
      descriptionLength: description.length,
      canonical,
      canonicalAbsolute: canonical ? toAbsoluteUrl(canonical) : '',
      robots: robotsContent,
      viewport,
      htmlLang
    },
    openGraph,
    twitterCards,
    wMetadata,
    customMetadata,
    verificationMetadata,
    allMetaTags,
    allHeadLinks,
    duplicateMetaKeys,
    significantDuplicateKeys,
    metadataImages,
    invalidMetadataImages,
    metadataOriginalRenditions,
    requiredOgTags,
    missingOgTags,
    requiredTwitterTags,
    missingTwitterTags,
    requiredWMeta,
    missingWMeta,
    wLanguage,
    publishedDateRaw,
    publishedDateValid: publishedDateRaw ? Boolean(publishedDate) : null,
    publishedDateIsFuture: publishedDate ? publishedDate > new Date() : false,
    structuredData,
    invalidStructuredData
  };
};
  function runAnalysis() {
    try {
      window[CONFIG.runningKey] = true;

      const headings = $$('h1,h2,h3,h4,h5,h6')
        .filter(el => isAuditable(el) && getText(el));

      const h1s = headings.filter(h => h.tagName.toLowerCase() === 'h1');

      const textBlocks = $$('p,li,blockquote')
        .filter(el => isAuditable(el) && getText(el).length > 30);

      const bodyText = getText(document.body, 1000000);
      const wordCount = countWords(bodyText);

      const links = $$('a')
        .filter(el => isAuditable(el) && el.getAttribute('href'));

      const buttons = $$('button, [role="button"], input[type="button"], input[type="submit"], input[type="reset"]')
        .filter(el => isAuditable(el) && !isDisabledLike(el));

      const inputs = $$('input, textarea, select')
        .filter(el => isAuditable(el) && !isDisabledLike(el));

      const forms = $$('form').filter(isAuditable);
      const images = $$('img').filter(isAuditable);

      const sections = $$('header, nav, main, section, article, aside, footer')
        .filter(isAuditable);

      const iframes = $$('iframe').filter(isAuditable);
      const scripts = $$('script');
      const externalScripts = scripts.filter(script => Boolean(script.src));
      const stylesheets = $$('link[rel="stylesheet"]');
      const preloads = $$('link[rel="preload"]');
      const videos = $$('video').filter(isAuditable);

      /**
       * AEM analysis
       */

      const aemMode = detectAemMode();

      const allVisibleElements = $$('body *').filter(isAuditable);

      const aemElements = allVisibleElements.filter(isAemComponent);
      const aemComponentInfo = aemElements.map(getAemComponentInfo);

      const aemContainers = aemComponentInfo.filter(item => item.isContainer);
      const aemPlaceholders = aemComponentInfo.filter(item => item.isPlaceholder);
      const aemPlaceholdersInViewport = aemPlaceholders.filter(item => item.inViewport);
      const aemPlaceholdersOutsideViewport = aemPlaceholders.filter(item => !item.inViewport);

      const aemEmptyComponents = aemComponentInfo.filter(item =>
        !/^(area|base|br|col|embed|hr|img|input|link|meta|param|source|track|wbr|svg|canvas|video|audio|picture|iframe)$/i.test(item.tag || '') &&
        !item.textPreview &&
        item.visibleChildCount === 0 &&
        !item.isPlaceholder &&
        item.width > 0 &&
        item.height > 8
      );

      const aemDeepComponents = aemComponentInfo.filter(item =>
        item.depth >= CONFIG.deepDomThreshold
      );

      const aemResponsiveGrids = aemComponentInfo.filter(item =>
        /responsivegrid|aem-grid|parsys/i.test(`${item.type} ${item.classes} ${item.resourceType}`)
      );

      const aemCoreComponents = aemComponentInfo.filter(item =>
        /^core\//i.test(item.type) ||
        /core\/wcm\/components/i.test(String(item.resourceType || '')) ||
        String(item.classes || '').includes('cmp-')
      );

      const aemComponentTypeCounts = aemComponentInfo.reduce((acc, item) => {
        const type = item.type || 'unknown';
        acc[type] = (acc[type] || 0) + 1;
        return acc;
      }, {});

      const aemMostUsedComponents = Object.entries(aemComponentTypeCounts)
        .map(([type, count]) => ({ type, count }))
        .sort((a, b) => b.count - a.count)
        .slice(0, CONFIG.maxExamples);
      const aemClientLibs = analyzeAemClientLibs();
      const aemDataLayer = analyzeAemDataLayer();
      const aemUrls = analyzeAemUrls();
      const aemAuthoringLeakage = analyzeAemAuthoringLeakage();
      const metadataAnalysis = analyzeMetadata();

      /**
       * Container analysis
       */

      const containerElements = allVisibleElements.filter(isContainerLike);
      const containerInfo = containerElements.map(getContainerInfo);

      const semanticContainers = containerInfo.filter(item =>
        ['header', 'nav', 'main', 'section', 'article', 'aside', 'footer'].includes(item.tag)
      );

      const genericContainers = containerInfo.filter(item => item.tag === 'div');

      const flexContainers = containerInfo.filter(item =>
        item.display === 'flex' || item.display === 'inline-flex'
      );

      const gridContainers = containerInfo.filter(item =>
        item.display === 'grid' || item.display === 'inline-grid'
      );

      const emptyContainers = containerInfo.filter(item => item.isEmpty);

      const deepContainers = containerInfo.filter(item =>
        item.depth >= CONFIG.deepDomThreshold
      );

      const crowdedContainers = containerInfo.filter(item =>
        item.visibleChildCount >= CONFIG.crowdedContainerThreshold
      );

      const horizontalOverflowContainers = containerInfo.filter(item =>
        item.scrollHorizontal
      );

      const clickableDivsWithoutRole = containerElements
        .filter(el => {
          const style = getComputedStyle(el);

          const hasClickHandler =
            typeof el.onclick === 'function' ||
            el.getAttribute('onclick') !== null;

          const isClickable =
            hasClickHandler ||
            style.cursor === 'pointer';

          const role = String(el.getAttribute('role') || '').toLowerCase().trim();

          const hasInteractiveRole = ['button', 'link', 'tab', 'menuitem', 'checkbox', 'switch'].includes(role);

          return (
            el.tagName.toLowerCase() === 'div' &&
            isClickable &&
            !hasInteractiveRole &&
            !isInsideNativeInteractive(el)
          );
        })
        .map(getContainerInfo);
      const highZIndexContainers = containerInfo.filter(item => {
        const z = Number(item.zIndex);
        return Number.isFinite(z) && z >= CONFIG.highZIndexThreshold;
      });

      /**
       * SEO analysis
       */

      const title = cleanText(document.title);
      const description = getMetaContent('description');

      const canonicalInfo = getCanonical();
      const canonical = canonicalInfo.href;
      const canonicalMatchesCurrent = canonical
        ? normalizeComparableUrl(canonical) === normalizeComparableUrl(location.href)
        : false;

      const viewportMeta = $('meta[name="viewport"]');
      const viewport = viewportMeta ? cleanText(viewportMeta.getAttribute('content')) : null;

      const robotsTags = getRobotsTags();
      const robots = robotsTags.map(tag => `${tag.name}: ${tag.content}`).join(' | ') || null;
      const noindex = robotsHasDirective(robotsTags, 'noindex');
      const nofollow = robotsHasDirective(robotsTags, 'nofollow');

      const ogTags = getAllMeta('og:');
      const twitterTags = getAllMeta('twitter:');

      const hreflang = $$('link[rel="alternate"][hreflang]')
        .map(link => ({
          hreflang: link.getAttribute('hreflang'),
          href: link.href
        }))
        .filter(item => item.hreflang && item.href);
      const invalidHreflang = hreflang.filter(item => {
  try {
    new URL(item.href, location.href);
    return false;
  } catch {
    return true;
  }
});

const hasXDefaultHreflang = hreflang.some(item =>
  String(item.hreflang || '').toLowerCase() === 'x-default'
);

      const jsonLd = $$('script[type="application/ld+json"]')
        .map((script, index) => {
          const raw = cleanText(script.textContent);

          try {
            const parsed = JSON.parse(script.textContent);
            return {
              index,
              valid: true,
              type: getJsonLdTypes(parsed) || null,
              preview: truncate(raw, 300)
            };
          } catch {
            return {
              index,
              valid: false,
              type: null,
              preview: truncate(raw, 300)
            };
          }
        });

      const headingOutline = headings
        .slice(0, CONFIG.maxHeadings)
        .map(h => ({
          level: Number(h.tagName.replace('H', '')),
          text: truncate(getText(h), 180),
          inViewport: isInViewport(h)
        }));

      const headingJumps = [];

      for (let i = 1; i < headingOutline.length; i++) {
        const prev = headingOutline[i - 1];
        const current = headingOutline[i];

        if (current.level - prev.level > 1) {
          headingJumps.push({
            from: prev.level,
            to: current.level,
            text: current.text
          });
        }
      }

      /**
       * Link analysis
       */

      const linkInfo = links.map(a => {
        const rawHref = a.getAttribute('href') || '';
        const url = getUrlInfo(rawHref);

        return {
          text: getAccessibleText(a, 300),
          href: url.href,
          rawHref: url.rawHref,
          protocol: url.protocol,
          host: url.host,
          isInternal: url.isInternal,
          isHash: url.isHash,
          isJavascript: url.isJavascript,
          isMail: url.isMail,
          isTel: url.isTel,
          target: a.target || null,
          rel: a.getAttribute('rel') || null,
          inViewport: isInViewport(a)
        };
      });

const genericLinkTexts = new Set([
  'click here',
  'here',
  'read more',
  'learn more',
  'more',
  'details',
  'continue'
]);

const genericLinks = linkInfo.filter(link => {
  const text = cleanText(link.text).toLowerCase();
  return genericLinkTexts.has(text);
});

const internalLinks = linkInfo.filter(link => link.isInternal);

      const externalLinks = linkInfo.filter(link =>
        link.isInternal === false &&
        !link.isMail &&
        !link.isTel &&
        !link.isJavascript
      );

      const externalHosts = unique(
        externalLinks
          .map(link => link.host)
          .filter(Boolean)
      );

      const externalBlankWithoutRel = externalLinks.filter(link => {
        const rel = String(link.rel || '').toLowerCase();

        return (
          link.target === '_blank' &&
          (!rel.includes('noopener') || !rel.includes('noreferrer'))
        );
      });

      const linksWithoutText = linkInfo.filter(link => !link.text);
      const javascriptLinks = linkInfo.filter(link => link.isJavascript);
      const skipLinks = linkInfo.filter(link => {
      const text = cleanText(link.text).toLowerCase();
      const href = String(link.rawHref || link.href || '');

      return (
       href.startsWith('#') &&
         (
        text.includes('skip') ||
        text.includes('main content') ||
        text.includes('contenido principal')
           )
         );
      });

      /**
       * Image analysis
       */

      const imageInfo = images.map(img => {
        const naturalWidth = img.naturalWidth || null;
        const naturalHeight = img.naturalHeight || null;
        const rendered = img.getBoundingClientRect();
        const renderedWidth = Math.round(rendered.width);
        const renderedHeight = Math.round(rendered.height);

        const widthRatio = renderedWidth
          ? Number((toNumber(naturalWidth) / renderedWidth).toFixed(2))
          : null;

        const heightRatio = renderedHeight
          ? Number((toNumber(naturalHeight) / renderedHeight).toFixed(2))
          : null;

        const oversizeRatio = Math.max(widthRatio || 0, heightRatio || 0);

        return {
         src: img.currentSrc || img.src || null,
         alt: img.getAttribute('alt'),
         title: img.getAttribute('title'),
         naturalWidth,
         naturalHeight,
         renderedWidth,
         renderedHeight,
         widthRatio,
         heightRatio,
         oversizeRatio,
         loading: img.getAttribute('loading'),
         decoding: img.getAttribute('decoding'),
         widthAttr: img.getAttribute('width') || '',
         heightAttr: img.getAttribute('height') || '',
         hasSrcset: Boolean(img.getAttribute('srcset')),
         inViewport: isInViewport(img)
    };
      });

      const imagesWithoutAlt = imageInfo.filter(img => img.alt === null);
      const decorativeImages = imageInfo.filter(img => img.alt === '');

      const largeImages = imageInfo.filter(img => {
        const width = toNumber(img.naturalWidth);
        const height = toNumber(img.naturalHeight);

        return width > CONFIG.largeImageWidth || width * height > CONFIG.largeImageArea;
      });

      const oversizedImages = imageInfo.filter(img =>
        toNumber(img.oversizeRatio) >= CONFIG.oversizeImageRatio
      );

      const imagesWithoutSrcset = imageInfo.filter(img =>
        toNumber(img.naturalWidth) >= CONFIG.largeImageWidth && !img.hasSrcset
      );

      const lazyImages = imageInfo.filter(img => img.loading === 'lazy');

const lazyImagesInViewport = imageInfo.filter(img =>
  img.loading === 'lazy' && img.inViewport
);

const imagesWithoutDimensions = imageInfo.filter(img =>
  !img.widthAttr || !img.heightAttr
);

  const suspiciousAltImages = imageInfo.filter(img => {
  const alt = cleanText(img.alt || '').toLowerCase();

  return Boolean(
    alt &&
    (
      /\.(jpg|jpeg|png|gif|webp|svg)$/i.test(alt) ||
      /^(image|photo|picture|img)[-_ ]?\d*/i.test(alt) ||
      /screenshot|banner-final|final-v\d+/i.test(alt)
    )
  );
});

     const aemDamAssets = analyzeAemDamAssets(imageInfo);
     const allCollectedUrls = unique([
  location.href,
  ...linkInfo.map(link => link.href),
  ...imageInfo.map(img => img.src),
  ...$$('script[src]').map(script => script.src),
  ...$$('link[href]').map(link => link.href),
  ...(metadataAnalysis.metadataImages || []).map(meta => meta.content),
  metadataAnalysis.basic?.canonical,
  getMetaPropertyStrict('og:url')
].filter(Boolean));

    const authorLikeUrls = allCollectedUrls.filter(isAuthorLikeUrl);
    const sensitiveAemUrls = allCollectedUrls.filter(isSensitiveAemUrl);
    const exposedAemJsonEndpoints = allCollectedUrls.filter(isAemJsonEndpoint);
    const sensitiveUrlParams = allCollectedUrls.filter(url =>
       /[?&](token|access_token|id_token|apikey|api_key|key|secret|password|pwd|session|sid|auth|authorization)=/i.test(String(url || ''))
    );

      /**
       * Forms and controls
       */

      const inputInfo = inputs.map(input => ({
        type: input.type || input.tagName.toLowerCase(),
        name: input.name || null,
        id: input.id || null,
        label: getLabelForInput(input),
        placeholder: input.placeholder || null,
        required: Boolean(input.required),
        autocomplete: input.getAttribute('autocomplete') || null
      }));

      const inputsWithoutLabel = inputInfo.filter(input => {
      const ignored = ['hidden', 'submit', 'button', 'reset', 'image'];
      return !ignored.includes(String(input.type || '').toLowerCase()) && !input.label;
      });

      const buttonInfo = buttons.map(btn => ({
        text: getAccessibleText(btn, 300) || btn.value || null,
        type: btn.type || btn.getAttribute('type') || btn.getAttribute('role') || null,
        disabled: Boolean(btn.disabled || btn.getAttribute('aria-disabled') === 'true'),
        inViewport: isInViewport(btn)
      }));

      const buttonsWithoutText = buttonInfo.filter(button => !button.text);

      const ctaWords = [
        'buy',
        'start',
        'sign up',
        'subscribe',
        'contact',
        'download',
        'try',
        'get started',
        'learn more',
        'request demo',
        'pricing',
        'book',
        'checkout',
        'reserve',
        'register',
        'login',
        'continue',
        'add to cart',
        'quote',
        'demo'
      ];

      const ctaCandidates = [...linkInfo, ...buttonInfo]
        .map(item => ({
          text: cleanText(item.text || ''),
          href: item.href || null,
          type: item.href ? 'link' : 'button',
          inViewport: Boolean(item.inViewport)
        }))
        .filter(item => {
          const text = item.text.toLowerCase();
          return text && ctaWords.some(word => text.includes(word));
        })
        .slice(0, CONFIG.maxCta);

      const mainTexts = textBlocks
        .map(el => getText(el, 1000))
        .filter(text => text.length > 30)
        .sort((a, b) => b.length - a.length)
        .slice(0, CONFIG.maxTexts);

      const formsSummary = forms.map(form => {
        const formInputs = Array.from(form.querySelectorAll('input, textarea, select'))
          .filter(el => isAuditable(el) && !isDisabledLike(el))
          .map(input => ({
            type: input.type || input.tagName.toLowerCase(),
            name: input.name || null,
            label: getLabelForInput(input),
            required: Boolean(input.required),
            autocomplete: input.getAttribute('autocomplete') || null
          }));

        return {
          action: form.action || null,
          method: form.method || 'get',
          inputCount: formInputs.length,
          requiredInputs: formInputs.filter(i => i.required).length,
          inputs: formInputs.slice(0, CONFIG.maxExamples)
        };
      });

      const pageStructure = sections
        .slice(0, CONFIG.maxExamples)
        .map(section => {
          const heading = Array.from(section.querySelectorAll('h1,h2,h3,h4,h5,h6'))
            .find(isAuditable);

          return {
            tag: section.tagName.toLowerCase(),
            selector: getSelector(section),
            heading: getText(heading) || null,
            textPreview: truncate(getText(section), 220) || null,
            inViewport: isInViewport(section)
          };
        });

      const mainLandmarks = $$('main').filter(isAuditable);

      const iframesWithoutTitle = iframes
        .filter(frame => !cleanText(frame.getAttribute('title')))
        .map(frame => ({
          src: frame.src || null,
          selector: getSelector(frame)
        }));
      const iframesWithTitle = iframes
        .filter(frame => cleanText(frame.getAttribute('title')))
        .map(frame => ({
         src: frame.src || null,
         title: cleanText(frame.getAttribute('title')),
         selector: getSelector(frame),
         inViewport: isInViewport(frame)
        }));

      const positiveTabindex = $$('[tabindex]')
        .filter(isAuditable)
        .map(el => ({
          selector: getSelector(el),
          tabindex: Number(el.getAttribute('tabindex')),
          text: truncate(getText(el), 100)
        }))
        .filter(item => item.tabindex > 0);
      const focusableInsideAriaHidden = $$('[aria-hidden="true"]')
        .filter(el => visible(el) && !isOwnPanelElement(el))
        .flatMap(container =>
        getFocusableElements(container).map(el => ({
        selector: getSelector(el),
        tag: el.tagName.toLowerCase(),
        text: truncate(getAccessibleText(el), 120),
        inViewport: isInViewport(el)
      }))
    );
const invalidAriaLabelledby = $$('[aria-labelledby]')
  .filter(el => visible(el) && !isOwnPanelElement(el))
  .map(el => {
    const ids = String(el.getAttribute('aria-labelledby') || '')
      .split(/\s+/)
      .filter(Boolean);

    const missingIds = ids.filter(id => !document.getElementById(id));

    return {
      selector: getSelector(el),
      ids,
      missingIds,
      text: truncate(getText(el), 120)
    };
  })
  .filter(item => item.missingIds.length > 0);

const invalidAriaDescribedby = $$('[aria-describedby]')
  .filter(el => visible(el) && !isOwnPanelElement(el))
  .map(el => {
    const ids = String(el.getAttribute('aria-describedby') || '')
      .split(/\s+/)
      .filter(Boolean);

    const missingIds = ids.filter(id => !document.getElementById(id));

    return {
      selector: getSelector(el),
      ids,
      missingIds,
      text: truncate(getText(el), 120)
    };
  })
  .filter(item => item.missingIds.length > 0);
      const validAriaRoles = new Set([
  'alert',
  'alertdialog',
  'application',
  'article',
  'banner',
  'button',
  'caption',
  'cell',
  'checkbox',
  'code',
  'columnheader',
  'combobox',
  'complementary',
  'contentinfo',
  'definition',
  'deletion',
  'dialog',
  'document',
  'emphasis',
  'feed',
  'figure',
  'form',
  'generic',
  'grid',
  'gridcell',
  'group',
  'heading',
  'img',
  'insertion',
  'link',
  'list',
  'listbox',
  'listitem',
  'log',
  'main',
  'marquee',
  'math',
  'menu',
  'menubar',
  'menuitem',
  'menuitemcheckbox',
  'menuitemradio',
  'meter',
  'navigation',
  'none',
  'note',
  'option',
  'paragraph',
  'presentation',
  'progressbar',
  'radio',
  'radiogroup',
  'region',
  'row',
  'rowgroup',
  'rowheader',
  'scrollbar',
  'search',
  'searchbox',
  'separator',
  'slider',
  'spinbutton',
  'status',
  'strong',
  'subscript',
  'superscript',
  'switch',
  'tab',
  'table',
  'tablist',
  'tabpanel',
  'term',
  'textbox',
  'time',
  'timer',
  'toolbar',
  'tooltip',
  'tree',
  'treegrid',
  'treeitem'
]);

const invalidRoles = $$('[role]')
  .filter(el => visible(el) && !isOwnPanelElement(el))
  .map(el => ({
    selector: getSelector(el),
    role: String(el.getAttribute('role') || '').trim(),
    text: truncate(getText(el), 120)
  }))
  .filter(item => {
    if (!item.role) return false;

    return item.role
      .split(/\s+/)
      .some(role => !validAriaRoles.has(role.toLowerCase()));
  });
  const autoplayVideosWithoutMuted = videos.filter(video =>
  (video.autoplay || video.hasAttribute('autoplay')) &&
  !(video.muted || video.hasAttribute('muted'))
);

      /**
       * Issues
       */

      const issues = [];

      const addIssue = (
        severity,
        titleText,
        descriptionText,
        impact = '',
        category = 'General',
        evidence = null,
        recommendation = '',
        blocking = false
      ) => {
         issues.push({
         severity,
         category,
         title: titleText,
         description: descriptionText,
         impact,
         evidence,
         recommendation,
         blocking
       });
      };
      /**
 * Metadata governance issues
 */

if (metadataAnalysis.missingOgTags.length > 0) {
  addIssue(
    'low',
    'Incomplete Open Graph metadata',
    `Missing recommended Open Graph tag(s): ${metadataAnalysis.missingOgTags.join(', ')}.`,
    'Social sharing / SEO low',
    'Metadata',
    { missing: metadataAnalysis.missingOgTags },
    'Add complete Open Graph metadata for better social preview quality.'
  );
}

if (metadataAnalysis.missingTwitterTags.length > 0) {
  addIssue(
    'low',
    'Incomplete Twitter/X Card metadata',
    `Missing recommended Twitter/X metadata: ${metadataAnalysis.missingTwitterTags.join(', ')}.`,
    'Social sharing low',
    'Metadata',
    { missing: metadataAnalysis.missingTwitterTags },
    'Add Twitter/X Card metadata if social sharing previews are important.'
  );
}

if (metadataAnalysis.missingWMeta.length > 0) {
  addIssue(
    'medium',
    'Missing required custom w-* metadata',
    `Missing custom metadata field(s): ${metadataAnalysis.missingWMeta.join(', ')}.`,
    'AEM metadata governance medium',
    'Metadata',
    { missing: metadataAnalysis.missingWMeta },
    'Populate required corporate/AEM metadata fields before publish.'
  );
}

if (
  metadataAnalysis.basic.htmlLang &&
  metadataAnalysis.wLanguage &&
  normalizeLanguage(metadataAnalysis.basic.htmlLang) !== normalizeLanguage(metadataAnalysis.wLanguage)
) {
  addIssue(
    'low',
    'HTML language and w-language mismatch',
    `html lang is "${metadataAnalysis.basic.htmlLang}" but w-language is "${metadataAnalysis.wLanguage}".`,
    'International SEO / metadata low',
    'Metadata',
    {
      htmlLang: metadataAnalysis.basic.htmlLang,
      wLanguage: metadataAnalysis.wLanguage
    },
    'Align html lang and w-language unless the mismatch is intentional.'
  );
}

if (metadataAnalysis.publishedDateRaw && !metadataAnalysis.publishedDateValid) {
  addIssue(
    'medium',
    'Invalid w-published-date metadata',
    `w-published-date is not a valid date: ${metadataAnalysis.publishedDateRaw}`,
    'Metadata governance medium',
    'Metadata',
    { value: metadataAnalysis.publishedDateRaw },
    'Use a valid ISO date format.'
  );
}

if (metadataAnalysis.publishedDateIsFuture) {
  addIssue(
    'medium',
    'Published date is in the future',
    `w-published-date is set to a future date: ${metadataAnalysis.publishedDateRaw}`,
    'Metadata governance medium',
    'Metadata',
    { value: metadataAnalysis.publishedDateRaw },
    'Verify whether the publish date is intentional.'
  );
}

if (metadataAnalysis.invalidMetadataImages.length > 0) {
  addIssue(
    'medium',
    'Invalid metadata image URLs',
    `${metadataAnalysis.invalidMetadataImages.length} metadata image URL(s) are invalid, non-HTTPS, or author-like.`,
    'SEO / social preview medium',
    'Metadata',
    metadataAnalysis.invalidMetadataImages.slice(0, CONFIG.maxExamples),
    'Use valid HTTPS publish URLs for og:image, twitter:image, and w-thumbnail-image.'
  );
}

if (metadataAnalysis.metadataOriginalRenditions.length > 0) {
  addIssue(
    'medium',
    'Metadata image uses original DAM rendition',
    `${metadataAnalysis.metadataOriginalRenditions.length} metadata image URL(s) appear to use original DAM renditions.`,
    'AEM performance / governance medium',
    'Metadata',
    metadataAnalysis.metadataOriginalRenditions.slice(0, CONFIG.maxExamples),
    'Use optimized web renditions for social and metadata images.'
  );
}

if (metadataAnalysis.significantDuplicateKeys.length > 0) {
  addIssue(
    'low',
    'Duplicate metadata keys',
    `${metadataAnalysis.significantDuplicateKeys.length} important metadata key(s) appear more than once.`,
    'Metadata low',
    'Metadata',
    metadataAnalysis.significantDuplicateKeys,
    'Remove unintended duplicate metadata tags to avoid conflicting SEO/social signals.'
  );
}

const metadataOgTitle = getMetaPropertyStrict('og:title');
const metadataOgDescription = getMetaPropertyStrict('og:description');
const metadataOgUrl = getMetaPropertyStrict('og:url');

if (
  metadataOgTitle &&
  title &&
  cleanText(metadataOgTitle).toLowerCase() !== cleanText(title).toLowerCase()
) {
  addIssue(
    'info',
    'Open Graph title differs from page title',
    'The og:title value is different from the document title.',
    'Metadata info',
    'Metadata',
    {
      title,
      ogTitle: metadataOgTitle
    },
    'This can be intentional, but review for consistency.'
  );
}

if (
  metadataOgDescription &&
  description &&
  cleanText(metadataOgDescription).toLowerCase() !== cleanText(description).toLowerCase()
) {
  addIssue(
    'info',
    'Open Graph description differs from meta description',
    'The og:description value is different from the meta description.',
    'Metadata info',
    'Metadata',
    {
      description,
      ogDescription: metadataOgDescription
    },
    'This can be intentional, but review for consistency.'
  );
}

if (metadataOgUrl && canonical) {
  const absoluteOgUrl = toAbsoluteUrl(metadataOgUrl);
  const absoluteCanonical = toAbsoluteUrl(canonical);

  if (absoluteOgUrl !== absoluteCanonical) {
    addIssue(
      'low',
      'og:url differs from canonical',
      'The Open Graph URL is different from the canonical URL.',
      'SEO / social sharing low',
      'Metadata',
      {
        canonical: absoluteCanonical,
        ogUrl: absoluteOgUrl
      },
      'Verify that both URLs represent the intended public page URL.'
    );
  }
}

      if (aemMode.isAemLikely && aemComponentInfo.length === 0) {
        addIssue(
          'info',
          'AEM detected but no identifiable components found',
          'The page looks like AEM, but no components were detected through common AEM attributes or Core Component classes.',
          'AEM diagnostics'
        );
      }

      if (aemEmptyComponents.length > 0) {
        addIssue(
          'low',
          'Empty AEM components',
          `${aemEmptyComponents.length} AEM component(s) appear to be empty.`,
          'AEM maintainability'
        );
      }

      if (aemDeepComponents.length > 0) {
        addIssue(
          'low',
          'Deeply nested AEM components',
          `${aemDeepComponents.length} AEM component(s) have high DOM depth.`,
          'AEM performance / maintainability'
        );
      }

      if (aemResponsiveGrids.length > 8) {
        addIssue(
          'info',
          'Many responsive grids / parsys containers',
          `${aemResponsiveGrids.length} responsivegrid/parsys elements were detected. Review whether the layout structure is more complex than needed.`,
          'AEM structure'
        );
      }
     
       if (aemMode.isPublishLikely && aemPlaceholdersInViewport.length > 0) {
        addIssue(
          'high',
          'Visible AEM placeholders on Publish',
          `${aemPlaceholdersInViewport.length} AEM placeholder(s) were detected in the current viewport. On Publish this may indicate incomplete content or authoring residue.`,
          'AEM content quality'
        );
       }

if (
  aemMode.isPublishLikely &&
  aemPlaceholdersInViewport.length === 0 &&
  aemPlaceholdersOutsideViewport.length > 0
) {
  addIssue(
    'info',
    'AEM placeholders detected outside current viewport',
    `${aemPlaceholdersOutsideViewport.length} AEM placeholder(s) were detected outside the current viewport. Review manually before publishing.`,
    'AEM content validation'
  );
}

      if (aemMode.isPublishLikely && aemUrls.queryWcmModeUrlsCount > 0) {
        addIssue(
          'high',
          'wcmmode parameter found on Publish URLs',
          `${aemUrls.queryWcmModeUrlsCount} URL(s) include wcmmode parameters. Review whether authoring or preview parameters are leaking into publish.`,
          'AEM publish hygiene / caching'
        );
      }

      if (aemMode.isPublishLikely && aemUrls.contentPageUrlsCount > 0) {
        addIssue(
          aemUrls.contentPageUrlsCount > 10 ? 'medium' : 'low',
          'AEM /content page URLs exposed',
          `${aemUrls.contentPageUrlsCount} unique non-DAM /content/ page URL(s) were found. Verify URL shortening / rewriting for public pages.`,
          'AEM SEO / dispatcher'
        );
      }

      if (
        aemMode.isPublishLikely &&
        aemUrls.contentPageUrlsCount === 0 &&
        aemUrls.damUrlsCount > 0
      ) {
        addIssue(
          'info',
          'AEM DAM asset URLs exposed',
          `${aemUrls.damUrlsCount} DAM asset URL(s) use /content/dam/. This is common on AEM Publish; confirm it matches the asset delivery strategy.`,
          'AEM DAM / dispatcher'
        );
      }

      if (aemClientLibs.legacyDesignClientLibsCount > 0) {
        addIssue(
          'low',
          'Legacy /etc/designs clientlibs detected',
          `${aemClientLibs.legacyDesignClientLibsCount} legacy /etc/designs clientlib resource(s) were detected. Modern AEM implementations usually use /etc.clientlibs/.`,
          'AEM modernization'
        );
      }

      if (aemMode.isPublishLikely && aemClientLibs.libsExposedCount > 0) {
        addIssue(
          'medium',
          'Potential /libs resources exposed on Publish',
          `${aemClientLibs.libsExposedCount} resource(s) reference /libs/. Review Dispatcher filters and clientlib proxy configuration.`,
          'AEM security / dispatcher'
        );
      }

      if (aemMode.isAemLikely && aemCoreComponents.length > 0 && !aemDataLayer.hasAdobeDataLayer) {
        addIssue(
          'info',
          'Adobe Client Data Layer not detected',
          'window.adobeDataLayer was not detected. If the site uses AEM Core Components analytics integration, verify whether the Adobe Client Data Layer should be enabled.',
          'AEM analytics / data layer'
        );
      }

      if (aemDamAssets.originalRenditionLikeImagesCount > 0) {
        addIssue(
          'medium',
          'DAM original renditions may be exposed',
          `${aemDamAssets.originalRenditionLikeImagesCount} DAM image(s) appear to reference original renditions. Verify that optimized renditions or Dynamic Media are used.`,
          'AEM DAM / performance'
        );
      }

      if (aemDamAssets.damImagesWithoutDynamicMediaCount > 0 && aemDamAssets.damImagesCount > 3) {
        addIssue(
          'info',
          'DAM images use local AEM asset URLs',
          `${aemDamAssets.damImagesWithoutDynamicMediaCount} DAM image(s) do not appear to use Dynamic Media URL patterns. This may be expected if the project uses the Adaptive Image Servlet, optimized renditions, or another image delivery strategy.`,
          'AEM DAM / performance validation'
        );
      }
      if (aemMode.isPublishLikely && authorLikeUrls.length > 0) {
  addIssue(
    'critical',
    'Authoring URLs exposed on Publish',
    `${authorLikeUrls.length} author-like URL(s) were detected on a likely Publish page.`,
    'AEM publish critical',
    'AEM',
    authorLikeUrls.slice(0, CONFIG.maxExamples),
    'Replace author/editor URLs with publish-safe public URLs.',
    true
  );
}

if (aemMode.isPublishLikely && sensitiveAemUrls.length > 0) {
  addIssue(
    'critical',
    'Sensitive AEM paths exposed',
    `${sensitiveAemUrls.length} sensitive AEM path(s) were found on a likely Publish page.`,
    'AEM security critical',
    'AEM',
    sensitiveAemUrls.slice(0, CONFIG.maxExamples),
    'Remove sensitive AEM URLs from publish output and verify Dispatcher filters.',
    true
  );
}

if (aemMode.isPublishLikely && exposedAemJsonEndpoints.length > 0) {
  addIssue(
    'medium',
    'AEM JSON endpoints exposed',
    `${exposedAemJsonEndpoints.length} AEM JSON endpoint URL(s) were detected.`,
    'AEM security / Dispatcher medium',
    'AEM',
    exposedAemJsonEndpoints.slice(0, CONFIG.maxExamples),
    'Verify that exposed JSON endpoints are intentional and properly filtered.'
  );
}
      if (sensitiveUrlParams.length > 0) {
  addIssue(
    'critical',
    'Sensitive parameters detected in URLs',
    `${sensitiveUrlParams.length} URL(s) contain potentially sensitive query parameters.`,
    'Security critical',
    'Security',
    sensitiveUrlParams.slice(0, CONFIG.maxExamples).map(redactSensitiveText),
    'Remove tokens, secrets, passwords, or session identifiers from URLs.',
    true
  );
}

      if (!title) {
  addIssue(
    'critical',
    'Missing title',
    'Add a descriptive <title> tag.',
    'SEO high',
    'SEO',
    null,
    'Add a unique, descriptive page title that explains the purpose of the page.',
    true
  );
} else if (title.length < CONFIG.minTitleLength) {
  addIssue(
    'medium',
    'Short title',
    `The title is ${title.length} characters long and may not describe the page well enough.`,
    'SEO medium',
    'SEO',
    { title, length: title.length },
    `Consider expanding the title to at least ${CONFIG.minTitleLength} characters if it improves clarity.`
  );
} else if (title.length > CONFIG.maxTitleLength) {
  addIssue(
    'medium',
    'Long title',
    `The title is ${title.length} characters long and may be truncated in search results.`,
    'SEO medium',
    'SEO',
    { title, length: title.length },
    `Consider shortening the title to around ${CONFIG.maxTitleLength} characters.`
  );
}

     if (!description) {
  addIssue(
    'high',
    'Missing meta description',
    'Add a clear and persuasive meta description.',
    'SEO high',
    'SEO',
    null,
    'Add a unique meta description that summarises the page and supports search-result click-through.'
  );
} else if (description.length < CONFIG.minDescriptionLength) {
  addIssue(
    'medium',
    'Short meta description',
    `The meta description is ${description.length} characters long and appears short.`,
    'SEO medium',
    'SEO',
    { description, length: description.length },
    `Consider expanding the meta description to at least ${CONFIG.minDescriptionLength} characters if useful.`
  );
} else if (description.length > CONFIG.maxDescriptionLength) {
  addIssue(
    'medium',
    'Long meta description',
    `The meta description is ${description.length} characters long and may be truncated in search results.`,
    'SEO medium',
    'SEO',
    { description, length: description.length },
    `Consider shortening the meta description to around ${CONFIG.maxDescriptionLength} characters.`
  );
}

      if (noindex) {
  addIssue(
    aemMode.isPublishLikely ? 'critical' : 'medium',
    'Page has noindex',
    'Robots metadata includes noindex. Verify whether this page should be indexed.',
    aemMode.isPublishLikely ? 'Indexing critical' : 'Indexing review',
    'SEO',
    { robots },
    'Remove noindex from publish pages that should be indexed. Keep it only if search exclusion is intentional.',
    aemMode.isPublishLikely
  );
}

if (nofollow) {
  addIssue(
    'medium',
    'Page has nofollow',
    'Robots metadata includes nofollow. Verify whether this is intentional.',
    'SEO medium',
    'SEO',
    { robots },
    'Use nofollow only when links on the page should not pass crawling or ranking signals.'
  );
}

      if (!canonical) {
  addIssue(
    'medium',
    'Missing canonical',
    'Add a canonical URL to reduce duplicate content risk.',
    'SEO medium',
    'SEO',
    null,
    'Add a canonical link pointing to the preferred public URL for this page.'
  );
} else if (!canonicalInfo.valid) {
  addIssue(
    'medium',
    'Invalid canonical',
    'A canonical tag exists but does not appear to be a valid URL.',
    'SEO medium',
    'SEO',
    { canonicalRaw: canonicalInfo.raw },
    'Use a valid absolute or root-relative canonical URL.'
  );
} else {
  try {
    const canonicalUrl = new URL(canonical);

    if (!canonicalMatchesCurrent) {
      addIssue(
        'low',
        'Canonical differs from current URL',
        'Verify that the canonical points to the intended URL.',
        'SEO low / medium',
        'SEO',
        {
          currentUrl: location.href,
          canonical
        },
        'Confirm that the canonical URL is the intended indexable version of this page.'
      );
    }

    if (canonicalUrl.protocol !== 'https:') {
      addIssue(
        'medium',
        'Canonical is not HTTPS',
        'The canonical URL does not use HTTPS.',
        'SEO medium',
        'SEO',
        { canonical },
        'Use HTTPS canonical URLs for production pages.'
      );
    }

    if (canonicalUrl.search) {
      addIssue(
        'low',
        'Canonical contains query parameters',
        'The canonical URL contains query parameters.',
        'SEO low',
        'SEO',
        { canonical },
        'Verify that query parameters in the canonical URL are intentional.'
      );
    }
  } catch {
    // Already handled by canonicalInfo.valid.
  }
}

      if (!viewport) {
  addIssue(
    'high',
    'Missing viewport',
    'Add a viewport meta tag for proper responsive behavior.',
    'Mobile high',
    'SEO',
    null,
    'Add <meta name="viewport" content="width=device-width, initial-scale=1">.'
  );
}

if (!document.documentElement.lang) {
  addIssue(
    'medium',
    'Missing html lang',
    'Define the lang attribute on the <html> element.',
    'Accessibility / SEO medium',
    'Accessibility',
    null,
    'Add a valid lang attribute to the <html> element, for example <html lang="en">.'
  );
}

if (location.href.length > CONFIG.longUrlLimit) {
  addIssue(
    'low',
    'Long URL',
    'The URL is long; consider a cleaner and more readable URL.',
    'SEO low',
    'SEO',
    {
      url: location.href,
      length: location.href.length
    },
    'Consider using a shorter, descriptive URL if this is a public landing page.'
  );
}

if (wordCount < CONFIG.minWordCount) {
  addIssue(
    'medium',
    'Thin content',
    'The page appears to have limited textual content.',
    'SEO / content medium',
    'Content',
    { wordCount },
    'Review whether the page has enough meaningful copy to satisfy user intent and search expectations.'
  );
}

      if (h1s.length === 0) {
  addIssue(
    'high',
    'Missing H1',
    'Add a visible H1 to improve SEO and accessibility structure.',
    'SEO high',
    'SEO',
    null,
    'Add one clear, visible H1 that describes the main topic of the page.'
  );
}

if (h1s.length > 1) {
  addIssue(
    'medium',
    'Multiple H1 elements',
    'Review multiple visible H1 elements.',
    'SEO medium',
    'SEO',
    h1s.map(h => ({
      selector: getSelector(h),
      text: getText(h, 200),
      inViewport: isInViewport(h)
    })).slice(0, CONFIG.maxExamples),
    'Use one primary H1 where possible, and use H2/H3 for subsections.'
  );
}

if (headingJumps.length > 0) {
  addIssue(
    'low',
    'Heading hierarchy jumps',
    `${headingJumps.length} heading hierarchy jump(s) were detected, such as H2 to H4.`,
    'Accessibility / structure low',
    'Accessibility',
    headingJumps.slice(0, CONFIG.maxExamples),
    'Avoid skipping heading levels where possible. Use headings to represent document structure.'
  );
}
      if (invalidHreflang.length > 0) {
  addIssue(
    'medium',
    'Invalid hreflang URLs',
    `${invalidHreflang.length} hreflang URL(s) appear invalid.`,
    'International SEO medium',
    'SEO',
    invalidHreflang.slice(0, CONFIG.maxExamples),
    'Use valid absolute URLs for hreflang alternate links.'
  );
}

if (hreflang.length > 0 && !hasXDefaultHreflang) {
  addIssue(
    'low',
    'Missing x-default hreflang',
    'hreflang alternates were detected, but no x-default alternate was found.',
    'International SEO low',
    'SEO',
    hreflang.slice(0, CONFIG.maxExamples),
    'Consider adding x-default for international page sets when appropriate.'
  );
}

      if (imagesWithoutAlt.length > 0) {
  addIssue(
    'medium',
    'Images missing alt attribute',
    `Add alt attributes to ${imagesWithoutAlt.length} visible image(s). If decorative, use alt="".`,
    'Accessibility medium',
    'Accessibility',
    imagesWithoutAlt.slice(0, CONFIG.maxExamples),
    'Add meaningful alt text for informative images. Use alt="" only for decorative images.'
  );
}

if (decorativeImages.length > 0) {
  addIssue(
    'info',
    'Decorative images detected',
    `${decorativeImages.length} image(s) use alt="". Review manually to confirm they are decorative.`,
    'Accessibility low',
    'Accessibility',
    decorativeImages.slice(0, CONFIG.maxExamples),
    'Confirm that images with empty alt are truly decorative and do not convey important information.'
  );
}

if (inputsWithoutLabel.length > 0) {
  addIssue(
    'high',
    'Inputs without accessible label',
    `Add a visible label, aria-label, or aria-labelledby to ${inputsWithoutLabel.length} input(s). Placeholder text alone is not a sufficient accessible label.`,
    'Accessibility high',
    'Accessibility',
    inputsWithoutLabel.slice(0, CONFIG.maxExamples),
    'Add a programmatic label for every form control using <label>, aria-label, or aria-labelledby.'
  );
}

if (buttonsWithoutText.length > 0) {
  addIssue(
    'high',
    'Buttons without accessible name',
    `${buttonsWithoutText.length} button(s) do not have an accessible name.`,
    'Accessibility high',
    'Accessibility',
    buttonsWithoutText.slice(0, CONFIG.maxExamples),
    'Add visible text, aria-label, or accessible SVG/title text to each button.'
  );
}

if (linksWithoutText.length > 0) {
  addIssue(
    'medium',
    'Links without text',
    `Review ${linksWithoutText.length} visible link(s) without accessible text.`,
    'Accessibility medium',
    'Accessibility',
    linksWithoutText.slice(0, CONFIG.maxExamples),
    'Ensure every link has meaningful accessible text or an aria-label.'
  );
}
      if (links.length > 20 && skipLinks.length === 0) {
  addIssue(
    'low',
    'No skip link detected',
    'No skip-to-main-content link was detected on a page with many links.',
    'Accessibility low',
    'Accessibility',
    null,
    'Consider adding a skip link to help keyboard and screen reader users reach the main content faster.'
  );
}
      
      if (ctaCandidates.length === 0) {
        addIssue('medium', 'No clear CTAs detected', 'No clear call-to-action was detected. Review whether the page has a visible primary action.', 'UX / conversion medium');
      }

      if (largeImages.length > 0) {
        addIssue('medium', 'Large images', `Optimize ${largeImages.length} large image(s) to improve performance.`, 'Performance medium');
      }

      if (oversizedImages.length > 0) {
        addIssue('medium', 'Oversized images', `${oversizedImages.length} image(s) are much larger than their rendered size.`, 'Performance medium');
      }

      if (imagesWithoutSrcset.length > 0) {
        addIssue('low', 'Large images without srcset', `${imagesWithoutSrcset.length} large image(s) do not use srcset.`, 'Performance low / medium');
      }
      if (lazyImagesInViewport.length > 0) {
  addIssue(
    'medium',
    'Lazy-loaded images in viewport',
    `${lazyImagesInViewport.length} image(s) in the initial viewport use loading="lazy".`,
    'Performance / LCP medium',
    'Performance',
    lazyImagesInViewport.slice(0, CONFIG.maxExamples),
    'Avoid lazy-loading likely LCP images above the fold.'
  );
}

if (imagesWithoutDimensions.length > 0) {
  addIssue(
    'low',
    'Images without explicit dimensions',
    `${imagesWithoutDimensions.length} image(s) do not define width and height attributes.`,
    'Performance / CLS low',
    'Performance',
    imagesWithoutDimensions.slice(0, CONFIG.maxExamples),
    'Add width and height attributes, or reserve layout space with CSS aspect-ratio.'
  );
}
      if (autoplayVideosWithoutMuted.length > 0) {
  addIssue(
    'medium',
    'Autoplay videos without muted',
    `${autoplayVideosWithoutMuted.length} autoplay video(s) do not appear to be muted.`,
    'UX / performance medium',
    'Performance',
    autoplayVideosWithoutMuted.slice(0, CONFIG.maxExamples).map(video => ({
      selector: getSelector(video),
      src: video.currentSrc || video.src || ''
    })),
    'Mute autoplay videos or avoid autoplay unless necessary.'
  );
}

      if (externalBlankWithoutRel.length > 0) {
        addIssue('medium', 'Unsafe external links', `Add rel="noopener noreferrer" to ${externalBlankWithoutRel.length} external link(s) using target="_blank".`, 'Security medium');
      }

      if (javascriptLinks.length > 0) {
  addIssue(
    'low',
    'javascript: links',
    `${javascriptLinks.length} link(s) use href="javascript:".`,
    'Maintainability / accessibility low',
    'Accessibility',
    javascriptLinks.slice(0, CONFIG.maxExamples),
    'Avoid javascript: href values. Use real links or buttons depending on the intended behavior.'
  );
}

      if (jsonLd.length === 0) {
        addIssue('info', 'No structured data', 'Consider adding JSON-LD structured data when relevant.', 'Enhanced SEO low');
      }

      const validJsonLdCount = jsonLd.filter(item => item.valid).length;
      const invalidJsonLdCount = jsonLd.filter(item => !item.valid).length;

      if (invalidJsonLdCount > 0) {
        addIssue('high', 'Invalid JSON-LD', `${invalidJsonLdCount} invalid JSON-LD block(s) were found.`, 'SEO high');
      }

      if (mainLandmarks.length === 0) {
  addIssue(
    'medium',
    'Missing main landmark',
    'Add one visible <main> element.',
    'Accessibility medium',
    'Accessibility',
    null,
    'Add a single visible <main> landmark that contains the primary page content.'
  );
}

if (mainLandmarks.length > 1) {
  addIssue(
    'medium',
    'Multiple main landmarks',
    'More than one visible <main> element was detected.',
    'Accessibility medium',
    'Accessibility',
    mainLandmarks.map(el => ({
      selector: getSelector(el),
      text: truncate(getText(el), 120),
      inViewport: isInViewport(el)
    })).slice(0, CONFIG.maxExamples),
    'Use only one primary <main> landmark per page unless there is a very specific reason.'
  );
}

if (iframesWithoutTitle.length > 0) {
  addIssue(
    'medium',
    'Iframes without title',
    `Add title attributes to ${iframesWithoutTitle.length} iframe(s).`,
    'Accessibility medium',
    'Accessibility',
    iframesWithoutTitle.slice(0, CONFIG.maxExamples),
    'Add a concise title attribute that describes the iframe content or purpose.'
  );
}

if (positiveTabindex.length > 0) {
  addIssue(
    'low',
    'Positive tabindex',
    `Avoid positive tabindex on ${positiveTabindex.length} element(s).`,
    'Accessibility low',
    'Accessibility',
    positiveTabindex.slice(0, CONFIG.maxExamples),
    'Use the natural DOM order for keyboard navigation. Avoid tabindex values greater than 0.'
  );
}
      if (focusableInsideAriaHidden.length > 0) {
  addIssue(
    'high',
    'Focusable elements inside aria-hidden containers',
    `${focusableInsideAriaHidden.length} focusable element(s) were found inside aria-hidden="true" containers.`,
    'Accessibility high',
    'Accessibility',
    focusableInsideAriaHidden.slice(0, CONFIG.maxExamples),
    'Remove focusable elements from aria-hidden containers or avoid hiding interactive content from assistive technologies.'
  );
}

if (invalidAriaLabelledby.length > 0) {
  addIssue(
    'high',
    'Invalid aria-labelledby references',
    `${invalidAriaLabelledby.length} element(s) reference missing aria-labelledby IDs.`,
    'Accessibility high',
    'Accessibility',
    invalidAriaLabelledby.slice(0, CONFIG.maxExamples),
    'Ensure every ID referenced by aria-labelledby exists in the DOM.'
  );
}

if (invalidAriaDescribedby.length > 0) {
  addIssue(
    'medium',
    'Invalid aria-describedby references',
    `${invalidAriaDescribedby.length} element(s) reference missing aria-describedby IDs.`,
    'Accessibility medium',
    'Accessibility',
    invalidAriaDescribedby.slice(0, CONFIG.maxExamples),
    'Ensure every ID referenced by aria-describedby exists in the DOM.'
  );
}

if (invalidRoles.length > 0) {
  addIssue(
    'medium',
    'Invalid ARIA roles',
    `${invalidRoles.length} element(s) use invalid or unsupported ARIA role values.`,
    'Accessibility medium',
    'Accessibility',
    invalidRoles.slice(0, CONFIG.maxExamples),
    'Use valid ARIA roles only, and prefer semantic HTML where possible.'
  );
}

   if (genericLinks.length > 0) {
     addIssue(
      'low',
      'Generic link text',
      `${genericLinks.length} link(s) use generic text such as "read more", "more", or "click here".`,
      'Accessibility / UX low',
      'Accessibility',
      genericLinks.slice(0, CONFIG.maxExamples),
      'Use descriptive link text that explains the link destination or purpose.'
    );
  }

   if (suspiciousAltImages.length > 0) {
    addIssue(
      'low',
      'Suspicious image alt text',
      `${suspiciousAltImages.length} image(s) have alt text that may be filename-like or non-descriptive.`,
      'Accessibility low',
      'Accessibility',
       suspiciousAltImages.slice(0, CONFIG.maxExamples),
      'Replace filename-like alt text with meaningful alternative text, or use alt="" for decorative images.'
    );
  }

      if (externalScripts.length > CONFIG.manyExternalScriptsLimit) {
        addIssue('low', 'Many external scripts', `${externalScripts.length} external scripts were detected.`, 'Performance low / medium');
      }

      if (emptyContainers.length > 0) {
        addIssue(
          'low',
          'Visible empty containers',
          `${emptyContainers.length} visible container(s) appear to be empty.`,
          'Maintainability / UX low'
        );
      }

      if (deepContainers.length > 0) {
        addIssue(
          'low',
          'Deep DOM nesting',
          `${deepContainers.length} container(s) have high DOM depth.`,
          'Performance / maintainability low'
        );
      }

      if (crowdedContainers.length > 0) {
        addIssue(
          'low',
          'Crowded containers',
          `${crowdedContainers.length} container(s) have ${CONFIG.crowdedContainerThreshold} or more visible children.`,
          'Maintainability low'
        );
      }

      if (horizontalOverflowContainers.length > 0) {
        addIssue(
          'medium',
          'Potential horizontal overflow',
          `${horizontalOverflowContainers.length} container(s) have horizontal scroll overflow.`,
          'Responsive UX medium'
        );
      }

if (clickableDivsWithoutRole.length > 0) {
  addIssue(
    'medium',
    'Clickable divs without interactive role',
    `${clickableDivsWithoutRole.length} clickable div(s) do not have an interactive role.`,
    'Accessibility medium',
    'Accessibility',
    clickableDivsWithoutRole.slice(0, CONFIG.maxExamples),
    'Use native <button> or <a> elements when possible. If a div must be interactive, add the correct role, keyboard handling, and accessible name.'
  );
}

      if (highZIndexContainers.length > 0) {
        addIssue(
          'info',
          'High z-index containers',
          `${highZIndexContainers.length} container(s) have a high z-index.`,
          'Layout debugging low'
        );
      }

      const severityOrder = {
        critical: 0,
        high: 1,
        medium: 2,
        low: 3,
        info: 4
      };

issues.sort((a, b) => severityOrder[a.severity] - severityOrder[b.severity]);

const issueCounts = issues.reduce((acc, issue) => {
  const severity = issue.severity || 'unknown';
  const category = issue.category || 'General';

  acc.bySeverity[severity] = (acc.bySeverity[severity] || 0) + 1;
  acc.byCategory[category] = (acc.byCategory[category] || 0) + 1;

  if (issue.blocking) {
    acc.blocking += 1;
  }

  return acc;
}, {
  bySeverity: {},
  byCategory: {},
  blocking: 0
});

const seoScore = calculateScore(issues);
const publishReadiness = getPublishReadiness(issues);

      const result = {
        tool: {
          name: 'AEM Page Health Check',
          version: CONFIG.version
        },

        meta: {
          analyzedAt: new Date().toISOString(),
          url: location.href,
          title,
          lang: document.documentElement.lang || null,
          viewportSize: {
            width: window.innerWidth,
            height: window.innerHeight
          }
        },

        aem: {
  mode: aemMode,
  clientLibs: aemClientLibs,
  dataLayer: aemDataLayer,
  urls: aemUrls,
  authoringLeakage: aemAuthoringLeakage,
  damAssets: aemDamAssets,
  totalComponents: aemComponentInfo.length,
  totalContainers: aemContainers.length,
  totalPlaceholders: aemPlaceholders.length,
  totalEmptyComponents: aemEmptyComponents.length,
  totalDeepComponents: aemDeepComponents.length,
  totalResponsiveGrids: aemResponsiveGrids.length,
  totalCoreComponents: aemCoreComponents.length,
  mostUsedComponents: aemMostUsedComponents,
  components: aemComponentInfo.slice(0, CONFIG.maxExamples),
  containers: aemContainers.slice(0, CONFIG.maxExamples),
  placeholders: aemPlaceholders.slice(0, CONFIG.maxExamples),
  emptyComponents: aemEmptyComponents.slice(0, CONFIG.maxExamples),
  deepComponents: aemDeepComponents.slice(0, CONFIG.maxExamples),
  responsiveGrids: aemResponsiveGrids.slice(0, CONFIG.maxExamples)
},

publishReadiness,

publishGate: {
  status: issueCounts.blocking > 0
    ? 'not-ready'
    : ((issueCounts.bySeverity.critical || 0) > 0 || (issueCounts.bySeverity.high || 0) > 0)
      ? 'review'
      : 'ready',
  blockingIssues: issueCounts.blocking,
  criticalIssues: issueCounts.bySeverity.critical || 0,
  highIssues: issueCounts.bySeverity.high || 0,
  mediumIssues: issueCounts.bySeverity.medium || 0
},

issueCounts,

health: {
  score: seoScore,
  status: getScoreStatus(seoScore)
},

metadata: metadataAnalysis,
        
        seo: {
          score: seoScore,
          status: getScoreStatus(seoScore),
          title: {
            value: title,
            length: title.length
          },
          description: {
            value: description,
            length: description ? description.length : 0
          },
          canonical,
          canonicalRaw: canonicalInfo.raw,
          canonicalValid: canonicalInfo.valid,
          canonicalMatchesCurrent,
          robots,
          robotsTags,
          noindex,
          nofollow,
          viewport,
          lang: document.documentElement.lang || null,
          urlLength: location.href.length,
          h1Count: h1s.length,
          h1Texts: h1s.map(h => getText(h, 300)),
          headingJumps,
          ogTags,
          twitterTags,
          hreflang,
          invalidHreflang,
          hasXDefaultHreflang,
          jsonLd: {
            total: jsonLd.length,
            valid: validJsonLdCount,
            invalid: invalidJsonLdCount,
            items: jsonLd
          }
        },

        content: {
          wordCount,
          mainTexts
        },

        summary: {
          headings: headings.length,
          h1Count: h1s.length,
          textBlocks: textBlocks.length,
          images: images.length,
          links: links.length,
          internalLinks: internalLinks.length,
          externalLinks: externalLinks.length,
          buttons: buttons.length,
          inputs: inputs.length,
          forms: forms.length,
          sections: sections.length,
          ctaCandidates: ctaCandidates.length,
          containers: containerInfo.length,
          semanticContainers: semanticContainers.length,
          genericContainers: genericContainers.length,
          flexContainers: flexContainers.length,
          gridContainers: gridContainers.length,
          aemComponents: aemComponentInfo.length,
          aemContainers: aemContainers.length,
          aemPlaceholders: aemPlaceholders.length,
          aemResponsiveGrids: aemResponsiveGrids.length,
          issues: {
            total: issues.length,
            imagesWithoutAlt: imagesWithoutAlt.length,
            decorativeImages: decorativeImages.length,
            inputsWithoutLabel: inputsWithoutLabel.length,
            linksWithoutText: linksWithoutText.length,
            buttonsWithoutText: buttonsWithoutText.length,
            largeImages: largeImages.length,
            oversizedImages: oversizedImages.length,
            imagesWithoutSrcset: imagesWithoutSrcset.length,
            externalBlankWithoutRel: externalBlankWithoutRel.length,
            javascriptLinks: javascriptLinks.length,
            lazyImagesInViewport: lazyImagesInViewport.length,
            imagesWithoutDimensions: imagesWithoutDimensions.length,
            suspiciousAltImages: suspiciousAltImages.length,
            genericLinks: genericLinks.length,
            focusableInsideAriaHidden: focusableInsideAriaHidden.length,
            invalidAriaLabelledby: invalidAriaLabelledby.length,
            invalidAriaDescribedby: invalidAriaDescribedby.length,
            invalidRoles: invalidRoles.length,
            emptyContainers: emptyContainers.length,
            deepContainers: deepContainers.length,
            crowdedContainers: crowdedContainers.length,
            horizontalOverflowContainers: horizontalOverflowContainers.length,
            clickableDivsWithoutRole: clickableDivsWithoutRole.length,
            highZIndexContainers: highZIndexContainers.length
          }
        },

        containerSummary: {
          total: containerInfo.length,
          semantic: semanticContainers.length,
          generic: genericContainers.length,
          flex: flexContainers.length,
          grid: gridContainers.length,
          emptyCount: emptyContainers.length,
          deepCount: deepContainers.length,
          crowdedCount: crowdedContainers.length,
          horizontalOverflowCount: horizontalOverflowContainers.length,
          clickableDivsWithoutRoleCount: clickableDivsWithoutRole.length,
          highZIndexCount: highZIndexContainers.length,
          empty: emptyContainers.slice(0, CONFIG.maxExamples),
          deep: deepContainers.slice(0, CONFIG.maxExamples),
          crowded: crowdedContainers.slice(0, CONFIG.maxExamples),
          horizontalOverflow: horizontalOverflowContainers.slice(0, CONFIG.maxExamples),
          clickableDivsWithoutRole: clickableDivsWithoutRole.slice(0, CONFIG.maxExamples),
          highZIndex: highZIndexContainers.slice(0, CONFIG.maxExamples),
          sample: containerInfo.slice(0, CONFIG.maxExamples)
        },

        pageStructure,
        headingOutline,
        ctaCandidates,
        formsSummary,

        mediaSummary: {
  imagesTotal: images.length,
  imagesWithoutAlt: imagesWithoutAlt.slice(0, CONFIG.maxExamples),
  decorativeImages: decorativeImages.slice(0, CONFIG.maxExamples),
  largeImages: largeImages.slice(0, CONFIG.maxExamples),
  oversizedImages: oversizedImages.slice(0, CONFIG.maxExamples),
  imagesWithoutSrcset: imagesWithoutSrcset.slice(0, CONFIG.maxExamples),
  lazyImagesCount: lazyImages.length,
  lazyImagesInViewportCount: lazyImagesInViewport.length,
  imagesWithoutDimensionsCount: imagesWithoutDimensions.length,
  lazyImagesInViewport: lazyImagesInViewport.slice(0, CONFIG.maxExamples),
  imagesWithoutDimensions: imagesWithoutDimensions.slice(0, CONFIG.maxExamples),
  suspiciousAltImages: suspiciousAltImages.slice(0, CONFIG.maxExamples),
  sampleImages: imageInfo.slice(0, CONFIG.maxExamples)
},

        linkSummary: {
         total: links.length,
         internal: internalLinks.length,
         external: externalLinks.length,
         externalHosts,
         genericLinksCount: genericLinks.length,
         sampleInternalLinks: internalLinks.slice(0, CONFIG.maxExamples),
         sampleExternalLinks: externalLinks.slice(0, CONFIG.maxExamples),
         linksWithoutText: linksWithoutText.slice(0, CONFIG.maxExamples),
         genericLinks: genericLinks.slice(0, CONFIG.maxExamples),
         externalBlankWithoutRel: externalBlankWithoutRel.slice(0, CONFIG.maxExamples),
         javascriptLinks: javascriptLinks.slice(0, CONFIG.maxExamples)
        },

        inputSummary: {
          total: inputs.length,
          inputsWithoutLabel: inputsWithoutLabel.slice(0, CONFIG.maxExamples),
          sampleInputs: inputInfo.slice(0, CONFIG.maxExamples)
        },

        buttonSummary: {
          total: buttons.length,
          buttonsWithoutText: buttonsWithoutText.slice(0, CONFIG.maxExamples),
          sampleButtons: buttonInfo.slice(0, CONFIG.maxExamples)
        },
        accessibilityCoverage: {
  imagesTotal: images.length,
  imagesWithAltAttribute: images.length - imagesWithoutAlt.length,
  imagesWithoutAltAttribute: imagesWithoutAlt.length,
  decorativeImagesCount: decorativeImages.length,

  inputsTotal: inputs.length,
  inputsWithAccessibleLabel: inputs.length - inputsWithoutLabel.length,
  inputsWithoutAccessibleLabel: inputsWithoutLabel.length,

  buttonsTotal: buttons.length,
  buttonsWithAccessibleName: buttons.length - buttonsWithoutText.length,
  buttonsWithoutAccessibleName: buttonsWithoutText.length,

  linksTotal: links.length,
  linksWithAccessibleText: links.length - linksWithoutText.length,
  linksWithoutAccessibleText: linksWithoutText.length,

  iframesTotal: iframes.length,
  iframesWithTitle: iframesWithTitle.length,
  iframesWithoutTitle: iframesWithoutTitle.length,

  mainLandmarks: mainLandmarks.length,
  skipLinksCount: skipLinks.length,

  ariaReferenceErrors:
    invalidAriaLabelledby.length +
    invalidAriaDescribedby.length,

  invalidAriaLabelledbyCount: invalidAriaLabelledby.length,
  invalidAriaDescribedbyCount: invalidAriaDescribedby.length,
  invalidRolesCount: invalidRoles.length,
  positiveTabindexCount: positiveTabindex.length,
  focusableInsideAriaHiddenCount: focusableInsideAriaHidden.length,

  genericLinksCount: genericLinks.length,
  suspiciousAltImagesCount: suspiciousAltImages.length,

  iframesWithTitleItems: iframesWithTitle.slice(0, CONFIG.maxExamples)
},

        accessibility: {
  mainLandmarks: mainLandmarks.length,

  buttonsWithoutTextCount: buttonsWithoutText.length,
  iframesWithoutTitleCount: iframesWithoutTitle.length,
  positiveTabindexCount: positiveTabindex.length,
  focusableInsideAriaHiddenCount: focusableInsideAriaHidden.length,
  invalidAriaLabelledbyCount: invalidAriaLabelledby.length,
  invalidAriaDescribedbyCount: invalidAriaDescribedby.length,
  invalidRolesCount: invalidRoles.length,
  genericLinksCount: genericLinks.length,
  skipLinksCount: skipLinks.length,       
  suspiciousAltImagesCount: suspiciousAltImages.length,

  buttonsWithoutText: buttonsWithoutText.slice(0, CONFIG.maxExamples),
  iframesWithoutTitle: iframesWithoutTitle.slice(0, CONFIG.maxExamples),
  positiveTabindex: positiveTabindex.slice(0, CONFIG.maxExamples),
  focusableInsideAriaHidden: focusableInsideAriaHidden.slice(0, CONFIG.maxExamples),
  invalidAriaLabelledby: invalidAriaLabelledby.slice(0, CONFIG.maxExamples),
  invalidAriaDescribedby: invalidAriaDescribedby.slice(0, CONFIG.maxExamples),
  invalidRoles: invalidRoles.slice(0, CONFIG.maxExamples),
  genericLinks: genericLinks.slice(0, CONFIG.maxExamples),
  skipLinks: skipLinks.slice(0, CONFIG.maxExamples),
  suspiciousAltImages: suspiciousAltImages.slice(0, CONFIG.maxExamples)
},
        security: {
  sensitiveUrlParamsCount: sensitiveUrlParams.length,
  sensitiveUrlParams: sensitiveUrlParams
    .slice(0, CONFIG.maxExamples)
    .map(redactSensitiveText)
},

        performance: {
          scripts: {
            total: scripts.length,
            external: externalScripts.length
          },
          stylesheets: {
            total: stylesheets.length
          },
          preloads: {
            total: preloads.length,
            items: preloads.slice(0, CONFIG.maxExamples).map(link => ({
              as: link.getAttribute('as') || null,
              href: link.href || null
            }))
          },
          videos: {
            total: videos.length,
            autoplay: videos.filter(video => video.autoplay || video.hasAttribute('autoplay')).length,
            autoplayWithoutMuted: autoplayVideosWithoutMuted.length,
            autoplayWithoutMutedItems: autoplayVideosWithoutMuted.slice(0, CONFIG.maxExamples).map(video => ({
            selector: getSelector(video),
            src: video.currentSrc || video.src || ''
            }))
            }  
        },

        issues,
        recommendations: issues.map(issue => issue.description)
      };

      window[CONFIG.resultKey] = result;
      window.__AEM_PAGE_ANALYSIS_RESULT__ = result;

      window.downloadAemPageAnalysisJson = function () {
        const data = window[CONFIG.resultKey] || window.__AEM_PAGE_ANALYSIS_RESULT__;
        if (!data) return;

        downloadFile(
          `aem-page-health-check-${Date.now()}.json`,
          JSON.stringify(data, null, 2),
          'application/json'
        );
      };

      window.downloadAemPageAnalysisHtml = function () {
        const data = window[CONFIG.resultKey] || window.__AEM_PAGE_ANALYSIS_RESULT__;
        if (!data) return;

        downloadFile(
          `aem-page-health-check-report-${Date.now()}.html`,
          makeStaticHtmlReport(data),
          'text/html'
        );
      };

      window.downloadAemPageAnalysisCopilotPrompt = function () {
        const data = window[CONFIG.resultKey] || window.__AEM_PAGE_ANALYSIS_RESULT__;
        if (!data) return;

        downloadFile(
          `aem-page-health-check-copilot-prompt-${Date.now()}.txt`,
          makeCopilotPrompt(data),
          'text/plain'
        );
      };

      window.copyAemPageAnalysisCopilotPrompt = async function () {
        const data = window[CONFIG.resultKey] || window.__AEM_PAGE_ANALYSIS_RESULT__;
        if (!data) return false;

        return copyText(makeCopilotPrompt(data));
      };

      window.openAemPageAnalysisCopilot = async function () {
        const data = window[CONFIG.resultKey] || window.__AEM_PAGE_ANALYSIS_RESULT__;

        if (data) {
          await copyText(makeCopilotPrompt(data));
        }

        window.open(CONFIG.copilotUrl, '_blank', 'noopener,noreferrer');
      };

      window.resetAemPageAnalysis = resetState;

      renderPanel(result);

      window[CONFIG.runningKey] = false;
      window[CONFIG.doneKey] = true;
      sessionStorage.setItem(CONFIG.lockKey, '1');
    } catch (error) {
      window[CONFIG.runningKey] = false;
      window[CONFIG.doneKey] = false;
      sessionStorage.removeItem(CONFIG.lockKey);
      sessionStorage.removeItem(`${CONFIG.lockKey}_time`);
      console.error('Error running AEM Page Analysis:', error);
      renderErrorPanel(error);
    }
  }

  if (!CONFIG.forceRun) {
    const lastRun = Number(sessionStorage.getItem(`${CONFIG.lockKey}_time`) || 0);

    if (now - lastRun < CONFIG.debounceMs) return;

    if (window[CONFIG.runningKey] === true) return;

    const existingPanel = document.getElementById(CONFIG.panelId);

    if (existingPanel) {
      existingPanel.style.display = 'block';
      return;
    }

    if (window[CONFIG.doneKey] === true && window[CONFIG.resultKey]) {
      renderPanel(window[CONFIG.resultKey]);
      return;
    }
  }

  window[CONFIG.runningKey] = true;
  sessionStorage.setItem(`${CONFIG.lockKey}_time`, String(now));

  runAnalysis();
})();
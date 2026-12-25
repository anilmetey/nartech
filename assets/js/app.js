(() => {
  const root = document.documentElement;
  const ruCopy = window.nartechRussianTranslations || {};
  const ruParagraphs = window.nartechRussianParagraphs || {};
  const originalTextNodes = new WeakMap();
  const statusCopy = {
    sent: { tr: 'Gönderildi', en: 'Sent', ru: 'Отправлено' },
    failed: { tr: 'Gönderilemedi', en: 'Could not send', ru: 'Не удалось отправить' },
    draftOpened: {
      tr: 'E-posta taslağı açıldı. Göndermek için e-posta uygulamanızda Gönder’e basın.',
      en: 'Email draft opened. Press Send in your email app to send it.',
      ru: 'Черновик письма открыт. Чтобы отправить его, нажмите «Отправить» в почтовом приложении.',
    },
  };
  const setStatus = (element, key) => {
    element.dataset.statusKey = key;
    element.textContent = statusCopy[key][root.dataset.language] || '';
  };

  const languageFromUrl = () => {
    const match = window.location.pathname.match(/^\/(en|ru)(?:\/|$)/i);
    return match ? match[1].toLowerCase() : null;
  };
  const selectedLanguage = () => {
    const urlLanguage = languageFromUrl();
    if (urlLanguage) return urlLanguage;
    try { return localStorage.getItem('nartech-language') || 'en'; }
    catch { return 'en'; }
  };
  const updateLanguageUrl = language => {
    if (!['http:', 'https:'].includes(window.location.protocol)) return;
    if (!/(^|\.)nartech\.com\.tr$/i.test(window.location.hostname)) return;
    const url = new URL(window.location.href);
    let pathname = url.pathname.replace(/^\/(?:en|ru)(?=\/|$)/i, '') || '/';
    if (pathname.toLowerCase() === '/index.html' || pathname.toLowerCase() === '/index') pathname = '/';
    else pathname = pathname.replace(/\.html$/i, '');
    url.pathname = language === 'tr'
      ? pathname
      : `/${language}${pathname === '/' ? '/' : pathname}`;
    try { window.history.replaceState(window.history.state, '', url); }
    catch { /* Keep language switching functional if the host disallows URL updates. */ }
  };
  const prepareRussianContent = () => {
    if (document.documentElement.dataset.ruContentReady === 'true') return;
    document.querySelectorAll('.lang-en').forEach(source => {
      if (source.parentElement?.closest('.lang-en')) return;
      const translated = source.cloneNode(true);
      translated.classList.remove('lang-en');
      translated.classList.add('lang-ru');
      const russianNavLabels = {
        'Who We Are': 'О компании',
        'About Us': 'О компании',
        'What We Do': 'Что делаем',
        Products: 'Товары',
      };
      const navigationLabel = source.textContent.trim();
      if (source.closest('#site-nav') && russianNavLabels[navigationLabel]) {
        translated.textContent = russianNavLabels[navigationLabel];
      }
      translated.querySelectorAll('[id]').forEach(element => element.removeAttribute('id'));
      if (translated.matches('[data-count-up]')) {
        translated.dataset.countPrefix = 'Более ';
        translated.dataset.countSuffix = ' лет';
        translated.textContent = `Более ${translated.dataset.countUp} лет`;
      }
      translated.querySelectorAll('[data-count-up]').forEach(element => {
        element.dataset.countPrefix = 'Более ';
        element.dataset.countSuffix = ' лет';
        element.textContent = `Более ${element.dataset.countUp} лет`;
      });
      const applyParagraphOverrides = container => {
        const candidates = container.matches('p') ? [container] : [...container.querySelectorAll('p')];
        candidates.forEach(p => {
          const normalized = p.innerHTML.replace(/&nbsp;|[\s\u00a0]+/g, ' ').trim();
          if (normalized in ruParagraphs) {
            p.innerHTML = ruParagraphs[normalized];
            p.dataset.ruParagraphTranslated = 'true';
          }
        });
      };
      applyParagraphOverrides(translated);
      const walker = document.createTreeWalker(translated, NodeFilter.SHOW_TEXT);
      const nodesToTranslate = [];
      let current;
      while ((current = walker.nextNode())) {
        if (!current.parentElement?.closest('[data-ru-paragraph-translated="true"]')) {
          nodesToTranslate.push(current);
        }
      }
      nodesToTranslate.forEach(node => {
        const original = node.nodeValue;
        const trimmed = original.trim();
        if (!trimmed || !(trimmed in ruCopy)) return;
        const sourceId = node.parentElement?.closest('[data-source]')?.dataset.source;
        const sourceOverrides = {
          'Products (3).docx:180': {
            The: '',
            'ATEX-Certified': 'Сертифицированная по ATEX',
            'Retractable Grounding Reel (RGR)': 'катушка заземления с автоматической намоткой (RGR)',
          },
        };
        const contextTranslation = sourceOverrides[sourceId]?.[trimmed] ?? ruCopy[trimmed];
        const leading = original.match(/^\s*/)?.[0] || '';
        const trailing = original.match(/\s*$/)?.[0] || '';
        node.nodeValue = `${leading}${contextTranslation}${trailing}`;
      });
      translated.querySelectorAll('[data-ru-paragraph-translated]').forEach(el => el.removeAttribute('data-ru-paragraph-translated'));
      if (translated.hasAttribute('data-ru-paragraph-translated')) translated.removeAttribute('data-ru-paragraph-translated');
      source.after(translated);
    });
    document.querySelectorAll('[data-title-en]').forEach(element => {
      element.dataset.titleRu = ruCopy[element.dataset.titleEn] || element.dataset.titleEn;
    });
    document.querySelectorAll('[data-aria-en]').forEach(element => {
      element.dataset.ariaRu = ruCopy[element.dataset.ariaEn] || element.dataset.ariaEn;
    });
    document.querySelectorAll('[data-alt-en]').forEach(element => {
      element.dataset.altRu = ruCopy[element.dataset.altEn] || element.dataset.altEn;
    });
    document.querySelectorAll('[data-open-label-en]').forEach(element => {
      element.dataset.openLabelRu = ruCopy[element.dataset.openLabelEn] || 'Открыть меню';
      element.dataset.closeLabelRu = ruCopy[element.dataset.closeLabelEn] || 'Закрыть меню';
    });
    document.querySelectorAll('[data-placeholder-en]').forEach(element => {
      element.dataset.placeholderRu = ruCopy[element.dataset.placeholderEn] || element.dataset.placeholderEn;
    });
    document.querySelectorAll('[data-i18n-en]').forEach(element => {
      element.dataset.i18nRu = ruCopy[element.dataset.i18nEn] || element.dataset.i18nEn;
    });
    document.querySelectorAll('.language-toggle').forEach(element => element.setAttribute('aria-label', 'Язык'));
    document.documentElement.dataset.ruContentReady = 'true';
  };
  const setAttributesForLanguage = (selector, trKey, enKey, ruKey, attribute) => {
    document.querySelectorAll(selector).forEach(element => {
      const value = root.dataset.language === 'ru' ? element.dataset[ruKey]
        : root.dataset.language === 'en' ? element.dataset[enKey] : element.dataset[trKey];
      if (value) element.setAttribute(attribute, value);
    });
  };
  const translateUnwrappedText = language => {
    const walker = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT);
    let node;
    while ((node = walker.nextNode())) {
      const parent = node.parentElement;
      if (!parent || parent.closest('.lang-en, .lang-tr, .lang-ru, .language-toggle, script, style, noscript')) continue;
      const value = node.nodeValue;
      if (language === 'ru') {
        if (!originalTextNodes.has(node)) originalTextNodes.set(node, value);
        const key = value.trim();
        if (key in ruCopy) {
          const leading = value.match(/^\s*/)?.[0] || '';
          const trailing = value.match(/\s*$/)?.[0] || '';
          node.nodeValue = `${leading}${ruCopy[key]}${trailing}`;
        }
      } else if (originalTextNodes.has(node)) {
        node.nodeValue = originalTextNodes.get(node);
        originalTextNodes.delete(node);
      }
    }
  };
  const setLanguage = language => {
    language = ['tr', 'en', 'ru'].includes(language) ? language : 'tr';
    updateLanguageUrl(language);
    if (language === 'ru') prepareRussianContent();
    root.dataset.language = language;
    root.setAttribute('data-language', language);
    root.lang = language;
    const english = language === 'en';
    const russian = language === 'ru';
    document.querySelectorAll('.footer-tagline .lang-en').forEach(element => {
      element.textContent = 'The Right Engineering & The Right Products';
    });
    if (root.dataset.titleEn && root.dataset.titleTr) {
      document.title = english ? root.dataset.titleEn : russian ? root.dataset.titleRu : root.dataset.titleTr;
    }
    const menuButton = document.querySelector('[data-nav-toggle]');
    if (menuButton) {
      const isOpen = menuButton.getAttribute('aria-expanded') === 'true';
      const labelLanguage = english ? 'En' : russian ? 'Ru' : 'Tr';
      const labelAction = isOpen ? 'close' : 'open';
      const labelVal = menuButton.dataset[`${labelAction}Label${labelLanguage}`];
      if (labelVal) menuButton.setAttribute('aria-label', labelVal);
    }
    document.querySelectorAll('[data-set-language]').forEach(button => {
      const isActive = button.dataset.setLanguage === language;
      button.setAttribute('aria-pressed', String(isActive));
      if (isActive) {
        button.classList.add('is-active');
      } else {
        button.classList.remove('is-active');
      }
    });
    setAttributesForLanguage('[data-aria-tr][data-aria-en]', 'ariaTr', 'ariaEn', 'ariaRu', 'aria-label');
    setAttributesForLanguage('[data-alt-tr][data-alt-en]', 'altTr', 'altEn', 'altRu', 'alt');
    setAttributesForLanguage('[data-placeholder-tr][data-placeholder-en]', 'placeholderTr', 'placeholderEn', 'placeholderRu', 'placeholder');
    document.querySelectorAll('[data-i18n-tr][data-i18n-en]').forEach(element => {
      element.textContent = english ? element.dataset.i18nEn : russian ? element.dataset.i18nRu : element.dataset.i18nTr;
    });
    translateUnwrappedText(language);
    document.querySelectorAll('[data-status-key]').forEach(element => {
      element.textContent = statusCopy[element.dataset.statusKey]?.[language] || '';
    });
    document.dispatchEvent(new CustomEvent('nartech-language-change', { detail: { language } }));
    try { localStorage.setItem('nartech-language', language); } catch { /* Storage may be unavailable for file previews. */ }
  };

  const bindLanguageControls = () => {
    document.querySelectorAll('[data-set-language]').forEach(button => {
      button.addEventListener('click', event => {
        event.preventDefault();
        event.stopPropagation();
        setLanguage(button.dataset.setLanguage);
      });
    });
  };

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', () => {
      bindLanguageControls();
      setLanguage(selectedLanguage());
    });
  } else {
    bindLanguageControls();
    setLanguage(selectedLanguage());
  }

  document.addEventListener('click', event => {
    const button = event.target.closest('[data-set-language]');
    if (button) {
      event.preventDefault();
      setLanguage(button.dataset.setLanguage);
    }
  });
  const navToggle = document.querySelector('[data-nav-toggle]');
  const siteNav = document.querySelector('#site-nav');
  const navBackdrop = document.querySelector('[data-nav-close]');
  if (navToggle && siteNav && navBackdrop) {
    const mobileNav = window.matchMedia('(max-width: 1100px)');
    const menuLabel = opened => {
      const language = root.dataset.language === 'en' ? 'En' : root.dataset.language === 'ru' ? 'Ru' : 'Tr';
      navToggle.setAttribute('aria-label', navToggle.dataset[`${opened ? 'close' : 'open'}Label${language}`]);
    };
    const closeMenu = returnFocus => {
      root.removeAttribute('data-nav-open');
      document.body.classList.remove('nav-is-open');
      navToggle.setAttribute('aria-expanded', 'false');
      menuLabel(false);
      if (returnFocus) navToggle.focus();
    };
    const openMenu = () => {
      if (!mobileNav.matches) return;
      root.setAttribute('data-nav-open', 'true');
      document.body.classList.add('nav-is-open');
      navToggle.setAttribute('aria-expanded', 'true');
      menuLabel(true);
      siteNav.querySelector('a')?.focus();
    };
    navToggle.addEventListener('click', () => {
      if (root.dataset.navOpen === 'true') closeMenu(true);
      else openMenu();
    });
    navBackdrop.addEventListener('click', () => closeMenu(true));
    siteNav.querySelectorAll('a').forEach(link => link.addEventListener('click', () => closeMenu(false)));
    document.addEventListener('keydown', event => {
      if (event.key === 'Escape' && root.dataset.navOpen === 'true') closeMenu(true);
    });
    mobileNav.addEventListener('change', event => {
      if (!event.matches) closeMenu(false);
    });
  }

  document.querySelectorAll('.catalog-index a[href^="#"]').forEach(link => {
    link.addEventListener('click', () => {
      const target = document.getElementById(link.hash.slice(1));
      if (target?.tagName === 'DETAILS') target.open = true;
    });
  });

  const homeProductExplorer = document.querySelector('[data-home-product-explorer]');
  if (homeProductExplorer) {
    const categoryButtons = [...homeProductExplorer.querySelectorAll('[data-home-category]')];
    const productPanels = [...homeProductExplorer.querySelectorAll('[data-home-product-panel]')];
    categoryButtons.forEach(button => {
      button.addEventListener('click', () => {
        const selectedCategory = button.dataset.homeCategory;
        if (!productPanels.some(panel => panel.dataset.homeProductPanel === selectedCategory)) return;
        categoryButtons.forEach(item => item.setAttribute('aria-pressed', String(item === button)));
        productPanels.forEach(panel => {
          panel.hidden = panel.dataset.homeProductPanel !== selectedCategory;
        });
      });
    });
  }

  const calculatorEmailForm = document.querySelector('#calc-email-form');
  if (calculatorEmailForm) {
    const stepEmail = document.querySelector('#calc-step-email');
    const stepInputs = document.querySelector('#calc-step-inputs');
    const stepResults = document.querySelector('#calc-step-results');
    const resultContent = document.querySelector('#calc-results');
    const status = document.querySelector('#calc-status');
    let recipientEmail = '';
    let calculation = null;

    const showStep = number => {
      stepEmail.hidden = number !== 1;
      stepInputs.hidden = number !== 2;
      stepResults.hidden = number !== 3;
      document.querySelectorAll('[data-step-indicator]').forEach(indicator => {
        if (Number(indicator.dataset.stepIndicator) === number) indicator.setAttribute('aria-current', 'step');
        else indicator.removeAttribute('aria-current');
      });
    };
    const format = value => new Intl.NumberFormat(root.dataset.language === 'en' ? 'en-US' : root.dataset.language === 'ru' ? 'ru-RU' : 'tr-TR', {
      minimumFractionDigits: 2,
      maximumFractionDigits: 2,
    }).format(Number(value));
    const createResult = (label, value) => {
      const row = document.createElement('div');
      row.className = 'calc-result-row';
      const name = document.createElement('dt');
      name.textContent = label;
      const result = document.createElement('dd');
      result.textContent = value;
      row.append(name, result);
      return row;
    };

    const renderResults = () => {
      if (!calculation) return;
      const labels = root.dataset.language === 'en' ? {
        capacity: 'Tank Capacity',
        fill: 'Max Fill Rate',
        empty: 'Max Empty Rate',
        thermal: 'Thermal Venting Contribution',
        out: 'Total Outbreathing (Pressure Valve Capacity)',
        in: 'Total Inbreathing (Vacuum Valve Capacity)',
      } : root.dataset.language === 'ru' ? {
        capacity: 'Объём резервуара',
        fill: 'Максимальная скорость заполнения',
        empty: 'Максимальная скорость опорожнения',
        thermal: 'Вклад термического дыхания',
        out: 'Общий расход при выходе газа (пропускная способность клапана давления)',
        in: 'Общий расход при поступлении газа (пропускная способность вакуумного клапана)',
      } : {
        capacity: 'Tank Kapasitesi',
        fill: 'Maksimum Dolum Debisi',
        empty: 'Maksimum Boşaltım Debisi',
        thermal: 'Termal Nefesleme Katkısı',
        out: 'Toplam Dış Nefesleme (Basınç Ventili Kapasitesi)',
        in: 'Toplam İç Nefesleme (Vakum Ventili Kapasitesi)',
      };
      resultContent.replaceChildren(
        createResult(labels.capacity, `${format(calculation.tank_capacity_m3)} m³`),
        createResult(labels.fill, `${format(calculation.max_fill_rate_m3h)} m³/h`),
        createResult(labels.empty, `${format(calculation.max_empty_rate_m3h)} m³/h`),
        createResult(labels.thermal, `${format(calculation.thermal_venting_m3h)} m³/h | ${format(calculation.thermal_venting_scfh)} SCFH`),
        createResult(labels.out, `${format(calculation.outbreathing_m3h)} m³/h | ${format(calculation.outbreathing_scfh)} SCFH`),
        createResult(labels.in, `${format(calculation.inbreathing_m3h)} m³/h | ${format(calculation.inbreathing_scfh)} SCFH`),
      );
    };

    calculatorEmailForm.addEventListener('submit', event => {
      event.preventDefault();
    });

    document.querySelector('#calc-input-form').addEventListener('submit', event => {
      event.preventDefault();
      const form = event.currentTarget;
      if (!form.reportValidity()) return;
      const capacity = Number(form.elements.tank_capacity_m3.value);
      const fillRate = Number(form.elements.max_fill_rate_m3h.value);
      const emptyRate = Number(form.elements.max_empty_rate_m3h.value);
      if (![capacity, fillRate, emptyRate].every(Number.isFinite) || capacity <= 0 || fillRate < 0 || emptyRate < 0) return;

      let thermalFactor = capacity <= 1000 ? 0.5 : capacity <= 10000 ? 0.3 : 0.15;
      const flashPointAbove37C = form.elements.product_flash_point_above_37c.value === 'true';
      if (!flashPointAbove37C) thermalFactor *= 1.25;
      const thermalVenting = capacity * thermalFactor * 0.1;
      const totalOutbreathing = fillRate + thermalVenting;
      const totalInbreathing = emptyRate + thermalVenting;
      const conversionFactor = 35.3147;
      calculation = {
        tank_capacity_m3: capacity,
        max_fill_rate_m3h: fillRate,
        max_empty_rate_m3h: emptyRate,
        product_flash_point_above_37c: flashPointAbove37C,
        thermal_venting_m3h: thermalVenting,
        thermal_venting_scfh: thermalVenting * conversionFactor,
        outbreathing_m3h: totalOutbreathing,
        outbreathing_scfh: totalOutbreathing * conversionFactor,
        inbreathing_m3h: totalInbreathing,
        inbreathing_scfh: totalInbreathing * conversionFactor,
      };
      renderResults();
      status.removeAttribute('data-status-key');
      status.textContent = '';
      showStep(3);
      document.querySelector('#calc-send').focus();
    });

    document.querySelector('#calc-back').addEventListener('click', () => {
      status.removeAttribute('data-status-key');
      status.textContent = '';
      showStep(2);
    });

    document.addEventListener('nartech-language-change', renderResults);

    document.querySelector('#calc-send').addEventListener('click', async event => {
      if (!calculation || !recipientEmail) return;
      const button = event.currentTarget;
      button.disabled = true;
      status.removeAttribute('data-status-key');
      status.textContent = '';
      try {
        const response = await fetch('/api/api2000-report', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ recipientEmail, calculation, language: root.dataset.language }),
        });
        if (!response.ok) throw new Error('send-failed');
        setStatus(status, 'sent');
      } catch {
        setStatus(status, 'failed');
      } finally {
        button.disabled = false;
      }
    });
  }

  const contactForm = document.querySelector('#contact-form');
  if (contactForm) {
    const params = new URLSearchParams(location.search);
    contactForm.elements.product.value = params.get('product') || '';
    const status = document.querySelector('#contact-status');
    contactForm.addEventListener('submit', event => {
      event.preventDefault();
      if (!contactForm.reportValidity()) return;
      const form = new FormData(contactForm);
      const language = root.dataset.language;
      const values = language === 'en'
        ? { name: 'Name', phone: 'Phone Number', description: 'Description', product: 'Product', subject: 'NarTech Contact Request' }
        : language === 'ru'
          ? { name: 'Имя и фамилия', phone: 'Телефон', description: 'Описание', product: 'Продукт', subject: 'Запрос через сайт NarTech' }
        : { name: 'Ad Soyad', phone: 'Telefon No', description: 'Açıklama', product: 'Ürün', subject: 'NarTech İletişim Talebi' };
      const lines = [
        `${values.name}: ${form.get('name')}`,
        `${values.phone}: ${form.get('phone')}`,
        `${values.description}: ${form.get('description')}`,
      ];
      const product = form.get('product');
      if (product) lines.push(`${values.product}: ${product}`);
      const mailto = `mailto:sales@nartech.com.tr?subject=${encodeURIComponent(values.subject)}&body=${encodeURIComponent(lines.join('\n'))}`;
      setStatus(status, 'draftOpened');
      window.location.href = mailto;
    });
  }

  const proofStrip = document.querySelector('.home-proof-strip');
  if (proofStrip) {
    const reducedMotion = window.matchMedia('(prefers-reduced-motion: reduce)').matches;
    let revealed = false;
    const revealProof = () => {
      if (revealed) return;
      revealed = true;
      proofStrip.classList.add('is-visible');
      if (reducedMotion) return;
      proofStrip.querySelectorAll('[data-count-up]').forEach(element => {
        const target = Number(element.dataset.countUp);
        const prefix = element.dataset.countPrefix || '';
        const suffix = element.dataset.countSuffix || '';
        const duration = 1500;
        const startedAt = performance.now();
        element.classList.add('is-counting');
        const update = now => {
          const progress = Math.min((now - startedAt) / duration, 1);
          const easeOut = 1 - Math.pow(1 - progress, 3);
          const count = progress < 1 ? Math.min(target, Math.floor(target * easeOut) + 1) : target;
          element.textContent = `${prefix}${count}${suffix}`;
          if (progress < 1) requestAnimationFrame(update);
          else {
            element.textContent = `${prefix}${target}${suffix}`;
            element.classList.remove('is-counting');
          }
        };
        requestAnimationFrame(update);
      });
    };

    if (reducedMotion || !('IntersectionObserver' in window)) {
      revealProof();
    } else {
      const checkInView = () => {
        const rect = proofStrip.getBoundingClientRect();
        if (rect.top < window.innerHeight + 100 && rect.bottom > -50) {
          revealProof();
          return true;
        }
        return false;
      };

      if (!checkInView()) {
        setTimeout(checkInView, 80);
      }

      const proofObserver = new IntersectionObserver(entries => {
        if (entries.some(entry => entry.isIntersecting)) {
          revealProof();
          proofObserver.disconnect();
        }
      }, { threshold: 0, rootMargin: '120px 0px' });
      proofObserver.observe(proofStrip);
    }
  }

  const setupSupplyChain = () => {
    const supplyChainWrapper = document.querySelector('.supply-chain-wrapper');
    if (!supplyChainWrapper) return;

    const bannerText = document.getElementById('banner-text');
    const flowGroups = supplyChainWrapper.querySelectorAll('.flow-group');
    const nodeCards = supplyChainWrapper.querySelectorAll('.node-card');
    const hubCenter = supplyChainWrapper.querySelector('#hub-nartech');

    const nodeInfoMap = {
      consultancy: {
        tr: { title: 'Danışmanlık & Doğru Ürün Seçimi', desc: 'Müşteri operasyonel şartlarına en uygun, sertifikalı ve uzun ömürlü tank/terminal ekipmanlarının mühendislik analizi ile belirlenmesi.' },
        en: { title: 'Consultancy & Optimal Equipment Selection', desc: 'Identifying long-lasting, certified tank and terminal equipment tailored to client operational specifications.' }
      },
      engineering: {
        tr: { title: 'Mühendislik & Şartname Uyumu', desc: 'Projeye özel teknik şartnamelerin hazırlanması, proses/mekanik hesaplamalar ve uluslararası normlara tam uyumun sağlanması.' },
        en: { title: 'Engineering & Specification Compliance', desc: 'Preparing project-specific specifications, mechanical/process calculations, and ensuring total alignment with international standards.' }
      },
      procurement: {
        tr: { title: 'Doğrudan Üreticiden Tedarik', desc: 'Aracısız, doğrudan birinci el küresel üreticilerden en kaliteli tank ve terminal ekipmanlarının rekabetçi koşullarla temini.' },
        en: { title: 'Direct Procurement from Manufacturers', desc: 'Procuring premium certified equipment directly from world-class manufacturers under optimal and competitive conditions.' }
      },
      supervision: {
        tr: { title: 'Saha Süpervizörlüğü & Denetim', desc: 'Montaj, devreye alma ve saha kontrollerinde yerinde teknik gözetim, PVRV set point testleri ve IFR montaj süpervizörlüğü.' },
        en: { title: 'Field Supervision & Inspection', desc: 'On-site technical supervision, PVRV set point inspection, and IFR installation checks during mechanical assembly and commissioning.' }
      },
      hub: {
        tr: { title: 'NarTech Tank Terminal Solutions', desc: 'Depolama tankı ve terminal çözümlerinde doğru mühendislik, kaliteli ürün ve küresel standartları birleştiren güvenilir merkez.' },
        en: { title: 'NarTech Tank Terminal Solutions', desc: 'The trusted engineering hub uniting sound design, premier products, and international standards in storage tank and terminal solutions.' }
      },
      solutions: {
        tr: { title: 'Nihai Mühendislik Çözümleri', desc: 'Petrol & Gaz, Petrokimya, Rafineri, Kimya, Su ve Offshore depolama tesisleri için güvenilir, verimli ve sürdürülebilir anahtar teslim sonuçlar.' },
        en: { title: 'Final Engineering Solutions', desc: 'Reliable, efficient, and sustainable end-to-end engineering outcomes for Oil & Gas, Petrochemical, Refinery, Chemical, and Offshore storage facilities.' }
      }
    };

    const defaultBannerHTML = {
      tr: '<strong>Doğru Mühendislik &amp; Doğru Ürün:</strong> Müşteri gereksinimlerinden nihai çözüme kesintisiz, güvenilir ve sertifikalı süreç.',
      en: '<strong>The Right Engineering &amp; The Right Products:</strong> Seamless, certified, and reliable flow from technical requirements to final solutions.',
      ru: '<strong>Правильная инженерия и правильная продукция:</strong> Надёжный и сертифицированный путь от технических требований до готового решения.'
    };
    Object.values(nodeInfoMap).forEach(info => {
      info.ru = {
        title: ruCopy[info.en.title] || info.en.title,
        desc: ruCopy[info.en.desc] || info.en.desc,
      };
    });

    let activeNode = null;

    const renderBanner = () => {
      const lang = root.dataset.language === 'en' ? 'en' : root.dataset.language === 'ru' ? 'ru' : 'tr';
      if (activeNode && nodeInfoMap[activeNode]) {
        const info = nodeInfoMap[activeNode][lang];
        bannerText.innerHTML = `<strong>${info.title}:</strong> ${info.desc}`;
      } else {
        bannerText.innerHTML = defaultBannerHTML[lang];
      }
    };

    const activateNode = nodeId => {
      activeNode = nodeId;
      flowGroups.forEach(flow => {
        if (flow.id === `flow-${nodeId}` || (nodeId === 'hub' && flow.id === 'flow-solutions')) {
          flow.classList.add('is-active');
          flow.classList.remove('is-dimmed');
        } else {
          flow.classList.remove('is-active');
          flow.classList.add('is-dimmed');
        }
      });
      nodeCards.forEach(card => card.classList.toggle('is-active', card.dataset.node === nodeId));
      if (hubCenter) hubCenter.classList.toggle('is-active', nodeId === 'hub');
      renderBanner();
    };

    const resetAll = () => {
      activeNode = null;
      flowGroups.forEach(flow => {
        flow.classList.remove('is-active', 'is-dimmed');
      });
      nodeCards.forEach(card => card.classList.remove('is-active'));
      if (hubCenter) hubCenter.classList.remove('is-active');
      renderBanner();
    };

    nodeCards.forEach(card => {
      const nodeId = card.dataset.node;
      card.addEventListener('mouseenter', () => activateNode(nodeId));
      card.addEventListener('mouseleave', resetAll);
      card.addEventListener('click', e => {
        e.stopPropagation();
        if (activeNode === nodeId) resetAll();
        else activateNode(nodeId);
      });
    });

    if (hubCenter) {
      hubCenter.addEventListener('mouseenter', () => activateNode('hub'));
      hubCenter.addEventListener('mouseleave', resetAll);
      hubCenter.addEventListener('click', e => {
        e.stopPropagation();
        if (activeNode === 'hub') resetAll();
        else activateNode('hub');
      });
    }

    document.addEventListener('click', e => {
      if (!e.target.closest('.supply-chain-wrapper')) resetAll();
    });

    document.addEventListener('nartech-language-change', renderBanner);
    renderBanner();
  };

  setupSupplyChain();

  const homeFlow = document.querySelector('[data-home-flow]');
  if (homeFlow) homeFlow.classList.add('is-visible');
})();

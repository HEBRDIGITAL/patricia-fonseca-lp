/*
 * Dra. Patrícia Fonseca: formulário de solicitação de avaliação (LP empresários).
 * Mesma base da Côrte, do Dr. Thiago e do Souls: score pela profissão, origem de
 * primeiro e último toque, envio à planilha (Apps Script) e eventos no dataLayer.
 *
 * Todo botão de avaliação e todo link de WhatsApp abre o formulário em pop-up. Depois
 * do envio, segue para o link original do Tintim com UTMs, click IDs e IDs do GA4.
 * O generate_lead NÃO leva dados do formulário nem termos de saúde.
 */
(function () {
  "use strict";

  // ---------------------------------------------------------------------------
  // Configuração
  // ---------------------------------------------------------------------------
  var CONFIG = {
    // URL /exec do App da Web do Apps Script. Vazio = não grava (o formulário funciona).
    endpoint: "https://script.google.com/macros/s/AKfycbyAiYAtIbM3pevTIS8xSttqvtc0xQ_1Y0I95ZhKvnmuQVHq21FQbhl1BKcMnhyC45T5Dg/exec",
    formId: "lead_avaliacao_empresarios",
    // ID de métricas do GA4 (tag "GA4 - Pixel" do GTM-PL8PRZ6K).
    ga4: "G-9HP7CJ4DWY",
    // Conversão do Google Ads (a mesma da tag "GADs - Lead" do GTM).
    adsConversion: "AW-18153721269/OyoUCKv3gOkcELWbr9BD",
    // true = não grava na planilha. Ative com ?leadtest=1 na URL.
    dryRun: /[?&]leadtest=1\b/.test(location.search),
  };

  // ---------------------------------------------------------------------------
  // Profissões (texto do docx) e lead score (0–100). Ajuste os pesos aqui.
  // Critério provisório: público-alvo da LP (donos e sócios) e folga para consulta
  // particular. Confirmar com o cliente.
  // ---------------------------------------------------------------------------
  var PROFESSIONS = [
    { id: "empresario", label: "Empresário(a) ou sócio(a)", score: 100 },
    { id: "executivo", label: "Executivo(a) ou diretor(a)", score: 90 },
    { id: "saude", label: "Médico(a) ou dentista", score: 85 },
    { id: "juridico", label: "Advogado(a) ou carreira jurídica", score: 85 },
    { id: "gestor", label: "Gerente ou gestor(a)", score: 70 },
    { id: "autonomo", label: "Profissional autônomo(a)", score: 65 },
    { id: "servidor", label: "Servidor(a) público(a)", score: 60 },
    { id: "outra", label: "Outra", score: 40 },
    { id: "nao_empresario", label: "Não sou empresário(a)", score: 20 },
  ];
  var TIERS = [
    { min: 85, code: "A", name: "Quente" },
    { min: 60, code: "B", name: "Morno" },
    { min: 0, code: "C", name: "Frio" },
  ];
  function professionOf(id) {
    for (var i = 0; i < PROFESSIONS.length; i++) if (PROFESSIONS[i].id === id) return PROFESSIONS[i];
    return null;
  }
  function tierOf(score) {
    for (var i = 0; i < TIERS.length; i++) if (score >= TIERS[i].min) return TIERS[i];
    return TIERS[TIERS.length - 1];
  }

  // ---------------------------------------------------------------------------
  // Armazenamento local (tolerante a navegação privada)
  // ---------------------------------------------------------------------------
  var ATTRIBUTION_KEY = "pf-lead:attribution";
  var LAST_LEAD_KEY = "pf-lead:last";
  var ATTRIBUTION_DAYS = 90;
  var SAME_LEAD_MS = 24 * 36e5;

  function readJson(key) {
    try { return JSON.parse(localStorage.getItem(key) || "null"); } catch (e) { return null; }
  }
  function writeJson(key, value) {
    try { localStorage.setItem(key, JSON.stringify(value)); } catch (e) {}
  }

  // ---------------------------------------------------------------------------
  // Origem do lead (primeiro e último toque). O primeiro fica 90 dias.
  // ---------------------------------------------------------------------------
  var UTM_KEYS = ["utm_source", "utm_medium", "utm_campaign", "utm_content", "utm_term", "utm_id"];
  var CLICK_IDS = ["gclid", "gbraid", "wbraid", "fbclid", "ttclid", "msclkid"];
  var SEARCH_ENGINES = ["google", "bing", "yahoo", "duckduckgo", "ecosia"];
  var SOCIAL = ["facebook", "instagram", "t.co", "twitter", "x.com", "linkedin", "tiktok", "youtube", "whatsapp", "pinterest"];

  function currentTouch() {
    var params = new URLSearchParams(location.search);
    var t = {};
    UTM_KEYS.concat(CLICK_IDS).forEach(function (k) {
      var v = params.get(k);
      if (v) t[k] = v.trim().slice(0, 200);
    });
    if (!t.utm_source) {
      if (t.gclid || t.gbraid || t.wbraid) { t.utm_source = "google"; t.utm_medium = t.utm_medium || "cpc"; }
      else if (t.fbclid) { t.utm_source = "facebook_instagram"; t.utm_medium = t.utm_medium || "social (fbclid)"; }
      else if (t.ttclid) { t.utm_source = "tiktok"; t.utm_medium = t.utm_medium || "paid_social"; }
      else if (t.msclkid) { t.utm_source = "bing"; t.utm_medium = t.utm_medium || "cpc"; }
      else {
        var host = "";
        try { host = new URL(document.referrer).hostname.replace(/^www\./, ""); } catch (e) {}
        var own = location.hostname.replace(/^www\./, "");
        if (host && host !== own) {
          var engine = SEARCH_ENGINES.filter(function (n) { return host.indexOf(n) >= 0; })[0];
          if (engine) { t.utm_source = engine; t.utm_medium = "organic"; }
          else if (SOCIAL.some(function (n) { return host.indexOf(n) >= 0; })) { t.utm_source = host; t.utm_medium = "social"; }
          else { t.utm_source = host; t.utm_medium = "referral"; }
        }
      }
    }
    if (!t.utm_source) return null;
    t.at = new Date().toISOString();
    t.landing_page = location.href.slice(0, 500);
    t.referrer = document.referrer.slice(0, 300);
    return t;
  }

  function captureAttribution() {
    var a = readJson(ATTRIBUTION_KEY) || {};
    if (a.first && Date.now() - Date.parse(a.first.at) > ATTRIBUTION_DAYS * 864e5) a = {};
    var touch = currentTouch();
    if (touch) {
      if (!a.first || a.first.utm_source === "(direct)") a.first = touch;
      a.last = touch;
    } else if (!a.first) {
      var direct = { utm_source: "(direct)", utm_medium: "(none)", at: new Date().toISOString(), landing_page: location.href.slice(0, 500), referrer: "" };
      a.first = direct;
      a.last = direct;
    }
    writeJson(ATTRIBUTION_KEY, a);
    return a;
  }

  // ---------------------------------------------------------------------------
  // Telefone brasileiro com máscara (11) 99999-9999
  // ---------------------------------------------------------------------------
  function phoneDigits(v) {
    var d = String(v).replace(/\D/g, "");
    if (d.length > 11 && d.indexOf("55") === 0) d = d.slice(2);
    return d.slice(0, 11);
  }
  function maskPhone(v) {
    var d = phoneDigits(v);
    if (!d) return "";
    if (d.length <= 2) return "(" + d;
    if (d.length <= 6) return "(" + d.slice(0, 2) + ") " + d.slice(2);
    if (d.length <= 10) return "(" + d.slice(0, 2) + ") " + d.slice(2, 6) + "-" + d.slice(6);
    return "(" + d.slice(0, 2) + ") " + d.slice(2, 7) + "-" + d.slice(7);
  }
  function phoneValid(v) {
    var d = phoneDigits(v);
    return d.length === 10 || (d.length === 11 && d.charAt(2) === "9");
  }

  // ---------------------------------------------------------------------------
  // GA4 (cookies _ga e _ga_<id>) e Meta (_fbp, _fbc), para cruzar depois
  // ---------------------------------------------------------------------------
  function gaIds() {
    var ids = {}, c = document.cookie;
    var cid = c.match(/(?:^|; )_ga=GA\d\.\d\.(\d+\.\d+)/);
    var name = CONFIG.ga4 ? "_ga_" + CONFIG.ga4.replace(/^G-/, "") : "_ga_[A-Z0-9]+";
    var sid = c.match(new RegExp("(?:^|; )" + name + "=GS\\d\\.\\d\\.s?(\\d+)"));
    if (cid) ids.ga_cid = cid[1];
    if (sid) ids.ga_sid = sid[1];
    return ids;
  }
  function metaIds(touch) {
    var ids = {}, c = document.cookie;
    var fbp = c.match(/(?:^|; )_fbp=([^;]+)/), fbc = c.match(/(?:^|; )_fbc=([^;]+)/);
    if (fbp) ids.fbp = decodeURIComponent(fbp[1]);
    if (fbc) ids.fbc = decodeURIComponent(fbc[1]);
    else if (touch && touch.fbclid) ids.fbc = "fb.1." + (Date.parse(touch.at) || Date.now()) + "." + touch.fbclid;
    return ids;
  }

  // Mesmo telefone em menos de 24 h reaproveita o lead_id (conta a pessoa uma vez).
  function makeId() {
    if (window.crypto && crypto.randomUUID) return crypto.randomUUID();
    return Date.now().toString(36) + Math.random().toString(36).slice(2, 10);
  }
  function leadIdFor(phone) {
    var last = readJson(LAST_LEAD_KEY);
    if (last && last.phone === phone && Date.now() - last.at < SAME_LEAD_MS) return { id: last.lead_id, repeat: true };
    var id = makeId();
    writeJson(LAST_LEAD_KEY, { phone: phone, lead_id: id, at: Date.now() });
    return { id: id, repeat: false };
  }

  // ---------------------------------------------------------------------------
  // GTM e planilha
  // ---------------------------------------------------------------------------
  function pushEvent(event, data) {
    window.dataLayer = window.dataLayer || [];
    var o = { event: event, form_id: CONFIG.formId };
    for (var k in data) o[k] = data[k];
    window.dataLayer.push(o);
  }
  function sendToSheet(payload) {
    if (!CONFIG.endpoint || CONFIG.dryRun) return;
    // text/plain evita o preflight de CORS do Apps Script
    try {
      fetch(CONFIG.endpoint, {
        method: "POST", mode: "no-cors", keepalive: true,
        headers: { "Content-Type": "text/plain;charset=utf-8" },
        body: JSON.stringify(payload),
      }).catch(function () {});
    } catch (e) {}
  }
  function nowSaoPaulo(date) {
    return (date || new Date()).toLocaleString("sv-SE", { timeZone: "America/Sao_Paulo" });
  }

  // ---------------------------------------------------------------------------
  // Links de WhatsApp (mesma lógica do Souls)
  // ---------------------------------------------------------------------------
  function isTintim(href) { return /tintim\.link|s\.tintim\.app/.test(href); }
  function isWhatsapp(href) { return isTintim(href) || /^https?:\/\/(wa\.me|(api|web|chat)\.whatsapp\.com)\//.test(href); }

  // Como o pixel do Tintim faria: acrescenta os parâmetros dos cookies tt_*, as UTMs e
  // click IDs da entrada (último toque) e os IDs do GA4.
  function whatsappUrl(href, touch) {
    if (!isTintim(href)) return href;
    var url = new URL(href, location.href), landing = null;
    try { if (touch && touch.landing_page) landing = new URL(touch.landing_page).searchParams; } catch (e) {}
    document.cookie.split("; ").forEach(function (cookie) {
      var parts = cookie.split("="), full = parts.shift();
      if (!full || full.indexOf("tt_") !== 0) return;
      var name = full.slice(3);
      if (!url.searchParams.has(name)) { try { url.searchParams.append(name, decodeURIComponent(parts.join("="))); } catch (e) {} }
    });
    UTM_KEYS.concat(["fbclid", "gclid", "gbraid", "wbraid"]).forEach(function (k) {
      var v = landing && landing.get(k);
      if (v && !url.searchParams.has(k)) url.searchParams.set(k, v.slice(0, 500));
    });
    var ga = gaIds();
    Object.keys(ga).forEach(function (k) { url.searchParams.set(k, ga[k]); });
    return url.toString();
  }

  // Chama `done` quando o GTM terminar as tags, ou no timeout.
  function pushEventThen(event, data, done, timeout) {
    timeout = timeout || 1500;
    var called = false;
    function finish() { if (!called) { called = true; done(); } }
    data.eventCallback = finish;
    data.eventTimeout = timeout;
    pushEvent(event, data);
    setTimeout(finish, timeout + 200);
  }

  // ---------------------------------------------------------------------------
  // Formulário em pop-up
  // ---------------------------------------------------------------------------
  var modal = document.getElementById("lead-modal");
  var box = document.getElementById("lead-form");
  if (!modal || !box) return;
  var form = box.querySelector("form");
  var FIELDS = ["nome", "email", "telefone", "profissao", "consentimento"];
  var MSG = {
    nome: "Digite seu nome",
    email: "Digite um e-mail válido",
    telefone: "Digite o DDD e o número",
    profissao: "Selecione uma opção",
    consentimento: "Marque a autorização para continuar",
  };
  var MIN_SUCCESS_MS = 1400;
  var DEFAULT_HREF = "https://tintim.link/whatsapp/28d10abf-f2eb-492a-a269-e93fea85da71/7cfc80e4-c8d8-4b86-af35-7f62557ce5de";
  var state = { cta: "", href: DEFAULT_HREF, view: "form", started: false, destination: "" };
  var lastFocus = null;

  var select = form.elements.profissao;
  PROFESSIONS.forEach(function (p) {
    var o = document.createElement("option");
    o.value = p.id;
    o.textContent = p.label;
    select.appendChild(o);
  });

  function el(name) { return form.elements[name]; }
  function val(name) { var e = el(name); return e.type === "checkbox" ? (e.checked ? "sim" : "") : e.value; }

  function validate(name) {
    var v = val(name);
    switch (name) {
      case "nome": return v.trim().length >= 2 ? "" : MSG.nome;
      case "email": return /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(v.trim()) ? "" : MSG.email;
      case "telefone": return phoneValid(v) ? "" : MSG.telefone;
      case "profissao": return v ? "" : MSG.profissao;
      case "consentimento": return v ? "" : MSG.consentimento;
    }
    return "";
  }
  function setError(name, msg) {
    var wrap = form.querySelector('[data-campo="' + name + '"]');
    wrap.classList.toggle("tem-erro", !!msg);
    wrap.querySelector(".lf__erro").textContent = msg || "";
    var input = el(name);
    if (msg) input.setAttribute("aria-invalid", "true"); else input.removeAttribute("aria-invalid");
    input.setAttribute("aria-describedby", "lf-" + name + "-err");
  }
  function filledCount() {
    return FIELDS.filter(function (f) { return String(val(f)).trim(); }).length;
  }

  form.addEventListener("input", function (e) {
    var name = e.target.name;
    if (!state.started) {
      state.started = true;
      pushEvent("lead_form_start", { cta_section: state.cta, page_variant: location.pathname, headline: window.LP_HEADLINE || "a" });
    }
    if (name === "telefone") {
      var f = maskPhone(e.target.value);
      if (f !== e.target.value) e.target.value = f;
    }
    var wrap = form.querySelector('[data-campo="' + name + '"]');
    if (wrap && wrap.classList.contains("tem-erro")) setError(name, validate(name));
  });
  form.addEventListener("change", function (e) {
    var wrap = form.querySelector('[data-campo="' + e.target.name + '"]');
    if (wrap && wrap.classList.contains("tem-erro")) setError(e.target.name, validate(e.target.name));
  });
  form.addEventListener("focusout", function (e) {
    var name = e.target.name;
    if (name && name !== "consentimento" && e.target.value) setError(name, validate(name));
  });

  function showView(view) {
    state.view = view;
    box.querySelector('[data-lf-view="form"]').hidden = view !== "form";
    box.querySelector('[data-lf-view="sucesso"]').hidden = view !== "sucesso";
  }

  function open(link) {
    state.cta = link.getAttribute("data-form-cta") || (link.closest("section[id], footer, header") || {}).id || "whatsapp";
    state.href = isWhatsapp(link.href) ? link.href : DEFAULT_HREF;
    lastFocus = document.activeElement;
    showView("form");
    FIELDS.forEach(function (f) { setError(f, ""); });
    modal.hidden = false;
    document.documentElement.classList.add("lf-trava");
    requestAnimationFrame(function () {
      requestAnimationFrame(function () {
        modal.classList.add("aberto");
        var first = FIELDS.map(el).filter(function (x) { return x.type === "checkbox" ? !x.checked : !x.value; })[0];
        (first || el("nome")).focus({ preventScroll: true });
      });
    });
    pushEvent("lead_form_open", { cta_section: state.cta, page_variant: location.pathname, headline: window.LP_HEADLINE || "a" });
  }

  function close() {
    if (modal.hidden) return;
    if (state.view === "form") {
      pushEvent("lead_form_abandon", { cta_section: state.cta, page_variant: location.pathname, fields_filled: filledCount() });
    }
    modal.classList.remove("aberto");
    document.documentElement.classList.remove("lf-trava");
    setTimeout(function () {
      modal.hidden = true;
      if (lastFocus && lastFocus.focus) lastFocus.focus({ preventScroll: true });
    }, 400);
  }

  Array.prototype.forEach.call(modal.querySelectorAll("[data-lf-close]"), function (b) { b.addEventListener("click", close); });
  box.querySelector(".lf__fallback").addEventListener("click", function () { go(state.destination); });
  modal.addEventListener("keydown", function (e) {
    if (e.key === "Escape") return close();
    if (e.key !== "Tab") return;
    var items = Array.prototype.filter.call(box.querySelectorAll("a[href], button, input, select"), function (x) {
      return x.tabIndex !== -1 && x.offsetParent !== null;
    });
    var first = items[0], last = items[items.length - 1];
    if (e.shiftKey && document.activeElement === first) { e.preventDefault(); last.focus(); }
    else if (!e.shiftKey && document.activeElement === last) { e.preventDefault(); first.focus(); }
  });

  function go(url) {
    if (!url) return;
    if (CONFIG.dryRun) { window.__pfLeadTest = window.__pfLeadTest || []; window.__pfLeadTest.push({ redirect: url }); return; }
    window.location.href = url;
  }

  form.addEventListener("submit", function (e) {
    e.preventDefault();
    if (state.view !== "form") return;
    var invalid = FIELDS.filter(function (f) { var m = validate(f); setError(f, m); return !!m; });
    if (invalid.length) {
      pushEvent("lead_form_error", { cta_section: state.cta, page_variant: location.pathname, error_fields: invalid.join(",") });
      el(invalid[0]).focus();
      return;
    }

    var attribution = captureAttribution();
    var first = attribution.first || {};
    var last = attribution.last || first;
    var professionId = val("profissao");
    var profession = professionOf(professionId) || { label: "", score: 0 };
    var score = profession.score;
    var tier = tierOf(score);
    var nome = val("nome").trim().replace(/\s+/g, " ");
    var email = val("email").trim().toLowerCase();
    var telefone = "+55" + phoneDigits(val("telefone"));
    var ga = gaIds();
    var meta = metaIds(last);
    var lead = leadIdFor(telefone);
    var headline = window.LP_HEADLINE || "a";
    var destination = whatsappUrl(state.href, last);

    // Nomes de campo iguais aos do Apps Script (apps-script/Code.gs).
    var payload = {
      data_hora: nowSaoPaulo(),
      nome: nome,
      email: email,
      telefone: telefone,
      profissao: profession.label,
      lead_score: score,
      faixa: tier.code + " · " + tier.name,
      pagina: location.pathname + (headline !== "a" ? " (headline " + headline + ")" : ""),
      headline: headline,
      botao: state.cta,
      // último toque
      utm_source: last.utm_source || "",
      utm_medium: last.utm_medium || "",
      utm_campaign: last.utm_campaign || "",
      utm_content: last.utm_content || "",
      utm_term: last.utm_term || "",
      gclid: last.gclid || last.gbraid || last.wbraid || "",
      fbclid: last.fbclid || "",
      // primeiro toque
      first_utm_source: first.utm_source || "",
      first_utm_medium: first.utm_medium || "",
      first_utm_campaign: first.utm_campaign || "",
      first_utm_content: first.utm_content || "",
      first_utm_term: first.utm_term || "",
      first_gclid: first.gclid || first.gbraid || first.wbraid || "",
      first_fbclid: first.fbclid || "",
      first_landing_page: first.landing_page || "",
      first_referrer: first.referrer || "",
      first_touch_em: first.at ? nowSaoPaulo(new Date(first.at)) : "",
      landing_page: last.landing_page || location.href,
      referrer: last.referrer || "",
      dispositivo: window.matchMedia("(max-width: 1023px)").matches ? "mobile" : "desktop",
      lead_id: lead.id,
      ga_cid: ga.ga_cid || "",
      ga_sid: ga.ga_sid || "",
      fbp: meta.fbp || "",
      fbc: meta.fbc || "",
      consentimento: "sim · " + nowSaoPaulo(),
      // Só para a API de Conversões (Apps Script).
      user_agent: navigator.userAgent.slice(0, 400),
      event_source_url: location.href.slice(0, 500),
      event_time: Math.floor(Date.now() / 1000),
    };

    sendToSheet(payload);
    if (CONFIG.dryRun) { window.__pfLeadTest = window.__pfLeadTest || []; window.__pfLeadTest.push({ payload: payload }); }

    // Meta pelo navegador (pixel 1799944111187361, carregado pelo GTM). Mesmo event_id do
    // Apps Script, para o Meta juntar navegador + servidor. Só valor e moeda, nada do formulário.
    if (!lead.repeat && typeof window.fbq === "function") {
      try {
        window.fbq("track", "Lead", { value: score, currency: "BRL" }, { eventID: lead.id });
        if (tier.code === "A") window.fbq("trackCustom", "LeadQuente", { value: score, currency: "BRL" }, { eventID: lead.id + "-quente" });
      } catch (err) {}
    }

    // Google Ads e GA4 pela tag do Google que o GTM já carrega (comandos gtag no dataLayer).
    // O GTM está só com acesso de leitura, e as tags "GADs - Lead"/"Meta - Lead" de lá disparam
    // no clique do Tintim, que o pop-up intercepta: por isso não duplicam.
    // ATENÇÃO: se criar no GTM tags para o generate_lead, apague este bloco, senão conta em dobro.
    // Sem duplicar: só lead novo (mesmo telefone em 24 h não entra) e transaction_id = lead_id.
    if (!lead.repeat) {
      var gtag = function () { window.dataLayer.push(arguments); };
      try {
        gtag("event", "conversion", { send_to: CONFIG.adsConversion, value: score, currency: "BRL", transaction_id: lead.id });
        gtag("event", "generate_lead", { send_to: CONFIG.ga4, value: score, currency: "BRL", lead_tier: tier.code, lead_id: lead.id, form_id: CONFIG.formId });
      } catch (err) {}
    }

    state.destination = destination;
    box.querySelector("[data-lf-nome]").textContent = nome.split(" ")[0];
    showView("sucesso");
    box.querySelector('[data-lf-view="sucesso"]').focus({ preventScroll: true });

    // Sem nome, e-mail, telefone, profissão nem termos de saúde: só IDs e score.
    var startedAt = Date.now();
    pushEventThen("generate_lead", {
      cta_section: state.cta,
      page_variant: location.pathname,
      headline: headline,
      lead_id: lead.id,
      event_id: lead.id,
      lead_repeat: lead.repeat,
      lead_value: score,
      lead_tier: tier.code,
      currency: "BRL",
      traffic_source: payload.utm_source,
      traffic_medium: payload.utm_medium,
      traffic_campaign: payload.utm_campaign,
    }, function () {
      var wait = Math.max(0, MIN_SUCCESS_MS - (Date.now() - startedAt));
      setTimeout(function () {
        pushEvent("lead_whatsapp_redirect", { cta_section: state.cta, page_variant: location.pathname, lead_id: lead.id });
        go(destination);
      }, wait);
    });
  });

  // Fase de captura na janela: roda antes do pixel do Tintim e do clique do GTM, então
  // todo botão de avaliação ou de WhatsApp abre o pop-up em vez de sair da página.
  window.addEventListener("click", function (e) {
    if (e.button !== 0 || e.metaKey || e.ctrlKey || e.shiftKey) return;
    var link = e.target && e.target.closest ? e.target.closest("a[href]") : null;
    if (!link || link.closest("#lead-modal")) return;
    if (!link.hasAttribute("data-form-cta") && !isWhatsapp(link.href)) return;
    e.preventDefault();
    e.stopImmediatePropagation();
    open(link);
  }, true);

  // Voltar do WhatsApp pelo "voltar" do navegador não pode deixar o pop-up preso no sucesso.
  window.addEventListener("pageshow", function (e) {
    if (e.persisted) {
      modal.classList.remove("aberto");
      modal.hidden = true;
      document.documentElement.classList.remove("lf-trava");
      showView("form");
    }
  });

  captureAttribution();
  window.PF_LEAD = {
    open: function (cta) { var a = document.createElement("a"); a.href = DEFAULT_HREF; a.setAttribute("data-form-cta", cta || "manual"); open(a); },
    tierOf: tierOf,
    professions: PROFESSIONS,
  };
})();

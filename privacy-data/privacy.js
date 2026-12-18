(() => {
  "use strict";
  const site = document.documentElement.dataset.privacySite;
  const content = document.getElementById("policy-content");
  const warning = document.getElementById("policy-warning");
  const isSite = value => typeof value === "string" && /^[A-Za-z0-9_-]+$/.test(value);
  const isText = value => typeof value === "string" && value.trim().length > 0;
  function el(tag, value, className) {
    const node = document.createElement(tag);
    if (value !== undefined) node.textContent = value;
    if (className) node.className = className;
    return node;
  }
  function valid(p) {
    return p && p.site === site && isText(p.name) && isText(p.updated)
      && Array.isArray(p.sections) && p.sections.length > 0
      && p.sections.every(s => s && isText(s.heading) && Array.isArray(s.paragraphs)
        && s.paragraphs.length && s.paragraphs.every(isText))
      && (p.related === undefined || Array.isArray(p.related)
        && p.related.every(r => r && isSite(r.site) && isText(r.name)));
  }
  function render(p) {
    const fragment = document.createDocumentFragment();
    fragment.append(el("h1", "隱私權政策"), el("p", p.name + "｜" + p.updated, "policy-meta"));
    for (const section of p.sections) {
      fragment.append(el("h2", section.heading));
      for (const paragraph of section.paragraphs) fragment.append(el("p", paragraph));
    }
    if (p.linePolicy === true) {
      const para = el("p", "LINE 服務本身另適用 ");
      const link = el("a", "LINE 隱私權政策");
      link.href = "https://line.me/zh-hant/terms/policy/";
      para.append(link, "。");
      fragment.append(para);
    }
    if (Array.isArray(p.related) && p.related.length) {
      const nav = el("nav");
      nav.setAttribute("aria-label", "其他網站隱私權政策");
      const list = el("ul");
      for (const related of p.related) {
        const link = el("a", related.name);
        link.href = "/" + encodeURIComponent(related.site) + "/privacy.html";
        const item = el("li");
        item.append(link);
        list.append(item);
      }
      nav.append(el("h2", "其他網站隱私權政策"), list);
      fragment.append(nav);
    }
    content.replaceChildren(fragment);
    document.title = "隱私權政策｜" + p.name;
    warning.hidden = true;
  }
  async function load() {
    if (!isSite(site) || !content || !warning) return;
    try {
      const response = await fetch("/00/privacy-data/" + encodeURIComponent(site) + ".json", {
        cache: "no-store", credentials: "same-origin"
      });
      if (!response.ok) throw new Error("Policy unavailable");
      const policy = await response.json();
      if (!valid(policy)) throw new Error("Invalid policy");
      render(policy);
    } catch {
      warning.textContent = "暫時無法載入最新政策，目前顯示本網站備用版本。請稍後重新整理。";
    }
  }
  load();
})();

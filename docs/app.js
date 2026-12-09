(function () {
  var root = document.documentElement;

  function esc(s) {
    return String(s).replace(/[&<>"]/g, function (c) {
      return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c];
    });
  }

  function bi(es, en) {
    return '<span lang="es">' + esc(es) + '</span><span lang="en">' + esc(en) + "</span>";
  }

  function marco(v, lang) {
    if (!v.yt) {
      return '<div class="marco"><div class="pronto">' + bi("Próximamente", "Coming soon") + "</div></div>";
    }
    var src = "https://www.youtube-nocookie.com/embed/" + encodeURIComponent(v.yt) +
      "?cc_load_policy=1&cc_lang_pref=" + lang + "&hl=" + lang + "&rel=0";
    return '<div class="marco"><iframe loading="lazy" src="' + src + '" title="' + esc(v[lang]) +
      '" allow="encrypted-media; picture-in-picture; fullscreen" allowfullscreen></iframe></div>';
  }

  function pintarVideos(lang) {
    var cont = document.getElementById("pares");
    if (!cont || !window.PARES) return;
    cont.innerHTML = window.PARES.map(function (p, i) {
      return '<article class="par"><h3><small>' + bi("Par", "Pair") + " " + (i + 1) + "</small>" + bi(p.es, p.en) + "</h3>" +
        '<div class="par-videos">' +
        '<div class="video teoria"><span class="etq">' + bi("Teoría", "Theory") + "</span><p>" + bi(p.teoria.es, p.teoria.en) + "</p>" + marco(p.teoria, lang) + "</div>" +
        '<div class="video practica"><span class="etq">' + bi("Práctica", "Practice") + "</span><p>" + bi(p.practica.es, p.practica.en) + "</p>" + marco(p.practica, lang) + "</div>" +
        "</div></article>";
    }).join("");
  }

  function ponerIdioma(lang) {
    if (lang !== "es" && lang !== "en") lang = "es";
    root.setAttribute("data-lang", lang);
    root.setAttribute("lang", lang);
    document.querySelectorAll("[data-set-lang]").forEach(function (b) {
      b.setAttribute("aria-pressed", String(b.getAttribute("data-set-lang") === lang));
    });
    try { localStorage.setItem("sim8-lang", lang); } catch (e) {}
    pintarVideos(lang);
  }

  document.querySelectorAll("[data-set-lang]").forEach(function (b) {
    b.addEventListener("click", function () { ponerIdioma(b.getAttribute("data-set-lang")); });
  });

  var guardado = null;
  try { guardado = localStorage.getItem("sim8-lang"); } catch (e) {}
  ponerIdioma(guardado || ((navigator.language || "es").slice(0, 2) === "en" ? "en" : "es"));
})();

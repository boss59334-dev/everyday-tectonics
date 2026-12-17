---
layout: page
title: 首頁
---

<section class="home-hero mb-4" aria-labelledby="archive-intro-heading">
    <iframe class="home-hero-bg" data-src="{{ '/lab/play.html?bg=1' | relative_url }}" title="構築實驗室動態背景" aria-hidden="true" tabindex="-1"></iframe>
    <div class="home-hero-wash"></div>
    <div class="home-hero-copy">
        <p class="home-eyebrow mb-2">新北市・三重與蘆洲</p>
        <h2 class="display-5" id="archive-intro-heading">從攤位看<br><span class="home-gold">市場怎麼搭起來</span></h2>
        <p class="home-lead mb-3">{{ site.description | escape }}</p>
        <a class="btn btn-gold me-2 my-1" href="{{ '/browse.html' | relative_url }}">瀏覽全部圖鑑</a>
        <a class="btn btn-outline-gold me-2 my-1" href="{{ '/lab/' | relative_url }}">進入構築實驗室</a>
        <a class="btn btn-link home-link my-1" href="{{ '/about.html' | relative_url }}">認識這項研究</a>
        <p class="home-note mt-3 mb-0">背景為構築實驗室即時生成的畫面，屬研究原型，並非現地復原。</p>
    </div>
</section>
<script>
(function () {
  var f = document.querySelector('.home-hero-bg');
  if (!f || matchMedia('(prefers-reduced-motion: reduce)').matches) return;
  try { if (!document.createElement('canvas').getContext('webgl2')) return; } catch (e) { return; }
  f.src = f.dataset.src;
  f.addEventListener('load', function () { f.classList.add('is-on'); });
})();
</script>

<section class="archive-set" aria-labelledby="featured-title">
    <div class="d-flex flex-wrap justify-content-between align-items-baseline gap-2 mb-3">
        <h2 id="featured-title" class="h4 mb-0">圖鑑選讀</h2>
        <span class="text-muted small">點圖查看完整紀錄</span>
    </div>
    <div class="row row-cols-1 row-cols-sm-2 row-cols-lg-3 g-3 mb-4">
        {% assign preview_ids = "atlas-001,atlas-003,atlas-005" | split: "," %}
        {% for object_id in preview_ids %}
        {% assign photo = site.data[site.metadata] | where: "objectid", object_id | first %}
        {% if photo and photo.filename %}
        {% assign photo_url = photo.filename | prepend: '/objects/' | relative_url %}
        <div class="col archive-photo">
            <a class="card archive-card" href="{{ '/item.html' | relative_url }}?id={{ photo.objectid | url_encode }}">
                <img src="{{ photo_url | escape }}" alt="" loading="lazy" decoding="async">
                <div class="card-body">
                    <h3 class="h5 card-title">{{ photo.title | escape }}</h3>
                    <p class="card-text small mb-1">{{ photo.location | escape }}</p>
                    <small class="text-muted">{{ photo.rights | escape }}</small>
                </div>
            </a>
        </div>
        {% endif %}
        {% endfor %}
    </div>
    {% include index/featured-terms.html field="subject" title="從關鍵詞開始" btn-color="outline-dark" %}
</section>

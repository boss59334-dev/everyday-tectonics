---
layout: page
title: 首頁
---

<section class="archive-intro lab-intro mb-4" aria-labelledby="archive-intro-heading">
    <div class="lab-intro-copy">
        <p class="small text-uppercase mb-2">新北市・三重與蘆洲</p>
        <h2 class="display-6" id="archive-intro-heading">從攤位看市場怎麼搭起來</h2>
        <p class="mb-3">{{ site.description | escape }}</p>
        <a class="btn btn-dark me-2 my-1" href="{{ '/browse.html' | relative_url }}">瀏覽全部圖鑑</a>
        <a class="btn btn-outline-dark my-1" href="{{ '/about.html' | relative_url }}">認識這項研究</a>
    </div>
    <figure class="lab-figure" data-lab-cover>
        <div class="lab-stage">
            <img src="{{ '/objects/atlas-001.jpg' | relative_url }}" alt="肉圓意麵攤構築圖鑑" decoding="async">
            <canvas role="img" aria-label="市場構築 Lab 等角動畫" hidden></canvas>
        </div>
        <figcaption class="lab-caption">
            <span class="lab-caption-static">肉圓意麵攤圖鑑｜邱之杉，AI 輔助繪製。</span>
            <span class="lab-caption-live">市場構築 Lab 模型｜抽象生成，並非現地測繪。</span>
            <button class="btn btn-sm btn-outline-dark" type="button" hidden>播放動畫</button>
        </figcaption>
    </figure>
</section>
<script defer src="{{ '/assets/js/lab-cover.js' | relative_url }}"></script>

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

---
layout: page
title: 首頁
---

<div class="row">
  <div class="col-md-8">
    {% include index/description.html %}
    {% include index/carousel.html title="圖鑑" height="300" %}
  </div>
  <div class="col-md-4">
    {% include index/featured-terms.html field="subject" title="關鍵詞" btn-color="primary" %}
  </div>
</div>

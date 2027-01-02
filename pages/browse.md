---
title: 攤位圖鑑
layout: null
permalink: /browse.html
---
<!doctype html>
<html lang="zh-Hant">
<head><meta charset="utf-8"><meta name="robots" content="noindex,nofollow"><meta name="viewport" content="width=device-width,initial-scale=1"><title>攤位圖鑑 ｜ 非建築天地</title></head>
<body><a href="{{ '/' | relative_url }}#atlas">前往攤位圖鑑</a>
<script>
(function(){
 const root = {{ '/' | relative_url | jsonify }};
 const p = new URLSearchParams(location.search);
 let fragment = location.hash.slice(1);
 try { fragment = decodeURIComponent(fragment); } catch(e){}
 const id = p.get('id') || p.get('objectid') || fragment;
 const word = p.get('q') || p.get('query') || p.get('search') || fragment;
 const route = /^atlas-[0-9]+$/i.test(id) ? '/' + id.toLowerCase() : (word ? '?q=' + encodeURIComponent(word) : '');
 location.replace(root + '#atlas' + (route));
})();
</script>
</body></html>

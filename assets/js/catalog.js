/* 五金製品與攤位材料的共用資料。底稿是 Excel，用 _tools/catalog.py 校驗後匯出成 shop/data/*.json。
   ETData.get('items') 回傳資料列；同一張表只下載一次。 */
window.ETData=(()=>{const jobs={};return {get:name=>jobs[name]||=fetch('shop/data/'+name+'.json').then(r=>{if(!r.ok)throw new Error(name+' '+r.status);return r.json()}).catch(e=>{delete jobs[name];throw e})}})();

// Structural variants observed in the supplied reference's ChatGPT collector.
// Body content remains synthetic; no private conversation is stored here.
const original=require('./sites.cjs').find(fixture=>fixture.id==='chatgpt');
module.exports=[
 {name:'turn-role',user:'<article data-turn="user" data-turn-id="turn-user">',assistant:'<article data-turn="assistant" data-turn-id="turn-assistant">',close:'</article>'},
 {name:'content-unit',user:'<section data-content-search-unit-key="user-message" data-chatgpt-selection-message-id="unit-user">',assistant:'<section data-content-search-unit-key="assistant-message" data-chatgpt-selection-message-id="unit-assistant">',close:'</section>'}
].map(({name,user,assistant,close})=>({id:'chatgpt',variant:name,url:'https://chatgpt.com/c/fixture-'+name,
 html:'<nav><div data-turn="user">SIDEBAR_PRIVATE</div></nav><main>'+original.html.replace('<div data-message-author-role="user">',user).replace('Question</div>','Question'+close)
  .replace('<div data-message-author-role="assistant">',assistant).replace(/<\/div>$/,close)+'</main>'}));

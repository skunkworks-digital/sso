const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs');
const vm=require('node:vm');
const config=fs.readFileSync('msalConfig.js','utf8');
const main=fs.readFileSync('main.js','utf8');
const html=fs.readFileSync('index.html','utf8');
test('session-scoped MSAL cache',()=>{
 const c=vm.runInNewContext(config+'\nmsalConfig');
 assert.equal(c.cache.cacheLocation,'sessionStorage');
 assert.equal(c.cache.storeAuthStateInCookie,false);
});
test('no credential or auth-response logging',()=>{
 assert.doesNotMatch(config+main,/console\s*\.|accessToken|acquireTokenSilent|window\.msalInstance/);
});
test('no inline event handlers or executable inline scripts',()=>{
 assert.doesNotMatch(html,/\son\w+\s*=/i);
 assert.doesNotMatch(html,/<script\s*>/i);
 assert.match(html,/src="\.\/main\.js"/);
});
test('application access is separate from sign-in',()=>{
 assert.match(main,/Application access is separately authorised/);
 assert.doesNotMatch(main,/User\.Read/);
});

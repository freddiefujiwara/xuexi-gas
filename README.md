# xuexi-gas

This Google Apps Script project provides data for the Chinese lesson review app at `/xuexi`.

- The main copy of the data lives in the Google Sheet named `xuexi`. It has three tabs: `cards`, `drills`, and `words`.
- Set the sheet ID in the `SPREADSHEET_ID` script property. Do not put it in the source code.
- `doGet` returns data from all three tabs as JSON. `CacheService` keeps the response for six hours. The `preCacheXuexi` trigger refreshes it once an hour.

## Develop locally

- `npm run build`: Build `dist/Code.gs` from `src/main.js`.
- `npm test`: Build the project and run the unit tests.

## Set script properties once

Run this temporary function in the Apps Script editor. Replace the example values with your own. The two Groq properties are required to check answers. If they are not set, answer checks do not run.

```js
function setProps() {
  PropertiesService.getScriptProperties().setProperty('SPREADSHEET_ID', '<sheet ID>');
  // Used to check answers through the Groq wrapper. Answer checks fail closed if not set.
  PropertiesService.getScriptProperties().setProperty('GROQ_API_URL', '<groq-gas /exec URL>');
  PropertiesService.getScriptProperties().setProperty('GROQ_GAS_TOKEN', '<groq-gas API_TOKEN>');
}
```

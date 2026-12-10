const js = require('@eslint/js');
const globals = require('globals');

// GAS ではファイルをまたいで関数を共有するため、logic.js の関数を main.js のグローバルとして登録する
const logicGlobals = Object.fromEntries(Object.keys(require('./src/logic.js')).map((name) => [name, 'readonly']));
const gasGlobals = Object.fromEntries(
  ['SpreadsheetApp', 'FormApp', 'ScriptApp', 'MailApp', 'LockService', 'PropertiesService', 'Utilities', 'console'].map((n) => [n, 'readonly']),
);

module.exports = [
  js.configs.recommended,
  {
    files: ['src/**/*.js'],
    languageOptions: {
      ecmaVersion: 2022,
      sourceType: 'script',
      globals: { ...gasGlobals, ...logicGlobals, module: 'readonly' },
    },
    // トリガーやメニューから呼ばれるトップレベルの関数は「未使用」と判定しない
    rules: { 'no-unused-vars': ['error', { vars: 'local' }], 'no-redeclare': 'off' },
  },
  {
    files: ['test/**/*.js', 'eslint.config.js'],
    languageOptions: { sourceType: 'commonjs', globals: globals.node },
  },
];

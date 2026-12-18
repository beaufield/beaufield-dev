// 画面の接続先（本番）。
// publishable key は公開前提の鍵（データは行の権限＝RLSと入口関数の権限チェックで守る）。
// secret key・service_role の鍵は絶対にここへ書かない。
window.WS_CONFIG = {
  url: 'https://vzyswiqplxmvpibaoxcq.supabase.co',
  publishableKey: 'sb_publishable_69FUBvb-nnQ8v7AzGN-Gkw_tW8r0wqm',
  env: '',                                         // 画面の上に出す表示。本番では空文字にする
  auth: 'portal',                                  // ポータルのログインで入る
  gasUrl: 'https://script.google.com/macros/s/AKfycbzfXNg50rhpvoQUot-2b0KmP8AFpXgmxuWhv6VZ_-ZhiNmUKVy5B2F69qkZ1-s7mMUQEA/exec',   // 発注アプリGAS（試験用の入口・版78。確認後に本番のURLへ替える）
  portalUrl: 'https://beaufield.github.io/beaufield-dev/'
};

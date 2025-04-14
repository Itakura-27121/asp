<%@ Language=VBScript %>
<% Option Explicit %>

<!-- Rev 25.4.11 default.asp -->

<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「発注入力」・初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'*              : Rev 14.3.27  発注量制限数追加 by 田坂
'*              : Rev 14.7.12  include修正 by 山村
'*              : Rev 14.8.29  商品情報表示レイヤーを利用 by 末永
'*              : Rev 14.10.16 発注実績項目更新処理のレスポンスアップ修正 by 田坂
'*              : Rev 14.11.19 即受け追加発注対応 by 森川
'*              : Rev 14.12.17 IE8で100件表示後のページ遷移がエラーとなる現象を回避 by 田坂
'*              : Rev 14.12.24 発注支援対応 by 森川
'*              : Rev 15.2.24  締時間設定無しチェックを廃止 by 鈴木
'*              : Rev 15.4.10  FC店舗ログイン時に大分類が正しく表示されない不具合対応 by tamura
'*              : Rev 15.4.17  SQLエラーバグ対応 by 福岡
'*              : Rev 15.5.21  No.15_014 全部門発注タブレット対応（Edge対応） by 安田
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 15.12.1  発注条件設定より遷移時リストデータ(店舗/部門/科目/発注分類)チェック追加 by tamura
'*              : Rev 16.3.7   検索ボタンが表示されなくなる不具合に対応 by 吉村
'*              : Rev 16.4.13  発注量テキストにスペースが入るとページ遷移時にエラーとなる不具合に対応 by 土井
'*              : Rev 16.5.13  発注量に「+」,「3 1」等を入力してページ遷移時するとエラーとなる不具合を修正 by 田坂
'*              : Rev 16.6.14  No.16_007 ホンダ開発 by 力久
'*              : Rev 16.9.9   No.16_028 スマホ一発発注　他（Tab部門、発注ﾚｽﾎﾟﾝｽ)by 力久
'*              : Rev 16.11.9  発注分類の連動設定を修正 by 吉村
'*              : Rev 16.11.25 発注分類セレクトの初期値指定処理を修正 by 吉村
'*              :              数値入力用InputNumber導入（スマートフォン追加） by 吉村
'*              : Rev 17.1.17  発注合計金額（明細）が計算されない不具合対応 by 高木
'*              : Rev 17.1.26  No.16_055 iOS10対応(更新押下後に戻るやトップへのボタンが動かないバグの修正) by 藤本
'*              : Rev 17.1.26  No.16_084 発注分類初期値の優先順位変更(s-580) by 藤本
'*              : Rev 17.4.24  No.17_010 【タイムアウト・内部エラー改善①、③】エラー改善を実施 by 吉村
'*              : Rev 17.6.1   No.17_029  Androidタブレット　Chrome最新版（57.0.2987.132）対応 by 力久
'*              : Rev 17.8.10  No.17_043 更新ボタン非表示対応・SQL処理速度改善 by 松尾
'*              : Rev 17.10.4  No.17_052 食材マスタの中間テーブル構築(s-768) by 鈴木
'*              : Rev 18.4.2  【保守対応】商品情報レイヤの摘要文言テキストボックスでEnter押下時のエラー対応 by 末永
'*              : Rev 18.5.9  【保守対応】発注分類リスト取得失敗時の不具合修正（help-2335） by 末永
'*              : Rev 18.11.27 No.18_049 タイムアウト・内部エラー改善(s-894) by 鈴木
'*              : Rev 19.5.24  No.18_015 軽減税率対応(s-57) - ②受発注：入力機能 by 吉村み
'*              : Rev 19.6.18  No.19_007  イートアンド新受発注対応 by 松尾
'*              : Rev 19.10.29 No.19_035 更新後メッセージ調整 by 小川
'*              : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*              : Rev 21.8.11  No.253 接続APサーバー切替り対応_ASP発注入力 SESSIONID削除 AspitID追加 by 横尾
'*              : Rev 21.9.3   No.261 発注支援機能の強化（s-1122） by 鈴木
'*              : Rev 22.2.1   No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'*              : Rev 22.2.18  No.318 レスポンス改善対応（s-1144） by 西野
'*              : Rev 22.4.7   No.321 発注支援機能の強化（s-1149） by 川上
'*              : Rev 22.7.7  V2A9-301 iOS15・iPadOS15対応(s-1139) by中間
'*              : Rev 23.2.28  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'*              : Rev 23.3.3   V2A9-447 発注支援システムにおける発注入力自動更新機能（s-1204） by 吉村
'*              : Rev 23.3.31  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'*              : Rev 23.8.8  【保守対応】V2A9-872 発注入力　タイムアウトエラー（help-9959） by 松尾
'*              : Rev 23.11.7  V2A9-450 レスポンス向上対応 第2フェーズ（s-1208） by 阿部
'*              : Rev 24.06.17 V2A9-856 iOS17・Android13対応 by メーダーヴィ
'*              : Rev 25.1.20  V2A9-1183 発注入力（発注支援）検索エラーレスポンス対応 (help-13160) by tamura
'*              : Rev 24.03.06 V2A9-1207 部門違い発注データの再発生 (help-13428) by 廣瀬
'*              : Rev 25.3.10  V2A9-1201 不正発注データの制御の件 (s-1409) by 吉村
'*              : Rev 25.4.11  V2A9-1105 スマートフォン・タブレット端末のAndroid14対応（s-1366） by メーダーヴィ
'************************************************************************

%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/hacchu_bunrui_hacchu/HacchuBunruiHacchu.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/hacchu_bunrui_hacchu/HacchuBunruiHacchu_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/shiiresaki_thf020/Shiiresaki_thf020_Select.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/shiiresaki_thf020/Shiiresaki_thf020_Select_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/shiiresaki_thf020/Shiiresaki_thf020_Search.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/shiiresaki_thf020/Shiiresaki_thf020_Search_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/haisou_pattern_thf020/HaisouPatternSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_order_cpt.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/layer/safetyfoodinfo/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bumon/BumonSelect_js.asp"-->

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../thf020/const.asp"-->
<!--#INCLUDE FILE="../thf020/common.asp"-->
<!--#INCLUDE FILE="../thf020/UserActionLog.asp"-->
<!--#INCLUDE FILE="../thf020/default_html.asp"-->
<!--#INCLUDE FILE="../thf020/default_js.asp"-->
<!--#INCLUDE FILE="../thf020/default_vbs.asp"-->

<!--#INCLUDE FILE="../thf020/meisai_html.asp"-->
<!--#INCLUDE FILE="../thf020/meisai_js.asp"-->
<!--#INCLUDE FILE="../thf020/meisai_vbs.asp"-->

<%
SESSION("PROCID") = "THF020"		'値はTXX990のような形式のプログラムID
apstrLogName = SESSION("PROCID")
apintFcMode = G_CON_FC_MODE_NORMAL

Call asInitialize_Default()


'フォルダ説明
'　================================================================
'　|
'　|●images
'　|　このプログラムでのみ利用する画像ファイルを配置する。
'　|
'　================================================================
'
'
'ファイル説明
'　================================================================
'　|
'　|●default_***.asp
'　|　画面処理と表示の制御、全画面共通の処理
'　|
'　|●meisai_***.asp
'　|　明細検索、表示画面の処理
'　|
'　|●function_TuikaHatchu_vbs.asp
'　|　即受追加発注実行時に使用する関数
'　|
'　|●const.asp
'　|　各種定数および、定数的に使用するモジュールグローバル変数を宣言
'　|
'　|●command.asp
'　|　画面コマンドボタン部のHTML
'　|
'　|●common.asp
'　|　画面内共通処理
'　|
'　|●error.asp
'　|　エラー画面のHTML
'　|
'　|●program.css
'　|　プログラム固有のスタイルシート
'　|
'　|●title.asp
'　|　画面タイトル部のHTML
'　|
'　|●UserActionLog.asp
'　|　アクションログ関連関数
'　|
'　================================================================
%>

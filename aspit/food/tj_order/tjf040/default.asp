<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 18.9.4 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 14.2.12  新規作成 by 内田
'*              : Rev 14.7.24  WG_卸在庫引当食材の登録・ActionLog出力の障害対応 by 内田
'*              : Rev 14.7.25  タイムアウトエラー対応 by tamura
'*              : Rev 14.10.22 MonitorLog出力 by 西野
'*              : Rev 14.12.2  発注区分対象追加対応 by 藤本
'*              : Rev 16.3.14  SQLのタイムアウトエラー修正 by 末永
'*              : Rev 17.5.16  No.17_014 タイムアウト・内部エラー改善  by 西野
'*              : Rev 17.11.16 No.17_066 買掛締済の未検品、未出荷伝票の表示制御(s-50) by 吉村み
'*              : Rev 18.6.15  No.18_029  【ウオクニ様対応含む】使用日対応(s-856)対応 by 石川
'*              : Rev 18.9.4   No.18_037 レスポンス改善(s-867)対応 by 鈴木
'************************************************************************
' ⇒PCでしか使用しない機能の場合、vbs_multidevice.aspを削除してください
' ⇒共通セレクトボックス・検索レイヤーを使用しない場合、selectbox_paramを削除してください
' ⇒旧型の共通セレクトボックス・検索レイヤー部品を使う場合はselectboxが必要です
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/shiiresaki_haisou_pattern/ShiiresakiHaisouPatternSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kamoku/KamokuSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kamoku/KamokuSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_order.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql_shokuzai.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tjf040/const.asp"-->
<!--#INCLUDE FILE="../tjf040/default_html.asp"-->
<!--#INCLUDE FILE="../tjf040/default_js.asp"-->
<!--#INCLUDE FILE="../tjf040/default_vbs.asp"-->

<!--#INCLUDE FILE="../tjf040/meisai_html.asp"-->
<!--#INCLUDE FILE="../tjf040/meisai_js.asp"-->
<!--#INCLUDE FILE="../tjf040/meisai_vbs.asp"-->

<!--#INCLUDE FILE="../tjf040/meisai_html_SmartPhone.asp"-->
<!--#INCLUDE FILE="../tjf040/meisai_html_Tablet.asp"-->

<%
SESSION("PROCID") = "tjf040"		'値はTXX990のような形式のプログラムID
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
'　|●***_Tablet.asp
'　|　タブレット用画面
'　|
'　|●***_SmartPhone.asp
'　|　スマートフォン用画面
'　|
'　|●const.asp
'　|　各種定数および、定数的に使用するモジュールグローバル変数を宣言
'　|
'　|●command.asp
'　|　画面コマンドボタン部のHTML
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
'　|●ajax_multidevice.asp
'　|　スマートフォン、タブレット画面ヘッダ・フッタ部のHTML
'　|
'　================================================================
%>

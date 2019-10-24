<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 16.8.23 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev.13.12.17 新規作成 by 内田
'*              : Rev.14.10.20 検索SQL高速化 by 鈴木
'*              : Rev 14.10.22 MonitorLog出力 by 西野
'*              : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
'*              : Rev 16.5.19  No.16_007 ホンダ開発(#208) by 藤本
'*              : Rev 16.8.23  No.16_034 レスポンス改善対応 by 森川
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
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bumon/BumonSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki_haisou_pattern/ShiiresakiHaisouPatternSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tsf040/const.asp"-->
<!--#INCLUDE FILE="../tsf040/default_html.asp"-->
<!--#INCLUDE FILE="../tsf040/default_js.asp"-->
<!--#INCLUDE FILE="../tsf040/default_vbs.asp"-->

<!--#INCLUDE FILE="../tsf040/meisai_html.asp"-->
<!--#INCLUDE FILE="../tsf040/meisai_js.asp"-->
<!--#INCLUDE FILE="../tsf040/meisai_vbs.asp"-->

<!--#INCLUDE FILE="../tsf040/meisai_html_SmartPhone.asp"-->
<!--#INCLUDE FILE="../tsf040/meisai_html_Tablet.asp"-->

<%
SESSION("PROCID") = "tsf040"		'値はTXX990のような形式のプログラムID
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

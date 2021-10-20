<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 21.10.20 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'*              : Rev 14.7.14 呼び出し元画面より取得した企業CDを使用 by 福岡
'*              : Rev 17.5.25 店舗ログイン時、企業名称に別の企業の名称が入ってしまう不具合を修正(help-857) by 末永
'*          　  : Rev 17.8.18 【保守対応】同一企業食材CDで異なる業者食材情報が紐付いたデータ存在時の内部エラー対応(help-1378) by 末永
'*              : Rev 18.7.18 タイムアウト秒数延長対応(30s→90s) by 末永
'*              : Rev 19.5.23 オーダブック印刷レスポンス改善（s-954）by 末永
'*              : Rev 21.10.20 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応 by 吉村
'************************************************************************
' ⇒PCでしか使用しない機能の場合、vbs_multidevice.aspを削除してください
' ⇒共通セレクトボックス・検索レイヤーを使用しない場合、selectbox_paramを削除してください
' ⇒旧型の共通セレクトボックス・検索レイヤー部品を使う場合はselectboxが必要です
%>
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/hacchu_bunrui_gyotai/HacchuBunruiGyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/hacchu_bunrui_gyotai/HacchuBunruiGyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/hacchu_bunrui_tenpo/HacchuBunruiTenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/hacchu_bunrui_tenpo/HacchuBunruiTenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/gyotai/GyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/gyotai/GyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/hacchu_bunrui_gyotai/HacchuBunruiGyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/hacchu_bunrui_tenpo/HacchuBunruiTenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch_js.asp"-->

<!--#INCLUDE FILE="../tmr270/const.asp"-->
<!--#INCLUDE FILE="../tmr270/default_html.asp"-->
<!--#INCLUDE FILE="../tmr270/default_js.asp"-->
<!--#INCLUDE FILE="../tmr270/default_vbs.asp"-->

<!--#INCLUDE FILE="../tmr270/meisai_html.asp"-->
<!--#INCLUDE FILE="../tmr270/meisai_js.asp"-->
<!--#INCLUDE FILE="../tmr270/meisai_vbs.asp"-->

<!--#INCLUDE FILE="../tmr270/title_html.asp"-->
<!--#INCLUDE FILE="../tmr270/title_js.asp"-->

<!--#INCLUDE FILE="../tmr270/titleLayer_html.asp"-->
<!--#INCLUDE FILE="../tmr270/titleLayer_js.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->

<!--#INCLUDE FILE="../tmr270/selectbox_param_special/hacchu_bunrui_gyotai/HacchuBunruiGyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../tmr270/selectbox_param_special/hacchu_bunrui_tenpo/HacchuBunruiTenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../tmr270/selectbox_shiiresaki_special/hacchu_bunrui_gyotai/HacchuBunruiGyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../tmr270/selectbox_shiiresaki_special/hacchu_bunrui_tenpo/HacchuBunruiTenpoSelect_js.asp"-->


<%
SESSION("PROCID") = "tmr270"
apstrLogName = SESSION("PROCID")
apintFcMode = G_CON_FC_MODE_NORMAL

Call asInitialize_Default()

%>

<%
'フォルダ説明
'　================================================================
'　|
'　|●selectbox_param_special
'　|⇒
'　|　●hacchu_bunrui_gyotai
'　|　独自関数…csIncludeHacchuBunruiGyotaiSelectHeader_Param に基準日の絞込を加えたもの
'　|
'　|　●hacchu_bunrui_tenpo
'　|　独自関数…csIncludeHacchuBunruiTenpoSelectHeader_Param に基準日の絞込を加えたもの
'　|
'　|
'　|●selectbox_shiiresaki_special
'　|⇒
'　|　●hacchu_bunrui_gyotai
'　|　独自関数…csIncludeHacchuBunruiGyotaiSelectHeader_Shiiresaki に基準日の絞込を加えたもの
'　|
'　|　●hacchu_bunrui_tenpo
'　|　独自関数…csIncludeHacchuBunruiTenpoSelectHeader_Shiiresaki に基準日の絞込を加えたもの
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
'　|●preview_ajax.asp
'　|　帳票出力用ワーク作成処理
'　|
'　|●title_***.asp
'　|　タイトル設定画面の処理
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
'　|●pop_pdf.asp
'　|　帳票出力ポップアップ画面
'　|
'　|●tmr270.css
'　|　プログラム固有のスタイルシート
'　|
'　|●title.asp
'　|　画面タイトル部のHTML
'　|
'　================================================================
 %>
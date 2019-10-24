<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 18.5.17 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 18.5.17 No.18_026  理論在庫確認機能開発の件(s-849) 新規作成(tmr270よりコピー) by 藤本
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
<!--#INCLUDE FILE="../tgr520/selectbox_param/chukanKigyo_tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../tgr520/selectbox_param/chukanKigyo_tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/hacchu_bunrui_tg/HacchuBunrui_tg_Select.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/hacchu_bunrui_tg/HacchuBunrui_tg_Select_js.asp"-->

<!--#INCLUDE FILE="../tgr520/const.asp"-->
<!--#INCLUDE FILE="../tgr520/default_html.asp"-->
<!--#INCLUDE FILE="../tgr520/default_js.asp"-->
<!--#INCLUDE FILE="../tgr520/default_vbs.asp"-->

<!--#INCLUDE FILE="../tgr520/meisai_html.asp"-->
<!--#INCLUDE FILE="../tgr520/meisai_js.asp"-->
<!--#INCLUDE FILE="../tgr520/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->


<%
SESSION("PROCID") = "tgr520"
If agblnDebugMode Then
    agstrLogName = SESSION("PROCID") & "_DebugMode"
Else
    agstrLogName = SESSION("PROCID")
End If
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
'　|●tgr520.css
'　|　プログラム固有のスタイルシート
'　|
'　|●title.asp
'　|　画面タイトル部のHTML
'　|
'　================================================================
 %>
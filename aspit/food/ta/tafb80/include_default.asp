<!-- include_default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : include_default.asp
'*  機能概要    : includeされるファイルを一括で呼び出す（default.asp用）
'*  備考        : default.asp以外からの利用を禁止！！！
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************
'★★★INCLUDEは最小限になるように調整してください★★★
'
'共通系INCLUDE'
' 帳票を使う場合：common/svfAccessor.aspとcommon_t/vbs_vbscript_print.aspを追加'
' PCでしか使用しない場合：common_t/vbs_multidevice.aspを削除'
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->          <%'共通HTML定義ファイル'%>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"--> <%'VBScript標準関数ファイル（HTML用機能）'%>

<%
'セレクト・検索レイヤ関連INCLUDE'
' セレクト・検索レイヤが無くてもselectbox_param/common.aspは多くの場合必要'
' セレクト・検索レイヤがある場合selectbox_param/common_js.aspも必要'
' あとは必要なaspを追加'
%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->

<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/kigyo_fetch_tafb80/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/kigyo_fetch_tafb80/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/kigyo_fetch_tafb80/KigyoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/kigyo_fetch_tafb80/KigyoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/tenpo_fetch_tafb80/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/tenpo_fetch_tafb80/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/tenpo_fetch_tafb80/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/tenpo_fetch_tafb80/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/kigyo_kensaku_tafb80/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/kigyo_kensaku_tafb80/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/kigyo_kensaku_tafb80/KigyoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/kigyo_kensaku_tafb80/KigyoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/tenpo_kensaku_tafb80/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/tenpo_kensaku_tafb80/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/tenpo_kensaku_tafb80/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/tenpo_kensaku_tafb80/TenpoSearch_js.asp"-->

<%'個別機能INCLUDE'%>
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tafb80/default_const.asp"-->
<!--#INCLUDE FILE="../tafb80/default_dim.asp"-->
<!--#INCLUDE FILE="../tafb80/default_dispatcher.asp"-->
<!--#INCLUDE FILE="../tafb80/default_framework.asp"-->
<!--#INCLUDE FILE="../tafb80/default_vbsfunction.asp"-->

<!--#INCLUDE FILE="../tafb80/kensaku_html.asp"-->
<!--#INCLUDE FILE="../tafb80/kensaku_js.asp"-->
<!--#INCLUDE FILE="../tafb80/kensaku_vbs.asp"-->

<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 14.4.24 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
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
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->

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
SESSION("PROCID") = "tmr271"
apstrLogName = SESSION("PROCID")
apintFcMode = G_CON_FC_MODE_SEE


Call asInitialize_Default()
%>

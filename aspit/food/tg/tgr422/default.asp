<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 14.7.2 default.asp -->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「棚卸分析比較表」・初期アクセスファイル(ＦＣザー)
'*  備考        : 【アメイズ専用】(※標準版はtgr472)  
'*  更新履歴    : Rev 13.7.4   新規作成 by 佐藤
'*              : Rev 14.7.2   No.13_023 アメイズ発注支援再構築・対応  by 吉村
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->

<!--#INCLUDE FILE="../../../food/common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/bumon/BumonSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/bumon/BumonSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/daibunrui/DaiBunruiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/daibunrui/DaiBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/chubunrui/ChuBunruiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/chubunrui/ChuBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSelect_js.asp"-->

<!--#INCLUDE FILE="../tgr420/const.asp"-->
<!--#INCLUDE FILE="../tgr420/default_html.asp"-->
<!--#INCLUDE FILE="../tgr420/default_js.asp"-->
<!--#INCLUDE FILE="../tgr420/default_vbs.asp"-->

<!--#INCLUDE FILE="../tgr420/meisai_html.asp"-->
<!--#INCLUDE FILE="../tgr420/meisai_js.asp"-->
<!--#INCLUDE FILE="../tgr420/meisai_vbs.asp"-->


<%
SESSION("PROCID") = "TGR422"
If apblnConst_DebugMode Then
	apstrLogName = SESSION("PROCID") & "_DebugMode"
Else
	apstrLogName = SESSION("PROCID")
End If
apintFcMode = G_CON_FC_MODE_SER


Call asInitialize_Default()


'　============================================================================
'　|フォルダ説明・ファイル説明は通常ログイン用のdefault.aspを参照してください
'　============================================================================
%>

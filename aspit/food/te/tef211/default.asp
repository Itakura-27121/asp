<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 14.9.17 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 月間シフト入力・初期アクセスファイル(ＦＣジー)
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
%>
<%'共通系INCLUDE'%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->			<% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	<% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->	<% 'マルチデバイス対応 %>

<%'セレクト・検索レイヤ関連INCLUDE'%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/busho/BushoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/busho/BushoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kanrikubun/KanriKubunSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kanrikubun/KanriKubunSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/jugyoin/JugyoinSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/jugyoin/JugyoinSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->

<%'個別機能INCLUDE'%>
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tef210/const.asp"-->
<!--#INCLUDE FILE="../tef210/default_html.asp"-->
<!--#INCLUDE FILE="../tef210/default_js.asp"-->
<!--#INCLUDE FILE="../tef210/default_vbs.asp"-->

<!--#INCLUDE FILE="../tef210/meisai_html.asp"-->
<!--#INCLUDE FILE="../tef210/meisai_js.asp"-->
<!--#INCLUDE FILE="../tef210/meisai_vbs.asp"-->

<!--#INCLUDE FILE="../tef210/meisai_jinkenhi_vbs.asp"-->
<!--#INCLUDE FILE="../tef210/meisai_search_html.asp"-->
<!--#INCLUDE FILE="../tef210/meisai_search_vbs.asp"-->

<%
SESSION("PROCID") = "tef211"
If apblnConst_DebugMode Then
	apstrLogName = SESSION("PROCID") & "_DebugMode"
Else
	apstrLogName = SESSION("PROCID")
End If
apintFcMode = G_CON_FC_MODE_SEE


Call asInitialize_Default()


'　============================================================================
'　|フォルダ説明・ファイル説明は通常ログイン用のdefault.aspを参照してください
'　============================================================================
%>

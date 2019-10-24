<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 14.10.21 -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->			
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/ta/common/include.asp"-->
<!--#INCLUDE FILE="../../../drillDown.asp"-->
<!--#INCLUDE FILE="../tar820/default_common.asp"-->
<!--#INCLUDE FILE="../tar820/kensaku.asp"-->
<!--#INCLUDE FILE="../tar820/kensaku_js.asp"-->
<!--#INCLUDE FILE="../tar820/message.asp"-->
<%
'************************************************************************
'*	ファイル名		: default.asp
'*	機能概要		: 営業日報：開始画面
'*	備考			:
'*	更新履歴		: Rev 11.7.8  新規作成 by 吉村
'*                  : Rev 14.10.21 includeファイルの変更  by 末永
'************************************************************************
'モジュール定数
Const P_CON_PROCID				= "TAR822"
Const P_CON_LOG_NAME			= "tar822"

	SESSION("PROCID") = P_CON_PROCID

	'メイン処理
	Call asMain

	'HTML処理
	Call asHtml
%>

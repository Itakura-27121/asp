<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 15.6.18 default.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<!--#INCLUDE FILE="../../common/format.asp"-->
<!--#INCLUDE FILE="../../common/javascript.asp"-->
<!--#INCLUDE FILE="../../common/javacheck.asp"-->

<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->	
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/common.asp"-->

<!--#INCLUDE FILE="../../common_t/selectbox/kigyo/KigyoSelect_js.asp"-->

<!--#INCLUDE FILE="../tsf230/common_vbs.asp"-->
<!--#INCLUDE FILE="../tsf230/common_js.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../common_t/maintenance_vbs.asp"-->
<%
'************************************************************************
'*	ファイル名		: default.asp
'*	機能概要		: 会計連携ダウンロード：初期画面を表示(ｼﾞｰ本部機能)
'*	備考			:
'*	更新履歴		: Rev 15.6.18 新規作成 by 高木
'************************************************************************

	SESSION("PROCID") = "TSF231"
%>

<!--#INCLUDE FILE="../tsf230/default_Control.asp"-->

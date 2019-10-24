<%@ Language=VBScript %>
<% Option Explicit %>
<!--Revision 13.3.6-->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../tara30/kensaku.asp"-->
<%
'************************************************************************
'*  ファイル名　　: default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示(売上統計 虎Corp.)
'*  備考　　　　　:
'*  更新履歴　    : Rev 13.3.6 新規作成 by 福岡
'************************************************************************
%>

<%
	SESSION("PROCID") = "TARA33"
%>

<!--#INCLUDE FILE="../tara30/common.asp"-->
<!--#INCLUDE FILE="../../common_t/layer/detailanalyze/include.asp"-->
<%
	Call asMain()

	Call asCreateDefaultHtml()
%>
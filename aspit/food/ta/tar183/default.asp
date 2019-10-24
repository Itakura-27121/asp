<%@ Language=VBScript %>
<% Option Explicit %>
<!--Revision 11.8.4-->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../tar180/kensaku.asp"-->
<%
'************************************************************************
'*  ファイル名　　: default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.8.4 新規作成 by 神田
'************************************************************************
%>

<%
	SESSION("PROCID") = "TAR183"
%>

<!--#INCLUDE FILE="../tar180/common.asp"-->
<!--#INCLUDE FILE="../../common_t/layer/detailanalyze/include.asp"-->

<%
	Call asMain()

	Call asCreateDefaultHtml()
%>
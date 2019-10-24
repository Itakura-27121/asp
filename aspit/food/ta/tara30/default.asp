<%@ Language=VBScript %>
<% Option Explicit %>
<!--Revision 14.10.21-->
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
'*  更新履歴　    : Rev 13.3.6  新規作成 by 福岡
'*  更新履歴　    : Rev 13.7.25 皿数の集計方法変更対応　by 土井
'*                : Rev 14.10.21 includeファイルの変更  by 末永
'************************************************************************
%>

<%
	SESSION("PROCID") = "TARA30"
%>

<!--#INCLUDE FILE="../tara30/common.asp"-->
<!--#INCLUDE FILE="../../common_t/layer/detailanalyze/include.asp"-->
<%
	Call asMain()

	Call asCreateDefaultHtml()
%>
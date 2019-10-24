<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 12.2.2 default.asp -->
<%
'************************************************************************
'*  ファイル名	: default.asp
'*  機能概要	: 初期画面を表示
'*  備考　　　　:
'*  更新履歴　　: Rev 12.2.2 新規作成 by 高木
'************************************************************************
	'--- SESSIONIDを設定
	SESSION("PROCID") = "THR350"

%>
<!--#INCLUDE FILE="../thr350/default_ctrl.asp"-->

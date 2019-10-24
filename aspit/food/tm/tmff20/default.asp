<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 12.11.1 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2012/11/1 Ver 001 版数を001とする by 井上
'************************************************************************

	'SESSIONIDを設定
	SESSION("PROCID") = "TMFF20"

	'セッションの値設定
	Call cfSessionSet
		
	'セッションチェック
	If Not cfSessionCheck_t() Then
		Response.End()
	End If

	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
%>

<% 'メイン処理呼出 %>
<!--#INCLUDE FILE="common.asp"-->
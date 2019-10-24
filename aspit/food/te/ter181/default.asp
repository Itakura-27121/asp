<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 12.5.14 -->
<%
'************************************************************************
' INCLUDE


'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/include.asp"-->
<!--#INCLUDE FILE="../../common_t/layer/detailanalyze/include.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->

<!--#INCLUDE FILE="../ter180/common.asp"-->
<!--#INCLUDE FILE="../ter180/kensaku.asp"-->
<!--#INCLUDE FILE="../ter180/error.asp"-->
<!--#INCLUDE FILE="../ter180/kensaku_js.asp"-->


<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.5.15 新規作成 by 小川
'************************************************************************

	'SESSIONIDを設定
	SESSION("PROCID") = "TER181"

	'セッションの値設定
	Call cfSessionSet
		
	Call asMakeMain
	
	'セッションチェック
	If Not cfSessionCheck_t() Then
		Response.End()
	End If

	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	
	'初期処理呼出
	Call asMainInit()
	
	'HTML作成
	Call asCreateHTML()
%>


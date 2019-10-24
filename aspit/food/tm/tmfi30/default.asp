<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 12.5.25 -->
<%
'************************************************************************
' INCLUDE

'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../common_t/include.asp"-->

<!--#INCLUDE FILE="../../common_t/layer/detailanalyze/include.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->


<!--#INCLUDE FILE="../../common_t/selectbox/include.asp"-->

<!--#INCLUDE FILE="tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="tenpo/TenpoSearch_js.asp"-->

<!--#INCLUDE FILE="menu/MenuSearch.asp"-->
<!--#INCLUDE FILE="menu/MenuSearch_js.asp"-->
<!--#INCLUDE FILE="menu/MenuBumonSelect_js.asp"-->

<!--#INCLUDE FILE="common.asp"-->
<!--#INCLUDE FILE="kensaku.asp"-->
<!--#INCLUDE FILE="error.asp"-->
<!--#INCLUDE FILE="kensaku_js.asp"-->
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　	  : Rev12.5.25 新規作成 by 佐藤
'************************************************************************

	'SESSIONIDを設定
	SESSION("PROCID") = "TMFI30"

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


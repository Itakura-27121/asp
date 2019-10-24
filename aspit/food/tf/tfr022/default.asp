<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 12.7.4 -->
<%
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/format.asp"-->
<!--#INCLUDE FILE="../../common/javacheck.asp"-->
<!--#INCLUDE FILE="../../common/javascript.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/include.asp"-->

<!--#INCLUDE FILE="../../common_t/layer/detailanalyze/include.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->

<!--#INCLUDE FILE="../tfr020/common.asp"-->
<!--#INCLUDE FILE="../tfr020/kensaku.asp"-->
<!--#INCLUDE FILE="../tfr020/error.asp"-->
<!--#INCLUDE FILE="../tfr020/crw_js.asp"-->
<!--#INCLUDE FILE="../tfr020/kensaku_js.asp"-->
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.4.10 新規作成 by 佐藤
'************************************************************************

	'SESSIONIDを設定
	SESSION("PROCID") = "TFR022"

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


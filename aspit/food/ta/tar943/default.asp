<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 16.12.15 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->	
<!--#INCLUDE FILE="../tar940/common.asp"-->
<%
'************************************************************************
'*  ファイル名　　: default.asp
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴      : Rev 16.12.15 新規作成 by 力久
'************************************************************************
	'SESSIONIDを設定
	SESSION("PROCID") = "TAR943"

	'セッションの値設定
	Call cfSessionSet
		
	'セッションチェック
	If Not cfSessionCheck_t() Then
		Response.End()
	End If

	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	
	'メイン処理呼出
	Call asMainInit()
	
	'画面表示
	Call asCreateHTML()
%>
<%@ Language=VBScript %>
<% Option Explicit %>
<!-- default.asp Rev 18.1.31 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->			
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/fcTenpoSelect/fcTenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../common_t/layer/detailanalyze/include.asp"-->
<!--#INCLUDE FILE="../../ta/common/include.asp"-->
<!--#INCLUDE FILE="../../../drillDown.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->

<!--#INCLUDE FILE="title_js.asp"-->
<!--#INCLUDE FILE="common_js.asp"-->
<!--#INCLUDE FILE="command_js.asp"-->
<!--#INCLUDE FILE="kensaku.asp"-->
<!--#INCLUDE FILE="kensaku_js.asp"-->
<!--#INCLUDE FILE="error.asp"-->
<!--#INCLUDE FILE="error_js.asp"-->
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　    : Rev 11.6.17 新規作成 by 江崎
'*                : Rev 14.10.21 includeファイルの変更  by 末永
'*                : Rev 18.1.31  No.18_004 ASPITサーバー移行に伴うプログラム改修(s-826) SQLNCLI使用停止 by tamura
'************************************************************************

	'SESSIONIDを設定
	SESSION("PROCID") = "TAR220"
	
	'セッションの値設定
	Call cfSessionSet

	Call asMakeMain

	'セッションチェック
	If Not cfSessionCheck_t() Then
		Response.End()
	End If

	'画面の使用制限チェック
	Call csCheckUseFunction(SESSION("PROCID"))
%>

<% 'メイン処理呼出 %>
<!--#INCLUDE FILE="common.asp"-->
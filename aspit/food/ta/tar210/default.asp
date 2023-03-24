<%@ Language=VBScript %>
<% Option Explicit %>
<!-- default.asp Rev 23.2.28 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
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
<!--#INCLUDE FILE="../../../food/common_t/layer/detailanalyze/include.asp"-->
<!--#INCLUDE FILE="../../ta/common/include.asp"-->
<!--#INCLUDE FILE="../../../drillDown.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->

<!--#INCLUDE FILE="title_js.asp"-->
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
'*  更新履歴　    : Rev 11.7.18 新規作成 by T.Yamamura
'*                : Rev 14.10.21 includeファイルの変更  by 末永
'*          　    : Rev.17.1.13 年度表示修正 by 佐藤
'*          　    : Rev 22.7.7  V2A9-301 iOS15・iPadOS15対応(s-1139) by中間
'*                : Rev 23.2.28  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'************************************************************************

	'SESSIONIDを設定
	SESSION("PROCID") = "TAR210"
	'詳細分析用
	call asMakeMain
	
	'セッションの値設定
	Call cfSessionSet

	'セッションチェック
	If Not cfSessionCheck_t() Then
		Response.End()
	End If

	'画面の使用制限チェック
	Call csCheckUseFunction(SESSION("PROCID"))
%>

<% 'メイン処理呼出 %>
<!--#INCLUDE FILE="common.asp"-->
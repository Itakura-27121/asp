<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../common_t/include.asp"-->
<!--#INCLUDE FILE="../common/multidevice.asp"-->
<!--#INCLUDE FILE="common.asp"-->
<!--#INCLUDE FILE="MenuCategory_vbs.asp"-->
<!--#INCLUDE FILE="MenuCategory_html.asp"-->
<!--#INCLUDE FILE="MenuCategory_js.asp"-->
<%
'************************************************************************
'*  ファイル名	: MenuCategory.asp
'*  機能概要	: カテゴリー画面を表示
'*  備考		:
'*  更新履歴	: Rev 11.4.25 新規作成 by 鈴木
'************************************************************************
	
	'---------------------------------------------
	' 表示用データ取得処理
	'---------------------------------------------
	If asCategoryMain() = False Then
		Call asErrorHtml_Frame(agintCategory_SystemId, agintCategory_ErrorCd)
		Response.End()
	End If
	
	'---------------------------------------------
	' HTML出力
	'---------------------------------------------
	Call asCategoryHtml()
	
%>



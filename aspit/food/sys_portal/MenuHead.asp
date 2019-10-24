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
<!--#INCLUDE FILE="MenuHead_vbs.asp"-->
<!--#INCLUDE FILE="MenuHead_html.asp"-->
<!--#INCLUDE FILE="MenuHead_js.asp"-->
<%
'************************************************************************
'*  ファイル名	: MenuHead.asp
'*  機能概要	: ヘッダ画面を表示
'*  備考		:
'*  更新履歴	: Rev 11.4.25 新規作成 by 鈴木
'************************************************************************
	
	'---------------------------------------------
	' 表示用データ取得
	'---------------------------------------------
	If afHeaderMain() = False Then
		Call asErrorHtml_Frame(agintHeader_SystemId, agintHeader_ErrorCd)
		Response.End()
	End If
	
	
	'---------------------------------------------
	' ヘッダ部HTML出力
	'---------------------------------------------
	Call asHeaderHtml()
%>



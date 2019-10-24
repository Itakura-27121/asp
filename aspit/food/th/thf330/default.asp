<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 12.8.17 default.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/include.asp"-->
<!--#INCLUDE FILE="../thf330/common_vbs.asp"-->
<%
'************************************************************************
'*	ファイル名		: common_vbs.asp
'*	機能概要		: 卸在庫実績ダウンロード：初期画面を表示
'*	備考			:
'*	更新履歴		: Rev 11.11.14 新規作成 by 高木
'*　　　　        　: Rev 12.8.17  不正型変換対応 by 土井
'************************************************************************

	SESSION("PROCID") = "THF330"
%>

<!--#INCLUDE FILE="../thf330/default_Control.asp"-->

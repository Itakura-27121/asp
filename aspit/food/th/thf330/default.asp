<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 21.12.28 -->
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
'*  ファイル名  : default.asp
'*  機能概要    : 卸在庫実績ダウンロード：初期画面を表示
'*  備考        :
'*  更新履歴    : Rev 11.11.14 新規作成 by 高木
'*              : Rev 12.8.17  不正型変換対応 by 土井
'*              : Rev 21.12.28 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************

	SESSION("PROCID") = "THF330"
%>

<!--#INCLUDE FILE="../thf330/default_Control.asp"-->

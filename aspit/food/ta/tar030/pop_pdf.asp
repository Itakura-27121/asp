<%@ Language=VBScript %>
<% Option Explicit %>
<!-- pop_pdf.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="common.asp"-->
<%
'************************************************************************
'*  ファイル名　  : pop_pdf.asp
'*  機能概要　　　: PDF画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.7.7 新規作成  by 田坂
'*      　　　　　: Rev.13.2.27 IN/OUT別時間別売上一覧追加(虎Corp) by 福岡
'*                : Rev 14.10.21 includeファイルの変更  by 末永
'************************************************************************

' Upd -S- Rev 13.2.27
'	Call csShowPdf(Request("hidPdfName"), P_CON_TITLE & "プレビュー", "0", "A4")
	Call csShowPdf(Request("hidPdfName"), P_CON_TITLE & "プレビュー", Request("TateYoko"), "A4")
' Upd -E- Rev 13.2.27

%>

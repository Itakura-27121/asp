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
'*  更新履歴　　　: Rev 11.6.29 新規作成  by 田坂
'*                : Rev 14.10.21 includeファイルの変更  by 末永
'************************************************************************

	Call csShowPdf(Request("hidPdfName"), P_CON_TITLE & "プレビュー", "0", "A4")

%>

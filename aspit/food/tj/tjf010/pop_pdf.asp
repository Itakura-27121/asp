<%@ Language=VBScript %>
<% Option Explicit %>
<!-- pop_pdf.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="common.asp"-->
<%
'************************************************************************
'*  ファイル名　　: pop_pdf.asp
'*  機能概要　　　: PDF画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.11.17 新規作成  by 田坂
'*  　　　　　　　: Rev.12.6.15  出力パターンの追加、受注内容の画面表示 by 神田
'************************************************************************
Dim xHoukou

	'縦型
	xHoukou = "1"
	If CStr(Request("rdoJuchuShuturyokuTanni")) = CStr(P_CON_SHUTURYOKUTANNI_SHOKUZAI) Then
		'横型
		xHoukou = "0"
	End If

	Call csShowPdf(Request("hidPdfName"), P_CON_TITLE & "プレビュー", xHoukou, "A4")

%>

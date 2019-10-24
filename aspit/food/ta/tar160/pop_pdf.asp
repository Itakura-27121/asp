<!-- pop_pdf.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common/javacheck.asp"-->
<!--#INCLUDE FILE="../../common/javascript.asp"-->
<!--#INCLUDE FILE="../../common/format.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../common/svfAccessor.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_sql.asp"-->
<%
'************************************************************************
'*  ファイル名　  : pop_pdf.asp
'*  機能概要　　　: PDF画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.6.2 新規作成  by 池松
'************************************************************************

	Call csShowPdf(Request("hidPdfName"), "ABC分析プレビュー", 1, "A4")
%>

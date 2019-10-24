<!-- pop_pdf.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<%
'************************************************************************
'*  ファイル名  : pop_pdf.asp
'*  機能概要    : PDF画面を表示
'*  備考        : 
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
	Call csShowPdf(Request("hidPdfName"), "棚卸分析比較表", 1, "A4")
%>

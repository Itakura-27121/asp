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

<!--#INCLUDE FILE="../tjr080/const.asp"-->
<%
'************************************************************************
'*  ファイル名  : pop_pdf.asp
'*  機能概要    : PDF画面を表示
'*  備考        : hidPdfFileName   … PDFファイル名
'*              : hidTitleBrowser  … ブラウザタイトル
'*              : hidDirectionType … 用紙の向き(0:縦向き 1:横向き)
'*  更新履歴　  : Rev 14.2.17 新規作成 by 森川
'************************************************************************
	Dim xPdfFileName	'PDFファイル名
	Dim xTitleBrowser	'ブラウザタイトル
	Dim xDirectionType	'用紙の向き(0:縦向き 1:横向き)
	Dim xPdfSize		'PDFのサイズ。現在は"A4"、"A3"のみ対応。
	
	xPdfFileName = Request("hidPdfName")
	xTitleBrowser = "納品明細書"
	xDirectionType = "1"
	xPdfSize = "A4"

	Call csShowPdf(xPdfFileName, xTitleBrowser, xDirectionType, xPdfSize)

%>

<%@ Language=VBScript %>
<% Option Explicit %>
<!-- pop_pdf.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<%
'************************************************************************
'*  ファイル名  : pop_pdf.asp
'*  機能概要    : PDF画面を表示
'*  備考        : hidPdfFileName   … PDFファイル名
'*              : hidTitleBrowser  … ブラウザタイトル
'*              : hidDirectionType … 用紙の向き(0:縦向き 1:横向き)
'*  更新履歴    : Rev 14.8.6 新規作成 by森川
'************************************************************************
	Dim xPdfFileName	'PDFファイル名
	Dim xTitleBrowser	'ブラウザタイトル
	Dim xDirectionType	'用紙の向き(0:縦向き 1:横向き)
	Dim xPdfSize		'PDFのサイズ。現在は"A4"、"A3"のみ対応。
	
	xTitleBrowser = "棚卸集計表"
	xPdfSize = "A4"
	
	xPdfFileName = Request("hidPdfFileName")
	If Request("hidPdfType") = "tgr240_2" Then
	    xDirectionType = 0
	Else
	    xDirectionType = 1
	End If
	
	Call csShowPdf(xPdfFileName, xTitleBrowser, xDirectionType, xPdfSize)
%>

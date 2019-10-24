<%@ Language=VBScript %>
<% Option Explicit %>
<!-- pop_pdf.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<%
'************************************************************************
'*  ファイル名  : pop_pdf.asp
'*  機能概要    : PDF画面を表示
'*  備考        : hidPdfFileName   … PDFファイル名
'*              : hidTitleBrowser  … ブラウザタイトル
'*              : hidDirectionType … 用紙の向き(0:縦向き 1:横向き)
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
	Dim xPdfFileName	'PDFファイル名
	Dim xTitleBrowser	'ブラウザタイトル
	Dim xDirectionType	'用紙の向き(0:縦向き 1:横向き)
	Dim xPdfSize		'PDFのサイズ。現在は"A4"、"A3"のみ対応。
	
	xPdfFileName = Request("hidPdfFileName")
	Select Case Request("hidPdfType")
	Case "tmf730_2"
		xTitleBrowser = "メーカー別受注条件一覧"
		xDirectionType = 0
		xPdfSize = "A4"
	Case "tjr080"
		xTitleBrowser = "納品明細書"
		xDirectionType = 1
		xPdfSize = "A4"
	End Select
	Call csShowPdf(xPdfFileName, xTitleBrowser, xDirectionType, xPdfSize)
%>

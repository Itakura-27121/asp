<%@ Language=VBScript %>
<% Option Explicit %>
<!-- pop_pdf.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../tgf480/const.asp"-->
<%
'************************************************************************
'*  ファイル名  : pop_pdf.asp
'*  機能概要    : PDF画面を表示
'*  備考        : hidPdfFileName   … PDFファイル名
'*              : hidTitleBrowser  … ブラウザタイトル
'*              : hidDirectionType … 用紙の向き(0:縦向き 1:横向き)
'*  更新履歴    : Rev 15.2.19 新規作成 by 安田
'************************************************************************
	Dim xPdfFileName	'PDFファイル名
	Dim xTitleBrowser	'ブラウザタイトル
	Dim xDirectionType	'用紙の向き(0:縦向き 1:横向き)
	Dim xPdfSize		'PDFのサイズ。現在は"A4"、"A3"のみ対応。
	
	xPdfFileName = Request("hidPdfFileName")
	Select Case Request("hidPdfType")
	Case P_CON_PDF_NYUSHUKKO_MEISAI
		xTitleBrowser = "入出庫明細"
		xDirectionType = 0
		xPdfSize = "A4"
	Case P_CON_PDF_LOSS_SHOKUZAI_1
	Case P_CON_PDF_LOSS_SHOKUZAI_2
	Case P_CON_PDF_LOSS_TENPOBUMON_2
	Case P_CON_PDF_LOSS_TENPOBUMON_1
		xTitleBrowser = "在庫照会（ロス率）"
		xDirectionType = 1
		xPdfSize = "A4"
	Case P_CON_PDF_NYUSHUKKO_SHOKUZAI_1
	Case P_CON_PDF_NYUSHUKKO_SHOKUZAI_2
	Case P_CON_PDF_NYUSHUKKO_TENPOBUMON_1
	Case P_CON_PDF_NYUSHUKKO_TENPOBUMON_2
		xTitleBrowser = "在庫照会（入出庫一覧）"
		xDirectionType = 1
		xPdfSize = "A4"
	End Select

	Call csShowPdf(xPdfFileName, xTitleBrowser, xDirectionType, xPdfSize)
%>

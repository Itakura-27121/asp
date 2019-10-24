<%@ Language=VBScript %>
<% Option Explicit %>
<!-- pop_pdf.asp -->
<%
'************************************************************************************
' INCLUDE (以下の２つでよい)
'************************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<%
'************************************************************************************
'*  ファイル名  : pop_pdf.asp
'*  機能概要    : PDF画面を表示
'*  備考        : hidPdfFileName   … PDFファイル名
'*              : hidTitleBrowser  … ブラウザタイトル
'*              : hidDirectionType … 用紙の向き(0:縦向き 1:横向き)
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xPdfFileName    'PDFファイル名
    Dim xTitleBrowser   'ブラウザタイトル
    Dim xDirectionType  '用紙の向き(0:縦向き 1:横向き)
    Dim xPdfSize        'PDFのサイズ。現在は"A4"、"A3"のみ対応。
    
    xPdfFileName = Request("hidPdfFileName")
    Select Case Request("hidPdfType")
    Case "tarc10_1"
        xTitleBrowser = Request("hidTitleBrowser")
        xDirectionType = 0
        xPdfSize = "A4"
    Case "tarc10_2"
        xTitleBrowser = Request("hidTitleBrowser")
        xDirectionType = 1
        xPdfSize = "A4"
    End Select
    Call csShowPdf(xPdfFileName, xTitleBrowser, xDirectionType, xPdfSize)
%>

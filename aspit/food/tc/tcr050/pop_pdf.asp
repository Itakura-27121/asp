<%@ Language=VBScript %>
<% Option Explicit %>
<!-- pop_pdf.asp -->
<%
'************************************************************************
' INCLUDE (以下の２つでよい)
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<%
'************************************************************************
'*  ファイル名  : pop_pdf.asp
'*  機能概要    : PDF画面を表示
'*  備考        : hidPdfFileName   … PDFファイル名
'*              : hidTitleBrowser  … ブラウザタイトル
'*              : hidDirectionType … 用紙の向き(0:縦向き 1:横向き)
'*  更新履歴    : Rev 16.1.27  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Dim xPdfFileName    'PDFファイル名
    Dim xTitleBrowser   'ブラウザタイトル
    Dim xDirectionType  '用紙の向き(0:縦向き 1:横向き)
    Dim xPdfSize        'PDFのサイズ。現在は"A4"、"A3"のみ対応。
    
    xPdfFileName = Request("hidPdfFileName")
    Select Case Request("hidPdfType")
    Case "tcr050_1"
        xTitleBrowser = "生地発注リスト"
    Case "tcr050_2"
        xTitleBrowser = "焼成パン持込みリスト"
    End Select
    xDirectionType = 0
    xPdfSize = "A4"
    Call csShowPdf(xPdfFileName, xTitleBrowser, xDirectionType, xPdfSize)
%>

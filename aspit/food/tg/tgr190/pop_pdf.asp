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
'*  更新履歴    : Rev 15.2.27 新規作成 by 田中
'*              : Rev 16.6.7  No.16_007 ホンダ開発 By 力久
'************************************************************************
    Dim xPdfFileName    'PDFファイル名
    Dim xTitleBrowser   'ブラウザタイトル
    Dim xDirectionType  '用紙の向き(0:縦向き 1:横向き)
    Dim xPdfSize        'PDFのサイズ。現在は"A4"、"A3"のみ対応。
    
    xPdfFileName = Request("hidPdfFileName")
    
    'TODO 帳票名 要確認
    xDirectionType = 0
    xPdfSize = "A4"
    Select Case Request("hidPdfType")
    Case "tgr190_1"
        xTitleBrowser = "棚卸記入表（分類別）"
    Case "tgr190_2"
        xTitleBrowser = "棚卸記入表（分類別）"
    Case "tgr190_3"
        xTitleBrowser = "棚卸記入表"
    Case "tgr190_4"
        xTitleBrowser = "棚卸記入表"
    Case "tgr190_5"
        xTitleBrowser = "棚卸記入表（分類別）"
    Case "tgr190_6"
        xTitleBrowser = "棚卸記入表（分類別）"
    Case "tgr190_7"
        xTitleBrowser = "棚卸記入表"
    Case "tgr190_8"
        xTitleBrowser = "棚卸記入表"
    Case "tgr190_9"
        xTitleBrowser = "棚卸記入表（分類別）"
    Case "tgr190_10"
        xTitleBrowser = "棚卸記入表"
    Case "tgr190_11"
        xTitleBrowser = "棚卸記入表（分類別）"
    Case "tgr190_12"
        xTitleBrowser = "棚卸記入表（分類別）"
    Case "tgr190_13"
        xTitleBrowser = "棚卸記入表"
    Case "tgr190_14"
        xTitleBrowser = "棚卸記入表"
    End Select
    Call csShowPdf(xPdfFileName, xTitleBrowser, xDirectionType, xPdfSize)
%>

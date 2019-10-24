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
'*  備考        : csShowPdfについて
'*              : 第１引数：hidPdfFileName   … PDFファイル名
'*              : 第２引数：hidTitleBrowser  … ブラウザタイトル
'*              : 第３引数：hidDirectionType … 用紙の向き(0:縦向き 1:横向き)
'*  更新履歴    : Rev 12.8.17  新規作成 by 神田
'*              : Rev 15.10.5  №15_035 店舗ごとに部署作成・時間表記対応 INCLUDE修正 by 藤本
'*              : Rev 15.10.5  INCLUDE修正 by 吉村
'*              : Rev 15.11.20 タイトルをベタ書きに修正(const値廃止) by 土井
'************************************************************************

	Call csShowPdf(Request("hidPdfName"), "シフト変更申請入力", Request("hidType"), "A4")
%>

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
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
    Dim xPdfFileName    'PDFファイル名
    Dim xTitleBrowser   'ブラウザタイトル
    Dim xDirectionType  '用紙の向き(0:縦向き 1:横向き)
    Dim xPdfSize        'PDFのサイズ。現在は"A4"、"A3"のみ対応。
    
    xPdfFileName = Request("hidPdfFileName")
    xTitleBrowser = "受注予定確認履歴"
    xDirectionType = 0
    xPdfSize = "A4"
    Call asShowPdf_AspFileBackUp(xPdfFileName, xTitleBrowser, xDirectionType, xPdfSize)


Sub asShowPdf_AspFileBackUp(ByVal vFileName, ByVal vTitle, ByVal vType, ByVal vSize)
'************************************************************************
'*	関数名			: Sub asShowPdf_AspFileBackUp
'*	機能概要		: PDFファイル表示用共通関数
'*	引数			: vFileName：PDFファイル名
'*					: vTitle：タイトル名
'*					: vType：0:縦向き  1:横向き
'*					: vSize：PDFのサイズ。現在は"A4"、"A3"のみ対応。
'*	備考			: G_CON_ALIAS_FILE_BACKUPからデータをひっぱってくるため、共通からコピーしその部分だけ修正
'*  更新履歴        : Rev 16.6.9 新規作成 by 藤本
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title><% = vTitle %></title>
<script language="JavaScript">
<!--
    //ブラウザの戻るボタンを無効化
    history.forward();
    //-->
</script>
</head>
<frameset rows="*" cols="*">
	<frame name="fraKensaku" scrolling="no" src="<% = G_CON_ALIAS_FILE_BACKUP %>/temprdf/<% = vFileName %>">
</frameset>
</html>
<%
End Sub
%>

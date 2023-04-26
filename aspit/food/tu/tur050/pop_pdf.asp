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
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'************************************************************************
    Dim xPdfFileName    'PDFファイル名
    Dim xTitleBrowser   'ブラウザタイトル
    Dim xDirectionType  '用紙の向き(0:縦向き 1:横向き)
    Dim xPdfSize        'PDFのサイズ。現在は"A4"、"A3"のみ対応。


    xPdfFileName = Request("hidPdfFileName")

    If (Request("hidMenuPhase") = 1) Then
        xTitleBrowser = "売掛元帳"
    Else
        xTitleBrowser = "請求書"
    End If

    xDirectionType = 0
    xPdfSize = "A4"

    Call asShowPdf_AspFileBackUp(xPdfFileName, xTitleBrowser, xDirectionType, xPdfSize)

%>

<%
 Sub asShowPdf_AspFileBackUp(ByVal vFileName, ByVal vTitle, ByVal vType, ByVal vSize)
'************************************************************************
'*	関数名			: Sub asShowPdf_AspFileBackUp
'*	機能概要		: PDFファイル表示用共通関数
'*	引数			: vFileName：PDFファイル名
'*					: vTitle：タイトル名
'*					: vType：0:縦向き  1:横向き
'*					: vSize：PDFのサイズ。現在は"A4"、"A3"のみ対応。
'*	備考			: 
'*  更新履歴        : Rev 16.8.31 新規作成 by 佐藤
'************************************************************************
Dim xHeaderPath
Dim xHeaderHeight
Dim xUrl
	xHeaderPath = "../../../food/common_t/vbs_pdf_close.asp"
	xHeaderHeight = 80
	xUrl = G_CON_ALIAS_FILE_BACKUP & "/temprdf/" & vFileName

	If cfEqDeviceType(G_CON_DEVICE_IOS) Then
		'iPad/iPhone
        Response.Redirect xUrl
		'2ページ目が欠落するため廃止・Call csMakePdf_iPad(xHeaderPath, xHeaderHeight, vFileName, vType, vSize, vTitle)
	ElseIf cfEqDeviceType(G_CON_DEVICE_ANDROID) Then
		'Android
		''Response.Redirect xUrl
		'→docs.google.comを利用するページへ移動
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title><% Response.Write vTitle %></title>
<script language="JavaScript">
<!--
    function initLogic() {
        var a = document.getElementById("pdf");
        var g = 'http://docs.google.com/';
        var r = new RegExp('^' + g);
        var h = a.href;
        if (h.match(/.*(pdf|ppt)$/) && h.match(r) == null) {
            frmPdf.hidUrl.value = g + "gview?url=" + h;
            frmPdf.submit();
        }
    }
</script>
</head>
<body onload="initLogic()">
<div style="display:none"><a id="pdf" href="<% Response.Write xUrl %>"><% Response.Write xUrl %></a></div>
<form name="frmPdf" action="../../../food/common_t/vbs_pdfForAndroid.asp">
	<input type="hidden" name="hidUrl" />
</form>
</body>
</html>
<%

	Else
		'PC
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title><% Response.Write vTitle %></title>
<script language="JavaScript">
<!--
    //ブラウザの戻るボタンを無効化
    history.forward();
    //-->
</script>
</head>
<frameset rows="*" cols="*">
   <frame name="fraKensaku" scrolling="no" src="<% Response.Write G_CON_ALIAS_FILE_BACKUP %>/temprdf/<% Response.Write vFileName %>">
</frameset>
</html>
<%
	End If
End Sub 
%>


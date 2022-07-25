<!-- common.asp Rev 22.7.7 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="js_common.asp"-->
<!--#INCLUDE FILE="kensaku.asp"-->
<!--#INCLUDE FILE="error.asp"-->
<!--#INCLUDE FILE="meisai_js.asp"-->

<%
'************************************************************************
'*  ファイル名　  : common.asp
'*  版数　　　　　: 11.6.16
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　	  : Rev 11.6.16 新規作成 by T.Yamamura
'*                : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*                : Rev 22.7.7  V2A9-301 iOS15・iPadOS15対応(s-1139) by中間
'************************************************************************
Dim xTitleStyle
Dim xKensakuStyle
Dim xMeisaiStyle
Dim xTenpKensaku

  'メイン処理呼び出し
 Response.ContentType = "text/html"
 Response.Charset = "Shift_JIS"
 
	Call asMain %>	
<%
Sub asMain()
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		'SmartPhone
		xTitleStyle   = ""
		xKensakuStyle = ""
		xMeisaiStyle  = "width:96%;padding-top:5px;padding-left:2%"
		xTenpKensaku = ""
	Else
		'PC・ﾀﾌﾞﾚｯﾄ
		xTitleStyle   = "width:810px;"
		xKensakuStyle = "width:810px;"
		xMeisaiStyle  = "width:810px;"
		xTenpKensaku  = "50"
	End If
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<%If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then%>
<!-- SmartPhone -->
<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no">
<%End If%>
<link rel="StyleSheet" type="text/css" href="<% = TA_CSS %>">
<link rel="StyleSheet" type="text/css" href="../tar010/tar010.css?Rev=20.1.20">
<%
'*** 共通JavaScript/CSS の読込 ***
Call csIncludeCommonCssHtmlHeader()
Call csIncludeCommonJavascriptHtmlHeader_FixKeyCookie()
Call csFixKeyCookie
Call csSetFixKeyCookieDdown
Call csIncludeCommonJavascript_Ta

'*** 個別JavaScript の読込 ***
Call asCreateJavascript()
Call asCreateJavascriptMeisai()

'*** セレクトボックス関数 の読込 ***
Call csIncludeTenpoSelectHeader()
Call csIncludeTenpoSearchHeader()
Call csIncludeKigyoSelectHeader()

'*** 詳細分析レイヤ表示用ﾌﾟﾛｼｰｼﾞｬ ***
Call csIncludeDetailAnalyzeJavascriptHtmlHeader()
%>
<title>売上日報</title>
</head>
<body style="margin:0px; padding:0px;" onload="asjOnLoad();">
<div id="idDivMain"> 
<div class="divHeader">
	<div class="divCommand">
		<%'コマンド用のASPファイルをインクルード%>
		<!--#INCLUDE FILE="command.asp"-->
	</div>
	<div class="divTitle" style="<%=xTitleStyle%>">
		<%'タイトル用のASPファイルをインクルード%>
		<!--#INCLUDE FILE="title.asp"-->
	</div>
</div>
<%If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then%>
<br>
<%End If%>

<div class="divMain">
	<%'検索部%>
	<div style="<%=xKensakuStyle%>height:auto;">
	<div id="divKensaku" class="divKensakuFrame" style="height:auto;">
	<%Call asMain_Kensaku()%>
	</div>
	</div>
	<%'明細部%>
	<div id="divMeisai" style="<%=xMeisaiStyle%>">
	</div>
	<%'PDF出力用%>
	<div id="divMeisai_PDF" style="width:100%;">
	</div>
	<%'検索待機中画像
	Call csCommonAjaxWaitHtml()%>
</div>

<%'ポップアップ時背景 & カレンダー%>
<%'【POPUP】店舗検索画面%>
<% If Session("LogonDevice") = G_CON_IPHONE Or Session("LogonDevice") =G_CON_ANDROID_PHONE Then %>
<%Call csCommonDivHtml_NoFrame()%>
<%Call csCreateTenpoSearchHtml_NoFrame()%>
<% Else %>
<%Call csCommonDivHtml()%>
<%Call csCreateTenpoSearchHtml()%>
<% End If %>

<%'詳細分析レイヤー%>
<%Call csDetailAnalyzeDivHtml()%>


<%'【POPUP】店舗検索画面%>
    <input type="hidden" id="idSearch_Tenpo_LayerTop"  name="Search_Tenpo_LayerTop"  value="<%=xTenpKensaku%>">
	<input type="hidden" id="idSearch_Tenpo_LayerLeft" name="Search_Tenpo_LayerLeft" value="<%=xTenpKensaku%>">
    <!--<%Call csCreateTenpoSearchHtml()%>-->
</div>
</body>
<script Language="JavaScript">
<!--
    function asjOnLoad() {
	    var dispCnt;
	    if (document.frmKensaku.nextSearchExecuteFlg.value == "1") {
			DelayExecute("afPreview('7')");
		}
	}
-->
</script>

</html>
<%
End Sub
%>
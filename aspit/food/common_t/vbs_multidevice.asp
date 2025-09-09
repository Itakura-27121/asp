<!-- Rev 25.9.8 vbs_multidevice -->
<%
'************************************************************************
'*	モジュール名	: マルチデバイス対応用モジュール
'*	ファイル名		: vbs_multidevice.asp
'*	機能概要		: スマートフォン、タブレットPC等のデバイスへの対応機能
'*	備考			: 
'*	更新履歴		: Rev 11.6.30 "multidevice.asp"のRev 11.2.3を複写し新規作成
'*  				:             csShowPdf()追加 by 吉村
'*  				: Rev 12.7.31 cfGetPdfPage()を修正 by 神田
'*  				: Rev 12.8.21 cfGetPdfPage()を修正 by 神田
'*  				: Rev 12.10.19 iOS6対応 by 田坂
'*  				: Rev 13.1.24  No.12_043 虎コーポレーション "A3"に対応 by 吉村
'*  				: Rev 15.10.8  No.15_058 iOS9対応 2ページ目が欠落するため閉じるボタン廃止 by 吉村
'************************************************************************
	'const.aspのマルチデバイス対応フラグを立てる
	agstrMultiDeviceFlag = "1"
	
	'iOSの場合、Ajaxのhttpレスポンスにno-cacheが指定されていないと正しいデータを取得できない
	'　※IE8以前の場合にhttps環境かつno-cacheが指定されているとファイルダウンロードが正常に行えない
	'　　という問題が存在するため、iOSの場合しかno-cacheを行わないようにする
	'　※実際はjQuery自体を改造することでAjaxレスポンスの問題には対応済みだが
	'　　コードが残ったままリリースされ、除去した場合の影響が不明なため下記コードは残されている
	'　　2012/12/03 鈴木
	If InStr(1, Request.ServerVariables("HTTP_USER_AGENT"), "iPhone") Or InStr(1, Request.ServerVariables("HTTP_USER_AGENT"), "iPad") Then
		Response.AddHeader "Pragma", "no-cache"
		Response.AddHeader "cache-control", "no-cache"
	End If

Sub csShowPdf(ByVal vFileName, ByVal vTitle, ByVal vType, ByVal vSize)
'************************************************************************
'*	関数名			: Sub csShowPdf
'*	機能概要		: PDFファイル表示用共通関数
'*	引数			: vFileName：PDFファイル名
'*					: vTitle：タイトル名
'*					: vType：0:縦向き  1:横向き
'*					: vSize：PDFのサイズ。現在は"A4"、"A3"のみ対応。
'*	備考			: 
'*	更新履歴		: Rev 11.6.27  新規作成 by 吉村
'*  				: Rev 13.1.24  No.12_043 虎コーポレーション "A3"に対応 by 吉村
'*  				: Rev 15.10.8  No.15_058 iOS9対応 2ページ目が欠落するため閉じるボタン廃止 by 吉村
'*                  : Rev 25.9.8  V2A9-1105 スマートフォン・タブレット端末のAndroid14対応（s-1366） by川﨑
'************************************************************************
Dim xHeaderPath
Dim xHeaderHeight
Dim xUrl
	xHeaderPath = "../../../food/common_t/vbs_pdf_close.asp"
	xHeaderHeight = 80
	xUrl = "/temprdf/" & vFileName
	
	If cfEqDeviceType(G_CON_DEVICE_IOS) Then
		'iPad/iPhone
        Response.Redirect xUrl
		'2ページ目が欠落するため廃止・Call csMakePdf_iPad(xHeaderPath, xHeaderHeight, vFileName, vType, vSize, vTitle)
	ElseIf cfEqDeviceType(G_CON_DEVICE_ANDROID) Then
		'Android
		Response.Redirect xUrl
		'→docs.google.comを利用するページへ移動
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title><% = vTitle %></title>
<script language="JavaScript">
<!--
function initLogic() {
    var a=document.getElementById("pdf");
    var g='http://docs.google.com/';
    var r=new RegExp('^'+g);
    var h=a.href;
    if(h.match(/.*(pdf|ppt)$/)&&h.match(r)==null){
        frmPdf.hidUrl.value=g+"gview?url="+h;
        frmPdf.submit();
    }
}
</script>
</head>
<body onload="initLogic()">
<div style="display:none"><a id="pdf" href="<% = xUrl %>"><% = xUrl %></a></div>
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
<title><% = vTitle %></title>
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</script>
</head>
<frameset rows="*" cols="*">
	<frame name="fraKensaku" scrolling="no" src="/temprdf/<% = vFileName %>">
</frameset>
</html>
<%
	End If
End Sub

Sub csDefaultHtmlHeader(xTitle)
'************************************************************************
'*  関数名　　: Sub csDefaultHtmlHeader()
'*  版数　　　: 001
'*  機能概要　: default.aspのヘッダHTMLを出力
'*  引数　　　: xTitle：タイトル文字列
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/02/03 Ver 001 新規作成 by 鈴木
'************************************************************************
%>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<%Select Case Session("LogonDevice")%>
<%Case G_CON_IPAD, G_CON_IPHONE%>
<meta name="viewport" content="width=device-width, maximum-scale=1">
<!--
<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no">
-->
<%End Select%>
<title><%= xTitle%></title>
<script Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
//-->
</script>
</head>
<%
End Sub

Sub csHTMLiScrollScript(xHeaderHeight, xFooterHeight)
'************************************************************************
'*  関数名		: Sub csHTMLiScrollScript()
'*  版数		: 001
'*  機能概要	: iScroll利用画面用のスクリプトを作成
'*  引数		: xHeaderHeight : ヘッダの高さ(px)
'*				: xFooterHeight : フッタの高さ(px)
'*  備考		:
'*  更新履歴	: 2011/02/03 Ver 001 新規作成 by 鈴木
'*  更新履歴	: Rev 11.12.5 iScroll使用可否ﾁｪｯｸを追加 by 神田
'************************************************************************

If cfEnable_iScroll() = True Then
'▼▼▼iScroll使用可 の場合▼▼▼
%>
<script src="../../common/javascript/iscrollv4.js?v4"></script>
<script Language="JavaScript">
<!--
var myScroll;
function loaded() {
    myScroll = new iScroll('wrapper', {hScroll:false, hScrollbar:false});
}
document.addEventListener('touchmove', function (e) { e.preventDefault(); }, false);
document.addEventListener('DOMContentLoaded', loaded, false);

$(function(){
	//iscroll時textboxｶｰｿﾙの挙動がおかしいため、textbox以外touch時にﾌｫｰｶｽ外す処理を追加
	$('#wrapper').bind('touchstart', function(e) {
		$('#wrapper').find('input[type="number"],input[type="text"]').each(function(i) {
			this.blur();
		});
	});

	//selectbox,checkboxの正常動作処理
	$('#wrapper').find('select, input:checkbox').each(function(i) {
		$(this).bind('touchstart', function(e) {
			e.stopPropagation();
		});
	});
})

//-->
</script>
<style type="text/css" media="all">
#header {
	position:absolute; z-index:2;
	top:0; left:0;
    width: 100%;
    height: <%= xHeaderHeight%>px;
    padding:0;
    vertical-align:middle;
    background: -webkit-gradient(linear, center top, center bottom, from(#666666), to(#000000));
}
#wrapper {
	position:absolute; z-index:1;
	top:<%= xHeaderHeight%>px; bottom:<%= xFooterHeight%>px; left:0;
    //position:relative;  /* On older OS versions "position" and "z-index" must be defined (absolute | relative), */
    z-index:1;          /* it seems that recent webkit is less picky and works anyway. */
    width:100%;
    overflow:auto;
    //overflow:hidden;
}
#scroller {
	position:absolute; z-index:1;
    width:100%;
    -webkit-tap-highlight-color:rgba(0,0,0,0);
    //float:left;
    padding:0;
}
#footer {
	position:absolute; z-index:2;
	bottom:0; left:0;
    width: 100%;
    height: <%= xFooterHeight%>px;
    padding: 0;
    background: -webkit-gradient(linear, center top, center bottom, from(#666666), to(#000000));
}
</style>
<%
'▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲

Else
'▼▼▼iScroll使用不可 の場合▼▼▼%>
<style type="text/css" media="all">
#header {
//	position:absolute; z-index:2;
	position:fixed; z-index:3;
	
	top:0; left:0;
    width: 100%;
    height: <%= xHeaderHeight%>px;
    padding:0;
    vertical-align:middle;
    background: -webkit-gradient(linear, center top, center bottom, from(#666666), to(#000000));
}
#wrapper {
//	position:absolute; z-index:1;
	padding-top:<%= xHeaderHeight%>px; padding-bottom:<%= xFooterHeight%>px; left:0;
    //position:relative;  /* On older OS versions "position" and "z-index" must be defined (absolute | relative), */
    z-index:1;          /* it seems that recent webkit is less picky and works anyway. */
    width:100%;
    overflow:auto;
    //overflow:hidden;
}
#scroller {
//	position:absolute; z-index:1;
	z-index:2;

    width:100%;
    -webkit-tap-highlight-color:rgba(0,0,0,0);
    //float:left;
    padding:0;
}
#footer {
//	position:absolute; z-index:2;
	position:fixed; z-index:3;

	bottom:0; left:0;
    width: 100%;
    height: <%= xFooterHeight%>px;
    padding: 0;
    background: -webkit-gradient(linear, center top, center bottom, from(#666666), to(#000000));
}
</style>
<%
'▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲
End If

End Sub
%>

<%
Function cfEnable_iScroll()
'************************************************************************
'*  関数名　　: Function cfEnable_iScroll()
'*  機能概要　: iScrollを使用出来るか判断する関数
'*  引数　　　: 無し
'*  戻り値　　: True:使用する / False:使用しない
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.5 新規作成 by 神田
'*  更新履歴  : Rev 12.10.19 iOS6対応 by 田坂
'************************************************************************

	cfEnable_iScroll = False

	If (InStr(1, Request.ServerVariables("HTTP_USER_AGENT"), "iPhone") OR InStr(1, Request.ServerVariables("HTTP_USER_AGENT"), "iPad")) Then
	'iOSの場合
		If InStr(1, Request.ServerVariables("HTTP_USER_AGENT"), "OS 3") Or InStr(1, Request.ServerVariables("HTTP_USER_AGENT"), "OS 4") Then
			'iPhone or iPadで、iOS3又はiOS4ならばiScroll使用可
			cfEnable_iScroll = True
		Else
			'iPhone or iPadで、iOS3又はiOS4以外ならばiScroll使用不可
			
		End If
	End If

End Function
%>

<%
Sub csMakePdf_iPad(vHeaderAspFile , vHeaderDispRow , vPdfFile , vFileType , vFileSize , vTitle)
'************************************************************************
'*	関数名			: Sub csMakePdf_iPad
'*	機能概要		: iPad用PDFのページを作成
'*	引数			: vHeaderAspFile : ﾍｯﾀﾞｰ部のﾌｧｲﾙ名(各ﾌﾟﾛｸﾞﾗﾑ下に配置)
'*					: vHeaderDispRow : ﾍｯﾀﾞｰ部の高さ
'*					: vPdfFile       : PDFﾌｧｲﾙ名
'*					: vFileType      : 0:縦向き  1:横向き
'*					: vFileSize      : ﾌｧｲﾙｻｲｽﾞ（"A4" or "A3"）
'*					: vTitle         : ﾌﾟﾛｸﾞﾗﾑﾀｲﾄﾙ名
'*	備考			: 2ページ目が欠落するため閉じるボタン廃止
'*	更新履歴		: 2011/03/31 Ver 001  新規作成 by 神田
'*  				: Rev 13.1.24  No.12_043 虎コーポレーション "A3"に対応 by 吉村
'*  				: Rev 15.10.8  No.15_058 iOS9対応 2ページ目が欠落するため閉じるボタン廃止 by 吉村
'************************************************************************
    Response.Redirect "/temprdf/" & vPdfFile
End Sub

Function cfGetPdfPage(vFileName)
'************************************************************************
'*  関数名　　: Function cfGetPdfPage() 
'*  版数　　　: 001
'*  機能概要　: PDFのページ数を取得
'*  引数　　　: vFileName  : 取得するPDFﾌｧｲﾙ名
'*  戻り値　　: ページ数
'*  備考　　　: 取得できない場合は、0を返す
'*  更新履歴　: 2011/03/31 Ver 001 版数を001とする  by 神田
'*  　　　　　: Rev 12.7.31 ページ数が正しく取得できないバグを修正(ReadLineおよびReadAllで取得) by 神田
'*  　　　　　: Rev 12.8.21 Rev 12.7.31 の修正におけるバグ修正 by 神田
'************************************************************************
'定数の宣言
Const ForReading	= 1 '読み込み
Const ForWriting	= 2 '書きこみ（上書きモード）
Const ForAppending	= 8 '書きこみ（追記モード）
Dim objFileSys
Dim objInFile
Dim strFilePath
Dim xArray
Dim xArray2
Dim xArray3
Dim xIdx
Dim xIdx2
Dim xIdx3
Dim xPageNum
Dim xReadTxt

	'初期値
	xPageNum = 0

	On Error Resume Next

	Set objFileSys = CreateObject("Scripting.FileSystemObject")

    ' ファイルのフルパス名を生成
    strFilePath = Server.MapPath("/temprdf/")
    If Right(strFilePath, 1) = "\" Then
        strFilePath = strFilePath & vFileName
    Else
        strFilePath = strFilePath & "\" & vFileName
    End If

	'①ファイルの読込(ReadLineで読込)
	Set objInFile = objFileSys.OpenTextFile(strFilePath,ForReading)

	If Err.Number=0 Then

		Do Until objInFile.AtEndOfStream = true

			xReadTxt = objInFile.ReadLine
			If InStr(xReadTxt,"/Count") > 0 Then
				'"Count"が読込されている
				xArray = Split(xReadTxt, vbCrLf)
				For xIdx = 0 To Ubound(xArray)
					xArray2 = Split(xArray(xIdx),vbLf)
					For xIdx2 = 0 To Ubound(xArray2)
						xArray3 = Split(xArray2(xIdx2),vbCr)
						For xIdx3 = 0 To Ubound(xArray3)

							If InStr(xArray3(xIdx3),"/Count") > 0 Then
								xPageNum = Replace(xArray3(xIdx3),"/Count","")
								xPageNum = Cint(Trim(xPageNum))
								Exit Do
							End If
							
						Next
					Next
				Next
			End If
		Loop
		objInFile.Close

	End If

	Set objFileSys = Nothing
	Set objInFile = Nothing


	If xPageNum = 0 Then

		'②ファイルの読込(ReadAllで読込)
		Set objFileSys = CreateObject("Scripting.FileSystemObject")
		Set objInFile = objFileSys.OpenTextFile(strFilePath,ForReading)

		If Err.Number=0 Then

			xReadTxt = objInFile.ReadAll
			If InStr(xReadTxt,"/Count") > 0 Then
				'"Count"が読込されている
				xArray = Split(xReadTxt, vbCrLf)
				For xIdx = 0 To Ubound(xArray)
					xArray2 = Split(xArray(xIdx),vbLf)
					For xIdx2 = 0 To Ubound(xArray2)
						xArray3 = Split(xArray2(xIdx2),vbCr)
						For xIdx3 = 0 To Ubound(xArray3)

							If InStr(xArray3(xIdx3),"/Count") > 0 Then
								xPageNum = Replace(xArray3(xIdx3),"/Count","")
								xPageNum = Cint(Trim(xPageNum))
							End If

						Next
					Next
				Next
			End If
			objInFile.Close

		End If

		Set objFileSys = Nothing
		Set objInFile = Nothing
	End If
	

	cfGetPdfPage = xPageNum

End Function
%>
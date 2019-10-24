<!-- Rev 15.10.8 multidevice -->
<%
'************************************************************************
'*  モジュール名　: マルチデバイス対応用モジュール
'*  機能概要　　　: スマートフォン、タブレットPC等のデバイスへの対応機能
'*  備考　　　　　:
'*  更新履歴　　　: Revision 11.2.3 2011/02/03 初版登録 by 鈴木
'*  更新履歴      : Rev 12.10.19 iOS6対応 by 田坂
'*                : Rev 15.10.8  No.15_058 iOS9対応 2ページ目が欠落するため閉じるボタン廃止 by 吉村
'************************************************************************
	'const.aspのマルチデバイス対応フラグを立てる
	agstrMultiDeviceFlag = "1"
%>
	
<%	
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
%>
	
<%	
Sub csHTMLiScrollScript(xHeaderHeight, xFooterHeight)
'************************************************************************
'*  関数名		: Sub csHTMLiScrollScript()
'*  版数		: 001
'*  機能概要	: iScroll利用画面用のスクリプトを作成
'*  引数		: xHeaderHeight : ヘッダの高さ(px)
'*				: xFooterHeight : フッタの高さ(px)
'*  備考		:
'*  更新履歴	: 2011/02/03 Ver 001 新規作成 by 鈴木
'*  更新履歴	: Rev 11.11.24 iScroll使用可否ﾁｪｯｸを追加 by 神田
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
%>

<%
End Sub
%>

<%
Sub csMakePdf_iPad(vHeaderAspFile , vHeaderDispRow , vPdfFile , vFileType , vFileSize , vTitle)
'************************************************************************
'*  関数名　　: Sub csMakePdf_iPad() 
'*  版数　　　: 001
'*  機能概要　: iPad用PDFのページを作成
'*  引数　　　: vHeaderAspFile : ﾍｯﾀﾞｰ部のﾌｧｲﾙ名(各ﾌﾟﾛｸﾞﾗﾑ下に配置)
'*            : vHeaderDispRow : ﾍｯﾀﾞｰ部の高さ
'*            : vPdfFile       : PDFﾌｧｲﾙ名
'*            : vFileType      : 0:縦向き  1:横向き
'*            : vFileSize      : ﾌｧｲﾙｻｲｽﾞ
'*            : vTitle         : ﾌﾟﾛｸﾞﾗﾑﾀｲﾄﾙ名
'*  戻り値　　: 無し
'*  備考　　　: 2ページ目が欠落するため閉じるボタン廃止・実際には使用されていない模様
'*  更新履歴　: 2011/03/31 Ver 001 版数を001とする  by 神田
'*            : Rev 15.10.8  No.15_058 iOS9対応 2ページ目が欠落するため閉じるボタン廃止 by 吉村
'************************************************************************
    Response.Redirect "/temprdf/" & vPdfFile
End Sub
%>

<%
Function cfGetPdfPage(vFileName)
'************************************************************************
'*  関数名　　: Function cfGetPdfPage() 
'*  版数　　　: 001
'*  機能概要　: PDFのページ数を取得
'*  引数　　　: vFileName  : 取得するPDFﾌｧｲﾙ名
'*  戻り値　　: ページ数
'*  備考　　　: 取得できない場合は、0を返す
'*  更新履歴　: 2011/03/31 Ver 001 版数を001とする  by 神田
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

	Set objInFile = objFileSys.OpenTextFile(strFilePath,ForReading)

	If Err.Number=0 Then
	
		xArray = Split(objInFile.ReadAll, vbCrLf)
	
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

		objInFile.Close
		
	End If

	Set objFileSys = Nothing
	Set objInFile = Nothing

	cfGetPdfPage = xPageNum

End Function
%>

<%
Function cfEnable_iScroll()
'************************************************************************
'*  関数名    : Function cfEnable_iScroll()
'*  機能概要  : iScrollを使用出来るか判断する関数
'*  引数      : 無し
'*  戻り値    : True:使用する / False:使用しない
'*  備考      : 
'*  更新履歴  : Rev 11.11.24 新規作成 by 神田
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
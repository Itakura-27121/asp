<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Buffer = True
Response.Expires = 0
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE virtual="/urlcheck/urlcheck.asp"-->
<!--#INCLUDE FILE="../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../portal/common/include.asp"-->
<!--#INCLUDE FILE="../portal/common/moveInfo.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期画面を表示
'*  備考        : ログオン画面、ポータルトップ画面
'*  更新履歴    : Rev 18.10.1 ポータルURL無効、簡単ログオンブックマークは変更案内表示
'*              :              (PGはコメント化せず、全置換)  by ISP河野
'************************************************************************
%>
<%
	'メイン処理
	Call asMain
%>
<%
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : Rev 18.10.1 ポータルURL無効、簡単ログオンブックマークは変更案内表示
'*            :              (PGはコメント化せず、全置換)  by ISP河野
'************************************************************************

    '簡単ログオン用ブックマークからの遷移時：変更案内表示
    If Trim(CStr(Request("ku"))) <> "" Then
        Call asSimpleLogonHTML()

    '上記以外：無効URLエラー扱いとする
    Else
        '無効画面にリダイレクト
         Response.Redirect "notfound" '存在しないURL
    End If
End Sub
%>
<%
Sub asSimpleLogonHTML()
'************************************************************************
'*  関数名      : asSimpleLogonHTML()
'*  版数        : 001
'*  機能概要    : 簡単ログオン用ブックマーク変更案内表示
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : Rev 18.10.1 ポータルURL無効、簡単ログオンブックマークは変更案内表示
'*              :              (PGはコメント化せず、全置換)  by ISP河野
'************************************************************************
    Dim xJumpUrl
    Dim xJumpUrl_Disp

    '遷移先URL
    xJumpUrl = LOAD_MAPPATH_2 & "/portal/top/index" '新ポータルトップ
    
    '表示用URL
    '--- Request.ServerVariables("HTTPS")がHTTPSでもoffのため、これは使用せず、環境別にConst定義
    'If Request.ServerVariables("HTTPS")="on" Then
    '    xJumpUrl_Disp = "https://"
    'ElseIf Request.ServerVariables("HTTPS")="off" Then
    '    xJumpUrl_Disp = "http://"
    'End If
    xJumpUrl_Disp = Config_HTTP
    xJumpUrl_Disp = xJumpUrl_Disp & Request.ServerVariables("HTTP_HOST") & xJumpUrl
    If Trim(CStr(Request("ku"))) <> "" Then
        xJumpUrl_Disp = xJumpUrl_Disp & "?ku=" & Trim(CStr(Request("ku")))
    End If

%>
<!DOCTYPE HTML PUBLIC "-//W3C//DTD HTML 3.2//EN">
<html>
<meta http-equiv="X-UA-Compatible" content="IE=edge">
<meta name="viewport" content="width=device-width,initial-scale=1">
<meta http-equiv="Content-Type" content="text/html; charset=shift_jis">
<head>
<title>ASPITポータル - ショートカット</title>
<link rel="apple-touch-icon" href="img/apple-touch-icon.png" type="image/png" />
<link rel="shortcut icon"    href="img/Aspit.ico" type="image/vnd.microsoft.icon" />
<link rel="icon"             href="img/Aspit.ico" type="image/x-icon"  />
<link rel="StyleSheet" type="text/css" href="<%=filedate("../portal/common/moveInfo.css")%>">
<script language="JavaScript">
<!--
//遷移処理
function jumpPage() {
  document.frmRedirect.submit();
}

//ブラウザの戻るボタンを無効化
history.forward();

//自動遷移
var TimeOutSec = 7; //待機秒数
setTimeout("jumpPage()", TimeOutSec * 1000)
//-->
</script>
</head>
<body>
	<div class="main">
		<p class="title1">自動的にページが切り替わります。</p>
		<div class="title1_underline"></div>
		<p class="message1_1">自動的に切り替わらない場合はこちら</p>
		<p class="message1_2">
			<a href="#" onclick="jumpPage();"><%= xJumpUrl_Disp%></a>
		</p>
		<div class="box1">
			<p class="title2">当ページは旧バージョンの「簡単ログオン画面」のブックマークです。</p>
			<p class="message2_1">当ページは <span class="Day">2018年12月10日</span> をもってご利用が不可能となりますので</p>
			<p class="message2_2">恐れ入りますが、再度「簡単ログオン画面」よりブックマークを登録ください。</p>
		</div>
		<div class="box2">
			<img src="img/透過ASPITロゴ.gif" class="Logo">
		</div>
	</div>
	<form name="frmRedirect" action="<% cwStr(xJumpUrl) %>" method="GET" target="_self" onsubmit="return false">
		<input type="hidden" name="ku" value="<% cwStr(Trim(CStr(Request("ku")))) %>">
	</form>
</body>
</html>
<%
End Sub
%>




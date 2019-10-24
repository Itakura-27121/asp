<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 18.1.5 default.asp -->
<%
Response.Buffer = True
Response.Expires = 0
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../food/common/config.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : FDB専用ログイン画面
'*  備考        : 
'*  更新履歴    : Rev 8.10.30  新規作成  by 土井
'*              : Rev 17.11.27 No.17_034 PHPログオン対応 ログオン画面部分をPHP化 by 吉村
'************************************************************************
    'メイン
    call asMain
    session("sesMenuCd")=""
    
Sub asMain()
'************************************************************************
'*  関数名      : asMain
'*  機能概要    : 主処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 7.8.31   新規作成  by 大庭
'*              : Rev 9.9.17   ポータル使用対応  by 大庭
'*              : Rev 17.11.27 No.17_034 PHPログオン対応 ログオン画面部分をPHP化 by 吉村
'************************************************************************
    Session("KigyoType") = ""
    Session("ReturnURL") = Request.ServerVariables("URL")
    Session("InitFlg") = 0
%>
<html>
<head>
    <meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
    <meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
    <title>ログイン</title>
</head>
    <frameset frameborder="no" border="0" framespacing="0">
        <frame name="fraLogin" scrolling=auto src="<%= LOAD_MAPPATH_2 %>/logon/tfs" >
    </frameset>
    <!--フレームが使用できないブラウザでの処理-->
    <noframes>
    <body>
    <p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。
    </body>
    </noframes>
</html>
<%
end sub
%>

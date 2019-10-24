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
'*  機能概要    : PocketFoods様専用ログイン画面を表示
'*  備考        : 
'*  更新履歴    : Rev 7.8.31   新規作成  by 大庭
'*              : Rev 9.9.17   ポータル使用対応  by 大庭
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
    '9.9.17 oba ReturnUrlはportal/default.aspにてセット
    'Session("ReturnURL") = Request.ServerVariables("URL")
    '9.9.17 oba 
    
    Session("InitFlg") = 0
%>
<html>
<head>
    <meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
    <meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
    <title>ポータルログイン</title>
</head>
    <frameset rows="45px,*,45px" frameborder="no" border="0" framespacing="1" cols="*">
        <!--ヘッダ部指定(上)-->
        <frame name="fraTop" scrolling="no" src="top.asp" marginheight="5px" marginwidth="0px">
        <!--ログオン画面指定(中)-->
        <frame name="fraLogin" scrolling=auto src="<%= LOAD_MAPPATH_2 %>/logon/pocket" >
        <!--フッタ部指定(下)-->
        <frame name="fraBottom" scrolling="no" src="bottom.asp" marginheight="0px" marginwidth="0px">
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

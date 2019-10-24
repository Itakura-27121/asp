<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Buffer = True
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../food/common/config.asp"-->
<%
'************************************************************************
'*  ファイル名  : logincheck.asp
'*  機能概要    : ログインチェック
'*  備考        : PocketFoods様専用ログイン画面
'*  更新履歴    : 2007/08/31 Rev 7.8.31 新規作成  by 大庭
'*              : 2009/09/17 Rev 9.9.17 ポータル使用対応、操作監視履歴追加  by 大庭
'*              : Rev 17.11.27 No.17_034 PHPログオン対応 PHPへリダイレクト by 吉村
'************************************************************************
    '処理の一切をPHPに任せるため、単に転送する。
%>
<html>
<head>
    <meta charset="Shift_JIS"/>
    <META Http-equiv="Content-Type" Content="text/html;charset=Shift_JIS">
    <meta http-equiv="Pragma" content="no-cache"/>
    <meta http-equiv="Cache-Control" content="no-cache"/>
    <meta http-equiv="Expires" content="0"/>
    <title>転送します</title>
</head>
<body>
    <form action="<%= LOAD_MAPPATH_2 %>/api/auth/logon" method="post" name="frmLogin" target="_self">
        <input type="hidden" name="UserID" value="<% = Trim(CStr(Request("UserID"))) %>">
        <input type="hidden" name="Password" value="<% = Trim(CStr(Request("Password"))) %>">
        <input type="hidden" name="logonPageType" value="2">
    </form>
    <script Language="JavaScript">
        frmLogin.submit();
    </script>
</body>
</html>
%>
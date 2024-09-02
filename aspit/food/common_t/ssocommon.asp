<!-- Rev 24.9.2 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="include_core.asp"-->
<%
'************************************************************************
'*  ファイル名  : ssocommon.asp
'*  機能概要    : 他ｼｽﾃﾑからのｼﾝｸﾞﾙｻｲﾝｵﾝ(ユーザ変換)
'*  備考        : 
'*  更新履歴    : Rev 11.5.30  新規作成 by 木下
'*              : Rev 11.11.5  新システムのポータル対応 by 吉村
'*              : Rev 12.9.21  SSO特殊遷移先に対応 by 鈴木
'*              : Rev 15.6.22  デバイス判定対応 by 樋野
'*              : Rev 16.12.2  No.16_058 ログオン履歴情報の改修  by 力久
'*              : Rev 17.11.27 No.17_034 PHPログオン対応 by 吉村
'*              : Rev 24.9.2   V2A9-1013 商品情報検索 ユーザ判定仕様の変更（s-1313）by 村山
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
    <form action="<%= LOAD_MAPPATH_2 %>/api/auth/ssoFromAsp" method="post" name="frmSso" target="_self">
        <input type="hidden" name="ssoKigyoKbn"     value="<% = Trim(CStr(Request("ssoKigyokbn"))) %>">
        <input type="hidden" name="ssoKigyoCd"      value="<% = Trim(CStr(Request("ssoKigyoCd"))) %>">
        <input type="hidden" name="ssoUserIDHenkan" value="<% = Trim(CStr(Request("ssoUserIDHenkan"))) %>">
        <input type="hidden" name="ssoUserID"       value="<% = Trim(CStr(Request("ssoUserID"))) %>">
        <input type="hidden" name="ssoUrlKbn"       value="<% = Trim(CStr(Request("ssoUrlKbn"))) %>">
        <input type="hidden" name="ssoSystemId"     value="<% = agintDefault_SystemId %>">
        <input type="hidden" name="ssoDefaultUrl"   value="<% = agintDefault_URL %>">
        <input type="hidden" name="ssoKokubuGroupType" value="<% = Trim(CStr(agstrKokubuGroupType)) %>">
    </form>
    <script Language="JavaScript">
        frmSso.submit();
    </script>
</body>
</html>

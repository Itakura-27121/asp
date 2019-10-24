<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="include.asp"-->
<%
'************************************************************************
'*  ファイル名  : errormsg.asp
'*  機能概要    : エラーメッセージを表示
'*  備考        : 
'*  更新履歴    : 2000/12/19 Ver 001 版数を001とする  by 志藤
'*              : 2006/02/15 Rev 6.2.15 画面制御時エラーを追加 by 安倍
'*              : 2011/02/03 Rev 11.2.3 iPhone/iPad対応 by 鈴木
'*              : Rev 14.9.29  セッションタイムアウト画面のメッセージ変更 by 鈴木
'*              : Rev 15.1.9   WindowsServer2008R2の場合、ログイン画面へ遷移できない現象に対応 by 田坂
'*              : Rev 17.10.5  No.17_050　sf機能からの遷移時、セッションタイムアウト時のHTMLを専用に新規作成 by 松尾
'*              : Rev 17.11.27 No.17_034 PHPログオン対応・portal_pやportal_tfsでのセッションタイムアウトに対応及び、不要な処理を削除 by 吉村
'************************************************************************
    
    Select Case Request("errorCd")
        Case 0  'セッションタイムアウトエラー
            Call SessionOut
        Case 1  'ログインIDに関係するデータエラー
            Call SessionOut
        Case 2  'マスタにデータが存在しないエラー
            Call MasterOut
        Case 3  '使用できない画面を表示しようとしたエラー
            Call EnableScreenError
        Case 4  '未対応のデバイスで画面を表示しようとしたエラー
            Call EnableDeviceError
        Case 5  'セッションタイムアウトエラー（sf専用）
            Call SessionOut_SFF
    End Select

Sub SessionOut()
'************************************************************************
'*  関数名      : Sub SessionOut() 
'*  機能概要    : セッションタイムアウト時のHTML文作成
'*  引数        : 無し
'*  備考        : LOAD_MAPPATH & "/food/common/errorselect.asp?errorCd=0"
'*              : または
'*              : LOAD_MAPPATH & "/food/common/errorselect.asp?errorCd=1"
'*              : で呼ばれる。
'*              : cfSessionChk()などあちこちで呼ばれる。
'*  更新履歴    : 2000/12/19 Ver 001 版数を001とする  by 志藤
'*              : Rev 14.9.29  セッションタイムアウト画面のメッセージ変更 by 鈴木
'*              : Rev 15.1.9   WindowsServer2008R2の場合、ログイン画面へ遷移できない現象に対応 by 田坂
'*              : Rev 17.11.27 No.17_034 PHPログオン対応・portal_pやportal_tfsでのセッションタイムアウトに対応 by 吉村
'************************************************************************
    Dim xLogonPageType
    Dim xUrl
    xLogonPageType = Trim(CStr(Request.Cookies("LogonPageType")))
    Select Case xLogonPageType
    Case "1"
        xUrl = LOAD_MAPPATH & "/portal_tfs/default.asp"
    Case "2"
        xUrl = LOAD_MAPPATH & "/portal_p/default.asp"
    Case Else
        xUrl = LOAD_MAPPATH_2 & "/logon/index"
    End Select
%>
<HTML>
<HEAD>
    <%
    Call OutputMetaTag
    %>
    <LINK rel="StyleSheet" type="text/css" href="<%= Replace(ERROR_STYLESHEET, "../../common/", "")%>">
    <TITLE>セッションタイムアウト</TITLE>
    <SCRIPT Language="JavaScript">
    <!--
    history.forward();	//ブラウザの戻るボタンを無効化
    -->
    </SCRIPT>
</HEAD>
<BODY>
    <TABLE BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
    <TR align="center">
        <TD NOWRAP align="center">
            <CENTER>
            <FONT color="red" style="font-size:large;"><b>セッションは30分間何も操作しなければ切断されます。<BR>
            お手数ですが、再度ログオンをお願い致します。</b></FONT>
            <P>
            <form action="<%= xUrl %>" method="GET">
                <input type="submit" value="ログオン画面へ" class="btn">
            </form>
            <input type="button" value="画面を閉じる" class="btn" onclick="top.window.close();">
            </CENTER>
        </TD>
    </TR>
    </TABLE>
</BODY>
</HTML>
<%
End Sub


Sub SessionOut_SFF()
'************************************************************************
'*  関数名      : Sub SessionOut_SFF() 
'*  機能概要    : セッションタイムアウト時のHTML文作成（商品データ照会専用）
'*  引数        : 無し
'*  備考        : LOAD_MAPPATH & "/food/common/errorselect.asp?errorCd=5"
'*              : で呼ばれる。
'*              : sf系の共通処理から呼ばれる。
'*  更新履歴    : 2017/10/5 No.17_050　新規作成  by 松尾
'************************************************************************
%>
<HTML>
<HEAD>
<%
Call OutputMetaTag
%>
<LINK rel="StyleSheet" type="text/css" href="<%= Replace(ERROR_STYLESHEET, "../../common/", "")%>">
<TITLE>セッションタイムアウト</TITLE>
<SCRIPT Language="JavaScript">
<!--
    history.forward();	//ブラウザの戻るボタンを無効化
    -->
</SCRIPT>
</HEAD>
<BODY>
<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<TR align="center"><TD NOWRAP align="center">
<CENTER><FONT color="red" style="font-size:large;"><b>セッションは30分間何も操作しなければ切断されます。</b></FONT>
<P>
<input type="button" value="画面を閉じる" class="btn" onclick="top.window.close();">
</CENTER>
</TD></TR>
</TABLE>
</BODY>
</HTML>
<%
End Sub



Sub MasterOut()
'************************************************************************
'*  関数名      : Sub MasterOut() 
'*  機能概要    : マスタにデータが存在しないエラー時のHTML文作成
'*  引数        : 無し
'*  備考        : LOAD_MAPPATH & "/food/common/errorselect.asp?errorCd=2"
'*              : で呼ばれる。
'*              : g*系の業務画面から呼ばれる。
'*  更新履歴    : 2000/12/19 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
<HTML>
<HEAD>
<%
Call OutputMetaTag
%>
<LINK rel="StyleSheet" type="text/css" href="<%= Replace(MANAGE_STYLESHEET, "../../common/", "")%>">
<TITLE>マスタデータ未存在エラー</TITLE>
<SCRIPT Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
-->
</SCRIPT>
</HEAD>
<BODY>
<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<TR align="center"><TD NOWRAP align="center">
<CENTER><FONT color="red"><b>処理に必要なデータがマスタに存在しません。<BR>
管理者にお問い合わせください。</b></FONT>
<P>
<form action="../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMunu" target="_parent">
<INPUT type="submit" value="ﾒﾆｭｰへ戻る" class="btn">
</FORM>
</CENTER>
</TD></TR>
</TABLE>
</BODY>
</HTML>
<%
End Sub


Sub EnableScreenError()
'************************************************************************
'*  関数名      : Sub EnableScreenError() 
'*  機能概要    : 使用できない画面を表示させようとした場合のエラー画面
'*  引数        : 無し
'*  備考        : LOAD_MAPPATH & "/food/common/errorselect.asp?errorCd=3"
'*              : で呼ばれる。
'*              : csCheckUseFunction()で呼ばれる。
'*  更新履歴    : 2006/02/15 Rev 6.2.15 新規作成 by 安倍
'************************************************************************
%>
<HTML>
<HEAD>
<%
Call OutputMetaTag
%>
<LINK rel="StyleSheet" type="text/css" href="<%= Replace(ERROR_STYLESHEET, "../../common/", "")%>">
<TITLE>使用不可画面呼出エラー</TITLE>
<SCRIPT Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
-->
</SCRIPT>
</HEAD>
<BODY>
<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<TR align="center"><TD NOWRAP align="center">
<CENTER><FONT color="white"><b>現在のログインユーザではご利用できません。</b></FONT>
<P>
<form action="../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMunu" target="_parent">
<INPUT type="submit" value="ﾒﾆｭｰへ戻る" class="btn">
</FORM>
</CENTER>
</TD></TR>
</TABLE>
</BODY>
</HTML>
<%
End Sub


Sub EnableDeviceError()
'************************************************************************
'*  関数名      : Sub EnableDeviceError() 
'*  機能概要    : 未対応のデバイスで画面を表示させようとした場合のエラー画面
'*  引数        : 無し
'*  備考        : LOAD_MAPPATH & "/food/common/errorselect.asp?errorCd=4"
'*              : で呼ばれる。
'*              : cfSessionChk()、cfStandardRedirectLogon()で呼ばれる。
'*  更新履歴    : 2011/02/03 Rev 11.2.3 新規作成 by 鈴木
'************************************************************************
%>
<HTML>
<HEAD>
<%
Call OutputMetaTag
%>
<LINK rel="StyleSheet" type="text/css" href="<%= Replace(ERROR_STYLESHEET, "../../common/", "")%>">
<TITLE>未対応エラー</TITLE>
<SCRIPT Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
-->
</SCRIPT>
</HEAD>
<BODY>
<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<TR align="center"><TD NOWRAP align="center">
<CENTER><FONT color="white"><b>この端末ではご利用できません。</b></FONT>
<P>
<form action="../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMunu" target="_parent">
<INPUT type="submit" value="ﾒﾆｭｰへ戻る" class="btn">
</FORM>
</CENTER>
</TD></TR>
</TABLE>
</BODY>
</HTML>
<%
End Sub


Sub OutputMetaTag()
'************************************************************************
'*  関数名　　: Sub OutputMetaTag() 
'*  版数　　　: 001
'*  機能概要　: メタタグを出力
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/02/03 Rev 11.2.3 新規作成 by 鈴木
'************************************************************************
%>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<%Select Case Cstr(Trim(Session("LogonDevice")))%>
<%Case G_CON_IPAD%>
<meta name="viewport" content="width=device-width, maximum-scale=1, maximum-scale=1, user-scalable=no">
<%Case G_CON_IPHONE%>
<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no">
<%Case Else%>
<%End Select%>
<%
End Sub
%>

<%@ Language=VBScript %>
<% Option Explicit %><%
'************************************************************************
'*  ファイル名　  : pwhenkou.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　	 : 2007/10/31 Ver 001 版数を001とする  by 弥富
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>パスワード変更</title>
<link rel="StyleSheet" type="text/css" href="<% = GI_STYLESHEET %>">
	<script language="javascript">
	<!--
	//ブラウザの戻るボタンを無効化
		history.forward();
		
	-->
	</script>
</HEAD>

<%

Dim agkousinflg
Dim agintError
Dim aglngKigyoCd
Dim agNewPasswd
Dim agUserID
Dim agPasswdTbl()
Dim agPasswdCnt

call main

Sub main
agkousinflg = request("hidFlg")
if not cfSessionChk then exit sub

	aglngKigyoCD = Session("wk_ComCD") 

end Sub
%>
<script language="javascript">
function asjChgPw(){
	if(frmPassWdChg.txtPwNew.value != frmPassWdChg.txtPwNewRe.value ){
		alert("パスワードが一致しません。再度入力してください。")
		frmPassWdChg.txtPwNew.value = "";
		frmPassWdChg.txtPwNewRe.value = "";
		frmPassWdChg.txtPwNew.focus();
		return false;
	}

    var xPwNew = new String(frmPassWdChg.txtPwNew.value)
    var xlen = xPwNew.length
    var xresult = xPwNew.search(/[^0-9a-zA-Z]/)

    if (xresult >= 0) {
        alert("使用できない文字が含まれています。\nパスワードは半角英数6～8文字で入力して下さい。")
        frmPassWdChg.txtPwNew.value = "";
		frmPassWdChg.txtPwNewRe.value = "";
		frmPassWdChg.txtPwNew.focus();
        return false;
    } 
	frmPassWdChg.hidPhase.value = "1";
	frmPassWdChg.submit();
}
-->
</script>
<BODY bgcolor=PaleGoldenrod>
<form name="frmPassWdChg" action=pwupdate.asp method="post" target="_self">
<table valign="middle" width="80%" ALIGN="center" ><tr><td>
<table valign="middle" width="80%"  ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1">
	<tr>
		<td  bgcolor=<% = GI_TABLE_TITLE %> width="20%" nowrap>
			<font color="white">&nbsp;新パスワード</font>
		</td>
		<td bgcolor=<% = GI_TABLE_FIELD %> nowrap>
			<input type="password" style="width:100%;" name="txtPwNew" maxlength=8>
		</td>
	</tr>
	<tr>
		<td  bgcolor=<% = GI_TABLE_TITLE %> width="20%" nowrap>
			<font color="white">&nbsp;新パスワード（確認）</font>
		</td>
		<td bgcolor=<% = GI_TABLE_FIELD %> nowrap>
			<input type="password" style="width:100%;" name="txtPwNewRe" maxlength=8>
		</td>
	</tr>
</td></tr></table>
<table valign="baseline" width="90%"  ALIGN="center" height="50">
	<tr align="center"><td width="50%">
		<input type="button" name="btnClose" value="戻る" onclick="top.window.close();" style="width:110px;">	
	</td>
	<td width="50%">	
		<input type="button" name="btnSubmit" value="パスワード設定" style="width:110px;"
		 onclick="asjChgPw();">	
	</td></tr></table>
</td></tr></table>
	<input type="hidden" name="hidPhase">
</form>
</BODY>
</HTML>

<%
'************************************************************************
'*  ファイル名　  : subwin_pw.asp
'*  版数　　　　　: 004
'*  機能概要　　　: ﾊﾟｽﾜｰﾄﾞ期限切れｻﾌﾞｳｨﾝﾄﾞｳを表示
'*  備考　　　　　: PocketFoods様専用メニュー画面
'*  更新履歴　　　: 2007/08/31 Rev 7.8.31 新規作成  by 大庭
'************************************************************************
sub asMainSub

	'セッションチェック
	if not cfSessionChk then exit sub
	
	apPhase = request("hidPhase")

	if apPhase <> 1 then
		'初期画面表示		
		call asEditHtml()
	else
		'ﾃﾞｰﾀﾍﾞｰｽ接続
		if not cfConnectDatabase() then 
			Call asDispHtml(99)
			exit sub
		end If
		objConn.BeginTrans
		'ﾊﾟｽﾜｰﾄﾞ変更処理
		call asUpdPw()
	end if
	
end sub
%>



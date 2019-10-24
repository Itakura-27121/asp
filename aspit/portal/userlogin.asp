<% Option Explicit%>
<%   Response.Buffer = True%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../food/common_t/include.asp"-->
<!-- #include file="include/db.inc" -->
<%
'************************************************************************
'*  ?t?@?C?????@  : userlogincheck.asp
'*  ?A???@?@?@?@?@: 001
'*  ?@?\?T?v?@?@?@: ?C???O?E?a?e???[?U???O?C???d?s??
'*  ?o?l?@?@?@?@?@: 
'*  ?X?V???d?@?@?@: 2009/08/28 Rev 9.8.28 ?V?K?i?￢ by Seike
'*　更新履歴　　　: 2011/01/26 Rev 11.1.26  iOS対応(onsubmit時にもﾁｪｯｸするように修正)　by 神田
'************************************************************************
%>
<html>
<!--Revision 11.1.26 -->
<head>
<meta http-equiv="Content-Type" content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<%If Not cfEqDeviceType(G_CON_DEVICE_PC) Then
  'ﾀﾌﾞﾚｯﾄ・ｽﾏｰﾄﾌｫﾝ端末%>
<meta name="viewport" content="width=750px;">
<%End If%>
<title>ユーザログオン画面(管理者用)</title>
<style type="text/css"><!-- td,th {font-size:9pt} --></style>
<script language="JavaScript">
<!--

//chg sta Rev 11.1.26  ﾁｪｯｸ処理とsubmit処理を分割
// 『ログオン』押下時処理
function fnSubmit()
{
    if( window.document.frmLogin.KigyoCD.value == '' )
    {
        alert("企業コードを入力してください。") ;
        return false;
    }
    if( window.document.frmLogin.UserID.value == '' )
    {
        alert("会員様コードを入力してください。") ;
        return false;
    }
    window.document.frmLogin.job.value = '1';
    return true;
//  window.document.frmLogin.submit() ;
}
//chg end Rev 11.1.26

// 『戻る』押下時処理
function fnBack()
{
    window.document.frmLogin.job.value = '2'
    window.document.frmLogin.submit() ;
}
//-->
</script>
</head>
<%
	'変数宣言
	Dim intIdx
	Dim strSQL				'SQL文
	Dim strResult()			'SQL実行結果
    Dim strCnt				'SQL実行件数
    
    Dim Session_NG
    Session_NG = "Session_NG"
    Dim Type_NG
    Type_NG = "Type_NG"
    Dim apintErrCd
    
	'メイン
	Call asMain

Sub asMain()

	'SESSION関係 Chk
	if Session("ComCD")=""then
		Call asErrorHTML(Session_NG)
		Exit Sub
	end if
	if Session("LogonID")=""then
		Call asErrorHTML(Session_NG)
		Exit Sub
	end if
	if Session("ComType")<>1then
		Call asErrorHTML(Type_NG)
		Exit Sub
	end if
	
	' DB接続
    If Not cfConnectDatabase() Then
		Call asErrorHTML(SQL_NG)
        Exit Sub
    End If
    
    '権限チェック
	strSQL =			" select	ユーザID	from M_ユーザ"
	strSQL = strSQL &	" Where		企業CD = "	 & (Session("ComCD"))
	strSQL = strSQL &	" and		ユーザID = '" & Session("LogonID") & "'"
	strSQL = strSQL &	" and		利用者区分 = "	& 1
	Select Case cfMkArraySearchData(strSQL, strCnt, strResult, False)
		Case SQL_NG			'☆エラー
			Call csOutputLogTxt(Err.Number, "asMain(userlogin.asp):" & Err.Description & "【SQL】" & strSQL, "Error","portal")
			Call cfCloseDatabase
			Call asErrorHTML("SQL_NG")
		    Exit Sub
		    
		Case SQL_SUCCESS	'☆取得成功(権限有)
			
		Case SQL_DATA_NONE	'☆取得データなし(権限無)
			call asErrorHTML(SQL_DATA_NONE)
			Call cfCloseDatabase
			Exit Sub
	End Select
	Call cfCloseDatabase
%>
<%
	'★HTML作成
%>
<body onload="frmLogin.KigyoCD.focus();" scroll="no">
<!-- 入力項目のクッキー表示を行わない　※リリース用<BODY onload="frmLogin.KigyoCD.focus();">-->
<form method="post" action="userlogincheck.asp" name="frmLogin" onsubmit="return fnSubmit();">
<%If Not cfEqDeviceType(G_CON_DEVICE_PC) Then
'▼ﾀﾌﾞﾚｯﾄ・ｽﾏｰﾄﾌｫﾝ端末▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼%>
<table border="0" cellpadding="0" cellspacing="0" width="100%">
	<tr>
		<td width="167">
			<img src="img/userlogontitle.gif" width="167" height="43" border="0" alt="ASPITロゴ"></a></td>
		<td width="123">
			<img src="img/userlogoncampany.gif" width="123" height="43" border="0" alt="外食産業向けASP事業"></td>
		<td width="126">
			<img src="img/userlogonzigyo.gif" width="126" height="43" border="0" alt="株式会社アスピット"></td>
		<td width="*" align="right">
			<img src="img/userlogon_bg.gif" width="100%" height="43" border="0" alt="img"></td>
	</tr>
</table>
<table border="0" cellpadding="0" cellspacing="0" width="100%" height="100%">
	<tr>
		<td border="0" cellpadding="0" cellspacing="0" width="167" height="100%">
			<table border="0" cellpadding="0" cellspacing="0" width="167" height="100%">
				<tr>
					<td width="167" height="15" valign="top" bgcolor="#e6e6e6"><img src="img/userlogon.bg2.gif" width="160" height="9" border="0" alt="ASPITロゴ"></a></td>
				</tr>
				<td width="160" height="*" rowspan="5" bgcolor="#e6e6e6">
				</td>
		
			</table>
		<td width="*" style="text-align:center;">
			<table border="0" cellpadding="0" cellspacing="0" align="center" height="300" width="500">
				<td colspan="2" align="center" height="20px" valign="top">
					<font color="orange" style="font-size:20pt">ユーザーログオン(管理者用)</font>
				</td>
			<tr>
				<td colspan="2" align="center" height="20px">
					<%	If CStr(Request("hidErrMsg")) <> "" Then %>
						<font color="#FF0000" style="font-size:12pt"><b><%= CStr(Request("hidErrMsg")) %></b></font>
					<%	Else %>
						<font color="blue" style="font-size:12pt">企業コード、会員様コードを入力してください。</font>
					<%	End If %>
				</td>
			<tr><% '========== 企業コード ========== %>
				<td align="right" width="50%" height="40px">
					<img src="img/kigyo_tablet.gif" height="40px">&nbsp;&nbsp;&nbsp;
				</td>
				<td align="left" height="18" width="50%">
					<input type="text" pattern="[0-9]*" name="KigyoCD" size="20" maxlength="8"
					 style="ime-mode:disabled;width:150px;height:40px;font-size:15pt;"
					  onKeyUp="if(window.event.keyCode==13){UserID.focus();}">
				</td>
			<tr><% '========== 会員様コード ========== %>
				<td align="right" width="50%" height="40px">
					<img src="img/Member_tablet.gif" height="40px">&nbsp;&nbsp;&nbsp;
				</td>
				<td align="left" width="50%" height="18">
					<input type="text" name="UserID" size="20" maxlength="8"
					 style="ime-mode:disabled;width:150px;height:40px;font-size:15pt;"
					 onKeyUp="if(window.event.keyCode==13){
										if(KigyoCD.value!='' &amp;&amp; UserID.value!=''){
											if(fnSubmit()){window.document.frmLogin.submit();}
										}else{
											KigyoCD.focus();
										}
									}">
				</td>
			<tr><% '========== ボタン ========== %>
				<td align="right" height="43" width="30%" valign="top">
					<span style="cursor:hand">
						<br>
						<img id="img01" src="img/logon-a.gif" alt="クリックすると選択したユーザ様としてログオンします。" onclick="if(fnSubmit()){window.document.frmLogin.submit();}" onmouseover="img01.src='img/logon-b.gif';" onmouseout="img01.src='img/logon-a.gif';" WIDTH="61" HEIGHT="60">
					&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;</span>
				</td>
				<td align="left" height="43" width="30%" valign="top">
					<span style="cursor:hand">
						<br>
						&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<img id="img02" src="img/back-a.gif" alt="クリックするとトップページに移動します。" onclick="fnBack();" onmouseover="img02.src='img/back-b.gif';" onmouseout="img02.src='img/back-a.gif';" WIDTH="61" HEIGHT="60">
					</span>
				</td>
			</tr>
		</table>
	</table>
</table>
<%Else
'▼PCﾛｸﾞｵﾝ時▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼%>
<table border="0" cellpadding="0" cellspacing="0" width="100%">
	<tr>
		<td width="167">
			<img src="img/userlogontitle.gif" width="167" height="43" border="0" alt="ASPITロゴ"></a></td>
		<td width="123">
			<img src="img/userlogoncampany.gif" width="123" height="43" border="0" alt="外食産業向けASP事業"></td>
		<td width="126">
			<img src="img/userlogonzigyo.gif" width="126" height="43" border="0" alt="株式会社アスピット"></td>
		<td width="*" align="right">
			<img src="img/userlogon_bg.gif" width="100%" height="43" border="0" alt="img"></td>
	</tr>
</table>
<table border="0" cellpadding="0" cellspacing="0" width="100%" height="100%">
	<tr>
		<td border="0" cellpadding="0" cellspacing="0" width="167" height="100%">
			<table border="0" cellpadding="0" cellspacing="0" width="167" height="100%">
				<tr>
					<td width="167" height="15" valign="top" bgcolor="#e6e6e6"><img src="img/userlogon.bg2.gif" width="160" height="9" border="0" alt="ASPITロゴ"></a></td>
				</tr>
				<td width="160" height="*" rowspan="5" bgcolor="#e6e6e6">
				</td>
		
			</table>
		<td width="*" style="text-align:center;">
			<table border="0" cellpadding="0" cellspacing="0" align="center" height="300" width="500">
				<td colspan="2" align="center" height="43" valign="top">
					<font color="orange" style="font-size:20pt">ユーザーログオン(管理者用)</font>
				</td>
			<tr>
				<td colspan="2" align="center" height="43">
					<%	If CStr(Request("hidErrMsg")) <> "" Then %>
						<font color="#FF0000" style="font-size:9pt"><b><%= CStr(Request("hidErrMsg")) %></b></font>
					<%	Else %>
						<font color="blue">企業コード、会員様コードを入力してください。</font>
					<%	End If %>
				</td>
			<tr><% '========== 企業コード ========== %>
				<td align="right" HEIGHT="18" width="50%">
					<img src="img/kigyo.gif" WIDTH="112" HEIGHT="17">&nbsp;&nbsp;&nbsp;
				</td>
				<td align="left" HEIGHT="18" width="50%">
					<input type="text" name="KigyoCD" size="20" maxlength="8" style="ime-mode:disabled" onKeyUp="if(window.event.keyCode==13){UserID.focus();}">
				</td>
			<tr><% '========== 会員様コード ========== %>
				<td align="right" width="50%" HEIGHT="17">
					<img src="img/Member.gif" WIDTH="112" HEIGHT="17">&nbsp;&nbsp;&nbsp;
				</td>
				
				<td align="left" width="50%" HEIGHT="18">
					<input type="text" name="UserID" size="20" maxlength="8" style="ime-mode:disabled" onKeyUp="if(window.event.keyCode==13){
										if(KigyoCD.value!='' &amp;&amp; UserID.value!=''){
											if(fnSubmit()){window.document.frmLogin.submit();}
										}else{
											KigyoCD.focus();
										}
									}">
				</td>
			<tr><% '========== ボタン ========== %>
				<td align="right" height="43" width="30%">
					<span style="cursor:hand">
						<br>
						<img id="img01" src="img/logon-a.gif" alt="クリックすると選択したユーザ様としてログオンします。" onclick="if(fnSubmit()){window.document.frmLogin.submit();}" onmouseover="img01.src='img/logon-b.gif';" onmouseout="img01.src='img/logon-a.gif';" WIDTH="61" HEIGHT="60">
					&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;</span>
				</td>
				<td align="left" height="43" width="30%">
					<span style="cursor:hand">
						<br>
						&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<img id="img02" src="img/back-a.gif" alt="クリックするとトップページに移動します。" onclick="fnBack();" onmouseover="img02.src='img/back-b.gif';" onmouseout="img02.src='img/back-a.gif';" WIDTH="61" HEIGHT="60">
					</span>
				</td>
			</tr>
		</table>
	</table>
</table>
<%End If%>
  <input type="hidden" name="job" value="0">
</form>
</center>
<%
%>
</body>
</html>
<%
End Sub
%>

<%
Sub asErrorHTML(apintErrCd)
'************************************************************************
'*  関数名      : asErrorHTML()
'*  版数        : 001
'*  機能概要    : エラー表示画面
'*  引数        : apintErrCd : エラーCD
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　　: 2009/08/28 Rev 9.4.2 新規作成 by Seike
'************************************************************************
	Dim apstrMsg
	
	Select Case apintErrCd
		Case Session_NG
			apstrMsg = "セッション情報が不正です。<BR>管理者に問い合わせてください。"
		Case Type_NG
			apstrMsg = "表示権限がありません。<BR>管理者にてログイン後、表示してください。"
		Case SQL_NG
			apstrMsg = "データベースエラー<BR>管理者に問い合わせてください。"
		Case SQL_DATA_NONE
			apstrMsg = "表示権限がありません。<BR>管理者にてログイン後、表示してください。"
	End Select
%>
<body bgcolor="gray">
<br><br><br><br>
<center>
<h3><% = apstrMsg %></h3>
<br><br>
<%If CStr(Session("ReturnURL")) <> "" Then%>
<a href="<% =Session("ReturnURL") %>"><img src="img/modoru.gif" WIDTH="90" HEIGHT="18"></a>
<%Else%>
	<%	If Application("portal") <> "" Then%>
<a href="<% = Application("portal") %>"><img src="img/modoru.gif" WIDTH="90" HEIGHT="18"></a>	
		<%End If%>
<%End If%>

</center>
</body>
</html>

<%
End Sub
%>
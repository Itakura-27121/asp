<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
const NAME_MAXLENGTH=50		'オブジェクト名文字数
const BUNRUI_MAXLENGTH=5	'分類ID文字数
const BIKO_MAXLENGTH=100	'備考文字数
%>
<!--#INCLUDE FILE="../common/include.asp"-->
<%
'************************************************************************
'*	ファイル名	: meisai.asp
'*  版数			: 001
'*  機能概要		: オブジェクトマスタの明細表示
'*  備考			:
'*  更新履歴		: 2003/03/06 Ver 001 版数を001とする  by toho大森
'************************************************************************
%>

<%
	'ﾌｨｰﾙﾄﾞ用変数
	Dim agstrObjectKbn		'オブジェクト区分
	Dim agstrObjectNm		'オブジェクト名
	Dim agstrObjectNm_bk	'オブジェクト名(変更前の実DB値)
	Dim agstrBunruiId		'分類ID
	Dim agstrBiko			'備考

	Dim agintPhase			'ﾌｪｰｽﾞ

	'メイン
	call asMain
	
sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'ﾌｨｰﾙﾄﾞ設定
	agstrObjectKbn = Request("hidObjectKbn")		'オブジェクト区分
	agstrObjectNm = Request("hidObjectNm")			'オブジェクト名
	agstrObjectNm_bk = Request("hidObjectNm_bk")	'オブジェクト名(変更前の実DB値)
	agstrBunruiId = Request("hidBunruiId")			'分類ID
	agstrBiko = Request("hidBiko")					'備考

	'フェイズ設定
	agintPhase = Request("hidPhase")
	
	select Case agintPhase
	Case 0
	'明細表示
		call asGetMeisai
	Case 1
	'更新キャンセル時表示
		call asMeisaiHTML
	Case 2
	'新規登録
		call asShinkiHTML
	Case 3
	'登録キャンセル時時表示
		call asShinkiHTML	
	Case 4
	'複写登録
		call asShinkiHTML
	Case 7
	'データ削除終了
		call asDelHTML
	Case 8
	'データ登録終了
		call asTourokuHTML
	Case 9
	'データ更新終了
		call asKoushinHTML
	End select
End sub
%>

<%
Sub asHTML_HEADDER()
'************************************************************************
'*  関数名　　: asHTML_HEADDER
'*  版数　　　: 001
'*  機能概要　: HTML文(ﾍｯﾀﾞｰ部)作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/03/06 Ver 001 版数を001とする  by toho大森
'************************************************************************

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MA_MASTER_STYLESHEET %>">
</head>

<script Language="JavaScript">
<%
call csFuncChkBunruiId()
%>
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//更新データチェック
function afChkKakunin()
{
	//オブジェクト名ブランクチェック
	<% csIsBlank "document.frmKakunin.hidObjectNm","オブジェクト名" %>
	//分類ID英字チェック
	if (csFuncChkBunruiId(document.frmKakunin.hidBunruiId,'分類ID',true)==false){return false};
	//オブジェクト名文字数チェック
	<% csChkLength "document.frmKakunin.hidObjectNm",NAME_MAXLENGTH %>
	//分類ID文字数チェック
	<% csChkLength "document.frmKakunin.hidBunruiId",BUNRUI_MAXLENGTH %>
	//分類IDSQL文チェック
	<% csChkSQL "document.frmKakunin.hidBunruiId" %>
	//備考文字数チェック
	<% csChkLength "document.frmKakunin.hidBiko",BIKO_MAXLENGTH %>
	//備考SQL文チェック
	<% csChkSQL "document.frmKakunin.hidBiko" %>
	return true;
}
//新規登録＆複写登録データチェック
function afChkShinki()
{
	//オブジェクト名ブランクチェック,分類ID英字チェック,各項目文字数・SQL文チェック
	if (afChkKakunin()==false){return false};
	return true;
}
//-->
</script>
<%
end sub
%>

<%
sub asGetMeisai()
'************************************************************************
'*  関数名　　: asGetMeisai() 
'*  版数　　　: 001
'*  機能概要　: 明細データの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/03/06 Ver 001 版数を001とする  by toho大森
'************************************************************************
	
	'データベース接続
	call cfConnectDatabase
	
	'SQL文作成
	xStr = "SELECT ｵﾌﾞｼﾞｪｸﾄ区分,ｵﾌﾞｼﾞｪｸﾄ名,分類ID,備考 FROM MANAGE_ｵﾌﾞｼﾞｪｸﾄ "
	xStr = xStr & "WHERE ｵﾌﾞｼﾞｪｸﾄ区分 = '" & agstrObjectKbn & "' "
	xStr = xStr & "AND ｵﾌﾞｼﾞｪｸﾄ名 = '" & agstrObjectNm & "'"

	objRS.Open xStr,objConn
	
	if objRS.EOF then
		'データがすでに削除されている時の処理
		%>
		<html>
		<head>
		<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
		<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
		<link rel="StyleSheet" type="text/css" href="<% = MA_MASTER_STYLESHEET %>">
		</head>
	
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<center>
					<font color="red" size="4">
					<strong>オブジェクト「<% = agstrObjectKbn %>：<% = agstrObjectNm %>」は、他のユーザにより<br>
					データが削除されています</strong></font></center></td></tr>
			</table>
		</body>
		</html>
		<%
	else
		'排他を考慮し、念の為に読み直し
		agstrObjectKbn = objRS("オブジェクト区分")	'オブジェクト区分
		agstrObjectNm = objRS("オブジェクト名")		'オブジェクト名

		agstrBunruiId = objRS("分類ID")				'分類ID
		agstrBiko = objRS("備考")					'備考
		call asMeisaiHTML
	end if
	call cfCloseDatabase
end sub
%>

<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/03/06 Ver 001 版数を001とする  by toho大森
'************************************************************************
Dim apstrEnable
	
	if cstr(Session("ComType"))=CON_ASPIT then
		apstrEnable=""
	else
		apstrEnable="disabled"
	end if
	
	'HTML作成
	call asHTML_HEADDER
%>
	<body OnLoad="frmKakunin.hidObjectNm.focus();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">			
			<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table WIDTH="500px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td width="120px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">オブジェクト区分</font></td>
					<td nowrap width="380px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = agstrObjectKbn %></label>
						<input type="hidden" name="hidObjectKbn" value="<% =agstrObjectKbn %>"></td></tr>
				<tr>
					<td width="120px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">オブジェクト名</font></td>
					<td nowrap width="380px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidObjectNm" value="<% = agstrObjectNm %>" style="HEIGHT: 22px; WIDTH: 380px" maxlength="50">
						<img src="../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
						<% 'オブジェクト名はキー項目の為、入力変更すると確認画面での
						   'データ存在チェックでHITしないので、変更前のDB登録データもPOSTする %>
						<input type="hidden" name="hidObjectNm_bk" value="<% =agstrObjectNm %>"></td></tr>
				<tr>
				    <td width="120px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">分類ID</font></td>
				    <td nowrap width="380px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidBunruiId" value="<% = agstrBunruiId %>" style="HEIGHT: 22px; WIDTH: 50px" maxlength="5">
						<FONT color=red><B>※半角大文字アルファベットのみ</B></FONT></td></tr>
				<tr>
				    <td width="120px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">備考</font></td>
				    <td nowrap width="380px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidBiko" value="<% = agstrBiko %>" style="HEIGHT: 22px; WIDTH: 380px" maxlength="100">
						</td></tr>    				
				</table>
				<p>
				<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
				<tr>
					<td>
						<input type="button" value="更新" name="btnUpd" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=9;
								 if (afChkKakunin()){frmKakunin.hidPhase.value=9;frmKakunin.submit();}" id="button1" name="button1"></td>
					<td>
						<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></td>
					<td>
						<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=7; frmKakunin.submit();" id="button2" name="button2" <% = apstrEnable %>></td>
					<td align="center">
						<input type="button" value="複写登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.action='meisai.asp';frmKakunin.hidPhase.value=4;frmKakunin.submit();" id="button2" name="btnCopyAdd"></td>
				</table>
			</form></td></tr>
		</table>
	</body>
	</html>

<%
end sub
%>

<%
Sub asShinkiHTML()
'************************************************************************
'*  関数名　　: Sub asShinkiHTML() 
'*  版数　　　: 001
'*  機能概要　: 新規・複写登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/03/06 Ver 001 版数を001とする  by toho大森
'************************************************************************
'HTML作成
	
	call asHTML_HEADDER
%>
	<body OnLoad="frmKakunin.hidObjectKbn.focus();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td nowrap align="center">
				<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table width="500px" height="26px" ALIGN="center" border="1" cellspacing="1" cellpadding="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td width="120px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">オブジェクト区分</font></td>
					<td nowrap width="380px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" id="ObjectKbnList" name="hidObjectKbn" style="HEIGHT: 22px; WIDTH: 175px">
						<% if agstrObjectKbn = "T" then %>
							<option value="T" selected>[T]able：ﾃｰﾌﾞﾙ</option>
						<% else %>
							<option value="T">[T]able：ﾃｰﾌﾞﾙ</option>
						<% end if %>
						<% if agstrObjectKbn = "F" then %>
							<option value="F" selected>[F]unction：ﾌｧﾝｸｼｮﾝ(関数)</option>
						<% else %>
							<option value="F">[F]unction：ﾌｧﾝｸｼｮﾝ(関数)</option>
						<% end if %>
						<% if agstrObjectKbn = "V" then %>
							<option value="V" selected>[V]iew：ﾋﾞｭｰ</option>
						<% else %>
							<option value="V">[V]iew：ﾋﾞｭｰ</option>
						<% end if %>
						<% if agstrObjectKbn = "TR" then %>
							<option value="TR" selected>[TR]igger：ﾄﾘｶﾞ</option>
						<% else %>
							<option value="TR">[TR]igger：ﾄﾘｶﾞ</option>
						<% end if %>
						<% if agstrObjectKbn = "P" then %>
							<option value="P" selected>[P]rocedure：ﾌﾟﾛｼｰｼﾞｬ</option>
						<% else %>
							<option value="P">[P]rocedure：ﾌﾟﾛｼｰｼﾞｬ</option>
						<% end if %>
						<% if agstrObjectKbn = "I" then %>
							<option value="I" selected>[I]ndex：ｲﾝﾃﾞｯｸｽ</option>
						<% else %>
							<option value="I">[I]ndex：ｲﾝﾃﾞｯｸｽ</option>
						<% end if %>
						</select>
						</td></tr>
				<tr>
					<td width="120px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">オブジェクト名</font></td>
					<td nowrap width="380px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidObjectNm" value="<%=agstrObjectNm%>" style="HEIGHT: 22px; WIDTH: 380px" maxlength="50">
						<img src="../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr> 
				<tr>
					<td width="120px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">分類ID</font></td>
					<td nowrap width="380px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidBunruiId" value="<%=agstrBunruiId%>" style="HEIGHT: 22px; WIDTH: 50px" maxlength="5">
						<FONT color=red><B>※半角大文字アルファベットのみ</B></FONT></td></tr> 
				<tr>
					<td width="120px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">備考</font></td>
					<td nowrap width="380px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidBiko" value="<%=agstrBiko%>" style="HEIGHT: 22px; WIDTH: 380px" maxlength="100">
						</td></tr>                                         
				</table>
				<p>
				<table align="center" border="0" cellpadding="0" cellspacing="2" width="340px">
				  <td nowrap align="center">
					<input type="button" value="登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=8;
							 if (afChkShinki()){frmKakunin.submit();}" id="button1" name="btnTouroku"></td>
				  <td nowrap align="center"><input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resInput"></td>
				</table></form></td></tr>
		</table>		
	</body>
	</html>

<%
End sub
%>
<%
Sub asKoushinHTML()
'************************************************************************
'*  関数名　　: Sub asKoushinHTML() 
'*  版数　　　: 001
'*  機能概要　: データ更新時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/03/06 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim apintRecCont	'更新レコード件数

on error resume next
	
	'データベース接続
	call cfConnectDatabase
	
	xStr = "SELECT ｵﾌﾞｼﾞｪｸﾄ区分,ｵﾌﾞｼﾞｪｸﾄ名 FROM MANAGE_ｵﾌﾞｼﾞｪｸﾄ "
	xStr = xStr & "WHERE ｵﾌﾞｼﾞｪｸﾄ区分 = '" & agstrObjectKbn & "' "
	xStr = xStr & "AND ｵﾌﾞｼﾞｪｸﾄ名 = '" & agstrObjectNm_bk & "'"		'変更入力内容ではなく実DB値で検索
	objRS.Open xStr,objConn,3,3
%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = MA_MASTER_STYLESHEET %>">
	</head>
<%	
	if objRS.EOF then
		'データがすでに削除されている時の処理
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<center>
				<font color="red" size="4">
					<strong>オブジェクト「<%=agstrObjectKbn %>：<%=agstrObjectNm_bk%>(変更前)」は、他のユーザにより<br>
					データが削除されています</strong></font></center></td></tr>
			</table>
		</body>
		</html>
		<%
	else
		'データ更新
		xStr = "UPDATE MANAGE_ｵﾌﾞｼﾞｪｸﾄ SET "
		xStr = xStr & "ｵﾌﾞｼﾞｪｸﾄ名 = '" & agstrObjectNm & "',"
		xStr = xStr & "分類ID = '" & agstrBunruiId  & "',"
		xStr = xStr & "備考 = '" & agstrBiko  & "',"
		xStr = xStr & "更新日付 = '" & cfSetDatetime()  & "'"
		xStr = xStr & "WHERE ｵﾌﾞｼﾞｪｸﾄ区分 = '" & agstrObjectKbn & "' "
		xStr = xStr & "AND ｵﾌﾞｼﾞｪｸﾄ名 = '" & agstrObjectNm_bk & "'"

		objConn.EXECUTE xStr,apintRecCont
		'HTML作成
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(6)
		end if
	end if
	'データベース接続解除
	call cfCloseDatabase
End sub
%>

<%
Sub asDelHTML()
'************************************************************************
'*  関数名　　: Sub asDelHTML() 
'*  版数　　　: 001
'*  機能概要　: データ削除時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/03/06 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim apintRecCont	'更新レコード件数

on error resume next	'データベース接続
	call cfConnectDatabase
	
	xStr ="DELETE FROM MANAGE_ｵﾌﾞｼﾞｪｸﾄ "
	xStr = xStr & "WHERE ｵﾌﾞｼﾞｪｸﾄ区分 = '" & agstrObjectKbn & "' "
	xStr = xStr & "AND ｵﾌﾞｼﾞｪｸﾄ名 = '" & agstrObjectNm_bk & "'"		'変更入力内容ではなく実DB値で検索
	
	objConn.execute xStr,apintRecCont
	if err<>0 then
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		'ﾒｯｾｰｼﾞ表示
		call asDisplayMsg(99)
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		'ﾒｯｾｰｼﾞ表示
		call asDisplayMsg(5)
	end if

	'データベース接続解除
	call cfCloseDatabase
End sub
%>

<%
Sub asTourokuHTML()
'************************************************************************
'*  関数名　　: Sub asTourokuHTML() 
'*  版数　　　: 001
'*  機能概要　: データ登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/03/06 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim apstrTemp		'検索結果格納変数
	Dim apintRecCont	'更新レコード件数

on error resume next
	
	'データベース接続
	call cfConnectDatabase
	
	'データ重複チェック
	xStr ="SELECT ｵﾌﾞｼﾞｪｸﾄ名 FROM MANAGE_ｵﾌﾞｼﾞｪｸﾄ "
	xStr = xStr & "WHERE ｵﾌﾞｼﾞｪｸﾄ区分 = '" & agstrObjectKbn & "' "
	xStr = xStr & "AND ｵﾌﾞｼﾞｪｸﾄ名 = '" & agstrObjectNm & "'"
	objRS.Open xStr,objConn
%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = MA_MASTER_STYLESHEET %>">
	</head>
<%	
	
	if objRS.EOF=false then
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<center><font color="red" size="4">
					<strong>オブジェクト「<% = agstrObjectKbn %>：<% = agstrObjectNm %>」は登録済みです</strong></font>
				<p>
			<form action="meisai.asp" method="post" target="fraMeisai">
				<input type="hidden" name="hidPhase" value="3">
				<input type="hidden" name="hidObjectKbn" value="<% = agstrObjectKbn %>">
				<input type="hidden" name="hidObjectNm" value="<% = agstrObjectNm %>">
				<input type="hidden" name="hidBunruiId" value="<% = agstrBunruiId %>">
				<input type="hidden" name="hidBiko" value="<% = agstrBiko %>">
				<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></form></center></td></tr>
			</table>
		</body>
		</html>
		<%
		'データベース接続解除
		call cfCloseDatabase
		exit sub
	end if
	
	objRS.Close
	
	'データ登録
	xStr = "INSERT INTO MANAGE_ｵﾌﾞｼﾞｪｸﾄ ("
	xStr = xStr & "ｵﾌﾞｼﾞｪｸﾄ区分,ｵﾌﾞｼﾞｪｸﾄ名,分類ID,備考,更新日付"
	xStr = xStr & ") VALUES ("
	xStr = xStr & "'" & agstrObjectKbn & "',"
	xStr = xStr & "'" & agstrObjectNm & "',"
	xStr = xStr & "'" & agstrBunruiId & "',"
	xStr = xStr & "'" & agstrBiko & "',"
	xStr = xStr & "'" & cfSetDateTime() & "')"

	objConn.EXECUTE xStr,apintRecCont
	'HTML作成
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(4)
	end if	
	'データベース接続解除
	call cfCloseDatabase
	
End sub
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/03/06 Ver 001 版数を001とする  by toho大森
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 4
		apstrMsg = "登録が終了しました"
	case 5
		apstrMsg = "削除が終了しました"
	case 6
		apstrMsg = "更新が終了しました"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select	
	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = MA_MASTER_STYLESHEET %>">
	</head>
	
	<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong><%=apstrMsg%></strong></font>
				</center></td></tr>
		</table>
	</body>
	
	</html>
	<% 

End sub
%>

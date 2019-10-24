<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: メイン画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/12/17 Ver 1.0.0 版数を001とする  by 田代
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
const NAME_MAXLENGTH=20
%>
<!--#INCLUDE FILE="../../common/include.asp"-->


<%
	'ﾌｨｰﾙﾄﾞ用変数
	Dim aglngHaikiRiyuuCd		'廃棄理由コード
	Dim agstrHaikiRiyuuNm		'廃棄理由名称
	Dim agintPhase			    'ﾌｪｰｽﾞ
	Dim aglngHaikiKbn	        '廃棄区分
	Dim agstrHaikiKbnNm		    '廃棄区分名称

	'メイン
	call asMain
	
sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'ﾌｨｰﾙﾄﾞ設定
	aglngHaikiKbn = Request("hidHaikiKbn")          '廃棄区分
	if aglngHaikiKbn = "" then
		aglngHaikiKbn="0"
	end if
	
	'廃棄区分を表示
	if Request("hidHaikiKbn")="0" then
		agstrHaikiKbnNm = "メニュー"
	else
		agstrHaikiKbnNm = "食材"
	end if 

	aglngHaikiRiyuuCd = Request("hidHaikiRiyuuCd")		'廃棄理由コード
	agstrHaikiRiyuuNm = Request("hidHaikiRiyuuNm")		'廃棄理由名称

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

Sub asHTML_HEADDER()
'************************************************************************
'*  関数名　　: asHTML_HEADDER
'*  版数　　　: 001
'*  機能概要　: HTML文(ﾍｯﾀﾞｰ部)作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/17 Ver 1.0.0 版数を001とする  by 田代
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//更新データチェック
function afChkKakunin()
{
	//廃棄理由名称ブランクチェック
	<% csIsBlank "document.frmKakunin.hidHaikiRiyuuNm","廃棄理由名称" %>
	//廃棄理由名称文字数チェック
	<% csChkLength "document.frmKakunin.hidHaikiRiyuuNm",NAME_MAXLENGTH %>
	return true;
}
//新規登録＆複写登録データチェック
function afChkShinki()
{
	//廃棄理由CDブランクチェック
	if (csFuncIsBlank(document.frmKakunin.hidHaikiRiyuuCd,"廃棄理由コード")==false){return false;}
	//廃棄理由CDを全角から半角へ変換
	if (csFuncToHankaku(document.frmKakunin.hidHaikiRiyuuCd)==false){return false;}
	//廃棄理由CD数値チェック
	<% csIsCode "document.frmKakunin.hidHaikiRiyuuCd" %>
	//廃棄理由名ブランクチェック,廃棄理由名文字数チェック
	if (afChkKakunin()==false){return false};
	return true;
}
<% call csFuncIsBlank %>
<% call csFuncToHankaku %>
<% call csFuncIsNumeric2 %>
//-->
</script>
<%
end sub

Sub asGetMeisai()
'************************************************************************
'*  関数名　　: asGetMeisai() 
'*  版数　　　: 001
'*  機能概要　: 明細データの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/17 Ver 1.0.0 版数を001とする  by 田代
'************************************************************************
	
	'データベース接続
	call cfConnectDatabase

	'SQL文作成
	xStr = "SELECT 廃棄区分,廃棄理由CD,廃棄理由名称 FROM M_廃棄理由"
	xStr = xStr & " WHERE 廃棄区分 = " & aglngHaikiKbn 
	xStr = xStr & " AND 廃棄理由CD = " & aglngHaikiRiyuuCd
	xStr = xStr & " AND 企業CD = " & Session("wk_ComCD")
	objRS.Open xStr,objConn
	
	if objRS.EOF then
	'データがすでに削除されている時の処理
	%>
		<html>
		<head>
		<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
		<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
		<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
		</head>
	
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<center>
					<font color="red"><strong>廃棄理由コード「<% = aglngHaikiRiyuuCd %>」は、他のユーザにより<br>
					データが削除されています</strong></font></center></td></tr>
			</table>
		</body>
		</html>
	<%
	else
		agstrHaikiRiyuuNm = objRS("廃棄理由名称")		'廃棄理由名称
		call asMeisaiHTML
	end if
	
	call cfCloseDatabase
end sub

Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/17 Ver 1.0.0 版数を001とする  by 田代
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
	<body OnLoad="frmKakunin.hidHaikiRiyuuNm.focus();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">			
			<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table WIDTH="405px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">廃棄区分</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>"><LABEL><% = agstrHaikiKbnNm %></LABEL>
			            <input type="hidden" name=hidHaikiKbn value="<% = Request("hidHaikiKbn") %>"></td></tr>
				<tr>
					<td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">廃棄理由コード</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = aglngHaikiRiyuuCd %>
						<input type="hidden" name="hidHaikiRiyuuCd" value="<% = aglngHaikiRiyuuCd %>"></td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">廃棄理由名称</font></td>
					<td noWrap width="305px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidHaikiRiyuuNm" value="<% = agstrHaikiRiyuuNm %>" style="HEIGHT: 21px; WIDTH: 260px" maxlength="30">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>  
				</table>
				<p>
				<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
				<tr>
					<td>
						<input type="button" value="更新" name="txt" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=9;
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

Sub asShinkiHTML()
'************************************************************************
'*  関数名　　: Sub asShinkiHTML() 
'*  版数　　　: 001
'*  機能概要　: 新規・複写登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/17 Ver 1.0.0 版数を001とする  by 田代
'************************************************************************
'HTML作成
	call asHTML_HEADDER
%>
	<body OnLoad="frmKakunin.hidHaikiRiyuuCd.focus();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">			
			<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table WIDTH="405px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">廃棄区分</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<SELECT name="hidHaikiKbn" style="HEIGHT: 22px;WIDTH: 75px;">
							<OPTION value="0" <%if aglngHaikiKbn="0" then %>SELECTED<%end if%>>メニュー</OPTION>
							<OPTION value="1" <%if aglngHaikiKbn="1" then %>SELECTED<%end if%>>食材</OPTION>
						</SELECT></td></tr>
				<tr>
					<td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">廃棄理由コード</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input maxlength="2" type="text" name="hidHaikiRiyuuCd" style="HEIGHT: 21px; WIDTH: 28px;text-align:right" value="<% = aglngHaikiRiyuuCd %>">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">廃棄理由名称</font></td>
					<td noWrap width="305px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidHaikiRiyuuNm" value="<% = agstrHaikiRiyuuNm %>" style="HEIGHT: 21px; WIDTH: 260px" maxlength="50">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>   
				</table>
				<p>
				<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
				<tr align="center">
					<td>
						<input type="button" value="登録" name="txt" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=9;
								 if (afChkShinki()){frmKakunin.hidPhase.value=8;frmKakunin.submit();}" id="button1" name="button1"></td>
					<td>
						<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></td></tr>
				</table>
			</form></td></tr>
		</table>
	</body>
	</html>

<%
End sub

Sub asKoushinHTML()
'************************************************************************
'*  関数名　　: Sub asKoushinHTML() 
'*  版数　　　: 001
'*  機能概要　: データ更新時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/17 Ver 1.0.0 版数を001とする  by 田代
'************************************************************************
	Dim apintRecCont	'更新レコード件数
    Dim xTemp
	
on error resume next

	'データベース接続
	call cfConnectDatabase
	
	'企業マスタ内データ存在チェック
	xStr ="SELECT 企業CD FROM M_企業 WHERE 企業CD = " & Session("wk_ComCD") 
	if cfGetSearchData(xStr,xTemp,false) <> SQL_SUCCESS then
		call asDisplayMsg(7)
		exit sub
	end if

	xStr ="SELECT 廃棄区分,廃棄理由CD,廃棄理由名称 FROM M_廃棄理由"
	xStr = xStr & " WHERE 廃棄区分 = " & aglngHaikiKbn
	xStr = xStr & " AND 廃棄理由CD = " & aglngHaikiRiyuuCd
	xStr = xStr & " AND 企業CD = " & Session("wk_ComCD")	
	objRS.Open xStr,objConn,3,3
%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
	</head>
<%	
	if objRS.EOF then
		'データがすでに削除されている時の処理
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<center><font color="red"><strong>廃棄理由コード「<% = aglngHaikiRiyuuCd %>」は、他のユーザにより<br>
			データが削除されています</strong></font></center></td></tr>
			</table>
		</body>
		</html>
		<%
	else
		'データ更新
		xStr = "UPDATE M_廃棄理由 SET "
		xStr = xStr & "廃棄理由名称 = '" & agstrHaikiRiyuuNm & "',"
		xStr = xStr & "ﾕｰｻﾞID = '" & Session("LogonID")  & "',"
		xStr = xStr & "更新日付 = '" & cfSetDatetime()  & "'"
		xStr = xStr & " WHERE 廃棄区分 = " & aglngHaikiKbn
		xStr = xStr & " AND 廃棄理由CD = " & aglngHaikiRiyuuCd	
		xStr = xStr & " AND 企業CD = " & Session("wk_ComCD")	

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

Sub asDelHTML()
'************************************************************************
'*  関数名　　: Sub asDelHTML() 
'*  版数　　　: 001
'*  機能概要　: データ削除時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/17 Ver 1.0.0 版数を001とする  by 田代
'************************************************************************
	Dim apintRecCont	'更新レコード件数

on error resume next
	'データベース接続
	call cfConnectDatabase
	
	xStr ="DELETE FROM M_廃棄理由 WHERE 企業CD = " & Session("wk_ComCD")	
	xStr = xStr & " AND 廃棄理由CD = " & aglngHaikiRiyuuCd
	xStr = xStr & " AND 廃棄区分 = " & aglngHaikiKbn
	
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

Sub asTourokuHTML()
'************************************************************************
'*  関数名　　: Sub asTourokuHTML() 
'*  版数　　　: 001
'*  機能概要　: データ登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/17 Ver 1.0.0 版数を001とする  by 田代
'************************************************************************
    Dim apintRecCont	'更新レコード件数
    Dim xTemp
    
on error resume next
	
	'データベース接続
	call cfConnectDatabase
	
	'企業マスタ内データ存在チェック
	xStr ="SELECT 企業CD FROM M_企業 WHERE 企業CD = " & Session("wk_ComCD") 
	if cfGetSearchData(xStr,xTemp,false) <> SQL_SUCCESS then
		call asDisplayMsg(7)
		exit sub
	end if

	'データ重複チェック
	xStr ="SELECT 廃棄理由CD FROM M_廃棄理由"
	xStr = xStr & " WHERE 廃棄区分 = " & aglngHaikiKbn
	xStr = xStr & " AND 廃棄理由CD = " & aglngHaikiRiyuuCd
	xStr = xStr & " AND 企業CD = " & Session("wk_ComCD")	
	objRS.Open xStr,objConn
%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
	</head>
<%	
	
	if objRS.EOF=false then
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<center><font color="red"><strong>廃棄理由コード「<% = aglngHaikiRiyuuCd %>」は登録済みです</strong></font>
				<p>
			<form action="meisai.asp" method="post" target="fraMeisai">
				<input type="hidden" name="hidPhase" value="3">
				<input type="hidden" name="hidHaikiKbn" value="<% = aglngHaikiKbn %>">
				<input type="hidden" name="hidHaikiRiyuuCd" value="<% = aglngHaikiRiyuuCd %>">
				<input type="hidden" name="hidHaikiRiyuuNm" value="<% = agstrHaikiRiyuuNm %>">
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
	xStr = "INSERT INTO M_廃棄理由 ("
	xStr = xStr & "企業CD,廃棄区分,廃棄理由CD,廃棄理由名称,ﾕｰｻﾞID,更新日付"
	xStr = xStr & ") VALUES ("
	xStr = xStr & Session("wk_ComCD") & ","
	xStr = xStr & aglngHaikiKbn & ","
	xStr = xStr & aglngHaikiRiyuuCd & ","
	xStr = xStr & "'" & agstrHaikiRiyuuNm & "',"
	xStr = xStr & "'" & Session("LogonID") & "',"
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

Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/17 Ver 1.0.0 版数を001とする  by 田代
'************************************************************************
    Dim apstrMsg

	select case apintMsgCd
	case 4
		apstrMsg = "登録が終了しました"
	case 5
		apstrMsg = "削除が終了しました"
	case 6
		apstrMsg = "更新が終了しました"
	case 7
		apstrMsg = "企業マスタが登録されていません"
	case 99
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select	
	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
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





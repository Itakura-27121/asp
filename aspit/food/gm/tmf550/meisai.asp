<%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: チケットマスタ明細表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/07/11 Ver 001 版数を001とする  by 山村
'************************************************************************
%>


<%
	'ﾌｨｰﾙﾄﾞ用変数
	Dim aglngKigyoCd		'企業コード
	Dim aglngTicketCd		'ﾁｹｯﾄコード
	Dim agstrTicketNm		'ﾁｹｯﾄ名称
	Dim agintTicketKbn		'ﾁｹｯﾄ区分
	
	Dim agblnResultFlg		'検索結果フラグ
	Dim agintPhase			'ﾌｪｰｽﾞ

	'メイン
	call asMain
	
sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'ﾌｨｰﾙﾄﾞ設定
	aglngKigyoCd = Session("WK_ComCD")			'企業コード
	aglngTicketCd = Request("txtTicketCd")		'ﾁｹｯﾄコード
	agstrTicketNm = Request("txtTicketNm")		'ﾁｹｯﾄ名称
	agintTicketKbn = Request("selTicketKbn")	'ﾁｹｯﾄ区分
	'ﾌｪｰｽﾞ設定
	agintPhase = Request("hidPhase")
	
	select Case agintPhase
	Case 0
	'明細表示
		call asGetMeisai
	Case 1
	'更新キャンセル時表示
		call asMeisaiHTML
	Case 2,3,4
	'新規登録,登録ｷｬﾝｾﾙ,複写登録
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
'*  更新履歴　: 2001/07/11 Ver 001 版数を001とする  by 山村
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

<%
	call csFuncIsBlank
	call csFuncIsCode
	call csFuncIsNumeric
	call csFuncToHankaku
	call csFuncChkLength
	call csFuncChkSQL
	call csFuncChkZenkaku
%>
//コードチェック
function afChkCode(apCtlNm,agstrMsg,aglngKeta,apblnBlk,apNum)
{
	if (apblnBlk==null || apblnBlk==true){
		if (csFuncIsBlank(apCtlNm,agstrMsg)==false){return false};}		//ブランクチェック
	if (csFuncToHankaku(apCtlNm)==false){return false};					//全角⇒半角
	if (csFuncIsCode(apCtlNm,apNum)==false){return false};				//コードチェック
	if (csFuncChkLength(apCtlNm,aglngKeta)==false){return false};		//桁数チェック
}
//文字チェック
function afChkStrBlk(apCtlNm,agstrMsg,aglngKeta,apblnBlk,apblnNum,apblnZen)
{
	if (apblnNum==true){csFuncToHankaku(apCtlNm);};						//全角⇒半角
	csFuncChkSQL(apCtlNm);												//シングルクォーテーション削除
	if (apblnBlk==null || apblnBlk==true){
		if (csFuncIsBlank(apCtlNm,agstrMsg)==false){return false};}		//ブランクチェック
	if (csFuncChkLength(apCtlNm,aglngKeta)==false){return false};		//桁数チェック
	if (apblnZen==true){
		if (csFuncChkZenkaku(apCtlNm)==false){return false};			//全角チェック
		}
}
//更新データチェック
function afChkKakunin()
{
	if (afChkStrBlk(frmKakunin.txtTicketNm,'チケット名称',20,true)==false){return false};
	return true;
}
//新規登録＆複写登録データチェック
function afChkShinki()
{
	//ﾁｹｯﾄCDチェック
	if (afChkCode(frmKakunin.txtTicketCd,'チケットコード',4,true,1)==false){return false;}
	if (afChkKakunin()==false){return false;}
	return true;	
}
//名称ｾｯﾄ
function afSetName()
{
	//ﾁｹｯﾄ区分の取得
	document.frmKakunin.hidTicketKbnNm.value = document.frmKakunin.selTicketKbn[document.frmKakunin.selTicketKbn.selectedIndex].text;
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
'*  更新履歴　: 2001/07/11 Ver 001 版数を001とする  by 山村
'************************************************************************
	
	'データベース接続
	if cfConnectDatabase=false then
		call asDisMsg(99)
		exit sub
	end if

	'SQL文作成
	xStr ="SELECT ﾁｹｯﾄCD,名称,ﾁｹｯﾄ区分 FROM M_売上ﾁｹｯﾄ WHERE 企業CD = " & aglngKigyoCd & " AND ﾁｹｯﾄCD = " & aglngTicketCd
	objRS.Open xStr,objConn
	
	if objRS.EOF then
	'データがすでに削除されている時の処理
		call asDispMsg(4)
	else
		agstrTicketNm = objRS("名称")		'ﾁｹｯﾄ名称
		agintTicketKbn = objRS("ﾁｹｯﾄ区分")	'ﾁｹｯﾄ区分
		call asMeisaiHTML
	end if
	'データベース接続解除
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
'*  更新履歴　: 2001/07/11 Ver 001 版数を001とする  by 山村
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
	<body OnLoad="frmKakunin.txtTicketNm.focus();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">			
			<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table WIDTH="385px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
				    <td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">チケットコード</font></td>
				    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = aglngTicketCd %>
						<input type="hidden" name="txtTicketCd" value="<% = aglngTicketCd %>"></td></tr>
				<%
					call asCommonHTML	'共通HTML
				%>
				</table>
				<p>
				<table align="center" border="0" cellPadding="0" cellSpacing="2" width="440px">
				<tr>
					<td>
						<input type="button" value="更新" name="btnUpd" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=9;
								 if (afChkKakunin()){afSetName();frmKakunin.hidPhase.value=9;frmKakunin.submit();}" id="button1" name="button1"></td>
					<td>
						<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></td>
					<td>
						<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 110px" onclick="afSetName();frmKakunin.hidPhase.value=7;frmKakunin.submit();" id="button2" name="button2" <% = apstrEnable %>></td>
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
'*  更新履歴　: 2001/07/11 Ver 001 版数を001とする  by 山村
'************************************************************************
'HTML作成
	
	call asHTML_HEADDER
%>
	<body OnLoad="frmKakunin.txtTicketCd.focus();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">			
			<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table WIDTH="385px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
				    <td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">チケットコード</font></td>
				    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input type="text" name="txtTicketCd" value="<% = aglngTicketCd %>" style="HEIGHT: 22px; WIDTH: 50px; text-align:right" maxlength="4">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
				<%
					call asCommonHTML	'共通HTML
				%>
				</table>
				<p>
				<table align="center" border="0" cellpadding="0" cellspacing="2" width="340px">
				  <td nowrap align="center">
					<input type="button" value="登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="afSetName();frmKakunin.hidPhase.value=8;
							 if (afChkShinki()){afSetName();frmKakunin.submit();}" id="button1" name="btnTouroku"></td>
				  <td nowrap align="center"><input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resInput"></td>
				</table>
				<input type="hidden" name="hidGinkoNm"></form></td></tr>
		</table>		
	</body>
	</html>

<%
End sub
%>

<%
Sub asCommonHTML()
'************************************************************************
'*  関数名　　: asCommonHTML() 
'*  版数　　　: 001
'*  機能概要　: 共通部HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/11 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
				<tr>
				    <td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">チケット名称</font></td>
				    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="txtTicketNm" value="<% = agstrTicketNm %>" style="HEIGHT: 22px; WIDTH: 200px" maxlength="20">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>    				
				<tr>
				    <td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">チケット区分</font></td>
				    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select name="selTicketKbn" size="1">
				<%	select case agintTicketKbn
					case "1"
				%>			<option value="0" >金券</option>				
							<option value="1" selected>ｸｰﾎﾟﾝ(釣銭なし)</option>	
							<option value="2" >ｸｰﾎﾟﾝ(釣銭あり)</option>
							<option value="3" >値引・割引券</option>	<%
					case "2"
				%>			<option value="0" >金券</option>	
							<option value="1" >ｸｰﾎﾟﾝ(釣銭なし)</option>			
							<option value="2" selected>ｸｰﾎﾟﾝ(釣銭あり)</option>	
							<option value="3" >値引・割引券</option>	<%
					case "3"
				%>			<option value="0" >金券</option>	
							<option value="1" >ｸｰﾎﾟﾝ(釣銭なし)</option>			
							<option value="2" >ｸｰﾎﾟﾝ(釣銭あり)</option>	
							<option value="3" selected>値引・割引券</option>	<%
					case else
				%>			<option value="0" selected>金券</option>	
							<option value="1" >ｸｰﾎﾟﾝ(釣銭なし)</option>			
							<option value="2" >ｸｰﾎﾟﾝ(釣銭あり)</option>	
							<option value="3" >値引・割引券</option>	<%
					end select											
				%>
						<input type="hidden" name="hidTicketKbnNm"></td></tr>
						    				
<%
end sub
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
'*  更新履歴　: 2001/07/11 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apintRecCont	'更新レコード件数
Dim apstrTemp		'検索結果格納変数
Dim aplngTemp		'検索結果

on error resume next
	'M_企業存在チェック
	xStr ="SELECT 企業CD FROM M_企業 WHERE 企業CD = " & aglngKigyoCd 
	aplngTemp = cfGetSearchData(xStr,apstrTemp,true) 
	select case aplngTemp
	case SQL_DATA_NONE,SQL_DATA_DEL
		call asDispMsg(6)
		exit sub
	case SQL_NG
		call asDispMsg(99)
		exit sub
	end select
	
	xStr ="SELECT ﾁｹｯﾄCD FROM M_売上ﾁｹｯﾄ"
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND ﾁｹｯﾄCD = " & aglngTicketCd
	aplngTemp = cfGetSearchData(xStr,apstrTemp,true) 
	select case aplngTemp
	case SQL_DATA_NONE,SQL_DATA_DEL
		call asDispMsg(4)
		exit sub
	case SQL_NG
		call asDispMsg(99)
		exit sub
	end select
%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
	</head>
<%

	'データベース接続
	if cfConnectDatabase=false then
		call asDisMsg(99)
		exit sub
	end if
	
	xStr = "UPDATE M_売上ﾁｹｯﾄ SET "
	xStr = xStr & "名称 = '" & agstrTicketNm & "',"
	xStr = xStr & "ﾁｹｯﾄ区分 = " & agintTicketKbn  & ","
	xStr = xStr & "ﾕｰｻﾞID = '" & Session("LogonID")  & "',"
	xStr = xStr & "更新日付 = '" & cfSetDatetime()  & "'"
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND ﾁｹｯﾄCD = " & aglngTicketCd

	objConn.EXECUTE xStr,apintRecCont
	'HTML作成
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDispMsg(99)
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDispMsg(3)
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
'*  更新履歴　: 2001/07/11 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apintRecCont	'更新レコード件数

on error resume next	

	'データベース接続
	if cfConnectDatabase=false then
		call asDisMsg(99)
		exit sub
	end if
	
	xStr ="DELETE FROM M_売上ﾁｹｯﾄ WHERE 企業CD = " & aglngKigyoCd & " AND ﾁｹｯﾄCD = " & aglngTicketCd
	
	objConn.execute xStr,apintRecCont
	if err<>0 then
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		'ﾒｯｾｰｼﾞ表示
		call asDispMsg(99)
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		'ﾒｯｾｰｼﾞ表示
		call asDispMsg(2)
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
'*  更新履歴　: 2001/07/11 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrTemp		'検索結果格納変数
Dim aplngTemp		'検索結果
Dim apintRecCont	'更新レコード件数

on error resume next

	'M_企業存在チェック
	xStr ="SELECT 企業CD FROM M_企業 WHERE 企業CD = " & aglngKigyoCd 
	aplngTemp = cfGetSearchData(xStr,apstrTemp,true) 
	select case aplngTemp
	case SQL_DATA_NONE,SQL_DATA_DEL
		call asDispMsg(6)
		exit sub
	case SQL_NG
		call asDispMsg(99)
		exit sub
	end select

	'データ重複チェック
	xStr ="SELECT ﾁｹｯﾄCD FROM M_売上ﾁｹｯﾄ"
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND ﾁｹｯﾄCD = " & aglngTicketCd
	aplngTemp = cfGetSearchData(xStr,apstrTemp,true) 
	select case aplngTemp
	case SQL_SUCCESS
		call asDispMsg(5)
		exit sub
	case SQL_NG
		call asDispMsg(99)
		exit sub
	end select
	
	
%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
	</head>
<%	
	'データベース接続
	if cfConnectDatabase=false then
		call asDisMsg(99)
		exit sub
	end if
	
	'データ登録
	xStr = "INSERT INTO M_売上ﾁｹｯﾄ ("
	xStr = xStr & "企業CD,ﾁｹｯﾄCD,名称,ﾁｹｯﾄ区分,ﾕｰｻﾞID,更新日付"
	xStr = xStr & ") VALUES ("
	xStr = xStr & aglngKigyoCd & ","
	xStr = xStr & aglngTicketCd & ","
	xStr = xStr & "'" & agstrTicketNm & "',"
	xStr = xStr & agintTicketKbn & ","
	xStr = xStr & "'" & Session("LogonID") & "',"
	xStr = xStr & "'" & cfSetDateTime() & "')"

	objConn.EXECUTE xStr,apintRecCont
	'HTML作成
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDispMsg(99)
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDispMsg(1)
	end if	
	'データベース接続解除
	call cfCloseDatabase
	
End sub
%>

<%
Sub asDispMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDispMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/11 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "登録が終了しました"
	case 2
		apstrMsg = "削除が終了しました"
	case 3
		apstrMsg = "更新が終了しました"
	case 4
		apstrMsg = "チケットコード「" & aglngTicketCd & "」は、他のユーザによりデータが削除されています"
	case 5
		apstrMsg = "チケットコード「" & aglngTicketCd & "」はすでに登録済みです"
	case 6
		apstrMsg = "企業コード「" & aglngKigyoCd & "」は、他のユーザによりデータが削除されています"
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
<%
	if apintMsgCd=5 then
%>
				<form action="meisai.asp" method="post" target="fraMeisai" id="form1" name="form1">
					<input type="hidden" name="hidPhase" value="3">
					<input type="hidden" name="txtTicketCd" value="<% = aglngTicketCd %>">
					<input type="hidden" name="txtTicketNm" value="<% = agstrTicketNm %>">
					<input type="hidden" name="selTicketKbn" value="<% = agintTicketKbn %>">
					<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></form>
<%
	end if
%>
		</table>
	</body>
	
	</html>
	<% 

End sub
%>






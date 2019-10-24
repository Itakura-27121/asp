<%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 発注分類管理マスタ明細表示
'*  備考　　　　　:
'*  更新履歴　　　: 2005/12/15 Ver 001 版数を001とする  by toho大森
'************************************************************************
%>


<%
	'ﾌｨｰﾙﾄﾞ用変数
	Dim aglngKigyoCd		'企業コード
	Dim aglngJouiCd			'発注分類コード
	Dim aglngJouiNm			'発注分類名称
	
	Dim agblnResultFlg		'検索結果フラグ
	Dim agintPhase			'ﾌｪｰｽﾞ

	'メイン
	call asMain
	
sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'ﾌｨｰﾙﾄﾞ設定
	aglngKigyoCd = Session("WK_ComCD")			'企業コード
	aglngJouiCd = Request("txtJouiCd")			'発注分類コード
	aglngJouiNm = Request("txtJouiNm")			'発注分類名称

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
	if (afChkStrBlk(frmKakunin.txtJouiNm,'発注分類名称',20,true)==false){return false};
	return true;
}
//新規登録＆複写登録データチェック
function afChkShinki()
{
	//ﾁｹｯﾄCDチェック
	if (afChkCode(frmKakunin.txtJouiCd,'発注分類コード',4,true,1)==false){return false;}
	if (afChkKakunin()==false){return false;}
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
'*  更新履歴　: 2001/07/11 Ver 001 版数を001とする  by 山村
'*  更新履歴  : Rev 12.7.23 店舗の更新制御（削除のみ許可）をできる機能追加対応  by tamura
'************************************************************************
	
	on error resume next
	
	'データベース接続
	if cfConnectDatabase=false then
		call asDisMsg(99)
		exit sub
	end if

	'SQL文作成
	xStr ="SELECT 発注分類CD,発注分類名称 FROM M_発注分類管理 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " AND 発注分類CD = " & aglngJouiCd
	objRS.Open xStr,objConn
	
	if err<>0 then
		call csOutputLogTxt(Err.Number, "asGetMeisai(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfc40")
		call asDispMsg(99)
		call cfCloseDatabase
		exit sub
	end if
	if objRS.EOF then
	'データがすでに削除されている時の処理
		call asDispMsg(4)
	else
		aglngJouiNm = objRS("発注分類名称")		'発注分類名称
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
Dim xIdx
	
	if cstr(Session("ComType"))=CON_ASPIT then
		apstrEnable=""
	else
		apstrEnable="disabled"
	end if
	
	'HTML作成
	call asHTML_HEADDER
%>
	<body OnLoad="frmKakunin.txtJouiNm.focus();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">			
			<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table WIDTH="385px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
				    <td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">発注分類コード</font></td>
				    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = aglngJouiCd %>
						<input type="hidden" name="txtJouiCd" value="<% = aglngJouiCd %>"></td></tr>
				<%
					call asCommonHTML	'共通HTML
				%>
				</table>
				<table align="center" border="0" cellPadding="1" cellSpacing="2" width="380px">
				<tr>
					<td>
						<input type="button" value="更新" name="btnUpd" style="HEIGHT: 25px; WIDTH: 95px"
						 onclick="frmKakunin.hidPhase.value=9;
								 if (afChkKakunin()){frmKakunin.hidPhase.value=9;frmKakunin.submit();}"
						 id="button1" name="button1"></td>
					<td>
						<input type="reset" value="入力ﾘｾｯﾄ" style="HEIGHT: 25px; WIDTH: 95px" id="reset1" name="reset1"></td>
					<td>
						<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 95px"
						 onclick="frmKakunin.hidPhase.value=7;frmKakunin.submit();"
						 id="button2" name="button2" <% = apstrEnable %>></td>
					<td align="center">
						<input type="button" value="複写登録" style="HEIGHT: 25px; WIDTH: 95px"
						 onclick="frmKakunin.action='meisai.asp';frmKakunin.hidPhase.value=4;frmKakunin.submit();"
						 id="button3" name="btnCopyAdd"></td>
				</tr>
				</table></form>

				<form action="meisai2.asp" method="post" name="frmmeisai2" target="fraMeisai2" onsubmit="return false">
				<input type="hidden" name="hidShiboriKb">
				<input type="hidden" name="txtHBunruiCd" value="<% = aglngJouiCd %>">
				<input type="hidden" name="txtHBunruiNm" value="<% = aglngJouiNm %>">
				<table align="center" border="1" cellPadding="1" cellSpacing="1" width="380px">
				<tr>
					<td NOWRAP WIDTH="20%" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">表示件数</font></td>
					<td NOWRAP WIDTH="25%" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" id="HyoujiKensuList" name="selKensu" style="WIDTH:45px">
						<%	
						for xIdx=5 to 25 step 5
						%>
							<option value="<%=xIdx%>"><%=xIdx%></option>
						<%
						next
						%>
							<option value="50">50</option>
							<option value="100" selected>100</option>
						</select>件</td>	
					<td  WIDTH="20%" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">条件</font></td>
					<td  bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input type="radio" value="0" name="rdoHbunruiKb" checked>業態
						<input type="radio" value="1" name="rdoHbunruiKb">店舗</td></tr>
				</table>
				<table align="center" border="0" cellPadding="1" cellSpacing="2" width="380px">
				<tr>
					<td align="center">
						<input type="button" value="全件" name="btnAll" style="HEIGHT: 25px; WIDTH: 80px"
						 onclick="frmmeisai2.hidShiboriKb.value=0;frmmeisai2.submit();"
						 id="button4" name="button4">
						<input type="button" value="登録済み" name="btnHit" style="HEIGHT: 25px; WIDTH: 80px"
						 onclick="frmmeisai2.hidShiboriKb.value=1;frmmeisai2.submit();"
						 id="button5" name="button5">
						<input type="button" value="未登録" name="btnUnHit" style="HEIGHT: 25px; WIDTH: 80px"
						 onclick="frmmeisai2.hidShiboriKb.value=2;frmmeisai2.submit();"
						 id="button6" name="button6"></td>
				</tr>
				</table></form>
			</td></tr>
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
	<body OnLoad="frmKakunin.txtJouiCd.focus();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">			
			<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table WIDTH="385px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
				    <td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">発注分類コード</font></td>
				    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input type="text" name="txtJouiCd" value="<% = aglngJouiCd %>" style="HEIGHT: 22px; WIDTH: 50px; text-align:right" maxlength="4">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
				<%
					call asCommonHTML	'共通HTML
				%>
				</table>
				<p>
				<table align="center" border="0" cellpadding="0" cellspacing="2" width="340px">
				  <td nowrap align="center">
					<input type="button" value="登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=8;
							 if (afChkShinki()){frmKakunin.submit();}" id="button1" name="btnTouroku"></td>
				  <td nowrap align="center"><input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resInput"></td>
				</table>
				</form></td></tr>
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
				    <td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">発注分類名称</font></td>
				    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="txtJouiNm" value="<% = aglngJouiNm %>" style="HEIGHT: 22px; WIDTH: 200px" maxlength="20">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>    				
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
'*  更新履歴  : Rev 12.7.23 店舗の更新制御（削除のみ許可）をできる機能追加対応  by tamura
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
		call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfc40")
		call asDispMsg(99)
		exit sub
	end select
	
	xStr ="SELECT 発注分類CD FROM M_発注分類管理"
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 発注分類CD = " & aglngJouiCd
	aplngTemp = cfGetSearchData(xStr,apstrTemp,true) 
	select case aplngTemp
	case SQL_DATA_NONE,SQL_DATA_DEL
		call asDispMsg(4)
		exit sub
	case SQL_NG
		call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfc40")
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
	
	xStr = "UPDATE M_発注分類管理 SET "
	xStr = xStr & "発注分類名称 = '" & aglngJouiNm & "',"
	xStr = xStr & "ﾕｰｻﾞID = '" & Session("LogonID")  & "',"
	xStr = xStr & "更新日付 = '" & cfSetDatetime()  & "'"
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 発注分類CD = " & aglngJouiCd

	objConn.EXECUTE xStr,apintRecCont
	'HTML作成
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfc40")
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
'*  更新履歴  : Rev 12.7.23 店舗の更新制御（削除のみ許可）をできる機能追加対応  by tamura
'************************************************************************
Dim apintRecCont	'更新レコード件数

on error resume next	

	'データベース接続
	if cfConnectDatabase=false then
		call asDisMsg(99)
		exit sub
	end if
	
	xStr ="DELETE FROM M_発注分類管理 WHERE 企業CD = " & aglngKigyoCd & " AND 発注分類CD = " & aglngJouiCd
	
	objConn.execute xStr,apintRecCont
	if err<>0 then
		call csOutputLogTxt(Err.Number, "asDelHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfc40")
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
'*  更新履歴  : Rev 12.7.23 店舗の更新制御（削除のみ許可）をできる機能追加対応  by tamura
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
		call csOutputLogTxt(Err.Number, "asTourokuHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfc40")
		call asDispMsg(99)
		exit sub
	end select

	'データ重複チェック
	xStr ="SELECT 発注分類CD FROM M_発注分類管理"
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 発注分類CD = " & aglngJouiCd
	aplngTemp = cfGetSearchData(xStr,apstrTemp,true) 
	select case aplngTemp
	case SQL_SUCCESS
		call asDispMsg(5)
		exit sub
	case SQL_NG
		call csOutputLogTxt(Err.Number, "asTourokuHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfc40")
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
	xStr = "INSERT INTO M_発注分類管理 ("
	xStr = xStr & "企業CD,発注分類CD,発注分類名称,ﾕｰｻﾞID,更新日付"
	xStr = xStr & ") VALUES ("
	xStr = xStr & aglngKigyoCd & ","
	xStr = xStr & aglngJouiCd & ","
	xStr = xStr & "'" & aglngJouiNm & "',"
	xStr = xStr & "'" & Session("LogonID") & "',"
	xStr = xStr & "'" & cfSetDateTime() & "')"

	objConn.EXECUTE xStr,apintRecCont
	'HTML作成
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call csOutputLogTxt(Err.Number, "asTourokuHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfc40")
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
		apstrMsg = "発注分類管理コード「" & aglngJouiCd & "」は、他のユーザによりデータが削除されています"
	case 5
		apstrMsg = "発注分類管理コード「" & aglngJouiCd & "」はすでに登録済みです"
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
					<input type="hidden" name="txtJouiCd" value="<% = aglngJouiCd %>">
					<input type="hidden" name="txtJouiNm" value="<% = aglngJouiNm %>">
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






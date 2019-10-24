<%@ Language=VBScript %>
<% Option Explicit %>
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
'*  機能概要　　　: メニュー部門マスタの明細表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/12/20 Ver 001 版数を001とする  by 大谷
'*				  : 2008/04/02 Rev 8.4.2 登録データがないときにエラーとなるバグ修正 by M.Iiduka
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るﾎﾞﾀﾝの無効化
history.forward(); 

//更新データチェック
function ChkKakunin()
{
	//ﾒﾆｭｰ部門名称ブランクチェック
	<% csIsBlank "document.frmKakunin.hidBumonNm","ﾒﾆｭｰ部門名称" %>
	//ﾒﾆｭｰ部門名称文字数チェック
	<% csChkLength "document.frmKakunin.hidBumonNm",NAME_MAXLENGTH %>
	return true;
}
//新規登録＆複写登録データチェック
function ChkShinki()
{
	//ﾒﾆｭｰ部門CDブランクチェック
	<% csIsBlank "document.frmKakunin.txtBumonCd","ﾒﾆｭｰ部門ｺｰﾄﾞ" %>
	//ﾒﾆｭｰ部門CDを全角から半角へ変換
	<% csToHankaku "document.frmKakunin.txtBumonCd" %>
	//ﾒﾆｭｰ部門CD数値チェック
	<% csIsCode "document.frmKakunin.txtBumonCd" %>
	if (ChkKakunin()==false){return false}
	//ﾒﾆｭｰ部門CDブランクチェック
	<% csIsBlank "document.frmKakunin.selGroupCd","ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称" %>
	
	frmKakunin.selKigyoNm.value=frmKakunin.selKigyoCd[frmKakunin.selKigyoCd.selectedIndex].text;
	return true;
}
//-->
</script>
<%

Const NAME_MAXLENGTH = "30"		

'ﾌｨｰﾙﾄﾞ用変数
Dim aglngKigyoCd		'企業コード
Dim agstrKigyoNm		'企業名称
Dim agintTenpoCd		'店舗CD
Dim agintBumonCd		'ﾒﾆｭｰ部門CD
Dim agstrTenpoNm		'店舗名称
Dim agstrBumonNm		'ﾒﾆｭｰ部門名称
Dim agintGroupCd		'ﾒﾆｭｰｸﾞﾙｰﾌﾟCD
Dim agintGroupNm		'ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称
	
	'メイン
	call asMain
	
sub asMain()
'************************************************************************
'*  関数名　　: asMain
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/07/28 Ver 001 版数を001とする  by 山村
'************************************************************************
	
	'セッションチェック
	if not cfSessionChk then exit sub

	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if

	aglngKigyoCd = Request("selKigyoCd")		'企業コード
	agstrKigyoNm = Request("selKigyoNm")		'企業コード

	'ﾌｨｰﾙﾄﾞ用変数
	agintTenpoCd = Request("selTenpoCd")	'店舗CD
	agintBumonCd = Request("txtBumonCd")	'ﾒﾆｭｰ部門CD
	agstrTenpoNm = Request("hidTenpoNm")	'店舗名称
	agstrBumonNm = Request("hidBumonNm")	'ﾒﾆｭｰ部門名称
	agintGroupCd = Request("selGroupCd")	'ﾒﾆｭｰｸﾞﾙｰﾌﾟCD
	agintGroupNm = Request("hidGroupNm")	'ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称
	
	if agintTenpoCd="" then
		agintTenpoCd=0
		agintGroupCd=0
	end if
	
	select Case Request("hidPhase")
	Case 0
	'明細表示
		call asGetMeisai
	Case 1
	'更新キャンセル時表示
		call asMeisaiHTML
	Case 2,3,4
	'新規登録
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
	
	'データベース接続解除
	call cfCloseDatabase
	
end Sub
%>

<%
Sub asGetMeisai()
'************************************************************************
'*  関数名　　: asGetMeisai
'*  版数　　　: 001
'*  機能概要　: ﾌｨｰﾙﾄﾞデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/07/28 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xResult		'検索結果
Dim xTemp()		'検索結果格納配列
Dim xTmpCnt		'検索結果件数

on error resume next
	
	'M_店舗存在チェック
	xStr ="SELECT 店舗CD FROM M_店舗 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd
	xStr = xStr & " AND 店舗CD = " & agintTenpoCd
	
	'検索データの取得
	xResult = cfMkArraySearchData(xStr,xTmpCnt,xTemp,false)		
	select case xResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(1)
		exit sub
	case SQL_NG
	'Dbエラー時処理
		call asDisplayMsg(99)
		exit sub
	end select

	'SQL文作成
	xStr ="SELECT M_店舗.店舗CD,M_店舗.店舗名称,M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD"
	xStr = xStr & ",M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門名称,M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,企業略称"
	xStr = xStr & " FROM M_店舗ﾒﾆｭｰ部門,M_店舗,M_企業"
	xStr = xStr & " WHERE M_店舗ﾒﾆｭｰ部門.店舗CD = M_店舗.店舗CD"
	xStr = xStr & " AND M_店舗ﾒﾆｭｰ部門.企業CD = M_店舗.企業CD " 
	xStr = xStr & " AND M_店舗ﾒﾆｭｰ部門.企業CD = " & aglngKigyoCd 
	xStr = xStr & " AND M_店舗ﾒﾆｭｰ部門.店舗CD = " & agintTenpoCd 
	xStr = xStr & " AND M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD = " & agintBumonCd
	xStr = xStr & " AND M_店舗ﾒﾆｭｰ部門.企業CD = M_企業.企業CD"

	'検索データの取得
	xResult = cfMkArraySearchData(xStr,xTmpCnt,xTemp,false)		
	select case xResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(2)
		exit sub
	case SQL_NG
	'Dbエラー時処理
		call asDisplayMsg(99)
		exit sub
	end select

	agintTenpoCd = xTemp(0,0)	'店舗CD
	agstrTenpoNm = xTemp(1,0)	'店舗名称
	agintBumonCd = xTemp(2,0)	'ﾒﾆｭｰ部門CD
	agstrBumonNm = xTemp(3,0)	'ﾒﾆｭｰ部門名称
	agintGroupCd = xTemp(4,0)	'ﾒﾆｭｰｸﾞﾙｰﾌﾟCD
	agstrKigyoNm = xTemp(5,0)	'企業略称

	call asMeisaiHTML

end sub
%>
	
<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: asMeisaiHTML
'*  版数　　　: 001
'*  機能概要　: 明細表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/07/28 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xEnable		'ボタン制御変数
Dim xResult		'検索結果
Dim xTemp()		'検索結果格納配列
Dim xTmpCnt		'検索結果件数

	if cstr(Session("ComType"))=CON_ASPIT then
		xEnable=""
	else
		xEnable="disabled"
	end if	

	xStr = "SELECT M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.業態CD "
	xStr = xStr & "FROM M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ INNER JOIN M_店舗 "
	xStr = xStr & "ON	M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.企業CD = M_店舗.企業CD "
	xStr = xStr & "AND	M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.業態CD = M_店舗.業態CD "
	xStr = xStr & "WHERE M_店舗.企業CD = " & aglngKigyoCd & " "
	xStr = xStr & "AND	 M_店舗.店舗CD = " & agintTenpoCd & " "
	xStr = xStr & "ORDER BY M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"

	'検索データの取得
	xResult = cfMkArraySearchData(xStr,xTmpCnt,xTemp,false)	
	select case xResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(7)
		exit sub
	case SQL_NG
	'Dbエラー時処理
		call asDisplayMsg(99)
		exit sub
	end select

'HTML作成
%>
<body onLoad="frmKakunin.hidBumonNm.focus();">

	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
		<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
			<input type="hidden" name="hidPhase">
			<table WIDTH="380px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			<tr HEIGHT="25px">
				<td width="110px" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<font color="white">企業名称(R)</font></td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = agstrKigyoNm %>
					<input type="hidden" name="selKigyoNm" value="<% = agstrKigyoNm %>">
					<input type="hidden" name="selKigyoCd" value="<% = aglngKigyoCd %>"></td></tr>
			<tr HEIGHT="25px">
				<td bgcolor="<% = MASTER_TABLE_TITLE %>">
					<font color="white">店舗コード</font></td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = agintTenpoCd %>
					<input type="hidden" name="selTenpoCd" value="<% = agintTenpoCd %>"></td></tr>
			<tr HEIGHT="25px">
				<td width="110px" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<font color="white">店舗名称</font></td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = agstrTenpoNm %>
					<input type="hidden" name="hidTenpoNm" value="<% = agstrTenpoNm %>"></td></tr>
			<tr HEIGHT="25px">
				<td width="110px" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<font color="white">ﾒﾆｭｰ部門ｺｰﾄﾞ</font></td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = agintBumonCd %>
					<input type="hidden" name="txtBumonCd" value="<% = agintBumonCd %>"></td></tr>
			<tr HEIGHT="25px">
				<td bgcolor="<% = MASTER_TABLE_TITLE %>">
					<font color="white">ﾒﾆｭｰ部門名称</font></td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				 <input name="hidBumonNm" value="<% = agstrBumonNm %>" style="HEIGHT: 22px; WIDTH:215px" maxlength="30">
				 <img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr> 
			<tr HEIGHT="25px"> 
				<td width="110px" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<font color="white">ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称</font></td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
					<select size="1" id="GroupList" name="selGroupCd" style="WIDTH:215px">
<%
				call csMakeList(xTemp,0,1,agintGroupCd,false,xTmpCnt)
%>
					</select>
					<input type="hidden" name="hidGroupNm"></td></tr>
			</table>
		<p>
			<table align="center" border="0" cellPadding="0" cellSpacing="2" width="370px" HEIGHT="26px">
			<tr>
				<td align="center">
					<input type="button" value="更新" name="btnKoushin" style="HEIGHT: 25px; WIDTH: 110px" 
					 onclick="frmKakunin.hidPhase.value=9;frmKakunin.hidGroupNm.value=frmKakunin.selGroupCd[frmKakunin.selGroupCd.selectedIndex].text;if (ChkKakunin()){frmKakunin.submit();}" id="button1" name="btnKoushin"></td>
				<td align="center">
					<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resReset"></td>
				<td align="center">
					<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 110px" 
					 onclick="frmKakunin.hidPhase.value=7;frmKakunin.hidGroupNm.value=frmKakunin.selGroupCd[frmKakunin.selGroupCd.selectedIndex].text;frmKakunin.submit();" id="button2" name="btnDelete" <%=xEnable%>></td>
				<td align="center">
					<input type="button" value="複写登録" style="HEIGHT: 25px; WIDTH: 110px" 
					 onclick="frmKakunin.action='meisai.asp';frmKakunin.hidPhase.value=4;frmKakunin.submit();" id="button2" name="btnCopyAdd"></td></tr>
			</table>
		</form></td></tr>
	</table>
	
</body>
</html>

<%
End sub
%>

<%
Sub asShinkiHTML()
'************************************************************************
'*  関数名　　: asShinkiHTML 
'*  版数　　　: 001
'*  機能概要　: 新規登録/複写登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/07/28 Ver 001 版数を001とする  by 山村
'*			  : 2008/04/02 Rev 8.4.2 asDisplayMsgの引数修正 by M.Iiduka
'************************************************************************
Dim xSql
Dim xKigyoData()
Dim xKigyoCnt
Dim xKigyoResult
Dim xTenpoData()
Dim xTenpoCnt
Dim xTenpoResult
Dim xGroupData()
Dim xGroupCnt
Dim xGroupResult

	'SQL文作成(FCザー取得)
	xSql = "SELECT M_企業.企業CD,M_企業.企業略称 FROM M_企業"
	xSql = xSql & " INNER JOIN (SELECT 企業CD FROM M_店舗 "
	xSql = xSql & " WHERE FCｵｰﾅｰ企業CD=" & Session("WK_ComCD")& ") FC_店舗"
	xSql = xSql & " ON M_企業.企業CD=FC_店舗.企業CD"
	xSql = xSql & " GROUP BY M_企業.企業CD,M_企業.企業略称" 
	xSql = xSql & " ORDER BY M_企業.企業CD" 

	'検索データの取得
	xKigyoResult = cfMkArraySearchData(xSql,xKigyoCnt,xKigyoData,false)		
	select case xKigyoResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(9)
		exit sub
	case SQL_NG
	'Dbエラー時処理
		call asDisplayMsg(99)
		exit sub
	end select

	'SQL文(対象店舗取得)
	xSql = " SELECT 企業CD,店舗CD,店舗名称 FROM M_店舗 "
	xSql = xSql & " WHERE FCｵｰﾅｰ企業CD=" & Session("WK_ComCD") 
	xSql = xSql & " AND 店舗区分=0"
	xSql = xSql & " ORDER BY 企業CD,店舗CD"

	'検索データの取得
	xTenpoResult = cfMkArraySearchData(xSql,xTenpoCnt,xTenpoData,false)
	select case xTenpoResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(9)
		exit sub
	case SQL_NG
	'Dbエラー時処理
		call asDisplayMsg(99)
		exit sub
	end select

	'SQL文(対象ﾒﾆｭｰｸﾞﾙｰﾌﾟ取得)
	xSql = "SELECT M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.企業CD,店舗CD,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 FROM M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ "
	xSql = xSql & " INNER JOIN (SELECT 企業CD,業態CD,店舗CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & Session("WK_ComCD")& " AND 店舗区分=0) FC_店舗 "
	xSql = xSql & " ON M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.企業CD = FC_店舗.企業CD "
	xSql = xSql & " AND M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.業態CD = FC_店舗.業態CD "
	xSql = xSql & " ORDER BY M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.企業CD,店舗CD,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	
	'検索データの取得
	xGroupResult = cfMkArraySearchData(xSql,xGroupCnt,xGroupData,false)		
	select case xGroupResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(7)
		exit sub
	case SQL_NG
	'Dbエラー時処理
		call asDisplayMsg(99)
		exit sub
	end select

	cgstrSecondValueNm	= "valTenpo"							'店舗リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtTenpo"								'店舗リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo"							'店舗リストカウント JAVA格納配列名
	call csMoveArray(xKigyoData,cgintFirst)						'配列セット(企業)
	call csMoveArray(xTenpoData,cgintSecond)					'配列セット(店舗)
	call csMakeSecondArray(xTenpoResult,xKigyoCnt,0,0,1,2)		'Java配列セット

	cgstrThirdValueNm	= "valMenuGroup"						'ﾒﾆｭｰｸﾞﾙｰﾌﾟリストボックスVALUE JAVA格納配列名
	cgstrThirdTextNm = "txtMenuGroup"							'ﾒﾆｭｰｸﾞﾙｰﾌﾟリストボックスTEXT JAVA格納配列名
	cgstrThirdCountNm	= "cntMenuGroup"						'ﾒﾆｭｰｸﾞﾙｰﾌﾟリストカウント JAVA格納配列名
	call csMoveArray(xGroupData,cgintThird)						'配列セット(ﾒﾆｭｰｸﾞﾙｰﾌﾟ)
	call csMakeThirdArray(xGroupResult,xKigyoCnt,0,0,1,0,1,2,3)	'Java配列セット

	call csChgSecondListValue
	call csChgThirdListValue
	
	
'HTML作成

%>
<body OnLoad="frmKakunin.selTenpoCd.focus();csChgSecondListValue(frmKakunin.selTenpoCd,frmKakunin.selKigyoCd.selectedIndex,<%=agintTenpoCd%>,false,false,valTenpo,txtTenpo,cntTenpo);
              csChgThirdListValue(frmKakunin.selGroupCd,frmKakunin.selKigyoCd.selectedIndex,frmKakunin.selTenpoCd.selectedIndex,<%=agintGroupCd%>,false,false,false,valMenuGroup,txtMenuGroup,cntMenuGroup);">
	
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
		<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
			<input type="hidden" name="hidPhase">
			<table WIDTH="370px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			<tr height="25px">
				<td width="110px" nowrap bgcolor="<% = SELL_TABLE_TITLE %>">
					<font color="white">企業名(R)</font></td>
				<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
					<input type="hidden" name="selKigyoNm" value="<% = agstrKigyoNm %>">
					<select size="1" id="KigyoCdList" name="selKigyoCd" style="WIDTH:215px" align="left"
					 onchange="csChgSecondListValue(frmKakunin.selTenpoCd,frmKakunin.selKigyoCd.selectedIndex,null,false,false,valTenpo,txtTenpo,cntTenpo);
							   csChgThirdListValue(frmKakunin.selGroupCd,frmKakunin.selKigyoCd.selectedIndex,frmKakunin.selTenpoCd.selectedIndex,null,false,false,false,valMenuGroup,txtMenuGroup,cntMenuGroup,1);">
<%
						call csMakeList(xKigyoData,0,1,aglngKigyoCd,false,xKigyoCnt)
%>	
					</select></td></tr>
			<tr height="25px">
				<td bgcolor="<% = MASTER_TABLE_TITLE %>">
					<font color="white">店舗名称</font></td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
					<select size="1" id="HyoujiKensuList" name="selTenpoCd" style="WIDTH:215px" 
					 onchange="csChgThirdListValue(frmKakunin.selGroupCd,frmKakunin.selKigyoCd.selectedIndex,frmKakunin.selTenpoCd.selectedIndex,null,false,false,false,valMenuGroup,txtMenuGroup,cntMenuGroup,1);">
					</select>
					<input type="hidden" name="hidTenpoNm" value="<%= agstrTenpoNM %>"></td></tr>
			<tr height="25px">
				<td bgcolor="<% = MASTER_TABLE_TITLE %>">
					<font color="white">ﾒﾆｭｰ部門ｺｰﾄﾞ</font></td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
					<input name="txtBumonCd" style="text-align:right" value="<%=agintBumonCd%>" style="HEIGHT: 22px; WIDTH: 50px" maxlength="4">
					<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr> 
			<tr height="25px">
				<td bgcolor="<% = MASTER_TABLE_TITLE %>">
					<font color="white">ﾒﾆｭｰ部門名称</font></td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
					<input name="hidBumonNm" style="HEIGHT: 22px; WIDTH:215px" value="<%=agstrBumonNm%>" maxlength="30">
					<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr> 
			<tr height="25px"> 
				<td bgcolor="<% = MASTER_TABLE_TITLE %>">
					<font color="white">ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称</font></td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
					<select size="1" id="GroupList" name="selGroupCd" style="WIDTH:215px">
					</select>
					<input type="hidden" name="hidGroupNm"></td></tr>
			</table>
			<p>
			<table align="center" border="0" cellPadding="0" cellSpacing="2" width="350px" HEIGHT="26px">
			<tr>
				<td NOWRAP align="center">
					<input type="button" value="登録" style="HEIGHT: 25px; WIDTH: 110px" 
					 onclick="frmKakunin.hidPhase.value=8;frmKakunin.hidTenpoNm.value=frmKakunin.selTenpoCd[frmKakunin.selTenpoCd.selectedIndex].text;frmKakunin.hidGroupNm.value=frmKakunin.selGroupCd[frmKakunin.selGroupCd.selectedIndex].text;if (ChkShinki()){frmKakunin.submit();}" id="button1" name="btnTouroku"></td>
				<td NOWRAP align="center">
					<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1" 
					onclick="reset();csChgSecondListValue(frmKakunin.selTenpoCd,frmKakunin.selKigyoCd.selectedIndex,<%=agintTenpoCd%>,false,false,valTenpo,txtTenpo,cntTenpo);
						     csChgThirdListValue(frmKakunin.selGroupCd,frmKakunin.selKigyoCd.selectedIndex,frmKakunin.selTenpoCd.selectedIndex,<%=agintGroupCd%>,false,false,false,valMenuGroup,txtMenuGroup,cntMenuGroup);"></td></tr>
			</table>
		</form></td></tr>
	</table>
</body>
</html>

<%
End sub
%>

<%
Sub asKoushinHTML()
'************************************************************************
'*  関数名　　: asKoushinHTML
'*  版数　　　: 001
'*  機能概要　: データ更新時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/07/28 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xTemp
Dim xResult		'検索結果
Dim xTempAry()	'検索結果格納配列
Dim xTmpCnt		'検索結果件数

on error resume next

	'M_企業存在チェック
	xStr ="SELECT 企業CD FROM M_企業 WHERE 企業CD = " & aglngKigyoCd 
	if cfGetSearchData(xStr,xTemp,false) <> SQL_SUCCESS then
		call asDisplayMsg(8)
		exit sub
	end if
	'M_店舗存在チェック
	xStr ="SELECT 店舗CD FROM M_店舗 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & agintTenpoCd
	if cfGetSearchData(xStr,xTemp,false) <> SQL_SUCCESS then
		call asDisplayMsg(9)
		exit sub
	end if
	'M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ存在チェック
	xStr ="SELECT M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD FROM M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ INNER JOIN M_店舗 "
	xStr = xStr & "ON	M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.企業CD = M_店舗.企業CD "
	xStr = xStr & "AND	M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.業態CD = M_店舗.業態CD "
	xStr = xStr & "WHERE M_店舗.企業CD = " & aglngKigyoCd & " AND M_店舗.店舗CD = " & agintTenpoCd & " "
	xStr = xStr & "AND M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = " & agintGroupCd
	if cfGetSearchData(xStr,xTemp,false) <> SQL_SUCCESS then
		call asDisplayMsg(7)
		exit sub
	end if

	'SQL文作成
	xStr ="SELECT ﾒﾆｭｰｸﾞﾙｰﾌﾟCD FROM M_店舗ﾒﾆｭｰ部門"
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & agintTenpoCd & " AND ﾒﾆｭｰ部門CD = " & agintBumonCd

	'検索データの取得
	xResult = cfMkArraySearchData(xStr,xTmpCnt,xTempAry,false)	
	select case xResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(2)
		exit sub
	case SQL_NG
	'Dbエラー時処理
		call asDisplayMsg(99)
		exit sub
	end select
	
	xTemp=0
	
	'データ更新
	xStr = " UPDATE M_店舗ﾒﾆｭｰ部門 SET" 
	xStr = xStr & " ﾒﾆｭｰ部門名称 = '" & agstrBumonNm & "'" 
	xStr = xStr & ",ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = " & agintGroupCd 
	xStr = xStr & ",ﾕｰｻﾞID = '" & Session("LogonID") & "'" 
	xStr = xStr & ",更新日付 = '" & cfSetDatetime() & "'" 
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd 
	xStr = xStr & " AND 店舗CD = " & agintTenpoCd 
	xStr = xStr & " AND ﾒﾆｭｰ部門CD = " & agintBumonCd	
				
	objConn.EXECUTE xStr,xTemp

	'HTML作成
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
	else
		CALL csInsLog(1,xStr,xTemp,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(6)
	end if
	
End sub
%>



<%
Sub asDelHTML()
'************************************************************************
'*  関数名　　: asDelHTML() 
'*  版数　　　: 001
'*  機能概要　: データ削除時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/07/28 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xTemp

on error resume next

	'SQL文作成
	xStr =" DELETE FROM M_店舗ﾒﾆｭｰ部門 "
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd 
	xStr = xStr & " AND 店舗CD = " & agintTenpoCd
	xStr = xStr & " AND ﾒﾆｭｰ部門CD = " & agintBumonCd

	'データ削除
	objConn.execute xStr,xTemp
	
	if err<>0 then
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
	else	
		CALL csInsLog(1,xStr,xTemp,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(5)
	end if
	
	
End sub
%>

<%
Sub asTourokuHTML()
'************************************************************************
'*  関数名　　: asTourokuHTML 
'*  版数　　　: 001
'*  機能概要　: データ登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/07/28 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xTemp
Dim xResult		'検索結果
Dim xTempAry()	'検索結果格納配列
Dim xTmpCnt		'検索結果件数

on error resume next

	'M_企業存在チェック
	xStr ="SELECT 企業CD FROM M_企業 WHERE 企業CD = " & aglngKigyoCd 
	if cfGetSearchData(xStr,xTemp,false) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if
	
	'M_店舗存在チェック
	xStr ="SELECT 店舗CD FROM M_店舗 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & agintTenpoCd
	if cfGetSearchData(xStr,xTemp,false) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if
	
	'M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ存在チェック
	xStr ="SELECT ﾒﾆｭｰｸﾞﾙｰﾌﾟCD FROM M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " AND ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = " & agintGroupCd
	if cfGetSearchData(xStr,xTemp,false) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if

	'SQL文作成
	xStr ="SELECT ﾒﾆｭｰｸﾞﾙｰﾌﾟCD FROM M_店舗ﾒﾆｭｰ部門"
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
	xStr = xStr  & " AND 店舗CD = " & agintTenpoCd
	xStr = xStr  & " AND ﾒﾆｭｰ部門CD = " & agintBumonCd

	'検索データの取得
	xResult = cfMkArraySearchData(xStr,xTmpCnt,xTempAry,false)	
	select case xResult
	case SQL_SUCCESS
	'データ無し処理
		call asDisplayMsg(3)
		exit sub
	case SQL_NG
	'Dbエラー時処理
		call asDisplayMsg(99)
		exit sub
	end select
	
	xTemp=0
	
	xStr = " INSERT INTO M_店舗ﾒﾆｭｰ部門 ("
	xStr = xStr & " 企業CD,店舗CD,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾕｰｻﾞID,更新日付)"
	xStr = xStr & " VALUES ( "
	xStr = xStr & aglngKigyoCd & "," & agintTenpoCd & "," & agintBumonCd 
	xStr = xStr & ",'" & agstrBumonNm & "'" 
	xStr = xStr & ",'" & agintGroupCd & "','" & Session("LogonID") & "'" 
	xStr = xStr & ",'" & cfSetDatetime() & "'" & ")"
		
	'SQL実行
	objConn.EXECUTE xStr,xTemp
		
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
	else
		CALL csInsLog(1,xStr,xTemp,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(4)
	end if

	
End sub
%>

<%
Sub asDisplayMsg(pMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: pMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/07/28 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xMsg

	select case pMsgCd
	case 1
		xMsg = "店舗コード「" & agintTenpoCd & "」は、他のユーザによりデータが削除されています"
	case 2
		xMsg = "メニュー部門コード「" & agintBumonCd & "」は、他のユーザによりデータが削除されています"
	case 3
		xMsg = "メニュー部門コード「" & agintBumonCd & "」は登録済みです"
	case 4
		xMsg = "登録が終了しました"
	case 5
		xMsg = "削除が終了しました"
	case 6
		xMsg = "更新が終了しました"
	case 7
		xMsg = "メニューグループマスタが登録されていません"
	case 8
		xMsg = "企業マスタが登録されていません"
	case 9
		xMsg = "店舗マスタが登録されていません"
	case 99
		xMsg = "データベースエラー(管理者に問い合わせてください)"
	end select	
	
%>
	
<body>

	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
			<center>
			<font color="red"><strong><%=xMsg%></strong></font>
<%
	if pMsgCd=3 then
%>
			<form action="meisai.asp" method="post" target="fraMeisai" id="form1" name="form1">
				<input type="hidden" name="hidPhase" value="3">
				<input type="hidden" name="txtBumonCd" value="<% = agintBumonCd %>">
				<input type="hidden" name="selKigyoCd" value="<% = aglngKigyoCd %>">
				<input type="hidden" name="selTenpoCd" value="<% = agintTenpoCd %>">
				<input type="hidden" name="hidBumonNm" value="<% = agstrBumonNm %>">
				<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></form>
<%
	end if
%>
			</center></td></tr>
	</table>
</body>
	
</html>
<% 

End sub
%>


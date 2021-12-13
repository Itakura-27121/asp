<%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : 使用食材マスタの明細画面を作成
'*  備考        :
'*  更新履歴    : 2004/01/23 Ver 001 版数を001とする  by 山村
'*              : Rev 14.1.16 ソート順不具合修正 by tamura
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">

<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();


function afUpdateMsg()
{
	if (confirm("更新しますか？")==false){	
		return false;
	}else{
		frmMeisai.hidPhase.value=99;
	}
	
	frmMeisai.submit();		
	
}

//検索実行後のコマンド画面の変更処理(検索データ有り)
function CommandRedrawOK()
{
	parent.fraCommand.imgKensaku.removeAttribute("disabled");
	parent.fraCommand.imgKensaku.src="../images/kensakukaishi.gif";
	parent.fraCommand.imgKoushin.removeAttribute("disabled");
	parent.fraCommand.imgKoushin.src="../images/Koushin.gif";
}
//検索実行後のコマンド画面の変更処理(検索データ無し)
function CommandRedrawNone()
{
	parent.fraCommand.imgKensaku.removeAttribute("disabled");
	parent.fraCommand.imgKensaku.src="../images/kensakukaishi.gif";
	parent.fraCommand.imgKoushin.setAttribute("disabled", true);
	parent.fraCommand.imgKoushin.src="../images/koushin_disable.gif";
}

//-->
</script>
</head>

<%

Dim agvalTblData()		'検索結果データ
Dim agintRcdNum			'レコードナンバー
Dim agintRcdCnt			'検索データ総数
Dim agintResultFlg      '検索結果フラグ
Dim agstrKensakuNm		'検索条件名称
Dim agintPhase			'フェイズ（0:検索,1:改ページ,2:選択分 3:未選択分 9:全件 99:更新）
Dim agintKensakuHoko	'検索方向
Dim agintDispCnt		'実表示件数
Dim agintFlg			'初期検索ﾌﾗｸﾞ
	
Dim agintHyojiKensu		'表示件数
Dim agintJyouken		'検索条件
Dim agintSort			'ソート条件
Dim agintShokuzaiCD		'食材CD
Dim agstrTaisyoDate		'対象日付
	
Dim aglngKigyoCd		'企業CD
Dim agstrSysDate		'システム日付
Dim agstrSessionID		'セッションID
Dim agstrUserId			'ﾕｰｻﾞｰID

	'セッションチェック
	if cfSessionChk then 	
		'DB接続
		if (cfConnectDatabase()) then
			call asMain()
			'DB切断
			call cfCloseDatabase
		end if
	end if
	
Sub asMain()
'************************************************************************
'*  関数名　　: asMain()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2004/01/23 Ver 001 版数を001とする  by 山村
'************************************************************************
	
	
	agintJyouken = Request("rdoJyoken")						'検索条件
	agintHyojiKensu = Request("selKensu")					'表示件数
	agintShokuzaiCD  = trim(Request("txtShokuzaiCD"))		'食材CD		 
	agintSort		= Request("rdoSort")

	agintKensakuHoko = Request("hidKensakuHoukou")			'検索方向
	agintPhase		= Request("hidPhase")					'フェイズ(0:検索 1:選択のみ表示 2:選択分 3:全件 4：未選択のみ 5：未選択)
	agintRcdNum		= cint(Request("hidRcdNumber"))

	agstrUserId  = Session("LogonID")						'ﾕｰｻﾞｰID
	aglngKigyoCd = Session("Wk_ComCD")						'企業コード
	agstrSessionID	= Session.SessionID						'セッションID
	agstrSysDate	= Request("hidSysDate")					'作成日付
	if agstrSysDate="" then
		agstrSysDate = Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	end if
	
	agintFlg="0"
	Select case cstr(agintPhase)
	case "0" '初期表示
		if not (afCreateWkData()) then exit sub
		agintFlg="1"
		agintPhase="1"
		if not (afGetData()) then exit sub
		exit sub
	case "99","98" '更新
		if not (afWkUpdate()) then exit sub
		if not (afUpdate()) then exit sub
		call asDisplayMsg(100-cint(agintPhase))
		exit sub
	case else 
		if not (afWkUpdate()) then exit sub
	end select
	
	if not (afGetData()) then exit sub
	
end sub
%>

<%
function afCreateWkData()
'************************************************************************
'*  関数名　　: afCreateWkData
'*  版数　　　: 001
'*  機能概要　: マスタよりデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2004/01/23 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql	'SQL
Dim xField	'業態CD or 店舗CD
Dim xTable	'M_業態 or M_店舗
Dim xKbn	'区分

	afCreateWkData=false	'戻値初期化

	if agintJyouken="0" then
		xKbn="0"
	else
		xKbn="2"
	end if
	xSql = " INSERT INTO WM_使用食材選択 ("
	xSql = xSql & " SESSIONID,作成日時,企業CD,KeyCd,食材CD,食材名称,大分類CD,大分類名称,規格,選択,更新日付)"
	xSql = xSql & " SELECT '" & agstrSessionID & "','" & agstrSysDate & "'" 
	xSql = xSql & ",WK_Key.企業CD,WK_Key.KeyCD,'" & agintShokuzaiCD & "',WK_Key.KeyNm"
	xSql = xSql & ",WK_Key.JouiCd,WK_Key.JouiNm,''" 
	xSql = xSql & ",CASE WHEN WK_業態食材.企業食材CD Is Null THEN CASE WHEN WK_使用食材.企業CD Is NULL THEN 1 ELSE 0 END ELSE " & xKbn & " END,''"
	if agintJyouken="0" then
		xSql = xSql & " FROM (SELECT M_業態.企業CD,M_業態.業態名称 AS KeyNm,M_業態.業態CD AS KeyCD,0 AS JouiCd,'' AS JouiNm,M_業態.業態CD"
		xSql = xSql & "       FROM M_業態 WHERE M_業態.企業CD=" & aglngKigyoCd & ") WK_Key"
	else
		xSql = xSql & " FROM (SELECT M_店舗.企業CD,M_店舗.店舗名称 AS KeyNm,M_店舗.店舗CD AS KeyCD"
		if agintSort="1" then
			xSql = xSql & ",M_店舗.地区CD AS JouiCd,M_地区.地区名称 AS JouiNm,M_店舗.業態CD"
		else
			xSql = xSql & ",M_店舗.業態CD AS JouiCd,M_業態.業態名称 AS JouiNm,M_店舗.業態CD"
		end if
		xSql = xSql & "       FROM M_店舗"
		xSql = xSql & "       LEFT JOIN M_地区 ON M_店舗.企業CD=M_地区.企業CD AND M_店舗.地区CD=M_地区.地区CD"
		xSql = xSql & "       LEFT JOIN M_業態 ON M_店舗.企業CD=M_業態.企業CD AND M_店舗.業態CD=M_業態.業態CD"
		xSql = xSql & "       WHERE M_店舗.企業CD=" & aglngKigyoCd & ") WK_Key"
	end if
	xSql = xSql & " LEFT JOIN (SELECT * FROM M_使用食材選択 WHERE 企業CD=" & aglngKigyoCd & " AND 区分=" & agintJyouken & " AND 企業食材CD='" & agintShokuzaiCD & "') WK_使用食材"
	xSql = xSql & "		 ON WK_Key.企業CD=WK_使用食材.企業CD"
	xSql = xSql & "		AND WK_Key.KeyCD=WK_使用食材.KeyCD"
	xSql = xSql & " LEFT JOIN (SELECT * FROM M_使用食材選択 WHERE 企業CD=" & aglngKigyoCd & " AND 区分=0 AND 企業食材CD='" & agintShokuzaiCD & "') WK_業態食材"
	xSql = xSql & "		 ON WK_Key.企業CD=WK_業態食材.企業CD"
	xSql = xSql & "		AND WK_Key.業態CD=WK_業態食材.KeyCD"

	if not(cfExecSql(xSql)) then
		call asDisplayMsg(99)
		exit function
	end if
	
	afCreateWkData=true
	
end function
%>
<%
function afGetData()
'************************************************************************
'*  関数名　　: afGetData()
'*  版数　　　: 001
'*  機能概要　: 企業食材マスタよりデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2004/01/23 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql		'SQL
	
	xSql = " SELECT KeyCD,食材名称,規格,大分類CD,大分類名称,選択 FROM WM_使用食材選択"
	xSql = xSql & " WHERE SESSIONID='" & agstrSessionID & "' AND 作成日時='" & agstrSysDate & "'"
	select case cstr(agintPhase)
	case "2"
		xSql = xSql & " AND 選択=1"
	case "3"
		xSql = xSql & " AND 選択<>1"
	end select
	if agintSort="2" then
		xSql = xSql & "	ORDER BY KeyCD"
	else
		xSql = xSql & "	ORDER BY 大分類CD,KeyCD"
	end if
	
	'検索データの取得
	'cfMkSearchTbl(SQL文、検索方向、表示件数、検索開始レコード位置、検索結果レコード数、結果格納配列、データベース接続解除）
	agintResultFlg = cfMkSearchTbl(xSql,agintKensakuHoko,agintHyojiKensu,agintRcdNum,agintRcdCnt,agvalTblData,false)
	
	select case agintResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		if cstr(agintFlg)="1" then
			call asDisplayMsg(3)	
			exit function	
		end if	
		agintDispCnt=-1
	case SQL_NG
		call asDisplayMsg(99)	
		exit function	
	case else
		agintDispCnt=ubound(agvalTblData,2)
	end select
	
	'HTML文作成
	call asEditHTML
	
end function
%>


<%
function afWkUpdate()
'************************************************************************
'*  関数名　　: afWkUpdate()
'*  版数　　　: 001
'*  機能概要　: ワークテーブルにデータを更新
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2004/01/23 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql		'SQL
Dim xKeyCd		'更新対象
Dim xIdx		'ｶｳﾝﾀ	
Dim xChk		'ﾁｪｯｸ
Dim xCnt		'ｶｳﾝﾀ
Dim xFlg		'選択ﾌﾗｸﾞ
Dim xChkRow		'ｶｳﾝﾀ

	afWkUpdate=false

	xKeyCd = split(request("hidKeyCd"),",")
	if trim(request("chkSentaku"))="" then
		xCnt=-1
	else
		xChk=split(request("chkSentaku"),",")
		xCnt=ubound(xChk)
	end if

	for xIdx=0 to ubound(xKeyCd)
		xFlg=0
		for xChkRow=0 to xCnt
			if trim(xChk(xChkRow))=trim(xKeyCd(xIdx)) then
				xFlg=1
				exit for
			end if
		next
		xSql = " UPDATE WM_使用食材選択 SET 選択 = " & xFlg 
		xSql = xSql & " WHERE SESSIONID='" & agstrSessionID & "'"
		xSql = xSql & "   AND 作成日時='" & agstrSysDate & "'"
		xSql = xSql & "   AND 企業CD=" & aglngKigyoCd 
		xSql = xSql & "   AND KeyCD=" & trim(xKeyCd(xIdx))
		xSql = xSql & "   AND 食材CD='" & agintShokuzaiCD & "'"
		xSql = xSql & "   AND 選択<>2"
		if not(cfExecSql(xSql)) then
			call asDisplayMsg(99)
			exit function
		end if
	next
	
	afWkUpdate=true
	
end function
%>


<%
function afUpdate()
'************************************************************************
'*  関数名　　: afUpdate()
'*  版数　　　: 001
'*  機能概要　: 更新処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2004/01/23 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql	'SQL

	afUpdate=false	'戻値初期化

	xSql = " DELETE FROM M_使用食材選択 "
	xSql = xSql & " WHERE 企業CD=" & aglngKigyoCd
	xSql = xSql & "   AND 企業食材CD='" & agintShokuzaiCD & "'"
	xSql = xSql & "   AND 区分=" & agintJyouken
	if not(cfExecSql(xSql)) then
	Response.Write xSql
		call asDisplayMsg(99)
		exit function
	end if
	
	xSql = " INSERT INTO M_使用食材選択 ("
	xSql = xSql & " 企業CD,KeyCD,区分,企業食材CD,ﾕｰｻﾞID,更新日付)"
	xSql = xSql & " SELECT 企業CD,KeyCD," & agintJyouken & ",食材CD"
	xSql = xSql & " ,'" & agstrUserId & "','" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "'"
	xSql = xSql & " FROM WM_使用食材選択"
	xSql = xSql & " WHERE SESSIONID='" & agstrSessionID & "'"
	xSql = xSql & "   AND 作成日時='" & agstrSysDate & "'"
	xSql = xSql & "   AND 企業CD=" & aglngKigyoCd 
	xSql = xSql & "   AND 食材CD='" & agintShokuzaiCD & "'"
	xSql = xSql & "   AND 選択=0" 
	if not(cfExecSql(xSql)) then
	Response.Write xSql
		call asDisplayMsg(99)
		exit function
	end if
	
	afUpdate=true	'戻値設定
	
end function
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/01/23 Ver 001 版数を001とする  by 山村
'*            : Rev 14.1.16 ソート順不具合修正 by tamura
'************************************************************************
Dim xIdx
Dim xButtonNext
Dim xButtonBack
Dim xChecked
Dim xDisabled
Dim xKeyNm
Dim xKeyCd
Dim xJouiNm

'HTML作成
%>
<script language="JavaScript">
<!--
function MovePage(xNum)
{
	frmMeisai.hidKensakuHoukou.value=1;
	frmMeisai.hidPhase.value=<% = agintPhase %>;
	frmMeisai.hidRcdNumber.value=<% = agintHyojiKensu%> * (xNum - 2);
	frmMeisai.submit();
}

function ajCheck(pjKbn)
{
var jIdx;
	if (frmMeisai.hidMeisaiCnt.value==0){
		if (frmMeisai.chkSentaku.disabled==false){
			if (pjKbn==1){
				frmMeisai.chkSentaku.checked=true;}
			else{
				frmMeisai.chkSentaku.checked=false;}}}
	else{
		for (jIdx=0;jIdx<=frmMeisai.hidMeisaiCnt.value;jIdx++){
			if (frmMeisai.chkSentaku[jIdx].disabled==false){
				if (pjKbn==1){
					frmMeisai.chkSentaku[jIdx].checked=true;}
				else{
					frmMeisai.chkSentaku[jIdx].checked=false;}}
		}
	}	
	frmMeisai.hidUpFlg.value=1;	
}
function ajFilter(pjKbn)
{
	if (pjKbn==2){
		frmMeisai.hidBkPhase.value=3;
		frmMeisai.btnSearch.value="未選択分";
		frmMeisai.btnSearch.onclick="ajFilter(3)";}
	if (pjKbn==3){
		frmMeisai.hidBkPhase.value=2;
		frmMeisai.btnSearch.value="選択分";
		frmMeisai.btnSearch.onclick="ajFilter(2)";}
		
	frmMeisai.hidKensakuHoukou.value=0;
	frmMeisai.hidPhase.value=pjKbn;
	frmMeisai.hidRcdNumber.value=0;
	frmMeisai.submit();
}
//-->
</script>
<body OnLoad="CommandRedrawOK();">
	<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai">
	<table WIDTH="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0"><tr>
		<td NOWRAP align="center" valign="top"></td>
<%
	'改ページボタン表示判別
	select case agintResultFlg
	case BUTTON_NONE
	'ボタン無し
		xButtonBack="&nbsp;"
		xButtonNext="&nbsp;"
	case BUTTON_NEXT
	'次へボタン
		xButtonBack="&nbsp;"
		xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='frmMeisai.hidKensakuHoukou.value=1;frmMeisai.submit();'>"
	case BUTTON_BACK
	'前へボタン
		xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='frmMeisai.hidKensakuHoukou.value=2;frmMeisai.submit();'>"
		xButtonNext="&nbsp;"
	case BUTTON_BOTH
	'両ボタン
		xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='frmMeisai.hidKensakuHoukou.value=2;frmMeisai.submit();'>"
		xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='frmMeisai.hidKensakuHoukou.value=1;frmMeisai.submit();'>"
	end select
	
	if agintSort="1" then
		xKeyNm="店舗名称"
		xKeyCd="店舗ｺｰﾄﾞ"
		xJouiNm="地区名称"
	else
		if agintJyouken="0" then
			xKeyNm="業態名称"
			xKeyCd="業態ｺｰﾄﾞ"
		else
			xKeyNm="店舗名称"
			xKeyCd="店舗ｺｰﾄﾞ"
			xJouiNm="業態名称"
		end if
	end if
%>
		<input type="hidden" name="selKensu" value="<% = agintHyojiKensu %>">			<!--表示件数-->
		<input type="hidden" name="txtShokuzaiCD" value="<% = agintShokuzaiCD %>">		<!--食材CDFROM-->
		<input type="hidden" name="hidPhase" value="<%= agintPhase %>">					<!--ﾌｪｲｽﾞ-->
		<input type="hidden" name="hidKensakuHoukou">									<!--検索方向-->
		<input type="hidden" name="hidRcdNumber" value="<%= agintRcdNum %>">			<!--開始ﾚｺｰﾄﾞ位置-->
		<input type="hidden" name="hidUpFlg" value="<%=Request("hidUpFlg")%>">			<!--更新ﾌﾗｸﾞ-->
		<input type="hidden" name="hidMeisaiCnt" value="<%= agintDispCnt %>">			<!--明細件数-->
		<input type="hidden" name="hidSysDate" value="<%= agstrSysDate %>">				<!--作成日付-->
		<input type="hidden" name="rdoJyoken" value="<%=agintJyouken%>">				<!--検索条件-->
		<input type="hidden" name="hidBkPhase" value="<%=Request("hidBkPhase")%>">		
		<input type="hidden" name="rdoSort" value="<%=agintSort%>">						<!--ソート順-->

		<!-- ボタン表示(ボタン全使用可) -->
		<td width="25%" align="right" nowrap>
			<input type="button" value="全選択" onclick="ajCheck(1);" name="btnSentaku" style="width:70px">
			<input type="button" value="選択解除" onclick="ajCheck(0);" name="btnNoSentaku" style="width:70px">
		</td>
		<td width="50%" align="center">
			<table align="center" border="0" cellPadding="0" cellSpacing="0" width="100%">
			<tr height="21px">
				<td NOWRAP align="right" width="50%"><%=xButtonBack%></td>
				<td NOWRAP width="250px">
				<table align="center" border="1" cellPadding="0" cellSpacing="0" width="100%">
				<tr height="21px">
					<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" width="100%" border="1">
					<font color="white">件数：</font>
					<font color="white"><strong><% = agintRcdCnt %></strong></font>
					<font color="white">件（</font>
					<select name="selPage" style="WIDTH: 45px" onchange="MovePage(frmMeisai.selPage.value);">
					<%for xIdx=1 to (clng(agintRcdCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu)
						if xIdx = clng(agintRcdNum)/clng(agintHyojiKensu)+1 then
							%><option value="<%=xIdx%>" selected><%=xIdx%></option><%
						else
							%><option value="<%=xIdx%>"><%=xIdx%></option><%
						end if
					next%></select>
					<font color="white"> / <% = (clng(agintRcdCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu) %>ページ）
					</font></td></tr></table></td>
				<td NOWRAP align="left" width="50%"><%=xButtonNext%></td></tr>
			</table></td>
		<td width="25%" align="left" nowrap>
<%	if Request("hidBkPhase")="3" then	%>
			<input type="button" value="未選択分" onclick="ajFilter(3)" name="btnSearch" style="width:70px">
<%  else	%>
			<input type="button" value="選択分" onclick="ajFilter(2)" name="btnSearch" style="width:70px">
<%	end if	%>
			<input type="button" value="全件" onclick="ajFilter(9)" name="btnAllSearch" style="width:70px">
			<input type="reset" value="入力リセット" name="btnReset" style="width:70px">
		</td></tr>
	</table>

	<!--見出し・明細部-->
	<table ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr bgcolor="<% = MASTER_TABLE_TITLE %>" height="20px">
<%	if agintJyouken<>"0" then %>
		<td width="200px" align="center"><font color="white"><%=xJouiNm%></font></td>
<%	end if	%>
		<td width="50px" align="center"><font color="white"><%=xKeyCd%></font></td>
		<td width="300px" align="center"><font color="white"><%=xKeyNm%></font></td>
		<td width="40px" align="center"><font color="white">選択</font></td>	</tr>
<%
	for xIdx =0 to agintDispCnt
		select case agvalTblData(5,xIdx)
		case "0"
			xChecked=""
			xDisabled=""
		case "1"
			xChecked="checked"
			xDisabled=""
		case else
			xChecked=""
			xDisabled="disabled"
		end select
%>
	<tr height="20px" bgcolor="<% = MASTER_TABLE_FIELD %>">
<%	if agintJyouken<>"0" then %>
		<!--上位名称-->
		<td width="200px" height="10px"><% = cfSetSpace(agvalTblData(4,xIdx)) %></td>
<%	end if	%>
		<!--KeyCD-->
		<td width="50px" height="10px" align="right"><% = agvalTblData(0,xIdx) %>
			<input type="hidden" name="hidKeyCd" value="<% = agvalTblData(0,xIdx) %>"></td>
		<!--Key名-->
		<td width="300px" height="10px"><% = cfSetSpace(agvalTblData(1,xIdx)) %></td>
		<!--選択-->
		<td width="40px" height="10px" align="center">
			<input name="chkSentaku" type="checkbox" value="<% = agvalTblData(0,xIdx) %>" <%=xChecked%> onclick="frmMeisai.hidUpFlg.value=1;" <%=xDisabled%>></td></tr>
<%
	next
%>
	</table>
	</form>
	</center>
	
</body>
</html>

<%
end sub
%>

<%
Sub asDisplayMsg(pMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/01/23 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xMsg
Dim xLoad

	select case pMsgCd
	case 1
		xMsg = "更新が終了しました"
	case 2
		xMsg = ""
		xLoad = "parent.fraCommand.afFrmInfo();"
	case 3
		xMsg = "検索データがありません"
	case 99
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select	
	
%>
	
<body onload="CommandRedrawNone();<%=xLoad%>">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
			<center>
			<font color="red"><strong><%=xMsg%></strong></font>
			</center></td></tr>
	</table>
</body>
</html>
<% 

End sub
%>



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
'*  ファイル名  : meisai.asp
'*  機能概要    : 使用食材マスタの明細画面を作成
'*  備考        :
'*  更新履歴    : 2004/01/23 Ver 001 版数を001とする  by 山村
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'*              : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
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
	
	parent.fraCommand.imgKoushin.setAttribute("disabled", true);
	parent.fraCommand.imgKoushin.src="../images/koushin_disable.gif";

	frmMeisai.submit();		
	
}

//検索実行後のコマンド画面の変更処理(検索データ有り)
function CommandRedrawOK()
{
	parent.fraCommand.imgKensaku.removeAttribute("disabled");
	parent.fraCommand.imgKensaku.src="../images/kensakukaishi.gif";
	parent.fraCommand.imgKoushin.removeAttribute("disabled");
	parent.fraCommand.imgKoushin.src="../images/Koushin.gif";
	parent.fraCommand.imgFukusya.removeAttribute("disabled");
	parent.fraCommand.imgFukusya.src="../images/fukusya.gif";
}
//検索実行後のコマンド画面の変更処理(検索データ無し)
function CommandRedrawNone()
{
	parent.fraCommand.imgKensaku.removeAttribute("disabled");
	parent.fraCommand.imgKensaku.src="../images/kensakukaishi.gif";
	parent.fraCommand.imgFukusya.removeAttribute("disabled");
	parent.fraCommand.imgFukusya.src="../images/fukusya.gif";
	parent.fraCommand.imgKoushin.setAttribute("disabled", true);
	parent.fraCommand.imgKoushin.src="../images/Koushin_disable.gif";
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
Dim aglngTenpoCd		'店舗CD OR 業態CD
Dim agintDaibunrui		'大分類CD
Dim agintShokuzaiCD_F	'食材CD：開始 → 追加
Dim agintShokuzaiCD_T	'食材CD：終了 → 追加
Dim agintShokuzaiNM		'食材名 → 追加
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
	
	
	if cint(Request("Taisyo_Year"))=0 then
		agstrTaisyoDate = ""
	else
		agstrTaisyoDate = Request("Taisyo_Year") & "/" & right("00" & cstr(request("Taisyo_Month")),2) & "/" & right("00" & cstr(request("Taisyo_Day")),2) 
	end if
	agintJyouken = Request("rdoJyoken")						'検索条件
	aglngTenpoCd = Request("selTenpoList")					'店舗or業態
	agintHyojiKensu = Request("selKensu")					'表示件数
	agintDaibunrui  = Request("selDaibunrui")				'大分類コード	
	agintShokuzaiCD_F  = trim(Request("txtShokuzaiCD_F"))	'食材CD：開始 		 
	agintShokuzaiCD_T  = trim(Request("txtShokuzaiCD_T"))	'食材CD：終了	 
	agintShokuzaiNM  = trim(Request("txtShokuzaiNM"))		'食材名： → 追加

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

	if agintJyouken="0" then
		xTable="M_業態"
		xField="M_業態.業態CD"
		xKbn=0
	else
		xTable="M_店舗"
		xField="M_店舗.店舗CD"
		xKbn=2
	end if

	afCreateWkData=false	'戻値初期化

	xSql = " INSERT INTO WM_使用食材選択 ("
	xSql = xSql & " SESSIONID,作成日時,企業CD,KeyCd,食材CD,食材名称,大分類CD,大分類名称,規格,選択,更新日付)"
	xSql = xSql & " SELECT '" & agstrSessionID & "','" & agstrSysDate & "'" 
	xSql = xSql & ",WK_食材.企業CD,WK_食材.KeyCD,WK_食材.企業食材CD,WK_食材.企業食材名称"
	xSql = xSql & ",WK_食材.大分類CD,WK_食材.大分類名称,WK_食材.規格" 
	xSql = xSql & ",CASE WHEN WK_業態使用食材.企業食材CD Is Null THEN CASE WHEN WK_使用食材.企業CD Is NULL THEN 1 ELSE 0 END ELSE " & xKbn & " END,WK_食材.更新日付"
	xSql = xSql & " FROM (SELECT M_企業食材.企業CD,M_企業食材.企業食材CD,M_企業食材.企業食材名称"
	xSql = xSql & "      ,M_企業食材.大分類CD,M_大分類.大分類名称," & xField & " AS KeyCD,M_企業食材.更新日付,業態CD"
	xSql = xSql & "      ,CASE WHEN 新仕入先開始日>'" & Format(now,"yyyy/mm/dd") & "' THEN WK_旧食材.規格 ELSE WK_新食材.規格 END AS 規格" 
	xSql = xSql & "      FROM M_企業食材 LEFT JOIN " & xTable & " ON M_企業食材.企業CD=" & xTable & ".企業CD"
	xSql = xSql & "      LEFT JOIN M_大分類 ON M_企業食材.企業CD=M_大分類.企業CD AND M_企業食材.大分類CD=M_大分類.大分類CD"
	xSql = xSql & "      LEFT JOIN M_業者企業食材 WK_旧食材 ON M_企業食材.旧食材ID=WK_旧食材.食材ID"
	xSql = xSql & "      LEFT JOIN M_業者企業食材 WK_新食材 ON M_企業食材.新食材ID=WK_新食材.食材ID"
	xSql = xSql & "      WHERE M_企業食材.企業CD=" & aglngKigyoCd 
	xSql = xSql & "        AND " & xField & "=" & aglngTenpoCd & ") WK_食材"
	xSql = xSql & " LEFT JOIN (SELECT * FROM M_使用食材選択 WHERE 企業CD=" & aglngKigyoCd & " AND 区分=" & agintJyouken & ") WK_使用食材"
	xSql = xSql & "		 ON WK_食材.企業CD=WK_使用食材.企業CD"
	xSql = xSql & "		AND WK_食材.KeyCD=WK_使用食材.KeyCD"
	xSql = xSql & "		AND WK_食材.企業食材CD=WK_使用食材.企業食材CD"
	xSql = xSql & " LEFT JOIN (SELECT * FROM M_使用食材選択 WHERE 企業CD=" & aglngKigyoCd & " AND 区分=0) WK_業態使用食材"
	xSql = xSql & "		 ON WK_食材.企業CD=WK_業態使用食材.企業CD"
	xSql = xSql & "		AND WK_食材.業態CD=WK_業態使用食材.KeyCD"
	xSql = xSql & "		AND WK_食材.企業食材CD=WK_業態使用食材.企業食材CD"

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
	
	xSql = " SELECT 食材CD,食材名称,規格,大分類CD,大分類名称,選択 FROM WM_使用食材選択"
	xSql = xSql & " WHERE SESSIONID='" & agstrSessionID & "' AND 作成日時='" & agstrSysDate & "'"
	if agintDaibunrui<>"NOSELECT" then
		xSql = xSql & " AND 大分類CD=" & agintDaibunrui 
	end if
	if agintShokuzaiCD_F<>"" then
		xSql = xSql & " AND 食材CD>='" & agintShokuzaiCD_F & "'"
	end if
	if agintShokuzaiCD_T<>"" then
		xSql = xSql & " AND 食材CD<='" & agintShokuzaiCD_T & "'"
	end if
	if agintShokuzaiNM<>"" then
		xSql = xSql & " AND 食材名称 Like'%" & agintShokuzaiNM & "%'"
	end if
	if agstrTaisyoDate<>"" then
		xSql = xSql & " AND 更新日付 >='" & agstrTaisyoDate & "'"
	end if
	select case cstr(agintPhase)
	case "2"
		xSql = xSql & " AND 選択=1"
	case "3"
		xSql = xSql & " AND 選択<>1"
	end select
	xSql = xSql & " ORDER BY 食材CD" 
	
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
Dim xSyokuCd	'更新対象食材
Dim xIdx		'ｶｳﾝﾀ	
Dim xChk		'ﾁｪｯｸ
Dim xCnt		'ｶｳﾝﾀ
Dim xFlg		'選択ﾌﾗｸﾞ
Dim xChkRow		'ｶｳﾝﾀ

	afWkUpdate=false

	xSyokuCd = split(request("hidSyokuCd"),",")
	if trim(request("chkSentaku"))="" then
		xCnt=-1
	else
		xChk=split(request("chkSentaku"),",")
		xCnt=ubound(xChk)
	end if

	for xIdx=0 to ubound(xSyokuCd)
		xFlg=0
		for xChkRow=0 to xCnt
			if trim(xChk(xChkRow))=trim(xSyokuCd(xIdx)) then
				xFlg=1
				exit for
			end if
		next
		xSql = " UPDATE WM_使用食材選択 SET 選択 = " & xFlg 
		xSql = xSql & " WHERE SESSIONID='" & agstrSessionID & "'"
		xSql = xSql & "   AND 作成日時='" & agstrSysDate & "'"
		xSql = xSql & "   AND 企業CD=" & aglngKigyoCd 
		xSql = xSql & "   AND KeyCD=" & aglngTenpoCd
		xSql = xSql & "   AND 食材CD='" & trim(xSyokuCd(xIdx)) & "'"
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
	xSql = xSql & "   AND KeyCD=" & aglngTenpoCd
	xSql = xSql & "   AND 区分=" & agintJyouken
	if not(cfExecSql(xSql)) then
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
	xSql = xSql & "   AND KeyCD=" & aglngTenpoCd
	xSql = xSql & "   AND 選択=0" 
	if not(cfExecSql(xSql)) then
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
'*  機能概要　: 明細表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/01/23 Ver 001 版数を001とする  by 山村
'*  　　　　　: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
Dim xIdx
Dim xButtonNext
Dim xButtonBack
Dim xChecked
Dim xDisabled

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
	    if (parent.fraCommand.afIsEnabled(frmMeisai.chkSentaku)){
			if (pjKbn==1){
				frmMeisai.chkSentaku.checked=true;}
			else{
				frmMeisai.chkSentaku.checked=false;}}}
	else{
		for (jIdx=0;jIdx<=frmMeisai.hidMeisaiCnt.value;jIdx++){
		    if (parent.fraCommand.afIsEnabled(frmMeisai.chkSentaku[jIdx])){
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
	<TABLE WIDTH="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0"><TR>
		<TD NOWRAP align="center" valign="top"></td>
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
%>
		<input type="hidden" name="selKensu" value="<% = agintHyojiKensu %>">			<!--表示件数-->
		<input type="hidden" name="selTenpoList" value="<% = aglngTenpoCd %>">			<!--店舗CD OR 業態CD-->
		<input type="hidden" name="selDaibunrui" value="<% = agintDaibunrui %>">		<!--大分類CD-->
		<input type="hidden" name="txtShokuzaiCD_F" value="<% = agintShokuzaiCD_F %>">	<!--食材CDFROM-->
		<input type="hidden" name="txtShokuzaiCD_T" value="<% = agintShokuzaiCD_T %>">	<!--食材CDTO-->
		<input type="hidden" name="txtShokuzaiNM" value="<% = agintShokuzaiNM %>">		<!--食材名称-->
		<input type="hidden" name="hidPhase" value="<%= agintPhase %>">					<!--ﾌｪｲｽﾞ-->
		<input type="hidden" name="hidKensakuHoukou">									<!--検索方向-->
		<input type="hidden" name="hidRcdNumber" value="<%= agintRcdNum %>">			<!--開始ﾚｺｰﾄﾞ位置-->
		<input type="hidden" name="hidUpFlg" value="<%=Request("hidUpFlg")%>">			<!--更新ﾌﾗｸﾞ-->
		<input type="hidden" name="hidMeisaiCnt" value="<%= agintDispCnt %>">			<!--明細件数-->
		<input type="hidden" name="hidSysDate" value="<%= agstrSysDate %>">				<!--作成日付-->
		<input type="hidden" name="rdoJyoken" value="<%=agintJyouken%>">				<!--検索条件-->
		<input type="hidden" name="hidBkPhase" value="<%=Request("hidBkPhase")%>">		
		<input type="hidden" name="Taisyo_Year" value="<%=Request("Taisyo_Year")%>">		
		<input type="hidden" name="Taisyo_Month" value="<%=Request("Taisyo_Month")%>">		
		<input type="hidden" name="Taisyo_Day" value="<%=Request("Taisyo_Day")%>">		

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
			<input type="reset" value="入力リセット"  name="btnReset" style="width:70px">
		</td></tr>
	</table>

	<!--見出し・明細部-->
	<table ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr bgcolor="<% = MASTER_TABLE_TITLE %>" height="20px" >
		<td width="100px" align="center"><font color="white">大分類名</font></td>
		<td width="100px" align="center"><font color="white">食材コード</font></td>
		<td width="300px" align="center"><font color="white">食材名</font></td>
		<td width="150px" align="center"><font color="white">規格</font></td>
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
	<tr height="10px" bgcolor="<% = MASTER_TABLE_FIELD %>">
		<!--大分類-->
		<td width="100px" height="10px"><% = cfSetSpace(agvalTblData(4,xIdx)) %></td>
		<!--食材CD-->
		<td width="100px" height="10px" align="right"><% = agvalTblData(0,xIdx) %>
			<input type="hidden" name="hidSyokuCd" value="<% = agvalTblData(0,xIdx) %>"></td>
		<!--食材名-->
		<td width="300px" height="10px"><% = cfSetSpace(agvalTblData(1,xIdx)) %></td>
		<!--規格-->
		<td width="150px" height="10px"><% = cfSetSpace(agvalTblData(2,xIdx)) %></td>
		<!--選択-->
		<td width="40px" height="10px" align="center">
			<input name="chkSentaku" type="checkbox" value="<% = agvalTblData(0,xIdx) %>" <%=xChecked%> 
			 onclick="frmMeisai.hidUpFlg.value=1;" <%=xDisabled%>></td></tr>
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



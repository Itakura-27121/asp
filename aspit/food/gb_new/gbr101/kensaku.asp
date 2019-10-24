<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  備考　　　　　: GBR100をコピー(FC対応)
'*  更新履歴　	  : 2005/04/4 Ver 1.0.0 by nishimura
'*                : 2008/01/11 Ver 8.1.11 新環境バグ対応＊asDisplayMsg追加 by 飯塚
'*                : 2009/06/12 Ver 9.6.12 複数店舗選択機能追加、閉店店舗非表示対応（不要なｿｰｽ削除） by 大庭
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
Dim agstrDateN_F				'対象期間FROM
Dim agstrDateN_T				'対象期間TO
Dim agstrDateG_F				'対象期間月度FROM
Dim agstrDateG_T				'対象期間月度TO
Dim agstrKessanD				'決算日
Dim agstrKessanM				'決算月
dim agintNendoFlg
dim agstrNendo
dim agintGetudoFlg
dim agstrGetudo

'FC対応-sta →→→→→→→→→→→→→→→→→→→
'◆ 変数宣言 ◆
Dim apFcOwnerKigyoCd		'FCｵｰﾅｰ企業CD(ﾛｸﾞｲﾝ企業)
Dim apstrSysDate			'システム日付
Dim apstrDefYear			'システム日付-xTemp日(年)
Dim apstrDefMonth			'システム日付-xTemp日(月)
Dim apstrDefDay				'システム日付-xTemp日(日)

Dim apstrKigyoData()		'企業検索結果データ
Dim aglngKigyoCnt			'企業検索データ総数
Dim apstrKigyoResult		'検索結果フラグ
Dim apstrTenpoData()		'店舗検索結果データ
Dim aglngTenpoCnt			'店舗検索データ総数
Dim apstrTenpoResult		'検索結果フラグ
Dim apstrKessanM			'決算月
Dim apstrKessanD			'決算日
Dim agintTenpoCnt			'店舗数
Dim agstrTenpoInf()			'店舗M
'←←←←←←←←←←←←←←←←←←← FC対応-end

%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = WORK_StyleSheet %>">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();


//年月チェック(プレビューボタン押下時)
function afNengetuChk()
{
	var apFromYear = document.frmKensaku.FromYear.value;
	var apFromMonth = document.frmKensaku.FromMonth.value;
	var apFromDay = document.frmKensaku.FromDay.value;
	var apFromDate = new Date(apFromYear,apFromMonth-1,apFromDay);
	var apToYear = document.frmKensaku.ToYear.value;
	var apToMonth = document.frmKensaku.ToMonth.value;
	var apToDay = document.frmKensaku.ToDay.value;
	var apToDate = new Date(apToYear,apToMonth-1,apToDay);
	
	//対象年月日(From,To)妥当チェック
	<% csChkDate "frmKensaku.FromYear", "frmKensaku.FromMonth", "frmKensaku.FromDay" %>
	<% csChkDate "frmKensaku.ToYear", "frmKensaku.ToMonth", "frmKensaku.ToDay" %>
				     
	//対象年月日(From,To)大小比較チェック
	<% csDatecompare "frmKensaku.FromYear", "frmKensaku.FromMonth", "frmKensaku.FromDay", _
					 "frmKensaku.ToYear","frmKensaku.ToMonth","frmKensaku.ToDay" %>

	//対象年月日(From,To)範囲チェック
	apFromDate.setMonth(apFromDate.getMonth()+1);
	apFromDate.setDate(apFromDate.getDate()-1);

	if ((apFromDate<apToDate)==true){alert("設定可能な日付の範囲を超えています。");return false;}
	
	return true;
}

//店舗検索ウィンドウclose
function afjWinClose(){
	if(window.subWin){
		window.subWin.close();
	}
}	

//-->
</script>


</head>

<%
'変数宣言
Dim aglngKigyoCd				'所属企業コード
Dim aglngTenpoCd				'所属店舗コード
Dim agstrSessionID				'セッションID

Dim agvalTblData()				'検索結果データ
Dim agvalTblCnt					'検索結果データ

Dim agintError					'エラー処理コード
Dim agstrSysDate				'システム日付
Dim i							'カウンタ
Dim agintTenpoKbn				'店舗区分（0：店舗 1:本部）
Dim agstrSql					'SQL文
Dim	agstrDate					'締対象期間開始日

Dim apstrBaseDate               '閉店非表示基点日

	call asMain()

%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/02 Ver 001 版数を001とする  by にしむら
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'FC対応-sta →→→→→→→→→→→→→→→→→→→
	
	'ログイン情報から企業CDを変数に格納
	apFcOwnerKigyoCd = Session("wk_ComCD")
	'システム日付を取得(yyyy/mm/dd)
	apstrSysDate = Left(cfSetDatetime(),10)
	
	'DB接続
	if Not(cfConnectDatabase) then
		call asErrorHTML(99)
		exit sub
	end if

	'FC企業ﾏｽﾀの取得
	if Not(afGetKigyoM) then
		call cfCloseDatabase
		exit sub
	end if
	
	'M_店舗を検索し、データを配列に格納
	if Not(afGetTenpoM) then
		call cfCloseDatabase
		exit sub
	end if
	
	'←←←←←←←←←←←←←←←←←←← FC対応-end
		
	aglngKigyoCd   = Session("wk_ComCD")
	aglngTenpoCd   = Session("wk_BrcCD")
	agstrSessionID = session.SessionID

	call asJavaCheck
	'HTML作成
	call asMakeHTML
	
	'ＤＢ切断
	call cfCloseDatabase		
	
End Sub
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/02 Ver 001 版数を001とする  by にしむら
'*  　　　　　: 2004/02/04 Ver 002 人件費の従業員区分選択機能対応    by toho大森
'************************************************************************
Dim apintYear_First		'年始め
Dim apintYear_Last		'年終わり
Dim aplngIdx			'ループカウンタ
Dim apintYear
Dim apintMonth
Dim apintDay
Dim apstrDate
Dim apstrSQL 
Dim apstrTemp()
Dim apintTemp
Dim apstrTempDay

	'FC対応-sta →→→→→→→→→→→→→→→→→→→
	cgstrSecondValueNm	= "valTenpo"								'仕入先リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtTenpo"									'仕入先リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo"								'仕入先リスト店舗毎カウント JAVA格納配列名
	call csMoveArray(apstrKigyoData,cgintFirst)						'配列セット(企業)
	call csMoveArray(apstrTenpoData,cgintSecond)					'配列セット(店舗)
	call csMakeSecondArray(apstrTenpoResult,aglngKigyoCnt,0,0,1,2)	'Java配列セット

	call csChgSecondListValue
	
    apstrDate = DateAdd("d", -1, DateAdd("m", 1, apstrDefDay))
'    apstrDate = DateAdd("d", -1, DateAdd("m", 1, agstrDate))
	'←←←←←←←←←←←←←←←←←←← FC対応-end
	
    '---ins-sta 2001/11/09 by にしむら
    '年始め、終わりセット
    apintYear_First = DatePart("yyyy", DateAdd("yyyy", -2, apstrDate))
    apintYear_Last = Left(apstrDate, 4)

    'システム年、月セット
    apintYear = CInt(DatePart("yyyy", apstrDefDay))
    apintMonth = Month(apstrDefDay)
    apintDay = Day(apstrDefDay)
    '---ins-end 2001/11/09
    
%>

	<!--HTML本文開始-->
	
	<body onload="csChgSecondListValue(frmKensaku.selTenpo,0,null,false,true,valTenpo,txtTenpo,cntTenpo);
		afGetYoubiFrom();afGetYoubiTo()" onunload="afjWinClose();">	
<!--
<body onload="afGetYoubiFrom();afGetYoubiTo()">
-->
	<form action="../gbr100/crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraPreview">

	<!--検索条件ヘッダ-->
	<table ALIGN="center" WIDTH="470px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = WORK_TABLE_BORDERCOLOR %> 
		 bordercolordark=<% = WORK_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = WORK_TABLE_BORDERCOLORLIGHT %>>
	<!--年月/店舗名 -->
	<tr>
		<td WIDTH="100px" bgcolor="<% = WORK_TABLE_TITLE %>" nowrap>
			<font color="white">対象期間</font>
		</td>

		<td noWrap HEIGHT="20px" bgcolor="<% = WORK_TABLE_FIELD %>" colspan="2">
			<!--年-->
			<select size="1" name="FromYear" style="HEIGHT: 20px; WIDTH: 55px" onchange="afAlterDate();afGetYoubiFrom();afGetYoubiTo()">
			<%
			for aplngIdx = apintYear_First to  apintYear_Last + 1
				if (aplngIdx = apintYear) then	%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			年
			
			<!--月-->
			<select size="1" name="FromMonth" style="HEIGHT: 20px; WIDTH: 40px" onchange="afAlterDate();afGetYoubiFrom();afGetYoubiTo()">
			<%
			for aplngIdx = 1 to  12
		
				if (aplngIdx = apintMonth) then	%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if
			next 
			%>
			</select>
			月
			<!--日-->
			<select size="1" name="FromDay" style="HEIGHT: 20px; WIDTH: 40px" onchange="afAlterDate();afGetYoubiFrom();afGetYoubiTo()">
			<%
			for aplngIdx = 1 to  31
		
				if (aplngIdx = apintDay) then%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if
			next 
			%>
			</select>
			日<font id="YoubiFrom"></font>
			～</br>
			<!--年-->
			<select size="1" name="ToYear" style="HEIGHT: 20px; WIDTH: 55px" onchange="afGetYoubiTo()">
			<%
			for aplngIdx = apintYear_First to  apintYear_Last + 1
				if (aplngIdx = datepart("yyyy",apstrDate)) then	%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			年
			
			<!--月-->
			<select size="1" name="ToMonth" style="HEIGHT: 20px; WIDTH: 40px" onchange="afGetYoubiTo()">
			<%
			for aplngIdx = 1 to  12
		
				if (aplngIdx = month(apstrDate)) then%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if
			next 
			%>
			</select>
			月
			<!--日-->
			<select size="1" name="ToDay" style="HEIGHT: 20px; WIDTH: 40px" onchange="afGetYoubiTo()">
			<%
			for aplngIdx = 1 to  31
		
				if (aplngIdx = day(apstrDate)) then	%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if
			next 
			%>
			</select>
			日<font id="YoubiTo"></font>
		</td>
	</tr>
	<!--従業員区分(社員/PA) --><% '追加 %>
	<tr>
		<td WIDTH="100px" bgcolor="<% = WORK_TABLE_TITLE %>" nowrap>
			<font color="white">従業員区分</font></td>

		<td noWrap HEIGHT="20px" bgcolor="<% = WORK_TABLE_FIELD %>" colspan="2">
			<input type="radio" name="rdoJyugyoKbn" value="1" onclick="hidJyugyoKbn.value=0;" checked>全て
			<input type="radio" name="rdoJyugyoKbn" value="1" onclick="hidJyugyoKbn.value=1;">社員
			<input type="radio" name="rdoJyugyoKbn" value="1" onclick="hidJyugyoKbn.value=2;">ＰＡ
			<input type="hidden" name="hidJyugyoKbn" value="0"></td>
<% 'FC対応-sta →
'	'本部
'	if (agintTenpoKbn = "1") then
' ← FC対応-end %>	

	<!--店舗改頁区分 --><% '追加 %>
	<tr>
		<td WIDTH="100px" bgcolor="<% = WORK_TABLE_TITLE %>" nowrap>
			<font color="white">店舗改頁区分</font></td>

		<td noWrap HEIGHT="20px" bgcolor="<% = WORK_TABLE_FIELD %>" colspan="2">
			<input type="radio" name="rdoBreakKbn" value="1" onclick="hidBreakKbn.value=0;" checked>改頁なし
			<input type="radio" name="rdoBreakKbn" value="1" onclick="hidBreakKbn.value=1;">改頁あり
			<input type="hidden" name="hidBreakKbn" value="0"></td>
	
<% 'FC対応-sta → %>
	<tr>
		<td nowrap bgcolor="<% = WORK_TABLE_TITLE %>">
			<font color="white">企業名(R)</font></td>
		<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>" colspan="2">
			<select size="1" id="KigyoCdList" name="selKigyoList" style="WIDTH:100%" align="left"
			 onchange="csChgSecondListValue(frmKensaku.selTenpo,this.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo);afjWinClose();">
<%
		call csMakeList(apstrKigyoData,0,1,null,false,aglngKigyoCnt)
%>	
				</select></td></tr>
	<tr height="22"> 
		<td width="100px" nowrap bgcolor=<% = WORK_TABLE_TITLE %>><font color=white>店舗</font></td> 
		<td nowrap bgcolor=<% = WORK_TABLE_FIELD %> colspan="1">
			<select name="selTenpo" style="WIDTH:270px" multiple size="3">
<%		call csMakeList(agstrTenpoInf,0,1,null,true,agintTenpoCnt)
%>			</select>			
		</td>
		<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>" align="center" >
			<input type ="button" value="店舗検索" name="btnTenpoSubWin"
			 onclick="asOpenTenpoSubWinS_multiChk()">
		</td>			
	</tr>
<%
'	end if
' ← FC対応-end %>	

	</table>

		<input type="hidden" name="hidUserId" value="<% = Session("LogonID") %>">
		<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
		<input type="hidden" name="hidTenpoCd" value="<% = aglngTenpoCd %>">
		<input type="hidden" name="hidSessionId" value="<% = agstrSessionID %>">
		<% 'FC対応-sta → %>
		<input type="hidden" name="hidTenpoKbn" value="1">
		<!--
		<input type="hidden" name="hidTenpoKbn" value="<% = agintTenpoKbn %>">
		-->
		<% ' ← FC対応-end %>	
		<input type="hidden" name="hidMonth" value="<%= left(agstrGetudo,7) %>"> 
	</form>
	</body>

	</html>
<%

	'複数店舗選択用ｻﾌﾞｳｨﾝﾄﾞｳOPEN関数書き出し
	call csOpenTenpoSubWinS_multiChk()

End Sub
%>

<%

sub asJavaCheck
'************************************************************************
'*  関数名　　: sub asJavaCheck() 
'*  版数　　　: 001
'*  機能概要　: Java制御
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/09/09 Ver 001 版数を001とする  by 宮城
'************************************************************************
%>
<script language="javascript">
<!--
//曜日名表示
function afGetYoubiFrom()
{
	<% csGetDayname "document.frmKensaku.FromYear", _
					"document.frmKensaku.FromMonth", _
					"document.frmKensaku.FromDay","YoubiFrom" %>
	return true;
}
function afGetYoubiTo()
{
	<% csGetDayname "document.frmKensaku.ToYear", _
					"document.frmKensaku.ToMonth", _
					"document.frmKensaku.ToDay","YoubiTo" %>
	return true;
}

function afAlterDate()
{	
	//From日付の変更にともないTo日付を算出
	var apYear = document.frmKensaku.FromYear.value;
	var apMonth = document.frmKensaku.FromMonth.value;
	var apDay = document.frmKensaku.FromDay.value;
	var apDate = new Date(apYear,apMonth,apDay);
	
	//From年月日に１月プラス  getMonth():(1～12) setMonth():(0～11) 
	//９月の設定なら、９月を取得するとgetMonth()=9、９月に設定する場合はsetMonth()=8
	apDate.setMonth(eval(apDate.getMonth()),apDate.getDate());
	//From年月日に１日プラス 上記と同じ考え
	apDate.setDate(apDate.getDate());
	
	document.frmKensaku.ToYear.value = apDate.getUTCFullYear();
	document.frmKensaku.ToMonth.value  = apDate.getUTCMonth() + 1;
	document.frmKensaku.ToDay.value = apDate.getUTCDate();
	
	return true;
}

//店舗検索ｻﾌﾞｳｲﾝﾝﾄﾞｳOPEN	
function asOpenTenpoSubWinS_multiChk(){

	var jKigyoCd
	switch(Number(frmKensaku.selKigyoList.value)){
	case 0:
		jKigyoCd='';
		break;
	default:
		jKigyoCd=frmKensaku.selKigyoList.value;
		break;
	}
	csOpenTenpoSubWinS_multiChk('frmKensaku.selTenpo',<%=apFcOwnerKigyoCd%>,'<%=apstrBaseDate%>',0,1,jKigyoCd,undefined,12)
}


-->
</script>
<%
end sub

Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/02 Ver 001 版数を001とする  by にしむら
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = agintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>

<%
function afGetKigyoM()
'************************************************************************
'*  関数名　　	: afGetKigyoM() 
'*  版数　　　	: 001
'*  機能概要　	: 検索条件の企業データ取得
'*  引数　　　	: 無し
'*  戻り値　　	: True : 成功  False : 失敗
'*  備考　　　	: 
'*  更新履歴　	: 2005/03/25 Ver 001 版数を001とする by nishimura
'*              : 2009/06/12 Ver 9.6.12 FCｼﾞｰ時、企業「選択なし」追加 by 大庭
'*              : 2010/2/24 Ver 10.2.24 帳票SVF対応、FCR・SVR対応 By 大庭
'************************************************************************
Dim xSql 
Dim xTempDay
Dim xTempData()
Dim xTemp
		
	afGetKigyoM = false	'戻値初期化
	
'	'SQL文作成
'	xSql = "SELECT M_企業.企業CD AS 企業CD,M_企業.企業略称,決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業"
'	xSql = xSql & " INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & ") FC_店舗"
'	xSql = xSql & " ON M_企業.企業CD=FC_店舗.企業CD"
'	xSql = xSql & " LEFT JOIN M_企業修正" 
'	xSql = xSql & " ON M_企業.企業CD=M_企業修正.企業CD" 
'	xSql = xSql & " GROUP BY "
'	xSql = xSql & " M_企業.企業CD,M_企業.企業略称,決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ"
'	xSql = xSql & " union select -99 as 企業CD,'選択なし',0,0,0,0 "
'	xSql = xSql & " ORDER BY 1" 
'
'	'検索データの取得
'	'apstrKigyoResult = cfMkArraySearchData(xSql,aglngKigyoCnt,apstrKigyoData,false)	


	xSql = " SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD=" & apFcOwnerKigyoCd
	select case cfMkArraySearchData(xSql,xTemp,xTempData,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetTenpoM(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr101")
		call asDisplayMsg(99)
		exit function
	end select

	apstrDefDay = Format(apstrSysDate,"yyyy/mm/dd")
	call csGetGetudo(apstrDefDay,xTempData(0,0),xTempData(1,0),apstrDefMonth)	'月度取得
	call csGetGetudoDate(apstrDefMonth,xTempData(0,0),xTempData(1,0),apstrBaseDate,xTempDay) '月度開始日取得
	
	apstrKigyoResult = cfGetKigyoR(apFcOwnerKigyoCd, apstrBaseDate, 9, aglngKigyoCnt, apstrKigyoData, false)
	select case apstrKigyoResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(1)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call asDisplayMsg(99)
		call csOutputLogTxt(err.number, "afGetKigyoM(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr101")
		exit function
	case SQL_SUCCESS
		'if aglngKigyoCnt = 1 then
		'	call asDisplayMsg(1)
		'	exit function		
		'end if
	end select

	'決算日を求める
'	apstrKessanM = cfZeroFmt(apstrKigyoData(2,1),2)	'決算月
'	apstrKessanD = cfZeroFmt(apstrKigyoData(3,1),2)	'決算日
'	agintNendoFlg = cint(apstrKigyoData(4,1))		'年度ﾌﾗｸﾞ
'	agintGetudoFlg = cint(apstrKigyoData(5,1))		'月度ﾌﾗｸﾞ
'
'	apstrDefDay = Format(apstrSysDate,"yyyy/mm/dd")
'	'初期表示月度を検索
'	call csGetGetudo(apstrDefDay,apstrKessanD,agintGetudoFlg,apstrDefMonth)
'	'初期表示年度を検索
'	apstrDefYear = cfGetTaisyoNendo(apstrDefMonth,apstrKessanM,apstrKessanD,agintNendoFlg,agintGetudoFlg)
	
	afGetKigyoM = true	'戻値セット
	
end function

function afGetTenpoM()
'************************************************************************
'*  関数名　　	: afGetTenpoM() 
'*  版数　　　	: 001
'*  機能概要　	: 検索条件の店舗データ取得
'*  引数　　　	: 無し
'*  戻り値　　	: True : 成功  False : 失敗
'*  備考　　　	: 
'*  更新履歴	: 2004/05/18 Ver 001 版数を001とする  by 山村
'*              : 2009/06/12 Ver 9.6.12 複数店舗選択機能追加、閉店店舗非表示対応 by 大庭
'************************************************************************
Dim xSql	
	
Dim xTempDay
Dim xTempData()
Dim xTemp
Dim xTempGatsudo
Dim xSysDate
	
	afGetTenpoM = false		'戻り値初期化

'	xSql = " SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD=" & apFcOwnerKigyoCd
'	select case cfMkArraySearchData(xSql,xTemp,xTempData,false)
'	case SQL_NG
'	'エラー
'		call csOutputLogTxt(err.number, "afGetTenpoM(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr101")
'		call asDisplayMsg(99)
'		exit function
'	end select
'
'	xSysDate = Format(apstrSysDate,"yyyy/mm/dd")
'
'	call csGetGetudo(xSysDate,xTempData(0,0),xTempData(1,0),xTempGatsudo)	'月度取得
'	call csGetGetudoDate(xTempGatsudo,xTempData(0,0),xTempData(1,0),apstrBaseDate,xTempDay) '月度開始日取得
	
	
'	'SQL文作成
'	xSql = " SELECT -99,RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4),店舗名称"
'	xSql = xSql & " FROM M_店舗 "
'	xSql = xSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
'	xSql = xSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"			
'	xSql = xSql & " WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & " AND 店舗区分=0"
'	xSql = xSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
'	xSql = xSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
'	xSql = xSql & " ELSE '9999/99/99' END)>='" & apstrBaseDate & "'"		
'	xSql = xSql & " UNION "
'	xSql = xSql & " SELECT M_店舗.企業CD,RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4),店舗名称"
'	xSql = xSql & " FROM M_店舗 "
'	xSql = xSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
'	xSql = xSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"		
'	xSql = xSql & " WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & " AND 店舗区分=0"
'	xSql = xSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
'	xSql = xSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
'	xSql = xSql & " ELSE '9999/99/99' END)>='" & apstrBaseDate & "'"		
'	xSql = xSql & " ORDER BY 1,2"
'
'	'検索データの取得
'	apstrTenpoResult = cfMkArraySearchData(xSql,aglngTenpoCnt,apstrTenpoData,false)	

	apstrTenpoResult = cfGetTenpoR(apFcOwnerKigyoCd, apstrBaseDate, 9, aglngTenpoCnt, apstrTenpoData, false)
	select case apstrTenpoResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(1)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call asDisplayMsg(99)
		call csOutputLogTxt(err.number, "afGetTenpoM(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr101")
		exit function
	end select
	
	afGetTenpoM = true		'戻り値セット
	
end function
%>
<%
Sub asDisplayMsg(xErr)
'************************************************************************
'*  関数名　　: Sub asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/01/11 Ver 001 版数を001とする  by 飯塚
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "../gbr100/error.asp?errorCd=<% = xErr %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>

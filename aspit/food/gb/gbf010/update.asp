<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : update.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 登録画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/07/24 Ver 001 版数を001とする  by 田中
'*  更新履歴　　　: 2002/02/07 Ver 002 応援先検索時の店舗CDの受け渡しを修正  by 宮城
'*  更新履歴　　　: 2002/02/07 Ver 002 応援先・応援元を同じフォーマットに修正  by 宮城
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = WORK_STYLESHEET %>">
<script language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//曜日名表示
function afGetYoubi()
{
	if (Number(document.frmNyuryoku.hidDay.value)>Number(document.frmNyuryoku.hidShime.value)){
		document.frmNyuryoku.hidYear.value=document.frmNyuryoku.hidMonthS.value.substr(0,4);
		document.frmNyuryoku.hidMonth.value=document.frmNyuryoku.hidMonthS.value.substr(5,2);}
	else{
		document.frmNyuryoku.hidYear.value=document.frmNyuryoku.hidMonthE.value.substr(0,4);
		document.frmNyuryoku.hidMonth.value=document.frmNyuryoku.hidMonthE.value.substr(5,2);}
	
	<% csGetDayname "document.frmNyuryoku.hidYear", _
					"document.frmNyuryoku.hidMonth", _
					"document.frmNyuryoku.hidDay","Youbi" %>
	return true;
}
//登録ボタン押下時データ処理
function afTourokuChk()
{	
	//選択年月日妥当チェック
	if (afChkDate(document.frmNyuryoku.hidYear,document.frmNyuryoku.hidMonth,document.frmNyuryoku.hidDay)==false){return false};
	//社員
	if ((document.frmNyuryoku.hidSyainCd.value!="")==false){
	alert("社員が選択されていません")
	return false};

	//登録確認
	<% csAskAdd "document.frmNyuryoku.hidDay" %>
	//値を取得
	document.frmNyuryoku.hidPhase.value=0;
	document.frmNyuryoku.hidExeFlg.value=0;
	return true;
}
//更新ボタン押下時データ処理
function afKousinChk()
{	
	//if ((parent.fraList.frmSearch.hidselOuen.value==1)==true){
	<% csAskEdit "document.frmNyuryoku.selBusyoList" %>
	//}
	//else{
	//更新確認
	//<%' csAskEdit "document.frmNyuryoku.selTenpoList" %>//}
	//値を取得
	document.frmNyuryoku.hidPhase.value=0;
	document.frmNyuryoku.hidExeFlg.value=1;
	return true;
}

//削除ボタン押下時データ処理
function afSakujyoChk()
{	
	//if ((parent.fraList.frmSearch.hidselOuen.value==1)==true){
	//削除確認
	<% csAskDel "document.frmNyuryoku.selBusyoList" %>
	//}
	//else{
	//削除確認
	//<%' csAskDel "document.frmNyuryoku.selTenpoList" %>//}
	//値を取得
	document.frmNyuryoku.hidPhase.value=0;
	document.frmNyuryoku.hidExeFlg.value=2;
	return true;
}

//日付妥当チェック
function afChkDate(xYearCtlNm,xMonthCtlNm,xDayCtlNm)
{
	var xYear = xYearCtlNm.value;
	var xMonth = xMonthCtlNm.value;
	var xDay = xDayCtlNm.value;
	var xDate = new Date(xYear,xMonth-1,xDay);
	var chkMonth
		
	chkMonth = xDate.getMonth();
	if (xMonth-1 != chkMonth){
		alert("日付の設定が誤っています");
		if(xDayCtlNm.disabled == false){
			xDayCtlNm.focus();
		}
		return false;
	}
	return true;	
}
-->
</script>
</head>

<%
	
	'◆ 変数宣言 ◆
	Dim aglngKigyoCd			'引継企業CD
	Dim aglngMotoTenpoCd		'引継店舗CD(所属店舗)
	Dim aglngSakiTenpoCd
	Dim agintKensu				'引継表示件数
	Dim agintHyoji				'引継表示条件
	Dim aglngYear				'引継年月(年)
	Dim aglngMonth				'引継年月(月)
	
	Dim aglngSyainCd			'選択社員CD
	Dim agstrDate				'選択年月日
	
	Dim agstrKaisi				'選択開始時刻
	Dim agstrDefKaisi			'開始時間(初期値)
	Dim aglngKaisiH				'開始時刻(時)
	Dim aglngKaisiM				'開始時刻(分)
	Dim aglngKaisi				'開始時間
	
	Dim agstrSyuryo				'選択終了時刻
	Dim aglngSyuryoH			'終了時刻(時)
	Dim aglngSyuryoM			'終了時刻(分)
	Dim aglngSyuryo				'終了時間
	
	Dim agstrMonthS				'月度始め
	Dim agstrMonthE				'月度末日
	Dim agstrShimeMonthS		'月度始め
	Dim agstrShimeMonthE		'月度末日
	Dim agstrGetudo				'月度
	
	Dim agstrOuenData()			'応援F検索結果データ
	Dim aglngOuenTotalData		'応援F検索データ総数

	Dim agstrSyainData()		'社員検索結果データ
	Dim aglngSyainTotalData		'社員検索データ総数
	
	Dim agstrTenpoData()		'店舗検索結果データ
	Dim aglngTenpoTotalData		'店舗検索データ総数
	
	Dim agstrBusyoData()		'部署検索結果データ
	Dim aglngBusyoTotalData		'部署検索データ総数
	
	Dim agstrResultFlg			'検索結果フラグ
	
	Dim agintPhase				'フェイズ【0:登録 1:更新】
	Dim agintExeFlg				'実行フラグ【0:登録 1:更新 2:削除 99:未実行】
	
	
	Const PHASE_ADD = 0			'登録フェイズ
	Const PHASE_UPD = 1			'更新フェイズ
	
	Dim agstrSyukkin			'出勤時間
	Dim agstrTaikin				'退勤時間
	
	Dim agstrShimeM				'勤怠締済月
	Dim agstrGetudoSDay			'月度初日
	Dim agstrGetudoEDay			'月度最終日 
	
	Dim agintShimeDay
	
	Dim agintSyainKbn
	
	'----02/01/11 miyagi
	Dim agintradioOuen			'応援先or応援元
	Dim agstrResultFlg_Syain	'社員検索戻り値
	Dim agMotoTenpoMei			'応援元店舗名
	Dim agSakiTenpoMei
	Dim Xsql
	'----
	
	'メイン
	call asMain

Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/24 Ver 001 版数を001とする  by 田中
'************************************************************************
Dim apstrTemp()
Dim apintTemp
Dim apstrToday
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	
	'◆ データを変数に格納 ◆
	'引継企業CD
	aglngKigyoCd = Session("wk_ComCD")
	'引継店舗CD
	aglngMotoTenpoCd = Request("hidTenpoList")
	'引継社員CD
	aglngSyainCd = Request("hidSyainCd")
	'引継件数
	agintKensu = cint(Request("selHyoujiKensuList"))
	'引継表示
	agintHyoji = cint(Request("hidHyoji"))
	'引継年月(年)
	aglngYear = Request("hidYear")
	'引継年月(月)
	aglngMonth = Request("hidMonth")
	'フェイズ	
	agintPhase = cint(Request("hidPhase"))
	'実行フラグ
	agintExeFlg = cint(Request("hidExeFlg"))
	'引継社員区分
	agintSyainKbn = Request("hidselSyain")
	
	agintShimeDay = Request("hidShime")
	
	'---02/01/11 miyagi
	'引継入力店舗
	agintradioOuen = request("hidselOuen")
	'---
	
	'開始時間
	agstrDefKaisi = Request("hidKaisi")
	'選択年月日を求める
	agstrDate = cfFormatDate(Request("hidYear"),Request("hidMonth"),Request("hidDay"))
	
	agstrGetudo = Request("hidGetudo")
	
	'02/02/07	miyagi
	aglngSakiTenpoCd = request("hidSaki")
	if request("hidkbn") = "0" and agintPhase = PHASE_ADD then
		aglngSakiTenpoCd = Request("hidTenpoList")
	end if
	'----------------
	
	if agintSyainKbn="0" or agintSyainKbn="" then
		xStr = "SELECT 締年月度 FROM B_勤怠締F WHERE 企業CD = " & aglngKigyoCd
	else
		xStr = "SELECT 締年月度PA FROM B_勤怠締F WHERE 企業CD = " & aglngKigyoCd
	end if
	select case cfMkArraySearchData(xStr,apintTemp,apstrTemp,true)
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit sub
	case SQL_SUCCESS
		agstrShimeM=apstrTemp(0,0)
	end select
	
	if agstrShimeM="" then
		agstrShimeM="1900/01"
	end if

	if agintSyainKbn="0" or agintSyainKbn="" then
		xStr = "SELECT 締日,月度ﾌﾗｸﾞ,日付切替時刻 FROM M_勤怠基本 WHERE 企業CD = " & aglngKigyoCd
	else
		xStr = "SELECT 締日PA,月度ﾌﾗｸﾞPA,日付切替時刻 FROM M_勤怠基本 WHERE 企業CD = " & aglngKigyoCd
	end if
	select case cfMkArraySearchData(xStr,apintTemp,apstrTemp,true)
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit sub
	case SQL_DATA_NONE,SQL_DATA_DEL
	'検索データ無し
		call asErrorHTML(2)
		exit sub
	end select

	agintShimeDay=cint(apstrTemp(0,0))
	'月度初/月度末を求める
    call csGetGetudoDate(agstrShimeM,agintShimeDay,cint(apstrTemp(1,0)),agstrShimeMonthS,agstrShimeMonthE)	'月度開始日･終了日取得
	'月度初/月度末を求める
    call csGetGetudoDate(agstrGetudo,agintShimeDay,cint(apstrTemp(1,0)),agstrMonthS,agstrMonthE)	'月度開始日･終了日取得
	
	if agstrShimeM>=agstrGetudo then
		call asErrorHTML(17)
		exit sub
	end if

	'◆ メイン処理 ◆
	'実行フラグが「99:未実行」以外の場合
	if agintExeFlg <> 99 then
		'実行処理
		if afExecuteDone() = false then exit sub
		call asKoushinHTML
	else
		if Request("chkError")="on" and agintPhase = PHASE_ADD then
			call asErrorHTML(15)
			exit sub
		end if
		
		'◆ データを配列に格納 ◆
		'M_社員を検索し、データを配列に格納
		if afGet_SyainM() = false then exit sub
		'M_部署を検索し、データを配列に格納
		if afGet_BusyoM() = false then exit sub	
		'M_店舗を検索し、データを配列に格納
		if afGet_TenpoM() = false then exit sub
		
		'if agintradioOuen = 1 then
			'-----店舗第１階層
			call csMoveArray(agstrTenpoData,cgintFirst)							'配列セット(応援元店舗)
			'-------------店舗第２階層
			cgstrSecondValueNm	= "valSyain"									'名称リストボックスVALUE JAVA格納配列名
			cgstrSecondTextNm	= "txtSyain"									'名称リストボックスTEXT JAVA格納配列名
			cgstrSecondCountNm	= "cntSyain"									'名称リスト社員毎カウント JAVA格納配列名
			call csMoveArray(agstrSyainData,cgintSecond)						'配列セット(社員)
			call csMakeSecondArray(agstrResultFlg_Syain,aglngTenpoTotalData,0,0,1,2)	'Java配列セット
			call csResetSel
			'関数呼出
			call csChgSecondListValue()
			'if agintPhase <> PHASE_ADD then
			if asGetMotoTenpo() = false then exit sub
			'end if
		'end if
		if agintPhase = 0 then
			redim agstrOuenData(6,0)
			agstrOuenData(0,0)=0
			agstrOuenData(1,0)=agstrMonthS
			agstrOuenData(2,0)=0
			agstrOuenData(3,0)=0
			agstrOuenData(4,0)="00:00"
			agstrOuenData(5,0)="00:00"
			agstrOuenData(6,0)=""
		else
			'データベース接続
			if not(cfConnectDatabase) then
				call asErrorHTML(99)	
				exit sub
			end if
			if afOuenFChk() = false then exit sub
			'データベース接続解除
			call cfCloseDatabase			
		end if
		
		'入力画面表示
		call asNyuryokuHTML	
	end if
	
end sub
%>

<%
Sub asKoushinHTML()
'************************************************************************
'*  関数名　　: Sub asKoushinHTML() 
'*  版数　　　: 001
'*  機能概要　: ﾃﾞｰﾀ更新後処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/08/28 Ver 001 版数を001とする  by 山村
'************************************************************************
%>

<body onload="frmMeisai.submit();frmMeisai.action='update.asp';frmMeisai.target='fraUpdate';frmMeisai.submit();">	
<!--<body onload="parent.fraMeisai.frmMeisai.submit();">-->
	<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="selHyoujiKensuList" value="<% = agintKensu %>">			<!--表示件数-->
		<input type="hidden" name="hidHyoji" value="<% = agintHyoji %>">					<!--表示条件-->
		<input type="hidden" name="hidTenpoList" value="<% = request("hidTenpoList") %>">			<!--店舗CD(所属店舗)-->
		<input type="hidden" name="hidYear" value="<% = aglngYear %>">						<!--年月(年)-->		
		<input type="hidden" name="hidMonth" value="<% = aglngMonth %>">					<!--年月(月)-->
		<input type="hidden" name="hidGetudoFlg" value="<% = Request("hidGetudoFlg") %>">	<!--月度ﾌﾗｸﾞ-->		
		<input type="hidden" name="hidGetudo" value="<% = agstrGetudo %>">					<!--月度-->		
		<input type="hidden" name="hidselSyain" value="<%=agintSyainKbn%>">	
		<input type="hidden" name="hidShime" value="<% = agintShimeDay %>">			<!--締日-->		
		<input type="hidden" name="hidPhase" value="0">										<!--フェイズ(0:登録)-->
		<input type="hidden" name="hidExeFlg" value="99">									<!--実行フラグ(99：未実行)-->
		<input type="hidden" name="chkError" value="<% = Request("chkError") %>">			<!--エラーのみ表示-->
		<input type="hidden" name="hidselOuen" value=<%= request("hidselOuen") %>>
		<input type="hidden" name="hidSaki" value="<%=request("hidSaki")%>">				<!--02/02/07作成 宮城-->
		<input type="hidden" name="hidKbn" value="<% =request("hidKbn")%>">
	</form>
</body>
</html>
	
<%	
End Sub
%>
<%
Sub asNyuryokuHTML()
'************************************************************************
'*  関数名　　: Sub asNyuryokuHTML() 
'*  版数　　　: 001
'*  機能概要　: 入力画面表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/24 Ver 001 版数を001とする  by 田中
'************************************************************************
	
Dim apintIdx			'ループカウンタ
Dim aplngIdxT			'ループカウンタ(店舗データ)
Dim apstrOnload			'ｵﾝﾛｰﾄﾞ時ｊａｖａ
	
	'HTML文作成
	%>
	
	<%'登録の場合%>
	<%if agintPhase = PHASE_ADD then
		apstrOnload = "afGetYoubi();document.frmNyuryoku.hidDay.focus();"
	else 
		apstrOnload = "document.frmNyuryoku.selBusyoList.focus();"
	end if
	%>
<%'if agintradioOuen = 0 then%>
	<!--<body onload="<%=apstrOnload%>">	-->
<%'else%>
	<%if agintPhase = PHASE_ADD then%>
		<%if request("hidkbn") = "0" and agintradioOuen = 0 then%>
		<body onload="<%=apstrOnload%>">
		<%else%>
		<body onload="<%=apstrOnload%>
			csChgSecondListValue(frmNyuryoku.hidSyainCd,frmNyuryoku.selTenpoList.selectedIndex,null,false,false,valSyain,txtSyain,cntSyain);">
		<%end if%>
	<%else%>
		<body onload="<%=apstrOnload%>">	
	<%end if%>
<%'end if%>
	<center><%=Xsql%>
	<form action="update.asp" method="post" name="frmNyuryoku" target="fraUpdate" onsubmit="return false">
	
	<table width="760px" align="center" border="1" cellspacing="1" cellpadding="1" 
		   bordercolor		="<% = WORK_TABLE_BORDERCOLOR %>" 
		   bordercolordark	="<% = WORK_TABLE_BORDERCOLORDARK %>" 
		   bordercolorlight	="<% = WORK_TABLE_BORDERCOLORLIGHT %>">
		   
		<!--見出し部-->
		<tr height="22px">
		<%if agintPhase = PHASE_ADD then%>
			<td nowrap width="80px" align="center" bgcolor="<% = WORK_TABLE_TITLE %>">
				<font color="white">日</font></td>
		<%else%>
			<td nowrap width="40px" align="center" bgcolor="<% = WORK_TABLE_TITLE %>">
				<font color="white">日付</font></td>
			<td nowrap width="40px" align="center" bgcolor="<% = WORK_TABLE_TITLE %>">
				<font color="white">曜日</font></td>
		<%end if%>
		<%'if agintradioOuen = 0 then%>
			<!--<td nowrap width="110px" align="center" bgcolor="<% = WORK_TABLE_TITLE %>">
				<font color="white">従業員名</font></td>
			<td nowrap width="130px" align="center" bgcolor="<% = WORK_TABLE_TITLE %>">
				<font color="white">応援先店舗名</font></td>-->
		<%'else%>
			<td nowrap width="135px" align="center" bgcolor="<% = WORK_TABLE_TITLE %>">
				<font color="white">応援元店舗名</font></td>
			<td nowrap width="110px" align="center" bgcolor="<% = WORK_TABLE_TITLE %>">
				<font color="white">従業員名</font></td>			
			<td nowrap width="135px" align="center" bgcolor="<% = WORK_TABLE_TITLE %>">
				<font color="white">応援先店舗名</font></td>
		<%'end if%>
			<td nowrap width="85px" align="center" bgcolor="<% = WORK_TABLE_TITLE %>">
				<font color="white">応援先部署名</font></td>
			<td nowrap width="90px" align="center" bgcolor="<% = WORK_TABLE_TITLE %>">
				<font color="white">開始時刻</font></td>
			<td nowrap width="90px" align="center" bgcolor="<% = WORK_TABLE_TITLE %>">
				<font color=white>終了時刻</font></td>
			<td nowrap width="35px" align="center" bgcolor="<% = WORK_TABLE_FIELD %>" rowspan=2>
		<%if agintPhase = PHASE_ADD then%>
			<input type="button" value="登録" style="HEIGHT: 22px; WIDTH: 40px"
				id="button1" name="btnTouroku" onclick="if(afTourokuChk()){frmNyuryoku.submit();}">
		
		<%'更新・削除の場合%>
		<%else%>
			<input type="button" value="更新" style="HEIGHT: 22px; WIDTH: 40px"
				id="button2" name="btnKousin" onclick="if(afKousinChk()){frmNyuryoku.submit();}"><br>
			<input type="button" value="削除" style="HEIGHT: 22px; WIDTH: 40px"
				id="button3" name="btnSakujyo" onclick="if(afSakujyoChk()){frmNyuryoku.submit();}">
		<%end if%>
				</td></tr>
		<!--明細部-->
		<tr bgcolor="<% = WORK_TABLE_FIELD %>" height="22px">
			<!--日-->
			<%'登録の場合%>
			<%if agintPhase = PHASE_ADD then%>
				<td nowrap>
					<select size="1" id="DayList" name="hidDay" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubi();">
					<%
						for apintIdx = 1 to  31
							if apintIdx = DatePart("d",agstrMonthS) then	'システム日%>
								<option value="<% = apintIdx %>" selected><% = apintIdx %></option><%
							else
								%><option value="<% = apintIdx %>"><% = apintIdx %></option><%
							end if			
						next 
					%>
					</select>日&nbsp;<font id="Youbi"></font></td>
			<%'更新・削除の場合%>
			<%else%>
				<td nowrap align="right">
					<input type="hidden" name="hidDay" value="<% = cint(right(agstrOuenData(1,0),2)) %>"><% = cint(right(agstrOuenData(1,0),2)) %></td>
				<td nowrap align="center"><% = Format(agstrOuenData(1,0),"aaa") %></td>
			<%end if%>
	<%'if agintradioOuen = 0 then%>
			<!--社員名-->
			<!--<%'登録の場合%>
			<%'if agintPhase = PHASE_ADD then%>
				<td nowrap>
					<select size="1" id="SyainCdList" name="hidSyainCd" style="WIDTH:100%">
					<%
						call csMakeList(agstrSyainData,0,1,0,False,aglngSyainTotalData)
					%>
					</select>
					<input type="hidden" name="hidSyainTotalData" value="<% = aglngSyainTotalData %>"></td>
				
			<%'更新・削除の場合%>
			<%'else%>
				<td nowrap>
					<input type="hidden" name="hidSyainCd" value="<% = agstrOuenData(0,0) %>"><% = agstrOuenData(6,0) %></td>
			<%'end if%>
			
			店舗名
			<td nowrap>
				<select size="1" id="TenpoCdList" name="selTenpoList" style="WIDTH:100%">
				<%
					call csMakeList(agstrTenpoData,0,1,agstrOuenData(2,0),False,aglngTenpoTotalData)
				%>	
				</select></td>-->
	<%'else%>
	
		<!--応援元店舗名-->
			<%'登録の場合%>
			<%if agintPhase = PHASE_ADD then%>
				<%if request("hidKbn") = "0" and agintradioOuen = "0" then%>
					<td nowrap>
						<input type="hidden" name="selTenpoList" value="<% = aglngMotoTenpoCd %>"><% = agMotoTenpoMei %></td>
				<%else%>
					<td >
						<select size="1" id="TenpoCdList" name="selTenpoList" style="WIDTH:100%" 
						onchange="csChgSecondListValue(SyainCdList,TenpoCdList.selectedIndex,null,false,false,valSyain,txtSyain,cntSyain);">
						<%
							call csMakeList(agstrTenpoData,0,1,aglngMotoTenpoCd,False,aglngTenpoTotalData)
						%>	
						</select></td>
				<%end if%>	
			<%'更新・削除の場合%>
			<%else%>
				<td nowrap>
					<input type="hidden" name="selTenpoList" value="<% = aglngMotoTenpoCd %>"><% = agMotoTenpoMei %></td>
			<%end if%>
		<!--社員名-->
			<%'登録の場合%>
			<%if agintPhase = PHASE_ADD then%>
				<td nowrap>
					<select size="1" id="SyainCdList" name="hidSyainCd" style="WIDTH:100%">
					<%
						call csMakeList(agstrSyainData,1,2,0,False,aglngSyainTotalData)
					%>
					</select>
					<input type="hidden" name="hidSyainTotalData" value="<% = aglngSyainTotalData %>"></td>
				
			<%'更新・削除の場合%>
			<%else%>
				<td nowrap>
					<input type="hidden" name="hidSyainCd" value="<% = agstrOuenData(0,0) %>"><% = agstrOuenData(6,0) %></td>
			<%end if%>
		<!--応援先店舗名-->
			<%'登録の場合%>
			<%if agintPhase = PHASE_ADD then%>
				<%if request("hidKbn") = "0" and agintradioOuen = 1 then%>
					<td nowrap>
						<input type="hidden" name="selSakiTenpo" value="<% = aglngSakiTenpoCd %>"><% = agSakiTenpoMei %></td>
				<%else%>
					<td >
						<select size="1" id="SakiTenpoCdList" name="selSakiTenpo" style="WIDTH:100%">
						<%
							call csMakeList(agstrTenpoData,0,1,aglngMotoTenpoCd,False,aglngTenpoTotalData)
						%>	
						</select></td>
				<%end if%>
			<%'更新・削除の場合%>
			<%else%>
				<td nowrap>
					<input type="hidden" name="selSakiTenpo" value="<% = aglngSakiTenpoCd %>"><% = agSakiTenpoMei %></td>
			<%end if%>
	<%'end if%>
			<!--部署名-->
			<td nowrap>
				<select size="1" id="BusyoCdList" name="selBusyoList" style="WIDTH:100%">
				<%
					call csMakeList(agstrBusyoData,0,1,agstrOuenData(3,0),False,aglngBusyoTotalData)
				%>	
				</select></td>
			
			<!--開始時間-->
			<td nowrap align="center">
				<select size="1" name="selKaisiHList" style="WIDTH:40px">
				<%
					call asListBox_Time(0,agstrOuenData(4,0))
				%>
				</select>：
				<select size="1" name="selKaisiMList" style="WIDTH:40px">
				<%
					call asListBox_Time(1,agstrOuenData(4,0))
				%>
				</select>
				<input type="hidden" name="hidDefTime" value="<% = agstrOuenData(4,0) %>"></td>
			
			<!--終了時間-->
			<td nowrap align="center">
				<select size="1" name="selSyuryoHList" style="WIDTH:40px">
				<%
					call asListBox_Time(0,agstrOuenData(5,0))
				%>
				</select>：
				<select size="1" name="selSyuryoMList" style="WIDTH:40px">
				<%
					call asListBox_Time(1,agstrOuenData(5,0))
				%>
				</select></td></tr>		
	</table>
	<br>
		<!--ボタン部-->
		<%'登録の場合%>
		<input type="hidden" name="hidTenpoList" value="<% = Request("hidTenpoList") %>">			<!--店舗CD(所属店舗)-->
		<input type="hidden" name="hidYear" value="<% = aglngYear %>">			<!--年月(年)-->		
		<input type="hidden" name="hidMonth" value="<% = aglngMonth %>">		<!--年月(月)-->
	
		<input type="hidden" name="hidGetudoFlg" value="<% = Request("hidGetudoFlg") %>">	<!--月度ﾌﾗｸﾞ-->		
		<input type="hidden" name="hidGetudo" value="<% = agstrGetudo %>">					<!--月度-->
		<input type="hidden" name="hidShime" value="<% = agintShimeDay %>">			<!--締日-->		
		<input type="hidden" name="hidMonthS" value="<% = agstrMonthS %>">					<!--月度始め-->
		<input type="hidden" name="hidMonthE" value="<% = agstrMonthE %>">					<!--月度末日-->
	
		<input type="hidden" name="hidKensakuHoukou" value="<% = Request("hidKensakuHoukou") %>">		<!--検索方向-->
		<input type="hidden" name="hidRcdNumber" value="<% = Request("hidRcdNumber") %>">				<!--表示先頭位置-->
		<input type="hidden" name="selHyoujiKensuList" value="<% = Request("selHyoujiKensuList") %>">	<!--表示件数-->
		<input type="hidden" name="hidHyoji" value="<% = Request("hidHyoji") %>">						<!--表示-->
		<input type="hidden" name="hidPhase">															<!--フェイズ-->
		<input type="hidden" name="hidExeFlg">															<!--実行フラグ-->
		<input type="hidden" name="hidselSyain" value="<%=agintSyainKbn%>">	
		<input type="hidden" name="hidselOuen" value="<%= agintradioOuen %>">														
		<input type="hidden" name="chkError" value="<% = Request("chkError") %>">			<!--エラーのみ表示-->
		<input type="hidden" name="hidSaki" value="<%=request("hidSaki")%>">	<!--02/02/07作成 宮城-->
		<input type="hidden" name="hidKbn" value="<% = request("hidKbn") %>">
	</form>
	</center>
</body>

</html>
	
<%	
End Sub
%>
<%
function asGetMotoTenpo()
'************************************************************************
'*  関数名　　    : Sub asGetMotoTenpo
'*  版数　　　    : 001
'*  機能概要　    : 応援元取得
'*  引数　　　    : 
'*  戻り値　　    : 
'*  備考　　　    : 
'*  更新履歴　    : 2002/01/11 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apTemp
	asGetMotoTenpo = false
	
	'02/02/07	登録時チェック
	'02/05/21   更新・削除時にはmeisai.aspに表示されている応援元店舗CDを使用するよう修正
	if agintPhase <> PHASE_ADD and agintPhase <> 1 then
		xstr = "select case when 新店舗開始日 <= '" & agstrDate & "' then 新店舗CD else 店舗CD end from M_社員 "
		xstr = xstr & "where 企業CD = " & aglngKigyoCd & " and 社員CD = " & aglngSyainCd 
		select case cfGetSearchData(xstr,apTemp,true)	
		case SQL_SUCCESS
			aglngMotoTenpoCd = apTemp
		case SQL_DATA_NONE
			call asErrorHTML(18)
			exit function
		case SQL_NG
			call asErrorHTML(99)
			exit function
		end select
	else
		if agintPhase = 1 then
			aglngMotoTenpoCd = request("hidMoto")
		end if
	end if
	
	
	if aglngMotoTenpoCd <> "NOSELECT" then
		xstr = "select 店舗名称 from M_店舗 "
		xstr = xstr & "where M_店舗.企業CD = " & aglngKigyoCd & " and M_店舗.店舗CD = " & aglngMotoTenpoCd 
		select case cfGetSearchData(xstr,apTemp,true)	
		case SQL_SUCCESS
			agMotoTenpoMei = apTemp
		case SQL_DATA_NONE
			call asErrorHTML(1)
			exit function
		case SQL_NG
			call asErrorHTML(99)
			exit function
		end select
	end if
	
	if aglngSakiTenpoCd <> "" then
		xstr = "select 店舗名称 from M_店舗 "
		xstr = xstr & "where M_店舗.企業CD = " & aglngKigyoCd & " and M_店舗.店舗CD = " & aglngSakiTenpoCd 
		select case cfGetSearchData(xstr,apTemp,true)	
		case SQL_SUCCESS
			agSakiTenpoMei = apTemp
		case SQL_DATA_NONE
			call asErrorHTML(1)
			exit function
		case SQL_NG
			call asErrorHTML(99)
			exit function
		end select
	end if
	
	asGetMotoTenpo = true
	
end function
%>
<%
Sub asListBox_Time(apintSelFlg,apstrTime)
'************************************************************************
'*  関数名　　    : Sub asListBox_Time(apintSelFlg,apstrTime)
'*  版数　　　    : 001
'*  機能概要　    : リストボックス表示HTML文作成
'*  引数　　　    : apintSelFlg : リストボックス選択フラグ
'*　　　　　      : apstrTime : 時刻
'*  戻り値　　    : 無し
'*  備考　　　    : 
'*  更新履歴　    : 2001/07/24 Ver 001 版数を001とする  by 田中
'************************************************************************
Dim i					'ループカウンタ
Dim j					'ループカウンタ

	'HTML文
	if apintSelFlg = 0 then
		for i = 0 to 23						
			j = cfZeroFmt(i,2)			
			if  cstr(j)= cstr(left(apstrTime,2)) then
				%><option value="<% = j %>" selected><% = j %></option><%
			else
				%><option value="<% = j %>"><% = j %></option><%
			end if					
		next	
	else
		for i = 0 to 45 step 15			
			j = cfZeroFmt(i,2)			
			if cstr(j) = cstr(right(apstrTime,2)) then
				%><option value="<% = j %>" selected><% = j %></option><%
			else
				%><option value="<% = j %>"><% = j %></option><%
			end if					
		next	
	end if
End Sub
%>

<%
function afExecuteDone()
'************************************************************************
'*  関数名　　    : function afExecuteDone()
'*  版数　　　    : 001
'*  機能概要　    : 実行処理
'*  引数　　　    : 無し
'*  戻り値　　    : True : 成功  False : 失敗
'*  備考　　　    : 
'*  更新履歴　    : 2001/07/24 Ver 001 版数を001とする  by 田中
'************************************************************************
	
'◆ 変数宣言 ◆
Dim aplngTenpoCd	'選択店舗CD
Dim aplngBusyoCd	'選択部署CD
Dim apintRecCont	'更新レコード件数
Dim apstrTemp()
Dim apintTemp
Dim apstrSQL	
	
	on Error Resume next
	
	
	'◆ 戻り値セット ◆
	afExecuteDone = false
	
	
	'データベース接続
	if not(cfConnectDatabase) then
		call asErrorHTML(99)	
		exit function
	end if
	
	'------------02/02/07  店舗CD取得部修正
	'◆ データを変数に格納 ◆
	'if agintradioOuen = 0 then
		'選択店舗CD
		aplngTenpoCd = Request("selSakiTenpo")
		'引継店舗CD
		aglngMotoTenpoCd = Request("selTenpoList")
	'else	'---02/10/11 miyagi 変更
	'	aplngTenpoCd = request("hidSaki")
	'end if
	'----------------------------------------
	
	'選択部署CD
	aplngBusyoCd = Request("selBusyoList")
	'選択開始時間・選択終了時間を求める
	call asGet_Time
	
	if agintSyainKbn="0" or agintSyainKbn="" then
		apstrSQL = "SELECT 締年月度,締日,月度ﾌﾗｸﾞ FROM M_勤怠基本 LEFT JOIN B_勤怠締F " & _
		           "ON M_勤怠基本.企業CD = B_勤怠締F.企業CD WHERE M_勤怠基本.企業CD = " & aglngKigyoCd
	else
		apstrSQL = "SELECT 締年月度PA,締日PA,月度ﾌﾗｸﾞPA FROM M_勤怠基本 LEFT JOIN B_勤怠締F " & _
		           "ON M_勤怠基本.企業CD = B_勤怠締F.企業CD WHERE M_勤怠基本.企業CD = " & aglngKigyoCd
	end if
	
	select case cfMkArraySearchData(apstrSQL,apintTemp,apstrTemp,false)
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asDisplayMsg(2)
		exit function	
	case SQL_SUCCESS
		if isnull(apstrTemp(0,0)) or apstrTemp(0,0)="" then
			agstrShimeM = "1900/01"
		else
			agstrShimeM = apstrTemp(0,0)
		end if	
	end select

	call csGetGetudoDate(agstrShimeM,apstrTemp(1,0),apstrTemp(2,0),agstrGetudoSDay,agstrGetudoEDay)

	if agstrGetudoEDay >= agstrDate then
		call asErrorHTML(17)
		exit function
	end if
	'◆ エラーチェック ◆
	'◇ B_勤怠F存在 & 勤務区分チェック ◇
'	if afKintaiFChk() = false then exit function

	if agintExeFlg=0 then
		agstrDefKaisi = agstrKaisi
	end if

	'◇ B_応援F存在チェック ◇
	if afOuenFChk() = false then exit function
	
	
	'実行フラグが「2:削除」以外の場合、エラーチェック
	if agintExeFlg<>2 then
		
		'◇ 出退勤時間 & 日付切替時刻チェック ◇
		if afSyututaikin_KirikaeChk() = false then exit function
		
	
		'◇ 入力時間チェック ◇
		if afNyuryokuChk() = false then exit function	
		
	end if
	
	objConn.begintrans
	
	'◆ 実行処理 ◆			
	'SQL文作成
	select case agintExeFlg
	case 0
		'登録
		xStr = "Insert Into B_応援F(企業CD,社員CD,年月日,店舗CD,部署CD,応援開始時間,応援終了時間,ﾕｰｻﾞID,更新日付) "
		xStr = xStr & "Values(" & aglngKigyoCd & "," & aglngSyainCd & ",'" & agstrDate & "'," 
		xStr = xStr & "" & aplngTenpoCd & "," & aplngBusyoCd & ",'" & agstrKaisi & "',"
		xStr = xStr & "'" & agstrSyuryo & "','" & Session("LogonID") & "','" & cfSetDatetime() & "')"	
	case 1
		'更新
		xStr = "Update B_応援F Set "
		xStr = xStr & "店舗CD=" & aplngTenpoCd & ",部署CD=" & aplngBusyoCd & ","
		xStr = xStr & "応援開始時間='" & agstrKaisi & "',応援終了時間='" & agstrSyuryo & "',"
		xStr = xStr & "ﾕｰｻﾞID='" & Session("LogonID") & "',更新日付='" & cfSetDatetime() & "' "
		xStr = xStr & "Where 企業CD=" & aglngKigyoCd & " And 社員CD=" & aglngSyainCd & " "
		xStr = xStr & "And 年月日='" & agstrDate & "' And 応援開始時間='" & agstrDefKaisi & "'"
	case 2
		'削除
		xStr = "Delete From B_応援F "
		xStr = xStr & "Where 企業CD=" & aglngKigyoCd & " And 社員CD=" & aglngSyainCd & " "
		xStr = xStr & "And 年月日='" & agstrDate & "' And 応援開始時間='" & agstrDefKaisi & "'"
	end select
		
	objConn.execute xStr,apintRecCont
	
	'ﾛｸﾞ出力
	if ERR.NUMBER = 0 then
		'実行成功
		call csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,false)
	else
		'実行失敗
		call csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,false)
		
		select case agintExeFlg
		case 0
			'登録失敗
			call asErrorHTML(11)	
		case 1
			'更新失敗
			call asErrorHTML(12)
		case 2
			'削除失敗
			call asErrorHTML(13)
		end select  
		
		objconn.rollbacktrans
		
		'データベース接続解除
		call cfCloseDatabase
		exit function
	end if	
	
	if agintExeFlg=2 then
		xStr = "UPDATE B_勤怠F SET 更新日付 = '" & cfSetDatetime() & "'," & _
			   "ﾕｰｻﾞID = '" & Session("LogonID") & "' " & _
			   "WHERE 企業CD=" & aglngKigyoCd & " And 社員CD=" & aglngSyainCd & " " & _
			   "AND 年月日='" & agstrDate & "'"
		objConn.execute xStr,apintRecCont
		if ERR.NUMBER = 0 then
			'実行成功
			call csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,false)
		else
			objconn.rollbacktrans
			'実行失敗
			call csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,false)
			'更新失敗
			call asErrorHTML(16)
			exit function
		end if
	end if 
	objconn.committrans
	'データベース接続解除
	call cfCloseDatabase	
	
	'◆ 戻り値セット ◆
	afExecuteDone = true
	
end function
%>

<%
Sub asGet_Time()
'************************************************************************
'*  関数名　　    : Sub asGet_Time() 
'*  版数　　　    : 001
'*  機能概要　    : 選択開始時間・選択終了時間を求める
'*  引数　　　    : 無し
'*  戻り値　　    : 無し
'*  備考　　　    : 
'*  更新履歴　    : 2001/07/24 Ver 001 版数を001とする  by 田中
'************************************************************************
	
	'選択開始時刻を求める
	agstrKaisi = cstr(Request("selKaisiHList")) + ":" + cstr(Request("selKaisiMList"))
	agstrDefKaisi = Request("hidDefTime")
	'選択終了時刻を求める
	agstrSyuryo = cstr(Request("selSyuryoHList")) + ":" + cstr(Request("selSyuryoMList"))
	
	'開始時間を求める
	aglngKaisiH = clng(Left(agstrKaisi,2))
	aglngKaisiM = clng(Right(agstrKaisi,2))
	aglngKaisi = ((aglngKaisiH*60)+aglngKaisiM)/60
	
	'終了時間を求める
	aglngSyuryoH = clng(Left(agstrSyuryo,2))
	aglngSyuryoM = clng(Right(agstrSyuryo,2))
	aglngSyuryo = ((aglngSyuryoH*60)+aglngSyuryoM)/60
	
end sub
%>

<%
function afOuenFChk()
'************************************************************************
'*  関数名　　    : function afOuenFChk() 
'*  版数　　　    : 001
'*  機能概要　    : B_応援F存在チェック
'*  引数　　　    : 無し
'*  戻り値　　    : True : 成功  False : 失敗
'*  備考　　　    : 
'*  更新履歴　    : 2001/07/24 Ver 001 版数を001とする  by 田中
'************************************************************************
	
	'◆ 変数宣言 ◆
	Dim apstrTemp			'検索結果格納変数
	
	
	'◆ 戻り値セット ◆
	afOuenFChk = false
	
	'◆ B_応援F検索 ◆
	'SQL文作成
	xStr = "Select B_応援F.社員CD,B_応援F.年月日,B_応援F.店舗CD,B_応援F.部署CD,応援開始時間,応援終了時間,氏名 "
	xStr = xStr & "From B_応援F Left Join M_社員 On M_社員.企業CD=B_応援F.企業CD and M_社員.社員CD=B_応援F.社員CD "
	xStr = xStr & "Where B_応援F.企業CD=" & aglngKigyoCd & " And B_応援F.社員CD=" & aglngSyainCd & " "
	xStr = xStr & "And 年月日='" & agstrDate & "' And 応援開始時間='" & agstrDefKaisi & "'"
	
	agstrResultFlg = cfMkArraySearchData(xStr,aglngOuenTotalData,agstrOuenData,false)
	select case agstrResultFlg
	case SQL_SUCCESS
	'登録はエラー
		if agintExeFlg=0 then
			call asErrorHTML(5)
			'データベース接続解除
			call cfCloseDatabase
			exit function
		end if
	case SQL_DATA_NONE
	'更新・削除はエラー
		if agintExeFlg<>0 then
			call asErrorHTML(6)
			'データベース接続解除
			call cfCloseDatabase
			exit function
		end if
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(99)
		'データベース接続解除
		call cfCloseDatabase
		exit function
	end select
	
	'◆ 戻り値セット ◆
	afOuenFChk = true
	
end function
%>

<%
function afSyututaikin_KirikaeChk()
'************************************************************************
'*  関数名　　: function afSyututaikin_KirikaeChk()
'*  版数　　　: 001
'*  機能概要　: 出退勤時間 & 日付切替時刻チェック
'*  引数　　　: 無し
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　　　:
'*  更新履歴　: 2001/07/24 Ver 001 版数を001とする  by 田中
'************************************************************************
'◆ 変数宣言 ◆
Dim apstrTblData()		'検索結果データ
Dim aplngTotalData		'検索データ総数
	
Dim aplngSyukkinH		'出勤時刻(時)
Dim aplngSyukkinM		'出勤時間(分)
Dim aplngSyukkin		'出勤時間
	
Dim aplngTaikinH		'退勤時刻(時)
Dim aplngTaikinM		'退勤時間(分)
Dim aplngTaikin			'退勤時間
	
Dim apstrKirikae		'日付切替時刻格納変数
Dim aplngKirikaeH		'日付切替時刻(時)
Dim aplngKirikaeM		'日付切替時刻(分)
Dim aplngKirikae		'日付切替時間
	
Dim aplngKaisi			'開始時間
Dim aplngSyuryo			'終了時間
	
	'◆ 戻り値セット ◆
	afSyututaikin_KirikaeChk = false
	
	'◆ B_勤怠F検索 ◆
	'SQL文作成
	xStr = "Select 出勤時間,退勤時間,勤務区分 From B_勤怠F "
	xStr = xStr & "Where 企業CD=" & aglngKigyoCd & " And 社員CD=" & aglngSyainCd & " "
	xStr = xStr & "And 年月日='" & agstrDate & "'"
	'検索データの取得
	agstrResultFlg = cfMkArraySearchData(xStr,aplngTotalData,apstrTblData,false)
	select case agstrResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(3)
		'データベース接続解除
		call cfCloseDatabase
		exit function
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(99)
		'データベース接続解除
		call cfCloseDatabase
		exit function
	end select
	
	'勤務区分が「0:通常」・「1:休出」以外はエラー
	if cint(apstrTblData(2,0))>1 then
		call asErrorHTML(4)
		'データベース接続解除
		call cfCloseDatabase
		exit function
	end if
	
	'◆ M_勤怠基本検索 ◆
	'SQL文作成
'	xStr = "Select 日付切替時刻 From M_勤怠基本 Where 企業CD=" & aglngKigyoCd & ""
'	agstrResultFlg = cfGetSearchData(xStr,apstrKirikae,false)
'	select case agstrResultFlg
'	case SQL_DATA_NONE
	'データ無し処理		
'		call asErrorHTML(7)
		'データベース接続解除
'		call cfCloseDatabase
'		exit function
						
'	case SQL_NG
	'Dbエラー時処理
'		call asErrorHTML(99)
		'データベース接続解除
'		call cfCloseDatabase
'		exit function
'	end select
	
'	if isnull(apstrTblData(0,0)) or apstrTblData(0,0)="" or isnull(apstrTblData(1,0)) or apstrTblData(1,0)="" then
'		call asErrorHTML(14)
		'データベース接続解除
'		call cfCloseDatabase
'		exit function
'	end if		 		
	
	'◆ 算出 ◆
	'出勤時間を求める
	aplngSyukkinH = clng(Left(apstrTblData(0,0),2))
	aplngSyukkinM = clng(Right(apstrTblData(0,0),2))
	aplngSyukkin = ((aplngSyukkinH*60)+aplngSyukkinM)/60
	agstrSyukkin = apstrTblData(0,0)
	
	'退勤時間を求める
	aplngTaikinH = clng(Left(apstrTblData(1,0),2))
	aplngTaikinM = clng(Right(apstrTblData(1,0),2))
	aplngTaikin = ((aplngTaikinH*60)+aplngTaikinM)/60
	agstrTaikin = apstrTblData(1,0)
	
	'日付切替時間を求める
'	aplngKirikaeH = clng(Left(apstrKirikae,2))
'	aplngKirikaeM = clng(Right(apstrKirikae,2))
'	aplngKirikae = ((aplngKirikaeH*60)+aplngKirikaeM)/60
	
	'◆ 比較 ◆
	'出勤時間>退勤時間の場合
	if aplngSyukkin >= aplngTaikin then
		aplngTaikin = 24 + aplngTaikin
	end if
	
	'出勤時間>日付切替時間の場合
'	if aplngSyukkin >= aplngKirikae then
'		aplngKirikae = 24 + aplngKirikae
'	end if
	
	'出勤時間>開始時間の場合
	if aplngSyukkin > aglngKaisi then
		aplngKaisi = 24 + aglngKaisi
	else
		aplngKaisi = aglngKaisi
	end if
			
	'開始時間>終了時間の場合
	if aplngKaisi >= aglngSyuryo then
		aplngSyuryo = 24 + aglngSyuryo
	else
		aplngSyuryo = aglngSyuryo
	end if
	
	'02/04/16 条件追加 miyagi
	if (aplngKaisi = aplngSyuryo) and (-aplngSyukkin + aplngTaikin<>24) then
		call asErrorHTML(8)
		'データベース接続解除
		call cfCloseDatabase
		exit function
	end if
	
	'出勤時間>開始時間 Or 開始時間>退勤時間の場合、エラー
	if (aplngSyukkin > aplngKaisi) Or (aplngKaisi > aplngTaikin) then
		call asErrorHTML(8)
		'データベース接続解除
		call cfCloseDatabase
		exit function
	end if
	
	'出勤時間>終了時間 Or 終了時間>退勤時間の場合、エラー
	if (aplngSyukkin > aplngSyuryo) Or (aplngSyuryo > aplngTaikin) then
		call asErrorHTML(8)
		'データベース接続解除
		call cfCloseDatabase
		exit function
	end if
	
	'開始時間<>日付切替時間の場合
'	if aplngKaisi <> aplngKirikae then
		'出勤時間<日付切替時間 And 日付切替時間<退勤時間 And 終了時間>日付切替時間の場合、エラー
'		if ((aplngSyukkin < aplngKirikae) And (aplngKirikae < aplngTaikin)) And (aplngSyuryo > aplngKirikae) then
'			call asErrorHTML(9)
			'データベース接続解除
'			call cfCloseDatabase
'			exit function
'		end if
'	end if
	
	'◆ 戻り値セット ◆
	afSyututaikin_KirikaeChk = true
	
end function
%>

<%
function afNyuryokuChk()
'************************************************************************
'*  関数名　　    : function afNyuryokuChk() 
'*  版数　　　    : 001
'*  機能概要　    : 入力時間チェック
'*  引数　　　    : 無し
'*  戻り値　　    : True : 成功  False : 失敗
'*  備考　　　    : 
'*  更新履歴　    : 2001/07/24 Ver 001 版数を001とする  by 田中
'************************************************************************
	
	'◆ 変数宣言 ◆
	Dim apstrTblData()			'検索結果データ
	Dim aplngTotalData			'検索データ総数
	Dim aplngIdx				'カウンタ
	
	Dim aplngOuenKaisiH			'応援開始時間(時)
	Dim aplngOuenKaisiM			'応援開始時間(分)
	Dim aplngOuenKaisi			'応援開始時間
	
	Dim aplngOuenSyuryoH		'応援終了時間(時)
	Dim aplngOuenSyuryoM		'応援終了時間(分)
	Dim aplngOuenSyuryo			'応援終了時間
	
	Dim aplngSyuryo				'終了時間
	
	'◆ 戻り値セット ◆
	afNyuryokuChk = false

	'◆ B_応援F検索 ◆
	'SQL文作成
	xStr = "Select 企業CD,応援開始時間,応援終了時間 From B_応援F "
	xStr = xStr & "Where 企業CD=" & aglngKigyoCd & " And 社員CD=" & aglngSyainCd & " "
	xStr = xStr & "And 年月日='" & agstrDate & "' "
	'実行フラグが「0:登録」の場合 
	if agintExeFlg = 1 then		
		xStr = xStr & "And 応援開始時間<>'" & agstrDefKaisi & "'"
	end if
	'検索データの取得
	agstrResultFlg = cfMkArraySearchData(xStr,aplngTotalData,apstrTblData,false)
	
	select case agstrResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		'戻り値セット
		afNyuryokuChk = true
		exit function
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(99)
		'データベース接続解除
		call cfCloseDatabase
		exit function
	end select
	
	'◆ 取得レコード分繰り返す ◆
	aplngIdx = 0
	Do until aplngIdx > ubound(apstrTblData,2)
		'◇ 算出 ◇
		'応援開始時間を求める
		aplngOuenKaisiH = clng(Left(apstrTblData(1,aplngIdx),2))
		aplngOuenKaisiM = clng(Right(apstrTblData(1,aplngIdx),2))
		aplngOuenKaisi = ((aplngOuenKaisiH*60)+aplngOuenKaisiM)/60	
		'応援終了時間を求める
		aplngOuenSyuryoH = clng(Left(apstrTblData(2,aplngIdx),2))
		aplngOuenSyuryoM = clng(Right(apstrTblData(2,aplngIdx),2))
		aplngOuenSyuryo = ((aplngOuenSyuryoH*60)+aplngOuenSyuryoM)/60	
		'◇ 比較 ◇
		'応援開始時間>応援終了時間の場合
		if aplngOuenKaisi >= aplngOuenSyuryo then
			aplngOuenSyuryo = 24 + aplngOuenSyuryo
		end if
			
		'開始時間>終了時間の場合
		if aglngKaisi >= aglngSyuryo then
			aplngSyuryo = 24 + aglngSyuryo
		else
			aplngSyuryo = aglngSyuryo
		end if
		
		'応援開始時間<開始時間 And 開始時間<応援終了時間の場合、エラー
		if (aplngOuenKaisi < aglngKaisi) And (aglngKaisi < aplngOuenSyuryo) then
			call asErrorHTML(10)
			'データベース接続解除
			call cfCloseDatabase
			exit function
		end if
			
		'応援開始時間<終了時間 And 終了時間<応援終了時間の場合、エラー
		if (aplngOuenKaisi < aplngSyuryo) And (aplngSyuryo < aplngOuenSyuryo) then
			call asErrorHTML(10)
			'データベース接続解除
			call cfCloseDatabase
			exit function
		end if
			
		'開始時間<応援開始時間 And 応援開始時間<終了時間の場合、エラー
		if (aglngKaisi < aplngOuenKaisi) And (aplngOuenKaisi < aplngSyuryo) then
			call asErrorHTML(10)
			'データベース接続解除
			call cfCloseDatabase
			exit function
		end if		

		aplngIdx = aplngIdx + 1		
	loop
	
	'◆ 戻り値セット ◆
	afNyuryokuChk = true
	
end function
%>

<%
function afGet_SyainM()
'************************************************************************
'*  関数名　　    : function afGet_SyainM() 
'*  版数　　　    : 001
'*  機能概要　    : 検索条件の社員データ取得
'*  引数　　　    : 無し
'*  戻り値　　    : True : 成功  False : 失敗
'*  備考　　　    : 
'*  更新履歴　    : 2001/07/24 Ver 001 版数を001とする  by 田中
'*				 : 2001/12/04 Ver 002 店舗選択なし追加  by miyagi 
'*				 : 2002/02/07 Ver 003 新店舗でも出てくるコンボに変更  by miyagi 
'************************************************************************
Dim apstrDateFrom
Dim apstrDateTo
Dim apintidx

	afGet_SyainM = false

    'apstrDateFrom = Format(DateAdd("d", -7, agstrMonthS), "yyyy/mm/dd")       '入力月度の1週前
    apstrDateFrom = Format(agstrMonthS, "yyyy/mm/dd")
    apstrDateTo = Format(DateAdd("d", 7, agstrMonthE), "yyyy/mm/dd")          '入力月度の1週後
	
	'M_社員検索
	'SQL文	
	
	'---02/01/11 miyagi	変更
	'if agintradioOuen = 0 then
	'	xStr = "Select 社員CD,氏名 "
	'else
		xStr = "Select 店舗CD,社員CD,氏名 "
	'end if
	'---end
	
	xStr = xStr & "From M_社員 " 
	xStr = xStr & "Where (企業CD = " & aglngKigyoCd & ") "
	
	'---02/01/11 miyagi	変更
	'if agintradioOuen = 0 then
		'if aglngMotoTenpoCd <> "NOSELECT" then	'店舗選択なし
		'	xStr = xStr & "And ((店舗CD = " & aglngMotoTenpoCd & ") Or (新店舗CD = " & aglngMotoTenpoCd & ")) "
		'end if
   ' end if
    '---end
    for apintidx = 0 to 1
		if apintidx = 0 then
			xStr = " select 店舗CD,社員CD,氏名 from M_社員 where 企業CD = " & aglngKigyoCd & " and 店舗CD <> 0 "
			if request("hidkbn") = "0" and  agintradioOuen = 0 then
				xStr = xStr & " AND 店舗CD = " & aglngMotoTenpoCd
			end if
		else
			xStr = xStr & " union "
			xStr = xStr & " select 新店舗CD as 店舗CD,社員CD,氏名 from M_社員 where 企業CD = " & aglngKigyoCd & " and 新店舗CD <> 0 "
			if request("hidkbn") = "0" and  agintradioOuen = 0 then
				xStr = xStr & " AND 新店舗CD = " & aglngMotoTenpoCd
			end if
		end if
		xStr = xStr & " AND 入社年月日 <= '" & apstrDateTo & "' " 
		xStr = xStr & " AND (退社年月日 >= '" & apstrDateFrom & "' OR 退社年月日 IS NULL OR 退社年月日='') "    

		if agintSyainKbn<>"" then
			if agintSyainKbn="0" then
				xStr = xStr & " AND M_社員.社員区分 = 0 " 
			else
				xStr = xStr & " AND M_社員.社員区分 <> 0 " 
			end if
		end if
	next
	'if agintradioOuen = 0 then
	'	xStr = xStr & "Order By 社員CD"
	'else
		xStr = xStr & "Order By 店舗CD,社員CD"
	'end if
	'Xsql = xstr
	
	'検索データの取得
	agstrResultFlg_Syain = cfMkArraySearchData(xStr,aglngSyainTotalData,agstrSyainData,True)
	agstrResultFlg = agstrResultFlg_Syain
	select case agstrResultFlg_Syain
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(0)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(99)
		exit function
	end select
	
	afGet_SyainM = true
	
end function
%>

<%
function afGet_TenpoM()
'************************************************************************
'*  関数名　　    : function asGet_TenpoM() 
'*  版数　　　    : 001
'*  機能概要　    : 検索条件の店舗データ取得
'*  引数　　　    : 無し
'*  戻り値　　    : True : 成功  False : 失敗
'*  備考　　　    : 
'*  更新履歴　    : 2001/07/24 Ver 001 版数を001とする  by 田中
'************************************************************************
	
	afGet_TenpoM = false
	
	'M_店舗検索
	'SQL文	
	xStr = "Select 店舗CD,店舗名称 From M_店舗 Where 企業CD = " & aglngKigyoCd & " "
	xStr = xStr & "Order By 店舗CD"
	
	'検索データの取得
	agstrResultFlg = cfMkArraySearchData(xStr,aglngTenpoTotalData,agstrTenpoData,True)
		
	select case agstrResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(1)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(99)
		exit function
	end select
	
	afGet_TenpoM = true
	
end function
%>

<%
function afGet_BusyoM()
'************************************************************************
'*  関数名　　    : function afGet_BusyoM() 
'*  版数　　　    : 001
'*  機能概要　    : 検索条件の部署データ取得
'*  引数　　　    : 無し
'*  戻り値　　    : True : 成功  False : 失敗
'*  備考　　　    : 
'*  更新履歴　    : 2001/07/24 Ver 001 版数を001とする  by 田中
'************************************************************************
	
	afGet_BusyoM = false
	
	'M_部署検索
	'SQL文	
	xStr = "Select 部署CD,部署名称 From M_部署 Where 企業CD = " & aglngKigyoCd & " "
	xStr = xStr & "Order By 部署CD"
	
	'検索データの取得
	agstrResultFlg = cfMkArraySearchData(xStr,aglngBusyoTotalData,agstrBusyoData,True)
		
	select case agstrResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(2)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(99)
		exit function
	end select
	
	afGet_BusyoM = true
	
end function
%>

<%
Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML(apintError) 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: apintError :エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/24 Ver 001 版数を001とする  by 田中
'************************************************************************
	
	Dim apstrMsg  'エラーメッセージ
	
	'エラー分別
	select case apintError
	case 0
		apstrMsg = "該当する社員が存在しませんでした"
	case 1
		apstrMsg = "店舗マスタに必要なデータが存在しませんでした"
	case 2
		apstrMsg = "部署マスタに必要なデータが存在しませんでした"
	case 3,4
		apstrMsg = "「" & agstrDate & "」の勤務区分が出勤ではありません"	
'	case 4
'		apstrMsg = "勤務区分が出勤ではありません"
	case 5
		apstrMsg = "社員コード「" & aglngSyainCd & "」・<br>"
		apstrMsg = apstrMsg & "年月日「" & agstrDate & "」・開始時間「" & agstrKaisi & "」は既に登録済みです"
	case 6
		apstrMsg = "社員コード「" & aglngSyainCd & "」・<br>"
		apstrMsg = apstrMsg & "年月日「" & agstrDate & "」・開始時間「" & agstrKaisi & "」は、"
		apstrMsg = apstrMsg & "データが削除されています"
	case 7
		apstrMsg = "勤怠基本マスタに日付切替時刻が設定されていませんでした"
	case 8
		apstrMsg = "出勤時間「" & agstrSyukkin & "」と退勤時間「" & agstrTaikin & "」の間の時間を入力してください"
	case 9
		apstrMsg = "営業開始時刻を越える入力は2回に分けて入力してください"
	case 10
		apstrMsg = "社員コード「" & aglngSyainCd & "」・"
		apstrMsg = apstrMsg & "年月日「" & agstrDate & "」の<br>応援時間が重複しています"
	case 11
		apstrMsg = "登録に失敗しました"
	case 12
		apstrMsg = "更新に失敗しました"
	case 13
		apstrMsg = "削除に失敗しました"			
	case 14
		apstrMsg = "勤怠Ｆのデータが正しくありません"			
	case 15
		apstrMsg = "エラーデータのみ表示時は登録はできません"			
	case 16
		apstrMsg = "勤怠Fの更新に失敗しました"
	case 17
		apstrMsg = "『" & left(agstrGetudo,4) & "年" & right(agstrGetudo,2) & "月度』は締済です。データは入力できません"
	case 18
		apstrMsg = "社員マスタに必要なデータが存在しませんでした"
	case 99
		apstrMsg = "処理がタイムアウトになりました<BR>時間をおいて再度実行してください"
	end select
	

%>

	<body>
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><strong><% = apstrMsg %><strong></font>
	</td></tr>
	</table>
	</center>

	</body>
	</html>
	
<%
end sub
%>
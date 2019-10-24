<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 1.1.0
'*  機能概要　　　: タイトル画面を表示
'*  備考　　　　　:
'*  更新履歴　    : 
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<%
	'ﾌｨｰﾙﾄﾞ用変数
	Dim aglngKamokuCd		'科目コード
	Dim agstrKamokuNm		'科目名称
	Dim	aglngKigyoCd		'企業CD
	Dim aglngRecCnt			'更新件数
	Dim agstrKamokuTbl()	'集計科目配列
	Dim agstrSyukeiKubun	'集計区分
	Dim agstrSyukeiKamoku	'集計科目
	Dim agstrKeihiKubun		'経費区分
	Dim agstrYosanKubun		'予算区分
	Dim agstrRiritsu		'利率
	Dim agintKanrihiKbn		'管理費区分
	Dim agintGyoNo			'行番号
	Dim agstrJinkenhiKubun  '人件費区分

	Dim agintPhase		'ﾌｪｰｽﾞ

	'メイン
	call asMain
	
sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'ﾌｨｰﾙﾄﾞ設定
	aglngKamokuCd = Request("hidKamokuCd")			'科目コード
	agstrKamokuNm = Request("hidKamokuNm")			'科目名称
	agstrSyukeiKubun = Request("hidSyukeiKubun")	'集計区分
	agstrSyukeiKamoku = Request("hidSyukeiKamoku")	'集計科目
	agstrKeihiKubun = Request("hidKeihiKubun")		'経費区分
	agstrYosanKubun = Request("hidYosanKubun")		'予算区分
	agstrRiritsu = Request("hidRiritsu")			'利率

	if agstrRiritsu = "" then
		agstrRiritsu = 0
	end if

	if Request("hidKanrihiKbn") = "" Then
		agintKanrihiKbn = 0		'管理費区分
	else
		agintKanrihiKbn = Request("hidKanrihiKbn")		'管理費区分
	end if

	agintGyoNo = Request("hidGyoNo")				'行番号

	if Request("hidJinkenhiKbn") = "" Then
		agstrJinkenhiKubun = 0		                    '人件費区分
	else
		agstrJinkenhiKubun = Request("hidJinkenhiKbn")	'人件費区分
	end if

	aglngKigyoCd = Session("wk_ComCD")
	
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
'*  更新履歴　: 2008/03/03 Ver 001 版数を001とする  by 姫原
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
	afChkSyukeiKubun();
	
	//科目名称ブランクチェック
	<% csIsBlank "document.frmKakunin.hidKamokuNm","科目名称" %>
	<% csChkLength "document.frmKakunin.hidKamokuNm","20" %>
	
	if (document.frmKakunin.selSyukeiKamoku.disabled == false){
		afChgSyukeiKamoku();
		//if (document.frmKakunin.hidSyukeiKamoku.value == 0){
		//	alert("集計科目を選択してください");
		//	document.frmKakunin.selSyukeiKamoku.focus();
		//	return false;}
	}else{
		document.frmKakunin.hidSyukeiKamoku.value = 0;
		frmKakunin.hidSyukeiKamokuNm.value = '';}
	if (document.frmKakunin.selYosanKubun.disabled == false){
		document.frmKakunin.hidYosanKubun.value = document.frmKakunin.selYosanKubun.value;
	}else{
		document.frmKakunin.hidYosanKubun.value = 0;}
			
	if (document.frmKakunin.hidRiritsu.value == ''){document.frmKakunin.hidRiritsu.value = 0;}
	if (document.frmKakunin.hidRiritsu.disabled == false){
		<% csIsNumeric2 "document.frmKakunin.hidRiritsu","3","2" %>
		if (eval(document.frmKakunin.hidRiritsu.value < 0)){
			alert("マイナス値は入力できません");
			document.frmKakunin.hidRiritsu.focus();
			return false;}
	}

	//行番号ブランクチェック
	if (document.frmKakunin.hidKeihiKubun.value != 0){
		<% csIsBlank "document.frmKakunin.hidGyoNo","行番号" %>
		<% csToHankaku "document.frmKakunin.hidGyoNo" %>
		<% csIsCode "document.frmKakunin.hidGyoNo" %>
		<% csIsNumeric2 "document.frmKakunin.hidGyoNo","2","0" %>

		if (eval(document.frmKakunin.hidGyoNo.value < 0)){
			alert("マイナス値は入力できません");
			document.frmKakunin.hidGyoNo.focus();
			return false;
		}

	}else{
		document.frmKakunin.hidKanriKbn = -1;
	}	
	return true;
}
//新規登録＆複写登録データチェック
function afChkShinki()
{
	//科目CDブランクチェック
	<% csIsBlank "document.frmKakunin.hidKamokuCd","科目CD" %>
	<% csToHankaku "document.frmKakunin.hidKamokuCd" %>
	<% csIsCode "document.frmKakunin.hidKamokuCd" %>
	
	if (afChkKakunin()==false){return false};
	return true;
}
//「集計区分」による「集計科目」の制御
function afChkSyukeiKubun(){
	if (frmKakunin.chkSyukeiKubun.checked == true){
		frmKakunin.hidSyukeiKubun.value = 1;
		frmKakunin.selSyukeiKamoku.disabled = true;
		afChgSyukeiKamoku();
	}else{
		frmKakunin.hidSyukeiKubun.value = 0;
		frmKakunin.selSyukeiKamoku.disabled = false;}
}
//「集計区分」による「予算区分/管理費区分/行番号」の制御
function afChkKeihiKubun(){
	var i;
    var RadioNum = frmKakunin.chkJinkenhiKubun.length;

	if (frmKakunin.hidKeihiKubun.value != 0 ){
		frmKakunin.selYosanKubun.disabled = false;
		frmKakunin.hidKanrihiKbn.disabled = false;
		frmKakunin.hidGyoNo.disabled = false;
		for (i=0; i<RadioNum; i++)
		{
			frmKakunin.chkJinkenhiKubun[i].disabled = false;
		}
		afChgYosanKubun();
	}else{
		afChgYosanKubun();
		frmKakunin.selYosanKubun.disabled = true;
		frmKakunin.hidKanrihiKbn.disabled = true;
		frmKakunin.hidGyoNo.disabled = true;
		for (i=0; i<RadioNum; i++)
		{
			frmKakunin.chkJinkenhiKubun[i].disabled = true;
		}
		frmKakunin.hidJinkenhiKbn.value=0;
	}
}
//「予算区分」による「比率」の制御
function afChgYosanKubun(){
	frmKakunin.hidYosanKubun.value = frmKakunin.selYosanKubun.value;
	if (frmKakunin.hidYosanKubun.value == 2 && frmKakunin.hidKeihiKubun.value != 0){
		frmKakunin.hidRiritsu.disabled = false;
	}else{
		frmKakunin.hidRiritsu.disabled = true;}
}

function afChgSyukeiKamoku(){
	frmKakunin.hidSyukeiKamoku.value = frmKakunin.selSyukeiKamoku.value;
	frmKakunin.hidSyukeiKamokuNm.value = frmKakunin.selSyukeiKamoku.options[frmKakunin.selSyukeiKamoku.selectedIndex].text;
}

function asChgKanriPattern(){
	if (frmKakunin.hidKanrihiKbn.value == 1){
		document.all.tdJinkenhi.style.visibility="visible";
	}else{
		document.all.tdJinkenhi.style.visibility="hidden";
		frmKakunin.hidJinkenhiKbn.value=0;
	}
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
'*  機能概要　: 明細表示時のデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/03/03 Ver 001 版数を001とする  by 姫原
'************************************************************************
Dim xTempTbl()
Dim xTemp

	'SQL文作成
	xStr ="select 科目名称,集計区分,集計科目CD,経費区分,予算区分,利率,人件費区分,行番号,人件費明細区分 from M_小口現金科目" 
	xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 科目CD = " & aglngKamokuCd
	Select case cfMkArraySearchData(xStr,xTemp,xTempTbl,True)
	case SQL_SUCCESS
		agstrKamokuNm = xTempTbl(0,0)
		agstrSyukeiKubun = xTempTbl(1,0)
		agstrSyukeiKamoku = xTempTbl(2,0)
		agstrKeihiKubun = xTempTbl(3,0)
		agstrYosanKubun = xTempTbl(4,0)
		agstrRiritsu = xTempTbl(5,0)

		agintKanrihiKbn = cint(xTempTbl(6,0))		'管理費区分

		if cint(xTempTbl(7,0))= 0 then
			agintGyoNo = ""			'行番号
		else
			agintGyoNo = cint(xTempTbl(7,0))		'行番号
		end if

		agstrJinkenhiKubun = xTempTbl(8,0)          '人件費明細区分

		call asMeisaiHTML
	case SQL_DATA_NONE
	'検索データ無し
		call asDisplayMsg(1)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetMeisai(meisai.asp):" & err.Description, "Error","gmf30")
		call asDisplayMsg(99)
	end select
end sub
%>

<%
function afGetSyukeiKamoku()
'************************************************************************
'*  関数名　　: afGetSyukeiKamoku() 
'*  版数　　　: 001
'*  機能概要　: 集計科目データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/03/03 Ver 001 版数を001とする  by 姫原
'************************************************************************
dim xTemp

	afGetSyukeiKamoku=false
	
	'SQL文作成
	if cstr(agintPhase) = "2" then
	'新規登録
		xStr ="select 科目CD,科目名称 from M_小口現金科目" 
		xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 集計区分 = 1" 
		xStr = xStr & " UNION "
		xStr = xStr & " SELECT 0 AS 科目CD,'　' AS 科目名称 "
		
		
	else
	'自身科目データは除外
		xStr ="select 科目CD,科目名称 from M_小口現金科目" 
		xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 集計区分 = 1" 
		xStr = xStr & " and 科目CD <> " & aglngKamokuCd
		xStr = xStr & " UNION "
		xStr = xStr & " SELECT 0 AS 科目CD,'　' AS 科目名称 "
	end if
	Select case cfMkArraySearchData(xStr,xTemp,agstrKamokuTbl,True)
	case SQL_SUCCESS
	case SQL_DATA_NONE
	'検索データ無し
		redim agstrKamokuTbl(0,0)
		agstrKamokuTbl(0,0) = "データなし"
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetSyukeiKamoku(meisai.asp):" & err.Description, "Error","gmf30")
		call asDisplayMsg(99)
	end select

	afGetSyukeiKamoku = true
end function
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
'*  更新履歴　: 2008/03/03 Ver 001 版数を001とする  by 姫原
'************************************************************************

Dim apstrEnable
Dim i 

	'HTML作成
	call asHTML_HEADDER
	if cstr(Session("ComType"))=CON_ASPIT then
		apstrEnable=""
	else
		apstrEnable="disabled"
	end if
	
	'集計科目の取得
	if afGetSyukeiKamoku = false then exit sub
%>
	<body OnLoad="afChkSyukeiKubun();asChgKanriPattern();afChkKeihiKubun();frmKakunin.hidKamokuNm.focus();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">			
			<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table WIDTH="400px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td width="90px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">科目コード</font></td>
					<td width="280px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = aglngKamokuCd %>
						<input type="hidden" name="hidKamokuCd" value="<% = aglngKamokuCd %>"></td></tr>
				<%
				if agstrSyukeiKubun = "" then
					agstrSyukeiKubun = "0"
				end if
				%>
				<tr>
					<td height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">集計区分</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<%if agstrSyukeiKubun = "1" then%>
							<INPUT type="checkbox" name="chkSyukeiKubun" onclick="afChkSyukeiKubun();" checked>集計科目
						<%else%>
							<INPUT type="checkbox" name="chkSyukeiKubun" onclick="afChkSyukeiKubun();">集計科目
						<%end if%>
						<input type="hidden" name="hidSyukeiKubun" value="<% = agstrSyukeiKubun %>">
						</td></tr> 
				<tr>
					<td height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">集計科目</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select name="selSyukeiKamoku" style="WIDTH: 220px" onchange="afChgSyukeiKamoku();">
						<%
						if cstr(agstrKamokuTbl(0,0)) = "データなし" then%>
							<option selected value="0"></option>
						<%else
							for i=0 to ubound(agstrKamokuTbl,2)
								if cstr(agstrSyukeiKamoku) = cstr(agstrKamokuTbl(0,i)) then%>
									<option selected value="<%=agstrKamokuTbl(0,i)%>"><%=agstrKamokuTbl(1,i)%></option>
								<%else%>
									<option value="<%=agstrKamokuTbl(0,i)%>"><%=agstrKamokuTbl(1,i)%></option>
								<%end if
							next
						end if
						%>
						</select><input type="hidden" name="hidSyukeiKamoku"><input type="hidden" name="hidSyukeiKamokuNm">
						</td></tr>    
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">科目名称</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidKamokuNm" value="<% = agstrKamokuNm %>" style="HEIGHT: 22px; WIDTH: 220px" maxlength="20">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>    
				<%
				if agstrKeihiKubun = "" then
					agstrKeihiKubun = 0
				end if
				%>
				<tr>
					<td height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">経費区分</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<%select case agstrKeihiKubun%>
						<%case "1"%>
							<INPUT type="radio" name=chkKeihiKubun value="0" onclick="hidKeihiKubun.value=0;afChkKeihiKubun();">仕入科目</input>
							<INPUT type="radio" name=chkKeihiKubun value="1" onclick="hidKeihiKubun.value=1;afChkKeihiKubun();" checked>経費科目</input>
							<INPUT type="radio" name=chkKeihiKubun value="2" onclick="hidKeihiKubun.value=2;afChkKeihiKubun();">原価科目</input>
						<%case "2"%>
							<INPUT type="radio" name=chkKeihiKubun value="0" onclick="hidKeihiKubun.value=0;afChkKeihiKubun();">仕入科目</input>
							<INPUT type="radio" name=chkKeihiKubun value="1" onclick="hidKeihiKubun.value=1;afChkKeihiKubun();">経費科目</input>
							<INPUT type="radio" name=chkKeihiKubun value="2" onclick="hidKeihiKubun.value=2;afChkKeihiKubun();" checked>原価科目</input>
						<%case else%>
							<INPUT type="radio" name=chkKeihiKubun value="0" onclick="hidKeihiKubun.value=0;afChkKeihiKubun();" checked>仕入科目</input>
							<INPUT type="radio" name=chkKeihiKubun value="1" onclick="hidKeihiKubun.value=1;afChkKeihiKubun();">経費科目</input>
							<INPUT type="radio" name=chkKeihiKubun value="2" onclick="hidKeihiKubun.value=2;afChkKeihiKubun();">原価科目</input>
						<%end select%>
						<input type="hidden" name="hidKeihiKubun" value="<% = agstrKeihiKubun %>">
						</td></tr> 
				<tr>
					<td height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">予算区分</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select name="selYosanKubun" style="WIDTH: 60px" onchange="afChgYosanKubun();">
						<%select case agstrYosanKubun
						case "1","","0"%>
							<option selected value="1">固定</option><option value="2">比率</option>
							<option value="3">入力</option>
							</select><input type="hidden" name="hidYosanKubun" value="1"><%
						case "2"%>
							<option value="1">固定</option><option selected value="2">比率</option>
							<option value="3">入力</option>
							</select><input type="hidden" name="hidYosanKubun" value="2"><%
						case "3"%>
							<option value="1">固定</option><option value="2">比率</option>
							<option selected value="3">入力</option>
							</select><input type="hidden" name="hidYosanKubun" value="3"><%
						end select%>
						</td></tr>  
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">比率</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidRiritsu" value="<% = agstrRiritsu %>" style="HEIGHT: 22px; WIDTH: 55px; text-align:right;" maxlength="6">
						％</td></tr> 
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">管理費区分</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>"><table><tr>
						<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
							<select name="hidKanrihiKbn" onchange="asChgKanriPattern();">
							<%select case agintKanrihiKbn%>
							<%case 1	'人件費%>
								<option value="0">販売管理費</option>
								<option value="1" selected>人件費</option>
							<%case else	'販売管理費%>
								<option value="0" selected>販売管理費</option>
								<option value="1">人件費</option>
							<%end select%>
							</select>
						</td>
						<td id="tdJinkenhi" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
							<%select case agstrJinkenhiKubun%>
							<%case "1"%>
								<INPUT type="radio" name=chkJinkenhiKubun value="1" onclick="hidJinkenhiKbn.value=1;" checked>社員</input>
								<INPUT type="radio" name=chkJinkenhiKubun value="2" onclick="hidJinkenhiKbn.value=2;">PA</input>
								<INPUT type="radio" name=chkJinkenhiKubun value="0" onclick="hidJinkenhiKbn.value=0;">指定なし</input>
							<%case "2"%>
								<INPUT type="radio" name=chkJinkenhiKubun value="1" onclick="hidJinkenhiKbn.value=1;">社員</input>
								<INPUT type="radio" name=chkJinkenhiKubun value="2" onclick="hidJinkenhiKbn.value=2;" checked>PA</input>
								<INPUT type="radio" name=chkJinkenhiKubun value="0" onclick="hidJinkenhiKbn.value=0;">指定なし</input>
							<%case else%>
								<INPUT type="radio" name=chkJinkenhiKubun value="1" onclick="hidJinkenhiKbn.value=1;">社員</input>
								<INPUT type="radio" name=chkJinkenhiKubun value="2" onclick="hidJinkenhiKbn.value=2;">PA</input>
								<INPUT type="radio" name=chkJinkenhiKubun value="0" onclick="hidJinkenhiKbn.value=0;" checked>指定なし</input>
							<%end select%>
							<input type="hidden" name="hidJinkenhiKbn" value="<% = agstrJinkenhiKubun %>">
						</td>
					</tr></table></td>
				</tr> 
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">行番号</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidGyoNo" value="<% = agintGyoNo %>" style="HEIGHT: 22px;WIDTH: 30px;text-align:right;" maxlength="2">
						(1～99まで)
					</td>
				</tr> 

				</table>
				<p>
				<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
				<tr>
					<td>
						<input type="button" value="更新" name="txt" style="HEIGHT: 25px; WIDTH: 110px"
								 onclick="if (afChkKakunin()){frmKakunin.hidPhase.value=9;frmKakunin.submit();}" id="button1" name="button1"></td>
					<td>
						<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" onclick="reset();afChkSyukeiKubun();asChgKanriPattern();afChkKeihiKubun();" id="reset1" name="reset1"></td>
					<td>
						<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 110px"  
								onclick="if (afChkKakunin()){frmKakunin.hidPhase.value=7;frmKakunin.submit();}" id="button2" name="button2" <%=apstrEnable%>></td>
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
'*  機能概要　: 新規登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/03/03 Ver 001 版数を001とする  by 姫原
'************************************************************************
Dim i 
'HTML作成
	call asHTML_HEADDER
	
	'集計科目の取得
	if afGetSyukeiKamoku = false then exit sub
%>
	<body OnLoad="afChkSyukeiKubun();asChgKanriPattern();afChkKeihiKubun();frmKakunin.hidKamokuCd.focus();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">			
			<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table WIDTH="400px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td width="90px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">科目コード</font></td>
					<td width="280px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input maxlength="4" type="text" name="hidKamokuCd" style="HEIGHT: 22px; WIDTH: 50px;text-align:right" value="<% = aglngKamokuCd %>">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
				<%
				if agstrSyukeiKubun = "" then
					agstrSyukeiKubun = "0"
				end if
				%>
				<tr>
					<td height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">集計区分</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<%if agstrSyukeiKubun = "1" then%>
							<INPUT type="checkbox" name="chkSyukeiKubun" onclick="afChkSyukeiKubun();" checked>集計科目
						<%else%>
							<INPUT type="checkbox" name="chkSyukeiKubun" onclick="afChkSyukeiKubun();">集計科目
						<%end if%>
						<input type="hidden" name="hidSyukeiKubun" value="<% = agstrSyukeiKubun %>">
						</td></tr> 
				<tr>
					<td height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">集計科目</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select name="selSyukeiKamoku" style="WIDTH: 220px" onchange="afChgSyukeiKamoku();">
						<%
						if cstr(agstrKamokuTbl(0,0)) = "データなし" then%>
							<option selected value="0"></option>
						<%else
							for i=0 to ubound(agstrKamokuTbl,2)
								if cstr(agstrSyukeiKamoku) = cstr(agstrKamokuTbl(0,i)) then%>
									<option selected value="<%=agstrKamokuTbl(0,i)%>"><%=agstrKamokuTbl(1,i)%></option>
								<%else%>
									<option value="<%=agstrKamokuTbl(0,i)%>"><%=agstrKamokuTbl(1,i)%></option>
								<%end if
							next
						end if
						%>
						</select><input type="hidden" name="hidSyukeiKamoku"><input type="hidden" name="hidSyukeiKamokuNm">
						</td></tr>    
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">科目名称</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidKamokuNm" value="<% = agstrKamokuNm %>" style="HEIGHT: 22px; WIDTH: 220px">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>    
				<%
				if agstrKeihiKubun = "" then
					agstrKeihiKubun = 0
				end if
				%>
				<tr>
					<td height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">経費区分</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<%select case agstrKeihiKubun%>
						<%case "1"%>
							<INPUT type="radio" name=chkKeihiKubun value="0" onclick="hidKeihiKubun.value=0;afChkKeihiKubun();">仕入科目</input>
							<INPUT type="radio" name=chkKeihiKubun value="1" onclick="hidKeihiKubun.value=1;afChkKeihiKubun();" checked>経費科目</input>
							<INPUT type="radio" name=chkKeihiKubun value="2" onclick="hidKeihiKubun.value=2;afChkKeihiKubun();">原価科目</input>
						<%case "2"%>
							<INPUT type="radio" name=chkKeihiKubun value="0" onclick="hidKeihiKubun.value=0;afChkKeihiKubun();">仕入科目</input>
							<INPUT type="radio" name=chkKeihiKubun value="1" onclick="hidKeihiKubun.value=1;afChkKeihiKubun();">経費科目</input>
							<INPUT type="radio" name=chkKeihiKubun value="2" onclick="hidKeihiKubun.value=2;afChkKeihiKubun();" checked>原価科目</input>
						<%case else%>
							<INPUT type="radio" name=chkKeihiKubun value="0" onclick="hidKeihiKubun.value=0;afChkKeihiKubun();" checked>仕入科目</input>
							<INPUT type="radio" name=chkKeihiKubun value="1" onclick="hidKeihiKubun.value=1;afChkKeihiKubun();">経費科目</input>
							<INPUT type="radio" name=chkKeihiKubun value="2" onclick="hidKeihiKubun.value=2;afChkKeihiKubun();">原価科目</input>
						<%end select%>
					<input type="hidden" name="hidKeihiKubun" value="<% = agstrKeihiKubun %>">
					</td>
				</tr> 
				<tr>
					<td height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">予算区分</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select name="selYosanKubun" style="WIDTH: 60px" onchange="afChgYosanKubun();">
						<%select case agstrYosanKubun
						case "1","","0"%>
							<option selected value="1">固定</option><option value="2">比率</option>
							<option value="3">入力</option>
							</select><input type="hidden" name="hidYosanKubun" value="1"><%
						case "2"%>
							<option value="1">固定</option><option selected value="2">比率</option>
							<option value="3">入力</option>
							</select><input type="hidden" name="hidYosanKubun" value="2"><%
						case "3"%>
							<option value="1">固定</option><option value="2">比率</option>
							<option selected value="3">入力</option>
							</select><input type="hidden" name="hidYosanKubun" value="3"><%
						end select%>
						</td></tr>  
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">比率</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidRiritsu" value="<% = agstrRiritsu %>" style="HEIGHT: 22px; WIDTH: 55px; text-align:right;">
						％</td></tr> 
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">管理費区分</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>"><table><tr>
						<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
							<select name="hidKanrihiKbn" onchange="asChgKanriPattern();">
							<%select case agintKanrihiKbn%>
							<%case 1	'人件費%>
								<option value="0">販売管理費</option>
								<option value="1" selected>人件費</option>
							<%case else	'販売管理費%>
								<option value="0" selected>販売管理費</option>
								<option value="1">人件費</option>
							<%end select%>
							</select>
						</td>
						<td id="tdJinkenhi" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
							<%
							if agstrJinkenhiKubun = "" then
								agstrJinkenhiKubun = 0
							end if
							%>
							<%select case agstrJinkenhiKubun%>
							<%case "1"%>
								<INPUT type="radio" name=chkJinkenhiKubun value="1" onclick="hidJinkenhiKbn.value=1;" checked>社員</input>
								<INPUT type="radio" name=chkJinkenhiKubun value="2" onclick="hidJinkenhiKbn.value=2;">PA</input>
								<INPUT type="radio" name=chkJinkenhiKubun value="0" onclick="hidJinkenhiKbn.value=0;">指定なし</input>
							<%case "2"%>
								<INPUT type="radio" name=chkJinkenhiKubun value="1" onclick="hidJinkenhiKbn.value=1;">社員</input>
								<INPUT type="radio" name=chkJinkenhiKubun value="2" onclick="hidJinkenhiKbn.value=2;" checked>PA</input>
								<INPUT type="radio" name=chkJinkenhiKubun value="0" onclick="hidJinkenhiKbn.value=0;">指定なし</input>
							<%case else%>
								<INPUT type="radio" name=chkJinkenhiKubun value="1" onclick="hidJinkenhiKbn.value=1;">社員</input>
								<INPUT type="radio" name=chkJinkenhiKubun value="2" onclick="hidJinkenhiKbn.value=2;">PA</input>
								<INPUT type="radio" name=chkJinkenhiKubun value="0" onclick="hidJinkenhiKbn.value=0;" checked>指定なし</input>
							<%end select%>
							<input type="hidden" name="hidJinkenhiKbn" value="<% = agstrJinkenhiKubun %>">
						</td>
					</tr></table></td>
				</tr> 
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">行番号</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidGyoNo" value="<% = agintGyoNo %>" style="HEIGHT: 22px;WIDTH: 30px;text-align:right;" maxlength="2">
						(1～99まで)
					</td>
				</tr> 

				</table>
				<p>
				<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
				<tr align="center">
					<td>
						<input type="button" value="登録" name="txt" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=9;
								 if (afChkShinki()){frmKakunin.hidPhase.value=8;frmKakunin.submit();}" id="button1" name="button1"></td>
					<td>
						<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" onclick="reset();afChkSyukeiKubun();asChgKanriPattern();afChkKeihiKubun();" id="reset1" name="reset1"></td></tr>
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
'*  関数名　　: Sub asKoushinHTML() 
'*  版数　　　: 002
'*  機能概要　: データ更新時のHTML文作成(確認asp→明細.asp)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/03/03 Ver 001 版数を001とする  by 姫原
'************************************************************************
dim xTemp

	'データベース接続
	call cfConnectDatabase
	
	'企業マスタ内データ存在チェック
	xStr ="select 企業CD from M_企業 where 企業CD = " & aglngKigyoCd 
	if cfGetSearchData(xStr,xTemp,false) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if
	
	'データ重複チェック（管理費区分(詳細)="社員"および"パート"は複数登録不可）
	if agstrJinkenhiKubun = 1 or agstrJinkenhiKubun = 2 then
		xStr ="select 科目CD from M_小口現金科目 " 
		xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 人件費明細区分 = " & agstrJinkenhiKubun
		xStr = xStr & " and 科目CD <> " & aglngKamokuCd
		objRS.Open xStr,objConn
	
		if objRS.EOF=false then
			'すでに登録されているとき
			call asDisplayMsg(9)
			'データベース接続解除
			call cfCloseDatabase
			exit sub
		end if
		objRS.Close
	end if
	
	'集計科目を登録する場合、対象集計科目が存在するかチェック
	if agstrSyukeiKamoku <> "0" and agstrSyukeiKamoku <> "" then
		xStr ="select 科目CD from M_小口現金科目 " 
		xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 科目CD = " & agstrSyukeiKamoku
		objRS.Open xStr,objConn,3,3
		if objRS.EOF then
			call asDisplayMsg(7)
			exit sub
		end if
		objRS.Close
	end if
	
	xStr ="select 科目CD from M_小口現金科目 " 
	xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 科目CD = " & aglngKamokuCd
	objRS.Open xStr,objConn,3,3

	if objRS.EOF then
		'データがすでに削除されている時の処理
		call asDisplayMsg(1)
	else

		on Error Resume next

		if agintKanrihikbn = -1 Then
			agintKanrihikbn = 0 
		end if
	
		if agintGyoNo = "" Then
			agintGyoNo = 0 
		end if
			
		'データ更新
		xStr ="UPDATE M_小口現金科目 SET" & _ 
		      " 科目名称='" & agstrKamokuNm & "'" & _
		      ",集計区分=" & agstrSyukeiKubun & _
		      ",集計科目CD=" & agstrSyukeiKamoku & _
		      ",経費区分=" & agstrKeihiKubun & _
		      ",予算区分=" & agstrYosanKubun & _
		      ",利率=" & agstrRiritsu & _
		      ",人件費区分=" & agintKanrihikbn & _
		      ",人件費明細区分=" & agstrJinkenhiKubun & _
		      ",行番号=" & agintGyoNo & _
 		      ",更新日付='" & cfSetdatetime() & "'" & _
 		      ",ﾕｰｻﾞID='" & Session("LogonID") & "'" & _
 		      " WHERE 企業CD=" & aglngKigyoCd & _
 			  " AND 科目CD=" & aglngKamokuCd
 	      
		objConn.execute xStr,aglngRecCnt
		
		If ERR.NUMBER = 0 Then
			'ｴﾗｰﾛｸﾞ
			Call csInsLog(0,xStr,aglngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(4)
		Else
			'ｴﾗｰﾛｸﾞ
			Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(94)
		End If

	end if
	objRS.Close
	'データベース接続解除
	call cfCloseDatabase
End sub
%>



<%
Sub asDelHTML()
'************************************************************************
'*  関数名　　: Sub asDelHTML() 
'*  版数　　　: 001
'*  機能概要　: データ削除時のHTML文作成(確認asp→明細.asp)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/03/03 Ver 001 版数を001とする  by 姫原
'************************************************************************
	Dim apintValue
	
	on Error Resume next

	'集計科目を削除する場合、集計科目の科目が存在するかチェック
	xStr ="select 科目CD from M_小口現金科目" 
	xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and"
	xStr = xStr & " 集計区分=0 and 集計科目CD = " & aglngKamokuCd
	
	Select Case cfGetSearchData(xStr,apintValue,true)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afDelHTML(meisai.asp):" & err.Description, "Error","gmf30")
		call asDisplayMsg(99)
		exit sub
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し(科目なし)
	case SQL_SUCCESS
	'検索ﾃﾞｰﾀあり(科目あり→削除してはだめ)
		call asDisplayMsg(8)
		exit sub
	end select
	
	'データベース接続
	call cfConnectDatabase

	xStr ="DELETE from M_小口現金科目" 
	xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 科目CD = " & aglngKamokuCd
	
	objConn.execute xStr,aglngRecCnt

	If ERR.NUMBER = 0 Then
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,aglngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(3)
	Else
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(93)
	End If

	'データベース接続解除
	call cfCloseDatabase
End sub
%>

<%
Sub asTourokuHTML()
'************************************************************************
'*  関数名　　: Sub asTourokuHTML() 
'*  版数　　　: 002
'*  機能概要　: データ登録時のHTML文作成(確認asp→明細.asp)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/03/03 Ver 001 版数を001とする  by 姫原
'************************************************************************
dim xTemp

	'データベース接続
	call cfConnectDatabase
	
	'企業マスタ内データ存在チェック
	xStr ="select 企業CD from M_企業 where 企業CD = " & aglngKigyoCd 
	if cfGetSearchData(xStr,xTemp,false) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if
	
	'データ重複チェック
	xStr ="select 科目CD from M_小口現金科目" 
	xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 科目CD = " & aglngKamokuCd
	objRS.Open xStr,objConn
	
	if objRS.EOF=false then
		'すでに登録されているとき
		call asDisplayMsg(6)
		'データベース接続解除
		call cfCloseDatabase
		exit sub
	end if
	objRS.Close
	
	'データ重複チェック（管理費区分(詳細)="社員"および"パート"は複数登録不可）
	if agstrJinkenhiKubun = 1 or agstrJinkenhiKubun = 2 then
		xStr ="select 科目CD from M_小口現金科目" 
		xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 人件費明細区分 = " & agstrJinkenhiKubun
		objRS.Open xStr,objConn
	
		if objRS.EOF=false then
			'すでに登録されているとき
			call asDisplayMsg(9)
			'データベース接続解除
			call cfCloseDatabase
			exit sub
		end if
		objRS.Close
	end if
	
	'集計科目を登録する場合、対象集計科目が存在するかチェック
	if agstrSyukeiKamoku <> "0" and agstrSyukeiKamoku <> "" then
		xStr ="select 科目CD from M_小口現金科目" 
		xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 科目CD = " & agstrSyukeiKamoku
		objRS.Open xStr,objConn,3,3
		if objRS.EOF then
			call asDisplayMsg(7)
			exit sub
		end if
		objRS.Close
	end if

	on Error Resume next

	if agintKanrihikbn = -1 Then
		agintKanrihikbn = 0 
	end if
	
	if agintGyoNo = "" Then
		agintGyoNo = 0 
	end if	

	'データ登録
	xStr ="INSERT INTO M_小口現金科目 (" & _
	      " 小口区分" & _ 
	      ",企業CD" & _
	      ",科目CD" & _
	      ",科目名称" & _
	      ",集計区分" & _
	      ",集計科目CD" & _
	      ",経費区分" & _
	      ",予算区分" & _
	      ",利率" & _
	      ",人件費区分" & _
	      ",人件費明細区分" & _
	      ",行番号" & _	      
	      ",更新日付" & _
	      ",ﾕｰｻﾞID" & _
		  ") VALUES (" & _
		  "1," & _
		  "" & aglngKigyoCd & _
		  "," & aglngKamokuCd & _
		  ",'" & agstrKamokuNm & "'" & _
		  "," & agstrSyukeiKubun & _
		  "," & agstrSyukeiKamoku & _
		  "," & agstrKeihiKubun & _
		  "," & agstrYosanKubun & _
		  "," & agstrRiritsu & _
		  "," & agintKanrihiKbn & _
		  "," & agstrJinkenhiKubun & _
		  "," & agintGyoNo & _
		  ",'" & cfSetdatetime() & "'" & _
		  ",'" & Session("LogonID") & "')"
		objConn.execute xStr,aglngRecCnt
		If ERR.NUMBER = 0 Then
			'ｴﾗｰﾛｸﾞ
			Call csInsLog(0,xStr,aglngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(2)
		Else
			'ｴﾗｰﾛｸﾞ
			Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(92)
		End If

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
'*  更新履歴　: 2008/03/03 Ver 001 版数を001とする  by 姫原
'************************************************************************
Dim apstrMsg
Dim apstrKubun

	select case apintMsgCd
	case 1
		apstrMsg = "科目コード「" & aglngKamokuCd & "」は、他のユーザにより<br>データが削除されています"
	case 2
		apstrMsg = "登録が終了しました"
	case 3
		apstrMsg = "削除が終了しました"
	case 4
		apstrMsg = "更新が終了しました"
	case 5
		apstrMsg = "科目マスタが登録されていません"
	case 6
		apstrMsg = "科目コード「" & aglngKamokuCd & "」は登録済みです"
	case 7
		apstrMsg = "集計科目コード「" & agstrSyukeiKamoku & "」は、他のユーザにより<br>データが削除されています"
	case 8
		apstrMsg = "集計科目のため削除できません"
	case 9
		apstrKubun = ""
		if agstrJinkenhiKubun = 1 then
			apstrKubun = "社員"
		end if
		if agstrJinkenhiKubun = 2 then
			apstrKubun = "PA"		
		end if
		apstrMsg = "管理費区分:" & apstrKubun & "人件費はすでに登録済みです"
	case 92
		apstrMsg = "登録に失敗しました"
	case 93
		apstrMsg = "削除に失敗しました"
	case 94
		apstrMsg = "更新に失敗しました"
	case 99
		apstrMsg = "処理がタイムアウトになりました<BR>時間をおいて再度実行してください"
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
	<% if apintMsgCd = 6 then %>
				<form action="meisai.asp" method="post" target="fraMeisai" id=form1 name=form1>
					<input type="hidden" name="hidPhase" value="3">
					<input type="hidden" name="hidKamokuCd" value="<% = aglngKamokuCd %>">
					<input type="hidden" name="hidKamokuNm" value="<% = agstrKamokuNm %>">
					<input type="hidden" name="hidSyukeiKubun" value="<% = agstrSyukeiKubun %>">
					<input type="hidden" name="hidSyukeiKamoku" value="<% = agstrSyukeiKamoku %>">
					<input type="hidden" name="hidKeihiKubun" value="<% = agstrKeihiKubun %>">
					<input type="hidden" name="hidJinkenhiKbn" value="<% = agstrJinkenhiKubun %>">
					<input type="hidden" name="hidYosanKubun" value="<% = agstrYosanKubun %>">
					<input type="hidden" name="hidRiritsu" value="<% = agstrRiritsu %>">
					<input type="hidden" name="hidKanrihiKbn" value="<% = agintKanrihikbn %>">
					<input type="hidden" name="hidGyoNo" value="<% = agintGyoNo %>">
					<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1">
				</form>
	<% end if %>
				</center></td></tr>
		</table>
	</body>
	
	</html>
	<% 

End sub
%>
    	         




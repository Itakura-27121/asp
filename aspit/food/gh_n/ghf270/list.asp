<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名      : list.asp
'*  版数            : 001
'*  機能概要        : 摘要文言設定の検索画面を作成
'*  備考            :
'*  更新履歴        : 2007/06/04 Ver 7.6.4 新規作成  by Iiduka
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function afGetCookie() {
	var xIdx
	var apintKensu = csGetCookie("DefaultKensu"); //表示件数
	document.frmSearch.selKensu.value = apintKensu;
}

function afMongonDisp(xIndex){

	//摘要"CDのみ"の場合、検索条件「摘要文言」は非表示
	if(wkKigyoMTbl[2][xIndex] == 1){
		clmMongon.style.display="none";
		clmMongon.style.visibility="hidden";
	}
	if(wkKigyoMTbl[2][xIndex] == 3){
		clmMongon.style.display="block";
		clmMongon.style.visibility="visible";
	}
	
		//企業CD・企業略称・摘要区分をhiddenに設定
		document.frmSearch.hidKigyoCD.value=wkKigyoMTbl[0][xIndex];
		document.frmSearch.hidKigyoNM.value=wkKigyoMTbl[1][xIndex];
		document.frmSearch.hidTekiyoKubun.value=wkKigyoMTbl[2][xIndex];
}

//曜日名表示
function afGetYoubi()
{
	<% csGetDayname "document.frmSearch.selNouhinbi_Year", _
					"document.frmSearch.selNouhinbi_Month", _
					"document.frmSearch.selNouhinbi_Day","idYoubi" %>
	return true;
}

//デフォルト表示順設定
function asSetKensu()
{
	var jchkNo
	jchkNo = csGetCookie("DefaultKensu");
	if (jchkNo==""){jchkNo=10}
	frmSearch.selKensu.value=jchkNo;
}

//日付設定
function SetDays(xYear,xMonth,xDay){
	if (xYear==""|| xMonth=="" || xDay==""){return("")}
	return(xYear + '/' + xMonth + '/' + xDay);
}

//-->
</script>
</head>

<%
	Dim agblnResultFlg			'検索結果フラグ
	Dim agstrUserId				'引継ﾕｰｻﾞID
	
	
	
	'◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆
	Dim xIdx                    'カウンタ
	Dim aglngIdx				'カウンタ
	Dim i						'カウンタ
	Dim j						'カウンタ
	Dim k						'カウンタ
	Dim agintTenpoHonbuFlg		'店舗起動or本部起動
	Dim agintTenpoResult        '店舗用検索結果
	Dim agintTenpoCnt			'店舗用レコードカウント数
	Dim agstrTenpo()			'店舗用配列
	Dim agBumonSelFlg			'部門発注分類(ﾃﾞｰﾀ有無ﾌﾗｸﾞ)
	Dim agintBumonResult        '部門用検索結果
	Dim agintBumonCnt			'部門用レコードカウント数
	Dim agstrBumon()			'部門用配列
	Dim agintBunruiResult       '発注分類用検索結果
	Dim agintBunruiCnt			'発注分類用レコードカウント数
	Dim agstrBunrui()			'発注分類用配列
	Dim agintKamokuResult       '科目用検索結果
	Dim agintKamokuCnt			'科目用レコードカウント数
	Dim agstrKamoku()			'科目用配列
	Dim aglngKigyoCd		    '引継企業コード
	Dim aglngTenpoCd		    '引継店舗コード
	
	'◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆

	'メイン
	call Main
	'Cookie取得
	call csGetCookie()
	'DB接続解除
	Call cfCloseDatabase
	
Sub Main()
	Dim apintIdx	' カウンタ変数

	'セッションチェック
	if not cfSessionChk then exit sub

	'引継情報を変数に格納
	'◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆
	aglngKigyoCd = Session("wk_ComCD")
	aglngTenpoCd = Session("wk_BrcCd")
	agstrUserId = Session("LogonID")
	'◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆

	'DB接続
	If Not(cfConnectDatabase) Then
		Call asDisplayMsg(900)
		Exit Sub
	End If
	
	'◆◆◆ 検索条件の店舗を取得◆◆◆ 
'	If Session("wk_ComType")<>"4" Then
'		'本部起動時
'		If afGetTenpo = false Then
'			Exit Sub
'		End If
'	End If
	
	'◆◆◆ 検索条件の部門を取得◆◆◆ 
'	If afGetBumon() = false Then
'		Exit Sub
'	End If
	
	'◆◆◆ 検索条件の発注分類を取得◆◆◆ 
'	if afGetBunrui() = false then
'		Exit Sub
'	end if

	'表示データ取得
	if afGetData = false then exit sub
	
	Call asListHTML()
	
End sub
%>

<%
function afGetData()
'************************************************************************
'*  関数名　　: function afGetData() 
'*  版数　　　: 001
'*  機能概要　: 表示データを取得
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴  : 2007/06/04 Ver 7.6.4 新規作成  by Iiduka
'************************************************************************
Dim apstrTime			'現在時間
Dim xTempTbl()

	afGetData = false
	
	'本部起動か店舗起動かを確認
	agintTenpoHonbuFlg = 0		'店舗
	xStr = "SELECT M_店舗.店舗CD,M_店舗.店舗名称,M_店舗.店舗区分 "
	xStr = xStr & "FROM M_店舗 "
	xStr = xStr & "WHERE M_店舗.企業CD = " & aglngKigyoCd & " AND M_店舗.店舗CD = " & aglngTenpoCd
	select case cfMkArraySearchData(xStr,agintTenpoCnt,agstrTenpo,false)
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetData(list.asp):" & err.Description & "【SQL】" & xStr, "Error","ghf270")
		Call asErrorHTML()
		exit function
	end select
	if cstr(agstrTenpo(2,0)) = "1" or cstr(agstrTenpo(2,0)) = "2" then
	'本部OR配送起動
		agintTenpoHonbuFlg = 1		'本部
		erase agstrTenpo
		agintTenpoCnt = 0
		'M_店舗,H_発注方法管理Fからデータ取得
		xStr = "SELECT M_店舗.店舗CD,M_店舗.店舗名称 "
		xStr = xStr & "FROM M_店舗 "
		xStr = xStr & "WHERE M_店舗.企業CD = " & aglngKigyoCd & " "
		xStr = xStr & "ORDER BY M_店舗.店舗CD"
		agintTenpoResult = cfMkArraySearchData(xStr,agintTenpoCnt,agstrTenpo,false)
		select case agintTenpoResult
		case SQL_NG
		'エラー
			Call csOutputLogTxt(err.number, "afGetData(list.asp):" & err.Description & "【SQL】" & xStr, "Error","ghf270")
			Call asErrorHTML()
			exit function
		end select
	end if

	'M_部門からデータ取得
	if cstr(agintTenpoHonbuFlg) = "1" then
	'本部
		xStr = "SELECT 店舗CD,部門CD,部門名称 FROM M_部門 "
		xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " "
		xStr = xStr & "UNION SELECT 店舗CD,0,'選択なし' FROM M_店舗  "
		xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " "
		xStr = xStr & "ORDER BY 1,2"
	else
	'店舗
		xStr = "SELECT 店舗CD,部門CD,部門名称 FROM M_部門 "
		xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aglngTenpoCd & " "
		xStr = xStr & "UNION SELECT 店舗CD,0,'選択なし' FROM M_店舗  "
		xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aglngTenpoCd & " "
		xStr = xStr & "ORDER BY 1,2"
	end if
	agintBumonResult = cfMkArraySearchData(xStr,agintBumonCnt,agstrBumon,false)
	select case agintBumonResult
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetData(list.asp):" & err.Description & "【SQL】" & xStr, "Error","ghf270")
		Call asErrorHTML()
		exit function
	end select
	
	xStr = "SELECT M_発注分類.店舗CD,M_発注分類.発注分類CD,発注分類名称,isNull(M_部門.部門CD,0),0 FROM M_発注分類 "
	xStr = xStr & "LEFT JOIN M_部門 ON M_発注分類.企業CD = M_部門.企業CD AND M_発注分類.店舗CD = M_部門.店舗CD "
	xStr = xStr & "LEFT JOIN (SELECT * FROM M_部門発注分類選択 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " AND 業店判断ﾌﾗｸﾞ=1) AS WK_部門選択 "
	xStr = xStr & "ON M_部門.企業CD=WK_部門選択.企業CD "
	xStr = xStr & "AND M_部門.店舗CD=WK_部門選択.店舗CD "
	xStr = xStr & "AND M_部門.部門CD=WK_部門選択.部門CD "
	xStr = xStr & "AND M_発注分類.発注分類CD=WK_部門選択.発注分類CD "
	xStr = xStr & "LEFT JOIN (SELECT 企業CD,店舗CD,部門CD FROM M_部門発注分類選択 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " "
	xStr = xStr & "GROUP BY 企業CD,店舗CD,部門CD) AS WK_部門選択有無 "
	xStr = xStr & "ON M_部門.企業CD=WK_部門選択有無.企業CD "
	xStr = xStr & "AND M_部門.店舗CD=WK_部門選択有無.店舗CD "
	xStr = xStr & "AND M_部門.部門CD=WK_部門選択有無.部門CD "
	xStr = xStr & "WHERE M_発注分類.企業CD = " & aglngKigyoCd & " "
	xStr = xStr & "AND IsNull(WK_部門選択.企業CD,0)=isNull(WK_部門選択有無.企業CD,0) "
	if cstr(agintTenpoHonbuFlg) <> "1" then
	'本部
		xStr = xStr & "AND M_発注分類.店舗CD = " & aglngTenpoCd & " " 
	end if
	xStr = xStr & "UNION ALL "
	xStr = xStr & "SELECT M_店舗.店舗CD,M_業態発注分類.発注分類CD,M_業態発注分類.発注分類名称,isNull(M_部門.部門CD,0),1 "
	xStr = xStr & "FROM M_業態発注分類 RIGHT JOIN M_店舗 ON M_業態発注分類.企業CD = M_店舗.企業CD "
	xStr = xStr & "AND M_業態発注分類.業態CD = M_店舗.業態CD "
	xStr = xStr & "LEFT JOIN M_部門 ON M_店舗.企業CD = M_部門.企業CD AND M_店舗.店舗CD = M_部門.店舗CD "
	xStr = xStr & "LEFT JOIN (SELECT * FROM M_部門発注分類選択 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " AND 業店判断ﾌﾗｸﾞ=0) AS WK_部門選択 "
	xStr = xStr & "ON M_部門.企業CD=WK_部門選択.企業CD "
	xStr = xStr & "AND M_部門.店舗CD=WK_部門選択.店舗CD "
	xStr = xStr & "AND M_部門.部門CD=WK_部門選択.部門CD "
	xStr = xStr & "AND M_業態発注分類.発注分類CD=WK_部門選択.発注分類CD "
	xStr = xStr & "LEFT JOIN (SELECT 企業CD,店舗CD,部門CD FROM M_部門発注分類選択 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " "
	xStr = xStr & "GROUP BY 企業CD,店舗CD,部門CD) AS WK_部門選択有無 "
	xStr = xStr & "ON M_部門.企業CD=WK_部門選択有無.企業CD "
	xStr = xStr & "AND M_部門.店舗CD=WK_部門選択有無.店舗CD "
	xStr = xStr & "AND M_部門.部門CD=WK_部門選択有無.部門CD "
	xStr = xStr & "WHERE M_業態発注分類.企業CD = " & aglngKigyoCd & " "
	if cstr(agintTenpoHonbuFlg) <> "1" then
	'本部
		xStr = xStr & "AND M_店舗.店舗CD = " & aglngTenpoCd & " " 
	end if
	xStr = xStr & "AND IsNull(WK_部門選択.企業CD,0)=isNull(WK_部門選択有無.企業CD,0) "
	xStr = xStr & "ORDER BY 1,4,5,2"
	agintBunruiResult=cfMkArraySearchData(xStr,agintBunruiCnt,xTempTbl,false)
	select case agintBunruiResult
	case SQL_SUCCESS
		redim agstrBunrui(3,ubound(xTempTbl,2))
		for i=0 to ubound(xTempTbl,2)
			if cint(xTempTbl(4,i)) = 0 then
			'発注分類
				agstrBunrui(0,i) = xTempTbl(0,i)
				agstrBunrui(1,i) = xTempTbl(1,i)
				agstrBunrui(2,i) = xTempTbl(2,i)
				agstrBunrui(3,i) = xTempTbl(3,i)
			else
			'業態発注分類
				agstrBunrui(0,i) = xTempTbl(0,i)
				agstrBunrui(1,i) = "G" & xTempTbl(1,i)
				agstrBunrui(2,i) = "(業態)" & xTempTbl(2,i)
				agstrBunrui(3,i) = xTempTbl(3,i)
			end if
		next
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetData(list.asp):" & err.Description & "【SQL】" & xStr, "Error","ghf270")
		Call asErrorHTML()
		exit function
	end select
			
	if Not(afGetKamoku) then
		exit function
	end if
	
	afGetData = true
	
End function
%>

<%
function afGetKamoku()
'************************************************************************
'*  関数名　　: function afGetKamoku() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の科目データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2007/06/07 Ver 7.6.4 新規作成  by Iiduka
'************************************************************************
Dim xSql

	afGetKamoku = false
	
	'M_科目からデータ取得
	xSql =		  " SELECT 科目CD,科目名称 FROM M_科目"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd & " AND 集計区分=0"
	xSql = xSql & " ORDER BY 科目CD"
	
	agintKamokuResult = cfMkArraySearchData(xSql,agintKamokuCnt,agstrKamoku,false)
	select case agintKamokuResult
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetKamoku(list.asp):" & err.Description & "【SQL】" & xSql, "Error","ghf270")
		Call asErrorHTML()
		exit function
	end select
	
	afGetKamoku = true

End function
%>

<%
Sub asListHTML()
'************************************************************************
'*  関数名　　: Sub asListHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2007/06/04 Ver 7.6.4 新規作成  by Iiduka
'************************************************************************
Dim xStrJava

	if Request("pPop")<>"" then 
		xStrJava = "alert('部門を指定して入力してください');frmSearch.selBumon.focus();"
	else
		xStrJava = ""	
	end if
	
	if cstr(agintTenpoHonbuFlg) <> "1" then
		cgstrSecondValueNm	= "valBunrui"							'発注分類リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm = "txtBunrui"			 				    '発注分類リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntBunrui"							'発注分類リスト組織上位毎カウント JAVA格納配列名
		call csMoveArray(agstrBumon,cgintFirst)					    '配列セット(部門)
		call csMoveArray(agstrBunrui,cgintSecond)				    '配列セット(発注分類)
		call csMakeSecondArray(agintBunruiResult,agintBumonCnt,1,3,1,2)	'Java配列セット
		call csChgSecondListValue 
%>
<body OnLoad="asSetKensu();csChgSecondListValue(frmSearch.selBunrui,frmSearch.selBumon.selectedIndex,'0',false,true,valBunrui,txtBunrui,cntBunrui);
              afGetYoubi();<%=xStrJava%>">
<%	else
		cgstrSecondValueNm	= "valBumon"							'部門リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm = "txtBumon"								'部門リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntBumon"							'部門リスト組織上位毎カウント JAVA格納配列名
		call csMoveArray(agstrTenpo,cgintFirst)					    '配列セット(店舗)
		call csMoveArray(agstrBumon,cgintSecond)					'配列セット(部門)
		call csMakeSecondArray(agintBumonResult,agintTenpoCnt,0,0,1,2)	'Java配列セット
		cgstrThirdValueNm = "valBunrui"							    '発注分類リストボックスVALUE JAVA格納配列名
		cgstrThirdTextNm = "txtBunrui"								'発注分類リストボックスTEXT JAVA格納配列名
		cgstrThirdCountNm = "cntBunrui"							    '発注分類リスト組織上位毎カウント JAVA格納配列名
		call csMoveArray(agstrBunrui,cgintThird)				    '配列セット(発注分類)
		call csMakeThirdArray(agintBunruiResult,agintTenpoCnt,0,0,1,0,3,1,2)	'Java配列セット
		call csChgSecondListValue
		call csChgThirdListValue 
%>
<body OnLoad="asSetKensu();csChgSecondListValue(frmSearch.selBumon,frmSearch.selTenpo.selectedIndex,'0',false,false,valBumon,txtBumon,cntBumon);
              csChgThirdListValue(frmSearch.selBunrui,frmSearch.selTenpo.selectedIndex,frmSearch.selBumon.selectedIndex,'0',false,false,true,valBunrui,txtBunrui,cntBunrui,1);
              afGetYoubi();<%=xStrJava%>;">
<%	end if%>
	<form action="update.asp" method="post" name="frmSearch" target="fraUpdate" onsubmit="return false">
	<input type="hidden" name="hidUserId" value="<%=agstrUserId%>">
	<input type="hidden" name="hidPhase" value="1">
	<input type="hidden" name="hidTable" value="WH_摘要文言設定">
	
	<p>
	<table>
	<tr>
	<td>
	<table WIDTH="430px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
		<!--表示件数-->
		<tr>
			<td width=100px align="left" bgcolor="<% = ORDER_TABLE_TITLE %>" ><font color="white">表示件数</font></td>
			<td nowrap width="250px" align="left" bgcolor="<% = ORDER_TABLE_FIELD %>">
				<select size="1" id="selKensu" name="selKensu" style="HEIGHT: 22px; WIDTH: 50x" >
				<option value="5">5</option>
				<option value="10" selected>10</option>
				<option value="15">15</option>
				<option value="20">20</option>
				<option value="25">25</option>
				</select><font color="black">件</font>
			</td>
			<td bgcolor="<% = ORDER_TABLE_FIELD %>" align=center WIDTH="80px">
			<INPUT type="button" value="リセット" style = "Width:75px" id=btnClear name=rstClear onclick="reset();afGetYoubi();asSetKensu();">
			</td>
		</tr>
	<%'店舗起動OR本部起動
		if cstr(agintTenpoHonbuFlg) = "1" then
	'本部起動%>
		<!--店舗名-->
		<tr height="26px">
			<td nowrap width="100px" bgcolor="<% = ORDER_TABLE_TITLE %>">
				<font color="white">店舗名</font>
			</td>
			<td nowrap width="330px" bgcolor="<% = ORDER_TABLE_FIELD %>" colspan="2">
				<select size="1" id="TenpoList" name="selTenpo" style="HEIGHT: 22px;WIDTH: 100%" 
				        onchange="csChgSecondListValue(frmSearch.selBumon,this.selectedIndex,0,false,false,valBumon,txtBumon,cntBumon);
				                  csChgThirdListValue(frmSearch.selBunrui,frmSearch.selTenpo.selectedIndex,frmSearch.selBumon.selectedIndex,0,false,false,true,valBunrui,txtBunrui,cntBunrui,1);">
				<%
				for i=0 to agintTenpoCnt - 1
					if i=0 then%>
						<option selected value="<% = right("0000" & agstrTenpo(0,i),4)%>"><% = agstrTenpo(1,i) %></option>
					<%else%>
						<option value="<% = right("0000" & agstrTenpo(0,i),4)%>"><% = agstrTenpo(1,i) %></option>
					<%end if
				next
				%>
				</select>
			</td>
		</tr>
		<!--部門名-->
		<tr height="26px">
			<td nowrap width="100px" bgcolor="<% = ORDER_TABLE_TITLE %>">
				<font color="white">部門名</font>
			</td>
			<td nowrap width="330px" bgcolor="<% = ORDER_TABLE_FIELD %>" colspan="2">
				<select size="1" id="BumonList" name="selBumon" style="HEIGHT: 22px;WIDTH: 100%" 
				        onchange="csChgThirdListValue(frmSearch.selBunrui,frmSearch.selTenpo.selectedIndex,frmSearch.selBumon.selectedIndex,null,false,false,true,valBunrui,txtBunrui,cntBunrui,1);">				
				</select>
			</td>
		</tr>
	<% Else
	'店舗起動%>
		<!--店舗名-->
		<input type="hidden" name="selTenpo" value="<% = agstrTenpo(0,0) %>"></td></tr>
		<!--部門名-->
		<tr height="26px">
			<td nowrap width="100px" bgcolor="<% = ORDER_TABLE_TITLE %>">
				<font color="white">部門名</font>
			</td>
			<td nowrap width="330px" bgcolor="<% = ORDER_TABLE_FIELD %>" colspan="2">
				<select size="1" id="BumonList" name="selBumon" style="HEIGHT: 22px;WIDTH: 100%" 
				        onchange="csChgSecondListValue(frmSearch.selBunrui,frmSearch.selBumon.selectedIndex,null,false,true,valBunrui,txtBunrui,cntBunrui);">
<%
		if cint(agintBumonCnt)>0 then
			for i=0 to agintBumonCnt-1%>
				<option value="<% = agstrBumon(1,i) %>"><% = agstrBumon(2,i) %></option><%
			next
		end if
%>
				</select>
			</td>
		</tr>
	<% End If %>
		<!--発注分類名-->
		<tr height="26px">
			<td nowrap width="100px" bgcolor="<% = ORDER_TABLE_TITLE %>">
				<font color="white">発注分類名</font>
			</td>
			<td nowrap width="330px" bgcolor="<% = ORDER_TABLE_FIELD %>" colspan="2">
				<select size="1" id="BunruiList" name="selBunrui" style="HEIGHT: 22px;WIDTH: 100%">
				</select>
			</td>
		</tr>	
		<!--科目名-->
		<tr height="26px">
			<td nowrap width="100px" bgcolor="<% = ORDER_TABLE_TITLE %>">
				<font color="white">科目名</font>
			</td>
			<td nowrap width="330px" bgcolor="<% = ORDER_TABLE_FIELD %>" colspan="2">
				<select size="1" id="KamokuList" name="selKamoku" style="HEIGHT: 22px;WIDTH: 100%">
				<%
					'HTML文作成
					'検索データ総数設定
				%>
					<option value="0" selected>指定なし</option>
					<%call csMakeList(agstrKamoku,0,1,null,false,agintKamokuCnt)%>
				</select>
			</td>
		</tr>
		<!--納品日-->
		<tr height="26px">
			<td nowrap width="100px" bgcolor="<% = ORDER_TABLE_TITLE %>">
				<font color="white">納品日</font>
			</td>
			<%	'納品日セット
				call asSetNouhinbi	%>
		</tr>
		<!--企業食材コード-->
		<tr height="26px">
			<td nowrap width="100px" bgcolor="<% = ORDER_TABLE_TITLE %>">
				<font color="white">企業食材コード</font>
			</td>
			<td nowrap width="330px" bgcolor="<% = ORDER_TABLE_FIELD %>" colspan="2">
				<INPUT type="text" name="txtCodeFrom" maxlength="13" style="width: 100px; text-align:left">
				～
				<INPUT type="text" name="txtCodeTo" maxlength="13" style="width: 100px; text-align:left">
			</td>
		</tr>
		<!--企業食材名称-->
		<tr height="26px">
			<td nowrap width="100px" bgcolor="<% = ORDER_TABLE_TITLE %>">
				<font color="white">企業食材名称</font>
			</td>
			<td nowrap width="330px" bgcolor="<% = ORDER_TABLE_FIELD %>" colspan="2">
				＊<INPUT type="text" name="txtName" maxlength="50" style="width: 300px">＊
			</td>
		</tr>
		<!--摘要-->
		<tr height="26px">
			<td nowrap width="100px" bgcolor="<% = ORDER_TABLE_TITLE %>">
				<font color="white">摘要</font>
			</td>
			<td align="left" bgcolor="<% = ORDER_TABLE_FIELD %>" colspan="2" >
				<input type="radio" name="rdoTekiyoKbn" value="0" checked>全て
				<input type="radio" name="rdoTekiyoKbn" value="1">有
				<input type="radio" name="rdoTekiyoKbn" value="2">無
			</td>
		</tr>
	</table>
	</td>
	</tr>
	</table>
	<input type="hidden" name="hidDate" value="">
	</form>
	</body>
	</html>
<%
end sub
%>

<%
Sub asSetNouhinbi()
'************************************************************************
'*  関数名　　: asSetNouhinbi() 
'*  版数　　　: 001
'*  機能概要　: 検索条件部の納品日データセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2007/06/04 Ver 7.6.4 新規作成  by Iiduka
'************************************************************************
Dim apstrYear_First		'年始め
Dim apstrYear_Last		'年終わり
Dim apstrYear_Now       '現在の年
Dim apstrMonth_Now      '現在の月
Dim apstrDay_Now        '現在の日
	
	'年月日セット
	apstrYear_First = DatePart("yyyy",dateadd("yyyy",-1,now))
	apstrYear_Last = DatePart("yyyy",dateadd("yyyy",1,now))
    apstrYear_Now = DatePart("yyyy",now)
    apstrMonth_Now = DatePart("m",now)
    apstrDay_Now = DatePart("d",now)

%>	
	<td nowrap  HEIGHT="26px" bgcolor=<% = ORDER_TABLE_FIELD %> align="left" colspan="2">
	<!--年セット-->
		<select size="1" id="Hattyubi_Year" name="selNouhinbi_Year" style="HEIGHT: 22px; WIDTH: 55px"
		onchange="frmSearch.hidDate.value=SetDays(frmSearch.selNouhinbi_Year.value,frmSearch.selNouhinbi_Month.value,frmSearch.selNouhinbi_Day.value);afGetYoubi();">
			<option value='0'>　</option>
	<%	for aglngIdx = apstrYear_First to  apstrYear_Last
			if cstr(aglngIdx) = cstr(apstrYear_Now) then %>
			    <option selected value=<%=aglngIdx%>><%=aglngIdx%></option>
		<%  else %>        
		        <option value=<%=aglngIdx%>><%=aglngIdx%></option>
		<%  end if
		next %>
		</select>
		<label>年</label>
	<!--月セット-->
		<select size="1" id="Hattyubi_Month" name="selNouhinbi_Month" style="HEIGHT: 22px; WIDTH: 40px"
		onchange="frmSearch.hidDate.value=SetDays(frmSearch.selNouhinbi_Year.value,frmSearch.selNouhinbi_Month.value,frmSearch.selNouhinbi_Day.value);afGetYoubi();">
			<option value='0'>　</option>
	<%	for aglngIdx = 1 to  12
			if cstr(aglngIdx) = cstr(apstrMonth_Now) then %>
			    <option selected value=<%=cfZeroFmt(aglngIdx,2)%>><%=aglngIdx%></option>
		<%	else %>        
		        <option value=<%=cfZeroFmt(aglngIdx,2)%>><%=aglngIdx%></option>
		<%  end if
		next %>
		</select>
		<label>月</label>
		
	<!--日セット-->
		<select size="1" id="Hattyubi_Day" name="selNouhinbi_Day" style="HEIGHT: 22px; WIDTH: 40px"
		onchange="frmSearch.hidDate.value=SetDays(frmSearch.selNouhinbi_Year.value,frmSearch.selNouhinbi_Month.value,frmSearch.selNouhinbi_Day.value);afGetYoubi();">
			<option value='0'>　</option>
	<%	for aglngIdx = 1 to  31
			if cstr(aglngIdx) = cstr(apstrDay_Now) then  %>
			    <option selected value=<%=cfZeroFmt(aglngIdx,2)%>><%=aglngIdx%></option>
		<%  else  %>        
		        <option value=<%=cfZeroFmt(aglngIdx,2)%>><%=aglngIdx%></option>
		<%  end if
		next %>
		</select>
		<label>日</label>
		<font id="idYoubi"></font>
	</td>
<%
end sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名      : Sub asErrorHTML()
'*  版数        : 001
'*  機能概要    : エラーHTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2007/06/04 Ver 7.6.4 新規作成  by Iiduka
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "default.asp?errFlg=1";
	}
	//-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名      : asDisplayMsg()
'*  版数        : 001
'*  機能概要    : メッセージ表示HTML文作成
'*  引数        : apintMsgCd:メッセージCD
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2007/06/04 Ver 7.6.4 新規作成  by Iiduka
'************************************************************************
Dim apstrMsg

	apstrMsg = afGetMessage(apintMsgCd)
	
%>
<body>
	<table WIDTH="100%" HEIGHT="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
		<td NOWRAP ALIGN="center">
			<font color="red"><strong><%=apstrMsg%></strong></font><!--<%=apintMsgCd%>-->
		</td>
	</tr>
	</table>
</body>
</html>
<%
End Sub
%>

<%
Function afGetMessage(apintMsgCd)
'************************************************************************
'*  関数名      : afGetMessage()
'*  版数        : 001
'*  機能概要    : asDisplayMsg用のメッセージを返却する
'*  引数        : apintMsgCd:メッセージCD
'*  戻り値      : asDisplayMsg用のメッセージ
'*  備考        :
'*  更新履歴    : 2007/06/04 Ver 7.6.4 新規作成  by Iiduka
'************************************************************************
	Select Case apintMsgCd
	Case 900
		afGetMessage = "データベース接続エラー<br>(管理者に問い合わせてください)"
	Case else
		If (apintMsgCd >= 1000 And apintMsgCd < 2000) Then
			afGetMessage = "データベースエラー<br>(管理者に問い合わせてください)"
		ElseIf  (apintMsgCd >= 2000 And apintMsgCd < 3000) Then
			afGetMessage = "検索結果がありませんでした。"
		ElseIf  (apintMsgCd >= 3000 And apintMsgCd < 4000) Then
			afGetMessage = "ユーザによりデータが削除されています。<BR>検索をやり直してください。"
		Else
			afGetMessage = "エラー(" & apintMsgCd & ")<br>(管理者に問い合わせてください)"
		End If
	End Select
End Function
%>

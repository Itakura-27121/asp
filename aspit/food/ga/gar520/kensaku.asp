<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ﾌｧｲﾙ名		: kesaku.asp
'*  版数			: 001
'*  機能概要		: 検索画面を表示
'*  備考			:
'*  更新履歴　　	: 2004/07/08 Ver 001 版数を001とする  by toho大森
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
'変数宣言
Dim apFcOwnerKigyoCd		'FCｵｰﾅｰ企業CD(ﾛｸﾞｲﾝ企業)

Dim aglngKigyoCd			'所属企業ｺｰﾄﾞ

Dim agintError				'ｴﾗｰ処理ｺｰﾄﾞ
Dim agstrSysDate			'ｼｽﾃﾑ日付
Dim agstrDefMonth			'システム日付-xTemp日(月)
Dim agstrDefDay				'システム日付-xTemp日(日)

Dim agstrKessanD			'決算日
Dim agstrKessanM			'決算月

Dim agintIndex				'ｶｳﾝﾀ
Dim agintMeisaiCnt	

Dim apstrKigyoData()		'企業検索結果データ
Dim aglngKigyoCnt			'企業検索データ総数
Dim apstrKigyoResult		'検索結果フラグ
Dim apstrTenpoData()		'店舗保存配列
Dim aglngTenpoCnt			'店舗保存配列・件数
Dim apstrTenpoResult		'検索結果フラグ

Dim agintKBN				'店舗区分
Dim agstrTenpoData			'全店舗ｺｰﾄﾞ格納文字列

Dim apintNendoFlg			'年度ﾌﾗｸﾞ
Dim agstrNendo
Dim apintGetudoFlg			'月度ﾌﾗｸﾞ
Dim agstrGetudo

%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">

<script Language="JavaScript">
<!--
var apFlg;
//ﾌﾞﾗｳｻﾞの戻るﾎﾞﾀﾝを無効化
history.forward();
var subWin;
//ｳｲﾝﾄﾞｳを閉じる
function asWindowChk(){
	if (subWin==null){
		return true;
	}
	if (subWin.closed){
		return true;
	}else{
		subWin.close();
	}
}	

//店舗選択ﾁｪｯｸ
function afTaisyoChk(){
	if (frmKensaku.selTenpoList.value==''){
		alert("店舗を選択してください")
		return false;
	}
	return true;
}

//デフォルト表示件数の取得
function asGetFlg()
{
	var apFlg = csGetCookie("DefaultFlg");
	if (apFlg==""){
		apFlg=1;
		}
		
	frmKensaku.rdoWeekKbn[apFlg].checked=true;
}

-->
</script>

</head>

<%
	call csGetCookie
	call csSetCookie
	
	call asMain()
%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/07/08 Ver 001 版数を001とする  by toho大森
'************************************************************************
	
	'ログイン情報から企業CDを変数に格納
	apFcOwnerKigyoCd = Session("wk_ComCD")
	aglngKigyoCd   = Session("wk_ComCD")

	'DB接続
	if Not(cfConnectDatabase) then
		agintError = SQL_NG
		call asErrorHTML()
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
	
	'検索条件の日付ﾃﾞｰﾀ取得
	if (afGetHiduke=false) then
		call asErrorHTML
		call cfCloseDatabase
		exit sub
	end if

	'HTML作成
	call asMakeHTML

'	call cfCloseDatabase
	
End Sub
%>

<%
function afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/07/08 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim apstrSql				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
    Dim xTemp
	Dim xCol
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)
	
	'決算月・決算日を抽出
	apstrSql = "Select 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,売上初期日付,店舗売上初期日付" & _
			   " From M_企業 LEFT JOIN M_企業修正 " & _
	           " ON M_企業.企業CD=M_企業修正.企業CD " & _
	           " Where M_企業.企業CD=" & apFcOwnerKigyoCd & "" 

	Select Case cfMkArraySearchData(apstrSql,apintKensu,apstrData,true)
	case SQL_NG
	'ｴﾗｰ
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 1
		exit function
	case SQL_SUCCESS
	end select
		
	'決算日を求める
	agstrKessanD = right("00" & apstrData(1,0),2)	'決算日
	agstrKessanM = right("00" & apstrData(0,0),2)	'決算月
	apintNendoFlg = apstrData(2,0)					'年度ﾌﾗｸﾞ
	apintGetudoFlg = apstrData(3,0)					'月度ﾌﾗｸﾞ
	
	'月度を検索
	call csGetGetudo(agstrSysDate,agstrKessanD,apintGetudoFlg,agstrGetudo)

	'初期表示日付を算出
	if agintKbn = "1" then
		xCol = 4
	else
		xCol = 5
	end if
	
	if apstrData(xCol,0)="" or isNull(apstrData(xCol,0)) then
		xTemp = 0
	else
		xTemp = apstrData(xCol,0)
	end if
	
	agstrDefDay = Format(DateAdd("d",-1*cint(xTemp),agstrSysDate),"yyyy/mm/dd")
	'初期表示月度を検索
	call csGetGetudo(agstrDefDay,agstrKessanD,apintGetudoFlg,agstrDefMonth)

	afGetHiduke = true

End function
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
'*  更新履歴　	: 2004/07/01 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim xSql 
	
	afGetKigyoM = false	'戻値初期化
	
	'SQL文作成
	xSql = "SELECT 0,'選択なし',決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,0 FROM M_企業 WHERE 企業CD=" & apFcOwnerKigyoCd
	xSql = xSql & " UNION SELECT M_企業.企業CD,M_企業.企業略称,決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,売上初期日付 FROM M_企業"
	xSql = xSql & " INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & ") FC_店舗"
	xSql = xSql & " ON M_企業.企業CD=FC_店舗.企業CD"
	xSql = xSql & " LEFT JOIN M_企業修正" 
	xSql = xSql & " ON M_企業.企業CD=M_企業修正.企業CD" 
	xSql = xSql & " ORDER BY 1" 

	'検索データの取得
	apstrKigyoResult = cfMkArraySearchData(xSql,aglngKigyoCnt,apstrKigyoData,false)		
	select case apstrKigyoResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		agintError = 3
		call asErrorHTML()
		exit function
	case SQL_NG
	'Dbエラー時処理
		agintError = SQL_NG
		call asErrorHTML()
		exit function
	case SQL_SUCCESS
		if aglngKigyoCnt<2 then
			agintError = 3
			call asErrorHTML()
			exit function
		end if	
	end select
	
	afGetKigyoM = true	'戻値セット
	
end function
%>

<%
function afGetTenpoM()
'************************************************************************
'*  関数名　　	: afGetTenpoM() 
'*  版数　　　	: 001
'*  機能概要　	: 検索条件の店舗データ取得
'*  引数　　　	: 無し
'*  戻り値　　	: True : 成功  False : 失敗
'*  備考　　　	: 
'*  更新履歴		: 2004/07/01 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim xSql	
	Dim aplngIndex		'ﾙｰﾌﾟｶｳﾝﾀ
	
	afGetTenpoM = false		'戻り値初期化
	
	'SQL文作成
	xSql = " SELECT 0,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)"
	xSql = xSql & ",店舗名称 FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & " AND 店舗区分=0"
	xSql = xSql & " UNION SELECT 企業CD,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)"
	xSql = xSql & ",店舗名称 FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & " AND 店舗区分=0"
	xSql = xSql & " ORDER BY 1,2"

	'検索データの取得
	apstrTenpoResult = cfMkArraySearchData(xSql,aglngTenpoCnt,apstrTenpoData,false)		
	select case apstrTenpoResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		agintError = 2
		call asErrorHTML()
		exit function
	case SQL_NG
	'Dbエラー時処理
		agintError = SQL_NG
		call asErrorHTML()
		exit function
	end select

	'選択無し対応のため、全店舗分の店舗ｺｰﾄﾞも変数にもっておく
	agstrTenpoData = ""
	for aplngIndex = 0 to ubound(apstrTenpoData,2)
		if clng(apstrTenpoData(0,aplngIndex))<>0 then
			agstrTenpoData = agstrTenpoData & apstrTenpoData(1,aplngIndex)
		end if
	next
	afGetTenpoM = true		'戻り値セット
	
end function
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
'*  更新履歴　: 2004/07/08 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim apintIdx
	Dim apintDfltYear		'対象年初期値
	Dim apintDfltMonth		'対象月初期値
	Dim apintDfltTenpo		'対象店舗初期値
	
	apintDfltYear = cint(left(agstrDefMonth,4))
	apintDfltMonth = cint(right(agstrDefMonth,2))
	apintDfltTenpo = 0

	cgstrSecondValueNm	= "valTenpo"								'リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtTenpo"									'リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo"								'リスト店舗毎カウント JAVA格納配列名
	call csMoveArray(apstrKigyoData,cgintFirst)						'配列セット(企業)
	call csMoveArray(apstrTenpoData,cgintSecond)					'配列セット(店舗)
	call csMakeSecondArray(apstrTenpoResult,aglngKigyoCnt,0,0,1,2)	'Java配列セット

	call csChgSecondListValue
	
%>
	<!--HTML本文開始-->
	<body onload="csChgSecondListValue(frmKensaku.selTenpoList,0,null,false,true,valTenpo,txtTenpo,cntTenpo);asGetFlg();"
		  onunload="asWindowChk();">
	<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraMeisai">

	<!--検索条件ヘッダ-->
	<table ALIGN="center" WIDTH="370px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">

    <tr>
		<td WIDTH="60px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
			<font color="white">対象年月</font>
		</td>
		<td noWrap HEIGHT="20px" bgcolor="<% = SELL_TABLE_FIELD %>" id="idTaisyo">
			<select size="1" name="TaisyoYear" style="HEIGHT: 20px; WIDTH: 55px">
			<%	for apintIdx = cint(left(agstrDefDay,4)) - URIAGE_YEARRANGE to cint(left(agstrDefDay,4))+1 %>
			<%		if apintIdx = apintDfltYear then%>
						<option value="<% = apintIdx %>" selected><%=apintIdx%></option>
			<%		else%>	
						<option value="<% = apintIdx %>"><%=apintIdx%></option>
			<%		end if%>			
			<%	next%>
			</select>&nbsp;年&nbsp;
			<select name="TaisyoMonth" size="1" style="HEIGHT: 20px; WIDTH: 40px">
			<%	for apintIdx = 1 to 12 
					if apintIdx = apintDfltMonth then%>
						<option value="<% = right("00" & apintIdx,2) %>" selected><%=apintIdx%></option>
			<%		else%>									
						<option value="<% = right("00" & apintIdx,2) %>"><%=apintIdx%></option>
			<%		end if%>	 	
			<%	next%>
			</select>&nbsp;月度&nbsp;
		</td>
		<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
			<input type="button" value="入力リセット" style="WIDTH: 100px" id="reset1" name="btnReset" 
			       onclick="reset();csChgSecondListValue(frmKensaku.selTenpoList,0,null,false,true,valTenpo,txtTenpo,cntTenpo);asGetFlg();">
		</td>
	</tr>

	<!--企業名-->
	<tr height="21px">
		<td nowrap bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">企業名(R)</font></td>
		<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
			<select size="1" id="KigyoCdList" name="selKigyoList" style="WIDTH:100%" align="left" onchange="csChgSecondListValue(frmKensaku.selTenpoList,this.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo);hidKigyoCd.value=selKigyoList.value">
			<%
			call csMakeList(apstrKigyoData,0,1,null,false,aglngKigyoCnt)
			%>	
			</select></td></tr>
	<tr>
		<td WIDTH="60px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
			<font color="white">店舗名</font>
		</td>
		<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
			<table BORDER="0" CELLSPACING="0" CELLPADDING="1">
				<tr>
					<td>
						<select name="selTenpoList" style="WIDTH: 200px" multiple size="3">
								<option value="0" selected>選択無し</option>
								<%	
								for agintIndex=0 to aglngTenpoCnt-1
								%>
								<option value="<% = apstrTenpoData(0,agintIndex)%>"><% = apstrTenpoData(1,agintIndex) %></option>
								<%
								next
								%>
						</select>
					</td>
				</tr>
			</table>
		</td>
	</tr>
	<tr>
		<td WIDTH="60px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
			<font color="white">週計区分</font>
		</td>
		<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
			<input type="radio" name="rdoWeekKbn" value="0" onclick="csSetCookie('DefaultFlg',this.value);">週初日
			<input type="radio" name="rdoWeekKbn" value="1" onclick="csSetCookie('DefaultFlg',this.value);">月初</td></tr>

	</table>
		<input type="hidden" name="hidKigyoCd" value="<% = apFcOwnerKigyoCd %>">
		<input type="hidden" name="hidTenpoCnt" value="<% = aglngTenpoCnt %>">
		<input type="hidden" name="hidTenpoData" value="<% = agstrTenpoData %>">
		<input type="hidden" name="hidSysYear" value="<% = DatePart("yyyy",now) %>">
		<input type="hidden" name="hidSysMonth" value="<% = DatePart("m",now) %>">
		<input type="hidden" name="hidSysDay" value="<% = DatePart("d",now) %>">
		<input type="hidden" name="hidGatudo" value="<% = right(agstrGetudo,2) %>">
		<input type="hidden" name="hidKessanD" value="<% = agstrKessanD %>">
		<input type="hidden" name="hidKessanM" value="<% = agstrKessanM %>">
		<input type="hidden" name="rdoKeihi" value="0">
	</form>
	</body>

	</html>
<%
End Sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/07/08 Ver 001 版数を001とする  by toho大森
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


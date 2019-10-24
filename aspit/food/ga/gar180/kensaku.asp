<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<%
'************************************************************************
'*  ﾌｧｲﾙ名			: kesaku.asp
'*  版数			: 003
'*  機能概要		: 検索画面を表示
'*  備考			:
'*  更新履歴　　	: 2001/10/11 Ver 001 版数を001とする  by 中本
'*			　　	: 2008/04/08 Ver 002 検索条件追加  　 by 姫原
'*					: 2009/06/04 Rev 9.6.4 PF2次フェーズ by 田中
'************************************************************************
	'■ 定数宣言
	Const P_CON_MAX_TENPO_NUM = 200

	'■ 変数宣言
	Dim aplngKigyoCd		'所属企業ｺｰﾄﾞ
	Dim aplngTenpoCd		'店舗ｺｰﾄﾞ
	Dim apstrSysDate		'ｼｽﾃﾑ日付
	Dim apintError			'ｴﾗｰ処理ｺｰﾄﾞ
	Dim apstrDefYM			'初期表示年月(YYYYMM)
	Dim apstrKBN			'店舗区分
	Dim apstrGetudo			'今日の年月度(YYYYMM)
	Dim apstrKitenbi		'基点日
	Dim apblnFlgLinked		'他PGからの遷移フラグ
	'店舗選択用データ
	Dim apstrTenpoDataTbl()	'店舗保存配列
	Dim apstrTenpoDataCnt	'店舗保存配列・件数
	Dim apstrTenpoData		'全店舗ｺｰﾄﾞ格納文字列
	

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">
<%
	'店舗選択ウィンドウ
	Call csOpenTenpoSubWinS_multiChk()
	
	'クッキー処理
	Call csSetCookie
	Call csGetCookie
%>
<script Language="JavaScript">
<!--
	var apFlg;
	//ﾌﾞﾗｳｻﾞの戻るﾎﾞﾀﾝを無効化
	history.forward();
	var subWin;
	//ｳｲﾝﾄﾞｳを閉じる
	function asWindowChk()
	{
	if (subWin==null){
		return true;
	}
	if (subWin.closed){
		return true;
	}else{
		subWin.close();
	}
}	

// クッキー保存
function asjSetCookie(){
	//表示順
	csSetCookie('Sort',frmKensaku.hidSort.value);
	//日計・累計
	csSetCookie('Gokei',frmKensaku.hidGokei.value);
	//売上
	csSetCookie('Uriage',frmKensaku.hidUriage.value);
	//同日・同曜日
	csSetCookie('Day',frmKensaku.hidDay.value);
}

// クッキー保存値取得
function asjGetCookie(){

	var xSort = "";
	xSort = csGetCookie("Sort");
	if (xSort == ""){xSort = 1;}
	if (xSort == "0"){xSort = 1;}
	frmKensaku.rdoSort[parseInt(xSort-1)].checked = true;
	frmKensaku.hidSort.value = xSort;
	
	var xGokei = csGetCookie("Gokei");
	if (xGokei == ""){xGokei = 0;}
	frmKensaku.rdoGokei[parseInt(xGokei)].checked = true;
	frmKensaku.hidGokei.value = xGokei;

<%If Trim(CStr(Request("hidPhase"))) <> "1" then%>
	// 他PGからの遷移時以外の場合、クッキー値を取得
	var xUriage = csGetCookie("Uriage");
	if (xUriage == ""){xUriage = 0;}
	frmKensaku.rdoUriage[parseInt(xUriage)].checked = true;
	frmKensaku.hidUriage.value = xUriage;
	
	var xDay = csGetCookie("Day");
	if (xDay == ""){xDay = 0;}
	frmKensaku.rdoDay[parseInt(xDay)].checked = true;
	frmKensaku.hidDay.value = xDay;
<%End If%>	
}

// 検索条件チェック
function asCheckSearch(){
	var i;
	var tenpoCnt;
	var flgNoSelect;
	
	tenpoCnt = 0;
	flgNoSelect = false;
	if (frmKensaku.selTenpo != undefined) {
		//選択店舗数を数える
		for (i=0; i<frmKensaku.selTenpo.length; i++) {
			if (frmKensaku.selTenpo.options[i].selected == true) {
				//選択されている店舗
				if (frmKensaku.selTenpo.options[i].value == 0) {
					//選択無しが選択されている場合
					flgNoSelect = true;
					i = frmKensaku.selTenpo.length
					tenpoCnt = frmKensaku.selTenpo.length
				} else {
					tenpoCnt = tenpoCnt + 1;
				}
			}
		}
		//選択可能店舗数をオーバーしていないかチェック
		if (tenpoCnt > <% = P_CON_MAX_TENPO_NUM%>) {
			alert('選択可能な店舗数をオーバーしています。');
			return false;
		}
	}
	
	return true;
}

-->
</script>
</head>
<%
	Call asMain()
%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 002
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/11 Ver 001 版数を001とする  by 中本
'*          　: 2010/02/02 Ver 002 店舗区分の取得処理を日付データ取得処理の前に移動 by 鈴木
'************************************************************************
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'ｾｯｼｮﾝ/ｼｽﾃﾑ値を取得
	aplngKigyoCd   = CLng(Trim(CStr(Session("wk_ComCD"))))
	aplngTenpoCd   = CLng(Trim(CStr(Session("wk_BrcCD"))))
	apstrSysDate   = Left(cfSetDatetime(), 10)
	apblnFlgLinked = Trim(CStr(Request("hidPhase"))) = "1"
	
	'店舗区分を取得
	If (afGetTenpoKbn = False) Then
		Call asErrorHTML
		Exit Sub
	End If
	
	'検索条件の日付ﾃﾞｰﾀ取得
	If (afGetHiduke = False) Then
		Call asErrorHTML
		Exit Sub
	End If
	
	'検索条件の店舗ﾃﾞｰﾀ取得
	If (afGetTenpo = False) Then
		Call asErrorHTML
		Exit Sub
	End If
	
	Call csOpenTenpoSubWinS_multiChk()
	
	'HTML作成
	Call asMakeHTML
	
End Sub
%>

<%
Function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: Function afGetTenpoKbn() 
'*  版数　　　: 001
'*  機能概要　: 店舗区分を取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/02/02 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xSql		'SQL文

	afGetTenpoKbn = False

	'店舗ｺｰﾄﾞが本部か店舗か判断
	xSql = ""
	xSql = xSql & "SELECT 店舗区分"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & "   AND 店舗CD = " & aplngTenpoCd
	Select Case cfGetSearchData(xSql, apstrKBN, True)
		Case SQL_NG
			'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afGetTenpoKbn(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar180")
			apintError = SQL_NG
			Exit Function
		Case SQL_DATA_NONE
			'検索ﾃﾞｰﾀ無し
			apintError = 2
			Exit Function
		Case SQL_SUCCESS
	End Select

	afGetTenpoKbn = True

End Function
%>

<%
Function afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/11 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim xSql			'SQL文字列
	Dim xintKensu		'件数
	Dim xarrData()		'決算ﾃﾞｰﾀ
	Dim xstrKessanD		'決算日
	Dim xstrKessanM		'決算月
	Dim xintNendoFlg	'年度ﾌﾗｸﾞ
	Dim xintGetudoFlg	'月度ﾌﾗｸﾞ
	Dim xstrDefDay
    Dim xTemp
	Dim xCol
	Dim xTo
	
	'決算月・決算日を抽出
	xSql = "Select 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,売上初期日付,店舗売上初期日付" & _
			   " From M_企業 LEFT JOIN M_企業修正 " & _
	           " ON M_企業.企業CD=M_企業修正.企業CD " & _
	           " Where M_企業.企業CD=" & aplngKigyoCd & "" 

	Select Case cfMkArraySearchData(xSql,xintKensu,xarrData,True)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(Err.Number,"afGetHiduke(kensaku.asp):" & "【SQL】" & xSql, "Error", "gar180")
			apintError = SQL_NG
			Exit Function
		Case SQL_DATA_NONE
			'検索ﾃﾞｰﾀ無し
			apintError = 1
			Exit Function
		Case SQL_SUCCESS
	End Select
		
	'決算日を求める
	xstrKessanD = right("00" & xarrData(1,0),2)	'決算日
	xstrKessanM = right("00" & xarrData(0,0),2)	'決算月
	xintNendoFlg = xarrData(2,0)					'年度ﾌﾗｸﾞ
	xintGetudoFlg = xarrData(3,0)					'月度ﾌﾗｸﾞ
	
	'月度を検索
	Call csGetGetudo(apstrSysDate,xstrKessanD,xintGetudoFlg,apstrGetudo)
	'年度を検索
	Call csGetGetudoDate(apstrGetudo,xstrKessanD,xintGetudoFlg,apstrKitenbi,xTo)

	'初期表示日付を算出
	If apstrKbn = "1" Then
		xCol = 4
	Else
		xCol = 5
	End If
	
	If xarrData(xCol,0)="" Or isNull(xarrData(xCol,0)) Then
		xTemp = 0
	Else
		xTemp = xarrData(xCol,0)
	End If
	xstrDefDay = Format(DateAdd("d",-1*cint(xTemp),apstrSysDate),"yyyy/mm/dd")
	'初期表示月度を検索
	Call csGetGetudo(xstrDefDay,xstrKessanD,xintGetudoFlg,apstrDefYM)
	
	afGetHiduke = True

End Function
%>

<%
Function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/11 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim xSql		'SQL文
	Dim xIdx		'ﾙｰﾌﾟｶｳﾝﾀ

	afGetTenpo = False
	
	'店舗配列取得
	Select Case cfGetTenpo(aplngKigyoCd, apstrKitenbi, 0, apstrTenpoDataCnt, apstrTenpoDataTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number,"afGetTenpo(kensaku.asp):店舗配列取得エラー" & err.Description & ")", "Error", "gar180")
			apintError = SQL_NG
			Exit Function
			
		Case SQL_DATA_NONE,SQL_DATA_DEL
			apintError = 1
			Exit Function
			
	End Select
	
	'選択無し対応のため、全店舗分の店舗ｺｰﾄﾞも変数にもっておく
	apstrTenpoData = ""
	For xIdx = 0 To UBound(apstrTenpoDataTbl,2)
		If apstrTenpoData <> "" Then
			apstrTenpoData = apstrTenpoData + ","
		End If
		apstrTenpoData = apstrTenpoData & apstrTenpoDataTbl(0,xIdx)
	Next

	afGetTenpo = True

End Function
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
'*  更新履歴　: 2001/10/11 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim xIdx
	Dim xintDfltYear	'対象年初期値
	Dim xintDfltMonth	'対象月初期値
	Dim xintDfltTenpo	'対象店舗初期値
	Dim xintUriage		'純売上か総売上か
	Dim xintDay			'同日か同曜日か
	
	If apblnFlgLinked Then
		'月別予算実績表からリンク時
		xintDfltYear = CInt(Left(Request("hidNendo"), 4))
		xintDfltMonth = CInt(Right(Request("hidNendo"), 2))
		xintDfltTenpo = CLng(Trim(CStr(Request("hidTenpoCd"))))
		xintUriage = 0
		If IsNumeric(Trim(CStr(Request("hidUriage")))) Then
			xintUriage = CInt(Trim(CStr(Request("hidUriage"))))
		End If
		xintDay = 0
		If IsNumeric(Trim(CStr(Request("hidDay")))) Then
			xintDay = CInt(Trim(CStr(Request("hidDay"))))
		End If
	Else
		'通常起動時
		xintDfltYear  = CInt(Left(apstrDefYM, 4))
		xintDfltMonth = CInt(Right(apstrDefYM, 2))
		xintDfltTenpo = aplngTenpoCd
		xintUriage    = 0
		xintDay       = 0
	End If
	
%>
<!--HTML本文開始-->
<body onload = "asjGetCookie();<%If apblnFlgLinked Then Response.Write("parent.asjAutoLoad();") End If%>" onunload="asWindowChk();">
<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraMeisai">
	
	<table ALIGN="center" width="450px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td nowrap width="20%" bgcolor="<% = SELL_TABLE_TITLE %>" rowspan="3">
			<font color="white">検索条件</font>
		</td>
		<td nowrap width="54%" bgcolor="<% = SELL_TABLE_FIELD %>">
			<input type="hidden" value="1" name="hidSort">
			<input type="radio" value="1" name="rdoSort" onclick="frmKensaku.hidSort.value=1" checked>日順
			<input type="radio" value="2" name="rdoSort" onclick="frmKensaku.hidSort.value=2">金額順
			<input type="radio" value="3" name="rdoSort" onclick="frmKensaku.hidSort.value=3">客数順
		</td>
		<td nowrap width="*" bgcolor="<% = SELL_TABLE_FIELD %>">
			<input type="button" value="入力リセット" style="width:100%;" name="btnReset" onclick="reset();asjGetCookie();asWindowChk();">
		</td>
	</tr>	
	<tr>
		<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2" nowrap>
			<input type="hidden" value="0" name="hidGokei">
			<input type="radio" value="0" name="rdoGokei" onclick="frmKensaku.hidGokei.value=0" checked>日計
			<input type="radio" value="1" name="rdoGokei" onclick="frmKensaku.hidGokei.value=1">累計
		</td>
	</tr>
	<tr>
		<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="1" nowrap>
			<input type="hidden" value="<%= xintUriage%>" name="hidUriage">
			<input type="radio" value="0" name="rdoUriage" onclick="frmKensaku.hidUriage.value=0" <%If xintUriage =  0 Then Response.Write("checked") End If%>>純売上
			<input type="radio" value="1" name="rdoUriage" onclick="frmKensaku.hidUriage.value=1" <%If xintUriage <> 0 Then Response.Write("checked") End If%>>総売上
		</td>
		<td bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
			<input type="hidden" value="<%= xintDay%>" name="hidDay">
			<input type="radio" value="0" name="rdoDay" onclick="frmKensaku.hidDay.value=0" <%If xintDay =  0 Then Response.Write("checked") End If%>>同日
			<input type="radio" value="1" name="rdoDay" onclick="frmKensaku.hidDay.value=1" <%If xintDay <> 0 Then Response.Write("checked") End If%>>同曜日
		</td>
	</tr>
	<tr>
		<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
			<font color="white">対象年月</font>
		</td>
		<td noWrap HEIGHT="20px" bgcolor="<% = SELL_TABLE_FIELD %>" colspan="3" id="idTaisyo">
			<select size='1' name='TaisyoYear' style='height:20px; width:60px'>
			<%For xIdx = CInt(left(apstrGetudo,4)) - URIAGE_YEARRANGE To CInt(left(apstrGetudo,4))%>
				<%If xIdx = xintDfltYear Then%>
				<option value='<% = xIdx %>' selected><%=xIdx%></option>
				<%Else%>	
				<option value='<% = xIdx %>'><%=xIdx%></option>
				<%End If%>			
			<%Next%>
			</select>&nbsp;年&nbsp;
			<select name='TaisyoMonth' size='1' style='height:20px; width:40px'>
			<%For xIdx = 1 To 12%> 
				<%If xIdx = xintDfltMonth Then%>
				<option value='<% = right("00" & xIdx,2) %>' selected><%=xIdx%></option>
				<%Else%>									
				<option value='<% = right("00" & xIdx,2) %>'><%=xIdx%></option>
				<%End If%>	 	
			<%Next%>
			</select>&nbsp;月度&nbsp;
		</td>
	</tr>
	<%If apstrKBN = "1" Then%>
	<%'本部の場合のみ店舗検索を表示%>
	<tr>
		<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
			<font color="white">店舗名</font>
		</td>
		<td bgcolor="<% = SELL_TABLE_FIELD %>">
			<select name="selTenpo" style="width:100%" multiple size="3">
			<%If apblnFlgLinked Then%>
				<%'月別予算実績表からリンク時%>
				<option value="NOSELECT">選択無し</option>
				<%For xIdx=0 To apstrTenpoDataCnt-1%>
				<option value="<% = apstrTenpoDataTbl(0,xIdx)%>" <%If CInt(apstrTenpoDataTbl(0,xIdx)) = xintDfltTenpo Then Response.Write("selected") End If%>><% = apstrTenpoDataTbl(1,xIdx) %></option>
				<%Next%>
			<%Else%>
				<%'通常起動時%>
				<option value="NOSELECT" selected>選択無し</option>
				<%For xIdx=0 To apstrTenpoDataCnt-1%>
				<option value="<% = apstrTenpoDataTbl(0,xIdx)%>"><% = apstrTenpoDataTbl(1,xIdx) %></option>
				<%Next%>
			<%End If%>
			</select>
		</td>
		<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
				<input type="button" value="店舗検索" style="width:100%" name="btnSearchTenpo" 
					onclick="csOpenTenpoSubWinS_multiChk('frmKensaku.selTenpo',<%=aplngKigyoCd%>,'<%=apstrKitenbi%>',0,0)">
		</td>
	</tr>
	<%Else%>
	<input type="hidden" name="selTenpo" value="<%= aplngTenpoCd%>">
	<%End If%>
	<tr>
		<td nowrap bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">グラフ表示</FONT>
		</td>
		<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" colspan="3">
			１頁&nbsp;
			<select size="1" name="selDayPerPage" style="width:50px">
				<%For xIdx = 1 To 31%>
				<option value="<%=xIdx%>" <%If xIdx = 31 Then Response.Write("selected") End If%>><%=xIdx%></option>
				<%Next%>
			</select>
			行
		</td>
	</tr>
	</table>
	<input type="hidden" name="selKigyo"     value="<%= aplngKigyoCd %>">
	<%If apstrKBN = "1" Then%>
	<input type="hidden" name="hidTenpoData" value="<%= apstrTenpoData %>">
	<%Else%>
	<input type="hidden" name="hidTenpoData" value="<%= xintDfltTenpo%>">
	<%End If%>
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
'*  更新履歴　: 2001/10/11 Ver 001 版数を001とする  by 中本
'************************************************************************
%>
<script Language="JavaScript">
<!--
function GotoError()
{
	top.location.href = "error.asp?errorCd=<% = apintError %>";
}
-->
</script>
<body OnLoad="GotoError();"></body>
<%
End Sub
%>

<script Language="JavaScript">
<!--

//対象期間チェック
function afTenpoChk()
{
	//「累計」が選択されていないか？
	if (frmKensaku.rdoGokei[1].checked == true) {
		alert("グラフを選択した場合は、検索条件に「日計」を指定してください")
		return false;
	}  

	var xTenpoKbn = <%=apstrKBN%>;
	//店舗起動の場合はチェック不要
	if (xTenpoKbn != "1"){
		return true;
	}

	return true;
}

//-->
</script>

<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 売掛一覧の検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2010/08/17 Ver 001 新規作成  by 土井
'************************************************************************
%>
<%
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
<link rel="StyleSheet" type="text/css" href="<% = Selling_StyleSheet %>">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

//クッキー保存
function asjSetCookie(){

	//表示区分
	if (frmKensaku.rdoDisp[0] != undefined) {
		if (frmKensaku.rdoDisp[0].checked == true) {
			csSetCookie('gur070_disp',"0");
		} else {
			if (frmKensaku.rdoDisp[1].checked == true) {
				csSetCookie('gur070_disp',"1");
			} else {
				if (frmKensaku.rdoDisp[2].checked == true) {
					csSetCookie('gur070_disp',"2");
				} else {
					csSetCookie('gur070_disp',"3");
				}
			}
		}
	}
	
	//買掛承認
	if (frmKensaku.rdoSyonin[0] != undefined) {
		if (frmKensaku.rdoSyonin[0].checked == true) {
			csSetCookie('gur070_syonin',"0");
		} else {
			if (frmKensaku.rdoSyonin[1].checked == true) {
				csSetCookie('gur070_syonin',"1");
			} else {
				csSetCookie('gur070_syonin',"2");
			}
		}
	}
	
	//出力単位
	if (frmKensaku.rdoTani[0] != undefined) {
		if (frmKensaku.rdoTani[0].checked == true) {
			csSetCookie('gur070_Tani',"0");
		} else {
			csSetCookie('gur070_Tani',"1");
		}
	}
	
	//金額表示区分
	if (frmKensaku.rdoDispMoneyKbn[0] != undefined) {
		if (frmKensaku.rdoDispMoneyKbn[0].checked == true) {
			csSetCookie('gur070_Tanka',"0");
		} else {
			csSetCookie('gur070_Tanka',"1");
		}
	}
	
}

//クッキー保存値取得
function asjGetCookie(){

	//表示区分
	if (frmKensaku.rdoDisp[0] != undefined) {
		var xDisp = "";
		xDisp = csGetCookie("gur070_disp");
		if (xDisp == "1") {
			frmKensaku.rdoDisp[0].checked = false
			frmKensaku.rdoDisp[1].checked = true
			frmKensaku.rdoDisp[2].checked = false
			frmKensaku.rdoDisp[3].checked = false
		} else {
			if (xDisp == "0") {
				frmKensaku.rdoDisp[0].checked = true
				frmKensaku.rdoDisp[1].checked = false
				frmKensaku.rdoDisp[2].checked = false
				frmKensaku.rdoDisp[3].checked = false
			} else {
				if (xDisp == "2") {
					frmKensaku.rdoDisp[0].checked = false
					frmKensaku.rdoDisp[1].checked = false
					frmKensaku.rdoDisp[2].checked = true
					frmKensaku.rdoDisp[3].checked = false
				} else {
					frmKensaku.rdoDisp[0].checked = false
					frmKensaku.rdoDisp[1].checked = false
					frmKensaku.rdoDisp[2].checked = false
					frmKensaku.rdoDisp[3].checked = true
				}
			}
		}
	}	

	//買掛承認
	if (frmKensaku.rdoSyonin[0] != undefined) {
		var xDisp = "";
		xDisp = csGetCookie("gur070_syonin");
		if (xDisp == "1") {
			frmKensaku.rdoSyonin[0].checked = false
			frmKensaku.rdoSyonin[1].checked = true
			frmKensaku.rdoSyonin[2].checked = false
		} else {
			if (xDisp == "0") {
				frmKensaku.rdoSyonin[0].checked = true
				frmKensaku.rdoSyonin[1].checked = false
				frmKensaku.rdoSyonin[2].checked = false
			} else {
				frmKensaku.rdoSyonin[0].checked = false
				frmKensaku.rdoSyonin[1].checked = false
				frmKensaku.rdoSyonin[2].checked = true
			}
		}
	}	

	//出力単位
	if (frmKensaku.rdoTani[0] != undefined) {
		var xTanka = "";
		xTanka = csGetCookie("gur070_Tani");
		if (xTanka == "1") {
			frmKensaku.rdoTani[0].checked = false
			frmKensaku.rdoTani[1].checked = true
		} else {
			frmKensaku.rdoTani[0].checked = true
			frmKensaku.rdoTani[1].checked = false
		}
	}

	//金額表示区分
	if (frmKensaku.rdoDispMoneyKbn[0] != undefined) {
		var xTanka = "";
		xTanka = csGetCookie("gur070_Tanka");
		if (xTanka == "1") {
			frmKensaku.rdoDispMoneyKbn[0].checked = false
			frmKensaku.rdoDispMoneyKbn[1].checked = true
		} else {
			frmKensaku.rdoDispMoneyKbn[0].checked = true
			frmKensaku.rdoDispMoneyKbn[1].checked = false
		}
	}
}

-->
</script>
</head>

<%
'変数宣言
Dim aglngShiiresakiCd			'ログイン企業コード
Dim agstrSessionID				'セッションID
Dim agstrKigyoDataTbl()			'企業保存配列
Dim agintKigyoDataCnt			'企業保存配列・件数
Dim agintError					'エラー処理コード
Dim agstrSysDate				'システム日付
Dim i							'カウンタ
Dim apblnFlgDispKbn				'表示区分
Dim apblnFlgSyoninKbn			'買掛承認区分
Dim apblnFlgDispMoneyKbn		'金額表示区分
	
	Call csSetCookie
	Call csGetCookie
	
	call asMain()
	call csOpenKigyoSubWin4()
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
'*  更新履歴　: 2010/08/17 Ver 001 新規作成  by 土井
'************************************************************************
	
	aglngShiiresakiCd   = Session("wk_ComCD")
	agstrSessionID = Session.SessionID

	'システム日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)

	'企業仕入先データ取得
	If (afGetKigyoShiiresaki = False) Then
		Call asErrorHTML
		Exit Sub
	End If
		
	'検索条件の企業データ取得
	If (afGetKigyo = False) Then
		Call asErrorHTML
		Exit Sub
	End If

	'金額表示区分の表示フラグを取得
	If (afGetFlgMoneyDispKbn = False) Then
		Call asErrorHTML
		Exit Sub
	End If
		
	'HTML作成
	Call asMakeHTML
	
End Sub
%>

<%
Function afGetKigyoShiiresaki()
'************************************************************************
'*  関数名　　: function afGetKigyoShiiresaki() 
'*  版数　　　: 001
'*  機能概要　: 企業仕入先データの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/08/17 Ver 001 新規作成  by 土井
'************************************************************************
Dim xSql
Dim xarrTempData()
Dim xlngTempCnt

	afGetKigyoShiiresaki = False
	
	'「表示区分」項目の表示有無（買掛承認区分=有りが含まれているか確認）
	xSql = "SELECT 企業CD FROM M_企業仕入先 "
	xSql = xSql & "WHERE 仕入先CD = " & aglngShiiresakiCd
	xSql = xSql & " AND IsNull(買掛締承認区分,0) <> 0" 			   
	Select Case cfMkArraySearchData(xSql, xlngTempCnt, xarrTempData, True)
		Case SQL_NG
			Call csOutputLogTxt(Err.number, "afGetKigyoShiiresaki(kensaku.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			agintError = 99
			Exit Function
	End Select	
	'フラグ設定
	apblnFlgDispKbn = (xlngTempCnt <> 0)

	'「買掛承認」項目の表示有無（買掛承認区分=有(承認有り)が含まれているか確認）
	xSql = "SELECT 企業CD FROM M_企業仕入先 "
	xSql = xSql & "WHERE 仕入先CD = " & aglngShiiresakiCd
	xSql = xSql & " AND IsNull(買掛締承認区分,0) = 1"	 			   
	Select Case cfMkArraySearchData(xSql, xlngTempCnt, xarrTempData, True)
		Case SQL_NG
			Call csOutputLogTxt(Err.number, "afGetKigyoShiiresaki(kensaku.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			agintError = 99
			Exit Function
	End Select	
	'フラグ設定
	apblnFlgSyoninKbn = (xlngTempCnt <> 0)

	afGetKigyoShiiresaki = True
	
End Function
%>

<%
Function afGetKigyo()
'************************************************************************
'*  関数名　　: function afGetKigyo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の企業データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/08/17 Ver 001 新規作成  by 土井
'************************************************************************
Dim xSql	'SQL文
Dim xResult	'結果フラグ
Dim aplngIdx	'ループカウンタ

	afGetKigyo = False
			   
	xSql = "SELECT M_企業選択.企業CD, M_企業.企業略称 "
	xSql = xSql & "FROM M_企業選択 INNER JOIN M_企業 ON (M_企業選択.企業CD = M_企業.企業CD) "
	xSql = xSql & "WHERE M_企業選択.仕入先CD = " & aglngShiiresakiCd & " "
	xSql = xSql & "ORDER BY M_企業選択.企業CD"
	
	xResult = cfMkArraySearchData(xSql, agintKigyoDataCnt, agstrKigyoDataTbl, True)
	select case xResult
		case SQL_NG
			Call csOutputLogTxt(Err.number, "afGetKigyo(kensaku.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			agintError = 99
			exit function
		case SQL_DATA_NONE
			agintError = 1
			exit function
		case SQL_SUCCESS
	end select

	afGetKigyo = True
	
End Function
%>

<%
Function afGetFlgMoneyDispKbn()
'************************************************************************
'*  関数名　　: Function afGetFlgMoneyDispKbn() 
'*  版数　　　: 001
'*  機能概要　: 金額表示区分の表示フラグを取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/08/17 Ver 001 新規作成　by 土井
'************************************************************************
	Dim xSql
	Dim xIdx
	Dim xarrTempData()
	Dim xlngTempCnt

	afGetFlgMoneyDispKbn = False
	
	'SQL文作成
	xSql = ""
	xSql = xSql & "SELECT 店舗CD"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & " WHERE 企業CD IN ("
	For xIdx = 0 To Ubound(agstrKigyoDataTbl, 2)
		If xIdx <> 0 Then
			xSql = xSql & ","
		End If
		xSql = xSql & agstrKigyoDataTbl(0, xIdx)
	Next
	xSql = xSql & " ) "
	xSql = xSql & "   AND FC区分 = 1"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xlngTempCnt, xarrTempData, True)
		Case SQL_NG
			Call csOutputLogTxt(Err.number, "afGetFlgMoneyDispKbn(kensaku.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			agintError = 99
			Exit Function
	End Select
	
	'フラグ設定
	apblnFlgDispMoneyKbn = (xlngTempCnt <> 0)
	
	'正常終了
	afGetFlgMoneyDispKbn = True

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
'*  更新履歴　: 2010/08/17 Ver 001 新規作成  by 土井
'************************************************************************
Dim aplngYear_First		'年始め
Dim aplngYear_Last		'年終わり
Dim aplngIdx			'ループカウンタ
Dim apstrSql
Dim apintYear
Dim apintMonth
	
	'年始め、終わりセット
	aplngYear_First = DatePart("yyyy",dateadd("yyyy",-1,now))
	aplngYear_Last = DatePart("yyyy",dateadd("yyyy",1,now))
	'システム日付セット	
	apintYear  = Year(Date())
	apintMonth = Month(Date())
%>
	
	<!--HTML本文開始-->
	<table height="100%" width="100%">
	<tr><td valign="middle" ALIGN="center">
	<body onload="frmKensaku.Taisho_Year.focus();asjGetCookie();">
	<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraPreview">

	<!--検索条件ヘッダ-->
	<table ALIGN="center" WIDTH="470px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = SELLING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELLING_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELLING_TABLE_BORDERCOLORLIGHT %>">
    <tr>
		<td WIDTH="70px" bgcolor="<% = SELLING_TABLE_TITLE %>" nowrap>
			<font color="white">締年月</font>
		</td>
		<td bgcolor="<% = SELLING_TABLE_FIELD %>" width="370px">
			<!--年To-->
			<select size="1" name="Taisho_Year" style="HEIGHT: 20px; WIDTH: 55px">
			<%
			for aplngIdx = aplngYear_First to  aplngYear_Last
				if aplngIdx = apintYear then	'システム年か？%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			年
			
			<!--月To-->
			<select size="1" name="Taisho_Month" style="HEIGHT: 20px; WIDTH: 40px">
			<%
			for aplngIdx = 1 to  12
				if aplngIdx = apintMonth then	'システム月か？%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			月
		</td>
		<td bgcolor="<% = SELLING_TABLE_FIELD %>">
		<input type="button" style="WIDTH: 100px" name="btnReset" value="入力リセット" onclick="reset();asjGetCookie();">
		</td>
	</tr>

	<%If apblnFlgDispKbn Then	'｢表示区分｣項目表示%>
	<tr>
		<td bgcolor="<% = SELLING_TABLE_TITLE %>" nowrap>
			<font color="white">表示区分</font>
		</td>
		<td bgcolor="<% = SELLING_TABLE_FIELD %>" colspan="2">
			<input name="rdoDisp" type="radio" value="0" checked>全て&nbsp;&nbsp;&nbsp;&nbsp;
			<input name="rdoDisp" type="radio" value="1">本締&nbsp;&nbsp;&nbsp;&nbsp;
			<input name="rdoDisp" type="radio" value="2">仮締&nbsp;&nbsp;&nbsp;&nbsp;
			<input name="rdoDisp" type="radio" value="3">締未処理
		</td>
	</tr>
	<%Else%>
		<input name="rdoDisp" type="hidden" value="0">
	<%End If%>

	<%If apblnFlgSyoninKbn Then	'｢買掛承認｣項目表示%>
	<tr>
		<td bgcolor="<% = SELLING_TABLE_TITLE %>" nowrap>
			<font color="white">買掛承認</font>
		</td>
		<td bgcolor="<% = SELLING_TABLE_FIELD %>" colspan="2">
			<input name="rdoSyonin" type="radio" value="0" checked>全て&nbsp;&nbsp;&nbsp;&nbsp;
			<input name="rdoSyonin" type="radio" value="1">承認済&nbsp;
			<input name="rdoSyonin" type="radio" value="2">未承認
		</td>
	</tr>
	<%Else%>
		<input name="rdoSyonin" type="hidden" value="0">
	<%End If%>

	<tr>
		<td bgcolor="<% = SELLING_TABLE_TITLE %>" nowrap>
			<font color="white">出力単位</font>
		</td>
		<td bgcolor="<% = SELLING_TABLE_FIELD %>" colspan="2">
			<input name="rdoTani" type="radio" value="0" checked>企業単位&nbsp;&nbsp;
			<input name="rdoTani" type="radio" value="1">店舗単位
		</td>
	</tr>

	<%If apblnFlgDispMoneyKbn Then	'｢金額表示区分｣項目表示%>
	<tr>
		<td bgcolor="<% = SELLING_TABLE_TITLE %>" nowrap>
			<font color="white">金額表示区分</font>
		</td>
		<td bgcolor="<% = SELLING_TABLE_FIELD %>" colspan="2">
			<input name="rdoDispMoneyKbn" type="radio" value="0" checked>本部金額&nbsp;&nbsp;
			<input name="rdoDispMoneyKbn" type="radio" value="1">店舗金額
		</td>
	</tr>
	<%Else%>
		<input name="rdoDispMoneyKbn" type="hidden" value="0">
	<%End If%>
	
	<tr>
		<td bgcolor="<% = SELLING_TABLE_TITLE %>" nowrap>
			<font color="white">企業名</font>
		</td>
		<td bgcolor="<% = SELLING_TABLE_FIELD %>"  width="370px">
			<select size="1" id="selKigyo" name="selKigyo" style="WIDTH:280px">
				<option value="NOSELECT" selected>選択なし</option>
			<%
			for i = 0 to ubound(agstrKigyoDataTbl,2)  
			%>
				<option value="<% = agstrKigyoDataTbl(0,i) %>"><% = agstrKigyoDataTbl(1,i) %>
				</option>
			<%		
			next
			%>
			</select>
		</td>
		<td bgcolor="<% = SELLING_TABLE_FIELD %>">
		<input type="button" style="WIDTH: 100px" name="btnReset" value="企業検索" onclick="csOpenKigyoSubWin4('frmKensaku.selKigyo');">
		</td>
	</tr>
	</table>
	
	</form>
	</body>
	</td></tr>
	</table>	

	</html>
<%

End Sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/08/17 Ver 001 新規作成  by 土井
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
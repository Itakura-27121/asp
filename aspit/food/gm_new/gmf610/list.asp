<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 1.0.0 
'*  機能概要　　　: 社員マスタの検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2001/07/12 Ver 1.0.0 版数を001とする  by 志藤
'*                : 2006/05/15 Ver 6.5.18 従業員承認機能の実装 by T.Yoshimura
'*                : 2007/11/30 Rev 7.11.29 シフトパターンでのシフト時間選択機能追加
'*                :                       ログ出力追加 by 安倍
'*                : 2009/12/15 Rev 9.12.15 閉店店舗対応 by Seike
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
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//検索範囲From＆Toのチェック
function afChkFromTo()
{	
	//全角から半角へ変更(From)
	<% csToHankaku "document.frmSearch.txtFrom" %>
	//数値チェック(From)
	<% csIsCode "document.frmSearch.txtFrom" %>
	//全角から半角へ変更(To)
	<% csToHankaku "document.frmSearch.txtTo" %>
	//数値チェック(To)
	<% csIsCode "document.frmSearch.txtTo" %>
	//大小比較チェック
	<% csNumcompare "document.frmSearch.txtFrom","document.frmSearch.txtTo" %>
	//名称検索SQLチェック
	<% csChkSQL "document.frmSearch.txtKana" %>
	return true;
}

//明細表示用
function afDataSend(xCd)
{
	//明細表示用
	frmSearch.hidSyainCd.value = xCd;
}
//表示件数セット
function asSetCookie(apintKensu)
{
	parent.fraCommand.document.frmKensaku.selHyoujiKensuList.value=apintKensu;
	parent.fraCommand.document.frmMishonin.selHyoujiKensuList.value=apintKensu;
	csSetCookie("DefaultKensu",apintKensu);
}
//承認リスト追加
function afAddShoninlist(shainCd, checked)
{
	if (checked) {
		frmShonindata.hidShoninlist.value = frmShonindata.hidShoninlist.value + shainCd + " ";
	} else {
		frmShonindata.hidShoninlist.value = frmShonindata.hidShoninlist.value.replace(shainCd + " ", "");
	}
}
// 承認チェック
function afChkShoninlistSubmit() {
	if(frmShonindata.hidShoninlist.value.length <= 0) {
		alert("対象を1つ以上選択してください");
		return false;
	}
	return true;
}
//承認チェック（Before用）
function afChkShoninlistBefore()
{
	if (frmShonindata.hidShoninlist.value.length > 0) {
		if (window.confirm("承認して改ページしますか？")) {
			frmBeforedata.hidShoninlist.value = frmShonindata.hidShoninlist.value;
			return true;
		} else {
			return false;
		}
	}
	return true;
}
//承認チェック（Next用）
function afChkShoninlistNext()
{
	if (frmShonindata.hidShoninlist.value.length > 0) {
		if (window.confirm("承認して改ページしますか？")) {
			frmNextdata.hidShoninlist.value = frmShonindata.hidShoninlist.value;
			return true;
		} else {
			return false;
		}
	}
	return true;
}

//-->
</script>
</head>

<%
	call csSetCookie

	Dim agstrTblData()		'検索結果データ	
	Dim aglngRcdNum			'レコードナンバー
	Dim aglngTotalData		'検索データ総数
	Dim agstrResultFlg      '検索結果フラグ
	Dim aglngSyainFrom		'社員検索範囲From
	Dim aglngSyainTo		'社員検索範囲To
	Dim aglngSyainTotal		'検索データトータル件数
	Dim agintSyainKensu		'検索データ表示件数
	Dim agstrSyain			'社員名
	Dim aglngCnt_i		    'カウンタ
	Dim agstrKensakuNm		'検索条件名称
	Dim aglngSyainCd		'社員CD

	Dim agintKbn			'店舗区分
	Dim aglngTenpoCnt
	Dim agstrTenpoData()
	Dim agintTaisyaKbn
	Dim agintShoninKbn
	Dim agintMishonin

	'メイン
		call asMain

Sub asMain()
Dim xTemp
Dim xTempData()
Dim apintIndx
'▼Rev 9.12.15	add▼
dim xSysDate
dim xTempGatsudo
dim xBaseDate
dim xTempDay
'▲by Seike		end▲


	'セッションチェック
	if not cfSessionChk then exit sub
	'表示件数
	agintSyainKensu = Request("selHyoujiKensuList")
	
	if Request("rdoTaisya")="" then
		agintTaisyaKbn=1
	else
		agintTaisyaKbn=Request("rdoTaisya")
	end if

	agintMishonin=cint(Request("hidMishonin"))

	xStr = "SELECT 店舗区分 FROM M_店舗 WHERE 企業CD = " & Session("WK_ComCD") & " AND 店舗CD = " & Session("WK_BrcCD")
	select case cfMkArraySearchData(xStr,xTemp,xTempData,true)
	case SQL_SUCCESS
		agintKbn = xTempData(0,0)
	case SQL_DATA_NONE
		call asDelHTML
		exit sub
	case SQL_NG
		Call csOutputLogTxt(Err.Number, "asMain(list.asp):" & Err.Description & ":" & xStr, "Error", "gmf610")
		call asErrorHTML
		exit sub
	end select

	if cint(agintKbn) = 1 then
		' 本部のみ未承認検索
		xStr = "SELECT 本部承認区分 FROM M_勤怠基本 WHERE 企業CD = " & Session("WK_ComCD")
		select case cfMkArraySearchData(xStr,xTemp,xTempData,true)
		case SQL_SUCCESS
			if isNull(xTempData(0,0)) = false then
				agintShoninKbn = xTempData(0,0)
			else
				agintShoninKbn = 0
			end if
'		case SQL_DATA_NONE
'			call asDelHTML
'			exit sub
		case SQL_NG
			Call csOutputLogTxt(Err.Number, "asMain(list.asp):" & Err.Description & ":" & xStr, "Error", "gmf610")
'			call asErrorHTML
'			exit sub
		case else
			agintShoninKbn = 0
		end select
	end if
	
	'初期検索画面表示
	if Request("hidKensakuHoukou") = "" then
		'HTML文作成
		%>
		<body onload="document.frmSearch.txtFrom.focus();">
		<center>
		<form action="list.asp" method="post" name="frmSearch" target="fraList">
		<input type="hidden" name="hidKensakuHoukou" value="0">
		<input type="hidden" name="hidRcdNumber" value="0">
		<table width="240px" height=20px ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
		<tr bgcolor=<% = MASTER_TABLE_TITLE %>>
		<td ALIGN="center"><font color=white>従業員検索</font></td>
		</tr>
		</table>
		<table width="240px" height=20px BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
			<tr>
				<td nowrap width="25%" bgcolor="<% = MASTER_TABLE_TITLE %>" >
				<font color="white">表示件数</font>
				</td>
				<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" >
					<select size="1" name="selHyoujiKensuList" style="WIDTH:45px">
						<%	
						for aglngCnt_i=5 to 25 step 5
							if aglngCnt_i=cint(agintSyainKensu) then	%>
							<option value="<%=aglngCnt_i%>" selected><%=aglngCnt_i%></option>
							<%else%>
							<option value="<%=aglngCnt_i%>"><%=aglngCnt_i%></option>
							<%end if
						next
						%>
						</select>件</td>	</tr>
				</td>
			</tr>
<%	if cint(agintKbn) = 1 then
'▼Rev 9.12.15▼---閉店店舗対応
		xStr = " SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD=" & Session("WK_ComCD")
		select case cfMkArraySearchData(xStr,xTemp,xTempData,true)
		case SQL_NG
		'DBエラー時処理
			Call csOutputLogTxt(Err.Number, "asMain(list.asp):" & Err.Description & ":" & xStr, "Error", "gmf610")
			call asErrorHTML
			exit sub
		end select
		xSysDate=left(cfSetDatetime(),10)
		call csGetGetudo(xSysDate,xTempData(0,0),xTempData(1,0),xTempGatsudo)				'月度取得
		call csGetGetudoDate(xTempGatsudo,xTempData(0,0),xTempData(1,0),xBaseDate,xTempDay) '月度開始日取得
		xStr = "SELECT M_店舗.店舗CD,M_店舗.店舗名称,業態CD FROM M_店舗"
		xStr = xStr & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
		xStr = xStr & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
		xStr = xStr & " WHERE M_店舗.企業CD = " & Session("WK_ComCD")
		xStr = xStr & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
		xStr = xStr & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
		xStr = xStr & " ELSE '9999/99/99' END)>='" & xBaseDate & "'"
		xStr = xStr & " ORDER BY M_店舗.企業CD,M_店舗.店舗CD"
		'SQL文
		'xStr = "SELECT 店舗CD,店舗名称 FROM M_店舗 WHERE 企業CD = " & Session("WK_ComCD")
		'xStr = xStr & " ORDER BY 店舗CD"
		'検索データの取得
'▲by Seike	end▲
		select case cfMkArraySearchData(xStr,aglngTenpoCnt,agstrTenpoData,True)
		case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
			call asDelHTML
			exit sub
		case SQL_NG
		'DBエラー時処理
			Call csOutputLogTxt(Err.Number, "asMain(list.asp):" & Err.Description & ":" & xStr, "Error", "gmf610")
			call asErrorHTML
			exit sub
		case else
		'HTML文作成
%>
	<tr>
		<td NOWRAP WIDTH="55px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">店舗名称</font></td>
		<td NOWRAP align="center" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="10" id="TenpoList" name="selTenpoList" style="WIDTH:100%" ALIGN="center">
			<option value="NOSELECT" selected >選択なし(全員) </option>
			<option value="NOSELECT2" >選択なし(社員) </option>
			<%
			apintIndx = 0
			Do until apintIndx > ubound(agstrTenpoData,2)  
			%>
				<option value="<% = agstrTenpoData(0,apintIndx) %>"><% = agstrTenpoData(1,apintIndx) %></option>
			<%		
				 apintIndx = apintIndx + 1
			Loop
			%>
			</select></td></tr>
<%
		end select
	end if
%>
			<tr>
				<td nowrap width=55px bgcolor=<% = MASTER_TABLE_TITLE %>>
				<font color=white>コード</font>
				</td>
				<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %> >
				<input type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 63px" maxlength="8" style="text-align:right">
				～
				<input type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 63px" maxlength="8" style="text-align:right">
				</td>
			</tr>
			<tr>
				<td nowrap width=55px bgcolor=<% = MASTER_TABLE_TITLE %>>
				<font color=white>名称</font>
				</td>
				<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %> >
				＊<input type="text" name="txtKana" style="HEIGHT: 22px; WIDTH: 140px">＊
				</td>
			</tr>
			<tr>
				<td nowrap width=55px bgcolor=<% = MASTER_TABLE_TITLE %>>
				<font color=white>退職者</font>
				</td>
				<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %> >
					<input type="radio" name="cbxTaisyoku" value="0" onclick="rdoTaisya.value=this.value">表示
					<input type="radio" name="cbxTaisyoku" value="1" checked onclick="rdoTaisya.value=this.value">非表示
					<input type="hidden" name="rdoTaisya" value="1">
				</td>
			</tr>
		</table>
		<p>
		<input type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px" 
		 onclick=" if (afChkFromTo()){asSetCookie(frmSearch.selHyoujiKensuList.value);frmSearch.submit();}" id=button1 name=button1>
<%
	if cint(agintKbn) = 1 then
		' 本部のみ未承認検索
		if cint(agintShoninKbn) = 1 then
			'HTML文作成
%>
		<input type="button" value="未承認検索" style="HEIGHT: 25px; WIDTH: 70px" 
			 onclick="if (afChkFromTo()){asSetCookie(frmSearch.selHyoujiKensuList.value);hidMishonin.value=1;frmSearch.submit();}" id=button1 name=button1>
		<input type="hidden" name="hidMishonin" value="0">
<%
		end if
	end if
%>
		<input type="reset" value="クリア" style="HEIGHT: 25px; WIDTH: 70px" id="reset1" name="resClear">
		</form>
		</center>
		</body>
		</html>
		<%
		exit sub
	end if
	
	Dim xStrShoninList
	xStrShoninList = Request("hidShoninlist")
	xStrShoninList = Replace(trim(xStrShoninList), " ", ",")
	if len(xStrShoninList) > 0 then
		' 承認実行
		xStr = "UPDATE M_社員 SET 本部承認区分 = 1"
		xStr = xStr & ",ﾕｰｻﾞID = '" & Session("LogonID") & "'"
		xStr = xStr & ",更新日付 = '" & cfSetDatetime() & "'"
		xStr = xStr & " WHERE 企業CD = " & Session("WK_ComCD")
		xStr = xStr & " AND 社員CD IN (" & xStrShoninList & ")"
		
		Dim apintRecCont	'更新レコード件数
		'データベース接続
		call cfConnectDatabase

		Dim xErrorNumber
		Dim xErrorDescription

		objConn.EXECUTE xStr,apintRecCont

		if err=0 then
			CALL csInsLog(1,xStr,apintRecCont,Err.Number,Err.Description,FALSE)
			call cfCloseDatabase
		else
			' 承認実行エラー
			xErrorNumber = Err.Number
			xErrorDescription = Err.Description
			Call csOutputLogTxt(xErrorNumber, "asMain(list.asp):" & xErrorDescription & ":" & xStr, "Error", "gmf610")
			CALL csInsLog(1,xStr,0,xErrorNumber,xErrorDescription,FALSE)
			call asErrorHTML
			call cfCloseDatabase
			exit sub
		end if
	end if
	
	'初期検索範囲設定
	if Request("txtFrom")="" then
		aglngSyainFrom = 0
	else
		aglngSyainFrom = Request("txtFrom")
	end if
	if Request("txtTo")="" then
		aglngSyainTo = 99999999
	else
		aglngSyainTo = Request("txtTo")
	end if
	if Request("txtKana")="" then
		agstrSyain = ""
	else
		agstrSyain = Request("txtKana")
	end if
	
	'検索条件名称表示設定
	if agstrSyain="" then
		agstrKensakuNm = "無し"
	else
		agstrKensakuNm = "＊" & agstrSyain & "＊"
	end if
	
	'SQL文
	xStr = "Select 社員CD,氏名,CASE WHEN 社員区分 = 0 THEN 0 ELSE 従業員.所属店舗 END AS 店舗,店舗名称, " & _
		   "(SELECT MAX(社員CD) FROM M_社員 WHERE 社員区分<>0 and " & _
		   "M_社員.企業CD = M_店舗.企業CD "
		
	select case Request("selTenpoList") 
		case ""
			if cint(agintKbn)<>1 then
				xStr = xStr & " and (M_社員.店舗CD = " & Session("wk_BrcCD") & " "
				xStr = xStr & " or M_社員.新店舗CD = " & Session("wk_BrcCD") & ") "
			end if
		case "NOSELECT"
		case "NOSELECT2"
		case else	
			xStr = xStr & " AND (M_社員.店舗CD = " & Request("selTenpoList") & " " 
			xStr = xStr & " OR M_社員.新店舗CD = " & Request("selTenpoList") & ") " 
	end select		

	xStr = xStr & "), " 
	xStr = xStr & "(SELECT MAX(社員CD) FROM M_社員 WHERE 社員区分=0 and M_社員.企業CD = M_店舗.企業CD " 

	select case Request("selTenpoList") 
		case ""
			if cint(agintKbn)<>1 then
				xStr = xStr & " and (M_社員.店舗CD = " & Session("wk_BrcCD") & " "
				xStr = xStr & " and M_社員.新店舗CD = " & Session("wk_BrcCD") & ") "
			end if
		case "NOSELECT"
		case "NOSELECT2"
		case else	
			xStr = xStr & " AND (M_社員.店舗CD = " & Request("selTenpoList") & " " 
			xStr = xStr & " OR M_社員.店舗CD = " & Request("selTenpoList") & ") " 
	end select		
	xStr = xStr & " " 

	if cint(agintKbn)<>1 then
		xStr = xStr & "AND M_社員.店舗CD = M_店舗.店舗CD"
	end if

	if agintMishonin = 1 then
		xStr = xStr & ") from " & _
			"(SELECT 企業CD,店舗CD AS 所属店舗,社員CD,社員区分,氏名,退社年月日" & _
			" FROM M_社員 WHERE 社員区分<>0 AND 本部承認区分 = 0 UNION" & _
			" SELECT 企業CD,新店舗CD AS 所属店舗,社員CD,社員区分,氏名,退社年月日" & _
			" FROM M_社員 WHERE 新店舗CD<>0 AND 社員区分<>0 AND 本部承認区分 = 0 UNION " 
		select case Request("selTenpoList") 
		case ""
			if cint(agintKbn)<>1 then
				xStr = xStr & " SELECT 企業CD," & Session("wk_BrcCD")  & " AS 所属店舗,社員CD,社員区分,氏名,退社年月日" & _
				" FROM M_社員 WHERE 社員区分=0 AND 本部承認区分 = 0 AND" & _
				" (店舗CD = " & Session("wk_BrcCD") & " OR 新店舗CD = " & Session("wk_BrcCD") & ")) 従業員 " 
			end if
		case "NOSELECT","NOSELECT2"
			xStr = xStr & " SELECT 企業CD,0 AS 所属店舗,社員CD,社員区分,氏名,退社年月日" & _
				" FROM M_社員 WHERE 社員区分=0 AND 本部承認区分 = 0) 従業員 " 
		case else
			xStr = xStr & " SELECT 企業CD," & Request("selTenpoList")  & " AS 所属店舗,社員CD,社員区分,氏名,退社年月日" & _
				" FROM M_社員 WHERE 社員区分=0 AND 本部承認区分 = 0 AND" & _
				" (店舗CD = " & Request("selTenpoList") & " OR 新店舗CD = " & Request("selTenpoList") & ")) 従業員 " 
		end select
	else
		xStr = xStr & ") from " & _
			"(SELECT 企業CD,店舗CD AS 所属店舗,社員CD,社員区分,氏名,退社年月日" & _
			" FROM M_社員 WHERE 社員区分<>0 UNION" & _
			" SELECT 企業CD,新店舗CD AS 所属店舗,社員CD,社員区分,氏名,退社年月日" & _
			" FROM M_社員 WHERE 新店舗CD<>0 AND 社員区分<>0 UNION " 
		select case Request("selTenpoList") 
		case ""
			if cint(agintKbn)<>1 then
				xStr = xStr & " SELECT 企業CD," & Session("wk_BrcCD")  & " AS 所属店舗,社員CD,社員区分,氏名,退社年月日" & _
				" FROM M_社員 WHERE 社員区分=0 AND" & _
				" (店舗CD = " & Session("wk_BrcCD") & " OR 新店舗CD = " & Session("wk_BrcCD") & ")) 従業員 " 
			end if
		case "NOSELECT","NOSELECT2"
			xStr = xStr & " SELECT 企業CD,0 AS 所属店舗,社員CD,社員区分,氏名,退社年月日" & _
				" FROM M_社員 WHERE 社員区分=0) 従業員 " 
		case else
			xStr = xStr & " SELECT 企業CD," & Request("selTenpoList")  & " AS 所属店舗,社員CD,社員区分,氏名,退社年月日" & _
				" FROM M_社員 WHERE 社員区分=0 AND" & _
				" (店舗CD = " & Request("selTenpoList") & " OR 新店舗CD = " & Request("selTenpoList") & ")) 従業員 " 
		end select
	end if

	xStr = xStr & _
		   "LEFT JOIN M_店舗 " & _
		   "ON 従業員.企業CD = M_店舗.企業CD AND 従業員.所属店舗 = M_店舗.店舗CD " & _
		   "where 社員CD >= " & aglngSyainFrom & " and 社員CD <= " & aglngSyainTo
	xStr = xStr & " and 従業員.企業CD = " & Session("wk_ComCD")
	
	select case Request("selTenpoList") 
	case ""
		if cint(agintKbn)<>1 then
			xStr = xStr & " and 従業員.所属店舗 = " & Session("wk_BrcCD") '& " AND 社員区分 <> 0 "
		end if
	case "NOSELECT"
	case "NOSELECT2"
		xStr = xStr & " AND 社員区分 = 0 "
	case else	
		xStr = xStr & " and 従業員.所属店舗 = " & Request("selTenpoList")  ' & " AND 社員区分 <> 0 "
	end select		
		
	if agstrSyain <> "" then
		xStr = xStr & " and 氏名 like '%" & agstrSyain & "%'"
	end if

	if cint(agintTaisyaKbn)=1 then
		xStr = xStr & " AND 退社年月日 >='" & Format(cfSetDatetime(),"yyyy/mm/dd") & "'"
	end if

	xStr = xStr & " order by 店舗,社員CD"
	
	'検索開始レコード位置設定
	aglngRcdNum = Request("hidRcdNumber")
	'検索データの取得
	agstrResultFlg = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),CInt(agintSyainKensu),aglngRcdNum,aglngTotalData,agstrTblData,true)
	
	select case agstrResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		'検索データ総数設定
		aglngSyainTotal = 0
		call asNullHTML
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		'検索データ総数設定
		aglngSyainTotal = 0
		call asDelHTML
	case SQL_NG
		Call csOutputLogTxt(Err.Number, "asMain(list.asp):" & Err.Description & ":" & xStr, "Error", "gmf610")
		call asErrorHTML
	case else
	'HTML文作成
		'検索データ総数設定
		aglngSyainTotal = aglngTotalData
		call asEditHTML
	end select
end sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/11 Ver 1.0.0 版数を001とする  by 志藤
'*            : 2006/05/12 Ver 6.5.18 従業員承認機能の実装 by T.Yoshimura
'************************************************************************
Dim apblnNextBtn	'ﾎﾞﾀﾝ制御用
Dim apblnBackBtn	'ﾎﾞﾀﾝ制御用
%>
<BODY>
	<% 
	'ページ判定処理
	select case agstrResultFlg
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
	case BUTTON_BACK
	'最後のページのときの処理
		apblnNextBtn="disabled"
		apblnBackBtn=""
	case BUTTON_BOTH
	'途中のページのときの処理
		apblnNextBtn=""
		apblnBackBtn=""
	case BUTTON_NEXT
	'最初のページのときの処理
		apblnNextBtn=""
		apblnBackBtn="disabled"
	end select
	
	if agstrResultFlg <> BUTTON_NONE then
		%>
		<TABLE WIDTH=100% ALIGN=center BORDER=0 CELLSPACING=0 CELLPADDING=0>
			<TR>
				<TD NOWRAP align=center height=27px valign=top>
					<INPUT type="button" value="前のデータ" id=button1 name=button1 <%=apblnBackBtn%>
<% 
		if agintMishonin = 1 then
%>					onclick="afChkShoninlistBefore();frmBeforedata.submit();"></TD>	<%
		else
%>					onclick="frmBeforedata.submit();"></TD>	<%
		end if
%>
				<TD NOWRAP align=center height=27px valign=top>
					<INPUT type="button" value="次のデータ" id=button1 name=button1 <%=apblnNextBtn%>
<%		if agintMishonin = 1 then
%>					onclick="afChkShoninlistNext();frmNextdata.submit();"></TD>	<%
		else
%>					onclick="frmNextdata.submit();"></TD></TR>	<%
		end if
%>
		</TABLE>
		<%
	end if
	
	'結果表示	
	call asKekkaTbl
	if agintMishonin = 1 then
		' 未承認表示
%>
	<BR>
	<TABLE WIDTH=100% ALIGN=center BORDER=0 CELLSPACING=0 CELLPADDING=0>
		<TR>
			<TD NOWRAP align=center height=27px valign=top>
				<INPUT type="button" value="承認" id="button1" name="button1" onclick="if(afChkShoninlistSubmit() == true){frmShonindata.submit();}" style="HEIGHT: 25px; WIDTH: 70px"></TD>
	</TABLE>
	<!--承認ボタン用フォーム-->
	<FORM action="list.asp" method="post" name="frmShonindata" target="fraList">
		<input type="hidden" name="hidKensakuHoukou" value=0>
		<input type="hidden" name="hidRcdNumber" value=<% = aglngRcdNum %>>
		<input type="hidden" name="selTenpoList" value=<% = Request("selTenpoList") %>>
		<input type="hidden" name="selHyoujiKensuList" value=<% = agintSyainKensu %>>
		<input type="hidden" name="txtFrom" value=<% = aglngSyainFrom %>>
		<input type="hidden" name="txtTo" value=<% = aglngSyainTo %>>
		<input type="hidden" name="txtKana" value="<% = agstrSyain %>">
		<input type="hidden" name="rdoTaisya" value="<% = agintTaisyaKbn %>">
		<input type="hidden" name="hidMishonin" value="1">
		<input type="hidden" name="hidShoninlist" value="">
	</FORM>
<%
		end if
		%>
	<!--戻るボタン用フォーム-->
	<FORM action="list.asp" method="post" name="frmBeforedata" target="fraList">
		<input type="hidden" name="hidKensakuHoukou" value=2>
		<input type="hidden" name="hidRcdNumber" value=<% = aglngRcdNum %>>
		<input type="hidden" name="selTenpoList" value=<% = Request("selTenpoList") %>>
		<input type="hidden" name="selHyoujiKensuList" value=<% = agintSyainKensu %>>
		<input type="hidden" name="txtFrom" value=<% = aglngSyainFrom %>>
		<input type="hidden" name="txtTo" value=<% = aglngSyainTo %>>
		<input type="hidden" name="txtKana" value="<% = agstrSyain %>">
		<input type="hidden" name="rdoTaisya" value="<% = agintTaisyaKbn %>">
<%
	if agintMishonin = 1 then
		' 未承認表示
%>
		<input type="hidden" name="hidMishonin" value="1">
		<input type="hidden" name="hidShoninlist" value="">
<%
	end if
%>
	</FORM>
	<!--次ボタン用フォーム-->
	<FORM action="list.asp" method="post" name="frmNextdata" target="fraList">
		<input type="hidden" name="hidKensakuHoukou" value=1>
		<input type="hidden" name="hidRcdNumber" value=<% = aglngRcdNum %>>
		<input type="hidden" name="selTenpoList" value=<% = Request("selTenpoList") %>>
		<input type="hidden" name="selHyoujiKensuList" value=<% = agintSyainKensu %>>
		<input type="hidden" name="txtFrom" value=<% = aglngSyainFrom %>>
		<input type="hidden" name="txtTo" value=<% = aglngSyainTo %>>
		<input type="hidden" name="txtKana" value="<% = agstrSyain %>">
		<input type="hidden" name="rdoTaisya" value="<% = agintTaisyaKbn %>">
<%
	if agintMishonin = 1 then
		' 未承認表示
%>
		<input type="hidden" name="hidMishonin" value="1">
		<input type="hidden" name="hidShoninlist" value="">
<%
	end if
%>
	</FORM>
</BODY>
</HTML>
<%
end sub
%>

<%
Sub asKekkaTbl()
'************************************************************************
'*  関数名　　: Sub asKekkaTbl() 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/11 Ver 1.0.0 版数を001とする  by 志藤
'*            : 2006/05/12 Ver 6.5.18 従業員承認機能の実装 by T.Yoshimura
'************************************************************************
Dim apintTenpo
Dim xTemp
Dim xIdx
	'HTML文作成
	%>
	<table width="240px" height=20px ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" 
	bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<tr ALIGN="center">
		<td nowrap bgcolor=<% = MASTER_TABLE_TITLE %>>
		<font color=white>件数：</font>
		<font color=white><strong><% = aglngSyainTotal %></strong></font>
		<font color=white>
		件（<% = aglngRcdNum/CInt(agintSyainKensu)+1%> / <% = (aglngSyainTotal+CInt(agintSyainKensu)-1)\CInt(agintSyainKensu) %>ページ）
		</font>
		</td>
	</tr>
	</table>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table width="240px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
	bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<tr height="15px">
	<td width="28%" align=center bgcolor=<% = MASTER_TABLE_TITLE %>><font color=white>コード</font></td>
	<td align=center bgcolor=<% = MASTER_TABLE_TITLE %>><font color=white>氏名</font></td>
<%
	if agintMishonin = 1 then
		' 未承認表示
%>
	<td align=center nowrap bgcolor=<% = MASTER_TABLE_TITLE %>><font color=white>承認</font></td>
<%
	end if
%>
	</tr>
		<%
		aglngCnt_i = 0
		apintTenpo=99999
		Do until aglngCnt_i > ubound(agstrTblData,2) 
			if clng(apintTenpo)<>clng(agstrTblData(2,aglngCnt_i)) then
				apintTenpo=clng(agstrTblData(2,aglngCnt_i))
				if clng(apintTenpo)=0 then
					xTemp = "社　　　　員" 
					xIdx=5
				else
					xTemp = agstrTblData(3,aglngCnt_i)
					xIdx=4
				end if
			%>
			<tr bgcolor="<%=MASTER_TABLE_SUBFIELD%>">
<%	if agintMishonin = 1 then	%>
				<td  colspan=3>
<%	else	%>
				<td  colspan=2>
<%	end if	%>
					<table width=100% height=100% border=0 cellspacing=0 cellpadding=0>
					<tr>
						<td width=190px><%=xTemp%></td>
						<td width=50px align=right><%'=agstrTblData(xIdx,aglngCnt_i)%></td></tr></table>
			</tr>
			<% 
			else 
				if cint(agintKbn) = 1 or cint(agstrTblData(2,aglngCnt_i)) <> 0 then
				%>	
			<tr bgcolor="<% = MASTER_TABLE_FIELD %>">
				<!--従業員CD-->
				<td align="right">
				<a href="javascript:afDataSend(<% = agstrTblData(0,aglngCnt_i)%>);frmSearch.submit();"><% = agstrTblData(0,aglngCnt_i) %></a></td>
				<!--従業員氏名-->
				<td>
				<a href="javascript:afDataSend(<% = agstrTblData(0,aglngCnt_i)%>);frmSearch.submit();"><% = agstrTblData(1,aglngCnt_i) %></a></td>
<%
				if agintMishonin = 1 then
					' 未承認表示
%>
				<td align="center"><input type="checkbox" name="chkShonin_<% = agstrTblData(0,aglngCnt_i) %>" onClick="afAddShoninlist(<% = agstrTblData(0,aglngCnt_i) %>, this.checked)"></td>
<%
				end if
%>
			</tr>
			<%
				else
				%>	
			<tr bgcolor="<% = MASTER_TABLE_FIELD %>">
				<!--社員CD-->
				<td align="right"><% = agstrTblData(0,aglngCnt_i)%></td>
				<!--社員氏名-->
				<td><% = agstrTblData(1,aglngCnt_i)%></td>
			</tr>
			<%
				end if
			 aglngCnt_i = aglngCnt_i + 1
			end if
		Loop
		%>
		<form action="meisai.asp" method="POST" name="frmSearch" target="fraMeisai" onsubmit="return false">
			<input type="hidden" name="hidPhase" value="0">
			<input type="hidden" name="selTenpoList" value=<% = Request("selTenpoList") %>>
			<input type="hidden" name="hidSyainCd"></form>
	</table>
	<%
end sub
%>

<%
Sub asNullHTML()
'************************************************************************
'*  関数名　　: Sub asNullHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/11 Ver 1.0.0 版数を001とする  by 志藤
'************************************************************************
	'HTML作成
	%>
	<BODY>
		<CENTER>
		<STRONG><FONT color=red>検索データはありませんでした</FONT></STRONG>
		<P>
		<FORM action="list.asp" method="post" name="frmSearch" target="fraList">
			<INPUT type="submit" value="検索画面に戻る" id=button1 name=button1>
			<input type="hidden" name="selTenpoList" value=<% = Request("selTenpoList") %>>
			<input type="hidden" name="selHyoujiKensuList" value=<% = agintSyainKensu %>></FORM></CENTER>
	</BODY>
	</HTML>
	<%
end sub
%>

<%
Sub asDelHTML()
'************************************************************************
'*  関数名　　: Sub asDelHTML() 
'*  版数　　　: 001
'*  機能概要　: ユーザからのデータ削除時の処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/11 Ver 1.0.0 版数を001とする  by 志藤
'************************************************************************
	'HTML作成
	%>
	<BODY>
		<CENTER>
		<STRONG><FONT color=red>ユーザによりデータが削除されています<BR>
		検索をやり直してください</FONT></STRONG>
		<P>
		<FORM action="list.asp" method="post" name="frmSearch" target="fraList">
			<INPUT type="submit" value="検索画面に戻る" id=button1 name=button1>
			<input type="hidden" name="selTenpoList" value=<% = Request("selTenpoList") %>>
			<input type="hidden" name="selHyoujiKensuList" value=<% = agintSyainKensu %>></FORM></CENTER>
	</BODY>
	</HTML>
	<%
end sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/07/11 Ver 1.0.0 版数を001とする  by 志藤
'************************************************************************

	'HTML作成
	%>
	<body>
		<center>
		<strong><font color="red">データベースエラー<br>(管理者に問い合わせてください)</font></strong>
		<p>
		<form action="list.asp" method="post" name="frmMeisai" target="fraList" >
			<input type="submit" value="検索画面に戻る" id="button1" name="subBack">
			<input type="hidden" name="selHyoujiKensuList" value=<% = agintSyainKensu %>></FORM></CENTER>
	</body>
	</html>
	<%
end sub
%>

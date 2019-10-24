<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 1.0.0 
'*  機能概要　　　: 社員マスタの検索画面を作成
'*  備考　　　　　:
'*  更新履歴　	　: 2005/04/25 Ver 1.0.0 gmf610をFC対応用に改造して作成  by 後藤
'*                : 2006/05/16 Ver 6.5.18 従業員承認機能の実装 by T.Yoshimura
'*                : 2007/11/30 Rev 7.11.29 ログ出力追加 by 安倍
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
function asDataSend(jKigyoCd,jTenpoCd,jSyainCd)
{
	//明細表示用
	frmSearch.selKigyo.value = jKigyoCd;
	frmSearch.selTenpo.value = jTenpoCd;
	frmSearch.hidSyainCd.value = jSyainCd;
}
//表示件数セット
function asSetCookie(apintKensu)
{
	parent.fraCommand.document.frmKensaku.selHyoujiKensuList.value=apintKensu;
	parent.fraCommand.document.frmMishonin.selHyoujiKensuList.value=apintKensu;
	csSetCookie("DefaultKensu",apintKensu);
}
//承認リスト追加
function afAddShoninlist(kigyoCd, shainCd, checked)
{
	if (checked) {
		frmShonindata.hidShoninlist.value = frmShonindata.hidShoninlist.value + kigyoCd + "-" + shainCd + " ";
	} else {
		frmShonindata.hidShoninlist.value = frmShonindata.hidShoninlist.value.replace(kigyoCd + "-" + shainCd + " ", "");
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
	Dim agintTenpoCd
	Dim agstrTenpoData()
	Dim agintTaisyaKbn
	Dim aglngKigyoCnt
	Dim agstrKigyoData()
	Dim agintResultFlg			'検索結果フラグ
	Dim agintMishonin
	'▽▼ Rev 9.12.15 ▼▽
	Dim agstrSysDate
	Dim agstrBaseDate
	'▲△by Seike end△▲
	

	'メイン
		call asMain

Sub asMain()
Dim xTemp
Dim xTempData()
Dim apintIndx
'▽▼ Rev 9.12.15 ▼▽
Dim xTempGatsudo
Dim xTempDay


	'システム日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)
'▲△by Seike end△▲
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
		Call csOutputLogTxt(Err.Number, "asMain(list.asp):" & xStr & ":" & Err.Description, "Error", "gmf611")
		call asErrorHTML
		exit sub
	end select
	
	'初期検索画面表示
	if Request("hidKensakuHoukou") = "" then
		'HTML文作成
	if cint(agintKbn) = 1 then
		'SQL文作成(FCザー取得)
		xStr = "SELECT 0,'選択なし' FROM M_企業 WHERE 企業CD=" & Session("WK_ComCD")
		xStr = xStr & " UNION SELECT M_企業.企業CD,M_企業.企業略称 FROM M_企業"
		xStr = xStr & " INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & Session("WK_ComCD") & ") FC_店舗"
		xStr = xStr & " ON M_企業.企業CD=FC_店舗.企業CD"
		xStr = xStr & " ORDER BY 1" 

		'検索データの取得
		agintResultFlg = cfMkArraySearchData(xStr,aglngKigyoCnt,agstrKigyoData,True)		
		select case agintResultFlg
		case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
			call asNoDataHTML
			exit sub
		case SQL_NG
		'Dbエラー時処理
			Call csOutputLogTxt(Err.Number, "asMain(list.asp):" & xStr & ":" & Err.Description, "Error", "gmf611")
			call asErrorHTML
			exit sub
		case SQL_SUCCESS
			if aglngKigyoCnt<2 then
				call asNoDataHTML
				exit sub
			end if	
		end select

	'▽▼ Rev 9.12.15 ▼▽

	'□■　月度を取得する　■□
	xStr = " SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD=" & Session("WK_ComCD")
	select case cfMkArraySearchData(xStr,xTemp,xTempData,true)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & xStr, "Error","gfr110")
		agintError = SQL_NG
		exit sub
	end select

	call csGetGetudo(agstrSysDate,xTempData(0,0),xTempData(1,0),xTempGatsudo)	'月度取得
	call csGetGetudoDate(xTempGatsudo,xTempData(0,0),xTempData(1,0),agstrBaseDate,xTempDay) '月度開始日取得

		'SQL文(対象店舗取得)
		xStr = " SELECT 0,RIGHT('-00000000001',12),'選択なし(全員)' UNION SELECT 0,RIGHT('-00000000002',12),'選択なし(社員)'"
		xStr = xStr & " UNION SELECT 0,RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4)"
		xStr = xStr & ",M_店舗.店舗名称 FROM M_店舗 " 
		'▽▼　閉店店舗対応　add　▼▽
		xStr = xStr & "  LEFT JOIN"
		xStr = xStr & "       M_店舗詳細"
		xStr = xStr & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
		xStr = xStr & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
		xStr = xStr & "  LEFT JOIN"
		xStr = xStr & "       M_企業修正"
		xStr = xStr & "    ON M_店舗.企業CD = M_企業修正.企業CD"
		xStr = xStr & " WHERE FCｵｰﾅｰ企業CD= " & Session("WK_ComCD") 
		xStr = xStr & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99' "
		xStr = xStr & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
		xStr = xStr & "             ELSE '9999/99/99' END) >= '" & agstrBaseDate & "'"
		xStr = xStr & " UNION SELECT 企業CD,RIGHT('-00000000001',12),'選択なし(全員)' FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & Session("WK_ComCD")
		xStr = xStr & " UNION SELECT 企業CD,RIGHT('-00000000002',12),'選択なし(社員)' FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & Session("WK_ComCD")
		xStr = xStr & " UNION SELECT M_店舗.企業CD,RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4)"
		xStr = xStr & ",M_店舗.店舗名称 FROM M_店舗 " 
		'▽▼　閉店店舗対応　add　▼▽
		xStr = xStr & "  LEFT JOIN"
		xStr = xStr & "       M_店舗詳細"
		xStr = xStr & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
		xStr = xStr & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
		xStr = xStr & "  LEFT JOIN"
		xStr = xStr & "       M_企業修正"
		xStr = xStr & "    ON M_店舗.企業CD = M_企業修正.企業CD"
		xStr = xStr & " WHERE FCｵｰﾅｰ企業CD= " & Session("WK_ComCD")
		xStr = xStr & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99' "
		xStr = xStr & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
		xStr = xStr & "             ELSE '9999/99/99' END) >= '" & agstrBaseDate & "'"
		xStr = xStr & " ORDER BY 1,2"
		'▲△by Seike end △▲
		'検索データの取得
		agintResultFlg = cfMkArraySearchData(xStr,aglngTotalData,agstrTenpoData,True)

		select case agintResultFlg
		case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
			call asNoDataHTML
			exit sub
		case SQL_NG
		'DBエラー時処理
			Call csOutputLogTxt(Err.Number, "asMain(list.asp):" & xStr & ":" & Err.Description, "Error", "gmf611")
			call asErrorHTML
			exit sub
		case else
		'HTML文作成
			call asEditHTML_TenpoM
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
				＊<input type="text" name="txtKana" style="HEIGHT: 22px; WIDTH: 135px">＊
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
		'SQL文作成(本部承認区分取得)
		xStr = "SELECT SUM(本部承認区分) FROM M_勤怠基本"
		xStr = xStr & " INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & Session("WK_ComCD")
		xStr = xStr & " GROUP BY 企業CD) FC_店舗 ON M_勤怠基本.企業CD=FC_店舗.企業CD"
		select case cfMkArraySearchData(xStr,xTemp,xTempData,true)
		case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
			call asDelHTML
			exit sub
		case SQL_NG
		'DBエラー時処理
			Call csOutputLogTxt(Err.Number, "asMain(list.asp):" & xStr & ":" & Err.Description, "Error", "gmf611")
			call asErrorHTML
			exit sub
		case else
			if isNull(xTempData(0,0)) = false then
				if cint(xTempData(0,0)) > 0 then
					'HTML文作成
%>
		<input type="button" value="未承認検索" style="HEIGHT: 25px; WIDTH: 70px" 
			 onclick="if (afChkFromTo()){asSetCookie(frmSearch.selHyoujiKensuList.value);hidMishonin.value=1;frmSearch.submit();}" id=button1 name=button1>
		<input type="hidden" name="hidMishonin" value="0">
<%
				end if
			end if
		end select
	end if
%>
		<input type="button" value="クリア" style="HEIGHT: 25px; WIDTH: 70px" id="reset1" name="resClear"
		 onclick="frmSearch.reset();document.frmSearch.selHyoujiKensuList.focus();csChgSecondListValue(frmSearch.selTenpoList,frmSearch.selKigyoList.selectedIndex,null,false,false,valTenpo,txtTenpo,cntTenpo)">
		</form>
		</center>
		</body>
		</html>
		<%
		exit sub
	end if

	Dim xStrShoninList
	xStrShoninList = trim(Request("hidShoninlist"))
	if len(xStrShoninList) > 0 then
		Dim xArrayShoninListTmp
		xArrayShoninListTmp = Split(xStrShoninList, " ")
		Dim xSplitIdx, xArrayUBound, xArrayLBound, xArrayShoninList
		xArrayLBound = LBound(xArrayShoninListTmp)
		xArrayUBound = UBound(xArrayShoninListTmp)
		ReDim xArrayShoninList(xArrayUBound)
		For xSplitIdx = xArrayLBound To xArrayUBound
			xArrayShoninList(xSplitIdx) = Split(xArrayShoninListTmp(xSplitIdx), "-")
		Next
		' 承認実行
		xStr = "UPDATE M_社員 SET 本部承認区分 = 1"
		xStr = xStr & ",ﾕｰｻﾞID = '" & Session("LogonID") & "'"
		xStr = xStr & ",更新日付 = '" & cfSetDatetime() & "' WHERE"
		For xSplitIdx = xArrayLBound To xArrayUBound
			if xSplitIdx = xArrayUBound then
				xStr = xStr & " (企業CD = " & xArrayShoninList(xSplitIdx)(0)
				xStr = xStr & " AND 社員CD = " & xArrayShoninList(xSplitIdx)(1) & ")"
			else
				xStr = xStr & " (企業CD = " & xArrayShoninList(xSplitIdx)(0)
				xStr = xStr & " AND 社員CD = " & xArrayShoninList(xSplitIdx)(1) & ") OR"
			end if
		Next
		
		Dim apintRecCont	'更新レコード件数
		'データベース接続
		call cfConnectDatabase

On Error Resume Next
		Dim xErrorNumber
		Dim xErrorDescription

		objConn.EXECUTE xStr,apintRecCont
		'HTML作成
		if err=0 then
			CALL csInsLog(1,xStr,apintRecCont,Err.Number,Err.Description,FALSE)
			call cfCloseDatabase
		else
			' 承認実行エラー
			xErrorNumber = Err.Number
			xErrorDescription = Err.Description
			Call csOutputLogTxt(xErrorNumber, "asMain(list.asp):" & xStr & ":" & xErrorDescription, "Error", "gmf611")
			CALL csInsLog(1,xStr,0,xErrorNumber,xErrorDescription,FALSE)
			call asErrorHTML
			call cfCloseDatabase
			exit sub
		end if
	end if
	
	'ﾒﾆｭｰ部門CD
	aglngSyainFrom = Request("txtFrom")
	if aglngSyainFrom="" then
		aglngSyainFrom = 0
	end if
	aglngSyainTo = Request("txtTo")
	if aglngSyainTo="" then
		aglngSyainTo = 99999999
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
	
	'店舗CD
	if Request("selTenpoList")="-00000000001" Or Request("selTenpoList")="-00000000002" then
		agintTenpoCd = ""
	else
		agintTenpoCd = Request("selTenpoList")
	end if	
	
	'Where条件分作成
	xWhere = ""
	xWhere = "WHERE FCｵｰﾅｰ企業CD= " & Session("WK_ComCD") & " "
	xWhere = xWhere & "AND 社員CD >= " & aglngSyainFrom & " and 社員CD <= " & aglngSyainTo & " "
	
	if agintTenpoCd <> "" then
		xWhere = xWhere & "AND 従業員.企業CD = " & left(agintTenpoCd,8) & " "
		xWhere = xWhere & "AND (社員区分 =0 or 所属店舗= " & right(agintTenpoCd,4) & ") "
	end if

	'選択なし(社員)の場合
	if Request("selTenpoList") = "-00000000002" then
		xWhere = xWhere & "AND 社員区分 =0 "
	end if

	if agstrSyain <> "" then
		xWhere = xWhere & "AND 氏名 LIKE '%" & agstrSyain & "%' " 
	end if

	if Request("selKigyoList")<>"" and Request("selKigyoList")<>"0" and agintTenpoCd = "" then
		xWhere = xWhere & "AND 従業員.企業CD=" & Request("selKigyoList") & " "
	end if
	
	if cint(agintTaisyaKbn)=1 then
		xWhere = xWhere & "AND 退社年月日 >='" & Format(cfSetDatetime(),"yyyy/mm/dd") & "' "
	end if
	
	'SQL文

	if agintMishonin = 1 then
		xStr = "SELECT 従業員.企業CD,M_企業.企業略称,従業員.社員CD,氏名," &_
		   "CASE WHEN 社員区分 = 0 THEN 0 ELSE 従業員.所属店舗 END AS 店舗,店舗名称 FROM " &_
		   "((SELECT 企業CD,店舗CD AS 所属店舗,社員CD,社員区分,氏名,退社年月日 FROM M_社員 " &_ 
		   "WHERE 社員区分<>0 AND 本部承認区分 = 0 " &_ 
		   "UNION SELECT 企業CD,新店舗CD AS 所属店舗,社員CD,社員区分,氏名,退社年月日 FROM M_社員 " &_ 
		   "WHERE 新店舗CD<>0 AND 社員区分<>0 AND 本部承認区分 = 0 " &_ 
		   "UNION SELECT 企業CD,店舗CD AS 所属店舗,社員CD,社員区分,氏名,退社年月日 FROM M_社員 " &_
		   "WHERE 社員区分=0 AND 本部承認区分 = 0"
	else
		xStr = "SELECT 従業員.企業CD,M_企業.企業略称,従業員.社員CD,氏名," &_
		   "CASE WHEN 社員区分 = 0 THEN 0 ELSE 従業員.所属店舗 END AS 店舗,店舗名称 FROM " &_
		   "((SELECT 企業CD,店舗CD AS 所属店舗,社員CD,社員区分,氏名,退社年月日 FROM M_社員 WHERE 社員区分<>0 " &_ 
		   "UNION SELECT 企業CD,新店舗CD AS 所属店舗,社員CD,社員区分,氏名,退社年月日 FROM M_社員 " &_ 
		   "WHERE 新店舗CD<>0 AND 社員区分<>0 " &_ 
		   "UNION SELECT 企業CD,店舗CD AS 所属店舗,社員CD,社員区分,氏名,退社年月日 FROM M_社員 " &_
		   "WHERE 社員区分=0"
	end if
	'店舗CDが指定されている場合
	if agintTenpoCd <> "" then
	xStr = xStr & " AND (店舗CD = " & right(agintTenpoCd,4) & " OR 新店舗CD = " & right(agintTenpoCd,4) & ")"
	end if

	xStr = xStr & ") 従業員 " &_ 
		   "LEFT JOIN M_店舗 ON 従業員.企業CD = M_店舗.企業CD AND 従業員.所属店舗 = M_店舗.店舗CD) " &_
		   "LEFT JOIN M_企業 ON 従業員.企業CD = M_企業.企業CD " & _
		   xWhere & "ORDER BY 従業員.企業CD,店舗,社員CD"

	'検索開始レコード位置設定
	aglngRcdNum = Request("hidRcdNumber")
	'検索データの取得
	agstrResultFlg = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),CInt(agintSyainKensu),aglngRcdNum,aglngTotalData,agstrTblData,True)
	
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
		Call csOutputLogTxt(Err.Number, "asMain(list.asp):" & xStr & ":" & Err.Description, "Error", "gmf611")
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
'*  更新履歴　: 2005/03/31 Ver 1.0.0 gmf610をFC対応用に改造して作成  by 後藤
'*            : 2006/05/17 Ver 6.5.18 従業員承認機能の実装 by T.Yoshimura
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
<%
		if agintMishonin = 1 then
%>					onclick="afChkShoninlistNext();frmNextdata.submit();"></TD></TR>	<%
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
		<input type="hidden" name="selKigyoList" value=<% = Request("selKigyoList") %>>
		<input type="hidden" name="selHyoujiKensuList" value=<% = agintSyainKensu %>>
		<input type="hidden" name="txtFrom" value=<% = aglngSyainFrom %>>
		<input type="hidden" name="txtTo" value=<% = aglngSyainTo %>>
		<input type="hidden" name="txtKana" value="<% = agstrSyain %>">
		<input type="hidden" name="rdoTaisya" value="<% = agintTaisyaKbn %>">
		<input type="hidden" name="hidFcOwnerKigyoCd" value=<% = Session("WK_ComCD") %>>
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
		<input type="hidden" name="selKigyoList" value=<% = Request("selKigyoList") %>>
		<input type="hidden" name="selHyoujiKensuList" value=<% = agintSyainKensu %>>
		<input type="hidden" name="txtFrom" value=<% = aglngSyainFrom %>>
		<input type="hidden" name="txtTo" value=<% = aglngSyainTo %>>
		<input type="hidden" name="txtKana" value="<% = agstrSyain %>">
		<input type="hidden" name="rdoTaisya" value="<% = agintTaisyaKbn %>">
		<input type="hidden" name="hidFcOwnerKigyoCd" value=<% = Session("WK_ComCD") %>>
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
		<input type="hidden" name="selKigyoList" value=<% = Request("selKigyoList") %>>
		<input type="hidden" name="selHyoujiKensuList" value=<% = agintSyainKensu %>>
		<input type="hidden" name="txtFrom" value=<% = aglngSyainFrom %>>
		<input type="hidden" name="txtTo" value=<% = aglngSyainTo %>>
		<input type="hidden" name="txtKana" value="<% = agstrSyain %>">
		<input type="hidden" name="rdoTaisya" value="<% = agintTaisyaKbn %>">
		<input type="hidden" name="hidFcOwnerKigyoCd" value=<% = Session("WK_ComCD") %>>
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
'*  更新履歴　: 2005/03/31 Ver 1.0.0 gmf610をFC対応用に改造して作成  by 後藤
'*            : 2006/05/16 Ver 6.5.18 従業員承認機能の実装 by T.Yoshimura
'************************************************************************
Dim xIndx 
Dim wkTenpoCd
Dim wkKigyoCd
Dim wkShainKbn
Dim bShainFlag
	%>
	<table WIDTH="240px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr ALIGN="center">
		<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" height="15px">
		<font color="white">件数：</font>
		<font color="white"><strong><% = aglngTotalData %></strong></font>
		<font color="white">
		件（<% = aglngRcdNum/CInt(agintSyainKensu)+1%> / <% = (aglngTotalData+CInt(agintSyainKensu)-1)\CInt(agintSyainKensu) %>ページ）
		</font></td></tr>
	</table>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table WIDTH="240px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<form action method="post" name="frmList">
	<tr height="15px">
		<td width="50px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">コード</font></td>
		<td align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">氏　　　名</font></td>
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
	xIndx = 0
	wkTenpoCd=99999		'WKに初期値をセット
	wkKigyoCd=999999999	'WKに初期値をセット
	bShainFlag = false	'社員表示フラグ
	
	Do until xIndx > ubound(agstrTblData,2) 
		bShainflag=true
		if ccur(wkKigyoCd)<>ccur(agstrTblData(0,xIndx)) then
			wkKigyoCd=clng(agstrTblData(0,xIndx))
			wkTenpoCd=99999
			bShainflag = false
%>
			<tr height="15px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<!--企業略称-->
<%
					if agintMishonin = 1 then
%>				<td colspan="3"><font color="white"><%=agstrTblData(1,xIndx)%></font></td></tr>
<%					else %>
				<td colspan="2"><font color="white"><%=agstrTblData(1,xIndx)%></font></td></tr>
<%
					end if %>
<%		else 
			if clng(agstrTblData(4,xIndx))=0 then
				if clng(wkTenpoCd) <> clng(agstrTblData(4,xIndx)) then
					wkTenpoCd=clng(agstrTblData(4,xIndx))
					bShainFlag= false %>
					<tr height="15px" bgcolor="<%=MASTER_TABLE_SUBFIELD%>">
					<!--社員と表示-->
<%
					if agintMishonin = 1 then
%>					<td colspan="3">社　　　員</td></tr>
<%					else %>
					<td colspan="2">社　　　員</td></tr>
<%
					end if %>
<%				end if
			else
				if clng(wkTenpoCd)<>clng(agstrTblData(4,xIndx)) then
					wkTenpoCd=clng(agstrTblData(4,xIndx))
					bShainFlag= false %>
					<tr height="15px" bgcolor="<%=MASTER_TABLE_SUBFIELD%>">
					<!--店舗名称-->
<%
					if agintMishonin = 1 then
%>					<td colspan="3"><%=agstrTblData(5,xIndx)%></td></tr>
<%					else %>
					<td colspan="2"><%=agstrTblData(5,xIndx)%></td></tr>
<%
					end if %>
<%				end if
			end if
		end if

		if bShainFlag = true then
%>
			<tr height="15px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<!--社員CD-->
			<td align="right">
			<a href="javascript:asDataSend(<% = agstrTblData(0,xIndx)%>,<% = agstrTblData(4,xIndx)%>,<% = agstrTblData(2,xIndx)%>);frmSearch.submit();"><% = agstrTblData(2,xIndx) %></a></td>
			<!--社員氏名-->
			<td>
			<a href="javascript:asDataSend(<% = agstrTblData(0,xIndx)%>,<% = agstrTblData(4,xIndx)%>,<% = agstrTblData(2,xIndx)%>);frmSearch.submit();"><% = agstrTblData(3,xIndx) %></a></td>
<%
			if agintMishonin = 1 then
				' 未承認表示
%>
			<td align="center"><input type="checkbox" name="chkShonin_<% = agstrTblData(2,xIndx) %>" onClick="afAddShoninlist(<% = agstrTblData(0,xIndx) %>, <% = agstrTblData(2,xIndx) %>, this.checked)"></td>
<%
			end if
%>
			</tr>
<%
			xIndx = xIndx + 1
		end if
	Loop
%>
	</form>
	</table>
	
	<!--明細表示-->
	<form action="../gmf610/meisai.asp" method="POST" name="frmSearch" target="fraMeisai" onsubmit="return false">

		<input type="hidden" name="hidPhase" value="0">
		<input type="hidden" name="selKigyo"> 
		<input type="hidden" name="selTenpo"> 
		<input type="hidden" name="selKigyoList" value=<% = Request("selKigyoList") %>>
		<input type="hidden" name="selTenpoList" value=<% = Request("selTenpoList") %>>
		<input type="hidden" name="hidFcOwnerKigyoCd" value=<% = Session("WK_ComCD") %>>
		<input type="hidden" name="hidSyainCd"></form>
	</table>

	<%
end sub
%>

<%
Sub asEditHTML_TenpoM()
'************************************************************************
'*  関数名　　: asEditHTML_TenpoM
'*  版数　　　: 001
'*  機能概要　: 店舗CD表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/03/31 Ver 1.0.0 gmf610をFC対応用に改造して作成  by 後藤
'************************************************************************
Dim xIndx	'ｲﾝﾃﾞｯｸｽ

	cgstrSecondValueNm	= "valTenpo"								'店舗リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtTenpo"									'店舗リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo"								'店舗リスト店舗毎カウント JAVA格納配列名
	call csMoveArray(agstrKigyoData,cgintFirst)						'配列セット(企業)
	call csMoveArray(agstrTenpoData,cgintSecond)					'配列セット(店舗)
	call csMakeSecondArray(agintResultFlg,aglngKigyoCnt,0,0,1,2)	'Java配列セット

	call csChgSecondListValue

	'検索結果データ表示
%>

<body onload="document.frmSearch.selHyoujiKensuList.focus();csChgSecondListValue(frmSearch.selTenpoList,frmSearch.selKigyoList.selectedIndex,null,false,false,valTenpo,txtTenpo,cntTenpo)">
	<center>
	<form action="list.asp" method="post" name="frmSearch" target="fraList" onsubmit="return false">
		<input type="hidden" name="hidKensakuHoukou" value="0">
		<input type="hidden" name="hidRcdNumber" value="0">
	<p>
	<table WIDTH="240px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="20px"  bgcolor="<% = MASTER_TABLE_TITLE %>">
		<td ALIGN="center" width="100%"><font color="white">従業員検索</font></td></tr>
	</table>

	<table WIDTH="240px" HEIGHT="20px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="20px">
		<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">表示件数</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" id="HyoujiList" name="selHyoujiKensuList" style="WIDTH:45px">
<%	
			for xIndx=5 to 25 step 5
				if xIndx=cint(agintSyainKensu) then
%>					<option value="<%=xIndx%>" selected><%=xIndx%></option>	<%
				else
%>					<option value="<%=xIndx%>"><%=xIndx%></option>			<%
				end if
			next
%>
			</select><font color="black">件</font></td></tr>
		<!--企業名-->
	<tr height="20px">
		<td nowrap bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">企業名(R)</font></td>
		<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
			<select size="1" id="KigyoCdList" name="selKigyoList" style="WIDTH:100%" align="left"
			 onchange="csChgSecondListValue(frmSearch.selTenpoList,frmSearch.selKigyoList.selectedIndex,null,false,false,valTenpo,txtTenpo,cntTenpo)">
<%
			call csMakeList(agstrKigyoData,0,1,null,false,aglngKigyoCnt)
%>	
			</select></td></tr>
	<tr>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">店舗名称</font></td>
		<td NOWRAP align="center" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="10" id="TenpoList" name="selTenpoList" style="WIDTH:100%" ALIGN="center">
			</select></td></tr>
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
'*  更新履歴　: 2005/03/31 Ver 1.0.0 gmf610をFC対応用に改造して作成  by 後藤
'************************************************************************
	'HTML作成
	%>
	<BODY>
		<CENTER>
		<STRONG><FONT color=red>検索データはありませんでした</FONT></STRONG>
		<P>
		<FORM action="list.asp" method="post" name="frmSearch" target="fraList">
			<INPUT type="submit" value="検索画面に戻る" id=button1 name=button1>
			<input type="hidden" name="selKigyoList" value=<% = Request("selKigyoList") %>>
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
'*  更新履歴　: 2005/03/31 Ver 1.0.0 gmf610をFC対応用に改造して作成  by 後藤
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
			<input type="hidden" name="selKigyoList" value=<% = Request("selKigyoList") %>>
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
'*  更新履歴　: 2005/03/31 Ver 1.0.0 gmf610をFC対応用に改造して作成  by 後藤
'************************************************************************

	'HTML作成
	%>
	<body>
		<center>
		<strong><font color="red">データベースエラー<br>(管理者に問い合わせてください)</font></strong>
		<p>
		<form action="list.asp" method="post" name="frmSearch" target="fraList" >
			<input type="submit" value="検索画面に戻る" id="button1" name="subBack">
			<input type="hidden" name="selHyoujiKensuList" value=<% = agintSyainKensu %>></FORM></CENTER>
	</body>
	</html>
	<%
end sub
%>

<%
Sub asNoDataHTML()
'************************************************************************
'*  関数名　　: Sub asNoDataHTML() 
'*  版数　　　: 001
'*  機能概要　: 店舗マスタに該当データがない時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/03/31 Ver 1.0.0 gmf610をFC対応用に改造して作成  by 後藤
'************************************************************************

	'HTML作成
	%>
	<body>
		<center>
		<strong><font color="red">店舗マスタに該当データがありません</font></strong>
		<p>
		<form action="list.asp" method="post" name="frmSearch" target="fraList" >
			<input type="submit" value="検索画面に戻る" id="button1" name="subBack">
			<input type="hidden" name="selHyoujiKensuList" value=<% = agintSyainKensu %>></FORM></CENTER>
	</body>
	</html>
	<%
end sub
%>

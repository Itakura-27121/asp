<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2010/04/19 Ver 001 版数を001とする by oisi
'*  　　　　　　　: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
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
<link rel="StyleSheet" type="text/css" href="<% = GF_STYLESHEET %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
</head>

<%
    '変数宣言
    Dim aglngKigyoCd			'所属企業コード
    Dim aglngTenpoCd			'所属店舗コード
    Dim agintTenpoKbn			'店舗区分【0：店舗 1：本部】

    Dim agstrTenpoDataTbl()		'店舗名保存配列
    Dim agintTenpoDataCnt		'店舗名保存配列・件数
    Dim agstrKamokuDataTbl()	'科目名保存配列
    Dim agintKamokuDataCnt		'科目名保存配列・件数
    Dim apBaseDate
    Dim apKigyoCSV

	call asMain()
%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: sub asMain()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/12/19 Ver 001 版数を001とする  by 田代
'************************************************************************

	'セッションチェック
	If Not cfSessionChk Then Exit Sub

	aglngKigyoCd = Session("wk_ComCD")		'企業CD
	aglngTenpoCd = Session("wk_BrcCD")		'店舗CD
	agintTenpoKbn = "1"
	
	'本部の場合のみ店舗マスタの情報取得
	If (agintTenpoKbn = "1") Then
	    If Not afGetTenpo() Then Exit Sub
	End If
	
	'科目マスタの情報取得
	If Not afGetKamoku() Then Exit Sub
	
	'HTML作成
	Call asMakeHTML
	
End Sub

Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/19 Ver 001 版数を001とする  by 田代
'*  更新履歴　: 2009/07/22 Rev 9.7.22 店舗検索機能追加　閉店店舗非表示対応  by 大庭
'************************************************************************
%>
	<!--HTML本文開始-->
	<body onload="frmSearch.selYearFrom.focus();" onunload="afjWinClose();">
	<form action="../gfr050/crw.asp" method="post" name="frmSearch" target="fraPreview" onsubmit="return false">
	
	<!--検索条件ヘッダ-->
	<table align="center" height="100%" width="100%">
	<tr><td>

	<table width="480px" border="1" cellspacing="1" cellpadding="2" align="center"
		bordercolor="<% = GF_TABLE_BORDERCOLOR %>" 
		bordercolordark="<% = GF_TABLE_BORDERCOLORDARK %>" 
		bordercolorlight="<% = GF_TABLE_BORDERCOLORLIGHT %>">
		<!--対象日-->
	    <tr>
		    <td nowrap width="60px" bgcolor="<% = GF_TABLE_TITLE %>">
		    	<font color="white">対象日</font></td>
		    <td nowrap width="" bgcolor="<% = GF_TABLE_FIELD %>" colspan="1">
<% call afCrtHtml_InputDate("selYearFrom","selMonthFrom","selDayFrom","lblFromYoubi","afGetYoubi_From()")%>
                ～<br>
<% call afCrtHtml_InputDate("selYearTo","selMonthTo","selDayTo","lblToYoubi","afGetYoubi_To()")%>
            </td>
			<td nowrap bgcolor="<% = GF_TABLE_FIELD %>" width="90px" align="center">
				<input type="button" name="btnReset" value="入力リセット" style="WIDTH: 90px"
				onclick="reset();afGetYoubi_From();afGetYoubi_To();afjWinClose();">
			</td>    
        </tr>
	    <!--科目データ-->
		<tr> 
			<td width="60px" nowrap bgcolor=<% = GF_TABLE_TITLE %>><font color=white>科目名</font></td> 
			<td nowrap bgcolor=<% = GF_TABLE_FIELD %> colspan="2">
				<select name="selKamoku" style="WIDTH:100%" size="1">
<% call csMakeList(agstrKamokuDataTbl,0,1,0,true,agintKamokuDataCnt) %>
				</select></td></tr>
	    <!--店舗データ-->
<% if agintTenpoKbn = "1" then %>	    
		<tr> 
			<td width="60px" nowrap bgcolor=<% = GF_TABLE_TITLE %>><font color=white>店舗名</font></td> 
			<td nowrap bgcolor=<% = GF_TABLE_FIELD %> width="320px">
				<select name="selTenpo" style="WIDTH:100%" multiple size="3">
<% call csMakeList(agstrTenpoDataTbl,0,1,"NOSELECT",true,agintTenpoDataCnt) %>
				</select></td>
				<td nowrap bgcolor="<% = GF_TABLE_FIELD %>" width="90px" align="center">
				<input type="button" value="店舗検索" style="WIDTH: 90px" name="btnTenpoSearch" 
					onclick="csOpenTenpoSubWinS_multiChk('frmSearch.selTenpo',<%=aglngKigyoCd%>,'<%=apBaseDate%>',0,3,'',undefined,12)">				
		</tr>
<% else %>
        <input type="hidden" name="selTenpo" value=<%=aglngTenpoCd%>>    
<% end if %>
	</table>	

	<input type="hidden" name="hidTenpoKbn" value="<% = agintTenpoKbn %>">
    <input type="hidden" name="hidSysDate" value="<%= Format(now,"yyyy/mm/dd")%>">
    
    </td>
    </tr>
    </table>
	</form>
	</body>
	</html>
<%
	call csOpenTenpoSubWinS_multiChk
	
End Sub

function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: function afGetTenpoKbn() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2001/12/19 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim xSql				'SQL文

	afGetTenpoKbn = false
	
	'店舗マスタからデータ取得
	xSql = "SELECT M_店舗.店舗区分 " _
			 & "FROM M_店舗 " _
			 
			 & "WHERE M_店舗.企業CD = " & aglngKigyoCd & " " _
			 & "AND	  M_店舗.店舗CD = " & aglngTenpoCd & ""
			 
	select case cfGetSearchData(xSql,agintTenpoKbn,True)
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afGetTenpoKbn(list.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(0)
		exit function
	end select
	
	afGetTenpoKbn = true
	
End function

function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2001/12/19 Ver 001 版数を001とする  by 田代
'*  更新履歴　: 2009/07/22 Rev 9.7.22 店舗検索機能追加　閉店店舗非表示対応  by 大庭
'************************************************************************
    Dim xSql				'SQL文
    Dim xTempGatsudo
    Dim xTemp
    Dim xCnt
    Dim xTempArray()
    Dim xSysDate
    Dim xIdx

	afGetTenpo = false
	
	xSql = "Select 決算日,月度ﾌﾗｸﾞ From M_企業 Where M_企業.企業CD=" & aglngKigyoCd & "" 

	Select Case cfMkArraySearchData(xSql,xCnt,xTempArray,true)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetTenpo(list.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		call asErrorHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		call asErrorHTML(0)
		exit function
	end select
		
	'基点日（ｼｽﾃﾑ日付の開始日）を取得	
	xSysDate=left(cfSetDatetime(),10)
	call csGetGetudo(xSysDate,cint(xTempArray(0,0)),cint(xTempArray(1,0)),xTempGatsudo)	
	call csGetGetudoDate(xTempGatsudo,cint(xTempArray(0,0)),cint(xTempArray(1,0)),apBaseDate,xTemp)	'対象日取得
	
	'店舗マスタからデータ取得（閉店店舗非表示）
	xSql = "SELECT right('0000000' + convert(varchar,M_店舗.企業CD),8) +  right('0000' + convert(varchar,M_店舗.店舗CD),4)"
	xSql = xSql & ", CASE WHEN M_店舗.企業CD = M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD " 
	xSql = xSql & "   THEN M_店舗.店舗名称 "
	xSql = xSql & "   ELSE M_店舗.店舗名称 + '(' +M_企業.企業略称+')' end "
	xSql = xSql & ", CASE WHEN M_店舗.企業CD = M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD "
	xSql = xSql & "   THEN 0 "
	xSql = xSql & "   ELSE M_店舗.企業CD END  AS ORD企業CD " 
	xSql = xSql & ", M_企業.企業略称 " 
	xSql = xSql & " FROM M_店舗 "
	xSql = xSql & " INNER JOIN M_SVR担当店舗 "
	xSql = xSql & "   ON  M_店舗.企業CD = M_SVR担当店舗.企業CD AND "
	xSql = xSql & "       M_店舗.店舗CD = M_SVR担当店舗.店舗CD "
	xSql = xSql & " INNER JOIN M_企業 "
	xSql = xSql & "   ON  M_企業.企業CD = M_SVR担当店舗.企業CD "
	xSql = xSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xSql = xSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & " ELSE '9999/99/99' END)>='" & apBaseDate & "'"
	xSql = xSql & " AND M_店舗.店舗区分 = 0 AND "
	xSql = xSql & "       M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD = " & aglngKigyoCd & " AND "
	xSql = xSql & "       M_SVR担当店舗.ﾛｸﾞｲﾝﾕｰｻﾞID = '" & Session("LogonID") &"' "
	xSql = xSql & " ORDER BY ORD企業CD, M_店舗.店舗CD "

	select case cfMkArraySearchData(xSql,agintTenpoDataCnt,agstrTenpoDataTbl,True)
	case SQL_NG
	'エラー
		call asErrorHTML(SQL_NG)
		call csOutputLogTxt(err.number, "afGetTenpo(list.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(0)
		exit function
	case SQL_SUCCESS

	end select
	
	apKigyoCSV = ""
	For xIdx = 0 To UBound(agstrTenpoDataTbl,2)
		If apKigyoCSV = "" Then
			apKigyoCSV = apKigyoCSV & "'" & CLng(Left(agstrTenpoDataTbl(0,xIdx),8)) & "'"
		ElseIf Left(agstrTenpoDataTbl(0,xIdx-1),8) <> Left(agstrTenpoDataTbl(0,xIdx),8) Then
			apKigyoCSV = apKigyoCSV & ",'" & CLng(Left(agstrTenpoDataTbl(0,xIdx),8)) & "'"
		End If
	Next
	
	afGetTenpo = true
	
End function

function afGetKamoku()
'************************************************************************
'*  関数名　　: function afGetKamoku() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の科目データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2001/12/19 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim xSql				'SQL文

	afGetKamoku = false
	
	'企業仕入先マスタからデータ取得
	xSql = "SELECT M_科目.科目CD, M_科目.科目名称 " _
			 & "FROM M_科目 " _
			 & "WHERE M_科目.企業CD IN (" & apKigyoCSV & ") " _
			 & "AND M_科目.集計区分 = 0 " _
			 & "AND M_科目.経費区分 = 1 " _
			 & "ORDER BY M_科目.科目CD"

	select case cfMkArraySearchData(xSql,agintKamokuDataCnt,agstrKamokuDataTbl,True)
	case SQL_NG
	'エラー
		call asErrorHTML(SQL_NG)
		call csOutputLogTxt(err.number, "afGetKamoku(list.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(1)
		exit function
	case SQL_SUCCESS

	end select
	
	afGetKamoku = true
	
End function

function afCrtHtml_InputDate(ByVal apstrYear,ByVal apstrMounth,ByVal apstrDate _
							,ByVal apstrYoubi,Byval apstrGetYoubi)
'************************************************************************
'*  関数名　　: function afCrtHtml_InputDate()
'*  版数　　　: 001
'*  機能概要　: 日付入力部のHtml作成
'*  引数　　　: ByVal apstrYear 年のオブジェクト名
'*  　　　　　: ByVal apstrMounth 月のオブジェクト名
'*  　　　　　: ByVal apstrDate 日のオブジェクト名
'*  　　　　　: ByVal apstrYoubi 曜日のオブジェクト名
'*  　　　　　: ByVal apstrGetYoubi 曜日取得関数名
'*  戻り値　　: 日付入力部のHtml
'*  備考　　　: デフォルトをシステム日付とする
'*  更新履歴　: 2001/12/19 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim aplngNow            'システム日付
    Dim aplngNow_Year       'システム日付(年)
    Dim aplngNow_Month      'システム日付(月)
    Dim aplngNow_Day        'システム日付(日)
    Dim aplngNow_Week       'システム日付(曜日)
    Dim aplngIdx            'ループカウンタ
    Dim apstrHtml           'HTML
    
    'システム日付の取得
    aplngNow = now
    aplngNow_Year = DatePart("yyyy",aplngNow) 
    aplngNow_Month = DatePart("m",aplngNow) 
    aplngNow_Day = DatePart("d",aplngNow) 
    aplngNow_Week = "(" & Format(now,"aaa") & ")"
    
	'年:システム日付-2～システム日付+2で表示
    Response.Write("<select name='" & apstrYear & "' size='1' style='HEIGHT: 20px; WIDTH: 55px' onchange='" & apstrGetYoubi & ";'>" & vbCrLf) 
    for aplngIdx = aplngNow_Year - 4 to  aplngNow_Year
        if aplngIdx = aplngNow_Year then
		    Response.Write("    <option value=" & aplngIdx & " selected>" & aplngIdx & "</option>" & vbCrLf)
        else
		    Response.Write("    <option value=" & aplngIdx & ">" & aplngIdx & "</option>" & vbCrLf)
        end if
    next
    Response.Write("</select>年" & vbCrLf)
    '月
    Response.Write("<select name='" & apstrMounth & "' size='1' style='HEIGHT: 20px; WIDTH: 40px' onchange='" & apstrGetYoubi & ";'>" & vbCrLf)
    for aplngIdx = 1 to 12
        if aplngIdx = aplngNow_Month then
		    Response.Write("    <option value=" & Right("00" & aplngIdx,2) & " selected>" & aplngIdx & "</option>" & vbCrLf)
        else
		    Response.Write("    <option value=" & Right("00" & aplngIdx,2) & ">" & aplngIdx & "</option>" & vbCrLf)
        end if
    next
    Response.Write("</select>月" & vbCrLf)
    '日
    Response.Write("<select name='" & apstrDate & "' size='1' style='HEIGHT: 20px; WIDTH: 40px' onchange='" & apstrGetYoubi & ";'>" & vbCrLf)
    for aplngIdx = 1 to 31
        if aplngIdx = aplngNow_Day then
		    Response.Write("    <option value=" & Right("00" & aplngIdx,2) & " selected>" & aplngIdx & "</option>" & vbCrLf)
        else
		    Response.Write("    <option value=" & Right("00" & aplngIdx,2) & ">" & aplngIdx & "</option>" & vbCrLf)
        end if
    next
    Response.Write("</select>日" & vbCrLf)
    '曜日
    Response.Write("<font id='" & apstrYoubi & "'>" & aplngNow_Week & "</font>" & vbCrLf)

	afCrtHtml_InputDate = apstrHtml

end function

Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/19 Ver 001 版数を001とする  by 田代
'*  　　　　　: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "../gfr050/error.asp?errorCd=<% = apintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>

<script language="JavaScript">
<!--
//対象年月日(From)の曜日取得
function afGetYoubi_From()
{
	<% csGetDayname "document.frmSearch.selYearFrom", _
					"document.frmSearch.selMonthFrom", _
					"document.frmSearch.selDayFrom","lblFromYoubi" %>
	return true;
}

//対象年月日(To)の曜日取得
function afGetYoubi_To()
{
	<% csGetDayname "document.frmSearch.selYearTo", _
					"document.frmSearch.selMonthTo", _
					"document.frmSearch.selDayTo","lblToYoubi" %>
	return true;
}

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}

//検索実行
function afSearch()
{
    if (afIsEnabled(parent.fraCommand.imgPreview)==false){return;}

	//対象日付(From)の妥当性チェック
	if (asChkDate(frmSearch.selYearFrom,frmSearch.selMonthFrom,frmSearch.selDayFrom)==false){return;}
	//対象日付(To)の妥当性チェック
	if (asChkDate(frmSearch.selYearTo,frmSearch.selMonthTo,frmSearch.selDayTo)==false){return;}

	//システム日付以降の指定は付加
	if (frmSearch.selYearFrom.value + '/' + frmSearch.selMonthFrom.value + '/' + 
		frmSearch.selDayFrom.value > frmSearch.hidSysDate.value) {
        alert("未来日付は指定できません");
		frmSearch.selYearFrom.focus();
		return;
	}	
	if (frmSearch.selYearTo.value + '/' + frmSearch.selMonthTo.value + '/' + 
		frmSearch.selDayTo.value > frmSearch.hidSysDate.value) {
        alert("未来日付は指定できません");
		frmSearch.selYearTo.focus();
		return;
	}	

	//指定範囲のチェック
	if (afSysDateCompare()==false){return;}

	parent.fraCommand.imgPreview.setAttribute("disabled", true);
	parent.fraCommand.imgPreview.src="../images/preview_disable.gif";
	
	frmSearch.submit();

}

//日付妥当性チェック
function asChkDate(apstrYear,apstrMonth,apstrDay)
{
	//日付チェック
	<% csChkDate "apstrYear","apstrMonth","apstrDay" %>
}

//対象年月日大小比較・範囲チェック
function afSysDateCompare()
{
	var xDateFrom;
	var xDateTo;
	var xDateHani;
	
	xDateFrom = frmSearch.selYearFrom.value + frmSearch.selMonthFrom.value + frmSearch.selDayFrom.value;
	xDateTo = frmSearch.selYearTo.value  + frmSearch.selMonthTo.value +  frmSearch.selDayTo.value;
	//大小比較
	if (eval(xDateFrom) > eval(xDateTo)){
		alert("日付の範囲指定が誤っています");
		frmSearch.selYearFrom.focus();
		return false;
	}
	return true;
}


//店舗検索ウィンドウclose
function afjWinClose(){
	if(window.subWin){
		window.subWin.close();
	}
}	

-->
</script>
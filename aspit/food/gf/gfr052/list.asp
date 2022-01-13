<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  機能概要　　　: 検索画面を表示（FCザー機能）
'*  備考　　　　　:
'*  更新履歴　　　: 2009/07/22 Rev 9.7.22 新規作成（FCｼﾞｰ・ｻﾞｰ対応） by 大庭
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
    Dim agstrKigyoDataTbl()
    Dim agintKigyoDataCnt
    Dim apstrTenpoResult
    Dim apstrKigyoResult
    Dim apstrKamokuResult
    
    Dim apBaseDate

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
'*  更新履歴　: 2009/07/22 Rev 9.7.22 新規作成（FCｼﾞｰ・ｻﾞｰ対応） by 大庭
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub

	aglngKigyoCd = Session("wk_ComCD")		'企業CD
	aglngTenpoCd = Session("wk_BrcCD")		'店舗CD

	'企業マスタの情報取得
	if afGetKigyo() = false then exit sub

	'店舗マスタの情報取得
    if afGetTenpo() = false then exit sub
	
	'科目マスタの情報取得
	if afGetKamoku() = false then exit sub
	
	'HTML作成
	call asMakeHTML
	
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
'*  更新履歴　: 2009/07/22 Rev 9.7.22 新規作成（FCｼﾞｰ・ｻﾞｰ対応） by 大庭
'************************************************************************
	
	call csMoveArray(agstrKigyoDataTbl,cgintFirst)					'配列セット(企業)	
	call csChgSecondListValue	
	
	' 企業 - 科目セレクトボックスの関連を作成
	cgstrSecondValueNm	= "valKamoku"								'科目リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtKamoku"									'科目リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntKamoku"								'科目リスト店舗毎カウント JAVA格納配列名
	call csMoveArray(agstrKamokuDataTbl,cgintSecond)					'配列セット(科目)
	call csMakeSecondArray(apstrKamokuResult,agintKigyoDataCnt,0,0,1,2)	'Java配列セット

	' 企業 - 店舗セレクトボックスの関連を作成
	cgstrSecondValueNm	= "valTenpo"								'店舗リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtTenpo"									'店舗リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo"								'店舗リスト店舗毎カウント JAVA格納配列名
	call csMoveArray(agstrTenpoDataTbl,cgintSecond)					'配列セット(店舗)
	call csMakeSecondArray(apstrTenpoResult,agintKigyoDataCnt,0,0,1,2)	'Java配列セット
	

%>
	<!--HTML本文開始-->
	<body onload="frmSearch.selYearFrom.focus();
				  csChgSecondListValue(frmSearch.selTenpo,frmSearch.selKigyo.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo);
				  csChgSecondListValue(frmSearch.selKamoku,frmSearch.selKigyo.selectedIndex,null,false,true,valKamoku,txtKamoku,cntKamoku);"
	      onunload="afjWinClose();">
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
				onclick="reset();afGetYoubi_From();afGetYoubi_To();
						 csChgSecondListValue(frmSearch.selTenpo,frmSearch.selKigyo.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo);
				         csChgSecondListValue(frmSearch.selKamoku,frmSearch.selKigyo.selectedIndex,null,false,true,valKamoku,txtKamoku,cntKamoku);
						 afjWinClose();">
			</td>            
        </tr>
	    <!--企業データ-->
		<tr> 
			<td width="60px" nowrap bgcolor=<% = GF_TABLE_TITLE %>><font color=white>企業名(E)</font></td> 
			<td nowrap bgcolor=<% = GF_TABLE_FIELD %> colspan="2">
				<select name="selKigyo" style="WIDTH:100%" size="1"
				 onchange="csChgSecondListValue(frmSearch.selTenpo,frmSearch.selKigyo.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo);
						   csChgSecondListValue(frmSearch.selKamoku,frmSearch.selKigyo.selectedIndex,null,false,true,valKamoku,txtKamoku,cntKamoku);
						   afjWinClose();">
<% call csMakeList(agstrKigyoDataTbl,0,1,null,false,agintKigyoDataCnt) %>
				</select></td></tr>            
	    <!--科目データ-->
		<tr> 
			<td width="60px" nowrap bgcolor=<% = GF_TABLE_TITLE %>><font color=white>科目名</font></td> 
			<td nowrap bgcolor=<% = GF_TABLE_FIELD %> colspan="2">
				<select name="selKamoku" style="WIDTH:100%" size="1">
				</select></td></tr>
	    <!--店舗データ-->
		<tr> 
			<td width="60px" nowrap bgcolor=<% = GF_TABLE_TITLE %>><font color=white>店舗名</font></td> 
			<td nowrap bgcolor=<% = GF_TABLE_FIELD %> width="320px">
				<select name="selTenpo" style="WIDTH:100%" multiple size="3">
				</select>
			</td>
			<td nowrap bgcolor="<% = GF_TABLE_FIELD %>" width="90px" align="center">
			<input type="button" value="店舗検索" style="WIDTH: 90px" name="btnTenpoSearch" 
				onclick="asOpenTenpoSubWinS_multiChk()">				
		</tr>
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
%>

<%
function afGetKigyo()
'************************************************************************
'*  関数名　　: function afGetKigyo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の企業ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/07/22 Rev 9.7.22 新規作成（FCｼﾞｰ・ｻﾞｰ対応） by 大庭
'************************************************************************
Dim xSql		'SQL文

	afGetKigyo = false
	
	'SQL文作成
	xSql = "SELECT -99 as ORD企業CD ,'選択なし', 0" 
	xSql = xSql & " union SELECT M_企業.企業CD as ORD企業CD ,M_企業.企業略称,M_企業.企業CD  FROM M_企業"
	xSql = xSql & " INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE FCｻﾞｰ企業CD=" & aglngKigyoCd & ") FC_店舗"
	xSql = xSql & " ON M_企業.企業CD=FC_店舗.企業CD"
	xSql = xSql & " union SELECT 0 as ORD企業CD, '(自企業)' as 企業略称,企業CD FROM M_企業"
	xSql = xSql & " where M_企業.企業CD = " & aglngKigyoCd
	xSql = xSql & " GROUP BY "
	xSql = xSql & " M_企業.企業CD,M_企業.企業略称"
	xSql = xSql & " ORDER BY ORD企業CD" 

	'検索データの取得
	apstrKigyoResult = cfMkArraySearchData(xSql,agintKigyoDataCnt,agstrKigyoDataTbl,True)
	Select Case apstrKigyoResult
		case SQL_DATA_NONE,SQL_DATA_DEL
			'データ無し処理
			call asErrorHTML(0)
			exit function
		case SQL_NG
			'Dbエラー時処理
			call csOutputLogTxt(err.number, "afGetKigyo(list.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			call asErrorHTML(SQL_NG)
			exit function
	end select

	afGetKigyo = true

End function
%>

<%
function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2009/07/22 Rev 9.7.22 新規作成（FCｼﾞｰ・ｻﾞｰ対応） by 大庭
'************************************************************************
    Dim xSql				'SQL文
    Dim xTempGatsudo
    Dim xTemp
    Dim xCnt
    Dim xTempArray()
    Dim xSysDate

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
	
	'企業選択なし時→店舗全件表示用SELECT
	xSql = " SELECT -99 as ord企業CD"
	xSql = xSql & " ,case when  M_店舗.企業CD = " & aglngKigyoCd
	xSql = xSql & "		then '00000000' else right('0000000'+ convert(varchar,M_店舗.企業CD),8) end "
	xSql = xSql & "		 + right('000' + convert(varchar,M_店舗.店舗CD),4)  as 店舗CD "
	xSql = xSql & " ,M_店舗.店舗名称,M_店舗.企業CD "
	xSql = xSql & " FROM M_店舗"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗詳細"
	xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE (M_店舗.企業CD=" & aglngKigyoCd & " or FCｻﾞｰ企業CD=" & aglngKigyoCd & ") AND M_店舗.店舗区分=0 "
	xSql = xSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99' "
	xSql = xSql & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & "             ELSE '9999/99/99' END) >= '" & apBaseDate & "'"
	'企業選択時用SELECT
	xSql = xSql & " UNION SELECT "
	xSql = xSql & "  case when  M_店舗.企業CD = " & aglngKigyoCd
	xSql = xSql & "		then 0 else M_店舗.企業CD end as ord企業CD"
	xSql = xSql & " ,case when  M_店舗.企業CD = " & aglngKigyoCd
	xSql = xSql & "		then '00000000' else Right('0000000' + Convert(Varchar, M_店舗.企業CD), 8) end "
	xSql = xSql & "       + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) AS 店舗CD"
	xSql = xSql & " ,M_店舗.店舗名称,M_店舗.企業CD "
	xSql = xSql & " FROM M_店舗"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗詳細"
	xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE (M_店舗.企業CD=" & aglngKigyoCd & " or FCｻﾞｰ企業CD=" & aglngKigyoCd & ") AND M_店舗.店舗区分=0 "
	xSql = xSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99' "
	xSql = xSql & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & "             ELSE '9999/99/99' END) >= '" & apBaseDate & "'"
	xSql = xSql & "  ORDER BY ord企業CD,店舗CD "

	apstrTenpoResult = cfMkArraySearchData(xSql,agintTenpoDataCnt,agstrTenpoDataTbl,True)
	select case apstrTenpoResult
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
	
	afGetTenpo = true
	
End function
%>

<%
function afGetKamoku()
'************************************************************************
'*  関数名　　: function afGetKamoku() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の科目データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2009/07/22 Rev 9.7.22 新規作成（FCｼﾞｰ・ｻﾞｰ対応） by 大庭
'************************************************************************
    Dim xSql				'SQL文

	afGetKamoku = false
	
	xSql = "SELECT -99,0,'選択なし' union " 
	xSql = "SELECT case when M_科目.企業CD = " & aglngKigyoCd
	xSql = xSql & "		then 0 else M_科目.企業CD end, M_科目.科目CD, M_科目.科目名称 " 
	xSql = xSql & " FROM M_科目 " 
	xSql = xSql & " WHERE M_科目.企業CD IN "
	xSql = xSql & "  (SELECT distinct 企業CD from M_店舗 where 企業CD=" & aglngKigyoCd & " or FCｻﾞｰ企業CD=" & aglngKigyoCd & ")"
	xSql = xSql & " AND M_科目.集計区分 = 0 " 
	xSql = xSql & " AND M_科目.経費区分 = 1 " 
	xSql = xSql & " ORDER BY 1,2"

	apstrKamokuResult = cfMkArraySearchData(xSql,agintKamokuDataCnt,agstrKamokuDataTbl,True)
	select case apstrKamokuResult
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
%>

<%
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
'*  更新履歴　: 2009/07/22 Rev 9.7.22 新規作成（FCｼﾞｰ・ｻﾞｰ対応） by 大庭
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
%>

<%
Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/07/22 Rev 9.7.22 新規作成（FCｼﾞｰ・ｻﾞｰ対応） by 大庭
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

	if (frmSearch.selTenpo[0].selected==true){
		if (frmSearch.selTenpo.length<=1){
			alert("対象店舗が存在しません")
			return false;
		}
	}
	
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

	//2重クリック防止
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

//店舗検索サブウィンドウ
function asOpenTenpoSubWinS_multiChk(){

	var jKigyoCd
	if (frmSearch.selKigyo.value==-99){
		jKigyoCd=''
	}else{
		jKigyoCd=frmSearch.selKigyo.value
	}

	csOpenTenpoSubWinS_multiChk('frmSearch.selTenpo',<%=aglngKigyoCd%>,'<%=apBaseDate%>',0,2,jKigyoCd,undefined,12)
}

//店舗検索ウィンドウclose
function afjWinClose(){
	if(window.subWin){
		window.subWin.close();
	}
}	

-->
</script>
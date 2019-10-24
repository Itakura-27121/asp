<%@ Language=VBScript %>
<% option explicit%>
<%
'************************************************************************
'*  ?t?@?C?????@?@: meisai.asp
'*  ?A???@?@?@?@?@: 001
'*  ?@?\?T?v?@?@?@: ?f?V???a?I?A?i?I???×?a?E?d?i?￢
'*  ?o?l?@?@?@?@?@:
'*  ?X?V???d?@	 :  2002/01/28 Ver 001 ?A???d001?A?・?e  by ?{?e
'*  　　　　	 :  2008/07/16 Rev 8.7.16 店舗ログイン時自店舗のみ表示対応(URLのhidTenpoFlgにて判定) by 大庭
'*  　　　　	 :  2010/04/16 Rev 10.4.16 閉店店舗対応 by 樋野
'************************************************************************
Response.Buffer = TRUE 
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = GI_STYLESHEET %>">
	<script language="javascript">
	<!--
	//ブラウザの戻るボタンを無効化
		history.forward();
		
	-->
	</script>
<%	
Dim agstrSysDate				'システム日付
Dim aglngKigyoCd
Dim agstrKitenbi
Dim agstrTenpoDataTbl()
Dim agstrTenpoDataCnt
Dim agintKBN
Dim agintError
Dim agintHonbuCD
Dim agNengoTbl()
Dim agNengoTbl_B()
Dim agintGetudoFlg				'月度ﾌﾗｸﾞ
Dim agintKessanD				'決算日
Dim agstrGetudo

	call asMain
	
Sub asMain()
'************************************************************
'ファイル名	 ：sub asmain
'版数		 ：001
'機能概要	 ：メイン処理
'戻り値		 ：無し
'備考　　　　 :
'更新履歴　	 : 2002/01/28 Ver 001 版数を001とする  by 宮城
'*************************************************************
	aglngKigyoCd = Session("wk_ComCD") 
	agstrSysDate  = Format(now,"yyyy/mm/dd")

	'検索条件の日付ﾃﾞｰﾀ取得
	if (afGetHiduke=false) then
		call asErrorHTML
		exit sub
	end if	
	
	'検索条件の店舗ﾃﾞｰﾀ取得
	if (afGetTenpo=false) then
		call asErrorHTML
		exit sub
	end if
	'検索条件の元号データ取得
	if (afGetNengo()=false) then
		call asErrorHTML
		exit sub
	end if
	call asSetHTML
	call csOpenSyainSubWin()
	call csOpenJyusyoSubWin()
	call asJavaChk()
	
end sub


function afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 月度、初期日付のデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/04/16 Rev 10.4.16　新規作成 by 樋野
'************************************************************************
	Dim xSql		
	Dim xDataTbl()	
    Dim xTemp
	Dim xCol
	Dim xTo
	
afGetHiduke = false
	
	xSql = "select 決算日,月度ﾌﾗｸﾞ,isnull(売上初期日付,0),isnull(店舗売上初期日付,0) "
	xSql = xSql & "from M_企業 "
	xSql = xSql & "left join M_企業修正 "
	xSql = xSql & "  on M_企業.企業CD=M_企業修正.企業CD "
	xSql = xSql & "where M_企業.企業CD=" & aglngKigyoCd 

	Select Case cfMkArraySearchData(xSql,xTemp,xDataTbl,true)
	case SQL_NG
	'ｴﾗｰ
		agintError = SQL_NG
		call csOutputLogTxt(err.number, "afGetHiduke(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gir260")
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 1
		exit function
	case SQL_SUCCESS
	end select
		
	agintKessanD   = xDataTbl(0,0) '決算日
	agintGetudoFlg = xDataTbl(1,0) '月度ﾌﾗｸﾞ
	
	'月度を検索
	Call csGetGetudo(agstrSysDate,agintKessanD,agintGetudoFlg,agstrGetudo)
		
	Call csGetGetudoDate(agstrGetudo,agintKessanD,agintGetudoFlg,agstrKitenbi,xTo)
	
	afGetHiduke = true

End function

function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/22 Ver 001 版数を001とする  by 宮城
'*  　　　　　: 2010/04/16 Rev 10.4.16 閉店店舗対応 by 樋野
'************************************************************************
Dim apstrSql		'SQL文
Dim aplngTenpoCd	'店舗ｺｰﾄﾞ
Dim aplngIndex		'ﾙｰﾌﾟｶｳﾝﾀ
Dim agstrResultFlg

	afGetTenpo = false
	
	aplngTenpoCd = Session("wk_BrcCD")
	
	'店舗ｺｰﾄﾞが本部か店舗か判断	
	apstrSql = "SELECT 店舗区分 FROM M_店舗" & _
			   " WHERE 店舗CD=" & aplngTenpoCd & " and 企業CD = " & aglngKigyoCd 
 	select case cfGetSearchData(apstrSql,agintKBN, true)
	case SQL_NG
	'ｴﾗｰ
		agintError = SQL_NG
		call csOutputLogTxt(err.number, "afGetTenpo(meisai.asp):" & err.Description & "【SQL】" & apstrSql, "Error","gir260")
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 1
		exit function
	case SQL_SUCCESS
	end select

	'店舗配列取得
	apstrSql = ""
	apstrSql = apstrSql & "SELECT RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4)"
	apstrSql = apstrSql & "     , 店舗名称"
	apstrSql = apstrSql & "  FROM M_店舗"
	apstrSql = apstrSql & "  LEFT JOIN"
	apstrSql = apstrSql & "       M_店舗詳細"
	apstrSql = apstrSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
	apstrSql = apstrSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	apstrSql = apstrSql & "  LEFT JOIN"
	apstrSql = apstrSql & "       M_企業修正"
	apstrSql = apstrSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
	apstrSql = apstrSql & " WHERE M_店舗.企業CD = " & aglngKigyoCd
	apstrSql = apstrSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99'"
	apstrSql = apstrSql & "             THEN Convert(Varchar, DateAdd(Month, M_企業修正.終了店舗表示期間, M_店舗詳細.aspitデータ終了日付), 111)"
	apstrSql = apstrSql & "             ELSE '9999/99/99' END) >= '" & agstrKitenbi & "'"
	apstrSql = apstrSql & "   AND M_店舗.企業CD = " & aglngKigyoCd
	apstrSql = apstrSql & "   AND 店舗区分 = 0"
	If CInt(agintKBN) <> 1 Then
		apstrSql = apstrSql & " AND M_店舗.店舗CD=" & aplngTenpoCd
	End If
	apstrSql = apstrSql & " ORDER BY M_店舗.店舗CD" 	
	agstrResultFlg = cfMkArraySearchData(apstrSql,agstrTenpoDataCnt,agstrTenpoDataTbl,True)
	select case agstrResultFlg
	case SQL_NG
	'ｴﾗｰ
		agintError = SQL_NG
		call csOutputLogTxt(err.number, "afGetTenpo(meisai.asp):" & err.Description & "【SQL】" & apstrSql, "Error","gir260")
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 1
		exit function
	case SQL_SUCCESS
	end select

	
	for aplngIndex = 0 to agstrTenpoDataCnt - 1
		agstrTenpoDataTbl(0,aplngIndex) = Right(agstrTenpoDataTbl(0,aplngIndex),4)
	next 
	
	apstrSql = " SELECT 店舗CD" & _
			   " FROM M_店舗" & _
			   " WHERE 企業CD=" & aglngKigyoCd & " AND 店舗区分=1"
	select case cfGetSearchData(apstrSql,agintHonbuCD,true)
	case SQL_NG
	'ｴﾗｰ
		agintError = SQL_NG
		call csOutputLogTxt(err.number, "afGetTenpo(meisai.asp):" & err.Description & "【SQL】" & apstrSql, "Error","gir260")
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 1
		exit function
	case SQL_SUCCESS
	end select		   

	afGetTenpo = true

End function

function afGetNengo()
'************************************************************************
'*  関数名　　: function afGetNengo() 
'*  版数　　　: 001
'*  機能概要　: 年号を取得する
'*  引数　　　: 無し
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/07/12 Ver 1.0.0 版数を001とする  by 志藤
'************************************************************************
dim xTemp
dim apstrSql

on error resume next

	afGetNengo = false
	
	apstrSql = "SELECT 元号名称,開始年月日,終了年月日 FROM M_元号 ORDER BY 並び順"
	select case cfMkArraySearchData(apstrSql,xTemp,agNengoTbl,true)
	case SQL_DATA_NONE
		agintError = 11
		exit function
	case SQL_NG
	'エラー
		agintError = SQL_NG
		call csOutputLogTxt(err.number, "afGetNengo(meisai.asp):" & err.Description & "【SQL】" & apstrSql, "Error","gir260")
		exit function	
	end select
	
	apstrSql = "SELECT 元号名称,開始年月日,終了年月日 FROM M_元号 ORDER BY 生年月日並び順"
	select case cfMkArraySearchData(apstrSql,xTemp,agNengoTbl_B,true)
	case SQL_DATA_NONE
		agintError = 11
		exit function
	case SQL_NG
	'エラー
		agintError = SQL_NG
		call csOutputLogTxt(err.number, "afGetNengo(meisai.asp):" & err.Description & "【SQL】" & apstrSql, "Error","gir260")
		exit function	
	end select

	afGetNengo = true
	
End function

sub asSetHTML
'************************************************************
'*ファイル名		：sub asSetHTML
'*版数			：001
'*機能概要		：検索結果HTML表示
'*戻り値			：無し
'*備考         　:
'*更新履歴       :2002/01/28 Ver 001 版数を001とする  by 宮城
'************************************************************
Dim apintidx
dim i
%>
	<body>
	<form name="frmMeisai" method="post" target="fraMeisai" onsubmit="return false" action="crw.asp">
	<table><tr><td></td></tr></table>
	<table align="center" CELLSPACING="0" CELLPADDING="0">
	<tr>
	<td>
	
	<table WIDTH="700px" align="left" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = GI_TABLE_BORDERCOLOR %>" bordercolordark="<% = GI_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GI_TABLE_BORDERCOLORLIGHT %>">
		<tr><td width="*" colspan="6" align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white"><strong>顧客情報</strong></font></td>
		</tr></td>
		<tr height="20px">
			<td width="80px" align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">顧客コード</font></td>
			<td width="250px" bgcolor="<% = GI_TABLE_FIELD %>">
				<input type="text" name="txtKokyakuCD" maxlength="8" style="text-align:right;WIDTH: 70px">
			</td>
			<td WIDTH="80px" align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap>
				<font color="white">登録店舗</font>
			</td>
			<td WIDTH="250px" bgcolor="<% = GI_TABLE_FIELD %>" colspan="2" height="21px">
			<%if agintKBN <> "0" then%>
				<select name="selKokyakuTenpo">
					<option selected value="NOSELECT">選択なし</option>
				<%
					for apintidx=0 to ubound(agstrTenpoDataTbl,2)
				%>
						<option value="<% = agstrTenpoDataTbl(0,apintidx)%>"><% = agstrTenpoDataTbl(1,apintidx) %></option>
				<%
					next
				%>
				</select>
			<%else%>
				<%if cstr(request("hidTenpoFlg")) <> "1" then%>
					<select name="selKokyakuTenpo">
						<option value="NOSELECT">選択なし</option>
						<option selected value="<%=agstrTenpoDataTbl(0,0) %>"><% = agstrTenpoDataTbl(1,0)%></option>
					</select>			
				<%else%>
					<input type="hidden" name="selKokyakuTenpo" value="<%=agstrTenpoDataTbl(0,0) %>">
					<% = agstrTenpoDataTbl(1,0)%>
				<%end if%>
			<%end if%>
			</td>
		</tr>	
		<tr>
			<td width=* align="center" bgcolor="<% = GI_TABLE_TITLE %>"><font color="white">生年月日</font></td>
			<td bgcolor="<% = GI_TABLE_FIELD %>" colspan="4">
				<table>
				<tr>
				<td width="250px">
				<select name="selFromNengo" onchange="afGetYoubiBirthFrom();">
					<option value=""></option>
					<%for i=0 to ubound(agNengoTbl_B,2)%>
						<OPTION value="<%=agNengoTbl_B(1,i) & agNengoTbl_B(2,i)%>"><%=agNengoTbl_B(0,i)%></OPTION>
					<%next%>
				</select>
				<input type="hidden" name="hidBirthYearFrom" value="">
				<input type="text" name="txtBirthYearFrom" maxlength="2" style="text-align:right;WIDTH: 22px" value="" onchange="afGetYoubiBirthFrom();">年
				<select name="selBirthMonthFrom" onchange="afGetYoubiBirthFrom();">
					<option value="0"></option>
				<%for apintIdx = 1 to 12%>
					<option value=<% = right("00" & cstr(apintIdx),2) %>><%=apintIdx%></option>
				<%next%>
				</select>月
				<select name="selBirthDayFrom" onchange="afGetYoubiBirthFrom();">
					<option value="0"></option>
				<%	for apintIdx = 1 to 31%>
					<option value=<% = right("00" & cstr(apintIdx),2) %>><%=apintIdx%></option>
				<%next%>	
				</select>日<label id="BirthFrom"> 　 </label>
				</td>
				<td  width="50px">
				<label>　～　</label>
				</td>
				<td width="250px">
				<select name="selToNengo" onchange="afGetYoubiBirthTo();">
					<option value=""></option>
					<%for i=0 to ubound(agNengoTbl_B,2)%>
						<OPTION value="<%=agNengoTbl_B(1,i) & agNengoTbl_B(2,i)%>"><%=agNengoTbl_B(0,i)%></OPTION>
					<%next%>
				</select>
				<input type="hidden" name="hidBirthYearTo" value="">
				<input type="text" name="txtBirthYearTo" maxlength="2" style="text-align:right;WIDTH: 22px" value="" onchange="afGetYoubiBirthTo();">年
				<select name="selBirthMonthTo" onchange="afGetYoubiBirthTo();">
					<option value="0"></option>
				<%for apintIdx = 1 to 12%>
					<option value=<% = right("00" & cstr(apintIdx),2) %>><%=apintIdx%></option>
				<%next%>
				</select>月
				<select name="selBirthDayTo" onchange="afGetYoubiBirthTo();">
					<option value="0"></option>
				<%	for apintIdx = 1 to 31%>
					<option value=<% = right("00" & cstr(apintIdx),2) %>><%=apintIdx%></option>
				<%next%>	
				</select>日<label id="BirthTo"></label>
				</td>
				</tr>
				</table>
			</td>
		</tr>
		<tr height="20px">
			<td width=* align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">誕生月</font></td>
			<td bgcolor="<% = GI_TABLE_FIELD %>">
				<select name="selTanjyoMonth">
					<option value="0"></option>
				<%for apintIdx = 1 to 12%>
					<option value=<% = right("00" & cstr(apintIdx),2) %>><%=apintIdx%></option>
				<%next%>
				</select>月
			</td>
			<td width=* align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">性別</font></td>
			<td bgcolor="<% = GI_TABLE_FIELD %>" colspan="2">
				<select name="selSeibetu">
					<option value="NOSELECT"></option>
					<option value="0">男性</option>
					<option value="1">女性</option>
				</select>
			</td>
		</tr>
		
		<tr height="20px">
			<td width=* align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">住所</font></td>
			<td bgcolor="<% = GI_TABLE_FIELD %>">
				*<input type="text" name="txtJyusyo" maxlength="30" style="WIDTH: 150px">*
			</td>
			<td width=* align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">世帯主区分</font></td>
			<td bgcolor="<% = GI_TABLE_FIELD %>" colspan="2">
				<select name="selSetai">
					<option value="0"></option>
					<option value="1">世帯主</option>
				</select>
			</td>
		</tr>
		<tr height="20px">
			<td width=* align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">記念日</font></td>
			<td bgcolor="<% = GI_TABLE_FIELD %>" colspan="4">
				<select name="selKinenMonthFrom" onchange="">
					<option value="0"></option>
				<%for apintIdx = 1 to 12%>
					<option value=<% = right("00" & cstr(apintIdx),2) %>><%=apintIdx%></option>
				<%next%>
				</select>月
				<select name="selKinenDayFrom" onchange="">
					<option value="0"></option>
				<%	for apintIdx = 1 to 31%>
					<option value=<% = right("00" & cstr(apintIdx),2) %>><%=apintIdx%></option>
				<%next%>	
				</select>日<label id="KinenFrom"> </label>～
				<select name="selKinenMonthTo" onchange="">
					<option value="0"></option>
				<%for apintIdx = 1 to 12%>
					<option value=<% = right("00" & cstr(apintIdx),2) %>><%=apintIdx%></option>
				<%next%>
				</select>月
				<select name="selKinenDayTo" onchange="">
					<option value="0"></option>
				<%	for apintIdx = 1 to 31%>
					<option value=<% = right("00" & cstr(apintIdx),2) %>><%=apintIdx%></option>
				<%next%>	
				</select>日<label id="KinenTo"></label>
			</td>
		</tr>
		<tr height="20px">
			<td width=* align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">法人個人区分</font></td>
			<td bgcolor="<% = GI_TABLE_FIELD %>">
				<select name="selHoujinKojin">
					<option value="0"></option>
					<option value="1">法人</option>
					<option value="2">個人</option>
				</select>
			</td>
			<td align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">担当者CD</font></td>
			<td  width="190px" bgcolor="<% = GI_TABLE_FIELD %>">
				<input type="text" name="txtTantosyaCD" maxlength="8" style="text-align:right;WIDTH: 60px">
				<label id="idSyainNm"></label>
			</td>
			<td width=* bgcolor="<% = GI_TABLE_FIELD %>" nowrap>
				<input type="button" value="担当者検索" style="HEIGHT: 25px; WIDTH: 90px" name="Kensaku"
				onclick="afSearchSyain();">
			</td>
		</tr>
	</table>
	</td>
	</tr>
	<tr>
	<td valign="top">
	<table WIDTH="700px" align="right" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = GI_TABLE_BORDERCOLOR %>" bordercolordark="<% = GI_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GI_TABLE_BORDERCOLORLIGHT %>">
		<tr><td width="*" colspan="5" align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white"><strong>ＲＦＭ情報</strong></font></td>
		</tr></td>
		<tr>
			<td WIDTH="80px" align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap>
				<font color="white">最新来店店舗</font>
			</td>
			<td WIDTH="260px"  bgcolor="<% = GI_TABLE_FIELD %>" height="21px">
				<%if agintKBN <> "0" then%>
					<select name="selTenpo">
						<option selected value="<%=agintHonbuCD%>">選択なし</option>
					<%
						for apintidx=0 to ubound(agstrTenpoDataTbl,2)
					%>
							<option value="<% = agstrTenpoDataTbl(0,apintidx)%>"><% = agstrTenpoDataTbl(1,apintidx) %></option>
					<%
						next
					%>
					</select>
				<%else%>
					<%if cstr(request("hidTenpoFlg")) <> "1" then%>
						<select name="selTenpo">
							<option value="NOSELECT">選択なし</option>
							<option selected value="<%=agstrTenpoDataTbl(0,0) %>"><% = agstrTenpoDataTbl(1,0)%></option>
						</select>			
					<%else%>
						<input type="hidden" name="selTenpo" value="<%=agstrTenpoDataTbl(0,0) %>">
						<% = agstrTenpoDataTbl(1,0)%>
					<%end if%>
				<%end if%>
			</td>
			<td width="80px" align="center" bgcolor="<% = GI_TABLE_TITLE %>"><font color="white">最新来店日</font></td>
			<td WIDTH="220px"  bgcolor="<% = GI_TABLE_FIELD %>" colspan="1">
				<select name="selSaishinYear" onchange="afGetYoubiSaishin();">
					<option value=""></option>
						<%for apintIdx = datepart("yyyy",now) - 4 to datepart("yyyy",now)  %>
							<option value=<% = right("0000" & cstr(apintIdx),4) %>><%=apintIdx%></option>
						<%next%>
				</select>年
				<select name="selSaishinMonth" onchange="afGetYoubiSaishin();">
					<option value="0"></option>
						<%for apintIdx = 1 to 12%>
							<option value=<% = right("00" & cstr(apintIdx),2) %>><%=apintIdx%></option>
						<%next%>
				</select>月
				<select name="selSaishinDay" onchange="afGetYoubiSaishin();">
					<option value="0"></option>
						<%	for apintIdx = 1 to 31%>
							<option value=<% = right("00" & cstr(apintIdx),2) %>><%=apintIdx%></option>
						<%next%>	
				</select>日<label id="Saishin"></label></td>
			<td bgcolor="<% = GI_TABLE_FIELD %>" width="80px">
				<select name="selDaisyo">
					<option value="0">以前</option>
					<option value="1">以降</option>
				</select>
			</td>
		</tr>
		<tr height="20px">
			<td align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">来店回数</font></td>
			<td bgcolor="<% = GI_TABLE_FIELD %>">
				<input type="text" name="txtKaisu" maxlength="8" style="text-align:right;WIDTH: 70px">回以上
			</td>
			<td align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">金額</font></td>
			<td bgcolor="<% = GI_TABLE_FIELD %>" colspan="2">
				<input type="text" name="txtKingaku" maxlength="8" style="text-align:right;WIDTH: 70px">円以上
			</td>
		</tr>
		<tr height="20px">
			<td align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">来店最大人数</font></td>
			<td bgcolor="<% = GI_TABLE_FIELD %>">
				<input type="text" name="txtNinzu" maxlength="8" style="text-align:right;WIDTH: 70px">人以上
			</td>
			<td align="center" bgcolor="<% = GI_TABLE_TITLE %>"><font color="white">ＲＦＭ総合</font></td>
			<td bgcolor="<% = GI_TABLE_FIELD %>" colspan="2">
				<select name="selRFMrank">
					<option value="0"></option>
					<option value="1">1</option>
					<option value="2">2</option>
					<option value="3">3</option>
					<option value="4">4</option>
					<option value="5">5</option>
				</select>点以上
			</td>
		</tr>
		</table>
	</td>
	</tr>
	<tr>
	<td>
		<table WIDTH="700px" align="left" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = GI_TABLE_BORDERCOLOR %>" bordercolordark="<% = GI_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GI_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td width="80px"  align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">Ｒランク</font></td>
			<td width="150px"  bgcolor="<% = GI_TABLE_FIELD %>">
				<select name="selRrank">
					<option value="0"></option>
					<option value="1">1</option>
					<option value="2">2</option>
					<option value="3">3</option>
					<option value="4">4</option>
					<option value="5">5</option>
				</select>点以上
			</td>
			<td width="80px"  align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">Ｆランク</font></td>
			<td width="150px" bgcolor="<% = GI_TABLE_FIELD %>" >
				<select name="selFrank">
					<option value="0"></option>
					<option value="1">1</option>
					<option value="2">2</option>
					<option value="3">3</option>
					<option value="4">4</option>
					<option value="5">5</option>
				</select>点以上
			</td>
			<td width="80px" align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">Ｍランク</font></td>
			<td width="150px" bgcolor="<% = GI_TABLE_FIELD %>">
				<select name="selMrank">
					<option value="0"></option>
					<option value="1">1</option>
					<option value="2">2</option>
					<option value="3">3</option>
					<option value="4">4</option>
					<option value="5">5</option>
				</select>点以上
			</td>
		</tr>
		</table>
	</td></tr>
	<tr><td valign="top">
	<table WIDTH="365px" align="right" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = GI_TABLE_BORDERCOLOR %>" bordercolordark="<% = GI_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GI_TABLE_BORDERCOLORLIGHT %>">
	<tr><td width="*" colspan="2" align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white"><strong>プリント設定</strong></font>
		</tr></td>
		<tr>
			<td WIDTH="70px" align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap>
				<font color="white">開始位置</font>
			</td>
			<td bgcolor="<% = GI_TABLE_FIELD %>" height="29px">
				<select name="selPrint">
					<option value="0">一段目左</option>
					<option value="1">一段目右</option>
					<option value="2">二段目左</option>
					<option value="3">二段目右</option>
					<option value="4">三段目左</option>
					<option value="5">三段目右</option>
					<option value="6">四段目左</option>
					<option value="7">四段目右</option>
					<option value="8">五段目左</option>
					<option value="9">五段目右</option>
					<option value="10">六段目左</option>
					<option value="11">六段目右</option>
				</select>
			</td>
		</tr>
	</table>
	</td></tr>
	</table>
	</td>
	</tr>
	</table>
	<input type="hidden" name="hidSysdate" value="<%=format(now,"yyyy/mm/dd")%>">
	<input type="hidden" name="hidSysHiduke" value="<%=format(now,"yyyymmdd")%>">
	<input type="hidden" name="hidSysYear" value="<%=cint(Datepart("yyyy",agstrSysDate))%>">
	</form>
	</body>
	<script Language="JavaScript">
	<!--
	//社員検索
	function afSearchSyain()
	{
	var xDate;
		xDate = frmMeisai.hidSysdate.value;
		csOpenSyainSubWin('idSyainNm','frmMeisai.txtTantosyaCD',<%=Session("wk_ComCd")%>,<%=Session("wk_BrcCd")%>,xDate,<%=agintKbn%>);
		//csOpenJyusyoSubWin('idSyainNm','frmMeisai.txtTantosyaCD')
		}
	-->
</script>
	</html>
<%
end sub

Sub asJavaChk()
'************************************************************************
'*  関数名　　: Sub asJavaChk() 
'*  版数　　　: 002
'*  機能概要　: JAVA文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/28 Ver 001 版数を001とする  by 宮城
'*  　　　　　: 2010/04/16 Ver 002 住所シングルクォーテーション削除  by 樋野
'*  　　　　　                     担当者未入力時、担当者名初期化追加
'************************************************************************
%>
<script language="javascript">
<!--
function afChkData(){
	var xDate
	var yDate
	var xYear
	var xMonth
	var xDay
	
	//生年月日
	if (frmMeisai.hidBirthYearFrom.value!=""&&frmMeisai.selBirthMonthFrom.value!=0&&frmMeisai.selBirthDayFrom.value!=0){	
		xYear=document.frmMeisai.hidBirthYearFrom.value;
		xMonth=document.frmMeisai.selBirthMonthFrom.value;
		xDay=document.frmMeisai.selBirthDayFrom.value;
		xDate=xYear + xMonth + xDay;
		if (ChkDate(xDate,document.frmMeisai.selFromNengo,true)==false){return false};
		if (afSysDateCompare(document.frmMeisai.hidBirthYearFrom,document.frmMeisai.selBirthMonthFrom,document.frmMeisai.selBirthDayFrom)==false){return false};
	}else{
		if (frmMeisai.selFromNengo.value==""&&frmMeisai.txtBirthYearFrom.value==""&&frmMeisai.hidBirthYearFrom.value==""&&frmMeisai.selBirthMonthFrom.value==0&&frmMeisai.selBirthDayFrom.value==0){
			
		}else{
			//入力が未完了
			alert("生年月日の入力に誤りがあります。");
			return false	
		};
	}
	if (frmMeisai.hidBirthYearTo.value!=""&&frmMeisai.selBirthMonthTo.value!=0&&frmMeisai.selBirthDayTo.value!=0){
		xYear=frmMeisai.hidBirthYearTo.value;
		xMonth=frmMeisai.selBirthMonthTo.value;
		xDay=frmMeisai.selBirthDayTo.value;
		xDate=xYear + xMonth + xDay;
		if (ChkDate(xDate,document.frmMeisai.selToNengo, true)==false){return false};
		if (afSysDateCompare(document.frmMeisai.hidBirthYearTo,document.frmMeisai.selBirthMonthTo,document.frmMeisai.selBirthDayTo)==false){return false};
	}else{
		if (frmMeisai.selToNengo.value==""&&frmMeisai.txtBirthYearTo.value==""&&frmMeisai.hidBirthYearTo.value==""&&frmMeisai.selBirthMonthTo.value==0&&frmMeisai.selBirthDayTo.value==0){
			
		}else{
			//入力が未完了
			alert("生年月日の入力に誤りがあります。");
			return false	
		};
	}
	if (frmMeisai.hidBirthYearFrom.value!=""&&frmMeisai.selBirthMonthFrom.value!=0&&frmMeisai.selBirthDayFrom.value!=0&&frmMeisai.hidBirthYearTo.value!=""&&frmMeisai.selBirthMonthTo.value!=0&&frmMeisai.selBirthDayTo.value!=0){
		<% csDatecompare "frmMeisai.hidBirthYearFrom", "frmMeisai.selBirthMonthFrom", "frmMeisai.selBirthDayFrom","frmMeisai.hidBirthYearTo","frmMeisai.selBirthMonthTo","frmMeisai.selBirthDayTo" %>
	}
	//記念日
	if ((frmMeisai.selKinenMonthFrom.value==0&&frmMeisai.selKinenDayFrom.value!=0)||(frmMeisai.selKinenMonthFrom.value!=0&&frmMeisai.selKinenDayFrom.value==0))
	{	
		alert("記念日の設定に誤りがあります");
		return false
	}
	if ((frmMeisai.selKinenMonthTo.value==0&&frmMeisai.selKinenDayTo.value!=0)||(frmMeisai.selKinenMonthTo.value!=0&&frmMeisai.selKinenDayTo.value==0))
	{	
		alert("記念日の設定に誤りがあります");
		return false	
	}
	//記念日妥当性
	if (frmMeisai.selKinenMonthFrom.value!=0&&frmMeisai.selKinenDayFrom.value!=0){
		xYear=frmMeisai.hidSysYear.value;
		xMonth=frmMeisai.selKinenMonthFrom.value;
		xDay=frmMeisai.selKinenDayFrom.value;
		xDate=xYear + xMonth + xDay;
		if (ChkKinenDate(xDate,document.frmMeisai.selKinenDayFrom, true)==false){return false};
	}

	if (frmMeisai.selKinenMonthTo.value!=0&&frmMeisai.selKinenDayTo.value!=0){
		xYear=frmMeisai.hidSysYear.value;
		xMonth=frmMeisai.selKinenMonthTo.value;
		xDay=frmMeisai.selKinenDayTo.value;
		xDate=xYear + xMonth + xDay;
		if (ChkKinenDate(xDate,document.frmMeisai.selKinenDayTo, true)==false){return false};
	}
	//記念日大小チェック
	if ((frmMeisai.selKinenMonthFrom.value!=0&&frmMeisai.selKinenDayFrom.value!=0) && (frmMeisai.selKinenMonthTo.value!=0&&frmMeisai.selKinenDayTo.value!=0)){

		var FromMonth=frmMeisai.selKinenMonthFrom.value;
		var FromDay=frmMeisai.selKinenDayFrom.value;
		var FromDate;
		var ToMonth=frmMeisai.selKinenMonthTo.value;
		var ToDay=frmMeisai.selKinenDayTo.value;
		var ToDate;
		var chkstr;
		var i;
		FromDate = "";
		//From月のフォーマット
		if (FromMonth.length == 1){
			FromDate = FromDate + "0" + FromMonth;
		}else{
			FromDate = "" + FromDate + FromMonth;
		}
		//From日のフォーマット
		if (FromDay.length == 1){
			FromDate = FromDate + "0" + FromDay;
		}else{
			FromDate = "" + FromDate + FromDay;
		}
		ToDate = "";
		//To月のフォーマット
		if (ToMonth.length == 1){
			ToDate = ToDate + "0" + ToMonth;
		}else{
			ToDate = "" + ToDate + ToMonth;
		}
		//To日のフォーマット
		if (ToDay.length == 1){
			ToDate = ToDate + "0" + ToDay;
		}else{
			ToDate = "" + ToDate + ToDay;
		}
		if (eval(FromDate) > eval(ToDate)){
			alert("日付の範囲指定が誤っています");
			return false;
		}
	}
	//最新来店日
	if (frmMeisai.selSaishinYear.value!=""&&frmMeisai.selSaishinMonth.value!=0&&frmMeisai.selSaishinDay.value!=0){	
		<% csChkDate "frmMeisai.selSaishinYear", "frmMeisai.selSaishinMonth", "frmMeisai.selSaishinDay" %>
		if (afSysDateCompare(document.frmMeisai.selSaishinYear,document.frmMeisai.selSaishinMonth,document.frmMeisai.selSaishinDay)==false){return false};
	}else{
		if  (frmMeisai.selSaishinYear.value==""&&frmMeisai.selSaishinMonth.value==0&&frmMeisai.selSaishinDay.value==0){
			
		}else{
			//入力が未完了
			alert("最新来店(購買)日の入力に誤りがあります。");
			return false	
		};	
	}

	//担当者ｺｰﾄﾞが空白のときは、担当者名を初期化
	if	(frmMeisai.txtTantosyaCD.value == ""){
		idSyainNm.innerText=""}
		
	<% call csFuncIsNumeric %>
	<% call csFuncToHankaku %>
	<% call csFuncChkSQL %>
	if (csFuncToHankaku(document.frmMeisai.txtKokyakuCD)==false){return false;}
	if (csFuncIsNumeric(document.frmMeisai.txtKokyakuCD)==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtTantosyaCD)==false){return false;}
	if (csFuncIsNumeric(document.frmMeisai.txtTantosyaCD)==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtKaisu)==false){return false;}
	if (csFuncIsNumeric(document.frmMeisai.txtKaisu)==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtKingaku)==false){return false;}
	if (csFuncIsNumeric(document.frmMeisai.txtKingaku)==false){return false;}
	if (csFuncToHankaku(document.frmMeisai.txtNinzu)==false){return false;}
	if (csFuncIsNumeric(document.frmMeisai.txtNinzu)==false){return false;}
	
	if (csFuncChkSQL(document.frmMeisai.txtJyusyo)==false){return false;}
	
	return true;
}
//曜日名表示
function afGetYoubiBirthFrom()
{	<% csToHankaku "frmMeisai.txtBirthYearFrom" %>
	frmMeisai.hidBirthYearFrom.value=SetDate(frmMeisai.selFromNengo.value,frmMeisai.txtBirthYearFrom.value);
	<% csGetDayname "document.frmMeisai.hidBirthYearFrom", _
					"document.frmMeisai.selBirthMonthFrom", _
					"document.frmMeisai.selBirthDayFrom","BirthFrom" %>
	return true;
}
//曜日名表示
function afGetYoubiBirthTo()
{	<% csToHankaku "frmMeisai.txtBirthYearTo" %>
	frmMeisai.hidBirthYearTo.value=SetDate(frmMeisai.selToNengo.value,frmMeisai.txtBirthYearTo.value);
	<% csGetDayname "document.frmMeisai.hidBirthYearTo", _
					"document.frmMeisai.selBirthMonthTo", _
					"document.frmMeisai.selBirthDayTo","BirthTo" %>
	return true;
}
//曜日名表示
function afGetYoubiSaishin()
{
	<% csGetDayname "document.frmMeisai.selSaishinYear", _
					"document.frmMeisai.selSaishinMonth", _
					"document.frmMeisai.selSaishinDay","Saishin" %>
	return true;
}
//システム日付大小比較チェック
function afSysDateCompare(xYear,xMonth,xDay)
{
	var xSysDate = document.frmMeisai.hidSysHiduke.value;
	var xTaisyoTo;
	
	//対象月TOのフォーマット
	xTaisyoTo = xYear.value;
	if (xMonth.value.length == 1){
		xTaisyoTo = xTaisyoTo + "0" + xMonth.value;
	}else{
		xTaisyoTo = xTaisyoTo + xMonth.value;
	}
	//対象日TOのフォーマット
	if (xDay.value.length == 1){
		xTaisyoTo = xTaisyoTo + "0" + xDay.value;
	}else{
		xTaisyoTo = xTaisyoTo + xDay.value;
	}
	//大小比較
	if (eval(xTaisyoTo) > eval(xSysDate)){
		alert("システム日付以降は入力できません");
		return false;
	}
	return true;
}
//日付をセットする
function SetDate(xChkDate,xYear)
{
	var varYear
	if (xChkDate.length == 0 || xYear.length == 0){return('');}
	
	var xAddYear=eval(xChkDate.slice(0,4)) - 1;
	varYear = eval(xYear) + eval(xAddYear);
	
	return(varYear);
}
//日付チェック
function ChkDate(xDate,xChkDate,xFlg)
{
	if (xDate.length == 0){return(0);}
	
	var xNumDate=xDate.replace('/','').replace('/','');
	var xChkFrom=xChkDate.value.slice(0,10).replace('/','').replace('/','');
	var xChkTo=xChkDate.value.slice(10,21).replace('/','').replace('/','');
	
	//妥当性チェック
	var xYear=xNumDate.slice(0,4);
	var xMonth=xNumDate.slice(4,6);
	var xDay=xNumDate.slice(6,8);
	var xDate = new Date(xYear,xMonth - 1,xDay);
	var chkMonth
	if (xYear==''){
		if (xFlg==true){
			alert("日付の設定が誤っています");
			if(xChkDate.disabled == false){
				xChkDate.focus();
			}}
		return false;
	}
	chkMonth = xDate.getMonth();
	if (xMonth - 1 != chkMonth){
		if (xFlg==true){
			alert("日付の設定が誤っています");
			if(xChkDate.disabled == false){
				xChkDate.focus();
			}}
		return false;
	}
	//年号チェック
	if ((eval(xNumDate) >= eval(xChkFrom)) && (eval(xNumDate) <= eval(xChkTo))){
		return true;
	}else{
		if (xFlg==true){
			alert("年号が誤っています");
			if(xChkDate.disabled == false){
				xChkDate.focus();
			}}
		return false;
	}
}
//記念日付チェック
function ChkKinenDate(xDate,xChkDate,xFlg)
{

	if (xDate.length == 0){return(0);}
	
	var xNumDate=xDate.replace('/','').replace('/','');
	var xChkFrom=xChkDate.value.slice(0,10).replace('/','').replace('/','');
	var xChkTo=xChkDate.value.slice(10,21).replace('/','').replace('/','');
	
	//妥当性チェック
	var xYear=xNumDate.slice(0,4);
	var xMonth=xNumDate.slice(4,6);
	var xDay=xNumDate.slice(6,8);
	var xDate = new Date(xYear,xMonth - 1,xDay);
	var chkMonth
	if (xYear==''){
		if (xFlg==true){
			alert("記念日の設定が誤っています");
			xChkDate.focus();
		}
		return false;
	}
	chkMonth = xDate.getMonth();
	if (xMonth - 1 != chkMonth){
		if (xFlg==true){
			alert("記念日の設定が誤っています");
			xChkDate.focus();
			}
		return false;
	}
}
-->
</script>
<%end sub

Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/22 Ver 001 版数を001とする  by 宮城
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
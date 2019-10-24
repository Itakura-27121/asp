<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<!--#INCLUDE FILE="downcommon.asp"-->
<%
'************************************************************************
'*  ファイル名　  : download2.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ﾀﾞｳｳﾝﾛｰﾄﾞ
'*  備考　　　　　:
'*  更新履歴　　　: 2001/10/22 Ver 001 版数を001とする  by 山村
'*                : Rev 16.4.5 No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 佐藤
'************************************************************************
%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = WORK_STYLESHEET %>">
	</head>
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function asSetDate(){
	frmDownLoad.hidDate.value=frmDownLoad.selYear.value + '/' + frmDownLoad.selMonth.value + '/' + frmDownLoad.selDay.value;
}
//-->
</script>
	
<%	
Dim agstrField()	'ﾀﾞｳｳﾝﾛｰﾄﾞ項目
Dim agstrDownData()
Dim agstrHeader()
Dim aglngKigyoCd	'ﾛｸﾞｲﾝ企業

	'メイン
	call asMain
	
sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub

	aglngKigyoCd = Session("Wk_ComCD")
	
	if Request("hidDownLoad")="1" then

        'アクセスログの出力
        Call csWriteAccessLog("給与ダウンロード【従業員データ】")

		if not(afUpdData()) then exit sub
		'ダウンロード
		if not(cfDownLoadSQL()) then exit sub

        'データ取得成功時アクセスログの出力
        Call csWriteAccessLogSuccessCount("給与ダウンロード【従業員データ】", ubound(agstrDownData,2) + 1)

		call asCsvDownLoad(agstrHeader,agstrDownData,"B_JUGYOIN",true)
	else
		if not(afGetData()) then exit sub
	end if
	
	call asEditHTML		'表示

end sub
%>

<%
function afUpdData()
Dim apintTemp
Dim apstrTemp()
Dim apstrUpdData(17)
Dim apintIdx

on error resume next

	afUpdData=false
	
	if Request("chkName")="on" then
		apstrUpdData(0)=1
	else
		apstrUpdData(0)=0
	end if
	if Request("chkNameKana")="on" then
		apstrUpdData(1)=1
	else
		apstrUpdData(1)=0
	end if
	if Request("chkSei")="on" then
		apstrUpdData(2)=1
	else
		apstrUpdData(2)=0
	end if
	if Request("chkBirthday")="on" then
		apstrUpdData(3)=1
	else
		apstrUpdData(3)=0
	end if
	if Request("chkNyusya")="on" then
		apstrUpdData(4)=1
	else
		apstrUpdData(4)=0
	end if
	if Request("chkTaisya")="on" then
		apstrUpdData(5)=1
	else
		apstrUpdData(5)=0
	end if
	if Request("chkYubin")="on" then
		apstrUpdData(6)=1
	else
		apstrUpdData(6)=0
	end if
	if Request("chkAddress1")="on" then
		apstrUpdData(7)=1
	else
		apstrUpdData(7)=0
	end if
	if Request("chkAddress2")="on" then
		apstrUpdData(8)=1
	else
		apstrUpdData(8)=0
	end if
	if Request("chkTel")="on" then
		apstrUpdData(9)=1
	else
		apstrUpdData(9)=0
	end if
	if Request("chkJugyoin")="on" then
		apstrUpdData(10)=1
	else
		apstrUpdData(10)=0
	end if
	if Request("chkPA")="on" then
		apstrUpdData(11)=1
	else
		apstrUpdData(11)=0
	end if
	if Request("chkKyuyo")="on" then
		apstrUpdData(12)=1
	else
		apstrUpdData(12)=0
	end if

	apstrUpdData(13)=Request("hidSearch")
	
	if Request("chkTanka1")="on" then
		apstrUpdData(14)=1
	else
		apstrUpdData(14)=0
	end if
	if Request("chkTanka2")="on" then
		apstrUpdData(15)=1
	else
		apstrUpdData(15)=0
	end if
	if Request("chkTanka3")="on" then
		apstrUpdData(16)=1
	else
		apstrUpdData(16)=0
	end if
	if Request("chkTanka4")="on" then
		apstrUpdData(17)=1
	else
		apstrUpdData(17)=0
	end if

	'データベース接続
	if not(cfConnectDatabase) then 
		call asDisplayMsg(99)	'接続エラー
		exit function
	end if

	xStr = "SELECT * FROM B_ﾀﾞｳﾝﾛｰﾄﾞF WHERE 企業CD = " & aglngKigyoCd
	select case cfMkArraySearchData(xStr,apintTemp,apstrTemp,false)
	case SQL_NG	'ﾃﾞｰﾀ取得失敗
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_DEL,SQL_DATA_NONE	'ﾃﾞｰﾀ無し
		xStr = "INSERT INTO B_ﾀﾞｳﾝﾛｰﾄﾞF (企業CD,氏名,ｶﾅ氏名,性別,生年月日,郵便番号,住所1,住所2,電話番号," & _
		       "入社年月日,退社年月日,パート区分,社員区分,給与区分,対象,ﾕｰｻﾞID,更新日付,単価1,単価2,単価3,単価4) VALUES " & _
		       "( " & aglngKigyoCd & "," & apstrUpdData(0) & "," & apstrUpdData(1) & _
		       "," & apstrUpdData(2) & "," & apstrUpdData(3) & "," & apstrUpdData(4) & _
		       "," & apstrUpdData(5) & "," & apstrUpdData(6) & "," & apstrUpdData(7) & _
		       "," & apstrUpdData(8) & "," & apstrUpdData(9) & "," & apstrUpdData(10) & _
		       "," & apstrUpdData(11) & "," & apstrUpdData(12) & "," & apstrUpdData(13) & _
		       ",'" & Session("LogonID") & "','" & cfSetDatetime & "'," & apstrUpdData(14) & _
		       "," & apstrUpdData(15) & "," & apstrUpdData(16) & ","  & apstrUpdData(17) & ") "
	case SQL_SUCCESS
		xStr = "UPDATE B_ﾀﾞｳﾝﾛｰﾄﾞF SET " & _
			   "氏名 = " & apstrUpdData(0) & _
			   ",ｶﾅ氏名 = " & apstrUpdData(1) & _
			   ",性別 = " & apstrUpdData(2) & _
			   ",生年月日 = " & apstrUpdData(3) & _
			   ",郵便番号 = " & apstrUpdData(4) & _
			   ",住所1 = " & apstrUpdData(5) & _
			   ",住所2 = " & apstrUpdData(6) & _
			   ",電話番号 = " & apstrUpdData(7) & _
			   ",入社年月日 = " & apstrUpdData(8) & _
			   ",退社年月日 = " & apstrUpdData(8) & _
			   ",パート区分 = " & apstrUpdData(10) & _
			   ",社員区分 = " & apstrUpdData(11) & _
			   ",給与区分 = " & apstrUpdData(12) & _
			   ",対象 = " & apstrUpdData(13) & _
			   ",単価1 = " & apstrUpdData(14) & _
			   ",単価2  = " & apstrUpdData(15) & _
			   ",単価3 = " & apstrUpdData(16) & _
			   ",単価4 = " & apstrUpdData(17) & _
			   ",ﾕｰｻﾞID = '" & Session("LogonID") & "'" & _
			   ",更新日付 = '" & cfSetDatetime & "'" & _
			   "WHERE 企業CD = " & aglngKigyoCd			   
	end select
	
	objConn.EXECUTE xStr

	if err<>0 then
		call asDisplayMsg(99)
		exit function
	end if	

	call cfCloseDatabase
	
	afUpdData=true
	
end function
%>
 
<%
sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML 
'*  版数　　　: 001
'*  機能概要　: HTML作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/22 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrYear		'年
Dim apstrMonth      '月
Dim apstrDay        '日
Dim apstrTemp		'年月日
Dim apintTemp		'日
Dim apintIndx		'ｶｳﾝﾀ
Dim agstrField_Sub(16)
Dim apstrTaisyo(2)

	erase apstrTaisyo
	erase agstrField_Sub
	for apintIndx=0 to 16
		if cint(agstrField(apintIndx,0))=1 then
			agstrField_Sub(apintIndx)="checked"
		end if
	next

	for apintIndx=0 to 2
		if cint(agstrField(17,0))=cint(apintIndx) then
			apstrTaisyo(apintIndx)="checked"
		end if
	next
	apstrYear = DatePart("yyyy",agstrField(18,0))
	apstrMonth = DatePart("m",agstrField(18,0))
	apstrDay = DatePart("d",agstrField(18,0))

%>
<body onload="asSetDate();">
	<table WIDTH="200px" ALIGN="center" BORDER="3" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = WORK_TABLE_BORDERCOLOR %>" bordercolordark="<% = WORK_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = WORK_TABLE_BORDERCOLORLIGHT %>">
	<tr height="25px" align="center">
		<td width="100%" align="center" bgcolor="MediumBlue">&nbsp;
			<font color="white">従業員データダウンロード</font></td></tr>
	</table>
	<form action="download1.asp" method="POST" name="frmDownLoad" target="_self" onsubmit="return false">
	<table WIDTH="350px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = WORK_TABLE_BORDERCOLOR %>" bordercolordark="<% = WORK_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = WORK_TABLE_BORDERCOLORLIGHT %>">
	<tr height="25px" align="center">
		<td width="100px" align="left" bgcolor="<% = WORK_TABLE_TITLE %>">
			<font color="white">更新日付</font></td>
		<td colspan="3" width="250px" align="center" bgcolor="<% = WORK_TABLE_FIELD %>">
	<!--年セット-->
		<select size="1" id="Year" name="selYear" style="HEIGHT: 22px; WIDTH: 55px" onchange="asSetDate();">
	<%	for apintIndx = apstrYear-1 to  apstrYear+1
			if cstr(apintIndx) = cstr(apstrYear) then 
	%>
			    <option selected value="<%=apintIndx%>"><%=apintIndx%></option>
		<%  else %>        
		        <option value="<%=apintIndx%>"><%=apintIndx%></option>
		<%  end if
		next %>
		</select>
		<input type="hidden" name="hidDate" value="<% = Format(agstrField(14,0),"yyyy/mm/dd") %>"><label>年</label>
	
	<!--月セット-->
		<select size="1" id="Month" name="selMonth" style="HEIGHT: 22px; WIDTH: 40px" onchange="asSetDate();">
	<%	for apintIndx = 1 to  12
			if cstr(apintIndx) = cstr(apstrMonth) then 
	%>
			    <option selected value="<%=cfZeroFmt(apintIndx,2)%>"><%=apintIndx%></option>
		<%	else %>        
		        <option value="<%=cfZeroFmt(apintIndx,2)%>"><%=apintIndx%></option>
		<%  end if
		next %>
		</select><label>月</label>
			
	<!--日セット-->
		<select size="1" id="Day" name="selDay" style="HEIGHT: 22px; WIDTH: 40px" onchange="asSetDate()">
	<%	for apintIndx = 1 to  31
			if cstr(apintIndx) = cstr(apstrDay) then
	%>
			    <option selected value="<%=cfZeroFmt(apintIndx,2)%>"><%=apintIndx%></option>
		<%  else  %>        
		        <option value="<%=cfZeroFmt(apintIndx,2)%>"><%=apintIndx%></option>
		<%  end if
		next %>
		</select>日以降</td></tr>
	<tr height="25px" align="center">
		<td width="100px" align="left" bgcolor="<% = WORK_TABLE_TITLE %>">
			<font color="white">対象従業員</font></td>
		<td colspan="3" width="250px" align="center" bgcolor="<% = WORK_TABLE_FIELD %>">
			<input type="radio" name="radSyain" value="0" <%=apstrTaisyo(0)%> onclick="hidSearch.value=this.value;">社員
			<input type="radio" name="radSyain" value="1" <%=apstrTaisyo(1)%> onclick="hidSearch.value=this.value;">パート・アルバイト
			<input type="radio" name="radSyain" value="2" <%=apstrTaisyo(2)%> onclick="hidSearch.value=this.value;">全員
			<input type="hidden" name="hidSearch" value="<%=agstrField(17,0)%>"></td></tr>	
		<tr height="22px" align="center">
			<td colspan="4" align="center" bgcolor="<% = WORK_TABLE_TITLE %>">
				<font color="white">ダウンロードデータ</font></td></tr>
	<tr height="25px" align="center">
		<td width="100px" align="left" bgcolor="<% = WORK_TABLE_TITLE %>">
			<font color="white">氏名</font></td>
		<td width="75px" align="center" bgcolor="<% = WORK_TABLE_FIELD %>">
				<input type="checkbox" name="chkName" <%=agstrField_Sub(0)%>></td>
		<td width="100px" align="left" bgcolor="<% = WORK_TABLE_TITLE %>">
			<font color="white">ｶﾅ氏名</font></td>
		<td width="75px" align="center" bgcolor="<% = WORK_TABLE_FIELD %>">
				<input type="checkbox" name="chkNameKana" <%=agstrField_Sub(1)%>></td></tr>	
	<tr height="25px" align="center">
		<td align="left" bgcolor="<% = WORK_TABLE_TITLE %>">
			<font color="white">性別</font></td>
		<td align="center" bgcolor="<% = WORK_TABLE_FIELD %>">
				<input type="checkbox" name="chkSei" <%=agstrField_Sub(2)%>></td>
		<td align="left" bgcolor="<% = WORK_TABLE_TITLE %>">
			<font color="white">生年月日</font></td>
		<td align="center" bgcolor="<% = WORK_TABLE_FIELD %>">
				<input type="checkbox" name="chkBirthday" <%=agstrField_Sub(3)%>></td></tr>	
	<tr height="25px" align="center">
		<td align="left" bgcolor="<% = WORK_TABLE_TITLE %>">
			<font color="white">入社年月日</font></td>
		<td align="center" bgcolor="<% = WORK_TABLE_FIELD %>">
				<input type="checkbox" name="chkNyusya" <%=agstrField_Sub(4)%>></td>
		<td align="left" bgcolor="<% = WORK_TABLE_TITLE %>">
			<font color="white">退社年月日</font></td>
		<td align="center" bgcolor="<% = WORK_TABLE_FIELD %>">
				<input type="checkbox" name="chkTaisya" <%=agstrField_Sub(5)%>></td></tr>	
	<tr height="25px" align="center">
		<td align="left" bgcolor="<% = WORK_TABLE_TITLE %>">
			<font color="white">郵便番号</font></td>
		<td align="center" bgcolor="<% = WORK_TABLE_FIELD %>">
				<input type="checkbox" name="chkYubin" <%=agstrField_Sub(6)%>></td>
		<td align="left" bgcolor="<% = WORK_TABLE_TITLE %>">
			<font color="white">住所1</font></td>
		<td align="center" bgcolor="<% = WORK_TABLE_FIELD %>">
				<input type="checkbox" name="chkAddress1" <%=agstrField_Sub(7)%>></td></tr>	
	<tr height="25px" align="center">
		<td align="left" bgcolor="<% = WORK_TABLE_TITLE %>">
			<font color="white">住所2</font></td>
		<td align="center" bgcolor="<% = WORK_TABLE_FIELD %>">
				<input type="checkbox" name="chkAddress2" <%=agstrField_Sub(8)%>></td>
		<td align="left" bgcolor="<% = WORK_TABLE_TITLE %>">
			<font color="white">電話番号</font></td>
		<td align="center" bgcolor="<% = WORK_TABLE_FIELD %>">
				<input type="checkbox" name="chkTel" <%=agstrField_Sub(9)%>></td></tr>	
	<tr height="25px" align="center">
		<td align="left" bgcolor="<% = WORK_TABLE_TITLE %>">
			<font color="white">従業員区分</font></td>
		<td align="center" bgcolor="<% = WORK_TABLE_FIELD %>">
				<input type="checkbox" name="chkJugyoin" <%=agstrField_Sub(10)%>></td>
		<td align="left" bgcolor="<% = WORK_TABLE_TITLE %>">
			<font color="white">パート区分</font></td>
		<td align="center" bgcolor="<% = WORK_TABLE_FIELD %>">
				<input type="checkbox" name="chkPA" <%=agstrField_Sub(11)%>></td></tr>	
	<tr height="25px" align="center">
		<td align="left" bgcolor="<% = WORK_TABLE_TITLE %>">
			<font color="white">給与区分</font></td>
		<td align="center" bgcolor="<% = WORK_TABLE_FIELD %>">
				<input type="checkbox" name="chkKyuyo" <%=agstrField_Sub(12)%>></td>
		<td align="left" bgcolor="<% = WORK_TABLE_FIELD %>" colspan="2">
			<font color="white">&nbsp;</font></td></tr>
	<tr height="25px" align="center">
		<td align="left" bgcolor="<% = WORK_TABLE_TITLE %>">
			<font color="white">単価１</font></td>
		<td align="center" bgcolor="<% = WORK_TABLE_FIELD %>">
				<input type="checkbox" name="chkTanka1" <%=agstrField_Sub(13)%>></td>
		<td align="left" bgcolor="<% = WORK_TABLE_TITLE %>">
			<font color="white">単価２</font></td>
		<td align="center" bgcolor="<% = WORK_TABLE_FIELD %>">
				<input type="checkbox" name="chkTanka2" <%=agstrField_Sub(14)%>></td></tr>	
	<tr height="25px" align="center">
		<td align="left" bgcolor="<% = WORK_TABLE_TITLE %>">
			<font color="white">単価３</font></td>
		<td align="center" bgcolor="<% = WORK_TABLE_FIELD %>">
				<input type="checkbox" name="chkTanka3" <%=agstrField_Sub(15)%>></td>
		<td align="left" bgcolor="<% = WORK_TABLE_TITLE %>">
			<font color="white">単価４</font></td>
		<td align="center" bgcolor="<% = WORK_TABLE_FIELD %>">
				<input type="checkbox" name="chkTanka4" <%=agstrField_Sub(16)%>></td></tr>	
	<tr height="25px" align="center">
		<td colspan="4" align="center" bgcolor="<% = WORK_TABLE_FIELD %>">
			<input type="button" name="btnDown" value="ダウンロード" onclick="submit();">
			<input type="hidden" name="hidDownLoad" value="1"></td></tr>
	</table></form>
</body>
</html>
<%

End sub
%>

<%
function cfDownLoadSQL
'************************************************************************
'*  関数名　　: cfDownLoadSQL 
'*  版数　　　: 001
'*  機能概要　: ﾀﾞｳﾝﾛｰﾄﾞﾃﾞｰﾀ作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/22 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apintTemp

on error resume next

	cfDownLoadSQL=false
	
	redim preserve agstrHeader(1,0)
	
	xStr = "SELECT 社員CD "
	agstrHeader(0,0)="MK01"
	agstrHeader(0,1)=1
	
	'氏名
	if Request("chkName")="on" then
		xStr = xStr & ",氏名 "
		call asSetHeader(0,"MK03")
	end if
	'氏名かな
	if Request("chkNameKana")="on" then
		xStr = xStr & ",ｶﾅ氏名 "
		call asSetHeader(0,"MK02")
	end if
	'性別
	if Request("chkSei")="on" then
		xStr = xStr & ",性別 "
		call asSetHeader(1,"MK08")
	end if
	'生年月日
	if Request("chkBirthday")="on" then
		xStr = xStr & ",(CASE WHEN 生年月日='9999/99/99' THEN '' ELSE REPLACE(生年月日,'/','') END) "
		call asSetHeader(0,"MK09")
	end if
	'入社日
	if Request("chkNyusya")="on" then
		xStr = xStr & ",(CASE WHEN 入社年月日='9999/99/99' THEN '' ELSE REPLACE(入社年月日,'/','') END) "
		call asSetHeader(0,"MK10")
	end if
	'退社日
	if Request("chkTaisya")="on" then
		xStr = xStr & ",(CASE WHEN 退社年月日='9999/99/99' THEN '' ELSE REPLACE(退社年月日,'/','') END) "
		call asSetHeader(0,"MK11")
	end if
	'郵便番号
	if Request("chkYubin")="on" then
		xStr = xStr & ",郵便番号 "
		call asSetHeader(0,"MK13")
	end if
	'住所1
	if Request("chkAddress1")="on" then
		xStr = xStr & ",住所1 "
		call asSetHeader(0,"MK14")
	end if
	'住所2
	if Request("chkAddress2")="on" then
		xStr = xStr & ",住所2 "
		call asSetHeader(0,"MK15")
	end if
	'電話番号
	if Request("chkTel")="on" then
		xStr = xStr & ",電話番号 "
		call asSetHeader(0,"MK16")
	end if
	'従業員区分
	if Request("chkJugyoin")="on" then
		xStr = xStr & ",(CASE WHEN 社員区分=0 THEN 0 ELSE 1 END) "
		call asSetHeader(1,"MH03")
	end if
	'パート区分
	if Request("chkPA")="on" then
		xStr = xStr & ",(CASE WHEN 社員区分=0 THEN 0 ELSE 1 END) "
		call asSetHeader(1,"MH02")
	end if
	'給与区分
	if Request("chkKyuyo")="on" then
		xStr = xStr & ",給与区分 "
		call asSetHeader(1,"MK17")
	end if
	'単価1
	if Request("chkKyuyo")="on" then
		xStr = xStr & ",単価1 "
		call asSetHeader(1,"MK18")
	end if
	'単価2
	if Request("chkKyuyo")="on" then
		xStr = xStr & ",単価2 "
		call asSetHeader(1,"KU191")
	end if
	'単価3
	if Request("chkKyuyo")="on" then
		xStr = xStr & ",単価3 "
		call asSetHeader(1,"KU192")
	end if
	'単価4
	if Request("chkKyuyo")="on" then
		xStr = xStr & ",単価4 "
		call asSetHeader(1,"KU193")
	end if
	
	xStr = xStr & "FROM M_社員 WHERE 企業CD = " & aglngKigyoCd & " AND 更新日付 >= '" & Request("hidDate") & "' "

	'社員区分
	select case cint(Request("hidSearch"))
	case 0
		xStr = xStr & " AND 社員区分 = 0 "
	case 1
		xStr = xStr & " AND 社員区分 <> 0 "
	end select
	select case cfMkArraySearchData(xStr,apintTemp,agstrDownData,true)
	case SQL_NG	'ﾃﾞｰﾀ取得失敗
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_DEL,SQL_DATA_NONE	'ﾃﾞｰﾀ無し
		call asDisplayMsg(1)
		exit function
	end select
	
	cfDownLoadSQL=true
	
end function
%>

<%
sub asSetHeader(apNum,apstrKigou)
'************************************************************************
'*  関数名　　: asSetHeader 
'*  版数　　　: 001
'*  機能概要　: ヘッダー情報の設定
'*  引数　　　: apNum:0:文字,1:数値  apstrKigou:給与奉行用記号
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/22 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apintCnt
	apintCnt = ubound(agstrHeader,2)+1
	redim preserve agstrHeader(1,apintCnt)	'配列作成
	agstrHeader(0,apintCnt)=apstrKigou		'型セット
	agstrHeader(1,apintCnt)=apNum			'記号セット
end sub
%>

<%
function afGetData()
'************************************************************************
'*  関数名　　: afGetData 
'*  版数　　　: 001
'*  機能概要　: 画面表示ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/22 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apintTemp
Dim apintIdx

	afGetData=false
	
	xStr = "SELECT 氏名,ｶﾅ氏名,性別,生年月日,郵便番号,住所1,住所2,電話番号," & _
		   "入社年月日,退社年月日,パート区分,社員区分,給与区分,単価1,単価2,単価3,単価4,対象,更新日付 " & _
		   "FROM B_ﾀﾞｳﾝﾛｰﾄﾞF " & _
		   "WHERE 企業CD = " & aglngKigyoCd
	select case cfMkArraySearchData(xStr,apintTemp,agstrField,true)
	case SQL_NG	'ﾃﾞｰﾀ取得失敗
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_DEL,SQL_DATA_NONE	'ﾃﾞｰﾀ無し
		redim preserve agstrField(18,0)
		for apintIdx = 0 to 16
			agstrField(apintIdx,0) = 1
		next
		agstrField(17,0) = 2
		agstrField(18,0) = now
	end select

	afGetData=true
		
end function
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/22 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrMsg
Dim apintIdx

	select case apintMsgCd
	case 1
		apstrMsg = "対象データはありませんでした"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
	
%>
<body>
	<table WIDTH="200px" ALIGN="center" BORDER="3" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = WORK_TABLE_BORDERCOLOR %>" bordercolordark="<% = WORK_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = WORK_TABLE_BORDERCOLORLIGHT %>">
	<tr height="25px" align="center">
		<td width="100%" align="center" bgcolor="MediumBlue">&nbsp;
			<font color="white">従業員データダウンロード</font></td></tr>
	</table>

	<table width="100%" height="90%">
	<tr><td align="center" valign="center">
		<strong><font color="red"><%=apstrMsg%></font></strong>
	<form action="download1.asp" method="POST" name="frmDownLoad" target="_self" onsubmit="return false">
		<input type="button" name="btnSubmit" value="再検索" onclick="submit();">
	</td></tr>
	</form></table>
</body>
</html>
<%
	
end sub
%>


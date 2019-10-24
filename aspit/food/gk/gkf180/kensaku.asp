<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 買掛明細照会の検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2004/03/30 Ver 001 版数を001とする  by toho大森
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Buying_StyleSheet %>">
</head>

<script language="javascript">
<!--

	history.forward(); 

var subWin;
function asCloseSubwin()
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
-->
</script>

<%	
	Dim aglngIdx				'カウンタ
    Dim agintKigyoCd            '企業コード
    Dim xSql					'SQL文
	Dim xArray()				'配列名
	Dim aglngRecCnt    
	Dim agstrErrStr				'エラーメッセージ用
	
	Dim agstrSiiesakiMData()	'仕入先Mデータ
	Dim aglngSiiesakiCnt		'仕入先Mデータ件数
	Dim agShiiresakiResult		'検索結果
	Dim agstrKigyoMData()		'企業Mデータ
	Dim aglngKigyoCnt			'企業Mデータ件数
	Dim agKigyoResult			'検索結果
	
	call csOpenSiireSubWin
    call Main
 
Sub Main()

	'企業コードセット
	agintKigyoCd=Session("wk_ComCD")

	'マスタ情報の取得(FC登録先＆仕入先)
	if Not afSelKigyoM() then exit sub

	call csChgSecondListValue

	cgstrSecondValueNm	= "valShiiresaki"								'仕入先リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtShiiresaki"									'仕入先リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntShiiresaki"								'仕入先リスト企業毎カウント JAVA格納配列名
	call csMoveArray(agstrKigyoMData,cgintFirst)						'配列セット(企業)
	call csMoveArray(agstrSiiesakiMData,cgintSecond)					'配列セット(仕入先)
	call csMakeSecondArray(agShiiresakiResult,aglngKigyoCnt,0,0,1,2)	'Java配列セット

'	xSql = " SELECT 仕入先CD, 仕入先略称" & _
'           " FROM M_企業仕入先 " & _
'           " Where 企業CD =" & agintKigyoCd
'
'    select case cfMkArraySearchData(xSql,aglngRecCnt,xArray,true)
'        case SQL_DATA_NONE
'            agstrErrStr = "マスタに必要なデータがありません(企業仕入先マスタ)"
'            call asDatanone_HTML()
'        case SQL_NG
'            agstrErrStr = "データベースエラー(管理者に問い合わせてください)"
'            call asErr_HTML()
'        case else
            call asCreate_HTML
'    end select

end sub

%>

<%
Sub asCreate_HTML()
%>


<body onunload="asCloseSubwin();">
    
<table width="100%" height="30%">
<tr>
<td align="center">
	<form action="javascript:void(0);" method="POST" name="frmSearch" target="fraMeisai">
		<input type="hidden" name="hidPhase" value="0">
		<input type="hidden" name="hidDenpyouNo">
		<input type="hidden" name="hidSelected">
		
		<table width="300px" height="20px" border="1" cellspacing="1" cellpadding="0" bordercolor="<% = Buying_TABLE_BORDERCOLOR %>" bordercolordark="<% = Buying_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = Buying_TABLE_BORDERCOLORLIGHT %>">
			<tr bgcolor="<% = Buying_TABLE_TITLE %>">
			<td WIDTH="80px" align="left"><font color="white">表示件数</font></td>
			<td bgcolor="<% = Buying_TABLE_FIELD %>" WIDTH="150px" align="left">
				<select name="selHyoujiKensu" size="1" style="WIDTH:50px">	
				    <option value="5">5</option>
				    <option value="10" selected>10</option>
				    <option value="15">15</option>
				    <option value="20">20</option>
				    <option value="25">25</option>
				</select>
				<font color="black">件</font></td>
            <td align="center" WIDTH="80px" bgcolor="<% = Buying_TABLE_FIELD %>">
				<input type="reset" value="入力リセット" style="Width:75px" id="btnClear" name="rstClear"></td>
			</tr>

			<!--企業名-->
			<tr>
			<td WIDTH="80px" NOWRAP bgcolor="<% = BUYING_TABLE_TITLE %>" >
				<font color="white">FC企業名</font></td>
			<td NOWRAP HEIGHT="20px" bgcolor="<% = BUYING_TABLE_FIELD %>" colspan=2>
				<select size="1" id="selKigyoId" name="selKigyo" style="WIDTH:100%" 
				 onchange="csChgSecondListValue(frmSearch.selShiiresaki,frmSearch.selKigyo.selectedIndex,null,true,true,valShiiresaki,txtShiiresaki,cntShiiresaki);selShiiresaki.selectedIndex=0;">
				<%
				call csMakeList(agstrKigyoMData,0,1,null,true,aglngKigyoCnt)
				%>
				</select></td></tr>

			<!--仕入先名-->
			<tr>
			<td WIDTH="80px" align="left" bgcolor="<% = Buying_TABLE_TITLE %>">
				<font color="white">仕入先名</font></td>
			<td NOWRAP bgcolor="<% = BUYING_TABLE_FIELD %>" colspan=2>
				<select multiple size="3" id="selShiiresakiId" name="selShiiresaki" style="WIDTH:100%">
				<option selected value="0">選択なし</option>
				</select></td>
			<!--
			<td bgcolor="<% = BUYING_TABLE_FIELD %>" align="center">
				<input type="button" name="btnSearch" value="仕入先検索" style="width:80px" onclick="csOpenSiireSubWin('frmSearch.selShiiresaki','');"></td></tr>
			-->
			<!--支払年月-->
			<tr>
				<td width="80px" align="left" bgcolor="<% = Buying_TABLE_TITLE %>"><font color="white">支払年月</font></td>
				<%
					'支払年月セット
					call asSetShiharai
			    %>
			</tr>
			<tr>
				<!--伝票番号-->
				<td NOWRAP WIDTH="80px" align="left" bgcolor="<% = Buying_TABLE_TITLE %>"><font color="white">伝票番号</font></td>
		        <td nowrap bgcolor="<% = Buying_TABLE_FIELD %>" width="220px" colspan=2>
		        <input type="text" name="txtDenpyouNo" style=" width:70px" onfocus="this.focus();" maxlength="8"></td>
			</tr>
		</table>
	</form>
</td></tr></table>
</body>
</html>
<%
end sub
%>

<%
function afSelKigyoM()
'************************************************************************
'*  関数名　　: afSelKigyoM() 
'*  版数　　　: 001
'*  機能概要　: 検索条件部の仕入先名データセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/03/30 Ver 001 版数を001とする  by toho大森
'************************************************************************
Dim xSql		'SQL文字列
Dim xResult		'検索結果

	afSelKigyoM = False

	'FC登録先企業の取得
	xSql = " SELECT M_店舗.企業CD,M_企業.企業略称,M_企業.締日 FROM M_店舗,M_企業" & _
	       "  WHERE M_店舗.企業CD = M_企業.企業CD" & _
	       "    AND M_店舗.FCｵｰﾅｰ企業CD = " & agintKigyoCd & _
	       " GROUP BY M_店舗.企業CD,M_企業.企業略称,M_企業.締日" & _
	       " ORDER BY M_店舗.企業CD" 

	'検索データの取得
	agKigyoResult = cfMkArraySearchData(xSql,aglngKigyoCnt,agstrKigyoMData,True)
	select case agKigyoResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
        agstrErrStr = "マスタに必要なデータがありません(企業・店舗マスタ)"
		call asDatanone_HTML
		exit function
	case SQL_NG
	'Dbエラー時処理
        agstrErrStr = "データベースエラー(管理者に問い合わせてください)"
		call asErr_HTML
		exit function
	end select

	'仕入先情報の取得	
	xSql = " SELECT M_企業.企業CD,M_仕入先.仕入先CD,M_仕入先.仕入先略称," & _
		   "        CASE WHEN MAX買掛.締年月日 IS NULL " & _
		   "        THEN convert(varchar,M_企業仕入先.締日) ELSE MAX買掛.締年月日 END" & _
		   " FROM M_店舗 LEFT JOIN M_企業" & _
		   "    ON M_店舗.企業CD = M_企業.企業CD" & _
		   " LEFT JOIN M_店舗仕入先選択" & _
		   "    ON M_店舗.企業CD = M_店舗仕入先選択.企業CD AND M_店舗.店舗CD = M_店舗仕入先選択.店舗CD" & _
		   " LEFT JOIN M_企業仕入先" & _
		   "    ON M_店舗仕入先選択.企業CD = M_企業仕入先.企業CD" & _
		   "   AND M_店舗仕入先選択.仕入先CD = M_企業仕入先.仕入先CD" & _
		   " LEFT JOIN M_仕入先" & _
		   "    ON M_店舗仕入先選択.仕入先CD = M_仕入先.仕入先CD" & _
		   " LEFT JOIN (SELECT 企業CD,仕入先CD,MAX(買掛締年月日) AS 締年月日 FROM S_FC買掛締F GROUP BY 企業CD,仕入先CD) MAX買掛 " & _
		   "    ON M_店舗仕入先選択.企業CD = MAX買掛.企業CD AND M_店舗仕入先選択.仕入先CD = MAX買掛.仕入先CD" & _
		   " WHERE M_店舗.FCｵｰﾅｰ企業CD = " & agintKigyoCd & _
		   " GROUP BY M_企業.企業CD,M_仕入先.仕入先CD,M_仕入先.仕入先略称,MAX買掛.締年月日,M_企業仕入先.締日" & _	   
		   " ORDER BY M_企業.企業CD,M_仕入先.仕入先CD"		   

	'検索データの取得
	agShiiresakiResult = cfMkArraySearchData(xSql,aglngSiiesakiCnt,agstrSiiesakiMData,True)

	select case agShiiresakiResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
        agstrErrStr = "マスタに必要なデータがありません(企業・企業仕入先マスタ)"
		call asDatanone_HTML
		exit function
	case SQL_NG
	'Dbエラー時処理
        agstrErrStr = "データベースエラー(管理者に問い合わせてください)"
		call asErr_HTML
		exit function
	end select
	
	afSelKigyoM = True 
	
end function
%>

<%
Sub asSetShiharai()
'************************************************************************
'*  関数名　　: Sub asSet_Shiharai() 
'*  版数　　　: 001
'*  機能概要　: 検索条件部の支払日データセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/03/30 Ver 001 版数を001とする  by toho大森
'************************************************************************
	dim apstrYear_First		'年始め
	dim apstrYear_Last		'年終わり
    dim apstrYear_Now       '現在の年
    dim apstrMonth_Now      '現在の月
    dim apstrDay_Now        '現在の日
	
	'年月日セット
	apstrYear_First = DatePart("yyyy",dateadd("yyyy",-1,now))
	apstrYear_Last = DatePart("yyyy",dateadd("yyyy",1,now))
    apstrYear_Now = DatePart("yyyy",now)
    apstrMonth_Now = DatePart("m",now)
    apstrDay_Now = DatePart("d",now)

%>	
	<td noWrap width="220px" HEIGHT="26px" bgcolor="<% = Buying_TABLE_FIELD %>" align="left" colspan=2>
		<select size="1" id="Hattyubi_Year" name="selShiharaibi_Year" style="HEIGHT: 22px; WIDTH: 55px">
		<%
		for aglngIdx = apstrYear_First to  apstrYear_Last
			if cstr(aglngIdx) = cstr(apstrYear_Now) then
		%>
			    <option selected value="<%=aglngIdx%>"><%=aglngIdx%></option>
		<%
		    else
		%>        
		        <option value="<%=aglngIdx%>"><%=aglngIdx%></option>
		<%
		    end if
		next 
		%>
		</select>
		<label>年</label>
<%
	'月セット
%>
		<select size="1" id="Hattyubi_Month" name="selShiharaibi_Month" style="HEIGHT: 22px; WIDTH: 40px">
		<%
		for aglngIdx = 1 to  12
			if cstr(aglngIdx) = cstr(apstrMonth_Now) then
		%>
			    <option selected value="<%=aglngIdx%>"><%=aglngIdx%></option>
		<%
		    else
		%>        
		        <option value="<%=aglngIdx%>"><%=aglngIdx%></option>
		<%
		    end if
		next 
		%>
		</select>
		<label>月</label>
	</td>
<%
end sub
%>

<%
Sub asSetShiire()
'************************************************************************
'*  関数名　　: Sub asSetShiire() 
'*  版数　　　: 001
'*  機能概要　: 検索条件部の仕入先名セット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/03/30 Ver 001 版数を001とする  by toho大森
'************************************************************************

  Dim aplngIdx
%>	
	<td noWrap width="150px" bgcolor="<% = Buying_TABLE_FIELD %>" align="left">
		<select size="3" id="Shiiresaki" name="selShiiresaki" multiple style="WIDTH: 140px">
		<option selected value="0">選択なし</option>
		<%
		for aplngIdx = 0 to clng(ubound(xArray,2))
			%>
			<option value="<%=xArray(0,aplngIdx)%>"><%=xArray(1,aplngIdx)%></option>
			<%
		next 
		%>
		</select>
    </td>
<%
end sub
%>

<%
Sub asDatanone_HTML()
'************************************************************************
'*  関数名　　: Sub asDatanone_HTML() 
'*  版数　　　: 001
'*  機能概要　: データなしHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/03/30 Ver 001 版数を001とする  by toho大森
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoDataNone()
	{
		top.location.href = "Data_none.asp?errMsg=<% = agstrErrStr %>" 
	}
	-->
	</script>
	<body OnLoad="GotoDataNone();"></body>

<%
End Sub
%>

<%
Sub asErr_HTML()
'************************************************************************
'*  関数名　　: Sub asErr_HTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/03/30 Ver 001 版数を001とする  by toho大森
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "Data_none.asp?errMsg=<% = agstrErrStr %>"
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>

<%
End Sub
%>

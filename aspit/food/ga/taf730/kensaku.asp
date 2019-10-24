<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面表示
'*  備考　　　　　:
'*  更新履歴　	  : 2008/06/16 Rev 8.6.16 新規作成  by M.Iiduka
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
Dim aplngKigyoCd				'企業CD
Dim apintTenpoCd				'店舗CD

Dim apstrMstData()				'マスタ格納配列
Dim apintMstDataCnt				'マスタ件数
Dim apintTenpoKbn				'店舗区分
Dim apbooTenpoRes               '店舗検索結果
Dim apstrTenpoTbl()				'店舗格納配列
Dim apintTenpoCnt				'店舗件数

Dim apbooBumonRes			    '部門検索結果
Dim apstrBumonTbl()				'部門格納配列
Dim apintBumonCnt				'部門件数

Dim apstrDefDay				    '初期表示日付
Dim apintError					'ｴﾗｰ処理ｺｰﾄﾞ
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">

<script Language="JavaScript">
<!--
	//ﾌﾞﾗｳｻﾞの戻るﾎﾞﾀﾝを無効化
	history.forward();
-->
</script>

</head>

<%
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
'*  更新履歴　: 2008/06/16 Rev 8.6.16 新規作成  by M.Iiduka
'************************************************************************
	
	aplngKigyoCd = Session("wk_ComCD")
	apintTenpoCd = Session("wk_BrcCD")
	apintTenpoKbn = Session("wk_ComType")
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	apstrDefDay = Format(now,"yyyy/mm/dd")

	
	'データベース接続
	if cfConnectDatabase=false then
		exit sub
	end if

	'検索条件の売上分類Mﾃﾞｰﾀ取得
	if afGetUriage = false then
		call asErrorHTML
		exit sub
	end if
	
	'検索条件の店舗ﾃﾞｰﾀ取得
	if afGetTenpo = false then
		call asErrorHTML
		exit sub
	end if

	'検索条件の部門ﾃﾞｰﾀ取得
	if afGetBumon = false then
		call asErrorHTML
		exit sub
	end if
	
	'本部時のみ親子コンボ作成
	if apintTenpoKbn = "3" then
		
		cgstrSecondValueNm	= "valBumon"									'リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm	= "txtBumon"									'リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntBumon"									'リスト店舗毎カウント JAVA格納配列名
		call csMoveArray(apstrTenpoTbl,cgintFirst)							'配列セット(店舗)
		call csMoveArray(apstrBumonTbl,cgintSecond)						    '配列セット(部門)
		call csMakeSecondArray(apbooBumonRes,apintTenpoCnt,0,0,1,2)		    'Java配列セット
		call csResetSel
								
		call csChgSecondListValue()
		
	end if
	
	'曜日設定
	call asMakeDate
	
	'HTML作成
	call asMakeHTML
	
	call cfCloseDatabase
	
End Sub
%>

<%
function afGetUriage()
'************************************************************************
'*  関数名　　: function afGetUriage() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の売上分類ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/06/16 Rev 8.6.16 新規作成  by M.Iiduka
'************************************************************************
Dim xSql		'SQL文
Dim xIdx
Dim xstrMstData()    '店舗用売上分類マスタデータ配列
Dim xintMstaDataCnt  '店舗用売上分類マスタデータ件数

	afGetUriage = false
	
	'売上分類マスタ取得
	xSql = "select 店舗CD,部門CD,売上分類CD"
	xSql = xSql & " from M_売上分類"
	xSql = xSql & " where 企業CD=" & aplngKigyoCd
	if cint(apintTenpoKbn) = 4 then '店舗ログイン時
		xSql = xSql & " and 店舗CD=" & apintTenpoCd
	end if
	
	Select Case cfMkArraySearchData(xSql,xintMstaDataCnt,xstrMstData,false)

	case SQL_NG
	'ｴﾗｰ
		apintError = SQL_NG
		call csOutputLogTxt(err.number, "afGetUriage(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","taf730")	
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		apintError = 4
		exit function
	end select

	'部門売上分類が登録されているか
	'xSql = "select M_店舗.店舗CD from M_店舗 left join"
	'xSql = xSql & " (select 企業CD,店舗CD from M_売上分類 where 部門CD=0 group by 企業CD,店舗CD) a"
	'xSql = xSql & " on M_店舗.企業CD = a.企業CD and M_店舗.店舗CD = a.店舗CD left join"
	'xSql = xSql & " (select 企業CD,店舗CD from M_売上分類 where 部門CD<>0 group by 企業CD,店舗CD) b"
	'xSql = xSql & " on M_店舗.企業CD = b.企業CD and M_店舗.店舗CD = b.店舗CD"
	'xSql = xSql & " where M_店舗.企業CD=" & aplngKigyoCd & " and b.店舗CD is null"
	
	xSql = "select 店舗CD"
	xSql = xSql & " from M_売上分類"
	xSql = xSql & " where 企業CD=" & aplngKigyoCd & " and 部門CD<>0"
	xSql = xSql & " group by 店舗CD"
	
	Select Case cfMkArraySearchData(xSql,apintMstDataCnt,apstrMstData,false)

	case SQL_NG
	'ｴﾗｰ
		apintError = SQL_NG
		call csOutputLogTxt(err.number, "afGetUriage(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","taf730")	
		exit function
	end select
%>
	<script Language="JavaScript">
	<!--
		//店舗分類しか持たない店舗を配列に格納
		wkTBunruiTbl = new Array;
		<%for xIdx=0 to apintMstDataCnt - 1 %>
			wkTBunruiTbl[<%=xIdx%>] = "<% = apstrMstData(0,xIdx) %>"; //店舗CD
		<%next%>
	-->
	</script>
<%
	afGetUriage = true

End function
%>

<%
function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/06/16 Rev 8.6.16 新規作成  by M.Iiduka
'************************************************************************
Dim xSql		'SQL文

	afGetTenpo = false
	
	'店舗ﾏｽﾀからﾃﾞｰﾀ取得
	xSql = "select 店舗CD,店舗名称" 
	xSql = xSql & " from M_店舗"
	xSql = xSql & " where 企業CD=" & aplngKigyoCd
	xSql = xSql & "   and 店舗区分=0"  '店舗のみ
			   
	'自店舗の店舗区分が「店舗」場合のみ全店舗表示
	if cint(apintTenpoKbn) = 4 then
		xSql = xSql & " and 店舗CD=" & apintTenpoCd
	end if

	xSql = xSql & " order by 店舗CD" 
	
	apbooTenpoRes = cfMkArraySearchData(xSql,apintTenpoCnt,apstrTenpoTbl,false)
	select case apbooTenpoRes
	case SQL_NG
	'ｴﾗｰ
		apintError = SQL_NG
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","taf730")	
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		apintError = 1
		exit function
	case SQL_SUCCESS
	end select

	afGetTenpo = true

End function
%>

<%
function afGetBumon()
'************************************************************************
'*  関数名　　: function afGetBumon() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の部門ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/06/16 Rev 8.6.16 新規作成  by M.Iiduka
'************************************************************************
Dim xSql		'SQL文
Dim xIdx

	afGetBumon = false
	
	
	'部門ﾏｽﾀからﾃﾞｰﾀ取得
	xSql = "select 店舗CD,部門CD,部門名称" 
	xSql = xSql & " from M_部門"
	xSql = xSql & " where 企業CD=" & aplngKigyoCd
	
	'自店舗の店舗区分が「店舗」場合のみ全店舗分取得表示
	if cint(apintTenpoKbn) = 4 then
		xSql = xSql & " and 店舗CD=" & apintTenpoCd
	end if
	
	apbooBumonRes = cfMkArraySearchData(xSql,apintBumonCnt,apstrBumonTbl,false)
	select case apbooBumonRes
	case SQL_NG
	'ｴﾗｰ
		apintError = SQL_NG
		call csOutputLogTxt(err.number, "afGetBumon(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","taf730")	
		exit function	
	case SQL_SUCCESS

	end select

	afGetBumon = true

End function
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
'*  更新履歴　: 2008/06/16 Rev 8.6.16 新規作成  by M.Iiduka
'************************************************************************
Dim xIdx
Dim xDefYear
Dim xDefMonth
Dim xDefDay

	xDefYear=DatePart("yyyy",apstrDefDay)
	xDefMonth=DatePart("m",apstrDefDay)
	xDefDay=DatePart("d",apstrDefDay)

%>
	<!--HTML本文開始-->
	<body onload="afGetYoubi();<%if cint(apintTenpoKbn) = 3 then%>document.frmKensaku.selTenpoList.onchange();<%else%>afBumonDis(<%=apintTenpoCd%>);<%end if%>">
	<form action="meisai.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraMeisai">
	<!--検索条件ヘッダ-->
	<table ALIGN="center" WIDTH="400px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">

		<tr height="30px">
			<td WIDTH="60px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">売上日</font></td>
			<td WIDTH="240px" noWrap bgcolor="<% = SELL_TABLE_FIELD %>">
			<!--年セット-->
			<select size="1" name="selUriageYear" style="HEIGHT: 22px; WIDTH: 55px" onchange="afGetYoubi();">
<%			
			for xIdx = xDefYear-URIAGE_YEARRANGE to xDefYear
				if cint(xIdx) = cint(xDefYear) then %>
				    <option selected value=<%=xIdx%>><%=xIdx%></option>
<%				else %>        
			        <option value=<%=xIdx%>><%=xIdx%></option>
<%				end if
			next 
%>
			</select>年
		<!--月セット-->
			<select size="1" name="selUriageMonth" style="HEIGHT: 22px; WIDTH: 40px" onchange="afGetYoubi();">>
<%
			for xIdx = 1 to  12
				if cint(xIdx) = cint(xDefMonth) then %>
				    <option selected value=<%=cfZeroFmt(xIdx,2)%>><%=xIdx%></option>
<%				else %>        
			        <option value=<%=cfZeroFmt(xIdx,2)%>><%=xIdx%></option>
<%				end if
			next 
%>
			</select>月			
		<!--日セット-->
			<select size="1" name="selUriageDay" style="HEIGHT: 22px; WIDTH: 40px" onchange="afGetYoubi();">>
<%
			for xIdx = 1 to  31
				if cint(xIdx) = cint(xDefDay) then  %>
				    <option selected value=<%=cfZeroFmt(xIdx,2)%>><%=xIdx%></option>
<%				else  %>        
			        <option value=<%=cfZeroFmt(xIdx,2)%>><%=xIdx%></option>
<%				end if
			next 
%>
			</select>日&nbsp;<font id="idYoubiF"></font>&nbsp;		

			</td>
			<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
				<input type="button" value="入力リセット" style="WIDTH:100%" name="btnReset" 
				   onclick="reset();afGetYoubi();
							<%if cint(apintTenpoKbn) = 3 then%>
							csChgSecondListValue(
							frmKensaku.selBumonList,frmKensaku.selTenpoList.selectedIndex
							,null,false,true,valBumon,txtBumon,cntBumon);
							afBumonDis(frmKensaku.selTenpoList[0].value);
							<%end if%>"
				>
		    </td></tr>

    <%if cint(apintTenpoKbn) = 3 then  '本部ﾛｸﾞｲﾝ時%>
		<tr>
			<td WIDTH="60px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">店舗名</font>
			</td>
			<td width="*" HEIGHT="20px" bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2" nowrap>
				<select name="selTenpoList" style="WIDTH:100%" onchange="csChgSecondListValue(
				frmKensaku.selBumonList,frmKensaku.selTenpoList.selectedIndex
				,null,false,true,valBumon,txtBumon,cntBumon);afBumonDis(this.value);">
					<%call csMakeList(apstrTenpoTbl,0,1,0,false,apintTenpoCnt)%>
				</select>
			</td>
		</tr>
		<tr>
			<td WIDTH="60px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">部門名</font>
			</td>
			<td width="*" HEIGHT="20px" bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2" nowrap>
				<select size="4" multiple name="selBumonList" style="WIDTH:100%">
				<%if cint(apintTenpoKbn) = 3 then
					call csMakeList(apstrBumonTbl,1,2,0,true,apintBumonCnt)
				  end if%>
				</select>
			</td>
		</tr>
	<%else                             '店舗ﾛｸﾞｲﾝ時%>
		<input type="hidden" name="selTenpoList" value="<%=apintTenpoCd%>" colspan="2">
		<tr>
			<td WIDTH="60px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">部門名</font>
			</td>
			<td width="*" HEIGHT="20px" bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2" nowrap>
				<select size="4" multiple name="selBumonList" style="WIDTH:100%">
					<option value="NOSELECT" selected>選択無し</option>	
					<%for xIdx =0 to apintBumonCnt-1%>
						<option value="<%=apstrBumonTbl(1,xIdx)%>"><%=apstrBumonTbl(2,xIdx)%></option>
					<%next%>
				</select>
			</td>
		</tr>
	<%end if%>

	</table>
		<input type="hidden" name="hidPhase" value="0">
		<input type="hidden" name="hidTBunruiFlg" value="0">
		<input type="hidden" name="hidBumonCnt" value="<%=apintBumonCnt%>">
		<input type="hidden" name="hidSysYear" value="<% = DatePart("yyyy",now) %>">
		<input type="hidden" name="hidSysMonth" value="<% = DatePart("m",now) %>">
		<input type="hidden" name="hidSysDay" value="<% = DatePart("d",now) %>">
	</form>
<script language="javascript">
<!--
//部門DISABLED判定
function afBumonDis(xTenpoCd){
	var xCount=0;
	<%for xIdx=0 to apintMstDataCnt - 1 %>
		if (xTenpoCd==wkTBunruiTbl[<%=xIdx%>]){
			xCount = xCount + 1;
		}
	<%next%>
	if (xCount == 0){
		frmKensaku.selBumonList.disabled=true;
	}else{
		frmKensaku.selBumonList.disabled=false;
	}
}
-->
</script>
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
'*  更新履歴　: 2008/06/16 Rev 8.6.16 新規作成  by M.Iiduka
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		//top.location.href = "error.asp?errorCd=<% = apintError %>";
		parent.location.href = "error.asp?errorCd=<% = apintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>

<%
Sub asMakeDate()
'************************************************************************
'*  関数名　　: Sub asMakeDate() 
'*  版数　　　: 001
'*  機能概要　: 日付HTML作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/06/16 Rev 8.6.16 新規作成  by M.Iiduka
'************************************************************************
%>
<script Language="JavaScript">
<!--

//曜日名表示
function afGetYoubi()
{
	<% csGetDayname "document.frmKensaku.selUriageYear", _
					"document.frmKensaku.selUriageMonth", _
					"document.frmKensaku.selUriageDay","idYoubiF" %>
	return true;
}
//-->
</script>
<%
end sub
%>
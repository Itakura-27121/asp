<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ﾌｧｲﾙ名		: kesaku.asp
'*  版数			: 001
'*  機能概要		: 検索画面を表示
'*  備考			:
'*  更新履歴　　	: 2004/07/26 Ver 001 版数を001とする  by 山村
'************************************************************************

'◆ 変数宣言 ◆
Dim apFcOwnerKigyoCd		'FCｵｰﾅｰ企業CD(ﾛｸﾞｲﾝ企業)
		
Dim apstrKessanM			'決算月
Dim apstrKessanD			'決算日
Dim agintNendoFlg			'年度ﾌﾗｸﾞ
Dim agintGetudoFlg			'月度ﾌﾗｸﾞ
	
Dim apstrKigyoData()		'企業検索結果データ
Dim aglngKigyoCnt			'企業検索データ総数
Dim apstrKigyoResult		'検索結果フラグ
Dim apstrTenpoData()		'店舗検索結果データ
Dim aglngTenpoCnt			'店舗検索データ総数
Dim apstrTenpoResult		'検索結果フラグ


Dim apstrNendoS_Month		'初期表示範囲開始日(月)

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
//-->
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
'*  更新履歴　: 2004/07/26 Ver 001 版数を001とする  by 山村
'************************************************************************
	
	apFcOwnerKigyoCd   = Session("wk_ComCD")
	
	'DB接続
	if Not(cfConnectDatabase) then
		call asErrorHTML(99)
		exit sub
	end if
	
	'FC企業ﾏｽﾀの取得
	if Not(afGetKigyoM) then
		call cfCloseDatabase
		exit sub
	end if

	'検索条件の店舗ﾃﾞｰﾀ取得
	if Not(afGetTenpoM) then
		call cfCloseDatabase
		exit sub
	end if

	'HTML作成
	call asMakeHTML

	call cfCloseDatabase
	
End Sub
%>

<%
function afGetKigyoM()
'************************************************************************
'*  関数名　　	: afGetKigyoM() 
'*  版数　　　	: 001
'*  機能概要　	: 検索条件の企業データ取得
'*  引数　　　	: 無し
'*  戻り値　　	: True : 成功  False : 失敗
'*  備考　　　	: 
'*  更新履歴　	: 2004/05/18 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql 
	
	afGetKigyoM = false	'戻値初期化
	
	'SQL文作成
	xSql = "SELECT M_企業.企業CD,M_企業.企業略称,決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,売上初期日付 FROM M_企業"
	xSql = xSql & " INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & ") FC_店舗"
	xSql = xSql & " ON M_企業.企業CD=FC_店舗.企業CD"
	xSql = xSql & " LEFT JOIN M_企業修正" 
	xSql = xSql & " ON M_企業.企業CD=M_企業修正.企業CD" 
	xSql = xSql & " GROUP BY M_企業.企業CD,M_企業.企業略称,決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,売上初期日付" 
	xSql = xSql & " ORDER BY 1" 

	'検索データの取得
	apstrKigyoResult = cfMkArraySearchData(xSql,aglngKigyoCnt,apstrKigyoData,false)		
	select case apstrKigyoResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(10)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(99)
		exit function
	case SQL_SUCCESS
	end select

	'決算日を求める
	apstrKessanM = cfZeroFmt(apstrKigyoData(2,0),2)	'決算月
	apstrKessanD = cfZeroFmt(apstrKigyoData(3,0),2)	'決算日
	agintNendoFlg = cint(apstrKigyoData(4,0))		'年度ﾌﾗｸﾞ
	agintGetudoFlg = cint(apstrKigyoData(5,0))		'月度ﾌﾗｸﾞ

	if apstrKigyoData(6,0)="" or isNull(apstrKigyoData(6,0)) then
		apstrKigyoData(6,0) = 0
	end if

	'初期表示月度を検索
	call csGetGetudo(now,apstrKessanD,agintGetudoFlg,apstrNendoS_Month)
	
	afGetKigyoM = true	'戻値セット
	
end function
%>


<%
function afGetTenpoM()
'************************************************************************
'*  関数名　　	: afGetTenpoM() 
'*  版数　　　	: 001
'*  機能概要　	: 検索条件の店舗データ取得
'*  引数　　　	: 無し
'*  戻り値　　	: True : 成功  False : 失敗
'*  備考　　　	: 
'*  更新履歴		: 2004/07/27 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql	
	
	afGetTenpoM = false		'戻り値初期化
	
	'SQL文作成
	xSql = " SELECT 企業CD,店舗CD,店舗名称 FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & " AND 店舗区分=0"
	xSql = xSql & " ORDER BY 企業CD,店舗CD"

	'検索データの取得
	apstrTenpoResult = cfMkArraySearchData(xSql,aglngTenpoCnt,apstrTenpoData,false)		
	select case apstrTenpoResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(10)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(99)
		exit function
	end select
	
	afGetTenpoM = true		'戻り値セット
	
end function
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
'*  更新履歴		: 2004/07/27 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xIdx

	cgstrSecondValueNm	= "valTenpo"								'仕入先リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtTenpo"									'仕入先リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo"								'仕入先リスト店舗毎カウント JAVA格納配列名
	call csMoveArray(apstrKigyoData,cgintFirst)						'配列セット(企業)
	call csMoveArray(apstrTenpoData,cgintSecond)					'配列セット(店舗)
	call csMakeSecondArray(apstrTenpoResult,aglngKigyoCnt,0,0,1,2)	'Java配列セット

	call csChgSecondListValue
%>
	<!--HTML本文開始-->
	<body onload="csChgSecondListValue(frmKensaku.selTenpo,frmKensaku.hidKigyoCd.selectedIndex,null,false,false,valTenpo,txtTenpo,cntTenpo);">
	<form action="../gaf260/meisai.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraMeisai">
	<!--検索条件ヘッダ-->
	<table ALIGN="center" WIDTH="405px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td WIDTH="80px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap><font color="white">対象年月</font></td>
		<td WIDTH="*" HEIGHT="20px" bgcolor="<% = SELL_TABLE_FIELD %>" noWrap>
			<select size="1" name="selYear" style="HEIGHT: 20px; WIDTH: 55px">
				<%for xIdx = clng(left(apstrNendoS_Month,4)) to clng(left(apstrNendoS_Month,4))+1%>
					<%if cLng(xIdx) = cLng(right(apstrNendoS_Month,2)) then%>
						<option value="<% = xIdx %>" selected><%=xIdx%></option>
					<%else%>
						<option value="<% = xIdx %>"><%=xIdx%></option>
					<%end if%>
				<%next%>
			</select>年
			<select size="1" name="selMonth" style="HEIGHT: 20px; WIDTH: 40px">
				<%for xIdx = 1 to 12%>
					<%if xIdx = cInt(right(apstrNendoS_Month,2)) then%>
						<option value="<%=xIdx%>" selected><%=xIdx%></option>
					<%else%>
						<option value="<%=xIdx%>"><%=xIdx%></option>
					<%end if%>
				<%next%>
			</select>月度
		</td>
		<td WIDTH="80px" align="center" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
			<input type="button" value="入力リセット" style="WIDTH: 90px" id="reset1" name="btnReset" onclick="reset();csChgSecondListValue(frmKensaku.selTenpo,frmKensaku.hidKigyoCd.selectedIndex,null,false,false,valTenpo,txtTenpo,cntTenpo);"></td>
	</tr>
	<tr>
		<td WIDTH="80px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
			<font color="white">検索条件</font>
		</td>
		<td WIDTH="*" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap colspan="2">
			<input type="radio" value="1" name="rdoJyoken" onclick="afchangeJyoken(1);" checked>売上金額
			<input type="radio" value="2" name="rdoJyoken" onclick="afchangeJyoken(2);">客　数
		</td>
    </tr>
	<!--企業名-->
	<tr height="23px">
		<td nowrap bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">企業名(R)</font></td>
		<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
			<select size="1" id="KigyoCdList" name="hidKigyoCd" style="WIDTH:100%" align="left"
			 onchange="csChgSecondListValue(frmKensaku.selTenpo,this.selectedIndex,null,false,false,valTenpo,txtTenpo,cntTenpo)">
<%
		call csMakeList(apstrKigyoData,0,1,null,false,aglngKigyoCnt)
%>	
			</select></td></tr>
	<tr>
		<td nowrap bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">店舗名</font></td>
		<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
			<select size="1" id="TenpoCdList" name="selTenpo" style="WIDTH:100%" align="left">
			</select></td></tr>
	<tr>
		<td WIDTH="80px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
			<font color="white">月別予算</font></td>
		<td WIDTH="*" HEIGHT="20px" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap colspan="2">
			<table ALIGN="center" WIDTH="290px" BORDER="0" CELLSPACING="0" CELLPADDING="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
			<tr>
				<td align="right" WIDTH="75px" HEIGHT="20px" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap rowspan="2">
					<font id="idNengetuYosan">0</font></td>
				<td align="left" WIDTH="15px" HEIGHT="20px" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap rowspan="2">　</td>
				<td align="left" WIDTH="115px" HEIGHT="20px" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap rowspan="2"><font color="red">月別予算との差</font></td>
				<td align="left" WIDTH="*" HEIGHT="20px" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
					<font id="idNengetuYosansa">(&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;0)</font></td>
			</tr>
			<tr>
				<td align="left" WIDTH="*" HEIGHT="20px" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
					<font id="idNengetuYosansaRitu">(&nbsp;&nbsp;&nbsp;0.0%)</font></td>
			</tr>
			</table>		
    </tr>
	</table>
		<br>
		<center><u><font id="idYosanTani" color="red">金額はすべて千円単位の扱いとなります。</font></u></center>
		<input type="hidden" name="hidPhase" value="0">
	</form>
	<%call asEditJAVA%>
	</body>
	</html>
<%
End Sub
%>

<%
Sub asErrorHTML(pErr)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/25 Ver 001 版数を001とする  by 林田
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "../gaf260/error.asp?errorCd=<% = pErr %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>

<%
Sub asEditJAVA()
'************************************************************************
'*  関数名　　: asEditJAVA() 
'*  版数　　　: 001
'*  機能概要　: JAVA文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/30 Ver 1.0.0 版数を001とする  by 高松
'************************************************************************
%>
<script Language="JavaScript">
<!--

//検索画面に金額の単位を表示
function afchangeJyoken(apFlg){
var xStr;
	if (apFlg==1){
		xStr = "金額はすべて千円単位の扱いとなります。";
	}else{
		xStr = "";
	}
	idYosanTani.innerText = xStr;
}

//-->
</script>
<%
End Sub
%>


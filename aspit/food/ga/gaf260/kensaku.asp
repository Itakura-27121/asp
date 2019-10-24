<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ﾌｧｲﾙ名		    : kesaku.asp
'*  版数			: 001
'*  機能概要		: 検索画面を表示
'*  備考			:
'*  更新履歴　　	: 2001/10/30 Ver 001 版数を001とする  by 高松
'*       　　　　　 : 2008/03/04 Rev 8.3.4 値引予算対応  by 大庭
'*					: 2009/10/08 Rev 9.10.8 本年のデータ入力ができないバグ修正 by M.Iiduka
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
'変数宣言
Dim aglngKigyoCd				'所属企業ｺｰﾄﾞ
Dim aglngTenpoCd				'店舗ｺｰﾄﾞ
Dim agintError					'ｴﾗｰ処理ｺｰﾄﾞ

Dim agstrSysDate				'ｼｽﾃﾑ日付
Dim agstrDate_F					'対象期間FROM
Dim agstrDate_T					'対象期間TO
Dim agstrDate_F_N				'対象期間FROM
Dim agstrDate_T_N				'対象期間TO

Dim agstrKessanD				'決算日
Dim agstrKessanM				'決算月

Dim agintIndex					'ｶｳﾝﾀ
DIm agintNendoFlg				'年度フラグ
Dim agintGetudoFlg				'月度フラグ
Dim agstrNendo					'年度
Dim agstrGetudo					'月度

Dim agintKBN					'店舗区分
Dim agstrTenpoTbl()				'店舗保存配列
Dim agstrTenpoCnt				'店舗保存配列・件数

%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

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
'*  更新履歴　: 2001/10/30 Ver 001 版数を001とする  by 高松
'************************************************************************
	
	aglngKigyoCd   = Session("wk_ComCD")
	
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

	'HTML作成
	call asMakeHTML
	
End Sub
%>

<%
function afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/23 Ver 001 版数を001とする  by 高松
'************************************************************************
	Dim apstrSql				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
	Dim apstrNextDate           '次年システム日付
	Dim apstrNextGetudo         '次年月度
	Dim apstrNextNendo          '次年度
	Dim apstrDateG_F_N          '次年月度(FROM)
	Dim apstrDateG_T_N          '次年月度(TO)
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)
	apstrNextDate=Dateadd("yyyy",1,agstrSysDate)
	
	'決算月・決算日を抽出
	apstrSql = " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業" & _
			   " WHERE 企業CD=" & aglngKigyoCd

	Select Case cfMkArraySearchData(apstrSql,apintKensu,apstrData,true)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetHiduke(kensaku.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","gaf260")
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 1
		exit function
	case SQL_SUCCESS
	end select

	'年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ
	agintNendoFlg = apstrData(2,0)
	agintGetudoFlg = apstrData(3,0)
	
	'月・日の累計期間を算出するときに比較する
	agstrKessanM = right("00" & clng(apstrData(0,0)),2)
	agstrKessanD = right("00" & clng(apstrData(1,0)),2)
	
	'月度を検索
	agstrGetudo=cfChangeNengetudo(agstrSysDate,agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg)
	apstrNextGetudo=cfChangeNengetudo(apstrNextDate,agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg)
		
	'年度を検索
'	agstrNendo= cfGetTaisyoNendo(agstrGetudo,agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg)
'	apstrNextNendo = cfGetTaisyoNendo(apstrNextGetudo,agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg)

	agstrNendo= left(agstrGetudo,4)
	apstrNextNendo = left(apstrNextGetudo,4)
	
	call csChangeNendo(agstrNendo,right("00" & agstrKessanM,2),right("00" & agstrKessanD,2),agintNendoFlg,agintGetudoFlg,agstrDate_F,agstrDate_T)
	call csChangeNendo(apstrNextNendo,right("00" & agstrKessanM,2),right("00" & agstrKessanD,2),agintNendoFlg,agintGetudoFlg,agstrDate_F_N,agstrDate_T_N)

	'月度を検索
	'apstrNextGetudo=cfChangeNengetudo(apstrDateG_T_N,agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg)
	
	'call csChangeGetudo(apstrNextGetudo,right("00" & agstrKessanM,2),right("00" & agstrKessanD,2),agintNendoFlg,agintGetudoFlg,agstrDate_F_N,agstrDate_T_N)
	
	afGetHiduke = true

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
'*  更新履歴　: 2001/07/25 Ver 001 版数を001とする  by 林田
'************************************************************************
Dim apstrSql		'SQL文
Dim aplngIndex		'ﾙｰﾌﾟｶｳﾝﾀ

	afGetTenpo = false
	
	aglngTenpoCd = Session("wk_BrcCD")

	'店舗ｺｰﾄﾞが本部か店舗か判断	
	apstrSql = "SELECT 店舗区分 FROM M_店舗" & _
			   " WHERE 店舗CD=" & aglngTenpoCd & " and 企業CD = " & aglngKigyoCd 
 
	Select Case cfGetSearchData(apstrSql,agintKBN,true)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","gaf260")
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 2
		exit function
	case SQL_SUCCESS
	end select
	
	'店舗ﾏｽﾀからﾃﾞｰﾀ取得
	'店舗区分が「店舗」のみ
	apstrSql = " SELECT 店舗CD,店舗名称" & _
			   " FROM M_店舗" & _
			   " WHERE 企業CD=" & aglngKigyoCd & _
			   " AND 店舗区分=0"
			   
	'自店舗の店舗区分が「本部」の場合のみ全店舗表示
	if agintKBN = "0" then
		apstrSql = apstrSql & _
				   " AND 店舗CD=" & aglngTenpoCd
	end if

	apstrSql = apstrSql & _
		   " ORDER BY 店舗CD" 
	
	select case cfMkArraySearchData(apstrSql,agstrTenpoCnt,agstrTenpoTbl,True)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","gaf260")
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 2
		exit function
	case SQL_SUCCESS
	end select

	afGetTenpo = true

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
'*  更新履歴　: 2001/10/30 Ver 001 版数を001とする  by 高松
'*			  : 2009/10/08 Rev 9.10.8 年には"年度"ではなく本日年からセット by M.Iiduka
'************************************************************************
dim apintIdx
%>
	<!--HTML本文開始-->
	<body>
	<form action="meisai.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraMeisai">
	<!--検索条件ヘッダ-->
	<table ALIGN="center" WIDTH="405px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td WIDTH="80px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap><font color="white">対象年月</font></td>
		<td WIDTH="*" HEIGHT="20px" bgcolor="<% = SELL_TABLE_FIELD %>" noWrap>
			<select size="1" name="selYear" style="HEIGHT: 20px; WIDTH: 55px">
				<%for apintIdx = left(agstrSysDate,4) to left(Dateadd("yyyy",1,agstrSysDate),4)%>
					<%if cLng(apintIdx) = cLng(left(agstrSysDate,4)) then%>
						<option value="<% = apintIdx %>" selected><%=apintIdx%></option>
					<%else%>
						<option value="<% = apintIdx %>"><%=apintIdx%></option>
					<%end if%>
				<%next%>
			</select>年
			<select size="1" name="selMonth" style="HEIGHT: 20px; WIDTH: 40px">
				<%for apintIdx = 1 to 12%>
					<%if apintIdx = cInt(right(agstrGetudo,2)) then%>
						<option value='<%=apintIdx%>' selected><%=apintIdx%></option>
					<%else%>
						<option value='<%=apintIdx%>'><%=apintIdx%></option>
					<%end if%>
				<%next%>
			</select>月度
		</td>
		<td WIDTH="80px" align="center" bgcolor="<% = SELL_TABLE_FIELD %>"  nowrap>
			<input type="button" value="入力リセット" style="WIDTH: 90px" id="reset1" name="btnReset" 
				onclick="reset();"></td>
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
    <%if agintKBN = "1" then%>
	<tr>
		<td WIDTH="80px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
			<font color="white">店舗</font>
		</td>
		<td width="*" HEIGHT="20px" bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2" nowrap>
			<select size="1" name="selTenpo" style="HEIGHT:20px; WIDTH:220px">
				<%for apintIdx =0 to ubound(agstrTenpoTbl,2)%>
					<option value="<%=agstrTenpoTbl(0,apintIdx)%>"><%=agstrTenpoTbl(1,apintIdx)%></option>
				<%next%>
			</select>
		</td>
	</tr>
	<%end if%>
	<tr>
		<td WIDTH="80px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
			<font color="white">月別予算</font></td>
		<td WIDTH="*" HEIGHT="20px" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap colspan="2">
			<table ALIGN="center" WIDTH="290px" BORDER="0" CELLSPACING="0" CELLPADDING="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
			<tr>
				<td  align="right" WIDTH="75px" HEIGHT="20px" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap rowspan="2">
					<font id="idNengetuYosan">0</font></td>
				<td  align="left" WIDTH="15px" HEIGHT="20px" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap rowspan="2">　</td>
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
		<input type="hidden" name="hidKigyoCd" value="<%=aglngKigyoCd%>">
		<input type="hidden" name="hidTenpoCd" value="<%=aglngTenpoCd%>">
		<input type="hidden" name="hidintKBN" value="<%=agintKBN %>">
		<input type="hidden" name="hidKessanM" value="<%=agstrKessanM%>">
		<input type="hidden" name="hidKessanD" value="<% = agstrKessanD %>">
		<input type="hidden" name="hidNendoFlg" value="<%=agintNendoFlg%>">
		<input type="hidden" name="hidGetudoFlg" value="<%=agintGetudoFlg%>">
		<input type="hidden" name="hidPhase" value="0">
		<input type="hidden" name="hidProcId" value="<% =SESSION("PROCID") %>">
	</form>
	<%call asEditJAVA%>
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
'*  更新履歴　: 2001/07/25 Ver 001 版数を001とする  by 林田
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


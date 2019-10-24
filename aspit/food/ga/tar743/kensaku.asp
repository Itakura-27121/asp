<%@ Language=VBScript %><% Option Explicit %>
<%
'*************************************************************************
'*  ﾌｧｲﾙ名		　　: kesaku.asp
'*  版数			: 001
'*  機能概要		: 検索画面を表示
'*  備考			:
'*  更新履歴　　	: 2008/06/16 Rev 8.6.16　新規作成 by 大庭
'*  　　　　		: 2011/08/19 Rev 11.8.19 新売上管理対応  by 橋本
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<%
'変数宣言
Dim aplngKigyoCd				'所属企業ｺｰﾄﾞ
Dim aplngTenpoCd				'店舗ｺｰﾄﾞ

Dim apstrSysDate				'システム日付

Dim apstrDefDay					'システム日付-xTemp日(日)
Dim apstrDefGatsudo				'システム日付-xTemp日(月度)
Dim apstrDefGatsudoFr           '月度開始日

Dim apintGetudoFlg				'月度ﾌﾗｸﾞ
Dim apintKessanD				'決算日

Dim apintTenpoKbn				'店舗区分（0:店舗 1:本部 2:配送部門）
Dim agstrTenpoDataTbl()			'店舗保存配列
Dim agstrTenpoDataCnt			'店舗保存配列・件数

Dim agstrChikuDataTbl()			'地区保存配列
Dim agstrChikuDataCnt			'地区保存配列・件数
Dim apstrKitenbi			'基点日	
Dim apstrGetudo

Dim agstrChikuBunDataTbl()			'分類保存配列
Dim agstrChikuBunDataCnt			'分類保存配列・件数
dim apstrSvrUserId                  'ユーザＩＤ

Dim apstrAllKigyoTenpoCd'全抽出店舗データ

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
'*  更新履歴　: 2008/06/16 Rev 8.6.16　新規作成 by 大庭
'************************************************************************
	
	aplngKigyoCd  = ccur(Session("wk_ComCD"))
	aplngTenpoCd  = clng(Session("wk_BrcCD"))
	apstrSvrUserId = Session("LogonId")
	
	apintTenpoKbn = request("hidTenpoKbn")
	apstrSysDate  = Format(now,"yyyy/mm/dd")	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)

	'データベース接続
	if not cfConnectDatabase then
		call asErrorHTML(SQL_NG)
		exit sub
	end if
	
		'検索条件の日付ﾃﾞｰﾀ取得
		if (afGetHiduke=false) then
			exit sub
		end if
		
	'本部ログイン時のみ
	if apintTenpoKbn = 1 then
	


	
		'検索条件の店舗ﾃﾞｰﾀ取得
		if (afGetTenpo=false) then
			exit sub
		end if
	
		'検索条件の地区ﾃﾞｰﾀ取得
		if (afGetChiku=false) then
			exit sub
		end if

		'分類存在チェック
		if (afGetbunrui=false) then
			exit sub
		end if
		
	end if
	
	'データベース切断
	call cfCloseDatabase

	'HTML作成
	call asEditHTML
	
End Sub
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
'*  更新履歴　: 2008/06/16 Rev 8.6.16　新規作成 by 大庭
'************************************************************************
Dim xSql
Dim xIdx

	afGetTenpo = false
	
	'本部ﾛｸﾞｲﾝ時のみ、店舗ﾏｽﾀからﾃﾞｰﾀ取得
	if apintTenpoKbn = "1" then
		
	
	'xSql = "SELECT M_店舗.店舗CD,M_店舗.店舗名称 FROM M_店舗 "
    'xSql = xSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	'xSql = xSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
	'xSql = xSql & " WHERE M_店舗.企業CD=" & aplngKigyoCd  
	'xSql = xSql & " AND 店舗区分=0 "
	'xSql = xSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	'xSql = xSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	'xSql = xSql & " ELSE '9999/99/99' END)>='" & apstrKitenbi & "'"
				
		Select Case cfGetTenpoSVR(aplngKigyoCd, apstrSvrUserId, apstrKitenbi, 0, agstrTenpoDataCnt, agstrTenpoDataTbl, false)
		case SQL_NG
		'ｴﾗｰ
			call asErrorHTML(SQL_NG)
			call csOutputLogTxt(err.number, "afGetTenpo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tar740")
			exit function
		case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
			call asErrorHTML(2)
			exit function
		case SQL_SUCCESS
		end select
	
	end if
	
		'全取得企業CD+店舗CDのCSVを生成
	apstrAllKigyoTenpoCd = ""
	For xIdx = 0 To agstrTenpoDataCnt-1
		If apstrAllKigyoTenpoCd <> "" Then
			apstrAllKigyoTenpoCd = apstrAllKigyoTenpoCd & ","
		End If
		apstrAllKigyoTenpoCd = apstrAllKigyoTenpoCd & CStr(agstrTenpoDataTbl(0,xIdx))
	Next	
	
	
	
	afGetTenpo = true

End function
%>
<%
function afGetbunrui()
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

	afGetbunrui = false
	
	'売上分類マスタ取得
	xSql = "select 店舗CD,部門CD,売上分類CD"
	xSql = xSql & " from M_売上分類"
	xSql = xSql & " where 企業CD=" & aplngKigyoCd
	if cint(apintTenpoKbn) = 4 then '店舗ログイン時
		xSql = xSql & " and 店舗CD=" & aplngTenpoCd
	end if
	
	Select Case cfMkArraySearchData(xSql,xintMstaDataCnt,xstrMstData,false)

	case SQL_NG
	'ｴﾗｰ
			call asErrorHTML(SQL_NG)
			call csOutputLogTxt(err.number, "afGetTenpo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tar740")
			exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
			call asErrorHTML(5)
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
	
	Select Case cfMkArraySearchData(xSql,agstrChikuBunDataCnt,agstrChikuBunDataTbl,false)

	case SQL_NG
	'ｴﾗｰ
			call asErrorHTML(SQL_NG)
			call csOutputLogTxt(err.number, "afGetTenpo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tar740")
			exit function

	end select

	afGetbunrui = true

End function
%>
<%
function afGetChiku()
'************************************************************************
'*  関数名　　: function afGetChiku() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の地区ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/06/16 Rev 8.6.16　新規作成 by 大庭
'************************************************************************
Dim xSql
Dim xIdx

	afGetChiku = false
	
	'本部ﾛｸﾞｲﾝ時のみ、店舗ﾏｽﾀからﾃﾞｰﾀ取得
	if apintTenpoKbn = "1" then
		
		'xSql = " SELECT 地区CD, 地区名称 "
		'xSql = xSql & "from M_地区 "
		'xSql = xSql & "where 企業CD=" & aplngKigyoCd 
		'xSql = xSql & "order by 地区CD"

	xSql = "select right('0000000' + convert(varchar,M_地区.企業CD),8) + right('000'+convert(varchar,M_地区.地区CD),4) as 地区CD, "
	xSql = xSql & " 地区名称, "
	xSql = xSql & " case when M_地区.企業CD = " &  aplngKigyoCd 
	xSql = xSql & "   then 0  "
	xSql = xSql & "   else M_地区.企業CD end as 企業CD"
	xSql = xSql & " from M_地区"
	xSql = xSql & " inner join M_店舗 "
	xSql = xSql & " on M_地区.企業CD = M_店舗.企業CD"
	xSql = xSql & " and M_地区.地区CD = M_店舗.地区CD"
	xSql = xSql & " inner join "
	xSql = xSql & "  (select 企業CD,店舗CD from M_SVR担当店舗 "
	xSql = xSql & " where ﾛｸﾞｲﾝ企業CD = " & aplngKigyoCd 
	xSql = xSql & " and ﾛｸﾞｲﾝﾕｰｻﾞID = '" & Session("LogonID") & "'"
	xSql = xSql & " ) as M_SVR担当店舗"
	xSql = xSql & " on M_SVR担当店舗.企業CD = M_店舗.企業CD"
	xSql = xSql & " and M_SVR担当店舗.店舗CD = M_店舗.店舗CD"
	xSql = xSql & " group by M_地区.地区CD, 地区名称, M_地区.企業CD"
	xSql = xSql & " order by 企業CD,M_地区.地区CD"



		select case cfMkArraySearchData(xSql,agstrChikuDataCnt,agstrChikuDataTbl,false)
		case SQL_NG
		'ｴﾗｰ
			call asErrorHTML(SQL_NG)
			call csOutputLogTxt(err.number, "afGetChiku(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tar740")
			exit function
		case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
			call asErrorHTML(2)
			exit function
		case SQL_SUCCESS
		end select
	
	end if
		'response.write "→" & xSql 
		'response.end
	
	afGetChiku = true

End function
%>

<%
function afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 月度、初期日付のデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/06/16 Rev 8.6.16　新規作成 by 大庭
'************************************************************************
	Dim xSql		
	Dim xDataTbl()	
    Dim xTemp
	Dim xCol
	Dim xTo
	
	xSql = "select 決算日,月度ﾌﾗｸﾞ,isnull(売上初期日付,0),isnull(店舗売上初期日付,0) "
	xSql = xSql & "from M_企業 "
	xSql = xSql & "left join M_企業修正 "
	xSql = xSql & "  on M_企業.企業CD=M_企業修正.企業CD "
	xSql = xSql & "where M_企業.企業CD=" & aplngKigyoCd 

	Select Case cfMkArraySearchData(xSql,xTemp,xDataTbl,false)
	case SQL_NG
	'ｴﾗｰ
		call asErrorHTML(SQL_NG)
		call csOutputLogTxt(err.number, "afInsWorkTbl(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tar740")
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		call asErrorHTML(1)
		exit function
	case SQL_SUCCESS
	end select
		
	apintKessanD   = xDataTbl(0,0) '決算日
	apintGetudoFlg = xDataTbl(1,0) '月度ﾌﾗｸﾞ
	
	'月度を検索
	Call csGetGetudo(apstrSysDate,apintKessanD,apintGetudoFlg,apstrGetudo)
		
	Call csGetGetudoDate(apstrGetudo,apintKessanD,apintGetudoFlg,apstrKitenbi,xTo)
	

	'初期表示日付を算出
	if apintTenpoKbn = "1" then
		xCol = 2
	else
		xCol = 3
	end if
		
	'初期対象日
	apstrDefDay = Format(DateAdd("d",-1*cint(xDataTbl(xCol,0)),apstrSysDate),"yyyy/mm/dd")
	
	'初期月度
	call csGetGetudo(apstrDefDay,apintKessanD,apintGetudoFlg,apstrDefGatsudo)
	
	'初期月度開始日
	call csGetGetudoDate(apstrDefGatsudo,apintKessanD,apintGetudoFlg,apstrDefGatsudoFr,xTemp)
	
	afGetHiduke = true

End function
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/06/16 Rev 8.6.16　新規作成 by 大庭
'************************************************************************
Dim xIdx
%>
	<!--HTML本文開始-->
	<body onload="asjGetCooKie();afGetYoubiToday();">
	<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraPreview">
	
	<table ALIGN="center" WIDTH="530px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>" bgcolor="<% = SELL_TABLE_FIELD %>">

	<tr>
		<td WIDTH="80px" bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">対象日</font>
		</td>
		
		<td WIDTH="" colspan="2">
			<select name="selTodayY" style="WIDTH:55px" onchange="afGetYoubiToday();">
				<%for xIdx= cint(left(apstrSysDate,4))-2 to left(apstrSysDate,4) %>
					<%if xIdx = cint(left(apstrDefDay,4)) then%>
						<option value="<%=xIdx%>" selected><%=xIdx%></option>
					<%else%>
						<option value="<%=xIdx%>"><%=xIdx%></option>
					<%end if%> 
				<%next%>
			</select>年
			<select name="selTodayM" style="WIDTH:40px" onchange="afGetYoubiToday();">
				<%for xIdx= 1 to 12 %>
					<%if xIdx = cint(mid(apstrDefDay,6,2)) then%>
						<option value="<%=xIdx%>" selected><%=xIdx%></option>
					<%else%>
						<option value="<%=xIdx%>"><%=xIdx%></option>
					<%end if%> 
				<%next%>
			</select>月
			<select name="selTodayD" style="WIDTH:40px" onchange="afGetYoubiToday();">
				<%for xIdx= 1 to 31 %>
					<%if xIdx = cint(mid(apstrDefDay,9,2)) then%>
						<option value="<%=xIdx%>" selected><%=xIdx%></option>
					<%else%>
						<option value="<%=xIdx%>"><%=xIdx%></option>
					<%end if%> 
				<%next%>
			</select>日
			<font id='idYoubiToday'></font>
		</td>	
		<td align="center">
			<input type="button" value="入力リセット" style="WIDTH: 100px" id="reset1" name="btnReset" 
				onclick="reset();asjGetCooKie();afGetYoubiToday()">
		</td>
	</tr>
	<tr>
		<td bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">集計期間指定</font>
		</td>
		<td colspan="4">
			<input type="radio" value="0" name="rdoHidukeShitei" onclick="afInnerHTML(0);" checked>月度指定
			<input type="radio" value="1" name="rdoHidukeShitei" onclick="afInnerHTML(1);">日付範囲指定
		</td>
	</tr>
    <tr>
		<td bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">集計期間</font>
		</td>
		<td WIDTH="350px" colspan="4" id="idTaisyo"></td>
	</tr>
	<%if apintTenpoKbn = "1" then '本部ﾛｸﾞｲﾝ時のみ%>	
	<tr>
		<td bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">集計区分</font>
		</td>
		<td colspan="1">
			<input type="radio" value="0" name="rdoSyukei" onclick="asjTenpoDisabled(this.value)" checked>集計なし
			<input type="radio" value="1" name="rdoSyukei" onclick="asjTenpoDisabled(this.value)">集計あり
		</td>
		<td bgcolor="<% = SELL_TABLE_TITLE %>" WIDTH="80px">
			<font color="white">改頁区分</font>
		</td>
		<td colspan="1">
			<input type="radio" value="0" name="rdoPage" checked>改頁なし
			<input type="radio" value="1" name="rdoPage">改頁あり
		</td>		
	</tr>
	<tr>
		<td bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">地区名</font>
		</td>
		<td colspan="1">
			<select name="selChiku" style="WIDTH: 100%" multiple size="3">
				<option selected value="NOSELECT">選択なし</option>
			<%for xIdx=0 to agstrChikuDataCnt-1%>
				<option value="<% = agstrChikuDataTbl(0,xIdx)%>"><% = agstrChikuDataTbl(1,xIdx) %></option>
			<%next%>
			</select>
		</td>
		<td bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">店舗名</font>
		</td>
		<td colspan="1">
			<select name="selTenpo" style="WIDTH: 100%" multiple size="3">
				<option selected value="NOSELECT">選択なし</option>
			<%for xIdx=0 to agstrTenpoDataCnt-1%>
				<option value="<% = agstrTenpoDataTbl(0,xIdx)%>"><% = agstrTenpoDataTbl(1,xIdx) %></option>
			<%next%>
			</select>
		</td>		
	</tr>	
	<%else%>
		<input type="hidden" name="selTenpo" value="<%=aplngTenpoCd%>">
		<input type="hidden" name="selChiku" value="NOSELECT">
		<input type="hidden" name="rdoPage"  value="0">
		<input type="hidden" name="rdoSyukei"value="0">

	<%end if%>		
		
	</table>
	<input type="hidden" name="hidAllKigyoTenpoCd" value="<% = apstrAllKigyoTenpoCd%>">	
	<input type="hidden" name="hidGatsudoFlg" value="<%=apintGetudoFlg%>">
	<input type="hidden" name="hidKessanD"    value="<%=apintKessanD%>">

	</form>
	</body>

	</html>
	
<%

	call asEditJavaScript

End Sub
%>

<%
Sub asEditJavaScript()
'************************************************************************
'*  関数名　　: Sub asEditJavaScript() 
'*  版数　　　: 001
'*  機能概要　: JavaScript作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/06/16 Rev 8.6.16　新規作成 by 大庭
'************************************************************************
Dim xIdx
%>
<script Language="JavaScript">
<!--

//集計区分による店舗のDisabled制御
function asjTenpoDisabled(vVal){
	if (vVal==0){
		frmKensaku.selTenpo.disabled=false;
	}else{
		frmKensaku.selTenpo.disabled=true;
	}
}

//集計期間InnerHtml切替
function afInnerHTML(vFlg)
{
	var xHtml;
	var xOnchange;

	if (vFlg==1) {
		xOnchange="onchange='afGetYoubiKikanFr();afGetYoubiKikanTo();'";
	}

	if (vFlg==0){
	//月度
		xHtml = "<select name='selKikanY' style='HEIGHT:20px; WIDTH:55px' " + xOnchange + ">";
		<% for xIdx = cint(left(apstrSysDate,4)) - 2 to cint(left(apstrSysDate,4)) %>
			xHtml = xHtml + "<option value='<%=xIdx%>'><%=xIdx%></option>";
		<% next %>	
		xHtml = xHtml + "</select>年&nbsp;";
		xHtml = xHtml + "<select name='selKikanM' style='HEIGHT:20px; WIDTH:40px' " + xOnchange + ">";
		<% for xIdx = 1 to 12 %>
			xHtml = xHtml + "<option value='<%=xIdx%>'><%=xIdx%></option>";
		<% next %>			
		xHtml = xHtml + "</select>月度";
	}else{
	
	//日付Fr
		xHtml = "<select name='selKikanFrY' style='HEIGHT:20px; WIDTH:55px' " + xOnchange + ">";
		<% for xIdx = cint(left(apstrSysDate,4)) - 2 to cint(left(apstrSysDate,4)) %>
			xHtml = xHtml + "<option value='<%=xIdx%>'><%=xIdx%></option>";
		<% next %>	
		xHtml = xHtml + "</select>年&nbsp;";
		xHtml = xHtml + "<select name='selKikanFrM' style='HEIGHT:20px; WIDTH:40px' " + xOnchange + ">";
		<% for xIdx = 1 to 12 %>
			xHtml = xHtml + "<option value='<%=xIdx%>'><%=xIdx%></option>";
		<% next %>		
		xHtml = xHtml + "</select>月&nbsp;";
		xHtml = xHtml + "<select name='selKikanFrD' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + xOnchange + ">";
		<%	for xIdx = 1 to 31 %>
			xHtml = xHtml + "<option value='<%=xIdx%>'><%=xIdx%></option>";
		<%	next %>
		xHtml = xHtml + "</select>日&nbsp;<font id='idYoubiKikanFr'></font>";
		xHtml = xHtml + "&nbsp;～　<br>";	
	//日付To	
		xHtml = xHtml + "<select name='selKikanToY' style='HEIGHT:20px; WIDTH:55px' " + xOnchange + ">";
		<% for xIdx = cint(left(apstrSysDate,4)) - 2 to cint(left(apstrSysDate,4)) %>
			xHtml = xHtml + "<option value='<%=xIdx%>'><%=xIdx%></option>";
		<% next %>	
		xHtml = xHtml + "</select>年&nbsp;";
		xHtml = xHtml + "<select name='selKikanToM' style='HEIGHT:20px; WIDTH:40px' " + xOnchange + ">";
		<% for xIdx = 1 to 12 %>
			xHtml = xHtml + "<option value='<%=xIdx%>'><%=xIdx%></option>";
		<% next %>		
		xHtml = xHtml + "</select>月&nbsp;";
		xHtml = xHtml + "<select name='selKikanToD' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + xOnchange + ">";
		<%	for xIdx = 1 to 31 %>
			xHtml = xHtml + "<option value='<%=xIdx%>'><%=xIdx%></option>";
		<%	next %>
		xHtml = xHtml + "</select>日&nbsp;<font id='idYoubiKikanTo'></font>";
	}

	idTaisyo.innerHTML=xHtml;
	
	//初期値セット
	if (vFlg==0){
		frmKensaku.selKikanY.value=<% = left(apstrDefGatsudo,4) %>;
		frmKensaku.selKikanM.value=<% = mid(apstrDefGatsudo,6,2) %>;
	}else{
		frmKensaku.selKikanFrY.value=<% = left(apstrDefGatsudoFr,4) %>;
		frmKensaku.selKikanFrM.value=<% = mid(apstrDefGatsudoFr,6,2) %>;
		frmKensaku.selKikanFrD.value=<% = mid(apstrDefGatsudoFr,9,2) %>;
		frmKensaku.selKikanToY.value=<% = left(apstrDefDay,4) %>;
		frmKensaku.selKikanToM.value=<% = mid(apstrDefDay,6,2) %>;
		frmKensaku.selKikanToD.value=<% = mid(apstrDefDay,9,2) %>;
		
	
	
		afGetYoubiKikanFr();
		afGetYoubiKikanTo();
	}
}

//曜日表示;対象日
function afGetYoubiToday(){
	<% csGetDayname "frmKensaku.selTodayY", "frmKensaku.selTodayM", "frmKensaku.selTodayD", "idYoubiToday" %>
	return true;
}

//曜日表示;集計期間 日付/From 
function afGetYoubiKikanFr(){
	<% csGetDayname "frmKensaku.selKikanFrY", "frmKensaku.selKikanFrM", "frmKensaku.selKikanFrD", "idYoubiKikanFr" %>
	return true;
}

//曜日表示;集計期間 日付/To
function afGetYoubiKikanTo(){
	<% csGetDayname "frmKensaku.selKikanToY", "frmKensaku.selKikanToM", "frmKensaku.selKikanToD", "idYoubiKikanTo" %>
	return true;
}

//クッキー値取得
function asjGetCooKie(){
	
	//日付指定ラジオ
	var xHiduke = csGetCookie("DefHiduke")
	if (xHiduke=="" || xHiduke==0){
		frmKensaku.rdoHidukeShitei[0].checked = true;
		afInnerHTML(0);
	}else{
		frmKensaku.rdoHidukeShitei[1].checked = true;
		afInnerHTML(1);
	}
  <%if apintTenpoKbn = "1" then '本部ﾛｸﾞｲﾝ時のみ%>
	//集計ラジオ
	var xSyukei = csGetCookie("DefSyukei")
	if (xSyukei=="" || xSyukei==0){
		frmKensaku.rdoSyukei[0].checked = true;
		asjTenpoDisabled(0);		
	}else{
		frmKensaku.rdoSyukei[1].checked = true;
		asjTenpoDisabled(1);		
	}

	//改頁ラジオ	
	var xPage = csGetCookie("DefPage")
	if (xPage=="" || xPage==0){
		frmKensaku.rdoPage[0].checked = true;
	}else{
		frmKensaku.rdoPage[1].checked = true;
	}	
  <%end if%>
}

//クッキーセット
function asjSetCookie(){
	//日付指定ラジオ
	if (frmKensaku.rdoHidukeShitei[0].checked == true){
		csSetCookie('DefHiduke',frmKensaku.rdoHidukeShitei[0].value);
	}else{
		csSetCookie('DefHiduke',frmKensaku.rdoHidukeShitei[1].value);
	}
  <%if apintTenpoKbn = "1" then '本部ﾛｸﾞｲﾝ時のみ%>
	//集計ラジオ	
	if (frmKensaku.rdoSyukei[0].checked == true){
		csSetCookie('DefSyukei',frmKensaku.rdoSyukei[0].value);
	}else{
		csSetCookie('DefSyukei',frmKensaku.rdoSyukei[1].value);
	}
	//改頁ラジオ	
	if (frmKensaku.rdoPage[0].checked == true){
		csSetCookie('DefPage',frmKensaku.rdoPage[0].value);
	}else{
		csSetCookie('DefPage',frmKensaku.rdoPage[1].value);
	}
  <%end if%>
}

//入力チェック
function asjNyuryokuChk(){

    //対象日
	<% csChkDate "frmKensaku.selTodayY", "frmKensaku.selTodayM", "frmKensaku.selTodayD" %>
	if (afjSysDateCompare(frmKensaku.selTodayY.value,frmKensaku.selTodayM.value, frmKensaku.selTodayD.value,frmKensaku.selTodayY)==false){return false;}
	
	//集計期間	
	if (frmKensaku.rdoHidukeShitei[0].checked == true){	
		if (afjSysGatsudoCompare(frmKensaku.selKikanY.value,frmKensaku.selKikanM.value,frmKensaku.selKikanY)==false){return false;}
	}else{
		<% csChkDate "frmKensaku.selKikanFrY", "frmKensaku.selKikanFrM", "frmKensaku.selKikanFrD" %>
		<% csChkDate "frmKensaku.selKikanToY", "frmKensaku.selKikanToM", "frmKensaku.selKikanToD" %>
		if (afjSysDateCompare(frmKensaku.selKikanToY.value,frmKensaku.selKikanToM.value, frmKensaku.selKikanToD.value,frmKensaku.selKikanToY)==false){return false;}
		<% csDatecompare "frmKensaku.selKikanFrY", "frmKensaku.selKikanFrM", "frmKensaku.selKikanFrD", _
						 "frmKensaku.selKikanToY", "frmKensaku.selKikanToM", "frmKensaku.selKikanToD" %>
		if (afjRangeChk(frmKensaku.selKikanFrY.value,frmKensaku.selKikanFrM.value, frmKensaku.selKikanFrD.value,
						frmKensaku.selKikanToY.value,frmKensaku.selKikanToM.value, frmKensaku.selKikanToD.value,frmKensaku.selKikanFrY)==false){return false;}
	
	}
  <%if apintTenpoKbn = "1" then '本部ﾛｸﾞｲﾝ時のみ%>
  	if (frmKensaku.selChiku.selectedIndex ==-1){
		alert("地区を選択してください");
		return false;
	}
	if (frmKensaku.selTenpo.selectedIndex ==-1){
		alert("店舗を選択してください");
		return false;
	}
  <%end if%>
	return true;
}

//日付未来チェック
function afjSysDateCompare(vYear,vMonth,vDay,vSel)
{
	var xDate
	
	if (vMonth.length == 1){vMonth = "0" + vMonth;}
	if (vDay.length == 1){vDay = "0" + vDay;}
	
	xDate = vYear + "/" + vMonth + "/" + vDay

	//大小比較
	if (xDate > '<%=apstrSysDate%>'){
		alert("未来の日付は入力できません");
		vSel.focus();
		return false;
	}
	return true;
}

//月度未来チェック
function afjSysGatsudoCompare(vYear,vMonth,vSel)
{
	var xGatsudo
	
	if (vMonth.length == 1){vMonth = "0" + vMonth;}
	
	xGatsudo = vYear + "/" + vMonth

	//大小比較
	if (xGatsudo > '<%=apstrDefGatsudo%>'){
		alert("未来の月度は入力できません");
		vSel.focus();
		return false;
	}
	return true;
}

//集計期間　1年以上NG
function afjRangeChk(vYearFr,vMonthFr,vDayFr,vYearTo,vMonthTo,vDayTo,vSel)
{
	var xDateFr
	var xDateTo
	
	vYearFr = parseInt(vYearFr) + 1
	if (vMonthFr.length == 1){vMonthFr = "0" + vMonthFr;}
	if (vDayFr.length == 1){vDayFr = "0" + vDayFr;}
	xDateFr = vYearFr + "/" + vMonthFr + "/" + vDayFr
	
	if (vMonthTo.length == 1){vMonthTo = "0" + vMonthTo;}
	if (vDayTo.length == 1){vDayTo = "0" + vDayTo;}
	xDateTo = vYearTo + "/" + vMonthTo + "/" + vDayTo
	
	if(xDateFr<=xDateTo){
		alert("1年以上の範囲は指定できません")
		vSel.focus();
		return false;
	}
	return true;
}
//-->
</script>
<%
	call csGetCookie
	call csSetCookie
	
end sub
%>

<%
Sub asErrorHTML(ByVal vErrCd)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/06/16 Rev 8.6.16　新規作成 by 大庭
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		//top.location.href = "error.asp?errorCd=<%= vErrCd %>";
		parent.location.href = "../tar740/error.asp?errorCd=<% = vErrCd %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
	
<%
End Sub
%>

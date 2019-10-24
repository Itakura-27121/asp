<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ﾌｧｲﾙ名		: kesaku.asp
'*  版数		: 001
'*  機能概要	: 検索画面を表示
'*  備考		:
'*  更新履歴　　: 2001/09/20 Ver 001 版数を001とする  by 宮城
'*              : 2007/02/19 Rev 7.2.19 決算日などの設定による年選択の不具合に対応 by 安倍
'*              : 2009/10/05 Rev 9.10.5 閉店店舗対応、検索ウィンドウ追加 by 鈴木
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
	'変数宣言
	Dim aplngKigyoCd		'所属企業ｺｰﾄﾞ
	Dim apintErrorCd		'ｴﾗｰ処理ｺｰﾄﾞ

	Dim apstrSysDate		'ｼｽﾃﾑ日付
	Dim apstrDateN_F		'対象期間FROM
	Dim apstrDateN_T		'対象期間TO
	Dim apstrDateG_F		'対象期間月度FROM
	Dim apstrDateG_T		'対象期間月度TO
	Dim apstrDateP_F		'対象期間先月度FROM
	Dim apstrDateP_T		'対象期間先月度TO

	Dim apstrKessanD		'決算日
	Dim apstrKessanM		'決算月

	DIm apintNendoFlg		'年度フラグ
	Dim apintGetudoFlg		'月度フラグ
	Dim apstrNendo			'年度
	Dim apstrGetudo			'月度

	Dim apintLoginKbn		'店舗区分
	Dim apstrTenpoDataTbl()	'店舗保存配列
	Dim apstrTenpoDataCnt	'店舗保存配列・件数
	Dim apstrTenpoData		'全店舗ｺｰﾄﾞ格納文字列
%>

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">

<SCRIPT Language="JavaScript">
<!--
//ﾌﾞﾗｳｻﾞの戻るﾎﾞﾀﾝを無効化
history.forward();
	
var subWin;
//ｳｲﾝﾄﾞｳを閉じる
function asWindowChk()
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
</SCRIPT>
</HEAD>

<%
	Call csOpenTenpoSubWin()
	
	'ﾒｲﾝ処理
	Call asMain()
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
'*  更新履歴　: 2001/07/25 Ver 001 版数を001とする  by 林田
'************************************************************************
	
	aplngKigyoCd   = Session("wk_ComCD")
	
	'検索条件の日付ﾃﾞｰﾀ取得
	If (afGetHiduke = False) Then
		Call asErrorHTML
		Exit Sub
	End If

	'検索条件の店舗ﾃﾞｰﾀ取得
	If (afGetTenpo = False) Then
		Call asErrorHTML
		Exit Sub
	End If
	
	Call asMakeMonth

	'HTML作成
	Call asMakeHTML
	
End Sub
%>

<%
Function afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/25 Ver 001 版数を001とする  by 林田
'************************************************************************
	Dim xSql				'SQL文字列
	Dim xintKensu				'件数
	Dim xstrData()				'決算ﾃﾞｰﾀ
	Dim xstrbefore
	
	afGetHiduke = False
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	apstrSysDate = Left(cfSetDatetime(),10)
	'先月
	xstrbefore = dateadd("m",-1,apstrSysDate)
	'決算月・決算日を抽出
	xSql = " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD=" & aplngKigyoCd
	Select Case cfMkArraySearchData(xSql,xintKensu,xstrData,True)
		Case SQL_NG
			'ｴﾗｰ
			Call csOutputLogTxt(Err.number, "afGetHiduke(kensaku.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			apintErrorCd = SQL_NG
			Exit Function
		
		Case SQL_DATA_NONE
			'検索ﾃﾞｰﾀ無し
			apintErrorCd = 1
			Exit Function
			
	End Select

	'年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ
	apintNendoFlg = xstrData(2,0)
	apintGetudoFlg = xstrData(3,0)
	
	'月・日の累計期間を算出するときに比較する
	apstrKessanM = Right("00" & CLng(xstrData(0,0)),2)
	apstrKessanD = Right("00" & CLng(xstrData(1,0)),2)
	
	'月度を検索
	Call csGetGetudo(format(apstrSysDate,"yyyy/mm/dd"),apstrKessanD,apintGetudoFlg,apstrGetudo)

	'先月度
	Call csGetGetudo(format(xstrbefore,"yyyy/mm/dd"),apstrKessanD,apintGetudoFlg,xstrbefore)

	'年度を検索
	apstrNendo= left(apstrGetudo,4)
	apstrNendo= cfGetNendo(apstrGetudo,apstrKessanM,apintNendoFlg)
	
	Call csChangeNendo(apstrNendo,right("00" & apstrKessanM,2),right("00" & apstrKessanD,2),apintNendoFlg,apintGetudoFlg,apstrDateN_F,apstrDateN_T)
	Call csGetGetudoDate(apstrGetudo,apstrKessanD,apintGetudoFlg,apstrDateG_F,apstrDateG_T)
	'先月度の開始日付
	Call csGetGetudoDate(xstrbefore,apstrKessanD,apintGetudoFlg,apstrDateP_F,apstrDateP_T)
	
	'正常終了
	afGetHiduke = True

End Function
%>


<%
Function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/25 Ver 001 版数を001とする  by 林田
'*          　: 2009/10/05 Ver 002 閉店店舗対応 by 鈴木
'************************************************************************
	Dim xSql			'SQL文
	Dim xlngTenpoCd	'店舗ｺｰﾄﾞ
	Dim xIdx		'ﾙｰﾌﾟｶｳﾝﾀ

	afGetTenpo = False
	
	xlngTenpoCd = Session("wk_BrcCD")

	'店舗ｺｰﾄﾞが本部か店舗か判断	
	xSql = "SELECT 店舗区分 FROM M_店舗" & _
			   " WHERE 店舗CD=" & xlngTenpoCd & " and 企業CD = " & aplngKigyoCd 
	Select Case cfGetSearchData(xSql,apintLoginKbn,True)
		Case SQL_NG
			'ｴﾗｰ
			Call csOutputLogTxt(Err.number, "afGetTenpo(kensaku.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			apintErrorCd = SQL_NG
			Exit Function
		Case SQL_DATA_NONE
			'検索ﾃﾞｰﾀ無し
			apintErrorCd = 2
			Exit Function
		Case SQL_SUCCESS
	End Select
	
	'店舗ﾏｽﾀからﾃﾞｰﾀ取得
	'店舗区分が「店舗」のみ
'*********************************** upd-start Ver002 By 鈴木 閉店店舗対応
	xSql = ""
	xSql = xSql & "SELECT M_店舗.店舗CD"
	xSql = xSql & "     , 店舗名称"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗詳細"
	xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE M_店舗.企業CD = " & aplngKigyoCd
	xSql = xSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99'"
	xSql = xSql & "             THEN Convert(Varchar, DateAdd(Month, M_企業修正.終了店舗表示期間, M_店舗詳細.aspitデータ終了日付), 111)"
	xSql = xSql & "             ELSE '9999/99/99' END) >= '" & apstrDateG_F & "'"
	xSql = xSql & "   AND 店舗区分 = 0"
'	xSql = " SELECT 店舗CD,店舗名称" & _
'			   " FROM M_店舗" & _
'			   " WHERE 企業CD=" & aplngKigyoCd & _
'			   " AND 店舗区分=0"
'*********************************** upd-end   Ver002 By 鈴木
	'自店舗の店舗区分が「本部」の場合のみ全店舗表示
	If apintLoginKbn = "0" Then
		xSql = xSql & " AND M_店舗.店舗CD=" & xlngTenpoCd
	End If
	xSql = xSql & " ORDER BY M_店舗.店舗CD" 
	
	Select Case cfMkArraySearchData(xSql,apstrTenpoDataCnt,apstrTenpoDataTbl,True)
		Case SQL_NG
			'ｴﾗｰ
			Call csOutputLogTxt(Err.number, "afGetTenpo(kensaku.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			apintErrorCd = SQL_NG
			Exit Function
		Case SQL_DATA_NONE
			'検索ﾃﾞｰﾀ無し
			apintErrorCd = 2
			Exit Function
	End Select
	
	'選択無し対応のため、全店舗分の店舗ｺｰﾄﾞも変数にもっておく
	apstrTenpoData = ""
	For xIdx = 0 To UBound(apstrTenpoDataTbl,2)
		If xIdx = 0 Then
			apstrTenpoData = apstrTenpoDataTbl(0,xIdx)
		Else
			apstrTenpoData = apstrTenpoData & "," & apstrTenpoDataTbl(0,xIdx)
		End If
	Next

	afGetTenpo = True

End Function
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
'*  更新履歴　: 2001/09/17 Ver 001 版数を001とする  by 宮城
'*          　: 2009/10/05 Ver 002 店舗検索ウィンドウ追加 by 鈴木
'************************************************************************
	Dim apintIdx
	Dim apintyyyy
	Dim apintmm
	Dim apintd
	Dim apdate
%>
<BODY onload="afInnerHTML();afGetYoubi();" onunload="asWindowChk();">
<FORM action="meisai.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraMeisai">
	<!--リセットボタン-->
	<TABLE  ALIGN="center" width="370px" border="0">
		<TR>
			<TD width="270px">
			</TD>	
		<TR>
	</TABLE>
	<!--検索条件ヘッダ-->
	<TABLE ALIGN="center" WIDTH="370px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
	<TR>
		<TD WIDTH="60px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
			<FONT color="white">売上日</FONT>
		</TD>
		<TD WIDTH="250px" noWrap HEIGHT="20px" bgcolor="<% = SELL_TABLE_FIELD %>" id="idTaisyo">
		</TD>
		<TD bgcolor="<% = SELL_TABLE_FIELD %>" noWrap>
			<INPUT type="button" value="入力リセット" style="WIDTH: 100px" id="reset1" name="btnReset" 
			onclick="asWindowChk();reset();afInnerHTML();afGetYoubi();">
		</TD>
	</TR>
	<%If apintLoginKbn = "1" Then%>
	<TR>
		<TD width="60px" nowrap bgcolor="<% = SELL_TABLE_TITLE %>"><font color="white">店舗名</font>
		</TD>
		<TD width="317px" bgcolor="<% = SELL_TABLE_FIELD %>">
			<SELECT name="selTenpo" style="WIDTH: 100%" >
				<%For apintIdx=0 To apstrTenpoDataCnt-1%>
				<OPTION value="<% = apstrTenpoDataTbl(0,apintIdx)%>"><% = apstrTenpoDataTbl(1,apintIdx) %></OPTION>
				<%Next%>
			</SELECT>	
		</TD>
		<TD bgcolor="<% = SELL_TABLE_FIELD %>" noWrap>
			<INPUT type="button" value="店舗検索" style="WIDTH:100px" name="btnSrcTenpo" 
			       onclick="asWindowChk();csOpenTenpoOnlySubWinS('frmKensaku.selTenpo', '<%= aplngKigyoCd%>', '<%= apstrDateG_F%>', undefined, 0);">
		</TD>
	</TR>
	<%Else%>
	<INPUT type="hidden" name="selTenpo" value="<%= Session("wk_BrcCD")%>">
	<%End If%>	
	</TABLE>
		
	<INPUT type="hidden" name="hidKigyoCd" value="<% = aplngKigyoCd %>">
	<INPUT type="hidden" name="hidKessanD" value="<% = apstrKessanD %>">
	<INPUT type="hidden" name="hidKessanM" value="<% = apstrKessanM %>">
	<INPUT type="hidden" name="hidNendoFlg" value="<% = apintNendoFlg %>">
	<INPUT type="hidden" name="hidGetudoFlg" value="<% = apintGetudoFlg %>">
	<INPUT type="hidden" name="hidSysYear" value="<% = DatePart("yyyy",now) %>">
	<INPUT type="hidden" name="hidSysMonth" value="<% = DatePart("m",now) %>">
	<INPUT type="hidden" name="hidSysDay" value="<% = DatePart("d",now) %>">
	<INPUT type="hidden" name="hidGatudoy" value="<% = DatePart("yyyy",apstrDateG_F)%>">
	<INPUT type="hidden" name="hidGatudom" value="<% = DatePart("m",apstrDateG_F)%>">
	<INPUT type="hidden" name="hidGatudoPm" value="<% = DatePart("m",apstrDateP_F)%>">
	<INPUT type="hidden" name="hidGatudod" value="<% = DatePart("d",apstrDateG_F)%>">
	<INPUT type="hidden" name="hidGatudoPd" value="<% = DatePart("d",apstrDateP_F)%>">
	<INPUT type="hidden" name="hidkbn" value="<% = apintLoginKbn %>">
	<INPUT type="hidden" name="hidTenpoData" value="<% = apstrTenpoData %>">
	<INPUT type="hidden" name="nextjyoken" value="<%=request("nextjyoken")%>">
</FORM>
</BODY>
</HTML>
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
<SCRIPT Language="JavaScript">
<!--
function GotoError()
{
	top.location.href = "error.asp?errorCd=<% = apintErrorCd %>";
}
-->
</SCRIPT>
<BODY OnLoad="GotoError();">
</BODY>
<%
End Sub
%>

<%
Sub asMakeMonth()
'************************************************************************
'*  関数名　　: Sub asMakeMonth() 
'*  版数　　　: 001
'*  機能概要　: 日付HTML作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/09/17 Ver 001 版数を001とする  by 宮城
'************************************************************************
	Dim apintIdx
%>
<SCRIPT Language="JavaScript">
<!--
var apstrSysDate = "" + <%=left(apstrSysDate,4)%> + <%=mid(apstrSysDate,6,2)%> + <%=right(apstrSysDate,2)%>;
var agstrDateG   = "" + <%=left(apstrDateG_F,4)%> + <%=mid(apstrDateG_F,6,2)%> + <%=right(apstrDateG_F,2)%>;

function afInnerHTML()
{
var apstrHTML;

	//対象日
	apstrHTML = "<SELECT size='1' name='Taisyo_Year' style='HEIGHT: 20px; WIDTH: 55px' onchange='afGetYoubi();'>";
	<%	for apintIdx = cint(left(apstrDateG_F,4)) - URIAGE_YEARRANGE to cint(left(apstrDateG_T,4))
	%>	apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></OPTION>";
	<%	next
	%>	
	apstrHTML = apstrHTML + "</SELECT>&nbsp;年&nbsp;";
	apstrHTML = apstrHTML + "<SELECT name='Taisyo_Month' size='1' style='HEIGHT: 20px; WIDTH: 40px' onchange='afGetYoubi();'>";
	<%	for apintIdx = 1 to 12
	%>	apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></OPTION>";
	<%	next
	%>		
	apstrHTML = apstrHTML + "</SELECT>&nbsp;月&nbsp;";
	apstrHTML = apstrHTML + "<SELECT name='Taisyo_Day' size='1' style='HEIGHT: 20px; WIDTH: 40px' onchange='afGetYoubi();'>";
	<%	for apintIdx = 1 to 31
	%>	apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></OPTION>";
	<%	next
	%>	apstrHTML = apstrHTML + "</SELECT>&nbsp;日&nbsp;<font id='Youbi'></font>";

	idTaisyo.innerHTML=apstrHTML;
	
	frmKensaku.Taisyo_Year.value=<% = left(apstrSysDate,4) %>;
	frmKensaku.Taisyo_Month.value="<% = mid(apstrSysDate,6,2) %>";
	frmKensaku.Taisyo_Day.value="<% = right(apstrSysDate,2) %>";
	//売上入力から遷移時、自動検索
	if (<%=request("hidstart")%>==1){if (<%=request("hidstr")%>==0)
	{
		frmKensaku.Taisyo_Year.value=<% = left(request("hidDate"),4) %>;
		frmKensaku.Taisyo_Month.value="<% = mid(request("hidDate"),6,2) %>";
		frmKensaku.Taisyo_Day.value="<% =right(request("hidDate"),2) %>";
		frmKensaku.selTenpo.value = <% = request("hidTenpocd")%>;
		frmKensaku.action='meisai.asp?hidPhase=0&hidstart=<%=Request("hidstart")%>&nextjyoken=<%=request("nextjyoken")%>';
		frmKensaku.submit();
	}
	}
	
	//店舗選択コンボ
	if (<%=apintLoginKbn%>==1){
	
		apstrHTML = "<TABLE ALIGN='center' WIDTH='370px' BORDER='1' CELLSPACING='1' CELLPADDING='2' bordercolor='<% = BUYING_TABLE_BORDERCOLOR %>' bordercolordark='<% = SELL_TABLE_BORDERCOLORDARK %>' bordercolorlight='<% = SELL_TABLE_BORDERCOLORLIGHT %>'>"
		apstrHTML = apstrHTML + "<TR>"
		apstrHTML = apstrHTML + "	<TD width='60px' nowrap bgcolor='<% = SELL_TABLE_TITLE %>'><font color='white'>店舗名</font></TD>"
		apstrHTML = apstrHTML + "		<TD width='310px' bgcolor='<% = SELL_TABLE_FIELD %>' nowrap>"
		apstrHTML = apstrHTML + "			<SELECT name='selTenpo' style='WIDTH: 200px' >"
		<%
		for apintIdx=0 to apstrTenpoDataCnt-1
		%>
		apstrHTML = apstrHTML + "<option value='<% = apstrTenpoDataTbl(0,apintIdx)%>'><% = apstrTenpoDataTbl(1,apintIdx) %></OPTION>"
		<%
		next
		%>
		apstrHTML = apstrHTML + "			</SELECT>	"
		apstrHTML = apstrHTML + "		</TD>"
		apstrHTML = apstrHTML + "	</TR>"
		apstrHTML = apstrHTML + "</TABLE>"
		//idTenpo.innerHTML=apstrHTML;
		//apstrHTML = "<font color='white'>店舗名</font>"
		//idTenpo1.innerHTML=apstrHTML;
		//idTenpo.innerHTML="";
		//idTenpo1.innerHTML="";
	}
}

//対象日チェック
function afTaisyobiChk()
{
	// ｻﾌﾞｳｨﾝﾄﾞｳを閉じる
	asWindowChk();
	
	//システム日付以降はエラー
	if (afSysDateCompare(document.frmKensaku.Taisyo_Year,document.frmKensaku.Taisyo_Month,document.frmKensaku.Taisyo_Day)==false){return false};
	<%csChkDate "parent.fraKensaku.frmKensaku.Taisyo_Year","parent.fraKensaku.frmKensaku.Taisyo_Month","parent.fraKensaku.frmKensaku.Taisyo_Day"%>	 
	return true;

}

//システム日付大小比較チェック
function afSysDateCompare(xYear,xMonth,xDay)
{
	var xSysYear = document.frmKensaku.hidSysYear.value;
	var xSysMonth = document.frmKensaku.hidSysMonth.value;
	var xSysDay = document.frmKensaku.hidSysDay.value;
	var xGetuY = document.frmKensaku.hidGatudoy.value;
	var xGetuM = document.frmKensaku.hidGatudoPm.value;
	var xGetuD = document.frmKensaku.hidGatudoPd.value;
	var xGetDate
	var xSysDate;
	var xTaisyoTo;
	
	//システム月のフォーマット
	xSysDate = xSysYear;
	if (xSysMonth.length == 1){
		xSysDate = xSysDate + "0" + xSysMonth;
	}else{
		xSysDate = xSysDate + xSysMonth;
	}
	
	//システム日のフォーマット
	if (xSysDay.length == 1){
		xSysDate = xSysDate + "0" + xSysDay;
	}else{
		xSysDate = xSysDate + xSysDay;
	}
	//月のフォーマット
	xGetDate = xSysYear;
	//xGetuM = eval(xGetuM
	if (xGetuM.length == 1){
		xGetDate = xGetDate + "0" + xGetuM;
	}else{
		xGetDate = xGetDate + xGetuM;
	}
	
	//日のフォーマット
	if (xGetuD.length == 1){
		xGetDate = xGetDate + "0" + xGetuD;
	}else{
		xGetDate = xGetDate + xGetuD;
	}
	//対象月TOのフォーマット
	xTaisyo = xYear.value;
	if (xMonth.value.length == 1){
		xTaisyo = xTaisyo + "0" + xMonth.value;
	}else{
		xTaisyo = xTaisyo + xMonth.value;
	}
	
	//対象日TOのフォーマット
	if (xDay.value.length == 1){
		xTaisyo = xTaisyo + "0" + xDay.value;
	}else{
		xTaisyo = xTaisyo + xDay.value;
	}

	//大小比較
	if (eval(xTaisyo) > eval(xSysDate)){
		alert("今日の日付以降は入力できません");
		return false;
	}
	//if (eval(xTaisyo) < eval(xGetDate)){
	//	alert("前々月以前は入力できません");
	//	return false;
	//}
	return true;
}
//曜日名表示
function afGetYoubi()
{
	<% csGetDayname "document.frmKensaku.Taisyo_Year", _
					"document.frmKensaku.Taisyo_Month", _
					"document.frmKensaku.Taisyo_Day","Youbi" %>
	return true;
}
//-->
</SCRIPT>

<%
End Sub
%>

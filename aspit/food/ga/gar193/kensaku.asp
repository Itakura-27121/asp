<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<%
'************************************************************************
'*  ﾌｧｲﾙ名		: kesaku.asp
'*  版数		: 001
'*  機能概要	: 検索画面を表示
'*  備考		: SVR機能
'*  更新履歴	: 2010/02/09 Rev 10.2.9 新規作成  by 田中
'*　更新履歴　　: 2011/02/14 Rev 11.2.14 総売上表示対応 by 神田
'************************************************************************
'■ 定数宣言
Const P_CON_MAX_TENPO_NUM = 200
	
'■ 変数宣言
Dim aglngKigyoCd				'所属企業ｺｰﾄﾞ
Dim apstrSvrUserId		'SVRﾕｰｻﾞID(ﾛｸﾞｵﾝﾕｰｻﾞID)

Dim agintError					'ｴﾗｰ処理ｺｰﾄﾞ
Dim agstrSysDate				'ｼｽﾃﾑ日付
'Dim agstrDateN_F				'対象期間FROM
'Dim agstrDateN_T				'対象期間TO
'Dim agstrDateG_F				'対象期間月度FROM
'Dim agstrDateG_T				'対象期間月度TO

Dim agstrKessanD				'決算日
Dim agstrKessanM				'決算月

Dim agintIndex					'ｶｳﾝﾀ
Dim agintMeisaiCnt	

Dim agstrKigyoDataTbl()
Dim agintKigyoDataCnt
Dim apstrKigyoResult

Dim agintKBN					'店舗区分
Dim agstrTenpoDataTbl()			'店舗保存配列
Dim agintTenpoDataCnt			'店舗保存配列・件数
Dim agstrTenpoData				'全店舗ｺｰﾄﾞ格納文字列
Dim apstrTenpoResult

dim agintNendoFlg
dim agstrNendo
dim agintGetudoFlg
dim agstrGetudo
Dim agstrDefYear				'システム日付-xTemp日(年)
Dim agstrDefMonth				'システム日付-xTemp日(月)
Dim agstrDefDay					'システム日付-xTemp日(日)

dim agstrSyu_Syonichi			'週初日
dim agintSyu_Yobi				'週初曜日

Dim apBaseDate
Dim agAllTenpoCd
	
	
%>
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">
<%
	'店舗選択ウィンドウ
	Call csOpenTenpoSubWinS_multiChk()
	
	'クッキー処理
	Call csSetCookie
	Call csGetCookie
%>
<SCRIPT Language="JavaScript">
<!--

var subWin;
	
//ﾌﾞﾗｳｻﾞの戻るﾎﾞﾀﾝを無効化
history.forward();

//ｳｲﾝﾄﾞｳを閉じる
function asWindowChk(){
	if (subWin==null) {
		return true;
	}
	if (subWin.closed) {
		return true;
	} else {
		subWin.close();
	}
}

//店舗検索ボタン押下時処理
function asOnClickSearchTenpo(vSvrKigyoCd, vKitenbi)
{
	csOpenTenpoSubWinS_multiChk('frmKensaku.selTenpo', vSvrKigyoCd, vKitenbi, 0, 3, '', undefined, 12)
}

-->
</SCRIPT>
</HEAD>

<%
	'主処理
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
'*  更新履歴  : 2010/02/09 Ver 001 版数を001とする by 田中
'************************************************************************
	
	'引継ぎ値を取得
	aglngKigyoCd = Session("wk_ComCD")
	apstrSvrUserId = Session("LogonId")
	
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

	'HTML作成
	Call asMakeHTML
	
End Sub
%>

<%
Function afGetHiduke()
'************************************************************************
'*  関数名　　: Function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　: 
'*  更新履歴  : 2010/02/09 Ver 001 版数を001とする by 田中
'************************************************************************
	Dim xSql				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
    Dim xTemp
    Dim xCol
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)
	
	'決算月・決算日を抽出
	xSql = "Select 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,週初日,週初曜日,売上初期日付,店舗売上初期日付" & _
			   " From M_企業 LEFT JOIN M_企業修正 " & _
	           " ON M_企業.企業CD=M_企業修正.企業CD " & _
	           " Where M_企業.企業CD=" & aglngKigyoCd & "" 

	Select Case cfMkArraySearchData(xSql,apintKensu,apstrData,true)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetHiduke(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 1
		exit function
	case SQL_SUCCESS
	end select
		
	'決算日を求める
	agstrKessanD = right("00" & apstrData(1,0),2)	'決算日
	agstrKessanM = right("00" & apstrData(0,0),2)	'決算月
	agintNendoFlg = apstrData(2,0)					'年度ﾌﾗｸﾞ
	agintGetudoFlg = apstrData(3,0)					'月度ﾌﾗｸﾞ
	agstrSyu_Syonichi = apstrData(4,0)				'週初日
	agintSyu_Yobi = apstrData(5,0)					'週初曜日
	
	'月度を検索
	call csGetGetudo(agstrSysDate,agstrKessanD,agintGetudoFlg,agstrGetudo)
	'年度を検索
	agstrNendo = cfGetTaisyoNendo(agstrGetudo,agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg)
	
	'初期表示日付を算出
	if agintKbn = "1" then
		xCol = 6
	else
		xCol = 7
	end if
	
	if apstrData(xCol,0)="" or isNull(apstrData(xCol,0)) then
		xTemp = 0
	else
		xTemp = apstrData(xCol,0)
	end if
	agstrDefDay = Format(DateAdd("d",-1*cint(xTemp),agstrSysDate),"yyyy/mm/dd")
	'初期表示月度を検索
	call csGetGetudo(agstrDefDay,agstrKessanD,agintGetudoFlg,agstrDefMonth)
	'初期表示年度を検索
	agstrDefYear = cfGetTaisyoNendo(agstrDefMonth,agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg)
	
	call csGetGetudoDate(agstrDefMonth,agstrKessanD,agintGetudoFlg,apBaseDate,xTemp)	'対象日取得

	afGetHiduke = true

End Function
%>

<%
Function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴  : 2010/02/09 Ver 001 版数を001とする by 田中
'************************************************************************
	Dim xIdx

	afGetTenpo = False

	'店舗配列取得
	Select Case cfGetTenpoSVR(aglngKigyoCd, apstrSvrUserId, apBaseDate, 0, agintTenpoDataCnt, agstrTenpoDataTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetTenpoM(kensaku.asp):" & err.Description, "Error","gar193")
			agintError = SQL_NG
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			agintError = 1
			Exit Function
	End Select
	'全抽出企業CD+店舗CD格納
	agAllTenpoCd = ""
	For xIdx = 0 To agintTenpoDataCnt-1
		If agAllTenpoCd <> "" Then
			agAllTenpoCd = agAllTenpoCd & ","
		End If
		agAllTenpoCd = agAllTenpoCd & CStr(agstrTenpoDataTbl(0,xIdx))
	Next
	
	'正常終了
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
'*  更新履歴  : 2010/02/09 Ver 001 版数を001とする by 田中
'************************************************************************
Dim apintIdx
	Dim xIdx

	' 企業 - 店舗セレクトボックスの関連を作成
	cgstrSecondValueNm	= "valTenpo"								'仕入先リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtTenpo"									'仕入先リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo"								'仕入先リスト店舗毎カウント JAVA格納配列名

%>
	<!--HTML本文開始-->
	<body onload="afInnerHtml();asjGetCookie();" onunload="afjWinClose();">
	<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraMeisai">
	
	<!--検索条件ヘッダ-->
	<table ALIGN="center" WIDTH="450px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td WIDTH="70px" bgcolor="<% = SELL_TABLE_TITLE %>" rowspan="2" nowrap>
			<font color="white">検索条件</font>
		</td>
		<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="1" WIDTH="295px" nowrap>
			<input type="radio" value="1" name="rdoSort" checked>週順
			<input type="radio" value="2" name="rdoSort">金額順
			<input type="radio" value="3" name="rdoSort">客数順
			<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" width="90px" align="center">
				<input type="button" value="入力リセット" style="width: 90px" id="reset1" name="btnReset" 
					onclick="reset();afInnerHtml();afjWinClose();asjGetCookie();">
			</td>
		</td>
	</tr>
	<tr>
		<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2" nowrap>
			<input type="radio" value="1" name="rdoUriage" checked>純売上
			<input type="radio" value="2" name="rdoUriage">総売上
		</td>
	</tr>
	<tr>
		<td WIDTH="70px" bgcolor="<% = SELL_TABLE_TITLE %>" rowspan="1" nowrap>
			<font color="white">表示条件</font>
		</td>
		<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2" nowrap>
			<input type="radio" value="1" name="rdoHyoji" checked onclick="afInnerHtml();">年度指定
			<input type="radio" value="2" name="rdoHyoji" onclick="afInnerHtml();">日付指定
		</td>
	</tr>	
    <tr>
		<td WIDTH="70px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
			<font color="white"><span id="idHyojiNm"></span></font>
		</td>
	
		<td noWrap HEIGHT="20px" bgcolor="<% = SELL_TABLE_FIELD %>" colspan="3" id="idTaisyo">
			<span id="idHyojiKikan"></span>
		</td>
	</tr>
	<tr>
		<td WIDTH="70px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
			<font color="white">店舗名</font>
		</td>
		<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="1">
				<select name="selTenpo" style="WIDTH: 100%" multiple size="3">
					<option selected value="NOSELECT">選択無し</option>
					<%For xIdx = 0 To (agintTenpoDataCnt - 1)%>
					<option value="<%=  agstrTenpoDataTbl(0, xIdx)%>"><%= agstrTenpoDataTbl(1, xIdx)%></option>
					<%Next%>
				</select>
			</td> 
			<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" width="90px" align="center">
			<input type="button" value="店舗検索" style="WIDTH: 90px"  name="btnTenpoSearch" 
				onclick="asOnClickSearchTenpo(<%=aglngKigyoCd%>,'<%=apBaseDate%>')">

		</td>
	</tr>
		<tr>
			<td nowrap bgcolor="<% = SELL_TABLE_TITLE %>">
				<font color="white">グラフ表示</font>
			</td>
			<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" colspan="3">
				１頁&nbsp;
				<select size="1" name="selWeekPerPage" style="width:50px">
					<%For xIdx = 1 To 53%>
					<option value="<%=xIdx%>" <%If xIdx = 20 Then Response.Write("selected") End If%>><%=xIdx%></option>
					<%Next%>
				</select>
				行
			</td>
		</tr>
	</table>
		<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
		<input type="hidden" name="hidKessanD" value="<% = agstrKessanD %>">
		<input type="hidden" name="hidKessanM" value="<% = agstrKessanM %>">
		<input type="hidden" name="hidTenpoCnt" value="<% = agintTenpoDataCnt %>">
		<input type="hidden" name="hidTenpoData" value="<% = agstrTenpoData %>">
		<input type="hidden" name="hidNendoFlg" value="<% = agintNendoFlg %>">
		<input type="hidden" name="hidGetudoFlg" value="<% = agintGetudoFlg %>">
		<input type="hidden" name="hidSyu_Syonichi" value="<% = agstrSyu_Syonichi %>">
		<input type="hidden" name="hidSyu_Yobi" value="<% = agintSyu_Yobi %>">
		<input type="hidden" name="hidSysYear" value="<% = DatePart("yyyy",now) %>">
		<input type="hidden" name="hidSysMonth" value="<% = DatePart("m",now) %>">
		<input type="hidden" name="hidSysDay" value="<% = DatePart("d",now) %>">
		<input type="hidden" name="hidGatudo" value="<% = right(agstrGetudo,2) %>">
		<input type="hidden" name="hidTenpoKbn" value="<% = agintKBN %>">
		<input type="hidden" name="hidAllTenpoCd" value="<% = agAllTenpoCd %>">
	</form>
	</body>

	</html>
	
	
<script Language="JavaScript">
<!--
//対象年／対象日innerHTML
function afInnerHtml(){

	var xjHtml

	if (frmKensaku.rdoHyoji[0].checked== true){
	
		idHyojiNm.innerHTML ="対象年"
	
		xjHtml="<select size='1' name='TaisyoYear' style='HEIGHT: 20px; WIDTH: 55px' >"
		<%for apintIdx = cint(agstrNendo) - URIAGE_YEARRANGE to cint(agstrNendo)
			 if apintIdx = cint(agstrDefYear) then %>
		xjHtml=xjHtml+"<option value='<% = cint(apintIdx) %>' selected><%=cint(apintIdx)%></option>"
		<%	 else	%>
		xjHtml=xjHtml+"<option value='<% = apintIdx %>'><%=apintIdx%></option>"
		<%   end if
		  next%>
		xjHtml=xjHtml+"</select>&nbsp;年度&nbsp;"
		
		idHyojiKikan.innerHTML=xjHtml
	
	}else{
	
		idHyojiNm.innerHTML ="対象日"
		
		xjHtml="<select size='1' name='selTaisyoDateY' style='HEIGHT: 20px; WIDTH: 55px' onchange='afGetYoubi()'>"
		<%for apintIdx = cint(left(agstrDefDay,4)) - URIAGE_YEARRANGE to cint(left(agstrDefDay,4))
			 if apintIdx = cint(left(agstrDefDay,4)) then %>
		xjHtml=xjHtml+"<option value='<% = apintIdx %>' selected><%=apintIdx%></option>"
		<%	 else	%>
		xjHtml=xjHtml+"<option value='<% = apintIdx %>'><%=apintIdx%></option>"
		<%	 end if
		  next%>
		xjHtml=xjHtml+"</select>&nbsp;年&nbsp;"

		xjHtml=xjHtml+"<select size='1' name='selTaisyoDateM' style='HEIGHT: 20px; WIDTH: 40px' onchange='afGetYoubi()'>"
		<%for apintIdx = 1 to 12
			 if apintIdx = cint(mid(agstrDefDay,6,2)) then %>
		xjHtml=xjHtml+"<option value='<% = apintIdx %>' selected><%=apintIdx%></option>"
		<%	 else	%>
		xjHtml=xjHtml+"<option value='<% = apintIdx %>'><%=apintIdx%></option>"
		<%	 end if
		  next%>
		xjHtml=xjHtml+"</select>&nbsp;月&nbsp;"

		xjHtml=xjHtml+"<select size='1' name='selTaisyoDateD' style='HEIGHT: 20px; WIDTH: 40px' onchange='afGetYoubi()'>"
		<%for apintIdx = 1 to 31
			 if apintIdx = cint(mid(agstrDefDay,9,2)) then %>
		xjHtml=xjHtml+"<option value='<% = apintIdx %>' selected><%=apintIdx%></option>"
		<%	 else	%>
		xjHtml=xjHtml+"<option value='<% = apintIdx %>'><%=apintIdx%></option>"
		<%	 end if
		  next%>
		xjHtml=xjHtml+"</select>&nbsp;日&nbsp;<font id='ifYoubi'></font>&nbsp;を含む週から表示"		
		
		
		idHyojiKikan.innerHTML=xjHtml
		
		afGetYoubi();

	}
}

//曜日名表示
function afGetYoubi()
{
	<% csGetDayname "document.frmKensaku.selTaisyoDateY", _
					"document.frmKensaku.selTaisyoDateM", _
					"document.frmKensaku.selTaisyoDateD","ifYoubi" %>
	return true;
}

//店舗検索サブウィンドウCLOSE
function afjWinClose(){
	if(window.subWin){
		window.subWin.close();
	}
}

//クッキー取得、ラジオボタンセット
function asjGetCookie()
{
	var xrdoSort = csGetCookie("gar190rdoSort");
	var xrdoUriage = csGetCookie("gar190rdoUriage");
	var xrdoHyoji = csGetCookie("gar190rdoHyoji");
	
	// 検索条件条件
	if (xrdoSort==""){xrdoSort=0}
	frmKensaku.rdoSort[xrdoSort].checked = true
	// 表示金額
	if (xrdoUriage==""){xrdoUriage=0}
	frmKensaku.rdoUriage[xrdoUriage].checked = true
	// 表示条件
	if (xrdoHyoji==""){xrdoHyoji=0}
	frmKensaku.rdoHyoji[xrdoHyoji].checked = true
	
	afInnerHtml();
}

//クッキー保存
function asjSetCookie()
{
	var xrdoSort
	var xrdoUriage
	var xrdoHyoji
	
	if (frmKensaku.rdoSort[0].checked==true){xrdoSort=0}
	if (frmKensaku.rdoSort[1].checked==true){xrdoSort=1}
	if (frmKensaku.rdoSort[2].checked==true){xrdoSort=2}
	csSetCookie("gar190rdoSort",xrdoSort);

	if (frmKensaku.rdoUriage[0].checked==true){xrdoUriage=0}
	if (frmKensaku.rdoUriage[1].checked==true){xrdoUriage=1}
	csSetCookie("gar190rdoUriage",xrdoUriage);
	
	if (frmKensaku.rdoHyoji[0].checked==true){xrdoHyoji=0}
	if (frmKensaku.rdoHyoji[1].checked==true){xrdoHyoji=1}
	csSetCookie("gar190rdoHyoji",xrdoHyoji);
}
//-->
</script>
<%

	call csOpenTenpoSubWinS_multiChk()
	call csGetCookie	'クッキー取得関数の呼び出し
	call csSetCookie	'クッキー取得関数の呼び出し
	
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
'*  更新履歴  : 2010/02/09 Ver 001 版数を001とする by 田中
'************************************************************************
%>

<SCRIPT Language="JavaScript">
<!--
function GotoError()
{
	top.location.href = "../gar190/error.asp?errorCd=<% = agintError %>";
}
-->
</SCRIPT>
<BODY onLoad="GotoError();"></BODY>

<%
End Sub
%>

<SCRIPT Language="JavaScript">
<!--

//対象期間チェック
function afTenpoChk()
{
	//「累計」が選択されていないか？
	if (frmKensaku.rdoGokei[1].checked == true) {
		alert("グラフを選択した場合は、検索条件に「日計」を指定してください")
		return false;
	}

	return true;
}

//-->
</SCRIPT>

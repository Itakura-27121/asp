<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ﾌｧｲﾙ名		: kesaku.asp
'*  版数			: 001
'*  機能概要		: 検索画面を表示
'*  備考			:
'*  更新履歴　　	: 2004/07/08 Ver 001 版数を001とする  by toho大森
'*  更新履歴　　	: 2004/10/18 Ver 002 店舗ログイン時の店舗CDが文字型となる不可解？な障害対応  by toho大森
'*  更新履歴　　　　: 2008/04/02 var 8.4.2 [同日]検索､[総売上]検索機能追加 by 大庭
'*  更新履歴　　　　: 2010/02/10 Rev 10.2.10 閉店店舗対応 by tamura
'*  更新履歴　　　　: 2010/06/16 Rev 10.6.16 年間・月次予実表対応 by 樋野
'*  更新履歴　　　　: 2010/08/26 Rev 10.8.26 金額表示区分追加 by 樋野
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

Dim aglngKigyoCd			'所属企業ｺｰﾄﾞ
Dim aglngTenpoCd			'所属店舗ｺｰﾄﾞ

Dim agintError				'ｴﾗｰ処理ｺｰﾄﾞ
Dim agstrSysDate			'ｼｽﾃﾑ日付
Dim agstrDefMonth			'システム日付-xTemp日(月)
Dim agstrDefDay				'システム日付-xTemp日(日)

Dim agstrKessanD			'決算日
Dim agstrKessanM			'決算月

Dim agintIndex				'ｶｳﾝﾀ
Dim agintMeisaiCnt	

Dim apstrKigyoData()		'企業検索結果データ
Dim aglngKigyoCnt			'企業検索データ総数
Dim apstrKigyoResult		'検索結果フラグ
Dim apstrTenpoData()		'店舗保存配列
Dim aglngTenpoCnt			'店舗保存配列・件数
Dim apstrTenpoResult		'検索結果フラグ

Dim agintKBN				'店舗区分
Dim aglngKHKbnFlg			'金額表示判定ﾌﾗｸﾞ

Dim apintNendoFlg			'年度ﾌﾗｸﾞ
Dim agstrNendo
Dim apintGetudoFlg			'月度ﾌﾗｸﾞ
Dim agstrGetudo
Dim agstrKitenbi

Dim apintIdx
Dim apintDfltYear			'対象年初期値
Dim apintDfltMonth			'対象月初期値


%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">

<script Language="JavaScript">
<!--
var apFlg;
//ﾌﾞﾗｳｻﾞの戻るﾎﾞﾀﾝを無効化
history.forward();

var subWin;
//ｳｲﾝﾄﾞｳを閉じる
function asWindowChk(){
	if (subWin==null){
		return true;
	}
	if (subWin.closed){
		return true;
	}else{
		subWin.close();
	}
}	


//店舗選択ﾁｪｯｸ
function afTaisyoChk(){
	if (frmKensaku.selTenpoList.value==''){
		alert("店舗を選択してください")
		return false;
	}
	return true;
}

//デフォルト値の取得
function asGetFlg()
{
	
	var xFlg = csGetCookie("DefaultFlgW");
	if (xFlg==""){xFlg=1;}
	frmKensaku.rdoWeekKbn[xFlg].checked=true;
	
	var xFlgZ = csGetCookie("DefaultFlgZ");
	if (xFlgZ==""){xFlgZ=1;}
	frmKensaku.rdoZennen[xFlgZ].checked=true;

	var xFlgU = csGetCookie("DefaultFlgU");
	if (xFlgU==""){xFlgU=0;}
	frmKensaku.rdoUriage[xFlgU].checked=true;		

	var xFlgT = csGetCookie("DefaultFlgT");

	if (xFlgT=="") {
		frmKensaku.rdoPrintType[0].checked=true;
	}else{
		if (xFlgT=="1") {
			frmKensaku.rdoWeekKbn[0].disabled=true;
			frmKensaku.rdoWeekKbn[1].disabled=true;
			frmKensaku.rdoZennen[0].disabled=true;
			frmKensaku.rdoZennen[1].disabled=true;
			frmKensaku.rdoPrintType[0].checked=false;
			frmKensaku.rdoPrintType[1].checked=true;
		}else{
			frmKensaku.rdoWeekKbn[0].disabled=false;
			frmKensaku.rdoWeekKbn[1].disabled=false;
			frmKensaku.rdoZennen[0].disabled=false;
			frmKensaku.rdoZennen[1].disabled=false;
			frmKensaku.rdoPrintType[0].checked=true;
			frmKensaku.rdoPrintType[1].checked=false;
		}
	}	
	afInnerHTML(xFlgT);
	
	var xFlgK = csGetCookie("DefaultFlgK");
	document.frmKensaku.rdoKingakuKbn.value = xFlgK;
	document.frmKensaku.hidKingakuKbn.value = xFlgK;
	if(document.frmKensaku.rdoKingakuKbn.value == 1) {
		document.frmKensaku.rdoKingakuKbn(1).checked = true;
	} else {
		document.frmKensaku.rdoKingakuKbn(0).checked = true;
	}	

}
	
//クッキー保存
function asSetFlg(){
	if (frmKensaku.rdoWeekKbn[0].checked == true){
		csSetCookie('DefaultFlgW',frmKensaku.rdoWeekKbn[0].value);
	}else{
		csSetCookie('DefaultFlgW',frmKensaku.rdoWeekKbn[1].value);
	}
	if (frmKensaku.rdoZennen[0].checked == true){
		csSetCookie('DefaultFlgZ',frmKensaku.rdoZennen[0].value);
	}else{
		csSetCookie('DefaultFlgZ',frmKensaku.rdoZennen[1].value);
	}
	if (frmKensaku.rdoUriage[0].checked == true){
		csSetCookie('DefaultFlgU',frmKensaku.rdoUriage[0].value);
	}else{
		csSetCookie('DefaultFlgU',frmKensaku.rdoUriage[1].value);
	}		
	if (frmKensaku.rdoPrintType[0].checked == true){
		csSetCookie('DefaultFlgT',frmKensaku.rdoPrintType[0].value);
	}else{
		csSetCookie('DefaultFlgT',frmKensaku.rdoPrintType[1].value);
	}		
	csSetCookie("DefaultFlgK",document.frmKensaku.hidKingakuKbn.value);




}

//週間区分、前年実績ラジオボタン　disable切り替え
function afDisable(vVal){
	if (vVal == 0){
		frmKensaku.rdoWeekKbn[0].disabled = false;
		frmKensaku.rdoWeekKbn[1].disabled = false;
		frmKensaku.rdoZennen[0].disabled = false;
		frmKensaku.rdoZennen[1].disabled = false;
	}else{
		frmKensaku.rdoWeekKbn[0].disabled = true;
		frmKensaku.rdoWeekKbn[1].disabled = true;
		frmKensaku.rdoZennen[0].disabled = true;
		frmKensaku.rdoZennen[1].disabled = true;
	}
}

// 金額表示区分ラジオボタン選択値設定
function asSetKingakuKbn(apValue)
{
	document.frmKensaku.hidKingakuKbn.value = apValue;
}


//-->
</script>

</head>
<%
	'店舗選択ウィンドウ
	Call csOpenTenpoSubWinS_multiChk()

	call csGetCookie
	call csSetCookie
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
'*  更新履歴　: 2004/07/08 Ver 001 版数を001とする  by toho大森
'*　　　　　　　2010/08/26 Ver 002 金額表示区分追加 by 樋野
'************************************************************************
	
	'ログイン情報から企業CDを変数に格納
	aglngKigyoCd   = Session("wk_ComCD")
	aglngTenpoCd   = Session("wk_BrcCD")
	
	on error resume next
	
	'DB接続
	if Not(cfConnectDatabase) then
		agintError = SQL_NG
		call asErrorHTML()
		exit sub
	end if

	'FC企業ﾏｽﾀの取得
'	if Not(afGetKigyoM) then
'		call cfCloseDatabase
'		exit sub
'	end if

	'店舗区分を取得
	If (afGetTenpoKbn = False) Then
		Call asErrorHTML
		Exit Sub
	End If
	
	'検索条件の日付ﾃﾞｰﾀ取得
	if (afGetHiduke=false) then
		call asErrorHTML
		call cfCloseDatabase
		exit sub
	end if
	
	'M_店舗を検索し、データを配列に格納
	if Not(afGetTenpoM) then
		call cfCloseDatabase
		exit sub
	end if

	'金額表示区分の表示フラグを取得
	If (afGetKinKbn = False) Then
		Call asErrorHTML()
		call cfCloseDatabase
		Exit Sub
	End If
	
	apintDfltYear = cint(left(agstrDefMonth,4))
	apintDfltMonth = cint(right(agstrDefMonth,2))
	
	'HTML作成
	call asMakeHTML

'	call cfCloseDatabase
	
End Sub
%>
<%
Function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: Function afGetTenpoKbn() 
'*  版数　　　: 001
'*  機能概要　: 店舗区分を取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/02/02 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xSql		'SQL文

	afGetTenpoKbn = False

	'店舗ｺｰﾄﾞが本部か店舗か判断	
	xSql = "SELECT 店舗区分 FROM M_店舗" & _
			   " WHERE 店舗CD=" & aglngTenpoCd & " and 企業CD = " & aglngKigyoCd 
 
	Select Case cfGetSearchData(xSql,agintKBN,false)
		Case SQL_NG
			'ｴﾗｰ
			Call csOutputLogTxt(err.number,"afGetTenpoKbn(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar280")
			agintError = SQL_NG
			Exit Function
		Case SQL_DATA_NONE
			'検索ﾃﾞｰﾀ無し
			agintError = 2
			Exit Function
		Case SQL_SUCCESS
	End Select

	afGetTenpoKbn = True

End Function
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
'*  更新履歴　: 2004/07/08 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim apstrSql				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
    Dim xTemp
	Dim xCol
	Dim xTo
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)
	
	'決算月・決算日を抽出
	apstrSql = "Select 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,売上初期日付,店舗売上初期日付" & _
			   " From M_企業 LEFT JOIN M_企業修正 " & _
	           " ON M_企業.企業CD=M_企業修正.企業CD " & _
	           " Where M_企業.企業CD=" & aglngKigyoCd & "" 

	Select Case cfMkArraySearchData(apstrSql,apintKensu,apstrData,false)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetHiduke(kensaku.asp):" & err.Description & "【SQL】" & apstrSql, "Error",Session("PROCID"))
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
	apintNendoFlg = apstrData(2,0)					'年度ﾌﾗｸﾞ
	apintGetudoFlg = apstrData(3,0)					'月度ﾌﾗｸﾞ
	
	'月度を検索
	call csGetGetudo(agstrSysDate,agstrKessanD,apintGetudoFlg,agstrGetudo)
	'年度を検索
	Call csGetGetudoDate(agstrGetudo,agstrKessanD,apintGetudoFlg,agstrKitenbi,xTo)

	'初期表示日付を算出
	if agintKbn = "1" then
		xCol = 4
	else
		xCol = 5
	end if
	
	if apstrData(xCol,0)="" or isNull(apstrData(xCol,0)) then
		xTemp = 0
	else
		xTemp = apstrData(xCol,0)
	end if
	
	agstrDefDay = Format(DateAdd("d",-1*cint(xTemp),agstrSysDate),"yyyy/mm/dd")
	'初期表示月度を検索
	call csGetGetudo(agstrDefDay,agstrKessanD,apintGetudoFlg,agstrDefMonth)

	afGetHiduke = true

End function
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
'*  更新履歴　	: 2004/07/01 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim xSql 
	
	afGetKigyoM = false	'戻値初期化
	
	'SQL文作成
	xSql = "SELECT 0,'選択なし',決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,0 FROM M_企業 WHERE 企業CD=" & aglngKigyoCd
	xSql = xSql & " UNION SELECT M_企業.企業CD,M_企業.企業略称,決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,売上初期日付 FROM M_企業"
	xSql = xSql & " INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & aglngKigyoCd & ") FC_店舗"
	xSql = xSql & " ON M_企業.企業CD=FC_店舗.企業CD"
	xSql = xSql & " LEFT JOIN M_企業修正" 
	xSql = xSql & " ON M_企業.企業CD=M_企業修正.企業CD" 
	xSql = xSql & " ORDER BY 1" 

	'検索データの取得
	apstrKigyoResult = cfMkArraySearchData(xSql,aglngKigyoCnt,apstrKigyoData,false)		
	select case apstrKigyoResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		agintError = 3
		call asErrorHTML()
		exit function
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number, "afGetKigyoM(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		agintError = SQL_NG
		call asErrorHTML()
		exit function
	case SQL_SUCCESS
		if aglngKigyoCnt<2 then
			agintError = 3
			call asErrorHTML()
			exit function
		end if	
	end select
	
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
'*  更新履歴		: 2004/07/01 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim xSql	
	Dim aplngIndex		'ﾙｰﾌﾟｶｳﾝﾀ
	
	afGetTenpoM = false		'戻り値初期化
	
	if cint(agintKbn)<>1 then
		afGetTenpoM = true		'戻り値セット
		exit function
	end if
		
	
	'検索データの取得
	apstrTenpoResult = cfGetTenpo(aglngKigyoCd, agstrKitenbi, 0, aglngTenpoCnt, apstrTenpoData, false)
	select case apstrTenpoResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		agintError = 2
		call asErrorHTML()
		exit function
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number, "afGetTenpoM(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		agintError = SQL_NG
		call asErrorHTML()
		exit function
	end select

	
	afGetTenpoM = true		'戻り値セット
	
end function
%>

<%
Function afGetKinKbn()
'************************************************************************
'*  関数名　　: Function afGetKinKbn() 
'*  版数　　　: 001
'*  機能概要　: 金額表示区分の表示フラグを取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/08/26 Ver 001 新規作成　by 樋野
'************************************************************************
	Dim xSql
	Dim xstrTemp

	afGetKinKbn = False

	aglngKHKbnFlg = 0
	
	'SQL文作成
	xSql = ""
	xSql = xSql & "SELECT 店舗CD"
	xSql = xSql & ",FC区分 "
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd 
	xSql = xSql & "   AND FC区分 = 1"
	'SQL実行
	Select Case cfGetSearchData(xSql, xstrTemp, true)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetKinKbn(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar280")
			agintError = 99
			Exit Function
		Case SQL_DATA_NONE
			aglngKHKbnFlg = 0
		Case SQL_SUCCESS
			aglngKHKbnFlg = 1
	End Select
	
	'正常終了
	afGetKinKbn = True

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
'*  更新履歴　: 2004/07/08 Ver 001 版数を001とする  by toho大森
'*  更新履歴　: 2008/04/02 var 8.4.2 [同日]検索､[総売上]検索機能追加 by 大庭
'*  更新履歴　: 2010/06/16 ver 10.6.16 年間・月次予実表対応 by 樋野
'*  更新履歴　: 2010/08/26 Rev 10.8.26 金額表示区分追加 by 樋野
'************************************************************************

	Dim apintDfltTenpo		'対象店舗初期値
	
	apintDfltTenpo = 0
	
   	call asMakeHTML2()
   	
%>

	<!--HTML本文開始-->
	<body onload="asGetFlg();"  onunload="asWindowChk();">
	<form action="../gar520/crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraMeisai">
	
	<table width="100%" height="100%"><tr><td>
	<!--検索条件ヘッダ-->
	<table ALIGN="center" WIDTH="450px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td WIDTH="80px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
			<font color="white">帳票種類</font>
		</td>
		<td bgcolor="<% = SELL_TABLE_FIELD %>" >
			<input type="radio" name="rdoPrintType" value="0" onclick="afDisable(0);afInnerHTML(0);" checked>日次予実表
			<input type="radio" name="rdoPrintType" value="1" onclick="afDisable(1);afInnerHTML(1);" >年間・月次予実表
		</td>
		<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" width = "110px" align="center">
			<input type="button" value="入力リセット" style="WIDTH: 100px" id="reset1" name="btnReset" onclick="reset();asGetFlg();asWindowChk()">
		</td>
	</tr>
    <tr>
		<td WIDTH="80px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
			<font color="white"><span id="idHyojiNm"></span></font>
		</td>
		<td noWrap HEIGHT="20px" bgcolor="<% = SELL_TABLE_FIELD %>" colspan="3" id="idTaisyo">
			<span id="idHyojiKikan"></span>
		</td>
	</tr>

<%
	if cint(agintKbn)=1 then
%>
	<tr>
		<td WIDTH="80px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
			<font color="white">店舗名</font>
		</td>
		<td bgcolor="<% = SELL_TABLE_FIELD %>">

			<select name="selTenpoList" style="WIDTH:100%" multiple size="3">
			<%
			call csMakeList(apstrTenpoData,0,1,"NOSELECT",true,aglngTenpoCnt)
			%>	
			</select>
	
		</td>
		<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
			<input type="button" value="店舗検索" style="width:100%" name="btnSearchTenpo" 
				   onclick="csOpenTenpoSubWinS_multiChk('frmKensaku.selTenpoList',<%=aglngKigyoCd%>,'<%=agstrKitenbi%>',0,0)">
		</td>
	</tr>
<%	else	%>
			<input type="hidden" name="selTenpoList" value="<% = aglngTenpoCd %>">
<%	end if	%>
	<tr>
		<td WIDTH="80px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
			<font color="white">週計区分</font>
		</td>
		<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
			<input type="radio" name="rdoWeekKbn" value="0">週初日
			<input type="radio" name="rdoWeekKbn" value="1" checked >月初
		</td>
	</tr>
	<tr>
		<td WIDTH="80px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
			<font color="white">前年実績</font>
		</td>
		<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
			<input type="radio" name="rdoZennen" value="0">同日&nbsp;&nbsp;&nbsp;
			<input type="radio" name="rdoZennen" value="1" checked>同曜日
		</td>
	</tr>
	<tr>
		<td WIDTH="80px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
			<font color="white">売上金額</font>
		</td>
		<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
			<input type="radio" name="rdoUriage" value="0" checked>純売上
			<input type="radio" name="rdoUriage" value="1">総売上
		</td>
	</tr>
	<%'----- 金額表示区分(hidKingakuKbn = 0:本部仕入金額 1:店舗仕入金額) -----%>
	<%if cint(agintKbn)=1 then%>
		<%if (aglngKHKbnFlg = "1") then%>
			<tr>
				<td WIDTH="80px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
					<font color="white">金額表示区分</font>
				</td>
				<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
					<input type="radio" name="rdoKingakuKbn" value="0" onclick="asSetKingakuKbn(0)">本部仕入金額
					<input type="radio" name="rdoKingakuKbn" value="1" onclick="asSetKingakuKbn(1)">店舗仕入金額		
				</td>
			</tr>
			<input type="hidden" name="hidKingakuKbn">
		<%else%>
			<input type="hidden" name="hidKingakuKbn" value="0">
		<%end if%>
	<%else%>
		<input type="hidden" name="hidKingakuKbn" value="1">		
	<%end if%>
	</table>
		<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
		<input type="hidden" name="hidTenpoCnt" value="<% = aglngTenpoCnt %>">
		<input type="hidden" name="hidSysYear" value="<% = DatePart("yyyy",now) %>">
		<input type="hidden" name="hidSysMonth" value="<% = DatePart("m",now) %>">
		<input type="hidden" name="hidSysDay" value="<% = DatePart("d",now) %>">
		<input type="hidden" name="hidGatudo" value="<% = right(agstrGetudo,2) %>">
		<input type="hidden" name="hidKessanD" value="<% = agstrKessanD %>">
		<input type="hidden" name="hidKessanM" value="<% = agstrKessanM %>">
		<input type="hidden" name="rdoKeihi" value="0">		
	</form>
	</td></tr></table>
	</body>
	
	</html>
<%
End Sub
%>

<%
Sub asMakeHTML2()
'************************************************************************
'*  関数名　　: Sub asMakeHTML2() 
'*  版数　　　: 001
'*  機能概要　: 集計区分・前年実績作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/06/14 Ver 001 版数を001とする  by 樋野
'************************************************************************
Dim apintIdx
	
%>
<script Language="JavaScript">
<!--
function afInnerHTML(apFlg)
{
	var apstrHTML;
	var xjHtml;

	if (apFlg==0){
		idHyojiNm.innerHTML ="対象年月"

		apstrHTML =	"<select size='1' name='TaisyoYear' style='HEIGHT: 20px; WIDTH: 55px'>";
		<%	for apintIdx = cint(left(agstrDefDay,4)) - URIAGE_YEARRANGE to cint(left(agstrDefDay,4))+1 %>
		<%		if apintIdx = apintDfltYear then%>
					apstrHTML = apstrHTML + "<option value='<% = apintIdx %>' selected><%=apintIdx%></option>";
		<%		else%>	
					apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
		<%		end if%>			
		<%	next%>		
		apstrHTML = apstrHTML + "</select>&nbsp;年&nbsp;";
		apstrHTML = apstrHTML + "<select name='TaisyoMonth' size='1' style='HEIGHT: 20px; WIDTH: 40px'>";
		<% for apintIdx = 1 to 12 %>
	<%			if apintIdx = apintDfltMonth then %>
					apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>' selected><%=apintIdx%></option>";
	<%	 		else %>
					apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
	<%			end if %>
		<% next %>
		apstrHTML = apstrHTML + "</select>月度&nbsp";
		idHyojiKikan.innerHTML=apstrHTML
		
	}else{
		idHyojiNm.innerHTML ="対象年"

		xjHtml="<select size='1' name='TaisyoYear' style='HEIGHT: 20px; WIDTH: 55px'>"
		<% for apintIdx = cint(left(agstrDefDay,4)) - URIAGE_YEARRANGE to cint(left(agstrDefDay,4))+1 
			 if apintIdx = apintDfltYear then %>
				xjHtml=xjHtml+"<option value='<% = cint(apintIdx) %>' selected><%=cint(apintIdx)%></option>"
		<%	 else	%>
				xjHtml=xjHtml+"<option value='<% = apintIdx %>'><%=apintIdx%></option>"
		<%   end if %>
		<%  next%>
		xjHtml=xjHtml+"</select>&nbsp;年度&nbsp;"
		
		idHyojiKikan.innerHTML=xjHtml
	}

}

//-->
</script>
<%
end sub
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
'*  更新履歴　: 2004/07/08 Ver 001 版数を001とする  by toho大森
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


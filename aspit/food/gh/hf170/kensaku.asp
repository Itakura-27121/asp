<%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2004/03/17 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
</head>
<script Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化

//画面サイズセット
function asSetDispSize(chkVal)
{
	if (chkVal){
		csSetCookie("DispSize","0");}
	else{
		csSetCookie("DispSize","1");}
}

//表示順位セット
function asSetSortNo(chkNo)
{
	csSetCookie("SortNo",chkNo);
}
//日付指定セット
function asSetDateNo(chkNo)
{
	if (chkNo==0){
		idDate.innerText='納品日'}
	else{
		idDate.innerText='発注日'
	}
	csSetCookie("DateNo",chkNo);
}
//表示件数セット
function asSetDispCnt(chkNo)
{
	csSetCookie("DefaultKensu",chkNo);
}
//デフォルト表示順設定
function asSetKensu()
{
	var jchkNo;
	jchkNo = csGetCookie("DateNo");
	if (jchkNo==""){jchkNo=2;}
	if (jchkNo==0){
		idDate.innerText='納品日'}
	else{
		idDate.innerText='発注日'
	}
	frmKensaku.rdoDate[jchkNo].checked=true;
	frmKensaku.hidrdoDate.value=jchkNo;
	
	jchkNo = csGetCookie("DefaultKensu");
	if (jchkNo==""){jchkNo=20}
	frmKensaku.selKensu.value=jchkNo;	
	
	jchkNo = csGetCookie("DispSize");
	if (jchkNo=="0"){
		frmKensaku.chkSize.checked=true;}
	
	jchkNo = csGetCookie("SortNo");
	if (jchkNo==""){jchkNo=1;}
	var jIdx;
	if (frmKensaku.hidSortCnt.value>=2){
		for (jIdx=0;jIdx<=frmKensaku.hidSortCnt.value;jIdx++){
			if (frmKensaku.rdoSort[jIdx].value==jchkNo){
				frmKensaku.rdoSort[jIdx].checked=true;
				return;}
		}
		frmKensaku.rdoSort[0].checked=true;
	}else{
		frmKensaku.rdoSort.checked=true;
	}
	
}	

var popHelp;
function ajPop()
{
var url
var option

	ajWindowChk();
	
	url = 'pop.asp?'

	option = 'width=600,height=390,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=no'

	popHelp = window.open(url,'Help',option)
}

//ﾎﾟｯﾌﾟｳｲﾝﾄﾞｳを閉じる
function ajWindowChk()
{
	if (popHelp==null){
		return true;	}
	if (popHelp.closed){
		return true;
	}else{
		popHelp.close();}
}

//曜日名表示
function afGetYoubi()
{
	frmKensaku.hidBaseDay.value=frmKensaku.selBase_Year.value + '/' + frmKensaku.selBase_Month.value + '/' + frmKensaku.selBase_Day.value
	<% csGetDayname "document.frmKensaku.selBase_Year", _
					"document.frmKensaku.selBase_Month", _
					"document.frmKensaku.selBase_Day","idYoubi" %>
	return true;
}
//-->
</script>

<%
'変数宣言
Dim aplngKigyoCd		'所属企業コード
Dim aplngTenpoCd		'店舗コード
Dim apintTenpoKbn		'店舗区分

Dim apResultTenpo		'店舗検索結果
Dim apTenpoCnt			'店舗検索件数
Dim apstrTenpoTbl()		'店舗検索格納配列

Dim apResultBumon		'部門検索結果
Dim apBumonCnt			'部門検索件数
Dim apstrBumonTbl()		'部門検索格納配列

Dim apResultHBunrui		'発注分類検索結果
Dim apHBunruiCnt		'発注分類検索件数
Dim apstrHBunruiTbl()	'発注分類検索格納配列

Dim apResultGyosya		'業者検索結果
Dim apGyosyaCnt			'業者検索件数
Dim apstrGyosyaTbl()	'業者検索格納配列

Dim apResultDBunrui		'大分類検索結果
Dim apDBunruiCnt		'大分類検索件数
Dim apstrDBunruiTbl()	'大分類検索格納配列

Dim apResultKamoku		'科目検索結果
Dim apKamokuCnt			'科目検索件数
Dim apstrKamokuTbl()		'科目検索格納配列

Dim apSortCnt			'表示順検索件数
Dim apstrSortTbl()		'表示順検索格納配列

	aplngKigyoCd	= Session("wk_ComCD")
	aplngTenpoCd	= Session("wk_BrcCD")
	apintTenpoKbn	= Session("wk_ComType")
	
	if cfConnectDatabase = false then	'DB接続
		agintError = 99
		call asErrorHTML
	else
		'メイン処理
		call asMain		
		call cfCloseDatabase	'DB接続解除
	end if

%>

<%
Sub asMain

	call csGetCookie
	call csSetCookie
	
	'店舗マスタ取得
	if not(afGetTenpo) then exit sub
	'部門マスタ取得
	if not(afGetBumon) then exit sub
	'大分類マスタ取得
	if not(afGetDaibunrui) then exit sub
	'仕入先マスタ取得
	if not(afGetShiiresaki) then exit sub
	'発注分類マスタ取得
	if not(afGetHBunrui) then exit sub
	'科目マスタ取得
	if not(afGetKamoku) then exit sub
	'表示順ﾊﾟﾀｰﾝ取得
	if not(afGetSort) then exit sub	
	
	'HTML作成
	call asMakeHTML

End Sub
%>


<%
function afGetTenpo()
'************************************************************************
'*  関数名　　: afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 店舗マスタ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/03/09 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql
 
	afGetTenpo = false
	
	'M_店舗からデータ取得
	xSql =		  " SELECT 店舗CD,店舗名称 FROM M_店舗"
	xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd & " "
	if cstr(apintTenpoKbn) <> CON_HONBU then
	'店舗
		xSql = xSql & " AND 店舗CD = " & aplngTenpoCd 
	end if
	xSql = xSql & " ORDER BY 店舗CD"
	
	apResultTenpo = cfMkArraySearchData(xSql,apTenpoCnt,apstrTenpoTbl,false)
	select case apResultTenpo
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(1)
		exit function
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit function
	end select
	
	afGetTenpo = true
	
End function
%>

<%
function afGetBumon()
'************************************************************************
'*  関数名　　: afGetBumon() 
'*  版数　　　: 001
'*  機能概要　: 部門マスタ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/03/09 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql
 
	afGetBumon = false
	
	'M_部門からデータ取得
	xSql =		  " SELECT WK_店舗.店舗CD,IsNull(M_部門.部門CD,0),IsNull(M_部門.部門名称,'選択なし') "
	xSql = xSql & " FROM (SELECT * FROM M_店舗 WHERE 企業CD=" & aplngKigyoCd 
	if cstr(apintTenpoKbn) <> CON_HONBU then
	'店舗
		xSql = xSql & " AND 店舗CD=" & aplngTenpoCd 
	end if
	xSql = xSql & ") WK_店舗"
	xSql = xSql & " LEFT JOIN M_部門"
	xSql = xSql & " ON  WK_店舗.企業CD = M_部門.企業CD "
	xSql = xSql & " AND WK_店舗.店舗CD = M_部門.店舗CD "
	xSql = xSql & "ORDER BY 1,2"
	
	apResultBumon = cfMkArraySearchData(xSql,apBumonCnt,apstrBumonTbl,false)
	select case apResultBumon
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(1)
		exit function
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit function
	end select
	
	afGetBumon = true
	
End function
%>


<%
function afGetHBunrui()
'************************************************************************
'*  関数名　　: function afGetHBunrui() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の発注分類データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2001/02/21 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim xSql	

	afGetHBunrui = false
	
	xSql = " SELECT WK_店舗.店舗CD,IsNull(M_部門.部門CD,0),M_発注分類.発注分類CD,M_発注分類.発注分類名称"
	xSql = xSql & " FROM (SELECT * FROM M_店舗 WHERE 企業CD=" & aplngKigyoCd
	if cstr(apintTenpoKbn) <> CON_HONBU then
	'店舗
		xSql = xSql & " AND 店舗CD=" & aplngTenpoCd 
	end if
	xSql = xSql & ") WK_店舗"      
	xSql = xSql & " INNER JOIN M_発注分類"
	xSql = xSql & " ON  WK_店舗.企業CD=M_発注分類.企業CD"
	xSql = xSql & " AND WK_店舗.店舗CD=M_発注分類.店舗CD"
	xSql = xSql & " LEFT JOIN M_部門 "
	xSql = xSql & " ON  WK_店舗.企業CD=M_部門.企業CD"
	xSql = xSql & " AND WK_店舗.店舗CD=M_部門.店舗CD"
	xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD,部門CD FROM M_部門発注分類選択 WHERE 企業CD=" & aplngKigyoCd
	xSql = xSql & "            GROUP BY 企業CD,店舗CD,部門CD) WK_部門発注分類"
	xSql = xSql & " ON  M_部門.企業CD=WK_部門発注分類.企業CD"
	xSql = xSql & " AND M_部門.店舗CD=WK_部門発注分類.店舗CD"
	xSql = xSql & " AND M_部門.部門CD=WK_部門発注分類.部門CD"
	xSql = xSql & " LEFT JOIN (SELECT * FROM M_部門発注分類選択 WHERE 企業CD=" & aplngKigyoCd & " AND 業店判断ﾌﾗｸﾞ=1) M_部門発注分類選択"
	xSql = xSql & " ON  M_部門.企業CD=M_部門発注分類選択.企業CD"
	xSql = xSql & " AND M_部門.店舗CD=M_部門発注分類選択.店舗CD"
	xSql = xSql & " AND M_部門.部門CD=M_部門発注分類選択.部門CD"
	xSql = xSql & " WHERE (WK_部門発注分類.部門CD is not null"
	xSql = xSql & " AND    M_部門発注分類選択.発注分類CD=M_発注分類.発注分類CD)"
	xSql = xSql & " OR    (WK_部門発注分類.部門CD is null)"

	xSql = xSql & " UNION SELECT WK_店舗.店舗CD,IsNull(M_部門.部門CD,0),M_業態発注分類.発注分類CD+10000,'(業態)'+M_業態発注分類.発注分類名称"
	xSql = xSql & " FROM (SELECT * FROM M_店舗 WHERE 企業CD=" & aplngKigyoCd
	if cstr(apintTenpoKbn) <> CON_HONBU then
	'店舗
		xSql = xSql & " AND 店舗CD=" & aplngTenpoCd 
	end if
	xSql = xSql & ") WK_店舗"      
	xSql = xSql & " INNER JOIN M_業態発注分類"
	xSql = xSql & " ON  WK_店舗.企業CD=M_業態発注分類.企業CD"
	xSql = xSql & " AND WK_店舗.業態CD=M_業態発注分類.業態CD"
	xSql = xSql & " LEFT JOIN M_部門 "
	xSql = xSql & " ON  WK_店舗.企業CD=M_部門.企業CD"
	xSql = xSql & " AND WK_店舗.店舗CD=M_部門.店舗CD"
	xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD,部門CD FROM M_部門発注分類選択 WHERE 企業CD=" & aplngKigyoCd
	xSql = xSql & "            GROUP BY 企業CD,店舗CD,部門CD) WK_部門発注分類"
	xSql = xSql & " ON  M_部門.企業CD=WK_部門発注分類.企業CD"
	xSql = xSql & " AND M_部門.店舗CD=WK_部門発注分類.店舗CD"
	xSql = xSql & " AND M_部門.部門CD=WK_部門発注分類.部門CD"
	xSql = xSql & " LEFT JOIN (SELECT * FROM M_部門発注分類選択 WHERE 企業CD=" & aplngKigyoCd & " AND 業店判断ﾌﾗｸﾞ=0) M_部門発注分類選択"
	xSql = xSql & " ON  M_部門.企業CD=M_部門発注分類選択.企業CD"
	xSql = xSql & " AND M_部門.店舗CD=M_部門発注分類選択.店舗CD"
	xSql = xSql & " AND M_部門.部門CD=M_部門発注分類選択.部門CD"
	xSql = xSql & " WHERE (WK_部門発注分類.部門CD is not null"
	xSql = xSql & " AND    M_部門発注分類選択.発注分類CD=M_業態発注分類.発注分類CD)"
	xSql = xSql & " OR    (WK_部門発注分類.部門CD is null)"
	
	xSql = xSql & " UNION SELECT WK_店舗.店舗CD,IsNull(M_部門.部門CD,0),99999,'未設定食材のみ'"
	xSql = xSql & " FROM (SELECT * FROM M_店舗 WHERE 企業CD=" & aplngKigyoCd
	if cstr(apintTenpoKbn) <> CON_HONBU then
	'店舗
		xSql = xSql & " AND 店舗CD=" & aplngTenpoCd 
	end if
	xSql = xSql & ") WK_店舗"      
	xSql = xSql & " LEFT JOIN M_部門 "
	xSql = xSql & " ON  WK_店舗.企業CD=M_部門.企業CD"
	xSql = xSql & " AND WK_店舗.店舗CD=M_部門.店舗CD"
	
	xSql = xSql & " ORDER BY 1,2,3"

	apResultHBunrui = cfMkArraySearchData(xSql,apHBunruiCnt,apstrHBunruiTbl,false)
	select case apResultHBunrui
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit function
	end select

	afGetHBunrui = true
	
End function
%>

<%
function afGetShiiresaki()
'************************************************************************
'*  関数名　　: function afGetShiiresaki() 
'*  版数　　　: 001
'*  機能概要　: 仕入先データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2004/03/09 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql

	afGetShiiresaki = false
	
	'M_企業仕入先から仕入先取得
	xSql =        " SELECT M_店舗仕入先選択.店舗CD, convert(varchar,M_店舗仕入先選択.仕入先CD),M_企業仕入先.仕入先略称,M_店舗仕入先選択.優先順位,0 "
	xSql = xSql & " FROM M_店舗仕入先選択"
	xSql = xSql & " INNER JOIN M_企業仕入先"
	xSql = xSql & " ON  M_店舗仕入先選択.仕入先CD = M_企業仕入先.仕入先CD"
	xSql = xSql & " AND M_店舗仕入先選択.企業CD = M_企業仕入先.企業CD"
	xSql = xSql & " WHERE M_店舗仕入先選択.企業CD=" & aplngKigyoCd 
	if cstr(apintTenpoKbn) <> CON_HONBU then
	'店舗
		xSql = xSql & " AND M_店舗仕入先選択.店舗CD=" & aplngTenpoCd 
	end if
	xSql = xSql & " UNION SELECT M_店舗.店舗CD,'h' + convert(varchar,WK_配送.店舗CD),'(配送)'+WK_配送.店舗名称,0,1"
	xSql = xSql & " FROM (SELECT * FROM M_店舗 WHERE 企業CD=" & aplngKigyoCd & ") M_店舗"
	xSql = xSql & " LEFT JOIN (SELECT * FROM M_店舗 WHERE 企業CD=" & aplngKigyoCd & " AND 店舗区分=2) WK_配送"
	xSql = xSql & " ON M_店舗.企業CD=WK_配送.企業CD"
	xSql = xSql & " INNER JOIN M_配送店舗設定"
	xSql = xSql & " ON M_配送店舗設定.企業CD=WK_配送.企業CD"
	xSql = xSql & " AND M_配送店舗設定.配送部門CD=WK_配送.店舗CD"
	xSql = xSql & " AND M_配送店舗設定.店舗CD=M_店舗.店舗CD"
	xSql = xSql & " WHERE M_店舗.店舗区分<>WK_配送.店舗区分"
	if cstr(apintTenpoKbn) <> CON_HONBU then
	'店舗
		xSql = xSql & " AND  M_店舗.店舗CD=" & aplngTenpoCd 
	end if
	xSql = xSql & " UNION SELECT VM_店舗.店舗CD,'h' + convert(varchar,VM_店舗.配送部門CD),'(配送)'+WK_配送.店舗名称,0,1"
	xSql = xSql & " FROM (SELECT 企業CD,店舗CD,配送部門CD FROM VM_企業店舗食材 WHERE 企業CD=" & aplngKigyoCd & " AND 配送部門CD<>0"
	if cstr(apintTenpoKbn) <> CON_HONBU then
	'店舗
		xSql = xSql & " AND 店舗CD=" & aplngTenpoCd 
	end if
	xSql = xSql & "       GROUP BY 企業CD,店舗CD,配送部門CD) VM_店舗"
	xSql = xSql & " LEFT JOIN (SELECT * FROM M_店舗 WHERE 企業CD=" & aplngKigyoCd & " AND 店舗区分=2) WK_配送"
	xSql = xSql & " ON VM_店舗.企業CD=WK_配送.企業CD"
	xSql = xSql & " AND VM_店舗.配送部門CD=WK_配送.店舗CD"
	xSql = xSql & " WHERE VM_店舗.配送部門CD<>VM_店舗.店舗CD"
	xSql = xSql & " ORDER BY 1,5,4,2"
	
	apResultGyosya = cfMkArraySearchData(xSql,apGyosyaCnt,apstrGyosyaTbl,false)
	select case apResultGyosya
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(2)
		exit function
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit function
	end select
	
	afGetShiiresaki = true
	
End function
%>


<%
function afGetDaibunrui()
'************************************************************************
'*  関数名　　: function afGetDaibunrui() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の大分類データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/03/09 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql

	afGetDaibunrui = false
	
	'M_店舗からデータ取得
	xSql =		  " SELECT 大分類CD,大分類名称 FROM M_大分類"
	xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd 
	xSql = xSql & " ORDER BY 大分類CD"
	
	apResultDBunrui = cfMkArraySearchData(xSql,apDBunruiCnt,apstrDBunruiTbl,false)
	select case apResultTenpo
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit function
	end select
	
	afGetDaibunrui = true

End function
%>

<%
function afGetKamoku()
'************************************************************************
'*  関数名　　: function afGetDaibunrui() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の科目データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/04/20 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql

	afGetKamoku = false
	
	'M_科目からデータ取得
	xSql =		  " SELECT 科目CD,科目名称 FROM M_科目"
	xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd & " AND 集計区分=0"
	xSql = xSql & " ORDER BY 科目CD"
	
	apResultDBunrui = cfMkArraySearchData(xSql,apKamokuCnt,apstrKamokuTbl,false)
	select case apResultTenpo
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit function
	end select
	
	afGetKamoku = true

End function
%>

<%
function afGetSort()
'************************************************************************
'*  関数名　　: function afGetSort() 
'*  版数　　　: 001
'*  機能概要　: 表示順位ﾊﾟﾀｰﾝデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/03/09 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql

	afGetSort = false
	
	'M_発注入力表示順からデータ取得
	xSql = " SELECT ﾊﾟﾀｰﾝCD,ﾊﾟﾀｰﾝ名称 FROM M_発注入力表示順 ORDER BY ﾊﾟﾀｰﾝCD"
	
	apResultDBunrui = cfMkArraySearchData(xSql,apSortCnt,apstrSortTbl,false)
	select case apResultTenpo
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit function
	end select
	
	afGetSort = true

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
'*  更新履歴　: 2001/02/26 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim xIdx
Dim xJavaSelIdx

	cgstrSecondValueNm	= "valGyosya"								'仕入先ﾘｽﾄﾎﾞｯｸｽVALUE JAVA格納配列名
	cgstrSecondTextNm	= "txtGyosya"								'仕入先ﾘｽﾄﾎﾞｯｸｽTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntGyosya"								'仕入先ﾘｽﾄ店舗毎ｶｳﾝﾄ JAVA格納配列名
	call csMoveArray(apstrTenpoTbl,cgintFirst)						'配列ｾｯﾄ(店舗)
	call csMoveArray(apstrGyosyaTbl,cgintSecond)					'配列ｾｯﾄ(仕入先)
	call csMakeSecondArray(apResultGyosya,apTenpoCnt,0,0,1,2)		'Java配列ｾｯﾄ

	cgstrSecondValueNm	= "valBumon"								'部門ﾘｽﾄﾎﾞｯｸｽVALUE JAVA格納配列名
	cgstrSecondTextNm	= "txtBumon"								'部門ﾘｽﾄﾎﾞｯｸｽTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntBumon"								'部門ﾘｽﾄ店舗毎ｶｳﾝﾄ JAVA格納配列名
	call csMoveArray(apstrBumonTbl,cgintSecond)						'配列ｾｯﾄ(部門)
	call csMakeSecondArray(apResultBumon,apTenpoCnt,0,0,1,2)		'Java配列ｾｯﾄ

	call csChgSecondListValue 

	cgstrThirdValueNm	= "valHBunrui"								'発注分類ﾘｽﾄﾎﾞｯｸｽVALUE JAVA格納配列名
	cgstrThirdTextNm	= "txtHBunrui"								'発注分類ﾘｽﾄﾎﾞｯｸｽTEXT JAVA格納配列名
	cgstrThirdCountNm	= "cntHBunrui"								'発注分類ﾘｽﾄ店舗毎ｶｳﾝﾄ JAVA格納配列名
	call csMoveArray(apstrHBunruiTbl,cgintThird)					'配列ｾｯﾄ(発注分類)
	call csMakeThirdArray(apResultHBunrui,apTenpoCnt,0,0,1,0,1,2,3)	'Java配列ｾｯﾄ

	call csChgThirdListValue

	if cstr(apintTenpoKbn) = CON_HONBU then 
		xJavaSelIdx="frmKensaku.selTenpo.selectedIndex"
	else
		xJavaSelIdx="0"
	end if
%>


<body OnLoad="csChgSecondListValue(frmKensaku.selBumon,<%=xJavaSelIdx%>,null,false,false,valBumon,txtBumon,cntBumon);
			  csChgSecondListValue(frmKensaku.selShiiresaki,<%=xJavaSelIdx%>,null,false,true,valGyosya,txtGyosya,cntGyosya);
              csChgThirdListValue(frmKensaku.selHBunrui,<%=xJavaSelIdx%>,frmKensaku.selBumon.selectedIndex,null,false,false,true,valHBunrui,txtHBunrui,cntHBunrui,1);
              asSetKensu();afGetYoubi();">
	<form action="meisai.asp" method="POST" name="frmKensaku" target="fraList">
	
	<table WIDTH="275px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="18px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap colspan="2" align="center">
			<a href="javascript:ajPop();"><font color="white">基本条件</font></a></td></tr>
	<tr height="22px">
		<!--店舗名-->
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="55px" nowrap>
			<font color="white">店舗名</font></td>
		<td NOWRAP bgcolor="<% = ORDER_TABLE_FIELD %>" nowrap>
<%	if cstr(apintTenpoKbn) = CON_HONBU then	%>
			<select name="selTenpo" style="WIDTH: 100%"
			 onchange="csChgSecondListValue(frmKensaku.selBumon,frmKensaku.selTenpo.selectedIndex,null,false,false,valBumon,txtBumon,cntBumon);
			           csChgSecondListValue(frmKensaku.selShiiresaki,frmKensaku.selTenpo.selectedIndex,null,false,true,valGyosya,txtGyosya,cntGyosya);
					   csChgThirdListValue(frmKensaku.selHBunrui,frmKensaku.selTenpo.selectedIndex,frmKensaku.selBumon.selectedIndex,null,false,false,true,valHBunrui,txtHBunrui,cntHBunrui,1);">
			<%call csMakeList(apstrTenpoTbl,0,1,null,false,apTenpoCnt)%>
			</select></td></tr>
<%	else	%>
			<%=apstrTenpoTbl(1,0)%><input type="hidden" name="selTenpo" value="<%=apstrTenpoTbl(0,0)%>">
			<input type="hidden" name="hidTenpoNm" value="<%=apstrTenpoTbl(1,0)%>"></td></tr>
<%  end if	%>
	<tr height="22px">
		<!--部門名-->
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">部門名</font></td>
		<td NOWRAP bgcolor="<% = ORDER_TABLE_FIELD %>" nowrap>
			<select name="selBumon" style="WIDTH: 100%"
			 onchange="csChgThirdListValue(frmKensaku.selHBunrui,<%=xJavaSelIdx%>,frmKensaku.selBumon.selectedIndex,null,false,false,true,valHBunrui,txtHBunrui,cntHBunrui,1);">
			</select></td></tr>
	<tr height="22px">
		<!--科目データ-->
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">科目指定</font></td>
		<td NOWRAP bgcolor="<% = ORDER_TABLE_FIELD %>" nowrap>
			<select name="selKamoku" style="WIDTH: 100%">
			<option value="0">指定なし</option>
			<%call csMakeList(apstrKamokuTbl,0,1,null,false,apKamokuCnt)%>
			</select></td></tr>
	<tr height="22px">
		<!--日付-->
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">日付指定</font></td>
		<td NOWRAP bgcolor="<% = ORDER_TABLE_FIELD %>" nowrap>
			<input type="radio" name="rdoDate" value="0" checked onclick="frmKensaku.hidrdoDate.value=0;asSetDateNo(0);">納品日
			<input type="radio" name="rdoDate" value="1" onclick="frmKensaku.hidrdoDate.value=1;asSetDateNo(1);">発注日
			<input type="radio" name="rdoDate" value="2" onclick="frmKensaku.hidrdoDate.value=2;asSetDateNo(2);">直近納品
			<input type="hidden" name="hidrdoDate" value="0">
			<input type="hidden" name="hidChkTime">
			<input type="hidden" name="hidWkTime">
			<input type="hidden" name="hidZumiKensaku" value="0">
		</td></tr>
	<tr height="22px">
		<!--発注日/納品日-->
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white" id="idDate">納品日</font></td>
		<td NOWRAP bgcolor="<% = ORDER_TABLE_FIELD %>" nowrap>
			<% call asSetBaseDay	%>
		</td></tr>
	</table>
	<br>
	<!--検索条件-->
	<table WIDTH="275px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="22px">
		<td width="55px" align="left" bgcolor="<% = ORDER_TABLE_TITLE %>"><font color="white">表示件数</font></td>
		<td align="left" bgcolor="<% = ORDER_TABLE_FIELD %>">
			<select size="1" id="selKensu" name="selKensu" style="HEIGHT: 22px; WIDTH: 50x" onchange="asSetDispCnt(this.value);">
			<option value="5">5</option>
			<option value="10" selected>10</option>
			<option value="15">15</option>
			<option value="20">20</option>
			<option value="25">25</option>
			<option value="42">42</option>
			<option value="50">50</option>
			<option value="100">100</option>
			</select><font color="black">件</font>
		</td></tr>
	<tr height="18px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap colspan="2" align="center">
			<a href="javascript:ajPop();"><font color="white">絞込条件</font></a></td></tr>
	<tr height="22px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" height="10px" nowrap>
			<font color="white">発注分類</font></td>
		<!--発注分類データ-->
		<td NOWRAP bgcolor="<% = ORDER_TABLE_FIELD %>" nowrap>
			<select name="selHBunrui" style="WIDTH: 100%">
			</select></td></tr>
	<tr height="22px">
		<!--仕入先データ-->
		<td bgcolor="<% = ORDER_TABLE_TITLE %>"  nowrap>
			<font color="white">仕入先</font></td>
		<td NOWRAP bgcolor="<% = ORDER_TABLE_FIELD %>" nowrap>
			<select name="selShiiresaki" style="WIDTH: 100%">
			</select></td></tr>
	<tr height="22px">
		<!--大分類データ-->
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">大分類</font></td>
		<td NOWRAP bgcolor="<% = ORDER_TABLE_FIELD %>" nowrap>
			<select name="selDaibunrui" style="WIDTH: 100%">
			<%call csMakeList(apstrDBunruiTbl,0,1,null,true,apDBunruiCnt)%>
			</select></td></tr>
	<tr height="22px">
		<!--食材CD-->
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">食材ｺｰﾄﾞ</font></td>
		<td NOWRAP bgcolor="<% = ORDER_TABLE_FIELD %>" nowrap>
			<input type="text" name="txtFromCd" maxlength="13" style="width:98px">～<input type="text" name="txtToCd" maxlength="13" style="width:98px">
			</td></tr>
	<tr height="22px">
		<!--食材名称-->
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">食材名称</font></td>
		<td NOWRAP bgcolor="<% = ORDER_TABLE_FIELD %>" nowrap>
			＊<input type="text" name="txtSyokuzaiNm" maxlength="50" style="width:185px">＊
		</td></tr>
	</table>
	<br>
	<!--表示順位-->
	<table WIDTH="275px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="18px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap colspan="2" align="center">
			<a href="javascript:ajPop();"><font color="white">表示順</font></a>
			<input type="hidden" name="hidSortCnt" value="<%=apSortCnt%>"></td></tr>
<%	for xIdx=0 to apSortCnt-1 %>
	<tr height="22px" bgcolor="<% = ORDER_TABLE_FIELD %>">
		<td nowrap width="30" align="center">
			<input type="radio" name="rdoSort" value="<% = apstrSortTbl(0,xIdx) %>" onclick="asSetSortNo(<% = apstrSortTbl(0,xIdx) %>)"></td>
		<td nowrap align="left"><% = apstrSortTbl(1,xIdx) %></td></tr>
<%	next	%>
	</table>
	<font color="red">『基本条件』・『絞込条件』・『表示順』のいずれかをクリックすると注意事項･項目説明が表示されます</font>
	<br>
	<input type="checkbox" name="chkSize" value="0" onclick="asSetDispSize(this.checked);">ヘッダー固定

	</form>

</body>
</html>
<%
End Sub
%>

<%
Sub asSetBaseDay()
'************************************************************************
'*  関数名　　: asSetBaseDay() 
'*  版数　　　: 001
'*  機能概要　: 基点日のｾｯﾄ
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/09/18 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xYear		'年
Dim xMonth		'月
Dim xDay		'日
Dim xIdx		'ｶｳﾝﾀ
Dim xSql
Dim xTemp
Dim xNow
	
	'M_ｺﾝﾄﾛｰﾙからデータ取得
	xSql = "SELECT 発注日切替時間 FROM M_ｺﾝﾄﾛｰﾙ WHERE ID = 1"
	select case cfGetSearchData(xSql,xTemp,false)
	case SQL_DATA_NONE
	'なし
		call asErrorHTML(3)
		exit Sub
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit Sub
	end select
	'発注日設定
	xNow = cfSetDatetime()
	if cstr(xTemp) > cstr(mid(xNow,12,5)) then
	'システム日付－1
		xNow = Format(dateadd("d",-1,xNow),"yyyy/mm/dd")
	else
	'システム日付
		xNow = Format(xNow,"yyyy/mm/dd")
	end if

	'年月日ｾｯﾄ
	xYear = Year(xNow)
	xMonth = Month(xNow)
    xDay = Day(xNow)

%>	
	<!--年セット-->
		<select size="1" id="Base_Year" name="selBase_Year" style="HEIGHT: 22px; WIDTH: 55px" onchange="afGetYoubi();">
	<%	for xIdx = Year(Now) to Year(Now)+1
			if cint(xIdx) = cint(xYear) then %>
			    <option selected value="<%=xIdx%>"><%=xIdx%></option>
		<%  else %>        
		        <option value="<%=xIdx%>"><%=xIdx%></option>
		<%  end if
		next %>
		</select>年
	<!--月セット-->
		<select size="1" id="Base_Month" name="selBase_Month" style="HEIGHT: 22px; WIDTH: 40px" onchange="afGetYoubi();">		
	<%	for xIdx = 1 to  12
			if cint(xIdx) = cint(xMonth) then %>
			    <option selected value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
		<%	else %>        
		        <option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
		<%  end if
		next %>
		</select>月		
	<!--日セット-->
		<select size="1" id="Base_Day" name="selBase_Day" style="HEIGHT: 22px; WIDTH: 40px"	onchange="afGetYoubi();">
		
	<%	for xIdx = 1 to  31
			if cint(xIdx) = cint(xDay) then %>
			    <option selected value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
		<%  else  %>        
		        <option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
		<%  end if
		next %>
		</select>日&nbsp;<font id="idYoubi"></font>
		<input type="hidden" name="hidBaseDay">
		<input type="hidden" name="hidToDay" value="<%=xNow%>">
<%
end sub
%>

<%
Sub asErrorHTML(pErrCd)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/03/09 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
<script Language="JavaScript">
<!--
function GotoError()
{
	top.location.href = "error.asp?errorCd=<% = pErrCd %>";
}
//-->
</script>
<body OnLoad="GotoError();"></body>
<%
End Sub
%>


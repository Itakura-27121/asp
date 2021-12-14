<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : list.asp
'*  機能概要    : 検索画面を表示
'*  備考        :
'*  更新履歴    : 2001/12/10 Ver 001 版数を001とする  by 大谷
'*              : 2006/03/01 Ver 004 システム改変  by toho大森
'*              : 2008/02/20 Ver 8.2.20 型変換エラーのﾊﾞｸﾞ修正  by 大庭
'*              : 2011/04/25 Ver 11.4.25 経費入力支援対応、閉店店舗対応 by 池松
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GF_STYLESHEET %>">
<%'-- add sta Rev 11.4.25 by y.ikematsu %>
<script src="../../common/javascript/jquery.js"></script>
<script src="../../common/javascript/calender.js"></script>
<%'-- add end Rev 11.4.25 by y.ikematsu %>
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//表示件数セット
function asSetDispCnt(chkNo)
{
	csSetCookie("DefaultKensu",chkNo);
}
//デフォルト表示順設定
function asSetKensu()
{
	var jchkNo
	jchkNo = csGetCookie("DefaultKensu");
	if (jchkNo==""){jchkNo=10}
	frmKensaku.selKensu.value=jchkNo;	
}

//検索ボタン押下時データ処理
function afKensaku_Chk()
{
	var apstrTaisyobi;

//	//選択年月日妥当性チェック（システム日付以降はエラー）
	<% csChkDate "frmKensaku.Taisho_Year", "frmKensaku.Taisho_Month", "frmKensaku.Taisho_Day" %>

	var xTaisyoY = document.frmKensaku.Taisho_Year.value;
	var xTaisyoM = document.frmKensaku.Taisho_Month.value;
	var xTaisyoD = document.frmKensaku.Taisho_Day.value;
	var xFrom = document.frmKensaku.hidBefore.value;
	var xTo = document.frmKensaku.hidAfter.value;
	var xTaisyo;	
	
	if (xTaisyoM.length == 1){
		if (xTaisyoD.length == 1){
			xTaisyo = xTaisyoY + "/" + "0" + xTaisyoM + "/" + "0" + xTaisyoD;
		}else{
			xTaisyo = xTaisyoY + "/" + "0" + xTaisyoM + "/" + xTaisyoD;
		}
	}else{
		if (xTaisyoD.length == 1){
			xTaisyo = xTaisyoY + "/" + xTaisyoM + "/" + "0" + xTaisyoD;
		}else{
			xTaisyo = xTaisyoY + "/" + xTaisyoM + "/" + xTaisyoD;
		}
	}
	//大小比較
	if (xTaisyo > xTo){
		alert("翌々年度以降は入力できません");
		return false;
	}
	if (xTaisyo < xFrom){
		alert("前々年度以前は入力できません");
		return false;
	}
	parent.fraCommand.document.imgKensaku.src="../images/kensakukaishi_disable.gif"
	parent.fraCommand.document.imgKensaku.setAttribute("disabled", true);
	parent.fraCommand.document.imgKoushin.src="../images/koushin_disable.gif"
	parent.fraCommand.document.imgKoushin.setAttribute("disabled", true);


	frmKensaku.TaishoDay.value=xTaisyo;
	frmKensaku.submit();

}

//曜日名表示
function afGetYoubi()
{
	<% csGetDayname "document.frmKensaku.Taisho_Year","document.frmKensaku.Taisho_Month","document.frmKensaku.Taisho_Day","Youbi" %>
	return true;
}

function asSetCookie(apintKensu)
{
	csSetCookie("DefaultKensu",apintKensu);
}

//-- add sta Rev 11.4.25 by y.ikematsu
// frame高さ設定
function afSetFrameRow(rowNum)
{
	parent.document.getElementById("fraParent").rows = rowNum + ",*";
}

function afSetCloseCal()
{
	// カレンダークローズ時、frameの高さを初期値に戻す
	afSetFrameRow(125);
}

//店舗検索ウィンドウclose
function afjWinClose(){
	if(window.subWin){
		window.subWin.close();
	}
}
//-- add end Rev 11.4.25 by y.ikematsu
-->
</script>

</head>
<%
	call csGetCookie
	call csSetCookie

'変数宣言
Dim aglngKigyoCd			'所属企業コード
Dim aglngTenpoCd			'所属店舗コード
Dim agstrTenpoNm			'所属店舗名
Dim agintTenpoKbn			'店舗区分【0：店舗 1：本部】

Dim agstrTenpoDataTbl()		'店舗名保存配列
Dim agintTenpoDataCnt		'店舗名保存配列・件数
Dim agstrKamokuDataTbl()	'科目名保存配列
Dim agintKamokuDataCnt		'科目名保存配列・件数

Dim agstrBefore				'前年度(yyyy/mm/dd)
Dim agstrAfter				'来年度(yyyy/mm/dd)
Dim agstrKessanD			'決算日
Dim agstrKessanM			'決算月
Dim agstrMonth              '月度
Dim agintIndex				'ｶｳﾝﾀ
DIm agintNendoFlg			'年度フラグ
Dim agintGetudoFlg			'月度フラグ
Dim agstrNendo				'年度
Dim agstrGetudo				'月度

Dim agstrWeekFst			'週初曜日
Dim agstrKessanbi			'決算日
Dim agstrMarumeKbn			'丸め区分
Dim agstrNichijiKbn			'日次区分
Dim agstrGetudoFlg			'月度ﾌﾗｸﾞ
Dim agstrDefaultDay			'初期表示日

Dim agintError				'エラー処理コード
Dim i						'カウンタ
Dim agstrSysDate			'システム日付
Dim agstrSql				'SQL文

	call csSetCookie
	call asMain()
%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: sub asMain()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub

	aglngKigyoCd = Session("wk_ComCD")		'企業CD
	aglngTenpoCd = Session("wk_BrcCD")		'店舗CD
	agstrTenpoNm = Session("wk_BrcName")	'店舗名

	'システム日付取得(yyyy/mm/dd)
	agstrSysDate = left(cfSetDatetime(),10)
	
	'検索条件の日付ﾃﾞｰﾀ取得
	if (afGetHiduke=false) then
		call asErrorHTML
		exit sub
	end if

	'①店舗区分
	if Not (afGetTenpoKbn()) then
		call asErrorHTML
		exit sub
	end if

	'②本部の場合のみ店舗マスタの情報取得
	if (agintTenpoKbn = "1") then
		'店舗マスタ
		if Not (afGetTenpo()) then
			call asErrorHTML
			exit sub
		end if
	end if

	'③科目マスタ
	if Not (afGetKamoku()) then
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
'*  更新履歴　: 2006/03/22 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim xStr			'SQL文字列
	Dim apintKensu		'件数
	Dim apstrData()		'決算ﾃﾞｰﾀ
	Dim apstrbefore
	Dim apstrafter
	Dim apstrShime
	Dim apstrDateF
	Dim apstrDateT
	Dim apstrTempDay

	Dim xMonth
	Dim xYoubi 
	Dim xFrom
	Dim xTo
	Dim apvalTempData()
	Dim apintRcdCnt
	Dim apstrMonthFrom
	Dim apstrMonthTo
	Dim apstrWeekFrom
	Dim apstrWeekTo
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)
	
	'決算月・決算日を抽出
	xStr = " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,締日 FROM M_企業"
	xStr = xStr & " WHERE 企業CD=" & aglngKigyoCd

	Select Case cfMkArraySearchData(xStr,apintKensu,apstrData,true)
	case SQL_NG			'ｴﾗｰ
		Call csOutputLogTxt(Err.Number, "afGetHiduke(): " & Err.Description & " : " & xStr, "Error", SESSION("PROCID"))
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE	'検索ﾃﾞｰﾀ無し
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
	apstrShime = apstrData(4,0)
	
	'前年度を検索
	if Cint(mid(agstrSysDate,6,2)) <= Cint(agstrKessanM) then 
		if Cint(agstrKessanM) <> 12 then 
			if Cint(agstrKessanD) <> 99 then 
				agstrBefore = cstr(cint(left(agstrSysDate,4))-2) & "/" & right("00" & cint(agstrKessanM)+1,2) & "/" & right("00" & cint(agstrKessanD)+1,2)
			else
				agstrBefore = cstr(cint(left(agstrSysDate,4))-2) & "/" & right("00" & cint(agstrKessanM)+1,2) & "/" & "01"
			end if
		else
			if Cint(agstrKessanD) <> 99 then 
				agstrBefore = cstr(cint(left(agstrSysDate,4))-2) & "/" & "01" & "/" & right("00" & cint(agstrKessanD)+1,2)
			else
				agstrBefore = cstr(cint(left(agstrSysDate,4))-2) & "/" & "01" & "/" & "01"
			end if
		end if
	else
		if Cint(agstrKessanM) <> 12 then 
			if Cint(agstrKessanD) <> 99 then 
				agstrBefore = cstr(cint(left(agstrSysDate,4))-1) & "/" & right("00" & cint(agstrKessanM)+1,2) & "/" & right("00" & cint(agstrKessanD)+1,2)
			else
				agstrBefore = cstr(cint(left(agstrSysDate,4))-1) & "/" & right("00" & cint(agstrKessanM)+1,2) & "/" & "01"
			end if
		else
			if Cint(agstrKessanD) <> 99 then 
				agstrBefore = cstr(cint(left(agstrSysDate,4))-1) & "/" & "01" & "/" & right("00" & cint(agstrKessanD)+1,2)
			else
				agstrBefore = cstr(cint(left(agstrSysDate,4))-1) & "/" & "01" & "/" & "01"
			end if
		end if
	end if

	'今年度
	agstrSysDate = left(agstrSysDate,7)

	'来年度
	if Cint(agstrKessanM) <> 12 then 
		if Cint(agstrKessanD) <> 99 then 
			agstrAfter = cstr(cint(left(agstrSysDate,4))+2) & "/" & cstr(agstrKessanM) & "/" & right("00" & cint(agstrKessanD),2)
		else
			agstrAfter = cfGetLastDate(cstr(cint(left(agstrSysDate,4))+2) & "/" & cstr(agstrKessanM) & "/01")
		end if
	else
		if Cint(agstrKessanD) <> 99 then 
			agstrAfter = cstr(cint(left(agstrSysDate,4))+1) & "/" & cstr(agstrKessanM) & "/" & right("00" & cint(agstrKessanD),2)
		else
			agstrAfter = cfGetLastDate(cstr(cint(left(agstrSysDate,4))+1) & "/" & cstr(agstrKessanM) & "/01")
		end if
	end if

	apstrTempDay=cfSetDatetime
	call csGetGetudo(apstrTempDay,agstrKessanD,agintGetudoFlg,agstrMonth)	'月度取得



    '損益基本設定データ取得
	xStr = "SELECT M_企業.企業CD,M_企業.週初曜日,M_企業.決算日, "
	xStr = xStr & "ISNULL(M_損益基本.丸め区分,0),ISNULL(M_損益基本.日次区分,0), "
	xStr = xStr & "M_企業.月度ﾌﾗｸﾞ "
	xStr = xStr & "FROM M_企業 "
	xStr = xStr & "LEFT JOIN M_損益基本 "
	xStr = xStr & "ON M_企業.企業CD = M_損益基本.企業CD "
	xStr = xStr & "WHERE M_企業.企業CD = " & aglngKigyoCd & " "

	'検索データの取得
	select case cfMkArraySearchData(xStr,apintRcdCnt,apvalTempData,true)
	'データ無し処理
	case SQL_DATA_NONE
		agintError = 1
		exit function
	case SQL_NG
		Call csOutputLogTxt(Err.Number, "afGetHiduke(): " & Err.Description & " : " & xStr, "Error", SESSION("PROCID"))
		agintError = SQL_NG
		exit function
	end select

	agstrWeekFst = apvalTempData(1,0)		'週初曜日
	agstrKessanbi = apvalTempData(2,0)		'決算日
	agstrMarumeKbn = apvalTempData(3,0)		'丸め区分
	agstrNichijiKbn = apvalTempData(4,0)	'日次区分
	agstrGetudoFlg = apvalTempData(5,0)		'月度ﾌﾗｸﾞ

	'システム日付の前月度の取得
	call csGetGetudo(dateadd("m",-1,apstrTempDay),agstrKessanbi,agstrGetudoFlg,xMonth)
	'月度開始日・終了日の取得
	call csGetGetudoDate(xMonth,agstrKessanbi,agstrGetudoFlg,apstrMonthFrom,apstrMonthTo)

	'週開始日・終了日の算出
    xYoubi = CInt(weekday(cdate(apstrTempDay)))	'対象日の曜日を取得
	xFrom=cint(agstrWeekFst)-cint(xYoubi)	'開始日＝週初曜日－対象曜日
	xTo=xFrom+6					'終了日＝開始日＋6日
	apstrWeekFrom=dateadd("d",xFrom,apstrTempDay)
	apstrWeekFrom=cfFormatDate(Year(apstrWeekFrom),Month(apstrWeekFrom),Day(apstrWeekFrom))
	apstrWeekTo=dateadd("d",xTo,apstrTempDay)
	apstrWeekTo=cfFormatDate(Year(apstrWeekTo),Month(apstrWeekTo),Day(apstrWeekTo))

	'対象期間の判定
	select case agstrNichijiKbn		'日次区分
	case "0"	'月次
		'前月度末日を初期表示
		agstrDefaultDay=apstrMonthTo
	case "1"	'週次
		'システム日付が週末日と同一か判定
		apstrTempDay=cfFormatDate(Year(apstrTempDay),Month(apstrTempDay),Day(apstrTempDay))
		if apstrTempDay = apstrWeekTo then	'同一
			'本日を初期表示
			agstrDefaultDay=apstrWeekTo
		else
			'週末日の前週を算出
			apstrWeekTo=dateadd("d",-7,apstrWeekTo)
			apstrWeekTo=cfFormatDate(Year(apstrWeekTo),Month(apstrWeekTo),Day(apstrWeekTo))
			'月末日の方が近ければ月末日を初期日とする
			if apstrMonthTo > apstrWeekTo then
				agstrDefaultDay=apstrMonthTo
			else
				agstrDefaultDay=apstrWeekTo
			end if
		end if
	case "2"	'日次
		agstrDefaultDay=cfFormatDate(Year(apstrTempDay),Month(apstrTempDay),Day(apstrTempDay))
	end select

	
	afGetHiduke = true

End function
%>

<%
function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: function afGetTenpoKbn() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/05 Ver 001 版数を001とする  by 大谷
'************************************************************************

	afGetTenpoKbn = false
	
	'店舗マスタからデータ取得
	agstrSql = "SELECT M_店舗.店舗区分 " _
			 & "FROM M_店舗 " _
			 & "WHERE M_店舗.企業CD = " & aglngKigyoCd & " " _
			 & "AND	  M_店舗.店舗CD = " & aglngTenpoCd & ""
			 
	select case cfGetSearchData(agstrSql,agintTenpoKbn,True)
	case SQL_NG
	'エラー
		Call csOutputLogTxt(Err.Number, "afGetTenpoKbn(): " & Err.Description & " : " & agstrSql, "Error", SESSION("PROCID"))
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 0
		exit function
	end select
	
	afGetTenpoKbn = true
	
End function
%>

<%
function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/05 Ver 001 版数を001とする  by 大谷
'*            : 2011/04/25 Ver 11.4.25 閉店店舗非表示対応 by 池松
'************************************************************************

	afGetTenpo = false
	
	'店舗マスタからデータ取得
' -- upd sta Rev 11.4.25 by y.ikematsu
	'agstrSql = "SELECT M_店舗.店舗CD, M_店舗.店舗名称 " _
	'		 & "FROM M_店舗 " _
	'		 & "WHERE M_店舗.企業CD = " & aglngKigyoCd & " " _
	'		 & "AND 店舗区分=0 " _
	'		 & "ORDER BY M_店舗.店舗CD"
	
	'閉店店舗非表示対応
	agstrSql = " SELECT M_店舗.店舗CD,店舗名称" 
	agstrSql = agstrSql & " FROM M_店舗" 
	agstrSql = agstrSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	agstrSql = agstrSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
	agstrSql = agstrSql & " WHERE M_店舗.企業CD=" & aglngKigyoCd 
	agstrSql = agstrSql & " AND 店舗区分=0"  '店舗区分が「店舗」のみ
	agstrSql = agstrSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	agstrSql = agstrSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	agstrSql = agstrSql & " ELSE '9999/99/99' END)>='" & agstrMonth & "'"			   
	'自店舗の店舗区分が「本部」の場合のみ全店舗表示
	if agintTenpoKbn = "0" then
		agstrSql = agstrSql &  " AND M_店舗.店舗CD=" & aplngTenpoCd
	end if

	agstrSql = agstrSql & " ORDER BY M_店舗.店舗CD"	
' -- upd sta Rev 11.4.25 by y.ikematsu


	select case cfMkArraySearchData(agstrSql,agintTenpoDataCnt,agstrTenpoDataTbl,True)
	case SQL_NG
	'エラー
		Call csOutputLogTxt(Err.Number, "afGetTenpo(): " & Err.Description & " : " & agstrSql, "Error", SESSION("PROCID"))
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 0
		exit function
	case SQL_SUCCESS

	end select
	
	afGetTenpo = true

End function
%>

<%
function afGetKamoku()
'************************************************************************
'*  関数名　　: function afGetKamoku() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の科目データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/05 Ver 001 版数を001とする  by 大谷
'************************************************************************

	afGetKamoku = false
	
	'企業仕入先マスタからデータ取得
	agstrSql = "SELECT M_科目.科目CD, M_科目.科目名称 " _
			 & "FROM M_科目 " _
			 & "WHERE M_科目.企業CD = " & aglngKigyoCd & " " _
			 & "and M_科目.集計区分 = 0 " _
			 & "and M_科目.経費区分 = 1 " _
			 & "ORDER BY M_科目.科目CD"

	select case cfMkArraySearchData(agstrSql,agintKamokuDataCnt,agstrKamokuDataTbl,True)
	case SQL_NG
	'エラー
		Call csOutputLogTxt(Err.Number, "afGetHiduke(): " & Err.Description & " : " & agstrSql, "Error", SESSION("PROCID"))
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 1
		exit function
	case SQL_SUCCESS

	end select
	
	afGetKamoku = true
	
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
'*  更新履歴　: 2001/10/05 Ver 001 版数を001とする  by 大谷
'*  　　　　　: 2006/03/01 Ver 002 システム改変  by toho大森
'*            : 2011/04/25 Ver 11.4.25 経費入力支援対応、閉店店舗非表示 by 池松
'************************************************************************
Dim aplngYear_First		'年始め
Dim aplngYear_Last		'年終わり
Dim aplngIdx			'ループカウンタ
Dim apintDate
Dim apintYear
Dim apintMonth

	'年始め、終わりセット
'	aplngYear_First = DatePart("yyyy",dateadd("yyyy",-4,now))
'	aplngYear_Last = left(agstrSysDate,4)
'	apintYear  = cint(left(agstrSysDate,4))		'当年
'	apintMonth = cint(mid(agstrSysDate,6,2))	'当月
'	apintDate  = cint(right(agstrSysDate,2))	'当日
	aplngYear_First = year(agstrBefore)			'開始年(前々年度)
	aplngYear_Last = year(agstrAfter)			'終了年(翌年度)

	apintYear  = cint(year(agstrDefaultDay))	'初期表示年
	apintMonth = cint(month(agstrDefaultDay))	'初期表示月
	apintDate  = cint(day(agstrDefaultDay))		'初期表示日
%>
	<!--HTML本文開始-->
<%'-- upd sta Rev 11.4.25 by y.ikematsu %>
	<!-- <body onload="asSetKensu();frmKensaku.Taisho_Year.focus();afGetYoubi();"> -->
	<body onload="asSetKensu();frmKensaku.Taisho_Year.focus();afGetYoubi();" onunload="afjWinClose();">
<%'-- upd end Rev 11.4.25 by y.ikematsu %>	
	
	<form action="meisai.asp" method="post" name="frmKensaku" target="fraMeisai" onsubmit="return false">
	
	<!--検索条件ヘッダ-->
	<table align=center height="100%" width="100%">
	<tr><td>
	
<!-- add sta Rev 11.4.25 by y.ikematsu -->
	<%'*****カレンダーページ*******************************************%>
	<div id="divCalenderBack" align="center" 
	     style="z-index:2; position:absolute; top:0px; left:0px; margin:0px; padding:0px; width:100%;height:auto; display:none; filter:alpha(opacity=50); background-color:white;" 
	     onclick="csCloseCalender();">&nbsp;
	</div>
	<div id="divCalender" height="100%" align="center" 
	     style="display:none; width:350px; z-index:3;position:absolute; top:0px; background-color:white;">
	</div>
<!-- add sta Rev 11.4.25 by y.ikematsu -->

	<!--検索条件-->
	<table WIDTH="360px" BORDER="1" CELLSPACING="1" CELLPADDING="0" align=center
		bordercolor="<% = GF_TABLE_BORDERCOLOR %>" 
		bordercolordark="<% = GF_TABLE_BORDERCOLORDARK %>" 
		bordercolorlight="<% = GF_TABLE_BORDERCOLORLIGHT %>">

	<tr height="20px">
		<td width="60px" align="left" bgcolor="<% = GF_TABLE_TITLE %>" nowrap>
			<font color="white">表示件数</font></td>
		<td noWrap HEIGHT="20px" bgcolor="<% = GF_TABLE_FIELD %>" width="200px">
			<select size="1" id="selKensu" name="selKensu" style="HEIGHT: 20px; WIDTH: 50x">
			<option value="10" selected>10</option>
			<option value="15">15</option>
			<option value="25">25</option>
			<option value="50">50</option>
			<option value="100">100</option>
			</select><font color="black">件</font></td>
		<td bgcolor="<% = GF_TABLE_FIELD %>" align="center">
			<input type="button" style="WIDTH: 100%" name="btnReset" value="入力リセット" onclick="reset();asSetKensu();afGetYoubi();"></td></tr>
	<!--対象日-->
	<tr height="20px">
		<TD WIDTH="60px" bgcolor="<% = GF_TABLE_TITLE %>" nowrap>
			<FONT color="white">対象日</FONT>
		</TD>
		<td noWrap HEIGHT="20px" bgcolor=<% = GF_TABLE_FIELD %> colspan=2>
			<!--年From-->
		<!-- upd sta Rev 11.4.25 by y.ikematsu -->
			<!-- select size="1" name="Taisho_Year" style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubi();" -->
			<select size="1" name="Taisho_Year" id="Taisho_Year" style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubi();">
		<!-- upd sta Rev 11.4.25 by y.ikematsu -->
			<%
			for aplngIdx = aplngYear_First to  aplngYear_Last
				if aplngIdx = apintYear then	'システム年か？%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			年
			
			<!--月From-->
		<!-- upd sta Rev 11.4.25 by y.ikematsu -->
			<!-- select size="1" name="Taisho_Month" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubi();" -->
			<select size="1" name="Taisho_Month" id="Taisho_Month" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubi();">
		<!-- upd sta Rev 11.4.25 by y.ikematsu -->
			<%
			for aplngIdx = 1 to  12
				if aplngIdx = apintMonth then	'システム月か？%>
					<option value="<%=right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
				end if
			next 
			%>
			</select>
			月
			<!--日From-->
		<!-- upd sta Rev 11.4.25 by y.ikematsu -->
			<!-- select size="1" name="Taisho_Day" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubi();" -->
			<select size="1" name="Taisho_Day" id="Taisho_Day" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubi();">
		<!-- upd sta Rev 11.4.25 by y.ikematsu -->
			<%
			for aplngIdx = 1 to  31
				if aplngIdx = apintDate then	%>
					<option value="<%=right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			日
			<FONT id="Youbi"></FONT>
		<!-- add sta Rev 11.4.25 by y.ikematsu -->
		    &nbsp;
		    <img src="../images/calender.gif" valign="middle" class="point imgCalender" alt="カレンダーを表示します" WIDTH="15" HEIGHT="14"
			     onclick="afSetFrameRow(200); 
			              csSetCalender('Taisho_Year','Taisho_Month','Taisho_Day','対象日',null,afGetYoubi,'<%=aplngYear_First%>','<%=aplngYear_Last%>',0,0);
			              csSetCloseCalender(afSetCloseCal);">
		<!-- add end -->
		</td>
	</tr>
	
	<!--店舗データ-->
<% if (agintTenpoKbn = "1") then %>
	<tr height="20px">
		<td bgcolor="<% = GF_TABLE_TITLE %>" width="60px" nowrap>
			<font color="white">店舗名</font>
		</td>
		<td bgcolor="<% = GF_TABLE_FIELD %>" nowrap width="250px">
			<SELECT name="selTenpo" style="WIDTH:100%">
			<%
				for i= 0 to agintTenpoDataCnt - 1
			%>
					<option value="<% = agstrTenpoDataTbl(0,i) %>"><% = agstrTenpoDataTbl(1,i) %></option>
			
			<%
				next
			%>
			</SELECT>
		</td>
<% ' -- add sta Rev 11.4.25 by y.ikematsu %>
		<td width="100px" bgcolor="<% = GF_TABLE_FIELD %>" nowrap>
			<input type="button" value="店舗検索" style="width:100%;"
			       onclick="csOpenTenpoOnlySubWinS('frmKensaku.selTenpo','<%=aglngKigyoCd%>','<%=agstrMonth%>','undefined','0');" id=button1 name=button1>
		</td>
<% ' -- add end Rev 11.4.25 by y.ikematsu %>
		
	</tr>
<% else %>
	<INPUT type="hidden" name="selTenpo" value="<% = aglngTenpoCd %>">
<% end if %>

	<!--科目データ-->
	<tr height="20px">
		<td bgcolor="<% = GF_TABLE_TITLE %>" width="60px" nowrap>
			<font color="white">科目名</font>
		</td>
		<td bgcolor="<% = GF_TABLE_FIELD %>" nowrap colspan=2>
			<SELECT name="selKamoku" style="WIDTH:100%">
				<option value="NOSELECT" selected>選択なし</option>
			<%
				for i = 0 to agintKamokuDataCnt - 1
			%>
					<option value="<% = agstrKamokuDataTbl(0,i) %>"><% = agstrKamokuDataTbl(1,i) %></option>
			<%
				next
			%>
			</SELECT>
		</td>
	</tr>
	</table>	
	
	</td>
	</tr>
	</table>	

	<INPUT type="hidden" name="hidKigyoCd"		value="<% = aglngKigyoCd %>">
	<INPUT type="hidden" name="hidTenpoNm"		value="<% = agstrTenpoNm %>">
	<INPUT type="hidden" name="hidUpFlg"		value=0>

	<input type="hidden" name="hidAfter"		value="<% = agstrAfter %>">
	<input type="hidden" name="hidBefore"		value="<% = agstrBefore %>">
	<input type="hidden" name="hidMonth"		value="<% = agstrMonth%>">

	<input type="hidden" name="hidDefaultDay"	value="<% = agstrDefaultDay%>">

	<input type="hidden" name="hidSysDate2"		value="<% = agstrSysDate %>">				
	<INPUT type="hidden" name="TaishoDay">

	</form>
	</body>
	</html>
<%
 ' -- add sta Rev 11.4.25 by y.ikematsu
call csOpenTenpoSubWin()
' -- add end Rev 11.4.25 by y.ikematsu

End Sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/05 Ver 001 版数を001とする  by 大谷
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
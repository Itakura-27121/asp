<%@ Language=VBScript %>
<% option explicit%>
<%
Response.Buffer = TRUE 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
%>

<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#include FILE="../../common/CfxIE.inc"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->	<% 'ステータス表示ファイル %>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">

<script language="javascript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function ajPrevOn(){
	parent.fraCommand.imgPreview.disabled=false;
	parent.fraCommand.imgPreview.src="../images/preview.gif";
}
-->
</script>
<%
Dim aglngKigyoCd			'所属企業コード
Dim agintYear				'対象年
Dim agintMonth				'対象月
Dim agstrDateF				'対象日FROM
Dim agstrDateT				'対象日TO
Dim WK_agstrDateF			'対象日FROM
Dim WK_agstrDateT			'対象日TO
Dim agstrDateF_Zen			'対象日FROM
Dim agstrDateT_Zen			'対象日TO
Dim agstrHeader				'対象日ﾍｯﾀﾞ
Dim agstrMeisaiTenpo		'店舗ｺｰﾄﾞｽﾄｱﾄﾞ用

Dim apFcOwnerKigyoCd		'ﾛｸﾞｲﾝ企業CD(FCｵｰﾅｰ企業)
Dim apstrSessionID			'SESSIONID
Dim apstrSystemDate			'システム日付(帳票作成日付)
Dim apstrSelKigyoCd			'選択企業コード
Dim apstrSelKigyoNm			'選択企業名所
Dim apstrTenpoData			'店舗選択ﾃﾞｰﾀ

Dim apintTenpoData          '店舗選択ﾃﾞｰﾀ(ｶﾝﾏ区切り)
Dim agstrTenpoData			'店舗選択ﾃﾞｰﾀ(一次元配列)
Dim apintKintaiKbn			'勤怠予定区分(0:勤怠ｱｯﾌﾟﾛｰﾄﾞ,1:ｼﾌﾄ)

Dim apstrKessanD			'決算日
Dim apstrKessanM			'決算月
Dim apintNendoFlg			'年度ﾌﾗｸﾞ
Dim apintGetudoFlg			'月度ﾌﾗｸﾞ
Dim apstrSyu_Syonichi		'週初日
Dim apintSyu_Yobi			'週初曜日

Dim apintWeekKbn			'週計区分

Dim apintLen				'レングス
Dim apstrTenpo				'店舗ＣＤ格納領域
Dim apintIdx				'添字
Dim apstrSQL				'ＳＱＬ
Dim apstrSQL_GOKE			'合計用ＳＱＬ

Dim apintGoukeiFLG			'合計ﾌﾗｸﾞ
Dim GoukeiFLG				'複数企業の決算日が異なるかの判断フラグ
Dim bkSelKigyoCd			'退避企業コード(複数企業の決算日が異なるかの判断用)
Dim bkDateF					'退避対象日FROM(複数企業の決算日が異なるかの判断用)

Dim agstrSyuCd				'週CD
Dim agstrSyuSyonichi_Cal	'週初日（暦上）

Dim agintError				'ｴﾗｰ処理ｺｰﾄﾞ
Dim agintDataFlg
Dim agintKeihi				'仕入実績に経費を含むかどうかのﾌﾗｸﾞ（0:含まない,1:含む）

	'ｾｯｼｮﾝﾁｪｯｸ
	if cfSessionChk then 
		'DB接続
		if cfConnectDatabase then 
			call asMain
			call cfCloseDatabase
		end if
	end if
	
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/07/08 Ver 001 版数を001とする  by toho大森
'************************************************************************

	Dim xIdx				'ﾙｰﾌﾟｶｳﾝﾀ
	Dim xTaisyoKigyo()		'表示対象企業
	Dim xSql				'SQL
	Dim xResult				'検索結果
	Dim xCnt				'検索結果件数

	Dim apintError		'ｴﾗｰｺｰﾄﾞ
	Dim apintIndex		'ﾙｰﾌﾟｶｳﾝﾀ
	Dim apintExistFlg	'明細存在ﾌﾗｸﾞ
	Dim apstrDateF_Last	'前年度対象期間開始日
	Dim apstrDateT_Last	'前年度対象期間終了日


'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_H()
	apcntStatus = 20
'☆☆☆　Satus表示　☆☆☆☆

	agintDataFlg=false
	
	apintWeekKbn = Request("rdoWeekKbn")
	
	apFcOwnerKigyoCd = Session("Wk_ComCd")			'FCジー
	apstrSessionID   = session.SessionID			'SESSIONID	
	apstrSystemDate  = cfSetDatetime()				'システム日付
	apstrSelKigyoCd	 = Request("selKigyoList")		'企業CD
	apstrTenpoData   = Request("selTenpoList")		'選択店舗

	aglngKigyoCd		= Session("wk_ComCD")		'企業CD
	agintYear			= Request("TaisyoYear")		'対象年
	agintMonth			= Request("TaisyoMonth")	'対象月

	agintKeihi		= Request("rdoKeihi")		
	
	'操作監視履歴(検索開始)

	if PG_KANSHI="ON" then
		call cfSrchWriteLog(false,apstrSystemDate)
	end if

	'表示対象企業取得(企業単位)
	xSql = " SELECT M_企業.企業CD,決算日,決算月,月度ﾌﾗｸﾞ,年度ﾌﾗｸﾞ,企業略称, "
	xSql = xSql & " IsNull(勤怠予定出力区分,0),週初日,週初曜日 "
	xSql = xSql & " FROM M_企業"
    xSql = xSql & " LEFT JOIN M_企業修正"
    xSql = xSql & " ON M_企業.企業CD=M_企業修正.企業CD"
    if apstrSelKigyoCd<>"" then
		xSql = xSql & " INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd
		if left(apstrTenpoData,8)<>"NOSELECT" then
			xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)) IN (" & apstrTenpoData & ")"
		end if
		if apstrSelKigyoCd<>"0" then
		'選択企業あり
			xSql = xSql & " AND M_店舗.企業CD=" & apstrSelKigyoCd
		end if
		xSql = xSql & " GROUP BY 企業CD) M_店舗 "
		xSql = xSql & "   ON M_企業.企業CD=M_店舗.企業CD"
		if apstrSelKigyoCd<>"0" then
		'選択企業あり
			xSql = xSql & " AND M_企業.企業CD=" & apstrSelKigyoCd
		end if
	else
		xSql = xSql & " WHERE M_企業.企業CD=" & apFcOwnerKigyoCd
	end if
	xSql = xSql & " ORDER BY M_企業.企業CD"
	xResult = cfMkArraySearchData(xSql,xCnt,xTaisyoKigyo,false)		
	select case xResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(SQL_DATA_NONE)
		exit sub
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(SQL_NG)
		exit sub
	end select	
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'取得した企業分繰り返す
	for xIdx=0 to xCnt-1
		apstrSelKigyoCd = xTaisyoKigyo(0,xIdx)		'企業CD
		apstrSelKigyoNm = xTaisyoKigyo(5,xIdx)		'企業名称
		apstrKessanD = cint(xTaisyoKigyo(1,xIdx))	'決算日
		apstrKessanM = cint(xTaisyoKigyo(2,xIdx))	'決算月
		apintNendoFlg = cint(xTaisyoKigyo(4,xIdx))	'年度ﾌﾗｸﾞ
		apintGetudoFlg = cint(xTaisyoKigyo(3,xIdx))	'月度ﾌﾗｸﾞ
		apintKintaiKbn = cint(xTaisyoKigyo(6,xIdx))	'勤怠予定出力区分(0:シフト,1:勤怠予定)
		apstrSyu_Syonichi = xTaisyoKigyo(7,xIdx)	'週初日
		if cint(apintWeekKbn)=1 then
			apintSyu_Yobi = WeekDay(agintYear & "/" & agintMonth & "/01")
		else
			apintSyu_Yobi = cint(xTaisyoKigyo(8,xIdx))	'週初曜日
		end if
		
		'企業毎の決算日付算出
		if afGetHiduke<>SQL_SUCCESS then	
			call asErrorHTML(SQL_NG)
			Exit Sub
		end if
		'前年対象期間
		if afGetHiduke_LastYear<>SQL_SUCCESS then	
			call asErrorHTML(SQL_NG)
			Exit Sub
		end if

'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

		'企業毎の店舗稼動データの抽出
		if Not(afGetTenpoData()) then
			Exit Sub
		end if

'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

		'全企業の決算日の比較：異なれば総合計は出さない
		if ubound(xTaisyoKigyo) > 1 then	'2企業以上の場合
			if xIdx = 0 then	'1件目の初期値格納
				bkSelKigyoCd = apstrSelKigyoCd
				bkDateF = agstrDateF
			end if
			if clng(bkSelKigyoCd) <> clng(apstrSelKigyoCd) then
				if bkDateF <> agstrDateF then
					GoukeiFLG = 1
				end if
			end if
		end if
	next

	if agintDataFlg then
		'「選択無し」が選択されたときのみ合計を表示する
		if LEFT(apstrTenpoData,8) = "NOSELECT" then
			'複数企業での決算日が異なるか
			if GoukeiFLG = 1 then	'異なる
				apintGoukeiFLG = 0
			else					'同一
				apintGoukeiFLG = 1
			end if
		else
			apintGoukeiFLG = 0
		end if
	
		'レポート作成
		if afOpenRpt=false then				'ﾚﾎﾟｰﾄ表示
			call asErrorHTML(SQL_NG)
		end if
	else
		call asErrorHTML(SQL_DATA_NONE)
	end if
	
end sub
%>

<%
Function afGetHiduke
'************************************************************************
'*  関数名　　: Function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 対象日付・累積日付ｹﾞｯﾄ
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2004/07/08 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim apstrHikaku				'累計対象日FROM
	Dim apstrDateF
	Dim apstrDateT
	Dim xSpan
	
	afGetHiduke = SQL_NG
	
	apstrHikaku = agintYear & "/" & agintMonth
	call csGetGetudoDate(apstrHikaku,apstrKessanD,apintGetudoFlg,apstrDateF,apstrDateT)
		
	'対象日FROM
	WK_agstrDateF = left(apstrDateF,4) & "/" & mid(apstrDateF,6,2) & "/" & right("00" & apstrDateF,2)
	'対象日TO
	WK_agstrDateT = left(apstrDateT,4) & "/" & mid(apstrDateT,6,2) & "/" & right("00" & apstrDateT,2)

	if apintSyu_Yobi>WeekDay(WK_agstrDateF) then
		xSpan = WeekDay(WK_agstrDateF)+7-apintSyu_Yobi
	else
		xSpan = WeekDay(WK_agstrDateF)-apintSyu_Yobi
	end if
	
	agstrDateF = Format(DateAdd("d",-xSpan,WK_agstrDateF),"yyyy/mm/dd")

	if apintSyu_Yobi-1<WeekDay(WK_agstrDateT) then
		xSpan = apintSyu_Yobi-1+7-WeekDay(WK_agstrDateT)
	else
		xSpan = apintSyu_Yobi-1-WeekDay(WK_agstrDateT)
	end if

	if cint(apintWeekKbn)=1 then
		agstrDateT = WK_agstrDateT
	else
		agstrDateT = Format(DateAdd("d",xSpan,WK_agstrDateT),"yyyy/mm/dd")
	end if
	'ﾍｯﾀﾞ
	agstrHeader = agintYear & "年" & agintMonth & "月度"
'	agstrHeader = agstrHeader & "　　" & _
'			      left(apstrDateF,4) & "年" & _
'			      mid(apstrDateF,6,2) & "月" & _
'			      right("00" & apstrDateF,2) & "日" & _
'				  " ～ " & _
'				  left(apstrDateT,4) & "年" & _
'				  mid(apstrDateT,6,2) & "月" & _
'				  right(apstrDateT,2) & "日"

	afGetHiduke = SQL_SUCCESS

end Function
%>

<%
Function afGetHiduke_LastYear
'************************************************************************
'*  関数名　　: Function afGetHiduke_LastYear() 
'*  版数　　　: 001
'*  機能概要　: 前年対象期間取得
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2004/07/08 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim apintSyoYobi			'初曜日
	Dim apintSyuSyonichi		'初日
	dim apintIdx 				'ﾙｰﾌﾟｶｳﾝﾀ
	Dim apintLastYear			'前年（年4桁）
	Dim apstrY
	Dim apstrM
	Dim apstrD
	Dim aplngSyuFromNum			'比較週の初日
	Dim aplngSyuToNum			'比較週の最終日
	Dim aplngTaisyoNum			'対象日Fromを数値化したもの
	Dim apintYear

	afGetHiduke_LastYear = SQL_NG
	
	'対象年
	if clng(Datepart("yyyy",agstrDateF) & right("00" & Datepart("m",agstrDateF),2) & right("00" & Datepart("d",agstrDateF),2)) _
	  < clng(Datepart("yyyy",agstrDateF) & left(apstrSyu_Syonichi,2) & right(apstrSyu_Syonichi,2)) then	
		apintYear = left(agstrDateF,4) - 1
	else
		apintYear = left(agstrDateF,4)
	end if

	'----------------------------------------------------------------------------
	'翌年の第1週目の初日を取得 ※ｽﾄｱﾄﾞで使用
	'----------------------------------------------------------------------------
	apintSyoYobi = weekday(apintYear+1 & "/" & apstrSyu_Syonichi)

	'第1週の開始日を求める
	if cint(apintSyu_Yobi) = apintSyoYobi then	
		'週初曜日=週初日の曜日区分の場合、週初日が開始日に
		apstrY = apintYear+1
		apstrM = Left(apstrSyu_Syonichi,2)
		apstrD = Right(apstrSyu_Syonichi,2)
	else
		'<>の場合、週初曜日の日付を開始日に
		if cint(apintSyu_Yobi) < apintSyoYobi then	
			'週初曜日<週初日の曜日区分の場合
			apstrY = Datepart("yyyy",Dateadd("d",(apintSyoYobi-cint(apintSyu_Yobi))*-1,apintYear+1 & "/" & apstrSyu_Syonichi))
			apstrM = right("00" & Datepart("m",Dateadd("d",(apintSyoYobi-cint(apintSyu_Yobi))*-1,apintYear+1 & "/" & apstrSyu_Syonichi)),2)
			apstrD = right("00" & Datepart("d",Dateadd("d",(apintSyoYobi-cint(apintSyu_Yobi))*-1,apintYear+1 & "/" & apstrSyu_Syonichi)),2)
		else
			'週初曜日>週初日の曜日区分の場合
			apstrY = Datepart("yyyy",Dateadd("d",(apintSyoYobi+(7-cint(apintSyu_Yobi)))*-1,apintYear+1 & "/" & apstrSyu_Syonichi))
			apstrM = right("00" & Datepart("m",Dateadd("d",(apintSyoYobi+(7-cint(apintSyu_Yobi)))*-1,apintYear+1 & "/" & apstrSyu_Syonichi)),2)
			apstrD = right("00" & Datepart("d",Dateadd("d",(apintSyoYobi+(7-cint(apintSyu_Yobi)))*-1,apintYear+1 & "/" & apstrSyu_Syonichi)),2)
		end if			
	end if
	agstrSyuSyonichi_Cal = apstrY & "/" & apstrM & "/" & apstrD

	'----------------------------------------------------------------------------
	'第1週目の初日を取得
	'----------------------------------------------------------------------------
	apintSyoYobi = weekday(apintYear & "/" & apstrSyu_Syonichi)

	'第1週の開始日を求める
	if cint(apintSyu_Yobi) = apintSyoYobi then	
		'週初曜日=週初日の曜日区分の場合、週初日が開始日に
		apstrY = apintYear
		apstrM = Left(apstrSyu_Syonichi,2)
		apstrD = Right(apstrSyu_Syonichi,2)
	else
		'<>の場合、週初曜日の日付を開始日に
		if cint(apintSyu_Yobi) < apintSyoYobi then	
			'週初曜日<週初日の曜日区分の場合
			apstrY = Datepart("yyyy",Dateadd("d",(apintSyoYobi-cint(apintSyu_Yobi))*-1,apintYear & "/" & apstrSyu_Syonichi))
			apstrM = right("00" & Datepart("m",Dateadd("d",(apintSyoYobi-cint(apintSyu_Yobi))*-1,apintYear & "/" & apstrSyu_Syonichi)),2)
			apstrD = right("00" & Datepart("d",Dateadd("d",(apintSyoYobi-cint(apintSyu_Yobi))*-1,apintYear & "/" & apstrSyu_Syonichi)),2)
		else
			'週初曜日>週初日の曜日区分の場合
			apstrY = Datepart("yyyy",Dateadd("d",(apintSyoYobi+(7-cint(apintSyu_Yobi)))*-1,apintYear & "/" & apstrSyu_Syonichi))
			apstrM = right("00" & Datepart("m",Dateadd("d",(apintSyoYobi+(7-cint(apintSyu_Yobi)))*-1,apintYear & "/" & apstrSyu_Syonichi)),2)
			apstrD = right("00" & Datepart("d",Dateadd("d",(apintSyoYobi+(7-cint(apintSyu_Yobi)))*-1,apintYear & "/" & apstrSyu_Syonichi)),2)
		end if			
	end if
	apintSyuSyonichi = apstrY & "/" & apstrM & "/" & apstrD

	'----------------------------------------------------------------------------
	'対象日FROMの週CDを求める
	'----------------------------------------------------------------------------
	for apintIdx = 1 to 54
		aplngTaisyoNum = clng(Datepart("yyyy",agstrDateF) & right("00" & Datepart("m",agstrDateF),2) & right("00" & Datepart("d",agstrDateF),2))
		aplngSyuFromNum = clng(Datepart("yyyy",dateadd("d",(apintidx-1)*7,apintSyuSyonichi)) & right("00" & Datepart("m",dateadd("d",(apintidx-1)*7,apintSyuSyonichi)),2) & right("00" & Datepart("d",dateadd("d",(apintidx-1)*7,apintSyuSyonichi)),2))
		aplngSyuToNum = clng(Datepart("yyyy",dateadd("d",(apintidx)*7,apintSyuSyonichi)) & right("00" & Datepart("m",dateadd("d",(apintidx)*7,apintSyuSyonichi)),2) & right("00" & Datepart("d",dateadd("d",(apintidx)*7,apintSyuSyonichi)),2))
		if (aplngTaisyoNum >= aplngSyuFromNum and _
		    aplngTaisyoNum < aplngSyuToNum) then
			agstrSyuCd = right("00" & apintIdx,2)	
		    exit for
		end if    
	next 
	
	'----------------------------------------------------------------------------
	'前年の第1週目の初日を取得
	'----------------------------------------------------------------------------
	apintLastYear = apintYear -1
	apintSyoYobi = weekday(apintLastYear & "/" & apstrSyu_Syonichi)

	'対象期間の開始日を求める
	if cint(apintSyu_Yobi) = apintSyoYobi then	
		'週初曜日=週初日の曜日区分の場合、週初日が開始日に
		apstrY = apintLastYear
		apstrM = Left(apstrSyu_Syonichi,2)
		apstrD = Right(apstrSyu_Syonichi,2)
	else
		'<>の場合、週初曜日の日付を開始日に
		if cint(apintSyu_Yobi) < apintSyoYobi then	
			'週初曜日<週初日の曜日区分の場合
			apstrY = Datepart("yyyy",Dateadd("d",(apintSyoYobi-cint(apintSyu_Yobi))*-1,apintLastYear & "/" & apstrSyu_Syonichi))
			apstrM = right("00" & Datepart("m",Dateadd("d",(apintSyoYobi-cint(apintSyu_Yobi))*-1,apintLastYear & "/" & apstrSyu_Syonichi)),2)
			apstrD = right("00" & Datepart("d",Dateadd("d",(apintSyoYobi-cint(apintSyu_Yobi))*-1,apintLastYear & "/" & apstrSyu_Syonichi)),2)
		else
			'週初曜日>週初日の曜日区分の場合
			apstrY = Datepart("yyyy",Dateadd("d",(apintSyoYobi+(7-cint(apintSyu_Yobi)))*-1,apintLastYear & "/" & apstrSyu_Syonichi))
			apstrM = right("00" & Datepart("m",Dateadd("d",(apintSyoYobi+(7-cint(apintSyu_Yobi)))*-1,apintLastYear & "/" & apstrSyu_Syonichi)),2)
			apstrD = right("00" & Datepart("d",Dateadd("d",(apintSyoYobi+(7-cint(apintSyu_Yobi)))*-1,apintLastYear & "/" & apstrSyu_Syonichi)),2)
		end if			
	end if
	apintSyuSyonichi = apstrY & "/" & apstrM & "/" & apstrD
	
	'----------------------------------------------------------------------------
	'対象日FROMの週CDと曜日区分より前年の対象期間を求める
	'----------------------------------------------------------------------------
	apintSyuSyonichi = dateadd("ww",cint(agstrSyuCd)-1,apintSyuSyonichi)
	for apintIdx = 0 to 6
		if weekday(Dateadd("d",apintIdx,apintSyuSyonichi)) = weekday(agstrDateF) then
			'前年対象期間From 
			agstrDateF_Zen = Datepart("yyyy",Dateadd("d",apintIdx,apintSyuSyonichi)) & "/" & _
							 right("00" & Datepart("m",Dateadd("d",apintIdx,apintSyuSyonichi)),2) & "/" & _
							 right("00" & Datepart("d",Dateadd("d",apintIdx,apintSyuSyonichi)),2) 
			exit for
		end if
	next 

	'前年対象期間To
	agstrDateT_Zen = Datepart("yyyy",Dateadd("d",datediff("d",agstrDateF,agstrDateT),agstrDateF_Zen)) & "/" & _
					 right("00" & Datepart("m",Dateadd("d",datediff("d",agstrDateF,agstrDateT),agstrDateF_Zen)),2) & "/" & _
					 right("00" & Datepart("d",Dateadd("d",datediff("d",agstrDateF,agstrDateT),agstrDateF_Zen)),2)

	if datediff("d",agstrDateF,dateadd("yyyy",1,agstrDateF_Zen)) >= 4 or _
	   datediff("d",agstrDateF,dateadd("yyyy",1,agstrDateF_Zen)) <= -4 then 
		if agstrDateF > agstrDateF_Zen then
			agstrDateF_Zen = dateadd("d",7,agstrDateF_Zen)
			agstrDateT_Zen = dateadd("d",7,agstrDateT_Zen)
		else
			agstrDateF_Zen = dateadd("d",-7,agstrDateF_Zen)
			agstrDateT_Zen = dateadd("d",-7,agstrDateT_Zen)
		end if
	end if

	afGetHiduke_LastYear = SQL_SUCCESS

end Function
%>

<%
function afGetTenpoData()
'************************************************************************
'*  関数名　　: afGetTenpoData()
'*  版数　　　: 001
'*  機能概要　: 店舗データ取得
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2004/07/01 Ver 001 版数を001とする  by toho大森
'************************************************************************

	Dim agSQL 					'SQL文
	Dim agWhere 				'WHERE句
	Dim agWhereYOS 				'WHERE句予実
	Dim agWhereZEN 				'WHERE句前実
	Dim agWhereJIN 				'WHERE句人員
	Dim agWhereSIR 				'WHERE句仕入
	Dim agWhereJIT 				'WHERE句実働
	Dim agWhereTEN				'WHERE句店舗
	Dim intIdx 					'ループカウンタ
	Dim intIdx2 				'ループカウンタ

	Dim strUriDate  		 	'売上日
	Dim strUriDate_Zen  	 	'前年売上日
	Dim vcrSyuSyonichi_Next		'対象期間の翌年の週初日（暦上）
	Dim strSyuCd_WK 			'週CD
	Dim lngYobiKbn 				'曜日区分
	Dim lngDayCnt 				'対象期間が何日あるか
	Dim lngSyuCnt
	Dim lngSyuCntIdx

	afGetTenpoData = false

	'店舗コンボの選択値から対象店舗CD(FC版なので企業CDと合成)を配列にばらす
	apintTenpoData	= replace(Request("selTenpoList")," ","")
	agstrTenpoData  = split(cstr(apintTenpoData),",",-1,1)

	'「選択無し」または空値は0で初期化
	if apintTenpoData="" or LEFT(apintTenpoData,8)="NOSELECT" then
		redim agstrTenpoData(0)
		agstrTenpoData(0)="0"
	end if

	'SQL条件句用の対象店舗CD(企業CDと合成)の連結
	agstrMeisaiTenpo = ""
	for apintIdx = 0 to ubound(agstrTenpoData)
		agstrMeisaiTenpo = agstrMeisaiTenpo & agstrTenpoData(apintIdx)
	next

	'「選択無し」が選択された場合、対象店舗(企業店舗合成CD)を変数にセット
	if agstrTenpoData(0) = "0" then
		agstrMeisaiTenpo = Request("hidTenpoData")	'kensaku.aspの店舗コンボデータ抽出時に生成した連結店舗CD(全て)
	end if
	
	'終了年月日
	if agstrDateT >= apstrSystemDate then
'		agstrDateT = apstrSystemDate
	end if

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next

	'------------------------------------------------------------------------
	'WHERE句作成															  
	'------------------------------------------------------------------------
	agWhere    = " WHERE (A_日別売上F.企業CD=" & apstrSelKigyoCd & ")" & _
	             " AND   (A_日別売上F.売上日>='" & agstrDateF  & "'" & _
	             " AND    A_日別売上F.売上日<='" & agstrDateT  & "') "
	agWhereZEN = " WHERE (A_日別売上F.企業CD=" & apstrSelKigyoCd & ")" & _
	             " AND   (A_日別売上F.売上日>='" & agstrDateF_Zen  & "'" & _
	             " AND    A_日別売上F.売上日<='" & agstrDateT_Zen  & "') "
	agWhereYOS = " WHERE (A_日別売上予算F.企業CD=" & apstrSelKigyoCd & ")" & _
	             " AND   (A_日別売上予算F.売上日>='" & agstrDateF  & "'" & _
	             " AND    A_日別売上予算F.売上日<='" & agstrDateT  & "') "

	'勤怠予定出力区分により作成															  
	IF apintKintaiKbn = 1 then
		agWhereJIN = " WHERE (E_人員配置F.企業CD=" & apstrSelKigyoCd & ")" & _
		 			 " AND   (E_人員配置F.年月日>='" & agstrDateF  & "'" & _
					 " AND    E_人員配置F.年月日<='" & agstrDateT  & "') " 
	ELSE
		agWhereJIN = " WHERE (B_勤怠予定ﾃﾞｰﾀ.企業CD=" & apstrSelKigyoCd & ")" & _
		 			 " AND   (B_勤怠予定ﾃﾞｰﾀ.年月日>='" & agstrDateF  & "'" & _
					 " AND    B_勤怠予定ﾃﾞｰﾀ.年月日<='" & agstrDateT  & "') "              
	end if
	agWhereSIR = " WHERE (S_仕入伝票HF.企業CD=" & apstrSelKigyoCd & ")" & _
	 			 " AND   (S_仕入伝票HF.精算仕入日>='" & agstrDateF  & "'" & _
				 " AND    S_仕入伝票HF.精算仕入日<='" & agstrDateT  & "') " 
	if cint(agintKeihi)=0 then	
		agWhereSIR = agWhereSIR & " AND M_科目.経費区分<>1"
	end if		 
	agWhereJIT = " WHERE (B_日別実働時間F.企業CD=" & apstrSelKigyoCd & ")" & _
	 			 " AND   (B_日別実働時間F.年月日>='" & agstrDateF  & "'" & _
				 " AND    B_日別実働時間F.年月日<='" & agstrDateT  & "') " 

	'店舗選択なしの場合、対象店舗を自動設定
	if len(agstrMeisaiTenpo) <> 0 then
		apintLen = cint(len(agstrMeisaiTenpo))
		apintIdx = 0

		agWhereTEN = "("
		agWhere = agWhere & " AND (A_日別売上F.店舗CD IN ("
		agWhereZEN = agWhereZEN & " AND (A_日別売上F.店舗CD IN ("
		agWhereYOS = agWhereYOS & " AND (A_日別売上予算F.店舗CD IN ("
		IF apintKintaiKbn = 1 then
		    agWhereJIN = agWhereJIN & " AND (E_人員配置F.店舗CD IN ("
		ELSE
		    agWhereJIN = agWhereJIN & " AND (B_勤怠予定ﾃﾞｰﾀ.店舗CD IN ("
		end if
		agWhereSIR = agWhereSIR & " AND (S_仕入伝票HF.店舗CD IN ("
		agWhereJIT = agWhereJIT & " AND (B_日別実働時間F.店舗CD IN ("

		do until apintIdx = apintLen
			apintIdx = apintIdx + 12
			apstrTenpo = left(agstrMeisaiTenpo,apintIdx)
			if apintIdx <> 12 then
				apstrTenpo = right(apstrTenpo,12)
			end if
			if clng(left(apstrTenpo,8))=clng(apstrSelKigyoCd) then
				agWhereTEN = agWhereTEN & clng(right(apstrTenpo,4)) & ","	'対象店舗条件(汎用)
				agWhere    = agWhere & clng(right(apstrTenpo,4)) & ","
				agWhereZEN = agWhereZEN & clng(right(apstrTenpo,4)) & ","
				agWhereYOS = agWhereYOS & clng(right(apstrTenpo,4)) & ","
				agWhereJIN = agWhereJIN & clng(right(apstrTenpo,4)) & ","
				agWhereSIR = agWhereSIR & clng(right(apstrTenpo,4)) & ","
				agWhereJIT = agWhereJIT & clng(right(apstrTenpo,4)) & ","
			end if
		loop
		'最後のカンママット
		agWhereTEN = left(agWhereTEN,len(agWhereTEN)-1) & ")) "
		agWhere    = left(agWhere,len(agWhere)-1) & ")) "
		agWhereZEN = left(agWhereZEN,len(agWhereZEN)-1) & ")) "
		agWhereYOS = left(agWhereYOS,len(agWhereYOS)-1) & ")) "
		agWhereJIN = left(agWhereJIN,len(agWhereJIN)-1) & ")) "
		agWhereSIR = left(agWhereSIR,len(agWhereSIR)-1) & ")) "
		agWhereJIT = left(agWhereJIT,len(agWhereJIT)-1) & ")) "
	end if

	'------------------------------------------------------
	' ワークテーブルの基盤データ(該当店舗の指定年月日数分)作成
	'------------------------------------------------------
	Dim xIdx				'ﾙｰﾌﾟｶｳﾝﾀ
	Dim xTaisyoTen()
	Dim xResult				'検索結果
	Dim xCnt				'検索結果件数

	agSQL = "SELECT u.店舗CD,u.店舗名称 FROM "

	agSQL = agSQL & "(SELECT a.店舗CD,a.店舗名称 FROM "
	agSQL = agSQL & " (SELECT A_日別売上F.店舗CD AS 店舗CD,M店.店舗名称 "
	agSQL = agSQL & "  FROM A_日別売上F AS A_日別売上F INNER JOIN M_店舗 AS M店 ON "
	agSQL = agSQL & "   A_日別売上F.企業CD = M店.企業CD AND "
	agSQL = agSQL & "   A_日別売上F.店舗CD = M店.店舗CD "
	agSQL = agSQL & agWhere
	agSQL = agSQL & " UNION " 
	agSQL = agSQL & "  SELECT A_日別売上予算F.店舗CD,M店.店舗名称 "
	agSQL = agSQL & "  FROM A_日別売上予算F AS A_日別売上予算F INNER JOIN M_店舗 AS M店 ON "
	agSQL = agSQL & "   A_日別売上予算F.企業CD = M店.企業CD AND "
	agSQL = agSQL & "   A_日別売上予算F.店舗CD = M店.店舗CD "
	agSQL = agSQL & agWhereYOS
	agSQL = agSQL & " ) AS a "
	agSQL = agSQL & " GROUP BY a.店舗CD,a.店舗名称 "

	agSQL = agSQL & "UNION "

	agSQL = agSQL & " SELECT A_日別売上F.店舗CD,M店.店舗名称 "
	agSQL = agSQL & " FROM A_日別売上F AS A_日別売上F INNER JOIN M_店舗 AS M店 ON "
	agSQL = agSQL & " A_日別売上F.企業CD = M店.企業CD AND "
	agSQL = agSQL & " A_日別売上F.店舗CD = M店.店舗CD "
	agSQL = agSQL & agWhereZEN & ") AS u "

	agSQL = agSQL & "GROUP BY u.店舗CD,u.店舗名称 "
	agSQL = agSQL & "ORDER BY u.店舗CD,u.店舗名称 "

	xResult = cfMkArraySearchData(agSQL,xCnt,xTaisyoTen,false)		
	select case xResult
	case SQL_DATA_NONE,SQL_DATA_DEL		'データ無し処理
		afGetTenpoData = true
		exit function
	case SQL_NG							'DBエラー時処理
		call asErrorHTML(SQL_NG)
		exit function
	end select	
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	agintDataFlg=true	'データ有り
	
	'件数分繰り返す 
	for xIdx=0 to xCnt-1
		intIdx = 0			'対象期間の日のカウンタ
		lngSyuCnt = 0		'何週目かのカウンタ
		lngSyuCntIdx = 0	'一週間のカウンタ

		lngDayCnt = DATEDIFF("d",agstrDateF,agstrDateT) + 1	'対象期間日数
		strSyuCd_WK = agstrSyuCd							'対象期間開始日の週CD(何週目か)

		'対象期間の日数分ループ(1日～末日までのデータ生成)
		IF apintSyu_Yobi <= datepart("w",agstrDateF) then
			intIdx2 = datepart("w",agstrDateF) - apintSyu_Yobi
		ELSE
			intIdx2 = 7- (apintSyu_Yobi-(datepart("w",agstrDateF)))
		end if

		'対象期間の日数分ループ(月初日～月末日までのデータ生成)
		do WHILE intIdx < lngDayCnt
			strUriDate = DATEADD("d",intIdx,agstrDateF)
			strUriDate_Zen = DATEADD("d",intIdx,agstrDateF_Zen)

			IF intIdx2 = 7  then
				intIdx2 = 0
				IF vcrSyuSyonichi_Next = strUriDate then
					strSyuCd_WK = "01"
				ELSE
					strSyuCd_WK = RIGHT("00"+strSyuCd_WK+1,2)
				end if
			end if

			IF  lngSyuCntIdx = 7 then
				lngSyuCnt = lngSyuCnt + 1
				lngSyuCntIdx = 0
			end if

			lngYobiKbn = datepart("w",strUriDate)

			agSQL = "INSERT INTO WA_FC店舗別日次予実表( "
			agSQL = agSQL & "SESSIONID,作成日時,企業CD,企業名称,店舗CD,店舗名称, "
			agSQL = agSQL & "売上日,週CD,週番号,曜日区分,天候,予算金額,実績金額, "
			agSQL = agSQL & "前年売上日,前年実績金額,予算社員労働時間,予算PA労働時間, "
			agSQL = agSQL & "予算日計,実績社員労働時間,実績PA労働時間,実績日計, "
			agSQL = agSQL & "仕入金額,実績客数,FCKEY,開始日,終了日) "
		    agSQL = agSQL & "VALUES( "
			agSQL = agSQL & "'" & apstrSessionID  & "',"
			agSQL = agSQL & "'" & apstrSystemDate & "',"
			agSQL = agSQL & ""  & apstrSelKigyoCd & ","
			agSQL = agSQL & "'" & apstrSelKigyoNm & "',"
			agSQL = agSQL & ""  & xTaisyoTen(0,xIdx) & ","		'店舗CD
			agSQL = agSQL & "'" & xTaisyoTen(1,xIdx) & "',"		'店舗名称
			agSQL = agSQL & "'" & strUriDate & "',"
			agSQL = agSQL & ""  & strSyuCd_WK & ","
			agSQL = agSQL & ""  & lngSyuCnt & ","
			agSQL = agSQL & ""  & lngYobiKbn & ","
			agSQL = agSQL & "0,0,0,"
			agSQL = agSQL & "'"  & right(strUriDate_Zen,5) & "',"
			agSQL = agSQL & "0,0,0,0,0,0,0,0,0, "
			agSQL = agSQL & "'" & RIGHT("00000000" & apstrSelKigyoCd,8) & _
								  RIGHT("0000" & xTaisyoTen(0,xIdx),4) & "', "
			agSQL = agSQL & "'" & WK_agstrDateF & "', "
			agSQL = agSQL & "'" & WK_agstrDateT & "' "
			agSQL = agSQL & ")"

			if cfExecSql(agSQL) = false then 
				call asErrorHTML(SQL_NG)
				exit function
			end if

			'各カウンタのインクリメント
			intIdx = intIdx + 1
			intIdx2 = intIdx2 + 1
			lngSyuCntIdx = lngSyuCntIdx + 1
		loop
	next

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'------------------------------------------------------------------------
	' ワークテーブルの基盤データ(該当店舗の指定年月日数分)に予実データをUPDATE
	'------------------------------------------------------------------------
	agSQL = "UPDATE WA_FC店舗別日次予実表 "
	agSQL = agSQL & "SET 天候 = YOJ.天候, "
	agSQL = agSQL & "    予算金額 = YOJ.予算金額, "
	agSQL = agSQL & "    実績客数 = YOJ.実績客数, "
	agSQL = agSQL & "    実績金額 = YOJ.実績金額 "

	agSQL = agSQL & "FROM WA_FC店舗別日次予実表 AS WA INNER JOIN ("
	agSQL = agSQL & "SELECT a.企業CD,a.店舗CD,M_店舗.店舗名称,a.売上日,"
	agSQL = agSQL & " CASE WHEN A_日別売上F.天候 IS NULL THEN 0 ELSE A_日別売上F.天候 END AS 天候, "
	agSQL = agSQL & " SUM(a.予算金額) AS 予算金額, "
	agSQL = agSQL & " SUM(a.実績客数) AS 実績客数,SUM(a.実績金額) AS 実績金額 "
	agSQL = agSQL & "FROM "
	agSQL = agSQL & " (SELECT A_日別売上F.企業CD,A_日別売上F.店舗CD AS 店舗CD, "
	agSQL = agSQL & "   A_日別売上F.売上日,0 AS 予算金額,A_日別売上F.客数 AS 実績客数, "
	agSQL = agSQL & "   A_日別売上F.純売上 AS 実績金額 "
	agSQL = agSQL & "  FROM A_日別売上F "
	agSQL = agSQL & "  INNER JOIN M_店舗 ON "
	agSQL = agSQL & "   A_日別売上F.企業CD = M_店舗.企業CD AND "
	agSQL = agSQL & "   A_日別売上F.店舗CD = M_店舗.店舗CD "
	agSQL = agSQL & agWhere
	agSQL = agSQL & "  UNION " 
	agSQL = agSQL & "  SELECT A_日別売上予算F.企業CD,A_日別売上予算F.店舗CD, "
	agSQL = agSQL & "   A_日別売上予算F.売上日,A_日別売上予算F.金額 AS 予算金額, "
	agSQL = agSQL & "   0 AS 実績客数,0 AS 実績金額 "
	agSQL = agSQL & "  FROM A_日別売上予算F "
	agSQL = agSQL & "  INNER JOIN M_店舗 ON "
	agSQL = agSQL & "   A_日別売上予算F.企業CD = M_店舗.企業CD AND "
	agSQL = agSQL & "   A_日別売上予算F.店舗CD = M_店舗.店舗CD "
	agSQL = agSQL & agWhereYOS
	agSQL = agSQL & " ) AS a "
	agSQL = agSQL & "LEFT JOIN (SELECT A_日別売上F.* from A_日別売上F "
	agSQL = agSQL & "           INNER JOIN M_店舗 ON "
	agSQL = agSQL & "            A_日別売上F.企業CD = M_店舗.企業CD AND "
	agSQL = agSQL & "            A_日別売上F.店舗CD = M_店舗.店舗CD "
	agSQL = agSQL & "           WHERE A_日別売上F.企業CD = " & apstrSelKigyoCd
	agSQL = agSQL & "          ) AS A_日別売上F ON "
	agSQL = agSQL & " a.企業CD = A_日別売上F.企業CD AND "
	agSQL = agSQL & " a.店舗CD = A_日別売上F.店舗CD AND "
	agSQL = agSQL & " a.売上日 = A_日別売上F.売上日 "
	agSQL = agSQL & ",M_店舗 " 
	agSQL = agSQL & "WHERE M_店舗.企業CD = a.企業CD AND M_店舗.店舗CD = a.店舗CD "
	agSQL = agSQL & "GROUP BY a.企業CD,a.店舗CD,M_店舗.店舗名称,a.売上日,A_日別売上F.天候 "
	agSQL = agSQL & ") AS YOJ ON "
	agSQL = agSQL & "WA.企業CD = YOJ.企業CD AND "
	agSQL = agSQL & "WA.店舗CD = YOJ.店舗CD AND "
	agSQL = agSQL & "WA.売上日 = YOJ.売上日 "

	agSQL = agSQL & "WHERE WA.SESSIONID ='" & apstrSessionID & "' "
	agSQL = agSQL & "AND WA.作成日時 ='" & apstrSystemDate & "' "
	agSQL = agSQL & "AND WA.企業CD =" & apstrSelKigyoCd

	if cfExecSql(agSQL) = false then 
		call asErrorHTML(SQL_NG)
		exit function
	end if

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'------------------------------------------------------------------------
	' ワークテーブルの基盤データ(該当店舗の指定年月日数分)に前年データをUPDATE
	'------------------------------------------------------------------------
	agSQL = "UPDATE WA_FC店舗別日次予実表 "
	agSQL = agSQL & "SET 前年実績金額 = ZEN.前年実績金額 "

	agSQL = agSQL & "FROM WA_FC店舗別日次予実表 AS WA INNER JOIN ("
	agSQL = agSQL & "SELECT A_日別売上F.企業CD,A_日別売上F.店舗CD,M_店舗.店舗名称, "
	agSQL = agSQL & "RIGHT(A_日別売上F.週CD,2) AS 週CD,A_日別売上F.曜日区分, "
	agSQL = agSQL & "A_日別売上F.売上日,A_日別売上F.純売上 AS 前年実績金額 "
	agSQL = agSQL & "FROM A_日別売上F "
	agSQL = agSQL & "INNER JOIN M_店舗 ON "
	agSQL = agSQL & "A_日別売上F.企業CD = M_店舗.企業CD AND "
	agSQL = agSQL & "A_日別売上F.店舗CD = M_店舗.店舗CD "
	agSQL = agSQL & agWhereZEN  
	agSQL = agSQL & ") AS ZEN ON "
	agSQL = agSQL & "WA.企業CD = ZEN.企業CD AND "
	agSQL = agSQL & "WA.店舗CD = ZEN.店舗CD AND "
	agSQL = agSQL & "WA.曜日区分 = ZEN.曜日区分 AND "
	agSQL = agSQL & "WA.前年売上日 = right(ZEN.売上日,5) "

	agSQL = agSQL & "WHERE WA.SESSIONID ='" & apstrSessionID & "' "
	agSQL = agSQL & "AND WA.作成日時 ='" & apstrSystemDate & "' "
	agSQL = agSQL & "AND WA.企業CD =" & apstrSelKigyoCd & " "

	if cfExecSql(agSQL) = false then 
		call asErrorHTML(SQL_NG)
		exit function
	end if

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'------------------------------------------------------------------------
	' ワークテーブルの基盤データ(該当店舗の指定年月日数分)に人員データをUPDATE
	'------------------------------------------------------------------------
	agSQL = "UPDATE WA_FC店舗別日次予実表 "
	agSQL = agSQL & "SET 予算社員労働時間 = JIN.社員労働時間, "
	agSQL = agSQL & "    予算PA労働時間 = JIN.PA労働時間, "
	agSQL = agSQL & "    予算日計 = JIN.日計 "

	agSQL = agSQL & "FROM WA_FC店舗別日次予実表 AS WA INNER JOIN ("
	'勤怠予定出力区分により作成
	IF apintKintaiKbn = 1 then
		agSQL = agSQL & "SELECT a.企業CD,a.店舗CD,a.年月日,SUM(a.社員労働時間) AS 社員労働時間, "
		agSQL = agSQL & " SUM(a.PA労働時間) AS PA労働時間, "
		agSQL = agSQL & " SUM(a.社員労働時間 + a.PA労働時間) AS 日計 "
		agSQL = agSQL & "FROM ( "
		agSQL = agSQL & " SELECT E_人員配置F.企業CD,E_人員配置F.店舗CD,E_人員配置F.年月日, "
		agSQL = agSQL & "  SUM(E_人員配置F.労働時間) AS 社員労働時間,0 AS PA労働時間 "
		agSQL = agSQL & " FROM E_人員配置F "
		agSQL = agSQL & " INNER JOIN M_店舗 ON "
		agSQL = agSQL & "  E_人員配置F.企業CD = M_店舗.企業CD AND "
		agSQL = agSQL & "  E_人員配置F.店舗CD = M_店舗.店舗CD "
		agSQL = agSQL & " INNER JOIN M_社員 ON "
		agSQL = agSQL & "  E_人員配置F.企業CD = M_社員.企業CD AND "
		agSQL = agSQL & "  E_人員配置F.店舗CD = M_社員.店舗CD AND "
		agSQL = agSQL & "  E_人員配置F.社員CD = M_社員.社員CD "
		agSQL = agSQL & agWhereJIN
		agSQL = agSQL & " AND M_社員.社員区分 = 0 "
		agSQL = agSQL & " GROUP BY E_人員配置F.企業CD,E_人員配置F.店舗CD,E_人員配置F.年月日 "

		agSQL = agSQL & " UNION "

		agSQL = agSQL & " SELECT E_人員配置F.企業CD,E_人員配置F.店舗CD,E_人員配置F.年月日, "
		agSQL = agSQL & "  0 AS 社員労働時間,SUM(E_人員配置F.労働時間) AS PA労働時間 "
		agSQL = agSQL & " FROM E_人員配置F "
		agSQL = agSQL & " INNER JOIN M_店舗 ON "
		agSQL = agSQL & "  E_人員配置F.企業CD = M_店舗.企業CD AND "
		agSQL = agSQL & "  E_人員配置F.店舗CD = M_店舗.店舗CD "
		agSQL = agSQL & " INNER JOIN M_社員 ON "
		agSQL = agSQL & "  E_人員配置F.企業CD = M_社員.企業CD AND "
		agSQL = agSQL & "  E_人員配置F.店舗CD = M_社員.店舗CD AND "
		agSQL = agSQL & "  E_人員配置F.社員CD = M_社員.社員CD "
		agSQL = agSQL & agWhereJIN
		agSQL = agSQL & " AND M_社員.社員区分 > 0 "
		agSQL = agSQL & " GROUP BY E_人員配置F.企業CD,E_人員配置F.店舗CD,E_人員配置F.年月日 "
		agSQL = agSQL & " ) AS a "
		agSQL = agSQL & "GROUP BY a.企業CD,a.店舗CD,a.年月日 "
	else
		agSQL = agSQL & "SELECT 企業CD,店舗CD,年月日,社員H AS 社員労働時間,"
		agSQL = agSQL & "PAH AS PA労働時間,(社員H + PAH) AS 日計 "
		agSQL = agSQL & "FROM B_勤怠予定ﾃﾞｰﾀ "
		agSQL = agSQL & agWhereJIN 
	end if

	agSQL = agSQL & ") AS JIN ON "
	agSQL = agSQL & "WA.企業CD = JIN.企業CD AND "
	agSQL = agSQL & "WA.店舗CD = JIN.店舗CD AND "
	agSQL = agSQL & "WA.売上日 = JIN.年月日 "

	agSQL = agSQL & "WHERE WA.SESSIONID ='" & apstrSessionID & "' "
	agSQL = agSQL & "AND WA.作成日時 ='" & apstrSystemDate & "' "
	agSQL = agSQL & "AND WA.企業CD =" & apstrSelKigyoCd & " "

	if cfExecSql(agSQL) = false then 
		call asErrorHTML(SQL_NG)
		exit function
	end if

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'------------------------------------------------------------------------
	' ワークテーブルの基盤データ(該当店舗の指定年月日数分)に実働データをUPDATE
	'------------------------------------------------------------------------
	agSQL = "UPDATE WA_FC店舗別日次予実表 "
	agSQL = agSQL & "SET 実績社員労働時間 = JIT.社員労働時間, "
	agSQL = agSQL & "    実績PA労働時間 = JIT.PA労働時間, "
	agSQL = agSQL & "    実績日計 = JIT.日計 "

	agSQL = agSQL & "FROM WA_FC店舗別日次予実表 AS WA INNER JOIN ("
	agSQL = agSQL & "SELECT B_日別実働時間F.企業CD,B_日別実働時間F.店舗CD, "
	agSQL = agSQL & " B_日別実働時間F.年月日, "
	agSQL = agSQL & " SUM(B_日別実働時間F.社員実労H) AS 社員労働時間, "
	agSQL = agSQL & " SUM(B_日別実働時間F.PA実労H) AS PA労働時間, "
	agSQL = agSQL & " SUM(B_日別実働時間F.社員実労H + B_日別実働時間F.PA実労H) AS 日計 "
	agSQL = agSQL & "FROM B_日別実働時間F "
	agSQL = agSQL & "INNER JOIN M_店舗 ON "
	agSQL = agSQL & " B_日別実働時間F.企業CD = M_店舗.企業CD AND "
	agSQL = agSQL & " B_日別実働時間F.店舗CD = M_店舗.店舗CD "
	agSQL = agSQL & agWhereJIT
	agSQL = agSQL & "GROUP BY B_日別実働時間F.企業CD,B_日別実働時間F.店舗CD, "
	agSQL = agSQL & "B_日別実働時間F.年月日 "
	agSQL = agSQL & ") AS JIT ON "
	agSQL = agSQL & "WA.企業CD = JIT.企業CD AND "
	agSQL = agSQL & "WA.店舗CD = JIT.店舗CD AND "
	agSQL = agSQL & "WA.売上日 = JIT.年月日 "

	agSQL = agSQL & "WHERE WA.SESSIONID ='" & apstrSessionID & "' "
	agSQL = agSQL & "AND WA.作成日時 ='" & apstrSystemDate & "' "
	agSQL = agSQL & "AND WA.企業CD =" & apstrSelKigyoCd & " "

	if cfExecSql(agSQL) = false then 
		call asErrorHTML(SQL_NG)
		exit function
	end if

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'------------------------------------------------------------------------
	' ワークテーブルの基盤データ(該当店舗の指定年月日数分)に仕入データをUPDATE
	'------------------------------------------------------------------------
	agSQL = "UPDATE WA_FC店舗別日次予実表 "
	agSQL = agSQL & "SET 仕入金額 = SIR.店舗伝票合計金額 "

	agSQL = agSQL & "FROM WA_FC店舗別日次予実表 AS WA INNER JOIN ("
	agSQL = agSQL & "SELECT S_仕入伝票HF.企業CD,S_仕入伝票HF.店舗CD, "
	agSQL = agSQL & " S_仕入伝票HF.精算仕入日, " 
	agSQL = agSQL & " SUM(CASE WHEN S_仕入伝票HF.伝票区分 = 1 THEN -1*S_仕入伝票HF.店舗伝票合計金額 ELSE "
	agSQL = agSQL & "     S_仕入伝票HF.店舗伝票合計金額 END) AS 店舗伝票合計金額 "
	agSQL = agSQL & "FROM S_仕入伝票HF,M_店舗,M_科目 "
	agSQL = agSQL & agWhereSIR
	agSQL = agSQL & "AND M_店舗.企業CD = S_仕入伝票HF.企業CD "
	agSQL = agSQL & "AND M_店舗.店舗CD = S_仕入伝票HF.店舗CD "
	agSQL = agSQL & "AND M_科目.企業CD = S_仕入伝票HF.企業CD "
	agSQL = agSQL & "AND M_科目.科目CD = S_仕入伝票HF.科目CD "
	agSQL = agSQL & "GROUP BY S_仕入伝票HF.企業CD,S_仕入伝票HF.店舗CD, "
	agSQL = agSQL & "S_仕入伝票HF.精算仕入日 " 
	agSQL = agSQL & ") AS SIR ON "
	agSQL = agSQL & "WA.企業CD = SIR.企業CD AND "
	agSQL = agSQL & "WA.店舗CD = SIR.店舗CD AND "
	agSQL = agSQL & "WA.売上日 = SIR.精算仕入日 "

	agSQL = agSQL & "WHERE WA.SESSIONID ='" & apstrSessionID & "' "
	agSQL = agSQL & "AND WA.作成日時 ='" & apstrSystemDate & "' "
	agSQL = agSQL & "AND WA.企業CD =" & apstrSelKigyoCd & " "

	if cfExecSql(agSQL) = false then 
		call asErrorHTML(SQL_NG)
		exit function
	end if

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	afGetTenpoData = true
	
end function
%>

<%
function afOpenRpt()
'************************************************************************
'*  関数名　　: function afOpenRpt() 
'*  版数　　　: 001
'*  機能概要　: ﾚﾎﾟｰﾄ表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/07/08 Ver 001 版数を001とする  by toho大森
'************************************************************************

	Dim apintIdx				'ﾙｰﾌﾟｶｳﾝﾀ

	Dim xTaisyo()		'表示対象データ
	Dim xResult			'検索結果
	Dim xCnt			'検索結果件数
	
	on error resume next

	'ワークテーブルのデータをレポートへ渡す
	'---*---*---通　常---*---*---
	apstrSQL = "SELECT "
	apstrSQL = apstrSQL & "企業CD,企業名称, "
	apstrSQL = apstrSQL & "店舗CD,店舗名称,週CD,週番号,売上日,曜日区分,天候, "
	apstrSQL = apstrSQL & "予算金額,実績客数,実績金額,前年実績金額, "
	apstrSQL = apstrSQL & "予算社員労働時間,予算PA労働時間,予算日計, "
	apstrSQL = apstrSQL & "実績社員労働時間,実績PA労働時間,実績日計,仕入金額, "
	apstrSQL = apstrSQL & "開始日,終了日 "
	apstrSQL = apstrSQL & "FROM WA_FC店舗別日次予実表 "
	apstrSQL = apstrSQL & "WHERE SESSIONID = '" & apstrSessionID & "' "
	apstrSQL = apstrSQL & "AND 作成日時 = '" & apstrSystemDate & "' "
	apstrSQL = apstrSQL & "AND 売上日 >= 開始日 "
	apstrSQL = apstrSQL & "AND 売上日 <= 終了日 "

	'---*---*---総合計---*---*---
	if  apintGoukeiFLG = 1 then
'		apstrSQL_GOKE = "SELECT "
		apstrSQL = apstrSQL & "UNION SELECT "
		if Request("selKigyoList")<>"" then
			apstrSQL = apstrSQL & "99999999 AS 企業CD,'総 合 計' AS 企業名称, "
		else
			apstrSQL = apstrSQL & "企業CD,企業名称, "
		end if
		apstrSQL = apstrSQL & "9999 AS 店舗CD,'総 合 計' AS 店舗名称,0 AS 週CD,週番号, "
		apstrSQL = apstrSQL & "売上日,曜日区分,0 AS 天候,SUM(予算金額) AS 予算金額, "
		apstrSQL = apstrSQL & "SUM(実績客数) AS 実績客数,SUM(実績金額) AS 実績金額, "
		apstrSQL = apstrSQL & "SUM(前年実績金額) AS 前年実績金額, "
		apstrSQL = apstrSQL & "SUM(予算社員労働時間) AS 予算社員労働時間, "
		apstrSQL = apstrSQL & "SUM(予算PA労働時間) AS 予算PA労働時間, "
		apstrSQL = apstrSQL & "SUM(予算日計) AS 予算日計, "
		apstrSQL = apstrSQL & "SUM(実績社員労働時間) AS 実績社員労働時間, "
		apstrSQL = apstrSQL & "SUM(実績PA労働時間) AS 実績PA労働時間, "
		apstrSQL = apstrSQL & "SUM(実績日計) AS 実績日計, "
		apstrSQL = apstrSQL & "SUM(仕入金額) AS 仕入金額, "
		apstrSQL = apstrSQL & "MIN(開始日),MIN(終了日) "
		apstrSQL = apstrSQL & "FROM WA_FC店舗別日次予実表 "
		apstrSQL = apstrSQL & "WHERE SESSIONID = '" & apstrSessionID & "' "
		apstrSQL = apstrSQL & "AND 作成日時 = '" & apstrSystemDate & "' "
		apstrSQL = apstrSQL & "AND 売上日 >= 開始日 "
		apstrSQL = apstrSQL & "AND 売上日 <= 終了日 "
		apstrSQL = apstrSQL & "GROUP BY 売上日,曜日区分,週番号 " 
		if Request("selKigyoList")="" then
			apstrSQL = apstrSQL & ",企業CD,企業名称 "
		end if
	end if

	apstrSQL = apstrSQL & "ORDER BY 企業CD,店舗CD,売上日 "

	xResult = cfMkArraySearchData(apstrSQL,xCnt,xTaisyo,false)
	select case xResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(SQL_DATA_NONE)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(SQL_NG)
		exit function
	end select	
	
	'ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ作成
	'★★★★ここから★★★★★

	Set rptServer = CreateObject(AR_GAR280 & ".ReportServer")
	rptServer.rptConnectString = DB_CONNECTSTRING_ARPT
	rptServer.SQL = ""
	iWhichRpt = CInt(Request.QueryString("cboReport"))

	rptServer.Report = cint(RPT_gar280)
	rptServer.EnhancedLogging=False
	rptServer.RptPath = RPT_OUTPUT_PATH

	'ﾊﾟﾗﾒｰﾀ指定(ﾍﾟｰｼﾞ・日付・時間・企業名・対象年月日・表示順・SQL・合計SQL)
	rptServer.PagePtn             = Request("hidPage")
	rptServer.DatePtn             = Request("hidDate")
	rptServer.timePtn             = Request("hidTime")
	rptServer.SessionId           = SESSION.SessionID
	rptServer.RecordTime		  = apstrSystemDate
	
	rptServer.gar240_KigyoCD      = Session("Wk_ComCd")
	rptServer.gar240_KigyoNM      = Session("Wk_ComName")
	rptServer.gar240_Taisyobi     = agstrHeader
	rptServer.gar240_SQL_GK		  = Request("selKigyoList")	'通常版と帳票DLL共通の為、起動元識別子として付加
	rptServer.SQL                 = apstrSQL
	
	'レポートを作成します。
	bRunSuccess = rptServer.RunReport()

	fName = rptServer.FileName

	'操作監視履歴(検索終了)
	if PG_KANSHI="ON" then
		call cfSrchWriteEndLog(false,apstrSystemDate)
	end if

	'ﾃﾞｰﾀﾍﾞｰｽｸﾛｰｽﾞ
	call cfCloseDatabase

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆
%>
<script language="javascript">
<!--
	ajPrevOn();
//-->
</script>
<%

	If  bRunSuccess  Then ' 成功
		'ActiveX Controlのコードを作成します。
		Call SendActiveXHTML(false,"parent.fraCommand.afPreview();")
	Else '<!-- rptServer.RunReport() 失敗 -->
		Call SendRunReportError()
	End If
			
	Set rptServer = Nothing

	Call CloseAndCleanup()

	'★★★★ここまで★★★★★

	afOpenRpt = true

end function
%>

<%
Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: apintError(IN):SQL_DATA_NONE･･･ﾃﾞｰﾀ無し・SQL_NG･･･ﾃﾞｰﾀﾍﾞｰｽｴﾗｰ
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/07/08 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim apstrMsg  'エラーメッセージ
	
	'エラー分別
	select case apintError
	case SQL_DATA_NONE
		apstrMsg = "検索データはありませんでした"
	case SQL_NG
		apstrMsg = "処理がタイムアウトになりました。<br>時間をおいて再度実行してください"
	case ELSE
		apstrMsg = "WKテーブルの作成に失敗しました"
	end select

	if cint(apintError)<>99 then
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(false,apstrSystemDate)
		end if
	end if

'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_F()
		call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆
	
	'HTML作成
%>
	<!--<body onload="setTimeout('csClrRPTSTATUS()',3000)">-->
	<BODY onload="ajPrevOn();">
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red" size="4"><strong><% = apstrMsg%><strong></font>
	</td></tr>
	</table>
	</center>

	</body>
	</html>
	
<%
end sub
%>

<%
Function afMakeSql(apGKFlg,apstrSystemDate)
'************************************************************************
'*  関数名　　: Function afMakeSql(apGKFlg)
'*  版数　　　: 001
'*  機能概要　: SQL作成
'*  引数　　　: 無し

'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/07/08 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim apstrSql	'検索SQL文

	if apGKFlg = 0 then
		'通常時のSQL
		apstrSql = "SELECT 店舗CD,店舗名称,週CD,週番号,売上日,曜日区分,天候, "
		apstrSql = apstrSql & "予算金額,実績客数,実績金額,前年実績金額, "
		apstrSql = apstrSql & "予算社員労働時間,予算PA労働時間,予算日計, "
		apstrSql = apstrSql & "実績社員労働時間,実績PA労働時間,実績日計,仕入金額 "
		apstrSql = apstrSql & "FROM WA_店舗別日次予実表 "
		apstrSql = apstrSql & "WHERE SESSIONID = '" & SESSION.SessionID & "' "
		apstrSql = apstrSql & "AND 作成日時 = '" & apstrSystemDate & "' "
		apstrSql = apstrSql & "AND 企業CD = " & apstrSelKigyoCd
	else
		'総合計時のSQL
		apstrSql = " UNION SELECT 99999 AS 店舗CD,'総 合 計' AS 店舗名称,週CD,週番号, "
		apstrSql = apstrSql & "売上日,曜日区分,0 AS 天候,SUM(予算金額) AS 予算金額, "
		apstrSql = apstrSql & "SUM(実績客数) AS 実績客数,SUM(実績金額) AS 実績金額, "
		apstrSql = apstrSql & "SUM(前年実績金額) AS 前年実績金額, "
		apstrSql = apstrSql & "SUM(予算社員労働時間) AS 予算社員労働時間, "
		apstrSql = apstrSql & "SUM(予算PA労働時間) AS 予算PA労働時間, "
		apstrSql = apstrSql & "SUM(予算日計) AS 予算日計, "
		apstrSql = apstrSql & "SUM(実績社員労働時間) AS 実績社員労働時間, "
		apstrSql = apstrSql & "SUM(実績PA労働時間) AS 実績PA労働時間, "
		apstrSql = apstrSql & "SUM(実績日計) AS 実績日計, "
		apstrSql = apstrSql & "SUM(仕入金額) AS 仕入金額 "
		apstrSql = apstrSql & "FROM WA_店舗別日次予実表 "
		apstrSql = apstrSql & "WHERE SESSIONID = '" & SESSION.SessionID & "' "
		apstrSql = apstrSql & "AND 作成日時 = '" & apstrSystemDate & "' "
		apstrSql = apstrSql & "AND 企業CD = " & apstrSelKigyoCd & " "
		apstrSql = apstrSql & "GROUP BY 売上日,曜日区分,週CD,週番号 " 
	end if

	afMakeSql = apstrSql

end function
%>

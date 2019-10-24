<%@ Language=VBScript %>
<% option explicit%>

<%
'************************************************************************
'*  ファイル名      : crw.asp
'*  版数            : 001
'*  機能概要        : レポート表示
'*  備考            :
'*  更新履歴        : 2006/06/09 Ver 6.6.16 検索条件の「業態別」「地区別」に「店舗別」追加
'*                                          検索条件に「店舗順、金額順、客数順、客単価順」追加 by T.Yoshimura
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<%
Response.Buffer = TRUE 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
%>

<!--#INCLUDE FILE="../../common/include.asp"-->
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
//-->
</script>
<%
Dim apFcOwnerKigyoCd		'ﾛｸﾞｲﾝ企業CD(FCｵｰﾅｰ企業)
'2006/06/09 Ver 6.6.16 by T.Yoshimura----BEGIN
Dim apFcOwnerKigyoNm		'ﾛｸﾞｲﾝ企業名称(FCｵｰﾅｰ企業)
'2006/06/09 Ver 6.6.16 by T.Yoshimura---END
Dim apstrSessionID			'SESSIONID
Dim apstrSystemDate			'システム日付(帳票作成日付)
Dim apstrSelKigyoCd			'選択企業コード
Dim apstrSelKigyoNm			'選択企業名所
Dim apstrTenpoData			'店舗選択ﾃﾞｰﾀ
Dim apintYearF				'年
Dim apintMonthF				'月
Dim apintDateF				'日
Dim apintYearT				'年
Dim apintMonthT				'月
Dim apintDateT				'日
Dim apintSort				'ｿｰﾄ順
Dim apintRuiDef				'累計表示ﾌﾗｸﾞ(表示条件)
Dim apintJyoken				'検索条件
'2006/06/06 Ver 6.6.16 by T.Yoshimura----BEGIN
Dim apintSequence			'表示順序
Dim xRuikeiShitei			'累計指定フラグ（ActiveReport通知用）
'2006/06/06 Ver 6.6.16 by T.Yoshimura---END
Dim apintKintaiKbn			'勤怠予定区分(0:勤怠ｱｯﾌﾟﾛｰﾄﾞ,1:ｼﾌﾄ)
Dim apintGokeiFlg			'合計表示ﾌﾗｸﾞ

Dim apstrKessanD			'決算日
Dim apstrKessanM			'決算月
Dim apintNendoFlg			'年度ﾌﾗｸﾞ
Dim apintGetudoFlg			'月度ﾌﾗｸﾞ

Dim apstrDateF					'対象日FROM
Dim apstrDateT					'対象日TO
Dim apstrRuikeiDateF			'対象日累計FROM
Dim apstrRuikeiDateT			'対象日累計TO
Dim apstrHeader					'対象日ﾍｯﾀﾞ
Dim apintRuikei					'累計表示ﾌﾗｸﾞ
Dim apstrSql					'SQL文
Dim apstrYoubi
Dim apintZennenKbn				'前年実績表示ﾌﾗｸﾞ
Dim apintKizonKbn				'前年対比計算区分

Dim apWk_DateF
Dim apWk_DateT
Dim apWk_RuiDateF
Dim apWk_RuiDateT

	call asMain
	
	'ＤＢ接続解除
	call cfCloseDatabase

'☆☆☆　Satus表示　☆☆☆☆
	call csClsPGSTATUS()	'異常終了時対応
'☆☆☆　Satus表示　☆☆☆☆

Sub asMain()
'************************************************************************
'*  関数名      : Sub asMain()
'*  版数        : 001
'*  機能概要    : ﾒｲﾝ処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2004/06/04 Ver 001 版数を001とする  by 山村
'*              : 2006/06/16 Ver 6.6.16 検索条件の「業態別」「地区別」に「店舗別」追加
'*                                      検索条件に「店舗順、金額順、客数順、客単価順」追加 by T.Yoshimura
'************************************************************************
Dim xIdx				'ﾙｰﾌﾟｶｳﾝﾀ
Dim xTaisyoKigyo()		'表示対象企業
Dim xSql				'SQL
Dim xResult				'検索結果
Dim xCnt				'検索結果件数

	'ｾｯｼｮﾝﾁｪｯｸ
	if not cfSessionChk then exit sub

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_H()
'☆☆☆　Satus表示　☆☆☆☆

	apFcOwnerKigyoCd = Session("Wk_ComCd")			'FCジー
'2006/06/09 Ver 6.6.16 by T.Yoshimura----BEGIN
	apFcOwnerKigyoNm = Session("wk_ComName")
'2006/06/09 Ver 6.6.16 by T.Yoshimura----END
	apstrSessionID   = session.SessionID			'SESSIONID	
	apstrSystemDate  = cfSetDatetime()				'システム日付
	'引継ぎ情報
	apstrSelKigyoCd	 = Request("selKigyoList")		'企業CD
	if apstrSelKigyoCd="" then
		apstrSelKigyoCd=Session("Wk_ComCd")
		apFcOwnerKigyoCd=""
	end if
	apintSort        = Request("rdoSort")			'ｿｰﾄ順
	apintJyoken      = Request("rdoJyoken")			'検索条件
'2006/06/06 Ver 6.6.16 by T.Yoshimura----BEGIN
	apintSequence    = Request("rdoSequence")		'表示順序
'2006/06/06 Ver 6.6.16 by T.Yoshimura---END
	apintKizonKbn    = Request("rdoKizon")			'前年対比計算区分
	apstrTenpoData   = Request("selTenpoList")		'選択店舗
	apintRuiDef      = Request("rdoRuikei")			'累計表示	
	if apstrSelKigyoCd<>"0" then
		apintGokeiFlg    = 0						'合計表示ﾌﾗｸﾞ（合計非表示）
	else
		apintGokeiFlg    = 1						'合計表示ﾌﾗｸﾞ
	end if
	
	apcntStatus      = 20
	'ＤＢ接続
	if cfConnectDatabase = false then exit sub
	
	'操作監視履歴(検索開始)
	if PG_KANSHI="ON" then
		call cfSrchWriteLog(false,apstrSystemDate)
	end if


	'表示対象企業取得(企業単位)
	xSql = " SELECT M_企業.企業CD,決算日,決算月,月度ﾌﾗｸﾞ,年度ﾌﾗｸﾞ,企業略称,IsNull(勤怠予定出力区分,0)"
	xSql = xSql & " FROM M_企業"
    xSql = xSql & " LEFT JOIN M_企業修正"
    xSql = xSql & " ON M_企業.企業CD=M_企業修正.企業CD"
    if apFcOwnerKigyoCd<>"" then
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
	end if
	if apstrSelKigyoCd<>"0" then
	'選択企業あり
		xSql = xSql & " WHERE M_企業.企業CD=" & apstrSelKigyoCd
	end if
	xSql = xSql & " ORDER BY M_企業.企業CD"
	xResult = cfMkArraySearchData(xSql,xCnt,xTaisyoKigyo,false)		
	select case xResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(0)
		exit sub
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(SQL_NG)
		exit sub
	end select	
	
	'取得した企業分繰り返す
	for xIdx=0 to xCnt-1
	
		apstrSelKigyoCd = xTaisyoKigyo(0,xIdx)		'企業CD
		apstrSelKigyoNm = xTaisyoKigyo(5,xIdx)		'企業名称
		apstrKessanD = cint(xTaisyoKigyo(1,xIdx))	'決算日
		apstrKessanM = cint(xTaisyoKigyo(2,xIdx))	'決算月
		apintNendoFlg = cint(xTaisyoKigyo(4,xIdx))	'年度ﾌﾗｸﾞ
		apintGetudoFlg = cint(xTaisyoKigyo(3,xIdx))	'月度ﾌﾗｸﾞ
		apintKintaiKbn = cint(xTaisyoKigyo(6,xIdx))	'勤怠予定出力区分(0:シフト,1:勤怠予定)
		
		if afGetHiduke<>SQL_SUCCESS then	'日付ﾃﾞｰﾀｾｯﾄ
			call asErrorHTML(99)
			Exit Sub
		end if
		
		if Not(afGetTenpoData()) then
			Exit Sub
		end if
			
	next
	
'2006/06/16 Ver 6.6.16 by T.Yoshimura----BEGIN
	'年別のときと、累計表示なしのときはﾌﾗｸﾞをたてる
	if apintJyoken = "1" or apintRuikei = 0 or apintRuiDef = "0" then
		'＜累計表示無し＞
		xRuikeiShitei = 1
	else
		'＜累計表示あり＞
		xRuikeiShitei = 0
	end if
	if afWkUpdate=false then
		Exit Sub
	end if
'2006/06/16 Ver 6.6.16 by T.Yoshimura----END
	
	if afOpenRpt=false then				'ｽﾄｱﾄﾞ作成・ﾚﾎﾟｰﾄ表示
'		call asErrorHTML(99)
	end if
	

end sub
%>

<%
Function afGetHiduke
'************************************************************************
'*  関数名      : Function afGetHiduke()
'*  版数        : 001
'*  機能概要    : 対象日付・累積日付ｹﾞｯﾄ
'*  引数        : 
'*  戻り値      : 
'*  備考        :
'*  更新履歴    : 2001/07/30 Ver 001 版数を001とする  by 林田
'************************************************************************
Dim xCnt				'対象日FROM～TOの間
Dim xFrom
Dim xTo
Dim xTemp
Dim xWk_KessanM			'決算月

	apintYearF  = Request("TaisyoFrom_Year")
	apintMonthF = right("00" & Request("TaisyoFrom_Month"),2)
	apintDateF  = right("00" & Request("TaisyoFrom_Day"),2)
	apintYearT  = Request("TaisyoTo_Year")
	apintMonthT = right("00" & Request("TaisyoTo_Month"),2)
	apintDateT  = right("00" & Request("TaisyoTo_Day"),2)
	apintZennenKbn = 1	'初期化	
	
	Select Case apintJyoken
	'年度指定
	Case "1"
		'対象期間FROM
		apstrDateF = apintYearF 
		'対象期間TO
		apstrDateT = apintYearT
		'ﾍｯﾀﾞ
		call csChangeNendo(apintYearF ,right("0" & apstrKessanM,2),right("0" & apstrKessanD,2),apintNendoFlg,apintGetudoFlg,xFrom,xTemp)
		call csChangeNendo(apintYearT ,right("0" & apstrKessanM,2),right("0" & apstrKessanD,2),apintNendoFlg,apintGetudoFlg,xTemp,xTo)
		
		'前年実績、比率表示
		if xFrom <= Format(Dateadd("yyyy",-1,xTo),"yyyy/mm/dd") then
			apintZennenKbn = 0
		end if

		apstrHeader = left(apstrDateF,4) & "年度" & _
					  " ～ " & left(apintYearT,4) & "年度" & _
					  "　　" & _
					  left(xFrom,4) & "年" & _
					  mid(xFrom,6,2) & "月" & _
					  right(xFrom,2) & "日" & _
					  " ～ " & _
					  left(xTo,4) & "年" & _
					  mid(xTo,6,2) & "月" & _
					  right(xTo,2) & "日" 
		'累計表示無し
		apintRuikei = 0		
	'月度指定
	Case "2"
		'対象期間FROM
		apstrDateF = apintYearF & "/" & apintMonthF
		call csGetGetudoDate(apstrDateF,right("0" & apstrKessanD,2),apintGetudoFlg,xFrom,xTemp)
		'対象期間TO
		apstrDateT = apintYearT & "/" & apintMonthT
		call csGetGetudoDate(apstrDateT,right("0" & apstrKessanD,2),apintGetudoFlg,xTemp,xTo)
		
		'前年実績、比率表示
		if xFrom <= Format(Dateadd("yyyy",-1,xTo),"yyyy/mm/dd") then
			apintZennenKbn = 0
		end if
		
		xWk_KessanM =  cint(apstrKessanM) + 1
		if (xWk_KessanM = 13) then
			xWk_KessanM  = "01"
		else
			xWk_KessanM = right("00" & xWk_KessanM,2)
		end if
		
		'年度チェック
		if (cfGetNendo(apstrDateF,right("0" & apstrKessanM,2),apintNendoFlg) = cfGetNendo(apstrDateT,right("0" & apstrKessanM,2),apintNendoFlg)) then
			'＜累計表示あり＞
			apintRuikei = 1
		else
			'＜累計表示無し＞
			apintRuikei = 0
		end if
		
		'③累計対象日FROM
		'判断条件バグ修正 -2006/03/09
		if (cint(apstrKessanM) < cint(apintMonthF)) or (cint(apstrKessanM) = 12) then
			apstrRuikeiDateF = apintYearF & "/" & xWk_KessanM
		else
			apstrRuikeiDateF = apintYearF - 1 & "/" & xWk_KessanM
		end if

		'④累計対象日TO
		apstrRuikeiDateT = apintYearT & "/" & apintMonthT
		'ﾍｯﾀﾞ
		apstrHeader = left(apstrDateF,4) & "年" & _
					  mid(apstrDateF,6,2) & "月度" & _
					  " ～ " 
		apstrHeader = apstrHeader & _
				  left(apstrDateT,4) & "年" & _
				  mid(apstrDateT,6,2) & "月度"
		apstrHeader = apstrHeader & _
				  "　　" & _
				  left(xFrom,4) & "年" & _
				  mid(xFrom,6,2) & "月" & _
				  right("00" & xFrom,2) & "日" & _
				  " ～ " & _
				  left(xTo,4) & "年" & _
				  mid(xTo,6,2) & "月" & _
				  right(xTo,2) & "日"
	'日指定
	Case "3","4"
		'対象日FROM
		apstrDateF = apintYearF & "/" & apintMonthF & "/" & apintDateF
		'対象日TO
		apstrDateT = apintYearT & "/" & apintMonthT & "/" & apintDateT

		xFrom = cfChangeNengetudo(apstrDateF,apstrKessanM,right("0" & apstrKessanD,2),apintNendoFlg,apintGetudoFlg)
		xTo = cfChangeNengetudo(apstrDateT,apstrKessanM,right("0" & apstrKessanD,2),apintNendoFlg,apintGetudoFlg)

		'前年実績、比率表示
		if apstrDateF <= Format(Dateadd("yyyy",-1,apstrDateT),"yyyy/mm/dd") then
			apintZennenKbn = 0
		end if

		if (xFrom = xTo) then
			'＜累計表示あり＞
			apintRuikei = 1
		else
			'＜累計表示なし＞
			apintRuikei = 0
		end if
		'③累計対象日FROM
		if (apstrKessanD = 99) then
			apstrRuikeiDateF = left(apstrDateF,8) & "01"
		else
		
			if (right(apstrDateF,2) > right("00" & apstrKessanD,2)) then
				apstrRuikeiDateF = left(apstrDateF,8) & right("00" & apstrKessanD,2)
				apstrRuikeiDateF = left(apstrDateF,8) & right("00" & datepart("d",dateadd("d",1,apstrRuikeiDateF)),2)			
			else
				
				apstrRuikeiDateF = left(apstrDateF,8) & right("00" & apstrKessanD,2)
				apstrRuikeiDateF = left(apstrDateF,8) & right("00" & datepart("d",dateadd("d",1,apstrRuikeiDateF)),2)
				apstrRuikeiDateF = datepart("yyyy",dateadd("m",-1,apstrRuikeiDateF)) & "/" & right("00" & datepart("m",dateadd("m",-1,apstrRuikeiDateF)),2) & "/" & right(apstrRuikeiDateF,2)
			end if
		end if	
		'④累計対象日TO
		apstrRuikeiDateT = apintYearT & "/" & apintMonthT & "/" & apintDateT
		'ﾍｯﾀﾞ
		'FROM～TOが同じ日は、天候も表示する
		if apstrDateF = apstrDateT then
			apstrHeader = left(apstrDateF,4) & "年" & _
						  mid(apstrDateF,6,2) & "月" & _
						  right(apstrDateF,2) & "日"
		else
			apstrHeader = left(apstrDateF,4) & "年" & _
						  mid(apstrDateF,6,2) & "月" & _
						  right(apstrDateF,2) & "日" & _
						  " ～ " & _
						  left(apstrDateT,4) & "年" & _
						  mid(apstrDateT,6,2) & "月" & _
						  right(apstrDateT,2) & "日"
		end if
		xFrom=apstrDateF
		xTo=apstrDateT
	End Select

	if apWk_DateF<>"" then
		if apWk_DateF<>xFrom or apWk_DateT<>xTo or _
		   apWk_RuiDateF<>apstrRuikeiDateF or apWk_RuiDateT<>apstrRuikeiDateT then
		   apintGokeiFlg=0
		 end if
	end if
	
	apWk_DateF		= xFrom
	apWk_DateT		= xTo
	apWk_RuiDateF	= apstrRuikeiDateF
	apWk_RuiDateT   = apstrRuikeiDateT


	afGetHiduke = SQL_SUCCESS

end Function
%>

<%
function afGetTenpoData()
'************************************************************************
'*  関数名      : afGetTenpoData()
'*  版数        : 001
'*  機能概要    : 店舗データ取得
'*  引数        : 
'*  戻り値      : 
'*  備考        :
'*  更新履歴    : 2003/11/20 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xTemp					'Temp
Dim xTempTbl()				'Temp配列
Dim apstrTable				'テーブル名
Dim xTenpoMSQL				'店舗絞込みSQL
Dim apstrZenRuikeiDateF		'前年累計FROM
Dim apstrZenRuikeiDateT		'前年累計TO
Dim apTenpoData()			'店舗データ
Dim xTenpoLoop				'INDEX
Dim xDataLoop				'INDEX
Dim xCol					'INDEX
Dim xTenpoS					'新店判断開始日
Dim xTenpoE					'閉店判断終了日
Dim xMonthF					'検索開始月
Dim xMonthT					'検索終了月
Dim xWorkTimeF				'勤怠予定取得開始日
Dim xWorkTimeT				'勤怠予定取得終了日
Dim xWorkTimeRuiF			'勤怠予定取得開始日(累計)
Dim xWorkTimeRuiT			'勤怠予定取得終了日(累計)

Dim xZenF
Dim xZenT
Dim xTempDate

Dim xSpan

	afGetTenpoData = false

	'店舗絞込み(ｻﾌﾞｸｴﾘ)
    xTenpoMSQL = " (SELECT * FROM M_店舗 WHERE 店舗区分=0"
    if apFcOwnerKigyoCd<>"" then
		xTenpoMSQL = xTenpoMSQL & " AND FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd
	end if
	if left(apstrTenpoData,8)<>"NOSELECT" then
		xTenpoMSQL = xTenpoMSQL & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)) IN (" & apstrTenpoData & ")"
	end if
	xTenpoMSQL = xTenpoMSQL & " AND 企業CD=" & apstrSelKigyoCd & ") M_店舗 "

	if apintJyoken = "3" or apintJyoken = "4" then
	'日別
		xZenF=afSetDate(apstrDateF,-1)
		xSpan=DateDiff("d",apstrDateF,apstrDateT)
		xZenT=Format(Dateadd("d",xSpan,xZenF),"yyyy/mm/dd")
		apstrZenRuikeiDateF=afSetDate(apstrRuikeiDateF,-1)
		xSpan=DateDiff("d",apstrRuikeiDateF,apstrRuikeiDateT)
		apstrZenRuikeiDateT=Format(Dateadd("d",xSpan,apstrZenRuikeiDateF),"yyyy/mm/dd")
		
		xTenpoS = apstrZenRuikeiDateF
		xTenpoE = apstrRuikeiDateT
		xWorkTimeF = apstrDateF
		xWorkTimeT = apstrDateT
		xWorkTimeRuiF = apstrRuikeiDateF
		xWorkTimeRuiT = apstrRuikeiDateT
	else
	'月別,年別
		if apintJyoken = "2" then
			apstrZenRuikeiDateF = left(cstr(dateadd("yyyy",-1,apstrRuikeiDateF)),7)
			apstrZenRuikeiDateT = left(cstr(dateadd("yyyy",-1,apstrRuikeiDateT)),7)
			xMonthF = apstrDateF
			xMonthT = apstrDateT
			call csGetGetudoDate(apstrZenRuikeiDateF,right("0" & apstrKessanD,2),apintGetudoFlg,xTenpoS,xTemp)
			call csGetGetudoDate(xMonthF,right("0" & apstrKessanD,2),apintGetudoFlg,xWorkTimeF,xTemp)
			call csGetGetudoDate(xMonthT,right("0" & apstrKessanD,2),apintGetudoFlg,xTemp,xTenpoE)
			xWorkTimeT = xTenpoE
			call csGetGetudoDate(apstrRuikeiDateF,right("0" & apstrKessanD,2),apintGetudoFlg,xWorkTimeRuiF,xTemp)
			xWorkTimeRuiT = xTenpoE
		else
			call csChangeNendo(apstrDateF-1,right("0" & apstrKessanM,2),right("0" & apstrKessanD,2),apintNendoFlg,apintGetudoFlg,xTenpoS,xTemp)
			call csChangeNendo(apstrDateF,right("0" & apstrKessanM,2),right("0" & apstrKessanD,2),apintNendoFlg,apintGetudoFlg,xWorkTimeF,xTemp)
			call csChangeNendo(apstrDateT ,right("0" & apstrKessanM,2),right("0" & apstrKessanD,2),apintNendoFlg,apintGetudoFlg,xTemp,xTenpoE)
			call csGetGetudo(xWorkTimeF,apstrKessanD,apintGetudoFlg,xMonthF)
			call csGetGetudo(xTenpoE,apstrKessanD,apintGetudoFlg,xMonthT)
			xWorkTimeT = xTenpoE
		end if
		xZenF=afSetDate(xWorkTimeF,-1)
		xZenT=afSetDate(xWorkTimeT,-1)
	end if
	
	if apintSort = "1" then
		apstrTable = "業態"
	else
		apstrTable = "地区"
	end if
	
	'M_店舗から取得
	apstrSql = "SELECT M_店舗." & apstrTable & "CD,M_" & apstrTable & "." & apstrTable & "名称,M_店舗.店舗CD,M_店舗.店舗名称"
	apstrSql = apstrSql & ",0,0,0,0,0,0,0,0,0,0,0,0,0,0"
	apstrSql = apstrSql & ",0,0,0,0,0,0,0,0,0,0,0,0,0,0"
	apstrSql = apstrSql & ",M_店舗.席数"
	apstrSql = apstrSql & ",CASE WHEN IsNull(M_店舗詳細.ASPITﾃﾞｰﾀ開始日付,'')<='" & xTenpoS & "'"
	apstrSql = apstrSql & " AND IsNull(M_店舗詳細.ASPITﾃﾞｰﾀ終了日付,'9999/99/99')>='" & xTenpoE & "' "
	apstrSql = apstrSql & " THEN 0 ELSE 1 END,M_店舗詳細.ASPITﾃﾞｰﾀ開始日付,M_店舗詳細.ASPITﾃﾞｰﾀ終了日付 "
	apstrSql = apstrSql & " FROM " & xTenpoMSQL
	apstrSql = apstrSql & " INNER JOIN M_" & apstrTable & " ON M_店舗.企業CD = M_" & apstrTable & ".企業CD "
	apstrSql = apstrSql & " AND M_店舗." & apstrTable & "CD = M_" & apstrTable & "." & apstrTable & "CD "
	apstrSql = apstrSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD=M_店舗詳細.企業CD AND M_店舗.店舗CD=M_店舗詳細.店舗CD "
	apstrSql = apstrSql & " WHERE M_店舗.企業CD = " & apstrSelKigyoCd & " "
	apstrSql = apstrSql & " ORDER BY M_店舗." & apstrTable & "CD,M_店舗.店舗CD"
	Select case cfMkArraySearchData(apstrSql,xTemp,apTenpoData,false)
	case SQL_SUCCESS
	case SQL_DATA_NONE
	'検索データ無しはありえない
		call asErrorHTML(SQL_DATA_NONE)
		exit function
	case SQL_NG
	'エラー
		call asErrorHTML(SQL_NG)
		exit function
	end select
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'売上予算Fから取得(売上予算)
	if apintJyoken = "3" or apintJyoken = "4" then
		apstrSql = "SELECT A_日別売上予算F.店舗CD,SUM(金額) FROM A_日別売上予算F "
		apstrSql = apstrSql & " INNER JOIN " & xTenpoMSQL
		apstrSql = apstrSql & "  ON M_店舗.企業CD = A_日別売上予算F.企業CD"
		apstrSql = apstrSql & " AND M_店舗.店舗CD = A_日別売上予算F.店舗CD"
		apstrSql = apstrSql & " WHERE A_日別売上予算F.企業CD = " & apstrSelKigyoCd & " "
		apstrSql = apstrSql & " AND 売上日 >= '" & apstrDateF & "' "
		apstrSql = apstrSql & " AND 売上日 <= '" & apstrDateT & "' "
		apstrSql = apstrSql & " GROUP BY A_日別売上予算F.企業CD,A_日別売上予算F.店舗CD"
	else
		apstrSql = "SELECT A_月別売上予算F.店舗CD,SUM(金額) FROM A_月別売上予算F "
		apstrSql = apstrSql & " INNER JOIN " & xTenpoMSQL
		apstrSql = apstrSql & "  ON M_店舗.企業CD = A_月別売上予算F.企業CD"
		apstrSql = apstrSql & " AND M_店舗.店舗CD = A_月別売上予算F.店舗CD"
		apstrSql = apstrSql & " WHERE A_月別売上予算F.企業CD = " & apstrSelKigyoCd & " "
		apstrSql = apstrSql & " AND 売上年月 >= '" & xMonthF & "' "
		apstrSql = apstrSql & " AND 売上年月 <= '" & xMonthT & "' "
		apstrSql = apstrSql & " GROUP BY A_月別売上予算F.企業CD,A_月別売上予算F.店舗CD"
	end if
	
	Select case cfMkArraySearchData(apstrSql,xTemp,xTempTbl,false)
	case SQL_SUCCESS
	'データ登録配列に登録
		for xTenpoLoop=0 to ubound(apTenpoData,2)
			for xDataLoop=0 to ubound(xTempTbl,2)
				if cstr(apTenpoData(2,xTenpoLoop)) = cstr(xTempTbl(0,xDataLoop)) then
				'登録
					apTenpoData(4,xTenpoLoop) = xTempTbl(1,xDataLoop)	'売上予算
				end if
			next
		next
	case SQL_DATA_NONE
	'検索データ無し
	case SQL_NG
	'エラー
		call asErrorHTML(SQL_NG)
		exit function
	end select	

	if apintKizonKbn="2" then
	'前年対比を同一期間で行う場合
		for xTenpoLoop=0 to ubound(apTenpoData,2)
			if cstr(apTenpoData(33,xTenpoLoop))="1" then
				apstrSql = "SELECT 店舗CD,SUM(金額) FROM A_日別売上予算F"
				apstrSql = apstrSql & " WHERE 企業CD = " & apstrSelKigyoCd 
				apstrSql = apstrSql & " AND 店舗CD = " & apTenpoData(2,xTenpoLoop) 
				apstrSql = apstrSql & " AND 売上日 >= '" & xWorkTimeF & "'"
				apstrSql = apstrSql & " AND 売上日 <= '" & xWorkTimeT & "'"
				if not (apTenpoData(34,xTenpoLoop)="" or isNull(apTenpoData(34,xTenpoLoop))) then
					apstrSql = apstrSql & " AND 売上日 >= '" & afSetDate(apTenpoData(34,xTenpoLoop),1) & "' "
				end if
				if not (apTenpoData(35,xTenpoLoop)="" or isNull(apTenpoData(35,xTenpoLoop))) then
					apstrSql = apstrSql & " AND 売上日 <= '" & apTenpoData(35,xTenpoLoop) & "' "
				end if
				apstrSql = apstrSql & " GROUP BY 企業CD,店舗CD"
				Select case cfMkArraySearchData(apstrSql,xTemp,xTempTbl,false)
				case SQL_SUCCESS
				'データ登録配列に登録
					'登録
					apTenpoData(11,xTenpoLoop) = xTempTbl(1,0)	'既存売上予算
				case SQL_DATA_NONE
				'検索データ無し
				case SQL_NG
				'エラー
					call asErrorHTML(SQL_NG)
					exit function
				end select	
			end if
		next
	end if
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'売上Fから取得(売上実績,客数,回転率)
	if apintJyoken = "3" or apintJyoken = "4" then
		apstrSql = "SELECT A_日別売上F.店舗CD,SUM(純売上),SUM(客数),COUNT(*) FROM A_日別売上F"
		apstrSql = apstrSql & " INNER JOIN " & xTenpoMSQL
		apstrSql = apstrSql & "  ON M_店舗.企業CD = A_日別売上F.企業CD"
		apstrSql = apstrSql & " AND M_店舗.店舗CD = A_日別売上F.店舗CD"
		apstrSql = apstrSql & " WHERE A_日別売上F.企業CD = " & apstrSelKigyoCd
		apstrSql = apstrSql & " AND 売上日 >= '" & apstrDateF & "'"
		apstrSql = apstrSql & " AND 売上日 <= '" & apstrDateT & "'"
		apstrSql = apstrSql & " GROUP BY A_日別売上F.企業CD,A_日別売上F.店舗CD"
	else
		apstrSql = "SELECT A_月別売上F.店舗CD,SUM(純売上),SUM(客数),SUM(売上件数) FROM A_月別売上F"
		apstrSql = apstrSql & " INNER JOIN " & xTenpoMSQL
		apstrSql = apstrSql & "  ON M_店舗.企業CD = A_月別売上F.企業CD"
		apstrSql = apstrSql & " AND M_店舗.店舗CD = A_月別売上F.店舗CD"
		apstrSql = apstrSql & " WHERE A_月別売上F.企業CD = " & apstrSelKigyoCd
		apstrSql = apstrSql & " AND 売上年月 >= '" & xMonthF & "'"
		apstrSql = apstrSql & " AND 売上年月 <= '" & xMonthT & "'"
		apstrSql = apstrSql & " GROUP BY A_月別売上F.企業CD,A_月別売上F.店舗CD"
	end if
	Select case cfMkArraySearchData(apstrSql,xTemp,xTempTbl,false)
	case SQL_SUCCESS
	'データ登録配列に登録
		for xTenpoLoop=0 to ubound(apTenpoData,2)
			for xCol=0 to ubound(xTempTbl,2)
				if cstr(apTenpoData(2,xTenpoLoop)) = cstr(xTempTbl(0,xCol)) then
				'登録
					apTenpoData(5,xTenpoLoop) = xTempTbl(1,xCol)	'売上実績
					apTenpoData(7,xTenpoLoop) = xTempTbl(2,xCol)	'客数
					apTenpoData(8,xTenpoLoop) = ccur(xTempTbl(3,xCol))	'売上ファイル件数
				end if
			next
		next
	case SQL_DATA_NONE
	'検索データ無し
	case SQL_NG
	'エラー
		call asErrorHTML(SQL_NG)
		exit function
	end select
	
	if apintKizonKbn="2" then
	'前年対比を同一期間で行う場合
		for xTenpoLoop=0 to ubound(apTenpoData,2)
			if cstr(apTenpoData(33,xTenpoLoop))="1" then
				apstrSql = "SELECT 店舗CD,SUM(純売上),SUM(客数),COUNT(*) FROM A_日別売上F"
				apstrSql = apstrSql & " WHERE 企業CD = " & apstrSelKigyoCd 
				apstrSql = apstrSql & " AND 店舗CD = " & apTenpoData(2,xTenpoLoop) 
				apstrSql = apstrSql & " AND 売上日 >= '" & xWorkTimeF & "'"
				apstrSql = apstrSql & " AND 売上日 <= '" & xWorkTimeT & "'"
				if not (apTenpoData(34,xTenpoLoop)="" or isNull(apTenpoData(34,xTenpoLoop))) then
					apstrSql = apstrSql & " AND 売上日 >= '" & afSetDate(apTenpoData(34,xTenpoLoop),1) & "'"
				end if
				if not (apTenpoData(35,xTenpoLoop)="" or isNull(apTenpoData(35,xTenpoLoop))) then
					apstrSql = apstrSql & " AND 売上日 <= '" & apTenpoData(35,xTenpoLoop) & "'"
				end if
				apstrSql = apstrSql & " GROUP BY 企業CD,店舗CD"
				Select case cfMkArraySearchData(apstrSql,xTemp,xTempTbl,false)
				case SQL_SUCCESS
				'データ登録配列に登録
					'登録
					apTenpoData(12,xTenpoLoop) = xTempTbl(1,0)	'既存売上予算
					apTenpoData(14,xTenpoLoop) = xTempTbl(2,0)	'既存客数
					apTenpoData(15,xTenpoLoop) = xTempTbl(3,0)	'既存件数
				case SQL_DATA_NONE
				'検索データ無し
				case SQL_NG
				'エラー
					call asErrorHTML(SQL_NG)
					exit function
				end select	
			end if
		next
	end if

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'売上Fから取得(前年実績)
	if apintJyoken = "3" or apintJyoken = "4" then
		apstrSql = "SELECT A_日別売上F.店舗CD,SUM(純売上) FROM A_日別売上F"
		apstrSql = apstrSql & " INNER JOIN " & xTenpoMSQL
		apstrSql = apstrSql & "  ON M_店舗.企業CD = A_日別売上F.企業CD"
		apstrSql = apstrSql & " AND M_店舗.店舗CD = A_日別売上F.店舗CD"
		apstrSql = apstrSql & " WHERE A_日別売上F.企業CD = " & apstrSelKigyoCd 
		apstrSql = apstrSql & " AND 売上日 >= '" & xZenF & "'"
		apstrSql = apstrSql & " AND 売上日 <= '" & xZenT & "'"
		apstrSql = apstrSql & " GROUP BY A_日別売上F.企業CD,A_日別売上F.店舗CD"
	else
		apstrSql = "SELECT A_月別売上F.店舗CD,SUM(純売上) FROM A_月別売上F"
		apstrSql = apstrSql & " INNER JOIN " & xTenpoMSQL
		apstrSql = apstrSql & "  ON M_店舗.企業CD = A_月別売上F.企業CD"
		apstrSql = apstrSql & " AND M_店舗.店舗CD = A_月別売上F.店舗CD"
		apstrSql = apstrSql & " WHERE A_月別売上F.企業CD = " & apstrSelKigyoCd 
		apstrSql = apstrSql & " AND 売上年月 >= '" & Format(DateAdd("yyyy",-1,xMonthF),"yyyy/mm") & "'"
		apstrSql = apstrSql & " AND 売上年月 <= '" & Format(DateAdd("yyyy",-1,xMonthT),"yyyy/mm") & "'"
		apstrSql = apstrSql & " GROUP BY A_月別売上F.企業CD,A_月別売上F.店舗CD"
	end if
	Select case cfMkArraySearchData(apstrSql,xTemp,xTempTbl,false)
	case SQL_SUCCESS
	'データ登録配列に登録
		for xTenpoLoop=0 to ubound(apTenpoData,2)
			for xCol=0 to ubound(xTempTbl,2)
				if cstr(apTenpoData(2,xTenpoLoop)) = cstr(xTempTbl(0,xCol)) then
				'登録
					apTenpoData(6,xTenpoLoop) = xTempTbl(1,xCol)	'前年実績
				end if
			next
		next
	case SQL_DATA_NONE
	'検索データ無し
	case SQL_NG
	'エラー
		call asErrorHTML(SQL_NG)
		exit function
	end select
	
	if apintKizonKbn="2" then
	'前年対比を同一期間で行う場合
		for xTenpoLoop=0 to ubound(apTenpoData,2)
			if cstr(apTenpoData(33,xTenpoLoop))="1" then
				apstrSql = "SELECT 店舗CD,SUM(純売上) FROM A_日別売上F"
				apstrSql = apstrSql & " WHERE 企業CD = " & apstrSelKigyoCd 
				apstrSql = apstrSql & " AND 店舗CD = " & apTenpoData(2,xTenpoLoop) 
				apstrSql = apstrSql & " AND 売上日 >= '" & afSetDate(xWorkTimeF,-1) & "'"
				apstrSql = apstrSql & " AND 売上日 <= '" & afSetDate(xWorkTimeT,-1) & "'"
				if not (apTenpoData(34,xTenpoLoop)="" or isNull(apTenpoData(34,xTenpoLoop))) then
					apstrSql = apstrSql & "AND 売上日 >= '" & apTenpoData(34,xTenpoLoop) & "' "
				end if
				if not (apTenpoData(35,xTenpoLoop)="" or isNull(apTenpoData(35,xTenpoLoop)) or apTenpoData(35,xTenpoLoop)="9999/99/99") then
					apstrSql = apstrSql & " AND 売上日 <= '" & afSetDate(apTenpoData(35,xTenpoLoop),-1) & "'"
				end if
				apstrSql = apstrSql & " GROUP BY 企業CD,店舗CD"
				Select case cfMkArraySearchData(apstrSql,xTemp,xTempTbl,false)
				case SQL_SUCCESS
				'データ登録配列に登録
					'登録
					apTenpoData(13,xTenpoLoop) = xTempTbl(1,0)	'前年実績
				case SQL_DATA_NONE
				'検索データ無し
				case SQL_NG
				'エラー
					call asErrorHTML(SQL_NG)
					exit function
				end select	
			end if
		next
	end if
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	if apintKintaiKbn = "1" then
	'ｼﾌﾄﾃﾞｰﾀから取得
		apstrSql = "SELECT E_人員配置F.店舗CD,SUM(労働時間) FROM E_人員配置F"
		apstrSql = apstrSql & " INNER JOIN " & xTenpoMSQL
		apstrSql = apstrSql & "  ON M_店舗.企業CD = E_人員配置F.企業CD"
		apstrSql = apstrSql & " AND M_店舗.店舗CD = E_人員配置F.店舗CD"
		apstrSql = apstrSql & " WHERE E_人員配置F.企業CD = " & apstrSelKigyoCd 
		apstrSql = apstrSql & " AND 年月日 >= '" & xWorkTimeF & "'"
		apstrSql = apstrSql & " AND 年月日 <= '" & xWorkTimeT & "'"
		apstrSql = apstrSql & " GROUP BY E_人員配置F.企業CD,E_人員配置F.店舗CD"
	else
	'B_勤怠予定ﾃﾞｰﾀから取得
		apstrSql = "SELECT B_勤怠予定ﾃﾞｰﾀ.店舗CD,SUM(社員H+PAH) FROM B_勤怠予定ﾃﾞｰﾀ"
		apstrSql = apstrSql & " INNER JOIN " & xTenpoMSQL
		apstrSql = apstrSql & "  ON M_店舗.企業CD = B_勤怠予定ﾃﾞｰﾀ.企業CD"
		apstrSql = apstrSql & " AND M_店舗.店舗CD = B_勤怠予定ﾃﾞｰﾀ.店舗CD"
		apstrSql = apstrSql & " WHERE B_勤怠予定ﾃﾞｰﾀ.企業CD = " & apstrSelKigyoCd 
		apstrSql = apstrSql & " AND 年月日 >= '" & xWorkTimeF & "'"
		apstrSql = apstrSql & " AND 年月日 <= '" & xWorkTimeT & "'"
		apstrSql = apstrSql & " GROUP BY B_勤怠予定ﾃﾞｰﾀ.企業CD,B_勤怠予定ﾃﾞｰﾀ.店舗CD"
	end if
	Select case cfMkArraySearchData(apstrSql,xTemp,xTempTbl,false)
	case SQL_SUCCESS
	'データ登録配列に登録
		for xTenpoLoop=0 to ubound(apTenpoData,2)
			for xCol=0 to ubound(xTempTbl,2)
				if cstr(apTenpoData(2,xTenpoLoop)) = cstr(xTempTbl(0,xCol)) then
				'登録
					apTenpoData(9,xTenpoLoop) = xTempTbl(1,xCol)	'勤怠予定
				end if
			next
		next
	case SQL_DATA_NONE
	'検索データ無し
	case SQL_NG
	'エラー
		call asErrorHTML(SQL_NG)
		exit function
	end select
	
	if apintKizonKbn="2" then
	'前年対比を同一期間で行う場合
		for xTenpoLoop=0 to ubound(apTenpoData,2)
			if cstr(apTenpoData(33,xTenpoLoop))="1" then
				if apintKintaiKbn = "1" then
					apstrSql = "SELECT M_店舗.店舗CD,SUM(労働時間) FROM E_人員配置F"
					apstrSql = apstrSql & " INNER JOIN " & xTenpoMSQL
					apstrSql = apstrSql & "  ON M_店舗.企業CD = E_人員配置F.企業CD"
					apstrSql = apstrSql & " AND M_店舗.店舗CD = E_人員配置F.店舗CD"
				else
					apstrSql = "SELECT M_店舗.店舗CD,SUM(社員H+PAH) FROM B_勤怠予定ﾃﾞｰﾀ"
					apstrSql = apstrSql & " INNER JOIN " & xTenpoMSQL
					apstrSql = apstrSql & "  ON M_店舗.企業CD = B_勤怠予定ﾃﾞｰﾀ.企業CD"
					apstrSql = apstrSql & " AND M_店舗.店舗CD = B_勤怠予定ﾃﾞｰﾀ.店舗CD"
				end if
				apstrSql = apstrSql & " WHERE M_店舗.企業CD = " & apstrSelKigyoCd 
				apstrSql = apstrSql & " AND 年月日 >= '" & xWorkTimeF & "'"
				apstrSql = apstrSql & " AND 年月日 <= '" & xWorkTimeT & "'"
				if not (apTenpoData(34,xTenpoLoop)="" or isNull(apTenpoData(34,xTenpoLoop))) then
					apstrSql = apstrSql & " AND 年月日 >= '" & afSetDate(apTenpoData(34,xTenpoLoop),1) & "' "
				end if
				if not (apTenpoData(35,xTenpoLoop)="" or isNull(apTenpoData(35,xTenpoLoop))) then
					apstrSql = apstrSql & " AND 年月日 <= '" & apTenpoData(35,xTenpoLoop) & "' "
				end if
				apstrSql = apstrSql & " GROUP BY M_店舗.企業CD,M_店舗.店舗CD"
				Select case cfMkArraySearchData(apstrSql,xTemp,xTempTbl,false)
				case SQL_SUCCESS
				'データ登録配列に登録
					'登録
					apTenpoData(16,xTenpoLoop) = xTempTbl(1,0)	'既存予定労働
				case SQL_DATA_NONE
				'検索データ無し
				case SQL_NG
				'エラー
					call asErrorHTML(SQL_NG)
					exit function
				end select	
			end if
		next
	end if
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	'実働時間Fから取得(人時生産性)
	if apintJyoken = "3" or apintJyoken = "4" then
		apstrSql = "SELECT VA_日別実働時間.店舗CD,SUM(実労働時間) FROM VA_日別実働時間"
		apstrSql = apstrSql & " INNER JOIN " & xTenpoMSQL
		apstrSql = apstrSql & "  ON M_店舗.企業CD = VA_日別実働時間.企業CD"
		apstrSql = apstrSql & " AND M_店舗.店舗CD = VA_日別実働時間.店舗CD"
		apstrSql = apstrSql & " WHERE VA_日別実働時間.企業CD = " & apstrSelKigyoCd 
		apstrSql = apstrSql & " AND 年月日 >= '" & apstrDateF & "'"
		apstrSql = apstrSql & " AND 年月日 <= '" & apstrDateT & "'"
		apstrSql = apstrSql & " GROUP BY VA_日別実働時間.企業CD,VA_日別実働時間.店舗CD"
	else
		apstrSql = "SELECT B_月別実働時間F.店舗CD,SUM(実労働時間) FROM B_月別実働時間F"
		apstrSql = apstrSql & " INNER JOIN " & xTenpoMSQL
		apstrSql = apstrSql & "  ON M_店舗.企業CD = B_月別実働時間F.企業CD"
		apstrSql = apstrSql & " AND M_店舗.店舗CD = B_月別実働時間F.店舗CD"
		apstrSql = apstrSql & " WHERE B_月別実働時間F.企業CD = " & apstrSelKigyoCd
		apstrSql = apstrSql & " AND 年月 >= '" & xMonthF & "'"
		apstrSql = apstrSql & " AND 年月 <= '" & xMonthT & "'"
		apstrSql = apstrSql & " GROUP BY B_月別実働時間F.企業CD,B_月別実働時間F.店舗CD"
	end if
	Select case cfMkArraySearchData(apstrSql,xTemp,xTempTbl,false)
	case SQL_SUCCESS
	'データ登録配列に登録
		for xTenpoLoop=0 to ubound(apTenpoData,2)
			for xCol=0 to ubound(xTempTbl,2)
				if cstr(apTenpoData(2,xTenpoLoop)) = cstr(xTempTbl(0,xCol)) then
				'登録
					apTenpoData(10,xTenpoLoop) = xTempTbl(1,xCol)	'実労働時間
				end if
			next
		next
	case SQL_DATA_NONE
	'検索データ無し
	case SQL_NG
	'エラー
		call asErrorHTML(SQL_NG)
		exit function
	end select

	if apintKizonKbn="2" then
	'前年対比を同一期間で行う場合
		for xTenpoLoop=0 to ubound(apTenpoData,2)
			if cstr(apTenpoData(33,xTenpoLoop))="1" then
				apstrSql = "SELECT 店舗CD,SUM(実労働時間) FROM VA_日別実働時間"
				apstrSql = apstrSql & " WHERE 企業CD = " & apstrSelKigyoCd
				apstrSql = apstrSql & " AND 店舗CD = " & apTenpoData(2,xTenpoLoop)
				apstrSql = apstrSql & " AND 年月日 >= '" & xWorkTimeF & "'"
				apstrSql = apstrSql & " AND 年月日 <= '" & xWorkTimeT & "'"
				if not (apTenpoData(34,xTenpoLoop)="" or isNull(apTenpoData(34,xTenpoLoop))) then
					apstrSql = apstrSql & " AND 年月日 >= '" & afSetDate(apTenpoData(34,xTenpoLoop),1) & "' "
				end if
				if not (apTenpoData(35,xTenpoLoop)="" or isNull(apTenpoData(35,xTenpoLoop))) then
					apstrSql = apstrSql & " AND 年月日 <= '" & apTenpoData(35,xTenpoLoop) & "'"
				end if
				apstrSql = apstrSql & " GROUP BY 企業CD,店舗CD"
				Select case cfMkArraySearchData(apstrSql,xTemp,xTempTbl,false)
				case SQL_SUCCESS
				'データ登録配列に登録
					'登録
					apTenpoData(17,xTenpoLoop) = xTempTbl(1,0)	'既存予定労働
				case SQL_DATA_NONE
				'検索データ無し
				case SQL_NG
				'エラー
					call asErrorHTML(SQL_NG)
					exit function
				end select	
			end if
		next
	end if
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
'◎●◎●◎●◎●◎●◎　累計の計算　◎●◎●◎●◎●◎●◎

	'累計表示あり
	if apintRuikei = "1" and apintRuiDef = "1" then	

		'売上予算Fから取得(売上予算)
		if apintJyoken = "3" or apintJyoken = "4" then
			apstrSql = "SELECT A_日別売上予算F.店舗CD,SUM(金額) FROM A_日別売上予算F"
			apstrSql = apstrSql & " INNER JOIN " & xTenpoMSQL
			apstrSql = apstrSql & "  ON M_店舗.企業CD = A_日別売上予算F.企業CD"
			apstrSql = apstrSql & " AND M_店舗.店舗CD = A_日別売上予算F.店舗CD"
			apstrSql = apstrSql & " WHERE A_日別売上予算F.企業CD = " & apstrSelKigyoCd
			apstrSql = apstrSql & " AND 売上日 >= '" & apstrRuikeiDateF & "'"
			apstrSql = apstrSql & " AND 売上日 <= '" & apstrRuikeiDateT & "'"
			apstrSql = apstrSql & " GROUP BY A_日別売上予算F.企業CD,A_日別売上予算F.店舗CD"
		else
			apstrSql = "SELECT A_月別売上予算F.店舗CD,SUM(金額) FROM A_月別売上予算F"
			apstrSql = apstrSql & " INNER JOIN " & xTenpoMSQL
			apstrSql = apstrSql & "  ON M_店舗.企業CD = A_月別売上予算F.企業CD"
			apstrSql = apstrSql & " AND M_店舗.店舗CD = A_月別売上予算F.店舗CD"
			apstrSql = apstrSql & " WHERE A_月別売上予算F.企業CD = " & apstrSelKigyoCd
			apstrSql = apstrSql & " AND 売上年月 >= '" & apstrRuikeiDateF & "'"
			apstrSql = apstrSql & " AND 売上年月 <= '" & apstrRuikeiDateT & "'"
			apstrSql = apstrSql & " GROUP BY A_月別売上予算F.企業CD,A_月別売上予算F.店舗CD"
		end if
		Select case cfMkArraySearchData(apstrSql,xTemp,xTempTbl,false)
		case SQL_SUCCESS
		'データ登録配列に登録
			for xTenpoLoop=0 to ubound(apTenpoData,2)
				for xCol=0 to ubound(xTempTbl,2)
					if cstr(apTenpoData(2,xTenpoLoop)) = cstr(xTempTbl(0,xCol)) then
					'登録
						apTenpoData(18,xTenpoLoop) = xTempTbl(1,xCol)	'売上予算
					end if
				next
			next
		case SQL_DATA_NONE
		'検索データ無し
		case SQL_NG
		'エラー
			call asErrorHTML(SQL_NG)
			exit function
		end select

		if apintKizonKbn="2" then
		'前年対比を同一期間で行う場合
			for xTenpoLoop=0 to ubound(apTenpoData,2)
				if cstr(apTenpoData(33,xTenpoLoop))="1" then
					apstrSql = "SELECT 店舗CD,SUM(金額) FROM A_日別売上予算F"
					apstrSql = apstrSql & " WHERE 企業CD = " & apstrSelKigyoCd
					apstrSql = apstrSql & " AND 店舗CD = " & apTenpoData(2,xTenpoLoop) 
					apstrSql = apstrSql & " AND 売上日 >= '" & xWorkTimeRuiF & "'"
					apstrSql = apstrSql & " AND 売上日 <= '" & xWorkTimeRuiT & "'"
					if not (apTenpoData(34,xTenpoLoop)="" or isNull(apTenpoData(34,xTenpoLoop))) then
						apstrSql = apstrSql & " AND 売上日 >= '" & afSetDate(apTenpoData(34,xTenpoLoop),1) & "'"
					end if
					if not (apTenpoData(35,xTenpoLoop)="" or isNull(apTenpoData(35,xTenpoLoop))) then
						apstrSql = apstrSql & " AND 売上日 <= '" & apTenpoData(35,xTenpoLoop) & "'"
					end if
					apstrSql = apstrSql & " GROUP BY 企業CD,店舗CD"
					Select case cfMkArraySearchData(apstrSql,xTemp,xTempTbl,false)
					case SQL_SUCCESS
					'データ登録配列に登録
						'登録
						apTenpoData(25,xTenpoLoop) = xTempTbl(1,0)	'既存累計売上予算
					case SQL_DATA_NONE
					'検索データ無し
					case SQL_NG
					'エラー
						call asErrorHTML(SQL_NG)
						exit function
					end select	
				end if
			next
		end if
		
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
		
		'売上Fから取得(売上実績,客数,回転率)
		if apintJyoken = "3" or apintJyoken = "4" then
			apstrSql = "SELECT A_日別売上F.店舗CD,SUM(純売上),SUM(客数),COUNT(*) FROM A_日別売上F"
			apstrSql = apstrSql & " INNER JOIN " & xTenpoMSQL
			apstrSql = apstrSql & "  ON M_店舗.企業CD = A_日別売上F.企業CD"
			apstrSql = apstrSql & " AND M_店舗.店舗CD = A_日別売上F.店舗CD"
			apstrSql = apstrSql & " WHERE A_日別売上F.企業CD = " & apstrSelKigyoCd 
			apstrSql = apstrSql & " AND 売上日 >= '" & apstrRuikeiDateF & "'"
			apstrSql = apstrSql & " AND 売上日 <= '" & apstrRuikeiDateT & "'"
			apstrSql = apstrSql & " GROUP BY A_日別売上F.企業CD,A_日別売上F.店舗CD"
		else
			apstrSql = "SELECT  A_月別売上F.店舗CD,SUM(純売上),SUM(客数),SUM(売上件数) FROM A_月別売上F"
			apstrSql = apstrSql & " INNER JOIN " & xTenpoMSQL
			apstrSql = apstrSql & "  ON M_店舗.企業CD = A_月別売上F.企業CD"
			apstrSql = apstrSql & " AND M_店舗.店舗CD = A_月別売上F.店舗CD"
			apstrSql = apstrSql & " WHERE  A_月別売上F.企業CD = " & apstrSelKigyoCd
			apstrSql = apstrSql & " AND 売上年月 >= '" & apstrRuikeiDateF & "'"
			apstrSql = apstrSql & " AND 売上年月 <= '" & apstrRuikeiDateT & "'"
			apstrSql = apstrSql & " GROUP BY  A_月別売上F.企業CD, A_月別売上F.店舗CD"
		end if		
		Select case cfMkArraySearchData(apstrSql,xTemp,xTempTbl,false)
		case SQL_SUCCESS
		'データ登録配列に登録
			for xTenpoLoop=0 to ubound(apTenpoData,2)
				for xCol=0 to ubound(xTempTbl,2)
					if cstr(apTenpoData(2,xTenpoLoop)) = cstr(xTempTbl(0,xCol)) then
					'登録
						apTenpoData(19,xTenpoLoop) = xTempTbl(1,xCol)	'売上実績
						apTenpoData(21,xTenpoLoop) = xTempTbl(2,xCol)	'客数
						apTenpoData(22,xTenpoLoop) = ccur(xTempTbl(3,xCol))	'売上ファイル件数
					end if
				next
			next
		case SQL_DATA_NONE
		'検索データ無し
		case SQL_NG
		'エラー
			call asErrorHTML(SQL_NG)
			exit function
		end select

		if apintKizonKbn="2" then
		'前年対比を同一期間で行う場合
			for xTenpoLoop=0 to ubound(apTenpoData,2)
				if cstr(apTenpoData(33,xTenpoLoop))="1" then
					apstrSql = "SELECT 店舗CD,SUM(純売上),SUM(客数),COUNT(*) FROM A_日別売上F"
					apstrSql = apstrSql & " WHERE 企業CD = " & apstrSelKigyoCd
					apstrSql = apstrSql & " AND 店舗CD = " & apTenpoData(2,xTenpoLoop)
					apstrSql = apstrSql & " AND 売上日 >= '" & xWorkTimeRuiF & "'"
					apstrSql = apstrSql & " AND 売上日 <= '" & xWorkTimeRuiT & "'"
					if not (apTenpoData(34,xTenpoLoop)="" or isNull(apTenpoData(34,xTenpoLoop))) then
						apstrSql = apstrSql & " AND 売上日 >= '" & afSetDate(apTenpoData(34,xTenpoLoop),1) & "'"
					end if
					if not (apTenpoData(35,xTenpoLoop)="" or isNull(apTenpoData(35,xTenpoLoop))) then
						apstrSql = apstrSql & " AND 売上日 <= '" & apTenpoData(35,xTenpoLoop) & "'"
					end if
					apstrSql = apstrSql & " GROUP BY 企業CD,店舗CD"
					Select case cfMkArraySearchData(apstrSql,xTemp,xTempTbl,false)
					case SQL_SUCCESS
					'データ登録配列に登録
						'登録
						apTenpoData(26,xTenpoLoop) = xTempTbl(1,0)	'既存累計売上予算
						apTenpoData(28,xTenpoLoop) = xTempTbl(2,0)	'既存累計客数
						apTenpoData(29,xTenpoLoop) = xTempTbl(3,0)	'既存累計件数
					case SQL_DATA_NONE
					'検索データ無し
					case SQL_NG
					'エラー
						call asErrorHTML(SQL_NG)
						exit function
					end select	
				end if
			next
		end if
	
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

		'売上Fから取得(前年売上実績)
		if apintJyoken = "3" or apintJyoken = "4" then
			apstrSql = "SELECT A_日別売上F.店舗CD,SUM(純売上) FROM A_日別売上F"
			apstrSql = apstrSql & " INNER JOIN " & xTenpoMSQL
			apstrSql = apstrSql & "  ON M_店舗.企業CD = A_日別売上F.企業CD"
			apstrSql = apstrSql & " AND M_店舗.店舗CD = A_日別売上F.店舗CD"
			apstrSql = apstrSql & " WHERE A_日別売上F.企業CD = " & apstrSelKigyoCd 
			apstrSql = apstrSql & " AND 売上日 >= '" & apstrZenRuikeiDateF & "'"
			apstrSql = apstrSql & " AND 売上日 <= '" & apstrZenRuikeiDateT & "'"
			apstrSql = apstrSql & " GROUP BY A_日別売上F.企業CD,A_日別売上F.店舗CD"
		else
			apstrSql = "SELECT A_月別売上F.店舗CD,SUM(純売上) FROM A_月別売上F"
			apstrSql = apstrSql & " INNER JOIN " & xTenpoMSQL
			apstrSql = apstrSql & "  ON M_店舗.企業CD = A_月別売上F.企業CD"
			apstrSql = apstrSql & " AND M_店舗.店舗CD = A_月別売上F.店舗CD"
			apstrSql = apstrSql & " WHERE A_月別売上F.企業CD = " & apstrSelKigyoCd
			apstrSql = apstrSql & " AND 売上年月 >= '" & apstrZenRuikeiDateF & "'"
			apstrSql = apstrSql & " AND 売上年月 <= '" & apstrZenRuikeiDateT & "'"
			apstrSql = apstrSql & " GROUP BY A_月別売上F.企業CD,A_月別売上F.店舗CD"
		end if
		Select case cfMkArraySearchData(apstrSql,xTemp,xTempTbl,false)
		case SQL_SUCCESS
		'データ登録配列に登録
			for xTenpoLoop=0 to ubound(apTenpoData,2)
				for xCol=0 to ubound(xTempTbl,2)
					if cstr(apTenpoData(2,xTenpoLoop)) = cstr(xTempTbl(0,xCol)) then
					'登録
						apTenpoData(20,xTenpoLoop) = xTempTbl(1,xCol)	'前年実績
					end if
				next
			next
		case SQL_DATA_NONE
		'検索データ無し
		case SQL_NG
		'エラー
			call asErrorHTML(SQL_NG)
			exit function
		end select
		
		if apintKizonKbn="2" then
		'前年対比を同一期間で行う場合
			for xTenpoLoop=0 to ubound(apTenpoData,2)
				if cstr(apTenpoData(33,xTenpoLoop))="1" then
					apstrSql = "SELECT 店舗CD,SUM(純売上) FROM A_日別売上F"
					apstrSql = apstrSql & " WHERE 企業CD = " & apstrSelKigyoCd 
					apstrSql = apstrSql & " AND 店舗CD = " & apTenpoData(2,xTenpoLoop) 
					apstrSql = apstrSql & " AND 売上日 >= '" & afSetDate(xWorkTimeRuiF,-1) & "'"
					apstrSql = apstrSql & " AND 売上日 <= '" & afSetDate(xWorkTimeRuiT,-1) & "'"
					if not (apTenpoData(34,xTenpoLoop)="" or isNull(apTenpoData(34,xTenpoLoop))) then
						apstrSql = apstrSql & " AND 売上日 >= '" & apTenpoData(34,xTenpoLoop) & "' "
					end if
					if not (apTenpoData(35,xTenpoLoop)="" or isNull(apTenpoData(35,xTenpoLoop)) or apTenpoData(35,xTenpoLoop)="9999/99/99") then
						apstrSql = apstrSql & " AND 売上日 <= '" & afSetDate(apTenpoData(35,xTenpoLoop),-1) & "'"
					end if
					apstrSql = apstrSql & " GROUP BY 企業CD,店舗CD"
					Select case cfMkArraySearchData(apstrSql,xTemp,xTempTbl,false)
					case SQL_SUCCESS
					'データ登録配列に登録
						'登録
						apTenpoData(27,xTenpoLoop) = xTempTbl(1,0)	'前年実績
					case SQL_DATA_NONE
					'検索データ無し
					case SQL_NG
					'エラー
						call asErrorHTML(SQL_NG)
						exit function
					end select	
				end if
			next
		end if
	
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
		
		if apintKintaiKbn = "1" then
		'ｼﾌﾄﾃﾞｰﾀから取得
			apstrSql = "SELECT M_店舗.店舗CD,SUM(労働時間) FROM E_人員配置F"
			apstrSql = apstrSql & " INNER JOIN " & xTenpoMSQL
			apstrSql = apstrSql & "  ON M_店舗.企業CD = E_人員配置F.企業CD"
			apstrSql = apstrSql & " AND M_店舗.店舗CD = E_人員配置F.店舗CD"
		else
		'勤怠予定ﾃﾞｰﾀから取得
			apstrSql = "SELECT M_店舗.店舗CD,SUM(社員H+PAH) FROM B_勤怠予定ﾃﾞｰﾀ"
			apstrSql = apstrSql & " INNER JOIN " & xTenpoMSQL
			apstrSql = apstrSql & "  ON M_店舗.企業CD = B_勤怠予定ﾃﾞｰﾀ.企業CD"
			apstrSql = apstrSql & " AND M_店舗.店舗CD = B_勤怠予定ﾃﾞｰﾀ.店舗CD"
		end if
		apstrSql = apstrSql & " WHERE M_店舗.企業CD = " & apstrSelKigyoCd
		apstrSql = apstrSql & " AND 年月日 >= '" & xWorkTimeRuiF & "'"
		apstrSql = apstrSql & " AND 年月日 <= '" & xWorkTimeRuiT & "'"
		apstrSql = apstrSql & " GROUP BY M_店舗.企業CD,M_店舗.店舗CD"

		Select case cfMkArraySearchData(apstrSql,xTemp,xTempTbl,false)
		case SQL_SUCCESS
		'データ登録配列に登録
			for xTenpoLoop=0 to ubound(apTenpoData,2)
				for xCol=0 to ubound(xTempTbl,2)
					if cstr(apTenpoData(2,xTenpoLoop)) = cstr(xTempTbl(0,xCol)) then
					'登録
						apTenpoData(23,xTenpoLoop) = xTempTbl(1,xCol)	'累計勤怠予定
					end if
				next
			next
		case SQL_DATA_NONE
		'検索データ無し
		case SQL_NG
		'エラー
			call asErrorHTML(SQL_NG)
			exit function
		end select
		
		if apintKizonKbn="2" then
		'前年対比を同一期間で行う場合
			for xTenpoLoop=0 to ubound(apTenpoData,2)
				if cstr(apTenpoData(33,xTenpoLoop))="1" then
					if apintKintaiKbn = "1" then
						apstrSql = "SELECT 店舗CD,SUM(労働時間) FROM E_人員配置F"
					else
						apstrSql = "SELECT 店舗CD,SUM(社員H+PAH) FROM B_勤怠予定ﾃﾞｰﾀ"
					end if
					apstrSql = apstrSql & " WHERE 企業CD = " & apstrSelKigyoCd
					apstrSql = apstrSql & " AND 店舗CD = " & apTenpoData(2,xTenpoLoop)
					apstrSql = apstrSql & " AND 年月日 >= '" & xWorkTimeRuiF & "' "
					apstrSql = apstrSql & " AND 年月日 <= '" & xWorkTimeRuiT & "' "
					if not (apTenpoData(34,xTenpoLoop)="" or isNull(apTenpoData(34,xTenpoLoop))) then
						apstrSql = apstrSql & " AND 年月日 >= '" & afSetDate(apTenpoData(34,xTenpoLoop),1) & "'"
					end if
					if not (apTenpoData(35,xTenpoLoop)="" or isNull(apTenpoData(35,xTenpoLoop))) then
						apstrSql = apstrSql & " AND 年月日 <= '" & apTenpoData(35,xTenpoLoop) & "'"
					end if
					apstrSql = apstrSql & " GROUP BY 企業CD,店舗CD"
					Select case cfMkArraySearchData(apstrSql,xTemp,xTempTbl,false)
					case SQL_SUCCESS
					'データ登録配列に登録
						'登録
						apTenpoData(30,xTenpoLoop) = xTempTbl(1,0)	'既存累計予定労働
					case SQL_DATA_NONE
					'検索データ無し
					case SQL_NG
					'エラー
						call asErrorHTML(SQL_NG)
						exit function
					end select	
				end if
			next
		end if
	
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
		
		'実働時間Fから取得(人時生産性)
		if apintJyoken = "3" or apintJyoken = "4" then
			apstrSql = "SELECT VA_日別実働時間.店舗CD,SUM(実労働時間) FROM VA_日別実働時間"
			apstrSql = apstrSql & " INNER JOIN " & xTenpoMSQL
			apstrSql = apstrSql & "  ON M_店舗.企業CD = VA_日別実働時間.企業CD"
			apstrSql = apstrSql & " AND M_店舗.店舗CD = VA_日別実働時間.店舗CD"
			apstrSql = apstrSql & " WHERE VA_日別実働時間.企業CD = " & apstrSelKigyoCd 
			apstrSql = apstrSql & " AND 年月日 >= '" & apstrRuikeiDateF & "'"
			apstrSql = apstrSql & " AND 年月日 <= '" & apstrRuikeiDateT & "'"
			apstrSql = apstrSql & " GROUP BY VA_日別実働時間.企業CD,VA_日別実働時間.店舗CD"
		else
			apstrSql = "SELECT B_月別実働時間F.店舗CD,SUM(実労働時間) FROM B_月別実働時間F"
			apstrSql = apstrSql & " INNER JOIN " & xTenpoMSQL
			apstrSql = apstrSql & "  ON M_店舗.企業CD = B_月別実働時間F.企業CD"
			apstrSql = apstrSql & " AND M_店舗.店舗CD = B_月別実働時間F.店舗CD"
			apstrSql = apstrSql & " WHERE B_月別実働時間F.企業CD = " & apstrSelKigyoCd
			apstrSql = apstrSql & " AND 年月 >= '" & apstrRuikeiDateF & "'"
			apstrSql = apstrSql & " AND 年月 <= '" & apstrRuikeiDateT & "'"
			apstrSql = apstrSql & " GROUP BY B_月別実働時間F.企業CD,B_月別実働時間F.店舗CD"
		end if
		Select case cfMkArraySearchData(apstrSql,xTemp,xTempTbl,false)
		case SQL_SUCCESS
		'データ登録配列に登録
			for xTenpoLoop=0 to ubound(apTenpoData,2)
				for xCol=0 to ubound(xTempTbl,2)
					if cstr(apTenpoData(2,xTenpoLoop)) = cstr(xTempTbl(0,xCol)) then
					'登録
						apTenpoData(24,xTenpoLoop) = xTempTbl(1,xCol)	'実労働時間
					end if
				next
			next
		case SQL_DATA_NONE
		'検索データ無し
		case SQL_NG
		'エラー
			call asErrorHTML(SQL_NG)
			exit function
		end select
		
		if apintKizonKbn="2" then
		'前年対比を同一期間で行う場合
			for xTenpoLoop=0 to ubound(apTenpoData,2)
				if cstr(apTenpoData(33,xTenpoLoop))="1" then
					apstrSql = "SELECT 店舗CD,SUM(実労働時間) FROM VA_日別実働時間"
					apstrSql = apstrSql & " WHERE 企業CD = " & apstrSelKigyoCd
					apstrSql = apstrSql & " AND 店舗CD = " & apTenpoData(2,xTenpoLoop)
					apstrSql = apstrSql & " AND 年月日 >= '" & xWorkTimeRuiF & "'"
					apstrSql = apstrSql & " AND 年月日 <= '" & xWorkTimeRuiT & "'"
					if not (apTenpoData(34,xTenpoLoop)="" or isNull(apTenpoData(34,xTenpoLoop))) then
						apstrSql = apstrSql & " AND 年月日 >= '" & afSetDate(apTenpoData(34,xTenpoLoop),1) & "'"
					end if
					if not (apTenpoData(35,xTenpoLoop)="" or isNull(apTenpoData(35,xTenpoLoop))) then
						apstrSql = apstrSql & " AND 年月日 <= '" & apTenpoData(35,xTenpoLoop) & "'"
					end if
					apstrSql = apstrSql & " GROUP BY 企業CD,店舗CD"
					Select case cfMkArraySearchData(apstrSql,xTemp,xTempTbl,false)
					case SQL_SUCCESS
					'データ登録配列に登録
						'登録
						apTenpoData(31,xTenpoLoop) = xTempTbl(1,0)	'既存累計実労働
					case SQL_DATA_NONE
					'検索データ無し
					case SQL_NG
					'エラー
						call asErrorHTML(SQL_NG)
						exit function
					end select	
				end if
			next
		end if
	
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

'◎●◎●◎●◎●◎●◎　累計の計算　◎●◎●◎●◎●◎●◎

	else
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆	
	end if
	
	'ワークに登録
	for xTenpoLoop=0 to ubound(apTenpoData,2)
		if apTenpoData(35,xTenpoLoop)="9999/99/99" then
			apTenpoData(35,xTenpoLoop)=""
		end if
		apstrSql = "INSERT INTO WA_FC売上報告書(企業CD,企業名称,SESSIONID,作成日時,業態CD,業態名称,店舗CD,店舗名称,開始日,終了日,"
		apstrSql = apstrSql & "売上予算,売上実績,前年実績,客数,件数,予定労働時間,実労働時間,"
		apstrSql = apstrSql & "既存売上予算,既存売上実績,既存前年実績,既存客数,既存件数,既存予定労働時間,既存実労働時間,"
		apstrSql = apstrSql & "累計売上予算,累計売上実績,累計前年実績,累計客数,件数累計,累計予定労働時間,実労働時間累計,"
		apstrSql = apstrSql & "既存累計売上予算,既存累計売上実績,既存累計前年実績,既存累計客数,既存件数累計,既存累計予定労働時間,既存実労働時間累計,"
		apstrSql = apstrSql & "席数,新店ﾌﾗｸﾞ,FCKEY) VALUES"
		apstrSql = apstrSql & "(" & apstrSelKigyoCd & ",'" & apstrSelKigyoNm & "','" & apstrSessionID & "','" & apstrSystemDate & "'"
		apstrSql = apstrSql & "," & apTenpoData(0,xTenpoLoop) & ",'" & apTenpoData(1,xTenpoLoop) & "'"
		apstrSql = apstrSql & "," & apTenpoData(2,xTenpoLoop) & ",'" & apTenpoData(3,xTenpoLoop) & "'"
		apstrSql = apstrSql & ",'" & apTenpoData(34,xTenpoLoop) & "','" & apTenpoData(35,xTenpoLoop) & "'"
		for xCol=4 to 33
			apstrSql = apstrSql & "," & apTenpoData(xCol,xTenpoLoop)
		next
		apstrSql = apstrSql & ",'" & cfZeroFmt(apstrSelKigyoCd,8) & cfZeroFmt(apTenpoData(2,xTenpoLoop),5) & "')"
		
		if cfExecSql(apstrSql) = false then 
			call asErrorHTML(SQL_NG)
			exit function
		end if
	next
	if apintJyoken = "3" or apintJyoken = "4" then
		'対象日が1日の時は曜日の取得
		if cstr(apstrDateF) = cstr(apstrDateT) then
			apstrYoubi = "(" & weekdayname(weekday(apstrDateF),true) & ")"
			if apintJyoken="3" then
				apstrYoubi = apstrYoubi & " 　【前年実績：同日】"
			else
				apstrYoubi = apstrYoubi & " 　【前年実績：同曜日】"
			end if
		end if	
	end if
	
	afGetTenpoData = true
	
end function
%>

<% 
function afSetDate(pDate,pSpanYear)
Dim xDate
Dim xDiff

	xDate=Dateadd("yyyy",pSpanYear,pDate)
	if apintJyoken = "4" then
		xDiff=WeekDay(xDate)-WeekDay(pDate)
		if Abs(xDiff)<4 then
			xDate=Format(DateAdd("d",-xDiff,xDate),"yyyy/mm/dd")
		else
			xDate=Format(DateAdd("d",7-xDiff,xDate),"yyyy/mm/dd")
		end if
	end if

	afSetDate=xDate
	
end function
%>

<%
'2006/06/16 Ver 6.6.16 by T.Yoshimura----BEGIN
function afWkUpdate()
'************************************************************************
'*  関数名      : function afWkUpdate()
'*  版数        : 001
'*  機能概要    : WA_FC売上報告書の更新
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/06/16 Ver 6.6.16 ActiveReport2.0対応 by T.Yoshimura
'************************************************************************
Dim xSql			'SQL
	afWkUpdate = false
	
	' ****************************************************************************
	' １．店舗情報を挿入
	' ****************************************************************************
	xSql = "UPDATE WA_FC売上報告書 SET"
	xSql = xSql & " 売上予算比 = W_売上予算比"
	xSql = xSql & ",平均売上 = W_平均売上"
	xSql = xSql & ",売上前年比 = W_売上前年比"
	xSql = xSql & ",客単価 = W_客単価"
	xSql = xSql & ",労働予算比 = W_労働予算比"
	xSql = xSql & ",予定人時売上 = W_予定人時売上"
	xSql = xSql & ",実績人事売上 = W_実績人事売上"
	xSql = xSql & ",回転率 = W_回転率"
	if xRuikeiShitei = 0 then
		xSql = xSql & ",累計売上予算比 = W_累計売上予算比"
		xSql = xSql & ",累計平均売上 = W_累計平均売上"
		xSql = xSql & ",累計売上前年比 = W_累計売上前年比"
		xSql = xSql & ",累計客単価 = W_累計客単価"
		xSql = xSql & ",累計労働予算比 = W_累計労働予算比"
		xSql = xSql & ",累計予定人時売上 = W_累計予定人時売上"
		xSql = xSql & ",累計実績人事売上 = W_累計実績人事売上"
		xSql = xSql & ",累計回転率 = W_累計回転率"
	end if
	xSql = xSql & " FROM ("
	xSql = xSql & "SELECT SESSIONID,作成日時,企業CD,業態CD,店舗CD"
	xSql = xSql & ",(CASE WHEN 売上予算=0 THEN 0 ELSE 売上実績/売上予算*100 END) AS W_売上予算比"
	xSql = xSql & ",(CASE WHEN 件数=0 THEN 0 ELSE 売上実績/件数 END) AS W_平均売上"
	xSql = xSql & ",(CASE WHEN 前年実績=0 THEN 0 ELSE 売上実績/前年実績*100 END) AS W_売上前年比"
	xSql = xSql & ",(CASE WHEN 客数=0 THEN 0 ELSE 売上実績/客数 END) AS W_客単価"
	xSql = xSql & ",(CASE WHEN 予定労働時間=0 THEN 0 ELSE 実労働時間/予定労働時間*100 END) AS W_労働予算比"
	xSql = xSql & ",(CASE WHEN 予定労働時間=0 THEN 0 ELSE 売上予算/予定労働時間 END) AS W_予定人時売上"
	xSql = xSql & ",(CASE WHEN 実労働時間=0 THEN 0 ELSE 売上実績/実労働時間 END) AS W_実績人事売上"
	xSql = xSql & ",(CASE WHEN 件数*席数=0 THEN 0 ELSE 客数/(件数*席数) END) AS W_回転率"
	if xRuikeiShitei = 0 then
		xSql = xSql & ",(CASE WHEN 累計売上予算=0 THEN 0 ELSE 累計売上実績/累計売上予算*100 END) AS W_累計売上予算比"
		xSql = xSql & ",(CASE WHEN 件数累計=0 THEN 0 ELSE 累計売上実績/件数累計 END) AS W_累計平均売上"
		xSql = xSql & ",(CASE WHEN 累計前年実績=0 THEN 0 ELSE 累計売上実績/累計前年実績*100 END) AS W_累計売上前年比"
		xSql = xSql & ",(CASE WHEN 累計客数=0 THEN 0 ELSE 累計売上実績/累計客数 END) AS W_累計客単価"
		xSql = xSql & ",(CASE WHEN 累計予定労働時間=0 THEN 0 ELSE 実労働時間累計/累計予定労働時間*100 END) AS W_累計労働予算比"
		xSql = xSql & ",(CASE WHEN 累計予定労働時間=0 THEN 0 ELSE 累計売上予算/累計予定労働時間 END) AS W_累計予定人時売上"
		xSql = xSql & ",(CASE WHEN 実労働時間累計=0 THEN 0 ELSE 累計売上実績/実労働時間累計 END) AS W_累計実績人事売上"
		xSql = xSql & ",(CASE WHEN 件数累計*席数=0 THEN 0 ELSE 累計客数/(件数累計*席数) END) AS W_累計回転率"
	end if
	xSql = xSql & " FROM WA_FC売上報告書"
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & " AND 作成日時 = '" & apstrSystemDate & "'"
	xSql = xSql & ") AS W_詳細"
	xSql = xSql & " "
	xSql = xSql & "WHERE WA_FC売上報告書.SESSIONID =W_詳細.SESSIONID"
	xSql = xSql & " AND WA_FC売上報告書.作成日時 =W_詳細.作成日時"
	xSql = xSql & " AND WA_FC売上報告書.企業CD=W_詳細.企業CD"
	xSql = xSql & " AND WA_FC売上報告書.業態CD=W_詳細.業態CD"
	xSql = xSql & " AND WA_FC売上報告書.店舗CD=W_詳細.店舗CD"
	
	if cfExecSql(xSql) = false then
		call asErrorHTML(SQL_NG)
		'Response.Write xSql
		exit function
	end if
	
	xSql = "UPDATE WA_FC売上報告書 SET"
	xSql = xSql & " 人時売上予算費 = W_人時売上予算費"
	if xRuikeiShitei = 0 then
		xSql = xSql & ",累計人時売上予算費 = W_累計人時売上予算費"
	end if
	xSql = xSql & " FROM ("
	xSql = xSql & "SELECT SESSIONID,作成日時,企業CD,業態CD,店舗CD"
	xSql = xSql & ",(CASE WHEN 予定人時売上=0 THEN 0 ELSE 実績人事売上/予定人時売上*100 END) AS W_人時売上予算費"
	if xRuikeiShitei = 0 then
		xSql = xSql & ",(CASE WHEN 累計予定人時売上=0 THEN 0 ELSE 累計実績人事売上/累計予定人時売上*100 END) AS W_累計人時売上予算費"
	end if
	xSql = xSql & " FROM WA_FC売上報告書"
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & " AND 作成日時 = '" & apstrSystemDate & "'"
	xSql = xSql & ") AS W_詳細"
	xSql = xSql & " "
	xSql = xSql & "WHERE WA_FC売上報告書.SESSIONID =W_詳細.SESSIONID"
	xSql = xSql & " AND WA_FC売上報告書.作成日時 =W_詳細.作成日時"
	xSql = xSql & " AND WA_FC売上報告書.企業CD=W_詳細.企業CD"
	xSql = xSql & " AND WA_FC売上報告書.業態CD=W_詳細.業態CD"
	xSql = xSql & " AND WA_FC売上報告書.店舗CD=W_詳細.店舗CD"
	
	if cfExecSql(xSql) = false then
		call asErrorHTML(SQL_NG)
		'Response.Write xSql
		exit function
	end if
	
	' ****************************************************************************
	' ２．地区、業態の合計情報を挿入
	' ****************************************************************************
	xSql = "UPDATE WA_FC売上報告書 SET"
	xSql = xSql & " 売上予算合計 = W_売上予算合計"
	xSql = xSql & ",売上実績合計 = W_売上実績合計"
	xSql = xSql & ",件数合計 = W_件数合計"
	xSql = xSql & ",前年実績合計 = W_前年実績合計"
	xSql = xSql & ",客数合計 = W_客数合計"
	xSql = xSql & ",予定労働時間合計 = W_予定労働時間合計"
	xSql = xSql & ",実労働時間合計 = W_実労働時間合計"
	xSql = xSql & ",件数ｘ席数合計 = W_件数ｘ席数合計"
	xSql = xSql & ",既存売上予算合計 = W_既存売上予算合計"
	xSql = xSql & ",既存売上実績合計 = W_既存売上実績合計"
	xSql = xSql & ",既存件数合計 = W_既存件数合計"
	xSql = xSql & ",既存前年実績合計 = W_既存前年実績合計"
	xSql = xSql & ",既存客数合計 = W_既存客数合計"
	xSql = xSql & ",既存予定労働時間合計 = W_既存予定労働時間合計"
	xSql = xSql & ",既存実労働時間合計 = W_既存実労働時間合計"
	xSql = xSql & ",既存件数ｘ席数合計 = W_既存件数ｘ席数合計"
	if xRuikeiShitei = 0 then
		xSql = xSql & ",累計売上予算合計 = W_累計売上予算合計"
		xSql = xSql & ",累計売上実績合計 = W_累計売上実績合計"
		xSql = xSql & ",累計件数合計 = W_累計件数合計"
		xSql = xSql & ",累計前年実績合計 = W_累計前年実績合計"
		xSql = xSql & ",累計客数合計 = W_累計客数合計"
		xSql = xSql & ",累計予定労働時間合計 = W_累計予定労働時間合計"
		xSql = xSql & ",累計実労働時間合計 = W_累計実労働時間合計"
		xSql = xSql & ",件数累計ｘ席数合計 = W_件数累計ｘ席数合計"
		xSql = xSql & ",既存累計売上予算合計 = W_既存累計売上予算合計"
		xSql = xSql & ",既存累計売上実績合計 = W_既存累計売上実績合計"
		xSql = xSql & ",既存累計件数合計 = W_既存累計件数合計"
		xSql = xSql & ",既存累計前年実績合計 = W_既存累計前年実績合計"
		xSql = xSql & ",既存累計客数合計 = W_既存累計客数合計"
		xSql = xSql & ",既存累計予定労働時間合計 = W_既存累計予定労働時間合計"
		xSql = xSql & ",既存累計実労働時間合計 = W_既存累計実労働時間合計"
		xSql = xSql & ",既存累計件数ｘ席数合計 = W_既存累計件数ｘ席数合計"
	end if
	xSql = xSql & " FROM ("
	xSql = xSql & "SELECT SESSIONID,作成日時,企業CD,業態CD"
	xSql = xSql & ",SUM(売上予算) AS W_売上予算合計"
	xSql = xSql & ",SUM(売上実績) AS W_売上実績合計"
	xSql = xSql & ",SUM(件数) AS W_件数合計"
	xSql = xSql & ",SUM(前年実績) AS W_前年実績合計"
	xSql = xSql & ",SUM(客数) AS W_客数合計"
	xSql = xSql & ",SUM(予定労働時間) AS W_予定労働時間合計"
	xSql = xSql & ",SUM(実労働時間) AS W_実労働時間合計"
	xSql = xSql & ",SUM(件数*席数) AS W_件数ｘ席数合計"
	xSql = xSql & ",SUM(W_既存売上予算) AS W_既存売上予算合計"
	xSql = xSql & ",SUM(W_既存売上実績) AS W_既存売上実績合計"
	xSql = xSql & ",SUM(W_既存件数) AS W_既存件数合計"
	xSql = xSql & ",SUM(W_既存前年実績) AS W_既存前年実績合計"
	xSql = xSql & ",SUM(W_既存客数) AS W_既存客数合計"
	xSql = xSql & ",SUM(W_既存予定労働時間) AS W_既存予定労働時間合計"
	xSql = xSql & ",SUM(W_既存実労働時間) AS W_既存実労働時間合計"
	xSql = xSql & ",SUM(W_既存件数ｘ席数) AS W_既存件数ｘ席数合計"
	if xRuikeiShitei = 0 then
		xSql = xSql & ",SUM(累計売上予算) AS W_累計売上予算合計"
		xSql = xSql & ",SUM(累計売上実績) AS W_累計売上実績合計"
		xSql = xSql & ",SUM(件数累計) AS W_累計件数合計"
		xSql = xSql & ",SUM(累計前年実績) AS W_累計前年実績合計"
		xSql = xSql & ",SUM(累計客数) AS W_累計客数合計"
		xSql = xSql & ",SUM(累計予定労働時間) AS W_累計予定労働時間合計"
		xSql = xSql & ",SUM(実労働時間累計) AS W_累計実労働時間合計"
		xSql = xSql & ",SUM(件数累計*席数) AS W_件数累計ｘ席数合計"
		xSql = xSql & ",SUM(W_既存累計売上予算) AS W_既存累計売上予算合計"
		xSql = xSql & ",SUM(W_既存累計売上実績) AS W_既存累計売上実績合計"
		xSql = xSql & ",SUM(W_既存累計件数) AS W_既存累計件数合計"
		xSql = xSql & ",SUM(W_既存累計前年実績) AS W_既存累計前年実績合計"
		xSql = xSql & ",SUM(W_既存累計客数) AS W_既存累計客数合計"
		xSql = xSql & ",SUM(W_既存累計予定労働時間) AS W_既存累計予定労働時間合計"
		xSql = xSql & ",SUM(W_既存累計実労働時間) AS W_既存累計実労働時間合計"
		xSql = xSql & ",SUM(W_既存累計件数ｘ席数) AS W_既存累計件数ｘ席数合計"
	end if
	xSql = xSql & " FROM ("
	xSql = xSql & "SELECT SESSIONID,作成日時,企業CD,業態CD"
	xSql = xSql & ",売上予算,売上実績,件数,前年実績,客数,予定労働時間,実労働時間,席数"
	if xRuikeiShitei = 0 then
		xSql = xSql & ",累計売上予算,累計売上実績,件数累計,累計前年実績,累計客数,累計予定労働時間,実労働時間累計"
	end if
	if apintKizonKbn = 2 then
		xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存売上予算 ELSE 売上予算 END) AS W_既存売上予算"
		xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存売上実績 ELSE 売上実績 END) AS W_既存売上実績"
		xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存件数 ELSE 件数 END) AS W_既存件数"
		xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存前年実績 ELSE 前年実績 END) AS W_既存前年実績"
		xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存客数 ELSE 客数 END) AS W_既存客数"
		xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存予定労働時間 ELSE 予定労働時間 END) AS W_既存予定労働時間"
		xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存実労働時間 ELSE 実労働時間 END) AS W_既存実労働時間"
		xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存件数*席数 ELSE 件数*席数 END) AS W_既存件数ｘ席数"
	else
		xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 売上予算 END) AS W_既存売上予算"
		xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 売上実績 END) AS W_既存売上実績"
		xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 件数 END) AS W_既存件数"
		xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 前年実績 END) AS W_既存前年実績"
		xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 客数 END) AS W_既存客数"
		xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 予定労働時間 END) AS W_既存予定労働時間"
		xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 実労働時間 END) AS W_既存実労働時間"
		xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 件数*席数 END) AS W_既存件数ｘ席数"
	end if
	if xRuikeiShitei = 0 then
		if apintKizonKbn = 2 then
			xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計売上予算 ELSE 累計売上予算 END) AS W_既存累計売上予算"
			xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計売上実績 ELSE 累計売上実績 END) AS W_既存累計売上実績"
			xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存件数累計 ELSE 件数累計 END) AS W_既存累計件数"
			xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計前年実績 ELSE 累計前年実績 END) AS W_既存累計前年実績"
			xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計客数 ELSE 累計客数 END) AS W_既存累計客数"
			xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計予定労働時間 ELSE 累計予定労働時間 END) AS W_既存累計予定労働時間"
			xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存実労働時間累計 ELSE 実労働時間累計 END) AS W_既存累計実労働時間"
			xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存件数累計*席数 ELSE 件数累計*席数 END) AS W_既存累計件数ｘ席数"
		else
			xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計売上予算 END) AS W_既存累計売上予算"
			xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計売上実績 END) AS W_既存累計売上実績"
			xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 件数累計 END) AS W_既存累計件数"
			xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計前年実績 END) AS W_既存累計前年実績"
			xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計客数 END) AS W_既存累計客数"
			xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計予定労働時間 END) AS W_既存累計予定労働時間"
			xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 実労働時間累計 END) AS W_既存累計実労働時間"
			xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 件数累計*席数 END) AS W_既存累計件数ｘ席数"
		end if
	end if
	xSql = xSql & " FROM WA_FC売上報告書"
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & " AND 作成日時 = '" & apstrSystemDate & "'"
	xSql = xSql & ") AS W_地区業態0"
	xSql = xSql & " GROUP BY SESSIONID,作成日時,企業CD,業態CD"
	xSql = xSql & ") AS W_地区業態"
	xSql = xSql & " "
	xSql = xSql & "WHERE WA_FC売上報告書.SESSIONID =W_地区業態.SESSIONID"
	xSql = xSql & " AND WA_FC売上報告書.作成日時 =W_地区業態.作成日時"
	xSql = xSql & " AND WA_FC売上報告書.企業CD=W_地区業態.企業CD"
	xSql = xSql & " AND WA_FC売上報告書.業態CD=W_地区業態.業態CD"
	
	if cfExecSql(xSql) = false then
		call asErrorHTML(SQL_NG)
		'Response.Write xSql
		exit function
	end if
	
	xSql = "UPDATE WA_FC売上報告書 SET"
	xSql = xSql & " 売上予算比合計 = W_売上予算比"
	xSql = xSql & ",平均売上合計 = W_平均売上"
	xSql = xSql & ",売上前年比合計 = W_売上前年比"
	xSql = xSql & ",客単価合計 = W_客単価"
	xSql = xSql & ",労働予算比合計 = W_労働予算比"
	xSql = xSql & ",予定人時売上合計 = W_予定人時売上"
	xSql = xSql & ",実績人事売上合計 = W_実績人事売上"
	xSql = xSql & ",回転率合計 = W_回転率"
	xSql = xSql & ",既存売上予算比合計 = W_既存売上予算比"
	xSql = xSql & ",既存平均売上合計 = W_既存平均売上"
	xSql = xSql & ",既存売上前年比合計 = W_既存売上前年比"
	xSql = xSql & ",既存客単価合計 = W_既存客単価"
	xSql = xSql & ",既存労働予算比合計 = W_既存労働予算比"
	xSql = xSql & ",既存予定人時売上合計 = W_既存予定人時売上"
	xSql = xSql & ",既存実績人事売上合計 = W_既存実績人事売上"
	xSql = xSql & ",既存回転率合計 = W_既存回転率"
	if xRuikeiShitei = 0 then
		xSql = xSql & ",累計売上予算比合計 = W_累計売上予算比"
		xSql = xSql & ",累計平均売上合計 = W_累計平均売上"
		xSql = xSql & ",累計売上前年比合計 = W_累計売上前年比"
		xSql = xSql & ",累計客単価合計 = W_累計客単価"
		xSql = xSql & ",累計労働予算比合計 = W_累計労働予算比"
		xSql = xSql & ",累計予定人時売上合計 = W_累計予定人時売上"
		xSql = xSql & ",累計実績人事売上合計 = W_累計実績人事売上"
		xSql = xSql & ",累計回転率合計 = W_累計回転率"
		xSql = xSql & ",既存累計売上予算比合計 = W_既存累計売上予算比"
		xSql = xSql & ",既存累計平均売上合計 = W_既存累計平均売上"
		xSql = xSql & ",既存累計売上前年比合計 = W_既存累計売上前年比"
		xSql = xSql & ",既存累計客単価合計 = W_既存累計客単価"
		xSql = xSql & ",既存累計労働予算比合計 = W_既存累計労働予算比"
		xSql = xSql & ",既存累計予定人時売上合計 = W_既存累計予定人時売上"
		xSql = xSql & ",既存累計実績人事売上合計 = W_既存累計実績人事売上"
		xSql = xSql & ",既存累計回転率合計 = W_既存累計回転率"
	end if
	xSql = xSql & " FROM ("
	xSql = xSql & "SELECT SESSIONID,作成日時,企業CD,業態CD"
	xSql = xSql & ",(CASE WHEN 売上予算合計=0 THEN 0 ELSE 売上実績合計/売上予算合計*100 END) AS W_売上予算比"
	xSql = xSql & ",(CASE WHEN 件数合計=0 THEN 0 ELSE 売上実績合計/件数合計 END) AS W_平均売上"
	xSql = xSql & ",(CASE WHEN 前年実績合計=0 THEN 0 ELSE 売上実績合計/前年実績合計*100 END) AS W_売上前年比"
	xSql = xSql & ",(CASE WHEN 客数合計=0 THEN 0 ELSE 売上実績合計/客数合計 END) AS W_客単価"
	xSql = xSql & ",(CASE WHEN 予定労働時間合計=0 THEN 0 ELSE 実労働時間合計/予定労働時間合計*100 END) AS W_労働予算比"
	xSql = xSql & ",(CASE WHEN 予定労働時間合計=0 THEN 0 ELSE 売上予算合計/予定労働時間合計 END) AS W_予定人時売上"
	xSql = xSql & ",(CASE WHEN 実労働時間合計=0 THEN 0 ELSE 売上実績合計/実労働時間合計 END) AS W_実績人事売上"
	xSql = xSql & ",(CASE WHEN 件数ｘ席数合計=0 THEN 0 ELSE 客数合計/件数ｘ席数合計 END) AS W_回転率"
	xSql = xSql & ",(CASE WHEN 既存売上予算合計=0 THEN 0 ELSE 既存売上実績合計/既存売上予算合計*100 END) AS W_既存売上予算比"
	xSql = xSql & ",(CASE WHEN 既存件数合計=0 THEN 0 ELSE 既存売上実績合計/既存件数合計 END) AS W_既存平均売上"
	xSql = xSql & ",(CASE WHEN 既存前年実績合計=0 THEN 0 ELSE 既存売上実績合計/既存前年実績合計*100 END) AS W_既存売上前年比"
	xSql = xSql & ",(CASE WHEN 既存客数合計=0 THEN 0 ELSE 既存売上実績合計/既存客数合計 END) AS W_既存客単価"
	xSql = xSql & ",(CASE WHEN 既存予定労働時間合計=0 THEN 0 ELSE 既存実労働時間合計/既存予定労働時間合計*100 END) AS W_既存労働予算比"
	xSql = xSql & ",(CASE WHEN 既存予定労働時間合計=0 THEN 0 ELSE 既存売上予算合計/既存予定労働時間合計 END) AS W_既存予定人時売上"
	xSql = xSql & ",(CASE WHEN 既存実労働時間合計=0 THEN 0 ELSE 既存売上実績合計/既存実労働時間合計 END) AS W_既存実績人事売上"
	xSql = xSql & ",(CASE WHEN 既存件数ｘ席数合計=0 THEN 0 ELSE 既存客数合計/既存件数ｘ席数合計 END) AS W_既存回転率"
	if xRuikeiShitei = 0 then
		xSql = xSql & ",(CASE WHEN 累計売上予算合計=0 THEN 0 ELSE 累計売上実績合計/累計売上予算合計*100 END) AS W_累計売上予算比"
		xSql = xSql & ",(CASE WHEN 累計件数合計=0 THEN 0 ELSE 累計売上実績合計/累計件数合計 END) AS W_累計平均売上"
		xSql = xSql & ",(CASE WHEN 累計前年実績合計=0 THEN 0 ELSE 累計売上実績合計/累計前年実績合計*100 END) AS W_累計売上前年比"
		xSql = xSql & ",(CASE WHEN 累計客数合計=0 THEN 0 ELSE 累計売上実績合計/累計客数合計 END) AS W_累計客単価"
		xSql = xSql & ",(CASE WHEN 累計予定労働時間合計=0 THEN 0 ELSE 累計実労働時間合計/累計予定労働時間合計*100 END) AS W_累計労働予算比"
		xSql = xSql & ",(CASE WHEN 累計予定労働時間合計=0 THEN 0 ELSE 累計売上予算合計/累計予定労働時間合計 END) AS W_累計予定人時売上"
		xSql = xSql & ",(CASE WHEN 累計実労働時間合計=0 THEN 0 ELSE 累計売上実績合計/累計実労働時間合計 END) AS W_累計実績人事売上"
		xSql = xSql & ",(CASE WHEN 件数累計ｘ席数合計=0 THEN 0 ELSE 累計客数合計/件数累計ｘ席数合計 END) AS W_累計回転率"
		xSql = xSql & ",(CASE WHEN 既存累計売上予算合計=0 THEN 0 ELSE 既存累計売上実績合計/既存累計売上予算合計*100 END) AS W_既存累計売上予算比"
		xSql = xSql & ",(CASE WHEN 既存累計件数合計=0 THEN 0 ELSE 既存累計売上実績合計/既存累計件数合計 END) AS W_既存累計平均売上"
		xSql = xSql & ",(CASE WHEN 既存累計前年実績合計=0 THEN 0 ELSE 既存累計売上実績合計/既存累計前年実績合計*100 END) AS W_既存累計売上前年比"
		xSql = xSql & ",(CASE WHEN 既存累計客数合計=0 THEN 0 ELSE 既存累計売上実績合計/既存累計客数合計 END) AS W_既存累計客単価"
		xSql = xSql & ",(CASE WHEN 既存累計予定労働時間合計=0 THEN 0 ELSE 既存累計実労働時間合計/既存累計予定労働時間合計*100 END) AS W_既存累計労働予算比"
		xSql = xSql & ",(CASE WHEN 既存累計予定労働時間合計=0 THEN 0 ELSE 既存累計売上予算合計/既存累計予定労働時間合計 END) AS W_既存累計予定人時売上"
		xSql = xSql & ",(CASE WHEN 既存累計実労働時間合計=0 THEN 0 ELSE 既存累計売上実績合計/既存累計実労働時間合計 END) AS W_既存累計実績人事売上"
		xSql = xSql & ",(CASE WHEN 既存累計件数ｘ席数合計=0 THEN 0 ELSE 既存累計客数合計/既存累計件数ｘ席数合計 END) AS W_既存累計回転率"
	end if
	xSql = xSql & " FROM WA_FC売上報告書"
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & " AND 作成日時 = '" & apstrSystemDate & "'"
	xSql = xSql & ") AS W_地区業態"
	xSql = xSql & " "
	xSql = xSql & "WHERE WA_FC売上報告書.SESSIONID =W_地区業態.SESSIONID"
	xSql = xSql & " AND WA_FC売上報告書.作成日時 =W_地区業態.作成日時"
	xSql = xSql & " AND WA_FC売上報告書.企業CD=W_地区業態.企業CD"
	xSql = xSql & " AND WA_FC売上報告書.業態CD=W_地区業態.業態CD"
	
	if cfExecSql(xSql) = false then
		call asErrorHTML(SQL_NG)
		'Response.Write xSql
		exit function
	end if
	
	xSql = "UPDATE WA_FC売上報告書 SET"
	xSql = xSql & " 人時売上予算費合計 = W_人時売上予算費"
	xSql = xSql & ",既存人時売上予算費合計 = W_既存人時売上予算費"
	if xRuikeiShitei = 0 then
		xSql = xSql & ",累計人時売上予算費合計 = W_累計人時売上予算費"
		xSql = xSql & ",既存累計人時売上予算費合計 = W_既存累計人時売上予算費"
	end if
	xSql = xSql & " FROM ("
	xSql = xSql & "SELECT SESSIONID,作成日時,企業CD,業態CD"
	xSql = xSql & ",(CASE WHEN 予定人時売上合計=0 THEN 0 ELSE 実績人事売上合計/予定人時売上合計*100 END) AS W_人時売上予算費"
	xSql = xSql & ",(CASE WHEN 既存予定人時売上合計=0 THEN 0 ELSE 既存実績人事売上合計/既存予定人時売上合計*100 END) AS W_既存人時売上予算費"
	if xRuikeiShitei = 0 then
		xSql = xSql & ",(CASE WHEN 累計予定人時売上合計=0 THEN 0 ELSE 累計実績人事売上合計/累計予定人時売上合計*100 END) AS W_累計人時売上予算費"
		xSql = xSql & ",(CASE WHEN 既存累計予定人時売上合計=0 THEN 0 ELSE 既存累計実績人事売上合計/既存累計予定人時売上合計*100 END) AS W_既存累計人時売上予算費"
	end if
	xSql = xSql & " FROM WA_FC売上報告書"
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & " AND 作成日時 = '" & apstrSystemDate & "'"
	xSql = xSql & ") AS W_地区業態"
	xSql = xSql & " "
	xSql = xSql & "WHERE WA_FC売上報告書.SESSIONID =W_地区業態.SESSIONID"
	xSql = xSql & " AND WA_FC売上報告書.作成日時 =W_地区業態.作成日時"
	xSql = xSql & " AND WA_FC売上報告書.企業CD=W_地区業態.企業CD"
	xSql = xSql & " AND WA_FC売上報告書.業態CD=W_地区業態.業態CD"
	
	if cfExecSql(xSql) = false then
		call asErrorHTML(SQL_NG)
		'Response.Write xSql
		exit function
	end if
	
	' ****************************************************************************
	' ３．企業の合計情報を挿入
	' ****************************************************************************
	xSql = "UPDATE WA_FC売上報告書 SET"
	xSql = xSql & " 売上予算企業合計 = W_売上予算企業合計"
	xSql = xSql & ",売上実績企業合計 = W_売上実績企業合計"
	xSql = xSql & ",件数企業合計 = W_件数企業合計"
	xSql = xSql & ",前年実績企業合計 = W_前年実績企業合計"
	xSql = xSql & ",客数企業合計 = W_客数企業合計"
	xSql = xSql & ",予定労働時間企業合計 = W_予定労働時間企業合計"
	xSql = xSql & ",実労働時間企業合計 = W_実労働時間企業合計"
	xSql = xSql & ",件数ｘ席数企業合計 = W_件数ｘ席数企業合計"
	xSql = xSql & ",既存売上予算企業合計 = W_既存売上予算企業合計"
	xSql = xSql & ",既存売上実績企業合計 = W_既存売上実績企業合計"
	xSql = xSql & ",既存件数企業合計 = W_既存件数企業合計"
	xSql = xSql & ",既存前年実績企業合計 = W_既存前年実績企業合計"
	xSql = xSql & ",既存客数企業合計 = W_既存客数企業合計"
	xSql = xSql & ",既存予定労働時間企業合計 = W_既存予定労働時間企業合計"
	xSql = xSql & ",既存実労働時間企業合計 = W_既存実労働時間企業合計"
	xSql = xSql & ",既存件数ｘ席数企業合計 = W_既存件数ｘ席数企業合計"
	if xRuikeiShitei = 0 then
		xSql = xSql & ",累計売上予算企業合計 = W_累計売上予算企業合計"
		xSql = xSql & ",累計売上実績企業合計 = W_累計売上実績企業合計"
		xSql = xSql & ",累計件数企業合計 = W_累計件数企業合計"
		xSql = xSql & ",累計前年実績企業合計 = W_累計前年実績企業合計"
		xSql = xSql & ",累計客数企業合計 = W_累計客数企業合計"
		xSql = xSql & ",累計予定労働時間企業合計 = W_累計予定労働時間企業合計"
		xSql = xSql & ",累計実労働時間企業合計 = W_累計実労働時間企業合計"
		xSql = xSql & ",件数累計ｘ席数企業合計 = W_件数累計ｘ席数企業合計"
		xSql = xSql & ",既存累計売上予算企業合計 = W_既存累計売上予算企業合計"
		xSql = xSql & ",既存累計売上実績企業合計 = W_既存累計売上実績企業合計"
		xSql = xSql & ",既存累計件数企業合計 = W_既存累計件数企業合計"
		xSql = xSql & ",既存累計前年実績企業合計 = W_既存累計前年実績企業合計"
		xSql = xSql & ",既存累計客数企業合計 = W_既存累計客数企業合計"
		xSql = xSql & ",既存累計予定労働時間企業合計 = W_既存累計予定労働時間企業合計"
		xSql = xSql & ",既存累計実労働時間企業合計 = W_既存累計実労働時間企業合計"
		xSql = xSql & ",既存累計件数ｘ席数企業合計 = W_既存累計件数ｘ席数企業合計"
	end if
	xSql = xSql & " FROM ("
	xSql = xSql & "SELECT SESSIONID,作成日時,企業CD"
	xSql = xSql & ",SUM(売上予算) AS W_売上予算企業合計"
	xSql = xSql & ",SUM(売上実績) AS W_売上実績企業合計"
	xSql = xSql & ",SUM(件数) AS W_件数企業合計"
	xSql = xSql & ",SUM(前年実績) AS W_前年実績企業合計"
	xSql = xSql & ",SUM(客数) AS W_客数企業合計"
	xSql = xSql & ",SUM(予定労働時間) AS W_予定労働時間企業合計"
	xSql = xSql & ",SUM(実労働時間) AS W_実労働時間企業合計"
	xSql = xSql & ",SUM(件数*席数) AS W_件数ｘ席数企業合計"
	xSql = xSql & ",SUM(W_既存売上予算) AS W_既存売上予算企業合計"
	xSql = xSql & ",SUM(W_既存売上実績) AS W_既存売上実績企業合計"
	xSql = xSql & ",SUM(W_既存件数) AS W_既存件数企業合計"
	xSql = xSql & ",SUM(W_既存前年実績) AS W_既存前年実績企業合計"
	xSql = xSql & ",SUM(W_既存客数) AS W_既存客数企業合計"
	xSql = xSql & ",SUM(W_既存予定労働時間) AS W_既存予定労働時間企業合計"
	xSql = xSql & ",SUM(W_既存実労働時間) AS W_既存実労働時間企業合計"
	xSql = xSql & ",SUM(W_既存件数ｘ席数) AS W_既存件数ｘ席数企業合計"
	if xRuikeiShitei = 0 then
		xSql = xSql & ",SUM(累計売上予算) AS W_累計売上予算企業合計"
		xSql = xSql & ",SUM(累計売上実績) AS W_累計売上実績企業合計"
		xSql = xSql & ",SUM(件数累計) AS W_累計件数企業合計"
		xSql = xSql & ",SUM(累計前年実績) AS W_累計前年実績企業合計"
		xSql = xSql & ",SUM(累計客数) AS W_累計客数企業合計"
		xSql = xSql & ",SUM(累計予定労働時間) AS W_累計予定労働時間企業合計"
		xSql = xSql & ",SUM(実労働時間累計) AS W_累計実労働時間企業合計"
		xSql = xSql & ",SUM(件数累計*席数) AS W_件数累計ｘ席数企業合計"
		xSql = xSql & ",SUM(W_既存累計売上予算) AS W_既存累計売上予算企業合計"
		xSql = xSql & ",SUM(W_既存累計売上実績) AS W_既存累計売上実績企業合計"
		xSql = xSql & ",SUM(W_既存累計件数) AS W_既存累計件数企業合計"
		xSql = xSql & ",SUM(W_既存累計前年実績) AS W_既存累計前年実績企業合計"
		xSql = xSql & ",SUM(W_既存累計客数) AS W_既存累計客数企業合計"
		xSql = xSql & ",SUM(W_既存累計予定労働時間) AS W_既存累計予定労働時間企業合計"
		xSql = xSql & ",SUM(W_既存累計実労働時間) AS W_既存累計実労働時間企業合計"
		xSql = xSql & ",SUM(W_既存累計件数ｘ席数) AS W_既存累計件数ｘ席数企業合計"
	end if
	xSql = xSql & " FROM ("
	xSql = xSql & "SELECT SESSIONID,作成日時,企業CD"
	xSql = xSql & ",売上予算,売上実績,件数,前年実績,客数,予定労働時間,実労働時間,席数"
	if xRuikeiShitei = 0 then
		xSql = xSql & ",累計売上予算,累計売上実績,件数累計,累計前年実績,累計客数,累計予定労働時間,実労働時間累計"
	end if
	if apintKizonKbn = 2 then
		xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存売上予算 ELSE 売上予算 END) AS W_既存売上予算"
		xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存売上実績 ELSE 売上実績 END) AS W_既存売上実績"
		xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存件数 ELSE 件数 END) AS W_既存件数"
		xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存前年実績 ELSE 前年実績 END) AS W_既存前年実績"
		xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存客数 ELSE 客数 END) AS W_既存客数"
		xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存予定労働時間 ELSE 予定労働時間 END) AS W_既存予定労働時間"
		xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存実労働時間 ELSE 実労働時間 END) AS W_既存実労働時間"
		xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存件数*席数 ELSE 件数*席数 END) AS W_既存件数ｘ席数"
	else
		xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 売上予算 END) AS W_既存売上予算"
		xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 売上実績 END) AS W_既存売上実績"
		xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 件数 END) AS W_既存件数"
		xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 前年実績 END) AS W_既存前年実績"
		xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 客数 END) AS W_既存客数"
		xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 予定労働時間 END) AS W_既存予定労働時間"
		xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 実労働時間 END) AS W_既存実労働時間"
		xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 件数*席数 END) AS W_既存件数ｘ席数"
	end if
	if xRuikeiShitei = 0 then
		if apintKizonKbn = 2 then
			xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計売上予算 ELSE 累計売上予算 END) AS W_既存累計売上予算"
			xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計売上実績 ELSE 累計売上実績 END) AS W_既存累計売上実績"
			xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存件数累計 ELSE 件数累計 END) AS W_既存累計件数"
			xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計前年実績 ELSE 累計前年実績 END) AS W_既存累計前年実績"
			xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計客数 ELSE 累計客数 END) AS W_既存累計客数"
			xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計予定労働時間 ELSE 累計予定労働時間 END) AS W_既存累計予定労働時間"
			xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存実労働時間累計 ELSE 実労働時間累計 END) AS W_既存累計実労働時間"
			xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存件数累計*席数 ELSE 件数累計*席数 END) AS W_既存累計件数ｘ席数"
		else
			xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計売上予算 END) AS W_既存累計売上予算"
			xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計売上実績 END) AS W_既存累計売上実績"
			xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 件数累計 END) AS W_既存累計件数"
			xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計前年実績 END) AS W_既存累計前年実績"
			xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計客数 END) AS W_既存累計客数"
			xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計予定労働時間 END) AS W_既存累計予定労働時間"
			xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 実労働時間累計 END) AS W_既存累計実労働時間"
			xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 件数累計*席数 END) AS W_既存累計件数ｘ席数"
		end if
	end if
	xSql = xSql & " FROM WA_FC売上報告書"
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & " AND 作成日時 = '" & apstrSystemDate & "'"
	xSql = xSql & ") AS W_企業0"
	xSql = xSql & " GROUP BY SESSIONID,作成日時,企業CD"
	xSql = xSql & ") AS W_企業"
	xSql = xSql & " "
	xSql = xSql & "WHERE WA_FC売上報告書.SESSIONID =W_企業.SESSIONID"
	xSql = xSql & " AND WA_FC売上報告書.作成日時 =W_企業.作成日時"
	xSql = xSql & " AND WA_FC売上報告書.企業CD=W_企業.企業CD"
	
	if cfExecSql(xSql) = false then
		call asErrorHTML(SQL_NG)
		exit function
	end if
	
	xSql = "UPDATE WA_FC売上報告書 SET"
	xSql = xSql & " 売上予算比企業合計 = W_売上予算比"
	xSql = xSql & ",平均売上企業合計 = W_平均売上"
	xSql = xSql & ",売上前年比企業合計 = W_売上前年比"
	xSql = xSql & ",客単価企業合計 = W_客単価"
	xSql = xSql & ",労働予算比企業合計 = W_労働予算比"
	xSql = xSql & ",予定人時売上企業合計 = W_予定人時売上"
	xSql = xSql & ",実績人事売上企業合計 = W_実績人事売上"
	xSql = xSql & ",回転率企業合計 = W_回転率"
	xSql = xSql & ",既存売上予算比企業合計 = W_既存売上予算比"
	xSql = xSql & ",既存平均売上企業合計 = W_既存平均売上"
	xSql = xSql & ",既存売上前年比企業合計 = W_既存売上前年比"
	xSql = xSql & ",既存客単価企業合計 = W_既存客単価"
	xSql = xSql & ",既存労働予算比企業合計 = W_既存労働予算比"
	xSql = xSql & ",既存予定人時売上企業合計 = W_既存予定人時売上"
	xSql = xSql & ",既存実績人事売上企業合計 = W_既存実績人事売上"
	xSql = xSql & ",既存回転率企業合計 = W_既存回転率"
	if xRuikeiShitei = 0 then
		xSql = xSql & ",累計売上予算比企業合計 = W_累計売上予算比"
		xSql = xSql & ",累計平均売上企業合計 = W_累計平均売上"
		xSql = xSql & ",累計売上前年比企業合計 = W_累計売上前年比"
		xSql = xSql & ",累計客単価企業合計 = W_累計客単価"
		xSql = xSql & ",累計労働予算比企業合計 = W_累計労働予算比"
		xSql = xSql & ",累計予定人時売上企業合計 = W_累計予定人時売上"
		xSql = xSql & ",累計実績人事売上企業合計 = W_累計実績人事売上"
		xSql = xSql & ",累計回転率企業合計 = W_累計回転率"
		xSql = xSql & ",既存累計売上予算比企業合計 = W_既存累計売上予算比"
		xSql = xSql & ",既存累計平均売上企業合計 = W_既存累計平均売上"
		xSql = xSql & ",既存累計売上前年比企業合計 = W_既存累計売上前年比"
		xSql = xSql & ",既存累計客単価企業合計 = W_既存累計客単価"
		xSql = xSql & ",既存累計労働予算比企業合計 = W_既存累計労働予算比"
		xSql = xSql & ",既存累計予定人時売上企業合計 = W_既存累計予定人時売上"
		xSql = xSql & ",既存累計実績人事売上企業合計 = W_既存累計実績人事売上"
		xSql = xSql & ",既存累計回転率企業合計 = W_既存累計回転率"
	end if
	xSql = xSql & " FROM ("
	xSql = xSql & "SELECT SESSIONID,作成日時,企業CD"
	xSql = xSql & ",(CASE WHEN 売上予算企業合計=0 THEN 0 ELSE 売上実績企業合計/売上予算企業合計*100 END) AS W_売上予算比"
	xSql = xSql & ",(CASE WHEN 件数企業合計=0 THEN 0 ELSE 売上実績企業合計/件数企業合計 END) AS W_平均売上"
	xSql = xSql & ",(CASE WHEN 前年実績企業合計=0 THEN 0 ELSE 売上実績企業合計/前年実績企業合計*100 END) AS W_売上前年比"
	xSql = xSql & ",(CASE WHEN 客数企業合計=0 THEN 0 ELSE 売上実績企業合計/客数企業合計 END) AS W_客単価"
	xSql = xSql & ",(CASE WHEN 予定労働時間企業合計=0 THEN 0 ELSE 実労働時間企業合計/予定労働時間企業合計*100 END) AS W_労働予算比"
	xSql = xSql & ",(CASE WHEN 予定労働時間企業合計=0 THEN 0 ELSE 売上予算企業合計/予定労働時間企業合計 END) AS W_予定人時売上"
	xSql = xSql & ",(CASE WHEN 実労働時間企業合計=0 THEN 0 ELSE 売上実績企業合計/実労働時間企業合計 END) AS W_実績人事売上"
	xSql = xSql & ",(CASE WHEN 件数ｘ席数企業合計=0 THEN 0 ELSE 客数企業合計/件数ｘ席数企業合計 END) AS W_回転率"
	xSql = xSql & ",(CASE WHEN 既存売上予算企業合計=0 THEN 0 ELSE 既存売上実績企業合計/既存売上予算企業合計*100 END) AS W_既存売上予算比"
	xSql = xSql & ",(CASE WHEN 既存件数企業合計=0 THEN 0 ELSE 既存売上実績企業合計/既存件数企業合計 END) AS W_既存平均売上"
	xSql = xSql & ",(CASE WHEN 既存前年実績企業合計=0 THEN 0 ELSE 既存売上実績企業合計/既存前年実績企業合計*100 END) AS W_既存売上前年比"
	xSql = xSql & ",(CASE WHEN 既存客数企業合計=0 THEN 0 ELSE 既存売上実績企業合計/既存客数企業合計 END) AS W_既存客単価"
	xSql = xSql & ",(CASE WHEN 既存予定労働時間企業合計=0 THEN 0 ELSE 既存実労働時間企業合計/既存予定労働時間企業合計*100 END) AS W_既存労働予算比"
	xSql = xSql & ",(CASE WHEN 既存予定労働時間企業合計=0 THEN 0 ELSE 既存売上予算企業合計/既存予定労働時間企業合計 END) AS W_既存予定人時売上"
	xSql = xSql & ",(CASE WHEN 既存実労働時間企業合計=0 THEN 0 ELSE 既存売上実績企業合計/既存実労働時間企業合計 END) AS W_既存実績人事売上"
	xSql = xSql & ",(CASE WHEN 既存件数ｘ席数企業合計=0 THEN 0 ELSE 既存客数企業合計/既存件数ｘ席数企業合計 END) AS W_既存回転率"
	if xRuikeiShitei = 0 then
		xSql = xSql & ",(CASE WHEN 累計売上予算企業合計=0 THEN 0 ELSE 累計売上実績企業合計/累計売上予算企業合計*100 END) AS W_累計売上予算比"
		xSql = xSql & ",(CASE WHEN 累計件数企業合計=0 THEN 0 ELSE 累計売上実績企業合計/累計件数企業合計 END) AS W_累計平均売上"
		xSql = xSql & ",(CASE WHEN 累計前年実績企業合計=0 THEN 0 ELSE 累計売上実績企業合計/累計前年実績企業合計*100 END) AS W_累計売上前年比"
		xSql = xSql & ",(CASE WHEN 累計客数企業合計=0 THEN 0 ELSE 累計売上実績企業合計/累計客数企業合計 END) AS W_累計客単価"
		xSql = xSql & ",(CASE WHEN 累計予定労働時間企業合計=0 THEN 0 ELSE 累計実労働時間企業合計/累計予定労働時間企業合計*100 END) AS W_累計労働予算比"
		xSql = xSql & ",(CASE WHEN 累計予定労働時間企業合計=0 THEN 0 ELSE 累計売上予算企業合計/累計予定労働時間企業合計 END) AS W_累計予定人時売上"
		xSql = xSql & ",(CASE WHEN 累計実労働時間企業合計=0 THEN 0 ELSE 累計売上実績企業合計/累計実労働時間企業合計 END) AS W_累計実績人事売上"
		xSql = xSql & ",(CASE WHEN 件数累計ｘ席数企業合計=0 THEN 0 ELSE 累計客数企業合計/件数累計ｘ席数企業合計 END) AS W_累計回転率"
		xSql = xSql & ",(CASE WHEN 既存累計売上予算企業合計=0 THEN 0 ELSE 既存累計売上実績企業合計/既存累計売上予算企業合計*100 END) AS W_既存累計売上予算比"
		xSql = xSql & ",(CASE WHEN 既存累計件数企業合計=0 THEN 0 ELSE 既存累計売上実績企業合計/既存累計件数企業合計 END) AS W_既存累計平均売上"
		xSql = xSql & ",(CASE WHEN 既存累計前年実績企業合計=0 THEN 0 ELSE 既存累計売上実績企業合計/既存累計前年実績企業合計*100 END) AS W_既存累計売上前年比"
		xSql = xSql & ",(CASE WHEN 既存累計客数企業合計=0 THEN 0 ELSE 既存累計売上実績企業合計/既存累計客数企業合計 END) AS W_既存累計客単価"
		xSql = xSql & ",(CASE WHEN 既存累計予定労働時間企業合計=0 THEN 0 ELSE 既存累計実労働時間企業合計/既存累計予定労働時間企業合計*100 END) AS W_既存累計労働予算比"
		xSql = xSql & ",(CASE WHEN 既存累計予定労働時間企業合計=0 THEN 0 ELSE 既存累計売上予算企業合計/既存累計予定労働時間企業合計 END) AS W_既存累計予定人時売上"
		xSql = xSql & ",(CASE WHEN 既存累計実労働時間企業合計=0 THEN 0 ELSE 既存累計売上実績企業合計/既存累計実労働時間企業合計 END) AS W_既存累計実績人事売上"
		xSql = xSql & ",(CASE WHEN 既存累計件数ｘ席数企業合計=0 THEN 0 ELSE 既存累計客数企業合計/既存累計件数ｘ席数企業合計 END) AS W_既存累計回転率"
	end if
	xSql = xSql & " FROM WA_FC売上報告書"
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & " AND 作成日時 = '" & apstrSystemDate & "'"
	xSql = xSql & ") AS W_企業"
	xSql = xSql & " "
	xSql = xSql & "WHERE WA_FC売上報告書.SESSIONID =W_企業.SESSIONID"
	xSql = xSql & " AND WA_FC売上報告書.作成日時 =W_企業.作成日時"
	xSql = xSql & " AND WA_FC売上報告書.企業CD=W_企業.企業CD"
	
	if cfExecSql(xSql) = false then
		call asErrorHTML(SQL_NG)
		'Response.Write xSql
		exit function
	end if
	
	xSql = "UPDATE WA_FC売上報告書 SET"
	xSql = xSql & " 人時売上予算費企業合計 = W_人時売上予算費"
	xSql = xSql & ",既存人時売上予算費企業合計 = W_既存人時売上予算費"
	if xRuikeiShitei = 0 then
		xSql = xSql & ",累計人時売上予算費企業合計 = W_累計人時売上予算費"
		xSql = xSql & ",既存累計人時売上予算費企業合計 = W_既存累計人時売上予算費"
	end if
	xSql = xSql & " FROM ("
	xSql = xSql & "SELECT SESSIONID,作成日時,企業CD"
	xSql = xSql & ",(CASE WHEN 予定人時売上企業合計=0 THEN 0 ELSE 実績人事売上企業合計/予定人時売上企業合計*100 END) AS W_人時売上予算費"
	xSql = xSql & ",(CASE WHEN 既存予定人時売上企業合計=0 THEN 0 ELSE 既存実績人事売上企業合計/既存予定人時売上企業合計*100 END) AS W_既存人時売上予算費"
	if xRuikeiShitei = 0 then
		xSql = xSql & ",(CASE WHEN 累計予定人時売上企業合計=0 THEN 0 ELSE 累計実績人事売上企業合計/累計予定人時売上企業合計*100 END) AS W_累計人時売上予算費"
		xSql = xSql & ",(CASE WHEN 既存累計予定人時売上企業合計=0 THEN 0 ELSE 既存累計実績人事売上企業合計/既存累計予定人時売上企業合計*100 END) AS W_既存累計人時売上予算費"
	end if
	xSql = xSql & " FROM WA_FC売上報告書"
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & " AND 作成日時 = '" & apstrSystemDate & "'"
	xSql = xSql & ") AS W_企業"
	xSql = xSql & " "
	xSql = xSql & "WHERE WA_FC売上報告書.SESSIONID =W_企業.SESSIONID"
	xSql = xSql & " AND WA_FC売上報告書.作成日時 =W_企業.作成日時"
	xSql = xSql & " AND WA_FC売上報告書.企業CD=W_企業.企業CD"
	
	if cfExecSql(xSql) = false then
		call asErrorHTML(SQL_NG)
		'Response.Write xSql
		exit function
	end if
	
if apintGokeiFlg <> 0 then 'apintGokeiFlg=0なら合計非表示
	' ****************************************************************************
	' ４．総合計の合計情報を挿入
	' ****************************************************************************
	xSql = "UPDATE WA_FC売上報告書 SET"
	xSql = xSql & " 売上予算全合計 = W_売上予算全合計"
	xSql = xSql & ",売上実績全合計 = W_売上実績全合計"
	xSql = xSql & ",件数全合計 = W_件数全合計"
	xSql = xSql & ",前年実績全合計 = W_前年実績全合計"
	xSql = xSql & ",客数全合計 = W_客数全合計"
	xSql = xSql & ",予定労働時間全合計 = W_予定労働時間全合計"
	xSql = xSql & ",実労働時間全合計 = W_実労働時間全合計"
	xSql = xSql & ",件数ｘ席数全合計 = W_件数ｘ席数全合計"
	xSql = xSql & ",既存売上予算全合計 = W_既存売上予算全合計"
	xSql = xSql & ",既存売上実績全合計 = W_既存売上実績全合計"
	xSql = xSql & ",既存件数全合計 = W_既存件数全合計"
	xSql = xSql & ",既存前年実績全合計 = W_既存前年実績全合計"
	xSql = xSql & ",既存客数全合計 = W_既存客数全合計"
	xSql = xSql & ",既存予定労働時間全合計 = W_既存予定労働時間全合計"
	xSql = xSql & ",既存実労働時間全合計 = W_既存実労働時間全合計"
	xSql = xSql & ",既存件数ｘ席数全合計 = W_既存件数ｘ席数全合計"
	if xRuikeiShitei = 0 then
		xSql = xSql & ",累計売上予算全合計 = W_累計売上予算全合計"
		xSql = xSql & ",累計売上実績全合計 = W_累計売上実績全合計"
		xSql = xSql & ",累計件数全合計 = W_累計件数全合計"
		xSql = xSql & ",累計前年実績全合計 = W_累計前年実績全合計"
		xSql = xSql & ",累計客数全合計 = W_累計客数全合計"
		xSql = xSql & ",累計予定労働時間全合計 = W_累計予定労働時間全合計"
		xSql = xSql & ",累計実労働時間全合計 = W_累計実労働時間全合計"
		xSql = xSql & ",件数累計ｘ席数全合計 = W_件数累計ｘ席数全合計"
		xSql = xSql & ",既存累計売上予算全合計 = W_既存累計売上予算全合計"
		xSql = xSql & ",既存累計売上実績全合計 = W_既存累計売上実績全合計"
		xSql = xSql & ",既存累計件数全合計 = W_既存累計件数全合計"
		xSql = xSql & ",既存累計前年実績全合計 = W_既存累計前年実績全合計"
		xSql = xSql & ",既存累計客数全合計 = W_既存累計客数全合計"
		xSql = xSql & ",既存累計予定労働時間全合計 = W_既存累計予定労働時間全合計"
		xSql = xSql & ",既存累計実労働時間全合計 = W_既存累計実労働時間全合計"
		xSql = xSql & ",既存累計件数ｘ席数全合計 = W_既存累計件数ｘ席数全合計"
	end if
	xSql = xSql & " FROM ("
	xSql = xSql & "SELECT SESSIONID,作成日時"
	xSql = xSql & ",SUM(売上予算) AS W_売上予算全合計"
	xSql = xSql & ",SUM(売上実績) AS W_売上実績全合計"
	xSql = xSql & ",SUM(件数) AS W_件数全合計"
	xSql = xSql & ",SUM(前年実績) AS W_前年実績全合計"
	xSql = xSql & ",SUM(客数) AS W_客数全合計"
	xSql = xSql & ",SUM(予定労働時間) AS W_予定労働時間全合計"
	xSql = xSql & ",SUM(実労働時間) AS W_実労働時間全合計"
	xSql = xSql & ",SUM(件数*席数) AS W_件数ｘ席数全合計"
	xSql = xSql & ",SUM(W_既存売上予算) AS W_既存売上予算全合計"
	xSql = xSql & ",SUM(W_既存売上実績) AS W_既存売上実績全合計"
	xSql = xSql & ",SUM(W_既存件数) AS W_既存件数全合計"
	xSql = xSql & ",SUM(W_既存前年実績) AS W_既存前年実績全合計"
	xSql = xSql & ",SUM(W_既存客数) AS W_既存客数全合計"
	xSql = xSql & ",SUM(W_既存予定労働時間) AS W_既存予定労働時間全合計"
	xSql = xSql & ",SUM(W_既存実労働時間) AS W_既存実労働時間全合計"
	xSql = xSql & ",SUM(W_既存件数ｘ席数) AS W_既存件数ｘ席数全合計"
	if xRuikeiShitei = 0 then
		xSql = xSql & ",SUM(累計売上予算) AS W_累計売上予算全合計"
		xSql = xSql & ",SUM(累計売上実績) AS W_累計売上実績全合計"
		xSql = xSql & ",SUM(件数累計) AS W_累計件数全合計"
		xSql = xSql & ",SUM(累計前年実績) AS W_累計前年実績全合計"
		xSql = xSql & ",SUM(累計客数) AS W_累計客数全合計"
		xSql = xSql & ",SUM(累計予定労働時間) AS W_累計予定労働時間全合計"
		xSql = xSql & ",SUM(実労働時間累計) AS W_累計実労働時間全合計"
		xSql = xSql & ",SUM(件数累計*席数) AS W_件数累計ｘ席数全合計"
		xSql = xSql & ",SUM(W_既存累計売上予算) AS W_既存累計売上予算全合計"
		xSql = xSql & ",SUM(W_既存累計売上実績) AS W_既存累計売上実績全合計"
		xSql = xSql & ",SUM(W_既存累計件数) AS W_既存累計件数全合計"
		xSql = xSql & ",SUM(W_既存累計前年実績) AS W_既存累計前年実績全合計"
		xSql = xSql & ",SUM(W_既存累計客数) AS W_既存累計客数全合計"
		xSql = xSql & ",SUM(W_既存累計予定労働時間) AS W_既存累計予定労働時間全合計"
		xSql = xSql & ",SUM(W_既存累計実労働時間) AS W_既存累計実労働時間全合計"
		xSql = xSql & ",SUM(W_既存累計件数ｘ席数) AS W_既存累計件数ｘ席数全合計"
	end if
	xSql = xSql & " FROM ("
	xSql = xSql & "SELECT SESSIONID,作成日時"
	xSql = xSql & ",売上予算,売上実績,件数,前年実績,客数,予定労働時間,実労働時間,席数"
	if xRuikeiShitei = 0 then
		xSql = xSql & ",累計売上予算,累計売上実績,件数累計,累計前年実績,累計客数,累計予定労働時間,実労働時間累計"
	end if
	if apintKizonKbn = 2 then
		xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存売上予算 ELSE 売上予算 END) AS W_既存売上予算"
		xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存売上実績 ELSE 売上実績 END) AS W_既存売上実績"
		xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存件数 ELSE 件数 END) AS W_既存件数"
		xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存前年実績 ELSE 前年実績 END) AS W_既存前年実績"
		xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存客数 ELSE 客数 END) AS W_既存客数"
		xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存予定労働時間 ELSE 予定労働時間 END) AS W_既存予定労働時間"
		xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存実労働時間 ELSE 実労働時間 END) AS W_既存実労働時間"
		xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存件数*席数 ELSE 件数*席数 END) AS W_既存件数ｘ席数"
	else
		xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 売上予算 END) AS W_既存売上予算"
		xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 売上実績 END) AS W_既存売上実績"
		xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 件数 END) AS W_既存件数"
		xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 前年実績 END) AS W_既存前年実績"
		xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 客数 END) AS W_既存客数"
		xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 予定労働時間 END) AS W_既存予定労働時間"
		xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 実労働時間 END) AS W_既存実労働時間"
		xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 件数*席数 END) AS W_既存件数ｘ席数"
	end if
	if xRuikeiShitei = 0 then
		if apintKizonKbn = 2 then
			xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計売上予算 ELSE 累計売上予算 END) AS W_既存累計売上予算"
			xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計売上実績 ELSE 累計売上実績 END) AS W_既存累計売上実績"
			xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存件数累計 ELSE 件数累計 END) AS W_既存累計件数"
			xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計前年実績 ELSE 累計前年実績 END) AS W_既存累計前年実績"
			xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計客数 ELSE 累計客数 END) AS W_既存累計客数"
			xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存累計予定労働時間 ELSE 累計予定労働時間 END) AS W_既存累計予定労働時間"
			xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存実労働時間累計 ELSE 実労働時間累計 END) AS W_既存累計実労働時間"
			xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 既存件数累計*席数 ELSE 件数累計*席数 END) AS W_既存累計件数ｘ席数"
		else
			xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計売上予算 END) AS W_既存累計売上予算"
			xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計売上実績 END) AS W_既存累計売上実績"
			xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 件数累計 END) AS W_既存累計件数"
			xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計前年実績 END) AS W_既存累計前年実績"
			xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計客数 END) AS W_既存累計客数"
			xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 累計予定労働時間 END) AS W_既存累計予定労働時間"
			xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 実労働時間累計 END) AS W_既存累計実労働時間"
			xSql = xSql & ",(CASE WHEN 新店ﾌﾗｸﾞ=1 THEN 0 ELSE 件数累計*席数 END) AS W_既存累計件数ｘ席数"
		end if
	end if
	xSql = xSql & " FROM WA_FC売上報告書"
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & " AND 作成日時 = '" & apstrSystemDate & "'"
	xSql = xSql & ") AS W_総合計0"
	xSql = xSql & " GROUP BY SESSIONID,作成日時"
	xSql = xSql & ") AS W_総合計"
	xSql = xSql & " "
	xSql = xSql & "WHERE WA_FC売上報告書.SESSIONID =W_総合計.SESSIONID"
	xSql = xSql & " AND WA_FC売上報告書.作成日時 =W_総合計.作成日時"
	
	if cfExecSql(xSql) = false then
		call asErrorHTML(SQL_NG)
		exit function
	end if
	
	xSql = "UPDATE WA_FC売上報告書 SET"
	xSql = xSql & " 売上予算比全合計 = W_売上予算比"
	xSql = xSql & ",平均売上全合計 = W_平均売上"
	xSql = xSql & ",売上前年比全合計 = W_売上前年比"
	xSql = xSql & ",客単価全合計 = W_客単価"
	xSql = xSql & ",労働予算比全合計 = W_労働予算比"
	xSql = xSql & ",予定人時売上全合計 = W_予定人時売上"
	xSql = xSql & ",実績人事売上全合計 = W_実績人事売上"
	xSql = xSql & ",回転率全合計 = W_回転率"
	xSql = xSql & ",既存売上予算比全合計 = W_既存売上予算比"
	xSql = xSql & ",既存平均売上全合計 = W_既存平均売上"
	xSql = xSql & ",既存売上前年比全合計 = W_既存売上前年比"
	xSql = xSql & ",既存客単価全合計 = W_既存客単価"
	xSql = xSql & ",既存労働予算比全合計 = W_既存労働予算比"
	xSql = xSql & ",既存予定人時売上全合計 = W_既存予定人時売上"
	xSql = xSql & ",既存実績人事売上全合計 = W_既存実績人事売上"
	xSql = xSql & ",既存回転率全合計 = W_既存回転率"
	if xRuikeiShitei = 0 then
		xSql = xSql & ",累計売上予算比全合計 = W_累計売上予算比"
		xSql = xSql & ",累計平均売上全合計 = W_累計平均売上"
		xSql = xSql & ",累計売上前年比全合計 = W_累計売上前年比"
		xSql = xSql & ",累計客単価全合計 = W_累計客単価"
		xSql = xSql & ",累計労働予算比全合計 = W_累計労働予算比"
		xSql = xSql & ",累計予定人時売上全合計 = W_累計予定人時売上"
		xSql = xSql & ",累計実績人事売上全合計 = W_累計実績人事売上"
		xSql = xSql & ",累計回転率全合計 = W_累計回転率"
		xSql = xSql & ",既存累計売上予算比全合計 = W_既存累計売上予算比"
		xSql = xSql & ",既存累計平均売上全合計 = W_既存累計平均売上"
		xSql = xSql & ",既存累計売上前年比全合計 = W_既存累計売上前年比"
		xSql = xSql & ",既存累計客単価全合計 = W_既存累計客単価"
		xSql = xSql & ",既存累計労働予算比全合計 = W_既存累計労働予算比"
		xSql = xSql & ",既存累計予定人時売上全合計 = W_既存累計予定人時売上"
		xSql = xSql & ",既存累計実績人事売上全合計 = W_既存累計実績人事売上"
		xSql = xSql & ",既存累計回転率全合計 = W_既存累計回転率"
	end if
	xSql = xSql & " FROM ("
	xSql = xSql & "SELECT SESSIONID,作成日時"
	xSql = xSql & ",(CASE WHEN 売上予算全合計=0 THEN 0 ELSE 売上実績全合計/売上予算全合計*100 END) AS W_売上予算比"
	xSql = xSql & ",(CASE WHEN 件数全合計=0 THEN 0 ELSE 売上実績全合計/件数全合計 END) AS W_平均売上"
	xSql = xSql & ",(CASE WHEN 前年実績全合計=0 THEN 0 ELSE 売上実績全合計/前年実績全合計*100 END) AS W_売上前年比"
	xSql = xSql & ",(CASE WHEN 客数全合計=0 THEN 0 ELSE 売上実績全合計/客数全合計 END) AS W_客単価"
	xSql = xSql & ",(CASE WHEN 予定労働時間全合計=0 THEN 0 ELSE 実労働時間全合計/予定労働時間全合計*100 END) AS W_労働予算比"
	xSql = xSql & ",(CASE WHEN 予定労働時間全合計=0 THEN 0 ELSE 売上予算全合計/予定労働時間全合計 END) AS W_予定人時売上"
	xSql = xSql & ",(CASE WHEN 実労働時間全合計=0 THEN 0 ELSE 売上実績全合計/実労働時間全合計 END) AS W_実績人事売上"
	xSql = xSql & ",(CASE WHEN 件数ｘ席数全合計=0 THEN 0 ELSE 客数全合計/件数ｘ席数全合計 END) AS W_回転率"
	xSql = xSql & ",(CASE WHEN 既存売上予算全合計=0 THEN 0 ELSE 既存売上実績全合計/既存売上予算全合計*100 END) AS W_既存売上予算比"
	xSql = xSql & ",(CASE WHEN 既存件数全合計=0 THEN 0 ELSE 既存売上実績全合計/既存件数全合計 END) AS W_既存平均売上"
	xSql = xSql & ",(CASE WHEN 既存前年実績全合計=0 THEN 0 ELSE 既存売上実績全合計/既存前年実績全合計*100 END) AS W_既存売上前年比"
	xSql = xSql & ",(CASE WHEN 既存客数全合計=0 THEN 0 ELSE 既存売上実績全合計/既存客数全合計 END) AS W_既存客単価"
	xSql = xSql & ",(CASE WHEN 既存予定労働時間全合計=0 THEN 0 ELSE 既存実労働時間全合計/既存予定労働時間全合計*100 END) AS W_既存労働予算比"
	xSql = xSql & ",(CASE WHEN 既存予定労働時間全合計=0 THEN 0 ELSE 既存売上予算全合計/既存予定労働時間全合計 END) AS W_既存予定人時売上"
	xSql = xSql & ",(CASE WHEN 既存実労働時間全合計=0 THEN 0 ELSE 既存売上実績全合計/既存実労働時間全合計 END) AS W_既存実績人事売上"
	xSql = xSql & ",(CASE WHEN 既存件数ｘ席数全合計=0 THEN 0 ELSE 既存客数全合計/既存件数ｘ席数全合計 END) AS W_既存回転率"
	if xRuikeiShitei = 0 then
		xSql = xSql & ",(CASE WHEN 累計売上予算全合計=0 THEN 0 ELSE 累計売上実績全合計/累計売上予算全合計*100 END) AS W_累計売上予算比"
		xSql = xSql & ",(CASE WHEN 累計件数全合計=0 THEN 0 ELSE 累計売上実績全合計/累計件数全合計 END) AS W_累計平均売上"
		xSql = xSql & ",(CASE WHEN 累計前年実績全合計=0 THEN 0 ELSE 累計売上実績全合計/累計前年実績全合計*100 END) AS W_累計売上前年比"
		xSql = xSql & ",(CASE WHEN 累計客数全合計=0 THEN 0 ELSE 累計売上実績全合計/累計客数全合計 END) AS W_累計客単価"
		xSql = xSql & ",(CASE WHEN 累計予定労働時間全合計=0 THEN 0 ELSE 累計実労働時間全合計/累計予定労働時間全合計*100 END) AS W_累計労働予算比"
		xSql = xSql & ",(CASE WHEN 累計予定労働時間全合計=0 THEN 0 ELSE 累計売上予算全合計/累計予定労働時間全合計 END) AS W_累計予定人時売上"
		xSql = xSql & ",(CASE WHEN 累計実労働時間全合計=0 THEN 0 ELSE 累計売上実績全合計/累計実労働時間全合計 END) AS W_累計実績人事売上"
		xSql = xSql & ",(CASE WHEN 件数累計ｘ席数全合計=0 THEN 0 ELSE 累計客数全合計/件数累計ｘ席数全合計 END) AS W_累計回転率"
		xSql = xSql & ",(CASE WHEN 既存累計売上予算全合計=0 THEN 0 ELSE 既存累計売上実績全合計/既存累計売上予算全合計*100 END) AS W_既存累計売上予算比"
		xSql = xSql & ",(CASE WHEN 既存累計件数全合計=0 THEN 0 ELSE 既存累計売上実績全合計/既存累計件数全合計 END) AS W_既存累計平均売上"
		xSql = xSql & ",(CASE WHEN 既存累計前年実績全合計=0 THEN 0 ELSE 既存累計売上実績全合計/既存累計前年実績全合計*100 END) AS W_既存累計売上前年比"
		xSql = xSql & ",(CASE WHEN 既存累計客数全合計=0 THEN 0 ELSE 既存累計売上実績全合計/既存累計客数全合計 END) AS W_既存累計客単価"
		xSql = xSql & ",(CASE WHEN 既存累計予定労働時間全合計=0 THEN 0 ELSE 既存累計実労働時間全合計/既存累計予定労働時間全合計*100 END) AS W_既存累計労働予算比"
		xSql = xSql & ",(CASE WHEN 既存累計予定労働時間全合計=0 THEN 0 ELSE 既存累計売上予算全合計/既存累計予定労働時間全合計 END) AS W_既存累計予定人時売上"
		xSql = xSql & ",(CASE WHEN 既存累計実労働時間全合計=0 THEN 0 ELSE 既存累計売上実績全合計/既存累計実労働時間全合計 END) AS W_既存累計実績人事売上"
		xSql = xSql & ",(CASE WHEN 既存累計件数ｘ席数全合計=0 THEN 0 ELSE 既存累計客数全合計/既存累計件数ｘ席数全合計 END) AS W_既存累計回転率"
	end if
	xSql = xSql & " FROM WA_FC売上報告書"
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & " AND 作成日時 = '" & apstrSystemDate & "'"
	xSql = xSql & ") AS W_総合計"
	xSql = xSql & " "
	xSql = xSql & "WHERE WA_FC売上報告書.SESSIONID =W_総合計.SESSIONID"
	xSql = xSql & " AND WA_FC売上報告書.作成日時 =W_総合計.作成日時"
	
	if cfExecSql(xSql) = false then
		call asErrorHTML(SQL_NG)
		'Response.Write xSql
		exit function
	end if
	
	xSql = "UPDATE WA_FC売上報告書 SET"
	xSql = xSql & " 人時売上予算費全合計 = W_人時売上予算費"
	xSql = xSql & ",既存人時売上予算費全合計 = W_既存人時売上予算費"
	if xRuikeiShitei = 0 then
		xSql = xSql & ",累計人時売上予算費全合計 = W_累計人時売上予算費"
		xSql = xSql & ",既存累計人時売上予算費全合計 = W_既存累計人時売上予算費"
	end if
	xSql = xSql & " FROM ("
	xSql = xSql & "SELECT SESSIONID,作成日時"
	xSql = xSql & ",(CASE WHEN 予定人時売上全合計=0 THEN 0 ELSE 実績人事売上全合計/予定人時売上全合計*100 END) AS W_人時売上予算費"
	xSql = xSql & ",(CASE WHEN 既存予定人時売上全合計=0 THEN 0 ELSE 既存実績人事売上全合計/既存予定人時売上全合計*100 END) AS W_既存人時売上予算費"
	if xRuikeiShitei = 0 then
		xSql = xSql & ",(CASE WHEN 累計予定人時売上全合計=0 THEN 0 ELSE 累計実績人事売上全合計/累計予定人時売上全合計*100 END) AS W_累計人時売上予算費"
		xSql = xSql & ",(CASE WHEN 既存累計予定人時売上全合計=0 THEN 0 ELSE 既存累計実績人事売上全合計/既存累計予定人時売上全合計*100 END) AS W_既存累計人時売上予算費"
	end if
	xSql = xSql & " FROM WA_FC売上報告書"
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & " AND 作成日時 = '" & apstrSystemDate & "'"
	xSql = xSql & ") AS W_総合計"
	xSql = xSql & " "
	xSql = xSql & "WHERE WA_FC売上報告書.SESSIONID =W_総合計.SESSIONID"
	xSql = xSql & " AND WA_FC売上報告書.作成日時 =W_総合計.作成日時"
	
	if cfExecSql(xSql) = false then
		call asErrorHTML(SQL_NG)
		'Response.Write xSql
		exit function
	end if
end if
	
	afWkUpdate = true
	
end function
'2006/06/16 Ver 6.6.16 by T.Yoshimura----END

%>

<%
function afOpenRpt()
'************************************************************************
'*  関数名      : function afOpenRpt()
'*  版数        : 001
'*  機能概要    : ﾚﾎﾟｰﾄ表示
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2001/07/25 Ver 001 版数を001とする  by 林田
'*              : 2006/06/16 Ver 6.6.16 検索条件の「業態別」「地区別」に「店舗別」追加
'*                                      検索条件に「店舗順、金額順、客数順、客単価順」追加
'*                                      ActiveReport2.0対応 by T.Yoshimura
'************************************************************************
Dim xSql			'SQL

On Error Resume Next

	afOpenRpt = false
	
'2006/06/16 Ver 6.6.16 by T.Yoshimura----BEGIN
' asMainへ移動
'	'年別のときと、累計表示なしのときはﾌﾗｸﾞをたてる
'	if apintJyoken = "1" or apintRuikei = 0 or apintRuiDef = "0" then
'		xRuikeiShitei = 1
'	else
'		xRuikeiShitei = 0
'	end if
'2006/06/16 Ver 6.6.16 by T.Yoshimura----END
	
'2006/06/15 Ver 6.6.16 by T.Yoshimura----BEGIN
'	xSql = "SELECT * FROM WA_FC売上報告書 WITH (NOLOCK) "
'	xSql = xSql & "WHERE SESSIONID = '" & apstrSessionID & "' "
'	xSql = xSql & "AND 作成日時 = '" & apstrSystemDate & "' "
'	xSql = xSql & "ORDER BY 企業CD,業態CD,店舗CD"
	xSql = "SELECT *"
	xSql = xSql & ",'" & apFcOwnerKigyoCd & "' KigyoCD"
	xSql = xSql & ",'" & apFcOwnerKigyoNm & "' KigyoNM"
	xSql = xSql & ",'" & apstrHeader & "' Date"
	xSql = xSql & "," & xRuikeiShitei & " Shitei"
	xSql = xSql & "," & apintSort & " Sort"
	xSql = xSql & ",'" & apstrYoubi & "' Youbi"
	xSql = xSql & "," & apintZennenKbn & " ZenDispKbn"
	xSql = xSql & "," & apintKizonKbn & " KizonKbn"
	xSql = xSql & "," & apintGokeiFlg & " GokeiFlg"
	xSql = xSql & " FROM WA_FC売上報告書 WITH (NOLOCK)"
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & " AND 作成日時 = '" & apstrSystemDate & "'"
	xSql = xSql & " ORDER BY 企業CD"
	if apintSort <> "3" then
		' 業態別 or 地区別
		xSql = xSql & ",業態CD"
	end if
	if apintSequence = "2" then
		' 金額順
		xSql = xSql & ",売上実績 DESC"
	elseif apintSequence = "3" then
		' 客数順
		xSql = xSql & ",客数 DESC"
	elseif apintSequence = "4" then
		' 客単価順
		xSql = xSql & ",客単価 DESC"
	end if
	xSql = xSql & ",店舗CD"
'2006/06/15 Ver 6.6.16 by T.Yoshimura----END
	
	'ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ作成
	'★★★★ここから★★★★★
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
'2006/06/06 Ver 6.6.16 by T.Yoshimura----BEGIN
'		Set rptServer = CreateObject(AR_GAR480 & ".ReportServer")
'		rptServer.rptConnectString = DB_CONNECTSTRING_ARPT
'				
'		iWhichRpt = CInt(Request.QueryString("cboReport"))
'
'		rptServer.Report = cint(RPT_GAR050)
'
'		rptServer.EnhancedLogging=False
		Set rptServer = server.CreateObject(AR2_COMMON & ".RptServer")
		'デバッグ用のログを出力します。
		rptServer.Debugging = false
		rptServer.RPXName = ("gar480.rpx")
		rptServer.CommandTime = RPT_TIMEOUT
		rptServer.ConnectString = DB_CONNECTSTRING_ARPT
'2006/06/06 Ver 6.6.16 by T.Yoshimura----END
		rptServer.RptPath = RPT_OUTPUT_PATH
'2006/06/06 Ver 6.6.16 by T.Yoshimura----BEGIN
		rptServer.RpxPath = RPX_PATH
'2006/06/06 Ver 6.6.16 by T.Yoshimura----END

		rptServer.SQL = xSql

		'ﾊﾟﾗﾒｰﾀ指定(ﾍﾟｰｼﾞ・日付・時間・企業名・対象年月日)
		rptServer.PagePtn             = Request("hidPage")
		rptServer.DatePtn             = Request("hidDate")
		rptServer.timePtn             = Request("hidTime")
'2006/06/06 Ver 6.6.16 by T.Yoshimura----BEGIN
'		rptServer.gar050_KigyoCD      = apFcOwnerKigyoCd
'		rptServer.gar050_KigyoNM      = Session("wk_ComName")
'		rptServer.gar050_Date         = apstrHeader
'		rptServer.gar050_Shitei       = xRuikeiShitei
'		rptServer.gar050_Sort         = apintSort
'		rptServer.gar050_Youbi        = apstrYoubi
'		rptServer.gar050_ZenDispKbn   = apintZennenKbn
'		rptServer.gar050_KizonKbn     = apintKizonKbn
'		rptServer.gar040_Goukin       = apintGokeiFlg
'		
'		'レポートを作成します。
'		bRunSuccess = rptServer.RunReport()
'
'		fName = rptServer.FileName
'
'		'操作監視履歴(検索終了)
'		if PG_KANSHI="ON" then
'			call cfSrchWriteEndLog(false,apstrSystemDate)
'		end if
		'WebサーバーにRDFファイルを保存し、ファイル名を取得します。
		fName = rptServer.SaveToRDFFile()
'2006/06/06 Ver 6.6.16 by T.Yoshimura----END
		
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
'2006/06/06 Ver 6.6.16 by T.Yoshimura----BEGIN
'		If  bRunSuccess  Then ' 成功
		if fName<>"" then
			'操作監視履歴(検索終了)
			if PG_KANSHI="ON" then
				call cfSrchWriteEndLog(false,apstrSystemDate)
			end if
'2006/06/06 Ver 6.6.16 by T.Yoshimura----END
			
			'ActiveX Controlのコードを作成します。
'2006/06/15 Ver 6.6.16 by T.Yoshimura----BEGIN
'			Call SendActiveXHTML(false,"parent.fraCommand.afPreview();")
			Call SendActiveXHTML2(false,"parent.fraCommand.afPreview();")
'2006/06/15 Ver 6.6.16 by T.Yoshimura----END
			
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
Sub asErrorHTML(pErr)
'************************************************************************
'*  関数名      : Sub asErrorHTML()
'*  版数        : 001
'*  機能概要    : DBエラー時のHTML文作成
'*  引数        : ｴﾗｰﾌｪｰｽﾞ
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2004/06/04 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xMsg  'エラーメッセージ

	if cint(pErr)<>99 then
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(false,apstrSystemDate)
		end if
	end if
	
	'エラー分別
	select case pErr
		case 0
			xMsg = "検索データはありませんでした"
		case else
			xMsg = "処理がタイムアウトになりました<BR>時間をおいて再度実行してください"
	end select

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
'☆☆☆　Satus表示　☆☆☆☆

	'HTML作成
%>
<body onload="ajPrevOn();">

	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center">
			<font color="red"><strong><% = xMsg%><strong></font></td></tr>
	</table>

</body>
</html>
	
<%
end sub
%>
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
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">

<script language="javascript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
<%
dim Fnm
Dim aglngKigyoCd				'所属企業コード
Dim agintJyoken					'検索条件
Dim agintYear					'対象年
Dim agintMonth					'対象月
Dim agstrTenponm				'店舗名
Dim agstrTenpoData				'店舗選択ﾃﾞｰﾀ(一次元配列)
Dim agstrDateF					'対象日FROM
Dim agstrDateT					'対象日TO
Dim agstrDateF_Zen				'対象日FROM
Dim agstrDateT_Zen				'対象日TO
Dim agstrHeader					'対象日ﾍｯﾀﾞ
Dim agstrMeisaiTenpo			'店舗ｺｰﾄﾞｽﾄｱﾄﾞ用
Dim agintSort					'ｿｰﾄ順
Dim agintRuikei					'日計/累計
Dim agstrSql					'SQL文

Dim agstrKessanM				'決算月
Dim agstrKessanD				'決算日
Dim agintNendoFlg				'年度ﾌﾗｸﾞ
Dim agintGetudoFlg				'月度ﾌﾗｸﾞ
Dim agstrSyuCd					'週CD
Dim agstrSyu_Syonichi			'週初日
Dim agstrSyuSyonichi_Cal		'週初日（暦上）
Dim agintSyu_Yobi				'週初曜日

Dim agintEditFlg				'検索結果表示方法
Const agHYOJI_GRAPH   = "1"		'検索結果表示：グラフ
Const agHYOJI_PREVIEW = "2"		'検索結果表示：プレビュー

Dim ystr
Dim agstrTblData()				'日別客層検索結果データ
Dim aglngTotalData				'日別客層検索データ総数
const apintTHISYEAR = 0
const apintLASTYEAR = 1

Dim agintError					'ｴﾗｰ処理ｺｰﾄﾞ
'---ins-sta Rev 1.2.0 by にしむら
dim agstrGrfTitle				'グラフタイトル
'---ins-end Rev 1.2.0

Const RPT_NAME = "gar280r110.ReportServer"

call asMain

Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/11 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apintError		'ｴﾗｰｺｰﾄﾞ
	Dim apintIndex		'ﾙｰﾌﾟｶｳﾝﾀ
	Dim apintExistFlg	'明細存在ﾌﾗｸﾞ
	Dim apstrDateF_Last	'前年度対象期間開始日
	Dim apstrDateT_Last	'前年度対象期間終了日

	'ｾｯｼｮﾝﾁｪｯｸ
	if not cfSessionChk then exit sub

	'帳票作成処理開始ﾒｯｾｰｼﾞ制御関数
	'call csClrRPTSTATUS()
	'帳票作成処理開始ﾒｯｾｰｼﾞ表示
	'call csSetRPTSTATUS()
	
	'企業CD
	aglngKigyoCd		= Session("wk_ComCD")
	'ｿｰﾄ順
	agintSort			= Request("rdoSort")
	'表示単位
	agintRuikei			= Request("rdoGokei")
	'対象年	
	agintYear			= Request("TaisyoYear")
	'対象月	
	agintMonth			= Request("TaisyoMonth")
		
	for apintIndex = 1 to 3
		Select Case apintIndex
		'月度ﾌﾗｸﾞ、年度ﾌﾗｸﾞ、週初日、週初曜日取得
		Case 1
			if (afGetKigyoMData = false) then
				call asErrorHTML()
				Exit Sub
			end if
		'日付ﾃﾞｰﾀｹﾞｯﾄ
		Case 2
			'対象期間
			if (afGetHiduke = false) then
				call asErrorHTML()
				Exit Sub
			end if
			'前年対象期間
			if (afGetHiduke_LastYear = false) then
				call asErrorHTML()
				Exit Sub
			end if
				
		'検索結果表示
		Case 3
			'「プレビュー」押下時	
			if (afOpenRpt = false) then
				call asErrorHTML()
				Exit Sub
			end if	
		End Select
	next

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
'*  更新履歴　: 2001/10/04 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apstrDay				'WK
	Dim apstrHikaku				'累計対象日FROM
	Dim apintCount				'対象日FROM～TOの間
	Dim apintDate				'日
	Dim apstrSql
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
	Dim apstrDateF
	Dim apstrDateT
	Dim apintF	
	Dim apintT	

	afGetHiduke = false
	
	apstrHikaku = agintYear & "/" & agintMonth
'	call csChangeGetudo(apstrHikaku,agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg,apstrDateF,apstrDateT)
	call csGetGetudoDate(apstrHikaku,agstrKessanD,agintGetudoFlg,apstrDateF,apstrDateT)
		
	'対象日FROM
	agstrDateF = left(apstrDateF,4) & "/" & mid(apstrDateF,6,2) & "/" & right("00" & apstrDateF,2)
	'対象日TO
	agstrDateT = left(apstrDateT,4) & "/" & mid(apstrDateT,6,2) & "/" & right("00" & apstrDateT,2)

	'ﾍｯﾀﾞ
	agstrHeader = "対象月： " & _
	              agintYear & "年" & agintMonth & "月度" & _
			      "　　" & _
			      left(apstrDateF,4) & "年" & mid(apstrDateF,6,2) & "月" & right("00" & apstrDateF,2) & "日" & _
				  " ～ " & _
				  left(apstrDateT,4) & "年" & mid(apstrDateT,6,2) & "月" & right(apstrDateT,2) & "日"

	afGetHiduke = true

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
'*  更新履歴　: 2001/10/22 Ver 001 版数を001とする  by 中本
'************************************************************************
	dim apintSyoYobi			'初曜日
	dim apintSyuSyonichi		'初日
	dim apintIdx 				'ﾙｰﾌﾟｶｳﾝﾀ
	Dim apintLastYear			'前年（年4桁）
	Dim apstrY
	Dim apstrM
	Dim apstrD
	dim aplngSyuFromNum			'比較週の初日
	dim aplngSyuToNum			'比較週の最終日
	dim aplngTaisyoNum			'対象日Fromを数値化したもの
	Dim apSyusyonichi			'週初日
	Dim apintYear

	afGetHiduke_LastYear = false
	
	'対象年
	if clng(Datepart("yyyy",agstrDateF) & right("00" & Datepart("m",agstrDateF),2) & right("00" & Datepart("d",agstrDateF),2)) _
	  < clng(Datepart("yyyy",agstrDateF) & left(agstrSyu_Syonichi,2) & right(agstrSyu_Syonichi,2)) then	
		apintYear = left(agstrDateF,4) - 1
	else
		apintYear = left(agstrDateF,4)
	end if

	'----------------------------------------------------------------------------
	'翌年の第1週目の初日を取得 ※ｽﾄｱﾄﾞで使用
	'----------------------------------------------------------------------------
	apintSyoYobi = weekday(apintYear+1 & "/" & agstrSyu_Syonichi)

	'第1週の開始日を求める
	if cint(agintSyu_Yobi) = apintSyoYobi then	
		'週初曜日=週初日の曜日区分の場合、週初日が開始日に
		apstrY = apintYear+1
		apstrM = Left(agstrSyu_Syonichi,2)
		apstrD = Right(agstrSyu_Syonichi,2)
	else
		'<>の場合、週初曜日の日付を開始日に
		if cint(agintSyu_Yobi) < apintSyoYobi then	
			'週初曜日<週初日の曜日区分の場合
			apstrY = Datepart("yyyy",Dateadd("d",(apintSyoYobi-cint(agintSyu_Yobi))*-1,apintYear+1 & "/" & agstrSyu_Syonichi))
			apstrM = right("00" & Datepart("m",Dateadd("d",(apintSyoYobi-cint(agintSyu_Yobi))*-1,apintYear+1 & "/" & agstrSyu_Syonichi)),2)
			apstrD = right("00" & Datepart("d",Dateadd("d",(apintSyoYobi-cint(agintSyu_Yobi))*-1,apintYear+1 & "/" & agstrSyu_Syonichi)),2)
		else
			'週初曜日>週初日の曜日区分の場合
			apstrY = Datepart("yyyy",Dateadd("d",(apintSyoYobi+(7-cint(agintSyu_Yobi)))*-1,apintYear+1 & "/" & agstrSyu_Syonichi))
			apstrM = right("00" & Datepart("m",Dateadd("d",(apintSyoYobi+(7-cint(agintSyu_Yobi)))*-1,apintYear+1 & "/" & agstrSyu_Syonichi)),2)
			apstrD = right("00" & Datepart("d",Dateadd("d",(apintSyoYobi+(7-cint(agintSyu_Yobi)))*-1,apintYear+1 & "/" & agstrSyu_Syonichi)),2)
		end if			
	end if
	agstrSyuSyonichi_Cal = apstrY & "/" & apstrM & "/" & apstrD

	'----------------------------------------------------------------------------
	'第1週目の初日を取得
	'----------------------------------------------------------------------------
	apintSyoYobi = weekday(apintYear & "/" & agstrSyu_Syonichi)

	'第1週の開始日を求める
	if cint(agintSyu_Yobi) = apintSyoYobi then	
		'週初曜日=週初日の曜日区分の場合、週初日が開始日に
		apstrY = apintYear
		apstrM = Left(agstrSyu_Syonichi,2)
		apstrD = Right(agstrSyu_Syonichi,2)
	else
		'<>の場合、週初曜日の日付を開始日に
		if cint(agintSyu_Yobi) < apintSyoYobi then	
			'週初曜日<週初日の曜日区分の場合
			apstrY = Datepart("yyyy",Dateadd("d",(apintSyoYobi-cint(agintSyu_Yobi))*-1,apintYear & "/" & agstrSyu_Syonichi))
			apstrM = right("00" & Datepart("m",Dateadd("d",(apintSyoYobi-cint(agintSyu_Yobi))*-1,apintYear & "/" & agstrSyu_Syonichi)),2)
			apstrD = right("00" & Datepart("d",Dateadd("d",(apintSyoYobi-cint(agintSyu_Yobi))*-1,apintYear & "/" & agstrSyu_Syonichi)),2)
		else
			'週初曜日>週初日の曜日区分の場合
			apstrY = Datepart("yyyy",Dateadd("d",(apintSyoYobi+(7-cint(agintSyu_Yobi)))*-1,apintYear & "/" & agstrSyu_Syonichi))
			apstrM = right("00" & Datepart("m",Dateadd("d",(apintSyoYobi+(7-cint(agintSyu_Yobi)))*-1,apintYear & "/" & agstrSyu_Syonichi)),2)
			apstrD = right("00" & Datepart("d",Dateadd("d",(apintSyoYobi+(7-cint(agintSyu_Yobi)))*-1,apintYear & "/" & agstrSyu_Syonichi)),2)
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
	apintSyoYobi = weekday(apintLastYear & "/" & agstrSyu_Syonichi)

	'対象期間の開始日を求める
	if cint(agintSyu_Yobi) = apintSyoYobi then	
		'週初曜日=週初日の曜日区分の場合、週初日が開始日に
		apstrY = apintLastYear
		apstrM = Left(agstrSyu_Syonichi,2)
		apstrD = Right(agstrSyu_Syonichi,2)
	else
		'<>の場合、週初曜日の日付を開始日に
		if cint(agintSyu_Yobi) < apintSyoYobi then	
			'週初曜日<週初日の曜日区分の場合
			apstrY = Datepart("yyyy",Dateadd("d",(apintSyoYobi-cint(agintSyu_Yobi))*-1,apintLastYear & "/" & agstrSyu_Syonichi))
			apstrM = right("00" & Datepart("m",Dateadd("d",(apintSyoYobi-cint(agintSyu_Yobi))*-1,apintLastYear & "/" & agstrSyu_Syonichi)),2)
			apstrD = right("00" & Datepart("d",Dateadd("d",(apintSyoYobi-cint(agintSyu_Yobi))*-1,apintLastYear & "/" & agstrSyu_Syonichi)),2)
		else
			'週初曜日>週初日の曜日区分の場合
			apstrY = Datepart("yyyy",Dateadd("d",(apintSyoYobi+(7-cint(agintSyu_Yobi)))*-1,apintLastYear & "/" & agstrSyu_Syonichi))
			apstrM = right("00" & Datepart("m",Dateadd("d",(apintSyoYobi+(7-cint(agintSyu_Yobi)))*-1,apintLastYear & "/" & agstrSyu_Syonichi)),2)
			apstrD = right("00" & Datepart("d",Dateadd("d",(apintSyoYobi+(7-cint(agintSyu_Yobi)))*-1,apintLastYear & "/" & agstrSyu_Syonichi)),2)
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


'------2002/10/11 miyagi 近似日で算出するように変更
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
'------End

	afGetHiduke_LastYear = true

end Function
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
'*  更新履歴　: 2001/10/22 Ver 001 版数を001とする  by 中本
'************************************************************************
dim apstrSql				'検索SQL文
dim apstrSql_GK				'検索SQL文
Dim apintGoukeiFLG			'合計ﾌﾗｸﾞ
Dim apintErr				'ｴﾗｰｺｰﾄﾞ
Dim apobjCommand			'ｺﾏﾝﾄﾞ
Dim apstrTenpoData			'指定店舗を0編集してつなげたもの

Dim apstrSelTenpo			'指定店舗
Dim apstrSelTenpo_Array		'指定店舗
Dim apintIdx				'ﾙｰﾌﾟｶｳﾝﾀ
Dim apstrSysDate			'ｼｽﾃﾑ日付

	'作成日時ｾｯﾄ
	apstrSysDate = cfSetDatetime()

	'明細ｾｯﾄ
	apstrSelTenpo	= replace(Request("selTenpo")," ","")
	apstrSelTenpo_Array  = split(cstr(apstrSelTenpo),",",-1,1)

	agstrMeisaiTenpo = ""
	apintGoukeiFLG = 0
	if apstrSelTenpo="" then
		agstrMeisaiTenpo = right("0000" & Request("hidTenpoData"),4)	
	ELSE
		if apstrSelTenpo_Array(0) = "0" then
			agstrMeisaiTenpo = "NOSELECT"
			apintGoukeiFLG = 1	'合計ﾌﾗｸﾞｾｯﾄ
		else		
			for apintIdx = 0 to ubound(apstrSelTenpo_Array)
				agstrMeisaiTenpo = agstrMeisaiTenpo & right("0000" & apstrSelTenpo_Array(apintIdx),4)
			next
		end if	
	end if
	
	'------------------------------------------------------------------------	
	'該当ﾃﾞｰﾀをWKﾃｰﾌﾞﾙに登録
	'------------------------------------------------------------------------	
	if afMkWkTbl(apstrSysDate) = false then exit function	

	'------------------------------------------------------------------------	
	'WKﾃｰﾌﾞﾙより該当ﾃﾞｰﾀ取得
	'------------------------------------------------------------------------	
	'SQL文作成
	apstrSql = afMakeSql(0,apstrSysDate)	
	'DB接続
	call cfConnectDatabase
	'SQL実行
    objRS.Open apstrSql,objConn
    
    if objRS.eof or objRS.bof then	'該当データ無し
		objRs.close			  
		call cfCloseDatabase  '接続解除
		agintError = SQL_DATA_NONE
		exit function
	end if
	
	objRs.close

	'ﾃﾞｰﾀﾍﾞｰｽｸﾛｰｽﾞ
	call cfCloseDatabase
	
	if apintGoukeiFLG = 1 then	'全店舗指定のとき
		'SQL文作成
		apstrSql_GK = afMakeSql(apintGoukeiFLG,apstrSysDate)	
		apstrSql = apstrSql& apstrSql_GK
		'DB接続
		call cfConnectDatabase
		'SQL実行
		objRS.Open apstrSql,objConn
    
		if objRS.eof or objRS.bof then	'該当データ無し
			objRs.close			  
			call cfCloseDatabase  '接続解除
			agintError = SQL_DATA_NONE
			exit function
		end if
	
		objRs.close

		'ﾃﾞｰﾀﾍﾞｰｽｸﾛｰｽﾞ
		call cfCloseDatabase
	end if
	apstrSql = apstrSql & " ORDER BY 店舗CD asc, " 
	apstrSql = apstrSql & "売上日 asc" 
	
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
	rptServer.RecordTime		  = apstrSysDate
	rptServer.gar240_KigyoCD      = aglngKigyoCd
	rptServer.gar240_KigyoNM      = Session("wk_ComName")
	rptServer.gar240_Taisyobi     = agstrHeader
	rptServer.SQL                 = apstrSql
	'rptServer.gar240_SQL_GK		  = apstrSql_GK
	
	'レポートを作成します。
	bRunSuccess = rptServer.RunReport()

	fName = rptServer.FileName
				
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
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: apintError(IN):SQL_DATA_NONE･･･ﾃﾞｰﾀ無し・SQL_NG･･･ﾃﾞｰﾀﾍﾞｰｽｴﾗｰ
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/11 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apstrMsg  'エラーメッセージ
	'エラー分別
	select case agintError
		case SQL_DATA_NONE
			apstrMsg = "検索データはありませんでした"
		case SQL_NG
			apstrMsg = "処理がタイムアウトになりました。<br>時間をおいて再度実行してください"
		case SQL_DATA_DEL
			apstrMsg = "ユーザによりデータが削除されています<br>検索をやり直してください"
		case ELSE
			apstrMsg = "WKテーブルの作成に失敗しました"
	end select
	
	'HTML作成
%>
	<!--<body onload="setTimeout('csClrRPTSTATUS()',3000)">-->
	<BODY>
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
Function afMakeSql(apGKFlg,apstrSysDate)
'************************************************************************
'*  関数名　　: Function afMakeSql(apGKFlg)
'*  版数　　　: 001
'*  機能概要　: SQL作成
'*  引数　　　: 無し

'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/24 Ver 001 版数を001とする  by 中本
'************************************************************************
Dim apstrSql	'検索SQL文

	if apGKFlg = 0 then
		'通常時のSQL
		apstrSql = "Select 店舗CD,店舗名称,週CD,週番号,売上日,曜日区分,天候" & _ 
				   ",予算金額" & _
				   ",実績客数,実績金額" & _
				   ",前年実績金額,予算社員労働時間,予算PA労働時間,予算日計 " & _
				   ",実績社員労働時間,実績PA労働時間,実績日計 " & _
				   ",仕入金額 " & _
				   "FROM WA_店舗別日次予実表 " & _
				   "WHERE " & _
				   "SESSIONID = '" & SESSION.SessionID & "' " & _
				   "and 作成日時 = '" & apstrSysDate & "' " & _
				   "and 企業CD = " & aglngKigyoCd 

		
	else
		'総合計時のSQL
		'---Ins Hayashida(1,'1') 2001/11/29 ･･･桁数をあわせるため
		apstrSql = " union Select 99999 as 店舗CD,'総 合 計' as 店舗名称,週CD,週番号,売上日,曜日区分,0 as 天候" _
					& ",sum(予算金額) as 予算金額" _
					& ",sum(実績客数) as 実績客数,sum(実績金額) as 実績金額" _
					& ",sum(前年実績金額) as 前年実績金額 " _
					& ",sum(予算社員労働時間) as 予算社員労働時間 " _
					& ",sum(予算PA労働時間) as 予算PA労働時間 " _
					& ",sum(予算日計) as 予算日計 " _
					& ",sum(実績社員労働時間) as 実績社員労働時間 " _
					& ",sum(実績PA労働時間) as 実績PA労働時間 " _
					& ",sum(実績日計) as 実績日計 " _
				    & ",sum(仕入金額) as 仕入金額 " _
					& "FROM WA_店舗別日次予実表 " _
					& "WHERE " _
					& "SESSIONID = '" & SESSION.SessionID & "' " _
					& "and 作成日時 = '" & apstrSysDate & "' " _
					& "and 企業CD = " & aglngKigyoCd 
		apstrSql = apstrSql & " GROUP BY 売上日,曜日区分,週CD,週番号 " 
	end if

	afMakeSql = apstrSql

end function
%>

<%
function afMkWkTbl(apstrSysDate)
'************************************************************************
'*  関数名　　: function afMkWkTbl() 
'*  版数　　　: 001
'*  機能概要　: WKﾃｰﾌﾞﾙ作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/22 Ver 001 版数を001とする  by 中本
'************************************************************************
dim apstrSql				'検索SQL文
dim apstrSql_GK				'検索SQL文
Dim apintErr				'ｴﾗｰｺｰﾄﾞ
Dim apobjCommand			'ｺﾏﾝﾄﾞ
Dim apstrTenpoData			'指定店舗を0編集してつなげたもの

Dim apstrSelTenpo			'指定店舗
Dim apstrSelTenpo_Array		'指定店舗
Dim apintIdx				'ﾙｰﾌﾟｶｳﾝﾀ

	afMkWkTbl = false

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next

	'DB接続
	call cfConnectDatabase

	'ｵﾌﾞｼﾞｪｸﾄ生成
	Set apobjCommand = Server.CreateObject ("ADODB.Command")
	
	'PA_ABCD分析
	With apobjCommand
		'ｺﾈｸﾄ
		Set .ActiveConnection = objConn
		'TimeOut時間の設定
		.CommandTimeout = SQL_TIMEOUT
		'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
		.CommandType = 4
		'ｽﾄｱﾄﾞ名設定	
		.CommandText = "PA_店舗別日次予実表"
		'ﾊﾟﾗﾒｰﾀ設定
		.Parameters.Append .CreateParameter("Return_Value",3,4)								'戻り値
		.Parameters.Append .CreateParameter("KigyoCd",3,1,,aglngKigyoCd)					'企業CD
		.Parameters.Append .CreateParameter("vcrTaisyobi_From",200,1,10,agstrDateF)			'対象日From
		.Parameters.Append .CreateParameter("vcrTaisyobi_To",200,1,10,agstrDateT)			'対象日To
		.Parameters.Append .CreateParameter("vcrTaisyobiZen_From",200,1,10,agstrDateF_Zen)	'対象日From
		.Parameters.Append .CreateParameter("vcrTaisyobiZen_To",200,1,10,agstrDateT_Zen)	'対象日To
		.Parameters.Append .CreateParameter("vcrSyuCd",200,1,2,agstrSyuCd)					'週CD
		.Parameters.Append .CreateParameter("vcrSyuSyonichi",200,1,10,agstrSyuSyonichi_Cal)	'週初日（暦上）
		.Parameters.Append .CreateParameter("numSyuYobi",3,1,,agintSyu_Yobi)				'週初曜日
		.Parameters.Append .CreateParameter("TenpoCdData",200,1,800,agstrMeisaiTenpo)		'店舗ﾃﾞｰﾀ
		.Parameters.Append .CreateParameter("SessionID",200,1,20,SESSION.SessionID)			'ｾｯｼｮﾝID
		.Parameters.Append .CreateParameter("SakuseiYMD",200,1,19,apstrSysDate)				'作成日時

		'実行
		.Execute

	End With
		
	'ｴﾗｰｺｰﾄﾞｾｯﾄ
	apintErr = apobjCommand.Parameters("Return_Value").value
	
	'ﾃﾞｰﾀﾍﾞｰｽｸﾛｰｽﾞ
	call cfCloseDatabase

	if apintErr=0 and apintErr<>"" then
		agintError = 0
	else
		if apintErr="" then
			agintError = 99
		else
			agintError = apintErr
		end if
		exit function
	end if
	
	afMkWkTbl = true
	
end function
%>	

<%
function afGetKigyoMData()
'************************************************************************
'*  関数名　　: function afGetKigyoMData() 
'*  版数　　　: 001
'*  機能概要　: 年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,週初日,週初曜日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/25 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apstrSql				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
    dim i
    
    afGetKigyoMData = false
	
	'決算月・決算日を抽出
	apstrSql = " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,週初日,週初曜日 FROM M_企業" & _
			   " WHERE 企業CD=" & aglngKigyoCd

	Select Case cfMkArraySearchData(apstrSql,apintKensu,apstrData,true)
	case SQL_NG
	'ｴﾗｰ
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 1
		exit function
	case SQL_SUCCESS
	end select
		
	agstrKessanM = right("00" & apstrData(0,0),2)	'決算月
	agstrKessanD = right("00" & apstrData(1,0),2)	'決算日
	agintNendoFlg = apstrData(2,0)					'年度ﾌﾗｸﾞ
	agintGetudoFlg = apstrData(3,0)					'月度ﾌﾗｸﾞ
	agstrSyu_Syonichi = apstrData(4,0)				'週初日
	agintSyu_Yobi = apstrData(5,0)					'週初曜日
	
    afGetKigyoMData = true

End function
%>
<%
function afGetTenpo(pTempcd)
'************************************************************************
'*  関数名　　: function afGetTenpo(pTempcd) 
'*  版数　　　: 001
'*  機能概要　: 選択店舗ﾃﾞｰﾀ取得
'*  引数　　　: pTempcd:選択店舗cd
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/07 Ver 001 版数を001とする  by にしむら
'************************************************************************
Dim apstrSql		'SQL文

	afGetTenpo = false

	apstrSql = "SELECT 店舗名称 FROM M_店舗" & _
			   " WHERE 店舗CD=" & pTempcd & " and 企業CD = " & aglngKigyoCd 
 
	Select Case cfGetSearchData(apstrSql,agstrGrfTitle,true)
	case SQL_NG
	'ｴﾗｰ
		call asErrorHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		call asErrorHTML(SQL_DATA_NONE)
		exit function
	case SQL_SUCCESS
	end select
	
	afGetTenpo = true

End function
%>

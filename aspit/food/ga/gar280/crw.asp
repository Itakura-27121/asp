<%@ Language=VBScript %>
<% option explicit%>
<%
Response.Buffer = TRUE 

Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
%>

<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#include FILE="../../common/CfxIE.inc"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->	<% 'ステータス表示ファイル %>
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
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
Dim apstrHikaku				'累計対象日FROM
Dim apstrDateF
Dim apstrDateT

Dim apFcOwnerKigyoCd		'ﾛｸﾞｲﾝ企業CD(FCｵｰﾅｰ企業)
Dim apstrSessionID			'SESSIONID
Dim apstrSystemDate			'システム日付(帳票作成日付)
Dim apstrSelKigyoCd			'選択企業コード
Dim apstrSelKigyoNm			'選択企業名称
Dim apstrTenpoData			'店舗選択ﾃﾞｰﾀ
Dim apstrAllTenpoData		'全店舗ﾃﾞｰﾀ

Dim apintKintaiKbn			'勤怠予定区分(0:勤怠ｱｯﾌﾟﾛｰﾄﾞ,1:ｼﾌﾄ)

Dim apstrKessanD			'決算日
Dim apstrKessanM			'決算月
Dim apintNendoFlg			'年度ﾌﾗｸﾞ
Dim apintGetudoFlg			'月度ﾌﾗｸﾞ
Dim apstrSyu_Syonichi		'週初日
Dim apintSyu_Yobi			'週初曜日
Dim apstrTaisyo				'対象月開始

Dim apintWeekKbn			'週計区分
Dim apintZennenKbn          '前年実績(0;同日 1;同曜日)
DIm apintUriageKbn          '売上金額(0;総売上 1;純売上)
DIm apintPrintType          '帳票種類(0;日次予実表 1;年間・月次予実表)

Dim apintLen				'レングス
Dim apstrTenpo				'店舗ＣＤ格納領域
Dim apstrSQL				'ＳＱＬ

Dim apintGoukeiFLG			'合計ﾌﾗｸﾞ
Dim GoukeiFLG				'複数企業の決算日が異なるかの判断フラグ
Dim bkSelKigyoCd			'退避企業コード(複数企業の決算日が異なるかの判断用)
Dim bkDateF					'退避対象日FROM(複数企業の決算日が異なるかの判断用)
Dim agintKingakuKbn			'金額表示区分(0:本部 1:店舗)

Dim agstrSyuCd				'週CD

Dim agintDataFlg
Dim agintKeihi				'仕入実績に経費を含むかどうかのﾌﾗｸﾞ（0:含まない,1:含む）

'ループ処理用変数
Dim apstrKigyoCdLoop			'ﾙｰﾌﾟ処理内企業CD
Dim aparrKigyoCdLoopTbl			'企業CDﾙｰﾌﾟの配列

	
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
'*  更新履歴　: 2008/04/02 var 8.4.2 ID変更(gar520より移動) [同日]検索､[総売上]検索機能追加 by 大庭
'*  更新履歴　: 2010/02/10 Rev 10.2.10 企業・店舗取得共通化(閉店店舗含む)・SVF対応 by tamura
'*  更新履歴　: 2010/06/16 Rev 10.6.16 年間・月次予実表対応 by 樋野
'*  更新履歴　: 2010/08/26 Rev 10.8.26 金額表示区分追加 by 樋野
'************************************************************************
	Dim xIdx				'ﾙｰﾌﾟｶｳﾝﾀ
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_H()
	apcntStatus = 20
'☆☆☆　Satus表示　☆☆☆☆

	agintDataFlg=false
	
	apintWeekKbn = Request("rdoWeekKbn")
	apintZennenKbn = cint(Request("rdoZennen"))
	apintUriageKbn = cint(Request("rdoUriage"))
	apintPrintType = cint(Request("rdoPrintType"))	'帳票種類
	
	apFcOwnerKigyoCd = Session("Wk_ComCd")			'FCジー
	apstrSessionID   = session.SessionID			'SESSIONID	
	apstrSystemDate  = cfSetDatetime()				'システム日付
	apstrSelKigyoCd	 = Request("selKigyoList")		'企業CD

	aglngKigyoCd		= Session("wk_ComCD")		'企業CD
	agintYear			= Request("TaisyoYear")		'対象年
	agintMonth			= Request("TaisyoMonth")	'対象月

	agintKeihi		= Request("rdoKeihi")		
	
		'金額表示
	If CStr(Request("hidKingakuKbn")) = "1" Then
		agintKingakuKbn = 1
	Else
		agintKingakuKbn = 0
	End If
	
	apstrTenpoData   = Request("selTenpoList")		'選択店舗
	'店舗選択無しの場合、全店舗分のCSV文字列を取得する
	If InStr(apstrTenpoData, "NOSELECT") <> 0 Then
		If Not cfGetTenpoCSV(apFcOwnerKigyoCd, Session("LogonId"), 0, Right(Session("PROCID"),1), apstrAllTenpoData, True, True, "", false) Then
			Call csOutputLogTxt(err.number, "asMain(crw.asp):店舗CSV取得ｴﾗｰ", "Error", Session("PROCID"))
			Call asErrorHTML(SQL_NG)
			Exit sub
		End If
	End If
	
	'出力対象企業の設定
	call asSetOutputKigyo
	
	'操作監視履歴(検索開始)
	if PG_KANSHI="ON" then
		call cfSrchWriteLog(false,apstrSystemDate)
	end if
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'取得した企業分繰り返す
	for xIdx=0 to ubound(aparrKigyoCdLoopTbl)
	
		'ループ中の企業CDセット
		apstrKigyoCdLoop = aparrKigyoCdLoopTbl(xIdx)
	
		'企業マスタ設定取得
		If (afGetKigyoMData = False) Then
			Exit Sub
		End If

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

		'日次予実表
		if apintPrintType = 0 then
			'企業毎の店舗稼動データの抽出
			if Not(afGetTenpoData()) then
				Exit Sub
			end if
		'年間・月次予実表
		else
			'企業毎の店舗稼動データの抽出
			if Not(afGetTenpoData2()) then
				Exit Sub
			end if
		end if
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

		'全企業の決算日の比較：異なれば総合計は出さない
		if ubound(aparrKigyoCdLoopTbl) > 1 then	'2企業以上の場合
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
		if instr(apstrTenpoData,"NOSELECT") <> 0 then
			'複数企業での決算日が異なるか
			if GoukeiFLG = 1 then	'異なる
				apintGoukeiFLG = 0
			else					'同一
				apintGoukeiFLG = 1
			end if
		else
			apintGoukeiFLG = 0
		end if
		
		'累計・週計・月計・比率作成処理
		if afSumDataInsert = false then
			Exit Sub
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
Function afGetKigyoMData()
'************************************************************************
'*  関数名　　: function afGetKigyoMData() 
'*  版数　　　: 001
'*  機能概要　: 企業マスタデータ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/10/25 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim xSql		'SQL文字列
	Dim xintKensu	'件数
	Dim xstrData()	'決算ﾃﾞｰﾀ
	
	afGetKigyoMData = False
	
	'決算月・決算日を抽出
	xSql = " SELECT M_企業.企業CD,決算日,決算月,月度ﾌﾗｸﾞ,年度ﾌﾗｸﾞ,企業略称, "
	xSql = xSql & " IsNull(勤怠予定出力区分,0),週初日,週初曜日 "
	xSql = xSql & " FROM M_企業"
    xSql = xSql & " LEFT JOIN M_企業修正"
    xSql = xSql & " ON M_企業.企業CD=M_企業修正.企業CD"
	xSql = xSql & " WHERE M_企業.企業CD = " & apstrKigyoCdLoop
	Select Case cfMkArraySearchData(xSql,xintKensu,xstrData,false)
		Case SQL_NG
			'ｴﾗｰ
			Call csOutputLogTxt(err.number,"afGetKigyoMData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
			call asErrorHTML(SQL_NG)
			Exit Function
		Case SQL_DATA_NONE
			'検索ﾃﾞｰﾀ無し
			call asErrorHTML(SQL_DATA_NONE)
			Exit Function
	End Select
	
	'取得データを変数に格納
	apstrSelKigyoCd = xstrData(0,0)		'企業CD
	apstrSelKigyoNm = xstrData(5,0)		'企業名称
	apstrKessanD = cint(xstrData(1,0))	'決算日
	apstrKessanM = cint(xstrData(2,0))	'決算月
	apintNendoFlg = cint(xstrData(4,0))	'年度ﾌﾗｸﾞ
	apintGetudoFlg = cint(xstrData(3,0))	'月度ﾌﾗｸﾞ
	apintKintaiKbn = cint(xstrData(6,0))	'勤怠予定出力区分(0:シフト,1:勤怠予定)
	apstrSyu_Syonichi = xstrData(7,0)	'週初日
	if cint(apintWeekKbn)=1 then
		apintSyu_Yobi = WeekDay(agintYear & "/" & agintMonth & "/01")
	else
		apintSyu_Yobi = cint(xstrData(8,0))	'週初曜日
	end if
	
	'正常終了
	afGetKigyoMData = True
	
End Function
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
'*  更新履歴　: 2008/04/02 var 8.4.2 [同日]検索､[総売上]検索機能追加 by 大庭
'*  更新履歴　: 2010/06/16 Rev 10.6.16 年間・月次予実表対応 by 樋野
'************************************************************************
'	Dim apstrHikaku				'累計対象日FROM
'	Dim apstrDateF
'	Dim apstrDateT
	Dim xSpan
	
	afGetHiduke = SQL_NG
	
	'日次予実表
	if apintPrintType = 0 then
		apstrHikaku = agintYear & "/" & agintMonth
		'月度開始日、月度終了日取得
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

		agstrDateT = Format(DateAdd("d",xSpan,WK_agstrDateT),"yyyy/mm/dd")

		'ﾍｯﾀﾞ
		agstrHeader = agintYear & "年" & agintMonth & "月度"
	'年間・月次予実表
	else
		'年度開始日、年度終了日取得
		call asChangeNendo(agintYear,apstrKessanM,apstrKessanD,apintNendoFlg,apintGetudoFlg,apstrDateF,apstrDateT)
		
		'対象日FROM
		WK_agstrDateF = left(apstrDateF,4) & "/" & mid(apstrDateF,6,2) & "/" & right("00" & apstrDateF,2)
		'対象日TO
		WK_agstrDateT = left(apstrDateT,4) & "/" & mid(apstrDateT,6,2) & "/" & right("00" & apstrDateT,2)	
			
		agstrDateF = Format(WK_agstrDateF,"yyyy/mm/dd")
		agstrDateT = Format(WK_agstrDateT,"yyyy/mm/dd")
	
		agstrHeader = agintYear & "年度" 
		
		apstrTaisyo = MID(WK_agstrDateF,6,2)
		
	end if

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
'*  更新履歴　: 2008/04/02 var 8.4.2 [同日]検索､[総売上]検索機能追加 by 大庭
'*  更新履歴　: 2010/06/16 Rev 10.6.16 年間・月次予実表対応 by 樋野
'************************************************************************
	Dim apintSyoYobi			'初曜日
	Dim apintSyuSyonichi		'初日
	Dim apintIdx 				'ﾙｰﾌﾟｶｳﾝﾀ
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
	if apintZennenKbn = 1 then
		'同曜日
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

		'近似日で算出
		if datediff("d",agstrDateF,dateadd("yyyy",1,agstrDateF_Zen)) >=  4 or _
		   datediff("d",agstrDateF,dateadd("yyyy",1,agstrDateF_Zen)) <= -4 then 
			if agstrDateF > agstrDateF_Zen then
				agstrDateF_Zen = dateadd("d",7,agstrDateF_Zen)
				agstrDateT_Zen = dateadd("d",7,agstrDateT_Zen)
			else
				agstrDateF_Zen = dateadd("d",-7,agstrDateF_Zen)
				agstrDateT_Zen = dateadd("d",-7,agstrDateT_Zen)
			end if
		end if
		
		
	else
		'同日（1年前の同日）
		agstrDateF_Zen = dateadd("yyyy",-1,agstrDateF)
		agstrDateT_Zen = dateadd("yyyy",-1,agstrDateT)
	
	end if

	'年間・月次予実表
	if apintPrintType = 1 then
		'同日（1年前の同日）
		agstrDateF_Zen = dateadd("yyyy",-1,agstrDateF)
		agstrDateT_Zen = dateadd("yyyy",-1,agstrDateT)	
	end if

	afGetHiduke_LastYear = SQL_SUCCESS
	

end Function
%>

<%
function afGetTenpoData()
'************************************************************************
'*  関数名　　: afGetTenpoData()
'*  版数　　　: 002
'*  機能概要　: 店舗データ取得
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2004/07/01 Ver 001 版数を001とする  by toho大森
'*　　　　　　　2010/08/26 Ver 002 金額表示区分追加 by 樋野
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
	Dim strUriage               '純売上 or 総売上
	Dim apintIdx 				'ﾙｰﾌﾟｶｳﾝﾀ

	Dim strUriDate  		 	'売上日
	Dim strUriDate_Zen  	 	'前年売上日
	Dim vcrSyuSyonichi_Next		'対象期間の翌年の週初日（暦上）
	Dim strSyuCd_WK 			'週CD
	Dim lngYobiKbn 				'曜日区分
	Dim lngDayCnt 				'対象期間が何日あるか
	Dim lngSyuCnt
	Dim lngSyuCntIdx
	
	'帳票表示設定用-sta
	Dim xstrJoinSql				
	Dim xstrItemKigyoCD_L
	Dim xstrItemKigyoNM_L
	Dim xstrItemKigyoCD_R
	Dim xstrItemKigyoDisp_R
	Dim xstrItemTenpoNM
	'帳票表示設定用-end

	afGetTenpoData = false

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

	'店舗条件設定
	If Session("PROCID") <> "GAR280" Then
		agWhere = agWhere & " AND CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, A_日別売上F.企業CD) ,8) + Right('000' + CONVERT(VARCHAR, A_日別売上F.店舗CD), 4)) IN ("
		agWhereZEN = agWhereZEN & " AND CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, A_日別売上F.企業CD) ,8) + Right('000' + CONVERT(VARCHAR, A_日別売上F.店舗CD), 4)) IN ("
		agWhereYOS = agWhereYOS & " AND CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, A_日別売上予算F.企業CD) ,8) + Right('000' + CONVERT(VARCHAR, A_日別売上予算F.店舗CD), 4)) IN ("
		IF apintKintaiKbn = 1 then
		    agWhereJIN = agWhereJIN & " AND CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, E_人員配置F.企業CD) ,8) + Right('000' + CONVERT(VARCHAR, E_人員配置F.店舗CD), 4)) IN ("
		ELSE
		    agWhereJIN = agWhereJIN & " AND CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, B_勤怠予定ﾃﾞｰﾀ.企業CD) ,8) + Right('000' + CONVERT(VARCHAR, B_勤怠予定ﾃﾞｰﾀ.店舗CD), 4)) IN ("
		end if
		agWhereSIR = agWhereSIR & " AND CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, S_仕入伝票HF.企業CD) ,8) + Right('000' + CONVERT(VARCHAR, S_仕入伝票HF.店舗CD), 4)) IN ("
		agWhereJIT = agWhereJIT & " AND CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, B_日別実働時間F.企業CD) ,8) + Right('000' + CONVERT(VARCHAR, B_日別実働時間F.店舗CD), 4)) IN ("
	
	else	
		agWhere = agWhere & " AND A_日別売上F.店舗CD IN ("
		agWhereZEN = agWhereZEN & " AND A_日別売上F.店舗CD IN ("
		agWhereYOS = agWhereYOS & " AND A_日別売上予算F.店舗CD IN ("
		IF apintKintaiKbn = 1 then
		    agWhereJIN = agWhereJIN & " AND E_人員配置F.店舗CD IN ("
		ELSE
		    agWhereJIN = agWhereJIN & " AND B_勤怠予定ﾃﾞｰﾀ.店舗CD IN ("
		end if
		agWhereSIR = agWhereSIR & " AND S_仕入伝票HF.店舗CD IN ("
		agWhereJIT = agWhereJIT & " AND B_日別実働時間F.店舗CD IN ("
		
	end if
	
	if instr(apstrTenpoData,"NOSELECT") <> 0 then
	'店舗選択なし
		if Request("selKigyoList") = "" or Request("selKigyoList") = 0 then
		'企業選択なし
			agWhere    = agWhere & apstrAllTenpoData & ") "
			agWhereZEN = agWhereZEN & apstrAllTenpoData & ") "
			agWhereYOS = agWhereYOS & apstrAllTenpoData & ") "
			agWhereJIN = agWhereJIN & apstrAllTenpoData & ") "
			agWhereSIR = agWhereSIR & apstrAllTenpoData & ") "
			agWhereJIT = agWhereJIT & apstrAllTenpoData & ") "
		else
		'企業選択あり
			Dim xKigyoTenpoTbl
			Dim xTenpo
			Dim xIndex
			xKigyoTenpoTbl = split(replace(apstrAllTenpoData,"'",""),",")
			for xIndex = 0 to ubound(xKigyoTenpoTbl)
				if clng(apstrKigyoCdLoop) = clng(left(Trim(xKigyoTenpoTbl(xIndex)),8)) then
					if xTenpo = "" then
						xTenpo = "'" & xKigyoTenpoTbl(xIndex)
					else
						xTenpo = xTenpo & "','" & xKigyoTenpoTbl(xIndex)
					end if
				end if
			next
			xTenpo = xTenpo & "'"
			
			agWhere    = agWhere & xTenpo & ") "
			agWhereZEN = agWhereZEN & xTenpo & ") "
			agWhereYOS = agWhereYOS & xTenpo & ") "
			agWhereJIN = agWhereJIN & xTenpo & ") "
			agWhereSIR = agWhereSIR & xTenpo & ") "
			agWhereJIT = agWhereJIT & xTenpo & ") "
		end if
	else
		agWhere    = agWhere & apstrTenpoData & ") "
		agWhereZEN = agWhereZEN & apstrTenpoData & ") "
		agWhereYOS = agWhereYOS & apstrTenpoData & ") "
		agWhereJIN = agWhereJIN & apstrTenpoData & ") "
		agWhereSIR = agWhereSIR & apstrTenpoData & ") "
		agWhereJIT = agWhereJIT & apstrTenpoData & ") "
	end if
		
	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(Trim(CStr(Session("wk_ComCD"))), Trim(CStr(Session("wk_BrcCD"))), Trim(CStr(Session("wk_ComType"))), "WK_TBL", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
		Call csOutputLogTxt(err.number, "afGetTenpoData(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",Session("PROCID"))
		call asErrorHTML(SQL_NG)
		Exit Function
	End If

	'------------------------------------------------------
	' ワークテーブルの基盤データ(該当店舗の指定年月日数分)作成
	'------------------------------------------------------
	Dim xIdx				'ﾙｰﾌﾟｶｳﾝﾀ
	Dim xTaisyoTen()
	Dim xResult				'検索結果
	Dim xCnt				'検索結果件数

	agSQL = ""
	agSQL = agSQL & "SELECT WK_TBL.企業CD,WK_TBL.店舗CD"
	agSQL = agSQL & "     , " & xstrItemTenpoNM   & " AS 店舗名称"
	agSQL = agSQL & "     , " & xstrItemKigyoCD_L & " AS 企業CDL"
	agSQL = agSQL & "     , " & xstrItemKigyoNM_L & " AS 企業名称L"
	agSQL = agSQL & "     , " & xstrItemKigyoDisp_R & " AS 企業名称R"
	agSQL = agSQL & " FROM "
	agSQL = agSQL & " (SELECT u.企業CD,u.店舗CD FROM "

	agSQL = agSQL & "(SELECT a.企業CD,a.店舗CD FROM "
	agSQL = agSQL & " (SELECT A_日別売上F.企業CD,A_日別売上F.店舗CD AS 店舗CD "
	agSQL = agSQL & "  FROM A_日別売上F AS A_日別売上F "
	agSQL = agSQL & agWhere
	agSQL = agSQL & " UNION " 
	agSQL = agSQL & "  SELECT A_日別売上予算F.企業CD,A_日別売上予算F.店舗CD "
	agSQL = agSQL & "  FROM A_日別売上予算F AS A_日別売上予算F "
	agSQL = agSQL & agWhereYOS
	agSQL = agSQL & " ) AS a "
	agSQL = agSQL & " GROUP BY a.企業CD,a.店舗CD "

	agSQL = agSQL & "UNION "

	agSQL = agSQL & " SELECT A_日別売上F.企業CD,A_日別売上F.店舗CD "
	agSQL = agSQL & " FROM A_日別売上F AS A_日別売上F "
	agSQL = agSQL & agWhereZEN & ") AS u "

	agSQL = agSQL & "GROUP BY u.企業CD,u.店舗CD "
	agSQL = agSQL & ") WK_TBL "
	agSQL = agSQL & xstrJoinSql
	agSQL = agSQL & " ORDER BY WK_TBL.企業CD,WK_TBL.店舗CD "

	xResult = cfMkArraySearchData(agSQL,xCnt,xTaisyoTen,false)		
	select case xResult
	case SQL_DATA_NONE,SQL_DATA_DEL		'データ無し処理
		afGetTenpoData = true
		exit function
	case SQL_NG							'DBエラー時処理
		call csOutputLogTxt(err.number, "afGetTenpoData(crw.asp):" & err.Description & "【SQL】" & agSQL, "Error",Session("PROCID"))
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
			'前年売上日
			if apintZennenKbn = 1 then
				'同曜日･･･１日ずつ増やす
				strUriDate_Zen = DATEADD("d",intIdx,agstrDateF_Zen)
			else
				'同日･･･当年の日付のちょうど1年前
				strUriDate_Zen = dateadd("yyyy",-1,strUriDate)
			end if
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

			agSQL = "INSERT INTO SVA_店舗別日次予実表( "
			agSQL = agSQL & "SESSIONID,作成日時,企業CD,店舗CD,店舗名称,企業CDL,企業名称L, "
			agSQL = agSQL & "企業名称R,週計ﾌﾗｸﾞ,月計ﾌﾗｸﾞ,"
			agSQL = agSQL & "売上日,表示日付,週CD,週番号,曜日,天候,予算金額,実績金額, "
			agSQL = agSQL & "前年売上日,前年実績金額,予算社員労働時間,予算PA労働時間, "
			agSQL = agSQL & "実績社員労働時間,実績PA労働時間, "
			agSQL = agSQL & "仕入金額,実績客数,対象日,開始日,終了日) "
		    agSQL = agSQL & "VALUES( "
			agSQL = agSQL & "'" & apstrSessionID  & "',"
			agSQL = agSQL & "'" & apstrSystemDate & "'"
			agSQL = agSQL & "     ,  " & xTaisyoTen(0, xIdx)
			agSQL = agSQL & "     ,  " & xTaisyoTen(1, xIdx)
			agSQL = agSQL & "     , '" & xTaisyoTen(2, xIdx) & "'"
			If (xTaisyoTen(3, xIdx) <> "") Then
				agSQL = agSQL & "     ,  " & xTaisyoTen(3, xIdx)
				agSQL = agSQL & "     , '" & xTaisyoTen(4, xIdx) & "'"
			Else
				agSQL = agSQL & "     , NULL"
				agSQL = agSQL & "     , NULL"
			End If
			If (xTaisyoTen(5, xIdx) <> "") Then
				agSQL = agSQL & "     ,  '" & xTaisyoTen(5, xIdx) & "'"
			Else
				agSQL = agSQL & "     , NULL"
			End If
			agSQL = agSQL & ",0,0,"		'週計ﾌﾗｸﾞ,月計ﾌﾗｸﾞ
			agSQL = agSQL & "'" & strUriDate & "',"
			agSQL = agSQL & "'" & right(strUriDate,2) & "',"
			agSQL = agSQL & ""  & strSyuCd_WK & ","
			agSQL = agSQL & ""  & lngSyuCnt & ","
			agSQL = agSQL & ""  & lngYobiKbn & ","
			agSQL = agSQL & "0,0,0,"
			agSQL = agSQL & "'"  & right(strUriDate_Zen,5) & "',"
			agSQL = agSQL & "0,0,0,0,0,0,0, "
			agSQL = agSQL & "'" & agstrHeader & "　" & format(WK_agstrDateF,"YYYY年MM月DD日") & " ～ " & format(WK_agstrDateT,"YYYY年MM月DD日") & "', "	'対象日：9999年99月度 9999年99月99日 ～ 9999年99月99日
			agSQL = agSQL & "'" & WK_agstrDateF & "','" & WK_agstrDateT & "'"
			agSQL = agSQL & ")"

			if cfExecSql(agSQL) = false then 
				call csOutputLogTxt(err.number, "afGetTenpoData(crw.asp):" & err.Description & "【SQL】" & agSQL, "Error",Session("PROCID"))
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

	if apintUriageKbn = 0 then
		strUriage = "純売上"
	else
		strUriage = "総売上"
	end if


	'------------------------------------------------------------------------
	' ワークテーブルの基盤データ(該当店舗の指定年月日数分)に予実データをUPDATE
	'------------------------------------------------------------------------
	agSQL = "UPDATE SVA_店舗別日次予実表 "
	agSQL = agSQL & "SET 天候 = YOJ.天候, "
	agSQL = agSQL & "    予算金額 = YOJ.予算金額, "
	agSQL = agSQL & "    実績客数 = YOJ.実績客数, "
	agSQL = agSQL & "    実績金額 = YOJ.実績金額 "

	agSQL = agSQL & "FROM SVA_店舗別日次予実表 AS WA INNER JOIN ("
	agSQL = agSQL & "SELECT a.企業CD,a.店舗CD,M_店舗.店舗名称,a.売上日,"
	agSQL = agSQL & " CASE WHEN A_日別売上F.天候 IS NULL THEN 0 ELSE A_日別売上F.天候 END AS 天候, "
	agSQL = agSQL & " SUM(a.予算金額) AS 予算金額, "
	agSQL = agSQL & " SUM(a.実績客数) AS 実績客数,SUM(a.実績金額) AS 実績金額 "
	agSQL = agSQL & "FROM "
	agSQL = agSQL & " (SELECT A_日別売上F.企業CD,A_日別売上F.店舗CD AS 店舗CD, "
	agSQL = agSQL & "   A_日別売上F.売上日,0 AS 予算金額,A_日別売上F.客数 AS 実績客数, "
	agSQL = agSQL & "   A_日別売上F." & strUriage & " AS 実績金額 "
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
		call csOutputLogTxt(err.number, "afGetTenpoData(crw.asp):" & err.Description & "【SQL】" & agSQL, "Error",Session("PROCID"))
		call asErrorHTML(SQL_NG)
		exit function
	end if

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'------------------------------------------------------------------------
	' ワークテーブルの基盤データ(該当店舗の指定年月日数分)に前年データをUPDATE
	'------------------------------------------------------------------------
	agSQL = "UPDATE SVA_店舗別日次予実表 "
	agSQL = agSQL & "SET 前年実績金額 = ZEN.前年実績金額 "

	agSQL = agSQL & "FROM SVA_店舗別日次予実表 AS WA INNER JOIN ("
	agSQL = agSQL & "SELECT A_日別売上F.企業CD,A_日別売上F.店舗CD,M_店舗.店舗名称, "
	agSQL = agSQL & "RIGHT(A_日別売上F.週CD,2) AS 週CD,A_日別売上F.曜日区分, "
	agSQL = agSQL & "A_日別売上F.売上日,A_日別売上F." & strUriage & " AS 前年実績金額 "
	agSQL = agSQL & "FROM A_日別売上F "
	agSQL = agSQL & "INNER JOIN M_店舗 ON "
	agSQL = agSQL & "A_日別売上F.企業CD = M_店舗.企業CD AND "
	agSQL = agSQL & "A_日別売上F.店舗CD = M_店舗.店舗CD "
	agSQL = agSQL & agWhereZEN  
	agSQL = agSQL & ") AS ZEN ON "
	agSQL = agSQL & "WA.企業CD = ZEN.企業CD AND "
	agSQL = agSQL & "WA.店舗CD = ZEN.店舗CD AND "
	if apintZennenKbn = 1 then
		agSQL = agSQL & "WA.曜日 = ZEN.曜日区分 AND "
	end if
	agSQL = agSQL & "WA.前年売上日 = right(ZEN.売上日,5) "

	agSQL = agSQL & "WHERE WA.SESSIONID ='" & apstrSessionID & "' "
	agSQL = agSQL & "AND WA.作成日時 ='" & apstrSystemDate & "' "
	agSQL = agSQL & "AND WA.企業CD =" & apstrSelKigyoCd & " "

	if cfExecSql(agSQL) = false then 
		call csOutputLogTxt(err.number, "afGetTenpoData(crw.asp):" & err.Description & "【SQL】" & agSQL, "Error",Session("PROCID"))
		call asErrorHTML(SQL_NG)
		exit function
	end if

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'------------------------------------------------------------------------
	' ワークテーブルの基盤データ(該当店舗の指定年月日数分)に人員データをUPDATE
	'------------------------------------------------------------------------
	agSQL = "UPDATE SVA_店舗別日次予実表 "
	agSQL = agSQL & "SET 予算社員労働時間 = JIN.社員労働時間, "
	agSQL = agSQL & "    予算PA労働時間 = JIN.PA労働時間, "
	agSQL = agSQL & "    予算労働時間日計 = JIN.日計 "

	agSQL = agSQL & "FROM SVA_店舗別日次予実表 AS WA INNER JOIN ("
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
		call csOutputLogTxt(err.number, "afGetTenpoData(crw.asp):" & err.Description & "【SQL】" & agSQL, "Error",Session("PROCID"))
		call asErrorHTML(SQL_NG)
		exit function
	end if

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'------------------------------------------------------------------------
	' ワークテーブルの基盤データ(該当店舗の指定年月日数分)に実働データをUPDATE
	'------------------------------------------------------------------------
	agSQL = "UPDATE SVA_店舗別日次予実表 "
	agSQL = agSQL & "SET 実績社員労働時間 = JIT.社員労働時間, "
	agSQL = agSQL & "    実績PA労働時間 = JIT.PA労働時間, "
	agSQL = agSQL & "    実績労働時間日計 = JIT.日計 "

	agSQL = agSQL & "FROM SVA_店舗別日次予実表 AS WA INNER JOIN ("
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
		call csOutputLogTxt(err.number, "afGetTenpoData(crw.asp):" & err.Description & "【SQL】" & agSQL, "Error",Session("PROCID"))
		call asErrorHTML(SQL_NG)
		exit function
	end if

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'------------------------------------------------------------------------
	' ワークテーブルの基盤データ(該当店舗の指定年月日数分)に仕入データをUPDATE
	'------------------------------------------------------------------------
	agSQL = "UPDATE SVA_店舗別日次予実表 "
	agSQL = agSQL & "SET 仕入金額 = SIR.店舗伝票合計金額 "

	agSQL = agSQL & "FROM SVA_店舗別日次予実表 AS WA INNER JOIN ("
	agSQL = agSQL & "SELECT S_仕入伝票HF.企業CD,S_仕入伝票HF.店舗CD, "
	agSQL = agSQL & " S_仕入伝票HF.精算仕入日, " 
	If agintKingakuKbn = 0 Then	'本部金額表示
		agSQL = agSQL & " SUM(CASE WHEN S_仕入伝票HF.伝票区分 = 1 THEN -1*S_仕入伝票HF.伝票合計金額 ELSE "
		agSQL = agSQL & "     S_仕入伝票HF.伝票合計金額 END) AS 店舗伝票合計金額 "
	Else						'店舗金額表示
		agSQL = agSQL & " SUM(CASE WHEN S_仕入伝票HF.伝票区分 = 1 THEN -1*S_仕入伝票HF.店舗伝票合計金額 ELSE "
		agSQL = agSQL & "     S_仕入伝票HF.店舗伝票合計金額 END) AS 店舗伝票合計金額 "
	End If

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
		call csOutputLogTxt(err.number, "afGetTenpoData(crw.asp):" & err.Description & "【SQL】" & agSQL, "Error",Session("PROCID"))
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
function afGetTenpoData2()
'************************************************************************
'*  関数名　　: afGetTenpoData2()
'*  版数　　　: 002
'*  機能概要　: 店舗データ取得(年間・月次予実表)
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2010/06/17 Ver 001 版数を001とする  by 樋野
'*　　　　　　　2010/08/26 Ver 002 金額表示区分追加 by 樋野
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
	Dim strUriage               '純売上 or 総売上
	Dim apintIdx 				'ﾙｰﾌﾟｶｳﾝﾀ

	Dim strUriDate  		 	'売上日
	Dim strUriDate_Zen  	 	'前年売上日
	Dim vcrSyuSyonichi_Next		'対象期間の翌年の週初日（暦上）
	Dim strSyuCd_WK 			'週CD
	Dim lngYobiKbn 				'曜日区分
	Dim lngMonthCnt 			'対象期間が何月あるか
	Dim lngSyuCnt
	Dim lngSyuCntIdx
	Dim agstrDateFm
	Dim agstrDateTm
	Dim agstrDateFm_Zen
	Dim agstrDateTm_Zen

	'帳票表示設定用-sta
	Dim xstrJoinSql				
	Dim xstrItemKigyoCD_L
	Dim xstrItemKigyoNM_L
	Dim xstrItemKigyoCD_R
	Dim xstrItemKigyoDisp_R
	Dim xstrItemTenpoNM
	'帳票表示設定用-end
	
	afGetTenpoData2 = false

	'終了年月日
	if agstrDateT >= apstrSystemDate then
'		agstrDateT = apstrSystemDate
	end if

	agstrDateFm	= left(agstrDateF,7)
	agstrDateTm	= left(agstrDateT,7)
	
	agstrDateFm_Zen	= left(agstrDateF_Zen,7)
	agstrDateTm_Zen	= left(agstrDateT_Zen,7)

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next

	'------------------------------------------------------------------------
	'WHERE句作成															  
	'------------------------------------------------------------------------
	agWhere    = " WHERE (A_月別売上F.企業CD=" & apstrSelKigyoCd & ")" & _
	             " AND   (A_月別売上F.売上年月>='" & agstrDateFm  & "'" & _
	             " AND    A_月別売上F.売上年月<='" & agstrDateTm  & "') "
	agWhereZEN = " WHERE (A_月別売上F.企業CD=" & apstrSelKigyoCd & ")" & _
	             " AND   (A_月別売上F.売上年月>='" & agstrDateFm_Zen  & "'" & _
	             " AND    A_月別売上F.売上年月<='" & agstrDateTm_Zen  & "') "
	agWhereYOS = " WHERE (A_月別売上予算F.企業CD=" & apstrSelKigyoCd & ")" & _
	             " AND   (A_月別売上予算F.売上年月>='" & agstrDateFm  & "'" & _
	             " AND    A_月別売上予算F.売上年月<='" & agstrDateTm  & "') "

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

	'店舗条件設定
	If Session("PROCID") <> "GAR280" Then
		agWhere = agWhere & " AND CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, A_月別売上F.企業CD) ,8) + Right('000' + CONVERT(VARCHAR, A_月別売上F.店舗CD), 4)) IN ("
		agWhereZEN = agWhereZEN & " AND CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, A_月別売上F.企業CD) ,8) + Right('000' + CONVERT(VARCHAR, A_月別売上F.店舗CD), 4)) IN ("
		agWhereYOS = agWhereYOS & " AND CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, A_月別売上予算F.企業CD) ,8) + Right('000' + CONVERT(VARCHAR, A_月別売上予算F.店舗CD), 4)) IN ("
		IF apintKintaiKbn = 1 then
		    agWhereJIN = agWhereJIN & " AND CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, E_人員配置F.企業CD) ,8) + Right('000' + CONVERT(VARCHAR, E_人員配置F.店舗CD), 4)) IN ("
		ELSE
		    agWhereJIN = agWhereJIN & " AND CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, B_勤怠予定ﾃﾞｰﾀ.企業CD) ,8) + Right('000' + CONVERT(VARCHAR, B_勤怠予定ﾃﾞｰﾀ.店舗CD), 4)) IN ("
		end if
		agWhereSIR = agWhereSIR & " AND CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, S_仕入伝票HF.企業CD) ,8) + Right('000' + CONVERT(VARCHAR, S_仕入伝票HF.店舗CD), 4)) IN ("
		agWhereJIT = agWhereJIT & " AND CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, B_日別実働時間F.企業CD) ,8) + Right('000' + CONVERT(VARCHAR, B_日別実働時間F.店舗CD), 4)) IN ("
	
	else	
		agWhere = agWhere & " AND A_月別売上F.店舗CD IN ("
		agWhereZEN = agWhereZEN & " AND A_月別売上F.店舗CD IN ("
		agWhereYOS = agWhereYOS & " AND A_月別売上予算F.店舗CD IN ("
		IF apintKintaiKbn = 1 then
		    agWhereJIN = agWhereJIN & " AND E_人員配置F.店舗CD IN ("
		ELSE
		    agWhereJIN = agWhereJIN & " AND B_勤怠予定ﾃﾞｰﾀ.店舗CD IN ("
		end if
		agWhereSIR = agWhereSIR & " AND S_仕入伝票HF.店舗CD IN ("
		agWhereJIT = agWhereJIT & " AND B_日別実働時間F.店舗CD IN ("
		
	end if
	
	if instr(apstrTenpoData,"NOSELECT") <> 0 then
	'店舗選択なし
		if Request("selKigyoList") = "" or Request("selKigyoList") = 0 then
		'企業選択なし
			agWhere    = agWhere & apstrAllTenpoData & ") "
			agWhereZEN = agWhereZEN & apstrAllTenpoData & ") "
			agWhereYOS = agWhereYOS & apstrAllTenpoData & ") "
			agWhereJIN = agWhereJIN & apstrAllTenpoData & ") "
			agWhereSIR = agWhereSIR & apstrAllTenpoData & ") "
			agWhereJIT = agWhereJIT & apstrAllTenpoData & ") "
		else
		'企業選択あり
			Dim xKigyoTenpoTbl
			Dim xTenpo
			Dim xIndex
			xKigyoTenpoTbl = split(replace(apstrAllTenpoData,"'",""),",")
			for xIndex = 0 to ubound(xKigyoTenpoTbl)
				if clng(apstrKigyoCdLoop) = clng(left(Trim(xKigyoTenpoTbl(xIndex)),8)) then
					if xTenpo = "" then
						xTenpo = "'" & xKigyoTenpoTbl(xIndex)
					else
						xTenpo = xTenpo & "','" & xKigyoTenpoTbl(xIndex)
					end if
				end if
			next
			xTenpo = xTenpo & "'"
			
			agWhere    = agWhere & xTenpo & ") "
			agWhereZEN = agWhereZEN & xTenpo & ") "
			agWhereYOS = agWhereYOS & xTenpo & ") "
			agWhereJIN = agWhereJIN & xTenpo & ") "
			agWhereSIR = agWhereSIR & xTenpo & ") "
			agWhereJIT = agWhereJIT & xTenpo & ") "
		end if
	else
		agWhere    = agWhere & apstrTenpoData & ") "
		agWhereZEN = agWhereZEN & apstrTenpoData & ") "
		agWhereYOS = agWhereYOS & apstrTenpoData & ") "
		agWhereJIN = agWhereJIN & apstrTenpoData & ") "
		agWhereSIR = agWhereSIR & apstrTenpoData & ") "
		agWhereJIT = agWhereJIT & apstrTenpoData & ") "
	end if

	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(Trim(CStr(Session("wk_ComCD"))), Trim(CStr(Session("wk_BrcCD"))), Trim(CStr(Session("wk_ComType"))), "WK_TBL", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
		Call csOutputLogTxt(err.number, "afGetTenpoData(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",Session("PROCID"))
		call asErrorHTML(SQL_NG)
		Exit Function
	End If

	'------------------------------------------------------
	' ワークテーブルの基盤データ(該当店舗の指定年度分)作成
	'------------------------------------------------------
	Dim xIdx				'ﾙｰﾌﾟｶｳﾝﾀ
	Dim xTaisyoTen()
	Dim xResult				'検索結果
	Dim xCnt				'検索結果件数

	agSQL = ""
	agSQL = agSQL & "SELECT WK_TBL.企業CD,WK_TBL.店舗CD"
	agSQL = agSQL & "     , " & xstrItemTenpoNM   & " AS 店舗名称"
	agSQL = agSQL & "     , " & xstrItemKigyoCD_L & " AS 企業CDL"
	agSQL = agSQL & "     , " & xstrItemKigyoNM_L & " AS 企業名称L"
	agSQL = agSQL & "     , " & xstrItemKigyoDisp_R & " AS 企業名称R"
	agSQL = agSQL & " FROM "
	agSQL = agSQL & " (SELECT u.企業CD,u.店舗CD FROM "

	agSQL = agSQL & "(SELECT a.企業CD,a.店舗CD FROM "
	agSQL = agSQL & " (SELECT A_月別売上F.企業CD,A_月別売上F.店舗CD AS 店舗CD "
	agSQL = agSQL & "  FROM A_月別売上F AS A_月別売上F "
	agSQL = agSQL & agWhere
	agSQL = agSQL & " UNION " 
	agSQL = agSQL & "  SELECT A_月別売上予算F.企業CD,A_月別売上予算F.店舗CD "
	agSQL = agSQL & "  FROM A_月別売上予算F AS A_月別売上予算F "
	agSQL = agSQL & agWhereYOS
	agSQL = agSQL & " ) AS a "
	agSQL = agSQL & " GROUP BY a.企業CD,a.店舗CD "

	agSQL = agSQL & "UNION "

	agSQL = agSQL & " SELECT A_月別売上F.企業CD,A_月別売上F.店舗CD "
	agSQL = agSQL & " FROM A_月別売上F AS A_月別売上F "
	agSQL = agSQL & agWhereZEN & ") AS u "

	agSQL = agSQL & "GROUP BY u.企業CD,u.店舗CD "
	agSQL = agSQL & ") WK_TBL "
	agSQL = agSQL & xstrJoinSql
	agSQL = agSQL & " ORDER BY WK_TBL.企業CD,WK_TBL.店舗CD "
	xResult = cfMkArraySearchData(agSQL,xCnt,xTaisyoTen,false)		
	select case xResult
	case SQL_DATA_NONE,SQL_DATA_DEL		'データ無し処理
		afGetTenpoData2 = true
		exit function
	case SQL_NG							'DBエラー時処理	
		call csOutputLogTxt(err.number, "afGetTenpoData2(crw.asp):" & err.Description & "【SQL】" & agSQL, "Error",Session("PROCID"))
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

		lngMonthCnt = 12		'対象期間月数
		strSyuCd_WK = agstrSyuCd							'対象期間開始日の週CD(何週目か)


		'対象期間の月数分ループ(決算開始月～決算月までのデータ生成)
		do WHILE intIdx < lngMonthCnt
			strUriDate = DATEADD("m",intIdx,agstrDateF)
			'前年売上日

			'同日･･･当年の日付のちょうど1年前
			strUriDate_Zen = dateadd("yyyy",-1,strUriDate)

			agSQL = "INSERT INTO SVA_店舗別日次予実表( "
			agSQL = agSQL & "SESSIONID,作成日時,企業CD,店舗CD,店舗名称,企業CDL,企業名称L, "
			agSQL = agSQL & "企業名称R,週計ﾌﾗｸﾞ,月計ﾌﾗｸﾞ,"
			agSQL = agSQL & "売上日,表示日付,週CD,週番号,曜日,天候,予算金額,実績金額, "
			agSQL = agSQL & "前年売上日,前年実績金額,予算社員労働時間,予算PA労働時間, "
			agSQL = agSQL & "実績社員労働時間,実績PA労働時間, "
			agSQL = agSQL & "仕入金額,実績客数,対象日,開始日,終了日) "
		    agSQL = agSQL & "VALUES( "
			agSQL = agSQL & "'" & apstrSessionID  & "',"
			agSQL = agSQL & "'" & apstrSystemDate & "'"
			agSQL = agSQL & "     ,  " & xTaisyoTen(0, xIdx)
			agSQL = agSQL & "     ,  " & xTaisyoTen(1, xIdx)
			agSQL = agSQL & "     , '" & xTaisyoTen(2, xIdx) & "'"
			If (xTaisyoTen(3, xIdx) <> "") Then
				agSQL = agSQL & "     ,  " & xTaisyoTen(3, xIdx)
				agSQL = agSQL & "     , '" & xTaisyoTen(4, xIdx) & "'"
			Else
				agSQL = agSQL & "     , NULL"
				agSQL = agSQL & "     , NULL"
			End If
			If (xTaisyoTen(5, xIdx) <> "") Then
				agSQL = agSQL & "     ,  '" & xTaisyoTen(5, xIdx) & "'"
			Else
				agSQL = agSQL & "     , NULL"
			End If
			agSQL = agSQL & ",0,0,"								'週計ﾌﾗｸﾞ,月計ﾌﾗｸﾞ
			agSQL = agSQL & "'" & strUriDate & "',"				'売上日(売上月の月初の日付)
			agSQL = agSQL & "'" & apstrTaisyo & "',"			'表示日付(対象月開始として代用）
			agSQL = agSQL & "'',"								'週CD
			agSQL = agSQL & "0,"								'週番号
			agSQL = agSQL & "'',"								'曜日
			agSQL = agSQL & "0,0,0,"							'天候,予算金額,実績金額
			agSQL = agSQL & "'"  & right(strUriDate_Zen,5) & "',"		'前年売上日
			agSQL = agSQL & "0,0,0,0,0,0,0, " '前年実績金額,予算社員労働時間,予算PA労働時間,実績社員労働時間,実績PA労働時間,仕入金額,実績客数
			agSQL = agSQL & "'" & agstrHeader & "　" & format(WK_agstrDateF,"YYYY年MM月DD日") & " ～ " & format(WK_agstrDateT,"YYYY年MM月DD日") & "', "	'対象日：9999年99月度 9999年99月99日 ～ 9999年99月99日
			agSQL = agSQL & "'" & WK_agstrDateF & "','" & WK_agstrDateT & "'"		'開始日,終了日
			agSQL = agSQL & ")"

			if cfExecSql(agSQL) = false then 
				call csOutputLogTxt(err.number, "afGetTenpoData2(crw.asp):" & err.Description & "【SQL】" & agSQL, "Error",Session("PROCID"))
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

	if apintUriageKbn = 0 then
		strUriage = "純売上"
	else
		strUriage = "総売上"
	end if


	'------------------------------------------------------------------------
	' ワークテーブルの基盤データ(該当店舗の指定年度分)に予実データをUPDATE
	'------------------------------------------------------------------------
	agSQL = "UPDATE SVA_店舗別日次予実表 "
	agSQL = agSQL & "SET 予算金額 = YOJ.予算金額, "
	agSQL = agSQL & "    実績客数 = YOJ.実績客数, "
	agSQL = agSQL & "    実績金額 = YOJ.実績金額 "

	agSQL = agSQL & "FROM SVA_店舗別日次予実表 AS WA INNER JOIN ("
	agSQL = agSQL & "SELECT a.企業CD,a.店舗CD,M_店舗.店舗名称,a.売上年月,"
	agSQL = agSQL & " SUM(a.予算金額) AS 予算金額, "
	agSQL = agSQL & " SUM(a.実績客数) AS 実績客数,SUM(a.実績金額) AS 実績金額 "
	agSQL = agSQL & "FROM "
	agSQL = agSQL & " (SELECT A_月別売上F.企業CD,A_月別売上F.店舗CD AS 店舗CD, "
	agSQL = agSQL & "   A_月別売上F.売上年月,0 AS 予算金額,A_月別売上F.客数 AS 実績客数, "
	agSQL = agSQL & "   A_月別売上F." & strUriage & " AS 実績金額 "
	agSQL = agSQL & "  FROM A_月別売上F "
	agSQL = agSQL & "  INNER JOIN M_店舗 ON "
	agSQL = agSQL & "   A_月別売上F.企業CD = M_店舗.企業CD AND "
	agSQL = agSQL & "   A_月別売上F.店舗CD = M_店舗.店舗CD "
	agSQL = agSQL & agWhere
	agSQL = agSQL & "  UNION " 
	agSQL = agSQL & "  SELECT A_月別売上予算F.企業CD,A_月別売上予算F.店舗CD, "
	agSQL = agSQL & "   A_月別売上予算F.売上年月,A_月別売上予算F.金額 AS 予算金額, "
	agSQL = agSQL & "   0 AS 実績客数,0 AS 実績金額 "
	agSQL = agSQL & "  FROM A_月別売上予算F "
	agSQL = agSQL & "  INNER JOIN M_店舗 ON "
	agSQL = agSQL & "   A_月別売上予算F.企業CD = M_店舗.企業CD AND "
	agSQL = agSQL & "   A_月別売上予算F.店舗CD = M_店舗.店舗CD "
	agSQL = agSQL & agWhereYOS
	agSQL = agSQL & " ) AS a "
	agSQL = agSQL & "LEFT JOIN (SELECT A_月別売上F.* from A_月別売上F "
	agSQL = agSQL & "           INNER JOIN M_店舗 ON "
	agSQL = agSQL & "            A_月別売上F.企業CD = M_店舗.企業CD AND "
	agSQL = agSQL & "            A_月別売上F.店舗CD = M_店舗.店舗CD "
	agSQL = agSQL & "           WHERE A_月別売上F.企業CD = " & apstrSelKigyoCd
	agSQL = agSQL & "          ) AS A_月別売上F ON "
	agSQL = agSQL & " a.企業CD = A_月別売上F.企業CD AND "
	agSQL = agSQL & " a.店舗CD = A_月別売上F.店舗CD AND "
	agSQL = agSQL & " a.売上年月 = A_月別売上F.売上年月 "
	agSQL = agSQL & ",M_店舗 " 
	agSQL = agSQL & "WHERE M_店舗.企業CD = a.企業CD AND M_店舗.店舗CD = a.店舗CD "
	agSQL = agSQL & "GROUP BY a.企業CD,a.店舗CD,M_店舗.店舗名称,a.売上年月 "
	agSQL = agSQL & ") AS YOJ ON "
	agSQL = agSQL & "WA.企業CD = YOJ.企業CD AND "
	agSQL = agSQL & "WA.店舗CD = YOJ.店舗CD AND "
	agSQL = agSQL & "left(WA.売上日,7) = YOJ.売上年月 "

	agSQL = agSQL & "WHERE WA.SESSIONID ='" & apstrSessionID & "' "
	agSQL = agSQL & "AND WA.作成日時 ='" & apstrSystemDate & "' "
	agSQL = agSQL & "AND WA.企業CD =" & apstrSelKigyoCd
	if cfExecSql(agSQL) = false then 
		call csOutputLogTxt(err.number, "afGetTenpoData2(crw.asp):" & err.Description & "【SQL】" & agSQL, "Error",Session("PROCID"))
		call asErrorHTML(SQL_NG)
		exit function
	end if

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'------------------------------------------------------------------------
	' ワークテーブルの基盤データ(該当店舗の指定年月日数分)に前年データをUPDATE
	'------------------------------------------------------------------------
	agSQL = "UPDATE SVA_店舗別日次予実表 "
	agSQL = agSQL & "SET 前年実績金額 = ZEN.前年実績金額 "

	agSQL = agSQL & "FROM SVA_店舗別日次予実表 AS WA INNER JOIN ("
	agSQL = agSQL & "SELECT A_月別売上F.企業CD,A_月別売上F.店舗CD,M_店舗.店舗名称, "
	agSQL = agSQL & "A_月別売上F.売上年月,A_月別売上F." & strUriage & " AS 前年実績金額 "
	agSQL = agSQL & "FROM A_月別売上F "
	agSQL = agSQL & "INNER JOIN M_店舗 ON "
	agSQL = agSQL & "A_月別売上F.企業CD = M_店舗.企業CD AND "
	agSQL = agSQL & "A_月別売上F.店舗CD = M_店舗.店舗CD "
	agSQL = agSQL & agWhereZEN  
	agSQL = agSQL & ") AS ZEN ON "
	agSQL = agSQL & "WA.企業CD = ZEN.企業CD AND "
	agSQL = agSQL & "WA.店舗CD = ZEN.店舗CD AND "
	agSQL = agSQL & "left(WA.前年売上日,2) = right(ZEN.売上年月,2) "

	agSQL = agSQL & "WHERE WA.SESSIONID ='" & apstrSessionID & "' "
	agSQL = agSQL & "AND WA.作成日時 ='" & apstrSystemDate & "' "
	agSQL = agSQL & "AND WA.企業CD =" & apstrSelKigyoCd & " "
	if cfExecSql(agSQL) = false then 
		call csOutputLogTxt(err.number, "afGetTenpoData2(crw.asp):" & err.Description & "【SQL】" & agSQL, "Error",Session("PROCID"))
		call asErrorHTML(SQL_NG)
		exit function
	end if

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'------------------------------------------------------------------------
	' ワークテーブルの基盤データ(該当店舗の指定年月日数分)に人員データをUPDATE
	'------------------------------------------------------------------------
	agSQL = "UPDATE SVA_店舗別日次予実表 "
	agSQL = agSQL & "SET 予算社員労働時間 = JIN.社員労働時間, "
	agSQL = agSQL & "    予算PA労働時間 = JIN.PA労働時間, "
	agSQL = agSQL & "    予算労働時間日計 = JIN.日計 "

	agSQL = agSQL & "FROM SVA_店舗別日次予実表 AS WA INNER JOIN ("
	'勤怠予定出力区分により作成
	IF apintKintaiKbn = 1 then
		agSQL = agSQL & "SELECT b.企業CD,b.店舗CD,b.集計年月 "
		agSQL = agSQL & ",SUM(b.社員労働時間) AS 社員労働時間"
		agSQL = agSQL & ",SUM(b.PA労働時間) AS PA労働時間 "
		agSQL = agSQL & ",SUM(b.日計) AS 日計 "
		agSQL = agSQL & "FROM ( "
		agSQL = agSQL & " SELECT a.企業CD,a.店舗CD,left(a.年月日,7) as 集計年月,SUM(a.社員労働時間) AS 社員労働時間, "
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
		agSQL = agSQL & "GROUP BY a.企業CD,a.店舗CD,a.年月日) AS b "
		agSQL = agSQL & "GROUP BY b.企業CD,b.店舗CD,b.集計年月  "
	else
		agSQL = agSQL & "SELECT 企業CD,店舗CD,LEFT(年月日,7) AS 集計年月,社員H AS 社員労働時間,"
		agSQL = agSQL & "PAH AS PA労働時間,(社員H + PAH) AS 日計 "
		agSQL = agSQL & "FROM B_勤怠予定ﾃﾞｰﾀ "
		agSQL = agSQL & agWhereJIN 
	end if

	agSQL = agSQL & ") AS JIN ON "
	agSQL = agSQL & "WA.企業CD = JIN.企業CD AND "
	agSQL = agSQL & "WA.店舗CD = JIN.店舗CD AND "
	agSQL = agSQL & "left(WA.売上日,7) = left(JIN.集計年月,7) "

	agSQL = agSQL & "WHERE WA.SESSIONID ='" & apstrSessionID & "' "
	agSQL = agSQL & "AND WA.作成日時 ='" & apstrSystemDate & "' "
	agSQL = agSQL & "AND WA.企業CD =" & apstrSelKigyoCd & " "
	if cfExecSql(agSQL) = false then 
		call csOutputLogTxt(err.number, "afGetTenpoData2(crw.asp):" & err.Description & "【SQL】" & agSQL, "Error",Session("PROCID"))
		call asErrorHTML(SQL_NG)
		exit function
	end if

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'------------------------------------------------------------------------
	' ワークテーブルの基盤データ(該当店舗の指定年月数分)に実働データをUPDATE
	'------------------------------------------------------------------------
	agSQL = "UPDATE SVA_店舗別日次予実表 "
	agSQL = agSQL & "SET 実績社員労働時間 = ABC.社員労働時間, "
	agSQL = agSQL & "    実績PA労働時間 = ABC.PA労働時間, "
	agSQL = agSQL & "    実績労働時間日計 = ABC.日計 "

	agSQL = agSQL & "FROM SVA_店舗別日次予実表 AS WA INNER JOIN ("
	agSQL = agSQL & "SELECT JIT.企業CD,JIT.店舗CD,JIT.集計年月,"
	agSQL = agSQL & "SUM(JIT.社員労働時間) AS 社員労働時間,"
	agSQL = agSQL & "SUM(JIT.PA労働時間) AS PA労働時間,"
	agSQL = agSQL & "SUM(JIT.日計) AS 日計 "
	agSQL = agSQL & "FROM ("
	agSQL = agSQL & "SELECT B_日別実働時間F.企業CD,B_日別実働時間F.店舗CD, "
	agSQL = agSQL & " LEFT(B_日別実働時間F.年月日,7) AS 集計年月, "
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
	agSQL = agSQL & ") AS JIT "
	agSQL = agSQL & "GROUP BY JIT.企業CD,JIT.店舗CD,JIT.集計年月) AS ABC "
	agSQL = agSQL & "ON "
	agSQL = agSQL & "WA.企業CD = ABC.企業CD AND "
	agSQL = agSQL & "WA.店舗CD = ABC.店舗CD AND "
	agSQL = agSQL & "LEFT(WA.売上日,7) = ABC.集計年月 "

	agSQL = agSQL & "WHERE WA.SESSIONID ='" & apstrSessionID & "' "
	agSQL = agSQL & "AND WA.作成日時 ='" & apstrSystemDate & "' "
	agSQL = agSQL & "AND WA.企業CD =" & apstrSelKigyoCd & " "
	if cfExecSql(agSQL) = false then 
		call csOutputLogTxt(err.number, "afGetTenpoData2(crw.asp):" & err.Description & "【SQL】" & agSQL, "Error",Session("PROCID"))
		call asErrorHTML(SQL_NG)
		exit function
	end if

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'------------------------------------------------------------------------
	' ワークテーブルの基盤データ(該当店舗の指定年月日数分)に仕入データをUPDATE
	'------------------------------------------------------------------------
	agSQL = "UPDATE SVA_店舗別日次予実表 "
	agSQL = agSQL & "SET 仕入金額 = ABC.店舗伝票合計金額 "

	agSQL = agSQL & "FROM SVA_店舗別日次予実表 AS WA INNER JOIN ("
	agSQL = agSQL & "SELECT SIR.企業CD,SIR.店舗CD,SIR.集計年月,"
	If agintKingakuKbn = 0 Then	'本部金額表示
		agSQL = agSQL & "SUM(CASE WHEN SIR.伝票区分 = 1 THEN -1*SIR.伝票合計金額 ELSE SIR.伝票合計金額 END) AS 店舗伝票合計金額 "
	Else						'店舗金額表示
		agSQL = agSQL & "SUM(CASE WHEN SIR.伝票区分 = 1 THEN -1*SIR.店舗伝票合計金額 ELSE SIR.店舗伝票合計金額 END) AS 店舗伝票合計金額 "
	End If
	agSQL = agSQL & "FROM ( " 
	agSQL = agSQL & "SELECT S_仕入伝票HF.企業CD,S_仕入伝票HF.店舗CD, "
	agSQL = agSQL & " LEFT(S_仕入伝票HF.精算仕入日,7) AS 集計年月, " 
	agSQL = agSQL & " S_仕入伝票HF.伝票区分,S_仕入伝票HF.店舗伝票合計金額, "
	agSQL = agSQL & " S_仕入伝票HF.伝票合計金額 "
	agSQL = agSQL & "FROM S_仕入伝票HF,M_店舗,M_科目 "
	agSQL = agSQL & agWhereSIR
	agSQL = agSQL & "AND M_店舗.企業CD = S_仕入伝票HF.企業CD "
	agSQL = agSQL & "AND M_店舗.店舗CD = S_仕入伝票HF.店舗CD "
	agSQL = agSQL & "AND M_科目.企業CD = S_仕入伝票HF.企業CD "
	agSQL = agSQL & "AND M_科目.科目CD = S_仕入伝票HF.科目CD "
	agSQL = agSQL & ") AS SIR "
	agSQL = agSQL & "GROUP BY SIR.企業CD,SIR.店舗CD,SIR.集計年月) AS ABC "
	agSQL = agSQL & "ON "
	agSQL = agSQL & "WA.企業CD = ABC.企業CD AND "
	agSQL = agSQL & "WA.店舗CD = ABC.店舗CD AND "
	agSQL = agSQL & "left(WA.売上日,7) = ABC.集計年月 "

	agSQL = agSQL & "WHERE WA.SESSIONID ='" & apstrSessionID & "' "
	agSQL = agSQL & "AND WA.作成日時 ='" & apstrSystemDate & "' "
	agSQL = agSQL & "AND WA.企業CD =" & apstrSelKigyoCd & " "
	if cfExecSql(agSQL) = false then 
		call csOutputLogTxt(err.number, "afGetTenpoData2(crw.asp):" & err.Description & "【SQL】" & agSQL, "Error",Session("PROCID"))
		call asErrorHTML(SQL_NG)
		exit function
	end if


'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	afGetTenpoData2 = true
	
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
	Dim xobjSvf			'帳票エンジン
	Dim apstrOutFlg		'ﾌﾗｸﾞ
	
	on error resume next
	

	'ワークテーブルのデータをレポートへ渡す
	apstrSQL = "SELECT *, "
	apstrSQL = apstrSQL & " RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4) AS 改ページキー "
	'年間・月次予実表

	apstrSQL = apstrSQL & " FROM SVA_店舗別日次予実表 "
	apstrSQL = apstrSQL & " WHERE SESSIONID = '" & apstrSessionID & "' "
	apstrSQL = apstrSQL & " AND 作成日時 = '" & apstrSystemDate & "' "
	'日次予実表
	if apintPrintType = 0 then
		apstrSQL = apstrSQL & " AND ((SVA_店舗別日次予実表.売上日 >= SVA_店舗別日次予実表.開始日 "
		apstrSQL = apstrSQL & " AND   SVA_店舗別日次予実表.売上日 <= SVA_店舗別日次予実表.終了日) "
		apstrSQL = apstrSQL & "    OR SVA_店舗別日次予実表.週計ﾌﾗｸﾞ = 1  "
		apstrSQL = apstrSQL & "    OR SVA_店舗別日次予実表.月計ﾌﾗｸﾞ = 1 ) "
		apstrSQL = apstrSQL & "ORDER BY 企業CD,店舗CD,週計ﾌﾗｸﾞ,月計ﾌﾗｸﾞ,売上日 "
	'年間・月次予実表
	else
		apstrSQL = apstrSQL & " AND (LEFT(SVA_店舗別日次予実表.売上日,7) >= LEFT(SVA_店舗別日次予実表.開始日,7) "
		apstrSQL = apstrSQL & " AND  LEFT(SVA_店舗別日次予実表.売上日,7) <= LEFT(SVA_店舗別日次予実表.終了日,7)) "
		apstrSQL = apstrSQL & "ORDER BY 企業CD,店舗CD,売上日 "
	end if


'	apstrSQL = apstrSQL & "ORDER BY 企業CD,店舗CD,週計ﾌﾗｸﾞ,月計ﾌﾗｸﾞ,売上日 "

	xResult = cfMkArraySearchData(apstrSQL,xCnt,xTaisyo,false)
	select case xResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(SQL_DATA_NONE)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number, "afOpenRpt(crw.asp):" & err.Description & "【SQL】" & apstrSQL, "Error",Session("PROCID"))
		call asErrorHTML(SQL_NG)
		exit function
	end select	

	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	'日次予実表
	if apintPrintType = 0 then	
		xobjSvf.pLayoutFileName = "gar280.xml"
	else
		xobjSvf.pLayoutFileName = "gar280_2.xml"
	end if
	'データ抽出SQL
	xobjSvf.pSql = apstrSQL
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(True, apstrSystemDate)
	End If
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

%>
<script language="javascript">
<!--
	ajPrevOn();
//-->
</script>
<%
	
	'帳票表示HTMLの生成
	If bRunSuccess Then
		Call SendActiveXHTML_PDF(False, "parent.fraCommand.afPreview();")
	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()
	
	afOpenRpt = True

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
		<td nowrap align="center"><font color="red" ><strong><% = apstrMsg%><strong></font>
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
<%
Function afSumDataInsert()
'************************************************************************
'*  関数名　　: afSumDataInsert()
'*  版数　　　: 001
'*  機能概要　: 累計・週計・月計・比率・総合計データ作成処理
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2010/02/12 Ver 001 新規作成 by tamura
'************************************************************************
	Dim xSql	'検索SQL文
		
	afSumDataInsert = False
		

	'日次予実表
	if apintPrintType = 0 then
		'週計データを登録(1)
		xSql = "INSERT INTO SVA_店舗別日次予実表( "
		xSql = xSql & "SESSIONID,作成日時,SVA_店舗別日次予実表.企業CD,SVA_店舗別日次予実表.店舗CD "
		xSql = xSql & ",SVA_店舗別日次予実表.店舗名称,SVA_店舗別日次予実表.企業CDL,SVA_店舗別日次予実表.企業名称L "
		xSql = xSql & ",SVA_店舗別日次予実表.企業名称R "
		xSql = xSql & ",週計ﾌﾗｸﾞ,月計ﾌﾗｸﾞ,売上日,表示日付,週番号 "
		xSql = xSql & ",予算金額,実績金額,前年実績金額,予算社員労働時間 "
		xSql = xSql & ",予算PA労働時間,予算労働時間日計,実績社員労働時間 "
		xSql = xSql & ",実績PA労働時間,実績労働時間日計,仕入金額,実績客数,対象日 "
		xSql = xSql & ") "
		xSql = xSql & "SELECT SESSIONID,作成日時,SVA_店舗別日次予実表.企業CD,SVA_店舗別日次予実表.店舗CD "
		xSql = xSql & ",SVA_店舗別日次予実表.店舗名称,SVA_店舗別日次予実表.企業CDL,SVA_店舗別日次予実表.企業名称L "
		xSql = xSql & ",SVA_店舗別日次予実表.企業名称R "
		xSql = xSql & ",1 週計ﾌﾗｸﾞ,0 月計ﾌﾗｸﾞ,売上開始日,(SUBSTRING(売上開始日,6,2) + '月' + SUBSTRING(売上開始日,9,2) + '日～') 表示日付 "
		xSql = xSql & ",SVA_店舗別日次予実表.週番号, SUM(予算金額) 予算金額,SUM(実績金額) 実績金額 "
		xSql = xSql & ",SUM(前年実績金額) 前年実績金額,SUM(予算社員労働時間) 予算社員労働時間 "
		xSql = xSql & ",SUM(予算PA労働時間) 予算PA労働時間,SUM(予算労働時間日計) 予算労働時間日計 "
		xSql = xSql & ",SUM(実績社員労働時間) 実績社員労働時間,SUM(実績PA労働時間) 実績PA労働時間 "
		xSql = xSql & ",SUM(実績労働時間日計) 実績労働時間日計,SUM(仕入金額) 仕入金額,SUM(実績客数) 実績客数,対象日 "
		xSql = xSql & "FROM SVA_店舗別日次予実表 "
		xSql = xSql & "LEFT JOIN  "
		xSql = xSql & "(SELECT 企業CD,店舗CD,週番号,MIN(売上日) 売上開始日 FROM SVA_店舗別日次予実表 "
		xSql = xSql & "WHERE SESSIONID = '" & apstrSessionID & "' "	
		xSql = xSql & "AND 作成日時 = '" & apstrSystemDate & "' "
		xSql = xSql & "GROUP BY 企業CD,店舗CD,週番号 "
		xSql = xSql & ") 売上開始日 "
		xSql = xSql & "ON SVA_店舗別日次予実表.企業CD = 売上開始日.企業CD "
		xSql = xSql & "AND SVA_店舗別日次予実表.店舗CD = 売上開始日.店舗CD "
		xSql = xSql & "AND SVA_店舗別日次予実表.週番号 = 売上開始日.週番号 "
		xSql = xSql & "WHERE SESSIONID = '" & apstrSessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & apstrSystemDate & "' "

		xSql = xSql & "GROUP BY SESSIONID,作成日時,SVA_店舗別日次予実表.企業CD,SVA_店舗別日次予実表.店舗CD "
		xSql = xSql & ",SVA_店舗別日次予実表.店舗名称 "
		xSql = xSql & ",SVA_店舗別日次予実表.企業CDL,SVA_店舗別日次予実表.企業名称L "
		xSql = xSql & ",SVA_店舗別日次予実表.企業名称R "
		xSql = xSql & ",SVA_店舗別日次予実表.週番号 "
		xSql = xSql & ",売上開始日,対象日 "
	
		if cfExecSql(xSql) = false then 
			call csOutputLogTxt(err.number, "afSumDataInsert(2)(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			call asErrorHTML(SQL_NG)
			exit function
		end if
	
		'月計データを登録(2)
		xSql = "INSERT INTO SVA_店舗別日次予実表 "
		xSql = xSql & "( "
		xSql = xSql & "SESSIONID,作成日時,企業CD,店舗CD "
		xSql = xSql & ",SVA_店舗別日次予実表.店舗名称,SVA_店舗別日次予実表.企業CDL,SVA_店舗別日次予実表.企業名称L "
		xSql = xSql & ",SVA_店舗別日次予実表.企業名称R "
		xSql = xSql & ",週計ﾌﾗｸﾞ,月計ﾌﾗｸﾞ,売上日,表示日付 "
		xSql = xSql & ",予算金額,実績金額,前年実績金額 "
		xSql = xSql & ",予算社員労働時間,予算PA労働時間,予算労働時間日計 "
		xSql = xSql & ",実績社員労働時間,実績PA労働時間,実績労働時間日計 "
		xSql = xSql & ",仕入金額,実績客数,対象日 "
		xSql = xSql & ") "
		xSql = xSql & "SELECT SESSIONID,作成日時,企業CD,店舗CD "
		xSql = xSql & ",SVA_店舗別日次予実表.店舗名称,SVA_店舗別日次予実表.企業CDL,SVA_店舗別日次予実表.企業名称L "
		xSql = xSql & ",SVA_店舗別日次予実表.企業名称R "
		xSql = xSql & ",0 週計ﾌﾗｸﾞ,1 月計ﾌﾗｸﾞ,'9999/99/99','月計' "
		xSql = xSql & ",SUM(予算金額) 予算金額,SUM(実績金額) 実績金額,SUM(前年実績金額) 前年実績金額 "
		xSql = xSql & ",SUM(予算社員労働時間) 予算社員労働時間,SUM(予算PA労働時間) 予算PA労働時間,(SUM(予算社員労働時間) + SUM(予算PA労働時間)) 予算労働時間日計 "
		xSql = xSql & ",SUM(実績社員労働時間) 実績社員労働時間,SUM(実績PA労働時間) 実績PA労働時間,(SUM(実績社員労働時間) + SUM(実績PA労働時間)) 実績労働時間日計 "
		xSql = xSql & ",SUM(仕入金額) 仕入金額,SUM(実績客数) 実績客数,対象日 "
	
		xSql = xSql & "FROM SVA_店舗別日次予実表 "
		xSql = xSql & "WHERE SESSIONID = '" & apstrSessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & apstrSystemDate & "' "
		xSql = xSql & "AND 週計ﾌﾗｸﾞ=0 "
		xSql = xSql & "AND 月計ﾌﾗｸﾞ=0 "	
		xSql = xSql & "AND SVA_店舗別日次予実表.売上日 >= SVA_店舗別日次予実表.開始日 "
		xSql = xSql & "AND SVA_店舗別日次予実表.売上日 <= SVA_店舗別日次予実表.終了日 "
		xSql = xSql & "GROUP BY SESSIONID,作成日時,企業CD,店舗CD "
		xSql = xSql & ",SVA_店舗別日次予実表.店舗名称,SVA_店舗別日次予実表.企業CDL,SVA_店舗別日次予実表.企業名称L "
		xSql = xSql & ",SVA_店舗別日次予実表.企業名称R,対象日 "
	
		if cfExecSql(xSql) = false then 
			call csOutputLogTxt(err.number, "afSumDataInsert(3)(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			call asErrorHTML(SQL_NG)
			exit function
		end if
	
		'累計データ(日分)を登録(4)
		xSql = "UPDATE SVA_店舗別日次予実表 SET  "
		xSql = xSql & "予算累計金額 = 計.予算累計金額, "
		xSql = xSql & "実績累計金額 = 計.実績累計金額, "
		xSql = xSql & "前年実績累計金額 = 計.前年実績累計金額, "
		xSql = xSql & "予算労働時間累計 = 計.予算労働時間累計, "
		xSql = xSql & "実績労働時間累計 = 計.実績労働時間累計 "
		xSql = xSql & " "
		xSql = xSql & "FROM SVA_店舗別日次予実表 "
		xSql = xSql & "LEFT JOIN  "
		xSql = xSql & "(SELECT SVA_店舗別日次予実表.企業CD,SVA_店舗別日次予実表.店舗CD,SVA_店舗別日次予実表.売上日 "
		xSql = xSql & ",SUM(WK.予算金額) 予算累計金額,SUM(WK.実績金額) 実績累計金額,SUM(WK.前年実績金額) 前年実績累計金額 "
		xSql = xSql & ",SUM(WK.予算労働時間日計) 予算労働時間累計,SUM(WK.実績労働時間日計) 実績労働時間累計 "
		xSql = xSql & ",SUM(WK.予算人時売上高日計) 予算人時売上高累計,SUM(WK.実績人時売上高日計) 実績人時売上高累計 "
		xSql = xSql & "FROM (SELECT * FROM SVA_店舗別日次予実表  "
		xSql = xSql & "			WHERE SVA_店舗別日次予実表.売上日 >= SVA_店舗別日次予実表.開始日 "
		xSql = xSql & "			AND SVA_店舗別日次予実表.売上日 <= SVA_店舗別日次予実表.終了日 "
		xSql = xSql & "		) SVA_店舗別日次予実表 "
		xSql = xSql & "INNER JOIN (SELECT * FROM SVA_店舗別日次予実表 "
		xSql = xSql & "				WHERE SVA_店舗別日次予実表.売上日 >= SVA_店舗別日次予実表.開始日 "
		xSql = xSql & "				AND SVA_店舗別日次予実表.売上日 <= SVA_店舗別日次予実表.終了日 "
		xSql = xSql & "		) WK "
		xSql = xSql & "ON SVA_店舗別日次予実表.企業CD = WK.企業CD "
		xSql = xSql & "AND SVA_店舗別日次予実表.店舗CD = WK.店舗CD "
		xSql = xSql & "AND SVA_店舗別日次予実表.売上日 >= WK.売上日 "
		xSql = xSql & " "
		xSql = xSql & "AND SVA_店舗別日次予実表.SESSIONID = WK.SESSIONID "
		xSql = xSql & "AND SVA_店舗別日次予実表.作成日時 = WK.作成日時 "
		xSql = xSql & "AND SVA_店舗別日次予実表.週計ﾌﾗｸﾞ=WK.週計ﾌﾗｸﾞ "
		xSql = xSql & "AND SVA_店舗別日次予実表.月計ﾌﾗｸﾞ=WK.月計ﾌﾗｸﾞ "
		xSql = xSql & " "
		xSql = xSql & "WHERE SVA_店舗別日次予実表.SESSIONID = '" & apstrSessionID & "' "
		xSql = xSql & "AND SVA_店舗別日次予実表.作成日時 = '" & apstrSystemDate & "' "
		xSql = xSql & "AND SVA_店舗別日次予実表.週計ﾌﾗｸﾞ=0 "
		xSql = xSql & "AND SVA_店舗別日次予実表.月計ﾌﾗｸﾞ=0 "
		xSql = xSql & " "
		xSql = xSql & "GROUP BY SVA_店舗別日次予実表.企業CD,SVA_店舗別日次予実表.店舗CD "
		xSql = xSql & ",SVA_店舗別日次予実表.売上日 "
		xSql = xSql & ") 計 "
		xSql = xSql & "ON SVA_店舗別日次予実表.企業CD = 計.企業CD "
		xSql = xSql & "AND SVA_店舗別日次予実表.店舗CD = 計.店舗CD "
		xSql = xSql & "AND SVA_店舗別日次予実表.売上日 = 計.売上日 "
		xSql = xSql & "AND SVA_店舗別日次予実表.週計ﾌﾗｸﾞ = 0 "
		xSql = xSql & "AND SVA_店舗別日次予実表.月計ﾌﾗｸﾞ = 0 "
		xSql = xSql & "WHERE SVA_店舗別日次予実表.SESSIONID = '" & apstrSessionID & "' "
		xSql = xSql & "AND SVA_店舗別日次予実表.作成日時 = '" & apstrSystemDate & "' "
		xSql = xSql & "AND SVA_店舗別日次予実表.売上日 >= SVA_店舗別日次予実表.開始日 "
		xSql = xSql & "AND SVA_店舗別日次予実表.売上日 <= SVA_店舗別日次予実表.終了日 "
	
		if cfExecSql(xSql) = false then 
			call csOutputLogTxt(err.number, "afSumDataInsert(1)(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			call asErrorHTML(SQL_NG)
			exit function
		end if
	
	
		'比率データを登録(3)
		xSql = "UPDATE SVA_店舗別日次予実表 SET  "
		xSql = xSql & "売上予算比 = (CASE WHEN 予算金額 = 0 THEN 0 ELSE ROUND((実績金額 / 予算金額) * 100,1) END) , "
		xSql = xSql & "売上前年比 = (CASE WHEN 前年実績金額 = 0 THEN 0 ELSE ROUND((実績金額 / 前年実績金額) * 100,1) END) , "
		xSql = xSql & "時間差異 = 実績労働時間日計 - 予算労働時間日計, "
		xSql = xSql & "予算人時売上高日計 = (CASE WHEN ROUND(予算労働時間日計,1) = 0 THEN 0 ELSE ROUND(予算金額 / ROUND(予算労働時間日計,1),0) END), "
		xSql = xSql & "予算人時売上高累計 = (CASE WHEN ROUND(予算労働時間累計,1) = 0 THEN 0 ELSE ROUND(予算累計金額 / ROUND(予算労働時間累計,1),0) END), "
		xSql = xSql & "実績人時売上高日計 = (CASE WHEN ROUND(実績労働時間日計,1) = 0 THEN 0 ELSE ROUND(実績金額 / ROUND(実績労働時間日計,1),0) END), "
		xSql = xSql & "実績人時売上高累計 = (CASE WHEN ROUND(実績労働時間累計,1) = 0 THEN 0 ELSE ROUND(実績累計金額 / ROUND(実績労働時間累計,1),0) END), "
		xSql = xSql & "人時差異 = (CASE WHEN ROUND(実績労働時間日計,1) = 0 THEN 0 ELSE ROUND(実績金額 / ROUND(実績労働時間日計,1),0) END) - (CASE WHEN ROUND(予算労働時間日計,1) = 0 THEN 0 ELSE ROUND(予算金額 / ROUND(予算労働時間日計,1),0) END), "
		xSql = xSql & "仕入率 = (CASE WHEN 実績金額 = 0 THEN 0 ELSE ROUND((仕入金額 / 実績金額) * 100,1) END), "
		xSql = xSql & "実績客単価 = (CASE WHEN 実績客数 = 0 THEN 0 ELSE ROUND(実績金額 / 実績客数,0) END) "
		xSql = xSql & " "
		xSql = xSql & "WHERE SVA_店舗別日次予実表.SESSIONID = '" & apstrSessionID & "' "
		xSql = xSql & "AND SVA_店舗別日次予実表.作成日時 = '" & apstrSystemDate & "' "
	
		if cfExecSql(xSql) = false then 
			call csOutputLogTxt(err.number, "afSumDataInsert(4)(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			call asErrorHTML(SQL_NG)
			exit function
		end if
	
	
		
		if  apintGoukeiFLG = 1 then
		
			'総合計データを登録(5)
			xSql = "INSERT INTO SVA_店舗別日次予実表 "
			xSql = xSql & "( "
			xSql = xSql & "SESSIONID,作成日時,企業CD,企業CDL,企業名称L,"
			xSql = xSql & " 店舗CD,店舗名称,企業名称R,週計ﾌﾗｸﾞ,月計ﾌﾗｸﾞ,売上日,表示日付,週CD,週番号,曜日,天候, "
			xSql = xSql & " 予算金額,予算累計金額,実績金額,実績累計金額,前年実績金額,前年実績累計金額, "
			xSql = xSql & " 売上予算比,売上前年比,予算社員労働時間,予算PA労働時間,予算労働時間日計,予算労働時間累計, "
			xSql = xSql & " 実績社員労働時間,実績PA労働時間,実績労働時間日計,実績労働時間累計,時間差異, "
			xSql = xSql & " 予算人時売上高日計,予算人時売上高累計,実績人時売上高日計,実績人時売上高累計, "
			xSql = xSql & " 人時差異,仕入金額,仕入率,実績客数,実績客単価,対象日,開始日,終了日 "
			xSql = xSql & ") "
			xSql = xSql & "SELECT "
			xSql = xSql & "'" & apstrSessionID & "', "
			xSql = xSql & "'" & apstrSystemDate & "', "
			xSql = xSql & "999999999 AS 企業CD,"
			xSql = xSql & "企業CDL,企業名称L, "
			xSql = xSql & "9999 AS 店舗CD,'総 合 計' AS 店舗名称, "
			xSql = xSql & "企業名称R,週計ﾌﾗｸﾞ,月計ﾌﾗｸﾞ,売上日,表示日付,0 AS 週CD,週番号,曜日,'' 天候, "	
			xSql = xSql & "SUM(予算金額) AS 予算金額,SUM(予算累計金額) AS 予算累計金額, "
			xSql = xSql & "SUM(実績金額) AS 実績金額,SUM(実績累計金額) AS 実績累計金額, "
			xSql = xSql & "SUM(前年実績金額) AS 前年実績金額,SUM(前年実績累計金額) AS 前年実績累計金額, "
			xSql = xSql & "(CASE WHEN SUM(予算金額) = 0 THEN 0 ELSE ROUND((SUM(実績金額) / SUM(予算金額)) * 100,1) END) AS 売上予算比, "
			xSql = xSql & "(CASE WHEN SUM(前年実績金額) = 0 THEN 0 ELSE ROUND((SUM(実績金額) / SUM(前年実績金額)) * 100,1) END) AS 売上前年比, "
			xSql = xSql & "SUM(予算社員労働時間) AS 予算社員労働時間, "
			xSql = xSql & "SUM(予算PA労働時間) AS 予算PA労働時間, "
			xSql = xSql & "SUM(予算労働時間日計) AS 予算労働時間日計, "
			xSql = xSql & "SUM(予算労働時間累計) AS 予算労働時間累計, "
			xSql = xSql & "SUM(実績社員労働時間) AS 実績社員労働時間, "
			xSql = xSql & "SUM(実績PA労働時間) AS 実績PA労働時間, "
			xSql = xSql & "SUM(実績労働時間日計) AS 実績労働時間日計, "
			xSql = xSql & "SUM(実績労働時間累計) AS 実績労働時間累計, "
			xSql = xSql & "(SUM(実績労働時間日計) - SUM(予算労働時間日計)) AS 時間差異, "
			xSql = xSql & "(CASE WHEN SUM(予算労働時間日計) = 0 THEN 0 ELSE SUM(予算金額) / SUM(予算労働時間日計) END) AS 予算人時売上高日計, "
			xSql = xSql & "(CASE WHEN SUM(予算労働時間累計) = 0 THEN 0 ELSE SUM(予算累計金額) / SUM(予算労働時間累計) END) AS 予算人時売上高累計, "
			xSql = xSql & "(CASE WHEN SUM(実績労働時間日計) = 0 THEN 0 ELSE SUM(実績金額) / SUM(実績労働時間日計) END) AS 実績人時売上高日計, "
			xSql = xSql & "(CASE WHEN SUM(実績労働時間累計) = 0 THEN 0 ELSE SUM(実績累計金額) / SUM(実績労働時間累計) END) AS 実績人時売上高累計, "
			xSql = xSql & "(CASE WHEN SUM(実績労働時間日計) = 0 THEN 0 ELSE SUM(実績金額) / SUM(実績労働時間日計) END) - (CASE WHEN SUM(予算労働時間日計) = 0 THEN 0 ELSE SUM(予算金額) / SUM(予算労働時間日計) END) AS 人時差異, "
			xSql = xSql & "SUM(仕入金額) AS 仕入金額, "
			xSql = xSql & "(CASE WHEN SUM(実績金額) = 0 THEN 0 ELSE SUM(仕入金額) / SUM(実績金額) * 100 END) 仕入率, "
			xSql = xSql & "SUM(実績客数) AS 実績客数, "
			xSql = xSql & "(CASE WHEN SUM(実績客数) = 0 THEN 0 ELSE SUM(実績金額) / SUM(実績客数) END) AS 実績客単価, "
			xSql = xSql & "対象日,開始日,終了日 "
			
			xSql = xSql & "FROM SVA_店舗別日次予実表 "
			xSql = xSql & "WHERE SESSIONID = '" & apstrSessionID & "' "
			xSql = xSql & "AND 作成日時 = '" & apstrSystemDate & "' "
			xSql = xSql & "AND ((SVA_店舗別日次予実表.売上日 >= SVA_店舗別日次予実表.開始日 "
			xSql = xSql & "AND SVA_店舗別日次予実表.売上日 <= SVA_店舗別日次予実表.終了日) "
			xSql = xSql & "    OR SVA_店舗別日次予実表.週計ﾌﾗｸﾞ = 1  "
			xSql = xSql & "    OR SVA_店舗別日次予実表.月計ﾌﾗｸﾞ = 1 ) "
			xSql = xSql & "GROUP BY 企業名称R,週計ﾌﾗｸﾞ,月計ﾌﾗｸﾞ,売上日,表示日付,週番号,曜日,対象日,開始日,終了日 " 
			xSql = xSql & ",企業CDL,企業名称L "

			if cfExecSql(xSql) = false then 
				call csOutputLogTxt(err.number, "afSumDataInsert(5)(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
				call asErrorHTML(SQL_NG)
				exit function
			end if		
		end if
	'年間・月次予実表
	else
		'累計データを更新
		xSql = "UPDATE SVA_店舗別日次予実表 SET  "
		xSql = xSql & "予算累計金額     = ABC.予算累計金額, "
		xSql = xSql & "実績累計金額     = ABC.実績累計金額, "
		xSql = xSql & "前年実績累計金額 = ABC.前年実績累計金額, "
		xSql = xSql & "予算労働時間累計 = ABC.予算労働時間累計, "
		xSql = xSql & "実績労働時間累計 = ABC.実績労働時間累計 "

		xSql = xSql & "FROM SVA_店舗別日次予実表 "
		xSql = xSql & "LEFT JOIN  "
		xSql = xSql & "(SELECT "
		xSql = xSql & " 計.企業CD "
		xSql = xSql & ",計.店舗CD "
		xSql = xSql & ",計.集計年月 "
		xSql = xSql & ",SUM(計.予算累計金額) 予算累計金額 "
		xSql = xSql & ",SUM(計.実績累計金額) 実績累計金額 "
		xSql = xSql & ",SUM(計.前年実績累計金額) 前年実績累計金額 "
		xSql = xSql & ",SUM(計.予算労働時間累計) 予算労働時間累計 "
		xSql = xSql & ",SUM(計.実績労働時間累計) 実績労働時間累計 "
		xSql = xSql & ",SUM(計.予算人時売上高累計) 予算人時売上高累計 "
		xSql = xSql & ",SUM(計.実績人時売上高累計) 実績人時売上高累計 "
		
		xSql = xSql & " FROM "
		xSql = xSql & "(SELECT SVA_店舗別日次予実表.企業CD "
		xSql = xSql & ",SVA_店舗別日次予実表.店舗CD"
		xSql = xSql & ",LEFT(SVA_店舗別日次予実表.売上日,7) AS 集計年月"
		xSql = xSql & ",SUM(WK.予算金額) AS 予算累計金額 "
		xSql = xSql & ",SUM(WK.実績金額) AS 実績累計金額 "
		xSql = xSql & ",SUM(WK.前年実績金額) AS 前年実績累計金額 "
		xSql = xSql & ",SUM(WK.予算労働時間日計) AS 予算労働時間累計 "
		xSql = xSql & ",SUM(WK.実績労働時間日計) AS 実績労働時間累計 "
		xSql = xSql & ",SUM(WK.予算人時売上高日計) AS 予算人時売上高累計 "
		xSql = xSql & ",SUM(WK.実績人時売上高日計) AS 実績人時売上高累計 "
		xSql = xSql & "FROM (SELECT * FROM SVA_店舗別日次予実表  "
		xSql = xSql & "			WHERE SVA_店舗別日次予実表.売上日 >= SVA_店舗別日次予実表.開始日 "
		xSql = xSql & "			AND   SVA_店舗別日次予実表.売上日 <= SVA_店舗別日次予実表.終了日 "
		xSql = xSql & "		) SVA_店舗別日次予実表 "
		xSql = xSql & "INNER JOIN (SELECT * FROM SVA_店舗別日次予実表 "
		xSql = xSql & "				WHERE SVA_店舗別日次予実表.売上日 >= SVA_店舗別日次予実表.開始日 "
		xSql = xSql & "				AND   SVA_店舗別日次予実表.売上日 <= SVA_店舗別日次予実表.終了日 "
		xSql = xSql & "		) WK "
		xSql = xSql & "ON  SVA_店舗別日次予実表.企業CD  = WK.企業CD "
		xSql = xSql & "AND SVA_店舗別日次予実表.店舗CD  = WK.店舗CD "
		xSql = xSql & "AND SVA_店舗別日次予実表.売上日 >= WK.売上日 "
		xSql = xSql & " "
		xSql = xSql & "AND SVA_店舗別日次予実表.SESSIONID = WK.SESSIONID "
		xSql = xSql & "AND SVA_店舗別日次予実表.作成日時  = WK.作成日時 "
		xSql = xSql & "AND SVA_店舗別日次予実表.週計ﾌﾗｸﾞ  = WK.週計ﾌﾗｸﾞ "
		xSql = xSql & "AND SVA_店舗別日次予実表.月計ﾌﾗｸﾞ  = WK.月計ﾌﾗｸﾞ "
		xSql = xSql & " "
		xSql = xSql & "WHERE SVA_店舗別日次予実表.SESSIONID = '" & apstrSessionID & "' "
		xSql = xSql & "AND   SVA_店舗別日次予実表.作成日時  = '" & apstrSystemDate & "' "
		xSql = xSql & "AND   SVA_店舗別日次予実表.週計ﾌﾗｸﾞ  = 0 "
		xSql = xSql & "AND   SVA_店舗別日次予実表.月計ﾌﾗｸﾞ  = 0 "
		xSql = xSql & " "
		xSql = xSql & "GROUP BY SVA_店舗別日次予実表.企業CD,SVA_店舗別日次予実表.店舗CD "
		xSql = xSql & ",SVA_店舗別日次予実表.売上日 "
		xSql = xSql & ") 計 "
		xSql = xSql & "GROUP BY 計.企業CD,計.店舗CD,計.集計年月) AS ABC "
		xSql = xSql & "ON  SVA_店舗別日次予実表.企業CD   = ABC.企業CD "
		xSql = xSql & "AND SVA_店舗別日次予実表.店舗CD   = ABC.店舗CD "
		xSql = xSql & "AND LEFT(SVA_店舗別日次予実表.売上日,7) = ABC.集計年月 "
		xSql = xSql & "WHERE SVA_店舗別日次予実表.SESSIONID = '" & apstrSessionID & "' "
		xSql = xSql & "AND   SVA_店舗別日次予実表.作成日時  = '" & apstrSystemDate & "' "
		xSql = xSql & "AND   LEFT(SVA_店舗別日次予実表.売上日,7)   >= LEFT(SVA_店舗別日次予実表.開始日,7) "
		xSql = xSql & "AND   LEFT(SVA_店舗別日次予実表.売上日,7)   <= LEFT(SVA_店舗別日次予実表.終了日,7) "
		if cfExecSql(xSql) = false then 	
			call csOutputLogTxt(err.number, "afSumDataInsert(6)(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			call asErrorHTML(SQL_NG)
			exit function
		end if

		if  apintGoukeiFLG = 1 then
			'企業別合計データを登録
			xSql = "INSERT INTO SVA_店舗別日次予実表( "
			xSql = xSql & "SESSIONID"
			xSql = xSql & ",作成日時"
			xSql = xSql & ",SVA_店舗別日次予実表.企業CD"
			xSql = xSql & ",SVA_店舗別日次予実表.店舗CD"
			xSql = xSql & ",SVA_店舗別日次予実表.店舗名称"
			xSql = xSql & ",SVA_店舗別日次予実表.企業CDL"
			xSql = xSql & ",SVA_店舗別日次予実表.企業名称L "
			xSql = xSql & ",SVA_店舗別日次予実表.企業名称R "
			xSql = xSql & ",売上日"
			xSql = xSql & ",表示日付"
			xSql = xSql & ",予算金額"
			xSql = xSql & ",予算累計金額"
			xSql = xSql & ",実績金額"
			xSql = xSql & ",実績累計金額"
			xSql = xSql & ",前年実績金額"
			xSql = xSql & ",前年実績累計金額"
			xSql = xSql & ",予算社員労働時間 "
			xSql = xSql & ",予算PA労働時間"
			xSql = xSql & ",予算労働時間日計"
			xSql = xSql & ",予算労働時間累計"
			xSql = xSql & ",実績社員労働時間"
			xSql = xSql & ",実績PA労働時間"
			xSql = xSql & ",実績労働時間日計"
			xSql = xSql & ",実績労働時間累計"
			xSql = xSql & ",時間差異"
			xSql = xSql & ",予算人時売上高日計"
			xSql = xSql & ",予算人時売上高累計"
			xSql = xSql & ",実績人時売上高日計"
			xSql = xSql & ",実績人時売上高累計"
			xSql = xSql & ",人時差異"
			xSql = xSql & ",仕入金額"
			xSql = xSql & ",実績客数"
			xSql = xSql & ",実績客単価"
			xSql = xSql & ",対象日"
			xSql = xSql & ",開始日"
			xSql = xSql & ",終了日"
			xSql = xSql & ") "
			xSql = xSql & "SELECT " 
			xSql = xSql & "SESSIONID "									'SESSIONID
			xSql = xSql & ",作成日時 "									'作成日時
			xSql = xSql & ",SVA_店舗別日次予実表.企業CD"	 			'企業CD
			xSql = xSql & ",'9999'"										'店舗CD
			xSql = xSql & ",'企業合計'"									'店舗名
			xSql = xSql & ",SVA_店舗別日次予実表.企業CDL "				'企業CDL
			xSql = xSql & ",SVA_店舗別日次予実表.企業名称L "			'企業名称L
			xSql = xSql & ",SVA_店舗別日次予実表.企業名称R "			'企業名称R
			xSql = xSql & ",SVA_店舗別日次予実表.売上日 "				'売上日
			xSql = xSql & ",'" & apstrTaisyo & "'"						'表示日付(対象月開始として代用）
			xSql = xSql & ",SUM(予算金額)         AS 予算金額 "			'予算金額
			xSql = xSql & ",SUM(予算累計金額)     AS 予算累計金額 "		'予算累計金額
			xSql = xSql & ",SUM(実績金額)         AS 実績金額 "			'実績金額
			xSql = xSql & ",SUM(実績累計金額)     AS 実績累計金額 "		'実績累計金額
			xSql = xSql & ",SUM(前年実績金額)     AS 前年実績金額 "		'前年実績金額
			xSql = xSql & ",SUM(前年実績累計金額) AS 前年実績累計金額 "	'前年実績金額
			xSql = xSql & ",SUM(予算社員労働時間) AS 予算社員労働時間 "	'予算社員労働時間
			xSql = xSql & ",SUM(予算PA労働時間)   AS 予算PA労働時間 "	'予算PA労働時間
			xSql = xSql & ",SUM(予算労働時間日計) AS 予算労働時間日計 "	'予算労働時間日計
			xSql = xSql & ",SUM(予算労働時間累計) AS 予算労働時間累計 "	'予算労働時間累計
			xSql = xSql & ",SUM(実績社員労働時間) AS 実績社員労働時間 "	'実績社員労働時間
			xSql = xSql & ",SUM(実績PA労働時間)   AS 実績PA労働時間 "	'実績PA労働時間
			xSql = xSql & ",SUM(実績労働時間日計) AS 実績労働時間日計 "	'実績労働時間日計
			xSql = xSql & ",SUM(実績労働時間累計) AS 実績労働時間累計 "	'実績労働時間累計
			xSql = xSql & ",SUM(時間差異) AS 時間差異 "					'時間差異
			xSql = xSql & ",SUM(予算人時売上高日計) AS 予算人時売上高日計 "		'予算人時売上高日計
			xSql = xSql & ",SUM(予算人時売上高累計) AS 予算人時売上高累計 "		'予算人時売上高累計
			xSql = xSql & ",SUM(実績人時売上高日計) AS 実績人時売上高日計 "		'実績人時売上高日計
			xSql = xSql & ",SUM(実績人時売上高累計) AS 実績人時売上高累計 "		'実績人時売上高累計
			xSql = xSql & ",SUM(人時差異)   AS 人時差異 "				'人時差異
			xSql = xSql & ",SUM(仕入金額)   AS 仕入金額 "				'仕入金額
			xSql = xSql & ",SUM(実績客数)   AS 実績客数 "				'実績客数
			xSql = xSql & ",SUM(実績客単価) AS 実績客単価 "				'実績客単価
			xSql = xSql & ",対象日 "									'対象日
			xSql = xSql & ",開始日 "									'開始日	
			xSql = xSql & ",終了日 "									'終了日									
			xSql = xSql & "FROM SVA_店舗別日次予実表 "
			xSql = xSql & "WHERE SESSIONID = '" & apstrSessionID & "' "
			xSql = xSql & "AND 作成日時 = '" & apstrSystemDate & "' "

			xSql = xSql & "GROUP BY "
			xSql = xSql & " SVA_店舗別日次予実表.SESSIONID "
			xSql = xSql & ",SVA_店舗別日次予実表.作成日時 "
			xSql = xSql & ",SVA_店舗別日次予実表.企業CD "
			xSql = xSql & ",SVA_店舗別日次予実表.企業CDL "
			xSql = xSql & ",SVA_店舗別日次予実表.企業名称L "
			xSql = xSql & ",SVA_店舗別日次予実表.企業名称R "
			xSql = xSql & ",SVA_店舗別日次予実表.売上日 "
			xSql = xSql & ",SVA_店舗別日次予実表.対象日 "
			xSql = xSql & ",SVA_店舗別日次予実表.開始日 "
			xSql = xSql & ",SVA_店舗別日次予実表.終了日 "
			if cfExecSql(xSql) = false then 	
				call csOutputLogTxt(err.number, "afSumDataInsert(7)(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
				call asErrorHTML(SQL_NG)
				exit function
			end if
		end if

		'比率データを更新
		xSql = "UPDATE SVA_店舗別日次予実表 SET  "
		xSql = xSql & "売上予算比 = (CASE WHEN 予算金額 = 0 THEN 0 ELSE ROUND((実績金額 / 予算金額) * 100,1) END) , "
		xSql = xSql & "売上前年比 = (CASE WHEN 前年実績金額 = 0 THEN 0 ELSE ROUND((実績金額 / 前年実績金額) * 100,1) END) , "
		xSql = xSql & "時間差異 = 実績労働時間日計 - 予算労働時間日計, "
		xSql = xSql & "予算人時売上高日計 = (CASE WHEN ROUND(予算労働時間日計,1) = 0 THEN 0 ELSE ROUND(予算金額     / ROUND(予算労働時間日計,1),0) END), "
		xSql = xSql & "予算人時売上高累計 = (CASE WHEN ROUND(予算労働時間累計,1) = 0 THEN 0 ELSE ROUND(予算累計金額 / ROUND(予算労働時間累計,1),0) END), "
		xSql = xSql & "実績人時売上高日計 = (CASE WHEN ROUND(実績労働時間日計,1) = 0 THEN 0 ELSE ROUND(実績金額     / ROUND(実績労働時間日計,1),0) END), "
		xSql = xSql & "実績人時売上高累計 = (CASE WHEN ROUND(実績労働時間累計,1) = 0 THEN 0 ELSE ROUND(実績累計金額 / ROUND(実績労働時間累計,1),0) END), "
		xSql = xSql & "人時差異 = (CASE WHEN ROUND(実績労働時間日計,1) = 0 THEN 0 ELSE ROUND(実績金額 / ROUND(実績労働時間日計,1),0) END) - (CASE WHEN ROUND(予算労働時間日計,1) = 0 THEN 0 ELSE ROUND(予算金額 / ROUND(予算労働時間日計,1),0) END), "
		xSql = xSql & "仕入率 = (CASE WHEN 実績金額 = 0 THEN 0 ELSE ROUND((仕入金額 / 実績金額) * 100,1) END), "
		xSql = xSql & "実績客単価 = (CASE WHEN 実績客数 = 0 THEN 0 ELSE ROUND(実績金額 / 実績客数,0) END) "
		xSql = xSql & " "
		xSql = xSql & "WHERE SVA_店舗別日次予実表.SESSIONID = '" & apstrSessionID & "' "
		xSql = xSql & "AND   SVA_店舗別日次予実表.作成日時  = '" & apstrSystemDate & "' "
		if cfExecSql(xSql) = false then 		
			call csOutputLogTxt(err.number, "afSumDataInsert(8)(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			call asErrorHTML(SQL_NG)
			exit function
		end if

	end if
	
	'正常終了
	afSumDataInsert = True

end function
%>

<%
Sub asSetOutputKigyo()
'************************************************************************
'*  関数名　　: Sub asSetOutputKigyo() 
'*  版数　　　: 001
'*  機能概要　: 出力対象企業の設定
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/02/10 Ver 001 新規作成 by tamura
'************************************************************************
Dim xKigyoCd 
Dim xIndex
Dim xTenpoTbl

	xKigyoCd = ""
	xIndex = 0

	if Session("PROCID") <> "GAR280" then
		if Request("selKigyoList") = "" or Request("selKigyoList") = 0 then
		'企業選択なし
			if instr(apstrTenpoData,"NOSELECT") <> 0 then
			'店舗選択なし
				xTenpoTbl = split(replace(apstrAllTenpoData,"'",""),",")
			else
			'店舗選択あり
				xTenpoTbl = split(apstrTenpoData,",")
			end if
			for xIndex = 0 to ubound(xTenpoTbl)
				if xKigyoCd <> left(Trim(xTenpoTbl(xIndex)),8) then
					xKigyoCd = left(Trim(xTenpoTbl(xIndex)),8)
					if apstrSelKigyoCd <> "" then
						'GAR281より遷移かつ企業選択なしの場合 0→""に変換
						if apstrSelKigyoCd = "0" then
							apstrSelKigyoCd = ""
						else		
							apstrSelKigyoCd = apstrSelKigyoCd & ","
						end if			
					end if
					apstrSelKigyoCd = apstrSelKigyoCd & xKigyoCd
				end if
			next
			aparrKigyoCdLoopTbl = Split(cstr(apstrSelKigyoCd),",")	
		else
		'企業選択あり
			aparrKigyoCdLoopTbl = split(Request("selKigyoList"),",")
		end if
	else
		aparrKigyoCdLoopTbl = Split(aglngKigyoCd,",")
	end if
	
End Sub
%>

<%
sub asChangeNendo(apstrNendo,apstrKessanM,apstrKessanD,apintNendoFlg,apintGetudoFlg,apstrDateF,apstrDateT)
'************************************************************************
'*  関数名　　: sub asChangeNendo(apstrNendo,apstrKessanM,apstrKessanD,apintNendoFlg,apintGetudoFlg,apstrDateF,apstrDateT)
'*  版数　　　: 001
'*  機能概要　: 年度の開始日付と終了日付を取得
'*  引数　　　: apstrNendo:年度(yyyy),apstrKessanM:決算月(mm), apstrKessanD:決算日(dd),
'*		　　　: apintNendoFlg:年度ﾌﾗｸﾞ, apintGetudoFlg:月度ﾌﾗｸﾞ 
'*  戻り値　　: apstrDateF:開始日付(yyyy/mm/dd), apstrDateT:終了日付(yyyy/mm/dd)
'*  備考　　　:
'*  更新履歴　: 2010/06/29 Ver 001 版数を001とする  by 樋野
'************************************************************************
Dim apstrY
Dim apstrM
Dim apstrD

	apstrY = apstrNendo
		
	if (apstrKessanD = "99") then
		apstrM = right("00" & Datepart("m",Dateadd("m",1,apstrY & "/" & apstrKessanM & "/01")),2)
		apstrD = "01"
	else
		apstrM = right("00" & Datepart("m",apstrY & "/" & apstrKessanM & "/" & apstrKessanD),2)
		apstrD = right("00" & Datepart("d",Dateadd("d",1,apstrY & "/" & apstrM & "/" & apstrKessanD)),2)
	end if
	
	apstrDateF = apstrY & "/" & apstrM & "/" & apstrD
	
	'終了日
	apstrY = Datepart("yyyy",Dateadd("d",-1,Dateadd("yyyy",1,apstrDateF)))
	apstrM = right("00" & Datepart("m",Dateadd("d",-1,Dateadd("yyyy",1,apstrDateF))),2)
	apstrD = right("00" & Datepart("d",Dateadd("d",-1,Dateadd("yyyy",1,apstrDateF))),2)
	
	apstrDateT = apstrY & "/" & apstrM & "/" & apstrD
	
end sub
%>
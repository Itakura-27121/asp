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
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : 明細画面を表示
'*  備考        :
'*  更新履歴    : 2001/04/11 Ver 001 版数を001とする  by 白石
'*              : Rev 9.3.9 ストアド移行＆AR2.0対応 by 鈴木
'*              : Rev 10.4.19 SVF化 by 田坂
'*              : Rev 10.4.22 実績種別に[平均単価]追加 by 田坂
'*              : Rev 10.4.26 FCジー・FCザー・SVR機能追加 by 田坂
'*              : Rev 16.3.14 レスポンス対応 by tamura
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************
%>
<html>
<head>

<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PURCHASE_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

-->
</script>
</head>
<%
Response.Buffer = TRUE 
Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
DIM iWhichRpt

%>
<%
	Dim xSQL
	
	Dim agstrSessionID			'SESSIONID
	Dim agstrSystemDate			'システム日付
		
	Dim aglngKigyoCd			'引継企業CD
	Dim aglngTenpoCd			'引継店舗CD
	Dim aglngShiire				'引継仕入先CD
	Dim agstrShiireFrom			'引継仕入日FROM
	Dim agstrShiireTo			'引継仕入日TO
	Dim agstrKikanDisp			'対象期間表示文字列
	Dim agstrKaishiYM1			'開始年月１
	Dim agstrKaishiYM2			'開始年月２
	Dim agstrKaishiYM3			'開始年月３
	Dim agstrKaishiYM4			'開始年月４
	Dim agstrKaishiYM5			'開始年月５
	Dim agstrKaishiYM6			'開始年月６
	Dim agstrKaishiYM7			'開始年月７
	Dim agstrKaishiYM8			'開始年月８
	Dim agstrKaishiYM9			'開始年月９
	Dim agstrKaishiYM10			'開始年月１０
	Dim agstrKaishiYM11			'開始年月１１
	Dim agstrKaishiYM12			'開始年月１２
	Dim agstrJiseki				'０：金額 １：数量 → 追加
	Dim agstrTani				'０：地区 １：業態
	Dim agstrAll				'０：全指定 １：単一指定
	Dim agstrHonbu				'０：本部 １：店舗
	
	Dim aglngTotalData			'検索データ総数
	Dim agstrTblData()			'検索データ
	Dim agstrResultFlg			'検索結果フラグ
	Dim agstrYoubiFrom
	Dim agstrYoubiTo
	Dim agintHyouji				'表示条件
	Dim agstrMeisai

	Dim agstrSyokuzaiFrom
	Dim agstrSyokuzaiTo
	Dim agstrSyokuzaiNm
	
    Dim apblnFlgOutputSumKigyo		'企業総合計出力フラグ
    Dim apblnFlgOutputSumTenpo		'店舗総合計出力フラグ
    Dim apblnFlgTenpoNoSelect		'店舗選択無しフラグ
    Dim apblnFlgTenpoMultiSelect	'店舗複数選択フラグ

    'ループ処理用変数
    Dim aparrKigyoLoopDataTbl		'企業CDﾙｰﾌﾟの配列
    Dim aparrTenpoCSVLoopDataTbl	'企業CDﾙｰﾌﾟで処理対象となる店舗CDCSVの配列
    Dim apstrLoopKigyoCd			'ﾙｰﾌﾟ処理内企業CD
    Dim apstrLoopTenpoCdCSV			'ﾙｰﾌﾟ処理内店舗CDCSV
    Dim apintKigyoCdLoopCnt			'企業CDﾙｰﾌﾟの件数

	Dim apintStatusCount			'ステータス表示件数
	
	'メイン
	call asMain
	
Sub asMain()


	'セッションチェック
	if not cfSessionChk then exit sub
	
	'帳票作成処理開始ﾒｯｾｰｼﾞ制御関数
'	call csClrRPTSTATUS()
	'帳票作成処理開始ﾒｯｾｰｼﾞ表示
'	call csSetRPTSTATUS()

	'明細表示
	call asMeisaiHTML

end sub
%>

<%
Sub asMeisaiHTML()

'************************************************************************
'*  関数名　　: Sub asMeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/04/11 Ver 001 版数を001とする  by 白石
'*            : Ver 3.12.22 抽出条件追加対応 by toho大森
'*            : Rev 9.3.9 ストアド移行 by 鈴木
'*            : Rev 10.4.19 SVF化 by 田坂
'*            : Rev 10.4.22 実績種別に[平均単価]追加 by 田坂
'*            : Rev 10.4.26 FCジー・FCザー・SVR機能追加 by 田坂
'*            : Rev 16.3.14 レスポンス対応(単価更新処理分けおよびWITH(NOLOCK)追加) by tamura
'************************************************************************
	
	'******変数宣言******
	Dim apstrMonth 
	Dim apstrYear 
	Dim apstrDay 
	Dim Idx
	Dim Idx2
	DIm apstrDate
	DIm apstrBunruicd
	Dim apstrTencd
	Dim apSyuName
	Dim apSyuFlg

	Dim apintDist				'開始終了期間の月数 → 追加

    '帳票表示設定取得関数用
    Dim xstrJoinSql
    Dim xstrItemKigyoCD_L
    Dim xstrItemKigyoNM_L
    Dim xstrItemKigyoDisp_R
    Dim xstrItemTenpoNM

	Dim xIdx				'ﾙｰﾌﾟｶｳﾝﾀ

    on error resume next

'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_H()
	apcntStatus = 20
'☆☆☆　Satus表示　☆☆☆☆

	'データベース接続
	call cfConnectDatabase
	
	'システム日付	
	agstrSystemDate = cfSetDatetime()

	'操作監視履歴(検索開始)
	if PG_KANSHI="ON" then
		call cfSrchWriteLog(false,agstrSystemDate)
	end if

	'******引継データセット******
	'SESSIONID
	agstrSessionID = session.SessionID
	
	'引継企業CD
	aglngKigyoCd = Request("hidKigyoCd")
	
	'引継店舗CD
	aglngTenpoCd = Request("hidTenpoCd")

	'実績種別(0:金額,1:数量) → 追加
	agstrJiseki = Request("radJiseki")
	
	'引継仕入先CD
	if Request("selShiire")<>"NOSELECT" then
		aglngShiire = Request("selShiire")
	else
		aglngShiire = 0
	end if
	
	'集計単位(0:地区,1:業態)
	agstrTani = Request("radTani_T")
	'明細単位(0:店舗,1:部門,2:店舗/部門)
	agstrMeisai = Request("rdoMeisai")
	
	'表示条件		02/04/04	miyagi
	agintHyouji = request("rdoHyouji")

	agstrSyokuzaiFrom = request("txtSyokuzaiCdF")
	agstrSyokuzaiTo = request("txtSyokuzaiCdT")
	agstrSyokuzaiNm = request("txtSyokuzaiNm")
	
	'引継仕入日From
'	if (Request("ShiireFrom_Month") = 12) then
'		agstrShiireFrom = Request("ShiireFrom_Year") & "/01/01" 
'	else
'		apstrMonth = Request("ShiireFrom_Month") + 1
'		apstrMonth = right("00" & apstrMonth,2)
'		apstrYear = Request("ShiireFrom_Year") - 1
'		apstrYear = right("0000" & apstrYear,4)
'		agstrShiireFrom = apstrYear & "/" & apstrMonth & "/01" 
'	end if
	'開始年月の月初日を算出 → 開始終了指定対応
	agstrShiireFrom = Request("ShiireFrom_Year") & "/" & right("00" & Request("ShiireFrom_Month"),2) & "/01"

	'引継曜日From
	agstrYoubiFrom = asGetWeek(agstrShiireFrom)	
	
	'引継仕入日To
'	apstrDate = Request("ShiireFrom_Year") & "/" & Request("ShiireFrom_Month")  & "/01" 
	'終了年月の月末日を算出 → 開始終了指定対応
	apstrDate = Request("ShiireTo_Year") & "/" & right("00" & Request("ShiireTo_Month"),2)  & "/01" 
	apstrDay = dateadd("m",1,apstrDate)				
	apstrDay = dateadd("d",-1,apstrDay)				
	agstrShiireTo = apstrDay 
	
	'引継曜日To		
	agstrYoubiTo = asGetWeek(agstrShiireTo)
	
	'期間表示
	agstrKikanDisp = Request("ShiireFrom_Year") & "年" _
	                 & right("00" & Request("ShiireFrom_Month"),2) & "月" _
	                 & " ～ " _
	                 & Request("ShiireTo_Year") & "年" _
	                 & right("00" & Request("ShiireTo_Month"),2) & "月"
	                 
'	agstrKaishiYM1  = left(agstrShiireFrom,7)
'	agstrKaishiYM2  = left(dateadd("m",1,agstrShiireFrom),7)
'	agstrKaishiYM3  = left(dateadd("m",2,agstrShiireFrom),7)
'	agstrKaishiYM4  = left(dateadd("m",3,agstrShiireFrom),7)
'	agstrKaishiYM5  = left(dateadd("m",4,agstrShiireFrom),7)
'	agstrKaishiYM6  = left(dateadd("m",5,agstrShiireFrom),7)
'	agstrKaishiYM7  = left(dateadd("m",6,agstrShiireFrom),7)
'	agstrKaishiYM8  = left(dateadd("m",7,agstrShiireFrom),7)
'	agstrKaishiYM9  = left(dateadd("m",8,agstrShiireFrom),7)
'	agstrKaishiYM10 = left(dateadd("m",9,agstrShiireFrom),7)
'	agstrKaishiYM11 = left(dateadd("m",10,agstrShiireFrom),7)
'	agstrKaishiYM12 = left(agstrShiireTo,7)

	'開始終了期間の月数 → 追加
	apintDist = DateDiff("m", Request("ShiireFrom_Year") & "/" & right("00" & Request("ShiireFrom_Month"),2) & "/01",_
							  Request("ShiireTo_Year") & "/" & right("00" & Request("ShiireTo_Month"),2) & "/01")

	'月数に応じて年月を算出しセット → 追加
	'まず初期化
	agstrKaishiYM1  = left(agstrShiireFrom,7)
	agstrKaishiYM2  = "0000/00": agstrKaishiYM3  = "0000/00": agstrKaishiYM4  = "0000/00"
	agstrKaishiYM5  = "0000/00": agstrKaishiYM6  = "0000/00": agstrKaishiYM7  = "0000/00"
	agstrKaishiYM8  = "0000/00": agstrKaishiYM9  = "0000/00": agstrKaishiYM10 = "0000/00"
	agstrKaishiYM11 = "0000/00": agstrKaishiYM12 = "0000/00"

	select case apintDist
	case 0		'1か月分
	case 1		'2か月分
		agstrKaishiYM2  = left(dateadd("m",1,agstrShiireFrom),7)
	case 2		'3か月分
		agstrKaishiYM2  = left(dateadd("m",1,agstrShiireFrom),7)
		agstrKaishiYM3  = left(dateadd("m",2,agstrShiireFrom),7)
	case 3		'4か月分
		agstrKaishiYM2  = left(dateadd("m",1,agstrShiireFrom),7)
		agstrKaishiYM3  = left(dateadd("m",2,agstrShiireFrom),7)
		agstrKaishiYM4  = left(dateadd("m",3,agstrShiireFrom),7)
	case 4		'5か月分
		agstrKaishiYM2  = left(dateadd("m",1,agstrShiireFrom),7)
		agstrKaishiYM3  = left(dateadd("m",2,agstrShiireFrom),7)
		agstrKaishiYM4  = left(dateadd("m",3,agstrShiireFrom),7)
		agstrKaishiYM5  = left(dateadd("m",4,agstrShiireFrom),7)
	case 5		'6か月分
		agstrKaishiYM2  = left(dateadd("m",1,agstrShiireFrom),7)
		agstrKaishiYM3  = left(dateadd("m",2,agstrShiireFrom),7)
		agstrKaishiYM4  = left(dateadd("m",3,agstrShiireFrom),7)
		agstrKaishiYM5  = left(dateadd("m",4,agstrShiireFrom),7)
		agstrKaishiYM6  = left(dateadd("m",5,agstrShiireFrom),7)
	case 6		'7か月分
		agstrKaishiYM2  = left(dateadd("m",1,agstrShiireFrom),7)
		agstrKaishiYM3  = left(dateadd("m",2,agstrShiireFrom),7)
		agstrKaishiYM4  = left(dateadd("m",3,agstrShiireFrom),7)
		agstrKaishiYM5  = left(dateadd("m",4,agstrShiireFrom),7)
		agstrKaishiYM6  = left(dateadd("m",5,agstrShiireFrom),7)
		agstrKaishiYM7  = left(dateadd("m",6,agstrShiireFrom),7)
	case 7		'8か月分
		agstrKaishiYM2  = left(dateadd("m",1,agstrShiireFrom),7)
		agstrKaishiYM3  = left(dateadd("m",2,agstrShiireFrom),7)
		agstrKaishiYM4  = left(dateadd("m",3,agstrShiireFrom),7)
		agstrKaishiYM5  = left(dateadd("m",4,agstrShiireFrom),7)
		agstrKaishiYM6  = left(dateadd("m",5,agstrShiireFrom),7)
		agstrKaishiYM7  = left(dateadd("m",6,agstrShiireFrom),7)
		agstrKaishiYM8  = left(dateadd("m",7,agstrShiireFrom),7)
	case 8		'9か月分
		agstrKaishiYM2  = left(dateadd("m",1,agstrShiireFrom),7)
		agstrKaishiYM3  = left(dateadd("m",2,agstrShiireFrom),7)
		agstrKaishiYM4  = left(dateadd("m",3,agstrShiireFrom),7)
		agstrKaishiYM5  = left(dateadd("m",4,agstrShiireFrom),7)
		agstrKaishiYM6  = left(dateadd("m",5,agstrShiireFrom),7)
		agstrKaishiYM7  = left(dateadd("m",6,agstrShiireFrom),7)
		agstrKaishiYM8  = left(dateadd("m",7,agstrShiireFrom),7)
		agstrKaishiYM9  = left(dateadd("m",8,agstrShiireFrom),7)
	case 9		'10か月分
		agstrKaishiYM2  = left(dateadd("m",1,agstrShiireFrom),7)
		agstrKaishiYM3  = left(dateadd("m",2,agstrShiireFrom),7)
		agstrKaishiYM4  = left(dateadd("m",3,agstrShiireFrom),7)
		agstrKaishiYM5  = left(dateadd("m",4,agstrShiireFrom),7)
		agstrKaishiYM6  = left(dateadd("m",5,agstrShiireFrom),7)
		agstrKaishiYM7  = left(dateadd("m",6,agstrShiireFrom),7)
		agstrKaishiYM8  = left(dateadd("m",7,agstrShiireFrom),7)
		agstrKaishiYM9  = left(dateadd("m",8,agstrShiireFrom),7)
		agstrKaishiYM10 = left(dateadd("m",9,agstrShiireFrom),7)
	case 10		'11か月分
		agstrKaishiYM2  = left(dateadd("m",1,agstrShiireFrom),7)
		agstrKaishiYM3  = left(dateadd("m",2,agstrShiireFrom),7)
		agstrKaishiYM4  = left(dateadd("m",3,agstrShiireFrom),7)
		agstrKaishiYM5  = left(dateadd("m",4,agstrShiireFrom),7)
		agstrKaishiYM6  = left(dateadd("m",5,agstrShiireFrom),7)
		agstrKaishiYM7  = left(dateadd("m",6,agstrShiireFrom),7)
		agstrKaishiYM8  = left(dateadd("m",7,agstrShiireFrom),7)
		agstrKaishiYM9  = left(dateadd("m",8,agstrShiireFrom),7)
		agstrKaishiYM10 = left(dateadd("m",9,agstrShiireFrom),7)
		agstrKaishiYM11 = left(dateadd("m",10,agstrShiireFrom),7)
	case 11		'12か月分
		agstrKaishiYM2  = left(dateadd("m",1,agstrShiireFrom),7)
		agstrKaishiYM3  = left(dateadd("m",2,agstrShiireFrom),7)
		agstrKaishiYM4  = left(dateadd("m",3,agstrShiireFrom),7)
		agstrKaishiYM5  = left(dateadd("m",4,agstrShiireFrom),7)
		agstrKaishiYM6  = left(dateadd("m",5,agstrShiireFrom),7)
		agstrKaishiYM7  = left(dateadd("m",6,agstrShiireFrom),7)
		agstrKaishiYM8  = left(dateadd("m",7,agstrShiireFrom),7)
		agstrKaishiYM9  = left(dateadd("m",8,agstrShiireFrom),7)
		agstrKaishiYM10 = left(dateadd("m",9,agstrShiireFrom),7)
		agstrKaishiYM11 = left(dateadd("m",10,agstrShiireFrom),7)
		agstrKaishiYM12 = left(dateadd("m",11,agstrShiireFrom),7)
	end select

'		Response.Write  "ShiireFrom " & agstrShiireFrom & "<BR>"
'		Response.Write  "ShiireTo " & agstrShiireTo & "<BR>"
'		Response.Write  "apintDist " & apintDist & "<BR>"
'		Response.Write  "1 " & agstrKaishiYM1 & "<BR>"
'		Response.Write  "2 " & agstrKaishiYM2 & "<BR>"
'		Response.Write  "3 " & agstrKaishiYM3 & "<BR>"
'		Response.Write  "4 " & agstrKaishiYM4 & "<BR>"
'		Response.Write  "5 " & agstrKaishiYM5 & "<BR>"
'		Response.Write  "6 " & agstrKaishiYM6 & "<BR>"
'		Response.Write  "7 " & agstrKaishiYM7 & "<BR>"
'		Response.Write  "8 " & agstrKaishiYM8 & "<BR>"
'		Response.Write  "9 " & agstrKaishiYM9 & "<BR>"
'		Response.Write  "10 " & agstrKaishiYM10 & "<BR>"
'		Response.Write  "11 " & agstrKaishiYM11 & "<BR>"
'		Response.Write  "12 " & agstrKaishiYM12 & "<BR>"


'	if Request("hidhonbu") = "0" then
'		agstrHonbu = 1		'店舗
'	else
'		agstrHonbu = 0		'本部
'	end if
'
'	apSyuFlg = agstrHonbu
	agstrHonbu = SESSION("WK_COMTYPE")
	apSyuFlg = SESSION("WK_COMTYPE")

	If agstrTani = 0	Then
		apSyuName = "地区"
	Else
		apSyuName = "業態"
	End If
	'******ワークテーブルの作成******

'	店舗ユーザおよび単一店舗または、本部全店舗指定	
	If Request("selDataTenpo")(1) = "NOSELECT" Then
		apstrTencd = "0"
	Else
		If agstrHonbu = 0 Then
			agstrHonbu = 1
		End If
	'	apstrTencd = replace(Request("selDataTenpo"),", ",".")'Request("selDataTenpo")(1)
		apstrTencd = Request("selDataTenpo")
	End If
		
'	単一大分類または、全指定
	If Request("selDataBunrui") = "" Then
'	If Request("selDaibunruiList") = "" Then
		apstrBunruicd = "0"
		agstrAll = 0
	Else
		If Request("selDataBunrui")(1) = "NOSELECT" Then
'		If Request("selDaibunruiList")(1) = "NOSELECT" Then
		    apstrBunruicd = "0"
		    agstrAll = 0
		Else
    		agstrAll = 1
    		apstrBunruicd = Request("selDataBunrui")
		End If
	End If

'Rev 9.3.9
'☆★☆★☆★☆★☆★ストアド移行 － Start☆★☆★☆★☆★☆★
	Dim aglngRecCnt
	Dim strColNameMonTotal	'月計の対象列名
	Dim strNow				'現在の年月日
	
	'現在の年月日を設定
	strNow =  Left(cfSetDatetime(), 10)
	'月計に利用する列名を設定
	If agstrJiseki = "0" or agstrJiseki = "2" Then
		'実績種別 -- 金額または平均単価
		If agstrHonbu = "3" Then
			strColNameMonTotal = "S_仕入月次実績F.仕入実績金額"
		Else
			strColNameMonTotal = "S_仕入月次実績F.店舗仕入実績金額"
		End If
	Else
		'実績種別 -- 数量
		strColNameMonTotal = "S_仕入月次実績F.仕入実績数量"
	End If
	
	'----------------------------------------------
	'　処理対象企業、店舗の設定
	'----------------------------------------------
	If Not afSetOutputKigyoTenpo() Then
		call asErrorHTML(1)
		Exit Sub
	End If

'☆☆☆　Satus表示　☆☆☆☆
	apintStatusCount = Round(20 / (apintKigyoCdLoopCnt + 2))
	if apintStatusCount = 0 then
		apintStatusCount = 1
	end if
	Call csSetPGSTATUS_Bar(apintStatusCount)
'☆☆☆　Satus表示　☆☆☆☆

	'ﾄﾗﾝｻﾞｸｼｮﾝ開始
	objConn.BeginTrans
	
    '----------------------------------------------
    '　企業毎ループでワーク登録処理実行
    '----------------------------------------------
    '▼ 企業毎ループここから ▼▼▼▼
    For xIdx = 0 To (apintKigyoCdLoopCnt - 1)

	    '処理対象企業CD、店舗CDのセット
	    aglngKigyoCd = aparrKigyoLoopDataTbl(xIdx)
	    apstrTencd = aparrTenpoCSVLoopDataTbl(xIdx)

    	'----------------------------------------------
    	'　帳票表示設定を取得
    	'----------------------------------------------
    	If Not cfGetRptDispConf(Session("wk_ComCD"), Session("wk_BrcCD"), Session("wk_ComType"), "MAIN", "企業CD", "店舗CD" _
    						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
    						, xstrItemTenpoNM, False) Then
    		'エラー
    		asErrorHTML(1)
    		call csOutputLogTxt(err.number, "asMeisaiHTML(meisai.asp):" & err.Description, "Error",Session("PROCID"))
    		exit sub
    	End If
    	
    	'*********************************************
    	'              部門単位明細の作成
    	'*********************************************
    	If (agstrMeisai <> "0") Then
    		
    		'SQL文作成
    		xSQL = ""
    		xSQL = xSQL & "INSERT INTO SVS_食材別仕入高推移 "
    	    xSQL = xSQL & "SELECT "
    	    xSQL = xSQL & "      MAIN.SESSIONID "
    	    xSQL = xSQL & "    , MAIN.作成日時 "
    	    xSQL = xSQL & "    , MAIN.企業CD "
    		xSQL = xSQL & "    , " & xstrItemKigyoCD_L & " AS 企業CDL"
    		xSQL = xSQL & "    , " & xstrItemKigyoNM_L & " AS 企業名称L"
    	    xSQL = xSQL & "    , MAIN.出力単位CD "
    	    xSQL = xSQL & "    , MAIN.出力単位名 "
    	    xSQL = xSQL & "    , MAIN.店舗CD "
	        xSQL = xSQL & "    , " & xstrItemTenpoNM & " AS 店舗名"
    		xSQL = xSQL & "    , " & xstrItemKigyoDisp_R & " AS 企業名称R"
    	    xSQL = xSQL & "    , MAIN.部門CD "
    	    xSQL = xSQL & "    , MAIN.部門名 "
    	    xSQL = xSQL & "    , MAIN.大分類CD "
    	    xSQL = xSQL & "    , MAIN.中分類CD "
    	    xSQL = xSQL & "    , MAIN.企業食材CD "
    	    xSQL = xSQL & "    , MAIN.食材名 "
    	    xSQL = xSQL & "    , MAIN.S1 "
    	    xSQL = xSQL & "    , MAIN.S2 "
    	    xSQL = xSQL & "    , MAIN.S3 "
    	    xSQL = xSQL & "    , MAIN.S4 "
    	    xSQL = xSQL & "    , MAIN.S5 "
    	    xSQL = xSQL & "    , MAIN.S6 "
    	    xSQL = xSQL & "    , MAIN.S7 "
    	    xSQL = xSQL & "    , MAIN.S8 "
    	    xSQL = xSQL & "    , MAIN.S9 "
    	    xSQL = xSQL & "    , MAIN.S10 "
    	    xSQL = xSQL & "    , MAIN.S11 "
    	    xSQL = xSQL & "    , MAIN.S12 "
    	    xSQL = xSQL & "    , MAIN.月01 "
    	    xSQL = xSQL & "    , MAIN.月02 "
    	    xSQL = xSQL & "    , MAIN.月03 "
    	    xSQL = xSQL & "    , MAIN.月04 "
    	    xSQL = xSQL & "    , MAIN.月05 "
    	    xSQL = xSQL & "    , MAIN.月06 "
    	    xSQL = xSQL & "    , MAIN.月07 "
    	    xSQL = xSQL & "    , MAIN.月08 "
    	    xSQL = xSQL & "    , MAIN.月09 "
    	    xSQL = xSQL & "    , MAIN.月10 "
    	    xSQL = xSQL & "    , MAIN.月11 "
    	    xSQL = xSQL & "    , MAIN.月12 "
    	    xSQL = xSQL & "    , 0 AS 単価 "
    	    xSQL = xSQL & "    ,'" & apSyuName & "' AS 種別名称 "
    	    xSQL = xSQL & "    , '部門' AS 明細名称 "
    		xSQL = xSQL & "  FROM "
    		'					  **************** MAIN ここから****************
    		xSQL = xSQL & "       (SELECT " & agstrSessionID & " AS SESSIONID"
    		xSQL = xSQL & "             , '" & agstrSystemDate & "' AS 作成日時"
    		xSQL = xSQL & "             , S_仕入月次実績F.企業CD"
    		xSQL = xSQL & "             , WK_出力単位.出力単位CD"
    		xSQL = xSQL & "             , MAX(WK_出力単位.出力単位名称) AS 出力単位名"
    		xSQL = xSQL & "             , S_仕入月次実績F.店舗CD"
    		xSQL = xSQL & "             , MAX(M_店舗.店舗名称) AS 店舗名"
    		xSQL = xSQL & "             , S_仕入月次実績F.部門CD"
    		xSQL = xSQL & "             , MAX(M_部門.部門名称) AS 部門名"
    		xSQL = xSQL & "             , MAX(M_企業食材.大分類CD) AS 大分類CD"
    		xSQL = xSQL & "             , MAX(M_企業食材.中分類CD) AS 中分類CD"
    		xSQL = xSQL & "             , S_仕入月次実績F.企業食材CD"
    		xSQL = xSQL & "             , MAX(M_企業食材.企業食材名称) AS 食材名"
    		'							月計(1～12)
    		IF agstrJiseki = "0" or agstrJiseki = "1" Then
    		'実績種別[金額]または[数量]の時
    		    xSQL = xSQL & "             , SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM1  & "' THEN " & strColNameMonTotal &" ELSE 0 END) AS s1"
    		    xSQL = xSQL & "             , SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM2  & "' THEN " & strColNameMonTotal &" ELSE 0 END) AS s2"
    		    xSQL = xSQL & "             , SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM3  & "' THEN " & strColNameMonTotal &" ELSE 0 END) AS s3"
    		    xSQL = xSQL & "             , SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM4  & "' THEN " & strColNameMonTotal &" ELSE 0 END) AS s4"
    		    xSQL = xSQL & "             , SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM5  & "' THEN " & strColNameMonTotal &" ELSE 0 END) AS s5"
    		    xSQL = xSQL & "             , SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM6  & "' THEN " & strColNameMonTotal &" ELSE 0 END) AS s6"
    		    xSQL = xSQL & "             , SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM7  & "' THEN " & strColNameMonTotal &" ELSE 0 END) AS s7"
    		    xSQL = xSQL & "             , SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM8  & "' THEN " & strColNameMonTotal &" ELSE 0 END) AS s8"
    		    xSQL = xSQL & "             , SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM9  & "' THEN " & strColNameMonTotal &" ELSE 0 END) AS s9"
    		    xSQL = xSQL & "             , SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM10 & "' THEN " & strColNameMonTotal &" ELSE 0 END) AS s10"
    		    xSQL = xSQL & "             , SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM11 & "' THEN " & strColNameMonTotal &" ELSE 0 END) AS s11"
    		    xSQL = xSQL & "             , SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM12 & "' THEN " & strColNameMonTotal &" ELSE 0 END) AS s12"
    		ElseIf agstrJiseki = "2" Then
    		'実績種別[平均単価]の時
    		    xSQL = xSQL & "             , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM1  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM1  & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM1  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS s1"
    		    xSQL = xSQL & "             , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM2  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM2  & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM2  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS s2"
    		    xSQL = xSQL & "             , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM3  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM3  & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM3  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS s3"
    		    xSQL = xSQL & "             , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM4  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM4  & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM4  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS s4"
    		    xSQL = xSQL & "             , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM5  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM5  & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM5  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS s5"
    		    xSQL = xSQL & "             , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM6  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM6  & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM6  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS s6"
    		    xSQL = xSQL & "             , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM7  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM7  & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM7  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS s7"
    		    xSQL = xSQL & "             , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM8  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM8  & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM8  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS s8"
    		    xSQL = xSQL & "             , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM9  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM9  & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM9  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS s9"
    		    xSQL = xSQL & "             , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM10 & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM10 & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM10 & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS s10"
    		    xSQL = xSQL & "             , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM11 & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM11 & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM11 & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS s11"
    		    xSQL = xSQL & "             , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM12 & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM12 & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM12 & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS s12"
    		End If
    		'							月数(1～12)
    		xSQL = xSQL & "             , '" & CInt(Right(agstrKaishiYM1 , 2))  & "' AS 月01"
    		xSQL = xSQL & "             , '" & CInt(Right(agstrKaishiYM2 , 2))  & "' AS 月02"
    		xSQL = xSQL & "             , '" & CInt(Right(agstrKaishiYM3 , 2))  & "' AS 月03"
    		xSQL = xSQL & "             , '" & CInt(Right(agstrKaishiYM4 , 2))  & "' AS 月04"
    		xSQL = xSQL & "             , '" & CInt(Right(agstrKaishiYM5 , 2))  & "' AS 月05"
    		xSQL = xSQL & "             , '" & CInt(Right(agstrKaishiYM6 , 2))  & "' AS 月06"
    		xSQL = xSQL & "             , '" & CInt(Right(agstrKaishiYM7 , 2))  & "' AS 月07"
    		xSQL = xSQL & "             , '" & CInt(Right(agstrKaishiYM8 , 2))  & "' AS 月08"
    		xSQL = xSQL & "             , '" & CInt(Right(agstrKaishiYM9 , 2))  & "' AS 月09"
    		xSQL = xSQL & "             , '" & CInt(Right(agstrKaishiYM10, 2))  & "' AS 月10"
    		xSQL = xSQL & "             , '" & CInt(Right(agstrKaishiYM11, 2))  & "' AS 月11"
    		xSQL = xSQL & "             , '" & CInt(Right(agstrKaishiYM12, 2))  & "' AS 月12"
    		'						==============↓From句↓==============
    		xSQL = xSQL & "          FROM S_仕入月次実績F WITH(NOLOCK) "
    		xSQL = xSQL & "         INNER JOIN"
    		xSQL = xSQL & "               M_店舗 WITH(NOLOCK) "
    		xSQL = xSQL & "            ON S_仕入月次実績F.企業CD = M_店舗.企業CD"
    		xSQL = xSQL & "           AND S_仕入月次実績F.店舗CD = M_店舗.店舗CD"
    		xSQL = xSQL & "         INNER JOIN"
    		xSQL = xSQL & "               M_企業食材 WITH(NOLOCK) "
    		xSQL = xSQL & "            ON S_仕入月次実績F.企業CD = M_企業食材.企業CD"
    		xSQL = xSQL & "           AND S_仕入月次実績F.企業食材CD = M_企業食材.企業食材CD"
    		If agstrTani = "0" Then
    			'出力単位 -- 地区指定時
    			xSQL = xSQL & "     INNER JOIN"
    			xSQL = xSQL & "           (SELECT 企業CD"
    			xSQL = xSQL & "                 , 地区CD   AS 出力単位CD"
    			xSQL = xSQL & "                 , 地区名称 AS 出力単位名称"
    			xSQL = xSQL & "              FROM M_地区 WITH(NOLOCK) "
    			xSQL = xSQL & "           ) WK_出力単位"
    			xSQL = xSQL & "        ON S_仕入月次実績F.企業CD = WK_出力単位.企業CD"
    			xSQL = xSQL & "       AND M_店舗.地区CD = WK_出力単位.出力単位CD"
    		Else
    			'出力単位 -- 業態指定時
    			xSQL = xSQL & "     INNER JOIN"
    			xSQL = xSQL & "           (SELECT 企業CD"
    			xSQL = xSQL & "                 , 業態CD   AS 出力単位CD"
    			xSQL = xSQL & "                 , 業態名称 AS 出力単位名称"
    			xSQL = xSQL & "              FROM M_業態 WITH(NOLOCK) "
    			xSQL = xSQL & "           ) WK_出力単位"
    			xSQL = xSQL & "        ON S_仕入月次実績F.企業CD = WK_出力単位.企業CD"
    			xSQL = xSQL & "       AND M_店舗.業態CD = WK_出力単位.出力単位CD"
    		End If
    		xSQL = xSQL & "          LEFT JOIN"
    		xSQL = xSQL & "               M_部門 WITH(NOLOCK) "
    		xSQL = xSQL & "            ON S_仕入月次実績F.企業CD = M_部門.企業CD"
    		xSQL = xSQL & "           AND S_仕入月次実績F.店舗CD = M_部門.店舗CD"
    		xSQL = xSQL & "           AND S_仕入月次実績F.部門CD = M_部門.部門CD"
    		'						==============↓Where句↓==============
    		'企業CD
    		xSQL = xSQL & "         WHERE S_仕入月次実績F.企業CD = " & aglngKigyoCd
    		'店舗CD
    		If apstrTencd <> "0" Then
    			xSQL = xSQL & "       AND S_仕入月次実績F.店舗CD IN (" & apstrTencd & ")"
    		End If
    		'仕入先CD
    		If aglngShiire <> 0 Then
    			xSQL = xSQL & "       AND S_仕入月次実績F.仕入先CD = " & aglngShiire
    		End If
    		'大分類CD
    		If apstrBunruicd <> "0" Then
    			xSQL = xSQL & "       AND M_企業食材.大分類CD IN (" & apstrBunruicd & ")"
    		End If
    		'仕入年月
    		xSQL = xSQL & "           AND S_仕入月次実績F.仕入年月 >= '" & agstrKaishiYM1 & "'"
    		If agstrKaishiYM12 <> "0000/00" Then
    			xSQL = xSQL & "       AND S_仕入月次実績F.仕入年月 <= '" & agstrKaishiYM12 & "'"
    		ElseIf agstrKaishiYM11 <> "0000/00" Then
    			xSQL = xSQL & "       AND S_仕入月次実績F.仕入年月 <= '" & agstrKaishiYM11 & "'"
    		ElseIf agstrKaishiYM10 <> "0000/00" Then
    			xSQL = xSQL & "       AND S_仕入月次実績F.仕入年月 <= '" & agstrKaishiYM10 & "'"
    		ElseIf agstrKaishiYM9  <> "0000/00" Then
    			xSQL = xSQL & "       AND S_仕入月次実績F.仕入年月 <= '" & agstrKaishiYM9  & "'"
    		ElseIf agstrKaishiYM8  <> "0000/00" Then
    			xSQL = xSQL & "       AND S_仕入月次実績F.仕入年月 <= '" & agstrKaishiYM8  & "'"
    		ElseIf agstrKaishiYM7  <> "0000/00" Then
    			xSQL = xSQL & "       AND S_仕入月次実績F.仕入年月 <= '" & agstrKaishiYM7  & "'"
    		ElseIf agstrKaishiYM6  <> "0000/00" Then
    			xSQL = xSQL & "       AND S_仕入月次実績F.仕入年月 <= '" & agstrKaishiYM6  & "'"
    		ElseIf agstrKaishiYM5  <> "0000/00" Then
    			xSQL = xSQL & "       AND S_仕入月次実績F.仕入年月 <= '" & agstrKaishiYM5  & "'"
    		ElseIf agstrKaishiYM4  <> "0000/00" Then
    			xSQL = xSQL & "       AND S_仕入月次実績F.仕入年月 <= '" & agstrKaishiYM4  & "'"
    		ElseIf agstrKaishiYM3  <> "0000/00" Then
    			xSQL = xSQL & "       AND S_仕入月次実績F.仕入年月 <= '" & agstrKaishiYM3  & "'"
    		ElseIf agstrKaishiYM2  <> "0000/00" Then
    			xSQL = xSQL & "       AND S_仕入月次実績F.仕入年月 <= '" & agstrKaishiYM2  & "'"
    		ElseIf agstrKaishiYM1  <> "0000/00" Then
    			xSQL = xSQL & "       AND S_仕入月次実績F.仕入年月 <= '" & agstrKaishiYM1  & "'"
    		End If
    		'企業食材名称
    		xSQL = xSQL & "           AND M_企業食材.企業食材名称 LIKE '%" & agstrSyokuzaiNm & "%'"
    		'企業食材CD -- From
    		If agstrSyokuzaiFrom <> "" Then
    			xSQL = xSQL & "       AND M_企業食材.企業食材CD >= '" & agstrSyokuzaiFrom & "'" 
    		End If
    		'企業食材CD -- To
    		If agstrSyokuzaiTo <> "" Then
    			xSQL = xSQL & "       AND M_企業食材.企業食材CD <= '" & agstrSyokuzaiTo & "'" 
    		End If
    		'						==============↓GroupBy句↓==============
    		xSQL = xSQL & "         GROUP BY"
    		xSQL = xSQL & "               S_仕入月次実績F.企業CD"
    		xSQL = xSQL & "             , S_仕入月次実績F.店舗CD"
    		xSQL = xSQL & "             , S_仕入月次実績F.部門CD"
    		xSQL = xSQL & "             , S_仕入月次実績F.企業食材CD"
    		xSQL = xSQL & "             , WK_出力単位.出力単位CD"
    		xSQL = xSQL & "       ) MAIN"
    		'					  **************** MAIN ここまで ****************
    	    '帳票表示設定
    	    xSQL = xSQL & xstrJoinSql
    	    
    		'SQL実行
    		objConn.execute xSQL, aglngRecCnt
    		If Err.Number <> 0 Then
    			'エラー時、ログ出力
    			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xSQL, "Error",Session("PROCID"))
    			'ﾛｰﾙﾊﾞｯｸ
    			objConn.RollbackTrans
    			'ﾃﾞｰﾀﾍﾞｰｽ接続解除
    			Call cfCloseDatabase
    			'ｴﾗｰ画面表示
    			asErrorHTML(1)
    			Exit Sub
    		End If
    	End If
    	
    	'*********************************************
    	'              店舗単位明細の作成
    	'*********************************************
    	If (agstrMeisai <> "1") Then
    		
    		'SQL文作成
    		xSQL = ""
    		xSQL = xSQL & "INSERT INTO SVS_食材別仕入高推移 "
    	    xSQL = xSQL & "SELECT "
    	    xSQL = xSQL & "      MAIN.SESSIONID "
    	    xSQL = xSQL & "    , MAIN.作成日時 "
    	    xSQL = xSQL & "    , MAIN.企業CD "
    		xSQL = xSQL & "    , " & xstrItemKigyoCD_L & " AS 企業CDL"
    		xSQL = xSQL & "    , " & xstrItemKigyoNM_L & " AS 企業名称L"
    	    xSQL = xSQL & "    , MAIN.出力単位CD "
    	    xSQL = xSQL & "    , MAIN.出力単位名 "
    	    xSQL = xSQL & "    , MAIN.店舗CD "
	        xSQL = xSQL & "    , " & xstrItemTenpoNM & " AS 店舗名"
    		xSQL = xSQL & "    , " & xstrItemKigyoDisp_R & " AS 企業名称R"
    	    xSQL = xSQL & "    , MAIN.部門CD "
    	    xSQL = xSQL & "    , MAIN.部門名 "
    	    xSQL = xSQL & "    , MAIN.大分類CD "
    	    xSQL = xSQL & "    , MAIN.中分類CD "
    	    xSQL = xSQL & "    , MAIN.企業食材CD "
    	    xSQL = xSQL & "    , MAIN.食材名 "
    	    xSQL = xSQL & "    , MAIN.S1 "
    	    xSQL = xSQL & "    , MAIN.S2 "
    	    xSQL = xSQL & "    , MAIN.S3 "
    	    xSQL = xSQL & "    , MAIN.S4 "
    	    xSQL = xSQL & "    , MAIN.S5 "
    	    xSQL = xSQL & "    , MAIN.S6 "
    	    xSQL = xSQL & "    , MAIN.S7 "
    	    xSQL = xSQL & "    , MAIN.S8 "
    	    xSQL = xSQL & "    , MAIN.S9 "
    	    xSQL = xSQL & "    , MAIN.S10 "
    	    xSQL = xSQL & "    , MAIN.S11 "
    	    xSQL = xSQL & "    , MAIN.S12 "
    	    xSQL = xSQL & "    , MAIN.月01 "
    	    xSQL = xSQL & "    , MAIN.月02 "
    	    xSQL = xSQL & "    , MAIN.月03 "
    	    xSQL = xSQL & "    , MAIN.月04 "
    	    xSQL = xSQL & "    , MAIN.月05 "
    	    xSQL = xSQL & "    , MAIN.月06 "
    	    xSQL = xSQL & "    , MAIN.月07 "
    	    xSQL = xSQL & "    , MAIN.月08 "
    	    xSQL = xSQL & "    , MAIN.月09 "
    	    xSQL = xSQL & "    , MAIN.月10 "
    	    xSQL = xSQL & "    , MAIN.月11 "
    	    xSQL = xSQL & "    , MAIN.月12 "
    	    xSQL = xSQL & "    , 0 AS 単価 "
    	    xSQL = xSQL & "    ,'" & apSyuName & "' AS 種別名称 "
    	    xSQL = xSQL & "    , '店舗' AS 明細名称 "
    		xSQL = xSQL & "  FROM "
    		'					  **************** MAIN ここから****************
    		xSQL = xSQL & "       (SELECT " & agstrSessionID & " AS SESSIONID"
    		xSQL = xSQL & "             , '" & agstrSystemDate & "' AS 作成日時"
    		xSQL = xSQL & "             , S_仕入月次実績F.企業CD"
    		xSQL = xSQL & "             , WK_出力単位.出力単位CD"
    		xSQL = xSQL & "             , MAX(WK_出力単位.出力単位名称) AS 出力単位名"
    		xSQL = xSQL & "             , S_仕入月次実績F.店舗CD"
    		xSQL = xSQL & "             , MAX(M_店舗.店舗名称) AS 店舗名"
    		xSQL = xSQL & "             , 99999 AS 部門CD"
    		xSQL = xSQL & "             , ''    AS 部門名"
    		xSQL = xSQL & "             , MAX(M_企業食材.大分類CD) AS 大分類CD"
    		xSQL = xSQL & "             , MAX(M_企業食材.中分類CD) AS 中分類CD"
    		xSQL = xSQL & "             , S_仕入月次実績F.企業食材CD"
    		xSQL = xSQL & "             , MAX(M_企業食材.企業食材名称) AS 食材名"
    		'							月計(1～12)
    		IF agstrJiseki = "0" or agstrJiseki = "1" Then
    		'実績種別[金額]または[数量]の時
    		    xSQL = xSQL & "             , SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM1  & "' THEN " & strColNameMonTotal &" ELSE 0 END) AS s1"
    		    xSQL = xSQL & "             , SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM2  & "' THEN " & strColNameMonTotal &" ELSE 0 END) AS s2"
    		    xSQL = xSQL & "             , SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM3  & "' THEN " & strColNameMonTotal &" ELSE 0 END) AS s3"
    		    xSQL = xSQL & "             , SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM4  & "' THEN " & strColNameMonTotal &" ELSE 0 END) AS s4"
    		    xSQL = xSQL & "             , SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM5  & "' THEN " & strColNameMonTotal &" ELSE 0 END) AS s5"
    		    xSQL = xSQL & "             , SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM6  & "' THEN " & strColNameMonTotal &" ELSE 0 END) AS s6"
    		    xSQL = xSQL & "             , SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM7  & "' THEN " & strColNameMonTotal &" ELSE 0 END) AS s7"
    		    xSQL = xSQL & "             , SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM8  & "' THEN " & strColNameMonTotal &" ELSE 0 END) AS s8"
    		    xSQL = xSQL & "             , SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM9  & "' THEN " & strColNameMonTotal &" ELSE 0 END) AS s9"
    		    xSQL = xSQL & "             , SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM10 & "' THEN " & strColNameMonTotal &" ELSE 0 END) AS s10"
    		    xSQL = xSQL & "             , SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM11 & "' THEN " & strColNameMonTotal &" ELSE 0 END) AS s11"
    		    xSQL = xSQL & "             , SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM12 & "' THEN " & strColNameMonTotal &" ELSE 0 END) AS s12"
    		ElseIf agstrJiseki = "2" Then
    		'実績種別[平均単価]の時
    		    xSQL = xSQL & "             , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM1  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM1  & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM1  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS s1"
    		    xSQL = xSQL & "             , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM2  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM2  & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM2  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS s2"
    		    xSQL = xSQL & "             , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM3  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM3  & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM3  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS s3"
    		    xSQL = xSQL & "             , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM4  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM4  & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM4  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS s4"
    		    xSQL = xSQL & "             , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM5  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM5  & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM5  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS s5"
    		    xSQL = xSQL & "             , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM6  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM6  & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM6  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS s6"
    		    xSQL = xSQL & "             , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM7  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM7  & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM7  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS s7"
    		    xSQL = xSQL & "             , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM8  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM8  & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM8  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS s8"
    		    xSQL = xSQL & "             , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM9  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM9  & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM9  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS s9"
    		    xSQL = xSQL & "             , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM10 & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM10 & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM10 & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS s10"
    		    xSQL = xSQL & "             , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM11 & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM11 & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM11 & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS s11"
    		    xSQL = xSQL & "             , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM12 & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM12 & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM12 & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS s12"
    		End If
    		'							月数(1～12)
    		xSQL = xSQL & "             , '" & CInt(Right(agstrKaishiYM1 , 2))  & "' AS 月01"
    		xSQL = xSQL & "             , '" & CInt(Right(agstrKaishiYM2 , 2))  & "' AS 月02"
    		xSQL = xSQL & "             , '" & CInt(Right(agstrKaishiYM3 , 2))  & "' AS 月03"
    		xSQL = xSQL & "             , '" & CInt(Right(agstrKaishiYM4 , 2))  & "' AS 月04"
    		xSQL = xSQL & "             , '" & CInt(Right(agstrKaishiYM5 , 2))  & "' AS 月05"
    		xSQL = xSQL & "             , '" & CInt(Right(agstrKaishiYM6 , 2))  & "' AS 月06"
    		xSQL = xSQL & "             , '" & CInt(Right(agstrKaishiYM7 , 2))  & "' AS 月07"
    		xSQL = xSQL & "             , '" & CInt(Right(agstrKaishiYM8 , 2))  & "' AS 月08"
    		xSQL = xSQL & "             , '" & CInt(Right(agstrKaishiYM9 , 2))  & "' AS 月09"
    		xSQL = xSQL & "             , '" & CInt(Right(agstrKaishiYM10, 2))  & "' AS 月10"
    		xSQL = xSQL & "             , '" & CInt(Right(agstrKaishiYM11, 2))  & "' AS 月11"
    		xSQL = xSQL & "             , '" & CInt(Right(agstrKaishiYM12, 2))  & "' AS 月12"
    		'						==============↓From句↓==============
    		xSQL = xSQL & "          FROM S_仕入月次実績F WITH(NOLOCK) "
    		xSQL = xSQL & "         INNER JOIN"
    		xSQL = xSQL & "               M_店舗 WITH(NOLOCK) "
    		xSQL = xSQL & "            ON S_仕入月次実績F.企業CD = M_店舗.企業CD"
    		xSQL = xSQL & "           AND S_仕入月次実績F.店舗CD = M_店舗.店舗CD"
    		xSQL = xSQL & "         INNER JOIN"
    		xSQL = xSQL & "               M_企業食材 WITH(NOLOCK) "
    		xSQL = xSQL & "            ON S_仕入月次実績F.企業CD = M_企業食材.企業CD"
    		xSQL = xSQL & "           AND S_仕入月次実績F.企業食材CD = M_企業食材.企業食材CD"
    		If agstrTani = "0" Then
    			'出力単位 -- 地区指定時
    			xSQL = xSQL & "     INNER JOIN"
    			xSQL = xSQL & "           (SELECT 企業CD"
    			xSQL = xSQL & "                 , 地区CD   AS 出力単位CD"
    			xSQL = xSQL & "                 , 地区名称 AS 出力単位名称"
    			xSQL = xSQL & "              FROM M_地区 WITH(NOLOCK) "
    			xSQL = xSQL & "           ) WK_出力単位"
    			xSQL = xSQL & "        ON S_仕入月次実績F.企業CD = WK_出力単位.企業CD"
    			xSQL = xSQL & "       AND M_店舗.地区CD = WK_出力単位.出力単位CD"
    		Else
    			'出力単位 -- 業態指定時
    			xSQL = xSQL & "     INNER JOIN"
    			xSQL = xSQL & "           (SELECT 企業CD"
    			xSQL = xSQL & "                 , 業態CD   AS 出力単位CD"
    			xSQL = xSQL & "                 , 業態名称 AS 出力単位名称"
    			xSQL = xSQL & "              FROM M_業態 WITH(NOLOCK) "
    			xSQL = xSQL & "           ) WK_出力単位"
    			xSQL = xSQL & "        ON S_仕入月次実績F.企業CD = WK_出力単位.企業CD"
    			xSQL = xSQL & "       AND M_店舗.業態CD = WK_出力単位.出力単位CD"
    		End If
    		'						==============↓Where句↓==============
    		'企業CD
    		xSQL = xSQL & "         WHERE S_仕入月次実績F.企業CD = " & aglngKigyoCd
    		'店舗CD
    		If apstrTencd <> "0" Then
    			xSQL = xSQL & "       AND S_仕入月次実績F.店舗CD IN (" & apstrTencd & ")"
    		End If
    		'仕入先CD
    		If aglngShiire <> 0 Then
    			xSQL = xSQL & "       AND S_仕入月次実績F.仕入先CD = " & aglngShiire
    		End If
    		'大分類CD
    		If apstrBunruicd <> "0" Then
    			xSQL = xSQL & "       AND M_企業食材.大分類CD IN (" & apstrBunruicd & ")"
    		End If
    		'仕入年月
    		xSQL = xSQL & "           AND S_仕入月次実績F.仕入年月 >= '" & agstrKaishiYM1 & "'"
    		If agstrKaishiYM12 <> "0000/00" Then
    			xSQL = xSQL & " AND S_仕入月次実績F.仕入年月 <= '" & agstrKaishiYM12 & "'"
    		ElseIf agstrKaishiYM11 <> "0000/00" Then
    			xSQL = xSQL & " AND S_仕入月次実績F.仕入年月 <= '" & agstrKaishiYM11 & "'"
    		ElseIf agstrKaishiYM10 <> "0000/00" Then
    			xSQL = xSQL & " AND S_仕入月次実績F.仕入年月 <= '" & agstrKaishiYM10 & "'"
    		ElseIf agstrKaishiYM9  <> "0000/00" Then
    			xSQL = xSQL & " AND S_仕入月次実績F.仕入年月 <= '" & agstrKaishiYM9  & "'"
    		ElseIf agstrKaishiYM8  <> "0000/00" Then
    			xSQL = xSQL & " AND S_仕入月次実績F.仕入年月 <= '" & agstrKaishiYM8  & "'"
    		ElseIf agstrKaishiYM7  <> "0000/00" Then
    			xSQL = xSQL & " AND S_仕入月次実績F.仕入年月 <= '" & agstrKaishiYM7  & "'"
    		ElseIf agstrKaishiYM6  <> "0000/00" Then
    			xSQL = xSQL & " AND S_仕入月次実績F.仕入年月 <= '" & agstrKaishiYM6  & "'"
    		ElseIf agstrKaishiYM5  <> "0000/00" Then
    			xSQL = xSQL & " AND S_仕入月次実績F.仕入年月 <= '" & agstrKaishiYM5  & "'"
    		ElseIf agstrKaishiYM4  <> "0000/00" Then
    			xSQL = xSQL & " AND S_仕入月次実績F.仕入年月 <= '" & agstrKaishiYM4  & "'"
    		ElseIf agstrKaishiYM3  <> "0000/00" Then
    			xSQL = xSQL & " AND S_仕入月次実績F.仕入年月 <= '" & agstrKaishiYM3  & "'"
    		ElseIf agstrKaishiYM2  <> "0000/00" Then
    			xSQL = xSQL & " AND S_仕入月次実績F.仕入年月 <= '" & agstrKaishiYM2  & "'"
    		ElseIf agstrKaishiYM1  <> "0000/00" Then
    			xSQL = xSQL & " AND S_仕入月次実績F.仕入年月 <= '" & agstrKaishiYM1  & "'"
    		End If
    		'企業食材名称
    		xSQL = xSQL & "           AND M_企業食材.企業食材名称 LIKE '%" & agstrSyokuzaiNm & "%'"
    		'企業食材CD -- From
    		If agstrSyokuzaiFrom <> "" Then
    			xSQL = xSQL & "       AND M_企業食材.企業食材CD >= '" & agstrSyokuzaiFrom & "'" 
    		End If
    		'企業食材CD -- To
    		If agstrSyokuzaiTo <> "" Then
    			xSQL = xSQL & "       AND M_企業食材.企業食材CD <= '" & agstrSyokuzaiTo & "'" 
    		End If
    		'						==============↓GroupBy句↓==============
    		xSQL = xSQL & "         GROUP BY"
    		xSQL = xSQL & "               S_仕入月次実績F.企業CD"
    		xSQL = xSQL & "             , S_仕入月次実績F.店舗CD"
    		xSQL = xSQL & "             , S_仕入月次実績F.企業食材CD"
    		xSQL = xSQL & "             , WK_出力単位.出力単位CD"
    		xSQL = xSQL & "       ) MAIN"
    		'					  **************** MAIN ここまで****************
    	    '帳票表示設定
    	    xSQL = xSQL & xstrJoinSql
    		
    		'SQL実行
    		objConn.execute xSQL, aglngRecCnt
    		If Err.Number <> 0 Then
    			'エラー時、ログ出力
    			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xSQL, "Error",Session("PROCID"))
    			'ﾛｰﾙﾊﾞｯｸ
    			objConn.RollbackTrans
    			'ﾃﾞｰﾀﾍﾞｰｽ接続解除
    			Call cfCloseDatabase
    			'ｴﾗｰ画面表示
    			asErrorHTML(1)
    			Exit Sub
    		End If
    	End If
    	
		If agstrJiseki = "0" or agstrJiseki = "1" Then
    		'実績種別[金額]または[数量]の時
			xSQL = ""
			xSQL = xSQL & "  UPDATE SVS_食材別仕入高推移 "
			xSQL = xSQL & "  SET 単価 = SUB.単価 "
			xSQL = xSQL & "  FROM SVS_食材別仕入高推移 AS MAIN "

    		xSQL = xSQL & "  LEFT JOIN"
    		xSQL = xSQL & "       (SELECT VM_企業店舗食材.企業CD"
    		xSQL = xSQL & "             , M_店舗.店舗CD"
    		xSQL = xSQL & "             , VM_企業店舗食材.企業食材CD"
    		If agstrHonbu = "4" or Right(Session("PROCID"),1) = 1 Then
    		'店舗又はFCジー
    			xSQL = xSQL & "         , CASE WHEN 新仕入先開始日 > '" & strNow & "'"
    			xSQL = xSQL & "                THEN CASE WHEN 新単価開始日 > '" & strNow & "' THEN 店舗旧売価 ELSE 店舗新売価 END"
    			xSQL = xSQL & "                ELSE CASE WHEN 新新単価開始日 > '" & strNow & "' THEN 店舗旧売価 ELSE 店舗新売価 END"
    			xSQL = xSQL & "            END AS 単価"
    		Else
    			xSQL = xSQL & "         , CASE WHEN 新仕入先開始日 > '" & strNow & "'"
    			xSQL = xSQL & "                THEN CASE WHEN 新単価開始日 > '" & strNow & "' THEN 本部旧売価 ELSE 本部新売価 END"
    			xSQL = xSQL & "                ELSE CASE WHEN 新新単価開始日 > '" & strNow & "' THEN 本部旧売価 ELSE 本部新売価 END"
    			xSQL = xSQL & "            END AS 単価"
    		End If
    		xSQL = xSQL & "          FROM VM_企業店舗食材"
    		xSQL = xSQL & "          LEFT JOIN"
    		xSQL = xSQL & "               M_店舗 WITH(NOLOCK) "
    		xSQL = xSQL & "            ON VM_企業店舗食材.企業CD = M_店舗.企業CD"
    		xSQL = xSQL & "           AND VM_企業店舗食材.店舗CD = M_店舗.店舗CD"
    		xSQL = xSQL & "       ) SUB"
    		xSQL = xSQL & "    ON MAIN.企業CD = SUB.企業CD"
    		xSQL = xSQL & "   AND MAIN.店舗CD = SUB.店舗CD"
    		xSQL = xSQL & "   AND MAIN.食材CD = SUB.企業食材CD"
    		
			xSQL = xSQL & "  WHERE SESSIONID = '" & agstrSessionID & "' "
			xSQL = xSQL & "    AND 作成日時 = '" & agstrSystemDate & "' "
    		xSQL = xSQL & "    AND MAIN.企業CD = " & aglngKigyoCd
    		'SQL実行
    		objConn.execute xSQL, aglngRecCnt
    		If Err.Number <> 0 Then
    			'エラー時、ログ出力
    			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xSQL, "Error",Session("PROCID"))
    			'ﾛｰﾙﾊﾞｯｸ
    			objConn.RollbackTrans
    			'ﾃﾞｰﾀﾍﾞｰｽ接続解除
    			Call cfCloseDatabase
    			'ｴﾗｰ画面表示
    			asErrorHTML(1)
    			Exit Sub
    		End If
		End If
    	
    	'*********************************************
    	'               合計用明細の作成
    	'*********************************************
    	If Request("rdoChiku") = "0" Then
    	'地区計有り
    		'SQL文作成
    	    xSQL =""
    	    xSQL = xSQL & "INSERT INTO SVS_食材別仕入高推移 "
    	    xSQL = xSQL & "SELECT "
    	    xSQL = xSQL & "      SVS_食材別仕入高推移.SESSIONID "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.作成日時 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.企業CD "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.企業CDL "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.企業名称L "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.地区CD "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.地区名 "
    	    xSQL = xSQL & "    , '99999' AS 店舗CD "
    	    xSQL = xSQL & "    , '地区計' AS 店舗名 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.企業名称R "
    	    xSQL = xSQL & "    , '99999' AS 部門CD "
    	    xSQL = xSQL & "    , '地区計' AS 部門名 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.大分類CD "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.中分類CD "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.食材CD "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.食材名称 "
    	    If agstrJiseki = "2" Then
    	    '実績種別[平均単価]
    		    xSQL = xSQL & "    , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM1  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM1  & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM1  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS 月01計"
    		    xSQL = xSQL & "    , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM2  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM2  & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM2  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS 月02計"
    		    xSQL = xSQL & "    , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM3  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM3  & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM3  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS 月03計"
    		    xSQL = xSQL & "    , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM4  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM4  & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM4  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS 月04計"
    		    xSQL = xSQL & "    , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM5  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM5  & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM5  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS 月05計"
    		    xSQL = xSQL & "    , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM6  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM6  & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM6  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS 月06計"
    		    xSQL = xSQL & "    , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM7  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM7  & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM7  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS 月07計"
    		    xSQL = xSQL & "    , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM8  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM8  & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM8  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS 月08計"
    		    xSQL = xSQL & "    , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM9  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM9  & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM9  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS 月09計"
    		    xSQL = xSQL & "    , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM10 & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM10 & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM10 & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS 月10計"
    		    xSQL = xSQL & "    , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM11 & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM11 & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM11 & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS 月11計"
    		    xSQL = xSQL & "    , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM12 & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM12 & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM12 & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS 月12計"
    	    ElseIf (agstrMeisai = "0") or (agstrMeisai = "1") Then
    	    '明細単位が[店舗][部門]
    	        xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月01計) AS 月01計 "
    	        xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月02計) AS 月02計 "
    	        xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月03計) AS 月03計 "
    	        xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月04計) AS 月04計 "
    	        xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月05計) AS 月05計 "
    	        xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月06計) AS 月06計 "
    	        xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月07計) AS 月07計 "
    	        xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月08計) AS 月08計 "
    	        xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月09計) AS 月09計 "
    	        xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月10計) AS 月10計 "
    	        xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月11計) AS 月11計 "
    	        xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月12計) AS 月12計 "
    	    Else
    	    '明細単位が[店舗/部門][無]の時は2重に集計される為、2で割る
    	        xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月01計)/2 AS 月01計 "
    	        xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月02計)/2 AS 月02計 "
    	        xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月03計)/2 AS 月03計 "
    	        xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月04計)/2 AS 月04計 "
    	        xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月05計)/2 AS 月05計 "
    	        xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月06計)/2 AS 月06計 "
    	        xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月07計)/2 AS 月07計 "
    	        xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月08計)/2 AS 月08計 "
    	        xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月09計)/2 AS 月09計 "
    	        xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月10計)/2 AS 月10計 "
    	        xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月11計)/2 AS 月11計 "
    	        xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月12計)/2 AS 月12計 "
    	    End If
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.月01 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.月02 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.月03 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.月04 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.月05 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.月06 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.月07 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.月08 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.月09 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.月10 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.月11 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.月12 "
    	    xSQL = xSQL & "    , AVG(SVS_食材別仕入高推移.単価) AS 単価"
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.種別名称 "
    	    xSQL = xSQL & "    , '" & apSyuName & "' AS 明細名称  "
    	    xSQL = xSQL & "FROM "
    	    xSQL = xSQL & "    SVS_食材別仕入高推移  "
    	    If agstrJiseki = "2" Then
    	    '実績種別[平均単価]
				xSQL = xSQL & "		LEFT JOIN S_仕入月次実績F WITH(NOLOCK)   "
				xSQL = xSQL & "        ON SVS_食材別仕入高推移.企業CD = S_仕入月次実績F.企業CD  "
				xSQL = xSQL & "        AND SVS_食材別仕入高推移.店舗CD = S_仕入月次実績F.店舗CD  "
				xSQL = xSQL & "        AND SVS_食材別仕入高推移.食材CD = S_仕入月次実績F.企業食材CD  "
			End If
    	    xSQL = xSQL & "WHERE "
    	    xSQL = xSQL & "    SVS_食材別仕入高推移.SESSIONID = '" & agstrSessionID & "'  "
    	    xSQL = xSQL & "    AND SVS_食材別仕入高推移.作成日時 = '" & agstrSystemDate & "'  "
    	    xSQL = xSQL & "    AND SVS_食材別仕入高推移.企業CD = " & aglngKigyoCd & " "
    	    xSQL = xSQL & "GROUP BY "
    	    xSQL = xSQL & "    SVS_食材別仕入高推移.SESSIONID "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.作成日時 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.企業CD "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.企業CDL "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.企業名称L "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.地区CD "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.地区名 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.企業名称R "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.大分類CD "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.中分類CD "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.食材CD "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.食材名称 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.月01 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.月02 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.月03 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.月04 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.月05 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.月06 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.月07 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.月08 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.月09 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.月10 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.月11 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.月12 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.種別名称 "
    	
    		'SQL実行
    		objConn.execute xSQL, aglngRecCnt
    		If Err.Number <> 0 Then
    			'エラー時、ログ出力
    			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xSQL, "Error",Session("PROCID"))
    			'ﾛｰﾙﾊﾞｯｸ
    			objConn.RollbackTrans
    			'ﾃﾞｰﾀﾍﾞｰｽ接続解除
    			Call cfCloseDatabase
    			'ｴﾗｰ画面表示
    			asErrorHTML(1)
    			Exit Sub
    		End If
    	End If
    	
    	'*********************************************
    	'              総合計用明細の作成
    	'*********************************************
    	
    	If agintHyouji = "0" and Right(Session("PROCID"), 1) <> 3 Then
    	'総合計[有]かつSVR機能以外
    	'SVR機能の時は重複する食材CD・食材名称をまとめるのでループ外でinsertする
    		'SQL文作成
    		xSQL = ""
    		xSQL = xSQL & "INSERT INTO SVS_食材別仕入高推移 "
    	    xSQL = xSQL & "SELECT"
    	    xSQL = xSQL & "      SVS_食材別仕入高推移.SESSIONID "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.作成日時 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.企業CD "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.企業CDL "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.企業名称L "
    	    xSQL = xSQL & "    , '99999' AS 地区CD "
    	    xSQL = xSQL & "    , '総合計' AS 地区名 "
    	    xSQL = xSQL & "    , '99999' AS 店舗CD "
    	    xSQL = xSQL & "    , '総合計' AS 店舗名 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.企業名称R "
    	    xSQL = xSQL & "    , '99999' AS 部門CD "
    	    xSQL = xSQL & "    , '総合計' AS 部門名 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.大分類CD "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.中分類CD "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.食材CD "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.食材名称 "
    	    If agstrJiseki = "2" Then
    	    '実績種別[平均単価]
    		    xSQL = xSQL & "    , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM1  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM1  & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM1  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS 月01計"
    		    xSQL = xSQL & "    , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM2  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM2  & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM2  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS 月02計"
    		    xSQL = xSQL & "    , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM3  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM3  & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM3  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS 月03計"
    		    xSQL = xSQL & "    , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM4  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM4  & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM4  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS 月04計"
    		    xSQL = xSQL & "    , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM5  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM5  & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM5  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS 月05計"
    		    xSQL = xSQL & "    , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM6  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM6  & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM6  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS 月06計"
    		    xSQL = xSQL & "    , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM7  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM7  & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM7  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS 月07計"
    		    xSQL = xSQL & "    , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM8  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM8  & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM8  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS 月08計"
    		    xSQL = xSQL & "    , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM9  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM9  & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM9  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS 月09計"
    		    xSQL = xSQL & "    , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM10 & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM10 & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM10 & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS 月10計"
    		    xSQL = xSQL & "    , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM11 & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM11 & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM11 & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS 月11計"
    		    xSQL = xSQL & "    , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM12 & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM12 & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM12 & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS 月12計"
    	    ElseIf (agstrMeisai = "0") or (agstrMeisai = "1") Then
    	    '明細単位が[店舗][部門]
    	        xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月01計) AS 月01計 "
    	        xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月02計) AS 月02計 "
    	        xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月03計) AS 月03計 "
    	        xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月04計) AS 月04計 "
    	        xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月05計) AS 月05計 "
    	        xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月06計) AS 月06計 "
    	        xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月07計) AS 月07計 "
    	        xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月08計) AS 月08計 "
    	        xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月09計) AS 月09計 "
    	        xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月10計) AS 月10計 "
    	        xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月11計) AS 月11計 "
    	        xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月12計) AS 月12計 "
    	    Else
    	        '明細単位が[店舗/部門][無]の時は2重に集計される為、2で割る
    	        xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月01計)/2 AS 月01計 "
    	        xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月02計)/2 AS 月02計 "
    	        xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月03計)/2 AS 月03計 "
    	        xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月04計)/2 AS 月04計 "
    	        xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月05計)/2 AS 月05計 "
    	        xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月06計)/2 AS 月06計 "
    	        xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月07計)/2 AS 月07計 "
    	        xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月08計)/2 AS 月08計 "
    	        xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月09計)/2 AS 月09計 "
    	        xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月10計)/2 AS 月10計 "
    	        xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月11計)/2 AS 月11計 "
    	        xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月12計)/2 AS 月12計 "
    	    End If
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.月01 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.月02 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.月03 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.月04 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.月05 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.月06 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.月07 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.月08 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.月09 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.月10 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.月11 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.月12 "
    		xSQL = xSQL & "    , AVG(SVS_食材別仕入高推移.単価) AS 単価"
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.種別名称 "
    	    xSQL = xSQL & "    , '総' AS 明細名称  "
    	    xSQL = xSQL & "FROM "
    	    xSQL = xSQL & "    SVS_食材別仕入高推移  "
    	    If agstrJiseki = "2" Then
    	    '実績種別[平均単価]
				xSQL = xSQL & "		LEFT JOIN S_仕入月次実績F WITH(NOLOCK)   "
				xSQL = xSQL & "        ON SVS_食材別仕入高推移.企業CD = S_仕入月次実績F.企業CD  "
				xSQL = xSQL & "        AND SVS_食材別仕入高推移.店舗CD = S_仕入月次実績F.店舗CD  "
				xSQL = xSQL & "        AND SVS_食材別仕入高推移.食材CD = S_仕入月次実績F.企業食材CD  "
			End If
    	    xSQL = xSQL & "WHERE "
    	    xSQL = xSQL & "    SVS_食材別仕入高推移.SESSIONID = '" & agstrSessionID & "'  "
    	    xSQL = xSQL & "    AND SVS_食材別仕入高推移.作成日時 = '" & agstrSystemDate & "'  "
    	    xSQL = xSQL & "    AND SVS_食材別仕入高推移.企業CD = " & aglngKigyoCd & " "
    	    xSQL = xSQL & "    AND SVS_食材別仕入高推移.店舗CD <> 99999 "
    	    xSQL = xSQL & "GROUP BY "
    	    xSQL = xSQL & "    SVS_食材別仕入高推移.SESSIONID "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.作成日時 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.企業CD "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.企業CDL "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.企業名称L "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.企業名称R "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.大分類CD "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.中分類CD "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.食材CD "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.食材名称 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.月01 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.月02 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.月03 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.月04 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.月05 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.月06 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.月07 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.月08 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.月09 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.月10 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.月11 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.月12 "
    	    xSQL = xSQL & "    , SVS_食材別仕入高推移.種別名称 "
    	
    		'SQL実行
    		objConn.execute xSQL, aglngRecCnt
    		If Err.Number <> 0 Then
    			'エラー時、ログ出力
    			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xSQL, "Error",Session("PROCID"))
    			'ﾛｰﾙﾊﾞｯｸ
    			objConn.RollbackTrans
    			'ﾃﾞｰﾀﾍﾞｰｽ接続解除
    			Call cfCloseDatabase
    			'ｴﾗｰ画面表示
    			asErrorHTML(1)
    			Exit Sub
    		End If
    	End If
    	
    	'*********************************************
    	'        部門単位明細、店舗単位明細の削除
    	'*********************************************
    	'明細単位[無]の時は部門単位明細、店舗単位明細を削除する
    	If (agstrMeisai = "3") and Right(Session("PROCID"), 1) <> 3 Then
    		'SQL文作成
    		xSQL = ""
    	    xSQL = xSQL & "DELETE  "
    	    xSQL = xSQL & "FROM "
    	    xSQL = xSQL & "    SVS_食材別仕入高推移  "
    	    xSQL = xSQL & "WHERE "
    	    xSQL = xSQL & "    SESSIONID = '" & agstrSessionID & "'  "
    	    xSQL = xSQL & "    AND 作成日時 = '" & agstrSystemDate & "'  "
    	    xSQL = xSQL & "    AND 企業CD = " & aglngKigyoCd & " "
    	    xSQL = xSQL & "    AND 店舗CD <> 99999 "
    		
    		'SQL実行
    		objConn.execute xSQL, aglngRecCnt
    		If Err.Number <> 0 Then
    			'エラー時、ログ出力
    			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xSQL, "Error",Session("PROCID"))
    			'ﾛｰﾙﾊﾞｯｸ
    			objConn.RollbackTrans
    			'ﾃﾞｰﾀﾍﾞｰｽ接続解除
    			Call cfCloseDatabase
    			'ｴﾗｰ画面表示
    			asErrorHTML(1)
    			Exit Sub
    		End If
    	End If
    	
'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(apintStatusCount)
'☆☆☆　Satus表示　☆☆☆☆

    Next
    '▲▲▲▲ 企業毎ループここまで ▲▲▲▲
    
	if Right(Session("PROCID"), 1) = 3 then
		'SVR機能の時は総合計内で重複する食材CD・食材名称を一行にまとめる
		If agintHyouji = "0" Then
		'総合計[有]
				
			'SQL文作成
			xSQL = ""
			xSQL = xSQL & "INSERT INTO SVS_食材別仕入高推移 "
			xSQL = xSQL & "SELECT DISTINCT"
			xSQL = xSQL & "      SVS_食材別仕入高推移.SESSIONID "
			xSQL = xSQL & "    , SVS_食材別仕入高推移.作成日時 "
			xSQL = xSQL & "    , 99999999 AS 企業CD "
			xSQL = xSQL & "    , SVS_食材別仕入高推移.企業CDL "
			xSQL = xSQL & "    , SVS_食材別仕入高推移.企業名称L "
			xSQL = xSQL & "    , '99999' AS 地区CD "
			xSQL = xSQL & "    , '総合計' AS 地区名 "
			xSQL = xSQL & "    , '99999' AS 店舗CD "
			xSQL = xSQL & "    , '総合計' AS 店舗名 "
			xSQL = xSQL & "    , SVS_食材別仕入高推移.企業名称R "
			xSQL = xSQL & "    , '99999' AS 部門CD "
			xSQL = xSQL & "    , '総合計' AS 部門名 "
			xSQL = xSQL & "    , '9999' AS 大分類CD "
			xSQL = xSQL & "    , '9999' AS 中分類CD "
			xSQL = xSQL & "    , SVS_食材別仕入高推移.食材CD "
			xSQL = xSQL & "    , SVS_食材別仕入高推移.食材名称 "
			If agstrJiseki = "2" Then
			'実績種別[平均単価]
			    xSQL = xSQL & "    , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM1  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM1  & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM1  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS 月01計"
			    xSQL = xSQL & "    , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM2  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM2  & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM2  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS 月02計"
			    xSQL = xSQL & "    , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM3  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM3  & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM3  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS 月03計"
			    xSQL = xSQL & "    , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM4  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM4  & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM4  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS 月04計"
			    xSQL = xSQL & "    , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM5  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM5  & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM5  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS 月05計"
			    xSQL = xSQL & "    , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM6  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM6  & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM6  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS 月06計"
			    xSQL = xSQL & "    , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM7  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM7  & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM7  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS 月07計"
			    xSQL = xSQL & "    , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM8  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM8  & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM8  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS 月08計"
			    xSQL = xSQL & "    , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM9  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM9  & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM9  & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS 月09計"
			    xSQL = xSQL & "    , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM10 & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM10 & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM10 & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS 月10計"
			    xSQL = xSQL & "    , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM11 & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM11 & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM11 & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS 月11計"
			    xSQL = xSQL & "    , CASE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM12 & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) WHEN 0 THEN 0 ELSE SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM12 & "' THEN " & strColNameMonTotal &" ELSE 0 END)/SUM(CASE WHEN S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM12 & "' THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) END AS 月12計"
			Else
			'実績種別[金額][数量]
			    xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月01計) AS 月01計 "
			    xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月02計) AS 月02計 "
			    xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月03計) AS 月03計 "
			    xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月04計) AS 月04計 "
			    xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月05計) AS 月05計 "
			    xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月06計) AS 月06計 "
			    xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月07計) AS 月07計 "
			    xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月08計) AS 月08計 "
			    xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月09計) AS 月09計 "
			    xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月10計) AS 月10計 "
			    xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月11計) AS 月11計 "
			    xSQL = xSQL & "    , SUM(SVS_食材別仕入高推移.月12計) AS 月12計 "
			End If
			xSQL = xSQL & "    , SVS_食材別仕入高推移.月01 "
			xSQL = xSQL & "    , SVS_食材別仕入高推移.月02 "
			xSQL = xSQL & "    , SVS_食材別仕入高推移.月03 "
			xSQL = xSQL & "    , SVS_食材別仕入高推移.月04 "
			xSQL = xSQL & "    , SVS_食材別仕入高推移.月05 "
			xSQL = xSQL & "    , SVS_食材別仕入高推移.月06 "
			xSQL = xSQL & "    , SVS_食材別仕入高推移.月07 "
			xSQL = xSQL & "    , SVS_食材別仕入高推移.月08 "
			xSQL = xSQL & "    , SVS_食材別仕入高推移.月09 "
			xSQL = xSQL & "    , SVS_食材別仕入高推移.月10 "
			xSQL = xSQL & "    , SVS_食材別仕入高推移.月11 "
			xSQL = xSQL & "    , SVS_食材別仕入高推移.月12 "
			'SVR機能の時、複数企業で同一食材CD,名称の場合の単価は最大値を出す。
			xSQL = xSQL & "    , MAX(SVS_食材別仕入高推移.単価) AS 単価"
			xSQL = xSQL & "    , SVS_食材別仕入高推移.種別名称 "
			xSQL = xSQL & "    , '総' AS 明細名称  "
			xSQL = xSQL & "FROM "
			xSQL = xSQL & "    SVS_食材別仕入高推移  "
			If agstrJiseki = "2" Then
			'実績種別[平均単価]
				xSQL = xSQL & "		LEFT JOIN S_仕入月次実績F WITH(NOLOCK)   "
				xSQL = xSQL & "        ON SVS_食材別仕入高推移.企業CD = S_仕入月次実績F.企業CD  "
				xSQL = xSQL & "        AND SVS_食材別仕入高推移.店舗CD = S_仕入月次実績F.店舗CD  "
				xSQL = xSQL & "        AND SVS_食材別仕入高推移.食材CD = S_仕入月次実績F.企業食材CD  "
			End If
			xSQL = xSQL & "WHERE "
			xSQL = xSQL & "    SVS_食材別仕入高推移.SESSIONID = '" & agstrSessionID & "'  "
			xSQL = xSQL & "    AND SVS_食材別仕入高推移.作成日時 = '" & agstrSystemDate & "'  "
			xSQL = xSQL & "    AND SVS_食材別仕入高推移.店舗CD <> 99999 "
			xSQL = xSQL & "GROUP BY "
			xSQL = xSQL & "    SVS_食材別仕入高推移.SESSIONID "
			xSQL = xSQL & "    , SVS_食材別仕入高推移.作成日時 "
		 	xSQL = xSQL & "    , SVS_食材別仕入高推移.企業CDL "
			xSQL = xSQL & "    , SVS_食材別仕入高推移.企業名称L "
			xSQL = xSQL & "    , SVS_食材別仕入高推移.企業名称R "
			xSQL = xSQL & "    , SVS_食材別仕入高推移.食材CD "
			xSQL = xSQL & "    , SVS_食材別仕入高推移.食材名称 "
			xSQL = xSQL & "    , SVS_食材別仕入高推移.月01 "
			xSQL = xSQL & "    , SVS_食材別仕入高推移.月02 "
			xSQL = xSQL & "    , SVS_食材別仕入高推移.月03 "
			xSQL = xSQL & "    , SVS_食材別仕入高推移.月04 "
			xSQL = xSQL & "    , SVS_食材別仕入高推移.月05 "
			xSQL = xSQL & "    , SVS_食材別仕入高推移.月06 "
			xSQL = xSQL & "    , SVS_食材別仕入高推移.月07 "
			xSQL = xSQL & "    , SVS_食材別仕入高推移.月08 "
			xSQL = xSQL & "    , SVS_食材別仕入高推移.月09 "
			xSQL = xSQL & "    , SVS_食材別仕入高推移.月10 "
			xSQL = xSQL & "    , SVS_食材別仕入高推移.月11 "
			xSQL = xSQL & "    , SVS_食材別仕入高推移.月12 "
			xSQL = xSQL & "    , SVS_食材別仕入高推移.種別名称 "
			xSQL = xSQL & "    , SVS_食材別仕入高推移.明細名称 "
			
			'SQL実行
			objConn.execute xSQL, aglngRecCnt
			If Err.Number <> 0 Then
				'エラー時、ログ出力
				Call csOutputLogtxt(Err.Number, Err.Description & "：" & xSQL, "Error",Session("PROCID"))
				'ﾛｰﾙﾊﾞｯｸ
				objConn.RollbackTrans
				'ﾃﾞｰﾀﾍﾞｰｽ接続解除
				Call cfCloseDatabase
				'ｴﾗｰ画面表示
				asErrorHTML(1)
				Exit Sub
			End If
		End If

		'明細単位[無]の時は部門単位明細、店舗単位明細を削除する
		If (agstrMeisai = "3") Then
			'SQL文作成
			xSQL = ""
		    xSQL = xSQL & "DELETE  "
		    xSQL = xSQL & "FROM "
		    xSQL = xSQL & "    SVS_食材別仕入高推移  "
		    xSQL = xSQL & "WHERE "
		    xSQL = xSQL & "    SESSIONID = '" & agstrSessionID & "'  "
		    xSQL = xSQL & "    AND 作成日時 = '" & agstrSystemDate & "'  "
		    xSQL = xSQL & "    AND 店舗CD <> 99999 "
				
			'SQL実行
			objConn.execute xSQL, aglngRecCnt
			If Err.Number <> 0 Then
				'エラー時、ログ出力
				Call csOutputLogtxt(Err.Number, Err.Description & "：" & xSQL, "Error",Session("PROCID"))
				'ﾛｰﾙﾊﾞｯｸ
				objConn.RollbackTrans
				'ﾃﾞｰﾀﾍﾞｰｽ接続解除
				Call cfCloseDatabase
				'ｴﾗｰ画面表示
				asErrorHTML(1)
				Exit Sub
			End If
		End If
	End If

	'正常終了 -- ｺﾐｯﾄ
	objConn.CommitTrans

    'データベース接続解除
	call cfCloseDatabase
	
	'データチェック	
	call asChkData()

end sub
%>	

<%
Function afSetOutputKigyoTenpo()
'************************************************************************
'*  関数名　　: Function afSetOutputKigyoTenpo() 
'*  版数　　　: 001
'*  機能概要　: 出力対象企業/店舗の設定
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2010/04/26 Rev 10.4.26 FCジー・FCザー・SVR機能追加 by 田坂
'************************************************************************
	Dim xSql
	Dim xIdx
	Dim xJdx
	Dim xintTempCnt
	Dim xarrTempTbl()
	Dim xarrTempTenpos
	Dim xstrReqSelKigyoCSV	'前画面選択企業CDのCSV
	Dim xstrReqSelTenpoCSV	'前画面選択店舗CDのCSV(ｼﾞｰｻﾞｰSVRの場合は企業CD+店舗CD)
	
On Error Resume Next
	
	afSetOutputKigyoTenpo = False
	
	'合計出力フラグ、店舗選択フラグを初期化
	apblnFlgOutputSumKigyo   = False
	apblnFlgOutputSumTenpo   = False
	apblnFlgTenpoNoSelect    = False
	apblnFlgTenpoMultiSelect = False
	
	'前画面入力値を取得
	xstrReqSelKigyoCSV = Replace(CStr(Request("selKigyo")), " ", "")
	xstrReqSelTenpoCSV = Replace(CStr(Request("selDataTenpo")), " ", "")
	If Len(xstrReqSelTenpoCSV) = 0 Then
	    xstrReqSelTenpoCSV = Request("hidselTenpoCd")  '店舗CD
	End If
	
	'店舗選択無しの場合、全店舗分のCSV文字列を取得する
	If InStr(xstrReqSelTenpoCSV, "NOSELECT") <> 0 Then
		apblnFlgTenpoNoSelect  = True
		If Not cfGetTenpoCSV(Session("wk_ComCD"), Session("LogonId"), 0, Right(Session("PROCID"),1), xstrReqSelTenpoCSV, True, True, "", False) Then
			Call csOutputLogTxt(err.number, "asMain(crw.asp):店舗CSV取得ｴﾗｰ", "Error", Session("PROCID"))
			apintError = SQL_NG
			Exit Function
		End If
	Else
		apblnFlgTenpoNoSelect    = False
		apblnFlgTenpoMultiSelect = (InStr(xstrReqSelTenpoCSV, ",") <> 0)
		'各コードをｼﾝｸﾞﾙｸｫｰﾄで囲う(SQL実行時のｵｰﾊﾞｰﾌﾛｰ回避のため)
		xstrReqSelTenpoCSV = "'" & Replace(xstrReqSelTenpoCSV, ",", "','") & "'"
	End If
	
	'表示対象企業・店舗取得
	xSql = ""
	xSql = xSql & "SELECT M_企業.企業CD"
	xSql = xSql & "     , M_店舗.店舗CD"
	xSql = xSql & "  FROM M_企業"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_店舗"
	xSql = xSql & "    ON M_企業.企業CD = M_店舗.企業CD"
	xSql = xSql & " WHERE 1 = 1"
	Select Case Right(Session("PROCID"), 1)
		Case "0"	'★通常機能
			xSql = xSql & "  AND M_企業.企業CD = " & aglngKigyoCd
			xSql = xSql & "  AND M_店舗.店舗CD IN (" & xstrReqSelTenpoCSV & ")"
		Case "1","2"	'★ｼﾞｰ/ｻﾞｰ機能
			If xstrReqSelKigyoCSV <> "0" Then
				'企業選択が有る場合
				xSql = xSql & "  AND M_企業.企業CD = " & xstrReqSelKigyoCSV
			End If
			xSql = xSql & " AND Convert(Numeric,  Right('0000000' + Convert(Varchar, M_店舗.企業CD) ,8)"
			xSql = xSql & "                       + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) ) IN (" & xstrReqSelTenpoCSV & ")"
		Case "3"	'★SVR機能
			xSql = xSql & " AND Convert(Numeric,  Right('0000000' + Convert(Varchar, M_店舗.企業CD) ,8)"
			xSql = xSql & "                       + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) ) IN (" & xstrReqSelTenpoCSV & ")"
	End Select
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       M_企業.企業CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempTbl, False)	
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afSetOutputKigyoTenpo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			apintErrCd = 0
			Exit Function
	End Select
	
	'取得データを企業別に分類しながら配列にセット
	apintKigyoCdLoopCnt = 0
	For xIdx = 0 To (xintTempCnt - 1)
		If xIdx = 0 Then
			'初回時、データセット
			Redim aparrKigyoLoopDataTbl(0)
			Redim aparrTenpoCSVLoopDataTbl(0)
			apintKigyoCdLoopCnt = 1
			aparrKigyoLoopDataTbl(0)    = Trim(CStr(xarrTempTbl(0, 0)))
			aparrTenpoCSVLoopDataTbl(0) = Trim(CStr(xarrTempTbl(1, 0)))
		Else
			'２回目以降、企業ブレイクを監視
			If Trim(CStr(xarrTempTbl(0, xIdx - 1))) <> Trim(CStr(xarrTempTbl(0, xIdx))) Then
				'企業か業態のブレイク時、新たな配列を確保
				Redim Preserve aparrKigyoLoopDataTbl(apintKigyoCdLoopCnt)
				Redim Preserve aparrTenpoCSVLoopDataTbl(apintKigyoCdLoopCnt)
				aparrKigyoLoopDataTbl(apintKigyoCdLoopCnt)    = Trim(CStr(xarrTempTbl(0, xIdx)))
				aparrTenpoCSVLoopDataTbl(apintKigyoCdLoopCnt) = Trim(CStr(xarrTempTbl(1, xIdx)))
				apintKigyoCdLoopCnt = apintKigyoCdLoopCnt + 1
			Else
				'同一企業の場合、店舗CDを追加
				aparrTenpoCSVLoopDataTbl(apintKigyoCdLoopCnt - 1) = aparrTenpoCSVLoopDataTbl(apintKigyoCdLoopCnt - 1) & "," & Trim(CStr(xarrTempTbl(1, xIdx)))
			End If
		End If
	Next
	
	'店舗選択無しの場合、合計フラグの設定を行う
	If apblnFlgTenpoNoSelect Then
		apblnFlgOutputSumKigyo = (apintKigyoCdLoopCnt <> 1)
		apblnFlgOutputSumTenpo = (apintKigyoCdLoopCnt = 1)
	End If
	
	afSetOutputKigyoTenpo = True
End Function
%>

<%
Sub asDataExitHTML()
'************************************************************************
'*  関数名      : Sub asDataExitHTML() 
'*  機能概要    : レポート出力時のHTML文作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2001/04/11 Ver 001 版数を001とする  by 白石
'*              : 2009/03/09 Rev 9.3.9 AR2.0対応 by 鈴木
'*              : 2010/04/19 Rev 10.4.19 SVF化 by 田坂
'*              : 2010/04/26 Rev 10.4.26 FCジー・FCザー・SVR機能追加 by 田坂
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************
    Dim xSql    'SQL文
    Dim xobjSvf '帳票エンジン
    
	xSql =""
	xSql = xSql & "SELECT "
	xSql = xSql & "      * "
	xSql = xSql & "    , 月01計 + 月02計 + 月03計 + 月04計 + 月05計 + 月06計 + 月07計 + 月08計 + 月09計 + 月10計 + 月11計 + 月12計 AS 年計 "
	xSql = xSql & "    , " & agstrTani & "          AS 集計フラグ "
	xSql = xSql & "    , '" & agstrKikanDisp & "'   AS 対象期間 "
	xSql = xSql & "    , CASE  "
	'SVR機能の時は総合計を最後に出す
	If Right(Session("PROCID"), 1) = 3 Then
	'SVR機能
		xSql = xSql & "        WHEN 地区名 = '総合計'"
		xSql = xSql & "        THEN 99999999  "
	End If
	xSql = xSql & "        WHEN 企業CD = " & Session("wk_ComCD")
	xSql = xSql & "        THEN 0  "
	xSql = xSql & "        ELSE 企業CD  "
	xSql = xSql & "        END                      AS 表示順  "
	xSql = xSql & "    , 明細名称 AS 明細名称ヘッダ用 "
	xSql = xSql & "FROM "
	xSql = xSql & "    SVS_食材別仕入高推移  "
	xSql = xSql & "WHERE "
	xSql = xSql & "    SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "    AND 作成日時 ='" & agstrSystemDate & "'"
	xSql = xSql & "ORDER BY "
	xSql = xSql & "    表示順 "
	xSql = xSql & "    , 地区CD "
	xSql = xSql & "    , 店舗CD "
	xSql = xSql & "    , 部門CD "
	xSql = xSql & "    , 大分類CD "
	xSql = xSql & "    , 中分類CD "
	xSql = xSql & "    , 食材CD "

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(apintStatusCount)
'☆☆☆　Satus表示　☆☆☆☆

	'帳票出力
	'★★★★ここから★★★★★
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor

	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gsr110.xml"	'食材別推移表

	'データ抽出SQL
	xobjSvf.pSql = xSql
	
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'直接設定
	xobjSvf.AddItemAssign"仕入日",Request("ShiireFrom_Year") & "年" & Request("ShiireFrom_Month") & "月 ～ " & Request("ShiireTo_Year") & "年" & Request("ShiireTo_Month") & "月"
	xobjSvf.AddItemAssign"実績種別",agstrJiseki
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
%>
<script language="javascript">
<!--
	parent.fraCommand.document.imgPreview.removeAttribute("disabled");
	parent.fraCommand.document.imgPreview.src="../images/preview.gif";
//-->
</script>
<%	
	
	'操作監視履歴(検索終了)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteEndLog(False, agstrSystemDate)
	End If
				
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

	If fname <> "" Then ' 成功
			
		'ActiveX Controlのコードを作成します。
		Call SendActiveXHTML_PDF(False, "parent.fraCommand.afPreview();")
			
	Else '<!-- rptServer.RunReport() 失敗 -->
			
		Call SendRunReportError()
		
	End If
			
	Set rptServer = Nothing

	Call CloseAndCleanup()

	'★★★★ここまで★★★★★

end sub
%>

<%
Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名      : Sub asErrorHTML() 
'*  機能概要    : DBエラー時のHTML文作成
'*  引数        : apintError :エラーの種類
'*  備考        :
'*  更新履歴    :2001/03/30 Ver 001 版数を001とする  by 白石
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************	
Dim apstrMsg  'エラーメッセージ
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

	'エラー分別
	select case apintError
		case 0
			apstrMsg = "検索データはありませんでした"
			'操作監視履歴(検索終了)
			if PG_KANSHI="ON" then
				call cfSrchWriteEndLog(false,agstrSystemDate)
			end if
		case 1
			apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
%>
<script language="javascript">
<!--
	parent.fraCommand.document.imgPreview.removeAttribute("disabled");
	parent.fraCommand.document.imgPreview.src="../images/preview.gif";
//-->
</script>
<%	
	
	'HTML作成
%>
<!--	<body onload="setTimeout('csClrRPTSTATUS()',3000)"> -->
	<body>
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><strong><% = apstrMsg %><strong></font>
	</td></tr>
	</table>
	</center>

	</body>
	</html>
	
<%
end sub
%>
<%
function asGetWeek(pDate)
'************************************************************************
'*  関数名　　: Sub asDataExitHTML() 
'*  版数　　　: 001
'*  機能概要　: 曜日の変換
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/04/11 Ver 001 版数を001とする  by 白石
'************************************************************************
Dim weekNo
	
	weekNo = Weekday(pDate)
	select case weekNo
		case 1
			asGetWeek = "日"
		case 2
			asGetWeek = "月"
		case 3
			asGetWeek = "火"
		case 4
			asGetWeek = "水"
		case 5
			asGetWeek = "木"
		case 6
			asGetWeek = "金"
		case 7
			asGetWeek = "土"
	end select
end function

function asChkData()
'************************************************************************
'*  関数名　　: function asChkData() 
'*  版数　　　: 001
'*  機能概要　:ワークファイルデータ存在チェック
'*  引数　　　: 無し
'*  戻り値　　: 無し 
'*  備考　　　:
'*  更新履歴　: 2001/04/11 Ver 001 版数を001とする  by 白石
'*            : 2010/04/19 Rev 10.4.19 SVF化 by 田坂
'************************************************************************
	Dim Kigyo
	
	'データベース接続
	call cfConnectDatabase

	'SQL文作成
	xStr ="select count(食材CD) from SVS_食材別仕入高推移" 
	xStr = xStr & " where SESSIONID = '" & agstrSessionID & "'"
	xStr = xStr & " AND 作成日時 = '" & agstrSystemDate & "'"
 	objRS.Open xStr,objConn
	if objRS.EOF or objRS(0) = 0 then
		call asErrorHTML(0)
	else
		call asDataExitHTML
	end if
	objRS.Close
	
    'データベース接続解除
	call cfCloseDatabase	

'' del-sta 2006/07/05 by Abe
'	ログ出力	2001/3/23 白石
''	call csInsLog(0,xStr,1,ERR.NUMBER,ERR.DESCRIPTION,True)
'' del-end 2006/07/05 by Abe

end function


%>

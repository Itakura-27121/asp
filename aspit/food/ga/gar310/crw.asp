<%@ Language=VBScript %>
<% option explicit%>
<%
Response.Buffer = TRUE 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->	
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<%
'************************************************************************
'*  ファイル名	: crw.asp
'*  版数			: 001
'*  機能概要		: レポート表示
'*  備考			:
'*  更新履歴　　	: 2004/10/29 Ver 002 POS対応による改版  by 山村
'*  更新履歴　　	: 2005/04/20 Ver 003 売伝データ未存在時不具合対応  by toho大森
'*  更新履歴		: 2010/03/10 Rev 10.3.10 企業・店舗取得共通化(閉店店舗含む)・SVF対応・SVR対応 by tamura
'*  更新履歴		: 2010/05/31 Rev 10.5.31 本日純売上、本日割引券追加 by 田坂
'************************************************************************
%>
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

Dim aplngKigyoCd				'所属企業CD
Dim apstrTenpoCd				'選択店舗CD
Dim apstrAllTenpoCd				'全店舗CD
Dim apstrDateF					'対象日FROM
Dim apstrDateT					'対象日TO
Dim apstrSessionID				'SESSIONID
Dim apstrSysDate				'システム日付

Dim apstrSelKigyoCd				'選択企業CD
'ループ処理用変数
Dim apstrKigyoCdLoop			'ﾙｰﾌﾟ処理内企業CD
Dim aparrKigyoCdLoopTbl			'企業CDﾙｰﾌﾟの配列
Dim apDataNoneFlg				'0 = データあり  ,1 = データなし

	call asMain

Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/09/19 Ver 001 版数を001とする  by 中本
'*  更新履歴　: 2004/10/29 Ver 002 全面改版  by 山村
'************************************************************************
Dim xIdx 'ループインデックス

	'ｾｯｼｮﾝﾁｪｯｸ
	if not cfSessionChk then exit sub
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_H()
	apcntStatus = 20
'☆☆☆　Satus表示　☆☆☆☆

	'DB接続
	if Not(cfConnectDatabase) then
		call asErrorHTML(99)
		exit sub
	end if

	aplngKigyoCd = Session("wk_ComCD")
	apstrSessionID = Session.SessionID
	apstrSysDate = Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")

	apstrTenpoCd = Request("selTenpo")
	
	'店舗選択無しの場合、全店舗分のCSV文字列を取得する
	If InStr(apstrTenpoCd, "NOSELECT") <> 0 Then
		If Not cfGetTenpoCSV(aplngKigyoCd, Session("LogonId"), 0, Right(Session("PROCID"),1), apstrAllTenpoCd, True, True, "", false) Then
			Call csOutputLogTxt(err.number, "asMain(crw.asp):店舗CSV取得ｴﾗｰ", "Error", Session("PROCID"))
			Call asErrorHTML(99)
			Exit sub
		End If
	End If
	
	apDataNoneFlg = 1	'データなしに設定

	'出力対象企業の設定
	call asSetOutputKigyo

	'操作監視履歴(検索開始)
	if PG_KANSHI="ON" then
		call cfSrchWriteLog(false,apstrSysDate)
	end if

	'対象日FROM
	apstrDateF = Request("TaisyoFrom_Year") & "/" & Request("TaisyoFrom_Month") & "/" & Request("TaisyoFrom_Day")
	'対象日TO
	apstrDateT = Request("TaisyoTo_Year") & "/" & Request("TaisyoTo_Month") & "/" & Request("TaisyoTo_Day")
		
	'取得した企業分繰り返す
	for xIdx=0 to ubound(aparrKigyoCdLoopTbl)

		'ループ中の企業CDセット
		apstrKigyoCdLoop = aparrKigyoCdLoopTbl(xIdx)
	
		'ﾃﾞｰﾀ取得
		if Not(afGetData()) then exit sub
	
	next
	
	'データ存在チェック
	if apDataNoneFlg = 1 then
		call asErrorHTML(SQL_DATA_NONE)
		exit sub
	end if
		
	'総合計設定
	if LEFT(apstrTenpoCd,8)="NOSELECT" then
		if afSetTotalData() = false then
			exit sub
		end if
	end if
	
	'合計行作成
	if afSetSumData() = false then
		exit sub
	end if
	
	'帳票出力		
	call afOpenRpt()
	
end sub
%>


<%
Function afGetData
'************************************************************************
'*  関数名　　: afGetData
'*  版数　　　: 001
'*  機能概要　: 対象ﾃﾞｰﾀ取得
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2004/10/29 Ver 001 版数を001とする  by 山村
'*  更新履歴  : 2010/03/10 Rev 10.3.10 SVF対応 by tamura
'*  更新履歴  : 2010/05/31 Rev 10.5.31 本日純売上、本日割引券追加 by 田坂
'************************************************************************
Dim xSql	'SQL
Dim xCnt

'帳票表示設定用-sta
Dim xstrJoinSql				
Dim xstrItemKigyoCD_L
Dim xstrItemKigyoNM_L
Dim xstrItemKigyoCD_R
Dim xstrItemKigyoDisp_R
Dim xstrItemTenpoNM
'帳票表示設定用-end

Dim xTenpo	'出力対象店舗

	afGetData = false
	
	On error Resume Next
	
	'出力対象店舗設定
	xTenpo = ""	
	if instr(apstrTenpoCd,"NOSELECT") <> 0  then
		xTenpo = apstrAllTenpoCd
	else
		xTenpo = apstrTenpoCd
	end if

	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(Trim(CStr(Session("wk_ComCD"))), Trim(CStr(Session("wk_BrcCD"))), Trim(CStr(Session("wk_ComType"))), "WK_TBL", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
		Call csOutputLogTxt(err.number, "afGetData(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",Session("PROCID"))
		call asErrorHTML(SQL_NG)
		Exit Function
	End If

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

'本日売上作成	
	xSql = "INSERT INTO SVA_販売日報 (SESSIONID,作成日時,企業CD,企業CDL,企業名称L,店舗CD,店舗名称,対象日,担当者CD,担当者"
	xSql = xSql & ",天候,印字区分,物品サービス品CD,物品サービス品名称,物品サービス数量"
	xSql = xSql & ",回収ｺｰﾋｰﾁｹｯﾄ,回収DMﾊｶﾞｷ,回収無料試飲券,回収その他販促券"
	xSql = xSql & ",販売ｺｰﾋｰﾁｹｯﾄ販売冊数,販売別注ｷﾞﾌﾄｾｯﾄ数,販売別注ｷﾞﾌﾄｾｯﾄ金額"
	xSql = xSql & ",客数物販,客数喫茶,客数合計"
	xSql = xSql & ",本日物販合計,本日喫茶合計,本日売上合計,本日純売上,本日割引券,本日消費税,本日合計"
	xSql = xSql & ",本日商品券,本日ｸﾚｼﾞｯﾄ,本日送料,本日売掛,本日売掛回収額,本日過不足,本日納金額)"
	
	xSql = xSql & " SELECT '" & apstrSessionID & "','" & apstrSysDate & "',WK_TBL.企業CD "
	xSql = xSql & "     , " & xstrItemKigyoCD_L & " AS 企業CDL"
	xSql = xSql & "     , " & xstrItemKigyoNM_L & " AS 企業名称L"
	xSql = xSql & "     , WK_TBL.店舗CD "
	xSql = xSql & "     , " & xstrItemTenpoNM   & " AS 店舗名称"
	xSql = xSql & " ,対象日"
	xSql = xSql & ",社員CD,氏名,天候,印字区分 "
	xSql = xSql & ",物品サービス品CD "
	xSql = xSql & ",物品サービス品名称"
	xSql = xSql & ",物品サービス数量"
	xSql = xSql & ",回収ｺｰﾋｰﾁｹｯﾄ"
	xSql = xSql & ",回収DMﾊｶﾞｷ"
	xSql = xSql & ",回収無料試飲券"
	xSql = xSql & ",回収その他販促券"
	xSql = xSql & ",販売ｺｰﾋｰﾁｹｯﾄ販売冊数"
	xSql = xSql & ",販売別注ｷﾞﾌﾄｾｯﾄ数"
	xSql = xSql & ",販売別注ｷﾞﾌﾄｾｯﾄ金額"
	xSql = xSql & ",客数物販"
	xSql = xSql & ",客数喫茶"
	xSql = xSql & ",客数合計"
	xSql = xSql & ",本日物販合計"
	xSql = xSql & ",本日喫茶合計"
	xSql = xSql & ",本日売上合計"
	xSql = xSql & ",本日純売上"
	xSql = xSql & ",本日割引券"
	xSql = xSql & ",消費税,合計,商品券,ｸﾚｼﾞｯﾄ売上金額,送料"
	xSql = xSql & ",掛売金額,掛売回収,過不足,銀行入金額 "
	
	xSql = xSql & " FROM ( "
	xSql = xSql & " SELECT TBL_売上F.企業CD "
	xSql = xSql & "     , TBL_売上F.店舗CD "
	if apstrDateF = apstrDateT then
		xSql = xSql & " , '" & format(apstrDateF,"YYYY年MM月DD日") & "' AS 対象日"
	else
		xSql = xSql & " , '" & format(apstrDateF,"YYYY年MM月DD日") & "～" & format(apstrDateT,"YYYY年MM月DD日") & "' AS 対象日"
	end if
	xSql = xSql & ",TBL_会計F.社員CD,M_社員.氏名,天候,1 AS 印字区分 "
	xSql = xSql & ",ISNULL(WK_物品サービス.ﾒﾆｭｰCD,0) AS 物品サービス品CD "
	xSql = xSql & ",ISNULL(WK_物品サービス.ﾒﾆｭｰ名称,'') AS 物品サービス品名称"
	xSql = xSql & ",ISNULL(WK_物品サービス.数量,0) AS 物品サービス数量"
	xSql = xSql & ",IsNull(ｺｰﾋｰﾁｹｯﾄ回収枚数,0) AS 回収ｺｰﾋｰﾁｹｯﾄ"
	xSql = xSql & ",IsNull(DMﾁｹｯﾄ回収枚数,0) AS 回収DMﾊｶﾞｷ"
	xSql = xSql & ",IsNull(無料試飲券回収枚数,0) AS 回収無料試飲券"
	xSql = xSql & ",IsNull(その他販促券回収枚数,0) AS 回収その他販促券"
	xSql = xSql & ",IsNull(ｺｰﾋｰﾁｹｯﾄ販売枚数,0) AS 販売ｺｰﾋｰﾁｹｯﾄ販売冊数"
	xSql = xSql & ",IsNull(別注ｷﾞﾌﾄｾｯﾄ数,0) AS 販売別注ｷﾞﾌﾄｾｯﾄ数"
	xSql = xSql & ",IsNull(別注ｷﾞﾌﾄ金額,0) AS 販売別注ｷﾞﾌﾄｾｯﾄ金額"
	xSql = xSql & ",IsNull(物販客数,0) AS 客数物販"
	xSql = xSql & ",IsNull(喫茶客数,0) AS 客数喫茶"
	xSql = xSql & ",IsNull(物販客数,0) + IsNull(喫茶客数,0) AS 客数合計"
	xSql = xSql & ",IsNull(物販合計,0) AS 本日物販合計"
	xSql = xSql & ",IsNull(喫茶合計,0) AS 本日喫茶合計"
	xSql = xSql & ",IsNull(物販合計,0) + IsNull(喫茶合計,0) AS 本日売上合計"
	xSql = xSql & ",純売上 AS 本日純売上"
	xSql = xSql & ",IsNull(物販合計,0) + IsNull(喫茶合計,0) - 純売上 AS 本日割引券"
	xSql = xSql & ",消費税,純売上 + 消費税 AS 合計,商品券,ｸﾚｼﾞｯﾄ売上金額,送料"
	xSql = xSql & ",掛売金額,掛売回収,過不足,銀行入金額 "

	xSql = xSql & " FROM (SELECT 企業CD,店舗CD,SUM(純売上) 純売上,SUM(消費税) 消費税,SUM(掛売売上金額) 掛売金額,SUM(販促券金額) 商品券"
	xSql = xSql & ",SUM(ｸﾚｼﾞｯﾄ売上金額) ｸﾚｼﾞｯﾄ売上金額,SUM(銀行入金額) 銀行入金額,SUM(過不足) 過不足,SUM(入金金額) 掛売回収"
	if apstrDateF = apstrDateT then
		xSql = xSql & ",天候"
	else
		xSql = xSql & ",9 天候"
	end if	
	xSql = xSql & " FROM A_日別売上F "
    xSql = xSql & " WHERE 企業CD = " & apstrKigyoCdLoop
    if Session("PROCID") <> "GAR310" then
		xSql = xSql & " AND CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, 企業CD) ,8) + Right('000' + CONVERT(VARCHAR, 店舗CD), 4)) IN (" & xTenpo & ")"	
	else
		xSql = xSql & " AND 店舗CD IN (" & xTenpo & ")"	
	end if
	if apstrDateF = apstrDateT then
		xSql = xSql & " AND 売上日='" & apstrDateF & "'"
	else
		xSql = xSql & " AND 売上日 BETWEEN '" & apstrDateF & "' AND '" & apstrDateT & "'"
	end if
    xSql = xSql & " GROUP BY 企業CD,店舗CD"
	if apstrDateF = apstrDateT then
		xSql = xSql & ",天候"
	end if
    xSql = xSql & ") TBL_売上F"
	'店舗ﾏｽﾀJOIN
	xSql = xSql & " LEFT JOIN M_店舗 ON TBL_売上F.企業CD=M_店舗.企業CD AND TBL_売上F.店舗CD=M_店舗.店舗CD"
	'企業ﾏｽﾀJOIN
	xSql = xSql & " LEFT JOIN M_企業 ON TBL_売上F.企業CD=M_企業.企業CD"
    '会計F JOIN(入力社員,送料取得)
	xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD,SUM(送料) 送料"
	if apstrDateF = apstrDateT then
		xSql = xSql & ",社員CD"
	else
		xSql = xSql & ",0 社員CD"
	end if
	xSql = xSql & " FROM A_ｻﾝｴﾊﾞｰ会計F "
    xSql = xSql & " WHERE 企業CD = " & apstrKigyoCdLoop
	if Session("PROCID") <> "GAR310" then
		xSql = xSql & " AND CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, 企業CD) ,8) + Right('000' + CONVERT(VARCHAR, 店舗CD), 4)) IN (" & xTenpo & ")"	
	else
		xSql = xSql & " AND 店舗CD IN (" & xTenpo & ")"	
	end if
	if apstrDateF = apstrDateT then
		xSql = xSql & " AND 売上日='" & apstrDateF & "'"
	else
		xSql = xSql & " AND 売上日 BETWEEN '" & apstrDateF & "' AND '" & apstrDateT & "'"
	end if
	xSql = xSql & " GROUP BY 企業CD,店舗CD"
	if apstrDateF = apstrDateT then
		xSql = xSql & ",社員CD"
	end if
    xSql = xSql & ") TBL_会計F"	
    xSql = xSql & " ON TBL_売上F.企業CD=TBL_会計F.企業CD"	
    xSql = xSql & " AND TBL_売上F.店舗CD=TBL_会計F.店舗CD"	
	xSql = xSql & " LEFT JOIN M_社員"
    xSql = xSql & " ON TBL_会計F.企業CD=M_社員.企業CD"	
    xSql = xSql & " AND TBL_会計F.社員CD=M_社員.社員CD"	
	'物販客数JOIN → 金額追加
	xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD,SUM(客数) 物販客数,SUM(伝票合計金額) 物販合計 FROM A_ｻﾝｴﾊﾞｰ売上伝票HF WHERE 企業CD=" & apstrKigyoCdLoop
	if Session("PROCID") <> "GAR310" then
		xSql = xSql & " AND CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, 企業CD) ,8) + Right('000' + CONVERT(VARCHAR, 店舗CD), 4)) IN (" & xTenpo & ")"	
	else
		xSql = xSql & " AND 店舗CD IN (" & xTenpo & ")"	
	end if
	if apstrDateF = apstrDateT then
		xSql = xSql & " AND 売上日='" & apstrDateF & "'"
	else
		xSql = xSql & " AND 売上日 BETWEEN '" & apstrDateF & "' AND '" & apstrDateT & "'"
	end if
	xSql = xSql & " AND 売上区分=1 GROUP BY 企業CD,店舗CD) TBL_物販客数 " 
	xSql = xSql & " ON TBL_売上F.企業CD=TBL_物販客数.企業CD"
	xSql = xSql & " AND TBL_売上F.店舗CD=TBL_物販客数.店舗CD"
	'喫茶客数JOIN → 金額追加
	xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD,SUM(客数) 喫茶客数,SUM(伝票合計金額) 喫茶合計 FROM A_ｻﾝｴﾊﾞｰ売上伝票HF WHERE 企業CD=" & apstrKigyoCdLoop
	if Session("PROCID") <> "GAR310" then
		xSql = xSql & " AND CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, 企業CD) ,8) + Right('000' + CONVERT(VARCHAR, 店舗CD), 4)) IN (" & xTenpo & ")"	
	else
		xSql = xSql & " AND 店舗CD IN (" & xTenpo & ")"	
	end if
	if apstrDateF = apstrDateT then
		xSql = xSql & " AND 売上日='" & apstrDateF & "'"
	else
		xSql = xSql & " AND 売上日 BETWEEN '" & apstrDateF & "' AND '" & apstrDateT & "'"
	end if
	xSql = xSql & " AND 売上区分=0 GROUP BY 企業CD,店舗CD) TBL_喫茶客数 " 
	xSql = xSql & " ON TBL_売上F.企業CD=TBL_喫茶客数.企業CD"
	xSql = xSql & " AND TBL_売上F.店舗CD=TBL_喫茶客数.店舗CD"
	'日報報告F JOIN(DM回収枚数,ﾁｹｯﾄ回収枚数,ﾁｹｯﾄ販売冊数)
	xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD,SUM(ｺｰﾋｰﾁｹｯﾄ販売枚数) ｺｰﾋｰﾁｹｯﾄ販売枚数,SUM(ｺｰﾋｰﾁｹｯﾄ回収枚数) ｺｰﾋｰﾁｹｯﾄ回収枚数"
	xSql = xSql & ",SUM(DMﾁｹｯﾄ回収枚数) DMﾁｹｯﾄ回収枚数,SUM(別注ｷﾞﾌﾄｾｯﾄ数) 別注ｷﾞﾌﾄｾｯﾄ数,SUM(別注ｷﾞﾌﾄ金額) 別注ｷﾞﾌﾄ金額"
	xSql = xSql & ",SUM(無料試飲券回収枚数) 無料試飲券回収枚数,SUM(その他販促券回収枚数) その他販促券回収枚数"
	xSql = xSql & " FROM A_ｻﾝｴﾊﾞｰ日報報告F "
    xSql = xSql & " WHERE 企業CD = " & apstrKigyoCdLoop
	if Session("PROCID") <> "GAR310" then
		xSql = xSql & " AND CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, 企業CD) ,8) + Right('000' + CONVERT(VARCHAR, 店舗CD), 4)) IN (" & xTenpo & ")"	
	else
		xSql = xSql & " AND 店舗CD IN (" & xTenpo & ")"	
	end if
	if apstrDateF = apstrDateT then
		xSql = xSql & " AND 売上日='" & apstrDateF & "'"
	else
		xSql = xSql & " AND 売上日 BETWEEN '" & apstrDateF & "' AND '" & apstrDateT & "'"
	end if
    xSql = xSql & " GROUP BY 企業CD,店舗CD) TBL_日報報告F"	
    xSql = xSql & " ON TBL_売上F.企業CD=TBL_日報報告F.企業CD"	
    xSql = xSql & " AND TBL_売上F.店舗CD=TBL_日報報告F.店舗CD"
	xSql = xSql & "   LEFT JOIN ( "
	xSql = xSql & "   SELECT  "
	xSql = xSql & "   A_ｻﾝｴﾊﾞｰ売上伝票MF.企業CD, "
	xSql = xSql & "   A_ｻﾝｴﾊﾞｰ売上伝票MF.店舗CD, "
	xSql = xSql & "   A_ｻﾝｴﾊﾞｰ売上伝票MF.ﾒﾆｭｰCD, "
	xSql = xSql & "   A_ｻﾝｴﾊﾞｰ売上伝票MF.ﾒﾆｭｰ名称, "
	xSql = xSql & "   SUM(A_ｻﾝｴﾊﾞｰ売上伝票MF.数量) as 数量   "
	xSql = xSql & "FROM  "
	xSql = xSql & "    "
	xSql = xSql & "   (SELECT *  "
	xSql = xSql & "   FROM  "
	xSql = xSql & "      A_ｻﾝｴﾊﾞｰ売上伝票MF   "
	xSql = xSql & "   WHERE  "
	xSql = xSql & "      A_ｻﾝｴﾊﾞｰ売上伝票MF.企業CD = " & apstrKigyoCdLoop & " AND  "
	if Session("PROCID") <> "GAR310" then
		xSql = xSql & " CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, A_ｻﾝｴﾊﾞｰ売上伝票MF.企業CD) ,8) + Right('000' + CONVERT(VARCHAR, A_ｻﾝｴﾊﾞｰ売上伝票MF.店舗CD), 4)) IN (" & xTenpo & ") AND "	
	else
		xSql = xSql & " A_ｻﾝｴﾊﾞｰ売上伝票MF.店舗CD IN (" & xTenpo & ") AND "	
	end if
	xSql = xSql & "      A_ｻﾝｴﾊﾞｰ売上伝票MF.売上日 BETWEEN '" & apstrDateF & "' AND  "
	xSql = xSql & "      '" & apstrDateT & "' AND  "
	xSql = xSql & "      A_ｻﾝｴﾊﾞｰ売上伝票MF.単価=0  AND  "
	xSql = xSql & "      A_ｻﾝｴﾊﾞｰ売上伝票MF.ﾒﾆｭｰCD<>0) A_ｻﾝｴﾊﾞｰ売上伝票MF LEFT JOIN A_ｻﾝｴﾊﾞｰ売上伝票HF ON  A_ｻﾝｴﾊﾞｰ売上伝票MF.企業CD = A_ｻﾝｴﾊﾞｰ売上伝票HF.企業CD AND  "
	xSql = xSql & "   A_ｻﾝｴﾊﾞｰ売上伝票MF.店舗CD = A_ｻﾝｴﾊﾞｰ売上伝票HF.店舗CD AND  "
	xSql = xSql & "   A_ｻﾝｴﾊﾞｰ売上伝票MF.売上日 = A_ｻﾝｴﾊﾞｰ売上伝票HF.売上日 AND  "
	xSql = xSql & "   A_ｻﾝｴﾊﾞｰ売上伝票MF.伝票時間帯 = A_ｻﾝｴﾊﾞｰ売上伝票HF.伝票時間帯 AND  "
	xSql = xSql & "   A_ｻﾝｴﾊﾞｰ売上伝票MF.連番 = A_ｻﾝｴﾊﾞｰ売上伝票HF.連番  "
	xSql = xSql & "GROUP BY  "
	xSql = xSql & "   A_ｻﾝｴﾊﾞｰ売上伝票MF.企業CD, "
	xSql = xSql & "   A_ｻﾝｴﾊﾞｰ売上伝票MF.店舗CD, "
	xSql = xSql & "   A_ｻﾝｴﾊﾞｰ売上伝票MF.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, "
	xSql = xSql & "   A_ｻﾝｴﾊﾞｰ売上伝票MF.ﾒﾆｭｰ部門CD, "
	xSql = xSql & "   A_ｻﾝｴﾊﾞｰ売上伝票MF.ﾒﾆｭｰCD, "
	xSql = xSql & "   A_ｻﾝｴﾊﾞｰ売上伝票MF.ﾒﾆｭｰ名称 ) WK_物品サービス "
	xSql = xSql & " "
	xSql = xSql & "      ON TBL_売上F.企業CD=WK_物品サービス.企業CD AND  "
	xSql = xSql & "   TBL_売上F.店舗CD=WK_物品サービス.店舗CD  "
	xSql = xSql & " ) WK_TBL "
	xSql = xSql & xstrJoinSql

	xCnt=0	
	objConn.execute xSql,xCnt

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	if err<>0 then
		Call csOutputLogTxt(err.number, "afGetData(crw.asp):本日売上作成時エラー(" & err.Description & ")", "Error",Session("PROCID"))
		call asErrorHTML(99)
		exit Function
	end if

	if xCnt=0 then
		afGetData = true
		exit Function
	end if

	apDataNoneFlg = 0	'データありに設定
	
'メイン(部門毎売上データ)作成		
	xSql = "INSERT INTO SVA_販売日報 (SESSIONID,作成日時,企業CD,企業CDL,企業名称L,店舗CD,店舗名称"
	xSql = xSql & ",対象日,担当者,売上区分,印字区分"
	xSql = xSql & ",ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称,ﾒﾆｭｰCD,ﾒﾆｭｰ名称,ﾒﾆｭｰ単価"
	xSql = xSql & ",通常販売KG,通常販売数量,通常販売金額"
	xSql = xSql & ",特売KG,特売数量,特売金額"
	xSql = xSql & ",合計KG,合計数量,合計金額)"
	xSql = xSql & " SELECT '" & apstrSessionID & "','" & apstrSysDate & "'"
	xSql = xSql & ",WK_TBL.企業CD"	
	xSql = xSql & "     , " & xstrItemKigyoCD_L & " AS 企業CDL"
	xSql = xSql & "     , " & xstrItemKigyoNM_L & " AS 企業名称L"
	xSql = xSql & ",WK_TBL.店舗CD"
	xSql = xSql & "," & xstrItemTenpoNM   & " AS 店舗名称"
	xSql = xSql & ",対象日"
	xSql = xSql & ",担当者,売上区分,印字区分"
	
	xSql = xSql & ",ﾒﾆｭｰ部門CD,ISNULL(ﾒﾆｭｰ部門名称,'') AS ﾒﾆｭｰ部門名称,ﾒﾆｭｰCD,ISNULL(ﾒﾆｭｰ名称,'') AS ﾒﾆｭｰ名称 "
	xSql = xSql & ",ﾒﾆｭｰ単価"
	xSql = xSql & ",通常販売KG"
	xSql = xSql & ",通常販売数量"
	xSql = xSql & ",通常販売金額"
	xSql = xSql & ",特売KG"
	xSql = xSql & ",特売数量"
	xSql = xSql & ",特売金額"
	xSql = xSql & ",合計KG"
	xSql = xSql & ",合計数量"
	xSql = xSql & ",合計金額"
	
	
	xSql = xSql & " FROM ("
	xSql = xSql & " SELECT TBL_売上F.企業CD"	
	xSql = xSql & ",TBL_売上F.店舗CD"
	if apstrDateF = apstrDateT then
		xSql = xSql & " , '" & format(apstrDateF,"YYYY年MM月DD日") & "' AS 対象日"
	else
		xSql = xSql & " , '" & format(apstrDateF,"YYYY年MM月DD日") & "～" & format(apstrDateT,"YYYY年MM月DD日") & "' AS 対象日"
	end if
	xSql = xSql & ",'' AS 担当者,売上区分,0 AS 印字区分"
	
	xSql = xSql & ",ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称,CASE WHEN ﾒﾆｭｰCD=0 THEN 99999999 ELSE ﾒﾆｭｰCD END AS ﾒﾆｭｰCD,ﾒﾆｭｰ名称"
	xSql = xSql & ",(CASE WHEN (SUM(数量) + SUM(特売数量)) = 0 THEN 0 ELSE (SUM(金額) + SUM(特売金額))/(SUM(数量) + SUM(特売数量))END) AS ﾒﾆｭｰ単価"
	xSql = xSql & ",SUM(内容量)/1000 AS 通常販売KG"
	xSql = xSql & ",SUM(数量) AS 通常販売数量"
	xSql = xSql & ",SUM(金額) AS 通常販売金額"
	xSql = xSql & ",SUM(特売内容量)/1000 AS 特売KG"
	xSql = xSql & ",SUM(特売数量) AS 特売数量"
	xSql = xSql & ",SUM(特売金額) AS 特売金額"
	xSql = xSql & ",SUM(内容量)/1000 + SUM(特売内容量)/1000 AS 合計KG"
	xSql = xSql & ",SUM(数量) + SUM(特売数量) AS 合計数量"
	xSql = xSql & ",SUM(金額) + SUM(特売金額) AS 合計金額"
	
	xSql = xSql & " FROM"
	xSql = xSql & " (SELECT TBL_通常MF.企業CD,TBL_通常MF.店舗CD"
	xSql = xSql & " ,TBL_通常MF.ﾒﾆｭｰ部門CD,TBL_通常MF.ﾒﾆｭｰ部門名称,TBL_通常MF.ﾒﾆｭｰCD,TBL_通常MF.ﾒﾆｭｰ名称,TBL_通常HF.売上区分"
	xSql = xSql & " ,TBL_通常MF.数量+TBL_通常MF.数量*TBL_通常MF.増量 数量,TBL_通常MF.内容量,TBL_通常MF.金額,0 特売数量,0 特売内容量,0 特売金額"
	xSql = xSql & "  FROM (SELECT * FROM A_ｻﾝｴﾊﾞｰ売上伝票MF WHERE 企業CD=" & apstrKigyoCdLoop
	if Session("PROCID") <> "GAR310" then
		xSql = xSql & " AND CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, 企業CD) ,8) + Right('000' + CONVERT(VARCHAR, 店舗CD), 4)) IN (" & xTenpo & ")"	
	else
		xSql = xSql & " AND 店舗CD IN (" & xTenpo & ")"	
	end if
	if apstrDateF = apstrDateT then
		xSql = xSql & " AND 売上日='" & apstrDateF & "') TBL_通常MF"
	else
		xSql = xSql & " AND 売上日 BETWEEN '" & apstrDateF & "' AND '" & apstrDateT & "') TBL_通常MF"
	end if
	xSql = xSql & " LEFT JOIN A_ｻﾝｴﾊﾞｰ売上伝票HF TBL_通常HF"
	xSql = xSql & " ON TBL_通常MF.企業CD = TBL_通常HF.企業CD" 
	xSql = xSql & " AND TBL_通常MF.店舗CD = TBL_通常HF.店舗CD" 
	xSql = xSql & " AND TBL_通常MF.売上日 = TBL_通常HF.売上日" 
	xSql = xSql & " AND TBL_通常MF.伝票時間帯 = TBL_通常HF.伝票時間帯" 
	xSql = xSql & " AND TBL_通常MF.連番 = TBL_通常HF.連番"  
	xSql = xSql & " WHERE TBL_通常HF.入力方法=0"

	xSql = xSql & " UNION ALL SELECT TBL_特売MF.企業CD,TBL_特売MF.店舗CD"
	xSql = xSql & " ,TBL_特売MF.ﾒﾆｭｰ部門CD,TBL_特売MF.ﾒﾆｭｰ部門名称,TBL_特売MF.ﾒﾆｭｰCD,TBL_特売MF.ﾒﾆｭｰ名称,TBL_特売HF.売上区分"
	xSql = xSql & " ,0,0,0,TBL_特売MF.数量+TBL_特売MF.数量*TBL_特売MF.増量 特売数量,TBL_特売MF.内容量,TBL_特売MF.金額"
	xSql = xSql & "  FROM (SELECT * FROM A_ｻﾝｴﾊﾞｰ売上伝票MF WHERE 企業CD=" & apstrKigyoCdLoop
	if Session("PROCID") <> "GAR310" then
		xSql = xSql & " AND CONVERT(NUMERIC,Right('0000000' + CONVERT(VARCHAR, 企業CD) ,8) + Right('000' + CONVERT(VARCHAR, 店舗CD), 4)) IN (" & xTenpo & ")"	
	else
		xSql = xSql & " AND 店舗CD IN (" & xTenpo & ")"	
	end if
	if apstrDateF = apstrDateT then
		xSql = xSql & " AND 売上日='" & apstrDateF & "') TBL_特売MF"
	else
		xSql = xSql & " AND 売上日 BETWEEN '" & apstrDateF & "' AND '" & apstrDateT & "') TBL_特売MF"
	end if
	xSql = xSql & " LEFT JOIN A_ｻﾝｴﾊﾞｰ売上伝票HF TBL_特売HF"
	xSql = xSql & " ON TBL_特売MF.企業CD = TBL_特売HF.企業CD" 
	xSql = xSql & " AND TBL_特売MF.店舗CD = TBL_特売HF.店舗CD" 
	xSql = xSql & " AND TBL_特売MF.売上日 = TBL_特売HF.売上日" 
	xSql = xSql & " AND TBL_特売MF.伝票時間帯 = TBL_特売HF.伝票時間帯" 
	xSql = xSql & " AND TBL_特売MF.連番 = TBL_特売HF.連番"  
	xSql = xSql & " WHERE TBL_特売HF.入力方法=1) TBL_売上F "
	xSql = xSql & " WHERE 売上区分 = 1 "
	xSql = xSql & " GROUP BY TBL_売上F.企業CD,TBL_売上F.店舗CD"
	xSql = xSql & ",ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称,ﾒﾆｭｰCD,ﾒﾆｭｰ名称,売上区分" 
	xSql = xSql & " ) WK_TBL "
	xSql = xSql & xstrJoinSql
	
	objConn.execute xSql,xCnt
	if err<>0 then
		Call csOutputLogTxt(err.number, "afGetData(crw.asp):部門毎売上データ作成時エラー(" & err.Description & ")", "Error",Session("PROCID"))
		call asErrorHTML(99)
		exit Function
	end if

	if xCnt=0 then
		afGetData = true
		exit Function
	end if
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	afGetData = true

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
'*  更新履歴　: 2001/09/18 Ver 001 版数を001とする  by 中本
'*  更新履歴　: 2004/11/04 Ver 002 全改定  by 山村
'*  更新履歴　: 2005/04/20 Ver 003 売伝データ未存在時不具合対応  by toho大森
'*  更新履歴  : 2010/03/10 Rev 10.3.10 SVF対応 by tamura
'*  更新履歴  : 2010/06/04 Rev 10.6.4 操作監視履歴の検索完了日付が更新されない不具合を修正
'*  更新履歴  :                       SVRの場合に自社企業が先に表示されない不具合を修正 by 田坂
'************************************************************************
Dim xSql		'SQL
Dim xobjSvf		'帳票エンジン

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'SQL文作成
	xSql = "SELECT *,"
	xSql = xSql & " RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4) AS 改ページキー"
	xSql = xSql & ",CASE 企業CD  "
	xSql = xSql & "      WHEN '" & Session("wk_ComCD") & "' THEN 0 "
	xSql = xSql & "      ELSE 企業CD "
	xSql = xSql & "      END AS 表示順 "
	xSql = xSql & " FROM SVA_販売日報 "	
    xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "' "
    xSql = xSql & " AND 作成日時 = '" & apstrSysDate & "'"
    xSql = xSql & " ORDER BY 表示順,企業CD,店舗CD,印字区分,ﾒﾆｭｰ部門CD,ﾒﾆｭｰCD,物品ｻｰﾋﾞｽ品CD"
		
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gar310.xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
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
		Call cfSrchWriteEndLog(True, apstrSysDate)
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
Sub asErrorHTML(pError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: apintError(IN):SQL_DATA_NONE･･･ﾃﾞｰﾀ無し・SQL_NG･･･ﾃﾞｰﾀﾍﾞｰｽｴﾗｰ
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/10/29 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xMsg  'エラーメッセージ
	'エラー分別
	select case pError
	case SQL_DATA_NONE
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(false,apstrSysDate)
		end if
		xMsg = "検索データはありませんでした"
	case else
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
	
	call cfCloseDatabase
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆
	
	'HTML作成
%>
<body onload="ajPrevOn();">

	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><strong><% = xMsg%><strong></font>
	</td></tr>
	</table>

</body>
</html>
	
<%
end sub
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
'*  更新履歴　: 2010/03/10 Ver 001 新規作成 by tamura
'************************************************************************
Dim xKigyoCd 
Dim xIndex
Dim xTenpoTbl


	if Session("PROCID") <> "GAR310" then
		xKigyoCd = ""
		xIndex = 0
		if instr(apstrTenpoCd,"NOSELECT") <> 0  then
			xTenpoTbl = split(replace(apstrAllTenpoCd,"'",""),",")
		else
			xTenpoTbl = split(apstrTenpoCd,",")
		end if
		for xIndex = 0 to ubound(xTenpoTbl)
			if xKigyoCd <> "" then
				if clng(xKigyoCd) <> clng(left(Trim(xTenpoTbl(xIndex)),8)) then
					xKigyoCd = left(Trim(xTenpoTbl(xIndex)),8)
					apstrSelKigyoCd = apstrSelKigyoCd & "," & xKigyoCd
				end if
			else
				xKigyoCd = left(Trim(xTenpoTbl(xIndex)),8)
				apstrSelKigyoCd = xKigyoCd
			end if
		next
		aparrKigyoCdLoopTbl = Split(cstr(apstrSelKigyoCd),",")
	else
		aparrKigyoCdLoopTbl = Split(CStr(aplngKigyoCd),",")
	end if
	
End Sub
%>
<%
Function afSetSumData
'************************************************************************
'*  関数名　　: afSetSumData
'*  版数　　　: 001
'*  機能概要　: 明細合計行データ作成
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴  : 2010/03/10 Rev 10.3.10 新規作成 by tamura
'************************************************************************
Dim xSql	'SQL

	afSetSumData = false
	
	On error Resume Next
	
	'メイン合計(部門毎売上データフッター)作成 ついでに担当者と天候も印字区分=1のものから 0のやつにも反映	
	xSql = " UPDATE SVA_販売日報 SET "
	xSql = xSql & " 通常販売KG合計 = 計.通常販売KG合計,"
    xSql = xSql & " 通常販売数量合計 = 計.通常販売数量合計, "
    xSql = xSql & " 通常販売金額合計 = 計.通常販売金額合計, "
    xSql = xSql & " 特売KG合計 = 計.特売KG合計,"
    xSql = xSql & " 特売数量合計 = 計.特売数量合計, "
    xSql = xSql & " 特売金額合計 = 計.特売金額合計,"
    xSql = xSql & " 合計KG合計 = 計.合計KG合計, "
    xSql = xSql & " 合計数量合計 = 計.合計数量合計,"
    xSql = xSql & " 合計金額合計 = 計.合計金額合計, "
    xSql = xSql & " 担当者CD = 計.担当者CD, "
    xSql = xSql & " 担当者 = 計.担当者, "
    xSql = xSql & " 天候 = 計.天候 "
    
    xSql = xSql & " FROM "
    xSql = xSql & " (SELECT SESSIONID,作成日時,SVA_販売日報.企業CD,SVA_販売日報.店舗CD,印字区分,ﾒﾆｭｰ部門CD,"
    xSql = xSql & " SUM(通常販売KG) AS 通常販売KG合計,"
    xSql = xSql & " SUM(通常販売数量) AS 通常販売数量合計,"
    xSql = xSql & " SUM(通常販売金額)AS 通常販売金額合計,"
    xSql = xSql & " SUM(特売KG) AS 特売KG合計,"
    xSql = xSql & " SUM(特売数量) AS 特売数量合計,"
    xSql = xSql & " SUM(特売金額) AS 特売金額合計,"
    xSql = xSql & " SUM(合計KG) AS 合計KG合計,"
    xSql = xSql & " SUM(合計数量) AS 合計数量合計,"
    xSql = xSql & " SUM(合計金額) AS 合計金額合計, "
    xSql = xSql & " WK_担当者.担当者CD, "
    xSql = xSql & " WK_担当者.担当者, "
    xSql = xSql & " WK_担当者.天候 "
    xSql = xSql & " FROM SVA_販売日報 "
	xSql = xSql & " LEFT JOIN ( "
	xSql = xSql & " SELECT 企業CD,店舗CD,担当者CD,担当者,天候 "
	xSql = xSql & " FROM SVA_販売日報 "
    xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "' "
    xSql = xSql & " AND 作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & " AND 印字区分 = 1 "
	xSql = xSql & " GROUP BY 企業CD,店舗CD,担当者CD,担当者,天候 "
	xSql = xSql & " ) WK_担当者 "
	xSql = xSql & " ON SVA_販売日報.企業CD = WK_担当者.企業CD "
	xSql = xSql & " AND SVA_販売日報.店舗CD = WK_担当者.店舗CD "
    xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "' "
    xSql = xSql & " AND 作成日時 = '" & apstrSysDate & "'"
    xSql = xSql & " AND 印字区分 = 0 "    
    xSql = xSql & " GROUP BY "
    xSql = xSql & " SESSIONID,作成日時,SVA_販売日報.企業CD,SVA_販売日報.店舗CD,印字区分,ﾒﾆｭｰ部門CD,WK_担当者.担当者CD,WK_担当者.担当者,WK_担当者.天候 "
    xSql = xSql & " ) 計 "
    xSql = xSql & " WHERE SVA_販売日報.SESSIONID = 計.SESSIONID "
    xSql = xSql & " AND SVA_販売日報.作成日時 = 計.作成日時 "
    xSql = xSql & " AND SVA_販売日報.企業CD = 計.企業CD "
    xSql = xSql & " AND SVA_販売日報.店舗CD = 計.店舗CD "
    xSql = xSql & " AND SVA_販売日報.印字区分 = 計.印字区分 "
    xSql = xSql & " AND SVA_販売日報.ﾒﾆｭｰ部門CD = 計.ﾒﾆｭｰ部門CD "
    		
	objConn.execute xSql
	
	if err<>0 then
		Call csOutputLogTxt(err.number, "afSetSumData(crw.asp):明細合計行作成時エラー(" & err.Description & ")", "Error",Session("PROCID"))
		call asErrorHTML(99)
		exit Function
	end if

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	afSetSumData = true

end function
%>

<%
Function afSetTotalData
'************************************************************************
'*  関数名　　: afSetTotalData
'*  版数　　　: 001
'*  機能概要　: 対象ﾃﾞｰﾀ取得
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴  : 2010/03/10 Rev 10.3.10 新規作成 by tamura
'************************************************************************
Dim xSql	'SQL

	afSetTotalData = false
	
	On error Resume Next
	
	'総合計(本日売上)作成
	xSql = "INSERT INTO SVA_販売日報 (SESSIONID,作成日時,企業CD,企業CDL,企業名称L,店舗CD,店舗名称,対象日"
	xSql = xSql & ",天候,印字区分,物品サービス品CD,物品サービス品名称,物品サービス数量"
	xSql = xSql & ",回収ｺｰﾋｰﾁｹｯﾄ,回収DMﾊｶﾞｷ,回収無料試飲券,回収その他販促券"
	xSql = xSql & ",販売ｺｰﾋｰﾁｹｯﾄ販売冊数,販売別注ｷﾞﾌﾄｾｯﾄ数,販売別注ｷﾞﾌﾄｾｯﾄ金額"
	xSql = xSql & ",客数物販,客数喫茶,客数合計"
	xSql = xSql & ",本日物販合計,本日喫茶合計,本日売上合計,本日純売上,本日割引券,本日消費税,本日合計"
	xSql = xSql & ",本日商品券,本日ｸﾚｼﾞｯﾄ,本日送料,本日売掛,本日売掛回収額,本日過不足,本日納金額)"
    
	xSql = xSql & "SELECT  "
	xSql = xSql & "   '" & apstrSessionID & "','" & apstrSysDate & "', "
	xSql = xSql & "   999999999 AS 企業CD , "
	xSql = xSql & "   企業CDL, "
	xSql = xSql & "   企業名称L, "
	xSql = xSql & "   99999 AS 店舗CD, "
	xSql = xSql & "   '総合計' AS 店舗名称, "
	xSql = xSql & "   対象日, "
	xSql = xSql & "   9 AS 天候, "
	xSql = xSql & "   印字区分, "
	xSql = xSql & "   物品サービス品CD , "
	xSql = xSql & "   物品サービス品名称, "
	xSql = xSql & "   SUM(物品サービス数量), "
	xSql = xSql & "WK_本日売上.回収ｺｰﾋｰﾁｹｯﾄ, "
	xSql = xSql & "WK_本日売上.回収DMﾊｶﾞｷ, "
	xSql = xSql & "WK_本日売上.回収無料試飲券, "
	xSql = xSql & "WK_本日売上.回収その他販促券, "
	xSql = xSql & "WK_本日売上.販売ｺｰﾋｰﾁｹｯﾄ販売冊数, "
	xSql = xSql & "WK_本日売上.販売別注ｷﾞﾌﾄｾｯﾄ数, "
	xSql = xSql & "WK_本日売上.販売別注ｷﾞﾌﾄｾｯﾄ金額, "
	xSql = xSql & "WK_本日売上.客数物販, "
	xSql = xSql & "WK_本日売上.客数喫茶, "
	xSql = xSql & "WK_本日売上.客数合計, "
	xSql = xSql & "WK_本日売上.本日物販合計, "
	xSql = xSql & "WK_本日売上.本日喫茶合計, "
	xSql = xSql & "WK_本日売上.本日売上合計, "
	xSql = xSql & "WK_本日売上.本日純売上, "
	xSql = xSql & "WK_本日売上.本日割引券, "
	xSql = xSql & "WK_本日売上.本日消費税, "
	xSql = xSql & "WK_本日売上.本日合計, "
	xSql = xSql & "WK_本日売上.本日商品券, "
	xSql = xSql & "WK_本日売上.本日ｸﾚｼﾞｯﾄ, "
	xSql = xSql & "WK_本日売上.本日送料, "
	xSql = xSql & "WK_本日売上.本日売掛, "
	xSql = xSql & "WK_本日売上.本日売掛回収額, "
	xSql = xSql & "WK_本日売上.本日過不足, "
	xSql = xSql & "WK_本日売上.本日納金額   "
	xSql = xSql & " "
	xSql = xSql & "FROM SVA_販売日報  WK_ｻｰﾋﾞｽ "
	xSql = xSql & "CROSS JOIN ( "
	xSql = xSql & "SELECT    SUM(回収ｺｰﾋｰﾁｹｯﾄ) AS 回収ｺｰﾋｰﾁｹｯﾄ, "
	xSql = xSql & "   SUM(回収DMﾊｶﾞｷ) AS 回収DMﾊｶﾞｷ, "
	xSql = xSql & "   SUM(回収無料試飲券) AS 回収無料試飲券, "
	xSql = xSql & "   SUM(回収その他販促券) AS 回収その他販促券, "
	xSql = xSql & "   SUM(販売ｺｰﾋｰﾁｹｯﾄ販売冊数) AS 販売ｺｰﾋｰﾁｹｯﾄ販売冊数, "
	xSql = xSql & "   SUM(販売別注ｷﾞﾌﾄｾｯﾄ数) AS 販売別注ｷﾞﾌﾄｾｯﾄ数, "
	xSql = xSql & "   SUM(販売別注ｷﾞﾌﾄｾｯﾄ金額) AS 販売別注ｷﾞﾌﾄｾｯﾄ金額, "
	xSql = xSql & "   SUM(客数物販) AS 客数物販, "
	xSql = xSql & "   SUM(客数喫茶) AS 客数喫茶, "
	xSql = xSql & "   SUM(客数合計) AS 客数合計, "
	xSql = xSql & "   SUM(本日物販合計) AS 本日物販合計, "
	xSql = xSql & "   SUM(本日喫茶合計) AS 本日喫茶合計, "
	xSql = xSql & "   SUM(本日売上合計) AS 本日売上合計, "
	xSql = xSql & "   SUM(本日純売上) AS 本日純売上, "
	xSql = xSql & "   SUM(本日割引券) AS 本日割引券, "
	xSql = xSql & "   SUM(本日消費税) AS 本日消費税, "
	xSql = xSql & "   SUM(本日合計) AS 本日合計, "
	xSql = xSql & "   SUM(本日商品券) AS 本日商品券, "
	xSql = xSql & "   SUM(本日ｸﾚｼﾞｯﾄ) AS 本日ｸﾚｼﾞｯﾄ, "
	xSql = xSql & "   SUM(本日送料) AS 本日送料, "
	xSql = xSql & "   SUM(本日売掛) AS 本日売掛, "
	xSql = xSql & "   SUM(本日売掛回収額) AS 本日売掛回収額, "
	xSql = xSql & "   SUM(本日過不足) AS 本日過不足, "
	xSql = xSql & "   SUM(本日納金額)  AS 本日納金額 "
	xSql = xSql & "FROM ( "
	xSql = xSql & "SELECT  "
	xSql = xSql & "企業CD,店舗CD, "
	xSql = xSql & "回収ｺｰﾋｰﾁｹｯﾄ, "
	xSql = xSql & "回収DMﾊｶﾞｷ, "
	xSql = xSql & "回収無料試飲券, "
	xSql = xSql & "回収その他販促券, "
	xSql = xSql & "販売ｺｰﾋｰﾁｹｯﾄ販売冊数, "
	xSql = xSql & "販売別注ｷﾞﾌﾄｾｯﾄ数, "
	xSql = xSql & "販売別注ｷﾞﾌﾄｾｯﾄ金額, "
	xSql = xSql & "客数物販, "
	xSql = xSql & "客数喫茶, "
	xSql = xSql & "客数合計, "
	xSql = xSql & "本日物販合計, "
	xSql = xSql & "本日喫茶合計, "
	xSql = xSql & "本日売上合計, "
	xSql = xSql & "本日純売上, "
	xSql = xSql & "本日割引券, "
	xSql = xSql & "本日消費税, "
	xSql = xSql & "本日合計, "
	xSql = xSql & "本日商品券, "
	xSql = xSql & "本日ｸﾚｼﾞｯﾄ, "
	xSql = xSql & "本日送料, "
	xSql = xSql & "本日売掛, "
	xSql = xSql & "本日売掛回収額, "
	xSql = xSql & "本日過不足, "
	xSql = xSql & "本日納金額   "
	xSql = xSql & "FROM  "
	xSql = xSql & "   SVA_販売日報   "
	xSql = xSql & "WHERE   SESSIONID = '" & apstrSessionID & "' AND  "
	xSql = xSql & "   作成日時 = '" & apstrSysDate & "' AND  "
	xSql = xSql & "   印字区分 = 1   "
	xSql = xSql & "GROUP BY  "
	xSql = xSql & "企業CD,店舗CD, "
	xSql = xSql & "回収ｺｰﾋｰﾁｹｯﾄ, "
	xSql = xSql & "回収DMﾊｶﾞｷ, "
	xSql = xSql & "回収無料試飲券, "
	xSql = xSql & "回収その他販促券, "
	xSql = xSql & "販売ｺｰﾋｰﾁｹｯﾄ販売冊数, "
	xSql = xSql & "販売別注ｷﾞﾌﾄｾｯﾄ数, "
	xSql = xSql & "販売別注ｷﾞﾌﾄｾｯﾄ金額, "
	xSql = xSql & "客数物販, "
	xSql = xSql & "客数喫茶, "
	xSql = xSql & "客数合計, "
	xSql = xSql & "本日物販合計, "
	xSql = xSql & "本日喫茶合計, "
	xSql = xSql & "本日売上合計, "
	xSql = xSql & "本日純売上, "
	xSql = xSql & "本日割引券, "
	xSql = xSql & "本日消費税, "
	xSql = xSql & "本日合計, "
	xSql = xSql & "本日商品券, "
	xSql = xSql & "本日ｸﾚｼﾞｯﾄ, "
	xSql = xSql & "本日送料, "
	xSql = xSql & "本日売掛, "
	xSql = xSql & "本日売掛回収額, "
	xSql = xSql & "本日過不足, "
	xSql = xSql & "本日納金額 )WK "
	xSql = xSql & " ) WK_本日売上 "
	xSql = xSql & "	WHERE "
	xSql = xSql & "   WK_ｻｰﾋﾞｽ.SESSIONID = '" & apstrSessionID & "' AND  "
	xSql = xSql & "   WK_ｻｰﾋﾞｽ.作成日時 = '" & apstrSysDate & "' AND  "
	xSql = xSql & "   WK_ｻｰﾋﾞｽ.印字区分 = 1   "
	xSql = xSql & "GROUP BY  "
	xSql = xSql & "   企業CDL, "
	xSql = xSql & "   企業名称L, "
	xSql = xSql & "   対象日 , "
	xSql = xSql & "   印字区分, "
	xSql = xSql & "   物品サービス品CD , "
	xSql = xSql & "   物品サービス品名称  , "
	xSql = xSql & "WK_本日売上.回収ｺｰﾋｰﾁｹｯﾄ, "
	xSql = xSql & "WK_本日売上.回収DMﾊｶﾞｷ, "
	xSql = xSql & "WK_本日売上.回収無料試飲券, "
	xSql = xSql & "WK_本日売上.回収その他販促券, "
	xSql = xSql & "WK_本日売上.販売ｺｰﾋｰﾁｹｯﾄ販売冊数, "
	xSql = xSql & "WK_本日売上.販売別注ｷﾞﾌﾄｾｯﾄ数, "
	xSql = xSql & "WK_本日売上.販売別注ｷﾞﾌﾄｾｯﾄ金額, "
	xSql = xSql & "WK_本日売上.客数物販, "
	xSql = xSql & "WK_本日売上.客数喫茶, "
	xSql = xSql & "WK_本日売上.客数合計, "
	xSql = xSql & "WK_本日売上.本日物販合計, "
	xSql = xSql & "WK_本日売上.本日喫茶合計, "
	xSql = xSql & "WK_本日売上.本日売上合計, "
	xSql = xSql & "WK_本日売上.本日純売上, "
	xSql = xSql & "WK_本日売上.本日割引券, "
	xSql = xSql & "WK_本日売上.本日消費税, "
	xSql = xSql & "WK_本日売上.本日合計, "
	xSql = xSql & "WK_本日売上.本日商品券, "
	xSql = xSql & "WK_本日売上.本日ｸﾚｼﾞｯﾄ, "
	xSql = xSql & "WK_本日売上.本日送料, "
	xSql = xSql & "WK_本日売上.本日売掛, "
	xSql = xSql & "WK_本日売上.本日売掛回収額, "
	xSql = xSql & "WK_本日売上.本日過不足, "
	xSql = xSql & "WK_本日売上.本日納金額   "
		
	objConn.execute xSql
	
	if err<>0 then
		Call csOutputLogTxt(err.number, "afSetTotalData(crw.asp):総合計(本日売上)作成時エラー(" & err.Description & ")", "Error",Session("PROCID"))
		call asErrorHTML(99)
		exit Function
	end if

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	'総合計(部門毎売上データ)作成
	xSql = "INSERT INTO SVA_販売日報 (SESSIONID,作成日時,企業CD,企業CDL,企業名称L,店舗CD,店舗名称"
	xSql = xSql & ",対象日,売上区分,印字区分"
	xSql = xSql & ",ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称,ﾒﾆｭｰCD,ﾒﾆｭｰ名称,ﾒﾆｭｰ単価"
	xSql = xSql & ",通常販売KG,通常販売数量,通常販売金額"
	xSql = xSql & ",特売KG,特売数量,特売金額"
	xSql = xSql & ",合計KG,合計数量,合計金額)"
    
	xSql = xSql & " SELECT '" & apstrSessionID & "','" & apstrSysDate & "'"
	xSql = xSql & ",999999999 AS 企業CD,企業CDL,企業名称L,99999 AS 店舗CD,'総合計' AS 店舗名称"
	xSql = xSql & ",対象日,売上区分,印字区分"	
	xSql = xSql & ",ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称,ﾒﾆｭｰCD,ﾒﾆｭｰ名称"
	xSql = xSql & ",(CASE WHEN SUM(合計数量) = 0 THEN 0 ELSE SUM(合計金額)/SUM(合計数量) END) AS ﾒﾆｭｰ単価"
	xSql = xSql & ",SUM(通常販売KG)"
	xSql = xSql & ",SUM(通常販売数量)"
	xSql = xSql & ",SUM(通常販売金額)"
	xSql = xSql & ",SUM(特売KG)"
	xSql = xSql & ",SUM(特売数量)"
	xSql = xSql & ",SUM(特売金額)"
	xSql = xSql & ",SUM(合計KG)"
	xSql = xSql & ",SUM(合計数量)"
	xSql = xSql & ",SUM(合計金額)"
	xSql = xSql & " FROM SVA_販売日報 "
    xSql = xSql & " WHERE SVA_販売日報.SESSIONID = '" & apstrSessionID & "'"
    xSql = xSql & " AND SVA_販売日報.作成日時 = '" & apstrSysDate & "'"
    xSql = xSql & " AND 印字区分 = 0 "
    xSql = xSql & " GROUP BY 企業CDL,企業名称L"
	xSql = xSql & ",対象日,売上区分,印字区分"
	xSql = xSql & ",ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称,ﾒﾆｭｰCD,ﾒﾆｭｰ名称"
    		
	objConn.execute xSql
	
	if err<>0 then
		Call csOutputLogTxt(err.number, "afSetTotalData(crw.asp):総合計(部門毎売上)作成時エラー(" & err.Description & ")", "Error",Session("PROCID"))
		call asErrorHTML(99)
		exit Function
	end if

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	afSetTotalData = true

end function
%>
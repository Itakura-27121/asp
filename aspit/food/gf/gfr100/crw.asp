<%@ Language=VBScript %>
<% option explicit%>
<%
'************************************************************************
'*  ファイル名  : crw.asp
'*  機能概要    : レポート表示
'*  備考        :
'*  更新履歴    : 2002/03/01 Ver 001 版数を001とする  by 宮城
'*              : 2010/05/17 Rev10.5.17 閉店店舗対応、ｼﾞｰ、ｻﾞｰ、SVR対応、SVF化対応 by 宮本
'*              : Rev 21.12.28 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************

Response.Buffer = TRUE 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#include FILE="../../common/CfxIE.inc"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GF_STYLESHEET %>">

<script language="javascript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function ajPrevOK(){
	parent.fraCommand.imgKensaku.removeAttribute("disabled");
	parent.fraCommand.imgKensaku.src="../images/preview.gif";
}

//-->
</script>
<%
Dim agintKigyoCd		'企業CD
Dim agstrSQL			'SQL文
Dim agstrSysDate		'ｼｽﾃﾑ日付
Dim agstrSyonichi		'週の初日
Dim agstrSaisyubi		'週最終日
Dim agstrNensyoSyu		'年度の初月
Dim agstrSyuCD
Dim agstrSyuHani
Dim agstrSyuSyoyoubi	'検索年度の初曜日
Dim agvalTblData()
Dim agvalTblCnt
Dim agstrPrcID			'プログラムID
Dim agintError			'ｴﾗｰ処理ｺｰﾄﾞ

Dim aglngKigyoCd                '企業コード
Dim agintTenpoKbn               '店舗区分    

'ループ処理用変数
Dim apstrKigyoCdLoop			'ﾙｰﾌﾟ処理内企業CD
Dim apstrTenpoCdCSVLoop			'ﾙｰﾌﾟ処理内店舗CDCSV
Dim apintKigyoCdLoopCnt			'企業CDﾙｰﾌﾟの回数 - 1
Dim aparrKigyoCdLoopTbl			'企業CDﾙｰﾌﾟの配列
Dim aparrTenpoCdCSVLoopTbl		'企業CDﾙｰﾌﾟで処理対象となる店舗CDCSVの配列

Dim aparrKigyoLoopDataTbl		'企業CDﾙｰﾌﾟの配列
Dim aparrTenpoCSVLoopDataTbl	'企業CDﾙｰﾌﾟで処理対象となる店舗CDCSVの配列

Dim apintStatusCount			'ステータス表示件数

Dim apstrKitenbi				'基点日	

	call Main


Sub Main()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/03/01 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apstrTemp

	'セッションチェック
	if not cfSessionChk then exit sub

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_H()
	apcntStatus = 20
'☆☆☆　Satus表示　☆☆☆☆

	'帳票作成処理開始ﾒｯｾｰｼﾞ制御関数
	'call csClrRPTSTATUS()
	'帳票作成処理開始ﾒｯｾｰｼﾞ表示
	'call csSetRPTSTATUS()

	agintKigyoCd	= Request("hidKigyoCd")		'企業CD
	agstrSyonichi	= Request("hidSyonichi")
	agstrSaisyubi   = request("hidMatubi")
	agstrNensyoSyu  = request("hidNenSyonichi")
	agstrSyuCD		= request("Taisho_Year") & request("Taisyo_Syu")
	agstrSyuHani	= request("hidSyuHani")
	agstrSyuSyoyoubi	= request("hidNenSyuSyoyoubi")
	'システム日付	
	agstrSysDate = cfSetDatetime()
	'プログラムID
	agstrPrcID = Right(Session("PROCID"),1)
	'基点日
	apstrKitenbi    = Request("hidKitenbi")
		
	'操作監視履歴(検索開始)
	if PG_KANSHI="ON" then
		call cfSrchWriteLog(true,agstrSysDate)
	end if

	'SVF_売上総利益報告書店舗別へデータを登録する
	if not afInsertToWorkTable then
		asErrorHTML(agintError)
		exit sub
	end if

    '帳票作成
	call afOpenRpt

end sub

function afInsertToWorkTable()
'************************************************************************
'*  関数名　　: afInsertToWorkTable 
'*  機能概要　: SVF_売上総利益報告書店舗別へデータを登録する
'*  引数　　　: 無し
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　　　:
'*  更新履歴　: 2010/05/17 Rev 10.5.17 新規作成 by 宮本
'*            : Rev 17.9.5 【保守対応】(20170810 返品伝票加算調査)返品伝票が加算されてしまうバグを修正 by 藤本
'************************************************************************
	Dim xUriageShu	'売上週
	Dim xShuryoubi	'終了日
	Dim xSql		'SQL
	Dim xShuu		'週
	
    '帳票表示設定取得関数用
    Dim xstrJoinSql
    Dim xstrItemKigyoCD_L
    Dim xstrItemKigyoNM_L
    Dim xstrItemKigyoDisp_R
    Dim xstrItemTenpoNM
    
	Dim xIdx				'ﾙｰﾌﾟｶｳﾝﾀ
	Dim xIdx2				'ﾙｰﾌﾟｶｳﾝﾀ
	Dim apstrTencd

	Dim xstrShuuFrom		'週開始日
	Dim xstrShuuTo			'週終了日
	Dim xintKaisiYoubi		'開始曜日CD
	Dim xstrKaisiYoubi		'開始曜日
	Dim xintShuryouYoubi	'終了曜日CD
	Dim xstrShuryouYoubi	'終了曜日

'	on error resume next
	
	afInsertToWorkTable = false

	'データベース接続
	if not cfConnectDatabase then
		Exit function
	end if
	
	'店舗区分は本部
	agintTenpoKbn = 1
	
	'----------------------------------------------
	'　処理対象企業、店舗の設定
	'----------------------------------------------
	If Not afSetOutputKigyoTenpo() Then
		asErrorHTML(agintError)
		Exit function
	End If

 	'----------------------------------------------
	'　企業毎ループでワーク登録処理実行
	'----------------------------------------------
	'処理対象企業CD、店舗の設定
	Call afSetOutputKigyoTenpo
	
	'ｼﾞｰ、ｻﾞｰ、SVR
	if agstrPrcID <> "0" then
	
		'▽▽▽▽ 企業毎ループここから ▽▽▽▽
		For xIdx = 0 To apintKigyoCdLoopCnt - 1
						
			'処理対象企業CDのセット
			aglngKigyoCd = aparrKigyoLoopDataTbl(xIdx)
	
			'開始日終了日取得
			if not afGetFromTo2(xstrShuuFrom,xstrShuuTo,xintKaisiYoubi,xintShuryouYoubi) then
				Exit function
			end if

			
			
			'対象週CD分データを作成する
			For xIdx2 = 1 To (request("Taisyo_Syu") - 1)
			
				'週開始日設定
				xstrShuuFrom = Cstr(Dateadd("d",1,xstrShuuTo))
		
				'週終了日設定
				xstrShuuTo = Cstr(Dateadd("d",6,xstrShuuFrom))
			
			next
			
			'未来日付チェック
			if xstrShuuFrom > agstrSysDate AND xstrShuuTo > agstrSysDate then
				agintError = 2
				Call asErrorHTML(agintError)
				Exit function
			end if

		next
		'△△△△ 企業毎ループここまで △△△△
		
		'変数初期化
		aglngKigyoCd = 0
		xstrShuuFrom = 0
		xstrShuuTo = 0
		xintKaisiYoubi = 0
		xintShuryouYoubi = 0
		
	end if
 
 '☆☆☆　Satus表示　☆☆☆☆
	apintStatusCount = Round(20 / (apintKigyoCdLoopCnt + 2))
	if apintStatusCount = 0 then
		apintStatusCount = 1
	end if
	Call csSetPGSTATUS_Bar(apintStatusCount)
'☆☆☆　Satus表示　☆☆☆☆

    '▼ 企業毎ループここから ▼▼▼▼
    For xIdx = 0 To (apintKigyoCdLoopCnt - 1)

	    '処理対象企業CD、店舗CDのセット
	    aglngKigyoCd = aparrKigyoLoopDataTbl(xIdx)
	    apstrTencd = aparrTenpoCSVLoopDataTbl(xIdx)

		'----------------------------------------------
		'　帳票表示設定を取得
		'----------------------------------------------
		If Not cfGetRptDispConf(Session("wk_ComCD"), Session("wk_BrcCD"), Session("wk_ComType"), "M_店舗", "企業CD", "店舗CD" _
							, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
							, xstrItemTenpoNM, false) Then
			'エラー
			call csOutputLogTxt(err.number, "afInsertToWorkTable(crw.asp):" & err.Description, "Error",Session("PROCID"))
			exit function
		End If
		
		'週を初期化
		xShuu = 1
		
		if agstrPrcID = 0 then
			'週開始日設定
			xstrShuuFrom = agstrNensyoSyu
			'週終了日設定
			xstrShuuTo = Cstr(Dateadd("d",6,agstrNensyoSyu))
		else
			'開始日終了日取得
			if not afGetFromTo2(xstrShuuFrom,xstrShuuTo,xintKaisiYoubi,xintShuryouYoubi) then
				Exit function
			end if
		end if

		'開始曜日を取得
		if not afGetYoubi(cint(xintKaisiYoubi),xstrKaisiYoubi) then
			Exit function
		end if

		'終了曜日を取得
		if not afGetYoubi(cint(xintShuryouYoubi),xstrShuryouYoubi) then
			Exit function
		end if

		'対象週CD分データを作成する
	    For xIdx2 = 0 To (request("Taisyo_Syu") - 1)
			
			if (agstrPrcID = 1 And Trim(CStr(Request("selKigyoList"))) = "0") OR (agstrPrcID = 2 And Trim(CStr(Request("selKigyoList"))) = "0") then
				'対象日の作成
				agstrSyuHani = left(xstrShuuFrom,4) & "年" & mid(xstrShuuFrom,6,2) & "月" & right(xstrShuuFrom,2) & "日(" & xstrKaisiYoubi & ")～" & left(xstrShuuTo,4) & "年" & mid(xstrShuuTo,6,2) & "月" & right(xstrShuuTo,2) & "日(" & xstrShuryouYoubi & ")"
			end if
			
			xSql =""
			xSql = xSql & "INSERT  "
			xSql = xSql & "INTO SVF_売上総利益報告書店舗別  "
			xSql = xSql & "SELECT A.*"
			xSql = xSql & "FROM ( "
			xSql = xSql & "SELECT "
			xSql = xSql & "      '" & Session.SessionID & "' AS SESSIONID "
			xSql = xSql & "    , '" & agstrSysDate & "' AS 作成日時 "
			xSql = xSql & "    , M_店舗.企業CD "
			xSql = xSql & "    , " & xstrItemKigyoCD_L & " AS 企業CDL "
			xSql = xSql & "    , " & xstrItemKigyoNM_L & " AS 企業名称L "
			if Request("rdobetu") = "0" then
				'業態
				xSql = xSql & "    , M_店舗.業態CD "
				xSql = xSql & "    , M_業態.業態名称 "
			else
				'地区
				xSql = xSql & "    , M_店舗.地区CD "
				xSql = xSql & "    , M_地区.地区名称 "
			end if
			xSql = xSql & "    , M_店舗.店舗CD "
			xSql = xSql & "    , " & xstrItemTenpoNM & " AS 店舗名称 "
			xSql = xSql & "    , " & xstrItemKigyoDisp_R & " AS 企業名称R "
'			xSql = xSql & "    , '" & left(agstrSyuCD,4) & "年度 " & right(agstrSyuCD,2) & "週　" & agstrSyuHani & "' AS 対象日 "
			if agstrPrcID <> 3 then
				'通常、ｼﾞｰ、ｻﾞｰ
				if Cint(request("Taisyo_Syu")) = Cint(xShuu) then
					xSql = xSql & "    , '" & left(agstrSyuCD,4) & "年度 " & xShuu & "週　" & agstrSyuHani & "' AS 対象日 "
				else
					xSql = xSql & "    , '" & left(agstrSyuCD,4) & "年度 " & xShuu & "週' AS 対象日 "
				end if
			else
				'SVRの場合
				xSql = xSql & "    , '" & left(agstrSyuCD,4) & "年度 " & xShuu & "週' AS 対象日 "
			end if
			xSql = xSql & "    , '" & xShuu & "' AS 週CD "
			if Request("rdobetu") = "0" then
				'業態
				xSql = xSql & "    , '業態別' AS 検索条件 "
			else
				'地区
				xSql = xSql & "    , '地区別' AS 検索条件 "
			end if
			xSql = xSql & "    , ISNULL(売上.純売上, 0) AS 今週売上金額 "
			xSql = xSql & "    , ISNULL(前週末棚卸.棚卸金額, 0) AS 今週前週末棚卸金額 "
			xSql = xSql & "    , ISNULL(今週末棚卸.棚卸金額, 0) AS 今週今週末棚卸金額 "
			xSql = xSql & "    , ISNULL(仕入金額.伝票合計金額, 0) AS 今週仕入金額 "
			xSql = xSql & "    , CASE  "
			xSql = xSql & "        WHEN 前週末棚卸.棚卸金額 IS NULL OR 今週末棚卸.棚卸金額 IS NULL THEN "
			xSql = xSql & "            ISNULL(仕入金額.伝票合計金額, 0)  "
			xSql = xSql & "        ELSE ISNULL(前週末棚卸.棚卸金額, 0) + ISNULL(仕入金額.伝票合計金額, 0) - ISNULL(今週末棚卸.棚卸金額, 0)  "
			xSql = xSql & "        END AS 今週売上原価金額 "
			xSql = xSql & "    , CASE WHEN ISNULL(売上.純売上, 0) = 0 THEN 0 ELSE"
			xSql = xSql & "			CASE  "
			xSql = xSql & "				WHEN 前週末棚卸.棚卸金額 IS NULL OR 今週末棚卸.棚卸金額 IS NULL THEN "
			xSql = xSql & "					ISNULL(仕入金額.伝票合計金額, 0)  "
			xSql = xSql & "         ELSE ISNULL(前週末棚卸.棚卸金額, 0) + ISNULL(仕入金額.伝票合計金額, 0) - ISNULL(今週末棚卸.棚卸金額, 0)  "
			xSql = xSql & "         END / 売上.純売上 * 100 END AS 今週売上原価原価率 "
			xSql = xSql & "    , ISNULL(売上.純売上, 0) - CASE  "
			xSql = xSql & "        WHEN 前週末棚卸.棚卸金額 IS NULL OR 今週末棚卸.棚卸金額 IS NULL THEN "
			xSql = xSql & "            ISNULL(仕入金額.伝票合計金額, 0)  "
			xSql = xSql & "        ELSE ISNULL(前週末棚卸.棚卸金額, 0) + ISNULL(仕入金額.伝票合計金額, 0) - ISNULL(今週末棚卸.棚卸金額, 0)  "
			xSql = xSql & "        END AS 今週売上総利益金額 "
			xSql = xSql & "    , CASE WHEN ISNULL(売上.純売上, 0) = 0 THEN 0 ELSE"
			xSql = xSql & "      ISNULL(売上.純売上, 0) - CASE  "
			xSql = xSql & "        WHEN 前週末棚卸.棚卸金額 IS NULL OR 今週末棚卸.棚卸金額 IS NULL THEN "
			xSql = xSql & "            ISNULL(仕入金額.伝票合計金額, 0)  "
			xSql = xSql & "        ELSE ISNULL(前週末棚卸.棚卸金額, 0) + ISNULL(仕入金額.伝票合計金額, 0) - ISNULL(今週末棚卸.棚卸金額, 0)  "
			xSql = xSql & "        END END / CASE WHEN ISNULL(売上.純売上, 0) = 0 THEN 1 ELSE 売上.純売上 END * 100 AS 今週売上総利益利益率 "
			xSql = xSql & "    , 0 as 累計売上金額 "
			xSql = xSql & "    , 0 as 累計売上原価金額 "
			xSql = xSql & "    , 0 as 累計売上原価原価率 "
			xSql = xSql & "    , 0 as 累計売上総利益金額 "
			xSql = xSql & "    , 0 as 累計売上総利益利益率 "
			xSql = xSql & "FROM "
			xSql = xSql & "    M_店舗  "
				
			'帳票表示設定
			xSql = xSql & xstrJoinSql
				
			'売上
			xSql = xSql & "    LEFT JOIN (  "
			xSql = xSql & "        SELECT "
			xSql = xSql & "              A_日別売上F.企業CD "
			xSql = xSql & "            , A_日別売上F.店舗CD "
'			xSql = xSql & "            , A_日別売上F.週CD "
			xSql = xSql & "            , SUM(A_日別売上F.純売上) 純売上  "
			xSql = xSql & "        FROM "
			xSql = xSql & "            A_日別売上F  "
			xSql = xSql & "        WHERE "
	'		xSql = xSql & "            A_日別売上F.週CD = " & agstrSyuCD
			xSql = xSql & "            A_日別売上F.売上日 >= '" & Cstr(Cdate(xstrShuuFrom)) & "'  "
			xSql = xSql & "            AND A_日別売上F.売上日 <= '" & Cstr(Cdate(xstrShuuTo)) & "'  "
			xSql = xSql & "        GROUP BY "
			xSql = xSql & "            A_日別売上F.企業CD "
			xSql = xSql & "            , A_日別売上F.店舗CD "
'			xSql = xSql & "            , A_日別売上F.週CD "
			xSql = xSql & "    ) 売上  "
			xSql = xSql & "        ON M_店舗.企業CD = 売上.企業CD  "
			xSql = xSql & "        AND M_店舗.店舗CD = 売上.店舗CD  "

			'前週末棚卸
			xSql = xSql & "    LEFT JOIN (  "
			xSql = xSql & "        SELECT "
			xSql = xSql & "              G_棚卸F.企業CD "
			xSql = xSql & "            , G_棚卸F.店舗CD "
			xSql = xSql & "            , G_棚卸F.年月日 "
			xSql = xSql & "            , SUM(G_棚卸F.棚卸金額) AS 棚卸金額  "
			xSql = xSql & "        FROM "
			xSql = xSql & "            G_棚卸F  "
			xSql = xSql & "            INNER JOIN M_企業食材  "
			xSql = xSql & "                ON (  "
			xSql = xSql & "                    G_棚卸F.企業CD = M_企業食材.企業CD  "
			xSql = xSql & "                    AND G_棚卸F.企業食材CD = M_企業食材.企業食材CD "
			xSql = xSql & "                )  "
			xSql = xSql & "            INNER JOIN M_大分類  "
			xSql = xSql & "                ON (  "
			xSql = xSql & "                    M_企業食材.企業CD = M_大分類.企業CD  "
			xSql = xSql & "                    AND M_企業食材.大分類CD = M_大分類.大分類CD "
			xSql = xSql & "                )  "
			xSql = xSql & "            INNER JOIN M_科目  "
			xSql = xSql & "                ON (  "
			xSql = xSql & "                    M_大分類.企業CD = M_科目.企業CD  "
			xSql = xSql & "                    AND M_大分類.科目CD = M_科目.科目CD "
			xSql = xSql & "                )  "
			xSql = xSql & "        WHERE "
	'		xSql = xSql & "            G_棚卸F.年月日 = '" & Dateadd("d",-1,xUriageShu) & "'  "
			xSql = xSql & "            G_棚卸F.年月日 = '" & Cstr(Dateadd("d",-1,xstrShuuFrom)) & "'  "
			xSql = xSql & "            AND M_科目.経費区分 <> 1  "
			xSql = xSql & "        GROUP BY "
			xSql = xSql & "            G_棚卸F.企業CD "
			xSql = xSql & "            , G_棚卸F.店舗CD "
			xSql = xSql & "            , G_棚卸F.年月日 "
			xSql = xSql & "    ) AS 前週末棚卸  "
			xSql = xSql & "        ON M_店舗.企業CD = 前週末棚卸.企業CD  "
			xSql = xSql & "        AND M_店舗.店舗CD = 前週末棚卸.店舗CD "

			'今週末棚卸
			xSql = xSql & "    LEFT JOIN (  "
			xSql = xSql & "        SELECT "
			xSql = xSql & "              G_棚卸F.企業CD "
			xSql = xSql & "            , G_棚卸F.店舗CD "
			xSql = xSql & "            , G_棚卸F.年月日 "
			xSql = xSql & "            , SUM(G_棚卸F.棚卸金額) AS 棚卸金額  "
			xSql = xSql & "        FROM "
			xSql = xSql & "            G_棚卸F  "
			xSql = xSql & "            INNER JOIN M_企業食材  "
			xSql = xSql & "                ON (  "
			xSql = xSql & "                    G_棚卸F.企業CD = M_企業食材.企業CD  "
			xSql = xSql & "                    AND G_棚卸F.企業食材CD = M_企業食材.企業食材CD "
			xSql = xSql & "                )  "
			xSql = xSql & "            INNER JOIN M_大分類  "
			xSql = xSql & "                ON (  "
			xSql = xSql & "                    M_企業食材.企業CD = M_大分類.企業CD  "
			xSql = xSql & "                    AND M_企業食材.大分類CD = M_大分類.大分類CD "
			xSql = xSql & "                )  "
			xSql = xSql & "            INNER JOIN M_科目  "
			xSql = xSql & "                ON (  "
			xSql = xSql & "                    M_大分類.企業CD = M_科目.企業CD  "
			xSql = xSql & "                    AND M_大分類.科目CD = M_科目.科目CD "
			xSql = xSql & "                )  "
			xSql = xSql & "        WHERE "
	'		xSql = xSql & "            G_棚卸F.年月日 = '" & Dateadd("d",6,xUriageShu) & "'  "
			xSql = xSql & "            G_棚卸F.年月日 = '" & Cstr(Cdate(xstrShuuTo)) & "'  "
			xSql = xSql & "            AND M_科目.経費区分 <> 1  "
			xSql = xSql & "        GROUP BY "
			xSql = xSql & "            G_棚卸F.企業CD "
			xSql = xSql & "            , G_棚卸F.店舗CD "
			xSql = xSql & "            , G_棚卸F.年月日 "
			xSql = xSql & "    ) AS 今週末棚卸  "
			xSql = xSql & "        ON M_店舗.企業CD = 今週末棚卸.企業CD  "
			xSql = xSql & "        AND M_店舗.店舗CD = 今週末棚卸.店舗CD "

			'仕入金額
			xSql = xSql & "    LEFT JOIN (  "
			xSql = xSql & "        SELECT "
			xSql = xSql & "              S_仕入伝票HF.企業CD "
			xSql = xSql & "            , S_仕入伝票HF.店舗CD "
	'		xSql = xSql & "            , '" & xUriageShu & "' AS 精算仕入日 "
'			xSql = xSql & "            , S_仕入伝票HF.精算仕入日 AS 精算仕入日 "
			xSql = xSql & "            , SUM(S_仕入伝票HF.伝票合計金額) AS 伝票合計金額"
			xSql = xSql & "        FROM "
			xSql = xSql & "            (  "
			xSql = xSql & "                SELECT "
			xSql = xSql & "                      企業CD "
			xSql = xSql & "                    , 店舗CD "
			xSql = xSql & "                    , 精算仕入日 "
			xSql = xSql & "                    , 科目CD "
			xSql = xSql & "                    , CASE S_仕入伝票HF.伝票区分 WHEN 1 THEN -1 ELSE 1 END * S_仕入伝票HF.店舗伝票合計金額 AS 店舗伝票合計金額 "
			xSql = xSql & "                    , CASE S_仕入伝票HF.伝票区分 WHEN 1 THEN -1 ELSE 1 END * S_仕入伝票HF.伝票合計金額 AS 伝票合計金額  "
			xSql = xSql & "                FROM "
			xSql = xSql & "                    S_仕入伝票HF  "
			xSql = xSql & "                WHERE "
			xSql = xSql & "                    企業CD = " & aglngKigyoCd
			xSql = xSql & "                UNION ALL "
			xSql = xSql & "                SELECT "
			xSql = xSql & "                      企業CD "
			xSql = xSql & "                    , 店舗CD "
			xSql = xSql & "                    , 精算仕入日 "
			xSql = xSql & "                    , 科目CD "
			xSql = xSql & "                    , CASE BK_仕入伝票HF.伝票区分 WHEN 1 THEN -1 ELSE 1 END * BK_仕入伝票HF.店舗伝票合計金額 AS 店舗伝票合計金額 "
			xSql = xSql & "                    , CASE BK_仕入伝票HF.伝票区分 WHEN 1 THEN -1 ELSE 1 END * BK_仕入伝票HF.伝票合計金額 AS 伝票合計金額  "
			xSql = xSql & "                FROM "
			xSql = xSql & "                    BK_仕入伝票HF  "
			xSql = xSql & "                WHERE "
			xSql = xSql & "                    企業CD = " & aglngKigyoCd
			xSql = xSql & "            ) AS S_仕入伝票HF  "
			xSql = xSql & "            INNER JOIN M_科目  "
			xSql = xSql & "                ON (  "
			xSql = xSql & "                    S_仕入伝票HF.企業CD = M_科目.企業CD  "
			xSql = xSql & "                    AND S_仕入伝票HF.科目CD = M_科目.科目CD "
			xSql = xSql & "                )  "
			xSql = xSql & "        WHERE "
			xSql = xSql & "            M_科目.経費区分 <> 1  "
			xSql = xSql & "            AND S_仕入伝票HF.精算仕入日 >= '" & Cstr(Cdate(xstrShuuFrom)) & "'  "
			xSql = xSql & "            AND S_仕入伝票HF.精算仕入日 <= '" & Cstr(Cdate(xstrShuuTo)) & "'  "
			xSql = xSql & "        GROUP BY "
			xSql = xSql & "            S_仕入伝票HF.企業CD "
			xSql = xSql & "            , S_仕入伝票HF.店舗CD "
'			xSql = xSql & "            , S_仕入伝票HF.精算仕入日 "
			xSql = xSql & "    ) AS 仕入金額  "
			xSql = xSql & "        ON (  "
			xSql = xSql & "            M_店舗.企業CD = 仕入金額.企業CD  "
			xSql = xSql & "            AND M_店舗.店舗CD = 仕入金額.店舗CD  "
			xSql = xSql & "        )  "
				
			xSql = xSql & "    LEFT JOIN M_地区  "
			xSql = xSql & "        ON (  "
			xSql = xSql & "            M_店舗.企業CD = M_地区.企業CD  "
			xSql = xSql & "            AND M_店舗.地区CD = M_地区.地区CD  "
			xSql = xSql & "        )  "
				
			xSql = xSql & "    LEFT JOIN M_業態  "
			xSql = xSql & "        ON (  "
			xSql = xSql & "            M_店舗.企業CD = M_業態.企業CD  "
			xSql = xSql & "            AND M_店舗.業態CD = M_業態.業態CD  "
			xSql = xSql & "        )  "
			xSql = xSql & "	 INNER JOIN (SELECT M_店舗.企業CD"
			xSql = xSql & "			          , M_店舗.店舗CD"
			xSql = xSql & "				 FROM M_店舗"
			xSql = xSql & "				 LEFT JOIN M_店舗詳細"
			xSql = xSql & "				  ON M_店舗.企業CD = M_店舗詳細.企業CD"
			xSql = xSql & "				  AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
			xSql = xSql & "				 LEFT JOIN M_企業修正"
			xSql = xSql & "				  ON M_店舗.企業CD = M_企業修正.企業CD"
			xSql = xSql & "				 WHERE M_店舗.企業CD = " & aglngKigyoCd  
			xSql = xSql & "				 AND M_店舗.店舗CD IN (" & apstrTencd & ")"
			xSql = xSql & "				  AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
			xSql = xSql & "				       THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
			xSql = xSql & "					   ELSE '9999/99/99' END) >= '" & apstrKitenbi & "'"
			xSql = xSql & "				) WK_TBL"
			xSql = xSql & "	 ON WK_TBL.企業CD = WK_店舗.企業CD"
			xSql = xSql & "	 AND WK_TBL.店舗CD = WK_店舗.店舗CD"
			xSql = xSql & " WHERE "
			xSql = xSql & "    M_店舗.企業CD = " & aglngKigyoCd
			xSql = xSql & "    AND M_店舗.店舗CD IN (" & apstrTencd & ") "
			
		'----------------------------------------------
		'　閉店店舗で実績・前年実績があるものを取得
		'----------------------------------------------
			
			xSql = xSql & " UNION SELECT "
			xSql = xSql & "      '" & Session.SessionID & "' AS SESSIONID "
			xSql = xSql & "    , '" & agstrSysDate & "' AS 作成日時 "
			xSql = xSql & "    , M_店舗.企業CD "
			xSql = xSql & "    , " & xstrItemKigyoCD_L & " AS 企業CDL "
			xSql = xSql & "    , " & xstrItemKigyoNM_L & " AS 企業名称L "
			if Request("rdobetu") = "0" then
				'業態
				xSql = xSql & "    , M_店舗.業態CD "
				xSql = xSql & "    , M_業態.業態名称 "
			else
				'地区
				xSql = xSql & "    , M_店舗.地区CD "
				xSql = xSql & "    , M_地区.地区名称 "
			end if
			xSql = xSql & "    , M_店舗.店舗CD "
			xSql = xSql & "    , " & xstrItemTenpoNM & " AS 店舗名称 "
			xSql = xSql & "    , " & xstrItemKigyoDisp_R & " AS 企業名称R "
			if agstrPrcID <> 3 then
				'通常、ｼﾞｰ、ｻﾞｰ
				if Cint(request("Taisyo_Syu")) = Cint(xShuu) then
					xSql = xSql & "    , '" & left(agstrSyuCD,4) & "年度 " & xShuu & "週　" & agstrSyuHani & "' AS 対象日 "
				else
					xSql = xSql & "    , '" & left(agstrSyuCD,4) & "年度 " & xShuu & "週' AS 対象日 "
				end if
			else
				'SVRの場合
				xSql = xSql & "    , '" & left(agstrSyuCD,4) & "年度 " & xShuu & "週' AS 対象日 "
			end if
			xSql = xSql & "    , '" & xShuu & "' AS 週CD "
			if Request("rdobetu") = "0" then
				'業態
				xSql = xSql & "    , '業態別' AS 検索条件 "
			else
				'地区
				xSql = xSql & "    , '地区別' AS 検索条件 "
			end if
			xSql = xSql & "    , ISNULL(売上.純売上, 0) AS 今週売上金額 "
			xSql = xSql & "    , ISNULL(前週末棚卸.棚卸金額, 0) AS 今週前週末棚卸金額 "
			xSql = xSql & "    , ISNULL(今週末棚卸.棚卸金額, 0) AS 今週今週末棚卸金額 "
			xSql = xSql & "    , ISNULL(仕入金額.伝票合計金額, 0) AS 今週仕入金額 "
			xSql = xSql & "    , CASE  "
			xSql = xSql & "        WHEN 前週末棚卸.棚卸金額 IS NULL OR 今週末棚卸.棚卸金額 IS NULL THEN "
			xSql = xSql & "            ISNULL(仕入金額.伝票合計金額, 0)  "
			xSql = xSql & "        ELSE ISNULL(前週末棚卸.棚卸金額, 0) + ISNULL(仕入金額.伝票合計金額, 0) - ISNULL(今週末棚卸.棚卸金額, 0)  "
			xSql = xSql & "        END AS 今週売上原価金額 "
			xSql = xSql & "    , CASE WHEN ISNULL(売上.純売上, 0) = 0 THEN 0 ELSE"
			xSql = xSql & "			CASE  "
			xSql = xSql & "				WHEN 前週末棚卸.棚卸金額 IS NULL OR 今週末棚卸.棚卸金額 IS NULL THEN "
			xSql = xSql & "					ISNULL(仕入金額.伝票合計金額, 0)  "
			xSql = xSql & "         ELSE ISNULL(前週末棚卸.棚卸金額, 0) + ISNULL(仕入金額.伝票合計金額, 0) - ISNULL(今週末棚卸.棚卸金額, 0)  "
			xSql = xSql & "         END / 売上.純売上 * 100 END AS 今週売上原価原価率 "
			xSql = xSql & "    , ISNULL(売上.純売上, 0) - CASE  "
			xSql = xSql & "        WHEN 前週末棚卸.棚卸金額 IS NULL OR 今週末棚卸.棚卸金額 IS NULL THEN "
			xSql = xSql & "            ISNULL(仕入金額.伝票合計金額, 0)  "
			xSql = xSql & "        ELSE ISNULL(前週末棚卸.棚卸金額, 0) + ISNULL(仕入金額.伝票合計金額, 0) - ISNULL(今週末棚卸.棚卸金額, 0)  "
			xSql = xSql & "        END AS 今週売上総利益金額 "
			xSql = xSql & "    , CASE WHEN ISNULL(売上.純売上, 0) = 0 THEN 0 ELSE"
			xSql = xSql & "      ISNULL(売上.純売上, 0) - CASE  "
			xSql = xSql & "        WHEN 前週末棚卸.棚卸金額 IS NULL OR 今週末棚卸.棚卸金額 IS NULL THEN "
			xSql = xSql & "            ISNULL(仕入金額.伝票合計金額, 0)  "
			xSql = xSql & "        ELSE ISNULL(前週末棚卸.棚卸金額, 0) + ISNULL(仕入金額.伝票合計金額, 0) - ISNULL(今週末棚卸.棚卸金額, 0)  "
			xSql = xSql & "        END END / CASE WHEN ISNULL(売上.純売上, 0) = 0 THEN 1 ELSE 売上.純売上 END * 100 AS 今週売上総利益利益率 "
			xSql = xSql & "    , 0 as 累計売上金額 "
			xSql = xSql & "    , 0 as 累計売上原価金額 "
			xSql = xSql & "    , 0 as 累計売上原価原価率 "
			xSql = xSql & "    , 0 as 累計売上総利益金額 "
			xSql = xSql & "    , 0 as 累計売上総利益利益率 "
			xSql = xSql & "FROM "
			xSql = xSql & "    M_店舗  "
				
			'帳票表示設定
			xSql = xSql & xstrJoinSql
				
			'売上
			xSql = xSql & "    LEFT JOIN (  "
			xSql = xSql & "        SELECT "
			xSql = xSql & "              A_日別売上F.企業CD "
			xSql = xSql & "            , A_日別売上F.店舗CD "
			xSql = xSql & "            , SUM(A_日別売上F.純売上) 純売上  "
			xSql = xSql & "        FROM "
			xSql = xSql & "            A_日別売上F  "
			xSql = xSql & "        WHERE "
			xSql = xSql & "            A_日別売上F.売上日 >= '" & Cstr(Cdate(xstrShuuFrom)) & "'  "
			xSql = xSql & "            AND A_日別売上F.売上日 <= '" & Cstr(Cdate(xstrShuuTo)) & "'  "
			xSql = xSql & "        GROUP BY "
			xSql = xSql & "            A_日別売上F.企業CD "
			xSql = xSql & "            , A_日別売上F.店舗CD "
			xSql = xSql & "    ) 売上  "
			xSql = xSql & "        ON M_店舗.企業CD = 売上.企業CD  "
			xSql = xSql & "        AND M_店舗.店舗CD = 売上.店舗CD  "

			'前週末棚卸
			xSql = xSql & "    LEFT JOIN (  "
			xSql = xSql & "        SELECT "
			xSql = xSql & "              G_棚卸F.企業CD "
			xSql = xSql & "            , G_棚卸F.店舗CD "
			xSql = xSql & "            , G_棚卸F.年月日 "
			xSql = xSql & "            , SUM(G_棚卸F.棚卸金額) AS 棚卸金額  "
			xSql = xSql & "        FROM "
			xSql = xSql & "            G_棚卸F  "
			xSql = xSql & "            INNER JOIN M_企業食材  "
			xSql = xSql & "                ON (  "
			xSql = xSql & "                    G_棚卸F.企業CD = M_企業食材.企業CD  "
			xSql = xSql & "                    AND G_棚卸F.企業食材CD = M_企業食材.企業食材CD "
			xSql = xSql & "                )  "
			xSql = xSql & "            INNER JOIN M_大分類  "
			xSql = xSql & "                ON (  "
			xSql = xSql & "                    M_企業食材.企業CD = M_大分類.企業CD  "
			xSql = xSql & "                    AND M_企業食材.大分類CD = M_大分類.大分類CD "
			xSql = xSql & "                )  "
			xSql = xSql & "            INNER JOIN M_科目  "
			xSql = xSql & "                ON (  "
			xSql = xSql & "                    M_大分類.企業CD = M_科目.企業CD  "
			xSql = xSql & "                    AND M_大分類.科目CD = M_科目.科目CD "
			xSql = xSql & "                )  "
			xSql = xSql & "        WHERE "
			xSql = xSql & "            G_棚卸F.年月日 = '" & Cstr(Dateadd("d",-1,xstrShuuFrom)) & "'  "
			xSql = xSql & "            AND M_科目.経費区分 <> 1  "
			xSql = xSql & "        GROUP BY "
			xSql = xSql & "            G_棚卸F.企業CD "
			xSql = xSql & "            , G_棚卸F.店舗CD "
			xSql = xSql & "            , G_棚卸F.年月日 "
			xSql = xSql & "    ) AS 前週末棚卸  "
			xSql = xSql & "        ON M_店舗.企業CD = 前週末棚卸.企業CD  "
			xSql = xSql & "        AND M_店舗.店舗CD = 前週末棚卸.店舗CD "

			'今週末棚卸
			xSql = xSql & "    LEFT JOIN (  "
			xSql = xSql & "        SELECT "
			xSql = xSql & "              G_棚卸F.企業CD "
			xSql = xSql & "            , G_棚卸F.店舗CD "
			xSql = xSql & "            , G_棚卸F.年月日 "
			xSql = xSql & "            , SUM(G_棚卸F.棚卸金額) AS 棚卸金額  "
			xSql = xSql & "        FROM "
			xSql = xSql & "            G_棚卸F  "
			xSql = xSql & "            INNER JOIN M_企業食材  "
			xSql = xSql & "                ON (  "
			xSql = xSql & "                    G_棚卸F.企業CD = M_企業食材.企業CD  "
			xSql = xSql & "                    AND G_棚卸F.企業食材CD = M_企業食材.企業食材CD "
			xSql = xSql & "                )  "
			xSql = xSql & "            INNER JOIN M_大分類  "
			xSql = xSql & "                ON (  "
			xSql = xSql & "                    M_企業食材.企業CD = M_大分類.企業CD  "
			xSql = xSql & "                    AND M_企業食材.大分類CD = M_大分類.大分類CD "
			xSql = xSql & "                )  "
			xSql = xSql & "            INNER JOIN M_科目  "
			xSql = xSql & "                ON (  "
			xSql = xSql & "                    M_大分類.企業CD = M_科目.企業CD  "
			xSql = xSql & "                    AND M_大分類.科目CD = M_科目.科目CD "
			xSql = xSql & "                )  "
			xSql = xSql & "        WHERE "
			xSql = xSql & "            G_棚卸F.年月日 = '" & Cstr(Cdate(xstrShuuTo)) & "'  "
			xSql = xSql & "            AND M_科目.経費区分 <> 1  "
			xSql = xSql & "        GROUP BY "
			xSql = xSql & "            G_棚卸F.企業CD "
			xSql = xSql & "            , G_棚卸F.店舗CD "
			xSql = xSql & "            , G_棚卸F.年月日 "
			xSql = xSql & "    ) AS 今週末棚卸  "
			xSql = xSql & "        ON M_店舗.企業CD = 今週末棚卸.企業CD  "
			xSql = xSql & "        AND M_店舗.店舗CD = 今週末棚卸.店舗CD "

			'仕入金額
			xSql = xSql & "    LEFT JOIN (  "
			xSql = xSql & "        SELECT "
			xSql = xSql & "              S_仕入伝票HF.企業CD "
			xSql = xSql & "            , S_仕入伝票HF.店舗CD "
			xSql = xSql & "            , SUM(S_仕入伝票HF.伝票合計金額) AS 伝票合計金額"
			xSql = xSql & "        FROM "
			xSql = xSql & "            (  "
			xSql = xSql & "                SELECT "
			xSql = xSql & "                      企業CD "
			xSql = xSql & "                    , 店舗CD "
			xSql = xSql & "                    , 精算仕入日 "
			xSql = xSql & "                    , 科目CD "
			xSql = xSql & "                    , CASE S_仕入伝票HF.伝票区分 WHEN 1 THEN -1 ELSE 1 END * S_仕入伝票HF.店舗伝票合計金額 AS 店舗伝票合計金額 "
			xSql = xSql & "                    , CASE S_仕入伝票HF.伝票区分 WHEN 1 THEN -1 ELSE 1 END * S_仕入伝票HF.伝票合計金額 AS 伝票合計金額  "
			xSql = xSql & "                FROM "
			xSql = xSql & "                    S_仕入伝票HF  "
			xSql = xSql & "                WHERE "
			xSql = xSql & "                    企業CD = " & aglngKigyoCd
			xSql = xSql & "                UNION ALL "
			xSql = xSql & "                SELECT "
			xSql = xSql & "                      企業CD "
			xSql = xSql & "                    , 店舗CD "
			xSql = xSql & "                    , 精算仕入日 "
			xSql = xSql & "                    , 科目CD "
			xSql = xSql & "                    , CASE BK_仕入伝票HF.伝票区分 WHEN 1 THEN -1 ELSE 1 END * BK_仕入伝票HF.店舗伝票合計金額 AS 店舗伝票合計金額 "
			xSql = xSql & "                    , CASE BK_仕入伝票HF.伝票区分 WHEN 1 THEN -1 ELSE 1 END * BK_仕入伝票HF.伝票合計金額 AS 伝票合計金額  "
			xSql = xSql & "                FROM "
			xSql = xSql & "                    BK_仕入伝票HF  "
			xSql = xSql & "                WHERE "
			xSql = xSql & "                    企業CD = " & aglngKigyoCd
			xSql = xSql & "            ) AS S_仕入伝票HF  "
			xSql = xSql & "            INNER JOIN M_科目  "
			xSql = xSql & "                ON (  "
			xSql = xSql & "                    S_仕入伝票HF.企業CD = M_科目.企業CD  "
			xSql = xSql & "                    AND S_仕入伝票HF.科目CD = M_科目.科目CD "
			xSql = xSql & "                )  "
			xSql = xSql & "        WHERE "
			xSql = xSql & "            M_科目.経費区分 <> 1  "
			xSql = xSql & "            AND S_仕入伝票HF.精算仕入日 >= '" & Cstr(Cdate(xstrShuuFrom)) & "'  "
			xSql = xSql & "            AND S_仕入伝票HF.精算仕入日 <= '" & Cstr(Cdate(xstrShuuTo)) & "'  "
			xSql = xSql & "        GROUP BY "
			xSql = xSql & "            S_仕入伝票HF.企業CD "
			xSql = xSql & "            , S_仕入伝票HF.店舗CD "
			xSql = xSql & "    ) AS 仕入金額  "
			xSql = xSql & "        ON (  "
			xSql = xSql & "            M_店舗.企業CD = 仕入金額.企業CD  "
			xSql = xSql & "            AND M_店舗.店舗CD = 仕入金額.店舗CD  "
			xSql = xSql & "        )  "
				
			xSql = xSql & "    LEFT JOIN M_地区  "
			xSql = xSql & "        ON (  "
			xSql = xSql & "            M_店舗.企業CD = M_地区.企業CD  "
			xSql = xSql & "            AND M_店舗.地区CD = M_地区.地区CD  "
			xSql = xSql & "        )  "
				
			xSql = xSql & "    LEFT JOIN M_業態  "
			xSql = xSql & "        ON (  "
			xSql = xSql & "            M_店舗.企業CD = M_業態.企業CD  "
			xSql = xSql & "            AND M_店舗.業態CD = M_業態.業態CD  "
			xSql = xSql & "        )  "
			xSql = xSql & "	 INNER JOIN (SELECT M_店舗.企業CD"
			xSql = xSql & "			          , M_店舗.店舗CD"
			xSql = xSql & "				 FROM M_店舗"
			xSql = xSql & "				 LEFT JOIN M_店舗詳細"
			xSql = xSql & "				  ON M_店舗.企業CD = M_店舗詳細.企業CD"
			xSql = xSql & "				  AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
			xSql = xSql & "				 LEFT JOIN M_企業修正"
			xSql = xSql & "				  ON M_店舗.企業CD = M_企業修正.企業CD"
			xSql = xSql & "				 WHERE M_店舗.企業CD = " & aglngKigyoCd  
			xSql = xSql & "				 AND M_店舗.店舗CD IN (" & apstrTencd & ")"
			xSql = xSql & "				  AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
			xSql = xSql & "				       THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
			xSql = xSql & "					   ELSE '9999/99/99' END) < '" & apstrKitenbi & "'"
			xSql = xSql & "				) WK_TBL"
			xSql = xSql & "	 ON WK_TBL.企業CD = WK_店舗.企業CD"
			xSql = xSql & "	 AND WK_TBL.店舗CD = WK_店舗.店舗CD"
			xSql = xSql & "	 AND (売上.純売上 <> 0 or 前週末棚卸.棚卸金額 <> 0 or 今週末棚卸.棚卸金額 <> 0 or 仕入金額.伝票合計金額 <> 0)"
			xSql = xSql & "WHERE "
			xSql = xSql & "    M_店舗.企業CD = " & aglngKigyoCd
			xSql = xSql & "    AND M_店舗.店舗CD IN (" & apstrTencd & ") "
			xSql = xSql & ") A"
				
			objConn.execute xSql

			If err.number Then
				'エラー時、ログ出力
				Call csOutputLogtxt(Err.Number, Err.Description & "：" & xSql, "Error",Session("PROCID"))
				Exit Function
			end if
	
			'週インクリメント
			xShuu = xShuu + 1

			'週開始日設定
			xstrShuuFrom = Cstr(Dateadd("d",1,xstrShuuTo))
		
			'週終了日設定
			xstrShuuTo = Cstr(Dateadd("d",6,xstrShuuFrom))
										
'☆☆☆　Satus表示　☆☆☆☆
			Call csSetPGSTATUS_Bar(apintStatusCount)
'☆☆☆　Satus表示　☆☆☆☆

		Next

    Next
    '▲▲▲▲ 企業毎ループここまで ▲▲▲▲

	'データベース接続解除
	call cfCloseDatabase

	afInsertToWorkTable = true
	
end function

sub afOpenRpt()
'************************************************************************
'*  関数名　　: sub afOpenRpt() 
'*  版数　　　: 001
'*  機能概要　: レポート表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/03/01 Ver 001 版数を001とする  by 宮城
'*            : 2010/05/17 Rev10.5.17 閉店店舗対応、ｼﾞｰ、ｻﾞｰ、SVR対応、SVF化対応 by 宮本
'************************************************************************
    Dim xSql 
	Dim xobjSvf			'帳票エンジン
	Dim xTaisyo()		'表示対象データ
	Dim xResult			'検索結果
	Dim xCnt			'検索結果件数

	'データベース接続
	call cfConnectDatabase
	
	'レポート表示
	
	'ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ作成
	'★★★★ここから★★★★★

'	Set rptServer = CreateObject(AR_GFR100 & ".ReportServer")
'	rptServer.CommandTime= RPT_TIMEOUT
			
'	rptServer.rptConnectString = DB_CONNECTSTRING_ARPT

'	rptServer.Report = cint(RPT_GFR100)

'	rptServer.EnhancedLogging=False
'	rptServer.RptPath = RPT_OUTPUT_PATH

    'SQLセット
'	apstrSQL = "PF_売上総利益報告書_週別 " & agintKigyoCd
'	apstrSQL = apstrSQL& "," & left(agstrSyuCD,4)
'	apstrSQL = apstrSQL& "," & agstrSyuCD
'	apstrSQL = apstrSQL& ",'NOSELECT',1,1," & Request("rdobetu")

'	rptServer.SQL = apstrSQL
	                

	'ﾊﾟﾗﾒｰﾀ指定(ﾍﾟｰｼﾞ・日付・時間・企業CD・企業名・年月)
'	rptServer.PagePtn = Request("hidPage")
'	rptServer.DatePtn = Request("hidDate")
'	rptServer.timePtn = Request("hidTime")

'	rptServer.gfr100_KigyoCd = agintKigyoCd
'	rptServer.gfr100_KigyoNm = Session("wk_ComName")	
'	rptServer.gfr100_Taisyobi = left(agstrSyuCD,4) & "年度 " & right(agstrSyuCD,2) & "週　" & agstrSyuHani
'	rptServer.gfr100_Betu = Request("rdobetu")
	
	'レポートを作成します。
'	bRunSuccess = rptServer.RunReport()

'	fName = rptServer.FileName
				
    'SQL文作成
	xSql =""
	xSql = xSql & "SELECT "
	xSql = xSql & "      U.SESSIONID "
	xSql = xSql & "    , U.作成日時 "
	xSql = xSql & "    , U.企業CD "
	xSql = xSql & "    , U.企業CDL "
	xSql = xSql & "    , U.企業名称L "
	xSql = xSql & "    , U.業態CD "
	xSql = xSql & "    , U.業態名称 "
	xSql = xSql & "    , U.店舗CD "
	xSql = xSql & "    , U.店舗名称 "
	xSql = xSql & "    , U.企業名称R "
	xSql = xSql & "    , U.対象日 "
	xSql = xSql & "    , U.検索条件 "
	xSql = xSql & "    , U.今週売上金額 "
	xSql = xSql & "    , U.今週前週末棚卸金額 "
	xSql = xSql & "    , U.今週今週末棚卸金額 "
	xSql = xSql & "    , U.今週仕入金額 "
	xSql = xSql & "    , U.今週売上原価金額 "
	xSql = xSql & "    , U.今週売上原価原価率 "
	xSql = xSql & "    , U.今週売上総利益金額 "
	xSql = xSql & "    , U.今週売上総利益利益率 "
	xSql = xSql & "    , 累計.累計売上金額 "
	xSql = xSql & "    , 累計.累計売上原価金額 "
	xSql = xSql & "    , 累計.累計売上原価原価率 "
	xSql = xSql & "    , 累計.累計売上総利益金額 "
	xSql = xSql & "    , 累計.累計売上総利益利益率 "
	if agstrPrcID <> 3 then
		xSql = xSql & "    , U.企業CD AS 改ページCD "
	end if
	xSql = xSql & "FROM "
	xSql = xSql & "    SVF_売上総利益報告書店舗別 U  "
	xSql = xSql & "INNER JOIN( "
	xSql = xSql & "		SELECT "
	xSql = xSql & "		     SESSIONID "
	xSql = xSql & "			, 作成日時 "
	xSql = xSql & "		    , 企業CD "
	xSql = xSql & "		    , 店舗CD "
	xSql = xSql & "			, SUM(今週売上金額) AS 累計売上金額 "
	xSql = xSql & "		    , SUM(今週売上原価金額) AS 累計売上原価金額 "
	xSql = xSql & "		    , CASE WHEN SUM(今週売上金額) = 0 OR SUM(今週売上金額) - SUM(今週売上原価金額) = 0 THEN 0 ELSE "
	xSql = xSql & "				SUM(今週売上原価金額) / SUM(今週売上金額) * 100 END AS 累計売上原価原価率 "
	xSql = xSql & "		    , SUM(今週売上金額) - SUM(今週売上原価金額) AS 累計売上総利益金額 "
	xSql = xSql & "		    , CASE WHEN SUM(今週売上金額) = 0 OR SUM(今週売上金額) - SUM(今週売上原価金額) = 0 THEN 0 ELSE "
	xSql = xSql & "				(SUM(今週売上金額) - SUM(今週売上原価金額)) / SUM(今週売上金額) * 100 END AS 累計売上総利益利益率 "
	xSql = xSql & "		FROM "
	xSql = xSql & "			SVF_売上総利益報告書店舗別  "
	xSql = xSql & "		GROUP BY "
	xSql = xSql & "		     SESSIONID "
	xSql = xSql & "			, 作成日時 "
	xSql = xSql & "		    , 企業CD "
	xSql = xSql & "		    , 店舗CD) 累計 "
	xSql = xSql & "ON "
	xSql = xSql & "	   U.SESSIONID = 累計.SESSIONID "
	xSql = xSql & "	   AND U.作成日時 = 累計.作成日時 "
	xSql = xSql & "	   AND U.企業CD = 累計.企業CD "
	xSql = xSql & "	   AND U.店舗CD = 累計.店舗CD "
	xSql = xSql & "WHERE "
	xSql = xSql & "    U.SESSIONID = '" & Session.SessionID & "'  "
	xSql = xSql & "    AND U.作成日時 = '" & agstrSysDate & "'  "
	xSql = xSql & "    AND U.週CD = " & Cint(request("Taisyo_Syu"))
	xSql = xSql & "ORDER BY "
	xSql = xSql & "    U.企業CD "
	xSql = xSql & "    , U.業態CD "
	xSql = xSql & "    , U.検索条件 "
	xSql = xSql & "    , U.店舗CD "

	xResult = cfMkArraySearchData(xSql,xCnt,xTaisyo,false)
	select case xResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		agintError = 0
		Call asErrorHTML(agintError)
		exit sub
	case SQL_NG
	'Dbエラー時処理
		agintError = 1
		call csOutputLogTxt(err.number, "afOpenRpt(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		call asErrorHTML(agintError)
		exit sub
	end select	

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(apintStatusCount)
'☆☆☆　Satus表示　☆☆☆☆

	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor

	xobjSvf.pLayoutFileName = "gfr100.xml"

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

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(True, agstrSysDate)
	End If
	
'	If  bRunSuccess  Then ' 成功
			
		'ActiveX Controlのコードを作成します。
'		Call SendActiveXHTML(false,"parent.fraCommand.afPreview();")
			
'	Else '<!-- rptServer.RunReport() 失敗 -->
			
'		Call SendRunReportError()
'	End If
			
'	Set rptServer = Nothing

%>
<script language="javascript">
<!--
ajPrevOK();
//-->
</script>
<%

	'帳票表示HTMLの生成
	If bRunSuccess Then
		Call SendActiveXHTML_PDF(false, "parent.fraCommand.afPreview();")
	Else
		Call SendRunReportError()
	End If

	Call CloseAndCleanup()

	'★★★★ここまで★★★★★

    'データベース接続解除
	call cfCloseDatabase

	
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
'*  更新履歴　: 2010/05/17 Rev 10.5.17 新規作成 by 宮本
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
		
	'前画面入力値を取得
	xstrReqSelKigyoCSV = Replace(CStr(Request("selKigyoList")), " ", "")
	
	'全店舗分のCSV文字列を取得する
	If Not cfGetTenpoCSV(Session("wk_ComCD"), Session("LogonId"), 0, Right(Session("PROCID"),1), xstrReqSelTenpoCSV, True, True, "", False) Then
		Call csOutputLogTxt(err.number, "afSetOutputKigyoTenpo(crw.asp):店舗CSV取得ｴﾗｰ", "Error", Session("PROCID"))
		apintError = SQL_NG
		Exit Function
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
			xSql = xSql & "  AND M_企業.企業CD = " & Session("wk_ComCD")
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
			agintError = 1
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			agintError = 0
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
		
	afSetOutputKigyoTenpo = True
	
End Function
%>

<%
function afGetFromTo2(rKaisibi,rShuryoubi,rKaisiYoubi,rShuryouYoubi)
'************************************************************************
'*  関数名　　: afGetFromTo
'*  機能概要　: 開始日終了日取得
'*  引数　　　: rKaisibi  :開始日
'*      　　　: rShuryoubi:終了日
'*      　　　: rKaisiYoubi:開始曜日
'*      　　　: rShuryouYoubi:終了曜日
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　　　:
'*  更新履歴　: 2010/05/17 Rev 10.5.17 新規作成 by 宮本
'************************************************************************
	Dim xSql			'SQL
	Dim xTempShushoniti	'検索条件年度 & 週初日
	Dim xKaisiYoubi		'開始曜日
	Dim xShuryouYoubi	'終了曜日

	on error resume next

	afGetFromTo2 = false

	xSql =""
	xSql = xSql & "SELECT "
	xSql = xSql & "      M_企業.週初日 "
	xSql = xSql & "    , M_企業.週初曜日 "
	xSql = xSql & "FROM "
	xSql = xSql & "    M_企業 "
	xSql = xSql & "WHERE "
	xSql = xSql & "    M_企業.企業CD = " & aglngKigyoCd

	objRS.Open xSQL,objConn
	
	if objRS.EOF = true then
		'エラー時、ログ出力
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xSql, "Error",Session("PROCID"))
		exit function
	else
		xTempShushoniti = Request("Taisho_Year") & "/" & objRS("週初日")
		if weekday(xTempShushoniti) = cint(objRS("週初曜日")) then
		'週初日が週初曜日の場合、週初日が第1週の開始日となる
			rKaisibi = xTempShushoniti
		else
		'週初日が週初曜日以外の場合、その日を含む週初曜日が第1週の開始日となる
			rKaisibi = Cstr(Dateadd("d",cint(objRS("週初曜日"))-weekday(xTempShushoniti),xTempShushoniti))
		end if
	end if
	
	'終了日に開始日の週終了日を設定
	rShuryoubi = Cstr(Dateadd("d",6,rKaisibi))
		
	'開始曜日を設定
	rKaisiYoubi = cint(objRS("週初曜日"))
	
	if cint(objRS("週初曜日")) = 1 then
		'終了曜日を設定
		rShuryouYoubi = cint(objRS("週初曜日")) + 6
	else
		'終了曜日を設定
		rShuryouYoubi = cint(objRS("週初曜日")) - 1
	end if
	
	if err.number then
		'エラー時、ログ出力
		Call csOutputLogtxt(Err.Number, Err.Description, "Error",Session("PROCID"))
		exit function
	end if
	
	objRS.Close
	
	'正常終了
	afGetFromTo2 = true
	
end function
%>

<%
function afGetYoubi(rYoubi,rstrYoubi)
'************************************************************************
'*  関数名　　: afGetYoubi
'*  機能概要　: 曜日取得
'*  引数　　　: rYoubi  :曜日CD
'*      　　　: rstrYoubi  :曜日
'*  戻り値　　:
'*  備考　　　:
'*  更新履歴　: 2010/05/17 Rev 10.5.17 新規作成 by 宮本
'************************************************************************

	afGetYoubi = false

	select case rYoubi
	case 1
		rstrYoubi = "日"
	case 2
		rstrYoubi = "月"
	case 3
		rstrYoubi = "火"
	case 4
		rstrYoubi = "水"
	case 5
		rstrYoubi = "木"
	case 6
		rstrYoubi = "金"
	case 7
		rstrYoubi = "土"
	end select
	
	'正常終了
	afGetYoubi = true

end function
%>

<%
function afGetFromTo(rKaisibi,rShuryoubi,rSyuuCd)
'************************************************************************
'*  関数名　　: afGetFromTo
'*  機能概要　: 開始日終了日取得
'*  引数　　　: rKaisibi  :開始日
'*      　　　: rShuryoubi:終了日
'*      　　　: rSyuuCd   :週CD
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　　　:
'*  更新履歴　: 2010/05/17 Rev 10.5.17 新規作成 by 宮本
'************************************************************************
	Dim xSql			'SQL
	Dim xNendo			'年度
	Dim xKaisibi		'仮開始日
	Dim xTempShushoniti	'検索条件年度 & 週初日

	on error resume next

	afGetFromTo = false

	xSql =""
	xSql = xSql & "SELECT "
	xSql = xSql & "      M_企業.週初日 "
	xSql = xSql & "    , M_企業.週初曜日 "
	xSql = xSql & "    , M_企業.決算月 "
	xSql = xSql & "    , M_企業.年度ﾌﾗｸﾞ "
	xSql = xSql & "FROM "
	xSql = xSql & "    M_企業 "
	xSql = xSql & "WHERE "
	xSql = xSql & "    M_企業.企業CD = " & aglngKigyoCd

	objRS.Open xSQL,objConn
	
	if objRS.EOF = true then
		'エラー時、ログ出力
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xSql, "Error",Session("PROCID"))
		exit function
	else
		'年度
		xNendo = left(agstrSyuCD,4)
		if objRS("決算月") <> 12 then
			'年の設定
			xNendo = Cint(xNendo) + Cint(objRS("年度ﾌﾗｸﾞ"))
		end if

		'年度開始日の仮設定
		xKaisibi = Cstr(xNendo) & "/" + objRS("週初日")

		'年度開始日を取得
		rKaisibi = afGetNendoKaishi(xKaisibi,objRS("週初曜日"),objRS("週初日"))

		'指定週の末日を取得
		rShuryoubi = REPLACE(Cstr(DATEADD(d,-1,DATEADD(d,7 * Cint(RIGHT(Cstr(rSyuuCd),2)),Cdate(rKaisibi))),120),"-","/")

'		xTempShushoniti = Request("selYear") & "/" & objRS("週初日")
'		if weekday(xTempShushoniti) = cint(objRS("週初曜日")) then
			'週初日が週初曜日の場合、週初日が第1週の開始日となる
'			rKaisibi = xTempShushoniti
'		else
			'週初日が週初曜日以外の場合、その日を含む週初曜日が第1週の開始日となる
'			rKaisibi = Dateadd("d",cint(objRS("週初曜日"))-weekday(xTempShushoniti),xTempShushoniti)
'		end if
	end if
		
	objRS.Close
	
	'正常終了
	afGetFromTo = true
	
end function
%>

<%
function afGetNendoKaishi(rDate,rWeekFirst,rWeekDay)
'************************************************************************
'*  関数名　　: afGetNendoKaishi
'*  機能概要　: 開始日終了日取得
'*  引数　　　: rKaisibi  :対象日付
'*      　　　: rShuryoubi:週初曜日
'*      　　　: rSyuuCd   :週初日
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　　　:
'*  更新履歴　: 2010/05/17 Rev 10.5.17 新規作成 by 宮本
'************************************************************************
	Dim xFirstDay		'1週目開始日
	Dim xYoubi			'曜日CD
	Dim xTempDay		'日付用ワーク
	Dim xTempWeekDay	'日付用ワーク
	Dim xWork			'ワーク

	on error resume next

	afGetNendoKaishi = false

	'週初日の曜日を取得
	xTempWeekDay = REPLACE(Cstr(DATEADD(yyyy,1,Cdate(LEFT(rDate,5) + rWeekDay)),120),"-","/")
    xYoubi = DATEPART(weekday,Cdate(xTempWeekDay))

    '週初曜日からの差を算出    
    if (xYoubi - xFirstDay) < 0 then
		xWork = xYoubi - rWeekFirst + 7
	else
		xWork = xYoubi - rWeekFirst
	end if

    '1週目開始日(仮)の設定
    xTempDay = REPLACE(Cstr(DATEADD(d,-xWork,Cdate(xTempWeekDay)),120),"-","/")

    if xTempDay > rDate then
        '週初日の曜日を取得
        xTempWeekDay = LEFT(rDate,5) + rWeekDay
        xYoubi = DATEPART(weekday,Cdate(xTempWeekDay))

        '週初曜日からの差を算出    
        if (xYoubi - rWeekFirst) < 0 then
    		xWork = xYoubi - rWeekFirst + 7
    	else
    		xWork = xYoubi - rWeekFirst   	
		end if
		
        '1週目開始日(仮)の設定
        xTempDay = REPLACE(Cstr(DATEADD(d,-xWork,Cdate(xTempWeekDay)),120),"-","/")
    
        if xTempDay <= rDate then
            '1週目開始日の設定
            xFirstDay = xTempDay
        else
            '週初日の曜日を取得
            xTempWeekDay = REPLACE(Cstr(DATEADD(yyyy,-1,Cdate(LEFT(rDate,5) + rWeekDay)),120),"-","/")
            xYoubi = DATEPART(weekday,Cdate(xTempWeekDay))
              
            '週初曜日からの差を算出    
            if (xYoubi - rWeekFirst) < 0 then
				xWork = xYoubi - rWeekFirst + 7
			else
				xWork = xYoubi - rWeekFirst
			end if
			
            '1週目開始日の設定
            xFirstDay = REPLACE(Cstr(DATEADD(d,-xWork,Cdate(rWeekDay)),120),"-","/")
        end if
    else
        xFirstDay = xTempDay
	end if
	
	'正常終了
	afGetNendoKaishi = true
	
end function
%>

<%
Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: apintError
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/05/17 Rev 10.5.17 新規作成 by 宮本
'************************************************************************
	Dim apstrMsg  'エラーメッセージ
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F
	call csClsPGSTATUS
'☆☆☆　Satus表示　☆☆☆☆

	'エラー分別
	select case apintError
	case 0
		apstrMsg = "検索データはありませんでした"
	case 1
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	case 2
		apstrMsg = "未来日付は指定できません"
	end select
	
	'HTML作成
%>
	<!--<body onload="setTimeout('csClrRPTSTATUS()',3000)">-->
	<body onload="ajPrevOK();">
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><strong><% = apstrMsg%><strong></font>
	</td></tr>
	</table>
	</center>

	</body>
	</html>
<%
end sub
%>


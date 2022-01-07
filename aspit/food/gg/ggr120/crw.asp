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
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#include FILE="../../common/CfxIE.inc"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<!--#INCLUDE FILE="../ggr120/common_vbscript.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/common.asp"-->
<%
'************************************************************************
'*  ファイル名	: crw.asp
'*  機能概要	: 売上出庫一覧の帳票表示
'*  備考		:
'*  更新履歴	: 2002/01/10 Ver 001 版数を001とする  by 高松
'*				: 2010/03/12 Rev 10.3.12 SVF化対応 by 宮本
'*				: 2011/05/27 Rev 11.5.27 同一ﾒﾆｭｰCDでﾒﾆｭｰ名称が異なる場合に対応 by 鈴木
'*				: 2011/11/02 Rev 11.11.2 不要処理(単価更新)のコメント化　by 土井
'*              : Rev 12.5.23 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'*              : Rev 14.1.7 ﾌﾟﾚﾋﾞｭｰ時のﾀｲﾑｱｳﾄ対応（ﾀｲﾑｱｳﾄ時間を延長） by 高木
'*              : Rev 15.12.17 プレビュー時タイムアウト対応(ワーク作成時に大分類の絞込みを行わない。SELECT時に絞り込み) by tamura
'*              : Rev 16.2.18  プレビュー時タイムアウト対応(A_日別ﾒﾆｭｰF、G_出庫F temp対応) by tamura
'*              : Rev 16.5.23  [No.16_011] 検索条件制御(売上一部機能) by 江崎
'*              : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">

<script language="javascript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function ajPrevOK(){
    parent.fraCommand.imgKensaku.removeAttribute("disabled");
	parent.fraCommand.imgKensaku.src="../images/preview.gif";
}
-->
</script>
<%
Dim agintError					'ｴﾗｰ処理ｺｰﾄﾞ
Dim aglngKigyoCd				'所属企業コード
Dim aglngTenpoCd				'店舗コード
Dim agintMenuSyoku				'検索条件(メニュー別・食材別)
Dim agintTenpoBumon             '検索条件(店舗別・部門別)
Dim agintSyukoKbn               '出庫区分(売上出庫・入力出庫・全て)
Dim agstrDateFrom				'出庫年月日FROM
Dim agstrDateTo					'出庫年月日TO

Dim aglngMeisaiCnt				'ﾃﾞｰﾀ保存件数
Dim agstrMeisaiTbl()			'ﾃﾞｰﾀ格納文字列

Dim agintNendoFlg				'年度ﾌﾗｸﾞ
Dim agintGetudoFlg				'月度ﾌﾗｸﾞ
Dim agstrKessanD				'決算日
Dim agstrKessanM				'決算月
Dim agstrDate_F					'対象期間FROM
Dim agstrDate_T					'対象期間TO

Dim agintTankaKbn               '単価計算区分
Dim agstrSimeYM					'締め年月

Dim agstrSysDate				'ｼｽﾃﾑ日付
Dim agintTenpoData				'店舗選択ﾃﾞｰﾀ
Dim agintBumonData				'部門選択ﾃﾞｰﾀ
Dim agintDaiBunruiData			'大分類選択ﾃﾞｰﾀ
Dim agintCyuBunruiData			'中分類選択ﾃﾞｰﾀ

'ループ処理用変数
Dim apstrKigyoCdLoop			'ﾙｰﾌﾟ処理内企業CD
Dim apstrTenpoCdCSVLoop			'ﾙｰﾌﾟ処理内店舗CDCSV
Dim apintKigyoCdLoopCnt			'企業CDﾙｰﾌﾟの回数 - 1
Dim aparrKigyoCdLoopTbl			'企業CDﾙｰﾌﾟの配列
Dim aparrTenpoCdCSVLoopTbl		'企業CDﾙｰﾌﾟで処理対象となる店舗CDCSVの配列

Dim aparrKigyoLoopDataTbl		'企業CDﾙｰﾌﾟの配列
Dim aparrTenpoCSVLoopDataTbl	'企業CDﾙｰﾌﾟで処理対象となる店舗CDCSVの配列

Dim agstrPrcID					'プログラムID

Dim agstrDate					'売上日
Dim agintDataExist				'データ有無ﾌﾗｸﾞ
Dim agstrTaisyoDate				'出庫年月日チェック用

Dim apstrSanshoDay              '参照日付
Dim aplngSelCdList              '選択値

	call asMain


Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/10 Ver 001 版数を001とする  by 高松
'*  更新履歴　: 2010/04/26 Rev 10.4.26 ｼﾞｰ、ｻﾞｰ、SVR対応、SVF化対応 by 宮本
'*            : 2016/05/24 Rev 16.5.24   No.16_11 検索条件制御(売上一部機能) 新規作成 by 江崎
'************************************************************************
	Dim apintError		'ｴﾗｰｺｰﾄﾞ
	Dim apintIndex		'ﾙｰﾌﾟｶｳﾝﾀ
	Dim xIdx			'ﾙｰﾌﾟｶｳﾝﾀ
    Dim xResult
    Dim xintOutKbn

	'ｾｯｼｮﾝﾁｪｯｸ
	if not cfSessionChk then exit sub
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_H()
	apcntStatus = 20
'☆☆☆　Satus表示　☆☆☆☆

	'帳票作成処理開始ﾒｯｾｰｼﾞ制御関数
	'call csClrRPTSTATUS()
	'帳票作成処理開始ﾒｯｾｰｼﾞ表示
	'call csSetRPTSTATUS()
	
	'プログラムID
	agstrPrcID = Right(Session("PROCID"),1)

	'企業CD
	aglngKigyoCd = Request("hidKigyoCd")

	'検索条件(メニュー別・食材別)
	agintMenuSyoku = Request("rdoMenuSyoku")
	
	'検索条件(店舗別・部門別)
	agintTenpoBumon = Request("rdoTenpoBumon")
	
	'出庫区分(売上出庫・入力出庫・全て)
	agintSyukoKbn = Request("rdoSyukoKbn")
	
	'出庫年月日From・To
	agstrDateFrom = Request("TaisyoFrom_Year") & "/" & right("00" & Request("TaisyoFrom_Month"),2) & "/" & right("00" & Request("TaisyoFrom_Day"),2)
	agstrDateTo = Request("TaisyoTo_Year") & "/" & right("00" & Request("TaisyoTo_Month"),2) & "/" & right("00" & Request("TaisyoTo_Day"),2)
	'売上日
	agstrDate = cstr(left(agstrDateFrom,4)) & "年" & cstr(mid(agstrDateFrom,6,2)) & "月" & cstr(right(agstrDateFrom,2)) & "日" & _
					"  ～  " & cstr(left(agstrDateTo,4)) & "年" & cstr(mid(agstrDateTo,6,2)) & "月" & cstr(right(agstrDateTo,2)) & "日" 
	'決算日
	agstrKessanD = Request("hidKessanD")
	'決算月
	agstrKessanM = Request("hidKessanM")
	'年度ﾌﾗｸﾞ
	agintNendoFlg = Request("hidNendoFlg")
	'月度ﾌﾗｸﾞ
	agintGetudoFlg = Request("hidGetudoFlg")
		
	'店舗CD
	agintTenpoData	= replace(Request("selTenpo")," ","")
	
	'部門CD
	agintBumonData	= replace(Request("selBumon")," ","")
	
	'大分類CD
	agintDaiBunruiData	= replace(Request("selDaiBunrui")," ","")
	
	'中分類CD
	agintCyuBunruiData	= replace(Request("selCyuBunrui")," ","")
	
	'作成日時ｾｯﾄ
	agstrSysDate = cfSetDatetime()

	'----------------------------------------------
	'参照期間対象ﾁｪｯｸ(管理者以外)
	'----------------------------------------------
    If Trim(Session("ComType")) <> CON_ASPIT Then

        Select Case CLng(agstrPrcID)
        Case 0
            aplngSelCdList = aglngKigyoCd
            '企業セレクト
            xintOutKbn = 0
        Case 1,2
        	aplngSelCdList = Replace(CStr(Request("selKigyoList")), " ", "")
            If aplngSelCdList = "0" Then
        	    aplngSelCdList = left(Replace(CStr(Request("selTenpo")), " ", ""),8)
                '店舗セレクト
                xintOutKbn = 1
            Else
                '企業セレクト
                xintOutKbn = 0
            End If 
        Case 3
        	aplngSelCdList = left(Replace(CStr(Request("selTenpo")), " ", ""),8)
            '店舗セレクト
            xintOutKbn = 1
        End Select

        If aplngSelCdList = "NOSELECT" Then
            aplngSelCdList = "0"
        End If

        xResult = afGetSanshoKikanByKigyo(xintOutKbn, aplngSelCdList, Request("hidKitenbi"), apstrSanshoDay)
        Select Case xResult
        Case SQL_SUCCESS
            If Not (afValidateTaishoKikan) Then
                Call asErrorHTML(13)
                Exit Sub
            End If
        Case SQL_DATA_NONE
        Case SQL_NG 
		    Call asErrorHTML(SQL_NG)
		    Exit Sub
        End Select

    End If
	
	'操作監視履歴(検索開始)
	if PG_KANSHI="ON" then
		call cfSrchWriteLog(true,agstrSysDate)
	end if

	'----------------------------------------------
	'　企業毎ループでワーク登録処理実行
	'----------------------------------------------
	'処理対象企業CD、店舗の設定
	Call afSetOutputKigyoTenpo
	
	'ｼﾞｰ、ｻﾞｰ、SVR
	if agstrPrcID <> "0" then
	
		'▽▽▽▽ 企業毎ループここから ▽▽▽▽
		For xIdx = 0 To apintKigyoCdLoopCnt - 1
	
			'☆☆☆　Satus表示　☆☆☆☆
				call csSetPGSTATUS_Bar(1)
			'☆☆☆　Satus表示　☆☆☆☆

			'処理対象企業CD、店舗CDのセット
			apstrKigyoCdLoop = aparrKigyoLoopDataTbl(xIdx)
		
			'対象期間チェック
			'在庫ｺﾝﾄﾛｰﾙﾃﾞｰﾀ取得
			if (afGetZaikoControl=false) then
				call asErrorHTML(agintError)
				exit Sub
			end if
			
			'在庫締日チェック
			if agstrDateTo > agstrDate_T then
				agintError = 10
				Call asErrorHTML(agintError)
				Exit Sub
			end if
			
			'未来日付チェック
			if agstrDateTo > agstrSysDate then
				agintError = 11
				Call asErrorHTML(agintError)
				Exit Sub
			end if

		next
		'△△△△ 企業毎ループここまで △△△△
		
		'変数初期化
		agintDataExist = 0
		apstrKigyoCdLoop = 0
		agstrSimeYM = 0
		agintTankaKbn = 0
		
	end if
	
	'▽▽▽▽ 企業毎ループここから ▽▽▽▽
	For xIdx = 0 To apintKigyoCdLoopCnt - 1
		
		'処理対象企業CD、店舗CDのセット
		apstrKigyoCdLoop = aparrKigyoLoopDataTbl(xIdx)
		apstrTenpoCdCSVLoop = aparrTenpoCSVLoopDataTbl(xIdx)

		'WKファイル作成
		if afGetWkData = false then
			if xIdx = apintKigyoCdLoopCnt - 1 AND agintDataExist = 0 then
				call asErrorHTML(agintError)
				Exit Sub
			end if
		end if	
	
	next
	'△△△△ 企業毎ループここまで △△△△
	
	'レポート出力
	if afOpenRpt = false then
		call asErrorHTML(agintError)
		Exit Sub
	end if	
	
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
'*  更新履歴　: 2010/04/26 Rev 10.4.26 新規作成 by 宮本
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
	
	
	'店舗CD
	xstrReqSelTenpoCSV = Replace(CStr(Request("selTenpo")), " ", "")

	select case agstrPrcID
	case "0"
		'企業CD
		xstrReqSelKigyoCSV = aglngKigyoCd
		
		if xstrReqSelTenpoCSV="" then		'店舗ﾛｸﾞｲﾝ時
			'店舗
			xstrReqSelTenpoCSV = apstrTenpoCd	
		end if
	case "1","2"
		'企業CD
		xstrReqSelKigyoCSV = Replace(CStr(Request("selKigyoList")), " ", "")
	case "3"
		'企業CD
		xstrReqSelKigyoCSV = left(Replace(CStr(Request("selTenpo")), " ", ""),8)
	
	end select

	'店舗選択無しの場合、全店舗分のCSV文字列を取得する
	If xstrReqSelTenpoCSV = "NOSELECT" Then
		If Not cfGetTenpoCSV(aglngKigyoCd, Session("LogonId"), "", Right(Session("PROCID"),1), xstrReqSelTenpoCSV, True, True, "", True) Then
			Call csOutputLogTxt(err.number, "afSetOutputKigyoTenpo(crw.asp):店舗CSV取得ｴﾗｰ", "Error", "ggr120")
			agintError = SQL_NG
			Exit Function
		End If
	Else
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
	Select Case agstrPrcID
		Case "0"	'★通常機能
			xSql = xSql & "  AND M_企業.企業CD = " & xstrReqSelKigyoCSV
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
	Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempTbl, true)	
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afSetOutputKigyoTenpo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "ggr120")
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
		
	afSetOutputKigyoTenpo = True
End Function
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
'*  更新履歴　: 2002/01/10 Ver 001 版数を001とする  by 高松
'*  更新履歴　: 2010/04/26 Rev 10.4.26 ｼﾞｰ、ｻﾞｰ、SVR対応、SVF化対応 by 宮本
'*            : Rev 12.5.23 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'*            : Rev 15.12.17 プレビュー時タイムアウト対応(ワーク作成時に大分類の絞込みを行わない。SELECT時に絞り込み) by tamura
'************************************************************************
Dim apstrSql			'SQL文
Dim xobjSvf				'帳票エンジン
	
	'-----*-----　デ　ー　タ　存　在　チ　ェ　ッ　ク　-----*-----*-----*-----*-----*-----*-----*-----*-----*-----*-----
	apstrSql = ""
	apstrSql = apstrSql & "SELECT 企業CD"
	apstrSql = apstrSql & ",企業CDL"
	apstrSql = apstrSql & ",企業名称L"
	apstrSql = apstrSql & ",企業名称R"
	apstrSql = apstrSql & ",売上日" 
	apstrSql = apstrSql & ",店舗CD"
	apstrSql = apstrSql & ",店舗名称"
	apstrSql = apstrSql & ",部門CD"
	apstrSql = apstrSql & ",部門名称"
	apstrSql = apstrSql & ",ﾒﾆｭｰCD"
	apstrSql = apstrSql & ",MIN(ﾒﾆｭｰ名称) AS ﾒﾆｭｰ名称"
	apstrSql = apstrSql & ",企業食材CD"
	apstrSql = apstrSql & ",企業食材名称"
	apstrSql = apstrSql & ",単位名称"
	apstrSql = apstrSql & ",SUM(出庫数量) AS 出庫数量" 
	apstrSql = apstrSql & ",SUM(出庫金額) AS 出庫金額"
	apstrSql = apstrSql & ",SUM(数量) AS 数量"
	apstrSql = apstrSql & ",'" & agintTenpoBumon & "' AS 検索条件" 
	if agintMenuSyoku = "1" then    '【メニュー別】
		apstrSql = apstrSql & ",単位名称"
		apstrSql = apstrSql & ",MAX(出庫単価) AS 出庫単価"
		apstrSql = apstrSql & ",売価"
		apstrSql = apstrSql & ",SUM(売価金額) AS 売価金額"
		apstrSql = apstrSql & ",原価"
		apstrSql = apstrSql & ",SUM(原価金額) AS 原価金額"
		apstrSql = apstrSql & " FROM SVG_売上出庫一覧" 
		apstrSql = apstrSql & " WHERE SESSIONID = '" & SESSION.SessionID & "'" 
		apstrSql = apstrSql & " AND 作成日時 = '" & agstrSysDate & "'" 
		apstrSql = apstrSql & " GROUP BY 店舗CD,店舗名称,部門CD,部門名称,ﾒﾆｭｰCD,企業食材CD,企業食材名称," 
		apstrSql = apstrSql & "          単位名称,売価,原価," 
		apstrSql = apstrSql & "          企業CD,企業CDL,企業名称L,企業名称R,売上日" 
		apstrSql = apstrSql & " ORDER BY 企業CD,店舗CD,部門CD,ﾒﾆｭｰCD,売価,企業食材CD"
	else                               '【食材別】
		apstrSql = apstrSql & ",大分類CD"
		apstrSql = apstrSql & ",大分類名称"
		apstrSql = apstrSql & ",中分類CD"
		apstrSql = apstrSql & ",中分類名称"
		apstrSql = apstrSql & ",'" & agintSyukoKbn & "' AS 出庫区分" 
		apstrSql = apstrSql & " FROM SVG_売上出庫一覧 " 
		apstrSql = apstrSql & " WHERE SESSIONID = '" & SESSION.SessionID & "'" 
		apstrSql = apstrSql & " AND 作成日時 = '" & agstrSysDate & "'" 
		select case agintSyukoKbn   
		case "0" '【売上出庫の場合】
			apstrSql = apstrSql & " AND ﾒﾆｭｰCD <> '0' "
		case "1" '【入力出庫の場合】
			apstrSql = apstrSql & " AND ﾒﾆｭｰCD = '0' "
		end select
		If agintDaiBunruiData <> "NOSELECT" Then
			apstrSql = apstrSql & " AND 大分類CD=" & agintDaiBunruiData
		End If
		If agintCyuBunruiData <> "NOSELECT" Then
			apstrSql = apstrSql & " AND 中分類CD=" & agintCyuBunruiData
		End If
		apstrSql = apstrSql & " GROUP BY 店舗CD,店舗名称,部門CD,部門名称,ﾒﾆｭｰCD," 
		apstrSql = apstrSql & "          大分類CD,大分類名称,中分類CD,中分類名称,企業食材CD,企業食材名称,単位名称," 
		apstrSql = apstrSql & "          企業CD,企業CDL,企業名称L,企業名称R,売上日" 
		if agstrPrcID = 3 then
			apstrSql = apstrSql & " ORDER BY 店舗CD,部門CD,大分類CD,中分類CD,企業食材CD,ﾒﾆｭｰCD"
		else
			apstrSql = apstrSql & " ORDER BY 企業CD,店舗CD,部門CD,大分類CD,中分類CD,企業食材CD,ﾒﾆｭｰCD"
		end if
	end if
	
	'SQL実行
	select case cfMkArraySearchData(apstrSql,aglngMeisaiCnt,agstrMeisaiTbl,True)
	case SQL_NG
	'ｴﾗｰ
		agintError = SQL_NG
		call csOutputLogTxt(Err.Number,"afOpenRpt(crw.asp):" & Err.Description & "【SQL】" & apstrSql, "Error", "ggr120")
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = SQL_DATA_NONE
		exit function
	case SQL_SUCCESS
	end select
	

	'ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ作成
	'★★★★ここから★★★★★

	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor

	if agintMenuSyoku = "1" then    '【メニュー別】
		xobjSvf.pLayoutFileName = "ggr120_1.xml"
	else                               '【食材別】
		if agintSyukoKbn <> "1" then
			'【売上出庫、全ての場合】
			xobjSvf.pLayoutFileName = "ggr120_2.xml"
		else
			'【入力出庫の場合】
			xobjSvf.pLayoutFileName = "ggr120_3.xml"
		end if
	end if

	'データ抽出SQL
	xobjSvf.pSql = apstrSql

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

	afOpenRpt = true

end function
%>

<%
function afGetWkData()
'************************************************************************
'*  関数名　　: function afGetWkData() 
'*  版数　　　: 001
'*  機能概要　: WKファイル作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/10 Ver 001 版数を001とする  by 高松
'*  更新履歴　: 2010/04/26 Rev 10.4.26 ｼﾞｰ、ｻﾞｰ、SVR対応、SVF化対応 by 宮本
'*  更新履歴　: Rev 14.1.7 ﾌﾟﾚﾋﾞｭｰ時のﾀｲﾑｱｳﾄ対応（ﾀｲﾑｱｳﾄ時間を延長） by 高木
'*            : Rev 15.12.17 プレビュー時タイムアウト対応(ワーク作成時に大分類の絞込みを行わない。SELECT時に絞り込み) by tamura
'*            : Rev 16.2.18  プレビュー時タイムアウト対応(A_日別ﾒﾆｭｰF、G_出庫F temp対応) by tamura
'************************************************************************
Dim apstrSql			'SQL文
Dim apintIndex			'ﾙｰﾌﾟｶｳﾝﾀ
Dim aplngTanka          '単価
Dim apstrGetudo         '年月度

Dim xstrItemKigyoCD_L	'企業CDL
Dim xstrItemKigyoNM_L	'企業名称L
Dim xstrItemKigyoDisp_R	'企業名称R
Dim xstrItemTenpoNM		'店舗名称
Dim xstrJoinSql

	afGetWkData = false

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next


	'通常
	if agstrPrcID = 0 then
	
		'締め年月
		agstrSimeYM = Request("hidSimeYM")
	
		'単価計算区分
		agintTankaKbn = Request("hidTankaKbn")

	else	'ｼﾞｰ、ｻﾞｰ、SVR
		'在庫ｺﾝﾄﾛｰﾙﾃﾞｰﾀ取得
		if (afGetZaikoControl=false) then
			call asErrorHTML(agintError)
			exit function
		end if
	end if
	
	'締め年月対象期間From・To
	if agstrSimeYM = "" then
		agstrDate_F = "0000/00/00"
		agstrDate_T = "0000/00/00"
	else
		call csGetGetudoDate(agstrSimeYM,right("00" & agstrKessanD,2),agintGetudoFlg,agstrDate_F,agstrDate_T)
	end if

	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(Session("wk_ComCD"), Session("wk_BrcCD"), Session("wk_ComType"), "G_出庫F", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, True) Then
		'エラー
		apintError = 99
		Call csOutputLogTxt(err.number, "afGetWkData(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error","ggr120")
		Exit Function
	End If


	'DB接続
	Call cfConnectDatabase
	'**************** A_日別ﾒﾆｭｰF temp化 ****************
	apstrSql = "SELECT * INTO #temp_hibetsumenu "
	apstrSql = apstrSql & " FROM A_日別ﾒﾆｭｰF WITH(NOLOCK) "
	apstrSql = apstrSql & " WHERE 企業CD = " & apstrKigyoCdLoop
	If agintTenpoData <> "NOSELECT" Then
		apstrSql = apstrSql & "   AND 店舗CD = " & apstrTenpoCdCSVLoop
	Else
		apstrSql = apstrSql & "   AND 店舗CD IN(" & apstrTenpoCdCSVLoop & ")"
	End If
	apstrSql = apstrSql & "   AND 売上日 >= '" & agstrDateFrom & "'"
	apstrSql = apstrSql & "   AND 売上日 <= '" & agstrDateTo & "'"
	apstrSql = apstrSql & ";"
	'**************** G_出庫F temp化 ****************
	apstrSql = apstrSql & "SELECT * INTO #temp_syukko "
	apstrSql = apstrSql & " FROM G_出庫F WITH(NOLOCK) "
	apstrSql = apstrSql & " WHERE 企業CD = " & apstrKigyoCdLoop
	If agintTenpoData <> "NOSELECT" Then
		apstrSql = apstrSql & "   AND 店舗CD = " & apstrTenpoCdCSVLoop
	Else
		apstrSql = apstrSql & "   AND 店舗CD IN(" & apstrTenpoCdCSVLoop & ")"
	End If
	apstrSql = apstrSql & "   AND 出庫日 >= '" & agstrDateFrom & "'"
	apstrSql = apstrSql & "   AND 出庫日 <= '" & agstrDateTo & "'"
	If agintTenpoBumon = "2" And agintBumonData <> "NOSELECT" Then    '【部門別の場合】
		apstrSql = apstrSql & "   AND 部門CD = " & agintBumonData
	Else
		apstrSql = apstrSql & "   AND 部門CD >= 0"
	End If
	If agintMenuSyoku = "1" Then
		'★★★ メニュー別 ★★★
		apstrSql = apstrSql & "   AND G_出庫F.出庫区分 = 0 "
	End If
	apstrSql = apstrSql & ";"
	
	'**************** ワークINSERT ****************
	apstrSql = apstrSql & "INSERT INTO SVG_売上出庫一覧"
	apstrSql = apstrSql & "     ( SESSIONID"
	apstrSql = apstrSql & "     , 作成日時"
	apstrSql = apstrSql & "     , 企業CD"
	apstrSql = apstrSql & "     , 企業CDL"
	apstrSql = apstrSql & "     , 企業名称L"
	apstrSql = apstrSql & "     , 企業名称R"
	apstrSql = apstrSql & "     , 売上日"
	apstrSql = apstrSql & "     , 出庫日"
	apstrSql = apstrSql & "     , 店舗CD"
	apstrSql = apstrSql & "     , 店舗名称"
	apstrSql = apstrSql & "     , 部門CD"
	apstrSql = apstrSql & "     , 部門名称"
	apstrSql = apstrSql & "     , 企業食材CD"
	apstrSql = apstrSql & "     , 企業食材名称"
	apstrSql = apstrSql & "     , ﾒﾆｭｰCD"
	apstrSql = apstrSql & "     , ﾒﾆｭｰ名称"
	apstrSql = apstrSql & "     , 単位名称"
	apstrSql = apstrSql & "     , 大分類CD"
	apstrSql = apstrSql & "     , 大分類名称"
	apstrSql = apstrSql & "     , 中分類CD"
	apstrSql = apstrSql & "     , 中分類名称"
	apstrSql = apstrSql & "     , 出庫数量"
	apstrSql = apstrSql & "     , 出庫単価"
	apstrSql = apstrSql & "     , 出庫金額"
	apstrSql = apstrSql & "     , 数量"
	apstrSql = apstrSql & "     , 売価"
	apstrSql = apstrSql & "     , 売価金額"
	apstrSql = apstrSql & "     , 原価"
	apstrSql = apstrSql & "     , 原価金額 "
	apstrSql = apstrSql & "     ) "
	'**************** SELECT句 ****************
	apstrSql = apstrSql & "SELECT '" & SESSION.SessionID & "'"
	apstrSql = apstrSql & "     , '" &  agstrSysDate & "'"
	apstrSql = apstrSql & "     , " & apstrKigyoCdLoop
	'企業CDLがNULLの場合、企業CDL,企業名称LはNULL
	If xstrItemKigyoCD_L = "NULL" Then
		apstrSql = apstrSql & "     , " & xstrItemKigyoCD_L   & " AS 企業CDL"
		apstrSql = apstrSql & "     , " & xstrItemKigyoNM_L   & " AS 企業名称L"
	Else
		apstrSql = apstrSql & "     , MAX(" & xstrItemKigyoCD_L   & ") AS 企業CDL"
		apstrSql = apstrSql & "     , MAX(" & xstrItemKigyoNM_L   & ") AS 企業名称L"
	End If
	'企業名称RがNULLの場合、企業名称RはNULL	
	If xstrItemKigyoDisp_R = "NULL" Then
		apstrSql = apstrSql & "     , " & xstrItemKigyoDisp_R & " AS 企業名称R"
	Else
		apstrSql = apstrSql & "     , MAX(" & xstrItemKigyoDisp_R & ") AS 企業名称R"
	End If
	apstrSql = apstrSql & "     , '" & agstrDate & "' AS 売上日 "
	apstrSql = apstrSql & "     , G_出庫F.出庫日"
	apstrSql = apstrSql & "     , G_出庫F.店舗CD"
	apstrSql = apstrSql & "     , M_店舗.店舗名称"
	If agintTenpoBumon = "2" Then    '【部門別の場合】
		apstrSql = apstrSql & "     , G_出庫F.部門CD"
		apstrSql = apstrSql & "     , VM_部門.部門名称"
	Else
		apstrSql = apstrSql & "     , 0"
		apstrSql = apstrSql & "     , ''"
	End If
	apstrSql = apstrSql & "     , G_出庫F.企業食材CD"
	apstrSql = apstrSql & "     , VM_企業店舗食材.企業食材名称"
	apstrSql = apstrSql & "     , G_出庫F.ﾒﾆｭｰCD"
	apstrSql = apstrSql & "     , Min(VA_日別ﾒﾆｭｰF.ﾒﾆｭｰ名称)"
	apstrSql = apstrSql & "     , M_単位.単位名称"
	if agintMenuSyoku = "1" then
		'★★★ メニュー別 ★★★
		apstrSql = apstrSql & "     , NULL"
		apstrSql = apstrSql & "     , NULL"
		apstrSql = apstrSql & "     , NULL"
		apstrSql = apstrSql & "     , NULL"
		apstrSql = apstrSql & "     , ISNULL(SUM(G_出庫F.出庫数量),0) AS 出庫数量"
		apstrSql = apstrSql & "     , ISNULL(MAX(G_出庫F.出庫単価),0) AS 出庫単価"
		apstrSql = apstrSql & "     , ISNULL(SUM(G_出庫F.出庫金額),0) AS 出庫金額"
		apstrSql = apstrSql & "     , ISNULL(SUM(VA_日別ﾒﾆｭｰF.数量),0) AS 数量"
		apstrSql = apstrSql & "     , ISNULL(VA_日別ﾒﾆｭｰF.売価,0) AS 売価"
		apstrSql = apstrSql & "     , ISNULL(SUM(VA_日別ﾒﾆｭｰF.売価金額),0) AS 売価金額"
		apstrSql = apstrSql & "     , ISNULL(VA_日別ﾒﾆｭｰF.原価,0) AS 原価"
		apstrSql = apstrSql & "     , ISNULL(SUM(VA_日別ﾒﾆｭｰF.原価金額),0) AS 原価金額"
	else
		'★★★ 食材別 ★★★
		apstrSql = apstrSql & "     , VM_大分類.大分類CD"
		apstrSql = apstrSql & "     , VM_大分類.大分類名称"
		apstrSql = apstrSql & "     , VM_中分類.中分類CD"
		apstrSql = apstrSql & "     , VM_中分類.中分類名称"
		apstrSql = apstrSql & "     , SUM(G_出庫F.出庫数量) AS 出庫数量"
		If agintSyukoKbn = "2" Then    '【全ての場合】
			apstrSql = apstrSql & "     , ISNULL(MAX(G_出庫F単価.出庫単価), MAX(G_出庫F.出庫単価)) AS 出庫単価"
		Else
			apstrSql = apstrSql & "     , ISNULL(MAX(G_出庫F.出庫単価),0) AS 出庫単価"
		End If
		apstrSql = apstrSql & "     , ISNULL(SUM(G_出庫F.出庫金額),0) AS 出庫金額"
		apstrSql = apstrSql & "     , ISNULL(SUM(VA_日別ﾒﾆｭｰF.数量),0) AS 数量"
		apstrSql = apstrSql & "     , 0 AS 売価"
		apstrSql = apstrSql & "     , 0 AS 売価金額"
		apstrSql = apstrSql & "     , 0 AS 原価"
		apstrSql = apstrSql & "     , 0 AS 原価金額"
	End If
	'**************** FROM句 ****************
	apstrSql = apstrSql & "  FROM (SELECT 企業CD"
	apstrSql = apstrSql & "             , 店舗CD"
	apstrSql = apstrSql & "             , 部門CD"
	apstrSql = apstrSql & "             , 出庫日"
	apstrSql = apstrSql & "             , 出庫区分"
	apstrSql = apstrSql & "             , ﾒﾆｭｰCD"
	apstrSql = apstrSql & "             , 企業食材CD"
	apstrSql = apstrSql & "             , SUM(出庫数量) AS 出庫数量"
	apstrSql = apstrSql & "             , MAX(出庫単価) * SUM(出庫数量) AS 出庫金額"
	apstrSql = apstrSql & "             , MAX(出庫単価) AS 出庫単価"
	apstrSql = apstrSql & "          FROM #temp_syukko"
	apstrSql = apstrSql & "         GROUP BY"
	apstrSql = apstrSql & "               企業CD"
	apstrSql = apstrSql & "             , 店舗CD"
	apstrSql = apstrSql & "             , 部門CD"
	apstrSql = apstrSql & "             , 出庫日"
	apstrSql = apstrSql & "             , 出庫区分"
	apstrSql = apstrSql & "             , ﾒﾆｭｰCD"
	apstrSql = apstrSql & "             , 企業食材CD"
	apstrSql = apstrSql & "       ) G_出庫F"
	apstrSql = apstrSql & "  LEFT JOIN"
	apstrSql = apstrSql & "       VM_企業店舗食材"
	apstrSql = apstrSql & "    ON G_出庫F.企業CD=VM_企業店舗食材.企業CD"
	apstrSql = apstrSql & "   AND G_出庫F.店舗CD=VM_企業店舗食材.店舗CD"
	apstrSql = apstrSql & "   AND G_出庫F.企業食材CD=VM_企業店舗食材.企業食材CD"
	apstrSql = apstrSql & "  LEFT JOIN"
	apstrSql = apstrSql & "       M_単位"
	apstrSql = apstrSql & "    ON (CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & agstrDateTo & "'"
	apstrSql = apstrSql & "             THEN VM_企業店舗食材.単価単位"
	apstrSql = apstrSql & "             ELSE VM_企業店舗食材.新単価単位 END) = M_単位.単位CD"
	apstrSql = apstrSql & "  LEFT JOIN"
	apstrSql = apstrSql & "       M_店舗"
	apstrSql = apstrSql & "    ON G_出庫F.企業CD=M_店舗.企業CD"
	apstrSql = apstrSql & "   AND G_出庫F.店舗CD=M_店舗.店舗CD"
	If agintTenpoBumon = "2" Then    '【部門別の場合】
		apstrSql = apstrSql & "  LEFT JOIN"
		apstrSql = apstrSql & "       (SELECT 企業CD,店舗CD,部門CD,部門名称 FROM M_部門 UNION SELECT 企業CD,店舗CD,0 AS 部門CD,'未設定' AS 部門名称 FROM M_店舗) VM_部門"
		apstrSql = apstrSql & "    ON G_出庫F.企業CD=VM_部門.企業CD"
		apstrSql = apstrSql & "   AND G_出庫F.店舗CD=VM_部門.店舗CD"
		apstrSql = apstrSql & "   AND G_出庫F.部門CD=VM_部門.部門CD"
	End If
	If agintMenuSyoku = "1" Then 
		'★★★ メニュー別 ★★★
		apstrSql = apstrSql & "  LEFT JOIN"
		apstrSql = apstrSql & "       (SELECT 企業CD,店舗CD,0 AS 部門CD,売上日,ﾒﾆｭｰCD,MIN(ﾒﾆｭｰ名称) AS ﾒﾆｭｰ名称,ISNULL(MIN(売価),0) AS 売価,ISNULL(MIN(原価),0) AS 原価,ISNULL(SUM(数量),0) AS 数量,ISNULL(SUM(売価金額),0) AS 売価金額,ISNULL(SUM(原価金額),0) AS 原価金額 FROM #temp_hibetsumenu GROUP BY 企業CD,店舗CD,売上日,ﾒﾆｭｰCD) VA_日別ﾒﾆｭｰF"
		apstrSql = apstrSql & "    ON G_出庫F.企業CD=VA_日別ﾒﾆｭｰF.企業CD"
		apstrSql = apstrSql & "   AND G_出庫F.店舗CD=VA_日別ﾒﾆｭｰF.店舗CD"
		If agintTenpoBumon = "2" Then    '【部門別の場合】
			apstrSql = apstrSql & "   AND G_出庫F.部門CD=VA_日別ﾒﾆｭｰF.部門CD"
		End If
		apstrSql = apstrSql & "   AND G_出庫F.出庫日=VA_日別ﾒﾆｭｰF.売上日"
		apstrSql = apstrSql & "   AND G_出庫F.ﾒﾆｭｰCD=VA_日別ﾒﾆｭｰF.ﾒﾆｭｰCD"
		apstrSql = apstrSql & "  LEFT JOIN"
		apstrSql = apstrSql & "       M_店舗ﾒﾆｭｰ"
		apstrSql = apstrSql & "    ON G_出庫F.企業CD=M_店舗ﾒﾆｭｰ.企業CD"
		apstrSql = apstrSql & "   AND M_店舗.業態CD=M_店舗ﾒﾆｭｰ.業態CD"
		apstrSql = apstrSql & "   AND G_出庫F.店舗CD=M_店舗ﾒﾆｭｰ.店舗CD"
		apstrSql = apstrSql & "   AND G_出庫F.ﾒﾆｭｰCD=M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD"
	Else
		'★★★ 食材別 ★★★
		apstrSql = apstrSql & "  LEFT JOIN"
		apstrSql = apstrSql & "       (SELECT 企業CD,店舗CD,0 AS 部門CD,売上日,ﾒﾆｭｰCD,IsNull(MIN(ﾒﾆｭｰ名称), '') AS ﾒﾆｭｰ名称,ISNULL(SUM(数量),0) AS 数量 FROM #temp_hibetsumenu GROUP BY 企業CD,店舗CD,売上日,ﾒﾆｭｰCD) VA_日別ﾒﾆｭｰF"
		apstrSql = apstrSql & "    ON G_出庫F.企業CD=VA_日別ﾒﾆｭｰF.企業CD"
		apstrSql = apstrSql & "   AND G_出庫F.店舗CD=VA_日別ﾒﾆｭｰF.店舗CD"
		if agintTenpoBumon = "2" then    '【部門別の場合】
			apstrSql = apstrSql & "   AND G_出庫F.部門CD=VA_日別ﾒﾆｭｰF.部門CD"
		end if
		apstrSql = apstrSql & "   AND G_出庫F.出庫日=VA_日別ﾒﾆｭｰF.売上日"
		apstrSql = apstrSql & "   AND G_出庫F.ﾒﾆｭｰCD=VA_日別ﾒﾆｭｰF.ﾒﾆｭｰCD"
		if agintSyukoKbn = "2" then      '【全ての場合】
			if agintTenpoBumon = "2" then    '【部門別の場合】
				apstrSql = apstrSql & "  LEFT JOIN"
				apstrSql = apstrSql & "       (SELECT 企業CD,店舗CD,部門CD,出庫日,企業食材CD,ISNULL(MAX(出庫単価),0) AS 出庫単価 FROM G_出庫F WHERE 出庫区分 = 0 GROUP BY 企業CD,店舗CD,部門CD,出庫日,企業食材CD) G_出庫F単価 "
			else
				apstrSql = apstrSql & "  LEFT JOIN"
				apstrSql = apstrSql & "       (SELECT 企業CD,店舗CD,出庫日,企業食材CD,ISNULL(MAX(出庫単価),0) AS 出庫単価 FROM G_出庫F WHERE 出庫区分 = 0 GROUP BY 企業CD,店舗CD,出庫日,企業食材CD) G_出庫F単価"
			end if
			apstrSql = apstrSql & "    ON G_出庫F.企業CD=G_出庫F単価.企業CD"
			apstrSql = apstrSql & "   AND G_出庫F.店舗CD=G_出庫F単価.店舗CD"
			if agintTenpoBumon = "2" then    '【部門別の場合】
				apstrSql = apstrSql & "   AND G_出庫F.部門CD=G_出庫F単価.部門CD"
			end if
			apstrSql = apstrSql & "   AND G_出庫F.出庫日=G_出庫F単価.出庫日"
			apstrSql = apstrSql & "   AND G_出庫F.企業食材CD=G_出庫F単価.企業食材CD"
		end if
		apstrSql = apstrSql & "  LEFT JOIN (SELECT 企業CD,大分類CD,大分類名称 FROM M_大分類 "
		apstrSql = apstrSql & "            UNION SELECT 企業CD,0 AS 大分類CD,'未設定' AS 大分類名称 FROM M_企業) VM_大分類"
		apstrSql = apstrSql & "    ON VM_企業店舗食材.企業CD=VM_大分類.企業CD"
		apstrSql = apstrSql & "   AND VM_企業店舗食材.大分類CD=VM_大分類.大分類CD"
		apstrSql = apstrSql & "  LEFT JOIN (SELECT 企業CD,大分類CD,中分類CD,中分類名称 FROM M_中分類 "
		apstrSql = apstrSql & "            UNION SELECT 企業CD,大分類CD,0 AS 中分類CD,'未設定' AS 中分類名称 FROM "
		apstrSql = apstrSql & "                 (SELECT 企業CD,大分類CD,大分類名称 FROM M_大分類 "
		apstrSql = apstrSql & "            UNION SELECT 企業CD,0 AS 大分類CD,'未設定' AS 大分類名称 FROM M_企業) VM_大分類２) VM_中分類"
		apstrSql = apstrSql & "    ON VM_企業店舗食材.企業CD=VM_中分類.企業CD"
		apstrSql = apstrSql & "   AND VM_企業店舗食材.大分類CD=VM_中分類.大分類CD"
		apstrSql = apstrSql & "   AND VM_企業店舗食材.中分類CD=VM_中分類.中分類CD"
	End If
	apstrSql = apstrSql & xstrJoinSql
	'**************** WHERE句 ****************
	apstrSql = apstrSql & " WHERE G_出庫F.企業CD = " & apstrKigyoCdLoop
	If agintTenpoData <> "NOSELECT" Then
		apstrSql = apstrSql & "   AND G_出庫F.店舗CD = " & apstrTenpoCdCSVLoop
	Else
		apstrSql = apstrSql & "   AND G_出庫F.店舗CD IN(" & apstrTenpoCdCSVLoop & ")"
	End If
	apstrSql = apstrSql & "   AND G_出庫F.出庫日 >= '" & agstrDateFrom & "'"
	apstrSql = apstrSql & "   AND G_出庫F.出庫日 <= '" & agstrDateTo & "'"
	If agintTenpoBumon = "2" And agintBumonData <> "NOSELECT" Then    '【部門別の場合】
		apstrSql = apstrSql & "   AND G_出庫F.部門CD = " & agintBumonData
	Else
		apstrSql = apstrSql & "   AND G_出庫F.部門CD >= 0"
	End If
	If agintMenuSyoku = "1" Then
		'★★★ メニュー別 ★★★
		apstrSql = apstrSql & "   AND G_出庫F.出庫区分 = 0 "
	Else
		'★★★ 食材別 ★★★
        '大分類、中分類の絞込みをSELECT時に移動(タイムアウト対応のため)
	End If
	'**************** GROUP BY句 ****************
	apstrSql = apstrSql & " GROUP BY"
	apstrSql = apstrSql & "       G_出庫F.店舗CD"
	apstrSql = apstrSql & "     , M_店舗.店舗名称"
	apstrSql = apstrSql & "     , G_出庫F.出庫日"
	apstrSql = apstrSql & "     , G_出庫F.出庫区分"
	apstrSql = apstrSql & "     , G_出庫F.ﾒﾆｭｰCD"
	apstrSql = apstrSql & "     , G_出庫F.企業食材CD"
	apstrSql = apstrSql & "     , VM_企業店舗食材.企業食材名称"
	apstrSql = apstrSql & "     , M_単位.単位名称"
	If agintTenpoBumon = "2" Then    '【部門別の場合】
		apstrSql = apstrSql & "     , G_出庫F.部門CD"
		apstrSql = apstrSql & "     , VM_部門.部門名称"
	End If
	If agintMenuSyoku = "1" Then
		'★★★ メニュー別 ★★★
		apstrSql = apstrSql & "     , VA_日別ﾒﾆｭｰF.売価"
		apstrSql = apstrSql & "     , VA_日別ﾒﾆｭｰF.原価"
	Else
		'★★★ 食材別 ★★★
		apstrSql = apstrSql & "     , VM_大分類.大分類CD"
		apstrSql = apstrSql & "     , VM_大分類.大分類名称"
		apstrSql = apstrSql & "     , VM_中分類.中分類CD"
		apstrSql = apstrSql & "     , VM_中分類.中分類名称"
	End If
    
    '-- ﾀｲﾑｱｳﾄ時間を延長 Rev 14.1.7 by 高木
    objconn.commandtimeout=120
	
	'SQL実行
    objRS.Open apstrSql,objConn
    if err<>0 then
		'ﾒｯｾｰｼﾞ表示
		agintError = SQL_NG
		call csOutputLogTxt(Err.Number,"afGetWkData(crw.asp):" & Err.Description & "【SQL】" & apstrSql, "Error", "ggr120")
		exit function
	end if
	
	'ﾃﾞｰﾀﾍﾞｰｽｸﾛｰｽﾞ
	call cfCloseDatabase
	
'Rev 11.11.2 不要処理のコメント化 start
'
'	'-----*-----　単　価　・　金　額　の　更　新　-----*-----*-----*-----*-----*-----*-----*-----*-----*-----*-----
'	apstrSql = " SELECT 出庫日,企業CD,店舗CD,部門CD,企業食材CD,ﾒﾆｭｰCD,出庫数量 FROM SVG_売上出庫一覧" 
'	apstrSql = apstrSql & " WHERE 企業CD = " & apstrKigyoCdLoop & " AND" 
'	apstrSql = apstrSql & " SESSIONID = '" & SESSION.SessionID & "' AND" 
'	apstrSql = apstrSql & " 作成日時 = '" & agstrSysDate & "'" 
'	apstrSql = apstrSql & " ORDER BY 出庫日,店舗CD,部門CD,企業食材CD,ﾒﾆｭｰCD"
'	
'	select case cfMkArraySearchData(apstrSql,aglngMeisaiCnt,agstrMeisaiTbl,True)
'	case SQL_NG
'	'ｴﾗｰ
'		agintError = SQL_NG
'		call csOutputLogTxt(Err.Number,"afGetWkData(crw.asp):" & Err.Description & "【SQL】" & apstrSql, "Error", "ggr120")
'		exit function
'	case SQL_DATA_NONE
'	'検索ﾃﾞｰﾀ無し
'		agintError = SQL_DATA_NONE
'		exit function
'	case SQL_SUCCESS
'	end select
'	
'	for apintIndex = 0 to aglngMeisaiCnt - 1 step 1
'		if agstrMeisaiTbl(0,apintIndex) <= agstrDate_T then
'			'年月取得
'			call csGetGetudo(agstrMeisaiTbl(0,apintIndex),agstrKessanD,agintGetudoFlg,apstrGetudo)
'			'G_在庫履歴F　ＲＥＡＤ
'			apstrSql = ""
'			if agintTankaKbn = "0" then
'				apstrSql = apstrSql & "SELECT 当月末最終仕入出庫単価 "
'			else
'				apstrSql = apstrSql & "SELECT 当月末月別総平均単価 "
'			end if
'			apstrSql = apstrSql & "FROM G_在庫履歴F "
'			apstrSql = apstrSql & "WHERE 企業CD = " & apstrKigyoCdLoop & " AND"
'			apstrSql = apstrSql & "      店舗CD=" & agstrMeisaiTbl(2,apintIndex) & " AND"
'			if agintTenpoBumon = "2" then    '【部門別の場合】
'				apstrSql = apstrSql & "  部門CD = " & agstrMeisaiTbl(3,apintIndex) & " AND"
'			else
'				apstrSql = apstrSql & "  部門CD >=0 AND"
'			end if
'			apstrSql = apstrSql & "      企業食材CD='" & agstrMeisaiTbl(4,apintIndex) & "' AND"
'			apstrSql = apstrSql & "      年月='" & apstrGetudo & "'"
'			
'			Select Case cfGetSearchData(apstrSql,aplngTanka,true)
'			case SQL_NG
'			'ｴﾗｰ
'				agintError = SQL_NG
'				call csOutputLogTxt(Err.Number,"afGetWkData(crw.asp):" & Err.Description & "【SQL】" & apstrSql, "Error", "ggr120")
'				exit function
'			case SQL_DATA_NONE
'			'検索ﾃﾞｰﾀ無し
'				aplngTanka = 0
'			end select
'			
'			'WKファイル更新
'			call cfConnectDatabase 'DB接続
'			
'			apstrSql = ""
'			apstrSql = apstrSql & "UPDATE SVG_売上出庫一覧 SET "
'			apstrSql = apstrSql & "      出庫単価 = " & aplngTanka & ","
'			apstrSql = apstrSql & "      出庫金額 = " & Round(agstrMeisaiTbl(6,apintIndex) * aplngTanka) & " "
'			apstrSql = apstrSql & "WHERE 企業CD = " & apstrKigyoCdLoop & " AND"
'			apstrSql = apstrSql & "      SESSIONID = '" & SESSION.SessionID & "' AND" 
'			apstrSql = apstrSql & "      作成日時 = '" & agstrSysDate & "' AND" 
'			apstrSql = apstrSql & "      出庫日='" & agstrMeisaiTbl(0,apintIndex) & "' AND"
'			apstrSql = apstrSql & "      店舗CD=" & agstrMeisaiTbl(2,apintIndex) & " AND"
'			apstrSql = apstrSql & "      部門CD=" & agstrMeisaiTbl(3,apintIndex) & " AND"
'			apstrSql = apstrSql & "      企業食材CD='" & agstrMeisaiTbl(4,apintIndex) & "' AND"
'			apstrSql = apstrSql & "      ﾒﾆｭｰCD=" & agstrMeisaiTbl(5,apintIndex) 
'			
'			objRS.Open apstrSql,objConn
'   
'			if err<>0 then
'				'ﾒｯｾｰｼﾞ表示
'				agintError = SQL_NG
'				call csOutputLogTxt(Err.Number,"afGetWkData(crw.asp):" & Err.Description & "【SQL】" & apstrSql, "Error", "ggr120")
'				exit function
'			end if
'	
'			'ﾃﾞｰﾀﾍﾞｰｽｸﾛｰｽﾞ
'			call cfCloseDatabase
'		end if
'	next
'Rev 11.11.2 end
	
	agintDataExist = 1
	
	afGetWkData = true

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
'*  更新履歴　: 2002/01/10 Ver 001 版数を001とする  by 高松
'*  更新履歴　: 2010/04/26 Rev 10.4.26 ｼﾞｰ、ｻﾞｰ、SVR対応、SVF化対応 by 宮本
'************************************************************************
	Dim apstrMsg  'エラーメッセージ
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F
	call csClsPGSTATUS
'☆☆☆　Satus表示　☆☆☆☆

	'エラー分別
	select case apintError
		Case 10
			apstrMsg = "在庫管理日付より未来日付は入力できません。"
		Case 11
			apstrMsg = "未来日付は指定できません。"
		Case 12
			apstrMsg = "在庫基本マスタに必要なデータが存在しませんでした。"
		Case 13
		    '「参照期間外です。<br>年度：yyyy、月度：yyyy/mm、日：yyyy/mm/dd以降のデータが参照可能です。」
		    apstrMsg = "参照期間外です。<br>" & apstrSanshoDay & "以降のデータが参照可能です。"
		case SQL_DATA_NONE
			apstrMsg = "検索データはありませんでした"
			'操作監視履歴(検索終了)
			if PG_KANSHI="ON" then
				call cfSrchWriteEndLog(true,agstrSysDate)
			end if
		case else
			apstrMsg = "処理がタイムアウトになりました。<br>時間をおいて再度実行してください"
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

<%
function afGetZaikoControl()
'************************************************************************
'*  関数名　　: function afGetZaikoControl() 
'*  版数　　　: 001
'*  機能概要　: 締め年月・単価計算区分取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: ｼﾞｰ、ｻﾞｰ、SVR専用
'*  更新履歴　: 2010/04/26 Rev 10.4.26 新規作成 by 宮本
'************************************************************************
	Dim apstrSql				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
	Dim apstrY
	Dim apstrM
	Dim agstrGetudo
	
	afGetZaikoControl = false 
	
	apstrSql = " SELECT 締年月,単価計算区分 FROM M_在庫ｺﾝﾄﾛｰﾙ" & _
			   " WHERE 企業CD=" & apstrKigyoCdLoop

	Select Case cfMkArraySearchData(apstrSql,apintKensu,apstrData,true)
	case SQL_NG
	'ｴﾗｰ
		Call csOutputLogTxt(err.number,"afGetZaikoControl(crw.asp):" & err.Description & "【SQL】" & apstrSql, "Error", "ggr120")
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 12
		exit function
	case SQL_SUCCESS
	end select
	
	'締め年月
	agstrSimeYM = apstrData(0,0)
	
	agstrGetudo = Request("hidGetudo")
	
	'締め年月対象期間From・To
	if isnull(agstrSimeYM) or agstrSimeYM = "" then
		apstrY = Datepart("yyyy",agstrGetudo& "/01")
		apstrM = right("00" & Datepart("m",agstrGetudo& "/01"),2)
	else
		'締年月＋2ヶ月
		apstrY = Datepart("yyyy",Dateadd("m",2,agstrSimeYM & "/01"))
		apstrM = right("00" & Datepart("m",Dateadd("m",2,agstrSimeYM & "/01")),2)
	end if
	call csGetGetudoDate(apstrY & "/" & apstrM,right("00" & agstrKessanD,2),agintGetudoFlg,agstrDate_F,agstrDate_T)
	
	'単価計算区分
	agintTankaKbn = apstrData(1,0)
	
	afGetZaikoControl = true

End function
%>
<%
Function afValidateTaishoKikan()
'************************************************************************
'*  関数名　　: Function afValidateTaishoKikan() 
'*  機能概要　: 参照期間対象チェック
'*  引数　　　: なし
'*  備考　　　:
'*  更新履歴　: Rev 16.5.23  [No.16_011] 検索条件制御(売上一部機能) 新規作成　by 江崎
'************************************************************************
Dim xYearFrom		'年FROM
Dim xMonthFrom		'月FROM
Dim xDayFrom		'日FROM

Dim xDate_F
Dim xDate_T

    afValidateTaishoKikan = False

	xYearFrom = Request("TaisyoFrom_Year")
	xMonthFrom = right("00" & Request("TaisyoFrom_Month"),2)
	xDayFrom = right("00" & Request("TaisyoFrom_Day"),2)

    '対象日付の最小値を取得
    If CLng(xYearFrom & xMonthFrom & xDayFrom) < CLng(Left(apstrSanshoDay,4) & Mid(apstrSanshoDay,6,2) & Right(apstrSanshoDay, 2)) Then
        Exit Function
    End If

    afValidateTaishoKikan = True

End Function    
 %>
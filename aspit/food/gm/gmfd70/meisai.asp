<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="./apcommon.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%=Master_StyleSheet %>">
<title>店舗実施メニュー選択マスタ</title>
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
<%
	Const TABLE_WIDTH = "600px"
	Const MENU_MODE="menu"	'処理モード(ﾒﾆｭｰ指定)
	Const TENPO_MODE="tenpo"'処理モード(店舗指定)
	Dim apShoriMode			'処理モード
	Dim apArrayTenpoTbl()	'店舗指定時配列ﾃｰﾌﾞﾙ
	Dim apTenpoArrayCnt		'店舗指定時配列ｶｳﾝﾄ
	Dim aglngKigyoCd		'企業CD
	Dim aglngRecCnt			'ﾚｺｰﾄﾞｶｳﾝﾄ
	Dim agintHyoujiKensu	'表示件数
	Dim apSakuseiTime		'作成日時

'ﾘｽﾄ用
	Dim aplsMenuCd			'ﾒﾆｭｰCD
	Dim aplsMenuNm			'ﾒﾆｭｰ名称
	Dim aplsGyotaiCd		'業態CD
	Dim aplsTenpoCd			'店舗CD
	Dim aplsTenpoNm			'店舗名称

'検索用
	Dim apksGyotaiCd		'業態CD
	Dim apksDate			'日付
	Dim apksMenuCdFrom		'ﾒﾆｭｰCD(From)
	Dim apksMenuCdTo		'ﾒﾆｭｰCD(To)
	Dim apksMenuNm			'ﾒﾆｭｰ名称
	Dim apksMenuNewNm		'ﾒﾆｭｰ新名称
	Dim apksTenpoCdFrom		'店舗CD(From)
	Dim apksTenpoCdTo		'店舗CD(To)
	Dim asksTenpoNm			'店舗名称

'絞込用
	Dim apsbGyotaiCd		'業態CD
	Dim apsbTenpoCd			'店舗CD
	Dim apsbTenpoCdFrom		'店舗CD(From)
	Dim apsbTenpoCdTo		'店舗CD(To)
	Dim apsbTenpoNm			'店舗名称
	Dim apsbSentaku			'選択状態
	Dim apsbDate			'日付
	Dim apsbMenuCdFrom		'ﾒﾆｭｰCD(From)
	Dim apsbMenuCdTo		'ﾒﾆｭｰCD(To)
	Dim apsbMenuNm			'ﾒﾆｭｰ名称
	Dim apsbMenuNewNm		'ﾒﾆｭｰ新名称

'更新用
	Dim apSentaku			'選択
	Dim apBaika				'売価
	Dim apTenpoCd			'店舗CD
	Dim apMenuCd			'ﾒﾆｭｰCD
	
'バグ対応用
	Dim aplngMenuCode		'メニューCD
	Dim apCheckboxList(2)
	Dim aglngTengyoCd
	Dim xBunruiKbn
	Dim xRcdNumber
	Dim xPageHoukou
	
	'メイン
	call asMain
	
Sub asMain()
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	' DB接続
	if Not(cfConnectDatabase) then
		call asDisplayMsg(200)
		call cfCloseDatabase
		exit sub
	end if
	
	'変数にｾｯﾄ
	call asDataSet
	
	'メイン処理
	select case apShoriMode
		case MENU_MODE
			'メニュー指定
			call asMeisaiMenuHtml()
		case TENPO_MODE
			' 店舗指定
			call asMeisaiTenpoHtml()
	end select
	
	' DB接続解除
	call cfCloseDatabase
	
end sub

'変数にｾｯﾄ
sub asDataSet()

	'処理モード
	apShoriMode = Request("ShoriMode")
	
	'企業CD
	 aglngKigyoCd = Session("WK_ComCD")
	 
	'ページ遷移方向
	xPageHoukou = Request("hidKensakuHoukou")
	'検索開始レコード位置設定
	xRcdNumber = Request("hidRcdNumber")
	if Err.Number <> 0 then
		call asDisplayMsg(Err.Number)
		exit sub
	end if

	'絞込表示件数
	 agintHyoujiKensu = Request("hidHyoujiKensu")
	 
	'作成時間
	if Request("hidSakuseiTime") = "" Then
		apSakuseiTime = cfSetDatetime()
	Else
		apSakuseiTime = Request("hidSakuseiTime")
	End If
	
	'選択(更新用)
	 apSentaku= Request("chkSelect")
	 apBaika =  Request("txtBaika")

	select case apShoriMode
		case MENU_MODE
			
			 apTenpoCd =  Request("hidTenpoCd")
		
			'ﾒﾆｭｰCD
			 aplsMenuCd = Request("hidlsMenuCd")
			'ﾒﾆｭｰ名称
			 aplsMenuNm = Request("hidMenuNm")
			'業態CD(ﾘｽﾄ情報)
			 aplsGyotaiCd = Request("hidlsGyotaiCd")
			'業態CD(検索情報)
			 apksGyotaiCd = Request("hidGyotaiCd")
			'日付
			 apksDate = Request("txtYear") & "/" & Request("selMonth") & "/" & Request("selDay")
			 if apksDate = "//" Then
				apksDate = "9999/99/99"
			 end if
			'ﾒﾆｭｰｺｰﾄﾞFrom
			 apksMenuCdFrom = Request("txtCodeFrom")
			'ﾒﾆｭｰｺｰﾄﾞTo
			 apksMenuCdTo = Request("txtCodeTo")
			'ﾒﾆｭｰ名称
			 apksMenuNm = Request("hidksMenuNm")
			'ﾒﾆｭｰ新名称
			 apksMenuNewNm = Request("txtNewName")
			 
		'絞込のデータ値			 
			'業態CD
			 apsbGyotaiCd = Request("hidsbGyotaiCd")
			'店舗CD
			 apsbTenpoCd = Request("hidsbTenpoCd")
			'店舗ｺｰﾄﾞFrom
			 apsbTenpoCdFrom = Request("hidTenpoCDFrom")
			'店舗ｺｰﾄﾞTo
			 apsbTenpoCdTo = Request("hidTenpoCDTo")
			'店舗名称
			 apsbTenpoNm = Request("hidTenpoNm")
			'選択
			 apsbSentaku = Request("hidHyoujiSelect")
			
		 case TENPO_MODE
			'ﾒﾆｭｰCD
		 	apMenuCd = Request("hidMenuCd")

			'店舗CD
			 aplsTenpoCd = Request("hidlsTenpoCd")
		    '店舗名称
			 aplsTenpoNm = Request("hidTenpoNm")
			
			'業態CD
			xStr = " SELECT 業態CD FROM M_店舗" & _
				   " WHERE 企業CD = " & aglngKigyoCd & _
				   " AND 店舗CD = " & aplsTenpoCd
			
			Select Case cfGetSearchData(xStr,aplsGyotaiCd,false)
			case SQL_NG
				'asHTMLComment(xStr)
				call asDisplayMsg(9903)
				exit sub
			case SQL_DATA_NONE
				call asDisplayMsg(1)
				exit sub
			end select
			
			'業態CD
			 apksGyotaiCd = Request("hidGyotaiCd")
			'店舗CD(From)
			 apksTenpoCdFrom = Request("hidTenpoCdFrom")
			'店舗CD(To)
			 apksTenpoCdTo = Request("hidTenpoCdTo")
			'店舗名称
			 asksTenpoNm = Request("hidksTenpoNm")
			'日付
			 apsbDate = Request("hidDate")
			'ﾒﾆｭｰCD(From)
			 apsbMenuCdFrom = Request("hidMenuCdFrom")
			'ﾒﾆｭｰCD(To)
			 apsbMenuCdTo = Request("hidMenuCdTo")
			'ﾒﾆｭｰ名称
			 apsbMenuNm = Request("hidsbMenuNm")
			'ﾒﾆｭｰ新名称
			 apsbMenuNewNm = Request("hidNewMenuNm")
			'選択(更新用)
			 apSentaku= Request("chkSelect")
		 end select
end sub

'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
'■　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　■
'■　　　　　　　　　　メニュー指定時用の処理　　　　　　　　　　　　　■
'■　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　■
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
sub asMeisaiMenuHtml()
'************************************************************************
'*  関数名      : Sub asMeisaiMenuHtml()
'*  版数        : 001
'*  機能概要    : メニュー指定のHTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/07/26 Ver 6.7.26 新規作成  by t.tanaka
'*          　　: Rev 12.5.25 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
Dim apCheckboxList	'チェックボックスのリスト
Dim xKeyCD			'KeyCD
Dim xIdx			'一時INDEX
Dim xIdx2			'一時INDEX
Dim xList			'一時リスト
Dim xAddList()		'一時リスト（更新INSERT対象）
Dim xRecCont		'更新件数
Dim xBunruiNm		'検索結果(OUT)（[ﾒﾆｭｰ分類名称]）
Dim xGyotaiNm		'検索結果(OUT)（業態名称)
Dim xResultValue	'検索結果戻り値
Dim xMenuCount		'メニューレコード数(OUT)
Dim xMenuTbl()		'メニュー格納テーブル(OUT)
Dim xArrayCnt		'INSERT用ﾃﾞｰﾀｶｳﾝﾄ
Dim xArrayTable()	'INSERT用ﾃﾞｰﾀﾃｰﾌﾞﾙ
Dim xPage			'現在ページ
Dim xPageMax		'総ページ数
Dim xTenpoCd		'店舗CD
Dim xSentaku		'選択(split用)
Dim xBaika			'売価(split用)
Dim xTenpo			'店舗(split用)
Dim xArrayTable2
Dim xArrayTable3
Dim xArrayTable4
Dim xArrayTable5
Dim xArrayTable6
Dim xArrayTable7
Dim xArrayTable8
Dim xArrayTable9
Dim xArrayTable10
Dim xArrayTable11
Dim xArrayTable12
Dim xArrayTable13
Dim xArrayTable14
Dim xArrayTable15
Dim xArrayTable16
Dim xArrayTable17
Dim xArrayTable18
Dim xArrayTable19

	'選択されたﾃﾞｰﾀを追加
	select case Request("hidKosinFlg")

		case "0"
		case "1","2"
			if apSentaku <> "" then
					xStr = ""
					xStr = xStr & " SELECT 企業CD, 業態CD, ﾒﾆｭｰ部門CD, ﾒﾆｭｰCD, ﾒﾆｭｰ名称"
					xStr = xStr & " , 売価, 原価, 原価率, 発注ﾘｰﾄﾞﾀｲﾑ, 消費税区分, 終了日, 予約日"
					xStr = xStr & " , 新予約日, 新ﾒﾆｭｰ部門CD, 新ﾒﾆｭｰ名称, 新売価, 新原価, 新原価率" 
					xStr = xStr & " , 新発注ﾘｰﾄﾞﾀｲﾑ, 新消費税区分"
					xStr = xStr & " FROM M_ﾒﾆｭｰ"
					xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
					xStr = xStr & " AND 業態CD = " & aplsGyotaiCd
					xStr = xStr & " AND ﾒﾆｭｰCD = '" & aplsMenuCd & "'"
					
					'検索データの取得
					xResultValue = cfMkArraySearchData(xStr,xArrayCnt,xArrayTable,False)
					select case xResultValue
					case SQL_NG
					'エラー時の処理
						Response.Write "<!--" & xStr & "-->"
						call asDisplayMsg(220)
				'		call cfCloseDatabase
						exit sub
					end select
					
					if xArrayCnt <> 0 then
						if isnull(xArrayTable(2,xIdx)) then
							 xArrayTable2 = "null"
						else
							xArrayTable2 = xArrayTable(2,xIdx)
						end if
						if isnull(xArrayTable(3,xIdx)) then
							 xArrayTable3 = "null"
						else
							xArrayTable3 = xArrayTable(3,xIdx)
						end if					
						if xArrayTable(4,xIdx) = null then
							 xArrayTable4 = "null"
						else
							xArrayTable4 = xArrayTable(4,xIdx)
						end if
						if xArrayTable(5,xIdx) = "" then
							xArrayTable5 = "null"
						else
							xArrayTable5 = xArrayTable(5,xIdx)
						end if
						if xArrayTable(6,xIdx) = "" then
							xArrayTable6 = "null"
						else
							xArrayTable6 = xArrayTable(6,xIdx)
						end if
						if xArrayTable(7,xIdx) = "" then
							xArrayTable7 = "null"
						else
							xArrayTable7 = xArrayTable(7,xIdx) 
						end if
						if xArrayTable(8,xIdx) = "" then
							xArrayTable8 = "null"
						else
							xArrayTable8 = xArrayTable(8,xIdx)
						end if
						if xArrayTable(9,xIdx) = "" then
							xArrayTable9 = "null"
						else
							xArrayTable9 = xArrayTable(9,xIdx)
						end if
						if xArrayTable(10,xIdx) = "" then
							xArrayTable10 = ""
						else
							xArrayTable10 = xArrayTable(10,xIdx)
						end if
						if xArrayTable(11,xIdx) = "" then
							xArrayTable11 = ""
						else
							xArrayTable11 = xArrayTable(11,xIdx)
						end if
						if xArrayTable(12,xIdx) = "" then
							xArrayTable12 = ""
						else
							xArrayTable12 = xArrayTable(12,xIdx)
						end if
						if isnull(xArrayTable(13,xIdx)) then
							xArrayTable13 = "null"
						else
							xArrayTable13 = xArrayTable(13,xIdx)
						end if
						if xArrayTable(14,xIdx) = "" then
							xArrayTable14 = ""
						else
							xArrayTable14 = xArrayTable(14,xIdx)
						end if
						if isnull(xArrayTable(15,xIdx)) then
							xArrayTable15 = "null"
						else
							xArrayTable15 = xArrayTable(15,xIdx)
						end if	
						if isnull(xArrayTable(16,xIdx)) then
							xArrayTable16 = "null"
						else
							xArrayTable16 = xArrayTable(16,xIdx)
						end if
						if isnull(xArrayTable(17,xIdx)) then
							xArrayTable17 = "null"
						else
							xArrayTable17 = xArrayTable(17,xIdx)
						end if
						if isnull(xArrayTable(18,xIdx)) then
							xArrayTable18 = "null"
						else
							xArrayTable18 = xArrayTable(18,xIdx)
						end if
						if isnull(xArrayTable(19,xIdx)) then
							xArrayTable19 = "null"
						else
							xArrayTable19 = xArrayTable(19,xIdx)
						end if
						
					xSentaku = split(apSentaku,",")
					xBaika = split(apBaika,",")
					xTenpo = split(apTenpoCd,",")
					
					for xIdx=0 to UBound(xSentaku)

						xStr = ""
						xStr = xStr & " INSERT INTO M_店舗ﾒﾆｭｰ(企業CD, 業態CD, 店舗CD, ﾒﾆｭｰ部門CD"
						xStr = xStr & " , ﾒﾆｭｰCD, ﾒﾆｭｰ名称, 売価, 原価, 原価率, 発注ﾘｰﾄﾞﾀｲﾑ, 消費税区分"
						xStr = xStr & " , 終了日, 予約日, 新予約日, 新ﾒﾆｭｰ部門CD, 新ﾒﾆｭｰ名称, 新売価"
						xStr = xStr & " , 新原価, 新原価率, 新発注ﾘｰﾄﾞﾀｲﾑ, 新消費税区分, ﾕｰｻﾞID, 更新日付)"
						xStr = xStr & " VALUES(" & aglngKigyoCd & ", " & aplsGyotaiCd
						xStr = xStr & " ," & xTenpo(xSentaku(xIdx)) & ", " & xArrayTable2
						xStr = xStr & " ,'" & xArrayTable3 & "','" & xArrayTable4 & "'"
						xStr = xStr & " ," & xBaika(xSentaku(xIdx)) & "," & xArrayTable6
						xStr = xStr & " ," & xArrayTable7 & "," & xArrayTable8
						xStr = xStr & " ," & xArrayTable9 & ",'" & xArrayTable10 & "'"
						xStr = xStr & " ,'" & xArrayTable11 & "','" & xArrayTable12 & "'"
						xStr = xStr & " ," & xArrayTable13 & ",'" & xArrayTable14 & "'"
						xStr = xStr & " ," & xArrayTable15 & "," & xArrayTable16
						xStr = xStr & " ," & xArrayTable17 & "," & xArrayTable18
						xStr = xStr & " ," & xArrayTable19 & ",'" & Session("LogonID") & "','" & cfSetDatetime() & "')" 
						
						' 直前までに発生しているエラーをクリア
						on error goto 0
						objConn.execute xStr, aglngRecCnt
						If ERR.NUMBER = 0 Then
							'ｴﾗｰﾛｸﾞ
							Call asInsLog(0,xStr,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
						Else
							'ｴﾗｰﾛｸﾞ
							Call asInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
							objConn.RollbackTrans
							Call asDisplayMsg(99)
							exit sub
						End If
					next
					if Request("hidKosinFlg")="2" then
						Call asDisplayMsg(1)
						exit sub
					end if
				end if
			end if
	end select

	xStr = ""
	xStr = xStr & " SELECT M_店舗.店舗CD,M_店舗.店舗名称,M_店舗ﾒﾆｭｰ1.ﾒﾆｭｰCD"
	xStr = xStr & " ,CASE WHEN M_店舗ﾒﾆｭｰ1.売価 IS NULL THEN M_ﾒﾆｭｰ1.売価 ELSE M_店舗ﾒﾆｭｰ1.売価 END AS 売価"
	xStr = xStr & " ,CASE WHEN M_店舗ﾒﾆｭｰ1.ﾒﾆｭｰCD IS NULL THEN 0 ELSE 1 END AS 変更F"
	xStr = xStr & " FROM M_店舗"
	xStr = xStr & " LEFT JOIN(SELECT 企業CD,業態CD, 店舗CD,ﾒﾆｭｰCD,売価 FROM M_店舗ﾒﾆｭｰ"
	xStr = xStr & " WHERE 企業CD =" &  aglngKigyoCd
	xStr = xStr & " AND 業態CD=" &  aplsGyotaiCd
	xStr = xStr & " AND ﾒﾆｭｰCD = '" & aplsMenuCd & "') AS M_店舗ﾒﾆｭｰ1"
	xStr = xStr & " ON M_店舗.店舗CD = M_店舗ﾒﾆｭｰ1.店舗CD AND "
	xStr = xStr & " M_店舗.業態CD = M_店舗ﾒﾆｭｰ1.業態CD AND "
	xStr = xStr & " M_店舗.企業CD = M_店舗ﾒﾆｭｰ1.企業CD "
	
	xStr = xStr & " ,(SELECT 売価 FROM M_ﾒﾆｭｰ"
	xStr = xStr & " WHERE 企業CD =" &   aglngKigyoCd
	xStr = xStr & " AND 業態CD=" &  aplsGyotaiCd
	xStr = xStr & " AND ﾒﾆｭｰCD = '" & aplsMenuCd & "') AS M_ﾒﾆｭｰ1"
	
	xStr = xStr & " WHERE M_店舗.企業CD=" & aglngKigyoCd
	xStr = xStr & " AND M_店舗.業態CD=" & aplsGyotaiCd
	
	'業態名称
	if apksGyotaiCd <> "0" then
		xStr = xStr & " AND M_店舗.業態CD = " & apksGyotaiCd
	end if

	'店舗コード
	xTenpoCd = split(apsbTenpoCd,",")
	if xTenpoCd(0) <> "NOSELECT" then
		xStr = xStr & " AND M_店舗.店舗CD IN (" & apsbTenpoCd & ")"
	end if

	'店舗コードFrom
	if apsbTenpoCdFrom = "" then
		xStr = xStr & " AND M_店舗.店舗CD >= 0"
	else
		xStr = xStr & " AND M_店舗.店舗CD >= " & apsbTenpoCdFrom
	end if
	
	'店舗コードTo
	if apsbTenpoCdTo = "" Then
		xStr = xStr & " AND M_店舗.店舗CD <= 9999"
	else
		xStr = xStr & " AND M_店舗.店舗CD <= " & apsbTenpoCdTo
	end if

	'店舗名称
	if apsbTenpoNm <> "" then
		xStr = xStr & " AND M_店舗.店舗名称 LIKE '%" & apsbTenpoNm & "%'"
	end if

	'選択状態
	select case apsbSentaku
	case 0
	case 1
		xStr = xStr & " AND M_店舗ﾒﾆｭｰ1.ﾒﾆｭｰCD IS NOT NULL"
	case 2
		xStr = xStr & " AND M_店舗ﾒﾆｭｰ1.ﾒﾆｭｰCD IS NULL"
	end select
	
	xStr = xStr & " ORDER BY M_店舗.店舗CD"	

	'検索データの取得
	xResultValue = cfMkSearchTbl(xStr,xPageHoukou,CInt(agintHyoujiKensu),xRcdNumber,xMenuCount,xMenuTbl,False)
	select case xResultValue
	case SQL_NG
	'エラー時の処理
		Response.Write "<!--" & xStr & "-->"
		call asDisplayMsg(220)
'		call cfCloseDatabase
		exit sub
	case SQL_DATA_NONE
	'データ無し処理
		'Response.Write "<!--" & xStr & "-->"
		call asDisplayMsg(221)
'		call cfCloseDatabase
		exit sub
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		'Response.Write "<!--" & xStr & "-->"
		call asDisplayMsg(222)
'		call cfCloseDatabase
		exit sub
	end select

	' 現在ページ
 	xPage = xRcdNumber/CInt(agintHyoujiKensu)+1
	' 総ページ数
	xPageMax = (xMenuCount + agintHyoujiKensu - 1) \ agintHyoujiKensu
	apCheckboxList = ""
	for xIdx = 1 to UBound(xMenuTbl,2)
		apCheckboxList = apCheckboxList & xMenuTbl(0,xIdx) & ","
	next
%>
<%cfFormatNumber%>
<%cfChgStrToNum%>
<script Language="JavaScript">
<!--

//前のデータ(ﾒﾆｭｰ指定)
function movePrev() {
	frmSelect.hidKosinFlg.value=0;
	frmSelect.hidKensakuHoukou.value=2;
	frmSelect.chkSelect.value = "";
	frmSelect.submit();
}
//次のデータ(ﾒﾆｭｰ指定)
function moveNext() {
	frmSelect.hidKosinFlg.value=0;
	frmSelect.hidKensakuHoukou.value=1;
	frmSelect.chkSelect.value = "";
	frmSelect.submit();
}
//指定ページへ(ﾒﾆｭｰ指定)
function movePage(targetPage) {
	frmSelect.hidKosinFlg.value=0;
	frmSelect.hidKensakuHoukou.value=1;
	frmSelect.hidRcdNumber.value=<% =agintHyoujiKensu %> * (targetPage - 2);
	frmSelect.chkSelect.value = "";
	frmSelect.submit();
}
//更新して前へ(ﾒﾆｭｰ指定)
function movePrevUpdate() {
	frmSelect.hidKosinFlg.value=1;
	frmSelect.hidKensakuHoukou.value=2;
	frmSelect.submit();
}
//更新して次へ(ﾒﾆｭｰ指定)
function moveNextUpdate() {
	frmSelect.hidKosinFlg.value=1;
	frmSelect.hidKensakuHoukou.value=1;
	frmSelect.submit();
}
//更新(ﾒﾆｭｰ指定)
function update() {
	frmSelect.hidKosinFlg.value=2;
	frmSelect.hidKensakuHoukou.value=0;
	frmSelect.hidRcdNumber.value=<% =agintHyoujiKensu %> * (<% =(xPage - 2) %>);
	frmSelect.submit();
}
//全選択(ﾒﾆｭｰ指定)
function allSelect() {
<%
	for xIdx = 0 to UBound(xMenuTbl,2)
		if xMenuTbl(4,xIdx) = 0 then
%>
			document.frmSelect.chkSelect[<%=xIdx%>].checked = true;
<%
		end if
	next
%>
}
//選択解除(ﾒﾆｭｰ指定)
function allClear() {
<%
	for xIdx = 0 to UBound(xMenuTbl,2)
		if xMenuTbl(4,xIdx) = 0 then
%>
			document.frmSelect.chkSelect[<%=xIdx%>].checked = false;
<%
		end if
	next
%>
}

//一括入力ボタン(ﾒﾆｭｰ指定)
function asIkkatuNyuryoku(){
	<%	If UBound(xMenuTbl, 2) = 0 Then %>
		//全角から半角へ変更(txtKihonBaika)
		<% csToHankaku "document.frmSelect.txtKihonBaika" %>
			<%if xMenuTbl(4,0) = 0 then%>
				frmSelect.txtBaika.value = frmSelect.txtKihonBaika.value;
			<%end if%>
	<%	Else %>
		//全角から半角へ変更(txtKihonBaika)
		<% csToHankaku "document.frmSelect.txtKihonBaika" %>
		<%for xIdx = 0 to UBound(xMenuTbl,2)%>
			<%if xMenuTbl(4,xIdx) = 0 then%>
				frmSelect.txtBaika[<%=xIdx%>].value = frmSelect.txtKihonBaika.value;
			<%end if%>
		<%next%>
	 <%	End If %>
}

//０：未選択データ　１：選択データ
function afGetCheckValue(){
  var Str="";
  <%for xIdx = 0 to UBound(xMenuTbl,2)%>        // チェックボックスの数分ループ
   if (idChkSelect_<% = xMenuTbl(0,xIdx) %>.checked == true){ // チェックはオンか？
		Str = Str+"1,";
    }else{
      Str = Str+"0," ;                                      // チェック数 加算
    }
  <%next%> 
  frmSelect.chkSelect.value=Str;
}
<%csFuncToHankaku%>
<%csFuncIsBlank%>
<%csFuncIsNumeric2%>
// 更新データチェック(ﾒﾆｭｰ指定)
function afCheckData() {
var xCnt;
<% Dim apIdx %>
<%	If UBound(xMenuTbl, 2) = 0 Then %>
		if(frmSelect.chkSelect.checked == true){
			// 売価・未入力チェック
			if(csFuncIsBlank(frmSelect.txtBaika, "売価") == false){return false;}
			//全角⇒半角
			if (csFuncToHankaku(frmSelect.txtBaika)==false){return false};
			// 売価・数値チェック(数値6桁,小数点以下3桁)
			frmSelect.txtBaika.value = cfChgStrToNum(frmSelect.txtBaika.value);
			if(csFuncIsNumeric2(frmSelect.txtBaika, 8, 0) == false){return false;}
			if(frmSelect.txtBaika.value <= 0){
				alert("売価には0以下の値は設定できません");
				cfFormatNumber(frmSelect.txtBaika, 8, 0);
				frmSelect.txtBaika.focus();
				return false;
			}
		}
		else{
			alert("更新データを選択してください。")
			return false;
			}
<%	Else %>
		xCnt=0;
		<% For apIdx = 0 To UBound(xMenuTbl, 2) %>
			//更新対象データ・存在チェック
			if(frmSelect.chkSelect[<%=apIdx%>].checked == true){
				xCnt = xCnt+1;
			}
		<% Next %>
		//alert(xCnt)
		if(xCnt==0){
			alert("更新データを選択してください。")
			return false;
		}

<%		For apIdx = 0 To UBound(xMenuTbl, 2) %>
			// 選択にチェックがされている項目のみ判定処理を行う
			if(frmSelect.chkSelect[<%=apIdx%>].checked == true){
				// 売価・未入力チェック
				if(csFuncIsBlank(frmSelect.txtBaika[<%=apIdx%>], "売価") == false){return false;}
				//全角⇒半角
				if (csFuncToHankaku(frmSelect.txtBaika[<%=apIdx%>])==false){return false};
				// 売価・数値チェック(数値6桁,小数点以下3桁)
				frmSelect.txtBaika[<%=apIdx%>].value = cfChgStrToNum(frmSelect.txtBaika[<%=apIdx%>].value);
				if(csFuncIsNumeric2(frmSelect.txtBaika[<%=apIdx%>], 8, 0) == false){return false;}
				if(frmSelect.txtBaika[<%=apIdx%>].value <= 0){
					alert("売価には0以下の値は設定できません");
					cfFormatNumber(frmSelect.txtBaika[<%=apIdx%>], 8, 0);
					frmSelect.txtBaika[<%=apIdx%>].focus();
					return false;
				}
			}
<%		Next %>
<%	End If %>
	return true;
}
-->
</script>
<!--ﾒﾆｭｰ指定-->
<body>
	<center>
	<form name="frmSelect" method="post" action="meisai.asp" target="fraMeisai" onsubmit="return false">
	<!-- メニュー分類 -->
	<table WIDTH="<% = TABLE_WIDTH %>" HEIGHT="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>" BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>" BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<colgroup ALIGN="left" WIDTH="100px" BGCOLOR="<% = MASTER_TABLE_TITLE %>" style="color:white"></colgroup>
	<colgroup ALIGN="left" BGCOLOR="<% = MASTER_TABLE_FIELD %>"></colgroup></table>
	<!-- ボタン群 -->
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
		<td NOWRAP>
			<input type="button" value="更新して前へ" name="btnPrevUpdate" style="HEIGHT: 25px; WIDTH: 100px" onclick="if(afCheckData() == true){movePrevUpdate();}" <% = afIIf(xResultValue=BUTTON_NEXT or xResultValue=BUTTON_NONE,"disabled","") %>></td>
		<td NOWRAP>
			<input type="button" value="前のデータ" name="btnPrev" style="HEIGHT: 25px; WIDTH: 100px" onclick="movePrev();" <% = afIIf(xResultValue=BUTTON_NEXT or xResultValue=BUTTON_NONE,"disabled","") %>></td>
		<td NOWRAP>
			<input type="button" value="次のデータ" name="btnNext" style="HEIGHT: 25px; WIDTH: 100px" onclick="moveNext();" <% = afIIf(xResultValue=BUTTON_BACK or xResultValue=BUTTON_NONE,"disabled","") %>></td>
		<td NOWRAP>
			<input type="button" value="更新して次へ" name="btnNextUpdate" style="HEIGHT: 25px; WIDTH: 100px" onclick="if(afCheckData() == true){moveNextUpdate();}" <% = afIIf(xResultValue=BUTTON_BACK or xResultValue=BUTTON_NONE,"disabled","") %>></td></tr>
	<tr>
		<td NOWRAP>
			<input type="button" value="更新" name="btnUpdate" style="HEIGHT: 25px; WIDTH: 100px" onclick="if(afCheckData() == true){update();}"></td>
		<td NOWRAP>
			<input type="button" value="入力リセット" name="btnReset" style="HEIGHT: 25px; WIDTH: 100px" onclick="reset()"></td>
		<td NOWRAP>
			<input type="button" value="全選択" name="btnAllSelect" style="HEIGHT: 25px; WIDTH: 100px" onclick="allSelect()"></td>
		<td NOWRAP>
			<input type="button" value="選択解除" name="btnAllClear" style="HEIGHT: 25px; WIDTH: 100px" onclick="allClear()">
		</td></tr></table>
	<!-- メニュー指定 -->
	<table WIDTH="<% = TABLE_WIDTH %>" BORDER="1" CELLSPACING="1" CELLPADDING="1" BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>" BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>" BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<colgroup ALIGN="center" WIDTH="30px" BGCOLOR="<% = MASTER_TABLE_FIELD %>"></colgroup>
	<colgroup ALIGN="right" WIDTH="75px" BGCOLOR="<% = MASTER_TABLE_FIELD %>"></colgroup>
	<colgroup ALIGN="left" BGCOLOR="<% = MASTER_TABLE_FIELD %>"></colgroup>
	<tr BGCOLOR="<% = MASTER_TABLE_TITLE %>">
		<td colspan="4" ALIGN="center">
			<font color="white">
				件数：<strong><% = xMenuCount %></strong>件（
				<select size="1" name="selPage" onchange="movePage(this.value);">
					<%for xIdx = 1 to xPageMax
						if xIdx = xPage then
							%><option value="<% = xIdx %>" selected><% = xIdx %></option><%
						else
							%><option value="<% = xIdx %>"><% = xIdx %></option><%
						end if
					next%>
				</select>
				 / <% = xPageMax %>ページ）
			</font></td></tr>
	<TR><TD WIDTH="20%" ALIGN="center" BGCOLOR="<% = MASTER_TABLE_TITLE %>">
			<font color="white">ﾒﾆｭｰ名称</font></TD>
		<TD ALIGN="left"　WIDTH="50%" BGCOLOR="<% = MASTER_TABLE_FIELD %>">
			<%= aplsMenuNm %></TD>
		<TD WIDTH="20%" ALIGN="right" BGCOLOR="<% = MASTER_TABLE_FIELD %>">
			<input type="text" name="txtKihonBaika" value="0"  maxlength="10"style="text-align:right"></td>
		<TD WIDTH="10%" ALIGN="center" BGCOLOR="<% = MASTER_TABLE_FIELD %>">
			<input type="button" name="btnIkkatu" value="一括入力" onclick="asIkkatuNyuryoku();"></TD></TR>
	<TR>
		<TD ALIGN="center" BGCOLOR="<% = MASTER_TABLE_TITLE %>">
			<font color="white">店舗コード</font></TD>
		<TD ALIGN="center" BGCOLOR="<% = MASTER_TABLE_TITLE %>">
			<font color="white">店舗名称</font></td>
		<TD ALIGN="center" BGCOLOR="<% = MASTER_TABLE_TITLE %>">
			<font color="white">売価</font></TD>	
		<TD ALIGN="center" BGCOLOR="<% = MASTER_TABLE_TITLE %>">
			<font color="white">選択</font></TD></TR>
<%
	for xIdx=0 to UBound(xMenuTbl,2)
%>	<tr>
		<td ALIGN="right">
			<% = xMenuTbl(0,xIdx) %>
			<input type="hidden" name="hidTenpoCd"  value="<% = xMenuTbl(0,xIdx) %>"></td>
		<td ALIGN="left"><% = xMenuTbl(1,xIdx) %>
			</td>
			
	<%if xMenuTbl(4,xIdx) = 0 then%>
			<td ALIGN="center">
				<input type="text" name="txtBaika" value="<% = xMenuTbl(3,xIdx) %>" style="text-align:right" maxlength="10"></td>
			<td ALIGN="center" id="idChkSelect_<% = xMenuTbl(0,xIdx) %>" BGCOLOR="<% = MASTER_TABLE_FIELD %>">
				<input type="checkbox" name="chkSelect"  value="<%=xIdx%>"></td></tr>
	<%else%>
			<td ALIGN="right"><% = xMenuTbl(3,xIdx) %></td>
			<td ALIGN="center" id="idChkSelect_<% = xMenuTbl(0,xIdx) %>" BGCOLOR="<% = MASTER_TABLE_FIELD %>">
				<input type="hidden" name="txtBaika" value="<% = xMenuTbl(3,xIdx) %>">
				<input type="checkbox" name="chkSelect"  value="<%=xIdx%>" disabled></td></tr>
	<%end if%>
		
<%next%>
	</table>
	<br>
	<input type="hidden" name="ShoriMode" value=<%=apShoriMode%>>
	<input type="hidden" name="hidlsGyotaiCd" value=<%=aplsGyotaiCd%>>
<!--検索データ取得-->
	<input type="hidden" name="hidRcdNumber" value="<% =xRcdNumber %>">
	<input type="hidden" name="hidKensakuHoukou">
	<input type="hidden" name="hidKosinFlg">
	<input type="hidden" name="hidlsMenuCd" value="<% =aplsMenuCd %>">
	<input type="hidden" name="hidMenuNm" value="<% =aplsMenuNm %>">

	<input type="hidden" name="hidGyotaiCd" value="<% =apksGyotaiCd %>">
	<input type="hidden" name="HyoujiSelect" value="<% =apksDate %>">
	<input type="hidden" name="txtCodeFrom" value="<% =apksMenuCdFrom %>">
	<input type="hidden" name="txtCodeTo" value="<% =apksMenuCdTo %>">
	<input type="hidden" name="hidksMenuNm" value="<% =apksMenuNm %>">
	<input type="hidden" name="txtNewName" value="<% =apksMenuNewNm %>">

<!--絞込データ取得-->
	<!--表示件数-->
	<input type="hidden" name="hidHyoujiKensu" value="<%= agintHyoujiKensu %>">
	<!--業態CD-->
	<input type="hidden" name="hidsbGyotaiCd" value="<%= apsbGyotaiCd %>">
	<!--店舗名称-->
	<input type="hidden" name="hidsbTenpoCd" value="<%= apsbTenpoCd %>">
	<!--店舗CDFrom-->
	<input type="hidden" name="hidTenpoCdFrom" value="<%= apsbTenpoCdFrom %>">
	<!--店舗CDTo-->
	<input type="hidden" name="hidTenpoCdTo" value="<%= apsbTenpoCdTo %>">
	<!--店舗名称-->
	<input type="hidden" name="hidTenpoNm" value="<%=apsbTenpoNm %>">
	<!--選択状態-->
	<!--<input type="hidden" name="hidSbrdoSelect" value="">-->
	</form></center></body></html>
<%
end sub

'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
'■　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　■
'■　　　　　　　　　　　店舗指定時用の処理　　　　    　　　　　　　　■
'■　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　■
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■

sub asMeisaiTenpoHtml()
'************************************************************************
'*  関数名      : Sub asMeisaiTenpoHtml()
'*  版数        : 001
'*  機能概要    : 店舗指定時のHTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/08/28 Ver 6.7.26 新規作成  by t.tanaka
'************************************************************************
Dim apCheckboxList(2)		'チェックボックスのリスト
Dim xKeyCD			'KeyCD
Dim xIdx			'一時INDEX
Dim xIdx2			'一時INDEX
Dim xIdx3			'一時INDEX
Dim xList			'一時リスト
Dim xAddList()		'一時リスト（更新INSERT対象）
Dim xRecCont		'更新件数
Dim xGyotaiNm		'検索結果(OUT)（業態名称）
Dim xMenuNm			'検索結果(OUT)（[ﾒﾆｭｰ名称]）
Dim xResultValue	'検索結果戻り値
Dim xRcdNumber		'検索開始レコード位置(IN/OUT)
Dim xPage			'現在ページ
Dim xPageMax		'総ページ数
Dim flgKousin		
Dim xArrayTable()	
Dim xArrayCnt
Dim xArrayTable2
Dim xArrayTable3
Dim xArrayTable4
Dim xArrayTable5
Dim xArrayTable6
Dim xArrayTable7
Dim xArrayTable8
Dim xArrayTable9
Dim xArrayTable10
Dim xArrayTable11
Dim xArrayTable12
Dim xArrayTable13
Dim xArrayTable14
Dim xArrayTable15
Dim xArrayTable16
Dim xArrayTable17
Dim xArrayTable18
Dim xArrayTable19
Dim xSentaku
Dim xBaika
Dim xMenuCd
Dim xxMenuCd

	'選択されたﾃﾞｰﾀを追加
	select case Request("hidKosinFlg")

		case "0"
		case "1","2"
			xSentaku = split(apSentaku,",")
			xxMenuCd = split(apMenuCd ,",")
			xMenuCd = ""

			if Ubound(xSentaku) => 0 then

				For xIdx=0 To Ubound(xSentaku)
					if xMenuCd = "" then
						xMenuCd= "'" & xxMenuCd(xSentaku(xIdx)) & "'"
					else
						xMenuCd=xMenuCd & ",'" & xxMenuCd(xSentaku(xIdx)) & "'"
					end if
				Next

				xStr = ""
				xStr = xStr & " SELECT 企業CD, 業態CD, ﾒﾆｭｰ部門CD, ﾒﾆｭｰCD, ﾒﾆｭｰ名称, 売価, 原価"
				xStr = xStr & " , 原価率, 発注ﾘｰﾄﾞﾀｲﾑ, 消費税区分, 終了日, 予約日, 新予約日, 新ﾒﾆｭｰ部門CD"
				xStr = xStr & " , 新ﾒﾆｭｰ名称, 新売価, 新原価, 新原価率, 新発注ﾘｰﾄﾞﾀｲﾑ, 新消費税区分"
				xStr = xStr & " , ﾕｰｻﾞID, 更新日付"
				xStr = xStr & " FROM M_ﾒﾆｭｰ"
				xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
				xStr = xStr & " AND 業態CD = " & aplsGyotaiCd
				xStr = xStr & " AND ﾒﾆｭｰCD IN(" & xMenuCd & ")"

 				'検索データの取得
				xResultValue = cfMkArraySearchData(xStr,xArrayCnt,xArrayTable,False)

				select case xResultValue
					case SQL_NG
					'エラー時の処理
						Response.Write "<!--" & xStr & "-->"
						call asDisplayMsg(220)
				'		call cfCloseDatabase
						exit sub
				end select
				
				if xArrayCnt <> 0 then
					for xIdx=0 to UBound(xSentaku)
                    If IsNull(xArrayTable(2, xIdx)) Then
                        xArrayTable2 = "null"
                    Else
                        xArrayTable2 = xArrayTable(2, xIdx)
                    End If
                    If IsNull(xArrayTable(3, xIdx)) Then
                        xArrayTable3 = "null"
                    Else
                        xArrayTable3 = xArrayTable(3, xIdx)
                    End If
					If IsNull(xArrayTable(4, xIdx)) Then
                        xArrayTable4 = "null"
                    Else
                        xArrayTable4 = xArrayTable(4, xIdx)
                    End If
                    If IsNull(xArrayTable(5, xIdx)) Then
                        xArrayTable5 = "null"
                    Else
                        xArrayTable5 = xArrayTable(5, xIdx)
                    End If
                    If IsNull(xArrayTable(6, xIdx)) Then
                        xArrayTable6 = "null"
                    Else
                        xArrayTable6 = xArrayTable(6, xIdx)
                    End If
                    If IsNull(xArrayTable(7, xIdx)) Then
                        xArrayTable7 = "null"
                    Else
                        xArrayTable7 = xArrayTable(7, xIdx)
                    End If
                    If IsNull(xArrayTable(8, xIdx)) Then
                        xArrayTable8 = "null"
                    Else
                        xArrayTable8 = xArrayTable(8, xIdx)
                    End If
                    If IsNull(xArrayTable(9, xIdx)) Then
                        xArrayTable9 = "null"
                    Else
                        xArrayTable9 = xArrayTable(9, xIdx)
                    End If
                    If IsNull(xArrayTable(10, xIdx)) Then
                        xArrayTable10 = "null"
                    Else
                        xArrayTable10 = xArrayTable(10, xIdx)
                    End If
                    If IsNull(xArrayTable(11, xIdx)) Then
                        xArrayTable11 = "null"
                    Else
                        xArrayTable11 = xArrayTable(11, xIdx)
                    End If
                    If IsNull(xArrayTable(12, xIdx)) Then
                        xArrayTable12 = "null"
                    Else
                        xArrayTable12 = xArrayTable(12, xIdx)
                    End If
                    If IsNull(xArrayTable(13, xIdx)) Then
                        xArrayTable13 = "null"
                    Else
                        xArrayTable13 = xArrayTable(13, xIdx)
                    End If
                    If IsNull(xArrayTable(14, xIdx)) Then
                        xArrayTable14 = "null"
                    Else
                        xArrayTable14 = xArrayTable(14, xIdx)
                    End If
                    If IsNull(xArrayTable(15, xIdx)) Then
                        xArrayTable15 = "null"
                    Else
                        xArrayTable15 = xArrayTable(15, xIdx)
                    End If
                    If IsNull(xArrayTable(16, xIdx)) Then
                        xArrayTable16 = "null"
                    Else
                        xArrayTable16 = xArrayTable(16, xIdx)
                    End If
                    If IsNull(xArrayTable(17, xIdx)) Then
                        xArrayTable17 = "null"
                    Else
                        xArrayTable17 = xArrayTable(17, xIdx)
                    End If
                    If IsNull(xArrayTable(18, xIdx)) Then
                        xArrayTable18 = "null"
                    Else
                        xArrayTable18 = xArrayTable(18, xIdx)
                    End If
                    If IsNull(xArrayTable(19, xIdx)) Then
                        xArrayTable19 = "null"
                    Else
                        xArrayTable19 = xArrayTable(19, xIdx)
                    End If
                    
					xSentaku = split(apSentaku,",")
					xBaika = split(apBaika,",")

					xStr = ""
					xStr = xStr & " INSERT INTO M_店舗ﾒﾆｭｰ(企業CD, 業態CD, 店舗CD, ﾒﾆｭｰ部門CD"
					xStr = xStr & " , ﾒﾆｭｰCD, ﾒﾆｭｰ名称, 売価, 原価, 原価率, 発注ﾘｰﾄﾞﾀｲﾑ, 消費税区分"
					xStr = xStr & " , 終了日, 予約日, 新予約日, 新ﾒﾆｭｰ部門CD, 新ﾒﾆｭｰ名称, 新売価"
					xStr = xStr & " , 新原価, 新原価率, 新発注ﾘｰﾄﾞﾀｲﾑ, 新消費税区分, ﾕｰｻﾞID, 更新日付)"				
					xStr = xStr & " VALUES(" & aglngKigyoCd & ", " & aplsGyotaiCd
					xStr = xStr & " ," & aplsTenpoCd & "," & xArrayTable2 & ",'" & xArrayTable3 & "'"
					xStr = xStr & " ,'" & xArrayTable4 & "'," & xBaika(xSentaku(xIdx)) & "," & xArrayTable6
					xStr = xStr & " ," & xArrayTable7 & "," & xArrayTable8 & "," & xArrayTable9
					xStr = xStr & " ,'" & xArrayTable10 & "','" & xArrayTable11 & "','" & xArrayTable12 & "'"
					xStr = xStr & " ," & xArrayTable13 & ",'" & xArrayTable14 & "'," & xArrayTable15
					xStr = xStr & " ," & xArrayTable16 & "," & xArrayTable17 & "," & xArrayTable18
					xStr = xStr & " ," & xArrayTable19 & " ,'" & Session("LogonID") & "','" & cfSetDatetime() & "')" 

					' 直前までに発生しているエラーをクリア
					on error goto 0
					objConn.execute xStr, aglngRecCnt
					If ERR.NUMBER = 0 Then
						'ｴﾗｰﾛｸﾞ
						Call asInsLog(0,xStr,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
					Else
						'ｴﾗｰﾛｸﾞ
						Call asInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
						objConn.RollbackTrans
						Call asDisplayMsg(99)
						exit sub
					End If
				next
				if Request("hidKosinFlg")="2" then
					Call asDisplayMsg(1)
					exit sub
				end if
'			end if
			end if
		end if	
	end select

	'ページ遷移方向
	xPageHoukou = Request("hidKensakuHoukou")
	'検索開始レコード位置設定
	xRcdNumber = Request("hidRcdNumber")
	if Err.Number <> 0 then
		call asDisplayMsg(Err.Number)
		exit sub
	end if	

	xStr = ""
	xStr = xStr & " SELECT M_ﾒﾆｭｰ.ﾒﾆｭｰCD, M_ﾒﾆｭｰ.ﾒﾆｭｰ名称"
	xStr = xStr & " ,CASE WHEN M_店舗ﾒﾆｭｰ.売価 IS NULL THEN M_ﾒﾆｭｰ.売価 ELSE M_店舗ﾒﾆｭｰ.売価 END AS 売価"
	xStr = xStr & " ,CASE WHEN M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD IS NULL THEN 0 ELSE 1 END AS 変更F"
	xStr = xStr & " FROM M_ﾒﾆｭｰ"
	xStr = xStr & " LEFT JOIN (SELECT 企業CD, 業態CD, 店舗CD, ﾒﾆｭｰCD, 売価"
	xStr = xStr & " FROM M_店舗ﾒﾆｭｰ"
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
	xStr = xStr & " AND 業態CD = " & aplsGyotaiCd
	xStr = xStr & " AND 店舗CD = " & aplsTenpoCd & ") AS M_店舗ﾒﾆｭｰ"
	xStr = xStr & " ON M_ﾒﾆｭｰ.企業CD = M_店舗ﾒﾆｭｰ.企業CD"
	xStr = xStr & " AND M_ﾒﾆｭｰ.業態CD = M_店舗ﾒﾆｭｰ.業態CD"
	xStr = xStr & " AND M_ﾒﾆｭｰ.ﾒﾆｭｰCD = M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD"		
	xStr = xStr & " WHERE M_ﾒﾆｭｰ.企業CD = " & aglngKigyoCd
	xStr = xStr & " AND M_ﾒﾆｭｰ.業態CD = " & aplsGyotaiCd
	
	'日付
	if trim(apsbDate) <> "/00/00" then
		xStr = xStr & " AND (M_ﾒﾆｭｰ.終了日 = '" & apsbDate & "'"
		xStr = xStr & " OR M_ﾒﾆｭｰ.予約日 = '" & apsbDate & "'"
		xStr = xStr & " OR M_ﾒﾆｭｰ.新予約日 = '" & apsbDate & "')"
	end if
	'ｺｰﾄﾞFrom
	if apsbMenuCdFrom <> "" then
		xStr = xStr & " AND M_ﾒﾆｭｰ.ﾒﾆｭｰCD >= '" & apsbMenuCdFrom & "'"
	end if
	'ｺｰﾄﾞTo
	if apsbMenuCdTo <> "" then
		xStr = xStr & " AND M_ﾒﾆｭｰ.ﾒﾆｭｰCD <= '" & apsbMenuCdTo & "'"
	end if
	'名称
	if apsbMenuNm <> "" then
		xStr = xStr & " AND M_ﾒﾆｭｰ.ﾒﾆｭｰ名称 LIKE '%" & apsbMenuNm & "%'"
	end if
	
	'新名称
	if apsbMenuNewNm <> "" then
		xStr = xStr & " AND M_ﾒﾆｭｰ.新ﾒﾆｭｰ名称 LIKE '%" & apsbMenuNewNm & "%'"
	end if
	
	xStr = xStr & " ORDER BY M_ﾒﾆｭｰ.ﾒﾆｭｰCD"
	

	'検索データの取得
	xResultValue = cfMkSearchTbl(xStr,xPageHoukou,CInt(agintHyoujiKensu),xRcdNumber,apTenpoArrayCnt,apArrayTenpoTbl,False)
	select case xResultValue
	case SQL_NG
	'エラー時の処理
		Response.Write "<!--" & xStr & "-->"
		call asDisplayMsg(210)
'		call cfCloseDatabase
		exit sub
	case SQL_DATA_NONE
	'データ無し処理
		'Response.Write "<!--" & xStr & "-->"
		call asDisplayMsg(211)
'		call cfCloseDatabase
		exit sub
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		'Response.Write "<!--" & xStr & "-->"
		call asDisplayMsg(212)
'		call cfCloseDatabase
		exit sub
	end select
	
	' 現在ページ
	xPage = xRcdNumber/CInt(agintHyoujiKensu)+1
	' 総ページ数
	xPageMax = (apTenpoArrayCnt + agintHyoujiKensu - 1) \ agintHyoujiKensu
	apCheckboxList(0) = ""
	apCheckboxList(1) = ""
	for xIdx = 1 to UBound(apArrayTenpoTbl,2)
		if Cstr(apArrayTenpoTbl(0,xIdx)) = "1" then
			apCheckboxList(0) = apCheckboxList(0) & apArrayTenpoTbl(1,xIdx) & ","
		else
			apCheckboxList(1) = apCheckboxList(1) & apArrayTenpoTbl(1,xIdx) & ","
		end if
	next
	if apCheckboxList(0) <> "" then
		apCheckboxList(0) = Left(apCheckboxList(0), Len(apCheckboxList(0))-1)
	end if
	if apCheckboxList(1) <> "" then
		apCheckboxList(1) = Left(apCheckboxList(1), Len(apCheckboxList(1))-1)

	end if
%>

<%call cfChgStrToNum%>
<script Language="JavaScript">
<!--

//前のデータ(店舗指定)
function movePrev() {
	frmSelect.hidKosinFlg.value=0;
	frmSelect.hidKensakuHoukou.value=2;
	frmSelect.submit();
}
//次のデータ(店舗指定)
function moveNext() {
	frmSelect.hidKosinFlg.value=0;
	frmSelect.hidKensakuHoukou.value=1;
	frmSelect.submit();
}
//指定ページへ(店舗指定)
function movePage(targetPage) {
	frmSelect.hidKensakuHoukou.value=1;
	frmSelect.hidRcdNumber.value=<% =agintHyoujiKensu %> * (targetPage - 2);
	frmSelect.submit();
}
//更新して前へ(店舗指定)
function movePrevUpdate() {
	frmSelect.hidKosinFlg.value=1;
	frmSelect.hidKensakuHoukou.value=2;
	frmSelect.submit();
}
//更新して次へ(店舗指定)
function moveNextUpdate() {
	frmSelect.hidKosinFlg.value=1;
	frmSelect.hidKensakuHoukou.value=1;
	frmSelect.submit();
}
//更新(店舗指定)
function update() {
	frmSelect.hidKosinFlg.value=2;
	frmSelect.hidKensakuHoukou.value=0;
	frmSelect.hidRcdNumber.value=<% =agintHyoujiKensu %> * (<% =(xPage - 2) %>);
	frmSelect.submit();
}
//全選択(店舗指定)
function allSelect() {
<%
	for xIdx = 0 to UBound(apArrayTenpoTbl,2)
		if apArrayTenpoTbl(3,xIdx) = 0 then
%>
			document.frmSelect.chkSelect[<%=xIdx%>].checked = true;
<%
		end if
	next
%>
}
//選択解除(店舗指定)
function allClear() {
<%
	for xIdx = 0 to UBound(apArrayTenpoTbl,2)
		if apArrayTenpoTbl(3,xIdx) = 0 then
%>
			document.frmSelect.chkSelect[<%=xIdx%>].checked = false;
<%
		end if
	next
%>
}
//一括入力ボタン(店舗指定)
function asIkkatuNyuryoku(){
	<%	If UBound(apArrayTenpoTbl, 2) = 0 Then %>
		//全角から半角へ変更(txtKihonBaika)
		<% csToHankaku "document.frmSelect.txtKihonBaika" %>
			<%if apArrayTenpoTbl(3,0) = 0 then%>
				frmSelect.txtBaika.value = frmSelect.txtKihonBaika.value;
			<%end if%>
	<%	Else %>
		//全角から半角へ変更(txtBaika)
		<% csToHankaku "document.frmSelect.txtKihonBaika" %>
		<%for xIdx = 0 to UBound(apArrayTenpoTbl,2)%>
			<%if clng(apArrayTenpoTbl(3,xIdx)) = 0 then%>
				frmSelect.txtBaika[<%=xIdx%>].value = frmSelect.txtKihonBaika.value;
			<%end if%>
		<%next%>
	<%	End If %>
}

<%csFuncIsBlank%>
<%csFuncIsNumeric2%>
<%csFuncToHankaku%>
// 更新データチェック(店舗指定)
function afCheckData() {
var xCnt;
<% Dim apIdx %>
<% If UBound(apArrayTenpoTbl, 2) = 0 Then %>
		if(frmSelect.chkSelect.checked == true) {
			// 調理倍率未入力チェック
			if(csFuncIsBlank(frmSelect.txtBaika, "売価") == false){return false;}
			//全角⇒半角
			<% csToHankaku "document.frmSelect.txtBaika" %>
			// 調理倍率数値チェック(数値6桁,小数点以下3桁)
			frmSelect.txtBaika.value = cfChgStrToNum(frmSelect.txtBaika.value);
			if(csFuncIsNumeric2(frmSelect.txtBaika, 8, 0) == false){return false;}
			if(frmSelect.txtBaika.value <= 0){
				alert("売価には0以下の値は設定できません");
				cfFormatNumber(frmSelect.txtBaika, 8, 0);
				frmSelect.txtBaika.focus();
				return false;
			}
		}
		else{
			alert("更新データを選択してください。")
			return false;
			}

<%	Else %>
		xCnt=0;
		<% For apIdx = 0 To UBound(apArrayTenpoTbl, 2) %>
			//更新対象データ・存在チェック
			if(frmSelect.chkSelect[<%=apIdx%>].checked == true){
				xCnt = xCnt+1;
			}
		<% Next %>
		//alert(xCnt)
		if(xCnt==0){
			alert("更新データを選択してください。")
			return false;
		}
<%		For apIdx = 0 To UBound(apArrayTenpoTbl, 2) %>
			// 選択にチェックがされている項目のみ判定処理を行う
			if(frmSelect.chkSelect[<%=apIdx%>].checked == true){
				//全角⇒半角
				if (csFuncToHankaku(frmSelect.txtBaika[<%=apIdx%>])==false){return false};
				// 売価未入力チェック
				if(csFuncIsBlank(frmSelect.txtBaika[<%=apIdx%>], "売価") == false){return false;}
				// 売価数値チェック(数値6桁,小数点以下3桁)
				frmSelect.txtBaika[<%=apIdx%>].value = cfChgStrToNum(frmSelect.txtBaika[<%=apIdx%>].value);
				if(csFuncIsNumeric2(frmSelect.txtBaika[<%=apIdx%>], 8, 0) == false){return false;}
				if(frmSelect.txtBaika[<%=apIdx%>].value <= 0){
					alert("売価には0以下の値は設定できません");
					cfFormatNumber(frmSelect.txtBaika[<%=apIdx%>], 8, 0);
					frmSelect.txtBaika[<%=apIdx%>].focus();
					return false;
				}
			}
<%		Next %>
<%	End If %>
	return true;
}

-->
</script>
<%cfFormatNumber%>
<%cfChgStrToNum%>

<!--店舗指定-->
<body>
	<center>
	<form name="frmSelect" method="post" action="meisai.asp" target="fraMeisai" onsubmit="return false">
	<!-- 店舗指定 -->
	<table WIDTH="<% = TABLE_WIDTH %>" HEIGHT="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>" BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>" BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<colgroup ALIGN="left" WIDTH="100px" BGCOLOR="<% = MASTER_TABLE_TITLE %>" style="color:white"></colgroup>
	<colgroup ALIGN="left" BGCOLOR="<% = MASTER_TABLE_FIELD %>"></colgroup>
</table>
	<!-- ボタン群 -->
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
		<td NOWRAP>
			<input type="button" value="更新して前へ" name="btnPrevUpdate" style="HEIGHT: 25px; WIDTH: 100px" onclick="if(afCheckData() == true){movePrevUpdate();}" <% = afIIf(xResultValue=BUTTON_NEXT or xResultValue=BUTTON_NONE,"disabled","") %>></td>
		<td NOWRAP>
			<input type="button" value="前のデータ" name="btnPrev" style="HEIGHT: 25px; WIDTH: 100px" onclick="movePrev();" <% = afIIf(xResultValue=BUTTON_NEXT or xResultValue=BUTTON_NONE,"disabled","") %>></td>
		<td NOWRAP>
			<input type="button" value="次のデータ" name="btnNext" style="HEIGHT: 25px; WIDTH: 100px" onclick="moveNext();" <% = afIIf(xResultValue=BUTTON_BACK or xResultValue=BUTTON_NONE,"disabled","") %>></td>
		<td NOWRAP>
			<input type="button" value="更新して次へ" name="btnNextUpdate" style="HEIGHT: 25px; WIDTH: 100px" onclick="if(afCheckData() == true){moveNextUpdate();}" <% = afIIf(xResultValue=BUTTON_BACK or xResultValue=BUTTON_NONE,"disabled","") %>></td></tr>
	<tr>
		<td NOWRAP>
			<input type="button" value="更新" name="btnUpdate" style="HEIGHT: 25px; WIDTH: 100px" onclick="if(afCheckData() == true){update();}"></td>
		<td NOWRAP>
			<input type="button" value="入力リセット" name="btnReset" style="HEIGHT: 25px; WIDTH: 100px" onclick="reset()"></td>
		<td NOWRAP>
			<input type="button" value="全選択" name="btnAllSelect" style="HEIGHT: 25px; WIDTH: 100px" onclick="allSelect()"></td>
		<td NOWRAP>
			<input type="button" value="選択解除" name="btnAllClear" style="HEIGHT: 25px; WIDTH: 100px" onclick="allClear()"></td></tr>
	</table>

	<table WIDTH="<% = TABLE_WIDTH %>" BORDER="1" CELLSPACING="1" CELLPADDING="1" BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>" BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>" BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<colgroup ALIGN="center" WIDTH="30px" BGCOLOR="<% = MASTER_TABLE_FIELD %>"></colgroup>
	<colgroup ALIGN="right" WIDTH="75px" BGCOLOR="<% = MASTER_TABLE_FIELD %>"></colgroup>
	<colgroup ALIGN="left" BGCOLOR="<% = MASTER_TABLE_FIELD %>"></colgroup>
	<tr BGCOLOR="<% = MASTER_TABLE_TITLE %>">
		<td colspan="4" ALIGN="center">
			<font color="white">
				件数：<strong><% = apTenpoArrayCnt %></strong>件（
				<select size="1" name="selPage" onchange="movePage(this.value);">
					<%
	for xIdx = 1 to xPageMax
		if xIdx = xPage then
			%><option value="<% = xIdx %>" selected><% = xIdx %></option><%
		else
			%><option value="<% = xIdx %>"><% = xIdx %></option><%
		end if
	next
%>
				</select>
				 / <% = xPageMax %>ページ）
			</font></td></tr>
	<tr>
		<td NOWRAP ALIGN="center" BGCOLOR="<% = MASTER_TABLE_TITLE %>">
			<font color="white">店舗名称</font></td>
		<td NOWRAP BGCOLOR="<% = MASTER_TABLE_FIELD %>" ALIGN="LEFT">
			<% = aplsTenpoNm %></td>
		<td>
			<input style="text-align:right" type="text" name="txtKihonBaika" maxlength="10"></td>	
		<td BGCOLOR="<% = MASTER_TABLE_FIELD %>">
			<input type="button" name="btnHanei" value="一括入力" onclick="asIkkatuNyuryoku();"></td></tr>
	<tr>
		<td WIDTH="20%" ALIGN="center" BGCOLOR="<% = MASTER_TABLE_TITLE %>">
			<font color="white">ﾒﾆｭｰｺｰﾄﾞ</font></td>
		<td WIDTH="50%" ALIGN="center" BGCOLOR="<% = MASTER_TABLE_TITLE %>">
			<font color="white">ﾒﾆｭｰ名称</font></td>
		<td WIDTH="20%" ALIGN="center" BGCOLOR="<% = MASTER_TABLE_TITLE %>">
			<font color="white">売価</font></td>	
		<td WIDTH="10%" ALIGN="center" BGCOLOR="<% = MASTER_TABLE_TITLE %>">
			<font color="white">選択</font></td></tr>
<%
	xBunruiKbn = 0
	for xIdx = 0 to UBound(apArrayTenpoTbl,2)
%>	<tr>
		<td ALIGN="right">
			<% = apArrayTenpoTbl(0,xIdx) %>
			<input type="hidden" name="hidMenuCd" value="<% = apArrayTenpoTbl(0,xIdx) %>"></td>
		<td ALIGN="left">
			<% = apArrayTenpoTbl(1,xIdx) %></td>
	<%if apArrayTenpoTbl(3,xIdx) = 0 then%>			
			<td ALIGN="center">
				<input type="text" name="txtBaika" value="<% = apArrayTenpoTbl(2,xIdx) %>" style="text-align:right" maxlength="10"></td>	
			<td ALIGN="center" BGCOLOR="<% = MASTER_TABLE_FIELD %>">
				<input type="checkbox" name="chkSelect" value="<% = xIdx %>"></td></tr>
	<%else%>
			<td ALIGN="right"><% = apArrayTenpoTbl(2,xIdx) %></TD>
			<td ALIGN="center" BGCOLOR="<% = MASTER_TABLE_FIELD %>">
				<input type="hidden" name="txtBaika"value="<% = apArrayTenpoTbl(2,xIdx) %>">
				<input type="checkbox" name="chkSelect" value="<% = xIdx %>" disabled></td></tr>
	<%end if%>
<%
	next
%>
	</table>
	<br>
	<input type="hidden" name="ShoriMode" value=<%=TENPO_MODE%>>
	<input type="hidden" name="hidKosinFlg">
	<input type="hidden" name="hidlsTenpoCd" value="<%=aplsTenpoCd%>">
	<input type="hidden" name="hidTenpoNm" value="<% =aplsTenpoNm %>">
	<input type="hidden" name="hidGyotaiCd" value="<% =apksGyotaiCd %>">
	<input type="hidden" name="hidTenpoCdFrom" value="<% =apksTenpoCdFrom %>">
	<input type="hidden" name="hidTenpoCdTo" value="<%=apksTenpoCdTo%>">
	<input type="hidden" name="hidksTenpoNm" value="<%=asksTenpoNm%>">
	<input type="hidden" name="hidDate" value="<%=apsbDate%>">
	<input type="hidden" name="hidMenuCdFrom" value="<%=apsbMenuCdFrom%>">
	<input type="hidden" name="hidMenuCdTo" value="<%=apsbMenuCdTo%>">
	<input type="hidden" name="hidsbMenuNm" value="<%=apsbMenuNm%>">
	<input type="hidden" name="hidNewMenuNm" value="<%=apsbMenuNewNm%>">
	<input type="hidden" name="hidKensakuHoukou">
	<input type="hidden" name="hidHyoujiKensu" value="<% =agintHyoujiKensu %>">
	<input type="hidden" name="hidRcdNumber" value="<% =xRcdNumber %>">
	</form>
	</center>
</body>
</html>

<%
end sub

'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
'■　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　■
'■　　　　　　　　　　　　　　　　共通　　　　　　　　　　　　　　　　■
'■　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　■
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■

Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名      : asDisplayMsg()
'*  版数        : 001
'*  機能概要    : メッセージ表示HTML文作成
'*  引数        : apintMsgCd:メッセージCD
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/07/26 Ver 6.7.26 新規作成  by t.tanaka
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	
	case 1
		apstrMsg = "追加処理を完了しました。"
	case 99
		apstrMsg = "不正データです。"
	case 100, 210, 220
		apstrMsg = "データベースエラー<br>(管理者に問い合わせてください)"
	case 101, 211, 221
		apstrMsg = "検索結果がありませんでした。"
	case 102, 212, 222
		apstrMsg = "ユーザによりデータが削除されています。<BR>検索をやり直してください。"
	case 200
		apstrMsg = "データベース接続エラー<br>(管理者に問い合わせてください)"
	case 230, 240
		apstrMsg = "データ更新エラー<br>(管理者に問い合わせてください)"
	case else
		if (apintMsgCd >= 1000 and apintMsgCd < 2000) then
			apstrMsg = "データベースエラー<br>(管理者に問い合わせてください)"
		elseif  (apintMsgCd >= 2000 and apintMsgCd < 3000) then
			apstrMsg = "検索結果がありませんでした。"
		elseif  (apintMsgCd >= 3000 and apintMsgCd < 4000) then
			apstrMsg = "ユーザによりデータが削除されています。<BR>検索をやり直してください。"
		else
			apstrMsg = "エラー(" & apintMsgCd & ")<br>(管理者に問い合わせてください)"
		end if
	end select
	
%>
<body>
	<table WIDTH="100%" HEIGHT="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" <tr>
		<td NOWRAP ALIGN="center">
			<font color="red"><strong><%=apstrMsg%></strong></font><!--<%=apintMsgCd%>-->
		</td>
	</tr>
	</table>
</body>
<!-- <% =Err.Number %> : <% =Err.Description %> -->
</html>
<%
End sub
%>

<%
Sub asInsLog(apSyoriKbn,Byval apstrSQL,aglngRecCnt,apstrStatus,apstrMSG,apbolDbCon)
'*******************************************************************************************************************
'*  関数名　　: function asInsLog()
'*  版数　　　: 001
'*  機能概要　: ログを書き込む
'*  引数　　　: apSyoriKbn	処理区分(IN)  0=参照,1=登録・更新・削除
'*  　　　　　: apstrSQL	実行SQL文(IN)
'*      　　　: aglngRecCnt	実行レコード数(IN)
'*      　　　: apstrStatus	実行結果(ERR.NUMBER)
'*      　　　: apstrMSG	実行結果(ERR.DESCRIPTION)
'*      　　　: apbolDbCon	True=データベース接続解除あり, False=なし(IN)
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2001/03/15 Ver 001 版数を001とする  by 山口
'*		      : 2001/04/03 Ver 002 SQL2000BYTEで切り捨て by 山村
'*		      : 2006/08/02 Ver 003 データベース接続選択
'*******************************************************************************************************************
	DIM apstrMakeSQL
	Dim logConnect		'Connectionオブジェクト
	Dim logRs			'RecordSetオブジェクト	

	on error resume next
	
	'追加　2000BYTEで切り捨て 2001/04/03 by yamamura
	apstrSQL = leftb(apstrSQL,2000)
	
	'DB接続
	if apbolDbCon = True then call cfConnectDatabase
	
	apstrMSG = replace(apstrMSG,"'",chr(34))
	apstrSQL = replace(apstrSQL,"'",chr(34))
	
	apstrMakeSQL = "Insert into L_ﾛｸﾞ(ﾕｰｻﾞID,処理ID,処理区分,処理ｽﾃｰﾀｽ,処理MSG,処理SQL,処理件数,処理日時) "
	apstrMakeSQL = apstrMakeSQL & "values ('" _
							& Session("LogonID") & "', '"  _
							& SESSION("PROCID") & "'," _
							& apSyoriKbn & "," _ 							
							& apstrStatus & ",'" _ 
							& apstrMSG & "','" _
							& apstrSQL & "'," _
							& aglngRecCnt & ",'" _
							& cfSetDatetime() & "')"
	
	logConnect.execute(apstrMakeSQL)
	
	'データベース接続解除
	if apbolDbCon = True then call cfCloseDatabase
	
	if err<>0 then
		On error goto 0
	end if

End Sub 
%>

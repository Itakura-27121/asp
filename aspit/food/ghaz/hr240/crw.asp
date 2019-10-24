<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Buffer = TRUE 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
DIM iWhichRpt

'************************************************************************
'*  ファイル名　  : crw.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 本部受注照会のプレビュー画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2005/10/14 Ver 001 版数を001とする  by toho大森
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
<title>ピッキングリスト</title>
</head>
<script language="javascript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

function ajPrevOn(){
	parent.fraCommand.preview.disabled=false;
	parent.fraCommand.preview.src="../images/preview.gif";}

//Windowを閉じる 
function afCloseWin()
{
	top.window.close();
}
-->
</script>

<%
	
	'変数宣言
	Dim xSQL
	
	Dim agstrSessionID			'SESSIONID
	Dim agstrSystemDate			'システム日付
	
	Dim aglngKigyoCd			'引継企業CD
	Dim agstrShitei				'引継指定日	
	Dim agintShiteibi			'日付指定 【受注日：0  納品日：1】
	Dim agintSort				'ソート順 【棚番コード：0  棚番名：1  食材コード：2】
	Dim agintPage				'改ページ区分 【科目：1  管理番号：2  納品日：3 ⇒ 以上の複合値(例：科目且つ納品日：4)】
	Dim aglngKanriNo			'管理番号
	
	Dim aglngTotalData			'検索データ総数
	Dim agstrTblData()			'検索データ
	Dim agstrResultFlg			'検索結果フラグ
		
	
	'メイン
	call asMain
	
Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub

	'レポート表示
	call asOpenRpt

end sub
%>

<%
Sub asOpenRpt()
'************************************************************************
'*  関数名　　: Sub asOpenRpt() 
'*  版数　　　: 001
'*  機能概要　: レポート表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/10/14 Ver 001 版数を001とする  by toho大森
'************************************************************************

	'******変数宣言******
	Dim apobjCommand			'ｺﾏﾝﾄﾞ
	
	Dim apintIndex				'ループカウンタ
	Dim apstrTikuData			'選択地区データ
	Dim apintDataCnt			'選択地区データ件数
	Dim apstrTikuCd				'地区CD
	Dim apstrTenpoData			'選択店舗データ
	Dim apintTenpoDataCnt		'選択店舗データ件数
	Dim apstrTenpoCd			'店舗CD
	Dim apstrHaisoData			'選択配送部門データ
	Dim apintHaisoDataCnt		'選択配送部門データ件数
	Dim apstrHaisoCd			'配送部門店舗CD

	Dim apstrKamokuData			'選択科目データ
	Dim apintKamokuDataCnt		'選択科目データ件数
	Dim apstrKamokuCd			'科目CD

	Dim apstrSql				'SQL文
	Dim apintStart				'開始位置

	dim intTikuCd				'抽出地区CD
	dim intIdx					'ループカウンタ
	dim i						'ループカウンタ
	dim intStart				'開始文字位置
	dim Shitei_Day				'指定日(データセット用)
	dim strNouhonbi 			'納品日(カーソル用)
	dim strLastNouhin_Day 		'1週間前の納品日(データセット用)
	dim intChkCd				'ファイル存在チェック用CD
	dim intError				'エラーコード
	dim aglngChkData
	dim agstrChkData()
	dim aglngJuchuData
	dim agstrJuchuData()
	
	'******引継データセット******
	'SESSIONID
	agstrSessionID = session.SessionID
	
	'システム日付	
	agstrSystemDate = cfSetDatetime()

	'データベース接続
	call cfConnectDatabase

'☆☆☆　Satus表示　☆☆☆☆
	apcntStatus=10
	call csSetPGSTATUS_H()
'☆☆☆　Satus表示　☆☆☆☆

	'操作監視履歴(検索開始)
	if PG_KANSHI="ON" then
		call cfSrchWriteLog(false,agstrSystemDate)
	end if
	
	'引継企業CD
	aglngKigyoCd = Request("hidKigyoCd")
	
	'引継指定日
	agstrShitei = cfFormatDate(Request("Shitei_Year"),Request("Shitei_Month"),Request("Shitei_Day"))					
	
	'日付指定 【受注日：0  納品日：1】
	agintShiteibi = Request("radDay")

	'改ページ区分 【科目：1  管理番号：10  納品日：100 ⇒ 以上の複合値(例：科目且つ納品日：101)】
	agintPage = Request("hidKaiPage")
	
	'ソート順 【棚番コード：0  棚番名：1  食材コード：2】
	agintSort = Request("radSort")
	
	'選択地区データ件数
	apintDataCnt = Request("hidDataCnt")
	
	'選択地区CD
	apstrTikuCd = Request("selTikuList")
	if instr(1,apstrTikuCd,"NOSELECT")>0 then apstrTikuCd ="NOSELECT"
	
	'選択店舗データ件数
	apintTenpoDataCnt = Request("hidTenpoDataCnt")
	
	'選択店舗CD
	apstrTenpoCd = Request("selTenpoList")
	if instr(1,apstrTenpoCd,"NOSELECT")>0 then apstrTenpoCd ="NOSELECT"

	'配送部門店舗CD
	apstrHaisoCd = Request("selHaisoList")

	'科目CD
	apstrKamokuCd = Request("selKamokuList")

	'管理番号
	aglngKanriNo = Request("txtKanriNo")

'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	'******ワークテーブルの作成******
	'トランザクション開始
	objConn.begintrans

	'指定日のデータをセット
	Shitei_Day = DATEPART("yyyy",agstrShitei) & "/" & _
				 RIGHT("00" & DATEPART("m",agstrShitei),2) & "/" & _
				 RIGHT("00" & DATEPART("d",agstrShitei),2)

'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

		'-------------------------------------------------------------------
		'				★★WH_配送部門用ﾋﾟｯｷﾝｸﾞﾘｽﾄにデータ追加★★
		'-------------------------------------------------------------------
		xSQL = "INSERT INTO WH_配送部門用ﾋﾟｯｷﾝｸﾞﾘｽﾄ ( "
		xSQL = xSQL & "SESSIONID,作成日時, "
		xSQL = xSQL & "企業CD, "
		xSQL = xSQL & "配送部門CD,配送部門名称, "
		xSQL = xSQL & "地区CD,地区名称, "
		xSQL = xSQL & "店舗CD,店舗名称, "
		xSQL = xSQL & "部門CD,部門名称, "
		xSQL = xSQL & "科目CD,科目名称, "
		xSQL = xSQL & "納品日,管理番号,受注日, "
		xSQL = xSQL & "棚番CD,棚番名称, "
		xSQL = xSQL & "食材CD,食材名称, "
		xSQL = xSQL & "規格,入数,数量, "
		xSQL = xSQL & "単位CD,単位名称, "
		xSQL = xSQL & "改頁区分) "

		xSql = xSql & "SELECT '" & agstrSessionID & "','" & agstrSystemDate & "', "
		xSql = xSql & "企業CD, "
		xSql = xSql & "振替元店舗CD,振替元店舗名称, "
		xSql = xSql & "地区CD,地区名称, "
		xSql = xSql & "振替先店舗CD,振替先店舗名称, "
		xSql = xSql & "振替先部門CD,振替先部門名称, "
		xSql = xSql & "科目CD,科目名称, "
		xSql = xSql & "納品日,管理番号,'', "
		xSql = xSql & "棚番CD,棚番名称, "
		xSql = xSql & "企業食材CD,企業食材名称, "
		xSql = xSql & "規格, "
		xSql = xSql & "本部入数,SUM(数量), "
		xSql = xSql & "本部発注単位,単位名称, "
		xSql = xSql & agintPage & " "
		xSql = xSql & "FROM ( "

		xSql = xSql & "SELECT "
		xSql = xSql & "G_振替F.企業CD, "
		xSql = xSql & "G_振替F.振替元店舗CD,M_店舗_配送.店舗名称 振替元店舗名称, "
		xSql = xSql & "M_地区.地区CD,M_地区.地区名称, "
		xSql = xSql & "G_振替F.振替先店舗CD,M_店舗.店舗名称 振替先店舗名称, "
		xSql = xSql & "G_振替F.振替先部門CD,M_部門.部門名称 振替先部門名称, "
		xSql = xSql & "G_振替F.科目CD,M_科目.科目名称, "
		xSql = xSql & "G_振替F.振替日 納品日,G_振替F.管理番号,'' 受注日, "
		xSql = xSql & "VM_企業店舗食材.棚番CD,M_棚番.棚番名称, "

		xSql = xSql & "VM_企業店舗食材.企業食材CD,VM_企業店舗食材.企業食材名称, "
		xSql = xSql & "CASE WHEN REPLACE(VM_企業店舗食材.新仕入先開始日,'/','') IS NULL "
		xSql = xSql & "          OR REPLACE(VM_企業店舗食材.新仕入先開始日,'/','') > "
		xSql = xSql & "          REPLACE(G_振替F.納品日,'/','') "
		xSql = xSql & "     THEN VM_企業店舗食材.規格 "
		xSql = xSql & "     WHEN REPLACE(VM_企業店舗食材.新仕入先開始日,'/','') IS NULL "
		xSql = xSql & "          OR REPLACE(VM_企業店舗食材.新仕入先開始日,'/','') <= "
		xSql = xSql & "          REPLACE(G_振替F.納品日,'/','') THEN VM_企業店舗食材.新規格 END 規格, "
		xSql = xSql & "VM_企業店舗食材.本部入数,SUM(G_振替F.振替数量) 数量, "
		xSql = xSql & "VM_企業店舗食材.本部発注単位,M_単位.単位名称 "

		xSql = xSql & "FROM G_振替F "
		xSql = xSql & "LEFT JOIN M_店舗 "
		xSql = xSql & " ON G_振替F.企業CD = M_店舗.企業CD AND G_振替F.振替先店舗CD = M_店舗.店舗CD "
		xSql = xSql & "LEFT JOIN M_地区 "
		xSql = xSql & " ON M_店舗.企業CD = M_地区.企業CD AND M_店舗.地区CD = M_地区.地区CD "
		xSql = xSql & "INNER JOIN ( "
		xSql = xSql & "  SELECT * FROM M_店舗 "
		xSql = xSql & "  WHERE 企業CD = " & aglngKigyoCd & " "
		xSql = xSql & "  AND 店舗区分 = 2 "
		xSql = xSql & ") M_店舗_配送 "
		xSql = xSql & " ON G_振替F.企業CD = M_店舗_配送.企業CD AND G_振替F.振替元店舗CD = M_店舗_配送.店舗CD "
		xSql = xSql & "INNER JOIN VM_企業店舗食材 "
		xSql = xSql & " ON G_振替F.企業CD = VM_企業店舗食材.企業CD AND G_振替F.振替先店舗CD = VM_企業店舗食材.店舗CD "
		xSql = xSql & " AND G_振替F.企業食材CD = VM_企業店舗食材.企業食材CD "
		xSql = xSql & "LEFT JOIN M_棚番 "
		xSql = xSql & " ON VM_企業店舗食材.企業CD = M_棚番.企業CD AND VM_企業店舗食材.棚番CD = M_棚番.棚番CD "
		xSql = xSql & "INNER JOIN M_単位 "
		xSql = xSql & " ON VM_企業店舗食材.本部発注単位 = M_単位.単位CD "
		xSql = xSql & "LEFT JOIN M_部門 "
		xSql = xSql & " ON G_振替F.企業CD = M_部門.企業CD AND G_振替F.振替先店舗CD = M_部門.店舗CD "
		xSql = xSql & " AND G_振替F.振替先部門CD = M_部門.部門CD "
		xSql = xSql & "LEFT JOIN M_科目 "
		xSql = xSql & " ON G_振替F.企業CD = M_科目.企業CD AND G_振替F.科目CD = M_科目.科目CD "

		xSql = xSql & "WHERE G_振替F.企業CD =" & aglngKigyoCd & " "
		If apstrHaisoCd <> "NOSELECT" Then
		    xSql = xSql & "AND G_振替F.振替元店舗CD=" & apstrHaisoCd & " "
'		Else
'		    xSql = xSql & "AND G_振替F.振替元店舗CD <> 0 "
		End If
		If apstrTikuCd <> "NOSELECT" Then
		    xSql = xSql & "AND M_地区.地区CD IN (" & apstrTikuCd & ") "
		End If
		If apstrTenpoCd <> "NOSELECT" Then
		    xSql = xSql & "AND G_振替F.振替先店舗CD IN (" & apstrTenpoCd & ")"
		End If
		If apstrKamokuCd <> "NOSELECT" Then
		    xSql = xSql & "AND M_科目.科目CD IN (" & apstrKamokuCd & ")"
		End If
		If agintShiteibi = "0" Then
		    xSql = xSql & "AND G_振替F.発注日 = '" & Shitei_Day & "' "
		Else
		    xSql = xSql & "AND G_振替F.振替日 = '" & Shitei_Day & "' "
		End If
		If aglngKanriNo <> "" Then
		    xSql = xSql & "AND G_振替F.管理番号 = " & aglngKanriNo & " "
		End If
		xSql = xSql & "GROUP BY "
		xSql = xSql & "G_振替F.企業CD, "
		xSql = xSql & "G_振替F.振替元店舗CD,M_店舗_配送.店舗名称, "
		xSql = xSql & "M_地区.地区CD,M_地区.地区名称, "
		xSql = xSql & "G_振替F.振替先店舗CD,M_店舗.店舗名称, "
		xSql = xSql & "G_振替F.振替先部門CD,M_部門.部門名称, "
		xSql = xSql & "G_振替F.科目CD,M_科目.科目名称, "
		xSql = xSql & "G_振替F.振替日,G_振替F.管理番号, "
		xSql = xSql & "VM_企業店舗食材.棚番CD,M_棚番.棚番名称, "

		xSql = xSql & "VM_企業店舗食材.企業食材CD,VM_企業店舗食材.企業食材名称, "
		xSql = xSql & "CASE WHEN REPLACE(VM_企業店舗食材.新仕入先開始日,'/','') IS NULL "
		xSql = xSql & "          OR REPLACE(VM_企業店舗食材.新仕入先開始日,'/','') > "
		xSql = xSql & "          REPLACE(G_振替F.納品日,'/','') "
		xSql = xSql & "     THEN VM_企業店舗食材.規格 "
		xSql = xSql & "     WHEN REPLACE(VM_企業店舗食材.新仕入先開始日,'/','') IS NULL "
		xSql = xSql & "          OR REPLACE(VM_企業店舗食材.新仕入先開始日,'/','') <= "
		xSql = xSql & "          REPLACE(G_振替F.納品日,'/','') THEN VM_企業店舗食材.新規格 END, "
		xSql = xSql & "VM_企業店舗食材.本部入数, "
		xSql = xSql & "VM_企業店舗食材.本部発注単位,M_単位.単位名称 "

'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

		xSql = xSql & "UNION "

		xSql = xSql & "SELECT "
		xSql = xSql & "G_入荷予定F.企業CD, "
		xSql = xSql & "G_入荷予定F.配送部門CD 振替元店舗CD,M_店舗_配送.店舗名称 振替元店舗名称, "
		xSql = xSql & "M_地区.地区CD,M_地区.地区名称, "
		xSql = xSql & "G_入荷予定F.店舗CD 振替先店舗CD,M_店舗.店舗名称 振替先店舗名称, "
		xSql = xSql & "G_入荷予定F.部門CD 振替先部門CD,M_部門.部門名称 振替先部門名称, "
		xSql = xSql & "G_入荷予定F.科目CD,M_科目.科目名称, "
		xSql = xSql & "G_入荷予定F.納品日,0 AS 管理番号,G_入荷予定F.受注日, "
		xSql = xSql & "VM_企業店舗食材.棚番CD,M_棚番.棚番名称, "

		xSql = xSql & "VM_企業店舗食材.企業食材CD,VM_企業店舗食材.企業食材名称, "
		xSql = xSql & "CASE WHEN REPLACE(VM_企業店舗食材.新仕入先開始日,'/','') IS NULL "
		xSql = xSql & "          OR REPLACE(VM_企業店舗食材.新仕入先開始日,'/','') > "
		xSql = xSql & "          REPLACE(G_入荷予定F.納品日,'/','') "
		xSql = xSql & "     THEN VM_企業店舗食材.規格 "
		xSql = xSql & "     WHEN REPLACE(VM_企業店舗食材.新仕入先開始日,'/','') IS NULL "
		xSql = xSql & "          OR REPLACE(VM_企業店舗食材.新仕入先開始日,'/','') <= "
		xSql = xSql & "          REPLACE(G_入荷予定F.納品日,'/','') THEN VM_企業店舗食材.新規格 END 規格, "
		xSql = xSql & "VM_企業店舗食材.本部入数,SUM(G_入荷予定F.発注数量) 数量, "
		xSql = xSql & "VM_企業店舗食材.本部発注単位,M_単位.単位名称 "

		xSql = xSql & "FROM G_入荷予定F "
		xSql = xSql & "LEFT JOIN M_店舗 "
		xSql = xSql & " ON G_入荷予定F.企業CD = M_店舗.企業CD AND G_入荷予定F.店舗CD = M_店舗.店舗CD "
		xSql = xSql & "LEFT JOIN M_地区 "
		xSql = xSql & " ON M_店舗.企業CD = M_地区.企業CD AND M_店舗.地区CD = M_地区.地区CD "
		xSql = xSql & "INNER JOIN ( "
		xSql = xSql & "  SELECT * FROM M_店舗 "
		xSql = xSql & "  WHERE 企業CD = " & aglngKigyoCd & " "
		xSql = xSql & "  AND 店舗区分 = 2 "
		xSql = xSql & ") M_店舗_配送 "
		xSql = xSql & " ON G_入荷予定F.企業CD = M_店舗_配送.企業CD AND G_入荷予定F.配送部門CD = M_店舗_配送.店舗CD "
		xSql = xSql & "INNER JOIN VM_企業店舗食材 "
		xSql = xSql & " ON G_入荷予定F.企業CD = VM_企業店舗食材.企業CD AND G_入荷予定F.店舗CD = VM_企業店舗食材.店舗CD "
		xSql = xSql & " AND G_入荷予定F.企業食材CD = VM_企業店舗食材.企業食材CD "
		xSql = xSql & "LEFT JOIN M_棚番 "
		xSql = xSql & " ON VM_企業店舗食材.企業CD = M_棚番.企業CD AND VM_企業店舗食材.棚番CD = M_棚番.棚番CD "
		xSql = xSql & "INNER JOIN M_単位 "
		xSql = xSql & " ON VM_企業店舗食材.本部発注単位 = M_単位.単位CD "
		xSql = xSql & "LEFT JOIN M_部門 "
		xSql = xSql & " ON G_入荷予定F.企業CD = M_部門.企業CD AND G_入荷予定F.店舗CD = M_部門.店舗CD "
		xSql = xSql & " AND G_入荷予定F.部門CD = M_部門.部門CD "
		xSql = xSql & "LEFT JOIN M_科目 "
		xSql = xSql & " ON G_入荷予定F.企業CD = M_科目.企業CD AND G_入荷予定F.科目CD = M_科目.科目CD "

		xSql = xSql & "WHERE G_入荷予定F.企業CD =" & aglngKigyoCd & " "
		xSql = xSql & "AND G_入荷予定F.振替確定ﾌﾗｸﾞ =0 "
		If apstrHaisoCd <> "NOSELECT" Then
		    xSql = xSql & "AND G_入荷予定F.配送部門CD=" & apstrHaisoCd & " "
'		Else
'		    xSql = xSql & "AND G_入荷予定F.配送部門CD <> 0 "
		End If
		If apstrTikuCd <> "NOSELECT" Then
		    xSql = xSql & "AND M_地区.地区CD IN (" & apstrTikuCd & ") "
		End If
		If apstrTenpoCd <> "NOSELECT" Then
		    xSql = xSql & "AND G_入荷予定F.店舗CD IN (" & apstrTenpoCd & ")"
		End If
		If apstrKamokuCd <> "NOSELECT" Then
		    xSql = xSql & "AND M_科目.科目CD IN (" & apstrKamokuCd & ")"
		End If
		If agintShiteibi = "0" Then
		    xSql = xSql & "AND G_入荷予定F.受注日 = '" & Shitei_Day & "' "
		Else
		    xSql = xSql & "AND G_入荷予定F.納品日 = '" & Shitei_Day & "' "
		End If
		xSql = xSql & "GROUP BY "
		xSql = xSql & "G_入荷予定F.企業CD, "
		xSql = xSql & "G_入荷予定F.配送部門CD,M_店舗_配送.店舗名称, "
		xSql = xSql & "M_地区.地区CD,M_地区.地区名称, "
		xSql = xSql & "G_入荷予定F.店舗CD,M_店舗.店舗名称, "
		xSql = xSql & "G_入荷予定F.部門CD,M_部門.部門名称, "
		xSql = xSql & "G_入荷予定F.科目CD,M_科目.科目名称, "
		xSql = xSql & "G_入荷予定F.納品日,G_入荷予定F.受注日, "
		xSql = xSql & "VM_企業店舗食材.棚番CD,M_棚番.棚番名称, "

		xSql = xSql & "VM_企業店舗食材.企業食材CD,VM_企業店舗食材.企業食材名称, "
		xSql = xSql & "CASE WHEN REPLACE(VM_企業店舗食材.新仕入先開始日,'/','') IS NULL "
		xSql = xSql & "          OR REPLACE(VM_企業店舗食材.新仕入先開始日,'/','') > "
		xSql = xSql & "          REPLACE(G_入荷予定F.納品日,'/','') "
		xSql = xSql & "     THEN VM_企業店舗食材.規格 "
		xSql = xSql & "     WHEN REPLACE(VM_企業店舗食材.新仕入先開始日,'/','') IS NULL "
		xSql = xSql & "          OR REPLACE(VM_企業店舗食材.新仕入先開始日,'/','') <= "
		xSql = xSql & "          REPLACE(G_入荷予定F.納品日,'/','') THEN VM_企業店舗食材.新規格 END, "
		xSql = xSql & "VM_企業店舗食材.本部入数, "
		xSql = xSql & "VM_企業店舗食材.本部発注単位,M_単位.単位名称 ) AA "

		xSql = xSql & "GROUP BY "
		xSql = xSql & "企業CD, "
		xSql = xSql & "振替元店舗CD,振替元店舗名称, "
		xSql = xSql & "地区CD,地区名称, "
		xSql = xSql & "振替先店舗CD,振替先店舗名称, "
		xSql = xSql & "振替先部門CD,振替先部門名称, "
		xSql = xSql & "科目CD,科目名称, "
		xSql = xSql & "納品日,管理番号, "
		xSql = xSql & "棚番CD,棚番名称, "
		xSql = xSql & "企業食材CD,企業食材名称, "
		xSql = xSql & "規格, "
		xSql = xSql & "本部入数, "
		xSql = xSql & "本部発注単位,単位名称 "

'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

Response.Write xSQL
Response.end
		objConn.execute xSQL,intChkCd
		if err <> 0 then
			objConn.rollbacktrans	'ロールバック
			call asErrorHTML(1)
			exit sub
		end if

		'存在チェック
		if clng(intChkCd) <= 0 then
		'データなし
			objConn.rollbacktrans	'ロールバック
			call asErrorHTML(0)
			exit sub
		end if

'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'コミット
	objConn.committrans
		
'ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ作成
'★★★★ここから★★★★★

	Set rptServer = server.CreateObject(AR2_COMMON & ".RptServer")

	'デバッグ用のログを出力します。
	rptServer.Debugging = true
	rptServer.RPXName = ("ghr240.rpx")

	apstrSql = " SELECT *,"
	apstrSql = apstrSql & " CASE WHEN 規格 IS NULL OR 規格 = '' "
	apstrSql = apstrSql & "      THEN 食材名称 ELSE 食材名称+'【'+規格+'】' END AS 食規"
	apstrSql = apstrSql & ",CASE WHEN REPLACE(ISNULL(納品日,''),'/','')='' "
	apstrSql = apstrSql & "      THEN '0' ELSE REPLACE(納品日,'/','') END + "
	apstrSql = apstrSql & " CONVERT(VARCHAR,科目CD) + CONVERT(VARCHAR,管理番号) AS 合成コード"
	select case agintPage
	case 1		'科目コード
		apstrSql = apstrSql & ",CONVERT(VARCHAR,科目CD) AS ブレーク値"
	case 10		'管理番号
		apstrSql = apstrSql & ",CONVERT(VARCHAR,管理番号) AS ブレーク値"
	case 100	'納品日
		apstrSql = apstrSql & ",CASE WHEN REPLACE(ISNULL(納品日,''),'/','')='' "
		apstrSql = apstrSql & "      THEN '0' ELSE REPLACE(納品日,'/','') END AS ブレーク値"
	case 11		'科目コード・管理番号
		apstrSql = apstrSql & ",CONVERT(VARCHAR,科目CD) + CONVERT(VARCHAR,管理番号) AS ブレーク値"
	case 101	'科目コード・納品日
		apstrSql = apstrSql & ",CASE WHEN REPLACE(ISNULL(納品日,''),'/','')='' "
		apstrSql = apstrSql & "      THEN '0' ELSE REPLACE(納品日,'/','') END + "
		apstrSql = apstrSql & " CONVERT(VARCHAR,科目CD) AS ブレーク値"
	case 110	'管理番号・納品日
		apstrSql = apstrSql & ",CASE WHEN REPLACE(ISNULL(納品日,''),'/','')='' "
		apstrSql = apstrSql & "      THEN '0' ELSE REPLACE(納品日,'/','') END + "
		apstrSql = apstrSql & " CONVERT(VARCHAR,管理番号) AS ブレーク値"
	case 111	'科目コード・管理番号・納品日
		apstrSql = apstrSql & ",CASE WHEN REPLACE(ISNULL(納品日,''),'/','')='' "
		apstrSql = apstrSql & "      THEN '0' ELSE REPLACE(納品日,'/','') END + "
		apstrSql = apstrSql & " CONVERT(VARCHAR,科目CD) + CONVERT(VARCHAR,管理番号) AS ブレーク値"
	case else	'指定なし
		apstrSql = apstrSql & ",'0' AS ブレーク値"
	END select
	apstrSql = apstrSql & " FROM WH_配送部門用ﾋﾟｯｷﾝｸﾞﾘｽﾄ"
	apstrSql = apstrSql & " WHERE SESSIONID = '" & agstrSessionID & "' AND"
	apstrSql = apstrSql & " 作成日時='" & agstrSystemDate & "'"

	select case agintSort
	case 0		'棚番コード
		apstrSql = apstrSql & " ORDER BY 地区CD,配送部門CD,納品日,店舗CD,部門CD,科目CD,管理番号,棚番CD,食材CD"
	case 1		'棚番名
		apstrSql = apstrSql & " ORDER BY 地区CD,配送部門CD,納品日,店舗CD,部門CD,科目CD,管理番号,棚番名称,食材CD"
	case 2		'食材コード
		apstrSql = apstrSql & " ORDER BY 地区CD,配送部門CD,納品日,店舗CD,部門CD,科目CD,管理番号,食材CD,棚番CD"
	END select
'Response.Write apstrSql
'Response.end

'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	rptServer.SQL = apstrSql

	rptServer.CommandTime = RPT_TIMEOUT
	rptServer.ConnectString = DB_CONNECTSTRING_ARPT
	rptServer.RptPath = RPT_OUTPUT_PATH
	rptServer.RpxPath = RPX_PATH
	'ﾊﾟﾗﾒｰﾀ指定(ﾍﾟｰｼﾞ・日付・時間・指定日・日付指定・出力区分)
	rptServer.PagePtn = Request("hidPage")
	rptServer.DatePtn = Request("hidDate")
	rptServer.TimePtn = Request("hidTime")
	'WebサーバーにRDFファイルを保存し、ファイル名を取得します。
	fname = rptServer.SaveToRDFFile()

'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'操作監視履歴(検索終了)
	if PG_KANSHI="ON" then
		call cfSrchWriteEndLog(false,agstrSystemDate)
	end if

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

	If  fName<>""  Then ' 成功
		call cfCloseDatabase
		'ActiveX Controlのコードを作成します。
		Call SendActiveXHTML(false,"parent.fraCommand.afPreview();")
	Else '<!-- rptServer.RunReport() 失敗 -->
		Call SendRunReportError()
	End If
		
	Set rptServer = Nothing

	Call CloseAndCleanup()

'★★★★ここまで★★★★★
	
    'データベース接続解除
	call cfCloseDatabase
	
end sub
%>	

<%
Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: apintError :エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/10/14 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim apstrMsg  'エラーメッセージ

	if cint(apintError)<>99 then
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(false,agstrSystemDate)
		end if
	end if
	
	'エラー分別
	select case apintError
		case 0
			apstrMsg = "検索データはありませんでした"
		case 1
			apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆
	
	'HTML作成
%>
	<!--<body onload="setTimeout('csClrRPTSTATUS()',3000)">-->
	<body onload="ajPrevOn();">
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
	<td nowrap align="center"><font color="red" size="4"><strong><% = apstrMsg %><strong></font>
	<p>
	</td></tr>
	</table>
	</center>
	</body>
	</html>
	
<%
end sub
%>

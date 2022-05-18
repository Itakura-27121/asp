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
'*  更新履歴　　　: 2005/11/15 Ver 002 検索条件に「更新日時」を追加 by 安倍
'*  更新履歴　　　: 2005/12/14 Ver 003 ピッキング日追加対応  by toho大森
'*  更新履歴　　　: 2008/07/30 Rev 8.7.30 数量⇒発注した数量を表示するよう修正 by M.Iiduka
'*  更新履歴　　　: 2008/08/18 Rev 8.8.18 数量⇒入数を考慮した数量、単位⇒在庫単位を表示するよう修正 by M.Iiduka
'*  更新履歴　    : 2010/03/16 Rev 10.3.16 SVF化対応 by 宮本
'*                : Rev 22.5.11 【保守対応】V2A9-374_卸在庫の画面遷移について(help-7811)  by 川上
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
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
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
<title>ピッキングリスト</title>
</head>
<script language="javascript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

function ajPrevOn(){
	parent.fraCommand.preview.removeAttribute("disabled");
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
	Dim agintShiteibi			'日付指定 【受注日：0  納品日：1  ﾋﾟｯｷﾝｸﾞ日：2】 → 値追加
	Dim agintSort				'ソート順 【棚番コード：0  棚番名：1  食材コード：2】
	Dim agintPage				'改ページ区分 【科目：1  管理番号：2  納品日：3 ⇒ 以上の複合値(例：科目且つ納品日：4)】
	Dim aglngKanriNo			'管理番号
	Dim agstrKoushinDate		'更新日時
	
	Dim aglngTotalData			'検索データ総数
	Dim agstrTblData()			'検索データ
	Dim agstrResultFlg			'検索結果フラグ
		
	Dim aglngKigyoCd_S			'所属企業コード
	Dim agstrKigyoKbn_S			'企業区分
	Dim agstrTenpoCd_S			'店舗CD

	'メイン
	call asMain
	
Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'データ引継ぎ
	aglngKigyoCd_S		= Request("hidKigyoCd")
	agstrKigyoKbn_S       = Trim(CStr(Session("wk_ComType")))			'企業区分
	agstrTenpoCd_S		= Trim(CStr(Session("wk_BrcCD")))				'店舗CD

	'データベース接続
	call cfConnectDatabase

	'WK作成
	call asCreateWk
	
	'データベース接続解除
	call cfCloseDatabase

end sub
%>

<%
Sub asCreateWk()
'************************************************************************
'*  関数名　　: Sub asCreateWk() 
'*  版数　　　: 001
'*  機能概要　: ﾜｰｸ作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/10/14 Ver 001 版数を001とする  by toho大森
'*  更新履歴　: 2005/12/14 Ver 002 ピッキング日追加対応  by toho大森
'*  更新履歴　: 2010/03/16 Rev 10.3.16 SVF化対応 by 宮本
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
		
	on error resume next

	'******引継データセット******
	'SESSIONID
	agstrSessionID = session.SessionID
	
	'システム日付	
	agstrSystemDate = cfSetDatetime()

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
	
	'更新日時
	if Request("Koushinbi_Year")<>"9999" and Request("Koushinbi_Month")<>"99" and Request("Koushinbi_Day")<>"99" then
		agstrKoushinDate = cfFormatDate(Request("Koushinbi_Year"),Request("Koushinbi_Month"),Request("Koushinbi_Day"))
		agstrKoushinDate = agstrKoushinDate & " " & RIGHT("00" & Request("Koushin_Hour"), 2) & ":" & RIGHT("00" & Request("Koushin_Min"), 2) & ":00"
	end if
 
	'日付指定 【受注日：0  納品日：1  ﾋﾟｯｷﾝｸﾞ日：2】 → 値追加
'	agintShiteibi = Request("radDay")
	agintShiteibi = Request("hidDay")

	'改ページ区分 【科目：1  管理番号：10  納品日：100 ⇒ 以上の複合値(例：科目且つ納品日：101)】
	agintPage = Request("hidKaiPage")
	
	'ソート順 【棚番コード：0  棚番名：1  食材コード：2】
'	agintSort = Request("radSort")
	agintSort = Request("hidSort")
	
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
		'				★★SVH_配送部門用ﾋﾟｯｷﾝｸﾞﾘｽﾄにデータ追加★★
		'-------------------------------------------------------------------
		xSQL = "INSERT INTO SVH_配送部門用ﾋﾟｯｷﾝｸﾞﾘｽﾄ ( "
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
		xSQL = xSQL & "改頁区分,ﾋﾟｯｷﾝｸﾞ日) "		'追加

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
		xSql = xSql & "本部在庫単位,単位名称, "
		xSql = xSql & agintPage & ",ﾋﾟｯｷﾝｸﾞ日 "	'追加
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
		xSql = xSql & "VM_企業店舗食材.本部在庫単位,M_単位.単位名称,IsNull(G_振替F.ﾋﾟｯｷﾝｸﾞ日,G_振替F.振替日) ﾋﾟｯｷﾝｸﾞ日 "	'追加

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
		xSql = xSql & " ON VM_企業店舗食材.本部在庫単位 = M_単位.単位CD "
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
		select case agintShiteibi
		case "0"
		    xSql = xSql & "AND G_振替F.発注日 = '" & Shitei_Day & "' "
		case "1"
		    xSql = xSql & "AND G_振替F.振替日 = '" & Shitei_Day & "' "
		case "2"
		    xSql = xSql & "AND IsNull(G_振替F.ﾋﾟｯｷﾝｸﾞ日,G_振替F.振替日) = '" & Shitei_Day & "' "	'追加
		End select
		If aglngKanriNo <> "" Then
		    xSql = xSql & "AND G_振替F.管理番号 = " & aglngKanriNo & " "
		End If
		if agstrKoushinDate<>"" then
			xSql = xSql & " AND G_振替F.更新日付 >= '" & agstrKoushinDate & "' "
		end if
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
		xSql = xSql & "VM_企業店舗食材.本部在庫単位,M_単位.単位名称,IsNull(G_振替F.ﾋﾟｯｷﾝｸﾞ日,G_振替F.振替日) "	'追加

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
		xSql = xSql & "VM_企業店舗食材.本部在庫単位,M_単位.単位名称,IsNull(G_入荷予定F.ﾋﾟｯｷﾝｸﾞ日,G_入荷予定F.納品日) ﾋﾟｯｷﾝｸﾞ日 "	'追加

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
		xSql = xSql & " ON VM_企業店舗食材.本部在庫単位 = M_単位.単位CD "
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
		select case agintShiteibi
		case "0"
		    xSql = xSql & "AND G_入荷予定F.受注日 = '" & Shitei_Day & "' "
		case "1"
		    xSql = xSql & "AND G_入荷予定F.納品日 = '" & Shitei_Day & "' "
		case "2"
		    xSql = xSql & "AND IsNull(G_入荷予定F.ﾋﾟｯｷﾝｸﾞ日,G_入荷予定F.納品日) = '" & Shitei_Day & "' "	'追加
		End select
		if agstrKoushinDate<>"" then
			xSql = xSql & " AND G_入荷予定F.更新日付 >= '" & agstrKoushinDate & "' "
		end if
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
		xSql = xSql & "VM_企業店舗食材.本部在庫単位,M_単位.単位名称,IsNull(G_入荷予定F.ﾋﾟｯｷﾝｸﾞ日,G_入荷予定F.納品日)) AA "		'追加 
		xSql = xSql & "INNER JOIN ( "
		xSql = xSql & "  SELECT M_店舗.店舗CD FROM M_店舗 "
		xSql = xSql & "  LEFT JOIN "
		xSql = xSql & "   M_店舗詳細 "
		xSql = xSql & "  ON M_店舗.企業CD = M_店舗詳細.企業CD "
		xSql = xSql & "  AND M_店舗.店舗CD = M_店舗詳細.店舗CD "
		xSql = xSql & "  LEFT JOIN "
		xSql = xSql & "   M_企業修正 "
		xSql = xSql & "  ON M_店舗.企業CD = M_企業修正.企業CD "
		xSql = xSql & "  WHERE "
		xSql = xSql & "   M_店舗.企業CD = " & aglngKigyoCd & " "
		xStr = xStr & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
		xStr = xStr & "				THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
		xStr = xStr & "				ELSE '9999/99/99' END) >= '" & left(cfSetDatetime(),10) & "' "
		xSql = xSql & "	) M_店舗_1 "
		xSql = xSql & " ON M_店舗_1.店舗CD = AA.振替先店舗CD "
		xSql = xSql & "INNER JOIN ( "
		xSql = xSql & "  SELECT M_店舗.店舗CD FROM M_店舗 "
		xSql = xSql & "  LEFT JOIN "
		xSql = xSql & "   M_店舗詳細 "
		xSql = xSql & "  ON M_店舗.企業CD = M_店舗詳細.企業CD "
		xSql = xSql & "  AND M_店舗.店舗CD = M_店舗詳細.店舗CD "
		xSql = xSql & "  LEFT JOIN "
		xSql = xSql & "   M_企業修正 "
		xSql = xSql & "  ON M_店舗.企業CD = M_企業修正.企業CD "
		xSql = xSql & "  WHERE "
		xSql = xSql & "   M_店舗.企業CD = " & aglngKigyoCd & " "
		xStr = xStr & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
		xStr = xStr & "				THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
		xStr = xStr & "				ELSE '9999/99/99' END) >= '" & left(cfSetDatetime(),10) & "' "
		xSql = xSql & "	) M_店舗_2 "
		xSql = xSql & " ON M_店舗_2.店舗CD = AA.振替元店舗CD "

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
		xSql = xSql & "本部在庫単位,単位名称,ﾋﾟｯｷﾝｸﾞ日 "	'追加

'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

'Response.Write xSQL
'Response.end
		objConn.execute xSQL,intChkCd
		
		if err <> 0 then
			objConn.rollbacktrans	'ロールバック
			Call csOutputLogTxt(err.number, "asCreateWk(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","ghr240")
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

	
	'企業CDL、企業名称L更新処理
	If Not cfGetRptDispConfKigyo(aglngKigyoCd_S, agstrTenpoCd_S, agstrKigyoKbn_S, False) Then
			'エラー
			objConn.rollbacktrans	'ロールバック
			Call csOutputLogTxt(err.number, "asCreateWk(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error","ghr240")
			call asErrorHTML(1)
			Exit sub
	end if

	'コミット
	objConn.committrans
	
	'レポート表示
	call asOpenRpt

end sub
%>	

<%
Function cfGetRptDispConfKigyo(vKigyoCd, vTenpoCd, vUserKbn, vFlgConnectDB)
'*******************************************************************************************************************
'*  関数名　　: Sub cfGetRptDispConfKigyo()
'*  版数　　　: 001
'*  機能概要　: 帳票表示設定を取得し、企業L・Rを更新する
'*  引数　　　: vKigyoCd            : 企業CD
'*			  : vTenpoCd            : 店舗CD
'*			  : vUserKbn            : 利用者区分
'*			  : vFlgConnectDB       : DB接続ﾌﾗｸﾞ(True:接続する、接続しない)
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2010/03/16 Rev 10.3.16 新規作成 by 宮本
'*******************************************************************************************************************
	Dim xSql
	Dim xSql2
	Dim xCnt
	Dim xDataCnt
	Dim xDataTbl()
	Dim xblnZeeTenpo
	Dim xblnZarTenpo
	Dim xNull
	Dim xKigyoL_NM
	Dim xKigyoR_NM
	Dim xTableName1
	Dim xTableName2
	Dim xItemKigyoL_CD	
	Dim xItemKigyoL_NM	
	Dim xItemKigyoR_Disp	

	cfGetRptDispConfKigyo = False
	
On Error Resume Next
	xTableName1 = "WK_TBL"
	xTableName2 = "WK_TBL2"
	xNull = "NULL"
	'ﾃﾞﾌｫﾙﾄ値をｾｯﾄ
	xblnZeeTenpo = False
	xblnZarTenpo = False
	xItemKigyoL_CD  = "WK_企業_L.企業CD"
	xItemKigyoL_NM  = "WK_企業_L.企業略称"
	xKigyoL_NM = "WK_企業_L.企業略称"
	xItemKigyoR_Disp = xNull
	
	'SQL作成
	xSql = ""
	xSql = xSql & "SELECT 表示ﾌﾗｸﾞL"
	xSql = xSql & "     , 表示名称区分L"
	xSql = xSql & "  FROM (SELECT M_帳票表示設定.*"
	xSql = xSql & "          FROM M_帳票表示設定 WITH(NOLOCK)"
	xSql = xSql & "         WHERE EXISTS"
	xSql = xSql & "               (SELECT *"
	xSql = xSql & "                  FROM M_帳票表示設定 WK_TBL WITH(NOLOCK) "
	xSql = xSql & "                 WHERE M_帳票表示設定.企業CD     = WK_TBL.企業CD"
	xSql = xSql & "                   AND (   WK_TBL.店舗CD = " & vTenpoCd
	xSql = xSql & "                        OR WK_TBL.店舗CD = 0"
	xSql = xSql & "                       )"
	xSql = xSql & "                HAVING M_帳票表示設定.店舗CD = MAX(WK_TBL.店舗CD)"
	xSql = xSql & "               )"
	xSql = xSql & "       ) M_帳票表示設定"
	xSql = xSql & " WHERE 企業CD = " & vKigyoCd
	xSql = xSql & "   AND (   店舗CD = 0"
	xSql = xSql & "        OR 店舗CD = " & vTenpoCd
	xSql = xSql & "       )"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xDataCnt, xDataTbl, vFlgConnectDB)
		Case SQL_NG
			Exit Function
		Case SQL_SUCCESS
			If (xItemKigyoL_CD <> xNull) Then
				If (CInt(Trim(xDataTbl(0, 0))) = 0) Then
					xItemKigyoL_CD = xNull
					xItemKigyoL_NM = xNull
				Else
					If Trim(xDataTbl(1, 0)) = "0" Then
						xItemKigyoL_NM = "WK_企業_L.企業名称"
						xKigyoL_NM = "WK_企業_L.企業名称"
					End If
				End If
			End If
	End Select
		
	'結合SQLの作成
	xSql = ""
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_店舗 WK_店舗"
	xSql = xSql & "    ON " & xTableName1 & ".企業CD = WK_店舗.企業CD"
	'              左側表示企業情報の取得JOIN
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業 WK_企業_L"
	If vUserKbn <> "4" Then
		xSql = xSql & "    ON WK_店舗.企業CD = WK_企業_L.企業CD"
	Else
		'店舗ﾕｰｻﾞの場合
		If xblnZeeTenpo Then
			xSql = xSql & "    ON CASE WHEN WK_店舗.真FC区分 = 0"
			xSql = xSql & "            THEN WK_店舗.企業CD"
			xSql = xSql & "            ELSE WK_店舗.FCｵｰﾅｰ企業CD"
			xSql = xSql & "        END = WK_企業_L.企業CD"
		Else
			xSql = xSql & "    ON WK_店舗.企業CD = WK_企業_L.企業CD"
		End If
	End If
	
	xSql = xSql & "   Where " & xTableName1 & ".SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "   and " & xTableName1 & ".作成日時  = '" & agstrSystemDate & "'"
	xSql = xSql & "   group by 	 SESSIONID, 作成日時 "

	xSql2 = ""	
	xSql2 = xSql2 & "UPDATE SVH_配送部門用ﾋﾟｯｷﾝｸﾞﾘｽﾄ set "
	xSql2 = xSql2 & " 企業CDL=WK_企業CDL"
	xSql2 = xSql2 & ",企業名称L=WK_企業名称L"
		
	xSql2 = xSql2 & " FROM ("
	xSql2 = xSql2 & " select SESSIONID,作成日時,WK_TBL.企業CD"
	xSql2 = xSql2 & "," & xItemKigyoL_CD & " WK_企業CDL"

	xSql2 = xSql2 & "," & xItemKigyoL_NM & " WK_企業名称L"
	xSql2 = xSql2 & " from SVH_配送部門用ﾋﾟｯｷﾝｸﾞﾘｽﾄ " & xTableName1 & " "
	xSql2 = xSql2 & xSql
		
	xSql2 = xSql2 & " 	," & xTableName1 & ".企業CD "
	xSql2 = xSql2 & " 	,WK_企業_L.企業CD " 
	if xItemKigyoL_NM <> xNull then
		xSql2 = xSql2 & " 	," & xKigyoL_NM
	end if
		
	xSql2 = xSql2 & ") " & xTableName2 & " "

	xSql2 = xSql2 & " WHERE " & xTableName2 & ".SESSIONID=SVH_配送部門用ﾋﾟｯｷﾝｸﾞﾘｽﾄ.SESSIONID"
	xSql2 = xSql2 & "   and " & xTableName2 & ".作成日時= SVH_配送部門用ﾋﾟｯｷﾝｸﾞﾘｽﾄ.作成日時"
	xSql2 = xSql2 & "   and " & xTableName2 & ".企業CD=SVH_配送部門用ﾋﾟｯｷﾝｸﾞﾘｽﾄ.企業CD"
	xSql2 = xSql2 & "   and SVH_配送部門用ﾋﾟｯｷﾝｸﾞﾘｽﾄ.SESSIONID = '" & agstrSessionID & "'"
	xSql2 = xSql2 & "   and SVH_配送部門用ﾋﾟｯｷﾝｸﾞﾘｽﾄ.作成日時  = '" & agstrSystemDate & "'"
		
	objConn.execute xSql2,xCnt
					
	if err<>0 then
		call csOutputLogTxt(err.number, "cfGetRptDispConfKigyo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","ghr240")
		call asErrorHTML(1)
		exit function
	end if
	
	'正常終了
	cfGetRptDispConfKigyo = True
End Function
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
'*  更新履歴　: 2010/03/16 Rev 10.3.16 処理分離 by 宮本
'************************************************************************

	'******変数宣言******
	Dim apstrSql	'SQL文
	Dim xobjSvf		'帳票エンジン

	apstrSql = " SELECT *"
	select case agintPage
	case 1		'科目コード
		apstrSql = apstrSql & ",RIGHT('0000' + CONVERT(VARCHAR,科目CD), 4) AS 改ページキー"
		apstrSql = apstrSql & ",CASE WHEN REPLACE(ISNULL(納品日,''),'/','')='' "
		apstrSql = apstrSql & "      THEN '0' ELSE REPLACE(納品日,'/','') END + "
		apstrSql = apstrSql & " CASE WHEN REPLACE(ISNULL(ﾋﾟｯｷﾝｸﾞ日,''),'/','')='' "
		apstrSql = apstrSql & "      THEN '0' ELSE REPLACE(ﾋﾟｯｷﾝｸﾞ日,'/','') END + "
		apstrSql = apstrSql & " RIGHT('0000000000' + CONVERT(VARCHAR,管理番号), 10) AS 改ヘッダーキー"
	case 10		'管理番号
		apstrSql = apstrSql & ",RIGHT('0000000000' + CONVERT(VARCHAR,管理番号), 10) AS 改ページキー"
		apstrSql = apstrSql & ",CASE WHEN REPLACE(ISNULL(納品日,''),'/','')='' "
		apstrSql = apstrSql & "      THEN '0' ELSE REPLACE(納品日,'/','') END + "
		apstrSql = apstrSql & " CASE WHEN REPLACE(ISNULL(ﾋﾟｯｷﾝｸﾞ日,''),'/','')='' "
		apstrSql = apstrSql & "      THEN '0' ELSE REPLACE(ﾋﾟｯｷﾝｸﾞ日,'/','') END + "
		apstrSql = apstrSql & " RIGHT('0000' + CONVERT(VARCHAR,科目CD), 4) AS 改ヘッダーキー"
	case 100	'納品日
		apstrSql = apstrSql & ",CASE WHEN REPLACE(ISNULL(納品日,''),'/','')='' "
		apstrSql = apstrSql & "      THEN '0' ELSE REPLACE(納品日,'/','') END AS 改ページキー"
		apstrSql = apstrSql & ",CASE WHEN REPLACE(ISNULL(ﾋﾟｯｷﾝｸﾞ日,''),'/','')='' "
		apstrSql = apstrSql & "      THEN '0' ELSE REPLACE(ﾋﾟｯｷﾝｸﾞ日,'/','') END + "
		apstrSql = apstrSql & " RIGHT('0000' + CONVERT(VARCHAR,科目CD), 4) + "
		apstrSql = apstrSql & " RIGHT('0000000000' + CONVERT(VARCHAR,管理番号), 10) AS 改ヘッダーキー"
	case 11		'科目コード・管理番号
		apstrSql = apstrSql & ",RIGHT('0000' + CONVERT(VARCHAR,科目CD), 4) + RIGHT('0000000000' + CONVERT(VARCHAR,管理番号), 10) AS 改ページキー"
		apstrSql = apstrSql & ",CASE WHEN REPLACE(ISNULL(納品日,''),'/','')='' "
		apstrSql = apstrSql & "      THEN '0' ELSE REPLACE(納品日,'/','') END + "
		apstrSql = apstrSql & " CASE WHEN REPLACE(ISNULL(ﾋﾟｯｷﾝｸﾞ日,''),'/','')='' "
		apstrSql = apstrSql & "      THEN '0' ELSE REPLACE(ﾋﾟｯｷﾝｸﾞ日,'/','') END AS 改ヘッダーキー"
	case 101	'科目コード・納品日
		apstrSql = apstrSql & ",CASE WHEN REPLACE(ISNULL(納品日,''),'/','')='' "
		apstrSql = apstrSql & "      THEN '0' ELSE REPLACE(納品日,'/','') END + "
		apstrSql = apstrSql & " RIGHT('0000' + CONVERT(VARCHAR,科目CD), 4) AS 改ページキー"
		apstrSql = apstrSql & ",CASE WHEN REPLACE(ISNULL(ﾋﾟｯｷﾝｸﾞ日,''),'/','')='' "
		apstrSql = apstrSql & "      THEN '0' ELSE REPLACE(ﾋﾟｯｷﾝｸﾞ日,'/','') END + "
		apstrSql = apstrSql & " RIGHT('0000000000' + CONVERT(VARCHAR,管理番号), 10) AS 改ヘッダーキー"
	case 110	'管理番号・納品日
		apstrSql = apstrSql & ",CASE WHEN REPLACE(ISNULL(納品日,''),'/','')='' "
		apstrSql = apstrSql & "      THEN '0' ELSE REPLACE(納品日,'/','') END + "
		apstrSql = apstrSql & " RIGHT('0000000000' + CONVERT(VARCHAR,管理番号), 10) AS 改ページキー"
		apstrSql = apstrSql & ",CASE WHEN REPLACE(ISNULL(ﾋﾟｯｷﾝｸﾞ日,''),'/','')='' "
		apstrSql = apstrSql & "      THEN '0' ELSE REPLACE(ﾋﾟｯｷﾝｸﾞ日,'/','') END + "
		apstrSql = apstrSql & " RIGHT('0000' + CONVERT(VARCHAR,科目CD), 4) AS 改ヘッダーキー"
	case 111	'科目コード・管理番号・納品日
		apstrSql = apstrSql & ",CASE WHEN REPLACE(ISNULL(納品日,''),'/','')='' "
		apstrSql = apstrSql & "      THEN '0' ELSE REPLACE(納品日,'/','') END + "
		apstrSql = apstrSql & " RIGHT('0000' + CONVERT(VARCHAR,科目CD), 4) + RIGHT('0000000000' + CONVERT(VARCHAR,管理番号), 10) AS 改ページキー"
		apstrSql = apstrSql & ",CASE WHEN REPLACE(ISNULL(ﾋﾟｯｷﾝｸﾞ日,''),'/','')='' "
		apstrSql = apstrSql & "      THEN '0' ELSE REPLACE(ﾋﾟｯｷﾝｸﾞ日,'/','') END AS 改ヘッダーキー"
	case else	'指定なし
		apstrSql = apstrSql & ",'0' AS 改ページキー"
		apstrSql = apstrSql & ",CASE WHEN REPLACE(ISNULL(納品日,''),'/','')='' "
		apstrSql = apstrSql & "      THEN '0' ELSE REPLACE(納品日,'/','') END + "
		apstrSql = apstrSql & " CASE WHEN REPLACE(ISNULL(ﾋﾟｯｷﾝｸﾞ日,''),'/','')='' "
		apstrSql = apstrSql & "      THEN '0' ELSE REPLACE(ﾋﾟｯｷﾝｸﾞ日,'/','') END + "
		apstrSql = apstrSql & " RIGHT('0000' + CONVERT(VARCHAR,科目CD), 4) + "
		apstrSql = apstrSql & " RIGHT('0000000000' + CONVERT(VARCHAR,管理番号), 10) AS 改ヘッダーキー"
	END select
	apstrSql = apstrSql & " FROM SVH_配送部門用ﾋﾟｯｷﾝｸﾞﾘｽﾄ"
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

	'帳票データの存在チェック
	Select Case csIsReportDataExist(apstrSql, false)
		Case SQL_NG
			'SQLエラー
			Call csOutputLogTxt(err.number, "asOpenRpt(crw.asp):" & err.Description & "【SQL】" & apstrSql, "Error","ghr240")
			call asErrorHTML(1)
			exit sub
		Case SQL_DATA_NONE
			'データ無し
			call asErrorHTML(0)
			exit sub
	End Select

'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "ghr240.xml"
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
	'帳票表示HTMLの生成
	If bRunSuccess Then
		Call SendActiveXHTML_PDF(False, "parent.fraCommand.afPreview();")
	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()
	
	afReportHTML = True
	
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

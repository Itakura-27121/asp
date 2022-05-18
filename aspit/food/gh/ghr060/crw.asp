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
'*  更新履歴　　　: 2001/03/13 Ver 001 版数を001とする  by 田中
'*  　　　　		 : 2005/02/28 Ver 002 配送センター対応・AR2化  by toho大森
'*  　　　　		 : 2005/05/24 Ver 003 レスポンスアップ対応  by toho大森
'*                 　: 2008/07/30 Rev 8.7.30 数量⇒発注した数量を表示するよう修正 by M.Iiduka
'*                   : 2010/03/25 Rev 10.3.25 閉店店舗非表示対応、帳票SVF化対応 by 田中
'*                   : 2012/10/16 Rev 12.10.16 出力区分「食材別(店舗明細無)追加、CSVDL機能追加 by 酒匂
'*                   : Rev 22.5.11 【保守対応】V2A9-374_卸在庫の画面遷移について(help-7811)  by 川上
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
<title>本部受注照会</title>
</head>
<script language="javascript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

function ajPrevOn(){
	parent.fraCommand.preview.removeAttribute("disabled");
	parent.fraCommand.preview.src="../images/preview.gif";
	parent.fraCommand.download.removeAttribute("disabled");
	parent.fraCommand.download.src="../images/download.gif";}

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
	Dim agintShiteibi			'日付指定 【出荷予定日：0  受注日：1  納品日：2】
	Dim agintKubun				'出力区分 【店舗別：0  食材別：1】
	Dim agintPage				'改ページ区分 【配送部門毎：0  配送部門毎店舗毎：1】
	
	Dim aglngTotalData			'検索データ総数
	Dim agstrTblData()			'検索データ
	Dim agstrResultFlg			'検索結果フラグ
	Dim apDownLoadFlg           '0:帳票出力 1:ダウンロード　
		
	
	'メイン
	call asMain
	
Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'帳票作成処理開始ﾒｯｾｰｼﾞ制御関数
	'call csClrRPTSTATUS()
	'帳票作成処理開始ﾒｯｾｰｼﾞ表示
	'call csSetRPTSTATUS()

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
'*  更新履歴　: 2001/03/13 Ver 001 版数を001とする  by 田中
'*  　　　　　: 2005/02/28 Ver 002 配送センター対応・AR2化  by toho大森
'*  　　　　　: 2005/05/24 Ver 003 レスポンスアップ対応  by toho大森
'*            : 2012/10/16 Rev 12.10.16 出力区分「食材別(店舗明細無)追加、CSVDL機能追加 by 酒匂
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
	
'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next

	'******引継データセット******
	'SESSIONID
	agstrSessionID = session.SessionID
	
	'システム日付	
	agstrSystemDate = cfSetDatetime()

	'データベース接続
	call cfConnectDatabase

	'0:帳票出力 1:ダウンロード　
	apDownLoadFlg= cstr(Request("hidDownLoadFlg"))

	If apDownLoadFlg = "0" Then
		'☆☆☆　Satus表示　☆☆☆☆
		apcntStatus=20
		call csSetPGSTATUS_H()
		'☆☆☆　Satus表示　☆☆☆☆
	End If

	'操作監視履歴(検索開始)
	if PG_KANSHI="ON" then
		call cfSrchWriteLog(false,agstrSystemDate)
	end if
		
	'引継企業CD
	aglngKigyoCd = Request("hidKigyoCd")
	
	'引継指定日
	agstrShitei = cfFormatDate(Request("Shitei_Year"),Request("Shitei_Month"),Request("Shitei_Day"))					
	
	'日付指定 【出荷予定日：0  受注日：1  納品日：2】
	agintShiteibi = Request("radDay")
	
	'出力区分 【店舗別：0  食材別：1　食材別(店舗明細無)：2】
	agintKubun = Request("radKubun")

	'改ページ区分 【配送部門毎：0  配送部門毎店舗毎：1】
	agintPage = Request("radPage")

	'選択地区データ
'	apstrTikuData = Replace(Request("hidSelectData"),",","")
'	apstrTikuData = Replace(apstrTikuData," ","")
	
	'選択地区データ件数
	apintDataCnt = Request("hidDataCnt")
	
	'選択地区CD
'	apstrTikuCd=""
'	apintStart=1
		
'	for apintIndex=1 to apintDataCnt
'		if (apstrTikuCd="") then
'			apstrTikuCd = Mid(apstrTikuData,apintStart,4)
'		else
'			apstrTikuCd = apstrTikuCd & "," & Mid(apstrTikuData,apintStart,4)
'		end if
'		apintStart = apintStart + 4
'	next

	apstrTikuCd = Request("selTikuList")

	'選択店舗データ
'	apstrTenpoData = Replace(Request("hidTenpoSelectData"),",","")
'	apstrTenpoData = Replace(apstrTenpoData," ","")
	
	'選択店舗データ件数
	apintTenpoDataCnt = Request("hidTenpoDataCnt")
	
	'選択店舗CD
'	apstrTenpoCd=""
'	apintStart=1
		
'	for apintIndex=1 to apintTenpoDataCnt
'		if (apstrTenpoCd="") then
'			apstrTenpoCd = Mid(apstrTenpoData,apintStart,4)
'		else
'			apstrTenpoCd = apstrTenpoCd & "," & Mid(apstrTenpoData,apintStart,4)
'		end if
'		apintStart = apintStart + 4
'	next
	
	Dim xTenpoAll
	'企業選択なしの場合、実績のある閉店店舗を出力する
	if instr(request("selTenpoList"),"NOSELECT")>0 then
		If Not cfGetTenpoCSV(aglngKigyoCd, Session("LogonId"), "", Right(Session("PROCID"),1), xTenpoAll, True, True, "", False) Then
			'エラー
			call asErrorHTML(1)
			Call csOutputLogTxt(err.number, "asOpenRpt(crw.asp):店舗CSV取得ｴﾗｰ(" & err.Description & ")", "Error","ghr060")
			Exit sub
		end if
		apstrTenpoCd = CStr(Replace(xTenpoAll, "'", ""))
	else
		apstrTenpoCd = Request("selTenpoList")
	end if

	'配送部門店舗CD
	apstrHaisoCd = Request("selHaisoList")

	'科目CD
	apstrKamokuCd = Request("selKamokuList")

'◆下のINSERT処理にて存在チェックを行っているので削除◆
'	'******該当データチェック******		
'	'G_入荷予定F・M_店舗存在チェック
'	apstrSql ="SELECT G_入荷予定F.企業CD FROM G_入荷予定F"
'	apstrSql = apstrSql & " INNER JOIN M_店舗"
'	apstrSql = apstrSql & " ON G_入荷予定F.企業CD=M_店舗.企業CD AND G_入荷予定F.店舗CD=M_店舗.店舗CD"
'    apstrSql = apstrSql & " WHERE G_入荷予定F.企業CD=" & aglngKigyoCd & " "
'	if apstrHaisoCd <> "NOSELECT" then
'		apstrSql = apstrSql & " AND G_入荷予定F.配送部門CD=" & apstrHaisoCd & " "
'	else
'		apstrSql = apstrSql & " AND G_入荷予定F.配送部門CD<>0 "
'	end if
'	select case	agintShiteibi
'	case 0		'出荷予定日選択の場合
'        apstrSql = apstrSql & " AND G_入荷予定F.出荷予定日='" & agstrShitei & "'"
'	case 1		'受注日選択の場合
'        apstrSql = apstrSql & " AND G_入荷予定F.受注日='" & agstrShitei & "'"
'	case 2		'納品日選択の場合
'        apstrSql = apstrSql & " AND G_入荷予定F.納品日='" & agstrShitei & "'"
'	end select
'	if apstrTikuCd <> "NOSELECT" then
'		apstrSql = apstrSql & " AND M_店舗.地区CD IN (" & apstrTikuCd & ")"
'	end if
'	if apstrTenpoCd <> "NOSELECT" then
'		apstrSql = apstrSql & " AND M_店舗.店舗CD IN (" & apstrTenpoCd & ")"
'	end if
'	'科目追加
'	if apstrKamokuCd <> "NOSELECT" then
'		apstrSql = apstrSql & " AND G_入荷予定F.科目CD IN (" & apstrKamokuCd & ")"
'	end if
'
'	'検索データの取得
'	agstrResultFlg = cfMkArraySearchData(apstrSql,aglngTotalData,agstrTblData,false)
'	select case agstrResultFlg
'	case SQL_DATA_NONE,SQL_DATA_DEL
'	'データ無し処理
'		call asErrorHTML(0)
'		exit sub
'	case SQL_NG
'	'エラー
'		call asErrorHTML(1)
'		exit sub
'	end select	

	
	If apDownLoadFlg = "0" Then
		'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
		'☆☆☆　Satus表示　☆☆☆☆
	End If
	
	'******ワークテーブルの作成******
'	'データベース接続
'	call cfConnectDatabase
	
'    'ｵﾌﾞｼﾞｪｸﾄ生成
'    Set apobjCommand = CreateObject("ADODB.Command")
'
'    'WH_本部受注照会作成
'    With apobjCommand
'        'ｺﾈｸﾄ
'        Set .ActiveConnection = objConn
'        'TimeOut時間の設定
'        .CommandTimeout = SQL_TIMEOUT
'        'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
'        .CommandType = 4
'        'ｽﾄｱﾄﾞ名設定
'        .CommandText = "PH_本部受注照会"
'        'ﾊﾟﾗﾒｰﾀ設定
'        .Parameters.Append .CreateParameter("Return_Value", 3, 4)                       '結果戻り値
'        .Parameters.Append .CreateParameter("SessionID", 200, 1, 20, agstrSessionID)    'SESSIONID
'        .Parameters.Append .CreateParameter("SystemDate", 200, 1, 19, agstrSystemDate)  'システム日付
'        .Parameters.Append .CreateParameter("KigyoCd", 3, 1, , aglngKigyoCd)            '企業CD
'        .Parameters.Append .CreateParameter("SelectDay", 3, 1, , agintShiteibi)         '日付指定 【発注日：0  納品日：1】
'        .Parameters.Append .CreateParameter("SelectKubun", 3, 1, , agintKubun)          '出力区分 【店舗：0  配送部門：1】
'        .Parameters.Append .CreateParameter("Shitei", 200, 1, 10, agstrShitei)          '指定日
'        .Parameters.Append .CreateParameter("SelectData", 200, 1, 5000, apstrTikuData)  '選択地区データ
'        .Parameters.Append .CreateParameter("DataCnt", 3, 1, , apintDataCnt)            '選択地区データ件数
'
'        '実行
'        .Execute
'
'    End With
'
'    '戻り値により画面表示
'    If apobjCommand.Parameters("Return_Value").Value <> 0 Then
'        Select Case apobjCommand.Parameters("Return_Value").Value
'        Case 100
'        '該当データ無し
'            Call asErrorHTML(0)
'            Exit Sub
'        Case Else
'        'その他のDBエラー
'            Call asErrorHTML(1)
'            Exit Sub
'        End Select
'    End If
'
'    'ｵﾌﾞｼﾞｪｸﾄ解放
'    Set apobjCommand = Nothing
'

	'トランザクション開始
	objConn.begintrans

'	'ループカウンタ・開始文字位置にデータセット
'	intIdx = 1
'	intStart = 1
'
'	'ループカウンタ <= データ件数の間繰り返す
'	do WHILE intIdx <= clng(apintDataCnt)
'		'地区CDを抽出する
'		intTikuCd = 0
'		intTikuCd = mid(apstrTikuData,intStart,4)
		
		'指定日のデータをセット
		Shitei_Day = DATEPART("yyyy",agstrShitei) & "/" & _
					 RIGHT("00" & DATEPART("m",agstrShitei),2) & "/" & _
					 RIGHT("00" & DATEPART("d",agstrShitei),2)

'◆下のINSERT処理にて存在チェックを行っているので削除◆
'		'☆☆G_入荷予定F・M_店舗・M_店舗_配送・M_部門・VM_企業店舗食材・M_単位存在チェック☆☆
'		xSQL = "SELECT G_入荷予定F.企業CD FROM G_入荷予定F "
'		xSQL = xSQL & "INNER JOIN M_店舗 "
'		xSQL = xSQL & "  ON G_入荷予定F.企業CD = M_店舗.企業CD AND G_入荷予定F.店舗CD = M_店舗.店舗CD "
'		xSQL = xSQL & "INNER JOIN M_店舗 M_店舗_配送 "
'		xSQL = xSQL & "  ON G_入荷予定F.企業CD = M_店舗_配送.企業CD AND G_入荷予定F.配送部門CD = M_店舗_配送.店舗CD "
'		xSQL = xSQL & "LEFT JOIN M_部門 "
'		xSQL = xSQL & "  ON G_入荷予定F.企業CD = M_部門.企業CD AND G_入荷予定F.店舗CD = M_部門.店舗CD "
'		xSQL = xSQL & "  AND G_入荷予定F.部門CD = M_部門.部門CD "
'		'科目追加
'		xSQL = xSQL & "INNER JOIN M_科目 "
'		xSQL = xSQL & "  ON G_入荷予定F.企業CD = M_店舗.企業CD AND G_入荷予定F.科目CD = M_科目.科目CD "
'		xSQL = xSQL & "INNER JOIN VM_企業店舗食材 "
'		xSQL = xSQL & "  ON G_入荷予定F.企業CD = VM_企業店舗食材.企業CD AND G_入荷予定F.店舗CD = VM_企業店舗食材.店舗CD "
'		xSQL = xSQL & "  AND G_入荷予定F.企業食材CD = VM_企業店舗食材.企業食材CD "
'		xSQL = xSQL & "INNER JOIN M_単位 "
'		xSQL = xSQL & "  ON VM_企業店舗食材.本部発注単位 = M_単位.単位CD "
'		xSQL = xSQL & "WHERE G_入荷予定F.企業CD =" & aglngKigyoCd & " "
'		if apstrHaisoCd <> "NOSELECT" then
'			xSQL = xSQL & "AND   G_入荷予定F.配送部門CD=" & apstrHaisoCd & " "
'		else
'			xSQL = xSQL & "AND   G_入荷予定F.配送部門CD <> 0 "
'		end if
'		if apstrTikuCd <> "NOSELECT" then
''			xSQL = xSQL & "AND   M_店舗.地区CD =" & intTikuCd & " "
'			xSQL = xSQL & "AND   M_店舗.地区CD IN (" & apstrTikuCd & ") "
'		end if
'		if apstrTenpoCd <> "NOSELECT" then
'			xSQL = xSQL & "AND   M_店舗.店舗CD IN (" & apstrTenpoCd & ")"
'		end if
'		'科目追加
'		if apstrKamokuCd <> "NOSELECT" then
'			xSQL = xSQL & "AND   M_科目.科目CD IN (" & apstrKamokuCd & ")"
'		end if
'		xSQL = xSQL & "AND  (CASE " & agintShiteibi & " "
'		xSQL = xSQL & "      WHEN 0 THEN G_入荷予定F.出荷予定日 "
'		xSQL = xSQL & "      WHEN 1 THEN G_入荷予定F.受注日 "
'		xSQL = xSQL & "      ELSE G_入荷予定F.納品日 END) = '" & Shitei_Day & "'"
'
'		'検索データの取得
'		agstrResultFlg = cfMkArraySearchData(xSQL,aglngChkData,agstrChkData,false)
'		select case agstrResultFlg
'		case SQL_DATA_NONE,SQL_DATA_DEL
'			intChkCd = 0
'		case SQL_NG
'		'エラー
'			objConn.rollbacktrans	'ロールバック
'			call asErrorHTML(1)
'			exit sub
'		case else
'			intChkCd = 1
'		end select	

	If apDownLoadFlg = "0" Then
		'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
		'☆☆☆　Satus表示　☆☆☆☆
	End If
	
'		'-------------------------------------------------------------------
'		'				★★WH_本部受注照会にデータ追加★★
'		'→データが存在しない場合は次のIF文を通らず、ループカウンタ・開始文字位置を加算する
'		'-------------------------------------------------------------------
'		IF intChkCd <> 0 then
			xSQL = "INSERT INTO SVH_本部受注照会 ( "
			xSQL = xSQL & "SESSIONID,作成日時,企業CD, "
			xSQL = xSQL & "発注日,受注日, "
			xSQL = xSQL & "店舗CD,店舗名, "
			xSQL = xSQL & "部門CD,部門名称, "
			xSQL = xSQL & "配送部門CD,配送部門名, "
			xSQL = xSQL & "納品日,出荷予定日, "
			xSQL = xSQL & "食材CD,食材名,規格, "
			xSQL = xSQL & "入数,数量,単位, "
			'指定日付・日付区分・出力区分
			xSQL = xSQL & "指定日付,日付区分,出力区分, "
			'科目追加
			xSQL = xSQL & "科目CD,科目名称) "

			xSQL = xSQL & "SELECT '" & agstrSessionID & "','" & agstrSystemDate & "', " & aglngKigyoCd & ", "
			xSQL = xSQL & "G_入荷予定F.発注日, "

			xSQL = xSQL & "CASE " & agintShiteibi & " "
			xSQL = xSQL & "WHEN 1 THEN '" & Shitei_Day & "' ELSE G_入荷予定F.受注日 END, "

			xSQL = xSQL & "G_入荷予定F.店舗CD,M_店舗.店舗名称,G_入荷予定F.部門CD,M_部門.部門名称, "
			xSQL = xSQL & "G_入荷予定F.配送部門CD,M_店舗_配送.店舗名称, "
			xSQL = xSQL & "CASE " & agintShiteibi & " "
			xSQL = xSQL & "WHEN 2 THEN '" & Shitei_Day & "' ELSE G_入荷予定F.納品日 END, "

			xSQL = xSQL & "CASE " & agintShiteibi & " "
			xSQL = xSQL & "WHEN 0 THEN '" & Shitei_Day & "' ELSE G_入荷予定F.出荷予定日 END, "

			xSQL = xSQL & "VM_企業店舗食材.企業食材CD,VM_企業店舗食材.企業食材名称, "
			xSQL = xSQL & "CASE WHEN REPLACE(VM_企業店舗食材.新仕入先開始日,'/','') IS NULL "
			xSQL = xSQL & "          OR REPLACE(VM_企業店舗食材.新仕入先開始日,'/','') > "
			xSQL = xSQL & "          REPLACE(G_入荷予定F.納品日,'/','') "
			xSQL = xSQL & "     THEN VM_企業店舗食材.規格 "
			xSQL = xSQL & "     WHEN REPLACE(VM_企業店舗食材.新仕入先開始日,'/','') IS NULL "
			xSQL = xSQL & "          OR REPLACE(VM_企業店舗食材.新仕入先開始日,'/','') <= "
			xSQL = xSQL & "          REPLACE(G_入荷予定F.納品日,'/','') THEN VM_企業店舗食材.新規格 END, "
			xSQL = xSQL & "VM_企業店舗食材.本部入数,G_入荷予定F.発注ﾛｯﾄ数,M_単位.単位名称, "

			'指定日付・日付区分・出力区分
			xSQL = xSQL & "'" & Left(agstrShitei, 4) & "年" & Mid(agstrShitei, 6, 2) & "月" & Mid(agstrShitei, 9, 2) & "日', "
			xSQL = xSQL & agintShiteibi & ", "
			xSQL = xSQL & agintKubun & ", "
			'科目追加
			xSQL = xSQL & "G_入荷予定F.科目CD,M_科目.科目名称 "

			xSQL = xSQL & "FROM G_入荷予定F "
			xSQL = xSQL & "INNER JOIN M_店舗 "
			xSQL = xSQL & " ON G_入荷予定F.企業CD = M_店舗.企業CD AND G_入荷予定F.店舗CD = M_店舗.店舗CD "
			xSQL = xSQL & "INNER JOIN M_店舗 M_店舗_配送 "
			xSQL = xSQL & " ON G_入荷予定F.企業CD = M_店舗_配送.企業CD AND G_入荷予定F.配送部門CD = M_店舗_配送.店舗CD "
			xSQL = xSQL & "LEFT JOIN M_部門 "
			xSQL = xSQL & " ON G_入荷予定F.企業CD = M_部門.企業CD AND G_入荷予定F.店舗CD = M_部門.店舗CD "
			xSQL = xSQL & " AND G_入荷予定F.部門CD = M_部門.部門CD "
			'科目追加
			xSQL = xSQL & "LEFT JOIN M_科目 "
			xSQL = xSQL & " ON G_入荷予定F.企業CD = M_科目.企業CD AND G_入荷予定F.科目CD = M_科目.科目CD "
			xSQL = xSQL & "INNER JOIN VM_企業店舗食材 "
			xSQL = xSQL & " ON G_入荷予定F.企業CD = VM_企業店舗食材.企業CD AND G_入荷予定F.店舗CD = VM_企業店舗食材.店舗CD "
			xSQL = xSQL & " AND G_入荷予定F.企業食材CD = VM_企業店舗食材.企業食材CD "
			xSQL = xSQL & "INNER JOIN M_単位 "
			xSQL = xSQL & " ON VM_企業店舗食材.本部発注単位 = M_単位.単位CD "
			xSQL = xSQL & "WHERE G_入荷予定F.企業CD =" & aglngKigyoCd & " "
			if apstrHaisoCd <> "NOSELECT" then
				xSQL = xSQL & "AND G_入荷予定F.配送部門CD=" & apstrHaisoCd & " "
			else
				xSQL = xSQL & "AND G_入荷予定F.配送部門CD <> 0 "
			end if
			'if apstrTikuCd <> "NOSELECT" then
			if instr(apstrTikuCd,"NOSELECT")=0 then
'				xSQL = xSQL & "AND M_店舗.地区CD =" & intTikuCd & " "
				xSQL = xSQL & "AND M_店舗.地区CD IN (" & apstrTikuCd & ") "
			end if
			if apstrTenpoCd <> "NOSELECT" then
				xSQL = xSQL & "AND M_店舗.店舗CD IN (" & apstrTenpoCd & ")"
			end if
			'科目追加
			if apstrKamokuCd <> "NOSELECT" then
				xSQL = xSQL & "AND M_科目.科目CD IN (" & apstrKamokuCd & ")"
			end if
			xSQL = xSQL & "AND (CASE " & agintShiteibi & " "
			xSQL = xSQL & "     WHEN 0 THEN G_入荷予定F.出荷予定日 "
			xSQL = xSQL & "     WHEN 1 THEN G_入荷予定F.受注日 "
			xSQL = xSQL & "     ELSE G_入荷予定F.納品日 END) = '" & Shitei_Day & "'"
'			xSQL = xSQL & "ORDER BY "
'			xSQL = xSQL & "CASE " & agintKubun & " WHEN 0 "
'			xSQL = xSQL & "                  THEN G_入荷予定F.店舗CD ELSE G_入荷予定F.配送部門CD END, "
'			xSQL = xSQL & "G_入荷予定F.部門CD, "
'			xSQL = xSQL & "CASE " & agintKubun & " WHEN 0 "
'			xSQL = xSQL & "                  THEN G_入荷予定F.配送部門CD ELSE G_入荷予定F.店舗CD END "

			objConn.execute xSQL,intChkCd
			
			if err <> 0 then
				objConn.rollbacktrans	'ロールバック
				call csOutputLogTxt(err.number, "asOpenRpt(crw.asp):" & err.Description & "【SQL】" & xSQL, "Error","ghr060")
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

'		END IF
'
'		'ループカウンタ・開始文字位置の数を加算する
'		intIdx = intIdx + 1
'		intStart =  intStart + 4
'	loop

	If apDownLoadFlg = "0" Then
		'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
		'☆☆☆　Satus表示　☆☆☆☆
	End If
	
'◆上のINSERT処理にて存在チェックを行っているので削除◆
'	'WH_本部受注照会存在チェック
'	xSQL = "SELECT WH_本部受注照会.企業CD FROM WH_本部受注照会 "
'	xSQL = xSQL & "WHERE WH_本部受注照会.SESSIONID ='" & agstrSessionID & "' "
'	xSQL = xSQL & "AND WH_本部受注照会.作成日時 ='" & agstrSystemDate & "' "
'	xSQL = xSQL & "AND WH_本部受注照会.企業CD =" & aglngKigyoCd & " "
'
'	'検索データの取得
'	agstrResultFlg = cfMkArraySearchData(xSQL,aglngChkData,agstrChkData,false)
'	select case agstrResultFlg
'	case SQL_DATA_NONE,SQL_DATA_DEL,SQL_NG
'	'データなし／エラー
'		objConn.rollbacktrans	'ロールバック
'		call asErrorHTML(0)
'		exit sub
'	end select	

	If apDownLoadFlg = "0" Then
		'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
		'☆☆☆　Satus表示　☆☆☆☆
	End If
	
'◆前週実績の抽出 ⇒ 帳票に出力していないので割愛◆
'	'---------------------------
'	'WH_本部受注照会のデータを取得
'	'---------------------------
'	select case	agintShiteibi
'	case 0		'出荷予定日選択の場合
'		xSQL = "SELECT WH_本部受注照会.出荷予定日 "
'	case 1		'受注日選択の場合
'		xSQL = "SELECT WH_本部受注照会.受注日 "
'	case 2		'納品日選択の場合
'		xSQL = "SELECT WH_本部受注照会.納品日 "
'	end select
'	'科目追加
'	if apstrKamokuCd <> "NOSELECT" then
'		xSQL = xSQL & ",0 AS 科目出力 "
'	else
'		xSQL = xSQL & ",1 AS 科目出力 "
'	end if
'	xSQL = xSQL & "FROM WH_本部受注照会 "
'	xSQL = xSQL & "WHERE WH_本部受注照会.SESSIONID ='" & agstrSessionID & "' "
'	xSQL = xSQL & "AND WH_本部受注照会.作成日時 ='" & agstrSystemDate & "' "
'	xSQL = xSQL & "AND WH_本部受注照会.企業CD =" & aglngKigyoCd & " "
'
'	'検索データの取得
'	agstrResultFlg = cfMkArraySearchData(xSQL,aglngJuchuData,agstrJuchuData,false)
'	select case agstrResultFlg
'	case SQL_DATA_NONE,SQL_DATA_DEL
'		intChkCd = 0
'	case SQL_NG
'	'エラー
'		objConn.rollbacktrans	'ロールバック
'		call asErrorHTML(1)
'		exit sub
'	end select	
'
''☆☆☆　Satus表示　☆☆☆☆
'		call csSetPGSTATUS_Bar(1)
''☆☆☆　Satus表示　☆☆☆☆
'
'	'取得レコード数分繰り返す
'	for i=0 to ubound(agstrJuchuData,2) - 1
'		'1週間前の指定日(出荷予定日／受注日／納品日)のデータをセット
'		strLastNouhin_Day = ""
'		strLastNouhin_Day = DATEADD("d",-7,agstrJuchuData(0,i))
'		strLastNouhin_Day = YEAR(strLastNouhin_Day) & "/" & _
'							RIGHT("00" & MONTH(strLastNouhin_Day),2) & "/" & _
'							RIGHT("00" & DAY(strLastNouhin_Day),2)
'
'		'WH_本部受注照会のデータを更新
'		xSQL = "UPDATE WH_本部受注照会 "
'		xSQL = xSQL & "SET WH_本部受注照会.前週実績=G_入荷予定F.発注ﾛｯﾄ数 "
'		xSQL = xSQL & "FROM G_入荷予定F "
'		xSQL = xSQL & "WHERE WH_本部受注照会.SESSIONID ='" & agstrSessionID & "' "
'		xSQL = xSQL & "AND	WH_本部受注照会.作成日時 ='" & agstrSystemDate & "' "
'		xSQL = xSQL & "AND	G_入荷予定F.企業CD =" & aglngKigyoCd & " "
'		select case	agintShiteibi
'		case 0		'出荷予定日選択の場合
'			xSQL = xSQL & "AND	G_入荷予定F.出荷予定日 ='" & strLastNouhin_Day & "' "
'		case 1		'受注日選択の場合
'			xSQL = xSQL & "AND	G_入荷予定F.受注日 ='" & strLastNouhin_Day & "' "
'		case 2		'納品日選択の場合
'			xSQL = xSQL & "AND	G_入荷予定F.納品日 ='" & strLastNouhin_Day & "' "
'		end select
'		xSQL = xSQL & "AND	WH_本部受注照会.企業CD = G_入荷予定F.企業CD "
'		xSQL = xSQL & "AND	WH_本部受注照会.店舗CD = G_入荷予定F.店舗CD "
'		xSQL = xSQL & "AND	WH_本部受注照会.配送部門CD = G_入荷予定F.配送部門CD "
'		'科目追加
'		xSQL = xSQL & "AND	WH_本部受注照会.科目CD = G_入荷予定F.科目CD "
'		xSQL = xSQL & "AND	WH_本部受注照会.食材CD = G_入荷予定F.企業食材CD "
'
'		objConn.execute xSQL
'		if err <> 0 then
'			objConn.rollbacktrans	'ロールバック
'			call asErrorHTML(1)
'			exit sub
'		end if
'	next

	If apDownLoadFlg = "0" Then
		'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
		'☆☆☆　Satus表示　☆☆☆☆
	End If
	
	'コミット
	objConn.committrans
	
	If apDownLoadFlg = "1" Then
		'ダウンロード
		Call afDownload
	Else
		'帳票出力

		Dim xobjSvf					'帳票エンジン
			
		SELECT CASE agintKubun 
		CASE 0						'店舗別
			
			xSql = " SELECT *,"
			xSql = xSql & " CASE WHEN 規格 IS NULL OR 規格 = '' "
			xSql = xSql & "      THEN 食材名 ELSE 食材名+'【'+規格+'】' END AS 食規,"
			if agintPage = 0 then '【配送部門毎：0  配送部門毎店舗毎：1】
				xSql = xSql & " RIGHT('0000' + CONVERT(Varchar,配送部門CD), 4) AS 改ページキー"
			else
				xSql = xSql & " RIGHT('0000' + CONVERT(Varchar,配送部門CD), 4) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4) AS 改ページキー"
			end if
			xSql = xSql & " FROM SVH_本部受注照会"
			xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "' AND"
			xSql = xSql & " 作成日時='" & agstrSystemDate & "'"
			xSql = xSql & " ORDER BY 配送部門CD,店舗CD,部門CD,科目CD,納品日,食材CD"
			
		CASE 1						'食材別
		
			xSql = " SELECT *,"
			xSql = xSql & " CASE WHEN 規格 IS NULL OR 規格 = '' "
			xSql = xSql & "      THEN 食材名 ELSE 食材名+'【'+規格+'】' END AS 食規,"
			if agintPage = 0 then '【配送部門毎：0  配送部門毎店舗毎：1】
				xSql = xSql & " RIGHT('0000' + CONVERT(Varchar,配送部門CD), 4) AS 改ページキー"
			else
				xSql = xSql & " RIGHT('0000' + CONVERT(Varchar,配送部門CD), 4) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4) AS 改ページキー"
			end if
			xSql = xSql & " FROM SVH_本部受注照会"
			xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "' AND"
			xSql = xSql & " 作成日時='" & agstrSystemDate & "'"
			xSql = xSql & " ORDER BY 配送部門CD,科目CD,食材CD,納品日,店舗CD,部門CD"
		
		CASE 2						'食材別(店舗明細無)

			xSql = " SELECT 指定日付,日付区分,配送部門CD,配送部門名,納品日,食材CD,食材名,規格,入数,Sum(数量) as 数量,単位,"
			xSql = xSql & " CASE WHEN 規格 IS NULL OR 規格 = '' "
			xSql = xSql & "      THEN 食材名 ELSE 食材名+'【'+規格+'】' END AS 食規,"
			xSql = xSql & " RIGHT('0000' + CONVERT(Varchar,配送部門CD), 4) AS 改ページキー"
			xSql = xSql & " FROM SVH_本部受注照会"
			xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "' AND"
			xSql = xSql & " 作成日時='" & agstrSystemDate & "'"
			xSql = xSql & " GROUP BY 指定日付,日付区分,配送部門CD,配送部門名,納品日,食材CD,食材名,規格,入数,単位"
			xSql = xSql & " ORDER BY 配送部門CD,納品日,食材CD"
			
		END SELECT

		'SVF作成
		'★★★★ここから★★★★★
		Set xobjSvf = New SvfAccessor

		'レイアウトファイル名
	'	if agintKubun = 0 then
	'		xobjSvf.pLayoutFileName = "ghr060_1.xml"
	'	ELSE 
	'		xobjSvf.pLayoutFileName = "ghr060_2.xml"
	'	END IF
		
		Select Case agintKubun
		Case 0 
			xobjSvf.pLayoutFileName = "ghr060_1.xml"
		Case 1 
			xobjSvf.pLayoutFileName = "ghr060_2.xml"
		Case 2 
			xobjSvf.pLayoutFileName = "ghr060_3.xml"
		End Select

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
			Call cfSrchWriteEndLog(True, agstrSystemDate)
		End If
		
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
		
		'★★★★ここまで★★★★★
		
	End If		

	
    'データベース接続解除
	call cfCloseDatabase
	
end sub
%>	


<%
Function afDownload()
'************************************************************************
'*  関数名　　	: Function afDownload() 
'*  機能概要　	: CSVダウンロード
'*  引数　　　	: 無し
'*  戻り値　　	: true : 成功  false : 失敗
'*  備考　　　	:
'*  更新履歴　	: 2012/10/16 Rev 12.10.16 新規作成（出力区分「食材別(店舗明細無)追加、CSVDL機能追加） by 酒匂
'************************************************************************
	Dim xSql
	Dim xintTempCnt
	Dim xDataTbl()
	Dim xDownNm
	Dim xHeader
	Dim xstrCsv    
	Dim xIdx_c
	Dim xIdx_r
	Dim xShiteibi
	
On Error Resume Next

	afDownload = false
	
	Select Case agintShiteibi
	Case 0 
		xShiteibi = "出荷予定日"
	Case 1 
		xShiteibi = "受注日"
	Case 2 
		xShiteibi = "納品日"
	End Select
	
	Select Case agintKubun
	Case 0
		'店舗別
		
		xHeader = xShiteibi & ",配送部門CD,配送部門名称,店舗CD,店舗名称,部門CD,部門名称,科目CD,科目名称,納品日,食材CD,食材名称,規格,入数,数量,発注単位"
			
		xSql = " SELECT " & xShiteibi & ",配送部門CD,配送部門名,店舗CD,店舗名,部門CD,部門名称,科目CD,科目名称,納品日 as 納品日2,食材CD,食材名,規格,入数,数量,単位"
		xSql = xSql & " FROM SVH_本部受注照会"
		xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "' AND"
		xSql = xSql & " 作成日時='" & agstrSystemDate & "'"
		xSql = xSql & " ORDER BY 配送部門CD,店舗CD,部門CD,科目CD,納品日,食材CD"
		
	Case 1 
		'食材別
		
		xHeader = xShiteibi & ",配送部門CD,配送部門名称,科目CD,科目名称,食材CD,食材名称,規格,入数,数量,発注単位,納品日,店舗CD,店舗名称,部門CD,部門名称"
		
		xSql = " SELECT " & xShiteibi & ",配送部門CD,配送部門名,科目CD,科目名称,食材CD,食材名,規格,入数,数量,単位,納品日 as 納品日2,店舗CD,店舗名,部門CD,部門名称"
		xSql = xSql & " FROM SVH_本部受注照会"
		xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "' AND"
		xSql = xSql & " 作成日時='" & agstrSystemDate & "'"
		xSql = xSql & " ORDER BY 配送部門CD,科目CD,食材CD,納品日,店舗CD,部門CD"
		
	Case 2 
		'食材別(店舗明細無)
		
		xHeader = xShiteibi & ",配送部門CD,配送部門名称,納品日,食材CD,食材名称,規格,入数,数量,発注単位"	
		
		xSql = " SELECT " & xShiteibi & ",配送部門CD,配送部門名,納品日 as 納品日2,食材CD,食材名,規格,入数,Sum(数量),単位"
		xSql = xSql & " FROM SVH_本部受注照会"
		xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "' AND"
		xSql = xSql & " 作成日時='" & agstrSystemDate & "'"
		xSql = xSql & " GROUP BY " & xShiteibi & ",配送部門CD,配送部門名,納品日,食材CD,食材名,規格,入数,単位"
		xSql = xSql & " ORDER BY 配送部門CD,納品日,食材CD"
	
	End Select

	Select Case cfMkArraySearchData(xSql, xintTempCnt, xDataTbl, False)
		Case SQL_NG
		    call csOutputLogTxt(err.number, "afDownload(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","ghr060")
			call asErrorHTML(1)
			Exit Function
		Case SQL_DATA_NONE
			call asErrorHTML(0)
			Exit Function
	End Select	
	

	'操作監視履歴(検索終了)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteEndLog(True, agstrSystemDate)
	End If

	'xDownNm = "honbusyokai"
	xDownNm = "honbuJyucyu"
	
    'ﾀﾞｳﾝﾛｰﾄﾞ
    Response.Expires = 0
    Response.Buffer = true
    Response.Clear
 
	Response.AddHeader "Content-Disposition","filename=" & xDownNm & ".csv"
	Response.AddHeader "Content-Type", "text/csv; charset=iso-8859-1"
	Response.ContentType = "application/x-download"
	
	xstrCsv = ""
	'ﾍｯﾀﾞｰ出力
    xstrCsv = xHeader & VbNewLine
	
	'明細行出力
	xIdx_r = 0
    Do until xIdx_r > ubound(xDataTbl,2)
		for xIdx_c = 0 to ubound(xDataTbl,1) - 1
			xstrCsv = xstrCsv & xDataTbl(xIdx_c,xIdx_r) & ","
        next
        xstrCsv = xstrCsv & xDataTbl(xIdx_c,xIdx_r) & VbNewLine
        xIdx_r = xIdx_r + 1
	    Response.Write xstrCsv
	    Response.flush
		xstrCsv=""
    loop
    
    Response.End

	afDownload = true
	
End Function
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
'*  更新履歴　: 2001/03/13 Ver 001 版数を001とする  by 田中
'*  　　　　　: 2005/02/28 Ver 002 配送センター対応・AR2化  by toho大森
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

	If apDownLoadFlg = "0" Then
	'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_F()
		call csClsPGSTATUS()
	'☆☆☆　Satus表示　☆☆☆☆
	End If
	
	'HTML作成
%>
	<!--<body onload="setTimeout('csClrRPTSTATUS()',3000)">-->
	<body onload="ajPrevOn();">
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
	<td nowrap align="center"><font color="red"><strong><% = apstrMsg %><strong></font>
	<p>
	</td></tr>
	</table>
	</center>
	</body>
	</html>
	
<%
end sub
%>

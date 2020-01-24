<%@ Language=VBScript %>
<% option explicit%>
<%
'************************************************************************
'*  ファイル名　  : crw.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/12/04 Ver 001 版数を001とする     by 不老
'*  　　　　　　　: 2010/04/21 Ver 10.4.21 SVF帳票化対応   by 樋野
'*  　　　　　　　: 2020/01/23 Ver 20.1.23 No.34 店舗価格、本部価格の表示の改修（s-1014)      by 田中(瑞)
'************************************************************************
%>
<%

%>
<script language="javascript">
<!--
	parent.fraCommand.document.imgKensaku.disabled=true;
	parent.fraCommand.document.imgKensaku.src="../images/preview_disable.gif";
//-->
</script>
<%


Response.Buffer = TRUE 

'Dim rptServer
Dim fName
Dim bRunSuccess
'Dim bHeaderAdded
'Dim iWhichRpt
%>

<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Selling_StyleSheet %>">

<script language="javascript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
function ajPrevOn()
{
	parent.fraCommand.document.imgKensaku.disabled=false;
	parent.fraCommand.document.imgKensaku.src="../images/preview.gif";
}

-->
</script>
<%


call main

Sub Main()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/12/04 Ver 001 版数を001とする  by 不老
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'帳票作成処理開始ﾒｯｾｰｼﾞ制御関数
'	call csClrRPTSTATUS()
	'帳票作成処理開始ﾒｯｾｰｼﾞ表示
'	call csSetRPTSTATUS()

	call afOpenRpt

end sub

function afOpenRpt()
'************************************************************************
'*  関数名　　: function afOpenRpt() 
'*  版数　　　: 001
'*  機能概要　: レポート表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/12/09 Ver 001 版数を001とする     by 不老
'*  　　　　　: 2010/04/21 Ver 10.4.21 SVF帳票化対応   by 樋野
'*  　　　　　: 2020/01/23 Ver 20.1.23 No.34 店舗価格、本部価格の表示の改修（s-1014)      by 田中(瑞)
'************************************************************************
Dim xSQL			'SQL 
Dim xobjSvf			'帳票エンジン

DIM xShiireCD		'仕入先コード
Dim xSessionID		'セッションID
Dim xSysDate		'作成日時
Dim xMeisaiFlg		'明細フラグ(0:無し、1:有り)
Dim xKigyoData		'企業データ
Dim xKigyoCnt		'企業件数
Dim xDateF			'対象日FROM
Dim xDateT			'対象日TO
Dim xFromToDate		'対象範囲(ワーク出力用 yyyy年mm月dd日～yyyy年mm月dd日)
Dim xCnt			'件数
Dim apintError					'ｴﾗｰ処理ｺｰﾄﾞ

Dim xKigyoTBL		'企業テーブル
Dim xIdx            'インデックス
Dim xStart          'スタート位置

On Error Resume Next

	'データベース接続
	call cfConnectDatabase


	'☆☆☆☆　Status表示　☆☆☆☆
		call csSetPGSTATUS_H()
		apcntStatus = 20
	'☆☆☆☆　Status表示　☆☆☆☆	


	'条件取得
	xShiireCD   = Request("hidKigyoCd")					'企業CD
	xSessionID  = Request("hidSessionId")				'ｾｯｼｮﾝID
	xSysDate    = cfSetDatetime()						'システム日付取得(yyyy/mm/dd)
	xMeisaiFlg  = Request("selMeisai")					'明細フラグ
	xKigyoData  = replace(Request("selKigyo"),",","")	'企業データ
	xKigyoData  = replace(xKigyoData," ","")
	xKigyoCnt   = Request("hidKigyoCnt")					'企業件数
	xDateF      = Request("TaishoFrom_Year") & "/" & right("00" & Request("TaishoFrom_Month"),2) & "/" & right("00" & Request("TaishoFrom_Day"),2)	'対象日FROM
	xDateT      = Request("TaishoTo_Year")   & "/" & right("00" & Request("TaishoTo_Month"),2)   & "/" & right("00" & Request("TaishoTo_Day"),2)			'対象日TO
	
	xFromToDate = Request("TaishoFrom_Year") & "年" & right("00" & Request("TaishoFrom_Month"),2) & "月" & right("00" & Request("TaishoFrom_Day"),2) & "日 ～ " & _
                  Request("TaishoTo_Year")   & "年" & right("00" & Request("TaishoTo_Month"),2)   & "月" & right("00" & Request("TaishoTo_Day"),2)   & "日"

	'操作監視履歴に開始を記録
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteLog(False, xSysDate)
	End If

	'ワークファイル作成SQL設定
	if left(xKigyoData,8) = "00000000" then
		xKigyoData = "0"
	end if
	IF (xKigyoData="0") THEN
	
		'企業選択なし
		xSQL = "SELECT 企業CD "
		xSQL = xSQL & " FROM S_仕入伝票HF "
		xSQL = xSQL & " WHERE 仕入先CD =" & xShiireCD
		xSQL = xSQL & " AND 精算仕入日 >= '" & xDateF & "'"
		xSQL = xSQL & " AND 精算仕入日 <= '" & xDateT & "'"
	    xSQL = xSQL & " AND 企業CD IN (SELECT M_店舗.企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD <> 0)" 
	ELSE

		'企業選択あり
		xKigyoTBL = ""
		xStart = 1
		for xIdx = 1 to xKigyoCnt	'企業リスト設定
			if xKigyoTBL = "" then
				xKigyoTBL = mid(xKigyoData, xStart, 8)
			else
				xKigyoTBL = xKigyoTBL & "," & mid(xKigyoData, xStart, 8)
			end if
			xStart = xStart + 8
		next
		xSQL = "SELECT 企業CD "
		xSQL = xSQL & " FROM S_仕入伝票HF "
		xSQL = xSQL & " WHERE 仕入先CD =" & xShiireCD
		xSQL = xSQL & " AND 企業CD IN (" & xKigyoTBL & ")"
		xSQL = xSQL & " AND 精算仕入日 >= '" & xDateF & "'"
		xSQL = xSQL & " AND 精算仕入日 <= '" & xDateT & "'"
	    xSQL = xSQL & " AND 企業CD IN (SELECT M_店舗.企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD <> 0)" 
	END IF
	
	'該当データ存在チェック(該当無しの場合、メッセージ表示)
	objRS.Open xSQL, objConn
	if objRS.EOF then
		objRS.close
		call cfCloseDatabase
		call asDataNoneHTML(SQL_DATA_NONE)
		exit function
	else
		objRS.close
	end if		

	'ワークテーブルの作成 
'	xSQL = "EXECUTE PU_請求差額一覧 " & xShiireCD & ",'" & xSessionID & "','" & xSysDate & "'," & xMeisaiFlg & ",'" & xKigyoData & "'," & xKigyoCnt & ",'" & xDateF & "','" & xDateT & "'"
'	objRS.Open xSQL, objConn	

'★★★　ｽﾄｱﾄﾞﾌﾟﾛｼｰｼﾞｬから移行　開始★★★★
	
	'-- 変数定義
	Dim  intIdx        
	Dim  intStart     
	Dim  numKigyoCD  
	
	xSQL = " "

	'-- 明細なしの場合、店舗毎集計登録
	IF  xMeisaiFlg  =  0 THEN
		xSQL = "INSERT INTO SVU_請求差額一覧 "
		xSQL = xSQL & "(SESSIONID,"
		xSQL = xSQL & "作成日時,"
		xSQL = xSQL & "仕入先CD,"
		xSQL = xSQL & "仕入先名,"
		xSQL = xSQL & "企業CD,"
		xSQL = xSQL & "企業名,"
		xSQL = xSQL & "FCｵｰﾅｰCD,"
		xSQL = xSQL & "FCｵｰﾅｰ名,"
		xSQL = xSQL & "店舗CD,"
		xSQL = xSQL & "店舗名,"
		xSQL = xSQL & "売上日,"
		xSQL = xSQL & "出荷日,"
		xSQL = xSQL & "伝票番号,"
		xSQL = xSQL & "企業伝票番号,"
		xSQL = xSQL & "FC売上金額,"
		xSQL = xSQL & "本部売上金額,"
		xSQL = xSQL & "FC消費税,"
		xSQL = xSQL & "本部消費税,"
		xSQL = xSQL & "対象期間) "
		'SELECT
		xSQL = xSQL & "SELECT  '"
		xSQL = xSQL & xSessionID & "','"
		xSQL = xSQL & xSysDate   & "',"
		xSQL = xSQL & "M_仕入先.仕入先CD,"
		xSQL = xSQL & "M_仕入先.仕入先略称,"
		xSQL = xSQL & "S_仕入伝票HF.企業CD," 
		xSQL = xSQL & "M_企業.企業略称," 
		xSQL = xSQL & "M_店舗.FCオーナー企業CD," 
		xSQL = xSQL & "M_FCオーナー企業.企業略称,"
		xSQL = xSQL & "S_仕入伝票HF.店舗CD,"
		xSQL = xSQL & "M_店舗.店舗名称,"
		xSQL = xSQL & "'0000/00/00'," 
		xSQL = xSQL & "'0000/00/00'," 
		xSQL = xSQL & "'0',"
		xSQL = xSQL & "'0',"
		xSQL = xSQL & "CASE WHEN ISNULL(M_企業仕入先.店舗仕入単価設定区分, 0 ) =1 THEN NULL  ELSE SUM(店舗伝票合計金額) END ,"
		xSQL = xSQL & "SUM(伝票合計金額),"
		xSQL = xSQL & "CASE WHEN ISNULL(M_企業仕入先.店舗仕入単価設定区分, 0 ) =1 THEN NULL  ELSE SUM(店舗伝票外税消費税金額)  END,"
		xSQL = xSQL & "SUM(伝票外税消費税金額) ,'" 
		xSQL = xSQL & xFromToDate & "' " 
        xSQL = xSQL & "FROM "
        xSQL = xSQL & "(SELECT 企業CD,店舗CD,仕入先CD,精算仕入日,CASE WHEN 伝票区分 =1 THEN -店舗伝票合計金額 ELSE 店舗伝票合計金額 END 店舗伝票合計金額 "
		xSQL = xSQL & ",CASE WHEN 伝票区分 =1 THEN -伝票合計金額 ELSE 伝票合計金額 END 伝票合計金額 "
		xSQL = xSQL & ",CASE WHEN 伝票区分 =1 THEN -店舗伝票外税消費税金額 ELSE 店舗伝票外税消費税金額 END 店舗伝票外税消費税金額 "
		xSQL = xSQL & ",CASE WHEN 伝票区分 =1 THEN -伝票外税消費税金額 ELSE 伝票外税消費税金額 END 伝票外税消費税金額 FROM S_仕入伝票HF WHERE 伝票区分<>2 AND 支払区分=0 "
		xSQL = xSQL & " UNION ALL SELECT 企業CD,店舗CD,仕入先CD,精算仕入日,0,0,店舗伝票外税消費税金額,伝票外税消費税金額 FROM S_FC仕入調整伝票F) S_仕入伝票HF "
        xSQL = xSQL & " INNER  JOIN  M_店舗   ON  M_店舗.企業CD = S_仕入伝票HF.企業CD  AND  M_店舗.店舗CD  =  S_仕入伝票HF.店舗CD "
        xSQL = xSQL & " INNER  JOIN  M_企業   ON  M_企業.企業CD = S_仕入伝票HF.企業CD " 
        xSQL = xSQL & " INNER  JOIN  M_企業   AS  M_FCｵｰﾅｰ企業  ON  M_FCｵｰﾅｰ企業.企業CD  =  M_店舗.FCｵｰﾅｰ企業CD "
        xSQL = xSQL & " INNER  JOIN  M_仕入先 ON  M_仕入先.仕入先CD = S_仕入伝票HF.仕入先CD "	
        xSQL = xSQL & " LEFT  JOIN  M_企業仕入先 ON  S_仕入伝票HF.企業CD = M_企業仕入先.企業CD AND S_仕入伝票HF.仕入先CD = M_企業仕入先.仕入先CD "
        xSQL = xSQL & " WHERE "
		IF (xKigyoData="0") THEN			'企業選択なし
		ELSE								'企業選択あり
			xSQL = xSQL & " S_仕入伝票HF.企業CD IN (" & xKigyoTBL & ") AND "
		END IF
        xSQL = xSQL & " S_仕入伝票HF.仕入先CD  =  " & xShiireCD  
       	xSQL = xSQL & " AND S_仕入伝票HF.精算仕入日 >= '" & xDateF & "'"
		xSQL = xSQL & " AND S_仕入伝票HF.精算仕入日 <= '" & xDateT & "'"	
		xSQL = xSQL & " GROUP  BY "
		xSQL = xSQL & " M_仕入先.仕入先CD,"
		xSQL = xSQL & " M_仕入先.仕入先略称,"
        xSQL = xSQL & " S_仕入伝票HF.企業CD, "
        xSQL = xSQL & " M_企業.企業略称, "
        xSQL = xSQL & " M_店舗.FCオーナー企業CD, "
        xSQL = xSQL & " M_FCオーナー企業.企業略称, "
        xSQL = xSQL & " S_仕入伝票HF.店舗CD, "
        xSQL = xSQL & " M_店舗.店舗名称 , " 
        xSQL = xSQL & " M_企業仕入先.店舗仕入単価設定区分"



    '-- 明細ありの場合、伝票単位登録
	ELSE
		xSQL = "INSERT INTO SVU_請求差額一覧 "
 		xSQL = xSQL & "(SESSIONID,"
		xSQL = xSQL & "作成日時,"
		xSQL = xSQL & "仕入先CD,"
		xSQL = xSQL & "仕入先名,"
		xSQL = xSQL & "企業CD,"
		xSQL = xSQL & "企業名,"
		xSQL = xSQL & "FCｵｰﾅｰCD,"
		xSQL = xSQL & "FCｵｰﾅｰ名,"
		xSQL = xSQL & "店舗CD,"
		xSQL = xSQL & "店舗名,"
		xSQL = xSQL & "売上日,"
		xSQL = xSQL & "出荷日,"
		xSQL = xSQL & "伝票番号,"
		xSQL = xSQL & "企業伝票番号,"
		xSQL = xSQL & "FC売上金額,"
		xSQL = xSQL & "本部売上金額,"
		xSQL = xSQL & "FC消費税,"
		xSQL = xSQL & "本部消費税,"
		xSQL = xSQL & "対象期間) "
		'SELECT
		xSQL = xSQL & "SELECT  '"
		xSQL = xSQL & xSessionID & "','"
		xSQL = xSQL & xSysDate   & "',"
		xSQL = xSQL & "M_仕入先.仕入先CD,"
		xSQL = xSQL & "M_仕入先.仕入先略称,"
       	xSQL = xSQL & "S_仕入伝票HF.企業CD," 
		xSQL = xSQL & "M_企業.企業略称," 
		xSQL = xSQL & "M_店舗.FCオーナー企業CD," 
		xSQL = xSQL & "M_FCオーナー企業.企業略称,"
		xSQL = xSQL & "S_仕入伝票HF.店舗CD,"
		xSQL = xSQL & "M_店舗.店舗名称,"
		xSQL = xSQL & "精算仕入日,"
		xSQL = xSQL & "isNull(仕入日,'')," 
		xSQL = xSQL & "仕入先伝票番号," 
		xSQL = xSQL & "企業伝票番号," 
		xSQL = xSQL & "CASE WHEN ISNULL(M_企業仕入先.店舗仕入単価設定区分, 0 ) =1 THEN NULL  ELSE 店舗伝票合計金額 END,"
        xSQL = xSQL & "伝票合計金額,"
		xSQL = xSQL & "CASE WHEN ISNULL(M_企業仕入先.店舗仕入単価設定区分, 0 ) =1 THEN NULL  ELSE 店舗伝票外税消費税金額  END,"
        xSQL = xSQL & "伝票外税消費税金額, '"
        xSQL = xSQL & xFromToDate & "' " 
        xSQL = xSQL & "FROM "
        xSQL = xSQL & "(SELECT 企業CD,店舗CD,仕入先CD,精算仕入日,仕入日,"
		xSQL = xSQL & "	CASE WHEN 伝票区分 =1 THEN -店舗伝票合計金額 ELSE 店舗伝票合計金額 END 店舗伝票合計金額,"
		xSQL = xSQL & "	CASE WHEN 伝票区分 =1 THEN -伝票合計金額 ELSE 伝票合計金額 END 伝票合計金額,"
		xSQL = xSQL & "	CASE WHEN 伝票区分 =1 THEN -店舗伝票外税消費税金額 ELSE 店舗伝票外税消費税金額 END 店舗伝票外税消費税金額,"
		xSQL = xSQL & "	CASE WHEN 伝票区分 =1 THEN -伝票外税消費税金額 ELSE 伝票外税消費税金額 END 伝票外税消費税金額,"
		xSQL = xSQL & "	仕入先伝票番号, 企業伝票番号 "
		xSQL = xSQL & " FROM S_仕入伝票HF WHERE 伝票区分 <> 2 AND 支払区分=0 "
		xSQL = xSQL & " UNION ALL SELECT 企業CD,店舗CD,仕入先CD,精算仕入日,'',0,0,店舗伝票外税消費税金額,伝票外税消費税金額,0, 企業伝票番号 FROM S_FC仕入調整伝票F) S_仕入伝票HF "
        xSQL = xSQL & " INNER  JOIN  M_店舗  ON  M_店舗.企業CD = S_仕入伝票HF.企業CD  AND  M_店舗.店舗CD  =  S_仕入伝票HF.店舗CD "
        xSQL = xSQL & " INNER  JOIN  M_企業  ON  M_企業.企業CD = S_仕入伝票HF.企業CD "
        xSQL = xSQL & " INNER  JOIN  M_企業  AS  M_FCｵｰﾅｰ企業  ON  	M_FCｵｰﾅｰ企業.企業CD  =  M_店舗.FCｵｰﾅｰ企業CD "
		xSQL = xSQL & " INNER  JOIN  M_仕入先 ON  M_仕入先.仕入先CD = S_仕入伝票HF.仕入先CD "	    
        xSQL = xSQL & " LEFT  JOIN  M_企業仕入先 ON  S_仕入伝票HF.企業CD = M_企業仕入先.企業CD AND S_仕入伝票HF.仕入先CD = M_企業仕入先.仕入先CD "
        xSQL = xSQL & " WHERE "
		IF (xKigyoData="0") THEN			'企業選択なし
		ELSE								'企業選択あり
			xSQL = xSQL & " S_仕入伝票HF.企業CD IN (" & xKigyoTBL & ") AND "
		END IF
        xSQL = xSQL & " S_仕入伝票HF.仕入先CD  =  " & xShiireCD  
      	xSQL = xSQL & " AND S_仕入伝票HF.精算仕入日 >= '" & xDateF & "'"
		xSQL = xSQL & " AND S_仕入伝票HF.精算仕入日 <= '" & xDateT & "'"	
	END IF
	
'★★★　ｽﾄｱﾄﾞﾌﾟﾛｼｰｼﾞｬから移行　終了★★★★

	objConn.execute xSQL,xCnt
	if err <> 0 then
		call asDataNoneHTML(5)
		call csOutputLogTxt(err.number, "afReportHTML(crw.asp):" & err.Description & "【SQL】" & xSQL, "Error","gur040")
		call cfCloseDatabase
		exit function
	end if		
	
	if xCnt = 0 then
		call asDataNoneHTML(SQL_DATA_NONE)
		exit function
	end if
		
	if xCnt = 0 then
		call asDataNoneHTML(SQL_DATA_NONE)
		exit function
	end if

	'帳票データの存在チェック
	xSQL  =  "SELECT  * "
	xSQL  =  xSQL  & "  , '00000000000' AS 改ページキー"
	xSQL  =  xSQL  &  " FROM  SVU_請求差額一覧 "
	xSQL  =  xSQL  &  " WHERE  SESSIONID = '" & xSessionID & "'  AND  作成日時 = '" & xSysDate & "'"
	xSQL  =  xSQL  &  " ORDER  BY  企業CD, FCオーナーCD,店舗CD, 売上日, 出荷日, 企業伝票番号"	
	Select Case csIsReportDataExist(xSQL, false)
		Case SQL_NG
			'SQLエラー
			call asDataNoneHTML(SQL_NG)
			call csOutputLogTxt(err.number, "afReportHTML(crw.asp):" & err.Description & "【SQL】" & xSQL, "Error","gur040")
			Exit Function
		Case SQL_DATA_NONE
			'データ無し
			call asDataNoneHTML(SQL_DATA_NONE)
			Exit Function
	End Select									

'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
		
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	If xMeisaiFlg = "0" Then
		xobjSvf.pLayoutFileName = "gur040_1.xml"
	Else
		xobjSvf.pLayoutFileName = "gur040_2.xml"
	End If
	'データ抽出SQL
	xobjSvf.pSql = xSQL
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing

	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(True, xSysDate)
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

    'データベース接続解除
	call cfCloseDatabase
	
end function

%>

<%
Sub asDataNoneHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asDataNone_HTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/12/04 Ver 001 版数を001とする  by 不老
'************************************************************************
Dim xstrMsg  'エラーメッセージ

	'HTML作成

%>
<script language="javascript">
<!--
	ajPrevOn();
//-->
</script>
<%

	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
	
	'エラー分別
	Select Case apintError
		Case 10
			xstrMsg = "対象日に相違があるため表示できません。"
		Case SQL_DATA_NONE
			xstrMsg = "検索データはありませんでした"
		Case SQL_NG
			xstrMsg = "データベースエラー(管理者に問い合わせてください)"
		Case SQL_DATA_DEL
			xstrMsg = "ユーザによりデータが削除されています<br>検索をやり直してください"
		Case Else
			xstrMsg = "WKテーブルの作成に失敗しました"
	End Select
	%>
	<body>
	<table width="100%" height="100%">
	<TR align="center" ><TD align=center>
	<strong><font color="red" size=3 ><% = xstrMsg%></font></strong>
	</TD>
	</TR>
	</TABLE>
	</body>
	</html>
	<%
end sub
%>


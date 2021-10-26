<%@ Language=VBScript %>
<% option explicit%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->	
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名  : crw.asp
'*  機能概要    : 帳票出力
'*  備考        : 
'*  更新履歴    : 2009/02/09 Ver 001 版数を001とする  by 土井
'*              : 2009/10/23 Ver 002 出力順・出力対象選択を追加、帳票への備考出力を追加 by 鈴木
'*              : 2010/03/01 Rev 10.3.1 SVF化、[gjr250]追加対応 by M.Iiduka
'*              : 2010/05/13 Rev 10.5.13 gjr250に業者情報の出力選択を追加 by 鈴木
'*              : 2011/09/15 Rev 11.9.15 仕入先ログイン時の金額非表示対応 by y.ikematsu
'*              : Rev 12.5.24 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'*              : Rev 21.10.26 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応 by 吉村
'************************************************************************

Response.Buffer = TRUE 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
%>


<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
<title>納品明細書　プレビュー</title>
<script language="javascript">

<!--
//ブラウザの戻るボタンを無効化
history.forward();

//ｽﾃｰﾀｽｳｨﾝﾄﾞｳ表示
var subWin
function csOpenStatusWin(xSession,xCreDate,xCount,xExeData,xStyle){
	var url
	var option
	var intLeft
	var intTop

	intLeft = (screen.width - 400) / 2;
	intTop = (screen.height - 100) / 2;
	if(intLeft<0) intLeft = 0;
	if(intTop<0) intTop = 0;
	
	url = '../../common/status.asp';
	url = url + '?int_SessionID=' + xSession + '&str_creDate=' + xCreDate + '&int_count=' + xCount + '&str_exe=' + xExeData + '&str_style=' + xStyle;

	option = 'width=400,height=100,left=' + intLeft + ',top=' + intTop + ','
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)

}

//プレビュー実行後のコマンド画面の変更処理(検索データ有り) → コマンドボタン使用可能
function CommandRedrawOK(intHakkoKbn)
{
	window.opener.parent.fraCommand.imgHakko.disabled=false;
	window.opener.parent.fraCommand.imgHakko.src="images/hakko.gif";
	window.opener.parent.fraCommand.imgAllSaihakko.disabled=false;
	window.opener.parent.fraCommand.imgAllSaihakko.src="images/allsaihakko.gif";
	window.opener.parent.fraCommand.imgSaihakko.disabled=false;
	window.opener.parent.fraCommand.imgSaihakko.src="images/saihakko.gif";
	if (intHakkoKbn==null) {
	} else {
		if (intHakkoKbn == 1){
			window.opener.parent.fraMeisai.frmMeisai.btnUp[2].disabled=false;
		}
	}
}

-->
</script>

<%

Dim agstrSessionID		'ｾｯｼｮﾝID
Dim agstrUserID			'ﾕｰｻﾞｰID
Dim agstrDateTime		'作成日時
Dim agstrDateTime2		'作成日時
Dim agstrPrcID          'プログラムID
		
Dim aglngKigyoCd		'ログイン企業
Dim agstrCommand		'VBへの引数
Dim agintPhase	        '出力ﾌﾗｸﾞ(0:ﾜｰｸﾃｰﾌﾞﾙ作成,1:ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ出力,999:ﾃﾞ-ﾀﾍﾞｰｽｴﾗｰ処理)

Dim apstrLblNouhinbiDate	'納品日ラベル
Dim apstrLblUriagebiDate	'売上日ラベル

	call Main
	
    'データベース接続解除
	call cfCloseDatabase

Sub Main()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/02/09 Ver 001 版数を001とする  by 土井
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub

	aglngKigyoCd = Session("wk_ComCD")
	agstrPrcID = Session("PROCID")
	agstrUserID	= Session("LogonID")			'ﾕｰｻﾞｰID
	agintPhase = cint(request("hidPhase"))		'0:ﾜｰｸﾃｰﾌﾞﾙ作成,1:ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ出力,999:ｴﾗｰ処理
	agstrSessionID=request("hidSessionID")
	agstrDateTime=request("hidDateTime")
	
	'☆☆☆　Satus表示　☆☆☆☆
	'call csClsPGSTATUS()	'異常終了時対応
	'☆☆☆　Satus表示　☆☆☆☆

	'選択データを更新
	if Request("hidHakkoKbn") = 1 then
		agstrDateTime2 = cfSetDatetime
		if not cfUpdateSentakuData then
			exit sub
		end if
	else
		agstrDateTime2 = agstrDateTime
	end if

	'レポート表示
	call afOpenRpt
	
end sub
%>

<%
function cfUpdateSentakuData()
'************************************************************************
'*  関数名　　: sub cfUpdateSentakuData() 
'*  版数　　　: 001
'*  機能概要　: 選択データを更新
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/02/09 Ver 001 版数を001とする  by 土井
'*  　　　　　: 2009/10/23 Ver 002 出力対象選択を追加、帳票への備考出力を追加 by 鈴木
'*			  : 2010/03/01 Rev 10.3.1 SVF化、[gjr250]追加対応 by M.Iiduka
'*　　　　　  : 2011/09/15 Rev 11.9.15 仕入先ログイン時の金額非表示対応 by y.ikematsu
'************************************************************************
Dim xIdx
Dim xSQL
Dim xINS
Dim xRecCnt
Dim xBuff()
Dim xCnt
Dim xPageCnt
Dim xKey
Dim xDenpyo
Dim xKamokuCD

	cfUpdateSentakuData = false
	
	on error resume next

	'☆☆☆　Satus表示　☆☆☆☆
	'apcntStatus=20
	'call csSetPGSTATUS_H()
	'☆☆☆　Satus表示　☆☆☆☆

	'データベース接続
	if not cfConnectDatabase then
		call csOutputLogTxt(err.number, "cfUpdateSentakuData(crw.asp):ﾃﾞｰﾀﾍﾞｰｽ接続ｴﾗｰ" &  err.Description, "Error",agstrPrcID)
		call asDisplayMsg(999)
		exit function
	end if

	' 操作監視履歴に開始を記録
	if PG_KANSHI = "ON" then
		call cfSrchWriteLog(false, agstrDateTime2)
		'call cfCloseDatabase  '接続解除	
	end If

 '**科目計･総計･控ﾃﾞｰﾀをいったん削除
	xSQL = "DELETE FROM SVJ_納品明細書 WHERE SESSIONID='" & agstrSessionID & "' AND 作成日時='" & agstrDateTime & "' "
	xSQL = xSQL & "AND (表示ﾌﾗｸﾞ>=2 or 控ﾌﾗｸﾞ=1)"
	objConn.execute xSQL
	if err<>0 then
		call csOutputLogTxt(err.number, "cfUpdateSentakuData(crw.asp):【SQL】(" & xSQL & ") " &  err.Description, "Error",agstrPrcID)
		call asDisplayMsg(999)
		exit function
	end if

 '**いったん選択ﾌﾗｸﾞ=0にUpdate
	xSQL = "UPDATE SVJ_納品明細書 SET 選択ﾌﾗｸﾞ=0"
	xSQL = xSQL & " WHERE SESSIONID='" & agstrSessionID & "' AND 作成日時='" & agstrDateTime & "'"
	objConn.execute xSQL
	if err<>0 then
		call csOutputLogTxt(err.number, "cfUpdateSentakuData(crw.asp):【SQL】(" & xSQL & ") " &  err.Description, "Error",agstrPrcID)
		call asDisplayMsg(999)
		exit function
	end if
	'☆☆☆　Satus表示　☆☆☆☆
	'call csSetPGSTATUS_Bar(1)	
	'☆☆☆　Satus表示　☆☆☆☆
	
 '**選択されたﾃﾞｰﾀを「選択ﾌﾗｸﾞ=1」にUpdate
	xSQL = "UPDATE SVJ_納品明細書 SET 選択ﾌﾗｸﾞ=1"
	xSQL = xSQL & " WHERE SESSIONID='" & agstrSessionID & "' AND 作成日時='" & agstrDateTime & "'"
	xSQL = xSQL & " AND RIGHT('00000000' + CONVERT(VARCHAR,企業CD),8) + RIGHT('00000000' + CONVERT(VARCHAR,伝票番号),8) IN ('" & replace(replace(Request("chkSentaku")," ",""),",","','") & "')"
	objConn.execute xSQL
	if err<>0 then
		call csOutputLogTxt(err.number, "cfUpdateSentakuData(crw.asp):【SQL】(" & xSQL & ") " &  err.Description, "Error",agstrPrcID)
		call asDisplayMsg(999)
		exit function
	end if
	'☆☆☆　Satus表示　☆☆☆☆
	'call csSetPGSTATUS_Bar(1)	
	'☆☆☆　Satus表示　☆☆☆☆

'*********************************** add-start Ver002 By 鈴木 帳票への備考出力を追加
 '**選択行の備考ﾃﾞｰﾀ作成
    xSQL = ""
    xSQL = xSQL & "INSERT INTO SVJ_納品明細書(SESSIONID,作成日時,企業CD,企業名,店舗CD,店舗名,部門CD,部門名称,表示ﾌﾗｸﾞ,控ﾌﾗｸﾞ,ﾍﾟｰｼﾞ数,"
    xSQL = xSQL & "FCｵｰﾅｰ企業優先ﾌﾗｸﾞ,FCｵｰﾅｰ企業CD,FCｵｰﾅｰ企業名,仕入先CD,仕入先名,営業所CD,営業所名,"
' --- upd sta Rev 11.9.15 ---
    'xSQL = xSQL & "違算ﾌﾗｸﾞ,選択ﾌﾗｸﾞ,伝票番号,科目CD,売上日,発注日,納品日,行番号,備考,備考区分,会社名表示ﾌﾗｸﾞ) "
    xSQL = xSQL & "違算ﾌﾗｸﾞ,選択ﾌﾗｸﾞ,伝票番号,科目CD,売上日,発注日,納品日,行番号,備考,備考区分,会社名表示ﾌﾗｸﾞ,店舗仕入単価設定区分) "
' --- upd end Rev 11.9.15 ---
    xSQL = xSQL & " SELECT SESSIONID,作成日時,企業CD,企業名,店舗CD,店舗名,部門CD,部門名称,2 AS 表示ﾌﾗｸﾞ,0 AS 控ﾌﾗｸﾞ,0 AS ﾍﾟｰｼﾞ数,"
    xSQL = xSQL & "FCｵｰﾅｰ企業優先ﾌﾗｸﾞ,FCｵｰﾅｰ企業CD,FCｵｰﾅｰ企業名,仕入先CD,仕入先名,営業所CD,営業所名,"
    xSQL = xSQL & "0 AS 違算ﾌﾗｸﾞ,1 AS 選択ﾌﾗｸﾞ,伝票番号,科目CD,売上日,発注日,納品日,0 AS 行番号,備考,備考区分,会社名表示ﾌﾗｸﾞ "
' --- add sta Rev 11.9.15 ---
	xSQL = xSQL & ",ISNULL(店舗仕入単価設定区分,0) AS 店舗仕入単価設定区分 "
' --- add end Rev 11.9.15 ---
    xSQL = xSQL & " FROM SVJ_納品明細書"
    xSQL = xSQL & " WHERE SESSIONID='" & agstrSessionID & "' AND 作成日時='" & agstrDateTime & "' "
    xSQL = xSQL & " AND 備考区分 = 1 AND 選択ﾌﾗｸﾞ=1"
    xSQL = xSQL & " GROUP BY SESSIONID,作成日時,企業CD,企業名,店舗CD,店舗名,部門CD,部門名称,控ﾌﾗｸﾞ,ﾍﾟｰｼﾞ数,"
    xSQL = xSQL & "FCｵｰﾅｰ企業優先ﾌﾗｸﾞ,FCｵｰﾅｰ企業CD,FCｵｰﾅｰ企業名,仕入先CD,仕入先名,営業所CD,営業所名,"
    xSQL = xSQL & "伝票番号,科目CD,売上日,発注日,納品日,備考,備考区分,会社名表示ﾌﾗｸﾞ"
' --- add sta Rev 11.9.15 ---
	xSQL = xSQL & ",店舗仕入単価設定区分 "
' --- add end Rev 11.9.15 ---
	objConn.execute xSQL
	if err<>0 then
		call csOutputLogTxt(err.number, "cfUpdateSentakuData(crw.asp):【SQL】(" & xSQL & ") " &  err.Description, "Error",agstrPrcID)
		call asDisplayMsg(999)
		exit function
	end if
'*********************************** add-end   Ver002 By 鈴木

 '**選択行の科目ﾃﾞｰﾀ作成
	if Request("chkKamoku")="on" then
	    xINS = "INSERT INTO SVJ_納品明細書(SESSIONID,作成日時,企業CD,企業名,店舗CD,店舗名,部門CD,部門名称,表示ﾌﾗｸﾞ,"
	    xINS = xINS & "FCｵｰﾅｰ企業優先ﾌﾗｸﾞ,FCｵｰﾅｰ企業CD,FCｵｰﾅｰ企業名,"
		xINS = xINS & "控ﾌﾗｸﾞ,ﾍﾟｰｼﾞ数,違算ﾌﾗｸﾞ,選択ﾌﾗｸﾞ,消費税計算区分,伝票番号,仕入先CD,仕入先名,営業所CD,営業所名,"
' --- upd sta Rev 11.9.15 ---
	    'xINS = xINS & "科目CD,科目名称,行番号,売上日,納品日,合計金額,消費税,税込金額,会社名表示ﾌﾗｸﾞ) "
	    xINS = xINS & "科目CD,科目名称,行番号,売上日,納品日,合計金額,消費税,税込金額,会社名表示ﾌﾗｸﾞ,店舗仕入単価設定区分) "
' --- upd end Rev 11.9.15 ---
		xSQL = "SELECT SESSIONID,作成日時,企業CD,企業名,店舗CD,店舗名,部門CD,部門名称,"
'*********************************** upd-start Ver002 By 鈴木 帳票への備考出力を追加
		xSQL = xSQL & "3 AS 表示ﾌﾗｸﾞ,"
'		xSQL = xSQL & "2 AS 表示ﾌﾗｸﾞ,"
'*********************************** upd-end   Ver002 By 鈴木
		xSQL = xSQL & "FCｵｰﾅｰ企業優先ﾌﾗｸﾞ,FCｵｰﾅｰ企業CD,FCｵｰﾅｰ企業名,"
		xSQL = xSQL & "0 AS 控ﾌﾗｸﾞ,0 AS ﾍﾟｰｼﾞ数,0 AS 違算ﾌﾗｸﾞ,選択ﾌﾗｸﾞ,消費税計算区分,99999999,"
		xSQL = xSQL & "仕入先CD,仕入先名,営業所CD,営業所名,0 AS 科目CD,'' AS 科目名称,0,売上日,納品日,SUM(合計金額),SUM(消費税),SUM(税込金額),会社名表示ﾌﾗｸﾞ"
' --- add sta Rev 11.9.15 ---
		xSQL = xSQL & ",ISNULL(店舗仕入単価設定区分,0) AS 店舗仕入単価設定区分 "
' --- add end Rev 11.9.15 ---
		xSQL = xSQL & " FROM SVJ_納品明細書"
		xSQL = xSQL & " WHERE SESSIONID='" & agstrSessionID & "' AND 作成日時='" & agstrDateTime & "'" 
		xSQL = xSQL & " AND 表示ﾌﾗｸﾞ=0 AND 選択ﾌﾗｸﾞ=1"
		xSQL = xSQL & " GROUP BY SESSIONID,作成日時,企業CD,企業名,店舗CD,店舗名,部門CD,部門名称,選択ﾌﾗｸﾞ,"
		xSQL = xSQL & " 消費税計算区分,仕入先CD,仕入先名,営業所CD,営業所名,売上日,納品日,会社名表示ﾌﾗｸﾞ,"
		xSQL = xSQL & " FCｵｰﾅｰ企業優先ﾌﾗｸﾞ,FCｵｰﾅｰ企業CD,FCｵｰﾅｰ企業名 "
' --- add sta Rev 11.9.15 ---
		xSQL = xSQL & ",店舗仕入単価設定区分 "
' --- add end Rev 11.9.15 ---
		xSQL = xSQL & " ORDER BY 企業CD,店舗CD,部門CD,売上日,納品日"
		objConn.execute xINS & xSQL
		if err<>0 then
			call csOutputLogTxt(err.number, "cfUpdateSentakuData(crw.asp):【SQL】(" & xINS & xSQL & ") " &  err.Description, "Error",agstrPrcID)
			call asDisplayMsg(999)
			exit function
		end if
'	    xINS = "INSERT INTO SVJ_納品明細書(SESSIONID,作成日時,企業CD,企業名,店舗CD,店舗名,部門CD,部門名称,表示ﾌﾗｸﾞ,控ﾌﾗｸﾞ,"
'		xINS = xINS & "ﾍﾟｰｼﾞ数,違算ﾌﾗｸﾞ,選択ﾌﾗｸﾞ,消費税計算区分,伝票番号,仕入先CD,仕入先名,営業所CD,営業所名,"
'	    xINS = xINS & "科目CD,科目名称,行番号,売上日,納品日,合計金額,消費税,税込金額,会社名表示ﾌﾗｸﾞ) "
'		xSQL = "SELECT SESSIONID,作成日時,企業CD,企業名,店舗CD,店舗名,部門CD,部門名称,"
'		xSQL = xSQL & "3 AS 表示ﾌﾗｸﾞ,0 AS 控ﾌﾗｸﾞ,0 AS ﾍﾟｰｼﾞ数,0 AS 違算ﾌﾗｸﾞ,選択ﾌﾗｸﾞ,消費税計算区分,99999999,"
'		xSQL = xSQL & "仕入先CD,仕入先名,営業所CD,営業所名,科目CD,科目名称,0,売上日,納品日,SUM(合計金額),SUM(消費税),SUM(税込金額),会社名表示ﾌﾗｸﾞ"
'		xSQL = xSQL & " FROM SVJ_納品明細書"
'		xSQL = xSQL & " WHERE SESSIONID='" & agstrSessionID & "' AND 作成日時='" & agstrDateTime & "'" 
'		xSQL = xSQL & " AND 表示ﾌﾗｸﾞ=0 AND 選択ﾌﾗｸﾞ=1"
'		xSQL = xSQL & " GROUP BY SESSIONID,作成日時,企業CD,企業名,店舗CD,店舗名,部門CD,部門名称,選択ﾌﾗｸﾞ,"
'		xSQL = xSQL & " 消費税計算区分,仕入先CD,仕入先名,営業所CD,営業所名,科目CD,科目名称,売上日,納品日,会社名表示ﾌﾗｸﾞ "
'		xSQL = xSQL & " ORDER BY 企業CD,店舗CD,部門CD,売上日,納品日,科目CD"
'		objConn.execute xINS & xSQL
'		if err<>0 then
'			call csOutputLogTxt(err.number, "cfUpdateSentakuData(crw.asp):【SQL】(" & xINS & xSQL & ") " &  err.Description, "Error","gjr200")
'			call asDisplayMsg(999)
'			exit function
'		end if

		xSQL = "SELECT SVJ_納品明細書.*"
		if request("selHaisoG")<>"NOSELECT" then
			xSql = xSql & ",IsNull(TBL_配送.配送ﾙｰﾄCD,9999)"
			xSql = xSql & ",IsNull(TBL_配送.優先順位,9999)"
		else
			xSql = xSql & ",0 配送ﾙｰﾄCD"
			xSql = xSql & ",0 優先順位"
		end if
		xSQL = xSQL & " FROM (SELECT SESSIONID,作成日時,企業CD,企業名,店舗CD,店舗名,部門CD,部門名称,"
		xSQL = xSQL & "選択ﾌﾗｸﾞ,消費税計算区分,仕入先CD,仕入先名,営業所CD,営業所名,科目CD,科目名称,売上日,"
		xSQL = xSQL & "納品日,SUM(合計金額) 合計,SUM(消費税) 消費税,SUM(税込金額) 税込,会社名表示ﾌﾗｸﾞ,"
		xSQL = xSQL & "FCｵｰﾅｰ企業優先ﾌﾗｸﾞ,FCｵｰﾅｰ企業CD,FCｵｰﾅｰ企業名"
' --- add sta Rev 11.9.15 ---
		xSQL = xSQL & ",ISNULL(店舗仕入単価設定区分,0) AS 店舗仕入単価設定区分 "
' --- add end Rev 11.9.15 ---
		xSQL = xSQL & " FROM SVJ_納品明細書"
		xSQL = xSQL & " WHERE SESSIONID='" & agstrSessionID & "' AND 作成日時='" & agstrDateTime & "'" 
		xSQL = xSQL & " AND 表示ﾌﾗｸﾞ=0 AND 選択ﾌﾗｸﾞ=1"
		xSQL = xSQL & " GROUP BY SESSIONID,作成日時,企業CD,企業名,店舗CD,店舗名,部門CD,部門名称,選択ﾌﾗｸﾞ,"
		xSQL = xSQL & " FCｵｰﾅｰ企業優先ﾌﾗｸﾞ,FCｵｰﾅｰ企業CD,FCｵｰﾅｰ企業名,"
' --- upd sta Rev 11.9.15 ---
		'xSQL = xSQL & " 消費税計算区分,仕入先CD,仕入先名,営業所CD,営業所名,科目CD,科目名称,売上日,納品日,会社名表示ﾌﾗｸﾞ) SVJ_納品明細書 "
		xSQL = xSQL & " 消費税計算区分,仕入先CD,仕入先名,営業所CD,営業所名,科目CD,科目名称,売上日,納品日,会社名表示ﾌﾗｸﾞ,店舗仕入単価設定区分) SVJ_納品明細書 "
' --- upd end Rev 11.9.15 ---
		if request("selHaisoG")<>"NOSELECT" then
			xSql = xSql & " INNER JOIN (SELECT * FROM M_配送ﾙｰﾄﾊﾟﾀｰﾝ WHERE 仕入先CD=" & aglngKigyoCd & " AND 営業所CD=" & request("selEigyo") 
			xSql = xSql &             " AND 配送ﾙｰﾄCD IN (SELECT 配送ﾙｰﾄCD FROM M_配送ﾙｰﾄ設定"
			xSql = xSql &                               " WHERE 仕入先CD=" & aglngKigyoCd & " AND 営業所CD=" & request("selEigyo") 
			xSql = xSql &                               " AND 配送ﾙｰﾄｸﾞﾙｰﾌﾟCD=" & request("selHaisoG") & ")"
			xSql = xSql & " ) TBL_配送" 
			xSql = xSql & " ON SVJ_納品明細書.企業CD=TBL_配送.企業CD"
			xSql = xSql & " AND SVJ_納品明細書.店舗CD=TBL_配送.店舗CD"
		end if 
		xSQL = xSQL & " ORDER BY 23,24,SVJ_納品明細書.企業CD,SVJ_納品明細書.店舗CD,SVJ_納品明細書.部門CD,SVJ_納品明細書.売上日,SVJ_納品明細書.納品日,SVJ_納品明細書.科目CD"
	    Select Case cfMkArraySearchData(xSQL,xRecCnt,xBuff,false)
		Case SQL_NG
			call csOutputLogTxt(err.number, "cfUpdateSentakuData(crw.asp):【SQL】(" & xSQL & ") " &  err.Description, "Error",agstrPrcID)
			call asDisplayMsg(999)
			exit function
	    Case SQL_DATA_NONE
		Case SQL_SUCCESS
			xCnt = 0
	        xKey = xBuff(2, xIdx) & xBuff(4, xIdx) & xBuff(6, xIdx) & xBuff(10, xIdx) & xBuff(12, xIdx) & xBuff(16, xIdx) & xBuff(17, xIdx)
			xKamokuCD = clng(xBuff(14, 0))
			for xIdx = 0 to ubound(xBuff,2)
				if xKey = xBuff(2, xIdx) & xBuff(4, xIdx) & xBuff(6, xIdx) & xBuff(10, xIdx) & xBuff(12, xIdx) & xBuff(16, xIdx) & xBuff(17, xIdx) then
					if xKamokuCD = clng(xBuff(14, xIdx)) then
						xCnt = 0
					else
						xCnt = clng(xCnt) + 1
					end if
				else
					xCnt = 0
				end if
			    xSQL = "INSERT INTO SVJ_納品明細書(SESSIONID,作成日時,企業CD,企業名,店舗CD,店舗名,部門CD,部門名称,表示ﾌﾗｸﾞ,控ﾌﾗｸﾞ,"
				xSQL = xSQL & "ﾍﾟｰｼﾞ数,違算ﾌﾗｸﾞ,選択ﾌﾗｸﾞ,消費税計算区分,伝票番号,仕入先CD,仕入先名,営業所CD,営業所名,"
				xSQL = xSQL & "科目CD,科目名称,売上日,納品日,合計金額,消費税,税込金額,会社名表示ﾌﾗｸﾞ,行番号,"
' --- upd sta Rev 11.9.15 ---
				'xSQL = xSQL & "FCｵｰﾅｰ企業優先ﾌﾗｸﾞ,FCｵｰﾅｰ企業CD,FCｵｰﾅｰ企業名) VALUES('"
				xSQL = xSQL & "FCｵｰﾅｰ企業優先ﾌﾗｸﾞ,FCｵｰﾅｰ企業CD,FCｵｰﾅｰ企業名,店舗仕入単価設定区分) VALUES('"
' --- upd end Rev 11.9.15 ---
				xSQL = xSQL & xBuff(0,xIdx) & "','" & xBuff(1,xIdx) & "'," & xBuff(2,xIdx) & ",'" & xBuff(3,xIdx) & "',"
				xSQL = xSQL & xBuff(4,xIdx) & ",'" & xBuff(5,xIdx) & "'," & xBuff(6,xIdx) & ",'" & xBuff(7,xIdx) & "',"
'*********************************** upd-start Ver002 By 鈴木 帳票への備考出力を追加
				xSQL = xSQL & "4,"
'				xSQL = xSQL & "3,"
'*********************************** upd-end   Ver002 By 鈴木
				xSQL = xSQL & "0,0,0," & xBuff(8,xIdx) & "," & xBuff(9,xIdx) & ",99999999,"
				xSQL = xSQL & xBuff(10,xIdx) & ",'" & xBuff(11,xIdx) & "'," & xBuff(12,xIdx) & ",'" & xBuff(13,xIdx) & "',"
				xSQL = xSQL & xBuff(14,xIdx) & ",'" & xBuff(15,xIdx) & "','" & xBuff(16,xIdx) & "','" & xBuff(17,xIdx) & "',"
				xSQL = xSQL & xBuff(18,xIdx) & "," & xBuff(19,xIdx) & "," & xBuff(20,xIdx) & "," & xBuff(21,xIdx) & "," & clng(xCnt) & ","
				xSQL = xSQL & xBuff(22,xIdx) & "," & xBuff(23,xIdx) & ",'" & xBuff(24,xIdx) & "'"
' --- add sta Rev 11.9.15 ---
				xSQL = xSQL & "," & xBuff(25,xIdx)
' --- add end Rev 11.9.15 ---
				xSQL = xSQL & ")"
				objConn.execute xSQL
				if err<>0 then
					call csOutputLogTxt(err.number, "cfUpdateSentakuData(crw.asp):【SQL】(" & xSQL & ") " &  err.Description, "Error",agstrPrcID)
					call asDisplayMsg(999)
					exit function
				end if
		        xKey = xBuff(2, xIdx) & xBuff(4, xIdx) & xBuff(6, xIdx) & xBuff(10, xIdx) & xBuff(12, xIdx) & xBuff(16, xIdx) & xBuff(17, xIdx)
				xKamokuCD = clng(xBuff(14, xIdx))
			next
		end select
	end if	
	'☆☆☆　Satus表示　☆☆☆☆
	'call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆
	
 '**選択行の総計ﾃﾞｰﾀ作成
	if Request("chkSokei")="on" then
	    xSQL = "INSERT INTO SVJ_納品明細書(SESSIONID,作成日時,企業CD,企業名,店舗CD,店舗名,部門CD,部門名称,表示ﾌﾗｸﾞ,控ﾌﾗｸﾞ,ﾍﾟｰｼﾞ数,"
		xSQL = xSQL & "選択ﾌﾗｸﾞ,消費税計算区分,伝票番号,仕入先CD,仕入先名,営業所CD,営業所名,行番号,売上日,納品日,合計金額,消費税,税込金額,会社名表示ﾌﾗｸﾞ,"
' --- upd sta Rev 11.9.15 ---
	    'xSQL = xSQL & "FCｵｰﾅｰ企業優先ﾌﾗｸﾞ,FCｵｰﾅｰ企業CD,FCｵｰﾅｰ企業名) "
	    xSQL = xSQL & "FCｵｰﾅｰ企業優先ﾌﾗｸﾞ,FCｵｰﾅｰ企業CD,FCｵｰﾅｰ企業名,店舗仕入単価設定区分) "
' --- upd end Rev 11.9.15 ---
	    'SELECT文
		xSQL = xSQL & "SELECT SESSIONID,作成日時,企業CD,企業名,店舗CD,店舗名,部門CD,部門名称,"
'*********************************** upd-start Ver002 By 鈴木 帳票への備考出力を追加
		xSQL = xSQL & "5 AS 表示ﾌﾗｸﾞ,"
'		xSQL = xSQL & "4 AS 表示ﾌﾗｸﾞ,"
'*********************************** upd-end   Ver002 By 鈴木
		xSQL = xSQL & "0 AS 控ﾌﾗｸﾞ,0 AS ﾍﾟｰｼﾞ数,選択ﾌﾗｸﾞ,"
		xSQL = xSQL & "消費税計算区分,99999999,仕入先CD,仕入先名,営業所CD,営業所名,0 AS 行番号,売上日,納品日,SUM(合計金額),SUM(消費税),SUM(税込金額),会社名表示ﾌﾗｸﾞ,"
		xSQL = xSQL & "FCｵｰﾅｰ企業優先ﾌﾗｸﾞ,FCｵｰﾅｰ企業CD,FCｵｰﾅｰ企業名 "
' --- add sta Rev 11.9.15 ---
		xSQL = xSQL & ",ISNULL(店舗仕入単価設定区分,0) AS 店舗仕入単価設定区分 "
' --- add end Rev 11.9.15 ---
		xSQL = xSQL & "FROM SVJ_納品明細書 "
		xSQL = xSQL & "WHERE SESSIONID='" & agstrSessionID & "' AND 作成日時='" & agstrDateTime & "' AND 表示ﾌﾗｸﾞ=0 AND 選択ﾌﾗｸﾞ=1 " 
		xSQL = xSQL & "GROUP BY SESSIONID,作成日時,企業CD,企業名,店舗CD,店舗名,部門CD,部門名称,選択ﾌﾗｸﾞ,消費税計算区分,"
		xSQL = xSQL & "仕入先CD,仕入先名,営業所CD,営業所名,売上日,納品日,会社名表示ﾌﾗｸﾞ,FCｵｰﾅｰ企業優先ﾌﾗｸﾞ,FCｵｰﾅｰ企業CD,FCｵｰﾅｰ企業名 "
' --- add sta Rev 11.9.15 ---
		xSQL = xSQL & ",店舗仕入単価設定区分 "
' --- add end Rev 11.9.15 ---
		xSQL = xSQL & "ORDER BY 企業CD,店舗CD,部門CD,売上日,納品日"
		objConn.execute xSQL
		if err<>0 then
			call csOutputLogTxt(err.number, "cfUpdateSentakuData(crw.asp):【SQL】(" & xSQL & ") " &  err.Description, "Error",agstrPrcID)
			call asDisplayMsg(999)
			exit function
		end if
	    xSQL = "INSERT INTO SVJ_納品明細書(SESSIONID,作成日時,企業CD,企業名,店舗CD,店舗名,部門CD,部門名称,表示ﾌﾗｸﾞ,控ﾌﾗｸﾞ,ﾍﾟｰｼﾞ数,"
		xSQL = xSQL & "選択ﾌﾗｸﾞ,消費税計算区分,伝票番号,仕入先CD,仕入先名,営業所CD,営業所名,行番号,売上日,納品日,合計金額,消費税,税込金額,会社名表示ﾌﾗｸﾞ,"
' --- upd sta Rev 11.9.15 ---
	    'xSQL = xSQL & "FCｵｰﾅｰ企業優先ﾌﾗｸﾞ,FCｵｰﾅｰ企業CD,FCｵｰﾅｰ企業名) "
	    xSQL = xSQL & "FCｵｰﾅｰ企業優先ﾌﾗｸﾞ,FCｵｰﾅｰ企業CD,FCｵｰﾅｰ企業名,店舗仕入単価設定区分) "
' --- upd end Rev 11.9.15 ---
	    'SELECT文
		xSQL = xSQL & "SELECT SESSIONID,作成日時,企業CD,企業名,店舗CD,店舗名,部門CD,部門名称,"
'*********************************** upd-start Ver002 By 鈴木 帳票への備考出力を追加
		xSQL = xSQL & "6 AS 表示ﾌﾗｸﾞ"
'		xSQL = xSQL & "5 AS 表示ﾌﾗｸﾞ"
'*********************************** upd-end   Ver002 By 鈴木
		xSQL = xSQL & ",0 AS 控ﾌﾗｸﾞ,0 AS ﾍﾟｰｼﾞ数,選択ﾌﾗｸﾞ,"
		xSQL = xSQL & "消費税計算区分,99999999,仕入先CD,仕入先名,営業所CD,営業所名,0 AS 行番号,売上日,納品日,SUM(合計金額),SUM(消費税),SUM(税込金額),会社名表示ﾌﾗｸﾞ,"
		xSQL = xSQL & "FCｵｰﾅｰ企業優先ﾌﾗｸﾞ,FCｵｰﾅｰ企業CD,FCｵｰﾅｰ企業名 "
' --- add sta Rev 11.9.15 ---
		xSQL = xSQL & ",ISNULL(店舗仕入単価設定区分,0)  AS 店舗仕入単価設定区分 "
' --- add end Rev 11.9.15 ---
		xSQL = xSQL & "FROM SVJ_納品明細書 "
		xSQL = xSQL & "WHERE SESSIONID='" & agstrSessionID & "' AND 作成日時='" & agstrDateTime & "' AND 表示ﾌﾗｸﾞ=0 AND 選択ﾌﾗｸﾞ=1 " 
		xSQL = xSQL & "GROUP BY SESSIONID,作成日時,企業CD,企業名,店舗CD,店舗名,部門CD,部門名称,選択ﾌﾗｸﾞ,消費税計算区分,"
		xSQL = xSQL & "仕入先CD,仕入先名,営業所CD,営業所名,売上日,納品日,会社名表示ﾌﾗｸﾞ,FCｵｰﾅｰ企業優先ﾌﾗｸﾞ,FCｵｰﾅｰ企業CD,FCｵｰﾅｰ企業名 "
' --- add sta Rev 11.9.15 ---
		xSQL = xSQL & ",店舗仕入単価設定区分 "
' --- add end Rev 11.9.15 ---
		xSQL = xSQL & "ORDER BY 企業CD,店舗CD,部門CD,売上日,納品日"
		objConn.execute xSQL
		if err<>0 then
			call csOutputLogTxt(err.number, "cfUpdateSentakuData(crw.asp):【SQL】(" & xSQL & ") " &  err.Description, "Error",agstrPrcID)
			call asDisplayMsg(999)
			exit function
		end if
	end if
	'☆☆☆　Satus表示　☆☆☆☆
	'call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆
	
 '**ﾍﾟｰｼﾞ数Update
    xSQL = "SELECT SVJ_納品明細書.企業CD,SVJ_納品明細書.店舗CD,SVJ_納品明細書.部門CD,SVJ_納品明細書.売上日,SVJ_納品明細書.納品日,SVJ_納品明細書.伝票番号"
	if request("selHaisoG")<>"NOSELECT" then
		xSql = xSql & ",IsNull(TBL_配送.配送ﾙｰﾄCD,9999)"
		xSql = xSql & ",IsNull(TBL_配送.優先順位,9999)"
	else
		xSql = xSql & ",0 配送ﾙｰﾄCD"
		xSql = xSql & ",0 優先順位"
	end if
	xSQL = xSQL & " FROM SVJ_納品明細書"
	if request("selHaisoG")<>"NOSELECT" then
		xSql = xSql & " INNER JOIN (SELECT * FROM M_配送ﾙｰﾄﾊﾟﾀｰﾝ WHERE 仕入先CD=" & aglngKigyoCd & " AND 営業所CD=" & request("selEigyo") 
		xSql = xSql &             " AND 配送ﾙｰﾄCD IN (SELECT 配送ﾙｰﾄCD FROM M_配送ﾙｰﾄ設定"
		xSql = xSql &                               " WHERE 仕入先CD=" & aglngKigyoCd & " AND 営業所CD=" & request("selEigyo") 
		xSql = xSql &                               " AND 配送ﾙｰﾄｸﾞﾙｰﾌﾟCD=" & request("selHaisoG") & ")"
		xSql = xSql & " ) TBL_配送" 
		xSql = xSql & " ON SVJ_納品明細書.企業CD=TBL_配送.企業CD"
		xSql = xSql & " AND SVJ_納品明細書.店舗CD=TBL_配送.店舗CD"
	end if 
    xSQL = xSQL & " WHERE SESSIONID='" & agstrSessionID & "' AND 作成日時='" & agstrDateTime & "' "
    xsql = xsql & " AND (表示ﾌﾗｸﾞ=0 or 表示ﾌﾗｸﾞ=3 or 表示ﾌﾗｸﾞ=5) AND 選択ﾌﾗｸﾞ=1 "
    xSQL = xSQL & " ORDER BY 7,8,SVJ_納品明細書.企業CD,SVJ_納品明細書.店舗CD,SVJ_納品明細書.部門CD,SVJ_納品明細書.売上日,納品日,伝票番号,行番号,表示ﾌﾗｸﾞ"
    Select Case cfMkArraySearchData(xSQL,xRecCnt,xBuff,false)
    Case SQL_NG
		call csOutputLogTxt(err.number, "cfUpdateSentakuData(crw.asp):【SQL】(" & xSQL & ") " &  err.Description, "Error",agstrPrcID)
		call asDisplayMsg(999)
		exit function
    Case SQL_DATA_NONE
    Case SQL_SUCCESS
        xCnt = 1
        xPageCnt = 1
        xKey = xBuff(0, 0) & xBuff(1, 0) & xBuff(2, 0) & xBuff(3, 0) & xBuff(4, 0)
        xDenpyo = clng(xBuff(5, 0))
        For xIdx = 0 To UBound(xBuff, 2)
			if not (xDenpyo=99999999 and clng(xBuff(5, xIdx))=99999999) then
	            If xDenpyo = clng(xBuff(5, xIdx)) Then
					xCnt = xCnt
			    else
				    xCnt = xCnt + 1
				End If
	            '前回のﾃﾞｰﾀとｷｰ項目が同じかどうか
		        If xKey = xBuff(0, xIdx) & xBuff(1, xIdx) & xBuff(2, xIdx) & xBuff(3, xIdx) & xBuff(4, xIdx) Then
			        'ﾍﾟｰｼﾞ数をUpdate
				    If Not (afUpdatePageNo(xBuff(0, xIdx), xBuff(1, xIdx), xBuff(2, xIdx), xBuff(3, xIdx), xBuff(4, xIdx), xBuff(5, xIdx), xPageCnt)) Then exit function
					If xCnt Mod 4 = 0 Then
	                    xPageCnt = xPageCnt + 2
		                xCnt = 0
			        End If
				Else
					xPageCnt = xPageCnt + 2
	                xCnt = 1
		            If Not (afUpdatePageNo(xBuff(0, xIdx), xBuff(1, xIdx), xBuff(2, xIdx), xBuff(3, xIdx), xBuff(4, xIdx), xBuff(5, xIdx), xPageCnt)) Then exit function
			    End If            
            else
	            if xCnt = 0 then
					xCnt = 1
				end if
            end if
            '現在のｷｰをｾｯﾄ
            xKey = xBuff(0, xIdx) & xBuff(1, xIdx) & xBuff(2, xIdx) & xBuff(3, xIdx) & xBuff(4, xIdx)
            xDenpyo = clng(xBuff(5, xIdx))
        Next
    End Select
	'☆☆☆　Satus表示　☆☆☆☆
	'call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆
	
	xSQL = ""
	If (Trim(Request("chkOutput")) = "on") And (Trim(Request("chkOutputHikae")) = "on") Then
		'納品明細書と控えの両方出力する場合
		xSQL = xSQL & "INSERT INTO SVJ_納品明細書(SESSIONID,作成日時,企業CD,企業名,店舗CD,店舗名,部門CD,部門名称,表示ﾌﾗｸﾞ,控ﾌﾗｸﾞ,ﾍﾟｰｼﾞ数,"
		xSQL = xSQL & "違算ﾌﾗｸﾞ,選択ﾌﾗｸﾞ,会社名表示ﾌﾗｸﾞ,消費税計算区分,伝票番号,伝票区分,仕入先CD,仕入先名,営業所CD,営業所名,"
		xSQL = xSQL & "科目CD,科目名称,売上日,発注日,納品日,行番号,企業食材CD,企業食材名称,業者食材CD,業者食材名称,規格,"
		xSQL = xSQL & "入数,発注数量,発注単位,納品数量,単位,単価,食材合計金額,合計金額,消費税,税込金額,備考区分,備考,"
' --- upd sta Rev 11.9.15 ---
		'xSQL = xSQL & "FCｵｰﾅｰ企業優先ﾌﾗｸﾞ,FCｵｰﾅｰ企業CD,FCｵｰﾅｰ企業名) "
		xSQL = xSQL & "FCｵｰﾅｰ企業優先ﾌﾗｸﾞ,FCｵｰﾅｰ企業CD,FCｵｰﾅｰ企業名,店舗仕入単価設定区分) "
' --- upd end Rev 11.9.15 ---
		'SELECT文
		xSQL = xSQL & "SELECT SESSIONID,作成日時,企業CD,企業名,店舗CD,店舗名,部門CD,部門名称,表示ﾌﾗｸﾞ,1 AS 控ﾌﾗｸﾞ,ﾍﾟｰｼﾞ数+1,"
		xSQL = xSQL & "違算ﾌﾗｸﾞ,選択ﾌﾗｸﾞ,会社名表示ﾌﾗｸﾞ,消費税計算区分,伝票番号,伝票区分,仕入先CD,仕入先名,営業所CD,営業所名,"
		xSQL = xSQL & "科目CD,科目名称,売上日,発注日,納品日,行番号,企業食材CD,企業食材名称,業者食材CD,業者食材名称,規格,"
		xSQL = xSQL & "入数,発注数量,発注単位,納品数量,単位,単価,食材合計金額,合計金額,消費税,税込金額,備考区分,備考,"
		xSQL = xSQL & "FCｵｰﾅｰ企業優先ﾌﾗｸﾞ,FCｵｰﾅｰ企業CD,FCｵｰﾅｰ企業名 "
' --- add sta Rev 11.9.15 ---
		xSQL = xSQL & ",ISNULL(店舗仕入単価設定区分,0) AS 店舗仕入単価設定区分 "
' --- add end Rev 11.9.15 ---
		xSQL = xSQL & "FROM SVJ_納品明細書 "
		xSQL = xSQL & "WHERE SESSIONID='" & agstrSessionID & "' AND 作成日時='" & agstrDateTime & "' AND 選択ﾌﾗｸﾞ=1 " 
		xSQL = xSQL & "ORDER BY 企業CD,店舗CD,部門CD,売上日,納品日"	
	ElseIf (Trim(Request("chkOutput")) <> "on") And (Trim(Request("chkOutputHikae")) = "on") Then
		'控えのみ出力する場合
		xSQL = xSQL & "UPDATE SVJ_納品明細書"
		xSQL = xSQL & "   SET 控ﾌﾗｸﾞ = 1"
		xSQL = xSQL & " WHERE SESSIONID = '" & agstrSessionID & "'"
		xSQL = xSQL & "   AND 作成日時  = '" & agstrDateTime & "'"
		xSQL = xSQL & "   AND 選択ﾌﾗｸﾞ  = 1"
	End If
	If xSQL <> "" Then
		objConn.execute xSQL
		If err<>0 Then
			Call csOutputLogTxt(err.number, "cfUpdateSentakuData(crw.asp):【SQL】(" & xSQL & ") " &  err.Description, "Error",agstrPrcID)
			Call asDisplayMsg(999)
			Exit Function
		End If
	End If
	'☆☆☆　Satus表示　☆☆☆☆
	'call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆

	cfUpdateSentakuData = true
end function
%>

<%
function afUpdatePageNo(pKigyoCD, pTenpoCD, pBumonCD, pUriDate, pNohinDate, pDenpyoNo, pPageNo)
'************************************************************************
'*  関数名　　: function afUpdatePageNo() 
'*  版数　　　: 001
'*  機能概要　: ﾍﾟｰｼﾞ数更新
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/02/09 Ver 001 版数を001とする  by 土井
'************************************************************************
Dim xSQL

    afUpdatePageNo = False
    
    On Error resume next
    
    xSQL = "UPDATE SVJ_納品明細書 SET ﾍﾟｰｼﾞ数 = " & pPageNo
    xSQL = xSQL & " WHERE SESSIONID='" & agstrSessionID & "' AND 作成日時='" & agstrDateTime & "'"
    xSQL = xSQL & " AND 企業CD=" & CLng(pKigyoCD) & " AND 店舗CD=" & CLng(pTenpoCD) & " AND 部門CD=" & CLng(pBumonCD)
    xSQL = xSQL & " AND 売上日='" & pUriDate & "' AND 納品日='" & pNohinDate & "' AND 伝票番号=" & CLng(pDenpyoNo)
    
	objConn.execute xSQL
	if err<>0 then
		call csOutputLogTxt(err.number, "afUpdatePageNo(crw.asp):【SQL】(" & xSQL & ") " &  err.Description, "Error",agstrPrcID)
		call asDisplayMsg(999)
		exit function
	end if

    afUpdatePageNo = True
end function

Function afGetLblNouhinbiDate()
'************************************************************************
'*  関数名      : Function afGetLblNouhinbiDate()
'*  機能概要    : 納品日ラベル取得
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 12.5.24 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'************************************************************************
	Dim xSql
	Dim xTemp
	Dim xResult
	
	afGetLblNouhinbiDate = False
	
	'M_部門検索
	xSql = ""
	xSql = xSql & "SELECT 置換ﾗﾍﾞﾙ"
	xSql = xSql & "  FROM MNT_特別ﾗﾍﾞﾙ置換"
	xSql = xSql & " WHERE 企業区分=2"
	xSql = xSql & "   AND 企業CD=" & SESSION("WK_ComCD")
	xSql = xSql & "   AND 元ﾗﾍﾞﾙ='納品日'"
	'SQL実行
	Select Case cfGetSearchData(xSql, xTemp, False)
		Case SQL_NG, SQL_DATA_NONE
			apstrLblNouhinbiDate = "納品日"
		Case SQL_SUCCESS
			apstrLblNouhinbiDate = xTemp
	End Select
	
	'正常終了
	afGetLblNouhinbiDate = True
	
End Function

Function afGetLblUriagebiDate()
'************************************************************************
'*  関数名      : Function afGetLblUriagebiDate()
'*  機能概要    : 売上日ラベル取得
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 12.5.24 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'************************************************************************
	Dim xSql
	Dim xTemp
	Dim xResult
	
	afGetLblUriagebiDate = False
	
	'M_部門検索
	xSql = ""
	xSql = xSql & "SELECT 置換ﾗﾍﾞﾙ"
	xSql = xSql & "  FROM MNT_特別ﾗﾍﾞﾙ置換"
	xSql = xSql & " WHERE 企業区分=2"
	xSql = xSql & "   AND 企業CD=" & SESSION("WK_ComCD")
	xSql = xSql & "   AND 元ﾗﾍﾞﾙ='売上日'"
	'SQL実行
	Select Case cfGetSearchData(xSql, xTemp, False)
		Case SQL_NG, SQL_DATA_NONE
			apstrLblUriagebiDate = "売上日"
		Case SQL_SUCCESS
			apstrLblUriagebiDate = xTemp
	End Select
	
	'正常終了
	afGetLblUriagebiDate = True
	
End Function

sub afOpenRpt()
'************************************************************************
'*  関数名		: sub afOpenRpt() 
'*  版数		: 001
'*  機能概要	: レポート表示
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴	: 2009/02/09 Ver 001 版数を001とする  by 土井
'*				: 2009/10/23 Ver 002 出力順・出力対象選択を追加、帳票への備考出力を追加 by 鈴木
'*				: 2010/03/01 Rev 10.3.1 SVF化 by M.Iiduka
'*				: 2010/05/13 Rev 10.5.13 gjr250に業者情報の出力選択を追加 by 鈴木
'*				: Rev 12.5.24 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'************************************************************************
	Dim xSql
	Dim xobjSvf		'帳票エンジン

On Error Resume Next

	'データベース接続
	if not cfConnectDatabase then
		exit sub
	end if
	
	Call afGetLblNouhinbiDate()
	Call afGetLblUriagebiDate()
	
'☆☆☆　Satus表示　☆☆☆☆
	'call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'ワーク抽出ＳＱＬ
	'xSql = "SELECT * ," & request("hidFormat") & " as 出力ﾌｫｰﾏｯﾄ,"
	'xSql = xSql & "'※ 対応未完了は" & left(agstrDateTime,4) & "年" & mid(agstrDateTime,6,2) & "月" & mid(agstrDateTime,9,2) & "日時点での対応未完了件数です' as 本日 "
	xSql = xSql & "SELECT SVJ_納品明細書.*,SVJ_納品明細書.ﾍﾟｰｼﾞ数 AS 改ページキー  "
	if request("selHaisoG")<>"NOSELECT" then
		xSql = xSql & ",IsNull(TBL_配送.配送ﾙｰﾄCD,9999) AS 配送ﾙｰﾄCD"
		xSql = xSql & ",IsNull(TBL_配送.優先順位,9999) AS 優先順位"
	else
		xSql = xSql & ",0 AS 配送ﾙｰﾄCD"
		xSql = xSql & ",0 AS 優先順位"
	end if	
	xSql = xSql & ",'" & agstrPrcID & "' AS プログラムID"
	xSql = xSql & ",CASE WHEN 表示ﾌﾗｸﾞ=6 OR 表示ﾌﾗｸﾞ=0 THEN "
	xSql = xSql & " (CASE WHEN 消費税計算区分 = 1 THEN '【合計金額:' + REPLACE(CONVERT(VARCHAR, CAST(合計金額 AS MONEY), 1),'.00','') + ' 消費税:' + REPLACE(CONVERT(VARCHAR, CAST(消費税 AS MONEY), 1),'.00','') + ' 税込金額:' + REPLACE(CONVERT(VARCHAR, CAST(合計金額 + 消費税 AS MONEY), 1),'.00','') + '】' "
	xSql = xSql & " ELSE '【合計金額:' + REPLACE(CONVERT(VARCHAR, CAST(合計金額 AS MONEY), 1),'.00','') + '】' END) "
	xSql = xSql & " ELSE '' END AS 総計"
	xSql = xSql & ",CASE WHEN FCｵｰﾅｰ企業優先ﾌﾗｸﾞ=1 THEN (CASE WHEN ISNULL(FCｵｰﾅｰ企業名,'') = '' THEN 企業名 ELSE FCｵｰﾅｰ企業名 END) ELSE 企業名 END AS 会社名"
	If Trim(CStr(Request("chkHikaeInfo"))) = "on" Then
		xSql = xSql & ",1 AS 出力情報"
	Else
		xSql = xSql & ",0 AS 出力情報"
	End If
	xSql = xSql & ",'" & apstrLblNouhinbiDate & "' AS 納品日ラベル"
	xSql = xSql & ",'" & apstrLblUriagebiDate & "' AS 売上日ラベル"
	xSql = xSql & " FROM SVJ_納品明細書"
	if request("selHaisoG")<>"NOSELECT" then
		xSql = xSql & " INNER JOIN (SELECT * FROM M_配送ﾙｰﾄﾊﾟﾀｰﾝ WHERE 仕入先CD=" & aglngKigyoCd & " AND 営業所CD=" & request("selEigyo") 
		xSql = xSql &             " AND 配送ﾙｰﾄCD IN (SELECT 配送ﾙｰﾄCD FROM M_配送ﾙｰﾄ設定"
		xSql = xSql &                               " WHERE 仕入先CD=" & aglngKigyoCd & " AND 営業所CD=" & request("selEigyo") 
		xSql = xSql &                               " AND 配送ﾙｰﾄｸﾞﾙｰﾌﾟCD=" & request("selHaisoG") & ")"
		xSql = xSql & " ) TBL_配送" 
		xSql = xSql & " ON SVJ_納品明細書.企業CD=TBL_配送.企業CD"
		xSql = xSql & " AND SVJ_納品明細書.店舗CD=TBL_配送.店舗CD"
	end if 
	xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & agstrDateTime & "'"
	xSql = xSql & "   AND 選択ﾌﾗｸﾞ  = 1"
	xSql = xSql & " ORDER BY"
	If Trim(CStr(Request("selOrder"))) = "0" Then
		'出力順 - 伝票毎出力
		xSql = xSql & "  配送ﾙｰﾄCD"
	Else
		'出力順 - ｢本｣･｢控｣毎出力
		xSql = xSql & "  SVJ_納品明細書.控ﾌﾗｸﾞ"
		xSql = xSql & ", 配送ﾙｰﾄCD"
	End If
	xSql = xSql & ", 優先順位"
	xSql = xSql & ", SVJ_納品明細書.企業CD"
	xSql = xSql & ", SVJ_納品明細書.FCｵｰﾅｰ企業CD"
	xSql = xSql & ", SVJ_納品明細書.店舗CD"
	xSql = xSql & ", SVJ_納品明細書.部門CD"
	xSql = xSql & ", SVJ_納品明細書.売上日"
	xSql = xSql & ", SVJ_納品明細書.納品日"
	xSql = xSql & ", SVJ_納品明細書.ﾍﾟｰｼﾞ数"
	If Trim(CStr(Request("selOrder"))) = "0" Then
		'出力順 - 伝票毎出力
		xSql = xSql & ", SVJ_納品明細書.控ﾌﾗｸﾞ"
	End If
	xSql = xSql & ", SVJ_納品明細書.伝票番号"
	xSql = xSql & ", SVJ_納品明細書.表示ﾌﾗｸﾞ"
	xSql = xSql & ", SVJ_納品明細書.科目CD"

	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gjr200.xml"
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
	
%>
<script language="javascript">
<!--
	CommandRedrawOK(<%=Request("hidHakkoKbn")%>);
-->
</script>
<%
	'帳票表示HTMLの生成
	If bRunSuccess Then
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(False, agstrDateTime2)
		end if
		
		Call SendActiveXHTML_PDF(true,"opener.parent.fraMeisai.afPreview();")
	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()

end sub

%>
<script language="javascript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

-->
</script>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名      : asDisplayMsg()
'*  版数        : 001
'*  機能概要    : メッセージ表示HTML文作成
'*  引数        : apintMsgCd:メッセージCD
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2009/02/09 Ver 001 版数を001とする  by 土井
'************************************************************************
Dim apstrMsg
	
	select case apintMsgCd
		case 1
			apstrMsg = "検索データはありませんでした"
		case 99
			apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
		case 999
			apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select

	'☆☆☆　Satus表示　☆☆☆☆
	'call csSetPGSTATUS_F()
	'call csClsPGSTATUS()
	'☆☆☆　Satus表示　☆☆☆☆
%>
<script language="javascript">
<!--
	CommandRedrawOK(<%=Request("hidHakkoKbn")%>);
-->
</script>

<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET  %>">
</head>
	
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
			<center>
			<font color="red"><strong><%=apstrMsg%></strong></font>
<%
end sub
%>			</center>
		</td>
	</tr>
	</table>
</body>
<!-- Err.Number : <% =Err.Number %> -->
<!-- Err.Description : <% =Err.Description %> -->
</html>


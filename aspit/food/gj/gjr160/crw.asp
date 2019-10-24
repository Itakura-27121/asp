<%@ Language=VBScript %>
<% option explicit%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<%
Response.Buffer = TRUE 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
Dim agintError							'エラー処理コード
Dim aglngErrStep						'エラー箇所コード
Dim aglngErrNum							'エラーNO
Dim agStrErrDes							'エラーメッセージ(ASPのエラー)

'************************************************************************
'*  ファイル名　  : crw.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 納品明細書のプレビュー画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2006/01/26 Rev 6.1.28 新規作成 by 安倍
'************************************************************************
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

function asCloseWin()
{
    top.window.close();
}
function ajButtonOn(){
	parent.fraCommand.imgHakko.disabled=false;
	parent.fraCommand.imgHakko.src="images/preview.gif";
//	window.opener.parent.fraCommand.imgHakko.disabled=false;
//	window.opener.parent.fraCommand.imgHakko.src="images/preview.gif";
//	window.opener.parent.fraCommand.imgSaihakko.disabled=false;
//	window.opener.parent.fraCommand.imgSaihakko.src="images/saihakko.gif";
//	if (<%=Request("hidHakkoKbn")%> == 1){
//		window.opener.parent.fraMeisai.frmMeisai.btnUp(2).disabled=false;
//	}
}

//-->
</script>
<%

Dim xSQL
Dim apstrSessionID		'ｾｯｼｮﾝID
Dim apstrUserID			'ﾕｰｻﾞｰID
Dim apstrSysDate		'ｼｽﾃﾑ日付
Dim apintHakkoKbn		'発行区分
Dim agResWKTime
Dim apintGyoshaEigyoCd	'営業所CD

	call main
	call csClsPGSTATUS()	'異常終了時対応

Sub Main()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2006/01/26 Rev 6.1.28 新規作成 by 安倍
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub

	apcntStatus=20
	call csSetPGSTATUS_H()

	call afCreateWk
end sub

function afCreateWk()
'************************************************************************
'*  関数名　　: function afCreateWk() 
'*  版数　　　: 001
'*  機能概要　: WK作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2006/01/26 Rev 6.1.28 新規作成 by 安倍
'************************************************************************
Dim apintGyoshaCd		'業者CD
Dim apintKigyoCdF		'企業CD
Dim apstrDateF			'出荷日
Dim apintData			'仕入先選択データ
Dim apintMeisaiCnt		'仕入先件数
Dim apintTenpoCdF		'店舗CD
Dim apintSelKigyoCd		'企業CD
Dim apintSelTenpoCd		'店舗CD
Dim agstrsql            'SQL文
Dim apWhere


	On Error Resume Next

	'システム日付取得(yyyy/mm/dd hh:mm:dd)
	apstrSysDate = cfSetDatetime()

	'データベース接続
	call cfConnectDatabase

	apstrSessionID= Request("hidSessionId")		'ｾｯｼｮﾝID
	apintGyoshaCd = Request("hidGyoshaCd")		'業者コード
	apintHakkoKbn = Request("hidHakkoKbn")		'発行区分
	apstrUserID	  = Request("hidUserId")		'ﾕｰｻﾞｰID
	apintGyoshaEigyoCd = Request("hidGyoshaEigyoCd")
	apintSelKigyoCd	= Request("selKigyo")		'企業CD
	apintSelTenpoCd	= Request("selTenpo")		'店舗CD

	'操作監視履歴作成処理－検索実行時にログ作成
	agResWKTime = Format(Now,"yyyy/mm/dd") & " " & Format(Now,"hh:nn:ss")
	call cfSrchWriteLog(false,agResWKTime)

	call csSetPGSTATUS_Bar(1)

	'明細セット
	if (apintHakkoKbn="0") then
		'【発行】
		apstrDateF = cfFormatDate(Request("Taisho_Year"),Request("Taisho_Month"),Request("Taisho_Day"))
		apintData  = 0
		apintMeisaiCnt = 0						'明細件数
	else
		'【再発行】
		apstrDateF = Request("hidShukkabiF")				'出荷日FROM
		apintData  = replace(Request("chkSentaku"),",","")	'明細データ
		apintData  = replace(apintData," ","")
		apintMeisaiCnt = Request("hidMeisaiCnt")			'明細件数
	end if

	call csSetPGSTATUS_Bar(1)

	'----------
	'   定義
	'----------
	Dim intKigyoCd			'企業CD
	Dim intDenpyo			'伝票番号
	Dim numIdx				'ループカウンタ
	Dim numStart			'開始文字位置
	Dim ix					'ループカウンタ(文字型)
	Dim i
	Dim agstrWJUriDataTbl()	'ワークデータ保存配列
	Dim agintWJUriDataCnt	'ワークデータ保存配列・件数

	Dim lngKensuu			'INSERT件数
	Dim lngKensuuTotal

	'----------
	'   処理
	'----------
	'発行区分
	IF (apintHakkoKbn=0) then		'発行
		apWhere = " where S_売上伝票HF.仕入先CD = " & apintGyoshaCd
		apWhere = apWhere & "  and S_売上伝票HF.仕入先営業所CD = " & apintGyoshaEigyoCd
		if (apintSelKigyoCd<>"0") then
			apWhere = apWhere & " and S_売上伝票HF.企業CD = " & apintSelKigyoCd
		end if
		if (apintSelTenpoCd <> "NOSELECT") then
			apintSelTenpoCd = Replace(apintSelTenpoCd, "NOSELECT", "0")
			apWhere = apWhere & " and S_売上伝票HF.店舗CD in (" & apintSelTenpoCd & ") "
		end if

		xSQL = "insert into WJ_商品集約型納品明細 ( "
		xSQL = xSQL & " SESSIONID, 作成日時, 企業CD, 企業名称, 仕入先CD, 仕入先名称, 営業所CD, 営業所名称 "
		xSQL = xSQL & ", 伝票番号, 業者食材CD, 業者食材名称, 企業食材CD, 企業食材名称, 規格, 入数, 発注数量 "
		xSQL = xSQL & ", 発注単位, 出荷数量, 単価, 納品日, 金額 ) "
		xSQL = xSQL & " SELECT '" & apstrSessionID & "', '" & apstrSysDate
		xSQL = xSQL & "', S_売上伝票HF.企業CD, 企業略称, " & apintGyoshaCd & ", '" & Session("wk_ComName")
		xSQL = xSQL & "', " & apintGyoshaEigyoCd & ", '" & Session("wk_BrcName") & "', '0', S_売上伝票MF.業者食材CD, "
		xSQL = xSQL & " CASE WHEN S_売上伝票HF.出荷日 < VM_企業店舗食材.新仕入先開始日 THEN 業者食材名称 ELSE 新業者食材名称 END AS 業者食材名称 "
		xSQL = xSQL & " , S_売上伝票MF.企業食材CD, 企業食材名称 "
		xSQL = xSQL & " , CASE WHEN S_売上伝票HF.出荷日 < VM_企業店舗食材.新仕入先開始日 THEN 規格 ELSE 新規格 END as 規格 "
		xSQL = xSQL & " , CASE WHEN S_売上伝票HF.出荷日 < VM_企業店舗食材.新仕入先開始日 THEN 発注入数 ELSE 新発注入数 END as 入数 "
		xSQL = xSQL & " , sum(S_売上伝票MF.発注数量) "
		xSQL = xSQL & " , case when S_売上伝票HF.出荷日 < VM_企業店舗食材.新仕入先開始日 THEN "
		xSQL = xSQL & " W_発注単位.単位名称 ELSE W_新発注単位.単位名称 end as 単位名称 "
		xSQL = xSQL & " , sum(S_売上伝票MF.出荷数量 * CASE WHEN S_売上伝票HF.伝票区分 = 1 THEN -1 ELSE 1 END) as 出荷数量 "
		xSQL = xSQL & " , S_売上伝票MF.店舗売上単価, '" & apstrDateF & "' "
		xSQL = xSQL & "  ,sum(S_売上伝票MF.店舗売上金額 * CASE WHEN S_売上伝票HF.伝票区分 = 1 THEN -1 ELSE 1 END) as 金額 "
		xSQL = xSQL & " FROM ( SELECT * FROM S_売上伝票HF WHERE S_売上伝票HF.仕入先CD = " & apintGyoshaCd
		xSQL = xSQL & " and S_売上伝票HF.出荷日 = '" & apstrDateF &"') S_売上伝票HF  "
		xSQL = xSQL & " LEFT JOIN S_売上伝票MF ON "
		xSQL = xSQL & " S_売上伝票HF.企業CD = S_売上伝票MF.企業CD  "
		xSQL = xSQL & " AND S_売上伝票HF.企業伝票番号 = S_売上伝票MF.企業伝票番号  "
		xSQL = xSQL & " LEFT JOIN M_企業 ON "
		xSQL = xSQL & " S_売上伝票HF.企業CD = M_企業.企業CD "
		xSQL = xSQL & " LEFT JOIN VM_企業店舗食材 ON "
		xSQL = xSQL & " S_売上伝票HF.企業CD = VM_企業店舗食材.企業CD "
		xSQL = xSQL & " AND S_売上伝票HF.店舗CD = VM_企業店舗食材.店舗CD "
		xSQL = xSQL & " AND S_売上伝票MF.企業食材CD = VM_企業店舗食材.企業食材CD "
		xSQL = xSQL & " LEFT JOIN M_単位 W_発注単位 ON "
		xSQL = xSQL & " VM_企業店舗食材.発注単位 = W_発注単位.単位CD "
		xSQL = xSQL & " LEFT JOIN M_単位 W_新発注単位 ON "
		xSQL = xSQL & " VM_企業店舗食材.新発注単位 = W_新発注単位.単位CD "
		xSQL = xSQL & apWhere & " GROUP BY  "
		xSQL = xSQL & " S_売上伝票MF.企業食材CD , 企業食材名称, S_売上伝票MF.業者食材CD "
		xSQL = xSQL & " , S_売上伝票HF.企業CD , 企業略称, 業者食材名称, 規格, 発注入数, W_発注単位.単位名称 "
		xSQL = xSQL & " , CASE WHEN S_売上伝票HF.出荷日 < VM_企業店舗食材.新仕入先開始日 THEN 業者食材名称 ELSE 新業者食材名称 END "
		xSQL = xSQL & " , CASE WHEN S_売上伝票HF.出荷日 < VM_企業店舗食材.新仕入先開始日 THEN 規格 ELSE 新規格 END "
		xSQL = xSQL & " , CASE WHEN S_売上伝票HF.出荷日 < VM_企業店舗食材.新仕入先開始日 THEN 発注入数 ELSE 新発注入数 END "
		xSQL = xSQL & " , CASE WHEN S_売上伝票HF.出荷日 < VM_企業店舗食材.新仕入先開始日 THEN W_発注単位.単位名称 ELSE W_新発注単位.単位名称 END "
		xSQL = xSQL & " , S_売上伝票MF.店舗売上単価 "
		xSQL = xSQL & " ORDER BY "
		xSQL = xSQL & " S_売上伝票MF.業者食材CD, S_売上伝票MF.企業食材CD, S_売上伝票MF.店舗売上単価 "

		objConn.execute xSQL, lngKensuu
		if err<>0 then
			aglngErrStep = 1
			agintError = 99
			aglngErrNum = ERR.NUMBER
			agStrErrDes = ERR.DESCRIPTION

			call asDisplayMsg
			Call csInsLog(1,xSQL,0,aglngErrNum,agStrErrDes,FALSE)
			exit function
		end if

		if clng(lngKensuu)=0 then
			call cfSrchWriteEndLog(false,agResWKTime)
	
			agintError = 1
			call asDisplayMsg
			exit function
		end if		

		call csSetPGSTATUS_Bar(1)

'' 削除
''		'売上伝票（伝票発行区分）更新
''		xSQL = "UPDATE S_売上伝票HF "
''		xSQL = xSQL & "SET	S_売上伝票HF.伝票発行区分 = 1 "
''		xSQL = xSQL & "WHERE S_売上伝票HF.仕入先CD=" & apintGyoshaCd & " "
''		xSQL = xSQL & "AND   S_売上伝票HF.仕入先営業所CD=" & apintGyoshaEigyoCd & " "
''		if (apintSelKigyoCd<>"0") then
''			xSQL = xSQL & "AND S_売上伝票HF.企業CD = " & apintSelKigyoCd & " "
''		end if
''''		if (apintSelTenpoCd <> "NOSELECT") then
''''			xSQL = xSQL & "AND S_売上伝票HF.店舗CD in (" & apintSelTenpoCd & ") "
''''		end if
''''		xSQL = xSQL & "AND	 S_売上伝票HF.出荷日 = '" & apstrDateF & "' "
''''		xSQL = xSQL & "AND	 S_売上伝票HF.伝票発行区分=" & apintHakkoKbn & " "
''''
''''		objConn.execute xSQL
''''		if err<>0 then
''''			aglngErrStep = 3
''''			agintError = 99
''''			aglngErrNum = ERR.NUMBER
''''			agStrErrDes = ERR.DESCRIPTION
''''
''''			call asDisplayMsg
''''			Call csInsLog(1,xSQL,0,aglngErrNum,agStrErrDes,FALSE)
''''			exit function
''''		end if
''''
''''		call csSetPGSTATUS_Bar(1)
	ELSE	'再発行
''		numIdx = 1
''		numStart = 1
''		do WHILE numIdx <= clng(apintMeisaiCnt)
''			'企業CD・伝票番号を取得
''			intKigyoCd=mid(apintData,numStart,8)		'企業CD
''			intDenpyo =mid(apintData,numStart + 8,8)	'伝票番号
''
''			'ワークテーブル(売上ヘッダ情報抽出用)にデータ追加（売上伝票）
''			xSQL = "insert into WJ_商品集約型納品明細 ( "
''			xSQL = xSQL & " SESSIONID, 作成日時, 企業CD, 企業名称, 仕入先CD, 仕入先名称, 営業所CD, 営業所名称 "
''			xSQL = xSQL & ", 伝票番号, 業者食材CD, 業者食材名称, 企業食材CD, 企業食材名称, 規格, 入数, 発注数量 "
''			xSQL = xSQL & ", 発注単位, 出荷数量, 単価, 納品日, 金額 ) "
''			xSQL = xSQL & " SELECT '" & apstrSessionID & "', '" & apstrSysDate
''			xSQL = xSQL & "', S_売上伝票HF.企業CD, 企業略称, " & apintGyoshaCd & ", '" & Session("wk_ComName")
''			xSQL = xSQL & "', " & apintGyoshaEigyoCd & ", '" & Session("wk_BrcName") & "', '" & CLng(Trim(intDenpyo)) & "', S_売上伝票MF.業者食材CD, "
''			xSQL = xSQL & " CASE WHEN S_売上伝票HF.出荷日 < VM_企業店舗食材.新仕入先開始日 THEN 業者食材名称 ELSE 新業者食材名称 END AS 業者食材名称 "
''			xSQL = xSQL & " , S_売上伝票MF.企業食材CD, 企業食材名称 "
''			xSQL = xSQL & " , CASE WHEN S_売上伝票HF.出荷日 < VM_企業店舗食材.新仕入先開始日 THEN 規格 ELSE 新規格 END as 規格 "
''			xSQL = xSQL & " , CASE WHEN S_売上伝票HF.出荷日 < VM_企業店舗食材.新仕入先開始日 THEN 発注入数 ELSE 新発注入数 END as 入数 "
''			xSQL = xSQL & " , sum(S_売上伝票MF.発注数量) "
''			xSQL = xSQL & " , case when S_売上伝票HF.出荷日 < VM_企業店舗食材.新仕入先開始日 THEN "
''			xSQL = xSQL & " W_発注単位.単位名称 ELSE W_新発注単位.単位名称 end as 単位名称 "
''			xSQL = xSQL & " , sum(S_売上伝票MF.出荷数量 * CASE WHEN S_売上伝票HF.伝票区分 = 1 THEN -1 ELSE 1 END) as 出荷数量 "
''			xSQL = xSQL & " , S_売上伝票MF.店舗売上単価, '" & apstrDateF & "' "
''			xSQL = xSQL & "  ,sum(S_売上伝票MF.店舗売上金額 * CASE WHEN S_売上伝票HF.伝票区分 = 1 THEN -1 ELSE 1 END) as 金額 "
''			xSQL = xSQL & " FROM ( SELECT * FROM S_売上伝票HF WHERE S_売上伝票HF.仕入先CD = " & apintGyoshaCd
''			xSQL = xSQL & " and S_売上伝票HF.出荷日 = '" & apstrDateF &"') S_売上伝票HF  "
''			xSQL = xSQL & " LEFT JOIN S_売上伝票MF ON "
''			xSQL = xSQL & " S_売上伝票HF.企業CD = S_売上伝票MF.企業CD  "
''			xSQL = xSQL & " AND S_売上伝票HF.企業伝票番号 = S_売上伝票MF.企業伝票番号  "
''			xSQL = xSQL & " LEFT JOIN M_企業 ON "
''			xSQL = xSQL & " S_売上伝票HF.企業CD = M_企業.企業CD "
''			xSQL = xSQL & " LEFT JOIN VM_企業店舗食材 ON "
''			xSQL = xSQL & " S_売上伝票HF.企業CD = VM_企業店舗食材.企業CD "
''			xSQL = xSQL & " AND S_売上伝票HF.店舗CD = VM_企業店舗食材.店舗CD "
''			xSQL = xSQL & " AND S_売上伝票MF.企業食材CD = VM_企業店舗食材.企業食材CD "
''			xSQL = xSQL & " LEFT JOIN M_単位 W_発注単位 ON "
''			xSQL = xSQL & " VM_企業店舗食材.発注単位 = W_発注単位.単位CD "
''			xSQL = xSQL & " LEFT JOIN M_単位 W_新発注単位 ON "
''			xSQL = xSQL & " VM_企業店舗食材.新発注単位 = W_新発注単位.単位CD "
''			xSQL = xSQL & " WHERE S_売上伝票HF.企業CD = " & intKigyoCd & " "
''			xSQL = xSQL & " AND S_売上伝票HF.企業伝票番号 = " & intDenpyo 
''			xSQL = xSQL & " and S_売上伝票HF.仕入先CD = " & apintGyoshaCd
''			xSQL = xSQL & "  and S_売上伝票HF.仕入先営業所CD = " & apintGyoshaEigyoCd
''			xSQL = xSQL & " GROUP BY  "
''			xSQL = xSQL & " S_売上伝票MF.企業食材CD , 企業食材名称, S_売上伝票MF.業者食材CD "
''			xSQL = xSQL & " , S_売上伝票HF.企業CD , 企業略称, 業者食材名称, 規格, 発注入数, W_発注単位.単位名称 "
''			xSQL = xSQL & " , CASE WHEN S_売上伝票HF.出荷日 < VM_企業店舗食材.新仕入先開始日 THEN 業者食材名称 ELSE 新業者食材名称 END "
''			xSQL = xSQL & " , CASE WHEN S_売上伝票HF.出荷日 < VM_企業店舗食材.新仕入先開始日 THEN 規格 ELSE 新規格 END "
''			xSQL = xSQL & " , CASE WHEN S_売上伝票HF.出荷日 < VM_企業店舗食材.新仕入先開始日 THEN 発注入数 ELSE 新発注入数 END "
''			xSQL = xSQL & " , CASE WHEN S_売上伝票HF.出荷日 < VM_企業店舗食材.新仕入先開始日 THEN W_発注単位.単位名称 ELSE W_新発注単位.単位名称 END "
''			xSQL = xSQL & " , S_売上伝票MF.店舗売上単価 "
''			xSQL = xSQL & " ORDER BY "
''			xSQL = xSQL & " S_売上伝票MF.業者食材CD, S_売上伝票MF.企業食材CD, S_売上伝票MF.店舗売上単価 "
''	
''			objConn.execute xSQL, lngKensuu
''			if err<>0 then
''				aglngErrStep = 6
''				agintError = 99
''				aglngErrNum = ERR.NUMBER
''				agStrErrDes = ERR.DESCRIPTION
''
''				call asDisplayMsg
''				Call csInsLog(1,xSQL,0,aglngErrNum,agStrErrDes,FALSE)
''				exit function
''			end if
''
''			' INSERT件数をカウントアップ
''			lngKensuuTotal = lngKensuuTotal + lngKensuu
''			numIdx = numIdx + 1
''			numStart =  numStart + 16
''		loop
''
''		if clng(lngKensuuTotal)=0 then
''			call cfSrchWriteEndLog(false,agResWKTime)
''	
''			agintError = 1
''			call asDisplayMsg
''			exit function
''		end if		
''
''		call csSetPGSTATUS_Bar(1)
	END if

	call afOpenRpt
	
end function

function afOpenRpt()
'************************************************************************
'*  関数名　　: function afOpenRpt() 
'*  版数　　　: 001
'*  機能概要　: レポート表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2006/01/26 Rev 6.1.28 新規作成 by 安倍
'************************************************************************
Dim xSql 

On error Resume next
	call csSetPGSTATUS_Bar(1)

	xSql = " select 0 as 区分, 業者食材CD as ソート順, convert(varchar, 企業CD) + '0' as 改ページ, SESSIONID "
	xSql = xSql & "  , 作成日時, 企業CD, 企業名称, 仕入先CD, 仕入先名称, 営業所CD, 営業所名称, 業者食材CD as 食材CD "
	xSql = xSql & "  , 業者食材名称 as 食材名称, 規格, sum(入数) as 入数, sum(発注数量) as 発注数量, 発注単位 "
	xSql = xSql & "  , sum(出荷数量) as 出荷数量, 単価, sum(金額) as 金額, 納品日 "
	xSql = xSql & " from WJ_商品集約型納品明細 "
	xSql = xSql & " where SESSIONID = '" & apstrSessionID & "' and 作成日時 = '" & apstrSysDate & "' "
	xSql = xSql & " group by SESSIONID, 作成日時, 企業CD, 企業名称, 仕入先CD, 仕入先名称, 営業所CD, 営業所名称 "
	xSql = xSql & " , 業者食材CD, 業者食材名称, 規格, 発注単位, 単価, 納品日 "
	xSql = xSql & " union "
	xSql = xSql & " select 1 as 区分, 業者食材CD as ソート順, convert(varchar, 企業CD) + '1' as 改ページ, SESSIONID "
	xSql = xSql & "  , 作成日時, 企業CD, 企業名称, 仕入先CD, 仕入先名称, 営業所CD, 営業所名称, 企業食材CD as 食材CD "
	xSql = xSql & "  , 企業食材名称 as 食材名称, 規格, sum(入数) as 入数, sum(発注数量) as 発注数量, 発注単位 "
	xSql = xSql & "  , sum(出荷数量) as 出荷数量, 単価, sum(金額) as 金額, 納品日 "
	xSql = xSql & " from WJ_商品集約型納品明細 "
	xSql = xSql & " where SESSIONID = '" & apstrSessionID & "' and 作成日時 = '" & apstrSysDate & "' "
	xSql = xSql & " group by SESSIONID, 作成日時, 企業CD, 企業名称, 仕入先CD, 仕入先名称, 営業所CD, 営業所名称 "
	xSql = xSql & " , 業者食材CD, 企業食材CD, 企業食材名称, 規格, 発注単位, 単価, 納品日 "
	xSql = xSql & " order by 区分, 企業CD, ソート順, 単価 "

	'ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ作成
	Set rptServer = server.CreateObject(AR2_COMMON & ".RptServer")

	'デバッグ用のログを出力します。
	rptServer.Debugging = false
	rptServer.RPXName = ("gjr160.rpx")
	rptServer.SQL=xSql
	rptServer.CommandTime = RPT_TIMEOUT
	rptServer.RptPath = RPT_OUTPUT_PATH
	rptServer.RpxPath = RPX_PATH
	rptServer.ConnectString = DB_CONNECTSTRING_ARPT
	'ﾊﾟﾗﾒｰﾀ指定(ﾍﾟｰｼﾞ・日付・時間・指定日・日付指定・出力区分)
	rptServer.PagePtn = Request("hidPage")
	rptServer.DatePtn = Request("hidDate")
	rptServer.TimePtn = Request("hidTime")
	'WebサーバーにRDFファイルを保存し、ファイル名を取得します。
	fname = rptServer.SaveToRDFFile()

	call csSetPGSTATUS_F()
	call csClsPGSTATUS()

%>
<script language="javascript">
<!--
ajButtonOn();
//-->
</script>
<%

	If  fname<>""  Then ' 成功
		'ActiveX Controlのコードを作成します。
		Call SendActiveXHTML(false,"parent.fraCommand.afFrmInfo(0)")
		call cfSrchWriteEndLog(false,agResWKTime)
	Else '<!-- rptServer.RunReport() 失敗 -->
		Call SendRunReportError()
	End If

	Set rptServer = Nothing

	Call CloseAndCleanup()

    'データベース接続解除
	call cfCloseDatabase

end function

%>

<%
Sub asDisplayMsg()
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2006/01/26 Rev 6.1.28 新規作成 by 安倍
'************************************************************************
	Dim apstrMsg
	Dim apintHakkoKbn		'発行区分

	apintHakkoKbn = Request("hidHakkoKbn")		'発行区分

	select case agintError
	case 1
		apstrMsg = "該当データはありませんでした"
	case 99
		apstrMsg = "処理がタイムアウトになりました</br>時間をおいて再度実行してください"

		call csInsErrLog(3,err.Description & " ERR箇所" & aglngErrStep)
	end select	

	call csSetPGSTATUS_F()
	call csClsPGSTATUS()

	'データベース接続解除
	call cfCloseDatabase

	%>
	
	<body onload="ajButtonOn()">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong><%=apstrMsg%></strong></font><p>
				<form target="RptFrame" id=form1 name=form1>
<!--				<input type="button" value="閉じる" style="HEIGHT: 25px; WIDTH: 80px" id="button1" name="button1" onclick="asCloseWin();"> -->
				</form>
				</center></td></tr>
		</table>
	</body>
	
	</html>
	<% 

End sub
%>

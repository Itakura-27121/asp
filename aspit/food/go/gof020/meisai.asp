<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : 明細画面を表示
'*  備考        :
'*  更新履歴    : 2001/02/20 Ver 001 版数を001とする  by t.tanaka
'*              : 2010/12/03 Rev 10.12.3 入金予定残不具合対応 by M.Iiduka
'*              : Rev 16.6.22 入金金額/振込手数料/調整金額を空にすると入金予定残額が計算できない不具合対応 by 森川
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'*              : Rev 22.1.7   No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
Dim apintKensu				'検索結果の1ページ表示件数
Dim apintSerchHoukou		'検索方向(前のデータ・次のデータ)
Dim apintRecNum				'レコードナンバー
Dim aplngRecCnt
Dim apPhaseFlg

Dim aplngTotalCnt			'検索データ総数
Dim apstrMstData()			'検索結果データ
Dim apResult				'検索結果フラグ
Dim aplngTotalCnt2			'検索データ総数2
Dim apstrMstData2()			'検索結果データ2

Dim apSakuseiTime			'作成時間
Dim aplngKigyoCd			'企業CD
Dim aplngOwnerKigyoCd		'ｵｰﾅｰ企業CD
Dim apStrYear
Dim apStrMonth
Dim apStrDay
Dim apNyukinYoteiDay		'入金予定日
Dim apNyukinKingaku			'入金金額
Dim apFurikomiTesuryo		'振込手数料
Dim apChoseKingaku			'調整金額

%>

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<%=GO_STYLESHEET%>">
</HEAD>

<script Language="JavaScript">
<!--
history.forward(); //ブラウザの戻るボタンを無効化

//検索実行後のコマンド画面の変更処理(検索データ有り)
function CommandRedrawOK()
{
	parent.fraCommand.document.imgKensaku.src="../images/kensakukaishi.gif";
	parent.fraCommand.document.imgKensaku.removeAttribute("disabled");
	parent.fraCommand.document.imgKousin.src="../images/koushin.gif";
	parent.fraCommand.document.imgKousin.removeAttribute("disabled");
}
//検索実行後のコマンド画面の変更処理(検索データ無し)
function CommandRedrawNone()
{
	parent.fraCommand.document.imgKensaku.src="../images/kensakukaishi.gif";
	parent.fraCommand.document.imgKensaku.removeAttribute("disabled");
	parent.fraCommand.document.imgKousin.src="../images/koushin_disable.gif";
	parent.fraCommand.document.imgKousin.setAttribute("disabled", true);
}

//-->
</script>

<%	'メイン
	call asMain

sub asMain()
'************************************************************************
'*  関数名　　: Sub Main() 
'*  版数　　　: 001
'*  機能概要　: メイン
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/01/18 Ver 001 by 元野
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub

	'データベース接続
	if not(cfConnectDatabase) then
		call asErrorHTML_DATA(99)
		exit sub
	end if
	
	'変数にセット
	Call asDataSet
			
	Select Case apPhaseFlg

		Case 1
			'明細表示
			Call asGetData
		Case 2
			'明細ページの移動
			If (asWk_Koushin) Then
				Call asEditMeisai
			End If
		Case 3
			'マスタ更新処理
			If (asWk_Koushin) Then
				If (asKoushin) Then
					Call asEditEndHTML
				End If	
			End If			
	End Select	
	
	'データベース接続解除
	Call cfCloseDatabase
End sub
%>

<%
Sub asDataSet()
'************************************************************************
'*  関数名　　: Sub asDataSet() 
'*  版数　　　: 001
'*  機能概要　: 変数に項目の値をセットする
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  　　　　　: 2006/08/02 Ver 001 DL/UL機能の追加  by t.tanaka
'************************************************************************
	
	'作成時間
	if Request("hidSakuseiTime") = "" Then
		apSakuseiTime = cfSetDatetime() 
	Else
		apSakuseiTime = Request("hidSakuseiTime")
	End If
	
	'FCｵｰﾅｰ企業CD
	aplngOwnerKigyoCd = Request("selKigyo")
	
	'入金予定日
	apStrYear = Request("hidStrYear")
	apStrMonth = Request("hidStrMonth")
	apStrDay = Request("hidStrDay")
	apNyukinYoteiDay = Request("hidStrYear") & "/" & Request("hidStrMonth") & "/" & Request("hidStrDay")
	
	'ﾌｪｲｽﾞ
	apPhaseFlg = Request("hidPhaseFlg")
	
	'ﾚｺｰﾄﾞ開始位置
	apintRecNum = Request("hidRcdNumber")
	
	'1：次のデータ　2：前のデータ
	apintSerchHoukou = Request("hidKensakuHoukou")
	
	'企業コード
	aplngKigyoCd = Session("wk_ComCD")
	
	'表示件数
	apintKensu = Request("selHyoujiKensuList")
	
	'入金金額
	apNyukinKingaku = Request("txtNyukinKingaku")
	
	'振込手数料
	apFurikomiTesuryo = Request("txtFurikomiTesuryo")
	
	'調整金額
	apChoseKingaku = Request("txtChoseKingaku")
End sub
%>

<%
function asWk_Koushin
	Dim xTemp
	Dim xOwnerKigyoCd
	Dim xNyukinKingaku
	Dim xFurikomiTesuryo
	Dim xChoseKingaku
	Dim xNyukinYoteiGaku
	Dim xIdx
	Dim xJdx
	Dim aplngRecCnt

	On Error Resume Next
	asWk_Koushin=false

	objConn.BeginTrans

	' ｵｰﾅｰ企業CDの文字列を作成
	xOwnerKigyoCd = Split(Request("hidOwnerKigyoCd"), ",")
	xNyukinKingaku = Split(Request("hidNyukinKingaku"), ",")
	xFurikomiTesuryo = Split(Request("hidFurikomiTesuryo"), ",")
	xChoseKingaku = Split(Request("hidChoseKingaku"), ",")
	xNyukinYoteiGaku = Split(Request("hidNyukinYoteiGaku"), ",")
	'明細データ１件かつカロリーがNULLのとき
	If (UBound(xOwnerKigyoCd)) = 0 Then
	
		xStr = " UPDATE WO_入金"
		xStr = xStr & " SET 入金金額 = " & xNyukinKingaku(0)
		xStr = xStr & ", 振込手数料 = " & xFurikomiTesuryo(0)
		xStr = xStr & ", 調整金額 = " & xChoseKingaku(0)
		xStr = xStr & ", 入金予定残額 = " & xNyukinYoteiGaku(0)		
		xStr = xStr & " WHERE FCｵｰﾅｰ企業CD = " & xOwnerKigyoCd(0)
		xStr = xStr & " AND 入金日付 = '" & apNyukinYoteiDay & "'"
		xStr = xStr & " AND SESSIONID = '" & Session.SessionID & "'"
		xStr = xStr & " AND 作成日時 = '" & apSakuseiTime & "'"
							
		'直前までに発生しているエラーをクリア
		on error goto 0
		objConn.execute xStr, aplngRecCnt
		If ERR.NUMBER = 0 Then
			'ｴﾗｰﾛｸﾞ
			Call csInsLog(0,xStr,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		Else
			'ｴﾗｰﾛｸﾞ
			Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			objConn.RollbackTrans
			Call asDispHtml(99)
			Exit Function
		End If
	Else
		'O_入金にデータ登録
		For xJdx = 0 To UBound(xOwnerKigyoCd)

			If Trim(xNyukinKingaku(xJdx)) = "" Then
				xNyukinKingaku(xJdx) = "0"
			End If

			If Trim(xFurikomiTesuryo(xJdx)) = "" Then
				xFurikomiTesuryo(xJdx) = "0"
			End If	

			If Trim(xChoseKingaku(xJdx)) = "" Then
				xChoseKingaku(xJdx) = "0"
			End If	
			xStr = " UPDATE WO_入金"
			xStr = xStr & " SET 入金金額 = " & xNyukinKingaku(xJdx)
			xStr = xStr & ", 振込手数料 = " & xFurikomiTesuryo(xJdx)
			xStr = xStr & ", 調整金額 = " & xChoseKingaku(xJdx)
			xStr = xStr & ", 入金予定残額 = " & xNyukinYoteiGaku(xJdx)
			xStr = xStr & " WHERE FCｵｰﾅｰ企業CD = " & xOwnerKigyoCd(xJdx)
			xStr = xStr & " AND 入金日付 = '" & apNyukinYoteiDay & "'"
			xStr = xStr & " AND SESSIONID = '" & Session.SessionID & "'"
			xStr = xStr & " AND 作成日時 = '" & apSakuseiTime & "'"
			
			' 直前までに発生しているエラーをクリア
			on error goto 0
			objConn.execute xStr, aplngRecCnt
			If ERR.NUMBER = 0 Then
				'ｴﾗｰﾛｸﾞ
				Call csInsLog(0,xStr,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			Else
				'ｴﾗｰﾛｸﾞ
				Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				objConn.RollbackTrans
				Call asDispHtml(99)
				Exit Function
			End If
		Next
	End If
	
	objConn.CommitTrans

	asWk_Koushin=true
	
end function
%>

<%
Function asKoushin()
'************************************************************************
'*  関数名　　: Function asKoushin() 
'*  版数　　　: 001
'*  機能概要　: データ更新
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/08/02 Rev6.7.19 新規作成 by t.tanaka
'************************************************************************
	Dim xTemp
	Dim xKigyoShokuzaiCd
	Dim xGyoshaShokuzaiCd
	Dim xKcal
	Dim xKanzanKesu
	Dim xIdx
	Dim xJdx
	Dim aplngRecCnt
	Dim apintTyori
	Dim apintYusen

	On Error Resume Next
	asKoushin=false

	objConn.BeginTrans

	xStr = " SELECT 企業CD, FCｵｰﾅｰ企業CD, 入金日付"
	xStr = xStr & " FROM WO_入金"
	xStr = xStr & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xStr = xStr & " AND 作成日時 = '" & apSakuseiTime & "'"
	xStr = xStr & " AND 締区分 = 0"
	
	apResult = cfMkArraySearchData(xStr, aplngTotalCnt, apstrMstData, false)
	
	Select Case apResult
		Case SQL_NG
			call asErrorHTML_DATA(SQL_NG)
			exit function
		Case SQL_SUCCESS
	End Select
		
	For xIdx=0 To aplngTotalCnt-1
		'O_入金から対象データを削除
		xStr = "DELETE FROM O_入金"
		xStr = xStr & " WHERE 企業CD = " & apstrMstData(0,xIdx)
		xStr = xStr & " AND FCｵｰﾅｰ企業CD = '" & apstrMstData(1,xIdx) & "'"
		xStr = xStr & " AND 入金日付 = '" & apstrMstData(2,xIdx) & "'"
		
		' 直前までに発生しているエラーをクリア
		on error goto 0
		objConn.execute xStr ,aplngRecCnt
		If ERR.NUMBER = 0 Then
			'ﾛｸﾞ
			Call asInsLog(0,xStr,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		Else
			'ｴﾗｰﾛｸﾞ
			Call asInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			objConn.RollbackTrans
			Call asDispHtml(99)
			Exit Function
		End If
	Next
	
	'WO_入金にデータ登録
	xStr = ""
	xStr = " SELECT 企業CD, FCｵｰﾅｰ企業CD, 入金日付, 入金金額, 振込手数料, 調整金額"
	xStr = xStr & " FROM WO_入金"
	xStr = xStr & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xStr = xStr & " AND 作成日時 = '" & apSakuseiTime & "'"
	xStr = xStr & " AND 締区分 = 0"
	xStr = xStr & " AND (入金金額 <> 0"
	xStr = xStr & " OR 振込手数料 <> 0"
	xStr = xStr & " OR 調整金額 <> 0)"
	
	apResult = cfMkArraySearchData(xStr, aplngTotalCnt, apstrMstData, false)
	
	Select Case apResult
		Case SQL_NG
			call asErrorHTML_DATA(SQL_NG)
			exit function
		Case SQL_SUCCESS
	End Select
			
	For xIdx=0 To aplngTotalCnt-1
		xStr = ""
		xStr = " INSERT INTO O_入金(企業CD, FCｵｰﾅｰ企業CD, 入金日付, 入金金額, 振込手数料, 調整金額, ﾕｰｻﾞID, 更新日付)"
		xStr = xStr & " VALUES(" & apstrMstData(0,xIdx) & " ," & apstrMstData(1,xIdx) & ",'" & apstrMstData(2,xIdx) & "'"
		xStr = xStr & " ," & apstrMstData(3,xIdx) & "," & apstrMstData(4,xIdx) & "," & apstrMstData(5,xIdx)
		xStr = xStr & ",'" & Session("LogonID") & "','" & cfSetDatetime() & "')"
		
		' 直前までに発生しているエラーをクリア
		on error goto 0
		objConn.execute xStr, aplngRecCnt
		If ERR.NUMBER = 0 Then
			'ｴﾗｰﾛｸﾞ
			Call asInsLog(0,xStr,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		Else
			'ｴﾗｰﾛｸﾞ
			Call asInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			objConn.RollbackTrans
			Call asDispHtml(99)
			Exit Function
		End If
	Next
	
	objConn.CommitTrans

	asKoushin=true
	
End function
%>

<%
Sub asInsLog(apSyoriKbn,Byval apstrSQL,aplngRecCnt,apstrStatus,apstrMSG,apbolDbCon)
'*******************************************************************************************************************
'*  関数名　　: function asInsLog()
'*  版数　　　: 001
'*  機能概要　: ログを書き込む
'*  引数　　　: apSyoriKbn	処理区分(IN)  0=参照,1=登録・更新・削除
'*  　　　　　: apstrSQL	実行SQL文(IN)
'*      　　　: aplngRecCnt	実行レコード数(IN)
'*      　　　: apstrStatus	実行結果(ERR.NUMBER)
'*      　　　: apstrMSG	実行結果(ERR.DESCRIPTION)
'*      　　　: apbolDbCon	True=データベース接続解除あり, False=なし(IN)
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2001/03/15 Ver 001 版数を001とする  by 山口
'*		     : 2001/04/03 Ver 002 SQL2000BYTEで切り捨て by 山村
'*		     : 2006/08/02 Ver 003 データベース接続選択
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
							& aplngRecCnt & ",'" _
							& cfSetDatetime() & "')"
	
	logConnect.execute(apstrMakeSQL)
	
	'データベース接続解除
	if apbolDbCon = True then call cfCloseDatabase
	
	if err<>0 then
		On error goto 0
	end if

End Sub 
%>

<%
Sub asGetData()
'************************************************************************
'*  関数名　　: Sub asGetData()
'*  版数　　　: 002
'*  機能概要　: 明細表示のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/23 Ver 001 版数を001とする  by t.tanaka
'*  　　　　　: 2010/12/03 Rev 10.12.3 入金予定残不具合対応 by M.Iiduka
'************************************************************************
Dim xOwnerKigyoCd
Dim xYoteKingaku
Dim xYoteKingaku2
Dim xArrayTable()
Dim xAyyayCnt
Dim xSeikyuSimuDay
Dim xIndx
Dim xResult

    'SQL作成
    xStr = ""
    xStr = xStr & " INSERT INTO WO_入金"
    xStr = xStr & " SELECT '" & Session.SessionID & "' AS SESSIONID"
    xStr = xStr & " ,'" & apSakuseiTime & "' AS 作成日時"
    xStr = xStr & " ,M_FCｼﾞｰ企業.企業CD AS 企業CD"
    xStr = xStr & " ,M_FCｼﾞｰ企業.FCｵｰﾅｰ企業CD AS FCｵｰﾅｰ企業CD"
    xStr = xStr & " ,M_企業.企業略称 AS 企業名"
    xStr = xStr & " ,'" & apNyukinYoteiDay & "' AS 入金日付"
    xStr = xStr & " ,0 AS 入金予定残額"
    xStr = xStr & " ,CASE WHEN O_入金.入金金額 IS NULL THEN 0 ELSE O_入金.入金金額 END AS 入金金額"
    xStr = xStr & " ,CASE WHEN O_入金.振込手数料 IS NULL THEN 0 ELSE O_入金.振込手数料 END AS 振込手数料"
    xStr = xStr & " ,CASE WHEN O_入金.調整金額 IS NULL THEN 0 ELSE O_入金.調整金額 END AS 調整金額"
    xStr = xStr & " ,CASE WHEN O_FC請求書.請求締日>='" & apNyukinYoteiDay & "' THEN 1 ELSE 0 END AS 締区分"
    xStr = xStr & " ,CASE WHEN O_入金.入金金額 IS NULL THEN 0 ELSE O_入金.入金金額 END AS 入金予定額合計"
    xStr = xStr & " ,'" & Session("LogonID") & "' AS ﾕｰｻﾞID"
    xStr = xStr & " ,'" & cfSetDatetime() & "' AS 更新日付"
    xStr = xStr & " FROM"
    xStr = xStr & " (SELECT M_店舗.企業CD AS 企業CD ,M_店舗.FCｵｰﾅｰ企業CD AS FCｵｰﾅｰ企業CD"
    xStr = xStr & " FROM M_店舗 LEFT JOIN M_企業"
    xStr = xStr & " ON M_店舗.FCｵｰﾅｰ企業CD =  M_企業.企業CD"
    xStr = xStr & " WHERE M_店舗.企業CD = " & aplngKigyoCd
    xStr = xStr & " AND FCｵｰﾅｰ企業CD <> 0"
    xStr = xStr & " UNION"
    xStr = xStr & " SELECT M_店舗.FCｻﾞｰ企業CD AS 企業CD ,M_店舗.企業CD AS FCｵｰﾅｰ企業CD"
    xStr = xStr & " FROM M_店舗 LEFT JOIN M_企業"
    xStr = xStr & " ON M_店舗.企業CD =  M_企業.企業CD"
    xStr = xStr & " WHERE FCｻﾞｰ企業CD = " & aplngKigyoCd
    xStr = xStr & " ) AS M_FCｼﾞｰ企業"
    xStr = xStr & " LEFT JOIN M_企業"
    xStr = xStr & " ON M_FCｼﾞｰ企業.FCｵｰﾅｰ企業CD = M_企業.企業CD"
    xStr = xStr & " LEFT JOIN (SELECT * FROM O_入金 WHERE O_入金.入金日付 = '" & apNyukinYoteiDay & "') AS O_入金"
    xStr = xStr & " ON M_FCｼﾞｰ企業.企業CD = O_入金.企業CD"
    xStr = xStr & " AND M_FCｼﾞｰ企業.FCｵｰﾅｰ企業CD = O_入金.FCｵｰﾅｰ企業CD"
    xStr = xStr & " LEFT JOIN (SELECT 企業CD, FCｵｰﾅｰ企業CD, Max(請求締日) AS 請求締日 FROM O_FC請求書 WHERE 締区分=1 GROUP BY 企業CD, FCｵｰﾅｰ企業CD) AS O_FC請求書"
    xStr = xStr & " ON M_FCｼﾞｰ企業.企業CD = O_FC請求書.企業CD"
    xStr = xStr & " AND M_FCｼﾞｰ企業.FCｵｰﾅｰ企業CD = O_FC請求書.FCｵｰﾅｰ企業CD"
    xStr = xStr & " LEFT JOIN M_FC管理"
    xStr = xStr & " ON M_FCｼﾞｰ企業.企業CD = M_FC管理.企業CD"
    xStr = xStr & " AND M_FCｼﾞｰ企業.FCｵｰﾅｰ企業CD = M_FC管理.FCｵｰﾅｰ企業CD"
    
	xStr = xStr & " WHERE M_FC管理.企業CD IS NOT NULL"
	
    '検索条件
    xOwnerKigyoCd = split(aplngOwnerKigyoCd,",")
    
    if xOwnerKigyoCd(0) <> "NOSELECT" Then
		xStr = xStr & " AND M_FCｼﾞｰ企業.FCｵｰﾅｰ企業CD IN (" & aplngOwnerKigyoCd & ")"
    end if

	'直前までに発生しているエラーをクリア
	on error goto 0
	objConn.execute xStr, aplngRecCnt
	If ERR.NUMBER = 0 Then
		'ｴﾗｰﾛｸﾞ
'		Call csInsLog(0,xStr,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	Else
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
'		objConn.RollbackTrans
		Call asDispHtml(99)
		Exit sub
	End If
		
	'入金予定額の計算
	xStr = ""
	xStr = xStr & " SELECT 企業CD, FCｵｰﾅｰ企業CD, 請求ｻｲﾄ , 締日 FROM M_FC管理"
	xStr = xStr & " WHERE 企業CD = " & aplngKigyoCd
	
    if xOwnerKigyoCd(0) <> "NOSELECT" Then
		xStr = xStr & " AND FCｵｰﾅｰ企業CD IN (" & aplngOwnerKigyoCd & ")"
    end if
    
	apResult = cfMkArraySearchData(xStr, aplngTotalCnt, apstrMstData, false)
	
	Select Case apResult
		Case SQL_NG
			call asErrorHTML_DATA(SQL_NG)
			exit sub
		Case SQL_SUCCESS
	End Select
	
	if aplngTotalCnt<>0 then
	
	for xIndx=0 to Ubound(apstrMstData,2)
		xYoteKingaku=0
		xYoteKingaku2=0
	
		xStr = ""
		xStr = xStr & " SELECT TOP 1 (今回請求額合計 + 前回残高) AS 今回残高, 請求締日"
		xStr = xStr & " FROM O_FC請求書"
		xStr = xStr & " WHERE 企業CD=" & aplngKigyoCd
		xStr = xStr & " AND FCｵｰﾅｰ企業CD =" &  apstrMstData(1,xIndx)
		xStr = xStr & " AND 請求締日 <= '" & LEFT(FORMAT(DateAdd("m",Cint(apstrMstData(2,xIndx))*-1,apNyukinYoteiDay),"yyyy/mm/dd"),8) & cfZeroFmt(apstrMstData(3,xIndx),2) & "'"
		xStr = xStr & " ORDER BY 請求締日 DESC"

		apResult = cfMkArraySearchData(xStr, xAyyayCnt, xArrayTable, false)
'		apResult = cfGetSearchData(xStr, xYoteKingaku, false)

		Select Case apResult
			Case SQL_NG
				call asErrorHTML_DATA(SQL_NG)
				exit sub
			Case SQL_SUCCESS
				xYoteKingaku = xArrayTable(0,0)
				xSeikyuSimuDay = xArrayTable(1,0)
				
				'マイナス１ヶ月
				xSeikyuSimuDay = left(xSeikyuSimuDay,4) & "/" & right("00" & CStr(CInt(right(left(xSeikyuSimuDay,7),2)) - 1),2) & "/" & right(xSeikyuSimuDay,2)
				
		End Select

		xStr = ""
		xStr = xStr & " SELECT SUM(入金金額 + 振込手数料 + 調整金額) AS 入金金額"
		xStr = xStr & " FROM O_入金"
		xStr = xStr & " WHERE 企業CD=" & aplngKigyoCd
		xStr = xStr & " AND FCｵｰﾅｰ企業CD =" &  apstrMstData(1,xIndx)
		xStr = xStr & " AND 入金日付 > '" & xSeikyuSimuDay & "'"		
		xStr = xStr & " AND 入金日付 <= '" & apNyukinYoteiDay & "'"
		
		apResult = cfGetSearchData(xStr, xYoteKingaku2, false)
		
		Select Case apResult
			Case SQL_NG
				call asErrorHTML_DATA(SQL_NG)
				exit sub
			
			Case SQL_SUCCESS
		End Select

		if isnull(xYoteKingaku) then
			xYoteKingaku = 0
		end if
		if isnull(xYoteKingaku2) then
			xYoteKingaku2 = 0
		end if
		
		xYoteKingaku = Clng(xYoteKingaku) - Clng(xYoteKingaku2)
	
		xStr = ""
		xStr = xStr & " UPDATE WO_入金"
		xStr = xStr & " SET 入金予定残額 = " & xYoteKingaku
		xStr = xStr & " ,入金予定額合計 = 入金金額 + 振込手数料 + 調整金額 + " & xYoteKingaku
		xStr = xStr & " WHERE SESSIONID = '" & Session.SessionID & "'"
		xStr = xStr & " AND 作成日時 = '" & apSakuseiTime & "'"
		xStr = xStr & " AND 企業CD = " & aplngKigyoCd
		xStr = xStr & " AND FCｵｰﾅｰ企業CD = " & apstrMstData(1,xIndx)
		
		'直前までに発生しているエラーをクリア
		on error goto 0
		objConn.execute xStr, aplngRecCnt
		If ERR.NUMBER = 0 Then
			'ｴﾗｰﾛｸﾞ
'			Call csInsLog(0,xStr,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		Else
			'ｴﾗｰﾛｸﾞ
			Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
'			objConn.RollbackTrans
			Call asDispHtml(99)
			Exit sub
		End If
	Next
end if

    '初回なので0を渡す
    apintSerchHoukou = 0

    Call asEditMeisai
End Sub
%>

<%
'明細に表示するデータの格納
Sub asEditMeisai

	xStr = " SELECT SESSIONID, 作成日時, 企業CD, FCｵｰﾅｰ企業CD, 企業名, 入金日付, 入金予定残額" & _
		   " , 入金金額, 振込手数料, 調整金額, 締区分, 入金予定額合計, ﾕｰｻﾞID, 更新日付" & _
		   " FROM WO_入金" & _
		   " WHERE SESSIONID = '" & Session.SessionID & "'" & _
		   " AND 作成日時 = '" & apSakuseiTime & "'" & _
		   " ORDER BY FCｵｰﾅｰ企業CD"	
		
	'検索結果を配列に格納
	apResult = cfMkSearchTbl(xStr,apintSerchHoukou,Cint(apintKensu),apintRecNum,aplngTotalCnt,apstrMstData,false)

	select case apResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML_DATA(SQL_DATA_NONE)
		exit sub
	case SQL_NG
	'エラー
		call asErrorHTML_DATA(SQL_NG)
		exit sub
	case else
	'HTML文作成
		'明細作成
		call asEditHTML
	end select	
End Sub
%>
<%
Sub asEditHTML()
'************************************************************************
'*  関数名      : Sub asEditHTML() 
'*  機能概要    : 検索データ表示HTML文作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2006/08/17 Ver 001 版数を001とする  by t.tanaka
'*              : Rev 16.6.22 入金金額/振込手数料/調整金額を空にすると入金予定残額が計算できない不具合対応 by 森川
'*              : Rev 22.1.7   No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
Dim xIdx
Dim xButtonBack
Dim xButtonNext
Const COL_MENUCD=0
Const COL_MENUNM=1
Const COL_BAIKA=4
Const COL_GENKA=2
Const COL_GENKARATE=5
Const COL_Recipe=3
Const COL_DATE=6
'HTML作成
%>
<BODY onload="CommandRedrawOK();">
<DIV id="Layer_Buttom" style="position:absolute; z-index:1;top:10px;overflow:hidden;">
	<!--<DIV id="Layer_Buttom" style="position:absolute; z-index:1;top:10px;overflow: hidden;">-->
	<TABLE ALIGN="center" WIDTH="600px">
		<TR><TD ALIGN="right"><input type="button" value="入金予定残額反映" style="height:26px;"onclick="asKingakuCopy();"></TD></TR></TABLE>
	<!--ボタン・件数部-->
	<TABLE ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" WIDTH="950px" height="100%">
		<TR><TD>
			<!--改ページボタン表示判別-->
			<%select case apResult
			case BUTTON_NONE
			'ボタン無し
				xButtonBack="&nbsp;"
				xButtonNext="&nbsp;"
			case BUTTON_NEXT
			'次へボタン
				xButtonBack="&nbsp;"
				xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='if(afCheckData() == true){frmAction.hidKensakuHoukou.value=1;frmAction.hidPhaseFlg.value=2;frmAction.submit();}'>"
			case BUTTON_BACK
			'前へボタン
				xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='if(afCheckData() == true){frmAction.hidKensakuHoukou.value=2;frmAction.hidPhaseFlg.value=2;frmAction.submit();}'>"
				xButtonNext="&nbsp;"
			case BUTTON_BOTH
			'両ボタン
				xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='if(afCheckData() == true){frmAction.hidKensakuHoukou.value=2;frmAction.hidPhaseFlg.value=2;frmAction.submit();}'>"
				xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='if(afCheckData() == true){frmAction.hidKensakuHoukou.value=1;frmAction.hidPhaseFlg.value=2;frmAction.submit();}'>"
			end select%>

	<!-- ボタン表示(ボタン全使用可) -->
	<TABLE ALIGN="center" WIDTH="950px" BORDER="0" CELLSPACING="1" CELLPADDING="1">
<!--		<DIV id="Layer_Buttom" style="position:absolute; width:950px; height:80%; z-index:1; left:5px; top: 5px;overflow: auto;">-->
		<TD width="30%" align="right"><%=xButtonBack%></TD>
		<TD NOWRAP align="center" width="40%">
		<TABLE align="center" border="1" cellPadding="1" cellSpacing="1" width="100%">
			<TR>
				<TD NOWRAP bgcolor="<% = GO_TABLE_TITLE %>" height="21px" align="center">
					<FONT color="white">件数：</FONT>
					<FONT color="white"><STRONG><% = aplngTotalCnt %></STRONG></FONT>
					<FONT color="white">件（</FONT>
					<select name="selPage" style="WIDTH: 45px" onchange="if(afCheckData() == true){MovePage(this.value);}">
					<%for xIdx=1 to (clng(aplngTotalCnt)+clng(apintKensu)-1)\clng(apintKensu)
						if xIdx = clng(apintRecNum)/clng(apintKensu)+1 then%>
							<option value="<%=xIdx%>" selected><%=xIdx%></option>
						<%else%>
							<option value="<%=xIdx%>"><%=xIdx%></option>
						<%end if
					next%></select>
					<FONT color="white"> / <% = (clng(aplngTotalCnt)+clng(apintKensu)-1)\clng(apintKensu) %>ページ）
					</FONT></TD></TR></TABLE></DIV>
			<TD align="left" width="33%"><%=xButtonNext%></TD></TR></TABLE>
	<TABLE ALIGN="center" WIDTH="600px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<%=GO_TABLE_BORDERCOLOR%>" bordercolordark="<%=GO_TABLE_BORDERCOLORDARK%>" bordercolorlight="<%=GO_TABLE_BORDERCOLORLIGHT%>">
	<FORM action="meisai.asp" method="post" name="frmAction" target="_self">
		<TR height="22px" bgcolor="<%=GO_TABLE_TITLE%>">
			<TD noWrap width="40%" ALIGN="center"><FONT color="white">企業名(E)</FONT></TD>
			<TD noWrap width="15%" ALIGN="center"><FONT color="white">入金予定残額</FONT></TD>
			<TD noWrap width="15%" ALIGN="center"><FONT color="white">入金金額</FONT></TD>
			<TD noWrap width="15%" ALIGN="center"><FONT color="white">振込手数料</FONT></TD>
			<TD noWrap width="15%" ALIGN="center"><FONT color="white">調整金額</FONT></TD></TR>

			<%for xIdx = 0 to ubound(apstrMstData,2)%>
				<TR height="25px" bgcolor="<%=GO_TABLE_FIELD%>">
					<TD ALIGN="left"><%=apstrMstData(4,xIdx)%>
						<input type="hidden" name="hidOwnerKigyoCd" value="<%=apstrMstData(3,xIdx)%>"></TD>
					<TD ALIGN="right">
						<input type="hidden" name="hidNyukinYoteiGaku" value="<%=apstrMstData(6,xIdx)%>">
						<FONT id="idNyukinYoteiGaku"><%=cfChgKingaku(apstrMstData(6,xIdx))%></FONT></TD>
				<%if cint(apstrMstData(10,xIdx)) = 0 then%>
					<TD ALIGN="left">
						<input type="hidden" name="hidNyukinKingakuGokei" value="<%=apstrMstData(11,xIdx)%>">
						<input type="hidden" name="hidIn" value="1">
						<input type="text" id="idNyukinKingaku" name="txtNyukinKingaku" value="<%=cfChgKingaku(apstrMstData(7,xIdx))%>" ; style="HEIGHT:100%; WIDTH:100%" maxlength="11" style="text-ALIGN:right" onblur="asKeisan(<%=xIdx%>);asCanma(<%=xIdx%>,frmAction.txtNyukinKingaku,idNyukinKingaku,frmAction.hidNyukinKingaku);">
						<input type="hidden" name="hidNyukinKingaku" value="<%=apstrMstData(7,xIdx)%>"></TD>
					<TD ALIGN="center">
						<input type="text" id="idFurikomiTesuryo" name="txtFurikomiTesuryo" value="<%=cfChgKingaku(apstrMstData(8,xIdx))%>" ; style="HEIGHT:100%; WIDTH:100%" maxlength="11" style="text-ALIGN:right" onblur="asKeisan(<%=xIdx%>);asCanma(<%=xIdx%>,frmAction.txtFurikomiTesuryo,idFurikomiTesuryo,frmAction.hidFurikomiTesuryo);">
						<input type="hidden" name="hidFurikomiTesuryo" value="<%=apstrMstData(8,xIdx)%>"></TD>
					<TD ALIGN="center">
						<input type="hidden" name="hidChoseKingaku" value="<%=apstrMstData(9,xIdx)%>">
						<input type="text" id="idChoseKingaku" name="txtChoseKingaku" value="<%=cfChgKingaku(apstrMstData(9,xIdx))%>" ; style="HEIGHT:100%; WIDTH:100%" maxlength="11" style="text-ALIGN:right" onblur="asKeisan(<%=xIdx%>);asCanma(<%=xIdx%>,frmAction.txtChoseKingaku,idChoseKingaku,frmAction.hidChoseKingaku);">
						</TD></TR>
				<%else%>
					<TD ALIGN="right"><%=cfChgKingaku(apstrMstData(7,xIdx))%>
						<input type="hidden" name="hidNyukinKingakuGokei" value="<%=apstrMstData(11,xIdx)%>">
						<input type="hidden" name="hidIn" value="0">
						<input type="hidden" id="idNyukinKingaku" name="txtNyukinKingaku">
						<input type="hidden" id="idNyukinKingaku" name="hidNyukinKingaku" value="<%=apstrMstData(7,xIdx)%>"></TD>
					<TD ALIGN="right"><%=cfChgKingaku(apstrMstData(8,xIdx))%>
						<input type="hidden" id="idFurikomiTesuryo" name="txtFurikomiTesuryo">
						<input type="hidden" id="idNyukinKingaku" name="hidFurikomiTesuryo" value="<%=apstrMstData(8,xIdx)%>"></TD>
					<TD ALIGN="right"><%=cfChgKingaku(apstrMstData(9,xIdx))%>
						<input type="hidden" id="idChoseKingaku" name="txtChoseKingaku">
						<input type="hidden" id="idNyukinKingaku" name="hidChoseKingaku" value="<%=apstrMstData(9,xIdx)%>"></TD></TR>
				<%end if%>	
			<%next%>
				<input type="hidden" name="selHyoujiKensuList" value="<%=apintKensu%>">
				<input type="hidden" name="hidSakuseiTime" value="<%=apSakuseiTime%>">
				<input type="hidden" name="hidKensakuHoukou" value="<%=apintSerchHoukou%>">
				<input type="hidden" name="hidRcdNumber" value="<%=apintRecNum%>">
				<input type="hidden" name="hidStrYear" value="<%=apStrYear%>">
				<input type="hidden" name="hidStrMonth" value="<%=apStrMonth%>">
				<input type="hidden" name="hidStrDay" value="<%=apStrDay%>">
				<input type="hidden" name="hidPhaseFlg">
</FORM></TABLE></DIV></BODY></HTML>

<%'call cfFormatNumber%>
<%call cfChgNumToStr%>
<%call cfChgStrToNum%>

<script Language="JavaScript">
<!--

function MovePage(xNum)
{
	frmAction.hidKensakuHoukou.value=1;
	frmAction.hidPhaseFlg.value=2;
	frmAction.hidRcdNumber.value=<% = apintKensu%> * (xNum - 2);
	frmAction.submit();
}

//入金予定残額⇒入金金額に反映
function asKingakuCopy()
{
<%If UBound(apstrMstData, 2) = 0 Then %>
	if( frmAction.hidNyukinYoteiGaku.value!=0 ){
		if (frmAction.hidIn.value==1){
			frmAction.txtNyukinKingaku.value=afCanma(frmAction.hidNyukinKingakuGokei.value-frmAction.hidFurikomiTesuryo.value-frmAction.hidChoseKingaku.value);
			frmAction.hidNyukinKingaku.value=frmAction.hidNyukinKingakuGokei.value-frmAction.hidFurikomiTesuryo.value-frmAction.hidChoseKingaku.value;
			idNyukinYoteiGaku.innerText=0;
			frmAction.hidNyukinYoteiGaku.value=0;
		}
	}
<% Else %>
	<%For apIdx = 0 To UBound(apstrMstData, 2) %>
		if(frmAction.hidNyukinYoteiGaku[<%=apIdx %>].value!=0){
			if (frmAction.hidIn[<%=apIdx %>].value==1){
				frmAction.hidNyukinKingaku[<%=apIdx %>].value=frmAction.hidNyukinKingakuGokei[<%=apIdx %>].value-frmAction.hidFurikomiTesuryo[<%=apIdx %>].value-frmAction.hidChoseKingaku[<%=apIdx %>].value;
				frmAction.txtNyukinKingaku[<%=apIdx %>].value=afCanma(frmAction.hidNyukinKingakuGokei[<%=apIdx %>].value-frmAction.hidFurikomiTesuryo[<%=apIdx %>].value-frmAction.hidChoseKingaku[<%=apIdx %>].value);
				idNyukinYoteiGaku[<%=apIdx %>].innerText=0;
				frmAction.hidNyukinYoteiGaku[<%=apIdx %>].value=0;
			}
		}
	<%Next %>
<%End If %>
}

<%Call csFuncToHankaku%>

// 更新データチェック
function afCheckData() {
<%Dim apIdx %>
<%If UBound(apstrMstData, 2) = 0 Then %>
			// 入金金額・数値チェック(数値9桁,小数点なし)・マイナスチェック
			if(csFuncToHankaku(frmAction.txtNyukinKingaku)==false){return false;}
			if(csFuncToHankaku(frmAction.hidNyukinKingaku)==false){return false;}
			if(asFuncIsNumeric2(frmAction.hidNyukinKingaku, 9, 0) == false){
				frmAction.txtNyukinKingaku.focus();
				return false;}
			if(frmAction.hidNyukinKingaku.value < 0){
				alert("入金金額にマイナス値は設定できません");
				frmAction.txtNyukinKingaku.focus();
				return false;}

			// 振込手数料・数値チェック(数値9桁,小数点なし)・マイナスチェック
			if(csFuncToHankaku(frmAction.txtFurikomiTesuryo)==false){return false;}
			if(csFuncToHankaku(frmAction.hidFurikomiTesuryo)==false){return false;}
			if(asFuncIsNumeric2(frmAction.hidFurikomiTesuryo, 9, 0) == false){
				frmAction.txtFurikomiTesuryo.focus();
				return false;}
			if(frmAction.hidFurikomiTesuryo.value < 0){
				alert("振込手数料にマイナス値は設定できません");
				frmAction.txtFurikomiTesuryo.focus();
				return false;}
				
			// 調整金額・数値チェック(数値9桁,小数点なし)・マイナスチェック
			if(csFuncToHankaku(frmAction.txtChoseKingaku)==false){return false;}
			if(csFuncToHankaku(frmAction.hidChoseKingaku)==false){return false;}
			if(asFuncIsNumeric2(frmAction.hidChoseKingaku, 9, 0) == false){
				frmAction.txtChoseKingaku.focus();
				return false;}
//			if(frmAction.hidChoseKingaku.value < 0){
//				alert("調整金額にマイナス値は設定できません");
//				frmAction.txtChoseKingaku.focus();
//				return false;}
	return true;
<% Else %>
	<%For apIdx = 0 To UBound(apstrMstData, 2) %>
				// 入金金額・数値チェック(数値9桁,小数点なし)・マイナスチェック
				if(csFuncToHankaku(frmAction.txtNyukinKingaku[<%=apIdx%>])==false){return false;}
				if(csFuncToHankaku(frmAction.hidNyukinKingaku[<%=apIdx%>])==false){return false;}
				if(asFuncIsNumeric2(frmAction.hidNyukinKingaku[<%=apIdx%>], 9, 0) == false){
					frmAction.txtNyukinKingaku[<%=apIdx%>].focus();
					return false;}
				if(frmAction.hidNyukinKingaku[<%=apIdx%>].value < 0){
					alert("入金金額にマイナス値は設定できません");
					frmAction.txtNyukinKingaku[<%=apIdx%>].focus();
					return false;}

				// 振込手数料・数値チェック(数値9桁,小数点なし)・マイナスチェック
				if(csFuncToHankaku(frmAction.txtFurikomiTesuryo[<%=apIdx%>])==false){return false;}
				if(csFuncToHankaku(frmAction.hidFurikomiTesuryo[<%=apIdx%>])==false){return false;}
				if(asFuncIsNumeric2(frmAction.hidFurikomiTesuryo[<%=apIdx%>], 9, 0) == false){
					frmAction.txtFurikomiTesuryo[<%=apIdx%>].focus();
					return false;}
				if(frmAction.hidFurikomiTesuryo[<%=apIdx%>].value < 0){
					alert("振込手数料にマイナス値は設定できません");
					frmAction.txtFurikomiTesuryo[<%=apIdx%>].focus();
					return false;}
					
				// 調整金額・数値チェック(数値9桁,小数点なし)・マイナスチェック
				if(csFuncToHankaku(frmAction.txtChoseKingaku[<%=apIdx%>])==false){return false;}
				if(csFuncToHankaku(frmAction.hidChoseKingaku[<%=apIdx%>])==false){return false;}
				if(asFuncIsNumeric2(frmAction.hidChoseKingaku[<%=apIdx%>], 9, 0) == false){
					frmAction.txtChoseKingaku[<%=apIdx%>].focus();
					return false;}
//				if(frmAction.hidChoseKingaku[<%=apIdx%>].value < 0){
//					alert("調整金額にマイナス値は設定できません");
//					frmAction.txtChoseKingaku[<%=apIdx%>].focus();
//					return false;}
	<%Next %>
	return true;
<%End If %>
}

function asFuncIsNumeric(txtBox)
{
	var xValue=txtBox.value;
	var xFugou="";
	var xDotChk=0;
	
	<%'半角全角スペースを削除%>
	while(xValue.search("[ 　]")!=-1){
		xValue=xValue.replace(" ", "").replace("　", "");
	}
	<%'先頭に符号があるなら一時退避させる%>
	if (xValue.charAt(0)=="+"||xValue.charAt(0)=="-"){
		xFugou = xValue.charAt(0);
		xValue = xValue.slice(1,99);
	}
	<%'先頭が"0"なら取り除く%>
	i=0;
	while (xValue.charAt(i)=="0"){
		xValue = xValue.slice(1,99)
	}
	if (xValue=="" && txtBox.value!=""){
		xValue = "0";
	}
	<%'先頭が"."なら0を先頭に加える%>
	if (xValue.charAt(0)=="."){
		xValue = "0" + xValue;
	}
	<%'最後が"."なら"."を取り除く%>
	if (xValue.charAt(xValue.length - 1)=="."){
		xValue = xValue.slice(0,eval(xValue.length) - 1);
	}
	
	for (i=0; i<xValue.length; i++){
		if ("0123456789.".indexOf(xValue.charAt(i),0) < 0){
			alert("正しい数値を入力してください");
			return false;
		}
		if (xValue.charAt(i)=="."){
			xDotChk = xDotChk + 1;
		}
		if (xDotChk==2){
			alert("正しい数値を入力してください");
			return false;
		}
	}
	if (xFugou=="-"){
		txtBox.value = xFugou + xValue;
	}else{
		txtBox.value = xValue;
	}
	return true;
}

function asFuncIsNumeric2(txtBox,xNumSeisu,xNumSyosu)
{
	var xValue=txtBox.value;
	var xFugou="";
	var xDotChk=0;
	var xSeisu=0;
	var xSyosu=0;
	
	<%'半角全角スペースを削除%>
	while(xValue.search("[ 　]")!=-1){
		xValue=xValue.replace(" ", "").replace("　", "");
	}
	<%'先頭に符号があるなら一時退避させる%>
	if (xValue.charAt(0)=="+"||xValue.charAt(0)=="-"){
		xFugou = xValue.charAt(0);
		xValue = xValue.slice(1,99);
	}
	<%'先頭が"0"なら取り除く%>
	i=0;
	while (xValue.charAt(i)=="0"){
		xValue = xValue.slice(1,99)
	}
	if (xValue=="" && txtBox.value!=""){
		xValue = "0";
	}
	<%'先頭が"."なら0を先頭に加える%>
	if (xValue.charAt(0)=="."){
		xValue = "0" + xValue;
	}
	<%'最後が"."なら"."を取り除く%>
	if (xValue.charAt(xValue.length)=="."){
		xValue = xValue.slice(1,eval(xValue.length) - 1);
	}
	
	for (i=0; i<xValue.length; i++){
		if ("0123456789.".indexOf(xValue.charAt(i),0) < 0){
			alert("正しい数値を入力してください");
			return false;
		}
		if (xValue.charAt(i)=="."){
			xDotChk = xDotChk + 1;
		}
		if (xDotChk==2){
			alert("正しい数値を入力してください");
			return false;
		}
	}
	if (xFugou=="-"){
		txtBox.value = xFugou + xValue;
	}else{
		txtBox.value = xValue;
	}
	
	xSeisu = Math.floor(xValue)
	if (("" + xSeisu).length>xNumSeisu){
		alert("規定以上の数値を入力しています");
		return false;
	}
	xSyosu = eval(xValue.length) - eval(("" + xSeisu).length) - 1
	if (xSyosu>xNumSyosu){
		if (xNumSyosu==0){
			alert("小数は入力できません");
		}else{
			alert("小数部分は" + xNumSyosu + "桁以内です");}
		return false;
	}
	return true;
}

//数値ﾁｪｯｸ
function afNumChk2(apintIdx,aplngValueNew,apblnMsg,apblnMinus){

var Seisu;
var Syosu;
var xFugou;
var xDotChk=0;
var aplngKeisan;

	//①カンマをいったん削除
	aplngKeisan = aplngValueNew.toString()
	while(aplngKeisan.search(",")!=-1){
		aplngKeisan=aplngKeisan.replace(",", "");
	}
	//②数値チェック
	if (aplngKeisan=="") {
		aplngKeisan = "0";
	}else{

		//	半角全角スペースを削除
		while(aplngKeisan.search("[ 　]")!=-1){
			aplngKeisan=aplngKeisan.replace(" ", "").replace("　", "");
		}
		//	先頭に符号があるなら一時退避させる
		if (aplngKeisan.charAt(0)=="+"||aplngKeisan.charAt(0)=="-"){
			xFugou = aplngKeisan.charAt(0);
			aplngKeisan = aplngKeisan.slice(1,99);
		}
		//	先頭が"0"なら取り除く
		i=0;
			while (aplngKeisan.charAt(i)=="0"){
			aplngKeisan = aplngKeisan.slice(1,99)
		}
		if (aplngKeisan==""){
			aplngKeisan = "0";
		}
		
		//	先頭が"."なら0を先頭に加える
		if (aplngKeisan.charAt(0)=="."){
			aplngKeisan = "0" + aplngKeisan;
		}
		//最後が"."なら"."を取り除く
		if (aplngKeisan.charAt(aplngKeisan.length)=="."){
			aplngKeisan = aplngKeisan.slice(1,eval(aplngKeisan.length) - 1);
		}
		
		for (i=0; i<aplngKeisan.length; i++){
			if ("0123456789.".indexOf(aplngKeisan.charAt(i),0) < 0){
				if (apblnMsg==true){
				}
				return 'false';
			}
			if (aplngKeisan.charAt(i)=="."){
				xDotChk = xDotChk + 1;
			}
			if (xDotChk==2){
				if (apblnMsg==true){
				}
				return 'false';
			}
		}
		//	桁数チェック
		Seisu = Math.floor(aplngKeisan)
		if (("" + Seisu).length > 9){
			if (apblnMsg==true){
				//今回入力値
			}
			return 'false';
		}
		//	小数桁数チェック
		Syosu = eval(aplngKeisan.length) - eval(("" + Seisu).length) - 1;
		if (Syosu > 0){
			if (apblnMsg==true){
			}
			return 'false';
		}

		if (apblnMinus==true){
		//ﾏｲﾅｽ符号
			if (xFugou=="-"){
				aplngKeisan = xFugou + aplngKeisan;
				if (aplngKeisan=="-0"){
					aplngKeisan=0;
				}
			}
		}
	}
	return aplngKeisan;
}

//入金予定残額計算
function asKeisan(apintIdx)
{
var xKeisan
var aplngKeisan
<%if UBound(apstrMstData, 2)>0 Then %>
    //「入金金額」「振込手数料」「調整金額」の入力値に対して数値ﾁｪｯｸを行い、
    //チェックNGなら入力値をhiddenにセット、チェックOKならチェック後の値をカンマ編集してtxtにセットする。(入力値空対応)
	xKeisan = afNumChk2(apintIdx,frmAction.txtNyukinKingaku[apintIdx].value,true,true);
    if (xKeisan=='false'){
        frmAction.hidNyukinKingaku[apintIdx].value=frmAction.txtNyukinKingaku[apintIdx].value;
        return false;
    }else{
        frmAction.txtNyukinKingaku[apintIdx].value = afCanma(xKeisan);
    }
	xKeisan = afNumChk2(apintIdx,frmAction.txtFurikomiTesuryo[apintIdx].value,true,true);
	if (xKeisan=='false'){
	    frmAction.hidFurikomiTesuryo[apintIdx].value=frmAction.txtFurikomiTesuryo[apintIdx].value;
	    return false;
	}else{
	    frmAction.txtFurikomiTesuryo[apintIdx].value = afCanma(xKeisan);
	}
	xKeisan = afNumChk2(apintIdx,frmAction.txtChoseKingaku[apintIdx].value,true,true);
	if (xKeisan=='false'){
	    frmAction.hidChoseKingaku[apintIdx].value=frmAction.txtChoseKingaku[apintIdx].value;
	    return false;
	}else{
	    frmAction.txtChoseKingaku[apintIdx].value = afCanma(xKeisan);
	}
	//計算用にカンマをはずす
	frmAction.hidNyukinKingaku[apintIdx].value=cfChgStrToNum(frmAction.txtNyukinKingaku[apintIdx].value);
	frmAction.hidFurikomiTesuryo[apintIdx].value=cfChgStrToNum(frmAction.txtFurikomiTesuryo[apintIdx].value);
	frmAction.hidChoseKingaku[apintIdx].value=cfChgStrToNum(frmAction.txtChoseKingaku[apintIdx].value);
	//入金予定残額を計算＆代入
	xKeisan = Number(frmAction.hidNyukinKingaku[apintIdx].value)+Number(frmAction.hidFurikomiTesuryo[apintIdx].value)+Number(frmAction.hidChoseKingaku[apintIdx].value);
	idNyukinYoteiGaku[apintIdx].innerText=afCanma(Number(frmAction.hidNyukinKingakuGokei[apintIdx].value)-Number(xKeisan));
	frmAction.hidNyukinYoteiGaku[apintIdx].value=Number(frmAction.hidNyukinKingakuGokei[apintIdx].value)-Number(xKeisan);
<%else%>
    //「入金金額」「振込手数料」「調整金額」の入力値に対して数値ﾁｪｯｸを行い、
    //チェックNGなら入力値をhiddenにセット、チェックOKならチェック後の値をカンマ編集してtxtにセットする。(入力値空対応)
	xKeisan = afNumChk2(apintIdx,frmAction.txtNyukinKingaku.value,true,true,aplngKeisan);
    if (xKeisan=='false'){
        frmAction.hidNyukinKingaku.value=frmAction.txtNyukinKingaku.value;
        return false;
    }else{
        frmAction.txtNyukinKingaku.value = afCanma(xKeisan);
    }
	xKeisan = afNumChk2(apintIdx,frmAction.txtFurikomiTesuryo.value,true,true,aplngKeisan);
	if (xKeisan=='false'){
	    frmAction.hidFurikomiTesuryo.value=frmAction.txtFurikomiTesuryo.value;
	    return false;
	}else{
	    frmAction.txtFurikomiTesuryo.value = afCanma(xKeisan);
	}
	xKeisan = afNumChk2(apintIdx,frmAction.txtChoseKingaku.value,true,true,aplngKeisan);
	if (xKeisan=='false'){
	    frmAction.hidChoseKingaku.value=frmAction.txtChoseKingaku.value;
	    return false;
	}else{
	    frmAction.txtChoseKingaku.value = afCanma(xKeisan);
	}
	//計算用にカンマをはずす
	frmAction.hidNyukinKingaku.value=cfChgStrToNum(frmAction.txtNyukinKingaku.value);
	frmAction.hidFurikomiTesuryo.value=cfChgStrToNum(frmAction.txtFurikomiTesuryo.value);
	frmAction.hidChoseKingaku.value=cfChgStrToNum(frmAction.txtChoseKingaku.value);
	//入金予定残額を計算＆代入
	xKeisan = Number(frmAction.hidNyukinKingaku.value)+Number(frmAction.hidFurikomiTesuryo.value)+Number(frmAction.hidChoseKingaku.value);
	idNyukinYoteiGaku.innerText=afCanma(frmAction.hidNyukinKingakuGokei.value-xKeisan);
	frmAction.hidNyukinYoteiGaku.value=frmAction.hidNyukinKingakuGokei.value-xKeisan;	
<%end if%>
}

//カンマ編集
function asCanma(apintIdx,xObject,xObjectId,xhidObject)
{
var xKeisan
var aplngKeisan

<%If UBound(apstrMstData, 2)>0 Then %>
	xKeisan = afNumChk2(apintIdx,xObject[apintIdx].value,true,true);

	if (xKeisan=='false'){
	xhidObject[apintIdx].value=xObject[apintIdx].value;
	return false;}
	xObjectId[apintIdx].innerText=afCanma(xKeisan);
	xhidObject[apintIdx].value=xKeisan;
	
<%else%>
	xKeisan = afNumChk2(apintIdx,xObject.value,true,true,aplngKeisan);
	if (xKeisan=='false'){
	xhidObject.value=xObject.value;
	return false;}
	xObjectId.innerText=afCanma(xKeisan);
	xhidObject.value=xKeisan;
<%end if%>
}

/* カンマ編集を行う */
function afCanma(xNum)
{	
var xNumeric;
var v_point;
var v_result = "";
var v_offset = 0;


	if (xNum < 0){v_offset = 1;}		
	xNumeric = String(xNum);
	v_point = xNumeric.indexOf(".", 0);
	
	if (v_point >=0){
		v_result = xNumeric.substring(v_point, xNumeric.length);
		v_point = v_point - 1;
	} else {
		v_point = xNumeric.length - 1;
	}
	
	for (var i=v_point; i>=v_offset;){
		for (var j=0; j<3; j++){
			v_result = xNumeric.charAt(i--) + v_result;
			
			if (i < v_offset){break;}
		}
		if (j == 3){v_result = "," + v_result;}
	}
	if (xNum >= 0){}else{
		v_result = "-" + v_result
	}
	return(v_result);
	
}

//-->
</script>
<%
end sub
%>

<%
Sub asEditEndHTML
'************************************************************************
'*  関数名　　: Sub asErrorHTML_NM() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: pErr:エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/01/24 Ver 001 版数を001とする  by 林田
'*  　　　　　: 2005/01/18 Ver 002 DL/UL機能の追加  by 元野
'************************************************************************
%>
	<BODY onload="CommandRedrawNone();">
	<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<TR align="center"><TD NOWRAP align="center">
	<CENTER>
		<FONT color="red"><STRONG>更新は終了しました。</STRONG></FONT>
	</CENTER>
	</TD></TR></TABLE>
	</BODY>
	</HTML>
<%	
end sub
%>

<%
Sub asErrorHTML_DATA(pErr)
'************************************************************************
'*  関数名　　: Sub asErrorHTML_NM() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: pErr:エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/01/24 Ver 001 版数を001とする  by 林田
'*  　　　　　: 2005/01/18 Ver 002 DL/UL機能の追加  by 元野
'************************************************************************
Dim xMsg

	select case pErr
	case SQL_NG
		xMsg="データベースエラー(管理者に問い合わせてください)"
	case SQL_DATA_NONE
		xMsg="検索データはありませんでした"
	case else
		xMsg="処理がタイムアウトになりました<BR>時間をおいて再度実行してください"
	end select
	
%>
	<BODY onload="CommandRedrawNone();">
	<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<TR align="center"><TD NOWRAP align="center">
	<CENTER>
		<FONT color="red"><STRONG><%=xMsg%></STRONG></FONT>
	</CENTER>
	</TD></TR></TABLE>
	</BODY>
	</HTML>
<%	
end sub
%>

<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<!--#INCLUDE FILE="../../../SafetyFood/fm/fmf050/vbscript.asp" -->
<%
'************************************************************************
'*  ファイル名　　: meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2006/08/01 Ver 001 版数を001とする  by t.tanaka
'*          　　　: 2009/04/14 Rev 9.4.14 表示項目追加・ﾛｸﾞ出力部修正  by tamura
'*			　　　: 2009/12/8 Rev 9.12.8 カロリー計算の補助機能を付加	by Seike
'*              　: Rev 15.9.18 不具合対応(afGetSqlJoinTableFdbToFoodの関数に引数追加) by tamura
'*              　: Rev 17.3.17 仕入先CD違いの同食材表示時の不具合対応／タイムアウトエラー改善対応 by 土井
'*                : Rev 22.6.23 V2A9-393 カロリーマスタ　カーソルが入らない(help-7969) by 大隈
'************************************************************************
	Dim apintKensu				'検索結果の1ページ表示件数
	Dim apintSerchHoukou		'検索方向
	Dim apintRecNum				'レコードナンバー

	Dim apPhaseFlg

	Dim aplngTotalCnt			'検索データ総数
	Dim apstrMstData()			'検索結果データ
	Dim apResult				'検索結果フラグ

	Dim apSakuseiTime			'作成時間
	Dim aplngKigyoCd			'企業CD
	Dim	aplngGyotaiCd			'業態CD
	Dim	aplngTenpoCd			'店舗CD

	Dim apStrShiyoBun			'検索条件
	Dim aplngSiireSakiNm		'仕入先名
	Dim aplngDaiBunruiNm		'大分類名
	Dim	apStrCdFrom				'コードFrom
	Dim	apStrCdTo				'コードTo
	Dim	apStrName				'名称
	Dim apStrTaisho				'対象
	Dim	apStrChange				'計算単位
	Dim apFoodInfoUserflg		'食の安心情報サービス使用フラグ

%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%=MASTER_STYLESHEET%>">
</head>

<script Language="JavaScript">
<!--
history.forward(); //ブラウザの戻るボタンを無効化

//検索実行後のコマンド画面の変更処理(検索データ有り)
function CommandRedrawOK()
{
	parent.fraCommand.document.imgKousin.src="../images/koushin.gif";
	parent.fraCommand.document.imgKousin.disabled=false;
}
//検索実行後のコマンド画面の変更処理(検索データ無し)
function CommandRedrawNone()
{
	parent.fraCommand.document.imgKousin.src="../images/koushin_disable.gif";
	parent.fraCommand.document.imgKousin.disabled=true;
}

//-->
</script>

<%
	'メイン
	Call asMain
%>

<%
sub asMain()
'************************************************************************
'*  関数名　　: Sub Main() 
'*  版数　　　: 001
'*  機能概要　: メイン
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/08/01 Ver 001 版数を001とする  by t.tanaka
'*          　: 2009/04/14 Rev 9.4.14 ﾛｸﾞ出力部修正  by tamura
'************************************************************************
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	

	'DB接続
	If Not(cfConnectDatabase) Then
		Call asErrorHTML_DATA(99)
		Exit Sub
	End If
	
	'変数にセット
	Call asDataSet
	
	'食の安心情報サービスを利用しているかチェック
	If afGetFoodInfoKigyo() = False Then Exit Sub
	
	'モード別処理
	Select Case apPhaseFlg
		Case 1
			'明細表示
			If afGetData() = False Then
				Call cfCloseDatabase
				Exit Sub
			End If
			Call asEditMeisai
		Case 2
			'明細ページの移動
			If afWk_Koushin() = False Then
				Call cfCloseDatabase
				Exit Sub
			End If
			Call asEditMeisai
		Case 3
			'マスタ更新処理
			If afWk_Koushin() = False Then
				Call cfCloseDatabase
				Exit Sub
			End If
			If afKoushin() = False Then
				Call cfCloseDatabase
				Exit Sub
			End If
			Call asEditEndHTML	
	End Select	
	
	'DB接続解除
	Call cfCloseDatabase
	
End Sub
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
'*  更新履歴　: 2006/08/01 Ver 001 版数を001とする  by t.tanaka
'*          　: 2009/04/14 Rev 9.4.14 ﾛｸﾞ出力部修正  by tamura
'************************************************************************
	
	'作成時間
	If Request("hidSakuseiTime") = "" Then
		apSakuseiTime = cfSetDatetime() 
	Else
		apSakuseiTime = Request("hidSakuseiTime")
	End If
	apPhaseFlg        = Request("hidPhaseFlg")		'ﾌｪｲｽﾞ
	apintRecNum      = Request("hidRcdNumber")		'ﾚｺｰﾄﾞ開始位置
	apintSerchHoukou = Request("hidKensakuHoukou")	'1：次のデータ　2：前のデータ
	aplngKigyoCd     = Session("wk_ComCD")			'企業コード
	apintKensu       = Request("selHyoujiKensuList")'表示件数
	apStrShiyoBun    = Request("ChkUsed")			'検索条件
	aplngSiireSakiNm = Request("selShiiresakiList")	'仕入先名
	aplngDaiBunruiNm = Request("selDaiBunrui")		'大分類名
	apStrCdFrom      = Request("txtFrom")			'コードFrom
	apStrCdTo        = Request("txtTo")				'コードTo
	apStrName        = Request("txtName")			'名称
	apStrTaisho      = Request("radTaisho")			'対象
	apStrChange      = Request("chkChange")			'計算単位
	
End Sub
%>

<%
Function afWk_Koushin
'************************************************************************
'*  関数名　　: afKoushin() 
'*  版数　　　: 001
'*  機能概要　: データ更新
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/08/01 Ver 001 版数を001とする  by t.tanaka
'*          　: 2009/04/14 Rev 9.4.14 ﾛｸﾞ出力部修正  by tamura
'*            : Rev 17.3.17 仕入先CD違いの同食材表示時の不具合対応（業者CDを条件に追加） by 土井
'************************************************************************
	Dim xTemp
	Dim xKigyoShokuzaiCd
	Dim xGyoshaShokuzaiCd
	Dim xGyoshaCd
	Dim xKcal
	Dim xKanzanKesu
	Dim xIdx
	Dim xJdx
	Dim aplngRecCnt

On Error Resume Next
	
	afWk_Koushin = False

	objConn.BeginTrans

	' 企業食材CD文字列を作成
	xKigyoShokuzaiCd = Split(Request("hidKigyoShokuzaiCd"), ",")
	xGyoshaShokuzaiCd = Split(Request("hidGyoshaShokuzaiCd"), ",")
	xGyoshaCd = Split(Request("hidGyoshaCd"), ",")

	xKcal = Split(Request("txtKcal"), ",")
	xKanzanKesu = Split(Request("txtKanzanKesu"), ",")
	
	'明細データ１件かつカロリーがNULLのとき
	If (UBound(xKigyoShokuzaiCd) = 0 AND Request("txtKcal") = "") Then
	    '変数の初期化
        xJdx = 0
	    'ワークへの更新
		xStr = " UPDATE WM_ｶﾛﾘｰ"
		xStr = xStr & " SET ｶﾛﾘｰ = NULL"
		xStr = xStr & ", 換算係数 = NULL"
		xStr = xStr & " WHERE 企業CD = " & aplngKigyoCd
		xStr = xStr & " AND 企業食材CD = '" & Trim(CStr(xKigyoShokuzaiCd(xJdx))) & "'"
		xStr = xStr & " AND 業者食材CD = '" & Trim(CStr(xGyoshaShokuzaiCd(xJdx))) & "'"
		xStr = xStr & " AND 業者CD = " & Trim(CStr(xGyoshaCd(xJdx))) & ""
		xStr = xStr & " AND SESSIONID = '" & Session.SessionID & "'"
		xStr = xStr & " AND 作成日時 = '" & apSakuseiTime & "'"
							
		objConn.execute xStr, aplngRecCnt
		If err <> 0 Then
			'ｴﾗｰﾛｸﾞ
			Call csOutputLogTxt(Err.Number,"afWk_Koushin(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfd60")
			objConn.RollbackTrans
			Call asErrorHTML_DATA(SQL_NG)
			Exit Function
		End If
	Else
		'カロリーマスタにデータ登録
		For xJdx = 0 To UBound(xKigyoShokuzaiCd)

			If Trim(xKcal(xJdx)) = "" Then
				xKcal(xJdx) = "NULL"
			End If

			If Trim(xKanzanKesu(xJdx)) = "" Then
				xKanzanKesu(xJdx) = "NULL"
			End If	
		
			xStr = " UPDATE WM_ｶﾛﾘｰ"
			xStr = xStr & " SET ｶﾛﾘｰ = " & xKcal(xJdx)
			xStr = xStr & ", 換算係数 = CASE WHEN " & xKanzanKesu(xJdx) & " IS NULL THEN 1 ELSE " & xKanzanKesu(xJdx) & " END"
			xStr = xStr & " WHERE 企業CD = " & aplngKigyoCd
			xStr = xStr & " AND 企業食材CD = '" & Trim(CStr(xKigyoShokuzaiCd(xJdx))) & "'"
			xStr = xStr & " AND 業者食材CD = '" & Trim(CStr(xGyoshaShokuzaiCd(xJdx))) & "'"
			xStr = xStr & " AND 業者CD = " & Trim(CStr(xGyoshaCd(xJdx))) & ""
			xStr = xStr & " AND SESSIONID = '" & Session.SessionID & "'"
			xStr = xStr & " AND 作成日時 = '" & apSakuseiTime & "'"

			objConn.execute xStr, aplngRecCnt
			If err <> 0 Then
				'ｴﾗｰﾛｸﾞ
				Call csOutputLogTxt(Err.Number,"afWk_Koushin(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfd60")
				objConn.RollbackTrans
				Call asErrorHTML_DATA(SQL_NG)
				Exit Function
			End If
		Next
	End If
	
	objConn.CommitTrans
	
	'正常終了
	afWk_Koushin = True
	
End Function
%>

<%
Function afKoushin()
'************************************************************************
'*  関数名　　: afKoushin() 
'*  版数　　　: 001
'*  機能概要　: データ更新
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/08/01 Ver 001 版数を001とする  by t.tanaka
'*          　: 2009/04/14 Rev 9.4.14 ﾛｸﾞ出力部修正  by tamura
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
	
	afKoushin = False
	
	'**** トランザクション開始 ****
	objConn.BeginTrans

	'M_ｶﾛﾘｰから対象データを削除
	xStr = ""
	xStr = xStr & "DELETE M_ｶﾛﾘｰ"
	xStr = xStr & "  FROM M_ｶﾛﾘｰ "
	xStr = xStr & "  LEFT JOIN"
	xStr = xStr & "       WM_ｶﾛﾘｰ "
	xStr = xStr & "    ON M_ｶﾛﾘｰ.企業CD	= WM_ｶﾛﾘｰ.企業CD "
	xStr = xStr & "   AND M_ｶﾛﾘｰ.業者CD	= WM_ｶﾛﾘｰ.業者CD"
	xStr = xStr & "   AND M_ｶﾛﾘｰ.業者食材CD	= WM_ｶﾛﾘｰ.業者食材CD"
	xStr = xStr & "   AND M_ｶﾛﾘｰ.企業食材CD	= WM_ｶﾛﾘｰ.企業食材CD"
	xStr = xStr & " WHERE WM_ｶﾛﾘｰ.SESSIONID = '" & Session.SessionID & "'"
	xStr = xStr & "   AND WM_ｶﾛﾘｰ.作成日時 = '" & apSakuseiTime & "'"
	xStr = xStr & "   AND (   M_ｶﾛﾘｰ.ｶﾛﾘｰ <> WM_ｶﾛﾘｰ.ｶﾛﾘｰ "	'← 変更が行われたもの
	xStr = xStr & "        OR M_ｶﾛﾘｰ.換算係数 <> WM_ｶﾛﾘｰ.換算係数 "
	xStr = xStr & "        OR WM_ｶﾛﾘｰ.ｶﾛﾘｰ is null "	'← 削除されたもの
	xStr = xStr & "        OR WM_ｶﾛﾘｰ.換算係数 is null"
	xStr = xStr & "       )"
	'SQL実行
	objConn.execute xStr ,aplngRecCnt
	'ログ登録
	Call csInsLog(1,xStr,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	If err <> 0 Then
		Call csOutputLogTxt(Err.Number,"afKoushin(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfd60")
		objConn.RollbackTrans
		Call asErrorHTML_DATA(SQL_NG)
		Exit Function
	End If
	
	'M_カロリーにデータ登録
	xStr = ""
	xStr = xStr & " INSERT INTO M_ｶﾛﾘｰ(企業CD, 企業食材CD, 業者食材CD, 業者CD, ｶﾛﾘｰ, 換算係数, ﾕｰｻﾞID, 更新日付)"
	xStr = xStr & " SELECT WM_ｶﾛﾘｰ.企業CD, WM_ｶﾛﾘｰ.企業食材CD, WM_ｶﾛﾘｰ.業者食材CD, WM_ｶﾛﾘｰ.業者CD, WM_ｶﾛﾘｰ.ｶﾛﾘｰ, WM_ｶﾛﾘｰ.換算係数 "
	xStr = xStr & " ,'" & Session("LogonID") & "'	as ユーザID "
	xStr = xStr & " ,'" & cfSetDatetime() & "'		as 更新日付 "
	xStr = xStr	& " FROM WM_ｶﾛﾘｰ"
	xStr = xStr & " LEFT JOIN M_ｶﾛﾘｰ "
	xStr = xStr & " on  M_ｶﾛﾘｰ.企業CD		= WM_ｶﾛﾘｰ.企業CD "
	xStr = xStr & " AND M_ｶﾛﾘｰ.業者CD		= WM_ｶﾛﾘｰ.業者CD"
	xStr = xStr & " AND M_ｶﾛﾘｰ.業者食材CD	= WM_ｶﾛﾘｰ.業者食材CD"
	xStr = xStr & " AND M_ｶﾛﾘｰ.企業食材CD	= WM_ｶﾛﾘｰ.企業食材CD"
	xStr = xStr & " WHERE WM_ｶﾛﾘｰ.SESSIONID = '" & Session.SessionID & "'"
	xStr = xStr & " AND WM_ｶﾛﾘｰ.作成日時 = '" & apSakuseiTime & "'"
	xStr = xStr & " AND WM_ｶﾛﾘｰ.ｶﾛﾘｰ is not null"	'← ワークにはあってマスタにはないもの
	xStr = xStr & " AND M_ｶﾛﾘｰ.ｶﾛﾘｰ is null  "
	'SQL実行
	objConn.execute xStr, aplngRecCnt
	'ログ登録
	Call csInsLog(1,xStr,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	If err <> 0 Then
		Call csOutputLogTxt(Err.Number,"afKoushin(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfd60")
		objConn.RollbackTrans
		Call asErrorHTML_DATA(SQL_NG)
		Exit Function
	End If
	
	'**** コミット ****
	objConn.CommitTrans
	
	'正常終了
	afKoushin = True
	
End Function
%>

<%
Function afGetData()
'************************************************************************
'*  関数名　　: Function afGetData() 
'*  版数　　　: 002
'*  機能概要　: 明細表示のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/08/01 Ver 001 版数を001とする  by t.tanaka
'*          　: 2009/04/14 Rev 9.4.14 表示項目追加・ﾛｸﾞ出力部修正  by tamura
'*          　: Rev 15.9.18 不具合対応(afGetSqlJoinTableFdbToFoodの関数に引数追加) by tamura
'*            : Rev 17.3.17 タイムアウトエラー改善対応 by 土井
'************************************************************************
	Dim xStr
	Dim xCnt
	Dim xMenuTbl
	Dim xKeyKbn
	Dim xKeyNm
	Dim xKeyCd
	Dim xNewNm

On Error Resume Next
	
	afGetData = False
		
	'SQL作成
	xStr = ""
	xStr = xStr & "INSERT INTO WM_ｶﾛﾘｰ "
	xStr = xStr & "     ( SESSIONID"
	xStr = xStr & "     , 作成日時"
	xStr = xStr & "     , 企業CD"
	xStr = xStr & "     , 企業食材CD"
	xStr = xStr & "     , 企業食材名称"
	xStr = xStr & "     , 業者食材CD"
	xStr = xStr & "     , 業者食材名称"
	xStr = xStr & "     , 業者CD"
	xStr = xStr & "     , ｶﾛﾘｰ"
	xStr = xStr & "     , 換算係数"
	xStr = xStr & "     , 調理単位名称"
	xStr = xStr & "     , 調理倍数"
	xStr = xStr & "     , 単価単位名称"
	xStr = xStr & "     , 計算単位"
	xStr = xStr & "     , 表示カロリー"
	xStr = xStr & "     , 計算用単位"
	xStr = xStr & "     , 計算用カロリー"
	xStr = xStr & "     , 変換倍率"
	xStr = xStr & "     , 不一致フラグ"
	xStr = xStr & ") "
	xStr = xStr & "SELECT DISTINCT "
	xStr = xStr & "       '" & Session.SessionID & "' AS SESSIONID"
	xStr = xStr & "     , '" & apSakuseiTime & "' AS 作成日時"
	xStr = xStr & "     , M_企業食材.企業CD AS 企業CD"
	xStr = xStr & "     , M_企業食材.企業食材CD AS 企業食材CD"
	xStr = xStr & "     , M_企業食材.企業食材名称 AS 企業食材名称"
	xStr = xStr & "     , M_業者企業食材.業者食材CD AS 業者食材CD"
	xStr = xStr & "     , M_業者企業食材.業者食材名称 AS 業者食材名称"
	xStr = xStr & "     , M_業者企業食材.業者CD AS 業者CD"
	xStr = xStr & "     , M_ｶﾛﾘｰ.ｶﾛﾘｰ AS ｶﾛﾘｰ"
	xStr = xStr & "     , (CASE WHEN M_ｶﾛﾘｰ.換算係数 IS NULL THEN 1 ELSE M_ｶﾛﾘｰ.換算係数 END) AS 換算係数"
	xStr = xStr & "     , M_単位2.単位名称 AS 調理単位名称"
	xStr = xStr & "     , M_企業食材.調理倍率 AS 調理倍数"
	xStr = xStr & "     , M_単位1.単位名称 AS 単価単位名称"
	xStr = xStr & "     , NULL"
	xStr = xStr & "     , NULL"
	xStr = xStr & "     , NULL"
	xStr = xStr & "     , NULL"
	xStr = xStr & "     , NULL"
	xStr = xStr & "     , 0"
	'★☆★☆	FROM句	☆★☆★
	xStr = xStr & "  FROM M_業者企業食材 WITH(NOLOCK)"
	xStr = xStr & "  LEFT JOIN"
	xStr = xStr & "       M_企業食材 WITH(NOLOCK)"
	xStr = xStr & "    ON M_業者企業食材.企業CD = M_企業食材.企業CD"
	xStr = xStr & "   AND M_業者企業食材.企業食材CD = M_企業食材.企業食材CD"
	xStr = xStr & "  LEFT JOIN"
	xStr = xStr & "       M_ｶﾛﾘｰ WITH(NOLOCK)"
	xStr = xStr & "    ON M_業者企業食材.企業CD = M_ｶﾛﾘｰ.企業CD"
	xStr = xStr & "   AND M_業者企業食材.企業食材CD = M_ｶﾛﾘｰ.企業食材CD"
	xStr = xStr & "   AND M_業者企業食材.業者食材CD = M_ｶﾛﾘｰ.業者食材CD"
	xStr = xStr & "   AND M_業者企業食材.業者CD = M_ｶﾛﾘｰ.業者CD"     
	xStr = xStr & "  LEFT JOIN"
	xStr = xStr & "       M_単位 AS M_単位1 WITH(NOLOCK)"
	xStr = xStr & "    ON M_業者企業食材.単価単位 = M_単位1.単位CD"
	xStr = xStr & "  LEFT JOIN"
	xStr = xStr & "       M_単位 AS M_単位2 WITH(NOLOCK)"
	xStr = xStr & "    ON M_企業食材.調理単位CD = M_単位2.単位CD"
	xStr = xStr & "  LEFT JOIN"
	xStr = xStr & "       (SELECT CASE WHEN 新仕入先開始日 <= '" & cfSetDatetime() & "' THEN 新食材ID ELSE 旧食材ID END AS 食材ID "
	xStr = xStr & "          FROM M_食材店舗単価 WITH(NOLOCK)"
	xStr = xStr & "         WHERE M_食材店舗単価.企業CD = " & aplngKigyoCd
	xStr = xStr & "	        UNION "
	xStr = xStr & "	       SELECT CASE WHEN 新仕入先開始日 <= '" & cfSetDatetime() & "' THEN 新食材ID ELSE 旧食材ID END AS 食材ID "
	xStr = xStr & "	         FROM M_食材地区単価 WITH(NOLOCK)"
	xStr = xStr & "         WHERE M_食材地区単価.企業CD = " & aplngKigyoCd
	xStr = xStr & "	        UNION "
	xStr = xStr & "	       SELECT CASE WHEN 新仕入先開始日 <= '" & cfSetDatetime() & "' THEN 新食材ID ELSE 旧食材ID END AS 食材ID "
	xStr = xStr & "	         FROM M_企業食材 WITH(NOLOCK)"
	xStr = xStr & "         WHERE M_企業食材.企業CD = " & aplngKigyoCd
	xStr = xStr & "       ) AS M_食材地区店舗単価"
	xStr = xStr & "    ON M_業者企業食材.食材ID = M_食材地区店舗単価.食材ID"
	'★☆★☆Where句☆★☆★
	xStr = xStr & " WHERE M_企業食材.企業CD = " & aplngKigyoCd
	xStr = xStr & "  AND M_企業食材.半製品区分 = 0"
    '検索条件
    If apStrShiyoBun = 1 Then
		xStr = xStr & " AND M_業者企業食材.取扱終了日 > '" & cfSetDatetime() & "'"
        xStr = xStr & " AND M_食材地区店舗単価.食材ID IS NOT NULL"    
    End If
    '仕入先名
    If aplngSiireSakiNm <> "NOSELECT" Then
        xStr = xStr & " AND M_業者企業食材.業者CD = '" & aplngSiireSakiNm & "'"
    End If
    '大分類名
    If aplngDaiBunruiNm <> "NOSELECT" Then
        xStr = xStr & " AND M_企業食材.大分類CD = '" & aplngDaiBunruiNm & "'"
    End If
    'コードFrom
    If apStrCdFrom <> "" Then
        xStr = xStr & " AND M_企業食材.企業食材CD >= '" & apStrCdFrom & "'"
    End If
    'コードTo
    If apStrCdTo <> "" Then
        xStr = xStr & " AND M_企業食材.企業食材CD <= '" & apStrCdTo & "'"
    End If
    '名称
    If apStrName <> "" Then
        xStr = xStr & " AND M_企業食材.企業食材名称 LIKE '%" & apStrName & "%'"
    End If
    '対象
    Select Case apStrTaisho
        Case 0 '全て
        Case 1 '設定済分
            xStr = xStr & " AND M_ｶﾛﾘｰ.ｶﾛﾘｰ IS NOT NULL"
        Case 2 '未設定分
            xStr = xStr & " AND M_ｶﾛﾘｰ.ｶﾛﾘｰ IS NULL"
    End Select
    'SQL実行
	objConn.execute xStr,xCnt
	If err <> 0 Then
		Call csOutputLogTxt(Err.Number,"afGetData(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfd60")
		Call asErrorHTML_DATA(SQL_NG)
		Exit Function
	End If
	
	'FDB商品情報項目の更新(仕入先/メーカー登録分)
	xStr = ""
	xStr = xStr & "UPDATE WM_ｶﾛﾘｰ"
	xStr = xStr & "   SET 計算単位       = CASE WHEN IsNull(Convert(Char, M_FDB商品情報_計算用栄養成分.[計算用栄養成分：分析・計算単位]), '') = ''"
	xStr = xStr & "					            THEN Convert(Char, M_FDB商品情報_表示用栄養成分.[表示栄養成分：分析・計算単位])"
	xStr = xStr & "					            ELSE Convert(Char, M_FDB商品情報_計算用栄養成分.[計算用栄養成分：分析・計算単位])"
	xStr = xStr & "					        END "
	xStr = xStr & "     , 表示カロリー   = CASE WHEN IsNull(Convert(Char, M_FDB商品情報_計算用栄養成分.[計算用栄養成分：エネルギー（ｋｃａｌ）]), '') = ''"
	xStr = xStr & "					            THEN Convert(Char, M_FDB商品情報_表示用栄養成分.[表示栄養成分：エネルギー])"
	xStr = xStr & "					            ELSE Convert(Char, M_FDB商品情報_計算用栄養成分.[計算用栄養成分：エネルギー（ｋｃａｌ）])"
	xStr = xStr & "					        END "
	xStr = xStr & "     , 計算用単位     = M_FDB商品情報_計算用栄養成分.[計算用栄養成分：分析・計算単位]"
	xStr = xStr & "     , 計算用カロリー = M_FDB商品情報_計算用栄養成分.[計算用栄養成分：エネルギー（ｋｃａｌ）]"
	xStr = xStr & "     , 変換倍率       = M_FDB栄養成分単位変換.変換倍率"
	xStr = xStr & "     , 不一致フラグ   = CASE WHEN M_FDB商品情報_計算用栄養成分.[計算用栄養成分：分析・計算単位] <> M_FDB栄養成分単位変換.計算単位"
	xStr = xStr & "					            THEN 1 ELSE 0 END"
	xStr = xStr & "  FROM WM_ｶﾛﾘｰ"
	xStr = xStr & " INNER JOIN"
	xStr = xStr & "       (" & afGetSqlJoinTableFdbToFood(3, aplngKigyoCd, 0, aplngSiireSakiNm)
	xStr = xStr & "       ) M_FDB商品関連"
	xStr = xStr	& "    ON WM_ｶﾛﾘｰ.企業CD = M_FDB商品関連.企業CD"
	xStr = xStr	& "   AND WM_ｶﾛﾘｰ.業者CD = M_FDB商品関連.業者CD"
	xStr = xStr	& "   AND WM_ｶﾛﾘｰ.業者食材CD = M_FDB商品関連.業者食材CD"
	xStr = xStr	& "  LEFT JOIN"
	xStr = xStr	& "       M_FDB商品情報_計算用栄養成分"
	xStr = xStr	& "    ON M_FDB商品関連.変換業者CD                 = M_FDB商品情報_計算用栄養成分.業者CD"
	xStr = xStr	& "   AND M_FDB商品関連.メーカーコード             = M_FDB商品情報_計算用栄養成分.メーカーコード"
	xStr = xStr	& "   AND M_FDB商品関連.メーカープライベートコード = M_FDB商品情報_計算用栄養成分.メーカープライベートコード"
	xStr = xStr	& "   AND M_FDB商品関連.共通商品コード             = M_FDB商品情報_計算用栄養成分.共通商品コード"
	xStr = xStr	& "  LEFT JOIN"
	xStr = xStr	& "       M_FDB商品情報_表示用栄養成分"
	xStr = xStr	& "    ON M_FDB商品関連.変換業者CD                 = M_FDB商品情報_表示用栄養成分.業者CD"
	xStr = xStr	& "   AND M_FDB商品関連.メーカーコード             = M_FDB商品情報_表示用栄養成分.メーカーコード"
	xStr = xStr	& "   AND M_FDB商品関連.メーカープライベートコード = M_FDB商品情報_表示用栄養成分.メーカープライベートコード"
	xStr = xStr	& "   AND M_FDB商品関連.共通商品コード             = M_FDB商品情報_表示用栄養成分.共通商品コード"
	xStr = xStr	& "  LEFT JOIN"
	xStr = xStr	& "       M_FDB栄養成分単位変換"
	xStr = xStr	& "    ON WM_ｶﾛﾘｰ.企業CD                           = M_FDB栄養成分単位変換.企業CD"
	xStr = xStr	& "   AND WM_ｶﾛﾘｰ.企業食材CD                       = M_FDB栄養成分単位変換.企業食材CD"
	xStr = xStr	& "   AND WM_ｶﾛﾘｰ.業者CD                           = M_FDB栄養成分単位変換.業者CD"
	xStr = xStr	& "   AND WM_ｶﾛﾘｰ.業者食材CD                       = M_FDB栄養成分単位変換.業者食材CD"
	xStr = xStr	& "   AND M_FDB商品関連.メーカーコード             = M_FDB栄養成分単位変換.メーカーコード"
	xStr = xStr	& "   AND M_FDB商品関連.メーカープライベートコード = M_FDB栄養成分単位変換.メーカープライベートコード"
	xStr = xStr	& "   AND M_FDB商品関連.共通商品コード             = M_FDB栄養成分単位変換.共通商品コード "
	xStr = xStr & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xStr = xStr & "   AND 作成日時  = '" & apSakuseiTime & "'"
	'SQL実行
	objConn.execute xStr,xCnt
	If err <> 0 Then
		Call csOutputLogTxt(Err.Number,"afGetData(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfd60")
		Call asErrorHTML_DATA(SQL_NG)
		Exit Function
	End If
	
	'FDB商品情報項目の更新(企業登録分)
	xStr = ""
	xStr = xStr & "UPDATE WM_ｶﾛﾘｰ"
	xStr = xStr & "   SET 計算単位       = CASE WHEN IsNull(Convert(Char, M_FDB商品情報_計算用栄養成分_企業.[計算用栄養成分：分析・計算単位]), '') = ''"
	xStr = xStr & "					            THEN Convert(Char, M_FDB商品情報_表示用栄養成分_企業.[表示栄養成分：分析・計算単位])"
	xStr = xStr & "					            ELSE Convert(Char, M_FDB商品情報_計算用栄養成分_企業.[計算用栄養成分：分析・計算単位])"
	xStr = xStr & "					        END "
	xStr = xStr & "     , 表示カロリー   = CASE WHEN IsNull(Convert(Char, M_FDB商品情報_計算用栄養成分_企業.[計算用栄養成分：エネルギー（ｋｃａｌ）]), '') = ''"
	xStr = xStr & "					            THEN Convert(Char, M_FDB商品情報_表示用栄養成分_企業.[表示栄養成分：エネルギー])"
	xStr = xStr & "					            ELSE Convert(Char, M_FDB商品情報_計算用栄養成分_企業.[計算用栄養成分：エネルギー（ｋｃａｌ）])"
	xStr = xStr & "					        END "
	xStr = xStr & "     , 計算用単位     = M_FDB商品情報_計算用栄養成分_企業.[計算用栄養成分：分析・計算単位]"
	xStr = xStr & "     , 計算用カロリー = M_FDB商品情報_計算用栄養成分_企業.[計算用栄養成分：エネルギー（ｋｃａｌ）]"
	xStr = xStr & "     , 変換倍率       = M_FDB栄養成分単位変換.変換倍率"
	xStr = xStr & "     , 不一致フラグ   = CASE WHEN M_FDB商品情報_計算用栄養成分_企業.[計算用栄養成分：分析・計算単位] <> M_FDB栄養成分単位変換.計算単位"
	xStr = xStr & "					            THEN 1 ELSE 0 END"
	xStr = xStr & "  FROM WM_ｶﾛﾘｰ"
	xStr = xStr & " INNER JOIN"
	xStr = xStr & "       (" & afGetSqlJoinTableFdbToFood(3, aplngKigyoCd, 1, aplngSiireSakiNm)
	xStr = xStr & "       ) M_FDB商品関連"
	xStr = xStr	& "    ON WM_ｶﾛﾘｰ.企業CD = M_FDB商品関連.企業CD"
	xStr = xStr	& "   AND WM_ｶﾛﾘｰ.業者CD = M_FDB商品関連.業者CD"
	xStr = xStr	& "   AND WM_ｶﾛﾘｰ.業者食材CD = M_FDB商品関連.業者食材CD"
	xStr = xStr	& "  LEFT JOIN"
	xStr = xStr	& "       M_FDB商品情報_計算用栄養成分_企業"
	xStr = xStr	& "    ON M_FDB商品関連.変換業者CD                 = M_FDB商品情報_計算用栄養成分_企業.企業CD"
	xStr = xStr	& "   AND M_FDB商品関連.メーカーコード             = M_FDB商品情報_計算用栄養成分_企業.メーカーコード"
	xStr = xStr	& "   AND M_FDB商品関連.メーカープライベートコード = M_FDB商品情報_計算用栄養成分_企業.メーカープライベートコード"
	xStr = xStr	& "   AND M_FDB商品関連.共通商品コード             = M_FDB商品情報_計算用栄養成分_企業.共通商品コード"
	xStr = xStr	& "  LEFT JOIN"
	xStr = xStr	& "       M_FDB商品情報_表示用栄養成分_企業"
	xStr = xStr	& "    ON M_FDB商品関連.変換業者CD                 = M_FDB商品情報_表示用栄養成分_企業.企業CD"
	xStr = xStr	& "   AND M_FDB商品関連.メーカーコード             = M_FDB商品情報_表示用栄養成分_企業.メーカーコード"
	xStr = xStr	& "   AND M_FDB商品関連.メーカープライベートコード = M_FDB商品情報_表示用栄養成分_企業.メーカープライベートコード"
	xStr = xStr	& "   AND M_FDB商品関連.共通商品コード             = M_FDB商品情報_表示用栄養成分_企業.共通商品コード"
	xStr = xStr	& "  LEFT JOIN"
	xStr = xStr	& "       M_FDB栄養成分単位変換"
	xStr = xStr	& "    ON WM_ｶﾛﾘｰ.企業CD                           = M_FDB栄養成分単位変換.企業CD"
	xStr = xStr	& "   AND WM_ｶﾛﾘｰ.企業食材CD                       = M_FDB栄養成分単位変換.企業食材CD"
	xStr = xStr	& "   AND WM_ｶﾛﾘｰ.業者CD                           = M_FDB栄養成分単位変換.業者CD"
	xStr = xStr	& "   AND WM_ｶﾛﾘｰ.業者食材CD                       = M_FDB栄養成分単位変換.業者食材CD"
	xStr = xStr	& "   AND M_FDB商品関連.メーカーコード             = M_FDB栄養成分単位変換.メーカーコード"
	xStr = xStr	& "   AND M_FDB商品関連.メーカープライベートコード = M_FDB栄養成分単位変換.メーカープライベートコード"
	xStr = xStr	& "   AND M_FDB商品関連.共通商品コード             = M_FDB栄養成分単位変換.共通商品コード "
	xStr = xStr & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xStr = xStr & "   AND 作成日時  = '" & apSakuseiTime & "'"
	'SQL実行
	objConn.execute xStr,xCnt
	If err <> 0 Then
		Call csOutputLogTxt(Err.Number,"afGetData(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfd60")
		Call asErrorHTML_DATA(SQL_NG)
		Exit Function
	End If
	
	'計算単位不一致
	If apStrChange <> "" Then
		xStr = ""
		xStr = xStr & "DELETE "
		xStr = xStr & "  FROM WM_ｶﾛﾘｰ"
		xStr = xStr & " WHERE SESSIONID     = '" & Session.SessionID & "'"
		xStr = xStr & "   AND 作成日時      = '" & apSakuseiTime & "'"
		xStr = xStr & "   AND 不一致フラグ  = 0"
		'SQL実行
		objConn.execute xStr,xCnt
		If err <> 0 Then
			Call csOutputLogTxt(Err.Number,"afGetData(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfd60")
			Call asErrorHTML_DATA(SQL_NG)
			Exit Function
		End If
	End If
	
	'初回なので0を渡す
	apintSerchHoukou = 0
	
	'正常終了
	afGetData = True
	
End Function
%>

<%
Sub asEditMeisai
'************************************************************************
'*  関数名　　: Sub asEditMeisai
'*  版数　　　: 001
'*  機能概要　: 明細に表示するデータの格納
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/08/01 Ver 001 版数を001とする  by t.tanaka
'*          　: 2009/04/14 Rev 9.4.14 表示項目追加・ﾛｸﾞ出力部修正  by tamura
'************************************************************************

	xStr = " SELECT * FROM WM_ｶﾛﾘｰ"
	xStr = xStr &	" WHERE SESSIONID = '" & Session.SessionID & "'"
	xStr = xStr &	" AND 作成日時 = '" & apSakuseiTime & "'"
	xStr = xStr &	" ORDER BY 企業食材CD, 業者食材CD"	
	'検索結果を配列に格納
	apResult = cfMkSearchTbl(xStr,apintSerchHoukou,Cint(apintKensu),apintRecNum,aplngTotalCnt,apstrMstData,false)
	select case apResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML_DATA(SQL_DATA_NONE)
		exit sub
	case SQL_NG
	'エラー
		Call csOutputLogTxt(Err.Number,"asEditMeisai(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfd60")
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
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/08/01 Ver 001 版数を001とする  by t.tanaka
'*          　: 2009/04/14 Rev 9.4.14 表示項目追加  by tamura
'*          　: Rev 17.3.17 仕入先CD違いの同食材表示時の不具合対応（業者CDをhidden値に追加） by 土井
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

Const ChangeCOL = "orange"

'HTML作成	
%>
	
<body onload = "CommandRedrawOK();frmAction.hidOldKensu.value=frmAction.selPage.value;">
	<form action="meisai.asp" method="post" name="frmAction" target="_self">

	<!--ボタン・件数部-->
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" WIDTH="950px" height="100%">
	<tr><td>
<%
	'改ページボタン表示判別
	select case apResult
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
	end select
%>
		<!-- ボタン表示(ボタン全使用可) -->
		<div id="Layer_Buttom" style="position:absolute; z-index:1;top:10px;overflow: hidden;">
		<table ALIGN="center" WIDTH="950px" BORDER="0" CELLSPACING="1" CELLPADDING="1">
<!--		<div id="Layer_Buttom" style="position:absolute; width:950px; height:80%; z-index:1; left:5px; top: 5px;overflow: auto;">-->
			<td width="30%" align="right"><%=xButtonBack%></td>
			<td NOWRAP align="center" width="40%">
			<table align="center" border="1" cellPadding="1" cellSpacing="1" width="100%">
			<tr><td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" height="21px" align="center">
				<font color="white">件数：</font>
				<font color="white"><strong><% = aplngTotalCnt %></strong></font>
				<font color="white">件（</font>
				<select name="selPage" style="WIDTH: 45px" onchange="if(afCheckData() == true){MovePage(this.value);}else{frmAction.selPage.value=frmAction.hidOldKensu.value;}">
				<%for xIdx=1 to (clng(aplngTotalCnt)+clng(apintKensu)-1)\clng(apintKensu)
					if xIdx = clng(apintRecNum)/clng(apintKensu)+1 then
						%><option value="<%=xIdx%>" selected><%=xIdx%></option><%
					else
						%><option value="<%=xIdx%>"><%=xIdx%></option><%
					end if
				next%></select>
				<input type="hidden" name="hidOldKensu">
				<font color="white"> / <% = (clng(aplngTotalCnt)+clng(apintKensu)-1)\clng(apintKensu) %>ページ）
				</font></td></tr>
			</table></div></td>
		<td align="left" width="33%"><%=xButtonNext%></td></tr>
	</table>
	<%'▼Rev 9.12.8	add▼%>
	<%if apFoodInfoUserflg = "1" then%>
	<table ALIGN="center" WIDTH="950px">
	<tr><td width="*" >
	<input type="button" value="全選択" onclick="afAllCheckOn()"><input type="button" value="全解除" onclick="afAllCheckOff()"><input type="button" value="カロリー計算" onclick="if(afMisentakuCheck()==true){afCalKeisan()}"></td>
	<td width="310px" ALIGN="right" bgcolor="<%=ChangeCOL%>">前回登録時の計算単位が現在の計算単位と異なる食材</td></tr>
	</table>
	<%end if%>
	<%'▲by Seike	end▲%>
	<table ALIGN="center" WIDTH="950px" ALIGN="left" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<%=MASTER_TABLE_BORDERCOLOR%>" bordercolordark="<%=MASTER_TABLE_BORDERCOLORDARK%>" bordercolorlight="<%=MASTER_TABLE_BORDERCOLORLIGHT%>">
	<div id="Layer_Top" style="position:absolute;width:950px; height:22px; z-index:1; left:5px; top: 55px;overflow: hidden;">
	<tr height="22px" bgcolor="<%=MASTER_TABLE_TITLE%>">
		<%'▼Rev 9.12.8	add▼%>
		<%if apFoodInfoUserflg = "1" then%>
		<td noWrap width="4%" ALIGN="center">&nbsp;</td>
		<%end if%>
		<%'▲by Seike	end▲%>
		<td noWrap width="12%" ALIGN="center"><font color="white">企業食材ｺｰﾄﾞ</font></td>
		<td noWrap width="16%" ALIGN="center"><font color="white">企業食材名称</font></td>
		<td noWrap width="12%" ALIGN="center"><font color="white">業者食材ｺｰﾄﾞ</font></td>
		<td noWrap width="16%" ALIGN="center"><font color="white">業者食材名称</font></td>
		<%'▼Rev 9.12.8	add▼%>
		<%if apFoodInfoUserflg = "1" then%>
		<td noWrap width="11%" ALIGN="center"><font color="white">計算単位</font></td>
		<td noWrap width="7%" ALIGN="center"><font color="white">表示ｶﾛﾘｰ</font></td>
		<%end if%>
		<%'▲by Seike	end▲%>
		<td noWrap width="7%" ALIGN="center"><font color="white">カロリー</font></td>
		<td noWrap width="7%" ALIGN="center"><font color="white">換算係数</font></td>
		<td noWrap width="4%" ALIGN="center"><font color="white">調理単位</font></td>
		<td noWrap width="4%" ALIGN="center"><font color="white">調理倍率</font></td>
		<td noWrap width="4%" ALIGN="center"><font color="white">単価単位</font></td></tr><!--</table></Div>
	<!--<table ALIGN="center" WIDTH="950px" ALIGN="left" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<%=MASTER_TABLE_BORDERCOLOR%>" bordercolordark="<%=MASTER_TABLE_BORDERCOLORDARK%>" bordercolorlight="<%=MASTER_TABLE_BORDERCOLORLIGHT%>">-->
	<%
	for xIdx = 0 to ubound(apstrMstData,2)
	%>
	<%'▼Rev 9.12.8 upd▼%>	
	<%if apstrMstData(18,xIdx) = "1" then%>
	<tr height="22px" bgcolor="<%=ChangeCOL%>">
	<%else%>
	<tr height="22px" bgcolor="<%=MASTER_TABLE_FIELD%>">
	<%end if%>
	<%'▲by Seike	end▲%>
		<%'▼Rev 9.12.8	add▼%>
		<%if apFoodInfoUserflg = "1" then%>
		<td width="4%">
			<%if isnull(apstrMstData(17,xIdx))=false then%>
				<%if apstrMstData(17,xIdx) <> 0 then%>
					<input type="checkbox" name="chkChange" value="1">
				<%else%>
					<input type="checkbox" name="chkChange" value="1" disabled>
				<%end if%>
			<%else%>
			<input type="checkbox" name="chkChange" value="1" disabled>
			<%end if%>
		</td>
		<%end if%>
		<%'▲by Seike	end▲%>
		<td  ALIGN="left" width="12%"><%=apstrMstData(3,xIdx)%>
		<input type="hidden" name="hidKigyoShokuzaiCd" value="<% = apstrMstData(3,xIdx) %>"></td>
		<td  ALIGN="left" width="16%"><%=apstrMstData(4,xIdx)%></td>
		<td  ALIGN="left" width="12%"><%=apstrMstData(5,xIdx)%>
		<input type="hidden" name="hidGyoshaShokuzaiCd" value="<% = apstrMstData(5,xIdx) %>"></td>
		<td  ALIGN="left" width="16%"><%=apstrMstData(6,xIdx)%></td>
		<%'▼Rev 9.12.8	add▼%>
		<%if apFoodInfoUserflg = "1" then%>
		<td  ALIGN="left" width="11%">
			<% if ((apstrMstData(13,xIdx) = "") or (isnull(apstrMstData(13,xIdx)))) then%>
				&nbsp;
			<% else %>
				<%=apstrMstData(13,xIdx)%>
			<% end if%>
		</td>
		<td  ALIGN="center" width="7%">
			<% if ((apstrMstData(14,xIdx) = "") or (isnull(apstrMstData(14,xIdx)))) then%>
				&nbsp;
			<% else %>
				<%=apstrMstData(14,xIdx)%>
			<% end if%>
		</td>
		<%end if%>
		<%'▲by Seike	end▲%>
		<td  ALIGN="center" width="7%">
			<input type="text" name="txtKcal" value="<%=apstrMstData(8,xIdx)%>"; style="HEIGHT: 22px; WIDTH:66px" maxlength="10" style="text-ALIGN:right"></td>
		<td  ALIGN="center" width="7%">
			<input type="text" name="txtKanzanKesu" value="<%=replace(formatnumber(apstrMstData(9,xIdx),3,true,false,True),",","") %>"; style="HEIGHT: 22px; WIDTH: 66px" maxlength="10" style="text-ALIGN:right"></td>
		<td  ALIGN="left" width="4%"><%=apstrMstData(10,xIdx)%></td>
		<td  ALIGN="right" width="4%"><%=cfSetZero(apstrMstData(11,xIdx))%></td>
		<td  ALIGN="left" width="4%"><%=apstrMstData(12,xIdx)%></td></tr>
		<%'▼Rev 9.12.8	add▼%>
		<%if apFoodInfoUserflg = "1" then%>
		<input type="hidden" name="hidKeisanCal" value="<%=apstrMstData(16,xIdx)%>">
		<input type="hidden" name="hidHenkanbairitu" value="<%=apstrMstData(17,xIdx)%>">
		<%end if%>
		<%'▲by Seike	end▲%>
        <input type="hidden" name="hidGyoshaCd" value="<% = apstrMstData(7,xIdx) %>">
	<%	
	next
	%>
	</div>
	</table>
	<br><br>
		<input type="hidden" name="selHyoujiKensuList" value="<%=apintKensu%>">
		<input type="hidden" name="hidSakuseiTime" value="<%=apSakuseiTime%>">
		<input type="hidden" name="hidKensakuHoukou" value="<%=apintSerchHoukou%>">
		<input type="hidden" name="hidRcdNumber" value="<%=apintRecNum%>">
		<input type="hidden" name="hidPhaseFlg">
	</form>
	</td>
	</tr>
	</table>
	</body>
	</html>
<%call cfChgStrToNum%>
<%call cfFormatNumber%>
<script Language="JavaScript">
<!--
function MovePage(xNum)
{
	frmAction.hidKensakuHoukou.value=1;
	frmAction.hidPhaseFlg.value=2;
	frmAction.hidRcdNumber.value=<% = apintKensu%> * (xNum - 2);
	frmAction.submit();
}

<%
	Call csFuncIsBlank
	Call csFuncIsNumeric
	Call csFuncIsNumeric2 
	%>
	
// 更新データチェック
function afCheckData() {
<%Dim apIdx %>
<%If UBound(apstrMstData, 2) = 0 Then %>
	if(csFuncIsNumeric(frmAction.txtKanzanKesu) == false){return false;}
	if(frmAction.txtKcal.value != '') {//ｶﾛﾘｰが入力されてたら
			// 換算係数未入力チェック
			if(csFuncIsBlank(frmAction.txtKanzanKesu, "換算係数") == false){return false;}
			// カロリー・数値チェック(数値6桁,小数点以下3桁)
			if(csFuncIsNumeric(frmAction.txtKcal) == false){return false;}
			if(csFuncIsNumeric2(frmAction.txtKcal, 6, 3) == false){return false;}
			// 換算係数数値チェック(数値6桁,小数点以下3桁)
			if(csFuncIsNumeric(frmAction.txtKanzanKesu) == false){return false;}
			if(csFuncIsNumeric2(frmAction.txtKanzanKesu, 6, 3) == false){return false;}
			// カロリー・マイナスチェック
			if(frmAction.txtKcal.value < 0){
				alert("カロリーにマイナス値は設定できません");
				frmAction.txtKcal.focus();
				return false;
			}
			// 換算係数・マイナスチェック
			if(frmAction.txtKanzanKesu.value <= 0){
				alert("換算係数には0以下の値は設定できません");
				frmAction.txtKanzanKesu.focus();
				return false;
			}
		}
	return true;
<% Else %>
	<%For apIdx = 0 To UBound(apstrMstData, 2) %>
		if(csFuncIsNumeric(frmAction.txtKanzanKesu[<%=apIdx%>]) == false){return false;}
		if(frmAction.txtKcal[<%=apIdx%>].value != '') {//ｶﾛﾘｰが入力されてたら
				// 換算係数未入力チェック
				if(csFuncIsBlank(frmAction.txtKanzanKesu[<%=apIdx%>], "換算係数") == false){return false;}
				// カロリー・数値チェック(数値6桁,小数点以下3桁)
				if(csFuncIsNumeric(frmAction.txtKcal[<%=apIdx%>]) == false){return false;}
				if(csFuncIsNumeric2(frmAction.txtKcal[<%=apIdx%>], 6, 3) == false){return false;}
				// 換算係数数値チェック(数値6桁,小数点以下3桁)
				if(csFuncIsNumeric(frmAction.txtKanzanKesu[<%=apIdx%>]) == false){return false;}
				if(csFuncIsNumeric2(frmAction.txtKanzanKesu[<%=apIdx%>], 6, 3) == false){return false;}
				// カロリー・マイナスチェック
				if(frmAction.txtKcal[<%=apIdx%>].value < 0){
					alert("カロリーにマイナス値は設定できません");
					frmAction.txtKcal[<%=apIdx%>].focus();
					return false;
				}
				// 換算係数・マイナスチェック
				if(frmAction.txtKanzanKesu[<%=apIdx%>].value <= 0){
					alert("換算係数には0以下の値は設定できません");
					frmAction.txtKanzanKesu[<%=apIdx%>].focus();
					return false;
				}
			}
	<%Next %>
	return true;
<%End If %>
}
//'▼Rev 9.12.8 add▼
//カロリー自動計算実行
function afCalKeisan(){
<%If UBound(apstrMstData, 2) = 0 Then %>
		if (frmAction.chkChange.checked==true){
			// 換算係数数値未入力チェック
			if(csFuncIsBlank(frmAction.txtKanzanKesu, "換算係数") == false){return false;}
			// 換算係数数値チェック(数値6桁,小数点以下3桁)
			if(csFuncIsNumeric(frmAction.txtKanzanKesu) == false){return false;}
			if(csFuncIsNumeric2(frmAction.txtKanzanKesu, 6, 3) == false){return false;}
			// 換算係数・マイナスチェック
			if(frmAction.txtKanzanKesu.value <= 0){
				alert("換算係数には0以下の値は設定できません");
				frmAction.txtKanzanKesu.focus();
				return false;
			}
			if (confirm('カロリーの自動計算を行いますか？')==false){
				return false;
			}
			//計算(カロリー = 計算用カロリー　÷　変換倍率 × 換算係数)
			frmAction.txtKcal.value = frmAction.hidKeisanCal.value / frmAction.hidHenkanbairitu.value * frmAction.txtKanzanKesu.value
			//計算結果の小数点4桁目を四捨五入
			frmAction.txtKcal.value = csRoundNumber(frmAction.txtKcal.value)
		}
	return true;
<% Else %>
	<%For apIdx = 0 To UBound(apstrMstData, 2) %>
		if (frmAction.chkChange[<%=apIdx%>].checked==true){
			// 換算係数数値未入力チェック
			if(csFuncIsBlank(frmAction.txtKanzanKesu[<%=apIdx%>], "換算係数") == false){return false;}
			// 換算係数数値チェック(数値6桁,小数点以下3桁)
			if(csFuncIsNumeric(frmAction.txtKanzanKesu[<%=apIdx%>]) == false){return false;}
			if(csFuncIsNumeric2(frmAction.txtKanzanKesu[<%=apIdx%>], 6, 3) == false){return false;}
			// 換算係数・マイナスチェック
			if(frmAction.txtKanzanKesu[<%=apIdx%>].value <= 0){
				alert("換算係数には0以下の値は設定できません");
				frmAction.txtKanzanKesu[<%=apIdx%>].focus();
				return false;
			}
		}
	<%Next %>
	<%'■入力チェック後にconfirm■%>
	if (confirm('カロリーの自動計算を行いますか？')==false){
		return false;
	}
	<%For apIdx = 0 To UBound(apstrMstData, 2) %>
			if (frmAction.chkChange[<%=apIdx%>].checked==true){
			//計算(カロリー = 計算用カロリー　÷　変換倍率 × 換算係数)
			frmAction.txtKcal[<%=apIdx%>].value = frmAction.hidKeisanCal[<%=apIdx%>].value / frmAction.hidHenkanbairitu[<%=apIdx%>].value * frmAction.txtKanzanKesu[<%=apIdx%>].value 
			//計算結果の小数点4桁目を四捨五入
			frmAction.txtKcal[<%=apIdx%>].value = csRoundNumber(frmAction.txtKcal[<%=apIdx%>].value)
			}
	<%Next %>
	return true;
<%End If %>
}

<%'▼チェックボックス未選択チェック▼%>
function afMisentakuCheck(){
<%If UBound(apstrMstData, 2) = 0 Then %>
		if (frmAction.chkChange.disabled==false){
			if(frmAction.chkChange.checked==false){
				alert('カロリー計算を行う食材にチェックを付けてください')
			}
		}else{
			alert('カロリー計算可能な食材が存在しません')
		}
		return true;
<% Else %>
	var xflg
	xflg = 0
	<%For apIdx = 0 To UBound(apstrMstData, 2) %>
		if (frmAction.chkChange[<%=apIdx%>].disabled==false){
			if(frmAction.chkChange[<%=apIdx%>].checked==true){
				xflg=1
			}
		}
	<%Next %>
	if(xflg==1){
		return true;
	}else{
		alert('カロリー計算を行う食材にチェックを付けてください')
	}
<%End If %>
}
//■全選択■
function afAllCheckOn(){
<%If UBound(apstrMstData, 2) = 0 Then %>
		if (frmAction.chkChange.disabled==false){
			frmAction.chkChange.checked=true;
		}
		return true;
<% Else %>
	<%For apIdx = 0 To UBound(apstrMstData, 2) %>
		if (frmAction.chkChange[<%=apIdx%>].disabled==false){
			frmAction.chkChange[<%=apIdx%>].checked=true;
		}
	<%Next %>
	return true;
<%End If %>
}
//■全解除■
function afAllCheckOff(){
<%If UBound(apstrMstData, 2) = 0 Then %>
		if (frmAction.chkChange.disabled==false){
			frmAction.chkChange.checked=false;
		}
		return true;
<% Else %>
	<%For apIdx = 0 To UBound(apstrMstData, 2) %>
		if (frmAction.chkChange[<%=apIdx%>].disabled==false){
			frmAction.chkChange[<%=apIdx%>].checked=false;
		}
	<%Next %>
	return true;
<%End If %>
}
//■四捨五入■
function csRoundNumber(apcurNumber){
	var apResult	//変換後数値
	apcurNumber=Math.round(Number(apcurNumber*1000));	
	//切捨て	
	apcurNumber=Number(apcurNumber/1000)/Number(0.001);
	//四捨五入
	apcurNumber=Math.round(Number(apcurNumber));
	//数値設定
	apResult=Number(apcurNumber)/1000;
	return(apResult)
}
//'▲by Seike	end▲
//-->
</script>
<%
end sub
%>

<%
'▼Rev 9.12.8	add▼
function afGetFoodInfoKigyo()
'************************************************************************
'*  関数名　　    : function afGetArray_KigyoShiire() 
'*  版数　　　    : 001
'*  機能概要　    : 食の安心情報サービス使用区分取得
'*  引数　　　    : 無し
'*  戻り値　　    : True or false
'*  備考　　　    : 
'*  更新履歴　    : 2009/12/8	新規作成	by Seike
'************************************************************************

	afGetFoodInfoKigyo = false	
	
	Dim xTempCnt	'検索用カウント
	Dim xTempTbl()	'検索用テーブル
	
	'■食の安心情報サービスを利用しているかをチェック■
	xStr = " Select M_企業.企業CD ,M_企業修正.食の安心情報サービス使用区分 from M_企業 "
	xStr = xStr & " left join M_企業修正 on M_企業.企業CD = M_企業修正.企業CD "
	xStr = xStr & " where M_企業.企業CD = " & aplngKigyoCd
	'■検索結果の取得■
	apResult = cfMkArraySearchData(xStr,xTempCnt,xTempTbl,false)
	select case apResult
		'■成功時、情報を保持■
		case SQL_SUCCESS
		apFoodInfoUserflg = xTempTbl(1,0)
		'■DBエラー時処理■
		case SQL_NG
			agintError = 99
			call csOutputLogTxt(Err.Number,"afGetFoodInfoKigyo(list.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfd60")
			call asErrorHTML()
			exit function
	end select	
	
	afGetFoodInfoKigyo = true
	
end function
'▲by Seike		end▲
%>

<%
Sub asEditEndHTML
'************************************************************************
'*  関数名　　: Sub asEditEndHTML() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/08/01 Ver 001 版数を001とする  by t.tanaka
'************************************************************************
%>
	<body onload = "CommandRedrawNone();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<center>
		<font color="red"><strong>更新が終了しました。</strong></font>
	</center>
	</td></tr></table>
	</body>
	</html>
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
'*  更新履歴　: 2006/08/01 Ver 001 版数を001とする  by t.tanaka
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
	<body onload = "CommandRedrawNone();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<center>
		<font color="red"><strong><%=xMsg%></strong></font>
	</center>
	</td></tr></table>
	</body>
	</html>
<%	
end sub
%>
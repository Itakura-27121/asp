<%@ Language=VBScript %>
<% Option Explicit %>
<%Response.Buffer = TRUE%>
<%
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名	: crw.asp
'*  版数		: 005
'*  機能概要	: 本部受注照会のプレビュー画面を作成
'*  備考		:
'*  更新履歴	: 2005/03/24 Ver 001 版数を001とする  by 山村
'*				: 2005/06/01 Ver 002 発注制御食材対応  by toho大森
'*				: 2005/06/21 Ver 003 発注数量出力対応  by toho大森
'*				: 2008/11/05 Ver 8.11.5 [発注数、店舗:"選択無し"]でのプレビュー時エラー対応 by 飯塚
'*				: 2010/04/05 Ver 005 SVF化 by 飯塚
'*				: 2011/04/22 Ver 11.4.22 検索条件「ﾒﾆｭｰ分類1・2」、ｶﾚﾝﾀﾞｰ表示の追加 by 高木
'************************************************************************
	
	'■ 変数宣言
	Dim apintErrCd			'エラーコード
	Dim apstrSysDate		'システム日付
	Dim aplngKigyoCd		'ログオン企業CD
	'前画面入力値
	Dim apstrSelTenpoCd			'選択店舗CD(NOSELECT:選択なし その他:選択店舗CD)
	Dim apstrSelBumonCd			'選択部門CD(NOSELECT:選択なし その他:選択部門CD)
	Dim apstrSelKamokuCd		'選択科目CD(NOSELECT:選択なし その他:選択科目CD)
	Dim apstrSelDate			'引継基点日	
	Dim apintSelOrder			'ソート順(0:ﾒﾆｭｰ/食材 1:食材/ﾒﾆｭｰ)
	Dim apintSelTani			'表示項目(0:ﾒﾆｭｰ/食材 1:ﾒﾆｭｰ 2:食材)
	Dim apintSelDisp			'食材CD表示(0:非表示 1:表示)
	Dim apintSelCalc			'表示数値(0:計算値(単価単位) 1:発注数(発注単位))
	
	Dim agstrTenpoMenuFlg			'店舗ﾒﾆｭｰﾌﾗｸﾞ（0:業態ﾒﾆｭｰ、1:店舗ﾒﾆｭｰ）
	Dim apintMenuBunruiHacchuKbn	'ﾒﾆｭｰ分類別発注区分（0:区分を行わない　1:区分を行う）
	Dim apintMenuBunrui1SelectFlg	'ﾒﾆｭｰ分類1の選択ﾌﾗｸﾞ（0:選択なし、1:合計、2:ﾒﾆｭｰ分類選択）
	Dim apintMenuBunrui2SelectFlg	'ﾒﾆｭｰ分類2の選択ﾌﾗｸﾞ（0:選択なし、2:ﾒﾆｭｰ分類選択）
	Dim apstrSelMenuBunrui1Cd		'選択ﾒﾆｭｰ分類1CD(NOSELECT:選択なし その他:"合計" 又は 選択ﾒﾆｭｰ分類1CD)
	Dim apstrSelMenuBunrui2Cd		'選択ﾒﾆｭｰ分類2CD(NOSELECT:選択なし その他:選択ﾒﾆｭｰ分類2CD)
	Dim apintMenuBunruiIndex		'ﾒﾆｭｰ分類1かﾒﾆｭｰ分類2かの判断ｲﾝﾃﾞｯｸｽ
	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
<title>入荷予定一覧</title>
</head>
<script language="javascript">
<!--

// ブラウザの戻るボタンを無効化
history.forward();

function ajPrevOn()
{
	parent.fraCommand.preview.disabled=false;
	parent.fraCommand.preview.src="../images/preview.gif";
}

//-->
</script>

<%
	'主処理
	Call asMain
%>

<%
Sub asMain()
'************************************************************************
'*  関数名		: asMain() 
'*  版数		: 001
'*  機能概要	: ﾒｲﾝ処理
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴	: 2005/03/18 Ver 001 版数を001とする  by 山村
'*				: 2005/06/21 Ver 002 発注数量出力対応  by toho大森
'*				: 2011/04/22 Ver 11.4.22 検索条件「ﾒﾆｭｰ分類1・2」、ｶﾚﾝﾀﾞｰ表示の追加 by 高木
'************************************************************************
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'******* 進捗バー 初期化 *******
	apcntStatus=20
	Call csSetPGSTATUS_H()
	
	
	'DB接続
	Call cfConnectDatabase
	
	'操作監視履歴(検索開始)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteLog(False, apstrSysDate)
	End If
	
	'******* 進捗バー +1 *******
	Call csSetPGSTATUS_Bar(1)
	
	'ｼｽﾃﾑ/前画面引継値を取得
	aplngKigyoCd     = CLng(Trim(CStr(Session("Wk_ComCd"))))
	apstrSysDate     = cfSetDatetime()
	apstrSelTenpoCd  = Trim(CStr(Request("selTenpo")))
	apstrSelBumonCd  = Trim(CStr(Request("selBumon")))
	apstrSelKamokuCd = Trim(CStr(Request("selKamoku")))
	apstrSelDate     = Request("selYear") & "/" & Request("selMonth") & "/" & Request("selDay")					
	apintSelTani     = CInt(Trim(CStr(Request("radTani"))))
	apintSelOrder    = CInt(Trim(CStr(Request("radOrder"))))
	apintSelDisp     = CInt(Trim(CStr(Request("radDisp"))))
	apintSelCalc     = CInt(Trim(CStr(Request("radCalc"))))
	
	apintMenuBunruiHacchuKbn = Request("hidMenuBunruiHacchuKbn")	'--- ﾒﾆｭｰ分類別発注区分
	apstrSelMenuBunrui1Cd = Trim(CStr(Request("selMenuBunrui1")))	'--- ﾒﾆｭｰ分類1
	apstrSelMenuBunrui2Cd = Trim(CStr(Request("selMenuBunrui2")))	'--- ﾒﾆｭｰ分類2
	
	Select Case apstrSelMenuBunrui1Cd								'--- ﾒﾆｭｰ分類1選択ﾌﾗｸﾞ
		Case "NOSELECT"
			apintMenuBunrui1SelectFlg = "0"
		Case "0"
			apintMenuBunrui1SelectFlg = "1"
		Case Else
			apintMenuBunrui1SelectFlg = "2"
	End Select

	Select Case apstrSelMenuBunrui2Cd								'--- ﾒﾆｭｰ分類2選択ﾌﾗｸﾞ
		Case "NOSELECT"
			apintMenuBunrui2SelectFlg = "0"
		Case Else
			apintMenuBunrui2SelectFlg = "2"
	End Select

	
	'******* 進捗バー +1 *******
	Call csSetPGSTATUS_Bar(1)
	
	'ワークデータ登録処理実行
	If Not afInsertWorkData() Then
		Call asErrorHTML
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'******* 進捗バー +1 *******
	Call csSetPGSTATUS_Bar(1)
	
	
	'ワークデータの帳票表示名を更新
	If Not afUpdateWorkDataDisplayName() Then
		Call asErrorHTML
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'******* 進捗バー +1 *******
	Call csSetPGSTATUS_Bar(1)
 	
 	
 	'帳票出力処理実行
 	If Not afOpenRpt() Then
 		Call asErrorHTML
		Call cfCloseDatabase
		Exit Sub
 	End If
 	
 	'DB接続解除
 	Call cfCloseDatabase
 	
End Sub
%>


<%
function afInsertWorkData
'************************************************************************
'*  関数名		: afInsertWorkData
'*  版数		: 004
'*  機能概要	: WK作成
'*  引数		: なし
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴	: 2005/03/18 Ver 001 版数を001とする  by 山村
'*				: 2005/06/01 Ver 002 発注制御食材対応  by toho大森
'*				: 2008/11/05 Ver 8.11.5 [発注数、店舗:"選択無し"]でのプレビュー時エラー対応 by 飯塚
'*				: 2010/04/05 Ver 004 SVF化 by 鈴木
'*				: 2011/04/22 Ver 11.4.22 検索条件「ﾒﾆｭｰ分類1・2」、ｶﾚﾝﾀﾞｰ表示の追加 by 高木
'*              : Rev 12.5.17 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
	Dim xSql
	Dim xSqlInsert
	Dim xIdx
	Dim xCount	

	Dim xTenpoCd
	Dim xTenpoMenuFlg
	Dim xTable
	
On Error Resume Next
	
	afInsertWorkData = False
	
	'共通のINSERT句を作成しておく
	xSqlInsert = ""
	xSqlInsert = xSqlInsert & "INSERT INTO SVH_ﾒﾆｭｰ食材一覧"
	xSqlInsert = xSqlInsert & "     ( SESSIONID"
	xSqlInsert = xSqlInsert & "     , 作成日時"
	xSqlInsert = xSqlInsert & "     , 企業CD"
	xSqlInsert = xSqlInsert & "     , 店舗CD"
	xSqlInsert = xSqlInsert & "     , 部門CD"
	xSqlInsert = xSqlInsert & "     , 部門名称"
	xSqlInsert = xSqlInsert & "     , 科目CD"
	xSqlInsert = xSqlInsert & "     , 科目名称"
	xSqlInsert = xSqlInsert & "     , ﾒﾆｭｰCD"
	xSqlInsert = xSqlInsert & "     , ﾒﾆｭｰ名称"
	xSqlInsert = xSqlInsert & "     , 食材CD"
	xSqlInsert = xSqlInsert & "     , 食材名称"
	xSqlInsert = xSqlInsert & "     , 単位"
	xSqlInsert = xSqlInsert & "     , 半製品CD"
	xSqlInsert = xSqlInsert & "     , 発注区分"
	xSqlInsert = xSqlInsert & "     , 納品日"
	xSqlInsert = xSqlInsert & "     , 納品数量1"
	xSqlInsert = xSqlInsert & "     , 納品数量2"
	xSqlInsert = xSqlInsert & "     , 納品数量3"
	xSqlInsert = xSqlInsert & "     , 納品数量4"
	xSqlInsert = xSqlInsert & "     , 納品数量5"
	xSqlInsert = xSqlInsert & "     , 納品数量6"
	xSqlInsert = xSqlInsert & "     , 納品数量7"
	xSqlInsert = xSqlInsert & "     , ﾒﾆｭｰ数量1"
	xSqlInsert = xSqlInsert & "     , ﾒﾆｭｰ数量2"
	xSqlInsert = xSqlInsert & "     , ﾒﾆｭｰ数量3"
	xSqlInsert = xSqlInsert & "     , ﾒﾆｭｰ数量4"
	xSqlInsert = xSqlInsert & "     , ﾒﾆｭｰ数量5"
	xSqlInsert = xSqlInsert & "     , ﾒﾆｭｰ数量6"
	xSqlInsert = xSqlInsert & "     , ﾒﾆｭｰ数量7"
	xSqlInsert = xSqlInsert & "     , 発注制御区分"
	xSqlInsert = xSqlInsert & "     , 発注入数"
	xSqlInsert = xSqlInsert & "     , ﾒﾆｭｰ計算非表示ﾌﾗｸﾞ"
	xSqlInsert = xSqlInsert & "     , ﾒﾆｭｰ分類別発注区分"
	xSqlInsert = xSqlInsert & "     , ﾒﾆｭｰ分類CD"
	xSqlInsert = xSqlInsert & "     , ﾒﾆｭｰ分類名称"
	xSqlInsert = xSqlInsert & "     ) "
	
	'******* 進捗バー +1 *******
	Call csSetPGSTATUS_Bar(1)
	
	
	'指定のソート順別に処理を行う
	If apintSelOrder = 0 Then
		'★ ソート順が"ﾒﾆｭｰ/食材"の場合 ★
		'　ヘッダ ⇒ ﾒﾆｭｰ別ﾃﾞｰﾀ
		'     ﾒﾆｭｰ別の情報と数量を登録
		'     明細(食材)情報を登録しないことで帳票に明細を表示させない
		'　明細   ⇒ ﾒﾆｭｰ・食材別ﾃﾞｰﾀ
		'     ﾒﾆｭｰ・食材別の情報と数量を登録
		'     ﾒﾆｭｰ別の情報も保持することで同一ﾒﾆｭｰの改行時のﾍｯﾀﾞ再表示に対応
		'     選択表示項目が"ﾒﾆｭｰ"のみの場合はﾃﾞｰﾀ登録を行わない
		
		'メニュー別のデータを登録(キー項目のみ)
		xSql = xSqlInsert
		
	'--- 店舗ﾒﾆｭｰと業態ﾒﾆｭｰをそれぞれ取得し、unionする
	for xCount = 0 to 1
		
		xSql = xSql & "SELECT DISTINCT"
		xSql = xSql & "       '" & Session.SessionID & "'"
		xSql = xSql & "     , '" & apstrSysDate & "'"
		xSql = xSql & "     , H_ﾒﾆｭｰ予測F.企業CD"
		xSql = xSql & "     , H_ﾒﾆｭｰ予測F.店舗CD"
		xSql = xSql & "     , H_ﾒﾆｭｰ予測F.部門CD"
		xSql = xSql & "     , M_部門.部門名称"
		xSql = xSql & "     , H_ﾒﾆｭｰ予測F.科目CD"
		xSql = xSql & "     , M_科目.科目名称"
		xSql = xSql & "     , H_ﾒﾆｭｰ予測F.ﾒﾆｭｰCD"

		'--- M_店舗ﾒﾆｭｰにデータがあれば、M_店舗ﾒﾆｭｰのﾒﾆｭｰ名称／なければ、M_ﾒﾆｭｰのﾒﾆｭｰ名称を表示
		xSql = xSql & "     , CASE WHEN H_ﾒﾆｭｰ予測F.店舗CD = M_店舗ﾒﾆｭｰ.店舗CD THEN M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ名称 else M_ﾒﾆｭｰ.ﾒﾆｭｰ名称 end"

		xSql = xSql & "     , ''"	'食材CDに空文字をセット
		xSql = xSql & "     , NULL"
		xSql = xSql & "     , NULL"
		xSql = xSql & "     , ''"
		xSql = xSql & "     , NULL"
		xSql = xSql & "     , '" & apstrSelDate & "'"
		For xIdx = 0 To 13
			xSql = xSql & "     , NULL"
		Next
		xSql = xSql & "     , 1"
		xSql = xSql & "     , NULL"
		xSql = xSql & "     , NULL"
		
		xSql = xSql & "     , " & apintMenuBunruiHacchuKbn	'--- ﾒﾆｭｰ分類別発注区分		
		'■ﾒﾆｭｰ分類別発注を行う/行わない
		If apintMenuBunruiHacchuKbn = "1" Then
		'--- 行う	
			If apintMenuBunrui1SelectFlg = "1" Then
			'--- ﾒﾆｭｰ分類1で"合計"が選択された場合
				xSql = xSql & "     , 0"		
				xSql = xSql & "     , '合計'"		
			Else 
				If apintMenuBunrui1SelectFlg = "2" And apintMenuBunrui2SelectFlg = "2" Then
				'--- ﾒﾆｭｰ分類1/2どちらもが選択された場合
					xSql = xSql & "     , H_ﾒﾆｭｰ予測F.ﾒﾆｭｰ分類CD"		
					xSql = xSql & "     , ﾒﾆｭｰ分類選択1.ﾒﾆｭｰ分類名称"		
				Else
					xSql = xSql & "     , H_ﾒﾆｭｰ予測F.ﾒﾆｭｰ分類CD"		
					xSql = xSql & "     , M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類名称"		
				End If
			End If
		Else
		'--- 行わない
			xSql = xSql & "     , 0"		
			xSql = xSql & "     , NULL"		
		End If
		
		xSql = xSql & "  FROM H_ﾒﾆｭｰ予測F"
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_店舗"
		xSql = xSql & "    ON H_ﾒﾆｭｰ予測F.企業CD = M_店舗.企業CD"
		xSql = xSql & "   AND H_ﾒﾆｭｰ予測F.店舗CD = M_店舗.店舗CD"	
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_部門"
		xSql = xSql & "    ON H_ﾒﾆｭｰ予測F.企業CD = M_部門.企業CD"
		xSql = xSql & "   AND H_ﾒﾆｭｰ予測F.店舗CD = M_部門.店舗CD"	
		xSql = xSql & "   AND H_ﾒﾆｭｰ予測F.部門CD = M_部門.部門CD"	
		xSql = xSql & "  LEFT JOIN M_科目"
		xSql = xSql & "    ON H_ﾒﾆｭｰ予測F.企業CD = M_科目.企業CD"
		xSql = xSql & "   AND H_ﾒﾆｭｰ予測F.科目CD = M_科目.科目CD"	
		xSql = xSql & "  LEFT JOIN"

		'--- M_ﾒﾆｭｰ、M_店舗ﾒﾆｭｰの両方をjoin
		xSql = xSql & " M_ﾒﾆｭｰ"
		xSql = xSql & "    ON H_ﾒﾆｭｰ予測F.企業CD = M_ﾒﾆｭｰ.企業CD"
		xSql = xSql & "   AND M_店舗.業態CD = M_ﾒﾆｭｰ.業態CD"	
		xSql = xSql & "   AND H_ﾒﾆｭｰ予測F.ﾒﾆｭｰCD = M_ﾒﾆｭｰ.ﾒﾆｭｰCD"
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & " M_店舗ﾒﾆｭｰ"
		xSql = xSql & "    ON H_ﾒﾆｭｰ予測F.企業CD = M_店舗ﾒﾆｭｰ.企業CD"
		xSql = xSql & "   AND M_店舗.店舗CD = M_店舗ﾒﾆｭｰ.店舗CD"
		xSql = xSql & "   AND H_ﾒﾆｭｰ予測F.ﾒﾆｭｰCD = M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD"
		
		'■ﾒﾆｭｰ分類別発注を行う/行わない
		If apintMenuBunruiHacchuKbn = "1" And apintMenuBunrui2SelectFlg = "0" Then
		'--- 行うでﾒﾆｭｰ分類2が選択なしの場合
			xSql = xSql & " LEFT JOIN"
			xSql = xSql &	   " M_ﾒﾆｭｰ分類"
			xSql = xSql &	" ON H_ﾒﾆｭｰ予測F.企業CD = M_ﾒﾆｭｰ分類.企業CD"
			xSql = xSql &  " AND M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類区分 = 1"				
			xSql = xSql &  " AND H_ﾒﾆｭｰ予測F.ﾒﾆｭｰ分類CD = M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類CD"	
		Else
		'--- 行わないまたはﾒﾆｭｰ分類2が選択された場合
			'■ﾒﾆｭｰ分類選択条件
			'--- ﾒﾆｭｰ分類選択条件の数分ループし、ﾒﾆｭｰ分類が選択されてれば条件追加
			For apintMenuBunruiIndex = 1 To 2
				If (apintMenuBunruiIndex = 1 And apintMenuBunrui1SelectFlg = "2") Or _
				   (apintMenuBunruiIndex = 2 And apintMenuBunrui2SelectFlg = "2") Then
					xSql = xSql & " INNER JOIN"
					xSql = xSql &		" (SELECT H_ﾒﾆｭｰ予測F.企業CD, H_ﾒﾆｭｰ予測F.店舗CD"
					xSql = xSql &		 " , CASE WHEN H_ﾒﾆｭｰ予測F.店舗CD = M_店舗ﾒﾆｭｰ.店舗CD THEN 1 ELSE 0 END AS 業店区分"
					xSql = xSql &		 " ,M_店舗ﾒﾆｭｰ.業態CD"
					xSql = xSql &		 " FROM H_ﾒﾆｭｰ予測F"
					xSql = xSql &		 " LEFT JOIN"
					xSql = xSql &			  " M_店舗ﾒﾆｭｰ"
					xSql = xSql &		   " ON H_ﾒﾆｭｰ予測F.企業CD = M_店舗ﾒﾆｭｰ.企業CD"
					xSql = xSql &		  " AND H_ﾒﾆｭｰ予測F.店舗CD = M_店舗ﾒﾆｭｰ.店舗CD"
					xSql = xSql &	 " GROUP BY H_ﾒﾆｭｰ予測F.企業CD, H_ﾒﾆｭｰ予測F.店舗CD, M_店舗ﾒﾆｭｰ.店舗CD, M_店舗ﾒﾆｭｰ.業態CD"
					xSql = xSql &		" ) 業店" & apintMenuBunruiIndex
					xSql = xSql &	 " ON H_ﾒﾆｭｰ予測F.企業CD = 業店" & apintMenuBunruiIndex & ".企業CD"
					xSql = xSql &	" AND H_ﾒﾆｭｰ予測F.店舗CD = 業店" & apintMenuBunruiIndex & ".店舗CD"
					'--- 店舗選択ありの場合
					If apstrSelTenpoCd <> "NOSELECT" Then
						xSql = xSql & "   AND H_ﾒﾆｭｰ予測F.店舗CD = " & apstrSelTenpoCd
					End If
					xSql = xSql & " INNER JOIN"
					xSql = xSql &		" (SELECT M_ﾒﾆｭｰ分類選択.企業CD, M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰCD, M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類CD"
					xSql = xSql &				" , M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類名称, M_ﾒﾆｭｰ分類選択.Key区分, M_ﾒﾆｭｰ分類選択.KeyCD"
					xSql = xSql &		  " FROM  M_ﾒﾆｭｰ分類選択"
					xSql = xSql &		  " INNER JOIN"
					xSql = xSql &				" M_ﾒﾆｭｰ分類"
					xSql = xSql &			"  ON M_ﾒﾆｭｰ分類選択.企業CD = M_ﾒﾆｭｰ分類.企業CD"
					xSql = xSql &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類区分 = M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類区分"
					xSql = xSql &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類CD = M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類CD"
					xSql = xSql &		  " WHERE M_ﾒﾆｭｰ分類選択.企業CD = " & aplngKigyoCd
					If apintMenuBunruiIndex = 1 Then
						xSql = xSql &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類区分 = 1"
						xSql = xSql &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類CD = " & apstrSelMenuBunrui1Cd			
					Else
						xSql = xSql &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類区分 = 2"
						xSql = xSql &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類CD = " & apstrSelMenuBunrui2Cd
					End If
					xSql = xSql &		" ) ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex
					xSql = xSql &	   " ON H_ﾒﾆｭｰ予測F.企業CD = ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".企業CD"
					xSql = xSql &	  " AND H_ﾒﾆｭｰ予測F.ﾒﾆｭｰCD = ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".ﾒﾆｭｰCD"
					xSql = xSql &	  " AND ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".Key区分 IN (2, 業店" & apintMenuBunruiIndex & ".業店区分)"
					
					if xcount = 0 then	'--- 店舗
						xSql = xSql &	  " AND CASE WHEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".Key区分 IN (2,0) THEN 業店" & apintMenuBunruiIndex & ".業態CD"
						xSql = xSql &			   " WHEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".Key区分 IN (1)	THEN 業店" & apintMenuBunruiIndex & ".店舗CD END"
						xSql = xSql &		" = CASE WHEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".Key区分 IN (2,0) THEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".KeyCD"
						xSql = xSql &			   " WHEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".Key区分 IN (1)	THEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".KeyCD END"
					else				'--- 業態
						xSql = xSql &	  " AND 業店" & apintMenuBunruiIndex & ".業店区分 in (0, 2)"
					end if
				End If
			Next

			'--- ﾒﾆｭｰ分類1が選択なしの場合のﾒﾆｭｰ分類名称取得のため
			If apintMenuBunrui1SelectFlg = "0" Then
				xSql = xSql & " LEFT JOIN"
				xSql = xSql &	   " M_ﾒﾆｭｰ分類"
				xSql = xSql &	" ON H_ﾒﾆｭｰ予測F.企業CD = M_ﾒﾆｭｰ分類.企業CD"
				xSql = xSql &  " AND H_ﾒﾆｭｰ予測F.ﾒﾆｭｰ分類CD = M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類CD"	
			End If
		End If

		xSql = xSql & " WHERE H_ﾒﾆｭｰ予測F.企業CD = " & aplngKigyoCd
		If apstrSelTenpoCd <> "NOSELECT" Then
			xSql = xSql & "   AND H_ﾒﾆｭｰ予測F.店舗CD = " & apstrSelTenpoCd
		End If
		If apstrSelBumonCd <> "NOSELECT" Then
			xSql = xSql & "   AND H_ﾒﾆｭｰ予測F.部門CD = " & apstrSelBumonCd
		End If
		If apstrSelKamokuCd <> "NOSELECT" Then
			xSql = xSql & "   AND H_ﾒﾆｭｰ予測F.科目CD = " & apstrSelKamokuCd
		End If
		
		'■ﾒﾆｭｰ分類別発注を行う場合
		If apintMenuBunruiHacchuKbn = "1" Then
			If apintMenuBunrui1SelectFlg = "2" Then
				xSql = xSql &	" AND H_ﾒﾆｭｰ予測F.ﾒﾆｭｰ分類CD = " & apstrSelMenuBunrui1Cd
			End If
		End If
		
		xSql = xSql & "   AND H_ﾒﾆｭｰ予測F.売上日 >= '" & apstrSelDate & "'"
		xSql = xSql & "   AND H_ﾒﾆｭｰ予測F.売上日 <= '" & Format(DateAdd("d", 7, apstrSelDate), "yyyy/mm/dd") & "'"
				
		if xcount = 0 then 
			xSql = xSql & " union "
		end if	
	next	
		
		'SQL実行
		objConn.execute xSql
		If err <> 0 Then
			Call csOutputLogTxt(err.number, "afInsertWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","ghr200")
			apintErrCd = 99
			Exit Function
		End If
		
		'******* 進捗バー +1 *******
		Call csSetPGSTATUS_Bar(1)
		
		
		'メニュー別のデータを更新
		For xIdx = 0 To 6
			xSql = ""
			xSql = xSql & "UPDATE SVH_ﾒﾆｭｰ食材一覧"
			xSql = xSql & "   SET ﾒﾆｭｰ数量" & xIdx+1 & " = IsNull(H_ﾒﾆｭｰ予測F.売上数量, 0)"
			xSql = xSql & "  FROM SVH_ﾒﾆｭｰ食材一覧"
			xSql = xSql & "  LEFT JOIN"
			
			'■ﾒﾆｭｰ分類別発注を行わない場合もしくは「合計」表示の場合
			If apintMenuBunruiHacchuKbn = "0" Or apintMenuBunrui1SelectFlg = "1" Then
			
				xSql = xSql & " ("
			'--- 店舗ﾒﾆｭｰと業態ﾒﾆｭｰをそれぞれ取得し、unionする
			for xCount = 0 to 1

					xSql = xSql & " select H_ﾒﾆｭｰ予測F.企業CD,H_ﾒﾆｭｰ予測F.店舗CD,H_ﾒﾆｭｰ予測F.部門CD"
					xSql = xSql &		 " ,H_ﾒﾆｭｰ予測F.科目CD,H_ﾒﾆｭｰ予測F.売上日,H_ﾒﾆｭｰ予測F.ﾒﾆｭｰCD"
					if apintMenuBunrui1SelectFlg = "1" Then
						xSql = xSql &	 " ,sum(H_ﾒﾆｭｰ予測F.売上数量) as 売上数量"
					else
						xSql = xSql &	 " ,H_ﾒﾆｭｰ予測F.売上数量"
					end if
					xSql = xSql &  " from H_ﾒﾆｭｰ予測F"

					'■ﾒﾆｭｰ分類選択条件
					'--- ﾒﾆｭｰ分類選択条件の数分ループし、ﾒﾆｭｰ分類が選択されてれば条件追加
					For apintMenuBunruiIndex = 1 To 2
						If (apintMenuBunruiIndex = 1 And apintMenuBunrui1SelectFlg = "2") Or _
						   (apintMenuBunruiIndex = 2 And apintMenuBunrui2SelectFlg = "2") Then
							xSql = xSql & " INNER JOIN"
							xSql = xSql &		" (SELECT H_ﾒﾆｭｰ予測F.企業CD, H_ﾒﾆｭｰ予測F.店舗CD"
							xSql = xSql &		" , CASE WHEN H_ﾒﾆｭｰ予測F.店舗CD = M_店舗ﾒﾆｭｰ.店舗CD THEN 1 ELSE 0 END AS 業店区分"
							xSql = xSql &		 " ,M_店舗ﾒﾆｭｰ.業態CD"
							xSql = xSql &		 " FROM H_ﾒﾆｭｰ予測F"
							xSql = xSql &		 " LEFT JOIN"
							xSql = xSql &			  " M_店舗ﾒﾆｭｰ"
							xSql = xSql &		   " ON H_ﾒﾆｭｰ予測F.企業CD = M_店舗ﾒﾆｭｰ.企業CD"
							xSql = xSql &		  " AND H_ﾒﾆｭｰ予測F.店舗CD = M_店舗ﾒﾆｭｰ.店舗CD"
							xSql = xSql &	 " GROUP BY H_ﾒﾆｭｰ予測F.企業CD, H_ﾒﾆｭｰ予測F.店舗CD, M_店舗ﾒﾆｭｰ.店舗CD, M_店舗ﾒﾆｭｰ.業態CD"
							xSql = xSql &		" ) 業店" & apintMenuBunruiIndex
							xSql = xSql &	 " ON H_ﾒﾆｭｰ予測F.企業CD = 業店" & apintMenuBunruiIndex & ".企業CD"
							xSql = xSql &	" AND H_ﾒﾆｭｰ予測F.店舗CD = 業店" & apintMenuBunruiIndex & ".店舗CD"
							'--- 店舗選択ありの場合
							If apstrSelTenpoCd <> "NOSELECT" Then
								xSql = xSql & "   AND H_ﾒﾆｭｰ予測F.店舗CD = " & apstrSelTenpoCd
							End If
							xSql = xSql & " INNER JOIN"
							xSql = xSql &		" (SELECT M_ﾒﾆｭｰ分類選択.企業CD, M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰCD, M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類CD"
							xSql = xSql &				" , M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類名称, M_ﾒﾆｭｰ分類選択.Key区分, M_ﾒﾆｭｰ分類選択.KeyCD"
							xSql = xSql &		  " FROM  M_ﾒﾆｭｰ分類選択"
							xSql = xSql &		  " INNER JOIN"
							xSql = xSql &				" M_ﾒﾆｭｰ分類"
							xSql = xSql &			"  ON M_ﾒﾆｭｰ分類選択.企業CD = M_ﾒﾆｭｰ分類.企業CD"
							xSql = xSql &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類区分 = M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類区分"
							xSql = xSql &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類CD = M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類CD"
							xSql = xSql &		  " WHERE M_ﾒﾆｭｰ分類選択.企業CD = " & aplngKigyoCd
							If apintMenuBunruiIndex = 1 Then
								xSql = xSql &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類区分 = 1"
								xSql = xSql &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類CD = " & apstrSelMenuBunrui1Cd			
							Else
								xSql = xSql &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類区分 = 2"
								xSql = xSql &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類CD = " & apstrSelMenuBunrui2Cd
							End If
							xSql = xSql &		" ) ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex
							xSql = xSql &	   " ON H_ﾒﾆｭｰ予測F.企業CD = ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".企業CD"
							xSql = xSql &	  " AND H_ﾒﾆｭｰ予測F.ﾒﾆｭｰCD = ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".ﾒﾆｭｰCD"
							xSql = xSql &	  " AND ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".Key区分 IN (2, 業店" & apintMenuBunruiIndex & ".業店区分)"
							
							if xcount = 0 then	'--- 店舗
								xSql = xSql &	  " AND CASE WHEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".Key区分 IN (2,0) THEN 業店" & apintMenuBunruiIndex & ".業態CD"
								xSql = xSql &			   " WHEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".Key区分 IN (1)	THEN 業店" & apintMenuBunruiIndex & ".店舗CD END"
								xSql = xSql &		" = CASE WHEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".Key区分 IN (2,0) THEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".KeyCD"
								xSql = xSql &			   " WHEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".Key区分 IN (1)	THEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".KeyCD END"
							else				'--- 業態
								xSql = xSql &	  " AND 業店" & apintMenuBunruiIndex & ".業店区分 in (0, 2)"
							end if

						End If
					Next
					xSql = xSql & " group by H_ﾒﾆｭｰ予測F.企業CD,H_ﾒﾆｭｰ予測F.店舗CD,H_ﾒﾆｭｰ予測F.部門CD,H_ﾒﾆｭｰ予測F.科目CD,H_ﾒﾆｭｰ予測F.売上日"
					xSql = xSql &		  " ,H_ﾒﾆｭｰ予測F.ﾒﾆｭｰCD"
					
					if apintMenuBunrui1SelectFlg = "1" Then
					else
						xSql = xSql &	  " ,H_ﾒﾆｭｰ予測F.売上数量"
					end if					

					if xcount = 0 then 
						xSql = xSql & " union "
					end if	
				next	

					xSql = xSql & "       )"
			End If

			xSql = xSql & "       H_ﾒﾆｭｰ予測F"
			xSql = xSql & "    ON SVH_ﾒﾆｭｰ食材一覧.企業CD = H_ﾒﾆｭｰ予測F.企業CD"
			xSql = xSql & "   AND SVH_ﾒﾆｭｰ食材一覧.店舗CD = H_ﾒﾆｭｰ予測F.店舗CD"
			xSql = xSql & "   AND SVH_ﾒﾆｭｰ食材一覧.部門CD = H_ﾒﾆｭｰ予測F.部門CD"
			xSql = xSql & "   AND SVH_ﾒﾆｭｰ食材一覧.科目CD = H_ﾒﾆｭｰ予測F.科目CD"			

			'■ﾒﾆｭｰ分類別発注を行わない場合
			If apintMenuBunruiHacchuKbn = "0" Or apintMenuBunrui1SelectFlg = "1" Then
			else
				xSql = xSql & "   AND SVH_ﾒﾆｭｰ食材一覧.ﾒﾆｭｰ分類CD = H_ﾒﾆｭｰ予測F.ﾒﾆｭｰ分類CD"
			End If

			xSql = xSql & "   AND SVH_ﾒﾆｭｰ食材一覧.ﾒﾆｭｰCD = H_ﾒﾆｭｰ予測F.ﾒﾆｭｰCD"
			xSql = xSql & " WHERE SVH_ﾒﾆｭｰ食材一覧.食材CD    = ''"
			xSql = xSql & "   AND SVH_ﾒﾆｭｰ食材一覧.SESSIONID = '" & Session.SessionID & "'"
			xSql = xSql & "   AND SVH_ﾒﾆｭｰ食材一覧.作成日時  = '" & apstrSysDate & "'"
			xSql = xSql & "   AND H_ﾒﾆｭｰ予測F.売上日        = '" & Format(DateAdd("d", xIdx, apstrSelDate), "yyyy/mm/dd") & "'"
			'SQL実行
			objConn.execute xSql
			If err <> 0 Then
				Call csOutputLogTxt(err.number, "afInsertWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","ghr200")
				apintErrCd = 99
				Exit Function
			End If
		Next
		
		'表示項目が"ﾒﾆｭｰ/食材"の場合のみ、メニュー・食材別データの登録を行う
		If apintSelTani = 0 Then
		
			'メニュー・食材別データの登録(キー項目のみ)
			xSql = xSqlInsert
			
		'--- 店舗ﾒﾆｭｰと業態ﾒﾆｭｰをそれぞれ取得し、unionする
		for xCount = 0 to 1
			
			xSql = xSql & "SELECT DISTINCT"
			xSql = xSql & "       '" & Session.SessionID & "'"
			xSql = xSql & "     , '" & apstrSysDate & "'"
			xSql = xSql & "     , H_ﾒﾆｭｰ予測計算F.企業CD"
			xSql = xSql & "     , H_ﾒﾆｭｰ予測計算F.店舗CD"
			xSql = xSql & "     , H_ﾒﾆｭｰ予測計算F.部門CD"
			xSql = xSql & "     , M_部門.部門名称"
			xSql = xSql & "     , H_ﾒﾆｭｰ予測計算F.科目CD"
			xSql = xSql & "     , M_科目.科目名称"
			xSql = xSql & "     , H_ﾒﾆｭｰ予測計算F.ﾒﾆｭｰCD"

			'--- M_店舗ﾒﾆｭｰにデータがあれば、M_店舗ﾒﾆｭｰのﾒﾆｭｰ名称／なければ、M_ﾒﾆｭｰのﾒﾆｭｰ名称を表示
			xSql = xSql & "     , CASE WHEN H_ﾒﾆｭｰ予測計算F.店舗CD = M_店舗ﾒﾆｭｰ.店舗CD THEN M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ名称 else M_ﾒﾆｭｰ.ﾒﾆｭｰ名称 end"

			xSql = xSql & "     , H_ﾒﾆｭｰ予測計算F.企業食材CD"
			xSql = xSql & "     , VM_企業店舗食材.企業食材名称"
			xSql = xSql & "     , CASE WHEN 半製品区分 = 1"
			xSql = xSql & "            THEN 本部在庫単位"
			If apintSelCalc = 0 Then
				'計算値(単価単位)
				xSql = xSql & "        ELSE CASE WHEN 新仕入先開始日 <= '" & apstrSelDate & "' THEN 新単価単位 ELSE 単価単位 END"
			Else
				'発注数(発注単位)
				xSql = xSql & "        ELSE CASE WHEN 新仕入先開始日 <= '" & apstrSelDate & "' THEN 新発注単位 ELSE 発注単位 END"
			End If
			xSql = xSql & "        END "
			xSql = xSql & "     , H_ﾒﾆｭｰ予測計算F.半製品CD"
			xSql = xSql & "     , H_ﾒﾆｭｰ予測計算F.発注区分"
			xSql = xSql & "     , '" & apstrSelDate & "'"
			For xIdx = 0 To 13
				xSql = xSql & "     , NULL"
			Next
			xSql = xSql & "     , H_ﾒﾆｭｰ予測計算F.発注制御区分"
			xSql = xSql & "     , VM_企業店舗食材.発注入数"
			xSql = xSql & "     , CASE WHEN H_ﾒﾆｭｰ予測計算F.発注区分 = 0"
			xSql = xSql & "            THEN '※'"
			xSql = xSql & "            ELSE CASE WHEN H_ﾒﾆｭｰ予測計算F.発注制御区分 = 1"
			xSql = xSql & "                      THEN '※'"
			xSql = xSql & "                      ELSE NULL"
			xSql = xSql & "                  END "
			xSql = xSql & "        END "

			xSql = xSql & "     , " & apintMenuBunruiHacchuKbn	'--- ﾒﾆｭｰ分類別発注区分
			'■ﾒﾆｭｰ分類別発注を行う/行わない
			If apintMenuBunruiHacchuKbn = "1" Then
			'--- 行う	
				If apintMenuBunrui1SelectFlg = "1" Then
				'--- ﾒﾆｭｰ分類1で"合計"が選択された場合
					xSql = xSql & "     , 0"		
					xSql = xSql & "     , '合計'"		
				Else 
					If apintMenuBunrui1SelectFlg = "2" And apintMenuBunrui2SelectFlg = "2" Then
					'--- ﾒﾆｭｰ分類1/2どちらもが選択された場合
						xSql = xSql & "     , H_ﾒﾆｭｰ予測計算F.ﾒﾆｭｰ分類CD"		
						xSql = xSql & "     , ﾒﾆｭｰ分類選択1.ﾒﾆｭｰ分類名称"		
					Else
						xSql = xSql & "     , H_ﾒﾆｭｰ予測計算F.ﾒﾆｭｰ分類CD"		
						xSql = xSql & "     , M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類名称"		
					End If
				End If
			Else
			'--- 行わない
				xSql = xSql & "     , 0"		
				xSql = xSql & "     , NULL"		
			End If

			xSql = xSql & "  FROM H_ﾒﾆｭｰ予測計算F"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_店舗"
			xSql = xSql & "    ON H_ﾒﾆｭｰ予測計算F.企業CD = M_店舗.企業CD"
			xSql = xSql & "   AND H_ﾒﾆｭｰ予測計算F.店舗CD = M_店舗.店舗CD"	
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_部門"
			xSql = xSql & "    ON H_ﾒﾆｭｰ予測計算F.企業CD = M_部門.企業CD"
			xSql = xSql & "   AND H_ﾒﾆｭｰ予測計算F.店舗CD = M_部門.店舗CD"	
			xSql = xSql & "   AND H_ﾒﾆｭｰ予測計算F.部門CD = M_部門.部門CD"	
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_科目"
			xSql = xSql & "    ON H_ﾒﾆｭｰ予測計算F.企業CD = M_科目.企業CD"
			xSql = xSql & "   AND H_ﾒﾆｭｰ予測計算F.科目CD = M_科目.科目CD"	
			xSql = xSql & "  LEFT JOIN"
		
			'--- M_ﾒﾆｭｰ、M_店舗ﾒﾆｭｰの両方をjoin
			xSql = xSql & " M_ﾒﾆｭｰ"
			xSql = xSql & "    ON H_ﾒﾆｭｰ予測計算F.企業CD = M_ﾒﾆｭｰ.企業CD"
			xSql = xSql & "   AND M_店舗.業態CD = M_ﾒﾆｭｰ.業態CD"	
			xSql = xSql & "   AND H_ﾒﾆｭｰ予測計算F.ﾒﾆｭｰCD = M_ﾒﾆｭｰ.ﾒﾆｭｰCD"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & " M_店舗ﾒﾆｭｰ"
			xSql = xSql & "    ON H_ﾒﾆｭｰ予測計算F.企業CD = M_店舗ﾒﾆｭｰ.企業CD"
			xSql = xSql & "   AND M_店舗.店舗CD = M_店舗ﾒﾆｭｰ.店舗CD"
			xSql = xSql & "   AND H_ﾒﾆｭｰ予測計算F.ﾒﾆｭｰCD = M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD"
			
			xSql = xSql & " INNER JOIN"
			xSql = xSql & "       VM_企業店舗食材"
			xSql = xSql & "    ON H_ﾒﾆｭｰ予測計算F.企業CD     = VM_企業店舗食材.企業CD"
			xSql = xSql & "   AND H_ﾒﾆｭｰ予測計算F.店舗CD     = VM_企業店舗食材.店舗CD"
			xSql = xSql & "   AND H_ﾒﾆｭｰ予測計算F.企業食材CD = VM_企業店舗食材.企業食材CD"
			
			'■ﾒﾆｭｰ分類別発注を行う/行わない
			If apintMenuBunruiHacchuKbn = "1" And apintMenuBunrui2SelectFlg = "0" Then
			'--- 行うでﾒﾆｭｰ分類2が選択なしの場合
				xSql = xSql & " LEFT JOIN"
				xSql = xSql &	   " M_ﾒﾆｭｰ分類"
				xSql = xSql &	" ON H_ﾒﾆｭｰ予測計算F.企業CD = M_ﾒﾆｭｰ分類.企業CD"
				xSql = xSql &  " AND M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類区分 = 1"	
				xSql = xSql &  " AND H_ﾒﾆｭｰ予測計算F.ﾒﾆｭｰ分類CD = M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類CD"	
			Else
			'--- 行わないまたはﾒﾆｭｰ分類2が選択された場合
				'■ﾒﾆｭｰ分類選択条件
				'--- ﾒﾆｭｰ分類選択条件の数分ループし、ﾒﾆｭｰ分類が選択されてれば条件追加
				For apintMenuBunruiIndex = 1 To 2
					If (apintMenuBunruiIndex = 1 And apintMenuBunrui1SelectFlg = "2") Or _
					   (apintMenuBunruiIndex = 2 And apintMenuBunrui2SelectFlg = "2") Then
						xSql = xSql & " INNER JOIN"
						xSql = xSql &		" (SELECT H_ﾒﾆｭｰ予測計算F.企業CD, H_ﾒﾆｭｰ予測計算F.店舗CD"
						xSql = xSql &		" , CASE WHEN H_ﾒﾆｭｰ予測計算F.店舗CD = M_店舗ﾒﾆｭｰ.店舗CD THEN 1 ELSE 0 END AS 業店区分"
						xSql = xSql &		 " ,M_店舗ﾒﾆｭｰ.業態CD"
						xSql = xSql &		 " FROM H_ﾒﾆｭｰ予測計算F"
						xSql = xSql &		 " LEFT JOIN"
						xSql = xSql &			  " M_店舗ﾒﾆｭｰ"
						xSql = xSql &		   " ON H_ﾒﾆｭｰ予測計算F.企業CD = M_店舗ﾒﾆｭｰ.企業CD"
						xSql = xSql &		  " AND H_ﾒﾆｭｰ予測計算F.店舗CD = M_店舗ﾒﾆｭｰ.店舗CD"
						xSql = xSql &	 " GROUP BY H_ﾒﾆｭｰ予測計算F.企業CD, H_ﾒﾆｭｰ予測計算F.店舗CD, M_店舗ﾒﾆｭｰ.店舗CD, M_店舗ﾒﾆｭｰ.業態CD"
						xSql = xSql &		" ) 業店" & apintMenuBunruiIndex
						xSql = xSql &	 " ON H_ﾒﾆｭｰ予測計算F.企業CD = 業店" & apintMenuBunruiIndex & ".企業CD"
						xSql = xSql &	" AND H_ﾒﾆｭｰ予測計算F.店舗CD = 業店" & apintMenuBunruiIndex & ".店舗CD"
						'--- 店舗選択ありの場合
						If apstrSelTenpoCd <> "NOSELECT" Then
							xSql = xSql & "   AND H_ﾒﾆｭｰ予測計算F.店舗CD = " & apstrSelTenpoCd
						End If
						xSql = xSql & " INNER JOIN"
						xSql = xSql &		" (SELECT M_ﾒﾆｭｰ分類選択.企業CD, M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰCD, M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類CD"
						xSql = xSql &				" , M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類名称, M_ﾒﾆｭｰ分類選択.Key区分, M_ﾒﾆｭｰ分類選択.KeyCD"
						xSql = xSql &		  " FROM  M_ﾒﾆｭｰ分類選択"
						xSql = xSql &		  " INNER JOIN"
						xSql = xSql &				" M_ﾒﾆｭｰ分類"
						xSql = xSql &			"  ON M_ﾒﾆｭｰ分類選択.企業CD = M_ﾒﾆｭｰ分類.企業CD"
						xSql = xSql &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類区分 = M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類区分"
						xSql = xSql &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類CD = M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類CD"
						xSql = xSql &		  " WHERE M_ﾒﾆｭｰ分類選択.企業CD = " & aplngKigyoCd
						If apintMenuBunruiIndex = 1 Then
							xSql = xSql &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類区分 = 1"
							xSql = xSql &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類CD = " & apstrSelMenuBunrui1Cd			
						Else
							xSql = xSql &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類区分 = 2"
							xSql = xSql &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類CD = " & apstrSelMenuBunrui2Cd
						End If
						xSql = xSql &		" ) ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex
						xSql = xSql &	   " ON H_ﾒﾆｭｰ予測計算F.企業CD = ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".企業CD"
						xSql = xSql &	  " AND H_ﾒﾆｭｰ予測計算F.ﾒﾆｭｰCD = ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".ﾒﾆｭｰCD"
						xSql = xSql &	  " AND ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".Key区分 IN (2, 業店" & apintMenuBunruiIndex & ".業店区分)"

						if xcount = 0 then	'--- 店舗
							xSql = xSql &	  " AND CASE WHEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".Key区分 IN (2,0) THEN 業店" & apintMenuBunruiIndex & ".業態CD"
							xSql = xSql &			   " WHEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".Key区分 IN (1)	THEN 業店" & apintMenuBunruiIndex & ".店舗CD END"
							xSql = xSql &		" = CASE WHEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".Key区分 IN (2,0) THEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".KeyCD"
							xSql = xSql &			   " WHEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".Key区分 IN (1)	THEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".KeyCD END"
						else				'--- 業態
							xSql = xSql &	  " AND 業店" & apintMenuBunruiIndex & ".業店区分 in (0, 2)"
						end if
					End If
				Next
				'--- ﾒﾆｭｰ分類1が選択なしの場合のﾒﾆｭｰ分類名称取得のため
				If apintMenuBunrui1SelectFlg = "0" Then
					xSql = xSql & " LEFT JOIN"
					xSql = xSql &	   " M_ﾒﾆｭｰ分類"
					xSql = xSql &	" ON H_ﾒﾆｭｰ予測計算F.企業CD = M_ﾒﾆｭｰ分類.企業CD"
					xSql = xSql &  " AND H_ﾒﾆｭｰ予測計算F.ﾒﾆｭｰ分類CD = M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類CD"	
				End If
			End If
		
			xSql = xSql & " WHERE H_ﾒﾆｭｰ予測計算F.企業CD = " & aplngKigyoCd
			If apstrSelTenpoCd <> "NOSELECT" Then
				xSql = xSql & "   AND H_ﾒﾆｭｰ予測計算F.店舗CD=" & apstrSelTenpoCd
			End If
			If apstrSelBumonCd <> "NOSELECT" Then
				xSql = xSql & "   AND H_ﾒﾆｭｰ予測計算F.部門CD=" & apstrSelBumonCd
			End If
			If apstrSelKamokuCd <> "NOSELECT" Then
				xSql = xSql & "   AND H_ﾒﾆｭｰ予測計算F.科目CD=" & apstrSelKamokuCd
			End If

			'■ﾒﾆｭｰ分類別発注を行う場合
			If apintMenuBunruiHacchuKbn = "1" Then
				If apintMenuBunrui1SelectFlg = "2" Then
					xSql = xSql &	" AND H_ﾒﾆｭｰ予測計算F.ﾒﾆｭｰ分類CD = " & apstrSelMenuBunrui1Cd
				End If
			End If

			xSql = xSql & "   AND (   (    H_ﾒﾆｭｰ予測計算F.発注区分 = 1"
			xSql = xSql & "            AND H_ﾒﾆｭｰ予測計算F.納品日  >= '" & apstrSelDate & "'"
			xSql = xSql & "            AND H_ﾒﾆｭｰ予測計算F.納品日  <= '" & Format(DateAdd("d", 7, apstrSelDate), "yyyy/mm/dd") & "'"
			xSql = xSql & "           )"
			xSql = xSql & "        OR (    H_ﾒﾆｭｰ予測計算F.発注区分 = 0"
			xSql = xSql & "            AND H_ﾒﾆｭｰ予測計算F.売上日  >= '" & apstrSelDate & "'"
			xSql = xSql & "            AND H_ﾒﾆｭｰ予測計算F.売上日  <= '" & Format(DateAdd("d", 7, apstrSelDate), "yyyy/mm/dd") & "'"
			xSql = xSql & "           )"
			xSql = xSql & "       )"
			
			if xcount = 0 then 
				xSql = xSql & " union "
			end if	
		next	
		
			'SQL実行
			objConn.execute xSql
			If err <> 0 Then
				Call csOutputLogTxt(err.number, "afInsertWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","ghr200")
				apintErrCd = 99
				Exit Function
			End If
		
			'メニュー・食材別データの更新
			For xIdx = 0 To 6
				xSql = ""
				xSql = xSql & "UPDATE SVH_ﾒﾆｭｰ食材一覧"
				If apintSelCalc = 0 Then
					'計算値
					xSql = xSql & "   SET 納品数量" & xIdx+1 & " = IsNull(H_ﾒﾆｭｰ予測計算F.使用数量,0)"
				Else
					'発注数(入数で除算し丸める)
					xSql = xSql & "   SET 納品数量" & xIdx+1 & " = IsNull((H_ﾒﾆｭｰ予測計算F.使用数量 / VM_企業店舗食材.発注入数), IsNull(H_ﾒﾆｭｰ予測計算F.使用数量,0))"
				End If
				xSql = xSql & "     , ﾒﾆｭｰ数量" & xIdx+1 & " = WK_ﾒﾆｭｰ数量.ﾒﾆｭｰ数量" & xIdx+1
				xSql = xSql & "  FROM SVH_ﾒﾆｭｰ食材一覧"
				xSql = xSql & "  LEFT JOIN"
				xSql = xSql & "       SVH_ﾒﾆｭｰ食材一覧 WK_ﾒﾆｭｰ数量"
				xSql = xSql & "    ON SVH_ﾒﾆｭｰ食材一覧.SESSIONID    = WK_ﾒﾆｭｰ数量.SESSIONID"
				xSql = xSql & "   AND SVH_ﾒﾆｭｰ食材一覧.作成日時     = WK_ﾒﾆｭｰ数量.作成日時"
				xSql = xSql & "   AND SVH_ﾒﾆｭｰ食材一覧.企業CD       = WK_ﾒﾆｭｰ数量.企業CD"
				xSql = xSql & "   AND SVH_ﾒﾆｭｰ食材一覧.店舗CD       = WK_ﾒﾆｭｰ数量.店舗CD"
				xSql = xSql & "   AND SVH_ﾒﾆｭｰ食材一覧.部門CD       = WK_ﾒﾆｭｰ数量.部門CD"
				xSql = xSql & "   AND SVH_ﾒﾆｭｰ食材一覧.科目CD       = WK_ﾒﾆｭｰ数量.科目CD"
				xSql = xSql & "   AND SVH_ﾒﾆｭｰ食材一覧.ﾒﾆｭｰCD       = WK_ﾒﾆｭｰ数量.ﾒﾆｭｰCD"
				xSql = xSql & "   AND SVH_ﾒﾆｭｰ食材一覧.ﾒﾆｭｰ名称     = WK_ﾒﾆｭｰ数量.ﾒﾆｭｰ名称"
				xSql = xSql & "   AND WK_ﾒﾆｭｰ数量.食材CD            = ''"
				xSql = xSql & "   AND WK_ﾒﾆｭｰ数量.半製品CD          = ''"
				xSql = xSql & "   AND WK_ﾒﾆｭｰ数量.発注制御区分      = 1"
				xSql = xSql & "  LEFT JOIN"

				'■ﾒﾆｭｰ分類別発注を行わない場合もしくは「合計」表示の場合
				If apintMenuBunruiHacchuKbn = "0" Or apintMenuBunrui1SelectFlg = "1" Then
				
					xSql = xSql & " ("
				'--- 店舗ﾒﾆｭｰと業態ﾒﾆｭｰをそれぞれ取得し、unionする
				for xCount = 0 to 1

					xSql = xSql & " select H_ﾒﾆｭｰ予測計算F.企業CD,H_ﾒﾆｭｰ予測計算F.店舗CD,H_ﾒﾆｭｰ予測計算F.部門CD,H_ﾒﾆｭｰ予測計算F.科目CD"
					xSql = xSql &		 " ,H_ﾒﾆｭｰ予測計算F.売上日,H_ﾒﾆｭｰ予測計算F.ﾒﾆｭｰCD,H_ﾒﾆｭｰ予測計算F.企業食材CD,H_ﾒﾆｭｰ予測計算F.納品日"
					if apintMenuBunrui1SelectFlg = "1" Then
						xSql = xSql &	 " ,sum(H_ﾒﾆｭｰ予測計算F.使用数量) as 使用数量"
					else
						xSql = xSql &	 " ,H_ﾒﾆｭｰ予測計算F.使用数量"
					end if					
					xSql = xSql &		 " ,H_ﾒﾆｭｰ予測計算F.発注区分,H_ﾒﾆｭｰ予測計算F.発注制御区分"
					xSql = xSql &  " from H_ﾒﾆｭｰ予測計算F"

					'■ﾒﾆｭｰ分類選択条件
					'--- ﾒﾆｭｰ分類選択条件の数分ループし、ﾒﾆｭｰ分類が選択されてれば条件追加
					For apintMenuBunruiIndex = 1 To 2
						If (apintMenuBunruiIndex = 1 And apintMenuBunrui1SelectFlg = "2") Or _
						   (apintMenuBunruiIndex = 2 And apintMenuBunrui2SelectFlg = "2") Then
							xSql = xSql & " INNER JOIN"
							xSql = xSql &		" (SELECT H_ﾒﾆｭｰ予測計算F.企業CD, H_ﾒﾆｭｰ予測計算F.店舗CD"
							xSql = xSql &		" , CASE WHEN H_ﾒﾆｭｰ予測計算F.店舗CD = M_店舗ﾒﾆｭｰ.店舗CD THEN 1 ELSE 0 END AS 業店区分"
							xSql = xSql &		 " ,M_店舗ﾒﾆｭｰ.業態CD"
							xSql = xSql &		 " FROM H_ﾒﾆｭｰ予測計算F"
							xSql = xSql &		 " LEFT JOIN"
							xSql = xSql &			  " M_店舗ﾒﾆｭｰ"
							xSql = xSql &		   " ON H_ﾒﾆｭｰ予測計算F.企業CD = M_店舗ﾒﾆｭｰ.企業CD"
							xSql = xSql &		  " AND H_ﾒﾆｭｰ予測計算F.店舗CD = M_店舗ﾒﾆｭｰ.店舗CD"
							xSql = xSql &	 " GROUP BY H_ﾒﾆｭｰ予測計算F.企業CD, H_ﾒﾆｭｰ予測計算F.店舗CD, M_店舗ﾒﾆｭｰ.店舗CD, M_店舗ﾒﾆｭｰ.業態CD"
							xSql = xSql &		" ) 業店" & apintMenuBunruiIndex
							xSql = xSql &	 " ON H_ﾒﾆｭｰ予測計算F.企業CD = 業店" & apintMenuBunruiIndex & ".企業CD"
							xSql = xSql &	" AND H_ﾒﾆｭｰ予測計算F.店舗CD = 業店" & apintMenuBunruiIndex & ".店舗CD"
							'--- 店舗選択ありの場合
							If apstrSelTenpoCd <> "NOSELECT" Then
								xSql = xSql & "   AND H_ﾒﾆｭｰ予測計算F.店舗CD = " & apstrSelTenpoCd
							End If
							xSql = xSql & " INNER JOIN"
							xSql = xSql &		" (SELECT M_ﾒﾆｭｰ分類選択.企業CD, M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰCD, M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類CD"
							xSql = xSql &				" , M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類名称, M_ﾒﾆｭｰ分類選択.Key区分,M_ﾒﾆｭｰ分類選択.KeyCD"
							xSql = xSql &		  " FROM  M_ﾒﾆｭｰ分類選択"
							xSql = xSql &		  " INNER JOIN"
							xSql = xSql &				" M_ﾒﾆｭｰ分類"
							xSql = xSql &			"  ON M_ﾒﾆｭｰ分類選択.企業CD = M_ﾒﾆｭｰ分類.企業CD"
							xSql = xSql &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類区分 = M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類区分"
							xSql = xSql &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類CD = M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類CD"
							xSql = xSql &		  " WHERE M_ﾒﾆｭｰ分類選択.企業CD = " & aplngKigyoCd
							If apintMenuBunruiIndex = 1 Then
								xSql = xSql &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類区分 = 1"
								xSql = xSql &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類CD = " & apstrSelMenuBunrui1Cd			
							Else
								xSql = xSql &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類区分 = 2"
								xSql = xSql &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類CD = " & apstrSelMenuBunrui2Cd
							End If
							xSql = xSql &		" ) ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex
							xSql = xSql &	   " ON H_ﾒﾆｭｰ予測計算F.企業CD = ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".企業CD"
							xSql = xSql &	  " AND H_ﾒﾆｭｰ予測計算F.ﾒﾆｭｰCD = ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".ﾒﾆｭｰCD"
							xSql = xSql &	  " AND ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".Key区分 IN (2, 業店" & apintMenuBunruiIndex & ".業店区分)"

							if xcount = 0 then	'--- 店舗
								xSql = xSql &	  " AND CASE WHEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".Key区分 IN (2,0) THEN 業店" & apintMenuBunruiIndex & ".業態CD"
								xSql = xSql &			   " WHEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".Key区分 IN (1)	THEN 業店" & apintMenuBunruiIndex & ".店舗CD END"
								xSql = xSql &		" = CASE WHEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".Key区分 IN (2,0) THEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".KeyCD"
								xSql = xSql &			   " WHEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".Key区分 IN (1)	THEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".KeyCD END"
							else				'--- 業態
								xSql = xSql &	  " AND 業店" & apintMenuBunruiIndex & ".業店区分 in (0, 2)"
							end if
						End If
					Next
					xSql = xSql & " group by H_ﾒﾆｭｰ予測計算F.企業CD,H_ﾒﾆｭｰ予測計算F.店舗CD,H_ﾒﾆｭｰ予測計算F.部門CD,H_ﾒﾆｭｰ予測計算F.科目CD"
					xSql = xSql &		  " ,H_ﾒﾆｭｰ予測計算F.売上日,H_ﾒﾆｭｰ予測計算F.ﾒﾆｭｰCD,H_ﾒﾆｭｰ予測計算F.企業食材CD,H_ﾒﾆｭｰ予測計算F.納品日"
					if apintMenuBunrui1SelectFlg = "1" Then
					else
						xSql = xSql &	  " ,H_ﾒﾆｭｰ予測計算F.使用数量"
					end if										
					xSql = xSql &		  " ,H_ﾒﾆｭｰ予測計算F.発注区分,H_ﾒﾆｭｰ予測計算F.発注制御区分"
					
					if xcount = 0 then 
						xSql = xSql & " union "
					end if	
				next	
										
					xSql = xSql & "       )"
				End If

				xSql = xSql & "       H_ﾒﾆｭｰ予測計算F"
				xSql = xSql & "    ON SVH_ﾒﾆｭｰ食材一覧.企業CD       = H_ﾒﾆｭｰ予測計算F.企業CD"
				xSql = xSql & "   AND SVH_ﾒﾆｭｰ食材一覧.店舗CD       = H_ﾒﾆｭｰ予測計算F.店舗CD"
				xSql = xSql & "   AND SVH_ﾒﾆｭｰ食材一覧.部門CD       = H_ﾒﾆｭｰ予測計算F.部門CD"
				xSql = xSql & "   AND SVH_ﾒﾆｭｰ食材一覧.科目CD       = H_ﾒﾆｭｰ予測計算F.科目CD"

				'■ﾒﾆｭｰ分類別発注を行わない場合
				If apintMenuBunruiHacchuKbn = "0" Or apintMenuBunrui1SelectFlg = "1" Then
				else
					xSql = xSql & "   AND SVH_ﾒﾆｭｰ食材一覧.ﾒﾆｭｰ分類CD	= H_ﾒﾆｭｰ予測計算F.ﾒﾆｭｰ分類CD"
				End If

				xSql = xSql & "   AND SVH_ﾒﾆｭｰ食材一覧.ﾒﾆｭｰCD       = H_ﾒﾆｭｰ予測計算F.ﾒﾆｭｰCD"
				xSql = xSql & "   AND SVH_ﾒﾆｭｰ食材一覧.食材CD       = H_ﾒﾆｭｰ予測計算F.企業食材CD"
				xSql = xSql & "   AND SVH_ﾒﾆｭｰ食材一覧.発注制御区分 = H_ﾒﾆｭｰ予測計算F.発注制御区分"
				xSql = xSql & "  LEFT JOIN"
				xSql = xSql & "       VM_企業店舗食材"
				xSql = xSql & "    ON H_ﾒﾆｭｰ予測計算F.企業CD     = VM_企業店舗食材.企業CD"
				xSql = xSql & "   AND H_ﾒﾆｭｰ予測計算F.店舗CD     = VM_企業店舗食材.店舗CD"
				xSql = xSql & "   AND H_ﾒﾆｭｰ予測計算F.企業食材CD = VM_企業店舗食材.企業食材CD"
				xSql = xSql & " WHERE SVH_ﾒﾆｭｰ食材一覧.SESSIONID = '" & Session.SessionID & "'"
				xSql = xSql & "   AND SVH_ﾒﾆｭｰ食材一覧.作成日時  = '" & apstrSysDate & "'"
				xSql = xSql & "   AND (   H_ﾒﾆｭｰ予測計算F.納品日 = '" & Format(DateAdd("d", xIdx, apstrSelDate), "yyyy/mm/dd") & "'"
				xSql = xSql & "        OR (    H_ﾒﾆｭｰ予測計算F.売上日 = '" & Format(DateAdd("d" ,xIdx, apstrSelDate), "yyyy/mm/dd") & "'"
				xSql = xSql & "            AND H_ﾒﾆｭｰ予測計算F.発注区分 = 0"
				xSql = xSql & "           )"
				xSql = xSql & "       )"
				'SQL実行
				objConn.execute xSql
				If err <> 0 Then
					Call csOutputLogTxt(err.number, "afInsertWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","ghr200")
					apintErrCd = 99
					Exit Function
				End If
				
			Next
		
		End If
		
		'******* 進捗バー +1 *******
		Call csSetPGSTATUS_Bar(1)
		
		
	Else
		'★ ソート順が"食材/ﾒﾆｭｰ"の場合 ★
		'　ヘッダ ⇒ 食材別ﾃﾞｰﾀ
		'     食材別の情報と数量を登録
		'     ﾒﾆｭｰ・食材別ﾃﾞｰﾀを元に集計して登録する
		'     明細(ﾒﾆｭｰ)情報を登録しないことで帳票に明細を表示させない
		'　明細   ⇒ ﾒﾆｭｰ・食材別ﾃﾞｰﾀ
		'     ﾒﾆｭｰ・食材別の情報と数量を登録
		'     食材別の情報も保持することで同一食材の改行時のﾍｯﾀﾞ再表示に対応
		'     選択表示項目が"食材"のみの場合はﾍｯﾀﾞﾃﾞｰﾀの集計登録後、ﾃﾞｰﾀ削除を行う
		
		'メニュー・食材別のデータを登録(キー項目のみ)
		xSql = xSqlInsert
		
	'--- 店舗ﾒﾆｭｰと業態ﾒﾆｭｰをそれぞれ取得し、unionする
	for xCount = 0 to 1
		
		xSql = xSql & "SELECT DISTINCT"
		xSql = xSql & "       '" & Session.SessionID & "'"
		xSql = xSql & "     , '" & apstrSysDate & "'"
		xSql = xSql & "     , H_ﾒﾆｭｰ予測計算F.企業CD"
		xSql = xSql & "     , H_ﾒﾆｭｰ予測計算F.店舗CD"
		xSql = xSql & "     , H_ﾒﾆｭｰ予測計算F.部門CD"
		xSql = xSql & "     , M_部門.部門名称"
		xSql = xSql & "     , H_ﾒﾆｭｰ予測計算F.科目CD"
		xSql = xSql & "     , M_科目.科目名称"
		xSql = xSql & "     , H_ﾒﾆｭｰ予測計算F.ﾒﾆｭｰCD"

		'--- M_店舗ﾒﾆｭｰにデータがあれば、M_店舗ﾒﾆｭｰのﾒﾆｭｰ名称／なければ、M_ﾒﾆｭｰのﾒﾆｭｰ名称を表示
		xSql = xSql & "     , CASE WHEN H_ﾒﾆｭｰ予測計算F.店舗CD = M_店舗ﾒﾆｭｰ.店舗CD THEN M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ名称 else M_ﾒﾆｭｰ.ﾒﾆｭｰ名称 end"

		xSql = xSql & "     , H_ﾒﾆｭｰ予測計算F.企業食材CD"
		xSql = xSql & "     , VM_企業店舗食材.企業食材名称"
		xSql = xSql & "     , CASE WHEN 半製品区分 = 1"
		xSql = xSql & "            THEN 本部在庫単位"
		If apintSelCalc = 0 Then
			'計算値(単価単位)
			xSql = xSql & "        ELSE CASE WHEN 新仕入先開始日 <= '" & apstrSelDate & "' THEN 新単価単位 ELSE 単価単位 END"
		Else
			'発注数(発注単位)
			xSql = xSql & "        ELSE CASE WHEN 新仕入先開始日 <= '" & apstrSelDate & "' THEN 新発注単位 ELSE 発注単位 END"
		End If
		xSql = xSql & "        END "
		xSql = xSql & "     , H_ﾒﾆｭｰ予測計算F.半製品CD"
		xSql = xSql & "     , H_ﾒﾆｭｰ予測計算F.発注区分"
		xSql = xSql & "     , '" & apstrSelDate & "'"
		For xIdx = 0 To 13
			xSql = xSql & "     , NULL"
		Next
		xSql = xSql & "     , H_ﾒﾆｭｰ予測計算F.発注制御区分"
		xSql = xSql & "     , VM_企業店舗食材.発注入数"
		xSql = xSql & "     , CASE WHEN H_ﾒﾆｭｰ予測計算F.発注区分 = 0"
		xSql = xSql & "            THEN '※'"
		xSql = xSql & "            ELSE CASE WHEN H_ﾒﾆｭｰ予測計算F.発注制御区分 = 1"
		xSql = xSql & "                      THEN '※'"
		xSql = xSql & "                      ELSE NULL"
		xSql = xSql & "                  END "
		xSql = xSql & "        END "

		xSql = xSql & "     , " & apintMenuBunruiHacchuKbn	'--- ﾒﾆｭｰ分類別発注区分
		'■ﾒﾆｭｰ分類別発注を行う/行わない
		If apintMenuBunruiHacchuKbn = "1" Then
		'--- 行う	
			If apintMenuBunrui1SelectFlg = "1" Then
			'--- ﾒﾆｭｰ分類1で"合計"が選択された場合
				xSql = xSql & "     , 0"		
				xSql = xSql & "     , '合計'"		
			Else 
				If apintMenuBunrui1SelectFlg = "2" And apintMenuBunrui2SelectFlg = "2" Then
				'--- ﾒﾆｭｰ分類1/2どちらもが選択された場合
					xSql = xSql & "     , H_ﾒﾆｭｰ予測計算F.ﾒﾆｭｰ分類CD"		
					xSql = xSql & "     , ﾒﾆｭｰ分類選択1.ﾒﾆｭｰ分類名称"		
				Else
					xSql = xSql & "     , H_ﾒﾆｭｰ予測計算F.ﾒﾆｭｰ分類CD"		
					xSql = xSql & "     , M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類名称"		
				End If
			End If
		Else
		'--- 行わない
			xSql = xSql & "     , 0"		
			xSql = xSql & "     , NULL"		
		End If
		
		xSql = xSql & "  FROM H_ﾒﾆｭｰ予測計算F"
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_店舗"
		xSql = xSql & "    ON H_ﾒﾆｭｰ予測計算F.企業CD = M_店舗.企業CD"
		xSql = xSql & "   AND H_ﾒﾆｭｰ予測計算F.店舗CD = M_店舗.店舗CD"	
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_部門"
		xSql = xSql & "    ON H_ﾒﾆｭｰ予測計算F.企業CD = M_部門.企業CD"
		xSql = xSql & "   AND H_ﾒﾆｭｰ予測計算F.店舗CD = M_部門.店舗CD"	
		xSql = xSql & "   AND H_ﾒﾆｭｰ予測計算F.部門CD = M_部門.部門CD"	
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_科目"
		xSql = xSql & "    ON H_ﾒﾆｭｰ予測計算F.企業CD = M_科目.企業CD"
		xSql = xSql & "   AND H_ﾒﾆｭｰ予測計算F.科目CD = M_科目.科目CD"	
		xSql = xSql & "  LEFT JOIN"
		
		'--- M_ﾒﾆｭｰ、M_店舗ﾒﾆｭｰの両方をjoin
		xSql = xSql & " M_ﾒﾆｭｰ"
		xSql = xSql & "    ON H_ﾒﾆｭｰ予測計算F.企業CD = M_ﾒﾆｭｰ.企業CD"
		xSql = xSql & "   AND M_店舗.業態CD = M_ﾒﾆｭｰ.業態CD"	
		xSql = xSql & "   AND H_ﾒﾆｭｰ予測計算F.ﾒﾆｭｰCD = M_ﾒﾆｭｰ.ﾒﾆｭｰCD"
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & " M_店舗ﾒﾆｭｰ"
		xSql = xSql & "    ON H_ﾒﾆｭｰ予測計算F.企業CD = M_店舗ﾒﾆｭｰ.企業CD"
		xSql = xSql & "   AND M_店舗.店舗CD = M_店舗ﾒﾆｭｰ.店舗CD"
		xSql = xSql & "   AND H_ﾒﾆｭｰ予測計算F.ﾒﾆｭｰCD = M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD"

		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       VM_企業店舗食材"
		xSql = xSql & "    ON H_ﾒﾆｭｰ予測計算F.企業CD     = VM_企業店舗食材.企業CD"
		xSql = xSql & "   AND H_ﾒﾆｭｰ予測計算F.店舗CD     = VM_企業店舗食材.店舗CD"
		xSql = xSql & "   AND H_ﾒﾆｭｰ予測計算F.企業食材CD = VM_企業店舗食材.企業食材CD"
		
		'■ﾒﾆｭｰ分類別発注を行う/行わない
		If apintMenuBunruiHacchuKbn = "1" And apintMenuBunrui2SelectFlg = "0" Then
		'--- 行うでﾒﾆｭｰ分類2が選択なしの場合
			xSql = xSql & " LEFT JOIN"
			xSql = xSql &	   " M_ﾒﾆｭｰ分類"
			xSql = xSql &	" ON H_ﾒﾆｭｰ予測計算F.企業CD = M_ﾒﾆｭｰ分類.企業CD"
			xSql = xSql &  " AND M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類区分 = 1"
			xSql = xSql &  " AND H_ﾒﾆｭｰ予測計算F.ﾒﾆｭｰ分類CD = M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類CD"	
		Else
		'--- 行わないまたはﾒﾆｭｰ分類2が選択された場合
			'■ﾒﾆｭｰ分類選択条件
			'--- ﾒﾆｭｰ分類選択条件の数分ループし、ﾒﾆｭｰ分類が選択されてれば条件追加
			For apintMenuBunruiIndex = 1 To 2
				If (apintMenuBunruiIndex = 1 And apintMenuBunrui1SelectFlg = "2") Or _
				   (apintMenuBunruiIndex = 2 And apintMenuBunrui2SelectFlg = "2") Then
					xSql = xSql & " INNER JOIN"
					xSql = xSql &		" (SELECT H_ﾒﾆｭｰ予測計算F.企業CD, H_ﾒﾆｭｰ予測計算F.店舗CD"
					xSql = xSql &		" , CASE WHEN H_ﾒﾆｭｰ予測計算F.店舗CD = M_店舗ﾒﾆｭｰ.店舗CD THEN 1 ELSE 0 END AS 業店区分"
					xSql = xSql &		 " ,M_店舗ﾒﾆｭｰ.業態CD"
					xSql = xSql &		 " FROM H_ﾒﾆｭｰ予測計算F"
					xSql = xSql &		 " LEFT JOIN"
					xSql = xSql &			  " M_店舗ﾒﾆｭｰ"
					xSql = xSql &		   " ON H_ﾒﾆｭｰ予測計算F.企業CD = M_店舗ﾒﾆｭｰ.企業CD"
					xSql = xSql &		  " AND H_ﾒﾆｭｰ予測計算F.店舗CD = M_店舗ﾒﾆｭｰ.店舗CD"
					xSql = xSql &	 " GROUP BY H_ﾒﾆｭｰ予測計算F.企業CD, H_ﾒﾆｭｰ予測計算F.店舗CD, M_店舗ﾒﾆｭｰ.店舗CD, M_店舗ﾒﾆｭｰ.業態CD"
					xSql = xSql &		" ) 業店" & apintMenuBunruiIndex
					xSql = xSql &	 " ON H_ﾒﾆｭｰ予測計算F.企業CD = 業店" & apintMenuBunruiIndex & ".企業CD"
					xSql = xSql &	" AND H_ﾒﾆｭｰ予測計算F.店舗CD = 業店" & apintMenuBunruiIndex & ".店舗CD"
					'--- 店舗選択ありの場合
					If apstrSelTenpoCd <> "NOSELECT" Then
						xSql = xSql & "   AND H_ﾒﾆｭｰ予測計算F.店舗CD = " & apstrSelTenpoCd
					End If
					xSql = xSql & " INNER JOIN"
					xSql = xSql &		" (SELECT M_ﾒﾆｭｰ分類選択.企業CD, M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰCD, M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類CD"
					xSql = xSql &				" , M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類名称, M_ﾒﾆｭｰ分類選択.Key区分, M_ﾒﾆｭｰ分類選択.KeyCD"
					xSql = xSql &		  " FROM  M_ﾒﾆｭｰ分類選択"
					xSql = xSql &		  " INNER JOIN"
					xSql = xSql &				" M_ﾒﾆｭｰ分類"
					xSql = xSql &			"  ON M_ﾒﾆｭｰ分類選択.企業CD = M_ﾒﾆｭｰ分類.企業CD"
					xSql = xSql &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類区分 = M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類区分"
					xSql = xSql &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類CD = M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類CD"
					xSql = xSql &		  " WHERE M_ﾒﾆｭｰ分類選択.企業CD = " & aplngKigyoCd
					If apintMenuBunruiIndex = 1 Then
						xSql = xSql &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類区分 = 1"
						xSql = xSql &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類CD = " & apstrSelMenuBunrui1Cd			
					Else
						xSql = xSql &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類区分 = 2"
						xSql = xSql &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類CD = " & apstrSelMenuBunrui2Cd
					End If
					xSql = xSql &		" ) ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex
					xSql = xSql &	   " ON H_ﾒﾆｭｰ予測計算F.企業CD = ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".企業CD"
					xSql = xSql &	  " AND H_ﾒﾆｭｰ予測計算F.ﾒﾆｭｰCD = ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".ﾒﾆｭｰCD"
					xSql = xSql &	  " AND ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".Key区分 IN (2, 業店" & apintMenuBunruiIndex & ".業店区分)"
					
					if xcount = 0 then	'--- 店舗
						xSql = xSql &	  " AND CASE WHEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".Key区分 IN (2,0) THEN 業店" & apintMenuBunruiIndex & ".業態CD"
						xSql = xSql &			   " WHEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".Key区分 IN (1)	THEN 業店" & apintMenuBunruiIndex & ".店舗CD END"
						xSql = xSql &		" = CASE WHEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".Key区分 IN (2,0) THEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".KeyCD"
						xSql = xSql &			   " WHEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".Key区分 IN (1)	THEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".KeyCD END"
					else				'--- 業態
						xSql = xSql &	  " AND 業店" & apintMenuBunruiIndex & ".業店区分 in (0, 2)"
					end if
				End If
			Next
			'--- ﾒﾆｭｰ分類1が選択なしの場合のﾒﾆｭｰ分類名称取得のため
			If apintMenuBunrui1SelectFlg = "0" Then
				xSql = xSql & " LEFT JOIN"
				xSql = xSql &	   " M_ﾒﾆｭｰ分類"
				xSql = xSql &	" ON H_ﾒﾆｭｰ予測計算F.企業CD = M_ﾒﾆｭｰ分類.企業CD"
				xSql = xSql &  " AND H_ﾒﾆｭｰ予測計算F.ﾒﾆｭｰ分類CD = M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類CD"	
			End If
		End If
		
		xSql = xSql & " WHERE H_ﾒﾆｭｰ予測計算F.企業CD = " & aplngKigyoCd
		If apstrSelTenpoCd <> "NOSELECT" Then
			xSql = xSql & "   AND H_ﾒﾆｭｰ予測計算F.店舗CD=" & apstrSelTenpoCd
		End If
		If apstrSelBumonCd <> "NOSELECT" Then
			xSql = xSql & "   AND H_ﾒﾆｭｰ予測計算F.部門CD=" & apstrSelBumonCd
		End If
		If apstrSelKamokuCd <> "NOSELECT" Then
			xSql = xSql & "   AND H_ﾒﾆｭｰ予測計算F.科目CD=" & apstrSelKamokuCd
		End If

		'■ﾒﾆｭｰ分類別発注を行う場合
		If apintMenuBunruiHacchuKbn = "1" Then
			If apintMenuBunrui1SelectFlg = "2" Then
				xSql = xSql &	" AND H_ﾒﾆｭｰ予測計算F.ﾒﾆｭｰ分類CD = " & apstrSelMenuBunrui1Cd
			End If
		End If

		xSql = xSql & "   AND (   (    H_ﾒﾆｭｰ予測計算F.発注区分 = 1"
		xSql = xSql & "            AND H_ﾒﾆｭｰ予測計算F.納品日  >= '" & apstrSelDate & "'"
		xSql = xSql & "            AND H_ﾒﾆｭｰ予測計算F.納品日  <= '" & Format(DateAdd("d", 7, apstrSelDate), "yyyy/mm/dd") & "'"
		xSql = xSql & "           )"
		xSql = xSql & "        OR (    H_ﾒﾆｭｰ予測計算F.発注区分 = 0"
		xSql = xSql & "            AND H_ﾒﾆｭｰ予測計算F.売上日  >= '" & apstrSelDate & "'"
		xSql = xSql & "            AND H_ﾒﾆｭｰ予測計算F.売上日  <= '" & Format(DateAdd("d", 7, apstrSelDate), "yyyy/mm/dd") & "'"
		xSql = xSql & "           )"
		xSql = xSql & "       )"
		
		if xcount = 0 then 
			xSql = xSql & " union "
		end if	
	next	
		
		'SQL実行
		objConn.execute xSql
		If err <> 0 Then
			Call csOutputLogTxt(err.number, "afInsertWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","ghr200")
			apintErrCd = 99
			Exit Function
		End If
		
		'******* 進捗バー +1 *******
		Call csSetPGSTATUS_Bar(1)
		
			
		'メニュー・食材別のデータを更新
		For xIdx = 0 To 6
			xSql = ""
			xSql = xSql & "UPDATE SVH_ﾒﾆｭｰ食材一覧"
			If apintSelCalc = 0 Then
				'計算値
				xSql = xSql & "   SET ﾒﾆｭｰ数量" & xIdx+1 & " = IsNull(H_ﾒﾆｭｰ予測計算F.使用数量,0)"
			Else
				'発注数(入数で除算し丸める)
				xSql = xSql & "   SET ﾒﾆｭｰ数量" & xIdx+1 & " = IsNull((H_ﾒﾆｭｰ予測計算F.使用数量 / VM_企業店舗食材.発注入数), IsNull(H_ﾒﾆｭｰ予測計算F.使用数量,0))"
			End If
			xSql = xSql & "  FROM SVH_ﾒﾆｭｰ食材一覧"
			xSql = xSql & "  LEFT JOIN"

			'■ﾒﾆｭｰ分類別発注を行わない場合もしくは「合計」表示の場合
			If apintMenuBunruiHacchuKbn = "0" Or apintMenuBunrui1SelectFlg = "1" Then
			
				xSql = xSql & " ("
			'--- 店舗ﾒﾆｭｰと業態ﾒﾆｭｰをそれぞれ取得し、unionする
			for xCount = 0 to 1

				xSql = xSql & " select H_ﾒﾆｭｰ予測計算F.企業CD,H_ﾒﾆｭｰ予測計算F.店舗CD,H_ﾒﾆｭｰ予測計算F.部門CD,H_ﾒﾆｭｰ予測計算F.科目CD"
				xSql = xSql &		 " ,H_ﾒﾆｭｰ予測計算F.売上日,H_ﾒﾆｭｰ予測計算F.ﾒﾆｭｰCD,H_ﾒﾆｭｰ予測計算F.企業食材CD,H_ﾒﾆｭｰ予測計算F.納品日"
				xSql = xSql &		 " ,sum(H_ﾒﾆｭｰ予測計算F.使用数量) as 使用数量,H_ﾒﾆｭｰ予測計算F.発注区分,H_ﾒﾆｭｰ予測計算F.発注制御区分"',ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類CD"
				xSql = xSql &  " from H_ﾒﾆｭｰ予測計算F"

				'■ﾒﾆｭｰ分類選択条件
				'--- ﾒﾆｭｰ分類選択条件の数分ループし、ﾒﾆｭｰ分類が選択されてれば条件追加
				For apintMenuBunruiIndex = 1 To 2
					If (apintMenuBunruiIndex = 1 And apintMenuBunrui1SelectFlg = "2") Or _
					   (apintMenuBunruiIndex = 2 And apintMenuBunrui2SelectFlg = "2") Then
						xSql = xSql & " INNER JOIN"
						xSql = xSql &		" (SELECT H_ﾒﾆｭｰ予測計算F.企業CD, H_ﾒﾆｭｰ予測計算F.店舗CD"
						xSql = xSql &		" , CASE WHEN H_ﾒﾆｭｰ予測計算F.店舗CD = M_店舗ﾒﾆｭｰ.店舗CD THEN 1 ELSE 0 END AS 業店区分"
						xSql = xSql &		 " ,M_店舗ﾒﾆｭｰ.業態CD"
						xSql = xSql &		 " FROM H_ﾒﾆｭｰ予測計算F"
						xSql = xSql &		 " LEFT JOIN"
						xSql = xSql &			  " M_店舗ﾒﾆｭｰ"
						xSql = xSql &		   " ON H_ﾒﾆｭｰ予測計算F.企業CD = M_店舗ﾒﾆｭｰ.企業CD"
						xSql = xSql &		  " AND H_ﾒﾆｭｰ予測計算F.店舗CD = M_店舗ﾒﾆｭｰ.店舗CD"
						xSql = xSql &	 " GROUP BY H_ﾒﾆｭｰ予測計算F.企業CD, H_ﾒﾆｭｰ予測計算F.店舗CD, M_店舗ﾒﾆｭｰ.店舗CD, M_店舗ﾒﾆｭｰ.業態CD"
						xSql = xSql &		" ) 業店" & apintMenuBunruiIndex
						xSql = xSql &	 " ON H_ﾒﾆｭｰ予測計算F.企業CD = 業店" & apintMenuBunruiIndex & ".企業CD"
						xSql = xSql &	" AND H_ﾒﾆｭｰ予測計算F.店舗CD = 業店" & apintMenuBunruiIndex & ".店舗CD"
						'--- 店舗選択ありの場合
						If apstrSelTenpoCd <> "NOSELECT" Then
							xSql = xSql & "   AND H_ﾒﾆｭｰ予測計算F.店舗CD = " & apstrSelTenpoCd
						End If
						xSql = xSql & " INNER JOIN"
						xSql = xSql &		" (SELECT M_ﾒﾆｭｰ分類選択.企業CD, M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰCD, M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類CD"
						xSql = xSql &				" , M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類名称, M_ﾒﾆｭｰ分類選択.Key区分, M_ﾒﾆｭｰ分類選択.KeyCD"
						xSql = xSql &		  " FROM  M_ﾒﾆｭｰ分類選択"
						xSql = xSql &		  " INNER JOIN"
						xSql = xSql &				" M_ﾒﾆｭｰ分類"
						xSql = xSql &			"  ON M_ﾒﾆｭｰ分類選択.企業CD = M_ﾒﾆｭｰ分類.企業CD"
						xSql = xSql &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類区分 = M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類区分"
						xSql = xSql &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類CD = M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類CD"
						xSql = xSql &		  " WHERE M_ﾒﾆｭｰ分類選択.企業CD = " & aplngKigyoCd
						If apintMenuBunruiIndex = 1 Then
							xSql = xSql &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類区分 = 1"
							xSql = xSql &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類CD = " & apstrSelMenuBunrui1Cd			
						Else
							xSql = xSql &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類区分 = 2"
							xSql = xSql &			" AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類CD = " & apstrSelMenuBunrui2Cd
						End If
						xSql = xSql &		" ) ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex
						xSql = xSql &	   " ON H_ﾒﾆｭｰ予測計算F.企業CD = ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".企業CD"
						xSql = xSql &	  " AND H_ﾒﾆｭｰ予測計算F.ﾒﾆｭｰCD = ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".ﾒﾆｭｰCD"
						xSql = xSql &	  " AND ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".Key区分 IN (2, 業店" & apintMenuBunruiIndex & ".業店区分)"

						if xcount = 0 then	'--- 店舗
							xSql = xSql &	  " AND CASE WHEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".Key区分 IN (2,0) THEN 業店" & apintMenuBunruiIndex & ".業態CD"
							xSql = xSql &			   " WHEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".Key区分 IN (1)	THEN 業店" & apintMenuBunruiIndex & ".店舗CD END"
							xSql = xSql &		" = CASE WHEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".Key区分 IN (2,0) THEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".KeyCD"
							xSql = xSql &			   " WHEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".Key区分 IN (1)	THEN ﾒﾆｭｰ分類選択" & apintMenuBunruiIndex & ".KeyCD END"
						else				'--- 業態
							xSql = xSql &	  " AND 業店" & apintMenuBunruiIndex & ".業店区分 in (0, 2)"
						end if
					End If
				Next
				xSql = xSql & " group by H_ﾒﾆｭｰ予測計算F.企業CD,H_ﾒﾆｭｰ予測計算F.店舗CD,H_ﾒﾆｭｰ予測計算F.部門CD,H_ﾒﾆｭｰ予測計算F.科目CD"
				xSql = xSql &		  " ,H_ﾒﾆｭｰ予測計算F.売上日,H_ﾒﾆｭｰ予測計算F.ﾒﾆｭｰCD,H_ﾒﾆｭｰ予測計算F.企業食材CD,H_ﾒﾆｭｰ予測計算F.納品日"
				xSql = xSql &		  " ,H_ﾒﾆｭｰ予測計算F.発注区分,H_ﾒﾆｭｰ予測計算F.発注制御区分"',ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類CD"

				if xcount = 0 then 
					xSql = xSql & " union "
				end if	
			next	

				xSql = xSql & "       )"
			End If

			xSql = xSql & "       H_ﾒﾆｭｰ予測計算F"
			xSql = xSql & "    ON SVH_ﾒﾆｭｰ食材一覧.企業CD       = H_ﾒﾆｭｰ予測計算F.企業CD"
			xSql = xSql & "   AND SVH_ﾒﾆｭｰ食材一覧.店舗CD       = H_ﾒﾆｭｰ予測計算F.店舗CD"
			xSql = xSql & "   AND SVH_ﾒﾆｭｰ食材一覧.部門CD       = H_ﾒﾆｭｰ予測計算F.部門CD"
			xSql = xSql & "   AND SVH_ﾒﾆｭｰ食材一覧.科目CD       = H_ﾒﾆｭｰ予測計算F.科目CD"

			'■ﾒﾆｭｰ分類別発注を行わない場合
			If apintMenuBunruiHacchuKbn = "0" Or apintMenuBunrui1SelectFlg = "1" Then
			else
				xSql = xSql & "   AND SVH_ﾒﾆｭｰ食材一覧.ﾒﾆｭｰ分類CD = H_ﾒﾆｭｰ予測計算F.ﾒﾆｭｰ分類CD"
			End If

			xSql = xSql & "   AND SVH_ﾒﾆｭｰ食材一覧.ﾒﾆｭｰCD       = H_ﾒﾆｭｰ予測計算F.ﾒﾆｭｰCD"
			xSql = xSql & "   AND SVH_ﾒﾆｭｰ食材一覧.食材CD       = H_ﾒﾆｭｰ予測計算F.企業食材CD"
			xSql = xSql & "   AND SVH_ﾒﾆｭｰ食材一覧.発注制御区分 = H_ﾒﾆｭｰ予測計算F.発注制御区分"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       VM_企業店舗食材"
			xSql = xSql & "    ON H_ﾒﾆｭｰ予測計算F.企業CD     = VM_企業店舗食材.企業CD"
			xSql = xSql & "   AND H_ﾒﾆｭｰ予測計算F.店舗CD     = VM_企業店舗食材.店舗CD"
			xSql = xSql & "   AND H_ﾒﾆｭｰ予測計算F.企業食材CD = VM_企業店舗食材.企業食材CD"
			xSql = xSql & " WHERE SVH_ﾒﾆｭｰ食材一覧.SESSIONID = '" & Session.SessionID & "'"
			xSql = xSql & "   AND SVH_ﾒﾆｭｰ食材一覧.作成日時  = '" & apstrSysDate & "'"
			xSql = xSql & "   AND (   H_ﾒﾆｭｰ予測計算F.納品日 = '" & Format(DateAdd("d", xIdx, apstrSelDate), "yyyy/mm/dd") & "'"
			xSql = xSql & "        OR (    H_ﾒﾆｭｰ予測計算F.売上日 = '" & Format(DateAdd("d" ,xIdx, apstrSelDate), "yyyy/mm/dd") & "'"
			xSql = xSql & "            AND H_ﾒﾆｭｰ予測計算F.発注区分 = 0"
			xSql = xSql & "           )"
			xSql = xSql & "       )"
			'SQL実行
			objConn.execute xSql
			If err <> 0 Then
				Call csOutputLogTxt(err.number, "afInsertWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","ghr200")
				apintErrCd = 99
				Exit Function
			End If
			
		Next
		
		'******* 進捗バー +1 *******
		Call csSetPGSTATUS_Bar(1)
		
		
		'メニュー・食材別のデータを元に、食材別データを登録
		xSql = xSqlInsert
		xSql = xSql & "SELECT SESSIONID"
		xSql = xSql & "     , 作成日時"
		xSql = xSql & "     , 企業CD"
		xSql = xSql & "     , 店舗CD"
		xSql = xSql & "     , 部門CD"
		xSql = xSql & "     , 部門名称"
		xSql = xSql & "     , 科目CD"
		xSql = xSql & "     , 科目名称"
		xSql = xSql & "     , '0'"	'ﾒﾆｭｰCDに"0"を登録
		xSql = xSql & "     , ''"
		xSql = xSql & "     , 食材CD"
		xSql = xSql & "     , 食材名称"
		xSql = xSql & "     , 単位"
		xSql = xSql & "     , 半製品CD"
		xSql = xSql & "     , 発注区分"
		xSql = xSql & "     , 納品日"
		xSql = xSql & "     , SUM(ﾒﾆｭｰ数量1)"
		xSql = xSql & "     , SUM(ﾒﾆｭｰ数量2)"
		xSql = xSql & "     , SUM(ﾒﾆｭｰ数量3)"
		xSql = xSql & "     , SUM(ﾒﾆｭｰ数量4)"
		xSql = xSql & "     , SUM(ﾒﾆｭｰ数量5)"
		xSql = xSql & "     , SUM(ﾒﾆｭｰ数量6)"
		xSql = xSql & "     , SUM(ﾒﾆｭｰ数量7)"
		xSql = xSql & "     , NULL"
		xSql = xSql & "     , NULL"
		xSql = xSql & "     , NULL"
		xSql = xSql & "     , NULL"
		xSql = xSql & "     , NULL"
		xSql = xSql & "     , NULL"
		xSql = xSql & "     , NULL"
		xSql = xSql & "     , 発注制御区分"
		xSql = xSql & "     , NULL"

''		xSql = xSql & "     , ﾒﾆｭｰ計算非表示ﾌﾗｸﾞ"
		xSql = xSql & "     , NULL"

		xSql = xSql &	   ", ﾒﾆｭｰ分類別発注区分"
		xSql = xSql &	   ", ﾒﾆｭｰ分類CD"
		xSql = xSql &	   ", ﾒﾆｭｰ分類名称"		
		
		xSql = xSql & "  FROM SVH_ﾒﾆｭｰ食材一覧"
		xSql = xSql & " WHERE SVH_ﾒﾆｭｰ食材一覧.SESSIONID = '" & Session.SessionID & "'"
		xSql = xSql & "   AND SVH_ﾒﾆｭｰ食材一覧.作成日時  = '" & apstrSysDate & "'"
		xSql = xSql & " GROUP BY"
		xSql = xSql & "       SESSIONID"
		xSql = xSql & "     , 作成日時"
		xSql = xSql & "     , 企業CD"
		xSql = xSql & "     , 店舗CD"
		xSql = xSql & "     , 部門CD"
		xSql = xSql & "     , 部門名称"
		xSql = xSql & "     , 科目CD"
		xSql = xSql & "     , 科目名称"
		xSql = xSql & "     , 食材CD"
		xSql = xSql & "     , 食材名称"
		xSql = xSql & "     , 単位"
		xSql = xSql & "     , 納品日"
		xSql = xSql & "     , 半製品CD"
		xSql = xSql & "     , 発注区分"
		xSql = xSql & "     , 発注制御区分"

''		xSql = xSql & "     , ﾒﾆｭｰ計算非表示ﾌﾗｸﾞ"

		xSql = xSql &	   ", ﾒﾆｭｰ分類別発注区分"
		xSql = xSql &	   ", ﾒﾆｭｰ分類CD"
		xSql = xSql &	   ", ﾒﾆｭｰ分類名称"		

		'SQL実行
		objConn.execute xSql
		If err <> 0 Then
			Call csOutputLogTxt(err.number, "afInsertWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","ghr200")
			apintErrCd = 99
			Exit Function
		End If
		
		
		'******* 進捗バー +1 *******
		Call csSetPGSTATUS_Bar(1)
		
		
		If apintSelTani = 2 Then
			'表示項目が"食材"の場合、メニュー・食材別データは不要なので削除する
			xSql = ""
			xSql = xSql & "DELETE "
			xSql = xSql & "  FROM SVH_ﾒﾆｭｰ食材一覧"
			xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
			xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
			xSql = xSql & "   AND ﾒﾆｭｰCD   <> '0'"
			'SQL実行
			objConn.execute xSql
			If err <> 0 Then
				Call csOutputLogTxt(err.number, "afInsertWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","ghr200")
				apintErrCd = 99
				Exit Function
			End If
		
		Else
			'食材途中での改行に対応するため、全ﾒﾆｭｰﾃﾞｰﾀに食材数を更新する
			xSql = ""
			xSql = xSql & "UPDATE SVH_ﾒﾆｭｰ食材一覧"
			xSql = xSql & "   SET 納品数量1 = WK_食材数量.納品数量1"
			xSql = xSql & "     , 納品数量2 = WK_食材数量.納品数量2"
			xSql = xSql & "     , 納品数量3 = WK_食材数量.納品数量3"
			xSql = xSql & "     , 納品数量4 = WK_食材数量.納品数量4"
			xSql = xSql & "     , 納品数量5 = WK_食材数量.納品数量5"
			xSql = xSql & "     , 納品数量6 = WK_食材数量.納品数量6"
			xSql = xSql & "     , 納品数量7 = WK_食材数量.納品数量7"
			xSql = xSql & "  FROM SVH_ﾒﾆｭｰ食材一覧"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       SVH_ﾒﾆｭｰ食材一覧 WK_食材数量"
			xSql = xSql & "    ON SVH_ﾒﾆｭｰ食材一覧.SESSIONID    = WK_食材数量.SESSIONID"
			xSql = xSql & "   AND SVH_ﾒﾆｭｰ食材一覧.作成日時     = WK_食材数量.作成日時"
			xSql = xSql & "   AND SVH_ﾒﾆｭｰ食材一覧.企業CD       = WK_食材数量.企業CD"
			xSql = xSql & "   AND SVH_ﾒﾆｭｰ食材一覧.店舗CD       = WK_食材数量.店舗CD"
			xSql = xSql & "   AND SVH_ﾒﾆｭｰ食材一覧.部門CD       = WK_食材数量.部門CD"
			xSql = xSql & "   AND SVH_ﾒﾆｭｰ食材一覧.食材CD       = WK_食材数量.食材CD"
			xSql = xSql & "   AND SVH_ﾒﾆｭｰ食材一覧.半製品CD     = WK_食材数量.半製品CD"
			xSql = xSql & "   AND SVH_ﾒﾆｭｰ食材一覧.発注制御区分 = WK_食材数量.発注制御区分"
			xSql = xSql & "   AND WK_食材数量.ﾒﾆｭｰCD            = '0'"
			xSql = xSql & "   AND WK_食材数量.ﾒﾆｭｰ名称          = ''"
			xSql = xSql & " WHERE SVH_ﾒﾆｭｰ食材一覧.SESSIONID = '" & Session.SessionID & "'"
			xSql = xSql & "   AND SVH_ﾒﾆｭｰ食材一覧.作成日時  = '" & apstrSysDate & "'"
			xSql = xSql & "   AND SVH_ﾒﾆｭｰ食材一覧.ﾒﾆｭｰCD   <> '0'"
			'SQL実行
			objConn.execute xSql
			If err <> 0 Then
				Call csOutputLogTxt(err.number, "afInsertWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","ghr200")
				apintErrCd = 99
				Exit Function
			End If
			
		End If
		
	End If
	
	'******* 進捗バー +1 *******
	Call csSetPGSTATUS_Bar(1)
	
	
	'単位名称を更新
	xSql = ""
	xSql = xSql & "UPDATE SVH_ﾒﾆｭｰ食材一覧"
	xSql = xSql & "   SET 単位 = M_単位.単位名称"
	xSql = xSql & "  FROM SVH_ﾒﾆｭｰ食材一覧"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_単位"
	xSql = xSql & "    ON SVH_ﾒﾆｭｰ食材一覧.単位 = Convert(Varchar, M_単位.単位CD)"
	xSql = xSql & " WHERE SVH_ﾒﾆｭｰ食材一覧.SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND SVH_ﾒﾆｭｰ食材一覧.作成日時  = '" & apstrSysDate & "'"
	'SQL実行
	objConn.execute xSql
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afInsertWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","ghr200")
		apintErrCd = 99
		Exit Function
	End If
	
	
	'正常終了
	afInsertWorkData = True
	
End Function
%>


<%
Function afUpdateWorkDataDisplayName()
'************************************************************************
'*  関数名		: afUpdateWorkDataDisplayName() 
'*  版数		: 001
'*  機能概要	: ワークデータの表示企業/店舗名を更新
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*  更新履歴	: 2010/04/05 Ver 001 新規作成 by 鈴木
'************************************************************************
	Dim xSql
	Dim xstrJoinSql
	Dim xstrItemKigyoCD_L
	Dim xstrItemKigyoNM_L
	Dim xstrItemKigyoDisp_R
	Dim xstrItemTenpoNM

On Error Resume Next
	
	afUpdateWorkDataDisplayName = False
	
	'帳票表示設定を取得
	If Not cfGetRptDispConf(aplngKigyoCd, Session("wk_BrcCd"), Session("wk_ComType"), "SVH_ﾒﾆｭｰ食材一覧", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
		Call csOutputLogTxt(err.number, "afUpdateWorkDataDisplayName(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error","ghr200")
		apintErrCd = 99
		Exit Function
	End If
	
	xSql = ""
	xSql = xSql & "UPDATE SVH_ﾒﾆｭｰ食材一覧"
	xSql = xSql & "   SET 企業CDL   = " & xstrItemKigyoCD_L
	xSql = xSql & "     , 企業名称L = " & xstrItemKigyoNM_L
	xSql = xSql & "     , 店舗名称  = " & xstrItemTenpoNM
	'xSql = xSql & "     , 企業名称R = " & xstrItemKigyoDisp_R
	xSql = xSql & "  FROM SVH_ﾒﾆｭｰ食材一覧"
	xSql = xSql & xstrJoinSql
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	'SQL実行
	objconn.execute xSql
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afUpdateWorkDataDisplayName(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "ghr200")
		apintErrCd = 99
		Exit Function
	End If
	
	'正常終了
	afUpdateWorkDataDisplayName = True
End Function
%>


<%
Function afOpenRpt()
'************************************************************************
'*  関数名		: Function afOpenRpt() 
'*  版数		: 002
'*  機能概要	: レポート表示
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*  更新履歴	: 2005/03/18 Ver 001 版数を001とする  by 山村
'*				: 2010/03/15 Ver 002 SVF化 by 鈴木
'************************************************************************
	Dim xSql
	Dim xobjSvf
	
	Dim xOrderBy

On Error Resume Next
	
	afOpenRpt = False
	xOrderBy = ""
	
	'抽出SQL作成
	xSql = ""
	xSql = xSql & " SELECT SESSIONID, 作成日時, 企業CD, 企業CDL, 企業名称L, 店舗CD, 店舗名称, 部門CD, 部門名称, 科目CD"
''	xSql = xSql &		", 科目名称, ﾒﾆｭｰCD, ﾒﾆｭｰ名称, 食材CD, 食材名称, 食材CD区分, 半製品CD, 発注区分, 単位, 納品日"
	xSql = xSql &		", 科目名称, ﾒﾆｭｰCD, ﾒﾆｭｰ名称, 食材CD, 食材名称, 食材CD区分, 発注区分, 単位, 納品日"
''	'■合計表示との分岐
''	If apintMenuBunrui1SelectFlg = 1 Then
		xSql = xSql &	", SUM(ISNULL(納品数量1, 0)) AS 納品数量1, SUM(ISNULL(納品数量2, 0)) AS 納品数量2"
		xSql = xSql &	", SUM(ISNULL(納品数量3, 0)) AS 納品数量3, SUM(ISNULL(納品数量4, 0)) AS 納品数量4"
		xSql = xSql &	", SUM(ISNULL(納品数量5, 0)) AS 納品数量5, SUM(ISNULL(納品数量6, 0)) AS 納品数量6"
		xSql = xSql &	", SUM(ISNULL(納品数量7, 0)) AS 納品数量7"
		xSql = xSql &	", SUM(ISNULL(ﾒﾆｭｰ数量1, 0)) AS ﾒﾆｭｰ数量1, SUM(ISNULL(ﾒﾆｭｰ数量2, 0)) AS ﾒﾆｭｰ数量2"
		xSql = xSql &	", SUM(ISNULL(ﾒﾆｭｰ数量3, 0)) AS ﾒﾆｭｰ数量3, SUM(ISNULL(ﾒﾆｭｰ数量4, 0)) AS ﾒﾆｭｰ数量4"
		xSql = xSql &	", SUM(ISNULL(ﾒﾆｭｰ数量5, 0)) AS ﾒﾆｭｰ数量5, SUM(ISNULL(ﾒﾆｭｰ数量6, 0)) AS ﾒﾆｭｰ数量6"
		xSql = xSql &	", SUM(ISNULL(ﾒﾆｭｰ数量7, 0)) AS ﾒﾆｭｰ数量7"
		xSql = xSql &	", 発注制御区分, SUM(ISNULL(発注入数, 0)) AS 発注入数, ﾒﾆｭｰ計算非表示ﾌﾗｸﾞ"
		xSql = xSql &	", ﾒﾆｭｰ分類別発注区分, ﾒﾆｭｰ分類CD, ﾒﾆｭｰ分類名称"
''	Else
''		xSql = xSql &	", 納品数量1, 納品数量2, 納品数量3, 納品数量4, 納品数量5, 納品数量6, 納品数量7"
''		xSql = xSql &	", ﾒﾆｭｰ数量1, ﾒﾆｭｰ数量2, ﾒﾆｭｰ数量3, ﾒﾆｭｰ数量4, ﾒﾆｭｰ数量5, ﾒﾆｭｰ数量6, ﾒﾆｭｰ数量7"
''		xSql = xSql &	", 発注制御区分, 発注入数, ﾒﾆｭｰ計算非表示ﾌﾗｸﾞ, ﾒﾆｭｰ分類別発注区分, ﾒﾆｭｰ分類CD, ﾒﾆｭｰ分類名称"
''	End If
	xSql = xSql &		", Right('0000000' + Convert(Varchar, 企業CD), 8) + Right('000' + Convert(Varchar, 店舗CD), 4)"
	xSql = xSql &	   " + Right('000' + Convert(Varchar, 部門CD), 4) + Right('000' + Convert(Varchar, 科目CD), 4)"
	'■ﾒﾆｭｰ分類別発注を行う場合でﾒﾆｭｰ分類1が"合計"でない場合、ﾒﾆｭｰ分類CD毎に改ページ
	If apintMenuBunruiHacchuKbn = "1" AND apintMenuBunrui1SelectFlg <> "1" Then
		xSql = xSql & " + Right('000' + Convert(Varchar, ﾒﾆｭｰ分類CD), 4)"
		'--- ORDER BY の項目に追加
		xOrderBy = ", ﾒﾆｭｰ分類CD"
	End If
	xSql = xSql &	  " AS 改ページキー"
	
	'--- From
	xSql = xSql & "  FROM SVH_ﾒﾆｭｰ食材一覧"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'" 
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"

''	'■合計表示の場合ｸﾞﾙｰﾌﾟ化
''	If apintMenuBunrui1SelectFlg = 1 Then
		xSql = xSql & " GROUP BY SESSIONID, 作成日時, 企業CD, 企業CDL, 企業名称L, 店舗CD, 店舗名称, 部門CD, 部門名称, 科目CD"
		xSql = xSql &		  ", 科目名称, ﾒﾆｭｰCD, ﾒﾆｭｰ名称, 食材CD, 食材名称, 食材CD区分, 発注区分, 単位, 納品日"
''		xSql = xSql &		  ", 科目名称, ﾒﾆｭｰCD, ﾒﾆｭｰ名称, 食材CD, 食材名称, 食材CD区分, 半製品CD, 発注区分, 単位, 納品日"
		xSql = xSql &		  ", 発注制御区分, ﾒﾆｭｰ計算非表示ﾌﾗｸﾞ, ﾒﾆｭｰ分類別発注区分, ﾒﾆｭｰ分類CD, ﾒﾆｭｰ分類名称"
		xSql = xSql &		  ", RIGHT('0000000' + CONVERT(Varchar, 企業CD), 8) + RIGHT('000' + CONVERT(Varchar, 店舗CD), 4)"
		xSql = xSql &		 " + RIGHT('000' + CONVERT(Varchar, 部門CD), 4) + RIGHT('000' + CONVERT(Varchar, 科目CD), 4)"
''	End If
	
	xSql = xSql & " ORDER BY"
	If apintSelOrder = 0 Then
		'ﾒﾆｭｰ/食材
''		xSql = xSql & " 店舗CD, 部門CD, 科目CD" & xOrderBy & ", ﾒﾆｭｰCD,ﾒﾆｭｰ名称, CASE WHEN 発注区分=0 THEN 食材CD ELSE 半製品CD END, 発注区分, 食材CD"
		xSql = xSql & " 店舗CD, 部門CD, 科目CD" & xOrderBy & ", ﾒﾆｭｰCD,ﾒﾆｭｰ名称, 発注区分, 食材CD"
	Else
		'食材/ﾒﾆｭｰ
		xSql = xSql & " 店舗CD, 部門CD, 科目CD" & xOrderBy & ", 食材CD, 発注制御区分, ﾒﾆｭｰCD, ﾒﾆｭｰ名称"
	End If
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afOpenRpt(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","ghr200")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = 1
			Exit Function
	End Select
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	If apintSelOrder = 0 Then
		xobjSvf.pLayoutFileName = "ghr200_1.xml"
	Else
		xobjSvf.pLayoutFileName = "ghr200_2.xml"
	End If
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	'直接設定
	xobjSvf.AddItemAssign "出力順" , apintSelOrder
	xobjSvf.AddItemAssign "表示項目" , apintSelTani
	xobjSvf.AddItemAssign "食材CD表示" , apintSelDisp
	xobjSvf.AddItemAssign "表示数値" , apintSelCalc
	
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(False, apstrSysDate)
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
	
	afOpenRpt = True
End Function
%>


<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/13 Ver 001 版数を001とする  by 田中
'************************************************************************
	Dim xMsg

	If apintErrCd <> 99 Then
		'操作監視履歴(検索終了)
		If PG_KANSHI="ON" Then
			Call cfSrchWriteEndLog(False, apstrSysDate)
		End If
	End If
	
	Select case apintErrCd
		Case 1
			xMsg = "検索データはありませんでした"
		Case 99
			xMsg = "データベースエラー(管理者に問い合わせてください)"
	End Select

	'******* 進捗バー 終了 *******
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
	
%>
<body onload="ajPrevOn();">
<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
<tr align="center">
	<td nowrap align="center">
		<font color="red"><strong><% = xMsg%><strong></font>
	</td>
</tr>
</table>
</body>
</html>
<%
End Sub
%>

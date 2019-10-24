<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/02/05 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<%
Dim aglngKigyoCd			'企業CD
Dim aglngTenpoCd			'店舗CD
Dim aglngUserCd				'ユーザID
Dim agstrWkTime				'ワークファイル登録用作成日時
Dim agintError				'エラーCD
Dim agstrHacchuDay			'発注日
Dim agstrUriageDay			'売上日
Dim agstrHyojiTbl()			'表示用配列
Dim agstrPhase				'フェイズ
Dim agflgUseWkData			'ワークファイルデータ使用フラグ
Dim xTemp					'Temp変数
Dim i						'カウンタ
Dim agintHyojiKensu			'1ページの最大表示件数
Dim agstrHyojiResult		'改ページ判断フラグ
Dim aglngRecNum				'ページのレコードナンバー
Dim agintPageHoukou			'ページの方向
Dim aglngRecCnt				'検索結果データ総数
Dim agstrWkID				'WKファイルKey

'メイン
call asMain
%>

<%	
Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	aglngKigyoCd = Session("wk_ComCD")					'企業CD
	aglngTenpoCd = Request("hidTenpoCd")				'店舗CD
	aglngUserCd = Session("LogonID")						'ユーザID
	agintError = 0										'エラーコード(初期化)
	agintHyojiKensu = 10								'1ページの最大表示件数
	aglngRecNum = Request("hidRecNum")					'ページのレコードナンバー
	agintPageHoukou = Request("hidPageHoukou")			'ページの方向
	agstrHacchuDay = Request("hidHacchuDay")			'発注日
	agstrUriageDay = Request("hidUriageDay")			'納品日
	agstrPhase = Request("hidPhase")					'フェイズ
	agstrWkTime = Request("hidWkTime")					'ワークファイル登録用作成日時
	agstrWkID = SESSION.SessionID 
	
	select case agstrPhase
	case "1"
	'改ページ時
		'ワークテーブル更新
		if afWkKoushin = false then
			if agintError <> 0 then
				'エラー画面へ
				call asErrorHTML
			end if
			exit sub
		end if
	case "2"
	'計算開始時
		'ワークテーブル更新
		if afWkKoushin = false then
			if agintError <> 0 then
				'エラー画面へ
				call asErrorHTML
			end if
			exit sub
		end if
		'ﾒﾆｭｰ予測訂正Fデータ登録
		if afMenuYosokuTeiseiKoushin = false then
			if agintError <> 0 then
				'エラー画面へ
				call asErrorHTML
			end if
			exit sub
		end if
		'HTML文作成
		call asKekkaHTML(2)		
		exit sub
	case "3"
	'検索時
		'ワークテーブル更新
		if afWkKoushin = false then
			if agintError <> 0 then
				'エラー画面へ
				call asErrorHTML
			end if
			exit sub
		end if
		'HTML文作成
		call asKekkaHTML(4)		
		exit sub
	case else
	'初回時
		aglngRecNum = 0									'ページのレコードナンバー
		agintPageHoukou = 0								'ページの方向	
	
		'表示データ取得
		if afGetData = false then
			if agintError <> 0 then
				'エラー画面へ
				call asErrorHTML
			end if
			exit sub
		end if
		'ワークからデータを取れなかったときの処理
		if agflgUseWkData = false then
			'ワークテーブルに保存
			if afSaveToWk = false then
				if agintError <> 0 then
					'エラー画面へ
					call asErrorHTML
				end if
				exit sub
			end if
		end if
	end select
	'ワークテーブルからデータ取得
	if afGetHyojiDataTbl = false then
		if agintError <> 0 then
			'エラー画面へ
			call asErrorHTML
		end if
		exit sub
	end if
	'HTML出力
	call asMakeHTML	
End sub
%>

<%
function afGetData()
'************************************************************************
'*  関数名　　: function afGetData() 
'*  版数　　　: 001
'*  機能概要　: 表示データを取得
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/02/05 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim apstrSyokuzaiTbl()		'食材配列
Dim apstrUriageTbl()		'売上数量配列

	afGetData = false
	
	if agstrPhase = "9" then
	'ワークテーブルにデータが存在するか確認
		xStr = "SELECT 食材CD "
		xStr = xStr & "FROM WH_ﾒﾆｭｰ別発注入力更新2 "
		xStr = xStr & "WHERE SESSIONID = '" & agstrWkID & "' AND 作成日時 = '" & agstrWkTime & "' "
		xStr = xStr & "AND 納品日 = '" & agstrUriageDay & "' "
		select case cfGetSearchData(xStr,xTemp,True)
		case SQL_SUCCESS
			agflgUseWkData = true
			afGetData = true
			exit function
		case SQL_DATA_NONE
		'表示データ存在なし
			agflgUseWkData = false
		case SQL_NG
		'エラー
			agintError = 99
			exit function
		end select
	else
		agflgUseWkData = false
	end if
	
	'食材データの取得
	xStr = "EXECUTE PH_ﾒﾆｭｰ別発注入力食材訂正 "
    xStr = xStr & "'" & aglngKigyoCd & "',"				'企業CD
    xStr = xStr & "'" & aglngTenpoCd & "',"				'店舗CD
    xStr = xStr & "'" & agstrUriageDay & "'"			'納品日(売上日)
	select case cfMkArraySearchData(xStr,xTemp,apstrSyokuzaiTbl,True)
	case SQL_DATA_NONE
	'表示データ存在なし
		call asKekkaHTML(0)
		exit function
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	end select
		
	redim agstrHyojiTbl(10,ubound(apstrSyokuzaiTbl,2))
	for i=0 to ubound(apstrSyokuzaiTbl,2)
		agstrHyojiTbl(0,i) = apstrSyokuzaiTbl(0,i)				'食材CD
		agstrHyojiTbl(1,i) = apstrSyokuzaiTbl(1,i)				'食材名
		if Isnull(apstrSyokuzaiTbl(2,i)) then
			agstrHyojiTbl(2,i) = ""
		else
			agstrHyojiTbl(2,i) = apstrSyokuzaiTbl(2,i)			'規格
		end if
		agstrHyojiTbl(3,i) = apstrSyokuzaiTbl(3,i)				'訂正数
		agstrHyojiTbl(10,i) = apstrSyokuzaiTbl(11,i)			'計算数量
		agstrHyojiTbl(4,i) = apstrSyokuzaiTbl(4,i)				'単位名
		if apstrSyokuzaiTbl(5,i)="" or Isnull(apstrSyokuzaiTbl(5,i)) then
			agstrHyojiTbl(5,i) = apstrSyokuzaiTbl(6,i)				'単価
		else
			if cstr(apstrSyokuzaiTbl(5,i)) <= cstr(agstrUriageDay) then
				agstrHyojiTbl(5,i) = apstrSyokuzaiTbl(7,i)				'単価
			else
				agstrHyojiTbl(5,i) = apstrSyokuzaiTbl(6,i)				'単価
			end if
		end if
		agstrHyojiTbl(6,i) = cfRoundNumber(ccur(apstrSyokuzaiTbl(3,i)) * ccur(agstrHyojiTbl(5,i)),1)	'金額
		agstrHyojiTbl(7,i) = apstrSyokuzaiTbl(8,i)				'大分類CD
		agstrHyojiTbl(8,i) = apstrSyokuzaiTbl(9,i)				'中分類CD
		'M_店舗仕入先選択に仕入先が存在するかチェック
		xTemp = 0
		xStr = "SELECT 仕入先CD FROM M_店舗仕入先選択 "
		xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aglngTenpoCd & " "
		xStr = xStr & "AND 仕入先CD = " & apstrSyokuzaiTbl(10,i)
		select case cfGetSearchData(xStr,xTemp,True)
		case SQL_SUCCESS
			agstrHyojiTbl(9,i) = xTemp
		case SQL_DATA_NONE,SQL_NG
		'存在なし
			agstrHyojiTbl(9,i) = 0
		end select
	next
		
	afGetData = true
End function
%>

<%
function afSaveToWk()
'************************************************************************
'*  関数名　　: function afSaveToWk() 
'*  版数　　　: 001
'*  機能概要　: ワークテーブルにデータ保存
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/02/05 Ver 001 版数を001とする  by 志藤
'************************************************************************

	afSaveToWk = false
	
	'ワークテーブルのデータ削除
	if cfConnectDatabase = false then	'DB接続
		agintError = 99
		exit function
	end if
	
	on error resume next
	
	'トランザクション開始
	objConn.BeginTrans
	
	'ワークテーブルにデータ登録
	for i=0 to ubound(agstrHyojiTbl,2)
		'データ登録
		xStr = "INSERT INTO WH_ﾒﾆｭｰ別発注入力更新2(SESSIONID,作成日時,食材CD,食材名,規格,計算数量,訂正数,単位,"
		xStr = xStr & "単価,金額,大分類CD,中分類CD,納品日,仕入先CD) "
		xStr = xStr & "VALUES('"
		xStr = xStr & agstrWkID & "','" & agstrWkTime & "','" & agstrHyojiTbl(0,i) & "','" 
		xStr = xStr & agstrHyojiTbl(1,i) & "','" & agstrHyojiTbl(2,i) & "'," & agstrHyojiTbl(10,i) & "," 
		xStr = xStr & agstrHyojiTbl(3,i) & ",'" & agstrHyojiTbl(4,i) & "'," & agstrHyojiTbl(5,i) & "," 
		xStr = xStr & agstrHyojiTbl(6,i) & "," & agstrHyojiTbl(7,i) & "," & agstrHyojiTbl(8,i) & ",'" 
		xStr = xStr & agstrUriageDay & "'," & agstrHyojiTbl(9,i) & ")" 
		objConn.execute(xStr)
		'エラーチェック
		if err <> 0 then
			objConn.RollbackTrans
			call cfCloseDatabase	'DB接続解除
			agintError = 97
			exit function
		end if
	next
	objConn.CommitTrans
	call cfCloseDatabase		'DB接続解除
	
	afSaveToWk = true
End function
%>

<%
function afWkKoushin()
'************************************************************************
'*  関数名　　: function afWkKoushin() 
'*  版数　　　: 001
'*  機能概要　: ワークテーブルを更新
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/02/05 Ver 001 版数を001とする  by 志藤
'************************************************************************
dim apintKensu			'更新データ数
dim apstrHacchuRyo		'発注量

	afWkKoushin = false
	
	apintKensu = Request("hidKensu")		'更新データ数
	
	if cfConnectDatabase = false then	'DB接続
		agintError = 99
		exit function
	end if
	
	on error resume next
	
	'トランザクション開始
	objConn.BeginTrans
	for i=0 to cint(apintKensu) - 1	
		xStr = "UPDATE WH_ﾒﾆｭｰ別発注入力更新2 SET 訂正数 = " & Request("txtTeiseisu" & i) & ", "
		xStr = xStr & "金額 = " & Request("hidKingaku" & i) & " "
		xStr = xStr & "WHERE SESSIONID = '" & agstrWkID & "' AND 作成日時 = '" & agstrWkTime & "' "
		xStr = xStr & "AND 納品日 = '" & agstrUriageDay & "' "
		xStr = xStr & "AND 食材CD = '" & Request("hidSyokuzaiCd" & i) & "'"
		objConn.execute(xStr)
		'エラーチェック
		if err <> 0 then
			objConn.RollbackTrans
			call cfCloseDatabase	'DB接続解除
			agintError = 97
			exit function
		end if
	next
	objConn.CommitTrans
	call cfCloseDatabase		'DB接続解除
	
	afWkKoushin = true
End function
%>

<%
function afGetHyojiDataTbl()
'************************************************************************
'*  関数名　　: function afGetHyojiDataTbl() 
'*  版数　　　: 001
'*  機能概要　: ワークテーブルから表示データ取得
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/02/05 Ver 001 版数を001とする  by 志藤
'************************************************************************

	afGetHyojiDataTbl = false
	
	erase agstrHyojiTbl			'表示配列クリア
	'ワークテーブルからデータ取得
	xStr = "SELECT 食材CD,食材名,規格,計算数量,訂正数,単位,単価,金額,仕入先CD "
	xStr = xStr & "FROM WH_ﾒﾆｭｰ別発注入力更新2 "
	xStr = xStr & "WHERE SESSIONID = '" & agstrWkID & "' AND 作成日時 = '" & agstrWkTime & "' "
	xStr = xStr & "AND 納品日 = '" & agstrUriageDay & "' "
	xStr = xStr & "ORDER BY 大分類CD,中分類CD,食材CD"
	agstrHyojiResult = cfMkSearchTbl(xStr,agintPageHoukou,agintHyojiKensu,aglngRecNum,aglngRecCnt,agstrHyojiTbl,true)
	select case agstrHyojiResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'表示データ無し
		call asKekkaHTML(0)
		exit function
	case SQL_NG
	'エラー
		agintError = 97
		exit function
	end select
	
	afGetHyojiDataTbl = true
End function
%>

<%
function afMenuYosokuTeiseiKoushin()
'************************************************************************
'*  関数名　　: function afMenuYosokuTeiseiKoushin() 
'*  版数　　　: 001
'*  機能概要　: ﾒﾆｭｰ予測訂正Fのデータ更新
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/02/06 Ver 001 版数を001とする  by 志藤
'************************************************************************
dim apstrData()			'更新データ配列
dim apstrKoushinTime
dim spintRecCont

	afMenuYosokuTeiseiKoushin = false
	
	'ワークテーブルからデータを取得
	xStr = "SELECT 食材CD,訂正数,納品日 FROM WH_ﾒﾆｭｰ別発注入力更新2 "
	xStr = xStr & "WHERE SESSIONID = '" & agstrWkID & "' AND 作成日時 = '" & agstrWkTime & "' "
	select case cfMkArraySearchData(xStr,xTemp,apstrData,True)
	case SQL_DATA_NONE
	'ワークテーブルに更新するデータが存在しない
		call asKekkaHTML(3)
		exit function
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	end select
	
	if cfConnectDatabase = false then	'DB接続
		agintError = 99
		exit function
	end if
	
	on error resume next
	
	apstrKoushinTime = cfSetDatetime()
	'トランザクション開始
	objConn.BeginTrans
	
	for i=0 to ubound(apstrData,2)
		'更新
		xStr = "UPDATE H_ﾒﾆｭｰ予測訂正F SET 訂正数量 = " & apstrData(1,i) & ", 更新日付 = '" & apstrKoushinTime & "' "
		xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " "
		xStr = xStr & "AND 店舗CD = " & aglngTenpoCd & " AND 納品日 = '" & apstrData(2,i) & "' "
		xStr = xStr & "AND 企業食材CD = '" & apstrData(0,i) & "'"
		objConn.execute xStr,spintRecCont
		'エラーチェック
		if err <> 0 then
			call csInsLog(1,xStr,0,err.number,err.description,false)
			objConn.RollbackTrans
			call cfCloseDatabase	'DB接続解除
			call asKekkaHTML(1)
			exit function
		end if
		call csInsLog(1,xStr,spintRecCont,err.number,err.description,false)
	next
	'ワークテーブルの削除
	xStr = "DELETE FROM WH_ﾒﾆｭｰ別発注入力更新2 "
	xStr = xStr & "WHERE (SESSIONID = '" & agstrWkID & "') AND (作成日時 = '" & agstrWkTime & "') "
	objConn.execute(xStr)
	if err <> 0 then
		objConn.RollbackTrans
		call cfCloseDatabase	'DB接続解除
		call asKekkaHTML(1)
		exit function
	end if
	objConn.CommitTrans
	call cfCloseDatabase	'DB接続解除

	afMenuYosokuTeiseiKoushin = true
End function
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: 表示配列のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/06 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
<script Language="JavaScript">
<!--
//検索実行後のコマンド画面の変更処理(検索データ有り)
function CommandRedrawKoushinOK()
{
	parent.fraCommand.location.href="command_s.asp?hidCommandPhase=1";
}
//検索実行後のコマンド画面の変更処理(検索データ無し)
function CommandRedrawNone()
{
	parent.fraCommand.location.href="command_s.asp";
}
//データ修正済みフラグON
function KakuninOn()
{
	parent.fraTitle.KakuninFlg = true;
}
history.forward();	//ブラウザの戻るボタンを無効化
-->
</script>
</head>
<body OnLoad=CommandRedrawKoushinOK();window.focus();document.frmKoushin.txtTeiseisu0.focus();>
<TABLE WIDTH=100% HEIGHT=100% ALIGN=center BORDER=0 CELLSPACING=0 CELLPADDING=0><TR><TD NOWRAP align=center valign=top>
<form action="meisai_s.asp" method="post" name="frmKoushin" target="fraMeisai"><!--データ更新フォーム-->
<%
	'改ページボタン表示判別
	select case agstrHyojiResult
	case BUTTON_NONE
	'ボタン無し
		%>
		<input type="hidden" name="hidPageHoukou" value="0">
		<table align="center" border="0" cellPadding="0" cellSpacing="1" width="500px"><tr>
		<td width="100px">　</td>
		<td NOWRAP align="center">
			<table align="center" border="1" cellPadding="0" cellSpacing="0" width="300px"><tr>
			<td NOWRAP bgcolor="<% = ORDER_TABLE_TITLE %>" height="21px" align="center">
			<font color="white">件数：</font>
			<font color="white"><strong><% = aglngRecCnt %></strong></font>
			<font color="white">
			件（<% = clng(aglngRecNum)/clng(agintHyojiKensu)+1%> / <% = (clng(aglngRecCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu) %>ページ）
			</font></td></tr></table>
		</td>	
		<td width="100px">　</td></tr>
		</table>
		<%
	case BUTTON_NEXT
	'次へボタン
		%>
		<input type="hidden" name="hidPageHoukou" value="1">
		<!-- ボタン表示(前へボタン使用不可) -->
		<table align="center" border="0" cellPadding="0" cellSpacing="1" width="500px"><tr>
		<td width="100px">　</td>
		<td NOWRAP align="center">
			<table align="center" border="1" cellPadding="0" cellSpacing="0" width="300px"><tr>
			<td NOWRAP bgcolor="<% = ORDER_TABLE_TITLE %>" height="21px" align="center">
			<font color="white">件数：</font>
			<font color="white"><strong><% = aglngRecCnt %></strong></font>
			<font color="white">
			件（<% = clng(aglngRecNum)/clng(agintHyojiKensu)+1%> / <% = (clng(aglngRecCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu) %>ページ）
			</font></td></tr></table>
		</td>	
		<td width="100px" align="center"><input type="button" value="次のデータ" name="txt" style="HEIGHT: 23px; WIDTH: 80px" 
			onclick="if(ChkKoushin()){frmKoushin.submit();}" ></td></tr>
		</table>
		<%
	case BUTTON_BACK
	'前へボタン
		%>
		<input type="hidden" name="hidPageHoukou" value="2">
		<!-- ボタン表示(次へボタン使用不可) -->
		<table align="center" border="0" cellPadding="0" cellSpacing="1" width="500px"><tr>
		<td width="100px" align="center"><input type="button" value="前のデータ" name="txt" style="HEIGHT: 23px; WIDTH: 80px" 
			onclick="if(ChkKoushin()){frmKoushin.submit();}"></td>
		<td NOWRAP align="center">
			<table align="center" border="1" cellPadding="0" cellSpacing="0" width="300px"><tr>
			<td NOWRAP bgcolor="<% = ORDER_TABLE_TITLE %>" height="21px" align="center">
			<font color="white">件数：</font>
			<font color="white"><strong><% = aglngRecCnt %></strong></font>
			<font color="white">
			件（<% = clng(aglngRecNum)/clng(agintHyojiKensu)+1%> / <% = (clng(aglngRecCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu) %>ページ）
			</font></td></tr></table>
		</td>	
		<td width="100px">　</td></tr>
		</table>
		<%
	case BUTTON_BOTH
	'両ボタン
		%>
		<input type="hidden" name="hidPageHoukou">
		<!-- ボタン表示(ボタン全使用可) -->
		<table align="center" border="0" cellPadding="0" cellSpacing="1" width="500px"><tr>
		<td width="100px" align="center"><input type="button" value="前のデータ" name="txt" style="HEIGHT: 23px; WIDTH: 80px" 
			onclick="if(ChkKoushin()){frmKoushin.hidPageHoukou.value=2;
			frmKoushin.submit();}"></td>
		<td NOWRAP align="center">
			<table align="center" border="1" cellPadding="0" cellSpacing="0" width="300px"><tr>
			<td NOWRAP bgcolor="<% = ORDER_TABLE_TITLE %>" height="21px" align="center">
			<font color="white">件数：</font>
			<font color="white"><strong><% = aglngRecCnt %></strong></font>
			<font color="white">
			件（<% = clng(aglngRecNum)/clng(agintHyojiKensu)+1%> / <% = (clng(aglngRecCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu) %>ページ）
			</font></td></tr></table>
		</td>	
		<td width="100px" align="center"><input type="button" value="次のデータ" name="txt" style="HEIGHT: 23px; WIDTH: 80px" 
			onclick="if(ChkKoushin()){frmKoushin.hidPageHoukou.value=1;
			frmKoushin.submit();}"></td></tr>
		</table>
		<%
	end select
%>
<table BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" 
bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
<tr>
<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="100px" height="20px" nowrap align=left>
	<font color="white">食材ｺｰﾄﾞ</font></td>
<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="210px" height="20px" nowrap align=left>
	<font color="white">食材名</font></td>
<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="90px" height="20px" nowrap align=left>
	<font color="white">規格</font></td>
<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="65px" height="20px" nowrap align=center>
	<font color="white">計算数量</font></td>
<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="88px" height="20px" nowrap align=center>
	<font color="white">訂正数</font></td>
<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="40px" height="20px" nowrap align=left>
	<font color="white">単位</font></td>
<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="60px" height="20px" nowrap align=center>
	<font color="white">単価</font></td>
<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="70px" height="20px" nowrap align=center>
	<font color="white">金額</font></td>
</tr>
<%
'結果データ表示
	for i=0 to ubound(agstrHyojiTbl,2)
		if cstr(agstrHyojiTbl(8,i)) = "0" then
		'M_店舗仕入先選択で指定していない仕入先の食材データ%>
		<tr><td bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" NOWRAP align=right>
			<% = cfSetSpace(agstrHyojiTbl(0,i)) %></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" NOWRAP>
			<% = cfSetSpace(agstrHyojiTbl(1,i)) %></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" NOWRAP>
			<% = cfSetSpace(agstrHyojiTbl(2,i)) %></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" NOWRAP align=right>
			<% = cfSetSpace(agstrHyojiTbl(3,i)) %></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" NOWRAP align=right>
		<INPUT type="text" name="txtTeiseisu<% = i %>" value="<% = agstrHyojiTbl(4,i) %>"
		style="HEIGHT: 18px; WIDTH: 85px" maxlength=11 style="text-align:right" onkeydown="KakuninOn();" 
		onFocus="document.frmKoushin.txtTeiseisu<% = i %>.focus();"
		onblur="document.frmKoushin.hidKingaku<%=i%>.value = KingakuKeisan(<%=agstrHyojiTbl(6,i)%>,txtTeiseisu<% = i %>,divKingaku<%=i%>);"></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" NOWRAP>
			<% = cfSetSpace(agstrHyojiTbl(5,i)) %></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" NOWRAP align=right>
			<% = cfSetSpace(agstrHyojiTbl(6,i)) %></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" NOWRAP align=right>
		<div id=divKingaku<%=i%>><% = cfSetSpace(agstrHyojiTbl(7,i)) %></div></td></tr>
		<%else%>
		<tr><td bgcolor="<% = ORDER_TABLE_FIELD %>" height="12px" NOWRAP align=right>
			<% = cfSetSpace(agstrHyojiTbl(0,i)) %></td>
		<td bgcolor="<% = ORDER_TABLE_FIELD %>" height="12px" NOWRAP>
			<% = cfSetSpace(agstrHyojiTbl(1,i)) %></td>
		<td bgcolor="<% = ORDER_TABLE_FIELD %>" height="12px" NOWRAP>
			<% = cfSetSpace(agstrHyojiTbl(2,i)) %></td>
		<td bgcolor="<% = ORDER_TABLE_FIELD %>" height="12px" NOWRAP align=right>
			<% = cfSetSpace(agstrHyojiTbl(3,i)) %></td>
		<td bgcolor="<% = ORDER_TABLE_FIELD %>" height="12px" NOWRAP align=right>
		<INPUT type="text" name="txtTeiseisu<% = i %>" value="<% = agstrHyojiTbl(4,i) %>"
		style="HEIGHT: 18px; WIDTH: 85px" maxlength=11 style="text-align:right" onkeydown="KakuninOn();" 
		onFocus="document.frmKoushin.txtTeiseisu<% = i %>.focus();"
		onblur="document.frmKoushin.hidKingaku<%=i%>.value = KingakuKeisan(<%=agstrHyojiTbl(6,i)%>,txtTeiseisu<% = i %>,divKingaku<%=i%>);"></td>
		<td bgcolor="<% = ORDER_TABLE_FIELD %>" height="12px" NOWRAP>
			<% = cfSetSpace(agstrHyojiTbl(5,i)) %></td>
		<td bgcolor="<% = ORDER_TABLE_FIELD %>" height="12px" NOWRAP align=right>
			<% = cfSetSpace(agstrHyojiTbl(6,i)) %></td>
		<td bgcolor="<% = ORDER_TABLE_FIELD %>" height="12px" NOWRAP align=right>
		<div id=divKingaku<%=i%>><% = cfSetSpace(agstrHyojiTbl(7,i)) %></div></td></tr>
		<%end if
	next
	%>
</table>
<%
'******* hiddenで持っていくデータ ****************************************************************
'フェイズ,件数,企業CD,店舗CD,発注日,売上日,レコードナンバー,
'各行の食材CD,各行の訂正数
'*************************************************************************************************
%>
<input type="hidden" name="hidPhase" value="1">
<input type="hidden" name="hidKensu" value="<% = i %>">
<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
<input type="hidden" name="hidTenpoCd" value="<% = aglngTenpoCd %>">
<input type="hidden" name="hidHacchuDay" value="<% = agstrHacchuDay %>">
<input type="hidden" name="hidUriageDay" value="<% = agstrUriageDay %>">
<input type="hidden" name="hidRecNum" value="<% = aglngRecNum %>">
<input type="hidden" name="hidWkTime" value="<% = agstrWkTime %>">
<%for i=0 to ubound(agstrHyojiTbl,2)%>
<input type="hidden" name="hidSyokuzaiCd<% = i %>" value="<% = agstrHyojiTbl(0,i) %>">
<input type="hidden" name="hidKingaku<% = i %>" value="<% = agstrHyojiTbl(7,i) %>">
<%next%>
</form>
</TD></TR></TABLE>
</body>
<script Language="JavaScript">
<!--
//更新前チェック
function ChkKoushin()
{
	var idx;
	for (idx=0; idx<document.frmKoushin.elements.length; idx++){
		if (document.frmKoushin.elements[idx].value==""){
				document.frmKoushin.elements[idx].value = 0;
			}
		if (document.frmKoushin.elements[idx].type=="text"){
			<% csIsNumeric2 "document.frmKoushin.elements[idx]","7","3" %>
		}
	}
	return true;
}
//金額計算
function KingakuKeisan(xTanka,xHacchuRyo,xDiv)
{
	var xValue=xHacchuRyo.value;
	var xFugou;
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
	<%'先頭が"."なら0を先頭に加える%>
	if (xValue.charAt(0)=="."){
		xValue = "0" + xValue;
	}
	
	for (i=0; i<xValue.length; i++){
		if ("0123456789.".indexOf(xValue.charAt(i),0) < 0){
			xDiv.innerText = "0";
			return ("0");
		}
		if (xValue.charAt(i)=="."){
			xDotChk = xDotChk + 1;
		}
		if (xDotChk==2){
			xDiv.innerText = "0";
			return ("0");
		}
	}
	if (xFugou=="-"){
		xValue = xFugou + xValue;
	}else{
		xValue = xValue;
	}
	
	if (xTanka==""){
		xDiv.innerText = "0";
		return;}
	xFugou = csRoundNumber(xTanka * xValue,1,1)
	xDiv.innerText = xFugou;
	return(xFugou);
}
-->
</script>
<% call csRoundNumber %>
</html>
<%	
End sub
%>

<%
Sub asKekkaHTML(apintErr)
'************************************************************************
'*  関数名　　: Sub asKekkaHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: apintErr HTML選択コード
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/06 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
<script Language="JavaScript">
<!--
//検索実行後のコマンド画面の変更処理(検索データ無し)
function CommandRedrawNone()
{
	parent.fraCommand.location.href="command_s.asp?hidCommandPhase=2";
}
//データ修正済みフラグON
function KakuninOn()
{
	parent.fraTitle.KakuninFlg = true;
}
//更新前チェック(ダミー)
function ChkKoushin()
{
	return true;
}
history.forward();	//ブラウザの戻るボタンを無効化
-->
</script>
</head>
<%
select case apintErr 
case 1
'更新失敗
%>
	<body OnLoad=CommandRedrawNone();>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<center>
	<font color="red" ><strong>更新に失敗しました<br></strong></font>
	</center>
	</td></tr></table>
<%
case 2
'更新正常終了
%>
	<body OnLoad=CommandRedrawNone();>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<center>
	<font color="red" ><strong>更新が終了しました<br></strong></font>
	</center>
	</td></tr></table>
<%
case 3
'更新データなし
%>
	<body OnLoad=CommandRedrawNone();>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<center>
	<font color="red" ><strong>更新データがありませんでした<br></strong></font>
	</center>
	</td></tr></table>
<%
case 4
'他の日付で検索
%>
	<body OnLoad="parent.fraKensaku.frmKensaku.submit();">
<%
case 0
'表示データ無し
%>
	<body OnLoad=CommandRedrawNone();>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<center>
	<font color="red" ><strong>検索データはありませんでした<br></strong></font>
	</center>
	</td></tr></table>
<%
end select
%>
	</body>
	</html>
<%
End Sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/06 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error_s.asp?errorCd=<% = agintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>

<%
function cfRoundNumber(apcurNumber,apintKeta)
'************************************************************************
'*  関数名　　: function cfRoundNumber()
'*  版数　　　: 001
'*  機能概要　: 四捨五入をする
'*  引数　　　: apcurNumber(in) 変換対象数値
'*  　　　　　: apintKeta(in) 変換桁数	 1:1の桁　	2:10の桁		3:100の桁		
'*  戻り値　　: 変換後文字列
'*  備考　　　:
'*  更新履歴　: 2001/04/26 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim aplngRate		'桁数
Dim apResult		'変換後数値

	'桁判定
	select case cint(apintKeta)
	case 2		'10の桁
		aplngRate = 10
	case 3		'100の桁
		aplngRate = 100
	case else	'1の桁
		aplngRate = 1
	end select
	apResult = Round(ccur(apcurNumber) * 10)
	apResult = (ccur(apResult) / 10) / ccur(aplngRate)
	
	'数値丸め	
	apResult = Round(ccur(apResult))
	'数値設定
	cfRoundNumber = ccur(apResult) * ccur(aplngRate)
end function
%>
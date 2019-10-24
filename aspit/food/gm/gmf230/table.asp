<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 表画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/03/09 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<%
Dim agintError				'エラーCD
Dim agstrHKigyoCd			'引継ぎ企業CD
Dim agstrSyokuzaiCd			'引継ぎ食材CD
Dim agstrHyojiTbl()			'表示用配列
Dim xTemp					'Temp変数
Dim i						'カウンタ
Dim j						'カウンタ
Dim k						'カウンタ
Dim agintHyojiKensu			'1ページの最大表示件数
Dim agstrHyojiResult		'改ページ判断フラグ
Dim aglngRecNum				'ページのレコードナンバー
Dim aglngRecCnt				'検索結果データ総数

'メイン
call asMain
%>

<%	
Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	agstrHKigyoCd = Request("hidKigyoCd")				'引継ぎ企業CD
	agstrSyokuzaiCd = Request("hidSyokuzaiCd")			'引継ぎ食材CD
	agintError = 0										'エラーコード(初期化)
	agintHyojiKensu = Request("hidHyojiKensu")			'1ページの最大表示件数
	aglngRecNum = Request("hidRecNum")					'ページのレコードナンバー
		
	select case Request("hidPhase")
	case "1"
	'データ更新
		'データ更新
		if afDataKoushin = false then 
			if agintError <> 0 then
				'エラー
				call asErrorHTML
				exit sub
			end if
			exit sub
		end if
		call asKoushinHTML(2,"")
		exit sub
	case "2"
	'データ更新後改ページ
		'データ更新
		if afDataKoushin = false then 
			if agintError <> 0 then
				'エラー
				call asErrorHTML
				exit sub
			end if
			exit sub
		end if
	case else
	'検索初回時
		
	end select
	'表示データ取得
	if afGetData = false then 
		if agintError <> 0 then
			'エラー
			call asErrorHTML
			exit sub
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
'*  更新履歴　: 2001/03/09 Ver 001 版数を001とする  by 志藤
'************************************************************************

	afGetData = false

	xStr = "SELECT M_地区.地区名称, M_企業仕入先.仕入先略称, M_業者企業食材.業者食材CD, M_業者企業食材.本部旧売価, "
	xStr = xStr & "M_業者企業食材.店舗旧売価, M_業者企業食材.新単価開始日, M_業者企業食材.本部新売価, "
	xStr = xStr & "M_業者企業食材.店舗新売価, M_企業仕入先_1.仕入先略称, M_業者企業食材_1.業者食材CD AS 新業者食材CD, M_業者企業食材_1.本部旧売価, "
	xStr = xStr & "M_業者企業食材_1.店舗旧売価, M_業者企業食材_1.新単価開始日, M_業者企業食材_1.本部新売価, "
	xStr = xStr & "M_業者企業食材_1.店舗新売価, M_食材地区単価.新仕入先開始日, M_食材地区単価.地区CD, "
	xStr = xStr & "M_業者企業食材.業者CD, M_業者企業食材_1.業者CD AS 新業者CD,"
	xStr = xStr & "M_業者企業食材.業者食材名称, M_業者企業食材_1.業者食材名称 "
	xStr = xStr & "FROM ((((M_食材地区単価 INNER JOIN M_地区 ON (M_食材地区単価.企業CD = M_地区.企業CD) AND "
	xStr = xStr & "(M_食材地区単価.地区CD = M_地区.地区CD)) INNER JOIN M_業者企業食材 ON (M_食材地区単価.旧食材ID = M_業者企業食材.食材ID) "
	xStr = xStr & "AND (M_食材地区単価.企業CD = M_業者企業食材.企業CD)) "
	xStr = xStr & "INNER JOIN M_企業仕入先 ON (M_業者企業食材.業者CD = M_企業仕入先.仕入先CD) AND "
	xStr = xStr & "(M_業者企業食材.企業CD = M_企業仕入先.企業CD)) LEFT JOIN M_業者企業食材 AS M_業者企業食材_1 ON "
	xStr = xStr & "(M_食材地区単価.新食材ID = M_業者企業食材_1.食材ID) "
	xStr = xStr & "AND (M_食材地区単価.企業CD = M_業者企業食材_1.企業CD)) LEFT JOIN M_企業仕入先 AS M_企業仕入先_1 ON "
	xStr = xStr & "(M_業者企業食材_1.業者CD = M_企業仕入先_1.仕入先CD) AND (M_業者企業食材_1.企業CD = M_企業仕入先_1.企業CD) "
	xStr = xStr & "WHERE M_食材地区単価.企業CD = " & agstrHKigyoCd & " AND M_食材地区単価.企業食材CD = '" & agstrSyokuzaiCd & "' "
	xStr = xStr & "ORDER BY M_食材地区単価.地区CD"
	agstrHyojiResult = cfMkSearchTbl(xStr,Request("hidPageHoukou"),agintHyojiKensu,aglngRecNum,aglngRecCnt,agstrHyojiTbl,true)
	select case agstrHyojiResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'検索データ無し
		'テーブルのタイトルだけ表示する
	case SQL_NG
	'エラー
		agintError = 97
		exit function
	end select

	afGetData = true
End function
%>

<%
function afDataKoushin()
'************************************************************************
'*  関数名　　: function afDataKoushin() 
'*  版数　　　: 001
'*  機能概要　: データ更新
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/03/13 Ver 001 版数を001とする  by 志藤
'*  　　　　　: 2001/04/20 Ver 002 更新後、ﾛｸﾞをはくように変更  by 林田
'************************************************************************
dim apintKensu			'更新データ数
dim apstrKoushinTime	'更新時間
dim aplngRecCnt			'更新件数
dim apstrSyokuzaiID			'食材ID
dim apstrSyokuzaiID_New		'新食材ID

	afDataKoushin = false
	
	'データ登録＆更新
	if cfConnectDatabase = false then	'DB接続
		agintError = 99
		exit function
	end if
	
	on error resume next
	
	'トランザクション開始
	objConn.BeginTrans
	
	'更新時間取得
	apstrKoushinTime = cfSetDatetime()
	'更新分
	apintKensu = Request("hidKensu")
	if cstr(apintKensu) <> "" then
		for i=0 to cint(apintKensu) - 1		
			apstrSyokuzaiID = ""
			apstrSyokuzaiID_New = ""
			select case Request("hidKoushin" & i)
			case "0"
			'更新
				if Request("hidShiireCd_New" & i) = "0" or Request("hidShiireCd_New" & i) = "" then
				'新仕入先CD登録なし
					'---- 食材IDを取得する 2001/05/09 by Shido.
					apstrSyokuzaiID = afGetSyokuzaiID(Request("hidShiireCd" & i),Request("hidGSyokuzaiCd" & i),agstrHKigyoCd)
					if apstrSyokuzaiID = "" then
					'エラー
						objConn.RollbackTrans
						'ｴﾗｰﾛｸﾞ
						Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
						call cfCloseDatabase	'DB接続解除
						call asKoushinHTML(1,"")
						exit function
					end if
					if afGyosyaSyokuzaiKoushin(apstrSyokuzaiID,apstrKoushinTime)=false then
						objConn.RollbackTrans
						'ｴﾗｰﾛｸﾞ
						Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
						call cfCloseDatabase	'DB接続解除
						call asKoushinHTML(1,"")
						exit function
					end if
					xStr = "UPDATE M_食材地区単価 SET 地区CD = " & Request("hidChikuCd" & i) & ","
					xStr = xStr & "新仕入先開始日 = '9999/99/99',"
					xStr = xStr & "旧食材ID = " & apstrSyokuzaiID & ","
					xStr = xStr & "新食材ID = NULL,ﾕｰｻﾞID = '" & Session("LogonID") & "',"
					xStr = xStr & "更新日付 = '" & apstrKoushinTime & "' "
					xStr = xStr & "WHERE 企業CD = " & agstrHKigyoCd & " AND 企業食材CD = '" & agstrSyokuzaiCd & "' "
					xStr = xStr & "AND 地区CD = " & Request("hidChikuCd" & i)
				else
					'---- 食材IDを取得する 2001/05/09 by Shido.
					apstrSyokuzaiID = afGetSyokuzaiID(Request("hidShiireCd" & i),Request("hidGSyokuzaiCd" & i),agstrHKigyoCd)
					apstrSyokuzaiID_New = afGetSyokuzaiID(Request("hidShiireCd_New" & i),Request("hidGSyokuzaiCd_New" & i),agstrHKigyoCd)
					if apstrSyokuzaiID = "" or apstrSyokuzaiID_New = "" then
					'エラー
						objConn.RollbackTrans
						'ｴﾗｰﾛｸﾞ
						Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
						call cfCloseDatabase	'DB接続解除
						call asKoushinHTML(1,"")
						exit function
					end if
					if afGyosyaSyokuzaiKoushin(apstrSyokuzaiID,apstrKoushinTime)=false or afGyosyaSyokuzaiKoushin(apstrSyokuzaiID_New,apstrKoushinTime)=false then
						objConn.RollbackTrans
						'ｴﾗｰﾛｸﾞ
						Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
						call cfCloseDatabase	'DB接続解除
						call asKoushinHTML(1,"")
						exit function
					end if
					xStr = "UPDATE M_食材地区単価 SET 地区CD = " & Request("hidChikuCd" & i) & ","
					xStr = xStr & "新仕入先開始日 = '" & Request("hidKaishibi" & i) & "',"
					xStr = xStr & "旧食材ID = " & apstrSyokuzaiID & ","
					xStr = xStr & "新食材ID = " & apstrSyokuzaiID_New  & ",ﾕｰｻﾞID = '" & Session("LogonID") & "',"
					xStr = xStr & "更新日付 = '" & apstrKoushinTime & "' "
					xStr = xStr & "WHERE 企業CD = " & agstrHKigyoCd & " AND 企業食材CD = '" & agstrSyokuzaiCd & "' "
					xStr = xStr & "AND 地区CD = " & Request("hidChikuCd" & i)
				end if
			case "2"
			'削除
				xStr = "DELETE FROM M_食材地区単価 WHERE 企業CD = " & agstrHKigyoCd & " AND 企業食材CD = '" & agstrSyokuzaiCd & "' "
				xStr = xStr & "AND 地区CD = " & Request("hidChikuCd" & i)
			end select
			'************* 変更 -S- Hayashida **************
			objConn.execute xStr,aplngRecCnt
			'エラーチェック
			if err <> 0 then
				objConn.RollbackTrans
				'ｴﾗｰﾛｸﾞ
				Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				call cfCloseDatabase	'DB接続解除
				call asKoushinHTML(1,"")
				exit function
			else
				'ｴﾗｰﾛｸﾞ
				Call csInsLog(0,xStr,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			end if
			'************* 変更 -E- Hayashida **************
		next
	end if
	'新規登録分
	apintKensu = Request("hidTourokuKensu")
	if cstr(apintKensu) <> "-1" or cstr(apintKensu) <> "" then
		for i=100 to (apintKensu+1)*100 step 100
			select case Request("hidKoushin" & i)
			case "1"
			'登録
				'M_食材地区単価をチェック(他ユーザからの同時期登録確認)
				xStr = "SELECT 企業CD FROM M_食材地区単価 "
				xStr = xStr & "WHERE 企業CD = " & agstrHKigyoCd & " AND 企業食材CD = '" & agstrSyokuzaiCd & "' "
				xStr = xStr & "AND 地区CD = " & Request("hidChikuCd" & i)
				select case cfGetSearchData(xStr,xTemp,false)
				case SQL_SUCCESS
					objConn.RollbackTrans
					'************* 変更 -S- Hayashida **************
					'ｴﾗｰﾛｸﾞ
					Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
					'************* 変更 -E- Hayashida **************
					call cfCloseDatabase	'DB接続解除
					call asKoushinHTML(3,"")
					exit function
				case SQL_NG
				'エラー
					objConn.RollbackTrans
					'************* 変更 -S- Hayashida **************
					'ｴﾗｰﾛｸﾞ
					Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
					'************* 変更 -E- Hayashida **************
					call cfCloseDatabase	'DB接続解除
					agintError = 99
					exit function
				end select
				if Request("hidShiireCd_New" & i) = "0" or Request("hidShiireCd_New" & i) = "" then
				'新仕入先CD登録なし
					'---- 食材IDを取得する 2001/05/09 by Shido.
					apstrSyokuzaiID = afGetSyokuzaiID(Request("hidShiireCd" & i),Request("hidGSyokuzaiCd" & i),agstrHKigyoCd)
					if apstrSyokuzaiID = "" then
					'エラー
						objConn.RollbackTrans
						'ｴﾗｰﾛｸﾞ
						Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
						call cfCloseDatabase	'DB接続解除
						call asKoushinHTML(1,"")
						exit function
					end if
					if afGyosyaSyokuzaiKoushin(apstrSyokuzaiID,apstrKoushinTime)=false then
						objConn.RollbackTrans
						'ｴﾗｰﾛｸﾞ
						Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
						call cfCloseDatabase	'DB接続解除
						call asKoushinHTML(1,"")
						exit function
					end if
					xStr = "INSERT INTO M_食材地区単価(企業CD,企業食材CD,地区CD,新仕入先開始日,旧食材ID,"
					xStr = xStr & "新食材ID,ﾕｰｻﾞID,更新日付) VALUES(" & agstrHKigyoCd & ",'" & agstrSyokuzaiCd & "'," & Request("hidChikuCd" & i) & ",'"
					xStr = xStr & "9999/99/99'," & apstrSyokuzaiID & ","
					xStr = xStr & "NULL,'" & Session("LogonID") & "','"
					xStr = xStr & apstrKoushinTime & "')"
				else
					'---- 食材IDを取得する 2001/05/09 by Shido.
					apstrSyokuzaiID = afGetSyokuzaiID(Request("hidShiireCd" & i),Request("hidGSyokuzaiCd" & i),agstrHKigyoCd)
					apstrSyokuzaiID_New = afGetSyokuzaiID(Request("hidShiireCd_New" & i),Request("hidGSyokuzaiCd_New" & i),agstrHKigyoCd)
					if apstrSyokuzaiID = "" or apstrSyokuzaiID_New = "" then
					'エラー
						objConn.RollbackTrans
						'ｴﾗｰﾛｸﾞ
						Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
						call cfCloseDatabase	'DB接続解除
						call asKoushinHTML(1,"")
						exit function
					end if
					if afGyosyaSyokuzaiKoushin(apstrSyokuzaiID,apstrKoushinTime)=false or afGyosyaSyokuzaiKoushin(apstrSyokuzaiID_New,apstrKoushinTime)=false then
						objConn.RollbackTrans
						'ｴﾗｰﾛｸﾞ
						Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
						call cfCloseDatabase	'DB接続解除
						call asKoushinHTML(1,"")
						exit function
					end if
					xStr = "INSERT INTO M_食材地区単価(企業CD,企業食材CD,地区CD,新仕入先開始日,旧食材ID,"
					xStr = xStr & "新食材ID,ﾕｰｻﾞID,更新日付) VALUES(" & agstrHKigyoCd & ",'" & agstrSyokuzaiCd & "'," & Request("hidChikuCd" & i) & ",'"
					xStr = xStr & Request("hidKaishibi" & i) & "'," & apstrSyokuzaiID & ","
					xStr = xStr & apstrSyokuzaiID_New & ",'" & Session("LogonID") & "','"
					xStr = xStr & apstrKoushinTime & "')"
				end if
				'************* 変更 -S- Hayashida **************
					aplngRecCnt = 0
					objConn.execute xStr,aplngRecCnt
				'************* 変更 -E- Hayashida **************
			case "2"
			'削除
			end select
			'エラーチェック
			if err <> 0 then
				objConn.RollbackTrans
				'ｴﾗｰﾛｸﾞ
				Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				call cfCloseDatabase	'DB接続解除
				call asKoushinHTML(1,"")
				exit function
			else
				'ｴﾗｰﾛｸﾞ
				Call csInsLog(0,xStr,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			end if
		next
	end if
	objConn.CommitTrans
	call cfCloseDatabase	'DB接続解除

	afDataKoushin = true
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
'*  更新履歴　: 2001/03/09 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<script Language="JavaScript">
<!--
//検索実行後のコマンド画面の変更処理(検索データ有り)
function CommandRedrawKoushinOK()
{
	parent.fraCommand.location.href="command.asp?hidCommandPhase=1";
	parent.fraUpdate.location.href="update.asp?hidKigyoCd=<%=agstrHKigyoCd%>&hidSyokuzaiCd=<%=agstrSyokuzaiCd%>"
}
//検索実行後のコマンド画面の変更処理(検索データ無し)
function CommandRedrawNone()
{
	parent.fraCommand.location.href="command.asp";
	parent.fraUpdate.location.href="update.asp?hidKigyoCd=<%=agstrHKigyoCd%>&hidSyokuzaiCd=<%=agstrSyokuzaiCd%>"
}
//修正
function DataSyusei(xNo,xChikuCd,xShiireCd,xSyokuzaiCd,xSyokuzaiNm,xNewShiireCd,xNewSyokuzaiCd,xNewSyokuzaiNm,xDate,xBtnFlg)
{
	parent.fraUpdate.location.href="update.asp?hidNo=" + xNo + "&hidKigyoCd=<% = agstrHKigyoCd %>&hidSyokuzaiCd=<% = agstrSyokuzaiCd %>&hidPhase=1&hidChikuCd=" + xChikuCd + "&hidKShiireCd=" + xShiireCd + "&hidKSyokuzaiCd=" + xSyokuzaiCd + "&hidKSyokuzaiNm=" + xSyokuzaiNm + "&hidNShiireCd=" + xNewShiireCd + "&hidNSyokuzaiCd=" + xNewSyokuzaiCd + "&hidNSyokuzaiNm=" + xNewSyokuzaiNm + "&hidDate=" + xDate + "&hidBtnFlg=" + xBtnFlg;
}
//移動前チェック
function ChkKoushin()
{	
	if (parent.fraTitle.KakuninFlg==true){
		if (confirm("編集されています。更新しますか？")==false){
			//更新なしで改ページ
			parent.fraTitle.KakuninFlg=false;
			return true;
		}
		frmKoushin.hidPhase.value = 2;
		parent.fraTitle.KakuninFlg=false
		return true;
	}
	return true;
}
-->
</script>
</head>
<%if agstrHyojiResult<>SQL_DATA_NONE and agstrHyojiResult<>SQL_DATA_DEL then%>
<body OnLoad="CommandRedrawKoushinOK();">
<%else%>
<body OnLoad="CommandRedrawNone();">
<%end if%>
<table WIDTH="100%" HEIGHT="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0"><tr><td NOWRAP align="center" valign="top">
<form action="table.asp" method="post" name="frmKoushin" target="fraTable"><!--データ更新フォーム-->
<%
	'改ページボタン表示判別
	select case agstrHyojiResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'テーブルのタイトルだけ表示
		%>
		<input type="hidden" name="hidPageHoukou" value="0">
		<table align="center" border="0" cellPadding="0" cellSpacing="1" width="500px"><tr>
		<td width="100px">　</td>
		<td NOWRAP align="center">
			<table align="center" border="1" cellPadding="0" cellSpacing="0" width="300px"><tr>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" height="21px" align="center">
			<font color="white">件数：</font>
			<font color="white"><strong>0</strong></font>
			<font color="white">
			件（1 / 1ページ）
			</font></td></tr></table>
		</td>	
		<td width="100px">　</td></tr>
		</table>
		<%
	case BUTTON_NONE
	'ボタン無し
		%>
		<input type="hidden" name="hidPageHoukou" value="0">
		<table align="center" border="0" cellPadding="0" cellSpacing="1" width="500px"><tr>
		<td width="100px">　</td>
		<td NOWRAP align="center">
			<table align="center" border="1" cellPadding="0" cellSpacing="0" width="300px"><tr>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" height="21px" align="center">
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
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" height="21px" align="center">
			<font color="white">件数：</font>
			<font color="white"><strong><% = aglngRecCnt %></strong></font>
			<font color="white">
			件（<% = clng(aglngRecNum)/clng(agintHyojiKensu)+1%> / <% = (clng(aglngRecCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu) %>ページ）
			</font></td></tr></table>
		</td>	
		<td width="100px" align="center"><input type="button" value="次のデータ" name="txt" style="HEIGHT: 23px; WIDTH: 80px" onclick="if(ChkKoushin()){frmKoushin.submit();}"></td></tr>
		</table>
		<%
	case BUTTON_BACK
	'前へボタン
		%>
		<input type="hidden" name="hidPageHoukou" value="2">
		<!-- ボタン表示(次へボタン使用不可) -->
		<table align="center" border="0" cellPadding="0" cellSpacing="1" width="500px"><tr>
		<td width="100px" align="center"><input type="button" value="前のデータ" name="txt" style="HEIGHT: 23px; WIDTH: 80px" onclick="if(ChkKoushin()){frmKoushin.submit();}"></td>
		<td NOWRAP align="center">
			<table align="center" border="1" cellPadding="0" cellSpacing="0" width="300px"><tr>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" height="21px" align="center">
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
		<td width="100px" align="center"><input type="button" value="前のデータ" name="txt" style="HEIGHT: 23px; WIDTH: 80px" onclick="if(ChkKoushin()){frmKoushin.hidPageHoukou.value=2;
			frmKoushin.submit();}"></td>
		<td NOWRAP align="center">
			<table align="center" border="1" cellPadding="0" cellSpacing="0" width="300px"><tr>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" height="21px" align="center">
			<font color="white">件数：</font>
			<font color="white"><strong><% = aglngRecCnt %></strong></font>
			<font color="white">
			件（<% = clng(aglngRecNum)/clng(agintHyojiKensu)+1%> / <% = (clng(aglngRecCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu) %>ページ）
			</font></td></tr></table>
		</td>	
		<td width="100px" align="center"><input type="button" value="次のデータ" name="txt" style="HEIGHT: 23px; WIDTH: 80px" onclick="if(ChkKoushin()){frmKoushin.hidPageHoukou.value=1;
			frmKoushin.submit();}"></td></tr>
		</table>
		<%
	end select
%>
<table BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>"><tr>
<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="115px" height="20px" align="left">
	<font color="white">地区名</font></td>
<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="190px" height="20px" align="left">
	<font color="white">仕入先名</font></td>
<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="105px" height="20px" align="left">
	<font color="white">業者食材ｺｰﾄﾞ</font></td>
<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="55px" height="20px" align="left">
	<font color="white">本部単価</font></td>	
<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="55px" height="20px" align="left">
	<font color="white">店舗単価</font></td>	
<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="80px" height="20px" align="left">
	<font color="white">新単価開始日</font></td>	
<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="70px" height="20px" align="left">
	<font color="white">本部新単価</font></td>	
<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="70px" height="20px" align="left">
	<font color="white">店舗新単価</font></td></tr><tr>
<td bgcolor="<% = MASTER_TABLE_TITLE %>" height="20px" align="left">
	<font color="white">新仕入先開始日</font></td>
<td bgcolor="<% = MASTER_TABLE_TITLE %>" height="20px" align="left">
	<font color="white">新仕入先名</font></td>
<td bgcolor="<% = MASTER_TABLE_TITLE %>" height="20px" align="left">
	<font color="white">新業者食材ｺｰﾄﾞ</font></td>
<td bgcolor="<% = MASTER_TABLE_TITLE %>" height="20px" align="left">
	<font color="white">本部単価</font></td>	
<td bgcolor="<% = MASTER_TABLE_TITLE %>" height="20px" align="left">
	<font color="white">店舗単価</font></td>	
<td bgcolor="<% = MASTER_TABLE_TITLE %>" height="20px" align="left">
	<font color="white">新単価開始日</font></td>	
<td bgcolor="<% = MASTER_TABLE_TITLE %>" height="20px" align="left">
	<font color="white">本部新単価</font></td>	
<td bgcolor="<% = MASTER_TABLE_TITLE %>" height="20px" align="left">
	<font color="white">店舗新単価</font></td></tr>
	
<%if agstrHyojiResult<>SQL_DATA_NONE and agstrHyojiResult<>SQL_DATA_DEL then
'表示するデータがある場合
for i=0 to ubound(agstrHyojiTbl,2)%>
<tr id="trGyo<%=i%>" bgcolor="<% = MASTER_TABLE_FIELD %>">
<td height="20px" width="115px" align="left">
<a HREF="javascript:DataSyusei('<%=i%>',frmKoushin.hidChikuCd<%=i%>.value,frmKoushin.hidShiireCd<%=i%>.value,
frmKoushin.hidGSyokuzaiCd<%=i%>.value,frmKoushin.hidGSyokuzaiNm<%=i%>.value,frmKoushin.hidShiireCd_New<%=i%>.value,frmKoushin.hidGSyokuzaiCd_New<%=i%>.value,
frmKoushin.hidGSyokuzaiNm_New<%=i%>.value,frmKoushin.hidKaishibi<%=i%>.value,document.frmKoushin.hidKoushin<%=i%>.value);">
<font id="idChikuNm<%=i%>"><% = cfSetSpace(agstrHyojiTbl(0,i)) %></font></a></td>
<td height="20px" align="left"> 
<font id="idShiireNm<%=i%>"><% = cfSetSpace(agstrHyojiTbl(1,i)) %></font></td>
<td height="20px" align="right">
<font id="idSyokuzaiCd<%=i%>"><% = cfSetSpace(agstrHyojiTbl(2,i)) %></font></td>
<td height="20px" align="right">
<font id="idHonbu<%=i%>"><% = cfSetSpace(agstrHyojiTbl(3,i)) %></font></td>
<td height="20px" align="right">
<font id="idTenpo<%=i%>"><% = cfSetSpace(agstrHyojiTbl(4,i)) %></font></td>	
<td height="20px" align="left">
<font id="idTankaKaishibi<%=i%>">
<%if cstr(agstrHyojiTbl(5,i))="" or cstr(agstrHyojiTbl(5,i))="9999/99/99" then%>&nbsp;
　</font></td>
<%else%>
<% = cfSetSpace(agstrHyojiTbl(5,i)) %></font></td>
<%end if%>
<td height="20px" align="right">
<font id="idNewHonbu<%=i%>"><% = cfSetSpace(agstrHyojiTbl(6,i)) %></font></td>	
<td height="20px" align="right">
<font id="idNewTenpo<%=i%>"><% = cfSetSpace(agstrHyojiTbl(7,i)) %></font></td></tr>
<tr id="trGyoSec<%=i%>" bgcolor="<% = MASTER_TABLE_FIELD %>">
<td height="20px" align="left">
<font id="idKaishibi<%=i%>">
<%if cstr(agstrHyojiTbl(15,i))="" or cstr(agstrHyojiTbl(15,i))="9999/99/99" then%>&nbsp;
　</font></td>
<%else%>
<% = cfSetSpace(agstrHyojiTbl(15,i)) %></font></td>
<%end if%>
<td height="20px" align="left">
<font id="idShiireNm_New<%=i%>"><% = cfSetSpace(agstrHyojiTbl(8,i)) %></font></td>
<td height="20px" align="right">
<font id="idSyokuzaiCd_New<%=i%>"><% = cfSetSpace(agstrHyojiTbl(9,i)) %></font></td>
<td height="20px" align="right">
<font id="idHonbu_New<%=i%>"><% = cfSetSpace(agstrHyojiTbl(10,i)) %></font></td>
<td height="20px" align="right">
<font id="idTenpo_New<%=i%>"><% = cfSetSpace(agstrHyojiTbl(11,i)) %></font></td>
<td height="20px" align="left">
<font id="idTankaKaishibi_New<%=i%>">
<%if Isnull(agstrHyojiTbl(12,i))=false then
	if cstr(agstrHyojiTbl(12,i))<>"" and cstr(agstrHyojiTbl(12,i))<>"9999/99/99" then%>
	<% = cfSetSpace(agstrHyojiTbl(12,i)) %>
	<%end if
else%>&nbsp;
　
<%end if%></font></td>
<td height="20px" align="right">
<font id="idNewHonbu_New<%=i%>"><% = cfSetSpace(agstrHyojiTbl(13,i)) %></font></td>	
<td height="20px" align="right">
<font id="idNewTenpo_New<%=i%>"><% = cfSetSpace(agstrHyojiTbl(14,i)) %></font></td></tr>
<%next
end if%>
</table>
<div id="divTouroku"></div>
<input type="hidden" name="hidPhase">
<input type="hidden" name="hidKigyoCd" value="<% = agstrHKigyoCd %>">
<input type="hidden" name="hidSyokuzaiCd" value="<% = agstrSyokuzaiCd %>">
<input type="hidden" name="hidRecNum" value="<% = aglngRecNum %>">
<input type="hidden" name="hidHyojiKensu" value="<% = agintHyojiKensu %>">
<div id="divhidTouroku"></div>
<%if agstrHyojiResult<>SQL_DATA_NONE and agstrHyojiResult<>SQL_DATA_DEL then
'表示するデータがある場合%>
<input type="hidden" name="hidKensu" value="<% = i %>">
<%for i=0 to ubound(agstrHyojiTbl,2)%>
<input type="hidden" name="hidKoushin<%=i%>" value="0">
<input type="hidden" name="hidChikuCd<%=i%>" value="<% = agstrHyojiTbl(16,i) %>">
<input type="hidden" name="hidShiireCd<%=i%>" value="<% = agstrHyojiTbl(17,i) %>">
<input type="hidden" name="hidGSyokuzaiCd<%=i%>" value="<% = agstrHyojiTbl(2,i) %>">
<input type="hidden" name="hidShiireCd_New<%=i%>" value="<% = agstrHyojiTbl(18,i) %>">
<input type="hidden" name="hidGSyokuzaiCd_New<%=i%>" value="<% = agstrHyojiTbl(9,i) %>">
<input type="hidden" name="hidKaishibi<%=i%>" value="<% = agstrHyojiTbl(15,i) %>">
<input type="hidden" name="hidGSyokuzaiNm_New<%=i%>" value="<% = agstrHyojiTbl(20,i) %>">
<input type="hidden" name="hidGSyokuzaiNm<%=i%>" value="<% = agstrHyojiTbl(19,i) %>">
<%next
end if%>
</form>
</table>
</td></tr></table>
</body>
<script Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化

//新規登録データ配列宣言
var ChikuNm = new Array();			//地区名
var ShiireNm = new Array();			//仕入先名
var SyokuCd	= new Array();			//食材CD
var HonbuTanka = new Array();		//旧本部単価
var TenpoTanka = new Array();		//旧店舗単価
var Tankakaishi = new Array();		//単価開始日
var NHonbuTanka = new Array();		//新本部単価
var NTenpoTanka = new Array();		//新店舗単価
var Kaishibi = new Array();			//新仕入先開始日
var ShiireNm_N = new Array();		//新仕入先名
var SyokuCd_N = new Array();		//新食材CD
var HonbuTanka_N = new Array();		//新本部単価
var TenpoTanka_N = new Array();		//新店舗単価
var Tankakaishi_N = new Array();	//単価開始日
var NHonbuTanka_N = new Array();	//新本部単価
var NTenpoTanka_N = new Array();	//新店舗単価
var ChikuCd = new Array();			//地区CD
var ShiireCd = new Array();			//仕入先CD
var ShiireCd_N = new Array();		//新仕入先CD
var SyokuNm	= new Array();			//食材名
var SyokuNm_N = new Array();		//新食材名
var Html = new Array();				//HTML文
var KoushinFlg = new Array();		//更新ﾌﾗｸﾞ
var GyoNo = new Array();			//行番号
var Idx = -1;						//配列用インデックス


//行新規登録
function GyoTouroku(xChikuNm,xShiireNm,xSyokuCd,xHonbu,xTenpo,xTKaishi,xNHonbu,xNTenpo,xKaishi,xShiireNmN,xSyokuCdN,
					xHonbuN,xTenpoN,xTKaishiN,xNHonbuN,xNTenpoN,xChikuCd,xShiireCd,xShiireCdN,xSyokuNm,xSyokuNmN){
	//データ格納
	Idx = Idx + 1;
	ChikuNm[Idx] = xChikuNm;
	ShiireNm[Idx] = xShiireNm;
	SyokuCd[Idx] = xSyokuCd;
	HonbuTanka[Idx] = xHonbu;
	TenpoTanka[Idx] = xTenpo;
	Tankakaishi[Idx] = xTKaishi;
	NHonbuTanka[Idx] = xNHonbu;
	NTenpoTanka[Idx] = xNTenpo;
	ChikuCd[Idx] = xChikuCd;
	ShiireCd[Idx] = xShiireCd;
	SyokuNm[Idx] = xSyokuNm;
	GyoNo[Idx] = 100 * (1+Idx);
	KoushinFlg[Idx] = 1;
	if (xShiireCdN == 0){
	//新仕入先指定なし
		Kaishibi[Idx] = "　";
		ShiireNm_N[Idx] = "　";
		SyokuCd_N[Idx] = "　";
		HonbuTanka_N[Idx] = "　";
		TenpoTanka_N[Idx] = "　";
		Tankakaishi_N[Idx] = "　";
		NHonbuTanka_N[Idx] = "　";
		NTenpoTanka_N[Idx] = "　";
		ShiireCd_N[Idx] = 0;
		SyokuNm_N[Idx] = "";
	}else{
		Kaishibi[Idx] = xKaishi;
		ShiireNm_N[Idx] = xShiireNmN;
		SyokuCd_N[Idx] = xSyokuCdN;
		HonbuTanka_N[Idx] = xHonbuN;
		TenpoTanka_N[Idx] = xTenpoN;
		Tankakaishi_N[Idx] = xTKaishiN;
		NHonbuTanka_N[Idx] = xNHonbuN;
		NTenpoTanka_N[Idx] = xNTenpoN;
		ShiireCd_N[Idx] = xShiireCdN;
		SyokuNm_N[Idx] = xSyokuNmN;}
	//新単価開始日対応
	if (xTKaishi=='9999/99/99' || xTKaishi=='0'){
		xTKaishi = '　'}
	if (xTKaishiN=='9999/99/99' || xTKaishiN=='0'){
		xTKaishiN = '　'}
	Html[Idx] = '<tr bgcolor=<% = MASTER_TABLE_FIELD %>><td width=115px height=20px align=left>'
	Html[Idx] = Html[Idx] + '<A HREF=javascript:DataSyusei("' + GyoNo[Idx] + '","' + ChikuCd[Idx] + '","' + ShiireCd[Idx] + '","'
	Html[Idx] = Html[Idx] + SyokuCd[Idx] + '","' + SyokuNm[Idx] + '","' + ShiireCd_N[Idx] + '","' + SyokuCd_N[Idx] + '","'
	Html[Idx] = Html[Idx] + SyokuNm_N[Idx] + '","' + Kaishibi[Idx] + '",1);>' + ChikuNm[Idx] + '</A></td>'
	Html[Idx] = Html[Idx] + '<td width=190px height=20px align=left>' + ShiireNm[Idx] + '</td>'
	Html[Idx] = Html[Idx] + '<td width=105px height=20px align=right>' + SyokuCd[Idx] + '</td>'
	Html[Idx] = Html[Idx] + '<td width=55px height=20px align=right>' + HonbuTanka[Idx] + '</td>'
	Html[Idx] = Html[Idx] + '<td width=55px height=20px align=right>' + TenpoTanka[Idx] + '</td>'
	Html[Idx] = Html[Idx] + '<td width=80px height=20px align=left>' + xTKaishi + '</td>'
	Html[Idx] = Html[Idx] + '<td width=70px height=20px align=right>' + NHonbuTanka[Idx] + '</td>'
	Html[Idx] = Html[Idx] + '<td width=70px height=20px align=right>' + NTenpoTanka[Idx] + '</td></tr>'
	Html[Idx] = Html[Idx] + '<tr bgcolor=<% = MASTER_TABLE_FIELD %>><td height=20px align=left>' + Kaishibi[Idx] + '</td>'
	Html[Idx] = Html[Idx] + '<td height=20px align=left>' + ShiireNm_N[Idx] + '</td>'
	Html[Idx] = Html[Idx] + '<td height=20px align=right>' + SyokuCd_N[Idx] + '</td>'
	Html[Idx] = Html[Idx] + '<td height=20px align=right>' + HonbuTanka_N[Idx] + '</td>'
	Html[Idx] = Html[Idx] + '<td height=20px align=right>' + TenpoTanka_N[Idx] + '</td>'
	Html[Idx] = Html[Idx] + '<td height=20px align=left>' + xTKaishiN + '</td>'
	Html[Idx] = Html[Idx] + '<td height=20px align=right>' + NHonbuTanka_N[Idx] + '</td>'
	Html[Idx] = Html[Idx] + '<td height=20px align=right>' + NTenpoTanka_N[Idx] + '</td></tr>'
	//HTML作成
	HtmlSakusei();
	return;
}
//行新規登録修正
function GyoTourokuSyusei(xGyoNo,xChikuNm,xShiireNm,xSyokuCd,xHonbu,xTenpo,xTKaishi,xNHonbu,xNTenpo,xKaishi,xShiireNmN,xSyokuCdN,
					xHonbuN,xTenpoN,xTKaishiN,xNHonbuN,xNTenpoN,xChikuCd,xShiireCd,xShiireCdN,xSyokuNm,xSyokuNmN){
	var i;
	for(i=0; i<Idx+1; i++){
		if(xGyoNo == GyoNo[i]){
			//データ修正
			ChikuNm[i] = xChikuNm;
			ShiireNm[i] = xShiireNm;
			SyokuCd[i] = xSyokuCd;
			HonbuTanka[i] = xHonbu;
			TenpoTanka[i] = xTenpo;
			Tankakaishi[i] = xTKaishi;
			NHonbuTanka[i] = xNHonbu;
			NTenpoTanka[i] = xNTenpo;
			ChikuCd[i] = xChikuCd;
			ShiireCd[i] = xShiireCd;
			SyokuNm[i] = xSyokuNm;
			KoushinFlg[i] = 1;
			if (xShiireCdN == 0){
			//新仕入先指定なし
				Kaishibi[i] = "　";
				ShiireNm_N[i] = "　";
				SyokuCd_N[i] = "　";
				HonbuTanka_N[i] = "　";
				TenpoTanka_N[i] = "　";
				Tankakaishi_N[i] = "　";
				NHonbuTanka_N[i] = "　";
				NTenpoTanka_N[i] = "　";
				ShiireCd_N[i] = 0;
				SyokuNm_N[i] = "";
			}else{
				Kaishibi[i] = xKaishi;
				ShiireNm_N[i] = xShiireNmN;
				SyokuCd_N[i] = xSyokuCdN;
				HonbuTanka_N[i] = xHonbuN;
				TenpoTanka_N[i] = xTenpoN;
				Tankakaishi_N[i] = xTKaishiN;
				NHonbuTanka_N[i] = xNHonbuN;
				NTenpoTanka_N[i] = xNTenpoN;
				ShiireCd_N[i] = xShiireCdN;
				SyokuNm_N[i] = xSyokuNmN;}
			//新単価開始日対応
			if (xTKaishi=='9999/99/99' || xTKaishi=='0'){
				xTKaishi = '　'}
			if (xTKaishiN=='9999/99/99' || xTKaishiN=='0'){
			xTKaishiN = '　'}
			Html[i] = '<tr bgcolor=<% = MASTER_TABLE_FIELD %>><td width=115px height=20px align=left>'
			Html[i] = Html[i] + '<A HREF=javascript:DataSyusei("' + GyoNo[i] + '","' + ChikuCd[i] + '","' + ShiireCd[i] + '","'
			Html[i] = Html[i] + SyokuCd[i] + '","' + SyokuNm[i] + '","' + ShiireCd_N[i] + '","' + SyokuCd_N[i] + '","'
			Html[i] = Html[i] + SyokuNm_N[i] + '","' + Kaishibi[i] + '",1);>' + ChikuNm[i] + '</A></td>'
			Html[i] = Html[i] + '<td width=190px height=20px align=left>' + ShiireNm[i] + '</td>'
			Html[i] = Html[i] + '<td width=105px height=20px align=right>' + SyokuCd[i] + '</td>'
			Html[i] = Html[i] + '<td width=55px height=20px align=right>' + HonbuTanka[i] + '</td>'
			Html[i] = Html[i] + '<td width=55px height=20px align=right>' + TenpoTanka[i] + '</td>'
			Html[i] = Html[i] + '<td width=80px height=20px align=left>' + xTKaishi + '</td>'
			Html[i] = Html[i] + '<td width=70px height=20px align=right>' + NHonbuTanka[i] + '</td>'
			Html[i] = Html[i] + '<td width=70px height=20px align=right>' + NTenpoTanka[i] + '</td></tr>'
			Html[i] = Html[i] + '<tr bgcolor=<% = MASTER_TABLE_FIELD %>><td height=20px align=left>' + Kaishibi[i] + '</td>'
			Html[i] = Html[i] + '<td height=20px align=left>' + ShiireNm_N[i] + '</td>'
			Html[i] = Html[i] + '<td height=20px align=right>' + SyokuCd_N[i] + '</td>'
			Html[i] = Html[i] + '<td height=20px align=right>' + HonbuTanka_N[i] + '</td>'
			Html[i] = Html[i] + '<td height=20px align=right>' + TenpoTanka_N[i] + '</td>'
			Html[i] = Html[i] + '<td height=20px align=left>' + xTKaishiN + '</td>'
			Html[i] = Html[i] + '<td height=20px align=right>' + NHonbuTanka_N[i] + '</td>'
			Html[i] = Html[i] + '<td height=20px align=right>' + NTenpoTanka_N[i] + '</td></tr>'
			//HTML作成
			HtmlSakusei();
			return;}
	}
}
//新規登録行削除
function TourokuSakujo(xGyoNo){
	var i;
	for(i=0; i<Idx+1; i++){
		if(xGyoNo == GyoNo[i]){
			//新単価開始日対応
			if (Tankakaishi[i]=='9999/99/99' || Tankakaishi[i]=='0'){
				xTKaishi = '　'}
			if (Tankakaishi_N[i]=='9999/99/99' || Tankakaishi_N[i]=='0'){
			xTKaishiN = '　'}
			Html[i] = '<tr bgcolor=Gray><td width=115px height=20px align=left>'
			Html[i] = Html[i] + '<A HREF=javascript:DataSyusei("' + GyoNo[i] + '","' + ChikuCd[i] + '","' + ShiireCd[i] + '","'
			Html[i] = Html[i] + SyokuCd[i] + '","' + SyokuNm[i] + '","' + ShiireCd_N[i] + '","' + SyokuCd_N[i] + '","'
			Html[i] = Html[i] + SyokuNm_N[i] + '","' + Kaishibi[i] + '",2);>' + ChikuNm[i] + '</A></td>'
			Html[i] = Html[i] + '<td width=190px height=20px align=left>' + ShiireNm[i] + '</td>'
			Html[i] = Html[i] + '<td width=105px height=20px align=right>' + SyokuCd[i] + '</td>'
			Html[i] = Html[i] + '<td width=55px height=20px align=right>' + HonbuTanka[i] + '</td>'
			Html[i] = Html[i] + '<td width=55px height=20px align=right>' + TenpoTanka[i] + '</td>'
			Html[i] = Html[i] + '<td width=80px height=20px align=left>' + xTKaishi + '</td>'
			Html[i] = Html[i] + '<td width=70px height=20px align=right>' + NHonbuTanka[i] + '</td>'
			Html[i] = Html[i] + '<td width=70px height=20px align=right>' + NTenpoTanka[i] + '</td></tr>'
			Html[i] = Html[i] + '<tr bgcolor=Gray><td height=20px align=left>' + Kaishibi[i] + '</td>'
			Html[i] = Html[i] + '<td height=20px align=left>' + ShiireNm_N[i] + '</td>'
			Html[i] = Html[i] + '<td height=20px align=right>' + SyokuCd_N[i] + '</td>'
			Html[i] = Html[i] + '<td height=20px align=right>' + HonbuTanka_N[i] + '</td>'
			Html[i] = Html[i] + '<td height=20px align=right>' + TenpoTanka_N[i] + '</td>'
			Html[i] = Html[i] + '<td height=20px align=left>' + Tankakaishi_N + '</td>'
			Html[i] = Html[i] + '<td height=20px align=right>' + NHonbuTanka_N[i] + '</td>'
			Html[i] = Html[i] + '<td height=20px align=right>' + NTenpoTanka_N[i] + '</td></tr>'
			KoushinFlg[i] = 2;
			//HTML作成
			HtmlSakusei();
			return;}
	}
	
}
//HTML作成
function HtmlSakusei(){
	var htmlhead;
	var htmlstr;
	var i;
	htmlhead = '<table BORDER=1 CELLSPACING=1 CELLPADDING=1 bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> ';
	htmlhead = htmlhead + 'bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>';
	htmlstr = ""
	for(i=0; i<Idx+1; i++){
		htmlstr = htmlstr + Html[i]
	}
	htmlstr = htmlhead + htmlstr + '</table>'
	divTouroku.innerHTML= htmlstr;
	htmlstr = ""
	for(i=0; i<Idx+1; i++){
		htmlstr = htmlstr + '<input type=hidden name=hidChikuCd' + GyoNo[i] + ' value=' + ChikuCd[i] + '>'
		htmlstr = htmlstr + '<input type=hidden name=hidShiireCd' + GyoNo[i] + ' value=' + ShiireCd[i] + '>'
		htmlstr = htmlstr + '<input type=hidden name=hidGSyokuzaiCd' + GyoNo[i] + ' value=' + SyokuCd[i] + '>'
		htmlstr = htmlstr + '<input type=hidden name=hidShiireCd_New' + GyoNo[i] + ' value=' + ShiireCd_N[i] + '>'
		htmlstr = htmlstr + '<input type=hidden name=hidGSyokuzaiCd_New' + GyoNo[i] + ' value=' + SyokuCd_N[i] + '>'
		htmlstr = htmlstr + '<input type=hidden name=hidKaishibi' + GyoNo[i] + ' value=' + Kaishibi[i] + '>'
		htmlstr = htmlstr + '<input type=hidden name=hidKoushin' + GyoNo[i] + ' value=' + KoushinFlg[i] + '>'
	}
	htmlstr = htmlstr + '<input type=hidden name=hidTourokuKensu value=' + Idx + '>'
	divhidTouroku.innerHTML= htmlstr;
}
//新規登録データ重複チェック
function JufukuChk(xChikuCd,xDefChikuCd){
	var i;
	if (xChikuCd == xDefChikuCd){
		return true;}
	for(i=0; i<Idx+1; i++){
		if (xChikuCd == ChikuCd[i]){
			return false;}
	}
	return true;
}
-->
</script>
</html>
<%	
End sub
%>

<%
Sub asKoushinHTML(apintErr,apstrShime)
'************************************************************************
'*  関数名　　: Sub asKoushinHTML() 
'*  版数　　　: 001
'*  機能概要　: 更新不可HTML文作成
'*  引数　　　: apintErr HTML選択コード, apstrShime 締時刻
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/09 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<script Language="JavaScript">
<!--
//検索実行後のコマンド画面の変更処理(検索データ無し)
function CommandRedrawNone()
{
	parent.fraCommand.location.href="command.asp"
	parent.fraUpdate.location.href="../null.asp"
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
	<body OnLoad="CommandRedrawNone();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<center>
	<font color="red" ><strong>更新に失敗しました<br></strong></font>
	</center>
	</td></tr></table>
	</body>
	</html>
<%
case 2
'更新正常終了
%>
	<body OnLoad="CommandRedrawNone();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<center>
	<font color="red" ><strong>更新が終了しました<br></strong></font>
	</center>
	</td></tr></table>
	</body>
	</html>
<%
case 3
'新規登録がすでにされていた時
%>
	<body OnLoad="CommandRedrawNone();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<center>
	<font color="red" ><strong>他ユーザにより新規データがすでに登録されていました<br></strong></font>
	</center>
	</td></tr></table>
	</body>
	</html>
<%
case 99
'表示データ無し
%>
	<body OnLoad="CommandRedrawNone();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="90%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<center>
	<font color="red"><strong>検索データはありませんでした<br></strong></font>
	</center>
	</td></tr></table>
	</body>
	</html>
<%
end select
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
'*  更新履歴　: 2001/01/18 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = agintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>

<%
function afGetSyokuzaiID(apstrGyosyaCd,apstrGSyokuzaiCd,apstrKigyoCd)
'************************************************************************
'*  関数名　　: function afGetSyokuzaiID() 
'*  版数　　　: 001
'*  機能概要　: 食材IDを取得する
'*  引数　　　: apstrGyosyaCd    : 業者CD(仕入先CD)
'*  　　　　　: apstrGSyokuzaiCd : 業者食材CD
'*  　　　　　: apstrSyokuzaiCd  : 企業食材CD
'*  戻り値　　: 食材ID
'*  備考　　　:
'*  更新履歴　: 2001/05/09 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim apstrID

	xStr = "SELECT 食材ID "
	xStr = xStr & "FROM M_業者企業食材 "
	xStr = xStr & "WHERE 業者CD = " & apstrGyosyaCd & " "
	xStr = xStr & "AND 業者食材CD = '" & apstrGSyokuzaiCd & "' "
	xStr = xStr & "AND 企業CD = " & apstrKigyoCd
	Select case cfGetSearchData(xStr,apstrID,false)
	case SQL_SUCCESS
		afGetSyokuzaiID = apstrID
	case SQL_DATA_NONE
	'データなし
		afGetSyokuzaiID = ""
	case SQL_NG
	'エラー
		afGetSyokuzaiID = ""
	end select
End function
%>

<%
function afGyosyaSyokuzaiKoushin(apstrSyokuzaiID,apstrKoushinTime)
'************************************************************************
'*  関数名　　: function afGyosyaSyokuzaiKoushin() 
'*  版数　　　: 001
'*  機能概要　: 業者企業食材マスタの更新
'*  引数　　　: apstrSyokuzaiID    : 食材ID
'*  引数　　　: apstrKoushinTime   : 更新時間
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/05/21 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim apstrTempTbl()		'Temp配列
Dim aplngRecCnt

on error resume next
	xStr = "SELECT 登録日付,修正日付,企業反映日付,業者新単価開始日,業者本部旧売価,業者本部新売価,業者店舗旧売価,業者店舗新売価, "
	xStr = xStr & "業者相場品区分,業者単価単位,業者発注入数,業者発注単位,業者消費税区分," 
	xStr = xStr & "業者発注区分,業者物流区分,業者新二次店開始日,業者二次店仕入先CD,業者新二次店仕入先CD "
	xStr = xStr & "FROM M_業者企業食材 "
	xStr = xStr & "WHERE 食材ID = " & apstrSyokuzaiID 
	select case cfMkArraySearchData(xStr,xTemp,apstrTempTbl,false)
	case SQL_DATA_NONE
	'表示データ存在なし
		afGyosyaSyokuzaiKoushin = false
		exit function
	case SQL_NG
	'エラー	
		afGyosyaSyokuzaiKoushin = false
		exit function
	end select
	
	
	if isnull(apstrTempTbl(2,0)) or apstrTempTbl(2,0) = "" then
	'企業反映日付データ無し
		if isnull(apstrTempTbl(1,0)) or apstrTempTbl(1,0) = "" then
		'修正日付データ無し時
			if isnull(apstrTempTbl(0,0)) or apstrTempTbl(0,0) = "" then
			'修正日付データ&登録日付無し時は更新しない
				afGyosyaSyokuzaiKoushin = true
				exit function
			end if
		end if
	else
	'企業反映日付データあり
		if isnull(apstrTempTbl(1,0)) or apstrTempTbl(1,0) = "" then
		'修正日付データ無し時
			if isnull(apstrTempTbl(0,0)) or apstrTempTbl(0,0) = "" then
			'修正日付データ&登録日付無し時は更新しない
				afGyosyaSyokuzaiKoushin = true
				exit function
			else
			'登録日付あり
				if cstr(apstrTempTbl(2,0)) >= cstr(apstrTempTbl(0,0)) then
					afGyosyaSyokuzaiKoushin = true
					exit function
				end if
			end if
		else
		'修正日付データあり
			if cstr(apstrTempTbl(2,0)) >= cstr(apstrTempTbl(1,0)) then
				afGyosyaSyokuzaiKoushin = true
				exit function
			end if
		end if
	end if
	
	'M_業者企業食材更新
	xStr = "UPDATE M_業者企業食材 SET 企業反映日付 = '" & apstrKoushinTime & "',"
	xStr = xStr & "企業反映ﾕｰｻﾞID = '" & Session("LogonID") & "',"
	xStr = xStr & "新単価開始日 = '" & apstrTempTbl(3,0) & "',"
	xStr = xStr & "本部旧売価 = " & apstrTempTbl(4,0)  & ",本部新売価 = " & apstrTempTbl(5,0) & ","
	xStr = xStr & "店舗旧売価 = " & apstrTempTbl(6,0)  & ",店舗新売価 = " & apstrTempTbl(7,0) & ","
	xStr = xStr & "相場品区分 = " & apstrTempTbl(8,0)  & ",単価単位 = " & apstrTempTbl(9,0) & ","
	xStr = xStr & "発注入数 = " & apstrTempTbl(10,0)  & ",発注単位 = " & apstrTempTbl(11,0) & ","
	xStr = xStr & "消費税区分 = " & apstrTempTbl(12,0)  & ",発注区分 = " & apstrTempTbl(13,0) & ","
	xStr = xStr & "物流区分 = " & apstrTempTbl(14,0)  & ",新二次店開始日 = '" & apstrTempTbl(15,0) & "',"
	xStr = xStr & "二次店仕入先CD = " & apstrTempTbl(16,0)  & ",新二次店仕入先CD = " & apstrTempTbl(17,0) & " "
	xStr = xStr & "WHERE 食材ID = " & apstrSyokuzaiID
	objConn.execute xStr,aplngRecCnt
	
	if err<>0 then
		Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		exit function
	end if
	Call csInsLog(0,xStr,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	afGyosyaSyokuzaiKoushin = true


End function
%>
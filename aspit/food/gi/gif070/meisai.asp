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
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/12/20 Ver 001 版数を001とする  by 志藤
'************************************************************************	

	Const HYOUJI_KENSU = 10		'表示件数			 
	Const MAXTUIKA = 4			'新規追加ﾒﾆｭｰ最大数(0含む)
	
	Dim agintPhase				'フェイズ
	Dim aglngRecNum				'レコードナンバー
	Dim aglngTotalData			'検索データ総数
	Dim agstrResultFlg			'検索結果フラグ
	Dim agstrKigyoCd			'企業コード
	Dim agstrTenpoCd			'店舗CD
	Dim agstrYoyakuDate			'予約日付
	Dim agstrYoyakuNum			'予約番号
	Dim agstrGokeiKingaku		'表示外の合計金額
	Dim agstrHyojiTbl()
	Dim agstrWkID
	Dim agstrWkDate
	
	Dim xTemp
	
	'メイン
	call asMain
	
sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub

	agintPhase = Request("hidPhase")				'フェイズ
	agstrKigyoCd = Session("wk_ComCD")				'企業コード
	agstrTenpoCd = Request("selTenpoList")			'店舗CD
	agstrYoyakuDate = Request("hidYoyakuDate")		'予約日付
	agstrYoyakuNum = Request("txtYoyakuNum")		'予約番号
	if cstr(agstrYoyakuNum) = "" then
		agstrYoyakuNum = "NONE"
	end if
	agstrWkID = SESSION.SessionID 
	agstrWkDate = Request("hidWkDate")
	
	if Request("hidKensakuHoukou") = "" then
	'検索初回時
		if afGetData()=false then exit sub
	else
		'ワークテーブルにデータ更新
		if afWkKoushin()=false then exit sub
	end if
	
	select case cstr(agintPhase)
	case "1"
	'登録
		if afDataTouroku()=false then exit sub
		call asDisplayMsg(3)
		exit sub
	end select

	'ワークテーブルからデータを取得
	if afWkGetData()=false then exit sub
	
	call MakeHTML()
End sub
%>

<%
Function afGetData
'************************************************************************
'*  関数名　　: afGetData
'*  版数　　　: 001
'*  機能概要　: 表示データを取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功, False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/12/20 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim i

on error resume next

	afGetData = false
	
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit function
	end if
	
	agstrWkDate = cfSetDatetime()
	
	'予約ﾒﾆｭｰの取得
	xStr = "SELECT M_予約ﾒﾆｭｰ.ﾒﾆｭｰCD,M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ名称,M_店舗ﾒﾆｭｰ.売価,料理.数量,0,M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ部門CD "
	xStr = xStr & "FROM M_予約ﾒﾆｭｰ INNER JOIN M_店舗ﾒﾆｭｰ "
	xStr = xStr & "ON M_予約ﾒﾆｭｰ.ﾒﾆｭｰCD = M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD "
	xStr = xStr & "AND M_予約ﾒﾆｭｰ.ﾒﾆｭｰ部門CD = M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ部門CD "
	xStr = xStr & "AND M_予約ﾒﾆｭｰ.店舗CD = M_店舗ﾒﾆｭｰ.店舗CD "
	xStr = xStr & "AND M_予約ﾒﾆｭｰ.企業CD = M_店舗ﾒﾆｭｰ.企業CD "
	xStr = xStr & "LEFT JOIN "
	xStr = xStr & "(SELECT * FROM I_料理予約 "
	xStr = xStr & "WHERE I_料理予約.企業CD = " & agstrKigyoCd & " "
	xStr = xStr & "AND I_料理予約.店舗CD = " & agstrTenpoCd & " "
	xStr = xStr & "AND I_料理予約.来店日 = '" & agstrYoyakuDate & "' "
	xStr = xStr & "AND I_料理予約.予約番号 = " & agstrYoyakuNum & ") AS 料理 "
	xStr = xStr & "ON M_予約ﾒﾆｭｰ.ﾒﾆｭｰCD = 料理.ﾒﾆｭｰCD "
	xStr = xStr & "AND M_予約ﾒﾆｭｰ.ﾒﾆｭｰ部門CD = 料理.ﾒﾆｭｰ部門CD "
	xStr = xStr & "AND M_予約ﾒﾆｭｰ.店舗CD = 料理.店舗CD "
	xStr = xStr & "AND M_予約ﾒﾆｭｰ.企業CD = 料理.企業CD "
	xStr = xStr & "WHERE M_予約ﾒﾆｭｰ.企業CD = " & agstrKigyoCd & " "
	xStr = xStr & "AND M_予約ﾒﾆｭｰ.店舗CD = " & agstrTenpoCd & " "
	xStr = xStr & "UNION "
	xStr = xStr & "SELECT M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD,M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ名称,M_店舗ﾒﾆｭｰ.売価,I_料理予約.数量,1,M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ部門CD "
	xStr = xStr & "FROM M_店舗ﾒﾆｭｰ INNER JOIN I_料理予約 "
	xStr = xStr & "ON M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD = I_料理予約.ﾒﾆｭｰCD AND M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ部門CD = I_料理予約.ﾒﾆｭｰ部門CD "
	xStr = xStr & "AND M_店舗ﾒﾆｭｰ.店舗CD = I_料理予約.店舗CD AND M_店舗ﾒﾆｭｰ.企業CD = I_料理予約.企業CD "
	xStr = xStr & "WHERE M_店舗ﾒﾆｭｰ.企業CD = " & agstrKigyoCd & " "
	xStr = xStr & "AND M_店舗ﾒﾆｭｰ.店舗CD = " & agstrTenpoCd & " "
	xStr = xStr & "AND I_料理予約.来店日 = '" & agstrYoyakuDate & "' "
	xStr = xStr & "AND I_料理予約.予約番号 = " & agstrYoyakuNum & " "
	xStr = xStr & "ORDER BY 6,1,5"
	select case cfMkArraySearchData(xStr,xTemp,agstrHyojiTbl,false)
	case SQL_DATA_NONE
	'保存データなし
		afGetData = true
		call cfCloseDatabase
		exit function
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		call cfCloseDatabase
		exit function
	end select
	
	'トランザクション開始
	objConn.BeginTrans
	
	'ワークテーブルに保存
	for i=0 to ubound(agstrHyojiTbl,2)
		xStr = "INSERT INTO WI_ﾒﾆｭｰ予約入力 (SESSIONID,作成日時,企業CD,店舗CD,"
		xStr = xStr & "ﾒﾆｭｰCD,ﾒﾆｭｰ名称,ﾒﾆｭｰ部門CD,数量,単価,金額,表示順) VALUES ("
		xStr = xStr & "'" & agstrWkID & "',"
		xStr = xStr & "'" & agstrWkDate & "',"
		xStr = xStr & agstrKigyoCd & ","
		xStr = xStr & agstrTenpoCd & ","
		xStr = xStr & agstrHyojiTbl(0,i) & ","
		xStr = xStr & "'" & agstrHyojiTbl(1,i) & "',"
		xStr = xStr & agstrHyojiTbl(5,i) & ","
		if isnull(agstrHyojiTbl(3,i)) then
			xStr = xStr & "0,"
			xStr = xStr & agstrHyojiTbl(2,i) & ","
			xStr = xStr & "0,2)"
		else
			xStr = xStr & agstrHyojiTbl(3,i) & ","
			xStr = xStr & agstrHyojiTbl(2,i) & ","
			if agstrHyojiTbl(3,i) = "0" then
				xStr = xStr & "0,2)"
			else
				xStr = xStr & "0,"
				xStr = xStr & agstrHyojiTbl(4,i) & ")"
			end if
		end if
		
		'重複しているデータは予約ﾒﾆｭｰ登録済データで1件登録する
		if i = 0 then
			'SQL実行
			objConn.execute(xStr)
		else
			if cstr(agstrHyojiTbl(0,i-1)) <> cstr(agstrHyojiTbl(0,i)) or _
			   cstr(agstrHyojiTbl(5,i-1)) <> cstr(agstrHyojiTbl(5,i)) then
				'SQL実行
				objConn.execute(xStr)
			end if
		end if
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
			objConn.RollbackTrans
			call asDisplayMsg(99)
			exit function
		end if
	next
	objConn.CommitTrans
	'データベース接続解除
	call cfCloseDatabase
	afGetData = true
End Function
%>

<%
Function afWkGetData
'************************************************************************
'*  関数名　　: afWkGetData
'*  版数　　　: 001
'*  機能概要　: 表示データを取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功, False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/12/20 Ver 001 版数を001とする  by 志藤
'************************************************************************
dim i
dim xKensakuHoukou

	afWkGetData = false
	
	'合計金額の取得
	xStr = "SELECT Sum(WI_ﾒﾆｭｰ予約入力.金額) "
	xStr = xStr & "FROM WI_ﾒﾆｭｰ予約入力 "
	xStr = xStr & "WHERE SESSIONID = '" & agstrWkID & "' "
	xStr = xStr & "AND 作成日時 = '" & agstrWkDate & "' "
	xStr = xStr & "AND 企業CD = " & agstrKigyoCd & " "
	xStr = xStr & "AND 店舗CD = " & agstrTenpoCd & " "
	xStr = xStr & "GROUP BY SESSIONID,作成日時,企業CD,店舗CD "
	select case cfGetSearchData(xStr,agstrGokeiKingaku,true)
	case SQL_DATA_NONE
		agstrGokeiKingaku = 0
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		call cfCloseDatabase
		exit function
	end select
	
	xStr = "SELECT ﾒﾆｭｰCD,ﾒﾆｭｰ名称,数量,単価,金額,表示順 "
	xStr = xStr & "FROM WI_ﾒﾆｭｰ予約入力 "
	xStr = xStr & "WHERE SESSIONID = '" & agstrWkID & "' "
	xStr = xStr & "AND 作成日時 = '" & agstrWkDate & "' "
	xStr = xStr & "AND 企業CD = " & agstrKigyoCd & " "
	xStr = xStr & "AND 店舗CD = " & agstrTenpoCd & " "
	xStr = xStr & "ORDER BY 表示順,ﾒﾆｭｰ部門CD,ﾒﾆｭｰCD"
	
	aglngRecNum = Request("hidRecNum")
	xKensakuHoukou = Request("hidKensakuHoukou")
	
	agstrResultFlg = cfMkSearchTbl(xStr,xKensakuHoukou,HYOUJI_KENSU,aglngRecNum,aglngTotalData,agstrHyojiTbl,true)
	select case agstrResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
		redim agstrHyojiTbl(0,0)
		agstrHyojiTbl(0,0) = "NONE"
	case SQL_NG
		'エラー
		call asDisplayMsg(99)
		exit function
	case else
		'合計金額の計算
		for i=0 to ubound(agstrHyojiTbl,2)
			agstrGokeiKingaku = ccur(agstrGokeiKingaku) - ccur(agstrHyojiTbl(4,i))
		next
	end select
		
	afWkGetData = true
End Function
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
'*  更新履歴　: 2001/12/25 Ver 001 版数を001とする  by 志藤
'************************************************************************
dim apintKensu			'更新データ数
dim apstrKingaku
dim i

	afWkKoushin = false
	
on error resume next
	
	apintKensu = Request("hidKensu")		'更新データ数

	if apintKensu = "" then
	'更新するデータが無い場合 
		afWkKoushin = true
		exit function
	end if
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit function
	end if

	'トランザクション開始
	objConn.BeginTrans
	for i=0 to cint(apintKensu)	
		xTemp = Request("txtSuryo" & i)
		apstrKingaku = ccur(xTemp) * ccur(Request("hidTanka" & i))
		
		if Request("hidHyoji" & i) = "1" then
		'追加ﾒﾆｭｰ更新分
			if xTemp = "0" then
			'データ削除
				xStr = "DELETE WI_ﾒﾆｭｰ予約入力 "
			else
			'更新
				xStr = "UPDATE WI_ﾒﾆｭｰ予約入力 SET 数量 = " & xTemp & " "
				xStr = xStr & ",金額 = " & apstrKingaku & " "
			end if
		else
			xStr = "UPDATE WI_ﾒﾆｭｰ予約入力 SET 数量 = " & xTemp & " "
			xStr = xStr & ",金額 = " & apstrKingaku & " "
'数量によっての並び替えはわかりにくくなるのでやめておく
'			if xTemp <> "0" then
'				xStr = xStr & ",表示順 = 0 "
'			else
'				xStr = xStr & ",表示順 = 2 "
'			end if
		end if
		xStr = xStr & "WHERE SESSIONID = '" & agstrWkID & "' AND 作成日時 = '" & agstrWkDate & "' "
		xStr = xStr & "AND 企業CD = " & agstrKigyoCd & " "
		xStr = xStr & "AND 店舗CD = " & agstrTenpoCd & " "
		xStr = xStr & "AND ﾒﾆｭｰCD = " & Request("hidMenuCd" & i) & " "
		objConn.execute(xStr)
		'エラーチェック
		if err <> 0 then
			objConn.RollbackTrans
			call cfCloseDatabase	'DB接続解除
			call asDisplayMsg(99)
			exit function
		end if
	next
	'追加分を登録
	for i=0 to cint(Request("hidTuikaKensu"))	
		xTemp = Request("txtTuikaSuryo" & i)
		if cstr(xTemp) <> "0" then 
			apstrKingaku = ccur(xTemp) * ccur(Request("hidTuikaTanka" & i))
			xStr = "INSERT INTO WI_ﾒﾆｭｰ予約入力 (SESSIONID,作成日時,企業CD,店舗CD,ﾒﾆｭｰ部門CD,"
			xStr = xStr & "ﾒﾆｭｰCD,ﾒﾆｭｰ名称,数量,単価,金額,表示順 ) VALUES ("
			xStr = xStr & "'" & agstrWkID & "',"
			xStr = xStr & "'" & agstrWkDate & "',"
			xStr = xStr & agstrKigyoCd & ","
			xStr = xStr & agstrTenpoCd & ","
			xStr = xStr & Request("hidTuikaMenuBumonCd" & i) & ","
			xStr = xStr & Request("hidTuikaMenuCd" & i) & ","
			xStr = xStr & "'" & Request("hidTuikaMenuNm" & i) & "',"
			xStr = xStr & Request("txtTuikaSuryo" & i) & ","
			xStr = xStr & Request("hidTuikaTanka" & i) & ","
			xStr = xStr & apstrKingaku & ",1)"
			objConn.execute(xStr)
			'エラーチェック
			if err <> 0 then
				objConn.RollbackTrans
				call cfCloseDatabase	'DB接続解除
				call asDisplayMsg(99)
				exit function
			end if
		end if
	next
	objConn.CommitTrans
	call cfCloseDatabase		'DB接続解除
	
	afWkKoushin = true
End function
%>

<%
function afDataTouroku()
'************************************************************************
'*  関数名　　: function afDataTouroku() 
'*  版数　　　: 001
'*  機能概要　: データ登録
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/12/25 Ver 001 版数を001とする  by 志藤
'************************************************************************
dim xID
dim xNow
dim apintRecCont
dim i

	afDataTouroku = false
	
on error resume next
	
	xID = Session("LogonID")
	xNow = cfSetDatetime()
	
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit function
	end if
	
	'ワークテーブルデータの取得
	xStr = "SELECT ﾒﾆｭｰCD,数量,単価,ﾒﾆｭｰ部門CD "
	xStr = xStr & "FROM WI_ﾒﾆｭｰ予約入力 "
	xStr = xStr & "WHERE SESSIONID = '" & agstrWkID & "' "
	xStr = xStr & "AND 作成日時 = '" & agstrWkDate & "' "
	xStr = xStr & "AND 企業CD = " & agstrKigyoCd & " "
	xStr = xStr & "AND 店舗CD = " & agstrTenpoCd & " "
	xStr = xStr & "AND 数量 <> 0 "
	xStr = xStr & "ORDER BY 表示順,ﾒﾆｭｰCD"
	select case cfMkArraySearchData(xStr,xTemp,agstrHyojiTbl,false)
	case SQL_DATA_NONE
	'予約済みデータの全削除
		xStr = "DELETE FROM I_料理予約 "
		xStr = xStr & "WHERE 企業CD = " & agstrKigyoCd & " "
		xStr = xStr & "AND 店舗CD = " & agstrTenpoCd & " "
		xStr = xStr & "AND 来店日 = '" & agstrYoyakuDate & "' "
		xStr = xStr & "AND 予約番号 = " & agstrYoyakuNum & " "
		objConn.EXECUTE xStr,apintRecCont
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			afDataTouroku = true
		end if
		call cfCloseDatabase
		exit function
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		call cfCloseDatabase
		exit function
	end select
	
	'トランザクション開始
	objConn.BeginTrans
	
	'I_料理予約の削除
	xStr = "DELETE FROM I_料理予約 "
	xStr = xStr & "WHERE 企業CD = " & agstrKigyoCd & " "
	xStr = xStr & "AND 店舗CD = " & agstrTenpoCd & " "
	xStr = xStr & "AND 来店日 = '" & agstrYoyakuDate & "' "
	xStr = xStr & "AND 予約番号 = " & agstrYoyakuNum & " "
	objConn.EXECUTE xStr,apintRecCont
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
		objConn.RollbackTrans
		call cfCloseDatabase
		exit function
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if
	
	for i=0 to ubound(agstrHyojiTbl,2)
		'金額計算
		xTemp = ccur(agstrHyojiTbl(1,i)) * ccur(agstrHyojiTbl(2,i))
		'I_料理予約の登録
		xStr = "INSERT INTO I_料理予約(企業CD,店舗CD,来店日,予約番号,ﾒﾆｭｰ部門CD,ﾒﾆｭｰCD,数量,単価,金額,ﾕｰｻﾞID,更新日付) VALUES ("
		xStr = xStr & agstrKigyoCd & ","
		xStr = xStr & agstrTenpoCd & ","
		xStr = xStr & "'" & agstrYoyakuDate & "',"
		xStr = xStr & agstrYoyakuNum & ","
		xStr = xStr & agstrHyojiTbl(3,i) & ","
		xStr = xStr & agstrHyojiTbl(0,i) & ","
		xStr = xStr & agstrHyojiTbl(1,i) & ","
		xStr = xStr & agstrHyojiTbl(2,i) & ","
		xStr = xStr & xTemp & ","
		xStr = xStr & "'" & xID & "',"
		xStr = xStr & "'" & xNow & "')"
		objConn.EXECUTE xStr,apintRecCont
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
			objConn.RollbackTrans
			call cfCloseDatabase
			exit function
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if
	next
	
	objConn.CommitTrans
	call cfCloseDatabase		'DB接続解除
	
	afDataTouroku = true
End function
%>

<%
Sub MakeHTML()
'************************************************************************
'*  関数名　　: MakeHTML
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/20 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim apblnNextBtn	'ﾎﾞﾀﾝ制御用
Dim apblnBackBtn	'ﾎﾞﾀﾝ制御用
Dim apDataSu		'表示データ数
Dim i
	
	if agstrHyojiTbl(0,0) = "NONE" then
		apDataSu = -1
	else
		apDataSu = ubound(agstrHyojiTbl,2)
	end if
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GI_STYLESHEET %>">
</head>
<script Language="JavaScript">
<!--
//ブラウザの戻るﾎﾞﾀﾝの無効化
history.forward(); 
//起動時処理
function LoadSyori(){
var i;
	<%for i=0 to apDataSu%>
		KingakuKeisan(<%=i%>);
	<%next%>
	parent.fraSyosai.xTuikaIdx = -1;
	for (i=0; i<=<%=MAXTUIKA%>; i++){
		parent.fraSyosai.gTuikaMenuCd[i] = '';
		parent.fraSyosai.gTuikaMenuNm[i] = '';
		parent.fraSyosai.gTuikaTanka[i] = '';
		parent.fraSyosai.gTuikaTankaNm[i] = '';
		parent.fraSyosai.gTuikaSuryo[i] = '';}
	parent.fraSyosai.frmKoushin.BtnShinki.disabled = false;
	parent.fraSyosai.frmKoushin.BtnTouroku.disabled = false;
}
//登録チェック
function ChkTouroku(){
var i;
	for (i=0; i<=<%=apDataSu%>; i++){
		if (csFuncChkSQL(frmChgPage.elements['txtSuryo' + i])==false){return false;}
		if (frmChgPage.elements['txtSuryo' + i].value == ''){
			frmChgPage.elements['txtSuryo' + i].value = 0;}
		if (csFuncChkLength(frmChgPage.elements['txtSuryo' + i],8)==false){return false;}
		if (frmChgPage.elements['hidKingaku' + i].value.length > 8){
			alert("金額が限度を越えています。数量を変更して下さい");
			frmChgPage.elements['txtSuryo' + i].focus();return false;}
		if (csFuncToHankaku(frmChgPage.elements['txtSuryo' + i])==false){return false;}
		if (csFuncIsNumeric2(frmChgPage.elements['txtSuryo' + i],8,0)==false){return false;}
	}
	for (i=0; i<=<%=MAXTUIKA%>; i++){
		if(window.frmChgPage.elements['txtTuikaSuryo' + i]){
			if (csFuncChkSQL(frmChgPage.elements['txtTuikaSuryo' + i])==false){return false;}
			if (frmChgPage.elements['txtTuikaSuryo' + i].value == ''){
				frmChgPage.elements['txtTuikaSuryo' + i].value = 0;}
			if (csFuncChkLength(frmChgPage.elements['txtTuikaSuryo' + i],8)==false){return false;}
			if (frmChgPage.elements['hidTuikaKingaku' + i].value.length > 8){
				alert("金額が限度を越えています。数量を変更して下さい");
				frmChgPage.elements['txtTuikaSuryo' + i].focus();return false;}
			if (csFuncToHankaku(frmChgPage.elements['txtTuikaSuryo' + i])==false){return false;}
			if (csFuncIsNumeric2(frmChgPage.elements['txtTuikaSuryo' + i],8,0)==false){return false;}
		}
	}
	return true;
}
//改ページ
function ChgPage(){
	if(ChkTouroku()==false){return false;}
	frmChgPage.submit();
}
//金額計算
function KingakuKeisan(xIdx){
	switch(xIdx){
		<%for i=0 to apDataSu%>
			case <%=i%>:
			if (csFuncChkSQL(frmChgPage.txtSuryo<%=i%>)==false){return false;}
			if (frmChgPage.txtSuryo<%=i%>.value == ''){
				frmChgPage.txtSuryo<%=i%>.value = 0;}
			if (csFuncIsNumeric2_Blur(frmChgPage.txtSuryo<%=i%>,8,0)==false){return false;}
			xKingaku = eval(frmChgPage.txtSuryo<%=i%>.value) * eval(frmChgPage.hidTanka<%=i%>.value);
			frmChgPage.hidKingaku<%=i%>.value = xKingaku;
			frmChgPage.hidDummy.value = xKingaku;
			cfFormatNumber(frmChgPage.hidDummy,25,0,1,false)
			Kingaku<%=i%>.innerHTML = frmChgPage.hidDummy.value;
			break;
		<%next%>
	}
	GoukeiKeisan();
}
//合計金額計算
function GoukeiKeisan(){
var xGokeiKingaku=0;
	for (i=0; i<=<%=apDataSu%>; i++){
		xGokeiKingaku = eval(xGokeiKingaku) + eval(frmChgPage.elements['hidKingaku' + i].value)
	}
	for (i=0; i<=<%=MAXTUIKA%>; i++){
		xGokeiKingaku = eval(xGokeiKingaku) + eval(frmChgPage.elements['hidTuikaKingaku' + i].value)
	}
	frmChgPage.hidDummy.value = eval(xGokeiKingaku) + eval(<%=agstrGokeiKingaku%>);
	cfFormatNumber(frmChgPage.hidDummy,25,0,1,false)
	parent.fraSyosai.Gokei.innerText = frmChgPage.hidDummy.value;
}
//追加ﾒﾆｭｰ用金額計算
function TuikaKingakuKeisan(xIdx){
	switch(xIdx){
		<%for i=0 to MAXTUIKA%>
			case <%=i%>:
			parent.fraSyosai.gTuikaSuryo[<%=i%>] = frmChgPage.txtTuikaSuryo<%=i%>.value;
			if (csFuncChkSQL(frmChgPage.txtTuikaSuryo<%=i%>)==false){return false;}
			if (frmChgPage.txtTuikaSuryo<%=i%>.value == ''){
				frmChgPage.txtTuikaSuryo<%=i%>.value = 0;}
			if (csFuncIsNumeric2_Blur(frmChgPage.txtTuikaSuryo<%=i%>,8,0)==false){return false;}
			parent.fraSyosai.gTuikaSuryo[<%=i%>] = frmChgPage.txtTuikaSuryo<%=i%>.value;
			xKingaku = eval(frmChgPage.txtTuikaSuryo<%=i%>.value) * eval(frmChgPage.hidTuikaTanka<%=i%>.value);
			frmChgPage.hidTuikaKingaku<%=i%>.value = xKingaku;
			frmChgPage.hidDummy.value = xKingaku;
			cfFormatNumber(frmChgPage.hidDummy,25,0,1,false)
			TuikaKingaku<%=i%>.innerHTML = frmChgPage.hidDummy.value;
			break;
		<%next%>
	}
	GoukeiKeisan();
}

function csFuncIsNumeric2_Blur(txtBox,xNumSeisu,xNumSyosu)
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
			return false;
		}
		if (xValue.charAt(i)=="."){
			xDotChk = xDotChk + 1;
		}
		if (xDotChk==2){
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
		return false;
	}
	xSyosu = eval(xValue.length) - eval(("" + xSeisu).length) - 1
	if (xSyosu>xNumSyosu){
		return false;
	}
	return true;
}
<% call csFuncChkSQL%>
<% call csFuncChkLength%>
<% call csFuncIsNumeric2%>
<% call csFuncToHankaku%>	
//-->
</script>
<%cfFormatNumber()%>
<body Onload="LoadSyori();">
<%
'ページ判定処理
select case agstrResultFlg
case BUTTON_NONE
'初回検索時,残りデータ無しの処理
case BUTTON_BACK
'最後のページのときの処理
	apblnNextBtn = ""
	apblnBackBtn = "<input type=button value='前のデータ' style='HEIGHT:24px; WIDTH:90px' name=btnBack onclick='frmChgPage.hidKensakuHoukou.value=2;ChgPage();'>"
case BUTTON_BOTH
'途中のページのときの処理
	apblnNextBtn = "<input type=button value='次のデータ' style='HEIGHT:24px; WIDTH:90px' name=btnNext onclick='frmChgPage.hidKensakuHoukou.value=1;ChgPage();'>"
	apblnBackBtn = "<input type=button value='前のデータ' style='HEIGHT:24px; WIDTH:90px' name=btnBack onclick='frmChgPage.hidKensakuHoukou.value=2;ChgPage();'>"
case BUTTON_NEXT
'最初のページのときの処理
	apblnNextBtn = "<input type=button value='次のデータ' style='HEIGHT:24px; WIDTH:90px' name=btnNext onclick='frmChgPage.hidKensakuHoukou.value=1;ChgPage();'>"
	apblnBackBtn = ""
end select
%>
<table width=100% height=100% align=center BORDER="0">
<tr><td align=center valign=top>
<table WIDTH=470px ALIGN=center BORDER=0 CELLSPACING=0 CELLPADDING=0>
	<tr>
		<td NOWRAP align=center height=20px valign=middle width="90px">
		<%=apblnBackBtn%></td>
		<td align=center>
		<table WIDTH=295px ALIGN=center BORDER=1 CELLSPACING=1 CELLPADDING=2>
		<tr>
			<td width=100% height=20px align=center bgcolor=<%=GI_TABLE_TITLE%>>
			<font color=white>件数：</font>
			<font color=white><STRONG><% = aglngTotalData %></STRONG></font>
			<font color=white>件（<% = aglngRecNum/HYOUJI_KENSU+1%> / <% = (aglngTotalData+HYOUJI_KENSU-1)\HYOUJI_KENSU %>ページ）</FONT></td></tr></table></td>
		<td NOWRAP align=center height=20px valign=middle width="90px">
		<%=apblnNextBtn%></td>
		<form action="meisai.asp" method="post" name="frmChgPage" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="hidKensakuHoukou">
		<input type="hidden" name="hidWkDate" value="<% = agstrWkDate %>">
		<input type="hidden" name="hidRecNum" value="<% = aglngRecNum %>">
		<input type="hidden" name="hidPhase" value="">
		<input type="hidden" name="selTenpoList" value="<% = agstrTenpoCd %>">
		<input type="hidden" name="hidYoyakuDate" value="<% = agstrYoyakuDate %>">
		<input type="hidden" name="txtYoyakuNum" value="<% = agstrYoyakuNum %>">
</tr></table>

<table WIDTH="470px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = GI_TABLE_BORDERCOLOR %>" bordercolordark="<% = GI_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GI_TABLE_BORDERCOLORLIGHT %>">
<tr HEIGHT="22px" bgcolor="<% = GI_TABLE_TITLE %>" ALIGN="center">
	<td noWrap width="230px">
	<font color="white">ﾒﾆｭｰ</font></td>
	<td noWrap width="70px">
	<font color="white">数量</font></td>
	<td noWrap width="70px">
	<font color="white">単価</font></td>
	<td noWrap width="100px">
	<font color="white">金額</font></td>
</tr>
<%
if agstrHyojiTbl(0,0) <> "NONE" then
	for i=0 to apDataSu
		if agstrHyojiTbl(5,i) = "1" then%>
			<tr HEIGHT="22px" bgcolor="PaleTurquoise">
		<%else%>
			<tr HEIGHT="22px" bgcolor="<% = GI_TABLE_FIELD %>">
		<%end if%>
			<input type="hidden" name="hidMenuCd<%=i%>" value="<% = agstrHyojiTbl(0,i) %>">
			<input type="hidden" name="hidTanka<%=i%>" value="<% = agstrHyojiTbl(3,i) %>">
			<input type="hidden" name="hidKingaku<%=i%>" value="0">
			<input type="hidden" name="hidHyoji<%=i%>" value="<% = agstrHyojiTbl(5,i) %>">
			<td noWrap ALIGN="left"><%= agstrHyojiTbl(1,i) %></td>
			<td noWrap>
			<input name="txtSuryo<%=i%>" style="HEIGHT: 20px; WIDTH:70px; text-align:right" maxlength="8"
			value="<%= agstrHyojiTbl(2,i) %>" onChange="KingakuKeisan(<%=i%>);parent.fraTitle.KakuninFlg=true;"></td>
			<td noWrap ALIGN="right"><%= cfChgKingaku(agstrHyojiTbl(3,i)) %></td>
			<td noWrap ALIGN="right"><font id="Kingaku<%=i%>">　</font></td></tr>
	<%next
end if
for i=0 to MAXTUIKA%>
	<input type="hidden" name="hidTuikaKingaku<%=i%>" value="0">
<%next%>	
<input type="hidden" name="hidKensu" value="<% = apDataSu %>">
<input type="hidden" name="hidTuikaKensu" value="-1">
<input type="hidden" name="hidDummy">
</table>
<div id="AddMenu"></div>
</form>
</td></tr></table>
</body></html>
<%
End Sub
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/20 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim apstrMsg
	
	select case apintMsgCd
	case 2
		apstrMsg = "メニューがひとつも選択されていません"
	case 3
		apstrMsg = "予約番号「" & agstrYoyakuNum & "」のメニュー登録が終了しました"
	case 99
		apstrMsg = "処理がタイムアウトになりました。時間をおいて再度実行してください"
	end select	
	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = GI_StyleSheet %>">
	<script Language="JavaScript">
	<!--
	//ブラウザの戻るﾎﾞﾀﾝの無効化
	history.forward(); 
	function ClearSyosai(){
		parent.fraSyosai.EndSyosai();
	}
	//--></script></head>
	<body onload="ClearSyosai();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
			<center>
			<font color="red"><strong><%=apstrMsg%></strong></font>
			</center></td></tr>
	</table>
	</body>
	
	</html>
	<% 

End sub
%>


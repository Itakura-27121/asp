<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../portal/common/include.asp"-->
<!--#INCLUDE FILE="../portal/common/vbscript.asp"-->
<%
'************************************************************************
'*  ファイル名　  : addressmeisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: アドレス帳結果画面を表示
'*  備考　　　　　: 
'*  更新履歴　　  : 2009/09/01 Rev 9.9.1 新規作成  by Seike
'*　　　　　　　　: 2011/01/26 Rev 11.1.26 iPad/iPhone対応を追加  by 神田
'*　　　　　　　　: Rev 11.8.9 Android端末対応(Includeするﾌｧｲﾙをcommon_t以下に変更) by 神田
'*                : Rev 16.4.4  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 佐藤
'*                : Rev 23.2.15  V2A9-458 請求システムID発行・紐付け機能の開発（s-1203） by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = PORTAL_STYLESHEET %>">
</head>

<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

// 表示ページ選択セレクトボックス変更イベントハンドラ
function afMovePage(apHyoujiKensu,apintPage)
{
	document.nextdata.hidKensakuHoukou.value = 1;
	document.nextdata.hidRcdNumber.value = apHyoujiKensu * (apintPage - 2);
	document.nextdata.submit();
}

function afMovePageMAE(apHyoujiKensu,apintPage)
{	
	document.beforedata.hidKensakuHoukou.value = 2;
	document.beforedata.hidRcdNumber.value = apHyoujiKensu * (apintPage);
	document.beforedata.submit();
}
//-->
</script>

<%
Dim agvalTblData()		'検索結果ユーザデータ
Dim agintRcdNum			'レコードナンバー
Dim agintTotalData		'検索データ総数
Dim agintResultFlg      '検索結果フラグ
Dim agintIndex			'カウンタ

Dim agKeyWord			'引継ぎキーワード
'絞込みチェック
Dim agGkigyoFlg			'引継ぎ外食企業チェックフラグ
Dim agTenpoFlg			'引継ぎ店舗チェックフラグ
Dim agTorihikiFlg		'引継ぎ取引先チェックフラグ
Dim agMekaFlg			'引継ぎメーカチェックフラグ
Dim agEigyoFlg			'引継ぎ営業所チェックフラグ
Dim agUserFlg			'引継ぎユーザチェックフラグ

Dim agHyoziKensu		'表示件数
Dim agKensakuHoho		'検索条件
Dim agShiborikomiFlg	'引継ぎ絞込みチェックフラグ
Dim agSuperUserKbn		'ｽｰﾊﾟｰ管理者区分(0:通常 1:ｽｰﾊﾟｰ)
Dim agstrSQL1			'検索結果SQL(M_ﾕｰｻﾞ用)

	'引継ぎデータをセット

	'表示件数
	if Request("hidHyozikensu") <> "" then
		agHyoziKensu=Request("hidHyozikensu")
	else 
		agHyoziKensu=20
	end if
	
	'検索キーワード
	agKeyWord = Trim(Request("hidKeyword"))
	
	'検索方法
	if Request("hidKensakuHoho") = "" then
		agKensakuHoho = 1
	else
		agKensakuHoho = Request("hidKensakuHoho")
	end if
	
	'絞込み条件
	'外食企業
	if Request("hidSGkigyo") = "1" then
		agGkigyoFlg = 1
	else
		agGkigyoFlg = 0
	end if
	'取引先
	if Request("hidSTorihiki") = "1" then
		agTorihikiFlg = 1
	else
		agTorihikiFlg = 0
	end if
	'メーカー
	if Request("hidSMeka") = "1" then
		agMekaFlg = 1
	else
		agMekaFlg = 0
	end if
	'店舗
	if Request("hidSTenpo") = "1" then
		agTenpoFlg = 1
	else
		agTenpoFlg = 0
	end if
	'営業所
	if Request("hidSEigyo") = "1" then
		agEigyoFlg = 1
	else
		agEigyoFlg = 0
	end if
	'ユーザ
	if Request("hidSUser") = "1" then
		agUserFlg = 1
	else
		agUserFlg = 0
	end if
	
	'絞り込み検索フラグ
	if Request("hidSSentaku") = "1" then
		agShiborikomiFlg = 1
	else
		agShiborikomiFlg = 0
	end if
	'スーパーユーザ
	agSuperUserKbn = Request("hidSuperUser")
	'さらに絞込み用SQL
	agstrSQL1 = Trim(Request("hidSQL1"))
	
	'メイン処理
	call asMain()

    'データベース接続解除
	call cfCloseDatabase
	
Sub asMain()

	'セッションチェック
	If Not cfPortalSessionChk Then Exit Sub

    If (Request("hidKensakuHoukou") = "") Then
        'アクセスログの出力
        Call csWriteAccessLog("会員情報")
    End If 

	'データベース接続
	if not cfConnectDatabase then 
		call csOutputLogTxt(err.number, "asMain(ichiranmeisai.asp):データベース接続エラー " &  err.Description, "Error","MNT")
		asErrorHTML(999)
		exit sub
	end if

	if agShiborikomiFlg = 1 AND (agstrSQL1<>"") then
		'絞込みユーザデータ取得
		if not afGetUserData2 then exit sub
	else
		'ユーザデータ取得
		if not afGetUserData then exit sub	
	end if

    If (Request("hidKensakuHoukou") = "") Then
        'データ取得成功時アクセスログの出力
        Call csWriteAccessLogSuccess("会員情報")
    End If
	
	'検索画面表示
	call asEditHTML()

End Sub
%>

<%
Function afGetUserData()
'************************************************************************
'*  関数名　　: Function afGetUserData() 
'*  版数　　　: 001
'*  機能概要　: ユーザデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/01 Ver 001 版数を001とする  by Seike
'*            : Rev 23.2.15  V2A9-458 請求システムID発行・紐付け機能の開発（s-1203） by 吉村
'************************************************************************
Dim xSql			'SQL文
Dim xIdx			'Index用変数
Dim xKeywordTbl		'キーワードTBL変数
Dim xKeywordNumber	'キーワード数用変数
Dim xOrflg			'Where,or判定用フラグ
Dim xHoho			'検索方法変数

	'空白行でキーワードを区切っておく。
 	xKeywordTbl=split(Replace(agKeyWord,"　"," ")," ")
	'キーワードの数を取り出す。
	xKeywordNumber=ubound(xKeywordTbl)+1
	xIdx=0
	Do until xidx=xKeywordNumber
		xKeywordTbl(xidx) = Replace(xKeywordTbl(xidx),"?","??")
		xKeywordTbl(xidx) = Replace(xKeywordTbl(xidx),"_","?_")
		xKeywordTbl(xidx) = Replace(xKeywordTbl(xidx),"%","?%")
		xIdx=xIdx+1
	loop
	'検索方法の判定
	
	if agKensakuHoho=1 then
		xHoho="OR"
	else
		xHoho="AND"
	end if

	afGetUserData = false

	xSql = ""
	
		xSql = "select * from ( "
		xSql = xSql & "SELECT M_ユーザ.企業CD,M_ユーザ.企業名称,M_ユーザ.店舗CD,M_ユーザ.店舗名称,M_ユーザ.ﾕｰｻﾞID,M_ユーザ.更新日付,0 as 停止ﾌﾗｸﾞ "
		xSql = xSql & " ,M_ユーザ.ユーザ名,M_ユーザ.メールアドレス,M_ユーザ.利用者区分 "
		xSql = xSql & "FROM M_ユーザ "
		xSql = xSql & " INNER JOIN "
		xSql = xSql & " (" & cfGetSqlInlineTable_RelationalClient(Session("ComType"), Session("ComCD"), Session("BrcCD"), 0, 0) & ") AS TBL_取引先 "
		xSql = xSql & " ON  M_ユーザ.企業CD  = TBL_取引先.企業CD "
		xSql = xSql & " AND M_ユーザ.店舗CD  = TBL_取引先.店舗CD "
		xSql = xSql & " AND case when M_ユーザ.利用者区分 = 4 then 3 else M_ユーザ.利用者区分 end = TBL_取引先.企業区分 "
		xSql = xSql & " Where M_ユーザ.Email公開 = case when TBL_取引先.企業CD = " & Session("ComCD")
		Select Case CInt(Session("ComType"))	'ComTypeによって抽出する企業を選択
			Case CInt(CON_HONBU)
				xSql = xSql & " AND 利用者区分 IN (" & CInt(CON_HONBU) & "," & CInt(CON_TENPO) & ")"
			Case CInt(CON_TENPO)
				xSql = xSql & " AND 利用者区分 IN (" & CInt(CON_HONBU) & "," & CInt(CON_TENPO) & ")"
			Case Else
				xSql = xSql & " AND 利用者区分 = " & CInt(Session("ComType"))
		End select
		xSql = xSql & " Then M_ユーザ.Email公開 else 0 end "
		xSql = xSql & " AND isnull(M_ユーザ.SPﾕｰｻﾞ区分,0) = case when M_ユーザ.企業CD = " & Session("ComCD")
		xSql = xSql & " Then isnull(M_ユーザ.SPﾕｰｻﾞ区分,0) else 0 end "
		xSql = xSql & ") as Wk_アドレス帳 "

'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■キーワード検索部■■■■■■■■■■■■■■■■■■■■■■■■■■■■
		'ｷｰﾜｰﾄﾞ入力有り
		if agKeyWord <> "" then
			xOrflg=0
			if agGkigyoFlg<>0 or agTorihikiFlg<>0 or agMekaFlg<>0 or agTenpoFlg<>0 or agEigyoFlg<>0 or agUserFlg<>0 then
				xSql = xSql & " Where ( "
				'外食企業をキーワードで検索
				if agGkigyoFlg<>0 then
				xIdx=0
					Do until xidx=xKeywordNumber
						if trim(xKeywordTbl(xidx)) <> "" then
							if xidx=0 then
								xSql = xSql & " ((Wk_アドレス帳.企業名称 LIKE '%" & xKeywordTbl(xidx) & "%'Escape '?' and 利用者区分 IN (3,4)) "
							else
								xSql = xSql & xHoho & "(Wk_アドレス帳.企業名称 LIKE '%" & xKeywordTbl(xidx) & "%'Escape '?' and 利用者区分 IN (3,4)) "
							end if
						end if
						xIdx=xIdx+1
					loop
					xSql = xSql & ") "
					xOrflg=1
				end if
				'取引先をキーワードで検索
				if agTorihikiFlg<>0 then
					xIdx=0
					if xOrflg=1 then
						xSql = xSql & " or "
					end if
					Do until xidx=xKeywordNumber
						if trim(xKeywordTbl(xidx)) <> "" then
							if xidx=0 then
								xSql = xSql & " ((Wk_アドレス帳.企業名称 LIKE '%" & xKeywordTbl(xidx) & "%'Escape '?' and 利用者区分 = 2) "
							else
								xSql = xSql & xHoho & "(Wk_アドレス帳.企業名称 LIKE '%" & xKeywordTbl(xidx) & "%'Escape '?' and 利用者区分 = 2) "
							end if
						end if
						xIdx=xIdx+1
					loop
					xSql = xSql & ") "
					xOrflg=1
				end if
				'メーカをキーワードで検索
				if agMekaFlg<>0 then
					xIdx=0
					if xOrflg=1 then
						xSql = xSql & " or "
					end if
					Do until xidx=xKeywordNumber
						if trim(xKeywordTbl(xidx)) <> "" then
							if xidx=0 then
								xSql = xSql & " ((Wk_アドレス帳.企業名称 LIKE '%" & xKeywordTbl(xidx) & "%'Escape '?' and 利用者区分 = 6) "
							else
								xSql = xSql & xHoho & "(Wk_アドレス帳.企業名称 LIKE '%" & xKeywordTbl(xidx) & "%'Escape '?' and 利用者区分 = 6) "
							end if
						end if
						xIdx=xIdx+1
					loop
					xSql = xSql & ") "
					xOrflg=1
				end if
				'店舗をキーワードで検索
				if agTenpoFlg<>0 then
					xIdx=0
					if xOrflg=1 then
						xSql = xSql & " or "
					end if
					Do until xidx=xKeywordNumber
						if trim(xKeywordTbl(xidx)) <> "" then
							if xidx=0 then
								xSql = xSql & " ((Wk_アドレス帳.店舗名称 LIKE '%" & xKeywordTbl(xidx) & "%'Escape '?' and 利用者区分 IN (3,4)) "
							else
								xSql = xSql & xHoho & "(Wk_アドレス帳.店舗名称 LIKE '%" & xKeywordTbl(xidx) & "%'Escape '?' and 利用者区分 IN (3,4)) "
							end if
						end if
						xIdx=xIdx+1
					loop
					xSql = xSql & ") "
					xOrflg=1
				end if
				'営業所をキーワードで検索
				if agEigyoFlg<>0 then
					xIdx=0
					if xOrflg=1 then
						xSql = xSql & " or "
					end if

					Do until xidx=xKeywordNumber
						if trim(xKeywordTbl(xidx)) <> "" then
							if xidx=0 then
								xSql = xSql & " ((Wk_アドレス帳.店舗名称 LIKE '%" & xKeywordTbl(xidx) & "%'Escape '?' and 利用者区分 = 2) "
							else
								xSql = xSql & xHoho & "(Wk_アドレス帳.店舗名称 LIKE '%" & xKeywordTbl(xidx) & "%'Escape '?' and 利用者区分 = 2) "
							end if
						end if
						xIdx=xIdx+1
					loop
					xSql = xSql & ") "
					xOrflg=1
				end if
				'ユーザをキーワードで検索
				if agUserFlg<>0 then
					xIdx=0
					if xOrflg=1 then
						xSql = xSql & " or "
					end if

					Do until xidx=xKeywordNumber
						if trim(xKeywordTbl(xidx)) <> "" then
							if xidx=0 then
								xSql = xSql & " ((Wk_アドレス帳.ユーザ名 LIKE '%" & xKeywordTbl(xidx) & "%'Escape '?' or Wk_アドレス帳.ユーザID LIKE '%" & xKeywordTbl(xidx) & "%'Escape '?')"
							else
								xSql = xSql & xHoho & "(Wk_アドレス帳.ユーザ名 LIKE '%" & xKeywordTbl(xidx) & "%'Escape '?' or Wk_アドレス帳.ユーザID LIKE '%" & xKeywordTbl(xidx) & "%'Escape '?')"
							end if
						end if
						xIdx=xIdx+1
					loop
					xSql = xSql & ") "
					xOrflg=1
				end if
				xSql = xSql & ") "
			else
				'さらに絞り込み検索ができるようにダミーのWHEREを用意しておく
				xSql = xSql & " Where 1=1 "
			end if
		else
			'さらに絞り込み検索ができるようにダミーのWHEREを用意しておく
			xSql = xSql & " Where 1=1 "
		end if		
		agstrSQL1 = xSql
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■キーワード検索部end■■■■■■■■■■■■■■■■■■■■■■■■■■■■
	xSql = xSql & " ORDER BY case when Wk_アドレス帳.利用者区分=4 then 3 else Wk_アドレス帳.利用者区分 end,Wk_アドレス帳.企業CD,Wk_アドレス帳.店舗CD,Wk_アドレス帳.ﾕｰｻﾞID"
	'検索開始レコード位置設定
	agintRcdNum = Request("hidRcdNumber")
	'検索データの取得
	agintResultFlg = cfMkSearchTbl(xSql,Request("hidKensakuHoukou"),agHyoziKensu,agintRcdNum,agintTotalData,agvalTblData,false)
	select case agintResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		call asErrorHTML(1)
		exit function
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		call asErrorHTML(2)
		exit function
	case SQL_NG
	'DBエラー時の処理
		call asErrorHTML(99)
		Call csOutputLogTxt(err.number, "afGetUserData(addressmeisai.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
		exit function
	end select

	afGetUserData = true

End Function
%>

<%
Function afGetUserData2()
'************************************************************************
'*  関数名　　: Function afGetUserData2() 
'*  版数　　　: 001
'*  機能概要　: 絞込みユーザデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/01 Ver 001 版数を001とする  by Seike
'************************************************************************
Dim xSql			'SQL文
Dim xIdx			'Index用変数
Dim xKeywordTbl		'キーワードTBL変数
Dim xKeywordNumber	'キーワード数用変数
Dim xOrflg			'Where,or判定用フラグ
Dim xHoho			'検索方法変数

	afGetUserData2 = false

	'空白行でキーワードを区切っておく。
 	xKeywordTbl=split(Replace(agKeyWord,"　"," ")," ")
	'キーワードの数を取り出す。
	xKeywordNumber=ubound(xKeywordTbl)+1
	'検索方法の判定
	xIdx=0
		Do until xidx=xKeywordNumber
			xKeywordTbl(xidx) = Replace(xKeywordTbl(xidx),"?","??")
			xKeywordTbl(xidx) = Replace(xKeywordTbl(xidx),"_","?_")
			xKeywordTbl(xidx) = Replace(xKeywordTbl(xidx),"%","?%")
			xIdx=xIdx+1
		loop
	
	
	
	if agKensakuHoho=1 then
		xHoho="OR"
	else
		xHoho="AND"
	end if
	
	xSql = ""
		if agstrSQL1 = "" then
			if not afGetUserData then exit function
		else
			xSql = agstrSQL1
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■キーワード検索部■■■■■■■■■■■■■■■■■■■■■■■■■■■■
			'ｷｰﾜｰﾄﾞ入力有り
			if agKeyWord <> "" then
				xOrflg=0
				if agGkigyoFlg<>0 or agTorihikiFlg<>0 or agMekaFlg<>0 or agTenpoFlg<>0 or agEigyoFlg<>0 or agUserFlg<>0 then
					xSql = xSql & " AND ( "
					'外食企業をキーワードで検索
					if agGkigyoFlg<>0 then
						xIdx=0
						Do until xidx=xKeywordNumber
							if trim(xKeywordTbl(xidx)) <> "" then
								if xidx=0 then
									xSql = xSql & " ((Wk_アドレス帳.企業名称 LIKE '%" & xKeywordTbl(xidx) & "%' and 利用者区分 IN (3,4)) "
								else
									xSql = xSql & xHoho & "(Wk_アドレス帳.企業名称 LIKE '%" & xKeywordTbl(xidx) & "%' and 利用者区分 IN (3,4)) "
								end if
							end if
							xIdx=xIdx+1
						loop
						xSql = xSql & ") "
						xOrflg=1
					end if
					'取引先をキーワードで検索
					if agTorihikiFlg<>0 then
						xIdx=0
						if xOrflg=1 then
							xSql = xSql & " or "
						end if
						Do until xidx=xKeywordNumber
							if trim(xKeywordTbl(xidx)) <> "" then
								if xidx=0 then
									xSql = xSql & " ((Wk_アドレス帳.企業名称 LIKE '%" & xKeywordTbl(xidx) & "%' and 利用者区分 = 2) "
								else
									xSql = xSql & xHoho & "(Wk_アドレス帳.企業名称 LIKE '%" & xKeywordTbl(xidx) & "%' and 利用者区分 = 2) "
								end if
							end if
							xIdx=xIdx+1
						loop
						xSql = xSql & ") "
						xOrflg=1
					end if
					'メーカをキーワードで検索
					if agMekaFlg<>0 then
						xIdx=0
						if xOrflg=1 then
							xSql = xSql & " or "
						end if
						Do until xidx=xKeywordNumber
							if trim(xKeywordTbl(xidx)) <> "" then
								if xidx=0 then
									xSql = xSql & " ((Wk_アドレス帳.企業名称 LIKE '%" & xKeywordTbl(xidx) & "%' and 利用者区分 = 6) "
								else
									xSql = xSql & xHoho & "(Wk_アドレス帳.企業名称 LIKE '%" & xKeywordTbl(xidx) & "%' and 利用者区分 = 6) "
								end if
							end if
							xIdx=xIdx+1
						loop
						xSql = xSql & ") "
						xOrflg=1
					end if
					'店舗をキーワードで検索
					if agTenpoFlg<>0 then
						xIdx=0
						if xOrflg=1 then
							xSql = xSql & " or "
						end if
						Do until xidx=xKeywordNumber
							if trim(xKeywordTbl(xidx)) <> "" then
								if xidx=0 then
									xSql = xSql & " ((Wk_アドレス帳.店舗名称 LIKE '%" & xKeywordTbl(xidx) & "%' and 利用者区分 IN (3,4)) "
								else
									xSql = xSql & xHoho & "(Wk_アドレス帳.店舗名称 LIKE '%" & xKeywordTbl(xidx) & "%' and 利用者区分 IN (3,4)) "
								end if
							end if
							xIdx=xIdx+1
						loop
						xSql = xSql & ") "
						xOrflg=1
					end if
					'営業所をキーワードで検索
					if agEigyoFlg<>0 then
						xIdx=0
						if xOrflg=1 then
							xSql = xSql & " or "
						end if
						Do until xidx=xKeywordNumber
							if trim(xKeywordTbl(xidx)) <> "" then
								if xidx=0 then
									xSql = xSql & " ((Wk_アドレス帳.店舗名称 LIKE '%" & xKeywordTbl(xidx) & "%' and 利用者区分 = 2) "
								else
									xSql = xSql & xHoho & "(Wk_アドレス帳.店舗名称 LIKE '%" & xKeywordTbl(xidx) & "%' and 利用者区分 = 2) "
								end if
							end if
							xIdx=xIdx+1
						loop
						xSql = xSql & ") "
						xOrflg=1
					end if
					'ユーザをキーワードで検索
					if agUserFlg<>0 then
						xIdx=0
						if xOrflg=1 then
							xSql = xSql & " or "
						end if
						Do until xidx=xKeywordNumber
							if trim(xKeywordTbl(xidx)) <> "" then
								if xidx=0 then
									xSql = xSql & " ((Wk_アドレス帳.ユーザ名 LIKE '%" & xKeywordTbl(xidx) & "%' or Wk_アドレス帳.ユーザID LIKE '%" & xKeywordTbl(xidx) & "%') "
								else
									xSql = xSql & xHoho & "(Wk_アドレス帳.ユーザ名 LIKE '%" & xKeywordTbl(xidx) & "%' or Wk_アドレス帳.ユーザID LIKE '%" & xKeywordTbl(xidx) & "%') "
								end if
							end if
							xIdx=xIdx+1
						loop
						xSql = xSql & ") "
						xOrflg=1
					end if
				xSql = xSql & " ) "
				end if
			end if		
		end if
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■キーワード検索部end■■■■■■■■■■■■■■■■■■■■■■■■■■■■
	xSql = xSql & " ORDER BY case when Wk_アドレス帳.利用者区分=4 then 3 else Wk_アドレス帳.利用者区分 end,Wk_アドレス帳.企業CD,Wk_アドレス帳.店舗CD,Wk_アドレス帳.ﾕｰｻﾞID"
	'検索開始レコード位置設定
	agintRcdNum = Request("hidRcdNumber")
	'検索データの取得
	agintResultFlg = cfMkSearchTbl(xSql,Request("hidKensakuHoukou"),agHyoziKensu,agintRcdNum,agintTotalData,agvalTblData,false)
	select case agintResultFlg
		case SQL_DATA_NONE
		'データ無し処理
			call asErrorHTML(1)
			exit function
		case SQL_DATA_DEL
		'他ユーザからのデータ削除時の処理
			call asErrorHTML(2)
			exit function
		case SQL_NG
		'DBエラー時の処理
			call asErrorHTML(99)
			Call csOutputLogTxt(err.number, "afGetUserData2(ichiranmeisai.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
			exit function
	end select

	afGetUserData2 = true

End Function
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索画面表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/01 Ver 001 版数を001とする  by Seike
'************************************************************************
Dim xCnt1		'表示中の開始レコード
Dim xCnt2		'表示中の終了レコード
Dim xPagelast	'最終ページ数
Dim xidx		'Index用変数

'最終ページ数を単純計算
xPagelast=(agintTotalData/agHyoziKensu)

'少数部での切り上げ処理
xPagelast=Fix((xPagelast + (9 * (10 ^ (-1 * (0 + 1))))) * (10 ^ 0)) / (10 ^ 0)
	'表示する最初のレコード番号
	xCnt1 = agintRcdNum + 1
	'表示する最後のレコード番号
	xCnt2 = agintRcdNum + agHyoziKensu
	'トータルレコードが表示件数より少ない時
	if agintTotalData < xCnt2 then
		xCnt2 = agintTotalData
	end if

%>

<%'■hidSQL保存用フォーム■%>
<form name="hidSQLHolder">
	<input type="hidden" name="hidSQL1" value="<%=agstrSQL1%>">
</form>
<%'■明細のヘッダー部■%>
<table cellspacing="0" cellpadding="0" border="0" align="left" width="750px" height="100%">	
	<tr height="20px">
		<td>
			<table border="0" align="left" width="750px">
				<tr>
					<td align="left" valign="bottom">&nbsp;<%=agintTotalData%>件(<%=xCnt1%>～<%=xCnt2%>件表示)</td>
				</tr>
			</table>
		</td>
	</tr>
	<tr  height="40px">
		<td>
			<table cellspacing="0" cellpadding="0" border="0" align="left" width="750px">	
				<tr valign="bottom">
					<%'■現在ページと総ページの関係によりHTMLを変更(afGetUserData内で判定)■%>
					<%if agintResultFlg = BUTTON_BOTH or agintResultFlg = BUTTON_BACK then%>
					<td align="left" width="15%"><a href="javascript:beforedata.submit();">前の<%=agHyoziKensu%>件</a></td>
					<%else%>
					<td align="left" width="15%"></td>
					<%end if%>
					<%if agintResultFlg <> BUTTON_NONE then%>
					<TD width=40% >
						<TABLE width=100%>
								<TR>		
									<TD align="right">
										件数：
										<STRONG><% = agintTotalData %></STRONG></FONT>
										件　(
										<% if agintResultFlg <> BUTTON_BACK then%>
										<select name="selxPagefirst" onChange="javascript:afMovePage(<%=agHyoziKensu%>,this.value);">
										<%else%>
										<select name="selxPagefirst" onChange="javascript:afMovePageMAE(<%=agHyoziKensu%>,this.value);">
										<%end if%>
									<%	For xidx = 1 To CLng((CLng(agintTotalData) + agHyoziKensu - 1) \ agHyoziKensu) 
											If xidx = CLng(agintRcdNum / agHyoziKensu + 1) Then	
									%>			<option value="<%=xidx%>" selected><%=xidx%></option>
									<%		Else %>
												<option value="<%=xidx%>"><%=xidx%></option>
									<%		End If %>
									<%	Next %>
										</select> / <% = (Clng(agintTotalData)+agHyoziKensu-1)\agHyoziKensu %>ページ）
									</TD>
								</TR>	
						</TABLE>	
					</TD>
					<%else%>
					<TD width=40% align=center></TD>
					<%end if%>
					<%if agintResultFlg =BUTTON_BOTH or agintResultFlg = BUTTON_NEXT then%>
					<td align="right" width="15%">&nbsp;&nbsp;&nbsp;<a href="javascript:nextdata.submit();">次の<%=agHyoziKensu%>件</a></td>
					<%else%>
					<td align="left" width="15%"></td>
					<%end if%>
				</tr>
			</table>
		</td>
	</tr>
		<%
		'検索結果データ表示
		Call asKekkaTbl
		if agintResultFlg =BUTTON_BOTH or agintResultFlg = BUTTON_BACK then
			Call asEditBack
		end if
		if agintResultFlg = BUTTON_BOTH or agintResultFlg = BUTTON_NEXT then
			Call asEditNext
		end if
%>
</table>
</body>
</html>
<%
End Sub
%>

<%
Sub asKekkaTbl()
'************************************************************************
'*  関数名　　: Sub KekkaTbl()
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/01 Ver 001 版数を001とする  by Seike
'************************************************************************
'定数
Const IchiranHeadColor = "#ffcc00"		'一覧見出し行の背景色
Const IchiranLineColor1 = "#fafad2"		'一覧行の背景色(偶数行)
Const IchiranLineColor2 = "#ffe4b5"		'一覧行の背景色(奇数行)
Const IchiranStopColor1 = "#cccccc"		'一覧行の背景色(利用停止偶数行)
Const IchiranStopColor2 = "#b2b2b2"		'一覧行の背景色(利用停止奇数行)
'変数
Dim apintIndex							'Index用変数					
Dim xChecked							'Chkbox用変数

%>
	<%'■ヘッダー部(固定)■%>
	<tr  height="22px">
		<td>
			<table width="750px">
				<tr bgcolor="<%=IchiranHeadColor%>" height="22px">
					<th width="200px" nowrap>企業／取引先／メーカー名称</th>
					<th width="150px" nowrap>店舗／営業所名称</th>
					<th width="100px" nowrap>会員様コード</th>
					<th width="100px" nowrap>ユーザ名</th>
					<th width="170px" nowrap>メールアドレス</th>
				</tr>
			</table>
		</td>
	</tr>
	<%'■データ部(可変)■%>
	<tr>
		<td valign="top">
		<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
		<!--ﾀﾌﾞﾚｯﾄ・ｽﾏｰﾄﾌｫﾝ端末以外は、ｽｸﾛｰﾙさせる-->
			<div style="height:100%;overflow-y:auto;">
		<%End If%>
				<table width="750px">
					<%
					apintIndex = 0
					'表示するデータ部でループ
					Do until apintIndex> ubound(agvalTblData,2)
						xChecked = ""
					%>
						<%'■1行ごとに色を変更(利用停止ﾕｰｻﾞ加味)■%>
						<% if apintIndex mod 2 = 1 then %>
							<% if agvalTblData(6,apintIndex) = "0" then %>
							<tr bgcolor="<%=IchiranLineColor1%>" height="22px">
							<% else %>
							<tr bgcolor="<%=IchiranStopColor1%>" height="22px">
							<% end if %>
						<% else %>
							<% if agvalTblData(6,apintIndex) = "0" then %>
							<tr bgcolor="<%=IchiranLineColor2%>" height="22px">
							<% else %>
							<tr bgcolor="<%=IchiranStopColor2%>" height="22px">
							<% end if %>
						<% end if %>
							<%'■表示対象別に処理■%>
							<td width="200px" nowrap><%=agvalTblData(1,apintIndex)%></td>
							<td width="150px" nowrap><%=agvalTblData(3,apintIndex)%></td>
							<td width="100px" nowrap><%=agvalTblData(4,apintIndex)%></td>
							<td width="100px" nowrap><%=agvalTblData(7,apintIndex)%></td>
							<td width="170px" nowrap style="word-break:break-all;"><A href="mailto:<%=agvalTblData(8,apintIndex)%>"><%=agvalTblData(8,apintIndex)%></td>
							<form action="meisai.asp" method="POST" name="frmMeisai<%=apintIndex%>" target="_parent">
								<input type="hidden" name="hidUserID" value="<%=agvalTblData(4,apintIndex)%>">
								<input type="hidden" name="hidKigyoCD" value="<%=agvalTblData(0,apintIndex)%>">
								<input type="hidden" name="hidTenpoCD" value="<%=agvalTblData(2,apintIndex)%>">
								<input type="hidden" name="hidSiyoKbn" value="<%=agvalTblData(6,apintIndex)%>">
								<input type="hidden" name="hidKeyword" value="<%=Request("hidKeyword")%>">
								<input type="hidden" name="hidSKigyo" value="<%=Request("hidSKigyo")%>">
								<input type="hidden" name="hidSSentaku" value="<%=Request("hidSSentaku")%>">
								<input type="hidden" name="hidKensakuJoken" value="<%=Request("hidKensakuJoken")%>">
								<input type="hidden" name="hidSuperUser" value="<%=Request("hidSuperUser")%>">
								<input type="hidden" name="hidHyozikensu" value="<%=Request("hidHyozikensu")%>">
								<input type="hidden" name="hidKensakuHoho" value="<%=Request("hidKensakuHoho")%>">
								<input type="hidden" name="hidSGkigyo" value="<%=Request("hidSGkigyo")%>">
								<input type="hidden" name="hidSTorihiki" value="<%=Request("hidSTorihiki")%>">
								<input type="hidden" name="hidSMeka" value="<%=Request("hidSMeka")%>">			
								<input type="hidden" name="hidSTenpo" value="<%=Request("hidSTenpo")%>">
								<input type="hidden" name="hidSEigyo" value="<%=Request("hidSEigyo")%>">
								<input type="hidden" name="hidSUser" value="<%=Request("hidSUser")%>">
							</form> 
						</tr>
						<%
						apintIndex = apintIndex + 1
					Loop
					%>
				    </tr>
				</table>
		<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
			</div>
		<%End If%>
		</td>
	</tr>
<%
end sub
%>

<%
Sub asEditBack()
'************************************************************************
'*  関数名　　: asEditBack 
'*  版数　　　: 001
'*  機能概要　: 前へリンク押下
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/01 Ver 001 版数を001とする  by Seike
'************************************************************************
Dim xIdx

	'変数渡し用のフォーム作成
%>
	<form action="addressmeisai.asp?hidSuperUser=<%=agSuperUserKbn%>" method="post" name="beforedata" target="fraMeisai">
		<input type="hidden" name="hidKensakuHoukou" value="2">
		<input type="hidden" name="hidRcdNumber" value="<%=agintRcdNum%>">
		<input type="hidden" name="selHyoujiKensuList" value="<%=Request("selHyoujiKensuList")%>">
		<input type="hidden" name="hidKeyword" value="<%=agKeyWord%>">
		<input type="hidden" name="hidKensakuHoho" value="<%=agKensakuHoho%>">
		<input type="hidden" name="hidSGkigyo" value="<%=agGkigyoFlg%>">
		<input type="hidden" name="hidSTorihiki" value="<%=agTorihikiFlg%>">
		<input type="hidden" name="hidSMeka" value="<%=agMekaFlg%>">
		<input type="hidden" name="hidSTenpo" value="<%=agTenpoFlg%>">
		<input type="hidden" name="hidSEigyo" value="<%=agEigyoFlg%>">
		<input type="hidden" name="hidSUser" value="<%=agUserFlg%>">
		<input type="hidden" name="hidSSentaku" value="<%=agShiborikomiFlg%>">
		<input type="hidden" name="hidKensakuJoken">
		<input type="hidden" name="hidSuperUser" value="<%=agSuperUserKbn%>">	
		<input type="hidden" name="hidSQL1" value="<%=agstrSQL1%>">
		<input type="hidden" name="hidHyozikensu" value="<%=agHyoziKensu%>">
	</form>
<%
End Sub
%>

<%
Sub asEditNext()
'************************************************************************
'*  関数名　　: asEditNext 
'*  版数　　　: 001
'*  機能概要　: 次へリンク押下
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/01 Ver 001 版数を001とする  by Seike
'************************************************************************
Dim xIdx

	'変数渡し用のフォーム作成
%>
	<form action="addressmeisai.asp?hidSuperUser=<%=agSuperUserKbn%>" method="post" name="nextdata" target="fraMeisai">
	
		<input type="hidden" name="hidKensakuHoukou" value="1">
		<input type="hidden" name="hidRcdNumber" value="<%=agintRcdNum%>">
		<input type="hidden" name="selHyoujiKensuList" value="<%=Request("selHyoujiKensuList")%>">
		<input type="hidden" name="hidKeyword" value="<%=agKeyWord%>">
		<input type="hidden" name="hidKensakuHoho" value="<%=agKensakuHoho%>">
		<input type="hidden" name="hidSGkigyo" value="<%=agGkigyoFlg%>">
		<input type="hidden" name="hidSTorihiki" value="<%=agTorihikiFlg%>">
		<input type="hidden" name="hidSMeka" value="<%=agMekaFlg%>">
		<input type="hidden" name="hidSTenpo" value="<%=agTenpoFlg%>">
		<input type="hidden" name="hidSEigyo" value="<%=agEigyoFlg%>">
		<input type="hidden" name="hidSUser" value="<%=agUserFlg%>">
		<input type="hidden" name="hidSSentaku" value="<%=agShiborikomiFlg%>">
		<input type="hidden" name="hidKensakuJoken">
		<input type="hidden" name="hidSuperUser" value="<%=agSuperUserKbn%>">
		<input type="hidden" name="hidSQL1" value="<%=agstrSQL1%>">
		<input type="hidden" name="hidHyozikensu" value="<%=agHyoziKensu%>">
	</form>
<%
End Sub
%>

<%
Sub asErrorHTML(apintErrCD)
'************************************************************************
'*  関数名　　: asErrorHTML 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/01 Ver 001 版数を001とする  by Seike
'************************************************************************
	'HTML作成
%>
<body>
	<center>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" height="90%" width="400px">
			<tr align="left">
				<td>
					<% select case apintErrCD %>
						<% case "1" %>
							<strong><font color="red">検索データはありませんでした</font></strong>
						<% case "2" %>
							<strong><font color="red">他のユーザによりデータが削除されています</font></strong>
						<% case "99" %>
							<strong><font color="red">データベースエラー(管理者に問い合わせてください)</font></strong>
					<% end select %>
				</td>
			</tr>
		</table>
	</center>
</body>
</html>
<%
End sub
%>
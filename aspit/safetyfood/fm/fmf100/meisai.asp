<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : 明細画面表示
'*  備考        :
'*  更新履歴    : Rev 9.11.4   新規作成  by Seike
'*              : Rev 10.7.12  hidden項目追加　by 神田
'*              : Rev 22.1.12  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'*              : Rev 22.6.8   V2A9-278 食の安心情報サービス　アレルゲン項目追加対応（s-1128）by 横尾
'************************************************************************
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>商品情報条件設定</title>
<style>
#containerSearch {
	position: absolute;
	top: 0;
	left: 0;
	width: calc(100% - 714px);
	height: calc(100% - 2px);
	overflow: hidden;
}
#containerSelect {
	position: absolute;
	top: 0;
	left: calc(100% - 714px);
	width: 355px;
	height: calc(100% - 2px);
	overflow: hidden;
}
#containerUpdate {
	position: absolute;
	top: 0;
	left: calc(100% - 357px);
	width: 355px;
	height: calc(100% - 2px);
	overflow: hidden;
}
iframe {
	border-left: 1px solid gray;
	border-right: 1px solid gray;
	height: 100%;
	width: 100%;
	overflow: hidden;
}
</style>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
</head>
<%'↓文字化け対策のためheadタグ以下でinclude%>
<!--#INCLUDE FILE="vbscriptConst.asp" -->
<%
	Dim agstrItemInfo()		'商品情報テーブル
	Dim agstrItemNumber		'商品情報テーブルカテゴリー数
	Dim agstrITFInfo()		'ITF情報テーブル
	Dim agstrITFNumber		'ITF情報テーブルカテゴリー数
	Dim apstrResult			'結果格納
	Dim xSQL				'SQL文
	Dim xTempCnt		    'テンプレートカウント
	Dim xTempTbl()	        'テンプレートTbl
	Dim xIdx				'Index用変数
	Dim CreateData			'作成日時
	Dim xHikoukaiShoritbl	'非公開制御処理テーブル
	Dim xFckbn				'FC区分
	Dim xTorihikiCD			'取引先CD
	Dim xTorihikikbn		'取引先区分
	
'メイン 
call main

sub main()

	'セッションチェック
	if not cfSessionChk then exit sub
	'★ダウンロードパターン用明細へ偏移★
	if Request("radioKensaku")="2"then
		call MainDLpattern
	end if
	
	'■DB接続■
	if cfConnectDatabase = false then
		Call csOutputLogTxt(err.number, "main(meisai.asp):" & err.Description & "接続ｴﾗｰ", "Error","fmf100")
		call asDisplayMsg(99)
		exit Sub
	end if

	'■初期処理時■
	if Request("InsertComplete")=""then
		'★非公開制御★
		if Request("radioKensaku")="1"then
			if Request("hidShoriTblflg") ="" then
				xHikoukaiShoritbl = "0"							'非公開項目
			else
				xHikoukaiShoritbl = Request("hidShoriTblflg")	'非公開商品
			end if
			'■非公開制御用ワーク作成■
			if afMakeWkHikoukai = false then
				call asDisplayMsg(99)	'■DBエラーメッセージ■
				call cfCloseDatabase
				exit sub
			end if
			'■HTML作成■
			call MakeHTMLHikoukai
		'★必須項目設定★
		else
			'■必須項目用ワークを作成する■
			if afMakeWkHissu = false then
				call asDisplayMsg(99)	'■DBエラーメッセージ■
				call cfCloseDatabase
			end if
			'■HTML作成■
			call MakeHTMLHissu
		end if
	'■登録処理■
	else
		'★必須項目設定★
		if Request("InsertComplete")="0"then
			'■照会画面用のWkの作成■
			if Request("hidShokaiflg") = "2" then
				if afMakeShokaiWk = false then
					call asDisplayMsg(99)
					call cfCloseDatabase
				end if
			'■マスタ登録■
			else
				if afInsertMasterTblHissu =false then
					call asDisplayMsg(99)
					call cfCloseDatabase
				end if
			end if
		'★非公開制御★
		elseif Request("InsertComplete")="1"then
			'■マスタ登録■
			if afInsertMasterHikoukaiTbl = false then
				call asDisplayMsg(99)
				call cfCloseDatabase
			end if
		end if
	end if
	
	call cfCloseDatabase
	
end sub

'▼						機能1	必須項目設定					▼
Sub MakeHTMLHissu()
'************************************************************************
'*  関数名      : Sub MakeHTMLHissu() 
'*  機能概要    : 必須項目用フレームセット
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2009/11/4 Rev 9.11.4 新規作成  by Seike
'*              : Rev 22.1.12  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
%>		
<body onload="frmSearchItem.submit(),frmSelectItem.submit(),frmUpdateItem.submit();">
	<%'■サーチアイテムへの値渡し■%>
	<form action="search_item.asp" method="POST" name="frmSearchItem" target="frasearch_item">
		<%'■必要基本情報を渡す■%>
		<input type="hidden" name="hidShokaiflg" value="<%=Request("hidShokaiflg")%>">
		<input type="hidden" name="hidCreateData" value="<%=CreateData%>">
		<input type="hidden" name="hidStartflg" value="<%=1%>">
		<input type="hidden" name="hidShoriTblflg" value="<%=0%>">
		<%'■照会画面一時設定用■%>
		<input type="hidden" name="hidTorihikiCD" value="<%=xTorihikiCD%>">
		<input type="hidden" name="hidTorihikikbn" value="<%=xTorihikikbn%>">
		<%'■取得したカテゴリを渡す■%>
		<%for xIdx=0 to agstrItemNumber-1%>
		<input type="hidden" name="hidItem" value="<%=agstrItemInfo(1,xIdx)%>" >
		<%next%>
		<%for xIdx=0 to agstrITFNumber-1%>
		<input type="hidden" name="hidITF" value="<%=agstrITFInfo(1,xIdx)%>" >
		<%next%>
		<%'■検索条件を渡す■'%>
		<input type="hidden" name="hidKensakuJouken" value="<%=Request("radioKensaku")%>" >
	</form>
	
	<form action="select_item.asp" method="POST" name="frmSelectItem" target="fraselect_item">
		<%'■必要基本情報を渡す■%>
		<input type="hidden" name="hidShokaiflg" value="<%=Request("hidShokaiflg")%>">
		<input type="hidden" name="hidCreateData" value="<%=CreateData%>">
		<input type="hidden" name="hidStartflg" value="<%=1%>">
		<input type="hidden" name="hidShoriTblflg" value="<%=0%>">
		<%'■照会画面一時設定用■%>
		<input type="hidden" name="hidTorihikiCD" value="<%=xTorihikiCD%>">
		<input type="hidden" name="hidTorihikikbn" value="<%=xTorihikikbn%>">
		<%'■取得したカテゴリを渡す■%>
		<%for xIdx=0 to agstrItemNumber-1%>
		<input type="hidden" name="hidItem" value="<%=agstrItemInfo(1,xIdx)%>" >
		<%next%>
		<%for xIdx=0 to agstrITFNumber-1%>
		<input type="hidden" name="hidITF" value="<%=agstrITFInfo(1,xIdx)%>" >
		<%next%>
		<input type="hidden" name="hidNaiyaku"		value="0">
		<input type="hidden" name="hidImgfile"		value="0">
		<%'■検索条件を渡す■'%>
		<input type="hidden" name="hidKensakuJouken" value="<%=Request("radioKensaku")%>" >
	</form>
	
	<%'■アップデートアイテムへの値渡し■%>
	<form action="update_item.asp" method="POST" name="frmUpdateItem" target="fraupdate_item">
		<%'■必要基本情報を渡す■%>
		<input type="hidden" name="hidShokaiflg" value="<%=Request("hidShokaiflg")%>">
		<input type="hidden" name="hidCreateData" value="<%=CreateData%>">
		<input type="hidden" name="hidStartflg" value="<%=1%>">
		<input type="hidden" name="hidShoriTblflg" value="<%=0%>">
		<%'■照会画面一時設定用■%>
		<input type="hidden" name="hidTorihikiCD" value="<%=xTorihikiCD%>">
		<input type="hidden" name="hidTorihikikbn" value="<%=xTorihikikbn%>">
		<%'■取得したカテゴリを渡す■%>
		<%for xIdx=0 to agstrItemNumber-1%>
		<input type="hidden" name="hidItem" value="<%=agstrItemInfo(1,xIdx)%>" >
		<%next%>
		<%for xIdx=0 to agstrITFNumber-1%>
		<input type="hidden" name="hidITF" value="<%=agstrITFInfo(1,xIdx)%>" >
		<%next%>
		<input type="hidden" name="hidNaiyaku"		value="0">
		<input type="hidden" name="hidImgfile"		value="0">
		<%'■検索条件を渡す■'%>
		<input type="hidden" name="hidKensakuJouken" value="<%=Request("radioKensaku")%>" >
	</form>
    <div id="containerSearch">
        <iframe name="frasearch_item" src="../null.asp"></iframe>
    </div>
    <div id="containerSelect">
        <iframe name="fraselect_item" src="../null.asp"></iframe>
    </div>
    <div id="containerUpdate">
        <iframe name="fraupdate_item" src="../null.asp"></iframe>
    </div>
</body>
</html>
<%
end sub
%>

<%
function afMakeWkHissu
'************************************************************************
'*  関数名　　: function afMakeWkHissu() 
'*  版数　　　: 001
'*  機能概要　: 必須項目設定用Wkの作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/11/4 Rev 9.11.4 新規作成  by Seike
'************************************************************************

	afMakeWkHissu = false

	'通常処理(作成時間が渡されていない時)
	if Request("hidCreateData")="" then
		'ワーク作成開始時間保管
		CreateData = cfSetDatetime()
		'ワークを削除する
		xSql = "		DELETE	WM_FDB商品情報条件設定_項目設定 "
		xSql = xSql	& "	WHERE	SessionID	='" &	Session.SessionID & "'"
		xSql = xSql	& "	AND		作成日時	='"	&	CreateData	&	"'"
		objConn.execute xSQL
		'M_FDB商品情報条件設定_必須項目が存在するかチェック
		xSql = " SELECT 企業区分,企業CD "
		xSql = xSql & " FROM M_FDB商品情報条件設定_必須項目 "
		xSql = xSql	& " WHERE 企業CD = " & Session("wk_ComCD")
		'店舗の時は本部として登録されている。
		if Session("wk_ComType") = 4 then
			xSql = xSql	& " AND 企業区分 = 3"
		else
			xSql = xSql	& " AND 企業区分 = " & Session("wk_ComType")
		end if
		objRS.Open xSql,objConn
		if not objRS.EOF then
		'存在する場合はM_FDB商品情報条件設定_必須項目から選択フラグ取得
			xSql =			" INSERT INTO WM_FDB商品情報条件設定_項目設定 "
			xSql = xSql &	" (SESSIONID,作成日時,マスタ識別CD,項目連番,表示順,項目名,常時表示フラグ,表示フラグ,選択フラグ,注釈ポップアップフラグ,照会フラグ)"
			xSql = xSql	&	" SELECT '"
			xSql = xSql	&		Session.SessionID & "' AS SESSIONID "
			xSql = xSql	&	" ,	'"	& CreateData	& "' AS 作成日時 "
			xSql = xSql	&	" ,	M_FDBマスタ項目名管理.マスタ識別CD "
			xSql = xSql	&	" ,	M_FDBマスタ項目名管理.項目連番 "
			xSql = xSql	&	" ,	M_FDBマスタ項目名管理.表示順 "
			xSql = xSql	&	" ,	M_FDBマスタ項目名管理.項目名 "
			xSql = xSql	&	" , "
			'元々キーである項目は常時表示フラグ1
			for xIdx=0 To Ubound(agarrDiaplayItemName)
				xSql = xSql	&	" 	CASE WHEN 項目名 = '" & agarrDiaplayItemName(xIdx)& "' THEN 1 ELSE "
			next
			xSql = xSql	&	"	0 "
			for xIdx=0 To Ubound(agarrDiaplayItemName)
				xSql = xSql	&	" END "
			next
			xSql = xSql	&	" AS 常時表示フラグ "
			xSql = xSql	&	" ,	0 AS 表示フラグ"
			xSql = xSql	&	" ,	CASE WHEN M_FDB商品情報条件設定_必須項目.項目連番 IS NULL THEN 0 ELSE 1 END AS 選択フラグ"
			xSql = xSql	&	" ,	CASE WHEN (注釈_ポップアップ = '' OR 注釈_ポップアップ IS NULL) THEN 0 ELSE 1 END AS 注釈ポップアップフラグ"
			xSql = xSql	&	" ,	0 AS 照会フラグ"
            xSql = xSql & "  FROM (SELECT *"
	        xSql = xSql & "          FROM M_FDBﾏｽﾀ項目名管理 "
	        xSql = xSql & "         UNION ALL "
	        xSql = xSql & "        SELECT *"
	        xSql = xSql & "          FROM M_FDBﾏｽﾀ項目名管理_特定ﾕｰｻﾞ専用 "
	        xSql = xSql & "         WHERE EXISTS"
	        xSql = xSql & "               (SELECT *"
	        xSql = xSql & "                  FROM MNT_FDB特定ﾕｰｻﾞ"
	        xSql = xSql & "                 WHERE 利用者区分 = " & CStr(SESSION("wk_ComType"))
	        xSql = xSql & "                   AND 企業CD = " & CStr(SESSION("wk_ComCD"))
	        xSql = xSql & "               )"
	        xSql = xSql & "       ) AS M_FDBﾏｽﾀ項目名管理"			
			xSql = xSql	&	" LEFT JOIN M_FDB商品情報条件設定_必須項目 "
			xSql = xSql	&	" ON  M_FDB商品情報条件設定_必須項目.マスタ識別CD = M_FDBマスタ項目名管理.マスタ識別CD "
			xSql = xSql	&	" AND M_FDB商品情報条件設定_必須項目.項目連番 = M_FDBマスタ項目名管理.項目連番 "
			xSql = xSql	& " AND 企業CD = " & Session("wk_ComCD")
			if Session("wk_ComType") = 4 then
				xSql = xSql	& " AND 企業区分 = 3"
			else
				xSql = xSql	& " AND 企業区分 = " & Session("wk_ComType")
			end if
			objConn.execute xSQL
		'存在しない場合は全項目を選択フラグ0で取得
		else
			xSql =			" INSERT INTO WM_FDB商品情報条件設定_項目設定 "
			xSql = xSql &	" (SESSIONID,作成日時,マスタ識別CD,項目連番,項目名,表示順,常時表示フラグ,表示フラグ,選択フラグ,注釈ポップアップフラグ,照会フラグ)"
			xSql = xSql	&	" SELECT '"
			xSql = xSql	&		Session.SessionID & "' AS SESSIONID "
			xSql = xSql	&	" ,	'"	& CreateData	& "' AS 作成日時 "
			xSql = xSql	&	" ,	マスタ識別CD "
			xSql = xSql	&	" ,	項目連番 "
			xSql = xSql	&	" ,	項目名 "
			xSql = xSql	&	" ,	表示順 "
			xSql = xSql	&	" , "
			'元々キーである項目は常時表示フラグ1
			for xIdx=0 To Ubound(agarrDiaplayItemName)
				xSql = xSql	&	" 	CASE WHEN 項目名 = '" & agarrDiaplayItemName(xIdx)& "' THEN 1 ELSE "
			next
			xSql = xSql	&	"	0 "
			for xIdx=0 To Ubound(agarrDiaplayItemName)
				xSql = xSql	&	" END "
			next
			xSql = xSql	&	" AS 常時表示フラグ "
			xSql = xSql	&	" ,	0 AS 表示フラグ"
			xSql = xSql	&	" ,	0 AS 選択フラグ"
			xSql = xSql	&	" ,	CASE WHEN (注釈_ポップアップ = '' OR 注釈_ポップアップ IS NULL) THEN 0 ELSE 1 END AS 注釈ポップアップフラグ"
			xSql = xSql	&	" ,	0 AS 照会フラグ"
            xSql = xSql & "  FROM (SELECT *"
	        xSql = xSql & "          FROM M_FDBﾏｽﾀ項目名管理 "
	        xSql = xSql & "         UNION ALL "
	        xSql = xSql & "        SELECT *"
	        xSql = xSql & "          FROM M_FDBﾏｽﾀ項目名管理_特定ﾕｰｻﾞ専用 "
	        xSql = xSql & "         WHERE EXISTS"
	        xSql = xSql & "               (SELECT *"
	        xSql = xSql & "                  FROM MNT_FDB特定ﾕｰｻﾞ"
	        xSql = xSql & "                 WHERE 利用者区分 = " & CStr(SESSION("wk_ComType"))
	        xSql = xSql & "                   AND 企業CD = " & CStr(SESSION("wk_ComCD"))
	        xSql = xSql & "               )"
	        xSql = xSql & "       ) AS M_FDBﾏｽﾀ項目名管理"	
			objConn.execute xSQL
		end if
		If ERR.NUMBER = 0 Then
		Else
		'ｴﾗｰﾛｸﾞ
			Call csOutputLogTxt(err.number, "afMakeWkHissu(meisai.asp):" & err.Description & "【SQL】" & xSQL, "Error","fmf100")
			exit function
		End If
		'レコードクローズ(cfMkArraySearchDataで使用するため)
		objRS.Close
	else
		'照会画面から偏移時
		CreateData = Request("hidCreateData")
		'■照会フラグが2ならあらたにwk作成■
		if Request("hidShokaiflg") ="2" then
			'□■　wkデータ消去　■□
			xSql = " DELETE WM_FDB商品情報条件設定_項目設定 "
			xSql = xSql	&	" WHERE SESSIONID ='" & Session.SessionID & "'"
			xSql = xSql	&	" AND   作成日時 = '" & Request("hidCreateData") & "'"
			xSql = xSql	&	" AND   照会フラグ = 0 "
			objConn.execute xSQL
			If ERR.NUMBER = 0 Then
			Else
			'ｴﾗｰﾛｸﾞ
				Call csOutputLogTxt(err.number, "afMakeWkHissu(meisai.asp):" & err.Description & "【SQL】" & xSQL, "Error","fmf100")
				exit function
			End If
			'■取引先の情報を取り出しておく。■
			xSql = " SELECT DISTINCT"
			xSql = xSql	&	"	取引先CD "
			xSql = xSql	&	" ,	取引先区分 "
			xSql = xSql	&	" FROM WM_FDB商品情報条件設定_項目設定 "
			xSql = xSql	&	" WHERE SESSIONID ='" & Session.SessionID & "'"
			xSql = xSql	&	" AND   作成日時 = '" & Request("hidCreateData") & "'"
			apstrResult = cfMkArraySearchData(xSQL,xTempCnt,xTempTbl,false)
			if apstrResult<>0 then
				'■エラーログ■
				Call csOutputLogTxt(err.number, "afMakeWkHissu(meisai.asp):" & err.Description & "【SQL】" & xSQL, "Error","fmf100")
				exit function
			end if
			xTorihikiCD		=	xTempTbl(0,0)
			xTorihikikbn	=	xTempTbl(1,0)
			xSql =			" INSERT INTO WM_FDB商品情報条件設定_項目設定 "
			xSql = xSql	&	" (SESSIONID,作成日時,取引先CD,取引先区分,マスタ識別CD,項目連番,項目名,表示順,常時表示フラグ,表示フラグ,選択フラグ,注釈ポップアップフラグ,照会フラグ)"
			xSql = xSql	&	" SELECT "
			xSql = xSql	&	" SESSIONID "
			xSql = xSql	&	" ,作成日時 "
			xSql = xSql	&	" ,0 "
			xSql = xSql	&	" ,0 "
			xSql = xSql	&	" ,マスタ識別CD "
			xSql = xSql	&	" ,項目連番 "
			xSql = xSql	&	" ,項目名 "
			xSql = xSql	&	" ,表示順 "
			xSql = xSql	&	" ,常時表示フラグ "
			xSql = xSql	&	" ,表示フラグ "
			xSql = xSql	&	" ,選択フラグ "
			xSql = xSql	&	" ,注釈ポップアップフラグ "
			xSql = xSql	&	" ,0 AS 照会フラグ "
			xSql = xSql	&	" FROM WM_FDB商品情報条件設定_項目設定 "
			xSql = xSql	&	" WHERE SESSIONID ='" & Session.SessionID & "'"
			xSql = xSql	&	" AND   作成日時 = '" & Request("hidCreateData") & "'"
		else
		'■照会フラグが1なら照会フラグをUpdate■
			xSql = "		  UPDATE WM_FDB商品情報条件設定_項目設定 "
			xSql = xSql	&	" SET 照会フラグ = 0 "
			xSql = xSql	&	" WHERE SESSIONID ='" & Session.SessionID & "'"
			xSql = xSql &	" AND   作成日時 = '" & Request("hidCreateData") & "'"
		end if
		objConn.execute xSQL
	end if

	'M_FDBﾏｽﾀｶﾃｺﾞﾘｰ管理から商品情報のカテゴリー取得
	xSql = " SELECT ﾏｽﾀ識別CD,ｶﾃｺﾞﾘｰCD,ｶﾃｺﾞﾘｰ名称 "
	xSql = xSql & " FROM M_FDBﾏｽﾀｶﾃｺﾞﾘｰ管理 "
	xSql = xSql & " WHERE ﾏｽﾀ識別CD=0 "
	apstrResult = cfMkArraySearchData(xSQL,agstrItemNumber,agstrItemInfo,false)
	if apstrResult<>0 then
		Call csOutputLogTxt(err.number, "afMakeWkHissu(meisai.asp):" & err.Description & "【SQL】" & xSQL, "Error","fmf100")
		exit function
	end if
	
	'M_FDBﾏｽﾀｶﾃｺﾞﾘｰ管理からITF情報のカテゴリー取得
	xSql = " SELECT ﾏｽﾀ識別CD,ｶﾃｺﾞﾘｰCD,ｶﾃｺﾞﾘｰ名称 "
	xSql = xSql & " FROM M_FDBﾏｽﾀｶﾃｺﾞﾘｰ管理 "
	xSql = xSql & " WHERE ﾏｽﾀ識別CD=1 "
	apstrResult = cfMkArraySearchData(xSQL,agstrITFNumber,agstrITFInfo,false)
	if apstrResult<>0 then
		Call csOutputLogTxt(err.number, "afMakeWkHissu(meisai.asp):" & err.Description & "【SQL】" & xSQL, "Error","fmf100")
		exit function
	end if

	afMakeWkHissu = true

end function
%>

<%
function afInsertMasterTblHissu
'************************************************************************
'*  関数名　　: afInsertMasterTblHissu() 
'*  版数　　　: 001
'*  機能概要　: wkをマスタに登録する(必須項目)
'*  引数　　　: 無し
'*  戻り値　　: true or false
'*  備考　　　:
'*  更新履歴  : 2009/11/4 Rev 9.11.4 新規作成 by Seike
'************************************************************************
	Dim xintTempCnt
	Dim xarrTempTbl()
	
	afInsertMasterTblHissu = false
	
	'Delete-Insertを行う(トランザクション有)
	objConn.BeginTrans
	'Delete
	xSql = "	Delete	M_FDB商品情報条件設定_必須項目 "
	xSql = xSql	& " Where 企業CD = " & Session("wk_ComCD")
	if Session("wk_ComType") = 4 then
		xSql = xSql	& " and 企業区分 = 3"
	else
		xSql = xSql	& " and 企業区分 = " & Session("wk_ComType")
	end if
	objConn.execute xSQL
	If ERR.NUMBER = 0 Then
		'■マスターログ■
		Call csInsLog(0,xSQL,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	else
		'■エラーログ■
		Call csOutputLogTxt(err.number, "afInsertMasterTblHissu(meisai.asp):" & err.Description & "【SQL】" & xSQL, "Error","fmf100")
		objConn.RollbackTrans
		exit function
	end if
	'Insert
	xSql =			" Insert into M_FDB商品情報条件設定_必須項目 "
	xSql = xSql	&	" (企業区分,企業CD,マスタ識別CD,項目連番,ユーザID,更新日時)"
	xSql = xSql	&	" Select "
	xSql = xSql	&	Session("wk_ComType") & " as 企業区分"
	xSql = xSql &	","	&	Session("wk_ComCD") & " as 企業CD"
	xSql = xSql	&	" ,	マスタ識別CD "
	xSql = xSql	&	" ,	項目連番 "
	xSql = xSql	&	",'"	&	Session("LogonID") & "' as ユーザID"
	xSql = xSql	&	", 作成日時 as 更新日時 "
	xSql = xSql	&	" from WM_FDB商品情報条件設定_項目設定 "
	xSql = xSql	&	" Where SESSIONID ='" & Session.SessionID & "'"
	xSql = xSql &	" and   選択フラグ = 1 "
	xSql = xSql &	" and   作成日時 = '" & Request("hidCreateData") & "'"
	objConn.execute xSQL
	If ERR.NUMBER = 0 Then
		'■マスターログ■
		Call csInsLog(0,xSQL,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	Else
		'■エラーログ■
		Call csOutputLogTxt(err.number, "afInsertMasterTblHissu(meisai.asp):" & err.Description & "【SQL】" & xSQL, "Error","fmf100")
		objConn.RollbackTrans
		exit function
	End If
	
	'企業ログイン時、商品情報変更時メール送信マスタを設定
	If CStr(Session("wk_ComType")) = "3" Then
		xSql = ""
		xSql = xSql & "SELECT *"
		xSql = xSql & "  FROM M_FDB商品情報変更ﾒｰﾙ送信管理"
		xSql = xSql & " WHERE 企業CD = " & Session("wk_ComCd")
		Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempTbl, False)
			Case SQL_NG
				'エラー
				Call csOutputLogTxt(err.number, "afInsertMasterTblHissu(meisai.asp):" & err.Description & "【SQL】" & xSQL, "Error","fmf100")
				Exit Function
			Case SQL_DATA_NONE
				'データ無しの場合、登録処理
				xSql = ""
				If Trim(CStr(Request("hidMailAddress"))) <> "" Then
					xSql = xSql & "INSERT INTO M_FDB商品情報変更ﾒｰﾙ送信管理"
					xSql = xSql & "     ( 企業CD"
					xSql = xSql & "     , ﾒｰﾙｱﾄﾞﾚｽ"
					xSql = xSql & "     , 前回ﾁｪｯｸ日時"
					xSql = xSql & "     , ﾕｰｻﾞID"
					xSql = xSql & "     , 更新日時"
					xSql = xSql & ") VALUES ("
					xSql = xSql & "        " & Session("wk_ComCd")
					xSql = xSql & "     , '" & Trim(CStr(Request("hidMailAddress"))) & "'"
					xSql = xSql & "     , '" & Format(Now(),"yyyy/mm/dd") & " " & Format(Now(),"hh:nn:ss") & "'"
					xSql = xSql & "     , '" & Session("LogonID") & "'"
					xSql = xSql & "     , '" & Format(Now(),"yyyy/mm/dd") & " " & Format(Now(),"hh:nn:ss") & "'"
					xSql = xSql & ")"
				End If
			Case Else
				'上記以外の場合、更新処理
				xSql = ""
				xSql = xSql & "UPDATE M_FDB商品情報変更ﾒｰﾙ送信管理"
				xSql = xSql & "   SET ﾒｰﾙｱﾄﾞﾚｽ = '" & Trim(CStr(Request("hidMailAddress"))) & "'"
				xSql = xSql & "     , ﾕｰｻﾞID   = '" & Session("LogonID") & "'"
				xSql = xSql & "     , 更新日時 = '" & Format(Now(),"yyyy/mm/dd") & " " & Format(Now(),"hh:nn:ss") & "'"
				xSql = xSql & " WHERE 企業CD = " & Session("wk_ComCd")
		End Select
		If xSql <> "" Then
			objConn.execute xSQL
			If ERR.NUMBER = 0 Then
				'■マスターログ■
				Call csInsLog(0,xSQL,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			Else
				'■エラーログ■
				Call csOutputLogTxt(err.number, "afInsertMasterTblHissu(meisai.asp):" & err.Description & "【SQL】" & xSQL, "Error","fmf100")
				objConn.RollbackTrans
				exit function
			End If
		End If
	End If
	
	objConn.CommitTrans
	
	call asDisplayMsg(1)	'完了メッセージ
	
	afInsertMasterTblHissu = true
	
End function
%>

<%
function afMakeShokaiWk
'************************************************************************
'*  関数名　　: afMakeShokaiWk() 
'*  版数　　　: 001
'*  機能概要　: wkの情報を更新する(照会画面から偏移時フラグ2)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/11/4 Rev 9.11.4 新規作成 by Seike
'************************************************************************
	afMakeShokaiWk = false
	
	'Delete-Updateを行う(トランザクション有)
	objConn.BeginTrans
	'Delete(照会フラグの1データを消す)
	xSql = "	Delete WM_FDB商品情報条件設定_項目設定 "
	xSql = xSql	&	" where	SESSIONID		= '"	&	Session.SessionID & "'"
	xSql = xSql	&	" and	作成日時		= '"	&	Request("hidCreateData") & "'"
	xSql = xSql	&	" and	照会フラグ		= 1 "
	objConn.execute xSQL
	If ERR.NUMBER = 0 Then
	else
		'■エラーログ■
		Call csOutputLogTxt(err.number, "afMakeShokaiWk(meisai.asp):" & err.Description & "【SQL】" & xSQL, "Error","fmf100")
		objConn.RollbackTrans
		exit function
	end if
	'Update(照会フラグ0のデータを1に変更)
	xSql = "		  Update WM_FDB商品情報条件設定_項目設定 "
	xSql = xSql	&	" set 照会フラグ = 1 "
	xSql = xSql	&	" ,取引先CD = " &	Request("hidTorihikiCD")
	xSql = xSql	&	" ,取引先区分 = " &	Request("hidTorihikikbn")
	xSql = xSql	&	" Where SESSIONID ='" & Session.SessionID & "'"
	xSql = xSql &	" and   作成日時 = '" & Request("hidCreateData") & "'"
	objConn.execute xSQL
	
	If ERR.NUMBER = 0 Then		
		objConn.CommitTrans
	Else
		'■エラーログ■
		Call csOutputLogTxt(err.number, "afMakeShokaiWk(meisai.asp):" & err.Description & "【SQL】" & xSQL, "Error","fmf100")
		objConn.RollbackTrans
		exit function
	End If
	
	call asDisplayMsg(2)	'完了メッセージ
	
	afMakeShokaiWk = true
	
End function
%>

<%'▲						機能1	必須項目設定					▲%>


<%'▼						機能2	非公開設定						▼%>


<%
Sub MakeHTMLHikoukai()
'************************************************************************
'*  関数名      : Sub MakeHTMLHikoukai() 
'*  機能概要    : 非公開制御用フレームセット
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2009/11/4 Rev 9.11.4 新規作成  by Seike
'*              : 2010/07/12 Rev 10.7.12 PB/NB分類ｺｰﾄﾞ・非公開/公開項目追加　by 神田
'*              : Rev 22.1.12  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
'■非公開商品用フレーム■
if Request("hidShoriTblflg") ="1" then
%>
<body onload="frmUpdateItem.submit();frmSearchItem.submit();frmSelectItem.submit();">
	<form action="search_goods.asp" method="POST" name="frmSearchItem" target="frasearch_item">
		<%'■必要基本情報■%>
		<input type="hidden" name="hidShokaiflg" value="<%=Request("hidShokaiflg")%>">
		<input type="hidden" name="hidCreateData" value="<%=CreateData%>">
		<input type="hidden" name="hidStartflg" value="<%=1%>">
		<input type="hidden" name="hidShoriTblflg" value="<%=1%>">
		<%if Request("rdoTaisho")<> "" then%>
		<input type="hidden" name="rdoTaisho" value="<%=Request("rdoTaisho")%>">
		<%elseif xFckbn<>"" then%>
		<input type="hidden" name="rdoTaisho" value="<%=xFckbn%>">
		<%else%>
		<input type="hidden" name="rdoTaisho" value="0">
		<%end if%>
		<input type="hidden" name="rdoHikoukaiSenatku" value="<%=Request("rdoHikoukaiSenatku")%>">
	</form>
	<form action="select_goods.asp" method="POST" name="frmSelectItem" target="fraselect_item">
		<%'■必要基本情報■%>
		<input type="hidden" name="hidShokaiflg" value="<%=Request("hidShokaiflg")%>">
		<input type="hidden" name="hidCreateData" value="<%=CreateData%>">
		<input type="hidden" name="hidStartflg" value="<%=1%>">
		<input type="hidden" name="hidShoriTblflg" value="<%=1%>">
		<%if Request("rdoTaisho")<> "" then%>
		<input type="hidden" name="rdoTaisho" value="<%=Request("rdoTaisho")%>">
		<%elseif xFckbn<>"" then%>
		<input type="hidden" name="rdoTaisho" value="<%=xFckbn%>">
		<%else%>
		<input type="hidden" name="rdoTaisho" value="0">
		<%end if%>
		<input type="hidden" name="rdoHikoukaiSenatku" value="<%=Request("rdoHikoukaiSenatku")%>">
		<input type="hidden" name="hidPhase" value="1">
	</form>
	<form action="update_goods.asp" method="POST" name="frmUpdateItem" target="fraupdate_item">
		<%'■必要基本情報■%>
		<input type="hidden" name="hidShokaiflg" value="<%=Request("hidShokaiflg")%>">
		<input type="hidden" name="hidCreateData" value="<%=CreateData%>">
		<input type="hidden" name="hidStartflg" value="<%=1%>">
		<input type="hidden" name="hidShoriTblflg" value="<%=1%>">
		<%if Request("rdoTaisho")<> "" then%>
		<input type="hidden" name="hidTishoTenpo" value="<%=Request("rdoTaisho")%>">
		<%elseif xFckbn<>"" then%>
		<input type="hidden" name="hidTishoTenpo" value="<%=xFckbn%>">
		<%else%>
		<input type="hidden" name="hidTishoTenpo" value="0">
		<%end if%>
		<input type="hidden" name="rdoHikoukaiSenatku" value="<%=Request("rdoHikoukaiSenatku")%>">
	</form>
    <div id="containerSearch">
        <iframe name="frasearch_item" src="../null.asp"></iframe>
    </div>
    <div id="containerSelect">
        <iframe name="fraselect_item" src="../null.asp"></iframe>
    </div>
    <div id="containerUpdate">
        <iframe name="fraupdate_item" src="../null.asp"></iframe>
    </div>
</body>
</html>
<%
else
'■非公開項目用フレーム■
%>
<body onload="frmSearchItem.submit(),frmSelectItem.submit(),frmUpdateItem.submit();">
	<%'■サーチアイテム■%>
	<form action="search_item.asp" method="POST" name="frmSearchItem" target="frasearch_item">
		<%'■必要基本情報■%>
		<input type="hidden" name="hidCreateData" value="<%=CreateData%> ">
		<input type="hidden" name="hidStartflg" value="<%=1%>">
		<input type="hidden" name="hidShokaiflg" value="<%=Request("hidShokaiflg")%>">
		<input type="hidden" name="hidShoriTblflg" value="<%=xHikoukaiShoritbl%>">
		<input type="hidden" name="hidHikoukaiShoriflg" value="<%=1%>">
		
		<%'非公開/公開ﾎﾞﾀﾝ%>
		<%If Request("hidKoumokuSentaku") <> "" Then%>
		<input type="hidden" name="hidKoumokuSentaku" value="<%=Request("hidKoumokuSentaku")%>">
		<%Else%>
		<input type="hidden" name="hidKoumokuSentaku" value="<%=0%>">
		<%End If%>
		
		<%'PB/NB分類ｺｰﾄﾞ%>
		<%If Request("hidTaishoShohin") <> "" Then%>
		<input type="hidden" name="hidTaishoShohin" value="<%=Request("hidTaishoShohin")%>">
		<%Else%>
		<input type="hidden" name="hidTaishoShohin" value="<%=9%>">
		<%End If%>
		
		<%if Request("rdoTaisho")<> "" then%>
		<input type="hidden" name="rdoTaisho" value="<%=Request("rdoTaisho")%>">
		<%elseif xFckbn<>"" then%>
		<input type="hidden" name="rdoTaisho" value="<%=xFckbn%>">
		<%else%>
		<input type="hidden" name="rdoTaisho" value="0">
		<%end if%>
		<input type="hidden" name="rdoHikoukaiSenatku" value="<%=Request("rdoHikoukaiSenatku")%>">
		<input type="hidden" name="rdoKoumokuSentaku" value="<%=Request("rdoKoumokuSentaku")%>">	<%'非公開/公開ﾎﾞﾀﾝ%>
		<input type="hidden" name="rdoTaishoShohin" value="<%=Request("rdoTaishoShohin")%>">		<%'PB/NB分類ｺｰﾄﾞ%>
		<input type="hidden" name="hidPhase" value="<%=Request("hidPhase")%>" >
		<%'■カテゴリー情報■%>
		<%for xIdx=0 to agstrItemNumber-1%>
		<input type="hidden" name="hidItem" value="<%=agstrItemInfo(1,xIdx)%>" >
		<%next%>
		<%for xIdx=0 to agstrITFNumber-1%>
		<input type="hidden" name="hidITF" value="<%=agstrITFInfo(1,xIdx)%>" >
		<%next%>
		<input type="hidden" name="hidNaiyaku" value="0">
		<input type="hidden" name="hidImgfile" value="0">
		<%'■検索条件を渡す■'%>
		<input type="hidden" name="hidKensakuJouken" value="<%=Request("radioKensaku")%>" >
	</form>
	<%'■セレクトアイテム■%>
	<form action="select_item.asp" method="POST" name="frmSelectItem" target="fraselect_item">
		<%'■必要基本情報■%>
		<input type="hidden" name="hidCreateData" value="<%=CreateData%>">
		<input type="hidden" name="hidStartflg" value="<%=1%>">
		<input type="hidden" name="hidShokaiflg" value="<%=Request("hidShokaiflg")%>">
		<input type="hidden" name="hidShoriTblflg" value="<%=xHikoukaiShoritbl%>">
		<input type="hidden" name="hidHikoukaiShoriflg" value="<%=1%>">
		
		<%'非公開/公開ﾎﾞﾀﾝ%>
		<%If Request("hidKoumokuSentaku") <> "" Then%>
		<input type="hidden" name="hidKoumokuSentaku" value="<%=Request("hidKoumokuSentaku")%>">
		<%Else%>
		<input type="hidden" name="hidKoumokuSentaku" value="<%=0%>">
		<%End If%>
		
		<%'PB/NB分類ｺｰﾄﾞ%>
		<%If Request("hidTaishoShohin") <> "" Then%>
		<input type="hidden" name="hidTaishoShohin" value="<%=Request("hidTaishoShohin")%>">
		<%Else%>
		<input type="hidden" name="hidTaishoShohin" value="<%=9%>">
		<%End If%>
		
		<%if Request("rdoTaisho")<> "" then%>
		<input type="hidden" name="rdoTaisho" value="<%=Request("rdoTaisho")%>">
		<%elseif xFckbn<>"" then%>
		<input type="hidden" name="rdoTaisho" value="<%=xFckbn%>">
		<%else%>
		<input type="hidden" name="rdoTaisho" value="0">
		<%end if%>
		<input type="hidden" name="rdoHikoukaiSenatku" value="<%=Request("rdoHikoukaiSenatku")%>">
		<input type="hidden" name="rdoKoumokuSentaku" value="<%=Request("rdoKoumokuSentaku")%>">	<%'非公開/公開ﾎﾞﾀﾝ%>
		<input type="hidden" name="rdoTaishoShohin" value="<%=Request("rdoTaishoShohin")%>">		<%'PB/NB分類ｺｰﾄﾞ%>
		<input type="hidden" name="hidPhase" value="<%=Request("hidPhase")%>" >
		<%'■カテゴリー情報■%>
		<%for xIdx=0 to agstrItemNumber-1%>
		<input type="hidden" name="hidItem" value="<%=agstrItemInfo(1,xIdx)%>" >
		<%next%>
		<%for xIdx=0 to agstrITFNumber-1%>
		<input type="hidden" name="hidITF" value="<%=agstrITFInfo(1,xIdx)%>" >
		<%next%>
		<input type="hidden" name="hidNaiyaku" value="0">
		<input type="hidden" name="hidImgfile" value="0">
		<%'■検索条件を渡す■'%>
		<input type="hidden" name="hidKensakuJouken" value="<%=Request("radioKensaku")%>" >
	</form>
	<%'■アップデートアイテム■%>
	<form action="update_item.asp" method="POST" name="frmUpdateItem" target="fraupdate_item">
		<%'■必要基本情報■%>
		<input type="hidden" name="hidCreateData" value="<%=CreateData%>">
		<input type="hidden" name="hidStartflg" value="<%=1%>">
		<input type="hidden" name="hidShokaiflg" value="<%=Request("hidShokaiflg")%>">
		<input type="hidden" name="hidShoriTblflg" value="<%=xHikoukaiShoritbl%>">
		<input type="hidden" name="hidHikoukaiShoriflg" value="<%=1%>">
		
		<%'非公開/公開ﾎﾞﾀﾝ%>
		<%If Request("hidKoumokuSentaku") <> "" Then%>
		<input type="hidden" name="hidKoumokuSentaku" value="<%=Request("hidKoumokuSentaku")%>">
		<%Else%>
		<input type="hidden" name="hidKoumokuSentaku" value="<%=0%>">
		<%End If%>
		
		<%'PB/NB分類ｺｰﾄﾞ%>
		<%If Request("hidTaishoShohin") <> "" Then%>
		<input type="hidden" name="hidTaishoShohin" value="<%=Request("hidTaishoShohin")%>">
		<%Else%>
		<input type="hidden" name="hidTaishoShohin" value="<%=9%>">
		<%End If%>
		
		<%if Request("rdoTaisho")<> "" then%>
		<input type="hidden" name="hidTishoTenpo" value="<%=Request("rdoTaisho")%>">
		<%elseif xFckbn<>"" then%>
		<input type="hidden" name="hidTishoTenpo" value="<%=xFckbn%>">
		<%else%>
		<input type="hidden" name="hidTishoTenpo" value="0">
		<%end if%>
		<input type="hidden" name="rdoHikoukaiSenatku" value="<%=Request("rdoHikoukaiSenatku")%>">
		<input type="hidden" name="rdoKoumokuSentaku" value="<%=Request("rdoKoumokuSentaku")%>">	<%'非公開/公開ﾎﾞﾀﾝ%>
		<input type="hidden" name="rdoTaishoShohin" value="<%=Request("rdoTaishoShohin")%>">		<%'PB/NB分類ｺｰﾄﾞ%>
		<input type="hidden" name="hidPhase" value="<%=Request("hidPhase")%>" >
		<%'■カテゴリー情報■%>
		<%for xIdx=0 to agstrItemNumber-1%>
		<input type="hidden" name="hidItem" value="<%=agstrItemInfo(1,xIdx)%>" >
		<%next%>
		<%for xIdx=0 to agstrITFNumber-1%>
		<input type="hidden" name="hidITF" value="<%=agstrITFInfo(1,xIdx)%>" >
		<%next%>
		<input type="hidden" name="hidNaiyaku" value="0">
		<input type="hidden" name="hidImgfile" value="0">
		<%'■検索条件を渡す■'%>
		<input type="hidden" name="hidKensakuJouken" value="<%=Request("radioKensaku")%>" >
	</form>
    <div id="containerSearch">
        <iframe name="frasearch_item" src="../null.asp"></iframe>
    </div>
    <div id="containerSelect">
        <iframe name="fraselect_item" src="../null.asp"></iframe>
    </div>
    <div id="containerUpdate">
        <iframe name="fraupdate_item" src="../null.asp"></iframe>
    </div>
</body>
</html>
<%
end if
end sub
%>

<%
function afMakeWkHikoukai
'************************************************************************
'*  関数名　　: function afMakeWkHikoukai() 
'*  版数　　　: 001
'*  機能概要　: 非公開用ワークの作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/11/4 Rev 9.11.4 新規作成  by Seike
'*			  : 2010/07/12 Rev 10.7.12 PB/NB分類ｺｰﾄﾞ・公開/非公開項目制御追加　by 神田
'************************************************************************

	afMakeWkHikoukai = false

	'ワーク作成開始時間保管
	CreateData = cfSetDatetime()
	'ワークを削除する
	xSql = "		DELETE	WM_FDB商品情報条件設定_項目設定 "
	xSql = xSql	& "	WHERE	SessionID	='" &	Session.SessionID & "'"
	xSql = xSql	& "	AND		作成日時	='"	&	CreateData	&	"'"
	objConn.execute xSQL
	xSql = "		DELETE	WM_FDB商品情報条件設定_商品設定 "
	xSql = xSql	& "	WHERE	SessionID	='" &	Session.SessionID & "'"
	xSql = xSql	& "	AND		作成日時	='"	&	CreateData	&	"'"
	objConn.execute xSQL
	'■非公開商品■
	if Request("hidShoriTblflg") ="1" then
		xSql = " SELECT 企業CD,FC区分 "
		xSql = xSql & " FROM M_FDB商品情報条件設定_非公開商品 "
		xSql = xSql	& " WHERE 企業CD = " & Session("wk_ComCD")
		if Request("rdoTaisho")<>"" then
			xSql = xSql	& " AND FC区分 = " & Request("rdoTaisho")
		end if
		objRS.Open xSql,objConn
		if not objRS.EOF then
		'■FC区分は取り出しておく■
		xFckbn=objRS(1)
		'存在する場合はM_FDB商品情報条件設定_非公開商品から取得しwkに挿入
			xSql =			" INSERT INTO WM_FDB商品情報条件設定_商品設定 "
			xSql = xSql &	" (SESSIONID,作成日時,企業登録フラグ,業者CD,メーカーコード,メーカープライベートコード,共通商品コード)"
			xSql = xSql	&	" SELECT '"
			xSql = xSql	&		Session.SessionID & "' AS SESSIONID "
			xSql = xSql	&	" ,	'"	& CreateData	& "' AS 作成日時 "
			xSql = xSql	&	" ,	M_FDB商品情報条件設定_非公開商品.企業登録フラグ "
			xSql = xSql	&	" ,	M_FDB商品情報条件設定_非公開商品.業者CD "
			xSql = xSql	&	" ,	M_FDB商品情報条件設定_非公開商品.メーカーコード "
			xSql = xSql	&	" ,	M_FDB商品情報条件設定_非公開商品.メーカープライベートコード "
			xSql = xSql	&	" ,	M_FDB商品情報条件設定_非公開商品.共通商品コード "
			xSql = xSql	&	" FROM M_FDB商品情報条件設定_非公開商品 "
			xSql = xSql	&	" WHERE M_FDB商品情報条件設定_非公開商品.企業CD = " & Session("wk_ComCD")
			if Request("rdoTaisho")<>"" then
				xSql = xSql	& " AND FC区分 = " & Request("rdoTaisho")
			else
				xSql = xSql	& " AND FC区分 = 0"
			end if
			objConn.execute xSQL
		'存在しない場合は何もしない
		else
		end if
		If ERR.NUMBER = 0 Then
		Else
			'ｴﾗｰﾛｸﾞ
			Call csOutputLogTxt(err.number, "afMakeWkHikoukai(meisai.asp):" & err.Description & "【SQL】" & xSQL, "Error","fmf100")
			exit function
		End If
		'レコードクローズ(cfMkArraySearchDataで使用するため)
		objRS.Close
	else
		'■非公開項目■
		xSql = " SELECT 企業CD,FC区分 "
		xSql = xSql & " FROM M_FDB商品情報条件設定_非公開項目 "
		xSql = xSql	& " WHERE 企業CD = " & Session("wk_ComCD")
		if Request("rdoTaisho")<>"" then
			xSql = xSql	& " AND FC区分 = " & Request("rdoTaisho")
		else
			xSql = xSql	& " AND FC区分 = 0"
		end if
		
		'PB/NB分類ｺｰﾄﾞ
		If (Trim(CStr(Request("hidTaishoShohin"))) = "9") Or (Trim(CStr(Request("hidTaishoShohin"))) = "") Then
			'全商品の場合
			xSql = xSql & " AND [PB/NB分類ｺｰﾄﾞ] = '9'"
		Else
			'PB or NB の場合
			xSql = xSql & " AND   [PB/NB分類ｺｰﾄﾞ] = '" & Trim(CStr(Request("hidTaishoShohin"))) & "'"
		End If
		
		objRS.Open xSql,objConn
		if not objRS.EOF then
		'■FC区分は取り出しておく■
		xFckbn=objRS(1)
		'存在する場合はM_FDB商品情報条件設定_非公開項目から選択フラグ取得
			xSql =			" INSERT INTO WM_FDB商品情報条件設定_項目設定 "
			xSql = xSql &	" (SESSIONID,作成日時,マスタ識別CD,項目連番,表示順,項目名,常時表示フラグ,表示フラグ,選択フラグ,注釈ポップアップフラグ,照会フラグ)"
			xSql = xSql	&	" SELECT '"
			xSql = xSql	&		Session.SessionID & "' AS SESSIONID "
			xSql = xSql	&	" ,	'"	& CreateData	& "' AS 作成日時 "
			xSql = xSql	&	" ,	M_FDBマスタ項目名管理.マスタ識別CD "
			xSql = xSql	&	" ,	M_FDBマスタ項目名管理.項目連番 "
			xSql = xSql	&	" ,	M_FDBマスタ項目名管理.表示順 "
			xSql = xSql	&	" ,	M_FDBマスタ項目名管理.項目名 "
			xSql = xSql	&	" , "
			'元々キーである項目は常時表示フラグ1
			for xIdx=0 To Ubound(agarrDiaplayItemName)
				xSql = xSql	&	" 	CASE WHEN 項目名 = '" & agarrDiaplayItemName(xIdx)& "' THEN 1 ELSE "
			next
			xSql = xSql	&	"	0 "
			for xIdx=0 To Ubound(agarrDiaplayItemName)
				xSql = xSql	&	" END "
			next
			xSql = xSql	&	" AS 常時表示フラグ "
			xSql = xSql	&	" ,	0 AS 表示フラグ"
			
			If Trim(CStr(Request("hidKoumokuSentaku"))) <> "1" Then
				xSql = xSql	&	" ,	CASE WHEN M_FDB商品情報条件設定_非公開項目.項目連番 IS NULL THEN 0 ELSE 1 END AS 選択フラグ"
			Else
				'公開項目の場合は選択ﾌﾗｸﾞを0で取得する
				xSql = xSql	&	" ,	CASE WHEN M_FDB商品情報条件設定_非公開項目.項目連番 IS NULL THEN 1 ELSE 0 END AS 選択フラグ"
			End If
			
			xSql = xSql	&	" ,	CASE WHEN (注釈_ポップアップ = '' OR 注釈_ポップアップ IS NULL) THEN 0 ELSE 1 END AS 注釈ポップアップフラグ"
			xSql = xSql	&	" ,	0 AS 照会フラグ"
            xSql = xSql & "  FROM (SELECT *"
	        xSql = xSql & "          FROM M_FDBﾏｽﾀ項目名管理 "
	        xSql = xSql & "         UNION ALL "
	        xSql = xSql & "        SELECT *"
	        xSql = xSql & "          FROM M_FDBﾏｽﾀ項目名管理_特定ﾕｰｻﾞ専用 "
	        xSql = xSql & "         WHERE EXISTS"
	        xSql = xSql & "               (SELECT *"
	        xSql = xSql & "                  FROM MNT_FDB特定ﾕｰｻﾞ"
	        xSql = xSql & "                 WHERE 利用者区分 = " & CStr(SESSION("wk_ComType"))
	        xSql = xSql & "                   AND 企業CD = " & CStr(SESSION("wk_ComCD"))
	        xSql = xSql & "               )"
	        xSql = xSql & "       ) AS M_FDBﾏｽﾀ項目名管理"
			xSql = xSql	&	" LEFT JOIN M_FDB商品情報条件設定_非公開項目 "
			xSql = xSql	&	" ON  M_FDB商品情報条件設定_非公開項目.マスタ識別CD = M_FDBマスタ項目名管理.マスタ識別CD "
			xSql = xSql	&	" AND M_FDB商品情報条件設定_非公開項目.項目連番 = M_FDBマスタ項目名管理.項目連番 "
			xSql = xSql	&	" AND 企業CD = " & Session("wk_ComCD")
			if Request("rdoTaisho")<>"" then
				xSql = xSql	& " AND FC区分 = " & Request("rdoTaisho")
			else
				xSql = xSql	& " AND FC区分 = 0"
			end if
			
			If (Trim(CStr(Request("hidTaishoShohin"))) = "9") Or (Trim(CStr(Request("hidTaishoShohin"))) = "") Then
				'PB/NB分類が全商品の場合
				xSql = xSql &	" AND M_FDB商品情報条件設定_非公開項目.[PB/NB分類ｺｰﾄﾞ] = '9'"
			Else
				'PB/NB分類がPB Or NBの場合
				xSql = xSql &	" AND M_FDB商品情報条件設定_非公開項目.[PB/NB分類ｺｰﾄﾞ] = '" & Trim(CStr(Request("rdoTaishoShohin"))) & "'"
			End If
			
			objConn.execute xSQL
		'存在しない場合は全項目を選択フラグ0で取得
		else
			xSql =			" INSERT INTO WM_FDB商品情報条件設定_項目設定 "
			xSql = xSql &	" (SESSIONID,作成日時,マスタ識別CD,項目連番,表示順,項目名,常時表示フラグ,表示フラグ,選択フラグ,注釈ポップアップフラグ,照会フラグ)"
			xSql = xSql	&	" SELECT '"
			xSql = xSql	&		Session.SessionID & "' AS SESSIONID "
			xSql = xSql	&	" ,	'"	& CreateData	& "' AS 作成日時 "
			xSql = xSql	&	" ,	マスタ識別CD "
			xSql = xSql	&	" ,	項目連番 "
			xSql = xSql	&	" ,	表示順 "
			xSql = xSql	&	" ,	項目名 "
			xSql = xSql	&	" , "
			'元々キーである項目は常時表示フラグ1
			for xIdx=0 To Ubound(agarrDiaplayItemName)
				xSql = xSql	&	" 	CASE WHEN 項目名 = '" & agarrDiaplayItemName(xIdx)& "' THEN 1 ELSE "
			next
			xSql = xSql	&	"	0 "
			for xIdx=0 To Ubound(agarrDiaplayItemName)
				xSql = xSql	&	" END "
			next
			xSql = xSql	&	" AS 常時表示フラグ "
			xSql = xSql	&	" ,	0 AS 表示フラグ"
			xSql = xSql	&	" ,	0 AS 選択フラグ"
			xSql = xSql	&	" ,	CASE WHEN (注釈_ポップアップ = '' OR 注釈_ポップアップ IS NULL) THEN 0 ELSE 1 END AS 注釈ポップアップフラグ"
			xSql = xSql	&	" ,	0 AS 照会フラグ"
            xSql = xSql & "  FROM (SELECT *"
	        xSql = xSql & "          FROM M_FDBﾏｽﾀ項目名管理 "
	        xSql = xSql & "         UNION ALL "
	        xSql = xSql & "        SELECT *"
	        xSql = xSql & "          FROM M_FDBﾏｽﾀ項目名管理_特定ﾕｰｻﾞ専用 "
	        xSql = xSql & "         WHERE EXISTS"
	        xSql = xSql & "               (SELECT *"
	        xSql = xSql & "                  FROM MNT_FDB特定ﾕｰｻﾞ"
	        xSql = xSql & "                 WHERE 利用者区分 = " & CStr(SESSION("wk_ComType"))
	        xSql = xSql & "                   AND 企業CD = " & CStr(SESSION("wk_ComCD"))
	        xSql = xSql & "               )"
	        xSql = xSql & "       ) AS M_FDBﾏｽﾀ項目名管理"			
        
			objConn.execute xSQL
		end if
		If ERR.NUMBER = 0 Then
		Else
		'ｴﾗｰﾛｸﾞ
			Call csOutputLogTxt(err.number, "afMakeWkHikoukai(meisai.asp):" & err.Description & "【SQL】" & xSQL, "Error","fmf100")
			exit function
		End If
		'レコードクローズ(cfMkArraySearchDataで使用するため)
		objRS.Close
	end if
	'M_FDBﾏｽﾀｶﾃｺﾞﾘｰ管理から商品情報のカテゴリー取得
	xSql = " SELECT ﾏｽﾀ識別CD,ｶﾃｺﾞﾘｰCD,ｶﾃｺﾞﾘｰ名称 "
	xSql = xSql & " FROM M_FDBﾏｽﾀｶﾃｺﾞﾘｰ管理 "
	xSql = xSql & " WHERE ﾏｽﾀ識別CD=0 "
	apstrResult = cfMkArraySearchData(xSQL,agstrItemNumber,agstrItemInfo,false)
	if apstrResult<>0 then
		'■エラーログ■
		Call csOutputLogTxt(err.number, "afMakeWkHikoukai(meisai.asp):" & err.Description & "【SQL】" & xSQL, "Error","fmf100")
		exit function
	end if
	'M_FDBﾏｽﾀｶﾃｺﾞﾘｰ管理からITF情報のカテゴリー取得
	xSql = " SELECT ﾏｽﾀ識別CD,ｶﾃｺﾞﾘｰCD,ｶﾃｺﾞﾘｰ名称 "
	xSql = xSql & " FROM M_FDBﾏｽﾀｶﾃｺﾞﾘｰ管理 "
	xSql = xSql & " WHERE ﾏｽﾀ識別CD=1 "
	apstrResult = cfMkArraySearchData(xSQL,agstrITFNumber,agstrITFInfo,false)
	if apstrResult<>0 then
		'■エラーログ■
		Call csOutputLogTxt(err.number, "afMakeWkHikoukai(meisai.asp):" & err.Description & "【SQL】" & xSQL, "Error","fmf100")
		exit function
	end if

	afMakeWkHikoukai=true
	
end function
%>
<%
function afInsertMasterHikoukaiTbl
'************************************************************************
'*  関数名　　: afInsertMasterHikoukaiTbl() 
'*  版数　　　: 001
'*  機能概要　: wkをマスタに登録する(非公開)
'*  引数　　　: 無し
'*  戻り値　　: true or false
'*  備考　　　:
'*  更新履歴  : 2009/11/4 Rev 9.11.4 新規作成 by Seike
'*			  : 2010/07/12 Rev 10.7.12 PB/NB分類ｺｰﾄﾞ・公開/非公開項目制御追加　by 神田
'************************************************************************

	afInsertMasterHikoukaiTbl = false

	'Delete-Insertを行う(トランザクション有)
	objConn.BeginTrans
	
	select case Request("hidShoriTblflg")
	'■非公開商品■
	case "1"
		'Delete
		xSql = "	Delete	M_FDB商品情報条件設定_非公開商品 "
		xSql = xSql	& " Where 企業CD = " & Session("wk_ComCD")
		xSql = xSql	& " and	  Fc区分 = " & Request("hidTishoTenpo")
		objConn.execute xSQL
		If ERR.NUMBER = 0 Then
			'■マスターログ■
			Call csInsLog(0,xSQL,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		else
			'■エラーログ■
			Call csOutputLogTxt(err.number, "afInsertMasterHikoukaiTbl(meisai.asp):" & err.Description & "【SQL】" & xSQL, "Error","fmf100")
			objConn.RollbackTrans
			exit function
		end if
		'Insert
		xSql =			" Insert into M_FDB商品情報条件設定_非公開商品 "
		xSql = xSql	&	" (企業CD,FC区分,企業登録フラグ,業者CD,メーカーコード,メーカープライベートコード,共通商品コード,ユーザID,更新日時)"
		xSql = xSql	&	" Select "
		xSql = xSql	&	Session("wk_ComCD") & " as 企業CD"
		xSql = xSql	&	" ,	" & Request("hidTishoTenpo") & " as FC区分 "
		xSql = xSql	&	" ,	企業登録フラグ "
		xSql = xSql	&	" ,	業者CD "
		xSql = xSql	&	" ,	メーカーコード "
		xSql = xSql	&	" ,	メーカープライベートコード "
		xSql = xSql	&	" ,	共通商品コード "
		xSql = xSql	&	",'"	&	Session("LogonID") & "' as ユーザID"
		xSql = xSql	&	", 作成日時 as 更新日時 "
		xSql = xSql	&	" from WM_FDB商品情報条件設定_商品設定 "
		xSql = xSql	&	" Where SESSIONID = '" & Session.SessionID & "'"
		xSql = xSql &	" and   作成日時 = '" & Request("hidCreateData") & "'"
		objConn.execute xSQL
		If ERR.NUMBER = 0 Then
			'■マスターログ■
			Call csInsLog(0,xSQL,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			objConn.CommitTrans
		Else
			'■エラーログ■
			Call csOutputLogTxt(err.number, "afInsertMasterHikoukaiTbl(meisai.asp):" & err.Description & "【SQL】" & xSQL, "Error","fmf100")
			objConn.RollbackTrans
			exit function
		End If
	'■非公開項目■
	case else
		'Delete
		xSql = "	DELETE	M_FDB商品情報条件設定_非公開項目 "
		xSql = xSql	& " WHERE 企業CD = " & Session("wk_ComCD")
		xSql = xSql	& " AND	  Fc区分 = " & Request("hidTishoTenpo")
		xSql = xSql & " AND   [PB/NB分類ｺｰﾄﾞ] = '" & Trim(CStr(Request("hidTaishoShohin"))) & "'"
		objConn.execute xSQL
		If ERR.NUMBER = 0 Then
			'■マスターログ■
			Call csInsLog(0,xSQL,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		else
			'■エラーログ■
			Call csOutputLogTxt(err.number, "afInsertMasterHikoukaiTbl(meisai.asp):" & err.Description & "【SQL】" & xSQL, "Error","fmf100")
			objConn.RollbackTrans
			exit function
		end if
		'Insert
		xSql =			" INSERT INTO M_FDB商品情報条件設定_非公開項目 "
		xSql = xSql	&	" (企業CD,FC区分,マスタ識別CD,項目連番,ユーザID,更新日時,[PB/NB分類ｺｰﾄﾞ])"
		xSql = xSql	&	" SELECT "
		xSql = xSql	&	Session("wk_ComCD") & " AS 企業CD"
		xSql = xSql	&	" ,	" & Request("hidTishoTenpo") & " AS FC区分 "
		xSql = xSql	&	" ,	マスタ識別CD "
		xSql = xSql	&	" ,	項目連番 "
		xSql = xSql	&	" , '"	&	Session("LogonID") & "' AS ユーザID "
		xSql = xSql	&	" , 作成日時 AS 更新日時 "
		xSql = xSql &	" , '"	&	Trim(CStr(Request("hidTaishoShohin"))) & "' AS [PB/NB分類ｺｰﾄﾞ] "
		xSql = xSql	&	" FROM WM_FDB商品情報条件設定_項目設定 "
		xSql = xSql	&	" WHERE SESSIONID = '" & Session.SessionID & "'"
		
		If Trim(CStr(Request("hidKoumokuSentaku"))) <> "1" Then
			'非公開制御の場合は、選択ﾌﾗｸﾞ=1のものをﾏｽﾀに登録
			xSql = xSql &	" AND   選択フラグ = 1 "
		Else
			'公開制御の場合は、選択ﾌﾗｸﾞ=0のものをﾏｽﾀに登録
			xSql = xSql &	" AND	選択フラグ = 0 "
		End If
		
		xSql = xSql &	" AND   作成日時 = '" & Request("hidCreateData") & "'"
		xSql = xSql &	" AND   照会フラグ = 0 "
		objConn.execute xSQL
		If ERR.NUMBER = 0 Then
			'■マスターログ■
			Call csInsLog(0,xSQL,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			objConn.CommitTrans
		Else
			'■エラーログ■
			Call csOutputLogTxt(err.number, "afInsertMasterHikoukaiTbl(meisai.asp):" & err.Description & "【SQL】" & xSQL, "Error","fmf100")
			objConn.RollbackTrans
			exit function
		End If
	end select
	
	call asDisplayMsg(1)	'完了メッセージ
	
	afInsertMasterHikoukaiTbl = true
	
End function
%>


<%'▲						機能2	非公開設定							▲%>


<%'▼						機能3	DLパターン設定						▼%>


<%
Sub MainDLpattern()
'************************************************************************
'*  関数名　　: MainDLpattern() 
'*  版数　　　: 001
'*  機能概要　: ダウンロードパターン用フレームセット
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴  : 2009/11/4 Rev 9.11.4 新規作成 by Seike
'*			  : 2010/07/12 Rev 10.7.12 hidden項目追加　by 神田
'************************************************************************
%>
	<frameset rows="*" frameborder="YES" border="1" framespacing="1" onload="">
		<!--コマンドボタン部分のファイル指定(上左)-->
		<frame name="frapattern" scrolling="auto" src="pattern.asp?hidKensakuJouken=<%=Request("radioKensaku")%>" marginheight="5px" marginwidth="5px">
	</frameset>
<!--フレームが使用できないブラウザでの処理-->
<noframes>
<body>
<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。
</body>
</noframes>
</html>
<%
End sub
%>


<%'▲						機能3	DLパターン設定						▲%>


<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/11/4 Rev 9.11.4 新規作成 by Seike
'************************************************************************
Dim apstrMsg	'ﾒｯｾｰｼﾞ

	select case apintMsgCd
	case 0
		apstrMsg = "表示できるメニューがありません<br>(管理者に問い合わせてください)"
	case 99
		apstrMsg = "データベースエラー<br>(管理者に問い合わせてください)"
	case 1
		apstrMsg = "登録が完了しました。"
	case 2
		apstrMsg = "一時設定が完了しました。"
	end select	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
</head>
<body>
<br><br>
<form target="fraMeisai" id=form1 name=form1>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="80%" width="200px">
	<tr align="center">
		<td NOWRAP align="center">
			<center>
			<font color="red"><strong><%=apstrMsg%></strong></font></center></td></tr>
	</table>
</form>
</body>
</html>
<% 
End sub
%>
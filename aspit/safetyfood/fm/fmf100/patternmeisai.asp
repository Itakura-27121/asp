<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : patternmeisai.asp
'*  機能概要    : 明細画面表示
'*  備考        :
'*  更新履歴    : 2009/11/4 Rev 9.11.4 新規作成  by Seike
'*              : 2010/07/12 Rev 10.7.12 検索条件をhiddenとして追加　by 神田
'*              : 2014/07/02 Rev 14.7.02 食の安心２次対応　by 樋野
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
<%'↓文字化け対策のためheadタグ以下でinclude%>
<!--#INCLUDE FILE="vbscriptConst.asp" -->
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>パターン詳細設定</title>
<style>
#containerSearch {
	position: absolute;
	top: 0;
	left: 0;
	width: calc(100% - 734px);
	height: calc(100% - 2px);
	overflow: hidden;
}
#containerSelect {
	position: absolute;
	top: 0;
	left: calc(100% - 734px);
	width: 350px;
	height: calc(100% - 2px);
	overflow: hidden;
}
#containerUpdate {
	position: absolute;
	top: 0;
	left: calc(100% - 382px);
	width: 380px;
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

    //サブウィンドウが開いている時は消す
    function asWindowChk() {
        if (parent.fraupdate_item.PatWin == null) {
            return true;
        }
        if (parent.fraupdate_item.PatWin.closed) {
            return true;
        } else {
            parent.fraupdate_item.PatWin.close();
        }
    }
-->
</script>
</head>

<%
	Dim agstrItemInfo()		'商品情報テーブル
	Dim agstrItemNumber		'商品情報テーブルカテゴリー数
	Dim agstrITFInfo()		'ITF情報テーブル
	Dim agstrITFNumber		'ITF情報テーブルカテゴリー数
	
	Dim agstrFoodMst()		'食材ﾏｽﾀ情報テーブル
	Dim agstrFoodNumber		'食材ﾏｽﾀ情報テーブルカテゴリー数
	
	Dim apstrResult			'結果格納
	Dim xSQL				'SQL文
	Dim xTempCnt		    'テンプレートカウント
	Dim xTempTbl()	        'テンプレートTbl
	Dim xIdx				'Index用変数
	Dim CreateData			'作成日時
	'メイン
	call MainDLpattern

Sub MainDLpattern()

'セッションチェック
if not cfSessionChk then exit sub

	if cfConnectDatabase = false then	'DB接続
		Call csOutputLogTxt(err.number, "MainDLpattern(patternmeisai.asp):" & err.Description & "接続ｴﾗｰ", "Error","fmf100")
		call asDisplayMsg(99)
		exit Sub
	end if
	
	'DLパターン用ワークの作成
	if afMakeWkDLpattern = false then
		exit Sub
	end if

'■HTML作成■
%>	
<body onload="frmSearchItem.submit(),frmSelectItem.submit(),frmUpdateItem.submit();">
	<%'■サーチアイテムへの値渡し■%>
	<form action="search_item.asp" method="POST" name="frmSearchItem" target="frasearch_item">
		<%'■必要基本情報■%>
		<input type="hidden" name="hidShokaiflg" value="<%=Request("hidShokaiflg")%>">
		<input type="hidden" name="hidCreateData" value="<%=CreateData%>">
		<input type="hidden" name="hidStartflg" value="<%=1%>">
		<input type="hidden" name="hidShoriTblflg" value="<%=2%>">
		<input type="hidden" name="hidPatternID"		value="<%=Request("hidPatternID")%>">
		<%'■カテゴリー情報■%>
		<%for xIdx=0 to agstrItemNumber-1%>
		<input type="hidden" name="hidItem" value="<%=agstrItemInfo(1,xIdx)%>" >
		<%next%>
		<%for xIdx=0 to agstrITFNumber-1%>
		<input type="hidden" name="hidITF" value="<%=agstrITFInfo(1,xIdx)%>" >
		<%next%>
		<input type="hidden" name="hidNaiyaku"		value="0">
		<input type="hidden" name="hidImgfile"		value="0">
		
		<%'食材ﾏｽﾀ情報%>
		<%for xIdx=0 to agstrFoodNumber-1%>
		<input type="hidden" name="hidFoodMst" value="<%=agstrFoodMst(1,xIdx)%>" >
		<%next%>
		
		<%'■検索条件を渡す■'%>
		<input type="hidden" name="hidKensakuJouken" value="<%=Request("hidKensakuJouken")%>" >
	</form>
	
	<form action="select_item.asp" method="POST" name="frmSelectItem" target="fraselect_item">
		<%'■必要基本情報を渡す■%>
		<input type="hidden" name="hidShokaiflg"	value="<%=Request("hidShokaiflg")%>">
		<input type="hidden" name="hidCreateData"	value="<%=CreateData%>">
		<input type="hidden" name="hidStartflg"		value="<%=1%>">
		<input type="hidden" name="hidShoriTblflg"	value="<%=2%>">
		<input type="hidden" name="hidPatternID"	value="<%=Request("hidPatternID")%>">
		<%'■取得したカテゴリを渡す■%>
		<%for xIdx=0 to agstrItemNumber-1%>
		<input type="hidden" name="hidItem" value="<%=agstrItemInfo(1,xIdx)%>" >
		<%next%>
		<%for xIdx=0 to agstrITFNumber-1%>
		<input type="hidden" name="hidITF" value="<%=agstrITFInfo(1,xIdx)%>" >
		<%next%>
		<input type="hidden" name="hidNaiyaku"		value="0">
		<input type="hidden" name="hidImgfile"		value="0">
		
		<%'食材ﾏｽﾀ情報%>
		<%for xIdx=0 to agstrFoodNumber-1%>
		<input type="hidden" name="hidFoodMst" value="<%=agstrFoodMst(1,xIdx)%>" >
		<%next%>
		
		<%'■検索条件を渡す■'%>
		<input type="hidden" name="hidKensakuJouken" value="<%=Request("hidKensakuJouken")%>" >
	</form>
	
	<%'■アップデートアイテムへの値渡し■%>
	<form action="update_item.asp" method="POST" name="frmUpdateItem" target="fraupdate_item">
		<%'■必要基本情報■%>
		<input type="hidden" name="hidShokaiflg" value="<%=Request("hidShokaiflg")%>">
		<input type="hidden" name="hidCreateData" value="<%=CreateData%>">
		<input type="hidden" name="hidStartflg" value="<%=1%>">
		<input type="hidden" name="hidShoriTblflg" value="<%=2%>">
		<input type="hidden" name="hidPatternID"		value="<%=Request("hidPatternID")%>">
		<%'■カテゴリー情報■%>
		<%for xIdx=0 to agstrItemNumber-1%>
		<input type="hidden" name="hidItem" value="<%=agstrItemInfo(1,xIdx)%>" >
		<%next%>
		<%for xIdx=0 to agstrITFNumber-1%>
		<input type="hidden" name="hidITF" value="<%=agstrITFInfo(1,xIdx)%>" >
		<%next%>
		<input type="hidden" name="hidNaiyaku"		value="0">
		<input type="hidden" name="hidImgfile"		value="0">
		
		<%'食材ﾏｽﾀ情報%>
		<%for xIdx=0 to agstrFoodNumber-1%>
		<input type="hidden" name="hidFoodMst" value="<%=agstrFoodMst(1,xIdx)%>" >
		<%next%>
		
		<%'■検索条件を渡す■'%>
		<input type="hidden" name="hidKensakuJouken" value="<%=Request("hidKensakuJouken")%>" >
	</form>
	
	<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*,350px,380px" onload="frmSearchItem.submit(),frmSelectItem.submit(),frmUpdateItem.submit();">
		<!--タイトル部分のファイル指定(上右)-->
		<frame name="frasearch_item" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
		<!--検索部分のファイル指定(上中)-->
		<frame name="fraselect_item" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
		<!--コマンドボタン部分のファイル指定(上左)-->
		<frame name="fraupdate_item" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
	</frameset>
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
<%end sub%>

<%
function afMakeWkDLpattern
'************************************************************************
'*  関数名　　: function afMakeWkDLpattern() 
'*  版数　　　: 001
'*  機能概要　: DLパターン用ワークの作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/11/4 Rev 9.11.4 新規作成  by Seike
'*			  : 2010/07/12 Rev 10.7.12 食材情報を追加　by 神田
'*			  : 2014/07/02 Rev 14.7.02 食の安心２次対応　by 樋野
'************************************************************************

on error resume next
	afMakeWkDLpattern = false
	'ワーク作成開始時間保管
	CreateData = cfSetDatetime()
	'ワークを削除する
	xSql = "		DELETE	WM_FDB商品情報条件設定_パターン明細 "
	xSql = xSql	& "	WHERE	SessionID	='" &	Session.SessionID & "'"
	xSql = xSql	& "	AND		作成日時	='"	&	CreateData	      &	"'"
	objConn.execute xSql
	'修正モード
	if Request("hidPatternID")<>"" then
		'M_FDB商品情報条件設定_パターンが存在するかチェック
		xSql = " SELECT パターンID "
		xSql = xSql & " FROM M_FDB商品情報条件設定_パターン "
		xSql = xSql	& " WHERE パターンID = " & Request("hidPatternID")
		objRS.Open xSql,objConn
		if not objRS.EOF then
		'存在する場合はM_FDB商品情報条件設定_パターン明細から選択フラグ取得
			xSql =			" INSERT INTO WM_FDB商品情報条件設定_パターン明細 "
			xSql = xSql &	" (SESSIONID,作成日時,マスタ識別CD,項目連番,項目名,表示順,表示フラグ,常時表示フラグ,選択フラグ,注釈ポップアップフラグ,DL表示順,商品情報ﾌﾗｸﾞ)"
			xSql = xSql	&	" SELECT '"
			xSql = xSql	&		Session.SessionID & "' AS SESSIONID "
			xSql = xSql	&	" ,	'"	& CreateData  & "' AS 作成日時 "
			xSql = xSql	&	" ,	M_FDBマスタ項目名管理.マスタ識別CD "
			xSql = xSql	&	" ,	M_FDBマスタ項目名管理.項目連番 "
			xSql = xSql	&	" ,	M_FDBマスタ項目名管理.項目名 "
			xSql = xSql	&	" ,	M_FDBマスタ項目名管理.表示順 "
			xSql = xSql	&	" ,	0 AS 表示フラグ"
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
			xSql = xSql	&	" ,	CASE WHEN M_FDB商品情報条件設定_パターン明細.項目連番 IS NULL THEN 0 ELSE 1 END AS 選択フラグ "		    
			xSql = xSql	&	" ,	CASE WHEN (注釈_ポップアップ = '' OR 注釈_ポップアップ IS NULL) THEN 0 ELSE 1 END AS 注釈ポップアップフラグ "
			xSql = xSql	&	" ,	CASE WHEN M_FDB商品情報条件設定_パターン明細.表示順 IS NULL THEN 0 ELSE M_FDB商品情報条件設定_パターン明細.表示順 END AS DL表示順"
			xSql = xSql	&	" ,	1 AS 商品情報ﾌﾗｸﾞ"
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
			xSql = xSql	&	" LEFT JOIN M_FDB商品情報条件設定_パターン明細 "
			xSql = xSql	&	" ON  M_FDBマスタ項目名管理.マスタ識別CD = M_FDB商品情報条件設定_パターン明細.マスタ識別CD "
			xSql = xSql	&	" AND M_FDBマスタ項目名管理.項目連番     = M_FDB商品情報条件設定_パターン明細.項目連番 "	
			xSql = xSql	& " AND パターンID = " & Request("hidPatternID")
			
			'■食材情報を追加■
			xSql = xSql &	" UNION ALL"
			xSql = xSql &	" SELECT "
			xSql = xSql &	"   '"	& Session.SessionID & "' AS SESSIONID "
			xSql = xSql &	" ,	'"	& CreateData & "' AS 作成日時 "
			xSql = xSql	&	" ,	M_FDBマスタ項目名管理_食材マスタ.マスタ識別CD "
			xSql = xSql	&	" ,	M_FDBマスタ項目名管理_食材マスタ.項目連番 "
			xSql = xSql	&	" ,	M_FDBマスタ項目名管理_食材マスタ.項目名 "
			xSql = xSql	&	" ,	M_FDBマスタ項目名管理_食材マスタ.表示順 "						
		    If Request("hidKensakuJouken") = "2" THEN
		        SELECT CASE CStr(Session("wk_ComType"))
		        CASE "2"
		            xSql = xSql	& " , CASE WHEN  M_FDBマスタ項目名管理_食材マスタ.項目連番 IN (7,8) THEN 1 ELSE 0 END AS 表示フラグ " 
		            xSql = xSql	& " , CASE WHEN  M_FDBマスタ項目名管理_食材マスタ.項目連番 IN (7,8) THEN 1 ELSE 0 END AS 常時表示フラグ "
		        CASE "3" 
		            xSql = xSql	& " , CASE WHEN  M_FDBマスタ項目名管理_食材マスタ.項目連番 IN (1,2) THEN 1 ELSE 0 END AS 表示フラグ " 
		            xSql = xSql	& " , CASE WHEN  M_FDBマスタ項目名管理_食材マスタ.項目連番 IN (1,2) THEN 1 ELSE 0 END AS 常時表示フラグ "
		        CASE ELSE
		            xSql = xSql	& " , 0 AS 表示フラグ "
		            xSql = xSql	& " , 0 AS 常時表示フラグ "	
		        END SELECT	
		    ELSE
		        xSql = xSql	& " , 0 AS 表示フラグ "
		        xSql = xSql	& " , 0 AS 常時表示フラグ "			
		    End If		
		    xSql = xSql	& " , CASE WHEN  M_FDB商品情報条件設定_パターン明細.項目連番 IS NULL THEN 0 ELSE 1 END AS 選択フラグ "
			xSql = xSql	&	" ,	CASE WHEN (M_FDBマスタ項目名管理_食材マスタ.注釈_ポップアップ = '' OR M_FDBマスタ項目名管理_食材マスタ.注釈_ポップアップ IS NULL) THEN 0 ELSE 1 END AS 注釈ポップアップフラグ " 
			'xSql = xSql	&	" ,	CASE WHEN M_FDB商品情報条件設定_パターン明細.表示順 IS NULL THEN 0 ELSE M_FDB商品情報条件設定_パターン明細.表示順 END AS DL表示順"
		    If Request("hidKensakuJouken") = "2" THEN
		        SELECT CASE CStr(Session("wk_ComType"))
		        CASE "2"
		            xSql = xSql	& " ,	CASE WHEN M_FDB商品情報条件設定_パターン明細.表示順 IS NULL THEN CASE WHEN M_FDBマスタ項目名管理_食材マスタ.項目連番 = 7  THEN 1 ELSE CASE WHEN M_FDBマスタ項目名管理_食材マスタ.項目連番 = 8  THEN 2 ELSE 0 END END ELSE M_FDB商品情報条件設定_パターン明細.表示順 END AS DL表示順 " 
		        CASE "3" 
		            xSql = xSql	& " ,   CASE WHEN M_FDB商品情報条件設定_パターン明細.表示順 IS NULL THEN CASE WHEN M_FDBマスタ項目名管理_食材マスタ.項目連番 = 1  THEN 1 ELSE CASE WHEN M_FDBマスタ項目名管理_食材マスタ.項目連番 = 2  THEN 2 ELSE 0 END END ELSE M_FDB商品情報条件設定_パターン明細.表示順 END AS DL表示順 " 
		        CASE ELSE
		            xSql = xSql	& " ,	CASE WHEN M_FDB商品情報条件設定_パターン明細.表示順 IS NULL THEN 0 ELSE M_FDB商品情報条件設定_パターン明細.表示順 END AS DL表示順"	
		        END SELECT	
		    ELSE
		        xSql = xSql	&	" ,	CASE WHEN M_FDB商品情報条件設定_パターン明細.表示順 IS NULL THEN 0 ELSE M_FDB商品情報条件設定_パターン明細.表示順 END AS DL表示順"				
		    End If			    
            xSql = xSql	&	" ,	0 AS 商品情報ﾌﾗｸﾞ"
			xSql = xSql &	" FROM M_FDBマスタ項目名管理_食材マスタ "
			xSql = xSql	&	" LEFT JOIN M_FDB商品情報条件設定_パターン明細 "
			xSql = xSql	&	" ON  M_FDB商品情報条件設定_パターン明細.マスタ識別CD = M_FDBマスタ項目名管理_食材マスタ.マスタ識別CD "
			xSql = xSql	&	" AND M_FDB商品情報条件設定_パターン明細.項目連番 = M_FDBマスタ項目名管理_食材マスタ.項目連番 "
			xSql = xSql	&   " AND パターンID = " & Request("hidPatternID")	
			objConn.execute xSql
			'レコードクローズ()
			objRS.Close
		'存在しない場合はエラー
		else
			Call csOutputLogTxt(err.number, "afMakeWkDLpattern(patternmeisai.asp):" & err.Description & "選択されたパターンIDのデータが消去されています。", "Error","fmf100")
			call asDisplayMsg(100)
			call cfCloseDatabase
			exit function
		end if
	'新規作成時は常時表示のもの以外を選択フラグ0で取得
	else
		xSql =			" INSERT INTO WM_FDB商品情報条件設定_パターン明細 "
		xSql = xSql &	" (SESSIONID,作成日時,マスタ識別CD,項目連番,項目名,表示順,表示フラグ,常時表示フラグ,選択フラグ,注釈ポップアップフラグ,DL表示順,商品情報ﾌﾗｸﾞ)"
		xSql = xSql	&	" SELECT '"
		xSql = xSql	&		Session.SessionID & "' AS SESSIONID "
		xSql = xSql	&	" ,	'"	& CreateData  & "' AS 作成日時 "
		xSql = xSql	&	" ,	マスタ識別CD "
		xSql = xSql	&	" ,	項目連番 "
		xSql = xSql	&	" ,	項目名 "
		xSql = xSql	&	" ,	表示順"
		xSql = xSql	&	" ,	0 AS 表示フラグ"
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
		xSql = xSql	&	" , "
		'■キーかつマスタ識別CD = 0 である項目は選択フラグ1■
		for xIdx=0 To Ubound(agarrDiaplayItemName)
			xSql = xSql	&	" 	CASE WHEN 項目名 = '" & agarrDiaplayItemName(xIdx)& "' AND マスタ識別CD = 0 THEN 1 ELSE "
		next
		xSql = xSql	&	"	0 "
		for xIdx=0 To Ubound(agarrDiaplayItemName)
			xSql = xSql	&	" END "
		next
		xSql = xSql	&	" 	AS 選択フラグ"
		'■キーかつマスタ識別CD = 0 である項目はDL表示順に数字が入る(それ以外は0)■
		xSql = xSql	&	" ,	CASE WHEN (注釈_ポップアップ = '' OR 注釈_ポップアップ IS NULL) THEN 0 ELSE 1 END AS 注釈ポップアップフラグ "
		xSql = xSql	&	" , "
		If Request("hidKensakuJouken") = "2" and (CStr(Session("wk_ComType")) = 2 or CStr(Session("wk_ComType")) = 3)THEN
		    for xIdx=0 To Ubound(agarrDiaplayItemName)
			    xSql = xSql	&	" 	CASE WHEN 項目名 = '" & agarrDiaplayItemName(xIdx)& "' AND マスタ識別CD = 0 THEN ROW_NUMBER() OVER (ORDER BY マスタ識別CD,項目連番 ) + 1  ELSE "
		    next
		    xSql = xSql	&	"	0 "
		    for xIdx=0 To Ubound(agarrDiaplayItemName)
			    xSql = xSql	&	" END "
		    next
		ELSE
		    for xIdx=0 To Ubound(agarrDiaplayItemName)
			    xSql = xSql	&	" 	CASE WHEN 項目名 = '" & agarrDiaplayItemName(xIdx)& "' AND マスタ識別CD = 0 THEN ROW_NUMBER() OVER (ORDER BY マスタ識別CD,項目連番 ) - 1  ELSE "
		    next
		    xSql = xSql	&	"	0 "
		    for xIdx=0 To Ubound(agarrDiaplayItemName)
			    xSql = xSql	&	" END "
		    next		
		END IF
		xSql = xSql	&	" AS DL表示順 "
		xSql = xSql	&	", 1 AS 商品情報ﾌﾗｸﾞ "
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
							
		'■食材情報を追加■
		xSql = xSql &	" UNION ALL"
		xSql = xSql &	" SELECT "
		xSql = xSql &	"   '"	& Session.SessionID & "' AS SESSIONID "
		xSql = xSql &	" ,	'"	& CreateData & "' AS 作成日時 "
		xSql = xSql	&	" ,	マスタ識別CD "
		xSql = xSql	&	" ,	項目連番 "
		xSql = xSql	&	" ,	項目名 "
		xSql = xSql	&	" ,	表示順 "
		xSql = xSql	&	" ,	0 AS 表示フラグ "
		If Request("hidKensakuJouken") = "2" THEN
		    SELECT CASE CStr(Session("wk_ComType"))
		    CASE "2" 
		        xSql = xSql	& " , CASE WHEN  項目連番 IN (7,8) THEN 1 ELSE 0 END AS 常時表示フラグ "
		        xSql = xSql	& " , CASE WHEN  項目連番 IN (7,8) THEN 1 ELSE 0 END AS 選択フラグ "
		    CASE "3" 
		        xSql = xSql	& " , CASE WHEN  項目連番 IN (1,2) THEN 1 ELSE 0 END AS 常時表示フラグ "
		        xSql = xSql	& " , CASE WHEN  項目連番 IN (1,2) THEN 1 ELSE 0 END AS 選択フラグ "
		    CASE ELSE
		        xSql = xSql	& " , 0 AS 常時表示フラグ "
		        xSql = xSql	& " , 0 AS 選択フラグ "
		    END SELECT
		ELSE
		    xSql = xSql	& " , 0 AS 常時表示フラグ "
		    xSql = xSql	& " , 0 AS 選択フラグ "				
		End If
		xSql = xSql	&	" ,	CASE WHEN (注釈_ポップアップ = '' OR 注釈_ポップアップ IS NULL) THEN 0 ELSE 1 END AS 注釈ポップアップフラグ " 
		If Request("hidKensakuJouken") = "2" THEN
            SELECT CASE CStr(Session("wk_ComType"))
		    CASE "2" 
		        xSql = xSql	& " , CASE WHEN  項目連番 = 7 THEN 1 ELSE (CASE WHEN  項目連番 = 8 THEN 2 ELSE 0 END) END AS DL表示順 "
		    CASE "3" 
		        xSql = xSql	& " , CASE WHEN  項目連番 = 1 THEN 1 ELSE (CASE WHEN  項目連番 = 2 THEN 2 ELSE 0 END) END AS DL表示順 "
		    CASE ELSE
		        xSql = xSql	& " , 0 AS DL表示順 "
		    END SELECT
		ELSE
		    xSql = xSql	& " , 0 AS DL表示順 "
		END IF		
		xSql = xSql	&	" ,	0 AS 商品情報ﾌﾗｸﾞ "
		xSql = xSql &	" FROM M_FDBマスタ項目名管理_食材マスタ "			
		objConn.execute xSQL
	end if
	
	If ERR.NUMBER = 0 Then
	Else
	'ｴﾗｰﾛｸﾞ
		Call csOutputLogTxt(err.number, "afMakeWkDLpattern(patternmeisai.asp):" & err.Description & "【SQL】" & xSQL, "Error","fmf100")
		call asDisplayMsg(99)
		call cfCloseDatabase
		exit function
	End If
	'M_FDBﾏｽﾀｶﾃｺﾞﾘｰ管理から商品情報のカテゴリー取得
	xSql = " SELECT ﾏｽﾀ識別CD,ｶﾃｺﾞﾘｰCD,ｶﾃｺﾞﾘｰ名称 "
	xSql = xSql & " FROM M_FDBﾏｽﾀｶﾃｺﾞﾘｰ管理 "
	xSql = xSql & " WHERE ﾏｽﾀ識別CD=0 "
	apstrResult = cfMkArraySearchData(xSQL,agstrItemNumber,agstrItemInfo,false)
	if apstrResult = SQL_NG then
		'■エラーログ■
		Call csOutputLogTxt(err.number, "afMakeWkDLpattern(patternmeisai.asp):" & err.Description & "【SQL】" & xSQL, "Error","fmf100")
		call asDisplayMsg(99)
		call cfCloseDatabase
		exit function
	end if
	'M_FDBﾏｽﾀｶﾃｺﾞﾘｰ管理からITF情報のカテゴリー取得
	xSql = " SELECT ﾏｽﾀ識別CD,ｶﾃｺﾞﾘｰCD,ｶﾃｺﾞﾘｰ名称 "
	xSql = xSql & " FROM M_FDBﾏｽﾀｶﾃｺﾞﾘｰ管理 "
	xSql = xSql & " WHERE ﾏｽﾀ識別CD=1 "
	apstrResult = cfMkArraySearchData(xSQL,agstrITFNumber,agstrITFInfo,false)
	if apstrResult = SQL_NG then
		'■エラーログ■
		Call csOutputLogTxt(err.number, "afMakeWkDLpattern(patternmeisai.asp):" & err.Description & "【SQL】" & xSQL, "Error","fmf100")
		call asDisplayMsg(99)
		call cfCloseDatabase
		exit function
	end if

	'M_FDBﾏｽﾀｶﾃｺﾞﾘｰ管理から食材ﾏｽﾀ情報のカテゴリー取得
	xSql = " SELECT ﾏｽﾀ識別CD,ｶﾃｺﾞﾘｰCD,ｶﾃｺﾞﾘｰ名称 "
	xSql = xSql & " FROM M_FDBﾏｽﾀｶﾃｺﾞﾘｰ管理 "
	xSql = xSql & " WHERE ﾏｽﾀ識別CD=9 "
	xSql = xSql & " AND ｶﾃｺﾞﾘｰCD IN "
	xSql = xSql & " (SELECT ｶﾃｺﾞﾘｰCD "
	xSql = xSql & "  FROM M_FDBﾏｽﾀ項目名管理_食材ﾏｽﾀ "
	xSql = xSql & "  WHERE 利用者区分 = " & SESSION("wk_ComType") & ")"
	apstrResult = cfMkArraySearchData(xSQL,agstrFoodNumber,agstrFoodMst,false)
	if apstrResult = SQL_NG then
		'■エラーログ■
		Call csOutputLogTxt(err.number, "afMakeWkDLpattern(patternmeisai.asp):" & err.Description & "【SQL】" & xSQL, "Error","fmf100")
		call asDisplayMsg(99)
		call cfCloseDatabase
		exit function
	end if
	
	call cfCloseDatabase

	afMakeWkDLpattern = true

end function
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
'*  更新履歴  : 2009/11/4 Rev 9.11.4 新規作成 by Seike
'************************************************************************
Dim apstrMsg	'ﾒｯｾｰｼﾞ

	select case apintMsgCd
	case 0
		apstrMsg = "表示できるメニューがありません<br>(管理者に問い合わせてください)"
	case 99
		apstrMsg = "データベースエラー<br>(管理者に問い合わせてください)"
	case 100
		apstrMsg = "選択されたパターンIDのデータが<br>消去されています。"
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
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="200px">
	<tr align="center">
		<td NOWRAP align="center">
			<center>
			<font color="red"><strong><%=apstrMsg%></strong></font></center></td></tr>
	<tr align="center">
		<td NOWRAP align="center">
			<center>
			<input type="button" value="閉じる" onclick="top.window.close();"></center></td></tr>
	</table>
</form>
</body>
</html>
<% 
End sub
%>
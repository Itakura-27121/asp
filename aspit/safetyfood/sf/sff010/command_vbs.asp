<!-- Rev13.09.18 command_vbs.asp -->
<%
Response.Charset = "Shift_JIS"

'■定数宣言
'画像パス - カテゴリボタン
Const P_CON_IMG_CMD_CATEGORY_PRE	= "../sff010/images/btn_page_prev.gif"	'カテゴリ名表示用ボタン(前へ移動)
Const P_CON_IMG_CMD_CATEGORY_NEXT	= "../sff010/images/btn_page_next.gif"	'カテゴリ名表示用ボタン(次へ移動)
'Index値
Const P_PATTERNID			= 0		'パターンID
Const P_DATACATEGORY		= 1		'データカテゴリ
Const P_DATACATEGORY_NAME	= 2		'データカテゴリ名称
Const P_COMMAND_PIC			= 3		'コマンド画像
Const P_KOMOKU_CATEGORY		= 2		'項目カテゴリ
Const P_KOMOKU_CATEGORY_NAME= 3		'項目カテゴリ名称
Const P_PROCEDURE			= 4		'プロシージャー
Const P_SPECIAL_LAYOUT		= 5		'特殊レイアウトフラグ
'項目ｶﾃｺﾞﾘ特定値
Const P_CON_DATA_CATEGORY_HINSHITSU_ZOKUSEI_2 = 4    '品質属性２

'■変数宣言
'コマンド部表示内容
Dim apCommand_BtnCnt		'コマンド部のボタン表示数
Dim apCommand_BtnTbl()		'コマンド部のボタン表示データ
Dim apCommand_CategoryCnt	'コマンド部のカテゴリボタン表示数
Dim apCommand_CategoryTbl()	'コマンド部のカテゴリボタン表示データ

%>

<%
Function afInitialize_CommandBtn()
'************************************************************************
'*  関数名		: Function afInitialize_CommandBtn() 
'*  機能概要	: コマンド部の出力パターンカテゴリ取得処理
'*  引数		: なし
'*  戻り値		: True:成功 False:失敗
'*  備考		: 
'*  更新履歴	: Rev11.10.11 新規作成 by 土井
'*              : Rev 13.8.8  国分ｸﾞﾙｰﾌﾟ外表示対応 by tamura
'************************************************************************
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
		
	afInitialize_CommandBtn = False

	'出力パターン取得
	xSql = ""
	xSql = xSql & " SELECT TOP(1) MNT_DFS出力ﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝID"
	xSql = xSql & " FROM MNT_DFS出力ﾊﾟﾀｰﾝ"
	xSql = xSql & " WHERE MNT_DFS出力ﾊﾟﾀｰﾝ.出力区分 = 0"
	xSql = xSql & "		AND MNT_DFS出力ﾊﾟﾀｰﾝ.企業区分 IN (0, " & CInt(SESSION("Wk_ComType")) & ")"
	xSql = xSql & "		AND MNT_DFS出力ﾊﾟﾀｰﾝ.企業CD IN (0, " & CLng(SESSION("Wk_ComCd")) & ")"
	If Session("KokubuGroupType") = P_CON_KOKUBU_GROUPTYPE_GROUPOUT or agstrProgramGroupOutFlg = P_CON_KOKUBU_GROUPTYPE_GROUPOUT Then
		xSql = xSql & "		AND ASP区分 = " & P_CON_KOKUBU_GROUPTYPE_GROUPOUT
	Else
		xSql = xSql & "		AND ASP区分 = " & P_CON_KOKUBU_GROUPTYPE_GROUP
	End if
	xSql = xSql & " ORDER BY MNT_DFS出力ﾊﾟﾀｰﾝ.企業CD DESC"
	xSql = xSql & ", MNT_DFS出力ﾊﾟﾀｰﾝ.企業区分 DESC"
	'SQL実行
	Select Case cfMkArraySearchDataSecond(xSql, xTempCnt, xTempTbl, False)
	Case SQL_NG
		agintDefault_ErrCd = 99
		Call csOutputLogTxt(err.number, "afInitialize_CommandBtn(common_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
		Exit Function
	Case SQL_DATA_NONE
		agintDefault_ErrCd = 1
		Exit Function
	End Select	'正常終了

	'出力パターンカテゴリ取得
	xSql = ""
	xSql = xSql & " SELECT MNT_DFS出力ﾊﾟﾀｰﾝｶﾃｺﾞﾘ.ﾊﾟﾀｰﾝID"
	xSql = xSql & ", MNT_DFS出力ﾊﾟﾀｰﾝｶﾃｺﾞﾘ.ﾃﾞｰﾀｶﾃｺﾞﾘ"
	xSql = xSql & ", MNT_DFS出力ﾊﾟﾀｰﾝｶﾃｺﾞﾘ.ﾃﾞｰﾀｶﾃｺﾞﾘ名称"
	xSql = xSql & ", MNT_DFS出力ﾊﾟﾀｰﾝｶﾃｺﾞﾘ.ｺﾏﾝﾄﾞ画像"
	xSql = xSql & " FROM MNT_DFS出力ﾊﾟﾀｰﾝｶﾃｺﾞﾘ"
	xSql = xSql & " WHERE MNT_DFS出力ﾊﾟﾀｰﾝｶﾃｺﾞﾘ.ﾊﾟﾀｰﾝID = " & CLng(xTempTbl(0,0))
	xSql = xSql & " GROUP BY MNT_DFS出力ﾊﾟﾀｰﾝｶﾃｺﾞﾘ.ﾊﾟﾀｰﾝID"
	xSql = xSql & ", MNT_DFS出力ﾊﾟﾀｰﾝｶﾃｺﾞﾘ.ﾃﾞｰﾀｶﾃｺﾞﾘ"
	xSql = xSql & ", MNT_DFS出力ﾊﾟﾀｰﾝｶﾃｺﾞﾘ.ﾃﾞｰﾀｶﾃｺﾞﾘ名称"
	xSql = xSql & ", MNT_DFS出力ﾊﾟﾀｰﾝｶﾃｺﾞﾘ.ｺﾏﾝﾄﾞ画像"
	xSql = xSql & " ORDER BY MNT_DFS出力ﾊﾟﾀｰﾝｶﾃｺﾞﾘ.ﾃﾞｰﾀｶﾃｺﾞﾘ"
	'SQL実行
	Select Case cfMkArraySearchDataSecond(xSql, apCommand_BtnCnt, apCommand_BtnTbl, False)
	Case SQL_NG
		agintDefault_ErrCd = 99
		Call csOutputLogTxt(err.number, "afInitialize_CommandBtn(common_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
		Exit Function
	Case SQL_DATA_NONE
		agintDefault_ErrCd = 1
		Exit Function
	End Select	'正常終了

	afInitialize_CommandBtn = True
	
End Function
%>

<%
Function afInitialize_CommandCategory(xPatternID, xDataCategory)
'************************************************************************
'*  関数名		: Function afInitialize_CommandCategory() 
'*  機能概要	: コマンド部の出力パターンカテゴリ取得処理
'*  引数		: xPatternID：パターンID
'*  　　		: xDataCategory：データカテゴリ区分
'*  戻り値		: True:成功 False:失敗
'*  備考		: 
'*  更新履歴	: Rev11.10.11 新規作成 by 土井
'               : Rev13.09.18 デフォルト画面対応 by 内田
'*              : Rev 16.11.16 No.16_037 国分商品検索画面改修(「品質属性２」に関して一時的に非表示にする) by 藤本 
'************************************************************************
	Dim xSql
		
	afInitialize_CommandCategory = False

	xSql = ""
	xSql = xSql & " SELECT MNT_DFS出力ﾊﾟﾀｰﾝｶﾃｺﾞﾘ.ﾊﾟﾀｰﾝID"
	xSql = xSql & ", MNT_DFS出力ﾊﾟﾀｰﾝｶﾃｺﾞﾘ.ﾃﾞｰﾀｶﾃｺﾞﾘ"
	xSql = xSql & ", MNT_DFS出力ﾊﾟﾀｰﾝｶﾃｺﾞﾘ.項目ｶﾃｺﾞﾘ"
	xSql = xSql & ", MNT_DFS出力ﾊﾟﾀｰﾝｶﾃｺﾞﾘ.項目ｶﾃｺﾞﾘ名称"
	xSql = xSql & ", MNT_DFS出力ﾊﾟﾀｰﾝｶﾃｺﾞﾘ.ﾌﾟﾛｼｰｼﾞｬｰ"
	xSql = xSql & ", MNT_DFS出力ﾊﾟﾀｰﾝｶﾃｺﾞﾘ.特殊ﾚｲｱｳﾄﾌﾗｸﾞ"
	xSql = xSql & " FROM MNT_DFS出力ﾊﾟﾀｰﾝｶﾃｺﾞﾘ"
	xSql = xSql & " WHERE MNT_DFS出力ﾊﾟﾀｰﾝｶﾃｺﾞﾘ.ﾊﾟﾀｰﾝID = " & CLng(xPatternID)
	xSql = xSql & "		AND MNT_DFS出力ﾊﾟﾀｰﾝｶﾃｺﾞﾘ.ﾃﾞｰﾀｶﾃｺﾞﾘ = " & CInt(xDataCategory)
	If Trim(CStr(Request("hidJICode"))) = "" or Trim(CStr(Request("hidJICode"))) = "0" Then
		'データ照会から複数指定で呼び出された(JIコード指定なし)時は初期表示なし
		xSql = xSql & "		AND MNT_DFS出力ﾊﾟﾀｰﾝｶﾃｺﾞﾘ.特殊ﾚｲｱｳﾄﾌﾗｸﾞ = 0"
	End If
	
	'---!!!品質属性２について、一時的に非表示にし選択できないようにする(元に戻す場合は下のAND条件１行を削除)!!!
	xSql = xSql & "		AND MNT_DFS出力ﾊﾟﾀｰﾝｶﾃｺﾞﾘ.項目ｶﾃｺﾞﾘ <> " & P_CON_DATA_CATEGORY_HINSHITSU_ZOKUSEI_2
	
	xSql = xSql & " ORDER BY MNT_DFS出力ﾊﾟﾀｰﾝｶﾃｺﾞﾘ.表示順,MNT_DFS出力ﾊﾟﾀｰﾝｶﾃｺﾞﾘ.項目ｶﾃｺﾞﾘ"
	'SQL実行
	Select Case cfMkArraySearchDataSecond(xSql, apCommand_CategoryCnt, apCommand_CategoryTbl, False)
	Case SQL_NG
		agintDefault_ErrCd = 99
		Call csOutputLogTxt(err.number, "afInitialize_CommandCategory(common_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
		Exit Function
	Case SQL_DATA_NONE
		agintDefault_ErrCd = 1
		Exit Function
	End Select	'正常終了

	afInitialize_CommandCategory = True
	
End Function
%>

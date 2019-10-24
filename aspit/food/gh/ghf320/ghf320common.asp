<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<%
'************************************************************************
'*  ファイル名　　: common.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 共通処理
'*  備考　　　　　:
'*  更新履歴　　　: 2010/10/05 Rev 10.10.5 版数を001とする  by 土井
'*  更新履歴　　　: 2011/06/15 Rev 11.6.15 CK在庫対応  by 神田
'*          　　　: Rev 14.10.30  食材単位管理の場合に管理対象外企業のデータも加味されていたバグ対応  by 土井
'************************************************************************
%>
<%
Dim ZAIKO_STYLESHEET				'スタイルシート
Dim ZAIKO_TABLE_BORDERCOLOR			'テーブルボーダーカラー
Dim ZAIKO_TABLE_BORDERCOLORDARK		'テーブルボーダーダークカラー
Dim ZAIKO_TABLE_BORDERCOLORLIGHT	'テーブルボーダーライトカラー
Dim ZAIKO_TABLE_TITLE				'テーブルタイトルカラー
Dim ZAIKO_TABLE_TITLE_SEARCH		'テーブル検索タイトルカラー
Dim ZAIKO_TABLE_FIELD				'テーブルフィールドカラー
Dim ZAIKO_TABLE_SUBFIELD			'テーブルサブフィールドカラー
Dim ZAIKO_TABLE_FIELD_ERR			'テーブルフィールドエラーカラー
Dim ZAIKO_ERR_COLOR					'エラーカラー
Dim ZAIKO_KEI_FIELD					'小計フォールドカラー
Dim ZAIKO_TABLE_SUBFIELD2			'テーブルサブフィールドカラー2
	
	'セッションチェック
	call cfSessionChk

	ZAIKO_ERR_COLOR = "Salmon"
	ZAIKO_KEI_FIELD = "#D3D3D3"

	if cstr(SESSION("wk_ComType")) = CON_SIIRE then
		'仕入先の場合
		ZAIKO_STYLESHEET = GG_STYLESHEET
		ZAIKO_TABLE_BORDERCOLOR = GG_TABLE_BORDERCOLOR
		ZAIKO_TABLE_BORDERCOLORDARK = GG_TABLE_BORDERCOLORDARK 
		ZAIKO_TABLE_BORDERCOLORLIGHT = GG_TABLE_BORDERCOLORLIGHT
		ZAIKO_TABLE_TITLE = GG_TABLE_TITLE
		ZAIKO_TABLE_FIELD = GG_TABLE_FIELD
		ZAIKO_TABLE_SUBFIELD = GG_TABLE_SUBFIELD
		ZAIKO_TABLE_SUBFIELD2 = "peru"
		ZAIKO_TABLE_TITLE_SEARCH = GG_TABLE_TITLE_SEARCH
		
	else
		'外食企業の場合
		ZAIKO_STYLESHEET = ORDER_STYLESHEET
		ZAIKO_TABLE_BORDERCOLOR = ORDER_TABLE_BORDERCOLOR
		ZAIKO_TABLE_BORDERCOLORDARK = ORDER_TABLE_BORDERCOLORDARK
		ZAIKO_TABLE_BORDERCOLORLIGHT = ORDER_TABLE_BORDERCOLORLIGHT
		ZAIKO_TABLE_TITLE = ORDER_TABLE_TITLE
		ZAIKO_TABLE_FIELD = ORDER_TABLE_FIELD
		ZAIKO_TABLE_SUBFIELD = "dodgerblue"
		ZAIKO_TABLE_SUBFIELD2 = "DarkTurquoise"
		ZAIKO_TABLE_TITLE_SEARCH = ORDER_TABLE_TITLE_SEARCH

	end if

%>

<%
Function afGetKigyo()
'************************************************************************
'*  関数名　　: function afGetKigyo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の企業データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする  by 土井
'*  更新履歴　: 2011/06/15 Rev 11.6.15 CK在庫対応  by 神田
'************************************************************************
Dim xSql	'SQL文
Dim xResult	'結果フラグ
Dim aplngIdx	'ループカウンタ

	afGetKigyo = False
			   
	xSql = "SELECT M_取引設定.企業CD, M_企業.企業略称"
	xSql = xSql & " FROM M_取引設定"
	xSql = xSql & " INNER JOIN M_企業 ON (M_取引設定.企業CD = M_企業.企業CD) "
	xSql = xSql & " INNER JOIN M_食材在庫情報_卸 ON (M_取引設定.企業CD = M_食材在庫情報_卸.企業CD"
	xSql = xSql &                              " AND M_取引設定.仕入先CD = M_食材在庫情報_卸.業者CD)"
	xSql = xSql & " WHERE M_取引設定.仕入先CD = " & aglngLoginKigyoCd
	xSql = xSql & "   AND M_取引設定.卸在庫管理使用区分 = 1"
	xSql = xSql & "   AND M_食材在庫情報_卸.在庫管理区分1 <> 0"
	xSql = xSql & " GROUP BY M_取引設定.企業CD, M_企業.企業略称"
	xSql = xSql & " ORDER BY M_取引設定.企業CD"
	
	xResult = cfMkArraySearchData(xSql, agintKigyoDataCnt, agstrKigyoDataTbl, false)
	select case xResult
		case SQL_NG
			Call csOutputLogTxt(Err.number, "afGetKigyo(kensaku.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			agintError = 99
			exit function
		case SQL_DATA_NONE
			agintError = 1
			exit function
		case SQL_SUCCESS
	end select

	afGetKigyo = True
	
End Function
%>

<%
Function afGetSiiresaki()
'************************************************************************
'*  関数名　　: Function afGetSiiresaki() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の仕入先データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする  by 土井
'*  更新履歴　: 2011/06/15 Rev 11.6.15 条件にM_食材在庫情報_卸も追加 by 神田
'************************************************************************
Dim xSql	'SQL文
Dim xResult	'結果フラグ
Dim aplngIdx	'ループカウンタ

	afGetSiiresaki = False
			   
	If Cstr(SESSION("wk_ComType")) = CON_HONBU Then		
	'外食企業本部ログイン時
		xSql = "SELECT M_取引設定.仕入先CD, M_仕入先.仕入先略称"
		xSql = xSql & " FROM M_取引設定"
		xSql = xSql & " INNER JOIN M_仕入先 ON (M_取引設定.仕入先CD = M_仕入先.仕入先CD) "
		xSql = xSql & " INNER JOIN M_食材在庫情報_卸 ON (M_取引設定.企業CD = M_食材在庫情報_卸.企業CD"
		xSql = xSql &                              " AND M_取引設定.仕入先CD = M_食材在庫情報_卸.業者CD)"
		xSql = xSql & " WHERE M_取引設定.企業CD = " & aglngLoginKigyoCd
		xSql = xSql & "   AND M_取引設定.卸在庫管理使用区分 = 1"
		xSql = xSql & "   AND M_食材在庫情報_卸.在庫管理区分1 <> 0"
		xSql = xSql & " GROUP BY M_取引設定.仕入先CD, M_仕入先.仕入先略称"
		xSql = xSql & " ORDER BY M_取引設定.仕入先CD"
	Else
	'外食企業店舗ログイン時
		xSql = "SELECT M_店舗仕入先選択.仕入先CD, M_仕入先.仕入先略称"
		xSql = xSql & " FROM M_店舗仕入先選択"
		xSql = xSql & " INNER JOIN M_仕入先 ON (M_店舗仕入先選択.仕入先CD = M_仕入先.仕入先CD)"
		xSql = xSql & " INNER JOIN M_取引設定 ON (M_店舗仕入先選択.仕入先CD = M_取引設定.仕入先CD"
		xSql = xSql &                       " AND M_店舗仕入先選択.企業CD = M_取引設定.企業CD)"
		xSql = xSql & " INNER JOIN M_食材在庫情報_卸 ON (M_店舗仕入先選択.企業CD = M_食材在庫情報_卸.企業CD"
		xSql = xSql &                              " AND M_店舗仕入先選択.仕入先CD = M_食材在庫情報_卸.業者CD)"
		xSql = xSql & " WHERE M_店舗仕入先選択.企業CD = " & aglngLoginKigyoCd
		xSql = xSql & "   AND M_店舗仕入先選択.店舗CD = " & aglngLoginTenpoEigyosyoCd
		xSql = xSql & "   AND M_取引設定.卸在庫管理使用区分 = 1"
		xSql = xSql & "   AND M_食材在庫情報_卸.在庫管理区分1 <> 0"
		xSql = xSql & " GROUP BY M_店舗仕入先選択.仕入先CD, M_仕入先.仕入先略称"
		xSql = xSql & " ORDER BY M_店舗仕入先選択.仕入先CD"
	End If
	xResult = cfMkArraySearchData(xSql, agintSiiresakiDataCnt, agstrSiiresakiDataTbl, false)
	select case xResult
		case SQL_NG
			Call csOutputLogTxt(Err.number, "afGetSiiresaki(kensaku.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			agintError = 99
			exit function
		case SQL_DATA_NONE
			agintError = 1
			exit function
		case SQL_SUCCESS
	end select

	afGetSiiresaki = True

End Function
%>

<%
Function afGetEigyosyo()
'************************************************************************
'*  関数名　　: Function afGetEigyosyo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の営業所データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする  by 土井
'************************************************************************
Dim xSql	'SQL文
Dim xResult	'結果フラグ
Dim aplngIdx	'ループカウンタ

	afGetEigyosyo = False
			   
	If Cstr(SESSION("wk_ComType")) = CON_SIIRE Then		
	'仕入先ログイン時
		xSql = "SELECT 営業所CD, 営業所名称"
		xSql = xSql & " FROM M_仕入先営業所"
		xSql = xSql & " WHERE 仕入先CD = " & aglngLoginKigyoCd
		xSql = xSql & " ORDER BY 営業所CD"

	ElseIf Cstr(SESSION("wk_ComType")) = CON_HONBU Then
	'外食企業本部ログイン時
		xSql = "SELECT  M_企業仕入先.仕入先CD, 0, '設定なし'"
		xSql = xSql & " FROM M_企業仕入先"
		xSql = xSql & " WHERE M_企業仕入先.企業CD = " & aglngLoginKigyoCd
		xSql = xSql & " UNION ALL "
		xSql = xSql & "SELECT  DISTINCT M_仕入先営業所設定.仕入先CD, M_仕入先営業所設定.営業所CD, M_仕入先営業所.営業所名称"
		xSql = xSql & " FROM M_仕入先営業所設定"
		xSql = xSql & " INNER JOIN M_仕入先営業所"
		xSql = xSql & " ON (M_仕入先営業所設定.仕入先CD = M_仕入先営業所.仕入先CD AND M_仕入先営業所設定.営業所CD = M_仕入先営業所.営業所CD)"
		xSql = xSql & " WHERE M_仕入先営業所設定.企業CD = " & aglngLoginKigyoCd
		xSql = xSql & " UNION ALL "
		xSql = xSql & "SELECT  M_企業仕入先.仕入先CD, -9999, '全営業所'"
		xSql = xSql & " FROM M_企業仕入先"
		xSql = xSql & " WHERE M_企業仕入先.企業CD = " & aglngLoginKigyoCd
		xSql = xSql & " ORDER BY 1, 2"

	Else
	'外食企業店舗ログイン時
		xSql = "SELECT DISTINCT M_店舗仕入先選択.仕入先CD, 0, '設定なし'"
		xSql = xSql & " FROM M_店舗仕入先選択"
		xSql = xSql & " WHERE 企業CD = " & aglngLoginKigyoCd
		xSql = xSql & " AND 店舗CD = " & aglngLoginTenpoEigyosyoCd
		xSql = xSql & " UNION ALL "
		xSql = xSql & "SELECT M_仕入先営業所設定.仕入先CD, M_仕入先営業所設定.営業所CD, M_仕入先営業所.営業所名称"
		xSql = xSql & " FROM M_仕入先営業所設定"
		xSql = xSql & " INNER JOIN M_仕入先営業所"
		xSql = xSql & " ON (M_仕入先営業所設定.仕入先CD = M_仕入先営業所.仕入先CD AND M_仕入先営業所設定.営業所CD = M_仕入先営業所.営業所CD)"
		xSql = xSql & " WHERE M_仕入先営業所設定.企業CD = " & aglngLoginKigyoCd
		xSql = xSql & " AND M_仕入先営業所設定.店舗CD = " & aglngLoginTenpoEigyosyoCd
		xSql = xSql & " UNION ALL "
		xSql = xSql & "SELECT DISTINCT M_店舗仕入先選択.仕入先CD, -9999, '全営業所'"
		xSql = xSql & " FROM M_店舗仕入先選択"
		xSql = xSql & " WHERE 企業CD = " & aglngLoginKigyoCd
		xSql = xSql & " AND 店舗CD = " & aglngLoginTenpoEigyosyoCd
		xSql = xSql & " ORDER BY 1, 2"

	End If
	
	agblnEigyosyoResultFlg = cfMkArraySearchData(xSql, agintEigyosyoDataCnt, agstrEigyosyoDataTbl, false)
	select case xResult
		case SQL_NG
			Call csOutputLogTxt(Err.number, "afGetEigyosyo(kensaku.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			agintError = 99
			exit function
		case SQL_DATA_NONE
		case SQL_SUCCESS
	end select

	afGetEigyosyo = True

End Function
%>

<%
Function afGetDaibunruiM()
'************************************************************************
'*  関数名　　: Function afGetDaibunruiM() 
'*  版数　　　: 001
'*  機能概要　: 検索条件部の大分類データの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする  by 土井
'************************************************************************
Dim xSql	'SQL文
Dim xResult	'結果フラグ
Dim aplngIdx	'ループカウンタ

	afGetDaibunruiM = false

	xSql = "SELECT 大分類CD, 大分類名称 "
	xSql = xSql & "FROM M_大分類 "
	xSql = xSql & "WHERE 企業CD = " & aglngLoginKigyoCd & " "
	xSql = xSql & "ORDER BY 大分類CD"

	xResult = cfMkArraySearchData(xSql, agintDaibunruiDataCnt, agstrDaibunruiDataTbl, false)
	select case xResult
		case SQL_NG
			Call csOutputLogTxt(Err.number, "afGetDaibunruiM(kensaku.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			agintError = 99
			exit function
		case SQL_DATA_NONE
		case SQL_SUCCESS
	end select

	afGetDaibunruiM = true

End Function
%>

<%
Function afDeleteWorkTbl(pTblName)
'************************************************************************
'*  関数名　　: function afDeleteWorkTbl() 
'*  版数　　　: 001
'*  機能概要　: ワークテーブル削除処理
'*  引数　　　: pTblName : テーブル名
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする by 土井
'************************************************************************
Dim xSql	'SQL文
Dim xResult	'結果フラグ

	afDeleteWorkTbl = False
	
	'SQL生成
	xSql = afDeleteWorkSql(pTblName)
	'SQL実行
	objConn.execute xSql
	If err.number <> 0 Then
		Call csOutputLogTxt(err.number, "afUpdateWork(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
		agintError = 99
		Exit Function
	End If
	
	afDeleteWorkTbl = True
	
End Function
%>

<%
Function afInsertZaikoSyokaiWorkSql()
'************************************************************************
'*  関数名　　: Function afInsertZaikoSyokaiWorkSql() 
'*  版数　　　: 001
'*  機能概要　: ワークテーブルへのInsert文（WH_卸在庫照会用）
'*  引数　　　: 無し
'*  戻り値　　: SQL文
'*  備考　　　:
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする  by 土井
'*  更新履歴　: 2011/06/15 Rev 11.6.15 CK在庫対応  by 神田
'************************************************************************
Dim xSql	'SQL文

	afInsertZaikoSyokaiWorkSql = ""
	
	xSql = ""
	'Insert句
	xSql = xSql & " INSERT INTO WH_卸在庫照会"
	xSql = xSql & " (SESSIONID, 作成日時, 業者CD, 営業所CD, 営業所名, 企業CD, 企業名"
	xSql = xSql & ", 業者食材CD, 業者食材名, 規格, 単位名, 在庫管理単位, 入数, 在庫管理区分1, 在庫管理区分2"
	xSql = xSql & ", 前日理論在庫数, 入庫予定数, 出庫確定数, 出庫予定数, 出庫可能残, 企業食材CD, 企業食材名称"
	xSql = xSql & ", 警告数, 入庫未確定数)"
	'Select句
	xSql = xSql & " SELECT DISTINCT '" & agstrSessionID & "'"
	xSql = xSql & ", '" & agstrDateTime & "'"
	xSql = xSql & ", M_食材在庫情報_卸.業者CD"
	xSql = xSql & ", CASE WHEN M_食材在庫情報_卸.在庫管理区分2 = 1 THEN -1 ELSE M_営業所.営業所CD END AS 営業所CD"
	xSql = xSql & ", CASE WHEN M_食材在庫情報_卸.在庫管理区分2 = 1 THEN '仕入先単位' ELSE ("
	xSql = xSql & "			CASE WHEN M_営業所.営業所CD = 0 THEN '設定なし' ELSE M_営業所.営業所名称 END) END AS 営業所名"
	xSql = xSql & ", CASE WHEN M_食材在庫情報_卸.在庫管理区分1 = 1 THEN M_食材在庫情報_卸.企業CD ELSE 0 END AS 企業CD"
	xSql = xSql & ", CASE WHEN M_食材在庫情報_卸.在庫管理区分1 = 2 THEN '（食材単位で管理）'"
	xSql = xSql & "		ELSE (CASE WHEN M_食材在庫情報_卸.企業CD = 0 THEN '（企業指定なし）' ELSE M_企業.企業略称 END) END AS 企業名"
	xSql = xSql & ", M_食材在庫情報_卸.業者食材CD"
	xSql = xSql & ", M_業者企業食材.業者食材名称"
	xSql = xSql & ", M_業者企業食材.規格"	
	xSql = xSql & ", CASE WHEN M_食材在庫情報_卸.在庫管理単位 = 0 THEN M_発注単位.単位名称 ELSE M_単価単位.単位名称 END AS 在庫管理単位"
	xSql = xSql & ", M_食材在庫情報_卸.在庫管理単位"
	xSql = xSql & ", M_業者企業食材.発注入数 入数"	
	'xSql = xSql & ", CASE WHEN M_発注単位.単位CD = M_単価単位.単位CD THEN 1 ELSE M_業者企業食材.発注入数 END 入数"	
	xSql = xSql & ", M_食材在庫情報_卸.在庫管理区分1"
	xSql = xSql & ", M_食材在庫情報_卸.在庫管理区分2"
	xSql = xSql & ", 0, 0, 0, 0, 0"	
	if cstr(SESSION("wk_ComType")) <> CON_SIIRE then
		xSql = xSql & ", M_企業食材.企業食材CD, M_企業食材.企業食材名称"
	else
		xSql = xSql & ", M_業者企業食材.企業食材CD, M_業者企業食材.企業食材名称"
	end if
	xSql = xSql & ", ISNULL(M_食材在庫情報_卸.警告数,0)"
	xSql = xSql & ", 0"
	'From句
	If Cstr(SESSION("wk_ComType")) = CON_SIIRE Then
	'仕入先ﾛｸﾞｲﾝ時
	'企業単位の食材はそのまま、食材単位の食材は1ﾚｺｰﾄﾞにまとめて用いる
		xSql = xSql & "   FROM ("
		xSql = xSql & "         SELECT 業者CD,業者食材CD,企業CD,在庫管理区分1,在庫管理区分2"
		xSql = xSql & "               ,在庫管理期間開始日,在庫管理期間終了日,特売区分,在庫管理単位,警告数"
		xSql = xSql & "           FROM M_食材在庫情報_卸"
		xSql = xSql & "          WHERE 業者CD = " & aglngSelectSiiresakiCd
		If Cstr(aglngSelectKigyoCd) <> "NOSELECT" Then
			xSql = xSql & "            AND 企業CD = " & aglngSelectKigyoCd
		End If
		xSql = xSql & "            AND 在庫管理区分1 = 1"
		xSql = xSql & "          UNION ALL"
		xSql = xSql & "         SELECT 業者CD,業者食材CD,MAX(企業CD) AS 企業CD,在庫管理区分1,在庫管理区分2"
		xSql = xSql & "               ,MAX(在庫管理期間開始日) AS 在庫管理期間開始日,MAX(在庫管理期間終了日) AS 在庫期間終了日"
		xSql = xSql & "               ,MAX(特売区分) AS 特売区分,MAX(在庫管理単位) AS 在庫管理単位,MAX(警告数) AS 警告数"
		xSql = xSql & "           FROM M_食材在庫情報_卸"
		xSql = xSql & "          WHERE 業者CD = " & aglngSelectSiiresakiCd
		If Cstr(aglngSelectKigyoCd) <> "NOSELECT" Then
			xSql = xSql & "            AND 企業CD = " & aglngSelectKigyoCd
		End If
		xSql = xSql & "            AND 在庫管理区分1 = 2"
		xSql = xSql & "          GROUP BY 業者CD,業者食材CD,在庫管理区分1,在庫管理区分2"
		xSql = xSql & "        ) M_食材在庫情報_卸"
	Else
	'企業ﾛｸﾞｲﾝ時は、通常
		xSql = xSql & "  FROM M_食材在庫情報_卸"
	End If

	xSql = xSql & "	INNER JOIN M_仕入先"
	xSql = xSql & "    ON M_仕入先.仕入先CD=M_食材在庫情報_卸.業者CD"
	xSql = xSql & "	INNER JOIN M_業者企業食材"
	xSql = xSql & "    ON M_食材在庫情報_卸.業者CD=M_業者企業食材.業者CD"
	xSql = xSql & "   AND M_食材在庫情報_卸.業者食材CD=M_業者企業食材.業者食材CD"
	xSql = xSql & "   AND (M_食材在庫情報_卸.企業CD=M_業者企業食材.企業CD OR M_食材在庫情報_卸.企業CD=0)"
	xSql = xSql & "	 LEFT JOIN M_企業"
	xSql = xSql & "    ON M_企業.企業CD=M_食材在庫情報_卸.企業CD"
	xSql = xSql & "	INNER JOIN M_単位 AS M_発注単位"
	xSql = xSql & "    ON M_発注単位.単位CD=M_業者企業食材.発注単位"
	xSql = xSql & "	INNER JOIN M_単位 AS M_単価単位"
	xSql = xSql & "    ON M_単価単位.単位CD=M_業者企業食材.単価単位"
	xSql = xSql & "	INNER JOIN ("
	xSql = xSql & "       SELECT TBL_在庫.仕入先CD, TBL_在庫.業者食材CD, TBL_在庫.営業所CD, M_仕入先営業所.営業所名称, TBL_在庫.企業CD"
	xSql = xSql & "         FROM ( SELECT G_卸在庫F.仕入先CD, G_卸在庫F.業者食材CD, G_卸在庫F.営業所CD, G_卸在庫F.企業CD"
	xSql = xSql & "                  FROM G_卸在庫F"
	xSql = xSql & "                 UNION"
	xSql = xSql & "                SELECT G_卸在庫入庫予定F.仕入先CD, G_卸在庫入庫予定F.業者食材CD, G_卸在庫入庫予定F.営業所CD, G_卸在庫入庫予定F.企業CD"
	xSql = xSql & "                  FROM G_卸在庫入庫予定F"
	xSql = xSql & "                 WHERE G_卸在庫入庫予定F.入庫確定ﾌﾗｸﾞ = 0"
	xSql = xSql & "              ) TBL_在庫"
	xSql = xSql & "         LEFT JOIN M_仕入先営業所"
	xSql = xSql & "           ON TBL_在庫.仕入先CD=M_仕入先営業所.仕入先CD"
	xSql = xSql & "          AND TBL_在庫.営業所CD=M_仕入先営業所.営業所CD"
	xSql = xSql & "	           ) M_営業所"
	xSql = xSql & "    ON M_食材在庫情報_卸.業者CD=M_営業所.仕入先CD"
	xSql = xSql & "   AND M_食材在庫情報_卸.業者食材CD=M_営業所.業者食材CD"
	xSql = xSql & "   AND (M_食材在庫情報_卸.企業CD=M_営業所.企業CD OR M_営業所.企業CD=0)"
	if cstr(SESSION("wk_ComType")) <> CON_SIIRE then
		xSql = xSql & " INNER JOIN M_企業食材"
		xSql = xSql & "    ON M_企業食材.企業CD=M_業者企業食材.企業CD"
		xSql = xSql & "   AND M_企業食材.企業食材CD=M_業者企業食材.企業食材CD"
		xSql = xSql & "   AND M_企業食材.企業CD=" & aglngLoginKigyoCd
	end if
	'Where句
	xSql = xSql & " WHERE M_食材在庫情報_卸.在庫管理区分1 <> 0 "				'在庫管理対象商品
	xSql = xSql & "   AND M_食材在庫情報_卸.業者CD = " & aglngSelectSiiresakiCd	'選択仕入先分のみ抽出
	if aglngSelectEigyosyoCd <> "-9999" then									'選択営業所分のみ抽出
		xSql = xSql & " AND (M_営業所.営業所CD = " & aglngSelectEigyosyoCd & " OR M_食材在庫情報_卸.在庫管理区分2=1)"
	else
		if cstr(SESSION("wk_ComType")) = CON_TENPO then
			xSql = xSql & "   AND (M_営業所.営業所CD = 0 OR M_営業所.営業所CD IN ("
			xSql = xSql & "	      SELECT M_仕入先営業所設定.営業所CD"
			xSql = xSql & "         FROM M_仕入先営業所設定"
			xSql = xSql & "        INNER JOIN M_仕入先営業所"
			xSql = xSql & "           ON M_仕入先営業所設定.仕入先CD = M_仕入先営業所.仕入先CD"
			xSql = xSql & "          AND M_仕入先営業所設定.営業所CD = M_仕入先営業所.営業所CD"
			xSql = xSql & "        WHERE M_仕入先営業所設定.企業CD = " & aglngLoginKigyoCd
			xSql = xSql & "          AND M_仕入先営業所設定.店舗CD = " & aglngLoginTenpoEigyosyoCd
			xSql = xSql & "		  ))"
		end if
	end if
	if cstr(aglngSelectKigyoCd) <> "NOSELECT" then								'選択企業分のみ抽出
		'xSql = xSql & " AND (M_食材在庫情報_卸.企業CD = 0 OR M_食材在庫情報_卸.企業CD = " & aglngSelectKigyoCd & ")"
		xSql = xSql & "   AND M_業者企業食材.企業CD = " & aglngSelectKigyoCd
	else
		xSql = xSql & "   AND (M_食材在庫情報_卸.企業CD = 0 OR M_業者企業食材.企業CD IN ("
		xSql = xSql & "       SELECT M_企業仕入先.企業CD"
		xSql = xSql & "         FROM M_企業仕入先"
		xSql = xSql & "        INNER JOIN M_企業"
		xSql = xSql & "           ON M_企業仕入先.企業CD=M_企業.企業CD"
		xSql = xSql & "        WHERE M_企業仕入先.仕入先CD = " & aglngSelectSiiresakiCd
		xSql = xSql & "       ))"
	end if
	if aglngSelectDaibunruiCd <> "NOSELECT" then								'選択大分類コード分のみ抽出
		xSql = xSql & "   AND M_企業食材.大分類CD = " & aglngSelectDaibunruiCd
	end if
	if aglngSelectSyokuzaiCd <> "" then											'入力食材コードで抽出
		if cstr(SESSION("wk_ComType")) = CON_SIIRE then
			select case aglngSelectSyokuzaiCdJoken
			case 0	'完全一致
				xSql = xSql & "   AND M_業者企業食材.業者食材CD = '" & aglngSelectSyokuzaiCd & "'"
			case 1	'前方一致
				xSql = xSql & "   AND M_業者企業食材.業者食材CD LIKE '" & aglngSelectSyokuzaiCd & "%'"
			case 2	'後方一致
				xSql = xSql & "   AND M_業者企業食材.業者食材CD LIKE '%" & aglngSelectSyokuzaiCd & "'"
			end select
		else
			select case aglngSelectSyokuzaiCdJoken
			case 0	'完全一致	
				xSql = xSql & "   AND M_企業食材.企業食材CD = '" & aglngSelectSyokuzaiCd & "'"
			case 1	'前方一致
				xSql = xSql & "   AND M_企業食材.企業食材CD LIKE '" & aglngSelectSyokuzaiCd & "%'"
			case 2	'後方一致
				xSql = xSql & "   AND M_企業食材.企業食材CD LIKE '%" & aglngSelectSyokuzaiCd & "'"
			end select		
		end if
	end if
	if agstrSelectSyokuzaiName <> "" then										'入力食材名称で抽出
		if cstr(SESSION("wk_ComType")) = CON_SIIRE then
			xSql = xSql & "   AND M_業者企業食材.業者食材名称 LIKE '%" & agstrSelectSyokuzaiName & "%'"	
		else
			xSql = xSql & "   AND M_企業食材.企業食材名称 LIKE '%" & agstrSelectSyokuzaiName & "%'"	
		end if	
	end if
	if aglngSelectOutputChk2 = "on" then											'特売商品のみ抽出
		xSql = xSql & "   AND M_食材在庫情報_卸.特売区分 = 1 "
	end if
	if aglngSelectOutputChk1 <> "on" then										'在庫管理期間内のみ抽出(基点日)
		xSql = xSql & "   AND (M_食材在庫情報_卸.在庫管理期間開始日 <= '" & agstrSelectKikanFrom & "'"
		xSql = xSql & "   AND M_食材在庫情報_卸.在庫管理期間終了日 >= '" & agstrSelectKikanFrom & "')"
	end if
	'ORDER BY句
	xSql = xSql & " ORDER BY CASE WHEN M_食材在庫情報_卸.在庫管理区分2 = 1 THEN -1 ELSE M_営業所.営業所CD END"
	xSql = xSql & ", M_食材在庫情報_卸.業者食材CD"
	xSql = xSql & ", CASE WHEN M_食材在庫情報_卸.在庫管理区分1 = 1 THEN M_食材在庫情報_卸.企業CD ELSE 0 END" 
	
	afInsertZaikoSyokaiWorkSql = xSql

End Function
%>

<%
Function afUpdateZaikoSuryoSql(pIndex)
'************************************************************************
'*  関数名　　: Function afUpdateZaikoSuryoSql() 
'*  版数　　　: 001
'*  機能概要　: ワークテーブルへのUpdate文
'*  引数　　　: pIndex : 配列のIndex
'*  戻り値　　: SQL文
'*  備考　　　:
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする  by 土井
'*  更新履歴　: 2011/06/15 Rev 11.6.15 CK在庫対応  by 神田
'*      　　　: Rev 14.10.30  食材単位管理の場合に管理対象外企業のデータも加味されていたバグ対応  by 土井
'************************************************************************
Dim xSql	'SQL文

	afUpdateZaikoSuryoSql = ""
	
	xSql = ""
	'Update文
	xSql = xSql & " UPDATE WH_卸在庫照会 SET"

	'**前日理論在庫数
	xSql = xSql & " 前日理論在庫数 = ISNULL(("
	xSql = xSql & "		SELECT ISNULL(SUM(理論残),0) - "
	xSql = xSql & "			("
	xSql = xSql & "			SELECT ISNULL(SUM(数量),0)"
	xSql = xSql & "			FROM G_卸在庫入出庫F"
	xSql = xSql & "			WHERE G_卸在庫入出庫F.仕入先CD = " & agvalSyokuzaiZaikoDataTbl(0, pIndex)
	xSql = xSql & "			  AND G_卸在庫入出庫F.業者食材CD = '" & agvalSyokuzaiZaikoDataTbl(5, pIndex) & "'"
	if agvalSyokuzaiZaikoDataTbl(15, pIndex) = "0" then
		xSql = xSql & "			  AND G_卸在庫入出庫F.営業所CD = " & agvalSyokuzaiZaikoDataTbl(1, pIndex)
	end if
	if agvalSyokuzaiZaikoDataTbl(14, pIndex) = "1" then
		xSql = xSql & "		  AND G_卸在庫入出庫F.企業CD = " & agvalSyokuzaiZaikoDataTbl(3, pIndex)
	end if
	xSql = xSql & "			  AND G_卸在庫入出庫F.年月日 >= '" & agstrSelectKikanFrom & "'" 
	xSql = xSql & "			)"

	''G_卸在庫入庫予定Fは、FROM日付より前のレコードを加算する
	xSql = xSql & "		 + ("
	xSql = xSql & "         SELECT ISNULL(SUM(数量),0)"
	xSql = xSql & "         FROM G_卸在庫入庫予定F"
	xSql = xSql & "         WHERE G_卸在庫入庫予定F.仕入先CD = " & agvalSyokuzaiZaikoDataTbl(0, pIndex)
	xSql = xSql & "           AND G_卸在庫入庫予定F.業者食材CD = '" & agvalSyokuzaiZaikoDataTbl(5, pIndex) & "'"
	if agvalSyokuzaiZaikoDataTbl(15, pIndex) = "0" then
		xSql = xSql & "       AND G_卸在庫入庫予定F.営業所CD = " & agvalSyokuzaiZaikoDataTbl(1, pIndex)
	end if
	if agvalSyokuzaiZaikoDataTbl(14, pIndex) = "1" then
		xSql = xSql & "       AND G_卸在庫入庫予定F.企業CD = " & agvalSyokuzaiZaikoDataTbl(3, pIndex)
	end if
	xSql = xSql & "           AND G_卸在庫入庫予定F.年月日 < '" & agstrSelectKikanFrom & "'"
	xSql = xSql & "           AND G_卸在庫入庫予定F.入庫確定ﾌﾗｸﾞ = 0"
	xSql = xSql & "			)"

	xSql = xSql & "		FROM G_卸在庫F"
	xSql = xSql & "		WHERE G_卸在庫F.仕入先CD = " & agvalSyokuzaiZaikoDataTbl(0, pIndex)
	xSql = xSql & "		  AND G_卸在庫F.業者食材CD = '" & agvalSyokuzaiZaikoDataTbl(5, pIndex) & "'"
	if agvalSyokuzaiZaikoDataTbl(15, pIndex) = "0" then
		xSql = xSql & "		  AND G_卸在庫F.営業所CD = " & agvalSyokuzaiZaikoDataTbl(1, pIndex)
	end if
	if agvalSyokuzaiZaikoDataTbl(14, pIndex) = "1" then
		xSql = xSql & "	  AND G_卸在庫F.企業CD = " & agvalSyokuzaiZaikoDataTbl(3, pIndex)
	end if
	xSql = xSql & "		),0)"
	''From日>納品日の出荷確定前ﾃﾞｰﾀを取得
	xSql = xSql & "		  -	("
	''''発注締前の発注予定数量を取得
	xSql = xSql & "		SELECT"
	if agvalSyokuzaiZaikoDataTbl(17, pIndex) = "0" then		'発注単位
		xSql = xSql & "		ISNULL(SUM(H_発注予定F.発注予定数量),0)"	
	else													'単価単位
		xSql = xSql & "		ISNULL(SUM(H_発注予定F.発注予定数量),0) * " & agvalSyokuzaiZaikoDataTbl(16, pIndex)	
	end if
	xSql = xSql & "		FROM H_発注予定F INNER JOIN M_業者企業食材 ON "
	xSql = xSql & "			(H_発注予定F.仕入先CD=M_業者企業食材.業者CD AND H_発注予定F.企業CD=M_業者企業食材.企業CD AND H_発注予定F.企業食材CD=M_業者企業食材.企業食材CD)"
	xSql = xSql & "		WHERE H_発注予定F.仕入先CD = " & agvalSyokuzaiZaikoDataTbl(0, pIndex)
	xSql = xSql & "		  AND M_業者企業食材.業者食材CD = '" & agvalSyokuzaiZaikoDataTbl(5, pIndex) & "'"
	if agvalSyokuzaiZaikoDataTbl(15, pIndex) = "0" then
		xSql = xSql & "		  AND H_発注予定F.営業所CD = " & agvalSyokuzaiZaikoDataTbl(1, pIndex)
	end if
	if agvalSyokuzaiZaikoDataTbl(14, pIndex) = "1" then
		xSql = xSql & "   AND H_発注予定F.企業CD = " & agvalSyokuzaiZaikoDataTbl(3, pIndex)
	else
		xSql = xSql & "   AND H_発注予定F.企業CD IN (SELECT 企業CD FROM M_食材在庫情報_卸" 		
		xSql = xSql & "								  WHERE 業者CD = " & agvalSyokuzaiZaikoDataTbl(0, pIndex)
		xSql = xSql & "									AND 業者食材CD = '"& agvalSyokuzaiZaikoDataTbl(5, pIndex) & "'"
		xSql = xSql & "									AND 在庫管理区分1 = 2)"		
	end if
	xSql = xSql & "		  AND H_発注予定F.発注日 = ''"
	xSql = xSql & "		  AND H_発注予定F.納品日 < '" & agstrSelectKikanFrom & "'" 
	xSql = xSql & "		) - ("
	''発注締前の発注数量を取得
	xSql = xSql & "		SELECT"
	if agvalSyokuzaiZaikoDataTbl(17, pIndex) = "0" then		'発注単位
		xSql = xSql & "		ISNULL(SUM(H_発注F.発注数量),0)"
	else													'単価単位
		xSql = xSql & "		ISNULL(SUM(H_発注F.発注数量),0) * " & agvalSyokuzaiZaikoDataTbl(16, pIndex)
	end if
	xSql = xSql & "		FROM H_発注F INNER JOIN M_業者企業食材 ON "
	xSql = xSql & "			(H_発注F.仕入先CD=M_業者企業食材.業者CD AND H_発注F.企業CD=M_業者企業食材.企業CD AND H_発注F.企業食材CD=M_業者企業食材.企業食材CD)"
	xSql = xSql & "		WHERE H_発注F.仕入先CD = " & agvalSyokuzaiZaikoDataTbl(0, pIndex)
	xSql = xSql & "		  AND M_業者企業食材.業者食材CD = '" & agvalSyokuzaiZaikoDataTbl(5, pIndex) & "'"
	if agvalSyokuzaiZaikoDataTbl(15, pIndex) = "0" then
		xSql = xSql & "		  AND H_発注F.営業所CD = " & agvalSyokuzaiZaikoDataTbl(1, pIndex)
	end if
	if agvalSyokuzaiZaikoDataTbl(14, pIndex) = "1" then
		xSql = xSql & "   AND H_発注F.企業CD = " & agvalSyokuzaiZaikoDataTbl(3, pIndex)
	else
		xSql = xSql & "   AND H_発注F.企業CD IN (SELECT 企業CD FROM M_食材在庫情報_卸" 		
		xSql = xSql & "							  WHERE 業者CD = " & agvalSyokuzaiZaikoDataTbl(0, pIndex)
		xSql = xSql & "								AND 業者食材CD = '"& agvalSyokuzaiZaikoDataTbl(5, pIndex) & "'"
		xSql = xSql & "								AND 在庫管理区分1 = 2)"		
	end if
	xSql = xSql & "		  AND H_発注F.発注締ﾌﾗｸﾞ = 0" 
	xSql = xSql & "		  AND H_発注F.納品日 < '" & agstrSelectKikanFrom & "'" 
	xSql = xSql & "		) - ("
	''発注締済み かつ 出荷未確定の数量を取得
	xSql = xSql & "		SELECT"
	if agvalSyokuzaiZaikoDataTbl(17, pIndex) = "0" then		'発注単位
		xSql = xSql & "		ISNULL(SUM(S_入出荷予定伝票MF.仕入数量),0) / " & agvalSyokuzaiZaikoDataTbl(16, pIndex)
	else													'単価単位
		xSql = xSql & "		ISNULL(SUM(S_入出荷予定伝票MF.仕入数量),0)"
	end if
	xSql = xSql & "		FROM S_入出荷予定伝票HF INNER JOIN S_入出荷予定伝票MF ON "
	xSql = xSql & "			(S_入出荷予定伝票HF.企業CD=S_入出荷予定伝票MF.企業CD AND S_入出荷予定伝票HF.企業伝票番号=S_入出荷予定伝票MF.企業伝票番号)"
	xSql = xSql & "		WHERE S_入出荷予定伝票HF.仕入先CD = " & agvalSyokuzaiZaikoDataTbl(0, pIndex)
	xSql = xSql & "		  AND S_入出荷予定伝票MF.業者食材CD = '" & agvalSyokuzaiZaikoDataTbl(5, pIndex) & "'"
	if agvalSyokuzaiZaikoDataTbl(15, pIndex) = "0" then
		xSql = xSql & "		  AND S_入出荷予定伝票HF.仕入先営業所CD = " & agvalSyokuzaiZaikoDataTbl(1, pIndex)
	end if
	if agvalSyokuzaiZaikoDataTbl(14, pIndex) = "1" then
		xSql = xSql & "   AND S_入出荷予定伝票MF.企業CD = " & agvalSyokuzaiZaikoDataTbl(3, pIndex)
	else
		xSql = xSql & "   AND S_入出荷予定伝票MF.企業CD IN (SELECT 企業CD FROM M_食材在庫情報_卸" 		
		xSql = xSql & "										 WHERE 業者CD = " & agvalSyokuzaiZaikoDataTbl(0, pIndex)
		xSql = xSql & "										   AND 業者食材CD = '"& agvalSyokuzaiZaikoDataTbl(5, pIndex) & "'"
		xSql = xSql & "										   AND 在庫管理区分1 = 2)"		
	end if
	xSql = xSql & "		  AND S_入出荷予定伝票HF.出荷確定ﾌﾗｸﾞ = 0" 
	xSql = xSql & "		  AND S_入出荷予定伝票HF.仕入日 < '" & agstrSelectKikanFrom & "'" 
	xSql = xSql & "		)"

	'**入庫予定数
	xSql = xSql & ", 入庫予定数 = ("
	xSql = xSql & "		SELECT ISNULL(SUM(数量),0) FROM G_卸在庫入出庫F"
	xSql = xSql & "		WHERE 仕入先CD = " & agvalSyokuzaiZaikoDataTbl(0, pIndex)
	xSql = xSql & "		  AND 業者食材CD = '" & agvalSyokuzaiZaikoDataTbl(5, pIndex) & "'"
	if agvalSyokuzaiZaikoDataTbl(15, pIndex) = "0" then
		xSql = xSql & "		  AND 営業所CD = " & agvalSyokuzaiZaikoDataTbl(1, pIndex)
	end if
	if agvalSyokuzaiZaikoDataTbl(14, pIndex) = "1" then
		xSql = xSql & "   AND 企業CD = " & agvalSyokuzaiZaikoDataTbl(3, pIndex)
	end if
	xSql = xSql & "		  AND (ﾃﾞｰﾀ種別 = 'N' OR (ﾃﾞｰﾀ種別 = 'C' AND 数量 >= 0))"
	xSql = xSql & "		  AND 年月日 >= '" & agstrSelectKikanFrom & "'"
	if agstrSelectKikanTo <> "" then
		xSql = xSql & "		  AND 年月日 <= '" & agstrSelectKikanTo & "'"
	end if
	xSql = xSql & "		)"

	'**出庫確定数
	xSql = xSql & ", 出庫確定数 = ("
	xSql = xSql & "		SELECT ISNULL(SUM(数量),0)*(-1) FROM G_卸在庫入出庫F"
	xSql = xSql & "		WHERE 仕入先CD = " & agvalSyokuzaiZaikoDataTbl(0, pIndex)
	xSql = xSql & "		  AND 業者食材CD = '" & agvalSyokuzaiZaikoDataTbl(5, pIndex) & "'"
	if agvalSyokuzaiZaikoDataTbl(15, pIndex) = "0" then
		xSql = xSql & "		  AND 営業所CD = " & agvalSyokuzaiZaikoDataTbl(1, pIndex)
	end if
	if agvalSyokuzaiZaikoDataTbl(14, pIndex) = "1" then
		xSql = xSql & "   AND 企業CD = " & agvalSyokuzaiZaikoDataTbl(3, pIndex)
	end if
	xSql = xSql & "		  AND (ﾃﾞｰﾀ種別 = 'S' OR (ﾃﾞｰﾀ種別 = 'C' AND 数量 < 0))"
	xSql = xSql & "	      AND 年月日 >= '" & agstrSelectKikanFrom & "'"
	xSql = xSql & "	      AND 年月日 <= '" & agstrSelectKikanTo & "'"
	xSql = xSql & "	      AND 年月日 <= '" & left(cfSetDatetime(),10) & "'"
	xSql = xSql & "		)"

	'**出庫予定数
	xSql = xSql & ", 出庫予定数 = ("
	''年月日＞ｼｽﾃﾑ日付の出庫予定データ取得
	xSql = xSql & "		SELECT ISNULL(SUM(数量),0)*(-1) FROM G_卸在庫入出庫F"
	xSql = xSql & "		WHERE 仕入先CD = " & agvalSyokuzaiZaikoDataTbl(0, pIndex)
	xSql = xSql & "		  AND 業者食材CD = '" & agvalSyokuzaiZaikoDataTbl(5, pIndex) & "'"
	if agvalSyokuzaiZaikoDataTbl(15, pIndex) = "0" then	
		xSql = xSql & "		  AND 営業所CD = " & agvalSyokuzaiZaikoDataTbl(1, pIndex)
	end if
	if agvalSyokuzaiZaikoDataTbl(14, pIndex) = "1" then	
		xSql = xSql & "   AND 企業CD = " & agvalSyokuzaiZaikoDataTbl(3, pIndex)
	end if
	xSql = xSql & "		  AND (ﾃﾞｰﾀ種別 = 'S' OR (ﾃﾞｰﾀ種別 = 'C' AND 数量 < 0))"
	xSql = xSql & "	      AND 年月日 >= '" & agstrSelectKikanFrom & "'"
	xSql = xSql & "	      AND 年月日 <= '" & agstrSelectKikanTo & "'"
	xSql = xSql & "		  AND 年月日 > '" & left(cfSetDatetime(),10) & "'"
	xSql = xSql & "		) + ("
	''発注締前の発注予定数量を取得
	xSql = xSql & "		SELECT"
	if agvalSyokuzaiZaikoDataTbl(17, pIndex) = "0" then		'発注単位
		xSql = xSql & "		ISNULL(SUM(H_発注予定F.発注予定数量),0)"	
	else													'単価単位
		xSql = xSql & "		ISNULL(SUM(H_発注予定F.発注予定数量),0) * " & agvalSyokuzaiZaikoDataTbl(16, pIndex)	
	end if
	xSql = xSql & "		FROM H_発注予定F INNER JOIN M_業者企業食材 ON "
	xSql = xSql & "			(H_発注予定F.仕入先CD=M_業者企業食材.業者CD AND H_発注予定F.企業CD=M_業者企業食材.企業CD AND H_発注予定F.企業食材CD=M_業者企業食材.企業食材CD)"
	xSql = xSql & "		WHERE H_発注予定F.仕入先CD = " & agvalSyokuzaiZaikoDataTbl(0, pIndex)
	xSql = xSql & "		  AND M_業者企業食材.業者食材CD = '" & agvalSyokuzaiZaikoDataTbl(5, pIndex) & "'"
	if agvalSyokuzaiZaikoDataTbl(15, pIndex) = "0" then		'在庫管理区分2 [0:営業所単位、1:仕入先単位]
		xSql = xSql & "		  AND H_発注予定F.営業所CD = " & agvalSyokuzaiZaikoDataTbl(1, pIndex)
	end if
	if agvalSyokuzaiZaikoDataTbl(14, pIndex) = "1" then		'在庫管理区分1 [1:企業単位、2:食材単位]
		xSql = xSql & "   AND H_発注予定F.企業CD = " & agvalSyokuzaiZaikoDataTbl(3, pIndex)
	else
		xSql = xSql & "   AND H_発注予定F.企業CD IN (SELECT 企業CD FROM M_食材在庫情報_卸" 		
		xSql = xSql & "								  WHERE 業者CD = " & agvalSyokuzaiZaikoDataTbl(0, pIndex)
		xSql = xSql & "									AND 業者食材CD = '"& agvalSyokuzaiZaikoDataTbl(5, pIndex) & "'"
		xSql = xSql & "									AND 在庫管理区分1 = 2)"		
	end if
	xSql = xSql & "		  AND H_発注予定F.発注日 = ''"
	xSql = xSql & "		  AND H_発注予定F.納品日 >= '" & agstrSelectKikanFrom & "'" 
	if agstrSelectKikanTo <> "" then
		xSql = xSql & "		  AND H_発注予定F.納品日 <= '" & agstrSelectKikanTo & "'"
	end if	
	xSql = xSql & "		) + ("
	''発注締前の発注数量を取得
	xSql = xSql & "		SELECT"
	if agvalSyokuzaiZaikoDataTbl(17, pIndex) = "0" then		'発注単位
		xSql = xSql & "		ISNULL(SUM(H_発注F.発注数量),0)"
	else													'単価単位
		xSql = xSql & "		ISNULL(SUM(H_発注F.発注数量),0) * " & agvalSyokuzaiZaikoDataTbl(16, pIndex)
	end if
	xSql = xSql & "		FROM H_発注F INNER JOIN M_業者企業食材 ON "
	xSql = xSql & "			(H_発注F.仕入先CD=M_業者企業食材.業者CD AND H_発注F.企業CD=M_業者企業食材.企業CD AND H_発注F.企業食材CD=M_業者企業食材.企業食材CD)"
	xSql = xSql & "		WHERE H_発注F.仕入先CD = " & agvalSyokuzaiZaikoDataTbl(0, pIndex)
	xSql = xSql & "		  AND M_業者企業食材.業者食材CD = '" & agvalSyokuzaiZaikoDataTbl(5, pIndex) & "'"
	if agvalSyokuzaiZaikoDataTbl(15, pIndex) = "0" then		'在庫管理区分2 [0:営業所単位、1:仕入先単位]
		xSql = xSql & "		  AND H_発注F.営業所CD = " & agvalSyokuzaiZaikoDataTbl(1, pIndex)
	end if
	if agvalSyokuzaiZaikoDataTbl(14, pIndex) = "1" then		'在庫管理区分1 [1:企業単位、2:食材単位]
		xSql = xSql & "   AND H_発注F.企業CD = " & agvalSyokuzaiZaikoDataTbl(3, pIndex)
	else
		xSql = xSql & "   AND H_発注F.企業CD IN (SELECT 企業CD FROM M_食材在庫情報_卸" 		
		xSql = xSql & "							  WHERE 業者CD = " & agvalSyokuzaiZaikoDataTbl(0, pIndex)
		xSql = xSql & "								AND 業者食材CD = '"& agvalSyokuzaiZaikoDataTbl(5, pIndex) & "'"
		xSql = xSql & "								AND 在庫管理区分1 = 2)"		
	end if
	xSql = xSql & "		  AND H_発注F.発注締ﾌﾗｸﾞ = 0" 
	xSql = xSql & "		  AND H_発注F.納品日 >= '" & agstrSelectKikanFrom & "'" 
	if agstrSelectKikanTo <> "" then
		xSql = xSql & "		  AND H_発注F.納品日 <= '" & agstrSelectKikanTo & "'"
	end if
	xSql = xSql & "		) + ("
	''発注締済み かつ 出荷未確定の数量を取得
	xSql = xSql & "		SELECT"
	if agvalSyokuzaiZaikoDataTbl(17, pIndex) = "0" then		'発注単位
		xSql = xSql & "		ISNULL(SUM(S_入出荷予定伝票MF.仕入数量),0) / " & agvalSyokuzaiZaikoDataTbl(16, pIndex)
	else													'単価単位
		xSql = xSql & "		ISNULL(SUM(S_入出荷予定伝票MF.仕入数量),0)"
	end if
	xSql = xSql & "		FROM S_入出荷予定伝票HF INNER JOIN S_入出荷予定伝票MF ON "
	xSql = xSql & "			(S_入出荷予定伝票HF.企業CD=S_入出荷予定伝票MF.企業CD AND S_入出荷予定伝票HF.企業伝票番号=S_入出荷予定伝票MF.企業伝票番号)"
	xSql = xSql & "		WHERE S_入出荷予定伝票HF.仕入先CD = " & agvalSyokuzaiZaikoDataTbl(0, pIndex)
	xSql = xSql & "		  AND S_入出荷予定伝票MF.業者食材CD = '" & agvalSyokuzaiZaikoDataTbl(5, pIndex) & "'"
	if agvalSyokuzaiZaikoDataTbl(15, pIndex) = "0" then
		xSql = xSql & "		  AND S_入出荷予定伝票HF.仕入先営業所CD = " & agvalSyokuzaiZaikoDataTbl(1, pIndex)
	end if
	if agvalSyokuzaiZaikoDataTbl(14, pIndex) = "1" then
		xSql = xSql & "   AND S_入出荷予定伝票MF.企業CD = " & agvalSyokuzaiZaikoDataTbl(3, pIndex)
	else
		xSql = xSql & "   AND S_入出荷予定伝票MF.企業CD IN (SELECT 企業CD FROM M_食材在庫情報_卸" 		
		xSql = xSql & "										 WHERE 業者CD = " & agvalSyokuzaiZaikoDataTbl(0, pIndex)
		xSql = xSql & "										   AND 業者食材CD = '"& agvalSyokuzaiZaikoDataTbl(5, pIndex) & "'"
		xSql = xSql & "										   AND 在庫管理区分1 = 2)"		
	end if
	xSql = xSql & "		  AND S_入出荷予定伝票HF.出荷確定ﾌﾗｸﾞ = 0" 
	xSql = xSql & "		  AND S_入出荷予定伝票HF.仕入日 >= '" & agstrSelectKikanFrom & "'" 
	if agstrSelectKikanTo <> "" then
		xSql = xSql & "		  AND S_入出荷予定伝票HF.仕入日 <= '" & agstrSelectKikanTo & "'"
	end if
	xSql = xSql & "		)"

	'**入庫未確定数
	xSql = xSql & ", 入庫未確定数 = ("
	xSql = xSql & "		SELECT ISNULL(SUM(数量),0) FROM G_卸在庫入庫予定F"
	xSql = xSql & "		WHERE 仕入先CD = " & agvalSyokuzaiZaikoDataTbl(0, pIndex)
	xSql = xSql & "		  AND 業者食材CD = '" & agvalSyokuzaiZaikoDataTbl(5, pIndex) & "'"
	if agvalSyokuzaiZaikoDataTbl(15, pIndex) = "0" then
		xSql = xSql & "   AND 営業所CD = " & agvalSyokuzaiZaikoDataTbl(1, pIndex)
	end if
	if agvalSyokuzaiZaikoDataTbl(14, pIndex) = "1" then
		xSql = xSql & "   AND 企業CD = " & agvalSyokuzaiZaikoDataTbl(3, pIndex)
	end if
	xSql = xSql & "       AND 入庫確定ﾌﾗｸﾞ = 0"
	xSql = xSql & "		  AND 年月日 >= '" & agstrSelectKikanFrom & "'"
	if agstrSelectKikanTo <> "" then
		xSql = xSql & "		  AND 年月日 <= '" & agstrSelectKikanTo & "'"
	end if
	xSql = xSql & "		)"

	'**過去入荷未確定数ﾌﾗｸﾞ
	'【理論残の計算に用いられた入庫未確定数量 <> 0 →ﾌﾗｸﾞを立てる】
	xSql = xSql & ", 過去入荷未確定数ﾌﾗｸﾞ = CASE WHEN ("
	xSql = xSql & "         SELECT ISNULL(SUM(数量),0)"
	xSql = xSql & "         FROM G_卸在庫入庫予定F"
	xSql = xSql & "         WHERE G_卸在庫入庫予定F.仕入先CD = " & agvalSyokuzaiZaikoDataTbl(0, pIndex)
	xSql = xSql & "           AND G_卸在庫入庫予定F.業者食材CD = '" & agvalSyokuzaiZaikoDataTbl(5, pIndex) & "'"
	if agvalSyokuzaiZaikoDataTbl(15, pIndex) = "0" then
		xSql = xSql & "       AND G_卸在庫入庫予定F.営業所CD = " & agvalSyokuzaiZaikoDataTbl(1, pIndex)
	end if
	if agvalSyokuzaiZaikoDataTbl(14, pIndex) = "1" then
		xSql = xSql & "       AND G_卸在庫入庫予定F.企業CD = " & agvalSyokuzaiZaikoDataTbl(3, pIndex)
	end if
	xSql = xSql & "           AND G_卸在庫入庫予定F.年月日 < '" & agstrSelectKikanFrom & "'"
	xSql = xSql & "           AND G_卸在庫入庫予定F.入庫確定ﾌﾗｸﾞ = 0"
	xSql = xSql & "			) <> 0 THEN 1 ELSE 0 END"

	xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & " AND 作成日時 = '" & agstrDateTime & "'"
	xSql = xSql & " AND 業者CD = " & agvalSyokuzaiZaikoDataTbl(0, pIndex)
	if agvalSyokuzaiZaikoDataTbl(15, pIndex) = "0" then
		xSql = xSql & " AND 営業所CD = " & agvalSyokuzaiZaikoDataTbl(1, pIndex)
	end if
	xSql = xSql & " AND 企業CD = " & agvalSyokuzaiZaikoDataTbl(3, pIndex)
	xSql = xSql & " AND 業者食材CD = '" & agvalSyokuzaiZaikoDataTbl(5, pIndex) & "'"

	afUpdateZaikoSuryoSql = xSql

End Function
%>

<%
Function afSelectZaikoSyokaiWorkSql(pOutputJoken)
'************************************************************************
'*  関数名　　: Function afSelectZaikoSyokaiWorkSql() 
'*  版数　　　: 001
'*  機能概要　: ワークテーブルのSelect文
'*  引数　　　: pOutputJoken : 出力条件
'*  戻り値　　: SQL文
'*  備考　　　:
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする  by 土井
'*  更新履歴　: 2011/06/15 Rev 11.6.15 CK在庫対応  by 神田
'************************************************************************
Dim xSql	'SQL文

	afSelectZaikoSyokaiWorkSql = ""
	
	xSql = ""
	'Select文
	xSql = xSql & " SELECT A.業者CD"
	xSql = xSql & ", A.営業所CD"
	xSql = xSql & ", A.営業所名"
	xSql = xSql & ", A.企業CD"
	xSql = xSql & ", A.企業名"
	xSql = xSql & ", A.業者食材CD"
	xSql = xSql & ", A.業者食材名"
	xSql = xSql & ", A.規格"
	xSql = xSql & ", A.前日理論在庫数"
	xSql = xSql & ", A.入庫予定数"
	xSql = xSql & ", A.出庫確定数"
	xSql = xSql & ", A.出庫予定数"
	xSql = xSql & ", (A.前日理論在庫数 + A.入庫予定数 + A.入庫未確定数 - A.出庫確定数 - A.出庫予定数) AS 出庫可能残"
	xSql = xSql & ", A.単位名"
	xSql = xSql & ", A.在庫管理区分1"
	xSql = xSql & ", A.在庫管理区分2"
	xSql = xSql & ", A.入数"
	xSql = xSql & ", A.在庫管理単位"
	xSql = xSql & ", A.企業食材CD"
	xSql = xSql & ", A.企業食材名称"
	xSql = xSql & ", A.警告数"
	xSql = xSql & ", A.入庫未確定数"
	xSql = xSql & ", A.過去入荷未確定数ﾌﾗｸﾞ"
	xSql = xSql & " FROM WH_卸在庫照会 A"
	xSql = xSql & " WHERE A.SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & " AND A.作成日時 = '" & agstrDateTime & "'"
	select case pOutputJoken
	case "1"	'在庫数0以下は表示しない
		xSql = xSql & " GROUP BY A.業者CD, A.営業所CD, A.営業所名, A.企業CD, A.企業名, A.業者食材CD, A.業者食材名, A.規格"
		xSql = xSql & ", A.前日理論在庫数, A.入庫予定数, A.出庫確定数, A.出庫予定数, A.出庫可能残, A.単位名, A.在庫管理単位"
		xSql = xSql & ", A.在庫管理区分1, A.在庫管理区分2, A.入数, A.企業食材CD, A.企業食材名称, A.警告数, A.入庫未確定数, A.過去入荷未確定数ﾌﾗｸﾞ"
		xSql = xSql & " HAVING (A.前日理論在庫数+A.入庫予定数+A.入庫未確定数-A.出庫確定数-A.出庫予定数) > 0" 
	case "2"	'在庫数0以下を表示
		xSql = xSql & " GROUP BY A.業者CD, A.営業所CD, A.営業所名, A.企業CD, A.企業名, A.業者食材CD, A.業者食材名, A.規格"
		xSql = xSql & ", A.前日理論在庫数, A.入庫予定数, A.出庫確定数, A.出庫予定数, A.出庫可能残, A.単位名, A.在庫管理単位"
		xSql = xSql & ", A.在庫管理区分1, A.在庫管理区分2, A.入数, A.企業食材CD, A.企業食材名称, A.警告数, A.入庫未確定数, A.過去入荷未確定数ﾌﾗｸﾞ" 
		xSql = xSql & " HAVING (A.前日理論在庫数+A.入庫予定数+A.入庫未確定数-A.出庫確定数-A.出庫予定数) <= 0" 
	case "3"	'警告数以下を表示
		xSql = xSql & " GROUP BY A.業者CD, A.営業所CD, A.営業所名, A.企業CD, A.企業名, A.業者食材CD, A.業者食材名, A.規格"
		xSql = xSql & ", A.前日理論在庫数, A.入庫予定数, A.出庫確定数, A.出庫予定数, A.出庫可能残, A.単位名, A.在庫管理単位"
		xSql = xSql & ", A.在庫管理区分1, A.在庫管理区分2, A.入数, A.企業食材CD, A.企業食材名称, A.警告数, A.入庫未確定数, A.過去入荷未確定数ﾌﾗｸﾞ" 
		xSql = xSql & " HAVING (A.前日理論在庫数+A.入庫予定数+A.入庫未確定数-A.出庫確定数-A.出庫予定数) <= A.警告数" 
	end select 
	xSql = xSql & " ORDER BY A.営業所CD, A.業者食材CD, A.企業CD"

	afSelectZaikoSyokaiWorkSql = xSql

End Function
%>

<%
Function afSelectAlertZaikoSyokaiWorkSql()
'************************************************************************
'*  関数名　　: Function afSelectAlertZaikoSyokaiWorkSql() 
'*  版数　　　: 001
'*  機能概要　: ワークテーブルへのSelect文（WH_卸在庫照会_ｱﾗｰﾄ検索用）
'*  引数　　　: 無し
'*  戻り値　　: SQL文
'*  備考　　　:
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする  by 土井
'*  更新履歴　: 2011/06/15 Rev 11.6.15 CK在庫対応  by 神田
'************************************************************************
Dim xSql	'SQL文

	afSelectAlertZaikoSyokaiWorkSql = ""
	
	xSql = ""
	'Select句
	xSql = xSql & " SELECT DISTINCT M_食材在庫情報_卸.業者CD"
	xSql = xSql & ", CASE WHEN M_営業所.営業所CD IS NULL THEN -1 ELSE M_営業所.営業所CD END AS 営業所CD"
	xSql = xSql & ", CASE WHEN M_営業所.営業所CD = 0 THEN '設定なし' ELSE M_営業所.営業所名称 END AS 営業所名"
	'xSql = xSql & ", CASE WHEN M_食材在庫情報_卸.在庫管理区分1 = 1 THEN M_食材在庫情報_卸.企業CD ELSE 0 END AS 企業CD"
	xSql = xSql & ", M_食材在庫情報_卸.企業CD"
	xSql = xSql & ", CASE WHEN M_食材在庫情報_卸.在庫管理区分1 = 2 THEN '（食材単位で管理）'"
	xSql = xSql & "		ELSE (CASE WHEN M_食材在庫情報_卸.企業CD = 0 THEN '（企業指定なし）' ELSE M_企業.企業略称 END) END AS 企業名"
	xSql = xSql & ", M_食材在庫情報_卸.業者食材CD"
	xSql = xSql & ", M_業者企業食材.業者食材名称"
	xSql = xSql & ", M_業者企業食材.規格"
	xSql = xSql & ", CASE WHEN M_食材在庫情報_卸.在庫管理単位 = 0 THEN M_発注単位.単位名称 ELSE M_単価単位.単位名称 END AS 在庫管理単位"
	'xSql = xSql & ", CASE WHEN M_食材在庫情報_卸.在庫管理単位 = 0 THEN 1 ELSE M_業者企業食材.発注入数 END AS 入数"
	xSql = xSql & ", M_業者企業食材.発注入数 AS 入数"
	xSql = xSql & ", M_食材在庫情報_卸.在庫管理区分1"
	xSql = xSql & ", M_食材在庫情報_卸.在庫管理区分2"	
	xSql = xSql & ", CASE WHEN M_食材在庫情報_卸.賞味期間 = 0 THEN 1 ELSE M_食材在庫情報_卸.賞味期間 END AS 賞味期間"
	xSql = xSql & ", CASE WHEN M_食材在庫情報_卸.出荷可能期限 = 0 THEN 1 ELSE M_食材在庫情報_卸.出荷可能期限 END AS 出荷可能期限"
	if cstr(SESSION("wk_ComType")) <> CON_SIIRE then
		xSql = xSql & ", M_企業食材.企業食材CD, M_企業食材.企業食材名称"
	else
		xSql = xSql & ", M_業者企業食材.企業食材CD, M_業者企業食材.企業食材名称"
	end if
	xSql = xSql & ", ISNULL(M_食材在庫情報_卸.警告数,0) AS 警告数"
	xSql = xSql & ", M_食材在庫情報_卸.在庫管理単位"
	'From句
	xSql = xSql & "  FROM M_食材在庫情報_卸"
	xSql = xSql & "	INNER JOIN M_仕入先"
	xSql = xSql & "    ON M_仕入先.仕入先CD=M_食材在庫情報_卸.業者CD"
	xSql = xSql & "	INNER JOIN M_業者企業食材"
	xSql = xSql & "    ON M_食材在庫情報_卸.業者CD=M_業者企業食材.業者CD"
	xSql = xSql & "   AND M_食材在庫情報_卸.業者食材CD=M_業者企業食材.業者食材CD"
	xSql = xSql & "   AND (M_食材在庫情報_卸.企業CD=M_業者企業食材.企業CD OR M_食材在庫情報_卸.企業CD=0)"
	xSql = xSql & "  LEFT JOIN M_企業"
	xSql = xSql & "    ON M_企業.企業CD=M_食材在庫情報_卸.企業CD"
	xSql = xSql & "	INNER JOIN M_単位 AS M_発注単位"
	xSql = xSql & "    ON M_発注単位.単位CD=M_業者企業食材.発注単位"
	xSql = xSql & "	INNER JOIN M_単位 AS M_単価単位"
	xSql = xSql & "    ON M_単価単位.単位CD=M_業者企業食材.単価単位"
	xSql = xSql & "	INNER JOIN ("
	xSql = xSql & "       SELECT TBL_在庫.仕入先CD, TBL_在庫.業者食材CD, TBL_在庫.営業所CD, M_仕入先営業所.営業所名称, TBL_在庫.企業CD"
	xSql = xSql & "         FROM ( SELECT G_卸在庫F.仕入先CD, G_卸在庫F.業者食材CD, G_卸在庫F.営業所CD, G_卸在庫F.企業CD"
	xSql = xSql & "                  FROM G_卸在庫F"
	xSql = xSql & "                 UNION"
	xSql = xSql & "                SELECT G_卸在庫入庫予定F.仕入先CD, G_卸在庫入庫予定F.業者食材CD, G_卸在庫入庫予定F.営業所CD, G_卸在庫入庫予定F.企業CD"
	xSql = xSql & "                  FROM G_卸在庫入庫予定F"
	xSql = xSql & "                 WHERE G_卸在庫入庫予定F.入庫確定ﾌﾗｸﾞ = 0"
	xSql = xSql & "              ) TBL_在庫"
	xSql = xSql & "       LEFT JOIN M_仕入先営業所"
	xSql = xSql & "         ON TBL_在庫.仕入先CD=M_仕入先営業所.仕入先CD"
	xSql = xSql & "        AND TBL_在庫.営業所CD=M_仕入先営業所.営業所CD"
	xSql = xSql & "            ) M_営業所"
	xSql = xSql & "    ON M_食材在庫情報_卸.業者CD=M_営業所.仕入先CD"
	xSql = xSql & "   AND M_食材在庫情報_卸.業者食材CD=M_営業所.業者食材CD"
	xSql = xSql & "   AND (M_食材在庫情報_卸.企業CD=M_営業所.企業CD OR M_営業所.企業CD=0)"
	if cstr(SESSION("wk_ComType")) <> CON_SIIRE then
		xSql = xSql & " INNER JOIN M_企業食材"
		xSql = xSql & "    ON M_企業食材.企業CD=M_業者企業食材.企業CD"
		xSql = xSql & "   AND M_企業食材.企業食材CD=M_業者企業食材.企業食材CD"
		xSql = xSql & "   AND M_企業食材.企業CD=" & aglngLoginKigyoCd
	end if
	'Where句
	xSql = xSql & " WHERE M_食材在庫情報_卸.在庫管理区分1 <> 0 "				'在庫管理対象商品
	xSql = xSql & "   AND M_食材在庫情報_卸.業者CD = " & aglngSelectSiiresakiCd	'選択仕入先分のみ抽出
	if aglngSelectEigyosyoCd <> "-9999" then									'選択営業所分のみ抽出
		xSql = xSql & " AND (M_営業所.営業所CD = " & aglngSelectEigyosyoCd & " OR M_食材在庫情報_卸.在庫管理区分2=1)"
	else
		if cstr(SESSION("wk_ComType")) = CON_TENPO then
			xSql = xSql & "   AND (M_営業所.営業所CD = 0 OR M_営業所.営業所CD IN ("
			xSql = xSql & "        SELECT M_仕入先営業所設定.営業所CD"
			xSql = xSql & "          FROM M_仕入先営業所設定"
			xSql = xSql & "         INNER JOIN M_仕入先営業所"
			xSql = xSql & "            ON M_仕入先営業所設定.仕入先CD = M_仕入先営業所.仕入先CD"
			xSql = xSql & "           AND M_仕入先営業所設定.営業所CD = M_仕入先営業所.営業所CD"
			xSql = xSql & "         WHERE M_仕入先営業所設定.企業CD = " & aglngLoginKigyoCd
			xSql = xSql & "           AND M_仕入先営業所設定.店舗CD = " & aglngLoginTenpoEigyosyoCd
			xSql = xSql & "		))"
		end if
	end if
	if cstr(aglngSelectKigyoCd) <> "NOSELECT" then								'選択企業分のみ抽出
		'xSql = xSql & " AND (M_食材在庫情報_卸.企業CD = 0 OR M_食材在庫情報_卸.企業CD = " & aglngSelectKigyoCd & ")"
		xSql = xSql & "   AND M_業者企業食材.企業CD = " & aglngSelectKigyoCd
	else
		xSql = xSql & "   AND (M_食材在庫情報_卸.企業CD = 0 OR M_業者企業食材.企業CD IN ("
		xSql = xSql & "        SELECT M_企業仕入先.企業CD"
		xSql = xSql & "          FROM M_企業仕入先"
		xSql = xSql & "         INNER JOIN M_企業"
		xSql = xSql & "            ON M_企業仕入先.企業CD=M_企業.企業CD"
		xSql = xSql & "         WHERE M_企業仕入先.仕入先CD = " & aglngSelectSiiresakiCd
		xSql = xSql & "       ))"
	end if
	if aglngSelectDaibunruiCd <> "NOSELECT" then								'選択大分類コード分のみ抽出
		xSql = xSql & "   AND M_企業食材.大分類CD = " & aglngSelectDaibunruiCd	
	end if
	if aglngSelectSyokuzaiCd <> "" then											'入力食材コードで抽出
		if cstr(SESSION("wk_ComType")) = CON_SIIRE then
			select case aglngSelectSyokuzaiCdJoken
			case 0	'完全一致	
				xSql = xSql & "   AND M_業者企業食材.業者食材CD = '" & aglngSelectSyokuzaiCd & "'"
			case 1	'前方一致
				xSql = xSql & "   AND M_業者企業食材.業者食材CD LIKE '" & aglngSelectSyokuzaiCd & "%'"
			case 2	'後方一致
				xSql = xSql & "   AND M_業者企業食材.業者食材CD LIKE '%" & aglngSelectSyokuzaiCd & "'"
			end select
		else
			select case aglngSelectSyokuzaiCdJoken
			case 0	'完全一致	
				xSql = xSql & "   AND M_業者企業食材.企業食材CD = '" & aglngSelectSyokuzaiCd & "'"
			case 1	'前方一致
				xSql = xSql & "   AND M_業者企業食材.企業食材CD LIKE '" & aglngSelectSyokuzaiCd & "%'"
			case 2	'後方一致
				xSql = xSql & "   AND M_業者企業食材.企業食材CD LIKE '%" & aglngSelectSyokuzaiCd & "'"
			end select
		end if
	end if
	if agstrSelectSyokuzaiName <> "" then										'入力食材名称で抽出
		if cstr(SESSION("wk_ComType")) = CON_SIIRE then
			xSql = xSql & "   AND M_業者企業食材.業者食材名称 LIKE '%" & agstrSelectSyokuzaiName & "%'"	
		else
			xSql = xSql & "   AND M_業者企業食材.企業食材名称 LIKE '%" & agstrSelectSyokuzaiName & "%'"	
		end if	
	end if
	if aglngSelectOutputChk2 = "on" then											'特売商品のみ抽出
		xSql = xSql & "   AND M_食材在庫情報_卸.特売区分 = 1 "
	end if
	if aglngSelectOutputChk1 <> "on" then										'在庫管理期間内のみ抽出(基点日)
		xSql = xSql & "   AND (M_食材在庫情報_卸.在庫管理期間開始日 <= '" & agstrSelectKikanFrom & "'"
		xSql = xSql & "   AND M_食材在庫情報_卸.在庫管理期間終了日 >= '" & agstrSelectKikanFrom & "')"
	end if
	
	'ORDER BY句
	xSql = xSql & " ORDER BY CASE WHEN M_営業所.営業所CD IS NULL THEN -1 ELSE M_営業所.営業所CD END"
	xSql = xSql & ", M_食材在庫情報_卸.業者食材CD"
	'xSql = xSql & ", CASE WHEN M_食材在庫情報_卸.在庫管理区分1 = 1 THEN M_食材在庫情報_卸.企業CD ELSE 0 END" 
	xSql = xSql & ", M_食材在庫情報_卸.企業CD DESC"

	afSelectAlertZaikoSyokaiWorkSql = xSql

End Function
%>

<%
Function afInsertAlertZaikoSyokaiWorkSql(pIndex)
'************************************************************************
'*  関数名　　: Function afInsertAlertZaikoSyokaiWorkSql() 
'*  版数　　　: 001
'*  機能概要　: ワークテーブルへのInsert文（WH_卸在庫照会_ｱﾗｰﾄ検索用）
'*  引数　　　: pIndex : 配列番号
'*  戻り値　　: SQL文
'*  備考　　　:
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする  by 土井
'*  更新履歴　: 2011/06/15 Rev 11.6.15 CK在庫対応  by 神田
'************************************************************************
Dim xSql	'SQL文
Dim xWhere

	afInsertAlertZaikoSyokaiWorkSql = ""

	xSql = ""
	'Insert句
	xSql = xSql & " INSERT INTO WH_卸在庫照会_ｱﾗｰﾄ検索"
	xSql = xSql & " (SESSIONID, 作成日時, 業者CD, 営業所CD, 営業所名, 企業CD, 企業名"
	xSql = xSql & ", 業者食材CD, 業者食材名, 規格, 単位名, 入数, 在庫管理区分1, 在庫管理区分2"
	xSql = xSql & ", 前日理論在庫数, 入庫予定数, 出庫確定数, 出庫予定数"
	xSql = xSql & ", 条件総残数, 賞味期限, 賞味期限残数, 企業食材CD, 企業食材名称"
	xSql = xSql & ", 警告数)"
	'Select句
	xSql = xSql & " SELECT '" & agstrSessionID & "'"
	xSql = xSql & ", '" & agstrDateTime & "'"
	xSql = xSql & ", "  & agvalAlertSyokuzaiZaikoDataTbl(0, pIndex)
	if agvalAlertSyokuzaiZaikoDataTbl(11, pIndex) = "1" then
		xSql = xSql & ", -1"	
		xSql = xSql & ", '仕入先単位'"	
	else
		xSql = xSql & ", "  & agvalAlertSyokuzaiZaikoDataTbl(1, pIndex)
		xSql = xSql & ", '" & agvalAlertSyokuzaiZaikoDataTbl(2, pIndex) & "'"
	end if
	xSql = xSql & ", "  & agvalAlertSyokuzaiZaikoDataTbl(3, pIndex)
	xSql = xSql & ", '" & agvalAlertSyokuzaiZaikoDataTbl(4, pIndex) & "'"
	xSql = xSql & ", '" & agvalAlertSyokuzaiZaikoDataTbl(5, pIndex) & "'"
	xSql = xSql & ", '" & agvalAlertSyokuzaiZaikoDataTbl(6, pIndex) & "'"
	xSql = xSql & ", '" & agvalAlertSyokuzaiZaikoDataTbl(7, pIndex) & "'"
	xSql = xSql & ", '" & agvalAlertSyokuzaiZaikoDataTbl(8, pIndex) & "'"
	xSql = xSql & ", "  & agvalAlertSyokuzaiZaikoDataTbl(9, pIndex)
	xSql = xSql & ", "  & agvalAlertSyokuzaiZaikoDataTbl(10, pIndex)
	xSql = xSql & ", "  & agvalAlertSyokuzaiZaikoDataTbl(11, pIndex)
	'理論在庫数
	xSql = xSql & ", 0"
	'入庫予定数
	xSql = xSql & ", 0"
	'出庫確定数
	xSql = xSql & ", 0"
	'出庫予定数
	xSql = xSql & ", 0"
	'条件残数
	xSql = xSql & ", 0"
	'賞味期限
	xSql = xSql & ", TBL_入出庫.賞味期限"
	'残数
	xSql = xSql & ", SUM(数量) AS 残数"
	'企業食材
	xSql = xSql & ", '" & agvalAlertSyokuzaiZaikoDataTbl(14, pIndex) & "'"
	xSql = xSql & ", '" & agvalAlertSyokuzaiZaikoDataTbl(15, pIndex) & "'"
	'警告数
	xSql = xSql & ", "  & agvalAlertSyokuzaiZaikoDataTbl(16, pIndex)
	'From句
	xSql = xSql & " FROM ("
	xSql = xSql & "      SELECT 仕入先CD,業者食材CD,賞味期限,ﾛｯﾄ番号,ﾃﾞｰﾀ種別,ﾃﾞｰﾀ区分,営業所CD,企業CD,年月日,数量"
	xSql = xSql & "        FROM G_卸在庫入出庫F"
	xSql = xSql & "       UNION ALL"
	xSql = xSql & "      SELECT 仕入先CD,業者食材CD,賞味期限,ﾛｯﾄ番号,ﾃﾞｰﾀ種別,ﾃﾞｰﾀ区分,営業所CD,企業CD,年月日,数量"
	xSql = xSql & "        FROM G_卸在庫入庫予定F"
	xSql = xSql & "       WHERE G_卸在庫入庫予定F.入庫確定ﾌﾗｸﾞ = 0"
	xSql = xSql & "      ) TBL_入出庫"
	'Where句
	xSql = xSql & "	WHERE TBL_入出庫.仕入先CD = " & agvalAlertSyokuzaiZaikoDataTbl(0, pIndex)
	xSql = xSql & "	  AND TBL_入出庫.業者食材CD = '" & agvalAlertSyokuzaiZaikoDataTbl(5, pIndex) & "'"
	if agvalAlertSyokuzaiZaikoDataTbl(11, pIndex) = "0" then
		xSql = xSql & "	  AND TBL_入出庫.営業所CD = " & agvalAlertSyokuzaiZaikoDataTbl(1, pIndex)
	end if
	if agvalAlertSyokuzaiZaikoDataTbl(10, pIndex) = "1" then
		xSql = xSql & "	  AND TBL_入出庫.企業CD = " & agvalAlertSyokuzaiZaikoDataTbl(3, pIndex)
	end if
	if aglngSelectAlertJoken = "0" then
	'出荷可能期限でのアラート条件抽出
		'期間指定
		xSql = xSql & "	AND (CONVERT(char, Dateadd(d, -" & agvalAlertSyokuzaiZaikoDataTbl(13, pIndex) & ", "
		xSql = xSql & "		CASE WHEN TBL_入出庫.賞味期限='0000/00/00' OR TBL_入出庫.賞味期限='9999/99/99' THEN '2999/12/31' ELSE TBL_入出庫.賞味期限 END), 111) >= '" & aglngSelectAlertKikanFrom & "'" 
		xSql = xSql & " AND CONVERT(char, Dateadd(d, -" & agvalAlertSyokuzaiZaikoDataTbl(13, pIndex) & ", "
		xSql = xSql & "		CASE WHEN TBL_入出庫.賞味期限='0000/00/00' OR TBL_入出庫.賞味期限='9999/99/99' THEN '2999/12/31' ELSE TBL_入出庫.賞味期限 END), 111) <= '" & aglngSelectAlertKikanTo & "')" 
		if agstrgSelectPerYMD <> "" then
		'％指定
			if aglngSelectPerFrom <> "" then
				If Clng(agvalAlertSyokuzaiZaikoDataTbl(12, pIndex)) - Clng(agvalAlertSyokuzaiZaikoDataTbl(13, pIndex)) <> 0 Then
				'分母が0にならない
					xSql = xSql & "	AND DateDiff(d, '" & agstrgSelectPerYMD & "', "
					xSql = xSql & "		Dateadd(d, -" & agvalAlertSyokuzaiZaikoDataTbl(13, pIndex) & ", CASE WHEN TBL_入出庫.賞味期限='0000/00/00' OR TBL_入出庫.賞味期限='9999/99/99' THEN '2999/12/31' ELSE TBL_入出庫.賞味期限 END))"
					xSql = xSql & "		 * 100 / (" & agvalAlertSyokuzaiZaikoDataTbl(12, pIndex) & "-" & agvalAlertSyokuzaiZaikoDataTbl(13, pIndex) & ") >= " & aglngSelectPerFrom
				Else
				'分母が0になる場合、分母=1として比較する
					xSql = xSql & "	AND DateDiff(d, '" & agstrgSelectPerYMD & "', "
					xSql = xSql & "		Dateadd(d, -" & agvalAlertSyokuzaiZaikoDataTbl(13, pIndex) & ", CASE WHEN TBL_入出庫.賞味期限='0000/00/00' OR TBL_入出庫.賞味期限='9999/99/99' THEN '2999/12/31' ELSE TBL_入出庫.賞味期限 END))"
					xSql = xSql & "		 * 100 >= " & aglngSelectPerFrom
				End If
			end if
			if aglngSelectPerTo <> "" then
				If Clng(agvalAlertSyokuzaiZaikoDataTbl(12, pIndex)) - Clng(agvalAlertSyokuzaiZaikoDataTbl(13, pIndex)) <> 0 Then
				'分母が0にならない
					xSql = xSql & "	AND DateDiff(d, '" & agstrgSelectPerYMD & "', "
					xSql = xSql & "		Dateadd(d, -" & agvalAlertSyokuzaiZaikoDataTbl(13, pIndex) & ", CASE WHEN TBL_入出庫.賞味期限='0000/00/00' OR TBL_入出庫.賞味期限='9999/99/99' THEN '2999/12/31' ELSE TBL_入出庫.賞味期限 END))"
					xSql = xSql & "		 * 100 / (" & agvalAlertSyokuzaiZaikoDataTbl(12, pIndex) & "-" & agvalAlertSyokuzaiZaikoDataTbl(13, pIndex) & ") <= " & aglngSelectPerTo
				Else
				'分母が0になる場合、分母=1として比較する
					xSql = xSql & "	AND DateDiff(d, '" & agstrgSelectPerYMD & "', "
					xSql = xSql & "		Dateadd(d, -" & agvalAlertSyokuzaiZaikoDataTbl(13, pIndex) & ", CASE WHEN TBL_入出庫.賞味期限='0000/00/00' OR TBL_入出庫.賞味期限='9999/99/99' THEN '2999/12/31' ELSE TBL_入出庫.賞味期限 END))"
					xSql = xSql & "		 * 100 <= " & aglngSelectPerTo
				End If
			end if
		end if		
	else
	'賞味期限でのアラート条件抽出
		'期間指定
		xSql = xSql & "	AND (TBL_入出庫.賞味期限 >= '" & aglngSelectAlertKikanFrom & "' AND TBL_入出庫.賞味期限 <= '" & aglngSelectAlertKikanTo & "')" 
		if agstrgSelectPerYMD <> "" then
		'％指定
			if aglngSelectPerFrom <> "" then
				xSql = xSql & "	AND (DateDiff(d, '" & agstrgSelectPerYMD & "'"
				xSql = xSql & "	, (CASE WHEN TBL_入出庫.賞味期限='0000/00/00' OR TBL_入出庫.賞味期限='9999/99/99' THEN '2999/12/31' ELSE TBL_入出庫.賞味期限 END))) * 100 / " 
				xSql = xSql & agvalAlertSyokuzaiZaikoDataTbl(12, pIndex) & " >= " & aglngSelectPerFrom	
			end if
			if aglngSelectPerTo <> "" then
				xSql = xSql & "	AND (DateDiff(d, '" & agstrgSelectPerYMD & "'"
				xSql = xSql & "	, (CASE WHEN TBL_入出庫.賞味期限='0000/00/00' OR TBL_入出庫.賞味期限='9999/99/99' THEN '2999/12/31' ELSE TBL_入出庫.賞味期限 END))) * 100 / " 
				xSql = xSql & agvalAlertSyokuzaiZaikoDataTbl(12, pIndex) & " <= " & aglngSelectPerTo	
			end if
		end if
	end if
	xSql = xSql & " GROUP BY TBL_入出庫.賞味期限"
	'xSql = xSql & " HAVING SUM(G_卸在庫入出庫F.数量) <> 0"

	afInsertAlertZaikoSyokaiWorkSql = xSql

End Function
%>

<%
Function afUpdateAlertZaikoSuryoSql(pIndex)
'************************************************************************
'*  関数名　　: Function afUpdateAlertZaikoSuryoSql()
'*  版数　　　: 001
'*  機能概要　: ワークテーブルへのUpdate文（WH_卸在庫照会_ｱﾗｰﾄ検索用）
'*  引数　　　: pIndex : 配列番号
'*  戻り値　　: SQL文
'*  備考　　　: 
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする  by 土井
'*  更新履歴　: 2011/06/15 Rev 11.6.15 CK在庫対応  by 神田
'*      　　　: Rev 14.10.30  食材単位管理の場合に管理対象外企業のデータも加味されていたバグ対応  by 土井
'************************************************************************
Dim xSql	'SQL文

	afUpdateAlertZaikoSuryoSql = ""

	xSql = ""
	'Update句
	xSql = xSql & " UPDATE WH_卸在庫照会_ｱﾗｰﾄ検索 SET"
	'**前日理論在庫数
	xSql = xSql & " 前日理論在庫数 = ISNULL(("
	xSql = xSql & "		SELECT ISNULL(SUM(理論残),0) - "
	xSql = xSql & "			("
	xSql = xSql & "			SELECT ISNULL(SUM(数量),0)"
	xSql = xSql & "			FROM G_卸在庫入出庫F"
	xSql = xSql & "			WHERE G_卸在庫入出庫F.仕入先CD = " & agvalAlertSyokuzaiZaikoDataTbl(0, pIndex)
	xSql = xSql & "			  AND G_卸在庫入出庫F.業者食材CD = '" & agvalAlertSyokuzaiZaikoDataTbl(5, pIndex) & "'"
	if agvalAlertSyokuzaiZaikoDataTbl(11, pIndex) = "0" then
		xSql = xSql & "			  AND G_卸在庫入出庫F.営業所CD = " & agvalAlertSyokuzaiZaikoDataTbl(1, pIndex)
	end if
	if agvalAlertSyokuzaiZaikoDataTbl(10, pIndex) = "1" then
		xSql = xSql & "		  AND G_卸在庫入出庫F.企業CD = " & agvalAlertSyokuzaiZaikoDataTbl(3, pIndex)
	end if
	xSql = xSql & "			  AND G_卸在庫入出庫F.年月日 >= '" & agstrSelectKikanFrom & "'" 
	xSql = xSql & "			)"
	''G_卸在庫入庫予定Fは、FROM日付より前のレコードを加算する
	xSql = xSql & "       + ("
	xSql = xSql & "         SELECT ISNULL(SUM(数量),0)"
	xSql = xSql & "           FROM G_卸在庫入庫予定F"
	xSql = xSql & "          WHERE G_卸在庫入庫予定F.仕入先CD = " & agvalAlertSyokuzaiZaikoDataTbl(0, pIndex)
	xSql = xSql & "            AND G_卸在庫入庫予定F.業者食材CD = '" & agvalAlertSyokuzaiZaikoDataTbl(5, pIndex) & "'"
	if agvalAlertSyokuzaiZaikoDataTbl(11, pIndex) = "0" then
		xSql = xSql & "        AND G_卸在庫入庫予定F.営業所CD = " & agvalAlertSyokuzaiZaikoDataTbl(1, pIndex)
	end if
	if agvalAlertSyokuzaiZaikoDataTbl(10, pIndex) = "1" then
		xSql = xSql & "        AND G_卸在庫入庫予定F.企業CD = " & agvalAlertSyokuzaiZaikoDataTbl(3, pIndex)
	end if
	xSql = xSql & "            AND G_卸在庫入庫予定F.年月日 < '" & agstrSelectKikanFrom & "'"
	xSql = xSql & "            AND G_卸在庫入庫予定F.入庫確定ﾌﾗｸﾞ = 0"
	xSql = xSql & "         )"
	xSql = xSql & "		FROM G_卸在庫F"
	xSql = xSql & "		WHERE G_卸在庫F.仕入先CD = " & agvalAlertSyokuzaiZaikoDataTbl(0, pIndex)
	xSql = xSql & "		  AND G_卸在庫F.業者食材CD = '" & agvalAlertSyokuzaiZaikoDataTbl(5, pIndex) & "'"
	if agvalAlertSyokuzaiZaikoDataTbl(11, pIndex) = "0" then
		xSql = xSql & "		  AND G_卸在庫F.営業所CD = " & agvalAlertSyokuzaiZaikoDataTbl(1, pIndex)
	end if
	if agvalAlertSyokuzaiZaikoDataTbl(10, pIndex) = "1" then
		xSql = xSql & "	  AND G_卸在庫F.企業CD = " & agvalAlertSyokuzaiZaikoDataTbl(3, pIndex)
	end if
	xSql = xSql & "		),0)"

	''From日>納品日の出荷確定前ﾃﾞｰﾀを取得
	xSql = xSql & "		  -	("
	''''発注締前の発注予定数量を取得
	xSql = xSql & "		SELECT"
	if agvalAlertSyokuzaiZaikoDataTbl(17, pIndex) = "0" then		'発注単位
		xSql = xSql & "		ISNULL(SUM(H_発注予定F.発注予定数量),0)"	
	else													'単価単位
		xSql = xSql & "		ISNULL(SUM(H_発注予定F.発注予定数量),0) * " & agvalAlertSyokuzaiZaikoDataTbl(9, pIndex)	
	end if
	xSql = xSql & "		FROM H_発注予定F INNER JOIN M_業者企業食材 ON "
	xSql = xSql & "			(H_発注予定F.仕入先CD=M_業者企業食材.業者CD AND H_発注予定F.企業CD=M_業者企業食材.企業CD AND H_発注予定F.企業食材CD=M_業者企業食材.企業食材CD)"
	xSql = xSql & "		WHERE H_発注予定F.仕入先CD = " & agvalAlertSyokuzaiZaikoDataTbl(0, pIndex)
	xSql = xSql & "		  AND M_業者企業食材.業者食材CD = '" & agvalAlertSyokuzaiZaikoDataTbl(5, pIndex) & "'"
	if agvalAlertSyokuzaiZaikoDataTbl(11, pIndex) = "0" then
		xSql = xSql & "		  AND H_発注予定F.営業所CD = " & agvalAlertSyokuzaiZaikoDataTbl(1, pIndex)
	end if
	if agvalAlertSyokuzaiZaikoDataTbl(10, pIndex) = "1" then
		xSql = xSql & "   AND H_発注予定F.企業CD = " & agvalAlertSyokuzaiZaikoDataTbl(3, pIndex)
	else
		xSql = xSql & "   AND H_発注予定F.企業CD IN (SELECT 企業CD FROM M_食材在庫情報_卸" 		
		xSql = xSql & "								  WHERE 業者CD = " & agvalAlertSyokuzaiZaikoDataTbl(0, pIndex)
		xSql = xSql & "									AND 業者食材CD = '"& agvalAlertSyokuzaiZaikoDataTbl(5, pIndex) & "'"
		xSql = xSql & "									AND 在庫管理区分1 = 2)"		
	end if
	xSql = xSql & "		  AND H_発注予定F.発注日 = ''"
	xSql = xSql & "		  AND H_発注予定F.納品日 < '" & agstrSelectKikanFrom & "'" 
	xSql = xSql & "		) - ("
	''発注締前の発注数量を取得
	xSql = xSql & "		SELECT"
	if agvalAlertSyokuzaiZaikoDataTbl(17, pIndex) = "0" then		'発注単位
		xSql = xSql & "		ISNULL(SUM(H_発注F.発注数量),0)"
	else													'単価単位
		xSql = xSql & "		ISNULL(SUM(H_発注F.発注数量),0) * " & agvalAlertSyokuzaiZaikoDataTbl(9, pIndex)
	end if
	xSql = xSql & "		FROM H_発注F INNER JOIN M_業者企業食材 ON "
	xSql = xSql & "			(H_発注F.仕入先CD=M_業者企業食材.業者CD AND H_発注F.企業CD=M_業者企業食材.企業CD AND H_発注F.企業食材CD=M_業者企業食材.企業食材CD)"
	xSql = xSql & "		WHERE H_発注F.仕入先CD = " & agvalAlertSyokuzaiZaikoDataTbl(0, pIndex)
	xSql = xSql & "		  AND M_業者企業食材.業者食材CD = '" & agvalAlertSyokuzaiZaikoDataTbl(5, pIndex) & "'"
	if agvalAlertSyokuzaiZaikoDataTbl(11, pIndex) = "0" then
		xSql = xSql & "		  AND H_発注F.営業所CD = " & agvalAlertSyokuzaiZaikoDataTbl(1, pIndex)
	end if
	if agvalAlertSyokuzaiZaikoDataTbl(10, pIndex) = "1" then
		xSql = xSql & "   AND H_発注F.企業CD = " & agvalAlertSyokuzaiZaikoDataTbl(3, pIndex)
	else
		xSql = xSql & "   AND H_発注F.企業CD IN (SELECT 企業CD FROM M_食材在庫情報_卸" 		
		xSql = xSql & "							  WHERE 業者CD = " & agvalAlertSyokuzaiZaikoDataTbl(0, pIndex)
		xSql = xSql & "								AND 業者食材CD = '"& agvalAlertSyokuzaiZaikoDataTbl(5, pIndex) & "'"
		xSql = xSql & "								AND 在庫管理区分1 = 2)"		
	end if
	xSql = xSql & "		  AND H_発注F.発注締ﾌﾗｸﾞ = 0" 
	xSql = xSql & "		  AND H_発注F.納品日 < '" & agstrSelectKikanFrom & "'" 
	xSql = xSql & "		) - ("
	''発注締済み かつ 出荷未確定の数量を取得
	xSql = xSql & "		SELECT"
	if agvalAlertSyokuzaiZaikoDataTbl(17, pIndex) = "0" then		'発注単位
		xSql = xSql & "		ISNULL(SUM(S_入出荷予定伝票MF.仕入数量),0) / " & agvalAlertSyokuzaiZaikoDataTbl(9, pIndex)
	else													'単価単位
		xSql = xSql & "		ISNULL(SUM(S_入出荷予定伝票MF.仕入数量),0)"
	end if
	xSql = xSql & "		FROM S_入出荷予定伝票HF INNER JOIN S_入出荷予定伝票MF ON "
	xSql = xSql & "			(S_入出荷予定伝票HF.企業CD=S_入出荷予定伝票MF.企業CD AND S_入出荷予定伝票HF.企業伝票番号=S_入出荷予定伝票MF.企業伝票番号)"
	xSql = xSql & "		WHERE S_入出荷予定伝票HF.仕入先CD = " & agvalAlertSyokuzaiZaikoDataTbl(0, pIndex)
	xSql = xSql & "		  AND S_入出荷予定伝票MF.業者食材CD = '" & agvalAlertSyokuzaiZaikoDataTbl(5, pIndex) & "'"
	if agvalAlertSyokuzaiZaikoDataTbl(11, pIndex) = "0" then
		xSql = xSql & "		  AND S_入出荷予定伝票HF.仕入先営業所CD = " & agvalAlertSyokuzaiZaikoDataTbl(1, pIndex)
	end if
	if agvalAlertSyokuzaiZaikoDataTbl(10, pIndex) = "1" then
		xSql = xSql & "   AND S_入出荷予定伝票MF.企業CD = " & agvalAlertSyokuzaiZaikoDataTbl(3, pIndex)
	else
		xSql = xSql & "   AND S_入出荷予定伝票MF.企業CD IN (SELECT 企業CD FROM M_食材在庫情報_卸" 		
		xSql = xSql & "										 WHERE 業者CD = " & agvalAlertSyokuzaiZaikoDataTbl(0, pIndex)
		xSql = xSql & "										   AND 業者食材CD = '"& agvalAlertSyokuzaiZaikoDataTbl(5, pIndex) & "'"
		xSql = xSql & "										   AND 在庫管理区分1 = 2)"		
	end if
	xSql = xSql & "		  AND S_入出荷予定伝票HF.出荷確定ﾌﾗｸﾞ = 0" 
	xSql = xSql & "		  AND S_入出荷予定伝票HF.仕入日 < '" & agstrSelectKikanFrom & "'" 
	xSql = xSql & "		)"
	
	'**条件総残数
	xSql = xSql & ", 条件総残数 = ("
	xSql = xSql & "		SELECT SUM(賞味期限残数)"
	xSql = xSql & "		FROM WH_卸在庫照会_ｱﾗｰﾄ検索"
	xSql = xSql & "		WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "		  AND 作成日時 = '" & agstrDateTime & "'"
	xSql = xSql & "		  AND 業者CD = " & agvalAlertSyokuzaiZaikoDataTbl(0, pIndex)
	if agvalAlertSyokuzaiZaikoDataTbl(11, pIndex) = "0" then
		xSql = xSql & "		  AND 営業所CD = " & agvalAlertSyokuzaiZaikoDataTbl(1, pIndex)
	end if
	xSql = xSql & "		  AND 企業CD = " & agvalAlertSyokuzaiZaikoDataTbl(3, pIndex)
	xSql = xSql & "		  AND 業者食材CD = '" & agvalAlertSyokuzaiZaikoDataTbl(5, pIndex) & "'"
	xSql = xSql & "		)"
	
	'**入庫予定数
	xSql = xSql & ", 入庫予定数 = ("
	xSql = xSql & "		SELECT ISNULL(SUM(数量),0) FROM G_卸在庫入出庫F"
	xSql = xSql & "		WHERE 仕入先CD = " & agvalAlertSyokuzaiZaikoDataTbl(0, pIndex)
	xSql = xSql & "		  AND 業者食材CD = '" & agvalAlertSyokuzaiZaikoDataTbl(5, pIndex) & "'"
	if agvalAlertSyokuzaiZaikoDataTbl(11, pIndex) = "0" then
		xSql = xSql & "		  AND 営業所CD = " & agvalAlertSyokuzaiZaikoDataTbl(1, pIndex)
	end if
	if agvalAlertSyokuzaiZaikoDataTbl(10, pIndex) = "1" then
		xSql = xSql & "   AND 企業CD = " & agvalAlertSyokuzaiZaikoDataTbl(3, pIndex)
	end if
	xSql = xSql & "		  AND ﾃﾞｰﾀ種別 = 'N'" 
	xSql = xSql & "		  AND 年月日 >= '" & agstrSelectKikanFrom & "'"
	xSql = xSql & "		)"

	'**出庫確定数
	xSql = xSql & ", 出庫確定数 = ("
	xSql = xSql & "		SELECT ISNULL(SUM(数量),0) FROM G_卸在庫入出庫F"
	xSql = xSql & "		WHERE 仕入先CD = " & agvalAlertSyokuzaiZaikoDataTbl(0, pIndex)
	xSql = xSql & "		  AND 業者食材CD = '" & agvalAlertSyokuzaiZaikoDataTbl(5, pIndex) & "'"
	if agvalAlertSyokuzaiZaikoDataTbl(11, pIndex) = "0" then
		xSql = xSql & "		  AND 営業所CD = " & agvalAlertSyokuzaiZaikoDataTbl(1, pIndex)
	end if
	if agvalAlertSyokuzaiZaikoDataTbl(10, pIndex) = "1" then
		xSql = xSql & "   AND 企業CD = " & agvalAlertSyokuzaiZaikoDataTbl(3, pIndex)
	end if
	xSql = xSql & "		  AND ﾃﾞｰﾀ種別 = 'S'"
	xSql = xSql & "	      AND 年月日 >= '" & agstrSelectKikanFrom & "'"
	xSql = xSql & "	      AND 年月日 <= '" & left(cfSetDatetime(),10) & "'"
	xSql = xSql & "		)"

	'**出庫予定数
	xSql = xSql & ", 出庫予定数 = ("
	'''年月日＞ｼｽﾃﾑ日付の数量を取得
	xSql = xSql & "		SELECT ISNULL(SUM(数量),0) FROM G_卸在庫入出庫F"
	xSql = xSql & "		WHERE 仕入先CD = " & agvalAlertSyokuzaiZaikoDataTbl(0, pIndex)
	xSql = xSql & "		  AND 業者食材CD = '" & agvalAlertSyokuzaiZaikoDataTbl(5, pIndex) & "'"
	if agvalAlertSyokuzaiZaikoDataTbl(11, pIndex) = "0" then
		xSql = xSql & "	  AND 営業所CD = " & agvalAlertSyokuzaiZaikoDataTbl(1, pIndex)
	end if
	if agvalAlertSyokuzaiZaikoDataTbl(10, pIndex) = "1" then
		xSql = xSql & "   AND 企業CD = " & agvalAlertSyokuzaiZaikoDataTbl(3, pIndex)
	end if
	xSql = xSql & "		  AND ﾃﾞｰﾀ種別 = 'S'" 
	if agstrSelectKikanFrom <= left(cfSetDatetime(),10) then
		xSql = xSql & "   AND 年月日 >= '" & left(cfSetDatetime(),10) & "'" 
	else
		xSql = xSql & "	  AND 年月日 >= '" & agstrSelectKikanFrom & "'" 	
	end if
	xSql = xSql & "		) + ("				
	''発注締前の数量を取得
	xSql = xSql & "		SELECT ISNULL(SUM(H_発注予定F.発注予定数量),0) * " & agvalAlertSyokuzaiZaikoDataTbl(9, pIndex)
	xSql = xSql & "		FROM H_発注予定F INNER JOIN M_業者企業食材 ON "
	xSql = xSql & "			(H_発注予定F.仕入先CD=M_業者企業食材.業者CD AND H_発注予定F.企業CD=M_業者企業食材.企業CD AND H_発注予定F.企業食材CD=M_業者企業食材.企業食材CD)"
	xSql = xSql & "		WHERE H_発注予定F.仕入先CD = " & agvalAlertSyokuzaiZaikoDataTbl(0, pIndex)
	xSql = xSql & "		  AND M_業者企業食材.業者食材CD = '" & agvalAlertSyokuzaiZaikoDataTbl(5, pIndex) & "'"
	if agvalAlertSyokuzaiZaikoDataTbl(11, pIndex) = "0" then
		xSql = xSql & "   AND H_発注予定F.営業所CD = " & agvalAlertSyokuzaiZaikoDataTbl(1, pIndex)
	end if
	if agvalAlertSyokuzaiZaikoDataTbl(10, pIndex) = "1" then
		xSql = xSql & "   AND H_発注予定F.企業CD = " & agvalAlertSyokuzaiZaikoDataTbl(3, pIndex)
	else
		xSql = xSql & "   AND H_発注予定F.企業CD IN (SELECT 企業CD FROM M_食材在庫情報_卸" 		
		xSql = xSql & "								  WHERE 業者CD = " & agvalAlertSyokuzaiZaikoDataTbl(0, pIndex)
		xSql = xSql & "									AND 業者食材CD = '"& agvalAlertSyokuzaiZaikoDataTbl(5, pIndex) & "'"
		xSql = xSql & "									AND 在庫管理区分1 = 2)"		
	end if
	xSql = xSql & "		  AND H_発注予定F.発注日 = ''"
	if agstrSelectKikanFrom <= left(cfSetDatetime(),10) then
		xSql = xSql & "	  AND H_発注予定F.納品日 >= '" & left(cfSetDatetime(),10) & "'" 
	else
		xSql = xSql & "	  AND H_発注予定F.納品日 >= '" & agstrSelectKikanFrom & "'" 
	end if
	xSql = xSql & "		) + ("
	'''発注締前の発注数量を取得
	xSql = xSql & "		SELECT ISNULL(SUM(H_発注F.発注数量),0) * " & agvalAlertSyokuzaiZaikoDataTbl(9, pIndex)
	xSql = xSql & "		FROM H_発注F INNER JOIN M_業者企業食材 ON "
	xSql = xSql & "			(H_発注F.仕入先CD=M_業者企業食材.業者CD AND H_発注F.企業CD=M_業者企業食材.企業CD AND H_発注F.企業食材CD=M_業者企業食材.企業食材CD)"
	xSql = xSql & "		WHERE H_発注F.仕入先CD = " & agvalAlertSyokuzaiZaikoDataTbl(0, pIndex)
	xSql = xSql & "		  AND M_業者企業食材.業者食材CD = '" & agvalAlertSyokuzaiZaikoDataTbl(5, pIndex) & "'"
	if agvalAlertSyokuzaiZaikoDataTbl(11, pIndex) = "0" then
		xSql = xSql & "	  AND H_発注F.営業所CD = " & agvalAlertSyokuzaiZaikoDataTbl(1, pIndex)
	end if
	if agvalAlertSyokuzaiZaikoDataTbl(10, pIndex) = "1" then
		xSql = xSql & "   AND H_発注F.企業CD = " & agvalAlertSyokuzaiZaikoDataTbl(3, pIndex)
	else
		xSql = xSql & "   AND H_発注F.企業CD IN (SELECT 企業CD FROM M_食材在庫情報_卸" 		
		xSql = xSql & "							  WHERE 業者CD = " & agvalAlertSyokuzaiZaikoDataTbl(0, pIndex)
		xSql = xSql & "								AND 業者食材CD = '"& agvalAlertSyokuzaiZaikoDataTbl(5, pIndex) & "'"
		xSql = xSql & "								AND 在庫管理区分1 = 2)"		
	end if
	xSql = xSql & "		  AND H_発注F.発注締ﾌﾗｸﾞ = 0" 
	if agstrSelectKikanFrom <= left(cfSetDatetime(),10) then
		xSql = xSql & "	  AND H_発注F.納品日 >= '" & left(cfSetDatetime(),10) & "'" 
	else
		xSql = xSql & "	  AND H_発注F.納品日 >= '" & agstrSelectKikanFrom & "'" 
	end if
	xSql = xSql & "		) + ("				
	'''発注締済みかつ出荷未確定の数量を取得
	xSql = xSql & "		SELECT ISNULL(SUM(S_入出荷予定伝票MF.発注数量),0) * " & agvalAlertSyokuzaiZaikoDataTbl(9, pIndex)
	xSql = xSql & "		FROM S_入出荷予定伝票HF INNER JOIN S_入出荷予定伝票MF ON "
	xSql = xSql & "			(S_入出荷予定伝票HF.企業CD=S_入出荷予定伝票MF.企業CD AND S_入出荷予定伝票HF.企業伝票番号=S_入出荷予定伝票MF.企業伝票番号)"
	xSql = xSql & "		WHERE S_入出荷予定伝票HF.仕入先CD = " & agvalAlertSyokuzaiZaikoDataTbl(0, pIndex)
	xSql = xSql & "		  AND S_入出荷予定伝票MF.業者食材CD = '" & agvalAlertSyokuzaiZaikoDataTbl(5, pIndex) & "'"
	if agvalAlertSyokuzaiZaikoDataTbl(11, pIndex) = "0" then
		xSql = xSql & "	  AND S_入出荷予定伝票HF.仕入先営業所CD = " & agvalAlertSyokuzaiZaikoDataTbl(1, pIndex)
	end if
	if agvalAlertSyokuzaiZaikoDataTbl(10, pIndex) = "1" then
		xSql = xSql & "   AND S_入出荷予定伝票MF.企業CD = " & agvalAlertSyokuzaiZaikoDataTbl(3, pIndex)
	else
		xSql = xSql & "   AND S_入出荷予定伝票MF.企業CD IN (SELECT 企業CD FROM M_食材在庫情報_卸" 		
		xSql = xSql & "								    	 WHERE 業者CD = " & agvalAlertSyokuzaiZaikoDataTbl(0, pIndex)
		xSql = xSql & "									       AND 業者食材CD = '"& agvalAlertSyokuzaiZaikoDataTbl(5, pIndex) & "'"
		xSql = xSql & "										   AND 在庫管理区分1 = 2)"		
	end if
	xSql = xSql & "		  AND S_入出荷予定伝票HF.出荷確定ﾌﾗｸﾞ = 0" 
	if agstrSelectKikanFrom <= left(cfSetDatetime(),10) then
		xSql = xSql & "	  AND S_入出荷予定伝票HF.仕入日 >= '" & left(cfSetDatetime(),10) & "'" 
	else
		xSql = xSql & "	  AND S_入出荷予定伝票HF.仕入日 >= '" & agstrSelectKikanFrom & "'" 
	end if
	xSql = xSql & "		)"

	'**過去入荷未確定数ﾌﾗｸﾞ
	'【理論残の計算に用いられた入庫未確定数量 <> 0 →ﾌﾗｸﾞを立てる】
	xSql = xSql & ", 過去入荷未確定数ﾌﾗｸﾞ = CASE WHEN ("
	xSql = xSql & "         SELECT ISNULL(SUM(数量),0)"
	xSql = xSql & "           FROM G_卸在庫入庫予定F"
	xSql = xSql & "          WHERE G_卸在庫入庫予定F.仕入先CD = " & agvalAlertSyokuzaiZaikoDataTbl(0, pIndex)
	xSql = xSql & "            AND G_卸在庫入庫予定F.業者食材CD = '" & agvalAlertSyokuzaiZaikoDataTbl(5, pIndex) & "'"
	if agvalAlertSyokuzaiZaikoDataTbl(11, pIndex) = "0" then
		xSql = xSql & "        AND G_卸在庫入庫予定F.営業所CD = " & agvalAlertSyokuzaiZaikoDataTbl(1, pIndex)
	end if
	if agvalAlertSyokuzaiZaikoDataTbl(10, pIndex) = "1" then
		xSql = xSql & "        AND G_卸在庫入庫予定F.企業CD = " & agvalAlertSyokuzaiZaikoDataTbl(3, pIndex)
	end if
	xSql = xSql & "            AND G_卸在庫入庫予定F.年月日 < '" & agstrSelectKikanFrom & "'"
	xSql = xSql & "            AND G_卸在庫入庫予定F.入庫確定ﾌﾗｸﾞ = 0"
	xSql = xSql & "         ) <> 0 THEN 1 ELSE 0 END"

	'Update条件
	xSql = xSql & "	WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "	  AND 作成日時 = '" & agstrDateTime & "'"
	xSql = xSql & "	  AND 業者CD = " & agvalAlertSyokuzaiZaikoDataTbl(0, pIndex)
	if agvalAlertSyokuzaiZaikoDataTbl(11, pIndex) = "0" then
		xSql = xSql & "	  AND 営業所CD = " & agvalAlertSyokuzaiZaikoDataTbl(1, pIndex)
	end if
	xSql = xSql & "	  AND 企業CD = " & agvalAlertSyokuzaiZaikoDataTbl(3, pIndex)
	xSql = xSql & "	  AND 業者食材CD = '" & agvalAlertSyokuzaiZaikoDataTbl(5, pIndex) & "'"	
	
	afUpdateAlertZaikoSuryoSql = xSql

End Function
%>

<%
Function afSelectAlertZaikoSyokaiWorkSql2()
'************************************************************************
'*  関数名　　: Function afSelectAlertZaikoSyokaiWorkSql2() 
'*  版数　　　: 001
'*  機能概要　: ワークテーブルのSelect文（WH_卸在庫照会_ｱﾗｰﾄ検索）
'*  引数　　　: 無し
'*  戻り値　　: SQL文
'*  備考　　　:
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする  by 土井
'*  更新履歴　: 2011/06/15 Rev 11.6.15 CK在庫対応  by 神田
'************************************************************************
Dim xSql	'SQL文

	afSelectAlertZaikoSyokaiWorkSql2 = ""
	
	xSql = ""
	'Select文
	xSql = xSql & " SELECT DISTINCT" 
	xSql = xSql & "  A.業者CD"
	xSql = xSql & ", A.営業所CD"
	xSql = xSql & ", A.営業所名"
	xSql = xSql & ", CASE WHEN A.在庫管理区分1 = 2 THEN 0 ELSE A.企業CD END AS 企業CD"
	xSql = xSql & ", A.企業名"
	xSql = xSql & ", A.業者食材CD"
	xSql = xSql & ", A.業者食材名"
	xSql = xSql & ", A.規格"
	xSql = xSql & ", A.前日理論在庫数"
	xSql = xSql & ", A.条件総残数"
	xSql = xSql & ", A.単位名"
	if aglngSelectHyojiTani = "1" then
		xSql = xSql & ", A.賞味期限"
		xSql = xSql & ", A.賞味期限残数"
	else
		xSql = xSql & ", '', 0"
	end if
	xSql = xSql & ", A.在庫管理区分1"
	xSql = xSql & ", A.在庫管理区分2"
	xSql = xSql & ", A.入数"
	xSql = xSql & ", A.企業食材CD"
	xSql = xSql & ", A.企業食材名称"
	xSql = xSql & ", A.警告数"
	xSql = xSql & ", A.過去入荷未確定数ﾌﾗｸﾞ"
	xSql = xSql & " FROM WH_卸在庫照会_ｱﾗｰﾄ検索 A"
	xSql = xSql & " WHERE A.SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & " AND A.作成日時 = '" & agstrDateTime & "'"
	select case aglngSelectOutputRdo
	case "1"	'在庫数0以下は表示しない
		xSql = xSql & " GROUP BY A.業者CD, A.営業所CD, A.営業所名, A.企業CD, A.企業名, A.業者食材CD, A.業者食材名, A.規格"
		xSql = xSql & ", A.単位名, A.在庫管理区分1, A.在庫管理区分2, A.入数"
		xSql = xSql & ", A.前日理論在庫数, A.条件総残数, A.入庫予定数, A.出庫確定数, A.出庫予定数, A.企業食材CD, A.企業食材名称"
		xSql = xSql & ", A.警告数, A.過去入荷未確定数ﾌﾗｸﾞ"
		if aglngSelectHyojiTani = "1" then	
			xSql = xSql & ", A.賞味期限, A.賞味期限残数"
			xSql = xSql & " HAVING A.賞味期限残数 > 0"
		else
			xSql = xSql & " HAVING A.条件総残数 > 0"	
		end if
	case "2"	'在庫数0以下を表示
		xSql = xSql & " GROUP BY A.業者CD, A.営業所CD, A.営業所名, A.企業CD, A.企業名, A.業者食材CD, A.業者食材名, A.規格"
		xSql = xSql & ", A.単位名, A.在庫管理区分1, A.在庫管理区分2, A.入数" 
		xSql = xSql & ", A.前日理論在庫数, A.条件総残数, A.入庫予定数, A.出庫確定数, A.出庫予定数, A.企業食材CD, A.企業食材名称"
		xSql = xSql & ", A.警告数, A.過去入荷未確定数ﾌﾗｸﾞ"
		if aglngSelectHyojiTani = "1" then	
			xSql = xSql & ", A.賞味期限, A.賞味期限残数"
			xSql = xSql & " HAVING A.賞味期限残数 <= 0"
		else
			xSql = xSql & " HAVING A.条件総残数 <= 0"	
		end if
	case "3"	'警告数以下を表示
		xSql = xSql & " GROUP BY A.業者CD, A.営業所CD, A.営業所名, A.企業CD, A.企業名, A.業者食材CD, A.業者食材名, A.規格"
		xSql = xSql & ", A.単位名, A.在庫管理区分1, A.在庫管理区分2, A.入数" 
		xSql = xSql & ", A.前日理論在庫数, A.条件総残数, A.入庫予定数, A.出庫確定数, A.出庫予定数, A.企業食材CD, A.企業食材名称"
		xSql = xSql & ", A.警告数, A.過去入荷未確定数ﾌﾗｸﾞ"
		if aglngSelectHyojiTani = "1" then	
			xSql = xSql & ", A.賞味期限, A.賞味期限残数"
			xSql = xSql & " HAVING A.賞味期限残数 <= A.警告数"
		else
			xSql = xSql & " HAVING A.条件総残数 <= A.警告数"	
		end if
	end select 
	xSql = xSql & " ORDER BY A.営業所CD, A.業者食材CD, 企業CD"

	afSelectAlertZaikoSyokaiWorkSql2 = xSql

End Function
%>

<%
Function afUpdateNyusyukkoSuryoSql(pIndex)
'************************************************************************
'*  関数名　　: Function afUpdateNyusyukkoSuryoSql() 
'*  版数　　　: 001
'*  機能概要　: ワークテーブルへのUpdate文（WH_在庫照会_入出庫明細）
'*  引数　　　: pIndex : 配列のIndex
'*  戻り値　　: SQL文
'*  備考　　　:
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする  by 土井
'*  更新履歴　: 2011/06/15 Rev 11.6.15 CK在庫対応  by 神田
'*      　　　: Rev 14.10.30  食材単位管理の場合に管理対象外企業のデータも加味されていたバグ対応  by 土井
'************************************************************************
Dim xSql	'SQL文

	afUpdateNyusyukkoSuryoSql = ""
	
	xSql = ""
	'Update文
	xSql = xSql & " UPDATE WH_卸在庫照会_入出庫明細 SET"

	'**理論在庫数
	xSql = xSql & " 理論在庫数 = ("
	if pIndex = 0 then
		xSql = xSql & "		SELECT ISNULL(SUM(理論残),0) - "
		xSql = xSql & "			("
		xSql = xSql & "			SELECT ISNULL(SUM(数量),0)"
		xSql = xSql & "			FROM G_卸在庫入出庫F"
		xSql = xSql & "			WHERE G_卸在庫入出庫F.仕入先CD = " & agvalNyusyukkoDataTbl(0, pIndex)
		xSql = xSql & "			  AND G_卸在庫入出庫F.業者食材CD = '" & agvalNyusyukkoDataTbl(3, pIndex) & "'"
		if cint(aglngEigyosyoCd) <> -1 then
			xSql = xSql & "	  AND G_卸在庫入出庫F.営業所CD = " & agvalNyusyukkoDataTbl(1, pIndex)
		end if
		if agvalNyusyukkoDataTbl(2, pIndex) <> "0" then
			xSql = xSql & "	  AND G_卸在庫入出庫F.企業CD = " & agvalNyusyukkoDataTbl(2, pIndex)
		end if
		xSql = xSql & "			  AND G_卸在庫入出庫F.年月日 >= '" & agstrNyusyukkoFrom & "'" 
		xSql = xSql & "			)"
		xSql = xSql & "		FROM G_卸在庫F"
		xSql = xSql & "		WHERE G_卸在庫F.仕入先CD = " & agvalNyusyukkoDataTbl(0, pIndex)
		xSql = xSql & "		  AND G_卸在庫F.業者食材CD = '" & agvalNyusyukkoDataTbl(3, pIndex) & "'"
		if cint(aglngEigyosyoCd) <> -1 then
			xSql = xSql & "	  AND G_卸在庫F.営業所CD = " & agvalNyusyukkoDataTbl(1, pIndex)
		end if
		if agvalNyusyukkoDataTbl(2, pIndex) <> "0" then
			xSql = xSql & "	  AND G_卸在庫F.企業CD = " & agvalNyusyukkoDataTbl(2, pIndex)
		end if
		xSql = xSql & "		)"

		''From日>納品日の出荷確定前ﾃﾞｰﾀを取得
		xSql = xSql & "		  -	("
		''''発注締前の発注予定数量を取得
		xSql = xSql & "		SELECT"
		if aglZaikoKanriTani = "0" then		'発注単位
			xSql = xSql & "		ISNULL(SUM(H_発注予定F.発注予定数量),0)"	
		else													'単価単位
			xSql = xSql & "		ISNULL(SUM(H_発注予定F.発注予定数量),0) * " & aglngIrisu	
		end if
		xSql = xSql & "		FROM H_発注予定F INNER JOIN M_業者企業食材 ON "
		xSql = xSql & "			(H_発注予定F.仕入先CD=M_業者企業食材.業者CD AND H_発注予定F.企業CD=M_業者企業食材.企業CD AND H_発注予定F.企業食材CD=M_業者企業食材.企業食材CD)"
		xSql = xSql & "		WHERE H_発注予定F.仕入先CD = " & agvalNyusyukkoDataTbl(0, pIndex)
		xSql = xSql & "		  AND M_業者企業食材.業者食材CD = '" & agvalNyusyukkoDataTbl(3, pIndex) & "'"
		if cint(aglngEigyosyoCd) <> -1 then
			xSql = xSql & "		  AND H_発注予定F.営業所CD = " & agvalNyusyukkoDataTbl(1, pIndex)
		end if
		if agvalNyusyukkoDataTbl(2, pIndex) <> "0" then
			xSql = xSql & "   AND H_発注予定F.企業CD = " & agvalNyusyukkoDataTbl(2, pIndex)
		else
			xSql = xSql & "   AND H_発注予定F.企業CD IN (SELECT 企業CD FROM M_食材在庫情報_卸" 		
			xSql = xSql & "								  WHERE 業者CD = " & agvalNyusyukkoDataTbl(0, pIndex)
			xSql = xSql & "									AND 業者食材CD = '"& agvalNyusyukkoDataTbl(3, pIndex) & "'"
			xSql = xSql & "									AND 在庫管理区分1 = 2)"		
		end if
		xSql = xSql & "		  AND H_発注予定F.発注日 = ''"
		xSql = xSql & "		  AND H_発注予定F.納品日 < '" & agstrNyusyukkoFrom & "'" 
		xSql = xSql & "		) - ("
		''発注締前の発注数量を取得
		xSql = xSql & "		SELECT"
		if aglZaikoKanriTani = "0" then		'発注単位
			xSql = xSql & "		ISNULL(SUM(H_発注F.発注数量),0)"
		else													'単価単位
			xSql = xSql & "		ISNULL(SUM(H_発注F.発注数量),0) * " & aglngIrisu
		end if
		xSql = xSql & "		FROM H_発注F INNER JOIN M_業者企業食材 ON "
		xSql = xSql & "			(H_発注F.仕入先CD=M_業者企業食材.業者CD AND H_発注F.企業CD=M_業者企業食材.企業CD AND H_発注F.企業食材CD=M_業者企業食材.企業食材CD)"
		xSql = xSql & "		WHERE H_発注F.仕入先CD = " & agvalNyusyukkoDataTbl(0, pIndex)
		xSql = xSql & "		  AND M_業者企業食材.業者食材CD = '" & agvalNyusyukkoDataTbl(3, pIndex) & "'"
		if cint(aglngEigyosyoCd) <> -1 then
			xSql = xSql & "		  AND H_発注F.営業所CD = " & agvalNyusyukkoDataTbl(1, pIndex)
		end if
		if agvalNyusyukkoDataTbl(2, pIndex) <> "0" then
			xSql = xSql & "   AND H_発注F.企業CD = " & agvalNyusyukkoDataTbl(2, pIndex)
		else
			xSql = xSql & "   AND H_発注F.企業CD IN (SELECT 企業CD FROM M_食材在庫情報_卸" 		
			xSql = xSql & "							  WHERE 業者CD = " & agvalNyusyukkoDataTbl(0, pIndex)
			xSql = xSql & "								AND 業者食材CD = '"& agvalNyusyukkoDataTbl(3, pIndex) & "'"
			xSql = xSql & "								AND 在庫管理区分1 = 2)"		
		end if
		xSql = xSql & "		  AND H_発注F.発注締ﾌﾗｸﾞ = 0" 
		xSql = xSql & "		  AND H_発注F.納品日 < '" & agstrNyusyukkoFrom & "'" 
		xSql = xSql & "		) - ("
		''発注締済み かつ 出荷未確定の数量を取得
		xSql = xSql & "		SELECT"
		if aglZaikoKanriTani = "0" then		'発注単位
			xSql = xSql & "		ISNULL(SUM(S_入出荷予定伝票MF.仕入数量),0) / " & aglngIrisu
		else													'単価単位
			xSql = xSql & "		ISNULL(SUM(S_入出荷予定伝票MF.仕入数量),0)"
		end if
		xSql = xSql & "		FROM S_入出荷予定伝票HF INNER JOIN S_入出荷予定伝票MF ON "
		xSql = xSql & "			(S_入出荷予定伝票HF.企業CD=S_入出荷予定伝票MF.企業CD AND S_入出荷予定伝票HF.企業伝票番号=S_入出荷予定伝票MF.企業伝票番号)"
		xSql = xSql & "		WHERE S_入出荷予定伝票HF.仕入先CD = " & agvalNyusyukkoDataTbl(0, pIndex)
		xSql = xSql & "		  AND S_入出荷予定伝票MF.業者食材CD = '" & agvalNyusyukkoDataTbl(3, pIndex) & "'"
		if cint(aglngEigyosyoCd) <> -1 then
			xSql = xSql & "		  AND S_入出荷予定伝票HF.仕入先営業所CD = " & agvalNyusyukkoDataTbl(1, pIndex)
		end if
		if agvalNyusyukkoDataTbl(2, pIndex) <> "0" then
			xSql = xSql & "   AND S_入出荷予定伝票MF.企業CD = " & agvalNyusyukkoDataTbl(2, pIndex)
		else
			xSql = xSql & "   AND S_入出荷予定伝票MF.企業CD IN (SELECT 企業CD FROM M_食材在庫情報_卸" 		
			xSql = xSql & "									     WHERE 業者CD = " & agvalNyusyukkoDataTbl(0, pIndex)
			xSql = xSql & "										   AND 業者食材CD = '"& agvalNyusyukkoDataTbl(3, pIndex) & "'"
			xSql = xSql & "										   AND 在庫管理区分1 = 2)"		
		end if
		xSql = xSql & "		  AND S_入出荷予定伝票HF.出荷確定ﾌﾗｸﾞ = 0" 
		xSql = xSql & "		  AND S_入出荷予定伝票HF.仕入日 < '" & agstrNyusyukkoFrom & "'" 
		xSql = xSql & "		)"

	else
		xSql = xSql & " 0"
		xSql = xSql & "		)"
	end if

	'**入庫数
	xSql = xSql & ", 入庫数 = ("
	xSql = xSql & "		SELECT ISNULL(SUM(数量),0) FROM G_卸在庫入出庫F"
	xSql = xSql & "		WHERE 仕入先CD = " & agvalNyusyukkoDataTbl(0, pIndex)
	if cint(aglngEigyosyoCd) <> -1 then
		xSql = xSql & "		  AND 営業所CD = " & agvalNyusyukkoDataTbl(1, pIndex)
	end if
	if agvalNyusyukkoDataTbl(2, pIndex) <> "0" then
		xSql = xSql & "		  AND 企業CD = " & agvalNyusyukkoDataTbl(2, pIndex)
	end if
	xSql = xSql & "		  AND 業者食材CD = '" & agvalNyusyukkoDataTbl(3, pIndex) & "'"
	xSql = xSql & "		  AND 賞味期限 = '" & agvalNyusyukkoDataTbl(5, pIndex) & "'"
	xSql = xSql & "		  AND (ﾃﾞｰﾀ種別 = 'N' OR (ﾃﾞｰﾀ種別 = 'C' AND 数量 >= 0))"
	if agvalNyusyukkoDataTbl(6, pIndex) <> "－" then
		xSql = xSql & " AND ﾛｯﾄ番号 = '" & agvalNyusyukkoDataTbl(6, pIndex) & "'"
	else
		if agstrLotNoFrom <> "" then
			xSql = xSql & " AND ﾛｯﾄ番号 >= '" & agstrLotNoFrom & "'"
		end if		
		if agstrLotNoTo <> "" then
			xSql = xSql & " AND ﾛｯﾄ番号 <= '" & agstrLotNoTo & "'"				
		end if	
	end if
	if agvalNyusyukkoDataTbl(7, pIndex) <> "" then
		xSql = xSql & " AND ﾃﾞｰﾀ種別 = '" & agvalNyusyukkoDataTbl(7, pIndex) & "'"	
	end if 
	if agvalNyusyukkoDataTbl(8, pIndex) <> "99" then
		xSql = xSql & " AND ﾃﾞｰﾀ区分 = '" & agvalNyusyukkoDataTbl(8, pIndex) & "'"
		if 	agvalNyusyukkoDataTbl(4, pIndex) >= agstrNyusyukkoFrom and agvalNyusyukkoDataTbl(4, pIndex) <= left(cfSetDatetime(),10) then
			xSql = xSql & " AND 年月日 = '" & agvalNyusyukkoDataTbl(4, pIndex) & "'"
		else
			xSql = xSql & " AND 年月日 = ''"
		end if
	else
		xSql = xSql & "	  AND 年月日 >= '" & agstrNyusyukkoFrom & "'"
		xSql = xSql & "	  AND 年月日 <= '" & left(cfSetDatetime(),10) & "'"
	end if 
	xSql = xSql & "		)"

	'**入庫予定数
	xSql = xSql & ", 入庫予定数 = ("
	xSql = xSql & "		SELECT ISNULL(SUM(数量),0) FROM G_卸在庫入出庫F"
	xSql = xSql & "		WHERE 仕入先CD = " & agvalNyusyukkoDataTbl(0, pIndex)
	if cint(aglngEigyosyoCd) <> -1 then
		xSql = xSql & "		  AND 営業所CD = " & agvalNyusyukkoDataTbl(1, pIndex)
	end if
	if agvalNyusyukkoDataTbl(2, pIndex) <> "0" then
		xSql = xSql & "		  AND 企業CD = " & agvalNyusyukkoDataTbl(2, pIndex)
	end if
	xSql = xSql & "		  AND 業者食材CD = '" & agvalNyusyukkoDataTbl(3, pIndex) & "'"
	xSql = xSql & "		  AND 賞味期限 = '" & agvalNyusyukkoDataTbl(5, pIndex) & "'"
	xSql = xSql & "		  AND (ﾃﾞｰﾀ種別 = 'N' OR (ﾃﾞｰﾀ種別 = 'C' AND 数量 >= 0))"
	if agvalNyusyukkoDataTbl(6, pIndex) <> "－" then
		xSql = xSql & " AND ﾛｯﾄ番号 = '" & agvalNyusyukkoDataTbl(6, pIndex) & "'"	
	else
		if agstrLotNoFrom <> "" then
			xSql = xSql & " AND ﾛｯﾄ番号 >= '" & agstrLotNoFrom & "'"
		end if		
		if agstrLotNoTo <> "" then
			xSql = xSql & " AND ﾛｯﾄ番号 <= '" & agstrLotNoTo & "'"				
		end if	
	end if
	if agvalNyusyukkoDataTbl(7, pIndex) <> "" then
		xSql = xSql & " AND ﾃﾞｰﾀ種別 = '" & agvalNyusyukkoDataTbl(7, pIndex) & "'"	
	end if 
	if agvalNyusyukkoDataTbl(8, pIndex) <> "99" then
		xSql = xSql & " AND ﾃﾞｰﾀ区分 = '" & agvalNyusyukkoDataTbl(8, pIndex) & "'"	
		if 	agvalNyusyukkoDataTbl(4, pIndex) > left(cfSetDatetime(),10) and agvalNyusyukkoDataTbl(4, pIndex) <= agstrNyusyukkoTo then
			xSql = xSql & " AND 年月日 = '" & agvalNyusyukkoDataTbl(4, pIndex) & "'"
		else
			xSql = xSql & " AND 年月日 = ''"
		end if
	else
		xSql = xSql & "		  AND 年月日 > '" & left(cfSetDatetime(),10) & "'"
		xSql = xSql & "	      AND 年月日 <= '" & agstrNyusyukkoTo & "'"
	end if
	xSql = xSql & "		)"

	'**出庫確定数
	xSql = xSql & ", 出庫確定数 = ("
	xSql = xSql & "		SELECT ISNULL(SUM(数量),0)*(-1) FROM G_卸在庫入出庫F"
	xSql = xSql & "		WHERE 仕入先CD = " & agvalNyusyukkoDataTbl(0, pIndex)
	if cint(aglngEigyosyoCd) <> -1 then
		xSql = xSql & "		  AND 営業所CD = " & agvalNyusyukkoDataTbl(1, pIndex)
	end if
	if agvalNyusyukkoDataTbl(2, pIndex) <> "0" then
		xSql = xSql & "		  AND 企業CD = " & agvalNyusyukkoDataTbl(2, pIndex)
	end if
	xSql = xSql & "		  AND 業者食材CD = '" & agvalNyusyukkoDataTbl(3, pIndex) & "'"
	xSql = xSql & "		  AND 賞味期限 = '" & agvalNyusyukkoDataTbl(5, pIndex) & "'"
	xSql = xSql & "		  AND (ﾃﾞｰﾀ種別 = 'S' OR (ﾃﾞｰﾀ種別 = 'C' AND 数量 < 0))"
	if agvalNyusyukkoDataTbl(6, pIndex) <> "－" then
		xSql = xSql & " AND ﾛｯﾄ番号 = '" & agvalNyusyukkoDataTbl(6, pIndex) & "'"	
	else
		if agstrLotNoFrom <> "" then
			xSql = xSql & " AND ﾛｯﾄ番号 >= '" & agstrLotNoFrom & "'"
		end if		
		if agstrLotNoTo <> "" then
			xSql = xSql & " AND ﾛｯﾄ番号 <= '" & agstrLotNoTo & "'"				
		end if	
	end if
	if agvalNyusyukkoDataTbl(7, pIndex) <> "" then
		xSql = xSql & " AND ﾃﾞｰﾀ種別 = '" & agvalNyusyukkoDataTbl(7, pIndex) & "'"	
	end if 
	if agvalNyusyukkoDataTbl(8, pIndex) <> "99" then
		xSql = xSql & " AND ﾃﾞｰﾀ区分 = '" & agvalNyusyukkoDataTbl(8, pIndex) & "'"	
		if 	agvalNyusyukkoDataTbl(4, pIndex) >= agstrNyusyukkoFrom and agvalNyusyukkoDataTbl(4, pIndex) <= left(cfSetDatetime(),10) then
			xSql = xSql & " AND 年月日 = '" & agvalNyusyukkoDataTbl(4, pIndex) & "'"
		else
			xSql = xSql & " AND 年月日 = ''"
		end if
	else
		xSql = xSql & "	  AND 年月日 >= '" & agstrNyusyukkoFrom & "'"
		xSql = xSql & "	  AND 年月日 <= '" & left(cfSetDatetime(),10) & "'"
	end if 
	xSql = xSql & "		)"

	'**出庫予定数
	xSql = xSql & ", 出庫予定数 = ("
	xSql = xSql & "		SELECT ISNULL(SUM(数量),0)*(-1) FROM G_卸在庫入出庫F"
	xSql = xSql & "		WHERE 仕入先CD = " & agvalNyusyukkoDataTbl(0, pIndex)
	if cint(aglngEigyosyoCd) <> -1 then
		xSql = xSql & "		  AND 営業所CD = " & agvalNyusyukkoDataTbl(1, pIndex)
	end if
	if agvalNyusyukkoDataTbl(2, pIndex) <> "0" then
		xSql = xSql & "		  AND 企業CD = " & agvalNyusyukkoDataTbl(2, pIndex)
	end if
	xSql = xSql & "		  AND 業者食材CD = '" & agvalNyusyukkoDataTbl(3, pIndex) & "'"
	xSql = xSql & "		  AND 賞味期限 = '" & agvalNyusyukkoDataTbl(5, pIndex) & "'"
	xSql = xSql & "		  AND (ﾃﾞｰﾀ種別 = 'S' OR (ﾃﾞｰﾀ種別 = 'C' AND 数量 < 0))"
	if agvalNyusyukkoDataTbl(6, pIndex) <> "－" then
		xSql = xSql & " AND ﾛｯﾄ番号 = '" & agvalNyusyukkoDataTbl(6, pIndex) & "'"	
	else
		if agstrLotNoFrom <> "" then
			xSql = xSql & " AND ﾛｯﾄ番号 >= '" & agstrLotNoFrom & "'"
		end if		
		if agstrLotNoTo <> "" then
			xSql = xSql & " AND ﾛｯﾄ番号 <= '" & agstrLotNoTo & "'"				
		end if	
	end if
	if agvalNyusyukkoDataTbl(7, pIndex) <> "" then
		xSql = xSql & " AND ﾃﾞｰﾀ種別 = '" & agvalNyusyukkoDataTbl(7, pIndex) & "'"	
	end if 
	if agvalNyusyukkoDataTbl(8, pIndex) <> "99" then
		xSql = xSql & " AND ﾃﾞｰﾀ区分 = '" & agvalNyusyukkoDataTbl(8, pIndex) & "'"	
		if 	agvalNyusyukkoDataTbl(4, pIndex) > left(cfSetDatetime(),10) and agvalNyusyukkoDataTbl(4, pIndex) <= agstrNyusyukkoTo then
			xSql = xSql & " AND 年月日 = '" & agvalNyusyukkoDataTbl(4, pIndex) & "'"
		else
			xSql = xSql & " AND 年月日 = ''"
		end if
	else
		xSql = xSql & "		  AND 年月日 > '" & left(cfSetDatetime(),10) & "'"
		xSql = xSql & "	      AND 年月日 <= '" & agstrNyusyukkoTo & "'"
	end if 
	xSql = xSql & "		)"				

	xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & " AND 作成日時 = '" & agstrDateTime & "'"
	xSql = xSql & " AND 業者CD = " & agvalNyusyukkoDataTbl(0, pIndex)
	if cint(aglngEigyosyoCd) <> -1 then
		xSql = xSql & " AND 営業所CD = " & agvalNyusyukkoDataTbl(1, pIndex)
	end if
	xSql = xSql & " AND 企業CD = " & agvalNyusyukkoDataTbl(2, pIndex)
	xSql = xSql & " AND 業者食材CD = '" & agvalNyusyukkoDataTbl(3, pIndex) & "'"
	xSql = xSql & " AND 賞味期限 = '" & agvalNyusyukkoDataTbl(5, pIndex) & "'"
	xSql = xSql & " AND 入出庫年月 = '" & agvalNyusyukkoDataTbl(4, pIndex) & "'"
	xSql = xSql & " AND ﾃﾞｰﾀ種別 = '" & agvalNyusyukkoDataTbl(7, pIndex) & "'"
	xSql = xSql & " AND ﾃﾞｰﾀ区分 = '" & agvalNyusyukkoDataTbl(8, pIndex) & "'"
	xSql = xSql & " AND ﾛｯﾄ番号 = '" & agvalNyusyukkoDataTbl(6, pIndex) & "'"

	afUpdateNyusyukkoSuryoSql = xSql

End Function
%>

<%
Function afUpdateNyusyukkoHikiateYoteiSuryoSql(pHikiateSu, pIndex)
'************************************************************************
'*  関数名　　: Function afUpdateNyusyukkoHikiateYoteiSuryoSql() 
'*  版数　　　: 001
'*  機能概要　: 仮引当数をUpdate（WH_在庫照会_入出庫明細）
'*  引数　　　: 無し
'*  戻り値　　: SQL文
'*  備考　　　:
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする  by 土井
'************************************************************************
Dim xSql

	xSql = ""
	
	xSql = xSql & " UPDATE WH_卸在庫照会_入出庫明細 SET"
	xSql = xSql & " 出庫予定数 = 出庫予定数 + " & pHikiateSu
	xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & " AND 作成日時 = '" & agstrDateTime & "'"
	xSql = xSql & " AND 業者CD = " & agvalNyusyukkoDataTbl(0, pIndex)
	if cint(aglngEigyosyoCd) <> -1 then
		xSql = xSql & " AND 営業所CD = " & agvalNyusyukkoDataTbl(1, pIndex)
	end if
	xSql = xSql & " AND 企業CD = " & agvalNyusyukkoDataTbl(2, pIndex)
	xSql = xSql & " AND 業者食材CD = '" & agvalNyusyukkoDataTbl(3, pIndex) & "'"
	xSql = xSql & " AND 賞味期限 = '" & agvalNyusyukkoDataTbl(5, pIndex) & "'"
	xSql = xSql & " AND 入出庫年月 = '" & agvalNyusyukkoDataTbl(4, pIndex) & "'"
	xSql = xSql & " AND ﾃﾞｰﾀ種別 = '" & agvalNyusyukkoDataTbl(7, pIndex) & "'"
	xSql = xSql & " AND ﾃﾞｰﾀ区分 = '" & agvalNyusyukkoDataTbl(8, pIndex) & "'"
	xSql = xSql & " AND ﾛｯﾄ番号 = '" & agvalNyusyukkoDataTbl(6, pIndex) & "'"
	
	afUpdateNyusyukkoHikiateYoteiSuryoSql = xSql

End Function
%>

<%
Function afSelectHikiateYoteiSql()
'************************************************************************
'*  関数名　　: Function afSelectHikiateYoteiSql() 
'*  版数　　　: 001
'*  機能概要　: 出荷日単位の引当予定数量取得（WH_在庫照会_出荷予定引当明細）
'*  引数　　　: 無し
'*  戻り値　　: SQL文
'*  備考　　　:
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする  by 土井
'*      　　　: Rev 14.10.30  食材単位管理の場合に管理対象外企業のデータも加味されていたバグ対応  by 土井
'************************************************************************
Dim xSql

	xSql = ""
	'Insert文
	xSql = xSql & " INSERT INTO WH_卸在庫照会_出荷予定引当明細("
	xSql = xSql & " SESSIONID, 作成日時, 業者CD, 営業所CD, 業者食材CD"
	xSql = xSql & ", 出荷日, 引当数量, TBLﾌﾗｸﾞ"
	xSql = xSql & " )"
	'-----------------------------------------------------------
	'発注締前の数量を取得（H_発注予定F）
	'-----------------------------------------------------------
	xSql = xSql & "	SELECT '" & agstrSessionID & "'"
	xSql = xSql & ", '" & agstrDateTime & "'"
	xSql = xSql & ", " & agvalNyusyukkoDataTbl(0, 0)
	xSql = xSql & ", " & agvalNyusyukkoDataTbl(1, 0)
	xSql = xSql & ", '" & agvalNyusyukkoDataTbl(3, 0) & "'"
	xSql = xSql & ", H_発注予定F.納品日"
	if aglZaikoKanriTani = "0" then
		xSql = xSql & ", ISNULL(SUM(H_発注予定F.発注予定数量),0)"
	else
		xSql = xSql & ", ISNULL(SUM(H_発注予定F.発注予定数量),0) * " & aglngIrisu	
	end if
	xSql = xSql & ", 1"
	xSql = xSql & "	FROM H_発注予定F INNER JOIN M_業者企業食材 ON "
	xSql = xSql & "			(H_発注予定F.仕入先CD=M_業者企業食材.業者CD AND H_発注予定F.企業CD=M_業者企業食材.企業CD AND H_発注予定F.企業食材CD=M_業者企業食材.企業食材CD)"
	xSql = xSql & "	WHERE H_発注予定F.仕入先CD = " & agvalNyusyukkoDataTbl(0, 0)
	xSql = xSql & "	  AND M_業者企業食材.業者食材CD = '" & agvalNyusyukkoDataTbl(3, 0) & "'"
	if cint(aglngEigyosyoCd) <> -1 then
		xSql = xSql & "	  AND H_発注予定F.営業所CD = " & agvalNyusyukkoDataTbl(1, 0)
	end if
	if agvalNyusyukkoDataTbl(2, 0) <> "0" then
		xSql = xSql & " AND H_発注予定F.企業CD = " & agvalNyusyukkoDataTbl(2, 0)
	else
		xSql = xSql & " AND H_発注予定F.企業CD IN (SELECT 企業CD FROM M_食材在庫情報_卸" 		
		xSql = xSql & "								WHERE 業者CD = " & agvalNyusyukkoDataTbl(0, 0)
		xSql = xSql & "								  AND 業者食材CD = '"& agvalNyusyukkoDataTbl(3, 0) & "'"
		xSql = xSql & "								  AND 在庫管理区分1 = 2)"		
	end if
	xSql = xSql & "	 AND H_発注予定F.発注日 = ''"
	xSql = xSql & "	AND H_発注予定F.納品日 >= '" & agstrNyusyukkoFrom & "'" 
	if agstrNyusyukkoTo <> "" then
		xSql = xSql & "	AND H_発注予定F.納品日 <= '" & agstrNyusyukkoTo & "'"
	end if
	xSql = xSql & "	GROUP BY H_発注予定F.納品日"

	xSql = xSql & " UNION ALL "

	'-----------------------------------------------------------
	'発注締前の発注数量を取得（H_発注F）
	'-----------------------------------------------------------
	xSql = xSql & "	SELECT '" & agstrSessionID & "'"
	xSql = xSql & ", '" & agstrDateTime & "'"
	xSql = xSql & ", " & agvalNyusyukkoDataTbl(0, 0)
	xSql = xSql & ", " & agvalNyusyukkoDataTbl(1, 0)
	xSql = xSql & ", '" & agvalNyusyukkoDataTbl(3, 0) & "'"
	xSql = xSql & ", H_発注F.納品日"
	if aglZaikoKanriTani = "0" then
		xSql = xSql & ", ISNULL(SUM(H_発注F.発注数量),0)"
	else
		xSql = xSql & ", ISNULL(SUM(H_発注F.発注数量),0) * " & aglngIrisu
	end if
	xSql = xSql & ", 2"
	xSql = xSql & "	FROM H_発注F INNER JOIN M_業者企業食材 ON "
	xSql = xSql & "			(H_発注F.仕入先CD=M_業者企業食材.業者CD AND H_発注F.企業CD=M_業者企業食材.企業CD AND H_発注F.企業食材CD=M_業者企業食材.企業食材CD)"
	xSql = xSql & "	WHERE H_発注F.仕入先CD = " & agvalNyusyukkoDataTbl(0, 0)
	xSql = xSql & "	  AND M_業者企業食材.業者食材CD = '" & agvalNyusyukkoDataTbl(3, 0) & "'"
	if cint(aglngEigyosyoCd) <> -1 then
		xSql = xSql & "	  AND H_発注F.営業所CD = " & agvalNyusyukkoDataTbl(1, 0)
	end if
	if agvalNyusyukkoDataTbl(2, 0) <> "0" then
		xSql = xSql & " AND H_発注F.企業CD = " & agvalNyusyukkoDataTbl(2, 0)
	else
		xSql = xSql & " AND H_発注F.企業CD IN (SELECT 企業CD FROM M_食材在庫情報_卸" 		
		xSql = xSql & "							WHERE 業者CD = " & agvalNyusyukkoDataTbl(0, 0)
		xSql = xSql & "							  AND 業者食材CD = '"& agvalNyusyukkoDataTbl(3, 0) & "'"
		xSql = xSql & "							  AND 在庫管理区分1 = 2)"		
	end if
	xSql = xSql & "	 AND H_発注F.発注締ﾌﾗｸﾞ = 0" 
	xSql = xSql & "	 AND H_発注F.納品日 >= '" & agstrNyusyukkoFrom & "'" 
	if agstrNyusyukkoTo <> "" then
		xSql = xSql & "	AND H_発注F.納品日 <= '" & agstrNyusyukkoTo & "'"
	end if	
	xSql = xSql & "	GROUP BY H_発注F.納品日"

	xSql = xSql & " UNION ALL "

	'-----------------------------------------------------------
	'発注締済みかつ出荷未確定の数量を取得（S_入出荷予定伝票）
	'-----------------------------------------------------------
	xSql = xSql & "	SELECT '" & agstrSessionID & "'"
	xSql = xSql & ", '" & agstrDateTime & "'"
	xSql = xSql & ", " & agvalNyusyukkoDataTbl(0, 0)
	xSql = xSql & ", " & agvalNyusyukkoDataTbl(1, 0)
	xSql = xSql & ", '" & agvalNyusyukkoDataTbl(3, 0) & "'"
	xSql = xSql & ", S_入出荷予定伝票HF.仕入日"
	if aglZaikoKanriTani = "0" then
		xSql = xSql & ", ISNULL(SUM(S_入出荷予定伝票MF.仕入数量),0) / " & aglngIrisu
	else
		xSql = xSql & ", ISNULL(SUM(S_入出荷予定伝票MF.仕入数量),0)"	
	end if
	xSql = xSql & ", 3"
	xSql = xSql & "	FROM S_入出荷予定伝票HF INNER JOIN S_入出荷予定伝票MF ON "
	xSql = xSql & "			(S_入出荷予定伝票HF.企業CD=S_入出荷予定伝票MF.企業CD AND S_入出荷予定伝票HF.企業伝票番号=S_入出荷予定伝票MF.企業伝票番号)"
	xSql = xSql & "	WHERE S_入出荷予定伝票HF.仕入先CD = " & agvalNyusyukkoDataTbl(0, 0)
	xSql = xSql & "	  AND S_入出荷予定伝票MF.業者食材CD = '" & agvalNyusyukkoDataTbl(3, 0) & "'"
	if cint(aglngEigyosyoCd) <> -1 then
		xSql = xSql & "	  AND S_入出荷予定伝票HF.仕入先営業所CD = " & agvalNyusyukkoDataTbl(1, 0)
	end if
	if agvalNyusyukkoDataTbl(2, 0) <> "0" then
		xSql = xSql & " AND S_入出荷予定伝票MF.企業CD = " & agvalNyusyukkoDataTbl(2, 0)
	else
		xSql = xSql & " AND S_入出荷予定伝票MF.企業CD IN (SELECT 企業CD FROM M_食材在庫情報_卸" 		
		xSql = xSql & "								       WHERE 業者CD = " & agvalNyusyukkoDataTbl(0, 0)
		xSql = xSql & "								         AND 業者食材CD = '"& agvalNyusyukkoDataTbl(3, 0) & "'"
		xSql = xSql & "								         AND 在庫管理区分1 = 2)"		
	end if
	xSql = xSql & "	  AND S_入出荷予定伝票HF.出荷確定ﾌﾗｸﾞ = 0" 
	xSql = xSql & "	AND S_入出荷予定伝票HF.仕入日 >= '" & agstrNyusyukkoFrom & "'" 
	if agstrNyusyukkoTo <> "" then
		xSql = xSql & "	AND S_入出荷予定伝票HF.仕入日 <= '" & agstrNyusyukkoTo & "'"
	end if	
	xSql = xSql & "	GROUP BY S_入出荷予定伝票HF.仕入日"

	afSelectHikiateYoteiSql = xSql
	
End Function
%>

<%
Function afSelectNyusyukkoWorkSql()
'************************************************************************
'*  関数名　　: Function afSelectNyusyukkoWorkSql() 
'*  版数　　　: 001
'*  機能概要　: ワークテーブルのSelect文（WH_卸在庫照会_入出庫明細）
'*  引数　　　: 無し
'*  戻り値　　: SQL文
'*  備考　　　:
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする  by 土井
'*  更新履歴　: 2011/06/15 Rev 11.6.15 CK在庫対応  by 神田
'************************************************************************
Dim xSql	'SQL文

	afSelectNyusyukkoWorkSql = ""

	xSql = ""
	'Select文
	xSql = xSql & " SELECT 業者CD"
	xSql = xSql & ", 営業所CD"
	xSql = xSql & ", 企業CD"
	xSql = xSql & ", 業者食材CD"
	xSql = xSql & ", 入出庫年月"
	xSql = xSql & ", 賞味期限"
	xSql = xSql & ", ﾛｯﾄ番号"
	xSql = xSql & ", ﾃﾞｰﾀ種別"
	xSql = xSql & ", ﾃﾞｰﾀ区分"
	xSql = xSql & ", 数量"
	xSql = xSql & ", 理論在庫数"
	xSql = xSql & ", 入庫数"
	xSql = xSql & ", 入庫予定数" 
	xSql = xSql & ", 出庫確定数" 
	xSql = xSql & ", 出庫予定数" 
	xSql = xSql & ", 出荷可能期限"
	xSql = xSql & ", 入庫未確定数"
	xSql = xSql & " FROM WH_卸在庫照会_入出庫明細"
	xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & agstrDateTime & "'"
	if agintHyojiTani = "0" then
		xSql = xSql & " GROUP BY 業者CD, 営業所CD, 企業CD, 業者食材CD, 入出庫年月, 賞味期限, ﾛｯﾄ番号, ﾃﾞｰﾀ種別, ﾃﾞｰﾀ区分"
		xSql = xSql & "			, 数量, 理論在庫数, 入庫数, 入庫予定数, 出庫確定数, 出庫予定数, 出荷可能期限"
		xSql = xSql & "         , 入庫未確定数"
		xSql = xSql & " HAVING NOT (ﾃﾞｰﾀ種別 = 'C' AND 数量 = 0)"
	end if
	xSql = xSql & " ORDER BY 入出庫年月, 賞味期限, ﾃﾞｰﾀ種別, ﾃﾞｰﾀ区分"

	afSelectNyusyukkoWorkSql = xSql

End Function
%>

<%
Function afSelectHikiateYoteiWorkSql()
'************************************************************************
'*  関数名　　: Function afSelectHikiateYoteiWorkSql() 
'*  版数　　　: 001
'*  機能概要　: ワークテーブルのSelect文（WH_卸在庫照会_出荷引当予定明細）
'*  引数　　　: 無し
'*  戻り値　　: SQL文
'*  備考　　　:
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする  by 土井
'************************************************************************
Dim xSql	'SQL文

	xSql = ""
	xSql = xSql & " SELECT 出荷日, SUM(引当数量)"
	xSql = xSql & " FROM WH_卸在庫照会_出荷予定引当明細"
	xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & agstrDateTime & "'"
	xSql = xSql & "   AND 業者CD = " & aglngSiiresakiCd
	if cint(aglngEigyosyoCd) <> -1 then
		xSql = xSql & "   AND 営業所CD = " & aglngEigyosyoCd
	end if
	xSql = xSql & "   AND 業者食材CD = '" & agstrSyokuzaiCd & "'"	
	xSql = xSql & " GROUP BY 出荷日"
	xSql = xSql & " ORDER BY 出荷日"

	afSelectHikiateYoteiWorkSql = xSql

End Function
%>

<%
Function afInsertSyukkaHikiateWorkSql()
'************************************************************************
'*  関数名　　: Function afInsertSyukkaHikiateWorkSql() 
'*  版数　　　: 001
'*  機能概要　: ワークテーブルへのInsert文（WH_卸在庫照会_出荷引当明細）
'*  引数　　　: 無し
'*  戻り値　　: SQL文
'*  備考　　　:
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする  by 土井
'************************************************************************
Dim xSql	'SQL文

	afInsertSyukkaHikiateWorkSql = ""
	
	xSql = ""
	'Insert句
	xSql = xSql & " INSERT INTO WH_卸在庫照会_出荷引当明細"
	xSql = xSql & " (SESSIONID, 作成日時, 業者CD, 営業所CD, 業者食材CD"
	xSql = xSql & ", 企業CD, 企業名称, 店舗CD, 店舗名称, 出庫日"
	xSql = xSql & ", 出庫ﾌﾗｸﾞ, 出庫確定数, 出庫予定数)"

	'**出庫確定数を抽出
	xSql = xSql & " (" & afSyukkoSuryoSql & ")"
	xSql = xSql & " UNION ALL "
	xSql = xSql & " (" & afSyukkazumiSql & ")"
	
	'**出庫予定数を抽出
	xSql = xSql & " UNION ALL "
	xSql = xSql & " (" & afSyukkoYoteiSuryoSql & ")"
	xSql = xSql & " UNION ALL "
	xSql = xSql & " (" & afSyukkaYoteiSql & ")"

	afInsertSyukkaHikiateWorkSql = xSql
	
End Function
%>

<%
Function afSyukkoSuryoSql()
'************************************************************************
'*  関数名　　: Function afSyukkoSuryoSql() 
'*  版数　　　: 001
'*  機能概要　: 出庫確定数量取得SQL（引当数量除く）
'*  引数　　　: 無し
'*  戻り値　　: SQL文
'*  備考　　　:
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする  by 土井
'************************************************************************
Dim xSql

	afSyukkoSuryoSql = ""
	'Select句
	xSql = xSql & " SELECT '" & agstrSessionID & "'"
	xSql = xSql & ", '" & agstrDateTime & "'"
	xSql = xSql & ", " & aglngSiiresakiCd
	xSql = xSql & ", " & aglngEigyosyoCd
	xSql = xSql & ", '" & agstrSyokuzaiCd & "'"
	xSql = xSql & ", G_卸在庫入出庫F.企業CD"
	xSql = xSql & ", M_企業.企業略称"
	xSql = xSql & ", 0"
	xSql = xSql & ", '－'"
	xSql = xSql & ", G_卸在庫入出庫F.年月日"
	xSql = xSql & ", 1"
	xSql = xSql & ", SUM(G_卸在庫入出庫F.数量)*(-1)"
	xSql = xSql & ", 0"
	'From句
	xSql = xSql & " FROM G_卸在庫入出庫F"
	xSql = xSql & " INNER JOIN M_企業 ON (G_卸在庫入出庫F.企業CD=M_企業.企業CD)"
	'Where句
	xSql = xSql & " WHERE G_卸在庫入出庫F.仕入先CD = " & aglngSiiresakiCd
	xSql = xSql & "   AND G_卸在庫入出庫F.業者食材CD = '" & agstrSyokuzaiCd & "'"
	if cint(aglngEigyosyoCd) <> -1 then
		xSql = xSql & "   AND G_卸在庫入出庫F.営業所CD = " & aglngEigyosyoCd
	end if
	xSql = xSql & "	  AND G_卸在庫入出庫F.年月日 >= '" & agstrSyukkabiFrom & "'"
	xSql = xSql & "	  AND G_卸在庫入出庫F.年月日 <= '" & agstrSyukkabiTo & "'"
	xSql = xSql & "	  AND G_卸在庫入出庫F.年月日 <= '" & left(cfSetDatetime(),10) & "'"
	
	if aglngKigyoCd <> "0" then	
		'引継ぎ企業ｺｰﾄﾞ=0 の場合、企業コードでの絞り込みなし
		xSql = xSql & "   AND G_卸在庫入出庫F.企業CD = " & aglngKigyoCd	
	end if
	if not (agstrNyusyukkobi = "－" or agstrNyusyukkobi = "") then
		'年月日での絞り込み
		xSql = xSql & "   AND G_卸在庫入出庫F.年月日 = '" & agstrNyusyukkobi & "'"				
	end if
	if not (agstrSyomikigen = "－" or agstrSyomikigen = "") then
		'賞味期限での絞り込み
		xSql = xSql & "   AND G_卸在庫入出庫F.賞味期限 = '" & agstrSyomikigen & "'"				
	end if
	if not (agstrLotNo = "－" or agstrLotNo = "") then
		'ロット番号での絞り込み
		xSql = xSql & "   AND G_卸在庫入出庫F.ロット番号 = '" & agstrLotNo & "'"				
	end if
	'※引当および帳残での出庫は加味しない※
	xSql = xSql & "   AND G_卸在庫入出庫F.ﾃﾞｰﾀ種別 = 'S'"
	xSql = xSql & "   AND G_卸在庫入出庫F.ﾃﾞｰﾀ区分 IN (2,3,9)"
	'引当ﾌｧｲﾙに存在しない出庫確定数
'	xSql = xSql & "   AND NOT EXISTS"
'	xSql = xSql & "			(SELECT * FROM G_卸在庫引当F"
'	xSql = xSql & "			INNER JOIN S_売上伝票HF ON"
'	xSql = xSql & "				(G_卸在庫引当F.企業CD=S_売上伝票HF.企業CD AND G_卸在庫引当F.企業伝票番号=S_売上伝票HF.企業伝票番号 AND G_卸在庫引当F.仕入先CD=S_売上伝票HF.仕入先CD)"	 	
'	xSql = xSql & "			WHERE G_卸在庫引当F.仕入先CD = G_卸在庫入出庫F.仕入先CD"
'	xSql = xSql & "			  AND G_卸在庫引当F.業者食材CD = G_卸在庫入出庫F.業者食材CD"
'	if cint(aglngEigyosyoCd) <> -1 then
'		xSql = xSql & "			  AND G_卸在庫引当F.営業所CD = G_卸在庫入出庫F.営業所CD"
'	end if
'	xSql = xSql & "			  AND G_卸在庫引当F.企業CD = G_卸在庫入出庫F.企業CD"
'	xSql = xSql & "		      AND G_卸在庫引当F.ロット番号 = G_卸在庫入出庫F.ロット番号"				
'	xSql = xSql & "		      AND G_卸在庫引当F.年月日 = G_卸在庫入出庫F.年月日"				
'	xSql = xSql & "		      AND G_卸在庫引当F.賞味期限 = G_卸在庫入出庫F.賞味期限"				
'	xSql = xSql & "			  AND S_売上伝票HF.出荷日 >= '" & agstrSyukkabiFrom & "' AND S_売上伝票HF.出荷日 <= '" & agstrSyukkabiTo & "')"
	'GROUP BY句
	xSql = xSql & " GROUP BY G_卸在庫入出庫F.企業CD, M_企業.企業略称, G_卸在庫入出庫F.年月日"

	afSyukkoSuryoSql = xSql
	
End Function
%>

<%
Function afSyukkoYoteiSuryoSql()
'************************************************************************
'*  関数名　　: Function afSyukkoYoteiSuryoSql() 
'*  版数　　　: 001
'*  機能概要　: 出庫予定数量取得SQL（引当済み数量除く）
'*  引数　　　: 無し
'*  戻り値　　: SQL文
'*  備考　　　:
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする  by 土井
'************************************************************************
Dim xSql

	afSyukkoYoteiSuryoSql = ""
	'Select句
	xSql = xSql & " SELECT '" & agstrSessionID & "'"
	xSql = xSql & ", '" & agstrDateTime & "'"
	xSql = xSql & ", " & aglngSiiresakiCd
	xSql = xSql & ", " & aglngEigyosyoCd
	xSql = xSql & ", '" & agstrSyokuzaiCd & "'"
	xSql = xSql & ", G_卸在庫入出庫F.企業CD"
	xSql = xSql & ", M_企業.企業略称"
	xSql = xSql & ", 0"
	xSql = xSql & ", '－'"
	xSql = xSql & ", G_卸在庫入出庫F.年月日"
	xSql = xSql & ", 2"
	xSql = xSql & ", 0"
	xSql = xSql & ", SUM(G_卸在庫入出庫F.数量)*(-1)"
	'From句
	xSql = xSql & " FROM G_卸在庫入出庫F"
	xSql = xSql & " INNER JOIN M_企業 ON (G_卸在庫入出庫F.企業CD=M_企業.企業CD)"
	'Where句
	xSql = xSql & " WHERE G_卸在庫入出庫F.仕入先CD = " & aglngSiiresakiCd
	xSql = xSql & "   AND G_卸在庫入出庫F.業者食材CD = '" & agstrSyokuzaiCd & "'"
	if cint(aglngEigyosyoCd) <> -1 then
		xSql = xSql & "   AND G_卸在庫入出庫F.営業所CD = " & aglngEigyosyoCd
	end if
	xSql = xSql & "	  AND 年月日 >= '" & agstrSyukkabiFrom & "'"
	xSql = xSql & "	  AND 年月日 <= '" & agstrSyukkabiTo & "'"
	xSql = xSql & "	  AND 年月日 > '" & left(cfSetDatetime(),10) & "'"

	if aglngKigyoCd <> "0" then	
		'引継ぎ企業ｺｰﾄﾞ=0 の場合、企業コードでの絞り込みなし
		xSql = xSql & "   AND G_卸在庫入出庫F.企業CD = " & aglngKigyoCd	
	end if
	if not (agstrNyusyukkobi = "－" or agstrNyusyukkobi = "")  then
		'年月日での絞り込み
		xSql = xSql & "   AND G_卸在庫入出庫F.年月日 = '" & agstrNyusyukkobi & "'"				
	end if
	if not (agstrSyomikigen = "－" or agstrSyomikigen = "") then
		'賞味期限での絞り込み
		xSql = xSql & "   AND G_卸在庫入出庫F.賞味期限 = '" & agstrSyomikigen & "'"				
	end if
	if not (agstrLotNo = "－" or agstrLotNo = "")  then
		'ロット番号での絞り込み
		xSql = xSql & "   AND G_卸在庫入出庫F.ロット番号 = '" & agstrLotNo & "'"				
	end if
	'※引当および帳残での出庫は加味しない※
	xSql = xSql & "   AND G_卸在庫入出庫F.ﾃﾞｰﾀ種別 = 'S'"
	xSql = xSql & "   AND G_卸在庫入出庫F.ﾃﾞｰﾀ区分 IN (2,3,9)"
'	'引当ﾌｧｲﾙに存在しない出庫予定数
'	xSql = xSql & "   AND NOT EXISTS"
'	xSql = xSql & "			(SELECT * FROM G_卸在庫引当F"
'	xSql = xSql & "			INNER JOIN S_売上伝票HF ON"
'	xSql = xSql & "				(G_卸在庫引当F.企業CD=S_売上伝票HF.企業CD AND G_卸在庫引当F.企業伝票番号=S_売上伝票HF.企業伝票番号 AND G_卸在庫引当F.仕入先CD=S_売上伝票HF.仕入先CD)"	 	
'	xSql = xSql & "			WHERE G_卸在庫引当F.仕入先CD = G_卸在庫入出庫F.仕入先CD"
'	xSql = xSql & "			  AND G_卸在庫引当F.業者食材CD = G_卸在庫入出庫F.業者食材CD"
'	if cint(aglngEigyosyoCd) <> -1 then
'		xSql = xSql & "			  AND G_卸在庫引当F.営業所CD = G_卸在庫入出庫F.営業所CD"
'	end if
'	xSql = xSql & "			  AND G_卸在庫引当F.企業CD = G_卸在庫入出庫F.企業CD"
'	xSql = xSql & "		      AND G_卸在庫引当F.ロット番号 = G_卸在庫入出庫F.ロット番号"				
'	xSql = xSql & "		      AND G_卸在庫引当F.年月日 = G_卸在庫入出庫F.年月日"				
'	xSql = xSql & "		      AND G_卸在庫引当F.年月日 = G_卸在庫入出庫F.年月日"				
'	xSql = xSql & "			  AND S_売上伝票HF.出荷日 >= '" & agstrSyukkabiFrom & "' AND S_売上伝票HF.出荷日 <= '" & agstrSyukkabiTo & "')"
	'GROUP BY句
	xSql = xSql & " GROUP BY G_卸在庫入出庫F.企業CD, M_企業.企業略称, G_卸在庫入出庫F.年月日"

	afSyukkoYoteiSuryoSql = xSql
	
End Function
%>

<%
Function afSyukkazumiSql()
'************************************************************************
'*  関数名　　: Function afSyukkazumiSql() 
'*  版数　　　: 001
'*  機能概要　: 出荷確定済み数量取得SQL
'*  引数　　　: 無し
'*  戻り値　　: SQL文
'*  備考　　　:
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする  by 土井
'************************************************************************
Dim xSql

	afSyukkazumiSql = ""
	'Select句
	xSql = xSql & " SELECT '" & agstrSessionID & "'"
	xSql = xSql & ", '" & agstrDateTime & "'"
	xSql = xSql & ", " & aglngSiiresakiCd
	xSql = xSql & ", " & aglngEigyosyoCd
	xSql = xSql & ", '" & agstrSyokuzaiCd & "'"
	xSql = xSql & ", G_卸在庫引当F.企業CD"
	xSql = xSql & ", M_企業.企業略称"
	xSql = xSql & ", G_卸在庫引当F.店舗CD"
	xSql = xSql & ", M_店舗.店舗名称"
	xSql = xSql & ", S_売上伝票HF.出荷日"
	xSql = xSql & ", 1"
	xSql = xSql & ", SUM(G_卸在庫引当F.引当数量)"
	xSql = xSql & ", 0"
	'From句
	xSql = xSql & " FROM G_卸在庫引当F"
	xSql = xSql & " INNER JOIN M_企業 ON (G_卸在庫引当F.企業CD=M_企業.企業CD)"
	xSql = xSql & " INNER JOIN M_店舗 ON (G_卸在庫引当F.企業CD=M_店舗.企業CD AND G_卸在庫引当F.店舗CD=M_店舗.店舗CD)"
	xSql = xSql & " INNER JOIN S_売上伝票HF ON"
	xSql = xSql & "			(G_卸在庫引当F.企業CD=S_売上伝票HF.企業CD AND G_卸在庫引当F.企業伝票番号=S_売上伝票HF.企業伝票番号 AND G_卸在庫引当F.仕入先CD=S_売上伝票HF.仕入先CD)"	 	
	'Where句
	xSql = xSql & " WHERE G_卸在庫引当F.仕入先CD = " & aglngSiiresakiCd
	xSql = xSql & "   AND G_卸在庫引当F.業者食材CD = '" & agstrSyokuzaiCd & "'"
	if cint(aglngEigyosyoCd) <> -1 then
		xSql = xSql & "   AND G_卸在庫引当F.営業所CD = " & aglngEigyosyoCd
	end if
	xSql = xSql & "   AND S_売上伝票HF.出荷日 >= '" & agstrSyukkabiFrom & "'"
	xSql = xSql & "   AND S_売上伝票HF.出荷日 <= '" & agstrSyukkabiTo & "'"

	if aglngKigyoCd <> "0" then	
		'引継ぎ企業ｺｰﾄﾞ=0 の場合、企業コードでの絞り込みなし
		xSql = xSql & "   AND G_卸在庫引当F.企業CD = " & aglngKigyoCd	
	end if
	if not (agstrNyusyukkobi = "－" or agstrNyusyukkobi = "") then
		'年月日での絞り込み
		xSql = xSql & "   AND G_卸在庫引当F.年月日 = '" & agstrNyusyukkobi & "'"				
	end if
	if not (agstrSyomikigen = "－" or agstrSyomikigen = "")  then
		'賞味期限での絞り込み
		xSql = xSql & "   AND G_卸在庫引当F.賞味期限 = '" & agstrSyomikigen & "'"				
	end if
	if not (agstrLotNo = "－" or agstrLotNo = "") then
		'ロット番号での絞り込み
		xSql = xSql & "   AND G_卸在庫引当F.ロット番号 = '" & agstrLotNo & "'"				
	end if
	'GROUP BY句
	xSql = xSql & " GROUP BY G_卸在庫引当F.企業CD, M_企業.企業略称, G_卸在庫引当F.店舗CD, M_店舗.店舗名称, S_売上伝票HF.出荷日"
	
	afSyukkazumiSql = xSql
	
End Function
%>

<%
Function afSyukkaYoteiSql()
'************************************************************************
'*  関数名　　: Function afSyukkaYoteiSql() 
'*  版数　　　: 001
'*  機能概要　: 出荷予定数量取得SQL
'*  引数　　　: 無し
'*  戻り値　　: SQL文
'*  備考　　　:
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする  by 土井
'*      　　　: Rev 14.10.30  食材単位管理の場合に管理対象外企業のデータも加味されていたバグ対応  by 土井
'************************************************************************
Dim xSql

	afSyukkaYoteiSql = ""
	'Select句
	xSql = xSql & " SELECT '" & agstrSessionID & "'"
	xSql = xSql & ", '" & agstrDateTime & "'"
	xSql = xSql & ", " & aglngSiiresakiCd
	xSql = xSql & ", " & aglngEigyosyoCd
	xSql = xSql & ", '" & agstrSyokuzaiCd & "'"
	xSql = xSql & ", H_発注F.企業CD"
	xSql = xSql & ", M_企業.企業略称"
	xSql = xSql & ", H_発注F.店舗CD"
	xSql = xSql & ", M_店舗.店舗名称"
	xSql = xSql & ", H_発注F.納品日"
	xSql = xSql & ", 2"
	xSql = xSql & ", 0"
	if aglngZaikoTani = "0" then
		xSql = xSql & ", ISNULL(SUM(H_発注F.発注数量),0)"
	else
		xSql = xSql & ", ISNULL(SUM(H_発注F.発注数量),0) * " & aglngIrisu
	end if
	'From句
	xSql = xSql & "	FROM H_発注F"
	xSql = xSql & " INNER JOIN M_企業 ON (H_発注F.企業CD=M_企業.企業CD)"
	xSql = xSql & " INNER JOIN M_店舗 ON (H_発注F.企業CD=M_店舗.企業CD AND H_発注F.店舗CD=M_店舗.店舗CD)"
	xSql = xSql & "	INNER JOIN M_業者企業食材 ON "
	xSql = xSql & "		(H_発注F.仕入先CD=M_業者企業食材.業者CD AND H_発注F.企業CD=M_業者企業食材.企業CD AND H_発注F.企業食材CD=M_業者企業食材.企業食材CD)"
	'Where句
	xSql = xSql & "	WHERE H_発注F.仕入先CD = " & aglngSiiresakiCd
	xSql = xSql & "	  AND M_業者企業食材.業者食材CD = '" & agstrSyokuzaiCd & "'"
	if cint(aglngEigyosyoCd) <> -1 then
		xSql = xSql & "	  AND H_発注F.営業所CD = " & aglngEigyosyoCd
	end if
	if aglngKigyoCd <> "0" then	
		xSql = xSql & "	AND H_発注F.企業CD = " & aglngKigyoCd
	else
		xSql = xSql & " AND H_発注F.企業CD IN (SELECT 企業CD FROM M_食材在庫情報_卸" 		
		xSql = xSql & "						    WHERE 業者CD = " & aglngSiiresakiCd
		xSql = xSql & "						  	  AND 業者食材CD = '"& agstrSyokuzaiCd & "'"
		xSql = xSql & "							  AND 在庫管理区分1 = 2)"		
	end if
	xSql = xSql & "   AND H_発注F.納品日 >= '" & agstrSyukkabiFrom & "' AND H_発注F.納品日 <= '" & agstrSyukkabiTo & "'"
	xSql = xSql & "	  AND H_発注F.発注締ﾌﾗｸﾞ = 0" 
	'GROUP BY句
	xSql = xSql & " GROUP BY H_発注F.企業CD, M_企業.企業略称, H_発注F.店舗CD, M_店舗.店舗名称, H_発注F.納品日"
	
	xSql = xSql & " UNION ALL "

	'発注締済みかつ出荷未確定の数量を取得
	xSql = xSql & " SELECT '" & agstrSessionID & "'"
	xSql = xSql & ", '" & agstrDateTime & "'"
	xSql = xSql & ", " & aglngSiiresakiCd
	xSql = xSql & ", " & aglngEigyosyoCd
	xSql = xSql & ", '" & agstrSyokuzaiCd & "'"
	xSql = xSql & ", S_入出荷予定伝票HF.企業CD"
	xSql = xSql & ", M_企業.企業略称"
	xSql = xSql & ", S_入出荷予定伝票HF.店舗CD"
	xSql = xSql & ", M_店舗.店舗名称"
	xSql = xSql & ", S_入出荷予定伝票HF.仕入日"
	xSql = xSql & ", 3"
	xSql = xSql & ", 0"
	if aglngZaikoTani = "0" then
		xSql = xSql & ", ISNULL(SUM(S_入出荷予定伝票MF.仕入数量),0) / " & aglngIrisu
	else
		xSql = xSql & ", ISNULL(SUM(S_入出荷予定伝票MF.仕入数量),0)"
	end if
	'From句
	xSql = xSql & "	FROM S_入出荷予定伝票HF"
	xSql = xSql & " INNER JOIN S_入出荷予定伝票MF ON "
	xSql = xSql & "			(S_入出荷予定伝票HF.企業CD=S_入出荷予定伝票MF.企業CD AND S_入出荷予定伝票HF.企業伝票番号=S_入出荷予定伝票MF.企業伝票番号)"
	xSql = xSql & " INNER JOIN M_企業 ON (S_入出荷予定伝票HF.企業CD=M_企業.企業CD)"
	xSql = xSql & " INNER JOIN M_店舗 ON (S_入出荷予定伝票HF.企業CD=M_店舗.企業CD AND S_入出荷予定伝票HF.店舗CD=M_店舗.店舗CD)"
	'Where句
	xSql = xSql & "	WHERE S_入出荷予定伝票HF.仕入先CD = " & aglngSiiresakiCd
	xSql = xSql & "	  AND S_入出荷予定伝票MF.業者食材CD = '" & agstrSyokuzaiCd & "'"
	if cint(aglngEigyosyoCd) <> -1 then
		xSql = xSql & "	  AND S_入出荷予定伝票HF.仕入先営業所CD = " & aglngEigyosyoCd
	end if
	if aglngKigyoCd <> "0" then	
		xSql = xSql & "   AND S_入出荷予定伝票MF.企業CD = " & aglngKigyoCd
	else
		xSql = xSql & "   AND S_入出荷予定伝票MF.企業CD IN (SELECT 企業CD FROM M_食材在庫情報_卸" 		
		xSql = xSql & "								         WHERE 業者CD = " & aglngSiiresakiCd
		xSql = xSql & "									       AND 業者食材CD = '"& agstrSyokuzaiCd & "'"
		xSql = xSql & "									       AND 在庫管理区分1 = 2)"		
	end if
	xSql = xSql & "	  AND S_入出荷予定伝票HF.出荷確定ﾌﾗｸﾞ = 0" 
	xSql = xSql & "   AND S_入出荷予定伝票HF.仕入日 >= '" & agstrSyukkabiFrom & "' AND S_入出荷予定伝票HF.仕入日 <= '" & agstrSyukkabiTo & "'"
	xSql = xSql & " GROUP BY S_入出荷予定伝票HF.企業CD, M_企業.企業略称, S_入出荷予定伝票HF.店舗CD, M_店舗.店舗名称, S_入出荷予定伝票HF.仕入日"

	xSql = xSql & " UNION ALL "

	''発注予定数量取得
	'Select句
	xSql = xSql & " SELECT '" & agstrSessionID & "'"
	xSql = xSql & ", '" & agstrDateTime & "'"
	xSql = xSql & ", " & aglngSiiresakiCd
	xSql = xSql & ", " & aglngEigyosyoCd
	xSql = xSql & ", '" & agstrSyokuzaiCd & "'"
	xSql = xSql & ", H_発注予定F.企業CD"
	xSql = xSql & ", M_企業.企業略称"
	xSql = xSql & ", H_発注予定F.店舗CD"
	xSql = xSql & ", M_店舗.店舗名称"
	xSql = xSql & ", H_発注予定F.納品日"
	xSql = xSql & ", 4"
	xSql = xSql & ", 0"
	if aglngZaikoTani = "0" then
		xSql = xSql & ", ISNULL(SUM(H_発注予定F.発注予定数量),0)"
	else
		xSql = xSql & ", ISNULL(SUM(H_発注予定F.発注予定数量),0) * " & aglngIrisu
	end if
	'From句
	xSql = xSql & "	FROM H_発注予定F"
	xSql = xSql & " INNER JOIN M_企業 ON (H_発注予定F.企業CD=M_企業.企業CD)"
	xSql = xSql & " INNER JOIN M_店舗 ON (H_発注予定F.企業CD=M_店舗.企業CD AND H_発注予定F.店舗CD=M_店舗.店舗CD)"
	xSql = xSql & "	INNER JOIN M_業者企業食材 ON "
	xSql = xSql & "		(H_発注予定F.仕入先CD=M_業者企業食材.業者CD AND H_発注予定F.企業CD=M_業者企業食材.企業CD AND H_発注予定F.企業食材CD=M_業者企業食材.企業食材CD)"
	'Where句
	xSql = xSql & "	WHERE H_発注予定F.仕入先CD = " & aglngSiiresakiCd
	xSql = xSql & "	  AND M_業者企業食材.業者食材CD = '" & agstrSyokuzaiCd & "'"
	if cint(aglngEigyosyoCd) <> -1 then
		xSql = xSql & "	  AND H_発注予定F.営業所CD = " & aglngEigyosyoCd
	end if
	if aglngKigyoCd <> "0" then	
		xSql = xSql & "	AND H_発注予定F.企業CD = " & aglngKigyoCd
	else
		xSql = xSql & " AND H_発注予定F.企業CD IN (SELECT 企業CD FROM M_食材在庫情報_卸" 		
		xSql = xSql & "							    WHERE 業者CD = " & aglngSiiresakiCd
		xSql = xSql & "							      AND 業者食材CD = '"& agstrSyokuzaiCd & "'"
		xSql = xSql & "							      AND 在庫管理区分1 = 2)"		
	end if
	xSql = xSql & "   AND H_発注予定F.納品日 >= '" & agstrSyukkabiFrom & "' AND H_発注予定F.納品日 <= '" & agstrSyukkabiTo & "'"
	xSql = xSql & "	  AND H_発注予定F.発注日 = ''" 
	'GROUP BY句
	xSql = xSql & " GROUP BY H_発注予定F.企業CD, M_企業.企業略称, H_発注予定F.店舗CD, M_店舗.店舗名称, H_発注予定F.納品日"

	afSyukkaYoteiSql = xSql
	
End Function
%>

<%
Function afSelectSyukkaHikiateWorkSql()
'************************************************************************
'*  関数名　　: Function afSelectSyukkaHikiateWorkSql() 
'*  版数　　　: 001
'*  機能概要　: ワークテーブルのSelect文（WH_卸在庫照会_出荷引当明細）
'*  引数　　　: 無し
'*  戻り値　　: SQL文
'*  備考　　　:
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする  by 土井
'************************************************************************
Dim xSql	'SQL文

	afSelectSyukkaHikiateWorkSql = ""

	xSql = ""
	'Select文
	xSql = xSql & " SELECT 企業CD"
	xSql = xSql & ", 企業名称"
	xSql = xSql & ", 店舗CD"
	xSql = xSql & ", 店舗名称"
	xSql = xSql & ", 出庫日"
	xSql = xSql & ", SUM(出庫確定数)" 
	xSql = xSql & ", SUM(出庫予定数)" 
	xSql = xSql & " FROM WH_卸在庫照会_出荷引当明細"
	xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & agstrDateTime & "'"
	xSql = xSql & " GROUP BY 企業CD, 企業名称, 店舗CD, 店舗名称, 出庫日"
	xSql = xSql & " ORDER BY 企業CD, 店舗CD, 出庫日"

	afSelectSyukkaHikiateWorkSql = xSql

End Function
%>

<%
Function afDeleteWorkSql(pTblName)
'************************************************************************
'*  関数名　　: Function afDeleteWorkSql() 
'*  版数　　　: 001
'*  機能概要　: ワークテーブルのDelete文
'*  引数　　　: pTblName : 削除対象テーブル名
'*  戻り値　　: SQL文
'*  備考　　　:
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする  by 土井
'************************************************************************
Dim xSql	'SQL文

	afDeleteWorkSql = ""
	
	'Delete文
	xSql = ""
	xSql = xSql & " DELETE FROM " & pTblName
	xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & " AND 作成日時 = '" & agstrDateTime & "'"

	afDeleteWorkSql = xSql

End Function
%>

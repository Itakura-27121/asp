
<!-- Revision 23.2.15 vbscript -->
<%
'************************************************************************
'*  モジュール名　: vbScript汎用関数(ポータル専用)
'*  版数　　　　　: 001
'*  機能概要　　　: 
'*  備考　　　　　: 
'*  更新履歴　　　: Revision 9.9.16 2009/09/16 新規作成 by 鈴木
'*  更新履歴　　　: Revision 12.10.24 cfGetSqlInlineTable_RelationalClient()の店舗時の取引先を修正 by 神田
'*  更新履歴　　　: Revision 13.11.29 cfGetSqlInlineTable_RelationalClient()の店舗時の取引先を修正 by 土井
'*                : Rev 23.2.15  V2A9-458 請求システムID発行・紐付け機能の開発（s-1203） by 吉村
'************************************************************************

Function cfPortalSessionChk()
'************************************************************************
'*  関数名　　: function cfPortalSessionChk()
'*  版数　　　: 001
'*  機能概要　: セッションチェック(ポータル専用)
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2009/09/16 Ver 001 版数を001とする  by 鈴木
'************************************************************************
Dim cpstrChk
	
	cpstrChk = Session("ComType")
	
	If (cpstrChk = "") Then
		Response.Redirect ("../food/common/errorselect.asp?errorCd=0")
		cfPortalSessionChk = False
	Else
		cfPortalSessionChk = True
	End If
	
End Function


Function cfGetSqlInlineTable_RelationalClient(vstrKigyoKbn, vstrKigyoCd, vstrTenpoCd, vintGetPgKbn, vintGetKigyoKbn)
'************************************************************************
'*  関数名　　: function cfGetSqlInlineTable_RelationalClient()
'*  版数　　　: 001
'*  機能概要　: 関連取引先一覧のテーブル作成用SQL文字列を返却する
'*  引数　　　: vstrKigyoKbn    : 企業区分
'*      　　　: vstrKigyoCd     : 企業CD
'*      　　　: vstrTenpoCd     : 店舗CD
'*      　　　: vintGetPgKbn    : プログラム区分
'*      　　　:                 :    0 全て       (ex.メールアドレス) ※自社含む
'*      　　　:                 :    1 関連取引先 (ex.掲示板)
'*      　　　:                 :    2 自企業関連 (ex.社内情報交換) ※自社含まない
'*  引数　　　: vintGetKigyoKbn : 取得データの企業区分
'*      　　　:                 :    0 全て
'*      　　　:                 :    2 仕入先
'*      　　　:                 :    3 企業
'*      　　　:                 :    6 メーカー
'*  戻り値　　: SQL文(対象データがない場合、空文字)
'*        　　:     項目名:企業区分、企業CD、企業名称、店舗CD、店舗名称
'*  備考　　　: 
'*  更新履歴　: 2009/10/01 Ver 001 版数を001とする  by 鈴木
'*            : Rev 23.2.15  V2A9-458 請求システムID発行・紐付け機能の開発（s-1203） by 吉村
'************************************************************************
	Dim xSql
	Dim xSqlKigyo
	Dim xSqlShiire
	Dim xSqlMaker
	Dim xSqlSeikyu
	
	'初期化
	xSql       = ""
	xSqlKigyo  = ""
	xSqlShiire = ""
	xSqlMaker  = ""
	xSqlSeikyu = ""
	
	'◆ 関連取引先取得 ◆
	If (vintGetPgKbn = 0) Or (vintGetPgKbn = 1) Then
		Select Case CInt(vstrKigyoKbn)
			Case CInt(CON_SIIRE)	'☆ 仕入先の場合
				'○ メーカー
				xSqlMaker = xSqlMaker & "SELECT 6                  AS 企業区分"
				xSqlMaker = xSqlMaker & "     , M_ﾒｰｶｰ.ASPITﾒｰｶｰCD AS 企業CD"
				xSqlMaker = xSqlMaker & "     , 0                  AS 店舗CD"
				xSqlMaker = xSqlMaker & "     , M_ﾒｰｶｰ.ﾒｰｶｰ名称    AS 企業名称"
				xSqlMaker = xSqlMaker & "     , ''                 AS 店舗名称"
				xSqlMaker = xSqlMaker & "  FROM M_ﾒｰｶｰ仕入先"
				xSqlMaker = xSqlMaker & " INNER JOIN"
				xSqlMaker = xSqlMaker & "       M_ﾒｰｶｰ"
				xSqlMaker = xSqlMaker & "    ON M_ﾒｰｶｰ仕入先.ASPITﾒｰｶｰCD = M_ﾒｰｶｰ.ASPITﾒｰｶｰCD"
				xSqlMaker = xSqlMaker & " WHERE M_ﾒｰｶｰ仕入先.関連仕入先CD = " & vstrKigyoCd
				'○ 企業
				If vstrTenpoCd = "0" Then
					'営業所指定無しの場合
					xSqlKigyo = xSqlKigyo & "SELECT 3               AS 企業区分"
					xSqlKigyo = xSqlKigyo & "     , M_企業.企業CD   AS 企業CD"
					xSqlKigyo = xSqlKigyo & "     , M_店舗.店舗CD   AS 店舗CD"
					xSqlKigyo = xSqlKigyo & "     , M_企業.企業略称 AS 企業名称"
					xSqlKigyo = xSqlKigyo & "     , M_店舗.店舗名称 AS 店舗名称"
					xSqlKigyo = xSqlKigyo & "  FROM M_企業選択"
					xSqlKigyo = xSqlKigyo & " INNER JOIN"
					xSqlKigyo = xSqlKigyo & "       M_企業仕入先"
					xSqlKigyo = xSqlKigyo & "    ON M_企業選択.企業CD   = M_企業仕入先.企業CD"
					xSqlKigyo = xSqlKigyo & "   AND M_企業選択.仕入先CD = M_企業仕入先.仕入先CD"
					xSqlKigyo = xSqlKigyo & " INNER JOIN"
					xSqlKigyo = xSqlKigyo & "       M_企業"
					xSqlKigyo = xSqlKigyo & "    ON M_企業仕入先.企業CD = M_企業.企業CD"
					xSqlKigyo = xSqlKigyo & " INNER JOIN"
					xSqlKigyo = xSqlKigyo & "       M_店舗"
					xSqlKigyo = xSqlKigyo & "    ON M_企業.企業CD = M_店舗.企業CD"
					xSqlKigyo = xSqlKigyo & " WHERE M_企業選択.仕入先CD = " & vstrKigyoCd
					xSqlKigyo = xSqlKigyo & "   AND M_店舗.店舗区分 = 1"
					xSqlKigyo = xSqlKigyo & " UNION "
					xSqlKigyo = xSqlKigyo & "SELECT 3               AS 企業区分"
					xSqlKigyo = xSqlKigyo & "     , M_企業.企業CD   AS 企業CD"
					xSqlKigyo = xSqlKigyo & "     , M_店舗.店舗CD   AS 店舗CD"
					xSqlKigyo = xSqlKigyo & "     , M_企業.企業略称 AS 企業名称"
					xSqlKigyo = xSqlKigyo & "     , M_店舗.店舗名称 AS 店舗名称"
					xSqlKigyo = xSqlKigyo & "  FROM M_企業選択"
					xSqlKigyo = xSqlKigyo & " INNER JOIN"
					xSqlKigyo = xSqlKigyo & "       M_企業仕入先"
					xSqlKigyo = xSqlKigyo & "    ON M_企業選択.企業CD   = M_企業仕入先.企業CD"
					xSqlKigyo = xSqlKigyo & "   AND M_企業選択.仕入先CD = M_企業仕入先.仕入先CD"
					xSqlKigyo = xSqlKigyo & " INNER JOIN"
					xSqlKigyo = xSqlKigyo & "       M_店舗仕入先選択"
					xSqlKigyo = xSqlKigyo & "    ON M_企業仕入先.企業CD   = M_店舗仕入先選択.企業CD"
					xSqlKigyo = xSqlKigyo & "   AND M_企業仕入先.仕入先CD = M_店舗仕入先選択.仕入先CD"
					xSqlKigyo = xSqlKigyo & " INNER JOIN"
					xSqlKigyo = xSqlKigyo & "       M_企業"
					xSqlKigyo = xSqlKigyo & "    ON M_企業仕入先.企業CD = M_企業.企業CD"
					xSqlKigyo = xSqlKigyo & " INNER JOIN"
					xSqlKigyo = xSqlKigyo & "       M_店舗"
					xSqlKigyo = xSqlKigyo & "    ON M_企業.企業CD = M_店舗.企業CD"
					xSqlKigyo = xSqlKigyo & "   AND M_店舗仕入先選択.店舗CD = M_店舗.店舗CD"
					xSqlKigyo = xSqlKigyo & " WHERE M_企業選択.仕入先CD = " & vstrKigyoCd
					xSqlKigyo = xSqlKigyo & "   AND M_店舗.店舗区分 <> 1"
					
				Else
					'営業所指定有りの場合
					xSqlKigyo = xSqlKigyo & "SELECT 3               AS 企業区分"
					xSqlKigyo = xSqlKigyo & "     , M_企業.企業CD   AS 企業CD"
					xSqlKigyo = xSqlKigyo & "     , M_店舗.店舗CD   AS 店舗CD"
					xSqlKigyo = xSqlKigyo & "     , M_企業.企業略称 AS 企業名称"
					xSqlKigyo = xSqlKigyo & "     , M_店舗.店舗名称 AS 店舗名称"
					xSqlKigyo = xSqlKigyo & "  FROM M_企業選択"
					xSqlKigyo = xSqlKigyo & " INNER JOIN"
					xSqlKigyo = xSqlKigyo & "       M_企業仕入先"
					xSqlKigyo = xSqlKigyo & "    ON M_企業選択.企業CD   = M_企業仕入先.企業CD"
					xSqlKigyo = xSqlKigyo & "   AND M_企業選択.仕入先CD = M_企業仕入先.仕入先CD"
					xSqlKigyo = xSqlKigyo & " INNER JOIN"
					xSqlKigyo = xSqlKigyo & "       M_仕入先営業所"
					xSqlKigyo = xSqlKigyo & "    ON M_企業選択.仕入先CD = M_仕入先営業所.仕入先CD"
					xSqlKigyo = xSqlKigyo & " INNER JOIN"
					xSqlKigyo = xSqlKigyo & "       M_仕入先営業所設定"
					xSqlKigyo = xSqlKigyo & "    ON M_仕入先営業所.仕入先CD = M_仕入先営業所設定.仕入先CD"
					xSqlKigyo = xSqlKigyo & "   AND M_仕入先営業所.営業所CD = M_仕入先営業所設定.営業所CD"
					xSqlKigyo = xSqlKigyo & " INNER JOIN"
					xSqlKigyo = xSqlKigyo & "       M_店舗仕入先選択"
					xSqlKigyo = xSqlKigyo & "    ON M_仕入先営業所設定.企業CD   = M_店舗仕入先選択.企業CD"
					xSqlKigyo = xSqlKigyo & "   AND M_仕入先営業所設定.仕入先CD = M_店舗仕入先選択.仕入先CD"
					xSqlKigyo = xSqlKigyo & "   AND M_仕入先営業所設定.店舗CD   = M_店舗仕入先選択.店舗CD"
					xSqlKigyo = xSqlKigyo & " INNER JOIN"
					xSqlKigyo = xSqlKigyo & "       M_企業"
					xSqlKigyo = xSqlKigyo & "    ON M_企業選択.企業CD = M_企業.企業CD"
					xSqlKigyo = xSqlKigyo & " INNER JOIN"
					xSqlKigyo = xSqlKigyo & "       M_店舗"
					xSqlKigyo = xSqlKigyo & "    ON M_企業.企業CD = M_店舗.企業CD"
					xSqlKigyo = xSqlKigyo & "   AND M_仕入先営業所設定.店舗CD = M_店舗.店舗CD"
					xSqlKigyo = xSqlKigyo & " WHERE M_企業選択.仕入先CD = " & vstrKigyoCd
					xSqlKigyo = xSqlKigyo & "   AND M_仕入先営業所設定.営業所CD = " & vstrTenpoCd
					xSqlKigyo = xSqlKigyo & " UNION "
					xSqlKigyo = xSqlKigyo & "SELECT 3               AS 企業区分"
					xSqlKigyo = xSqlKigyo & "     , M_企業.企業CD   AS 企業CD"
					xSqlKigyo = xSqlKigyo & "     , M_店舗.店舗CD   AS 店舗CD"
					xSqlKigyo = xSqlKigyo & "     , M_企業.企業略称 AS 企業名称"
					xSqlKigyo = xSqlKigyo & "     , M_店舗.店舗名称 AS 店舗名称"
					xSqlKigyo = xSqlKigyo & "  FROM M_企業選択"
					xSqlKigyo = xSqlKigyo & " INNER JOIN"
					xSqlKigyo = xSqlKigyo & "       M_企業仕入先"
					xSqlKigyo = xSqlKigyo & "    ON M_企業選択.企業CD = M_企業仕入先.企業CD"
					xSqlKigyo = xSqlKigyo & "   AND M_企業選択.仕入先CD = M_企業仕入先.仕入先CD"
					xSqlKigyo = xSqlKigyo & " INNER JOIN"
					xSqlKigyo = xSqlKigyo & "       M_企業"
					xSqlKigyo = xSqlKigyo & "    ON M_企業仕入先.企業CD = M_企業.企業CD"
					xSqlKigyo = xSqlKigyo & " INNER JOIN"
					xSqlKigyo = xSqlKigyo & "       M_店舗"
					xSqlKigyo = xSqlKigyo & "    ON M_企業.企業CD = M_店舗.企業CD"
					xSqlKigyo = xSqlKigyo & " WHERE M_企業選択.仕入先CD = " & vstrKigyoCd
					xSqlKigyo = xSqlKigyo & "   AND M_店舗.店舗区分 = 1"
					
				End If
				
			Case CInt(CON_HONBU)	'☆ 企業(本部)の場合
				'○ 企業
				xSqlKigyo = xSqlKigyo & "SELECT 3               AS 企業区分"
				xSqlKigyo = xSqlKigyo & "     , M_企業.企業CD   AS 企業CD"
				xSqlKigyo = xSqlKigyo & "     , M_店舗.店舗CD   AS 店舗CD"
				xSqlKigyo = xSqlKigyo & "     , M_企業.企業略称 AS 企業名称"
				xSqlKigyo = xSqlKigyo & "     , M_店舗.店舗名称 AS 店舗名称"
				xSqlKigyo = xSqlKigyo & "  FROM M_企業"
				xSqlKigyo = xSqlKigyo & " INNER JOIN"
				xSqlKigyo = xSqlKigyo & "       M_店舗"
				xSqlKigyo = xSqlKigyo & "    ON M_企業.企業CD = M_店舗.企業CD"
				xSqlKigyo = xSqlKigyo & " WHERE M_店舗.店舗区分 = 1"
				xSqlKigyo = xSqlKigyo & "   AND M_企業.企業CD IN (SELECT M_店舗.企業CD"
				xSqlKigyo = xSqlKigyo & "                           FROM M_店舗"
				xSqlKigyo = xSqlKigyo & "                          WHERE M_店舗.FCｵｰﾅｰ企業CD = " & vstrKigyoCd
				xSqlKigyo = xSqlKigyo & "                             OR M_店舗.FCｻﾞｰ企業CD = " & vstrKigyoCd
				xSqlKigyo = xSqlKigyo & "                          UNION "
				xSqlKigyo = xSqlKigyo & "                         SELECT M_店舗.FCｵｰﾅｰ企業CD"
				xSqlKigyo = xSqlKigyo & "                           FROM M_店舗"
				xSqlKigyo = xSqlKigyo & "                          WHERE M_店舗.企業CD = " & vstrKigyoCd
				xSqlKigyo = xSqlKigyo & "                          UNION "
				xSqlKigyo = xSqlKigyo & "                         SELECT M_店舗.FCｻﾞｰ企業CD"
				xSqlKigyo = xSqlKigyo & "                           FROM M_店舗"
				xSqlKigyo = xSqlKigyo & "                          WHERE M_店舗.企業CD = " & vstrKigyoCd
				xSqlKigyo = xSqlKigyo & "                        )"
				'○ 仕入先
				xSqlShiire = xSqlShiire & "SELECT 2                   AS 企業区分"
				xSqlShiire = xSqlShiire & "     , M_仕入先.仕入先CD   AS 企業CD"
				xSqlShiire = xSqlShiire & "     , 0                   AS 店舗CD"
				xSqlShiire = xSqlShiire & "     , M_仕入先.仕入先略称 AS 企業名称"
				xSqlShiire = xSqlShiire & "     , ''                  AS 店舗名称"
				xSqlShiire = xSqlShiire & "  FROM M_企業選択"
				xSqlShiire = xSqlShiire & " INNER JOIN"
				xSqlShiire = xSqlShiire & "       M_企業仕入先"
				xSqlShiire = xSqlShiire & "    ON M_企業選択.企業CD   = M_企業仕入先.企業CD"
				xSqlShiire = xSqlShiire & "   AND M_企業選択.仕入先CD = M_企業仕入先.仕入先CD"
				xSqlShiire = xSqlShiire & " INNER JOIN"
				xSqlShiire = xSqlShiire & "       M_仕入先"
				xSqlShiire = xSqlShiire & "    ON M_企業仕入先.仕入先CD = M_仕入先.仕入先CD"
				xSqlShiire = xSqlShiire & " WHERE M_企業選択.企業CD = " & vstrKigyoCd
				xSqlShiire = xSqlShiire & " UNION "
				xSqlShiire = xSqlShiire & "SELECT 2                         AS 企業区分"
				xSqlShiire = xSqlShiire & "     , M_仕入先.仕入先CD         AS 企業CD"
				xSqlShiire = xSqlShiire & "     , M_仕入先営業所.営業所CD   AS 店舗CD"
				xSqlShiire = xSqlShiire & "     , M_仕入先.仕入先略称       AS 企業名称"
				xSqlShiire = xSqlShiire & "     , M_仕入先営業所.営業所名称 AS 店舗名称"
				xSqlShiire = xSqlShiire & "  FROM M_企業選択"
				xSqlShiire = xSqlShiire & " INNER JOIN"
				xSqlShiire = xSqlShiire & "       M_企業仕入先"
				xSqlShiire = xSqlShiire & "    ON M_企業選択.企業CD   = M_企業仕入先.企業CD"
				xSqlShiire = xSqlShiire & "   AND M_企業選択.仕入先CD = M_企業仕入先.仕入先CD"
				xSqlShiire = xSqlShiire & " INNER JOIN"
				xSqlShiire = xSqlShiire & "       M_仕入先"
				xSqlShiire = xSqlShiire & "    ON M_企業仕入先.仕入先CD = M_仕入先.仕入先CD"
				xSqlShiire = xSqlShiire & " INNER JOIN"
				xSqlShiire = xSqlShiire & "       M_仕入先営業所"
				xSqlShiire = xSqlShiire & "    ON M_仕入先.仕入先CD = M_仕入先営業所.仕入先CD"
				xSqlShiire = xSqlShiire & " WHERE M_企業選択.企業CD = " & vstrKigyoCd
				
			Case CInt(CON_TENPO)	'☆ 企業(店舗)の場合
				'○ 仕入先
				xSqlShiire = xSqlShiire & "SELECT 2                   AS 企業区分"
				xSqlShiire = xSqlShiire & "     , M_仕入先.仕入先CD   AS 企業CD"
				xSqlShiire = xSqlShiire & "     , 0                   AS 店舗CD"
				xSqlShiire = xSqlShiire & "     , M_仕入先.仕入先略称 AS 企業名称"
				xSqlShiire = xSqlShiire & "     , ''                  AS 店舗名称"
				xSqlShiire = xSqlShiire & "  FROM M_企業選択"
				xSqlShiire = xSqlShiire & " INNER JOIN"
				xSqlShiire = xSqlShiire & "       M_企業仕入先"
				xSqlShiire = xSqlShiire & "    ON M_企業選択.企業CD   = M_企業仕入先.企業CD"
				xSqlShiire = xSqlShiire & "   AND M_企業選択.仕入先CD = M_企業仕入先.仕入先CD"
				xSqlShiire = xSqlShiire & " INNER JOIN"
				xSqlShiire = xSqlShiire & "       M_店舗仕入先選択"
				xSqlShiire = xSqlShiire & "    ON M_企業仕入先.企業CD   = M_店舗仕入先選択.企業CD"
				xSqlShiire = xSqlShiire & "   AND M_企業仕入先.仕入先CD = M_店舗仕入先選択.仕入先CD"
				xSqlShiire = xSqlShiire & " INNER JOIN"
				xSqlShiire = xSqlShiire & "       M_仕入先"
				xSqlShiire = xSqlShiire & "    ON M_店舗仕入先選択.仕入先CD = M_仕入先.仕入先CD"
				xSqlShiire = xSqlShiire & "  LEFT JOIN"
				xSqlShiire = xSqlShiire & "       M_仕入先営業所設定"
				xSqlShiire = xSqlShiire & "    ON M_店舗仕入先選択.企業CD   = M_仕入先営業所設定.企業CD"
				xSqlShiire = xSqlShiire & "   AND M_店舗仕入先選択.仕入先CD = M_仕入先営業所設定.仕入先CD"
				xSqlShiire = xSqlShiire & "   AND M_店舗仕入先選択.店舗CD   = M_仕入先営業所設定.店舗CD"
				xSqlShiire = xSqlShiire & " WHERE M_店舗仕入先選択.企業CD = " & vstrKigyoCd
				xSqlShiire = xSqlShiire & "   AND M_店舗仕入先選択.店舗CD = " & vstrTenpoCd
				'Rev 13.11.29 edit 営業所選択なしから投稿されたものも表示対象とする
				'xSqlShiire = xSqlShiire & "   AND M_仕入先営業所設定.企業CD IS NULL "
				xSqlShiire = xSqlShiire & " UNION "
				xSqlShiire = xSqlShiire & "SELECT 2                         AS 企業区分"
				xSqlShiire = xSqlShiire & "     , M_仕入先.仕入先CD         AS 企業CD"
				xSqlShiire = xSqlShiire & "     , M_仕入先営業所.営業所CD   AS 店舗CD"
				xSqlShiire = xSqlShiire & "     , M_仕入先.仕入先略称       AS 企業名称"
				xSqlShiire = xSqlShiire & "     , M_仕入先営業所.営業所名称 AS 店舗名称"
				xSqlShiire = xSqlShiire & "  FROM M_企業選択"
				xSqlShiire = xSqlShiire & " INNER JOIN"
				xSqlShiire = xSqlShiire & "       M_企業仕入先"
				xSqlShiire = xSqlShiire & "    ON M_企業選択.企業CD   = M_企業仕入先.企業CD"
				xSqlShiire = xSqlShiire & "   AND M_企業選択.仕入先CD = M_企業仕入先.仕入先CD"
				xSqlShiire = xSqlShiire & " INNER JOIN"
				xSqlShiire = xSqlShiire & "       M_店舗仕入先選択"
				xSqlShiire = xSqlShiire & "    ON M_企業仕入先.企業CD   = M_店舗仕入先選択.企業CD"
				xSqlShiire = xSqlShiire & "   AND M_企業仕入先.仕入先CD = M_店舗仕入先選択.仕入先CD"
				xSqlShiire = xSqlShiire & " INNER JOIN"
				xSqlShiire = xSqlShiire & "       M_仕入先営業所設定"
				xSqlShiire = xSqlShiire & "    ON M_店舗仕入先選択.企業CD   = M_仕入先営業所設定.企業CD"
				xSqlShiire = xSqlShiire & "   AND M_店舗仕入先選択.仕入先CD = M_仕入先営業所設定.仕入先CD"
				xSqlShiire = xSqlShiire & "   AND M_店舗仕入先選択.店舗CD   = M_仕入先営業所設定.店舗CD"
				xSqlShiire = xSqlShiire & " INNER JOIN"
				xSqlShiire = xSqlShiire & "       M_仕入先"
				xSqlShiire = xSqlShiire & "    ON M_仕入先営業所設定.仕入先CD = M_仕入先.仕入先CD"
				xSqlShiire = xSqlShiire & " INNER JOIN"
				xSqlShiire = xSqlShiire & "       M_仕入先営業所"
				xSqlShiire = xSqlShiire & "    ON M_仕入先.仕入先CD = M_仕入先営業所.仕入先CD"
				xSqlShiire = xSqlShiire & "   AND M_仕入先営業所設定.営業所CD = M_仕入先営業所.営業所CD"
				xSqlShiire = xSqlShiire & " WHERE M_店舗仕入先選択.企業CD = " & vstrKigyoCd
				xSqlShiire = xSqlShiire & "   AND M_店舗仕入先選択.店舗CD = " & vstrTenpoCd
				
			Case CInt(CON_MAKERKBN)	'☆ メーカーの場合
				'○ 仕入先
				xSqlShiire = xSqlShiire & "SELECT 2                   AS 企業区分"
				xSqlShiire = xSqlShiire & "     , M_仕入先.仕入先CD   AS 企業CD"
				xSqlShiire = xSqlShiire & "     , 0                   AS 店舗CD"
				xSqlShiire = xSqlShiire & "     , M_仕入先.仕入先略称 AS 企業名称"
				xSqlShiire = xSqlShiire & "     , ''                  AS 店舗名称"
				xSqlShiire = xSqlShiire & "  FROM M_ﾒｰｶｰ仕入先"
				xSqlShiire = xSqlShiire & " INNER JOIN"
				xSqlShiire = xSqlShiire & "       M_仕入先"
				xSqlShiire = xSqlShiire & "    ON M_ﾒｰｶｰ仕入先.関連仕入先CD = M_仕入先.仕入先CD"
				xSqlShiire = xSqlShiire & " WHERE M_ﾒｰｶｰ仕入先.AspitﾒｰｶｰCD = " & vstrKigyoCd
				xSqlShiire = xSqlShiire & " UNION "
				xSqlShiire = xSqlShiire & "SELECT 2                         AS 企業区分"
				xSqlShiire = xSqlShiire & "     , M_仕入先.仕入先CD         AS 企業CD"
				xSqlShiire = xSqlShiire & "     , M_仕入先営業所.営業所CD   AS 店舗CD"
				xSqlShiire = xSqlShiire & "     , M_仕入先.仕入先略称       AS 企業名称"
				xSqlShiire = xSqlShiire & "     , M_仕入先営業所.営業所名称 AS 店舗名称"
				xSqlShiire = xSqlShiire & "  FROM M_ﾒｰｶｰ仕入先"
				xSqlShiire = xSqlShiire & " INNER JOIN"
				xSqlShiire = xSqlShiire & "       M_仕入先営業所"
				xSqlShiire = xSqlShiire & "    ON M_ﾒｰｶｰ仕入先.関連仕入先CD = M_仕入先営業所.仕入先CD"
				xSqlShiire = xSqlShiire & " INNER JOIN"
				xSqlShiire = xSqlShiire & "       M_仕入先"
				xSqlShiire = xSqlShiire & "    ON M_仕入先営業所.仕入先CD = M_仕入先.仕入先CD"
				xSqlShiire = xSqlShiire & " WHERE M_ﾒｰｶｰ仕入先.AspitﾒｰｶｰCD = " & vstrKigyoCd
				
			Case CInt(CON_SEIKYU_ONLY)	'☆ 請求のみ利用の場合
				
		End Select
		
	End If
	
	
	
	'◆ 自企業関連取得 ◆
	If (vintGetPgKbn = 0) Or (vintGetPgKbn = 2) Then
		Select Case CInt(vstrKigyoKbn)
			Case CInt(CON_SIIRE)	'☆ 仕入先の場合
				If xSqlShiire <> "" Then
					xSqlShiire = xSqlShiire & " UNION "
				End If
				If (vstrTenpoCd <> 0) Then
					xSqlShiire = xSqlShiire & "SELECT 2                   AS 企業区分"
					xSqlShiire = xSqlShiire & "     , M_仕入先.仕入先CD   AS 企業CD"
					xSqlShiire = xSqlShiire & "     , 0                   AS 店舗CD"
					xSqlShiire = xSqlShiire & "     , M_仕入先.仕入先略称 AS 企業名称"
					xSqlShiire = xSqlShiire & "     , ''                  AS 店舗名称"
					xSqlShiire = xSqlShiire & "  FROM M_仕入先"
					xSqlShiire = xSqlShiire & " WHERE M_仕入先.仕入先CD = " & vstrKigyoCd
					xSqlShiire = xSqlShiire & " UNION "
				End If
				xSqlShiire = xSqlShiire & "SELECT 2                         AS 企業区分"
				xSqlShiire = xSqlShiire & "     , M_仕入先.仕入先CD         AS 企業CD"
				xSqlShiire = xSqlShiire & "     , M_仕入先営業所.営業所CD   AS 店舗CD"
				xSqlShiire = xSqlShiire & "     , M_仕入先.仕入先略称       AS 企業名称"
				xSqlShiire = xSqlShiire & "     , M_仕入先営業所.営業所名称 AS 店舗名称"
				xSqlShiire = xSqlShiire & "  FROM M_仕入先営業所"
				xSqlShiire = xSqlShiire & " INNER JOIN"
				xSqlShiire = xSqlShiire & "       M_仕入先"
				xSqlShiire = xSqlShiire & "    ON M_仕入先営業所.仕入先CD = M_仕入先.仕入先CD"
				xSqlShiire = xSqlShiire & " WHERE M_仕入先.仕入先CD = " & vstrKigyoCd
				If vintGetPgKbn <> 0 Then
					xSqlShiire = xSqlShiire & "   AND M_仕入先営業所.営業所CD <> " & vstrTenpoCd
				End If
			
			Case CInt(CON_HONBU)	'☆ 企業(本部)の場合
				If xSqlKigyo <> "" Then
					xSqlKigyo = xSqlKigyo & " UNION "
				End If
				xSqlKigyo = xSqlKigyo & "SELECT 3               AS 企業区分"
				xSqlKigyo = xSqlKigyo & "     , M_企業.企業CD   AS 企業CD"
				xSqlKigyo = xSqlKigyo & "     , M_店舗.店舗CD   AS 店舗CD"
				xSqlKigyo = xSqlKigyo & "     , M_企業.企業略称 AS 企業名称"
				xSqlKigyo = xSqlKigyo & "     , M_店舗.店舗名称 AS 店舗名称"
				xSqlKigyo = xSqlKigyo & "  FROM M_企業"
				xSqlKigyo = xSqlKigyo & " INNER JOIN"
				xSqlKigyo = xSqlKigyo & "       M_店舗"
				xSqlKigyo = xSqlKigyo & "    ON M_企業.企業CD = M_店舗.企業CD"
				xSqlKigyo = xSqlKigyo & " WHERE (    M_店舗.企業CD =  " & vstrKigyoCd
				If vintGetPgKbn <> 0 Then
					xSqlKigyo = xSqlKigyo & "        AND M_店舗.店舗CD <> " & vstrTenpoCd
				End If
				xSqlKigyo = xSqlKigyo & "       )"
				xSqlKigyo = xSqlKigyo & "    OR (    M_店舗.店舗区分 <> 1"
				xSqlKigyo = xSqlKigyo & "        AND (   M_店舗.FCｵｰﾅｰ企業CD = " & vstrKigyoCd
				xSqlKigyo = xSqlKigyo & "             OR M_店舗.FCｻﾞｰ企業CD  = " & vstrKigyoCd
				xSqlKigyo = xSqlKigyo & "            )"
				xSqlKigyo = xSqlKigyo & "       )"
				
			Case CInt(CON_TENPO)	'☆ 企業(店舗)の場合
				If xSqlKigyo <> "" Then
					xSqlKigyo = xSqlKigyo & " UNION "
				End If
				xSqlKigyo = xSqlKigyo & "SELECT 3               AS 企業区分"
				xSqlKigyo = xSqlKigyo & "     , M_企業.企業CD   AS 企業CD"
				xSqlKigyo = xSqlKigyo & "     , M_店舗.店舗CD   AS 店舗CD"
				xSqlKigyo = xSqlKigyo & "     , M_企業.企業略称 AS 企業名称"
				xSqlKigyo = xSqlKigyo & "     , M_店舗.店舗名称 AS 店舗名称"
				xSqlKigyo = xSqlKigyo & "  FROM M_企業"
				xSqlKigyo = xSqlKigyo & " INNER JOIN"
				xSqlKigyo = xSqlKigyo & "       M_店舗"
				xSqlKigyo = xSqlKigyo & "    ON M_企業.企業CD = M_店舗.企業CD"
				xSqlKigyo = xSqlKigyo & " WHERE (    M_店舗.企業CD =  " & vstrKigyoCd
				If vintGetPgKbn <> 0 Then
					xSqlKigyo = xSqlKigyo & "        AND M_店舗.店舗CD <> " & vstrTenpoCd
				End If
				xSqlKigyo = xSqlKigyo & "       )"
				xSqlKigyo = xSqlKigyo & "    OR (    M_店舗.店舗区分 = 1"
				xSqlKigyo = xSqlKigyo & "        AND (   M_店舗.企業CD IN (SELECT DISTINCT M_店舗.FCｻﾞｰ企業CD"
				xSqlKigyo = xSqlKigyo & "                                    FROM M_店舗"
				xSqlKigyo = xSqlKigyo & "                                   WHERE M_店舗.企業CD = " & vstrKigyoCd
				xSqlKigyo = xSqlKigyo & "                                     AND M_店舗.店舗CD = " & vstrTenpoCd
				xSqlKigyo = xSqlKigyo & "                                 )"
				xSqlKigyo = xSqlKigyo & "             OR M_店舗.企業CD IN (SELECT DISTINCT M_店舗.FCｵｰﾅｰ企業CD"
				xSqlKigyo = xSqlKigyo & "                                    FROM M_店舗"
				xSqlKigyo = xSqlKigyo & "                                   WHERE M_店舗.企業CD = " & vstrKigyoCd
				xSqlKigyo = xSqlKigyo & "                                     AND M_店舗.店舗CD = " & vstrTenpoCd
				xSqlKigyo = xSqlKigyo & "                                 )"
				xSqlKigyo = xSqlKigyo & "            )"
				xSqlKigyo = xSqlKigyo & "       )"
				
			Case CInt(CON_SEIKYU_ONLY)	'☆ 請求のみ利用の場合
				If xSqlSeikyu <> "" Then
					xSqlSeikyu = xSqlSeikyu & " UNION "
				End If
				xSqlSeikyu = xSqlSeikyu & "SELECT 7                       AS 企業区分"
				xSqlSeikyu = xSqlSeikyu & "     , [M_請求階層1].[階層1CD] AS 企業CD"
				xSqlSeikyu = xSqlSeikyu & "     , [M_請求階層2].[階層2CD] AS 店舗CD"
				xSqlSeikyu = xSqlSeikyu & "     , [M_請求階層1].[名称]    AS 企業名称"
				xSqlSeikyu = xSqlSeikyu & "     , [M_請求階層2].[名称]    AS 店舗名称"
				xSqlSeikyu = xSqlSeikyu & "  FROM [M_請求階層1]"
				xSqlSeikyu = xSqlSeikyu & " INNER JOIN"
				xSqlSeikyu = xSqlSeikyu & "       [M_請求階層2]"
				xSqlSeikyu = xSqlSeikyu & "    ON [M_請求階層2].[利用者区分] = [M_請求階層1].[利用者区分]"
				xSqlSeikyu = xSqlSeikyu & "   AND [M_請求階層2].[階層1CD] = [M_請求階層1].[階層1CD]"
				xSqlSeikyu = xSqlSeikyu & " WHERE [M_請求階層1].[利用者区分] = 2"
				xSqlSeikyu = xSqlSeikyu & "   AND [M_請求階層1].[階層1CD] = " & vstrKigyoCd
				If vintGetPgKbn <> 0 Then
					xSqlSeikyu = xSqlSeikyu & " AND [M_請求階層2].[階層2CD] <> " & vstrTenpoCd
				End If
				xSqlSeikyu = xSqlSeikyu & " UNION "
				xSqlSeikyu = xSqlSeikyu & "SELECT 7                       AS 企業区分"
				xSqlSeikyu = xSqlSeikyu & "     , [M_請求階層1].[階層1CD] AS 企業CD"
				xSqlSeikyu = xSqlSeikyu & "     , [M_請求階層2].[階層2CD] AS 店舗CD"
				xSqlSeikyu = xSqlSeikyu & "     , [M_請求階層1].[名称]    AS 企業名称"
				xSqlSeikyu = xSqlSeikyu & "     , [M_請求階層2].[名称]    AS 店舗名称"
				xSqlSeikyu = xSqlSeikyu & "  FROM [M_請求階層1]"
				xSqlSeikyu = xSqlSeikyu & " INNER JOIN"
				xSqlSeikyu = xSqlSeikyu & "       [M_請求階層2]"
				xSqlSeikyu = xSqlSeikyu & "    ON [M_請求階層2].[利用者区分] = [M_請求階層1].[利用者区分]"
				xSqlSeikyu = xSqlSeikyu & "   AND [M_請求階層2].[階層1CD] = [M_請求階層1].[階層1CD]"
				xSqlSeikyu = xSqlSeikyu & " WHERE [M_請求階層1].[利用者区分] = 3"
				xSqlSeikyu = xSqlSeikyu & "   AND [M_請求階層1].[階層1CD] = " & vstrKigyoCd
				If vintGetPgKbn <> 0 Then
					xSqlSeikyu = xSqlSeikyu & " AND [M_請求階層2].[階層2CD] <> " & vstrTenpoCd
				End If
				xSqlSeikyu = xSqlSeikyu & " UNION "
				xSqlSeikyu = xSqlSeikyu & "SELECT 7                       AS 企業区分"
				xSqlSeikyu = xSqlSeikyu & "     , [M_請求階層1].[階層1CD] AS 企業CD"
				xSqlSeikyu = xSqlSeikyu & "     , [M_請求階層2].[階層2CD] AS 店舗CD"
				xSqlSeikyu = xSqlSeikyu & "     , [M_請求階層1].[名称]    AS 企業名称"
				xSqlSeikyu = xSqlSeikyu & "     , [M_請求階層2].[名称]    AS 店舗名称"
				xSqlSeikyu = xSqlSeikyu & "  FROM [M_請求階層1]"
				xSqlSeikyu = xSqlSeikyu & " INNER JOIN"
				xSqlSeikyu = xSqlSeikyu & "       [M_請求階層2]"
				xSqlSeikyu = xSqlSeikyu & "    ON [M_請求階層2].[利用者区分] = [M_請求階層1].[利用者区分]"
				xSqlSeikyu = xSqlSeikyu & "   AND [M_請求階層2].[階層1CD] = [M_請求階層1].[階層1CD]"
				xSqlSeikyu = xSqlSeikyu & " WHERE [M_請求階層1].[利用者区分] = 6"
				xSqlSeikyu = xSqlSeikyu & "   AND [M_請求階層1].[階層1CD] = " & vstrKigyoCd
				If vintGetPgKbn <> 0 Then
					xSqlSeikyu = xSqlSeikyu & " AND [M_請求階層2].[階層2CD] <> " & vstrTenpoCd
				End If
		End Select
		
	End If
	
	
	'◆ 出力対象企業区分に応じて出力SQLを作成 ◆
	Select Case vintGetKigyoKbn
		Case 2
			xSql = xSqlShiire
		Case 3
			xSql = xSqlKigyo
		Case 6
			xSql = xSqlMaker
		Case CInt(CON_SEIKYU_ONLY)
			xSql = xSqlSeikyu
		Case Else
			xSql = xSqlKigyo
			If (xSqlShiire <> "") Then
				If (xSql <> "") Then
					xSql = xSql & " UNION "
				End If
				xSql = xSql & xSqlShiire
			End If
			If (xSqlMaker <> "") Then
				If (xSql <> "") Then
					xSql = xSql & " UNION "
				End If
				xSql = xSql & xSqlMaker
			End If
			If (xSqlSeikyu <> "") Then
				If (xSql <> "") Then
					xSql = xSql & " UNION "
				End If
				xSql = xSql & xSqlSeikyu
			End If
	End Select
	
	'SQL文字列を返却
	cfGetSqlInlineTable_RelationalClient = xSql
	
End Function


Function cfGetHtmlDisplayStr(xStr)
'************************************************************************
'*  関数名　　: function cfGetHtmlDisplayStr()
'*  版数　　　: 001
'*  機能概要　: 文字列をHTML表示用に変換する
'*  引数　　　: xStr : 変換対象文字列
'*  戻り値　　: 変換後文字列
'*  備考　　　:
'*  更新履歴　: 2009/10/09 Ver 001 版数を001とする  by 鈴木
'************************************************************************
	
	'空白チェック
	If IsEmpty(xStr) Or IsNull(xStr) Then
		cfGetHtmlDisplayStr = ""
	End If
	
	'HTMLタグをスペシャルキャラクタに変換
	xStr = Replace(xStr, "<", "&lt;")
	xStr = Replace(xStr, ">", "&gt;")
	
	'改行コードを改行タグに変換
	xStr = Replace(xStr, vbCrLf, "<BR>")
	
	'変換後の文字列を返却
	cfGetHtmlDisplayStr = xStr
	
End Function


%>


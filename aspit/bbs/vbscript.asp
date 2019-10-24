<%
'************************************************************************
'*  ファイル名　  : vbscript.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 掲示板での共通使用関数をモジュール化
'*  備考　　　　　:
'*  更新履歴	  : 2009/08/31 Rev 9.8.31 新規作成 by 鈴木
'*  　　　　	  : 2010/06/08 Rev 10.6.8 企業表示変更 by 樋野
'*  更新履歴　    : Rev 13.2.22 PROCIDの値をSESSIONを使わずhiddenで対応 by 渡邉
'*                : Rev 17.4.18  掲示板メール修正対応 by 力久
'************************************************************************

    Const P_CON_USER_TYPE_KIGYO      = 1 '企業ユーザ
    Const P_CON_USER_TYPE_SHIIRESAKI = 2 '仕入先ユーザ

'□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
'                              SQL取得
'□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□

Function afGetSqlToukouSelectList(vintKigyoKbn, vblnFlgAll, vbProcid)
'************************************************************************
'*  関数名　　: function afGetSqlToukouSelectList()
'*  版数　　　: 002
'*  機能概要　: ログイン者が選択可能な投稿先のリストを取得する
'*  引数　　　: vintKigyoKbn : 企業区分(2:仕入先 3:企業 6:メーカー)
'*      　　　: vblnFlgAll   : True時、『全て』をリストの最初に追加する
'*  戻り値　　: SQL文(対象データがない場合、空文字)
'*  備考　　　:
'*  更新履歴　: 2009/08/31 Ver 001 版数を001とする  by 鈴木
'*  　　　	  : 2010/06/08 Ver 001 版数を002とする  by 樋野
'*          　: Rev 13.2.22 PROCIDの値をSESSIONを使わずhiddenで対応 by 渡邉
'************************************************************************
	Dim xSql
	Dim xintPgKbn	'プログラム区分(1:掲示板、2:社内情報交換)
	
	'プログラム区分を設定
	If (vbProcid = "bbs") Then
		xintPgKbn = 1
	Else
		xintPgKbn = 2
	End If
	
	'仮で空文字を返却
	afGetSqlToukouSelectList = ""
	
	'取得対象リスト別処理
	Select Case vintKigyoKbn
		Case 2	'☆ 仕入先 ☆
			'仕入先を投稿先として利用可能な場合のみ返却する
			'　　⇒　掲示板に企業本部ログイン時
			'　　⇒　掲示板に企業店舗ログイン時
			'　　⇒　掲示板にメーカーログイン時
			'　　⇒　社内情報交換に仕入先ログイン時
			If (   ((xintPgKbn = 1) And (CInt(Session("ComType")) = 3)) _
				Or ((xintPgKbn = 1) And (CInt(Session("ComType")) = 4)) _
				Or ((xintPgKbn = 1) And (CInt(Session("ComType")) = 6)) _
				Or ((xintPgKbn = 2) And (CInt(Session("ComType")) = 2))) Then
				
				'SQL作成
				xSql = xSql & "SELECT Right('000000000' + Convert(Varchar, M_投稿先.企業CD), 9) + Right('00000' + Convert(Varchar, M_投稿先.店舗CD), 5) AS ｺｰﾄﾞ"
				xSql = xSql & "     , CASE WHEN M_投稿先.店舗CD = 0"
				xSql = xSql & "            THEN M_投稿先.企業名称"
				xSql = xSql & "            ELSE M_投稿先.企業名称 + '(' + M_投稿先.店舗名称 + ')'"
				xSql = xSql & "        END AS 名称"
				xSql = xSql & "     , M_投稿先.企業CD AS ｿｰﾄ順1"
				xSql = xSql & "     , 2 AS ｿｰﾄ順2"
				xSql = xSql & "     , M_投稿先.企業CD"
				xSql = xSql & "     , M_投稿先.企業名称"
				xSql = xSql & "     , M_投稿先.店舗CD"
				xSql = xSql & "     , M_投稿先.店舗名称"
				xSql = xSql & "  FROM ("
				xSql = xSql & cfGetSqlInlineTable_RelationalClient(Session("ComType") _
				                                                   , Session("ComCd") _
				                                                   , Session("BrcCd") _
				                                                   , xintPgKbn _
				                                                   , vintKigyoKbn)
				xSql = xSql & "       ) AS M_投稿先"
				'仕入先毎指定を行う場合、項目を追加
				'　　⇒　掲示板に企業本部ログイン時
				'　　⇒　掲示板にメーカーログイン時
				If (   ((xintPgKbn = 1) And (CInt(Session("ComType")) = 3)) _
					Or ((xintPgKbn = 1) And (CInt(Session("ComType")) = 6))) Then
					xSql = xSql & " UNION "
					xSql = xSql & "SELECT Right('000000000' + Convert(Varchar, M_投稿先.企業CD), 9) + '99999' AS ｺｰﾄﾞ"
					xSql = xSql & "     , M_投稿先.企業名称 + '(全営業所)' AS 名称"
					xSql = xSql & "     , M_投稿先.企業CD AS ｿｰﾄ順1"
					xSql = xSql & "     , 1 AS ｿｰﾄ順2"
					xSql = xSql & "     , M_投稿先.企業CD"
					xSql = xSql & "     , M_投稿先.企業名称"
					xSql = xSql & "     , 99999 AS 店舗CD"
					xSql = xSql & "     , '' AS 店舗名称"
					xSql = xSql & "  FROM ("
					xSql = xSql & cfGetSqlInlineTable_RelationalClient(Session("ComType") _
					                                                   , Session("ComCd") _
					                                                   , Session("BrcCd") _
					                                                   , xintPgKbn _
					                                                   , vintKigyoKbn)
					xSql = xSql & "       ) AS M_投稿先"
					xSql = xSql & "  LEFT JOIN"
					xSql = xSql & "       M_仕入先営業所"
					xSql = xSql & "    ON M_投稿先.企業CD = M_仕入先営業所.仕入先CD"
					xSql = xSql & " WHERE M_仕入先営業所.仕入先CD Is Not Null"
					xSql = xSql & " GROUP BY"
					xSql = xSql & "       M_投稿先.企業CD"
					xSql = xSql & "     , M_投稿先.企業名称"
				End If
				
			Else
				'それ以外の場合処理を抜ける
				Exit Function
			End If
			
		Case 3	'☆ 企業 ☆
			'企業を投稿先として利用可能な場合のみ返却する
			'　　⇒　掲示板に仕入先ログイン時
			'　　⇒　掲示板に企業本部ログイン時
			'　　⇒　社内情報交換に企業本部ログイン時
			'　　⇒　社内情報交換に企業店舗ログイン時
			If (   ((xintPgKbn = 1) And (CInt(Session("ComType")) = 2)) _
				Or ((xintPgKbn = 1) And (CInt(Session("ComType")) = 3)) _
				Or ((xintPgKbn = 2) And (CInt(Session("ComType")) = 3)) _
				Or ((xintPgKbn = 2) And (CInt(Session("ComType")) = 4))) Then
				
				'SQL作成
				'ﾛｸﾞｲﾝ企業
				xSql = xSql & "SELECT Right('000000000' + Convert(Varchar, M_投稿先.企業CD), 9) + Right('00000' + Convert(Varchar, M_投稿先.店舗CD), 5) AS ｺｰﾄﾞ"
				xSql = xSql & "     , M_投稿先.店舗名称 AS 名称"
				xSql = xSql & "     , M_投稿先.企業CD AS ｿｰﾄ順1"
				xSql = xSql & "     , 2 AS ｿｰﾄ順2"
				xSql = xSql & "     , M_投稿先.企業CD"
				xSql = xSql & "     , M_投稿先.企業名称"
				xSql = xSql & "     , M_投稿先.店舗CD"
				xSql = xSql & "     , M_投稿先.店舗名称"
				xSql = xSql & "  FROM ("
				xSql = xSql & cfGetSqlInlineTable_RelationalClient(Session("ComType") _
				                                                   , Session("ComCd") _
				                                                   , Session("BrcCd") _
				                                                   , xintPgKbn _
				                                                   , vintKigyoKbn)
				xSql = xSql & "       ) AS M_投稿先"
				xSql = xSql & " LEFT JOIN M_店舗詳細 "
				xSql = xSql & "   ON M_投稿先.企業CD = M_店舗詳細.企業CD "
				xSql = xSql & "  AND M_投稿先.店舗CD = M_店舗詳細.店舗CD "
				xSql = xSql & "  AND M_投稿先.企業区分 = 3 "
				xSql = xSql & " LEFT JOIN M_企業修正 "
				xSql = xSql & "   ON M_投稿先.企業CD = M_企業修正.企業CD "
				xSql = xSql & "  AND M_投稿先.企業区分 = 3 "
				xSql = xSql & " WHERE " &  Session("ComCd") & " = M_投稿先.企業CD "
				xSql = xSql & "   AND ( CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
				xSql = xSql & "              THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
				xSql = xSql & "              ELSE '9999/99/99' "
				xSql = xSql & "         END "
				xSql = xSql & "       ) >= '" & Format(now,"yyyy/mm/dd") & "'"
				'ﾛｸﾞｲﾝ企業以外(FC)
				xSql = xSql & "UNION SELECT Right('000000000' + Convert(Varchar, M_投稿先.企業CD), 9) + Right('00000' + Convert(Varchar, M_投稿先.店舗CD), 5) AS ｺｰﾄﾞ"
				xSql = xSql & "     , M_投稿先.店舗名称 + '(' + M_投稿先.企業名称 + ')' AS 名称"
				xSql = xSql & "     , M_投稿先.企業CD AS ｿｰﾄ順1"
				xSql = xSql & "     , 2 AS ｿｰﾄ順2"
				xSql = xSql & "     , M_投稿先.企業CD"
				xSql = xSql & "     , M_投稿先.企業名称"
				xSql = xSql & "     , M_投稿先.店舗CD"
				xSql = xSql & "     , M_投稿先.店舗名称"
				xSql = xSql & "  FROM ("
				xSql = xSql & cfGetSqlInlineTable_RelationalClient(Session("ComType") _
				                                                   , Session("ComCd") _
				                                                   , Session("BrcCd") _
				                                                   , xintPgKbn _
				                                                   , vintKigyoKbn)
				xSql = xSql & "       ) AS M_投稿先"
				xSql = xSql & " LEFT JOIN M_店舗詳細 "
				xSql = xSql & "   ON M_投稿先.企業CD = M_店舗詳細.企業CD "
				xSql = xSql & "  AND M_投稿先.店舗CD = M_店舗詳細.店舗CD "
				xSql = xSql & "  AND M_投稿先.企業区分 = 3 "
				xSql = xSql & " LEFT JOIN M_企業修正 "
				xSql = xSql & "   ON M_投稿先.企業CD = M_企業修正.企業CD "
				xSql = xSql & "  AND M_投稿先.企業区分 = 3 "
				xSql = xSql & " WHERE " &  Session("ComCd") & " <> M_投稿先.企業CD "
				xSql = xSql & "   AND ( CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
				xSql = xSql & "              THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
				xSql = xSql & "              ELSE '9999/99/99' "
				xSql = xSql & "         END "
				xSql = xSql & "       ) >= '" & Format(now,"yyyy/mm/dd") & "'"

				'企業毎指定を行う場合、項目を追加
				'　　⇒　掲示板に仕入先(営業所指定無し)ログイン時
				If ((xintPgKbn = 2) And (CInt(Session("ComType")) = 2) And (CInt(Session("BrcCd")) = 0)) Then
					xSql = xSql & " UNION "	'▽企業別指定分▽
					xSql = xSql & "SELECT Right('000000000' + Convert(Varchar, M_投稿先.企業CD), 9) + '99999' AS ｺｰﾄﾞ"
					xSql = xSql & "     , M_投稿先.企業名称 AS 名称"
					xSql = xSql & "     , M_投稿先.企業CD AS ｿｰﾄ順1"
					xSql = xSql & "     , 1 AS ｿｰﾄ順2"
					xSql = xSql & "     , M_投稿先.企業CD"
					xSql = xSql & "     , M_投稿先.企業名称"
					xSql = xSql & "     , 99999 AS 店舗CD"
					xSql = xSql & "     , '' AS 店舗名称"
					xSql = xSql & "  FROM ("
					xSql = xSql & cfGetSqlInlineTable_RelationalClient(Session("ComType") _
					                                                   , Session("ComCd") _
					                                                   , Session("BrcCd") _
					                                                   , xintPgKbn _
					                                                   , vintKigyoKbn)
					xSql = xSql & "       ) AS M_投稿先"
					xSql = xSql & " LEFT JOIN M_店舗詳細 "
					xSql = xSql & "   ON M_投稿先.企業CD = M_店舗詳細.企業CD "
					xSql = xSql & "  AND M_投稿先.店舗CD = M_店舗詳細.店舗CD "
					xSql = xSql & " LEFT JOIN M_企業修正 "
					xSql = xSql & "   ON M_投稿先.企業CD = M_企業修正.企業CD "
					xSql = xSql & " GROUP BY"
					xSql = xSql & "       M_投稿先.企業CD"
					xSql = xSql & "     , M_投稿先.企業名称"
					xSql = xSql & "   AND ( CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
					xSql = xSql & "              THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
					xSql = xSql & "              ELSE '9999/99/99' "
					xSql = xSql & "         END "
					xSql = xSql & "       ) >= '" & Format(now,"yyyy/mm/dd") & "'"
				End If
				
			Else
				'それ以外の場合処理を抜ける
				Exit Function
			End If
			
		Case 6	'☆ メーカ ☆
			'メーカーを投稿先として利用可能な場合のみ返却する
			'　　⇒　掲示板に仕入先ログイン時
			If ((xintPgKbn = 1) And (CInt(Session("ComType")) = 2)) Then
				'SQL作成
				xSql = xSql & "SELECT Right('000000000' + Convert(Varchar, M_投稿先.企業CD), 9) + '00000' AS ｺｰﾄﾞ"
				xSql = xSql & "     , M_投稿先.企業名称    AS 名称"
				xSql = xSql & "     , M_投稿先.企業CD AS ｿｰﾄ順1"
				xSql = xSql & "     , 1 AS ｿｰﾄ順2"
				xSql = xSql & "     , M_投稿先.企業CD"
				xSql = xSql & "     , M_投稿先.企業名称"
				xSql = xSql & "     , 0 AS 店舗CD"
				xSql = xSql & "     , '' AS 店舗名称"
				xSql = xSql & "  FROM ("
				xSql = xSql & cfGetSqlInlineTable_RelationalClient(Session("ComType") _
				                                                   , Session("ComCd") _
				                                                   , Session("BrcCd") _
				                                                   , xintPgKbn _
				                                                   , vintKigyoKbn)
				xSql = xSql & "       ) AS M_投稿先"
			Else
				'それ以外の場合処理を抜ける
				Exit Function
			End If
			
	End Select
	
	'『全て』フラグが立っている場合、投稿対象リストに全てを追加する
	If vblnFlgAll Then
		xSql = xSql & " UNION "
		xSql = xSql & "SELECT '99999999999999' AS ｺｰﾄﾞ"
		xSql = xSql & "     , '全て' AS 名称"
		xSql = xSql & "     , 0 AS ｿｰﾄ順1"
		xSql = xSql & "     , 0 AS ｿｰﾄ順2"
		xSql = xSql & "     , 0 AS 企業CD"
		xSql = xSql & "     , '' AS 企業名称"
		xSql = xSql & "     , 0 AS 店舗CD"
		xSql = xSql & "     , '' AS 店舗名称"
	End If
	
	'SQL文字列を返却
	afGetSqlToukouSelectList = xSql
	
End Function


Function afGetSqlToukousyaName(vintKigyoKbn)
'************************************************************************
'*  関数名　　: function afGetSqlToukousyaName()
'*  版数　　　: 001
'*  機能概要　: 投稿者名称取得用のｲﾝﾗｲﾝﾃｰﾌﾞﾙのSQLを取得する
'*  引数　　　: vintKigyoKbn : 取得企業区分(0:全て 2:仕入先 3:企業 6:メーカー)
'*  戻り値　　: SQL文
'*  備考　　　:
'*  更新履歴　: 2009/08/31 Ver 001 版数を001とする  by 鈴木
'************************************************************************
	Dim xSql
	
	'企業店舗の区分が渡された場合、企業とみなす
	If vintKigyoKbn = 4 Then
		vintKigyoKbn = 3
	End If
	
	xSql = ""
	
	If (vintKigyoKbn = 0) Or (vintKigyoKbn = 2) Then
		xSql = xSql & "SELECT 2 AS 企業区分"
		xSql = xSql & "     , M_仕入先.仕入先CD AS 企業CD"
		xSql = xSql & "     , 0 AS 店舗CD"
		xSql = xSql & "     , M_仕入先.仕入先略称 AS 名称"
		xSql = xSql & "  FROM M_仕入先"
		xSql = xSql & " UNION "
		xSql = xSql & "SELECT 2 AS 企業区分"
		xSql = xSql & "     , M_仕入先.仕入先CD AS 企業CD"
		xSql = xSql & "     , M_仕入先営業所.営業所CD AS 店舗CD"
		xSql = xSql & "     , M_仕入先.仕入先略称 + M_仕入先営業所.営業所名称 AS 名称"
		xSql = xSql & "  FROM M_仕入先"
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_仕入先営業所"
		xSql = xSql & "    ON M_仕入先.仕入先CD = M_仕入先営業所.仕入先CD"
	End If
	If (vintKigyoKbn = 0) Then
		xSql = xSql & " UNION "
	End If
	If (vintKigyoKbn = 0) Or (vintKigyoKbn = 3) Then
		xSql = xSql & "SELECT 3 AS 企業区分"
		xSql = xSql & "     , M_企業.企業CD AS 企業CD"
		xSql = xSql & "     , M_店舗.店舗CD AS 店舗CD"
		xSql = xSql & "     , M_企業.企業略称 + M_店舗.店舗名称 AS 名称"
		xSql = xSql & "  FROM M_企業"
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_店舗"
		xSql = xSql & "    ON M_企業.企業CD = M_店舗.企業CD"
	End If
	If (vintKigyoKbn = 0) Then
		xSql = xSql & " UNION "
	End If
	If (vintKigyoKbn = 0) Or (vintKigyoKbn = 6) Then
		xSql = xSql & "SELECT 6 AS 企業区分"
		xSql = xSql & "     , M_ﾒｰｶｰ.ASPITﾒｰｶｰCD AS 企業CD"
		xSql = xSql & "     , 0 AS 店舗CD"
		xSql = xSql & "     , M_ﾒｰｶｰ.ﾒｰｶｰ名称 AS 名称"
		xSql = xSql & "  FROM M_ﾒｰｶｰ"
	End If
	
	'SQL文字列を返却
	afGetSqlToukousyaName = xSql
	
End Function

Function afCreateSQLMailContent(ByVal vlngUserType, ByVal vstrTargetKigyo, ByVal vstrTargetTenpo, ByVal vblnAllTargetFlg)
'************************************************************************
'*  関数名      : Function afCreateSQLMailContent()
'*  機能概要    : メール内容取得用SQL作成
'*  引数        : vlngUserType      : 1(企業) 2(仕入先)
'*              : vstrTargetKigyo   : 対象企業(or 仕入先)
'*              : vstrTargetTenpo   : 対象店舗(or 営業所)
'*              : vblnAllTargetFlg  : 全店舗(or 営業所)対象ﾌﾗｸﾞ True : 全て対象 False : 選択対象のみ
'*  備考        :
'*  更新履歴    : Rev 17.4.18  掲示板メール修正対応 by 力久
'************************************************************************
    Dim xSQL

    
    If vlngUserType = P_CON_USER_TYPE_KIGYO Then
    	xSql = xSql & " SELECT M_送信ﾒｰﾙ管理.企業CD "
		xSql = xSql & "      , M_送信ﾒｰﾙ管理.店舗CD "
		xSql = xSql & "      , M_送信ﾒｰﾙ管理.仕入先CD "
		xSql = xSql & "      , M_送信ﾒｰﾙ管理.営業所CD "
		xSql = xSql & "      , M_送信ﾒｰﾙｱﾄﾞﾚｽ管理.ﾒｰﾙｱﾄﾞﾚｽ "
		xSql = xSql & "      , M_仕入先.仕入先略称 "
		xSql = xSql & "      , CASE WHEN M_送信ﾒｰﾙ管理.営業所CD = 9999 THEN '全営業所' "
		xSql = xSql & "             WHEN M_送信ﾒｰﾙ管理.営業所CD = 0 THEN '' "
		xSql = xSql & "             ELSE M_仕入先営業所.営業所名称 END AS 営業所名称 "
		xSql = xSql & "   FROM M_送信ﾒｰﾙ管理 "
		xSql = xSql & "   LEFT JOIN M_仕入先 "
		xSql = xSql & "     ON M_仕入先.仕入先CD = M_送信ﾒｰﾙ管理.仕入先CD "
		xSql = xSql & "   LEFT JOIN M_仕入先営業所 "
		xSql = xSql & "     ON M_仕入先営業所.仕入先CD = M_仕入先.仕入先CD "
		xSql = xSql & "    AND M_仕入先営業所.営業所CD = M_送信ﾒｰﾙ管理.営業所CD "
		xSql = xSql & "   INNER JOIN M_送信ﾒｰﾙｱﾄﾞﾚｽ管理 "
		xSql = xSql & "     ON M_送信ﾒｰﾙｱﾄﾞﾚｽ管理.ﾒｰﾙｱﾄﾞﾚｽID = M_送信ﾒｰﾙ管理.ﾒｰﾙｱﾄﾞﾚｽID "
		xSql = xSql & "  WHERE M_送信ﾒｰﾙ管理.業務区分 = 1"
		xSql = xSql & "    AND M_送信ﾒｰﾙ管理.企業CD IN (0, " & Session("ComCd") & ") "
		xSql = xSql & "    AND M_送信ﾒｰﾙ管理.店舗CD IN (0, " & Session("BrcCd") & ") "
		xSql = xSql & "    AND M_送信ﾒｰﾙ管理.仕入先CD = " & vstrTargetKigyo
		xSql = xSql & "    AND M_送信ﾒｰﾙｱﾄﾞﾚｽ管理.ﾛｸﾞｲﾝ仕入先CD = " & vstrTargetKigyo
		If Not vblnAllTargetFlg Then
			xSql = xSql & " AND M_送信ﾒｰﾙ管理.営業所CD IN (" & vstrTargetTenpo & ", 9999) "
		End If
    Else
    	xSql = xSql & " SELECT M_送信ﾒｰﾙ管理.仕入先CD "
		xSql = xSql & "      , M_送信ﾒｰﾙ管理.営業所CD "
		xSql = xSql & "      , M_送信ﾒｰﾙ管理.企業CD "
		xSql = xSql & "      , M_送信ﾒｰﾙ管理.店舗CD "
		xSql = xSql & "      , M_送信ﾒｰﾙｱﾄﾞﾚｽ管理.ﾒｰﾙｱﾄﾞﾚｽ "
		xSql = xSql & "      , M_企業.企業略称 "
		xSql = xSql & "      , CASE WHEN M_送信ﾒｰﾙ管理.店舗CD = 0 THEN '全店舗' "
		xSql = xSql & "             ELSE M_店舗.店舗名称 END AS 店舗名称 "
		xSql = xSql & "   FROM M_送信ﾒｰﾙ管理 "
		xSql = xSql & "   LEFT JOIN M_企業 "
		xSql = xSql & "     ON M_企業.企業CD = M_送信ﾒｰﾙ管理.企業CD "
		xSql = xSql & "   LEFT JOIN M_店舗 "
		xSql = xSql & "     ON M_店舗.企業CD = M_企業.企業CD "
		xSql = xSql & "    AND M_店舗.店舗CD = M_送信ﾒｰﾙ管理.店舗CD "
		xSql = xSql & "   INNER JOIN M_送信ﾒｰﾙｱﾄﾞﾚｽ管理 "
		xSql = xSql & "     ON M_送信ﾒｰﾙｱﾄﾞﾚｽ管理.ﾒｰﾙｱﾄﾞﾚｽID = M_送信ﾒｰﾙ管理.ﾒｰﾙｱﾄﾞﾚｽID "
		xSql = xSql & "  WHERE M_送信ﾒｰﾙ管理.業務区分 = 1"
		xSql = xSql & "    AND M_送信ﾒｰﾙ管理.仕入先CD IN (0, " & Session("ComCd") & ") "
		xSql = xSql & "    AND M_送信ﾒｰﾙ管理.営業所CD IN (9999, " & Session("BrcCd") & ") "
		xSql = xSql & "    AND M_送信ﾒｰﾙ管理.企業CD = " & vstrTargetKigyo
		xSql = xSql & "    AND M_送信ﾒｰﾙｱﾄﾞﾚｽ管理.ﾛｸﾞｲﾝ企業CD = " & vstrTargetKigyo
		If Not vblnAllTargetFlg Then
			xSql = xSql & " AND M_送信ﾒｰﾙ管理.店舗CD IN (" & vstrTargetTenpo & ", 0) "
		End If
    End If


    afCreateSQLMailContent = xSql

End Function


'□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
'                             文字列操作
'□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□

Function afShiftLenB(vStr)
'************************************************************************
'*  関数名　　: function afShiftLenB()
'*  版数　　　: 001
'*  機能概要　: LenB関数のシフトJIS版
'*  引数　　　: vStr : 対象文字列
'*  戻り値　　: バイト数
'*  備考　　　:
'*  更新履歴　: 2009/08/31 Ver 001 版数を001とする  by 鈴木
'************************************************************************
	Dim xIdx
	Dim xAscCode
	Dim xLenCnt
	
	xLenCnt = 0
	
	'空文字の場合
	If Len(vStr) = 0 Then
		afShiftLenB = 0
		Exit Function
	End If
	
	For xIdx = 1 to Len(vStr)
		'Asc関数で文字コード取得
		xAscCode = Asc(Mid(vStr, xIdx, 1))
		
		'文字コードの長さを半角=2、全角=4(2以上)として判断
		If Len(Hex(xAscCode)) > 2 Then
			xLenCnt = xLenCnt + 2
		Else
			xLenCnt = xLenCnt + 1
		End If
	Next
	
	'結果返却
	afShiftLenB = xLenCnt
End Function


Function afShiftLeftB(xStr, xInt)
'************************************************************************
'*  関数名　　: function afShiftLeftB()
'*  版数　　　: 001
'*  機能概要　: LeftB関数のシフトJIS版
'*  引数　　　: vStr : 対象文字列
'*  引数　　　: xInt : 指定バイト数
'*  戻り値　　: 文字列
'*  備考　　　:
'*  更新履歴　: 2009/08/31 Ver 001 版数を001とする  by 鈴木
'************************************************************************
	Dim xIdx
	Dim xAscCode
	Dim xLenCnt
	Dim xstrLeft
	
	'初期化
	xLenCnt = 0
	xstrLeft = ""
	
	'空文字、0len指定の場合
	If (Len(xStr) = 0) Or (xInt = 0) Then
		afShiftLeftB = ""
		Exit Function
	End If

	For xIdx = 1 to Len(xStr)
		
		'Asc関数で文字コード取得
		xAscCode = Asc(Mid(xStr, xIdx, 1))
		
		'半角は文字コードの長さが2、全角は4(2以上)として判断
		If Len(Hex(xAscCode)) > 2 Then
			xLenCnt = xLenCnt + 2
		Else
			xLenCnt = xLenCnt + 1
		End If
		
		If xLenCnt > Cint(xInt) Then
			Exit For
		Else
			xstrLeft = xstrLeft + Mid(xStr, xIdx, 1)
		End If
	Next
	
	'結果返却
	afShiftLeftB = xstrLeft
End Function




'□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
'                             HTML作成
'□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□

Sub asAddHiddenSearchItem()
'************************************************************************
'*  関数名　　: Sub asAddHiddenSearchItem() 
'*  版数　　　: 001
'*  機能概要　: 検索条件持ち回り用のhidden項目をフォームに追加する
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/08/31 Ver 001 版数を001とする  by 鈴木
'************************************************************************
%>
	<INPUT type="hidden" name="hidSrcKeyWord"          value="<%= Request("hidSrcKeyWord")%>">
	<INPUT type="hidden" name="hidSrcKeyWordRdoAnd"    value="<%= Request("hidSrcKeyWordRdoAnd")%>">
	<INPUT type="hidden" name="hidSrcKeyWordChkTitle"  value="<%= Request("hidSrcKeyWordChkTitle")%>">
	<INPUT type="hidden" name="hidSrcKeyWordChkNaiyou" value="<%= Request("hidSrcKeyWordChkNaiyou")%>">
	<INPUT type="hidden" name="hidSrcKeyWordChkToukou" value="<%= Request("hidSrcKeyWordChkToukou")%>">
	<INPUT type="hidden" name="hidSrcFromYear"         value="<%= Request("hidSrcFromYear")%>">
	<INPUT type="hidden" name="hidSrcFromMonth"        value="<%= Request("hidSrcFromMonth")%>">
	<INPUT type="hidden" name="hidSrcFromDay"          value="<%= Request("hidSrcFromDay")%>">
	<INPUT type="hidden" name="hidSrcToYear"           value="<%= Request("hidSrcToYear")%>">
	<INPUT type="hidden" name="hidSrcToMonth"          value="<%= Request("hidSrcToMonth")%>">
	<INPUT type="hidden" name="hidSrcToDay"            value="<%= Request("hidSrcToDay")%>">
	<INPUT type="hidden" name="hidSrcChkImportant"     value="<%= Request("hidSrcChkImportant")%>">
	<INPUT type="hidden" name="hidSrcChkFile"          value="<%= Request("hidSrcChkFile")%>">
	<INPUT type="hidden" name="hidSrcChkUnread"        value="<%= Request("hidSrcChkUnread")%>">
	<INPUT type="hidden" name="hidSrcChkUnanswer"      value="<%= Request("hidSrcChkUnanswer")%>">
	<INPUT type="hidden" name="hidSrcChkWait"          value="<%= Request("hidSrcChkWait")%>">
	<INPUT type="hidden" name="hidSrcPrevSqlWhere"     value="<%= Request("hidSrcPrevSqlWhere")%>">
<%
End Sub



'□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
'                             文字列操作
'□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□

Sub asOutputDBErrLogBBS(vobjErr, vstrAspName, vstrMethodName, vstrSQL, vbProcid)
'************************************************************************
'*  関数名　　: Sub asOutputDBErrLogBBS()
'*  版数　　　: 001
'*  機能概要　: 掲示板のSQL実行エラー用にログ出力共通関数をラッピング
'*  引数　　　: vobjErr        : エラーオブジェク
'*      　　　: vstrAspName    : エラー発生ASP名
'*      　　　: vstrMethodName : エラー発生関数名
'*      　　　: vstrSQL        : SQL文字列
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/08/31 Ver 001 版数を001とする  by 鈴木
'*  更新履歴　: Rev 13.2.22 PROCIDの値をSESSIONを使わずhiddenで対応 by 渡邉
'************************************************************************
	Call csOutputLogTxt(vobjErr.number, vstrMethodName & "(" & vstrAspName & "):" & vobjErr.Description & "【SQL】" & vstrSQL, "Error", vbProcid)
End Sub

Sub asOutputDBConnectErrLogBBS(vstrAspName, vstrMethodName, vbProcid)
'************************************************************************
'*  関数名　　: Sub asOutputDBConnectErrLogBBS()
'*  版数　　　: 001
'*  機能概要　: 掲示板のDB接続エラー用にログ出力共通関数をラッピング
'*  引数　　　: vstrAspName    : エラー発生ASP名
'*      　　　: vstrMethodName : エラー発生関数名
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/08/31 Ver 001 版数を001とする  by 鈴木
'*  更新履歴　: Rev 13.2.22 PROCIDの値をSESSIONを使わずhiddenで対応 by 渡邉
'************************************************************************
	Call csOutputLogTxt(0, vstrMethodName & "(" & vstrAspName & ")" & ":データベース接続エラー[" &  err.Description & "]", "Error", vbProcid)
End Sub

%>


<%
'□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
'                             メール送信
'□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
%>

<%
Function afMakeMailSubject(vKigyoName, vTenpoName, vToukouText, vJuuyou)
'************************************************************************
'*  関数名　　: Function afMakeMailSubject()
'*  機能概要　: メール件名作成
'*  引数　　　: vKigyoName  : 企業略称
'*  　　　　　: vTenpoName  : 店舗名称
'*  　　　　　: vToukouText : 投稿種類[新規投稿/修正投稿/新規回答/修正回答]
'*  　　　　　: vJuuyou     : 重要チェック[0:無し/1:有り]
'*  戻り値　　: 作成後件名
'*  備考　　　: 
'*  更新履歴　: Rev 12.10.9 新規作成 by 神田
'************************************************************************
Dim xSubject	'件名

	'***** 件名 *****
	xSubject = ""
	If CStr(vJuuyou) = "1" Then
		xSubject = xSubject & "【重要】"
	End If
	xSubject = xSubject & "【ASPIT掲示板】"
	xSubject = xSubject & vKigyoName
	xSubject = xSubject & "　"
	xSubject = xSubject & vTenpoName
	xSubject = xSubject & "からの投稿"
	xSubject = xSubject & "("
	xSubject = xSubject & vToukouText
	xSubject = xSubject & ")"

	afMakeMailSubject = xSubject

End Function
%>

<%
Function afMakeMailBody(vToukouKbn, vTitle, vNaiyou, vKaitou, vKaitouDate, vTenp, vKikan, vToukouDate)
'************************************************************************
'*  関数名　　: Function afMakeMailBody()
'*  機能概要　: メール本文作成
'*  引数　　　: vToukouKbn  : 投稿区分[0:投稿/1:回答]
'*  　　　　　: vTitle      : タイトル
'*  　　　　　: vNaiyou     : 内容
'*  　　　　　: vKaitou     : 回答要求[0:無し/1:有り]
'*  　　　　　: vKaitouDate : 回答期限[yyyy年mm月dd日]
'*  　　　　　: vTenp       : 添付ファイル[0:無し/1:有り]
'*  　　　　　: vKikan      : 掲載期間[yyyy年mm月dd日～yyyy年mm月dd日]
'*  　　　　　: vToukouDate : 投稿日時
'*  戻り値　　: 作成後本文
'*  備考　　　: 
'*  更新履歴　: Rev 12.10.9 新規作成 by 神田
'************************************************************************
Dim xBody	'本文


	'***** 本文 *****
	xBody = ""
	xBody = xBody & "■タイトル" & vbCrLf
	xBody = xBody & "　" & vTitle & vbCrLf
	xBody = xBody & vbCrLf
	xBody = xBody & "■内容" & vbCrLf
	xBody = xBody & "　" & vNaiyou & vbCrLf
	xBody = xBody & vbCrLf
	xBody = xBody & "■回答要求" & vbCrLf
	xBody = xBody & "　"
	If CStr(vKaitou) = "1" Then
		xBody = xBody & "有り"
		If CStr(vToukouKbn) <> "1" Then
			If CStr(vKaitouDate) = "" Then
				xBody = xBody & " (回答期限：指定無し)" & vbCrLf
			Else
				xBody = xBody & " (回答期限：" & vKaitouDate & ")" & vbCrLf
			End If
		End If
	Else
		xBody = xBody & "無し" & vbCrLf
	End If
	xBody = xBody & vbCrLf
	xBody = xBody & "■添付ファイル" & vbCrLf
	xBody = xBody & "　"
	If CStr(vTenp) = "1" Then
		xBody = xBody & "有り" & vbCrLf
	Else
		xBody = xBody & "無し" & vbCrLf
	End If
	xBody = xBody & vbCrLf
	If CStr(vToukouKbn) <> "1" Then
		xBody = xBody & "■掲載期間" & vbCrLf
		xBody = xBody & "　" & vKikan & vbCrLf
		xBody = xBody & vbCrLf
	End If
	If CStr(vToukouKbn) <> "1" Then
		xBody = xBody & "■投稿日時" & vbCrLf
	Else
		xBody = xBody & "■回答日時" & vbCrLf
	End If
	xBody = xBody & "　" & vToukouDate & vbCrLf


	afMakeMailBody = xBody

End Function
%>

<%
Function afSendMail(vMailSendAddress, vSubject, vBody)
'************************************************************************
'*  関数名　　: Function afSendMail()
'*  機能概要　: 投稿内容メール送信処理
'*  引数　　　: vMailSendAddress : 送信先メールアドレス
'*  　　　　　: vSubject         : 件名
'*  　　　　　: vBody            : 本文
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 12.10.9 新規作成 by 神田
'************************************************************************
Dim objBASP
Dim xFrom_Mail
Dim xRply_To
Dim xMailSign
Dim xBodyText
Dim xResult

On Error Resume Next

	afSendMail = False


	'////// ①メール送信元をセット //////
	xFrom_Mail = "<" & MAIL_ADDRESS_FROM & ">"
	xRply_To   = "<" & MAIL_ADDRESS_FROM & ">"

	'////// ②メール送信処理 //////
	
	'署名の設定
	xMailSign = ""
	xMailSign = xMailSign & "ご利用ありがとうございました" & vbCrLf
	xMailSign = xMailSign & "*********************************************************" & vbCrLf
	'xMailSign = xMailSign & "** 株式会社ＡＳＰＩＴ" & vbCrLf
	'xMailSign = xMailSign & "** 問合せURL : https://faspi824.securesites.net/contact/" & vbCrLf
	xMailSign = xMailSign & "** お問い合わせにつきましては、" & vbCrLf
	xMailSign = xMailSign & "** 株式会社アスピット" & vbCrLf
	xMailSign = xMailSign & "** aspit.ml@f-aspit.com　までお問い合わせ下さい" & vbCrLf
	xMailSign = xMailSign & "*********************************************************" & vbCrLf
	
	xBodyText = ""
	xBodyText = xBodyText & vBody
	xBodyText = xBodyText & vbCrLf
	xBodyText = xBodyText & vbCrLf
	xBodyText = xBodyText & xMailSign

	Set objBASP = Server.CreateObject("BASP21")
	xResult = objBASP.SendMail(MAIL_SV_ADDRESS, vMailSendAddress & vbTab & "reply-to" & vbTab & xRply_To, xFrom_Mail, vSubject, xBodyText,"")
	If CStr(xResult) <> "" Then
		'エラー ※エラーログは各処理にて記載するように。
		Exit Function
	End If
	Set objBASP = Nothing


	afSendMail = True

End Function
%>
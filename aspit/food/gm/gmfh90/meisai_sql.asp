<%
'************************************************************************
'* ファイル名   : meisai_sql.asp
'* 機能概要     : 明細画面のDBアクセス処理（更新処理含む）
'* 備考         :
'* 更新履歴     : 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'*              : 2011/09/15 Rev 11.9.15 入力項目に賞味期限ｾｯﾄﾌﾗｸﾞを追加 by 酒匂
'*              : Rev 13.10.30 食材の途中で明細が改行する かつ 新規に管理対象とする場合に不正データが登録されるバグ修正 by 鈴木
'*　　　　		: Rev 14.10.30 食材単位の場合、卸在庫を使用する企業分の食材のみ表示するように修正 by 土井
'************************************************************************

Function afGetMeisaiList(ByRef rListTbl(), ByRef rListCnt, ByRef rResultFlg)
'************************************************************************
'*	関数名			: Function afGetMeisaiList
'*	版数			: 001
'*	機能概要		: 明細リスト取得処理
'*	引数			: ByRef rListTbl：明細リストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*					: ByRef rResultFlg：検索結果フラグ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'*	更新履歴		: 2011/09/15 Rev 11.9.15 入力項目に賞味期限ｾｯﾄﾌﾗｸﾞを追加 by 酒匂
'************************************************************************
	
	afGetMeisaiList = False
	
	If agblnDummyMode Then
		'ダミーデータ
		Erase rListTbl
		Dim xIdx
		For xIdx = 0 To 15 - 1
			Redim Preserve rListTbl(20,xIdx)
			rListTbl(P_CON_MEISAI_COL_SESSIONID, xIdx) = "12345678901234567890"
			rListTbl(P_CON_MEISAI_COL_CREATE_DATE, xIdx) = cfSetDatetime()
			rListTbl(P_CON_MEISAI_COL_GYOSHA_CD, xIdx) = 12345678
			rListTbl(P_CON_MEISAI_COL_GYO_SYOKUZAI_CD, xIdx) = "GYO0123456789"
			rListTbl(P_CON_MEISAI_COL_KIGYO_CD, xIdx) = 12345678
			rListTbl(P_CON_MEISAI_COL_KI_SYOKUZAI_CD, xIdx) = "KIG0123456789"
			rListTbl(P_CON_MEISAI_COL_GYO_SYOKUZAI_NM, xIdx) = "業者食材○○麺"
			rListTbl(P_CON_MEISAI_COL_KI_SYOKUZAI_NM, xIdx) = "企業食材○○麺"
			rListTbl(P_CON_MEISAI_COL_KIGYO_NM, xIdx) = "企業名称"
			rListTbl(P_CON_MEISAI_COL_KIKAKU, xIdx) = "15玉"
			rListTbl(P_CON_MEISAI_COL_HACCHU_TANI, xIdx) = "発個個個"
			rListTbl(P_CON_MEISAI_COL_TANKA_TANI, xIdx) = "単ケース"
			rListTbl(P_CON_MEISAI_COL_ZAI_KANRI_KBN_1, xIdx) = 1
			rListTbl(P_CON_MEISAI_COL_ZAI_KANRI_KBN_2, xIdx) = 2
			rListTbl(P_CON_MEISAI_COL_TOKUBAI_KBN, xIdx) = 0
			rListTbl(P_CON_MEISAI_COL_ZAI_KANRI_TANI, xIdx) = 0
			rListTbl(P_CON_MEISAI_COL_ZAI_KIKAN_F, xIdx) = "0000/00/00"
			rListTbl(P_CON_MEISAI_COL_ZAI_KIKAN_T, xIdx) = "9999/99/99"
			rListTbl(P_CON_MEISAI_COL_SYOMI_KIKAN, xIdx) = NULL
			rListTbl(P_CON_MEISAI_COL_SYUKKA_KIGEN, xIdx) = NULL
			rListTbl(P_CON_MEISAI_COL_KEIKOKU_SU, xIdx) = NULL
			rListTbl(P_CON_MEISAI_COL_KANRI_TAISHO_KBN, xIdx) = 0
		Next
		rListCnt = 150
		rResultFlg = BUTTON_NEXT
		afGetMeisaiList = True
		Exit Function
	End If
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " SESSIONID"
	xStr = xStr & ", 作成日時"
	xStr = xStr & ", 業者CD"
	xStr = xStr & ", 業者食材CD"
	xStr = xStr & ", 企業CD"
	xStr = xStr & ", 企業食材CD"
	xStr = xStr & ", 業者食材名称"
	xStr = xStr & ", 企業食材名称"
	xStr = xStr & ", 企業名称"
	xStr = xStr & ", 規格"
	xStr = xStr & ", 発注単位"
	xStr = xStr & ", 単価単位"
	xStr = xStr & ", 在庫管理区分1"
	xStr = xStr & ", 在庫管理区分2"
	xStr = xStr & ", 特売区分"
	xStr = xStr & ", 在庫管理単位"
	xStr = xStr & ", 在庫管理期間開始日"
	xStr = xStr & ", 在庫管理期間終了日"
	xStr = xStr & ", 賞味期間"
	xStr = xStr & ", 出荷可能期限"
	xStr = xStr & ", 警告数"
	xStr = xStr & ", 管理対象区分"
''add-str Rev 11.9.15
	xStr = xStr & ", 賞味期限ｾｯﾄﾌﾗｸﾞ"
''add-end Rev 11.9.15		
	xStr = xStr & " FROM"
	xStr = xStr & "  WM_食材在庫情報_卸"
	xStr = xStr & " WHERE"
	xStr = xStr & "  SESSIONID = '" & agstrSessionID & "'"
	xStr = xStr & " AND"
	xStr = xStr & "  作成日時 = '" & agstrCreateDate & "'"
	If afIsKigyoLogin() Then
		xStr = xStr & " ORDER BY 企業食材CD"
	Else
		xStr = xStr & " ORDER BY 業者食材CD"
	End If
	If agblnDegugMode Then Call csOutputLogTxt(err.number, "afGetMeisaiList(meisai_sql.asp):【SQL】" & xStr, "Debug","gmfh90")
	
	'明細リスト取得
	rResultFlg = cfMkSearchTbl(xStr, agintPageHoukou, agintHyojiKensu, agintRcdNumber, rListCnt, rListTbl, false)
	
	If rResultFlg = SQL_NG Then
		'DBエラー発生時
		agintError = P_CON_ERR_DATABASE_ERROR
		agstrErrorDetail = "afGetMeisaiList(meisai_sql.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, agstrErrorDetail, "Error","gmfh90")
		Exit Function
	End If
	
	Select Case rResultFlg
	Case SQL_DATA_NONE
		'データ無し
		agstrShowMessage = "検索データはありませんでした"
	Case SQL_DATA_DEL
		'他ユーザからのデータ削除時
		agstrShowMessage = "ユーザによりデータが削除されています。<br>検索をやり直してください。"
	Case Else
		'明細表示
		agstrShowMessage = ""
	End Select
	
	afGetMeisaiList = True
	
End Function

Function afCreateWorkMeisai()
'************************************************************************
'*	関数名			: Function afCreateWorkMeisai
'*	版数			: 001
'*	機能概要		: 初回検索時のワーク作成
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'*	更新履歴		: 2011/09/15 Rev 11.9.15 入力項目に賞味期限ｾｯﾄﾌﾗｸﾞを追加 by 酒匂
'*	　　　　		: Rev 14.10.30 食材単位の場合、卸在庫を使用する企業分の食材のみ表示するように修正 by 土井
'************************************************************************
Dim xCount
	
	afCreateWorkMeisai = False
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afCreateWorkMeisai = True
		Exit Function
	End If
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	objConn.Begintrans
	
	'SQL文
	xStr = "INSERT INTO [WM_食材在庫情報_卸]"
	xStr = xStr & "([SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[業者CD]"
	xStr = xStr & ",[業者食材CD]"
	xStr = xStr & ",[企業CD]"
	xStr = xStr & ",[企業食材CD]"
	xStr = xStr & ",[業者食材名称]"
	xStr = xStr & ",[企業食材名称]"
	xStr = xStr & ",[企業名称]"
	xStr = xStr & ",[規格]"
	xStr = xStr & ",[発注単位]"
	xStr = xStr & ",[単価単位]"
	xStr = xStr & ",[在庫管理区分1]"
	xStr = xStr & ",[在庫管理区分2]"
	xStr = xStr & ",[特売区分]"
	xStr = xStr & ",[在庫管理単位]"
	xStr = xStr & ",[在庫管理期間開始日]"
	xStr = xStr & ",[在庫管理期間終了日]"
	xStr = xStr & ",[賞味期間]"
	xStr = xStr & ",[出荷可能期限]"
	xStr = xStr & ",[警告数]"
	xStr = xStr & ",[管理対象区分]"
''add-str Rev 11.9.15
	xStr = xStr & ",[賞味期限ｾｯﾄﾌﾗｸﾞ])"
''add-end Rev 11.9.15	
	If afIsKigyoLogin() Then
		'SELECT句(企業)
		xStr = xStr & " SELECT"
		xStr = xStr & "  '" & agstrSessionID & "' AS SESSIONID"
		xStr = xStr & ", '" & agstrCreateDate & "' AS 作成日時"
		xStr = xStr & ", M_業者企業食材.業者CD AS 業者CD"
		xStr = xStr & ", M_業者企業食材.業者食材CD AS 業者食材CD"
		xStr = xStr & ", M_業者企業食材.企業CD AS 企業CD"
		xStr = xStr & ", M_業者企業食材.企業食材CD AS 企業食材CD"
		xStr = xStr & ", M_業者企業食材.業者食材名称 AS 業者食材名称"
		xStr = xStr & ", M_企業食材.企業食材名称 AS 企業食材名称"
		xStr = xStr & ", M_企業.企業略称 AS 企業名称"
		xStr = xStr & ", M_業者企業食材.規格 AS 規格"
		xStr = xStr & ", M_発注単位.単位名称 AS 発注単位"
		xStr = xStr & ", M_単価単位.単位名称 AS 単価単位"
		xStr = xStr & ", 1 AS 在庫管理区分1"
		xStr = xStr & ", 1 AS 在庫管理区分2"
		xStr = xStr & ", 0 AS 特売区分"
		xStr = xStr & ", ISNULL(M_食材在庫情報_卸.在庫管理単位, 0) AS 在庫管理単位"
		xStr = xStr & ", M_食材在庫情報_卸.在庫管理期間開始日 AS 在庫管理期間開始日"
		xStr = xStr & ", M_食材在庫情報_卸.在庫管理期間終了日 AS 在庫管理期間終了日"
		xStr = xStr & ", M_食材在庫情報_卸.賞味期間 AS 賞味期間"
		xStr = xStr & ", M_食材在庫情報_卸.出荷可能期限 AS 出荷可能期限"
		xStr = xStr & ", M_食材在庫情報_卸.警告数 AS 警告数"
		xStr = xStr & ", (CASE M_食材在庫情報_卸.在庫管理区分1 WHEN 1 THEN 1 WHEN 2 THEN 1 ELSE 0 END) AS 管理対象区分"
''add-str Rev 11.9.15
		xStr = xStr & ", isnull(M_食材在庫情報_卸.賞味期限ｾｯﾄﾌﾗｸﾞ,0) as 賞味期限ｾｯﾄﾌﾗｸﾞ"
''add-end Rev 11.9.15
	Else
		'SELECT句(仕入先)
		xStr = xStr & " SELECT"
		xStr = xStr & "  '" & agstrSessionID & "' AS SESSIONID"
		xStr = xStr & ", '" & agstrCreateDate & "' AS 作成日時"
		xStr = xStr & ", M_業者企業食材.業者CD AS 業者CD"
		xStr = xStr & ", M_業者企業食材.業者食材CD AS 業者食材CD"
		xStr = xStr & ", M_業者企業食材.企業CD AS 企業CD"
		xStr = xStr & ", M_業者企業食材.企業食材CD AS 企業食材CD"
		xStr = xStr & ", M_業者企業食材.業者食材名称 AS 業者食材名称"
		xStr = xStr & ", M_業者企業食材.企業食材名称 AS 企業食材名称"
		xStr = xStr & ", M_企業.企業略称 AS 企業名称"
		xStr = xStr & ", M_業者企業食材.規格 AS 規格"
		xStr = xStr & ", M_発注単位.単位名称 AS 発注単位"
		xStr = xStr & ", M_単価単位.単位名称 AS 単価単位"
		If agintControlTani = P_CON_KANRI_TANI_KIGYO Then
			xStr = xStr & ", ISNULL(M_食材在庫情報_卸.在庫管理区分1, 1) AS 在庫管理区分1"
		Else
			xStr = xStr & ", ISNULL(M_食材在庫情報_卸.在庫管理区分1, 2) AS 在庫管理区分1"
		End If
		xStr = xStr & ", ISNULL(M_食材在庫情報_卸.在庫管理区分2, 1) AS 在庫管理区分2"
		xStr = xStr & ", ISNULL(M_食材在庫情報_卸.特売区分, 0) AS 特売区分"
		xStr = xStr & ", ISNULL(M_食材在庫情報_卸.在庫管理単位, 0) AS 在庫管理単位"
		xStr = xStr & ", M_食材在庫情報_卸.在庫管理期間開始日 AS 在庫管理期間開始日"
		xStr = xStr & ", M_食材在庫情報_卸.在庫管理期間終了日 AS 在庫管理期間終了日"
		xStr = xStr & ", M_食材在庫情報_卸.賞味期間 AS 賞味期間"
		xStr = xStr & ", M_食材在庫情報_卸.出荷可能期限 AS 出荷可能期限"
		xStr = xStr & ", M_食材在庫情報_卸.警告数 AS 警告数"
		xStr = xStr & ", (CASE M_食材在庫情報_卸.在庫管理区分1 WHEN 1 THEN 1 WHEN 2 THEN 1 ELSE 0 END) AS 管理対象区分"
''add-str Rev 11.9.15
		xStr = xStr & ", isnull(M_食材在庫情報_卸.賞味期限ｾｯﾄﾌﾗｸﾞ,0) as 賞味期限ｾｯﾄﾌﾗｸﾞ"
''add-end Rev 11.9.15	
	End If
	'FROM句
	xStr = xStr & " FROM"
	xStr = xStr & "  M_業者企業食材"
	If afIsKigyoLogin() Then
		xStr = xStr & " INNER JOIN M_企業食材"
		xStr = xStr & " ON  M_企業食材.企業CD = M_業者企業食材.企業CD"
		xStr = xStr & " AND M_企業食材.企業食材CD = M_業者企業食材.企業食材CD"
		xStr = xStr & " INNER JOIN M_取引設定"
		xStr = xStr & "  ON M_取引設定.企業CD = M_業者企業食材.企業CD"
		xStr = xStr & " AND M_取引設定.仕入先CD = M_業者企業食材.業者CD"
		xStr = xStr & " AND M_取引設定.卸在庫管理使用区分 = 1"
	Else
		If agintControlTani = P_CON_KANRI_TANI_KIGYO Then
			xStr = xStr & " INNER JOIN M_取引設定"
			xStr = xStr & "  ON M_取引設定.企業CD = M_業者企業食材.企業CD"
			xStr = xStr & " AND M_取引設定.仕入先CD = M_業者企業食材.業者CD"
			xStr = xStr & " AND M_取引設定.卸在庫管理使用区分 = 1"
		End If
	End If
	xStr = xStr & " LEFT JOIN"
	xStr = xStr & "  M_食材在庫情報_卸"
	xStr = xStr & " ON"
	xStr = xStr & "     M_食材在庫情報_卸.業者CD = M_業者企業食材.業者CD"
	xStr = xStr & " AND M_食材在庫情報_卸.業者食材CD = M_業者企業食材.業者食材CD"
	xStr = xStr & " AND M_食材在庫情報_卸.企業CD = M_業者企業食材.企業CD"
	xStr = xStr & " LEFT JOIN"
	xStr = xStr & "  M_企業"
	xStr = xStr & " ON"
	xStr = xStr & "  M_企業.企業CD = M_業者企業食材.企業CD"
	xStr = xStr & " LEFT JOIN"
	xStr = xStr & "  M_単位 AS M_単価単位"
	xStr = xStr & " ON"
	xStr = xStr & "  M_単価単位.単位CD = M_業者企業食材.単価単位"
	xStr = xStr & " LEFT JOIN"
	xStr = xStr & "  M_単位 AS M_発注単位"
	xStr = xStr & " ON"
	xStr = xStr & "  M_発注単位.単位CD = M_業者企業食材.発注単位"
	If afIsKigyoLogin() Then
		'WHERE句(企業)
		xStr = xStr & " WHERE"
		xStr = xStr & "     M_業者企業食材.企業CD = " & Session("WK_ComCD")
		If agstrShiiresakiCd <> "NOSELECT" Then
			xStr = xStr & " AND M_業者企業食材.業者CD = " & agstrShiiresakiCd
		End If
		If agstrUpdateDate <> "/0/0" Then
			xStr = xStr & " AND ISNULL(M_業者企業食材.企業反映日付, '9999/99/99') >= '" & agstrUpdateDate & "'"
		End If
		If agstrSyokuzaiCodeFrom <> "" Then
			xStr = xStr & " AND M_業者企業食材.企業食材CD >= '" & agstrSyokuzaiCodeFrom & "'"
		End If
		If agstrSyokuzaiCodeTo <> "" Then
			xStr = xStr & " AND M_業者企業食材.企業食材CD <= '" & agstrSyokuzaiCodeTo & "'"
		End If
		If agstrSyokuzaiName <> "" Then
			xStr = xStr & " AND M_業者企業食材.企業食材名称 LIKE '%" & agstrSyokuzaiName & "%'"
		End If
		xStr = xStr & " AND (M_食材在庫情報_卸.在庫管理区分2 = 1 OR M_食材在庫情報_卸.在庫管理区分2 IS NULL OR M_食材在庫情報_卸.在庫管理区分1 = 0)"
	Else
		'WHERE句(仕入先)
		xStr = xStr & " WHERE"
		xStr = xStr & "     M_業者企業食材.業者CD = " & Session("WK_ComCD")
		If agintControlTani = P_CON_KANRI_TANI_KIGYO And agstrKigyoCd <> "NOSELECT" Then
			xStr = xStr & " AND M_業者企業食材.企業CD = " & agstrKigyoCd
		End If
		If agintControlTani = P_CON_KANRI_TANI_SYOKUZAI Then
			'食材単位の場合、卸在庫管理を使用する企業分のみ取得する
			xStr = xStr & " AND M_業者企業食材.企業CD IN (SELECT 企業CD FROM M_取引設定 WHERE 仕入先CD = " & Session("WK_ComCD") & " AND 卸在庫管理使用区分 = 1) "
		End If	
		If agstrUpdateDate <> "/0/0" Then
			If agintControlTani = P_CON_KANRI_TANI_KIGYO Then
				xStr = xStr & " AND ISNULL(M_業者企業食材.修正日付, M_業者企業食材.登録日付) >= '" & agstrUpdateDate & "'"
			Else
				xStr = xStr & " AND EXISTS (SELECT 'X' FROM M_業者企業食材 G"
				xStr = xStr & " WHERE G.業者CD = M_業者企業食材.業者CD AND G.業者食材CD = M_業者企業食材.業者食材CD"
				xStr = xStr & " AND ISNULL(G.修正日付, G.登録日付) >= '" & agstrUpdateDate & "')"
			End If
		End If
		If agstrSyokuzaiCodeFrom <> "" Then
			xStr = xStr & " AND M_業者企業食材.業者食材CD >= '" & agstrSyokuzaiCodeFrom & "'"
		End If
		If agstrSyokuzaiCodeTo <> "" Then
			xStr = xStr & " AND M_業者企業食材.業者食材CD <= '" & agstrSyokuzaiCodeTo & "'"
		End If
		If agstrSyokuzaiName <> "" Then
			xStr = xStr & " AND M_業者企業食材.業者食材名称 LIKE '%" & agstrSyokuzaiName & "%'"
		End If
	End If
	If agstrDaibunruiCd <> "" And agstrDaibunruiCd <> "NOSELECT" Then
		If afIsKigyoLogin() Then
			xStr = xStr & " AND M_企業食材.大分類CD = " & agstrDaibunruiCd
		Else
			xStr = xStr & " AND M_業者企業食材.大分類CD = " & agstrDaibunruiCd
		End If
	End If
	If agintControlTani = P_CON_KANRI_TANI_KIGYO Then
		'企業単位
		xStr = xStr & " AND NOT EXISTS (SELECT 'X' FROM M_食材在庫情報_卸 A"
		xStr = xStr & " WHERE A.業者CD = M_業者企業食材.業者CD AND A.業者食材CD = M_業者企業食材.業者食材CD AND A.在庫管理区分1 = 2)"
		Select Case agintZaikoKanriTaisho
		Case P_CON_ZAIKO_KANRI_TAISHO_YES
			xStr = xStr & " AND M_食材在庫情報_卸.業者CD IS NOT NULL AND M_食材在庫情報_卸.在庫管理区分1 <> 0"
		Case P_CON_ZAIKO_KANRI_TAISHO_NO
			xStr = xStr & " AND (M_食材在庫情報_卸.業者CD IS NULL OR M_食材在庫情報_卸.在庫管理区分1 = 0)"
		End Select
		Select Case agintKeikokuNum
		Case P_CON_KEIKOKU_NUM_INPUT
			xStr = xStr & " AND M_食材在庫情報_卸.警告数 > 0"
		Case P_CON_KEIKOKU_NUM_ZERO
			xStr = xStr & " AND (M_食材在庫情報_卸.警告数 = 0 OR M_食材在庫情報_卸.警告数 IS NULL)"
		End Select
	Else
		'食材単位
		Select Case agintZaikoKanriTaisho
		Case P_CON_ZAIKO_KANRI_TAISHO_ALL
			xStr = xStr & " AND NOT EXISTS (SELECT 'X' FROM M_食材在庫情報_卸 A"
			xStr = xStr & " WHERE A.業者CD = M_業者企業食材.業者CD AND A.業者食材CD = M_業者企業食材.業者食材CD AND A.在庫管理区分1 = 1)"
		Case P_CON_ZAIKO_KANRI_TAISHO_YES
			xStr = xStr & " AND EXISTS (SELECT 'X' FROM M_食材在庫情報_卸 A"
			xStr = xStr & " WHERE A.業者CD = M_業者企業食材.業者CD AND A.業者食材CD = M_業者企業食材.業者食材CD AND A.在庫管理区分1 = 2)"
		Case P_CON_ZAIKO_KANRI_TAISHO_NO
			xStr = xStr & " AND NOT EXISTS (SELECT 'X' FROM M_食材在庫情報_卸 A"
			xStr = xStr & " WHERE A.業者CD = M_業者企業食材.業者CD AND A.業者食材CD = M_業者企業食材.業者食材CD AND A.在庫管理区分1 <> 0)"
		End Select
		Select Case agintKeikokuNum
		Case P_CON_KEIKOKU_NUM_INPUT
			xStr = xStr & " AND EXISTS (SELECT 'X' FROM M_食材在庫情報_卸 B"
			xStr = xStr & " WHERE B.業者CD = M_業者企業食材.業者CD AND B.業者食材CD = M_業者企業食材.業者食材CD AND B.警告数 > 0)"
		Case P_CON_KEIKOKU_NUM_ZERO
			xStr = xStr & " AND NOT EXISTS (SELECT 'X' FROM M_食材在庫情報_卸 B"
			xStr = xStr & " WHERE B.業者CD = M_業者企業食材.業者CD AND B.業者食材CD = M_業者企業食材.業者食材CD AND B.警告数 > 0)"
		End Select
	End If
	If agblnDegugMode Then Call csOutputLogTxt(err.number, "afCreateWorkMeisai(meisai_sql.asp):【SQL】" & xStr, "Debug","gmfh90")
	
	'INSERT実行
	xCount = 0
	objConn.execute xStr, xCount
	
	If err<>0 Then
		objConn.RollbackTrans
		'DBエラー発生時
		agintError = P_CON_ERR_CREATE_WORK
		agstrShowMessage = "データ取得に失敗しました"
		agstrErrorDetail = "afCreateWorkMeisai(meisai_sql.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, agstrErrorDetail, "Error","gmfh90")
		Exit Function
	End If
	
	If xCount = 0 Then
		objConn.CommitTrans
		agstrShowMessage = "検索データはありませんでした"
		Exit Function
	End If
	
	If agintControlTani = P_CON_KANRI_TANI_SYOKUZAI Then
		'食材単位の場合、さらにヘッダ行を追加作成
		xStr = "INSERT INTO [WM_食材在庫情報_卸]"
		xStr = xStr & "([SESSIONID]"
		xStr = xStr & ",[作成日時]"
		xStr = xStr & ",[業者CD]"
		xStr = xStr & ",[業者食材CD]"
		xStr = xStr & ",[企業CD]"
		xStr = xStr & ",[企業食材CD]"
		xStr = xStr & ",[業者食材名称]"
		xStr = xStr & ",[企業食材名称]"
		xStr = xStr & ",[企業名称]"
		xStr = xStr & ",[規格]"
		xStr = xStr & ",[発注単位]"
		xStr = xStr & ",[単価単位]"
		xStr = xStr & ",[在庫管理区分1]"
		xStr = xStr & ",[在庫管理区分2]"
		xStr = xStr & ",[特売区分]"
		xStr = xStr & ",[在庫管理単位]"
		xStr = xStr & ",[在庫管理期間開始日]"
		xStr = xStr & ",[在庫管理期間終了日]"
		xStr = xStr & ",[賞味期間]"
		xStr = xStr & ",[出荷可能期限]"
		xStr = xStr & ",[警告数]"
		xStr = xStr & ",[管理対象区分]"
''add-str Rev 11.9.15
		xStr = xStr & ",[賞味期限ｾｯﾄﾌﾗｸﾞ])"
''add-end Rev 11.9.15
		xStr = xStr & " "
		xStr = xStr & "SELECT"
		xStr = xStr & " [SESSIONID]"
		xStr = xStr & ",[作成日時]"
		xStr = xStr & ",[業者CD]"
		xStr = xStr & ",[業者食材CD]"
		xStr = xStr & ",0 AS 企業CD"
		xStr = xStr & ",0 AS 企業食材CD"
		xStr = xStr & ",[業者食材名称]"
		xStr = xStr & ",'' AS 企業食材名称"
		xStr = xStr & ",'食材単位' AS 企業名称"
		xStr = xStr & ",[規格]"
		xStr = xStr & ",[発注単位]"
		xStr = xStr & ",[単価単位]"
		xStr = xStr & ",2 AS 在庫管理区分1"
		xStr = xStr & ",[在庫管理区分2]"
		xStr = xStr & ",[特売区分]"
		xStr = xStr & ",[在庫管理単位]"
		xStr = xStr & ",[在庫管理期間開始日]"
		xStr = xStr & ",[在庫管理期間終了日]"
		xStr = xStr & ",[賞味期間]"
		xStr = xStr & ",[出荷可能期限]"
		xStr = xStr & ",[警告数]"
		xStr = xStr & ",1 AS 管理対象区分"
''add-str Rev 11.9.15
		xStr = xStr & ",[賞味期限ｾｯﾄﾌﾗｸﾞ]"
''add-end Rev 11.9.15		
		xStr = xStr & " FROM ("
		xStr = xStr & " SELECT"
		xStr = xStr & " DENSE_RANK() OVER (PARTITION BY [業者CD],[業者食材CD] ORDER BY [管理対象区分] DESC,[企業CD]) AS DENSE_RANK"
		xStr = xStr & ",[SESSIONID],[作成日時]"
		xStr = xStr & ",[業者CD],[業者食材CD],[企業CD],[企業食材CD],[業者食材名称],[企業食材名称],[企業名称],[規格],[発注単位],[単価単位]"
		xStr = xStr & ",[在庫管理区分1],[在庫管理区分2],[特売区分],[在庫管理単位],[在庫管理期間開始日],[在庫管理期間終了日]"
		xStr = xStr & ",[賞味期間],[出荷可能期限],[警告数],[管理対象区分]"
''add-str Rev 11.9.15
		xStr = xStr & ",[賞味期限ｾｯﾄﾌﾗｸﾞ]"
''add-end Rev 11.9.15		
		xStr = xStr & " FROM WM_食材在庫情報_卸"
		xStr = xStr & " WHERE SESSIONID = '" & agstrSessionID & "'"
		xStr = xStr & " AND 作成日時 = '" & agstrCreateDate & "'"
		xStr = xStr & ") AS WORK"
		xStr = xStr & " WHERE WORK.DENSE_RANK = 1"
		xStr = xStr & " ORDER BY"
		xStr = xStr & " [業者CD]"
		xStr = xStr & ",[業者食材CD]"
		xStr = xStr & ",[管理対象区分] DESC"
		xStr = xStr & ",[企業CD]"
		If agblnDegugMode Then Call csOutputLogTxt(err.number, "afCreateWorkMeisai(meisai_sql.asp):【SQL】" & xStr, "Debug","gmfh90")
		
		'INSERT実行
		objConn.execute xStr
		If err<>0 Then
			objConn.RollbackTrans
			'DBエラー発生時
			agintError = P_CON_ERR_CREATE_WORK
			agstrShowMessage = "データ取得に失敗しました"
			agstrErrorDetail = "afCreateWorkMeisai(meisai_sql.asp):" & err.Description & "【SQL】" & xStr
			Call csOutputLogTxt(err.number, agstrErrorDetail, "Error","gmfh90")
			Exit Function
		End If
	End If
	
	objConn.CommitTrans
	
	afCreateWorkMeisai = True
	
End Function

Function afUpdateWorkMeisai()
'************************************************************************
'* 関数名       : Function afUpdateWorkMeisai
'* 機能概要     : ワーク更新
'* 引数         : なし
'* 戻り値       : True:正常時、False:異常時
'* 備考         :
'* 更新履歴     : 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'*              : 2011/09/15 Rev 11.9.15 入力項目に賞味期限ｾｯﾄﾌﾗｸﾞを追加 by 酒匂
'*              : Rev 13.10.30 食材の途中で明細が改行する かつ 新規に管理対象とする場合に不正データが登録されるバグ修正 by 鈴木
'************************************************************************
	Dim xRowCount
	Dim xIdx
	Dim xZakikoKikanFrom
	Dim xZakikoKikanTo
	Dim xSyomikigenNissu
	Dim xSyukkaKanouNissu
	Dim xKeikokuSu
	Dim xKanriTaisho
	Dim xSyomikigenFlag
	
	afUpdateWorkMeisai = False
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afUpdateWorkMeisai = True
		Exit Function
	End If
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	xRowCount = CInt(Request("hidRowCount"))
	If xRowCount <= 0 then
		afUpdateWorkMeisai = True
		Exit Function
	End If 
	
	objConn.Begintrans
	
	For xIdx = 0 To xRowCount - 1
		If Request("chkKanriTaisho_" & xIdx) = "1" Then
			xKanriTaisho = 1
		Else
			xKanriTaisho = 0
		End If
		If agintControlTani = P_CON_KANRI_TANI_SYOKUZAI And Request("hdnKigyoCd_" & xIdx) <> "0" Then
			If xKanriTaisho = 0 Then
				'SQL文
				xStr = "UPDATE"
				xStr = xStr & "  WM_食材在庫情報_卸"
				xStr = xStr & " SET"
				xStr = xStr & "  管理対象区分 = 0"
				xStr = xStr & " WHERE WM_食材在庫情報_卸.SESSIONID = '" & agstrSessionID & "'"
				xStr = xStr & "  AND  WM_食材在庫情報_卸.作成日時 = '" & agstrCreateDate & "'"
				xStr = xStr & "  AND  WM_食材在庫情報_卸.業者CD = " & Request("hdnGyoshaCd_" & xIdx)
				xStr = xStr & "  AND  WM_食材在庫情報_卸.業者食材CD = '" & Request("hdnGyoSyokuzaiCd_" & xIdx) & "'"
				xStr = xStr & "  AND  WM_食材在庫情報_卸.企業CD = " & Request("hdnKigyoCd_" & xIdx)
			Else
				'SQL文
				xStr = ""
				xStr = xStr & "UPDATE WM_食材在庫情報_卸"
				xStr = xStr & "   SET 管理対象区分 = 1"
				xStr = xStr & "     , 在庫管理単位       = WORK.在庫管理単位"
				xStr = xStr & "     , 在庫管理期間開始日 = IsNull(WORK.在庫管理期間開始日, '0000/00/00')"
				xStr = xStr & "     , 在庫管理期間終了日 = IsNull(WORK.在庫管理期間終了日, '9999/99/99')"
				xStr = xStr & "     , 賞味期間           = IsNull(WORK.賞味期間, 0)"
				xStr = xStr & "     , 出荷可能期限       = IsNull(WORK.出荷可能期限, 0)"
				xStr = xStr & "     , 警告数             = IsNull(WORK.警告数, 0)"
				xStr = xStr & "     , 在庫管理区分2      = WORK.在庫管理区分2"
				xStr = xStr & "     , 特売区分           = WORK.特売区分"
				xStr = xStr & "     , 賞味期限ｾｯﾄﾌﾗｸﾞ    = WORK.賞味期限ｾｯﾄﾌﾗｸﾞ"
				xStr = xStr & "  FROM (SELECT *"
				xStr = xStr & "          FROM WM_食材在庫情報_卸"
				xStr = xStr & "         WHERE SESSIONID  = '" & agstrSessionID & "'"
				xStr = xStr & "           AND 作成日時   = '" & agstrCreateDate & "'"
				xStr = xStr & "           AND 業者CD     =  " & Request("hdnGyoshaCd_" & xIdx)
				xStr = xStr & "           AND 業者食材CD = '" & Request("hdnGyoSyokuzaiCd_" & xIdx) & "'"
				xStr = xStr & "           AND 企業CD     = 0"
				xStr = xStr & "       ) AS WORK"
				xStr = xStr & " WHERE WM_食材在庫情報_卸.SESSIONID  = '" & agstrSessionID & "'"
				xStr = xStr & "   AND WM_食材在庫情報_卸.作成日時   = '" & agstrCreateDate & "'"
				xStr = xStr & "   AND WM_食材在庫情報_卸.業者CD     =  " & Request("hdnGyoshaCd_" & xIdx)
				xStr = xStr & "   AND WM_食材在庫情報_卸.業者食材CD = '" & Request("hdnGyoSyokuzaiCd_" & xIdx) & "'"
				xStr = xStr & "   AND WM_食材在庫情報_卸.企業CD     =  " & Request("hdnKigyoCd_" & xIdx)
			End If
		Else
			xZakikoKikanFrom = cfFormatDate(Request("txtZakikoKikanFromYear_" & xIdx), Request("selZakikoKikanFromMonth_" & xIdx), Request("selZakikoKikanFromDay_" & xIdx))
			If IsDate(xZakikoKikanFrom) Then
				xZakikoKikanFrom = "'" & xZakikoKikanFrom & "'"
			Else
				xZakikoKikanFrom = "'0000/00/00'"
			End If
			xZakikoKikanTo = cfFormatDate(Request("txtZakikoKikanToYear_" & xIdx), Request("selZakikoKikanToMonth_" & xIdx), Request("selZakikoKikanToDay_" & xIdx))
			If IsDate(xZakikoKikanTo) Then
				xZakikoKikanTo = "'" & xZakikoKikanTo & "'"
			Else
				xZakikoKikanTo = "'9999/99/99'"
			End If
			If Not(IsNull(Request("txtSyomikigenNissu_" & xIdx))) And IsNumeric(Request("txtSyomikigenNissu_" & xIdx)) Then
				xSyomikigenNissu = CInt(Request("txtSyomikigenNissu_" & xIdx))
			Else
				xSyomikigenNissu = 0
			End If
			If Not(IsNull(Request("txtSyukkaKanouNissu_" & xIdx))) And IsNumeric(Request("txtSyukkaKanouNissu_" & xIdx)) Then
				xSyukkaKanouNissu = CInt(Request("txtSyukkaKanouNissu_" & xIdx))
			Else
				xSyukkaKanouNissu = 0
			End If
			If Not(IsNull(Request("txtKeikokuSu_" & xIdx))) And IsNumeric(Request("txtKeikokuSu_" & xIdx)) Then
				xKeikokuSu = CLng(Request("txtKeikokuSu_" & xIdx))
			Else
				xKeikokuSu = 0
			End If
			
''add-str Rev 11.9.15
			If Request("chkSyomikigenFlag_" & xIdx) = "1" Then
				xSyomikigenFlag = 1
			Else
				xSyomikigenFlag = 0
			End If			
''add-end Rev 11.9.15
			
			
			'SQL文
			xStr = "UPDATE"
			xStr = xStr & "  WM_食材在庫情報_卸"
			xStr = xStr & " SET"
			xStr = xStr & "  在庫管理単位 = " & Request("selZaikoKanriTani_" & xIdx)
			xStr = xStr & ", 在庫管理期間開始日 = " & xZakikoKikanFrom
			xStr = xStr & ", 在庫管理期間終了日 = " & xZakikoKikanTo
			xStr = xStr & ", 賞味期間 = " & xSyomikigenNissu
			xStr = xStr & ", 出荷可能期限 = " & xSyukkaKanouNissu
			xStr = xStr & ", 警告数 = " & xKeikokuSu
			If Request("hdnKigyoCd_" & xIdx) <> "0" Then
				xStr = xStr & ", 管理対象区分 = " & xKanriTaisho
			End If
			If Not(afIsKigyoLogin()) Then
				xStr = xStr & ", 在庫管理区分2 = " & Request("selZaikoKanriKbn2_" & xIdx)
				xStr = xStr & ", 特売区分 = " & Request("selTokubaiKbn_" & xIdx)
			End If
''add-str Rev 11.9.15
			xStr = xStr & ",賞味期限ｾｯﾄﾌﾗｸﾞ = " & xSyomikigenFlag
''add-end Rev 11.9.15			
			xStr = xStr & " WHERE SESSIONID = '" & agstrSessionID & "'"
			xStr = xStr & "  AND  作成日時 = '" & agstrCreateDate & "'"
			xStr = xStr & "  AND  業者CD = " & Request("hdnGyoshaCd_" & xIdx)
			xStr = xStr & "  AND  業者食材CD = '" & Request("hdnGyoSyokuzaiCd_" & xIdx) & "'"
			If Request("hdnKigyoCd_" & xIdx) <> "0" Then
				xStr = xStr & "  AND  企業CD = " & Request("hdnKigyoCd_" & xIdx)
			End If
		End If
		If agblnDegugMode Then Call csOutputLogTxt(err.number, "afUpdateWorkMeisai(meisai_sql.asp):【SQL】" & xStr, "Debug","gmfh90")
		
		'UPDATE実行
		objConn.execute xStr
		
		If err<>0 Then
			objConn.RollbackTrans
			'DBエラー発生時
			agintError = P_CON_ERR_UPDATE_WORK
			agstrShowMessage = "更新に失敗しました"
			agstrErrorDetail = "afUpdateWorkMeisai(meisai_sql.asp):" & err.Description & "【SQL】" & xStr
			Call csOutputLogTxt(err.number, agstrErrorDetail, "Error","gmfh90")
			Exit Function
		End If
	Next
	
	objConn.CommitTrans
	
	afUpdateWorkMeisai = True
	
End Function

Function afCheckMeisai()
'************************************************************************
'*	関数名			: Function afCheckMeisai
'*	版数			: 001
'*	機能概要		: 在庫管理区分の混在チェック
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************
Dim xListCnt
Dim xListTbl()
Dim xIdx
	
	afCheckMeisai = False
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afCheckMeisai = True
		Exit Function
	End If
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " M_食材在庫情報_卸.業者食材CD"
	xStr = xStr & ",M_業者企業食材.業者食材名称 AS 業者食材名称"
	xStr = xStr & " FROM M_食材在庫情報_卸"
	xStr = xStr & " LEFT JOIN M_業者企業食材"
	xStr = xStr & " ON  M_業者企業食材.業者CD = M_食材在庫情報_卸.業者CD"
	xStr = xStr & " AND M_業者企業食材.業者食材CD = M_食材在庫情報_卸.業者食材CD"
	xStr = xStr & " AND M_業者企業食材.企業CD = M_食材在庫情報_卸.企業CD"
	xStr = xStr & " WHERE EXISTS"
	xStr = xStr & " (SELECT 'X' FROM WM_食材在庫情報_卸"
	xStr = xStr & "  WHERE WM_食材在庫情報_卸.業者CD = M_食材在庫情報_卸.業者CD"
	xStr = xStr & "  AND WM_食材在庫情報_卸.業者食材CD = M_食材在庫情報_卸.業者食材CD"
	xStr = xStr & "  AND SESSIONID = '" & agstrSessionID & "'"
	xStr = xStr & "  AND 作成日時 = '" & agstrCreateDate & "'"
	xStr = xStr & " )"
	If agintControlTani = P_CON_KANRI_TANI_KIGYO Then
		xStr = xStr & " AND M_食材在庫情報_卸.在庫管理区分1 = 2"
	Else
		xStr = xStr & " AND M_食材在庫情報_卸.在庫管理区分1 = 1"
	End If
	xStr = xStr & " ORDER BY"
	xStr = xStr & " M_食材在庫情報_卸.業者食材CD"
	xStr = xStr & ",M_食材在庫情報_卸.企業CD"
	If agblnDegugMode Then Call csOutputLogTxt(err.number, "afCheckMeisai(meisai_sql.asp):【SQL】" & xStr, "Debug", "gmfh90")
	
	Select Case cfMkArraySearchData(xStr, xListCnt, xListTbl, False)
	Case SQL_NG
		agintError = P_CON_ERR_DATABASE_ERROR
		agstrErrorDetail = "afCheckMeisai(meisai_sql.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, agstrDetail, "Error", P_CON_LOG_NAME)
		Exit Function
	Case SQL_DATA_NONE
		'問題なし
	Case Else
		'SQL_SUCCESS
		'存在してはいけない
		agstrShowMessage = "食材コード (" & xListTbl(0, 0) & ")食材名(" & xListTbl(1, 0) & ")は"
		If agintControlTani = P_CON_KANRI_TANI_KIGYO Then
			agstrShowMessage = agstrShowMessage & "食材単位での登録がある為、登録できません。<BR>"
		Else
			agstrShowMessage = agstrShowMessage & "企業単位での登録がある為、登録できません。<BR>"
		End If
		agstrShowMessage = agstrShowMessage & "別ﾕｰｻﾞが更新した可能性があります。<BR>登録をやり直してください。"
		Exit Function
	End Select
	
	afCheckMeisai = True
	
End Function

Function afUpdateMeisai()
'************************************************************************
'*	関数名			: Function afUpdateMeisai
'*	版数			: 001
'*	機能概要		: M_食材在庫情報_卸に入力内容を登録・更新
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'*	更新履歴		: 2011/09/15 Rev 11.9.15 入力項目に賞味期限ｾｯﾄﾌﾗｸﾞを追加 by 酒匂
'************************************************************************
Dim xRecCnt
Dim xUpdateDate
	
	afUpdateMeisai = False
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afUpdateMeisai = True
		Exit Function
	End If
	
	xUpdateDate = cfSetDatetime()
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	objConn.Begintrans
	
	'SQL文(■M_食材在庫情報_卸ﾚｺｰﾄﾞ有り 管理対象外)
	xStr = "UPDATE M_食材在庫情報_卸"
	xStr = xStr & " SET"
	xStr = xStr & "  在庫管理区分1 = 0"
	xStr = xStr & ", ﾕｰｻﾞID = '" & Session("LogonID") & "'"
	xStr = xStr & ", 更新日付 = '" & xUpdateDate & "'"
	xStr = xStr & " FROM"
	xStr = xStr & "  WM_食材在庫情報_卸"
	xStr = xStr & " WHERE"
	xStr = xStr & "     WM_食材在庫情報_卸.業者CD = M_食材在庫情報_卸.業者CD"
	xStr = xStr & " AND WM_食材在庫情報_卸.業者食材CD = M_食材在庫情報_卸.業者食材CD"
	xStr = xStr & " AND WM_食材在庫情報_卸.企業CD = M_食材在庫情報_卸.企業CD"
	xStr = xStr & " AND WM_食材在庫情報_卸.SESSIONID = '" & agstrSessionID & "'"
	xStr = xStr & " AND WM_食材在庫情報_卸.作成日時 = '" & agstrCreateDate & "'"
	xStr = xStr & " AND WM_食材在庫情報_卸.企業CD > 0"
	xStr = xStr & " AND WM_食材在庫情報_卸.管理対象区分 = 0"
	xStr = xStr & " AND M_食材在庫情報_卸.在庫管理区分1 > 0"
	If agblnDegugMode Then Call csOutputLogTxt(err.number, "afUpdateMeisai:UPDATE1(meisai_sql.asp):【SQL】" & xStr, "Debug", "gmfh90")
	
	'UPDATE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		objConn.RollbackTrans
		'DBエラー発生時
		agstrShowMessage = "更新に失敗しました"
		agstrErrorDetail = "afUpdateMeisai:UPDATE1(meisai_sql.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, agstrErrorDetail, "Error","gmfh90")
		Call csInsLog(1, xStr, 0, ERR.NUMBER, ERR.DESCRIPTION, False)
		Exit Function
	End If
	
	Call csInsLog(1, xStr, xRecCnt, ERR.NUMBER, ERR.DESCRIPTION, False)
	
	'SQL文(■M_食材在庫情報_卸ﾚｺｰﾄﾞ有り 管理対象)
	xStr = "UPDATE M_食材在庫情報_卸"
	xStr = xStr & " SET"
	xStr = xStr & "  在庫管理単位 = WM_食材在庫情報_卸.在庫管理単位"
	xStr = xStr & ", 在庫管理期間開始日 = WM_食材在庫情報_卸.在庫管理期間開始日"
	xStr = xStr & ", 在庫管理期間終了日 = WM_食材在庫情報_卸.在庫管理期間終了日"
	xStr = xStr & ", 賞味期間 = WM_食材在庫情報_卸.賞味期間"
	xStr = xStr & ", 出荷可能期限 = WM_食材在庫情報_卸.出荷可能期限"
	xStr = xStr & ", 警告数 = WM_食材在庫情報_卸.警告数"
	xStr = xStr & ", 在庫管理区分1 = " & agintControlTani
	If afIsKigyoLogin() Then
		xStr = xStr & ", 在庫管理区分2 = 1"
	Else
		xStr = xStr & ", 在庫管理区分2 = WM_食材在庫情報_卸.在庫管理区分2"
		xStr = xStr & ", 特売区分 = WM_食材在庫情報_卸.特売区分"
	End If
''add-str Rev 11.9.15
	xStr = xStr & ", 賞味期限ｾｯﾄﾌﾗｸﾞ = WM_食材在庫情報_卸.賞味期限ｾｯﾄﾌﾗｸﾞ"
''add-end Rev 11.9.15		
	xStr = xStr & ", ﾕｰｻﾞID = '" & Session("LogonID") & "'"
	xStr = xStr & ", 更新日付 = '" & xUpdateDate & "'"
	xStr = xStr & " FROM"
	xStr = xStr & "  WM_食材在庫情報_卸"
	xStr = xStr & " WHERE"
	xStr = xStr & "     WM_食材在庫情報_卸.業者CD = M_食材在庫情報_卸.業者CD"
	xStr = xStr & " AND WM_食材在庫情報_卸.業者食材CD = M_食材在庫情報_卸.業者食材CD"
	xStr = xStr & " AND WM_食材在庫情報_卸.企業CD = M_食材在庫情報_卸.企業CD"
	xStr = xStr & " AND WM_食材在庫情報_卸.SESSIONID = '" & agstrSessionID & "'"
	xStr = xStr & " AND WM_食材在庫情報_卸.作成日時 = '" & agstrCreateDate & "'"
	xStr = xStr & " AND WM_食材在庫情報_卸.企業CD > 0"
	xStr = xStr & " AND WM_食材在庫情報_卸.管理対象区分 = 1"
	If agblnDegugMode Then Call csOutputLogTxt(err.number, "afUpdateMeisai:UPDATE2(meisai_sql.asp):【SQL】" & xStr, "Debug", "gmfh90")
	
	'UPDATE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		objConn.RollbackTrans
		'DBエラー発生時
		agstrShowMessage = "更新に失敗しました"
		agstrErrorDetail = "afUpdateMeisai:UPDATE2(meisai_sql.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, agstrErrorDetail, "Error","gmfh90")
		Call csInsLog(1, xStr, 0, ERR.NUMBER, ERR.DESCRIPTION, False)
		Exit Function
	End If
	
	Call csInsLog(1, xStr, xRecCnt, ERR.NUMBER, ERR.DESCRIPTION, False)
	
	'SQL文(■M_食材在庫情報_卸ﾚｺｰﾄﾞ無し 管理対象)
	xStr = "INSERT INTO M_食材在庫情報_卸"
	xStr = xStr & " (業者CD"
	xStr = xStr & ",業者食材CD"
	xStr = xStr & ",企業CD"
	xStr = xStr & ",在庫管理区分1"
	xStr = xStr & ",在庫管理区分2"
	xStr = xStr & ",特売区分"
	xStr = xStr & ",在庫管理単位"
	xStr = xStr & ",在庫管理期間開始日"
	xStr = xStr & ",在庫管理期間終了日"
	xStr = xStr & ",賞味期間"
	xStr = xStr & ",出荷可能期限"
	xStr = xStr & ",警告数"
''add-str Rev 11.9.15
	xStr = xStr & ",賞味期限ｾｯﾄﾌﾗｸﾞ"
''add-end Rev 11.9.15	
	xStr = xStr & ",ﾕｰｻﾞID"
	xStr = xStr & ",更新日付"
	xStr = xStr & ")"
	xStr = xStr & " SELECT"
	xStr = xStr & "  WM_食材在庫情報_卸.業者CD AS 業者CD"
	xStr = xStr & ", WM_食材在庫情報_卸.業者食材CD AS 業者食材CD"
	xStr = xStr & ", WM_食材在庫情報_卸.企業CD AS 企業CD"
	xStr = xStr & ", " & agintControlTani & " AS 在庫管理区分1"
	If afIsKigyoLogin() Then
		xStr = xStr & ", 1 AS 在庫管理区分2"
		xStr = xStr & ", 0 AS 特売区分"
	Else
		xStr = xStr & ", WM_食材在庫情報_卸.在庫管理区分2 AS 在庫管理区分2"
		xStr = xStr & ", WM_食材在庫情報_卸.特売区分 AS 特売区分"
	End If
	xStr = xStr & ", WM_食材在庫情報_卸.在庫管理単位 AS 在庫管理単位"
	xStr = xStr & ", WM_食材在庫情報_卸.在庫管理期間開始日 AS 在庫管理期間開始日"
	xStr = xStr & ", WM_食材在庫情報_卸.在庫管理期間終了日 AS 在庫管理期間終了日"
	xStr = xStr & ", WM_食材在庫情報_卸.賞味期間 AS 賞味期間"
	xStr = xStr & ", WM_食材在庫情報_卸.出荷可能期限 AS 出荷可能期限"
	xStr = xStr & ", WM_食材在庫情報_卸.警告数 AS 警告数"
''add-str Rev 11.9.15
	xStr = xStr & ", WM_食材在庫情報_卸.賞味期限ｾｯﾄﾌﾗｸﾞ AS 賞味期限ｾｯﾄﾌﾗｸﾞ"
''add-end Rev 11.9.15	
	xStr = xStr & ", '" & Session("LogonID") & "' AS ﾕｰｻﾞID"
	xStr = xStr & ", '" & xUpdateDate & "' AS 更新日付"
	xStr = xStr & " FROM"
	xStr = xStr & "  WM_食材在庫情報_卸"
	xStr = xStr & " WHERE"
	xStr = xStr & "     WM_食材在庫情報_卸.SESSIONID = '" & agstrSessionID & "'"
	xStr = xStr & " AND WM_食材在庫情報_卸.作成日時 = '" & agstrCreateDate & "'"
	xStr = xStr & " AND WM_食材在庫情報_卸.企業CD > 0"
	xStr = xStr & " AND WM_食材在庫情報_卸.管理対象区分 = 1"
	xStr = xStr & " AND NOT EXISTS "
	xStr = xStr & "(SELECT"
	xStr = xStr & "  'X'"
	xStr = xStr & " FROM"
	xStr = xStr & "  M_食材在庫情報_卸"
	xStr = xStr & " WHERE"
	xStr = xStr & "     M_食材在庫情報_卸.業者CD = WM_食材在庫情報_卸.業者CD"
	xStr = xStr & " AND M_食材在庫情報_卸.業者食材CD = WM_食材在庫情報_卸.業者食材CD"
	xStr = xStr & " AND M_食材在庫情報_卸.企業CD = WM_食材在庫情報_卸.企業CD"
	xStr = xStr & ")"
	If agblnDegugMode Then Call csOutputLogTxt(err.number, "afUpdateMeisai:INSERT(meisai_sql.asp):【SQL】" & xStr, "Debug","gmfh90")
	
	'INSERT実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		objConn.RollbackTrans
		'DBエラー発生時
		agintError = P_CON_ERR_UPDATE_MEISAI
		agstrShowMessage = "更新に失敗しました"
		agstrErrorDetail = "afUpdateMeisai:INSERT(meisai_sql.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, agstrErrorDetail, "Error","gmfh90")
		Call csInsLog(1, xStr, 0, ERR.NUMBER, ERR.DESCRIPTION, False)
		Exit Function
	End If
	
	Call csInsLog(1, xStr, xRecCnt, ERR.NUMBER, ERR.DESCRIPTION, False)
	
	objConn.CommitTrans
	
	afUpdateMeisai = True
	
End Function
%>

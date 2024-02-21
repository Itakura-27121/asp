<!-- Rev 23.4.26 S_KigyoSelect.asp -->

<%
'************************************************************************
'*  ファイル名　　: S_KigyoSelect.asp
'*  機能概要　　　: 企業セレクト共通処理
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.11.16 新規作成 by 神田
'*  　　　　　　　: Rev 12.6.15  閉店店舗対応を追加 by 神田
'*                : Rev 23.4.26  V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 吉村
'*                : Rev 24.2.9   V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 廣瀬
'************************************************************************
%>

<%
Function cfIsExsistSKigyoList(vLogonShiireCd, vLogonEigyoshoCd, vMode, vDbConnectFlag)
'************************************************************************
'*  関数名　　: Function cfIsExsistSKigyoList()
'*  機能概要　: 企業リストデータの存在チェック
'*  引数　　　: vLogonShiireCd   : ログオン仕入先CD
'*  　　　　　: vLogonEigyoshoCd : ログオン営業所CD（または営業所で絞り込まない場合、9999）
'*  　　　　　: vMode            : 0:M_企業仕入先から取得
'*  　　　　　:                  : 1:M_仕入先営業所設定から取得(閉店店舗も対応)
'*  　　　　　: vDbConnectFlag   : DB接続フラグ
'*  戻り値　　: True:存在する False:存在しない
'*  備考　　　: どのテーブルから取得するかは、vModeにより変更すること
'*  更新履歴　: Rev 11.11.16 新規作成 by 神田
'*  　　　　　: Rev 12.6.15  閉店店舗対応を追加 by 神田
'*            : Rev 23.4.26  V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 吉村
'*            : Rev 24.2.9   V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 廣瀬
'************************************************************************
Dim xSql
Dim xTempTbl()
Dim xTempCnt
	
	cfIsExsistSKigyoList = False
	
	Select Case CStr(vMode)
	Case "0"
		'●●M_企業仕入先から取得●●
		xSql = ""
		xSql = xSql & "SELECT TOP 1 M_企業仕入先.*"
		xSql = xSql & "  FROM M_企業仕入先"
		xSql = xSql & " INNER JOIN M_企業"
		xSql = xSql & "    ON M_企業仕入先.企業CD = M_企業.企業CD"
		xSql = xSql & " WHERE M_企業仕入先.仕入先CD = " & vLogonShiireCd
	Case "1", "2"
		'●●M_仕入先営業所設定から取得●●
		xSql = ""
		xSql = xSql & "SELECT TOP 1 M_店舗仕入先選択.*"
		xSql = xSql & "  FROM M_店舗仕入先選択"
		xSql = xSql & "  LEFT JOIN M_仕入先営業所設定"
		xSql = xSql & "    ON M_仕入先営業所設定.企業CD = M_店舗仕入先選択.企業CD"
		xSql = xSql & "   AND M_仕入先営業所設定.仕入先CD = M_店舗仕入先選択.仕入先CD"
		xSql = xSql & "   AND M_仕入先営業所設定.店舗CD = M_店舗仕入先選択.店舗CD"
		xSql = xSql & "  LEFT JOIN M_企業"
		xSql = xSql & "    ON M_企業.企業CD = M_店舗仕入先選択.企業CD"
		xSql = xSql & "  LEFT JOIN M_店舗詳細 "
		xSql = xSql & "    ON M_店舗仕入先選択.企業CD = M_店舗詳細.企業CD "
		xSql = xSql & "   AND M_店舗仕入先選択.店舗CD = M_店舗詳細.店舗CD "
		xSql = xSql & "  LEFT JOIN M_企業修正 "
		xSql = xSql & "    ON M_店舗仕入先選択.企業CD = M_企業修正.企業CD "
		xSql = xSql & "  LEFT JOIN M_企業仕入先 "
		xSql = xSql & "    ON M_店舗仕入先選択.企業CD = M_企業仕入先.企業CD "
		xSql = xSql & "   AND M_店舗仕入先選択.仕入先CD = M_企業仕入先.仕入先CD "
		xSql = xSql & "  LEFT JOIN M_仕入先 "
		xSql = xSql & "    ON M_店舗仕入先選択.仕入先CD = M_仕入先.仕入先CD "
		'WHERE
		xSql = xSql & " WHERE M_店舗仕入先選択.仕入先CD = " & vLogonShiireCd
		If Session("Wk_BrcCd") > 0 Then
			'営業所ありユーザの場合
			If CStr(vLogonEigyoshoCd) = Session("Wk_BrcCd") Or CStr(vLogonEigyoshoCd) = G_CON_S_ALL_EIGYOSHO Then
				'ログオン営業所と同じ営業所または全ての営業所を指定
				xSql = xSql & " AND ([M_企業仕入先].[ﾄｰﾎｰ発注グループ利用フラグ] = 1 OR [M_仕入先営業所設定].[営業所CD] = " & Session("Wk_BrcCd") & ")"
			Else
				'ログオン営業所と異なる営業所または営業所未設定を指定
				xSql = xSql & " AND ([M_企業仕入先].[ﾄｰﾎｰ発注グループ利用フラグ] = 1)"
			End If
		Else
			'営業所なしユーザの場合
			If CStr(vLogonEigyoshoCd) = "0" Or CStr(vLogonEigyoshoCd) = G_CON_S_ALL_EIGYOSHO Then
				'営業所未設定または全ての営業所を指定
				xSql = xSql & " AND ([M_企業仕入先].[ﾄｰﾎｰ発注グループ利用フラグ] = 1 OR [M_仕入先営業所設定].[営業所CD] IS NULL)"
			Else
				'営業所指定あり
				xSql = xSql & " AND ([M_企業仕入先].[ﾄｰﾎｰ発注グループ利用フラグ] = 1 OR ([M_仕入先].[営業所無しユーザ全営業所操作フラグ] = 1 AND [M_仕入先営業所設定].[営業所CD] = " & vLogonEigyoshoCd & "))"
			End If
		End If
		xSql = xSql & " AND (CASE WHEN M_店舗詳細.ASPITﾃﾞｰﾀ終了日付 <> '9999/99/99' "
		xSql = xSql & "           THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.ASPITデータ終了日付),111) "
		xSql = xSql & "           ELSE '9999/99/99' "
		xSql = xSql & "      END "
		xSql = xSql & "     ) >= '" & Format(Now(), "yyyy/mm/dd") & "'"
	End Select
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, vDbConnectFlag)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "cfIsExsistSKigyoList(S_KigyoSelect.asp):" & err.Description & "【SQL】" & xSql, "Error", "selectbox")
			Exit Function
		Case SQL_SUCCESS
			cfIsExsistSKigyoList = True
	End Select
	
End Function
%>

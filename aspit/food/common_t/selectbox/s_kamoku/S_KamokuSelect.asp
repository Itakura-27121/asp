<!-- Rev 23.4.26 S_KamokuSelect.asp -->

<%
'************************************************************************
'*  ファイル名　　: S_KamokuSelect.asp
'*  機能概要　　　: 科目セレクト共通処理
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.11.16 新規作成 by 神田
'*  　　　　　　　: Rev 12.6.15  閉店店舗対応を追加 by 神田
'*                : Rev 23.4.26  V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 吉村
'************************************************************************
%>

<%
Function cfIsExsistSKamokuList(vLogonShiireCd, vLogonEigyoshoCd, vMode, vKamokuMode, vDbConnectFlag)
'************************************************************************
'*  関数名　　: Function cfIsExsistSKamokuList()
'*  機能概要　: 科目リストデータの存在チェック
'*  引数　　　: vLogonShiireCd   : ログオン仕入先CD
'*  　　　　　: vLogonEigyoshoCd : ログオン営業所CD（または営業所で絞り込まない場合、9999）
'*  　　　　　: vMode            : 0:M_企業仕入先から取得
'*  　　　　　:                  : 1:M_仕入先営業所設定から取得(閉店店舗も対応)
'*  　　　　　: vKamokuMode      : 0:全科目取得
'*  　　　　　:                  : 1:集計科目以外
'*  　　　　　: vDbConnectFlag   : DB接続フラグ
'*  戻り値　　: True:存在する False:存在しない
'*  備考　　　: 仕入先ﾛｸﾞｲﾝ時のみ使用
'*  更新履歴　: Rev 11.11.16 新規作成 by 神田
'*  　　　　　: Rev 12.6.15  閉店店舗対応を追加 by 神田
'*            : Rev 23.4.26  V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 吉村
'************************************************************************
Dim xSql
Dim xTempTbl()
Dim xTempCnt
	
	cfIsExsistSKamokuList = False
	
	Select Case CStr(vMode)
	Case "0"
		'●●M_企業仕入先から取得●●
		xSql = ""
		xSql = xSql & "SELECT TOP 1 M_科目.*"
		xSql = xSql & "  FROM M_科目"
		xSql = xSql & " WHERE EXISTS"
		xSql = xSql & "      (SELECT M_企業仕入先.企業CD"
		xSql = xSql & "         FROM M_企業仕入先"
		xSql = xSql & "        WHERE M_企業仕入先.企業CD = M_科目.企業CD"
		xSql = xSql & "          AND M_企業仕入先.仕入先CD = " & vLogonShiireCd
		xSql = xSql & "      )"
		Select Case CStr(vMode)
		Case "1"
			'集計科目以外
			xSql = xSql & "   AND M_科目.集計区分 = 0"
		End Select
	Case "1"
		'●●M_仕入先営業所設定から取得●●
		xSql = ""
		xSql = xSql & "SELECT TOP 1 M_科目.*"
		xSql = xSql & "  FROM M_科目"
		xSql = xSql & " WHERE EXISTS"
		xSql = xSql & "      (SELECT M_店舗仕入先選択.企業CD"
		xSql = xSql & "         FROM M_店舗仕入先選択"
		xSql = xSql & "         LEFT JOIN M_仕入先営業所設定"
		xSql = xSql & "           ON M_仕入先営業所設定.企業CD = M_店舗仕入先選択.企業CD"
		xSql = xSql & "          AND M_仕入先営業所設定.仕入先CD = M_店舗仕入先選択.仕入先CD"
		xSql = xSql & "          AND M_仕入先営業所設定.店舗CD = M_店舗仕入先選択.店舗CD"
		xSql = xSql & "         LEFT JOIN M_企業"
		xSql = xSql & "           ON M_企業.企業CD = M_店舗仕入先選択.企業CD"
		xSql = xSql & "         LEFT JOIN M_店舗詳細 "
		xSql = xSql & "           ON M_店舗仕入先選択.企業CD = M_店舗詳細.企業CD "
		xSql = xSql & "          AND M_店舗仕入先選択.店舗CD = M_店舗詳細.店舗CD "
		xSql = xSql & "         LEFT JOIN M_企業修正 "
		xSql = xSql & "           ON M_店舗仕入先選択.企業CD = M_企業修正.企業CD "
		'WHERE
		xSql = xSql & "        WHERE M_店舗仕入先選択.仕入先CD = " & vLogonShiireCd
        If Cstr(vLogonEigyoshoCd) <> G_CON_S_ALL_EIGYOSHO Then
    		If Cstr(vLogonEigyoshoCd) = "0" Then
    			xSql = xSql & "          AND M_仕入先営業所設定.営業所CD IS NULL"
    		Else
    			xSql = xSql & "          AND M_仕入先営業所設定.営業所CD = " & vLogonEigyoshoCd
    		End If
        End If
		xSql = xSql & "          AND (CASE WHEN M_店舗詳細.ASPITﾃﾞｰﾀ終了日付 <> '9999/99/99' "
		xSql = xSql & "                    THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.ASPITデータ終了日付),111) "
		xSql = xSql & "                    ELSE '9999/99/99' "
		xSql = xSql & "               END "
		xSql = xSql & "              ) >= '" & Format(Now(), "yyyy/mm/dd") & "'"
		xSql = xSql & "      )"
		Select Case CStr(vMode)
		Case "1"
			'集計科目以外
			xSql = xSql & "   AND M_科目.集計区分 = 0"
		End Select
	End Select
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, vDbConnectFlag)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "cfIsExsistSKamokuList(S_KamokuSelect.asp):" & err.Description & "【SQL】" & xSql, "Error", "selectbox")
			Exit Function
		Case SQL_SUCCESS
			cfIsExsistSKamokuList = True
	End Select
	
End Function
%>

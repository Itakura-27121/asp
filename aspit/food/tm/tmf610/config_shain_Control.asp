<!-- config_shain_Control -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE
'************************************************************************
%>
<%
'************************************************************************
'*	ファイル名		: config_shain_Control.asp
'*	機能概要		: 従業員マスタ：DBアクセス処理関数のみのまとめ
'*	備考			: このファイルの中ではトランザクション制御禁止！
'*	更新履歴		: Rev 11.5.13  新規作成 by 吉村
'*					: Rev 11.9.6   ｳｨﾝｽﾞｼﾞｬﾊﾟﾝ様要望対応,管理区分2,3追加対応 by 池松
'*					: Rev 12.1.11  No.303 新勤怠管理 by 吉村
'*					: Rev 12.4.11  No.303 新勤怠管理(2次フェーズ) by 神田
'*					: Rev 12.6.1   config_shain.aspから分割 by 吉村
'*					: Rev 12.6.1   従業員情報が管理者ログインで削除できなかった問題の対応 by 吉村
'*					: Rev 12.6.26  異動チェックロジックの修正（ＦＣ店舗設定なし間の異動をＯＫ） by 吉村
'*					: Rev 14.9.11   その他タブ・研修情報枠の追加に伴う、SQLへの研修情報の追加 by 藤本
'*                  : Rev 15.2.2   休憩時間1～3のdisable制御をしないように対応 by 高木
'*	　　　　		: Rev 15.6.8   応援交通費対応 by 田中
'*                  : Rev 15.7.14  FCジーログイン時のエラー対応 by 高木
'*                  : Rev 15.8.17  №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'*                  : Rev 15.11.17 エラー検知対応 by 力久
'*                  : Rev 15.12.03 №15_053 勤怠強制更新対応 by 佐藤
'*                  : Rev 19.3.19 勤怠2018リリースによるエラー対応 by tamura
'*                  : Rev 21.8.11  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 倉元
'************************************************************************


Function afGetTenpoKbn(ByRef rValue, ByVal vKigyoCd, ByVal vTenpoCd)
'************************************************************************
'*	関数名			: Function afGetTenpoKbn
'*	機能概要		: 店舗区分取得処理
'*	引数			: ByRef rValue：店舗区分(OUT)
'*					: ByVal vKigyoCd：企業CD(IN)
'*					: ByVal vTenpoCd：店舗CD(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2011/05/13 Rev 11.5.13  新規作成 by 吉村
'*                  : Rev 15.8.17  №15_035 店舗ごとに部署作成・時間表記対応  CInt→CLng対応 by 藤本
'*                  : Rev 15.11.17 エラー検知対応 by 力久
'************************************************************************
	
    Dim xResultCode

	afGetTenpoKbn = False
	
	If agblnDummyMode Then
		'ダミーデータ
		rValue = 0
		afGetTenpoKbn = True
		Exit Function
	End If
	
	
	'SQL文
	xStr = "SELECT 店舗区分"
	xStr = xStr & " FROM M_店舗"
	xStr = xStr & " WHERE 企業CD = " & vKigyoCd
	xStr = xStr & "   AND 店舗CD = " & vTenpoCd
	
    'SQL実行
    xResultCode = cfSelectFirstData_CPT(xStr, Nothing, rValue, "afGetTenpoKbn(config_shain_Control.asp)", SESSION("PROCID"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		'SQL_SUCCESS
		rValue = CLng(rValue)
    Case SQL_DATA_NONE
		agstrMessage = MSG_ERR001
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    agstrMessage = MSG_ERR001
        Else
		    agstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select
	
	afGetTenpoKbn = True
	
End Function

Function afGetShoninKbn(ByRef rValue)
'************************************************************************
'*	関数名			: Function afGetShoninKbn
'*	機能概要		: 本部承認区分取得処理
'*	引数			: ByRef rValue：本部承認区分(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2011/05/13 Rev 11.5.13  新規作成 by 吉村
'*                  : Rev 15.8.17  №15_035 店舗ごとに部署作成・時間表記対応  CInt→CLng対応 by 藤本
'*                  : Rev 15.11.17 エラー検知対応 by 力久
'************************************************************************
Dim xKigyoCd
Dim xResultCode
	
	afGetShoninKbn = False
	
	If agblnDummyMode Then
		'ダミーデータ
		rValue = 0
		afGetShoninKbn = True
		Exit Function
	End If
	
	If afIsTMF611() Then
		xStr = "SELECT"
		xStr = xStr & " [企業CD]"
		xStr = xStr & " FROM [M_企業修正]"
		xStr = xStr & " WHERE [企業CD] = " & Session("WK_ComCd")
		xStr = xStr & " AND ＦＣ店舗設定 = 1"

        'SQL実行
        xResultCode = cfSelectFirstData_CPT(xStr, Nothing, xKigyoCd, "afGetShoninKbn(config_shain_Control.asp)", SESSION("PROCID"), apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
			'SQL_SUCCESS
			xKigyoCd = CLng(xKigyoCd)
        Case SQL_DATA_NONE
			xKigyoCd = 0
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
			    agstrMessage = MSG_ERR001
            Else
			    agstrMessage = MSG_ERR057
            End If
			Exit Function
        End Select

		If CStr(Request("hidKigyoCd")) <> "" And CLng(xKigyoCd) = 0 Then
			xKigyoCd = agstrKigyoCd
		End If
	Else
		If CStr(Session("wk_ComType")) = CON_TENPO Then
			xStr = "SELECT"
			xStr = xStr & " [FCｵｰﾅｰ企業CD]"
			xStr = xStr & " FROM [M_店舗]"
			xStr = xStr & " LEFT JOIN [M_企業修正] AS ＦＣ設定"
			xStr = xStr & " ON ＦＣ設定.[企業CD] = [M_店舗].[FCｵｰﾅｰ企業CD]"
			xStr = xStr & " WHERE [M_店舗].[企業CD]=" & Session("WK_ComCd")
			xStr = xStr & " AND [M_店舗].[店舗CD]=" & Session("WK_BrcCd")
			xStr = xStr & " AND ＦＣ設定.ＦＣ店舗設定 = 1"

            'SQL実行
            xResultCode = cfSelectFirstData_CPT(xStr, Nothing, xKigyoCd, "afGetShoninKbn(config_shain_Control.asp)", SESSION("PROCID"), apblnConst_DebugMode)
            Select Case xResultCode
            Case SQL_SUCCESS
				'SQL_SUCCESS
            Case SQL_DATA_NONE
				xKigyoCd = 0
            Case Else
                'SQL_NG
                If cfSystemRetryPossible(xResultCode) Then
				    agstrMessage = MSG_ERR001
                Else
				    agstrMessage = MSG_ERR057
                End If
				Exit Function
            End Select

			If CLng(xKigyoCd) = 0 Then
				xKigyoCd = Session("WK_ComCD")
			End If
		Else
			xKigyoCd = agstrKigyoCd
		End If
	End If
	
	'SQL文
	If CLng(xKigyoCd) = 0 Then
		'FCジーでかつ企業未選択で[M_企業修正].[ＦＣ店舗設定]=0の場合
		xStr = "SELECT SUM(本部承認区分)"
		xStr = xStr & " FROM M_勤怠基本"
		xStr = xStr & " INNER JOIN ("
		xStr = xStr & " SELECT 企業CD FROM M_店舗"
		xStr = xStr & " WHERE FCｵｰﾅｰ企業CD=" & CStr(SESSION("WK_ComCD"))
		xStr = xStr & " GROUP BY 企業CD"
		xStr = xStr & " ) FC_店舗"
		xStr = xStr & " ON M_勤怠基本.企業CD=FC_店舗.企業CD"
	Else
		xStr = "SELECT 本部承認区分 FROM M_勤怠基本 WHERE 企業CD=" & xKigyoCd
	End If
	
    'SQL実行
    xResultCode = cfSelectFirstData_CPT(xStr, Nothing, rValue, "afGetShoninKbn(config_shain_Control.asp)", SESSION("PROCID"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		'SQL_SUCCESS
		If IsNull(rValue) Then
			rValue = 0
		Else
			If CLng(rValue) > 0 Then
				rValue = 1
			Else
				rValue = 0
			End If
		End If
    Case SQL_DATA_NONE
		'勤怠基本マスタが登録されていません
		agstrMessage = Replace(MSG_INF005, "{0}", "勤怠基本")
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    agstrMessage = MSG_ERR001
        Else
		    agstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select
	
	afGetShoninKbn = True
	
End Function


Function afGetBushoKanriTanni(ByRef rValue)
'************************************************************************
'*	関数名			: Function afGetBushoKanriTanni
'*	機能概要		: 部署管理単位取得処理
'*	引数			: ByRef rValue：部署管理単位(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*                  : Rev 15.8.27  №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'*                  : Rev 15.11.17 エラー検知対応 by 力久
'************************************************************************
Dim xKigyoCd
Dim xResultCode
	
	afGetBushoKanriTanni = False
	
	If agblnDummyMode Then
		'ダミーデータ
		rValue = 0
		afGetBushoKanriTanni = True
		Exit Function
	End If
	
    xStr = ""
  	xStr = xStr & " SELECT 部署管理単位 "
  	xStr = xStr & " FROM M_勤怠基本 "
  	xStr = xStr & " WHERE 企業CD = ( "
	xStr = xStr & "       SELECT 参照企業CD "
	xStr = xStr & "       FROM  VM_店舗別勤怠設定 "
	xStr = xStr & "       WHERE VM_店舗別勤怠設定.企業CD = " & agstrKigyoCd
	xStr = xStr & "       AND VM_店舗別勤怠設定.店舗CD = " & CStr(Request("selTenpo"))
	xStr = xStr & "       ) "
	
	'SQL実行
    xResultCode = cfSelectFirstData_CPT(xStr, Nothing, rValue, "afGetBushoKanriTanni(config_shain_Control.asp)", SESSION("PROCID"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		'SQL_SUCCESS
		rValue = CDbl(rValue)
    Case SQL_DATA_NONE
		'勤怠基本マスタが登録されていません
		agstrMessage = Replace(MSG_INF005, "{0}", "勤怠基本")
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    agstrMessage = MSG_ERR001
        Else
		    agstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select
	
	afGetBushoKanriTanni = True
	
End Function


Function afCheckTenpoBushoSettei()
'************************************************************************
'*	関数名			: Function afCheckTenpoBushoSettei
'*	機能概要		: 店舗部署設定があるかどうかをチェックを新旧で行う
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*                  : Rev 15.8.27  №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************
    afCheckTenpoBushoSettei = False

	If Request("selBusyo") <> "" Then
	    '選択店舗/選択部署の関連付けが、M_店舗部署設定に登録されているかのチェックを行う
	    If Not afExistCheckTenpoBushoSettei(agstrKigyoCd,CStr(Request("selTenpo")),CStr(Request("selBusyo"))) Then
			Exit Function
	    End If
	End If
	'新部署チェック
	If Request("selBusyo_N") <> "" Then
	    '選択店舗/選択部署の関連付けが、M_店舗部署設定に登録されているかのチェックを行う
	    If Not afExistCheckTenpoBushoSettei(agstrKigyoCd,CStr(Request("selTenpo_N")),CStr(Request("selBusyo_N"))) Then
			Exit Function
	    End If
	End If

    afCheckTenpoBushoSettei = True

End Function


Function afExistCheckTenpoBushoSettei(vKigyoCode , vTenpoCode , vBusyoCode)
'************************************************************************
'*	関数名			: Function afExistCheckTenpoBushoSettei
'*	機能概要		: 店舗部署設定があるかどうかをチェック
'*	引数			: vKigyoCode : 企業CD
'*					: vTenpoCode : 店舗CD
'*					: vBusyoCode : 部署CD
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*                  : Rev 15.8.27  №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'*                  : Rev 15.11.17 エラー検知対応 by 力久
'************************************************************************
Dim xStr
Dim rValue
Dim xResultCode
    
    afExistCheckTenpoBushoSettei = False

    xStr = ""
	xStr = xStr & " SELECT 企業CD "
    xStr = xStr & " FROM M_店舗部署設定 "
    xStr = xStr & " WHERE 企業CD=" & vKigyoCode
    xStr = xStr & "   AND 店舗CD=" & vTenpoCode
    xStr = xStr & "   AND 部署CD=" & vBusyoCode
	
    'SQL実行
    xResultCode = cfSelectFirstData_CPT(xStr, Nothing, rValue, "afExistCheckTenpoBushoSettei(config_shain_Control.asp)", SESSION("PROCID"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		'SQL_SUCCESS
    Case SQL_DATA_NONE
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    agstrMessage = MSG_ERR001
        Else
		    agstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select

    afExistCheckTenpoBushoSettei = True
End Function


Function afGetKanriKbnNm(ByRef rKanriKbnNm)
'************************************************************************
'*	関数名			: Function afGetKanriKbnNm
'*	機能概要		: 管理区分名称取得処理
'*	引数			: ByRef rKanriKbnNm：管理区分名称(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2011/05/13 Rev 11.5.13  新規作成 by 吉村
'*                  : Rev 15.11.17 エラー検知対応 by 力久
'************************************************************************
Dim xListCnt
Dim xListTbl()
Dim xIdx
Dim xResultCode
	
	afGetKanriKbnNm = False
	
	If agblnDummyMode Then
		'ダミーデータ
		afGetKanriKbnNm = True
		Exit Function
	End If
	
	
	'SQL文
	xStr = "SELECT 管理区分CD, 管理区分名称"
	xStr = xStr & " FROM M_管理区分"
	xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
	xStr = xStr & " ORDER BY 管理区分CD"
	
    'SQL実行
    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, xListCnt, xListTbl, "afGetKanriKbnNm(config_shain_Control.asp)", SESSION("PROCID"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		'SQL_SUCCESS
		ReDim rKanriKbnNm(1, xListCnt-1)
		For xIdx = 0 To xListCnt-1
			rKanriKbnNm(0, xIdx) = xListTbl(0, xIdx)
			rKanriKbnNm(1, xIdx) = xListTbl(1, xIdx)
		Next
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    agstrMessage = MSG_ERR001
        Else
		    agstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select
	
	afGetKanriKbnNm = True
	
End Function

Function afGetKigyoData(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetKigyoData
'*	機能概要		: 企業マスタデータ取得処理
'*	引数			: ByRef rListTbl：企業マスタデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2011/05/13 Rev 11.5.13  新規作成 by 吉村
'*                  : Rev 15.11.17 エラー検知対応 by 力久
'************************************************************************
Dim xResultCode

	afGetKigyoData = False
	
	If agblnDummyMode Then
		'ダミーデータ
		Erase rListTbl
		rListCnt = 0
		afGetKigyoData = True
		Exit Function
	End If
	
	
	'SQL文
	If agstrPhase = P_CON_PHASE_SELECT Then
		xStr = "SELECT"
		xStr = xStr & "  企業CD"
		xStr = xStr & ", 企業略称"
		xStr = xStr & " FROM M_企業"
		xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
	Else
		xStr = "SELECT"
		xStr = xStr & "  M_企業.企業CD"
		xStr = xStr & ", M_企業.企業略称"
		xStr = xStr & " FROM M_企業"
		xStr = xStr & " INNER JOIN (SELECT 企業CD,FCｵｰﾅｰ企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & SESSION("WK_ComCD") & ") FC_店舗"
		xStr = xStr & "    ON M_企業.企業CD = FC_店舗.企業CD"

        xStr = xStr & "  LEFT JOIN M_企業修正 FC企業設定 "
        xStr = xStr & "    ON FC企業設定.企業CD = FC_店舗.FCｵｰﾅｰ企業CD "
        xStr = xStr & "  INNER JOIN M_勤怠基本 "
        xStr = xStr & "    ON M_勤怠基本.企業CD = CASE WHEN FC企業設定.ＦＣ店舗設定 = 1 THEN FC_店舗.FCｵｰﾅｰ企業CD ELSE FC_店舗.企業CD END "
		xStr = xStr & " GROUP BY M_企業.企業CD, M_企業.企業略称" 
		xStr = xStr & " ORDER BY M_企業.企業CD"
	End If
	
    'SQL実行
    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, rListCnt, rListTbl, "afGetKigyoData(config_shain_Control.asp)", SESSION("PROCID"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		'SQL_SUCCESS
    Case SQL_DATA_NONE
		'企業マスタが登録されていません
		agstrMessage = Replace(MSG_INF005, "{0}", "企業")
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    agstrMessage = MSG_ERR001
        Else
		    agstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select
	
	afGetKigyoData = True
	
End Function

Function afGetTenpoData(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetTenpoData
'*	機能概要		: 店舗マスタデータ取得処理
'*	引数			: ByRef rListTbl：店舗マスタデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2011/05/13 Rev 11.5.13  新規作成 by 吉村
'*	　　　　		: Rev 15.6.8 応援交通費対応 by 田中
'*                  : Rev 15.11.17 エラー検知対応 by 力久
'*          　　　　: Rev 15.12.03 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
Dim xGetsudoStartDate
Dim xResultCode
	
	afGetTenpoData = False
	
	If agblnDummyMode Then
		'ダミーデータ
		Erase rListTbl
		rListCnt = 0
		afGetTenpoData = True
		Exit Function
	End If
	
	'月度開始日取得
	xGetsudoStartDate = afGetGetsudoStartDate(agstrKigyoCd)
	
	'SQL文
	If afIsTMF611() Then
		xStr = "SELECT"
		xStr = xStr & "  M_店舗.企業CD"
		xStr = xStr & ", M_店舗.店舗CD"
		xStr = xStr & ", M_店舗.店舗名称"
        If agstrShainCd <> "" Then
		xStr = xStr & ", ISNULL(VM_従業員別応援先店舗.交通費支払元, M_勤怠基本.交通費支払元) AS 交通費支払元 "
        Else
		xStr = xStr & ", (SELECT M_勤怠基本.交通費支払元 FROM M_勤怠基本 WHERE 企業CD = M_店舗.企業CD) AS 交通費支払元 "
        End If
		xStr = xStr & " FROM M_店舗 WITH(NOLOCK) "
		xStr = xStr & " INNER JOIN M_勤怠基本 WITH(NOLOCK) "
		xStr = xStr & "   ON M_店舗.企業CD = M_勤怠基本.企業CD"
		xStr = xStr & " LEFT JOIN M_店舗詳細 WITH(NOLOCK) "
		xStr = xStr & "   ON M_店舗.企業CD = M_店舗詳細.企業CD"
		xStr = xStr & "  AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
		xStr = xStr & " LEFT JOIN M_企業修正 WITH(NOLOCK) "
		xStr = xStr & "   ON M_店舗.企業CD = M_企業修正.企業CD"
	    xStr = xStr & " LEFT JOIN M_企業修正 FC判定用企業修正 WITH(NOLOCK) "
	    xStr = xStr & "   ON M_店舗.FCｵｰﾅｰ企業CD = FC判定用企業修正.企業CD "
        If agstrShainCd <> "" Then
		xStr = xStr & " LEFT JOIN VM_従業員別応援先店舗 WITH(NOLOCK) "
		xStr = xStr & "   ON M_店舗.企業CD = VM_従業員別応援先店舗.企業CD"
		xStr = xStr & "  AND M_店舗.店舗CD = VM_従業員別応援先店舗.応援先店舗CD"
		xStr = xStr & "  AND VM_従業員別応援先店舗.社員CD = " & agstrShainCd
        End If
		xStr = xStr & " WHERE FCｵｰﾅｰ企業CD = " & SESSION("WK_ComCD")
		If (agstrPhase = P_CON_PHASE_SELECT) OR (agstrPhase = P_CON_PHASE_UPDATE) OR (agstrPhase = P_CON_PHASE_INSERT) Then
			xStr = xStr & "   AND M_店舗.企業CD = " & agstrKigyoCd
		End If
	    xStr = xStr & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	    xStr = xStr & "   THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	    xStr = xStr & "   ELSE '9999/99/99' END)>='" & xGetsudoStartDate & "'"
		xStr = xStr & " ORDER BY M_店舗.企業CD, M_店舗.店舗CD"
	Else
		xStr = "SELECT"
		xStr = xStr & "  M_店舗.店舗CD "
		xStr = xStr & ", M_店舗.店舗名称 "
		xStr = xStr & ", M_店舗.FCｵｰﾅｰ企業CD "
        If agstrShainCd <> "" Then
		xStr = xStr & ", ISNULL(VM_従業員別応援先店舗.交通費支払元, M_勤怠基本.交通費支払元) AS 交通費支払元 "
        Else
		xStr = xStr & ", (SELECT M_勤怠基本.交通費支払元 FROM M_勤怠基本 WHERE 企業CD = M_店舗.企業CD) AS 交通費支払元  "
        End If
		xStr = xStr & " FROM M_店舗 WITH(NOLOCK) "
		xStr = xStr & " LEFT JOIN M_店舗詳細 WITH(NOLOCK) "
		xStr = xStr & "   ON M_店舗.企業CD = M_店舗詳細.企業CD"
		xStr = xStr & "  AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
		xStr = xStr & " LEFT JOIN M_企業修正 WITH(NOLOCK) "
		xStr = xStr & "   ON M_店舗.企業CD = M_企業修正.企業CD"
	    xStr = xStr & " LEFT JOIN M_企業修正 FC判定用企業修正 WITH(NOLOCK) "
	    xStr = xStr & "   ON M_店舗.FCｵｰﾅｰ企業CD = FC判定用企業修正.企業CD "
		xStr = xStr & " LEFT JOIN M_勤怠基本 WITH(NOLOCK) "
		xStr = xStr & "   ON M_店舗.企業CD = M_勤怠基本.企業CD"
        If agstrShainCd <> "" Then
		xStr = xStr & " LEFT JOIN VM_従業員別応援先店舗 WITH(NOLOCK) "
		xStr = xStr & "   ON M_店舗.企業CD = VM_従業員別応援先店舗.企業CD"
		xStr = xStr & "  AND M_店舗.店舗CD = VM_従業員別応援先店舗.応援先店舗CD"
		xStr = xStr & "  AND VM_従業員別応援先店舗.社員CD = " & agstrShainCd
        End If
		xStr = xStr & " WHERE M_店舗.企業CD = " & agstrKigyoCd
		xStr = xStr & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
		xStr = xStr & "   THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
		xStr = xStr & "   ELSE '9999/99/99' END)>='" & xGetsudoStartDate & "'"
		xStr = xStr & " ORDER BY M_店舗.企業CD, M_店舗.店舗CD"
	End If
	
    'SQL実行
    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, rListCnt, rListTbl, "afGetTenpoData(config_shain_Control.asp)", SESSION("PROCID"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		'SQL_SUCCESS
    Case SQL_DATA_NONE
		'店舗マスタが登録されていません
		agstrMessage = Replace(MSG_INF005, "{0}", "店舗")
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    agstrMessage = MSG_ERR001
        Else
		    agstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select
	
	afGetTenpoData = True
	
End Function

Function afGetTenpoDataForShainSearch(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetTenpoDataForShainSearch
'*	機能概要		: 店舗マスタデータ取得処理(従業員検索用)
'*	引数			: ByRef rListTbl：店舗マスタデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2011/05/13 Rev 11.5.13  新規作成 by 吉村
'*                  : Rev 15.11.17 エラー検知対応 by 力久
'************************************************************************
Dim xGetsudoStartDate
Dim xResultCode
	
	afGetTenpoDataForShainSearch = False
	
	If agblnDummyMode Or Not(afIsTMF611()) Then
		'ダミーデータ
		Erase rListTbl
		rListCnt = 0
		afGetTenpoDataForShainSearch = True
		Exit Function
	End If
	
	'月度開始日取得
	xGetsudoStartDate = afGetGetsudoStartDate(agstrKigyoCd)
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & "  企業CD"
	xStr = xStr & ", 店舗CD"
	xStr = xStr & ", 店舗名称"
	xStr = xStr & " FROM ("
	'SELECT
	xStr = xStr & "SELECT"
	xStr = xStr & "  0 AS 企業CD"
	xStr = xStr & ", 'NOSELECT' AS 店舗CD"
	xStr = xStr & ", '選択なし(全員)' AS 店舗名称"
	xStr = xStr & ", '+00000000+0000' AS SORT"
	'UNION
	xStr = xStr & " UNION"
	xStr = xStr & " SELECT"
	xStr = xStr & "  0 AS 企業CD"
	xStr = xStr & ", 'NOSELECT2' AS 店舗CD"
	xStr = xStr & ", '選択なし(社員)' AS 店舗名称"
	xStr = xStr & ", '+00000000+0001' AS SORT"
	'UNION
	xStr = xStr & " UNION"
	xStr = xStr & " SELECT"
	xStr = xStr & "  0 AS 企業CD"
	xStr = xStr & ", CONVERT(VARCHAR,M_店舗.企業CD)+':'+CONVERT(VARCHAR,M_店舗.店舗CD) AS 店舗CD"
	xStr = xStr & ", M_店舗.店舗名称"
	xStr = xStr & ", '+' + RIGHT('0000000'+CONVERT(VARCHAR,M_店舗.企業CD),8) + '-' + RIGHT('000'+CONVERT(VARCHAR,M_店舗.店舗CD),4) AS SORT"
	xStr = xStr & " FROM M_店舗"
	xStr = xStr & " LEFT JOIN M_店舗詳細"
	xStr = xStr & "   ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xStr = xStr & "  AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xStr = xStr & " LEFT JOIN M_企業修正"
	xStr = xStr & "   ON M_店舗.企業CD = M_企業修正.企業CD"
    xStr = xStr & "  LEFT JOIN M_企業修正 FC設定 "
    xStr = xStr & "    ON M_店舗.FCｵｰﾅｰ企業CD = FC設定.企業CD "
    xStr = xStr & "  INNER JOIN M_勤怠基本 "
    xStr = xStr & "    ON M_勤怠基本.企業CD = CASE WHEN FC設定.ＦＣ店舗設定 = 1 THEN M_店舗.FCｵｰﾅｰ企業CD ELSE M_店舗.企業CD END "
	xStr = xStr & " WHERE FCｵｰﾅｰ企業CD = " & SESSION("WK_ComCD")
	xStr = xStr & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xStr = xStr & "   THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xStr = xStr & "   ELSE '9999/99/99' END)>='" & xGetsudoStartDate & "'"
	'UNION
	xStr = xStr & " UNION"
	xStr = xStr & " SELECT"
	xStr = xStr & "  企業CD"
	xStr = xStr & ", 'NOSELECT' AS 店舗CD"
	xStr = xStr & ", '選択なし(全員)' AS 店舗名称"
	xStr = xStr & ", '-' + RIGHT('0000000'+CONVERT(VARCHAR,企業CD),8) + '+0000' AS SORT"
	xStr = xStr & " FROM M_店舗"
	xStr = xStr & " WHERE FCｵｰﾅｰ企業CD=" & SESSION("WK_ComCD")
	'UNION
	xStr = xStr & " UNION"
	xStr = xStr & " SELECT"
	xStr = xStr & "  企業CD"
	xStr = xStr & ", 'NOSELECT2' AS 店舗CD"
	xStr = xStr & ", '選択なし(社員)' AS 店舗名称"
	xStr = xStr & ", '-' + RIGHT('0000000'+CONVERT(VARCHAR,企業CD),8) + '+0001' AS SORT"
	xStr = xStr & " FROM M_店舗"
	xStr = xStr & " WHERE FCｵｰﾅｰ企業CD=" & SESSION("WK_ComCD")
	'UNION
	xStr = xStr & " UNION"
	xStr = xStr & " SELECT"
	xStr = xStr & "  M_店舗.企業CD AS 企業CD"
	xStr = xStr & ", CONVERT(VARCHAR,M_店舗.企業CD)+':'+CONVERT(VARCHAR,M_店舗.店舗CD) AS 店舗CD"
	xStr = xStr & ", M_店舗.店舗名称"
	xStr = xStr & ", '-' + RIGHT('00000000'+CONVERT(VARCHAR,M_店舗.企業CD),8) + '-' + RIGHT('000'+CONVERT(VARCHAR,M_店舗.店舗CD),4) AS SORT"
	xStr = xStr & " FROM M_店舗"
	xStr = xStr & " LEFT JOIN M_店舗詳細"
	xStr = xStr & "   ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xStr = xStr & "  AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xStr = xStr & " LEFT JOIN M_企業修正"
	xStr = xStr & "   ON M_店舗.企業CD = M_企業修正.企業CD"
    xStr = xStr & " LEFT JOIN M_企業修正 FC設定 "
    xStr = xStr & "   ON M_店舗.FCｵｰﾅｰ企業CD = FC設定.企業CD "
    xStr = xStr & " INNER JOIN M_勤怠基本 "
    xStr = xStr & "   ON M_勤怠基本.企業CD = CASE WHEN FC設定.ＦＣ店舗設定 = 1 THEN M_店舗.FCｵｰﾅｰ企業CD ELSE M_店舗.企業CD END "
	xStr = xStr & " WHERE FCｵｰﾅｰ企業CD = " & SESSION("WK_ComCD")
	xStr = xStr & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xStr = xStr & "   THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xStr = xStr & "   ELSE '9999/99/99' END)>='" & xGetsudoStartDate & "'"
	'UNION
	xStr = xStr & ") AS 店舗"
	xStr = xStr & " ORDER BY 店舗.SORT"
	
    'SQL実行
    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, rListCnt, rListTbl, "afGetTenpoDataForShainSearch(config_shain_Control.asp)", SESSION("PROCID"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		'SQL_SUCCESS
    Case SQL_DATA_NONE
		'店舗マスタが登録されていません
		agstrMessage = Replace(MSG_INF005, "{0}", "店舗")
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    agstrMessage = MSG_ERR001
        Else
		    agstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select
	
	afGetTenpoDataForShainSearch = True
	
End Function

Function afGetBusyoData(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetBusyoData
'*	機能概要		: 部署マスタデータ取得処理
'*	引数			: ByRef rListTbl：部署マスタデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2011/05/13 Rev 11.5.13  新規作成 by 吉村
'*                  : Rev 15.11.17 エラー検知対応 by 力久
'************************************************************************
Dim xIdx
Dim xResultCode
	
	afGetBusyoData = False
	
	If agblnDummyMode Then
		'ダミーデータ
		Erase rListTbl
		rListCnt = 0
		afGetBusyoData = True
		Exit Function
	End If
	
	
	'SQL文
	If afIsTMF611() Then
		xStr = "SELECT"
		xStr = xStr & "  企業CD"
		xStr = xStr & ", 部署CD"
		xStr = xStr & ", 部署名称"
		xStr = xStr & " FROM M_部署"
		xStr = xStr & " WHERE 企業CD IN ("
		For xIdx = 0 To apKigyoCnt - 1
			If xIdx > 0 Then
				xStr = xStr & ", "
			End If
			xStr = xStr & apKigyoTbl(0, xIdx)
		Next
		xStr = xStr & ")"
		xStr = xStr & " ORDER BY 企業CD, 部署CD"
	Else
		xStr = "SELECT"
		xStr = xStr & "  部署CD"
		xStr = xStr & ", 部署名称"
		xStr = xStr & " FROM M_部署"
		xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
		xStr = xStr & " ORDER BY 部署CD"
	End If
	
    'SQL実行
    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, rListCnt, rListTbl, "afGetBusyoData(config_shain_Control.asp)", SESSION("PROCID"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		'SQL_SUCCESS
    Case SQL_DATA_NONE
		'部署マスタが登録されていません
		agstrMessage = Replace(MSG_INF005, "{0}", "部署")
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    agstrMessage = MSG_ERR001
        Else
		    agstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select
	
	afGetBusyoData = True
	
End Function

Function afGetKanriKbnData(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetKanriKbnData
'*	機能概要		: 管理区分マスタデータ取得処理
'*	引数			: ByRef rListTbl：管理区分マスタデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2011/05/13 Rev 11.5.13  新規作成 by 吉村
'*                  : Rev 15.11.17 エラー検知対応 by 力久
'************************************************************************
Dim xIdx
Dim xResultCode
	
	afGetKanriKbnData = False
	
	If agblnDummyMode Then
		'ダミーデータ
		Erase rListTbl
		rListCnt = 0
		afGetKanriKbnData = True
		Exit Function
	End If
	
	
	'SQL文
	If afIsTMF611() Then
		xStr = "SELECT"
		xStr = xStr & "  企業CD"
		xStr = xStr & ", 管理区分CD"
		xStr = xStr & ", 管理区分名称"
		xStr = xStr & " FROM M_管理区分"
		xStr = xStr & " WHERE 企業CD IN ("
		For xIdx = 0 To apKigyoCnt - 1
			If xIdx > 0 Then
				xStr = xStr & ", "
			End If
			xStr = xStr & apKigyoTbl(0, xIdx)
		Next
		xStr = xStr & ")"
		xStr = xStr & " ORDER BY 企業CD, 管理区分CD"
	End If
	
    'SQL実行
    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, rListCnt, rListTbl, "afGetKanriKbnData(config_shain_Control.asp)", SESSION("PROCID"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		'SQL_SUCCESS
    Case SQL_DATA_NONE
		'管理区分未定義（「選択無し」のみ）
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    agstrMessage = MSG_ERR001
        Else
		    agstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select
	
	afGetKanriKbnData = True
	
End Function

Function afGetTenpoNm(ByVal vTenpoCd, ByRef rValue)
'************************************************************************
'*	関数名			: Function afGetTenpoNm
'*	機能概要		: 店舗名称取得処理
'*	引数			: ByVal vTenpoCd：店舗CD(IN)
'*					: ByRef rValue：店舗名称(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2011/05/13 Rev 11.5.13  新規作成 by 吉村
'*                  : Rev 15.11.17 エラー検知対応 by 力久
'************************************************************************
Dim xResultCode

	afGetTenpoNm = False
	
	If agblnDummyMode Then
		'ダミーデータ
		rValue = ""
		afGetTenpoNm = True
		Exit Function
	End If
	
	
	'SQL文
	xStr = "SELECT 店舗名称"
	xStr = xStr & " FROM M_店舗"
	xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
	xStr = xStr & "   AND 店舗CD = " & vTenpoCd
	
    'SQL実行
    xResultCode = cfSelectFirstData_CPT(xStr, Nothing, rValue, "afGetTenpoNm(config_shain_Control.asp)", SESSION("PROCID"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		'SQL_SUCCESS
    Case SQL_DATA_NONE
		'店舗マスタが登録されていません
		agstrMessage = Replace(MSG_INF005, "{0}", "店舗")
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    agstrMessage = MSG_ERR001
        Else
		    agstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select
	
	afGetTenpoNm = True
	
End Function

Function afGetLastNumberData(ByRef rListTbl(), ByVal vKigyoCd, ByVal vTenpoCd)
'************************************************************************
'*	関数名			: Function afGetLastNumberData
'*	機能概要		: 最終番号データ取得処理
'*	引数			: ByRef rListTbl：最終番号データ(OUT)
'*					: ByVal vKigyoCd：企業CD(IN)
'*					: ByVal vTenpoCd：店舗CD(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2011/05/13 Rev 11.5.13  新規作成 by 吉村
'*                  : Rev 15.11.17 エラー検知対応 by 力久
'************************************************************************
Dim xGetsudoStartDate
Dim xListCnt
Dim xResultCode
	
	afGetLastNumberData = False
	
	If agblnDummyMode Then
		'ダミーデータ
		Erase rListTbl
		rListCnt = 0
		afGetLastNumberData = True
		Exit Function
	End If
	
	'月度開始日取得
	xGetsudoStartDate = afGetGetsudoStartDate(agstrKigyoCd)
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & "  M_企業.企業CD"
	xStr = xStr & ", M_企業.企業略称"
	xStr = xStr & ", (SELECT MAX(社員CD) FROM M_社員"
	xStr = xStr & "  WHERE M_社員.社員区分=0 AND M_社員.企業CD = M_企業.企業CD"
	xStr = xStr & "  AND EXISTS"
	xStr = xStr & " (SELECT 'X' FROM M_店舗"
	xStr = xStr & "  LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xStr = xStr & "  LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
	If afIsTMF611() Then
		xStr = xStr & " WHERE M_店舗.FCｵｰﾅｰ企業CD = " & vKigyoCd
	Else
		xStr = xStr & " WHERE M_店舗.企業CD = " & vKigyoCd
	End If
	xStr = xStr & "   AND M_社員.企業CD = M_店舗.企業CD"
	xStr = xStr & "   AND (M_社員.店舗CD = M_店舗.店舗CD OR M_社員.新店舗CD = M_店舗.店舗CD)"
	xStr = xStr & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xStr = xStr & "   THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xStr = xStr & "   ELSE '9999/99/99' END)>='" & xGetsudoStartDate & "'"
	xStr = xStr & " )"
	xStr = xStr & ") AS 企業社員最終番号"
	xStr = xStr & ", (SELECT MAX(社員CD) FROM M_社員"
	xStr = xStr & "  WHERE M_社員.社員区分<>0 AND M_社員.企業CD = M_企業.企業CD"
	xStr = xStr & "  AND EXISTS"
	xStr = xStr & " (SELECT 'X' FROM M_店舗"
	xStr = xStr & "  LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xStr = xStr & "  LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
	If afIsTMF611() Then
		xStr = xStr & " WHERE M_店舗.FCｵｰﾅｰ企業CD = " & vKigyoCd
	Else
		xStr = xStr & " WHERE M_店舗.企業CD = " & vKigyoCd
	End If
	xStr = xStr & "   AND M_社員.企業CD = M_店舗.企業CD"
	xStr = xStr & "   AND (M_社員.店舗CD = M_店舗.店舗CD OR M_社員.新店舗CD = M_店舗.店舗CD)"
	xStr = xStr & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xStr = xStr & "   THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xStr = xStr & "   ELSE '9999/99/99' END)>='" & xGetsudoStartDate & "'"
	xStr = xStr & " )"
	xStr = xStr & ") AS 企業PA最終番号"
	xStr = xStr & ", M_店舗.店舗CD"
	xStr = xStr & ", M_店舗.店舗名称"
	xStr = xStr & ", (SELECT MAX(社員CD) FROM M_社員"
	xStr = xStr & "  WHERE M_社員.社員区分=0 AND M_社員.企業CD = M_企業.企業CD AND (M_社員.店舗CD = M_店舗.店舗CD OR M_社員.新店舗CD = M_店舗.店舗CD)"
	xStr = xStr & ") AS 店舗社員最終番号"
	xStr = xStr & ", (SELECT MAX(社員CD) FROM M_社員"
	xStr = xStr & "  WHERE M_社員.社員区分<>0 AND M_社員.企業CD = M_企業.企業CD AND (M_社員.店舗CD = M_店舗.店舗CD OR M_社員.新店舗CD = M_店舗.店舗CD)"
	xStr = xStr & ") AS 店舗PA最終番号"
	xStr = xStr & " FROM M_店舗"
	xStr = xStr & " LEFT JOIN M_企業"
	xStr = xStr & "   ON M_店舗.企業CD = M_企業.企業CD"
	xStr = xStr & " LEFT JOIN M_店舗詳細"
	xStr = xStr & "   ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xStr = xStr & "  AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xStr = xStr & " LEFT JOIN M_企業修正"
	xStr = xStr & "   ON M_店舗.企業CD = M_企業修正.企業CD"
	If afIsTMF611() Then
		xStr = xStr & " WHERE M_店舗.FCｵｰﾅｰ企業CD = " & vKigyoCd
	Else
		xStr = xStr & " WHERE M_店舗.企業CD = " & vKigyoCd
	End If
	If apintTenpoKbn <> 1 Then
		xStr = xStr & "   AND M_店舗.店舗CD = " & vTenpoCd
	End If
	xStr = xStr & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xStr = xStr & "   THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xStr = xStr & "   ELSE '9999/99/99' END)>='" & xGetsudoStartDate & "'"
	xStr = xStr & " GROUP BY"
	xStr = xStr & "  M_企業.企業CD"
	xStr = xStr & ", M_企業.企業略称"
	xStr = xStr & ", M_店舗.店舗CD"
	xStr = xStr & ", M_店舗.店舗名称"
	xStr = xStr & " ORDER BY"
	xStr = xStr & "  M_企業.企業CD"
	xStr = xStr & ", M_店舗.店舗CD"
	
    'SQL実行
    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, xListCnt, rListTbl, "afGetLastNumberData(config_shain_Control.asp)", SESSION("PROCID"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		'SQL_SUCCESS
    Case SQL_DATA_NONE
	    agstrMessage = MSG_ERR001
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    agstrMessage = MSG_ERR001
        Else
		    agstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select
	
	afGetLastNumberData = True
	
End Function

Function afGetGetsudoStartDate(vKigyoCd)
'************************************************************************
'*	関数名			: Function afGetGetsudoStartDate
'*	機能概要		: 月度開始日を取得
'*	引数			: vKigyoCd：企業CD
'*  戻り値			: 月度開始日または今日の日付
'*	備考			:
'*	更新履歴		: 2011/05/13 Rev 11.5.13  新規作成 by 吉村
'*                  : Rev 15.11.17 エラー検知対応 by 力久
'************************************************************************
Dim xTempCnt
Dim xTempTbl()
Dim xMonth
Dim xStartDay
Dim xEndDay
Dim xResultCode
	
	afGetGetsudoStartDate = Format(Now, "yyyy/mm/dd")
	
	'SQL文
	xStr = "SELECT 決算日,月度ﾌﾗｸﾞ"
	xStr = xStr & " FROM M_企業"
	xStr = xStr & " WHERE 企業CD = " & vKigyoCd

    'SQL実行
    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, xTempCnt, xTempTbl, "afGetGetsudoStartDate(config_shain_Control.asp)", SESSION("PROCID"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS

		'SQL_SUCCESS
		Call csGetGetudo(cfSetDatetime, xTempTbl(0,0), xTempTbl(1,0), xMonth)
		Call csGetGetudoDate(xMonth, xTempTbl(0,0), xTempTbl(1,0), xStartDay, xEndDay)
		
		afGetGetsudoStartDate = xStartDay
    Case SQL_DATA_NONE

    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    agstrMessage = MSG_ERR001
        Else
		    agstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select
	
End Function

Function afCheckTenpoOwner()
'************************************************************************
'*	関数名			: Function afCheckTenpoOwner
'*	機能概要		: 異動チェック
'*	引数			: なし
'*	戻り値			: True:チェックOK、False:チェックNG
'*	備考			:
'*	更新履歴		: Rev 12.1.11  No.303 新勤怠管理 by 吉村
'*					: Rev 12.6.26  異動チェックロジックの修正（ＦＣ店舗設定なし間の異動をＯＫ） by 吉村
'*                  : Rev 15.8.17  №15_035 店舗ごとに部署作成・時間表記対応  CInt→CLng対応 by 藤本
'*                  : Rev 15.11.17 エラー検知対応 by 力久
'************************************************************************
Dim xListCnt
Dim xListTbl()
Dim xResultCode
	
	afCheckTenpoOwner = False
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afCheckTenpoOwner = True
		Exit Function
	End If
	
	'異動なし
	If cfNullToDefault(Request("selTenpo_N"), "0") = "0" Then
		afCheckTenpoOwner = True
		Exit Function
	End If
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " 旧店舗.[店舗CD] AS 旧店舗CD"
	xStr = xStr & ",旧店舗.[FCｵｰﾅｰ企業CD] AS 旧店舗FCｵｰﾅｰ企業CD"
	xStr = xStr & ",ISNULL(旧店舗企業修正.[ＦＣ店舗設定], 0) AS 旧店舗ＦＣ店舗設定"
	xStr = xStr & ",新店舗.[店舗CD] AS 新店舗CD"
	xStr = xStr & ",新店舗.[FCｵｰﾅｰ企業CD] AS 新店舗FCｵｰﾅｰ企業CD"
	xStr = xStr & ",ISNULL(新店舗企業修正.[ＦＣ店舗設定], 0) AS 新店舗ＦＣ店舗設定"
	xStr = xStr & " FROM [M_店舗] AS 旧店舗"
	xStr = xStr & " LEFT JOIN [M_企業修正] AS 旧店舗企業修正"
	xStr = xStr & " ON 旧店舗企業修正.[企業CD] = 旧店舗.[FCｵｰﾅｰ企業CD]"
	xStr = xStr & " LEFT JOIN [M_店舗] AS 新店舗"
	xStr = xStr & " ON 新店舗.[企業CD] = 旧店舗.[企業CD]"
	xStr = xStr & " LEFT JOIN [M_企業修正] AS 新店舗企業修正"
	xStr = xStr & " ON 新店舗企業修正.[企業CD] = 新店舗.[FCｵｰﾅｰ企業CD]"
	xStr = xStr & " WHERE 旧店舗.[企業CD] = " & agstrKigyoCd
	xStr = xStr & " AND 旧店舗.[店舗CD] = " & Request("selTenpo")
	xStr = xStr & " AND 新店舗.[店舗CD] = " & Request("selTenpo_N")
	
	'SELECT実行
    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, xListCnt, xListTbl, "afCheckTenpoOwner(config_shain_Control.asp)", SESSION("PROCID"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		'SQL_SUCCESS
		If CLng(xListTbl(2, 0)) = 1 Or CLng(xListTbl(5, 0)) = 1 Then
			If CLng(xListTbl(1, 0)) <> CLng(xListTbl(4, 0)) Then
				'オーナー企業を跨った異動はできません。
				agstrMessage = MSG_ERR037
				Exit Function
			Else
				If agblnDegugMode Then
					Call csOutputLogTxt(err.number, "同ＦＣオーナー企業内の異動：[" & CLng(xListTbl(0, 0)) & "] → [" & CLng(xListTbl(3, 0)) & "]", "Debug", SESSION("PROCID"))
				End If
			End If
		Else
			If agblnDegugMode Then
				Call csOutputLogTxt(err.number, "ＦＣ店舗設定なし間の異動：[" & CLng(xListTbl(0, 0)) & "] → [" & CLng(xListTbl(3, 0)) & "]", "Debug", SESSION("PROCID"))
			End If
		End If
    Case SQL_DATA_NONE
		'店舗マスタが登録されていません
		agstrMessage = Replace(MSG_INF005, "{0}", "店舗")
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    agstrMessage = MSG_ERR001
        Else
		    agstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select
	
	afCheckTenpoOwner = True
	
End Function

Function afExist_Shain()
'************************************************************************
'*	関数名			: Function afExist_Shain
'*	機能概要		: 社員の存在チェック
'*	引数			: なし
'*	戻り値			: True:レコードあり、False:レコードなし
'*	備考			:
'*	更新履歴		: 2011/05/13 Rev 11.5.13  新規作成 by 吉村
'*                  : Rev 15.11.17 エラー検知対応 by 力久
'************************************************************************
Dim xValue
Dim xResultCode
	
	afExist_Shain = False
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afExist_Shain = True
		Exit Function
	End If
	
	'SQL文
	xStr ="SELECT 社員CD FROM M_社員"
	xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
	xStr = xStr & "   AND 社員CD = " & agstrShainCd
	
	'SELECT実行
    xResultCode = cfSelectFirstData_CPT(xStr, Nothing, xValue, "afExist_Shain(config_shain_Control.asp)", SESSION("PROCID"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		'SQL_SUCCESS
    Case SQL_DATA_NONE
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    agstrMessage = MSG_ERR001
        Else
		    agstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select
	
	afExist_Shain = True
	
End Function

Function asGetShimeF()
'************************************************************************
'*	関数名			: Function asGetShimeF
'*	機能概要		: 締ファイル取得
'*	引数			: なし
'*	戻り値			: True:成功 False:失敗
'*	備考			:
'*	更新履歴		: 2011/05/13 Rev 11.5.13  新規作成 by 吉村
'*                  : Rev 15.11.17 エラー検知対応 by 力久
'************************************************************************
Dim xTempData()
Dim xTemp
Dim apstrTempDay
Dim	apstrShimeDay
Dim	apintGetudoFlg
Dim	apstrShimeDayPA
Dim	apintGetudoFlgPA
Dim xResultCode
	
	asGetShimeF = False	'初期化

	xStr = "SELECT "
	'社員を選択した場合
	If Request("selShainKbn") = "0" Then
		xStr = xStr & "CASE "
		xStr = xStr & "WHEN B_勤怠締F.締年月度 IS NULL OR B_勤怠締F.締年月度='' THEN '0' "
		xStr = xStr & "ELSE B_勤怠締F.締年月度 "
		xStr = xStr & "END "
		xStr = xStr & "FROM B_勤怠締F "
	'パート、アルバイトを選択した場合
	Else
		xStr = xStr & "CASE "
		xStr = xStr & "WHEN B_勤怠締F.締年月度PA IS NULL OR B_勤怠締F.締年月度PA='' THEN '0' "
		xStr = xStr & "ELSE B_勤怠締F.締年月度PA "
		xStr = xStr & "END "
		xStr = xStr & "FROM B_勤怠締F "
	End If

	'店舗指定でチェックするように変更
	xStr = xStr & "WHERE B_勤怠締F.企業CD=" & agstrKigyoCd & "and B_勤怠締F.店舗CD in(0," & aglngTenpoCd & ") "
	xStr = xStr & "order by B_勤怠締F.店舗CD"

    'SQL実行
    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, aglngShimeCnt, agstrShime, "asGetShimeF(config_shain_Control.asp)", SESSION("PROCID"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		agstrLastShime = ""
		agstrLastShimePA = ""
		asGetShimeF = True	'戻値ｾｯﾄ
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    agstrMessage = MSG_ERR001
        Else
		    agstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select

	asGetShimeF = True	'戻値ｾｯﾄ
	
End Function

Function asGetKintaiK()
'************************************************************************
'*	関数名			: Function asGetKintaiK
'*	機能概要		: 勤怠基本マスタ取得（研修者情報）
'*	引数			: なし
'*	戻り値			: True:成功 False:失敗
'*	備考			:
'*	更新履歴		: 2011/05/13 Rev 11.5.13  新規作成 by 吉村
'*					: Rev 14.9.11   研修関係のセレクトの項目追加 by 藤本
'*                  : Rev 15.7.14  FCジーログイン時のエラー対応 by 高木
'*                  : Rev 15.11.17 エラー検知対応 by 力久
'************************************************************************
Dim xTemp
Dim xResultCode

	asGetKintaiK = False
	
	xStr = "SELECT "
	'社員を選択した場合
	If Request("selShainKbn") = "0" Then
		xStr = xStr & "M_勤怠基本.締日,M_勤怠基本.月度ﾌﾗｸﾞ "
	'パート、アルバイトを選択した場合
	Else
		xStr = xStr & "M_勤怠基本.締日PA,M_勤怠基本.月度ﾌﾗｸﾞPA "
	End If
	'研修情報取得
	xStr = xStr & " ,M_勤怠基本.研修完了時処理区分"
    xStr = xStr & " ,M_勤怠基本.社員研修期間区分"
    xStr = xStr & " ,M_勤怠基本.社員研修在籍期間月日区分"
    xStr = xStr & " ,M_勤怠基本.社員研修期間"
    xStr = xStr & " ,M_勤怠基本.ﾊﾟｰﾄ研修期間区分"
    xStr = xStr & " ,M_勤怠基本.ﾊﾟｰﾄ研修在籍期間月日区分"
    xStr = xStr & " ,M_勤怠基本.ﾊﾟｰﾄ研修期間"
    xStr = xStr & " ,M_勤怠基本.ｱﾙﾊﾞｲﾄ研修期間区分"
    xStr = xStr & " ,M_勤怠基本.ｱﾙﾊﾞｲﾄ研修在籍期間月日区分"
    xStr = xStr & " ,M_勤怠基本.ｱﾙﾊﾞｲﾄ研修期間"
	xStr = xStr & "  FROM"
	xStr = xStr & "  M_店舗 "
	xStr = xStr & "  LEFT JOIN M_企業修正 FC判定用企業修正 "
	xStr = xStr & "    ON M_店舗.FCｵｰﾅｰ企業CD = FC判定用企業修正.企業CD "
	xStr = xStr & "    AND FC判定用企業修正.FC店舗設定 = 1 "
	xStr = xStr & "  INNER JOIN M_勤怠基本 "
	xStr = xStr & "    ON IsNull(FC判定用企業修正.企業CD, M_店舗.企業CD) = M_勤怠基本.企業CD "
	If afIsTMF611() Then
		Select Case agstrPhase
		Case P_CON_PHASE_NEW	'-- 新規登録
			xStr = xStr & " WHERE M_店舗.FCｵｰﾅｰ企業CD = " & SESSION("WK_ComCD")
			xStr = xStr & "  AND M_店舗.企業CD=" & apTenpoTbl(0,0)
			xStr = xStr & "  AND M_店舗.店舗CD=" & apTenpoTbl(1,0)
		Case P_CON_PHASE_INSERT, P_CON_PHASE_UPDATE		'-- 登録、更新
			xStr = xStr & " WHERE M_店舗.FCｵｰﾅｰ企業CD = " & SESSION("WK_ComCD")
	       xStr = xStr & "  AND M_店舗.企業CD=" & agstrKigyoCd
			xStr = xStr & "  AND M_店舗.店舗CD=" & aglngTenpoCd
		Case Else		'-- 選択表示（P_CON_PHASE_SELECT）など
			xStr = xStr & " WHERE M_店舗.FCｵｰﾅｰ企業CD = " & SESSION("WK_ComCD")
			xStr = xStr & "  AND M_店舗.企業CD="
			If( IsEmpty(Request("selKigyo")) = false)Then
				xStr = xStr & Request("selKigyo")
			Else
				xStr = xStr & agstrKigyoCd
			End If
    
			xStr = xStr & "  AND M_店舗.店舗CD="
			If( IsEmpty(Request("selTenpo")) = false)Then
				xStr = xStr & Request("selTenpo")
			Else
				xStr = xStr & apDataTbl(P_CON_COL_TENPO,0)
			End If
		End Select
	Else
	xStr = xStr & "WHERE M_店舗.企業CD=" & agstrKigyoCd
	xStr = xStr & "  AND M_店舗.店舗CD="
	If( IsEmpty(Request("selTenpo")) = false)Then
		xStr = xStr & Request("selTenpo")
	Else
		xStr = xStr & apDataTbl(P_CON_COL_TENPO,0)
	End If
	End If

    'SQL実行
    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, xTemp, agstrKintaiK, "asGetKintaiK(config_shain_Control.asp)", SESSION("PROCID"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    agstrMessage = MSG_ERR001
        Else
		    agstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select

	asGetKintaiK = True
End Function

Function asGetShimeShukeiF()
'************************************************************************
'*	関数名			: Function asGetShimeShukeiF
'*	機能概要		: 勤怠締集計ファイル取得
'*	引数			: なし
'*	戻り値			: True:成功 False:失敗
'*	備考			:
'*	更新履歴		: 2011/05/13 Rev 11.5.13  新規作成 by 吉村
'*                  : Rev 15.11.17 エラー検知対応 by 力久
'************************************************************************
Dim xResultCode

	asGetShimeShukeiF = False
	
	xStr = "SELECT "
	xStr = xStr & "企業CD,年月,社員CD FROM B_勤怠締集計F "
	xStr = xStr & "WHERE 年月 >= '" & agstrTankaGatudo & "' AND 社員CD=" & agstrShainCd & " AND 企業CD=" & agstrKigyoCd
	
    'SQL実行
    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, aglngShimeShukeiCnt, agstrShimeShukei, "asGetShimeShukeiF(config_shain_Control.asp)", SESSION("PROCID"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    agstrMessage = MSG_ERR001
        Else
		    agstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select

	asGetShimeShukeiF = True
End Function

'******
'*----- 社員マスタ操作関数群
'******

Function afGetShainData(ByRef rListTbl())
'************************************************************************
'*	関数名			: Function afGetShainData
'*	機能概要		: 社員マスタデータ取得処理
'*	引数			: ByRef rListTbl：従業員データ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.5.13  新規作成 by 吉村
'*					: Rev 11.9.6   検索条件保持対応、管理区分2,3追加対応 by 池松
'*					: Rev 12.1.11  No.303 新勤怠管理 by 吉村
'*					: Rev 14.9.11   研修の項目の追加 by 藤本
'*					: Rev YY.M.DD   勤怠ｼﾌﾄ3次追加項目の追加 by 藤本
'*                  : Rev 15.11.17 エラー検知対応 by 力久
'*                  : Rev 15.12.03 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
Dim xListCnt
Dim xResultCode
	
	afGetShainData = False
	
	If agblnDummyMode Then
		'ダミーデータ
		Erase rListTbl
		Redim Preserve rListTbl(100,0)
		rListCnt = 1
		afGetShainData = True
		Exit Function
	End If
	
	xStr = "SELECT"
	xStr = xStr & "  企業CD, 社員CD, 社員区分, ID番号, 氏名, ｶﾅ氏名, 性別"
	xStr = xStr & ", 既婚情報, 控除, 応援区分, ｼﾌﾄ用ﾗﾝｸ, 出退勤管理区分"
	xStr = xStr & ", 生年月日, 郵便番号, 住所1, 住所2, 電話番号, 携帯電話番号, ﾒｰﾙｱﾄﾞﾚｽ"
	xStr = xStr & ", 入社年月日, 退社年月日"
	xStr = xStr & ", 新店舗開始日, 店舗CD, 部署CD, 新店舗CD, 新部署CD"
	xStr = xStr & ", 給与区分, 新単価開始日"
	xStr = xStr & ", 日給, 基本単価, 単価1, 単価2, 単価3, 単価4, 単価UP適用区分"
	xStr = xStr & ", 新日給, 新基本単価, 新単価1, 新単価2, 新単価3, 新単価4, 新単価UP適用区分"
	xStr = xStr & ", 交通費区分, 交通費"
	xStr = xStr & ", 出勤区分0, 出勤時間開始0, 出勤時間終了0"
	xStr = xStr & ", 出勤区分1, 出勤時間開始1, 出勤時間終了1"
	xStr = xStr & ", 出勤区分2, 出勤時間開始2, 出勤時間終了2"
	xStr = xStr & ", 出勤区分3, 出勤時間開始3, 出勤時間終了3"
	xStr = xStr & ", 出勤区分4, 出勤時間開始4, 出勤時間終了4"
	xStr = xStr & ", 出勤区分5, 出勤時間開始5, 出勤時間終了5"
	xStr = xStr & ", 出勤区分6, 出勤時間開始6, 出勤時間終了6"
	xStr = xStr & ", 出勤区分7, 出勤時間開始7, 出勤時間終了7"
	xStr = xStr & ", 基本開始時間0, 基本終了時間0, 基本勤務時間0"
	xStr = xStr & ", 基本開始時間1, 基本終了時間1, 基本勤務時間1"
	xStr = xStr & ", 基本開始時間2, 基本終了時間2, 基本勤務時間2"
	xStr = xStr & ", 基本開始時間3, 基本終了時間3, 基本勤務時間3"
	xStr = xStr & ", 基本開始時間4, 基本終了時間4, 基本勤務時間4"
	xStr = xStr & ", 基本開始時間5, 基本終了時間5, 基本勤務時間5"
	xStr = xStr & ", 基本開始時間6, 基本終了時間6, 基本勤務時間6"
	xStr = xStr & ", 基本開始時間7, 基本終了時間7, 基本勤務時間7"
	xStr = xStr & ", 休憩開始時間0, 休憩終了時間0"
	xStr = xStr & ", 休憩開始時間1, 休憩終了時間1"
	xStr = xStr & ", 休憩開始時間2, 休憩終了時間2"
	xStr = xStr & ", 休憩開始時間3, 休憩終了時間3"
	xStr = xStr & ", 休憩開始時間4, 休憩終了時間4"
	xStr = xStr & ", 休憩開始時間5, 休憩終了時間5"
	xStr = xStr & ", 休憩開始時間6, 休憩終了時間6"
	xStr = xStr & ", 休憩開始時間7, 休憩終了時間7"
	xStr = xStr & ", 本部承認区分"
	xStr = xStr & ", 管理区分"
	xStr = xStr & ", 月給"
	xStr = xStr & ", 新月給"
	xStr = xStr & ", 備考"
	xStr = xStr & ", 管理区分2"
	xStr = xStr & ", 管理区分3"
	xStr = xStr & ", 評価"
	xStr = xStr & ", 交通費上限"
	xStr = xStr & ", ISNULL(ﾀｲﾑﾚｺｰﾀﾞｰﾊﾟｽﾜｰﾄﾞ,'') "
	xStr = xStr & ", 研修者区分"
	xStr = xStr & ", ISNULL(研修完了日,'') "
	xStr = xStr & ", 研修期間設定区分"
	xStr = xStr & ", 研修期間区分"
	xStr = xStr & ", 研修在籍期間月日区分"
	xStr = xStr & ", ISNULL(研修期間,0) "
	xStr = xStr & ", 出勤ｼﾌﾄﾊﾟﾀｰﾝCD0"
	xStr = xStr & ", 出勤ｼﾌﾄﾊﾟﾀｰﾝCD1"
	xStr = xStr & ", 出勤ｼﾌﾄﾊﾟﾀｰﾝCD2"
	xStr = xStr & ", 出勤ｼﾌﾄﾊﾟﾀｰﾝCD3"
	xStr = xStr & ", 出勤ｼﾌﾄﾊﾟﾀｰﾝCD4"
	xStr = xStr & ", 出勤ｼﾌﾄﾊﾟﾀｰﾝCD5"
	xStr = xStr & ", 出勤ｼﾌﾄﾊﾟﾀｰﾝCD6"
	xStr = xStr & ", 出勤ｼﾌﾄﾊﾟﾀｰﾝCD7"
	xStr = xStr & ", 休憩開始時間0_2, 休憩終了時間0_2"
	xStr = xStr & ", 休憩開始時間0_3, 休憩終了時間0_3"
	xStr = xStr & ", 休憩開始時間1_2, 休憩終了時間1_2"
	xStr = xStr & ", 休憩開始時間1_3, 休憩終了時間1_3"
	xStr = xStr & ", 休憩開始時間2_2, 休憩終了時間2_2"
	xStr = xStr & ", 休憩開始時間2_3, 休憩終了時間2_3"
	xStr = xStr & ", 休憩開始時間3_2, 休憩終了時間3_2"
	xStr = xStr & ", 休憩開始時間3_3, 休憩終了時間3_3"
	xStr = xStr & ", 休憩開始時間4_2, 休憩終了時間4_2"
	xStr = xStr & ", 休憩開始時間4_3, 休憩終了時間4_3"
	xStr = xStr & ", 休憩開始時間5_2, 休憩終了時間5_2"
	xStr = xStr & ", 休憩開始時間5_3, 休憩終了時間5_3"
	xStr = xStr & ", 休憩開始時間6_2, 休憩終了時間6_2"
	xStr = xStr & ", 休憩開始時間6_3, 休憩終了時間6_3"
	xStr = xStr & ", 休憩開始時間7_2, 休憩終了時間7_2"
	xStr = xStr & ", 休憩開始時間7_3, 休憩終了時間7_3"
	xStr = xStr & ", 労働時間警告管理設定CD,人件費警告金額_万円,パスポート有効期間開始,パスポート有効期間終了"
    xStr = xStr & ", ビザ有効期間開始,ビザ有効期間終了,在留有効期間開始,在留有効期間終了 "
    xStr = xStr & ", 新交通費開始日,新交通費 "

	xStr = xStr & " FROM M_社員"
	xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
	xStr = xStr & "   AND 社員CD = " & agstrShainCd
	
    'SQL実行
        xResultCode = cfSelectArrayData_CPT(xStr, Nothing, xListCnt, rListTbl, "afGetShainData(config_shain_Control.asp)", SESSION("PROCID"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		'SQL_SUCCESS
		'生年月日
		If rListTbl(P_CON_COL_BIRTHDAY, 0) = "9999/99/99" Then
			rListTbl(P_CON_COL_BIRTHDAY, 0) = ""
		End If
		'退社年月日
		If rListTbl(P_CON_COL_TAISYABI, 0) = "9999/99/99" Then
			rListTbl(P_CON_COL_TAISYABI, 0) = ""
		End If
		'新店舗開始日
		If rListTbl(P_CON_COL_TENPOKAISHI, 0) = "9999/99/99" Then
			rListTbl(P_CON_COL_TENPOKAISHI, 0) = ""
		End If
		'新単価開始日
		If rListTbl(P_CON_COL_TANKAKAISHI, 0) = "9999/99/99" Then
			rListTbl(P_CON_COL_TANKAKAISHI, 0) = ""
		End If
		'新交通費開始日
		If rListTbl(P_CON_COL_KOUTSUHIKAISHI, 0) = "9999/99/99" Then
			rListTbl(P_CON_COL_KOUTSUHIKAISHI, 0) = ""
		End If		
        apstrTenpoCd = rListTbl(P_CON_COL_TENPO,0)
    Case SQL_DATA_NONE
		'従業員コード「agstrShainCd」は、他のユーザにより<br>データが削除されています
		agstrMessage = Replace(MSG_ERR010, "{0}", agstrShainCd)
		agstrDetail = "afGetShainData(config_shain_Control.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, agstrDetail, "Error", SESSION("PROCID"))
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    agstrMessage = MSG_ERR001
        Else
		    agstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select
	
	afGetShainData = True
	
End Function


Function afInsert_Shain(ByVal vUpdateDate)
'************************************************************************
'*	関数名			: Function afInsert_Shain
'*	機能概要		: M_社員の登録
'*	引数			: ByVal vUpdateDate：更新日付(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.5.13  新規作成 by 吉村
'*					: Rev 11.9.6   検索条件保持対応、管理区分2,3追加対応 by 池松
'*					: Rev 12.1.11  No.303 新勤怠管理 by 吉村
'*					: Rev 14.9.11   研修項目の追加 by 藤本
'*                  : Rev 15.8.17  №15_035 店舗ごとに部署作成・時間表記対応  CInt→CLng対応 by 藤本
'*                  : Rev 15.11.17 エラー検知対応 by 力久
'*                  : Rev 15.12.03 №15_053 勤怠強制更新対応 by 佐藤
'*                  : Rev 21.8.11  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 倉元
'************************************************************************
Dim xHonbuShoninKbn
Dim xKanriKbnSelected
Dim xKanriKbn2Selected
Dim xKanriKbn3Selected
Dim xRecCnt
Dim xKensyuKanryoNenGaPppi
Dim xResultCode
	
	afInsert_Shain = False
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afInsert_Shain = True
		Exit Function
	End If

	xKensyuKanryoNenGaPppi =  cfNullToDefault(Request("dateKensyuKanryoDate_Y"),"9999") & "/" &_
								cfNullToDefault(Request("dateKensyuKanryoDate_M"),"99") & "/" & _
									cfNullToDefault(Request("dateKensyuKanryoDate_D"),"99")
	
	'SQL文
	xStr = "INSERT INTO [M_社員]"
	xStr = xStr & "([企業CD],[社員CD],[社員区分],[ID番号],[氏名],[ｶﾅ氏名],[性別]"
	xStr = xStr & ",[既婚情報],[控除],[応援区分],[ｼﾌﾄ用ﾗﾝｸ],[出退勤管理区分]"
	xStr = xStr & ",[生年月日],[郵便番号],[住所1],[住所2],[電話番号],[携帯電話番号],[ﾒｰﾙｱﾄﾞﾚｽ]"
	xStr = xStr & ",[入社年月日],[退社年月日]"
	xStr = xStr & ",[新店舗開始日],[店舗CD],[部署CD],[新店舗CD],[新部署CD]"
	xStr = xStr & ",[給与区分],[新単価開始日]"
	xStr = xStr & ",[日給],[基本単価],[単価1],[単価2],[単価3],[単価4],[単価UP適用区分]"
	xStr = xStr & ",[新日給],[新基本単価],[新単価1],[新単価2],[新単価3],[新単価4],[新単価UP適用区分]"
	xStr = xStr & ",[交通費区分],[交通費]"
	xStr = xStr & ",[出勤区分0],[出勤時間開始0],[出勤時間終了0]"
	xStr = xStr & ",[出勤区分1],[出勤時間開始1],[出勤時間終了1]"
	xStr = xStr & ",[出勤区分2],[出勤時間開始2],[出勤時間終了2]"
	xStr = xStr & ",[出勤区分3],[出勤時間開始3],[出勤時間終了3]"
	xStr = xStr & ",[出勤区分4],[出勤時間開始4],[出勤時間終了4]"
	xStr = xStr & ",[出勤区分5],[出勤時間開始5],[出勤時間終了5]"
	xStr = xStr & ",[出勤区分6],[出勤時間開始6],[出勤時間終了6]"
	xStr = xStr & ",[出勤区分7],[出勤時間開始7],[出勤時間終了7]"
	xStr = xStr & ",[基本開始時間0],[基本終了時間0],[基本勤務時間0]"
	xStr = xStr & ",[基本開始時間1],[基本終了時間1],[基本勤務時間1]"
	xStr = xStr & ",[基本開始時間2],[基本終了時間2],[基本勤務時間2]"
	xStr = xStr & ",[基本開始時間3],[基本終了時間3],[基本勤務時間3]"
	xStr = xStr & ",[基本開始時間4],[基本終了時間4],[基本勤務時間4]"
	xStr = xStr & ",[基本開始時間5],[基本終了時間5],[基本勤務時間5]"
	xStr = xStr & ",[基本開始時間6],[基本終了時間6],[基本勤務時間6]"
	xStr = xStr & ",[基本開始時間7],[基本終了時間7],[基本勤務時間7]"
	xStr = xStr & ",[休憩開始時間0],[休憩終了時間0]"
	xStr = xStr & ",[休憩開始時間1],[休憩終了時間1]"
	xStr = xStr & ",[休憩開始時間2],[休憩終了時間2]"
	xStr = xStr & ",[休憩開始時間3],[休憩終了時間3]"
	xStr = xStr & ",[休憩開始時間4],[休憩終了時間4]"
	xStr = xStr & ",[休憩開始時間5],[休憩終了時間5]"
	xStr = xStr & ",[休憩開始時間6],[休憩終了時間6]"
	xStr = xStr & ",[休憩開始時間7],[休憩終了時間7]"
	xStr = xStr & ",[本部承認区分]"
	xStr = xStr & ",[管理区分]"
	xStr = xStr & ",[月給]"
	xStr = xStr & ",[新月給]"
	xStr = xStr & ",[備考]"
	xStr = xStr & ",[管理区分2]"
	xStr = xStr & ",[管理区分3]"
	xStr = xStr & ",[評価]"
	xStr = xStr & ",[交通費上限]"
	xStr = xStr & ",[研修者区分]"
	xStr = xStr & ",[研修完了日]"
	xStr = xStr & ",[研修期間設定区分]"
	xStr = xStr & ",[研修期間区分]"
	xStr = xStr & ",[研修在籍期間月日区分]"
	xStr = xStr & ",[研修期間]"
	xStr = xStr & ",[出勤ｼﾌﾄﾊﾟﾀｰﾝCD0] "
	xStr = xStr & ",[出勤ｼﾌﾄﾊﾟﾀｰﾝCD1] "
	xStr = xStr & ",[出勤ｼﾌﾄﾊﾟﾀｰﾝCD2] "
	xStr = xStr & ",[出勤ｼﾌﾄﾊﾟﾀｰﾝCD3] "
	xStr = xStr & ",[出勤ｼﾌﾄﾊﾟﾀｰﾝCD4] "
	xStr = xStr & ",[出勤ｼﾌﾄﾊﾟﾀｰﾝCD5] "
	xStr = xStr & ",[出勤ｼﾌﾄﾊﾟﾀｰﾝCD6] "
	xStr = xStr & ",[出勤ｼﾌﾄﾊﾟﾀｰﾝCD7] "
	xStr = xStr & ",[休憩開始時間0_2] "
	xStr = xStr & ",[休憩終了時間0_2] "
	xStr = xStr & ",[休憩開始時間0_3] "
	xStr = xStr & ",[休憩終了時間0_3] "
	xStr = xStr & ",[休憩開始時間1_2] "
	xStr = xStr & ",[休憩終了時間1_2] "
	xStr = xStr & ",[休憩開始時間1_3] "
	xStr = xStr & ",[休憩終了時間1_3] "
	xStr = xStr & ",[休憩開始時間2_2] "
	xStr = xStr & ",[休憩終了時間2_2] "
	xStr = xStr & ",[休憩開始時間2_3] "
	xStr = xStr & ",[休憩終了時間2_3] "
	xStr = xStr & ",[休憩開始時間3_2] "
	xStr = xStr & ",[休憩終了時間3_2] "
	xStr = xStr & ",[休憩開始時間3_3] "
	xStr = xStr & ",[休憩終了時間3_3] "
	xStr = xStr & ",[休憩開始時間4_2] "
	xStr = xStr & ",[休憩終了時間4_2] "
	xStr = xStr & ",[休憩開始時間4_3] "
	xStr = xStr & ",[休憩終了時間4_3] "
	xStr = xStr & ",[休憩開始時間5_2] "
	xStr = xStr & ",[休憩終了時間5_2] "
	xStr = xStr & ",[休憩開始時間5_3] "
	xStr = xStr & ",[休憩終了時間5_3] "
	xStr = xStr & ",[休憩開始時間6_2] "
	xStr = xStr & ",[休憩終了時間6_2] "
	xStr = xStr & ",[休憩開始時間6_3] "
	xStr = xStr & ",[休憩終了時間6_3] "
	xStr = xStr & ",[休憩開始時間7_2] "
	xStr = xStr & ",[休憩終了時間7_2] "
	xStr = xStr & ",[休憩開始時間7_3] "
	xStr = xStr & ",[休憩終了時間7_3] "
	xStr = xStr & ",[労働時間警告管理設定CD] "
	xStr = xStr & ",[人件費警告金額_万円] "
	xStr = xStr & ",[パスポート有効期間開始] "
	xStr = xStr & ",[パスポート有効期間終了] "
	xStr = xStr & ",[ビザ有効期間開始] "
	xStr = xStr & ",[ビザ有効期間終了] "
	xStr = xStr & ",[在留有効期間開始] "
	xStr = xStr & ",[在留有効期間終了] "
	xStr = xStr & ",[新交通費開始日] "
	xStr = xStr & ",[新交通費] "
	xStr = xStr & ",[表示用社員CD] "
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付])"
	xStr = xStr & "VALUES"
	xStr = xStr & "(" & agstrKigyoCd															'<企業CD, numeric,>
	xStr = xStr & "," & agstrShainCd															'<社員CD, numeric,>
	xStr = xStr & "," & Request("selShainKbn")													'<社員区分, numeric,>
	xStr = xStr & "," & Request("hidID")														'<ID番号, numeric,>
	xStr = xStr & "," & "'" & Request("hidShainNm") & "'"										'<氏名, varchar(20),>
	xStr = xStr & "," & "'" & Request("hidKana") & "'"											'<ｶﾅ氏名, varchar(20),>
	xStr = xStr & "," & Request("selSeibetsu")													'<性別, numeric,>
	xStr = xStr & "," & Request("selKikon")														'<既婚情報, numeric,>
	xStr = xStr & "," & Request("selKoujo")														'<控除, numeric,>
	xStr = xStr & "," & Request("selOuen")														'<応援区分, numeric,>
	xStr = xStr & "," & Request("selShift")														'<ｼﾌﾄ用ﾗﾝｸ, numeric,>
	xStr = xStr & "," & Request("selShuttaikin")												'<出退勤管理区分, numeric,>
	xStr = xStr & "," & "'" & cfNullToDefault(Request("hidBirthday"), "9999/99/99") & "'"		'<生年月日, varchar(10),>
	xStr = xStr & "," & "'" & Request("hidYubin") & "'"											'<郵便番号, varchar(8),>
	xStr = xStr & "," & "'" & Request("hidAddress1") & "'"										'<住所1, varchar(50),>
	xStr = xStr & "," & "'" & Request("hidAddress2") & "'"										'<住所2, varchar(50),>
	xStr = xStr & "," & "'" & Request("hidTel") & "'"											'<電話番号, varchar(13),>
	xStr = xStr & "," & "'" & Request("hidKeitai") & "'"										'<携帯電話番号, varchar(13),>
	xStr = xStr & "," & "'" & Request("hidMail") & "'"											'<ﾒｰﾙｱﾄﾞﾚｽ, varchar(50),>
	xStr = xStr & "," & "'" & Request("hidNyusyabi") & "'"										'<入社年月日, varchar(10),>
	xStr = xStr & "," & "'" & cfNullToDefault(Request("hidTaisyabi"), "9999/99/99") & "'"		'<退社年月日, varchar(10),>
	xStr = xStr & "," & "'" & cfNullToDefault(Request("selTenpoKaishi"), "9999/99/99") & "'"	'<新店舗開始日, varchar(10),>
	xStr = xStr & "," & Request("selTenpo")														'<店舗CD, numeric,>
	xStr = xStr & "," & Request("selBusyo")														'<部署CD, numeric,>
	xStr = xStr & "," & cfNullToDefault(Request("selTenpo_N"), "0")								'<新店舗CD, numeric,>
	xStr = xStr & "," & cfNullToDefault(Request("selBusyo_N"), "0")								'<新部署CD, numeric,>
	xStr = xStr & "," & Request("selKyuyo")														'<給与区分, numeric,>
	xStr = xStr & "," & "'" & cfNullToDefault(Request("hidTankaKaishi"), "9999/99/99") & "'"	'<新単価開始日, varchar(10),>
	xStr = xStr & "," & Request("hidDaily")									'<日給, numeric,>
	xStr = xStr & "," & Request("hidKihonTanka")							'<基本単価, numeric,>
	xStr = xStr & "," & Request("hidTanka1")								'<単価1, numeric,>
	xStr = xStr & "," & Request("hidTanka2")								'<単価2, numeric,>
	xStr = xStr & "," & Request("hidTanka3")								'<単価3, numeric,>
	xStr = xStr & "," & Request("hidTanka4")								'<単価4, numeric,>
	xStr = xStr & "," & Request("hidUpKbn")									'<単価UP適用区分, numeric,>
	xStr = xStr & "," & cfNullToDefault(Request("hidDaily_N"), "0")			'<新日給, numeric,>
	xStr = xStr & "," & cfNullToDefault(Request("hidKihonTanka_N"), "0")	'<新基本単価, numeric,>
	xStr = xStr & "," & cfNullToDefault(Request("hidTanka1_N"), "0")		'<新単価1, numeric,>
	xStr = xStr & "," & cfNullToDefault(Request("hidTanka2_N"), "0")		'<新単価2, numeric,>
	xStr = xStr & "," & cfNullToDefault(Request("hidTanka3_N"), "0")		'<新単価3, numeric,>
	xStr = xStr & "," & cfNullToDefault(Request("hidTanka4_N"), "0")		'<新単価4, numeric,>
	xStr = xStr & "," & cfNullToDefault(Request("hidUpKbn_N"), "0")			'<新単価UP適用区分, numeric,>
	xStr = xStr & "," & Request("selKoutsuhiKbn")							'<交通費区分, numeric,>
	xStr = xStr & "," & Request("hidKoutsuhi")								'<交通費, numeric,>
	'出勤区分0～7、出勤時間開始0～7、出勤時間終了0～7
	xStr = xStr & "," & Request("hidShukkinKbn_Sun")																'<出勤区分0, numeric,>
	xStr = xStr & "," & "'" & cfIIf(CLng(Request("hidShukkinKbn_Sun"))=1, "", Request("hidShukkin_F_Sun")) & "'"	'<出勤時間開始0, varchar(5),>
	xStr = xStr & "," & "'" & cfIIf(CLng(Request("hidShukkinKbn_Sun"))=1, "", Request("hidShukkin_T_Sun")) & "'"	'<出勤時間終了0, varchar(5),>
	xStr = xStr & "," & Request("hidShukkinKbn_Mon")																'<出勤区分1, numeric,>
	xStr = xStr & "," & "'" & cfIIf(CLng(Request("hidShukkinKbn_Mon"))=1, "", Request("hidShukkin_F_Mon")) & "'"	'<出勤時間開始1, varchar(5),>
	xStr = xStr & "," & "'" & cfIIf(CLng(Request("hidShukkinKbn_Mon"))=1, "", Request("hidShukkin_T_Mon")) & "'"	'<出勤時間終了1, varchar(5),>
	xStr = xStr & "," & Request("hidShukkinKbn_Tue")																'<出勤区分2, numeric,>
	xStr = xStr & "," & "'" & cfIIf(CLng(Request("hidShukkinKbn_Tue"))=1, "", Request("hidShukkin_F_Tue")) & "'"	'<出勤時間開始2, varchar(5),>
	xStr = xStr & "," & "'" & cfIIf(CLng(Request("hidShukkinKbn_Tue"))=1, "", Request("hidShukkin_T_Tue")) & "'"	'<出勤時間終了2, varchar(5),>
	xStr = xStr & "," & Request("hidShukkinKbn_Wed")																'<出勤区分3, numeric,>
	xStr = xStr & "," & "'" & cfIIf(CLng(Request("hidShukkinKbn_Wed"))=1, "", Request("hidShukkin_F_Wed")) & "'"	'<出勤時間開始3, varchar(5),>
	xStr = xStr & "," & "'" & cfIIf(CLng(Request("hidShukkinKbn_Wed"))=1, "", Request("hidShukkin_T_Wed")) & "'"	'<出勤時間終了3, varchar(5),>
	xStr = xStr & "," & Request("hidShukkinKbn_Thu")																'<出勤区分4, numeric,>
	xStr = xStr & "," & "'" & cfIIf(CLng(Request("hidShukkinKbn_Thu"))=1, "", Request("hidShukkin_F_Thu")) & "'"	'<出勤時間開始4, varchar(5),>
	xStr = xStr & "," & "'" & cfIIf(CLng(Request("hidShukkinKbn_Thu"))=1, "", Request("hidShukkin_T_Thu")) & "'"	'<出勤時間終了4, varchar(5),>
	xStr = xStr & "," & Request("hidShukkinKbn_Fri")																'<出勤区分5, numeric,>
	xStr = xStr & "," & "'" & cfIIf(CLng(Request("hidShukkinKbn_Fri"))=1, "", Request("hidShukkin_F_Fri")) & "'"	'<出勤時間開始5, varchar(5),>
	xStr = xStr & "," & "'" & cfIIf(CLng(Request("hidShukkinKbn_Fri"))=1, "", Request("hidShukkin_T_Fri")) & "'"	'<出勤時間終了5, varchar(5),>
	xStr = xStr & "," & Request("hidShukkinKbn_Sat")																'<出勤区分6, numeric,>
	xStr = xStr & "," & "'" & cfIIf(CLng(Request("hidShukkinKbn_Sat"))=1, "", Request("hidShukkin_F_Sat")) & "'"	'<出勤時間開始6, varchar(5),>
	xStr = xStr & "," & "'" & cfIIf(CLng(Request("hidShukkinKbn_Sat"))=1, "", Request("hidShukkin_T_Sat")) & "'"	'<出勤時間終了6, varchar(5),>
	xStr = xStr & "," & Request("hidShukkinKbn_Syu")																'<出勤区分7, numeric,>
	xStr = xStr & "," & "'" & cfIIf(CLng(Request("hidShukkinKbn_Syu"))=1, "", Request("hidShukkin_F_Syu")) & "'"	'<出勤時間開始7, varchar(5),>
	xStr = xStr & "," & "'" & cfIIf(CLng(Request("hidShukkinKbn_Syu"))=1, "", Request("hidShukkin_T_Syu")) & "'"	'<出勤時間終了7, varchar(5),>
	'基本開始時間0～7、基本終了時間0～7、基本勤務時間0～7
	xStr = xStr & "," & "'" & Request("hidBase_F_Sun") & "'"				'<基本開始時間0, varchar(5),>
	xStr = xStr & "," & "'" & Request("hidBase_T_Sun") & "'"				'<基本終了時間0, varchar(5),>
	xStr = xStr & "," & Request("hidBaseKinmu_Sun")							'<基本勤務時間0, money,>
	xStr = xStr & "," & "'" & Request("hidBase_F_Mon") & "'"				'<基本開始時間1, varchar(5),>
	xStr = xStr & "," & "'" & Request("hidBase_T_Mon") & "'"				'<基本終了時間1, varchar(5),>
	xStr = xStr & "," & Request("hidBaseKinmu_Mon")							'<基本勤務時間1, money,>
	xStr = xStr & "," & "'" & Request("hidBase_F_Tue") & "'"				'<基本開始時間2, varchar(5),>
	xStr = xStr & "," & "'" & Request("hidBase_T_Tue") & "'"				'<基本終了時間2, varchar(5),>
	xStr = xStr & "," & Request("hidBaseKinmu_Tue")							'<基本勤務時間2, money,>
	xStr = xStr & "," & "'" & Request("hidBase_F_Wed") & "'"				'<基本開始時間3, varchar(5),>
	xStr = xStr & "," & "'" & Request("hidBase_T_Wed") & "'"				'<基本終了時間3, varchar(5),>
	xStr = xStr & "," & Request("hidBaseKinmu_Wed")							'<基本勤務時間3, money,>
	xStr = xStr & "," & "'" & Request("hidBase_F_Thu") & "'"				'<基本開始時間4, varchar(5),>
	xStr = xStr & "," & "'" & Request("hidBase_T_Thu") & "'"				'<基本終了時間4, varchar(5),>
	xStr = xStr & "," & Request("hidBaseKinmu_Thu")							'<基本勤務時間4, money,>
	xStr = xStr & "," & "'" & Request("hidBase_F_Fri") & "'"				'<基本開始時間5, varchar(5),>
	xStr = xStr & "," & "'" & Request("hidBase_T_Fri") & "'"				'<基本終了時間5, varchar(5),>
	xStr = xStr & "," & Request("hidBaseKinmu_Fri")							'<基本勤務時間5, money,>
	xStr = xStr & "," & "'" & Request("hidBase_F_Sat") & "'"				'<基本開始時間6, varchar(5),>
	xStr = xStr & "," & "'" & Request("hidBase_T_Sat") & "'"				'<基本終了時間6, varchar(5),>
	xStr = xStr & "," & Request("hidBaseKinmu_Sat")							'<基本勤務時間6, money,>
	xStr = xStr & "," & "'" & Request("hidBase_F_Syu") & "'"				'<基本開始時間7, varchar(5),>
	xStr = xStr & "," & "'" & Request("hidBase_T_Syu") & "'"				'<基本終了時間7, varchar(5),>
	xStr = xStr & "," & Request("hidBaseKinmu_Syu")							'<基本勤務時間7, money,>
	'休憩開始時間0～7、休憩終了時間0～7
	xStr = xStr & "," & "'" & Request("hidRest1_F_Sun") & "'"				'<休憩開始時間0, varchar(5),>
	xStr = xStr & "," & "'" & Request("hidRest1_T_Sun") & "'"				'<休憩終了時間0, varchar(5),>
	xStr = xStr & "," & "'" & Request("hidRest1_F_Mon") & "'"				'<休憩開始時間1, varchar(5),>
	xStr = xStr & "," & "'" & Request("hidRest1_T_Mon") & "'"				'<休憩終了時間1, varchar(5),>
	xStr = xStr & "," & "'" & Request("hidRest1_F_Tue") & "'"				'<休憩開始時間2, varchar(5),>
	xStr = xStr & "," & "'" & Request("hidRest1_T_Tue") & "'"				'<休憩終了時間2, varchar(5),>
	xStr = xStr & "," & "'" & Request("hidRest1_F_Wed") & "'"				'<休憩開始時間3, varchar(5),>
	xStr = xStr & "," & "'" & Request("hidRest1_T_Wed") & "'"				'<休憩終了時間3, varchar(5),>
	xStr = xStr & "," & "'" & Request("hidRest1_F_Thu") & "'"				'<休憩開始時間4, varchar(5),>
	xStr = xStr & "," & "'" & Request("hidRest1_T_Thu") & "'"				'<休憩終了時間4, varchar(5),>
	xStr = xStr & "," & "'" & Request("hidRest1_F_Fri") & "'"				'<休憩開始時間5, varchar(5),>
	xStr = xStr & "," & "'" & Request("hidRest1_T_Fri") & "'"				'<休憩終了時間5, varchar(5),>
	xStr = xStr & "," & "'" & Request("hidRest1_F_Sat") & "'"				'<休憩開始時間6, varchar(5),>
	xStr = xStr & "," & "'" & Request("hidRest1_T_Sat") & "'"				'<休憩終了時間6, varchar(5),>
	xStr = xStr & "," & "'" & Request("hidRest1_F_Syu") & "'"				'<休憩開始時間7, varchar(5),>
	xStr = xStr & "," & "'" & Request("hidRest1_T_Syu") & "'"				'<休憩終了時間7, varchar(5),>
	'本部承認区分
	' 承認機能有効の場合、本部起動ならば"1"。店舗ならば"0"。無効の場合、常に"1"。
	If CLng(apintShoninKbn) = 1 Then
		If CLng(apintTenpoKbn) = 1 Then
			xHonbuShoninKbn = 1
		Else
			xHonbuShoninKbn = 0
		End If
	Else
		xHonbuShoninKbn = 1
	End If
	xStr = xStr & "," & xHonbuShoninKbn									'<本部承認区分, numeric,>
	'管理区分
	xKanriKbnSelected = Request("selKanriKubun")
	If (IsNull(xKanriKbnSelected) OR IsEmpty(xKanriKbnSelected) OR xKanriKbnSelected = "NOSELECT") Then
		xKanriKbnSelected = "0"
	End If
	'管理区分2
	xKanriKbn2Selected = Request("selKanriKubun2")
	If (IsNull(xKanriKbn2Selected) OR IsEmpty(xKanriKbn2Selected) OR xKanriKbn2Selected = "NOSELECT") Then
		xKanriKbn2Selected = "0"
	End If
	'管理区分3
	xKanriKbn3Selected = Request("selKanriKubun3")
	If (IsNull(xKanriKbn3Selected) OR IsEmpty(xKanriKbn3Selected) OR xKanriKbn3Selected = "NOSELECT") Then
		xKanriKbn3Selected = "0"
	End If
	
	xStr = xStr & "," & xKanriKbnSelected								'<管理区分, numeric,>
	xStr = xStr & "," & Request("hidGekkyu")							'<月給, numeric,>
	xStr = xStr & "," & cfNullToDefault(Request("hidGekkyu_N"), "0")	'<新月給, numeric,>
	xStr = xStr & "," & "'" & Request("txtBiko") & "'"					'<備考, varchar(100),>
	xStr = xStr & "," & xKanriKbn2Selected								'<管理区分2, numeric,>
	xStr = xStr & "," & xKanriKbn3Selected								'<管理区分3, numeric,>
	xStr = xStr & "," & "'" & Request("txtHyoka") & "'"					'<評価, varchar(20),>
	xStr = xStr & "," & Request("hidKoutsuhiLimit")						'<交通費上限, money,>

	'研修情報
	if( CStr(Request("KensyuKihonInfoExist")) = "1" )Then
		xStr = xStr & "," & Request("rdoKensyusyaYesNo")		
		If(CStr(Request("rdoKensyusyaYesNo")) = "1")Then
			xStr = xStr & "," & "'" & "9999/99/99" & "'"
			xStr = xStr & "," & Request("rdoKensyukikanSettei")
			If( Request("rdoKensyukikanSettei") = "1" )Then	'個人設定の場合は詳細も登録
				xStr = xStr & "," & Request("rdoKensyuKikan")
				xStr = xStr & "," & Request("GatuhiTanni")
				xStr = xStr & "," & cfNullToDefault(Request("KensyuKikan"), "NULL")
			Else
				xStr = xStr & ", 0 "
				xStr = xStr & ", 0 "
				xStr = xStr & ", 0 "
			End If
		Else
			xStr = xStr & "," & "'" & xKensyuKanryoNenGaPppi & "'"
			xStr = xStr & ", 0 "
			xStr = xStr & ", 0 "
			xStr = xStr & ", 0 "
			xStr = xStr & ", 0 "
		End If
	Else
		xStr = xStr & ", 0 "
		xStr = xStr & ", " & "'" & "9999/99/99" & "'"
		xStr = xStr & ", 0 "
		xStr = xStr & ", 0 "
		xStr = xStr & ", 0 "
		xStr = xStr & ", 0 "
	End If
	
	'---シフトパターンCD 0～7
	
	xStr = xStr & "," & CStr(Request("selShiftPattern_Sun"))
	xStr = xStr & "," & CStr(Request("selShiftPattern_Mon"))
	xStr = xStr & "," & CStr(Request("selShiftPattern_Tue"))
	xStr = xStr & "," & CStr(Request("selShiftPattern_Wed"))
	xStr = xStr & "," & CStr(Request("selShiftPattern_Thu"))
	xStr = xStr & "," & CStr(Request("selShiftPattern_Fri"))
	xStr = xStr & "," & CStr(Request("selShiftPattern_Sat"))
	xStr = xStr & "," & CStr(Request("selShiftPattern_Syu"))
	
	'---休憩開始時間2_0～7、休憩終了時間3_0～7
	'--日
	xStr = xStr & "," & "'" & Request("hidRest2_F_Sun") & "'"				'<休憩開始時間0_2, varchar(5),>
	xStr = xStr & "," & "'" & Request("hidRest2_T_Sun") & "'"				'<休憩終了時間0_2, varchar(5),>
	xStr = xStr & "," & "'" & Request("hidRest3_F_Sun") & "'"				'<休憩開始時間0_3, varchar(5),>
	xStr = xStr & "," & "'" & Request("hidRest3_T_Sun") & "'"				'<休憩終了時間0_3, varchar(5),>
	'--月
	xStr = xStr & "," & "'" & Request("hidRest2_F_Mon") & "'"				'<休憩開始時間1_2, varchar(5),>
	xStr = xStr & "," & "'" & Request("hidRest2_T_Mon") & "'"				'<休憩終了時間1_2, varchar(5),>
	xStr = xStr & "," & "'" & Request("hidRest3_F_Mon") & "'"				'<休憩開始時間1_3, varchar(5),>
	xStr = xStr & "," & "'" & Request("hidRest3_T_Mon") & "'"				'<休憩終了時間1_3, varchar(5),>
	'--火
	xStr = xStr & "," & "'" & Request("hidRest2_F_Tue") & "'"				'<休憩開始時間2_2, varchar(5),>
	xStr = xStr & "," & "'" & Request("hidRest2_T_Tue") & "'"				'<休憩終了時間2_2, varchar(5),>
	xStr = xStr & "," & "'" & Request("hidRest3_F_Tue") & "'"				'<休憩開始時間2_3, varchar(5),>
	xStr = xStr & "," & "'" & Request("hidRest3_T_Tue") & "'"				'<休憩終了時間2_3, varchar(5),>
	'--水
	xStr = xStr & "," & "'" & Request("hidRest2_F_Wed") & "'"				'<休憩開始時間3_2, varchar(5),>
	xStr = xStr & "," & "'" & Request("hidRest2_T_Wed") & "'"				'<休憩終了時間3_2, varchar(5),>
	xStr = xStr & "," & "'" & Request("hidRest3_F_Wed") & "'"				'<休憩開始時間3_3, varchar(5),>
	xStr = xStr & "," & "'" & Request("hidRest3_T_Wed") & "'"				'<休憩終了時間3_3, varchar(5),>
	'--木
	xStr = xStr & "," & "'" & Request("hidRest2_F_Thu") & "'"				'<休憩開始時間4_2, varchar(5),>
	xStr = xStr & "," & "'" & Request("hidRest2_T_Thu") & "'"				'<休憩終了時間4_2, varchar(5),>
	xStr = xStr & "," & "'" & Request("hidRest3_F_Thu") & "'"				'<休憩開始時間4_3, varchar(5),>
	xStr = xStr & "," & "'" & Request("hidRest3_T_Thu") & "'"				'<休憩終了時間4_3, varchar(5),>
	'--金
	xStr = xStr & "," & "'" & Request("hidRest2_F_Fri") & "'"				'<休憩開始時間5_2, varchar(5),>
	xStr = xStr & "," & "'" & Request("hidRest2_T_Fri") & "'"				'<休憩終了時間5_2, varchar(5),>
	xStr = xStr & "," & "'" & Request("hidRest3_F_Fri") & "'"				'<休憩開始時間5_3, varchar(5),>
	xStr = xStr & "," & "'" & Request("hidRest3_T_Fri") & "'"				'<休憩終了時間5_3, varchar(5),>
	'--土
	xStr = xStr & "," & "'" & Request("hidRest2_F_Sat") & "'"				'<休憩開始時間6_2, varchar(5),>
	xStr = xStr & "," & "'" & Request("hidRest2_T_Sat") & "'"				'<休憩終了時間6_2, varchar(5),>
	xStr = xStr & "," & "'" & Request("hidRest3_F_Sat") & "'"				'<休憩開始時間6_3, varchar(5),>
	xStr = xStr & "," & "'" & Request("hidRest3_T_Sat") & "'"				'<休憩終了時間6_3, varchar(5),>
	'--週
	xStr = xStr & "," & "'" & Request("hidRest2_F_Syu") & "'"				'<休憩開始時間7_2, varchar(5),>
	xStr = xStr & "," & "'" & Request("hidRest2_T_Syu") & "'"				'<休憩終了時間7_2, varchar(5),>
	xStr = xStr & "," & "'" & Request("hidRest3_F_Syu") & "'"				'<休憩開始時間7_3, varchar(5),>
	xStr = xStr & "," & "'" & Request("hidRest3_T_Syu") & "'"				'<休憩終了時間7_3, varchar(5),>
	
	xStr = xStr & "," & cfNullToDefault( Request("selRodoJikanKeikokuKubun"),0)		'<労働時間警告管理設定CD, numeric(4,0) >
	xStr = xStr & "," & cfNullToDefault( Request("txtJinkenhiKeikokuKin") , 0 )		'<人件費警告金額_万円   , numeric(4,0 >
	xStr = xStr & "," & "'" & Request("hidPassportKigen_F") & "'"
	xStr = xStr & "," & "'" & Request("hidPassportKigen_T") & "'"
	xStr = xStr & "," & "'" & Request("hidVisaKigen_F") & "'"
	xStr = xStr & "," & "'" & Request("hidVisaKigen_T") & "'"
	xStr = xStr & "," & "'" & Request("hidZairyuKikan_F") & "'"
	xStr = xStr & "," & "'" & Request("hidZairyuKikan_T") & "'"
	xStr = xStr & "," & "'" & cfNullToDefault(Request("hidKotsuhiKaishi"), "9999/99/99") & "'"	'<新交通費開始日, varchar(10),>
	xStr = xStr & "," & cfNullToDefault(Request("hidKoutsuhi_N"), 0)							'<新交通費, numeric,>
	xStr = xStr & "," & agstrShainCd				                                			'<社員CD, numeric,>


	xStr = xStr & "," & "'" & SESSION("LogonID") & "'"					'<ﾕｰｻﾞID, varchar(8),>
	xStr = xStr & ",'" & vUpdateDate & "')"							'<更新日付, varchar(19),>
	
	'INSERT実行
    xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afInsert_Shain(config_shain_Control.asp)", SESSION("PROCID"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
		'DBエラー発生時
        If cfSystemRetryPossible(xResultCode) Then
		    agstrMessage = MSG_ERR001
        Else
		    agstrMessage = MSG_ERR057
        End If
		Call csInsLog(1, xStr, 0, ERR.NUMBER, ERR.DESCRIPTION, False)
		Exit Function
    End Select
	
	Call csInsLog(1, xStr, xRecCnt, ERR.NUMBER, ERR.DESCRIPTION, False)
	
	afInsert_Shain = True
	
End Function

Function afUpdate_Shain(ByVal vUpdateDate)
'************************************************************************
'*	関数名			: Function afUpdate_Shain
'*	機能概要		: M_社員の更新
'*	引数			: ByVal vUpdateDate：更新日付(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.5.13  新規作成 by 吉村
'*					: Rev 11.9.6   検索条件保持対応、管理区分2,3追加対応 by 池松
'*					: Rev 12.1.11  No.303 新勤怠管理 by 吉村
'*					: Rev 14.9.11   研修項目の追加 by 藤本
'*                  : Rev 15.2.2   休憩時間1～3のdisable制御をしないように対応 by 高木
'*                  : Rev 15.8.17  №15_035 店舗ごとに部署作成・時間表記対応  CInt→CLng対応 by 藤本
'*                  : Rev 15.11.17 エラー検知対応 by 力久
'*                  : Rev 15.12.03 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
Dim xKanriKbnSelected
Dim xKanriKbn2Selected
Dim xKanriKbn3Selected
Dim xRecCnt
Dim xKensyuKanryoNenGaPppi
Dim xResultCode
	
	afUpdate_Shain = False
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afUpdate_Shain = True
		Exit Function
	End If

	xKensyuKanryoNenGaPppi =  cfNullToDefault(Request("dateKensyuKanryoDate_Y"),"9999") & "/" & _
								cfNullToDefault(Request("dateKensyuKanryoDate_M"),"99") & "/" & _
									cfNullToDefault(Request("dateKensyuKanryoDate_D"),"99")
	
	'SQL文
	xStr = "UPDATE [M_社員]"
	xStr = xStr & " SET"
	xStr = xStr & "  [社員区分] = " & Request("selShainKbn")
	xStr = xStr & ", [ID番号] = " & Request("hidID")
	xStr = xStr & ", [氏名] = '" & Request("hidShainNm") & "'"
	xStr = xStr & ", [ｶﾅ氏名] = '" & Request("hidKana") & "'"
	xStr = xStr & ", [性別] = " & Request("selSeibetsu")
	xStr = xStr & ", [既婚情報] = " & Request("selKikon")
	xStr = xStr & ", [控除] = " & Request("selKoujo")
	xStr = xStr & ", [応援区分] = " & Request("selOuen")
	xStr = xStr & ", [ｼﾌﾄ用ﾗﾝｸ] = " & Request("selShift")
	xStr = xStr & ", [出退勤管理区分] = " & Request("selShuttaikin")
	xStr = xStr & ", [生年月日] = '" & cfNullToDefault(Request("hidBirthday"), "9999/99/99") & "'"
	xStr = xStr & ", [郵便番号] = '" & Request("hidYubin") & "'"
	xStr = xStr & ", [住所1] = '" & Request("hidAddress1") & "'"
	xStr = xStr & ", [住所2] = '" & Request("hidAddress2") & "'"
	xStr = xStr & ", [電話番号] = '" & Request("hidTel") & "'"
	xStr = xStr & ", [携帯電話番号] = '" & Request("hidKeitai") & "'"
	xStr = xStr & ", [ﾒｰﾙｱﾄﾞﾚｽ] = '" & Request("hidMail") & "'"
	xStr = xStr & ", [入社年月日] = '" & Request("hidNyusyabi") & "'"
	xStr = xStr & ", [退社年月日] = '" & cfNullToDefault(Request("hidTaisyabi"), "9999/99/99") & "'"
	xStr = xStr & ", [新店舗開始日] = '" & cfNullToDefault(Request("selTenpoKaishi"), "9999/99/99") & "'"
	xStr = xStr & ", [店舗CD] = " & Request("selTenpo")
	xStr = xStr & ", [部署CD] = " & Request("selBusyo")
	xStr = xStr & ", [新店舗CD] = " & cfNullToDefault(Request("selTenpo_N"), "0")
	xStr = xStr & ", [新部署CD] = " & cfNullToDefault(Request("selBusyo_N"), "0")
	xStr = xStr & ", [給与区分] = " & Request("selKyuyo")
	xStr = xStr & ", [新単価開始日] = '" & cfNullToDefault(Request("hidTankaKaishi"), "9999/99/99") & "'"
	xStr = xStr & ", [日給] = " & cfNullToDefault(Request("hidDaily"), "0")
	xStr = xStr & ", [基本単価] = " & Request("hidKihonTanka")
	xStr = xStr & ", [単価1] = " & cfNullToDefault(Request("hidTanka1"), "0")
	xStr = xStr & ", [単価2] = " & cfNullToDefault(Request("hidTanka2"), "0")
	xStr = xStr & ", [単価3] = " & cfNullToDefault(Request("hidTanka3"), "0")
	xStr = xStr & ", [単価4] = " & cfNullToDefault(Request("hidTanka4"), "0")
	xStr = xStr & ", [単価UP適用区分] = " & cfNullToDefault(Request("hidUpKbn"), "0")
	xStr = xStr & ", [新日給] = " & cfNullToDefault(Request("hidDaily_N"), "0")
	xStr = xStr & ", [新基本単価] = " & cfNullToDefault(Request("hidKihonTanka_N"), "0")
	xStr = xStr & ", [新単価1] = " & cfNullToDefault(Request("hidTanka1_N"), "0")
	xStr = xStr & ", [新単価2] = " & cfNullToDefault(Request("hidTanka2_N"), "0")
	xStr = xStr & ", [新単価3] = " & cfNullToDefault(Request("hidTanka3_N"), "0")
	xStr = xStr & ", [新単価4] = " & cfNullToDefault(Request("hidTanka4_N"), "0")
	xStr = xStr & ", [新単価UP適用区分] = " & cfNullToDefault(Request("hidUpKbn_N"), "0")
	xStr = xStr & ", [交通費区分] = " & Request("selKoutsuhiKbn")
	xStr = xStr & ", [交通費] = " & Request("hidKoutsuhi")
	'出勤区分0～7、出勤時間開始0～7、出勤時間終了0～7
	xStr = xStr & ", [出勤区分0] = " & Request("hidShukkinKbn_Sun")
	xStr = xStr & ", [出勤時間開始0] = '" & cfIIf(CLng(Request("hidShukkinKbn_Sun"))=1, "", Request("hidShukkin_F_Sun")) & "'"
	xStr = xStr & ", [出勤時間終了0] = '" & cfIIf(CLng(Request("hidShukkinKbn_Sun"))=1, "", Request("hidShukkin_T_Sun")) & "'"
	xStr = xStr & ", [出勤区分1] = " & Request("hidShukkinKbn_Mon")
	xStr = xStr & ", [出勤時間開始1] = '" & cfIIf(CLng(Request("hidShukkinKbn_Mon"))=1, "", Request("hidShukkin_F_Mon")) & "'"
	xStr = xStr & ", [出勤時間終了1] = '" & cfIIf(CLng(Request("hidShukkinKbn_Mon"))=1, "", Request("hidShukkin_T_Mon")) & "'"
	xStr = xStr & ", [出勤区分2] = " & Request("hidShukkinKbn_Tue")
	xStr = xStr & ", [出勤時間開始2] = '" & cfIIf(CLng(Request("hidShukkinKbn_Tue"))=1, "", Request("hidShukkin_F_Tue")) & "'"
	xStr = xStr & ", [出勤時間終了2] = '" & cfIIf(CLng(Request("hidShukkinKbn_Tue"))=1, "", Request("hidShukkin_T_Tue")) & "'"
	xStr = xStr & ", [出勤区分3] = " & Request("hidShukkinKbn_Wed")
	xStr = xStr & ", [出勤時間開始3] = '" & cfIIf(CLng(Request("hidShukkinKbn_Wed"))=1, "", Request("hidShukkin_F_Wed")) & "'"
	xStr = xStr & ", [出勤時間終了3] = '" & cfIIf(CLng(Request("hidShukkinKbn_Wed"))=1, "", Request("hidShukkin_T_Wed")) & "'"
	xStr = xStr & ", [出勤区分4] = " & Request("hidShukkinKbn_Thu")
	xStr = xStr & ", [出勤時間開始4] = '" & cfIIf(CLng(Request("hidShukkinKbn_Thu"))=1, "", Request("hidShukkin_F_Thu")) & "'"
	xStr = xStr & ", [出勤時間終了4] = '" & cfIIf(CLng(Request("hidShukkinKbn_Thu"))=1, "", Request("hidShukkin_T_Thu")) & "'"
	xStr = xStr & ", [出勤区分5] = " & Request("hidShukkinKbn_Fri")
	xStr = xStr & ", [出勤時間開始5] = '" & cfIIf(CLng(Request("hidShukkinKbn_Fri"))=1, "", Request("hidShukkin_F_Fri")) & "'"
	xStr = xStr & ", [出勤時間終了5] = '" & cfIIf(CLng(Request("hidShukkinKbn_Fri"))=1, "", Request("hidShukkin_T_Fri")) & "'"
	xStr = xStr & ", [出勤区分6] = " & Request("hidShukkinKbn_Sat")
	xStr = xStr & ", [出勤時間開始6] = '" & cfIIf(CLng(Request("hidShukkinKbn_Sat"))=1, "", Request("hidShukkin_F_Sat")) & "'"
	xStr = xStr & ", [出勤時間終了6] = '" & cfIIf(CLng(Request("hidShukkinKbn_Sat"))=1, "", Request("hidShukkin_T_Sat")) & "'"
	xStr = xStr & ", [出勤区分7] = " & Request("hidShukkinKbn_Syu")
	xStr = xStr & ", [出勤時間開始7] = '" & cfIIf(CLng(Request("hidShukkinKbn_Syu"))=1, "", Request("hidShukkin_F_Syu")) & "'"
	xStr = xStr & ", [出勤時間終了7] = '" & cfIIf(CLng(Request("hidShukkinKbn_Syu"))=1, "", Request("hidShukkin_T_Syu")) & "'"
	'基本開始時間0～7、基本終了時間0～7、基本勤務時間0～7
	xStr = xStr & ", [基本開始時間0] = '" & Request("hidBase_F_Sun") & "'"
	xStr = xStr & ", [基本終了時間0] = '" & Request("hidBase_T_Sun") & "'"
	xStr = xStr & ", [基本勤務時間0] = " & Request("hidBaseKinmu_Sun")
	xStr = xStr & ", [基本開始時間1] = '" & Request("hidBase_F_Mon") & "'"
	xStr = xStr & ", [基本終了時間1] = '" & Request("hidBase_T_Mon") & "'"
	xStr = xStr & ", [基本勤務時間1] = " & Request("hidBaseKinmu_Mon")
	xStr = xStr & ", [基本開始時間2] = '" & Request("hidBase_F_Tue") & "'"
	xStr = xStr & ", [基本終了時間2] = '" & Request("hidBase_T_Tue") & "'"
	xStr = xStr & ", [基本勤務時間2] = " & Request("hidBaseKinmu_Tue")
	xStr = xStr & ", [基本開始時間3] = '" & Request("hidBase_F_Wed") & "'"
	xStr = xStr & ", [基本終了時間3] = '" & Request("hidBase_T_Wed") & "'"
	xStr = xStr & ", [基本勤務時間3] = " & Request("hidBaseKinmu_Wed")
	xStr = xStr & ", [基本開始時間4] = '" & Request("hidBase_F_Thu") & "'"
	xStr = xStr & ", [基本終了時間4] = '" & Request("hidBase_T_Thu") & "'"
	xStr = xStr & ", [基本勤務時間4] = " & Request("hidBaseKinmu_Thu")
	xStr = xStr & ", [基本開始時間5] = '" & Request("hidBase_F_Fri") & "'"
	xStr = xStr & ", [基本終了時間5] = '" & Request("hidBase_T_Fri") & "'"
	xStr = xStr & ", [基本勤務時間5] = " & Request("hidBaseKinmu_Fri")
	xStr = xStr & ", [基本開始時間6] = '" & Request("hidBase_F_Sat") & "'"
	xStr = xStr & ", [基本終了時間6] = '" & Request("hidBase_T_Sat") & "'"
	xStr = xStr & ", [基本勤務時間6] = " & Request("hidBaseKinmu_Sat")
	xStr = xStr & ", [基本開始時間7] = '" & Request("hidBase_F_Syu") & "'"
	xStr = xStr & ", [基本終了時間7] = '" & Request("hidBase_T_Syu") & "'"
	xStr = xStr & ", [基本勤務時間7] = " & Request("hidBaseKinmu_Syu")
	'休憩開始時間0～7、休憩終了時間0～7
	xStr = xStr & ", [休憩開始時間0] = '" & Request("hidRest1_F_Sun") & "'"
	xStr = xStr & ", [休憩終了時間0] = '" & Request("hidRest1_T_Sun") & "'"
	xStr = xStr & ", [休憩開始時間1] = '" & Request("hidRest1_F_Mon") & "'"
	xStr = xStr & ", [休憩終了時間1] = '" & Request("hidRest1_T_Mon") & "'"
	xStr = xStr & ", [休憩開始時間2] = '" & Request("hidRest1_F_Tue") & "'"
	xStr = xStr & ", [休憩終了時間2] = '" & Request("hidRest1_T_Tue") & "'"
	xStr = xStr & ", [休憩開始時間3] = '" & Request("hidRest1_F_Wed") & "'"
	xStr = xStr & ", [休憩終了時間3] = '" & Request("hidRest1_T_Wed") & "'"
	xStr = xStr & ", [休憩開始時間4] = '" & Request("hidRest1_F_Thu") & "'"
	xStr = xStr & ", [休憩終了時間4] = '" & Request("hidRest1_T_Thu") & "'"
	xStr = xStr & ", [休憩開始時間5] = '" & Request("hidRest1_F_Fri") & "'"
	xStr = xStr & ", [休憩終了時間5] = '" & Request("hidRest1_T_Fri") & "'"
	xStr = xStr & ", [休憩開始時間6] = '" & Request("hidRest1_F_Sat") & "'"
	xStr = xStr & ", [休憩終了時間6] = '" & Request("hidRest1_T_Sat") & "'"
	xStr = xStr & ", [休憩開始時間7] = '" & Request("hidRest1_F_Syu") & "'"
	xStr = xStr & ", [休憩終了時間7] = '" & Request("hidRest1_T_Syu") & "'"
	' 承認機能有効の場合、本部起動ならば"1"。店舗ならば"0"のまま。無効の場合、常に"1"。
	If CLng(apintShoninKbn) = 1 Then
		If CLng(apintTenpoKbn) = 1 Then
			xStr = xStr & ", [本部承認区分] = 1"
		End If
	Else
		xStr = xStr & ", [本部承認区分] = 1"
	End If
	xKanriKbnSelected = Request("selKanriKubun")
	If (IsNull(xKanriKbnSelected) OR IsEmpty(xKanriKbnSelected) OR xKanriKbnSelected = "NOSELECT") Then
		xKanriKbnSelected = "0"
	End If
	xKanriKbn2Selected = Request("selKanriKubun2")
	If (IsNull(xKanriKbn2Selected) OR IsEmpty(xKanriKbn2Selected) OR xKanriKbn2Selected = "NOSELECT") Then
		xKanriKbn2Selected = "0"
	End If
	
	xKanriKbn3Selected = Request("selKanriKubun3")
	If (IsNull(xKanriKbn3Selected) OR IsEmpty(xKanriKbn3Selected) OR xKanriKbn3Selected = "NOSELECT") Then
		xKanriKbn3Selected = "0"
	End If
	
	xStr = xStr & ", [管理区分] = " & xKanriKbnSelected
	xStr = xStr & ", [月給] = " & cfNullToDefault(Request("hidGekkyu"), "0")
	xStr = xStr & ", [新月給] = " & cfNullToDefault(Request("hidGekkyu_N"), "0")
	xStr = xStr & ", [備考] = '" & Request("txtBiko") & "'"
	xStr = xStr & ", [管理区分2] = " & xKanriKbn2Selected
	xStr = xStr & ", [管理区分3] = " & xKanriKbn3Selected
	xStr = xStr & ", [評価] = '" & Request("txtHyoka") & "'"
	xStr = xStr & ", [交通費上限] = " & Request("hidKoutsuhiLimit")
	If CStr(Trim(Request("chkTimeRecorderPW"))) = "1" Then
		'削除チェックがついた場合
		xStr = xStr & ", [ﾀｲﾑﾚｺｰﾀﾞｰﾊﾟｽﾜｰﾄﾞ] = '' "
	End If
	
	If( CStr(Request("KensyuKihonInfoExist")) = "1")Then
		xStr = xStr & ", [研修者区分] = " & Request("rdoKensyusyaYesNo")
		If(CStr(Request("rdoKensyusyaYesNo")) = "1")Then
			xStr = xStr & ", [研修完了日] = " & "'" & "9999/99/99" & "'"
			xStr = xStr & ", [研修期間設定区分] = " & Request("rdoKensyukikanSettei")
			If( Request("rdoKensyukikanSettei") = "1" )Then 	'個人設定であれば詳細更新（勤怠基本準拠であれば初期化）
				'個人設定
				xStr = xStr & ", [研修期間区分] = " & Request("rdoKensyuKikan")
				xStr = xStr & ", [研修在籍期間月日区分] = " & Request("GatuhiTanni")
				xStr = xStr & ", [研修期間] = " & cfNullToDefault(Request("KensyuKikan"), "0")
			Else
				'勤怠準拠
				xStr = xStr & ", [研修期間区分] = 0 "
				xStr = xStr & ", [研修在籍期間月日区分] = 0 "
				xStr = xStr & ", [研修期間] = 0 "
			End If
		Else
			xStr = xStr & ", [研修完了日] = " & "'" & xKensyuKanryoNenGaPppi & "'"
		End If
	End If
	'シフトパターンCD 0～7
	xStr = xStr & ",[出勤ｼﾌﾄﾊﾟﾀｰﾝCD0] = " & CStr(Request("selShiftPattern_Sun"))
	xStr = xStr & ",[出勤ｼﾌﾄﾊﾟﾀｰﾝCD1] = " & CStr(Request("selShiftPattern_Mon"))
	xStr = xStr & ",[出勤ｼﾌﾄﾊﾟﾀｰﾝCD2] = " & CStr(Request("selShiftPattern_Tue"))
	xStr = xStr & ",[出勤ｼﾌﾄﾊﾟﾀｰﾝCD3] = " & CStr(Request("selShiftPattern_Wed"))
	xStr = xStr & ",[出勤ｼﾌﾄﾊﾟﾀｰﾝCD4] = " & CStr(Request("selShiftPattern_Thu"))
	xStr = xStr & ",[出勤ｼﾌﾄﾊﾟﾀｰﾝCD5] = " & CStr(Request("selShiftPattern_Fri"))
	xStr = xStr & ",[出勤ｼﾌﾄﾊﾟﾀｰﾝCD6] = " & CStr(Request("selShiftPattern_Sat"))
	xStr = xStr & ",[出勤ｼﾌﾄﾊﾟﾀｰﾝCD7] = " & CStr(Request("selShiftPattern_Syu"))
	
	'休憩開始時間2_0～7、休憩終了時間2_0～7  '休憩開始時間3_0～7、休憩終了時間3_0～7
	xStr = xStr & ", [休憩開始時間0_2] = '" & Request("hidRest2_F_Sun") & "'"
	xStr = xStr & ", [休憩終了時間0_2] = '" & Request("hidRest2_T_Sun") & "'"
	xStr = xStr & ", [休憩開始時間0_3] = '" & Request("hidRest3_F_Sun") & "'"
	xStr = xStr & ", [休憩終了時間0_3] = '" & Request("hidRest3_T_Sun") & "'"
	xStr = xStr & ", [休憩開始時間1_2] = '" & Request("hidRest2_F_Mon") & "'"
	xStr = xStr & ", [休憩終了時間1_2] = '" & Request("hidRest2_T_Mon") & "'"
	xStr = xStr & ", [休憩開始時間1_3] = '" & Request("hidRest3_F_Mon") & "'"
	xStr = xStr & ", [休憩終了時間1_3] = '" & Request("hidRest3_T_Mon") & "'"
	xStr = xStr & ", [休憩開始時間2_2] = '" & Request("hidRest2_F_Tue") & "'"
	xStr = xStr & ", [休憩終了時間2_2] = '" & Request("hidRest2_T_Tue") & "'"
	xStr = xStr & ", [休憩開始時間2_3] = '" & Request("hidRest3_F_Tue") & "'"
	xStr = xStr & ", [休憩終了時間2_3] = '" & Request("hidRest3_T_Tue") & "'"
	xStr = xStr & ", [休憩開始時間3_2] = '" & Request("hidRest2_F_Wed") & "'"
	xStr = xStr & ", [休憩終了時間3_2] = '" & Request("hidRest2_T_Wed") & "'"
	xStr = xStr & ", [休憩開始時間3_3] = '" & Request("hidRest3_F_Wed") & "'"
	xStr = xStr & ", [休憩終了時間3_3] = '" & Request("hidRest3_T_Wed") & "'"
	xStr = xStr & ", [休憩開始時間4_2] = '" & Request("hidRest2_F_Thu") & "'"
	xStr = xStr & ", [休憩終了時間4_2] = '" & Request("hidRest2_T_Thu") & "'"
	xStr = xStr & ", [休憩開始時間4_3] = '" & Request("hidRest3_F_Thu") & "'"
	xStr = xStr & ", [休憩終了時間4_3] = '" & Request("hidRest3_T_Thu") & "'"
	xStr = xStr & ", [休憩開始時間5_2] = '" & Request("hidRest2_F_Fri") & "'"
	xStr = xStr & ", [休憩終了時間5_2] = '" & Request("hidRest2_T_Fri") & "'"
	xStr = xStr & ", [休憩開始時間5_3] = '" & Request("hidRest3_F_Fri") & "'"
	xStr = xStr & ", [休憩終了時間5_3] = '" & Request("hidRest3_T_Fri") & "'"
	xStr = xStr & ", [休憩開始時間6_2] = '" & Request("hidRest2_F_Sat") & "'"
	xStr = xStr & ", [休憩終了時間6_2] = '" & Request("hidRest2_T_Sat") & "'"
	xStr = xStr & ", [休憩開始時間6_3] = '" & Request("hidRest3_F_Sat") & "'"
	xStr = xStr & ", [休憩終了時間6_3] = '" & Request("hidRest3_T_Sat") & "'"
	xStr = xStr & ", [休憩開始時間7_2] = '" & Request("hidRest2_F_Syu") & "'"
	xStr = xStr & ", [休憩終了時間7_2] = '" & Request("hidRest2_T_Syu") & "'"
	xStr = xStr & ", [休憩開始時間7_3] = '" & Request("hidRest3_F_Syu") & "'"
	xStr = xStr & ", [休憩終了時間7_3] = '" & Request("hidRest3_T_Syu") & "'"
	
	xStr = xStr & ", [労働時間警告管理設定CD]	= "  & cfNullToDefault( Request("selRodoJikanKeikokuKubun"),0)
	xStr = xStr & ", [人件費警告金額_万円]		= "  & cfNullToDefault( Request("txtJinkenhiKeikokuKin") , 0 )
	xStr = xStr & ", [パスポート有効期間開始]	= '" & Request("hidPassportKigen_F") & "'"
	xStr = xStr & ", [パスポート有効期間終了]	= '" & Request("hidPassportKigen_T") & "'"
	xStr = xStr & ", [ビザ有効期間開始] 		= '" & Request("hidVisaKigen_F") & "'"
	xStr = xStr & ", [ビザ有効期間終了] 		= '" & Request("hidVisaKigen_T") & "'"
	xStr = xStr & ", [在留有効期間開始] 		= '" & Request("hidZairyuKikan_F") & "'"
	xStr = xStr & ", [在留有効期間終了] 		= '" & Request("hidZairyuKikan_T") & "'"
	xStr = xStr & ", [新交通費開始日]           = '" & cfNullToDefault(Request("hidKotsuhiKaishi"), "9999/99/99") & "'"
	xStr = xStr & ", [新交通費]                 = "  & cfNullToDefault( Request("hidKoutsuhi_N") , 0 )
	
	xStr = xStr & ", [ﾕｰｻﾞID] = '" & SESSION("LogonID") & "'"
	xStr = xStr & ", [更新日付] = '" & vUpdateDate & "'"
	xStr = xStr & " WHERE [企業CD] = " & agstrKigyoCd
	xStr = xStr & "   AND [社員CD] = " & agstrShainCd
	
	'UPDATE実行
    xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afUpdate_Shain(config_shain_Control.asp)", SESSION("PROCID"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
		'DBエラー発生時
        If cfSystemRetryPossible(xResultCode) Then
		    agstrMessage = MSG_ERR001
        Else
		    agstrMessage = MSG_ERR057
        End If
		Call csInsLog(1, xStr, 0, ERR.NUMBER, ERR.DESCRIPTION, False)
		Exit Function
    End Select
	
	Call csInsLog(1, xStr, xRecCnt, ERR.NUMBER, ERR.DESCRIPTION, False)
	
	afUpdate_Shain = True
	
End Function

Function afDelete_Shain()
'************************************************************************
'*	関数名			: Function afDelete_Shain
'*	機能概要		: M_社員の削除
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2011/05/13 Rev 11.5.13  新規作成 by 吉村
'*                  : Rev 15.11.17 エラー検知対応 by 力久
'************************************************************************
Dim xRecCnt
Dim xResultCode
	
	afDelete_Shain = False
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afDelete_Shain = True
		Exit Function
	End If
	
	'SQL文
	xStr = "DELETE FROM M_社員"
	xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
	xStr = xStr & "   AND 社員CD = " & agstrShainCd
	
	'DELETE実行
    xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afDelete_Shain(config_shain_Control.asp)", SESSION("PROCID"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    'DBエラー発生時
		    agstrMessage = MSG_ERR001
        Else
		    'DBエラー発生時
		    agstrMessage = MSG_ERR057
        End If
		Call csInsLog(1, xStr, 0, ERR.NUMBER, ERR.DESCRIPTION, False)
		Exit Function
    End Select
	
	Call csInsLog(1, xStr, xRecCnt, ERR.NUMBER, ERR.DESCRIPTION, False)
	
	afDelete_Shain = True
	
End Function


'******
'*----- 従業員別応援先店舗マスタ操作関数群
'******

Function afGetOuenTenpoData(ByRef rListCount, ByRef rListTbl())
'************************************************************************
'*	関数名			: Function afGetOuenTenpoData
'*	機能概要		: 従業員別応援先店舗マスタデータ取得処理
'*	引数			: ByRef rListCount：応援先店舗データ数(OUT)
'*					: ByRef rListTbl  ：応援先店舗データ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.4.11  新規作成 by 神田
'*	　　　　		: Rev 15.6.8   応援交通費対応 by 田中
'*                  : Rev 15.11.17 エラー検知対応 by 力久
'************************************************************************
Dim xResultCode
	
	afGetOuenTenpoData = False
	
	xStr = "SELECT"
	xStr = xStr & "  M_従業員別応援先店舗.企業CD "
	xStr = xStr & ", M_従業員別応援先店舗.社員CD "
	xStr = xStr & ", M_従業員別応援先店舗.応援先店舗CD "
	xStr = xStr & ", ISNULL(M_従業員別応援先店舗.応援交通費, 0) "
	xStr = xStr & ", M_従業員別応援先店舗.交通費支払元 "
	xStr = xStr & "  FROM M_従業員別応援先店舗 WITH(NOLOCK) "
	xStr = xStr & "  WHERE M_従業員別応援先店舗.企業CD = " & agstrKigyoCd
	xStr = xStr & "  AND   M_従業員別応援先店舗.社員CD = " & agstrShainCd
	
    'SQL実行
    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, rListCount, rListTbl, "afGetOuenTenpoData(config_shain_Control.asp)", SESSION("PROCID"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		'SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			agstrMessage = MSG_ERR001
        Else
			agstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select
	
	afGetOuenTenpoData = True
	
End Function



Function afGetOuenTenpoKintaiMData(ByRef rListCount, ByRef rListTbl())
'************************************************************************
'*	関数名			: Function afGetOuenTenpoData
'*	機能概要		: 交通費支払元マスタデータ取得処理
'*	引数			: ByRef rListCount：応援先店舗データ数(OUT)
'*					: ByRef rListTbl  ：応援先店舗データ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 15.6.8   新規作成　応援交通費対応 by 田中
'*                  : Rev 15.11.17 エラー検知対応 by 力久
'************************************************************************
Dim xResultCode
	
	afGetOuenTenpoKintaiMData = False
	
	xStr = "SELECT"
	xStr = xStr & "  M_勤怠基本.企業CD "
	xStr = xStr & ", M_勤怠基本.交通費支払元 "
	xStr = xStr & "  FROM M_勤怠基本 WITH(NOLOCK) "
	xStr = xStr & "  WHERE M_勤怠基本.企業CD = " & agstrKigyoCd
	
    'SQL実行
    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, rListCount, rListTbl, "afGetOuenTenpoKintaiMData(config_shain_Control.asp)", SESSION("PROCID"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		'SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			agstrMessage = MSG_ERR001
        Else
			agstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select
	
	afGetOuenTenpoKintaiMData = True
	
End Function

Function afGetOuenTenpoListAll(ByRef rListCount, ByRef rListTbl())
'************************************************************************
'*	関数名			: Function afGetOuenTenpoListAll
'*	機能概要		: 従業員の応援先店舗リスト取得処理
'*	引数			: ByRef rListCount：応援先店舗データ数(OUT)
'*					: ByRef rListTbl  ：応援先店舗データ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.6.1  新規作成 by 吉村
'*                  : Rev 15.11.17 エラー検知対応 by 力久
'************************************************************************
Dim xGetsudoStartDate
Dim xResultCode
	
	afGetOuenTenpoListAll = False
	
	If agblnDummyMode Then
		'ダミーデータ
		Erase rListTbl
		rListCnt = 0
		afGetOuenTenpoListAll = True
		Exit Function
	End If
	
	'月度開始日取得
	xGetsudoStartDate = afGetGetsudoStartDate(agstrKigyoCd)
	
	'SQL文
	xStr = ""
	xStr = xStr & "SELECT DISTINCT"
	xStr = xStr & " CASE WHEN M_社員.応援区分 = 1"
	xStr = xStr & " THEN ISNULL(M_従業員別応援先店舗.応援先店舗CD, M_店舗.店舗CD)"
	xStr = xStr & " ELSE M_社員.店舗CD"
	xStr = xStr & " END AS 店舗CD"
	xStr = xStr & " FROM M_社員"
	xStr = xStr & " LEFT JOIN M_店舗"
	xStr = xStr & "  ON M_店舗.企業CD = M_社員.企業CD"
	xStr = xStr & " LEFT JOIN M_従業員別応援先店舗"
	xStr = xStr & "  ON M_従業員別応援先店舗.企業CD = M_社員.企業CD"
	xStr = xStr & " AND	M_従業員別応援先店舗.社員CD = M_社員.社員CD"
	xStr = xStr & " WHERE M_社員.企業CD = " & agstrKigyoCd
	xStr = xStr & "   AND M_社員.社員CD = " & agstrShainCd
	xStr = xStr & " ORDER BY CASE WHEN M_社員.応援区分 = 1 THEN ISNULL(M_従業員別応援先店舗.応援先店舗CD, M_店舗.店舗CD) ELSE M_社員.店舗CD END"
	
    'SQL実行
    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, rListCount, rListTbl, "afGetOuenTenpoListAll(config_shain_Control.asp)", SESSION("PROCID"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		'SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			agstrMessage = MSG_ERR001
        Else
			agstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select
	
	afGetOuenTenpoListAll = True
	
End Function

Function afGetOuenTenpoAndTenpoData(ByRef rListCount, ByRef rListTbl())
'************************************************************************
'*	関数名			: Function afGetOuenTenpoAndTenpoData
'*	機能概要		: 従業員別応援先店舗マスタデータ取得処理
'*	引数			: ByRef rListCount：応援先店舗データ数(OUT)
'*					: ByRef rListTbl  ：応援先店舗データ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.4.11  新規作成 by 神田
'*                  : Rev 15.11.17 エラー検知対応 by 力久
'************************************************************************
Dim xResultCode
	
	afGetOuenTenpoAndTenpoData = False
	
	xStr = ""
	xStr = xStr & " SELECT"
	xStr = xStr & "  M_店舗.企業CD "
	xStr = xStr & " ,M_店舗.店舗CD "
	xStr = xStr & " ,CASE WHEN M_従業員別応援先店舗.応援先店舗CD IS NULL THEN 0 ELSE 1 END AS 応援先ﾌﾗｸﾞ "
	xStr = xStr & "   FROM M_店舗 "
	xStr = xStr & "   LEFT JOIN M_従業員別応援先店舗 "
	xStr = xStr & "     ON M_店舗.企業CD = M_従業員別応援先店舗.企業CD "
	xStr = xStr & "    AND M_店舗.店舗CD = M_従業員別応援先店舗.応援先店舗CD "
	xStr = xStr & "    AND M_従業員別応援先店舗.社員CD = " & agstrShainCd
	xStr = xStr & "  WHERE M_店舗.企業CD = " & agstrKigyoCd
	
    'SQL実行
    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, rListCount, rListTbl, "afGetOuenTenpoAndTenpoData(config_shain_Control.asp)", SESSION("PROCID"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		'SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			agstrMessage = MSG_ERR001
        Else
			agstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select
	
	afGetOuenTenpoAndTenpoData = True
	
End Function

Function afInsert_OuenTenpo(ByVal vOuenTenpoCd, ByVal vUpdateDate, ByVal vOuenKotuhi, ByVal vKotuhiSiharaimoto)
'************************************************************************
'*	関数名			: Function afInsert_OuenTenpo
'*	機能概要		: M_従業員別応援先店舗の登録
'*	引数			: ByVal vOuenTenpoCd：応援店舗CD(IN)
'*					: ByVal vUpdateDate：更新日付(IN)
'*					: ByVal vOuenKotuhi：応援交通費(IN)
'*					: ByVal vKotuhiSiharaimoto：交通費支払元(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.6.1  Function afTouroku_OuenTenpoから分離 by 吉村
'*	　　　　		: Rev 15.6.8   応援交通費対応 by 田中
'*                  : Rev 15.11.17 エラー検知対応 by 力久
'************************************************************************
Dim xRecCnt
Dim xResultCode
	
	afInsert_OuenTenpo = False
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afInsert_OuenTenpo = True
		Exit Function
	End If
	
	'SQL文
	xStr = "INSERT INTO [M_従業員別応援先店舗]"
	xStr = xStr & "([企業CD]"
	xStr = xStr & ",[社員CD]"
	xStr = xStr & ",[応援先店舗CD]"
	xStr = xStr & ",[応援交通費]"
	xStr = xStr & ",[交通費支払元]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付]"
	xStr = xStr & ") VALUES ("
	xStr = xStr & agstrKigyoCd						'<企業CD, numeric(8,0),>
	xStr = xStr & "," & agstrShainCd				'<社員CD, numeric(8,0),>
	xStr = xStr & "," & vOuenTenpoCd				'<応援先店舗CD, numeric(4,0),>
	xStr = xStr & "," & vOuenKotuhi				    '<応援交通費, money,>
	xStr = xStr & "," & vKotuhiSiharaimoto 			'<交通費支払元, numeric(1,0),>
	xStr = xStr & ",'" & SESSION("LogonID") & "'"	'<ﾕｰｻﾞID, varchar(8),>
	xStr = xStr & ",'" & vUpdateDate & "'"			'<更新日付, varchar(19),>
	xStr = xStr & ")"
	
	'INSERT実行
    xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afInsert_OuenTenpo(config_shain_Control.asp)", SESSION("PROCID"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
		'DBエラー発生時
        If cfSystemRetryPossible(xResultCode) Then
		    agstrMessage = MSG_ERR001
        Else
		    agstrMessage = MSG_ERR057
        End If
		Call csInsLog(1, xStr, 0, ERR.NUMBER, ERR.DESCRIPTION, False)
		Exit Function
    End Select
	
	Call csInsLog(1, xStr, xRecCnt, ERR.NUMBER, ERR.DESCRIPTION, False)
	
	afInsert_OuenTenpo = True
	
End Function

Function afDelete_OuenTenpo()
'************************************************************************
'*	関数名			: Function afDelete_OuenTenpo
'*	機能概要		: M_従業員別応援先店舗の削除
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.6.1  Function afTouroku_OuenTenpoから分離 by 吉村
'************************************************************************
Dim xRecCnt
Dim xResultCode
	
	afDelete_OuenTenpo = False
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afDelete_OuenTenpo = True
		Exit Function
	End If
	
	'SQL文
	xStr = "DELETE FROM M_従業員別応援先店舗"
	xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
	xStr = xStr & "   AND 社員CD = " & agstrShainCd
	
	'DELETE実行
    xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afDelete_OuenTenpo(config_shain_Control.asp)", SESSION("PROCID"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
		'DBエラー発生時
        If cfSystemRetryPossible(xResultCode) Then
		    agstrMessage = MSG_ERR001
        Else
		    agstrMessage = MSG_ERR057
        End If
		Call csInsLog(1, xStr, 0, ERR.NUMBER, ERR.DESCRIPTION, False)
		Exit Function
    End Select
	
	Call csInsLog(1, xStr, xRecCnt, ERR.NUMBER, ERR.DESCRIPTION, False)
	
	afDelete_OuenTenpo = True
	
End Function


'******
'*----- Z_従業員情報更新管理テーブル操作関数群
'******

Function afInsertOrUpdate_JugyoinUpdManage(ByVal vTenpoCd, ByVal vUpdateDate)
'************************************************************************
'*	関数名			: Function afInsertOrUpdate_JugyoinUpdManage
'*	機能概要		: Z_従業員情報更新管理の登録または更新を行う
'*	引数			: ByVal vTenpoCd：店舗CD(IN)
'*					: ByVal vUpdateDate：更新日付(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.6.1  Function afTouroku_OuenTenpoから分離 by 吉村
'*                  : Rev 15.11.17 エラー検知対応 by 力久
'************************************************************************
Dim xValue
Dim xResultCode
	
	afInsertOrUpdate_JugyoinUpdManage = False
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afInsertOrUpdate_JugyoinUpdManage = True
		Exit Function
	End If
	
	'SQL文
	xStr ="SELECT TOP(1) [店舗CD] FROM [Z_従業員情報更新管理]"
	xStr = xStr & " WHERE [企業CD] = " & agstrKigyoCd
	xStr = xStr & "   AND [店舗CD] = " & vTenpoCd
	
	'SELECT実行
    xResultCode = cfSelectFirstData_CPT(xStr, Nothing, xValue, "afInsertOrUpdate_JugyoinUpdManage(config_shain_Control.asp)", SESSION("PROCID"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		'SQL_SUCCESS
		'Z_従業員情報更新管理をUPDATE
		If Not(afUpdate_JugyoinUpdManage(vTenpoCd, vUpdateDate)) Then
			Exit Function
		End If
    Case SQL_DATA_NONE
		'Z_従業員情報更新管理へINSERT
		If Not(afInsert_JugyoinUpdManage(vTenpoCd, vUpdateDate)) Then
			Exit Function
		End If
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    agstrMessage = MSG_ERR001
        Else
		    agstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select
	
	afInsertOrUpdate_JugyoinUpdManage = True
	
End Function

Function afInsert_JugyoinUpdManage(ByVal vTenpoCd, ByVal vUpdateDate)
'************************************************************************
'*	関数名			: Function afInsert_JugyoinUpdManage
'*	機能概要		: Z_従業員情報更新管理の登録
'*	引数			: ByVal vTenpoCd：店舗CD(IN)
'*					: ByVal vUpdateDate：更新日付(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.6.1  Function afTouroku_OuenTenpoから分離 by 吉村
'*                  : Rev 15.11.17 エラー検知対応 by 力久
'************************************************************************
Dim xRecCnt
Dim xResultCode
	
	afInsert_JugyoinUpdManage = False
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afInsert_JugyoinUpdManage = True
		Exit Function
	End If
	
	'SQL文
	xStr = "INSERT INTO [Z_従業員情報更新管理]"
	xStr = xStr & "([企業CD]"
	xStr = xStr & ",[店舗CD]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付]"
	xStr = xStr & ") VALUES ("
	xStr = xStr & agstrKigyoCd						'<企業CD, numeric(8,0),>
	xStr = xStr & "," & vTenpoCd					'<店舗CD, numeric(4,0),>
	xStr = xStr & ",'" & SESSION("LogonID") & "'"	'<ﾕｰｻﾞID, varchar(8),>
	xStr = xStr & ",'" & vUpdateDate & "'"			'<更新日付, varchar(19),>
	xStr = xStr & ")"
	
	'INSERT実行
    xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afInsert_JugyoinUpdManage(config_shain_Control.asp)", SESSION("PROCID"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
		'DBエラー発生時
        If cfSystemRetryPossible(xResultCode) Then
		    agstrMessage = MSG_ERR001
        Else
		    agstrMessage = MSG_ERR057
        End If
		Call csInsLog(1, xStr, 0, ERR.NUMBER, ERR.DESCRIPTION, False)
		Exit Function
    End Select
	
	Call csInsLog(1, xStr, xRecCnt, ERR.NUMBER, ERR.DESCRIPTION, False)
	
	afInsert_JugyoinUpdManage = True
	
End Function

Function afUpdate_JugyoinUpdManage(ByVal vTenpoCd, ByVal vUpdateDate)
'************************************************************************
'*	関数名			: Function afUpdate_JugyoinUpdManage
'*	機能概要		: Z_従業員情報更新管理の更新
'*	引数			: ByVal vTenpoCd：店舗CD(IN)
'*					: ByVal vUpdateDate：更新日付(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.6.1  Function afTouroku_OuenTenpoから分離 by 吉村
'*                  : Rev 15.11.17 エラー検知対応 by 力久
'************************************************************************
Dim xRecCnt
Dim xResultCode
	
	afUpdate_JugyoinUpdManage = False
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afUpdate_JugyoinUpdManage = True
		Exit Function
	End If
	
	'SQL文
	xStr = "UPDATE [Z_従業員情報更新管理]"
	xStr = xStr & " SET"
	xStr = xStr & "  [ﾕｰｻﾞID] = '" & SESSION("LogonID") & "'"
	xStr = xStr & ", [更新日付] = '" & vUpdateDate & "'"
	xStr = xStr & " WHERE [企業CD] = " & agstrKigyoCd
	xStr = xStr & "   AND [店舗CD] = " & vTenpoCd
	
	'UPDATE実行
    xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afUpdate_JugyoinUpdManage(config_shain_Control.asp)", SESSION("PROCID"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
		'DBエラー発生時
        If cfSystemRetryPossible(xResultCode) Then
		    agstrMessage = MSG_ERR001
        Else
		    agstrMessage = MSG_ERR057
        End If
		Call csInsLog(1, xStr, 0, ERR.NUMBER, ERR.DESCRIPTION, False)
		Exit Function
    End Select
	
	Call csInsLog(1, xStr, xRecCnt, ERR.NUMBER, ERR.DESCRIPTION, False)
	
	afUpdate_JugyoinUpdManage = True
	
End Function

Function afGetGetsudoData()
'************************************************************************
'*	関数名			: Function afGetGetsudoData
'*	機能概要		: 月度データ取得
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴　　　　: Rev 15.12.03 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
Dim xGatudo
Dim xStartDay
Dim xEndDay

Dim xSql
Dim xCount
Dim xData()
Dim xParameterList
Dim xResultCode
    	
    afGetGetsudoData = False

    Set xParameterList = New ParameterList

    '■月度データ取得
	xSql = " SELECT "
	If Request("selShainKbn") = "0" Then
		'社員を選択した場合
		xSql = xSql & "  締日 "
		xSql = xSql & " ,月度ﾌﾗｸﾞ "
	Else
		'パート、アルバイトを選択した場合
		xSql = xSql & "  締日PA "
		xSql = xSql & " ,月度ﾌﾗｸﾞPA "
	End If

	xSql = xSql & "   FROM VM_店舗別勤怠設定 "
	xSql = xSql & "  WHERE 企業CD = ?"
	xSql = xSql & "    AND 店舗CD = ?"
    Call xParameterList.AddNumeric(agstrKigyoCd, 8, 0)          '企業CD, Numeric(8)
    Call xParameterList.AddNumeric(Request("selTenpo"), 4, 0)   '店舗CD, Numeric(4)

    'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xCount, xData, "afGetGetsudoData(config_shain_Control.asp)", SESSION("PROCID"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
	    '当月度
	    Call csGetGetudo(cfSetDateTime(),CLng(xData(0,0)),CLng(xData(1,0)),xGatudo)
        Call csGetGetudoDate(xGatudo, CLng(xData(0,0)), CLng(xData(1,0)), xStartDay, xEndDay)

        '月度終了日が処理日より大きい場合は、処理日を月度終了日とする
        If (Format(cfSetDateTime(),"yyyy/mm/dd") < xEndDay) Then
            xEndDay = Format(cfSetDateTime(),"yyyy/mm/dd")
        End If

        apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_GATUDO,P_ROW_TOGETU) = xGatudo
        apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_GATUDO_STA,P_ROW_TOGETU) = xStartDay
        apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_GATUDO_END,P_ROW_TOGETU) = xEndDay

        '初期値設定 
        apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_JINKENHI,P_ROW_TOGETU) = aplngSaikeisanKbn_Jinkenhi
        apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_KOTSUHI,P_ROW_TOGETU) = aplngSaikeisanKbn_Kotsuhi
        apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_SHOZOKU,P_ROW_TOGETU) = aplngSaikeisanKbn_Shozoku
        apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_TENPO_JINKENHI,P_ROW_TOGETU) = aplngSaikeisanKbn_TenpoHenko
        apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_TENPO_KOTSUHI,P_ROW_TOGETU) = aplngSaikeisanKbn_TenpoHenko
        apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_OUEN_KOTSUHI,P_ROW_TOGETU) = aplngSaikeisanKbn_OuenKotsuhi


        '前月度
	    xGatudo = Left(Format(DateAdd("d", -1, xGatudo & "/01"), "yyyy/mm/dd"),7)
        Call csGetGetudoDate(xGatudo, CLng(xData(0,0)), CLng(xData(1,0)), xStartDay, xEndDay)
        apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_GATUDO,P_ROW_ZENGETU) = xGatudo
        apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_GATUDO_STA,P_ROW_ZENGETU) = xStartDay
        apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_GATUDO_END,P_ROW_ZENGETU) = xEndDay

        '初期値設定
        apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_JINKENHI,P_ROW_ZENGETU) = aplngSaikeisanKbn_Jinkenhi
        apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_KOTSUHI,P_ROW_ZENGETU) = aplngSaikeisanKbn_Kotsuhi
        apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_SHOZOKU,P_ROW_ZENGETU) = aplngSaikeisanKbn_Shozoku
        apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_TENPO_JINKENHI,P_ROW_ZENGETU) = aplngSaikeisanKbn_TenpoHenko
        apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_TENPO_KOTSUHI,P_ROW_ZENGETU) = aplngSaikeisanKbn_TenpoHenko
        apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_OUEN_KOTSUHI,P_ROW_ZENGETU) = aplngSaikeisanKbn_OuenKotsuhi

        '前々月度
	    xGatudo = Left(Format(DateAdd("d", -1, xGatudo & "/01"), "yyyy/mm/dd"),7)
        Call csGetGetudoDate(xGatudo, CLng(xData(0,0)), CLng(xData(1,0)), xStartDay, xEndDay)
        apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_GATUDO,P_ROW_ZENZENGETU) = xGatudo
        apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_GATUDO_STA,P_ROW_ZENZENGETU) = xStartDay
        apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_GATUDO_END,P_ROW_ZENZENGETU) = xEndDay

        '初期値設定
        apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_JINKENHI,P_ROW_ZENZENGETU) = aplngSaikeisanKbn_Jinkenhi
        apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_KOTSUHI,P_ROW_ZENZENGETU) = aplngSaikeisanKbn_Kotsuhi
        apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_SHOZOKU,P_ROW_ZENZENGETU) = aplngSaikeisanKbn_Shozoku
        apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_TENPO_JINKENHI,P_ROW_ZENZENGETU) = aplngSaikeisanKbn_TenpoHenko
        apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_TENPO_KOTSUHI,P_ROW_ZENZENGETU) = aplngSaikeisanKbn_TenpoHenko
        apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_OUEN_KOTSUHI,P_ROW_ZENZENGETU) = aplngSaikeisanKbn_OuenKotsuhi

    Case SQL_DATA_NONE
		agstrMessage = MSG_ERR001
        Set xParameterList = Nothing
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			agstrMessage = MSG_ERR001
        Else
			agstrMessage = MSG_ERR057
        End If
        Set xParameterList = Nothing
		Exit Function
    End Select

    afGetGetsudoData = True
	
End Function
Function afIsExist_CountTanka(ByVal vTenpoCD_before, ByVal vTenpoCD_after)
'************************************************************************
'*  関数名　　　　　: Function afIsExist_CountTanka
'*  機能概要　　　　: 勤怠基本ｶｳﾝﾄ単価設定の変更チェック
'*  引数　　　　　　: vTenpoCD_before:変更前店舗CD, vTenpoCD_after:変更後店舗CD
'*  戻り値　　　　　: True:変更なし、False:変更あり
'*  備考　　　　　　: 
'*  更新履歴　　　　: Rev 15.12.03 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
Dim xSql
Dim xParameterList
Dim xResultCode
Dim xTempCnt
Dim xTempTbl()

Dim xColIdx

    afIsExist_CountTanka = False


    Set xParameterList = New ParameterList

	xSql = xSql & "SELECT  "
	xSql = xSql & "  ｶｳﾝﾄ1単価 "
	xSql = xSql & " ,ｶｳﾝﾄ2単価 "
	xSql = xSql & " ,ｶｳﾝﾄ3単価 "
	xSql = xSql & " ,ｶｳﾝﾄ1計上区分 "
	xSql = xSql & " ,ｶｳﾝﾄ2計上区分 "
	xSql = xSql & " ,ｶｳﾝﾄ3計上区分 "
	xSql = xSql & "FROM ("
	xSql = xSql & "     SELECT TOP 1 * "
	xSql = xSql & "     FROM M_勤怠基本ｶｳﾝﾄ単価設定 "
	xSql = xSql & "     WHERE (企業CD=( SELECT 参照企業CD "
	xSql = xSql & "                     FROM VM_店舗別勤怠設定 "
	xSql = xSql & "                     WHERE 企業CD = ? "
	xSql = xSql & "                     AND   店舗CD = ?) "
    Call xParameterList.AddNumeric(agstrKigyoCd, 8, 0)      '企業CD, Numeric(8)
    Call xParameterList.AddNumeric(vTenpoCD_after, 4, 0)    '店舗CD, Numeric(4)

	xSql = xSql & "         AND 店舗CD = 0) "
	xSql = xSql & "     OR   (企業CD = ? "
	xSql = xSql & "         AND 店舗CD = ?) "
    Call xParameterList.AddNumeric(agstrKigyoCd, 8, 0)      '企業CD, Numeric(8)
    Call xParameterList.AddNumeric(vTenpoCD_after, 4, 0)    '店舗CD, Numeric(4)

	xSql = xSql & "     ORDER BY 店舗CD DESC "
	xSql = xSql & "     ) M_単価設定_変更後 "

	xSql = xSql & "UNION ALL "

	xSql = xSql & "SELECT "
	xSql = xSql & "  ｶｳﾝﾄ1単価 "
	xSql = xSql & " ,ｶｳﾝﾄ2単価 "
	xSql = xSql & " ,ｶｳﾝﾄ3単価 "
	xSql = xSql & " ,ｶｳﾝﾄ1計上区分 "
	xSql = xSql & " ,ｶｳﾝﾄ2計上区分 "
	xSql = xSql & " ,ｶｳﾝﾄ3計上区分 "
	xSql = xSql & "FROM ("
	xSql = xSql & "     SELECT TOP 1 * "
	xSql = xSql & "     FROM M_勤怠基本ｶｳﾝﾄ単価設定 "
	xSql = xSql & "     WHERE (企業CD=( SELECT 参照企業CD "
	xSql = xSql & "                     FROM VM_店舗別勤怠設定 "
	xSql = xSql & "                     WHERE 企業CD = ? "
	xSql = xSql & "                     AND   店舗CD = ?) "

    Call xParameterList.AddNumeric(agstrKigyoCd, 8, 0)      '企業CD, Numeric(8)
    Call xParameterList.AddNumeric(vTenpoCD_before, 4, 0)   '店舗CD, Numeric(4)
	xSql = xSql & "         AND 店舗CD = 0) "
	xSql = xSql & "     OR   (企業CD = ? "
	xSql = xSql & "         AND 店舗CD = ?) "

    Call xParameterList.AddNumeric(agstrKigyoCd, 8, 0)      '企業CD, Numeric(8)
    Call xParameterList.AddNumeric(vTenpoCD_before, 4, 0)   '店舗CD, Numeric(4)

	xSql = xSql & "     ORDER BY 店舗CD DESC "
	xSql = xSql & "     ) M_単価設定_変更前 "

    'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afIsExist_CountTanka(config_shain_Control.asp)", SESSION("PROCID"), apblnConst_DebugMode)
   Select Case xResultCode
    Case SQL_SUCCESS
       
     If (xTempCnt = 1) Then
        Set xParameterList = Nothing
        Exit Function 
    Else
        For xColIdx = 0 To Ubound(xTempTbl,1)
            If (CLng(xTempTbl(xColIdx,0)) <> CLng(xTempTbl(xColIdx,1)))  Then
                Set xParameterList = Nothing
                Exit Function
            End If
        Next
    End If

    Case SQL_DATA_NONE

    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
	        agstrMessage = MSG_ERR001
        Else
	        agstrMessage = MSG_ERR057
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

    afIsExist_CountTanka = True


End Function
Function afIsExist_KihonKotsuhi(ByVal vTenpoCD_before, ByVal vTenpoCD_after)
'************************************************************************
'*  関数名　　　　　: Function afIsExist_KihonKotsuhi
'*  機能概要　　　　: 勤怠基本交通費の変更チェック
'*  引数　　　　　　: vTenpoCD_before:変更前店舗CD, vTenpoCD_after:変更後店舗CD
'*  戻り値　　　　　: True:変更なし、False:変更あり
'*  備考　　　　　　: 
'*  更新履歴　　　　: Rev 15.12.03 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
Dim xSql
Dim xParameterList
Dim xResultCode

    afIsExist_KihonKotsuhi = False


    Set xParameterList = New ParameterList

	xSql = xSql & "SELECT 企業CD "
	xSql = xSql & "FROM ("
	xSql = xSql & "     SELECT TOP 1 * "
	xSql = xSql & "     FROM M_勤怠基本交通費 "
	xSql = xSql & "     WHERE (企業CD=( SELECT 参照企業CD "
	xSql = xSql & "                     FROM VM_店舗別勤怠設定 "
	xSql = xSql & "                     WHERE 企業CD = ? "
	xSql = xSql & "                     AND   店舗CD = ?) "
    Call xParameterList.AddNumeric(agstrKigyoCd, 8, 0)      '企業CD, Numeric(8)
    Call xParameterList.AddNumeric(vTenpoCD_after, 4, 0)    '店舗CD, Numeric(4)

	xSql = xSql & "         AND 店舗CD = 0) "
	xSql = xSql & "     OR   (企業CD = ? "
	xSql = xSql & "         AND 店舗CD = ?) "
    Call xParameterList.AddNumeric(agstrKigyoCd, 8, 0)      '企業CD, Numeric(8)
    Call xParameterList.AddNumeric(vTenpoCD_after, 4, 0)    '店舗CD, Numeric(4)

	xSql = xSql & "     ORDER BY 店舗CD DESC "
	xSql = xSql & "     ) M_勤怠基本交通費_変更後 "

	xSql = xSql & "WHERE EXISTS( "
	xSql = xSql & "     SELECT * FROM ("

	xSql = xSql & "                     SELECT TOP 1 * "
	xSql = xSql & "                     FROM M_勤怠基本交通費 "
	xSql = xSql & "                     WHERE (企業CD=( SELECT 参照企業CD "
	xSql = xSql & "                                     FROM VM_店舗別勤怠設定 "
	xSql = xSql & "                                     WHERE 企業CD = ? "
	xSql = xSql & "                                     AND   店舗CD = ?) "
    Call xParameterList.AddNumeric(agstrKigyoCd, 8, 0)      '企業CD, Numeric(8)
    Call xParameterList.AddNumeric(vTenpoCD_before, 4, 0)   '店舗CD, Numeric(4)

	xSql = xSql & "                         AND 店舗CD = 0) "
	xSql = xSql & "                     OR   (企業CD = ? "
	xSql = xSql & "                     AND 店舗CD = ?) "
    Call xParameterList.AddNumeric(agstrKigyoCd, 8, 0)      '企業CD, Numeric(8)
    Call xParameterList.AddNumeric(vTenpoCD_before, 4, 0)   '店舗CD, Numeric(4)

	xSql = xSql & "                     ORDER BY 店舗CD DESC "
	xSql = xSql & "                     ) M_勤怠基本交通費_変更前 "

	xSql = xSql & "     WHERE M_勤怠基本交通費_変更後.交通費 = M_勤怠基本交通費_変更前.交通費 "
	xSql = xSql & "   )"


    'SQL実行
    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afIsExist_KihonKotsuhi(config_shain_Control.asp)", SESSION("PROCID"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        Set xParameterList = Nothing
        Exit Function 
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
	        agstrMessage = MSG_ERR001
        Else
	        agstrMessage = MSG_ERR057
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

    afIsExist_KihonKotsuhi = True


End Function

Function afIsExist_TankaTime(ByVal vTenpoCD_before, ByVal vTenpoCD_after)
'************************************************************************
'*  関数名　　　　　: Function afIsExist_TankaTime
'*  機能概要　　　　: 単価時間設定の変更チェック
'*  引数　　　　　　: vTenpoCD_before:変更前店舗CD, vTenpoCD_after:変更後店舗CD
'*  戻り値　　　　　: True:変更なし、False:変更あり
'*  備考　　　　　　: 
'*  更新履歴　　　　: Rev 15.12.03 №15_053 勤怠強制更新対応 by 佐藤
'*          　　　　: Rev 19.3.19 勤怠2018リリースによるエラー対応 by tamura
'************************************************************************
Dim xSql
Dim xParameterList
Dim xResultCode
Dim xIdx
Dim xTempCnt
Dim xTempTbl()
Dim xFcKigyo
Dim xColIdx


    afIsExist_TankaTime = False

    Set xParameterList = New ParameterList

    '◆FC設定チェック
	xSql = xSql & "SELECT   M_店舗.FCｵｰﾅｰ企業CD "
	xSql = xSql & "FROM     M_店舗 "
	xSql = xSql & "INNER JOIN M_企業修正 "
	xSql = xSql & "ON       M_店舗.FCｵｰﾅｰ企業CD = M_企業修正.企業CD "
	xSql = xSql & "AND      ＦＣ店舗設定 = 1 "

	xSql = xSql & "WHERE    M_店舗.企業CD = ? "
	xSql = xSql & "AND      M_店舗.店舗CD = ? "

    Call xParameterList.AddNumeric(agstrKigyoCd, 8, 0)      '企業CD, Numeric(8)
    Call xParameterList.AddNumeric(vTenpoCD_before, 4, 0)   '店舗CD, Numeric(4)

    'SQL実行
    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xFcKigyo, "afIsExist_TankaTime(config_shain_Control.asp)", SESSION("PROCID"), apblnConst_DebugMode)
    
    Select Case xResultCode
    Case SQL_SUCCESS
	Case SQL_DATA_NONE 
        xFcKigyo = 0
    Case Else
        'SQL_NG    
        If cfSystemRetryPossible(xResultCode) Then
	        agstrMessage = MSG_ERR001
        Else
	        agstrMessage = MSG_ERR057
        End If
        Set xParameterList = Nothing
        Exit Function 
    End Select    



    '◆単価時間設定変更チェック
    For xIdx = 0 To 5

        xParameterList.Clear()
        xSql = ""

	    xSql = xSql & "SELECT  "
	    xSql = xSql & "       単価1UP設定"
	    xSql = xSql & "      ,単価2UP設定"
	    xSql = xSql & "      ,単価3UP設定"
	    xSql = xSql & "      ,単価4UP設定"
	    xSql = xSql & "      ,単価1UP設定区分"
	    xSql = xSql & "      ,単価2UP設定区分"
	    xSql = xSql & "      ,単価3UP設定区分"
	    xSql = xSql & "      ,単価4UP設定区分"
	    xSql = xSql & "      ,残業UP設定"
	    xSql = xSql & "      ,残業UP設定区分"
	    xSql = xSql & "      ,基本単価UP設定"
	    xSql = xSql & "      ,基本単価UP設定区分 "
        If (xIdx > 2) Then
	        xSql = xSql & "      ,特殊日付FROM"
	        xSql = xSql & "      ,特殊日付TO "
        End If

	    xSql = xSql & "FROM ( "
	    xSql = xSql & "     SELECT TOP 1 *"
	    xSql = xSql & "     FROM ( "
        '---①店舗単位設定---
	    xSql = xSql & "         SELECT 1 AS 固定優先順位_勤怠2012, * "
	    xSql = xSql & "         FROM M_単価時間設定 "
	    xSql = xSql & "         WHERE   企業CD = ? "
	    xSql = xSql & "         AND     業態CD = 0 "
	    xSql = xSql & "         AND     店舗CD = ? "
	    xSql = xSql & "         AND     適用区分 = ? "
        Call xParameterList.AddNumeric(agstrKigyoCd, 8, 0)      '企業CD, Numeric(8)
        Call xParameterList.AddNumeric(vTenpoCD_after, 4, 0)    '店舗CD, Numeric(4)
        Call xParameterList.AddNumeric(xIdx, 1, 0)              '適用区分, Numeric(1)

        If (Clng(xFcKigyo) <> 0) Then
            '---②FC企業単位設定---
	        xSql = xSql & "         UNION ALL"
	        xSql = xSql & "         SELECT 2 AS 固定優先順位_勤怠2012, * "
	        xSql = xSql & "         FROM M_単価時間設定 "
	        xSql = xSql & "         WHERE   企業CD = ? "
	        xSql = xSql & "         AND     業態CD = 0 "
	        xSql = xSql & "         AND     店舗CD = 0 "
	        xSql = xSql & "         AND     適用区分 = ? "
            Call xParameterList.AddNumeric(xFcKigyo, 8, 0)      '企業CD, Numeric(8)
            Call xParameterList.AddNumeric(xIdx, 1, 0)          '適用区分, Numeric(1)

        End If

        '---③業態単位設定---
	    xSql = xSql & "         UNION ALL"
	    xSql = xSql & "         SELECT 3 AS 固定優先順位_勤怠2012, * "
	    xSql = xSql & "         FROM M_単価時間設定 "
	    xSql = xSql & "         WHERE   企業CD = ? "
	    xSql = xSql & "         AND     業態CD = (SELECT 業態CD FROM M_店舗 WHERE 企業CD = ? AND 店舗CD = ?) "
	    xSql = xSql & "         AND     店舗CD = 0 "
	    xSql = xSql & "         AND     適用区分 = ? "
        Call xParameterList.AddNumeric(agstrKigyoCd, 8, 0)      '企業CD, Numeric(8)
        Call xParameterList.AddNumeric(agstrKigyoCd, 8, 0)      '企業CD, Numeric(8)
        Call xParameterList.AddNumeric(vTenpoCD_after, 4, 0)    '店舗CD, Numeric(4)
        Call xParameterList.AddNumeric(xIdx, 1, 0)              '適用区分, Numeric(1)

        '---④企業単位設定---
	    xSql = xSql & "         UNION ALL"
	    xSql = xSql & "         SELECT 4 AS 固定優先順位_勤怠2012, * "
	    xSql = xSql & "         FROM M_単価時間設定 "
	    xSql = xSql & "         WHERE   企業CD = ? "
	    xSql = xSql & "         AND     業態CD = 0 "
	    xSql = xSql & "         AND     店舗CD = 0 "
	    xSql = xSql & "         AND     適用区分 = ? "
        Call xParameterList.AddNumeric(agstrKigyoCd, 8, 0)      '企業CD, Numeric(8)
        Call xParameterList.AddNumeric(xIdx, 1, 0)              '適用区分, Numeric(1)

	    xSql = xSql & "         ) AS WK "
	    xSql = xSql & "     ORDER BY 固定優先順位_勤怠2012 "
	    xSql = xSql & "     ) AS M_単価時間設定_変更後 "

	    xSql = xSql & "UNION ALL "

	    xSql = xSql & "         SELECT "
	    xSql = xSql & "       単価1UP設定"
	    xSql = xSql & "      ,単価2UP設定"
	    xSql = xSql & "      ,単価3UP設定"
	    xSql = xSql & "      ,単価4UP設定"
	    xSql = xSql & "      ,単価1UP設定区分"
	    xSql = xSql & "      ,単価2UP設定区分"
	    xSql = xSql & "      ,単価3UP設定区分"
	    xSql = xSql & "      ,単価4UP設定区分"
	    xSql = xSql & "      ,残業UP設定"
	    xSql = xSql & "      ,残業UP設定区分"
	    xSql = xSql & "      ,基本単価UP設定"
	    xSql = xSql & "      ,基本単価UP設定区分 "
        If (xIdx > 2) Then
	        xSql = xSql & "      ,特殊日付FROM"
	        xSql = xSql & "      ,特殊日付TO "
        End If

	    xSql = xSql & "         FROM ( "
	    xSql = xSql & "             SELECT TOP 1 * "
	    xSql = xSql & "             FROM ("
        '---①店舗単位設定---
	    xSql = xSql & "                 SELECT 1 AS 固定優先順位_勤怠2012, *"
	    xSql = xSql & "                 FROM M_単価時間設定 "
	    xSql = xSql & "                 WHERE   企業CD = ? "
	    xSql = xSql & "                 AND     業態CD = 0 "
	    xSql = xSql & "                 AND     店舗CD = ? "
	    xSql = xSql & "                 AND     適用区分 = ? "
        Call xParameterList.AddNumeric(agstrKigyoCd, 8, 0)      '企業CD, Numeric(8)
        Call xParameterList.AddNumeric(vTenpoCD_before, 4, 0)    '店舗CD, Numeric(4)
        Call xParameterList.AddNumeric(xIdx, 1, 0)              '適用区分, Numeric(1)

        If (Clng(xFcKigyo) <> 0) Then
            '---②FC企業単位設定---
	        xSql = xSql & "                 UNION ALL"
	        xSql = xSql & "                 SELECT 2 AS 固定優先順位_勤怠2012, * "
	        xSql = xSql & "                 FROM M_単価時間設定 "
	        xSql = xSql & "                 WHERE   企業CD = ? "
	        xSql = xSql & "                 AND     業態CD = 0 "
	        xSql = xSql & "                 AND     店舗CD = 0 "
	        xSql = xSql & "                 AND     適用区分 = ? "

            Call xParameterList.AddNumeric(agstrKigyoCd, 8, 0)      '企業CD, Numeric(8)
            Call xParameterList.AddNumeric(xIdx, 1, 0)              '適用区分, Numeric(1)
        End If
        '---③業態単位設定---
	    xSql = xSql & "                 UNION ALL"
	    xSql = xSql & "                 SELECT 3 AS 固定優先順位_勤怠2012, * "
	    xSql = xSql & "                 FROM M_単価時間設定 "
	    xSql = xSql & "                 WHERE   企業CD = ? "
	    xSql = xSql & "                 AND     業態CD = (SELECT 業態CD FROM M_店舗 WHERE 企業CD = ? AND 店舗CD = ?) "
	    xSql = xSql & "                 AND     店舗CD = 0 "
	    xSql = xSql & "                 AND     適用区分 = ? "
        Call xParameterList.AddNumeric(agstrKigyoCd, 8, 0)      '企業CD, Numeric(8)
        Call xParameterList.AddNumeric(agstrKigyoCd, 8, 0)      '企業CD, Numeric(8)
        Call xParameterList.AddNumeric(vTenpoCD_before, 4, 0)   '店舗CD, Numeric(4)
        Call xParameterList.AddNumeric(xIdx, 1, 0)              '適用区分, Numeric(1)
        '---④企業単位設定---
	    xSql = xSql & "                 UNION ALL"
	    xSql = xSql & "                 SELECT 4 AS 固定優先順位_勤怠2012, * "
	    xSql = xSql & "                 FROM M_単価時間設定 "
	    xSql = xSql & "                 WHERE   企業CD = ? "
	    xSql = xSql & "                 AND     業態CD = 0 "
	    xSql = xSql & "                 AND     店舗CD = 0 "
	    xSql = xSql & "                 AND     適用区分 = ? "
        Call xParameterList.AddNumeric(agstrKigyoCd, 8, 0)      '企業CD, Numeric(8)
        Call xParameterList.AddNumeric(xIdx, 1, 0)              '適用区分, Numeric(1)
	    xSql = xSql & "                 ) AS WK "
	    xSql = xSql & "             ORDER BY 固定優先順位_勤怠2012 "
	    xSql = xSql & "             ) AS M_単価時間設定_変更前 "


        'SQL実行
        xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afIsExist_TankaTime(config_shain_Control.asp)", SESSION("PROCID"), apblnConst_DebugMode)
       Select Case xResultCode
        Case SQL_SUCCESS
            If (xTempCnt = 1) Then
                Set xParameterList = Nothing
                Exit Function 
            Else
                For xColIdx = 0 To Ubound(xTempTbl,1)
                    If (xColIdx < 12) Then
                        If (Clng(xTempTbl(xColIdx,0)) <> Clng(xTempTbl(xColIdx,1)))  Then
                            Set xParameterList = Nothing
                            Exit Function
                        End If
                    Else
                        If (Cstr(xTempTbl(xColIdx,0)) <> Cstr(xTempTbl(xColIdx,1)))  Then
                            Set xParameterList = Nothing
                            Exit Function
                        End If
                    End If
                Next
            End If

        Case SQL_DATA_NONE

        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
	            agstrMessage = MSG_ERR001
            Else
	            agstrMessage = MSG_ERR057
            End If
            Set xParameterList = Nothing
            Exit Function
        End Select
    Next


    Set xParameterList = Nothing

    afIsExist_TankaTime = True


End Function

Function afIsExist_KintaiData(ByVal vGatudo_Sta, ByVal vGatudo_End)
'************************************************************************
'*  関数名　　　　　: Function afIsExist_KintaiData
'*  機能概要　　　　: 勤怠Fの存在チェック
'*  引数　　　　　　: vGatudo_Sta:月度開始日, vGatudo_End:月度終了日
'*  戻り値　　　　　: True:該当データあり、False:該当データなし
'*  備考　　　　　　: 
'*  更新履歴　　　　: Rev 15.12.03 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
Dim xSql
Dim xParameterList
Dim xResultCode

    afIsExist_KintaiData = False


    Set xParameterList = New ParameterList

	xSql = xSql & "SELECT 企業CD "
	xSql = xSql & "FROM B_勤怠F "
	xSql = xSql & "WHERE 企業CD = ? "
	xSql = xSql & "AND   社員CD = ? "
	xSql = xSql & "AND   年月日 BETWEEN ? AND ? "
	xSql = xSql & "AND   実労働時間 > 0 "

    Call xParameterList.AddNumeric(agstrKigyoCd, 8, 0)  '企業CD, Numeric(8)
    Call xParameterList.AddNumeric(agstrShainCd, 8, 0)  '店舗CD, Numeric(8)
    Call xParameterList.AddVarchar(vGatudo_Sta, 10)      '年月,   Varchar(7)
    Call xParameterList.AddVarchar(vGatudo_End, 10)      '年月,   Varchar(7)

    'SQL実行
    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afIsExist_KintaiData(config_shain_Control.asp)", SESSION("PROCID"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        Set xParameterList = Nothing
        Exit Function 
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
	        agstrMessage = MSG_ERR001
        Else
	        agstrMessage = MSG_ERR057
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

    afIsExist_KintaiData = True

End Function
Function afIsExist_OuenData(ByVal vGatudo_Sta, ByVal vGatudo_End)
'************************************************************************
'*  関数名　　　　　: Function afIsExist_OuenData
'*  機能概要　　　　: 応援Fの存在チェック
'*  引数　　　　　　: vGatudo_Sta:月度開始日, vGatudo_End:月度終了日
'*  戻り値　　　　　: True:該当データあり、False:該当データなし
'*  備考　　　　　　: 
'*  更新履歴　　　　: Rev 15.12.03 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
Dim xSql
Dim xParameterList
Dim xResultCode

    afIsExist_OuenData = False


    Set xParameterList = New ParameterList

	xSql = xSql & "SELECT 企業CD "
	xSql = xSql & "FROM B_応援F "
	xSql = xSql & "WHERE 企業CD = ? "
	xSql = xSql & "AND   社員CD = ? "
	xSql = xSql & "AND   年月日 BETWEEN ? AND ? "

    Call xParameterList.AddNumeric(agstrKigyoCd, 8, 0)  '企業CD, Numeric(8)
    Call xParameterList.AddNumeric(agstrShainCd, 8, 0)  '店舗CD, Numeric(8)
    Call xParameterList.AddVarchar(vGatudo_Sta, 10)      '年月,   Varchar(7)
    Call xParameterList.AddVarchar(vGatudo_End, 10)      '年月,   Varchar(7)

    'SQL実行
    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afIsExist_OuenData(config_shain_Control.asp)", SESSION("PROCID"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        Set xParameterList = Nothing
        Exit Function 
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
	        agstrMessage = MSG_ERR001
        Else
	        agstrMessage = MSG_ERR057
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

    afIsExist_OuenData = True

End Function
'******
'*----- B_勤怠再計算対象テーブル操作関数群
'******
Function afInsert_SaikeisanTaisho(ByVal vGatudo,ByVal vTaishoKbn)
'************************************************************************
'*	関数名			: Function afInsert_SaikeisanTaisho
'*	機能概要		: M_従業員別応援先店舗の登録
'*	引数			: ByVal vGatudo：対象月度(IN)
'*					: ByVal vTaishoKbn：再計算対象区分(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴　　　　: Rev 15.12.03 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
Dim xRecCnt
Dim xResultCode
Dim xParameterList
    	
	afInsert_SaikeisanTaisho = False
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afInsert_SaikeisanTaisho = True
		Exit Function
	End If
	
     Set xParameterList = New ParameterList

	'SQL文
	xStr = "INSERT INTO [B_勤怠再計算対象]"
	xStr = xStr & "([企業CD]"
	xStr = xStr & ",[社員CD]"
	xStr = xStr & ",[対象月度]"
	xStr = xStr & ",[入力元区分]"
	xStr = xStr & ",[再計算対象区分]"
	xStr = xStr & ") VALUES ("
	xStr = xStr & "  ? "
	xStr = xStr & " ,? "
	xStr = xStr & " ,? "
	xStr = xStr & " ,? "
	xStr = xStr & " ,? "
	xStr = xStr & ")"

    Call xParameterList.AddNumeric(agstrKigyoCd, 8, 0)      '企業CD, Numeric(8)
    Call xParameterList.AddNumeric(agstrShainCd, 8, 0)      '社員CD, Numeric(8)
    Call xParameterList.AddVarchar(vGatudo, 7)              '対象月度,   Varchar(7)
    Call xParameterList.AddNumeric(P_NYURYOKUMOTO_KBN, 2, 0)'入力元区分, Numeric(2)
    Call xParameterList.AddNumeric(vTaishoKbn, 3, 0)        '再計算対象区分, Numeric(1)

	
	'INSERT実行
    xResultCode = cfExecuteSql_CPT(xStr, xParameterList, xRecCnt, "afInsert_SaikeisanTaisho(config_shain_Control.asp)", SESSION("PROCID"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
		'DBエラー発生時
        If cfSystemRetryPossible(xResultCode) Then
		    agstrMessage = MSG_ERR001
        Else
		    agstrMessage = MSG_ERR057
        End If
        Set xParameterList = Nothing
		Exit Function
    End Select
	
	Set xParameterList = Nothing
	afInsert_SaikeisanTaisho = True
	
End Function

'******
'*----- M_企業変形詳細ﾊﾟﾀｰﾝテーブル操作関数群
'******
Function afGetKigyoHenkeiSyosaiPatternData(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetKigyoHenkeiSyosaiPatternData
'*	機能概要		: 企業変形詳細ﾊﾟﾀｰﾝデータ取得処理
'*	引数			: ByRef rListTbl：企業変形詳細ﾊﾟﾀｰﾝデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev. YY.M.DD 新規作成 by 藤本
'*                  : Rev 15.8.17  №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'*                  : Rev 15.11.17 エラー検知対応 by 力久
'************************************************************************
Dim xStr
Dim xResultCode
	
	afGetKigyoHenkeiSyosaiPatternData = False
	
	'SQL文
	xStr = ""
	xStr = xStr & " SELECT M_企業変形詳細ﾊﾟﾀｰﾝ.企業CD "
	xStr = xStr & "   , 変形詳細ﾊﾟﾀｰﾝCD "
	xStr = xStr & "   , 変形詳細ﾊﾟﾀｰﾝ名称 "
	xStr = xStr & "   , シフト_社員労働時間_日 "
	xStr = xStr & "   , シフト_社員労働時間_週 "
	xStr = xStr & "   , シフト_社員労働時間_週_月年換算 "
	xStr = xStr & "   , シフト_PA労働時間_日 "
	xStr = xStr & "   , シフト_PA労働時間_週 "
	xStr = xStr & "   , シフト_PA労働時間_週_月年換算 "
	xStr = xStr & "   , シフト_年間労働日数_警告 "
	xStr = xStr & "   , シフト_連続勤務日数_警告 "
	xStr = xStr & "   , 勤怠_社員労働時間_日 "
	xStr = xStr & "   , 勤怠_社員労働時間_週 "
	xStr = xStr & "   , 勤怠_社員労働時間_週_月年換算 "
	xStr = xStr & "   , 勤怠_PA労働時間_日 "
	xStr = xStr & "   , 勤怠_PA労働時間_週 "
	xStr = xStr & "   , 勤怠_PA労働時間_週_月年換算 "
	xStr = xStr & "   , 勤怠_年間労働日数_警告 "
	xStr = xStr & "   , 勤怠_連続勤務日数_警告 "
	xStr = xStr & "   , 労基限度_社員労働時間_日 "
	xStr = xStr & "   , 労基限度_社員労働時間_週 "
	xStr = xStr & "   , 労基限度_社員労働時間_週_月年換算 "
	xStr = xStr & "   , 労基限度_PA労働時間_日 "
	xStr = xStr & "   , 労基限度_PA労働時間_週 "
	xStr = xStr & "   , 労基限度_PA労働時間_週_月年換算 "
	xStr = xStr & "   , 労基限度_年間労働日数_警告 "
	xStr = xStr & "   , 労基限度_連続勤務日数_警告 "
	xStr = xStr & "   , シフト_留学生労働時間_日 "
	xStr = xStr & "   , シフト_留学生労働時間_週 "
	xStr = xStr & "   , 勤怠_留学生労働時間_日 "
	xStr = xStr & "   , 勤怠_留学生労働時間_週 "
	xStr = xStr & "   , 労基限度_留学生労働時間_日 "
	xStr = xStr & "   , 労基限度_留学生労働時間_週 "
	xStr = xStr & "   , 勤怠_残業時間_1週間 "
	xStr = xStr & "   , 勤怠_残業時間_2週間 "
	xStr = xStr & "   , 勤怠_残業時間_4週間 "
	xStr = xStr & "   , 勤怠_残業時間_1ヶ月 "
	xStr = xStr & "   , 勤怠_残業時間_2ヶ月 "
	xStr = xStr & "   , 勤怠_残業時間_3ヶ月 "
	xStr = xStr & "   , 勤怠_残業時間_1年間 "
	xStr = xStr & "   , シフト_残業時間_1週間 "
	xStr = xStr & "   , シフト_残業時間_2週間 "
	xStr = xStr & "   , シフト_残業時間_4週間 "
	xStr = xStr & "   , シフト_残業時間_1ヶ月 "
	xStr = xStr & "   , シフト_残業時間_2ヶ月 "
	xStr = xStr & "   , シフト_残業時間_3ヶ月 "
	xStr = xStr & "   , シフト_残業時間_1年間 "
	xStr = xStr & "   , M_企業変形詳細ﾊﾟﾀｰﾝ.ﾕｰｻﾞID "
	xStr = xStr & "   , M_企業変形詳細ﾊﾟﾀｰﾝ.更新日付  "
	xStr = xStr & "   FROM M_店舗 "
	xStr = xStr & "   LEFT JOIN M_企業修正 FC判定用企業修正 "
	xStr = xStr & "   ON M_店舗.FCｵｰﾅｰ企業CD = FC判定用企業修正.企業CD "
	xStr = xStr & "   AND FC判定用企業修正.FC店舗設定 = 1 "
	xStr = xStr & "   INNER JOIN M_企業変形詳細ﾊﾟﾀｰﾝ  "
	xStr = xStr & "   ON IsNull(FC判定用企業修正.企業CD, M_店舗.企業CD) = M_企業変形詳細ﾊﾟﾀｰﾝ.企業CD "
	xStr = xStr & " WHERE "
	xStr = xStr & "   M_店舗.企業CD = " & agstrKigyoCd
	xStr = xStr & "   AND M_店舗.店舗CD = " & cfNullToDefault(apstrTenpoCd,Request("selTenpo"))
	
    'SQL実行
    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, rListCnt, rListTbl, "afGetKigyoHenkeiSyosaiPatternData(config_shain_Control.asp)", SESSION("PROCID"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		'SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    agstrMessage = MSG_ERR001
        Else
		    agstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select
	
	afGetKigyoHenkeiSyosaiPatternData = True
End Function



Function afGetKintaiKihonInfoData(ByVal vKigyoCd, ByVal vTenpoCd, ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetTenpoKbn
'*	機能概要		: 勤怠基本情報取得処理
'*					: ByVal vKigyoCd：企業CD(IN)
'*					: ByVal vTenpoCd：店舗CD(IN)
'*					: ByRef rListTbl：勤怠基本情報(交通費支払元)(OUT)
'*					: ByRef rListCnt：勤怠基本情報(交通費支払元)数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			: 旧店舗切替時、勤怠基本情報(交通費支払元)を再取得
'*	更新履歴		: Rev 15.6.8 新規作成 応援交通費対応 by 田中
'*                  : Rev 15.11.17 エラー検知対応 by 力久
'************************************************************************
Dim xResultCode
	
	afGetKintaiKihonInfoData = False
	
	If agblnDummyMode Then
		'ダミーデータ
		afGetKintaiKihonInfoData = True
		Exit Function
	End If
	
	'SQL文
	xStr = " "
	xStr = xStr & " SELECT "
	xStr = xStr & "     CASE WHEN [FC判定用企業修正].[ＦＣ店舗設定] = 1 "
	xStr = xStr & "     THEN (SELECT [M_勤怠基本].[交通費支払元] FROM [M_勤怠基本] WHERE [M_勤怠基本].[企業CD]=[M_店舗].[FCｵｰﾅｰ企業CD]) "
	xStr = xStr & "     ELSE (SELECT [M_勤怠基本].[交通費支払元] FROM [M_勤怠基本] WHERE [M_勤怠基本].[企業CD] = " & vKigyoCd & ") END AS 交通費支払元 "
	xStr = xStr & " FROM [M_店舗] "
	xStr = xStr & " LEFT JOIN [M_勤怠基本] "
	xStr = xStr & "   ON [M_店舗].企業CD = [M_勤怠基本].企業CD "
	xStr = xStr & " LEFT JOIN [M_企業修正] FC判定用企業修正 "
	xStr = xStr & "   ON [M_店舗].FCｵｰﾅｰ企業CD = FC判定用企業修正.企業CD "
	xStr = xStr & "  AND FC判定用企業修正.FC店舗設定 = 1 "
	xStr = xStr & " WHERE [M_店舗].企業CD = " & vKigyoCd
	xStr = xStr & "   AND [M_店舗].店舗CD = " & vTenpoCd
	
    'SQL実行
    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, rListCnt, rListTbl, "afGetKintaiKihonInfoData(config_shain_Control.asp)", SESSION("PROCID"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		'SQL_SUCCESS
    Case SQL_DATA_NONE
        Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    agstrMessage = MSG_ERR001
        Else
		    agstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select
	
	afGetKintaiKihonInfoData = True
	
End Function

%>

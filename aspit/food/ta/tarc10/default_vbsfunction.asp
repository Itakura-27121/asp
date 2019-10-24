<!-- default_vbsfunction.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************************
'*  ファイル名  : default_vbsfunction.asp
'*  機能概要    : プログラム固有の画面共通関数VBScript
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************

Function afGetMessage(ByVal vErrorCode)
'************************************************************************************
'*  関数名      : Function afGetMessage
'*  機能概要    : エラーメッセージを取得
'*  引数        : ByVal vErrorCode : エラーコード(IN)
'*  戻り値      : エラーメッセージ
'*  備考        :
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xMessage
    
    Select Case vErrorCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        xMessage = ""
    Case P_CON_RESULT_CODE_KIGYO_MASTER_NONE
        '"企業マスタが登録されていません。"
        xMessage = Replace(MSG_INF005, "{0}", "企業")
    Case P_CON_RESULT_CODE_TENPO_MASTER_NONE
        '"店舗マスタが登録されていません。"
        xMessage = Replace(MSG_INF005, "{0}", "店舗")
    Case P_CON_RESULT_CODE_GYOTAI_MASTER_NONE
        '"業態マスタに必要なデータが存在しませんでした。"
        xMessage = Replace(MSG_INF006,"{0}","業態マスタ")
    Case P_CON_RESULT_CODE_CHIKU_MASTER_NONE
        '"地区マスタに必要なデータが存在しませんでした。"
        xMessage = Replace(MSG_INF006,"{0}","地区マスタ")
    Case P_CON_RESULT_CODE_JIKANTAI_MASTER_NONE
        '"時間帯マスタ(売上基本マスタ)に必要なデータが存在しませんでした。"
        xMessage = Replace(MSG_INF006,"{0}","時間帯マスタ(売上基本マスタ)")
    Case P_CON_RESULT_CODE_URIAGEKIHON_MASTER_NONE
        '"売上基本マスタに必要なデータが存在しませんでした。"
        xMessage = Replace(MSG_INF006,"{0}","売上基本マスタ")
	Case P_CON_RESULT_CODE_JIKANTAI_MST_SOUI_ARI
		'時間帯の設定が異なりますので合計は表示できません。<br>同一条件になるように条件を絞って検索してください。
		xMessage = MSG_ERR029
	Case P_CON_RESULT_CODE_URIAGEKIHON_MST_SOUI_ARI
		xMessage = "売上基本マスタの設定が異なりますので合計は表示できません。<br>同一条件になるように条件を絞って検索してください。"
	Case P_CON_RESULT_CODE_SANSHOUKIKAN_GAI
		xMessage = "参照期間外です。<br>年度：{0}、月度：{1}、日：{2}以降のデータが参照可能です。"
    Case G_CON_RESULT_CODE_NO_DATA
        '"検索データはありませんでした。"
        xMessage = MSG_INF007
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        '"現在アクセスが集中しているか、処理に時間がかかっている可能性があります。<br>大変申し訳ありませんが、 しばらく時間をあけてから再度実行してください。<br>※検索条件がある場合は項目を絞り込んでから再度実行してください。"
        xMessage = MSG_ERR001
    Case Else
        '"内部的なエラーが発生しているため<br>データベースサーバーに接続できません。<br>大変申し訳ありませんが、しばらく時間をあけて頂くか<br>ヘルプデスク（0120-453-016）までご連絡ください。"
        xMessage = MSG_ERR057
    End Select
    
    afGetMessage = xMessage
    
End Function

Sub asCreateHtml_Common_Message()
'************************************************************************************
'*  関数名      : Sub asCreateHtml_Common_Message() 
'*  機能概要    : メッセージ表示用のHTMLを生成する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
%>
<div id="idCommonMessageBlock" class="nodisp messageBlock" style="margin-top:20px; margin-bottom:20px;">
    <div class="forMessage" id="spanJyokenMessage" style="width:900px; text-align:center;"></div>
</div>
<%
End Sub

Sub asCreateHtml_KyakusouSelect()
'************************************************************************************
'*  関数名      : Sub asCreateHtml_KyakusouSelect()
'*  機能概要    : 客層セレクトのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xkigyoCnt
    If (aplngFcMode = G_CON_FC_MODE_SEE Or aplngFcMode = G_CON_FC_MODE_SER) And aplngKigyoCD = P_CON_KIGYO_EVERY Then
        xkigyoCnt = 0
    Else
        xkigyoCnt = apKyakusouMstDBResult.RecordCnt
    End If
%>
	<select id="idKyakusouSelector" name="divKyakusou" class="sel_100per" style="width:300px;">
        <% Call csMakeTblList3(apKyakusouMstDBResult.RecordTbl, xkigyoCnt, 0, 1, 0, 0, "全ての客層") %>
	</select>
    <input type="hidden" id="hidKyakusouSelectResult" value="0" />
<%
End Sub

Sub asCreateHtml_ReferLimitDate()
'************************************************************************************
'*  関数名      : Sub asCreateHtml_ReferLimitDate()
'*  機能概要    : 参照期間のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xstrNendo
    Dim xstrGatsudo
    Dim xstrDate
    If apReferLimitNendoGatsudo.LimitText = "" Then
        xstrNendo   = Cstr(CLng(Left(apstrDefDate, 4))-URIAGE_YEARRANGE_PREV)
        xstrGatsudo = Cstr(CLng(Left(apstrDefDate, 4))-URIAGE_YEARRANGE_PREV) & "/01"
    Else
        xstrNendo   = apReferLimitNendoGatsudo.LimitNendo
        xstrGatsudo = apReferLimitNendoGatsudo.LimitGatsudo
    End If
    If apReferLimitDate.LimitText = "" Then
        xstrDate = Cstr(CLng(Left(apstrDefDate, 4))-URIAGE_YEARRANGE_PREV) & "/01/01"
    Else
        xstrDate = apReferLimitDate.LimitDate
    End If
%>
    <span class="forMessage"><%cwStr("年度：" & xstrNendo & "、月度：" & xstrGatsudo & "、日：" & xstrDate & "以降のデータが参照可能です。")%></span>
    <input type="hidden" id="hidReferLimitDateResult" value="0" />
<%
End Sub

Sub asCreateHtml_JikanSelect()
'************************************************************************************
'*  関数名      : Sub asCreateHtml_JikanSelect()
'*  機能概要    : 時間セレクトのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xIdx
    Dim xHHTMLSta
    Dim xHHTMLEnd
    Dim xMHTMLSta
    Dim xMHTMLEnd
    Dim xSelHSta
    Dim xSelHEnd
    Dim xValue

	'時間指定ｾﾚｸﾄﾎﾞｯｸｽ用値の設定
	xHHTMLSta = ""
	xHHTMLEnd = ""
	xMHTMLSta = ""
	xMHTMLEnd = ""
	
	xSelHSta = apstrFromHour
	If xSelHSta > 24 Then
		xSelHSta = xSelHSta - 24
	End If
	
	xSelHEnd = apstrToHour
	If xSelHEnd > 24 Then
		xSelHEnd = xSelHEnd - 24
	End If
	
	For xIdx = 0 To 23
		xValue = xIdx
		If xValue >= 24 Then
			xValue = xValue - 24
		End If 
		
		'開始時間ｾﾚｸﾄﾎﾞｯｸｽ内容
		If right("00" & xSelHSta,2) = right("00" & xIdx,2) Then
			xHHTMLSta = xHHTMLSta & "<option value='" & right("00" & xIdx,2) & "' selected>" & right("00" & xValue,2) & "</option>"
		Else
			xHHTMLSta = xHHTMLSta & "<option value='" & right("00" & xIdx,2) & "'>" & right("00" & xValue,2) & "</option>"
		End If
			
		'終了時間ｾﾚｸﾄﾎﾞｯｸｽ内容
		If right("00" & xSelHEnd,2) = right("00" & xIdx,2) Then
			xHHTMLEnd = xHHTMLEnd & "<option value='" & right("00" & xIdx,2) & "' selected>" & right("00" & xValue,2) & "</option>"
		Else
			xHHTMLEnd = xHHTMLEnd & "<option value='" & right("00" & xIdx,2) & "'>" & right("00" & xValue,2) & "</option>"
		End If
	Next
	
	'HTML(分)
	If CLng(apintBunseki) = 1 Then
	'時分単位
		'開始時間(分)
		If CStr(apstrFromMin) = "30" Then
			xMHTMLSta = "<option value='00'>00</option><option value='30' selected>30</option>"
		Else
			xMHTMLSta = "<option value='00' selected>00</option><option value='30'>30</option>"
		End If
		
		'終了時間(分)
		If CStr(apstrToMin) = "30" Then
			xMHTMLEnd = "<option value='00'>00</option><option value='30' selected>30</option>"
		Else
			xMHTMLEnd = "<option value='00' selected>00</option><option value='30'>30</option>"
		End If
		
	Else
	'時間単位
		xMHTMLSta = "<option value='00' selected>00</option>"
		xMHTMLEnd = "<option value='00' selected>00</option>"
	End If
%>
	<select id="selFromH" name="selFHour" class="selNum2"><%=xHHTMLSta%></select>&nbsp;：
	<select id="selFromM" name="selFMin"  class="selNum2"><%=xMHTMLSta%></select>&nbsp;～&nbsp;
	<select id="selToH"   name="selTHour" class="selNum2"><%=xHHTMLEnd%></select>&nbsp;：
	<select id="selToM"   name="selTMin"  class="selNum2"><%=xMHTMLEnd%></select>
    <input type="hidden" id="hidJikanSelectResult" value="0" />
<%
End Sub

Function afGetKessanDayGatsudoFlg(ByVal vlngKigyoCd, ByRef rlngKessanDay, ByRef rlngGatsudoFlg, ByRef rlngKessanMonth, ByRef rlngNendoFlg)
'************************************************************************************
'*  関数名      : Function afGetKessanDayGatsudoFlg
'*  機能概要    : 決算日と月度ﾌﾗｸﾞを取得
'*  引数        : ByVal vlngKigyoCd    : 企業CD(IN)
'*              : ByRef rlngKessanDay  : 決算日(OUT)
'*              : ByRef rlngGatsudoFlg : 月度ﾌﾗｸﾞ(OUT)
'*              : ByRef rlngKessanMonth: 決算月(OUT)
'*              : ByRef rlngNendoFlg   : 年度ﾌﾗｸﾞ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetKessanDayGatsudoFlg = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [M_企業].[決算日]"
    xSql = xSql & ",[M_企業].[月度ﾌﾗｸﾞ]"
    xSql = xSql & ",[M_企業].[決算月]"
    xSql = xSql & ",[M_企業].[年度ﾌﾗｸﾞ]"
    xSql = xSql & " FROM [M_企業] WITH(NOLOCK)"
    If vlngKigyoCd > 0 Then
        xSql = xSql & " WHERE [企業CD] = ?"
        Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)   '企業CD:Numeric(8, 0)
    Else
        xSql = xSql & " WHERE EXISTS "
        xSql = xSql & "(SELECT * FROM ("
        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, 0, "0", xParameterList)
        xSql = xSql & ") AS WK_店舗"
        xSql = xSql & " WHERE WK_店舗.企業CD = [M_企業].[企業CD]"
        xSql = xSql & ")"
        xSql = xSql & " ORDER BY [M_企業].[企業CD]"
    End If
    
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetKessanDayGatsudoFlg(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rlngKessanDay     = CLng(xDBResult.RecordTbl(0,0))
        rlngGatsudoFlg    = CLng(xDBResult.RecordTbl(1,0))
        rlngKessanMonth   = CLng(xDBResult.RecordTbl(2,0))
        rlngNendoFlg      = CLng(xDBResult.RecordTbl(3,0))
        afGetKessanDayGatsudoFlg = True
    Case SQL_DATA_NONE
        Call csOutputSqlLogError_Param("afGetKessanDayGatsudoFlg(default_vbsfunction.asp):SQL_DATA_NONE", xSql, xParameterList)
    Case Else
        'SQL_NG
    End Select
    Set xParameterList = Nothing
    
End Function

Function afGetKyakusouMst(ByVal vlngKigyoCd)
'************************************************************************************
'*  関数名　　  : Function afGetKyakusouMst() 
'*  機能概要　  : 客層マスタのデータを取得
'*  引数　　　  : vlngKigyoCd：企業CD
'*  戻り値　　  : 成功時:true / 失敗時:false
'*  備考　　　  :
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xIdx

	afGetKyakusouMst = False
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & " RIGHT('00000000' + CONVERT(VARCHAR,M_客層.企業CD),8)+RIGHT('00000000' + CONVERT(VARCHAR,客層CD),8) AS コード"
    xSql = xSql & ",[M_客層].[客層名称]"
    xSql = xSql & " FROM [M_客層] WITH(NOLOCK)"

    '対象店舗絞込
    xSql = xSql & " INNER JOIN (" & cfGetSelectedTenpoSubQuery_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, _
                                        cfIIf(aplngFcMode = G_CON_FC_MODE_NORMAL,aplngLogonKigyoCd,vlngKigyoCd), cfIIf(apstrTenpoSelectorCsv = "","0",apstrTenpoSelectorCsv), xParameterList)
    xSql = xSql & "       ) AS WK_店舗"   
    xSql = xSql & " ON [WK_店舗].[企業CD] = [M_客層].[企業CD]"
    xSql = xSql & " GROUP BY"
    xSql = xSql & " M_客層.企業CD,客層CD,客層名称" 
    xSql = xSql & " ORDER BY"
    xSql = xSql & " M_客層.企業CD,客層CD"

    Set apKyakusouMstDBResult = cfSelectArrayData(xSql, xParameterList, "afGetKyakusouMst(default_vbsfunction.asp)")
    Select Case apKyakusouMstDBResult.Code
    Case SQL_SUCCESS
        afGetKyakusouMst = True
    Case SQL_DATA_NONE
        afGetKyakusouMst = True
    Case Else
        'SQL_NG
        If apKyakusouMstDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing

End Function

Function afGetUriageMst(ByVal vlngKigyoCd)
'************************************************************************************
'*  関数名　　  : Function afGetUriageMst() 
'*  機能概要　  : 売上基本マスタのデータを取得
'*  引数　　　  : vlngKigyoCd：企業CD
'*  戻り値　　  : 成功時:true / 失敗時:false
'*  備考　　　  :
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xTemp
    Dim xIdx

	afGetUriageMst = False
	
	'SVRﾛｸﾞｲﾝ時、開始・終了時間は0時～24時固定、
	'出力時間区分：ｵｰﾀﾞｰ / 分析時間:0(30分単位で表示しない)
	If aplngFcMode = G_CON_FC_MODE_SVR Then
		apstrMinTime   = "00:00"
		apstrMaxTime   = "24:00"
		apstrPrevTime  = 1
		apintBunseki   = 0
		afGetUriageMst = True
		Exit Function
	End If
	
    Set xParameterList = New ParameterList
	If apblnIsTenpo Then
		'店舗ログイン時
		xSql = ""
		xSql = xSql & " SELECT"
        For xIdx = 0 To 47 
            xSql = xSql & " ISNULL(M_売上業態基本.出力順" & xIdx & ", M_売上基本.出力順" & xIdx & ") AS 出力順" & xIdx & ","
        Next
        xSql = xSql & " ISNULL(M_売上業態基本.分析時間単位, M_売上基本.分析時間単位) AS 分析時間単位,"
		xSql = xSql & " ISNULL(M_売上業態基本.出力時間区分, M_売上基本.出力時間区分) AS 出力時間区分"
		xSql = xSql & " FROM M_売上基本 WITH(NOLOCK)"
		xSql = xSql & " INNER JOIN M_店舗 WITH(NOLOCK)"
        xSql = xSql & " ON M_売上基本.企業CD = M_店舗.企業CD"
		xSql = xSql & " LEFT JOIN M_売上業態基本 WITH(NOLOCK)"
		xSql = xSql & " ON M_売上業態基本.企業CD = M_店舗.企業CD"
        xSql = xSql & " AND M_売上業態基本.業態CD = M_店舗.業態CD"
		xSql = xSql & " WHERE M_店舗.企業CD = ?"
		xSql = xSql & " AND  M_店舗.店舗CD = ?"
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD, numeric(8, 0)
        Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0)     '店舗CD, numeric(4, 0) 
	Else
		'本部ログイン時
        xSql = ""
        xSql = xSql & " SELECT"
        For xIdx = 0 To 47 
            xSql = xSql & " M_売上基本.出力順" & xIdx & ","
        Next
        xSql = xSql & " M_売上基本.分析時間単位"
        xSql = xSql & ",M_売上基本.出力時間区分"
        xSql = xSql & ",ISNULL(M_売上業態基本.分析時間単位,0) 分析時間単位"
        xSql = xSql & " FROM M_売上基本"
        xSql = xSql & " LEFT JOIN("
        xSql = xSql & " SELECT"
        xSql = xSql & " M_売上業態基本.企業CD"
        xSql = xSql & ",M_売上業態基本.分析時間単位"
        xSql = xSql & " FROM M_売上業態基本"
        xSql = xSql & " INNER JOIN M_店舗 WITH(NOLOCK)"
        xSql = xSql & " ON M_売上業態基本.企業CD = M_店舗.企業CD" 
        xSql = xSql & " AND M_売上業態基本.業態CD = M_店舗.業態CD"
        xSql = xSql & " INNER JOIN (" & cfGetSelectedTenpoSubQuery_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, _
                                            cfIIf(aplngFcMode = G_CON_FC_MODE_NORMAL,aplngLogonKigyoCd,vlngKigyoCd), cfIIf(apstrTenpoSelectorCsv = "","0",apstrTenpoSelectorCsv), xParameterList)
        xSql = xSql & "       ) AS WK_店舗"   
        xSql = xSql & " ON [WK_店舗].[企業CD] = [M_店舗].[企業CD]" 
        xSql = xSql & " AND [WK_店舗].[店舗CD] = [M_店舗].[店舗CD]"
        xSql = xSql & " GROUP BY"
        xSql = xSql & " M_売上業態基本.企業CD"
        xSql = xSql & ",M_売上業態基本.分析時間単位"
        xSql = xSql & " ) M_売上業態基本"
        xSql = xSql & " ON M_売上基本.企業CD = M_売上業態基本.企業CD"
        xSql = xSql & " WHERE M_売上基本.企業CD = ?"
        Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)   '企業CD, numeric(8, 0)
	End If

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetUriageMst(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        If apblnIsTenpo Then
            '店舗ログイン時
            apintBunseki = CLng(xDBResult.RecordTbl(48,0))
        Else
            '本部ログイン時
            If xDBResult.RecordCnt > 1 Then
                '業態設定に時分単位が存在するので、時分単位で表示
                apintBunseki = 1
            Else
                If CLng(xDBResult.RecordTbl(48,0)) = 1 Or CLng(xDBResult.RecordTbl(50,0)) = 1 Then
                    '企業設定または業態設定に時分単位が存在するので、時分単位で表示
                    apintBunseki = 1
                Else
                    '時間単位で表示
                    apintBunseki = 0
                End If
            End If
        End If
		apstrPrevTime = CLng(xDBResult.RecordTbl(49,0))
		xTemp = 0
		For xIdx = 0 To 47
			If CLng(xDBResult.RecordTbl(xIdx,0))=1 Then
				apstrMinTime = cfZeroFmt(Int(xIdx/2),2) & ":" & cfZeroFmt((xIdx/2-Int(xIdx/2))*60,2) 
			End If
			If CLng(xDBResult.RecordTbl(xIdx,0))>CLng(apstrMaxTime) Then
				apstrMaxTime = xDBResult.RecordTbl(xIdx,0)
				xTemp = xIdx
			End If
		Next
		If apintBunseki = 1 Then
		'時分単位
			xTemp = xTemp + 1
		Else
		'時間単位
			xTemp = xTemp + 2
		End If
		apstrMaxTime = cfZeroFmt(Int(xTemp/2),2) & ":" & cfZeroFmt((xTemp/2-Int(xTemp/2))*60,2)
		If apstrMinTime >= apstrMaxTime Then
			apstrMaxTime = cfZeroFmt(CLng(left(apstrMaxTime,2))+24,2) & right(apstrMaxTime,3)
		End If		
        apstrFromHour  = CStr(left(apstrMinTime,2))
        apstrFromMin   = CStr(right(apstrMinTime,2))
        apstrToHour    = CStr(left(apstrMaxTime,2))
        apstrToMin     = CStr(right(apstrMaxTime,2))
        afGetUriageMst = True
    Case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		'ｼﾞｰﾛｸﾞｲﾝ時、開始・終了時間は0時固定
		If aplngFcMode = G_CON_FC_MODE_SEE Then
			apstrMinTime   = "00:00"
			apstrMaxTime   = "24:00"
			apstrPrevTime  = 1
			apintBunseki   = 1
			afGetUriageMst = True
        Else
            aplngErrorCode = P_CON_RESULT_CODE_URIAGEKIHON_MASTER_NONE
		End If
        Set xParameterList = Nothing
		Exit Function
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing

End Function

Function afDeleteWork_MeisaiSearch()
'************************************************************************************
'*  関数名      : Function afDeleteWork_MeisaiSearch
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteWork_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    If aplngShuturyokuPattern = P_CON_KOUMOKU_BETU Then
        xSql = xSql & " DELETE FROM [SVA_時間別客層売上_項目別]"
    Else
        xSql = xSql & " DELETE FROM [SVA_時間別客層売上]"
    End If
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)

    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteWork_MeisaiSearch(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDeleteWork_MeisaiSearch = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afInsertWork_MeisaiSearch()
'************************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch
'*  機能概要    : 検索結果をワークテーブルに登録(時間帯別・時間別・客層別)
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
    Dim xTblNm		        '検索対象テーブル(MAIN)
    Dim xTblNmSub	        '検索対象テーブル(SUB)
    Dim xFldNm		        '検索対象テーブル検索Key
    
    Call asGetFileName(xTblNm,xTblNmSub,xFldNm,P_CON_DETAILS)
    
    afInsertWork_MeisaiSearch = False

    '検索結果をワークテーブルに登録
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & afInsertWorkKoumoku
    xSql = xSql & afSelectWorkKoumoku(xParameterList)
    xSql = xSql & " FROM"
    xSql = xSql & " ("
    xSql = xSql & " SELECT " 
    xSql = xSql & xTblNm & ".企業CD"
    If apblnIsTenpo Or aplngShuturyokuKbn = P_CON_TENPO Then
        xSql = xSql & ",M_店舗.店舗CD"
        xSql = xSql & ",M_店舗.店舗名称"
    Else
        If aplngShuturyokuKbn = P_CON_CHIKU Then
            xSql = xSql & ",M_店舗.地区CD"
            xSql = xSql & ",ISNULL(M_地区.地区名称,'') 地区名称"
        Else
            xSql = xSql & ",M_店舗.業態CD"
            xSql = xSql & ",ISNULL(M_業態.業態名称,'') 業態名称"
        End If
        If aplngShuturyokuNaiyou = P_CON_MEISAI Then
            xSql = xSql & ",M_店舗.店舗CD"
            xSql = xSql & ",M_店舗.店舗名称"
        End If
    End If
    If aplngShuturyokuPattern = P_CON_JIKANTAI_BETU Then
	    If apstrSelJikantai = P_CON_JIKANTAI_EVERY Then
	        xSql = xSql & ",ISNULL(M_時間帯業態.出力順,M_時間帯.出力順) AS 出力順"
	        xSql = xSql & ",ISNULL(M_時間帯業態.時間帯名称,M_時間帯.時間帯名称)+CASE WHEN M_時間帯業態.企業CD is null OR 業態名称 is null THEN '' ELSE '('+業態名称+')' END +'('+RIGHT('00'+CONVERT(VARCHAR,ISNULL(M_時間帯業態.開始時間,M_時間帯.開始時間)),2)+'：'+RIGHT('00'+CONVERT(VARCHAR,ISNULL(M_時間帯業態.開始分,M_時間帯.開始分)),2)+'～'+RIGHT('00'+CONVERT(VARCHAR,ISNULL(M_時間帯業態.終了時間,M_時間帯.終了時間)),2)+'：'+RIGHT('00'+CONVERT(VARCHAR,ISNULL(M_時間帯業態.終了分,M_時間帯.終了分)),2)+')' AS 時間帯名称"    
	    Else
	        If aplngJikantaiGyotaiCD = P_CON_GYOTAI_EVERY Or aplngJikantaiGyotaiCD = P_CON_DUMMY_GYOTAI Then
	            '企業設定
	            xSql = xSql & ",M_時間帯.出力順"
	            xSql = xSql & ",M_時間帯.時間帯名称+'('+RIGHT('00'+CONVERT(VARCHAR,M_時間帯.開始時間),2)+'：'+RIGHT('00'+CONVERT(VARCHAR,M_時間帯.開始分),2)+'～'+RIGHT('00'+CONVERT(VARCHAR,M_時間帯.終了時間),2)+'：'+RIGHT('00'+CONVERT(VARCHAR,M_時間帯.終了分),2)+')' AS 時間帯名称"
	        Else
	            '業態設定
	            xSql = xSql & ",M_時間帯業態.出力順"
	            xSql = xSql & ",M_時間帯業態.時間帯名称+CASE WHEN 業態名称 is null THEN '' ELSE '('+業態名称+')' END+'('+RIGHT('00'+CONVERT(VARCHAR,M_時間帯業態.開始時間),2)+'：'+RIGHT('00'+CONVERT(VARCHAR,M_時間帯業態.開始分),2)+'～'+RIGHT('00'+CONVERT(VARCHAR,M_時間帯業態.終了時間),2)+'：'+RIGHT('00'+CONVERT(VARCHAR,M_時間帯業態.終了分),2)+')' AS 時間帯名称"
	        End If
	    End If
	ElseIf aplngShuturyokuPattern = P_CON_KYAKUSOU_BETU Then
	    xSql = xSql & "," & xTblNm & ".時間"
	    xSql = xSql & ",CASE WHEN ISNULL(M_売上業態基本.分析時間単位,M_売上基本.分析時間単位) = 1 THEN " & xTblNm & ".分 ELSE 0 END AS 分"
	    xSql = xSql & ",ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間) AS 開始時間"
	End If
    xSql = xSql & "," & xTblNm & ".客層CD"
    xSql = xSql & ",SUM(" & afJudgeShuturyokuJikanKubun("O組数","S組数") & ") AS 組数"
    xSql = xSql & ",SUM(" & afJudgeShuturyokuJikanKubun("O客数","S客数") & ") AS 客数"
    xSql = xSql & ",SUM(" & afJudgeShuturyokuJikanKubun("O金額","S金額") & ") AS 金額"
    If aplngShiteiTani = P_CON_DAY And aplngShiteiHani = P_CON_TANJITU Then
        xSql = xSql & ",A_日別売上F.天候"
        xSql = xSql & ",A_日別売上F.曜日区分"
    End If
    xSql = xSql & " FROM "
    xSql = xSql & afGetJissekiDataSubQuery(xTblNm)
	'A_日別売上Fは、天候取得の場合のみJOINする
	If aplngShiteiTani = P_CON_DAY And aplngShiteiHani = P_CON_TANJITU Then
		xSql = xSql & " LEFT JOIN "
		xSql = xSql & afGetJissekiDataSubQuery("A_日別売上F")
		xSql = xSql & " ON " & xTblNm & ".企業CD = A_日別売上F.企業CD " 
		xSql = xSql & " AND " & xTblNm & ".店舗CD = A_日別売上F.店舗CD " 
		xSql = xSql & " AND " & xTblNm & ".売上日 = A_日別売上F.売上日"
	End If
    xSql = xSql & " INNER JOIN M_店舗 WITH(NOLOCK)"
    xSql = xSql & " ON M_店舗.企業CD = " & xTblNm & ".企業CD"
    xSql = xSql & " AND M_店舗.店舗CD = " & xTblNm & ".店舗CD"
    If aplngShuturyokuPattern = P_CON_JIKANTAI_BETU Then
	    If Not apblnIsTenpo Then
	        xSql = xSql & afJoinTaishouTenpo(xParameterList)
	        If aplngShuturyokuKbn = P_CON_CHIKU Then
	            xSql = xSql & afJoinChikuMst(xParameterList)
	        End If
	    End If
		'※タイトルで業態名称を表示するために必要
        xSql = xSql & afJoinGyotaiMst(xParameterList)
        xSql = xSql & afRefineJikantai(xTblNm,xParameterList)
	Else
	    If Not apblnIsTenpo Then
	        xSql = xSql & afJoinTaishouTenpo(xParameterList)
	        If aplngShuturyokuKbn = P_CON_CHIKU Then
	            xSql = xSql & afJoinChikuMst(xParameterList)
	        ElseIf aplngShuturyokuKbn = P_CON_GYOTAI Then
	            xSql = xSql & afJoinGyotaiMst(xParameterList)
	        End If
	    End If
	End If
	xSql = xSql & afJoinUriageMst 
    xSql = xSql & afRefineTaishokikanAndTenpoLogin(xTblNm,xFldNm,xParameterList)
    xSql = xSql & afRefineKaishiShuuryou(xTblNm)
    If aplngShuturyokuPattern = P_CON_JIKAN_BETU Then
        xSql = xSql & afRefineJikan(xParameterList)
	ElseIf aplngShuturyokuPattern = P_CON_KYAKUSOU_BETU Then
	    If aplngSelKyakusou <> P_CON_KYAKUSOU_EVERY Then
	        xSql = xSql & " AND " & xTblNm & ".企業CD = ?"
	        xSql = xSql & " AND " & xTblNm & ".客層CD = ?"
	        Call xParameterList.AddNumeric(CLng(Left(aplngSelKyakusou,8)), 8, 0)      '企業CD, numeric(8, 0)
	        Call xParameterList.AddNumeric(CLng(Right(aplngSelKyakusou,8)), 8, 0)     '客層CD, numeric(8, 0)
	    End If
    End If
    xSql = xSql & " GROUP BY "
    xSql = xSql & xTblNm & ".企業CD"
    If apblnIsTenpo Or aplngShuturyokuKbn = P_CON_TENPO Then
        xSql = xSql & ",M_店舗.店舗CD"
        xSql = xSql & ",M_店舗.店舗名称"
    Else
        If aplngShuturyokuKbn = P_CON_CHIKU Then
            xSql = xSql & ",M_店舗.地区CD"
            xSql = xSql & ",ISNULL(M_地区.地区名称,'')"
        Else
            xSql = xSql & ",M_店舗.業態CD"
            xSql = xSql & ",ISNULL(M_業態.業態名称,'')"
        End If
        If aplngShuturyokuNaiyou = P_CON_MEISAI Then
            xSql = xSql & ",M_店舗.店舗CD"
            xSql = xSql & ",M_店舗.店舗名称"
        End If
    End If
    xSql = xSql & "," & xTblNm & ".客層CD"
    If aplngShuturyokuPattern = P_CON_JIKANTAI_BETU Then
	    If apstrSelJikantai = P_CON_JIKANTAI_EVERY Then
	        xSql = xSql & ",ISNULL(M_時間帯業態.出力順,M_時間帯.出力順)"
	        xSql = xSql & ",ISNULL(M_時間帯業態.時間帯名称,M_時間帯.時間帯名称)+CASE WHEN M_時間帯業態.企業CD is null OR 業態名称 is null THEN '' ELSE '('+業態名称+')' END +'('+RIGHT('00'+CONVERT(VARCHAR,ISNULL(M_時間帯業態.開始時間,M_時間帯.開始時間)),2)+'：'+RIGHT('00'+CONVERT(VARCHAR,ISNULL(M_時間帯業態.開始分,M_時間帯.開始分)),2)+'～'+RIGHT('00'+CONVERT(VARCHAR,ISNULL(M_時間帯業態.終了時間,M_時間帯.終了時間)),2)+'：'+RIGHT('00'+CONVERT(VARCHAR,ISNULL(M_時間帯業態.終了分,M_時間帯.終了分)),2)+')'"    
	    Else
	        If aplngJikantaiGyotaiCD = P_CON_GYOTAI_EVERY Or aplngJikantaiGyotaiCD = P_CON_DUMMY_GYOTAI Then
	            '企業設定
	            xSql = xSql & ",M_時間帯.出力順"
	            xSql = xSql & ",M_時間帯.時間帯名称+'('+RIGHT('00'+CONVERT(VARCHAR,M_時間帯.開始時間),2)+'：'+RIGHT('00'+CONVERT(VARCHAR,M_時間帯.開始分),2)+'～'+RIGHT('00'+CONVERT(VARCHAR,M_時間帯.終了時間),2)+'：'+RIGHT('00'+CONVERT(VARCHAR,M_時間帯.終了分),2)+')'"
	        Else
	            '業態設定
	            xSql = xSql & ",M_時間帯業態.出力順"
	            xSql = xSql & ",M_時間帯業態.時間帯名称+CASE WHEN 業態名称 is null THEN '' ELSE '('+業態名称+')' END+'('+RIGHT('00'+CONVERT(VARCHAR,M_時間帯業態.開始時間),2)+'：'+RIGHT('00'+CONVERT(VARCHAR,M_時間帯業態.開始分),2)+'～'+RIGHT('00'+CONVERT(VARCHAR,M_時間帯業態.終了時間),2)+'：'+RIGHT('00'+CONVERT(VARCHAR,M_時間帯業態.終了分),2)+')'"
	        End If
	    End If
	ElseIf aplngShuturyokuPattern = P_CON_KYAKUSOU_BETU Then
	    xSql = xSql & "," & xTblNm & ".時間"
	    xSql = xSql & ",CASE WHEN ISNULL(M_売上業態基本.分析時間単位,M_売上基本.分析時間単位) = 1 THEN " & xTblNm & ".分 ELSE 0 END"
	    xSql = xSql & ",ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間)"
	End If
    If aplngShiteiTani = P_CON_DAY And aplngShiteiHani = P_CON_TANJITU Then
        xSql = xSql & ",A_日別売上F.天候"
        xSql = xSql & ",A_日別売上F.曜日区分"
    End If
    xSql = xSql & " ) WK"
    xSql = xSql & afJoinGoukeiForKouseihi(xTblNmSub,xFldNm,xParameterList,P_CON_DETAILS)
    xSql = xSql & afJoinKyakusouMst

    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MeisaiSearch(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWork_MeisaiSearch = True
    Case SQL_DATA_NONE
        afInsertWork_MeisaiSearch = True
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afInsertWork_MeisaiSearch_Goukei()
'************************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch_Goukei
'*  機能概要    : 検索結果の合計をワークテーブルに登録(時間帯別・時間別・客層別)
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
    Dim xTblNm		        '検索対象テーブル(MAIN)
    Dim xTblNmSub	        '検索対象テーブル(SUB)
    Dim xFldNm		        '検索対象テーブル検索Key

    afInsertWork_MeisaiSearch_Goukei = False
	
    Call asGetFileName(xTblNm,xTblNmSub,xFldNm,P_CON_TOTAL)

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & afInsertWorkKoumoku
    xSql = xSql & afSelectWorkKoumoku_Goukei(xParameterList)
    xSql = xSql & " FROM ("
    xSql = xSql & " SELECT "
    xSql = xSql & xTblNm & ".企業CD"'4
    xSql = xSql & "," & xTblNm & ".企業CDL"'5
    xSql = xSql & ",対象日"'8
    xSql = xSql & ",天候"'9
    xSql = xSql & ",上位CD"'10
    xSql = xSql & ",上位名称"'11
    xSql = xSql & "," & xTblNm & ".店舗CD"'12
    xSql = xSql & "," & xTblNm & ".店舗名称"'13
    xSql = xSql & ",タイトル"'14
    Select Case aplngShuturyokuPattern
    Case P_CON_JIKANTAI_BETU
        xSql = xSql & ",LEFT(出力パターン_キー項目, 2)+'999999999' AS 出力パターン_キー項目"'15
    Case P_CON_JIKAN_BETU
        xSql = xSql & ",'999999999' AS 出力パターン_キー項目"'15
    Case P_CON_KYAKUSOU_BETU
        xSql = xSql & ",LEFT(出力パターン_キー項目, 8)+'999' AS 出力パターン_キー項目"'15
    End Select    
    Select Case aplngShuturyokuPattern
    Case P_CON_JIKANTAI_BETU,P_CON_JIKAN_BETU
        xSql = xSql & ",'           時　間　帯　合　計' AS 出力パターン_明細名称"'16
    Case P_CON_KYAKUSOU_BETU
        xSql = xSql & ",'             客　層　合　計' AS 出力パターン_明細名称"'16
    End Select
    xSql = xSql & ",SUM(組数) AS 組数"'17
    xSql = xSql & ",SUM(客数) AS 客数"'19
    xSql = xSql & ",CASE WHEN SUM(客数) = 0 THEN 0 ELSE ROUND(SUM(金額)/SUM(客数),0) END AS 客単価"'21
    xSql = xSql & ",SUM(金額) AS 金額"'22
    If aplngShuturyokuPattern = P_CON_KYAKUSOU_BETU Then
        xSql = xSql & ",LEFT(出力パターン_キー項目, 8) 客層CD"
    End If
    xSql = xSql & " FROM " & xTblNm & " WITH(NOLOCK)"
    xSql = xSql & " WHERE SESSIONID = ?"
    xSql = xSql & " AND 作成日時 = ?"
    xSql = xSql & " AND サーバー名 = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & " GROUP BY"
    xSql = xSql & " " & xTblNm & ".企業CD"
    xSql = xSql & ",上位CD"
    xSql = xSql & ",上位名称"
    xSql = xSql & "," & xTblNm & ".店舗CD"
    xSql = xSql & "," & xTblNm & ".店舗名称"
    Select Case aplngShuturyokuPattern
    Case P_CON_JIKANTAI_BETU
        xSql = xSql & ",LEFT(出力パターン_キー項目, 2)"
    Case P_CON_KYAKUSOU_BETU
        xSql = xSql & ",LEFT(出力パターン_キー項目, 8)"
    End Select
    xSql = xSql & ",タイトル"
    xSql = xSql & ",対象日"
    xSql = xSql & ",天候"
    xSql = xSql & "," & xTblNm & ".企業CDL"
    xSql = xSql & " ) WK"
    xSql = xSql & afJoinGoukeiForKouseihi(xTblNmSub,xFldNm,xParameterList,P_CON_TOTAL)

    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MeisaiSearch_Goukei(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWork_MeisaiSearch_Goukei = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afInsertWork_MeisaiSearch_Sougoukei()
'************************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch_Sougoukei
'*  機能概要    : 検索結果の総合計をワークテーブルに登録(時間帯別・時間別・客層別)
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
    Dim xTblNm		        '検索対象テーブル(MAIN)
    Dim xTblNmSub	        '検索対象テーブル(SUB)
    Dim xFldNm		        '検索対象テーブル検索Key

    Call asGetFileName(xTblNm,xTblNmSub,xFldNm,P_CON_GRAND_TOTAL)
        
    afInsertWork_MeisaiSearch_Sougoukei = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & afInsertWorkKoumoku
    xSql = xSql & afSelectWorkKoumoku_Goukei(xParameterList)
    xSql = xSql & " FROM("
    xSql = xSql & " SELECT"
    xSql = xSql & " 99999999 AS 企業CD"'4
    xSql = xSql & ",企業CDL"'5
    xSql = xSql & ",対象日"'8
    xSql = xSql & ",'' AS 天候"'9
    xSql = xSql & ",0 AS 上位CD"'10
    xSql = xSql & ",'' AS 上位名称"'11
    xSql = xSql & ",99999 AS 店舗CD"'12
    xSql = xSql & ",'★総合計★' AS 店舗名称"'13
    xSql = xSql & ",MAX(タイトル) タイトル"'14  ※同一客層CDで客層名称が異なるデータを考慮
    xSql = xSql & ",出力パターン_キー項目"'15
    xSql = xSql & ",出力パターン_明細名称"'16
    xSql = xSql & ",SUM(" & xTblNm & ".組数) AS 組数"'17
    xSql = xSql & ",SUM(" & xTblNm & ".客数) AS 客数"'19
    xSql = xSql & ",CASE WHEN SUM(" & xTblNm & ".客数) = 0 THEN 0 ELSE ROUND(SUM(" & xTblNm & ".金額)/SUM(" & xTblNm & ".客数),0) END AS 客単価"'21
    xSql = xSql & ",SUM(" & xTblNm & ".金額) AS 金額"'22
    xSql = xSql & " FROM " & xTblNm & " WITH(NOLOCK)"
    xSql = xSql & " WHERE SESSIONID = ?"
    xSql = xSql & " AND 作成日時 = ?"
    xSql = xSql & " AND サーバー名 = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & " GROUP BY"
    xSql = xSql & " 出力パターン_キー項目"
    xSql = xSql & ",出力パターン_明細名称"
    xSql = xSql & ",対象日"
    xSql = xSql & ",企業CDL"
    xSql = xSql & " ) WK"
    '構成比のために合計を取得
    xSql = xSql & " LEFT JOIN" 
    xSql = xSql & " ("
    xSql = xSql & " SELECT"
    xSql = xSql & " ? AS 企業CD"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD, numeric(8, 0)
    If aplngShuturyokuPattern = P_CON_KYAKUSOU_BETU Then
        xSql = xSql & ",客層CD"
        xSql = xSql & ",SUM(組数) AS 合計組数"
        xSql = xSql & ",SUM(客数) AS 合計客数"
        xSql = xSql & ",SUM(金額) AS 合計金額"
    Else
        xSql = xSql & ",SUM(" & afJudgeShuturyokuJikanKubun("O組数","S組数") & ") AS 合計組数"
        xSql = xSql & ",SUM(" & afJudgeShuturyokuJikanKubun("O客数","S客数") & ") AS 合計客数"
        xSql = xSql & ",SUM(" & afJudgeShuturyokuJikanKubun("O金額","S金額") & ") AS 合計金額"
    End If
    If aplngShuturyokuPattern = P_CON_JIKANTAI_BETU Then
	    If apstrSelJikantai = P_CON_JIKANTAI_EVERY Then 
            xSql = xSql & ",ISNULL(M_時間帯業態.出力順,M_時間帯.出力順) 出力順"
	    Else
	        If aplngJikantaiGyotaiCD = P_CON_GYOTAI_EVERY Or aplngJikantaiGyotaiCD = P_CON_DUMMY_GYOTAI Then
                xSql = xSql & ",M_時間帯.出力順"'企業設定
	        Else
	            xSql = xSql & ",M_時間帯業態.出力順"'業態設定
	        End If
	    End If
    End If
    xSql = xSql & " FROM "
    xSql = xSql & afGetJissekiDataSubQuery(xTblNmSub)
    xSql = xSql & " INNER JOIN M_店舗 WITH(NOLOCK)"
    xSql = xSql & " ON M_店舗.企業CD = " & xTblNmSub & ".企業CD"
    xSql = xSql & " AND M_店舗.店舗CD = " & xTblNmSub & ".店舗CD"
    xSql = xSql & afJoinTaishouTenpo(xParameterList)
    If aplngShuturyokuPattern <> P_CON_KYAKUSOU_BETU Then
        xSql = xSql & afJoinUriageMst
    End If
    If aplngShuturyokuPattern = P_CON_JIKANTAI_BETU Then
        xSql = xSql & afRefineJikantai(xTblNmSub,xParameterList)
    End If
    xSql = xSql & afRefineTaishokikanAndTenpoLogin(xTblNmSub,xFldNm,xParameterList)
    If aplngShuturyokuPattern = P_CON_JIKAN_BETU Then
        xSql = xSql & afRefineJikan(xParameterList)
    End If
    If aplngShuturyokuPattern = P_CON_KYAKUSOU_BETU Then
        xSql = xSql & " GROUP BY 客層CD"
    Else
        xSql = xSql & afRefineKaishiShuuryou(xTblNmSub)
        If aplngShuturyokuPattern = P_CON_JIKANTAI_BETU Then
	        If apstrSelJikantai = P_CON_JIKANTAI_EVERY Then 
                xSql = xSql & " GROUP BY ISNULL(M_時間帯業態.出力順,M_時間帯.出力順)"
	        Else
	            If aplngJikantaiGyotaiCD = P_CON_GYOTAI_EVERY Or aplngJikantaiGyotaiCD = P_CON_DUMMY_GYOTAI Then
                    xSql = xSql & " GROUP BY M_時間帯.出力順"'企業設定
	            Else
	                xSql = xSql & " GROUP BY M_時間帯業態.出力順"'業態設定
	            End If
	        End If
        End If
    End If
    xSql = xSql & " ) SUB" 
    xSql = xSql & " ON WK.企業CDL = SUB.企業CD"
    If aplngShuturyokuPattern = P_CON_KYAKUSOU_BETU Then
        xSql = xSql & " AND CONVERT(int,LEFT(出力パターン_キー項目, 8)) = SUB.客層CD"
    End If
    If aplngShuturyokuPattern = P_CON_JIKANTAI_BETU Then        
        xSql = xSql & " AND CONVERT(int,LEFT(出力パターン_キー項目,2)) = SUB.出力順"
    End If

    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MeisaiSearch_Sougoukei(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWork_MeisaiSearch_Sougoukei = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afInsertWork_MeisaiSearch_Koumokubetu()
'************************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch_Koumokubetu
'*  機能概要    : 検索結果をワークテーブルに登録(カテゴリ別)
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
    Dim xIdx2
    Dim xShuturyokuTaniKyakusuu
    Dim xShuturyokuTaniKingaku
    Dim xSql_UriagekihonKaishiJikan
    Dim xTempSql
    Dim xTblNm		        '検索対象テーブル(MAIN)
    Dim xTblNmSub	        '検索対象テーブル(SUB)
    Dim xFldNm		        '検索対象テーブル検索Key
    Dim xCnt
    If aplngSelKoumoku = P_CON_KOUMOKU_EVERY Then
        xCnt = 2
    Else
        xCnt = 0
    End If

    '[M_売上(業態)基本].[開始時間]
    xSql_UriagekihonKaishiJikan = "CONVERT(int,LEFT(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),2))" 

    Select Case aplngShuturyokuTaniKyakusuu
    Case P_CON_KYAKUSUU_TANI_1
        xShuturyokuTaniKyakusuu = "(1/1単位)"
    Case P_CON_KYAKUSUU_TANI_1000
        xShuturyokuTaniKyakusuu = "(1/1000単位)"
    End Select

    Select Case aplngShuturyokuTaniKingaku
    Case P_CON_KINGAKU_TANI_1
        xShuturyokuTaniKingaku = "(一円単位)"
    Case P_CON_KINGAKU_TANI_1000
        xShuturyokuTaniKingaku = "(千円単位)"
    Case P_CON_KINGAKU_TANI_100
        xShuturyokuTaniKingaku = "(百万円単位)"
    End Select

    Call asGetFileName(xTblNm,xTblNmSub,xFldNm,P_CON_DETAILS)

    afInsertWork_MeisaiSearch_Koumokubetu = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & afInsertWorkKoumoku_Koumokubetu
    xSql = xSql & afSelectWorkKoumoku(xParameterList)
    xSql = xSql & ",WK.項目CD"'13
    xSql = xSql & ",WK.タイトル"'14
    xSql = xSql & ",WK.客層CD"'15
    xSql = xSql & ",ISNULL(M_客層.客層名称,'')"'16
    xSql = xSql & ",WK.開始時間"'17
    For xIdx = 0 To 24
        xSql = xSql & ",時間_" & xIdx & "_項目"
        xSql = xSql & ",CASE"
        xSql = xSql & " WHEN 項目CD = 1 THEN " & afCalculateKouseihi("合計組数","時間_" & xIdx & "_項目")
        xSql = xSql & " WHEN 項目CD = 2 THEN " & afCalculateKouseihi("合計客数","時間_" & xIdx & "_項目")
        xSql = xSql & " WHEN 項目CD = 3 THEN " & afCalculateKouseihi("合計金額","時間_" & xIdx & "_項目")
        xSql = xSql & " END AS 時間_" & xIdx & "_構成比"
    Next
    xSql = xSql & " FROM"    
    xSql = xSql & " ("
	For xIdx2 = 0 To xCnt
        If xIdx2 <> 0 Then
            xSql = xSql & " UNION ALL"
        End If
	    xSql = xSql & " SELECT "
	    xSql = xSql & xTblNm & ".企業CD"
	    If apblnIsTenpo Or aplngShuturyokuKbn = P_CON_TENPO Then
	        xSql = xSql & ",M_店舗.店舗CD"
	        xSql = xSql & ",M_店舗.店舗名称"
	    Else
	        If aplngShuturyokuKbn = P_CON_CHIKU Then
	            xSql = xSql & ",M_店舗.地区CD"
	            xSql = xSql & ",ISNULL(M_地区.地区名称,'') 地区名称"
	        Else
	            xSql = xSql & ",M_店舗.業態CD"
	            xSql = xSql & ",ISNULL(M_業態.業態名称,'') 業態名称"
	        End If
	        If aplngShuturyokuNaiyou = P_CON_MEISAI Then
	            xSql = xSql & ",M_店舗.店舗CD"
	            xSql = xSql & ",M_店舗.店舗名称"
	        End If
	    End If
	    xSql = xSql & ",客層CD"
	    xSql = xSql & "," & xSql_UriagekihonKaishiJikan & " AS 開始時間"
        If aplngSelKoumoku = P_CON_KOUMOKU_EVERY Then
	        If xIdx2 = 0 Then
		        xSql = xSql & ",1 AS 項目CD"
		        xSql = xSql & ",'組数'+? AS タイトル"
		        Call xParameterList.AddVarchar(xShuturyokuTaniKyakusuu, 20)    '組数・客数出力単位, varchar(20)
		        For xIdx = 0 To 23
		            xTempSql = "CASE WHEN " & xSql_UriagekihonKaishiJikan & "+" & xIdx & " >=24 THEN " & xSql_UriagekihonKaishiJikan & "+" & xIdx & "-24 ELSE " & xSql_UriagekihonKaishiJikan & "+" & xIdx & " END"
		            xSql = xSql & ",SUM(CASE WHEN 時間 = " & xTempSql & " THEN " & afJudgeShuturyokuJikanKubun("O組数","S組数") & " ELSE 0 END) AS 時間_" & xIdx & "_項目"
		        Next
		        xSql = xSql & ",SUM(" & afJudgeShuturyokuJikanKubun("O組数","S組数") & ") AS 時間_24_項目"
	        ElseIf xIdx2 = 1 Then
		        xSql = xSql & ",2 AS 項目CD"
		        xSql = xSql & ",'客数'+? AS タイトル"
		        Call xParameterList.AddVarchar(xShuturyokuTaniKyakusuu, 20)    '組数・客数出力単位, varchar(20)
		        For xIdx = 0 To 23
		            xTempSql = "CASE WHEN " & xSql_UriagekihonKaishiJikan & "+" & xIdx & " >=24 THEN " & xSql_UriagekihonKaishiJikan & "+" & xIdx & "-24 ELSE " & xSql_UriagekihonKaishiJikan & "+" & xIdx & " END"
		            xSql = xSql & ",SUM(CASE WHEN 時間 = " & xTempSql & " THEN " & afJudgeShuturyokuJikanKubun("O客数","S客数") & " ELSE 0 END) AS 時間_" & xIdx & "_項目"
		        Next
		        xSql = xSql & ",SUM(" & afJudgeShuturyokuJikanKubun("O客数","S客数") & ") AS 時間_24_項目"
	        Else
		        xSql = xSql & ",3 AS 項目CD"
		        xSql = xSql & ",'金額'+? AS タイトル"
		        Call xParameterList.AddVarchar(xShuturyokuTaniKingaku, 20)     '金額出力単位, varchar(20)
		        For xIdx = 0 To 23
		            xTempSql = "CASE WHEN " & xSql_UriagekihonKaishiJikan & "+" & xIdx & " >=24 THEN " & xSql_UriagekihonKaishiJikan & "+" & xIdx & "-24 ELSE " & xSql_UriagekihonKaishiJikan & "+" & xIdx & " END"
		            xSql = xSql & ",SUM(CASE WHEN 時間 = " & xTempSql & " THEN " & afJudgeShuturyokuJikanKubun("O金額","S金額") & " ELSE 0 END) AS 時間_" & xIdx & "_項目"
		        Next
		        xSql = xSql & ",SUM(" & afJudgeShuturyokuJikanKubun("O金額","S金額") & ") AS 時間_24_項目"
	        End If
        Else
            Select Case aplngSelKoumoku
            Case P_CON_KOUMOKU_KUMISUU
                xSql = xSql & ",1 AS 項目CD"
                xSql = xSql & ",'組数'+? AS タイトル"
                Call xParameterList.AddVarchar(xShuturyokuTaniKyakusuu, 20)    '組数・客数出力単位, varchar(20)
            Case P_CON_KOUMOKU_KYAKUSUU
                xSql = xSql & ",2 AS 項目CD"
                xSql = xSql & ",'客数'+? AS タイトル"
                Call xParameterList.AddVarchar(xShuturyokuTaniKyakusuu, 20)    '組数・客数出力単位, varchar(20)
            Case P_CON_KOUMOKU_KINGAKU
                xSql = xSql & ",3 AS 項目CD"
                xSql = xSql & ",'金額'+? AS タイトル"
                Call xParameterList.AddVarchar(xShuturyokuTaniKingaku, 20)     '金額出力単位, varchar(20)
            End Select
            For xIdx = 0 To 23
                xTempSql = "CASE WHEN " & xSql_UriagekihonKaishiJikan & "+" & xIdx & " >=24 THEN " & xSql_UriagekihonKaishiJikan & "+" & xIdx & "-24 ELSE " & xSql_UriagekihonKaishiJikan & "+" & xIdx & " END"
                Select Case aplngSelKoumoku
                Case P_CON_KOUMOKU_KUMISUU
                    xSql = xSql & ",SUM(CASE WHEN 時間 = " & xTempSql & " THEN " & afJudgeShuturyokuJikanKubun("O組数","S組数") & " ELSE 0 END) AS 時間_" & xIdx & "_項目"
                Case P_CON_KOUMOKU_KYAKUSUU
                    xSql = xSql & ",SUM(CASE WHEN 時間 = " & xTempSql & " THEN " & afJudgeShuturyokuJikanKubun("O客数","S客数") & " ELSE 0 END) AS 時間_" & xIdx & "_項目"
                Case P_CON_KOUMOKU_KINGAKU
                    xSql = xSql & ",SUM(CASE WHEN 時間 = " & xTempSql & " THEN " & afJudgeShuturyokuJikanKubun("O金額","S金額") & " ELSE 0 END) AS 時間_" & xIdx & "_項目"
                End Select
            Next
            Select Case aplngSelKoumoku
            Case P_CON_KOUMOKU_KUMISUU
                xSql = xSql & ",SUM(" & afJudgeShuturyokuJikanKubun("O組数","S組数") & ") AS 時間_24_項目"
            Case P_CON_KOUMOKU_KYAKUSUU
                xSql = xSql & ",SUM(" & afJudgeShuturyokuJikanKubun("O客数","S客数") & ") AS 時間_24_項目"
            Case P_CON_KOUMOKU_KINGAKU
                xSql = xSql & ",SUM(" & afJudgeShuturyokuJikanKubun("O金額","S金額") & ") AS 時間_24_項目"
            End Select
        End If
	    xSql = xSql & " FROM "
	    xSql = xSql & afGetJissekiDataSubQuery(xTblNm)
	    xSql = xSql & " INNER JOIN M_店舗 WITH(NOLOCK)"        
	    xSql = xSql & " ON M_店舗.企業CD = " & xTblNm & ".企業CD"
	    xSql = xSql & " AND M_店舗.店舗CD = " & xTblNm & ".店舗CD"
	    If Not apblnIsTenpo Then
	        xSql = xSql & afJoinTaishouTenpo(xParameterList)
	        If aplngShuturyokuKbn = P_CON_CHIKU Then
	            xSql = xSql & afJoinChikuMst(xParameterList)
	        ElseIf aplngShuturyokuKbn = P_CON_GYOTAI Then
	            xSql = xSql & afJoinGyotaiMst(xParameterList)
	        End If
	    End If
	    xSql = xSql & afJoinUriageMst
        xSql = xSql & afRefineTaishokikanAndTenpoLogin(xTblNm,xFldNm,xParameterList)
        xSql = xSql & afRefineKaishiShuuryou(xTblNm)
	    xSql = xSql & " GROUP BY "
	    xSql = xSql & xTblNm & ".企業CD"
	    If apblnIsTenpo Or aplngShuturyokuKbn = P_CON_TENPO Then
	        xSql = xSql & ",M_店舗.店舗CD"
	        xSql = xSql & ",M_店舗.店舗名称"
	    Else
	        If aplngShuturyokuKbn = P_CON_CHIKU Then
	            xSql = xSql & ",M_店舗.地区CD"
	            xSql = xSql & ",ISNULL(M_地区.地区名称,'')"
	        Else
	            xSql = xSql & ",M_店舗.業態CD"
	            xSql = xSql & ",ISNULL(M_業態.業態名称,'')"
	        End If
	        If aplngShuturyokuNaiyou = P_CON_MEISAI Then
	            xSql = xSql & ",M_店舗.店舗CD"
	            xSql = xSql & ",M_店舗.店舗名称"
	        End If
	    End If
	    xSql = xSql & ",客層CD"
	    xSql = xSql & "," & xSql_UriagekihonKaishiJikan
	Next
    xSql = xSql & " ) WK"
    xSql = xSql & afJoinGoukeiForKouseihi_Koumokubetu(xTblNmSub,xFldNm,xParameterList,P_CON_DETAILS)
    xSql = xSql & afJoinKyakusouMst
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MeisaiSearch_Koumokubetu(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWork_MeisaiSearch_Koumokubetu = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afInsertWork_MeisaiSearch_Koumokubetu_Goukei()
'************************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch_Koumokubetu_Goukei
'*  機能概要    : 検索結果の合計をワークテーブルに登録(カテゴリ別)
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
    Dim xTblNm		        '検索対象テーブル(MAIN)
    Dim xTblNmSub	        '検索対象テーブル(SUB)
    Dim xFldNm		        '検索対象テーブル検索Key
    
    Call asGetFileName(xTblNm,xTblNmSub,xFldNm,P_CON_TOTAL)

    afInsertWork_MeisaiSearch_Koumokubetu_Goukei = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & afInsertWorkKoumoku_Koumokubetu
    xSql = xSql & afSelectWorkKoumoku_Koumokubetu(P_CON_TOTAL)
    xSql = xSql & " FROM("
    xSql = xSql & " SELECT"
    xSql = xSql & " ? AS SESSIONID"
    xSql = xSql & ",? AS 作成日時"
    xSql = xSql & ",? AS サーバー名"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & ",企業CD"
    xSql = xSql & ",企業CDL"
    xSql = xSql & ",'' AS 企業名称L"
    xSql = xSql & ",'' AS 企業名称R"
    xSql = xSql & ",対象日"
    xSql = xSql & ",天候"
    xSql = xSql & ",上位CD"'6
    xSql = xSql & ",上位名称"'◇
    xSql = xSql & ",店舗CD"'7
    xSql = xSql & ",店舗名称"'8
    xSql = xSql & ",CASE WHEN 項目CD = 1 THEN 19 WHEN 項目CD = 2 THEN 29 WHEN 項目CD = 3 THEN 39 END AS 項目CD"    
    xSql = xSql & ",タイトル"
    xSql = xSql & ",99999999 AS 客層CD"
    xSql = xSql & ",'' AS 客層名称"
    xSql = xSql & ",開始時間"
    For xIdx = 0 To 24
        xSql = xSql & ",SUM(時間_" & xIdx & "_項目) AS 時間_" & xIdx & "_項目"
    Next
    xSql = xSql & " FROM " & xTblNm & " WITH(NOLOCK)"
    xSql = xSql & " WHERE SESSIONID = ?"
    xSql = xSql & " AND 作成日時 = ?"
    xSql = xSql & " AND サーバー名 = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & " GROUP BY"
    xSql = xSql & " 企業CD"
    xSql = xSql & ",上位CD"
    xSql = xSql & ",上位名称"
    xSql = xSql & ",店舗CD"
    xSql = xSql & ",店舗名称"
    xSql = xSql & ",項目CD"
    xSql = xSql & ",タイトル"
    xSql = xSql & ",対象日"
    xSql = xSql & ",天候"
    xSql = xSql & ",開始時間"
    xSql = xSql & ",企業CDL"
    xSql = xSql & " ) WK"
    xSql = xSql & afJoinGoukeiForKouseihi_Koumokubetu(xTblNmSub,xFldNm,xParameterList,P_CON_TOTAL)

    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MeisaiSearch_Koumokubetu_Goukei(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWork_MeisaiSearch_Koumokubetu_Goukei = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afInsertWork_MeisaiSearch_Koumokubetu_Sougoukei()
'************************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch_Koumokubetu_Sougoukei
'*  機能概要    : 検索結果の総合計をワークテーブルに登録(カテゴリ別)
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
    Dim xTblNm		        '検索対象テーブル(MAIN)
    Dim xTblNmSub           '検索対象テーブル(SUB)
    Dim xFldNm		        '検索対象テーブル検索Key

    Call asGetFileName(xTblNm,xTblNmSub,xFldNm,P_CON_GRAND_TOTAL)
        
    afInsertWork_MeisaiSearch_Koumokubetu_Sougoukei = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & afInsertWorkKoumoku_Koumokubetu
    xSql = xSql & afSelectWorkKoumoku_Koumokubetu(P_CON_GRAND_TOTAL)
    xSql = xSql & " FROM("
    xSql = xSql & " SELECT"
    xSql = xSql & " ? AS SESSIONID"
    xSql = xSql & ",? AS 作成日時"
    xSql = xSql & ",? AS サーバー名"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & ",99999999 AS 企業CD"
    xSql = xSql & ",企業CDL"
    xSql = xSql & ",'' AS 企業名称L"
    xSql = xSql & ",'' AS 企業名称R"
    xSql = xSql & ",対象日"
    xSql = xSql & ",'' AS 天候"
    xSql = xSql & ",0 AS 上位CD"
    xSql = xSql & ",'' AS 上位名称"
    xSql = xSql & ",99999 AS 店舗CD"
    xSql = xSql & ",'★総合計★' AS 店舗名称"
    xSql = xSql & ",項目CD"    
    xSql = xSql & ",タイトル"
    xSql = xSql & ",客層CD"
    xSql = xSql & ",客層名称"
    xSql = xSql & ",開始時間"
    For xIdx = 0 To 24
        xSql = xSql & ",SUM(時間_" & xIdx & "_項目) AS 時間_" & xIdx & "_項目"
    Next
    xSql = xSql & " FROM " & xTblNm & " WITH(NOLOCK)"
    xSql = xSql & " WHERE SESSIONID = ?"
    xSql = xSql & " AND 作成日時 = ?"
    xSql = xSql & " AND サーバー名 = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & " GROUP BY 項目CD"
    xSql = xSql & ",客層CD"
    xSql = xSql & ",客層名称"
    xSql = xSql & ",開始時間"
    xSql = xSql & ",タイトル"
    xSql = xSql & ",対象日"
    xSql = xSql & ",企業CDL"
    xSql = xSql & " ) WK"
    '構成比のために合計を取得
    xSql = xSql & " LEFT JOIN" 
    xSql = xSql & " ("
    xSql = xSql & " SELECT"
    xSql = xSql & " ? AS 企業CD"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD, numeric(8, 0)
    xSql = xSql & ",SUM(組数) 合計組数"
    xSql = xSql & ",SUM(客数) 合計客数"
    xSql = xSql & ",SUM(純売上) 合計金額"
    xSql = xSql & " FROM "
    xSql = xSql & afGetJissekiDataSubQuery(xTblNmSub)
    xSql = xSql & " INNER JOIN M_店舗 WITH(NOLOCK)"
    xSql = xSql & " ON M_店舗.企業CD = " & xTblNmSub & ".企業CD"
    xSql = xSql & " AND M_店舗.店舗CD = " & xTblNmSub & ".店舗CD"
    xSql = xSql & afJoinTaishouTenpo(xParameterList)
    xSql = xSql & afRefineTaishokikanAndTenpoLogin(xTblNmSub,xFldNm,xParameterList)       
    xSql = xSql & " ) SUB" 
    xSql = xSql & " ON WK.企業CDL = SUB.企業CD" 

    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MeisaiSearch_Koumokubetu_Sougoukei(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWork_MeisaiSearch_Koumokubetu_Sougoukei = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afUpdateWork_MeisaiSearch_Koumokubetu()
'************************************************************************************
'*  関数名      : Function afUpdateWork_MeisaiSearch_Koumokubetu
'*  機能概要    : 出力単位を考慮して更新(カテゴリ別)
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    afUpdateWork_MeisaiSearch_Koumokubetu = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " UPDATE SVA_時間別客層売上_項目別"
    xSql = xSql & " SET"
    For xIdx = 0 To 24
        If xIdx <> 0 Then
            xSql = xSql & ","
        End If
        xSql = xSql & " 時間_" & xIdx & "_項目 = "
        If aplngShuturyokuTaniKyakusuu <> P_CON_KYAKUSUU_TANI_1 And aplngShuturyokuTaniKingaku <> P_CON_KINGAKU_TANI_1 Then
            xSql = xSql & " CASE WHEN LEFT(項目CD,1) = " & P_CON_KOUMOKU_KINGAKU & " THEN"
            Select Case aplngShuturyokuTaniKingaku
            Case P_CON_KINGAKU_TANI_1000
                xSql = xSql & " CEILING(時間_" & xIdx & "_項目/1000)"
            Case P_CON_KINGAKU_TANI_100
                xSql = xSql & " CEILING(時間_" & xIdx & "_項目/1000000)"
            End Select
            xSql = xSql & " ELSE"
            xSql = xSql & " CEILING(時間_" & xIdx & "_項目/1000)"
            xSql = xSql & " END"
        ElseIf aplngShuturyokuTaniKyakusuu <> P_CON_KYAKUSUU_TANI_1 Then
            xSql = xSql & " CEILING(時間_" & xIdx & "_項目/1000)"
        Else
            Select Case aplngShuturyokuTaniKingaku
            Case P_CON_KINGAKU_TANI_1000
                xSql = xSql & " CEILING(時間_" & xIdx & "_項目/1000)"
            Case P_CON_KINGAKU_TANI_100
                xSql = xSql & " CEILING(時間_" & xIdx & "_項目/1000000)"
            End Select
        End If
    Next
    xSql = xSql & " WHERE SESSIONID = ?"
    xSql = xSql & " AND 作成日時 = ?"
    xSql = xSql & " AND サーバー名 = ?"
    If aplngShuturyokuTaniKyakusuu = P_CON_KYAKUSUU_TANI_1 Then
        xSql = xSql & " AND LEFT(項目CD,1) = " & P_CON_KOUMOKU_KINGAKU
    ElseIf aplngShuturyokuTaniKingaku = P_CON_KINGAKU_TANI_1 Then
        xSql = xSql & " AND LEFT(項目CD,1) <> " & P_CON_KOUMOKU_KINGAKU
    End If
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)

    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_MeisaiSearch_Koumokubetu(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWork_MeisaiSearch_Koumokubetu = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing

End Function

Function afGetTenpoData()
'************************************************************************************
'*  関数名      : Function afGetTenpoData
'*  機能概要    : 明細の店舗セレクトボックスの内容を取得する
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    afGetTenpoData = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT *"
    xSql = xSql & " FROM"
    xSql = xSql & " ("
    xSql = xSql & " SELECT"
    xSql = xSql & " CASE WHEN 店舗CD = 99999"
    xSql = xSql & " THEN '99999'"
    xSql = xSql & " ELSE RIGHT('00000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('0000' + CONVERT(VARCHAR,店舗CD),4)"
    xSql = xSql & " END AS コード"
    xSql = xSql & ",店舗名称"
    If aplngShuturyokuPattern = P_CON_KOUMOKU_BETU Then
        xSql = xSql & " FROM [SVA_時間別客層売上_項目別] WITH(NOLOCK)"
    Else
        xSql = xSql & " FROM [SVA_時間別客層売上] WITH(NOLOCK)"
    End If
    xSql = xSql & " WHERE SESSIONID = ?"
    xSql = xSql & " AND 作成日時 = ?"
    xSql = xSql & " AND サーバー名 = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    If aplngShuturyokuNaiyou = P_CON_GOUKEI Then
        xSql = xSql & " AND 店舗CD = 99999"
    End If
    If aplngShuturyokuKbn = P_CON_TENPO And aplngShuturyokuNaiyou <> P_CON_MEISAI And Not apblnSougoukeiShuturyoku Then
        xSql = xSql & " UNION ALL SELECT"
        xSql = xSql & " '11111' AS コード"
        xSql = xSql & ",'★総合計★' AS 店舗名称"
    End If
    xSql = xSql & " ) WK"
    xSql = xSql & " GROUP BY"
    xSql = xSql & " コード"
    xSql = xSql & ",店舗名称"
    xSql = xSql & " ORDER BY"
    If aplngShuturyokuKbn = P_CON_TENPO And aplngShuturyokuNaiyou <> P_CON_MEISAI And Not apblnSougoukeiShuturyoku Then
        xSql = xSql & " CASE WHEN コード = '11111' THEN 1 ELSE 0 END"
    Else
        xSql = xSql & " CASE WHEN コード = '99999' THEN 1 ELSE 0 END"
    End If
    xSql = xSql & ",コード"

    Set apSelTenpoDataDBResult = cfSelectArrayData(xSql, xParameterList, "afGetTenpoData(default_vbsfunction.asp)")
    Select Case apSelTenpoDataDBResult.Code
    Case SQL_SUCCESS
        afGetTenpoData = True
    Case SQL_DATA_NONE
        Set xParameterList = Nothing
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
        Exit Function
    Case Else
        'SQL_NG
        If apSelTenpoDataDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing

    If Len(apSelTenpoDataDBResult.RecordTbl(0,0)) = 5 And CDbl(apSelTenpoDataDBResult.RecordTbl(0,0)) = P_CON_SOUGOUKEI Then
        '総合計
        aplngSelTenpoCD = P_CON_SOUGOUKEI
    ElseIf Len(apSelTenpoDataDBResult.RecordTbl(0,0)) = 5 And CDbl(apSelTenpoDataDBResult.RecordTbl(0,0)) = P_CON_DUMMY_SOUGOUKEI Then
        'ダミー総合計
        afGetTenpoData = False
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
        Exit Function
    Else
        aplngSelKigyoCD = CLng(Left(apSelTenpoDataDBResult.RecordTbl(0,0),8))
        aplngSelTenpoCD = CLng(Right(apSelTenpoDataDBResult.RecordTbl(0,0),4))
    End If

End Function

Function afGetJouiData()
'************************************************************************************
'*  関数名      : Function afGetJouiData
'*  機能概要    : 明細の地区・業態セレクトボックスの内容を取得する
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    afGetJouiData = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & " RIGHT('00000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('0000' + CONVERT(VARCHAR,上位CD),4)"
    xSql = xSql & ",上位名称"
    If aplngShuturyokuPattern = P_CON_KOUMOKU_BETU Then
        xSql = xSql & " FROM [SVA_時間別客層売上_項目別] WITH(NOLOCK)"
    Else
        xSql = xSql & " FROM [SVA_時間別客層売上] WITH(NOLOCK)"
    End If
    xSql = xSql & " WHERE SESSIONID = ?"
    xSql = xSql & " AND 作成日時 = ?"
    xSql = xSql & " AND サーバー名 = ?"
    xSql = xSql & " GROUP BY"
    xSql = xSql & " 企業CD"
    xSql = xSql & ",上位CD"
    xSql = xSql & ",上位名称"
    xSql = xSql & " ORDER BY"
    xSql = xSql & " 企業CD"
    xSql = xSql & ",上位CD"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)

    Set apSelJouiDataDBResult = cfSelectArrayData(xSql, xParameterList, "afGetJouiData(default_vbsfunction.asp)")
    Select Case apSelJouiDataDBResult.Code
    Case SQL_SUCCESS
        afGetJouiData = True
    Case SQL_DATA_NONE
        Set xParameterList = Nothing
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
        Exit Function
    Case Else
        'SQL_NG
        If apSelJouiDataDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing

    aplngSelKigyoCD = CLng(Left(apSelJouiDataDBResult.RecordTbl(0,0),8))
    aplngSelJouiCD  = CLng(Right(apSelJouiDataDBResult.RecordTbl(0,0),4))

End Function

Function afUpdateWork_Kigyo_Meisai()
'************************************************************************************
'*  関数名      : Function afUpdateWork_Kigyo_Meisai
'*  機能概要    : 企業情報を更新(明細用)
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afUpdateWork_Kigyo_Meisai = False

    Set xParameterList = New ParameterList        
    'SQL文
	xSql = ""
    If aplngShuturyokuPattern = P_CON_KOUMOKU_BETU Then
	    xSql = xSql & " UPDATE SVA_時間別客層売上_項目別"
    Else
        xSql = xSql & " UPDATE SVA_時間別客層売上"
    End If
    xSql = xSql & " SET"
    xSql = xSql & " 企業CDL = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)      'ログオン企業CD, numeric(8, 0)
    xSql = xSql & ",企業名称L = WK.企業略称"
    xSql = xSql & ",企業名称R = WK.企業略称"
    xSql = xSql & " FROM"
    xSql = xSql & " ("
    xSql = xSql & " SELECT M_企業.企業略称,M_企業.企業CD" 
    If aplngShuturyokuPattern = P_CON_KOUMOKU_BETU Then
	    xSql = xSql & " FROM SVA_時間別客層売上_項目別 MAIN"
    Else
        xSql = xSql & " FROM SVA_時間別客層売上 MAIN"
    End If
    xSql = xSql & " INNER JOIN M_企業"
    xSql = xSql & " ON M_企業.企業CD = MAIN.企業CD"
    xSql = xSql & " WHERE SESSIONID = ?"
    xSql = xSql & " AND 作成日時 = ?"
    xSql = xSql & " AND サーバー名 = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & " AND 店舗CD <> 99999"
    xSql = xSql & " ) WK"
    xSql = xSql & " WHERE SESSIONID = ?"
    xSql = xSql & " AND 作成日時 = ?"
    xSql = xSql & " AND サーバー名 = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & " AND 店舗CD <> 99999"    
    If aplngShuturyokuPattern = P_CON_KOUMOKU_BETU Then
	    xSql = xSql & " AND SVA_時間別客層売上_項目別.企業CD = WK.企業CD"
    Else
        xSql = xSql & " AND SVA_時間別客層売上.企業CD = WK.企業CD"
    End If

    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_Kigyo_Meisai(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWork_Kigyo_Meisai = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
     
End Function

Function afUpdateWork_Kigyo_Preview(ByVal vFlg)
'************************************************************************************
'*  関数名      : Function afUpdateWork_Kigyo_Preview
'*  機能概要    : 企業情報を更新(帳票用)
'*  引数        : vFlg:P_CON_TENPO_UPDATE(店舗)
'*              : vFlg:P_CON_SOUGOUKEI_UPDATE(総合計)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xstrJoinSql
    Dim xstrItemKigyoCD_L
    Dim xstrItemKigyoNM_L
    Dim xstrItemKigyoDisp_R
    Dim xstrItemTenpoNM
    Dim xTblNm
    If aplngShuturyokuPattern = P_CON_KOUMOKU_BETU Then
	    xTblNm = "SVA_時間別客層売上_項目別"
    Else
        xTblNm = "SVA_時間別客層売上"
    End If

    afUpdateWork_Kigyo_Preview = False

	'帳票表示設定を取得
	If Not cfGetRptDispConf(aplngLogonKigyoCd, Session("wk_BrcCd"), Session("wk_ComType"), xTblNm, "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
        Call csOutputLogTxt(err.number, "afUpdateWork_Kigyo_Preview(default_vbsfunction.asp):帳票表示設定取得エラー:" , "Error", agstrLogName)
        aplngResultCode = G_CON_RESULT_CODE_NG
		Exit Function
	End If
    
    Set xParameterList = New ParameterList        
    'SQL文
	xSql = ""
    xSql = xSql & " UPDATE " & xTblNm
	xSql = xSql & "   SET 企業CDL   = IsNull(" & xstrItemKigyoCD_L & ", 0)"
	xSql = xSql & "     , 企業名称L = " & xstrItemKigyoNM_L
    If vFlg = P_CON_TENPO_UPDATE Then
	    xSql = xSql & "     , 店舗名称  = " & xstrItemTenpoNM
	    xSql = xSql & "     , 企業名称R = " & xstrItemKigyoDisp_R
    End If
    xSql = xSql & "  FROM " & xTblNm
    If vFlg = P_CON_TENPO_UPDATE Then
        If apblnIsTenpo Then
	        xSql = xSql & xstrJoinSql
        Else
	        xSql = xSql & " INNER JOIN M_店舗 WK_店舗"
            xSql = xSql & " ON " & xTblNm & ".企業CD = WK_店舗.企業CD"
            If aplngShuturyokuKbn = P_CON_TENPO Or aplngShuturyokuNaiyou <> P_CON_GOUKEI Then
                xSql = xSql & " AND " & xTblNm & ".店舗CD = WK_店舗.店舗CD"
            End If
	        xSql = xSql & " LEFT JOIN M_企業 WK_企業_L" 
            If aplngFcMode = G_CON_FC_MODE_NORMAL Then
	            xSql = xSql & " ON WK_店舗.企業CD = WK_企業_L.企業CD"  
            Else    
	            xSql = xSql & " ON WK_企業_L.企業CD = ?"
                Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)      'ログオン企業CD, numeric(8, 0) 
            End If
	        xSql = xSql & " LEFT JOIN M_企業 WK_企業_R" 
	        xSql = xSql & " ON WK_店舗.企業CD = WK_企業_R.企業CD"
        End If
    Else
        xSql = xSql & " LEFT JOIN M_企業 WK_企業_L" 
        xSql = xSql & " ON WK_企業_L.企業CD = ?"
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)      'ログオン企業CD, numeric(8, 0)
    End If
	xSql = xSql & " WHERE SESSIONID = ?"
	xSql = xSql & "   AND 作成日時  = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    If Not apblnIsTenpo Then
        If vFlg = P_CON_TENPO_UPDATE Then
            xSql = xSql & "   AND " & xTblNm & ".店舗CD <> 99999"
        Else
            xSql = xSql & "   AND " & xTblNm & ".店舗CD = 99999"
        End If
    End If

    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_Kigyo_Preview(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWork_Kigyo_Preview = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
     
End Function

Function afCheckUriageMst()
'************************************************************************************
'*  関数名      : Function afCheckUriageMst
'*  機能概要    : 売上基本マスタの相違チェック
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    afCheckUriageMst = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT distinct"
    xSql = xSql & " isnull(isnull(M_売上業態基本.出力時間区分,M_売上基本.出力時間区分), 9) AS 出力時間区分"
    xSql = xSql & ",isnull(isnull(M_売上業態基本.分析時間単位,M_売上基本.分析時間単位), 9) AS 分析時間単位"
    xSql = xSql & ",isnull(isnull(M_売上業態基本.開始時間,M_売上基本.開始時間), '99:99') AS 開始時間"
    xSql = xSql & ",isnull(isnull(M_売上業態基本.終了時間,M_売上基本.終了時間), '99:99') AS 終了時間"
    xSql = xSql & " FROM M_売上基本 WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN M_店舗 WITH(NOLOCK)"
    xSql = xSql & " ON M_店舗.企業CD = M_売上基本.企業CD"
    xSql = xSql & afJoinTaishouTenpo(xParameterList)    
    If aplngShuturyokuKbn = P_CON_CHIKU Then
        xSql = xSql & afJoinChikuMst(xParameterList)
    ElseIf aplngShuturyokuKbn = P_CON_GYOTAI Then
        xSql = xSql & afJoinGyotaiMst(xParameterList)
    End If
    xSql = xSql & " LEFT JOIN M_売上業態基本 WITH (NOLOCK)" 
    xSql = xSql & " ON M_売上業態基本.企業CD = M_店舗.企業CD" 
    xSql = xSql & " AND M_売上業態基本.業態CD = M_店舗.業態CD"

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afCheckUriageMst(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afCheckUriageMst = True
    Case SQL_DATA_NONE
        Set xParameterList = Nothing
        aplngResultCode = P_CON_RESULT_CODE_URIAGEKIHON_MASTER_NONE
        Exit Function
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing

    If xDBResult.RecordCnt > 1 Then
        apblnSougoukeiShuturyoku = False
        aplngCheckMst = P_CON_URIAGE_MST
    Else
        apblnSougoukeiShuturyoku = True
        aplngCheckMst = P_CON_SOUI_NASHI
    End If

End Function

Function afCheckJikantaiMst()
'************************************************************************************
'*  関数名      : Function afCheckJikantaiMst
'*  機能概要    : 時間帯マスタの相違チェック
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
    Dim xlngShuturyokujun

    afCheckJikantaiMst = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & " ISNULL(M_時間帯業態.出力順, M_時間帯.出力順) AS 出力順"
    xSql = xSql & ",ISNULL(M_時間帯業態.開始時間, M_時間帯.開始時間) AS 開始時間"
    xSql = xSql & ",ISNULL(M_時間帯業態.終了時間, M_時間帯.終了時間) AS 終了時間"
    xSql = xSql & ",ISNULL(M_時間帯業態.開始分, M_時間帯.開始分) AS 開始分"
    xSql = xSql & ",ISNULL(M_時間帯業態.終了分, M_時間帯.終了分) AS 終了分"
    xSql = xSql & ",ISNULL(M_時間帯業態.時間帯名称, M_時間帯.時間帯名称) AS 時間帯名称" 
    xSql = xSql & " FROM M_時間帯 WITH (NOLOCK)" 
    xSql = xSql & " INNER JOIN M_店舗 WITH(NOLOCK)"
    xSql = xSql & " ON M_店舗.企業CD = M_時間帯.企業CD"
    xSql = xSql & afJoinTaishouTenpo(xParameterList)    
    If aplngShuturyokuKbn = P_CON_CHIKU Then
        xSql = xSql & afJoinChikuMst(xParameterList)
    ElseIf aplngShuturyokuKbn = P_CON_GYOTAI Then
        xSql = xSql & afJoinGyotaiMst(xParameterList)
    End If
    xSql = xSql & " LEFT JOIN M_時間帯業態 WITH (NOLOCK)" 
    xSql = xSql & " ON M_時間帯業態.企業CD = M_店舗.企業CD" 
    xSql = xSql & " AND M_時間帯業態.業態CD = M_店舗.業態CD"
    xSql = xSql & " GROUP BY"
    xSql = xSql & " ISNULL(M_時間帯業態.出力順, M_時間帯.出力順)"
    xSql = xSql & ",ISNULL(M_時間帯業態.開始時間, M_時間帯.開始時間)"
    xSql = xSql & ",ISNULL(M_時間帯業態.終了時間, M_時間帯.終了時間)"
    xSql = xSql & ",ISNULL(M_時間帯業態.開始分, M_時間帯.開始分)"
    xSql = xSql & ",ISNULL(M_時間帯業態.終了分, M_時間帯.終了分)"
    xSql = xSql & ",ISNULL(M_時間帯業態.時間帯名称, M_時間帯.時間帯名称)"
    xSql = xSql & " ORDER BY ISNULL(M_時間帯業態.出力順, M_時間帯.出力順)"

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afCheckJikantaiMst(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afCheckJikantaiMst = True
    Case SQL_DATA_NONE
        Set xParameterList = Nothing
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
        Exit Function
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing

    '同一出力順があれば、重複設定あり→総合計出さない
    xlngShuturyokujun = -1
    For xIdx = 0 To xDBResult.RecordCnt - 1
        If xlngShuturyokujun = CLng(xDBResult.RecordTbl(0, xIdx)) Then
            apblnSougoukeiShuturyoku = False
            aplngCheckMst = P_CON_JIKANTAI_MST
            Exit Function
        End If
        xlngShuturyokujun = CLng(xDBResult.RecordTbl(0, xIdx))
    Next
    apblnSougoukeiShuturyoku = True
    aplngCheckMst = P_CON_SOUI_NASHI

End Function

Sub asGetHiduke()
'************************************************************************************
'*  関数名　　  : Sub asGetHiduke() 
'*  機能概要　  : 対象期間(表示用)を取得
'*  引数　　  　: 無し
'*  備考　　　  :
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xTempFromF		'FROM(yyyy/mm/dd)		
    Dim xTempToF		'TO(yyyy/mm/dd)	
    Dim xTempFromT		'FROM(yyyy/mm/dd)	
    Dim xTempToT		'TO(yyyy/mm/dd)
    Dim xstrDateF
    Dim xstrDateT

	Select Case aplngShiteiTani
	'年度指定
	Case P_CON_YEAR
		'対象期間(FROM)の月度と年度を取得
		Call csChangeNendo(apstrYearF,aplngKessanMonth,aplngKessanDay,aplngNendoFlg,aplngGatsudoFlg,xTempFromF,xTempToF)
		Call csGetGetudo(xTempFromF,aplngKessanDay,aplngGatsudoFlg,xstrDateF)	'対象期間FROM
		
		If aplngShiteiHani = P_CON_TANJITU Then
			'単年の場合は、TOにFROMの設定値を入れる
			apstrYearT = apstrYearF
		End If
		'対象期間(TO)の月度と年度を取得
		Call csChangeNendo(apstrYearT,aplngKessanMonth,aplngKessanDay,aplngNendoFlg,aplngGatsudoFlg,xTempFromT,xTempToT)
		Call csGetGetudo(xTempToT,aplngKessanDay,aplngGatsudoFlg,xstrDateT)	'対象期間TO
		
		'TOとFROMが同じ場合は、"～" を表示しない
		apstrTaishoubi = apstrTaishoubi & left(apstrYearF,4) & "年度"		
		If apstrYearF <> apstrYearT Then
			apstrTaishoubi = apstrTaishoubi & " ～ " & left(apstrYearT,4) & "年度"
		End If					     
		apstrTaishoubi = apstrTaishoubi & "　" & _
						 left(xTempFromF,4) & "年" & _
					     mid(xTempFromF,6,2) & "月" & _
					     right(xTempFromF,2) & "日" & _
					     " ～ " & _
					     left(xTempToT,4) & "年" & _
					     mid(xTempToT,6,2) & "月" & _
					     right(xTempToT,2) & "日" 
	'月度指定
	Case P_CON_MONTH		
		xstrDateF = apstrYearF & "/" & apstrMonthF	'対象期間FROM
		Call csGetGetudoDate(xstrDateF,aplngKessanDay,aplngGatsudoFlg,xTempFromF,xTempToF)
		
		If aplngShiteiHani = P_CON_HANI Then
			xstrDateT = apstrYearT & "/" & apstrMonthT	'対象期間TO
		Else
			'単月の場合は、TOにFROMの設定値を入れる
			xstrDateT = xstrDateF
		End If
		'対象期間(TO)の月度日付を取得		
		Call csGetGetudoDate(xstrDateT,aplngKessanDay,aplngGatsudoFlg,xTempFromT,xTempToT)
		
		'TOとFROMが同じ場合は、"～" を表示しない
		apstrTaishoubi = apstrTaishoubi & _
						 apstrYearF & "年" & apstrMonthF & "月度"						 
		If xstrDateT <> xstrDateF Then
			apstrTaishoubi = apstrTaishoubi & " ～ " & apstrYearT & "年" & apstrMonthT & "月度"
		End If		
		apstrTaishoubi = apstrTaishoubi & _
						 "　" & _
						 left(xTempFromF,4) & "年" & _
				 		 mid(xTempFromF,6,2) & "月" & _
						 right(xTempFromF,2) & "日" & _
						 " ～ " & _
						 left(xTempToT,4) & "年" & _
						 mid(xTempToT,6,2) & "月" & _
						 right(xTempToT,2) & "日"
	'日指定
	Case P_CON_DAY
        apstrTaishoubi = apstrYearF & "年" & apstrMonthF & "月" & apstrDayF & "日"
        If aplngShiteiHani = P_CON_HANI Then
            apstrTaishoubi = apstrTaishoubi & "～" & apstrYearT & "年" & apstrMonthT & "月" & apstrDayT & "日"
        End If
	End Select
		
End Sub

Function afValidateTaishoKikan()
'************************************************************************************
'*  関数名　　  : Function afValidateTaishoKikan() 
'*  機能概要　  : 参照期間対象チェック
'*  引数　　　  : なし
'*  備考　　　  :
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    
    afValidateTaishoKikan = False

    '対象日付の最小値を取得
    Select Case aplngShiteiTani
	'年度指定
	Case P_CON_YEAR
        If CLng(apstrYearF) < CLng(apstrSanshoNendo) Then
            Exit Function
        End If
	'月度指定
	Case P_CON_MONTH
        If CLng(apstrYearF & apstrMonthF) < CLng(Left(apstrSanshoGatudo,4) & Right(apstrSanshoGatudo, 2)) Then
            Exit Function
        End If
	'日指定
	Case P_CON_DAY
        If CLng(apstrYearF & apstrMonthF & apstrDayF) < CLng(Left(apstrSanshoDay,4) & Mid(apstrSanshoDay,6,2) & Right(apstrSanshoDay, 2)) Then
            Exit Function
        End If
    End Select

    afValidateTaishoKikan = True

End Function

Function afCompareSanshoKikan(ByVal vstrPGID, ByVal vDbConnectFlag, _
                              ByRef rstrSanshoNendo, ByRef rstrSanshoGatudo, ByRef rstrSanshoDay, ByRef rstrSanshoSysNendo)
'************************************************************************************
'*  関数名      : Function afCompareSanshoKikan()
'*  機能概要    : 複数企業の参照期間から最も最近の日付を取得する
'*  　　        : afGetSanshoKikan()を企業ごとに呼び出す
'*  引数        : ByVal vstrPGID                 : プログラムID(IN)
'*  　　        : ByVal vDbConnectFlag           : DB接続フラグ(IN)
'*  　　        : ByRef rstrSanshoNendo          : 参照年度(OUT)
'*  　　        : ByRef rstrSanshoGatudo         : 参照月度(OUT)
'*  　　        : ByRef rstrSanshoDay            : 参照日(OUT)
'*  　　        : ByRef rstrSanshoSysNendo       : 参照年度と比較するためのSYS年度(OUT)
'*  戻り値      : SQL_SUCCESS                    : 成功
'*  　　　      : SQL_DATA_NONE                  : データ無し
'*  　　　      : SQL_NG                         : 失敗
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xIndex
    Dim xResult
    Dim xTableDataChkFlg        'テーブルデータチェックフラグ
    
    '企業CDから参照日付を取得するために必要な変数
    Dim xstrSanshoNendo
    Dim xstrSanshoGatudo
    Dim xstrSanshoDay
    Dim xstrSanshoSysDate
    
    '取得した参照日付を比較するために必要な変数
    Dim xstrCompSanshoNendo
    Dim xstrCompSanshoGatudo
    Dim xstrCompSanshoDay
    Dim xstrCompSanshoSysNendo

    xTableDataChkFlg = False
    '-----------------------------
    ' 企業ごとのループ
    '-----------------------------
    For xIndex = 0 To apTaishouKigyoDBResult.RecordCnt - 1
        '-----------------------------------------------
        ' 参照年度・参照月度・参照日付のチェック
        '-----------------------------------------------
        xResult = afGetSanshoKikan(xIndex, vstrPGID, vDbConnectFlag, xstrSanshoNendo, xstrSanshoGatudo, xstrSanshoDay, xstrSanshoSysDate)
        Select Case xResult
        Case SQL_SUCCESS
            xTableDataChkFlg = True
        Case SQL_DATA_NONE
        Case SQL_NG
            afCompareSanshoKikan =  SQL_NG
            Exit Function  
        End Select

        If CLng(xIndex) = 0 Then
            xstrCompSanshoNendo = xstrSanshoNendo
            xstrCompSanshoGatudo = xstrSanshoGatudo
            xstrCompSanshoDay = xstrSanshoDay
            xstrCompSanshoSysNendo = xstrSanshoSysDate
        Else
            'とってある参照日付と取得した参照日付を比較
            'すべての企業が参照できる日付が参照日付となる
            If CLng(xstrCompSanshoNendo) < CLng(xstrSanshoNendo) Then
                xstrCompSanshoNendo = xstrSanshoNendo
                xstrCompSanshoSysNendo = xstrSanshoSysDate
            End If
            If DateDiff("d", xstrCompSanshoGatudo & "/01", xstrSanshoGatudo & "/01") > 0 Then
                xstrCompSanshoGatudo = xstrSanshoGatudo
            End If
            If DateDiff("d", xstrCompSanshoDay, xstrSanshoDay) > 0 Then
                xstrCompSanshoDay = xstrSanshoDay
            End If
        End If
    Next

    rstrSanshoNendo = xstrCompSanshoNendo
    rstrSanshoGatudo = xstrCompSanshoGatudo
    rstrSanshoDay = xstrCompSanshoDay
    rstrSanshoSysNendo = xstrCompSanshoSysNendo

    If xTableDataChkFlg Then
        afCompareSanshoKikan = SQL_SUCCESS
    Else
        afCompareSanshoKikan = SQL_DATA_NONE
    End If

End Function

Function afGetSanshoKikan(ByVal vIdx, ByVal vstrPGID, ByVal vDbConnectFlag, _
                          ByRef rstrSanshoNendo, ByRef rstrSanshoGatudo, ByRef rstrSanshoDay, ByRef rstrSanshoSysNendo)
'************************************************************************************
'*  関数名      : Function afGetSanshoKikan()
'*  機能概要    : 参照年度・参照月度・参照日付・参照年度比較用のシステム年度を取得する
'*  引数        : ByVal vIdx                     : apTaishouKigyoDBResultのインデックス(IN)
'*  　　        : ByVal vstrPGID                 : プログラムID(IN)
'*  　　        : ByVal vDbConnectFlag           : DB接続フラグ(IN)
'*  　　        : ByRef rstrSanshoNendo          : 参照年度(OUT)
'*  　　        : ByRef rstrSanshoGatudo         : 参照月度(OUT)
'*  　　        : ByRef rstrSanshoDay            : 参照日(OUT)
'*  　　        : ByRef rstrSanshoSysNendo       : 参照年度と比較するためのSYS年度(OUT)
'*  戻り値      : SQL_SUCCESS                    : 成功
'*  　　　      : SQL_DATA_NONE                  : データ無し
'*  　　　      : SQL_NG                         : 失敗
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xIndex
    Dim xIndex_Table
    Dim xArrayTable()
    Dim xSql
    Dim xTemp
    Dim xData()
    Dim xstrSysDate             'システム日付
    Dim xstrSysNendo            'システム年度
    Dim xstrSysGatudo           'システム月度
    Dim xResult
    Dim xTableDataChkFlg        'テーブルデータチェックフラグ
    
    '--------------------------------------------------
    '  参照期間から日付を取得するために必要な変数
    '--------------------------------------------------
    Dim xstrNendo                   '年度取得用
    Dim xstrGatudo                  '月度取得用
    Dim xDateF_F                    '月度・年度の開始日
    Dim xDateF_T                    '月度・年度の終了日
    Dim xCompDate                   '開始日比較用
    Dim xstrKessanD                 '決算日
    Dim xstrKessanM                 '決算月
    Dim xintNendoFlg                '年度フラグ
    Dim xintGetudoFlg               '月度フラグ
    Dim xstrWhereTable              '条件Where文

    'システム日付取得
    xstrSysDate = Left(cfSetDatetime(), 10)

    '-----------------------------------------------
	'  企業の決算月・決算日をセット
    '-----------------------------------------------
    xstrKessanD   = right("00" & apTaishouKigyoDBResult.RecordTbl(2,vIdx),2)
    xstrKessanM   = right("00" & apTaishouKigyoDBResult.RecordTbl(1,vIdx),2)
    xintNendoFlg  = apTaishouKigyoDBResult.RecordTbl(3,vIdx)
    xintGetudoFlg = apTaishouKigyoDBResult.RecordTbl(4,vIdx)

    '-----------------------------------------------
	'  システム日付の月度・年度を検索
    '-----------------------------------------------
	Call csGetGetudo(xstrSysDate, xstrKessanD, xintGetudoFlg, xstrSysGatudo)
	xstrSysNendo = cfGetTaisyoNendo(xstrSysGatudo, xstrKessanM, xstrKessanD, xintNendoFlg, xintGetudoFlg)

    '戻り値初期クリア(システム日付-売上表示年)
    rstrSanshoNendo = CLng(xstrSysNendo) - URIAGE_YEARRANGE_PREV
    rstrSanshoGatudo = Format(DateAdd("yyyy", URIAGE_YEARRANGE_PREV * (-1), Left(xstrSysGatudo, 4) & "/01/01"),"yyyy/mm")
    rstrSanshoDay = DateAdd("yyyy", URIAGE_YEARRANGE_PREV * (-1), Left(xstrSysDate, 4) & "/01/01")
    rstrSanshoSysNendo = xstrSysNendo

    xTableDataChkFlg = False
    '-----------------------------------------------
	'  テーブルごとの設定を取得
    '-----------------------------------------------
    '0：年度・月度、1：日
    For xIndex = 0 To 1
        If CLng(xIndex) = 0 Then
            xstrWhereTable = "'A_月別時間別客層2017F'"
        Else
            xstrWhereTable = "'A_日別時間別客層2017F'"
        End If

        '------------------------------------------------------
        '  参照期間取得
        '  M_ﾃｰﾌﾞﾙ保存企業別期間管理に設定がある場合、優先
        '------------------------------------------------------
        xSql = ""
	    xSql = xSql & " SELECT"
        xSql = xSql & "        ﾃｰﾌﾞﾙ保存期間管理.ﾃｰﾌﾞﾙ名"
        xSql = xSql & "       ,ISNULL(ﾃｰﾌﾞﾙ保存企業別期間管理.参照区分, ﾃｰﾌﾞﾙ保存期間管理.参照区分) AS 参照区分"
        xSql = xSql & "       ,ISNULL(ﾃｰﾌﾞﾙ保存企業別期間管理.参照期間, ﾃｰﾌﾞﾙ保存期間管理.参照期間) AS 参照期間"
        xSql = xSql & "       ,'' AS 開始日"
        xSql = xSql & "   FROM"
        xSql = xSql & "             (SELECT * FROM M_ﾃｰﾌﾞﾙ保存期間管理 WITH(NOLOCK)) "
        xSql = xSql & "             ﾃｰﾌﾞﾙ保存期間管理"
        xSql = xSql & "   LEFT JOIN "
        xSql = xSql & "             (SELECT * FROM M_ﾃｰﾌﾞﾙ保存企業別期間管理 WITH(NOLOCK) WHERE M_ﾃｰﾌﾞﾙ保存企業別期間管理.参照期間 <> 0) "
        xSql = xSql & "             ﾃｰﾌﾞﾙ保存企業別期間管理"
        xSql = xSql & "          ON ﾃｰﾌﾞﾙ保存期間管理.ﾃｰﾌﾞﾙID       = ﾃｰﾌﾞﾙ保存企業別期間管理.ﾃｰﾌﾞﾙID"
        xSql = xSql & "         AND ﾃｰﾌﾞﾙ保存企業別期間管理.企業CD  = " & apTaishouKigyoDBResult.RecordTbl(0,vIdx)
        xSql = xSql & "       WHERE ﾃｰﾌﾞﾙ保存期間管理.ﾃｰﾌﾞﾙ名      IN (" & xstrWhereTable & ")"
        xSql = xSql & "         AND ISNULL(ﾃｰﾌﾞﾙ保存企業別期間管理.参照期間, ﾃｰﾌﾞﾙ保存期間管理.参照期間) <> 0"

        xResult = cfMkArraySearchData(xSql, xTemp, xArrayTable, vDbConnectFlag)

	    Select Case xResult
        Case SQL_SUCCESS
            xTableDataChkFlg = True
	    Case SQL_NG
	    'ｴﾗｰ
		    Call csOutputLogTxt(err.number,"afGetSanshoKikan(default_vbsfunction.asp):" & err.Description & "【SQL】" & xSql, "Error", vstrPGID)
		    afGetSanshoKikan = SQL_NG
		    Exit Function
	    Case SQL_DATA_NONE
	    '検索ﾃﾞｰﾀ無し
	    End Select

        'データが取得できたときのみ以降の処理を行う
        If CLng(xTemp) > 0 Then
            For xIndex_Table = 0 To UBound(xArrayTable, 2)
                '--------------------------------------
                '  参照期間から日付の範囲を取得
                '--------------------------------------
                Select Case CLng(xArrayTable(1, xIndex_Table))
                Case 0
                    '年
                    '対象年度
                    xstrNendo = CLng(xstrSysNendo) - CLng(xArrayTable(2, xIndex_Table))
                    '対象年度の年度開始日を取得(日付で比較するため)
                    Call csChangeNendo(xstrNendo, CLng(xstrKessanM), CLng(xstrKessanD), CLng(xintNendoFlg), CLng(xintGetudoFlg), xDateF_F, xDateF_T)
                    xArrayTable(3, xIndex_Table) = xDateF_F
                Case 1
                    '月
                    '対象月度
                    xstrGatudo = Format(DateAdd("m", CLng(xArrayTable(2, xIndex_Table)) * (-1), xstrSysGatudo & "/01"),"yyyy/mm")
                    '対象月度の年度を取得
                    xstrNendo = cfGetTaisyoNendo(xstrGatudo, xstrKessanM, xstrKessanD, xintNendoFlg, xintGetudoFlg)
                    '対象月度の開始日を設定(日付で比較するため)
                    Call csGetGetudoDate(xstrGatudo, CLng(xstrKessanD), CLng(xintGetudoFlg), xDateF_F, xDateF_T)
                    xArrayTable(3, xIndex_Table) = xDateF_F
                Case 2
                    '日
                    '対象日
                    xArrayTable(3, xIndex_Table) = DateAdd("d", CLng(xArrayTable(2, xIndex_Table)) * (-1), xstrSysDate)
                End Select

                '日付大小チェック
                If CLng(xIndex_Table) = 0 Then
                    xCompDate = xArrayTable(3, 0)
                Else
                    If DateDiff("d", xArrayTable(3, xIndex_Table), xCompDate) < 0 Then
                        xCompDate = xArrayTable(3, xIndex_Table)
                    End If
                End If

            Next

            '参照日付設定
            If xIndex = 0 Then
                '対象日の月度を設定
	            Call csGetGetudo(xCompDate, xstrKessanD, xintGetudoFlg, xstrGatudo)
                '---------------------
                '  対象年度を設定
                '---------------------
	            xstrNendo = cfGetTaisyoNendo(xstrGatudo, xstrKessanM, xstrKessanD, xintNendoFlg, xintGetudoFlg)
                '対象年度の年度開始日を取得
                Call csChangeNendo(xstrNendo, CLng(xstrKessanM), CLng(xstrKessanD), CLng(xintNendoFlg), CLng(xintGetudoFlg), xDateF_F, xDateF_T)
                '対象年度の年度開始日 < 開始日の場合、1年度後から参照できるようになる
                If DateDiff("d", xDateF_F, xCompDate) > 0 Then
                    xstrNendo = CLng(xstrNendo) + 1
                End If
                rstrSanshoNendo = xstrNendo
                '---------------------
                '  対象月度を設定
                '---------------------
                rstrSanshoGatudo = xstrGatudo
            Else
                rstrSanshoDay = xCompDate
            End If
        End If

    Next

    If xTableDataChkFlg Then
	    afGetSanshoKikan = SQL_SUCCESS
    Else
	    afGetSanshoKikan = SQL_DATA_NONE
    End If

End Function

Function afGetSanshoKigyo()
'************************************************************************************
'*  関数名      : Function afGetSanshoKigyo
'*  機能概要    : 対象企業を取得する
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    afGetSanshoKigyo = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & " M_企業.企業CD"
    xSql = xSql & ",M_企業.決算月"
    xSql = xSql & ",M_企業.決算日"
    xSql = xSql & ",M_企業.年度ﾌﾗｸﾞ"
    xSql = xSql & ",M_企業.月度ﾌﾗｸﾞ"
    xSql = xSql & " FROM M_企業 WITH (NOLOCK)" 
    xSql = xSql & " INNER JOIN M_店舗 WITH(NOLOCK)"
    xSql = xSql & " ON M_店舗.企業CD = M_企業.企業CD"
    xSql = xSql & afJoinTaishouTenpo(xParameterList)
    If Not apblnIsTenpo Then
        If aplngShuturyokuKbn = P_CON_CHIKU Then
            xSql = xSql & afJoinChikuMst(xParameterList)
        ElseIf aplngShuturyokuKbn = P_CON_GYOTAI Then
            xSql = xSql & afJoinGyotaiMst(xParameterList)
        End If
    End If
    xSql = xSql & " GROUP BY"
    xSql = xSql & " M_企業.企業CD"
    xSql = xSql & ",M_企業.決算月"
    xSql = xSql & ",M_企業.決算日"
    xSql = xSql & ",M_企業.年度ﾌﾗｸﾞ"
    xSql = xSql & ",M_企業.月度ﾌﾗｸﾞ"

    Set apTaishouKigyoDBResult = cfSelectArrayData(xSql, xParameterList, "afGetSanshoKigyo(default_vbsfunction.asp)")
    Select Case apTaishouKigyoDBResult.Code
    Case SQL_SUCCESS
        afGetSanshoKigyo = True
    Case SQL_DATA_NONE
        Set xParameterList = Nothing
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
        Exit Function
    Case Else
        'SQL_NG
        If apTaishouKigyoDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
 
End Function

Function afGetUriageMstKaishiShuuryou()
'************************************************************************************
'*  関数名　　  : Function afGetUriageMstKaishiShuuryou() 
'*  機能概要　  : 売上(業態)基本マスタの開始時間と終了時間を取得
'*  引数　　　  : 無し
'*  戻り値　　  : 成功時:true / 失敗時:false
'*  備考　　　  : カテゴリ別の明細で16時間レイアウトか24時間レイアウトを判断するため
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
    Dim xKaishiJikan
    Dim xShuuryouJikan
    Dim xJikan

	afGetUriageMstKaishiShuuryou = False
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT"
    If aplngShuturyokuKbn = P_CON_TENPO Or aplngShuturyokuNaiyou <> P_CON_GOUKEI Then
        xSql = xSql & " LEFT(ISNULL(M_売上業態基本.開始時間,M_売上基本.開始時間),2) 開始時間"
        xSql = xSql & ",LEFT(ISNULL(M_売上業態基本.終了時間,M_売上基本.終了時間),2) 終了時間"
        xSql = xSql & ",RIGHT(ISNULL(M_売上業態基本.終了時間,M_売上基本.終了時間),2) 終了分"
    Else
        xSql = xSql & " LEFT(M_売上基本.開始時間,2) 開始時間"
        xSql = xSql & ",LEFT(M_売上基本.終了時間,2) 終了時間"
        xSql = xSql & ",RIGHT(M_売上基本.終了時間,2) 終了分"
    End If
    xSql = xSql & " FROM M_店舗"
    xSql = xSql & " INNER JOIN"
    xSql = xSql & " ("
    xSql = xSql & " SELECT"
    xSql = xSql & " 企業CD"
    If aplngShuturyokuKbn = P_CON_TENPO Or aplngShuturyokuNaiyou <> P_CON_GOUKEI Then
        xSql = xSql & ",店舗CD"
    End If
    xSql = xSql & " FROM SVA_時間別客層売上_項目別"
    xSql = xSql & " WHERE SESSIONID = ?"
    xSql = xSql & " AND 作成日時 = ?"
    xSql = xSql & " AND サーバー名 = ?"
    xSql = xSql & " AND 店舗CD <> 99999"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    xSql = xSql & " GROUP BY"
    xSql = xSql & " 企業CD"
    If aplngShuturyokuKbn = P_CON_TENPO Or aplngShuturyokuNaiyou <> P_CON_GOUKEI Then
        xSql = xSql & ",店舗CD"
    End If
    xSql = xSql & " ) WK"
    xSql = xSql & " ON WK.企業CD = M_店舗.企業CD"
    If aplngShuturyokuKbn = P_CON_TENPO Or aplngShuturyokuNaiyou <> P_CON_GOUKEI Then
        xSql = xSql & " AND WK.店舗CD = M_店舗.店舗CD"
    End If
    xSql = xSql & " INNER JOIN M_売上基本"
    xSql = xSql & " ON M_売上基本.企業CD = M_店舗.企業CD"
    If aplngShuturyokuKbn = P_CON_TENPO Or aplngShuturyokuNaiyou <> P_CON_GOUKEI Then
        xSql = xSql & " LEFT JOIN M_売上業態基本"
        xSql = xSql & " ON M_売上業態基本.企業CD = M_店舗.企業CD"
        xSql = xSql & " AND M_売上業態基本.業態CD = M_店舗.業態CD"
    End If

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetUriageMstKaishiShuuryou(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afGetUriageMstKaishiShuuryou = True     
        For xIdx = 0 To xDBResult.RecordCnt - 1
            xKaishiJikan   = CLng(xDBResult.RecordTbl(0, xIdx))
            '終了時間は分が0でなければ時間に＋１して判定
            If CLng(xDBResult.RecordTbl(2, xIdx)) <> 0 Then
                xShuuryouJikan = CLng(xDBResult.RecordTbl(1, xIdx)) + 1
            Else
                xShuuryouJikan = CLng(xDBResult.RecordTbl(1, xIdx))
            End If
            If xKaishiJikan < xShuuryouJikan Then
                xJikan = xShuuryouJikan - xKaishiJikan
            ElseIf xKaishiJikan > xShuuryouJikan Then
                xJikan = (24 - xKaishiJikan) + xShuuryouJikan
            Else
                xJikan = 17'(※開始時間＝終了時間のときは、24時間レイアウト確定)
            End If
            If xJikan > 16 Then
                '24時間レイアウト
                apblnCategoryLayoutFlg = True
                Set xParameterList = Nothing
                Exit Function
            End If
        Next
        '16時間レイアウト
        apblnCategoryLayoutFlg = False
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing

End Function

Sub asPrepareAjaxMain()
'************************************************************************************
'*  関数名      : Sub asPrepareAjaxMain()
'*  機能概要    : メイン処理をする前の準備
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************

    '明細の地区or業態or店舗セレクトの企業CDと地区or業態or店舗CDを取得
    If apRequestDataMap.GetStr("strSelMeisai") <> "" Then
        If Len(apRequestDataMap.GetStr("strSelMeisai")) = 5 And CDbl(apRequestDataMap.GetStr("strSelMeisai")) = P_CON_SOUGOUKEI Then
            '総合計
            aplngSelTenpoCD = P_CON_SOUGOUKEI
        ElseIf Len(apRequestDataMap.GetStr("strSelMeisai")) = 5 And CDbl(apRequestDataMap.GetStr("strSelMeisai")) = P_CON_DUMMY_SOUGOUKEI Then
            'ダミー総合計
            aplngSelTenpoCD = P_CON_DUMMY_SOUGOUKEI
        Else
            aplngSelKigyoCD = CLng(Left(apRequestDataMap.GetStr("strSelMeisai"),8))
            aplngSelTenpoCD = CLng(Right(apRequestDataMap.GetStr("strSelMeisai"),4))
            aplngSelJouiCD  = CLng(Right(apRequestDataMap.GetStr("strSelMeisai"),4))
        End If
    End If

    '時間帯セレクトの企業CD、業態CD、出力順を取得
    If aplngShuturyokuPattern = P_CON_JIKANTAI_BETU Then
        If Not apblnIsTenpo And aplngShuturyokuKbn = P_CON_CHIKU Then
            '地区
            apstrSelJikantai = apRequestDataMap.GetStr("idTimezoneSelectorKigyo")'企業リスト
            If apstrSelJikantai <> P_CON_JIKANTAI_EVERY Then
                aplngJikantaiKigyoCD       = CLng(Left(apstrSelJikantai,8))
                aplngJikantaiGyotaiCD      = P_CON_DUMMY_GYOTAI
                aplngJikantaiShuturyokujun = CLng(Right(apstrSelJikantai,2))
            End If
        Else
            '業態・店舗
            apstrSelJikantai = apRequestDataMap.GetStr("idTimezoneSelectorKigyoGyotai")'企業業態リスト
            If apstrSelJikantai <> P_CON_JIKANTAI_EVERY Then
                aplngJikantaiKigyoCD       = CLng(Left(apstrSelJikantai,8))
                aplngJikantaiGyotaiCD      = CLng(Mid(apstrSelJikantai,9,4))
                aplngJikantaiShuturyokujun = CLng(Right(apstrSelJikantai,2))
            End If
        End If
    End If

    If apstrSourceId = "" Then
        '対象期間(SQL用)を取得
        Select Case aplngShiteiTani
        '年度
        Case P_CON_YEAR
            apstrTaishoubiFrom = apstrYearF
            apstrTaishoubiTo   = apstrYearT
        '月度
        Case P_CON_MONTH
            apstrTaishoubiFrom = apstrYearF & "/" & apstrMonthF
            apstrTaishoubiTo   = apstrYearT & "/" & apstrMonthT
        '日
        Case P_CON_DAY
            apstrTaishoubiFrom = apstrYearF & "/" & apstrMonthF & "/" & apstrDayF
            apstrTaishoubiTo   = apstrYearT & "/" & apstrMonthT & "/" & apstrDayT            
        End Select

        '対象日(FROM)と対象日(TO)が同じならば、単日指定
        If apstrTaishoubiFrom = apstrTaishoubiTo Then
            aplngShiteiHani = P_CON_TANJITU
        End If
        
        '単日指定ならば、対象日(TO)に対象日(FROM)の設定値を入れる
        If aplngShiteiHani = P_CON_TANJITU Then
            apstrTaishoubiTo = apstrTaishoubiFrom
        End If

        '対象期間(表示用)を取得
        Call asGetHiduke()
    End If

End Sub

Function afCommonAjaxMain()
'************************************************************************************
'*  関数名      : Function afCommonAjaxMain()
'*  機能概要    : メイン処理の共通化
'*  引数        : 無し
'*  戻り値　　  : 成功時:true / 失敗時:false
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************

    afCommonAjaxMain = False

    If apstrSourceId = "" Then
        '--------------------------------------------------------
        ' 参照期間対象ﾁｪｯｸ(管理者以外)
        '--------------------------------------------------------
        If apblnSanshoChkFlg = "True" Then
            If Trim(Session("ComType")) <> CON_ASPIT Then
                '参照日付を取得する企業の情報を取得
                If Not afGetSanshoKigyo() Then
                    Exit Function
                End If
                '企業ごとに参照日付を比較し、最も最近の参照日付を取得
                apintResult = afCompareSanshoKikan(agstrLogName, True, apstrSanshoNendo, apstrSanshoGatudo, apstrSanshoDay, apstrSanshoSysDate)
                Select Case apintResult
                Case SQL_SUCCESS
                    If Not afValidateTaishoKikan() Then
                        aplngResultCode = P_CON_RESULT_CODE_SANSHOUKIKAN_GAI
                        Exit Function
                    End If
                Case SQL_DATA_NONE
                Case SQL_NG
                    aplngResultCode = G_CON_RESULT_CODE_NG
                    Exit Function
                End Select
                If Not cfConnectDatabase Then
                    'DB接続エラー
                    aplngResultCode = G_CON_RESULT_CODE_NG
                    Exit Function
                End If
            End If
        End If

        '--------------------------------------------------------
        ' マスタ相違チェック
        '--------------------------------------------------------
        If Not apblnIsTenpo Then
            '売上マスタ相違チェック
            If Not afCheckUriageMst() Then
                Exit Function
            End If
            '出力内容が「合計のみ」のとき、相違ありならば、メッセージのみ表示
            If aplngShuturyokuNaiyou = P_CON_GOUKEI And Not apblnSougoukeiShuturyoku Then
                aplngResultCode = P_CON_RESULT_CODE_URIAGEKIHON_MST_SOUI_ARI
                Exit Function
            End If
            If apblnSougoukeiShuturyoku Then
                If aplngShuturyokuPattern = P_CON_JIKANTAI_BETU Then
                    '時間帯マスタ相違チェック
                    If Not afCheckJikantaiMst() Then
                        Exit Function
                    End If
                    '出力内容が「合計のみ」のとき、相違ありならば、メッセージのみ表示
                    If aplngShuturyokuNaiyou = P_CON_GOUKEI And Not apblnSougoukeiShuturyoku Then
                        aplngResultCode = P_CON_RESULT_CODE_JIKANTAI_MST_SOUI_ARI
                        Exit Function
                    End If
                End If
            End If
        End If
        
        '--------------------------------------------------------
        ' ワークテーブル内のデータ事前削除
        '--------------------------------------------------------
        If Not afDeleteWork_MeisaiSearch() Then
            Exit Function
        End If
        
        '--------------------------------------------------------
        ' 検索結果を全てワークテーブルに登録
        '--------------------------------------------------------
        If aplngShuturyokuPattern = P_CON_KOUMOKU_BETU Then
            'カテゴリ別
            '明細(※1/1単位(固定)でINSERT)
            If Not afInsertWork_MeisaiSearch_Koumokubetu() Then
                Exit Function
            End If
            '合計
            If Not afInsertWork_MeisaiSearch_Koumokubetu_Goukei() Then
                Exit Function
            End If
            '総合計
            If apblnSougoukeiShuturyoku Then
                If aplngShuturyokuKbn = P_CON_TENPO And aplngShuturyokuNaiyou <> P_CON_MEISAI Then
                    If Not afInsertWork_MeisaiSearch_Koumokubetu_Sougoukei() Then
                        Exit Function
                    End If
                End If
            End If
            '出力単位が1/1単位でなければ、出力単位を考慮してUPDATE
            If aplngShuturyokuTaniKyakusuu <> P_CON_KYAKUSUU_TANI_1 Or aplngShuturyokuTaniKingaku <> P_CON_KINGAKU_TANI_1 Then
                If Not afUpdateWork_MeisaiSearch_Koumokubetu() Then
                    Exit Function
                End If
            End If
        Else
            '時間帯別・時間別・客層別
            '明細
            If Not afInsertWork_MeisaiSearch() Then
                Exit Function
            End If
            '合計
            If Not afInsertWork_MeisaiSearch_Goukei() Then
                Exit Function
            End If
            '総合計
            If apblnSougoukeiShuturyoku Then
                If aplngShuturyokuKbn = P_CON_TENPO And aplngShuturyokuNaiyou <> P_CON_MEISAI Then
                    If Not afInsertWork_MeisaiSearch_Sougoukei() Then
                        Exit Function
                    End If
                End If
            End If
        End If
    End If

    afCommonAjaxMain = True

End Function

Function afGetTaishoubiAndTenkou(ByVal vTblNm)
'************************************************************************************
'*  関数名      : Function afGetTaishoubiAndTenkou()
'*  機能概要    : 対象日と天候を取得(SQL文の共通化)
'*  引数        : vTblNm：テーブル名
'*  戻り値      : 対象日と天候を取得するSQL文
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xSql

    If aplngShiteiTani = P_CON_DAY And aplngShiteiHani = P_CON_TANJITU Then
        xSql = xSql & ",?"
        xSql = xSql & "+CASE"
        xSql = xSql & " WHEN " & vTblNm & ".曜日区分 = 1 THEN ' (日) '"
        xSql = xSql & " WHEN " & vTblNm & ".曜日区分 = 2 THEN ' (月) '"
        xSql = xSql & " WHEN " & vTblNm & ".曜日区分 = 3 THEN ' (火) '"
        xSql = xSql & " WHEN " & vTblNm & ".曜日区分 = 4 THEN ' (水) '"
        xSql = xSql & " WHEN " & vTblNm & ".曜日区分 = 5 THEN ' (木) '"
        xSql = xSql & " WHEN " & vTblNm & ".曜日区分 = 6 THEN ' (金) '"
        xSql = xSql & " WHEN " & vTblNm & ".曜日区分 = 7 THEN ' (土) '"
        xSql = xSql & " END AS 対象日"
        xSql = xSql & ",CASE"
        xSql = xSql & " WHEN ISNULL(" & vTblNm & ".天候,0) = 0 THEN '未入力'"
        xSql = xSql & " WHEN ISNULL(" & vTblNm & ".天候,0) = 1 THEN '晴'"
        xSql = xSql & " WHEN ISNULL(" & vTblNm & ".天候,0) = 2 THEN '雲'"
        xSql = xSql & " WHEN ISNULL(" & vTblNm & ".天候,0) = 3 THEN '雨'"
        xSql = xSql & " WHEN ISNULL(" & vTblNm & ".天候,0) = 4 THEN '雪'"
        xSql = xSql & " WHEN ISNULL(" & vTblNm & ".天候,0) = 5 THEN 'その他'"
        xSql = xSql & " END AS 天候"
    Else
        xSql = xSql & ",? AS 対象日"
        xSql = xSql & ",0 AS 天候"
    End If

    afGetTaishoubiAndTenkou = xSql

End Function

Function afGetJissekiDataSubQuery(ByVal vTblNm)
'************************************************************************************
'*  関数名      : Function afGetJissekiDataSubQuery()
'*  機能概要    : 過去実績の参照に対応(SQL文の共通化)
'*  引数        : vTblNm：テーブル名
'*  戻り値      : 過去実績の参照に対応するSQL文
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xSql

    xSql = xSql & cfGetJissekiDataSubQuery(vTblNm,apstrTaishoubiFrom,apstrTaishoubiTo,aplngFcMode,aplngLogonKigyoCd,apstrLogonUserId,aplngTenpoKbn,cfIIf(aplngFcMode = G_CON_FC_MODE_NORMAL,aplngLogonKigyoCd,aplngKigyoSelector),cfIIf(aplngShuturyokuKbn <> P_CON_TENPO Or apstrTenpoSelectorCsv = "","0",apstrTenpoSelectorCsv),"",False) 

    afGetJissekiDataSubQuery = xSql

End Function

Function afJoinUriageMst()
'************************************************************************************
'*  関数名      : Function afJoinUriageMst()
'*  機能概要    : M_売上(業態)基本のJOIN(SQL文の共通化)
'*  引数        : 無し
'*  戻り値      : M_売上(業態)基本をJOINするSQL文
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xSql

	xSql = xSql & " INNER JOIN M_売上基本 WITH (NOLOCK)" 
	xSql = xSql & " ON M_売上基本.企業CD = M_店舗.企業CD" 
	xSql = xSql & " LEFT JOIN M_売上業態基本 WITH (NOLOCK)" 
	xSql = xSql & " ON M_売上業態基本.企業CD = M_店舗.企業CD" 
	xSql = xSql & " AND M_売上業態基本.業態CD = M_店舗.業態CD"

    afJoinUriageMst = xSql

End Function

Function afJoinKyakusouMst()
'************************************************************************************
'*  関数名      : Function afJoinKyakusouMst()
'*  機能概要    : M_客層のJOIN(SQL文の共通化)
'*  引数        : 無し
'*  戻り値      : M_客層をJOINするSQL文
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xSql

    xSql = xSql & " LEFT JOIN M_客層 WITH(NOLOCK)"
    xSql = xSql & " ON WK.企業CD = M_客層.企業CD"
    xSql = xSql & " AND WK.客層CD = M_客層.客層CD"

    afJoinKyakusouMst = xSql

End Function

Function afJoinChikuMst(ByRef rParameterList)
'************************************************************************************
'*  関数名      : Function afJoinChikuMst()
'*  機能概要    : M_地区のJOIN(SQL文の共通化)
'*  引数        : rParameterList：パラメータリスト
'*  戻り値      : M_地区をJOINするSQL文
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xSql

    If apstrChikuSelectorCsv = "0" Then
	    xSql = xSql & " LEFT JOIN M_地区 WITH(NOLOCK)"
    Else
        xSql = xSql & " INNER JOIN M_地区 WITH(NOLOCK)"
    End If
	xSql = xSql & "	ON M_地区.企業CD = M_店舗.企業CD"
	xSql = xSql & "	AND M_地区.地区CD = M_店舗.地区CD"
    If apstrChikuSelectorCsv <> "0" Then
		xSql = xSql & " AND RIGHT('0000000' + CONVERT(VARCHAR,M_地区.企業CD),8)+"
		xSql = xSql & "	    RIGHT('0000' + CONVERT(VARCHAR,M_地区.地区CD),4) IN (" & apstrChikuSelectorCsv & ")"
	End If

    afJoinChikuMst = xSql

End Function

Function afJoinGyotaiMst(ByRef rParameterList)
'************************************************************************************
'*  関数名      : Function afJoinGyotaiMst()
'*  機能概要    : M_業態のJOIN(SQL文の共通化)
'*  引数        : rParameterList：パラメータリスト
'*  戻り値      : M_業態をJOINするSQL文
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xSql

    If apblnIsTenpo Or apstrGyotaiSelectorCsv = "0" Then
	    xSql = xSql & " LEFT JOIN M_業態 WITH(NOLOCK)"
    Else
        xSql = xSql & " INNER JOIN M_業態 WITH(NOLOCK)"
    End If
	xSql = xSql & "	ON M_業態.企業CD = M_店舗.企業CD"
	xSql = xSql & "	AND M_業態.業態CD = M_店舗.業態CD"
    If Not apblnIsTenpo Then
        If apstrGyotaiSelectorCsv <> "0" Then
		    xSql = xSql & " AND RIGHT('0000000' + CONVERT(VARCHAR,M_業態.企業CD),8)+"
		    xSql = xSql & "	    RIGHT('0000' + CONVERT(VARCHAR,M_業態.業態CD),4) IN (" & apstrGyotaiSelectorCsv & ")"
	    End If
    End If

    afJoinGyotaiMst = xSql

End Function

Function afJoinTaishouTenpo(ByRef rParameterList)
'************************************************************************************
'*  関数名      : Function afJoinTaishouTenpo()
'*  機能概要    : 対象店舗のJOIN(SQL文の共通化)
'*  引数        : rParameterList：パラメータリスト
'*  戻り値      : 対象店舗をJOINするSQL文
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xSql

    xSql = xSql & " INNER JOIN (" & cfGetSelectedTenpoSubQuery_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, _
                                        cfIIf(aplngFcMode = G_CON_FC_MODE_NORMAL,aplngLogonKigyoCd,aplngKigyoSelector), cfIIf(apstrTenpoSelectorCsv = "","0",apstrTenpoSelectorCsv), rParameterList)
    xSql = xSql & "       ) AS WK_店舗"   
    xSql = xSql & " ON [WK_店舗].[企業CD] = [M_店舗].[企業CD]" 
    xSql = xSql & " AND [WK_店舗].[店舗CD] = [M_店舗].[店舗CD]"

    afJoinTaishouTenpo = xSql

End Function

Function afRefineKaishiShuuryou(ByVal vTblNm)
'************************************************************************************
'*  関数名      : Function afRefineKaishiShuuryou()
'*  機能概要    : M_売上(業態)基本の開始・終了時間による絞込(SQL文の共通化)
'*  引数        : vTblNm：テーブル名
'*  戻り値      : M_売上(業態)基本の開始・終了時間による絞込のSQL文
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xSql

    xSql = xSql & " AND (" 
    xSql = xSql & "     LEFT(ISNULL(M_売上業態基本.開始時間,M_売上基本.開始時間),2)+RIGHT(ISNULL(M_売上業態基本.開始時間,M_売上基本.開始時間),2)"
    xSql = xSql & "   < LEFT(ISNULL(M_売上業態基本.終了時間,M_売上基本.終了時間),2)+RIGHT(ISNULL(M_売上業態基本.終了時間,M_売上基本.終了時間),2)"
    xSql = xSql & "     AND RIGHT('00'+CONVERT(VARCHAR," & vTblNm & ".時間), 2)+RIGHT('00'+CONVERT(VARCHAR," & vTblNm & ".分), 2) >= LEFT(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),2)+RIGHT(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),2)"
    xSql = xSql & "     AND RIGHT('00'+CONVERT(VARCHAR," & vTblNm & ".時間), 2)+RIGHT('00'+CONVERT(VARCHAR," & vTblNm & ".分), 2) < LEFT(ISNULL(M_売上業態基本.終了時間, M_売上基本.終了時間),2)+RIGHT(ISNULL(M_売上業態基本.終了時間, M_売上基本.終了時間),2)"
    xSql = xSql & "     OR"
    xSql = xSql & "     LEFT(ISNULL(M_売上業態基本.開始時間,M_売上基本.開始時間),2)+RIGHT(ISNULL(M_売上業態基本.開始時間,M_売上基本.開始時間),2)"
    xSql = xSql & "   > LEFT(ISNULL(M_売上業態基本.終了時間,M_売上基本.終了時間),2)+RIGHT(ISNULL(M_売上業態基本.終了時間,M_売上基本.終了時間),2)"
    xSql = xSql & "     AND (" 
    xSql = xSql & "     RIGHT('00'+CONVERT(VARCHAR," & vTblNm & ".時間), 2)+RIGHT('00'+CONVERT(VARCHAR," & vTblNm & ".分), 2) >= LEFT(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),2)+RIGHT(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),2)"
    xSql = xSql & "     OR RIGHT('00'+CONVERT(VARCHAR," & vTblNm & ".時間), 2)+RIGHT('00'+CONVERT(VARCHAR," & vTblNm & ".分), 2) < LEFT(ISNULL(M_売上業態基本.終了時間, M_売上基本.終了時間),2)+RIGHT(ISNULL(M_売上業態基本.終了時間, M_売上基本.終了時間),2)"
    xSql = xSql & "     )"
    xSql = xSql & " )" 

    afRefineKaishiShuuryou = xSql

End Function

Function afInsertWorkKoumoku()
'************************************************************************************
'*  関数名      : Function afInsertWorkKoumoku()
'*  機能概要    : ワークのINSERT項目(SQL文の共通化)
'*  引数        : 無し
'*  戻り値      : ワークのINSERT項目のSQL文
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xSql

    xSql = xSql & " INSERT INTO SVA_時間別客層売上"
    xSql = xSql & "(SESSIONID"'1
    xSql = xSql & ",作成日時"'2
    xSql = xSql & ",サーバー名"'3
    xSql = xSql & ",企業CD"'4
    xSql = xSql & ",企業CDL"'5
    xSql = xSql & ",企業名称L"'6
    xSql = xSql & ",企業名称R"'7
    xSql = xSql & ",対象日"'8
    xSql = xSql & ",天候"'9
    xSql = xSql & ",上位CD"'10
    xSql = xSql & ",上位名称"'11
    xSql = xSql & ",店舗CD"'12
    xSql = xSql & ",店舗名称"'13
    xSql = xSql & ",タイトル"'14
    xSql = xSql & ",出力パターン_キー項目"'15
    xSql = xSql & ",出力パターン_明細名称"'16
    xSql = xSql & ",組数"'17
    xSql = xSql & ",組数構成比"'18
    xSql = xSql & ",客数"'19
    xSql = xSql & ",客数構成比"'20
    xSql = xSql & ",客単価"'21
    xSql = xSql & ",金額"'22
    xSql = xSql & ",金額構成比"'23
    xSql = xSql & ")"

    afInsertWorkKoumoku = xSql

End Function

Sub asGetFileName(ByRef rTblNm,ByRef rTblNmSub,ByRef rFldNm,ByVal vFlg)
'************************************************************************************
'*  関数名      : Sub asGetFileName()
'*  機能概要    : 検索条件によって使用ﾌｧｲﾙを変更する(SQL文の共通化)
'*  引数        : rTblNm(OUT)   ：テーブル名
'*              : rTblNmSub(OUT)：構成比取得のためのテーブル名
'*              : rFldNm(OUT)   ：項目名
'*              : vFlg(IN)      ：P_CON_DETAILS(明細),P_CON_TOTAL(合計),P_CON_GRAND_TOTAL(総合計)
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************

	If aplngShiteiTani = P_CON_DAY Then
		rTblNm = "A_日別時間別客層2017F"
        If aplngShuturyokuPattern = P_CON_KYAKUSOU_BETU Then
            rTblNmSub = "A_日別客層F"
        ElseIf aplngShuturyokuPattern = P_CON_KOUMOKU_BETU Then
            rTblNmSub = "A_日別売上F"
        Else
            rTblNmSub = "A_日別時間売上F"
        End If
	Else
		rTblNm = "A_月別時間別客層2017F"
        If aplngShuturyokuPattern = P_CON_KYAKUSOU_BETU Then
            rTblNmSub = "A_月別客層F"
        ElseIf aplngShuturyokuPattern = P_CON_KOUMOKU_BETU Then
            rTblNmSub = "A_月別売上F"
        Else
            rTblNmSub = "A_月別時間売上F"
        End If
	End If

    If vFlg <> P_CON_DETAILS Then
        If aplngShuturyokuPattern = P_CON_KOUMOKU_BETU Then
            rTblNm = "SVA_時間別客層売上_項目別"
        Else
            rTblNm = "SVA_時間別客層売上"
        End If 
    End If

    Select Case aplngShiteiTani
    Case P_CON_YEAR
        rFldNm    = "売上年度"
    Case P_CON_MONTH
        rFldNm    = "売上年月"
    Case P_CON_DAY
        rFldNm    = "売上日"
    End Select

End Sub

Function afSelectWorkKoumoku(ByRef rParameterList)
'************************************************************************************
'*  関数名      : Function afSelectWorkKoumoku()
'*  機能概要    : 明細のSELECT項目(SQL文の共通化)
'*  引数        : rParameterList：パラメータリスト
'*  戻り値      : 明細のSELECT項目のSQL文
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xSql
    Dim xTblNmSub

    If aplngShuturyokuPattern = P_CON_KOUMOKU_BETU Then
	    If aplngShiteiTani = P_CON_DAY Then
            xTblNmSub = "A_日別売上F"
	    Else
            xTblNmSub = "A_月別売上F"
	    End If
    Else
        xTblNmSub = "WK"
    End If

    xSql = xSql & " SELECT"
    xSql = xSql & " ? AS SESSIONID"'1
    xSql = xSql & ",? AS 作成日時"'2
    xSql = xSql & ",? AS サーバー名"'3
    xSql = xSql & ",WK.企業CD"'4
    xSql = xSql & ",? AS 企業CDL"'5
    xSql = xSql & ",'' AS 企業名称L"'6
    xSql = xSql & ",'' AS 企業名称R"'7
    xSql = xSql & afGetTaishoubiAndTenkou(xTblNmSub)'8,9
    If apblnIsTenpo Or aplngShuturyokuKbn = P_CON_TENPO Then
        xSql = xSql & ",0 AS 上位CD"'10
        xSql = xSql & ",'' AS 上位名称"'11
        xSql = xSql & ",WK.店舗CD"'12
        xSql = xSql & ",WK.店舗名称"'13
    Else
        If aplngShuturyokuKbn = P_CON_CHIKU Then
            xSql = xSql & ",WK.地区CD AS 上位CD"'10
            xSql = xSql & ",WK.地区名称 AS 上位名称"'11
        Else
            xSql = xSql & ",WK.業態CD AS 上位CD"'10
            xSql = xSql & ",WK.業態名称 AS 上位名称"'11
        End If
        If aplngShuturyokuNaiyou = P_CON_GOUKEI Then
            xSql = xSql & ",0 AS 店舗CD"'12
            xSql = xSql & ",'' AS 店舗名称"'13
        Else
            xSql = xSql & ",WK.店舗CD"'12
            xSql = xSql & ",WK.店舗名称"'13
        End If
    End If
    If aplngShuturyokuPattern <> P_CON_KOUMOKU_BETU Then
        If aplngShuturyokuPattern = P_CON_KYAKUSOU_BETU Then
            xSql = xSql & ",ISNULL(M_客層.客層名称,'') + '(' + CONVERT(VARCHAR, WK.客層CD) + ')' AS タイトル"'14
            xSql = xSql & ",RIGHT('00000000' + CONVERT(VARCHAR, WK.客層CD), 8)"
            xSql = xSql & " +RIGHT ('00' + CONVERT(VARCHAR,CASE WHEN WK.時間 - CONVERT(int,LEFT(WK.開始時間,2)) < 0" 
            xSql = xSql & "  THEN WK.時間 - CONVERT(int,LEFT(WK.開始時間,2)) + 24" 
            xSql = xSql & "  ELSE WK.時間 - CONVERT(int,LEFT(WK.開始時間,2)) END),2)" 
            xSql = xSql & " +RIGHT ('00' + CONVERT(VARCHAR, WK.分), 2) AS 出力パターン_キー項目"'15
            xSql = xSql & ",CONVERT(VARCHAR,WK.時間)+'時'+RIGHT('00' + CONVERT(VARCHAR, WK.分), 2)+'分台' AS 出力パターン_明細名称"'16
        Else
            If aplngShuturyokuPattern = P_CON_JIKANTAI_BETU Then
                xSql = xSql & ",WK.時間帯名称 AS タイトル"'14
                xSql = xSql & ",RIGHT('00'+CONVERT(VARCHAR, WK.出力順), 2)+RIGHT('00000000'+CONVERT(VARCHAR, WK.客層CD), 8) AS 出力パターン_キー項目"'15
            Else
                xSql = xSql & ",'('+?+'：'+?+'～'+?+'：'+?+')' AS タイトル"'14
                xSql = xSql & ",RIGHT('00000000'+CONVERT(VARCHAR, WK.客層CD), 8) AS 出力パターン_キー項目"'15
            End If
            xSql = xSql & ",CONVERT(VARCHAR,WK.客層CD)+'：'+ISNULL(M_客層.客層名称,'') AS 出力パターン_明細名称"'16
        End If
        xSql = xSql & ",WK.組数"'17
        xSql = xSql & "," & afCalculateKouseihi("合計組数","WK.組数") & " AS 組数構成比"'18
        xSql = xSql & ",WK.客数"'19
        xSql = xSql & "," & afCalculateKouseihi("合計客数","WK.客数") & " AS 客数構成比"'20
        xSql = xSql & ",CASE WHEN WK.客数 = 0 THEN 0 ELSE ROUND(WK.金額/WK.客数,0) END AS 客単価"'21
        xSql = xSql & ",WK.金額"'22
        xSql = xSql & "," & afCalculateKouseihi("合計金額","WK.金額") & " AS 金額構成比"'23
    End If
    Call rParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call rParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call rParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    Call rParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD, numeric(8, 0)
    Call rParameterList.AddVarchar(apstrTaishoubi, 100)         '対象日, varchar(100)
    If aplngShuturyokuPattern = P_CON_JIKAN_BETU Then
	    Call rParameterList.AddVarchar(apstrSelFromHour, 2)         '(FROM)時間, varchar(2)
	    Call rParameterList.AddVarchar(apstrSelFromMin, 2)          '(FROM)分, varchar(2)
	    Call rParameterList.AddVarchar(apstrSelToHour, 2)           '(TO)時間, varchar(2)
	    Call rParameterList.AddVarchar(apstrSelToMin, 2)            '(TO)分, varchar(2)
    End If

    afSelectWorkKoumoku = xSql

End Function

Function afSelectWorkKoumoku_Goukei(ByRef rParameterList)
'************************************************************************************
'*  関数名      : Function afSelectWorkKoumoku_Goukei()
'*  機能概要    : 合計・総合計のSELECT項目(SQL文の共通化)
'*  引数        : rParameterList：パラメータリスト
'*  戻り値      : 合計・総合計のSELECT項目のSQL文
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xSql

    xSql = xSql & " SELECT"
    xSql = xSql & " ? AS SESSIONID"'1
    xSql = xSql & ",? AS 作成日時"'2
    xSql = xSql & ",? AS サーバー名"'3
    xSql = xSql & ",WK.企業CD"'4
    xSql = xSql & ",企業CDL"'5
    xSql = xSql & ",NULL"'6
    xSql = xSql & ",NULL"'7
    xSql = xSql & ",対象日"'8
    xSql = xSql & ",天候"'9
    xSql = xSql & ",上位CD"'10
    xSql = xSql & ",上位名称"'11
    xSql = xSql & ",WK.店舗CD"'12
    xSql = xSql & ",店舗名称"'13
    xSql = xSql & ",タイトル"'14
    xSql = xSql & ",出力パターン_キー項目"'15
    xSql = xSql & ",出力パターン_明細名称"'16
    xSql = xSql & ",組数"'17
    xSql = xSql & "," & afCalculateKouseihi("合計組数","組数") & " AS 組数構成比"'18
    xSql = xSql & ",客数"'19
    xSql = xSql & "," & afCalculateKouseihi("合計客数","客数") & " AS 客数構成比"'20
    xSql = xSql & ",客単価"'21
    xSql = xSql & ",金額"'22
    xSql = xSql & "," & afCalculateKouseihi("合計金額","金額") & " AS 金額構成比"'23
    Call rParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call rParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call rParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)

    afSelectWorkKoumoku_Goukei = xSql

End Function

Function afJoinGoukeiForKouseihi(ByVal vTblNm,ByVal vFldNm,ByRef rParameterList,ByVal vFig)
'************************************************************************************
'*  関数名      : Function afJoinGoukeiForKouseihi()
'*  機能概要    : 構成比のための合計のJOIN(SQL文の共通化)
'*  引数        : vTblNm        ：テーブル名
'*              : vFldNm        ：項目名
'*              : rParameterList：パラメータリスト
'*              : vFlg          ：P_CON_DETAILS(明細),P_CON_TOTAL(合計)
'*  戻り値      : 構成比のための合計をJOINするSQL文
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xSql

    xSql = xSql & " LEFT JOIN (" 
    xSql = xSql & " SELECT "
    xSql = xSql & vTblNm & ".企業CD"
    If apblnIsTenpo Or aplngShuturyokuKbn = P_CON_TENPO Then
        xSql = xSql & ",M_店舗.店舗CD"
    Else
        If aplngShuturyokuKbn = P_CON_CHIKU Then
            xSql = xSql & ",M_店舗.地区CD"
        Else
            xSql = xSql & ",M_店舗.業態CD"
        End If
        If aplngShuturyokuNaiyou = P_CON_MEISAI Then
            xSql = xSql & ",M_店舗.店舗CD"
        End If
    End If
    If aplngShuturyokuPattern = P_CON_KYAKUSOU_BETU Then
        xSql = xSql & "," & vTblNm & ".客層CD"
        xSql = xSql & ",SUM(組数) AS 合計組数"
        xSql = xSql & ",SUM(客数) AS 合計客数"
        xSql = xSql & ",SUM(金額) AS 合計金額"
    Else
        xSql = xSql & ",SUM(" & afJudgeShuturyokuJikanKubun("O組数","S組数") & ") AS 合計組数"
        xSql = xSql & ",SUM(" & afJudgeShuturyokuJikanKubun("O客数","S客数") & ") AS 合計客数"
        xSql = xSql & ",SUM(" & afJudgeShuturyokuJikanKubun("O金額","S金額") & ") AS 合計金額"
    End If
    If aplngShuturyokuPattern = P_CON_JIKANTAI_BETU Then
	    If apstrSelJikantai = P_CON_JIKANTAI_EVERY Then 
            xSql = xSql & ",ISNULL(M_時間帯業態.出力順,M_時間帯.出力順) 出力順"
	    Else
	        If aplngJikantaiGyotaiCD = P_CON_GYOTAI_EVERY Or aplngJikantaiGyotaiCD = P_CON_DUMMY_GYOTAI Then
                xSql = xSql & ",M_時間帯.出力順"'企業設定
	        Else
	            xSql = xSql & ",M_時間帯業態.出力順"'業態設定
	        End If
	    End If
    End If
    xSql = xSql & " FROM "
    xSql = xSql & afGetJissekiDataSubQuery(vTblNm)    
    xSql = xSql & " INNER JOIN M_店舗 WITH (NOLOCK)" 
    xSql = xSql & " ON M_店舗.企業CD = " & vTblNm & ".企業CD" 
    xSql = xSql & " AND M_店舗.店舗CD = " & vTblNm & ".店舗CD" 
    If aplngShuturyokuPattern <> P_CON_KYAKUSOU_BETU Then
        xSql = xSql & afJoinUriageMst
    End If    
    If vFig = P_CON_DETAILS And aplngShuturyokuPattern = P_CON_JIKANTAI_BETU Then
        If Not apblnIsTenpo Then
            xSql = xSql & afJoinTaishouTenpo(rParameterList)
            If aplngShuturyokuKbn = P_CON_CHIKU Then
                xSql = xSql & afJoinChikuMst(rParameterList)
            End If
        End If
	    '※A_日(月)別時間別客層2017F取得の条件に合わせるため
        xSql = xSql & afJoinGyotaiMst(rParameterList)
    Else
        If Not apblnIsTenpo Then
            xSql = xSql & afJoinTaishouTenpo(rParameterList)
            If aplngShuturyokuKbn = P_CON_CHIKU Then
                xSql = xSql & afJoinChikuMst(rParameterList)
            ElseIf aplngShuturyokuKbn = P_CON_GYOTAI Then
                xSql = xSql & afJoinGyotaiMst(rParameterList)
            End If
        End If
    End If
    If aplngShuturyokuPattern = P_CON_JIKANTAI_BETU Then
        xSql = xSql & afRefineJikantai(vTblNm,rParameterList)
    End If
    xSql = xSql & afRefineTaishokikanAndTenpoLogin(vTblNm,vFldNm,rParameterList)
    If aplngShuturyokuPattern <> P_CON_KYAKUSOU_BETU Then
        xSql = xSql & afRefineKaishiShuuryou(vTblNm)
    End If
    If aplngShuturyokuPattern = P_CON_JIKAN_BETU Then
        xSql = xSql & afRefineJikan(rParameterList)
    End If
    xSql = xSql & " GROUP BY "
    xSql = xSql & vTblNm & ".企業CD"
    If apblnIsTenpo Or aplngShuturyokuKbn = P_CON_TENPO Then
        xSql = xSql & ",M_店舗.店舗CD"
    Else
        If aplngShuturyokuKbn = P_CON_CHIKU Then
            xSql = xSql & ",M_店舗.地区CD"
        Else
            xSql = xSql & ",M_店舗.業態CD"
        End If
        If aplngShuturyokuNaiyou = P_CON_MEISAI Then
            xSql = xSql & ",M_店舗.店舗CD"
        End If
    End If
    If aplngShuturyokuPattern = P_CON_KYAKUSOU_BETU Then
        xSql = xSql & "," & vTblNm & ".客層CD"
    End If
    If aplngShuturyokuPattern = P_CON_JIKANTAI_BETU Then
	    If apstrSelJikantai = P_CON_JIKANTAI_EVERY Then 
            xSql = xSql & ",ISNULL(M_時間帯業態.出力順,M_時間帯.出力順)"
	    Else
	        If aplngJikantaiGyotaiCD = P_CON_GYOTAI_EVERY Or aplngJikantaiGyotaiCD = P_CON_DUMMY_GYOTAI Then
                xSql = xSql & ",M_時間帯.出力順"'企業設定
	        Else
	            xSql = xSql & ",M_時間帯業態.出力順"'業態設定
	        End If
	    End If
    End If
    xSql = xSql & " ) " & vTblNm
    xSql = xSql & " ON WK.企業CD = " & vTblNm & ".企業CD" 
    If apblnIsTenpo Or aplngShuturyokuKbn = P_CON_TENPO Then
        xSql = xSql & " AND WK.店舗CD = " & vTblNm & ".店舗CD"
    Else
        If aplngShuturyokuKbn = P_CON_CHIKU Then
            If vFig = P_CON_DETAILS Then
                xSql = xSql & " AND WK.地区CD = " & vTblNm & ".地区CD"
            Else
                xSql = xSql & " AND WK.上位CD = " & vTblNm & ".地区CD"
            End If
        Else
            If vFig = P_CON_DETAILS Then
                xSql = xSql & " AND WK.業態CD = " & vTblNm & ".業態CD"
            Else
                xSql = xSql & " AND WK.上位CD = " & vTblNm & ".業態CD"
            End If
        End If
        If aplngShuturyokuNaiyou = P_CON_MEISAI Then
            xSql = xSql & " AND WK.店舗CD = " & vTblNm & ".店舗CD"
        End If
    End If
    If aplngShuturyokuPattern = P_CON_KYAKUSOU_BETU Then        
        If vFig = P_CON_DETAILS Then
            xSql = xSql & " AND WK.客層CD = " & vTblNm & ".客層CD"
        Else
            xSql = xSql & " AND CONVERT(int,WK.客層CD) = " & vTblNm & ".客層CD"
        End If
    End If
    If aplngShuturyokuPattern = P_CON_JIKANTAI_BETU Then        
        If vFig = P_CON_DETAILS Then
            xSql = xSql & " AND WK.出力順 = " & vTblNm & ".出力順"
        Else
            xSql = xSql & " AND CONVERT(int,LEFT(出力パターン_キー項目,2)) = " & vTblNm & ".出力順"
        End If
    End If

    afJoinGoukeiForKouseihi = xSql

End Function

Function afInsertWorkKoumoku_Koumokubetu()
'************************************************************************************
'*  関数名      : Function afInsertWorkKoumoku_Koumokubetu()
'*  機能概要    : ワークのINSERT項目(SQL文の共通化)
'*  引数        : 無し
'*  戻り値      : ワークのINSERT項目のSQL文
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xSql
    Dim xIdx

    xSql = xSql & " INSERT INTO SVA_時間別客層売上_項目別"
    xSql = xSql & "(SESSIONID"
    xSql = xSql & ",作成日時"
    xSql = xSql & ",サーバー名"
    xSql = xSql & ",企業CD"
    xSql = xSql & ",企業CDL"
    xSql = xSql & ",企業名称L"
    xSql = xSql & ",企業名称R"
    xSql = xSql & ",対象日"
    xSql = xSql & ",天候"
    xSql = xSql & ",上位CD"
    xSql = xSql & ",上位名称"
    xSql = xSql & ",店舗CD"
    xSql = xSql & ",店舗名称"
    xSql = xSql & ",項目CD"
    xSql = xSql & ",タイトル"
    xSql = xSql & ",客層CD"
    xSql = xSql & ",客層名称"
    xSql = xSql & ",開始時間"
    For xIdx = 0 To 24
        xSql = xSql & ",時間_" & xIdx & "_項目"
        xSql = xSql & ",時間_" & xIdx & "_構成比"
    Next
    xSql = xSql & ")"

    afInsertWorkKoumoku_Koumokubetu = xSql

End Function

Function afSelectWorkKoumoku_Koumokubetu(ByVal vFig)
'************************************************************************************
'*  関数名      : Function afSelectWorkKoumoku_Koumokubetu()
'*  機能概要    : 合計・総合計のSELECT項目(SQL文の共通化)
'*  引数        : vFig：P_CON_TOTAL(合計),P_CON_GRAND_TOTAL(総合計)
'*  戻り値      : 合計・総合計のSELECT項目のSQL文
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xSql
    Dim xIdx

    xSql = xSql & " SELECT"
    xSql = xSql & " SESSIONID"
    xSql = xSql & ",作成日時"
    xSql = xSql & ",サーバー名"
    xSql = xSql & ",WK.企業CD"
    xSql = xSql & ",企業CDL"
    xSql = xSql & ",企業名称L"
    xSql = xSql & ",企業名称R"
    xSql = xSql & ",対象日"
    xSql = xSql & ",WK.天候"
    xSql = xSql & ",上位CD"
    xSql = xSql & ",上位名称"
    xSql = xSql & ",WK.店舗CD"
    xSql = xSql & ",店舗名称"
    xSql = xSql & ",項目CD"    
    xSql = xSql & ",タイトル"
    xSql = xSql & ",客層CD"
    xSql = xSql & ",客層名称"
    xSql = xSql & ",開始時間"
    For xIdx = 0 To 24
        xSql = xSql & ",時間_" & xIdx & "_項目"    
        xSql = xSql & ",CASE"
        If vFig = P_CON_TOTAL Then
            xSql = xSql & " WHEN 項目CD = 19 THEN " & afCalculateKouseihi("合計組数","時間_" & xIdx & "_項目")
            xSql = xSql & " WHEN 項目CD = 29 THEN " & afCalculateKouseihi("合計客数","時間_" & xIdx & "_項目")
            xSql = xSql & " WHEN 項目CD = 39 THEN " & afCalculateKouseihi("合計金額","時間_" & xIdx & "_項目")
        Else
            xSql = xSql & " WHEN 項目CD = 1 OR 項目CD = 19 THEN " & afCalculateKouseihi("合計組数","時間_" & xIdx & "_項目")
            xSql = xSql & " WHEN 項目CD = 2 OR 項目CD = 29 THEN " & afCalculateKouseihi("合計客数","時間_" & xIdx & "_項目")
            xSql = xSql & " WHEN 項目CD = 3 OR 項目CD = 39 THEN " & afCalculateKouseihi("合計金額","時間_" & xIdx & "_項目")
        End If
        xSql = xSql & " END AS 時間_" & xIdx & "_構成比"
    Next

    afSelectWorkKoumoku_Koumokubetu = xSql

End Function

Function afRefineJikantaiMst(ByVal vMstNm,ByVal vTblNm)
'************************************************************************************
'*  関数名      : Function afRefineJikantaiMst()
'*  機能概要    : M_時間帯(業態)による絞込(SQL文の共通化)
'*  引数        : vMstNm：マスタ名
'*              : vTblNm：テーブル名
'*  戻り値      : M_時間帯(業態)による絞込のSQL文
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xSql

	xSql = xSql & " AND"
	xSql = xSql & " ("
	xSql = xSql & " " & vMstNm & ".開始時間 + " & vMstNm & ".開始分 / 60 < " & vMstNm & ".終了時間 + " & vMstNm & ".終了分 / 60" 
	xSql = xSql & "	AND " & vTblNm & ".時間 + " & vTblNm & ".分 / 60 >= " & vMstNm & ".開始時間 + " & vMstNm & ".開始分 / 60" 
	xSql = xSql & "	AND " & vTblNm & ".時間 + " & vTblNm & ".分 / 60 < " & vMstNm & ".終了時間 + " & vMstNm & ".終了分 / 60" 
	xSql = xSql & " OR"
	xSql = xSql & " " & vMstNm & ".開始時間 + " & vMstNm & ".開始分 / 60 > " & vMstNm & ".終了時間 + " & vMstNm & ".終了分 / 60" 
	xSql = xSql & "	AND (" & vTblNm & ".時間 + " & vTblNm & ".分 / 60 >= " & vMstNm & ".開始時間 + " & vMstNm & ".開始分 / 60" 
	xSql = xSql & "	OR   " & vTblNm & ".時間 + " & vTblNm & ".分 / 60 < " & vMstNm & ".終了時間 + " & vMstNm & ".終了分 / 60)" 
	xSql = xSql & " )" 

    afRefineJikantaiMst = xSql

End Function

Function afRefineTaishokikanAndTenpoLogin(ByVal vTblNm,ByVal vFldNm,ByRef rParameterList)
'************************************************************************************
'*  関数名      : Function afRefineTaishokikanAndTenpoLogin()
'*  機能概要    : 検索条件の『対象期間』による絞込と店舗ログオン時(SQL文の共通化)
'*  引数        : vTblNm        ：テーブル名
'*              : vFldNm        ：項目名
'*              : rParameterList：パラメータリスト
'*  戻り値      : 検索条件の『対象期間』による絞込と店舗ログオン時のSQL文
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xSql

	'検索条件の『対象期間』による絞込
	xSql = xSql & " WHERE " & vTblNm & "." & vFldNm & " BETWEEN ? AND ?"
	Call rParameterList.AddVarchar(apstrTaishoubiFrom, 20)          '対象日, varchar(20)
	Call rParameterList.AddVarchar(apstrTaishoubiTo, 20)            '対象日, varchar(20)

	'店舗ログオン時
	If apblnIsTenpo Then
	    xSql = xSql & " AND " & vTblNm & ".企業CD = ?"
	    xSql = xSql & " AND " & vTblNm & ".店舗CD = ?"
	    Call rParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD, numeric(8, 0)
	    Call rParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0)     '店舗CD, numeric(4, 0)
	End If

    afRefineTaishokikanAndTenpoLogin = xSql

End Function

Function afJoinGoukeiForKouseihi_Koumokubetu(ByVal vTblNm,ByVal vFldNm,ByRef rParameterList,ByVal vFlg)
'************************************************************************************
'*  関数名      : Function afJoinGoukeiForKouseihi_Koumokubetu()
'*  機能概要    : 構成比のための合計のJOIN(SQL文の共通化)
'*  引数        : vTblNm        ：テーブル名
'*              : vFldNm        ：項目名
'*              : rParameterList：パラメータリスト
'*              : vFlg          ：P_CON_DETAILS(明細),P_CON_TOTAL(合計)
'*  戻り値      : 構成比のための合計をJOINするSQL文
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xSql

    xSql = xSql & " LEFT JOIN ( "
    xSql = xSql & " SELECT "
    xSql = xSql & vTblNm & ".企業CD "
    If apblnIsTenpo Or aplngShuturyokuKbn = P_CON_TENPO Then
        xSql = xSql & ",M_店舗.店舗CD"
    Else
        If aplngShuturyokuKbn = P_CON_CHIKU Then
            xSql = xSql & ",M_店舗.地区CD"
        Else
            xSql = xSql & ",M_店舗.業態CD"
        End If
        If aplngShuturyokuNaiyou = P_CON_MEISAI Then
            xSql = xSql & ",M_店舗.店舗CD"
        End If
    End If
    If aplngShiteiTani = P_CON_DAY And aplngShiteiHani = P_CON_TANJITU Then
        xSql = xSql & "," & vTblNm & ".天候"
        xSql = xSql & "," & vTblNm & ".曜日区分"
    End If
    xSql = xSql & ",SUM(" & vTblNm & ".組数) AS 合計組数"
    xSql = xSql & ",SUM(" & vTblNm & ".客数) AS 合計客数"
    xSql = xSql & ",SUM(" & vTblNm & ".純売上) AS 合計金額"
    xSql = xSql & " FROM "
    xSql = xSql & afGetJissekiDataSubQuery(vTblNm)
    xSql = xSql & " INNER JOIN M_店舗 WITH(NOLOCK)"
    xSql = xSql & " ON M_店舗.企業CD = " & vTblNm & ".企業CD"
    xSql = xSql & " AND M_店舗.店舗CD = " & vTblNm & ".店舗CD"
    xSql = xSql & afJoinTaishouTenpo(rParameterList)
    xSql = xSql & afRefineTaishokikanAndTenpoLogin(vTblNm,vFldNm,rParameterList)
    xSql = xSql & " GROUP BY "
    xSql = xSql & vTblNm & ".企業CD "
    If apblnIsTenpo Or aplngShuturyokuKbn = P_CON_TENPO Then
        xSql = xSql & ",M_店舗.店舗CD"
    Else
        If aplngShuturyokuKbn = P_CON_CHIKU Then
            xSql = xSql & ",M_店舗.地区CD"
        Else
            xSql = xSql & ",M_店舗.業態CD"
        End If
        If aplngShuturyokuNaiyou = P_CON_MEISAI Then
            xSql = xSql & ",M_店舗.店舗CD"
        End If
    End If
    If aplngShiteiTani = P_CON_DAY And aplngShiteiHani = P_CON_TANJITU Then
        xSql = xSql & "," & vTblNm & ".天候"
        xSql = xSql & "," & vTblNm & ".曜日区分"
    End If
    xSql = xSql & " ) " & vTblNm
    xSql = xSql & " ON WK.企業CD = " & vTblNm & ".企業CD"
    If apblnIsTenpo Or aplngShuturyokuKbn = P_CON_TENPO Then
        xSql = xSql & " AND WK.店舗CD = " & vTblNm & ".店舗CD"
    Else
        If aplngShuturyokuKbn = P_CON_CHIKU Then
            If vFlg = P_CON_DETAILS Then
                xSql = xSql & " AND WK.地区CD = " & vTblNm & ".地区CD"
            Else
                xSql = xSql & " AND WK.上位CD = " & vTblNm & ".地区CD"
            End If
        Else
            If vFlg = P_CON_DETAILS Then
                xSql = xSql & " AND WK.業態CD = " & vTblNm & ".業態CD"
            Else
                xSql = xSql & " AND WK.上位CD = " & vTblNm & ".業態CD"
            End If
        End If
        If aplngShuturyokuNaiyou = P_CON_MEISAI Then
            xSql = xSql & " AND WK.店舗CD = " & vTblNm & ".店舗CD"
        End If
    End If

    afJoinGoukeiForKouseihi_Koumokubetu = xSql

End Function

Function afJudgeShuturyokuJikanKubun(ByVal vFldNm1,ByVal vFldNm2)
'************************************************************************************
'*  関数名      : Function afJudgeShuturyokuJikanKubun()
'*  機能概要    : 出力時間区分の条件(SQL文の共通化)
'*  引数        : vFldNm1：項目名1
'*              : vFldNm2：項目名2
'*  戻り値      : 出力時間区分の条件のSQL文
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xSql

    xSql = "CASE WHEN ISNULL(M_売上業態基本.出力時間区分, M_売上基本.出力時間区分) = 1 THEN " & vFldNm1 & " ELSE " & vFldNm2 & " END"

    afJudgeShuturyokuJikanKubun = xSql

End Function

Function afCalculateKouseihi(ByVal vFldNm1,ByVal vFldNm2)
'************************************************************************************
'*  関数名      : Function afCalculateKouseihi()
'*  機能概要    : 構成比算出(SQL文の共通化)
'*  引数        : vFldNm1：項目名1
'*              : vFldNm2：項目名2
'*  戻り値      : 構成比算出のSQL文
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xSql

    xSql = "CASE WHEN ISNULL(" & vFldNm1 & ",0) = 0 THEN 0 ELSE ROUND((" & vFldNm2 & "/" & vFldNm1 & ")*100,1) END"

    afCalculateKouseihi = xSql

End Function

Function afRefineJikantai(ByVal vTblNm,ByRef rParameterList)
'************************************************************************************
'*  関数名      : Function afRefineJikantai()
'*  機能概要    : 時間帯絞込(SQL文の共通化)
'*  引数        : vTblNm        ：テーブル名
'*              : rParameterList：パラメータリスト
'*  戻り値      : 時間帯絞込のSQL文
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xSql

	If apstrSelJikantai = P_CON_JIKANTAI_EVERY Then 
	    xSql = xSql & " INNER JOIN M_時間帯 WITH(NOLOCK)" 
	    xSql = xSql & " ON M_時間帯.企業CD = M_店舗.企業CD" 
        xSql = xSql & afRefineJikantaiMst("M_時間帯",vTblNm)
	    xSql = xSql & " LEFT JOIN M_時間帯業態 WITH(NOLOCK)"
	    xSql = xSql & " ON M_時間帯業態.企業CD = M_店舗.企業CD" 
	    xSql = xSql & " AND M_時間帯業態.業態CD = M_店舗.業態CD"
        xSql = xSql & afRefineJikantaiMst("M_時間帯業態",vTblNm)
	Else
	    If aplngJikantaiGyotaiCD = P_CON_GYOTAI_EVERY Or aplngJikantaiGyotaiCD = P_CON_DUMMY_GYOTAI Then
	        '企業設定
	        xSql = xSql & " INNER JOIN M_時間帯 WITH(NOLOCK)" 
	        xSql = xSql & " ON M_時間帯.企業CD = M_店舗.企業CD" 
            xSql = xSql & afRefineJikantaiMst("M_時間帯",vTblNm)
	        xSql = xSql & " AND M_時間帯.企業CD = ?"
	        xSql = xSql & " AND M_時間帯.出力順 = ?"
	        Call rParameterList.AddNumeric(aplngJikantaiKigyoCD, 8, 0)           '企業CD, numeric(8, 0)
	        Call rParameterList.AddNumeric(aplngJikantaiShuturyokujun, 2, 0)     '出力順, numeric(2, 0)
	    Else
	        '業態設定
	        xSql = xSql & " INNER JOIN M_時間帯業態 WITH(NOLOCK)"
	        xSql = xSql & " ON M_時間帯業態.企業CD = M_店舗.企業CD" 
	        xSql = xSql & " AND M_時間帯業態.業態CD = M_店舗.業態CD"
            xSql = xSql & afRefineJikantaiMst("M_時間帯業態",vTblNm)
	        xSql = xSql & " AND M_時間帯業態.企業CD = ?"
	        xSql = xSql & " AND M_時間帯業態.業態CD = ?"
	        xSql = xSql & " AND M_時間帯業態.出力順 = ?"
	        Call rParameterList.AddNumeric(aplngJikantaiKigyoCD, 8, 0)           '企業CD, numeric(8, 0)
	        Call rParameterList.AddNumeric(aplngJikantaiGyotaiCD, 4, 0)          '業態CD, numeric(4, 0)
	        Call rParameterList.AddNumeric(aplngJikantaiShuturyokujun, 2, 0)     '出力順, numeric(2, 0)
	    End If
	End If

    afRefineJikantai = xSql

End Function

Function afRefineJikan(ByRef rParameterList)
'************************************************************************************
'*  関数名      : Function afRefineJikan()
'*  機能概要    : 時間絞込(SQL文の共通化)
'*  引数        : rParameterList：パラメータリスト
'*  戻り値      : 時間絞込のSQL文
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xSql
	Dim xstrKaishiJikan
	Dim xstrShuuryouJikan
	xstrKaishiJikan   = apstrSelFromHour & apstrSelFromMin
	xstrShuuryouJikan = apstrSelToHour & apstrSelToMin

	If xstrKaishiJikan < xstrShuuryouJikan Then
	    xSql = xSql & "     AND" 
	    xSql = xSql & "     RIGHT ('00' + CONVERT(VARCHAR,時間), 2) +" 
	    xSql = xSql & "     RIGHT ('00' + CONVERT(VARCHAR,分), 2) >= ?" 
	    xSql = xSql & "     AND" 
	    xSql = xSql & "     RIGHT ('00' + CONVERT(VARCHAR,時間), 2) +" 
	    xSql = xSql & "     RIGHT ('00' + CONVERT(VARCHAR,分), 2) < ?"
	    Call rParameterList.AddVarchar(xstrKaishiJikan, 4)          '開始時間, varchar(4)
	    Call rParameterList.AddVarchar(xstrShuuryouJikan, 4)        '終了時間, varchar(4)
	ElseIf xstrKaishiJikan > xstrShuuryouJikan Then
	    xSql = xSql & "     AND (" 
	    xSql = xSql & "     RIGHT ('00' + CONVERT(VARCHAR,時間), 2) +" 
	    xSql = xSql & "     RIGHT ('00' + CONVERT(VARCHAR,分), 2) >= ?" 
	    xSql = xSql & "     OR" 
	    xSql = xSql & "     RIGHT ('00' + CONVERT(VARCHAR,時間), 2) +" 
	    xSql = xSql & "     RIGHT ('00' + CONVERT(VARCHAR,分), 2) < ?)"
	    Call rParameterList.AddVarchar(xstrKaishiJikan, 4)          '開始時間, varchar(4)
	    Call rParameterList.AddVarchar(xstrShuuryouJikan, 4)        '終了時間, varchar(4)
	End If

    afRefineJikan = xSql

End Function
%>
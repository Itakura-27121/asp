<!-- meisai_ajax_update_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : meisai_ajax_update_vbs.asp
'*  機能概要    : 画面内共通関数
'*  備考        : 
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************

function afUpdWkData()
'************************************************************************
'*	ファイル名	: Sub afUpdWkData
'*	版数		: 001
'*	機能概要	: ワーク更新
'*	備考		:
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt
Dim xIdx
Dim xHachujikan0
Dim xHachujikan1
Dim xHachujikan2
Dim xHachujikan3
Dim xHachujikan4
Dim xHachujikan5
Dim xHachujikan6

	afUpdWkData = False

	on error resume next

	for xIdx = 0 to ubound(aparrUpdateFlag)
	
		if cint(aparrUpdateFlag(xIdx)) = 1 then

			xHachujikan0 = ""
			xHachujikan1 = ""
			xHachujikan2 = ""
			xHachujikan3 = ""
			xHachujikan4 = ""
			xHachujikan5 = ""
			xHachujikan6 = ""

			if ubound(aparrHachujikan0) = -1 then
				if (request("strHachujikan0Csv")) <> "" then
					if cint(left (request("strHachujikan0Csv"),2)) >= 24 then
						xHachujikan0 = right("00" & cstr(cint(left (request("strHachujikan0Csv"),2)) -24),2) & right(request("strHachujikan0Csv"),3)
					else
						xHachujikan0 = request("strHachujikan0Csv")
					end if
				end if
				if (request("strHachujikan1Csv")) <> "" then
					if cint(left (request("strHachujikan1Csv"),2)) >= 24 then
						xHachujikan1 = right("00" & cstr(cint(left (request("strHachujikan1Csv"),2)) -24),2) & right(request("strHachujikan1Csv"),3)
					else
						xHachujikan1 = request("strHachujikan1Csv")
					end if
				end if
				if (request("strHachujikan2Csv")) <> "" then
					if cint(left (request("strHachujikan2Csv"),2)) >= 24 then
						xHachujikan2 = right("00" & cstr(cint(left (request("strHachujikan2Csv"),2)) -24),2) & right(request("strHachujikan2Csv"),3)
					else
						xHachujikan2 = request("strHachujikan2Csv")
					end if
				end if
				if (request("strHachujikan3Csv")) <> "" then
					if cint(left (request("strHachujikan3Csv"),2)) >= 24 then
						xHachujikan3 = right("00" & cstr(cint(left (request("strHachujikan3Csv"),2)) -24),2) & right(request("strHachujikan3Csv"),3)
					else
						xHachujikan3= request("strHachujikan3Csv")
					end if
				end if
				if (request("strHachujikan4Csv")) <> "" then
					if cint(left (request("strHachujikan4Csv"),2)) >= 24 then
						xHachujikan4 = right("00" & cstr(cint(left (request("strHachujikan4Csv"),2)) -24),2) & right(request("strHachujikan4Csv"),3)
					else
						xHachujikan4 = request("strHachujikan4Csv")
					end if
				end if
				if (request("strHachujikan5Csv")) <> "" then
					if cint(left (request("strHachujikan5Csv"),2)) >= 24 then
						xHachujikan5 = right("00" & cstr(cint(left (request("strHachujikan5Csv"),2)) -24),2) & right(request("strHachujikan5Csv"),3)
					else
						xHachujikan5 = request("strHachujikan5Csv")
					end if
				end if
				if (request("strHachujikan6Csv")) <> "" then
					if cint(left (request("strHachujikan6Csv"),2)) >= 24 then
						xHachujikan6 = right("00" & cstr(cint(left (request("strHachujikan6Csv"),2)) -24),2) & right(request("strHachujikan6Csv"),3)
					else
						xHachujikan6 = request("strHachujikan6Csv")
					end if
				end if
			else

				if (aparrHachujikan0(xIdx)) <> "" then
					if cint(left (aparrHachujikan0(xIdx),2)) >= 24 then
						xHachujikan0 = right("00" & cstr(cint(left (aparrHachujikan0(xIdx),2)) -24),2) & right(aparrHachujikan0(xIdx),3)
					else
						xHachujikan0 = aparrHachujikan0(xIdx)
					end if
				end if
				if (aparrHachujikan1(xIdx)) <> "" then
					if cint(left (aparrHachujikan1(xIdx),2)) >= 24 then
						xHachujikan1 = right("00" & cstr(cint(left (aparrHachujikan1(xIdx),2)) -24),2) & right(aparrHachujikan1(xIdx),3)
					else
						xHachujikan1 = aparrHachujikan1(xIdx)
					end if
				end if
				if (aparrHachujikan2(xIdx)) <> "" then
					if cint(left (aparrHachujikan2(xIdx),2)) >= 24 then
						xHachujikan2 = right("00" & cstr(cint(left (aparrHachujikan2(xIdx),2)) -24),2) & right(aparrHachujikan2(xIdx),3)
					else
						xHachujikan2 = aparrHachujikan2(xIdx)
					end if
				end if
				if (aparrHachujikan3(xIdx)) <> "" then
					if cint(left (aparrHachujikan3(xIdx),2)) >= 24 then
						xHachujikan3 = right("00" & cstr(cint(left (aparrHachujikan3(xIdx),2)) -24),2) & right(aparrHachujikan3(xIdx),3)
					else
						xHachujikan3= aparrHachujikan3(xIdx)
					end if
				end if
				if (aparrHachujikan4(xIdx)) <> "" then
					if cint(left (aparrHachujikan4(xIdx),2)) >= 24 then
						xHachujikan4 = right("00" & cstr(cint(left (aparrHachujikan4(xIdx),2)) -24),2) & right(aparrHachujikan4(xIdx),3)
					else
						xHachujikan4 = aparrHachujikan4(xIdx)
					end if
				end if
				if (aparrHachujikan5(xIdx)) <> "" then
					if cint(left (aparrHachujikan5(xIdx),2)) >= 24 then
						xHachujikan5 = right("00" & cstr(cint(left (aparrHachujikan5(xIdx),2)) -24),2) & right(aparrHachujikan5(xIdx),3)
					else
						xHachujikan5 = aparrHachujikan5(xIdx)
					end if
				end if
				if (aparrHachujikan6(xIdx)) <> "" then
					if cint(left (aparrHachujikan6(xIdx),2)) >= 24 then
						xHachujikan6 = right("00" & cstr(cint(left (aparrHachujikan6(xIdx),2)) -24),2) & right(aparrHachujikan6(xIdx),3)
					else
						xHachujikan6 = aparrHachujikan6(xIdx)
					end if
				end if
			end if

		
			Set xParameterList = New ParameterList
	
			xSql = ""
			xSql = xSql & "UPDATE WTM_営業所間取引設定 "
			xSql = xSql & "SET "
			xSql = xSql & " 取引設定フラグ = ?"
			Call xParameterList.AddNumeric(aparrTorihikiSettei(xIdx), 1, 0)
			xSql = xSql & ",送信方法区分 = ?"
			Call xParameterList.AddNumeric(aparrSoshinhoho(xIdx), 1, 0)
			
			If apintSetteiTaisyoKbn = P_CON_SHORI_MODE_HACHU Then
			'◆設定対象 自社⇒発注先仕入先
				xSql = xSql & ",日曜納品リードタイム = ?"
				Call xParameterList.AddNumeric(aparrHachubi0(xIdx), 1, 0)
				xSql = xSql & ",月曜納品リードタイム = ?"
				Call xParameterList.AddNumeric(aparrHachubi1(xIdx), 1, 0)
				xSql = xSql & ",火曜納品リードタイム = ?"
				Call xParameterList.AddNumeric(aparrHachubi2(xIdx), 1, 0)
				xSql = xSql & ",水曜納品リードタイム = ?"
				Call xParameterList.AddNumeric(aparrHachubi3(xIdx), 1, 0)
				xSql = xSql & ",木曜納品リードタイム = ?"
				Call xParameterList.AddNumeric(aparrHachubi4(xIdx), 1, 0)
				xSql = xSql & ",金曜納品リードタイム = ?"
				Call xParameterList.AddNumeric(aparrHachubi5(xIdx), 1, 0)
				xSql = xSql & ",土曜納品リードタイム = ?"
				Call xParameterList.AddNumeric(aparrHachubi6(xIdx), 1, 0)
				xSql = xSql & ",日曜発注締時間 = ?"
				Call xParameterList.AddVarchar(xHachujikan0, 5)
				xSql = xSql & ",月曜発注締時間 = ?"
				Call xParameterList.AddVarchar(xHachujikan1, 5)
				xSql = xSql & ",火曜発注締時間 = ?"
				Call xParameterList.AddVarchar(xHachujikan2, 5)
				xSql = xSql & ",水曜発注締時間 = ?"
				Call xParameterList.AddVarchar(xHachujikan3, 5)
				xSql = xSql & ",木曜発注締時間 = ?"
				Call xParameterList.AddVarchar(xHachujikan4, 5)
				xSql = xSql & ",金曜発注締時間 = ?"
				Call xParameterList.AddVarchar(xHachujikan5, 5)
				xSql = xSql & ",土曜発注締時間 = ?"
				Call xParameterList.AddVarchar(xHachujikan6, 5)
				xSql = xSql & ",祝日受注配送フラグ = ?"
				Call xParameterList.AddNumeric(aparrSyukujituHachuNohin(xIdx), 1, 0)
			end if
			
			xSql = xSql & ",取引設定変更フラグ = 1"
			xSql = xSql & " "
			xSql = xSql & " WHERE SESSIONID = ?"
			Call xParameterList.AddVarchar(apstrSessionId, 20)			'ｾｯｼｮﾝID
			xSql = xSql & "   AND 作成日時 = ?"
			Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
			xSql = xSql & "   AND 行番号 = ?"
			Call xParameterList.AddNumeric(aparrGyoNo(xIdx), 4, 0)		'行番号
			
			
			'SQL実行
			If xSql <> "" Then
				If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afUpdWkData(meisai_ajax_update_vbs.asp)", apstrLogName, apblnConst_DebugMode)) Then
					Set xParameterList = Nothing
		        	xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
					Exit Function
				End If
			End If
	
		end if
	
		Set xParameterList = Nothing
		
	next
		
	afUpdWkData = true
end function

function afUpdWkDataKihonSettei()
'************************************************************************
'*	ファイル名	: Sub afUpdWkDataKihonSettei
'*	版数		: 001
'*	機能概要	: ワーク更新(基本発注先)
'*	備考		:
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt

	afUpdWkDataKihonSettei = False

	on error resume next
	
	Set xParameterList = New ParameterList

	
	xSql = ""
	xSql = xSql & "UPDATE WTM_営業所間取引設定 "
	xSql = xSql & "SET "
	xSql = xSql & " 基本発注先変更フラグ = 1 "
	select case aplngKihonUpdKubun
	case 1,2
	'設定のみ、解除＆設定
		xSql = xSql & ",基本発注先営業所CD = ?"	
		Call xParameterList.AddNumeric(aplngKihonUpdEigyosyoCD, 4, 0)	'基本発注先営業所CD
		xSql = xSql & ",基本発注先営業所名 = ?"
		Call xParameterList.AddVarchar(apstrKihonUpdEigyosyoMei, 50)	'基本発注先設定営業所名
	case 3
	'解除のみ
		xSql = xSql & ",基本発注先営業所CD = null"	
		xSql = xSql & ",基本発注先営業所名 = null"
	end select
	
	xSql = xSql & " WHERE SESSIONID = ?"
	Call xParameterList.AddVarchar(apstrSessionId, 20)				'ｾｯｼｮﾝID
	xSql = xSql & "   AND 作成日時 = ?"
	Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)		'作成日時
	xSql = xSql & "   AND 取引仕入先CD = ?"
	Call xParameterList.AddNumeric(aplngKihonUpdShiiresakiCD, 8, 0)	'対象仕入先CD
	
	
	'SQL実行
	If xSql <> "" Then
		If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afUpdWkDataKihonSettei(meisai_ajax_update_vbs.asp)", apstrLogName, apblnConst_DebugMode)) Then
			Set xParameterList = Nothing
        	xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
			Exit Function
		End If
	End If

	Set xParameterList = Nothing
		
	afUpdWkDataKihonSettei = true
end function

'************************************************************************
'*  関数名      : afChkTorihikiSetteiOtherDataExists
'*  機能概要    : 他ユーザ[取引設定]更新チェック
'*  引数        : 
'*  戻り値      : 
'*  備考        : 
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
Function afChkTorihikiSetteiOtherDataExists()
    Dim xSql
	Dim xParameterList

    afChkTorihikiSetteiOtherDataExists = False
    
    on error resume next

	Set xParameterList = New ParameterList
	
	xSql = ""
	
	If apintSetteiTaisyoKbn = P_CON_SHORI_MODE_HACHU Then
	'◆設定対象 自社⇒発注先仕入先
		xSql = xSql & " SELECT WTM_営業所間取引設定.取引仕入先CD "
		xSql = xSql & " FROM "
		xSql = xSql & "   WTM_営業所間取引設定 "
		xSql = xSql & "   LEFT JOIN M_仕入先発注_営業所関連 "
		xSql = xSql & "   ON M_仕入先発注_営業所関連.発注元仕入先CD = ? "
	    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '仕入先CD
		xSql = xSql & "   AND M_仕入先発注_営業所関連.発注元営業所CD = ? "
	    Call xParameterList.AddNumeric(session("wk_brccd"), 3, 0)  	'営業所CD		
		xSql = xSql & "   AND WTM_営業所間取引設定.取引仕入先CD = M_仕入先発注_営業所関連.発注先仕入先CD "
		xSql = xSql & "   AND WTM_営業所間取引設定.取引営業所CD = M_仕入先発注_営業所関連.発注先営業所CD "
		xSql = xSql & "   LEFT JOIN M_仕入先発注_締設定 "
		xSql = xSql & "   ON M_仕入先発注_締設定.発注元仕入先CD = ? "
	    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '仕入先CD
		xSql = xSql & "   AND M_仕入先発注_締設定.発注元営業所CD = ? "
	    Call xParameterList.AddNumeric(session("wk_brccd"), 3, 0)   '営業所CD	
		xSql = xSql & "   AND WTM_営業所間取引設定.取引仕入先CD = M_仕入先発注_締設定.発注先仕入先CD "
		xSql = xSql & "   AND WTM_営業所間取引設定.取引営業所CD = M_仕入先発注_締設定.発注先営業所CD "
		xSql = xSql & "   LEFT JOIN M_仕入先発注_発注書送信方法 "
		xSql = xSql & "   ON M_仕入先発注_発注書送信方法.発注元仕入先CD = ? "
	    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '仕入先CD
		xSql = xSql & "   AND M_仕入先発注_発注書送信方法.発注元営業所CD = ? "
	    Call xParameterList.AddNumeric(session("wk_brccd"), 3, 0)   '営業所CD	
		xSql = xSql & "   AND WTM_営業所間取引設定.取引仕入先CD = M_仕入先発注_発注書送信方法.発注先仕入先CD "
		xSql = xSql & "   AND WTM_営業所間取引設定.取引営業所CD = M_仕入先発注_発注書送信方法.発注先営業所CD "
		xSql = xSql & " WHERE "
		xSql = xSql & "   SESSIONID = ?"
		Call xParameterList.AddVarchar(apstrSessionId, 20)			'ｾｯｼｮﾝID
		xSql = xSql & "   AND 作成日時 = ?"
		Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
		xSql = xSql & "   AND 取引設定変更フラグ = 1 "
		xSql = xSql & "   AND (M_仕入先発注_営業所関連.更新日付>? "
		Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
		xSql = xSql & " 		OR "
		xSql = xSql & " 		M_仕入先発注_締設定.更新日付>? "
		Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
		xSql = xSql & " 		OR "
		xSql = xSql & " 		M_仕入先発注_発注書送信方法.更新日付>? "
		Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
		xSql = xSql & "       ) "
	else
	'◆設定対象 発注元仕入先⇒自社
		xSql = xSql & " SELECT WTM_営業所間取引設定.取引仕入先CD "
		xSql = xSql & " FROM "
		xSql = xSql & "   WTM_営業所間取引設定 "
		xSql = xSql & "   LEFT JOIN M_仕入先発注_営業所関連 "
		xSql = xSql & "   ON M_仕入先発注_営業所関連.発注先仕入先CD = ? "
	    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '仕入先CD
		xSql = xSql & "   AND M_仕入先発注_営業所関連.発注先営業所CD = ? "
	    Call xParameterList.AddNumeric(session("wk_brccd"), 3, 0)  	'営業所CD		
		xSql = xSql & "   AND WTM_営業所間取引設定.取引仕入先CD = M_仕入先発注_営業所関連.発注元仕入先CD "
		xSql = xSql & "   AND WTM_営業所間取引設定.取引営業所CD = M_仕入先発注_営業所関連.発注元営業所CD "
		xSql = xSql & "   LEFT JOIN M_仕入先発注_受注確定書送信方法 "
		xSql = xSql & "   ON M_仕入先発注_受注確定書送信方法.発注先仕入先CD = ? "
	    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '仕入先CD
		xSql = xSql & "   AND M_仕入先発注_受注確定書送信方法.発注先営業所CD = ? "
	    Call xParameterList.AddNumeric(session("wk_brccd"), 3, 0)   '営業所CD	
		xSql = xSql & "   AND WTM_営業所間取引設定.取引仕入先CD = M_仕入先発注_受注確定書送信方法.発注元企業CD "
		xSql = xSql & "   AND WTM_営業所間取引設定.取引営業所CD = M_仕入先発注_受注確定書送信方法.発注元店舗CD "
		xSql = xSql & " WHERE "
		xSql = xSql & "   SESSIONID = ?"
		Call xParameterList.AddVarchar(apstrSessionId, 20)			'ｾｯｼｮﾝID
		xSql = xSql & "   AND 作成日時 = ?"
		Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
		xSql = xSql & "   AND 取引設定変更フラグ = 1 "
		xSql = xSql & "   AND (M_仕入先発注_営業所関連.更新日付>? "
		Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
		xSql = xSql & " 		OR "
		xSql = xSql & " 		M_仕入先発注_受注確定書送信方法.更新日付>? "
		Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
		xSql = xSql & "       ) "	
	end if
	
	Select Case cfIsExistData_Param(xSql, xParameterList, "afChkTorihikiSetteiOtherDataExists(meisai_ajax_update_vbs.asp)apintSetteiTaisyoKbn:" & apintSetteiTaisyoKbn, Request("strLogName"), apblnConst_DebugMode)
	Case SQL_NG
		xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
		Set xParameterList = Nothing
        Exit Function
	Case SQL_SUCCESS
		xintKensaku = P_CON_MEISAI_OTHER_UPDATE_ERROR
		Set xParameterList = Nothing
        Exit Function
	Case SQL_DATA_NONE
		Set xParameterList = Nothing
	End Select

    afChkTorihikiSetteiOtherDataExists = True
    
End Function


'************************************************************************
'*  関数名      : afChkKihonHachuSakiOtherDataExists
'*  機能概要    : 他ユーザ[基本発注先]更新チェック
'*  引数        : 
'*  戻り値      : 
'*  備考        : 
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
Function afChkKihonHachuSakiOtherDataExists()
    Dim xSql
	Dim xParameterList

    afChkKihonHachuSakiOtherDataExists = False
    
    on error resume next

	Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & " SELECT WTM_営業所間取引設定.取引仕入先CD "
	xSql = xSql & " FROM "
	xSql = xSql & "   WTM_営業所間取引設定 "
	xSql = xSql & "   LEFT JOIN M_仕入先発注_発注先選択 "
	xSql = xSql & "   ON M_仕入先発注_発注先選択.発注元仕入先CD = ? "
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '仕入先CD
	xSql = xSql & "   AND M_仕入先発注_発注先選択.発注元営業所CD = ? "
    Call xParameterList.AddNumeric(session("wk_brccd"), 3, 0)  	'営業所CD		
	xSql = xSql & "   AND M_仕入先発注_発注先選択.発注先仕入先CD = WTM_営業所間取引設定.取引仕入先CD "
	xSql = xSql & "   AND M_仕入先発注_発注先選択.納品先企業CD = 0 "
	xSql = xSql & "   AND M_仕入先発注_発注先選択.納品先店舗CD = 0 "
	xSql = xSql & " WHERE "
	xSql = xSql & "   SESSIONID = ?  "
	Call xParameterList.AddVarchar(apstrSessionId, 20)			'ｾｯｼｮﾝID
	xSql = xSql & "   AND 作成日時 = ?"
	Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
	xSql = xSql & "   AND 基本発注先変更フラグ = 1 "
	xSql = xSql & "   AND M_仕入先発注_発注先選択.更新日付 > ? "
	Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時

	Select Case cfIsExistData_Param(xSql, xParameterList, "afChkKihonHachuSakiOtherDataExists(meisai_ajax_update_vbs.asp)", Request("strLogName"), apblnConst_DebugMode)
	Case SQL_NG
		xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
		Set xParameterList = Nothing
        Exit Function
	Case SQL_SUCCESS
		xintKensaku = P_CON_MEISAI_OTHER_UPDATE_ERROR
		Set xParameterList = Nothing
        Exit Function
	Case SQL_DATA_NONE
		Set xParameterList = Nothing	
	End Select

    afChkKihonHachuSakiOtherDataExists = True
    
End Function

'************************************************************************
'*  関数名      : afDelEigyosyoKanren
'*  機能概要    : 仕入先発注_営業所関連マスタ削除
'*  引数        : 
'*  戻り値      : 
'*  備考        : 
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
Function afDelEigyosyoKanren()
    Dim xSql
	Dim xParameterList
	Dim xCnt

    afDelEigyosyoKanren = False
    
    on error resume next

	Set xParameterList = New ParameterList

	xSql = ""
	If apintSetteiTaisyoKbn = P_CON_SHORI_MODE_HACHU Then
	'◆設定対象 自社⇒発注先仕入先
		xSql = xSql & " DELETE FROM M_仕入先発注_営業所関連 "
		xSql = xSql & " WHERE "
		xSql = xSql & "   M_仕入先発注_営業所関連.発注元仕入先CD = ? "
	    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '仕入先CD
		xSql = xSql & "   AND M_仕入先発注_営業所関連.発注元営業所CD = ? "
	    Call xParameterList.AddNumeric(session("wk_brccd"), 3, 0)  	'営業所CD
		xSql = xSql & "   AND EXISTS  "
		xSql = xSql & "   (SELECT * FROM WTM_営業所間取引設定 "
		xSql = xSql & "    WHERE SESSIONID = ? "
		Call xParameterList.AddVarchar(apstrSessionId, 20)			'ｾｯｼｮﾝID
		xSql = xSql & "      AND 作成日時 = ?"
		Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
		xSql = xSql & "      AND 取引設定変更フラグ = 1 "
'		xSql = xSql & "      AND 取引設定フラグ = 0 "
		xSql = xSql & "      AND WTM_営業所間取引設定.取引仕入先CD = M_仕入先発注_営業所関連.発注先仕入先CD "
		xSql = xSql & "      AND WTM_営業所間取引設定.取引営業所CD = M_仕入先発注_営業所関連.発注先営業所CD "
		xSql = xSql & "   ) "
	else
	'◆設定対象 発注元仕入先⇒自社
		xSql = xSql & " DELETE FROM M_仕入先発注_営業所関連 "
		xSql = xSql & " WHERE "
		xSql = xSql & "   M_仕入先発注_営業所関連.発注先仕入先CD = ? "
	    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '仕入先CD
		xSql = xSql & "   AND M_仕入先発注_営業所関連.発注先営業所CD = ? "
	    Call xParameterList.AddNumeric(session("wk_brccd"), 3, 0)  	'営業所CD
		xSql = xSql & "   AND EXISTS  "
		xSql = xSql & "   (SELECT * FROM WTM_営業所間取引設定 "
		xSql = xSql & "    WHERE SESSIONID = ? "
		Call xParameterList.AddVarchar(apstrSessionId, 20)			'ｾｯｼｮﾝID
		xSql = xSql & "      AND 作成日時 = ?"
		Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
		xSql = xSql & "      AND 取引設定変更フラグ = 1 "
'		xSql = xSql & "      AND 取引設定フラグ = 0 "
		xSql = xSql & "      AND WTM_営業所間取引設定.取引仕入先CD = M_仕入先発注_営業所関連.発注元仕入先CD "
		xSql = xSql & "      AND WTM_営業所間取引設定.取引営業所CD = M_仕入先発注_営業所関連.発注元営業所CD "
		xSql = xSql & "   ) "
	end if

	If xSql <> "" Then
		If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afDelEigyosyoKanren(meisai_ajax_update_vbs.asp)", apstrLogName, apblnConst_DebugMode)) Then
			Set xParameterList = Nothing
        	xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
			Exit Function
		End If
	End If
	
	call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xCnt)
	
	Set xParameterList = Nothing	

    afDelEigyosyoKanren = True
    
End Function
'************************************************************************
'*  関数名      : afDelShimeSettei
'*  機能概要    : 仕入先発注_締設定マスタ削除
'*  引数        : 
'*  戻り値      : 
'*  備考        : 
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
Function afDelShimeSettei()
    Dim xSql
	Dim xParameterList
	Dim xCnt

    afDelShimeSettei = False
    
    on error resume next

	Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & " DELETE FROM M_仕入先発注_締設定 "
	xSql = xSql & " WHERE "
	xSql = xSql & "   M_仕入先発注_締設定.発注元仕入先CD = ? "
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '仕入先CD
	xSql = xSql & "   AND M_仕入先発注_締設定.発注元営業所CD = ? "
    Call xParameterList.AddNumeric(session("wk_brccd"), 3, 0)  	'営業所CD
	xSql = xSql & "   AND EXISTS  "
	xSql = xSql & "   (SELECT * FROM WTM_営業所間取引設定 "
	xSql = xSql & "    WHERE SESSIONID = ? "
	Call xParameterList.AddVarchar(apstrSessionId, 20)			'ｾｯｼｮﾝID
	xSql = xSql & "      AND 作成日時 = ?"
	Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
	xSql = xSql & "      AND 取引設定変更フラグ = 1 "
'	xSql = xSql & "      AND 取引設定フラグ = 0 "
	xSql = xSql & "      AND WTM_営業所間取引設定.取引仕入先CD = M_仕入先発注_締設定.発注先仕入先CD "
	xSql = xSql & "      AND WTM_営業所間取引設定.取引営業所CD = M_仕入先発注_締設定.発注先営業所CD "
	xSql = xSql & "   ) "

	If xSql <> "" Then
		If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afDelShimeSettei(meisai_ajax_update_vbs.asp)", apstrLogName, apblnConst_DebugMode)) Then
			Set xParameterList = Nothing
        	xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
			Exit Function
		End If
	End If
	
	call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xCnt)
	
	Set xParameterList = Nothing	

    afDelShimeSettei = True
    
End Function
'************************************************************************
'*  関数名      : afDelHachusyoSoshinhoho
'*  機能概要    : 仕入先発注_発注書送信方法マスタ削除
'*  引数        : 
'*  戻り値      : 
'*  備考        : 
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
Function afDelHachusyoSoshinhoho()
	Dim xSql
	Dim xParameterList
	Dim xCnt

    afDelHachusyoSoshinhoho = False
    
    on error resume next

	Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & " DELETE FROM M_仕入先発注_発注書送信方法 "
	xSql = xSql & " WHERE "
	xSql = xSql & "   M_仕入先発注_発注書送信方法.発注元仕入先CD = ? "
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '仕入先CD
	xSql = xSql & "   AND M_仕入先発注_発注書送信方法.発注元営業所CD = ? "
    Call xParameterList.AddNumeric(session("wk_brccd"), 3, 0)  	'営業所CD
	xSql = xSql & "   AND EXISTS  "
	xSql = xSql & "   (SELECT * FROM WTM_営業所間取引設定 "
	xSql = xSql & "    WHERE SESSIONID = ? "
	Call xParameterList.AddVarchar(apstrSessionId, 20)			'ｾｯｼｮﾝID
	xSql = xSql & "      AND 作成日時 = ?"
	Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
	xSql = xSql & "      AND 取引設定変更フラグ = 1 "
'	xSql = xSql & "      AND 取引設定フラグ = 0 "
	xSql = xSql & "      AND WTM_営業所間取引設定.取引仕入先CD = M_仕入先発注_発注書送信方法.発注先仕入先CD "
	xSql = xSql & "      AND WTM_営業所間取引設定.取引営業所CD = M_仕入先発注_発注書送信方法.発注先営業所CD "
	xSql = xSql & "   ) "

	If xSql <> "" Then
		If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afDelHachusyoSoshinhoho(meisai_ajax_update_vbs.asp)", apstrLogName, apblnConst_DebugMode)) Then
			Set xParameterList = Nothing
        	xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
			Exit Function
		End If
	End If
	
	call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xCnt)
	
	Set xParameterList = Nothing	

    afDelHachusyoSoshinhoho = True
    
End Function

'************************************************************************
'*  関数名      : afDelJyushinKakuteisyoSoshinhoho
'*  機能概要    : 仕入先発注_受注確定書送信方法マスタ削除
'*  引数        : 
'*  戻り値      : 
'*  備考        : 
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
Function afDelJyushinKakuteisyoSoshinhoho()
	Dim xSql
	Dim xParameterList
	Dim xCnt

    afDelJyushinKakuteisyoSoshinhoho = False
    
    on error resume next

	Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & " DELETE FROM M_仕入先発注_受注確定書送信方法 "
	xSql = xSql & " WHERE "
	xSql = xSql & "   M_仕入先発注_受注確定書送信方法.発注先仕入先CD = ? "
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '仕入先CD
	xSql = xSql & "   AND M_仕入先発注_受注確定書送信方法.発注先営業所CD = ? "
    Call xParameterList.AddNumeric(session("wk_brccd"), 3, 0)  	'営業所CD
	xSql = xSql & "   AND EXISTS  "
	xSql = xSql & "   (SELECT * FROM WTM_営業所間取引設定 "
	xSql = xSql & "    WHERE SESSIONID = ? "
	Call xParameterList.AddVarchar(apstrSessionId, 20)			'ｾｯｼｮﾝID
	xSql = xSql & "      AND 作成日時 = ?"
	Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
	xSql = xSql & "      AND 取引設定変更フラグ = 1 "
'	xSql = xSql & "      AND 取引設定フラグ = 0 "
	xSql = xSql & "      AND WTM_営業所間取引設定.取引仕入先CD = M_仕入先発注_受注確定書送信方法.発注元企業CD "
	xSql = xSql & "      AND WTM_営業所間取引設定.取引営業所CD = M_仕入先発注_受注確定書送信方法.発注元店舗CD "
	xSql = xSql & "   ) "

	If xSql <> "" Then
		If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afDelJyushinKakuteisyoSoshinhoho(meisai_ajax_update_vbs.asp)", apstrLogName, apblnConst_DebugMode)) Then
			Set xParameterList = Nothing
        	xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
			Exit Function
		End If
	End If
	
	call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xCnt)
	
	Set xParameterList = Nothing	

    afDelJyushinKakuteisyoSoshinhoho = True
    
End Function


function afInsertEigyosyoKanren
'************************************************************************
'*	ファイル名	: Sub afInsertEigyosyoKanren
'*	版数		: 001
'*	機能概要	: 仕入先発注_営業所関連マスタ登録
'*	備考		:
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt

	afInsertEigyosyoKanren = False

	on error resume next

	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & "INSERT INTO M_仕入先発注_営業所関連 "
	xSql = xSql & "(発注元仕入先CD"
	xSql = xSql & ",発注元営業所CD"
	xSql = xSql & ",発注先仕入先CD"
	xSql = xSql & ",発注先営業所CD"
	xSql = xSql & ",ﾕｰｻﾞID"
	xSql = xSql & ",更新日付)"
	xSql = xSql & " "
	
	xSql = xSql & " SELECT "
		
	If apintSetteiTaisyoKbn = P_CON_SHORI_MODE_HACHU Then
	'◆設定対象 自社⇒発注先仕入先
		xSql = xSql & " ?"
    	Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '仕入先CD
		xSql = xSql & ",?"
    	Call xParameterList.AddNumeric(session("wk_brccd"), 3, 0)   '営業所CD	
		xSql = xSql & ",取引仕入先CD"
		xSql = xSql & ",取引営業所CD"
		
	else
	'◆設定対象 自社⇒発注元仕入先
		xSql = xSql & " 取引仕入先CD"
		xSql = xSql & ",取引営業所CD"
		xSql = xSql & ",?"
    	Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '仕入先CD
		xSql = xSql & ",?"
    	Call xParameterList.AddNumeric(session("wk_brccd"), 3, 0)   '営業所CD	
		
	end if
	
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(Session("LogonID"), 8)		'ﾕｰｻﾞID
	xSql = xSql & ",?"
    Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時

	xSql = xSql & " FROM WTM_営業所間取引設定 "
	xSql = xSql & "  WHERE SESSIONID = ?"
	xSql = xSql & "    AND 作成日時 = ?"
    Call xParameterList.AddVarchar(apstrSessionId, 20)			'SESSIONID
    Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
	xSql = xSql & "    AND 取引設定変更フラグ = 1 "
	xSql = xSql & "    AND 取引設定フラグ = 1 "
	    
	'SQL実行
	If xSql <> "" Then
		If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afInsertEigyosyoKanren(meisai_ajax_update_vbs.asp)", apstrLogName, apblnConst_DebugMode)) Then
			Set xParameterList = Nothing
        	xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
			Exit Function
		End If
	End If
	
	call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xCnt)
	
	Set xParameterList = Nothing
		
	afInsertEigyosyoKanren = true
end function	
function afInsertHistoryEigyosyoKanren
'************************************************************************
'*	ファイル名	: Sub afInsertHistoryEigyosyoKanren
'*	版数		: 001
'*	機能概要	: 履歴_仕入先発注_営業所関連マスタ登録
'*	備考		:
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt

	afInsertHistoryEigyosyoKanren = False

	on error resume next

	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & "INSERT INTO M_履歴_仕入先発注_営業所関連 "
	xSql = xSql & "(発注元仕入先CD"
	xSql = xSql & ",発注元営業所CD"
	xSql = xSql & ",発注先仕入先CD"
	xSql = xSql & ",発注先営業所CD"
	xSql = xSql & ",ﾕｰｻﾞID"
	xSql = xSql & ",更新日付)"
	xSql = xSql & " "
	
	xSql = xSql & " SELECT "
	xSql = xSql & " M_仕入先発注_営業所関連.発注元仕入先CD"
	xSql = xSql & ",M_仕入先発注_営業所関連.発注元営業所CD"
	xSql = xSql & ",M_仕入先発注_営業所関連.発注先仕入先CD"
	xSql = xSql & ",M_仕入先発注_営業所関連.発注先営業所CD"
	xSql = xSql & ",M_仕入先発注_営業所関連.ﾕｰｻﾞID"
	xSql = xSql & ",M_仕入先発注_営業所関連.更新日付 "
	xSql = xSql & " FROM M_仕入先発注_営業所関連 "
	xSql = xSql & "LEFT JOIN WTM_営業所間取引設定 "
    	
	If apintSetteiTaisyoKbn = P_CON_SHORI_MODE_HACHU Then
	'◆設定対象 自社⇒発注先仕入先
		xSql = xSql & "  ON M_仕入先発注_営業所関連.発注元仕入先CD = ? "
    	Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '仕入先CD
		xSql = xSql & " AND M_仕入先発注_営業所関連.発注元営業所CD = ? "
    	Call xParameterList.AddNumeric(session("wk_brccd"), 3, 0)   '営業所CD
		xSql = xSql & " AND M_仕入先発注_営業所関連.発注先仕入先CD = WTM_営業所間取引設定.取引仕入先CD "
		xSql = xSql & " AND M_仕入先発注_営業所関連.発注先営業所CD = WTM_営業所間取引設定.取引営業所CD "
	else
	'◆設定対象 自社⇒発注元仕入先
		xSql = xSql & "  ON M_仕入先発注_営業所関連.発注元仕入先CD = WTM_営業所間取引設定.取引仕入先CD "
		xSql = xSql & " AND M_仕入先発注_営業所関連.発注元営業所CD = WTM_営業所間取引設定.取引営業所CD "
		xSql = xSql & " AND M_仕入先発注_営業所関連.発注先仕入先CD = ? "
    	Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '仕入先CD
		xSql = xSql & " AND M_仕入先発注_営業所関連.発注先営業所CD = ? "
    	Call xParameterList.AddNumeric(session("wk_brccd"), 3, 0)   '営業所CD		
	end if
	
	xSql = xSql & "  WHERE SESSIONID = ?"
	xSql = xSql & "    AND 作成日時 = ?"
    Call xParameterList.AddVarchar(apstrSessionId, 20)			'SESSIONID
    Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
	xSql = xSql & "    AND 取引設定変更フラグ = 1 "
	xSql = xSql & "    AND 取引設定フラグ = 0"
	    
	'SQL実行
	If xSql <> "" Then
		If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afInsertHistoryEigyosyoKanren(meisai_ajax_update_vbs.asp)", apstrLogName, apblnConst_DebugMode)) Then
			Set xParameterList = Nothing
        	xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
			Exit Function
		End If
	End If
	
	call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xCnt)
	
	Set xParameterList = Nothing
		
	afInsertHistoryEigyosyoKanren = true
end function	

function afInsertShimeSettei
'************************************************************************
'*	ファイル名	: Sub afInsertShimeSettei
'*	版数		: 001
'*	機能概要	: M_仕入先発注_締設定登録
'*	備考		:
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt

	afInsertShimeSettei = False

	on error resume next

	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & "INSERT INTO M_仕入先発注_締設定 "
	xSql = xSql & "(発注元仕入先CD"
	xSql = xSql & ",発注元営業所CD"
	xSql = xSql & ",発注先仕入先CD"
	xSql = xSql & ",発注先営業所CD"
	xSql = xSql & ",日曜納品リードタイム"
	xSql = xSql & ",月曜納品リードタイム"
	xSql = xSql & ",火曜納品リードタイム"
	xSql = xSql & ",水曜納品リードタイム"
	xSql = xSql & ",木曜納品リードタイム"
	xSql = xSql & ",金曜納品リードタイム"
	xSql = xSql & ",土曜納品リードタイム"
	xSql = xSql & ",日曜発注締時間"
	xSql = xSql & ",月曜発注締時間"
	xSql = xSql & ",火曜発注締時間"
	xSql = xSql & ",水曜発注締時間"
	xSql = xSql & ",木曜発注締時間"
	xSql = xSql & ",金曜発注締時間"
	xSql = xSql & ",土曜発注締時間"
	xSql = xSql & ",祝日受注配送フラグ"
	xSql = xSql & ",ﾕｰｻﾞID"
	xSql = xSql & ",更新日付)"
	xSql = xSql & " "

	xSql = xSql & " SELECT "
	xSql = xSql & " ?"
	Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '仕入先CD
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(session("wk_brccd"), 3, 0)   '営業所CD	
	xSql = xSql & ",取引仕入先CD"
	xSql = xSql & ",取引営業所CD"
	xSql = xSql & ",CASE WHEN 日曜納品リードタイム = -1 THEN NULL ELSE 日曜納品リードタイム END"
	xSql = xSql & ",CASE WHEN 月曜納品リードタイム = -1 THEN NULL ELSE 月曜納品リードタイム END"
	xSql = xSql & ",CASE WHEN 火曜納品リードタイム = -1 THEN NULL ELSE 火曜納品リードタイム END"
	xSql = xSql & ",CASE WHEN 水曜納品リードタイム = -1 THEN NULL ELSE 水曜納品リードタイム END"
	xSql = xSql & ",CASE WHEN 木曜納品リードタイム = -1 THEN NULL ELSE 木曜納品リードタイム END"
	xSql = xSql & ",CASE WHEN 金曜納品リードタイム = -1 THEN NULL ELSE 金曜納品リードタイム END"
	xSql = xSql & ",CASE WHEN 土曜納品リードタイム = -1 THEN NULL ELSE 土曜納品リードタイム END"
	xSql = xSql & ",日曜発注締時間"
	xSql = xSql & ",月曜発注締時間"
	xSql = xSql & ",火曜発注締時間"
	xSql = xSql & ",水曜発注締時間"
	xSql = xSql & ",木曜発注締時間"
	xSql = xSql & ",金曜発注締時間"
	xSql = xSql & ",土曜発注締時間"
	xSql = xSql & ",祝日受注配送フラグ"
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(Session("LogonID"), 8)		'ﾕｰｻﾞID
	xSql = xSql & ",?"
    Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
	
	xSql = xSql & " FROM WTM_営業所間取引設定 "
	xSql = xSql & "  WHERE SESSIONID = ?"
	xSql = xSql & "    AND 作成日時 = ?"
    Call xParameterList.AddVarchar(apstrSessionId, 20)			'SESSIONID
    Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
	xSql = xSql & "    AND 取引設定変更フラグ = 1 "
	xSql = xSql & "    AND 取引設定フラグ = 1 "
	    	
	'SQL実行
	If xSql <> "" Then
		If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afInsertShimeSettei(meisai_ajax_update_vbs.asp)", apstrLogName, apblnConst_DebugMode)) Then
			Set xParameterList = Nothing
        	xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
			Exit Function
		End If
	End If
	
	call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xCnt)
	
	Set xParameterList = Nothing
		
	afInsertShimeSettei = true
end function	

function afInsertHistoryShimeSettei
'************************************************************************
'*	ファイル名	: Sub afInsertHistoryShimeSettei
'*	版数		: 001
'*	機能概要	: M_履歴_仕入先発注_締設定登録
'*	備考		:
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt

	afInsertHistoryShimeSettei = False

	on error resume next

	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & "INSERT INTO M_履歴_仕入先発注_締設定 "
	xSql = xSql & "(発注元仕入先CD"
	xSql = xSql & ",発注元営業所CD"
	xSql = xSql & ",発注先仕入先CD"
	xSql = xSql & ",発注先営業所CD"
	xSql = xSql & ",日曜納品リードタイム"
	xSql = xSql & ",月曜納品リードタイム"
	xSql = xSql & ",火曜納品リードタイム"
	xSql = xSql & ",水曜納品リードタイム"
	xSql = xSql & ",木曜納品リードタイム"
	xSql = xSql & ",金曜納品リードタイム"
	xSql = xSql & ",土曜納品リードタイム"
	xSql = xSql & ",日曜発注締時間"
	xSql = xSql & ",月曜発注締時間"
	xSql = xSql & ",火曜発注締時間"
	xSql = xSql & ",水曜発注締時間"
	xSql = xSql & ",木曜発注締時間"
	xSql = xSql & ",金曜発注締時間"
	xSql = xSql & ",土曜発注締時間"
	xSql = xSql & ",祝日受注配送フラグ"
	xSql = xSql & ",ﾕｰｻﾞID"
	xSql = xSql & ",更新日付)"
	xSql = xSql & " "
	
	xSql = xSql & " SELECT "
	xSql = xSql & " M_仕入先発注_締設定.発注元仕入先CD"
	xSql = xSql & ",M_仕入先発注_締設定.発注元営業所CD"
	xSql = xSql & ",M_仕入先発注_締設定.発注先仕入先CD"
	xSql = xSql & ",M_仕入先発注_締設定.発注先営業所CD"
	xSql = xSql & ",M_仕入先発注_締設定.日曜納品リードタイム"
	xSql = xSql & ",M_仕入先発注_締設定.月曜納品リードタイム"
	xSql = xSql & ",M_仕入先発注_締設定.火曜納品リードタイム"
	xSql = xSql & ",M_仕入先発注_締設定.水曜納品リードタイム"
	xSql = xSql & ",M_仕入先発注_締設定.木曜納品リードタイム"
	xSql = xSql & ",M_仕入先発注_締設定.金曜納品リードタイム"
	xSql = xSql & ",M_仕入先発注_締設定.土曜納品リードタイム"
	xSql = xSql & ",M_仕入先発注_締設定.日曜発注締時間"
	xSql = xSql & ",M_仕入先発注_締設定.月曜発注締時間"
	xSql = xSql & ",M_仕入先発注_締設定.火曜発注締時間"
	xSql = xSql & ",M_仕入先発注_締設定.水曜発注締時間"
	xSql = xSql & ",M_仕入先発注_締設定.木曜発注締時間"
	xSql = xSql & ",M_仕入先発注_締設定.金曜発注締時間"
	xSql = xSql & ",M_仕入先発注_締設定.土曜発注締時間"
	xSql = xSql & ",M_仕入先発注_締設定.祝日受注配送フラグ"
	xSql = xSql & ",M_仕入先発注_締設定.ﾕｰｻﾞID"
	xSql = xSql & ",M_仕入先発注_締設定.更新日付 "
	
		
	xSql = xSql & " FROM M_仕入先発注_締設定 "
	xSql = xSql & " LEFT JOIN WTM_営業所間取引設定 "
	xSql = xSql & "  ON M_仕入先発注_締設定.発注元仕入先CD = ? "
	Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '仕入先CD
	xSql = xSql & " AND M_仕入先発注_締設定.発注元営業所CD = ? "
	Call xParameterList.AddNumeric(session("wk_brccd"), 3, 0)   '営業所CD
	xSql = xSql & " AND M_仕入先発注_締設定.発注先仕入先CD = WTM_営業所間取引設定.取引仕入先CD "
	xSql = xSql & " AND M_仕入先発注_締設定.発注先営業所CD = WTM_営業所間取引設定.取引営業所CD "
	
	xSql = xSql & "  WHERE SESSIONID = ?"
	xSql = xSql & "    AND 作成日時 = ?"
    Call xParameterList.AddVarchar(apstrSessionId, 20)			'SESSIONID
    Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
	xSql = xSql & "    AND 取引設定変更フラグ = 1 "
	xSql = xSql & "    AND ( "
	xSql = xSql & "         M_仕入先発注_締設定.日曜納品リードタイム <> WTM_営業所間取引設定.日曜納品リードタイム "
	xSql = xSql & "         OR M_仕入先発注_締設定.月曜納品リードタイム <> WTM_営業所間取引設定.月曜納品リードタイム "
	xSql = xSql & "         OR M_仕入先発注_締設定.火曜納品リードタイム <> WTM_営業所間取引設定.火曜納品リードタイム "
	xSql = xSql & "         OR M_仕入先発注_締設定.水曜納品リードタイム <> WTM_営業所間取引設定.水曜納品リードタイム "
	xSql = xSql & "         OR M_仕入先発注_締設定.木曜納品リードタイム <> WTM_営業所間取引設定.木曜納品リードタイム "
	xSql = xSql & "         OR M_仕入先発注_締設定.金曜納品リードタイム <> WTM_営業所間取引設定.金曜納品リードタイム "
	xSql = xSql & "         OR M_仕入先発注_締設定.土曜納品リードタイム <> WTM_営業所間取引設定.土曜納品リードタイム "
	xSql = xSql & "         OR M_仕入先発注_締設定.日曜発注締時間 <> WTM_営業所間取引設定.日曜発注締時間"
	xSql = xSql & "         OR M_仕入先発注_締設定.月曜発注締時間 <> WTM_営業所間取引設定.月曜発注締時間"
	xSql = xSql & "         OR M_仕入先発注_締設定.火曜発注締時間 <> WTM_営業所間取引設定.火曜発注締時間"
	xSql = xSql & "         OR M_仕入先発注_締設定.水曜発注締時間 <> WTM_営業所間取引設定.水曜発注締時間"
	xSql = xSql & "         OR M_仕入先発注_締設定.木曜発注締時間 <> WTM_営業所間取引設定.木曜発注締時間"
	xSql = xSql & "         OR M_仕入先発注_締設定.金曜発注締時間 <> WTM_営業所間取引設定.金曜発注締時間"
	xSql = xSql & "         OR M_仕入先発注_締設定.土曜発注締時間 <> WTM_営業所間取引設定.土曜発注締時間"
	xSql = xSql & "         OR M_仕入先発注_締設定.祝日受注配送フラグ <> WTM_営業所間取引設定.祝日受注配送フラグ"
	xSql = xSql & "       )  "
	    
	
	'SQL実行
	If xSql <> "" Then
		If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afInsertHistoryShimeSettei(meisai_ajax_update_vbs.asp)", apstrLogName, apblnConst_DebugMode)) Then
			Set xParameterList = Nothing
        	xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
			Exit Function
		End If
	End If
	
	call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xCnt)
	
	Set xParameterList = Nothing
		
	afInsertHistoryShimeSettei = true
end function

function afInsertHachusyoSoshinhoho
'************************************************************************
'*	ファイル名	: Sub afInsertHachusyoSoshinhoho
'*	版数		: 001
'*	機能概要	: M_仕入先発注_発注書送信方法登録
'*	備考		:
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt

	afInsertHachusyoSoshinhoho = False

	on error resume next

	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & "INSERT INTO M_仕入先発注_発注書送信方法 "
	xSql = xSql & "(発注元仕入先CD"
	xSql = xSql & ",発注元営業所CD"
	xSql = xSql & ",発注先仕入先CD"
	xSql = xSql & ",発注先営業所CD"
	xSql = xSql & ",送信方法区分"
	xSql = xSql & ",ﾕｰｻﾞID"
	xSql = xSql & ",更新日付)"
	xSql = xSql & " "
	xSql = xSql & " SELECT "
	xSql = xSql & " ?"
	Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '仕入先CD
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(session("wk_brccd"), 3, 0)   '営業所CD	
	xSql = xSql & ",取引仕入先CD"
	xSql = xSql & ",取引営業所CD"
	xSql = xSql & ",送信方法区分"
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(Session("LogonID"), 8)		'ﾕｰｻﾞID
	xSql = xSql & ",?"
    Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
	
	xSql = xSql & " FROM WTM_営業所間取引設定 "
	xSql = xSql & "  WHERE SESSIONID = ?"
	xSql = xSql & "    AND 作成日時 = ?"
    Call xParameterList.AddVarchar(apstrSessionId, 20)			'SESSIONID
    Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
	xSql = xSql & "    AND 取引設定変更フラグ = 1 "
	xSql = xSql & "    AND 取引設定フラグ = 1 "
	    
	'SQL実行
	If xSql <> "" Then
		If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afInsertHachusyoSoshinhoho(meisai_ajax_update_vbs.asp)", apstrLogName, apblnConst_DebugMode)) Then
			Set xParameterList = Nothing
        	xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
			Exit Function
		End If
	End If
	
	call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xCnt)
	
	Set xParameterList = Nothing
		
	afInsertHachusyoSoshinhoho = true
end function	

function afInsertHistoryHachusyoSoshinhoho
'************************************************************************
'*	ファイル名	: Sub afInsertHistoryHachusyoSoshinhoho
'*	版数		: 001
'*	機能概要	: M_履歴_仕入先発注_発注書送信方法登録
'*	備考		:
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt

	afInsertHistoryHachusyoSoshinhoho = False

	on error resume next

	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & "INSERT INTO M_履歴_仕入先発注_発注書送信方法 "
	xSql = xSql & "(発注元仕入先CD"
	xSql = xSql & ",発注元営業所CD"
	xSql = xSql & ",発注先仕入先CD"
	xSql = xSql & ",発注先営業所CD"
	xSql = xSql & ",送信方法区分"
	xSql = xSql & ",ﾕｰｻﾞID"
	xSql = xSql & ",更新日付)"
	xSql = xSql & " "
	xSql = xSql & " SELECT "
	xSql = xSql & " M_仕入先発注_発注書送信方法.発注元仕入先CD"
	xSql = xSql & ",M_仕入先発注_発注書送信方法.発注元営業所CD"
	xSql = xSql & ",M_仕入先発注_発注書送信方法.発注先仕入先CD"
	xSql = xSql & ",M_仕入先発注_発注書送信方法.発注先営業所CD"
	xSql = xSql & ",M_仕入先発注_発注書送信方法.送信方法区分"
	xSql = xSql & ",M_仕入先発注_発注書送信方法.ﾕｰｻﾞID"
	xSql = xSql & ",M_仕入先発注_発注書送信方法.更新日付"
	
	xSql = xSql & " FROM M_仕入先発注_発注書送信方法 "
	xSql = xSql & " LEFT JOIN WTM_営業所間取引設定 "
	xSql = xSql & "  ON M_仕入先発注_発注書送信方法.発注元仕入先CD = ? "
	Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '仕入先CD
	xSql = xSql & " AND M_仕入先発注_発注書送信方法.発注元営業所CD = ? "
	Call xParameterList.AddNumeric(session("wk_brccd"), 3, 0)   '営業所CD
	xSql = xSql & " AND M_仕入先発注_発注書送信方法.発注先仕入先CD = WTM_営業所間取引設定.取引仕入先CD "
	xSql = xSql & " AND M_仕入先発注_発注書送信方法.発注先営業所CD = WTM_営業所間取引設定.取引営業所CD "
	
	xSql = xSql & "  WHERE SESSIONID = ?"
	xSql = xSql & "    AND 作成日時 = ?"
    Call xParameterList.AddVarchar(apstrSessionId, 20)			'SESSIONID
    Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
	xSql = xSql & "    AND 取引設定変更フラグ = 1 "
	xSql = xSql & "    AND M_仕入先発注_発注書送信方法.送信方法区分 <> WTM_営業所間取引設定.送信方法区分 "
	    
	'SQL実行
	If xSql <> "" Then
		If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afInsertHistoryHachusyoSoshinhoho(meisai_ajax_update_vbs.asp)", apstrLogName, apblnConst_DebugMode)) Then
			Set xParameterList = Nothing
        	xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
			Exit Function
		End If
	End If
	
	call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xCnt)
	
	Set xParameterList = Nothing
		
	afInsertHistoryHachusyoSoshinhoho = true
end function	

'************************************************************************
'*  関数名      : afDelHachusakiSentaku
'*  機能概要    : 仕入先発注_発注書送信方法マスタ削除
'*  引数        : 
'*  戻り値      : 
'*  備考        : 
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
Function afDelHachusakiSentaku()
    Dim xSql
	Dim xParameterList
	Dim xCnt

    afDelHachusakiSentaku = False
    
    on error resume next

	Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & " DELETE FROM M_仕入先発注_発注先選択 "
	xSql = xSql & " WHERE "
	xSql = xSql & "   M_仕入先発注_発注先選択.発注元仕入先CD = ? "
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '仕入先CD
	xSql = xSql & "   AND M_仕入先発注_発注先選択.発注元営業所CD = ? "
    Call xParameterList.AddNumeric(session("wk_brccd"), 3, 0)  	'営業所CD
	xSql = xSql & "   AND M_仕入先発注_発注先選択.納品先企業CD = 0 "
	xSql = xSql & "   AND M_仕入先発注_発注先選択.納品先店舗CD = 0 "
	xSql = xSql & "   AND EXISTS  "
	xSql = xSql & "   (SELECT * FROM WTM_営業所間取引設定 "
	xSql = xSql & "    WHERE SESSIONID = ? "
	Call xParameterList.AddVarchar(apstrSessionId, 20)			'ｾｯｼｮﾝID
	xSql = xSql & "      AND 作成日時 = ?"
	Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
	xSql = xSql & "      AND 基本発注先変更フラグ = 1 "
	xSql = xSql & "      AND WTM_営業所間取引設定.取引仕入先CD = M_仕入先発注_発注先選択.発注先仕入先CD "
	xSql = xSql & "   ) "

	If xSql <> "" Then
		If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afDelHachusakiSentaku(meisai_ajax_update_vbs.asp)", apstrLogName, apblnConst_DebugMode)) Then
			Set xParameterList = Nothing
        	xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
			Exit Function
		End If
	End If
	
	call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xCnt)
	
	Set xParameterList = Nothing	

    afDelHachusakiSentaku = True
    
End Function

function afInsertHachusakiSentaku
'************************************************************************
'*	ファイル名	: Sub afInsertHachusakiSentaku
'*	版数		: 001
'*	機能概要	: 仕入先発注_発注先選択マスタ登録
'*	備考		:
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt

	afInsertHachusakiSentaku = False

	on error resume next

	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & "INSERT INTO M_仕入先発注_発注先選択 "
	xSql = xSql & "(発注元仕入先CD"
	xSql = xSql & ",発注元営業所CD"
	xSql = xSql & ",納品先企業CD"
	xSql = xSql & ",納品先店舗CD"
	xSql = xSql & ",発注先仕入先CD"
	xSql = xSql & ",発注不可フラグ"
	xSql = xSql & ",発注先営業所CD"
	xSql = xSql & ",ﾕｰｻﾞID"
	xSql = xSql & ",更新日付)"
	xSql = xSql & " "
	
	xSql = xSql & " SELECT "
	xSql = xSql & " ?"
	Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '仕入先CD
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(session("wk_brccd"), 3, 0)   '営業所CD	
	xSql = xSql & ",0"
	xSql = xSql & ",0"
	xSql = xSql & ",取引仕入先CD"
	xSql = xSql & ",0"
	xSql = xSql & ",基本発注先営業所CD"
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(Session("LogonID"), 8)		'ﾕｰｻﾞID
	xSql = xSql & ",?"
    Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
	
	xSql = xSql & " FROM WTM_営業所間取引設定 "
	xSql = xSql & "  WHERE SESSIONID = ?"
	xSql = xSql & "    AND 作成日時 = ?"
    Call xParameterList.AddVarchar(apstrSessionId, 20)			'SESSIONID
    Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
	xSql = xSql & "    AND 基本発注先変更フラグ = 1 "
	xSql = xSql & "    AND 基本発注先営業所CD IS NOT NULL "
	xSql = xSql & "  GROUP BY 取引仕入先CD,基本発注先営業所CD"
	    
	'SQL実行
	If xSql <> "" Then
		If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afInsertHachusakiSentaku(meisai_ajax_update_vbs.asp)", apstrLogName, apblnConst_DebugMode)) Then
			Set xParameterList = Nothing
        	xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
			Exit Function
		End If
	End If
	
	call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xCnt)
	
	Set xParameterList = Nothing
		
	afInsertHachusakiSentaku = true
end function	

function afInsertHistoryHachusakiSentaku
'************************************************************************
'*	ファイル名	: Sub afInsertHistoryHachusakiSentaku
'*	版数		: 001
'*	機能概要	: 履歴_仕入先発注_発注先選択マスタ登録
'*	備考		:
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt

	afInsertHistoryHachusakiSentaku = False

	on error resume next

	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & "INSERT INTO M_履歴_仕入先発注_発注先選択 "
	xSql = xSql & "(発注元仕入先CD"
	xSql = xSql & ",発注元営業所CD"
	xSql = xSql & ",納品先企業CD"
	xSql = xSql & ",納品先店舗CD"
	xSql = xSql & ",発注先仕入先CD"
	xSql = xSql & ",発注不可フラグ"
	xSql = xSql & ",発注先営業所CD"
	xSql = xSql & ",ﾕｰｻﾞID"
	xSql = xSql & ",更新日付)"
	xSql = xSql & " "
	
	xSql = xSql & " SELECT "
	xSql = xSql & " M_仕入先発注_発注先選択.発注元仕入先CD"
	xSql = xSql & ",M_仕入先発注_発注先選択.発注元営業所CD"
	xSql = xSql & ",M_仕入先発注_発注先選択.納品先企業CD"
	xSql = xSql & ",M_仕入先発注_発注先選択.納品先店舗CD"
	xSql = xSql & ",M_仕入先発注_発注先選択.発注先仕入先CD"
	xSql = xSql & ",M_仕入先発注_発注先選択.発注不可フラグ"
	xSql = xSql & ",M_仕入先発注_発注先選択.発注先営業所CD"
	xSql = xSql & ",M_仕入先発注_発注先選択.ﾕｰｻﾞID"
	xSql = xSql & ",M_仕入先発注_発注先選択.更新日付"
	
	xSql = xSql & " FROM M_仕入先発注_発注先選択 "
	xSql = xSql & " LEFT JOIN WTM_営業所間取引設定 "
	xSql = xSql & "  ON M_仕入先発注_発注先選択.発注元仕入先CD = ? "
	Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '仕入先CD
	xSql = xSql & " AND M_仕入先発注_発注先選択.発注元営業所CD = ? "
	Call xParameterList.AddNumeric(session("wk_brccd"), 3, 0)   '営業所CD
	xSql = xSql & " AND M_仕入先発注_発注先選択.発注先仕入先CD = WTM_営業所間取引設定.取引仕入先CD "
	
	xSql = xSql & "  WHERE SESSIONID = ?"
	xSql = xSql & "    AND 作成日時 = ?"
    Call xParameterList.AddVarchar(apstrSessionId, 20)			'SESSIONID
    Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
	xSql = xSql & "    AND 基本発注先変更フラグ = 1 "
	xSql = xSql & "    AND M_仕入先発注_発注先選択.発注先営業所CD <> WTM_営業所間取引設定.取引営業所CD "
	
	xSql = xSql & "  GROUP BY "
	xSql = xSql & " M_仕入先発注_発注先選択.発注元仕入先CD"
	xSql = xSql & ",M_仕入先発注_発注先選択.発注元営業所CD"
	xSql = xSql & ",M_仕入先発注_発注先選択.納品先企業CD"
	xSql = xSql & ",M_仕入先発注_発注先選択.納品先店舗CD"
	xSql = xSql & ",M_仕入先発注_発注先選択.発注先仕入先CD"
	xSql = xSql & ",M_仕入先発注_発注先選択.発注不可フラグ"
	xSql = xSql & ",M_仕入先発注_発注先選択.発注先営業所CD"
	xSql = xSql & ",M_仕入先発注_発注先選択.ﾕｰｻﾞID"
	xSql = xSql & ",M_仕入先発注_発注先選択.更新日付"
	    
	
	'SQL実行
	If xSql <> "" Then
		If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afInsertHistoryHachusakiSentaku(meisai_ajax_update_vbs.asp)", apstrLogName, apblnConst_DebugMode)) Then
			Set xParameterList = Nothing
        	xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
			Exit Function
		End If
	End If
	
	call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xCnt)
	
	Set xParameterList = Nothing
		
	afInsertHistoryHachusakiSentaku = true
end function	

function afInsertJyushinKakuteisyoSoshinhoho
'************************************************************************
'*	ファイル名	: Sub afInsertJyushinKakuteisyoSoshinhoho
'*	版数		: 001
'*	機能概要	: M_仕入先発注_受注確定書送信方法登録
'*	備考		:
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt

	afInsertJyushinKakuteisyoSoshinhoho = False

	on error resume next

	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & "INSERT INTO M_仕入先発注_受注確定書送信方法 "
	xSql = xSql & "(発注元企業区分"
	xSql = xSql & ",発注元企業CD"
	xSql = xSql & ",発注元店舗CD"
	xSql = xSql & ",発注先仕入先CD"
	xSql = xSql & ",発注先営業所CD"
	xSql = xSql & ",送信方法区分"
	xSql = xSql & ",ﾕｰｻﾞID"
	xSql = xSql & ",更新日付)"
	xSql = xSql & " "
	xSql = xSql & " SELECT "
	xSql = xSql & " 2"
	xSql = xSql & ",取引仕入先CD"
	xSql = xSql & ",取引営業所CD"
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '仕入先CD
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(session("wk_brccd"), 3, 0)   '営業所CD	
	xSql = xSql & ",送信方法区分"
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(Session("LogonID"), 8)		'ﾕｰｻﾞID
	xSql = xSql & ",?"
    Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
	
	xSql = xSql & " FROM WTM_営業所間取引設定 "
	xSql = xSql & "  WHERE SESSIONID = ?"
	xSql = xSql & "    AND 作成日時 = ?"
    Call xParameterList.AddVarchar(apstrSessionId, 20)			'SESSIONID
    Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
	xSql = xSql & "    AND 取引設定変更フラグ = 1 "
	xSql = xSql & "    AND 取引設定フラグ = 1 "
	    
	'SQL実行
	If xSql <> "" Then
		If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afInsertJyushinKakuteisyoSoshinhoho(meisai_ajax_update_vbs.asp)", apstrLogName, apblnConst_DebugMode)) Then
			Set xParameterList = Nothing
        	xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
			Exit Function
		End If
	End If
	
	call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xCnt)
	
	Set xParameterList = Nothing
		
	afInsertJyushinKakuteisyoSoshinhoho = true
end function	

function afInsertHistoryJyushinKakuteisyoSoshinhoho
'************************************************************************
'*	ファイル名	: Sub afInsertHistoryJyushinKakuteisyoSoshinhoho
'*	版数		: 001
'*	機能概要	: M_履歴_仕入先発注_受注確定書送信方法登録
'*	備考		:
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt

	afInsertHistoryJyushinKakuteisyoSoshinhoho = False

	on error resume next

	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & "INSERT INTO M_履歴_仕入先発注_受注確定書送信方法 "
	xSql = xSql & "(発注元企業区分"
	xSql = xSql & ",発注元企業CD"
	xSql = xSql & ",発注元店舗CD"
	xSql = xSql & ",発注先仕入先CD"
	xSql = xSql & ",発注先営業所CD"
	xSql = xSql & ",送信方法区分"
	xSql = xSql & ",ﾕｰｻﾞID"
	xSql = xSql & ",更新日付)"
	xSql = xSql & " "
	xSql = xSql & " SELECT "
	xSql = xSql & " M_仕入先発注_受注確定書送信方法.発注元企業区分"
	xSql = xSql & ",M_仕入先発注_受注確定書送信方法.発注元企業CD"
	xSql = xSql & ",M_仕入先発注_受注確定書送信方法.発注元店舗CD"
	xSql = xSql & ",M_仕入先発注_受注確定書送信方法.発注先仕入先CD"
	xSql = xSql & ",M_仕入先発注_受注確定書送信方法.発注先営業所CD"
	xSql = xSql & ",M_仕入先発注_受注確定書送信方法.送信方法区分"
	xSql = xSql & ",M_仕入先発注_受注確定書送信方法.ﾕｰｻﾞID"
	xSql = xSql & ",M_仕入先発注_受注確定書送信方法.更新日付 "
	
	xSql = xSql & " FROM M_仕入先発注_受注確定書送信方法 "
	xSql = xSql & " LEFT JOIN WTM_営業所間取引設定 "
	xSql = xSql & "  ON M_仕入先発注_受注確定書送信方法.発注元企業CD = WTM_営業所間取引設定.取引仕入先CD "
	xSql = xSql & " AND M_仕入先発注_受注確定書送信方法.発注元店舗CD = WTM_営業所間取引設定.取引営業所CD "
	xSql = xSql & " AND M_仕入先発注_受注確定書送信方法.発注先仕入先CD = ? "
	Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '仕入先CD
	xSql = xSql & " AND M_仕入先発注_受注確定書送信方法.発注先営業所CD = ? "
	Call xParameterList.AddNumeric(session("wk_brccd"), 3, 0)   '営業所CD
	
	xSql = xSql & "  WHERE SESSIONID = ?"
	xSql = xSql & "    AND 作成日時 = ?"
    Call xParameterList.AddVarchar(apstrSessionId, 20)			'SESSIONID
    Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
	xSql = xSql & "    AND 取引設定変更フラグ = 1 "
	xSql = xSql & "    AND M_仕入先発注_受注確定書送信方法.送信方法区分 <> WTM_営業所間取引設定.送信方法区分 "
	    
	'SQL実行
	If xSql <> "" Then
		If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afInsertHistoryJyushinKakuteisyoSoshinhoho(meisai_ajax_update_vbs.asp)", apstrLogName, apblnConst_DebugMode)) Then
			Set xParameterList = Nothing
        	xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
			Exit Function
		End If
	End If
	
	call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xCnt)
	
	Set xParameterList = Nothing
		
	afInsertHistoryJyushinKakuteisyoSoshinhoho = true
end function	

function afUpdClearWkData()
'************************************************************************
'*	ファイル名	: Sub afUpdClearWkData
'*	版数		: 001
'*	機能概要	: ワーク更新（更新対象をクリア）
'*	備考		: 更新してページ遷移時のみ
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt
Dim xIdx

	afUpdClearWkData = False

	on error resume next

		
	Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & "UPDATE WTM_営業所間取引設定 "
	xSql = xSql & "SET "
	xSql = xSql & "  取引設定変更フラグ = 0"
	xSql = xSql & " ,基本発注先変更フラグ = 0"
	xSql = xSql & " "
	xSql = xSql & " WHERE SESSIONID = ?"
	Call xParameterList.AddVarchar(apstrSessionId, 20)			'ｾｯｼｮﾝID
	xSql = xSql & "   AND 作成日時 = ?"
	Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
	
	'SQL実行
	If xSql <> "" Then
		If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afUpdClearWkData(meisai_ajax_update_vbs.asp)", apstrLogName, apblnConst_DebugMode)) Then
			Set xParameterList = Nothing
        	xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
			Exit Function
		End If
	End If
		
	call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xCnt)
	
	Set xParameterList = Nothing
		
	afUpdClearWkData = true
end function

'************************************************************************
'*  関数名      : afChkTorihikiSetteiOtherDataExists
'*  機能概要    : 他ユーザ[取引設定]更新チェック
'*  引数        : 
'*  戻り値      : 
'*  備考        : 
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
Function afChkTorihikiSetteiOtherDataExists()
    Dim xSql
	Dim xParameterList

    afChkTorihikiSetteiOtherDataExists = False
    
    on error resume next

	Set xParameterList = New ParameterList
	
	xSql = ""
	
	If apintSetteiTaisyoKbn = P_CON_SHORI_MODE_HACHU Then
	'◆設定対象 自社⇒発注先仕入先
		xSql = xSql & " SELECT WTM_営業所間取引設定.取引仕入先CD "
		xSql = xSql & " FROM "
		xSql = xSql & "   WTM_営業所間取引設定 "
		xSql = xSql & "   LEFT JOIN M_仕入先発注_営業所関連 "
		xSql = xSql & "   ON M_仕入先発注_営業所関連.発注元仕入先CD = ? "
	    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '仕入先CD
		xSql = xSql & "   AND M_仕入先発注_営業所関連.発注元営業所CD = ? "
	    Call xParameterList.AddNumeric(session("wk_brccd"), 3, 0)  	'営業所CD		
		xSql = xSql & "   AND WTM_営業所間取引設定.取引仕入先CD = M_仕入先発注_営業所関連.発注先仕入先CD "
		xSql = xSql & "   AND WTM_営業所間取引設定.取引営業所CD = M_仕入先発注_営業所関連.発注先営業所CD "
		xSql = xSql & "   LEFT JOIN M_仕入先発注_締設定 "
		xSql = xSql & "   ON M_仕入先発注_締設定.発注元仕入先CD = ? "
	    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '仕入先CD
		xSql = xSql & "   AND M_仕入先発注_締設定.発注元営業所CD = ? "
	    Call xParameterList.AddNumeric(session("wk_brccd"), 3, 0)   '営業所CD	
		xSql = xSql & "   AND WTM_営業所間取引設定.取引仕入先CD = M_仕入先発注_締設定.発注先仕入先CD "
		xSql = xSql & "   AND WTM_営業所間取引設定.取引営業所CD = M_仕入先発注_締設定.発注先営業所CD "
		xSql = xSql & "   LEFT JOIN M_仕入先発注_発注書送信方法 "
		xSql = xSql & "   ON M_仕入先発注_発注書送信方法.発注元仕入先CD = ? "
	    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '仕入先CD
		xSql = xSql & "   AND M_仕入先発注_発注書送信方法.発注元営業所CD = ? "
	    Call xParameterList.AddNumeric(session("wk_brccd"), 3, 0)   '営業所CD	
		xSql = xSql & "   AND WTM_営業所間取引設定.取引仕入先CD = M_仕入先発注_発注書送信方法.発注先仕入先CD "
		xSql = xSql & "   AND WTM_営業所間取引設定.取引営業所CD = M_仕入先発注_発注書送信方法.発注先営業所CD "
		xSql = xSql & " WHERE "
		xSql = xSql & "   SESSIONID = ?"
		Call xParameterList.AddVarchar(apstrSessionId, 20)			'ｾｯｼｮﾝID
		xSql = xSql & "   AND 作成日時 = ?"
		Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
		xSql = xSql & "   AND 取引設定変更フラグ = 1 "
		xSql = xSql & "   AND (M_仕入先発注_営業所関連.更新日付>? "
		Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
		xSql = xSql & " 		OR "
		xSql = xSql & " 		M_仕入先発注_締設定.更新日付>? "
		Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
		xSql = xSql & " 		OR "
		xSql = xSql & " 		M_仕入先発注_発注書送信方法.更新日付>? "
		Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
		xSql = xSql & "       ) "
	else
	'◆設定対象 発注元仕入先⇒自社
		xSql = xSql & " SELECT WTM_営業所間取引設定.取引仕入先CD "
		xSql = xSql & " FROM "
		xSql = xSql & "   WTM_営業所間取引設定 "
		xSql = xSql & "   LEFT JOIN M_仕入先発注_営業所関連 "
		xSql = xSql & "   ON M_仕入先発注_営業所関連.発注先仕入先CD = ? "
	    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '仕入先CD
		xSql = xSql & "   AND M_仕入先発注_営業所関連.発注先営業所CD = ? "
	    Call xParameterList.AddNumeric(session("wk_brccd"), 3, 0)  	'営業所CD		
		xSql = xSql & "   AND WTM_営業所間取引設定.取引仕入先CD = M_仕入先発注_営業所関連.発注元仕入先CD "
		xSql = xSql & "   AND WTM_営業所間取引設定.取引営業所CD = M_仕入先発注_営業所関連.発注元営業所CD "
		xSql = xSql & "   LEFT JOIN M_仕入先発注_受注確定書送信方法 "
		xSql = xSql & "   ON M_仕入先発注_受注確定書送信方法.発注先仕入先CD = ? "
	    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '仕入先CD
		xSql = xSql & "   AND M_仕入先発注_受注確定書送信方法.発注先営業所CD = ? "
	    Call xParameterList.AddNumeric(session("wk_brccd"), 3, 0)   '営業所CD	
		xSql = xSql & "   AND WTM_営業所間取引設定.取引仕入先CD = M_仕入先発注_受注確定書送信方法.発注元企業CD "
		xSql = xSql & "   AND WTM_営業所間取引設定.取引営業所CD = M_仕入先発注_受注確定書送信方法.発注元店舗CD "
		xSql = xSql & " WHERE "
		xSql = xSql & "   SESSIONID = ?"
		Call xParameterList.AddVarchar(apstrSessionId, 20)			'ｾｯｼｮﾝID
		xSql = xSql & "   AND 作成日時 = ?"
		Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
		xSql = xSql & "   AND 取引設定変更フラグ = 1 "
		xSql = xSql & "   AND (M_仕入先発注_営業所関連.更新日付>? "
		Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
		xSql = xSql & " 		OR "
		xSql = xSql & " 		M_仕入先発注_受注確定書送信方法.更新日付>? "
		Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
		xSql = xSql & "       ) "	
	end if
	
	Select Case cfIsExistData_Param(xSql, xParameterList, "afChkTorihikiSetteiOtherDataExists(meisai_ajax_update_vbs.asp)apintSetteiTaisyoKbn:" & apintSetteiTaisyoKbn, Request("strLogName"), apblnConst_DebugMode)
	Case SQL_NG
		xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
		Set xParameterList = Nothing
        Exit Function
	Case SQL_SUCCESS
		xintKensaku = P_CON_MEISAI_OTHER_UPDATE_ERROR
		Set xParameterList = Nothing
        Exit Function
	Case SQL_DATA_NONE
		Set xParameterList = Nothing
	End Select

    afChkTorihikiSetteiOtherDataExists = True
    
End Function

'************************************************************************
'*  関数名      : afIsExistWkUpdateData
'*  機能概要    : 更新対象データ存在チェック
'*  引数        : 
'*  戻り値      : 
'*  備考        : 
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
Function afIsExistWkUpdateData()
    Dim xSql
	Dim xParameterList
	Dim xCnt

    afIsExistWkUpdateData = False
    
    on error resume next

	Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & " SELECT * FROM WTM_営業所間取引設定 "
	xSql = xSql & " WHERE "
	xSql = xSql & "   SESSIONID = ?"
	Call xParameterList.AddVarchar(apstrSessionId, 20)			'ｾｯｼｮﾝID
	xSql = xSql & "   AND 作成日時 = ?"
	Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
	xSql = xSql & "   AND (取引設定変更フラグ = 1 "
	xSql = xSql & "       OR 基本発注先変更フラグ = 1) "

	Select Case cfIsExistData_Param(xSql, xParameterList, "afIsExistWkUpdateData(meisai_ajax_update_vbs.asp)", Request("strLogName"), apblnConst_DebugMode)
	Case SQL_NG
		xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
		Set xParameterList = Nothing
        Exit Function
	Case SQL_DATA_NONE
		xintKensaku = P_CON_MEISAI_UPDATE_DATA_NONE
		Set xParameterList = Nothing
        Exit Function
	End Select
	
	Set xParameterList = Nothing	

    afIsExistWkUpdateData = True
    
End Function
'************************************************************************
'*  関数名      : afGetKihonKaijoAndMishimeDataShiiresaki
'*  機能概要    : 基本設定解除かつ発注F未締データ存在する仕入先取得
'*  引数        : 
'*  戻り値      : 
'*  備考        : 
'*  更新履歴    : Rev 14.6.24 新規作成 by tamura
'************************************************************************
Function afGetKihonKaijoAndMishimeDataShiiresaki()
    Dim xSql
	Dim xParameterList
    Dim xPageHoukou         
    Dim xRcdNumber
	Dim xIdx
	Dim xDataCount

    afGetKihonKaijoAndMishimeDataShiiresaki = False
    
    on error resume next

	Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & " SELECT 表示取引仕入先CD,取引仕入先名 FROM WTM_営業所間取引設定 "
	xSql = xSql & " WHERE "
	xSql = xSql & "   SESSIONID = ?"
	Call xParameterList.AddVarchar(apstrSessionId, 20)			'ｾｯｼｮﾝID
	xSql = xSql & "   AND 作成日時 = ?"
	Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
	xSql = xSql & "   AND (取引設定変更フラグ = 1 "
	xSql = xSql & "       OR 基本発注先変更フラグ = 1) "
	xSql = xSql & "   AND 基本発注先営業所CD IS NULL "
	xSql = xSql & "   AND EXISTS  "
	xSql = xSql & "   (SELECT * FROM N_発注F  "
	xSql = xSql & "     WHERE N_発注F.発注元仕入先CD = ? "
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '仕入先CD
	xSql = xSql & "       AND N_発注F.発注元営業所CD = ? "
    Call xParameterList.AddNumeric(session("wk_brccd"), 3, 0)   '営業所CD
	xSql = xSql & "       AND N_発注F.発注先仕入先CD = WTM_営業所間取引設定.取引仕入先CD "
	xSql = xSql & "       AND N_発注F.締フラグ = 0 "
	xSql = xSql & "       AND N_発注F.発注数量 > 0 "
	xSql = xSql & "       AND N_発注F.直倉区分 = 1 "
	xSql = xSql & "   ) "
	xSql = xSql & "   GROUP BY 表示取引仕入先CD,取引仕入先名 "
	xSql = xSql & "   ORDER BY 表示取引仕入先CD,取引仕入先名 "

	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apintMishimeShiiresakiDataCount, aparrMishimeShiiresakiData, "afGetKihonKaijoAndMishimeDataShiiresaki(meisai_ajax_update_vbs.asp)", Request("strLogName"), apblnConst_DebugMode)
	Case SQL_NG
		xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
		Set xParameterList = Nothing
        Exit Function
	End Select
		
	Set xParameterList = Nothing	

    afGetKihonKaijoAndMishimeDataShiiresaki = True
    
End Function
%>
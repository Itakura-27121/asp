<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common/format.asp"-->			            <% 'format関数ファイル(スクリプト作成) %>
<!--#INCLUDE FILE="../../common_t/vbs_sql.asp"-->	                <% '共通SQL関数 %>
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->	<% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<!--#INCLUDE FILE="../../common/ckintai.asp"-->
<!--#INCLUDE FILE="../tbf000/default_vbsfunction.asp"-->
<!--#INCLUDE FILE="../tbf000/default_const.asp"-->
<%
'************************************************************************
'*  ファイル名	: meisai_Ajax_Nippou.asp
'*  機能概要	: 勤怠ポータルの日報表示を行う
'*  備考		:
'*  更新履歴	: Rev 12.9.4 新規作成　by 高木
'*				: Rev 14.10.14 includeの見直し　by 江崎
'*              : Rev 20.5.28  No.112  テストデータ作成自動化 by 力久
'*              : Rev 22.11.19  V2A9-405 レスポンス向上対応 第1フェーズ with(nolock)追加対応 By 白水
'************************************************************************
%>
<!-- Rev 20.5.28 meisai_Ajax_Nippou.asp -->
<%
    
    Const P_CON_JIKAN_HYOJI_10SHIN = 1      '時間表示方法(10進(99.99)表示)
    Const P_CON_JIKAN_HYOJI_60SHIN = 2      '時間表示方法(60進(00:00)表示)

	Dim xIdx
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
	Dim apblnPrevGatsudoFlag	'前の日が前月度フラグ
	Dim apblnNextGatsudoFlag	'次の日が次月度フラグ
	Dim apintPrevShiftDay		'前の日のシフト日数
	Dim apintPrevShiftMonth		'前の日のシフト月数
	Dim apintNextShiftDay		'次の日のシフト日数
	Dim apintNextShiftMonth		'次の日のシフト月数
	Dim apcurYosanMoney			'予算金額
	Dim apcurJissekiMoney		'実績金額
	Dim apintLastDayOfMonth		'当月末日
	Dim apstrDay				'カレンダー用の「日」(シフト日数=99ならば99)

	Dim xWidth
	Dim xTableNm
	Dim xItemNm
	Dim xSelectItems
	Dim xGroupBy
	Dim xString
	Dim xIndex
	
	'引継値格納変数
	Dim apstrLogonKigyoCd		'ログオン企業CD
	Dim apstrLogonKigyoType		'ログオン企業種別
	Dim apstrLogonUserId		'ログオンユーザID
	Dim apstrSelKigyoCd			'選択企業CD
	Dim apstrTenpoIndexCsv		'対象店舗インデックスのCSV
	Dim apstrUriageDate			'売上日(yyyy/mm/dd)
	Dim apintKessanDay			'決算日(d)
	Dim apintShiftMonth			'シフト月数
	Dim apintShiftDay			'シフト日数
	Dim apintBunsekiKingaku		'分析金額
	Dim apstrFcMode				'FCモード
	Dim apintJikanHyojiHouhou   '時間表示方法
    Dim aplngKintaiMasterInfo() '勤怠基本マスタ
	Dim apstrSelKigyoCd_0       '選択企業CD
	Dim apstrSelTenpoCd_0       '選択店舗CD
	
	'『M_環境設定_勤怠_日報設定』のデータ保持用配列
	' 列0 : 項目ID
	' 列1 : 表示項目名
	' 列2 : テーブル名
	' 列3 : 項目名
	' 列4 : 基準値_比率			'-- "* 100"表示ﾌﾗｸﾞ
	Dim apSettingCnt
	Dim apSettingTbl()
	
	'日報表示用データ配列
	' 列0 : 表示項目名
	' 列1 : 表示値
	Dim apDispDataTbl()
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	apstrLogonKigyoCd   = Trim(CStr(Request("hidLogonKigyoCd")))
	apstrLogonKigyoType = Trim(CStr(Request("hidLogonKigyoType")))
	apstrLogonUserId    = Trim(CStr(Request("hidLogonUserId")))
	apstrSelKigyoCd     = Trim(CStr(Request("hidSelKigyoCd")))
	apstrTenpoIndexCsv  = Trim(CStr(Request("hidTenpoIndexCsv")))
	apstrFcMode         = Trim(CStr(Request("hidFcMode")))
	apstrUriageDate     = Trim(CStr(Request("hidDefaultDay")))
	apintKessanDay      = CInt(Trim(CStr(Request("hidKessanDay"))))
	apintShiftMonth     = CInt(Trim(CStr(Request("hidShiftMonth"))))
	apintShiftDay       = CInt(Trim(CStr(Request("hidShiftDay"))))
	apintBunsekiKingaku = CInt(Trim(CStr(Request("hidBunsekiKingaku"))))
    apintJikanHyojiHouhou = CInt(Trim(CStr(Request("hidJikanHyojiHouhou"))))
	'日付の整形
	If apintShiftMonth <> 0 Then
		apstrUriageDate = Format(DateAdd("m", apintShiftMonth, apstrUriageDate), "yyyy/mm/dd")
	End If
	apintLastDayOfMonth = Day(DateAdd("d", -1, DateAdd("m", 1, Left(apstrUriageDate, 7) & "/01")))
	If apintShiftDay = 99 Then
		apstrDay = "99"
		apintShiftDay = apintLastDayOfMonth - CInt(Right(apstrUriageDate, 2))
	End If
	If apintShiftDay <> 0 Then
		apstrUriageDate = Format(DateAdd("d", apintShiftDay, apstrUriageDate), "yyyy/mm/dd")
	End If
	apintLastDayOfMonth = Day(DateAdd("d", -1, DateAdd("m", 1, Left(apstrUriageDate, 7) & "/01")))
	If apstrDay <> "99" Then
		apstrDay = Right(apstrUriageDate, 2)
	End If

	'DB接続
	If cfConnectDatabase = False Then Response.End()    
	
	'-- 店舗選択時、企業CD・店舗CDを取得
	apstrSelKigyoCd_0 = 0
	apstrSelTenpoCd_0 = 0
	If (InStr(apstrTenpoIndexCsv, ",") = 0) Then

		if Not afGetKigyoCdFromTenpoIndex(apstrSelKigyoCd_0, apstrSelTenpoCd_0) then Response.End()   
    
        '勤怠マスタ情報取得
        If Not afSelectKintaiMaster(CLng(apstrSelKigyoCd_0), CLng(apstrSelTenpoCd_0), aplngKintaiMasterInfo) Then
            Response.End()
        End If        
        apintJikanHyojiHouhou = CLng(aplngKintaiMasterInfo(P_CON_COL_KINTAI_MASTER_TIME_DISPLAY_METHOD, 0))

	end if
    
	
	'--------------------------------------------------------
	' 『M_環境設定_勤怠_日報設定』からデータ取得
	'--------------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT M_環境設定_勤怠_日報設定.項目ID"
	xSql = xSql & "     , MNT_環境設定_出力可能項目.表示項目名"
	xSql = xSql & "     , MNT_環境設定_出力可能項目.テーブル名"
	xSql = xSql & "     , MNT_環境設定_出力可能項目.項目名"
	xSql = xSql & "     , MNT_環境設定_出力可能項目.基準値_比率"
	xSql = xSql & "  FROM M_環境設定_勤怠_日報設定"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       MNT_環境設定_出力可能項目"
	xSql = xSql & "    ON M_環境設定_勤怠_日報設定.項目ID = MNT_環境設定_出力可能項目.項目ID"
	xSql = xSql & "   AND MNT_環境設定_出力可能項目.ｼｽﾃﾑID = " & SYS_PORTAL_ID_KINTAI
	xSql = xSql & " WHERE M_環境設定_勤怠_日報設定.企業CD = (SELECT MAX(企業CD) FROM M_環境設定_勤怠_日報設定 WHERE 企業CD IN (0, " & apstrLogonKigyoCd & "))"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       M_環境設定_勤怠_日報設定.表示順"
	xSql = xSql & "     , M_環境設定_勤怠_日報設定.項目ID"
	Select Case cfMkArraySearchData(xSql, apSettingCnt, apSettingTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(meisai_Ajax_Nippou.asp):" & err.Description & "【SQL】" & xSql, "Error", "taf000")	
			Response.End()
		Case SQL_DATA_NONE
			apSettingCnt = "0"
		Case SQL_SUCCESS
			Redim apDispDataTbl(1, UBound(apSettingTbl, 2))
	End Select
	
	'--------------------------------------------------------
	' 表示用データ取得(ユーザ設定)
	'--------------------------------------------------------
	If CInt(apSettingCnt) > 0 Then
		For xIdx = 0 To UBound(apSettingTbl, 2)
		
			xTableNm		= apSettingTbl(2, xIdx)
			xItemNm			= apSettingTbl(3, xIdx)
			xSelectItems	= ""
			xGroupBy		= ""
			
			select case xItemNm
			case "人件費", "ｼﾌﾄ人件費"
				xSelectItems = "	,VM_店舗別勤怠設定.金額計算端数"
			case else
			end select

			xSql = ""
			xSql = xSql & " SELECT"
			xSql = xSql & "		IsNull(Sum(IsNull(" & xTableNm & "." & xItemNm & ", 0)), 0)"
			xSql = xSql & xSelectItems
			'-- From
			xSql = xSql & " FROM " & xTableNm & " WITH(NOLOCK) "
			xSql = xSql & " INNER JOIN"
			xSql = xSql & "       (" & cfGetSelectedTenpoSql(apstrFcMode, apstrLogonKigyoCd, apstrLogonUserId, 9, apstrSelKigyoCd, apstrTenpoIndexCsv)
			xSql = xSql & "       ) WK_選択店舗"
			xSql = xSql & "    ON " & xTableNm & ".企業CD = WK_選択店舗.企業CD"
			xSql = xSql & "   AND " & xTableNm & ".店舗CD = WK_選択店舗.店舗CD"
			select case xItemNm
			case "人件費", "ｼﾌﾄ人件費"
				'-- 人件費端数設定取得
				xSql = xSql & " LEFT JOIN"
				xSql = xSql & "			VM_店舗別勤怠設定"
				xSql = xSql & "		ON	WK_選択店舗.企業CD = VM_店舗別勤怠設定.企業CD"
				xSql = xSql & "		AND WK_選択店舗.店舗CD = VM_店舗別勤怠設定.店舗CD"
				
				xGroupBy = "GROUP BY VM_店舗別勤怠設定.金額計算端数"
			case else
			end select
			'-- WHERE
			xSql = xSql & " WHERE " & xTableNm & ".売上日 = '" & apstrUriageDate & "'"
			
			'-- GROUP BY
			xSql = xSql & xGroupBy
			
			'-- 項目名変換
			select case xTableNm
			case "VE_人員配置"
				xSql = Replace(xSql, ".売上日",".年月日")
			end select
			
			Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "(meisai_Ajax_Nippou.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
				Response.End()
			Case SQL_DATA_NONE
				apDispDataTbl(0, xIdx) = apSettingTbl(1, xIdx)
				apDispDataTbl(1, xIdx) = "0"
			Case SQL_SUCCESS
				apDispDataTbl(0, xIdx) = apSettingTbl(1, xIdx)
				
				if ISNULL(xTempTbl(0, 0)) or xTempTbl(0, 0) = "" then
					xString = 0
				else
					If (apSettingTbl(4, xIdx) = "1") Then
						'-- 取得データ * 100
						xString = CCur(xTempTbl(0, 0)) * 100
						xIndex	= 2
					else
						xString = CCur(xTempTbl(0, 0))
						select case xItemNm
						case "労働時間予定比"
							xIndex	= 2
						case else
							xIndex	= 0
						end select
					End If
				end if
				
				select case xItemNm
				case "実労働時間", "労働時間予定"
					'-- 四捨五入して小数点第２位まで表示
					apDispDataTbl(1, xIdx) = cfIIf(xString = 0, 0 , FormatNumber(xString, 2))
				
				case "人件費", "ｼﾌﾄ人件費"
					'-- 人件費端数処理
					if ISNULL(xTempTbl(1, 0)) or xTempTbl(1, 0) = "" then
						apDispDataTbl(1, xIdx) = cfIIf(xString = 0, 0 , FormatNumber(cfRoundNumber(0, xString), 0))
					else
						apDispDataTbl(1, xIdx) = cfIIf(xString = 0, 0 , FormatNumber(	cfRoundNumber(Cint(xTempTbl(1, 0)), xString), 0))
					end if
						
				case else
					apDispDataTbl(1, xIdx) = cfIIf(xString = 0, 0 , FormatNumber(xString, xIndex))

				end select
			End Select
		Next
	End If
            
	'DB接続解除
	Call cfCloseDatabase
	
	'--------------------------------------------------------
	' 日付移動により月度が変わるか判断
	'--------------------------------------------------------
	Dim xintNowDay
	Dim xintLastDay
	xintNowDay = CInt(Right(apstrUriageDate, 2))
	If apintKessanDay = 99 Then
		'当月の末日を取得
		xintLastDay = CInt(Right(Format(DateAdd("d", -1, DateAdd("m", 1, Left(apstrUriageDate, 7) & "/01")), "yyyy/mm/dd"), 2))
	Else
		xintLastDay = apintKessanDay
	End If
	'画面制御変数の初期化
	apblnPrevGatsudoFlag = False
	apblnNextGatsudoFlag = False
	apintPrevShiftDay    = apintShiftDay-1
	apintPrevShiftMonth  = apintShiftMonth
	apintNextShiftDay    = apintShiftDay+1
	apintNextShiftMonth  = apintShiftMonth
	'次の日が次月度に含まれる場合
	If (xintNowDay = xintLastDay) Then
		apblnNextGatsudoFlag = True
		If apintKessanDay = 99 Then
			apintNextShiftDay = apintNextShiftDay - xintLastDay
		Else
''			apintNextShiftDay = apintNextShiftDay - CInt(Right(Format(DateAdd("d", -1, DateAdd("m", 1, Left(apstrUriageDate, 7) & "/01")), "yyyy/mm/dd"), 2))
			apintNextShiftDay = apintNextShiftDay - 31
		End If
		apintNextShiftMonth  = apintNextShiftMonth + 1
	End If
	'前の日が前月度に含まれる場合
	If (apintKessanDay = 99 And xintNowDay = 1) Or ((xintLastDay + 1) = xintNowDay) Then
		apblnPrevGatsudoFlag = True
''		apintPrevShiftDay    = apintPrevShiftDay + CInt(Right(Format(DateAdd("d", -1, Left(apstrUriageDate, 7) & "/01"), "yyyy/mm/dd"), 2))
		apintPrevShiftDay    = apintPrevShiftDay + 31
		apintPrevShiftMonth  = apintPrevShiftMonth - 1
	End If
	
	
	'--------------------------------------------------------
	' HTML作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"

	If (cfEqDeviceType(G_CON_DEVICE_PC) = True) then
		xWidth = "150px"
	else
		xWidth = "175px"
	end if
%>

<table class="tbl_radius tbl_border" style="width:297px;">
	<%
	'****** 日報ヘッダ ******
	%>
	<colgroup>
		<col width="<%= xWidth %>">
		<col >
	</colgroup>
	<tr>
		<td colspan="2" id="idNippouHeader" nowrap>
			<img src="../tbf000/images/tb_arrow_left.gif"	class="ShiftButtonPrev img_button" alt="前の日へ" WIDTH="26" HEIGHT="25">
			<img src="../tbf000/images/tb_arrow_right.gif"	class="ShiftButtonNext img_button" alt="次の日へ" WIDTH="26" HEIGHT="25">
			<select id="idNippouHeaderY" class="NippouHeaderSelect" onchange="afChangeNippouHeader()">
				<% Call csMakeNumberList((Year(Now)-2), (Year(Now)+1), 4, Left(apstrUriageDate, 4), NULL) %>
			</select>/<select id="idNippouHeaderM" class="NippouHeaderSelect" onchange="afChangeNippouHeader()">
				<% Call csMakeNumberList(1, 12, 2, Mid(apstrUriageDate, 6, 2), NULL) %>
			</select>/<select id="idNippouHeaderD" class="NippouHeaderSelect" onchange="afChangeNippouHeader()">
				<% Call csMakeNumberList(1, apintLastDayOfMonth, 2, apstrDay, NULL) %>
				<%
				If apstrDay = "99" Then
					Response.Write "<option value=""99"" selected>末日</option>" & vbCrLf
				Else
					Response.Write "<option value=""99"">末日</option>" & vbCrLf
				End If
				%>
			</select>日報
		</td>
	</tr>
	<input type="hidden" id="hidNippouHeaderShiftMonth" value="<%= apintShiftMonth%>">
	<input type="hidden" id="hidNippouHeaderPrevShiftMonth" value="<%= apintPrevShiftMonth%>">
	<input type="hidden" id="hidNippouHeaderNextShiftMonth" value="<%= apintNextShiftMonth%>">
	<input type="hidden" id="hidNippouHeaderPrevShiftDay"   value="<%= apintPrevShiftDay%>">
	<input type="hidden" id="hidNippouHeaderNextShiftDay"   value="<%= apintNextShiftDay%>">
	<input type="hidden" id="hidNippouHeaderPrevGatsudoFlg" value="<%= cfIIf(apblnPrevGatsudoFlag, "true", "false")%>">
	<input type="hidden" id="hidNippouHeaderNextGatsudoFlg" value="<%= cfIIf(apblnNextGatsudoFlag, "true", "false")%>">

	<%
	'****** ユーザ設定項目 ******
	If CInt(apSettingCnt) > 0 Then
		For xIdx = 0 To UBound(apDispDataTbl, 2)
		%>
			<tr>
				<td class="cell_header">
					<span><%= apDispDataTbl(0, xIdx) %></span>
				</td>
				<td class="cell_field">
					<%
					If (InStr(apDispDataTbl(0, xIdx), "率") > 0) Or (InStr(apDispDataTbl(0, xIdx), "比") > 0) Then
						'比率項目の場合
						%>
						<span><%= apDispDataTbl(1, xIdx) %>%</span>
					<%
					ElseIf (InStr(apDispDataTbl(0, xIdx), "時間") > 0 AND apintJikanHyojiHouhou = P_CON_JIKAN_HYOJI_60SHIN) Then
					%>
						<span><%= cfConvertDecimalToSexagesimal(CDbl(apDispDataTbl(1, xIdx))) %></span>
					<%
					Else
					%>
						<span><%= apDispDataTbl(1, xIdx) %></span>
					<%
					End If
					%>
				</td>
			</tr>
		<%
		Next
	End If
	%>
</table>
<Input type="hidden" id="idHidNippouDate" value="<%= apstrUriageDate%>">

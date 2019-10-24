<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="tc_calender_html.asp"-->
<%
Response.Charset = "Shift_JIS"
Response.Clear()
'************************************************************************
'*  ファイル名  : tc_calender_seisan_planed_actual_ajax.asp
'*  機能概要    : 反映元生産計画日/実績日カレンダーのajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
	
agblnDebugMode = False
'agblnDebugMode = True
agstrLogName = "tc_calender"

'JavaScriptからの引継項目
Dim apstrSecond
Dim apintFcMode
Dim apintTenpoKbn
Dim apstrKitenDay
Dim apstrKigyo
Dim apstrTenpo
Dim apstrNengetsu
Dim apintMinYear
Dim apintMinMonth
Dim apintMaxYear
Dim apintMaxMonth

'日別の要編集項目
Dim aparrDateTblAttribute() '<table>タグ用属性リスト
Dim aparrDayClassList()     '日のCSSクラスのリスト
Dim aparrValue1List()       '上段に表示する値のリスト
Dim aparrValue2List()       '下段に表示する値のリスト
Dim aparrClickableList()    '日付全体がクリック可能か否かのリスト
Dim aparrClickable1List()   '上段がクリック可能か否かのリスト
Dim aparrClickable2List()   '下段がクリック可能か否かのリスト

'月別(?)の要編集項目
Dim apstrText1              '下部説明（値1）
Dim apstrText2              '下部説明（値2）
Dim apstrMessage            '下部メッセージ

'カレンダー用変数
Dim aparrDayList()          '日のリスト（※asInitParameterで初期化される）
Dim apstrDateStart          '表示月の開始日
Dim apstrDateEnd            '表示月の終了日
Dim apintWeekNum            '表示月の週数
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not cfValidateSessionConnection() Then
		Err.Raise 9999, , "Session Timeout"
	End If
	
	'--------------------------------------------------------
	' パラメータ読込と変数初期化
	'--------------------------------------------------------
	Call asInitParameter()
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Call csOutputLogTxt(err.number, "(tc_calender_seisan_planed_actual_ajax.asp):DB接続エラー", "Error", SESSION("PROCID"))
		Err.Raise 9999, , "cfConnectDatabase Failed"
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	If afMain() Then
		'DB接続解除
		Call cfCloseDatabase()
		
		'--------------------------------------------------------
		' カレンダーHTML作成
		'--------------------------------------------------------
		Response.Clear()
		Response.ContentType = "text/html"
		Response.Charset = "Shift_JIS"
		Call csCreateHtml_TgCalender(apstrNengetsu, _
									 apintMinYear, _
									 apintMinMonth, _
									 apintMaxYear, _
									 apintMaxMonth, _
									 apintWeekNum, _
									 aparrDayList, _
									 aparrDayClassList, _
									 aparrDateTblAttribute, _
									 aparrValue1List, _
									 aparrValue2List, _
									 aparrClickableList, _
									 aparrClickable1List, _
									 aparrClickable2List, _
									 apstrText1, _
									 apstrText2, _
									 apstrMessage, _
									 apstrSecond)
	Else
		'DB接続解除
		Call cfCloseDatabase()
		
		Response.Clear()
		Response.ContentType = "text/html"
		Response.Charset = "Shift_JIS"
%>
<div style="width:760px; margin-top:20px; margin-bottom:20px;">
	<div class="forMessage" style="text-align:center;"><% cwStr(MSG_ERR001) %></div>
</div>
<%
	End If
	
	
Sub asInitParameter()
'************************************************************************
'*  関数名      : Sub asInitParameter()
'*  機能概要    : パラメータ読込と変数初期化
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
Dim xEndDay
Dim xDayOffset
Dim xTmpDay
Dim xIdx
	
	apstrSecond		 = cfRequestToCStr("strSecond")
	apintFcMode		 = cfRequestToCLng("intFcMode", 0)
	apintTenpoKbn	 = cfRequestToCLng("intTenpoKubun", 9)
	apstrKitenDay	 = cfRequestToCStr("strKitenDay")
	apstrKigyo		 = cfRequestToCStr("strKigyo")
	apstrTenpo		 = cfRequestToCStr("strTenpo")
	apstrNengetsu	 = cfRequestToCStr("strNengetsu")
	apintMinYear	 = cfRequestToCLng("intMinYear", 1900)
	apintMinMonth	 = cfRequestToCLng("intMinMonth", 1)
	apintMaxYear	 = cfRequestToCLng("intMaxYear", 2999)
	apintMaxMonth	 = cfRequestToCLng("intMaxMonth", 12)
	apstrDateStart	 = apstrNengetsu & "/01"
	apstrDateEnd	 = cfFormatDateYMD(DateAdd("d", -1, DateAdd("m", 1, apstrDateStart)))
	xEndDay			 = CLng(cfDay(apstrDateEnd))
	apintWeekNum	 = cfRoundNumberFormat(0, CCur(xEndDay + Weekday(apstrDateStart) - 1) / 7)
	xDayOffset		 = 1 - Weekday(apstrDateStart)
	ReDim aparrDayList(7 * apintWeekNum)
	ReDim aparrDayClassList(7 * apintWeekNum)
	ReDim aparrDateTblAttribute(7 * apintWeekNum)
	ReDim aparrValue1List(7 * apintWeekNum)
	ReDim aparrValue2List(7 * apintWeekNum)
	ReDim aparrClickableList(7 * apintWeekNum)
	ReDim aparrClickable1List(7 * apintWeekNum)
	ReDim aparrClickable2List(7 * apintWeekNum)
	For xIdx = 1 To (7 * apintWeekNum)
		xTmpDay = (xIdx + xDayOffset)
		If xTmpDay >= 1 And xTmpDay <= xEndDay Then
			aparrDayList(xIdx) = CStr(xTmpDay)
			aparrDayClassList(xIdx) = "cell_dayHead" & Weekday(apstrNengetsu & "/" & Right("00" & xTmpDay, 2))
			aparrDateTblAttribute(xIdx) = " class=""tbl_day"" style=""height:50px"" width=""100%"""
		Else
			aparrDayList(xIdx) = ""
			aparrDayClassList(xIdx) = ""
			aparrDateTblAttribute(xIdx) = " class=""noneday"" style=""height:50px"" width=""100%"""
		End If
		aparrValue1List(xIdx) = ""
		aparrValue2List(xIdx) = ""
		aparrClickableList(xIdx) = False
		aparrClickable1List(xIdx) = False
		aparrClickable2List(xIdx) = False
	Next
	
End Sub

Function afMain()
'************************************************************************
'*  関数名      : Function afMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : True:成功時 False:失敗時
'*  備考        : 
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
Dim xSql
Dim xParameterList
Dim xDBResult
Dim xResultIdx
Dim xTmpDay
Dim xIdx
    
    afMain = False
    
    Set xParameterList = New ParameterList
    'SQL文(祝祭日対応)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [年月日]"
    xSql = xSql & " FROM [M_祝祭日]"
    xSql = xSql & " WHERE [年月日] BETWEEN ? AND ?"
    Call xParameterList.AddVarchar(apstrDateStart, 10)  '年月日:varchar(10)
    Call xParameterList.AddVarchar(apstrDateEnd, 10)    '年月日:varchar(10)
    
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afMain(tc_calender_seisan_planed_actual_ajax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        For xResultIdx = 0 To xDBResult.RecordCnt - 1
            xTmpDay = CStr(cfTryCLng(cfDay(xDBResult.RecordTbl(0, xResultIdx)), 0))
            For xIdx = 1 To (7 * apintWeekNum)
                If aparrDayList(xIdx) = xTmpDay Then
                    aparrDayClassList(xIdx) = "cell_dayHead0" '祝祭日の設定
                    Exit For
                End If
            Next
        Next
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
    'SQL文(計画金額取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [年月日]"
    xSql = xSql & ",ROUND(SUM([売価金額]) / 1000, 0) AS 計画金額"
    xSql = xSql & " FROM [C_日別生産計画F]"
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & " AND [店舗CD] = ?"
    xSql = xSql & " AND [年月日] BETWEEN ? AND ?"
    xSql = xSql & " GROUP BY"
    xSql = xSql & " [年月日]"
    Call xParameterList.AddNumeric(apstrKigyo, 8, 0)    '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apstrTenpo, 4, 0)    '店舗CD:Numeric(4, 0)
    Call xParameterList.AddVarchar(apstrDateStart, 10)  '年月日:varchar(10)
    Call xParameterList.AddVarchar(apstrDateEnd, 10)    '年月日:varchar(10)
    
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afMain(tc_calender_seisan_planed_actual_ajax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        For xResultIdx = 0 To xDBResult.RecordCnt - 1
            xTmpDay = CStr(cfTryCLng(cfDay(xDBResult.RecordTbl(0, xResultIdx)), 0))
            For xIdx = 1 To (7 * apintWeekNum)
                If aparrDayList(xIdx) = xTmpDay Then
                    aparrValue1List(xIdx) = cfFormatCommaNumber(xDBResult.RecordTbl(1, xResultIdx), 0)
                    aparrClickable1List(xIdx) = True
                    Exit For
                End If
            Next
        Next
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
    'SQL文(実績金額取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [年月日]"
    xSql = xSql & ",ROUND(SUM([売価金額]) / 1000, 0) AS 実績金額"
    xSql = xSql & " FROM [C_日別生産実績F]"
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & " AND [店舗CD] = ?"
    xSql = xSql & " AND [年月日] BETWEEN ? AND ?"
    xSql = xSql & " AND [ﾒﾆｭｰCD] <> '0'"
    xSql = xSql & " GROUP BY"
    xSql = xSql & " [年月日]"
    Call xParameterList.AddNumeric(apstrKigyo, 8, 0)    '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apstrTenpo, 4, 0)    '店舗CD:Numeric(4, 0)
    Call xParameterList.AddVarchar(apstrDateStart, 10)  '年月日:varchar(10)
    Call xParameterList.AddVarchar(apstrDateEnd, 10)    '年月日:varchar(10)
    
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afMain(tc_calender_seisan_planed_actual_ajax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        For xResultIdx = 0 To xDBResult.RecordCnt - 1
            xTmpDay = CStr(cfTryCLng(cfDay(xDBResult.RecordTbl(0, xResultIdx)), 0))
            For xIdx = 1 To (7 * apintWeekNum)
                If aparrDayList(xIdx) = xTmpDay Then
                    aparrValue2List(xIdx) = cfFormatCommaNumber(xDBResult.RecordTbl(1, xResultIdx), 0)
                    aparrClickable2List(xIdx) = True
                    Exit For
                End If
            Next
        Next
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    apstrText1 = "計画金額"
    apstrText2 = "実績金額"
    apstrMessage = "※金額単位（千円）<br>※ロス金額は含んでいません。"
    
    afMain = True
    
End Function
%>

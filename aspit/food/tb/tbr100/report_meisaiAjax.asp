<!-- report_meisaiAjax.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_sub.asp"-->		<% 'VBScript標準関数ファイル（任意追加機能） %>
<!--#INCLUDE FILE="../../common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../tbr100/default_Common.asp"-->
<!--#INCLUDE FILE="../tbr100/default_Control.asp"-->
<!--#INCLUDE FILE="../tbr100/report_Control.asp"-->
<%
'************************************************************************
'*	ファイル名		: report_meisaiAjax.asp
'*	機能概要		: 勤怠集計表(部署)：明細表示Ajax処理のasp
'*	備考			:
'*  更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'*  　　　　　      : Rev 14.11.21 HTTP500エラー対応(include見直し) by 江崎
'*	                : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*	                : Rev 15.9.18 【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'*	                : Rev 19.3.1   No.17_088 勤怠大改修PJ_2次（s-682） by 吉村み
'************************************************************************
Dim apKintaiDataListCnt		'勤怠データ数
Dim apKintaiDataListTbl()	'勤怠データリスト
Dim apstrTenpo				'店舗INDEXのリスト
Dim apintTenpoPageBreakKbn	'店舗改頁区分
Dim apstrKigyoName			'企業名ラベル
Dim apblnButtonPrevVisible
Dim apblnButtonNextVisible
Dim apblnIsMeisaiNotFound

'時間表示方法
Const P_CON_JIKAN_HYOUKI_10	            = 1	 '1：10進法
Const P_CON_JIKAN_HYOUKI_60	            = 2	 '2：60進法

	'明細出力処理
	If asReportMeisaiMainLogic() Then
		'HTMLを作成
		Call asCreateHtmlMeisaiAjax()
	Else
		Call asCreateHtmlMeisaiAjax_Error()
	End If
	
Function asReportMeisaiMainLogic()
'************************************************************************
'*	関数名			: Function asReportMeisaiMainLogic
'*	機能概要		: 勤怠集計表(部署)明細出力処理
'*	引数			: ByRef rListTbl：リストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'*	                : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*	                : Rev 15.9.18 【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'************************************************************************
Dim xstrSessionId			'SESSIONID
Dim xstrCreateDate			'作成日時
Dim xstrServerName			'ｻｰﾊﾞｰ名
Dim xintDirection
Dim xTenpoNameListCnt
Dim xTenpoNameListTbl()
Dim xIdx
	
	asReportMeisaiMainLogic = False
	
	'セッションチェック
	If Not cfSessionCheck_t() Then
		Exit Function
	End If
	
	'POSTされた値を取得
	xstrSessionId			 = CStr(Trim(CStr(Request("strSessionId"))))
	xstrCreateDate			 = CStr(Trim(CStr(Request("strCreateDate"))))
	xstrServerName			 = CStr(Trim(CStr(Request("strServerName"))))
	apstrTenpo				 = CStr(Trim(CStr(Request("strTenpo"))))
	apintTenpoPageBreakKbn	 = CLng(Trim(CStr(Request("intTenpoPageBreakKbn"))))
	xintDirection			 = CLng(Trim(CStr(Request("intDirection"))))
	apstrKigyoName = ""
	Call asOutputDebugModeLogMessage("asReportMeisaiMainLogic(report_meisaiAjax.asp)" & vbCrLf & _
									":xstrSessionId=" & xstrSessionId & vbCrLf & _
									",xstrCreateDate=" & xstrCreateDate & vbCrLf & _
									",xstrServerName=" & xstrServerName & vbCrLf & _
									",apstrTenpo=" & apstrTenpo & vbCrLf & _
									",apintTenpoPageBreakKbn=" & apintTenpoPageBreakKbn & vbCrLf & _
									",xintDirection=" & xintDirection)
	
	If Not(cfConnectDatabase) Then
		apstrMessage = MSG_ERR001
		'エラーログ
		apstrDetail = "asReportMeisaiMainLogic(report_meisaiAjax.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	'店舗リスト取得
	If Not(apblnIsTenpo) And apintTenpoPageBreakKbn = 1 Then
		If Not(afGetWorkTenpoNameList(xstrSessionId, xstrCreateDate, xstrServerName, xTenpoNameListTbl, xTenpoNameListCnt)) Then
			Exit Function
		End If
		If xTenpoNameListCnt > 1 Then
			For xIdx = 0 To UBound(xTenpoNameListTbl, 2)
				If CStr(xTenpoNameListTbl(0, xIdx)) = apstrTenpo Then
					xIdx = xIdx + xintDirection
					If xIdx < 0 Then
						xIdx = 0
					End If
					If xIdx > UBound(xTenpoNameListTbl, 2) Then
						xIdx = UBound(xTenpoNameListTbl, 2)
					End If
					apstrTenpo = CStr(xTenpoNameListTbl(0, xIdx))
					apblnButtonPrevVisible = (xIdx > 0)
					apblnButtonNextVisible = (xIdx < UBound(xTenpoNameListTbl, 2))
					Exit For
				End If
			Next
		End If
	End If
	
	'明細データリスト取得
	If Not(afGetMeisaiDataList(xstrSessionId, xstrCreateDate, xstrServerName, apstrTenpo, apintTenpoPageBreakKbn, apKintaiDataListTbl, apKintaiDataListCnt)) Then
		Call cfCloseDatabase
		Exit Function
	End If
	
	Call cfCloseDatabase
	
	asReportMeisaiMainLogic = True
	
End Function

Sub asCreateHtmlMeisaiAjax()
'************************************************************************
'*	関数名			: Sub asCreateHtmlMeisaiAjax
'*	機能概要		: 結果HTMLの作成
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'*	                : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*	                : Rev 15.9.18 【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'*	                : Rev 19.3.1   No.17_088 勤怠大改修PJ_2次（s-682） by 吉村み
'************************************************************************
Dim xHallName
Dim xKitchenName
Dim xKigyoName
Dim xBreakKigyo
Dim xBreakKey
Dim xJikanHyojiHouhou   '時間表示方法(店舗ごと)
Dim xSumKintai12	    '合計：人数
Dim xSumKintai13	    '合計：実労働時間
Dim xSumKintai14	    '合計：人件費
Dim xSumKintai15	    '合計：売上
Dim xSumKintai16	    '合計：構成比
Dim xSumKintai17	    '合計：人時売上高
Dim xSumKintai18	    '合計：客数
Dim xSumKintai19	    '合計：人時接客数
Dim xSumKintai20	    '合計：ﾎｰﾙ時間
Dim xSumKintai21	    '合計：ﾎｰﾙ人件費
Dim xSumKintai22	    '合計：ｷｯﾁﾝ時間
Dim xSumKintai23	    '合計：ｷｯﾁﾝ人件費
Dim xOutSum
Dim xIdxMeisai
Dim xIdx
	xBreakKigyo = ""
	xBreakKey = ""

Dim xblnLinkVisible
    xblnLinkVisible = true
%>
	<div id="divKintaiMeisai" class="clearfix" style="margin-top: 5px">
		<%
		If apKintaiDataListCnt > 0 Then
		%>
		<table class="tbl_radius tbl_shadow tbl_border">
		<tbody>
		<%
			For xIdxMeisai = 0 To UBound(apKintaiDataListTbl, 2)
				If xBreakKigyo <> CLng(apKintaiDataListTbl(2, xIdxMeisai)) Then
					xBreakKigyo = CLng(apKintaiDataListTbl(2, xIdxMeisai))
					xKigyoName = apKintaiDataListTbl(30, xIdxMeisai)
					xHallName = cfNullToDefault(apKintaiDataListTbl(25, xIdxMeisai), "ﾎｰﾙ")
					xKitchenName = cfNullToDefault(apKintaiDataListTbl(26, xIdxMeisai), "ｷｯﾁﾝ")
		%>
			<tr>
				<td class="cell_header cell_center" nowrap>日付</td>
				<td class="cell_header cell_center" nowrap>曜日</td>
				<td class="cell_header cell_center" nowrap>人数</td>
				<td class="cell_header cell_center" nowrap>実労働時間</td>
				<td class="cell_header cell_center" nowrap>人件費</td>
				<td class="cell_header cell_center" nowrap>売上</td>
				<td class="cell_header cell_center" nowrap>構成比</td>
				<td class="cell_header cell_center" nowrap>人時売上高</td>
				<td class="cell_header cell_center" nowrap>客数</td>
				<td class="cell_header cell_center" nowrap>人時接客数</td>
				<td class="cell_header cell_center" nowrap><% = xHallName %>時間</td>
				<td class="cell_header cell_center" nowrap><% = xHallName %>人件費</td>
				<td class="cell_header cell_center" nowrap><% = xKitchenName %>時間</td>
				<td class="cell_header cell_center" nowrap><% = xKitchenName %>人件費</td>
			</tr>
		<%
					If apintFcMode = 1 Or apintFcMode = 2 Or apintFcMode = 3 Then
						If apintTenpoPageBreakKbn = 0 Then
		%>
			<tr>
				<td class="cell_header2 cell_left" colspan="14">
					<%'企業ヘッダ%>
					<% = xKigyoName %>
				</td>
			</tr>
		<%
						End If
					End If
				End If
				If xBreakKey <> apKintaiDataListTbl(2, xIdxMeisai) & "-" & apKintaiDataListTbl(5, xIdxMeisai) Then
					xBreakKey = apKintaiDataListTbl(2, xIdxMeisai) & "-" & apKintaiDataListTbl(5, xIdxMeisai)
					xSumKintai12 = 0
					xSumKintai13 = 0
					xSumKintai14 = 0
					xSumKintai15 = 0
					xSumKintai16 = 0
					xSumKintai17 = 0
					xSumKintai18 = 0
					xSumKintai19 = 0
					xSumKintai20 = 0
					xSumKintai21 = 0
					xSumKintai22 = 0
					xSumKintai23 = 0
                    xJikanHyojiHouhou = apKintaiDataListTbl(35, xIdxMeisai)
					xOutSum = False
					If apintTenpoPageBreakKbn = 0 And Not(apblnIsTenpo) Then
		%>
			<tr>
				<td class="cell_header3 cell_left" colspan="14">
					<%'店舗ヘッダ%>
					<% = apKintaiDataListTbl(5, xIdxMeisai) %>　<% = apKintaiDataListTbl(6, xIdxMeisai) %>
				</td>
			</tr>
		<%
					End If
				End If
		%>
			<tr>
				<td class="cell_field cell_right" nowrap>
					<%'日付%>
					<span class="<% = apKintaiDataListTbl(29, xIdxMeisai) %>"><% = CLng(Right(apKintaiDataListTbl(10, xIdxMeisai),2)) %></span>
				</td>
				<td class="cell_field cell_center" nowrap>
					<%'曜日%>
					<span class="<% = apKintaiDataListTbl(29, xIdxMeisai) %>"><% = apKintaiDataListTbl(11, xIdxMeisai) %></span>
				</td>
				<td class="cell_field cell_right" nowrap>
					<%'人数%>
					<% = afFormatNumberNullToBlank(apKintaiDataListTbl(12, xIdxMeisai), 0, -1, 0, -1) %>
				</td>
				<td class="cell_field cell_right" nowrap>
					<%'実労働時間%>
                    <% = afDecimalOrHexadecimal(apKintaiDataListTbl(13, xIdxMeisai), xJikanHyojiHouhou) %>
				</td>
				<td class="cell_field cell_right" nowrap>
					<%'人件費%>
					<% = afFormatNumberNullToBlank(apKintaiDataListTbl(14, xIdxMeisai), 0, -1, 0, -1) %>
				</td>
				<td class="cell_field cell_right" nowrap>
					<%'売上%>
					<% = afFormatNumberNullToBlank(apKintaiDataListTbl(15, xIdxMeisai), 0, -1, 0, -1) %>
				</td>
				<td class="cell_field cell_right" nowrap>
					<%'構成比%>
					<% = afFormatNumberNullToBlank(apKintaiDataListTbl(16, xIdxMeisai), 1, -1, 0, -1) %>
				</td>
				<td class="cell_field cell_right" nowrap>
					<%'人時売上高%>
					<% = afFormatNumberNullToBlank(apKintaiDataListTbl(17, xIdxMeisai), 0, -1, 0, -1) %>
				</td>
				<td class="cell_field cell_right" nowrap>
					<%'客数%>
					<% = afFormatNumberNullToBlank(apKintaiDataListTbl(18, xIdxMeisai), 0, -1, 0, -1) %>
				</td>
				<td class="cell_field cell_right" nowrap>
					<%'人時接客数%>
					<% = afFormatNumberNullToBlank(apKintaiDataListTbl(19, xIdxMeisai), 1, -1, 0, -1) %>
				</td>
				<td class="cell_field cell_right" nowrap>
					<%'ﾎｰﾙ時間%>
                    <% = afDecimalOrHexadecimal(apKintaiDataListTbl(20, xIdxMeisai), xJikanHyojiHouhou) %>
				</td>
				<td class="cell_field cell_right" nowrap>
					<%'ﾎｰﾙ人件費%>
					<% = afFormatNumberNullToBlank(apKintaiDataListTbl(21, xIdxMeisai), 0, -1, 0, -1) %>
				</td>
				<td class="cell_field cell_right" nowrap>
					<%'ｷｯﾁﾝ時間%>
                    <% = afDecimalOrHexadecimal(apKintaiDataListTbl(22, xIdxMeisai), xJikanHyojiHouhou) %>
				</td>
				<td class="cell_field cell_right" nowrap>
					<%'ｷｯﾁﾝ人件費%>
					<% = afFormatNumberNullToBlank(apKintaiDataListTbl(23, xIdxMeisai), 0, -1, 0, -1) %>
				</td>
			</tr>
		<%
				xSumKintai12 = xSumKintai12 + CLng(cfNullToZero(apKintaiDataListTbl(12, xIdxMeisai)))
				xSumKintai13 = xSumKintai13 + CDbl(cfNullToZero(apKintaiDataListTbl(13, xIdxMeisai)))
				xSumKintai14 = xSumKintai14 + CLng(cfNullToZero(apKintaiDataListTbl(14, xIdxMeisai)))
				xSumKintai15 = xSumKintai15 + CLng(cfNullToZero(apKintaiDataListTbl(15, xIdxMeisai)))
				xSumKintai18 = xSumKintai18 + CLng(cfNullToZero(apKintaiDataListTbl(18, xIdxMeisai)))
				xSumKintai20 = xSumKintai20 + CDbl(cfNullToZero(apKintaiDataListTbl(20, xIdxMeisai)))
				xSumKintai21 = xSumKintai21 + CLng(cfNullToZero(apKintaiDataListTbl(21, xIdxMeisai)))
				xSumKintai22 = xSumKintai22 + CDbl(cfNullToZero(apKintaiDataListTbl(22, xIdxMeisai)))
				xSumKintai23 = xSumKintai23 + CLng(cfNullToZero(apKintaiDataListTbl(23, xIdxMeisai)))
				If UBound(apKintaiDataListTbl, 2) < xIdxMeisai + 1 Then
					xOutSum = True
				Else
					If xBreakKey <> apKintaiDataListTbl(2, xIdxMeisai + 1) & "-" & apKintaiDataListTbl(5, xIdxMeisai + 1) Then
						xOutSum = True
					End If
				End If
				If xOutSum Then
		%>
			<tr>
				<td class="cell_header3 cell_center" colspan="2">
					合計
				</td>
				<td class="cell_header3 cell_right" nowrap>
					<%'人数%>
					<% = FormatNumber(xSumKintai12, 0, -1, 0, -1) %>
				</td>
				<td class="cell_header3 cell_right" nowrap>
					<%'実労働時間%>
                    <% = afDecimalOrHexadecimal(xSumKintai13, xJikanHyojiHouhou) %>
				</td>
				<td class="cell_header3 cell_right" nowrap>
					<%'人件費%>
					<% = FormatNumber(xSumKintai14, 0, -1, 0, -1) %>
				</td>
				<td class="cell_header3 cell_right" nowrap>
					<%'売上%>
					<% = FormatNumber(xSumKintai15, 0, -1, 0, -1) %>
				</td>
				<td class="cell_header3 cell_right" nowrap>
					<%'構成比：round(人件費計/売上計*1000)/10
						If xSumKintai15 <> 0 Then
							xSumKintai16 = Round(CCur(xSumKintai14) / CCur(xSumKintai15) * 1000) / 10
						End If
					%>
					<% = FormatNumber(xSumKintai16, 1, -1, 0, -1) %>
				</td>
				<td class="cell_header3 cell_right" nowrap>
					<%'人時売上高：round(売上計/実労働時間計)
						If xSumKintai13 <> 0 Then
							xSumKintai17 = Round(CCur(xSumKintai15) / CCur(xSumKintai13))
						End If
					%>
					<% = FormatNumber(xSumKintai17, 0, -1, 0, -1) %>
				</td>
				<td class="cell_header3 cell_right" nowrap>
					<%'客数%>
					<% = FormatNumber(xSumKintai18, 0, -1, 0, -1) %>
				</td>
				<td class="cell_header3 cell_right" nowrap>
					<%'人時接客数：round(客数計/実労働時間計*10,0)/10
						If xSumKintai13 <> 0 Then
							xSumKintai19 = Round(CCur(xSumKintai18) / CCur(xSumKintai13) * 10) / 10
						End If
					%>
					<% = FormatNumber(xSumKintai19, 1, -1, 0, -1) %>
				</td>
				<td class="cell_header3 cell_right" nowrap>
					<%'ﾎｰﾙ時間%>
                    <% = afDecimalOrHexadecimal(xSumKintai20, xJikanHyojiHouhou) %>
				</td>
				<td class="cell_header3 cell_right" nowrap>
					<%'ﾎｰﾙ人件費%>
					<% = FormatNumber(xSumKintai21, 0, -1, 0, -1) %>
				</td>
				<td class="cell_header3 cell_right" nowrap>
					<%'ｷｯﾁﾝ時間%>
                    <% = afDecimalOrHexadecimal(xSumKintai22, xJikanHyojiHouhou) %>
				</td>
				<td class="cell_header3 cell_right" nowrap>
					<%'ｷｯﾁﾝ人件費%>
					<% = FormatNumber(xSumKintai23, 0, -1, 0, -1) %>
				</td>
			</tr>
		<%
				End If

                If apKintaiDataListTbl(36, xIdxMeisai) = "2" Then
                    '[M_勤怠基本].[勤怠使用区分]が2(勤怠2018移行済み)である場合、画面遷移リンク非表示
                    xblnLinkVisible = false
                End If
			Next
		%>
		</tbody>
		</table>
		<%
		End If
		%>
	</div>
<script language="javascript">
<!--
	<%	If apintTenpoPageBreakKbn <> 0 And (apintFcMode = 1 Or apintFcMode = 2) And xKigyoName <> "" Then %>
	$("#lblKigyoName").html("<% = xKigyoName %>");
	<%	End If %>
	<%	If apstrTenpo <> "" Then %>
	$("#selTenpoName").val("<% = apstrTenpo %>");
	<%	End If %>
	$("#imgSubPrevData").css("visibility", "<% = cfIIf(apblnButtonPrevVisible, "visible", "hidden") %>");
	$("#imgSubNextData").css("visibility", "<% = cfIIf(apblnButtonNextVisible, "visible", "hidden") %>");
	$("#divControlArea").css("visibility", "visible");
    //[M_勤怠基本].[勤怠使用区分]が1(勤怠2018以前)の場合のみ、画面遷移リンク表示
	$("#idLinkTBR040").css("visibility", "<% = cfIIf(xblnLinkVisible, "visible", "hidden") %>");
	$("#idLinkTBR020").css("visibility", "<% = cfIIf(xblnLinkVisible, "visible", "hidden") %>");
//-->
</script>
<%
End Sub

Sub asCreateHtmlMeisaiAjax_Error()
'************************************************************************
'*	関数名			: Sub asCreateHtmlMeisaiAjax_Error
'*	機能概要		: エラーメッセージ表示HTMLの作成
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'************************************************************************
	Call asMake_MessageHtml_Height(apstrMessage, "100px")
%>
<input type="hidden" id="hidIsMeisaiNotFound" value="<% = cfIIf(apblnIsMeisaiNotFound, "1", "0") %>" />
<script language="javascript">
<!--
	<%	If apstrTenpo <> "" Then %>
	$("#selTenpoName").val("<% = apstrTenpo %>");
	<%	End If %>
	$("#lblKigyoName").html("");
	$("#imgSubPrevData").css("visibility", "<% = cfIIf(apblnButtonPrevVisible, "visible", "hidden") %>");
	$("#imgSubNextData").css("visibility", "<% = cfIIf(apblnButtonNextVisible, "visible", "hidden") %>");
//-->
</script>
<%
End Sub

Function afFormatNumberNullToBlank(ByVal vValue, ByVal vScale, ByVal vZeroFlg, ByVal vMinusFlg, ByVal vCommaFlg)
'************************************************************************
'*	関数名			: Function afFormatNumberNullToBlank
'*	機能概要		: FormatNumber関数をラッピングしたもの。NULL時は空白。
'*	引数			: ByVal vValue    :数値文字列(IN)
'*					: ByVal vScale    :小数点以下に表示する桁数(IN)
'*					: ByVal vZeroFlg  :小数点の左側のゼロを表示するかどうかを表す定数（-1:ゼロ表示、0:ゼロ表示なし）(IN)
'*					: ByVal vMinusFlg :負の値をかっこで囲むかどうかを表す定数（-1:かっこで囲む、0:かっこで囲まない）(IN)
'*					: ByVal vCommaFlg :桁区切り記号を使用して数値を区切るかどうかを表す定数（-1:桁区切り記号を表示、0:桁区切り記号を表示しない）(IN)
'*	戻り値			: フォーマット結果文字列
'*	備考			:
'*  更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'************************************************************************
Dim xTmpValue
	If IsNull(vValue) Then
		afFormatNumberNullToBlank = "&nbsp;"
	Else
		xTmpValue = Round(vValue, vScale)
		afFormatNumberNullToBlank = FormatNumber(xTmpValue, vScale, vZeroFlg, vMinusFlg, vCommaFlg)
	End If
	
End Function
%>
<%
Function afDecimalOrHexadecimal(ByVal vDecimalTime, ByVal vTimeDisplayMethod)
'************************************************************************
'*  関数名　　    : Function afGetConvertDatal() 
'*  機能概要　    : 10進数または60進数に変換した値を取得
'*  引数　　　    : vData:変換する値
'*  引数　　　    : vTimeDisp:時間表示単位(IN)
'*  戻り値　　    : 10進数または60進数で変換された値
'*  備考　　　    :
'*  更新履歴　　  : Rev 15.9.18 【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'************************************************************************
Dim xValue

    If CLng(vTimeDisplayMethod) = P_CON_JIKAN_HYOUKI_60 Then
        afDecimalOrHexadecimal = cfConvertDecimalToSexagesimal(vDecimalTime)
    Else
        afDecimalOrHexadecimal = afFormatNumberNullToBlank(vDecimalTime, 2, -1, 0, -1)
    End If

End Function
%>
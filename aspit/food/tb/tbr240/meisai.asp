<%@ Language=VBScript %>
<% Option Explicit %>
<!-- meisai.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../tbr240/const.asp"-->
<%
'************************************************************************
'*  ファイル名　　: meisai.asp
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　: 
'*  更新履歴　　　: Rev 12.7.25 新規作成 by 神田
'*                : Rev 16.4.8  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'************************************************************************
%>

<%
Response.Charset = "Shift_JIS"


	'メイン
	Call asMain
	
	'データベース切断
	Call cfCloseDatabase

	If apintErrCd <> 0 Then
		'エラー画面表示
		Call asMakeErrorHtml()
	End If


Sub asMain()


	'ｾｯｼｮﾝﾁｪｯｸ
	If Not(cfSessionCheck_t) Then
		Exit Sub
	End If
	
	'DB接続
	If Not(cfConnectDatabase) Then
		Exit Sub
	End If


	apintErrCd = 0
	'ｾｯｼｮﾝ値の取得
	aplngLogonKigyoCd = CLng(Trim(CStr(Session("wk_ComCD"))))
	aplngTenpoCd	  = CLng(Trim(CStr(Session("wk_BrcCD"))))
	apintTenpoKbn	  = 9
	apintFcMode       = CInt(Right(Session("PROCID"),1))
	apstrLogonUserId  = Session("LOGONID")
	
	'フェーズ決定
	apstrPhase = CStr(Trim(Request("processing")))

	'引継項目(検索部)
	aplngKensuu          = CStr(Trim(Request("selKensu")))		'表示件数
	apstrKensakuKigyoCD  = CStr(Trim(Request("selKigyo")))		'検索企業CD
	apstrKensakuTenpoIdx = CStr(Trim(Request("selTenpo")))		'検索店舗CDのINDEX
	apstrJugyouinKubun   = CStr(Trim(Request("rdoJugyoinKbn")))	'従業員区分
	aplngPageNo          = CStr(Trim(Request("hidPage")))		'現在のページ数    

    If apstrPhase = P_CON_PHASE_SEARCH Then
        'データ取得時アクセスログの出力
        Call csWriteAccessLog("勤務中従業員照会")
    End If

	'テーブル幅
	If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
	'PC・タブレット
		apstrTableWidth = "width:" & P_CON_TABLE_WIDTH & ";"
	Else
	'スマートフォン
		apstrTableWidth = ""
	End If

	'サーバー日付を取得
	If Not csGetServerDate(apstrServerDate) Then
		apintErrCd = P_CON_ERR_DB_ERROR
		Exit Sub
	End If

	'店舗CDを取得
	If Not afGetTenpoCd() Then Exit Sub

	'企業名称・店舗名称を取得
	If Not afGetKigyoTenpoName() Then Exit Sub

	'本日日付を取得
	If Not afGetToday() Then Exit Sub


	'◆◆データ取得◆◆
	If Not afSelectShukkinList() Then Exit Sub


	'◆◆データ表示◆◆
	If apstrPhase = P_CON_PHASE_SEARCH Then
		Call asCreateHtml_Meisai()
        'データ取得成功時アクセスログの出力
        Call csWriteAccessLogSuccess("勤務中従業員照会")
	Else
		Call asCreateHtml_ChangePage()
	End If

	'◆◆JavaScript関数作成◆◆
	Call asJavaScript_Meisai()

End Sub
%>

<%
Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名　　　: Sub asCreateHtml_Meisai()
'*  機能概要　　: 明細画面のHTML作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.7.25 新規作成 by 神田
'************************************************************************


'★★★ 検索条件 ★★★%>
<div id="divMeisai_jouken">
<%	Call asMakeHtml_MeisaiFrame()%>
</div>

<div id="divMeisai_meisai">
<%
	If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
	'PC・タブレット
		'★★★ 明細(ページ) ★★★
			Call asMakeHtml_MeisaiPage()

		'★★★ 明細(データ) ★★★
			Call asMakeHtml_MeisaiData()
	Else
	'スマートフォン
		'★★★ 明細(データ) ★★★
			Call asMakeHtml_MeisaiData()

		'★★★ 明細(ページ) ★★★
			Call asMakeHtml_MeisaiPage()
	End If

	If apblnShukkinExistFlg Then%>
		<div style="margin-bottom:10px;"><font color="red">※</font>出勤管理の従業員</div>
		<br>
<%	End If%>
</div>

<%
End Sub
%>

<%
Sub asCreateHtml_ChangePage()
'************************************************************************
'*  関数名　　　: Sub asCreateHtml_ChangePage()
'*  機能概要　　: 明細画面のHTML作成(ページ遷移時)
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.7.25 新規作成 by 神田
'************************************************************************

	If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
	'PC・タブレット
		'★★★ 明細(ページ) ★★★
			Call asMakeHtml_MeisaiPage()

		'★★★ 明細(データ) ★★★
			Call asMakeHtml_MeisaiData()
	Else
	'スマートフォン
		'★★★ 明細(データ) ★★★
			Call asMakeHtml_MeisaiData()

		'★★★ 明細(ページ) ★★★
			Call asMakeHtml_MeisaiPage()
	End If

	If apblnShukkinExistFlg Then%>
		<span><font color="red">※</font>出勤管理の従業員</span>
		<br>
<%	End If

End Sub
%>

<%
Sub asMakeHtml_MeisaiFrame()
'************************************************************************
'*  関数名　　　: Sub asMakeHtml_MeisaiFrame()
'*  機能概要　　: 明細画面(フレーム画面)のHTML作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.7.25 新規作成 by 神田
'************************************************************************
Dim xKigyoTitle
Dim xJugyouinKubun
Dim xStyle


	'ﾀｲﾄﾙ設定(企業)
	xKigyoTitle = ""
	Select Case CStr(Session("PROCID"))
		Case P_CON_SEE
		'ｼﾞｰ
			xKigyoTitle = "企業名(R)"
		Case P_CON_SOR
		'ｻﾞｰ
			xKigyoTitle = "企業名(E)"
	End Select

	'従業員区分
	xJugyouinKubun = "全員"
	If CStr(apstrJugyouinKubun) = "0" Then
		xJugyouinKubun = "社員"
	ElseIf CStr(apstrJugyouinKubun) = "1" Then
		xJugyouinKubun = "ＰＡ"
	End If


	If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
	'PC・タブレット
		xStyle = "padding-right:50px;"
	End If
%>
<br>
<div class="divKensakuFrame" style="<%=apstrTableWidth%>height:auto;">
<table width="100%">
<colgroup>
	<col width="70px" nowrap>
	<col width="5px" nowrap>
	<col width="*"  nowrap>
	<col width="*" nowrap>
</colgroup>
<%	If Cstr(xKigyoTitle) <> "" Then%>
	<tr>
		<td nowrap><%= xKigyoTitle %></td>
		<td nowrap>：&nbsp;&nbsp;</td>
		<td colspan="2" nowrap><%= apstrKensakuKigyoNm %></td>
	</tr>
<%	End If%>

<%	If Cstr(Session("wk_ComType")) <> CON_TENPO Then%>
	<tr>
		<td nowrap>店舗名</td>
		<td nowrap>：&nbsp;&nbsp;</td>
		<td colspan="2" nowrap><%= apstrKensakuTenpoNm %></td>
	</tr>
<%	End If%>
	<tr>
		<td nowrap>従業員区分</td>
		<td nowrap>：&nbsp;&nbsp;</td>
		<td nowrap><%= xJugyouinKubun %></td>
		<td class="cell_right" id="idKensakuTime" style="<%=xStyle%>" nowrap><%= Mid(apstrServerDate, 12, 5) %>現在</td>
	</tr>
</table>
</div>
<br>
<%
End Sub
%>

<%
Sub asMakeHtml_MeisaiPage()
'************************************************************************
'*  関数名　　　: Sub asMakeHtml_MeisaiPage()
'*  機能概要　　: 明細画面(ページ画面)のHTML作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.7.25 新規作成 by 神田
'************************************************************************
Dim xIdx
Dim xMaxPage
Dim xPrevVisible
Dim xNextVisible

	'最大ページ数
	xMaxPage = (apstrMeisaiCnt + CInt(aplngKensuu) - 1) \ CInt(aplngKensuu)

	'次へ前へボタン表示制御
	xPrevVisible = ""
	xNextVisible = ""
	If CLng(aplngPageNo) = CLng(1) Then
		xPrevVisible = "img_hidden"'非表示
	End If
	If CLng(aplngPageNo) = CLng(xMaxPage) Then
		xNextVisible = "img_hidden"'非表示
	End If
%>



<%	If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
	'PC・タブレット%>
<table class="tbl_radius tbl_shadow tbl_center" style="<%=apstrTableWidth%>padding-left:5px; padding-right:5px;">
<tr>
	<td class="cell_left">
		<img src="<%=G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button <%=xPrevVisible%>" id="btnPrevData" alt="前のデータ" />
	</td>
	<td class="cell_header cell_center">
		<table align="center">
		<tr>
			<td class="fontWhite">件数：<%=apstrMeisaiCnt%>件（</td>
			<td>
				<select id="idSelMeisaiPage" class="selNum2">
<%				For xIdx = 1 To xMaxPage%>
					<option value="<%=xIdx%>" <%If CLng(xIdx) = CLng(aplngPageNo) Then Response.Write "selected"%>><%=xIdx%></option>
<%				Next%>
				</select>
			</td>
			<td class="fontWhite">/<%=xMaxPage%>ページ）</td>
		</tr>
		</table>
	</td>
	<td class="cell_right">
		<img src="<%=G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button <%=xNextVisible%>" id="btnNextData" alt="次のデータ" />
	</td>
</tr>
</table>

<%	Else
	'スマートフォン%>
<br>
<table class="tbl_shadow tbl_center tableMeisai_Phone" style="margin-bottom:10px;">
<tr>
	<td class="cell_header cell_center">
		<table width="100%">
		<tr>
			<td class="cell_left" width="40%">
				<img src="<%=G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button <%=xPrevVisible%>" id="btnPrevData" alt="前のデータ" />
			</td>
			<td class="cell_center fontWhite" width="20%" nowrap>
				件数：<%=apstrMeisaiCnt%>件<br>(<%=aplngPageNo%>/<%=xMaxPage%>ページ)
			</td>
			<td class="cell_right" width="40%">
				<img src="<%=G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button <%=xNextVisible%>" id="btnNextData" alt="次のデータ" />
			</td>
		</tr>
		</table>
	</td>
</tr>
</table>
<%	End If%>


<%
End Sub
%>

<%
Sub asMakeHtml_MeisaiData()
'************************************************************************
'*  関数名　　　: Sub asMakeHtml_MeisaiData()
'*  機能概要　　: 明細画面(データ画面)のHTML作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.7.25 新規作成 by 神田
'************************************************************************
'Const値は../../common_t/timerecorder/vbs_shukkinList.aspに記載済み
'Const G_CON_SHUKKIN_LIST_SHAIN_CODE  = 0	'社員CD
'Const G_CON_SHUKKIN_LIST_SHAIN_NAME  = 1	'氏名
'Const G_CON_SHUKKIN_LIST_INPUT_TENPO = 2	'入力店舗CD
'Const G_CON_SHUKKIN_LIST_OUEN_KUBUN  = 3	'応援区分(0:自店舗 1:他店舗で応援者)
'Const G_CON_SHUKKIN_LIST_NYUTEN = 4	'入店時間
'Const G_CON_SHUKKIN_LIST_TAITEN = 5	'退店時間
'Const G_CON_SHUKKIN_LIST_STATUS = 6	'ステータス
'Const G_CON_SHUKKIN_LIST_ERROR  = 7	'エラー(0:エラー無し 1:エラー有り)
'Const G_CON_SHUKKIN_LIST_KUBUN  = 8	'区分(0:通常 1:休憩中 2:退勤orエラー(背景グレー))
'Const G_CON_SHUKKIN_LIST_MAXCOL = 8	'最大列数
''★Const値を追加 ../tbr240/const.asp ★
'Const P_CON_SHUKKIN_LIST_SHUTTAIKIN_KUBUN = 9	'出退勤区分[0:出退勤管理/1:出勤管理]
'Const P_CON_SHUKKIN_LIST_NEW_MAXCOL       = 9	'最大列数
Dim xIdx
Dim xIdxStart
Dim xIdxEnd
Dim xIndex
Dim xShimei
Dim xColorClass
Dim xShukkinKanriFlg

Dim xTenpoName
Dim xBackTenpo
Dim xBackKubun
Dim xRestCountS		'休憩開始回数
Dim xRestCountE		'休憩終了回数
Dim xRestCountMax	'休憩回数(開始と終了との最大値)


	'インデックス開始終了を設定
	xIdxStart = ((CLng(aplngPageNo) - 1) * aplngKensuu)
	If xIdxStart = -1 Then
		xIdxStart = 0
	End If
	xIdxEnd   = xIdxStart + aplngKensuu - 1
	If xIdxEnd > Ubound(apstrMeisaiData,2) Then
		xIdxEnd = Ubound(apstrMeisaiData,2)
	End If

%>
<table class="tbl_shadow tbl_center tableMeisai_Phone" style="<%=apstrTableWidth%>">
<%	If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
	'PC・タブレット%>
<colgroup>
	<col width="50px"  nowrap><%'空白%>
	<col width="250px" nowrap><%'氏名%>
	<col width="75px"  nowrap><%'入店%>
	<col width="75px"  nowrap><%'退店%>
	<col width="100px" nowrap><%'勤務状況%>
	<col width="50px"  nowrap><%'エラー%>
</colgroup>
<%	Else
	'スマートフォン%>
<colgroup>
	<col width="auto"  nowrap><%'空白%>
	<col width="auto" nowrap><%'氏名%>
	<col width="40px" nowrap><%'入店%>
	<col width="40px" nowrap><%'退店%>
	<col width="auto" nowrap><%'勤務状況%>
	<col width="auto" nowrap><%'エラー%>
</colgroup>
<%	End If%>

	<tr>
		<td class="cell_header cell_center" nowrap colspan="2">氏名</td>
		<td class="cell_header cell_center" nowrap>出勤</td>
		<td class="cell_header cell_center" nowrap>退勤</td>
		<td class="cell_header cell_center" >勤務状況</td>
		<td class="cell_header cell_center" nowrap>エラー</td>
	</tr>
<%
	'出勤管理者フラグをリセット
	apblnShukkinExistFlg = False

	For xIdx = xIdxStart To xIdxEnd

		'◇氏名
		xShimei = apstrMeisaiData(G_CON_SHUKKIN_LIST_SHAIN_NAME,xIdx)
		If CStr(apstrMeisaiData(G_CON_SHUKKIN_LIST_OUEN_KUBUN,xIdx)) = "1" Then
			'応援者
			xShimei = xShimei & "<font color='red'>" & "(応援)" & "</font>"
		End If
		If CStr(apstrMeisaiData(P_CON_SHUKKIN_LIST_SHUTTAIKIN_KUBUN, xIdx)) = "1" Then
			'出勤管理者
			xShimei = xShimei & "<font color='red'>" & "※" & "</font>"
			apblnShukkinExistFlg = True
		End If

		'◇背景色
		xColorClass = "cell_field"
		Select Case CStr(apstrMeisaiData(G_CON_SHUKKIN_LIST_KUBUN,xIdx))
			Case "1"
				xColorClass = "RestNowColor"
			Case "2"
				xColorClass = "TaikinErrorColor"
		End Select%>

	<tr>
		<td class="cell_left   <%=xColorClass%>" colspan="2"><%= xShimei %></td>
		<td class="cell_center <%=xColorClass%>"><%= apstrMeisaiData(G_CON_SHUKKIN_LIST_NYUTEN,xIdx) %></td>
		<td class="cell_center <%=xColorClass%>"><%= apstrMeisaiData(G_CON_SHUKKIN_LIST_TAITEN,xIdx) %></td>
		<td class="cell_center <%=xColorClass%>" nowrap><%= apstrMeisaiData(G_CON_SHUKKIN_LIST_STATUS,xIdx) %></td>
		<td class="cell_center <%=xColorClass%>">
<%		If CStr(apstrMeisaiData(G_CON_SHUKKIN_LIST_ERROR,xIdx)) = "1" Then%>
			<img src="<%= G_CON_IMG_ICON_CAUTION %>" class="img_button" id="idImgCaution_<%=xIdx%>" onclick="asClickCautionImage(<%=xIdx%>);">
<%		End If%>
		</td>
	</tr>
<%		If CStr(apstrMeisaiData(G_CON_SHUKKIN_LIST_ERROR,xIdx)) = "1" Then
			xBackTenpo = ""
			xBackKubun = ""
			xRestCountS = 0
			xRestCountE = 0
			For xIndex = 0 To Ubound(apstrMeisaiInfoData,2)

				If CStr(apstrMeisaiInfoData(P_CON_INFO_SHAINCD,xIndex)) = CStr(apstrMeisaiData(G_CON_SHUKKIN_LIST_SHAIN_CODE,xIdx)) Then

					'店舗名称
					xTenpoName = ""
					If CStr(apstrMeisaiInfoData(P_CON_INFO_TENPOCD,xIndex)) <> CStr(apstrKensakuTenpoCD) Then
						xTenpoName = apstrMeisaiInfoData(P_CON_INFO_TENPONM,xIndex)
					End If

					'休憩カウント数を取得
					Select Case CInt(apstrMeisaiInfoData(P_CON_INFO_KUBUN,xIndex))
						Case G_CON_TB_DAKOKU_KUBUN_NYUTEN, G_CON_TB_DAKOKU_KUBUN_REST_END
						'入店・休憩終了
							xRestCountE = xRestCountE + 1
						Case G_CON_TB_DAKOKU_KUBUN_SHUTEN, G_CON_TB_DAKOKU_KUBUN_REST_START
						'退店・休憩開始
							xRestCountS = xRestCountS + 1
						Case G_CON_TB_DAKOKU_KUBUN_REST_MINUTE
						'休憩(分数指定)
							xRestCountS = xRestCountS + 1
							xRestCountE = xRestCountE + 1
					End Select
					xRestCountMax = xRestCountS
					If xRestCountS < xRestCountE Then
						xRestCountMax = xRestCountE
					End If

					'背景色設定
					xColorClass = "InfoSuccessColor"
					If Not cfShukkinListErrorCheckByOrder(xBackTenpo, apstrMeisaiInfoData(P_CON_INFO_TENPOCD,xIndex), xBackKubun, apstrMeisaiInfoData(P_CON_INFO_KUBUN,xIndex), xRestCountMax) Then
						xColorClass = "InfoErrorColor"
					End If

%>
	<tr class="nodisp trInfo_<%=xIdx%>">
<%					If xBackTenpo = "" Then%>
		<td class="nodisp trInfo_<%=xIdx%> InfoSuccessColor" rowspan="<%= apstrMeisaiInfoData(P_CON_INFO_RECORD,xIndex) %>"></td>
<%					End If%>
		<td class="nodisp trInfo_<%=xIdx%> cell_left   <%=xColorClass%>"><%= xTenpoName %></td>
		<td class="nodisp trInfo_<%=xIdx%> cell_center <%=xColorClass%>" colspan="2"><%= apstrMeisaiInfoData(P_CON_INFO_TIME,xIndex) %></td>
		<td class="nodisp trInfo_<%=xIdx%> cell_center <%=xColorClass%>"><%= apstrMeisaiInfoData(P_CON_INFO_KBN_NAME,xIndex) %></td>
		<td class="nodisp trInfo_<%=xIdx%> cell_center <%=xColorClass%>">
<%					If xColorClass <> "InfoSuccessColor" Then%>
			<img src="<%= G_CON_IMG_ICON_CAUTION %>">
<%					End If%>
		</td>
	</tr>
<%				xBackTenpo = CStr(apstrMeisaiInfoData(P_CON_INFO_TENPOCD,xIndex))
				xBackKubun = CStr(apstrMeisaiInfoData(P_CON_INFO_KUBUN,xIndex))
				End If
			Next

		End If%>

		<input type="hidden" id="idhidJugyouinCode_<%=xIdx%>" value="<%= apstrMeisaiData(G_CON_SHUKKIN_LIST_SHAIN_CODE,xIdx) %>">
<%	Next%>
		<input type="hidden" id="idhidKigyoCode" value="<%= apstrKensakuKigyoCD %>">
		<input type="hidden" id="idhidTenpoCode" value="<%= apstrKensakuTenpoCD %>">
		<input type="hidden" id="idhidTodayDate" value="<%= apstrTodayDate %>">
</table>
<%
End Sub
%>
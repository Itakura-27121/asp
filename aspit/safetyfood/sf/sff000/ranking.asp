<!-- ranking -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: ranking.asp
'*	機能概要		: ランキング表示画面
'*	備考			: 
'*	更新履歴		: Rev 11.6.17  新規作成 by 吉村
'*                  : Rev 20.7.10  No.148 商品情報検索機能の税率項目追加とデータ連携仕様改修（s-1064） by 鈴木
'*  			    : Rev 24.06.17 V2A9-856 iOS17・Android13対応 by メーダーヴィ
'************************************************************************


Function afGetRankingFlg(ByRef rValue)
'************************************************************************
'*	関数名			: Function afGetRankingFlg
'*	機能概要		: ｱｸｾｽﾗﾝｷﾝｸﾞ選択ﾌﾗｸﾞ取得処理
'*	引数			: ByRef rValue：ｱｸｾｽﾗﾝｷﾝｸﾞ選択ﾌﾗｸﾞ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.6.17  新規作成 by 吉村
'************************************************************************
	
	afGetRankingFlg = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " ｱｸｾｽﾗﾝｷﾝｸﾞ選択ﾌﾗｸﾞ"
	xStr = xStr & " FROM MT_環境設定_食の安心_基本設定"
	xStr = xStr & " WHERE 利用者区分 = " & Session("WK_ComType")
	xStr = xStr & " AND 企業CD = " & Session("WK_ComCd")
	asOutputDebugModeSqlLogTxt("afGetRankingFlg(ranking.asp)")
	
	Select Case cfGetSearchData(xStr, rValue, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetRankingFlg(ranking.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, apstrDetail, "Error", P_CON_LOG_NAME)
		Exit Function
	Case SQL_DATA_NONE
		rValue = 0
	Case Else
		'SQL_SUCCESS
		If IsNumeric(rValue) Then
			rValue = 0
		Else
			rValue = CInt(rValue)
		End If
	End Select
	
	afGetRankingFlg = True
	
End Function

Function afGetKikanData(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetKikanData
'*	機能概要		: 集計期間データ取得処理
'*	引数			: ByRef rListTbl：集計期間データ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.6.17  新規作成 by 吉村
'************************************************************************
	
	afGetKikanData = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " ID"
	xStr = xStr & ",期間名称"
	xStr = xStr & " FROM MNT_ｱｸｾｽRANK設定"
	xStr = xStr & " ORDER BY 表示順"
	asOutputDebugModeSqlLogTxt("afGetKikanData(ranking.asp)")
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetKikanData(ranking.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, apstrDetail, "Error", P_CON_LOG_NAME)
		Exit Function
	Case SQL_DATA_NONE
		'ｱｸｾｽRANK設定マスタが登録されていません
		apstrMessage = Replace(MSG_INF005, "{0}", "ｱｸｾｽRANK設定")
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetKikanData = True
	
End Function

Function afGetKaikeiTani()
'************************************************************************
'*	関数名			: Function afGetKaikeiTani
'*	機能概要		: ログインユーザの会計単位取得処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.6.17  新規作成 by 吉村
'*                  : Rev 20.7.10  No.148 商品情報検索機能の税率項目追加とデータ連携仕様改修（s-1064） by 鈴木
'************************************************************************
	Dim xListCnt
	Dim xListTbl()
	
	afGetKaikeiTani = False
	
	'SQL文
	xStr = ""
	xStr = xStr & "SELECT UM_Kユーザーマスタ.会計単位"
	xStr = xStr & "     , UM_K会計単位マスタ.グループコード"
	xStr = xStr & "  FROM UM_Kユーザーマスタ WITH(NOLOCK)"
	xStr = xStr & "  LEFT JOIN"
	xStr = xStr & "       UM_K会計単位マスタ WITH(NOLOCK)"
	xStr = xStr & "    ON UM_K会計単位マスタ.仕入先CD = UM_Kユーザーマスタ.仕入先CD"
	xStr = xStr & "   AND UM_K会計単位マスタ.会計単位 = UM_Kユーザーマスタ.会計単位"
	xStr = xStr & " WHERE UM_Kユーザーマスタ.仕入先CD = " & Session("wk_ComCD")
	xStr = xStr & "   AND UM_Kユーザーマスタ.ユーザーID = '" & Session("SSOLogonID") & "'"
	asOutputDebugModeSqlLogTxt("afGetKaikeiTani(ranking.asp)")
	
	Select Case cfMkArraySearchData(xStr, xListCnt, xListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetKaikeiTani(ranking.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, apstrDetail, "Error", P_CON_LOG_NAME)
		Exit Function
	Case SQL_DATA_NONE
		apKaikeiTani = ""
		apGroupCode = ""
	Case Else
		'SQL_SUCCESS
		apKaikeiTani = CStr(xListTbl(0, 0))
		apGroupCode = CStr(xListTbl(1, 0))
	End Select
	
	afGetKaikeiTani = True
	
End Function

Sub asMake_RankingHtml()
'************************************************************************
'*	関数名			: Sub asMake_RankingHtml
'*	機能概要		: ランキング表示画面のHTML作成
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.6.17  新規作成 by 吉村
'*                  : Rev 20.7.10  No.148 商品情報検索機能の税率項目追加とデータ連携仕様改修（s-1064） by 鈴木
'************************************************************************
Const CON_IMG_CROWN = "images/Crown.gif"
Const CON_IMG_BINOCLE = "images/Binocle.gif"
Const ForReading = 1
Dim xKey
Dim xDivId
Dim xFile
Dim xIdx
Dim xIdx2
	xKey = Session("WK_ComType") & cfZeroFmt(Session("Wk_ComCD"), 8)
%>
<div id="divCondition">
	<%	If apRankingFlg = 1 Then %>
	<label class="fontBold">アクセスランキング：</label>
	<input type="radio" id="rdoAccessType_0" name="rdoAccessType" value="0" onclick="asjChangeContents()" checked />
	<label for="rdoAccessType_0">自社アクセス分</label>
	<input type="radio" id="rdoAccessType_1" name="rdoAccessType" value="1" onclick="asjChangeContents()" />
	<label for="rdoAccessType_1">全卸アクセス</label>
	　　
	<%	End If %>
	<label class="fontBold">集計期間：</label>
	<select id="selKikan" name="selKikan" onchange="asjChangeContents()">
		<%	Call csMakeList(apKikanTbl, 0, 1, Null, False, apKikanCnt) %>
	</select>
</div>
<div class="clearfix" style="display: grid; grid-template-columns: 1fr 1fr 1fr;">
	<table id="tblAccess" class="tbl_radius tbl_shadow tbl_border">
	<tr>
		<td class="cell_header cell_center" id="headAccessRank" nowrap>
			<div class="clearfix">
				<img src="<% = CON_IMG_CROWN %>" alt="商品アクセスランキング" class="img_left" />
				<div class="divHead">商品アクセスランキング</div>
			</div>
		</td>
	</tr>
	<tr>
		<td class="cell_field" id="cellAccessRank">
		<%
			For xIdx = LBound(apKikanTbl, 2) To UBound(apKikanTbl, 2)
				For xIdx2 = 0 To 1
					If xIdx2 = 0 Then
						xFile = apKikanTbl(0, xIdx) & "_" + xKey & "_AccessRank_" & xIdx2 & "_" & apGroupCode & ".html"
					Else
						'全卸はグループコード毎に分割されない
						xFile = apKikanTbl(0, xIdx) & "_000000000_AccessRank_" & xIdx2 & ".html"
					End If
					xDivId = "AccessRank_" & apKikanTbl(0, xIdx) & "_" & xIdx2
					%>
					<div id="<% = xDivId %>" class="divContent">
						<br/><br/><div style="text-align:center"><span class="forMessage"><% = MSG_INF013 %></span></div>
						<input type="hidden" class="htmlFile" value="<% = xFile %>" />
					</div>
					<%
				Next
			Next
		%>
		</td>
	</tr>
	</table>
	<table id="tblKeyword" class="tbl_radius tbl_shadow tbl_border">
	<tr>
		<td class="cell_header cell_center" id="headKeywordRank" nowrap>
			<div class="clearfix">
				<img src="<% = CON_IMG_BINOCLE %>" alt="注目のキーワード" class="img_left" />
				<div class="divHead">注目のキーワード</div>
			</div>
		</td>
	</tr>
	<tr>
		<td class="cell_field" id="cellKeyWordRank">
		<%
			For xIdx = LBound(apKikanTbl, 2) To UBound(apKikanTbl, 2)
				For xIdx2 = 0 To 1
					If xIdx2 = 0 Then
						xFile = apKikanTbl(0, xIdx) & "_" + xKey & "_KeyWordRank_" & xIdx2 & ".html"
					Else
						xFile = apKikanTbl(0, xIdx) & "_000000000_KeyWordRank_" & xIdx2 & ".html"
					End If
					xDivId = "KeyWordRank_" & apKikanTbl(0, xIdx) & "_" & xIdx2
					%>
					<div id="<% = xDivId %>" class="divContent">
						<br/><br/><div style="text-align:center"><span class="forMessage"><% = MSG_INF013 %></span></div>
						<input type="hidden" class="htmlFile" value="<% = xFile %>" />
					</div>
					<%
				Next
			Next
		%>
		</td>
	</tr>
	</table>
</div>
<form name="frmShohinInfo" action="../sff010/default.asp" method="POST" target="_blank">
	<input type="hidden" name="hidStartMode" value="2" />
	<input type="hidden" name="hidJICode" />
	<input type="hidden" name="hidKaikeiUnit" value="<% = apKaikeiTani %>" />
</form>
<%
End Sub
%>

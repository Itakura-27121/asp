<!-- kensaku.asp -->
<%
'************************************************************************
'*  ファイル名　　: kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　    : Rev 13.3.6 新規作成 by 福岡
'************************************************************************
%>

<%
'SESSION変数
Dim aplngLogonKigyoCd	'ﾛｸﾞｲﾝ企業CD
Dim aplngTenpoCd		'ﾛｸﾞｲﾝ店舗CD
Dim apstrSysDate		'ｼｽﾃﾑ日付
Dim apintTenpoKbn		'店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
Dim apintFcMode			'(0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR)
Dim apstrLogonUserId	'ﾛｸﾞｵﾝﾕｰｻﾞID

'日付変数
Dim apstrKessanD		'決算日
Dim apstrGetudoFlg		'月度ﾌﾗｸﾞ
Dim apstrGetudo			'今日の年月度(YYYYMM)
Dim apstrDefaultDate	'初期表示年月(YYYYMM)
Dim apstrKitenDate		'基点日
%>

<%
Function afKensakuMain()
'************************************************************************
'*  関数名　　　: Function afKensakuMain()
'*  機能概要　　: 検索部ﾃﾞｰﾀ取得処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　  : Rev 13.3.6 新規作成 by 福岡
'************************************************************************

	afKensakuMain = False

	'ｾｯｼｮﾝ値の取得
	aplngLogonKigyoCd = CLng(Trim(CStr(Session("wk_ComCD"))))
	aplngTenpoCd	  = CLng(Trim(CStr(Session("wk_BrcCD"))))
	apstrSysDate	  = Left(cfSetDatetime(), 10)
    apintTenpoKbn	  = 0
	apintFcMode       = CInt(Right(Session("PROCID"),1))
	apstrLogonUserId  = Session("LOGONID")

	'日付取得
	If Not afGetHiduke() Then Exit Function

	'店舗一覧をワークに登録(本部、店舗いずれの場合でも行う)
	If Not cfCheckSelectBoxMaster(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, True) Then
		apintErrCd = 2
		Exit Function
	End If
	
	'企業リストの存在チェック
	If Not cfIsExsistKigyoList(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDate, True) Then
		apintErrCd = 3
		Exit Function
	End If
	
	'店舗リストの存在チェック
	If Not cfIsExsistTenpoList(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDate, True) Then
		apintErrCd = 2
		Exit Function
	End If
	
	'売上基本マスタの存在チェック
	If Not afCheckUriageKihonMaster() Then Exit Function

	afKensakuMain = True

End Function
%>

<%
Function afGetHiduke()
'************************************************************************
'*  関数名　　　: Function afGetHiduke()
'*  機能概要　　: 決算日取得処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　    : Rev 13.3.6 新規作成 by 福岡
'************************************************************************
'*Dim xSql		'SQL文字列
'*Dim xCnt		'件数
Dim xData()		'決算ﾃﾞｰﾀ
Dim xKessanM	'決算月
Dim xNendoFlg	'年度ﾌﾗｸﾞ
Dim xKitenTo	'基点日To
Dim xDefaultDate'初期日付
Dim xTemp
Dim xCol

	afGetHiduke = False

	'決算月・決算日を抽出
	If afGetKigyoMaster(aplngLogonKigyoCd , xData) = False Then Exit Function
		
	'決算日を求める
	xKessanM       = Right("00" & xData(0,0) , 2)	'決算月
	apstrKessanD   = Right("00" & xData(1,0) , 2)	'決算日
	xNendoFlg      = xData(2,0)						'年度ﾌﾗｸﾞ
	apstrGetudoFlg = xData(3,0)						'月度ﾌﾗｸﾞ
	
	'月度を検索
	Call csGetGetudo(apstrSysDate , apstrKessanD , apstrGetudoFlg , apstrGetudo)
	'年度を検索
	Call csGetGetudoDate(apstrGetudo,apstrKessanD,apstrGetudoFlg,apstrKitenDate,xKitenTo)

	'初期表示日付を算出
	If Cstr(Session("wk_ComType")) <> CON_TENPO Then
		'本部
		xCol = 4
	Else
		'店舗
		xCol = 5
	End If
	
	If xData(xCol,0) = "" Or IsNull(xData(xCol,0)) Then
		xTemp = 0
	Else
		xTemp = xData(xCol,0)
	End If
	xDefaultDate = Format(DateAdd("d" , -1*Cint(xTemp) , apstrSysDate) , "yyyy/mm/dd")
	'初期表示月度を検索
	Call csGetGetudo(xDefaultDate , apstrKessanD , apstrGetudoFlg , apstrDefaultDate)
	
	afGetHiduke = True

End function
%>

<%
Function afGetKigyoMaster(ByVal vKigyoCd , ByRef vData)
'************************************************************************
'*  関数名　　　: Function afGetKigyoMaster()
'*  機能概要　　: 企業ﾏｽﾀ情報取得処理
'*  引数　　　　: vKigyoCd : 企業CD
'*  　　　　　　: vData    : 企業ﾏｽﾀ情報(決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,売上初期日付,店舗売上初期日付)
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　    : Rev 13.3.6 新規作成 by 福岡
'************************************************************************
Dim xSql
Dim xCnt

	afGetKigyoMaster = False

	'決算月・決算日を抽出
	xSql = ""
	xSql = xSql & " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,売上初期日付,店舗売上初期日付"
	xSql = xSql & "   FROM M_企業"
	xSql = xSql & "   LEFT JOIN M_企業修正"
	xSql = xSql & "     ON M_企業.企業CD = M_企業修正.企業CD"
	xSql = xSql & "  WHERE M_企業.企業CD = " & vKigyoCd
	Select Case cfMkArraySearchData(xSql,xCnt,vData,True)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(Err.Number,"afGetKigyoMaster(kensaku.asp):" & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
			apintErrCd = 1
			Exit Function
		Case SQL_SUCCESS
	End Select

	afGetKigyoMaster = True

End Function
%>

<%
'************************************************************************
'*  関数名　　: afCheckUriageKihonMaster() 
'*  機能概要　: 売上基本マスタの存在チェック
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　    : Rev 13.3.6 新規作成 by 福岡
'************************************************************************
Function afCheckUriageKihonMaster
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()

	afCheckUriageKihonMaster = False
	
	xSql = ""
	xSql = xSql & " SELECT DISTINCT"
	xSql = xSql & "     'X' "
	xSql = xSql & " FROM"
	xSql = xSql & "     M_売上基本 M "
	xSql = xSql & " WHERE"
	xSql = xSql & "     M.企業CD IN ( "
	xSql = xSql & "         SELECT DISTINCT"
	xSql = xSql & "             MT.表示企業CD "
	xSql = xSql & "         FROM"
	Select Case apintFcMode
	Case 0
		xSql = xSql & "             MT_店舗選択表示 MT"
	Case 3
		xSql = xSql & "             MT_店舗選択表示_Svr MT"
	End Select
	xSql = xSql & "         WHERE"
	xSql = xSql & "             MT.ﾛｸﾞｵﾝ企業CD = " & aplngLogonKigyoCd
	xSql = xSql & "     )"

	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)	
	Case SQL_NG
		Call csOutputLogTxt(Err.Number,"afCheckUriageKihonMaster(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		apintErrCd = 99
		Exit Function
	Case SQL_DATA_NONE
		apintErrCd = 12
		Exit Function
	End Select
	
	'正常終了
	afCheckUriageKihonMaster = True

End Function
%>

<%
Sub asMakeKensakuHtml()
'************************************************************************
'*  関数名　　　: Sub asMakeKensakuHtml()
'*  機能概要　　: 検索画面のHTML作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　    : Rev 13.3.6 新規作成 by 福岡
'************************************************************************
Dim xIdx
Dim xComType
	
	xComType = Cstr(Session("wk_ComType"))

%>
<form action="default.asp" method="POST" name="frmKensaku" id="idFrmKensaku" onsubmit="return false" target="_self">

<table width="100%">

<tr><td>

<table align="left" class="tbl_radius tbl_border" style="width:100%">
	<tr>
		<td class="common_search_cell_header" rowspan="2">対象月度</td>
	</tr>
	<tr>
	<%'対象期間(年月From)%>
		<td class="cell_field">
<%
	If Trim(CStr(Session("ComType"))) <> CON_ASPIT Then
%>
			<select name="TaisyoYearFrom" class="selNum4">
<%
		For xIdx = CInt(Left(apstrGetudo,4)) - URIAGE_YEARRANGE_PREV To CInt(Left(apstrGetudo,4))
%>
<%
			If xIdx = CInt(Left(apstrDefaultDate,4)) Then
%>
				<option value="<%= xIdx %>" selected><%=xIdx%></option>
<%
			Else
%>	
				<option value="<%= xIdx %>"><%=xIdx%></option>
<%
			End If
%>			
<%
		Next
%>
			</select>
<%
	Else
%>
			<input type="text" id="idToYear" name="TaisyoYearFrom" class="txtNum4" maxlength="4" value="<%= CInt(Left(apstrDefaultDate,4)) %>">
<%
	End If
%>
			&nbsp;年&nbsp;
			<select name="TaisyoMonthFrom" class="selNum2">
<%
		For xIdx = 1 To 12
%>
<%
			If xIdx = CInt(Right(apstrDefaultDate,2)) Then
%>
				<option value="<%= Right("00" & xIdx,2) %>" selected><%=xIdx%></option>
<%
			Else
%>									
				<option value="<%= Right("00" & xIdx,2) %>"><%=xIdx%></option>
<%
			End If
%>	 	
<%
		Next
%>
			</select>&nbsp;月度&nbsp;
		</td>
	</tr>
	<%'企業名%>
			<input type="hidden" name="selKigyo" value="<%= aplngLogonKigyoCd %>">
<%
	If Cstr(Session("wk_ComType")) <> CON_TENPO Then
  '店舗ﾛｸﾞｲﾝ時は非表示　※値は「店舗明細で固定」
%>
	<tr>
	<%'出力内容%>
		<td class="common_search_cell_header">出力内容</td>
		<td class="cell_field">
			<input type="radio" value="0" name="rdoShuturyoku" id="rdoShuturyoku_0"><label for="rdoShuturyoku_0">店舗明細</label>
			<input type="radio" value="1" name="rdoShuturyoku" id="rdoShuturyoku_1"><label for="rdoShuturyoku_1">総合計</label>
			<input type="radio" value="2" name="rdoShuturyoku" id="rdoShuturyoku_2" checked><label for="rdoShuturyoku_2">店舗明細＋総合計</label>
		</td>
	</tr>
<%
	Else
%>
			<input type="hidden" name="rdoShuturyoku" value="0">
<%
	End If
%>
	<tr>
	<%'出力内容%>
		<td class="common_search_cell_header">出力種類</td>
		<td class="cell_field">
			<input type="radio" value="1" name="rdoOutputType" id="rdoOutputType_1" checked><label for="rdoOutputType_1">パターン１</label>
			<input type="radio" value="2" name="rdoOutputType" id="rdoOutputType_2"><label for="rdoOutputType_2">パターン２</label>
			<input type="radio" value="3" name="rdoOutputType" id="rdoOutputType_3"><label for="rdoOutputType_3">両方</label>
		</td>
	</tr>
<%
	If xComType <> CON_TENPO Then'本部・SVRﾛｸﾞｲﾝ
%>
	<%'店舗名%>
		<td nowrap class="cell_header_search TenpoSearchAreaOpener" style="width:80px">
			店舗名
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
		</td>
		<td class="cell_field cell_select_field" style="width:auto">
			<select id="idTenpoSelector" name="selTenpo" class="sel_100per" size="7" multiple style="display:none;"></select>
			<input type="hidden" id="idSelect_Tenpo_InitValue" name="Select_Tenpo_InitValue" value="">
			<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="1">
		</td>
<%
	Else'店舗ﾛｸﾞｲﾝ
%>
		<input type="hidden" name="selTenpo" id="idTenpoSelector" value="<%= cfGetLogonTenpoIndex(apintFcMode, aplngLogonKigyoCd, aplngTenpoCd, apstrLogonUserId, true)%>">
<%
	End If
%>
	</tr>
</table>

</td></tr>
<tr><td>

<table align="right">
	<!-- ﾘｾｯﾄﾎﾞﾀﾝ -->
	<tr>
		<td>
			<img src="<%= G_CON_IMG_BTN_SUB_RESET%>" id="imgReset" class="img_button img_right" onclick="document.frmKensaku.reset();afKensakuReset();" alt="入力リセット">
		</td>
	</tr>
</table>

</td></tr>
</table>

	<!-- 店舗ｾﾚｸﾄﾎﾞｯｸｽ用hidden項目 -->
	<input type="hidden" id="idSelect_Common_Mode" name="Select_Common_Mode" value="<%= apintFcMode%>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngLogonKigyoCd%>">
	<input type="hidden" id="idSelect_Common_LogonUserId" name="Select_Common_LogonUserId" value="<%= apstrLogonUserId%>">
	<input type="hidden" id="idSelect_Common_TenpoKubun" name="Select_Common_TenpoKubun" value="<%= apintTenpoKbn%>">
	<input type="hidden" id="idSelect_Common_KitenDay" name="Select_Common_KitenDay" value="<%= apstrKitenDate%>">
	<input type="hidden" id="idSelect_Common_FormId" name="Select_Common_FormId" value="idFrmKensaku">
	<input type="hidden" name="selMeisaiTenpo">
	<input type="hidden" name="hidProcId" value="<%=Session("PROCID")%>">

	<%'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()%>
</form>

<%
End Sub
%>

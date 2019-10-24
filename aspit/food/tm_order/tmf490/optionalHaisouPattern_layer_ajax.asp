<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf490/const.asp"-->
<!--#INCLUDE FILE="../tmf490/default_vbs.asp"-->
<!--#INCLUDE FILE="../tmf490/default_html.asp"-->
<!--#INCLUDE FILE="../tmf490/touroku_vbs.asp"-->
<!--#INCLUDE FILE="../tmf490/touroku_html.asp"-->
<!--#INCLUDE FILE="../tmf490/touroku_function_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : optionalHaisouPattern_layer_ajax.asp
'*  機能概要    : 追加配送パターン設定レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'*  			: Rev 16.5.23  No.16_007 ホンダ開発(コードチェック対応) by 佐藤
'************************************************************************
	'■定数宣言（明細の列INDEX）
	Const X_CON_COL_HAISO_PATTERN_CD              = 0        '配送パターンコード
	Const X_CON_COL_HAISO_PATTERN_NM              = 1        '配送パターン名称
	Const X_CON_COL_HAISO_PATTERN_OPTIONAL_SETTEI = 2        '追加配送パターン設定
	Const X_CON_COL_HAISO_PATTERN_STATUS          = 3        'ステータス
	'■変数宣言
	Dim xintResult      '処理結果
	Dim xintHaisouPattern_Selected      'M_仕入先追加配送ﾊﾟﾀｰﾝに登録済みの配送パターン
	Dim xIdx
	
	
	'POSTされた値を取得
	apstrLogName	= cfRequestToCStr("strLogName")
	aplngKigyoCd = cfRequestToCLng("lngKigyoCd", 0)
	aplngShokuzaiId = cfRequestToCLng("lngShokuzaiId", 0)
	apintHaisouPatternCd = cfRequestToCLng("intHaisouPatternCd", 0)
	apstrOptionalHaisouPattern = cfRequestToCStr("strOptionalHaisouPattern")
	
	apstrOptionalHaisouPattern = "," & apstrOptionalHaisouPattern & ","
	
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	If afGetShiiresakiOptionalHaisouPatternData(aparrHaisouPatternTbl, apintHaisouPatternCnt) Then
	    apintDefault_ErrCd = 0
	Else
	    apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
	End If

	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	'◆配送パターンｽﾃｰﾀｽの設定
	If apintDefault_ErrCd = 0 Then
	    For xIdx = 0 To apintHaisouPatternCnt - 1
		    If apintHaisouPatternCd = CLng(aparrHaisouPatternTbl(X_CON_COL_HAISO_PATTERN_CD, xIdx)) Then
			    '配送ﾊﾟﾀｰﾝセレクトで設定されている配送パターンの場合
			    aparrHaisouPatternTbl(X_CON_COL_HAISO_PATTERN_STATUS, xIdx) = 2
		    Else
			    If InStr(apstrOptionalHaisouPattern, "," & aparrHaisouPatternTbl(X_CON_COL_HAISO_PATTERN_CD, xIdx) & ",") > 0 Then
				    '追加配送パターンとして設定されている配送パターンの場合
				    aparrHaisouPatternTbl(X_CON_COL_HAISO_PATTERN_STATUS, xIdx) = 1
			    End If
		    End If
	    Next
	    Call asCreateHtml_OptionalHaisouPattern_layer()
	Else
	    %>
	    <!--#INCLUDE FILE="./error.asp"-->
	    <%
	End If
	
Function afGetShiiresakiOptionalHaisouPatternData(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*  関数名      : Function afGetShiiresakiOptionalHaisouPatternData
'*  機能概要    : 仕入先追加配送パターンデータの取得処理
'*  引数        : ByRef rListTbl：リストデータ(OUT)
'*              : ByRef rListCnt：検索結果レコード数(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	afGetShiiresakiOptionalHaisouPatternData = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [M_仕入先配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝCD]"
	xSql = xSql & ",[M_仕入先配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝ名称]"
	xSql = xSql & ",CASE WHEN 追加配送ﾊﾟﾀｰﾝ.[配送ﾊﾟﾀｰﾝCD] Is NULL"
	xSql = xSql & " THEN 0"
	xSql = xSql & " ELSE"
	xSql = xSql & " 1 END AS 追加配送ﾊﾟﾀｰﾝ設定"
	xSql = xSql & ",0 AS ステータス"
	xSql = xSql & " FROM [M_仕入先配送ﾊﾟﾀｰﾝ] WITH(NOLOCK)"
	'--追加配送パターンの取得
	xSql = xSql & " LEFT JOIN ("
	xSql = xSql & " SELECT"
	xSql = xSql & " [M_仕入先追加配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝCD]"
	xSql = xSql & " FROM [M_仕入先追加配送ﾊﾟﾀｰﾝ] WITH(NOLOCK)"
	xSql = xSql & " WHERE [食材ID] = ?"
	    Call xParameterList.AddNumeric(aplngShokuzaiId, 12, 0)		        '食材ID:Numeric(12, 0)
	xSql = xSql & " ) AS 追加配送ﾊﾟﾀｰﾝ"
	xSql = xSql & " ON [M_仕入先配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝCD] = 追加配送ﾊﾟﾀｰﾝ.[配送ﾊﾟﾀｰﾝCD]"
	
	xSql = xSql & " WHERE [企業CD] = ?"
	xSql = xSql & " AND [仕入先CD] = ?"
	    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)		        '企業CD:Numeric(8, 0)
	    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
	xSql = xSql & " ORDER BY"
	xSql = xSql & " [M_仕入先配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝCD]"
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, rListCnt, rListTbl, "afGetShiiresakiOptionalHaisouPatternData(optionalHaisouPattern_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
		Call csOutputSqlLogError_Param("(optionalHaisouPattern_layer_ajax.asp):SQL_DATA_NONE", xSql, xParameterList)
	Case Else
		'SQL_SUCCESS
		afGetShiiresakiOptionalHaisouPatternData = True
	End Select
	Set xParameterList = Nothing
	
End Function

	
Sub asCreateHtml_OptionalHaisouPattern_layer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_OptionalHaisouPattern_layer()
'*  機能概要    : 追加配送パターンレイヤーのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'*  			: Rev 16.5.23  No.16_007 ホンダ開発(コードチェック対応) by 佐藤
'************************************************************************
Dim xIdx
%>

<!--明細テーブル表示用div-->
<div id="idOptionalHaisouPatternLayer_MeisaiTbl" >
    <table class="tbl_radius tbl_shadow tbl_border" style="width:450px;">
    <tr>
	    <td class="sub_cell_header cell_center" style="width:40px;">
		    対象
	    </td>
	    <td class="sub_cell_header cell_center">
		    追加配送パターン
	    </td>
    </tr>
    <% For xIdx = 0 To apintHaisouPatternCnt - 1 %>
    <tr>
	    <td class="sub_cell_field cell_center">
		    <% If CLng(aparrHaisouPatternTbl(X_CON_COL_HAISO_PATTERN_STATUS, xIdx)) = 2 Then %>
		    ※
		    <% Else %>
		    <input type="checkbox" class="chkHaisouPattern_Flg" value="<% = xIdx %>"
		     <% = cfCompareToChecked(CLng(aparrHaisouPatternTbl(X_CON_COL_HAISO_PATTERN_STATUS, xIdx)), 1) %>
		     />
		    <input type="hidden" id="hidHaisouPatternCode_<% = xIdx %>" value="<% = Trim(aparrHaisouPatternTbl(X_CON_COL_HAISO_PATTERN_CD, xIdx)) %>" />
		    <input type="hidden" id="hidHaisouPatternName_<% = xIdx %>" value="<% = Trim(aparrHaisouPatternTbl(X_CON_COL_HAISO_PATTERN_NM, xIdx)) %>" />
		    <input type="hidden" id="hidHaisouPatternOptionalSettei_<% = xIdx %>" class ="DefaultOptionalSetteiCd" value="<% = Trim(aparrHaisouPatternTbl(X_CON_COL_HAISO_PATTERN_OPTIONAL_SETTEI, xIdx)) %>" />
		    <% End If %>
	    </td>
	    <td class="sub_cell_field cell_left">
		    <% If apblnConst_DebugMode Then %>
		    (<% = aparrHaisouPatternTbl(X_CON_COL_HAISO_PATTERN_CD, xIdx) %>)
		    <% End If %>
		    <% = cfHtmlEncode(aparrHaisouPatternTbl(X_CON_COL_HAISO_PATTERN_NM, xIdx)) %>
	    </td>
    </tr>
    <% Next %>
    </table>
    <table style="width:465px;">
    <tr>
	    <td>※：メインの配送パターンに指定済みの配送パターン</td>
	    <td>
		    <img src="<% = G_CON_IMG_BTN_SUB_SETTEI %>" name="imgOptionalHaisouPatternSettei" alt="設定" class="img_right img_button" />
	    </td>
    </tr>
    </table>
</div>
<!--メッセージ表示用div-->
<div id="idOptionalHaisouPatternLayer_MeisaiMessage" class="nodisp" style="margin-top:20px; margin-bottom:20px;">
	<div class="forMessage" style="width:465px; text-align:center;">追加配送設定を一時保存しました。</div>
</div>
<%
End Sub

%>

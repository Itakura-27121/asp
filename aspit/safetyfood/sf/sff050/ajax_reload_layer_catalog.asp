<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../sff050/common_vbs.asp"-->
<!--#INCLUDE FILE="../common/common_vbs_sf.asp"-->
<%
'************************************************************************
'*  ファイル名	: ajax_reload_layer_catalog.asp
'*  機能概要	: カタログレイヤーの再読込み
'*  備考		:
'*  更新履歴	: Rev 11.7.24 新規作成 by 鈴木
'*				: Rev 12.11.14 選択パターンの取得条件に『出力区分』を追加 by 鈴木
'*              : Rev 13.8.8  国分ｸﾞﾙｰﾌﾟ外表示対応 by tamura
'*              : Rev 13.9.24 項目選択ダウンロード対応 by 成尾
'*  更新履歴    : Rev 16.11.16 No.16_037 国分商品検索画面改修(「商品案内書・5アイテム(アレルゲン無)」に関して一時的に非表示にする) by 藤本 
'*              : Rev 17.10.5  No.17_050 セッションチェックを cfSessionCheck_sf() に置き換え by 松尾
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xstrShiiresakiCode
	Dim xstrProgramGroupOutFlg		'プログラムによるグループ外判断ﾌﾗｸﾞ (0 or '':国分ｸﾞﾙｰﾌﾟ 1:国分ｸﾞﾙｰﾌﾟ外)
	
	'出力フォーマット情報保持配列
	' 列0 : ﾊﾟﾀｰﾝID
	' 列1 : ﾊﾟﾀｰﾝ名
	Dim apFormatTbl()
	Dim apFormatCnt
	
On Error Resume Next
	
	'POSTされた値を取得
	xstrShiiresakiCode = Trim(CStr(Request("hidShiiresakiCode")))
	
	'プログラムによる国分グループ外判断
	If Trim(CStr(Request("hidProgramGroupOutFlg"))) <> "" Then
		xstrProgramGroupOutFlg = Trim(CStr(Request("hidProgramGroupOutFlg")))
	Else
		xstrProgramGroupOutFlg = P_CON_KOKUBU_GROUPTYPE_GROUP
	End If
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_sf) Then
		Response.End
	End If
	
	
	'--------------------------------------------------------
	' DB接続
	'--------------------------------------------------------
	If cfConnectDatabaseSecond = False Then
		Response.End
	End If
	
	
	'--------------------------------------------------------
	' 出力フォーマット一覧を取得
	'--------------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT ﾃﾝﾌﾟﾚｰﾄID"
    '---!!![商品案内書・5アイテム(アレルゲン有)]について、一時的に無しが非表示になるため[[商品案内書・5アイテム]とする(元に戻す場合は下のAND条件１行を削除)!!!
	xSql = xSql & "     , CASE WHEN ﾃﾝﾌﾟﾚｰﾄID = 13 OR ﾃﾝﾌﾟﾚｰﾄID = 53 THEN '商品案内書・5アイテム' ELSE ﾃﾝﾌﾟﾚｰﾄ名 END AS ﾃﾝﾌﾟﾚｰﾄ名"
	xSql = xSql & "  FROM MNT_DFSカタログ出力テンプレート"
	xSql = xSql & " WHERE 企業区分 = 2"
	xSql = xSql & "   AND (   企業CD = " & xstrShiiresakiCode
	xSql = xSql & "        OR 企業CD = 0"
	xSql = xSql & "       )"
	xSql = xSql & "   AND 出力区分 = 1"
	If Session("KokubuGroupType") = P_CON_KOKUBU_GROUPTYPE_GROUPOUT or xstrProgramGroupOutFlg <> P_CON_KOKUBU_GROUPTYPE_GROUP Then
		xSql = xSql & "   AND ASP区分 = " & P_CON_KOKUBU_GROUPTYPE_GROUPOUT
	Else
		xSql = xSql & "   AND ASP区分 = " & P_CON_KOKUBU_GROUPTYPE_GROUP
	End If
    
    '---!!![商品案内書・5アイテム(アレルゲン無)]について、一時的に非表示にし選択できないようにする(元に戻す場合は下のAND条件１行を削除)!!!
	xSql = xSql & "   AND ﾃﾝﾌﾟﾚｰﾄID <> 12 AND ﾃﾝﾌﾟﾚｰﾄID <> 52 " 

	xSql = xSql & " ORDER BY"
	xSql = xSql & "       表示順,ﾃﾝﾌﾟﾚｰﾄID"
	
	Select Case cfMkArraySearchDataSecond(xSql, apFormatCnt, apFormatTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(ajax_reload_layer_catalog.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
			Call asReturn(-99)
	End Select
	
	
	'--------------------------------------------------------
	' DB接続解除
	'--------------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' HTML作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
<table width="100%" style="margin-top:20px; margin-left:20px;">
<tr>
	<%If apFormatCnt > 0 Then%>
	<td class="cell_left" width="20%">
		EXCEL出力
	</td>
	<td class="cell_center" width="*">
		<select name="selCatalogTemplate" id="selCatalogTemplate" style="width:100%;">
			<%For xIdx = 0 To UBound(apFormatTbl, 2)%>
			<option value="<%= apFormatTbl(0, xIdx)%>" <%= cfCompareToSelected(xIdx, 0)%>><%= apFormatTbl(1, xIdx)%></option>
			<%Next%>
		</select>
	</td>
	<td class="cell_left" width="25%">
		<img src="<%= G_CON_IMG_BTN_SUB_OUTPUT%>" alt="EXCEL出力" class="img_button" onclick="afAjax_ExecuteSearch_Catalog($('#selCatalogTemplate').val());">
	</td>
	<%Else%>
	<td class="cell_center">
		<span class="forMessage">出力可能なテンプレートが存在しません。</span>
	</td>
	<%End If%>	
</tr>
</table>

<%
Sub asReturn(xReturnCode)
'************************************************************************
'*  関数名　　: Function asReturn() 
'*  機能概要　: 呼び出し元にコードを返却する
'*  引数　　　: xReturnCode：返却コード
'*  備考　　　: 
'*  更新履歴　: Rev 13.9.24 新規追加 by 成尾
'************************************************************************
	'DB接続解除
	Call cfCloseDatabase
	'HTMLレスポンスの生成
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	Response.Write(xReturnCode)
	Response.End()
End Sub
%>
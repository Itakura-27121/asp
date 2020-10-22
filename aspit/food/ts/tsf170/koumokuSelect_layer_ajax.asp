<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tsf170/const.asp"-->
<!--#INCLUDE FILE="../tsf170/default_vbs.asp"-->
<!--#INCLUDE FILE="../tsf170/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../tsf170/pattern_vbs.asp"-->
<!--#INCLUDE FILE="../tsf170/koumokuSelect_layer_js.asp"-->
<%
'************************************************************************
'*  ファイル名  : koumokuSelect_layer_ajax.asp
'*  機能概要    : 出力項目選択レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.8.7   出力項目選択レイヤ追加 by 末永
'*              : Rev 17.8.22  No.17_039 変換区分が指定されている項目の集計チェックボックスが非表示となるよう修正 by 松尾
'*              : Rev 20.10.22 【保守対応】No.198 FCジー企業本部の仕入実績ダウンロード by 松尾
'************************************************************************
	'■変数宣言
	Dim aparrKoumokuSelectTbl()	'履歴リスト配列
	Dim apintKoumokuSelectCnt		'履歴リスト件数
	
	'POSTされた値を取得
	apstrLogName		= cfRequestToCStr("strLogName")
	apintPatternCd      = cfRequestToCLng("selDownLoadPattern",0)
	apstrCreateDate		= cfSetDateTime()
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
		
	'--------------------------------------------------
	' 出力項目取得処理
	'--------------------------------------------------
	If afGetKoumokuSelect(aparrKoumokuSelectTbl, apintKoumokuSelectCnt) Then
		If apintKoumokuSelectCnt > 0 Then
			'出力項目選択画面表示
			Call asCreateKoumokuSelectHtml
		Else
			Call asCreateMessageHtml("出力項目はありません。")
		End If
	Else
		Call asCreateMessageHtml(MSG_ERR001)
	End If
	
Function afGetKoumokuSelect(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*  関数名      : Function afGetKoumokuSelect
'*  機能概要    : 履歴取得処理
'*  引数        : ByRef rListTbl：リストデータ(OUT)
'*              : ByRef rListCnt：検索結果レコード数(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.8.7    出力項目選択レイヤ追加 by 末永
'*              : Rev 15.12.10  ﾊﾟﾀｰﾝ設定・出力項目レイアウト修正 by 末永
'*              : Rev 17.8.22   No.17_039 取得項目に変換区分ﾌﾗｸﾞ( Null のとき 0 ,それ以外のとき 1 )を追加 by 松尾
'*              : Rev 20.10.22 【保守対応】No.198 FCジー企業本部の仕入実績ダウンロード by 松尾
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xIdx
	afGetKoumokuSelect = False
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Exit Function
	End If

	'発注分類マスタから表示項目制御用の情報を取得
	If Not(afGetHacchuKihonMasterInfo()) Then
		Exit Function
	End If

	'登録処理
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "  M_仕入実績DLﾊﾟﾀｰﾝ詳細.項目CD"
	xSql = xSql & " ,M_仕入実績DLﾊﾟﾀｰﾝ詳細.ﾍｯﾀﾞ項目名"
	xSql = xSql & " ,M_仕入実績DLﾊﾟﾀｰﾝ詳細.対象View項目名"
	xSql = xSql & " ,M_仕入実績DLﾊﾟﾀｰﾝ詳細.集計対象ﾌﾗｸﾞ"
	xSql = xSql & " ,M_仕入実績DLﾊﾟﾀｰﾝ詳細.項目型"
    xSql = xSql & " ,CASE WHEN M_仕入実績DLﾊﾟﾀｰﾝ詳細.変換区分 IS Null OR M_仕入実績DLﾊﾟﾀｰﾝ詳細.変換区分 = '' Then 0 ELSE 1 END"
	xSql = xSql & " FROM M_仕入実績DLﾊﾟﾀｰﾝ詳細"
	xSql = xSql & " WHERE M_仕入実績DLﾊﾟﾀｰﾝ詳細.ﾊﾟﾀｰﾝCD = ?"
	Call xParameterList.AddNumeric(apintPatternCd,5,0)   'ﾊﾟﾀｰﾝCD	
	xSql = xSql & " AND M_仕入実績DLﾊﾟﾀｰﾝ詳細.ﾍｯﾀﾞﾃﾞｰﾀ区分 = 0"
	If Trim(Session("wk_ComType")) = CON_TENPO Or Right(SESSION("PROCID"),1) = CStr(G_CON_FC_MODE_SEE) Then
		xSql = xSql & " AND M_仕入実績DLﾊﾟﾀｰﾝ詳細.本部単価項目ﾌﾗｸﾞ = 0"
	End If
	If apShokuzaiFormatShiyouFlg = 0 Then
		xSql = xSql & " AND M_仕入実績DLﾊﾟﾀｰﾝ詳細.自社管理項目ﾌﾗｸﾞ = 0"
	End If
	If apNouhinsakiShiyouFlg = 0 Then
		xSql = xSql & " AND M_仕入実績DLﾊﾟﾀｰﾝ詳細.納品先項目ﾌﾗｸﾞ = 0"
	End If
	xSql = xSql & " ORDER BY"
	xSql = xSqL & " 項目CD"
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, rListCnt, rListTbl, "afGetKoumokuSelect(koumokuSelect_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
		afGetKoumokuSelect = True
	Case Else
		'SQL_SUCCESS
		afGetKoumokuSelect = True
	End Select
	Set xParameterList = Nothing
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
End Function

Sub asCreateKoumokuSelectHtml()
'************************************************************************
'*  関数名      : Sub asCreateKoumokuSelectHtml()
'*  機能概要    : 出力項目選択レイヤのHTMLを作成する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.8.7  出力項目選択レイヤ追加 by 末永
'*              : Rev 15.12.10  ﾊﾟﾀｰﾝ設定・出力項目レイアウト修正 by 末永
'*              : Rev 17.8.22  No.17_039変換区分が指定されている項目の集計チェックボックスが非表示となるよう修正 by 松尾
'************************************************************************
Dim xReloadFlg
Dim xExistBackup
Dim xExistError
Dim xDownloadBackup
Dim xDownload
Dim xStatus
Dim xIdx
Dim xModulo
	
	xReloadFlg = False
	
	xModulo = CLng(apintKoumokuSelectCnt) Mod 2
%>
<form id="frmKoumokuLayer" name="frmKoumokuLayer" action="./default.asp" method="POST" target="_self" onsubmit="return false">
<div id="idCommonMessageBlock_Layer" style="display:none; margin-top:20px;">
	<div class="forMessage" id="spanJyokenMessage_Layer" style="width:850px; text-align:center;"></div>
</div>
<div>
<img src="<% = G_CON_IMG_BTN_OUTPUTTARGET_SELECTALL %>" name="imgKoumokuSelectAll" alt="出力対象全選択" class="img_button" style="padding-top:10px;padding-left:100px;" onclick="asChkKoumokuSelectAll();"/>
<img src="<% = G_CON_IMG_BTN_OUTPUTTARGET_SELECTALLCANCEL %>" name="imgKoumokuSelectAllCancel" alt="出力対象全選択解除" class="img_button" onclick="asChkKoumokuSelectAllCancel();"/>
<img src="<% = G_CON_IMG_BTN_START_DOWNLOAD %>" name="imgStartDownload" alt="ダウンロード開始" class="img_button right" style="padding-top:10px;" onclick="asStartDownload();"/>
</div>
<table class="tbl_radius tbl_shadow tbl_border">
<colgroup>
	<col width="220px">
	<col width="120px">
	<col width="120px">
	<col width="220px">
	<col width="120opx">
	<col width="120px">
</colgroup>
<tr>
	<td class="sub_cell_header cell_center" nowrap>ダウンロード項目</td>
	<td class="sub_cell_header cell_center" nowrap>出力対象</td>
	<td class="sub_cell_header cell_center" nowrap>集計対象</td>
	<td class="sub_cell_header cell_center" nowrap>ダウンロード項目</td>
	<td class="sub_cell_header cell_center" nowrap>出力対象</td>
	<td class="sub_cell_header cell_center" nowrap>集計対象</td>
</tr>
<% For xIdx = 0 To apintKoumokuSelectCnt \ 2 - cfIIf(xModulo=1,0,1)
    Dim xClass
    
    
    If CLng(aparrKoumokuSelectTbl(3, xIdx*2)) = 1 Then
        xClass = "cell_pink"
    Else
        xClass = "cell_field"
    End If
%>
<tr>
	<td class="<% cwStr(xClass) %> cell_left"   nowrap><% = cfNullToDefault(aparrKoumokuSelectTbl(1, xIdx*2),aparrKoumokuSelectTbl(2, xIdx*2)) %></td>
	<td class="<% cwStr(xClass) %> cell_center" nowrap>
		<input type="checkbox" id="chkOutputTarget_<% = xIdx*2 %>" name="chkOutputTarget" checked/>
		<input type="hidden" id="hidKoumokuCd_<% = xIdx*2 %>" value="<% = aparrKoumokuSelectTbl(0, xIdx*2) %>" />
	</td>

	<td class="<% cwStr(xClass) %> cell_center" nowrap>
		<% If CLng(aparrKoumokuSelectTbl(4, xIdx*2)) = 0 AND CLng(aparrKoumokuSelectTbl(5,xIdx*2)) = 0 Then %>
		<input type="checkbox" id="chkSummaryTarget_<% = xIdx*2 %>" <% = cfCompareToChecked(aparrKoumokuSelectTbl(3,xIdx*2),"1") %>/>
		<% End If %>
	</td>
	<% If xIdx * 2 + 1 <> apintKoumokuSelectCnt Then %>
    <%
            If CLng(aparrKoumokuSelectTbl(3, xIdx*2+1)) = 1 Then
                xClass = "cell_pink"
            Else
                xClass = "cell_field"
            End If        
    %>
	<td class="<% cwStr(xClass) %> cell_left"   nowrap><% = cfNullToDefault(aparrKoumokuSelectTbl(1, xIdx*2+1),aparrKoumokuSelectTbl(2, xIdx*2+1)) %></td>
	<td class="<% cwStr(xClass) %> cell_center" nowrap>
		<input type="checkbox" id="chkOutputTarget_<% = xIdx*2+1 %>" name="chkOutputTarget" checked/>
		<input type="hidden" id="hidKoumokuCd_<% = xIdx*2+1 %>" value="<% = aparrKoumokuSelectTbl(0, xIdx*2+1) %>" />
	</td>
	<td class="<% cwStr(xClass) %> cell_center" nowrap>
		<% If CLng(aparrKoumokuSelectTbl(4, xIdx*2+1)) = 0 AND CLng(aparrKoumokuSelectTbl(5,xIdx*2+1)) = 0 Then %>
		<input type="checkbox" id="chkSummaryTarget_<% = xIdx*2+1 %>" <% = cfCompareToChecked(aparrKoumokuSelectTbl(3,xIdx*2+1),"1") %>/>
		<% End If %>
	</td>
	<% Else %>
	<td class="cell_field cell_left"   nowrap></td>
	<td class="cell_field cell_center" nowrap></td>
	<td class="cell_field cell_center" nowrap></td>
	<% End If %>

</tr>
<% Next %>
</table>
<input type="hidden" id="hidDate" name="hidDate" value="<% = apstrCreateDate %>"/>
<input type="hidden" id="selDownLoadPattern" name="selDownLoadPattern" value="<% = apintPatternCd %>"/>
<input type="hidden" id="hidKoumokuSelectCnt" name="hidKoumokuSelectCnt" value="<% = apintKoumokuSelectCnt %>"/>

<div>
<img src="<% = G_CON_IMG_BTN_START_DOWNLOAD %>" name="imgStartDownload" alt="ダウンロード開始" class="img_button right" style="padding-top:5px;" onclick="asStartDownload();"/>
</div>
<div id="divResult">

</div>
</form>
<%
    Call asCreateJavascriptHtml_KoumokuSelectLayer()
End Sub

Sub asCreateMessageHtml(ByVal vMessage)
'************************************************************************
'*  関数名      : Sub asCreateMessageHtml()
'*  機能概要    : メッセージ表示HTMLを作成する
'*  引数        : ByVal vMessage : メッセージ
'*  備考        : 
'*  更新履歴    : Rev 15.8.7  出力項目選択レイヤ追加 by 末永
'************************************************************************

%>
<table width="100%" height="70%">
<tr>
	<td class="forMessage cell_center">
		<%
		Response.Write(vMessage)
		%>
	</td>
</tr>
</table>
<input type="hidden" id="hidUploadHistoryLayer_ReloadShoriId" value="0" />
<%
    Call asCreateJavascriptHtml_KoumokuSelectLayer()
End Sub

%>


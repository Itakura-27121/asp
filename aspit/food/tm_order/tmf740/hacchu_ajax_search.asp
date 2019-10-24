<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql.asp"-->
<!--#INCLUDE FILE="../tmf740/const.asp"-->
<%
'************************************************************************
'*  ファイル名  : hacchu_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
	'■変数宣言
	Dim agObjArgument_Tenpo
	Dim agObjArgument_Gyotai
	Dim xintKensaku             '検索結果
	Dim xintSearchResult        '検索結果
	Dim xRcdCount               '検索結果レコード数
	Dim xResultTbl()            '検索結果レコード
	
	Dim xintMaxCount			'表示件数
	Dim xintHoukou              'ページ方向	
	Dim xintRcdNum              '開始レコード位置			
	Dim xShoriId                '処理ID
	
	Dim xSql
	Dim xParameterList
	Dim xTemp()
	Dim xIdx
	
	Dim xHantei '業態/店舗コードがループ中に変わったかの判断用
		
	'POSTされた値を取得
	'JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
On Error Resume Next
	apstrLogName    = cfRequestToCStr("strLogName")	
	xintMaxCount    = cfRequestToCInt("intMaxCount", P_CON_MAX_COUNT_DEFAULT)
    xintHoukou      = cfRequestToCInt("intPageHoukou",0)
    xintRcdNum      = cfRequestToCInt("lngRcdNum",0)
    xintMaxCount    = cfRequestToCInt("intMaxCount",15) 
    xShoriId        = cfRequestToCInt("lngShoriID",0)
On Error GoTo 0
   
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
	    Response.Clear()
	    Response.Write("err")
		Response.End
	End If	
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
	    Response.Clear()
	    Response.Write("err")
		Response.End
	End If           
    
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asHacchu_Search_ajaxMain()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
		
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	Select Case xintKensaku
	Case P_CON_MEISAI_KENSAKU_ERROR		'エラー発生
		Response.Write("err")
	Case P_CON_MEISAI_KENSAKU_NONE		'検索結果無し
		Response.Write("data_none")
	Case P_CON_MEISAI_KENSAKU_SUCCESS	'検索成功
		Call asCreateHtml_Hacchu_Search()
	End Select
	
'************************************************************************
'*  関数名　　: Sub asHacchu_Search_ajaxMain()
'*  版数　　　: 001
'*  機能概要　: 発注分類データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : Rev 14.2.13 新規作成 by 原田
'************************************************************************
Sub asHacchu_Search_ajaxMain()
    Set xParameterList = New ParameterList
    '■SQL
    '【SELECT】
    xSql = "SELECT " 
    'xSql = xSql & " [M_OBアップロード_発注分類].[企業CD], "
    xSql = xSql & " [M_OBアップロード_発注分類].[発注分類CD], "
    xSql = xSql & " [M_OBアップロード_発注分類].[発注分類名称], "
    xSql = xSql & " [M_OBアップロード_発注分類].[変更前食材件数], "
    xSql = xSql & " [M_OBアップロード_発注分類].[追加食材件数], "
    xSql = xSql & " [M_OBアップロード_発注分類].[削除食材件数], "
    xSql = xSql & " [M_OBアップロード_発注分類].[変更前食材件数]+[M_OBアップロード_発注分類].[追加食材件数]-[M_OBアップロード_発注分類].[削除食材件数] AS 変更後食材件数, "
    xSql = xSql & " [M_OBアップロード_発注分類].[業態CD], "
    xSql = xSql & " [M_OBアップロード_発注分類].[店舗CD], "
    xSql = xSql & " [M_OBアップロード_発注分類].[業態店舗名称] "    
       
    '【FROM】
    xSql = xSql & " FROM [M_OBアップロード_発注分類] "
       
    '【WHERE】
	xSql = xSql & " WHERE [M_OBアップロード_発注分類].[処理ID] = ? "
	Call xParameterList.AddNumeric(xShoriId, 32, 0)	'処理ID:Numeric(32, 0)
	
	'【ORDER BY】
	xSql = xSql & " ORDER BY [M_OBアップロード_発注分類].[企業CD], "
    xSql = xSql & "          [M_OBアップロード_発注分類].[業態CD], "
    xSql = xSql & "          [M_OBアップロード_発注分類].[店舗CD], "
    xSql = xSql & "          [M_OBアップロード_発注分類].[発注分類CD] "          
    
    '■SQL実行   
    xintSearchResult = cfMkSearchTbl_Param(xSql, xParameterList, xintHoukou, xintMaxCount, xintRcdNum, xRcdCount, xResultTbl, "afCreateSQL(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xintSearchResult
    Case SQL_NG
        xintKensaku = P_CON_RESULT_ERROR        
    Case SQL_DATA_NONE
        xintKensaku = P_CON_RESULT_NONE        
    Case Else
        xintKensaku = P_CON_RESULT_SUCCESS
    End Select
    
    Set xParameterList = Nothing
    
End Sub

'************************************************************************
'*  関数名　　: Sub asCreateHtml_Hacchu_Search()
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : Rev 14.2.13 新規作成 by 原田
'************************************************************************
Sub asCreateHtml_Hacchu_Search
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"

Dim xPage				    '現在ページ
Dim xPageMax			    '総ページ数
Dim xblnNextBtn			    '次ページボタン制御用
Dim xblnBackBtn			    '前ページボタン制御用
Dim xstrSelected
Dim aparrDisplayCount(6)	'-- 表示件数セレクト

	aparrDisplayCount(0) = 5
	aparrDisplayCount(1) = 10
	aparrDisplayCount(2) = 15
	aparrDisplayCount(3) = 20
	aparrDisplayCount(4) = 25
	aparrDisplayCount(5) = 50
	aparrDisplayCount(6) = 100   
	
	' 現在ページ
	xPage = xintRcdNum/xintMaxCount + 1
	
	' 総ページ数
	xPageMax = (xRcdCount + xintMaxCount - 1) \ xintMaxCount

	'ページ判定処理
	Select Case xintSearchResult
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
		xblnNextBtn="display:none;"
		xblnBackBtn="display:none;"
	Case BUTTON_BACK
	'最後のページのときの処理
		xblnNextBtn="display:none;"
		xblnBackBtn=""
	Case BUTTON_BOTH
	'途中のページのときの処理
		xblnNextBtn=""
		xblnBackBtn=""
	Case BUTTON_NEXT
	'最初のページのときの処理
		xblnNextBtn=""
		xblnBackBtn="display:none;"
	End Select
%>

<!--ページ部-->
<table style="width:600px; margin-left:20px; margin-top:5px; margin-bottom:5px;">
    <colgroup>
		<col width="100px"> <!--先頭へ-->
		<col width="80px">  <!--前へ-->
		<col width="400px"> <!--ページ切替-->
		<col width="80px">  <!--次へ-->
		<col width="100px"> <!--最終ページへ-->
		<col width="200px"> <!--件数切替-->	
	</colgroup>
	<tr>	    
		<td >
            <!--先頭へ-->
            <img src="<%= G_CON_IMG_BTN_PAGE_PREV2 %>" class="img_button" name="imgFirstPageH" alt="先頭ページに戻る" style="<%= xblnBackBtn%>">
        </td>
		<td>
		    <!--前へ-->
            <img src="<%= G_CON_IMG_BTN_PAGE_PREV %>"  class="img_button" name="imgPrevPageH"  alt="前ページに戻る"   style="<%= xblnBackBtn%>">
        </td>
		<td class="cell_center">
            <!--ページ切替-->
            <select id="selPageH" name="selPageH" onchange="asPageChangeH(this.value);">
            <% For xIdx = 1 To xPageMax
                xstrSelected = ""
                If xIdx = CLng(xPage) Then	
                    xstrSelected = "selected"
                End If %>			
                <option value="<%= xIdx %>" <%=xstrSelected%>><%= xIdx %></option>
            <% Next %>   
            </select> / <%=xPageMax%>ページ&nbsp（<%=xRcdCount%>件）
		</td>
		<td>
            <!--次へ-->
            <img src="<%= G_CON_IMG_BTN_PAGE_NEXT %>" class="img_button" name="imgNextPageH" alt="次ページに進む" style="<%=xblnNextBtn%>">
        </td>
		<td>
            <!--最終ページへ-->
            <img src="<%= G_CON_IMG_BTN_PAGE_NEXT2 %>" class="img_button" name="imgLastPageH" alt="最終ページに進む" style="<%=xblnNextBtn%>">
        </td>
		<td class="cell_center ">
            <!--件数切替-->
            <select id="selKensuH" name="selHyojiKensuH" onchange="asKensuChangeH();">
            <% For xIdx = 0 To Ubound(aparrDisplayCount)
                xstrSelected = ""
                If CLng(xintMaxCount) = CLng(aparrDisplayCount(xIdx)) Then
                    xstrSelected = "selected"
                End If %>
                <option value="<%=aparrDisplayCount(xIdx)%>" <%=xstrSelected%>><%=aparrDisplayCount(xIdx)%></option>
            <% Next %>
            </select>&nbsp;件</td>
        </td>
	</tr>
</table>

<!--明細部-->
<div id="idDisplayHacchu">
    <table class="tbl_radius tbl_shadow tbl_border" style="width:auto">
	    <colgroup>
		    <col width="auto"><!--発注分類CD-->
		    <col width="auto"><!--発注分類名-->		    
		    <col width="auto"><!--変更前-->
		    <col width="auto"><!--追加-->
		    <col width="auto"><!--削除-->
		    <col width="auto"><!--変更後-->
	    </colgroup>

	    <!-- ヘッダ部 -->
	    <tr>
		    <td class="common_search_cell_header cell_center" rowspan="2" nowrap>発注分類コード</td>
		    <td class="common_search_cell_header cell_center" rowspan="2" nowrap>発注分類名</td>	    
    		<td class="common_search_cell_header cell_center" colspan="4" nowrap>食材件数</td>	
		</tr>
		<tr>
		    <td class="common_search_cell_header cell_center" nowrap>変更前</td>
		    <td class="common_search_cell_header cell_center" nowrap>追加</td>
		    <td class="common_search_cell_header cell_center" nowrap>削除</td>
		    <td class="common_search_cell_header cell_center" nowrap>変更後</td>
	    </tr>

	    <!-- データ部 -->
	    <% For xIdx = 0 To ubound(xResultTbl,2) %>
	    
	    <% If xIdx <> 0 Then
	        IF xResultTbl(P_CON_H_GYOTAI,0) = "0" THEN
	            If Cint(xResultTbl(P_CON_H_TENPO,xIdx-1)) <> Cint(xResultTbl(P_CON_H_TENPO,xIdx)) THEN
	                xHantei = True
	            Else
	                xHantei = False
	            End If
	        Else
	            If CINT(xResultTbl(P_CON_H_GYOTAI,xIdx-1)) <> CINT(xResultTbl(P_CON_H_GYOTAI,xIdx)) THEN
	                xHantei = True
	            Else
	                xHantei = False
	            End If
	        End IF
	    Else
	        xHantei = True
	    ENd IF %>
	
	    <% IF xHantei Then %>
	        <tr>
	            <td class="cell_field cell_left" colspan="6" nowrap> 
	            <% IF xResultTbl(P_CON_H_GYOTAI,0) = "0" THEN %>
                    <%= xResultTbl(P_CON_H_TENPO,xIdx) & "&nbsp&nbsp：&nbsp&nbsp" & xResultTbl(P_CON_H_NAME,xIdx) %>                
                <% ELSE %>
                    <%= xResultTbl(P_CON_H_GYOTAI,xIdx) & "&nbsp&nbsp：&nbsp&nbsp" & xResultTbl(P_CON_H_NAME,xIdx) %>                
                <% END IF %>
                </td>
	        </tr>	
	    <% End If %>    
            <tr>               
                <!--発注分類コード-->
                <td class="cell_field cell_left" nowrap> 
                    <%= xResultTbl(P_CON_H_HACCHU_CD,xIdx) %>
                </td>
                
                <!--発注分類名称-->
                <td class="cell_field cell_left" nowrap> 
                    <%= xResultTbl(P_CON_H_HACCHU_NM,xIdx) %>
                </td>
                
                <!--変更前-->
                <td class="cell_field cell_right" nowrap> 
                    <%= xResultTbl(P_CON_H_BEFORE,xIdx) %>
                </td>
                
                <!--追加-->
                <td class="cell_field cell_right" nowrap> 
                    <!--<% IF NOT ISNULL(xResultTbl(P_CON_H_BEFORE,xIdx)) Then%>-->
                        <%= xResultTbl(P_CON_H_ADD,xIdx) %>
                    <!--<% End If %>-->
                </td>
                
                <!--削除-->
                <td class="cell_field cell_right" nowrap> 
                    <!--<% IF NOT ISNULL(xResultTbl(P_CON_H_BEFORE,xIdx)) Then%>
                        <% If CInt(xResultTbl(P_CON_H_DELETE,xIdx)) > CInt(xResultTbl(P_CON_H_BEFORE,xIdx)) Then %>
                            <%= xResultTbl(P_CON_H_BEFORE,xIdx) %>
                        <% Else %>-->
                            <%= xResultTbl(P_CON_H_DELETE,xIdx) %>
                        <!--<% End If %>
                    <% End If %>-->
                </td>
                
                <!--変更後-->
                <td class="cell_field cell_right" nowrap> 
                    <% If CInt(xResultTbl(P_CON_H_AFTER,xIdx)) < 0 Then %>
                        0
                    <% Else %>
                        <%= xResultTbl(P_CON_H_AFTER,xIdx) %>
                    <% End If %>                    
                </td>
            </tr>            
        <% Next %>
    </table>
    
    <% 'ページ切替用hidden項目 %>    
    <input type="hidden" id="H_hidRcdNum"  name="H_hidRcdNum"  value="<%=xintRcdNum%>">     <!--検索開始位置（Ajax受け渡し) -->
    <input type="hidden" id="H_hidMaxPage" name="H_hidMaxPage" value="<%=xPageMax%>">       <!--最大ページ数-->
    <input type="hidden" id="H_hidViewRcd" name="H_hidViewRcd" value="<%=ubound(xResultTbl,2)+1%>">   <!--表示件数-->
</div>
<%
End Sub
%>

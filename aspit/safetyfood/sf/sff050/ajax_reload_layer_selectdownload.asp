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
'*  ファイル名	: ajax_reload_layer_selectdownload.asp
'*  機能概要	: 項目追加ダウンロードレイヤーの再読込み
'*  備考		:
'*  更新履歴	: Rev 13.9.24 新規作成 by 成尾
'*          : Rev 16.11.16 No.16_037 国分商品検索画面改修(「品質属性２」に関して一時的に非表示にする) by 藤本 
'*          : Rev 17.10.5  No.17_050 セッションチェックを cfSessionCheck_sf() に置き換え by 松尾
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xstrShiiresakiCode
	Dim xstrSessionId
	Dim xstrPatternID
	Dim xstrProgramGroupOutFlg		'プログラムによるグループ外判断ﾌﾗｸﾞ (0 or '':国分ｸﾞﾙｰﾌﾟ 1:国分ｸﾞﾙｰﾌﾟ外)
	Dim xintCurrentZokuseiKubun
	Dim xintSentakuJoutai
	Dim xarrSentakuKoumokuNo()
	Dim xstrSentakuKoumokuNo
	
	'出力フォーマット情報保持配列
	' 列0 : 項目ｶﾃｺﾞﾘ
    ' 列1 : 項目ｶﾃｺﾞﾘ名称
    ' 列2 : 項目番号
    ' 列3 : 表示順
    ' 列4 : 出力項目名称
	Dim apOutputKoumokuTbl()
	Dim apOutputCnt
	
	'出力項目情報保持配列
	' 列0 : 項目番号
	Dim apOutputKoumokuNoTbl()
	Dim apOutputKoumokuNoCnt
	
	Dim xintLineCounter '行項目数カウント（レコード）
	Dim xintsequenceCounter '一行あたりの表示項目数カウント（要素）
	Dim xintMinVal '取得した結果セットの1レコード目の表示順
	Dim xintOutIndexCounter '出力する項目の項番号カウント
	Dim xintBaseIndex '出力する項目の項番号計算時の基準値
	
	
On Error Resume Next

	'POSTされた値を取得
	xstrShiiresakiCode = Trim(CStr(Request("hidShiiresakiCode")))
	xstrSessionId      = Trim(CStr(Session("SSOLogonID")))
	xstrPatternID = Trim(CStr(Request("hidPatternID")))
	
	'プログラムによる国分グループ外判断
	If Trim(CStr(Request("hidProgramGroupOutFlg"))) <> "" Then
		xstrProgramGroupOutFlg = Trim(CStr(Request("hidProgramGroupOutFlg")))
	Else
		xstrProgramGroupOutFlg = P_CON_KOKUBU_GROUPTYPE_GROUPOUT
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
	' 項目取得
	'--------------------------------------------------------
    xSql = ""
	xSql = xSql & "SELECT MNT_DFSCSV出力ﾊﾟﾀｰﾝｶﾃｺﾞﾘ.項目ｶﾃｺﾞﾘ"
	xSql = xSql & "     , MNT_DFSCSV出力ﾊﾟﾀｰﾝｶﾃｺﾞﾘ.項目ｶﾃｺﾞﾘ名称"
	xSql = xSql & "     , MNT_DFSCSV出力ﾊﾟﾀｰﾝ詳細.項目番号"
	xSql = xSql & "     , MNT_DFSCSV出力ﾊﾟﾀｰﾝ詳細.表示順"
	xSql = xSql & "     , MNT_DFSCSV出力ﾊﾟﾀｰﾝ詳細.項目名"

	xSql = xSql & "  FROM MNT_DFSCSV出力ﾊﾟﾀｰﾝｶﾃｺﾞﾘ"
	xSql = xSql & " INNER JOIN MNT_DFSCSV出力ﾊﾟﾀｰﾝ詳細"
    xSql = xSql & "    ON MNT_DFSCSV出力ﾊﾟﾀｰﾝｶﾃｺﾞﾘ.ﾊﾟﾀｰﾝID = MNT_DFSCSV出力ﾊﾟﾀｰﾝ詳細.ﾊﾟﾀｰﾝID"
	xSql = xSql & "    AND MNT_DFSCSV出力ﾊﾟﾀｰﾝｶﾃｺﾞﾘ.項目ｶﾃｺﾞﾘ = MNT_DFSCSV出力ﾊﾟﾀｰﾝ詳細.項目ｶﾃｺﾞﾘ"
    	
	xSql = xSql & "   LEFT JOIN MNT_DFSCSV出力選択項目ﾕｰｻﾞ管理"
	xSql = xSql & "     ON MNT_DFSCSV出力ﾊﾟﾀｰﾝｶﾃｺﾞﾘ.項目ｶﾃｺﾞﾘ = MNT_DFSCSV出力選択項目ﾕｰｻﾞ管理.項目番号"
	xSql = xSql & "    AND MNT_DFSCSV出力選択項目ﾕｰｻﾞ管理.仕入先CD =" & xstrShiiresakiCode
	xSql = xSql & "    AND MNT_DFSCSV出力選択項目ﾕｰｻﾞ管理.SSOﾛｸﾞｵﾝID = '" & Session("SSOLogonID") & "'"
	xSql = xSql & "  WHERE MNT_DFSCSV出力ﾊﾟﾀｰﾝｶﾃｺﾞﾘ.ﾊﾟﾀｰﾝID = " & xstrPatternID
	
	'---!!!品質属性２について、一時的に非表示にし選択できないようにする(元に戻す場合は下のAND条件１行を削除)!!!
	xSql = xSql & "    AND MNT_DFSCSV出力ﾊﾟﾀｰﾝｶﾃｺﾞﾘ.項目ｶﾃｺﾞﾘ <> " & P_CON_DATA_CATEGORY_HINSHITSU_ZOKUSEI_2

	xSql = xSql & "  ORDER BY MNT_DFSCSV出力ﾊﾟﾀｰﾝｶﾃｺﾞﾘ.表示順,MNT_DFSCSV出力ﾊﾟﾀｰﾝ詳細.表示順"

    Select Case cfMkArraySearchDataSecond(xSql, apOutputCnt, apOutputKoumokuTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(ajax_reload_layer_selectdownload.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			Call asReturn(-99)
	End Select
	
	'--------------------------------------------------------
	' 選択された項目取得
	'--------------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT MNT_DFSCSV出力選択項目ﾕｰｻﾞ管理.項目番号"

	xSql = xSql & "  FROM MNT_DFSCSV出力選択項目ﾕｰｻﾞ管理"

	xSql = xSql & "  WHERE MNT_DFSCSV出力選択項目ﾕｰｻﾞ管理.仕入先CD =" & xstrShiiresakiCode
	xSql = xSql & "    AND MNT_DFSCSV出力選択項目ﾕｰｻﾞ管理.SSOﾛｸﾞｵﾝID = '" & Session("SSOLogonID") & "'"
	xSql = xSql & "    AND MNT_DFSCSV出力選択項目ﾕｰｻﾞ管理.ﾕｰｻﾞID = '" & Session("LogonID") & "'"

	xSql = xSql & "  ORDER BY MNT_DFSCSV出力選択項目ﾕｰｻﾞ管理.項目番号"

    Select Case cfMkArraySearchDataSecond(xSql, apOutputKoumokuNoCnt, apOutputKoumokuNoTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(ajax_reload_layer_selectdownload.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			Call asReturn(-99)	
	End Select
	
	'配列で取得した選択項目番号を文字列に変換
	If apOutputKoumokuNoCnt > 0 Then
	    ReDim xarrSentakuKoumokuNo(UBound(apOutputKoumokuNoTbl,2))
	    For xIdx = 0 To UBound(apOutputKoumokuNoTbl,2)
	        xarrSentakuKoumokuNo(xIdx) =  apOutputKoumokuNoTbl(0,xIdx)
	    NEXT
	    '各項目番号を","で区切る
	    xstrSentakuKoumokuNo = Join(xarrSentakuKoumokuNo,",")
	    '文字列の前後にも","を追加する
	    '選択項目のチェック判定時に「,1,」「,2,」という形で項目番号をサーチするための処理
	    xstrSentakuKoumokuNo = "," & xstrSentakuKoumokuNo & ","
	End If
	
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
	
    xintLineCounter = 0
	xintCurrentZokuseiKubun = 0
	
%>



<%For xIdx = 0 To UBound(apOutputKoumokuTbl,2)%>


    <%'ヘッダ + 表示切替ボタン%>
    <% If xintCurrentZokuseiKubun <> cint(apOutputKoumokuTbl(0, xIdx)) Then%>
    <% xintOutIndexCounter = cint(apOutputKoumokuTbl(3,xIdx)) %>

        
        <div class="LargeSegmentBlock FullWidth">
        
	        <div class="LargeSegmentTitleHeader">
		        <table width="100%">
		        
		        <tr>
			        <td class="cell_left" style="vertical-align:middle; width:150px;">
				        <%= apOutputKoumokuTbl(1,xIdx) %>
				    </td>
				    <td class="cell_left" style="vertical-align:middle">
				        <input type="checkbox" class="AllKoumokuCheckBox" id="idKoumokuCheckBox_<%= apOutputKoumokuTbl(0,xIdx)%>" onclick="afAjax_ReloadSelectDownloadLayer_AllCheck(<%= apOutputKoumokuTbl(0,xIdx)%>);">
				        <label for="idKoumokuCheckBox_<%= apOutputKoumokuTbl(0,xIdx)%>" style="margin-top:-10px;">全選択</label>
			        </td>
			        <td class="cell_right">
				        <input type="image" src="<%= P_CON_IMG_LARGE_TOGGLE_CLOSE%>" class="LargeSegmentToggleButton img_button SelectDownloadZokuseiButton_<%= apOutputKoumokuTbl(0,xIdx)%>" onclick="afAjax_ReloadSelectDownloadLayer_toggle(<%= apOutputKoumokuTbl(0, xIdx) %>);" alt="<%= apOutputKoumokuTbl(1,xIdx) %>の表示切替">
			        </td>
		        </tr>
		        </table>
	        </div>
	        
            <%'出力項目選択エリア%>
            <div id="idLargeSegmentToggleBlock_<%= apOutputKoumokuTbl(0, xIdx) %>" class="idLargeSegmentToggleBlock_Kihonzokusei">
                <table width="880px"cellpadding="4">

		            <tr>

	    <% xintCurrentZokuseiKubun = cint(apOutputKoumokuTbl(0,xIdx)) %>
    <%End If%>

        <% '１項目の出力処理 %>
        <% Do Until cint(apOutputKoumokuTbl(3,xIdx)) = xintOutIndexCounter %>
            <% '空の項目 %>
            <%IF xintsequenceCounter = 0 Then %>
                <%'
                 If cint(apOutputKoumokuTbl(3,xIdx)) = xintOutIndexCounter + 1 OR cint(apOutputKoumokuTbl(3,xIdx)) = xintOutIndexCounter + 2 OR cint(apOutputKoumokuTbl(3,xIdx)) = xintOutIndexCounter + 3 Then
                 %>
                    <td width="20px" ></td>
        	        <td width="200px" ></td>
                    <%
                    xintOutIndexCounter = xintOutIndexCounter + 1 '項番号カウントのカウントアップ
                    %>
	                <% xintsequenceCounter = xintsequenceCounter + 1 '一行あたりの表示項目数カウントのカウントアップ% %>
                <% Else %>
                    <%
                    xintOutIndexCounter = xintOutIndexCounter + 4 '項番号カウントのカウントアップ
                    %>
	            <% End If %>
	        <% Else %>
	            <td width="20px" ></td>
        	    <td width="200px" ></td>
                <% xintOutIndexCounter = xintOutIndexCounter + 1 '項番号カウントのカウントアップ%>
	            <% xintsequenceCounter = xintsequenceCounter + 1 '一行あたりの表示項目数カウントのカウントアップ%>
	            <%IF xintsequenceCounter = 4 Then%>
                    </tr>
                    <% xintsequenceCounter = 0 %>
	            <%End If %>
            <% End If%>
	    <% Loop %>
            <td width="20px" >
                <%If InStr(xstrSentakuKoumokuNo,"," & apOutputKoumokuTbl(2,xIdx) & ",") > 0 Then %>
                    <input type="checkbox" class="KoumokuCheckBox" id="Checkbox_<%= apOutputKoumokuTbl(2,xIdx)%>" value="<%= apOutputKoumokuTbl(2,xIdx)%>" checked>
	                
	            <%Else %>
	                <input type="checkbox" class="KoumokuCheckBox" id="Checkbox_<%= apOutputKoumokuTbl(2,xIdx)%>" value="<%= apOutputKoumokuTbl(2,xIdx)%>">
	            <%End If %>
	        </td>
	        <td width="200px" >
	            <label for="Checkbox_<%= apOutputKoumokuTbl(2,xIdx)%>"><%= apOutputKoumokuTbl(4,xIdx)%></label>
	        </td>
	        <% xintOutIndexCounter = xintOutIndexCounter + 1 '項番号カウントのカウントアップ%>
	        <% xintsequenceCounter = xintsequenceCounter + 1 '一行あたりの表示項目数カウントのカウントアップ%>
	    
            <%IF xintsequenceCounter = 4 Then%>
                </tr>
                <% xintsequenceCounter = 0 %>
                <tr>
	        <%End If %>
	
    <% If apOutputCnt > xIdx + 1 Then%>
	    <% If xintCurrentZokuseiKubun <> cint(apOutputKoumokuTbl(0, xIdx + 1)) Then%>
	        <% Do Until xintsequenceCounter = 4 %>
	            <td width="20px" ></td>
	            <td width="200px" ></td>
	            <% xintsequenceCounter = xintsequenceCounter + 1 '一行あたりの表示項目数カウントのカウントアップ%>
	        <% Loop %>
	        </table>
	        </div>
	        </div>
	        <% xintsequenceCounter = 0 %>
        <%End If %>
    <%End If %>

<%NEXT%>
<% Do Until xintsequenceCounter = 4 %>
    <td width="20px" ></td>
    <td width="200px" ></td>
    <% xintsequenceCounter = xintsequenceCounter + 1 '一行あたりの表示項目数カウントのカウントアップ%>
<% Loop %>
	            </table>
	        </div>
	        
	    </div>

<%
Sub asReturn(xReturnCode)
'************************************************************************
'*  関数名　　: Function asReturn() 
'*  機能概要　: 呼び出し元にコードを返却する
'*  引数　　　: xReturnCode：返却コード
'*  備考　　　: 
'*  更新履歴　: Rev 13.9.24 新規作成 by 成尾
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
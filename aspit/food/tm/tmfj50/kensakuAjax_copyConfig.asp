<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfj50/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_copyConfig.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'*              : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not(cfSessionCheck_t) Then
        Response.End
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apstrLogName				= apRequestDataMap.GetStr("strLogName")
    apstrMailAddress			= apRequestDataMap.GetStr("strMailAddress_Insert")
	apstrJushinConfigName		= apRequestDataMap.GetStr("strJushinConfigName_Insert")
	aplngMailAddressID			= apRequestDataMap.GetLng("lngMailAddressId_Insert",0)
	apblnSendMailFlg			= cfIIf(apRequestDataMap.GetInt("chkSendMail",0) = 1 , True, False)
	apstrWorkCreateDate			= cfFormatDateTime(Now)
	apintMailAddressUpdateKbn	= apRequestDataMap.GetInt("intMailAddressUpdateKbn",0)
    apintResultCode				= G_CON_RESULT_CODE_SUCCESSFUL
    
    
    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    Call asMain_MeisaiSearch()
    
    '--------------------------------------------------
    ' DB接続解除
    '--------------------------------------------------
    Call cfCloseDatabase
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    If apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        Call asCreateHtml_MeisaiSearch()
    Else
        Call asCreateHtml_MeisaiSearch_Error()
    End If
    Set apRequestDataMap = Nothing
    
Sub asMain_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiSearch()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'************************************************************************
    
    If apblnIsError Then
        'エラー動作の確認
        apintResultCode = G_CON_RESULT_CODE_NG
        Exit Sub
    End If
    
        
    '--------------------------------------------------------
    ' 複写元表示用データを取得
    '--------------------------------------------------------
    If Not afGetWorkDataList() Then
        Exit Sub
    End If

    
End Sub



Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 複写元表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'*              : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTemp
    Dim xTempCnt
    Dim xTempTbl()
    Dim xIdx
    
    afGetWorkDataList = False
    

    Set xParameterList = New ParameterList
    

    aparrSelJushinNaiyoTbl	= Split(apstrSelJushinNaiyo,",")
    aparrSelKigyoCdTbl		= Split(aplngSelKigyoCd,",")
    
    
    
	'SQL文(表示用リスト取得)
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [M_送信ﾒｰﾙｱﾄﾞﾚｽ管理].[ﾒｰﾙｱﾄﾞﾚｽID]"
	xSql = xSql & ",[M_送信ﾒｰﾙｱﾄﾞﾚｽ管理].[ﾒｰﾙｱﾄﾞﾚｽ]"
	xSql = xSql & ",[受信設定名称]"
	xSql = xSql & ",[M_送信ﾒｰﾙ管理].[業務区分]"
	xSql = xSql & ",[業務名称]"
	xSql = xSql & ",[M_送信ﾒｰﾙ管理].[企業CD]"
	xSql = xSql & ",CASE WHEN [M_送信ﾒｰﾙ管理].[企業CD] = 0 THEN '全企業' ELSE [企業名称] END"
	xSql = xSql & ",[M_送信ﾒｰﾙ管理].[店舗CD]"
	xSql = xSql & ",[店舗名称]"
	xSql = xSql & ",[M_送信ﾒｰﾙ管理].[仕入先CD]"
	xSql = xSql & ",[M_送信ﾒｰﾙ管理].[営業所CD]"
	xSql = xSql & ",[営業所名称]"
	xSql = xSql & ",[送信区分]"
	xSql = xSql & ",[送信時刻]"
	xSql = xSql & ",[受注明細表示区分]"
	xSql = xSql & ",[食材明細表示区分]"
	xSql = xSql & ",CASE WHEN [通知時刻_00] = 1 THEN '00:30' ELSE '' END"
	xSql = xSql & ",CASE WHEN [通知時刻_01] = 1 THEN '01:30' ELSE '' END"
	xSql = xSql & ",CASE WHEN [通知時刻_02] = 1 THEN '02:30' ELSE '' END"
	xSql = xSql & ",CASE WHEN [通知時刻_03] = 1 THEN '03:30' ELSE '' END"
	xSql = xSql & ",CASE WHEN [通知時刻_04] = 1 THEN '04:30' ELSE '' END"
	xSql = xSql & ",CASE WHEN [通知時刻_07] = 1 THEN '07:30' ELSE '' END"
	xSql = xSql & ",CASE WHEN [通知時刻_08] = 1 THEN '08:30' ELSE '' END"
	xSql = xSql & ",CASE WHEN [通知時刻_09] = 1 THEN '09:30' ELSE '' END"
	xSql = xSql & ",CASE WHEN [通知時刻_10] = 1 THEN '10:30' ELSE '' END"
	xSql = xSql & ",CASE WHEN [通知時刻_11] = 1 THEN '11:30' ELSE '' END"
	xSql = xSql & ",CASE WHEN [通知時刻_12] = 1 THEN '12:30' ELSE '' END"
	xSql = xSql & ",CASE WHEN [通知時刻_13] = 1 THEN '13:30' ELSE '' END"
	xSql = xSql & ",CASE WHEN [通知時刻_14] = 1 THEN '14:30' ELSE '' END"
	xSql = xSql & ",CASE WHEN [通知時刻_15] = 1 THEN '15:30' ELSE '' END"
	xSql = xSql & ",CASE WHEN [通知時刻_16] = 1 THEN '16:30' ELSE '' END"
	xSql = xSql & ",CASE WHEN [通知時刻_17] = 1 THEN '17:30' ELSE '' END"
	xSql = xSql & ",CASE WHEN [通知時刻_18] = 1 THEN '18:30' ELSE '' END"
	xSql = xSql & ",CASE WHEN [通知時刻_19] = 1 THEN '19:30' ELSE '' END"
	xSql = xSql & ",CASE WHEN [通知時刻_20] = 1 THEN '20:30' ELSE '' END"
	xSql = xSql & ",CASE WHEN [通知時刻_21] = 1 THEN '21:30' ELSE '' END"
	xSql = xSql & ",CASE WHEN [通知時刻_22] = 1 THEN '22:30' ELSE '' END"
	xSql = xSql & ",CASE WHEN [通知時刻_23] = 1 THEN '23:30' ELSE '' END"
	xSql = xSql & ",[仕入先名称]"
    xSql = xSql & ",CASE WHEN EXISTS"
    xSql = xSql & " (SELECT [M_FTP企業管理_新].[企業CD] FROM [M_FTP企業管理_新]"
    xSql = xSql & " WHERE [M_FTP企業管理_新].[企業CD] = [M_送信ﾒｰﾙ管理].[企業CD]"
    xSql = xSql & ") THEN 1 ELSE 0 END AS FTP企業管理_新"
	xSql = xSql & " LEFT JOIN [M_送信ﾒｰﾙ管理]"
	xSql = xSql & " ON [M_送信ﾒｰﾙｱﾄﾞﾚｽ管理].[ﾒｰﾙｱﾄﾞﾚｽID] = [M_送信ﾒｰﾙ管理].[ﾒｰﾙｱﾄﾞﾚｽID]"
	xSql = xSql & " LEFT JOIN [M_承認却下ﾒｰﾙ管理]"
	xSql = xSql & " ON [M_送信ﾒｰﾙｱﾄﾞﾚｽ管理].[ﾒｰﾙｱﾄﾞﾚｽID] = [M_承認却下ﾒｰﾙ管理].[ﾒｰﾙｱﾄﾞﾚｽID]"
	xSql = xSql & "	AND [M_送信ﾒｰﾙ管理].[企業CD] = [M_承認却下ﾒｰﾙ管理].[企業CD]"
	xSql = xSql & "	AND [M_送信ﾒｰﾙ管理].[業務区分] = 2"
	xSql = xSql & " LEFT JOIN [M_企業]"
	xSql = xSql & " ON [M_送信ﾒｰﾙ管理].[企業CD] = [M_企業].[企業CD]"
	xSql = xSql & " LEFT JOIN [M_店舗]"
	xSql = xSql & " ON [M_送信ﾒｰﾙ管理].[企業CD] = [M_店舗].[企業CD]"
	xSql = xSql & " AND [M_送信ﾒｰﾙ管理].[店舗CD] = [M_店舗].[店舗CD]"
	xSql = xSql & " LEFT JOIN [M_仕入先営業所]"
	xSql = xSql & " ON [M_送信ﾒｰﾙ管理].[仕入先CD] = [M_仕入先営業所].[仕入先CD]"
	xSql = xSql & " AND [M_送信ﾒｰﾙ管理].[営業所CD] = [M_仕入先営業所].[営業所CD]"
	xSql = xSql & " LEFT JOIN [M_仕入先]"
	xSql = xSql & " ON [M_送信ﾒｰﾙ管理].[仕入先CD] = [M_仕入先].[仕入先CD]"
	xSql = xSql & " LEFT JOIN [MNT_業務ﾒｰﾙ管理]"
	xSql = xSql & " ON [M_送信ﾒｰﾙ管理].[業務区分] = [MNT_業務ﾒｰﾙ管理].[業務区分]"
	xSql = xSql & " AND [MNT_業務ﾒｰﾙ管理].[利用者区分] = ?"
	Call xParameterList.AddNumeric(apstrWkComType, 10, 0)		'利用者区分…Numeric(10, 0)
    xSql = xSql & " LEFT JOIN [M_企業仕入先]"
	xSql = xSql & " ON [M_送信ﾒｰﾙ管理].[企業CD] = [M_企業仕入先].[企業CD]"
    xSql = xSql & " AND [M_送信ﾒｰﾙ管理].[仕入先CD] = [M_企業仕入先].[仕入先CD]"
	xSql = xSql & " WHERE [M_送信ﾒｰﾙ管理].[ﾒｰﾙｱﾄﾞﾚｽID] = ?"
	Call xParameterList.AddNumeric(aplngMailAddressID, 12,0) 'ﾒｰﾙｱﾄﾞﾚｽID, Numeric(12,0)
    
    xSql = xSql & " ORDER BY ﾒｰﾙｱﾄﾞﾚｽID,業務区分,企業CD,仕入先CD,店舗CD,営業所CD"
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGetWorkDataList(kensaku_loss_rateLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        
    Case Else
        'SQL_SUCCESS

    End Select
	
    Set xParameterList = Nothing
    
    afGetWorkDataList = True
    
End Function


Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'************************************************************************
    If apstrSourceId = "" Then
        '検索ボタン押下時
%>

<div id="divResult_MeisaiSearch">
<% Call asCreateHtml_MeisaiSearch_Result() %>
</div>
<%
    Else
        'ページ遷移時
        Call asCreateHtml_MeisaiSearch_Result()
    End If
End Sub

Sub asCreateHtml_MeisaiSearch_Result()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Result()
'*  機能概要    : 検索処理結果HTMLを出力する(検索条件部以外)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'************************************************************************
    Dim xIdx

%>
<span style="color:red;">複写元に紐付くメール受信設定をすべて複写先に登録します。<br />
						 ※複写先が既に存在する場合、メール受信設定は上書きされます。</span>	

<div id="divSendMail_Copy" style="margin: 20px 0px 20px 150px;">
	<label>
		<input type="checkbox" id="chkSendMail" checked/>登録後確認メールを送信
	</label>
</div>

<table>
<tr>
    <td>
        <div id="divBack_Copy" style="width: 100%">
            <img src="<% cwStr(G_CON_IMG_BTN_SUB_RETURN) %>" name="imgBack_Copy" class="img_button left" style="margin: 0px 5px 5px 0px;"
                alt="戻る" title="戻る" />
        </div>  
    </td>
</tr>

<%
If aplngRecordCnt > 0 Then
%>
<tr>
    <td>
        <span style="font-weight:bold;">複写されるメール受信設定</span>
    </td>
</tr>
<tr>
    <td>
        <table class="tbl_radius tbl_shadow tbl_border">
        <%
	        Call asCreateHtml_MeisaiSearch_TableHeader()
            For xIdx = 0 To aplngRecordCnt - 1
		        'メール受信設定明細をHTML出力
		        Call asCreateHtml_MeisaiSearch_TableField(xIdx)
            Next
        %>
        </table>
    </td>
</tr>
<%
Else
%>
<tr>
    <td>
        <span style="font-weight:bold;">複写されるメール受信設定はありません</span>
    </td>
</tr> 
<%
End If
%>
</table>
<input type="hidden" id="hidMeisaiSearchResult" value="0" />
<input type="hidden" id="strWorkCreateDate"     value="<% cwStr(apstrWorkCreateDate) %>" />
<input type="hidden" id="lngRecordCnt"          value="<% cwStr(aplngRecordCnt) %>" />
<input type="hidden" id="strSourceId" />
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'*              : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
%>
<% If apstrWkComType = CON_SIIRE Then %>
    <tr>
	    <td class="cell_header cell_center" rowspan="2" style="width:120px;" nowrap>受信内容</td>
        <td class="cell_header cell_center" rowspan="2" style="width:120px;" nowrap>メール本文に<br />食材明細を表示</td>
	    <td class="cell_header cell_center" colspan="3" nowrap>設定対象</td>
        <td class="cell_header cell_center" rowspan="2" style="width:120px;" nowrap>通知時刻</td>
        <td class="cell_header cell_center" colspan="2" nowrap>送信する</td>
    </tr>
    <tr>
        <td class="sub_cell_header2 cell_center" style="width:150px;" nowrap>企業名</td>
        <td class="sub_cell_header2 cell_center" style="width:150px;" nowrap>店舗名</td>
        <td class="sub_cell_header2 cell_center" style="width:150px;" nowrap>営業所名</td>    
        <td class="cell_header cell_center" style="width:80px;" nowrap>タイミング</td>
        <td class="cell_header cell_center" style="width:60px;" nowrap>時刻</td>
    </tr>
<% Else %>
    <tr>
	    <td class="cell_header cell_center" rowspan="2" style="width:150px;" nowrap>受信内容</td>
	    <td class="cell_header cell_center" colspan="3" nowrap>設定対象</td>
    </tr>
    <tr>
        <td class="sub_cell_header2 cell_center" style="width:200px;height:25px;" nowrap>仕入先名</td>
        <td class="sub_cell_header2 cell_center" style="width:200px;" nowrap>営業所名</td>    
        <td class="sub_cell_header2 cell_center" style="width:200px;" nowrap>店舗名</td>
    </tr>
<% End If %>

<%
End Sub

Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'************************************************************************
    Const IDX_MAILADDRESS_ID				= 0		'ﾒｰﾙｱﾄﾞﾚｽID
    Const IDX_MAILADDRESS					= 1		'ﾒｰﾙｱﾄﾞﾚｽ
    Const IDX_RECEPTION_CONFIG_NAME			= 2		'受信設定名称
    Const IDX_GYOMU_KBN						= 3		'業務区分
    Const IDX_GYOMU_NAME					= 4		'業務名称
    Const IDX_KIGYO_CODE					= 5		'企業CD
    Const IDX_KIGYO_NAME					= 6		'企業名称
    Const IDX_TENPO_CODE					= 7		'店舗CD
    Const IDX_TENPO_NAME					= 8		'店舗名称
    Const IDX_SHIIRESAKI_CODE				= 9		'仕入先CD
    Const IDX_EIGYOSHO_CODE					= 10	'営業所CD
    Const IDX_EIGYOSHO_NAME					= 11	'営業所名称
    Const IDX_SENDING_KBN					= 12	'送信区分
    Const IDX_SENDING_TIME					= 13	'送信時刻
    Const IDX_JUCHU_MEISAI_DISPLAY_FLG		= 14	'受注明細表示区分
    Const IDX_SHOKUZAI_MEISAI_DISPLAY_FLG	= 15	'食材明細表示区分
    Const IDX_SHIIRESAKI_NAME				= 38	'仕入先名称
    
    Dim xIdx
    Dim xCnt
    Dim xstrTime
    Dim xKubun
    Dim xblnMailAddressFlg
    
    
    
    '通知時刻を取得
    xstrTime = ""
    If Cint(aparrRecordTbl(IDX_GYOMU_KBN,vIdx)) = 2 Then 
		For xIdx = 0 To 21
			If aparrRecordTbl(IDX_SHOKUZAI_MEISAI_DISPLAY_FLG + 1 + xIdx, vIdx) <> "" Then
				If xCnt = 2 Then
					xstrTime = xstrTime & " 他"
					Exit For
				End If
				If xCnt <> 0 Then
					xstrTime = xstrTime & "、"
				End If

				xstrTime = xstrTime & aparrRecordTbl(IDX_SHOKUZAI_MEISAI_DISPLAY_FLG + 1 + xIdx, vIdx)
				xCnt = xCnt + 1
			End If
		Next
	Else
		xstrTime = "-"
    End If
    
    xKubun = aparrRecordTbl(IDX_RECEPTION_CONFIG_NAME, vIdx)

%>

<% If apstrWkComType = CON_SIIRE Then %>
    <tr>
	    <td class="cell_field cell_left" nowrap>
	        <% cwStr(aparrRecordTbl(IDX_GYOMU_NAME, vIdx)) %>
	    </td>
	    <td class="cell_field cell_center" nowrap>
		    <% 
		    Select Case aparrRecordTbl(IDX_SHOKUZAI_MEISAI_DISPLAY_FLG, vIdx)
		    Case "0"
			    cwStr("明細表示しない") 
		    Case "1"
			    cwStr("明細表示する") 
		    Case Else
			    cwStr("-") 
		    End Select
		    %>
        </td>
        <td class="cell_field cell_left" nowrap>
		    <% cwStr(aparrRecordTbl(IDX_KIGYO_NAME,vIdx)) %>
        </td>
        <td class="cell_field <% cwStr(cfIIf(Cint(aparrRecordTbl(IDX_TENPO_CODE,vIdx)) = 0, "cell_center","cell_left")) %>" nowrap>
		    <% cwStr(cfIIf(aparrRecordTbl(IDX_TENPO_CODE,vIdx) = "0", "-",aparrRecordTbl(IDX_TENPO_NAME,vIdx))) %>
        </td>
        <td class="cell_field <% cwStr(cfIIf(Cint(aparrRecordTbl(IDX_EIGYOSHO_CODE,vIdx)) = 0, "cell_center","cell_left")) %>" nowrap>
		    <% 
			    Select Case aparrRecordTbl(IDX_EIGYOSHO_CODE,vIdx)
			    Case "9999"
				    cwStr("全営業所")
			    Case "0"
				    If Cint(aparrRecordTbl(IDX_GYOMU_KBN,vIdx)) = P_CON_KBN_GYOMU_SHOKUZAI_SHONIN Then
					    cwStr("-")
				    Else
					    cwStr(" ")
				    End If
			    Case Else
				    cwStr(aparrRecordTbl(IDX_EIGYOSHO_NAME,vIdx)) 
			    End Select	
		    %>
        </td>
        <td class="cell_field cell_center" nowrap>
		    <% cwStr(xstrTime) %>
        </td>
        <td class="cell_field cell_center" nowrap>
		    <% 
		    Select Case aparrRecordTbl(IDX_SENDING_KBN, vIdx)
		    Case "0"
			    If Cint(aparrRecordTbl(IDX_GYOMU_KBN,vIdx)) = P_CON_KBN_GYOMU_JUCHU_OSHIRASE Or Cint(aparrRecordTbl(IDX_GYOMU_KBN,vIdx)) = P_CON_KBN_GYOMU_SHOKUZAI_HACCHU Then
				    cwStr("常時") 
			    Else
				    cwStr("-")
			    End If
		    Case "1"
			    If Cint(aparrRecordTbl(IDX_GYOMU_KBN,vIdx)) <> P_CON_KBN_GYOMU_SHOKUZAI_SHONIN Then
				    cwStr("受注有り時") 
			    Else
				    cwStr("-")
			    End If
		    Case Else
			    cwStr("-") 
		    End Select
		    %>
        </td>
        <td class="cell_field cell_center" nowrap>
		    <% 
		    Select Case Trim(aparrRecordTbl(IDX_SENDING_TIME,vIdx))
		    Case ""
			    If Cint(aparrRecordTbl(IDX_GYOMU_KBN,vIdx)) = P_CON_KBN_GYOMU_JUCHU_OSHIRASE Or Cint(aparrRecordTbl(IDX_GYOMU_KBN,vIdx)) = P_CON_KBN_GYOMU_SHOKUZAI_HACCHU Then
				    cwStr("") 
			    Else
				    cwStr("-")
			    End If
		    Case Else
			    cwStr(aparrRecordTbl(IDX_SENDING_TIME,vIdx)) 
		    End Select
			    %>
        </td>
    
    </tr>
<% Else %>
    <tr>
	    <td class="cell_field cell_left" nowrap>
	        <% cwStr(aparrRecordTbl(IDX_GYOMU_NAME, vIdx)) %>
	    </td>

        <td class="cell_field cell_left <% cwStr(cfIIf(Cint(aparrRecordTbl(IDX_GYOMU_KBN,vIdx)) = P_CON_KBN_GYOMU_URIAGE_MAIL, "cell_center","cell_left")) %>" nowrap>
        <% If (Clng(aparrRecordTbl(IDX_GYOMU_KBN,vIdx)) = P_CON_KBN_GYOMU_URIAGE_MAIL) Then %>
            <%cwStr("-")%>
        <% Else %>
		    <% cwStr(aparrRecordTbl(IDX_SHIIRESAKI_NAME,vIdx)) %>
        <% End If %>

        </td>
        <td class="cell_field <% cwStr(cfIIf(Cint(aparrRecordTbl(IDX_EIGYOSHO_CODE,vIdx)) = 0, "cell_center","cell_left")) %>" nowrap>
		    <% 
			    Select Case aparrRecordTbl(IDX_EIGYOSHO_CODE,vIdx)
			    Case "9999"
				    cwStr("全営業所")
			    Case "0"
				    If (Cint(aparrRecordTbl(IDX_GYOMU_KBN,vIdx)) = P_CON_KBN_GYOMU_SHOKUZAI_SHONIN) OR (Clng(aparrRecordTbl(IDX_GYOMU_KBN,vIdx)) = P_CON_KBN_GYOMU_URIAGE_MAIL) Then
					    cwStr("-")
				    Else
					    cwStr(" ")
				    End If
			    Case Else
				    cwStr(aparrRecordTbl(IDX_EIGYOSHO_NAME,vIdx)) 
			    End Select	
		    %>
        </td>
        <td class="cell_field <% cwStr(cfIIf(Cint(aparrRecordTbl(IDX_TENPO_CODE,vIdx)) = 0, "cell_center","cell_left")) %>" nowrap>
		    <% cwStr(cfIIf(aparrRecordTbl(IDX_TENPO_CODE,vIdx) = "0", "-",aparrRecordTbl(IDX_TENPO_NAME,vIdx))) %>
        </td>
    </tr>

<% End If %>


<%
End Sub


Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(apintResultCode) %>" />
<%  
End Sub
%>

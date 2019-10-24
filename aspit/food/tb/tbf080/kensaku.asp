<!-- kensaku.asp Rev 15.8.31 -->

<%
'************************************************************************
'*	ファイル名　: kensaku.asp
'*  版数　　　　: 001
'*  機能概要　　: 検索条件を表示
'*  備考　　　　:
'*  更新履歴　　: 2011/05/09 Ver 001 版数を001とする by 神田
'*			　　: Rev 11.12.22 新勤怠管理対応 by 高木
'*				: Rev 15.1.22  日付切替対応時の改修漏れ対応 by 土井
'*              : Rev 15.8.31  №15_035 店舗ごとに部署作成・時間表記対応 by 福岡
'*				: Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************

'◆◆変数宣言◆◆
Dim aplngKigyoCd		'企業CD
Dim apstrToday			'本日度
Dim	apstrMonth			'今月度
Dim apstrTenpoData()	'店舗検索結果データ
Dim aplngTenpoCnt		'店舗検索データ総数
Dim apFcFlg				'FCｵｰﾅｰ企業ﾌﾗｸﾞ(0:FC情報なし 1:FC情報あり)
Dim apstrTenpoNm		'店舗


Sub asMain_Kensaku()
'************************************************************************
'*  関数名　　: Sub asMain_Kensaku()
'*  版数　　　: 001
'*  機能概要　: 検索部ﾃﾞｰﾀ取得処理
'*  引数　　　: 無し
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　:
'*  更新履歴　: 2011/05/09 Ver 001 版数を001とする by 神田
'*			  : Rev 11.12.22 新勤怠管理対応 by 高木
'************************************************************************

	If Not afGetShime() Then
		Exit Sub
	End If

	'M_店舗を検索し、データを配列に格納
	If Not afGetTenpo() Then
		Exit Sub
	End If
	
	'M_企業修正 勤怠確認チェックの取得（店舗確認状況の表示/非表示）
	If Not afGetKintaiChk() Then
		Exit Sub
	End If
	
End Sub
%>

<%
Function afGetShime()
'************************************************************************
'*  関数名　　: Function afGetShime() 
'*  版数　　　: 001
'*  機能概要　: 締年月を取得
'*  引数　　　: 無し
'*  戻り値　　: True:取得成功 / False:取得失敗
'*  備考　　　:
'*  更新履歴　: 2011/05/09 Ver 001 版数を001とする by 神田
'*			  : Rev 11.12.22 新勤怠管理対応 by 高木
'*　　　　　　: Rev 15.1.22  日付切替対応時の改修漏れ対応 by 土井
'*			  : Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xSql 
Dim xData()
Dim xCount
Dim xSystemDate
Dim xSystemDate2
Dim xResultCode
	
	afGetShime = False
	
	apintKintaiMstFlg = 0

	xSql = "SELECT 締日,日付切替時刻,月度ﾌﾗｸﾞ,日付切替区分 FROM M_勤怠基本 WHERE 企業CD = " & aplngKigyoCd

    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCount, xData, "afGetShime(kensaku.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
	    'ﾃﾞｰﾀ無し
		if apintFcKbn = 0 then
			apintErrCd = 1
			Exit Function
		else
			'--- FCｻﾞｰ企業ﾃﾞｰﾀの取得
			xSql = ""
			xSql = xSql & " SELECT 締日,日付切替時刻,月度ﾌﾗｸﾞ,日付切替区分"
			xSql = xSql & " FROM M_勤怠基本"
			xSql = xSql & " WHERE 企業CD IN"
			xSql = xSql & "		("
			xSql = xSql & "		 SELECT 企業CD"
			xSql = xSql & "		 FROM (" & cfGetSelectedTenpoSubQuery(apintFcKbn, aplngKigyoCd, apstrUserId, apintTenpoKbn, apstrKitenbi, 0, 0)
			xSql = xSql & "			  ) WK_FC企業"
			xSql = xSql & "		)"
				
                
            xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCount, xData, "afGetShime(kensaku.asp)", SESSION("PROCID"), False)
            Select Case xResultCode
            Case SQL_SUCCESS
            Case SQL_DATA_NONE
			    'ﾃﾞｰﾀ無し
				apintErrCd = 1
				Exit Function
            Case Else
                'SQL_NG
                If cfSystemRetryPossible(xResultCode) Then
			        'ｴﾗｰ
				    apintErrCd = 99
                Else
			        'ｴﾗｰ
				    apintErrCd = 98
                End If
				Exit Function
            End Select
			
			apintKintaiMstFlg = 1
		end if
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
	        'ｴﾗｰ
		    apintErrCd = 99
		    Exit Function
        Else
	        'ｴﾗｰ
		    apintErrCd = 98
		    Exit Function
        End If
    End Select
	xSystemDate = cfSetDatetime
	
	'日付切替区分対応（日付切替時刻までを当日として扱うか、前日として扱うか）
	xSystemDate2=cfSetDatetime()
    If xData(1,0) = "00:00" Then
        xSystemDate = Format(xSystemDate2,"YYYY/MM/DD")
    Else        
        If xData(3,0) = "0" Then
            If Format(xSystemDate2,"HH:NN") < xData(1,0) Then
                xSystemDate = Format(DateAdd("d", -1, xSystemDate2),"YYYY/MM/DD")
            Else                
                xSystemDate = Format(xSystemDate2,"YYYY/MM/DD")
            End If            
        Else
            If Format(xSystemDate2,"HH:NN") < xData(1,0) Then
                xSystemDate = Format(xSystemDate2,"YYYY/MM/DD")
            Else
                xSystemDate = Format(DateAdd("d", 1, xSystemDate2),"YYYY/MM/DD")
            End If            
        End If    
    End If
	apstrToday=xSystemDate
	
	Call csGetGetudo(apstrToday,xData(0,0),xData(2,0),apstrMonth)	'月度取得

	afGetShime = True
			
End Function
%>

<%
Function afGetTenpo()
'************************************************************************
'*  関数名　　: Function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:取得成功 / False:取得失敗
'*  備考　　　:
'*  更新履歴　: 2011/05/09 Ver 001 版数を001とする by 神田
'*			　: Rev 11.12.22 新勤怠管理対応 by 高木
'*			  : Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xSql	
Dim xCnt
Dim xSetData()
Dim xIdx
Dim xResultCode

	afGetTenpo = False		'戻り値初期化
	apFcFlg    = 0			'FCｵｰﾅｰ企業ﾌﾗｸﾞ初期化
	
	'SQL文作成(FCザー取得)
	xsql = afGetKigyoSql(0,0)
''	Call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp)" & ":【SQL】" & xSql, "Debug", apstrID)
	
    '検索データの取得
    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCnt, xSetData, "afGetTenpo(kensaku.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
		'ﾃﾞｰﾀ有り
		aplngTenpoCnt = xCnt
		'--- FCｵｰﾅｰ企業ﾌﾗｸﾞ設定
		apFcFlg = 1
		ReDim apstrTenpoData(1,xCnt)
		apstrTenpoData(0,0) = 0
		apstrTenpoData(1,0) = "直営"
		For xIdx = 0 To xCnt-1
			apstrTenpoData(0,xIdx+1) = xSetData(0,xIdx)
			apstrTenpoData(1,xIdx+1) = xSetData(1,xIdx)
		Next
    Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    'ｴﾗｰ
			apintErrCd = 99
        Else
		    'ｴﾗｰ
			apintErrCd = 98
        End If
		Exit Function
    End Select
	
	afGetTenpo = True		'戻り値セット
	
End Function
%>

<%
Function afGetKintaiChk()
'************************************************************************
'*  関数名　　: Function afGetKintaiChk() 
'*  版数　　　: 001
'*  機能概要　: 勤怠確認区分の取得
'*  引数　　　: 無し
'*  戻り値　　: True:取得成功 / False:取得失敗
'*  備考　　　:
'*  更新履歴　: Rev 11.12.22 新勤怠管理対応 by 高木
'*			  : Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xSql	
Dim xSql2
Dim xResult
Dim xGetData
Dim xIdx
Dim xResultCode

	afGetKintaiChk = False		'戻り値初期化

	'SQL文作成
	xSql2 = afGetKintaiChkSql(0,0)
	
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "     SUM( 勤怠確認区分 )"
	xSql = xSql & " FROM"
	xSql = xSql & "     (" & xSql2
	xSql = xSql & "     )"
	xSql = xSql & "     WK_勤怠確認区分"
''	Call csOutputLogTxt(err.number, "afGetKintaiChk(kensaku.asp)" & ":【SQL】" & xSql, "Debug", apstrID)
	 
    xResultCode = cfSelectFirstData_CPT(xSql, Nothing, xGetData, "afGetKintaiChk(kensaku.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
	    'ﾃﾞｰﾀ有り
		if xGetData = "0" then
			apintKintaiChkKbnFlg = 0
		else
			apintKintaiChkKbnFlg = 1
		end if
    Case SQL_DATA_NONE
	    'ﾃﾞｰﾀ無し
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
	        'ｴﾗｰ
		    apstrMessage = MSG_ERR001
        Else
	        'ｴﾗｰ
		    apstrMessage = MSG_ERR057
        End If
		apintErrCd = -99
		Exit Function
    End Select
	
	afGetKintaiChk = True		'戻り値セット
	
End Function
%>

<%
Sub asMakeHtml_Kensaku()
'************************************************************************
'*  関数名　　: Sub asMakeHtml_Kensaku() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/05/09 Ver 001 版数を001とする by 神田
'*            : Rev 15.8.31  №15_035 店舗ごとに部署作成・時間表記対応 by 福岡
'*			  : Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xIdx
%>
<form name="frmSearch" id="idFrmSearch" method="post" action="common.asp" target="_self">

<div class="divKensakuFrame">

	<table align="center" width="800px" class="tbl_radius tbl_shadow tbl_border">
	<tr height="24">
		<td nowrap width="100px" class="cell_header">締年月</td>
		<td nowrap class="cell_field">
			<input type="hidden" name="hidShimeM" value="<%=apstrMonth%>">
			<!-- 月ｾｯﾄ -->
			<select size="1" name="selYear" style="height: 20px; width: 55px" onchange="asSetDate();">
			<%For xIdx = CLng(left(apstrMonth,4)-2) To CLng(left(apstrMonth,4))
				If xIdx = DatePart("yyyy",DateAdd("m",-1,apstrToday)) Then
				'最終締年月%>
					<option value="<%=xIdx%>" selected><%=xIdx%></option>
			<%	Else%>
					<option value="<%=xIdx%>"><%=xIdx%></option>
			<%	End If
			Next%>
			</select>年
			<!-- 月ｾｯﾄ -->
			<select size="1" name="selMonth" style="height: 20px; width: 40px" onchange="asSetDate();">
			<%For xIdx = 1 To 12
				If xIdx = DatePart("m",DateAdd("m",-1,apstrToday)) Then
				'システム月%>
					<option value="<%=cfZeroFmt(xIdx,2)%>" selected><%=xIdx%></option>
			<%	Else%>
					<option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
			<%	End If			
			Next%>
			</select>月度
		</td>
	</tr>
<%If apFcFlg = 1Then

	if CLng(apintFcKbn) = 1 then

		'FCｼﾞｰﾛｸﾞｲﾝ時%>
		<tr height="24">
			<td nowrap width="100px" class="cell_header">企業(R)</td>
			<td nowrap class="cell_field">
				<input type="hidden" id="idSelect_Kigyo_InitValue"		name="Select_Kigyo_InitValue"		>
				<input type="hidden" id="idSelect_Kigyo_FlagNoSelect"	name="Select_Kigyo_FlagNoSelect"	value="1">
				<select id="idKigyoSelector" name="selTenpo" style="WIDTH:270px;"></select>
			</td>
		</tr>
	<%
	else
	%>
	<tr height="24">
		<td nowrap width="100px" class="cell_header">締単位</td>
		<td class="cell_field">
			<input type="radio" name="rdoShime" id="rdoShime_0" value="0" onclick="hidrdoShime.value=this.value;afSetList();" checked><label for="rdoShime_0">企業</label>
			<input type="radio" name="rdoShime" id="rdoShime_1" value="1" onclick="hidrdoShime.value=this.value;afSetList();"><label for="rdoShime_1">直営/FC</label>
			<input type="hidden" name="hidrdoShime" value="0">
		</td>
	</tr>
	<tr height="24">
		<td nowrap width="100px" class="cell_header">企業(E)</td>
		<td nowrap class="cell_field">
			<select name="selTenpo" style="WIDTH:270px">
				<%Call csMakeList(apstrTenpoData,0,1,0,false,aplngTenpoCnt)%>			
			</select>
		</td>
	</tr>
	<%
	end if
	%>
<%End If%>
	<%
	'--- 勤怠確認区分がすべて"0"の場合、非表示
	if apintKintaiChkKbnFlg = 1 then
	%>
	<tr height="24">
		<td nowrap width="100px" class="cell_header">店舗情報</td>
		<td nowrap class="cell_field">
			<input type="radio" name="rdoTenpoKakunin" id="rdoTenpoKakunin_0" value="0" checked><label for="rdoTenpoKakunin_0">表示</label>
			<input type="radio" name="rdoTenpoKakunin" id="rdoTenpoKakunin_1" value="1" ><label for="rdoTenpoKakunin_1">非表示</label>
		</td>
	</tr>
	<%
	end if
	%>
	</table>	

	<!-- 各種ｾﾚｸﾄﾎﾞｯｸｽ用hidden項目 -->
	<input type="hidden" id="idSelect_Common_KitenDay"		name="Select_Common_KitenDay"		value="<%= apstrKitenbi %>">
	<input type="hidden" id="idSelect_Common_Mode"			name="Select_Common_Mode"			value="<%= apintFcKbn %>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd"	name="Select_Common_LogonKigyoCd"	value="<%= aplngKigyoCd %>">
	<input type="hidden" id="idSelect_Common_LogonUserId"	name="Select_Common_LogonUserId"	value="<%= apstrUserId %>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"	name="Select_Common_TenpoKubun"		value="<%= apintTenpoKbn %>">
	<input type="hidden" id="idSelect_Common_FormId"		name="Select_Common_FormId"			value="idFrmSearch">

	<input type="hidden" id="hidErrCd" name="hidErrCd"	value="<%= apintErrCd %>">
	<input type="hidden" id="hidKintaiMstFlg"			value="<%= apintKintaiMstFlg%>">
	<input type="hidden" id="hidKintaiChkKbnFlg"		value="<%= apintKintaiChkKbnFlg%>">

	<input type="hidden" id="hidFcFlg" name="hidFcFlg" value="<%=apFcFlg%>">
	<input type="hidden" name="selTenpoNm" value="<%=apstrTenpoNm%>">
	<input type="hidden" name="hidPhase" value="0">
	
    <input type="hidden" id="hidFcKbn" value="<%= apstrID %>">
	

</div>
</form>
<%
End Sub
%>

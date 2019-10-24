<!-- message.asp -->
<%
'************************************************************************
'*  ファイル名　　: message.asp
'*  機能概要　　　: ﾒｯｾｰｼﾞ画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.1.6 新規作成 by 西野
'*                : Rev 15. 6.8  応援交通費対応 by 田中
'*	              : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*	              : Rev 15.9.1【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'*                : Rev 15.10.7  店舗確認更新後にエラーとなりメッセージが表示されない不具合対応 by 高木
'*	              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim apintSubDispFlg 
%>

<%
Sub asMessageHtml(vMsgCd)
'************************************************************************
'*  関数名      : Sub asMessageHtml() 
'*  機能概要    : ﾒｯｾｰｼﾞ画面を表示
'*  引数        : vMsgCd :情報CD
'*  備考        :
'*  更新履歴    : Rev 12.1.6 新規作成 by 西野
'*              : Rev 15. 6.8  応援交通費対応 by 田中
'*              : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*              : Rev 15.9.1【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'*              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'*              : Rev 17.4.24  No.17_011 【タイムアウト・内部エラー改善②】vMsgCd＝88に対応 by 吉村
'************************************************************************
Dim xMessage
Dim xMessageOverCol1
Dim xMessageOverCol2
Dim xIdx
Dim xWeekday

    If Cstr(vMsgCd) = "88" Then
        'パラメータチェックエラーは特別にscriptで処理する（alert後画面遷移）
%>
<script>
<!--
window.onload = function () {
    asOnErrorParameterError(MSG_ERR022, MSG_ERR023);
};
-->
</script>
<%
        Exit Sub
    End If


	Select Case Cstr(vMsgCd)

		Case "1"
		'「勤怠基本マスタに必要なデータが存在しませんでした」
			xMessage = Replace(MSG_INF006,"{0}","勤怠基本マスタ")

		Case "2"
		'「企業マスタに必要なデータが存在しませんでした」
			xMessage = Replace(MSG_INF006,"{0}","企業マスタ")
						
		Case "3"
		'「店舗マスタに必要なデータが存在しませんでした」
			xMessage = Replace(MSG_INF006, "{0}", "店舗マスタ")
			
		Case "4"
		'「部署マスタに必要なデータが存在しませんでした」
			xMessage = Replace(MSG_INF006, "{0}", "部署マスタ")
			
		Case "5"
		'「社員マスタに必要なデータが存在しませんでした」
			xMessage = Replace(MSG_INF006, "{0}", "社員マスタ")
			
		Case "6"
		'「勤怠基本勤務区分設定に必要なデータが存在しませんでした」
			xMessage = Replace(MSG_INF006, "{0}", "勤怠基本勤務区分設定")
		
		Case "10"  
		'「検索データはありませんでした。」
			xMessage = MSG_INF007
			
		Case "11"  
		'「更新が終了しました。」
			xMessage = MSG_INF003
            xMessageOverCol1 = "以下の従業員は自店交通費が上限値を超えた為、入力値とは異なる交通費で更新されています。"
            xMessageOverCol2 = "更新値が想定結果と異なる場合は、修正対象の従業員を指定し、再度検索実行処理を行い修正してください。"

		Case "12" 
		'「応援入力の一時保存が終了しました。」
			xMessage = Replace(MSG_INF018, "{0}", "応援入力の一時保存")
			
		Case "13" 
		'「更新データがありません。」
			xMessage = MSG_ERR039
			
		Case "20" 
		'「勤怠締済のデータは更新できません。」
			xMessage = "勤怠締済のデータは更新できません。"
			
		Case "21" 
		'「勤怠データが存在しません。」
			xMessage = "勤怠データが存在しません。"
			
		Case "22"
		'「応援データが重複しています。」
			xMessage = "応援データが重複しています。"
			
		Case "23"
		'「勤怠確認済みの為、更新できません。」
			xMessage = "勤怠確認済みの為、更新できません。"
			
		Case "24"
		'「打刻反映不可の為、更新できません。」
			xMessage = "打刻反映不可の為、更新できません。"
        Case "98"
        '「内部的なエラーが発生しているため<br>データベースサーバーに接続できません。<br>大変申し訳ありませんが、しばらく時間をあけて頂くか<br>ヘルプデスク（0120-453-016）までご連絡ください。」
            xMessage = MSG_ERR057
		Case "99"
		'「現在アクセスが集中しているか、処理に時間がかかっている可能性があります。<br>大変申し訳ありませんが、 しばらく時間をあけてから再度実行してください。<br>※検索条件がある場合は項目を絞り込んでから再度実行してください。」
			xMessage = MSG_ERR001
	    Case Else
	        xMessage = vMsgCd
	
	End Select
%>

<table border="0" cellspacing="0" cellpadding="0" align="center" height="200px" width="100%">
	<tr valign="center">
		<td nowrap align="center" class="forMessage" colspan="5"><%=xMessage%></td>
	</tr>
    <%If Cstr(vMsgCd) = "11" Then%>
        <%If apJitenOverDataCnt > 0 Then%>
	    <tr valign="center">
		    <td nowrap align="center" class="forMessage" colspan="5">
            <%=xMessageOverCol1%><br>
            <%=xMessageOverCol2%><br><br>
		    </td>
	    </tr>
            <%For xIdx = 0 To apJitenOverDataCnt - 1%>
	    <tr valign="left" height="20px">
		    <td nowrap align="left" class="forMessage" width="15%" style="padding:0px 10px; margin:0px;">
                <%=cfFormatDateNengappi(apstrMsgData(0, xIdx))%>(<%=WeekdayName(WeekDay(apstrMsgData(0, xIdx)), True)%>)
		    </td>
		    <td nowrap align="left" class="forMessage" width="15%" style="padding:0px 10px; margin:0px;">
                従業員コード：<%=apstrMsgData(2, xIdx)%>
		    </td>
		    <td nowrap align="left" class="forMessage" width="20%" style="padding:0px 10px; margin:0px;">
                氏名：<%=apstrMsgData(1, xIdx)%>
		    </td>
		    <td nowrap align="left" class="forMessage" width="25%" style="padding:0px 10px; margin:0px;">
                自店交通費：《入力値》<%=cfFormatCommaNumber(apstrMsgData(3, xIdx), 0)%>円
		    </td>
		    <td nowrap align="left" class="forMessage" width="25%" style="padding:0px 10px; margin:0px;">
                《更新値》<%=cfFormatCommaNumber(apstrMsgData(4, xIdx), 0)%>円
		    </td>
	    </tr>
            <%Next%>
        <%End If%>
    <%End If%>
</table>

<%If apintSubDispFlg <> 1 Then 'ｻﾌﾞ画面からの遷移時%>
<script Language="JavaScript">
<!--
$(function(){	
	//処理ﾌｪｰｽﾞ=0でｴﾗｰがある場合は、ｺﾏﾝﾄﾞ制御
	if (<%=apintPhase%>=="0" && <%=vMsgCd%><="7"){
		$("#imgSearchLayer").hide();
	}else{
		asDisplayCommand(1,0,1);
	}
})
//-->
</script>
<%End If
      apintSubDispFlg = ""

End Sub
%>

<%
Sub asSub_MessageHtml(ByVal vTitle,ByVal vMsgCd, ByVal vCnt)
'************************************************************************
'*  関数名　　　  : asSub_MessageHtml()
'*  機能概要　　  : ﾒｯｾｰｼﾞ画面のHTML作成
'*	引数		  : vTitle：ﾚｲﾔ画面ﾀｲﾄﾙ vMsgCd：情報CD vCnt:応援入力の登録数
'*  備考　　　　  : ﾚｲﾔ画面共通
'*  更新履歴　　　: Rev 12.1.6 新規作成 by 西野
'************************************************************************
	apintSubDispFlg = 1
%>
<form name="frmPopup">
	<div id="div_convert_sub_title" class="common_search_div_title">
		<div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
		<div style="float: left;"><%=vTitle%></div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="PopupCloser img_right img_button" onclick="cfClosePopup();" />
		<div style="clear:both;"></div>
	</div>
	<input type="hidden" id="hidOuenCnt" name="hidOuenCnt" value="<%=vCnt%>"/>

	<%	Call asMessageHtml(vMsgCd) %>

</form>

<%
End Sub
%>

<%
Sub asKakuniMessageHtml(vMsgCd)
'************************************************************************
'*  関数名　　    : Sub asKakuniMessageHtml() 
'*  機能概要　　　: 店舗確認用ﾒｯｾｰｼﾞ画面を表示
'*  引数　　　    : vMsgCd :情報CD
'*  備考　　　　　: メイン画面のメッセージ表示と分岐
'*  更新履歴　　　: Rev 15.10.7 新規作成 by 高木
'*	              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xMessage

	Select Case Cstr(vMsgCd)
	Case "10"  
	'「検索データはありませんでした。」
		xMessage = MSG_INF007
	Case "11"  
	'「更新が終了しました。」
		xMessage = MSG_INF003
    Case "98"
    '「内部的なエラーが発生しているため<br>データベースサーバーに接続できません。<br>大変申し訳ありませんが、しばらく時間をあけて頂くか<br>ヘルプデスク（0120-453-016）までご連絡ください。」
        xMessage = MSG_ERR057
    Case Else
	'「現在アクセスが集中しているか、処理に時間がかかっている可能性があります。<br>大変申し訳ありませんが、 しばらく時間をあけてから再度実行してください。<br>※検索条件がある場合は項目を絞り込んでから再度実行してください。」
		xMessage = MSG_ERR001
	End Select
%>

<table border="0" cellspacing="0" cellpadding="0" align="center" height="200px" width="100%">
	<tr valign="center">
		<td nowrap align="center" class="forMessage"><%=xMessage%></td>
	</tr>
</table>

<%
End Sub
%>

<%
Sub asSub_Kakuni_MessageHtml(ByVal vTitle,ByVal vMsgCd)
'************************************************************************
'*  関数名　　　  : asSub_Kakuni_MessageHtml()
'*  機能概要　　  : 店舗確認用ﾒｯｾｰｼﾞ画面のHTML作成
'*	引数		  : vTitle：ﾚｲﾔ画面ﾀｲﾄﾙ vMsgCd：情報CD
'*  備考　　　　　: メイン画面のメッセージ表示と分岐
'*  更新履歴　　　: Rev 15.10.7 新規作成 by 高木
'************************************************************************
%>
<form name="frmPopup">
	<div id="div1" class="common_search_div_title">
		<div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
		<div style="float: left;"><%=vTitle%></div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="PopupCloser img_right img_button" onclick="cfClosePopup();" />
		<div style="clear:both;"></div>
	</div>

	<%	Call asKakuniMessageHtml(vMsgCd) %>

</form>

<%
End Sub
%>
<!-- download_View.asp -->
<%
Response.Charset = "Shift_JIS"

Sub asCreateDownloadHtml()
'************************************************************************
'*  ファイル名  : Sub asCreateDownloadHtml
'*  版数        : 001
'*  機能概要    : ダウンロードの処理画面作成
'*  備考        :
'*  更新履歴    : Rev 11.11.4  新規作成 by 高木
'*              : Rev 15.6.18  定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'*              : Rev 17.6.6   No.17_003 会計連携ダウンロードの項目追加 by 力久
'*              : Rev 19.9.18  No.18_015 軽減税率対応(s-57) パターン名拡張 by 岩武
'*              : Rev 22.5.26 V2A9-300 ファームバンキング対応（s-1133） by 川上
'*              : Rev 24.4.19  V2A9-981 会計連携ダウンロード 承認済み請求データの抽出（s-1287） by 鶴丸
'************************************************************************
Dim xRowspan
	

	xRowspan = CInt(apintKeihiKbnDispFlg) + CInt(apintFcOwnerDispFlg) + CInt(apintShiiresakiDispFlg) + CInt(apintTenpoDispFlg) + 7
%>

<form name="frmDownLoad" id="idfrmDownLoad" action="default.asp" target="_self" method="POST">

<div style="width:650px; margin-left:10px; ">
	<div id="idSaveJoken">
	<%If apintPatternFlg = 1 Then %>
		<img src="<%= G_CON_IMG_BTN_SAVE_DOWNLOAD_CONDITION%>" name="imgSaveJoken" alt="上書保存" class="img_button right" style="margin:5px;" onclick="asjSaveJoken();"/>
	<%End If %>
	</div>
	<div id="idStatusMessage" style="width:100%;margin-top:10px;">
	</div>
	
	<table class="tbl_radius tbl_border" style="width:100%">
		<tr>
			<td class="cell_header" style="width:22%" rowspan="<%= xRowspan %>" nowrap>
				ダウンロード条件
			</td>
			<td class="cell_field"><div class="left" style="width:140px;">ダウンロードパターン</div>：　<%= afGetDispInfo_DlPattern()%></td>
		</tr>
		<tr><td class="cell_field"><div class="left" style="width:140px;">ダウンロードファイル名</div>：　<%= afGetDispInfo_DlFileName()%></td></tr>
		<tr><td class="cell_field"><div class="left" style="width:100px;">圧縮形式</div>：　<%= afGetDispInfo_ArchiveType()%></td></tr>
		<tr>
			<td class="cell_field" style="width:*">
				<div class="left" style="width:100px;">対象期間</div>：　<%= afGetDispInfo_TargetKikan()%>
			</td>
		</tr>

<% 		If apintKeihiKbnDispFlg = "1" Then %>
		<tr>
		<td class="cell_field" style="width:*">
			<div class="left" style="width:100px;">経費区分</div>：　<%= afGetDispInfo_KeihiKbn() %>
		</td>
		</tr>
<%		End If %>


<%	If apintShiiresakiDispFlg = "1" Then
		If apintDLPatternKbn = 13 Then
%>		<tr>
			<td class="cell_field">
				<div class="left" style="width:100px;">仕入先</div>：　全ての仕入先
			</td>
		</tr>
<%		Else
%>		<tr>
			<td class="cell_field">
				<div class="left" style="width:100px;">仕入先</div>：　<%= afGetDispInfo_Shiire()%>
			</td>
		</tr>
<%		End If
	End If
	If Request("hidFcOwnerFlg") = "1" Then
		If Request("hidSelFCFlg") = "0" Then
			If apintDLPatternKbn = 11 Then%>
		<tr>
			<td class="cell_field">
				<div class="left" style="width:100px;">FC企業</div>：　全ての企業
			</td>
		</tr>
<%			Else%>
		<tr>
			<td class="cell_field">
				<div class="left" style="width:100px;">FC企業</div>：　<%= afGetDispInfo_FCKigyo()%>
			</td>
		</tr>						
<%			End If
		End If
	End If

If apintTenpoDispFlg = "1" Then
	If apSelTenpoList = 0 Then
%>
		<tr>
			<td class="cell_field">
				<div class="left" style="width:100px;">店舗</div>：　全ての店舗
			</td>
		</tr>
<%	Else
%>				
		<tr>
			<td class="cell_field">
				<div class="left" style="width:100px;">店舗</div>：　<%= afGetDispInfo_Tenpo()%>
			</td>
		</tr>
<%	End If
End If
%>

    <%If apintShiiresakiDispFlg = "1" Then %>
        <tr>
			<td class="cell_field">
				<div class="left" style="width:100px;">事業者区分</div>：　<%= afGetDispInfo_ZigyosyaKbn() %>
			</td>
		</tr>

        <tr>
			<td class="cell_field">
				<div class="left" style="width:100px;">事業者登録番号</div>：　<%= afGetDispInfo_ZigyosyaTorokuNb()%>
			</td>
		</tr>
    
    <%End If %>

    <%If apintSeikyuTyusyutsuDispFlg = "1" AND apModuleUserKigyo_Setting >= 1 AND apModuleUserKigyo_Setting >= 1 Then %>
        <tr>
			<td class="cell_field">
				<div class="left" style="width:200px;">請求書システム承認済データ抽出</div>：　<%= afGetDispInfo_SeikyusyoTyusyutsu() %>
			</td>
		</tr>
    <%End If %>

	</table>
	
	<%'戻るボタン%>
	<div id="idReturn">
		<img src="<%= G_CON_IMG_BTN_SUB_RETURN%>" alt="戻る" class="img_button" onclick="asjBackToSelect();" style="margin-top:5px; float:right;" />
	</div>
</div>

	<%'hidden項目%>
	<input type="hidden" name="hidDispMode"   value="0">
	<input type="hidden" name="hidShoriMode"  value="0">
	<input type="hidden" name="hidReturnFlg"  value="0">
	
	<%'hidden項目（画面項目）%>
	<input type="hidden" name="hidSearchJyoken"		value="<%= Request("rdoSearchJyoken")%>">
	<input type="hidden" name="hidTargetKikan"		value="<%= Request("rdoTargetKikan")%>">
	<input type="hidden" name="hidselStartY"		value="<%= Request("selStartY")%>">
	<input type="hidden" name="hidselStartM"		value="<%= Request("selStartM")%>">
	<input type="hidden" name="hidselStartD"		value="<%= Request("selStartD")%>">
	<input type="hidden" name="hidselEndY"			value="<%= Request("selEndY")%>">
	<input type="hidden" name="hidselEndM"			value="<%= Request("selEndM")%>">
	<input type="hidden" name="hidselEndD"			value="<%= Request("selEndD")%>">
	<input type="hidden" name="hidselShiireList"	value="<%= Request("selShiireList")%>">
	<input type="hidden" name="hidselFCList"		value="<%= Request("selFCList")%>">
	<input type="hidden" name="hidselTenpoList"		value="<%= Request("selTenpoList")%>">
	<input type="hidden" name="hidShiireReverse"	value="<%= Request("chkSelectShiiresaki_Reverse")%>">
	<input type="hidden" name="hidFCOwnerReverse"	value="<%= Request("chkSelectFCOwner_Reverse")%>">
	<input type="hidden" name="hidTenpoReverse"		value="<%= Request("chkSelectTenpo_Reverse")%>">
	<input type="hidden" name="hidselDLPattern"		value="<%= Request("selDLPattern")%>">
	<input type="hidden" name="hidtxtDlFileName"	value="<%= Request("txtDlFileName")%>">
	<input type="hidden" name="hidrdoArchiveType"	value="<%= Request("rdoArchiveType")%>">
	<input type="hidden" name="hidrdoKeihiKbn"		value="<%= Request("rdoKeihiKbn") %>" >
    <input type="hidden" name="hidzigyosyaKbnMisettei" value="<%= Request("chkZigyosyaKbnMisettei") %>" />
    <input type="hidden" name="hidzigyosyaKbnKazei"    value="<%= Request("chkZigyosyaKbnKazei") %>" />
    <input type="hidden" name="hidzigyosyaKbnMenzei"   value="<%= Request("chkZigyosyaKbnMenzei") %>" />
    <input type="hidden" name="hidzigyosyaTorokuNbAri"value="<%= Request("chkZigyosyaTorokuNbAri") %>" />
    <input type="hidden" name="hidzigyosyaTorokuNbNashi"value="<%= Request("chkZigyosyaTorokuNbNashi") %>" />
    <input type="hidden" name="hidseikyuTyusyutsu"value="<%= Request("chkSeikyusyoTyusyutsu") %>" />
	<input type="hidden" id="hidKeihiKbnFlg" name="hidKeihiKbnFlg" value="<%= apintKeihiKbnDispFlg%>"/>
	<input type="hidden" id="hidShiiresakiFlg" name="hidShiiresakiFlg" value="<%= apintShiiresakiDispFlg%>"/>
	<input type="hidden" id="hidFcOwnerFlg" name="hidFcOwnerFlg" value="<%= apintFcOwnerDispFlg%>"/>
	<input type="hidden" id="hidTenpoFlg" name="hidTenpoFlg" value="<%= apintTenpoDispFlg%>"/>
    <input type="hidden" id="hidSeikyusyoTyusyutsuFlg" name="hidSeikyusyoTyusyutsuFlg" value="<%= apintSeikyuTyusyutsuDispFlg%>"/>
    <input type="hidden" id="hidModuleUserKigyoFlg" name="hidModuleUserKigyoFlg" value="<%= apintModuleUserKigyoDispFlg%>"/>

</form>

<form name="frmFileDownload" target="_self" method="POST" action="../tsf230/download_fileDL.asp">
    <input type="hidden" id="hidSessionId"     name="hidSessionId"    value="<%= Session.SessionID%>">
    <input type="hidden" id="hidWorkDateTime"  name="hidWorkDateTime" value="<%= agstrDownload_CreateDate%>">
    <input type="hidden" id="hidServerName"  name="hidServerName" value="<%= agstrDownload_ServerName%>">
    <input type="hidden" id="hidShoriMode"     name="hidShoriMode"    value="1">
    <input type="hidden" id="hidPatternCd"     name="hidPatternCd"    value="<%= Right(Request("selDLPattern"),4) %>">
</form>

<script type="text/javascript">
<!--
	$("#idReturn").hide();
	$("#idSaveJoken").hide();
	agIntervalExec = setInterval("cfCheckDownloadProcess()", 5000);
	cfCheckDownloadProcess();

-->
</script>

<%
End Sub
%>

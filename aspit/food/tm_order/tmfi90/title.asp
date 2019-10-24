<!--
'************************************************************************
'*  ファイル名  : title.asp
'*  機能概要    : 画面タイトル部のHTML
'*  備考        : 
'*  更新履歴    : Rev 13.8.6 新規作成 by 原田
'************************************************************************
-->
<%
Response.Charset = "Shift_JIS"

'表示タイトル設定
Dim apstrTitle_Title
	apstrTitle_Title = "振替目的マスタ"

If apblnConst_DebugMode And InStrRev(Session("DB_CONNECTSTRING_MSSQL"), "aspitdbdev2008") > 0 Then
	apstrTitle_Title = apstrTitle_Title & "<span class=""forMessage"" style=""font-size:12px;"">デバッグモード</span>"
End If
%>

<div class="divTitleBox1 divTitleBox1Red">
	<div class="divTitleBox2 divTitleBox2Red">
		<div class="divTitleBox3" style="width:200px"><% = apstrTitle_Title %></div>
	</div>
</div>

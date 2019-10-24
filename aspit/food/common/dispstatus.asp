<%
'************************************************************************
'*  モジュール名	: dispStatus.asp
'*  版数			: 003
'*  機能概要		: ﾌﾟﾛｸﾞﾗﾑｽﾃｰﾀｽ表示用
'*  備考			:
'*  更新履歴		: 2003/11/21 初版登録 by yamamura
'*					: 2004/06/04 apcntStatusを設定すればその数分だけループできるように簡略化 by yamamura
'*					: 2011/02/03 iPhone/iPad対応 by 鈴木
'*					: Rev 11.9.8 Android対応 by 神田
'************************************************************************
Dim apcntStatus
%>
<!-- Rev 11.9.8 dispStatus -->
<%
Sub csSetPGSTATUS_H()
'************************************************************************
'*  関数名　　: Sub csSetPGSTATUS()
'*  版数　　　: 001
'*  機能概要　: ｽﾃｰﾀｽ表示のﾍｯﾀﾞｰ
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　: 
'*  更新履歴　: 2003/11/19 Ver 001 初版登録  by 山村
'************************************************************************
	Select Case Session("LogonDevice")
		Case G_CON_IPAD, G_CON_IPHONE, G_CON_ANDROID_TABLET, G_CON_ANDROID_PHONE
		Case Else
			Response.Write "<span id='idStatus' style='font-size:13pt;FONT-FAMILY:ＭＳ ゴシック'>"
			Response.Write "<font color='red'><b>処理中です。しばらくお待ちください。</b></font><br>"
			Response.Write "　0%　　　25%　　　 50% 　　　75%　　　100%<br>Ｓ"
			Response.Flush
	End Select
	
end Sub
%>

<%
Sub csSetPGSTATUS_Bar(pCnt)
'************************************************************************
'*  関数名　　: Sub csSetPGSTATUS_Bar()
'*  版数　　　: 001
'*  機能概要　: ｽﾃｰﾀｽ表示のｽﾃｰﾀｽﾊﾞｰ
'*  引数　　　: pCnt:表示件数
'*  戻り値　　: 
'*  備考　　　: "■"の表示
'*  更新履歴　: 2003/11/19 Ver 001 初版登録  by 山村
'************************************************************************
	Dim xLoopCnt
	
	Select Case Session("LogonDevice")
		Case G_CON_IPAD, G_CON_IPHONE, G_CON_ANDROID_TABLET, G_CON_ANDROID_PHONE
		Case Else
			if apcntStatus<>"" then
				for xLoopCnt=0 to pCnt-1
					if apcntStatus>0 then	
						Response.Write "■"
						Response.Flush
						apcntStatus=cint(apcntStatus)-1
					end if
				next
			else
				for xLoopCnt=0 to pCnt-1
					Response.Write "■"
					Response.Flush
				next
			end if
	End Select
	
end Sub
%>

<%
Sub csSetPGSTATUS_F()
'************************************************************************
'*  関数名　　: Sub csSetPGSTATUS()
'*  版数　　　: 001
'*  機能概要　: ｽﾃｰﾀｽ表示のﾌｯﾀﾞｰ
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　: 
'*  更新履歴　: 2003/11/19 Ver 001 初版登録  by 山村
'************************************************************************
	Dim xIdx
	
	Select Case Session("LogonDevice")
		Case G_CON_IPAD, G_CON_IPHONE, G_CON_ANDROID_TABLET, G_CON_ANDROID_PHONE
		Case Else
			if apcntStatus<>"" then
				for xIdx=apcntStatus to 0 step -1
					call csSetPGSTATUS_Bar(1)
				next
			end if
			Response.Write "Ｅ</span>"
			Response.Flush
	End Select
	
end Sub
%>

<%
Sub csSetPGSTATUS_Dummy()
'************************************************************************
'*  関数名　　: Sub csSetPGSTATUS_Dummy()
'*  版数　　　: 001
'*  機能概要　: ｽﾃｰﾀｽ表示のﾀﾞﾐｰ(タグのみ）
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　: 
'*  更新履歴　: 2003/11/19 Ver 001 初版登録  by 山村
'************************************************************************
	Select Case Session("LogonDevice")
		Case G_CON_IPAD, G_CON_IPHONE, G_CON_ANDROID_TABLET, G_CON_ANDROID_PHONE
		Case Else
			Response.Write "<span id='idStatus'></span>"
			Response.Flush
	End Select
	
end Sub
%>



<% sub csClsPGSTATUS()
'************************************************************************
'*  関数名　　: Sub csClsPGSTATUS()
'*  版数　　　: 001
'*  機能概要　: ｽﾃｰﾀｽ表示のｸﾘｱ
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　: 
'*  更新履歴　: 2003/11/19 Ver 001 初版登録  by 山村
'************************************************************************
	Select Case Session("LogonDevice")
		Case G_CON_IPAD, G_CON_IPHONE, G_CON_ANDROID_TABLET, G_CON_ANDROID_PHONE
		Case Else
%>
<script language="javascript">
<!--
	idStatus.innerText=''
-->
</script>
<%
	End Select
	
end sub 
%>

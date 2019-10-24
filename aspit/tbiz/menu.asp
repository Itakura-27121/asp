<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../food/common/include.asp"-->
<!--#INCLUDE FILE="../food/common/putlog.asp"-->
<!--#INCLUDE FILE="common/const.asp"-->
<%
'************************************************************************
'*  ファイル名　  : menu.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ﾒﾆｭｰ画面を表示
'*  備考　　　　　:
'*  更新履歴	  : 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'*  更新履歴      : 2009/05/11 Rev 9.5.11 ｾﾐﾅｰ案内機能追加  by 大庭
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache"> 
<meta http-equiv="Cache-Control" content="no-cache"> 
<meta http-equiv="Expires" content="0"> 
<link rel="StyleSheet" type="text/css" href="../TBiz/common/ss_tbiz.css">
<script Language="JavaScript">
<!--
history.forward();
-->
</script>
</head>
<%
	Dim apstrKaisyaURL
	Dim apstrPrivacyURL
	Dim apstrNagareURL
	Dim apstrIchiranURL
	Dim apstrDaiURL1
	Dim apstrDaiURL2
	Dim apstrDaiURL3
	Dim apstrDaiURL4
	Dim apstrDaiURL5
	Dim apintSeminarFlg
	Dim apstrSysDate
	
	call Main

sub Main()

	'データベース接続
	Session("DB_CONNECTSTRING_MSSQL") = DB_CONNECTSTRING_MSSQL
	call cfConnectDatabase

	'M_品質管理,M_品質管理大分類よりデータ取得
	if asGetKihonData() = false then
		exit sub
	end if

	'HTML作成
	call asEditHtml
	
	'データベース接続解除
	call cfCloseDatabase		

end sub
%>
<%
function asGetKihonData()
'************************************************************************
'*  関数名　　: asGetKihonData() 
'*  機能概要　: M_品質管理よりデータ取得
'*  引数　　　: なし
'*  戻り値　　: true 成功； false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'*  更新履歴  : 2009/05/11 Rev 9.5.11 ｾﾐﾅｰ案内機能追加  by 大庭
'************************************************************************
Dim xSql
Dim xTemp() 
Dim xCnt
Dim xIdx

	asGetKihonData = false

	'ｺﾒﾝﾄ取得
	xSql = "select 会社情報URL,ﾌﾟﾗｲﾊﾞｼｰﾎﾟﾘｼｰURL,申し込みの流れURL,サービス一覧表URL,ｾﾐﾅｰ案内表示件数 "
	xSql = xSql & " from M_品質管理"
	xSql = xSql & " where REC_KEY=1"
	Select Case cfMkArraySearchData(xSql,xCnt,xTemp,false)
	case SQL_NG
		call asEditErrorHtml("システムエラー<br>（管理者にお問い<br>合わせください）")
		call csOutputLogTxt(err.number, "asGetKihonData(menu.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz")	
		exit function
	case SQL_DATA_NONE
		call asEditErrorHtml("品質管理マスタが<br>登録されていません<br>（管理者にお問い<br>合わせください）")
		exit function
	case SQL_SUCCESS
		apstrKaisyaURL = xTemp(0,0)
		apstrPrivacyURL = xTemp(1,0)
		apstrNagareURL = xTemp(2,0)
		apstrIchiranURL = xTemp(3,0)
		if trim(xTemp(4,0))="0" or trim(xTemp(4,0))="" then
			apintSeminarFlg = 0
		else
			apintSeminarFlg = 1
		end if
	end select

	'大分類取得
	xSql = "select 大分類CD,指定URL "
	xSql = xSql & " from M_品質管理大分類"
	xSql = xSql & " where 削除ﾌﾗｸﾞ=0"
	Select Case cfMkArraySearchData(xSql,xCnt,xTemp,false)
	case SQL_NG
		call asEditErrorHtml("システムエラー<br>（管理者にお問い<br>合わせください）")
		call csOutputLogTxt(err.number, "asGetKihonData(menu.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz")	
		exit function
	case SQL_DATA_NONE
		call asEditErrorHtml("品質管理大分類マスタが<br>登録されていません<br>（管理者にお問い<br>合わせください）")
		exit function
	case SQL_SUCCESS
		
		for xIdx = 0 to ubound(xTemp,2)
			select case trim(xTemp(0,xIdx))
			case "1"			
				apstrDaiURL1 = trim(xTemp(1,xIdx))
			case "2"			
				apstrDaiURL2 = trim(xTemp(1,xIdx))				
			case "3"			
				apstrDaiURL3 = trim(xTemp(1,xIdx))
			case "4"			
				apstrDaiURL4 = trim(xTemp(1,xIdx))	
			case "5"			
				apstrDaiURL5 = trim(xTemp(1,xIdx))				
			end select
		next
	end select	

	'表示ｾﾐﾅｰ有無ﾁｪｯｸ
	if apintSeminarFlg = 1 then
	
		apstrSysDate = cfSetDateTime()
	
		xSql = "select 管理CD from BZ_品質管理ｾﾐﾅｰ案内"
		xSql = xSql & " where 表示開始日<='" & left(apstrSysDate,10) & "'"
		xSql = xSql & "   and (表示終了日 >= '" & left(apstrSysDate,10) & "' or isnull(表示終了日,'')='') "
		xSql = xSql & "   and 表示ﾌﾗｸﾞ=1"
				
		Select Case cfMkArraySearchData(xSql,xCnt,xTemp,false)
		case SQL_NG
			call asEditErrorHtml("システムエラー（管理者にお問い合わせください）")
			call csOutputLogTxt(err.number, "asGetKihonData(menu.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz")	
			exit function
		case SQL_DATA_NONE
			'表示データなし
			apintSeminarFlg = 0
		case SQL_SUCCESS
		end select	
	
	end if

	asGetKihonData = true

end function
%>
<%
sub asEditHtml()
'************************************************************************
'*  関数名　　: asEditHtml() 
'*  機能概要　: 画面表示
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'*  更新履歴  : 2009/05/11 Rev 9.5.11 ｾﾐﾅｰ案内機能追加  by 大庭
'************************************************************************
%>
<body onload="frmBottom.submit()" onunload="asjCloseWindow()">
<table align="center" width="100%">
<!--お申し込みの流れ-->
	<tr align="right">
		<td>
			<a onMouseOver="asjMouseEvent(imgNagare,'menuNagareOn')" 
			   onMouseOut="asjMouseEvent(imgNagare,'menuNagareOff')" style="cursor: pointer"			
			   onclick="javascript:w=window.open('<%=apstrNagareURL%>','','status=1,toolbar=1,scrollbars=1,width=850,location=1,menubar=1,directories=1,resizable=1');w.focus();">
				<img id="imgNagare" src="image/menuNagareOff.gif" WIDTH="159" HEIGHT="39" alt="お申し込みの流れ">
			</a>
		</td>
	</tr>
<!--サービス一覧表-->
	<tr align="right">
		<td>
			<a onMouseOver="asjMouseEvent(imgIchiran,'menuIchiranOn')" 
			   onMouseOut="asjMouseEvent(imgIchiran,'menuIchiranOff')" style="cursor: pointer"			
			   onclick="javascript:w=window.open('<%=apstrIchiranURL%>','','status=1,toolbar=1,scrollbars=1,width=850,location=1,menubar=1,directories=1,resizable=1');w.focus();">
				<img id="imgIchiran" src="image/menuIchiranOff.gif" WIDTH="159" HEIGHT="39" alt="サービス一覧表">
			</a>
		</td>
	</tr>
<!--検査サービス-->
	<tr align="right">
		<td>
			<a onMouseOver="asjMouseEvent(imgKensa,'menuKensaOn')" 
			   onMouseOut="asjMouseEvent(imgKensa,'menuKensaOff')" style="cursor: pointer"			
			   onclick="frmService.action='service/main.asp#kensa';frmService.submit()">
				<img id="imgKensa" src="image/menuKensaOff.gif" WIDTH="159" HEIGHT="39" alt="検査サービスお申し込み">
			</a>
		</td>
	</tr>		
	<tr align="right">
		<td>
			<a onMouseOver="asjMouseEvent(imgDaibunrui1,'menuDaiBunrui1On')" 
			   onMouseOut="asjMouseEvent(imgDaibunrui1,'menuDaiBunrui1Off')" style="cursor: pointer"	
			<% if trim(apstrDaiURL1) <> "" then%>
				onclick="javascript:w=window.open('<%=apstrDaiURL1%>','','status=1,toolbar=1,scrollbars=1,width=850,location=1,menubar=1,directories=1,resizable=1');w.focus();"
			<% end if%>
			>
				<img id="imgDaibunrui1" src="image/menuDaiBunrui1Off.gif" WIDTH="140" HEIGHT="23" alt="検査サービスとは？">
			</a>
		</td>
	</tr>

<!--監査サービス-->
	<tr align="right">
		<td>
			<a onMouseOver="asjMouseEvent(imgKansa,'menuKansaOn')" 
			   onMouseOut="asjMouseEvent(imgKansa,'menuKansaOff')" style="cursor: pointer"			
			   onclick="frmService.action='service/main.asp#kansa';frmService.submit()">
				<img id="imgKansa" src="image/menuKansaOff.gif" WIDTH="159" HEIGHT="39" alt="監査サービスお申し込み">
			</a>
		</td>
	</tr>
	<tr align="right">
		<td>
			<a onMouseOver="asjMouseEvent(imgDaibunrui2,'menuDaiBunrui2On')" 
			   onMouseOut="asjMouseEvent(imgDaibunrui2,'menuDaiBunrui2Off')" style="cursor: pointer"
			<% if trim(apstrDaiURL2) <> "" then%>
				onclick="javascript:w=window.open('<%=apstrDaiURL2%>','','status=1,toolbar=1,scrollbars=1,width=850,location=1,menubar=1,directories=1,resizable=1');w.focus();"
			<% end if%>
			>				
				<img id="imgDaibunrui2" src="image/menuDaiBunrui2Off.gif" WIDTH="140" HEIGHT="23" alt="監査サービスとは？">
			</a>
		</td>
	</tr>

<!--その他サービス-->
	<tr align="right">
		<td>
			<a onMouseOver="asjMouseEvent(imgSonota,'menuSonotaOn')" 
			   onMouseOut="asjMouseEvent(imgSonota,'menuSonotaOff')" style="cursor: pointer"	
			   onclick="frmService.action='service/main.asp#sonota';frmService.submit()">
				<img id="imgSonota" src="image/menuSonotaOff.gif" WIDTH="159" HEIGHT="39" alt="その他サービスお問い合わせ">
			</a>
		</td>
	</tr>
	<tr align="right">
		<td>
			<a onMouseOver="asjMouseEvent(imgNagare,'menuNagareOn')" 
			   onMouseOut="asjMouseEvent(imgNagare,'menuNagareOff')" style="cursor: pointer"			
			   onclick="javascript:w=window.open('image/食の安心情報サービス広告.pdf','','status=1,toolbar=1,scrollbars=1,width=850,location=1,menubar=1,directories=1,resizable=1');w.focus();">
				<img id="imgNagare" src="image/anshin.gif" WIDTH="159" HEIGHT="52" alt="食の安心サービス">
			</a>
		</td>
	</tr>
<% if apintSeminarFlg = 1 then%>
<!--セミナー-->
	<tr align="right">
		<td>
			<a onMouseOver="asjMouseEvent(imgSeminar,'menuSeminarOn')" 
			   onMouseOut="asjMouseEvent(imgSeminar,'menuSeminarOff')" style="cursor: pointer"
			   onclick="javascript:w=window.open('service/seminar.asp','','status=1,toolbar=0,scrollbars=1,width=850,location=0,menubar=0,directories=0,resizable=1');w.focus();">
				<img id="imgSeminar" src="image/menuSeminarOff.gif" WIDTH="159" HEIGHT="39" alt="セミナーのお知らせ">
			</a>
		</td>
	</tr>
<% end if%>	
<!--会社概要-->	
	<tr align="right">
		<td>
			<a onMouseOver="asjMouseEvent(imgKaisyaGaiyo,'menuKaisyaGaiyoOn')" 
			   onMouseOut="asjMouseEvent(imgKaisyaGaiyo,'menuKaisyaGaiyoOff')" style="cursor: pointer"
			   onclick="javascript:w=window.open('<%=apstrKaisyaURL%>','','status=1,toolbar=1,scrollbars=1,width=850,location=1,menubar=1,directories=1,resizable=1');w.focus();">
				<img id="imgKaisyaGaiyo" src="image/menukaisyagaiyooff.gif" WIDTH="159" HEIGHT="39" alt="会社概要">
			</a>
		</td>
	</tr>
<!--FAQ-->	
	<tr align="right">
		<td>
			<a onMouseOver="asjMouseEvent(imgFAQ,'menuFAQOn')" 
			   onMouseOut="asjMouseEvent(imgFAQ,'menuFAQOff')" style="cursor: pointer"
			   onclick="javascript:w=window.open('FAQ/FAQ.asp','','status=1,toolbar=0,scrollbars=1,width=850,location=0,menubar=0,directories=0,resizable=1');w.focus();">
				<img id="imgFAQ" src="image/menufaqoff.gif" WIDTH="159" HEIGHT="39" alt="FAQ～よくあるお問い合わせ～">
			</a>
		</td>
	</tr>
<!--お問い合わせ-->	
	<tr align="right">
		<td>
			<a onMouseOver="asjMouseEvent(imgToiawase,'menuToiawaseOn')" 
			   onMouseOut="asjMouseEvent(imgToiawase,'menuToiawaseOff')" style="cursor: pointer"
			   onclick="afjInquiryPopUp();">
				<img id="imgToiawase" src="image/menutoiawaseoff.gif" WIDTH="159" HEIGHT="39" alt="お問い合わせ">
			</a>
		</td>
	</tr>
<%if trim(request("hidID"))=GCON_ID_ADMIN then%>
<!--管理者機能-->
	<tr align="right" height="20px">
		<td>
		</td>
	</tr>
	<tr align="right" height="20px">
		<td>
			<a onclick="frmService.action='maintenance/topics.asp';frmService.submit();" style="cursor: pointer"
			   onMouseOver="asjMouseEvent(imgMasterTopics,'menuMasterTopicsOn')" 
			   onMouseOut="asjMouseEvent(imgMasterTopics,'menuMasterTopicsOff')">
				<img id="imgMasterTopics" src="image/menuMasterTopicsOff.gif" WIDTH="159" HEIGHT="25">
			</a>
		</td>
	</tr>
	<tr align="right" height="20px">		
		<td>
			<a onclick="frmMaintenance.hidDaiBunruiCd.value=1;frmMaintenance.submit()" style="cursor: pointer"
			   onMouseOver="asjMouseEvent(imgMasterDaiBunrui1,'menuMasterDaiBunrui1On')" 
			   onMouseOut="asjMouseEvent(imgMasterDaiBunrui1,'menuMasterDaiBunrui1Off')">
				<img id="imgMasterDaiBunrui1" src="image/menuMasterDaiBunrui1Off.gif" WIDTH="159" HEIGHT="25">
			</a>
		</td>
	</tr>
	<tr align="right" height="20px">		
		<td>
			<a onclick="frmMaintenance.hidDaiBunruiCd.value=2;frmMaintenance.submit()" style="cursor: pointer"
			   onMouseOver="asjMouseEvent(imgMasterDaiBunrui2,'menuMasterDaiBunrui2On')" 
			   onMouseOut="asjMouseEvent(imgMasterDaiBunrui2,'menuMasterDaiBunrui2Off')">
				<img id="imgMasterDaiBunrui2" src="image/menuMasterDaiBunrui2Off.gif" WIDTH="159" HEIGHT="25">
			</a>
		</td>
	</tr>
	<tr align="right" height="20px">
		<td>
			<a onclick="frmMaintenance.hidDaiBunruiCd.value=3;frmMaintenance.submit()" style="cursor: pointer"
			   onMouseOver="asjMouseEvent(imgMasterDaiBunrui3,'menuMasterDaiBunrui3On')" 
			   onMouseOut="asjMouseEvent(imgMasterDaiBunrui3,'menuMasterDaiBunrui3Off')">
				<img id="imgMasterDaiBunrui3" src="image/menuMasterDaiBunrui3Off.gif" WIDTH="159" HEIGHT="25">
			</a>
		</td>
	</tr>
	<tr align="right" height="20px">
		<td>
			<a onclick="frmMaintenance.hidDaiBunruiCd.value=4;frmMaintenance.submit()" style="cursor: pointer"
			   onMouseOver="asjMouseEvent(imgMasterDaiBunrui4,'menuMasterDaiBunrui4On')" 
			   onMouseOut="asjMouseEvent(imgMasterDaiBunrui4,'menuMasterDaiBunrui4Off')">
				<img id="imgMasterDaiBunrui4" src="image/menuMasterDaiBunrui4Off.gif" WIDTH="159" HEIGHT="25">
			</a>
		</td>
	</tr>	
	<tr align="right" height="20px">
		<td>
			<a onclick="frmMaintenance.hidDaiBunruiCd.value=5;frmMaintenance.submit()" style="cursor: pointer"
			   onMouseOver="asjMouseEvent(imgMasterDaiBunrui5,'menuMasterDaiBunrui5On')" 
			   onMouseOut="asjMouseEvent(imgMasterDaiBunrui5,'menuMasterDaiBunrui5Off')">
				<img id="imgMasterDaiBunrui5" src="image/menuMasterDaiBunrui5Off.gif" WIDTH="159" HEIGHT="25">
			</a>
		</td>
	</tr>
	<tr align="right" height="20px">
		<td>
			<a onclick="frmService.action='maintenance/Seminar.asp';frmService.submit();" style="cursor: pointer"
			   onMouseOver="asjMouseEvent(imgMasterSeminar,'menuMasterSeminarOn')" 
			   onMouseOut="asjMouseEvent(imgMasterSeminar,'menuMasterSeminarOff')">
				<img id="imgMasterSeminar" src="image/menuMasterSeminarOff.gif" WIDTH="159" HEIGHT="25">
			</a>
		</td>	
	</tr>	
	<tr align="right" height="20px">
		<td>
			<a onclick="frmService.action='maintenance/FAQ.asp';frmService.submit();" style="cursor: pointer"
			   onMouseOver="asjMouseEvent(imgMasterFAQ,'menuMasterFAQOn')" 
			   onMouseOut="asjMouseEvent(imgMasterFAQ,'menuMasterFAQOff')">
				<img id="imgMasterFAQ" src="image/menuMasterFAQOff.gif" WIDTH="159" HEIGHT="25">
			</a>
		</td>	
	</tr>
	
<%end if%>
</table>
<%'サービスメンテナンス%>
<form action="maintenance/service.asp" method="POST" name="frmMaintenance" target="fraContent" onsubmit="return false">
	<input type="hidden" name="hidID" value="<%=trim(request("hidID"))%>">
	<input type="hidden" name="hidDaiBunruiCd">
</form>
<%'その他各メニュー%>
<form action="" method="POST" name="frmService" target="fraContent" onsubmit="return false">
</form>
<%'ボトム%>
<form action="bottom.asp" method="POST" name="frmBottom" target="fraBottom" onsubmit="return false">
	<input type="hidden" name="hidPrivacyURL" value="<%=trim(apstrPrivacyURL)%>">
</form>

<script Language="JavaScript">
<!--


var subWin
//ﾊﾟｽﾜｰﾄﾞﾎﾟｯﾌﾟｱｯﾌﾟ
function afjInquiryPopUp(){
	
	asjCloseWindow();	
	var option
	
	option = 'width=850,status=1,resizable=1';
	option = option + ',toolbar=0,scrollbars=1';
	option = option + ',location=0,menubar=0,directories=0';

	subWin = window.open('inquiry/inquiry.asp','subWin',option);
	subWin.focus();

}
//ｾﾐﾅｰﾎﾟｯﾌﾟｱｯﾌﾟ
function afjSeminarPopUp(){
	
	asjCloseWindow();	
	var option
	
	option = 'width=850,status=1,resizable=1';
	option = option + ',toolbar=0,scrollbars=1';
	option = option + ',location=0,menubar=0,directories=0';

	subWin = window.open('service/seminar.asp','subWin',option);
	subWin.focus();

}
//サブウィンドウクローズ
function asjCloseWindow(){
	if (subWin!=null) {
		if (!subWin.closed) {
			subWin.close();
		}
		subWin = null;
	}	
}

//コマンドボタン動作処理
function asjMouseEvent(vImg,vNm){
	vImg.src="image/" + vNm + ".gif"
}

//-->
</script>
</body>
</html>
<%
end sub
%>
<%
sub asEditErrorHtml(ByVal vMsg)
'************************************************************************
'*  関数名　　: asEditErrorHtml() 
'*  機能概要　: エラー画面表示
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
%>
<body>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<tr align="center"><td NOWRAP align="center">
<center>
<font color="red"><strong><%=vMsg%><br></strong></font>
</center>
</td></tr></table>
</body>
</html>
<%
end sub
%>
<!--html.asp-->
<%
'************************************************************************
'*  ファイル名　　: html.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 共通レイアウト
'*  備考　　　　　:
'*  更新履歴　　　: 2011/03/16 Ver 001 版数を001とする by 神田
'*  　　　　　　　: 2011/09/20 Rev 11.9.20 全部門登録対応 by y.ikematsu
'*  　　　　　　　: Rev 11.11.8 ﾏﾙﾁ端末対応 by 神田
'************************************************************************
%>

<%
Sub asKekkaHTML_common(apintErr)
'************************************************************************
'*  関数名　　: Sub asKekkaHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: apintErr HTML選択コード
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/15 Ver 001 版数を001とする  by 志藤
'*  更新履歴　: 2005/05/18 Ver 002 週間発注入力(メニュー計算)起動対応  by toho大森
'*  更新履歴　: 2011/03/16 Rev 11.3.16 iPhone/iPad対応 by 神田
'*			  : 2011/03/16 Rev 11.6.10 「ﾒﾆｭｰ食材計算」への引渡しデータ追加 by takaki
'*        　　: 2011/09/20 Rev 11.9.20 全部門登録対応 by y.ikematsu
'************************************************************************
Dim xUrl
Dim xHidden
	
	xUrl = ""
	'共通引数
	xHidden = ""
	xHidden = xHidden & "?hidHacchuDay="	 & agstrHacchuDay
	xHidden = xHidden & "&hidTenpoCd="		 & aglngTenpoCd
	xHidden = xHidden & "&hidBumonCd="		 & agstrBumonCd
	xHidden = xHidden & "&hidTenpoHonbuFlg=" & Request("hidTenpoHonbuFlg")
	xHidden = xHidden & "&hidZensyuRiyou="	 & agstrHacchuKubun
	xHidden = xHidden & "&hidSyokiHyoji="	 & agstrSyokiHyoji
	xHidden = xHidden & "&hidKamoku="		 & agstrKamokuCd
	xHidden = xHidden & "&hidFlgGhf010=1"

	Select Case CInt(apintErr)
		Case 1
			xUrl = "../ghf100/default.asp"
			xHidden = xHidden & "&hidHBunruiCd=" & agstrHBunruiCd
			xHidden = xHidden & "&hidMenuHyoji=" & agstrMenuHyoji
' --- add sta Rev 11.9.20 ---
			xHidden = xHidden & "&hidBumonInputKbn=" & Request("hidBumonInputKbn")
' --- add end Rev 11.9.20 ---
		Case 2
			xUrl = "../ghf030/default.asp"
			xHidden = xHidden & "&hidChangeYoubi=" & agintChangeYoubi
			xHidden = xHidden & "&hidBaseYoubi=" & agintBaseYoubi
		Case 3
			xUrl = "../ghf020/default_n.asp"
			xHidden = xHidden & "&hidHBunruiCd=" & agstrHBunruiCd
			xHidden = xHidden & "&hidMenuHyoji=" & agstrMenuHyoji
			xHidden = xHidden & "&hidIchiranTime=" & Request("hidIchiranTime")
		Case 4
			xUrl = "../ghf110/default.asp"
			xHidden = xHidden & "&hidTenpoNm=" & Request("hidTenpoNm")
			If left(agstrHBunruiCd,1)="G" Then
				agstrHBunruiCd="1" & right("000" & mid(agstrHbunruiCd,2),4)
			End If
			xHidden = xHidden & "&hidHBunruiCd=" & agstrHBunruiCd
			xHidden = xHidden & "&hidBaseYoubi=" & agintBaseYoubi
			xHidden = xHidden & "&hidChangeYoubi=" & agintChangeYoubi
			xHidden = xHidden & "&hidIchiranTime=" & Request("hidIchiranTime")
	End Select
	
	If Not cfEqDeviceType(G_CON_DEVICE_PC) Then
		'ﾀﾌﾞﾚｯﾄ/ｽﾏﾎ時はRedirectで遷移
		If xUrl <> "" Then
			Response.Redirect(xUrl & xHidden)
			Exit Sub
		End If
	End If
%>
<html>
<head>
<%
'使用ﾃﾞﾊﾞｲｽﾁｪｯｸ
If cfEqDeviceType(G_CON_DEVICE_PC) Then
	'PCﾛｸﾞｲﾝ時%>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
	<script Language="JavaScript">
	<!--
	history.forward();	//ブラウザの戻るボタンを無効化
	-->
	</script>
<%
Else
	'ﾀﾌﾞﾚｯﾄ/ｽﾏﾎﾛｸﾞｲﾝ時
	Call asHTMLHeader_Webkit(1)

End If%>
</head>
<%Select Case CInt(apintErr)%>
<%Case 1'発注状況一覧を開く%>
	<body onload="GotoHacchuJokyo();">
	<FORM action="../ghf100/default.asp"  target="_top" method=POST name=frmHacchu>
	<input type="hidden" name="hidHacchuDay"     value="<%= agstrHacchuDay %>">
	<input type="hidden" name="hidTenpoCd"       value="<%= aglngTenpoCd %>">
	<input type="hidden" name="hidBumonCd"       value="<%= agstrBumonCd %>">
	<input type="hidden" name="hidHBunruiCd"     value="<%= agstrHBunruiCd %>">
	<input type="hidden" name="hidTenpoHonbuFlg" value="<%= Request("hidTenpoHonbuFlg") %>">
	<input type="hidden" name="hidZensyuRiyou"   value="<%= agstrHacchuKubun %>">
	<input type="hidden" name="hidSyokiHyoji"    value="<%= agstrSyokiHyoji %>">
	<input type="hidden" name="hidMenuHyoji"     value="<%= agstrMenuHyoji %>">
	<input type="hidden" name="hidKamoku"        value="<%= agstrKamokuCd %>">
<% ' --- add sta Rev 11.9.20 --- %>
	<input type="hidden" name="hidBumonInputKbn" value="<%= Request("hidBumonInputKbn") %>">
<% ' --- add end Rev 11.9.20 --- %>
	<input type="hidden" name="hidFlgGhf010"     value="1">
	</FORM>
	</body>
	<script Language="JavaScript">
	<!--
	function GotoHacchuJokyo()
	{
		document.frmHacchu.submit();
	}
	-->
	</script>
	</html>
<%Case 2%>
	<body onload="GotoMenuHacchu();">
	<FORM action="../ghf030/default.asp"  target="_top" method=POST name=frmHacchu>
	<input type="hidden" name="hidTenpoCd"       value="<%= aglngTenpoCd %>">
	<input type="hidden" name="hidHacchuDay"     value="<%= agstrHacchuDay %>">
	<input type="hidden" name="hidBumonCd"       value="<%= agstrBumonCd %>">
	<input type="hidden" name="hidZensyuRiyou"   value="<%= agstrHacchuKubun %>">
	<input type="hidden" name="hidKamoku"        value="<%= agstrKamokuCd %>">
	<% 'パラメータ追加 → 週間発注入力(メニュー計算)に渡す為 %>
	<input type="hidden" name="hidTenpoHonbuFlg" value="<%= Request("hidTenpoHonbuFlg") %>">
	<input type="hidden" name="hidChangeYoubi"   value="<%= agintChangeYoubi %>">
	<input type="hidden" name="hidBaseYoubi"     value="<%= agintBaseYoubi %>">
	<input type="hidden" name="hidSyokiHyoji"    value="<%= agstrSyokiHyoji %>">
	<input type="hidden" name="hidFlgGhf010"     value="1">
	
	<%'--- 引渡し項目追加（週間発注入力に合わせる）%>
	<input type="hidden" name="hidTenpoNm"       value="<% = Request("hidTenpoNm") %>">
	<%
	If left(agstrHBunruiCd,1)="G" Then
		agstrHBunruiCd="1" & right("000" & mid(agstrHbunruiCd,2),4)
	End If
	%>
	<input type="hidden" name="hidHBunruiCd"     value="<% = agstrHBunruiCd %>">
	<input type="hidden" name="hidIchiranTime"   value="<%=request("hidIchiranTime")%>">

	</FORM>
	</body>
	<script Language="JavaScript">
	<!--
	function GotoMenuHacchu()
	{
		document.frmHacchu.submit();
	}
	-->
	</script>
	</html>
<%Case 3'食材別発注入力を開く%>
	<body onload="GotoSyokuzai();">
	<FORM action="../ghf020/default_n.asp"  target="_top" method=POST name=frmHacchu>
	<input type="hidden" name="hidHacchuDay"     value="<%= agstrHacchuDay %>">
	<input type="hidden" name="hidTenpoCd"       value="<%= aglngTenpoCd %>">
	<input type="hidden" name="hidBumonCd"       value="<%= agstrBumonCd %>">
	<input type="hidden" name="hidHBunruiCd"     value="<%= agstrHBunruiCd %>">
	<input type="hidden" name="hidTenpoHonbuFlg" value="<%= Request("hidTenpoHonbuFlg") %>">
	<input type="hidden" name="hidZensyuRiyou"   value="<%= agstrHacchuKubun %>">
	<input type="hidden" name="hidMenuHyoji"     value="<%= agstrMenuHyoji %>">
	<input type="hidden" name="hidIchiranTime"   value="<%= Request("hidIchiranTime")%>">
	<input type="hidden" name="hidSyokiHyoji"    value="<%= agstrSyokiHyoji %>">
	<input type="hidden" name="hidKamoku"        value="<%= agstrKamokuCd %>">
	<input type="hidden" name="hidFlgGhf010"     value="1">
	</FORM>
	</body>
	<script Language="JavaScript">
	<!--
	function GotoSyokuzai()
	{
		document.frmHacchu.submit();
	}
	-->
	</script>
	</html>
<%Case 4'週間発注入力を開く%>
	<body onload="GotoSyokuzai();">
	<FORM action="../ghf110/default.asp"  target="_top" method=POST name=frmHacchu>
	<input type="hidden" name="hidHacchuDay"     value="<% = agstrHacchuDay %>">
	<input type="hidden" name="hidTenpoCd"       value="<% = aglngTenpoCd %>">
	<input type="hidden" name="hidTenpoNm"       value="<% = Request("hidTenpoNm") %>">
	<input type="hidden" name="hidBumonCd"       value="<% = agstrBumonCd %>">
	<input type="hidden" name="hidSyokiHyoji"    value="<% = agstrSyokiHyoji %>">
	<%
	If left(agstrHBunruiCd,1)="G" Then
		agstrHBunruiCd="1" & right("000" & mid(agstrHbunruiCd,2),4)
	End If
	%>
	<input type="hidden" name="hidHBunruiCd"     value="<% = agstrHBunruiCd %>">
	<input type="hidden" name="hidTenpoHonbuFlg" value="<% = Request("hidTenpoHonbuFlg") %>">
	<input type="hidden" name="hidZensyuRiyou"   value="<% = agstrHacchuKubun %>">
	<input type="hidden" name="hidBaseYoubi"     value="<% = agintBaseYoubi %>">
	<input type="hidden" name="hidChangeYoubi"   value="<% = agintChangeYoubi %>">
	<input type="hidden" name="hidIchiranTime"   value="<%=request("hidIchiranTime")%>">
	<input type="hidden" name="hidKamoku"        value="<% = agstrKamokuCd %>">
	<input type="hidden" name="hidFlgGhf010"     value="1">
	</FORM>
	</body>
	<script Language="JavaScript">
	<!--
	function GotoSyokuzai()
	{
		document.frmHacchu.submit();
	}
	-->
	</script>
	</html>
	<%Case 0'表示データ無し%>
	<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<center>
	<font color="red"><strong>検索データはありませんでした<br></strong></font>
	</center>
	</td></tr></table>
	</body>
	</html>
<%End Select%>
<%
End Sub
%>


<%
Sub asHTMLHeader_Webkit(vJsFlg)
'************************************************************************
'*  関数名		: Sub asHTMLHeader_Webkit() 
'*  版数		: 001
'*  機能概要	: ヘッダHTML文作成(Webkitブラウザ用)
'*  引数		: vJsFlg:JavaScriptを読込かどうかのﾌﾗｸﾞ (0:読込む; 1:読込まない)
'*  備考		:
'*  更新履歴	: 2011/03/24 Ver 001 新規作成 by 鈴木
'************************************************************************
%>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta name="viewport" content="width=device-width, maximum-scale=1" />
<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no" />
<title>発注条件設定</title>
<%If vJsFlg <> 1 Then%>
<script src="../../common/javascript/jquery.js"></script>
<script src="../../common/javascript/tablet.js"></script>
<script src="../../common/javascript/ecl.js"></script>
<%	'common_t用CSS・JavaScript読込
	Call csIncludeCommonCssHtmlHeader()
	Call csIncludeCommonJavascriptHtmlHeader()%>
<%End If%>
<link rel="StyleSheet" type="text/css" href="<%= ORDER_STYLESHEET%>">
<script Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
//-->
</script>
<%
End Sub
%>


<%
Sub asErrorHTML_Webkit(xErrCd)
'************************************************************************
'*  関数名　　: Sub asErrorHTML_Webkit() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成(Webkit向け)
'*  引数　　　: xErrCd : エラーコード
'*  備考　　　:
'*  更新履歴　: 2011/03/16 Ver 001 版数を001とする  by 神田
'************************************************************************
	Dim xMsg
	xMsg = ""
	Select Case xErrCd
		Case "1"
			xMsg = "コントロールマスタの<br>設定がされていません"
		Case "96"
			xMsg = "データの取得に失敗しました"
		Case "98"
			xMsg = "マスタデータが削除されているので<br>処理できませんでした"
		Case "99"
			xMsg = "データベースエラー<br>(管理者に問い合わせてください)"
	End Select
%>
<html>
<head>
<%Call asHTMLHeader_Webkit(0)%>
</head>
<body onLoad="setTimeout(scrollTo(0,1),100);" onOrientationChange="setTimeout(scrollTo(0,1),100);">
<header class="global-header">
	<table height="100%">
	<tr>
		<td width="5px">
		</td>
<%	If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
		'**ﾀﾌﾞﾚｯﾄの場合**%>
		<td align="left">
			<div id="divCloseBtn" style="; width:70px; height:48px; position:relative; top:0px; left:0px;">
				<canvas id="cvsTopBtn" width="90px" height="48px"></canvas>
				<font class="arrowBtn" onclick="frmLogin.submit();">トップ</font>
				<script>
				<!--
				cfArrowBoxFill("cvsTopBtn", 90, 48, 16, 4, "left");
				cfArrowBoxStroke("cvsTopBtn", 90, 48, 16, 4, "left", "black");
				-->
				</script>
			</div>
		</td>
		<td align="left">
			<div id="divCloseBtn2" style=";width:95px; height:48px; position:relative; top:0px; left:0px;">
				<canvas id="cvsMenuBtn" width="95px" height="48px"></canvas>
				<font class="arrowBtn" onclick="frmMenu.submit();">メニュー</font>
				<script>
				<!--
				cfArrowBoxFill("cvsMenuBtn", 94, 48, 16, 4, "left");
				cfArrowBoxStroke("cvsMenuBtn", 94, 48, 16, 4, "left", "black");
				-->
				</script>
			</div>
		</td>
<%	End If
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		'**ｽﾏｰﾄﾌｫﾝの場合**%>
		<td align="left">
			<div id="divCloseBtn" style="; width:55px; height:36px; position:relative; top:0px; left:0px;">
				<canvas id="cvsTopBtn" width="80px" height="36px"></canvas>
				<font class="arrowBtn" onclick="frmLogin.submit();">トップ</font>
				<script>
				<!--
				cfArrowBoxFill("cvsTopBtn", 70, 36, 9, 4, "left");
				cfArrowBoxStroke("cvsTopBtn", 70, 36, 9, 4, "left", "black");
				-->
				</script>
			</div>
		</td>
		<td align="left">
			<div id="divCloseBtn2" style=";width:75px; height:36px; position:relative; top:0px; left:0px;">
				<canvas id="cvsMenuBtn" width="75px" height="36px"></canvas>
				<font class="arrowBtn" onclick="frmMenu.submit();">メニュー</font>
				<script>
				<!--
				cfArrowBoxFill("cvsMenuBtn", 75, 36, 9, 4, "left");
				cfArrowBoxStroke("cvsMenuBtn", 75, 36, 9, 4, "left", "black");
				-->
				</script>
			</div>
		</td>
<%	End If%>
	<tr>
	</table>

	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" name="frmMenu" target="_parent"></form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<% = Application("Food_To_Portal") %>" method="POST" name="frmLogin" target="_parent" onsubmit="return false;"></form>

</header>

<div id="ErrTable">
	<table width=100% height=100%>
	<tr>
		<td align="center" valign="center">
<%		If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
			'**ﾀﾌﾞﾚｯﾄの場合**%>
			<font class="fontErrorMessage" style="position:relative;top:-100px;"><%=xMsg%></font>
<%		End If
		If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
			'**ｽﾏｰﾄﾌｫﾝの場合**%>
			<font class="fontErrorMessage" style="position:relative;top:-30px;"><%=xMsg%></font>
<%		End If%>
		</td>
	</tr>
	</table>
</div>
</body>

<html>
<%
End Sub
%>


<%
Sub asHTMLSelectTenpo_Common(xName, xStyle)
'************************************************************************
'*  関数名		: Sub asHTMLSelectTenpo_Common() 
'*  版数		: 001
'*  機能概要	: 店舗選択HTML文作成(共通)
'*  引数		: xName  : Name属性値
'*				: xStyle : スタイルシート文字列
'*  備考		:
'*  更新履歴	: 2011/03/24 Ver 001 新規作成 by 鈴木
'************************************************************************
	Dim xIdx
%>
<%If CStr(agintTenpoHonbuFlg) = "1" Then%>
<select id="<%= xName%>" name="<%= xName%>" style="<%= xStyle%>" 
        onchange="csChgSecondListValue(frmKoushin.selBumon,this.selectedIndex,wkSyokiHyojiTbl[1][this.selectedIndex],false,false,valBumon,txtBumon,cntBumon);
                  csChgThirdListValue(frmKoushin.selBunrui,frmKoushin.selTenpo.selectedIndex,frmKoushin.selBumon.selectedIndex,wkSyokiHyojiTbl[2][this.selectedIndex],false,false,true,valHBunrui,txtHBunrui,cntHBunrui,1);
                  KiteiSentaku();"
        onfocus="csChgSecondListValue(frmKoushin.selBumon,this.selectedIndex,wkSyokiHyojiTbl[1][this.selectedIndex],false,false,valBumon,txtBumon,cntBumon);
                 csChgThirdListValue(frmKoushin.selBunrui,frmKoushin.selTenpo.selectedIndex,frmKoushin.selBumon.selectedIndex,wkSyokiHyojiTbl[2][this.selectedIndex],false,false,true,valHBunrui,txtHBunrui,cntHBunrui,1);
                 KiteiSentaku();">
	<%For xIdx = 0 To UBound(agstrTenpoTbl,2)%>
	<option value="<%= Right("0000" & agstrTenpoTbl(0,xIdx),4) & agstrTenpoTbl(8,xIdx)%>" <%If xIdx=0 Then Response.Write("selected") End If%>><%= agstrTenpoTbl(1,xIdx)%></option>
	<%Next%>
</select>
<%Else%>
<%= agstrTenpoTbl(1,0)%>
<input type="hidden" name="<%= xName%>" value="<%= agstrTenpoTbl(0,0)%>">
<%End If%>
<%
End Sub
%>

<%
Sub asHTMLSelectBummon_Common(xName, xStyle)
'************************************************************************
'*  関数名		: Sub asHTMLSelectBummon_Common() 
'*  版数		: 001
'*  機能概要	: 部門選択HTML文作成(共通)
'*  引数		: xName  : Name属性値
'*				: xStyle : スタイルシート文字列
'*  備考		:
'*  更新履歴	: 2011/03/24 Ver 001 新規作成 by 鈴木
'*        　　　: 2011/09/20 Rev 11.9.20 全部門登録対応 by y.ikematsu
'************************************************************************
Dim xIdx

If CStr(agintTenpoHonbuFlg) = "1" Then

	If cfEqDeviceType(G_CON_DEVICE_PC) Then
	'**PCﾛｸﾞｲﾝ時**%>
		<select name="<%= xName%>" style="<%= xStyle%>"
                onchange="csChgThirdListValue(frmKoushin.selBunrui,frmKoushin.selTenpo.selectedIndex,frmKoushin.selBumon.selectedIndex,null,false,false,true,valHBunrui,txtHBunrui,cntHBunrui,1);
				          asChgBumonSelect();">		        
		</select>
<%  Else
	'**ﾀﾌﾞﾚｯﾄ/ｽﾏﾎﾛｸﾞｲﾝ時**%>
		<select name="<%= xName%>" style="<%= xStyle%>"
		        onchange="csChgThirdListValue(frmKoushin.selBunrui,frmKoushin.selTenpo.selectedIndex,frmKoushin.selBumon.selectedIndex,null,false,false,true,valHBunrui,txtHBunrui,cntHBunrui,1);">		        
		</select>
<%  End If
Else
	If cfEqDeviceType(G_CON_DEVICE_PC) Then
	'**PCﾛｸﾞｲﾝ時**%>
		<select name="<%= xName%>" style="<%= xStyle%>"
				onchange="csChgSecondListValue(frmKoushin.selBunrui,frmKoushin.selBumon.selectedIndex,null,false,true,valHBunrui,txtHBunrui,cntHBunrui);
				          asChgBumonSelect();">
		<%	If CInt(agstrBumonCnt)>0 Then
				For xIdx=0 To agstrBumonCnt-1%>
					<option value="<%= agstrBumonTbl(1,xIdx)%>"><%= agstrBumonTbl(2,xIdx)%></option>
		<%		Next
			End If%>
		</select>
<%  Else
	'**ﾀﾌﾞﾚｯﾄ/ｽﾏﾎﾛｸﾞｲﾝ時**%>
		<select name="<%= xName%>" style="<%= xStyle%>"
				onchange="csChgSecondListValue(frmKoushin.selBunrui,frmKoushin.selBumon.selectedIndex,null,false,true,valHBunrui,txtHBunrui,cntHBunrui);">
		<%	If CInt(agstrBumonCnt)>0 Then
				For xIdx=0 To agstrBumonCnt-1%>
					<option value="<%= agstrBumonTbl(1,xIdx)%>"><%= agstrBumonTbl(2,xIdx)%></option>
		<%		Next
			End If%>
		</select>
<%  End If
End If%>

<%
End Sub
%>

<%
Sub asHTMLSelectKirikaeYobi_Common(xName, xStyle)
'************************************************************************
'*  関数名		: Sub asHTMLSelectKitenYobi_Common() 
'*  版数		: 001
'*  機能概要	: 切替曜日選択HTML文作成(共通)
'*  引数		: xName  : Name属性値
'*				: xStyle : スタイルシート文字列
'*  備考		:
'*  更新履歴	: 2011/03/24 Ver 001 新規作成 by 鈴木
'************************************************************************
	Dim xIdx
%>
<select name="<%= xName%>" style="<%= xStyle%>">
	<%For xIdx=1 To 7%>
	<option value="<%=xIdx%>"><%=WeekDayName(xIdx, True)%></option>
	<%Next%>
</select>
<%
End Sub
%>


<%
Sub asHTMLSelectKitenYobi_Common(xName, xStyle)
'************************************************************************
'*  関数名		: Sub asHTMLSelectKitenYobi_Common() 
'*  版数		: 001
'*  機能概要	: 基点曜日選択HTML文作成(共通)
'*  引数		: xName  : Name属性値
'*				: xStyle : スタイルシート文字列
'*  備考		:
'*  更新履歴	: 2011/03/24 Ver 001 新規作成 by 鈴木
'************************************************************************
	Dim xIdx
%>
<select name="<%= xName%>" style="<%= xStyle%>">
	<%For xIdx=1 To 7%>
	<option value="<%=xIdx%>"><%=WeekDayName(xIdx,true)%></option>
	<%Next%>
	<option value="10">当日</option>
	<option value="11">前日</option>
	<option value="12">前々日</option>
	<option value="13">翌日</option>
</select>
<%
End Sub
%>
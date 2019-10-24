<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<!--#INCLUDE FILE="../../common/ajax/search_tenpo_kijunbi/kensaku_iphone.asp"-->
<!--#INCLUDE FILE="common/vbscript.asp"-->
<!--#INCLUDE FILE="common/html.asp"-->
<!--#INCLUDE FILE="common/javascript.asp"-->
<%
'************************************************************************
'*  ファイル名　  : meisai_iphone.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2010/03/16 Ver 001 版数を001とする by 神田
'*  　　　　　　　: 2011/09/20 Rev 11.9.20 全部門登録対応 by y.ikematsu
'*  　　　　　　　: Rev 11.11.8 ﾏﾙﾁ端末対応 by 神田
'************************************************************************
%>

<%
	'DB接続
	If cfConnectDatabase = False Then
		Call asErrorHTML_Webkit(99)
		Response.End()
	End If
	
	'メイン処理
	Call asMain_iPhone
	
	'DB接続解除
	Call cfCloseDatabase
%>

<%
Sub asMain_iPhone()

	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	aglngUserCd = Session("LogonID")	'ユーザID
	agintError  = 0						'エラーコード(初期化)
	agstrPhase  = Request("hidPhase")	'フェイズ
	
	Select Case agstrPhase
		Case "1","2","3","4"	'入力
			'H_発注方法管理F更新
			If afDataKoushin_Common = False Then
				If agintError <> 0 Then
					'エラー画面へ
					Call asErrorHTML_Webkit(agintError)
				End If
				Exit Sub
			End If
			
			'発注状況一覧orﾒﾆｭｰ別発注入力or食材別発注入力を開く
			Call asKekkaHTML_common(agstrPhase)
			
		Case Else	'初回時
			aglngKigyoCd = Session("wk_ComCD")	'企業CD
			aglngTenpoCd = Session("wk_BrcCD")	'店舗CD
	
			'表示データ取得
			If afGetData_Common() = False Then
				If agintError <> 0 Then
					'エラー画面へ
					Call asErrorHTML_Webkit(agintError)
				End If
				Exit Sub
			End If

			' メニューボタン表示状態を取得
			If afGetPhaseCheck_Common = False Then
				If agintError <> 0 Then
					Call asErrorHTML_Webkit(agintError)
				End If
				Exit Sub
			End If

			'HTML出力
			Call asMakeHTML_iPhone
			
	End Select

End Sub
%>

<%
Sub asMakeHTML_iPhone()
'************************************************************************
'*  関数名　　: Sub asMakeHTML_iPhone() 
'*  版数　　　: 001z
'*  機能概要　: 表示配列のHTML文作成(iPhone用)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/03/16 Ver 001 版数を001とする  by 神田
'*        　　: 2011/09/20 Rev 11.9.20 全部門登録対応 by y.ikematsu
'************************************************************************
	Dim xIdx
	Dim xStrJava
	Dim xTextType		'ﾃｷｽﾄﾀｲﾌﾟ(iPad:number / Android:text)
	
	'ﾃｷｽﾄﾀｲﾌﾟ
	If cfEqDeviceType(G_CON_DEVICE_IOS) Then
		xTextType = "number"
	Else
		xTextType = "text"
	End If
	
	'Onload時実行Javascriptをセット
	xStrJava = ""
	xStrJava = xStrJava & "KiteiSentaku();"
	If CStr(agintTenpoHonbuFlg) <> "1" Then
		xStrJava = xStrJava & "csChgSecondListValue(frmKoushin.selBunrui,frmKoushin.selBumon.selectedIndex,'" & agstrTenpoTbl(4,0) & "',false,true,valHBunrui,txtHBunrui,cntHBunrui);"
	Else
		xStrJava = xStrJava & "csChgSecondListValue(frmKoushin.selBumon,frmKoushin.selTenpo.selectedIndex," & agstrTenpoTbl(3,0) & ",false,false,valBumon,txtBumon,cntBumon);"
        xStrJava = xStrJava & "csChgThirdListValue(frmKoushin.selBunrui,frmKoushin.selTenpo.selectedIndex,frmKoushin.selBumon.selectedIndex,'" & agstrTenpoTbl(4,0) & "',false,false,true,valHBunrui,txtHBunrui,cntHBunrui,1);"
	End If
%>
<html>
<head>
<%Call asHTMLHeader_Webkit(0)%>
<%'共通Javascript読込み%>
<%Call asJavascriptCommand_Common()%>
<%Call asJavascriptMeisai_Webkit()%>
</head>
<%Call asCreateSelectJavascript_Common()%>

<%If Cstr(agintTenpoHonbuFlg) <> "1" Then%>
<body OnLoad="csGetDayname();setTimeout(scrollTo(0,1),100);<%=xStrJava%>" onOrientationChange="setTimeout(scrollTo(0,1),100);">
<%Else
%>
<body OnLoad="csGetDayname();setTimeout(scrollTo(0,1),100);<%=xStrJava%>" onOrientationChange="setTimeout(scrollTo(0,1),100);">
<%End If%>

<div id="divMain">

<%'ﾄｯﾌﾟ画面に戻る%>
<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false">
</form>

<%'ﾒﾆｭｰ画面に戻る%>
<form action="../../menu/default.asp?hidMenuType=<%=Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
</form>

<%'*****初期表示(スライドしないページ)*****************************%>
<div id="divInitPage" class="slide activepage">

    <header class="global-header">
        <table height="100%" valign="middle">
        <tr>
            <td>
                <div id="divCloseBtn" style="width:58px; height:36px; position:relative; top:0px; left:0px;">
                    <canvas id="cvsTopBtn" width="80px" height="36px"></canvas>
                    <font class="arrowBtn" onclick="if(afAskEnd()){frmTop.submit();}">トップ</font>
                    <script>
                    <!--
                    cfArrowBoxFill("cvsTopBtn", 70, 36, 9, 4, "left");
                    cfArrowBoxStroke("cvsTopBtn", 70, 36, 9, 4, "left", "black");
                    -->
                    </script>
                </div>
            </td>
            <td>
                <div id="divBtnReturnMenu" style="width:75px; height:36px; position:relative; top:0px; left:0px;">
                    <canvas id="cvsMenuBtn" width="75px" height="36px"></canvas>
                    <font class="arrowBtn" onclick="if(afAskEnd()){frmMenu.submit();}">メニュー</font>
                    <script>
                    <!--
                    cfArrowBoxFill("cvsMenuBtn", 74, 36, 9, 4, "left");
                    cfArrowBoxStroke("cvsMenuBtn", 74, 36, 9, 4, "left", "black");
                    -->
                    </script>
                </div>
            </td>
        <tr>
        </table>
    </header>
	
	<div class="global-main">
		
		<!--データ更新フォーム-->
		<form action="meisai_iphone.asp" method="post" name="frmKoushin" target="_self" onsubmit="if (frmKoushin.hidPhase.value == ''){return false;}">

		<%If Request("pPop")<>"" Then%>
			<table width="100%" border="0" cellspacing="0" cellpadding="0">
			<tr>
				<td align="center">
					<font color="red">部門を指定して入力してください</font>
				</td>
			</tr>
			</table>
		<%End If%>
		    <table class="tbl_radius tbl_shadow tbl_border" width="100%" cellpadding="0" cellspacing="0">
			<%'店舗名%>
		    <tr>
				<%If Cstr(agintTenpoHonbuFlg) = "1" Then%>
		        <td class="cell_header_searchable" width="90px" onclick="cfSlidePage('divInitPage', 'divSearchPage_Tenpo2', 'left');">
		            店舗名<img src="../images/tablet/megane.png">
		        </td>
		        <%Else%>
		        <td class="cell_header" width="90px">
		            店舗名
		        </td>
		        <%End If%>
		        <td class="cell_field" width="*">
					<%Call asHTMLSelectTenpo_Common("selTenpo", "width:100%;")%>
					<%If CStr(agintTenpoHonbuFlg) = "1" Then%>
					<input type="text" onfocus="this.blur();" style="position:absolute; top:-50px;" / id=text1 name=text1>
					<%End If%>
		        </td>
		    </tr>
		    <%'部門名%>
		    <tr>
		        <td class="cell_header">
		            部門名
		        </td>
		        <td class="cell_field">
					<%Call asHTMLSelectBummon_Common("selBumon", "width:100%;")%>
					<input type="text" onfocus="this.blur();" style="position:absolute; top:-50px;" />
		        </td>
		    </tr>
		    <%'発注分類%>
		    <tr>
		        <td class="cell_header" width="70px">
		            発注分類
		        </td>
		        <td class="cell_field" width="*">
					<select name="selBunrui" style="width:100%;"></select>
		        </td>
		    </tr>
			<%'科目指定%>
		    <tr>
		        <td class="cell_header">
		            科目指定
		        </td>
		        <td class="cell_field">
		            <select name="selKamoku" style="width:100%;">
						<option value="0" selected>指定なし</option>
						<%Call csMakeList(apstrKamokuTbl,0,1,null,false,apKamokuCnt)%>
					</select>
		        </td>
		    </tr>
		    <%'発注想定日%>
		    <tr>
		        <td class="cell_header">
		            発注想定日
		        </td>
		        <td class="cell_field">
					<select id="idSelYear" name="selYear" style="width:75px;" onchange="csGetDayname();">
						<%For xIdx=CCur(left(format(agstrHacchuDay,"yyyy/mm/dd"),4)) To CCur(left(format(agstrHacchuDay,"yyyy/mm/dd"),4)) + 1%>
						<option value="<%= xIdx%>" <%If CStr(xIdx)=Left(agstrHacchuDay,4) Then Response.Write("selected") End If%>><%= xIdx%></option>
						<%Next%>
					</select>年
					<select id="idSelMonth" name="selMonth" style="width:60px;" onchange="csGetDayname();">
						<%For xIdx=1 to 12%>
						<option value="<%= Right("0" & xIdx,2)%>" <%If CInt(xIdx)=CInt(mid(agstrHacchuDay,6,2)) Then Response.Write("selected") End If%>><%= xIdx%></option>
						<%Next%>
					</select>月
					<select id="idSelDay" name="selDay" style="width:60px;" onchange="csGetDayname();">
						<%For xIdx=1 to 31%>
						<option value="<%= Right("0" & xIdx,2)%>" <%If CInt(xIdx)=CInt(right(agstrHacchuDay,2)) Then Response.Write("selected") End If%>><%= xIdx%></option>
						<%Next%>
					</select>日
					<font id="WeekName"></font>&nbsp;&nbsp;
					<img src="<%=G_CON_IMG_CALENDER%>" class="point imgCalender" 
					 onclick="csSetCalender('idSelYear','idSelMonth','idSelDay','発注想定日',null,csGetDayname,'<%=CCur(left(format(agstrHacchuDay,"yyyy/mm/dd"),4))%>','<%=(CCur(left(format(agstrHacchuDay,"yyyy/mm/dd"),4)) + 1)%>',0,0);">
		        </td>
		    </tr>
		    <%'切替曜日%>
		    <tr>
		        <td class="cell_header">
		            切替曜日
		        </td>
		        <td class="cell_field">
		            <%Call asHTMLSelectKirikaeYobi_Common("selChangeYoubi", "width:100%;")%>
		        </td>
		    </tr>
		    <%'基点曜日%>
		    <tr>
		        <td class="cell_header">
		            基点曜日
		        </td>
		        <td class="cell_field">
					<%Call asHTMLSelectKitenYobi_Common("selBaseYoubi", "width:100%;")%>
		        </td>
		    </tr>
		    <%'内容セーブ%>
		    <tr>
		        <td class="cell_header">
		            内容セーブ
		        </td>
		        <td class="cell_field">
		            <table>
		            <tr>
		                <td>
		                    <input type="checkbox" name="chkSave">
		                </td>
		                <td>
		                    <font style="font-size:10pt;">通常発注方法として登録</font>
		                </td>
		            </tr>
		            </table>
		        </td>
		    </tr>
		    </table>
        
		    <%
			'******* 持っていくデータ ************************************************************************
			'フェイズ,企業CD,店舗CD,部門CD,発注分類CD発注日,発注区分,内容ｾｰﾌﾞ,本部or店舗  発注想定日(年,月,日)
			'*************************************************************************************************
			%>
			<input type="hidden" name="hidPhase">
			<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
			<input type="hidden" name="hidTenpoHonbuFlg" value="<% = agintTenpoHonbuFlg %>">
			<input type="hidden" name="selTempDummy">
			<input type="hidden" name="hidTenpoNm">
			<input type="hidden" name="hidSyokiHyoji">
			<input type="hidden" name="hidMenuHyoji">
			<input type="hidden" name="hidIchiranTime" value="<%=cfSetDatetime()%>">
<%		' --- add sta Rev 11.9.20 --- %>
			<input type="hidden" name="hidBumonInputKbn" value="0">
<%		' --- add end Rev 11.9.20 --- %>
		</form>
    </div>

		

    <footer class="global-footer">
        <table class="tbl_radius tbl_shadow tbl_border" width="100%" cellpadding="0" cellspacing="0">
	<%' M_未使用PGﾒﾆｭｰに現在ﾕｰｻﾞが登録されているならば非表示 (ただし「表示ﾌﾗｸﾞ=1」ならば表示)
	  If agPhaseCheckArray(0) <> 1 or cint(agPhaseCheckArray2(0)) = 1 Then %>
        <tr class="cell_movelist" onclick="if(afChkBumon()){if(csChkDate()){frmKoushin.hidPhase.value=1;frmKoushin.submit();}}">
            <td>
                <table width="100%">
                <tr>
                    <td width="20px"></td>
                    <td width="*" align="center">仕入先別発注入力</td>
                    <td width="20px"><img src="../images/tablet/mark_next.gif" width="20px" /></td>
                </tr>
                </table>
            </td>
        </tr>
	<%End If%>
	<%' M_未使用PGﾒﾆｭｰに現在ﾕｰｻﾞが登録されているならば非表示 (ただし「表示ﾌﾗｸﾞ=1」ならば表示)
	  If agPhaseCheckArray(1) <> 1 or cint(agPhaseCheckArray2(1)) = 1 Then %>
        <tr class="cell_movelist" onclick="if(afChkBumon()){if(csChkDate()){frmKoushin.hidPhase.value=3;frmKoushin.submit();}}">
            <td>
                <table width="100%">
                <tr>
                    <td width="20px"></td>
                    <td width="*" align="center">食材別発注入力</td>
                    <td width="20px"><img src="../images/tablet/mark_next.gif" width="20px" /></td>
                </tr>
                </table>
            </td>
        </tr>
	<%End If %>

	<%' M_未使用PGﾒﾆｭｰに現在ﾕｰｻﾞが登録されているならば非表示 (ただし「表示ﾌﾗｸﾞ=1」ならば表示)
	  If agPhaseCheckArray(2) <> 1 or cint(agPhaseCheckArray2(2)) = 1 Then %>
		<%If cstr(agintTenpoHonbuFlg) = "1" then%>
        <tr class="cell_movelist" onclick="if(afChkBumon()){if(csChkDate()){frmKoushin.hidPhase.value=4;frmKoushin.hidTenpoNm.value=frmKoushin.selTenpo[frmKoushin.selTenpo.selectedIndex].text;frmKoushin.submit();}}">
            <td>
                <table width="100%">
                <tr>
                    <td width="20px"></td>
                    <td width="*" align="center">週間発注入力</td>
                    <td width="20px"><img src="../images/tablet/mark_next.gif" width="20px" /></td>
                </tr>
                </table>
            </td>
        </tr>
		<%Else%>
        <tr class="cell_movelist" onclick="if(afChkBumon()){if(csChkDate()){frmKoushin.hidPhase.value=4;frmKoushin.hidTenpoNm.value='<% = agstrTenpoTbl(1,0) %>';frmKoushin.submit();}}">
            <td>
                <table width="100%">
                <tr>
                    <td width="20px"></td>
                    <td width="*" align="center">週間発注入力</td>
                    <td width="20px"><img src="../images/tablet/mark_next.gif" width="20px" /></td>
                </tr>
                </table>
            </td>
        </tr>
		<%End If%>
	<%End If%>
        </table>
    </footer>

</div>

<%
'***** 店舗検索画面 *****
If Cstr(agintTenpoHonbuFlg) = "1" Then
	Call cfSearhTenpo_KensakuHtml(Clng(aglngKigyoCd), "selTenpo", "divInitPage", apstrKitenbi)
End If
%>

</div>

<%
'***** common_t用背景div *****
Call csCommonDivHtml_NoFrame()
%>

</body>

</html>

<%
End Sub
%>

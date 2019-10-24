<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<!--#INCLUDE FILE="common/html.asp"-->
<!--#INCLUDE FILE="common/javascript.asp"-->
<!--#INCLUDE FILE="common/vbscript_kensaku.asp"-->
<%
'************************************************************************
'*  ファイル名	: kensaku_iphone.asp
'*  機能概要	: 検索画面を表示(iphone向け)
'*  備考		:
'*  更新履歴	: 2011/03/31 Rev 11.3.31 新規作成 by 鈴木
'*				: Rev 11.11.9 ﾏﾙﾁ端末対応 by 神田
'*              : Rev 12.2.23 二重押下防止処理追加 by 田坂
'************************************************************************

	' 現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	If Session("Wk_ComType") = "3" Then
		Call csCheckUseFunction("GHF010")
	Else
		Call csCheckUseFunction("GHF110")
	End If

	'DB接続
	If Not cfConnectDatabase Then
		Call csOutputLogTxt(err.number, "DB接続エラー:" & err.Description, "Error", "ghf110")
		Response.Redirect("error.asp?errorCd=99")
	End If
	
	'メイン処理
	Call asMain	
	
	'DB接続解除
	Call cfCloseDatabase
%>

<%
Sub asMain
	
	'ｾｯｼｮﾝﾁｪｯｸ
	If Not cfSessionChk Then Exit Sub
	
	'検索画面データ取得
	If Not afGetKensakuData Then
		Call cfCloseDatabase
		Response.Redirect("error.asp?errorCd=" & agintError)
	End If
	
	'HTML作成
	Call asMakeHTML
	
End Sub
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/26 Ver 001 版数を001とする  by 志藤
'*  　　　　　: 2005/07/12 Ver 002 科目対応  by toho大森
'*            : 2008/04/25 Rev 8.4.25 [食材名]での絞込機能追加対応　by 大庭 
'*            : Rev 12.2.23 二重押下防止処理追加 by 田坂
'************************************************************************
	Dim xIdx
	Dim xYear
	Dim xMonth
	Dim xDay
	Dim xOnLoad

	'年月日ｾｯﾄ
	xYear  = Year(agstrBaseDay)
	xMonth = Month(agstrBaseDay)
    xDay   = Day(agstrBaseDay)
	
	'BodyのOnLoad時処理を設定
    xOnLoad = ""
    xOnLoad = xOnLoad & "asSetKensu();"
    xOnLoad = xOnLoad & "afInnerHTML(0);"
    xOnLoad = xOnLoad & "afGetYoubi();"
    xOnLoad = xOnLoad & "csChgSecondListValue(frmKensaku.selHBunrui,frmKensaku.selShiiresaki.selectedIndex,xKiteiTbl[frmKensaku.selShiiresaki.selectedIndex],false,false,valHBunrui,txtHBunrui,cntHBunrui);"
    xOnLoad = xOnLoad & "setTimeout(scrollTo(0,1),100);"
	If agZenSearchShiiresakiCd <> "" Then
		xOnLoad = xOnLoad & "$('#selShiiresaki').val('" & agZenSearchShiiresakiCd & "');"
		xOnLoad = xOnLoad & "$('#selShiiresaki').change();"
	End If
	If agZenSearchHBunruiCd <> "" Then
		xOnLoad = xOnLoad & "$('#selHBunrui').val('" & agZenSearchHBunruiCd & "');"
	End If
	
	'HTML出力
%>
<html>
<head>
<%
	'ヘッダHTML読込み
	Call asHTMLHeaderKensaku_Webkit()
	'クッキ操作スクリプト読込み
	Call csGetCookie
	Call csSetCookie
	'親子セレクトボックススクリプト読込み
	cgstrSecondValueNm	= "valHBunrui"							'発注分類ﾘｽﾄﾎﾞｯｸｽVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtHBunrui"							'発注分類ﾘｽﾄﾎﾞｯｸｽTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntHBunrui"							'発注分類ﾘｽﾄ仕入先毎ｶｳﾝﾄ JAVA格納配列名
	Call csMoveArray(agstrShiireDataTbl_Combo,cgintFirst)		'配列セット(仕入先)
	Call csMoveArray(agstrHBunruiTbl_Combo,cgintSecond)			'配列セット(発注分類)
	Call csMakeSecondArray(agstrComboFlg,agstrComboCnt,0,0,1,2)	'Java配列セット
	Call csChgSecondListValue
	'Javascript読込み(common/javascript.asp)
	Call asJavascriptKensaku_Webkit()
%>
</head>
<body OnLoad="<%= xOnLoad%>" onOrientationChange="setTimeout(scrollTo(0,1),100);">

<header class="global-header">
    <table width="100%" height="100%">
    <tr>
        <td align="left">
            <table>
            <tr>
                <td>
                    <div id="divArrowBtnTop" style="width:58px; height:36px; position:relative; top:0px; left:0px;">
                    <canvas id="canvasArrowBtnTop" width="80px" height="36px"></canvas>
                    <font class="arrowBtn" onclick="if(afAskEnd()){frmBackTop.submit();}">トップ</font>
                    <script>
                    <!--
                    cfArrowBoxFill("canvasArrowBtnTop", 70, 36, 9, 4, "left");
                    cfArrowBoxStroke("canvasArrowBtnTop", 70, 36, 9, 4, "left", "dimgray");
                    -->
                    </script>
                    </div>
                </td>
                <td>
                    <div id="divArrowBtnMenu" style="width:70px; height:36px; position:relative; top:0px; left:0px;">
                    <canvas id="canvasArrowBtnMenu" width="85px" height="36px"></canvas>
                    <font class="arrowBtn" onclick="if(afAskEnd()){frmBackMenu.submit();}">メニュー</font>
                    <script>
                    <!--
                    <%If Request("hidFlgGhf010") = "1" Then%>
                    cfArrowBoxFill("canvasArrowBtnMenu", 90, 36, 9, 4, "left");
                    cfArrowBoxStroke("canvasArrowBtnMenu", 90, 36, 9, 4, "left", "dimgray");
                    <%Else%>
                    cfArrowBoxFill("canvasArrowBtnMenu", 75, 36, 9, 4, "left");
                    cfArrowBoxStroke("canvasArrowBtnMenu", 75, 36, 9, 4, "left", "dimgray");
                    <%End If%>
                    -->
                    </script>
                    </div>
                </td>
                <%If Request("hidFlgGhf010") = "1" Then%>
                <td>
                    <div id="divArrowBtnBack" style="width:60px; height:36px; position:relative; top:0px; left:0px;">
                    <canvas id="canvasArrowBtnBack" width="60px" height="36px"></canvas>
                    <font class="arrowBtn" onclick="if(afAskEnd()){document.frmBackHacchuShitei.submit();}">戻　る</font>
                    <script>
                    <!--
                    cfArrowBoxFill("canvasArrowBtnBack", 60, 36, 9, 4, "left");
                    cfArrowBoxStroke("canvasArrowBtnBack", 60, 36, 9, 4, "left", "dimgray");
                    -->
                    </script>
                    </div>
                </td>
                <%End If%>
            </tr>
            </table>
        </td>
    </tr>
    </table>
</header>
<%
'戻るフォームの作成
Call asHTMLReturnForm_Webkit()
%>
<div class="global-main">
    <form action="meisai_iphone.asp" method="POST" name="frmKensaku" target="_self" onsubmit="return false">
        <table class="tbl_radius tbl_shadow tbl_border" width="100%">
        <tr class="cell_searchtitle">
            <td width="100%" colspan="2">
                検索条件
            </td>
        </tr>
        <tr>
            <td class="cell_header" style="height:35px;width:30%;">発注想定日</td>
            <td class="cell_field" style="height:35px;width:*;" id="idHattyuDay">&nbsp;</td>
        </tr>
		<tr>
            <td class="cell_header" style="height:35px;">店舗名</td>
            <td class="cell_field" style="height:35px;"><%= agstrTenpoNm%></td>
        </tr>
        <tr>
            <td class="cell_header" style="height:35px;">部門名</td>
            <td class="cell_field" style="height:35px;"><%= agstrBumonNm%></td>
        </tr>
        <tr>
            <td class="cell_header" style="height:35px;">科目指定</td>
            <td class="cell_field" style="height:35px;"><font color="red"><%= agstrKamokuNm %></font></td>
        </tr>
		<tr>
            <td class="cell_header">表示件数</td>
            <td class="cell_field">
                <select name="selKensu" style="width:80px;" onchange="asSetDispCnt(this.value);">
                    <option>5</option>
                    <option selected>10</option>
                    <option>15</option>
                    <option>20</option>
                    <option>25</option>
                    <option>50</option>
                    <option>100</option>
                </select>件
                <span style="white-space:nowrap;">
					<input type="radio" name="rdoInput" value="0" onclick="afChgPhase(this.value);" <%If agZenSearchDispJyoken = "0" Then Response.Write("checked") End If%>>週間入力
					<input type="radio" name="rdoInput" value="1" onclick="afChgPhase(this.value);" <%If agZenSearchDispJyoken = "1" Then Response.Write("checked") End If%>>確定入力
                </span>
            </td>
        </tr>
		<tr>
            <td class="cell_header">発注分類</td>
            <td class="cell_field">
                <select id="selHBunrui" name="selHBunrui" style="width:100%;">
                </select>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
				仕入先
				<input type="text" onfocus="this.blur();" style="width:10px;position:relative; left:-300px;"><%'←次へ、前へでの遷移の無効化%>
            </td>
            <td class="cell_field">
                <select id="selShiiresaki" name="selShiiresaki" style="width:100%;" onchange="csChgSecondListValue(frmKensaku.selHBunrui,this.selectedIndex,xKiteiTbl[this.selectedIndex],false,false,valHBunrui,txtHBunrui,cntHBunrui);">
					<option selected value="0">選択なし</option>
					<%For xIdx = 0 To UBound(agstrShiireDataTbl_Hyoji,2)%>
					<option value="<% = agstrShiireDataTbl_Hyoji(1,xIdx) %>"><% = agstrShiireDataTbl_Hyoji(0,xIdx) %></option>
					<%Next%>
				</select>
            </td>
        </tr>
        <tr>
            <td class="cell_header">食材大分類</td>
            <td class="cell_field">
                <select name="selDaibunrui" style="width:100%;">
					<%Call csMakeList(agstrDaibunruiTbl, 1, 0, agZenSearchFoodDBunruiCd, true,agintDaibunruiCnt) %>
				</select>
            </td>
        </tr>
		<tr>
            <td class="cell_header">食材名</td>
            <td class="cell_field">
                <table width="100%">
                <tr>
                    <td width="10px">※</td>
                    <td width="*"><input type="text" style="width:100%" name="txtSyokuzai" value="<%= agZenSearchFoodName%>"></td>
                    <td width="10px">※</td>
                </tr>
                </table>
            </td>
        </tr>
		<tr>
			<td class="cell_header">基点日</td>
            <td class="cell_field">
				<select size="1" id="Base_Year" name="selBase_Year" style="width:75px;" onchange="afGetYoubi();">
					<%For xIdx = Year(Now)-1 To Year(Now)+1%>
					<option value="<%=xIdx%>" <%If CInt(xIdx) = CInt(xYear) Then Response.Write("selected") End If%>><%=xIdx%></option>
					<%Next%>
				</select>年
				<select size="1" id="Base_Month" name="selBase_Month" style="width:60px;" onchange="afGetYoubi();">		
					<%For xIdx = 1 To 12%>
					<option value="<%=cfZeroFmt(xIdx,2)%>" <%If CInt(xIdx) = CInt(xMonth) Then Response.Write("selected") End If%>><%=xIdx%></option>
					<%Next%>
				</select>月		
				<select size="1" id="Base_Day" name="selBase_Day" style="width:60px;" onchange="afGetYoubi();">
					<%For xIdx = 1 To 31%>
					<option value="<%=cfZeroFmt(xIdx,2)%>" <%If CInt(xIdx) = CInt(xDay) Then Response.Write("selected") End If%>><%=xIdx%></option>
					<%Next%>
				</select>日&nbsp;<font id="idYoubi"></font>&nbsp;
				<img src="../images/calender.gif" valign="middle" class="point imgCalender" onclick="csSetCalender('Base_Year','Base_Month','Base_Day','基点日','<%=agstrBaseDay%>',afGetYoubi,'<%= (Year(Now)-1)%>','<%= (Year(Now)+1)%>');" WIDTH="15" HEIGHT="14">
		    </td>
		</tr>
		<tr>
            <td class="cell_header">入力補助</td>
            <td class="cell_field">
                <input type="checkbox" name="chkBtnDisp" value="1" onchange="asSetBtnDisp(this.checked)">ボタン表示
            </td>
        </tr>
		<tr class="cell_searchtitle">
            <td width="100%" colspan="2" align="right" style="padding:5 5 5 5;">
                <table>
                <tr>
                    <td>
                        <table width="100px" class="tblSearchBtn" onclick="KensakuKaishi(0);" id="tblKensaku">
                        <tr>
                            <td><img src="../images/tablet/megane.png"></td>
                            <td>検　索</td>
                        </tr>
                        </table>
                    </td>
                    <td>
                        <table width="100px" class="tblSearchBtn" onclick="KensakuKaishi(2);" id="tblHacchuzumiKensaku">
                        <tr>
                            <td><img src="../images/tablet/megane.png"></td>
                            <td>発注済検索</td>
                        </tr>
                        </table>
                    </td>
                </tr>
                </table>
            </td>
        </tr>
		</table>
		<%'hidden項目%>
		<input type="hidden" name="hidWkCreate" value="1">
		<input type="hidden" name="hidPhase" value="<%= agZenSearchDispJyoken%>">
		<input type="hidden" name="hidDispJyoken" value="<%= agZenSearchDispJyoken%>">
		<input type="hidden" name="hidPageHoukou" value="0">
		<input type="hidden" name="hidRecNum" value="0">
		<input type="hidden" name="hidTenpoCd" value="<%= aglngTenpoCd%>">
		<input type="hidden" name="hidBaseDay" value="<%= agstrBaseDay%>">
		<input type="hidden" name="hidHattyuDay" value="<%= agstrHattyuDay%>">
		<input type="hidden" name="hidBumonCd" value="<%= aglngBumonCd%>">
		<input type="hidden" name="hidKamokuCd" value="<%= aglngKamokuCd%>">
		<input type="hidden" name="hidTenpoKbn" value="<%= agintTenpoKbn%>">
		<input type="hidden" name="hidHBunruiCd" value="<%= aglngHBunruiCd%>">
		<input type="hidden" name="hidSyokiHyoji" value="<%= agintDefDisp%>">
		<input type="hidden" name="hidFlgGhf010" value="<%= Request("hidFlgGhf010") %>">
		<input type="hidden" name="hidWkTime" value>
		<input type="hidden" name="hidZumi" value="0">
		<input type="hidden" name="hidZensyuRiyou" value="<%= Request("hidZensyuRiyou")%>">
		<input type="hidden" name="hidTekiyoDispKbn" value="<%= apTekiyoDispKbn%>">
		<input type="hidden" name="hidTenpoNm" value="<%= agstrTenpoNm%>">
	</form>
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




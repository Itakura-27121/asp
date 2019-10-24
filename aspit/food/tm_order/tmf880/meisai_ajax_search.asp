<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 13.12.18 meisai_ajax_search.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf880/const.asp"-->
<!--#INCLUDE FILE="../tmf880/default_html.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.12.18 新規作成 by minenaga
'*  更新履歴    :  Rev 14.04.09 1or6週間ずらすボタン追加 by 佐藤
'************************************************************************
	'■変数宣言
	Dim xintList				'選択データの値（企業CD）
	Dim xstrListName			'選択データのテキスト（企業名称）
	Dim xstrTest				'テスト入力文字列
	Dim xintKensaku				'検索処理結果
	
	''xDataMap
	Dim xReqYear  ''request("xYear")       
	Dim xReqMonth ''request("xMonth")   
	Dim xReqDay   ''request("xDay")   
	Dim xReqEigyoshoCD ''request("xEigyoshoCD")
	Dim xReqEigyoshoName ''request("xEigyoshoName")   
	Dim xReqKigyoCD ''request("xKigyoCD")
	Dim xReqKigyoName ''request("xKigyoName")  
	Dim xReqTenpoCD ''request("xTenpoCD")
	Dim xReqTenpoName ''request("xTenpoName")   
    Dim xReqHaisoCD ''request("xHaisoCD")
    Dim xReqHaisoName ''request("xHaisoName")  
	
	
	Dim objBASP
	Dim xSql
	Dim xParameterList
	Dim xTemp()
	Dim xIdx
	Dim yIdy
	
	'Rev 13.11.21
	Dim xWriteDate  ''カレンダー出力用日付
	Dim xCalDateID  ''カレンダー内ID
	Dim xCalNohinDateID ''設定部分発注日(受注日)ID
	
	Dim xSettingID  ''設定ボタンID
	Dim xSetID      ''連結後
	Dim xSetDateTimeID
	Dim apYear	'年
    Dim apMonth	'月
    Dim apDay	'日
    Dim apWeekDayName ''曜日(ja)
    apWeekDayName = Array("X","日","月","火","水","木","金","土")   ''Xはダミー
    
    'add 14.04.09
	Dim apCalInterval	'カレンダー前後間隔(0:検索実行時,-6:6週間前,-1:1週間前,1:1週間後,6:6週間後,9:更新後の再表示時)
	Dim apCalYMD	    'カレンダー用検索日付
    
    
    Dim apSettingKubun  '0:休日 1:配送 9:締時間
    
    Dim apCalDateArray()    ''定数での配列数変更用にReDimを利用する
    ReDim apCalDateArray(4,P_CAL_DAYS_COUNT) ''カレンダー日付配列 '0:年 1:月 2:日 3:曜日 4:年月日
    
    Dim apstrSysDate                'Ajax用システム日付
	Dim apstrSysDateTime            'Ajax用システム日時
	
	Dim apvalTblCnt      ''検索数
	Dim apvalTblData()   ''検索データ
	
	Dim apvalQJTblCnt    ''祝祭日数
	Dim apvalQJTblData() ''祝祭日データ
	
	Dim aplngOldEigyoShoCD      ''営業所CD
	Dim aplngOldKigyoCD         ''企業CD
	Dim aplngOldTenpoCD         ''店舗CD
	Dim apstrOldJuchuDate       ''受注日→納品日として利用
	Dim aplngOldHaisoCD         ''配送ﾊﾟﾀｰﾝCD
	
	Dim apstrEigyoShoName      ''表示営業所名称
	Dim apstrPostEigyoShoName  ''post用
	
	Dim xNohinDate
    Dim xJuchuDate
    Dim xShimeTime
    
    ''hidden項目用
    Dim xNohinDateVal
    Dim xJuchuDateVal
    Dim xShimeTimeval
    
    Dim xClassQJ ''祝祭日クラス
    Dim xClassQKubun    ''休日区分クラス
    
    '前レコードと企業CDが同じ時空白-->
    Dim xLblKigyoName
    Dim xLblTenpoCD
    Dim xLblTenpoName
    '前レコードと企業CDが同じ時空白-->
	
On Error Resume Next
	Set objBASP = Server.CreateObject("BASP21")
	apstrLogName = cfRequestToCStr("strLogName")
	xReqYear        = cfRequestToCStr("xYear")
	xReqMonth       = cfRequestToCStr("xMonth")
	xReqDay         = cfRequestToCStr("xDay")
	xReqEigyoshoCD  = Split(cfRequestToCStr("xEigyoshoCD"),",")
	xReqEigyoshoName= Split(cfRequestToCStrWithBASP("xEigyoshoName", objBASP),",")
	xReqKigyoCD     = cfRequestToCLng("xKigyoCD", 0)
	xReqKigyoName   = cfRequestToCStrWithBASP("xKigyoName", objBASP)
	xReqTenpoCD     = Split(cfRequestToCStr("xTenpoCD"),",")
	xReqTenpoName   = Split(cfRequestToCStrWithBASP("xTenpoName", objBASP),",")
	
	if CStr(cfRequestToCStr("xHaisoCD")) = "emptyData" then
	    xReqHaisoCD     = "emptyData"
	else
	    xReqHaisoCD     = cfRequestToCLng("xHaisoCD", 0)
	end if

    xReqHaisoName   = cfRequestToCStrWithBASP("xHaisoName", objBASP)
    
    apstrSysDateTime = cfRequestToCStr("xNowtime")
    apstrSysDate     = Format(apstrSysDateTime, "YYYY/MM/DD")
    
    '14.04.09 add
	apCalInterval     = cfRequestToCLng("xInterval", 0)
	apCalYMD         = cfRequestToCStr("xCalYMD")


	Set objBASP = Nothing
On Error GoTo 0
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' カレンダーデータ取得(60日分)
	'--------------------------------------------------
	Call afCreateCalendar
	
	'--------------------------------------------------
	' 配送設定取得処理
	'--------------------------------------------------
	If afGetHaisoSetting = False Then
	    Call asCreateHtml_CreateMessageHtml(MSG_INF007)
	    Response.End
	End If
	
	'--------------------------------------------------
	' 祝祭日取得処理
	'--------------------------------------------------
	If afGetQJitsuDate = False Then
	    Call asCreateHtml_CreateMessageHtml("処理がタイムアウトになりました。時間をおいて再度実行してください。")
	    Response.End
	End If
	
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
    Call asCreateHtml_Meisai_Search()
	
	
Sub asCreateHtml_Meisai_Search()
'検索処理結果HTMLを作成
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"
%>

<%
Dim xstrOtherTenpo
xstrOtherTenpo = ""
If UBound(xReqTenpoName) > 0 and Trim(xReqTenpoName(0)) <> "選択無し"Then
    '店舗が複数選択 and 選択無しを含まない
	xstrOtherTenpo = "　その他" & UBound(xReqTenpoName) & "店舗"
End If

Dim xstrOtherEigyosho
xstrOtherEigyosho = ""
If UBound(xReqEigyoshoName) > 0 and Trim(xReqEigyoshoName(0)) <> "選択無し"Then
    '店舗が複数選択 and 選択無しを含まない
	xstrOtherEigyosho = "　その他" & UBound(xReqEigyoshoName) & "営業所"
End If
%>
<div id="idDispCondition" class="divKensakuFrame" style="width: 800px;">
    <table>
        <colgroup>
            <col width="70px" />
            <col width="20px" />
            <col width="270px" />
            <col width="110px" />
            <col width="20px" />
            <col width="*" />
        </colgroup>
        <tr>
            <td>対象期間</td>
            <td>：</td>
            <td colspan="4">
                <%=apCalDateArray(0,0)%>年<%=afGetKeta(apCalDateArray(1,0), 2)%>月<%=afGetKeta(apCalDateArray(2,0),2)%>日(<%=apWeekDayName(apCalDateArray(3,0))%>) ～ <%=apCalDateArray(0,P_CAL_DAYS_COUNT)%>年<%=afGetKeta(apCalDateArray(1,P_CAL_DAYS_COUNT),2)%>月<%=afGetKeta(apCalDateArray(2,P_CAL_DAYS_COUNT),2)%>日(<%=apWeekDayName(apCalDateArray(3,P_CAL_DAYS_COUNT))%>)
            </td>
        </tr>
        <tr>
            <td>企業名</td>
            <td>：</td>
            <td><%=xReqKigyoName %></td>
            <td>店舗名</td>
            <td>：</td>
            <td><%= xReqTenpoName(0) %><%= xstrOtherTenpo %></td>
        </tr>
        <tr>
            <td>営業所名</td>
            <td>：</td>
            <td><%=xReqEigyoshoName(0) %><%= xstrOtherEigyosho %></td>
            <td>配送パターン名</td>
            <td>：</td>
            <td><%=xReqHaisoName %></td>
        </tr>
    </table>
    
    
    <%'hidden %>
    <input type="hidden" id="idSearchEigyoshoCD"   value="<%=Join(xReqEigyoshoCD,",") %>" />
    <input type="hidden" id="idSearchKigyoCD"      value="<%=xReqKigyoCD %>" />
    <input type="hidden" id="idSearchTenpoCD"      value="<%=Join(xReqTenpoCD,",") %>" />
    <input type="hidden" id="idSearchHaisoCD"      value="<%=xReqHaisoCD %>" />
    <input type="hidden" id="idSearchEigyoshoName" value="<%=Join(xReqEigyoshoName,",") %>" />
    <input type="hidden" id="idSearchKigyoName"    value="<%=xReqKigyoName %>" />
    <input type="hidden" id="idSearchTenpoName"    value="<%=Join(xReqTenpoName,",") %>" />
    <input type="hidden" id="idSearchHaisoName"    value="<%=xReqHaisoName %>" />
</div>

<div style="margin-top:10px; margin-bottom:-5px;">
<table style="width:480px;">
    <tr>
        <td colspan="2">
            【カレンダー内の情報説明】
        </td>
    </tr>
    <tr>
        <td  style="width:120px;" class="calSetClassQ">
            休日設定あり
        </td>
        <td style="width:360px;  padding-left:5px;">
            ： <span class="RinjiHoliday">臨時に休日設定</span>している場合に表示されます。
        </td>
    </tr>
    <tr>
        <td  style="width:120px;" class="calSetClassH">
            配送設定あり
        </td>
        <td style="width:360px;  padding-left:5px;">
            ： <span class="RinjiHaiso">臨時に配送可能に設定</span>している場合に表示されます。
        </td>
    </tr>
    <tr>
        <td  style="width:120px;" class="calSetClassS">
            締時間設定あり
        </td>
        <td style="width:360px;  padding-left:5px;">
            ： <span class="RinjiShimejikan">締時間のみ変更</span>している場合に表示されます。
        </td>
    </tr>
    <tr>
        <td  style="width:120px;" class="cell_cal_field_red">
            &nbsp;
        </td>
        <td style="width:360px;  padding-left:5px;">
            ： <span class="PublicHoliday">祝日</span>は背景色が日曜と同等の色になります。
        </td>
    </tr>
</table>
</div>


<div style="margin-top:10px; margin-bottom:-5px;">
<table style="width: 840px;">
<tr>
<td style="width: 190px;">
    <img src="<%= G_CON_IMG_BTN_6WEEK_BEFORE %>" name="imgBefore6" alt="6週間前" class="img_button">
    <img src="<%= G_CON_IMG_BTN_1WEEK_BEFORE %>" name="imgBefore1" alt="1週間前" class="img_button">
</td>
<td style="width: 445px;">
日付を直接選択することで臨時の配送・締時間設定を行うこともできます
</td>
<td>
    <img src="<%= G_CON_IMG_BTN_1WEEK_AFTER %>" name="imgAfter1" alt="1週間後" class="img_button">
    <img src="<%= G_CON_IMG_BTN_6WEEK_AFTER %>" name="imgAfter6" alt="6週間後" class="img_button">
</td>
</tr>
</table>
<!-- カレンダー用の検索日付 -->
<input type="hidden" id="idhidCalYMD" value="<%=apCalYMD %>" />

</div>


<!-- idDispCondition -->
<%' カレンダー表示部 %>
<div id="idDispCalender" style="margin-bottom:-5px;">
    <table>
    <colgroup>
        <col width="120px" />
        <col width="120px" />
        <col width="120px" />
        <col width="120px" />
        <col width="120px" />
        <col width="120px" />
        <col width="120px" />
    </colgroup>
    <tr>
        <td align="center" class="cell_header_Sun calTDClass">日</td>
        <td align="center" class="cell_header calTDClass">月</td>
        <td align="center" class="cell_header calTDClass">火</td>
        <td align="center" class="cell_header calTDClass">水</td>
        <td align="center" class="cell_header calTDClass">木</td>
        <td align="center" class="cell_header calTDClass">金</td>
        <td align="center" class="cell_header_Sat calTDClass">土</td>
    </tr>
    
    <% 'Rev 13.11.21 カレンダー出力 by minenaga --- START %>
    
    <% 'Rev 13.11.21 カレンダー空白部 %>
    <% For xIdx=0 to (cint(apCalDateArray(3,0)) - 2) %>
    
    <% If (xIdx + 7) Mod 7 = 0 Then %>
    <tr>
    <% end If %>
        <% if xIdx = 0 then %>
        <td class="cell_cal_field_red calTDClass" name="Setting">
        <a style="text-decoration:none; cursor:default;">&nbsp;</a>
        <div class="CaText">
            <span size="2">&nbsp;</span><br />
            <span size="2">&nbsp;</span><br />
            <span size="2">&nbsp;</span><br />
        </div>
        </td>
        <% else %>
        <td class="cell_cal_field_paleblue calTDClass" name="Setting">
        <a style="text-decoration:none; cursor:default;">&nbsp;</a>
        <div class="CaText">
            <span size="2">&nbsp;</span><br />
            <span size="2">&nbsp;</span><br />
            <span size="2">&nbsp;</span><br />
        </div>
        </td>
        <% end if %>
    <% Next %>
    
    <% 'Rev 13.11.21 カレンダー日付部 %>
    <% For xIdx=0 to UBOUND(apCalDateArray,2) %>
    <% 
        'Rev 13.11.21 カレンダー出力用日付を取得する
        If Cint(apCalDateArray(2,xIdx)) = 1 Or xIdx = 0 then
            xWriteDate = apCalDateArray(1,xIdx) & "/" & apCalDateArray(2,xIdx)    ''例: 12/1 or スタート日付
        else
            xWriteDate = apCalDateArray(2,xIdx)                                   ''例: 15
        end if
        
        ''年を取得
        xCalDateID = apCalDateArray(0, xIdx)
        
        ''月を2桁で取得
        If Len(apCalDateArray(1,xIdx)) = 1 then
            xCalDateID = xCalDateID & "0" & apCalDateArray(1,xIdx)      ''例 201409
        else
            xCalDateID = xCalDateID & apCalDateArray(1,xIdx)            ''例 201410
        end if
        
        ''日を2桁で取得
        If Len(apCalDateArray(2,xIdx)) = 1 then
            xCalDateID = xCalDateID &  "0" & apCalDateArray(2,xIdx)      ''例 20140901
        else
            xCalDateID = xCalDateID &  apCalDateArray(2,xIdx)            ''例 20141015
        end if
         
        
        '祝日設定(背景色変更)
        if apvalQJTblCnt <> 0 then
            for yIdy=0 to UBOUND(apvalQJTblData,2)
        
                if Cdate(apCalDateArray(4,xIdx)) = Cdate(apvalQJTblData(0,yIdy)) then
                    xClassQJ = "cell_cal_field_red"
                    Exit for
                else
                    xClassQJ = ""
                end if
        
            Next
        else
            xClassQJ = ""
        end if
        
        
    %>
    
    <%
        'Rev 13.11.21 カレンダーに日付を出力する
        Select Case ((apCalDateArray(3,xIdx)+7) Mod 7)
            Case 1
    %>
                <tr>
                <td class="cell_cal_field_red calTDClass" name="Setting" id="calDateId<%=xCalDateID%>">
    <% if CDate(apstrSysDate) > CDate(apCalDateArray(4,xIdx)) then %>
                <label style="padding:0px 0px 0px 5px;"><%=xWriteDate%></label>
    <% else %>
                <a href="#" style="color:Blue; padding:0px 0px 0px 5px;" id="calLinkID<%=xCalDateID%>"><%=xWriteDate%></a>
    <% end if %>
                <div class="CaText">
                    <span size="2" id="calSetID<%=xCalDateID%>-1" class="">&nbsp;</span><br />
                    <span size="2" id="calSetID<%=xCalDateID%>-9" class="">&nbsp;</span><br />
                    <span size="2" id="calSetID<%=xCalDateID%>-0" class="">&nbsp;</span><br />
                    <input type="hidden" id="calSetID<%=xCalDateID%>-year" value="<%=apCalDateArray(0,xIdx)%>" />
                    <input type="hidden" id="calSetID<%=xCalDateID%>-month" value="<%=apCalDateArray(1,xIdx)%>" />
                    <input type="hidden" id="calSetID<%=xCalDateID%>-day" value="<%=apCalDateArray(2,xIdx)%>" />
                </div>
                </td>
    <%
            Case 2,3,4,5,6
    %>
                <td class="cell_cal_field_paleblue <%=xClassQJ %> calTDClass" name="Setting" id="calDateId<%=xCalDateID%>">
    <% if CDate(apstrSysDate) > CDate(apCalDateArray(4,xIdx)) then %>
                <label style="padding:0px 0px 0px 5px;"><%=xWriteDate%></label>
    <% else %>
                <a href="#" style="color:Blue; padding:0px 0px 0px 5px;" id="calLinkID<%=xCalDateID%>"><%=xWriteDate%></a>
    <% end if %>
                <div class="CaText">
                    <span size="2" id="calSetID<%=xCalDateID%>-1" class="">&nbsp;</span><br />
                    <span size="2" id="calSetID<%=xCalDateID%>-9" class="">&nbsp;</span><br />
                    <span size="2" id="calSetID<%=xCalDateID%>-0" class="">&nbsp;</span><br />
                    <input type="hidden" id="calSetID<%=xCalDateID%>-year" value="<%=apCalDateArray(0,xIdx)%>" />
                    <input type="hidden" id="calSetID<%=xCalDateID%>-month" value="<%=apCalDateArray(1,xIdx)%>" />
                    <input type="hidden" id="calSetID<%=xCalDateID%>-day" value="<%=apCalDateArray(2,xIdx)%>" />
                </div>
                </td>
    <%
            Case 0
    %>
                <td class="cell_cal_field_blue <%=xClassQJ %> calTDClass" name="Setting" id="calDateId<%=xCalDateID%>">
    <% if CDate(apstrSysDate) > CDate(apCalDateArray(4,xIdx)) then %>
                <label style="padding:0px 0px 0px 5px;"><%=xWriteDate%></label>
    <% else %>
                <a href="#" style="color:Blue; padding:0px 0px 0px 5px;" id="calLinkID<%=xCalDateID%>"><%=xWriteDate%></a>
    <% end if %>
                <div class="CaText">
                    <span size="2" id="calSetID<%=xCalDateID%>-1" class="">&nbsp;</span><br />
                    <span size="2" id="calSetID<%=xCalDateID%>-9" class="">&nbsp;</span><br />
                    <span size="2" id="calSetID<%=xCalDateID%>-0" class="">&nbsp;</span><br />
                    <input type="hidden" id="calSetID<%=xCalDateID%>-year" value="<%=apCalDateArray(0,xIdx)%>" />
                    <input type="hidden" id="calSetID<%=xCalDateID%>-month" value="<%=apCalDateArray(1,xIdx)%>" />
                    <input type="hidden" id="calSetID<%=xCalDateID%>-day" value="<%=apCalDateArray(2,xIdx)%>" />
                </div>
                </td>
                </tr>
    <%
        End Select
    %>
    <% Next %>
    
    <% 'Rev 13.11.21 カレンダー空白部 %>
    <% For xIdx=Cint(apCalDateArray(3,P_CAL_DAYS_COUNT))  to  7 %>
    <%
        Select Case xIdx
            Case 1,2,3,4,5
    %>
                <td class="cell_cal_field_paleblue  calTDClass" name="Setting">
                <a style="text-decoration:none; cursor:default;">&nbsp;</a>
                <div class="CaText">
                    <span size="2">&nbsp;</span><br />
                    <span size="2">&nbsp;</span><br />
                    <span size="2">&nbsp;</span><br />
                </div>
                </td>
    <%
            Case 6
    %>
                <td class="cell_cal_field_blue  calTDClass" name="Setting">
                <a style="text-decoration:none; cursor:default;">&nbsp;</a>
                <div class="CaText">
                    <span size="2">&nbsp;</span><br />
                    <span size="2">&nbsp;</span><br />
                    <span size="2">&nbsp;</span><br />
                </div>
                </td>
    <%
            Case 7
    %>
            </tr>
    <%
        End Select
    %>
    <% Next %>
    
    <% 'Rev 13.11.21 カレンダー出力 by minenaga --- END %>
    
    </table>
</div>

    <%'色設定紹介画面 %>
	<table style="margin-top:10px; margin-bottom:5px;">
        <colgroup>
	        <col width="350px" />
            <col width="60px" />
            <col width="10px" />
            <col width="15px" align="right" />
            <col width="70px" />
            <col width="10px" />
            <col width="15px" align="right" />
            <col width="60px" />
            <col width="10px" />
            <col width="15px" align="right" />
            <col width="70px" />
        </colgroup>
        <tr height="17px">
	        <td>お客様にて設定済みの臨時の配送・締時間設定の一覧&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;</td>
	        <td>【背景色】</td> 
	        <td style="border: 1px #000000 solid; width:2px; height:17px;" class="cell_header"></td>
	        <td>：</td>
	        <td>営業所</td>
	        <td style="border: 1px #000000 solid; height:17px;" class="cell_field_orange"></td>
	        <td>：</td>
	        <td>企業</td>
	        <td style="border: 1px #000000 solid; height:17px;" class="cell_field_Light_Yellow"></td>
	        <td>：</td>
	        <td>企業・店舗</td>
	    </tr>
    </table>


<%' 設定表示部 %>
<div id="idDispSetting">
    <% if apvalTblCnt <> 0 then 'データが取得できたとき %>
    <table>
        <!-- 設定 -->
        <colgroup>
            <col width="10px" /><!--1-->
            <col width="42px" /><!--2-->
            <!-- コード -->
            <col width="40px" /><!--3-->
             <!-- 名称 -->
            <col width="210px" /><!--4-->
             <!-- 設定区分 -->
            <col width="90px" /><!--5-->
             <!-- 納品日 -->
            <col width="80px" /><!--6-->
             <!-- 受注日 -->
            <col width="80px" /><!--7-->
             <!-- 締時間 -->
            <col width="70px" /><!--8-->
             <!-- 配送ﾊﾟﾀｰﾝ名称 -->
            <col width="130px" /><!--9-->
        </colgroup>
        <tr>
            <td class="cell_header2 cell_center" colspan="2">設定</td>
            <td class="cell_header2 cell_center">コード</td>
            <td class="cell_header2 cell_center">名称</td>
            <td class="cell_header2 cell_center">設定区分</td>
            <td class="cell_header2 cell_center">日別（納品日）</td>
            <td class="cell_header2 cell_center">受注日</td>
            <td class="cell_header2 cell_center">締時間</td>
            <td class="cell_header2 cell_center">配送パターン名</td>
        </tr>
        
        <%
            ''初期値を与える
            aplngOldEigyoShoCD = 9999999999
	        aplngOldKigyoCD = 9999999999
	        aplngOldTenpoCD = 9999999999
	        apstrOldJuchuDate =  "0000/00/00" 
	        aplngOldHaisoCD  = 9999999999
         %>
        
        
        <% For xIdx=0 To UBOUND(apvalTblData,2): Do %>
        
            <% 
                ''同データ(休日/配送以外)がある際には配送(休日区分 DESC)のみ表示する(擬似Continue処理)
                If aplngOldEigyoShoCD = Clng(apvalTblData(2,xIdx)) _
                    AND aplngOldKigyoCD = Clng(apvalTblData(4,xIdx)) _
                      AND aplngOldTenpoCD = Clng(apvalTblData(6,xIdx)) _
                         AND apstrOldJuchuDate = Cstr(apvalTblData(8,xIdx)) _
                            AND aplngOldHaisoCD = Clng(apvalTblData(12,xIdx)) _
                               AND Clng(apvalTblData(9,xIdx)) <> 9 Then Exit Do
            
            %>
            
            <% 
                If ISNULL(apvalTblData(3,xIdx)) = true then
                    If Clng(apvalTblData(0,xIdx)) = 0 then
                        apstrEigyoShoName = "≪" & apvalTblData(1,xIdx) & "≫"  '全営業所
                    else
                        apstrEigyoShoName = apvalTblData(0,xIdx) & "：" & apvalTblData(1,xIdx)  '営業所
                    End If
                    apstrPostEigyoShoName = apvalTblData(1,xIdx)
                Else
                    apstrEigyoShoName = apvalTblData(2,xIdx) & "：" & apvalTblData(3,xIdx)
                    apstrPostEigyoShoName = apvalTblData(3,xIdx)
                End If
                
            
            %>
            
            
            <% if aplngOldEigyoShoCD <> Clng(apvalTblData(2,xIdx)) then %>
                <% 
                    ''初期化
                    aplngOldEigyoShoCD = 9999999999
	                aplngOldKigyoCD = 9999999999
	                aplngOldTenpoCD = 9999999999
	                apstrOldJuchuDate =  "0000/00/00" 
	                aplngOldHaisoCD  = 9999999999
                %>
                <tr><td class="cell_header" colspan="9"><% = apstrEigyoShoName %></td></tr><!--営業所略称-->
                <% if Clng(apvalTblData(4,xIdx)) <> 0 then %><!--企業名称-->
                <tr>
                    <td class="cell_RowSpan cell_right"></td>
                    <td class="cell_field_orange" colspan="8"><% = apvalTblData(4,xIdx) %>：<% = apvalTblData(5,xIdx) %></td>
                </tr> 
                <% end if%>
            <% elseif aplngOldKigyoCD <> Clng(apvalTblData(4,xIdx)) And Clng(apvalTblData(4,xIdx)) <> 0 then %><!--企業名称-->
                <tr>
                    <td class="cell_RowSpan cell_right"></td>
                    <td class="cell_field_orange" colspan="8"><% = apvalTblData(4,xIdx) %>：<% = apvalTblData(5,xIdx) %></td>
                </tr>
            <% end if %>
            
            <% 
            
                ''設定部分(納品日)ID
                xCalNohinDateID = Replace(apvalTblData(8,xIdx), "/", "")
                
                ''休日区分クラス初期化
                xClassQKubun = ""
                
                Select Case Cint(apvalTblData(9,xIdx))
                    Case 0
                        apSettingKubun = "休日"
                        xNohinDate = apvalTblData(8,xIdx)
                        xJuchuDate = ""
                        xShimeTime = ""
                        xNohinDateVal = apvalTblData(8,xIdx)
                        xClassQKubun = "calSetClassQColor"
                    Case 1
                        apSettingKubun = "配送"
                        xNohinDate = apvalTblData(8,xIdx)
                        xJuchuDate = apvalTblData(10,xIdx)
                        xShimeTime = apvalTblData(11,xIdx)
                        xNohinDateVal = apvalTblData(8,xIdx)
                        xClassQKubun = "calSetClassHColor"
                    Case 9
                        apSettingKubun = "締時間"
                        xNohinDate = ""
                        xJuchuDate = apvalTblData(10,xIdx)
                        xShimeTime = apvalTblData(11,xIdx)
                        xClassQKubun = "calSetClassSColor"
                        ''設定部分(納品日)ID 締時間のみ受注日を利用する
                        xNohinDateVal = apvalTblData(10,xIdx)
                        xCalNohinDateID = Replace(apvalTblData(10,xIdx), "/", "")
                End Select
                
                Select Case xShimeTime
                    Case "00:00"
                        xShimeTime = "24:00（00:00）"
                    Case "00:30"
                        xShimeTime = "24:30（00:30）"
                    Case "01:00"
                        xShimeTime = "25:00（01:00）"
                    Case "01:30"
                        xShimeTime = "25:30（01:30）"
                    Case "02:00"
                        xShimeTime = "26:00（02:00）"
                    Case "02:30"
                        xShimeTime = "26:30（02:30）"
                    Case "03:00"
                        xShimeTime = "27:00（03:00）"
                    Case "03:30"
                        xShimeTime = "27:30（03:30）"
                    Case "04:00"
                        xShimeTime = "28:00（04:00）"
                End Select
                
            %>

            
            <% 
                ''設定ボタンID作成
                xSettingID = Cstr(apvalTblData(2,xIdx)) & "-" & Cstr(apvalTblData(4,xIdx)) & "-" & Cstr(apvalTblData(6,xIdx))   '営業所CD-企業CD-店舗CD
                
                If ISNULL(apvalTblData(11,xIdx)) = true then
                    if apvalTblData(10,xIdx) = "" then
                        xSetDateTimeID = xSettingID & "-" & xCalNohinDateID & "-" & apvalTblData(9,xIdx) & "-9999/99/99-99:99"
                    else
                        xSetDateTimeID = xSettingID & "-" & xCalNohinDateID & "-" & apvalTblData(9,xIdx) & "-" & apvalTblData(10,xIdx) & "-99:99"
                    end if
                else
                    if apvalTblData(10,xIdx) = "" then
                        xSetDateTimeID = xSettingID & "-" & xCalNohinDateID & "-" & apvalTblData(9,xIdx) & "-9999/99/99" & "-" & apvalTblData(11,xIdx)
                    else
                        xSetDateTimeID = xSettingID & "-" & xCalNohinDateID & "-" & apvalTblData(9,xIdx) & "-" & apvalTblData(10,xIdx) & "-" & apvalTblData(11,xIdx)
                    end if
                end if 
                xSetID = xSettingID & "-" & xCalNohinDateID & "-" & apvalTblData(9,xIdx)

            %>
            
            <% If  Cint(apvalTblData(6,xIdx)) = 0 then %><!-- 企業のとき -->
            <tr>
                <td class="cell_RowSpan cell_right"></td>
                <td class="cell_field_Light_Yellow">
                
                    <% if CDate(apstrSysDate) > CDate(xNohinDateVal) then %>
                                <img src="<%=G_CON_IMG_ICON_TMF_SETTING_GRAY %>" id="idBtKubun-<%=xSetDateTimeID%>" alt="設定済み" class="img_right" style="" name="SettingPushOff" />
                    <% else %>
                                <img src="<%=G_CON_IMG_ICON_TMF_SETTING %>" id="idBtKubun-<%=xSetDateTimeID%>" alt="設定" class="button img_right" style="" name="SettingPushOn" />
                    <% end if %>
                
                </td>
                <%If aplngOldKigyoCD = Clng(apvalTblData(4,xIdx)) Then
                    xLblKigyoName = "&nbsp;"
                Else
                    xLblKigyoName = apvalTblData(5,xIdx)
                End If
                %>
                <td class="cell_field_Light_Yellow cell_left" colspan="2"><% = xLblKigyoName %></td>
                <td id="idQKubun-<%=xSetDateTimeID%>" class="cell_center <%=xClassQKubun%>"><% = apSettingKubun %></td>
                <td id="Td4" class="cell_field_Light_Yellow cell_center"><% = xNohinDate %></td>
                <td id="Td5" class="cell_field_Light_Yellow cell_center"><% = xJuchuDate %></td>
                <td id="Td6" class="cell_field_Light_Yellow cell_center"><% = xShimeTime %></td>
                <td class="cell_field_Light_Yellow cell_center"><% = apvalTblData(13,xIdx) %></td>
                <input type="hidden" id="idEigyoshoCD-<%=xSetID%>" value="<% = apvalTblData(2,xIdx) %>" />
                <input type="hidden" id="idEigyoshoName-<%=xSetID%>" value="<% = apstrPostEigyoShoName %>" />
                <input type="hidden" id="idKigyoCD-<%=xSetID%>" value="<% = apvalTblData(4,xIdx) %>" />
                <input type="hidden" id="idKigyoName-<%=xSetID%>"  value="<% = apvalTblData(5,xIdx) %>" />
                <input type="hidden" id="idTenpoCD-<%=xSetID%>" value="<% = apvalTblData(6,xIdx) %>" />
                <input type="hidden" id="idTenpoName-<%=xSetID%>" value="<% = apvalTblData(7,xIdx) %>" />
                <input type="hidden" id="idHaisoCD-<%=xSetID%>" value="<% = apvalTblData(12,xIdx) %>" />
                <input type="hidden" id="idHaisoName-<%=xSetID%>" value="<% = apvalTblData(13,xIdx) %>" />
                <input type="hidden" id="idNohinbi-<%=xSetID%>" value="<% = xNohinDateVal %>" />
            <% If Clng(apvalTblData(4,xIdx)) = 0 Then %>
                <input type="hidden" id="idKigyoTenpo-<%=xSetID%>" value="3" /><!--全企業-->
            <% else %>
                <input type="hidden" id="idKigyoTenpo-<%=xSetID%>" value="2" /><!--企業-->
            <% end If %>
            
            </tr>
            <% Else %><!-- 店舗のとき -->
            <tr>
                <td class="cell_RowSpan cell_right"></td>
                <td class="cell_field_Light_Yellow">
                
                    <% if CDate(apstrSysDate) > CDate(xNohinDateVal) then %>
                                <img src="<%=G_CON_IMG_ICON_TMF_SETTING_GRAY %>" id="idBtKubun-<%=xSetDateTimeID%>" alt="設定済み" class="img_right" style="" name="SettingPushOff" />
                    <% else %>
                                <img src="<%=G_CON_IMG_ICON_TMF_SETTING %>" id="idBtKubun-<%=xSetDateTimeID%>" alt="設定" class="button img_right" style="" name="SettingPushOn" />
                    <% end if %>
             

                </td>
                <%If aplngOldKigyoCD = Clng(apvalTblData(4,xIdx)) and aplngOldTenpoCD = Clng(apvalTblData(6,xIdx)) Then
                    xLblTenpoCD = "&nbsp;"
                    xLblTenpoName = "&nbsp;"
                Else
                    xLblTenpoCD = apvalTblData(6,xIdx)
                    xLblTenpoName = apvalTblData(7,xIdx)
                End If
                %>
                <td class="cell_field_Light_Yellow cell_right"><% = xLblTenpoCD %></td>
                <td class="cell_field_Light_Yellow"><% = xLblTenpoName %></td>
                <td id="idQKubun-<%=xSetDateTimeID%>" class="cell_center <%=xClassQKubun%>"><% = apSettingKubun %></td>
                <td id="Td1" class="cell_field_Light_Yellow cell_center"><% = xNohinDate %></td>
                <td id="Td2" class="cell_field_Light_Yellow cell_center"><% = xJuchuDate %></td>
                <td id="Td3" class="cell_field_Light_Yellow cell_center"><% = xShimeTime %></td>
                <td class="cell_field_Light_Yellow cell_center"><% = apvalTblData(13,xIdx) %></td>
                <% 'hidden %>
                <input type="hidden" id="idEigyoshoCD-<%=xSetID%>" value="<% = apvalTblData(2,xIdx) %>" />
                <input type="hidden" id="idEigyoshoName-<%=xSetID%>" value="<% = apstrPostEigyoShoName %>" />
                <input type="hidden" id="idKigyoCD-<%=xSetID%>" value="<% = apvalTblData(4,xIdx) %>" />
                <input type="hidden" id="idKigyoName-<%=xSetID%>" value="<% = apvalTblData(5,xIdx) %>" />
                <input type="hidden" id="idTenpoCD-<%=xSetID%>" value="<% = apvalTblData(6,xIdx) %>" />
                <input type="hidden" id="idTenpoName-<%=xSetID%>" value="<% = apvalTblData(7,xIdx) %>" />
                <input type="hidden" id="idHaisoCD-<%=xSetID%>" value="<% = apvalTblData(12,xIdx) %>" />
                <input type="hidden" id="idHaisoName-<%=xSetID%>" value="<% = apvalTblData(13,xIdx) %>" />
                <input type="hidden" id="idNohinbi-<%=xSetID%>" value="<% = xNohinDateVal %>" />
                <input type="hidden" id="idKigyoTenpo-<%=xSetID%>" value="1" />
            </tr>
            <% End If %>
            
            <% 
                ''直前に処理したデータをもっておく
                aplngOldEigyoShoCD = Clng(apvalTblData(2,xIdx))  ''設定済営業所CD
	            aplngOldKigyoCD = Clng(apvalTblData(4,xIdx))     ''企業CD
	            aplngOldTenpoCD = Clng(apvalTblData(6,xIdx))     ''店舗CD
	            apstrOldJuchuDate = Cstr(apvalTblData(8,xIdx))   ''納品日
	            aplngOldHaisoCD = Clng(apvalTblData(12,xIdx))     ''配送ﾊﾟﾀｰﾝCD
            %>
        <% Loop Until 1: Next %>
        <input type="hidden" id="idSettingData" value="1" />
    </table>
    <% else %>
        <input type="hidden" id="idSettingData" value="0" />
    <% end if %>
    </div>
<!-- idDispSetting -->
<%
End Sub

Sub afCreateCalendar()

    Dim xCalDate      ''カレンダー日付
    Dim xWeekDay      ''数値(1-7:日-土)
    Dim xIdx
    
    
    xCalDate = apCalYMD
    
    '更新時は間隔を0にする
    if (apCalInterval = 9) then
        apCalInterval = 0
    end if
    
    
    '何週間後 or 何週間前をセット
    xCalDate = Format(DateAdd("ww", apCalInterval, xCalDate),"yyyy/mm/dd")
    
    apCalYMD = xCalDate
    
    
    Select Case Cint(Weekday(xCalDate))
        Case 1
            '日曜始まり(そのまま)
        Case 2
            xCalDate = DateAdd("d", -1, xCalDate)      ''１日前
        Case 3
            xCalDate = DateAdd("d", -2, xCalDate)      ''２日前
        Case 4
            xCalDate = DateAdd("d", -3, xCalDate)      ''３日前
        Case 5
            xCalDate = DateAdd("d", -4, xCalDate)      ''４日前
        Case 6
            xCalDate = DateAdd("d", -5, xCalDate)      ''５日前
        Case 7
            xCalDate = DateAdd("d", -6, xCalDate)      ''６日前
    End Select
    
    For xIdx = 0 to P_CAL_DAYS_COUNT
    
        xWeekDay = Weekday(xCalDate)
        apCalDateArray(0,xIdx) = Year(xCalDate)    ''年
        apCalDateArray(1,xIdx) = Month(xCalDate)   ''月
        apCalDateArray(2,xIdx) = Day(xCalDate)     ''日
        apCalDateArray(3,xIdx) = xWeekDay          ''曜日
        apCalDateArray(4,xIdx) = Year(xCalDate) & "/" & afGetKeta(Month(xCalDate),2) & "/" & afGetKeta(Day(xCalDate),2)  ''年月日
        
        xCalDate = DateAdd("d", +1, xCalDate)      ''１日後
        
    Next
    
End Sub


'************************************************************************
'*	関数名      : afGetQJitsuDate
'*	機能概要    : 祝祭日データ取得
'*	引数        : 無し
'*	備考        : true:取得OK、false:取得NG
'*  更新履歴    : Rev 13.12.18 新規作成 by minenaga
'************************************************************************
Function afGetQJitsuDate()

    Dim xSql
    Dim xParameterList

    afGetQJitsuDate = False    '初期値でFalse
    
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Exit Function
	End If
	
	Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & " SELECT 年月日 FROM M_祝祭日 "
	xSql = xSql & " WHERE 年月日 >= ? "
	Call xParameterList.AddVarchar(apCalDateArray(4, 0), 10)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apvalQJTblCnt, apvalQJTblData, "afGetQJitsuDate(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Set xParameterList = Nothing
	Case Else
		'SQL_SUCCESS
		Set xParameterList = Nothing
    End Select
    
	afGetQJitsuDate = True    '初期値でFalse
	
end Function


'************************************************************************
'*	関数名      : afGetHaisoSetting
'*	機能概要    : 表示データ取得
'*	引数        : 無し
'*	備考        : true:取得OK、false:取得NG
'*  更新履歴    : Rev 13.12.18 新規作成 by minenaga
'************************************************************************
Function afGetHaisoSetting()

    Dim xSql
    Dim xParameterList
    
    Dim xIdx
    Dim xTenpo

    afGetHaisoSetting = False    '初期値でFalse
    
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Exit Function
	End If
	
	Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & " SELECT  "
    xSql = xSql & " M_仕入先ｶﾚﾝﾀﾞ.営業所CD, "
    xSql = xSql & " CASE M_仕入先ｶﾚﾝﾀﾞ.営業所CD WHEN 0 THEN '全営業所' ELSE M_仕入先営業所.営業所略称 END AS 営業所略称,  "
    xSql = xSql & " CASE WHEN M_仕入先営業所設定.営業所CD IS NULL THEN M_仕入先ｶﾚﾝﾀﾞ.営業所CD ELSE M_仕入先営業所設定.営業所CD END AS 設定済み営業所CD, "
    xSql = xSql & " 営業所設定.営業所略称 AS 設定済み営業所略称, "
    xSql = xSql & " M_仕入先ｶﾚﾝﾀﾞ.企業CD AS 企業CD, "
    xSql = xSql & " CASE M_仕入先ｶﾚﾝﾀﾞ.企業CD WHEN 0 THEN '全企業' ELSE M_企業.企業略称 END AS 企業略称,  "
    xSql = xSql & " M_仕入先ｶﾚﾝﾀﾞ.店舗CD AS 店舗CD, "
    xSql = xSql & " M_店舗.店舗名称, "
    xSql = xSql & " M_仕入先ｶﾚﾝﾀﾞ.日付 AS 日付, "
    xSql = xSql & " M_仕入先ｶﾚﾝﾀﾞ.休日区分, "
    xSql = xSql & " M_仕入先ｶﾚﾝﾀﾞ.発注日, "
    xSql = xSql & " M_発注締時間.発注締時間, "
    xSql = xSql & " M_仕入先ｶﾚﾝﾀﾞ.配送パターンCD AS 配送パターンCD, "
    xSql = xSql & " CASE M_仕入先ｶﾚﾝﾀﾞ.配送パターンCD WHEN 0 THEN '基本配送' WHEN 99999 THEN '全配送' ELSE M_仕入先配送パターン.配送パターン名称 END AS 配送パターン名称 "
    xSql = xSql & "  "
    xSql = xSql & " FROM M_仕入先ｶﾚﾝﾀﾞ "
    xSql = xSql & "  "
    xSql = xSql & " LEFT JOIN M_仕入先営業所  "
    xSql = xSql & "   ON M_仕入先ｶﾚﾝﾀﾞ.営業所CD = M_仕入先営業所.営業所CD  "
    xSql = xSql & "   AND M_仕入先ｶﾚﾝﾀﾞ.仕入先CD = M_仕入先営業所.仕入先CD  "
    xSql = xSql & " LEFT JOIN M_企業 "
    xSql = xSql & "   ON M_仕入先ｶﾚﾝﾀﾞ.企業CD = M_企業.企業CD  "
    xSql = xSql & " LEFT JOIN M_店舗 "
    xSql = xSql & "   ON M_仕入先ｶﾚﾝﾀﾞ.企業CD = M_店舗.企業CD  "
    xSql = xSql & "   AND M_仕入先ｶﾚﾝﾀﾞ.店舗CD = M_店舗.店舗CD  "
    xSql = xSql & " LEFT JOIN M_仕入先配送パターン "
    xSql = xSql & "   ON M_仕入先ｶﾚﾝﾀﾞ.企業CD = M_仕入先配送パターン.企業CD  "
    xSql = xSql & "   AND M_仕入先ｶﾚﾝﾀﾞ.仕入先CD = M_仕入先配送パターン.仕入先CD "
    xSql = xSql & "   AND M_仕入先ｶﾚﾝﾀﾞ.配送パターンCD = M_仕入先配送パターン.配送パターンCD  "
    xSql = xSql & " LEFT JOIN M_発注締時間 "
    xSql = xSql & "   ON M_仕入先ｶﾚﾝﾀﾞ.仕入先CD = M_発注締時間.仕入先CD  "
    xSql = xSql & "   AND M_仕入先ｶﾚﾝﾀﾞ.営業所CD = M_発注締時間.営業所CD  "
    xSql = xSql & "   AND M_仕入先ｶﾚﾝﾀﾞ.店舗CD = M_発注締時間.店舗CD  "
    xSql = xSql & "   AND M_仕入先ｶﾚﾝﾀﾞ.企業CD = M_発注締時間.企業CD  "
    xSql = xSql & "   AND M_仕入先ｶﾚﾝﾀﾞ.配送パターンCD = M_発注締時間.配送パターンCD  "
    xSql = xSql & "   AND M_仕入先ｶﾚﾝﾀﾞ.発注日 = M_発注締時間.発注日  "
    xSql = xSql & "   AND M_発注締時間.当日納品区分 = 0  "
    xSql = xSql & "   AND M_発注締時間.発注曜日 = 0  "
    xSql = xSql & " LEFT JOIN M_仕入先営業所設定  "
    xSql = xSql & "   ON M_仕入先ｶﾚﾝﾀﾞ.企業CD = M_仕入先営業所設定.企業CD  "
    xSql = xSql & "   AND M_仕入先ｶﾚﾝﾀﾞ.仕入先CD = M_仕入先営業所設定.仕入先CD  "
    xSql = xSql & "   AND M_仕入先ｶﾚﾝﾀﾞ.店舗CD = M_仕入先営業所設定.店舗CD  "
    xSql = xSql & " LEFT JOIN M_仕入先営業所 AS 営業所設定  "
    xSql = xSql & "   ON M_仕入先営業所設定.仕入先CD = 営業所設定.仕入先CD  "
    xSql = xSql & "   AND M_仕入先営業所設定.営業所CD = 営業所設定.営業所CD  "
    xSql = xSql & "   "
    xSql = xSql & " WHERE M_仕入先ｶﾚﾝﾀﾞ.仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)
    '◆営業所名選択時のみ条件追加
    If clng(xReqEigyoshoCD(0)) <> 0 then
        xSql = xSql & " AND M_仕入先ｶﾚﾝﾀﾞ.営業所CD in (" & Join(xReqEigyoshoCD, ",") & ")"
    end if
    
    '◆店舗選択時のみ条件追加
    'S.****************************************店舗検索条件変更
    If CStr(xReqTenpoCD(0)) <> "0" then
        xSql = xSql & "	AND   CONVERT (NUMERIC, "
        xSql = xSql & "				 RIGHT('00000000' + CONVERT(VARCHAR, M_仕入先ｶﾚﾝﾀﾞ.企業CD), 8) "
        xSql = xSql & "			     + RIGHT('0000' + CONVERT(VARCHAR, M_仕入先ｶﾚﾝﾀﾞ.店舗CD), 4)) IN ("
        For xIdx = 0 To Ubound(xReqTenpoCD)
            If xIdx = 0 Then
                xSql = xSql & "?"
            Else
                xSql = xSql & ", ?"
            End If

            Call xParameterList.AddNumeric(Trim(xReqTenpoCD(xIdx)), 12, 0)		    '企業CD+店舗CD:Numeric(12, 0)
        Next
        xSql = xSql & ") "
        
        xSql = xSql & " AND M_仕入先ｶﾚﾝﾀﾞ.企業CD IN ("
        For xIdx = 0 To Ubound(xReqTenpoCD)
            If xIdx = 0 Then
                xSql = xSql & "?"
            Else
                xSql = xSql & ", ?"
            End If
     
            Call xParameterList.AddNumeric(Trim(Mid(xReqTenpoCD(xIdx),1,8)), 8, 0)		    '企業CD:Numeric(8, 0)
        Next
        xSql = xSql & ") "
    else
        '◆企業名選択時のみ条件追加
        If xReqKigyoCD <> 0 then
            xSql = xSql & " AND M_仕入先ｶﾚﾝﾀﾞ.企業CD = " & xReqKigyoCD
        end if
    end if
    'E.****************************************店舗検索条件変更
    
    if Cstr(xReqHaisoCD) <> "emptyData" then 
        xSql = xSql & " AND M_仕入先ｶﾚﾝﾀﾞ.配送ﾊﾟﾀｰﾝCD = ? "
        Call xParameterList.AddNumeric(clng(xReqHaisoCD), 5, 0)
    end if
    
    xSql = xSql & " AND M_仕入先ｶﾚﾝﾀﾞ.日付 >= ? "
    Call xParameterList.AddVarchar(apCalDateArray(4,0), 10)
    xSql = xSql & " AND M_仕入先ｶﾚﾝﾀﾞ.日付 <= ? "
    Call xParameterList.AddVarchar(apCalDateArray(4,P_CAL_DAYS_COUNT), 10)
    
   
    xSql = xSql & "  "
    xSql = xSql & " UNION "
    xSql = xSql & " SELECT "
    xSql = xSql & " M_発注締時間.営業所CD,  "
    xSql = xSql & " CASE M_発注締時間.営業所CD WHEN 0 THEN '全営業所' ELSE M_仕入先営業所.営業所略称 END AS 営業所略称,  "
    xSql = xSql & " CASE WHEN M_仕入先営業所設定.営業所CD IS NULL THEN M_発注締時間.営業所CD ELSE M_仕入先営業所設定.営業所CD END AS 設定済み営業所CD,  "
    xSql = xSql & " 営業所設定.営業所略称 AS 設定済み営業所略称,  "
    xSql = xSql & " M_発注締時間.企業CD AS 企業CD,  "
    xSql = xSql & " CASE M_発注締時間.企業CD WHEN 0 THEN '全企業' ELSE M_企業.企業略称 END AS 企業略称,  "
    xSql = xSql & " M_発注締時間.店舗CD AS 店舗CD,  "
    xSql = xSql & " M_店舗.店舗名称,  "
    xSql = xSql & " '9999/99/99' as 日付,  "
    xSql = xSql & " 9 as 休日区分,  "
    xSql = xSql & " M_発注締時間.発注日,  "
    xSql = xSql & " M_発注締時間.発注締時間,  "
    xSql = xSql & " M_発注締時間.配送パターンCD AS 配送パターンCD,  "
    xSql = xSql & " case M_発注締時間.配送パターンCD when 0 then '基本配送' when 99999 then '全配送' else M_仕入先配送パターン.配送パターン名称 end as 配送パターン名称  "
    xSql = xSql & " FROM M_発注締時間  "
    xSql = xSql & "  "
    xSql = xSql & " LEFT JOIN M_仕入先営業所  "
    xSql = xSql & "   ON M_発注締時間.営業所CD = M_仕入先営業所.営業所CD  "
    xSql = xSql & "   AND M_発注締時間.仕入先CD = M_仕入先営業所.仕入先CD  "
    xSql = xSql & " LEFT JOIN M_企業  "
    xSql = xSql & "   ON M_発注締時間.企業CD = M_企業.企業CD  "
    xSql = xSql & " LEFT JOIN M_店舗  "
    xSql = xSql & "   ON M_発注締時間.企業CD = M_店舗.企業CD  "
    xSql = xSql & "   AND M_発注締時間.店舗CD = M_店舗.店舗CD  "
    xSql = xSql & " LEFT JOIN M_仕入先配送パターン  "
    xSql = xSql & "   ON M_発注締時間.企業CD = M_仕入先配送パターン.企業CD  "
    xSql = xSql & "   AND M_発注締時間.仕入先CD = M_仕入先配送パターン.仕入先CD "
    xSql = xSql & "   AND M_発注締時間.配送パターンCD = M_仕入先配送パターン.配送パターンCD  "
    xSql = xSql & " LEFT JOIN M_仕入先営業所設定  "
    xSql = xSql & "   ON M_発注締時間.企業CD = M_仕入先営業所設定.企業CD  "
    xSql = xSql & "   AND M_発注締時間.仕入先CD = M_仕入先営業所設定.仕入先CD  "
    xSql = xSql & "   AND M_発注締時間.店舗CD = M_仕入先営業所設定.店舗CD  "
    xSql = xSql & " LEFT JOIN M_仕入先営業所 営業所設定  "
    xSql = xSql & "   ON M_仕入先営業所設定.仕入先CD = 営業所設定.仕入先CD  "
    xSql = xSql & "   AND M_仕入先営業所設定.営業所CD = 営業所設定.営業所CD  "
    xSql = xSql & "   "
    xSql = xSql & " WHERE M_発注締時間.仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)
    '◆営業所名選択時のみ条件追加
    If clng(xReqEigyoshoCD(0)) <> 0 then
        xSql = xSql & " AND M_発注締時間.営業所CD in (" & Join(xReqEigyoshoCD, ",") & ") "
    end if
    
    '◆店舗選択時のみ条件追加
    'S.****************************************店舗検索条件変更
    If CStr(xReqTenpoCD(0)) <> "0" then
        xSql = xSql & "	AND   CONVERT (NUMERIC, "
        xSql = xSql & "				 RIGHT('00000000' + CONVERT(VARCHAR, M_発注締時間.企業CD), 8) "
        xSql = xSql & "			     + RIGHT('0000' + CONVERT(VARCHAR, M_発注締時間.店舗CD), 4)) IN ("
        For xIdx = 0 To Ubound(xReqTenpoCD)
            If xIdx = 0 Then
                xSql = xSql & "?"
            Else
                xSql = xSql & ", ?"
            End If
            Call xParameterList.AddNumeric(Trim(xReqTenpoCD(xIdx)), 12, 0)		    '企業CD+店舗CD:Numeric(12, 0)
        Next
        xSql = xSql & ") "
        
        xSql = xSql & " AND M_発注締時間.企業CD IN ("
        For xIdx = 0 To Ubound(xReqTenpoCD)
            If xIdx = 0 Then
                xSql = xSql & "?"
            Else
                xSql = xSql & ", ?"
            End If
     
            Call xParameterList.AddNumeric(Trim(Mid(xReqTenpoCD(xIdx),1,8)), 8, 0)		    '企業CD:Numeric(8, 0)
        Next
        xSql = xSql & ") "
    else
        '◆企業名選択時のみ条件追加
        If xReqKigyoCD <> 0 then
            xSql = xSql & " AND M_発注締時間.企業CD = " & xReqKigyoCD
        end if
    end if
    'E.****************************************店舗検索条件変更
    
    '◆配送ﾊﾟﾀｰﾝCD選択時のみ条件追加
    if Cstr(xReqHaisoCD) <> "emptyData" then 
        xSql = xSql & " AND M_発注締時間.配送パターンCD = ? "
        Call xParameterList.AddNumeric(clng(xReqHaisoCD), 5, 0)
    end if
    
    xSql = xSql & " AND M_発注締時間.発注日 >= ? "
    Call xParameterList.AddVarchar(apCalDateArray(4,0), 10)
    xSql = xSql & " AND M_発注締時間.発注日 <= ? "
    Call xParameterList.AddVarchar(apCalDateArray(4,P_CAL_DAYS_COUNT), 10)
    
    xSql = xSql & "   AND M_発注締時間.発注曜日 = 0  "
    xSql = xSql & "   AND M_発注締時間.当日納品区分 = 0  "
    xSql = xSql & "   AND NOT EXISTS (  "
    xSql = xSql & "     SELECT 'X'  "
    xSql = xSql & "     FROM M_仕入先ｶﾚﾝﾀﾞ  "
    xSql = xSql & "     WHERE M_仕入先ｶﾚﾝﾀﾞ.仕入先CD = M_発注締時間.仕入先CD  "
    xSql = xSql & "     AND M_仕入先ｶﾚﾝﾀﾞ.営業所CD = M_発注締時間.営業所CD  "
    xSql = xSql & "     AND M_仕入先ｶﾚﾝﾀﾞ.店舗CD = M_発注締時間.店舗CD  "
    xSql = xSql & "     AND M_仕入先ｶﾚﾝﾀﾞ.企業CD = M_発注締時間.企業CD  "
    xSql = xSql & "     AND M_仕入先ｶﾚﾝﾀﾞ.配送パターンCD = M_発注締時間.配送パターンCD  "
    xSql = xSql & "     AND M_仕入先ｶﾚﾝﾀﾞ.発注日 = M_発注締時間.発注日  "
    xSql = xSql & "     AND M_仕入先ｶﾚﾝﾀﾞ.日付 >= ? "
    xSql = xSql & "     AND M_仕入先ｶﾚﾝﾀﾞ.日付 <= ? "
    Call xParameterList.AddVarchar(apCalDateArray(4,0), 10)
    Call xParameterList.AddVarchar(apCalDateArray(4,P_CAL_DAYS_COUNT), 10)
    xSql = xSql & "     AND M_発注締時間.当日納品区分 = 0  "
    xSql = xSql & "     AND M_発注締時間.発注曜日 = 0  "
    xSql = xSql & "   )  "
    xSql = xSql & " ORDER BY "
    xSql = xSql & " 設定済み営業所CD, "
    xSql = xSql & " 企業CD, "
    xSql = xSql & " 店舗CD, "
    xSql = xSql & " 日付, "
    xSql = xSql & " 配送パターンCD "
    xSql = xSql & " ASC "
    xSql = xSql & " ,休日区分 "
    xSql = xSql & " DESC "
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, apvalTblCnt, apvalTblData, "afGetHaisoSetting(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		Set xParameterList = Nothing
	Case SQL_DATA_NONE
		Set xParameterList = Nothing
	Case Else
		'SQL_SUCCESS
		Set xParameterList = Nothing
    End Select
    
    afGetHaisoSetting = True

End Function


'************************************************************************
'*  関数名      : afGetKeta
'*  機能概要    : 桁数分を0埋めする (例)afGetKeta(2,3)→002
'*  備考        : 
'*  更新履歴    : Rev 13.12.16 新規作成 by minenaga
'************************************************************************
Function afGetKeta(Byval value, ByVal length)

    afGetKeta = Replace(Space(length - Len(value)) & value, Space(1), 0)

End Function
%>

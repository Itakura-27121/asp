<%@ Language=VBScript %>
<% Option Explicit %>
<!-- meisai_ajax_kensaku.asp -->
<%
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

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf880/const.asp"-->
<!--#INCLUDE FILE="../tmf880/default_html.asp"-->
<!--#INCLUDE FILE="../tmf880/default_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_kensaku.asp
'*  機能概要    : 追加配送設定画面レイヤーのajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.12.18 新規作成 by minenaga
'*              : Rev 14.12.25 レイヤーの上部に更新ボタンを追加 by 森川
'*              : Rev 21.10.21 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応 by 吉村
'*              : Rev 21.12.23 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応（s-1103） by 吉村
'*  　　　　    : Rev 22.12.19  No.339 配送締時間設定へのアラート機能追加 by 村山
'************************************************************************
	'■変数宣言
	Dim xintList				'選択データの値（企業CD）
	Dim xstrListName			'選択データのテキスト（企業名称）
	Dim xstrTest				'テスト入力文字列
	Dim xintKensaku				'検索処理結果
	
	Dim objBASP
	Dim xSql
	Dim xParameterList
	Dim xTemp()
	Dim xIdx
	Dim xIdy
	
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
    
    Dim xReqFromSetting ''request("xFromSetting")
	
	Dim xSettingID      ''設定区分ID
	Dim xSettingEigyoID
	Dim xSettingZenKigyoID
	Dim xSettingKigyoID
	Dim xSettingTenpoID
	
	Dim xPatternCD        ''クエリ取得ﾊﾟﾀｰﾝCD
	Dim apYear	'年
    Dim apMonth	'月
    Dim apDay	'日
    Dim apWeekDay
    
    Dim xcountKigyoK ''企業数
    xcountKigyoK = 0 ''初期化
    Dim xcountKigyoT ''企業数
    xcountKigyoT = 0 ''初期化
    Dim xcountEigyoshoK ''営業所数
    xcountEigyoshoK = 100 ''初期化
    Dim xcountEigyoshoT ''営業所数
    xcountEigyoshoT = 100 ''初期化
    
    ''上位下位データチェック用
    Dim xstrZenEigyoKigyo
    Dim xstrKakuEigyoZenKigyo
    Dim xstrKakuEigyoKakuKigyo
    Dim xstrZenEigyoKigyo_Val
    Dim xstrKakuEigyoZenKigyo_Val
    Dim xstrKakuEigyoKakuKigyo_Val
    
    Dim apNohinbiWeekDay
    
    Dim apWeekDayName ''曜日(ja)
    apWeekDayName = Array("X","日","月","火","水","木","金","土")   ''Xはダミー
    
    Dim apvalTblCnt      ''検索数
	Dim apvalTblData()   ''検索データ
	
	Dim apintSetteiKubun    ''設定区分  ''おそらくボタンの違いだけ
	Dim apintHyojiKubun     ''表示区分  ''レイアウトが異なる
	Dim apstrHyojiKubunName ''表示区分表記
	Dim apstrNohinbi             ''納品日
	Dim apstrNohinbiLabel        ''納品日表記
	
	Dim xSoejiCD_K_Tenpo    ''添字CD(休日区分)
	Dim xSoejiCD_J_Tenpo    ''添字CD(受注日)
	Dim xSoejiCD_S_Tenpo    ''添字CD(締時間)
	Dim xstrK_Tenpo       ''休日区分
	Dim xstrJ_Tenpo       ''受注日
	Dim xstrS_Tenpo       ''締時間
	Dim xKclass_Tenpo     ''休日class
	Dim xTclass_Tenpo     ''追加配分class
	Dim xSclass_Tenpo     ''締時間class
	
	Dim xSoejiCD_K_ZenKigyo    ''添字CD(休日区分)
	Dim xSoejiCD_J_ZenKigyo    ''添字CD(受注日)
	Dim xSoejiCD_S_ZenKigyo    ''添字CD(締時間)
	Dim xstrK_ZenKigyo       ''休日区分
	Dim xstrJ_ZenKigyo       ''受注日
	Dim xstrS_ZenKigyo       ''締時間
	Dim xKclass_ZenKigyo     ''休日class
	Dim xTclass_ZenKigyo     ''追加配分class
	Dim xSclass_ZenKigyo     ''締時間class
	
	Dim xSoejiCD_K_Eigyosho    ''添字CD(休日区分)
	Dim xSoejiCD_J_Eigyosho    ''添字CD(受注日)
	Dim xSoejiCD_S_Eigyosho    ''添字CD(締時間)
	Dim xstrK_Eigyosho       ''休日区分
	Dim xstrJ_Eigyosho       ''受注日
	Dim xstrS_Eigyosho       ''締時間
	Dim xKclass_Eigyosho     ''休日class
	Dim xTclass_Eigyosho     ''追加配分class
	Dim xSclass_Eigyosho     ''締時間class
	
	Dim xSoejiCD_K_Kigyo    ''添字CD(休日区分)
	Dim xSoejiCD_J_Kigyo    ''添字CD(受注日)
	Dim xSoejiCD_S_Kigyo    ''添字CD(締時間)
	Dim xstrK_Kigyo       ''休日区分
	Dim xstrJ_Kigyo       ''受注日
	Dim xstrS_Kigyo       ''締時間
	Dim xKclass_Kigyo     ''休日class
	Dim xTclass_Kigyo     ''追加配分class
	Dim xSclass_Kigyo     ''締時間class
	
	''全営業所選択時のみ使用する ---START
	Dim xstrK_KakuKigyo       ''休日区分
	Dim xstrJ_KakuKigyo       ''受注日
	Dim xstrS_KakuKigyo       ''締時間
	Dim xKclass_KakuKigyo     ''休日class
	Dim xTclass_KakuKigyo     ''追加配分class
	Dim xSclass_KakuKigyo     ''締時間class
	Dim xstrJ_KakuKigyoLabel
	Dim xstrS_KakuKigyoLabel
	Dim xUpdate_KakuKigyo
	
	Dim xstrK_KakuEigyoSho       ''休日区分
	Dim xstrJ_KakuEigyoSho       ''受注日
	Dim xstrS_KakuEigyoSho       ''締時間
	Dim xKclass_KakuEigyoSho     ''休日class
	Dim xTclass_KakuEigyoSho     ''追加配分class
	Dim xSclass_KakuEigyoSho     ''締時間class
	Dim xstrJ_KakuEigyoShoLabel
	Dim xstrS_KakuEigyoShoLabel
	Dim xUpdate_KakuEigyoSho
	''全営業所選択時のみ使用する ---STOP
	
	Dim xKImg_ZenKigyo  ''休日画像
	Dim xTImg_ZenKigyo  ''追加配分画像
	Dim xSImg_ZenKigyo  ''締時間画像
	Dim xKImg_Eigyosho  ''休日画像
	Dim xTImg_Eigyosho  ''追加配分画像
	Dim xSImg_Eigyosho  ''締時間画像
	Dim xKImg_Kigyo     ''休日画像
	Dim xTImg_Kigyo     ''追加配分画像
	Dim xSImg_Kigyo     ''締時間画像
	Dim xKImg_Tenpo     ''休日画像
	Dim xTImg_Tenpo     ''追加配分画像
	Dim xSImg_Tenpo     ''締時間画像
	
	
	Dim xstrJ_ZenKigyoLabel
	Dim xstrS_ZenKigyoLabel
	Dim xstrJ_EigyoshoLabel
	Dim xstrS_EigyoshoLabel
	Dim xstrJ_KigyoLabel
	Dim xstrS_KigyoLabel
	Dim xstrJ_TenpoLabel
	Dim xstrS_TenpoLabel
	
	Dim xSetteiKubunClass   ''設定区分class
	
	Dim xFromHaisoFlag_ZenKigyo  ''表示時に配送であるもの
	Dim xFromHaisoFlag_Eigyosho
	Dim xFromHaisoFlag_Kigyo
	Dim xFromHaisoFlag_Tenpo
	
	''元々の背景色
	Dim xBackClass_ZenKigyo ''背景色
	Dim xBackClass_Eigyosho
	Dim xBackClass_Kigyo
	Dim xBackClass_Tenpo
	Dim xBackClassZEN
	
	''上位があればオーバーライド
	Dim xBackClass_ZenKigyo_over ''背景色
	Dim xBackClass_Eigyosho_over
	Dim xBackClass_Kigyo_over
	Dim xBackClass_Tenpo_over
	Dim xBackClassZEN_over
	
	''javascripでの変更用
	Dim xTDClass_ZenKigyo ''背景色
	Dim xTDClass_Eigyosho
	Dim xTDClass_Kigyo
	Dim xTDClass_Tenpo
	Dim xTDClass_ZEN
	
	
	'最上位データ
	Dim xZenKigyoData_K
	Dim xZenKigyoData_J
	Dim xZenKigyoData_S
    
    Dim xUpdateFlag_ZenKigyo ''updateフラグ
    Dim xUpdateFlag_Eigyosho 
	Dim xUpdateFlag_Kigyo 
	Dim xUpdateFlag_Tenpo
	
	Dim xUpdateFlag_NON_ZEN_TENPO ''全営業所選択時の営業所CD=0を含まないデータのみ利用
	Dim xUpdateFlag_NON_ZEN_KIGYO ''全営業所選択時の営業所CD=0を含まないデータで表示区分=2のときのみ利用
	
	''初期データフラグ
	Dim xStartDataFlag_ZenKigyo
	Dim xStartDataFlag_Eigyosho
	Dim xStartDataFlag_Kigyo
	Dim xStartDataFlag_Tenpo
	
	
	Dim aplngOldEigyoShoCD      ''営業所CD
	Dim aplngOldKigyoCD         ''企業CD
	Dim aplngOldTenpoCD         ''店舗CD
	
	Dim xZenExistClass
	
	''初期データ(存在しない)
	aplngOldEigyoShoCD = 9999999999
	aplngOldKigyoCD    = 9999999999
	aplngOldTenpoCD    = 9999999999

    Dim xYoubiNumber
	
	'POSTされた値を取得
	'JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
On Error Resume Next
	Set objBASP = Server.CreateObject("BASP21")
	apstrLogName = cfRequestToCStr("strLogName")
	xReqYear        = cfRequestToCStr("xYear")
	xReqMonth       = cfRequestToCStr("xMonth")
	xReqDay         = cfRequestToCStr("xDay")
	xReqEigyoshoCD  = Split(cfRequestToCStr("xEigyoshoCD"),",")
	xReqEigyoshoName= cfRequestToCStrWithBASP("xEigyoshoName", objBASP)
	xReqEigyoshoName = Split(xReqEigyoshoName,",")
	xReqKigyoCD     = cfRequestToCLng("xKigyoCD", 0)
	xReqKigyoName   = cfRequestToCStrWithBASP("xKigyoName", objBASP)
	xReqTenpoCD     = Split(cfRequestToCStr("xTenpoCD"),",")
	xReqTenpoName   = cfRequestToCStrWithBASP("xTenpoName", objBASP)
	xReqTenpoName   = Split(xReqTenpoName,",")
	
	if CStr(cfRequestToCStr("xHaisoCD")) = "emptyData" then
	    xReqHaisoCD     = "emptyData"
	else
	    xReqHaisoCD     = cfRequestToCLng("xHaisoCD", 0)
	end if
    
    xReqHaisoName   = cfRequestToCStrWithBASP("xHaisoName", objBASP)
    
    apintSetteiKubun = cfRequestToCLng("xSetting", 1)
    
    apintHyojiKubun  = cfRequestToCLng("xHyojiKubun", 1)
    
    xReqFromSetting = cfRequestToCLng("xFromSetting", 0)
    
    Select Case apintHyojiKubun
        Case 1
            apstrHyojiKubunName = "全て"
        Case 2
            apstrHyojiKubunName = "店舗非表示"
        Case 3
            apstrHyojiKubunName = "企業、店舗非表示"
    End Select
    
    '納品日
    apstrNohinbi      = xReqYear & "/" & xReqMonth & "/" & xReqDay
    apstrNohinbiLabel = xReqYear & "年" & xReqMonth & "月" & xReqDay & "日"
    
    apNohinbiWeekDay = apWeekDayName(Weekday(apstrNohinbi))
    xYoubiNumber = afCreateYoubiNumber(apNohinbiWeekDay) 
    
    apstrSysDateTime = cfRequestToCStr("xNowtime")
    apstrSysDate     = Format(apstrSysDateTime, "YYYY/MM/DD")
    
    apYear	= xReqYear
    apMonth	= xReqMonth
    apDay	= xReqDay
    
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
	' 配送設定取得処理
	'--------------------------------------------------
	If afGetHaisoSetting = False Then
	    Response.End
	End If
	
	if apvalTblCnt = 1 then
	%>
	<table class="settingDisp_table" id="idSettingDispTable">
	    <tr>
		    <td class="cell_header cell_right" style="border-right-style:none;">設定範囲指定</td>
		    <td class="cell_header cell_right" style="border-left-style:none;"><img name="img_Return" class="img_button" alt="戻る" src="<%=G_CON_IMG_BTN_SUB_RETURN%>" style="cursor:pointer;"></td>
		</tr>
    </table>
    <%
    Call asCreateHtml_CreateMessageHtml(MSG_INF007)
    Response.End
    end if
	
	''
	
	Select Case cint(apvalTblData(6,0))
        Case 5
            xZenKigyoData_K = ""
            xBackClassZEN = ""
        Case 0
            xZenKigyoData_K = "休日"
            xBackClassZEN = "cell_field_ZEN"
        Case 1
            xZenKigyoData_K = "追加配送"
            xBackClassZEN = "cell_field_ZEN"
        Case 9
            xZenKigyoData_K = "締時間"
            xBackClassZEN = "cell_field_ZEN"
    End Select
    
    ''受注日
    If ISNULL(apvalTblData(7,0)) = false  and apvalTblData(7,0) <> "" then
    
        apWeekDay = Weekday(apvalTblData(7,0))
        xZenKigyoData_J = Mid(apvalTblData(7,0),1,4) & "年" & Mid(apvalTblData(7,0),6,2) & "月" & Mid(apvalTblData(7,0),9,2) & "日"
        xZenKigyoData_J = xZenKigyoData_J & "(" & apWeekDayName(apWeekDay) & ")"
    Else
        xZenKigyoData_J = ""
    End If
    
    ''締時間
    If ISNULL(apvalTblData(8,0)) = false  and apvalTblData(8,0) <> "" then 
	    xZenKigyoData_S = afGetShimeTimeFormat(Cstr(apvalTblData(8,0)))
	else
	    xZenKigyoData_S = ""
	end if
	
	if apintSetteiKubun = 1 then
	    xSetteiKubunClass = ""
	else
	    xSetteiKubunClass = "class_kensaku_N"
	end if    
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	
	Call asCreateHtml_ajax_kensaku()
	

Sub asCreateHtml_ajax_kensaku()
'レイヤ内HTMLを作成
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
If UBound(xReqEigyoshoName) > 0 and Trim(xReqEigyoshoName(0)) <> "全営業所"Then
    '店舗が複数選択 and 選択無しを含まない
	xstrOtherEigyosho = "　その他" & UBound(xReqEigyoshoName) & "営業所"
End If
%>

<%'▼▼▼ 画面メイン部 ▼▼▼%>
<div id="divAjaxKensaku" align="left" style="margin-left:0px;">
    
	<div id="idDispCondition_t">
	    <% if xReqFromSetting = 0 then %>
	    <table class="settingDisp_table" id="idSettingDispTable">
		    <tr>
			    <td class="cell_header cell_right" style="border-right-style:none;">設定範囲指定</td>
			    <td class="cell_header cell_right" style="border-left-style:none;"><img name="img_Return" class="img_button" alt="戻る" src="<%=G_CON_IMG_BTN_SUB_RETURN%>" style="cursor:pointer;"></td>
			</tr>
	    </table>
	    <% end if %>
	    <%' 条件表示部 %>
	    <div>
	        <table style="width:660px; border:1px #bbbbbb solid;">
                <colgroup>
	                <col width="80px" />
	                <col width="250px" />
	                <col width="100px" />
	                <col width="*" />
	            </colgroup>
	            <tr height="17px">
		            <td class="cell_header2 cell_left">営業所名</td>
		            <td class="cell_field cell_left"><%= xReqEigyoshoName(0) %><%=xstrOtherEigyosho %></td>
		            <td class="cell_header2 cell_left">
		            <% if apintSetteiKubun = 1  then %>
			        日付(納品日)
			        <% else %>
			        受注日
			        <% end if %>
		            </td>
		            <td class="cell_field cell_left"><%=apstrNohinbiLabel%> (<%=apNohinbiWeekDay%>)</td>
		        </tr>
	            <tr height="17px">
		            <td class="cell_header2 cell_left">企業名</td>
		            <td class="cell_field cell_left"><%=xReqKigyoName %></td>
		            <td class="cell_header2 cell_left">配送パターン</td>
		            <td class="cell_field cell_left"><%=xReqHaisoName%></td>
		        </tr>
	            <tr height="17px">
		            <td class="cell_header2 cell_left">店舗名</td>
		            <td class="cell_field cell_left" colspan="3"><%= xReqTenpoName(0) %><%=xstrOtherTenpo%></td>
		        </tr>
	        </table>
	        <input type="hidden" id="idSendNohinBi" value="<%=apstrNohinbi%>" />
	        <input type="hidden" id="idSendNohinBiWeekDay" value="<%=apNohinbiWeekDay%>" />
	        <input type="hidden" id="idHyojiKubun" value="<%=apintHyojiKubun%>" />
	        <input type="hidden" id="idSetteiKubun" value="<%=apintSetteiKubun%>" />
	        <% if Clng(xReqEigyoshoCD(0)) = 0 then %>
	            <input type="hidden" id="idSendEigyoshoCD" value="0" />
	        <% else %>
	            <input type="hidden" id="idSendEigyoshoCD" value="-1" />
	        <% end if %>
	    </div>
	</div><!-- idDispCondition -->
	
	<%'色設定紹介画面 %>
	<br />
	<table style="width:970px">
	<tr>
	    <td>
	        <table>
                <colgroup>
                    <col width="60px" />
                    <col width="10px" />
                    <col width="15px" align="right" />
                    <col width="110px" />
                    <col width="10px" />
                    <col width="15px" align="right" />
                    <col width="110px" />
                    <col width="10px" />
                    <col width="15px" align="right" />
                    <col width="110px" />
                    <col width="10px" />
                    <col width="15px" align="right" />
                    <col width="110px" />
                </colgroup>
                <tr height="17px">
	                <td>【背景色】</td> <td style="border: 1px #000000 solid;" class="cell_field_ZEN"></td><td>：</td> <td>全企業の設定対象</td><td style="border: 1px #000000 solid;" class="cell_field_EI"></td><td>：</td> <td>営業所の設定対象</td> <td style="border: 1px #000000 solid;" class="cell_field_KI"></td><td>：</td>  <td>企業の設定対象</td> <td style="border: 1px #000000 solid;" class="cell_field_TE"></td><td>：</td>  <td>店舗の設定対象</td>
	            </tr>
            </table>
            <table style="margin-top:7px">
                <colgroup>
                    <col width="60px" />
                    <col width="10px" />
                    <col width="15px" align="right" />
                    <col width="110px" />
                    <col width="80px" />
                    <col width="150px" />
                </colgroup>
                <tr height="17px">
	               <td>【ボタン】</td> <td style="border: 1px #000000 solid;" bgcolor="#f0f0f0"></td><td>：</td> <td>対象が未設定</td> <td>その他の色 ：</td>  <td>対象が各ボタンの設定あり</td>
	            </tr>
            </table>
        </td>
        <td align="right">
            <img name="nameUpdateKensakuImg" class="img_button" alt="更新" title="更新" src="<%=G_CON_IMG_BTN_SUB_UPDATE%>" >
        </td>
    </tr>
    </table>
	
	<%' 休日・追加配送・締時間設定部 %>
	<div id="idSettingAll">
	
	<table style="width: 1000px;">
	<tr>
	    <td>
	        <table border="1" style="width: 960px;">
	 
	            <colgroup>
                    <col width="288px" />
                    <col width="392px" />
                    <col width="77px" />
                    <col width="131px" />
                    <col width="70px" />
	            </colgroup>
		        
	            <% if apintHyojiKubun = 1 then %>
	            <%' 表示区分：全て ------------------------------------------------------------------------------ %>
		        <tr>
			        <td class="cell_header cell_center">企業名</td>
			        <td class="cell_header cell_center">店舗名</td>
			        <td class="cell_header cell_center <%=xSetteiKubunClass%>">設定区分</td>
			        <td class="cell_header cell_center <%=xSetteiKubunClass%>">受注日</td>
			        <td class="cell_header cell_center">締時間</td>
		        </tr>
		        <% elseif apintHyojiKubun = 2 then %>
		        <%' 表示区分：店舗非表示 ------------------------------------------------------------------------------ %>
		        <tr>
			        <td class="cell_header cell_center">営業所名</td>
			        <td class="cell_header cell_center">企業名</td>
			        <td class="cell_header cell_center <%=xSetteiKubunClass%>">設定区分</td>
			        <td class="cell_header cell_center <%=xSetteiKubunClass%>">受注日</td>
			        <td class="cell_header cell_center">締時間</td>
		        </tr>
		        <% elseif apintHyojiKubun = 3 then %>
		        <%' 表示区分：企業、店舗非表示 ------------------------------------------------------------------------------ %>
		        <tr>
			        <td class="cell_header cell_center" colspan="2">営業所名</td>
			        <td class="cell_header cell_center <%=xSetteiKubunClass%>">設定区分</td>
			        <td class="cell_header cell_center <%=xSetteiKubunClass%>">受注日</td>
			        <td class="cell_header cell_center">締時間</td>
		        </tr>
		        <% end if %>
	        </table>	    

	<div id="divMeisaiFrame" style="overflow:auto; height:300px;width: 977px;">
	<table id="idSettingTable" border="1" style="width: 960px;">
	    
	    <colgroup>
            <col width="288px" />
            <col width="392px" />
            <col width="77px" />
            <col width="131px" />
            <col width="70px" />
		</colgroup>
		
		<% For xIdx=0 To UBOUND(apvalTblData,2): Do %>
		
		<%
		
		    ''表示時に配送フラグ初期化
		    xFromHaisoFlag_ZenKigyo = 0
	        xFromHaisoFlag_Eigyosho = 0
	        xFromHaisoFlag_Kigyo = 0
	        xFromHaisoFlag_Tenpo = 0
	        
	        ''オーバーライドされる背景色
	        xBackClass_ZenKigyo_over = ""
	        xBackClass_Eigyosho_over = ""
	        xBackClass_Kigyo_over = ""
	        xBackClass_Tenpo_over = ""
	        xBackClassZEN_over = ""


            'xKImg_ZenKigyo  ''休日画像
	        'xTImg_ZenKigyo  ''追加配分画像
	        'xSImg_ZenKigyo  ''締時間画像
	        'xKImg_Eigyosho  ''休日画像
	        'xTImg_Eigyosho  ''追加配分画像
	        'xSImg_Eigyosho  ''締時間画像
	        'xKImg_Kigyo     ''休日画像
	        'xTImg_Kigyo     ''追加配分画像
	        'xSImg_Kigyo     ''締時間画像
	        'xKImg_Tenpo     ''休日画像
	        'xTImg_Tenpo     ''追加配分画像
	        'xSImg_Tenpo     ''締時間画像
            
            ''休日・追加配送・締時間のclassを設定する
            Select Case cint(apvalTblData(6,xIdx))
                Case 5
                    xstrK_ZenKigyo = ""
                    xKclass_ZenKigyo = "class_kensaku_G" ''background:gray;
                    xTclass_ZenKigyo = "class_kensaku_G" ''background:gray;
                    xSclass_ZenKigyo = "class_kensaku_G" ''background:gray;
                    xBackClass_ZenKigyo = ""
                    xKImg_ZenKigyo = G_CON_IMG_ICON_TMF_KYUJITSU_GRAY
                    xTImg_ZenKigyo = G_CON_IMG_ICON_TMF_TUIKAHAISO_GRAY
                    xSImg_ZenKigyo = G_CON_IMG_ICON_TMF_SHIMETIME_GRAY
                Case 0
                    xstrK_ZenKigyo = "休日"
                    xKclass_ZenKigyo = "class_kensaku_K"
                    xTclass_ZenKigyo = "class_kensaku_G" ''background:gray;
                    xSclass_ZenKigyo = "class_kensaku_G" ''background:gray;
                    xBackClass_ZenKigyo = "cell_field_ZEN"
                    xKImg_ZenKigyo = G_CON_IMG_ICON_TMF_KYUJITSU
                    xTImg_ZenKigyo = G_CON_IMG_ICON_TMF_TUIKAHAISO_GRAY
                    xSImg_ZenKigyo = G_CON_IMG_ICON_TMF_SHIMETIME_GRAY
                Case 1
                    xstrK_ZenKigyo = "追加配送"
                    xKclass_ZenKigyo = "class_kensaku_G" ''background:gray;
                    xTclass_ZenKigyo = "class_kensaku_T" 
                    xSclass_ZenKigyo = "class_kensaku_G" ''background:gray;
                    xFromHaisoFlag_ZenKigyo = 1
                    xBackClass_ZenKigyo = "cell_field_ZEN"
                    xKImg_ZenKigyo = G_CON_IMG_ICON_TMF_KYUJITSU_GRAY
                    xTImg_ZenKigyo = G_CON_IMG_ICON_TMF_TUIKAHAISO
                    xSImg_ZenKigyo = G_CON_IMG_ICON_TMF_SHIMETIME_GRAY
                Case 9
                    xstrK_ZenKigyo = "締時間"
                    xKclass_ZenKigyo = "class_kensaku_G" ''background:gray;
                    xTclass_ZenKigyo = "class_kensaku_G" ''background:gray;
                    xSclass_ZenKigyo = "class_kensaku_S"
                    xBackClass_ZenKigyo = "cell_field_ZEN"
                    xKImg_ZenKigyo = G_CON_IMG_ICON_TMF_KYUJITSU_GRAY
                    xTImg_ZenKigyo = G_CON_IMG_ICON_TMF_TUIKAHAISO_GRAY
                    xSImg_ZenKigyo = G_CON_IMG_ICON_TMF_SHIMETIME
            End Select
            
            Select Case cint(apvalTblData(9,xIdx))
                Case 5
                    xstrK_Eigyosho = ""
                    xKclass_Eigyosho = "class_kensaku_G" ''background:gray;
                    xTclass_Eigyosho = "class_kensaku_G" ''background:gray;
                    xSclass_Eigyosho = "class_kensaku_G" ''background:gray;
                    xBackClass_Eigyosho = ""
                    xKImg_Eigyosho = G_CON_IMG_ICON_TMF_KYUJITSU_GRAY
                    xTImg_Eigyosho = G_CON_IMG_ICON_TMF_TUIKAHAISO_GRAY
                    xSImg_Eigyosho = G_CON_IMG_ICON_TMF_SHIMETIME_GRAY
                Case 0
                    xstrK_Eigyosho = "休日"
                    xKclass_Eigyosho = "class_kensaku_K"
                    xTclass_Eigyosho = "class_kensaku_G" ''background:gray;
                    xSclass_Eigyosho = "class_kensaku_G" ''background:gray;
                    xBackClass_Eigyosho = "cell_field_EI"
                    xKImg_Eigyosho = G_CON_IMG_ICON_TMF_KYUJITSU
                    xTImg_Eigyosho = G_CON_IMG_ICON_TMF_TUIKAHAISO_GRAY
                    xSImg_Eigyosho = G_CON_IMG_ICON_TMF_SHIMETIME_GRAY
                Case 1
                    xstrK_Eigyosho = "追加配送"
                    xKclass_Eigyosho = "class_kensaku_G" ''background:gray;
                    xTclass_Eigyosho = "class_kensaku_T" 
                    xSclass_Eigyosho = "class_kensaku_G" ''background:gray;
                    xBackClass_Eigyosho = "cell_field_EI"
                    xKImg_Eigyosho = G_CON_IMG_ICON_TMF_KYUJITSU_GRAY
                    xTImg_Eigyosho = G_CON_IMG_ICON_TMF_TUIKAHAISO
                    xSImg_Eigyosho = G_CON_IMG_ICON_TMF_SHIMETIME_GRAY
                Case 9
                    xstrK_Eigyosho = "締時間"
                    xKclass_Eigyosho = "class_kensaku_G" ''background:gray;
                    xTclass_Eigyosho = "class_kensaku_G" ''background:gray;
                    xSclass_Eigyosho = "class_kensaku_S"
                    xBackClass_Eigyosho = "cell_field_EI"
                    xKImg_Eigyosho = G_CON_IMG_ICON_TMF_KYUJITSU_GRAY
                    xTImg_Eigyosho = G_CON_IMG_ICON_TMF_TUIKAHAISO_GRAY
                    xSImg_Eigyosho = G_CON_IMG_ICON_TMF_SHIMETIME
            End Select
            
            Select Case cint(apvalTblData(12,xIdx))
                Case 5
                    xstrK_Kigyo = ""
                    xKclass_Kigyo = "class_kensaku_G" ''background:gray;
                    xTclass_Kigyo = "class_kensaku_G" ''background:gray;
                    xSclass_Kigyo = "class_kensaku_G" ''background:gray;
                    xBackClass_Kigyo = ""
                    xKImg_Kigyo = G_CON_IMG_ICON_TMF_KYUJITSU_GRAY
                    xTImg_Kigyo = G_CON_IMG_ICON_TMF_TUIKAHAISO_GRAY
                    xSImg_Kigyo = G_CON_IMG_ICON_TMF_SHIMETIME_GRAY
                Case 0
                    xstrK_Kigyo = "休日"
                    xKclass_Kigyo = "class_kensaku_K"
                    xTclass_Kigyo = "class_kensaku_G" ''background:gray;
                    xSclass_Kigyo = "class_kensaku_G" ''background:gray;
                    xBackClass_Kigyo = "cell_field_KI"
                    xKImg_Kigyo = G_CON_IMG_ICON_TMF_KYUJITSU
                    xTImg_Kigyo = G_CON_IMG_ICON_TMF_TUIKAHAISO_GRAY
                    xSImg_Kigyo = G_CON_IMG_ICON_TMF_SHIMETIME_GRAY
                Case 1
                    xstrK_Kigyo = "追加配送"
                    xKclass_Kigyo = "class_kensaku_G" ''background:gray;
                    xTclass_Kigyo = "class_kensaku_T" 
                    xSclass_Kigyo = "class_kensaku_G" ''background:gray;
                    xFromHaisoFlag_Kigyo = 1
                    xBackClass_Kigyo = "cell_field_KI"
                    xKImg_Kigyo = G_CON_IMG_ICON_TMF_KYUJITSU_GRAY
                    xTImg_Kigyo = G_CON_IMG_ICON_TMF_TUIKAHAISO
                    xSImg_Kigyo = G_CON_IMG_ICON_TMF_SHIMETIME_GRAY
                Case 9
                    xstrK_Kigyo = "締時間"
                    xKclass_Kigyo = "class_kensaku_G" ''background:gray;
                    xTclass_Kigyo = "class_kensaku_G" ''background:gray;
                    xSclass_Kigyo = "class_kensaku_S"
                    xBackClass_Kigyo = "cell_field_KI"
                    xKImg_Kigyo = G_CON_IMG_ICON_TMF_KYUJITSU_GRAY
                    xTImg_Kigyo = G_CON_IMG_ICON_TMF_TUIKAHAISO_GRAY
                    xSImg_Kigyo = G_CON_IMG_ICON_TMF_SHIMETIME
            End Select
            
            Select Case cint(apvalTblData(15,xIdx))
                Case 5
                    xstrK_Tenpo = ""
                    xKclass_Tenpo = "class_kensaku_G" ''background:gray;
                    xTclass_Tenpo = "class_kensaku_G" ''background:gray;
                    xSclass_Tenpo = "class_kensaku_G" ''background:gray;
                    xBackClass_Tenpo = ""
                    xKImg_Tenpo = G_CON_IMG_ICON_TMF_KYUJITSU_GRAY
                    xTImg_Tenpo = G_CON_IMG_ICON_TMF_TUIKAHAISO_GRAY
                    xSImg_Tenpo = G_CON_IMG_ICON_TMF_SHIMETIME_GRAY
                Case 0
                    xstrK_Tenpo = "休日"
                    xKclass_Tenpo = "class_kensaku_K"
                    xTclass_Tenpo = "class_kensaku_G" ''background:gray;
                    xSclass_Tenpo = "class_kensaku_G" ''background:gray;
                    xBackClass_Tenpo = "cell_field_TE"
                    xKImg_Tenpo = G_CON_IMG_ICON_TMF_KYUJITSU
                    xTImg_Tenpo = G_CON_IMG_ICON_TMF_TUIKAHAISO_GRAY
                    xSImg_Tenpo = G_CON_IMG_ICON_TMF_SHIMETIME_GRAY
                Case 1
                    xstrK_Tenpo = "追加配送"
                    xKclass_Tenpo = "class_kensaku_G" ''background:gray;
                    xTclass_Tenpo = "class_kensaku_T" 
                    xSclass_Tenpo = "class_kensaku_G" ''background:gray;
                    xFromHaisoFlag_Tenpo = 1
                    xBackClass_Tenpo = "cell_field_TE"
                    xKImg_Tenpo = G_CON_IMG_ICON_TMF_KYUJITSU_GRAY
                    xTImg_Tenpo = G_CON_IMG_ICON_TMF_TUIKAHAISO
                    xSImg_Tenpo = G_CON_IMG_ICON_TMF_SHIMETIME_GRAY
                Case 9
                    xstrK_Tenpo = "締時間"
                    xKclass_Tenpo = "class_kensaku_G" ''background:gray;
                    xTclass_Tenpo = "class_kensaku_G" ''background:gray;
                    xSclass_Tenpo = "class_kensaku_S"
                    xBackClass_Tenpo = "cell_field_TE"
                    xKImg_Tenpo = G_CON_IMG_ICON_TMF_KYUJITSU_GRAY
                    xTImg_Tenpo = G_CON_IMG_ICON_TMF_TUIKAHAISO_GRAY
                    xSImg_Tenpo = G_CON_IMG_ICON_TMF_SHIMETIME
            End Select
            
            ''受注日
            If ISNULL(apvalTblData(7,xIdx)) = false  and apvalTblData(7,xIdx) <> "" then
            
                apWeekDay = Weekday(apvalTblData(7,xIdx))
                xstrJ_ZenKigyo = Mid(apvalTblData(7,xIdx),1,4) & "年" & Mid(apvalTblData(7,xIdx),6,2) & "月" & Mid(apvalTblData(7,xIdx),9,2) & "日"
                xstrJ_ZenKigyo = xstrJ_ZenKigyo & "(" & apWeekDayName(apWeekDay) & ")"
            Else
                xstrJ_ZenKigyo = ""
            End If
            
            If ISNULL(apvalTblData(10,xIdx)) = false  and apvalTblData(10,xIdx) <> "" then
            
                apWeekDay = Weekday(apvalTblData(10,xIdx))
                xstrJ_Eigyosho = Mid(apvalTblData(10,xIdx),1,4) & "年" & Mid(apvalTblData(10,xIdx),6,2) & "月" & Mid(apvalTblData(10,xIdx),9,2) & "日"
                xstrJ_Eigyosho = xstrJ_Eigyosho & "(" & apWeekDayName(apWeekDay) & ")"
            Else
                xstrJ_Eigyosho = ""
            End If
            
            If ISNULL(apvalTblData(13,xIdx)) = false  and apvalTblData(13,xIdx) <> "" then
            
                apWeekDay = Weekday(apvalTblData(13,xIdx))
                xstrJ_Kigyo = Mid(apvalTblData(13,xIdx),1,4) & "年" & Mid(apvalTblData(13,xIdx),6,2) & "月" & Mid(apvalTblData(13,xIdx),9,2) & "日"
                xstrJ_Kigyo = xstrJ_Kigyo & "(" & apWeekDayName(apWeekDay) & ")"
            Else
                xstrJ_Kigyo = ""
            End If
            
            If ISNULL(apvalTblData(16,xIdx)) = false  and apvalTblData(16,xIdx) <> "" then
            
                apWeekDay = Weekday(apvalTblData(16,xIdx))
                xstrJ_Tenpo = Mid(apvalTblData(16,xIdx),1,4) & "年" & Mid(apvalTblData(16,xIdx),6,2) & "月" & Mid(apvalTblData(16,xIdx),9,2) & "日"
                xstrJ_Tenpo = xstrJ_Tenpo & "(" & apWeekDayName(apWeekDay) & ")"
            Else
                xstrJ_Tenpo = ""
            End If
            
            '締時間取得
            If Not ISNULL(apvalTblData(17,xIdx)) Then
                xstrS_Tenpo    = afGetShimeTimeFormat(CStr(apvalTblData(17,xIdx)))
            Else
                xstrS_Tenpo    = apvalTblData(17,xIdx)
            End If
            
            If Not ISNULL(apvalTblData(14,xIdx)) Then
                xstrS_Kigyo    = afGetShimeTimeFormat(CStr(apvalTblData(14,xIdx)))
            Else
                xstrS_Kigyo    = apvalTblData(14,xIdx)
            End If 
            
            If Not ISNULL(apvalTblData(11,xIdx)) Then
                xstrS_Eigyosho    = afGetShimeTimeFormat(CStr(apvalTblData(11,xIdx)))
            Else
                xstrS_Eigyosho    = apvalTblData(11,xIdx)
            End If
            
            If Not ISNULL(apvalTblData(8,xIdx)) Then
                xstrS_ZenKigyo   = afGetShimeTimeFormat(CStr(apvalTblData(8,xIdx)))
            Else
                xstrS_ZenKigyo    = apvalTblData(8,xIdx)
            End If 
            
            
            ''画面選択(配送：締時間)
            Select Case apintSetteiKubun
                Case 1  ''配送
                    xSclass_Tenpo = "class_kensaku_N" ''display:none;
                    xSclass_Kigyo = "class_kensaku_N" ''display:none;
                    xSclass_Eigyosho = "class_kensaku_N" ''display:none;
                    xSclass_ZenKigyo = "class_kensaku_N" ''display:none;
                Case 2  ''締時間
                    xKclass_Tenpo = "class_kensaku_N" ''display:none;
                    xKclass_Kigyo = "class_kensaku_N" ''display:none;
                    xKclass_Eigyosho = "class_kensaku_N" ''display:none;
                    xKclass_ZenKigyo = "class_kensaku_N" ''display:none;
                    xTclass_Tenpo = "class_kensaku_N" ''display:none;
                    xTclass_Kigyo = "class_kensaku_N" ''display:none;
                    xTclass_Eigyosho = "class_kensaku_N" ''display:none;
                    xTclass_ZenKigyo = "class_kensaku_N" ''display:none;
            End Select
            
            ''設定ボタンから起動時
            if xReqFromSetting = 1 then
                ''企業(店舗CD下4桁が0)
                if Mid(xReqTenpoCD(0),1,8) <> "00000000" And Right(xReqTenpoCD(0),4) = "0000" then
                    xKclass_Eigyosho = "class_kensaku_N" ''display:none;
                    xTclass_Eigyosho = "class_kensaku_N" ''display:none;
                    xSclass_Eigyosho = "class_kensaku_N" ''display:none;
                
                ''店舗(店舗CDが全て0ではない)
                elseif Mid(xReqTenpoCD(0),1,8) <> "00000000" And Right(xReqTenpoCD(0),4) <> "0000" then
                    xKclass_Kigyo = "class_kensaku_N" ''display:none;
                    xKclass_Eigyosho = "class_kensaku_N" ''display:none;
                    xKclass_ZenKigyo = "class_kensaku_N" ''display:none;
                    xTclass_Kigyo = "class_kensaku_N" ''display:none;
                    xTclass_Eigyosho = "class_kensaku_N" ''display:none;
                    xTclass_ZenKigyo = "class_kensaku_N" ''display:none;
                    xSclass_Kigyo = "class_kensaku_N" ''display:none;
                    xSclass_Eigyosho = "class_kensaku_N" ''display:none;
                    xSclass_ZenKigyo = "class_kensaku_N" ''display:none;
                end if
                
            end if
            
            '初期でデータがあるかどうか
            if  xstrK_Tenpo <> "" then
                xStartDataFlag_Tenpo = 1
                xUpdateFlag_Tenpo = 1
            else
                xStartDataFlag_Tenpo = 0
                xUpdateFlag_Tenpo = 0
            end if
            
            '初期でデータがあるかどうか
            if  xstrK_Kigyo <> "" then
                xStartDataFlag_Kigyo = 1
                xUpdateFlag_Kigyo = 2
            else
                xStartDataFlag_Kigyo = 0
                xUpdateFlag_Kigyo = 0
            end if
            
            
            '初期でデータがあるかどうか
            if  xstrK_Eigyosho <> "" then
                xStartDataFlag_Eigyosho = 1
                xUpdateFlag_Eigyosho = 3
            else
                xStartDataFlag_Eigyosho = 0
                xUpdateFlag_Eigyosho = 0
            end if
            
            xUpdateFlag_NON_ZEN_TENPO = 0 ''初期化
            xUpdateFlag_NON_ZEN_KIGYO = 0 ''初期化
            
            ''##### 02/24追記
		    ''検索条件で全営業所選択時は全データを全営業所扱いにする
		    If Clng(xReqEigyoshoCD(0)) = 0 then
		       

	            ''全営業所企業があるとき
	            if Clng(apvalTblData(6,xIdx)) <> 5 then
	                '各営業所全企業,各営業所企業がないとき　　''2-27 if
	                if Clng(apvalTblData(9,xIdx)) <> 5 then
	                elseif Clng(apvalTblData(12,xIdx)) <> 5 then
	                else
	                xKImg_Kigyo = xKImg_ZenKigyo
                    xTImg_Kigyo = xTImg_ZenKigyo
                    xSImg_Kigyo = xSImg_ZenKigyo
                    xKclass_Kigyo = xKclass_ZenKigyo
                    xTclass_Kigyo = xTclass_ZenKigyo
                    xSclass_Kigyo = xSclass_ZenKigyo
                    
	                xStartDataFlag_Eigyosho = 1
	                xUpdateFlag_Eigyosho = 4  
	                ''apvalTblData(12,xIdx)のデータ
	                xstrK_Eigyosho = xstrK_ZenKigyo
                    xstrJ_Eigyosho = xstrJ_ZenKigyo
                    xstrS_Eigyosho = xstrS_ZenKigyo
                    xBackClass_Eigyosho = "cell_field_KI"
                    xBackClass_Kigyo = "cell_field_KI"
                    
                    xUpdateFlag_NON_ZEN_TENPO = xUpdateFlag_Eigyosho
                    xUpdateFlag_NON_ZEN_KIGYO = xUpdateFlag_Eigyosho
                    end if
	            End if
	            
	            ''企業CDが変わった直後に営業所CD<>のとき(各営業所企業・各営業所全企業のどちらかがあるとき)
	            If aplngOldKigyoCD <> Clng(apvalTblData(2,xIdx)) And Clng(apvalTblData(0,xIdx)) <> 0 And (Clng(apvalTblData(9,xIdx)) <> 5 Or Clng(apvalTblData(12,xIdx)) <> 5) then
	                xStartDataFlag_Eigyosho = 1
	                xUpdateFlag_Eigyosho = 4
	                xUpdateFlag_NON_ZEN_KIGYO = 4
	                
	                ''表示区分=2のとき(店舗非表示)
	                If apintHyojiKubun = 2 then
	                    xUpdateFlag_Kigyo = 4
	                    xBackClass_Eigyosho = "cell_field_KI"
	                    xstrK_Kigyo = xstrK_ZenKigyo
                        xstrJ_Kigyo = xstrJ_ZenKigyo
                        xstrS_Kigyo = xstrS_ZenKigyo
                        xstrJ_KigyoLabel = xstrJ_ZenKigyoLabel
                        xstrS_KigyoLabel = xstrS_ZenKigyoLabel
	                end if
	            
	                xKImg_Kigyo = xKImg_ZenKigyo
                    xTImg_Kigyo = xTImg_ZenKigyo
                    xSImg_Kigyo = xSImg_ZenKigyo
                    xKclass_Kigyo = xKclass_ZenKigyo
                    xTclass_Kigyo = xTclass_ZenKigyo
                    xSclass_Kigyo = xSclass_ZenKigyo
                    ''各営業所全企業時
                    if apintHyojiKubun = 1 and Clng(apvalTblData(9,xIdx)) <> 5 then
                        xBackClass_Kigyo = "cell_field_EI"
                        xBackClass_Eigyosho = "cell_field_EI"
                    end if
                    
                    ''全営業所企業時
                    if apintHyojiKubun = 1 and Clng(apvalTblData(6,xIdx)) <> 5 then
                        xBackClass_Kigyo = "cell_field_KI"
                        ''各営業所全企業時
                        if apintHyojiKubun = 1 and Clng(apvalTblData(9,xIdx)) <> 5 then
                            xBackClass_Kigyo = "cell_field_KI cell_field_EI"
                        end if
                    end if
                    
                    ''表示区分=2のとき
                    if apintHyojiKubun = 2 and Clng(apvalTblData(9,xIdx)) <> 5 then
                        xBackClass_Kigyo = ""
                        xUpdateFlag_Kigyo = 0
                        xUpdateFlag_Eigyosho = 0
                    end if
                    
                    if apintHyojiKubun = 2 and Clng(apvalTblData(6,xIdx)) <> 5 then
                        xBackClass_Kigyo = "cell_field_KI"
                        xBackClass_Kigyo_over = "cell_field_KI"
                        xUpdateFlag_Kigyo = 4
                    end if
                    
                    xUpdateFlag_NON_ZEN_TENPO = 3   ''この条件のときのみ値を格納
                
                'end if
	            ''各営業所全企業データがあるとき
	            elseIf Clng(apvalTblData(9,xIdx)) <> 5 then 
	                
	                 ''2-27 if(各営業所企業が無いときのみ)
	                if Clng(apvalTblData(12,xIdx)) = 5 then
	                xStartDataFlag_Eigyosho = 1
	                xUpdateFlag_Eigyosho = 3
	                xBackClass_Eigyosho = "cell_field_EI"
                    xBackClass_Kigyo = "cell_field_EI"
                    
                    xUpdateFlag_NON_ZEN_TENPO = xUpdateFlag_Tenpo
                    xUpdateFlag_NON_ZEN_KIGYO = xUpdateFlag_Tenpo
                    end if
                
                end if
                
	            
	            ''店舗データがあるとき
		        If Clng(apvalTblData(15,xIdx)) <> 5 then
	                xUpdateFlag_NON_ZEN_TENPO = 1
	            end if
	            
		    else
		        ''各営業所企業時
                if apintHyojiKubun = 1 and Clng(apvalTblData(12,xIdx)) <> 5 then
                    ''店舗データがないとき
	                If Clng(apvalTblData(15,xIdx)) = 5 then
                        xUpdateFlag_NON_ZEN_TENPO = 2
                    else
                        xUpdateFlag_NON_ZEN_TENPO = 1
                    end if
                ''各営業所全企業選択時
                elseif apintHyojiKubun = 1 and Clng(apvalTblData(9,xIdx)) <> 5 then
                    ''店舗データがないとき
	                If Clng(apvalTblData(15,xIdx)) = 5 then
                        xUpdateFlag_NON_ZEN_TENPO = 3
                    else
                        xUpdateFlag_NON_ZEN_TENPO = 1
                    end if
                else
                    xUpdateFlag_NON_ZEN_TENPO = xUpdateFlag_Tenpo
                end if
		    end if
		    
		    '初期でデータがあるかどうか
            if  xstrK_ZenKigyo <> "" then
                xStartDataFlag_ZenKigyo = 1
                xUpdateFlag_ZenKigyo = 5
            else
               xStartDataFlag_ZenKigyo = 0
               xUpdateFlag_ZenKigyo = 0
            end if
            
            if Clng(apvalTblData(0,xIdx)) = 0 And Clng(apvalTblData(6,xIdx)) <> 5 then
                xKclass_Kigyo = xKclass_ZenKigyo
                xTclass_Kigyo = xTclass_ZenKigyo
                xSclass_Kigyo = xSclass_ZenKigyo
                xstrK_Kigyo = xstrK_ZenKigyo
                xstrJ_Kigyo = xstrJ_ZenKigyo
                xstrS_Kigyo = xstrS_ZenKigyo
                xKImg_Kigyo = xKImg_ZenKigyo
                xTImg_Kigyo = xTImg_ZenKigyo
                xSImg_Kigyo = xSImg_ZenKigyo
                xStartDataFlag_Kigyo = xStartDataFlag_ZenKigyo
                xBackClass_Kigyo = "cell_field_KI"
            end if
            

            ''データ無しの状態で上位データがある際には上位データを表示
            if xUpdateFlag_Tenpo = 0 then
                
                if xUpdateFlag_Kigyo <> 0 then
                    xstrK_Tenpo = xstrK_Kigyo
                    xstrJ_Tenpo = xstrJ_Kigyo
                    xstrS_Tenpo = xstrS_Kigyo
                    xUpdateFlag_Tenpo = xUpdateFlag_Kigyo
                    xBackClass_Tenpo_over = xBackClass_Kigyo
                else
                
                    if xUpdateFlag_Eigyosho <> 0 then
                        xstrK_Tenpo = xstrK_Eigyosho
                        xstrJ_Tenpo = xstrJ_Eigyosho
                        xstrS_Tenpo = xstrS_Eigyosho
                        xUpdateFlag_Tenpo = xUpdateFlag_Eigyosho
                        xBackClass_Tenpo_over = xBackClass_Eigyosho
                    else
                    
                        ''全営業所選択時のみ
                        If Clng(xReqEigyoshoCD(0)) = 0 then
                            if xZenKigyoData_K <> "" then
                                xstrK_Tenpo = xZenKigyoData_K
                                xstrJ_Tenpo = xZenKigyoData_J
                                xstrS_Tenpo = xZenKigyoData_S
                                xUpdateFlag_Tenpo    = 5
                                xUpdateFlag_NON_ZEN_TENPO = 5
                                xBackClass_Tenpo_over = xBackClassZEN
                            end if
                        end if
                        
                    end if
                
                end if
            else
                xBackClass_Tenpo_over = xBackClass_Tenpo
            end if
            
            ''データ無しの状態で上位データがある際には上位データを表示
                
            if xUpdateFlag_Kigyo = 0 then
                
                if xUpdateFlag_Eigyosho <> 0 then
                    
                    xstrK_Kigyo = xstrK_Eigyosho
                    xstrJ_Kigyo = xstrJ_Eigyosho
                    xstrS_Kigyo = xstrS_Eigyosho
            
                    xUpdateFlag_Kigyo = xUpdateFlag_Eigyosho
                    xBackClass_Kigyo_over = xBackClass_Eigyosho
                else
                
                    ''全営業所選択時のみ
                    If Clng(xReqEigyoshoCD(0)) = 0 then
                        ''表示区分=2のとき(店舗非表示)
                        If apintHyojiKubun = 2 then 
                            if xZenKigyoData_K <> "" then
                                xstrK_Kigyo = xZenKigyoData_K
                                xstrJ_Kigyo = xZenKigyoData_J
                                xstrS_Kigyo = xZenKigyoData_S
                                xUpdateFlag_Kigyo    = 5
                                xUpdateFlag_NON_ZEN_KIGYO = 5
                                xBackClass_Kigyo_over = xBackClassZEN
                            end if
                        end if
                    end if
                    
                end if
            else
                xBackClass_Kigyo_over = xBackClass_Kigyo
            end if
            
            
            ''データ無しの状態で上位データがある際には上位データを表示
                
           
            if xUpdateFlag_Eigyosho = 0 then
            
                ''全営業所選択時のみ
                If Clng(xReqEigyoshoCD(0)) = 0 then
                    ''表示区分=2のとき(店舗非表示)
                    If apintHyojiKubun = 2 then 
                        if xZenKigyoData_K <> "" then
                            xstrK_Eigyosho = xZenKigyoData_K
                            xstrJ_Eigyosho = xZenKigyoData_J
                            xstrS_Eigyosho = xZenKigyoData_S
                            xBackClass_Eigyosho_over = xBackClassZEN
                        end if
                    end if
                end if
               
            else
                xBackClass_Eigyosho_over = xBackClass_Eigyosho
            end if

            
            if xstrK_ZenKigyo = "休日" then
                xstrJ_ZenKigyoLabel = ""
                xstrS_ZenKigyoLabel = ""
            else
                xstrJ_ZenKigyoLabel = xstrJ_ZenKigyo
                xstrS_ZenKigyoLabel = xstrS_ZenKigyo
            end if
            
            if xstrK_Eigyosho = "休日" then
                xstrJ_EigyoshoLabel = ""
                xstrS_EigyoshoLabel = ""
            else
                xstrJ_EigyoshoLabel = xstrJ_Eigyosho
                xstrS_EigyoshoLabel = xstrS_Eigyosho
            end if
            
            if xstrK_Kigyo = "休日" then
                xstrJ_KigyoLabel = ""
                xstrS_KigyoLabel = ""
            else
                xstrJ_KigyoLabel = xstrJ_Kigyo
                xstrS_KigyoLabel = xstrS_Kigyo
            end if
            
            if xstrK_Tenpo = "休日" then
                xstrJ_TenpoLabel = ""
                xstrS_TenpoLabel = ""
            else
                xstrJ_TenpoLabel = xstrJ_Tenpo
                xstrS_TenpoLabel = xstrS_Tenpo
            end if
            
            
            if xReqEigyoshoCD(0) = 0 And xReqKigyoCD = 0 then 
                xZenExistClass = "exist_class"
            else
                xZenExistClass = "none_class"
            end if
            
            
            ''##### 02/24追記

		    If Clng(xReqEigyoshoCD(0)) = 0 then
		    
		        '2/25追記
                '各営業所企業データがあるとき
                If Clng(apvalTblData(12,xIdx)) <> 5 then
                    
                    xstrK_KakuKigyo = xstrK_Kigyo         ''休日区分
                    xstrJ_KakuKigyo = xstrJ_Kigyo         ''受注日
                    xstrS_KakuKigyo = xstrS_Kigyo         ''締時間
                    xKclass_KakuKigyo = xKclass_Kigyo     ''休日class
                    xTclass_KakuKigyo = xTclass_Kigyo     ''追加配分class
                    xSclass_KakuKigyo = xSclass_Kigyo     ''締時間class
                    
                    xUpdate_KakuKigyo = xUpdateFlag_Kigyo
                    
                    xstrJ_KakuKigyoLabel = xstrJ_KigyoLabel
                    xstrS_KakuKigyoLabel = xstrS_KigyoLabel
                else
                    xUpdate_KakuKigyo = 0
                    xstrK_KakuKigyo = ""
                    xstrJ_KakuKigyoLabel = ""
                    xstrS_KakuKigyoLabel = ""
                end if
                
                '2/25追記
                '各営業所全企業データがあるとき
                If Clng(apvalTblData(9,xIdx)) <> 5 then
                    
                    xstrK_KakuEigyoSho = xstrK_Eigyosho         ''休日区分
                    xstrJ_KakuEigyoSho = xstrJ_Eigyosho         ''受注日
                    xstrS_KakuEigyoSho = xstrS_Eigyosho         ''締時間
                    xKclass_KakuEigyoSho = xKclass_Eigyosho     ''休日class
                    xTclass_KakuEigyoSho = xTclass_Eigyosho     ''追加配分class
                    xSclass_KakuEigyoSho = xSclass_Eigyosho     ''締時間class
                    
                    xUpdate_KakuEigyoSho = xUpdateFlag_Eigyosho
                    
                    xstrJ_KakuEigyoShoLabel = xstrJ_EigyoShoLabel
                    xstrS_KakuEigyoShoLabel = xstrS_EigyoShoLabel
                else
                    xUpdate_KakuEigyoSho = 0
                    xstrK_KakuEigyoSho = ""
                    xstrJ_KakuEigyoShoLabel = ""
                    xstrS_KakuEigyoShoLabel = ""
                end if
            End if
            
            '#################################################
            ' 2/25 上位・下位データﾁｪｯｸ処理追加
            '#################################################
            
            ''検索条件で全営業所選択時は全データを全営業所扱いにする
		    If Clng(xReqEigyoshoCD(0)) = 0 then
                ''企業CDが変わった直後に営業所CD<>のとき(各営業所企業・各営業所全企業のどちらかがあるとき)
	            If aplngOldKigyoCD <> Clng(apvalTblData(2,xIdx)) And Clng(apvalTblData(0,xIdx)) <> 0 And (Clng(apvalTblData(9,xIdx)) <> 5 Or Clng(apvalTblData(12,xIdx)) <> 5) then
    	            
    	            
                    ''全営業所企業時
                    if apintHyojiKubun = 1 and Clng(apvalTblData(6,xIdx)) <> 5 then
                        ''店舗データがないとき
		                If Clng(apvalTblData(15,xIdx)) = 5 then
	                        xUpdateFlag_NON_ZEN_TENPO = 2
	                    end if
                        xUpdateFlag_Kigyo = 4
                    end if

	            end if
	        end if
            
            xstrZenEigyoKigyo = ""
            xstrZenEigyoKigyo_Val = ""
            xstrKakuEigyoZenKigyo = ""
            xstrKakuEigyoZenKigyo_Val = ""
            xstrKakuEigyoKakuKigyo = ""
            xstrKakuEigyoKakuKigyo_Val = ""
            
            ''企業CD<>0、企業CDが異なるとき
            If Clng(apvalTblData(2,xIdx)) <> 0 _
               AND aplngOldKigyoCD <> Clng(apvalTblData(2,xIdx)) then
                
                ''【全営業所企業】
                select case Clng(apvalTblData(6,xIdx))
                    case 0
                        xstrZenEigyoKigyo = "hidZenEigyoKigyo" & "-0-" & apvalTblData(2,xIdx)
                        xstrZenEigyoKigyo_Val = "休日"
                    case 1
                        xstrZenEigyoKigyo = "hidZenEigyoKigyo" & "-0-" & apvalTblData(2,xIdx)
                        xstrZenEigyoKigyo_Val = "追加配送"
                    case 5
                        xstrZenEigyoKigyo = "hidZenEigyoKigyo" & "-0-" & apvalTblData(2,xIdx)
                        xstrZenEigyoKigyo_Val = "無"
                end select
                    
            end if
            
            ''営業所<>0、営業所が異なるとき
            If Clng(apvalTblData(0,xIdx)) <> 0 _
               AND aplngOldEigyoShoCD <> Clng(apvalTblData(0,xIdx)) then
                
                ''【各営業所全企業】
                select case Clng(apvalTblData(9,xIdx))
                    case 0
                        xstrKakuEigyoZenKigyo = "hidKakuEigyoZenKigyo" & "-" & apvalTblData(0,xIdx) & "-0"
                        xstrKakuEigyoZenKigyo_Val = "休日"
                    case 1
                        xstrKakuEigyoZenKigyo = "hidKakuEigyoZenKigyo" & "-" & apvalTblData(0,xIdx) & "-0"
                        xstrKakuEigyoZenKigyo_Val = "追加配送"
                    case 5
                        xstrKakuEigyoZenKigyo = "hidKakuEigyoZenKigyo" & "-" & apvalTblData(0,xIdx) & "-0"
                        xstrKakuEigyoZenKigyo_Val = "無"
                end select
                    
            end if
            
            ''営業所・企業共に0ではなく、企業CD・営業所のどちからが異なるとき(営業所<>0)
            If Clng(xReqEigyoshoCD(0)) <> 0 _
               AND Clng(apvalTblData(0,xIdx)) <> 0 _
                  AND ( aplngOldKigyoCD <> Clng(apvalTblData(2,xIdx))  _
                      OR (aplngOldKigyoCD = Clng(apvalTblData(2,xIdx)) AND aplngOldEigyoShoCD <> Clng(apvalTblData(0,xIdx)))  _
                      ) _
                     AND Clng(apvalTblData(2,xIdx)) <> 0 then
                
                ''【各営業所企業】
                select case Clng(apvalTblData(12,xIdx))
                    case 0
                        xstrKakuEigyoKakuKigyo = "hidKakuEigyoKakuKigyo" & "-" & apvalTblData(0,xIdx) & "-" & apvalTblData(2,xIdx)
                        xstrKakuEigyoKakuKigyo_Val = "休日"
                    case 1
                        xstrKakuEigyoKakuKigyo = "hidKakuEigyoKakuKigyo" & "-" & apvalTblData(0,xIdx) & "-" & apvalTblData(2,xIdx)
                        xstrKakuEigyoKakuKigyo_Val = "追加配送"
                    case 5
                        xstrKakuEigyoKakuKigyo = "hidKakuEigyoKakuKigyo" & "-" & apvalTblData(0,xIdx) & "-" & apvalTblData(2,xIdx)
                        xstrKakuEigyoKakuKigyo_Val = "無"
                end select
            '(営業所=0)
            ElseIf Clng(xReqEigyoshoCD(0)) = 0 _
                AND aplngOldTenpoCD <> Clng(apvalTblData(4,xIdx)) then
                ''店舗CDごとに出力するので店舗CDも含める
                ''【各営業所企業】
                select case Clng(apvalTblData(12,xIdx))
                    case 0
                        xstrKakuEigyoKakuKigyo = "hidKakuEigyoKakuKigyo" & "-" & apvalTblData(0,xIdx) & "-" & apvalTblData(2,xIdx) & "-" & apvalTblData(4,xIdx)
                        xstrKakuEigyoKakuKigyo_Val = "休日"   
                    case 1
                        xstrKakuEigyoKakuKigyo = "hidKakuEigyoKakuKigyo" & "-" & apvalTblData(0,xIdx) & "-" & apvalTblData(2,xIdx) & "-" & apvalTblData(4,xIdx)
                        xstrKakuEigyoKakuKigyo_Val = "追加配送"
                    case 5
                        xstrKakuEigyoKakuKigyo = "hidKakuEigyoKakuKigyo" & "-" & apvalTblData(0,xIdx) & "-" & apvalTblData(2,xIdx) & "-" & apvalTblData(4,xIdx)
                        xstrKakuEigyoKakuKigyo_Val = "無"
                end select
            
            end if
                
            
            %>
            
            <%'hidden項目 %>
            <% ''企業CD<>0、企業CDが異なるとき
                If Clng(apvalTblData(2,xIdx)) <> 0 _
                   AND aplngOldKigyoCD <> Clng(apvalTblData(2,xIdx)) then %>
            <input type="hidden" id="<%=xstrZenEigyoKigyo %>" name="hidZenEigyoKigyo" value="<%=xstrZenEigyoKigyo_Val %>" />

		    <% end if %>
		    <% ''営業所<>0、営業所が異なるとき
                If Clng(apvalTblData(0,xIdx)) <> 0 _
                   AND aplngOldEigyoShoCD <> Clng(apvalTblData(0,xIdx)) then %>
		    <input type="hidden" id="<%=xstrKakuEigyoZenKigyo %>" name="hidKakuEigyoZenKigyo" value="<%=xstrKakuEigyoZenKigyo_Val %>" />

		    <% end if %>
		    <% ''営業所・企業共に0ではなく、企業CD・営業所のどちらかが異なるとき(営業所<>0)
                If Clng(xReqEigyoshoCD(0)) <> 0 _
                   AND Clng(apvalTblData(0,xIdx)) <> 0 _
                      AND ( aplngOldKigyoCD <> Clng(apvalTblData(2,xIdx))  _
                          OR (aplngOldKigyoCD = Clng(apvalTblData(2,xIdx)) AND aplngOldEigyoShoCD <> Clng(apvalTblData(0,xIdx)))  _
                          ) _
                         AND Clng(apvalTblData(2,xIdx)) <> 0 then %>
		    <input type="hidden" id="<%=xstrKakuEigyoKakuKigyo %>" name="hidKakuEigyoKakuKigyo" value="<%=xstrKakuEigyoKakuKigyo_Val %>" />
            <%  ''営業所=0
                ElseIf Clng(xReqEigyoshoCD(0)) = 0 _
                    AND aplngOldTenpoCD <> Clng(apvalTblData(4,xIdx)) then
            %>
            <input type="hidden" id="<%=xstrKakuEigyoKakuKigyo %>" name="hidKakuEigyoKakuKigyo" value="<%=xstrKakuEigyoKakuKigyo_Val %>" />
		    <% end if %>
            
            
            <%
            ''##### 02/24追記
		    ''検索条件で全営業所選択時は全データを全営業所扱いにする
		    If Clng(xReqEigyoshoCD(0)) = 0 then
		        apvalTblData(0,xIdx) = 0
		    end if
		    
            
            'Rev 13.11.21 idを取得する
            xSettingID = Cstr(apvalTblData(0,xIdx)) & "-" & Cstr(apvalTblData(2,xIdx)) & "-" & Cstr(apvalTblData(4,xIdx))   '営業所CD-企業CD-店舗CD
            xSettingKigyoID = Cstr(apvalTblData(0,xIdx)) & "-" & Cstr(apvalTblData(2,xIdx)) & "-0"   '営業所CD-企業CD-店舗CD(0)
            xSettingEigyoID = Cstr(apvalTblData(0,xIdx)) & "-0-0"   '営業所CD-企業CD(0)-店舗CD(0)
            xSettingZenKigyoID = "0-0-0"   '営業所CD(0)-企業CD(0)-店舗CD(0)
            
            xSettingTenpoID = Cstr(apvalTblData(0,xIdx)) & "-" & Cstr(apvalTblData(2,xIdx))     '営業所CD-企業CD
            
            ''td用背景class
            xTDClass_ZenKigyo = " td-" & xSettingZenKigyoID
            xTDClass_Eigyosho = " td-" & xSettingEigyoID
            xTDClass_Kigyo = " td-" & xSettingKigyoID
            xTDClass_Tenpo = " td-" & xSettingID
            
            'id設定
            ''受注日
            
            '全営業所全企業 & 全営業所企業
            '6 全営業所企業(休日区分)
            '7 全営業所企業(受注日)
            '8 全営業所企業(締時間)
            '営業所
            '9 営業所全企業(休日区分)
            '10 営業所全企業(受注日)
            '11 営業所全企業(締時間)
            '営業所企業(企業+(店舗)と考えてもよい)
            '12 営業所企業(休日区分)
            '13 営業所企業(受注日)
            '14 営業所企業(締時間)
            '店舗
            '15 店舗(休日区分)
            '16 店舗(受注日)
            '17 店舗(締時間)
            
            xSettingZenKigyoID = xSettingZenKigyoID  & "-" & "99999999"     '9999/99/99想定
            
            xSettingEigyoID = xSettingEigyoID  & "-" & "99999999"     '9999/99/99想定
            
            If ISNULL(apvalTblData(13,xIdx)) = false  and apvalTblData(13,xIdx) <> "" then
                xSettingKigyoID = xSettingKigyoID   & "-" & Mid(apvalTblData(13,xIdx),1,4) & Mid(apvalTblData(13,xIdx),6,2) & Mid(apvalTblData(13,xIdx),9,2)
            else
                xSettingKigyoID = xSettingKigyoID  & "-" & "99999999"     '9999/99/99想定
            end if
            
            If ISNULL(apvalTblData(16,xIdx)) = false  and apvalTblData(16,xIdx) <> "" then
                xSettingID = xSettingID  & "-" & Mid(apvalTblData(16,xIdx),1,4) & Mid(apvalTblData(16,xIdx),6,2) & Mid(apvalTblData(16,xIdx),9,2)
            else
                xSettingID = xSettingID  & "-" & "99999999"     '9999/99/99想定
            end if
        
        ''
        Dim xBackClass
                        
        %>
        
        <%' テーブル出力 ------------------------------------------------------------------------------ %>
        
        <% 
            '擬似Continue処理
            If apintHyojiKubun = 3 _
                AND aplngOldEigyoShoCD = Clng(apvalTblData(0,xIdx)) Then Exit Do
        
        %>
        
        <% 
            '擬似Continue処理
            If apintHyojiKubun = 2 _
                AND aplngOldEigyoShoCD = Clng(apvalTblData(0,xIdx)) _
                AND aplngOldKigyoCD = Clng(apvalTblData(2,xIdx)) then Exit Do
        %>
        
        <% 
            '擬似Continue処理
            If apintHyojiKubun = 1 _
                AND aplngOldEigyoShoCD = Clng(apvalTblData(0,xIdx)) _
                AND aplngOldKigyoCD = Clng(apvalTblData(2,xIdx)) _
                AND aplngOldTenpoCD = Clng(apvalTblData(4,xIdx)) then Exit Do
        %>
        
        
        
        <%'営業所略称%>
        <% if aplngOldEigyoShoCD <> Clng(apvalTblData(0,xIdx)) then %>
            
            <%'全営業所(文字列) %>
            <% if Clng(xIdx) = 0 And xReqEigyoshoCD(0) = 0 then %>
                <tr>
			        <td colspan="5" class="cell_field_orange" style="text-align:left; padding-top:5px; padding-left:162px;">
				        <%=apvalTblData(1,xIdx) %>
		            </td>  	
		        </tr>
		    <% end if %>
		    
		    <%'営業所 %>
		    <% if Clng(apvalTblData(0,xIdx)) <> 0 then %>
		        <% 
                    If xBackClass_Eigyosho <> "" then
                
                        If xKclass_Eigyosho <> "class_kensaku_G" Then
                            xcountEigyoshoK = 1   ''企業数
                        End if
                        
                        If xTclass_Eigyosho <> "class_kensaku_G" Then
                            xcountEigyoshoT = 1   ''企業数
                        End if
                    
                    End If
                %>
		        <% If xReqEigyoshoCD(0) <> 0 then %>
		            <tr>
			            <td colspan="2" class="<%=xBackClass_Eigyosho%> <%=xTDClass_Eigyosho %>">
			                <% if ( xReqKigyoCD = 0 And Clng(Right(xReqTenpoCD(0),4)) = 0) Or apintHyojiKubun = 3 then ''企業選択時(店舗選択時も含む)は営業所のボタンを表示しない %>
				            <img src="<%=xKImg_Eigyosho%>" id="idKensaku-<%=xSettingEigyoID%>-10" class="img_button <%=xKclass_Eigyosho%>" name="Kyuuzitu" style="cursor:pointer; vertical-align: middle;" onclick="asSetLayerDisplay(this);" />
				            <img src="<%=xTImg_Eigyosho%>" id="idKensaku-<%=xSettingEigyoID%>-11" class="img_button <%=xTclass_Eigyosho%>" name="Haisou" style="cursor:pointer; vertical-align: middle;" onclick="asSetLayerDisplay(this);" />
				            <img src="<%=xSImg_Eigyosho%>" id="idKensaku-<%=xSettingEigyoID%>-12" class="img_button <%=xSclass_Eigyosho%>" name="Shime" style="cursor:pointer; vertical-align: middle;" onclick="asSetLayerDisplay(this);" />
				            <% end if %>
				            &nbsp;&nbsp;<%=apvalTblData(1,xIdx) %>
		                </td>
			            <td class="cell_center <%=xSetteiKubunClass%> ZEN_Q <%=xBackClass_Eigyosho_over%>" id="idKensaku-<%=xSettingEigyoID%>-13" name="idKensaku-<%=xSettingEigyoID%>-13" value="<%=xUpdateFlag_Eigyosho%>"><%=xstrK_Eigyosho%></td>
			            <td class="cell_center <%=xSetteiKubunClass%> ZEN_T <%=xBackClass_Eigyosho_over%>" id="idKensaku-<%=xSettingEigyoID%>-14" name="idKensaku-<%=xSettingEigyoID%>-14" value="<%=xUpdateFlag_Eigyosho%>"><%=xstrJ_EigyoshoLabel%></td>
			            <td class="cell_center ZEN_S <%=xBackClass_Eigyosho_over%>" id="idKensaku-<%=xSettingEigyoID%>-15" name="idKensaku-<%=xSettingEigyoID%>-15" value="<%=xUpdateFlag_Eigyosho%>"><%=xstrS_EigyoshoLabel%></td>
			            <input type="hidden" id="idKensakuUpdate-<%=xSettingEigyoID%>-EigyoshoCD" value="<%=apvalTblData(0,xIdx) %>" />
			            <input type="hidden" id="idKensakuUpdate-<%=xSettingEigyoID%>-KigyoCD" value="0" />
			            <input type="hidden" id="idKensakuUpdate-<%=xSettingEigyoID%>-TenpoCD" value="0" />
			            <input type="hidden" id="idKensakuUpdate-<%=xSettingEigyoID%>-JuchuDate" value="<%=xstrJ_Eigyosho%>" />
			            <input type="hidden" id="idKensakuUpdate-<%=xSettingEigyoID%>-ShimeTime" value="<%=xstrS_Eigyosho%>" />

			            <input type="hidden" id="idKensakuUpdate-<%=xSettingEigyoID%>-base" value="eigyoFlag" />

			            <input type="hidden" id="idKensakuUpdate-<%=xSettingEigyoID%>-QKubun" value="<%=xstrK_Eigyosho%>" />
			            <input type="hidden" id="idKensakuUpdate-<%=xSettingEigyoID%>-UpdateFlag" value="<%=xUpdateFlag_Eigyosho%>" />
			            <input type="hidden" id="idKensakuUpdate-<%=xSettingEigyoID%>-DataSendFlag" value="<%=xStartDataFlag_Eigyosho%>" />
			            <input type="hidden" id="idKensakuUpdate-<%=xSettingEigyoID%>-FromHaisoFlag" value="<%=xFromHaisoFlag_Tenpo%>" />
			            <%'複数日数同時に休日設定用 %>
			            <input type="hidden" id="idKensaku-<%=xSettingEigyoID%>-DateNumEigyo" value="1" />
            	
		            </tr>
		        <% end if %>
		    <% end if %>
		<% 
		    if xReqEigyoshoCD(0) <> 0 then
		        aplngOldKigyoCD = 9999999999 ''営業所略称表示直後は企業名称を表示するため 
		    end if
		%>
        
        <% end if %>
        
        
        <% if aplngOldKigyoCD <> Clng(apvalTblData(2,xIdx)) then %>
            <% if apintHyojiKubun = 1 then %>
             
                <% if Clng(apvalTblData(2,xIdx)) = 0 then %>
                    <%'全企業 %>
                    <% if (xReqEigyoshoCD(0) = 0 and xReqKigyoCD = 0 ) And Clng(Right(xReqTenpoCD(0),4)) = 0 Then %><%'全営業所・全企業選択時のみ出力%>
                        <tr>
			                <td colspan="2" class="<%=xBackClass_ZenKigyo%> <%=xTDClass_ZenKigyo %>">
				                <img src="<%=xKImg_ZenKigyo%>" id="idKensaku-<%=xSettingZenKigyoID%>-16" class="<%=xKclass_ZenKigyo%>"  name="Kyuuzitu" style="cursor:pointer; vertical-align: middle;" onclick="asSetLayerDisplay(this);" />
				                <img src="<%=xTImg_ZenKigyo%>" id="idKensaku-<%=xSettingZenKigyoID%>-17" class="<%=xTclass_ZenKigyo%>"  name="Haisou" style="cursor:pointer; vertical-align: middle;" onclick="asSetLayerDisplay(this);" />
				                <img src="<%=xSImg_ZenKigyo%>" id="idKensaku-<%=xSettingZenKigyoID%>-18" class="<%=xSclass_ZenKigyo%>"  name="Shime" style="cursor:pointer; vertical-align: middle;" onclick="asSetLayerDisplay(this);" />
				                &nbsp;&nbsp;<%=apvalTblData(3,xIdx) %>
		                    </td>
			                <td class="cell_center  <%=xSetteiKubunClass%> ZEN_Q <%=xBackClass_ZenKigyo%>" id="idKensaku-<%=xSettingZenKigyoID%>-19" name="idKensaku-<%=xSettingZenKigyoID%>-19" value="<%=xUpdateFlag_ZenKigyo %>"><%=xstrK_ZenKigyo%></td>
			                <td class="cell_center  <%=xSetteiKubunClass%> ZEN_T <%=xBackClass_ZenKigyo%>" id="idKensaku-<%=xSettingZenKigyoID%>-20" name="idKensaku-<%=xSettingZenKigyoID%>-20" value="<%=xUpdateFlag_ZenKigyo %>"><%=xstrJ_ZenKigyoLabel%></td>
			                <td class="cell_center  ZEN_S <%=xBackClass_ZenKigyo%>" id="idKensaku-<%=xSettingZenKigyoID%>-21" name="idKensaku-<%=xSettingZenKigyoID%>-21" value="<%=xUpdateFlag_ZenKigyo %>"><%=xstrS_ZenKigyoLabel%></td>
			                <input type="hidden" id="idKensakuUpdate-<%=xSettingZenKigyoID%>-EigyoshoCD" value="0" />
			                <input type="hidden" id="idKensakuUpdate-<%=xSettingZenKigyoID%>-KigyoCD" value="0" />
			                <input type="hidden" id="idKensakuUpdate-<%=xSettingZenKigyoID%>-TenpoCD" value="0" />
			                <input type="hidden" id="idKensakuUpdate-<%=xSettingZenKigyoID%>-JuchuDate" value="<%=xstrJ_ZenKigyo%>" />
			                <input type="hidden" id="idKensakuUpdate-<%=xSettingZenKigyoID%>-ShimeTime" value="<%=xstrS_ZenKigyo%>" />
			                <input type="hidden" id="idKensakuUpdate-<%=xSettingZenKigyoID%>-base" value="zenkigyoFlag" />
			                <input type="hidden" id="idKensakuUpdate-<%=xSettingZenKigyoID%>-QKubun" value="<%=xstrK_ZenKigyo%>" />
			                <input type="hidden" id="idKensakuUpdate-<%=xSettingZenKigyoID%>-UpdateFlag" value="0" />
			                <input type="hidden" id="idKensakuUpdate-<%=xSettingZenKigyoID%>-DataSendFlag" value="<%=xStartDataFlag_ZenKigyo%>" />
			                <input type="hidden" id="idKensakuUpdate-<%=xSettingZenKigyoID%>-FromHaisoFlag" value="<%=xFromHaisoFlag_ZenKigyo%>" />
			                <%'複数日数同時に休日設定用 %>
			                <input type="hidden" id="idKensaku-<%=xSettingZenKigyoID%>-DateNumZenKigyo" value="1" />
			                
			                <input type="hidden" class="<%=xBackClass_ZenKigyo%> <%=xTDClass_ZenKigyo %>" style="display:none;" id="hidZEN" value="<%=xstrK_ZenKigyo %>" />
        			        
		                </tr>
		            <% else %>
		                <tr style="display:none;">
		                <td class="cell_center  <%=xSetteiKubunClass%> ZEN_Q <%=xBackClass_ZenKigyo%>" id="idKensaku-<%=xSettingZenKigyoID%>-19" name="idKensaku-<%=xSettingZenKigyoID%>-19" value="<%=xUpdateFlag_ZenKigyo %>"><%=xstrK_ZenKigyo%></td>
		                <td class="cell_center  <%=xSetteiKubunClass%> ZEN_T <%=xBackClass_ZenKigyo%>" id="idKensaku-<%=xSettingZenKigyoID%>-20" name="idKensaku-<%=xSettingZenKigyoID%>-20" value="<%=xUpdateFlag_ZenKigyo %>"><%=xstrJ_ZenKigyoLabel%></td>
		                <td class="cell_center  ZEN_S <%=xBackClass_ZenKigyo%>" id="idKensaku-<%=xSettingZenKigyoID%>-21" name="idKensaku-<%=xSettingZenKigyoID%>-21" value="<%=xUpdateFlag_ZenKigyo %>"><%=xstrS_ZenKigyoLabel%></td>
		                </tr>
		                <input type="hidden" class="<%=xBackClass_ZenKigyo%> <%=xTDClass_ZenKigyo %>" style="display:none;" id="hidZEN" value="<%=xstrK_ZenKigyo %>" />
		            <% end if %><%'---全営業所・全企業選択時のみ出力%>
                <% else %>
                
                <% 
                    If xBackClass_Kigyo <> "" then
                
                        If xKclass_Kigyo <> "class_kensaku_G" Then
                            xcountKigyoK = xcountKigyoK + 1   ''企業数
                        End if
                        
                        If xTclass_Kigyo <> "class_kensaku_G" Then
                            xcountKigyoT = xcountKigyoT + 1   ''企業数
                        End if
                    
                    End If
                
                %>
                
                <%'企業名称+店舗名称%>
                
                <tr>
                    <%'　企業　%>
			        <td class="<%=xBackClass_Kigyo%> <%=xTDClass_Kigyo %>" value="<%=xUpdateFlag_Kigyo%>" name="<%=Trim(xTDClass_Kigyo) %>">
			            <% if Not Clng(Right(xReqTenpoCD(0),4)) <> 0  then ''店舗選択時は企業のボタンを表示しない %>
				            <img src="<%=xKImg_Kigyo%>" id="idKensaku-<%=xSettingKigyoID%>-1" class="<%=xKclass_Kigyo%>" name="Kyuuzitu" style="cursor:pointer; vertical-align: middle;" onclick="asSetLayerDisplay(this);" />
				            <img src="<%=xTImg_Kigyo%>" id="idKensaku-<%=xSettingKigyoID%>-2" class="<%=xTclass_Kigyo%>" name="Haisou" style="cursor:pointer; vertical-align: middle;" onclick="asSetLayerDisplay(this);" />
				            <img src="<%=xSImg_Kigyo%>" id="idKensaku-<%=xSettingKigyoID%>-3" class="<%=xSclass_Kigyo%>" name="Shime" style="cursor:pointer; vertical-align: middle;" onclick="asSetLayerDisplay(this);" />
				        <% end if %>
				        &nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<%=apvalTblData(3,xIdx) %>
				        <input type="hidden" id="idKensaku-<%=xSettingKigyoID%>-TenpoTextID" value="idKensaku-<%=xSettingTenpoID%>" />
			        </td>
			        <%'　店　%>
			        <td class="<%=xBackClass_Tenpo%> <%=xTDClass_Tenpo %> tenpoName">
				        <img src="<%=xKImg_Tenpo%>" id="idKensaku-<%=xSettingID%>-4" class="<%=xKclass_Tenpo%>" name="Kyuuzitu" style="cursor:pointer; vertical-align: middle;" onclick="asSetLayerDisplay(this);" />
				        <img src="<%=xTImg_Tenpo%>" id="idKensaku-<%=xSettingID%>-5" class="<%=xTclass_Tenpo%>" name="Haisou" style="cursor:pointer; vertical-align: middle;" onclick="asSetLayerDisplay(this);" />
				        <img src="<%=xSImg_Tenpo%>" id="idKensaku-<%=xSettingID%>-6" class="<%=xSclass_Tenpo%>" name="Shime" style="cursor:pointer; vertical-align: middle;" onclick="asSetLayerDisplay(this);" />
				        &nbsp;&nbsp;<%=apvalTblData(5,xIdx) %>
				        <input type="hidden" id="idKensaku-<%=xSettingID%>-KigyoTextID" value="idKensaku-<%=xSettingKigyoID%>" />
				        <input type="hidden" id="idKensaku-<%=xSettingID%>-EigyoTextID" value="idKensaku-<%=xSettingEigyoID%>" />
				        <input type="hidden" id="idKensaku-<%=xSettingID%>-ZenKigyoTextID" value="idKensaku-<%=xSettingZenKigyoID%>" />
			        </td>
			        
			        <td class="cell_center  <%=xSetteiKubunClass%> ZEN_Q <%=xBackClass_Tenpo_over%>" id="idKensaku-<%=xSettingID%>-7" name="idKensaku-<%=xSettingID%>-7" value="<%=xUpdateFlag_NON_ZEN_TENPO%>"><%=xstrK_Tenpo%></td>
			        <td class="cell_center  <%=xSetteiKubunClass%> ZEN_T <%=xBackClass_Tenpo_over%>  tenpo_Juchubi " id="idKensaku-<%=xSettingID%>-8" name="idKensaku-<%=xSettingID%>-8" value="<%=xUpdateFlag_NON_ZEN_TENPO%>"><%=xstrJ_TenpoLabel%></td>
			        <td class="cell_center  ZEN_S <%=xBackClass_Tenpo_over%>  tenpo_ShimeTime  <%If apvalTblData(18,xIdx) = 2 Then%>  shime_TouJitsu<%End If%>"
                        id="idKensaku-<%=xSettingID%>-9"name="idKensaku-<%=xSettingID%>-9" value="<%=xUpdateFlag_NON_ZEN_TENPO%>"><%=xstrS_TenpoLabel%></td>
			        
			        <td class="<%=xSetteiKubunClass%> ZEN_Q <%=xBackClass_Kigyo_over%>" style="display:none;" id="idKensaku-<%=xSettingKigyoID%>-22" name="idKensaku-<%=xSettingKigyoID%>-22" value="<%=xUpdateFlag_Kigyo%>"><%=xstrK_Kigyo%></td>
			        <td class="<%=xSetteiKubunClass%> ZEN_T <%=xBackClass_Kigyo_over%>" style="display:none;" id="idKensaku-<%=xSettingKigyoID%>-23" name="idKensaku-<%=xSettingKigyoID%>-23" value="<%=xUpdateFlag_Kigyo%>"><%=xstrJ_KigyoLabel%></td>
			        <td class="ZEN_S <%=xBackClass_Kigyo_over%>" style="display:none;" id="idKensaku-<%=xSettingKigyoID%>-24"  name="idKensaku-<%=xSettingKigyoID%>-24" value="<%=xUpdateFlag_Kigyo%>"><%=xstrS_KigyoLabel%></td>
			        
			        <!--各営業所各企業--><%'next()などを利用 %>
			        <td class="" style="display:none;" id="idKensaku-<%=xSettingID%>-25" name="idKensaku-<%=xSettingID%>-25" value="<%=xUpdate_KakuKigyo%>"><%=xstrK_KakuKigyo%></td>
			        <td class="" style="display:none;" id="idKensaku-<%=xSettingID%>-26" name="idKensaku-<%=xSettingID%>-26" value="<%=xUpdate_KakuKigyo%>"><%=xstrJ_KakuKigyoLabel%></td>
			        <td class="" style="display:none;" id="idKensaku-<%=xSettingID%>-27" name="idKensaku-<%=xSettingID%>-27" value="<%=xUpdate_KakuKigyo%>"><%=xstrS_KakuKigyoLabel%></td>
			        
			        <!--各営業所全企業--><%'next()などを利用 %>
			        <td class="" style="display:none;" id="idKensaku-<%=xSettingID%>-28" name="idKensaku-<%=xSettingID%>-28" value="<%=xUpdate_KakuEigyoSho%>"><%=xstrK_KakuEigyoSho%></td>
			        <td class="" style="display:none;" id="idKensaku-<%=xSettingID%>-29" name="idKensaku-<%=xSettingID%>-29" value="<%=xUpdate_KakuEigyoSho%>"><%=xstrJ_KakuEigyoShoLabel%></td>
			        <td class="" style="display:none;" id="idKensaku-<%=xSettingID%>-30" name="idKensaku-<%=xSettingID%>-30" value="<%=xUpdate_KakuEigyoSho%>"><%=xstrS_KakuEigyoShoLabel%></td>
			        
			        <%'店舗用データ %>
			        <input type="hidden" id="idKensakuUpdate-<%=xSettingID%>-EigyoshoCD" value="<%=apvalTblData(0,xIdx) %>" />
			        <input type="hidden" id="idKensakuUpdate-<%=xSettingID%>-KigyoCD" value="<%=apvalTblData(2,xIdx) %>" />
			        <input type="hidden" id="idKensakuUpdate-<%=xSettingID%>-TenpoCD" value="<%=apvalTblData(4,xIdx) %>" />
			        <input type="hidden" id="idKensakuUpdate-<%=xSettingID%>-JuchuDate" value="<%=xstrJ_Tenpo%>" />
			        <input type="hidden" id="idKensakuUpdate-<%=xSettingID%>-ShimeTime" value="<%=xstrS_Tenpo%>" />
			        <input type="hidden" id="idKensakuUpdate-<%=xSettingID%>-base" value="tenpoFlag" />
			        <input type="hidden" id="idKensakuUpdate-<%=xSettingID%>-QKubun" value="<%=xstrK_Tenpo%>" />
			        <input type="hidden" id="idKensakuUpdate-<%=xSettingID%>-UpdateFlag" value="<%=xUpdateFlag_NON_ZEN_TENPO%>" />
			        <input type="hidden" id="idKensakuUpdate-<%=xSettingID%>-DataSendFlag" value="<%=xStartDataFlag_Tenpo%>" />
			        <input type="hidden" id="idKensakuUpdate-<%=xSettingID%>-FromHaisoFlag" value="<%=xFromHaisoFlag_Tenpo%>" />
			        <input type="hidden" id="idKensakuUpdate-<%=xSettingID%>-KakuKigyoQ" value="<%=xFromHaisoFlag_Tenpo%>" />
			        <input type="hidden" id="idKensakuUpdate-<%=xSettingID%>-KakuKigyoT" value="<%=xFromHaisoFlag_Tenpo%>" />
			        <input type="hidden" id="idKensakuUpdate-<%=xSettingID%>-KakuKigyoS" value="<%=xFromHaisoFlag_Tenpo%>" />
			        <input type="hidden" id="idKensakuUpdate-<%=xSettingID%>-KakuEigyoQ" value="<%=xFromHaisoFlag_Tenpo%>" />
			        <input type="hidden" id="idKensakuUpdate-<%=xSettingID%>-KakuEigyoT" value="<%=xFromHaisoFlag_Tenpo%>" />
			        <input type="hidden" id="idKensakuUpdate-<%=xSettingID%>-KakuEigyoS" value="<%=xFromHaisoFlag_Tenpo%>" />
			        <%'複数日数同時に休日設定用 %>
			        <input type="hidden" id="idKensaku-<%=xSettingID%>-DateNumTenpo" value="1" />
			        <%'企業用データ %>
			        <input type="hidden" id="idKensakuUpdate-<%=xSettingKigyoID%>-EigyoshoCD" value="<%=apvalTblData(0,xIdx) %>" />
			        <input type="hidden" id="idKensakuUpdate-<%=xSettingKigyoID%>-KigyoCD" value="<%=apvalTblData(2,xIdx) %>" />
			        <input type="hidden" id="idKensakuUpdate-<%=xSettingKigyoID%>-TenpoCD" value="0" />
			        <input type="hidden" id="idKensakuUpdate-<%=xSettingKigyoID%>-JuchuDate" value="<%=xstrJ_Kigyo%>" />
			        <input type="hidden" id="idKensakuUpdate-<%=xSettingKigyoID%>-ShimeTime" value="<%=xstrS_Kigyo%>" />
			        <input type="hidden" id="idKensakuUpdate-<%=xSettingKigyoID%>-base" value="kigyoFlag" />
			        <input type="hidden" id="idKensakuUpdate-<%=xSettingKigyoID%>-QKubun" value="<%=xstrK_Kigyo%>" />
			        <input type="hidden" id="idKensakuUpdate-<%=xSettingKigyoID%>-UpdateFlag" value="<%=xUpdateFlag_Kigyo%>" />
			        <input type="hidden" id="idKensakuUpdate-<%=xSettingKigyoID%>-DataSendFlag" value="<%=xStartDataFlag_Kigyo%>" />
			        <input type="hidden" id="idKensakuUpdate-<%=xSettingKigyoID%>-FromHaisoFlag" value="<%=xFromHaisoFlag_Kigyo%>" />
			        <%'複数日数同時に休日設定用 %>
			        <input type="hidden" id="idKensaku-<%=xSettingKigyoID%>-DateNumKigyo" value="1" />
		        </tr>
		        <% end if %>
		    <% elseif apintHyojiKubun = 2 then %>
		        <% if Clng(apvalTblData(2,xIdx)) = 0 then %>
                <%'(営業名称+)企業名称%>
                    <% if (xReqEigyoshoCD(0) = 0 and xReqKigyoCD = 0 ) And Clng(Right(xReqTenpoCD(0),4)) = 0 Then %><%'全営業所・全企業選択時のみ出力%>
                    <tr>
			            <td class="<%=xBackClass_ZenKigyo%> <%=xTDClass_ZenKigyo %>" valign="top"></td>
			            <%'全企業 %>
			            <td class="<%=xBackClass_ZenKigyo%> <%=xTDClass_ZenKigyo %>" valign="top">
				            <img src="<%=xKImg_ZenKigyo%>" id="idKensaku-<%=xSettingZenKigyoID%>-16" class="<%=xKclass_ZenKigyo%>" name="Kyuuzitu" style="cursor:pointer; vertical-align: middle;" onclick="asSetLayerDisplay(this);"  />
				            <img src="<%=xTImg_ZenKigyo%>" id="idKensaku-<%=xSettingZenKigyoID%>-17" class="<%=xTclass_ZenKigyo%>" name="Haisou" style="cursor:pointer; vertical-align: middle;" onclick="asSetLayerDisplay(this);"  />
				            <img src="<%=xSImg_ZenKigyo%>" id="idKensaku-<%=xSettingZenKigyoID%>-18" class="<%=xSclass_ZenKigyo%>" name="Shime" style="cursor:pointer; vertical-align: middle;" onclick="asSetLayerDisplay(this);"  />
				            &nbsp;&nbsp;<%=apvalTblData(3,xIdx) %>
			            </td>
			            <td class="cell_center  <%=xSetteiKubunClass%> ZEN_Q <%=xBackClass_ZenKigyo%>" id="idKensaku-<%=xSettingZenKigyoID%>-19" name="idKensaku-<%=xSettingZenKigyoID%>-19" value="<%=xUpdateFlag_ZenKigyo %>"><%=xstrK_ZenKigyo%></td>
			            <td class="cell_center  <%=xSetteiKubunClass%> ZEN_T <%=xBackClass_ZenKigyo%>" id="idKensaku-<%=xSettingZenKigyoID%>-20" name="idKensaku-<%=xSettingZenKigyoID%>-20" value="<%=xUpdateFlag_ZenKigyo %>"><%=xstrJ_ZenKigyoLabel%></td>
			            <td class="cell_center  ZEN_S <%=xBackClass_ZenKigyo%>" id="idKensaku-<%=xSettingZenKigyoID%>-21" name="idKensaku-<%=xSettingZenKigyoID%>-21" value="<%=xUpdateFlag_ZenKigyo %>"><%=xstrS_ZenKigyoLabel%></td>
			            <input type="hidden" id="idKensakuUpdate-<%=xSettingZenKigyoID%>-EigyoshoCD" value="<%=apvalTblData(0,xIdx) %>" />
			            <input type="hidden" id="idKensakuUpdate-<%=xSettingZenKigyoID%>-KigyoCD" value="0" />
			            <input type="hidden" id="idKensakuUpdate-<%=xSettingZenKigyoID%>-TenpoCD" value="0" />
			            <input type="hidden" id="idKensakuUpdate-<%=xSettingZenKigyoID%>-JuchuDate" value="<%=xstrJ_ZenKigyo%>" />
			            <input type="hidden" id="idKensakuUpdate-<%=xSettingZenKigyoID%>-ShimeTime" value="<%=xstrS_ZenKigyo%>" />
			            <input type="hidden" id="idKensakuUpdate-<%=xSettingZenKigyoID%>-base" value="zenkigyoFlag" />
			            <input type="hidden" id="idKensakuUpdate-<%=xSettingZenKigyoID%>-QKubun" value="<%=xstrK_ZenKigyo%>" />
			            <input type="hidden" id="idKensakuUpdate-<%=xSettingZenKigyoID%>-UpdateFlag" value="0" />
			            <input type="hidden" id="idKensakuUpdate-<%=xSettingZenKigyoID%>-DataSendFlag" value="<%=xStartDataFlag_ZenKigyo%>" />
			            <input type="hidden" id="idKensakuUpdate-<%=xSettingZenKigyoID%>-FromHaisoFlag" value="<%=xFromHaisoFlag_ZenKigyo%>" />
			            <%'複数日数同時に休日設定用 %>
			            <input type="hidden" id="idKensaku-<%=xSettingZenKigyoID%>-DateNumZenKigyo" value="1" />
			            <input type="hidden" class="<%=xBackClass_ZenKigyo%> <%=xTDClass_ZenKigyo %>" style="display:none;" id="hidZEN" value="<%=xstrK_ZenKigyo %>" />
		            </tr>
		            <% else %>
		                <tr style="display:none;">
		                <td class="cell_center  <%=xSetteiKubunClass%> ZEN_Q <%=xBackClass_ZenKigyo%>" id="idKensaku-<%=xSettingZenKigyoID%>-19" name="idKensaku-<%=xSettingZenKigyoID%>-19" value="<%=xUpdateFlag_ZenKigyo %>"><%=xstrK_ZenKigyo%></td>
		                <td class="cell_center  <%=xSetteiKubunClass%> ZEN_T <%=xBackClass_ZenKigyo%>" id="idKensaku-<%=xSettingZenKigyoID%>-20" name="idKensaku-<%=xSettingZenKigyoID%>-20" value="<%=xUpdateFlag_ZenKigyo %>"><%=xstrJ_ZenKigyoLabel%></td>
		                <td class="cell_center  ZEN_S <%=xBackClass_ZenKigyo%>" id="idKensaku-<%=xSettingZenKigyoID%>-21" name="idKensaku-<%=xSettingZenKigyoID%>-21" value="<%=xUpdateFlag_ZenKigyo %>"><%=xstrS_ZenKigyoLabel%></td>
		                </tr>
		                <input type="hidden" class="<%=xBackClass_ZenKigyo%> <%=xTDClass_ZenKigyo %>" style="display:none;" id="hidZEN" value="<%=xstrK_ZenKigyo %>" />
		            <% end if %>
                <% else %>
                
                <% 
                    If xBackClass_Kigyo <> "" then
                
                        If xKclass_Kigyo <> "class_kensaku_G" Then
                            xcountKigyoK = xcountKigyoK + 1   ''企業数
                        End if
                        
                        If xTclass_Kigyo <> "class_kensaku_G" Then
                            xcountKigyoT = xcountKigyoT + 1   ''企業数
                        End if
                    
                    End If
                %>
                
                <tr>
			        <td class="<%'=xBackClass_Eigyosho%> <%=xTDClass_Eigyosho %>" valign="top" name="<%=Trim(xTDClass_Eigyosho) %>"></td>
			        <%'　企業名称　%>
			        <td class="<%=xBackClass_Kigyo%> <%=xTDClass_Kigyo %>" valign="top" value="<%=xUpdateFlag_Kigyo%>" name="<%= Trim(xTDClass_Kigyo) %>">
				        <img src="<%=xKImg_Kigyo%>" id="idKensaku-<%=xSettingKigyoID%>-1" class="<%=xKclass_Kigyo%>" name="Kyuuzitu" style="cursor:pointer; vertical-align: middle;" onclick="asSetLayerDisplay(this);"  />
				        <img src="<%=xTImg_Kigyo%>" id="idKensaku-<%=xSettingKigyoID%>-2" class="<%=xTclass_Kigyo%>" name="Haisou" style="cursor:pointer; vertical-align: middle;" onclick="asSetLayerDisplay(this);"  />
				        <img src="<%=xSImg_Kigyo%>" id="idKensaku-<%=xSettingKigyoID%>-3" class="<%=xSclass_Kigyo%>" name="Shime" style="cursor:pointer; vertical-align: middle;" onclick="asSetLayerDisplay(this);"  />
				        &nbsp;&nbsp;<%=apvalTblData(3,xIdx) %>
			        </td>
			        <td class="cell_center  <%=xSetteiKubunClass%> ZEN_Q <%=xBackClass_Kigyo_over%>" id="idKensaku-<%=xSettingKigyoID%>-22" name="idKensaku-<%=xSettingKigyoID%>-22" value="<%=xUpdateFlag_Kigyo%>"><%=xstrK_Kigyo%></td>
			        <td class="cell_center  <%=xSetteiKubunClass%> ZEN_T <%=xBackClass_Kigyo_over%>" id="idKensaku-<%=xSettingKigyoID%>-23" name="idKensaku-<%=xSettingKigyoID%>-23" value="<%=xUpdateFlag_Kigyo%>"><%=xstrJ_KigyoLabel%></td>
			        <td class="cell_center  ZEN_S <%=xBackClass_Kigyo_over%>" id="idKensaku-<%=xSettingKigyoID%>-24" name="idKensaku-<%=xSettingKigyoID%>-24" value="<%=xUpdateFlag_Kigyo%>"><%=xstrS_KigyoLabel%></td>
			        
			        <!--各営業所各企業-->
			        <td class="" style="display:none;" id="idKensaku-<%=xSettingID%>-25" name="idKensaku-<%=xSettingKigyoID%>-25" value="<%=xUpdate_KakuKigyo%>"><%=xstrK_KakuKigyo%></td>
			        <td class="" style="display:none;" id="idKensaku-<%=xSettingID%>-26" name="idKensaku-<%=xSettingKigyoID%>-26" value="<%=xUpdate_KakuKigyo%>"><%=xstrJ_KakuKigyoLabel%></td>
			        <td class="" style="display:none;" id="idKensaku-<%=xSettingID%>-27" name="idKensaku-<%=xSettingKigyoID%>-27" value="<%=xUpdate_KakuKigyo%>"><%=xstrS_KakuKigyoLabel%></td>
			        
			        <!--各営業所全企業-->
			        <td class="" style="display:none;" id="idKensaku-<%=xSettingID%>-28" name="idKensaku-<%=xSettingID%>-28" value="<%=xUpdate_KakuEigyoSho%>"><%=xstrK_KakuEigyoSho%></td>
			        <td class="" style="display:none;" id="idKensaku-<%=xSettingID%>-29" name="idKensaku-<%=xSettingID%>-29" value="<%=xUpdate_KakuEigyoSho%>"><%=xstrJ_KakuEigyoShoLabel%></td>
			        <td class="" style="display:none;" id="idKensaku-<%=xSettingID%>-30" name="idKensaku-<%=xSettingID%>-30" value="<%=xUpdate_KakuEigyoSho%>"><%=xstrS_KakuEigyoShoLabel%></td>
			        
			        <input type="hidden" id="idKensakuUpdate-<%=xSettingKigyoID%>-EigyoshoCD" value="<%=apvalTblData(0,xIdx) %>" />
			        <input type="hidden" id="idKensakuUpdate-<%=xSettingKigyoID%>-KigyoCD" value="<%=apvalTblData(2,xIdx) %>" />
			        <input type="hidden" id="idKensakuUpdate-<%=xSettingKigyoID%>-TenpoCD" value="0" />
			        <input type="hidden" id="idKensakuUpdate-<%=xSettingKigyoID%>-JuchuDate" value="<%=xstrJ_Kigyo%>" />
			        <input type="hidden" id="idKensakuUpdate-<%=xSettingKigyoID%>-ShimeTime" value="<%=xstrS_Kigyo%>" />
			        <input type="hidden" id="idKensakuUpdate-<%=xSettingKigyoID%>-base" value="kigyoFlag" />
			        <input type="hidden" id="idKensakuUpdate-<%=xSettingKigyoID%>-QKubun" value="<%=xstrK_Kigyo%>" />
			        <input type="hidden" id="idKensakuUpdate-<%=xSettingKigyoID%>-UpdateFlag" value="<%=xUpdateFlag_Kigyo%>" />
			        <input type="hidden" id="idKensakuUpdate-<%=xSettingKigyoID%>-DataSendFlag" value="<%=xStartDataFlag_Kigyo%>" />
			        <input type="hidden" id="idKensakuUpdate-<%=xSettingKigyoID%>-FromHaisoFlag" value="<%=xFromHaisoFlag_Kigyo%>" />
			        <%'複数日数同時に休日設定用 %>
			        <input type="hidden" id="idKensaku-<%=xSettingKigyoID%>-DateNumKigyo" value="1" />
		        </tr>
		        <% end if %>
		        
		        <% if xReqFromSetting = 1 And Clng(apvalTblData(2,xIdx)) = xReqKigyoCD then 
		            xIdx = UBOUND(apvalTblData,2)    ''設定ボタンからの場合ここから非表示  
		           end if
		        %>
		        
		    <% elseif apintHyojiKubun = 3 then %>
		    
		    	<% if Clng(apvalTblData(2,xIdx)) = 0 then %>
                    <%'全企業 %>
                    <% if (xReqEigyoshoCD(0) = 0 and xReqKigyoCD = 0 ) And Clng(Right(xReqTenpoCD(0),4)) = 0 Then %><%'全営業所・全企業選択時のみ出力%>
                    <tr>
			            <td colspan="2" class="<%=xBackClass_ZenKigyo%> <%=xTDClass_ZenKigyo %>">
				            <img src="<%=xKImg_ZenKigyo%>" id="idKensaku-<%=xSettingZenKigyoID%>-16" class="<%=xKclass_ZenKigyo%>"  name="Kyuuzitu" style="cursor:pointer; vertical-align: middle;" onclick="asSetLayerDisplay(this);"  />
				            <img src="<%=xTImg_ZenKigyo%>" id="idKensaku-<%=xSettingZenKigyoID%>-17" class="<%=xTclass_ZenKigyo%>"  name="Haisou" style="cursor:pointer; vertical-align: middle;" onclick="asSetLayerDisplay(this);"  />
				            <img src="<%=xSImg_ZenKigyo%>" id="idKensaku-<%=xSettingZenKigyoID%>-18" class="<%=xSclass_ZenKigyo%>"  name="Shime" style="cursor:pointer; vertical-align: middle;" onclick="asSetLayerDisplay(this);"  />
				            &nbsp;&nbsp;<%=apvalTblData(3,xIdx) %>
		                </td>
			            <td class="cell_center <%=xSetteiKubunClass%> ZEN_Q <%=xBackClass_ZenKigyo%>" id="idKensaku-<%=xSettingZenKigyoID%>-19" name="idKensaku-<%=xSettingZenKigyoID%>-19" value="<%=xUpdateFlag_ZenKigyo %>"><%=xstrK_ZenKigyo%></td>
			            <td class="cell_center <%=xSetteiKubunClass%> ZEN_T <%=xBackClass_ZenKigyo%>" id="idKensaku-<%=xSettingZenKigyoID%>-20" name="idKensaku-<%=xSettingZenKigyoID%>-20" value="<%=xUpdateFlag_ZenKigyo %>"><%=xstrJ_ZenKigyoLabel%></td>
			            <td class="cell_center ZEN_S <%=xBackClass_ZenKigyo%>" id="idKensaku-<%=xSettingZenKigyoID%>-21" name="idKensaku-<%=xSettingZenKigyoID%>-21" value="<%=xUpdateFlag_ZenKigyo %>"><%=xstrS_ZenKigyoLabel%></td>
			            <input type="hidden" id="idKensakuUpdate-<%=xSettingZenKigyoID%>-EigyoshoCD" value="0" />
			            <input type="hidden" id="idKensakuUpdate-<%=xSettingZenKigyoID%>-KigyoCD" value="0" />
			            <input type="hidden" id="idKensakuUpdate-<%=xSettingZenKigyoID%>-TenpoCD" value="0" />
			            <input type="hidden" id="idKensakuUpdate-<%=xSettingZenKigyoID%>-JuchuDate" value="<%=xstrJ_ZenKigyo%>" />
			            <input type="hidden" id="idKensakuUpdate-<%=xSettingZenKigyoID%>-ShimeTime" value="<%=xstrS_ZenKigyo%>" />
			            <input type="hidden" id="idKensakuUpdate-<%=xSettingZenKigyoID%>-base" value="zenkigyoFlag" />
			            <input type="hidden" id="idKensakuUpdate-<%=xSettingZenKigyoID%>-QKubun" value="<%=xstrK_ZenKigyo%>" />
			            <input type="hidden" id="idKensakuUpdate-<%=xSettingZenKigyoID%>-UpdateFlag" value="0" />
			            <input type="hidden" id="idKensakuUpdate-<%=xSettingZenKigyoID%>-DataSendFlag" value="<%=xStartDataFlag_ZenKigyo%>" />
			            <input type="hidden" id="idKensakuUpdate-<%=xSettingZenKigyoID%>-FromHaisoFlag" value="<%=xFromHaisoFlag_ZenKigyo%>" />
    			        <%'複数日数同時に休日設定用 %>
			            <input type="hidden" id="idKensaku-<%=xSettingZenKigyoID%>-DateNumZenKigyo" value="1" />
		            </tr>
		            <% else %>
		                <tr style="display:none;">
		                <td class="cell_center  <%=xSetteiKubunClass%> ZEN_Q <%=xBackClass_ZenKigyo%>" id="idKensaku-<%=xSettingZenKigyoID%>-19" name="idKensaku-<%=xSettingZenKigyoID%>-19" value="<%=xUpdateFlag_ZenKigyo %>"><%=xstrK_ZenKigyo%></td>
		                <td class="cell_center  <%=xSetteiKubunClass%> ZEN_T <%=xBackClass_ZenKigyo%>" id="idKensaku-<%=xSettingZenKigyoID%>-20" name="idKensaku-<%=xSettingZenKigyoID%>-20" value="<%=xUpdateFlag_ZenKigyo %>"><%=xstrJ_ZenKigyoLabel%></td>
		                <td class="cell_center  ZEN_S <%=xBackClass_ZenKigyo%>" id="idKensaku-<%=xSettingZenKigyoID%>-21" name="idKensaku-<%=xSettingZenKigyoID%>-21" value="<%=xUpdateFlag_ZenKigyo %>"><%=xstrS_ZenKigyoLabel%></td>
		                </tr>
		                <input type="hidden" class="<%=xBackClass_ZenKigyo%> <%=xTDClass_ZenKigyo %>" style="display:none;" id="hidZEN" value="<%=xstrK_ZenKigyo %>" />
		            <% end if %>
                <% end if %>
                

		    
		    <% end if %>
		<% else %>
		    <% if apintHyojiKubun = 1 then %>
		        <%'店舗名称%>
                <tr>
			        <td class="<%=xBackClass_Kigyo%> <%=xTDClass_Kigyo %>" valign="top" value="<%=xUpdateFlag_Kigyo%>" name="<%=Trim(xTDClass_Kigyo) %>"></td><%'hidden%>
			        <%'　店舗　%>
			        <td class="<%=xBackClass_Tenpo%> <%=xTDClass_Tenpo %> tenpoName">
				        <img src="<%=xKImg_Tenpo %>" id="idKensaku-<%=xSettingID%>-4" class="<%=xKclass_Tenpo%>"  name="Kyuuzitu" style="cursor:pointer; vertical-align: middle;" onclick="asSetLayerDisplay(this);"  />
				        <img src="<%=xTImg_Tenpo %>" id="idKensaku-<%=xSettingID%>-5" class="<%=xTclass_Tenpo%>"  name="Haisou" style="cursor:pointer; vertical-align: middle;" onclick="asSetLayerDisplay(this);"  />
				        <img src="<%=xSImg_Tenpo %>" id="idKensaku-<%=xSettingID%>-6" class="<%=xSclass_Tenpo%>"  name="Shime" style="cursor:pointer; vertical-align: middle;" onclick="asSetLayerDisplay(this);"  />
				        &nbsp;&nbsp;<%=apvalTblData(5,xIdx) %>
				        <input type="hidden" id="idKensaku-<%=xSettingID%>-KigyoTextID" value="idKensaku-<%=xSettingKigyoID%>" />
				        <input type="hidden" id="idKensaku-<%=xSettingID%>-EigyoTextID" value="idKensaku-<%=xSettingEigyoID%>" />
				        <input type="hidden" id="idKensaku-<%=xSettingID%>-ZenKigyoTextID" value="idKensaku-<%=xSettingZenKigyoID%>" />
			        </td>
			        <td class="cell_center <%=xSetteiKubunClass%> ZEN_Q <%=xBackClass_Tenpo_over%>" id="idKensaku-<%=xSettingID%>-7" name="idKensaku-<%=xSettingID%>-7" value="<%=xUpdateFlag_Tenpo%>"><%=xstrK_Tenpo%></td>
			        <td class="cell_center <%=xSetteiKubunClass%> ZEN_T  <%=xBackClass_Tenpo_over%>  tenpo_Juchubi " id="idKensaku-<%=xSettingID%>-8" name="idKensaku-<%=xSettingID%>-8" value="<%=xUpdateFlag_Tenpo%>"><%=xstrJ_TenpoLabel%></td>
			        <td class="cell_center ZEN_S <%=xBackClass_Tenpo_over%>  tenpo_ShimeTime   <%If apvalTblData(18,xIdx) = 1 Then%>  shimeTime_Over<%End If%>"
                        id="idKensaku-<%=xSettingID%>-9" name="idKensaku-<%=xSettingID%>-9" value="<%=xUpdateFlag_Tenpo%>"><%=xstrS_TenpoLabel%></td>
			        
			        <td class="<%=xSetteiKubunClass%> ZEN_Q <%=xBackClass_Kigyo_over%>" style="display:none;" id="idKensaku-<%=xSettingKigyoID%>-22" name="idKensaku-<%=xSettingKigyoID%>-22" value="<%=xUpdateFlag_Kigyo%>"><%=xstrK_Kigyo%></td>
                    <td class="<%=xSetteiKubunClass%> ZEN_T <%=xBackClass_Kigyo_over%>" style="display:none;" id="idKensaku-<%=xSettingKigyoID%>-23" name="idKensaku-<%=xSettingKigyoID%>-23" value="<%=xUpdateFlag_Kigyo%>"><%=xstrJ_KigyoLabel%></td>
                    <td class="ZEN_S <%=xBackClass_Kigyo_over%>" style="display:none;" id="idKensaku-<%=xSettingKigyoID%>-24"  name="idKensaku-<%=xSettingKigyoID%>-24" value="<%=xUpdateFlag_Kigyo%>"><%=xstrS_KigyoLabel%></td>
			        
			        <!--各営業所各企業-->
			        <td class="" style="display:none;" id="idKensaku-<%=xSettingID%>-25" name="idKensaku-<%=xSettingID%>-25" value="<%=xUpdate_KakuKigyo%>"><%=xstrK_KakuKigyo%></td>
			        <td class="" style="display:none;" id="idKensaku-<%=xSettingID%>-26" name="idKensaku-<%=xSettingID%>-26" value="<%=xUpdate_KakuKigyo%>"><%=xstrJ_KakuKigyoLabel%></td>
			        <td class="" style="display:none;" id="idKensaku-<%=xSettingID%>-27" name="idKensaku-<%=xSettingID%>-27" value="<%=xUpdate_KakuKigyo%>"><%=xstrS_KakuKigyoLabel%></td>
			        <!--各営業所全企業-->
			        <td class="" style="display:none;" id="idKensaku-<%=xSettingID%>-28" name="idKensaku-<%=xSettingID%>-28" value="<%=xUpdate_KakuEigyoSho%>"><%=xstrK_KakuEigyoSho%></td>
			        <td class="" style="display:none;" id="idKensaku-<%=xSettingID%>-29" name="idKensaku-<%=xSettingID%>-29" value="<%=xUpdate_KakuEigyoSho%>"><%=xstrJ_KakuEigyoShoLabel%></td>
			        <td class="" style="display:none;" id="idKensaku-<%=xSettingID%>-30" name="idKensaku-<%=xSettingID%>-30" value="<%=xUpdate_KakuEigyoSho%>"><%=xstrS_KakuEigyoShoLabel%></td>
			        
			        <input type="hidden" id="idKensakuUpdate-<%=xSettingID%>-EigyoshoCD" value="<%=apvalTblData(0,xIdx) %>" />
			        <input type="hidden" id="idKensakuUpdate-<%=xSettingID%>-KigyoCD" value="<%=apvalTblData(2,xIdx) %>" />
			        <input type="hidden" id="idKensakuUpdate-<%=xSettingID%>-TenpoCD" value="<%=apvalTblData(4,xIdx) %>" />
			        <input type="hidden" id="idKensakuUpdate-<%=xSettingID%>-JuchuDate" value="<%=xstrJ_Tenpo%>" />
			        <input type="hidden" id="idKensakuUpdate-<%=xSettingID%>-ShimeTime" value="<%=xstrS_Tenpo%>" />
			        <input type="hidden" id="idKensakuUpdate-<%=xSettingID%>-base" value="tenpoFlag" />
			        <input type="hidden" id="idKensakuUpdate-<%=xSettingID%>-QKubun" value="<%=xstrK_Tenpo%>" />
			        <input type="hidden" id="idKensakuUpdate-<%=xSettingID%>-UpdateFlag" value="<%=xUpdateFlag_Tenpo%>" />
			        <input type="hidden" id="idKensakuUpdate-<%=xSettingID%>-DataSendFlag" value="<%=xStartDataFlag_Tenpo%>" />
			        <input type="hidden" id="idKensakuUpdate-<%=xSettingID%>-FromHaisoFlag" value="<%=xFromHaisoFlag_Tenpo%>" />
			        <%'複数日数同時に休日設定用 %>
			        <input type="hidden" id="idKensaku-<%=xSettingID%>-DateNumTenpo" value="1" />
		        </tr>
		    <% end if %>
        <% end if %>
        
        <% 
        if xReqFromSetting = 1 And Clng(apvalTblData(0,xIdx)) = Clng(xReqEigyoshoCD(0)) And Clng(apvalTblData(2,xIdx)) = Clng(xReqKigyoCD) And Clng(apvalTblData(4,xIdx)) = Clng(right(xReqTenpoCD(0),4)) then 
            xIdx = UBOUND(apvalTblData,2)    ''設定ボタンからの場合ここから非表示  
        end if
        %>
		
		<% 
            ''直前に処理したデータをもっておく
            aplngOldEigyoShoCD = Clng(apvalTblData(0,xIdx))  ''営業所CD
            aplngOldKigyoCD = Clng(apvalTblData(2,xIdx))     ''企業CD
            aplngOldTenpoCD = Clng(apvalTblData(4,xIdx))     ''店舗CD
        %>
		
		<% Loop Until 1: Next %>
		
		</table>
		</div>
	    
	    </td>
	</tr>	
	</table>
		
		<input type="hidden" id="idKensakuHaisoPatternCD" value="<%=xReqHaisoCD%>" /><!-- 配送ﾊﾟﾀｰﾝCD -->
		<input type="hidden" id="hidKIGYO_K" value="<%= xcountKigyoK %>" /><!--企業登録数-->
		<input type="hidden" id="hidKIGYO_T" value="<%= xcountKigyoT %>" /><!--企業登録数-->
		<input type="hidden" id="hidEIGYOSHO_K" value="<%= xcountEigyoshoK %>" /><!--営業所登録数-->
		<input type="hidden" id="hidEIGYOSHO_T" value="<%= xcountEigyoshoT %>" /><!--営業所登録数-->

        <!-- 14.04.09 add -->
		<input type="hidden" id="hidSInputMeisaiModify" value="false" />
		
	</div><!-- idSettingAll -->
	<table style="width:970px">
	<tr>
	    <td align="right">
	        <img name="nameUpdateKensakuImg" class="img_button img_right" alt="更新" title="更新" src="<%=G_CON_IMG_BTN_SUB_UPDATE%>" >
	    </td>
	</tr>
	</table>
<%'▼▼▼ 設定範囲指定 ▼▼▼%>
</div><!-- divAjaxMain -->
<div id="idLayer3" style="display:none;">
</div><!-- idLayer3 -->
<%

End Sub

'************************************************************************
'*	関数名      : afGetShimeTimeFormat
'*	機能概要    : 24時間表記にして返す
'*	引数        : 締時間
'*	備考        : 24時間表記にして返す
'*  更新履歴    : Rev 13.12.18 新規作成 by minenaga
'************************************************************************
Function afGetShimeTimeFormat(Byval xShimeTime)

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
        Case Else
            xShimeTime = xShimeTime
    End Select
    
    afGetShimeTimeFormat = xShimeTime

End Function

'************************************************************************
'*	関数名      : afGetHaisoSetting
'*	機能概要    : 検索結果データ取得
'*	引数        : 無し
'*	備考        : true:取得OK、false:取得NG
'*  更新履歴    : Rev 13.12.18 新規作成 by minenaga
'************************************************************************
Function afGetHaisoSetting()

    Dim xSql
    Dim xParameterList

    afGetHaisoSetting = False    '初期値でFalse
    
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Exit Function
	End If

'---設定区分=1
if apintSetteiKubun = 1 then
	Set xParameterList = New ParameterList
	xSql = ""
	
	xSql = xSql & " SELECT DISTINCT"
    xSql = xSql & " CASE "
    xSql = xSql & " WHEN MS.営業所CD IS NULL THEN 0 "
    xSql = xSql & " ELSE MS.営業所CD "
    xSql = xSql & " END AS 営業所CD, "
    xSql = xSql & " CASE "
    xSql = xSql & " WHEN MS.営業所CD IS NULL THEN '全営業所' "
    xSql = xSql & " ELSE MSE.営業所略称 "
    xSql = xSql & " END AS 営業所略称, "
    xSql = xSql & " MKS.企業CD AS 企業CD, "
    xSql = xSql & " MK.企業略称 AS 企業略称, "
    xSql = xSql & " MT.店舗CD AS 店舗CD, "
    xSql = xSql & " MT.店舗名称 AS 店舗名称, "
    xSql = xSql & " ISNULL(企業配送.休日区分,5) AS 休日区分_全営業所企業, "
    xSql = xSql & " 企業配送.発注日 AS 受注日_全営業所企業, "
    xSql = xSql & " 企業締時間.発注締時間 AS 締時間_全営業所企業, "
    xSql = xSql & " ISNULL(営業所全企業配送.休日区分,5) AS 休日区分_営業所全企業, "
    xSql = xSql & " 営業所全企業配送.発注日 AS 受注日_営業所全企業, "
    xSql = xSql & " 営業所全企業締時間.発注締時間 AS 締時間_営業所全企業, "
    xSql = xSql & " ISNULL(営業所企業配送.休日区分,5) AS 休日区分_営業所企業, "
    xSql = xSql & " 営業所企業配送.発注日 AS 受注日_営業所企業, "
    xSql = xSql & " 営業所企業締時間.発注締時間 AS 締時間_営業所企業, "
    xSql = xSql & " ISNULL(店舗配送.休日区分,5) AS 休日区分_店舗, "
    xSql = xSql & " 店舗配送.発注日 AS 受注日_店舗, "
    xSql = xSql & " 店舗締時間.発注締時間 AS 締時間_店舗, "

    '(22.12.19 add)
    xSql = xSql & "  CASE "
    xSql = xSql & "     WHEN 店舗設定_締時間.発注締時間 IS NOT NULL "
    xSql = xSql & "         THEN CASE "
    xSql = xSql & "         WHEN 店舗設定_締時間.発注締時間 BETWEEN '00:00' AND '04:00' "
    xSql = xSql & "             THEN 1 "
    xSql = xSql & "         ELSE 0 "
    xSql = xSql & "         END "
    xSql = xSql & "     ELSE CASE "
    xSql = xSql & "         WHEN 営業所設定_締時間.発注締時間 IS NOT NULL "
    xSql = xSql & "             THEN CASE "
    xSql = xSql & "             WHEN 営業所設定_締時間.発注締時間 BETWEEN '00:00' AND '04:00' "
    xSql = xSql & "                 THEN 1 "
    xSql = xSql & "             ELSE 0 "
    xSql = xSql & "             END "
    xSql = xSql & "         ELSE CASE "
    xSql = xSql & "             WHEN 企業設定_締時間.発注締時間 BETWEEN '00:00' AND '04:00' "
    xSql = xSql & "                 THEN 1 "
    xSql = xSql & "             ELSE 0 "
    xSql = xSql & "             END "
    xSql = xSql & "         END "
    xSql = xSql & "     END AS 締時間設定 "

    xSql = xSql & " FROM M_企業選択 MKS "
    xSql = xSql & " INNER JOIN M_企業 MK "
    xSql = xSql & " ON  MKS.企業CD = MK.企業CD "
    xSql = xSql & " LEFT JOIN M_店舗 MT "
    xSql = xSql & " ON  MT.企業CD = MK.企業CD "
    xSql = xSql & " LEFT JOIN M_仕入先営業所設定 MS "
    xSql = xSql & " ON  MKS.企業CD = MS.企業CD "
    xSql = xSql & " AND MKS.仕入先CD = MS.仕入先CD "
    xSql = xSql & " AND MT.店舗CD = MS.店舗CD "
    xSql = xSql & " LEFT JOIN M_仕入先営業所 MSE "
    xSql = xSql & " ON  MS.仕入先CD = MSE.仕入先CD "
    xSql = xSql & " AND MS.営業所CD = MSE.営業所CD  "
    
    xSql = xSql & " INNER JOIN M_店舗仕入先選択"
    xSql = xSql & " ON  MKS.企業CD = M_店舗仕入先選択.企業CD"
    xSql = xSql & " AND MKS.仕入先CD = M_店舗仕入先選択.仕入先CD"
    xSql = xSql & " AND MT.店舗CD = M_店舗仕入先選択.店舗CD"

    
    xSql = xSql & "  "
    '全営業所企業配送データ--START
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & " ( "
    xSql = xSql & " SELECT "
    xSql = xSql & " 仕入先CD, "
    xSql = xSql & " 企業CD, "
    xSql = xSql & " 休日区分, "
    xSql = xSql & " 発注日 "
    xSql = xSql & " FROM M_仕入先ｶﾚﾝﾀﾞ "
    xSql = xSql & " WHERE "
    xSql = xSql & " 仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)
    if Cstr(xReqHaisoCD) <> "emptyData" then 
        xSql = xSql & " AND 配送ﾊﾟﾀｰﾝCD = ? "
        Call xParameterList.AddNumeric(xReqHaisoCD, 8, 0)
    end if
    
    xSql = xSql & " AND 日付 = ? "
    Call xParameterList.AddVarchar(apstrNohinbi, 10)
    
    xSql = xSql & " AND 営業所CD = 0 "
    xSql = xSql & " AND 店舗CD = 0 "
    xSql = xSql & " ) 企業配送 "
    xSql = xSql & " ON  MKS.企業CD = 企業配送.企業CD "
    xSql = xSql & " AND MKS.仕入先CD = 企業配送.仕入先CD  "
    xSql = xSql & "  "
    '全営業所企業締時間データ--START
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & " ( "
    xSql = xSql & " SELECT "
    xSql = xSql & " 企業CD, "
    xSql = xSql & " 仕入先CD, "
    xSql = xSql & " 発注日, "
    xSql = xSql & " 発注締時間 "
    xSql = xSql & " FROM M_発注締時間 "
    xSql = xSql & " WHERE "
    xSql = xSql & " 仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)
    if Cstr(xReqHaisoCD) <> "emptyData" then 
        xSql = xSql & " AND 配送ﾊﾟﾀｰﾝCD = ? "
        Call xParameterList.AddNumeric(xReqHaisoCD, 8, 0)
    end if
    
    xSql = xSql & " AND 店舗CD = 0 "
    xSql = xSql & " AND 営業所CD = 0 "
    xSql = xSql & " AND 発注曜日 = 0 "
    xSql = xSql & " AND 当日納品区分 = 0 "
    xSql = xSql & " ) 企業締時間 "
    xSql = xSql & " ON  MKS.企業CD = 企業締時間.企業CD "
    xSql = xSql & " AND MKS.仕入先CD = 企業締時間.仕入先CD  "
    xSql = xSql & " AND 企業配送.発注日 = 企業締時間.発注日 "
    '営業所全企業配送データ--START
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & " ( "
    xSql = xSql & " SELECT "
    xSql = xSql & " 仕入先CD, "
    xSql = xSql & " 営業所CD, "
    xSql = xSql & " 休日区分, "
    xSql = xSql & " 発注日 "
    xSql = xSql & " FROM M_仕入先ｶﾚﾝﾀﾞ "
    xSql = xSql & " WHERE "
    xSql = xSql & " 仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)
    if Cstr(xReqHaisoCD) <> "emptyData" then 
        xSql = xSql & " AND 配送ﾊﾟﾀｰﾝCD = ? "
        Call xParameterList.AddNumeric(xReqHaisoCD, 8, 0)
    end if
    
    xSql = xSql & " AND 日付 = ? "
    Call xParameterList.AddVarchar(apstrNohinbi, 10)
    
    xSql = xSql & " AND 店舗CD = 0 "
    xSql = xSql & " AND 企業CD = 0 "
    xSql = xSql & " ) 営業所全企業配送 "
    xSql = xSql & " ON  MKS.仕入先CD = 営業所全企業配送.仕入先CD "
    xSql = xSql & " AND MS.営業所CD = 営業所全企業配送.営業所CD  "
    xSql = xSql & "  "
    '営業所全企業締時間データ--START
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & " ( "
    xSql = xSql & " SELECT "
    xSql = xSql & " 仕入先CD, "
    xSql = xSql & " 営業所CD, "
    xSql = xSql & " 発注日,"
    xSql = xSql & " 発注締時間 "
    xSql = xSql & " FROM M_発注締時間 "
    xSql = xSql & " WHERE "
    xSql = xSql & " 仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)
    if Cstr(xReqHaisoCD) <> "emptyData" then 
        xSql = xSql & " AND 配送ﾊﾟﾀｰﾝCD = ? "
        Call xParameterList.AddNumeric(xReqHaisoCD, 8, 0)
    end if
    
    xSql = xSql & " AND 店舗CD = 0 "
    xSql = xSql & " AND 企業CD = 0 "
    xSql = xSql & " AND 発注曜日 = 0 "
    xSql = xSql & " AND 当日納品区分 = 0 "
    xSql = xSql & " ) 営業所全企業締時間 "
    xSql = xSql & " ON  MKS.仕入先CD = 営業所全企業締時間.仕入先CD  "
    xSql = xSql & " AND MS.営業所CD = 営業所全企業締時間.営業所CD "
    xSql = xSql & " AND 営業所全企業配送.発注日 = 営業所全企業締時間.発注日 "
    '営業所企業配送データ--START
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & " ( "
    xSql = xSql & " SELECT "
    xSql = xSql & " 仕入先CD, "
    xSql = xSql & " 営業所CD, "
    xSql = xSql & " 店舗CD, "
    xSql = xSql & " 企業CD, "
    xSql = xSql & " 休日区分, "
    xSql = xSql & " 発注日 "
    xSql = xSql & " FROM M_仕入先ｶﾚﾝﾀﾞ "
    xSql = xSql & " WHERE "
    xSql = xSql & " 仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)
    if Cstr(xReqHaisoCD) <> "emptyData" then 
        xSql = xSql & " AND 配送ﾊﾟﾀｰﾝCD = ? "
        Call xParameterList.AddNumeric(xReqHaisoCD, 8, 0)
    end if
    
    xSql = xSql & " AND 日付 = ? "
    Call xParameterList.AddVarchar(apstrNohinbi, 10)
    
    xSql = xSql & " AND 店舗CD = 0 "
    xSql = xSql & " ) 営業所企業配送 "
    xSql = xSql & " ON  MS.営業所CD = 営業所企業配送.営業所CD "
    xSql = xSql & " AND MKS.企業CD = 営業所企業配送.企業CD "
    xSql = xSql & " AND MKS.仕入先CD = 営業所企業配送.仕入先CD  "
    xSql = xSql & "  "
    '営業所企業締時間データ--START
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & " ( "
    xSql = xSql & " SELECT "
    xSql = xSql & " 企業CD, "
    xSql = xSql & " 仕入先CD, "
    xSql = xSql & " 営業所CD, "
    xSql = xSql & " 発注日,"
    xSql = xSql & " 発注締時間 "
    xSql = xSql & " FROM M_発注締時間 "
    xSql = xSql & " WHERE "
    xSql = xSql & " 仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)
    if Cstr(xReqHaisoCD) <> "emptyData" then 
        xSql = xSql & " AND 配送ﾊﾟﾀｰﾝCD = ? "
        Call xParameterList.AddNumeric(xReqHaisoCD, 8, 0)
    end if
    
    
    xSql = xSql & " AND 店舗CD = 0 "
    xSql = xSql & " AND 発注曜日 = 0 "
    xSql = xSql & " AND 当日納品区分 = 0 "
    xSql = xSql & " ) 営業所企業締時間 "
    xSql = xSql & " ON  MS.営業所CD = 営業所企業締時間.営業所CD "
    xSql = xSql & " AND MKS.企業CD = 営業所企業締時間.企業CD "
    xSql = xSql & " AND MKS.仕入先CD = 営業所企業締時間.仕入先CD  "
    xSql = xSql & " AND 営業所企業配送.発注日 = 営業所企業締時間.発注日 "
    '店舗配送データ--START
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & " ( "
    xSql = xSql & " SELECT "
    xSql = xSql & " 仕入先CD, "
    xSql = xSql & " 店舗CD, "
    xSql = xSql & " 企業CD, "
    xSql = xSql & " 休日区分, "
    xSql = xSql & " 発注日 "
    xSql = xSql & " FROM M_仕入先ｶﾚﾝﾀﾞ "
    xSql = xSql & " WHERE "
    xSql = xSql & " 仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)
    if Cstr(xReqHaisoCD) <> "emptyData" then 
        xSql = xSql & " AND 配送ﾊﾟﾀｰﾝCD = ? "
        Call xParameterList.AddNumeric(xReqHaisoCD, 8, 0)
    end if
    
    xSql = xSql & " AND 日付 = ? "
    Call xParameterList.AddVarchar(apstrNohinbi, 10)
    
    xSql = xSql & " AND 営業所CD = 0 "
    xSql = xSql & " ) 店舗配送 "
    xSql = xSql & " ON  MKS.企業CD = 店舗配送.企業CD "
    xSql = xSql & " AND MKS.仕入先CD = 店舗配送.仕入先CD "
    xSql = xSql & " AND MT.店舗CD = 店舗配送.店舗CD  "
    xSql = xSql & "  "
    '店舗締時間データ--START
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & " ( "
    xSql = xSql & " SELECT "
    xSql = xSql & " 企業CD, "
    xSql = xSql & " 仕入先CD, "
    xSql = xSql & " 店舗CD, "
    xSql = xSql & " 発注日,"
    xSql = xSql & " 発注締時間 "
    xSql = xSql & " FROM M_発注締時間 "
    xSql = xSql & " WHERE "
    xSql = xSql & " 仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)
    if Cstr(xReqHaisoCD) <> "emptyData" then 
        xSql = xSql & " AND 配送ﾊﾟﾀｰﾝCD = ? "
        Call xParameterList.AddNumeric(xReqHaisoCD, 8, 0)
    end if
    
    xSql = xSql & " AND 営業所CD = 0 "
    xSql = xSql & " AND 発注曜日 = 0 "
    xSql = xSql & " AND 当日納品区分 = 0 "
    xSql = xSql & " ) 店舗締時間 "
    xSql = xSql & " ON  MKS.企業CD = 店舗締時間.企業CD "
    xSql = xSql & " AND MKS.仕入先CD = 店舗締時間.仕入先CD "
    xSql = xSql & " AND MT.店舗CD = 店舗締時間.店舗CD "
    xSql = xSql & " AND 店舗配送.発注日 = 店舗締時間.発注日 "
    
    
    '表示区分：店舗を含むとき
    If apintHyojiKubun = 1 Then
    
        '◆閉店対応
        If xReqTenpoCD(0) = 0 Then
            '選択店舗CDに"選択無し"が含まれている場合(閉店店舗対応)
            xSql = xSql & "	LEFT JOIN [M_店舗詳細] WITH(NOLOCK) "
            xSql = xSql & "		ON  [MT].[企業CD] = [M_店舗詳細].[企業CD] "
            xSql = xSql & "		AND [MT].[店舗CD] = [M_店舗詳細].[店舗CD] "
            xSql = xSql & "	LEFT JOIN [M_企業修正] WITH(NOLOCK) "
            xSql = xSql & "		ON  [MT].[企業CD] = [M_企業修正].[企業CD] "
        End If
    
    End If

    '(22.12.19 add)
    xSql = xSql & "     LEFT JOIN ( "
    xSql = xSql & "         SELECT "
    xSql = xSql & "             MAX(CASE WHEN [発注曜日] = " & xYoubiNumber & " THEN [発注締時間] END) AS 発注締時間 "
    xSql = xSql & "             , [仕入先CD] "
    xSql = xSql & "             , [企業CD] "
    xSql = xSql & "             , [店舗CD] "
    xSql = xSql & "         FROM "
    xSql = xSql & "             [M_発注締時間] WITH (NOLOCK) "
    xSql = xSql & "         WHERE "
    xSql = xSql & "             [営業所CD] = 0 "
    xSql = xSql & "             AND [配送ﾊﾟﾀｰﾝCD] = 0 "
    xSql = xSql & "             AND [発注日] = '9999/99/99' "
    xSql = xSql & "             AND [当日納品区分] = 0 "
    xSql = xSql & "         GROUP BY "
    xSql = xSql & "             [仕入先CD] "
    xSql = xSql & "             , [企業CD] "
    xSql = xSql & "             , 店舗CD "
    xSql = xSql & "     ) AS [店舗設定_締時間] "
    xSql = xSql & "         ON [MKS].[企業CD] = [店舗設定_締時間].[企業CD] "
    xSql = xSql & "         AND [MKS].[仕入先CD] = [店舗設定_締時間].[仕入先CD] "
    xSql = xSql & "         AND [MT].[店舗CD] = [店舗設定_締時間].[店舗CD] "
    xSql = xSql & "     LEFT JOIN ( "
    xSql = xSql & "         SELECT "
    xSql = xSql & "             MAX(CASE WHEN [発注曜日] = " & xYoubiNumber & " THEN [発注締時間] END) AS 発注締時間 "
    xSql = xSql & "             , [仕入先CD] "
    xSql = xSql & "             , [企業CD] "
    xSql = xSql & "             , [営業所CD] "
    xSql = xSql & "         FROM "
    xSql = xSql & "             [M_発注締時間] WITH (NOLOCK) "
    xSql = xSql & "         WHERE "
    xSql = xSql & "             [店舗CD] = 0 "
    xSql = xSql & "             AND [配送ﾊﾟﾀｰﾝCD] = 0 "
    xSql = xSql & "             AND [発注日] = '9999/99/99' "
    xSql = xSql & "             AND [当日納品区分] = 0 "
    xSql = xSql & "         GROUP BY "
    xSql = xSql & "             [仕入先CD] "
    xSql = xSql & "             , [企業CD] "
    xSql = xSql & "             , [営業所CD] "
    xSql = xSql & "     ) AS [営業所設定_締時間] "
    xSql = xSql & "         ON [MKS].[企業CD] = [営業所設定_締時間].[企業CD] "
    xSql = xSql & "         AND [MKS].[仕入先CD] = [営業所設定_締時間].[仕入先CD] "
    xSql = xSql & "         AND [MS].[営業所CD] = [営業所設定_締時間].[営業所CD] "
    xSql = xSql & "     LEFT JOIN ( "
    xSql = xSql & "         SELECT "
    xSql = xSql & "             MAX(CASE WHEN [発注曜日] = " & xYoubiNumber & " THEN [発注締時間] END) AS 発注締時間 "
    xSql = xSql & "             , [仕入先CD] "
    xSql = xSql & "             , [企業CD] "
    xSql = xSql & "         FROM "
    xSql = xSql & "             [M_発注締時間] WITH (NOLOCK) "
    xSql = xSql & "         WHERE "
    xSql = xSql & "             [営業所CD] = 0 "
    xSql = xSql & "             AND [店舗CD] = 0 "
    xSql = xSql & "             AND [配送ﾊﾟﾀｰﾝCD] = 0 "
    xSql = xSql & "             AND [発注日] = '9999/99/99' "
    xSql = xSql & "             AND [当日納品区分] = 0 "
    xSql = xSql & "         GROUP BY "
    xSql = xSql & "             [仕入先CD] "
    xSql = xSql & "             , [企業CD] "
    xSql = xSql & "             , [営業所CD] "
    xSql = xSql & "     ) AS [企業設定_締時間] "
    xSql = xSql & "         ON [MKS].[企業CD] = [企業設定_締時間].[企業CD] "
    xSql = xSql & "         AND [MKS].[仕入先CD] = [企業設定_締時間].[仕入先CD] "

    xSql = xSql & " WHERE "
    xSql = xSql & " MKS.仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)
    
    '◆営業所名選択時のみ条件追加
    If xReqEigyoshoCD(0) <> 0 then
        xSql = xSql & " AND MS.営業所CD in (" & Join(xReqEigyoshoCD, ",") & ") "
    end if
    
    
    '表示区分：店舗を含むとき
    If apintHyojiKubun = 1 Then
    
        '◆店舗選択時のみ条件追加
        If xReqTenpoCD(0) <> 0 then
            xSql = xSql & " AND MT.店舗CD in ("
            For xIdx = 0 To Ubound(xReqTenpoCD)
                If xIdx = 0 Then
                    xSql = xSql & "?"
                Else
                    xSql = xSql & ", ?"
                End If
                Call xParameterList.AddNumeric(Right(Trim(xReqTenpoCD(xIdx)),4), 4, 0)
            Next
            xSql = xSql & ") "
            
            xSql = xSql & " AND MKS.企業CD in ("
            For xIdx = 0 To Ubound(xReqTenpoCD)
                If xIdx = 0 Then
                    xSql = xSql & "?"
                Else
                    xSql = xSql & ", ?"
                End If
                Call xParameterList.AddNumeric(Clng(Mid(Trim(xReqTenpoCD(xIdx)),1,8)), 8, 0)
            Next
            xSql = xSql & ") "
        else
            '◆企業名選択時のみ条件追加
            If xReqKigyoCD <> 0 then
                xSql = xSql & " AND MKS.企業CD = " & xReqKigyoCD
            end if     
        end if
        
        '◆閉店対応
        If xReqTenpoCD(0) <> 0 Then
            '選択店舗CDに"選択無し"が含まれていない場合
            xSql = xSql & "	AND   CONVERT (NUMERIC, "
            xSql = xSql & "				 RIGHT('00000000' + CONVERT(VARCHAR, [MT].[企業CD]), 8) "
            xSql = xSql & "			     + RIGHT('0000' + CONVERT(VARCHAR, [MT].[店舗CD]), 4)) IN ("
            For xIdx = 0 To Ubound(xReqTenpoCD)
                If xIdx = 0 Then
                    xSql = xSql & "?"
                Else
                    xSql = xSql & ", ?"
                End If
                Call xParameterList.AddVarchar(Trim(xReqTenpoCD(xIdx)), 12)
            Next
            xSql = xSql & ") "
        Else
            '選択店舗CDに"選択無し"が含まれている場合(閉店店舗対応)
            xSql = xSql & "	AND   (CASE WHEN [M_店舗詳細].[ASPITﾃﾞｰﾀ終了日付] <> '9999/99/99' "
            xSql = xSql & "		   THEN CONVERT(VARCHAR, DATEADD(MONTH, [M_企業修正].[終了店舗表示期間], [M_店舗詳細].[ASPITﾃﾞｰﾀ終了日付]), 111) "
            xSql = xSql & "		   ELSE '9999/99/99' "
            xSql = xSql & "		   END) >= ? "
    	    Call xParameterList.AddVarchar(apstrSysDate, 10)			'システム日付…Varchar(10)
        End If
    Else
        '◆企業名選択時のみ条件追加
        If xReqKigyoCD <> 0 then
            xSql = xSql & " AND MKS.企業CD = " & xReqKigyoCD
        end if     
    End If
    

    '全営業所・全企業データ
    xSql = xSql & " UNION "
    xSql = xSql & " SELECT "
    
    xSql = xSql & " DISTINCT "
    
    xSql = xSql & " 0  営業所CD, "
    xSql = xSql & " '全営業所' 営業所略称, "
    xSql = xSql & " 0  企業CD, "
    xSql = xSql & " '全企業' 企業略称, "
    xSql = xSql & " 0  店舗CD, "
    xSql = xSql & " '' 店舗名称, "
    xSql = xSql & " ISNULL(企業配送.休日区分,5) 休日区分_全営業所企業, "
    xSql = xSql & " 企業配送.発注日 AS 発注日_全営業所企業, "
    xSql = xSql & " 企業締時間.発注締時間 AS 締時間_全営業所企業, "
    xSql = xSql & " 5  休日区分_営業所全企業, "
    xSql = xSql & " NULL 発注日_営業所全企業, "
    xSql = xSql & " NULL 締時間_営業所全企業, "
    xSql = xSql & " 5  休日区分_営業所企業, "
    xSql = xSql & " NULL 発注日_営業所企業, "
    xSql = xSql & " NULL 締時間_営業所企業, "
    xSql = xSql & " 5  休日区分_店舗, "
    xSql = xSql & " NULL 発注日_店舗, "
    xSql = xSql & " NULL 締時間_店舗, "
    xSql = xSql & " 0 締時間設定 "    '--22.12.19 add
    
    xSql = xSql & " FROM M_企業選択 "
    xSql = xSql & "  "
    '配送データ
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & " ( "
    xSql = xSql & " SELECT "
    xSql = xSql & " 仕入先CD, "
    xSql = xSql & " 休日区分, "
    xSql = xSql & " 発注日 "
    xSql = xSql & " FROM M_仕入先ｶﾚﾝﾀﾞ "
    xSql = xSql & " WHERE "
    xSql = xSql & " 仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)
    if Cstr(xReqHaisoCD) <> "emptyData" then 
        xSql = xSql & " AND 配送ﾊﾟﾀｰﾝCD = ? "
        Call xParameterList.AddNumeric(xReqHaisoCD, 8, 0)
    end if
    
    xSql = xSql & " AND 日付 = ? "
    Call xParameterList.AddVarchar(apstrNohinbi, 10)
    
    xSql = xSql & " AND 営業所CD = 0 "
    xSql = xSql & " AND 店舗CD = 0 "
    xSql = xSql & " AND 企業CD = 0 "
    xSql = xSql & "  "
    xSql = xSql & " ) 企業配送 "
    xSql = xSql & " ON M_企業選択.仕入先CD = 企業配送.仕入先CD "
    xSql = xSql & "  "
    '締時間データ
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & " ( "
    xSql = xSql & " SELECT "
    xSql = xSql & " 仕入先CD, "
    xSql = xSql & " 発注日,"
    xSql = xSql & " 発注締時間 "
    xSql = xSql & " FROM M_発注締時間 "
    xSql = xSql & " WHERE "
    xSql = xSql & " 仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)
    if Cstr(xReqHaisoCD) <> "emptyData" then 
        xSql = xSql & " AND 配送ﾊﾟﾀｰﾝCD = ? "
        Call xParameterList.AddNumeric(xReqHaisoCD, 8, 0)
    end if
    
    xSql = xSql & " AND 店舗CD = 0 "
    xSql = xSql & " AND 営業所CD = 0 "
    xSql = xSql & " AND 発注曜日 = 0 "
    xSql = xSql & " AND 当日納品区分 = 0 "
    xSql = xSql & " AND 企業CD = 0 "
    xSql = xSql & " ) 企業締時間 "
    xSql = xSql & " ON M_企業選択.仕入先CD = 企業締時間.仕入先CD "
    xSql = xSql & " AND 企業配送.発注日 = 企業締時間.発注日 "
    xSql = xSql & " WHERE "
    xSql = xSql & " M_企業選択.仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)

    xSql = xSql & " ORDER BY "
    If xReqEigyoshoCD(0) = 0 then
        xSql = xSql & " 企業CD, "
        xSql = xSql & " 営業所CD "
    else
        xSql = xSql & " 営業所CD, "
        xSql = xSql & " 企業CD "
    end if
    
    If apintHyojiKubun = 1 Then
        xSql = xSql & " ,店舗CD ASC "
    End if
    
    ''追加配送の表示を優先にする
    xSql = xSql & " ,休日区分_全営業所企業 DESC "
    xSql = xSql & " ,休日区分_営業所全企業 DESC "
    xSql = xSql & " ,休日区分_営業所企業 DESC "
    xSql = xSql & " ,休日区分_店舗 DESC "

    
end if '---設定区分=1

''----設定区分=2
if apintSetteiKubun = 2 then
    
    Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & " SELECT "
    xSql = xSql & " CASE "
    xSql = xSql & " WHEN MS.営業所CD IS NULL THEN 0 "
    xSql = xSql & " ELSE MS.営業所CD "
    xSql = xSql & " END AS 営業所CD, "
    xSql = xSql & " CASE "
    xSql = xSql & " WHEN MS.営業所CD IS NULL THEN '全営業所' "
    xSql = xSql & " ELSE MSE.営業所略称 "
    xSql = xSql & " END AS 営業所略称, "
    xSql = xSql & " MKS.企業CD AS 企業CD, "
    xSql = xSql & " MK.企業略称 AS 企業略称, "
    xSql = xSql & " MT.店舗CD AS 店舗CD, "
    xSql = xSql & " MT.店舗名称 AS 店舗名称, "
    xSql = xSql & " CASE WHEN 企業締時間.発注締時間 IS NULL THEN 5 ELSE 9 END AS 休日区分_全営業所企業, "
    xSql = xSql & " 企業締時間.発注日 AS 受注日_全営業所企業, "
    xSql = xSql & " 企業締時間.発注締時間 AS 締時間_全営業所企業, "
    xSql = xSql & " CASE WHEN 営業所全企業締時間.発注締時間 IS NULL THEN 5 ELSE 9 END AS 休日区分_営業所全企業, "
    xSql = xSql & " 営業所全企業締時間.発注日 AS 受注日_営業所全企業, "
    xSql = xSql & " 営業所全企業締時間.発注締時間 AS 締時間_営業所全企業, "
    xSql = xSql & " CASE WHEN 営業所企業締時間.発注締時間 IS NULL THEN 5 ELSE 9 END AS 休日区分_営業所企業, "
    xSql = xSql & " 営業所企業締時間.発注日 AS 受注日_営業所企業, "
    xSql = xSql & " 営業所企業締時間.発注締時間 AS 締時間_営業所企業, "
    xSql = xSql & " CASE WHEN 店舗締時間.発注締時間 IS NULL THEN 5 ELSE 9 END AS 休日区分_店舗, "
    xSql = xSql & " 店舗締時間.発注日 AS 受注日_店舗, "
    xSql = xSql & " 店舗締時間.発注締時間 AS 締時間_店舗 "

    xSql = xSql & " , CASE "
    xSql = xSql & "     WHEN 店舗設定_納品日.納品日 IS NOT NULL "
    xSql = xSql & "         THEN CASE "
    xSql = xSql & "         WHEN 店舗設定_納品日.納品日 = 0 "
    xSql = xSql & "             THEN 2 "
    xSql = xSql & "         ELSE 0 "
    xSql = xSql & "         END "
    xSql = xSql & "     ELSE CASE "
    xSql = xSql & "         WHEN 営業所設定_納品日.納品日 IS NOT NULL "
    xSql = xSql & "             THEN CASE "
    xSql = xSql & "             WHEN 営業所設定_納品日.納品日 = 0 "
    xSql = xSql & "                 THEN 2 "
    xSql = xSql & "             ELSE 0 "
    xSql = xSql & "             END "
    xSql = xSql & "         ELSE CASE "
    xSql = xSql & "             WHEN 企業設定_納品日.納品日 = 0 "
    xSql = xSql & "                 THEN 2 "
    xSql = xSql & "             ELSE 0 "
    xSql = xSql & "             END "
    xSql = xSql & "         END "
    xSql = xSql & "     END AS 納品日_当日 "

    xSql = xSql & " FROM M_企業選択 MKS "
    xSql = xSql & " INNER JOIN M_企業 MK "
    xSql = xSql & " ON  MKS.企業CD = MK.企業CD "
    xSql = xSql & " LEFT JOIN M_店舗 MT "
    xSql = xSql & " ON  MT.企業CD = MK.企業CD "
    xSql = xSql & " LEFT JOIN M_仕入先営業所設定 MS "
    xSql = xSql & " ON  MKS.企業CD = MS.企業CD "
    xSql = xSql & " AND MKS.仕入先CD = MS.仕入先CD "
    xSql = xSql & " AND MT.店舗CD = MS.店舗CD "
    xSql = xSql & " LEFT JOIN M_仕入先営業所 MSE "
    xSql = xSql & " ON  MS.仕入先CD = MSE.仕入先CD "
    xSql = xSql & " AND MS.営業所CD = MSE.営業所CD  "
    
    xSql = xSql & " INNER JOIN M_店舗仕入先選択"
    xSql = xSql & " ON  MKS.企業CD = M_店舗仕入先選択.企業CD"
    xSql = xSql & " AND MKS.仕入先CD = M_店舗仕入先選択.仕入先CD"
    xSql = xSql & " AND MT.店舗CD = M_店舗仕入先選択.店舗CD"
    
    xSql = xSql & "  "
    '全営業所企業締時間データ--START
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & " ( "
    xSql = xSql & " SELECT "
    xSql = xSql & " 企業CD, "
    xSql = xSql & " 仕入先CD, "
    xSql = xSql & " 発注日, "
    xSql = xSql & " 発注締時間 "
    xSql = xSql & " FROM M_発注締時間 "
    xSql = xSql & " WHERE "
    xSql = xSql & " 仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)
    if Cstr(xReqHaisoCD) <> "emptyData" then 
        xSql = xSql & " AND 配送ﾊﾟﾀｰﾝCD = ? "
        Call xParameterList.AddNumeric(xReqHaisoCD, 8, 0)
    end if
    
    xSql = xSql & " AND 発注日 = ? "
    Call xParameterList.AddVarchar(apstrNohinbi, 10)

    xSql = xSql & " AND 店舗CD = 0 "
    xSql = xSql & " AND 営業所CD = 0 "
    xSql = xSql & " AND 発注曜日 = 0 "
    xSql = xSql & " AND 当日納品区分 = 0 "
    xSql = xSql & " ) 企業締時間 "
    xSql = xSql & " ON  MKS.企業CD = 企業締時間.企業CD "
    xSql = xSql & " AND MKS.仕入先CD = 企業締時間.仕入先CD  "
    '営業所全企業締時間データ--START
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & " ( "
    xSql = xSql & " SELECT "
    xSql = xSql & " 仕入先CD, "
    xSql = xSql & " 営業所CD, "
    xSql = xSql & " 発注日, "
    xSql = xSql & " 発注締時間 "
    xSql = xSql & " FROM M_発注締時間 "
    xSql = xSql & " WHERE "
    xSql = xSql & " 仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)
    if Cstr(xReqHaisoCD) <> "emptyData" then 
        xSql = xSql & " AND 配送ﾊﾟﾀｰﾝCD = ? "
        Call xParameterList.AddNumeric(xReqHaisoCD, 8, 0)
    end if
    
    xSql = xSql & " AND 発注日 = ? "
    Call xParameterList.AddVarchar(apstrNohinbi, 10)

    xSql = xSql & " AND 店舗CD = 0 "
    xSql = xSql & " AND 企業CD = 0 "
    xSql = xSql & " AND 発注曜日 = 0 "
    xSql = xSql & " AND 当日納品区分 = 0 "
    xSql = xSql & " ) 営業所全企業締時間 "
    xSql = xSql & " ON  MKS.仕入先CD = 営業所全企業締時間.仕入先CD  "
    xSql = xSql & " AND MS.営業所CD = 営業所全企業締時間.営業所CD "
    '営業所企業締時間データ--START
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & " ( "
    xSql = xSql & " SELECT "
    xSql = xSql & " 企業CD, "
    xSql = xSql & " 仕入先CD, "
    xSql = xSql & " 営業所CD, "
    xSql = xSql & " 発注日, "
    xSql = xSql & " 発注締時間 "
    xSql = xSql & " FROM M_発注締時間 "
    xSql = xSql & " WHERE "
    xSql = xSql & " 仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)
    if Cstr(xReqHaisoCD) <> "emptyData" then 
        xSql = xSql & " AND 配送ﾊﾟﾀｰﾝCD = ? "
        Call xParameterList.AddNumeric(xReqHaisoCD, 8, 0)
    end if
    
    xSql = xSql & " AND 発注日 = ? "
    Call xParameterList.AddVarchar(apstrNohinbi, 10)
    
    xSql = xSql & " AND 店舗CD = 0 "
    xSql = xSql & " AND 発注曜日 = 0 "
    xSql = xSql & " AND 当日納品区分 = 0 "
    xSql = xSql & " ) 営業所企業締時間 "
    xSql = xSql & " ON  MS.営業所CD = 営業所企業締時間.営業所CD "
    xSql = xSql & " AND MKS.企業CD = 営業所企業締時間.企業CD "
    xSql = xSql & " AND MKS.仕入先CD = 営業所企業締時間.仕入先CD  "
    '店舗締時間データ--START
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & " ( "
    xSql = xSql & " SELECT "
    xSql = xSql & " 企業CD, "
    xSql = xSql & " 仕入先CD, "
    xSql = xSql & " 店舗CD, "
    xSql = xSql & " 発注日, "
    xSql = xSql & " 発注締時間 "
    xSql = xSql & " FROM M_発注締時間 "
    xSql = xSql & " WHERE "
    xSql = xSql & " 仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)
    if Cstr(xReqHaisoCD) <> "emptyData" then 
        xSql = xSql & " AND 配送ﾊﾟﾀｰﾝCD = ? "
        Call xParameterList.AddNumeric(xReqHaisoCD, 8, 0)
    end if
    
    xSql = xSql & " AND 発注日 = ? "
    Call xParameterList.AddVarchar(apstrNohinbi, 10)
    
    xSql = xSql & " AND 営業所CD = 0 "
    xSql = xSql & " AND 発注曜日 = 0 "
    xSql = xSql & " AND 当日納品区分 = 0 "
    xSql = xSql & " ) 店舗締時間 "
    xSql = xSql & " ON  MKS.企業CD = 店舗締時間.企業CD "
    xSql = xSql & " AND MKS.仕入先CD = 店舗締時間.仕入先CD "
    xSql = xSql & " AND MT.店舗CD = 店舗締時間.店舗CD "
    
    '◆閉店対応
    If xReqTenpoCD(0) = 0 Then
        '選択店舗CDに"選択無し"が含まれている場合(閉店店舗対応)
        xSql = xSql & "	LEFT JOIN [M_店舗詳細] WITH(NOLOCK) "
        xSql = xSql & "		ON  [MT].[企業CD] = [M_店舗詳細].[企業CD] "
        xSql = xSql & "		AND [MT].[店舗CD] = [M_店舗詳細].[店舗CD] "
        xSql = xSql & "	LEFT JOIN [M_企業修正] WITH(NOLOCK) "
        xSql = xSql & "		ON  [MT].[企業CD] = [M_企業修正].[企業CD] "
    End If

    xSql = xSql & "     LEFT JOIN ( "
    xSql = xSql & "         SELECT "
    xSql = xSql & "             企業CD "
    xSql = xSql & "             , 仕入先CD "
    xSql = xSql & "             , 店舗CD "
    xSql = xSql & "             , 納品日" & xYoubiNumber & " AS 納品日 "
    xSql = xSql & "         FROM "
    xSql = xSql & "             [M_配送基本2014] WITH (NOLOCK) "
    xSql = xSql & "         WHERE "
    xSql = xSql & "             営業所CD = 0 "
    xSql = xSql & "             AND 配送ﾊﾟﾀｰﾝCD = 0 "
    xSql = xSql & "     ) AS 店舗設定_納品日 "
    xSql = xSql & "         ON MKS.企業CD = 店舗設定_納品日.企業CD "
    xSql = xSql & "         AND MKS.仕入先CD = 店舗設定_納品日.仕入先CD "
    xSql = xSql & "         AND MT.店舗CD = 店舗設定_納品日.店舗CD "
    xSql = xSql & "     LEFT JOIN ( "
    xSql = xSql & "         SELECT "
    xSql = xSql & "             企業CD "
    xSql = xSql & "             , 仕入先CD "
    xSql = xSql & "             , 営業所CD "
    xSql = xSql & "             , 納品日" & xYoubiNumber & " AS 納品日 "
    xSql = xSql & "         FROM "
    xSql = xSql & "             [M_配送基本2014] WITH (NOLOCK) "
    xSql = xSql & "         WHERE "
    xSql = xSql & "             配送ﾊﾟﾀｰﾝCD = 0 "
    xSql = xSql & "             AND 店舗CD = 0 "
    xSql = xSql & "     ) AS 営業所設定_納品日 "
    xSql = xSql & "         ON MS.営業所CD = 営業所設定_納品日.営業所CD "
    xSql = xSql & "         AND MKS.企業CD = 営業所設定_納品日.企業CD "
    xSql = xSql & "         AND MKS.仕入先CD = 営業所設定_納品日.仕入先CD "
    xSql = xSql & "     LEFT JOIN ( "
    xSql = xSql & "         SELECT "
    xSql = xSql & "             企業CD "
    xSql = xSql & "             , 仕入先CD "
    xSql = xSql & "             , 営業所CD "
    xSql = xSql & "             , 納品日" & xYoubiNumber & " AS 納品日 "
    xSql = xSql & "         FROM "
    xSql = xSql & "             [M_配送基本2014] WITH (NOLOCK) "
    xSql = xSql & "         WHERE "
    xSql = xSql & "             営業所CD = 0 "
    xSql = xSql & "             AND 店舗CD = 0 "
    xSql = xSql & "             AND 配送ﾊﾟﾀｰﾝCD = 0 "
    xSql = xSql & "     ) AS 企業設定_納品日 "
    xSql = xSql & "         ON MKS.企業CD = 企業設定_納品日.企業CD "
    xSql = xSql & "         AND MKS.仕入先CD = 企業設定_納品日.仕入先CD "

    
    xSql = xSql & " WHERE "
    xSql = xSql & " MKS.仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)
    
    '◆営業所名選択時のみ条件追加
    If xReqEigyoshoCD(0) <> 0 then
        xSql = xSql & " AND MS.営業所CD in (" & Join(xReqEigyoshoCD, ",") & ") "
    end if
    
    '表示区分：店舗を含むとき
    If apintHyojiKubun = 1 Then
    
        '◆店舗選択時のみ条件追加
        If xReqTenpoCD(0) <> 0 then
            xSql = xSql & " AND MT.店舗CD in ("
            For xIdx = 0 To Ubound(xReqTenpoCD)
                If xIdx = 0 Then
                    xSql = xSql & "?"
                Else
                    xSql = xSql & ", ?"
                End If
                Call xParameterList.AddNumeric(Right(Trim(xReqTenpoCD(xIdx)),4), 4, 0)
            Next
            xSql = xSql & ") "
            
            xSql = xSql & " AND MKS.企業CD in ("
            For xIdx = 0 To Ubound(xReqTenpoCD)
                If xIdx = 0 Then
                    xSql = xSql & "?"
                Else
                    xSql = xSql & ", ?"
                End If
                Call xParameterList.AddNumeric(Clng(Mid(Trim(xReqTenpoCD(xIdx)),1,8)), 8, 0)
            Next
            xSql = xSql & ") "
        else
             '◆企業名選択時のみ条件追加
            If xReqKigyoCD <> 0 then
                xSql = xSql & " AND MKS.企業CD = " & xReqKigyoCD
            end if 
        end if
        
        '◆閉店対応
        If xReqTenpoCD(0) <> 0 Then
            '選択店舗CDに"選択無し"が含まれていない場合
            xSql = xSql & "	AND   CONVERT (NUMERIC, "
            xSql = xSql & "				 RIGHT('00000000' + CONVERT(VARCHAR, [MT].[企業CD]), 8) "
            xSql = xSql & "			     + RIGHT('0000' + CONVERT(VARCHAR, [MT].[店舗CD]), 4)) IN ("
            For xIdx = 0 To Ubound(xReqTenpoCD)
                If xIdx = 0 Then
                    xSql = xSql & "?"
                Else
                    xSql = xSql & ", ?"
                End If
                Call xParameterList.AddVarchar(Trim(xReqTenpoCD(xIdx)), 12)
            Next
            xSql = xSql & ") "
        Else
            '選択店舗CDに"選択無し"が含まれている場合(閉店店舗対応)
            xSql = xSql & "	AND   (CASE WHEN [M_店舗詳細].[ASPITﾃﾞｰﾀ終了日付] <> '9999/99/99' "
            xSql = xSql & "		   THEN CONVERT(VARCHAR, DATEADD(MONTH, [M_企業修正].[終了店舗表示期間], [M_店舗詳細].[ASPITﾃﾞｰﾀ終了日付]), 111) "
            xSql = xSql & "		   ELSE '9999/99/99' "
            xSql = xSql & "		   END) >= ? "
    	    Call xParameterList.AddVarchar(apstrSysDate, 10)			'システム日付…Varchar(10)
        End If
        
        
    Else
        '◆企業名選択時のみ条件追加
        If xReqKigyoCD <> 0 then
            xSql = xSql & " AND MKS.企業CD = " & xReqKigyoCD
        end if         
    End If
    
    '全営業所・全企業データ
    xSql = xSql & " UNION "
    xSql = xSql & " SELECT "
    
    xSql = xSql & " DISTINCT "
    
    xSql = xSql & " 0  営業所CD, "
    xSql = xSql & " '全営業所' 営業所略称, "
    xSql = xSql & " 0  企業CD, "
    xSql = xSql & " '全企業' 企業略称, "
    xSql = xSql & " 0  店舗CD, "
    xSql = xSql & " '' 店舗名称, "
    xSql = xSql & " CASE WHEN 企業締時間.発注締時間 IS NULL THEN 5 ELSE 9 END AS 休日区分_全営業所企業, "
    xSql = xSql & " 企業締時間.発注日 AS 発注日_全営業所企業, "
    xSql = xSql & " 企業締時間.発注締時間 AS 締時間_全営業所企業, "
    xSql = xSql & " 5  休日区分_営業所全企業, "
    xSql = xSql & " NULL 発注日_営業所全企業, "
    xSql = xSql & " NULL 締時間_営業所全企業, "
    xSql = xSql & " 5  休日区分_営業所企業, "
    xSql = xSql & " NULL 発注日_営業所企業, "
    xSql = xSql & " NULL 締時間_営業所企業, "
    xSql = xSql & " 5  休日区分_店舗, "
    xSql = xSql & " NULL 発注日_店舗, "
    xSql = xSql & " NULL 締時間_店舗, "
    xSql = xSql & " 0 納品日_当日 "
    xSql = xSql & " FROM M_企業選択 "
    xSql = xSql & "  "
    '締時間データ
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & " ( "
    xSql = xSql & " SELECT "
    xSql = xSql & " 仕入先CD, "
    xSql = xSql & " 発注日, "
    xSql = xSql & " 発注締時間 "
    xSql = xSql & " FROM M_発注締時間 "
    xSql = xSql & " WHERE "
    xSql = xSql & " 仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)
    if Cstr(xReqHaisoCD) <> "emptyData" then 
        xSql = xSql & " AND 配送ﾊﾟﾀｰﾝCD = ? "
        Call xParameterList.AddNumeric(xReqHaisoCD, 8, 0)
    end if
    
    xSql = xSql & " AND 発注日 = ? "
    Call xParameterList.AddVarchar(apstrNohinbi, 10)

    xSql = xSql & " AND 店舗CD = 0 "
    xSql = xSql & " AND 営業所CD = 0 "
    xSql = xSql & " AND 発注曜日 = 0 "
    xSql = xSql & " AND 当日納品区分 = 0 "
    xSql = xSql & " AND 企業CD = 0 "
    xSql = xSql & " ) 企業締時間 "
    xSql = xSql & " ON M_企業選択.仕入先CD = 企業締時間.仕入先CD "
    xSql = xSql & " WHERE "
    xSql = xSql & " M_企業選択.仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)

    xSql = xSql & " ORDER BY "
    If xReqEigyoshoCD(0) = 0 then
        xSql = xSql & " 企業CD, "
        xSql = xSql & " 営業所CD, "
    else
        xSql = xSql & " 営業所CD, "
        xSql = xSql & " 企業CD, "
    end if
    
    xSql = xSql & " 店舗CD "
    
end if  ''----設定区分=2

    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, apvalTblCnt, apvalTblData, "(meisai_ajax_kensaku.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
		Set xParameterList = Nothing
    End Select
    
    afGetHaisoSetting = True

End Function


'************************************************************************
'*  関数名      : afExistShimeTimeCheck
'*  機能概要    : 締時間基本設定が24:00～28:00のデータ存在チェック処理
'*  引数        : ByVal vEigyoshoCD     : 営業所CD
'*              : ByVal vKigyoCD        : 企業CD
'*              : ByVal vTenpoCD        : 店舗CD
'*              : ByVal vNohinbiYoubi　 : 納品日の曜日
'*	備考        : 1:存在する、0:存在しない
'*  更新履歴    : Rev 22.12.19  No.339 配送締時間設定へのアラート機能追加 新規作成 by 村山
'************************************************************************

Function afExistShimeTimeCheck(vEigyoshoCD, vKigyoCD, vTenpoCD, vNohinbiYoubi)

    Dim xNohinbiYoubi
    Dim xSql
    Dim xParameterList
    Dim xResultCode

    afExistShimeTimeCheck = 0

    xNohinbiYoubi = "X" '仮の数字

    Set xParameterList = New ParameterList

    Select Case vNohinbiYoubi
        
    Case "日"
        xNohinbiYoubi = "1"
    	
    Case "月"
    	xNohinbiYoubi = "2"
    
    Case "火"
    	xNohinbiYoubi = "3"
    	
    Case "水"
    	xNohinbiYoubi = "4"
    
    Case "木"
    	xNohinbiYoubi = "5"
    	
    Case "金"
    	xNohinbiYoubi = "6"

    Case "土"
    	xNohinbiYoubi = "7"
    	
    Case Else
    	xNohinbiYoubi = "X"
    
    End Select


    xSql = ""

    xSql = xSql & " SELECT "
    xSql = xSql & "     [締時間] "
    xSql = xSql & " FROM "
    xSql = xSql & "     ( "
    xSql = xSql & "         SELECT "
    xSql = xSql & "             CASE "
    xSql = xSql & "                 WHEN [店舗設定].[企業CD] IS NOT NULL "
    xSql = xSql & "                     THEN [店舗設定].[締時間] "
    xSql = xSql & "                 ELSE CASE "
    xSql = xSql & "                     WHEN [営業所設定].[企業CD] IS NOT NULL "
    xSql = xSql & "                         THEN [営業所設定].[締時間] "
    xSql = xSql & "                     ELSE [企業設定].[締時間] "
    xSql = xSql & "                     END "
    xSql = xSql & "                 END AS [締時間] "
    xSql = xSql & "         FROM "
    xSql = xSql & "             [M_仕入先] "
    xSql = xSql & "             LEFT JOIN ( "
    xSql = xSql & "                 SELECT "
    xSql = xSql & "                     MAX(CASE WHEN [発注曜日] = "
    xSql = xSql &                       xNohinbiYoubi
    xSql = xSql & "                     THEN [発注締時間] END) AS 締時間 "
    xSql = xSql & "                     , [仕入先CD] "
    xSql = xSql & "                     , [企業CD] "
    xSql = xSql & "                 FROM "
    xSql = xSql & "                     [M_発注締時間] WITH (NOLOCK) "
    xSql = xSql & "                 WHERE "
    xSql = xSql & "                     [仕入先CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    xSql = xSql & "                     AND [企業CD] = ? "
    Call xParameterList.AddNumeric(vKigyoCD, 8, 0)	        '企業CD:Numeric(8, 0)
    xSql = xSql & "                     AND [営業所CD] = 0 "
    xSql = xSql & "                     AND [店舗CD] = 0 "
    xSql = xSql & "                     AND [配送ﾊﾟﾀｰﾝCD] = 0 "
    xSql = xSql & "                     AND [発注日] = '9999/99/99' "
    xSql = xSql & "                     AND [当日納品区分] = 0 "
    xSql = xSql & "                 GROUP BY "
    xSql = xSql & "                     [仕入先CD] "
    xSql = xSql & "                     , [企業CD] "
    xSql = xSql & "             ) AS [企業設定] "
    xSql = xSql & "                 ON [M_仕入先].[仕入先CD] = [企業設定].[仕入先CD] "
    xSql = xSql & "             LEFT JOIN ( "
    xSql = xSql & "                 SELECT "
    xSql = xSql & "                     MAX(CASE WHEN [発注曜日] = "
    xSql = xSql &                       xNohinbiYoubi
    xSql = xSql & "                     THEN [発注締時間] END) AS 締時間 "
    xSql = xSql & "                     , [M_発注締時間].[仕入先CD] "
    xSql = xSql & "                     , [M_発注締時間].[企業CD] "
    xSql = xSql & "                 FROM "
    xSql = xSql & "                     [M_発注締時間] WITH (NOLOCK) "
    xSql = xSql & "                     INNER JOIN [M_仕入先営業所設定] "
    xSql = xSql & "                         ON [M_仕入先営業所設定].[企業CD] = [M_発注締時間].[企業CD] "
    xSql = xSql & "                         AND [M_仕入先営業所設定].[仕入先CD] = [M_発注締時間].[仕入先CD] "
    xSql = xSql & "                         AND [M_仕入先営業所設定].[営業所CD] = [M_発注締時間].[営業所CD] "
    xSql = xSql & "                 WHERE "
    xSql = xSql & "                     [M_発注締時間].[仕入先CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    xSql = xSql & "                     AND [M_発注締時間].[企業CD] = ? "
    Call xParameterList.AddNumeric(vKigyoCD, 8, 0)	        '企業CD:Numeric(8, 0)
    xSql = xSql & "                     AND [M_仕入先営業所設定].[店舗CD] = ? "
    Call xParameterList.AddNumeric(vTenpoCD, 8, 0)	        '店舗CD:Numeric(8, 0)
    xSql = xSql & "                     AND [M_発注締時間].[営業所CD] <> 0 "
    xSql = xSql & "                     AND [M_発注締時間].[店舗CD] = 0 "
    xSql = xSql & "                     AND [配送ﾊﾟﾀｰﾝCD] = 0 "
    xSql = xSql & "                     AND [発注日] = '9999/99/99' "
    xSql = xSql & "                     AND [当日納品区分] = 0 "
    xSql = xSql & "                 GROUP BY "
    xSql = xSql & "                     [M_発注締時間].[仕入先CD] "
    xSql = xSql & "                     , [M_仕入先営業所設定].[仕入先CD] "
    xSql = xSql & "                     , [M_発注締時間].[企業CD] "
    xSql = xSql & "             ) AS [営業所設定] "
    xSql = xSql & "                 ON [M_仕入先].[仕入先CD] = [営業所設定].[仕入先CD] "
    xSql = xSql & "             LEFT JOIN ( "
    xSql = xSql & "                 SELECT "
    xSql = xSql & "                     MAX(CASE WHEN [発注曜日] = "
    xSql = xSql &                       xNohinbiYoubi
    xSql = xSql & "                     THEN [発注締時間] END) AS 締時間 "
    xSql = xSql & "                     , [仕入先CD] "
    xSql = xSql & "                     , [企業CD] "
    xSql = xSql & "                 FROM "
    xSql = xSql & "                     [M_発注締時間] WITH (NOLOCK) "
    xSql = xSql & "                 WHERE "
    xSql = xSql & "                     [仕入先CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    xSql = xSql & "                     AND [企業CD] = ? "
    Call xParameterList.AddNumeric(vKigyoCD, 8, 0)	        '企業CD:Numeric(8, 0)
    xSql = xSql & "                     AND [営業所CD] = 0 "
    xSql = xSql & "                     AND [店舗CD] = ? "
    Call xParameterList.AddNumeric(vTenpoCD, 8, 0)	        '店舗CD:Numeric(8, 0)
    xSql = xSql & "                     AND [配送ﾊﾟﾀｰﾝCD] = 0 "
    xSql = xSql & "                     AND [発注日] = '9999/99/99' "
    xSql = xSql & "                     AND [当日納品区分] = 0 "
    xSql = xSql & "                 GROUP BY "
    xSql = xSql & "                     [仕入先CD] "
    xSql = xSql & "                     , [企業CD] "
    xSql = xSql & "             ) AS [店舗設定] "
    xSql = xSql & "                 ON [M_仕入先].[仕入先CD] = [店舗設定].[仕入先CD] "
    xSql = xSql & "         WHERE "
    xSql = xSql & "             [M_仕入先].[仕入先CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    xSql = xSql & "     ) AS 締時間設定 "
    xSql = xSql & " WHERE "
    xSql = xSql & "     [締時間] BETWEEN '00:00' AND '04:00' "

    xResultCode = cfIsExistData_CPT(xSql,xParameterList,"afExistShimeTimeCheck(meisai_ajax_kensaku.asp)",apstrLogName,apblnConst_DebugMode)

    Select Case xResultCode
    Case SQL_SUCCESS
        afExistShimeTimeCheck = 1
    Case SQL_DATA_NONE
        afExistShimeTimeCheck = 0
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing 
    
End Function


'************************************************************************
'*	関数名		: afTouJitsuLeadTimeCheck()
'*	機能概要	: リードタイムが当日であるかのチェック
'*  引数        : ByVal vEigyoshoCD     : 営業所CD
'*              : ByVal vKigyoCD        : 企業CD
'*              : ByVal vTenpoCD        : 店舗CD
'*              : ByVal vNohinbiYoubi　 : 納品日の曜日
'*	備考        : 1:リードタイムが当日のレコードが存在する、0:存在しない
'*  更新履歴    : Rev 22.12.19  No.339 配送締時間設定へのアラート機能追加 新規作成 by 村山
'************************************************************************
Function afTouJitsuLeadTimeCheck(vEigyoshoCD, vKigyoCD, vTenpoCD, vNohinbiYoubi)

	Dim xSql
	Dim xParameterList
    Dim xResultCode
	Set xParameterList = New ParameterList

    Dim xNohinbiYoubi

    afTouJitsuLeadTimeCheck = 0

    xNohinbiYoubi = "X" '仮の数字

    Select Case vNohinbiYoubi
        
    Case "日"
        xNohinbiYoubi = "1"
    	
    Case "月"
    	xNohinbiYoubi = "2"
    
    Case "火"
    	xNohinbiYoubi = "3"
    	
    Case "水"
    	xNohinbiYoubi = "4"
    
    Case "木"
    	xNohinbiYoubi = "5"
    	
    Case "金"
    	xNohinbiYoubi = "6"

    Case "土"
    	xNohinbiYoubi = "7"
    	
    Case Else
    	xNohinbiYoubi = "X"
    
    End Select

    xSql = ""

    xSql = xSql & "	SELECT "
    xSql = xSql & "     [納品日設定].[納品日] "

    xSql = xSql & " FROM "
    xSql = xSql & "     ( "
    xSql = xSql & "         SELECT "
    xSql = xSql & "             CASE "
    xSql = xSql & "                 WHEN [店舗設定].[企業CD] IS NOT NULL "
    xSql = xSql & "                     THEN [店舗設定].[納品日] "
    xSql = xSql & "                 ELSE CASE "
    xSql = xSql & "                     WHEN [営業所設定].[企業CD] IS NOT NULL "
    xSql = xSql & "                         THEN [営業所設定].[納品日] "
    xSql = xSql & "                     ELSE [企業設定].[納品日] "
    xSql = xSql & "                     END "
    xSql = xSql & "                 END AS [納品日] "
    xSql = xSql & "         FROM "
    xSql = xSql & "             [M_仕入先] "
    xSql = xSql & "             LEFT JOIN ( "
    xSql = xSql & "                 SELECT "
    xSql = xSql & "                     [企業CD] "
    xSql = xSql & "                     , [仕入先CD] "
    xSql = xSql & "                     , [営業所CD] "
    xSql = xSql & "                     , [店舗CD] "
    xSql = xSql & "                     , [配送ﾊﾟﾀｰﾝCD] "
    xSql = xSql & "                     , [納品日" & xNohinbiYoubi & "] AS [納品日] "
    xSql = xSql & "                 FROM "
    xSql = xSql & "                     [M_配送基本2014] WITH (NOLOCK) "
    xSql = xSql & "                 WHERE "
    xSql = xSql & "                     [仕入先CD] = ? "
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    xSql = xSql & "                     AND [企業CD] = ? "
    Call xParameterList.AddNumeric(vKigyoCD, 8, 0)	                    '企業CD:Numeric(8, 0)
    xSql = xSql & "                     AND [営業所CD] = 0 "
    xSql = xSql & "                     AND [店舗CD] = ? "
    Call xParameterList.AddNumeric(vTenpoCD, 8, 0)	                    '店舗CD:Numeric(8, 0)
    xSql = xSql & "                     AND [配送ﾊﾟﾀｰﾝCD] = 0 "
    xSql = xSql & "             ) AS [店舗設定] "
    xSql = xSql & "                 ON [店舗設定].[仕入先CD] = [M_仕入先].[仕入先CD] "
    xSql = xSql & "             LEFT JOIN ( "
    xSql = xSql & "                 SELECT "
    xSql = xSql & "                     [企業CD] "
    xSql = xSql & "                     , [仕入先CD] "
    xSql = xSql & "                     , [営業所CD] "
    xSql = xSql & "                     , [店舗CD] "
    xSql = xSql & "                     , [配送ﾊﾟﾀｰﾝCD] "
    xSql = xSql & "                     , [納品日" & xNohinbiYoubi & "] AS [納品日] "
    xSql = xSql & "                 FROM "
    xSql = xSql & "                     [M_配送基本2014] WITH (NOLOCK) "
    xSql = xSql & "                 WHERE "
    xSql = xSql & "                     [仕入先CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	    '仕入先CD:Numeric(8, 0)
    xSql = xSql & "                     AND [企業CD] = ? "
    Call xParameterList.AddNumeric(vKigyoCD, 8, 0)	                    '企業CD:Numeric(8, 0)
    xSql = xSql & "                     AND [営業所CD] <> 0 "
    xSql = xSql & "                     AND [店舗CD] = 0 "
    xSql = xSql & "                     AND [配送ﾊﾟﾀｰﾝCD] = 0 "
    xSql = xSql & "             ) AS [営業所設定] "
    xSql = xSql & "                 ON [営業所設定].[仕入先CD] = [M_仕入先].[仕入先CD] "
    xSql = xSql & "             LEFT JOIN ( "
    xSql = xSql & "                 SELECT "
    xSql = xSql & "                     [企業CD] "
    xSql = xSql & "                     , [仕入先CD] "
    xSql = xSql & "                     , [営業所CD] "
    xSql = xSql & "                     , [店舗CD] "
    xSql = xSql & "                     , [配送ﾊﾟﾀｰﾝCD] "
    xSql = xSql & "                     , [納品日" & xNohinbiYoubi & "] AS [納品日] "
    xSql = xSql & "                 FROM "
    xSql = xSql & "                     [M_配送基本2014] WITH (NOLOCK) "
    xSql = xSql & "                 WHERE "
    xSql = xSql & "                     [仕入先CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	    '仕入先CD:Numeric(8, 0)
    xSql = xSql & "                     AND [企業CD] = ? "
    Call xParameterList.AddNumeric(vKigyoCD, 8, 0)	                    '企業CD:Numeric(8, 0)
    xSql = xSql & "                     AND [営業所CD] = 0 "
    xSql = xSql & "                     AND [店舗CD] = 0 "
    xSql = xSql & "                     AND [配送ﾊﾟﾀｰﾝCD] = 0 "
    xSql = xSql & "             ) AS [企業設定] "
    xSql = xSql & "                 ON [企業設定].[仕入先CD] = [M_仕入先].[仕入先CD] "
    xSql = xSql & "         WHERE "
    xSql = xSql & "             [M_仕入先].[仕入先CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	    '仕入先CD:Numeric(8, 0)
    xSql = xSql & "     ) AS [納品日設定] "

    xSql = xSql & " WHERE "
    xSql = xSql & "     [納品日設定].[納品日] = 0 "

    xResultCode = cfIsExistData_CPT(xSql,xParameterList,"afTouJitsuLeadTimeCheck(meisai_ajax_kensaku.asp)",apstrLogName,apblnConst_DebugMode)

    Select Case xResultCode
    Case SQL_SUCCESS
        afTouJitsuLeadTimeCheck = 1
    Case SQL_DATA_NONE
        afTouJitsuLeadTimeCheck = 0
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing 

End Function

'************************************************************************
'*  関数名      : afCreateYoubiNumber
'*  機能概要    : 曜日が持つ数字を返す
'*  引数        : ByVal vNohinbiYoubi　 : 納品日の曜日
'*	備考        : 無し
'*  更新履歴    : Rev 22.12.19  No.339 配送締時間設定へのアラート機能追加 新規作成 by 村山
'************************************************************************
Function afCreateYoubiNumber(vYoubi)

    Dim xYoubi
    afCreateYoubiNumber = "0"

    xYoubi = "0" '仮の数字

    Set xParameterList = New ParameterList

    Select Case vYoubi    
    Case "日"
        xYoubi = "1" 	
    Case "月"
    	xYoubi = "2"
    Case "火"
    	xYoubi = "3"
    Case "水"
    	xYoubi = "4"   
    Case "木"
    	xYoubi = "5"	
    Case "金"
    	xYoubi = "6"
    Case "土"
    	xYoubi = "7"
    Case Else
    	xYoubi = "0"
    End Select

    afCreateYoubiNumber = xYoubi

End Function

%>

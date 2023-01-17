<!-- kensaku.asp -->
<%
'************************************************************************
'*  ファイル名: kensaku.asp
'*  機能概要　: 検索画面
'*  備考　　　:
'*  更新履歴　: Rev.11.8.1 新規作成 by 田坂
'*			  : Rev 18.8.6 No.18_035  売上カレンダーと売上比較分析の対象曜日に祝日項目の追加(s-831) by 松尾み
'*            : Rev 23.1.13 V2A9-345 売上比較分析機能の表示内容改修（s-1136）by メーダーヴィ
'************************************************************************
	'■ 定数宣言
	CONST CON_TENPO_KBN_TENPO = 0

	'■ 変数宣言
	Dim aplngLogonKigyoCd	'ログオン企業CD
	Dim aplngTenpoCd		'店舗ｺｰﾄﾞ
	Dim apintFcMode			'FCモード(0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR)
	Dim apstrLogonUserId	'ログオンユーザID
	Dim apstrSysDate		'ｼｽﾃﾑ日付
	Dim apintError			'ｴﾗｰ処理ｺｰﾄﾞ
	'店舗データ
	Dim apstrTenpoDataTbl()	'店舗保存配列
	Dim apstrTenpoDataCnt	'店舗保存配列・件数
	Dim apintTenpoKbn		'店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
	'企業設定値
	Dim apstrKitenDay		'基点日
	Dim apstrDefYear		'初期表示年度
	Dim apstrDefMonth		'初期表示年月度
	Dim apstrDefDay			'初期表示年月日

'ﾄﾞﾘﾙﾀﾞｳﾝ用項目
Dim apstrCookieCount
Dim apstrDispCount
Dim apstrSeniMotoURL
Dim apstrBackURL                '自画面URL
Dim apintKensakuFlg				'検索実行ﾌﾗｸﾞ(0:検索しない/1:検索実行する)

'************************************************************************
'*	関数名	  : asMakehtml_Kensaku 
'*	機能概要  : Html作成
'*	引数	  : 無し
'*	備考	  :
'*	更新履歴  : Rev.11.8.1 新規作成 by 田坂
'*			  : Rev 18.8.6 No.18_035  売上カレンダーと売上比較分析の対象曜日に祝日項目の追加(s-831) by 松尾み
'************************************************************************
Sub asMakehtml_Kensaku()

	'ｾｯｼｮﾝ値の取得
	aplngLogonKigyoCd = CLng(Trim(CStr(Session("wk_ComCD"))))
	aplngTenpoCd	  = CLng(Trim(CStr(Session("wk_BrcCD"))))
	apstrSysDate	  = Left(cfSetDatetime(), 10)
    apintTenpoKbn	  = Session("Wk_ComType")
	apintFcMode       = CInt(Right(Session("PROCID"),1))
	apstrLogonUserId  = Session("LOGONID")
	
	'検索条件の日付ﾃﾞｰﾀ取得
	If Not afGetHiduke() Then
		Call asErrorHTML
		Exit Sub
	End If
	
	'【！必須！】HTML表示前の処理の最初に以下関数を必ず呼び出してください
	'■店舗一覧をワークに登録(本部、店舗いずれの場合でも行う)
	If Not cfCheckSelectBoxMaster(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, True) Then
		Exit Sub	
	End If
	
	'【任意】企業リストの存在チェック
	If Not cfIsExsistKigyoList(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, True) Then
		'企業リストが存在しません ⇒ エラー画面表示！？
'		Response.End()
	End If
	
	'【任意】店舗リストの存在チェック
	If Not cfIsExsistTenpoList(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, True) Then
		'店舗リストが存在しません ⇒ エラー画面表示！？
'		Response.End()
	End If

	'検索条件を設定
	apstrBackURL = "../" & SESSION("PROCID") & "/default.asp"
	Call asSetSearchItem()

%>

<div id="divKensakuMain" style="width:840px;">
<div id="divKensaku" class="divKensakuFrame">
    <form method="POST" name="frmKensaku" action="default.asp" id="idFrmKensaku" onsubmit="return false" target="_self">
	<table width="100%">
	<tr><td>

	    <table width="100%">
	        <tr>
<!-- 比較対象 -->
		        <td class="common_search_cell_header">
			        比較対象
		        </td>
        		<td class="cell_field">
<%
					select case Cstr(apintTenpoKbn)
					case CON_HONBU,CON_SV
%>
        				<input type="radio" name="rdoHikakuTaishou" id="rdoHikakuTaishou_1" value="<%= P_CON_HIKAKUTAISHOU_TENPO%>" checked="checked"/>
        				<label for="rdoHikakuTaishou_1">店舗</label>
        				<input type="radio" name="rdoHikakuTaishou" id="rdoHikakuTaishou_2" value="<%= P_CON_HIKAKUTAISHOU_HIDUKE%>"/>
        				<label for="rdoHikakuTaishou_2">日付</label>
<%
					case else
%>
        				<input type="radio" name="rdoHikakuTaishou" id="rdoHikakuTaishou_2" value="<%= P_CON_HIKAKUTAISHOU_HIDUKE%>" checked="checked"/>
        				<label for="rdoHikakuTaishou_2">日付</label>
<%
					end select
%>
        		</td>


				<% select case Session("PROCID") 
				   case P_CON_PROGRAM_ID_HONBU,P_CON_PROGRAM_ID_SVR
				%>
<!-- 分析グループ -->
					<%Call asMakeBunsekiGroupSelector()%>
				<% case P_CON_PROGRAM_ID_SEE,P_CON_PROGRAM_ID_SOR 'FCｼﾞｰFCｻﾞｰ %>
<!-- 企業名 -->
					<% select case Session("PROCID")%> 
						<% case P_CON_PROGRAM_ID_SEE 'FCｼﾞｰ %>
							<td class='common_search_cell_header'>企業名(R)</td>
						<% case P_CON_PROGRAM_ID_SOR 'FCｻﾞｰ %>
							<td class='common_search_cell_header'>企業名(E)</td>
					<% end select %>
					<td class='cell_field'>
					  <select id="idKigyoSelector" name="selKigyoList" class="sel_100per" style="display:none;"></select>
                      <input type="hidden" id="idSelect_Kigyo_FlagNoSelect"       value="1">
                      <input type="hidden" id="idSelect_Kigyo_NoSelectLabelType"  value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_KIGYO) %>">
					</td>
				<% end select %>
	        </tr>
<!-- 対象期間 -->
	        <tr>
		        <td class="common_search_cell_header" rowspan="4">
			        対象期間
		        </td>
<!-- 年度・月度・日 -->
		        <td class="cell_field">
			        <%
			        '条件選択ラジオボタン
			        '	引数1 : 初期選択値(1:年度 2:月度 3:日)
			        %>
			        <%Call csDateJyokenHtml(3)%>
		        </td>
				<% select case Session("PROCID") 
				   case P_CON_PROGRAM_ID_HONBU,P_CON_PROGRAM_ID_SVR
				%>
<!-- 出力店舗 -->
					<%Call asMakeTenpoSelector(11,21)%>
				<% case P_CON_PROGRAM_ID_SEE,P_CON_PROGRAM_ID_SOR 'FCｼﾞｰFCｻﾞｰ %>
<!-- 分析グループ -->
					<%Call asMakeBunsekiGroupSelector()%>
				<% end select %>
	        </tr>
	        <tr>
<!-- 単日指定・範囲指定 -->
		        <td class="cell_field">
			        <%
			        '期間選択ラジオボタン
			        '	引数1 : 初期選択値(1:単日指定 2:範囲指定)
			        %>
			        <%Call csDateKikanHtml(2)%>
		        </td>
<!-- 出力店舗 -->
				<% select case Session("PROCID") 
				   case P_CON_PROGRAM_ID_SEE,P_CON_PROGRAM_ID_SOR 'FCｼﾞｰFCｻﾞｰ 
				%>
					<%Call asMakeTenpoSelector(10,19)%>
				<% end select %>
	        </tr>
	        <tr>
<!-- 期間From -->
		        <td class="cell_field">
			        <%
			        '期間Fromセレクトボックス
					'	引数1  : 初期選択年(年度)
					'	引数2  : 初期選択年(月度)
					'	引数3  : 初期選択月(月度)
					'	引数4  : 初期選択年(日)
					'	引数5  : 初期選択月(日)
					'	引数6  : 初期選択日(日)
					'	引数7  : 選択可能最大年
					'	引数8  : 選択可能最最小
					'	引数9  : カレンダー表示位置(TOP)
					'	引数10 : カレンダー表示位置(LEFT)
					'	引数11 : カレンダー表示タイトル
			        %>
			        <%Call csDateFromHtml(apstrDefYear, Cint(left(apstrDefMonth,4)), Cint(right(apstrDefMonth,2)),Cint(left(apstrDefDay,4)), Cint(mid(apstrDefDay,6,2)), Cint(right(apstrDefDay,2)), Cint(left(apstrSysDate,4)), Cint(left(apstrSysDate,4))-URIAGE_YEARRANGE_PREV, 200, 100, "対象From")%>
		        </td>
				<%
				'期間Fromセレクト用hidden項目
				'	idTaCommon_MaxYear_Nendo_From   : 選択可能最大年(年度)
				'	idTaCommon_MinYear_Nendo_From   : 選択可能最小年(年度)
				'	idTaCommon_MaxYear_Gatsudo_From : 選択可能最大年(月度)
				'	idTaCommon_MinYear_Gatsudo_From : 選択可能最小年(月度)
				'	idTaCommon_MaxYear_Day_From     : 選択可能最大年(日)
				'	idTaCommon_MinYear_Day_From     : 選択可能最小年(日)
				%>
				<input type="hidden" id="idTaCommon_MaxYear_Nendo_From"   value="<%= apstrDefYear %>">
				<input type="hidden" id="idTaCommon_MinYear_Nendo_From"   value="<%= apstrDefYear - URIAGE_YEARRANGE_PREV %>">
				<input type="hidden" id="idTaCommon_MaxYear_Gatsudo_From" value="<%= left(apstrDefMonth,4) %>">
				<input type="hidden" id="idTaCommon_MinYear_Gatsudo_From" value="<%= left(apstrDefMonth,4) - URIAGE_YEARRANGE_PREV %>">
				<input type="hidden" id="idTaCommon_MaxYear_Day_From"     value="<%= left(apstrDefDay,4) %>">
				<input type="hidden" id="idTaCommon_MinYear_Day_From"     value="<%= left(apstrDefDay,4) - URIAGE_YEARRANGE_PREV %>">
	        </tr>
	        <tr>
<!-- 期間To -->
		        <td class="cell_field">
			        <%
			        '期間Toセレクトボックス
					'	引数1  : 初期選択年(年度)
					'	引数2  : 初期選択年(月度)
					'	引数3  : 初期選択月(月度)
					'	引数4  : 初期選択年(日)
					'	引数5  : 初期選択月(日)
					'	引数6  : 初期選択日(日)
					'	引数7  : 選択可能最大年
					'	引数8  : 選択可能最最小
					'	引数9  : カレンダー表示位置(TOP)
					'	引数10 : カレンダー表示位置(LEFT)
					'	引数11 : カレンダー表示タイトル
			        %>
			        <%Call csDateToHtml(apstrDefYear, Cint(left(apstrDefMonth,4)), Cint(right(apstrDefMonth,2)),Cint(left(apstrDefDay,4)), Cint(mid(apstrDefDay,6,2)), Cint(right(apstrDefDay,2)), Cint(left(apstrSysDate,4)), Cint(left(apstrSysDate,4))-URIAGE_YEARRANGE_PREV, 200, 100, "対象To")%>
		        </td>
				<%
				'期間Toセレクト用hidden項目
				'	idTaCommon_MaxYear_Nendo_To   : 選択可能最大年(年度)
				'	idTaCommon_MinYear_Nendo_To   : 選択可能最小年(年度)
				'	idTaCommon_MaxYear_Gatsudo_To : 選択可能最大年(月度)
				'	idTaCommon_MinYear_Gatsudo_To : 選択可能最小年(月度)
				'	idTaCommon_MaxYear_Day_To     : 選択可能最大年(日)
				'	idTaCommon_MinYear_Day_To     : 選択可能最小年(日)
				%>
				<input type="hidden" id="idTaCommon_MaxYear_Nendo_To"   value="<%= apstrDefYear %>">
				<input type="hidden" id="idTaCommon_MinYear_Nendo_To"   value="<%= apstrDefYear - URIAGE_YEARRANGE_PREV %>">
				<input type="hidden" id="idTaCommon_MaxYear_Gatsudo_To" value="<%= left(apstrDefMonth,4) %>">
				<input type="hidden" id="idTaCommon_MinYear_Gatsudo_To" value="<%= left(apstrDefMonth,4) - URIAGE_YEARRANGE_PREV %>">
				<input type="hidden" id="idTaCommon_MaxYear_Day_To"     value="<%= left(apstrDefDay,4) %>">
				<input type="hidden" id="idTaCommon_MinYear_Day_To"     value="<%= left(apstrDefDay,4) - URIAGE_YEARRANGE_PREV %>">
	        </tr>
<!-- 対象曜日 -->
	        <tr>
		        <td class="common_search_cell_header">
			        対象曜日
		        </td>
        		<td class="cell_field">
					<input type="checkbox" name="TaishouYoubi" id="chkTaishouYoubi_1" class="TaishouYoubi" value="<% cwStr(P_CON_TAISHOUYOUBI_SUNDAY) %>"/>
        			<label for="chkTaishouYoubi_1">日</label>
					<input type="checkbox" name="TaishouYoubi" id="chkTaishouYoubi_2" class="TaishouYoubi" value="<% cwStr(P_CON_TAISHOUYOUBI_MONDAY) %>"/>
        			<label for="chkTaishouYoubi_2">月</label>
					<input type="checkbox" name="TaishouYoubi" id="chkTaishouYoubi_3" class="TaishouYoubi" value="<% cwStr(P_CON_TAISHOUYOUBI_TUESDAY) %>"/>
        			<label for="chkTaishouYoubi_3">火</label>
					<input type="checkbox" name="TaishouYoubi" id="chkTaishouYoubi_4" class="TaishouYoubi" value="<% cwStr(P_CON_TAISHOUYOUBI_WEDNESDAY) %>"/>
        			<label for="chkTaishouYoubi_4">水</label>
					<input type="checkbox" name="TaishouYoubi" id="chkTaishouYoubi_5" class="TaishouYoubi" value="<% cwStr(P_CON_TAISHOUYOUBI_THURSDAY) %>"/>
        			<label for="chkTaishouYoubi_5">木</label>
					<input type="checkbox" name="TaishouYoubi" id="chkTaishouYoubi_6" class="TaishouYoubi" value="<% cwStr(P_CON_TAISHOUYOUBI_FRIDAY) %>"/>
        			<label for="chkTaishouYoubi_6">金</label>
					<input type="checkbox" name="TaishouYoubi" id="chkTaishouYoubi_7" class="TaishouYoubi" value="<% cwStr(P_CON_TAISHOUYOUBI_SATURDAY) %>"/>
        			<label for="chkTaishouYoubi_7">土</label>
                    <input type="checkbox" name="TaishouYoubi" id="chkTaishouYoubi_Holiday"        class="TaishouYoubi" value="<% cwStr(P_CON_TAISHOUYOUBI_HOLIDAY) %>"/>
        			<label for="chkTaishouYoubi_Holiday">祝</label>
                    <input type="checkbox" name="TaishouYoubi" id="chkTaishouYoubi_BeforeHoliday"  class="TaishouYoubi" value="<% cwStr(P_CON_TAISHOUYOUBI_BEFORE_HOLIDAY) %>"/>
        			<label for="chkTaishouYoubi_BeforeHoliday">祝前</label>
        		</td>
	        </tr>
<!-- 祝日売上比較設定 -->
	        <tr>
		        <td class="common_search_cell_header">
			        祝日売上比較設定
		        </td>
        		<td class="cell_field">
        			<input type="radio" name="rdoHoliday_HikakuSettei" id="rdoHoliday_Include" class="rdoHoliday_HikakuSettei"  value="<% cwStr(P_CON_HOLIDAY_INCLUDE) %>" checked="checked"/>
        			<label for="rdoHoliday_Include">祝日の売上を含める</label>
        			<input type="radio" name="rdoHoliday_HikakuSettei" id="rdoHoliday_Not_Include" class="rdoHoliday_HikakuSettei" value="<% cwStr(P_CON_HOLIDAY_NOT_INCLUDE) %>"/>
        			<label for="rdoHoliday_Not_Include">祝日の売上を含めない</label>
        		</td>
	        </tr>
<!-- 金額 -->
			<tr>
		        <td class="common_search_cell_header">
			        金額
		        </td>
				<td class="cell_field">
                    <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
					<input type="text" id="txtJunuriFrom" class="txtNum12 CommaEdit" maxlength="12"/> 円 ～
					<input type="text" id="txtJunuriTo" class="txtNum12 CommaEdit" maxlength="12"/> 円
                    <% Else %>
                    <div class="clearfix"> 
			            <div id="lblJunuriFrom" class="numberArea number12"></div>
                        <input type="hidden" id="txtJunuriFrom" name="" value="" />
                        <div class="lblTani"> 円 ～</div>
                        <div id="lblJunuriTo" class="numberArea number12"></div>
                        <input type="hidden" id="txtJunuriTo" name="" value="" />
                        <div class="lblTani"> 円</div>
                    </div>
                    <% End If %>
				</td>
	        </tr>
<!-- 予算 -->
			<tr>
		        <td class="common_search_cell_header">
			        予算
		        </td>
				<td class="cell_field">
                    <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
					<input type="text" id="txtYosanFrom" class="txtNum12 CommaEdit" maxlength="12"/> 円 ～
					<input type="text" id="txtYosanTo" class="txtNum12 CommaEdit" maxlength="12"/> 円
                    <% else %>
                    <div class="clearfix"> 
			            <div id="lblYosanFrom" class="numberArea number12"></div>
                        <input type="hidden" id="txtYosanFrom" name="" value="" />
                        <div class="lblTani"> 円 ～</div>
                        <div id="lblYosanTo" class="numberArea number12"></div>
                        <input type="hidden" id="txtYosanTo" name="" value="" />
                        <div class="lblTani"> 円</div>
                    </div>
                    <% End If %>
				</td>
	        </tr>
<!-- 客数 -->
			<tr>
		        <td class="common_search_cell_header">
			        客数
		        </td>
				<td class="cell_field">
                    <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
					<input type="text" id="txtKyakusuFrom" class="txtNum9 CommaEdit" maxlength="9"/> 人 ～
					<input type="text" id="txtKyakusuTo" class="txtNum9 CommaEdit" maxlength="9"/> 人
                    <% Else %>
                    <div class="clearfix"> 
                        <div id="lblKyakusuFrom" class="numberArea number9"></div>
                        <input type="hidden" id="txtKyakusuFrom" name="" value="" />
                        <div class="lblTani"> 人 ～</div>
                        <div id="lblKyakusuTo" class="numberArea number9"></div>
                        <input type="hidden" id="txtKyakusuTo" name="" value="" />
                        <div class="lblTani"> 人</div>
                    </div>
                    <% End If %>
				</td>
	        </tr>
<!-- 客数予算 -->
			<tr>
		        <td class="common_search_cell_header">
			        客数予算
		        </td>
				<td class="cell_field">
                    <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
					<input type="text" id="txtKyakusuYosanFrom" class="txtNum9 CommaEdit" maxlength="9"/> 人 ～
					<input type="text" id="txtKyakusuYosanTo" class="txtNum9 CommaEdit" maxlength="9"/> 人
                    <% Else %>
                    <div class="clearfix"> 
                        <div id="lblKyakusuYosanFrom" class="numberArea number9"></div>
                        <input type="hidden" id="txtKyakusuYosanFrom" name="" value="" />
                        <div class="lblTani"> 人 ～</div>
                        <div id="lblKyakusuYosanTo" class="numberArea number9"></div>
                        <input type="hidden" id="txtKyakusuYosanTo" name="" value="" />
                        <div class="lblTani"> 人</div>
                    </div>
                    <% End If %>
				</td>
	        </tr>
<!-- 比較項目 -->
	        <tr>
		        <td class="common_search_cell_header">
			        比較項目
		        </td>
        		<td class="cell_field">
<%
					Select Case Session("PROCID") 
					case P_CON_PROGRAM_ID_HONBU
%>
        			<input type="radio" name="rdoHikakuKoumoku" id="rdoHikakuKoumoku_1" value="<%= P_CON_HIKAKUKOUMOKU_SETTEIKOUMOKU%>" checked="checked"/>
        			<label for="rdoHikakuKoumoku_1">設定項目</label>
        			<input type="radio" name="rdoHikakuKoumoku" id="rdoHikakuKoumoku_2" value="<%= P_CON_HIKAKUKOUMOKU_ZENKOUMOKU%>"/>
        			<label for="rdoHikakuKoumoku_2">全項目</label>
					<label>　※日計比較でのみ有効</label>
<%
					case else
%>
        			<input type="radio" name="rdoHikakuKoumoku" id="Radio1" value="<%= P_CON_HIKAKUKOUMOKU_SETTEIKOUMOKU%>" disabled="disabled"/>
        			<label for="rdoHikakuKoumoku_1">設定項目</label>
        			<input type="radio" name="rdoHikakuKoumoku" id="Radio2" value="<%= P_CON_HIKAKUKOUMOKU_ZENKOUMOKU%>" checked="checked"/>
        			<label for="rdoHikakuKoumoku_2">全項目</label>
					<label>　※日計比較でのみ有効</label>
<%
					end select
%>
        		</td>
	        </tr>
<!-- 表示順 -->
<%
			select case Cstr(apintTenpoKbn)
			case CON_HONBU,CON_SV
%>
	        <tr>
		        <td class="common_search_cell_header">
			        表示順
		        </td>
        		<td class="cell_field" colspan="3">
        			<input type="radio" name="rdoHyoujijun" id="rdoHyoujijun_1" value="<%= P_CON_HYOUJIJUN_JUNURI%>" checked="checked"/>
        			<label for="rdoHyoujijun_1">金額</label>
        			<input type="radio" name="rdoHyoujijun" id="rdoHyoujijun_2" value="<%= P_CON_HYOUJIJUN_YOSAN%>"/>
        			<label for="rdoHyoujijun_2">予算</label>
        			<input type="radio" name="rdoHyoujijun" id="rdoHyoujijun_3" value="<%= P_CON_HYOUJIJUN_KYAKUSU%>"/>
        			<label for="rdoHyoujijun_3">客数</label>
        			<input type="radio" name="rdoHyoujijun" id="rdoHyoujijun_4" value="<%= P_CON_HYOUJIJUN_KYAKUSUYOSAN%>"/>
        			<label for="rdoHyoujijun_4">客数予算</label>
        			<input type="radio" name="rdoHyoujijun" id="rdoHyoujijun_5" value="<%= P_CON_HYOUJIJUN_GYOUTAICD%>"/>
        			<label for="rdoHyoujijun_5">業態CD</label>
        			<input type="radio" name="rdoHyoujijun" id="rdoHyoujijun_6" value="<%= P_CON_HYOUJIJUN_TIKUCD%>"/>
        			<label for="rdoHyoujijun_6">地区CD</label>
        			<input type="radio" name="rdoHyoujijun" id="rdoHyoujijun_7" value="<%= P_CON_HYOUJIJUN_TENPOCD%>"/>
        			<label for="rdoHyoujijun_7">店舗CD</label>
        		</td>
	        </tr>
<%
			end select
%>
	    </table>

	</td></tr>
	<tr><td>

		<table align="right">
		<tr><td>
			<%'【！必須！】フォームのリセット後に共通関数"cfInitDateSelect"を呼び出してください%>
			<img src="<%= G_CON_IMG_BTN_SUB_RESET%>" alt="入力リセット" class="img_button img_right" id="imgReset">
	    </td></tr>
	    </table>

	</td></tr>
	</table>

	    <%
	    '【！必須！】共通セレクトボックスを利用する場合、以下のhiddenを必ず作成して下さい
	    '　　　　　　　※セレクトボックスと同じFORM内に設置するようにして下さい
	    %>
	    <input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcMode%>">
	    <input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngLogonKigyoCd%>">
	    <input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId%>">
	    <input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= CON_TENPO_KBN_TENPO%>">
	    <input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenDay%>">
		<input type="hidden" id="idSelect_Common_FormId"       name="Select_Common_FormId"       value="idFrmKensaku">

		<input type="hidden" name="hidSysYear" value="<% = DatePart("yyyy",now) %>">
		<input type="hidden" name="hidSysMonth" value="<% = DatePart("m",now) %>">
		<input type="hidden" name="hidSysDay" value="<% = DatePart("d",now) %>">
<%
		'画面遷移用hidden項目
		Call csMoveDisp_hiddenHtml(apstrDispCount,apstrCookieCount,"",apstrBackURL,apstrSeniMotoURL,apintKensakuFlg) 

		'セッションチェック用hidden項目
		Call csSessionCheck_hiddenHtml()
%>
    </form>
</div>
</div>


<%
'【！必須！】店舗検索レイヤーを利用する場合 ⇒ 以下プロシージャを必ず呼び出して下さい
Call csCreateTenpoSearchHtml()

End Sub

'************************************************************************
'*  関数名　　: Function afGetHiduke() 
'*  機能概要　: 企業マスタの設定値を取得
'*  引数　　　: 無し
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　　　:
'*  更新履歴　: Rev.11.8.1 新規作成 by 田坂
'*  更新履歴　: Rev.15.5.8 店舗の判断のバグ修正 by 佐藤
'************************************************************************
Function afGetHiduke()
	Dim xSql
	Dim xintTempCnt
	Dim xarrTempTbl()
	Dim xstrKessanM		'決算月
	Dim xstrKessanD		'決算日
	Dim xintNendoFlg	'年度ﾌﾗｸﾞ
	Dim xintGetudoFlg	'月度ﾌﾗｸﾞ
	Dim xintDefDay		'初期日付
	Dim xintGetsudo
    Dim xTemp
	
	'決算月・決算日を抽出
	xSql = ""
	xSql = xSql & "SELECT M_企業.決算月"
	xSql = xSql & "     , M_企業.決算日"
	xSql = xSql & "     , M_企業.年度ﾌﾗｸﾞ"
	xSql = xSql & "     , M_企業.月度ﾌﾗｸﾞ"
	If Cstr(apintTenpoKbn) <> CON_TENPO Then	
		xSql = xSql & "     , ISNULL(M_企業修正.売上初期日付, 0)"
	Else
		xSql = xSql & "     , ISNULL(M_企業修正.店舗売上初期日付, 0)"
	End If
	xSql = xSql & "  FROM M_企業"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_企業.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE M_企業.企業CD = " & aplngLogonKigyoCd
	Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempTbl, True)
		Case SQL_NG
			'ｴﾗｰ
			Call asOutputLogTxt("afGetHiduke","kensaku.asp",xSql,"")
			apintError = SQL_NG
			Exit Function
		Case SQL_DATA_NONE
			'検索ﾃﾞｰﾀ無し
			apintError = 1
			Exit Function
	End Select
	
	'取得企業情報をセット
	xstrKessanD   = Right("00" & xarrTempTbl(1,0),2)	'決算日
	xstrKessanM   = Right("00" & xarrTempTbl(0,0),2)	'決算月
	xintNendoFlg  = CInt(xarrTempTbl(2,0))				'年度ﾌﾗｸﾞ
	xintGetudoFlg = CInt(xarrTempTbl(3,0))				'月度ﾌﾗｸﾞ
	xintDefDay    = CInt(xarrTempTbl(4,0))				'初期日付
	
	'基点日の算出
	Call csGetGetudo(apstrSysDate, xstrKessanD ,xintGetudoFlg, xintGetsudo)
	Call csGetGetudoDate(xintGetsudo, xstrKessanD, xintGetudoFlg, apstrKitenDay, xTemp)
	
	'初期表示年月日を算出
	apstrDefDay = Format(DateAdd("d", (-1 * xintDefDay), apstrSysDate), "yyyy/mm/dd")
	'初期表示月度を算出
	Call csGetGetudo(apstrDefDay, xstrKessanD, xintGetudoFlg, apstrDefMonth)
	'初期表示年度を算出
	apstrDefYear = cfGetTaisyoNendo(apstrDefMonth, xstrKessanM, xstrKessanD, xintNendoFlg, xintGetudoFlg)
	
	'正常終了
	afGetHiduke = True
End Function

'************************************************************************
'*  関数名		: asMakeTenpoSelector
'*  機能概要	: 店舗セレクトボックスを生成
'*  引数		: vRowSpan：テーブル行数
'*  備考　		:
'*  更新履歴	: Rev.11.8.1 新規作成 by 田坂
'*			  : Rev 18.8.6 No.18_035  売上カレンダーと売上比較分析の対象曜日に祝日項目の追加(s-831) by 松尾み
'************************************************************************
Sub asMakeTenpoSelector(Byval vRowSpan,Byval vSize)
	select case Cstr(apintTenpoKbn)
	case CON_HONBU,CON_SV
%>
				<td class="cell_header_search TenpoSearchAreaOpener" rowspan="<% cwStr(vRowSpan) %>">
					店舗名<img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TA) %>" style="vertical-align:middle;width:35px;height:20px;">
				</td>
				<td class="cell_field cell_select_field" width="200px" rowspan="<% cwStr(vRowSpan) %>">
					<select id="idTenpoSelector" name="selTenpo" class="sel_100per" size="<% cwStr(vSize) %>" multiple style="display:none;">
					</select>
				</td>
<%
	end select
End Sub

'************************************************************************
'*  関数名		: asMakeBunsekiGroupSelector
'*  機能概要	: 分析グループセレクトボックスを生成
'*  引数		: vRowSpan：テーブル行数
'*  備考　		:
'*  更新履歴	: Rev.11.8.1 新規作成 by 田坂
'************************************************************************
Sub asMakeBunsekiGroupSelector()
	Dim xBunsekiGroupDataTbl()
	Dim xBunsekiGroupDataCnt

	'分析グループセレクトボックス内容取得
	select case Cstr(Session("Wk_ComType"))
	case CON_HONBU,CON_SV
		if not afGetBunsekiGroup(xBunsekiGroupDataTbl,xBunsekiGroupDataCnt) then
			exit sub
		end if
%>
<!-- 分析グループ -->
		        <td class="common_search_cell_header">
			        分析グループ
		        </td>
        		<td class="cell_field tdBunsekiGroup">
					<select id="selBunsekiGroup">
					</select>
        		</td>
<%
	end select
End Sub

'************************************************************************
'*  関数名　: afGetBunsekiGroup
'*  機能概要: 分析グループ取得
'*  引数　　: rBunsekiGroupDataTbl：結果が格納される配列
'*			: rBunsekiGroupDataCnt：検索結果レコード数 
'*  備考　　:
'*  更新履歴: Rev.11.8.1 新規作成 by 田坂
'************************************************************************
Function afGetBunsekiGroup(ByRef rBunsekiGroupDataTbl,ByRef rBunsekiGroupDataCnt)
	Dim xSql
	Dim xResult

	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "     分析ｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "     , 分析ｸﾞﾙｰﾌﾟ名称 "
	xSql = xSql & " FROM"
	xSql = xSql & "     MT_分析ｸﾞﾙｰﾌﾟ "
	xSql = xSql & " WHERE"
	xSql = xSql & "     企業CD = " & Session("wk_ComCD")

	'SQL実行
	xResult = cfMkArraySearchData(xSql,rBunsekiGroupDataCnt,rBunsekiGroupDataTbl,true)
	Select Case xResult
		Case SQL_NG
			Call asOutputLogTxt("afBunsekiGroup","kensaku.asp",xSql,"")
			asErrorHTML(P_CON_ERR_DATABASE_ERROR)
			Exit Function
	End Select
		
	afGetBunsekiGroup = True

End Function

Sub asSetSearchItem()
'************************************************************************
'*  関数名      : Sub asSetSearchItem() 
'*  機能概要    : 検索条件設定(画面遷移時)
'*  引数        : 無し
'*  備考        :
'*  更新履歴　  : Rev 11.7.26 新規作成  by 田坂
'************************************************************************
Dim xArr
Dim xBackFlg
Dim xBackURL

	'遷移回数取得
	Call cfMoveCount(apstrCookieCount, apstrDispCount)
	
	'戻りフラグ取得
	if request("hidBackflg") <> "" then
	    xBackFlg = request("hidBackflg")
	else
	    xBackFlg = 0
	end if
	
	'戻り先URL初期化
	xBackURL = ""
	
	'遷移回数が1回以上(遷移している場合)は、検索用Cookieから設定値を取得する
	If request("hidDispCount") <> "" Then
		'cookieより値取得
		Call cfGetCookieDdown(xBackFlg,apstrCookieCount,apstrDispCount,xArr)
		
		xBackURL = xArr("hidSeniMot")		  '遷移元URL設定

		'検索実行ﾌﾗｸﾞ
		apintKensakuFlg = xArr("nextSearchExecuteFlg")
		
%>
		<script type="text/javascript">
		$(function(){
			// 年度・月度・日
			$("#rdoDateJyoken_" + "<%=xArr("rdoDateJyoken")%>").attr('checked', 'checked');
			$("#rdoDateJyoken_" + "<%=xArr("rdoDateJyoken")%>").click();

			// 単日指定・範囲指定
			$("#rdoDateKikan_" + "<%=xArr("rdoDateKikan")%>").attr('checked', 'checked');
			$("#rdoDateKikan_" + "<%=xArr("rdoDateKikan")%>").click();
			
			//表示期間From
			$("#idFromYear").val(<%=xArr("selFromYear")%>);
			$("#idFromMonth").val("<%=xArr("selFromMonth")%>");
			$("#idFromDay").val("<%=xArr("selFromDay")%>");

			//表示期間To
			$("#idToYear").val(<%=xArr("selToYear")%>);
			$("#idToMonth").val("<%=xArr("selToMonth")%>");
			$("#idToDay").val("<%=xArr("selToDay")%>");
			
			//比較対象
			$("#rdoHikakuTaishou_" + "<%=xArr("rdoHikakuTaishou")%>").attr('checked', 'checked');
			$("input[name=rdoHikakuTaishou]:checked").click();
			
			//対象曜日
			<% dim i %>
			<% for i= 1 to 7 %>
				switch ('<%=xArr("chkTaishouYoubi_" & i)%>') {
				case "true":
					$("#chkTaishouYoubi_" + <%=i%>).attr('checked', true);
					break;
				case "false":
					$("#chkTaishouYoubi_" + <%=i%>).attr('checked', false);
					break;
				default:
				}
			<% next %>

            //対象曜日_祝
            switch ('<% cwStr(xArr("chkTaishouYoubi_Holiday")) %>') {
			case "true":
				$("#chkTaishouYoubi_Holiday").attr('checked', true);
				break;
			case "false":
				$("#chkTaishouYoubi_Holiday").attr('checked', false);
				break;
			default:
			}

			//対象曜日_祝前日
            switch ('<% cwStr(xArr("chkTaishouYoubi_BeforeHoliday")) %>') {
			case "true":
				$("#chkTaishouYoubi_BeforeHoliday").attr('checked', true);
				break;
			case "false":
				$("#chkTaishouYoubi_BeforeHoliday").attr('checked', false);
				break;
			default:
			}

		    //祝日売上比較設定
            if(<% cwStr(xArr("rdoHoliday_HikakuSettei")) %> == 1){
                $("#rdoHoliday_Include").attr('checked', 'checked');
		    }else{
                $("#rdoHoliday_Not_Include").attr('checked', 'checked');
		    }

			//純売（税込）From
			$("#txtJunuriFrom").val(<%=xArr("txtJunuriFrom")%>);

			//純売（税込）To
			$("#txtJunuriTo").val(<%=xArr("txtJunuriTo")%>);

			//予算From
			$("#txtYosanFrom").val(<%=xArr("txtYosanFrom")%>);

			//予算To
			$("#txtYosanTo").val(<%=xArr("txtYosanTo")%>);

			//客数From
			$("#txtKyakusuFrom").val(<%=xArr("txtKyakusuFrom")%>);

			//客数To
			$("#txtKyakusuTo").val(<%=xArr("txtKyakusuTo")%>);

			//客数予算From
			$("#txtKyakusuYosanFrom").val(<%=xArr("txtKyakusuYosanFrom")%>);

			//客数予算To
			$("#txtKyakusuYosanTo").val(<%=xArr("txtKyakusuYosanTo")%>);

			//比較項目
			$("#rdoHikakuKoumoku_" + "<%=xArr("rdoHikakuKoumoku")%>").attr('checked', 'checked');

			//表示順
			$("#rdoHyoujijun_" + "<%=xArr("rdoHyoujijun")%>").attr('checked', 'checked');
		})
		</script>
		<!-- 企業セレクトボックス -->
		<input type="hidden" id="idSelect_Kigyo_InitValue"    name="Select_Kigyo_InitValue"    value="<%=xArr("KigyoCd")%>">
		<!-- 店舗セレクトボックス -->
		<input type="hidden" id="idSelect_Tenpo_InitValue"    name="Select_Tenpo_InitValue"    value="<%=xArr("TenpoCd")%>">

		<!-- 分析グループセレクトボックス -->
		<input type="hidden" id="idSelect_BunsekiGroup_InitValue"    name="Select_BunsekiGroup_InitValue"    value="<%=xArr("selBunsekiGroup")%>">

		<!-- 実行コマンド -->
		<input type="hidden" id="ExecuteCommand" value="<%=xArr("ExecuteCommand")%>">


		<input type="hidden" id="reset_rdoDateJyoken" value="<%=xArr("rdoDateJyoken")%>">
		<input type="hidden" id="reset_rdoDateKikan" value="<%=xArr("rdoDateKikan")%>">
		<input type="hidden" id="reset_idFromYear" value=<%=xArr("selFromYear")%>>
		<input type="hidden" id="reset_idFromMonth" value="<%=xArr("selFromMonth")%>">
		<input type="hidden" id="reset_idFromDay" value="<%=xArr("selFromDay")%>">
		<input type="hidden" id="reset_idToYear" value=<%=xArr("selToYear")%>>
		<input type="hidden" id="reset_idToMonth" value="<%=xArr("selToMonth")%>">
		<input type="hidden" id="reset_idToDay" value="<%=xArr("selToDay")%>">
		<input type="hidden" id="reset_chkTaishouYoubi_1" value=<%=xArr("chkTaishouYoubi_1")%>>
		<input type="hidden" id="reset_chkTaishouYoubi_2" value=<%=xArr("chkTaishouYoubi_2")%>>
		<input type="hidden" id="reset_chkTaishouYoubi_3" value=<%=xArr("chkTaishouYoubi_3")%>>
		<input type="hidden" id="reset_chkTaishouYoubi_4" value=<%=xArr("chkTaishouYoubi_4")%>>
		<input type="hidden" id="reset_chkTaishouYoubi_5" value=<%=xArr("chkTaishouYoubi_5")%>>
		<input type="hidden" id="reset_chkTaishouYoubi_6" value=<%=xArr("chkTaishouYoubi_6")%>>
		<input type="hidden" id="reset_chkTaishouYoubi_7" value=<%=xArr("chkTaishouYoubi_7")%>>
        <input type="hidden" id="reset_chkTaishouYoubi_Holiday" value=<% cwStr(xArr("chkTaishouYoubi_Holiday")) %>>
		<input type="hidden" id="reset_chkTaishouYoubi_BeforeHoliday" value=<% cwStr(xArr("chkTaishouYoubi_BeforeHoliday")) %>>
        <input type="hidden" id="reset_rdoHoliday_HikakuSettei" value="<% cwStr(xArr("rdoHoliday_HikakuSettei")) %>">
		<input type="hidden" id="reset_txtJunuriFrom" value="<%=xArr("txtJunuriFrom")%>">
		<input type="hidden" id="reset_txtJunuriTo" value="<%=xArr("txtJunuriTo")%>">
		<input type="hidden" id="reset_txtYosanFrom" value="<%=xArr("txtYosanFrom")%>">
		<input type="hidden" id="reset_txtYosanTo" value="<%=xArr("txtYosanTo")%>">
		<input type="hidden" id="reset_txtKyakusuFrom" value="<%=xArr("txtKyakusuFrom")%>">
		<input type="hidden" id="reset_txtKyakusuTo" value="<%=xArr("txtKyakusuTo")%>">
		<input type="hidden" id="reset_txtKyakusuYosanFrom" value="<%=xArr("txtKyakusuYosanFrom")%>">
		<input type="hidden" id="reset_txtKyakusuYosanTo" value="<%=xArr("txtKyakusuYosanTo")%>">
		<input type="hidden" id="reset_rdoHikakuKoumoku" value="<%=xArr("rdoHikakuKoumoku")%>">
		<input type="hidden" id="reset_rdoHyoujijun" value="<%=xArr("rdoHyoujijun")%>">
<%
	End If
	
	'戻り遷移先URL設定
	Call csSetBackURL("",xBackFlg,xBackURL,apstrBackURL,apstrSeniMotoURL)
	
End Sub
%>

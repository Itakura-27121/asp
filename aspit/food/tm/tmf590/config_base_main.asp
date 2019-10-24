<!-- config_base_main -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE
'************************************************************************
%>
<%
'************************************************************************
'*	ファイル名		: config_base_main.asp
'*	版数			: 001
'*	機能概要		: 基本設定画面表示
'*	備考			: 
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　		: 2011/09/02 Rev 11.9.2   勤怠応援先人件費対応 by 橋本
'*	　　　　		: Rev 11.12.14 新勤怠管理対応 by 高木
'*	　　　　		: Rev 12.4.6   新勤怠管理(2次) 「合計シフト人数表示」項目追加 by 高木
'*	　　　　		: Rev 12.7.2   人件費表示時給者・日給者・月給者初期値変更 by 西野
'*	　　　　		: Rev 12.9.21  新勤怠管理(4次) 項目追加(ｺﾒﾝﾄ入力方法、ﾒｰﾙﾊﾟｽﾜｰﾄﾞ)、仕様追加 by 高木
'*	　　　　		: Rev 14.4.24  日付切替区分追加 by 樋野
'*	　　　　		: Rev 14.7.15  勤怠データ（時間）の端数処理機能追加 by 安田
'*	　　　　		: Rev 14.8.27  研修情報項目の追加 by 藤本
'*	　　　　		: Rev 14.10.17  人件費累計開始日の追加 by 藤本
'*	　　　　		: Rev 14.12.12  勤怠改修４次 by 内田
'*	　　　　		: Rev 15.6.8   応援交通費対応 by 田中
'*	　　　　		: Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xintKintaiShimebiShain		'締日
Dim xintKintaiGatsudoFlgShain	'月度ﾌﾗｸﾞ
Dim xintKintaiShimebiPA			'締日PA
Dim xintKintaiGatsudoFlgPA		'月度ﾌﾗｸﾞPA
Dim xstrJinkenRuikeiKaishi		'人件費累計開始日
Dim xstrJinkenRuikeiKaishiPA	'人件費累計開始日PA
Dim xstrDayChangeTime			'日付切替時刻
Dim xstrDayChangeTime_Hour		'日付切替時刻(時)
Dim xstrDayChangeTime_Minute	'日付切替時刻(分)
Dim xintStaffRegistCheckFlg		'本部承認区分
Dim xintModifyWebKbn			'WEB修正区分
Dim xintModifyExeKbn			'EXE修正区分
Dim xintShukkinTime				'出勤時間
Dim xintTaikinTime				'退勤時間
Dim xintKyukeiTime				'休憩時間
Dim xintKyukeiMarume			'休憩時間まるめ区分
Dim xintJinkenhiMarume			'人件費まるめ区分
Dim xintJinkenhiHasuu			'金額計算端数
Dim xintJinkenhiJikyu			'人件費表示時給者
Dim xintJinkenhiNikkyu			'人件費表示日給者
Dim xintJinkenhiGekkyu			'人件費表示月給者
Dim xintGekkyuKeijo				'月給計上
Dim xintTravelCostKeijo			'交通費計上
Dim xintTravelCost  			'応援交通費
Dim xintTravelCostFutan  		'応援交通費負担

Dim xintKensyuKanryogo			'研修完了後の処理内容
Dim xintRdoKensyuKikan_Syain	'研修期間の形態種（社員）
Dim xintRdoKensyuKikan_Part		'研修期間の形態種（パート）
Dim xintRdoKensyuKikan_Arbeit	'研修期間の形態種（アルバイト）
Dim xintGatuhiTanni_Syain		'研修期間の月or日単位（社員）
Dim xintGatuhiTanni_Part		'研修期間の月or日単位（パート）
Dim xintGatuhiTanni_Arbeit		'研修期間の月or日単位（アルバイト）
Dim xintKensyuKikan_Syain		'研修期間（社員）
Dim xintKensyuKikan_Part		'研修期間（パート）
Dim xintKensyuKikan_Arbeit		'研修期間（アルバイト）

Dim xintKyukeiDakokuKbn			'休憩打刻区分
Dim xstrKyukeiConfigTime1		'休憩設定時間1
Dim xstrKyukeiConfigTime2		'休憩設定時間2
Dim xintTaikinTimeKbn			'退勤時間設定区分
Dim xstrCountNm1				'ｶｳﾝﾄ1名称
Dim xstrCountNm2				'ｶｳﾝﾄ2名称
Dim xstrCountNm3				'ｶｳﾝﾄ3名称

Dim xintOutputTime_Tani			'出力時間区分
Dim xintAnalyzeTime_Tani		'分析時間単位
Dim xstrShiftBeginTime			'開始時間
Dim xstrShiftBeginTime_Hour		'開始時間(時)
Dim xstrShiftBeginTime_Minute	'開始時間(分)
Dim xstrShiftEndTime			'終了時間
Dim xstrShiftEndTime_Hour		'終了時間(時)
Dim xstrShiftEndTime_Minute		'終了時間(分)
Dim xintNeedCountKbn			'必要人数区分

Dim xintKintaiShuseiKbn			'勤怠修正区分
Dim xintKintaiOuenKbn			'勤怠応援区分
Dim xintFCTenpoKbn				'ＦＣ店舗設定

Dim xintJinkenhiTekiyou			'人件費適用区分
Dim xintShiftHaneiFlg			'ｼﾌﾄ反映ﾌﾗｸﾞ
Dim xintDayChangeKbn			'日付切替区分

Dim xintDataCheckFlg			'勤怠データ確認単位
Dim xintShinseiKaishiKbn		'シフト申請（開始区分）
Dim xintShinseiKikanKbn			'シフト申請（期間区分）
Dim xintWeekStartDay			'週初曜日
Dim xintShinseiKigen			'申請期限
Dim xintShinseiKigenKbn			'申請期限区分
Dim xintTotalShiftNinzuKbn		'合計シフト人数表示区分
Dim xintCommentInputType		'コメント入力方法
Dim xintMailPassword			'メールパスワード

Dim xintBusyoKanriTaniFlg       '部署管理単位
Dim xintJikanHyoujiMethod       '時間表示方法

Dim xintJinkenRuikeiKaishi
Dim xintJinkenRuikeiKaishiPA

	'勤怠基本マスタ
	If apKintaiCnt = 0 Then
		xintKintaiShimebiShain = 99
		xintKintaiGatsudoFlgShain = 0
		xintKintaiShimebiPA = 99
		xintKintaiGatsudoFlgPA = 0
		xintJinkenRuikeiKaishi = 1
		xintJinkenRuikeiKaishiPA = 1
		xstrDayChangeTime_Hour = "00"
		xstrDayChangeTime_Minute = "00"
		xintStaffRegistCheckFlg = 0
		xintModifyWebKbn = 0
		xintModifyExeKbn = 0
		xintShukkinTime = 1
		xintKyukeiTime = 1
		xintKyukeiMarume = 0
		xintJinkenhiMarume = 0
		xintJinkenhiHasuu = 0
		xintJinkenhiJikyu = 1
		xintJinkenhiNikkyu = 1
		xintJinkenhiGekkyu = 1
		xintGekkyuKeijo = 0
		xintTravelCostKeijo = 0
        xintTravelCost = 1
        xintTravelCostFutan = 0
		xintKensyuKanryogo = 0
		xintRdoKensyuKikan_Syain = 0
		xintRdoKensyuKikan_Part = 0
		xintRdoKensyuKikan_Arbeit = 0
		xintGatuhiTanni_Syain = 0
		xintGatuhiTanni_Part = 0
		xintGatuhiTanni_Arbeit = 0
		xintKensyuKikan_Syain = 0
		xintKensyuKikan_Part = 0
		xintKensyuKikan_Arbeit = 0
		xintKyukeiDakokuKbn = 0
		xstrKyukeiConfigTime1 = "00"
		xstrKyukeiConfigTime2 = "00"
		xintTaikinTimeKbn = 0
		xstrCountNm1 = ""
		xstrCountNm2 = ""
		xstrCountNm3 = ""
		xintJinkenhiTekiyou = 0
		xintShiftHaneiFlg = 0
		xintDayChangeKbn = 0
		xintTaikinTime = 1
        xintBusyoKanriTaniFlg = 0
        xintJikanHyoujiMethod = 1
	Else
		xintKintaiShimebiShain = CLng(cfNullToDefault(apKintaiTbl(0, 0), 1))
		xintKintaiGatsudoFlgShain = CLng(cfNullToZero(apKintaiTbl(1, 0)))
		xintKintaiShimebiPA = CLng(cfNullToDefault(apKintaiTbl(2, 0), 1))
		xintKintaiGatsudoFlgPA = CLng(cfNullToZero(apKintaiTbl(3, 0)))
		xstrJinkenRuikeiKaishi = Right("0" & CStr(cfNullToZero(apKintaiTbl(39, 0))),2)  'ゼロ埋め
		xstrJinkenRuikeiKaishiPA = Right("0" & CStr(cfNullToZero(apKintaiTbl(40, 0))) ,2)  'ゼロ埋め
		xstrDayChangeTime = cfNullToDefault(apKintaiTbl(4, 0), "00:00")
		Call csConvertTimeToHM(xstrDayChangeTime, xstrDayChangeTime_Hour, xstrDayChangeTime_Minute)
		xintStaffRegistCheckFlg = CLng(cfNullToZero(apKintaiTbl(5, 0)))
		xintModifyWebKbn = CLng(cfNullToZero(apKintaiTbl(6, 0)))
		xintModifyExeKbn = CLng(cfNullToZero(apKintaiTbl(7, 0)))
		xintShukkinTime = CLng(cfNullToDefault(apKintaiTbl(8, 0), 1))
		xintKyukeiTime = CLng(cfNullToDefault(apKintaiTbl(9, 0), 1))
		xintKyukeiMarume = CLng(cfNullToZero(apKintaiTbl(10, 0)))
		xintJinkenhiMarume = CLng(cfNullToZero(apKintaiTbl(11, 0)))
		xintJinkenhiHasuu = CLng(cfNullToZero(apKintaiTbl(12, 0)))
		xintJinkenhiJikyu = CLng(cfNullToZero(apKintaiTbl(13, 0)))
		xintJinkenhiNikkyu = CLng(cfNullToZero(apKintaiTbl(14, 0)))
		xintJinkenhiGekkyu = CLng(cfNullToZero(apKintaiTbl(15, 0)))
		xintGekkyuKeijo = CLng(cfNullToZero(apKintaiTbl(16, 0)))
		xintTravelCostKeijo = CLng(cfNullToZero(apKintaiTbl(17, 0)))
		xintKyukeiDakokuKbn = CLng(cfNullToZero(apKintaiTbl(18, 0)))
		xstrKyukeiConfigTime1 = CStr(cfZeroFmt(apKintaiTbl(19, 0), 2))
		xstrKyukeiConfigTime2 = CStr(cfZeroFmt(apKintaiTbl(20, 0), 2))
		xintTaikinTimeKbn = CLng(cfNullToZero(apKintaiTbl(21, 0)))
		xstrCountNm1 = CStr(apKintaiTbl(22, 0))
		xstrCountNm2 = CStr(apKintaiTbl(23, 0))
		xstrCountNm3 = CStr(apKintaiTbl(24, 0))
		xintJinkenhiTekiyou = CLng(cfNullToZero(apKintaiTbl(25, 0)))
		xintShiftHaneiFlg = CLng(cfNullToZero(apKintaiTbl(26, 0)))
		xintDayChangeKbn = CLng(cfNullToZero(apKintaiTbl(27, 0)))
	    xintTaikinTime = CLng(cfNullToDefault(apKintaiTbl(28, 0), 1))
		xintKensyuKanryogo = CLng(cfNullToZero(apKintaiTbl(29, 0)))
		xintRdoKensyuKikan_Syain = CLng(cfNullToZero(apKintaiTbl(30, 0)))
		xintGatuhiTanni_Syain = CLng(cfNullToZero(apKintaiTbl(31, 0)))
		xintKensyuKikan_Syain = CLng(cfNullToZero(apKintaiTbl(32, 0)))
		xintRdoKensyuKikan_Part = CLng(cfNullToZero(apKintaiTbl(33, 0)))
		xintGatuhiTanni_Part = CLng(cfNullToZero(apKintaiTbl(34, 0)))
		xintKensyuKikan_Part = CLng(cfNullToZero(apKintaiTbl(35, 0)))
		xintRdoKensyuKikan_Arbeit = CLng(cfNullToZero(apKintaiTbl(36, 0)))
		xintGatuhiTanni_Arbeit = CLng(cfNullToZero(apKintaiTbl(37, 0)))
		xintKensyuKikan_Arbeit = CLng(cfNullToZero(apKintaiTbl(38, 0)))
        xintTravelCost = CLng(cfNullToZero(apKintaiTbl(41, 0)))
        xintTravelCostFutan = CLng(cfNullToZero(apKintaiTbl(42, 0)))
        xintBusyoKanriTaniFlg = CLng(cfNullToZero(apKintaiTbl(43, 0)))
        xintJikanHyoujiMethod = CLng(cfNullToZero(apKintaiTbl(44, 0)))
	End If
	'シフト基本マスタ
	If apShiftCnt = 0 Then
		xintOutputTime_Tani = 0
		xintAnalyzeTime_Tani = 0
		xstrShiftBeginTime_Hour = "00"
		xstrShiftBeginTime_Minute = "00"
		xstrShiftEndTime_Hour = "00"
		xstrShiftEndTime_Minute = "00"
		xintNeedCountKbn = 0
		xintShinseiKaishiKbn = 0
		xintShinseiKikanKbn = 0
		xintWeekStartDay = 0
		xintCommentInputType = 0
		xintMailPassword = 0
	Else
		xintOutputTime_Tani = CLng(cfNullToZero(apShiftTbl(0, 0)))
		xintAnalyzeTime_Tani = CLng(cfNullToZero(apShiftTbl(1, 0)))
		xstrShiftBeginTime = cfNullToDefault(apShiftTbl(2, 0), "00:00")
		Call csConvertTimeToHM(xstrShiftBeginTime, xstrShiftBeginTime_Hour, xstrShiftBeginTime_Minute)
		xstrShiftEndTime = cfNullToDefault(apShiftTbl(3, 0), "00:00")
		Call csConvertTimeToHM(xstrShiftEndTime, xstrShiftEndTime_Hour, xstrShiftEndTime_Minute)
		xintNeedCountKbn = CLng(cfNullToZero(apShiftTbl(4, 0)))
		xintShinseiKaishiKbn = CLng(cfNullToZero(apShiftTbl(5, 0)))
		xintShinseiKikanKbn = CLng(cfNullToZero(apShiftTbl(6, 0)))
		xintWeekStartDay = CLng(cfNullToZero(apShiftTbl(7, 0)))
		xintCommentInputType = CLng(cfNullToZero(apShiftTbl(8, 0)))
		xintMailPassword = CLng(cfNullToZero(apShiftTbl(9, 0)))
	End If
	'企業修正マスタ
	If apKigyoShuseiCnt = 0 Then
		xintKintaiShuseiKbn = 0
		xintKintaiOuenKbn = 1
		xintFCTenpoKbn = 0
		xintDataCheckFlg = 0
		xintTotalShiftNinzuKbn = 0
	Else
		xintKintaiShuseiKbn = CLng(cfNullToZero(apKigyoShuseiTbl(0, 0)))
		'--- 勤怠基本ﾏｽﾀが無ければ
		If apKintaiCnt = 0 Then
			xintKintaiOuenKbn = 1
		else
			xintKintaiOuenKbn = CLng(cfNullToZero(apKigyoShuseiTbl(1, 0)))
		end if
		xintFCTenpoKbn = CLng(cfNullToZero(apKigyoShuseiTbl(2, 0)))
		xintDataCheckFlg = CLng(cfNullToZero(apKigyoShuseiTbl(3, 0)))
		xintTotalShiftNinzuKbn = CLng(cfNullToZero(apKigyoShuseiTbl(4, 0)))
	End If
	'シフトコントロールマスタ
	If apShiftCtrlCnt = 0 Then
		xintShinseiKigen = 0
		xintShinseiKigenKbn = 0
	Else
		xintShinseiKigen = CLng(cfNullToZero(apShiftCtrlTbl(0, 0)))
		xintShinseiKigenKbn = CLng(cfNullToZero(apShiftCtrlTbl(1, 0)))
	End If



%>




<form action="default.asp" method="post" name="frmMain" id="frmMain" onsubmit="return false">
	<table id="tblMain" class="tbl_radius tbl_shadow ">
	<tr>
		<td class="cell_header" nowrap>勤怠締日</td>
		<td class="cell_header cell_center" nowrap>社員</td>
		<td class="cell_field" colspan="3" nowrap>
			<select name="selKintaiShimebiShain" id="selKintaiShimebiShain" size="1" class="selNum4">
				<%	Call asMakeShimebiList(xintKintaiShimebiShain) %>
			</select>
			<input type="radio" name="rdoKintaiGatsudoFlgShain" id="rdoKintaiGatsudoFlgShain_0" value="0" <% = cfCompareToChecked(xintKintaiGatsudoFlgShain, 0) %>>
			<label for="rdoKintaiGatsudoFlgShain_0">開始月</label>
			<input type="radio" name="rdoKintaiGatsudoFlgShain" id="rdoKintaiGatsudoFlgShain_1" value="1" <% = cfCompareToChecked(xintKintaiGatsudoFlgShain, 1) %>>
			<label for="rdoKintaiGatsudoFlgShain_1">終了月</label>
		</td>
		<td class="cell_header cell_center" nowrap>ＰＡ</td>
		<td class="cell_field" nowrap>
			<select name="selKintaiShimebiPA" id="selKintaiShimebiPA" size="1" class="selNum4">
				<%	Call asMakeShimebiList(xintKintaiShimebiPA) %>
			</select>
			<input type="radio" name="rdoKintaiGatsudoFlgPA" id="rdoKintaiGatsudoFlgPA_0" value="0" <% = cfCompareToChecked(xintKintaiGatsudoFlgPA, 0) %>>
			<label for="rdoKintaiGatsudoFlgPA_0">開始月</label>
			<input type="radio" name="rdoKintaiGatsudoFlgPA" id="rdoKintaiGatsudoFlgPA_1" value="1" <% = cfCompareToChecked(xintKintaiGatsudoFlgPA, 1) %>>
			<label for="rdoKintaiGatsudoFlgPA_1">終了月</label>
		</td>
	</tr>
	<tr>
		<td class="cell_header" nowrap>
			<span id="btnJinkenhiRuikei" class="spanDescriptionLink">
				人件費累計開始日
			</span>
		</td>
		<td class="cell_header cell_center" nowrap>社員</td>
		<td class="cell_field" colspan="3" nowrap>
			<select name="selJinkenRuikeiKaisiGetuShain" id="selJinkenRuikeiKaisiGetuShain" size="1" class="selNum2">
	    		<%	Call csMakeNumberList(1, 12, 2, xstrJinkenRuikeiKaishi, null) %>
			</select>月度
			<span  style="padding-left:15px">（</span><span id="lblJinkenRuikeiKaisibiShain"></span><span>）</span>
		</td>
		<td class="cell_header cell_center" nowrap>ＰＡ</td>
		<td class="cell_field" nowrap>
			<select name="selJinkenRuikeiKaisiGetuPA" id="selJinkenRuikeiKaisiGetuPA" size="1" class="selNum2">
	    		<%	Call csMakeNumberList(1, 12, 2, xstrJinkenRuikeiKaishiPA, null) %>
			</select>月度
			<span  style="padding-left:15px">（</span><span id="lblJinkenRuikeiKaisibiPA"></span></span><span>）</span>
		</td>
		<input type="hidden" id="hidKintaiShimebiShain" value="<% = xintKintaiShimebiShain %>">
		<input type="hidden" id="hidKintaiShimebiPA" value="<% = xintKintaiShimebiPA %>">
	</tr>
	<tr>
		<td class="cell_header" nowrap>
			<span id="btnDaySwitch" class="spanDescriptionLink">
				日付切替時刻
			</span>
		</td>
		<td class="cell_field" colspan="6" nowrap>
		    <div id="selDaySwitch" style="display:inline;">	
	    		<select name="selDayChangeTime_Hour" id="selDayChangeTime_Hour" size="1" class="selNum2"
	    		  onchange="asjOnchangeDayChange()">
	    			<%	Call csMakeNumberList2(0, 23, 2, xstrDayChangeTime_Hour, null) %>
	    		</select> ：
	    		<select name="selDayChangeTime_Minute" id="selDayChangeTime_Minute" size="1" class="selNum2"
	    		  onchange="asjOnchangeDayChange()">
	    			<%	Call csMakeNumberListStep(0, 45, 15, 2, xstrDayChangeTime_Minute, null, True) %>
		    	</select>
			</div>	
			<div id="rdoDaySwitch" style="display:inline;">			     
   		    	<input type="radio" name="rdoDayChangeKbn" id="rdoDayChangeKbn_0" value="0" <% = cfCompareToChecked(xintDayChangeKbn, 0) %>>
   		    	<label for="rdoDayChangeKbn_0">日付切替時刻までを前日として扱う</label>
   		    	<input type="radio" name="rdoDayChangeKbn" id="rdoDayChangeKbn_1" value="1" <% = cfCompareToChecked(xintDayChangeKbn, 1) %>>
   		    	<label for="rdoDayChangeKbn_1">日付切替時刻までを当日として扱う</label>
   			</div>			
		</td>
	</tr>
    <tr>
		<td class="cell_header" nowrap>部署管理単位</td>
		<td class="cell_field" colspan="6" nowrap>
			<input type="radio" name="rdoBusyoKanriTaniFlg" id="rdoBusyoKanriTaniFlg_0" value="0" <% = cfCompareToChecked(xintBusyoKanriTaniFlg, 0) %>>
			<label for="rdoBusyoKanriTaniFlg_0">企業単位で管理</label>
			<input type="radio" name="rdoBusyoKanriTaniFlg" id="rdoBusyoKanriTaniFlg_1" value="1" <% = cfCompareToChecked(xintBusyoKanriTaniFlg, 1) %>>
			<label for="rdoBusyoKanriTaniFlg_1">店舗単位で管理</label>
		</td>
	</tr>
	<tr>
		<td class="cell_header" nowrap>従業員登録確認機能</td>
		<td class="cell_field" colspan="6" nowrap>
			<input type="radio" name="rdoStaffRegistCheckFlg" id="rdoStaffRegistCheckFlg_0" value="0" <% = cfCompareToChecked(xintStaffRegistCheckFlg, 0) %>>
			<label for="rdoStaffRegistCheckFlg_0">使用しない</label>
			<input type="radio" name="rdoStaffRegistCheckFlg" id="rdoStaffRegistCheckFlg_1" value="1" <% = cfCompareToChecked(xintStaffRegistCheckFlg, 1) %>>
			<label for="rdoStaffRegistCheckFlg_1">使用する</label>
		</td>
	</tr>
	<tr>
		<td class="cell_header" rowspan="2" nowrap>勤怠データ修正<br>(店舗起動時)</td>
		<td class="cell_header cell_center" nowrap>WEB修正</td>
		<td class="cell_field"  colspan="3" nowrap>
			<input type="radio" name="rdoModifyWebKbn" id="rdoModifyWebKbn_0" value="0" <% = cfCompareToChecked(xintModifyWebKbn, 0) %>>
			<label for="rdoModifyWebKbn_0">修正可</label>
			<input type="radio" name="rdoModifyWebKbn" id="rdoModifyWebKbn_1" value="1" <% = cfCompareToChecked(xintModifyWebKbn, 1) %>>
			<label for="rdoModifyWebKbn_1">PAのみ修正可</label>
			<input type="radio" name="rdoModifyWebKbn" id="rdoModifyWebKbn_2" value="2" <% = cfCompareToChecked(xintModifyWebKbn, 2) %>>
			<label for="rdoModifyWebKbn_2">修正不可</label>
		</td>
		<td class="cell_header cell_center" nowrap>ﾛｰｶﾙ修正</td>
		<td class="cell_field" nowrap>
			<input type="radio" name="rdoModifyExeKbn" id="rdoModifyExeKbn_0" value="0" <% = cfCompareToChecked(xintModifyExeKbn, 0) %>>
			<label for="rdoModifyExeKbn_0">修正可</label>
			<input type="radio" name="rdoModifyExeKbn" id="rdoModifyExeKbn_1" value="1" <% = cfCompareToChecked(xintModifyExeKbn, 1) %>>
			<label for="rdoModifyExeKbn_1">PAのみ修正可</label>
			<input type="radio" name="rdoModifyExeKbn" id="rdoModifyExeKbn_2" value="2" <% = cfCompareToChecked(xintModifyExeKbn, 2) %>>
			<label for="rdoModifyExeKbn_2">修正不可</label>
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>社員表示</td>
		<td class="cell_field" colspan="5" nowrap>
			<input type="radio" name="rdoKintaiShuseiKbn" id="rdoKintaiShuseiKbn_0" value="0" <% = cfCompareToChecked(xintKintaiShuseiKbn, 0) %>>
			<label for="rdoKintaiShuseiKbn_0">表示</label>
			<input type="radio" name="rdoKintaiShuseiKbn" id="rdoKintaiShuseiKbn_1" value="1" <% = cfCompareToChecked(xintKintaiShuseiKbn, 1) %>>
			<label for="rdoKintaiShuseiKbn_1">非表示</label>
		</td>
	</tr>
	<tr>
		<td class="cell_header" nowrap>勤怠データ確認単位</td>
		<td class="cell_field" colspan="6" nowrap>
			<input type="radio" name="rdoDataCheckFlg" id="rdoDataCheckFlg_0" value="0" <% = cfCompareToChecked(xintDataCheckFlg, 0) %>>
			<label for="rdoDataCheckFlg_0">なし</label>
			<input type="radio" name="rdoDataCheckFlg" id="rdoDataCheckFlg_3" value="3" <% = cfCompareToChecked(xintDataCheckFlg, 3) %>>
			<label for="rdoDataCheckFlg_3">店舗</label>
			<input type="radio" name="rdoDataCheckFlg" id="rdoDataCheckFlg_1" value="1" <% = cfCompareToChecked(xintDataCheckFlg, 1) %>>
			<label for="rdoDataCheckFlg_1">店舗（従業員ごとの確認機能付き）</label>
			<input type="radio" name="rdoDataCheckFlg" id="rdoDataCheckFlg_2" value="2" <% = cfCompareToChecked(xintDataCheckFlg, 2) %>>
			<label for="rdoDataCheckFlg_2">社員/PA</label>
		</td>
	</tr>
	<tr>
		<td width="122px" class="cell_header" nowrap>
			<span id="btnHasuShoriSwitch" class="spanDescriptionLink">
				端数処理
			</span>
		</td>
		<td width="79px" class="cell_header cell_center" nowrap>出勤時間</td>
		<td width="100px" class="cell_field" nowrap>
			<select name="selShukkinTime" id="selShukkinTime" size="1" class="selNum2">
				<option value="1" <% = cfCompareToSelected(xintShukkinTime, 1) %>>1</option>
				<option value="5" <% = cfCompareToSelected(xintShukkinTime, 5) %>>5</option>
				<option value="6" <% = cfCompareToSelected(xintShukkinTime, 6) %>>6</option>
				<option value="10" <% = cfCompareToSelected(xintShukkinTime, 10) %>>10</option>
				<option value="15" <% = cfCompareToSelected(xintShukkinTime, 15) %>>15</option>
				<option value="30" <% = cfCompareToSelected(xintShukkinTime, 30) %>>30</option>
				<option value="60" <% = cfCompareToSelected(xintShukkinTime, 60) %>>60</option>
1			</select> 分
		</td>
		<td width="79px" class="cell_header cell_center" nowrap>退勤時間</td>
		<td width="87px" class="cell_field" nowrap>
			<select name="selTaikinTime" id="selTaikinTime" size="1" class="selNum2">
				<option value="1" <% = cfCompareToSelected(xintTaikinTime, 1) %>>1</option>
				<option value="5" <% = cfCompareToSelected(xintTaikinTime, 5) %>>5</option>
				<option value="6" <% = cfCompareToSelected(xintTaikinTime, 6) %>>6</option>
				<option value="10" <% = cfCompareToSelected(xintTaikinTime, 10) %>>10</option>
				<option value="15" <% = cfCompareToSelected(xintTaikinTime, 15) %>>15</option>
				<option value="30" <% = cfCompareToSelected(xintTaikinTime, 30) %>>30</option>
				<option value="60" <% = cfCompareToSelected(xintTaikinTime, 60) %>>60</option>
1			</select> 分
		</td>
		<td width="65px" class="cell_header cell_center" nowrap>休憩時間</td>
		<td width="238px" class="cell_field" nowrap>
			<select name="selKyukeiTime" id="selKyukeiTime" size="1" class="selNum2">
				<option value="1" <% = cfCompareToSelected(xintKyukeiTime, 1) %>>1</option>
				<option value="5" <% = cfCompareToSelected(xintKyukeiTime, 5) %>>5</option>
				<option value="6" <% = cfCompareToSelected(xintKyukeiTime, 6) %>>6</option>
				<option value="10" <% = cfCompareToSelected(xintKyukeiTime, 10) %>>10</option>
				<option value="15" <% = cfCompareToSelected(xintKyukeiTime, 15) %>>15</option>
				<option value="30" <% = cfCompareToSelected(xintKyukeiTime, 30) %>>30</option>
				<option value="60" <% = cfCompareToSelected(xintKyukeiTime, 60) %>>60</option>
			</select> 分
			<input type="radio" name="rdoKyukeiMarume" id="rdoKyukeiMarume_0" value="0" <% = cfCompareToChecked(xintKyukeiMarume, 0) %>>
			<label for="rdoKyukeiMarume_0">前後</label>
			<input type="radio" name="rdoKyukeiMarume" id="rdoKyukeiMarume_1" value="1" <% = cfCompareToChecked(xintKyukeiMarume, 1) %>>
			<label for="rdoKyukeiMarume_1">前</label>
			<input type="radio" name="rdoKyukeiMarume" id="rdoKyukeiMarume_2" value="2" <% = cfCompareToChecked(xintKyukeiMarume, 2) %>>
			<label for="rdoKyukeiMarume_2">後</label>
		</td>
	</tr>
    <tr>
		<td width="122px" class="cell_header" nowrap>
			<span id="btnJikanHyoujiMethodSwitch" class="spanDescriptionLink">
				時間表示方法
			</span>
		</td>
		<td class="cell_field" colspan="6" nowrap>
			<input type="radio" name="rdoJikanHyoujiMethod" id="rdoJikanHyoujiMethod_1" value="1" <% = cfCompareToChecked(xintJikanHyoujiMethod, 1) %>>
			<label for="rdoJikanHyoujiMethod_1">１０進法表示(99.99時間)</label>
			<input type="radio" name="rdoJikanHyoujiMethod" id="rdoJikanHyoujiMethod_2" value="2" <% = cfCompareToChecked(xintJikanHyoujiMethod, 2) %>>
			<label for="rdoJikanHyoujiMethod_2">６０進法表示(時間:分)</label>
		</td>
	</tr>
	<tr>
		<td class="cell_header" rowspan="8" nowrap>人件費</td>
		<td class="cell_header cell_center" nowrap>人件費適用</td>
		<td class="cell_field" colspan="5" nowrap>
			<input type="radio" name="rdoJinkenhiTekiyou" id="rdoJinkenhiTekiyou_0" value="0" <% = cfCompareToChecked(xintJinkenhiTekiyou, 0) %>>
			<label for="rdoJinkenhiTekiyou_0">所属店舗情報</label>
			<input type="radio" name="rdoJinkenhiTekiyou" id="rdoJinkenhiTekiyou_1" value="1" <% = cfCompareToChecked(xintJinkenhiTekiyou, 1) %>>
			<label for="rdoJinkenhiTekiyou_1">応援先店舗情報</label>
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>人件費まるめ</td>
		<td class="cell_field"  colspan="3" nowrap>
			<input type="radio" name="rdoJinkenhiMarume" id="rdoJinkenhiMarume_0" value="0" <% = cfCompareToChecked(xintJinkenhiMarume, 0) %>>
			<label for="rdoJinkenhiMarume_0">日々まるめる</label>
			<input type="radio" name="rdoJinkenhiMarume" id="rdoJinkenhiMarume_1" value="1" <% = cfCompareToChecked(xintJinkenhiMarume, 1) %>>
			<label for="rdoJinkenhiMarume_1">月でまるめる</label>
		</td>
		<td class="cell_header cell_center" nowrap>人件費端数</td>
		<td class="cell_field" nowrap>
			<input type="radio" name="rdoJinkenhiHasuu" id="rdoJinkenhiHasuu_0" value="0" <% = cfCompareToChecked(xintJinkenhiHasuu, 0) %>>
			<label for="rdoJinkenhiHasuu_0">切り上げ</label>
			<input type="radio" name="rdoJinkenhiHasuu" id="rdoJinkenhiHasuu_2" value="2" <% = cfCompareToChecked(xintJinkenhiHasuu, 2) %>>
			<label for="rdoJinkenhiHasuu_2">四捨五入</label>
			<input type="radio" name="rdoJinkenhiHasuu" id="rdoJinkenhiHasuu_1" value="1" <% = cfCompareToChecked(xintJinkenhiHasuu, 1) %>>
			<label for="rdoJinkenhiHasuu_1">切り捨て</label>
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>人件費表示</td>
		<td class="cell_field" colspan="5" nowrap>
			<input type="checkbox" name="chkJinkenhiJikyu" id="chkJinkenhiJikyu" value="1" <% = cfCompareToChecked(xintJinkenhiJikyu, 1) %>>
			<label for="chkJinkenhiJikyu">時給者</label>
			<input type="checkbox" name="chkJinkenhiNikkyu" id="chkJinkenhiNikkyu" value="1" <% = cfCompareToChecked(xintJinkenhiNikkyu, 1) %>>
			<label for="chkJinkenhiNikkyu">日給者</label>
			<input type="checkbox" name="chkJinkenhiGekkyu" id="chkJinkenhiGekkyu" value="1" <% = cfCompareToChecked(xintJinkenhiGekkyu, 1) %>>
			<label for="chkJinkenhiGekkyu">月給者</label>
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>月給計上</td>
		<td class="cell_field" colspan="5" nowrap>
			<input type="radio" name="rdoGekkyuKeijo" id="rdoGekkyuKeijo_0" value="0" <% = cfCompareToChecked(xintGekkyuKeijo, 0) %>>
			<label for="rdoGekkyuKeijo_0">対象月の日数で日割</label>
			<input type="radio" name="rdoGekkyuKeijo" id="rdoGekkyuKeijo_1" value="1" <% = cfCompareToChecked(xintGekkyuKeijo, 1) %>>
			<label for="rdoGekkyuKeijo_1">月末日に一括計上</label>
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" rowspan="4" nowrap>交通費</td>
		<td class="cell_header cell_center cell_noborder cell_border_bottom cell_border_right" nowrap>計上</td>
		<td class="cell_field cell_noborder cell_border_bottom cell_border_left" colspan="4" nowrap>
			<input type="radio" name="rdoTravelCostKeijo" id="rdoTravelCostKeijo_0" value="0" <% = cfCompareToChecked(xintTravelCostKeijo, 0) %>>
			<label for="rdoTravelCostKeijo_0">対象月の日数で日割</label>
			<input type="radio" name="rdoTravelCostKeijo" id="rdoTravelCostKeijo_1" value="1" <% = cfCompareToChecked(xintTravelCostKeijo, 1) %>>
			<label for="rdoTravelCostKeijo_1">月末日に一括計上</label>
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center cell_noborder cell_border_top cell_border_right" nowrap>企業上限設定</td>
		<td class="cell_field cell_noborder cell_border_top cell_border_left" colspan="4" nowrap>
			<input type="text" name="txtTravelCost" id="txtTravelCost" class="txtNum8" style="vertical-align:middle;" value="<% = cfZeroToNull(aplngTravelCost) %>" maxlength="8" />
			<span>円</span>
			<span id="btnTravelCost" style="cursor:pointer;">
				<img src="<% = P_CON_IMG_TANKA %>" id="imgTravelCost" alt="店舗個別設定" class="img_button" />
				<span class="btnLink">店舗個別設定</span>
			</span>
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center cell_noborder cell_border_top cell_border_right" nowrap>応援交通費</td>
		<td class="cell_field cell_noborder cell_border_bottom cell_border_left" colspan="4" nowrap>
			<input type="radio" name="rdoTravelCost" id="rdoTravelCost_1" value="1" <% = cfCompareToChecked(xintTravelCost, 1) %>>
			<label for="rdoTravelCost_1">応援時に自店交通費を加算する</label>
			<input type="radio" name="rdoTravelCost" id="rdoTravelCost_0" value="0" <% = cfCompareToChecked(xintTravelCost, 0) %>>
			<label for="rdoTravelCost_0">応援時に自店交通費を加算しない</label>
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center cell_noborder cell_border_top cell_border_right" nowrap>応援交通費負担</td>
		<td class="cell_field cell_noborder cell_border_bottom cell_border_left" colspan="4" nowrap>
			<input type="radio" name="rdoTravelCostFutan" id="rdoTravelCostFutan_0" value="0" <% = cfCompareToChecked(xintTravelCostFutan, 0) %>>
			<label for="rdoTravelCostFutan_0">応援元</label>
			<input type="radio" name="rdoTravelCostFutan" id="rdoTravelCostFutan_1" value="1" <% = cfCompareToChecked(xintTravelCostFutan, 1) %>>
			<label for="rdoTravelCostFutan_1">応援先</label>
		</td>
	</tr>
	<tr>
		<td class="cell_header" rowspan="3" nowrap>
			研修
		</td>
<!--
		<td class="cell_header cell_center cell_noborder" colspan="2" nowrap>
			<div id="btnKensyuKanryo">
				<span class="btnLink">研修完了時処理内容</span>
			</div>
		</td>
		<td class="cell_field cell_noborder" colspan="4" nowrap>
			<input type="radio" name="rdoKensyuKanryoji" id="rdoKensyuKanryoji_ONLY" value="0" <% = cfCompareToChecked(xintKensyuKanryogo, 0) %>>
			<label for="rdoKensyuKanryoji_ONLY">研修完了のみ</label>
			<input type="radio" name="rdoKensyuKanryoji" id="rdoKensyuKanryoji_ANDcalc" value="1" <% = cfCompareToChecked(xintKensyuKanryogo, 1) %>>
			<label for="rdoKensyuKanryoji_ANDcalc">研修完了および人件費再計算</label>
		</td>
	</tr>
	<tr>
-->
		<td class="cell_header cell_center" rowspan="3" nowrap>
			研修期間
		</td>
		<td class="cell_header cell_center" nowrap>
			社員
		</td>
		<td class="cell_field cell_noborder cell_border_left " colspan="3" nowrap>
			<span id="rdoKensyuKikan_Syain">
			<input type="radio" name="rdoKensyuKikan_Syain" id="rdoKensyuKikan_Syain_0" value="0" <% = cfCompareToChecked(xintRdoKensyuKikan_Syain, 0) %>>
			<label for="rdoKensyuKikan_Syain_0">在籍期間</label>
			<input type="radio" name="rdoKensyuKikan_Syain" id="rdoKensyuKikan_Syain_1" value="1" <% = cfCompareToChecked(xintRdoKensyuKikan_Syain, 1) %>>
			<label for="rdoKensyuKikan_Syain_1">勤務日数</label>
			<input type="radio" name="rdoKensyuKikan_Syain" id="rdoKensyuKikan_Syain_2" value="2" <% = cfCompareToChecked(xintRdoKensyuKikan_Syain, 2) %>>
			<label for="rdoKensyuKikan_Syain_2">勤務時間</label>
			</span>
		</td>
		<td class="cell_field cell_noborder" nowrap>
			<span id="idGatuhiTanni_Syain">
			<label for="rdoGatuhiTanni_Syain_0">
				<input type="radio" name="GatuhiTanni_Syain" id="rdoGatuhiTanni_Syain_0"
				 value="0" <% = cfCompareToChecked(xintGatuhiTanni_Syain, 0) %>>月
			</label>
			<label for="rdoGatuhiTanni_Syain_1">
				<input type="radio" name="GatuhiTanni_Syain" id="rdoGatuhiTanni_Syain_1"
				 value="1" <% = cfCompareToChecked(xintGatuhiTanni_Syain, 1) %>>日
			</label>
			</span>
			<span id="Label_Of_NYUUSYABIYORI_Syain">
			　　入社日より
			</span>
			<input type="text" name="KensyuKikan_Syain" id="KensyuKikan_Syain" class="txtNum3" style="vertical-align:middle;" value="<% = cfZeroToNull(xintKensyuKikan_Syain) %>" maxlength="3" />
			<span id="KensyuKikanLabel_Syain">
			</span>
			<input type="hidden" id="hidRdoKensyuKikan_Syain" value="<% = xintRdoKensyuKikan_Syain %>" />
			<input type="hidden" id="hidGatuhiTanni_Syain" value="<% = xintGatuhiTanni_Syain %>" />
			<input type="hidden" name="hidKensyuKikan_Syain" id="hidKensyuKikan_Syain_1" value="" />
			<input type="hidden" name="hidKensyuKikan_Syain" id="hidKensyuKikan_Syain_2" value="" />
			<input type="hidden" name="hidKensyuKikan_Syain" id="hidKensyuKikan_Syain_3" value="" />
			<input type="hidden" name="hidKensyuKikan_Syain" id="hidKensyuKikan_Syain_4" value="" />
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>
			パート
		</td>
		<td class="cell_field cell_noborder cell_border_bottom cell_border_left " colspan="3" nowrap>
			<span id="rdoKensyuKikan_Part">
			<input type="radio" name="rdoKensyuKikan_Part" id="rdoKensyuKikan_Part_0" value="0" <% = cfCompareToChecked(xintRdoKensyuKikan_Part, 0) %>>
			<label for="rdoKensyuKikan_Part_0">在籍期間</label>
			<input type="radio" name="rdoKensyuKikan_Part" id="rdoKensyuKikan_Part_1" value="1" <% = cfCompareToChecked(xintRdoKensyuKikan_Part, 1) %>>
			<label for="rdoKensyuKikan_Part_1">勤務日数</label>
			<input type="radio" name="rdoKensyuKikan_Part" id="rdoKensyuKikan_Part_2" value="2" <% = cfCompareToChecked(xintRdoKensyuKikan_Part, 2) %>>
			<label for="rdoKensyuKikan_Part_2">勤務時間</label>
			</span>
		</td>
		<td class="cell_field cell_noborder cell_border_bottom cell_border_left " nowrap>
			<span id="idGatuhiTanni_Part">
			<label for="rdoGatuhiTanni_Part_0">
				<input type="radio" name="GatuhiTanni_Part" id="rdoGatuhiTanni_Part_0"
				 value="0" <% = cfCompareToChecked(xintGatuhiTanni_Part, 0) %>>月
			</label>
			<label for="rdoGatuhiTanni_Part_1">
				<input type="radio" name="GatuhiTanni_Part" id="rdoGatuhiTanni_Part_1"
				 value="1" <% = cfCompareToChecked(xintGatuhiTanni_Part, 1) %>>日
			</label>
			</span>
			<span id="Label_Of_NYUUSYABIYORI_Part">
			　　入社日より
			</span>
			<input type="text" name="KensyuKikan_Part" id="KensyuKikan_Part" class="txtNum3" style="vertical-align:middle;" value="<% = cfZeroToNull(xintKensyuKikan_Part) %>" maxlength="3" />
			<span id="KensyuKikanLabel_Part">
			</span>
			<input type="hidden" id="hidRdoKensyuKikan_Part" value="<% = xintRdoKensyuKikan_Part %>" />
			<input type="hidden" id="hidGatuhiTanni_Part" value="<% = xintGatuhiTanni_Part %>" />
			<input type="hidden" name="hidKensyuKikan_Part" id="hidKensyuKikan_Part_1" value="" />
			<input type="hidden" name="hidKensyuKikan_Part" id="hidKensyuKikan_Part_2" value="" />
			<input type="hidden" name="hidKensyuKikan_Part" id="hidKensyuKikan_Part_3" value="" />
			<input type="hidden" name="hidKensyuKikan_Part" id="hidKensyuKikan_Part_4" value="" />
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>
			アルバイト
		</td>
		<td class="cell_field cell_noborder cell_border_bottom cell_border_left " colspan="3" nowrap>
			<span id="rdoKensyuKikan_Arbeit">
			<input type="radio" name="rdoKensyuKikan_Arbeit" id="rdoKensyuKikan_Arbeit_0" value="0" <% = cfCompareToChecked(xintRdoKensyuKikan_Arbeit, 0) %>>
			<label for="rdoKensyuKikan_Arbeit_0">在籍期間</label>
			<input type="radio" name="rdoKensyuKikan_Arbeit" id="rdoKensyuKikan_Arbeit_1" value="1" <% = cfCompareToChecked(xintRdoKensyuKikan_Arbeit, 1) %>>
			<label for="rdoKensyuKikan_Arbeit_1">勤務日数</label>
			<input type="radio" name="rdoKensyuKikan_Arbeit" id="rdoKensyuKikan_Arbeit_2" value="2" <% = cfCompareToChecked(xintRdoKensyuKikan_Arbeit, 2) %>>
			<label for="rdoKensyuKikan_Arbeit_2">勤務時間</label>
			</span>
		</td>
		<td class="cell_field cell_noborder cell_border_bottom cell_border_left " nowrap>
			<span id="idGatuhiTanni_Arbeit">
				<label for="rdoGatuhiTanni_Arbeit_0">
					<input type="radio" name="GatuhiTanni_Arbeit" id="rdoGatuhiTanni_Arbeit_0"
					 value="0" <% = cfCompareToChecked(xintGatuhiTanni_Arbeit, 0) %>>月
				</label>
				<label for="rdoGatuhiTanni_Arbeit_1">
					<input type="radio" name="GatuhiTanni_Arbeit" id="rdoGatuhiTanni_Arbeit_1"
					 value="1" <% = cfCompareToChecked(xintGatuhiTanni_Arbeit, 1) %>>日
				</label>
			</span>
			<span id="Label_Of_NYUUSYABIYORI_Arbeit">
			　　入社日より
			</span>
			<input type="text" name="KensyuKikan_Arbeit" id="KensyuKikan_Arbeit" class="txtNum3" style="vertical-align:middle;" value="<% = cfZeroToNull(xintKensyuKikan_Arbeit) %>" maxlength="3" />
			<span id="KensyuKikanLabel_Arbeit">
			</span>
			<input type="hidden" id="hidRdoKensyuKikan_Arbeit" value="<% = xintRdoKensyuKikan_Arbeit %>" />
			<input type="hidden" id="hidGatuhiTanni_Arbeit" value="<% = xintGatuhiTanni_Arbeit %>" />
			<input type="hidden" name="hidKensyuKikan_Arbeit" id="hidKensyuKikan_Arbeit_1" value="" />
			<input type="hidden" name="hidKensyuKikan_Arbeit" id="hidKensyuKikan_Arbeit_2" value="" />
			<input type="hidden" name="hidKensyuKikan_Arbeit" id="hidKensyuKikan_Arbeit_3" value="" />
			<input type="hidden" name="hidKensyuKikan_Arbeit" id="hidKensyuKikan_Arbeit_4" value="" />
		</td>
	</tr>
	
	<tr>
		<td class="cell_header cell_center" colspan="7" nowrap>タイムレコーダ情報</td>
	</tr>
	<tr>
		<td class="cell_header" nowrap>複数店舗打刻時</td>
		<td class="cell_field" colspan="6" nowrap>
			<input type="radio" name="rdoKintaiOuenKbn" id="rdoKintaiOuenKbn_0" value="0" <% = cfCompareToChecked(xintKintaiOuenKbn, 0) %>>
			<label for="rdoKintaiOuenKbn_0">最終データ更新</label>
			<input type="radio" name="rdoKintaiOuenKbn" id="rdoKintaiOuenKbn_1" value="1" <% = cfCompareToChecked(xintKintaiOuenKbn, 1) %>>
			<label for="rdoKintaiOuenKbn_1">全休憩</label>
			<input type="radio" name="rdoKintaiOuenKbn" id="rdoKintaiOuenKbn_2" value="2" <% = cfCompareToChecked(xintKintaiOuenKbn, 2) %>>
			<label for="rdoKintaiOuenKbn_2">前店応援</label>
			<input type="radio" name="rdoKintaiOuenKbn" id="rdoKintaiOuenKbn_3" value="3" <% = cfCompareToChecked(xintKintaiOuenKbn, 3) %>>
			<label for="rdoKintaiOuenKbn_3">後店応援</label>
		</td>
	</tr>
	<tr>
		<td class="cell_header" nowrap>休憩打刻支援</td>
		<td class="cell_field" colspan="6" nowrap>
			<input type="radio" name="rdoKyukeiDakokuKbn" id="rdoKyukeiDakokuKbn_1" value="1" <% = cfCompareToChecked(xintKyukeiDakokuKbn, 1) %>
			 onclick="asjOnclickKyukeiDakokuKbn()">
			<label for="rdoKyukeiDakokuKbn_1">あり</label>
			<input type="radio" name="rdoKyukeiDakokuKbn" id="rdoKyukeiDakokuKbn_0" value="0" <% = cfCompareToChecked(xintKyukeiDakokuKbn, 0) %>
			 onclick="asjOnclickKyukeiDakokuKbn()">
			<label for="rdoKyukeiDakokuKbn_0">なし</label>
			<span style="width:30px"></span>
			設定1：
			<select name="selKyukeiConfigTime1" id="selKyukeiConfigTime1" size="1" class="selNum2">
				<option value="0" <% = cfCompareToSelected(xstrKyukeiConfigTime1, 0) %>></option>
				<option value="15" <% = cfCompareToSelected(xstrKyukeiConfigTime1, 15) %>>15</option>
				<option value="30" <% = cfCompareToSelected(xstrKyukeiConfigTime1, 30) %>>30</option>
				<option value="45" <% = cfCompareToSelected(xstrKyukeiConfigTime1, 45) %>>45</option>
				<option value="60" <% = cfCompareToSelected(xstrKyukeiConfigTime1, 60) %>>60</option>
				<option value="90" <% = cfCompareToSelected(xstrKyukeiConfigTime1, 90) %>>90</option>
			</select> 分
			<span style="width:30px"></span>
			設定2：
			<select name="selKyukeiConfigTime2" id="selKyukeiConfigTime2" size="1" class="selNum2">
				<option value="0" <% = cfCompareToSelected(xstrKyukeiConfigTime2, 0) %>></option>
				<option value="15" <% = cfCompareToSelected(xstrKyukeiConfigTime2, 15) %>>15</option>
				<option value="30" <% = cfCompareToSelected(xstrKyukeiConfigTime2, 30) %>>30</option>
				<option value="45" <% = cfCompareToSelected(xstrKyukeiConfigTime2, 45) %>>45</option>
				<option value="60" <% = cfCompareToSelected(xstrKyukeiConfigTime2, 60) %>>60</option>
				<option value="90" <% = cfCompareToSelected(xstrKyukeiConfigTime2, 90) %>>90</option>
			</select> 分
		</td>
	</tr>
	<tr>
		<td class="cell_header" nowrap>出勤管理者退勤設定</td>
		<td class="cell_field" colspan="6" nowrap>
			<input type="radio" name="rdoTaikinTimeKbn" id="rdoTaikinTimeKbn_0" value="0" <% = cfCompareToChecked(xintTaikinTimeKbn, 0) %>>
			<label for="rdoTaikinTimeKbn_0">設定なし</label>
			<input type="radio" name="rdoTaikinTimeKbn" id="rdoTaikinTimeKbn_1" value="1" <% = cfCompareToChecked(xintTaikinTimeKbn, 1) %>>
			<label for="rdoTaikinTimeKbn_1">基本勤務時間</label>
			<input type="radio" name="rdoTaikinTimeKbn" id="rdoTaikinTimeKbn_2" value="2" <% = cfCompareToChecked(xintTaikinTimeKbn, 2) %>>
			<label for="rdoTaikinTimeKbn_2">シフト時間</label>
		</td>
	</tr>
	<tr>
		<td class="cell_header" rowspan="3" nowrap>カウント</td>
		<td class="cell_header cell_center" nowrap>名称１</td>
		<td class="cell_field" colspan="4" nowrap>
			<input type="text" name="txtCountNm1" id="txtCountNm1" class="txt_100per" value="<% = xstrCountNm1 %>" maxlength="10" />
		</td>
		<td class="cell_field" rowspan="3" align="center" valign"middle" nowrap>
			<div id="btnConfigTanka">
				<img src="<% = P_CON_IMG_TANKA %>" id="imgConfigTanka" alt="カウント単価設定" class="img_button" />
				<br />
				<span class="btnLink">カウント単価設定</span>
			</div>
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>名称２</td>
		<td class="cell_field" colspan="4" nowrap>
			<input type="text" name="txtCountNm2" id="txtCountNm2" class="txt_100per" value="<% = xstrCountNm2 %>" maxlength="10" />
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>名称３</td>
		<td class="cell_field" colspan="4" nowrap>
			<input type="text" name="txtCountNm3" id="txtCountNm3" class="txt_100per" value="<% = xstrCountNm3 %>" maxlength="10" />
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" colspan="7" nowrap>シフト項目</td>
	</tr>
	<tr>
		<td class="cell_header" nowrap>時間単位</td>
		<td class="cell_header cell_center" nowrap>出力時間</td>
		<td class="cell_field" colspan="3" nowrap>
			<input type="radio" name="rdoOutputTime_Tani" id="rdoOutputTime_Tani_0" value="0" <% = cfCompareToChecked(xintOutputTime_Tani, 0) %>>
			<label for="rdoOutputTime_Tani_0">精算時間</label>
			<input type="radio" name="rdoOutputTime_Tani" id="rdoOutputTime_Tani_1" value="1" <% = cfCompareToChecked(xintOutputTime_Tani, 1) %>>
			<label for="rdoOutputTime_Tani_1">ｵｰﾀﾞｰ時間</label>
		</td>
		<td class="cell_header cell_center" nowrap>分析時間</td>
		<td class="cell_field" nowrap>
			<input type="radio" name="rdoAnalyzeTime_Tani" id="rdoAnalyzeTime_Tani_0" value="0" <% = cfCompareToChecked(xintAnalyzeTime_Tani, 0) %>
			 onclick="asjOnclickAnalyzeTime_Tani()">
			<label for="rdoAnalyzeTime_Tani_0">時間単位</label>
			<input type="radio" name="rdoAnalyzeTime_Tani" id="rdoAnalyzeTime_Tani_1" value="1" <% = cfCompareToChecked(xintAnalyzeTime_Tani, 1) %>
			 onclick="asjOnclickAnalyzeTime_Tani()">
			<label for="rdoAnalyzeTime_Tani_1">時分単位</label>
		</td>
	</tr>
	<tr>
		<td class="cell_header" nowrap>シフト時間</td>
		<td class="cell_header cell_center" nowrap>開始時間</td>
		<td class="cell_field" colspan="3" nowrap>
			<select size="1" name="selShiftBeginTime_Hour" id="selShiftBeginTime_Hour" class="selNum2">
				<%	Call csMakeNumberList2(0, 23, 2, xstrShiftBeginTime_Hour, null) %>
			</select> ：
			<select size="1" name="selShiftBeginTime_Minute" id="selShiftBeginTime_Minute" class="selNum2">
				<%	Call csMakeNumberListStep(0, 30, 30, 2, xstrShiftBeginTime_Minute, null, True) %>
			</select>
		</td>
		<td class="cell_header cell_center" nowrap>終了時間</td>
		<td class="cell_field" nowrap>
			<select size="1" name="selShiftEndTime_Hour" id="selShiftEndTime_Hour" class="selNum2">
				<%	Call csMakeNumberList2(0, 23, 2, xstrShiftEndTime_Hour, null) %>
			</select> ：
			<select size="1" name="selShiftEndTime_Minute" id="selShiftEndTime_Minute" class="selNum2">
				<%	Call csMakeNumberListStep(0, 30, 30, 2, xstrShiftEndTime_Minute, null, True) %>
			</select>
		</td>
	</tr>
	<tr>
		<td class="cell_header" nowrap>必要人数計算区分</td>
		<td class="cell_field" colspan="6" nowrap>
			<input type="radio" name="rdoNeedCountKbn" id="rdoNeedCountKbn_0" value="0" <% = cfCompareToChecked(xintNeedCountKbn, 0) %>>
			<label for="rdoNeedCountKbn_0">標準生産性（人時売上高）</label>
			<input type="radio" name="rdoNeedCountKbn" id="rdoNeedCountKbn_1" value="1" <% = cfCompareToChecked(xintNeedCountKbn, 1) %>>
			<label for="rdoNeedCountKbn_1">勤怠実績</label>
			<input type="radio" name="rdoNeedCountKbn" id="rdoNeedCountKbn_2" value="2" <% = cfCompareToChecked(xintNeedCountKbn, 2) %>>
			<label for="rdoNeedCountKbn_2">確定人数</label>
			<input type="radio" name="rdoNeedCountKbn" id="rdoNeedCountKbn_3" value="3" <% = cfCompareToChecked(xintNeedCountKbn, 3) %>>
			<label for="rdoNeedCountKbn_3">全員配置</label>
		</td>
	</tr>
	<tr>
		<td class="cell_header" rowspan="3" nowrap>シフト申請設定</td>
		<td class="cell_header cell_center" nowrap>シフト申請</td>
		<td class="cell_field"  colspan="5"nowrap>
			<select name="selShinseiKaishiKbn" id="selShinseiKaishiKbn" size="1" class="selNum6">
				<option value="0" <% = cfCompareToSelected(xintShinseiKaishiKbn, 0) %>>設定なし</option>
				<option value="1" <% = cfCompareToSelected(xintShinseiKaishiKbn, 1) %>>翌週</option>
				<option value="2" <% = cfCompareToSelected(xintShinseiKaishiKbn, 2) %>>翌々週</option>
				<option value="3" <% = cfCompareToSelected(xintShinseiKaishiKbn, 3) %>>翌月</option>
			</select>
			　から　
			<span id="shiftShinsei_No" class="nodisp">
				<select name="selShinseiKikanKbn_No" id="selShinseiKikanKbn_No" size="1" class="selNum7">
					<option value="0" <% = cfCompareToSelected(xintShinseiKikanKbn, 0) %>>設定なし</option>
				</select>
			</span>
			<span id="shiftShinsei_Week" class="nodisp">
				<select name="selShinseiKikanKbn_Week" id="selShinseiKikanKbn_Week" size="1" class="selNum7">
					<option value="1" <% = cfCompareToSelected(xintShinseiKikanKbn, 1) %>>１週間</option>
					<option value="2" <% = cfCompareToSelected(xintShinseiKikanKbn, 2) %>>２週間</option>
				</select>
			</span>
			<span id="shiftShinsei_Month" class="nodisp">
				<select name="selShinseiKikanKbn_Month" id="selShinseiKikanKbn_Month" size="1" class="selNum7">
					<option value="3" <% = cfCompareToSelected(xintShinseiKikanKbn, 3) %>>１ヶ月間</option>
				</select>
			</span>
			　のシフト申請を行う
		</td>
		<input type="hidden" id="hidShinseiKikanKbn" value="<%= xintShinseiKikanKbn %>">
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>週初曜日</td>
		<td class="cell_field" colspan="5" nowrap>
			<input type="radio" name="rdoWeekStartDay" id="rdoWeekStartDay_0" value="0" <% = cfCompareToChecked(xintWeekStartDay, 0) %>>
			<label for="rdoWeekStartDay_0">日曜</label>
			<input type="radio" name="rdoWeekStartDay" id="rdoWeekStartDay_1" value="1" <% = cfCompareToChecked(xintWeekStartDay, 1) %>>
			<label for="rdoWeekStartDay_1">月曜</label>
			<input type="radio" name="rdoWeekStartDay" id="rdoWeekStartDay_2" value="2" <% = cfCompareToChecked(xintWeekStartDay, 2) %>>
			<label for="rdoWeekStartDay_2">火曜</label>
			<input type="radio" name="rdoWeekStartDay" id="rdoWeekStartDay_3" value="3" <% = cfCompareToChecked(xintWeekStartDay, 3) %>>
			<label for="rdoWeekStartDay_3">水曜</label>
			<input type="radio" name="rdoWeekStartDay" id="rdoWeekStartDay_4" value="4" <% = cfCompareToChecked(xintWeekStartDay, 4) %>>
			<label for="rdoWeekStartDay_4">木曜</label>
			<input type="radio" name="rdoWeekStartDay" id="rdoWeekStartDay_5" value="5" <% = cfCompareToChecked(xintWeekStartDay, 5) %>>
			<label for="rdoWeekStartDay_5">金曜</label>
			<input type="radio" name="rdoWeekStartDay" id="rdoWeekStartDay_6" value="6" <% = cfCompareToChecked(xintWeekStartDay, 6) %>>
			<label for="rdoWeekStartDay_6">土曜</label>
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>申請期限</td>
		<td class="cell_field" colspan="5" nowrap>
			<select name="selShinseiKikan" id="selShinseiKikan" size="1" class="selNum7">
				<option value="0" <% = cfCompareToSelected(xintShinseiKigen, 0) %>>設定なし</option>
				<%	Call csMakeNumberListStep(1, 31, 1, 2, cfZerofmt(xintShinseiKigen,2), null, false) %>
			</select>　
			<input type="radio" name="rdoShinseiKigenKbn" id="rdoShinseiKigenKbn_0" value="0" <% = cfCompareToChecked(xintShinseiKigenKbn, 0) %>>
			<label for="rdoShinseiKigenKbn_0">日前</label>
			<input type="radio" name="rdoShinseiKigenKbn" id="rdoShinseiKigenKbn_1" value="1" <% = cfCompareToChecked(xintShinseiKigenKbn, 1) %>>
			<label for="rdoShinseiKigenKbn_1">週間前</label>
		</td>
	</tr>
	<tr>
		<td class="cell_header" nowrap>シフトデータ勤怠反映</td>
		<td class="cell_field" colspan="6" nowrap>
			<input type="radio" name="rdoShiftHaneiFlg" id="rdoShiftHaneiFlg_0" value="0" <% = cfCompareToChecked(xintShiftHaneiFlg, 0) %>>
			<label for="rdoShiftHaneiFlg_0">反映なし</label>
			<input type="radio" name="rdoShiftHaneiFlg" id="rdoShiftHaneiFlg_1" value="1" <% = cfCompareToChecked(xintShiftHaneiFlg, 1) %>>
			<label for="rdoShiftHaneiFlg_1">反映あり</label>
		</td>
	</tr>
	<tr>
		<td class="cell_header" nowrap>合計シフト人数表示</td>
		<td class="cell_field" colspan="6" nowrap>
			<input type="radio" name="rdoTotalShiftNinzuKbn" id="rdoTotalShiftNinzuKbn_0" value="0" <% = cfCompareToChecked(xintTotalShiftNinzuKbn, 0) %>>
			<label for="rdoTotalShiftNinzuKbn_0">ｼﾌﾄ組された人数を時間単位で合算した値</label>
			<input type="radio" name="rdoTotalShiftNinzuKbn" id="rdoTotalShiftNinzuKbn_1" value="1" <% = cfCompareToChecked(xintTotalShiftNinzuKbn, 1) %>>
			<label for="rdoTotalShiftNinzuKbn_1">ｼﾌﾄ組された人数</label>
		</td>
	</tr>
	<tr>
		<td class="cell_header" nowrap>コメント入力方法</td>
		<td class="cell_field" colspan="6" nowrap>
			<input type="radio" name="rdoCommentInputType" id="rdoCommentInputType_0" value="0" <% = cfCompareToChecked(xintCommentInputType, 0) %>>
			<label for="rdoCommentInputType_0">単日コメント</label>
			<input type="radio" name="rdoCommentInputType" id="rdoCommentInputType_1" value="1" <% = cfCompareToChecked(xintCommentInputType, 1) %>>
			<label for="rdoCommentInputType_1">範囲コメント</label>
		</td>
	</tr>
	<tr>
		<td class="cell_header" nowrap>メールパスワード</td>
		<td class="cell_field" colspan="6" nowrap>
			<input type="radio" name="rdoMailPassword" id="rdoMailPassword_0" value="0" <% = cfCompareToChecked(xintMailPassword, 0) %>>
			<label for="rdoMailPassword_0">使用しない</label>
			<input type="radio" name="rdoMailPassword" id="rdoMailPassword_1" value="1" <% = cfCompareToChecked(xintMailPassword, 1) %>>
			<label for="rdoMailPassword_1">使用する</label>
		</td>
	</tr>
	<%	If apblnShowFCConfig Then %>
	<tr>
		<td class="cell_header cell_center" colspan="7" nowrap>ＦＣ店舗設定</td>
	</tr>
	<tr>
		<td class="cell_header" nowrap>勤怠基本設定</td>
		<td class="cell_field" colspan="6" nowrap>
			<input type="checkbox" name="chkFCTenpoKbn" id="chkFCTenpoKbn" value="1" <% = cfCompareToChecked(xintFCTenpoKbn, 1) %>>
			<label for="chkFCTenpoKbn">管理対象店舗の設定をこの基本マスタに準拠する</label>
		</td>
	</tr>
	<%	End If %>
	</table>
	<input type="hidden" name="hidStartMode" value="<% = Request("hidStartMode") %>" />
	<input type="hidden" name="hidUpdate" value="false" />
	<input type="hidden" name="hidProcId" id="hidProcId" value="<%cwStr(SESSION("PROCID"))%>">
</form>
<% '【POPUP】交通費上限店舗個別設定部 %>
<div id="divConfigTravelCostArea" class="PopupWrapper divConfigTravelCostArea">
</div>
<% '【POPUP】店舗検索部 %>
<div id="divSearchTenpoArea" class="PopupWrapper divSearchTenpoArea">
	<%	Call csSearchTenpo_makeHtml("TMF590-1", agstrKigyoCd) %>
</div>
<% '【POPUP】カウント単価設定部 %>
<div id="divConfigCountTankaArea" class="PopupWrapper divConfigCountTankaArea">
</div>
<% '【POPUP】人件費累計開始日 %>
<div id="divConfigJinkenhiRuikeiKaisibiArea" class="PopupWrapper divConfigJinkenhiRuikeiKaisibiArea">
</div>
<% '【POPUP】日付切替時刻説明 %>
<div id="divConfigDaySwitchArea" class="PopupWrapper divConfigDaySwitchArea">
    <%'   Call csDaySwitch_makeHtml() %>
</div>
<% '【POPUP】端数処理説明 %>
<div id="divConfigHasuShoriSwitchArea" class="PopupWrapper divConfigHasuShoriSwitchArea">
</div>

<% '【POPUP】時間表示方法説明 %>
<div id="divConfigJikanHyoujiMethodSwitchArea" class="PopupWrapper divConfigJikanHyoujiMethodSwitchArea">
</div>

<% '【POPUP】研修完了時処理内容 %>
<div id="divConfigKensyuKanryoziArea" class="PopupWrapper divConfigKensyuKanryoziArea">
</div>
<% '【POPUP】勤怠再計算への影響説明 %>
<div id="divConfigKintaiSaikeisanArea" class="PopupWrapper divConfigKintaiSaikeisanArea">
</div>

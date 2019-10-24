<!-- Rev 11.10.4 update_new.asp -->
<%
'************************************************************************
'*  ファイル名	: update_new.asp
'*  機能概要	: データのアップデート
'*  備考		: 
'*  更新履歴	: Rev 11.10.4 新規作成 by 神田
'*				: Rev 13.3.13 人件費対応（E_人員配置Fへの項目名追加対応） by 吉村
'************************************************************************
%>

<%
	Dim agstrShiftTime		'シフト開始時間
	Dim agintMaxRow			'更新件数
	Dim agstrHaichi()		'更新用配列
	Dim agstrTimeTbl(95,2)	'ﾀｲﾑﾃｰﾌﾞﾙ
	Dim apstrOuen()			'応援更新用配列

	'INDEX
	Const COL_SYAIN = 0		'従業員CD	
	Const COL_DATE = 1		'年月日
	Const COL_TENPO = 2     '店舗CD
	Const COL_BUSYO = 3     '部署CD
	Const COL_KBN = 4       '勤務区分
	Const COL_STIME = 5     '出勤時間
	Const COL_ETIME = 6     '退勤時間
	Const COL_ROUDO = 7     '労働時間
	Const COL_KEIHI = 8     '人件費
	

	'更新件数
	agintMaxRow = Request("hidMaxRow")
	'シフト開始時間
	agstrShiftTime = Request("hidShiftTime")

%>

<%
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain()
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 11.10.4 新規作成 by 神田
'************************************************************************

	'セッションチェック
	If Not cfSessionChk Then Exit Sub
			
	'引継企業CD
	aglngKigyoCd = Session("wk_ComCD")
	

	'更新データの作成
	If Not(afGetData()) Then Exit Sub
	If Not(afUpdData()) Then Exit Sub
	'HTML作成
	Call asDispHTML(11)
	
	%>
	<script Language="JavaScript">
	<!--
		parent.fraCommand.imgKensaku.src="../images/kensakukaishi_disable.gif";
		parent.fraCommand.imgKensaku.disabled=true;
		parent.fraCommand.imgKoushin.src="../images/koushin_disable.gif";
		parent.fraCommand.imgKoushin.disabled=true;
	//-->
	</script>
<%
End Sub
%>

<%
Function afGetData()
'************************************************************************
'*  関数名　　: Function asGetData_Date()
'*  機能概要　: 更新データの作成
'*  引数　　　: 無
'*  戻り値　　: 無
'*  備考　　　: gef140/update.asp のasGetData_Date()をｺﾋﾟｰ
'*  更新履歴　: Rev 11.10.4 新規作成 by 神田
'************************************************************************
Dim aplngSyainCd	'従業員CD
Dim apstrDay		'日付
Dim apintKinmKbn	'勤務区分
Dim aplngTenpoCd	'店舗CD
Dim aplngBusyoCd	'部署CD
Dim aparyTimeTbl	'ﾀｲﾑﾃｰﾌﾞﾙ
Dim xLoopRow		'ﾙｰﾌﾟｶｳﾝﾀ
Dim xIdx			'ﾙｰﾌﾟｶｳﾝﾀ
Dim xIdx2			'ﾙｰﾌﾟｶｳﾝﾀ
Dim xRow			'行番号
Dim xCol			'列番号
Dim aparyTanka()	'単価テーブル
Dim aparyTTime()	'単価時間
Dim apTemp()		'Temp
Dim xJinkenhi		'人件費
Dim xTemp			'Temp
Dim xFlg            'フラグ
Dim xStime
Dim xEtime
Dim apOuenFlg
Dim aparyZTime()	'残業時間◆◆◆
Dim aparyZangyo()	'残業データ◆◆◆
Dim aparyZFlg()     '残業フラグ配列◆◆◆
Dim apTemp2()		'Temp◆◆◆
Dim xTTimeDay		'日給時間◆◆◆
Dim xDayworkCount   '日給カウンター◆◆◆
Dim xHoliday        '祝祭日◆◆◆
Dim xCount          'カウンター◆◆◆
Dim xTekiyo         '単価UP適用フラグ◆◆◆
Dim xTanka()        '基本単価(基本UP単価)◆◆◆
Dim xKihonFlg		'基本単価フラグ◆◆◆
Dim xKinmuFrom		'勤務開始位置◆◆◆
Dim xKinmuTo		'勤務終了位置◆◆◆
Dim xShainTenpoCd	'社員の所属店舗CD
Dim xOuenMasterCnt
Dim xOuenMasterData()
Dim xOuenRow
Dim xOuenDayworkCount
Dim xOuenShiftFlg	'応援時間の開始・終了とシフト時間の開始終了が重なっているﾌﾗｸﾞ(True:重なっている)
Dim xOuenShiftCheckIdx
Dim xOuenShiftBackFlg
Dim xCnt
Dim xSettei()


	afGetData = false	'戻値初期化
	
	'redim aparyTTime(TANKA_MAX - 1)
	redim aparyTTime(6)
	xDayworkCount = 0
	xOuenDayworkCount = 0
	
	'データ件数分繰り返す
	for xLoopRow = 0 to agintMaxRow
		erase agstrTimeTbl
		aplngSyainCd = Request("hidSyaiCd" & xLoopRow)			'従業員CD
		apstrDay = Request("hidDay" & xLoopRow)					'日付
		apintKinmKbn = Trim(Request("hidKinKbn" & xLoopRow))	'勤務区分
		aplngTenpoCd = Request("hidTenpo" & xLoopRow)			'店舗CD
		aplngBusyoCd = Request("hidBusyo" & xLoopRow)			'部署CD
		apOuenFlg = Request("hidOuen" & xLoopRow)				'応援フラグ
		aparyTimeTbl = Split(Request("hidcel" & xLoopRow),",")	'ﾀｲﾑﾃｰﾌﾞﾙ

		'勤務区分チェック
		if Not(apintKinmKbn = "0" or apintKinmKbn = "1") then
		'休み
			if apOuenFlg="0" or apintKinmKbn="" then
				xRow = cfArrayCount(agstrHaichi,2)
				Redim preserve agstrHaichi(8,xRow)	
				agstrHaichi(COL_SYAIN,xRow) = aplngSyainCd	'従業員CD
				agstrHaichi(COL_DATE,xRow) = apstrDay		'日付
				agstrHaichi(COL_TENPO,xRow) = aplngTenpoCd	'店舗CD
				agstrHaichi(COL_BUSYO,xRow) = aplngBusyoCd	'部署CD
				agstrHaichi(COL_KBN,xRow) = apintKinmKbn	'勤務区分
				agstrHaichi(COL_STIME,xRow) = "99:99"		'出勤時間
				agstrHaichi(COL_ETIME,xRow) = "99:99"		'退勤時間
				agstrHaichi(COL_ROUDO,xRow) = 0				'労働時間
				agstrHaichi(COL_KEIHI,xRow) = 0				'人件費
			end if
		End If

		'応援ﾃﾞｰﾀが存在する場合は勤務区分 = 0 とする
		If InStr(1, Request("hidcel" & xLoopRow),"2") > 0 Or InStr(1, Request("hidcel" & xLoopRow),"3") Then
			apintKinmKbn = "0"
		End If

		'勤務区分チェック
		if apintKinmKbn = "0" or apintKinmKbn = "1" then
		'出勤
			'単価セット
			xStr = "SELECT " & _
				   "CASE WHEN 新単価開始日 <= '" & apstrDay & "' THEN 新単価1 ELSE 単価1 END " 
			for xIdx = 2 to TANKA_MAX 
				xStr = xStr & ",CASE WHEN 新単価開始日 <= '" & apstrDay & "' THEN 新単価" & xIdx & " ELSE 単価" & xIdx & " END " 
			next
			
				'基本単価の取得も
				xStr = xStr & ",CASE WHEN 新単価開始日 <= '" & apstrDay & "' THEN 新基本単価 ELSE 基本単価 END " 
				'給与区分＝"日給"の場合、日給の取得も
				'(日給＝"9999999999"となった場合、給与区分≠"日給"とする)
				xStr = xStr & ",CASE WHEN 給与区分 = '1' THEN (CASE WHEN 新単価開始日 <= '" & apstrDay & "' THEN 新日給 ELSE 日給 END) ELSE 9999999999 END "
				'単価UP適用区分(単価UPするか否か)の取得も
				xStr = xStr & ",CASE WHEN 新単価開始日 <= '" & apstrDay & "' THEN 新単価UP適用区分 ELSE 単価UP適用区分 END " 
			
			xStr = xStr & "FROM M_社員 WHERE 企業CD = " & aglngKigyoCd & " AND 社員CD = " & aplngSyainCd
			'単価の取得
			select case cfMkArraySearchData(xStr,xTemp,aparyTanka,False)	
			case SQL_NG
			'エラー時
				call csOutputLogTxt(err.number, "asGetData(update_new.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
				call asDispHTML(99)
				exit function	
			end select
			
			'単価時間セット(ﾀｲﾑﾃｰﾌﾞﾙ)
			xHoliday = 0
			xStr = ""
			xStr = "SELECT COUNT(*) FROM M_祝祭日 " & _
			       "WHERE 年月日 = '" & apstrDay & "'"
			       
			select case cfGetSearchData(xStr,xHoliday,False)
			case SQL_DATA_NONE,SQL_DATA_DEL
			'データ無し処理
				call asDispHTML(0)
				exit function
			case SQL_NG
			'DBエラー時処理
				call csOutputLogTxt(err.number, "asGetData(update_new.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
				call asDispHTML(99)
				exit function
			end select

			'所属店舗CDの取得
			xStr = ""
			xStr = xStr & "SELECT CASE WHEN 新店舗開始日 <= '" & apstrDay & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END 店舗"
			xStr = xStr & "  FROM M_社員"
			xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
			xStr = xStr & "   AND 社員CD = " & aplngSyainCd
			Select Case cfGetSearchData(xStr,xShainTenpoCd,False)
				Case SQL_NG
				'DBエラー時処理
					Call csOutputLogTxt(err.number, "asGetData(update_new.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
					Call asDispHTML(99)
					Exit Function
			End Select


			'単価時間設定ﾃﾞｰﾀを取得
			'※応援ﾃﾞｰﾀであっても、所属店舗CDで取得する※
			'●●データ存在チェック●●
			'SELECT(企業設定)
			xStr = "SELECT TOP 1 2 設定区分,企業CD,業態CD,店舗CD FROM M_単価時間設定"
			xStr = xStr & " WHERE 企業CD=" & aglngKigyoCd & " AND 業態CD=0 AND 店舗CD=0"
			xStr = xStr & " GROUP BY 企業CD,業態CD,店舗CD"
			'UNION(業態設定)
			xStr = xStr & " UNION SELECT TOP 1 1 設定区分,企業CD,業態CD,店舗CD FROM M_単価時間設定"
			xStr = xStr & " WHERE 企業CD=" & aglngKigyoCd & " AND 業態CD IN (SELECT 業態CD FROM M_店舗 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & xShainTenpoCd & ") AND 店舗CD=0"
			xStr = xStr & " GROUP BY 企業CD,業態CD,店舗CD"
			'UNION(店舗設定)
			xStr = xStr & " UNION SELECT TOP 1 0 設定区分,企業CD,業態CD,店舗CD FROM M_単価時間設定"
			xStr = xStr & " WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & xShainTenpoCd
			xStr = xStr & " GROUP BY 企業CD,業態CD,店舗CD"
			'ORDER BY 
			xStr = xStr & " ORDER BY 1"
			'単価時間設定のﾃﾞｰﾀﾁｪｯｸ(2:企業設定のみ,1:業態設定有,0:店舗設定有)
			Select Case cfMkArraySearchData(xStr,xCnt,xSettei,False)
				Case SQL_NG
				'エラー時
					Call csOutputLogTxt(err.number, "asGetData(update_new.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
					Call asDispHTML(99)
					Exit Function
				Case SQL_SUCCESS
				'データ有り
					'●●M_単価時間設定から取得●●
					xStr = ""
					xStr = "SELECT  企業CD,店舗CD"
					xStr = xStr & ",単価1開始時間,単価1UP設定,単価1UP設定区分"
					xStr = xStr & ",単価2開始時間,単価2UP設定,単価2UP設定区分"
					xStr = xStr & ",単価3開始時間,単価3UP設定,単価3UP設定区分"
					xStr = xStr & ",単価4開始時間,単価4UP設定,単価4UP設定区分"
					xStr = xStr & ",基本単価UP設定,基本単価UP設定区分"
					xStr = xStr & ",残業UP設定,残業UP設定区分"
					xStr = xStr & ",特定単価UP区分"
					xStr = xStr & "  FROM (SELECT * FROM M_単価時間設定"
					xStr = xStr & "         WHERE 適用区分 = 0"
					xStr = xStr & "            OR 適用区分 = 1"
					xStr = xStr & "            OR 適用区分 = 2"
					xStr = xStr & "            OR (適用区分 >= 3"
					xStr = xStr & "                AND 適用区分 <=5"
					xStr = xStr & "                AND (   (特殊日付FROM <= 特殊日付TO"
					xStr = xStr & "                         AND"
					xStr = xStr & "                         特殊日付FROM  <= RIGHT('" & apstrDay & "',5)"
					xStr = xStr & "                         AND "
					xStr = xStr & "                         特殊日付TO >= RIGHT('" & apstrDay & "',5))"
					xStr = xStr & "                      OR"
					xStr = xStr & "                        (特殊日付FROM > 特殊日付TO"
					xStr = xStr & "                         AND"
					xStr = xStr & "                          (  (特殊日付FROM <=RIGHT('" & apstrDay & "',5)"
					xStr = xStr & "                              AND"
					xStr = xStr & "                              特殊日付FROM <= '12/31')"
					xStr = xStr & "	                          OR"
					xStr = xStr & "                             (特殊日付TO >='01/01'"
					xStr = xStr & "                              AND"
					xStr = xStr & "                              特殊日付TO >=RIGHT('" & apstrDay & "',5))"
					xStr = xStr & "                          )"
					xStr = xStr & "                        )"
					xStr = xStr & "                    )"
					xStr = xStr & "               )"
					xStr = xStr & "       ) AS M_単価時間設定s"
					xStr = xStr & " WHERE 企業CD = " & xSettei(1,0)
					xStr = xStr & "   AND 業態CD = " & xSettei(2,0)
					xStr = xStr & "   AND 店舗CD = " & xSettei(3,0)
					'祝日なら
					If xHoliday = 1 Then
						xStr = xStr & "   AND 適用区分 <> 1"
					Else
						Select Case Weekday(apstrDay)
						Case 7
						'土曜日
							xStr = xStr & "   AND 適用区分 <> 2"
						Case 1
						'日曜
							xStr = xStr & "   AND 適用区分 <> 1"
						Case Else
						'平日
							xStr = xStr & "   AND 適用区分 <> 1"
							xStr = xStr & "   AND 適用区分 <> 2"
						End Select
					End If
					xStr = xStr & " ORDER BY 適用区分 DESC"
				Case SQL_SUCCESS
				'データ無し
					'●●M_勤怠基本から取得●●
					xStr = ""
					xStr = "SELECT 企業CD,0 AS 店舗CD"
					xStr = xStr & ",単価1開始時間,0 AS 単価1UP設定,0 AS 単価1UP設定区分"
					xStr = xStr & ",単価2開始時間,0 AS 単価2UP設定,0 AS 単価2UP設定区分"
					xStr = xStr & ",単価3開始時間,0 AS 単価3UP設定,0 AS 単価3UP設定区分"
					xStr = xStr & ",単価4開始時間,0 AS 単価4UP設定,0 AS 単価4UP設定区分"
					xStr = xStr & ",0 AS 基本単価UP設定,0 AS 基本単価UP設定区分"
					xStr = xStr & ",0 AS 残業UP設定,0 AS 残業UP設定区分"
					xStr = xStr & ",0 AS 特定単価UP区分"
					xStr = xStr & "  FROM M_勤怠基本"
					xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
			End Select
			'単価時間帯設定データを取得
			Select Case cfMkArraySearchData(xStr,xTemp,apTemp2,False)
				Case SQL_NG
				'エラー時
					Call csOutputLogTxt(err.number, "asGetData(update_new.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
					Call asDispHTML(99)
					Exit Function
			End Select
			
			redim apTemp(5,4)
			xCount = 0
			for xIdx = 0 To 3
				if Not(IsNull(apTemp2(xIdx * 3 + 2,0)) or apTemp2(xIdx * 3 + 2,0) = "") then
					apTemp(0,xIdx) = apTemp2(xIdx * 3 + 2,0)
					apTemp(1,xIdx) = xIdx + 1
					apTemp(2,xIdx) = apTemp2(1,0)
					apTemp(3,xIdx) = apTemp2(0,0)
					apTemp(4,xIdx) = apTemp2(xIdx * 3 + 3,0)
					apTemp(5,xIdx) = apTemp2(xIdx * 3 + 4,0)
					xCount = xCount + 1
				end if
			next
	
			for xIdx = 0 To xCount - 1
		        If xIdx = xCount - 1 Then
		            xIdx2 = 0
		        Else
		            xIdx2 = xIdx + 1
		        End If
		        xStime = cint(cfGetCol(apTemp(0,xIdx),afTime(agstrShiftTime),0))
		        xEtime = cint(cfGetCol(apTemp(0,xIdx2),afTime(agstrShiftTime),0))
		        call cfSetTimeTbl2(xStime,xEtime,agstrTimeTbl,cint(apTemp(1,xIdx)),0,0)
		    Next
		    
			'基本単価で計算するか否か(単価1～4がALL"0"ならば基本単価フラグ="1"…基本単価で計算)
			xKihonFlg = 0
			if ccur(aparyTanka(5,0)) = 9999999999 then '日給ではない
				xKihonFlg = 1
				for xCol = 0 to TANKA_MAX - 1
					if Not(ccur(aparyTanka(xCol,0)) = 0 or IsNull(ccur(aparyTanka(xCol,0)))) then 
						xKihonFlg = 0
					End if
				next
			end if
		    
		    '特定単価UPするか否か/UP金額,UP率
				'aparyTanka(6,0) ・・・単価UP適用区分(社員ごと)／0:基本設定に準拠 1:単価UP適用 2:単価UP適用しない
				'apTemp2(18,0)   ・・・特定単価UP区分(店舗or業態or企業ごと)／0:適用しない, 1:適用

			xTekiyo = 0
			select case cint(aparyTanka(6,0))
			case 0
				if cint(apTemp2(18,0)) = 1 then
					xTekiyo = 1
				else
					xTekiyo = 0
				end if
			case 1
				xTekiyo = 1
			case 2
				xTekiyo = 0
			end select
			
			if xKihonFlg = 1 then
				xTekiyo = 1
			end if
		    
			'その時間帯が残業であるか否かの処理
			redim aparyZTime(20)
			redim aparyZangyo(3)
			redim aparyZFlg(95)
			xStr = ""
			xStr = "SELECT " & _
			       " 出勤区分0,出勤時間開始0,出勤時間終了0, " & _
				   " 出勤区分1,出勤時間開始1,出勤時間終了1, " & _
				   " 出勤区分2,出勤時間開始2,出勤時間終了2, " & _
				   " 出勤区分3,出勤時間開始3,出勤時間終了3, " & _
				   " 出勤区分4,出勤時間開始4,出勤時間終了4, " & _
				   " 出勤区分5,出勤時間開始5,出勤時間終了5, " & _
				   " 出勤区分6,出勤時間開始6,出勤時間終了6, " & _
				   " 基本勤務時間0,基本勤務時間1,基本勤務時間2,基本勤務時間3, " & _
				   " 基本勤務時間4,基本勤務時間5,基本勤務時間6,基本勤務時間7 " & _
				   "FROM M_社員 WHERE 企業CD = " & aglngKigyoCd & " AND 社員CD = " & aplngSyainCd
				'出勤時間等のデータ取得
				select case cfMkArraySearchData(xStr,xTemp,aparyZTime,False)	
				case SQL_NG
				'エラー時
					call csOutputLogTxt(err.number, "asGetData(update_new.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
					call asDispHTML(99)
					exit function	
				end select

				select case Weekday(apstrDay)
				case 1 '日
					aparyZangyo(0) = aparyZTime(0,0)
					aparyZangyo(1) = aparyZTime(1,0)
					aparyZangyo(2) = aparyZTime(2,0)
					aparyZangyo(3) = aparyZTime(21,0)
				case 2 '月
					aparyZangyo(0) = aparyZTime(3,0)
					aparyZangyo(1) = aparyZTime(4,0)
					aparyZangyo(2) = aparyZTime(5,0)
					aparyZangyo(3) = aparyZTime(22,0)
				case 3 '火
					aparyZangyo(0) = aparyZTime(6,0)
					aparyZangyo(1) = aparyZTime(7,0)
					aparyZangyo(2) = aparyZTime(8,0)
					aparyZangyo(3) = aparyZTime(23,0)
				case 4 '水
					aparyZangyo(0) = aparyZTime(9,0)
					aparyZangyo(1) = aparyZTime(10,0)
					aparyZangyo(2) = aparyZTime(11,0)
					aparyZangyo(3) = aparyZTime(24,0)
				case 5 '木
					aparyZangyo(0) = aparyZTime(12,0)
					aparyZangyo(1) = aparyZTime(13,0)
					aparyZangyo(2) = aparyZTime(14,0)
					aparyZangyo(3) = aparyZTime(25,0)
				case 6 '金
					aparyZangyo(0) = aparyZTime(15,0)
					aparyZangyo(1) = aparyZTime(16,0)
					aparyZangyo(2) = aparyZTime(17,0)
					aparyZangyo(3) = aparyZTime(26,0)
				case 7 '土
					aparyZangyo(0) = aparyZTime(18,0)
					aparyZangyo(1) = aparyZTime(19,0)
					aparyZangyo(2) = aparyZTime(20,0)
					aparyZangyo(3) = aparyZTime(27,0)
				end select
				
				'祝日なら
				if xHoliday = 1 then
					aparyZangyo(3) = aparyZTime(28,0)
				end if
			
			'基本単価の計算(基本単価UPを考慮)
			'apTemp2(14,0)  ・・・基本単価UP設定／額面,割合登録 (画面は百分率入力)
			'apTemp2(15,0)  ・・・基本単価UP設定区分／0:金額, 1:UP率
			redim xTanka(4)
			for xIdx = 0 to 4
				if xTekiyo = 1 Or xIdx = 4 then
					if ccur(aparyTanka(xIdx,0)) <> 0 then
						select case cint(apTemp2(15,0))
						case 0
							xTanka(xIdx) = ccur(aparyTanka(xIdx,0)) + ccur(apTemp2(14,0))
						case 1
							xTanka(xIdx) = ccur(aparyTanka(xIdx,0)) * (ccur(apTemp2(14,0)) + ccur(1))
						case else
							xTanka(xIdx) = ccur(aparyTanka(xIdx,0))
						end select
					end if
				else
					xTanka(xIdx) = ccur(aparyTanka(xIdx,0))
				end if
			next

			for xIdx = 0 to TANKA_MAX - 1
				aparyTTime(xIdx)=0
			next
			
			'基本勤務時間カウント
			xCount = 0
			aparyZangyo(3) = aparyZangyo(3) * 4

			xFlg = 0	'(0:初期値 1:出勤中 2:退勤)
						'(         3:他部署出勤中 4:他部署退勤)
						'(         5:他店舗出勤中 6:他店舗退勤)
			xTTimeDay = 0		'日給時間のカウント用
			xOuenShiftCheckIdx = 0
			for xIdx = 0 to 95

				xOuenShiftBackFlg = False
				If xOuenShiftFlg = True Then
				'応援時間の開始・終了時間とシフト時間の開始・終了時間が重なっている場合、
				'一つ前のｲﾝﾃﾞｯｸｽに戻る
					If xOuenShiftCheckIdx <> xIdx Then
						xOuenShiftCheckIdx = xIdx
						xIdx = xIdx - 1
						xOuenShiftBackFlg = True
					End If
				End If

				agstrTimeTbl(xIdx,1) = Trim(aparyTimeTbl(xIdx))
				
				'残業フラグセット
''				if agstrTimeTbl(xIdx,1) = "1" then
				If xOuenShiftBackFlg = False Then
					if Trim(agstrTimeTbl(xIdx,1)) <> "" then
						if aparyZangyo(3) > xCount then
							agstrTimeTbl(xIdx,2) = 0
						else
							agstrTimeTbl(xIdx,2) = 1
						end if
						xCount = xCount + 1
					else
						agstrTimeTbl(xIdx,2) = 0
					end if
				End If
				
				'応援時間の開始・終了時間とシフト時間の開始・終了時間が重なっているかﾁｪｯｸ
				xOuenShiftFlg = False
				If xIdx > 0 Then
					If Trim(agstrTimeTbl(xIdx,1)) <> "" And Trim(agstrTimeTbl(xIdx-1,1)) <> "" _
					   And Trim(agstrTimeTbl(xIdx,1)) <> Trim(agstrTimeTbl(xIdx-1,1)) Then
						xOuenShiftFlg = True
					End If
				End If
				
				'◆◆出勤時間チェック◆◆
				'①自店舗・自部署の出勤時間
				if agstrTimeTbl(xIdx,1) = "1" then
					'出勤時間チェック
					if xFlg = 0 then
						xStime = cfGetTime(xIdx,agstrShiftTime,0)
						xFlg = 1
					end if
					'単価時間足し込み
					if apTemp(1,0)<>"0" And (xOuenShiftFlg = False Or xOuenShiftBackFlg = True) then
						if agstrTimeTbl(xIdx,2) = "1" then
							aparyTTime(6)=aparyTTime(6)+1
						end if

						' デバッグ時にエラーとなるのを防ぐため(CInt時に数値でないと怒られるのを避ける)
						If agstrTimeTbl(xIdx, 0) = "" Or IsNull(agstrTimeTbl(xIdx, 0)) Then
							agstrTimeTbl(xIdx, 0) = 0
						End If

						aparyTTime(cint(agstrTimeTbl(xIdx,0))-1)=aparyTTime(cint(agstrTimeTbl(xIdx,0))-1)+1
					end if
				end if
				'②他部署の出勤時間
				If agstrTimeTbl(xIdx,1) = "2" Then
					'出勤時間チェック
					If xFlg = 0 Then
						xStime = cfGetTime(xIdx,agstrShiftTime,0)
						xFlg = 3
					End If
					'単価時間足し込み
					If apTemp(1,0)<>"0" And (xOuenShiftFlg = False Or xOuenShiftBackFlg = True) Then
						If agstrTimeTbl(xIdx,2) = "1" Then
							aparyTTime(6)=aparyTTime(6)+1
						End If

						' デバッグ時にエラーとなるのを防ぐため(CInt時に数値でないと怒られるのを避ける)
						If agstrTimeTbl(xIdx, 0) = "" Or IsNull(agstrTimeTbl(xIdx, 0)) Then
							agstrTimeTbl(xIdx, 0) = 0
						End If

						aparyTTime(cint(agstrTimeTbl(xIdx,0))-1)=aparyTTime(cint(agstrTimeTbl(xIdx,0))-1)+1
					End If
				End If
				'③他店舗の出勤時間
				If agstrTimeTbl(xIdx,1) = "3" Then
					'出勤時間チェック
					If xFlg = 0 Then
						xStime = cfGetTime(xIdx,agstrShiftTime,0)
						xFlg = 5
					End If
					'単価時間足し込み
					If apTemp(1,0)<>"0" And (xOuenShiftFlg = False Or xOuenShiftBackFlg = True) Then
						If agstrTimeTbl(xIdx,2) = "1" Then
							aparyTTime(6)=aparyTTime(6)+1
						End If

						' デバッグ時にエラーとなるのを防ぐため(CInt時に数値でないと怒られるのを避ける)
						If agstrTimeTbl(xIdx, 0) = "" Or IsNull(agstrTimeTbl(xIdx, 0)) Then
							agstrTimeTbl(xIdx, 0) = 0
						End If

						aparyTTime(cint(agstrTimeTbl(xIdx,0))-1)=aparyTTime(cint(agstrTimeTbl(xIdx,0))-1)+1
					End If
				End If

				
				'◆◆退勤時間チェック◆◆
				'①自店舗・自部署の退勤時間
				if xFlg = 1 and (xIdx = 95 or agstrTimeTbl(xIdx,1) <> "1")  then
					if xIdx = 95 then
						xEtime = cfGetTime(0,agstrShiftTime,0)
					else
						xEtime = cfGetTime(xIdx,agstrShiftTime,0)
					end if
					xFlg = 2
				end if

				'②他部署の退勤時間
				If xFlg = 3 And (xIdx = 95 Or agstrTimeTbl(xIdx,1) <> "2")  Then
					If xIdx = 95 Then
						xEtime = cfGetTime(0,agstrShiftTime,0)
					Else
						xEtime = cfGetTime(xIdx,agstrShiftTime,0)
					End If
					xFlg = 4
				End If

				'③他店舗の退勤時間
				If xFlg = 5 And (xIdx = 95 Or agstrTimeTbl(xIdx,1) <> "3")  Then
					If xIdx = 95 Then
						xEtime = cfGetTime(0,agstrShiftTime,0)
					Else
						xEtime = cfGetTime(xIdx,agstrShiftTime,0)
					End If
					xFlg = 6
				End If

				'◆◆登録データの配列化◆◆
				'①自店舗・自部署の場合▽▽▽▽▽▽▽▽▽▽▽▽▽▽▽▽▽▽▽▽▽▽▽▽▽▽
				if xFlg = 2 then
					xRow = cfArrayCount(agstrHaichi,2)
					Redim preserve agstrHaichi(8,xRow)
					agstrHaichi(COL_SYAIN,xRow) = aplngSyainCd	'従業員CD
					agstrHaichi(COL_DATE,xRow) = apstrDay		'日付
					agstrHaichi(COL_TENPO,xRow) = aplngTenpoCd	'店舗CD
					agstrHaichi(COL_BUSYO,xRow) = aplngBusyoCd	'部署CD
					agstrHaichi(COL_KBN,xRow) = apintKinmKbn	'勤務区分
					agstrHaichi(COL_STIME,xRow) = xStime		'出勤時間
					agstrHaichi(COL_ETIME,xRow) = xEtime		'退勤時間
					agstrHaichi(COL_ROUDO,xRow) = 0				'労働時間(初期化)
					agstrHaichi(COL_KEIHI,xRow) = 0				'人件費(初期化)
					
					'xTekiyo         ・・・特定単価UP適用フラグ／0:適用しない, 1:適用する
					'xTanka(0～4)    ・・・基本単価
					'apTemp2(16,0)   ・・・残業UP設定／額面,割合登録 (画面は百分率入力)
					'apTemp2(17,0)   ・・・残業UP設定区分／0:金額, 1:UP率
					'apTemp(4,0)～apTemp(4,3)         ・・・単価1～4UP設定
					'apTemp(5,0)～apTemp(5,3)         ・・・単価1～4UP設定区分
					'aparyTanka(0,0)～aparyTanka(3,0) ・・・単価１～４(UPはなし)
					'aparyTTime(0)～aparyTTime(3)     ・・・単価１～４の時間数
					'aparyTTime(6)                    ・・・残業の時間数

					if xKihonFlg = 1 and ccur(aparyTanka(5,0)) = 9999999999 then '日給以外で単価1～4の設定がない
						for xCol = 0 to TANKA_MAX - 1
							'人件費					
							if cint(xTanka(4)) <> 0 then
								select case cint(apTemp(5,xCol))
								case 0
									agstrHaichi(COL_KEIHI,xRow) = ccur(agstrHaichi(COL_KEIHI,xRow)) + ccur(ccur(aparyTTime(xCol)/4) * ccur(ccur(xTanka(4)) + ccur(apTemp(4,xCol))))
								case 1
									agstrHaichi(COL_KEIHI,xRow) = ccur(agstrHaichi(COL_KEIHI,xRow)) + ccur(ccur(aparyTTime(xCol)/4) * ccur(ccur(xTanka(4)) * (ccur(apTemp(4,xCol)) + ccur(1))))
								end select
							else
								agstrHaichi(COL_KEIHI,xRow) = ccur(agstrHaichi(COL_KEIHI,xRow)) + ccur(ccur(aparyTTime(xCol)/4) * ccur(xTanka(4)))
							end if
							
							aparyTTime(4) = aparyTTime(4) + aparyTTime(xCol)
						next
						
						'人件費(残業分プラス)
						if cint(xTanka(4)) <> 0 then
							select case cint(apTemp2(17,0))
							case 0
								agstrHaichi(COL_KEIHI,xRow) = ccur(agstrHaichi(COL_KEIHI,xRow)) + ccur(ccur(aparyTTime(6)/4) * ccur(apTemp2(16,0)))
							case 1
								agstrHaichi(COL_KEIHI,xRow) = ccur(agstrHaichi(COL_KEIHI,xRow)) + ccur(ccur(aparyTTime(6)/4) * ccur(ccur(xTanka(4)) * (ccur(apTemp2(16,0)))))
							end select
						end if
						
						agstrHaichi(COL_ROUDO,xRow) = ccur(aparyTTime(4)/4)
					else
						'日給の場合、人件費の設定はあと
						if ccur(aparyTanka(5,0)) = 9999999999 then '日給以外
							for xCol = 0 to TANKA_MAX - 1
								'人件費					
								agstrHaichi(COL_KEIHI,xRow) = ccur(agstrHaichi(COL_KEIHI,xRow)) + ccur(ccur(aparyTTime(xCol)/4) * ccur(xTanka(xCol)))

								agstrHaichi(COL_ROUDO,xRow) = ccur(agstrHaichi(COL_ROUDO,xRow)) + ccur(aparyTTime(xCol)/4)
							next

							'人件費(残業分プラス)
							if cint(xTanka(4)) <> 0 then
								select case cint(apTemp2(17,0))
								case 0
									agstrHaichi(COL_KEIHI,xRow) = ccur(agstrHaichi(COL_KEIHI,xRow)) + ccur(ccur(aparyTTime(6)/4) * ccur(apTemp2(16,0)))
								case 1
									agstrHaichi(COL_KEIHI,xRow) = ccur(agstrHaichi(COL_KEIHI,xRow)) + ccur(ccur(aparyTTime(6)/4) * ccur(ccur(xTanka(4)) * (ccur(apTemp2(16,0)))))
								end select
							end if

						else '日給
							for xCol = 0 to TANKA_MAX - 1
							'時間のカウント(15分が何回か)
							xTTimeDay = xTTimeDay + ccur(aparyTTime(xCol)) '全体
							agstrHaichi(COL_ROUDO,xRow) = ccur(agstrHaichi(COL_ROUDO,xRow)) + ccur(aparyTTime(xCol)/4) 
							next
						end if
					end if
					
					'初期化----s
					xFlg = 0	
					for xCol = 0 to 6
						aparyTTime(xCol)=0
					next
					'初期化----e
				end if
				'①自店舗・自部署の場合△△△△△△△△△△△△△△△△△△△△△△△△△△
				'②他部署 Or ③他店舗の場合▽▽▽▽▽▽▽▽▽▽▽▽▽▽▽▽▽▽▽▽▽▽▽▽
				If xFlg = 4 Or xFlg = 6 Then

					'対象データの店舗CD・部署CDを取得
					xStr = ""
					xStr = xStr & "SELECT 店舗CD"
					xStr = xStr & "      ,部署CD"
					xStr = xStr & "  FROM E_人員配置F"
					xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
					xStr = xStr & "   AND 社員CD = " & aplngSyainCd
					xStr = xStr & "   AND 年月日 = '" & apstrDay & "'"
					xStr = xStr & "   AND 出勤時間 = '" & xStime & "'"
					Select Case cfMkArraySearchData(xStr,xOuenMasterCnt,xOuenMasterData,False)
						Case SQL_NG
						'DBエラー時処理
							Call csOutputLogTxt(err.number, "asGetData(update_new.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
							Call asDispHTML(99)
							Exit Function
					End Select

					xOuenRow = cfArrayCount(apstrOuen,2)
					Redim preserve apstrOuen(8,xOuenRow)
					apstrOuen(COL_SYAIN,xOuenRow) = aplngSyainCd			'従業員CD
					apstrOuen(COL_DATE,xOuenRow)  = apstrDay				'日付
					apstrOuen(COL_TENPO,xOuenRow) = xOuenMasterData(0,0)	'店舗CD
					apstrOuen(COL_BUSYO,xOuenRow) = xOuenMasterData(1,0)	'部署CD
					apstrOuen(COL_KBN,xOuenRow)   = apintKinmKbn			'勤務区分
					apstrOuen(COL_STIME,xOuenRow) = xStime					'出勤時間
					apstrOuen(COL_ETIME,xOuenRow) = xEtime					'退勤時間
					apstrOuen(COL_ROUDO,xOuenRow) = 0						'労働時間(初期化)
					apstrOuen(COL_KEIHI,xOuenRow) = 0						'人件費(初期化)
					
					'xTekiyo         ・・・特定単価UP適用フラグ／0:適用しない, 1:適用する
					'xTanka(0～4)    ・・・基本単価
					'apTemp2(16,0)   ・・・残業UP設定／額面,割合登録 (画面は百分率入力)
					'apTemp2(17,0)   ・・・残業UP設定区分／0:金額, 1:UP率
					'apTemp(4,0)～apTemp(4,3)         ・・・単価1～4UP設定
					'apTemp(5,0)～apTemp(5,3)         ・・・単価1～4UP設定区分
					'aparyTanka(0,0)～aparyTanka(3,0) ・・・単価１～４(UPはなし)
					'aparyTTime(0)～aparyTTime(3)     ・・・単価１～４の時間数
					'aparyTTime(6)                    ・・・残業の時間数

					If xKihonFlg = 1 And Ccur(aparyTanka(5,0)) = 9999999999 Then '日給以外で単価1～4の設定がない
						For xCol = 0 To TANKA_MAX - 1
							'人件費					
							If Cint(xTanka(4)) <> 0 Then
								Select Case Cint(apTemp(5,xCol))
								Case 0
									apstrOuen(COL_KEIHI,xOuenRow) = Ccur(apstrOuen(COL_KEIHI,xOuenRow)) + Ccur(Ccur(aparyTTime(xCol)/4) * Ccur(Ccur(xTanka(4)) + Ccur(apTemp(4,xCol))))
								Case 1
									apstrOuen(COL_KEIHI,xOuenRow) = Ccur(apstrOuen(COL_KEIHI,xOuenRow)) + Ccur(Ccur(aparyTTime(xCol)/4) * Ccur(Ccur(xTanka(4)) * (Ccur(apTemp(4,xCol)) + Ccur(1))))
								End Select
							Else
								apstrOuen(COL_KEIHI,xOuenRow) = Ccur(apstrOuen(COL_KEIHI,xOuenRow)) + Ccur(Ccur(aparyTTime(xCol)/4) * Ccur(xTanka(4)))
							End If
							
							aparyTTime(4) = aparyTTime(4) + aparyTTime(xCol)
						Next
						
						'人件費(残業分プラス)
						If Cint(xTanka(4)) <> 0 Then
							Select Case Cint(apTemp2(17,0))
							Case 0
								apstrOuen(COL_KEIHI,xOuenRow) = Ccur(apstrOuen(COL_KEIHI,xOuenRow)) + Ccur(Ccur(aparyTTime(6)/4) * Ccur(apTemp2(16,0)))
							Case 1
								apstrOuen(COL_KEIHI,xOuenRow) = Ccur(apstrOuen(COL_KEIHI,xOuenRow)) + Ccur(Ccur(aparyTTime(6)/4) * Ccur(Ccur(xTanka(4)) * (Ccur(apTemp2(16,0)))))
							End Select
						End If
						
						apstrOuen(COL_ROUDO,xOuenRow) = Ccur(aparyTTime(4)/4)
					Else
						'日給の場合、人件費の設定はあと
						If Ccur(aparyTanka(5,0)) = 9999999999 Then '日給以外
							For xCol = 0 To TANKA_MAX - 1
								'人件費					
								apstrOuen(COL_KEIHI,xOuenRow) = Ccur(apstrOuen(COL_KEIHI,xOuenRow)) + Ccur(Ccur(aparyTTime(xCol)/4) * Ccur(xTanka(xCol)))

								apstrOuen(COL_ROUDO,xOuenRow) = Ccur(apstrOuen(COL_ROUDO,xOuenRow)) + Ccur(aparyTTime(xCol)/4)
							Next

							'人件費(残業分プラス)
							If Cint(xTanka(4)) <> 0 Then
								Select Case Cint(apTemp2(17,0))
								Case 0
									apstrOuen(COL_KEIHI,xOuenRow) = Ccur(apstrOuen(COL_KEIHI,xOuenRow)) + Ccur(Ccur(aparyTTime(6)/4) * Ccur(apTemp2(16,0)))
								Case 1
									apstrOuen(COL_KEIHI,xOuenRow) = Ccur(apstrOuen(COL_KEIHI,xOuenRow)) + Ccur(Ccur(aparyTTime(6)/4) * Ccur(Ccur(xTanka(4)) * (Ccur(apTemp2(16,0)))))
								End Select
							End If

						Else '日給
							For xCol = 0 To TANKA_MAX - 1
							'時間のカウント(15分が何回か)
							xTTimeDay = xTTimeDay + Ccur(aparyTTime(xCol)) '全体
							apstrOuen(COL_ROUDO,xOuenRow) = Ccur(apstrOuen(COL_ROUDO,xOuenRow)) + Ccur(aparyTTime(xCol)/4) 
							Next
						End If
					End If
					
					'初期化----s
					xFlg = 0	
					For xCol = 0 To 6
						aparyTTime(xCol)=0
					Next
					'初期化----e
				End If
				'②他部署 Or ③他店舗の場合△△△△△△△△△△△△△△△△△△△△△△△△
			next
			
			'人件費(日給)
			if ccur(aparyTanka(5,0)) <> 9999999999 then
				'①自店舗・自部署の場合
				xRow = cfArrayCount(agstrHaichi,2)
				if xTTimeDay <> 0 then
					for xIdx = xDayworkCount to xRow - 1
						agstrHaichi(COL_KEIHI,xIdx) = (ccur(aparyTanka(5,0)) / ccur(xTTimeDay/4)) * agstrHaichi(COL_ROUDO,xIdx)
					next
				end if
				xDayworkCount = xRow

				'②他部署 Or ③他店舗の場合
				xOuenRow = cfArrayCount(apstrOuen,2)
				if xTTimeDay <> 0 Then
					for xIdx = xOuenDayworkCount to xOuenRow - 1
						apstrOuen(COL_KEIHI,xIdx) = (ccur(aparyTanka(5,0)) / ccur(xTTimeDay/4)) * apstrOuen(COL_ROUDO,xIdx)
					next
				end if
				xOuenDayworkCount = xOuenRow
			Else
				'①自店舗・自部署の場合
				If Trim(Request("hidKinKbn" & xLoopRow)) = "0" or Trim(Request("hidKinKbn" & xLoopRow)) = "1" Then
					xDayworkCount = xRow + 1
				End If
				
				'②他部署 Or ③他店舗の場合
				If xOuenRow > 0 Then
					xOuenDayworkCount = xOuenRow + 1
				End If
			end if

		end if
	next	
	
	afGetData = true	'戻値セット
	
End Function
%>

<%
Function afUpdData()
'************************************************************************
'*  関数名　　: Function afUpdData()
'*  機能概要　: ﾜｰｸへの登録・更新処理
'*  引数　　　: 無し
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 11.10.4 新規作成 by 神田
'************************************************************************
Dim xShainCd'従業員CD
Dim xDate
Dim xSql
Dim xShainAdd
Dim xRow	'行番号
Dim xCnt

On Error Resume Next

	afUpdData = False	'戻値初期化
	
	xShainCd = 0
	xDate    = ""
	'データ件数分繰り返す
	For xRow = 0 To cfArrayCount(agstrHaichi,2) - 1
		If xShainCd <> agstrHaichi(COL_SYAIN,xRow) Or xDate <> agstrHaichi(COL_DATE,xRow) Then
			xSql = ""
			xSql = xSql & " DELETE FROM WE_ｼﾌﾄ入力"
			xSql = xSql & "  WHERE SESSIONID = '" & apstrSessionId & "'"
			xSql = xSql & "    AND 作成日時  = '" & apstrCreateDate & "'"
			xSql = xSql & "    AND 企業CD = " & aglngKigyoCd
			xSql = xSql & "    AND 店舗CD = " & agstrHaichi(COL_TENPO,xRow)
			xSql = xSql & "    AND 部署CD = " & agstrHaichi(COL_BUSYO,xRow)
			xSql = xSql & "    AND 社員CD = " & agstrHaichi(COL_SYAIN,xRow)
			xSql = xSql & "    AND 年月日 = '" & agstrHaichi(COL_DATE,xRow) & "'"
			If agstrHaichi(COL_KBN,xRow) = "" Then
				'ﾜｰｸに登録しないものでﾃﾞｰﾀが存在するものを削除
				xSql = xSql & "    AND 勤務区分 < 2"
			End If
			'従業員追加で追加されたﾚｺｰﾄﾞは削除しない
			xSql = xSql & "    AND (社員追加順 = 0"
			xSql = xSql & "         OR (社員追加順 <> 0 AND 出勤時間 <> ''))"
			'SQL実行
			objConn.EXECUTE xSql,xCnt
			If err<>0 Then
			'ｴﾗｰ処理
				Call csOutputLogTxt(err.number, "afUpdData(update_new.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
				Call asDispHTML(99)
				Exit Function
			End If
	    End If
	    
	    If agstrHaichi(COL_KBN,xRow)<>"" Then
			'社員追加順を取得
			xSql = ""
			xSql = xSql & " SELECT MAX(社員追加順) FROM WE_ｼﾌﾄ入力"
			xSql = xSql & "  WHERE SESSIONID = '" & apstrSessionId & "'"
			xSql = xSql & "    AND 作成日時 = '" & apstrCreateDate & "'"
			xSql = xSql & "    AND 社員CD = " & agstrHaichi(COL_SYAIN,xRow)
			xSql = xSql & "  GROUP BY 企業CD,社員CD"
			Select Case cfGetSearchData(xSql,xShainAdd,False)
				Case SQL_NG
				'ｴﾗｰ処理
					Call csOutputLogTxt(err.number, "afUpdData(update_new.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
					Call asDispHTML(99)
					Exit Function
				Case SQL_DATA_NONE
				'ﾃﾞｰﾀ無し
					xShainAdd = 0
			End Select
			'ﾜｰｸへの登録処理
			xSql = ""
			xSql = xSql & " INSERT INTO WE_ｼﾌﾄ入力 ("
			xSql = xSql & " SESSIONID"
			xSql = xSql & ",作成日時"
			xSql = xSql & ",企業CD"
			xSql = xSql & ",社員CD"
			xSql = xSql & ",年月日"
			xSql = xSql & ",店舗CD"
			xSql = xSql & ",部署CD"
			xSql = xSql & ",勤務区分"
			xSql = xSql & ",出勤時間"
			xSql = xSql & ",退勤時間"
			xSql = xSql & ",労働時間"
			xSql = xSql & ",人件費"
			xSql = xSql & ",時間指定ﾌﾗｸﾞ"
			xSql = xSql & ",労働時間ﾌﾗｸﾞ"
			xSql = xSql & ",休憩時間ﾌﾗｸﾞ"
			xSql = xSql & ",社員追加順"
			xSql = xSql & ") VALUES ("
			xSql = xSql & " '" & apstrSessionId & "'"
			xSql = xSql & ",'" & apstrCreateDate & "'"
			xSql = xSql & ","  & aglngKigyoCd
			xSql = xSql & ","  & agstrHaichi(COL_SYAIN,xRow)
			xSql = xSql & ",'" & agstrHaichi(COL_DATE,xRow) & "'"
			xSql = xSql & ","  & agstrHaichi(COL_TENPO,xRow)
			xSql = xSql & ","  & agstrHaichi(COL_BUSYO,xRow)
			xSql = xSql & ","  & agstrHaichi(COL_KBN,xRow)
			xSql = xSql & ",'" & agstrHaichi(COL_STIME,xRow) & "'"
			xSql = xSql & ",'" & agstrHaichi(COL_ETIME,xRow) & "'"
			xSql = xSql & ","  & agstrHaichi(COL_ROUDO,xRow)
			xSql = xSql & ","  & agstrHaichi(COL_KEIHI,xRow)
			xSql = xSql & ",0"
			xSql = xSql & ",0"
			xSql = xSql & ",0"
			xSql = xSql & "," & CLng(xShainAdd)
			xSql = xSql & ")"
			'SQL実行
			objConn.EXECUTE xSql
			'HTML作成
			If err<>0 Then
			'ｴﾗｰ処理
				Call csOutputLogTxt(err.number, "afUpdData(update_new.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
				Call asDispHTML(99)
				Exit Function
			End If

			xSql = ""
			xSql = xSql & " UPDATE WE_ｼﾌﾄ入力 SET "
			xSql = xSql & "   勤務区分 = " & agstrHaichi(COL_KBN,xRow)
			xSql = xSql & "  WHERE SESSIONID = '" & apstrSessionId & "'"
			xSql = xSql & "    AND 作成日時  = '" & apstrCreateDate & "'"
			xSql = xSql & "    AND 企業CD = " & aglngKigyoCd
			xSql = xSql & "    AND 社員CD = " & agstrHaichi(COL_SYAIN,xRow)
			xSql = xSql & "    AND 年月日 = '" & agstrHaichi(COL_DATE,xRow) & "'"
			'従業員追加で追加されたﾚｺｰﾄﾞはUpdateしない
			xSql = xSql & "    AND (社員追加順 = 0 AND 出勤時間 <> '')"
			xSql = xSql & "     OR (社員追加順 <> 0 AND 出勤時間 <> '')"
			'SQL実行
			objConn.EXECUTE xSql
			If err<>0 Then
			'ｴﾗｰ処理
				Call csOutputLogTxt(err.number, "afUpdData(update_new.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
				Call asDispHTML(99)
				Exit Function
			End If
		End If
		
		xShainCd = agstrHaichi(COL_SYAIN,xRow)
		xDate    = agstrHaichi(COL_DATE,xRow)
	Next

	'応援ﾃﾞｰﾀ登録処理
	'データ件数分繰り返す
	For xRow = 0 To cfArrayCount(apstrOuen,2) - 1
		'ﾜｰｸへの更新処理(人件費のみ)
		xSql = ""
		xSql = xSql & " UPDATE WE_ｼﾌﾄ入力 SET"
		xSql = xSql & " 人件費 = " & apstrOuen(COL_KEIHI,xRow)
		xSql = xSql & "  WHERE SESSIONID = '" & apstrSessionId & "'"
		xSql = xSql & "    AND 作成日時 = '" & apstrCreateDate & "'"
		xSql = xSql & "    AND 企業CD = " & aglngKigyoCd
		xSql = xSql & "    AND 社員CD = " & apstrOuen(COL_SYAIN,xRow)
		xSql = xSql & "    AND 年月日 = '" & apstrOuen(COL_DATE,xRow) & "'"
		xSql = xSql & "    AND 出勤時間 = '" & apstrOuen(COL_STIME,xRow) & "'"
		'SQL実行
		objConn.EXECUTE xSql
		'HTML作成
		If err<>0 Then
		'ｴﾗｰ処理
			Call csOutputLogTxt(err.number, "afUpdData(update_new.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asDispHTML(99)
			Exit Function
		End If
	Next


	afUpdData = True
	
End Function
%>

<%
Function afKoushinData()
'************************************************************************
'*  関数名　　: Function afKoushinData()
'*  機能概要　: ﾜｰｸからの更新処理
'*  引数　　　: 無し
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 11.10.4 新規作成 by 神田
'*			　: Rev 13.3.13 人件費対応（E_人員配置Fへの項目名追加対応） by 吉村
'************************************************************************
Dim xSql
Dim xCount
Dim xData()
Dim xIdx
Const CON_KIGYO = 0
Const CON_TENPO = 1
Const CON_BUSHO = 2
Const CON_SHAIN = 3
Const CON_DATE  = 4

On Error Resume Next

	afKoushinData = False

	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & " 企業CD"
	xSql = xSql & ",店舗CD"
	xSql = xSql & ",部署CD"
	xSql = xSql & ",社員CD"
	xSql = xSql & ",年月日"
	xSql = xSql & "   FROM WE_ｼﾌﾄ入力"
	xSql = xSql & "  WHERE SESSIONID = '" & apstrSessionId & "'"
	xSql = xSql & "    AND 作成日時 = '" & apstrCreateDate & "'"
	xSql = xSql & "  GROUP BY 企業CD"
	xSql = xSql & "          ,店舗CD"
	xSql = xSql & "          ,部署CD"
	xSql = xSql & "          ,社員CD"
	xSql = xSql & "          ,年月日"
	'UNION WE_ｼﾌﾄ入力に存在する社員CDで検索条件の店舗・部署CDのﾃﾞｰﾀ
	xSql = xSql & " UNION"
	xSql = xSql & " SELECT"
	xSql = xSql & " WE_ｼﾌﾄ入力.企業CD"
	xSql = xSql & "," & aglngSelTenpoCd & "AS 店舗CD"
	If aglngSelBusyoCd <> "NOSELECT" Then
		xSql = xSql & "," & aglngSelBusyoCd & "AS 部署CD"
	Else
		xSql = xSql & ",CASE WHEN M_社員.新店舗開始日 <= WE_ｼﾌﾄ入力.年月日"
		xSql = xSql & "      THEN M_社員.新部署CD ELSE M_社員.部署CD END AS 部署CD"
	End If
	xSql = xSql & ",WE_ｼﾌﾄ入力.社員CD"
	xSql = xSql & ",WE_ｼﾌﾄ入力.年月日"
	xSql = xSql & "   FROM WE_ｼﾌﾄ入力"
	If aglngSelBusyoCd = "NOSELECT" Then
		xSql = xSql & "   LEFT JOIN M_社員"
		xSql = xSql & "     ON WE_ｼﾌﾄ入力.企業CD = M_社員.企業CD"
		xSql = xSql & "    AND WE_ｼﾌﾄ入力.社員CD = M_社員.社員CD"
	End If
	xSql = xSql & "  WHERE WE_ｼﾌﾄ入力.SESSIONID = '" & apstrSessionId & "'"
	xSql = xSql & "    AND WE_ｼﾌﾄ入力.作成日時 = '" & apstrCreateDate & "'"
	xSql = xSql & "  GROUP BY WE_ｼﾌﾄ入力.企業CD"
	If aglngSelBusyoCd = "NOSELECT" Then
		xSql = xSql & "          ,M_社員.新店舗開始日"
		xSql = xSql & "          ,M_社員.部署CD"
		xSql = xSql & "          ,M_社員.新部署CD"
	End If
	xSql = xSql & "          ,WE_ｼﾌﾄ入力.社員CD"
	xSql = xSql & "          ,WE_ｼﾌﾄ入力.年月日"
	Select Case cfMkArraySearchData(xSql,xCount,xData,False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afKoushinData(update_new.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asDispHTML(99)
			Exit Function
		Case SQL_DATA_NONE
			afKoushinData = True
			Exit Function
		Case SQL_SUCCESS
    End Select


	objConn.BeginTrans	'ﾄﾗﾝｻﾞｸｼｮﾝ開始

	For xIdx = 0 To Ubound(xData,2)
		xSql = ""
		xSql = xSql & " DELETE FROM E_人員配置F"
		xSql = xSql & "  WHERE 企業CD = " & xData(CON_KIGYO,xIdx)
		xSql = xSql & "    AND 店舗CD = " & xData(CON_TENPO,xIdx)
		xSql = xSql & "    AND 部署CD = " & xData(CON_BUSHO,xIdx)
		xSql = xSql & "    AND 社員CD = " & xData(CON_SHAIN,xIdx)
		xSql = xSql & "    AND 年月日 = '" & xData(CON_DATE,xIdx) & "'"
		'SQL実行
		objConn.EXECUTE xSql
		If err<>0 Then
		'ｴﾗｰ処理
			objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
			Call csOutputLogTxt(err.number, "afKoushinData(update_new.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asDispHTML(99)
			Exit Function
		End If
	Next

	xSql = ""
	xSql = xSql & " INSERT INTO [E_人員配置F] ([企業CD],[社員CD],[年月日],[店舗CD],[部署CD],[勤務区分],[出勤時間],[退勤時間],[労働時間],[人件費],[ﾕｰｻﾞID],[更新日付])"
	xSql = xSql & " SELECT 企業CD"
	xSql = xSql & "       ,社員CD"
	xSql = xSql & "       ,年月日"
	xSql = xSql & "       ,店舗CD"
	xSql = xSql & "       ,部署CD"
	xSql = xSql & "       ,勤務区分"
	xSql = xSql & "       ,出勤時間"
	xSql = xSql & "       ,退勤時間"
	xSql = xSql & "       ,労働時間"
	xSql = xSql & "       ,人件費"
	xSql = xSql & "       ,'" & Session("LogonID") & "' AS ﾕｰｻﾞID"
	xSql = xSql & "       ,'" & cfSetDatetime() & "' AS 更新日付"
	xSql = xSql & "   FROM WE_ｼﾌﾄ入力"
	xSql = xSql & "  WHERE SESSIONID = '" & apstrSessionId & "'"
	xSql = xSql & "    AND 作成日時 = '" & apstrCreateDate & "'"
	xSql = xSql & "    AND 勤務区分 = 0"
	'SQL実行
	objConn.EXECUTE xSql
	If err<>0 Then
	'ｴﾗｰ処理
		objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
		Call csOutputLogTxt(err.number, "afKoushinData(update_new.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		Call asDispHTML(99)
		Exit Function
	End If

	objConn.CommitTrans	'ｺﾐｯﾄ


	afKoushinData = True

End Function
%>
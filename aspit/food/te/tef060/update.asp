<!-- update.asp -->
<!--#INCLUDE FILE="../common/vbs_vbscript.asp"-->
<%
'************************************************************************
'*	ファイル名　: update.asp
'*  機能概要　　: データの更新処理
'*  備考　　　　:
'*  更新履歴　　: Rev 11.12.13 新規作成 by 神田
'*  　　　　　　: Rev 12.8.8   週間ｼﾌﾄ入力用に関数共通化 by 神田
'*  　　　　　　: Rev 12.9.14  新勤怠4次フェーズ対応 by 神田
'*  　　　　　　: Rev 14.9.22 勤怠シフト改修三次 by 内田
'*  　　　　　  : Rev 15.8.24 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*              : Rev 21.8.4  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
%>

<%
Dim apstrShiftTime		'シフト開始時間
Dim apintMaxRow			'更新件数
Dim apstrHaichi()		'更新用配列

'INDEX
Const P_CON_UPD_SHAIN = 0	'従業員CD
Const P_CON_UPD_DATE  = 1	'年月日
Const P_CON_UPD_KIGYO = 2	'企業CD
Const P_CON_UPD_TENPO = 3	'店舗CD
Const P_CON_UPD_BUSHO = 4	'部署CD
Const P_CON_UPD_KBN   = 5	'勤務区分
Const P_CON_UPD_STIME = 6	'出勤時間
Const P_CON_UPD_ETIME = 7	'退勤時間
Const P_CON_UPD_MTENPO    = 8	'所属店舗CD
Const P_CON_UPD_MTENPO_NM = 9	'所属店舗名称
Const P_CON_UPD_MBUSHO    = 10	'所属部署CD
Const P_CON_UPD_MBUSHO_NM = 11	'所属部署名称
Const P_CON_UPD_SHAIN_KBN = 12	'社員区分
Const P_CON_UPD_SHAIN_NM  = 13	'氏名
Const P_CON_UPD_BIRTH_FLG = 14	'生年月日ﾌﾗｸﾞ
Const P_CON_UPD_RANK      = 15	'ﾗﾝｸ
Const P_CON_UPD_HYOUKA    = 16	'評価
Const P_CON_UPD_KANRI_1   = 17	'管理区分1
Const P_CON_UPD_KANRI_2   = 18	'管理区分2
Const P_CON_UPD_KANRI_3   = 19	'管理区分3
Const P_CON_UPD_COMMENT   = 20	'ｺﾒﾝﾄ
Const P_CON_UPD_COMT_FLG  = 21	'ｺﾒﾝﾄﾌﾗｸﾞ
Const P_CON_UPD_ADD_FLG   = 22	'社員追加順
Const P_CON_UPD_COPY_DATE = 23	'複写元年月日
Const P_CON_UPD_SHIFT_NM  = 24	'ｼﾌﾄﾊﾟﾀｰﾝ略称
Const P_CON_UPD_TAISHOKUSHA_FLG  = 25	'退職者ﾌﾗｸﾞ
Const P_CON_UPD_TAISHO_FLG= 26	'対象ﾌﾗｸﾞ
Const P_CON_UPD_KINMU_KBN = 27	'勤務区分('I'or'O'付き)
Const P_CON_UPD_COPY_FLG  = 28	'複写ﾌﾗｸﾞ
Const P_CON_UPD_SHIFT_CD  = 29	'ｼﾌﾄﾊﾟﾀｰﾝCD
'TODO更新　表示用社員CDを追加
Const P_CON_UPD_HYOJISHAIN = 30	'表示用従業員CD

Const P_CON_UPD_MAX   = 30
%>

<%
Function afGetData()
'************************************************************************
'*  関数名　　: Function afGetData()
'*  機能概要　: 更新データの作成
'*  引数　　　: 無し
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'*  　　　　　: Rev 14.9.22 勤怠シフト改修三次 by 内田
'*            : Rev 21.8.4  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xShainCode	'従業員CD
Dim xDate		'日付
Dim xKinmuKubun	'勤務区分
Dim xKigyoCode	'企業CD
Dim xTenpoCode	'店舗CD
Dim xBushoCode	'部署CD
Dim xOuenFlg	'応援ﾌﾗｸﾞ
Dim xTimeTbl	'ﾀｲﾑﾃｰﾌﾞﾙ
Dim xPatternCD	'ﾊﾟﾀｰﾝCD
Dim xCopyFromToFlg	'複写元先ﾌﾗｸﾞ

Dim xLoopRow	'ﾙｰﾌﾟｶｳﾝﾀ
Dim xIdx		'ﾙｰﾌﾟｶｳﾝﾀ
Dim xRow		'行番号
Dim xFlg		'フラグ
Dim xStime		'開始時間
Dim xEtime		'終了時間
Dim xSql		'SQL文
Dim xJiTenCnt	'自店舗ﾃﾞｰﾀ数
Dim xCnt
Dim xData()
Dim xInfoIdx

	afGetData = False

	'更新件数
	apintMaxRow = Request("hidMaxRow")
	'シフト開始時間
	apstrShiftTime = Request("hidShiftTime")
	
    'response.write(Request("hidSyaiCd2"))
    'response.end
	'データ件数分繰り返す
	For xLoopRow = 0 To apintMaxRow

		xShainCode  = Request("hidSyaiCd" & xLoopRow)			'従業員CD
		xDate       = Request("hidDay" & xLoopRow)				'日付
		xKinmuKubun = Trim(Request("hidKinmuKubun" & xLoopRow))	'勤務区分
		xKigyoCode  = Request("hidKigyo" & xLoopRow)			'企業CD
		xTenpoCode  = Request("hidTenpo" & xLoopRow)			'店舗CD
		xBushoCode  = Request("hidBusyo" & xLoopRow)			'部署CD
		xOuenFlg    = Request("hidOuen" & xLoopRow)				'応援フラグ
		xTimeTbl    = Split(Request("hidcel" & xLoopRow),",")	'ﾀｲﾑﾃｰﾌﾞﾙ
		xPatternCD  = Request("hidPatternCD" & xLoopRow)		'ﾊﾟﾀｰﾝCD
		xCopyFromToFlg = Request("hidCopyFromToFlg" & xLoopRow)	'複写元先ﾌﾗｸﾞ

		'ﾜｰｸに登録済みの社員ﾏｽﾀ情報を取得
		xSql = ""
        'TODO社員CDを追加
		xSql = xSql & " SELECT 所属店舗CD "
		xSql = xSql & "      , 所属店舗名称 "
		xSql = xSql & "      , 所属部署CD "
		xSql = xSql & "      , 所属部署名称 "
		xSql = xSql & "      , 社員区分 "
		xSql = xSql & "      , 氏名 "
		xSql = xSql & "      , 生年月日ﾌﾗｸﾞ "
		xSql = xSql & "      , ﾗﾝｸ "
		xSql = xSql & "      , 評価 "
		xSql = xSql & "      , 管理区分名称1 "
		xSql = xSql & "      , 管理区分名称2 "
		xSql = xSql & "      , 管理区分名称3 "
		xSql = xSql & "      , ｺﾒﾝﾄ "
		xSql = xSql & "      , ｺﾒﾝﾄﾌﾗｸﾞ "
		xSql = xSql & "      , 社員追加順 "
		xSql = xSql & "      , 複写元年月日 "
		xSql = xSql & "      , ｼﾌﾄﾊﾟﾀｰﾝ略称 "
		xSql = xSql & "      , 退職者ﾌﾗｸﾞ "
        xSql = xSql & "      , 社員CD "
		xSql = xSql & "   FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F "
		xSql = xSql & "  WHERE SESSIONID = '" & apstrSessionId & "'"
		xSql = xSql & "    AND 作成日時  = '" & apstrCreateDate & "'"
        xSql = xSql & "    AND サーバー名 = '" & cfGetServerName() & "'"
		xSql = xSql & "    AND 企業CD = " & xKigyoCode
        'TODO表示用社員CDに変更
		xSql = xSql & "    AND 表示用社員CD = " & xShainCode
		xSql = xSql & "    AND 年月日 = '" & xDate & "'"
		Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
			Case SQL_NG
			'ｴﾗｰ処理
				Call csOutputLogTxt(err.number, "afGetData(update.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
				Call asMakeHtml_Error(99)
				Exit Function
			Case SQL_DATA_NONE
			'ﾃﾞｰﾀ無し
			Case SQL_SUCCESS
			'ﾃﾞｰﾀ有り
				'勤務区分チェック
				If InStr(1,xKinmuKubun,"O") > 0 Then
					'休み⇒所属店舗・所属部署で登録
					xRow = cfArrayCount(apstrHaichi,2)
					ReDim Preserve apstrHaichi(P_CON_UPD_MAX,xRow)	
                    'TODOxData社員CDに変更
					apstrHaichi(P_CON_UPD_SHAIN,xRow) = xData(18, 0)	'従業員CD
                    'TODO更新　表示用社員CDを追加
					apstrHaichi(P_CON_UPD_HYOJISHAIN,xRow) = xShainCode	    '表示用従業員CD
					apstrHaichi(P_CON_UPD_DATE,xRow)  = xDate		'日付
					apstrHaichi(P_CON_UPD_KIGYO,xRow) = xKigyoCode	'企業CD
					apstrHaichi(P_CON_UPD_TENPO,xRow) = xData(0, 0)	'店舗CD
					apstrHaichi(P_CON_UPD_BUSHO,xRow) = xData(2, 0)	'部署CD
					apstrHaichi(P_CON_UPD_KBN,xRow)   = Replace(Replace(xKinmuKubun,"O",""),"I","")	'勤務区分
					apstrHaichi(P_CON_UPD_STIME,xRow) = ""			'出勤時間
					apstrHaichi(P_CON_UPD_ETIME,xRow) = ""			'退勤時間
					'所属店舗CD～退職者ﾌﾗｸﾞをｾｯﾄ
					For xInfoIdx = 0 To Ubound(xData,1)
						apstrHaichi(P_CON_UPD_MTENPO + xInfoIdx, xRow) = xData(xInfoIdx, 0)
					Next
					'対象ﾌﾗｸﾞをｾｯﾄ
					apstrHaichi(P_CON_UPD_TAISHO_FLG,xRow) = 0	'←人件費の計算を行わない
					'勤務区分をそのままｾｯﾄ
					apstrHaichi(P_CON_UPD_KINMU_KBN,xRow) = xKinmuKubun
					'複写ﾌﾗｸﾞをｾｯﾄ
					apstrHaichi(P_CON_UPD_COPY_FLG,xRow) = xCopyFromToFlg
					'ｼﾌﾄﾊﾟﾀｰﾝCDをｾｯﾄ
					apstrHaichi(P_CON_UPD_SHIFT_CD,xRow) = 0   '自由設定
				Else
					'出勤
					xFlg = False
					xStime = ""
					xEtime = ""
					xJiTenCnt = 0
					For xIdx = 0 To P_CON_TIMECELL_COUNT
						'自店舗・自部署ﾃﾞｰﾀ、開始時間をｾｯﾄ
						If CStr(xTimeTbl(xIdx)) = "1" And xFlg = False Then
							xStime = cfGetTime(xIdx,apstrShiftTime,0)
							xFlg   = True
						End If

						'自店舗・自部署ﾃﾞｰﾀ、終了時間をｾｯﾄ
						If ( CStr(xTimeTbl(xIdx)) <> "1" And xFlg = True ) _
						  Or xIdx = P_CON_TIMECELL_COUNT Then

							If CStr(xTimeTbl(xIdx)) <> "1" And xFlg = True Then
								xEtime = cfGetTime(xIdx,apstrShiftTime,0)
							Else
								xEtime = cfGetTime(0,apstrShiftTime,0)
							End If
							xFlg   = False
						End If

						'開始・終了時間を配列にｾｯﾄ
						If xStime <> "" And xEtime <> "" Then
							xRow = cfArrayCount(apstrHaichi,2)
							ReDim Preserve apstrHaichi(P_CON_UPD_MAX,xRow)
                            'TODOxData社員CDに変更
							apstrHaichi(P_CON_UPD_SHAIN,xRow) = xData(18, 0)	'従業員CD
                            'TODO更新　表示用社員CDを追加
                            apstrHaichi(P_CON_UPD_HYOJISHAIN,xRow) = xShainCode	    '表示用従業員CD
							apstrHaichi(P_CON_UPD_DATE,xRow)  = xDate		'日付
							apstrHaichi(P_CON_UPD_KIGYO,xRow) = xKigyoCode	'企業CD
							apstrHaichi(P_CON_UPD_TENPO,xRow) = xTenpoCode	'店舗CD
							apstrHaichi(P_CON_UPD_BUSHO,xRow) = xBushoCode	'部署CD
							apstrHaichi(P_CON_UPD_KBN,xRow)   = Replace(Replace(xKinmuKubun,"O",""),"I","")	'勤務区分
							apstrHaichi(P_CON_UPD_STIME,xRow) = xStime		'出勤時間
							apstrHaichi(P_CON_UPD_ETIME,xRow) = xEtime		'退勤時間
							'所属店舗CD～退職者ﾌﾗｸﾞをｾｯﾄ
							For xInfoIdx = 0 To Ubound(xData,1)
								apstrHaichi(P_CON_UPD_MTENPO + xInfoIdx, xRow) = xData(xInfoIdx, 0)
							Next
							'対象ﾌﾗｸﾞをｾｯﾄ
							apstrHaichi(P_CON_UPD_TAISHO_FLG,xRow) = 1	'←人件費の計算を行う
							'勤務区分をそのままｾｯﾄ
							apstrHaichi(P_CON_UPD_KINMU_KBN,xRow) = xKinmuKubun
					        '複写ﾌﾗｸﾞをｾｯﾄ
					        apstrHaichi(P_CON_UPD_COPY_FLG,xRow) = xCopyFromToFlg
					        'ｼﾌﾄﾊﾟﾀｰﾝCDをｾｯﾄ
					        apstrHaichi(P_CON_UPD_SHIFT_CD,xRow) = xPatternCD
							'時間ﾘｾｯﾄ
							xStime = ""
							xEtime = ""
							'ｶｳﾝﾄｱｯﾌﾟ
							xJiTenCnt = xJiTenCnt + 1
						End If
					Next
					
					If xJiTenCnt = 0 Then
						'ﾜｰｸにﾃﾞｰﾀがあるのに、自店舗ﾃﾞｰﾀが無い場合
						xRow = cfArrayCount(apstrHaichi,2)
						ReDim Preserve apstrHaichi(P_CON_UPD_MAX,xRow)
                        'TODOxData社員CDに変更
						apstrHaichi(P_CON_UPD_SHAIN,xRow) = xData(18, 0)	'従業員CD
                        'TODO更新　表示用社員CDを追加
                        apstrHaichi(P_CON_UPD_HYOJISHAIN,xRow) = xShainCode	    '表示用従業員CD
						apstrHaichi(P_CON_UPD_DATE,xRow)  = xDate		'日付
						apstrHaichi(P_CON_UPD_KIGYO,xRow) = xKigyoCode	'企業CD
						apstrHaichi(P_CON_UPD_TENPO,xRow) = xTenpoCode	'店舗CD
						apstrHaichi(P_CON_UPD_BUSHO,xRow) = xBushoCode	'部署CD
						apstrHaichi(P_CON_UPD_KBN,xRow)   = "Null"		'勤務区分
						apstrHaichi(P_CON_UPD_STIME,xRow) = ""			'出勤時間
						apstrHaichi(P_CON_UPD_ETIME,xRow) = ""			'退勤時間
						'所属店舗CD～退職者ﾌﾗｸﾞをｾｯﾄ
						For xInfoIdx = 0 To Ubound(xData,1)
							apstrHaichi(P_CON_UPD_MTENPO + xInfoIdx, xRow) = xData(xInfoIdx, 0)
						Next
						'対象ﾌﾗｸﾞをｾｯﾄ
						apstrHaichi(P_CON_UPD_TAISHO_FLG,xRow) = 1	'←人件費の計算を行う
						'勤務区分をそのままｾｯﾄ
						apstrHaichi(P_CON_UPD_KINMU_KBN,xRow) = "O"	'←公休扱い
					    '複写ﾌﾗｸﾞをｾｯﾄ
					    apstrHaichi(P_CON_UPD_COPY_FLG,xRow) = xCopyFromToFlg
					    'ｼﾌﾄﾊﾟﾀｰﾝCDをｾｯﾄ
					    apstrHaichi(P_CON_UPD_SHIFT_CD,xRow) = 0   '自由設定
					End If
				End If
		End Select
	Next

	afGetData = True

End Function
%>

<%
Function afUpdData()
'************************************************************************
'*  関数名　　: Function afUpdData()
'*  機能概要　: ﾜｰｸへの登録・更新処理
'*  引数　　　: 無し
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'*            : Rev 21.8.4  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xBackShainCd
Dim xBackDate
Dim xSql
Dim xShiftJun
Dim xRow	'行番号
Dim xCnt	'実行処理件数

On Error Resume Next

	afUpdData = False	'戻値初期化
	
	xBackShainCd = 0
	xBackDate    = ""
	'●●データ件数分繰り返す●●
	For xRow = 0 To cfArrayCount(apstrHaichi,2) - 1
		If clng(xBackShainCd) <> clng(apstrHaichi(P_CON_UPD_SHAIN,xRow)) Or xBackDate <> apstrHaichi(P_CON_UPD_DATE,xRow) Then
			'自店舗・自部署ﾃﾞｰﾀを削除する
			xSql = ""
			xSql = xSql & " DELETE FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F "
			xSql = xSql & "  WHERE WE_ｼﾌﾄﾃﾞｰﾀ更新F.SESSIONID = '" & apstrSessionId & "'"
			xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.作成日時  = '" & apstrCreateDate & "'"
            xSql = xSql & "    AND サーバー名 = '" & cfGetServerName() & "'"
			xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = " & apstrHaichi(P_CON_UPD_KIGYO,xRow)
			If InStr(1,apstrHaichi(P_CON_UPD_KINMU_KBN,xRow),"I") > 0 _
			   Or _
			   apstrHaichi(P_CON_UPD_KINMU_KBN,xRow) = "O" Then
			'「出勤の場合」または「ﾜｰｸにﾃﾞｰﾀがあるのに、自店舗ﾃﾞｰﾀが無い」は、自店舗・自部署を削除
			xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.店舗CD = " & apstrHaichi(P_CON_UPD_TENPO,xRow)
			xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.部署CD = " & apstrHaichi(P_CON_UPD_BUSHO,xRow)
			Else
			'休暇の場合は、店舗･部署にかかわらず削除
			End If
			xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員CD = " & apstrHaichi(P_CON_UPD_SHAIN,xRow)
			xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日 = '" & apstrHaichi(P_CON_UPD_DATE,xRow) & "'"
			'SQL実行
			objConn.EXECUTE xSql,xCnt
			If err<>0 Then
			'ｴﾗｰ処理
				Call csOutputLogTxt(err.number, "afUpdData(update.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
				Call asMakeHtml_Error(99)
				Exit Function
			End If
		End If

		If CStr(apstrHaichi(P_CON_UPD_KBN,xRow)) <> "Null" Then
		'公休以外の場合、ﾜｰｸ登録処理
			'ｼﾌﾄ順を取得
			xSql = ""
			xSql = xSql & " SELECT MAX(ｼﾌﾄ順) FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F"
			xSql = xSql & "  WHERE SESSIONID = '" & apstrSessionId & "'"
			xSql = xSql & "    AND 作成日時 = '" & apstrCreateDate & "'"
            xSql = xSql & "    AND サーバー名 = '" & cfGetServerName() & "'"
			xSql = xSql & "    AND 社員CD = " & apstrHaichi(P_CON_UPD_SHAIN,xRow)
			xSql = xSql & "  GROUP BY 企業CD,社員CD"
			Select Case cfGetSearchData(xSql,xShiftJun,False)
				Case SQL_NG
				'ｴﾗｰ処理
					Call csOutputLogTxt(err.number, "afUpdData(update.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
					Call asMakeHtml_Error(99)
					Exit Function
				Case SQL_DATA_NONE
				'ﾃﾞｰﾀ無し
					xShiftJun = 0
			End Select
			'ﾜｰｸのｼﾌﾄ順に＋1(とりあえずｷｰとして登録するため)
			xShiftJun = CLng(xShiftJun) + 1

			'ﾜｰｸへの登録処理
			xSql = ""
			xSql = xSql & " INSERT INTO WE_ｼﾌﾄﾃﾞｰﾀ更新F ("
			xSql = xSql & "  SESSIONID "
			xSql = xSql & ", 作成日時 "
			xSql = xSql & ", サーバー名 "
			xSql = xSql & ", 企業CD "
			xSql = xSql & ", 社員CD "
			xSql = xSql & ", 年月日 "
			xSql = xSql & ", 店舗CD "
			xSql = xSql & ", 部署CD "
			xSql = xSql & ", 勤務区分 "
			xSql = xSql & ", 出勤時間 "
			xSql = xSql & ", 退勤時間 "
			xSql = xSql & ", 労働時間 "
			xSql = xSql & ", 人件費 "
			xSql = xSql & ", 所属店舗CD "
			xSql = xSql & ", 所属店舗名称 "
			xSql = xSql & ", 所属部署CD "
			xSql = xSql & ", 所属部署名称 "
			xSql = xSql & ", 社員区分 "
			xSql = xSql & ", 氏名 "
			xSql = xSql & ", 生年月日ﾌﾗｸﾞ "
			xSql = xSql & ", ﾗﾝｸ "
			xSql = xSql & ", 評価 "
			xSql = xSql & ", 管理区分名称1 "
			xSql = xSql & ", 管理区分名称2 "
			xSql = xSql & ", 管理区分名称3 "
			xSql = xSql & ", ｺﾒﾝﾄ "
			xSql = xSql & ", ｺﾒﾝﾄﾌﾗｸﾞ "
			xSql = xSql & ", ｼﾌﾄ順 "
			xSql = xSql & ", 時間指定ﾌﾗｸﾞ "
			xSql = xSql & ", 労働時間ﾌﾗｸﾞ "
			xSql = xSql & ", 休憩時間ﾌﾗｸﾞ "
			xSql = xSql & ", 社員追加順 "
			xSql = xSql & ", 表示順 "
			xSql = xSql & ", 対象ﾌﾗｸﾞ "
			xSql = xSql & ", 複写元年月日 "
			xSql = xSql & ", ｼﾌﾄﾊﾟﾀｰﾝ略称 "
			xSql = xSql & ", 退職者ﾌﾗｸﾞ "
			xSql = xSql & ", 複写ﾌﾗｸﾞ "
			xSql = xSql & ", ｼﾌﾄﾊﾟﾀｰﾝCD "
            'TODO更新　表示用社員CDを追加
			xSql = xSql & ", 表示用社員CD "
			xSql = xSql & ") VALUES ("
			xSql = xSql & " '" & apstrSessionId & "'"
			xSql = xSql & ",'" & apstrCreateDate & "'"
			xSql = xSql & ",'" & cfGetServerName() & "'"
			xSql = xSql & ","  & apstrHaichi(P_CON_UPD_KIGYO,xRow)
			xSql = xSql & ","  & apstrHaichi(P_CON_UPD_SHAIN,xRow)
			xSql = xSql & ",'" & apstrHaichi(P_CON_UPD_DATE,xRow) & "'"
			xSql = xSql & ","  & apstrHaichi(P_CON_UPD_TENPO,xRow)
			xSql = xSql & ","  & apstrHaichi(P_CON_UPD_BUSHO,xRow)
			xSql = xSql & ","  & apstrHaichi(P_CON_UPD_KBN,xRow)
			xSql = xSql & ",'" & apstrHaichi(P_CON_UPD_STIME,xRow) & "'"
			xSql = xSql & ",'" & apstrHaichi(P_CON_UPD_ETIME,xRow) & "'"
			xSql = xSql & ",0"	'労働時間
			xSql = xSql & ",0"	'人件費
			xSql = xSql & ","  & apstrHaichi(P_CON_UPD_MTENPO,xRow)			'所属店舗CD
			xSql = xSql & ",'" & apstrHaichi(P_CON_UPD_MTENPO_NM,xRow) & "'"'所属店舗名称
			xSql = xSql & ","  & apstrHaichi(P_CON_UPD_MBUSHO,xRow)			'所属部署CD
			xSql = xSql & ",'" & apstrHaichi(P_CON_UPD_MBUSHO_NM,xRow) & "'"'所属部署名称
			xSql = xSql & ","  & apstrHaichi(P_CON_UPD_SHAIN_KBN,xRow)		'社員区分
			xSql = xSql & ",'" & apstrHaichi(P_CON_UPD_SHAIN_NM,xRow) & "'"	'氏名
			xSql = xSql & ","  & apstrHaichi(P_CON_UPD_BIRTH_FLG,xRow)		'生年月日ﾌﾗｸﾞ
			xSql = xSql & ","  & apstrHaichi(P_CON_UPD_RANK,xRow)			'ﾗﾝｸ
			xSql = xSql & ",'" & apstrHaichi(P_CON_UPD_HYOUKA,xRow) & "'"	'評価
			xSql = xSql & ",'" & apstrHaichi(P_CON_UPD_KANRI_1,xRow) & "'"	'管理区分1
			xSql = xSql & ",'" & apstrHaichi(P_CON_UPD_KANRI_2,xRow) & "'"	'管理区分2
			xSql = xSql & ",'" & apstrHaichi(P_CON_UPD_KANRI_3,xRow) & "'"	'管理区分3
			xSql = xSql & ",'" & apstrHaichi(P_CON_UPD_COMMENT,xRow) & "'"	'ｺﾒﾝﾄ
			xSql = xSql & ","  & apstrHaichi(P_CON_UPD_COMT_FLG,xRow)		'ｺﾒﾝﾄﾌﾗｸﾞ
			xSql = xSql & "," & xShiftJun	'ｼﾌﾄ順
			xSql = xSql & ",0"	'時間指定ﾌﾗｸﾞ
			xSql = xSql & ",0"	'労働時間ﾌﾗｸﾞ
			xSql = xSql & ",0"	'休憩時間ﾌﾗｸﾞ
			xSql = xSql & ","  & apstrHaichi(P_CON_UPD_ADD_FLG,xRow)		    '社員追加順
			xSql = xSql & ",0"	'表示順
			xSql = xSql & ","  & apstrHaichi(P_CON_UPD_TAISHO_FLG,xRow)		    '対象ﾌﾗｸﾞ
			xSql = xSql & ",'" & apstrHaichi(P_CON_UPD_COPY_DATE,xRow) & "'"	'複写元年月日
			xSql = xSql & ",'" & apstrHaichi(P_CON_UPD_SHIFT_NM,xRow) & "'"	    'ｼﾌﾄﾊﾟﾀｰﾝ略称
			xSql = xSql & "," & apstrHaichi(P_CON_UPD_TAISHOKUSHA_FLG,xRow)	    '退職者ﾌﾗｸﾞ
			xSql = xSql & "," & apstrHaichi(P_CON_UPD_COPY_FLG,xRow)	        '複写ﾌﾗｸﾞ
			xSql = xSql & "," & apstrHaichi(P_CON_UPD_SHIFT_CD,xRow)	        'ｼﾌﾄﾊﾟﾀｰﾝCD
            'TODO更新　表示用社員CDを追加
			xSql = xSql & ","  & apstrHaichi(P_CON_UPD_HYOJISHAIN,xRow)         '表示用社員CD
			xSql = xSql & ")"
			'SQL実行
			objConn.EXECUTE xSql
			'HTML作成
			If err<>0 Then
			'ｴﾗｰ処理
				Call csOutputLogTxt(err.number, "afUpdData(update.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
				Call asMakeHtml_Error(99)
				Exit Function
			End If

			'勤務区分を統一させる
			xSql = ""
			xSql = xSql & " UPDATE WE_ｼﾌﾄﾃﾞｰﾀ更新F SET "
			xSql = xSql & "   勤務区分 = " & apstrHaichi(P_CON_UPD_KBN,xRow)
			xSql = xSql & "   ,ｼﾌﾄﾊﾟﾀｰﾝCD = " & apstrHaichi(P_CON_UPD_SHIFT_CD,xRow)
			xSql = xSql & "  WHERE SESSIONID = '" & apstrSessionId & "'"
			xSql = xSql & "    AND 作成日時  = '" & apstrCreateDate & "'"
            xSql = xSql & "    AND サーバー名 = '" & cfGetServerName() & "'"
			xSql = xSql & "    AND 企業CD = " & apstrHaichi(P_CON_UPD_KIGYO,xRow)
			xSql = xSql & "    AND 社員CD = " & apstrHaichi(P_CON_UPD_SHAIN,xRow)
			xSql = xSql & "    AND 年月日 = '" & apstrHaichi(P_CON_UPD_DATE,xRow) & "'"
			'SQL実行
			objConn.EXECUTE xSql
			If err<>0 Then
			'ｴﾗｰ処理
				Call csOutputLogTxt(err.number, "afUpdData(update.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
				Call asMakeHtml_Error(99)
				Exit Function
			End If
		End If
		
		xBackShainCd = apstrHaichi(P_CON_UPD_SHAIN,xRow)
		xBackDate    = apstrHaichi(P_CON_UPD_DATE,xRow)
	Next

	'●●不正なデータ(出勤で出勤[退勤]時間無し)を削除する●●
	xSql = ""
	xSql = xSql & " DELETE FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F "
	xSql = xSql & "   FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F "
	xSql = xSql & "  INNER JOIN VM_勤怠基本勤務区分設定 "
	xSql = xSql & "     ON WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = VM_勤怠基本勤務区分設定.企業CD "
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.所属店舗CD = VM_勤怠基本勤務区分設定.店舗CD "
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.勤務区分 = VM_勤怠基本勤務区分設定.区分 "
	xSql = xSql & "  WHERE WE_ｼﾌﾄﾃﾞｰﾀ更新F.SESSIONID = '" & apstrSessionId & "' "
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.作成日時 = '" & apstrCreateDate & "' "
    xSql = xSql & "    AND サーバー名 = '" & cfGetServerName() & "'"
	xSql = xSql & "    AND ( WE_ｼﾌﾄﾃﾞｰﾀ更新F.出勤時間 = '' "
	xSql = xSql & "          OR "
	xSql = xSql & "          WE_ｼﾌﾄﾃﾞｰﾀ更新F.退勤時間 = '' "
	xSql = xSql & "        ) "
	xSql = xSql & "    AND VM_勤怠基本勤務区分設定.種別 = 0 "
	'SQL実行
	objConn.EXECUTE xSql,xCnt
	'HTML作成
	If err<>0 Then
	'ｴﾗｰ処理
		Call csOutputLogTxt(err.number, "afUpdData(update.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		Call asMakeHtml_Error(99)
		Exit Function
	End If

	'●●ｼﾌﾄ順を再設定＆表示順をﾘｾｯﾄ●●
	xSql = ""
	xSql = xSql & " UPDATE WE_ｼﾌﾄﾃﾞｰﾀ更新F "
	xSql = xSql & "    SET ｼﾌﾄ順 = WK_TABLE.ｼﾌﾄ順 "
	xSql = xSql & "      , 表示順 = 0 "
	xSql = xSql & "   FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F "
	xSql = xSql & "  INNER JOIN ( "
	xSql = xSql & "       SELECT SESSIONID,作成日時,サーバー名,企業CD,社員CD,年月日,出勤時間 "
	xSql = xSql & "            , ROW_NUMBER() OVER (PARTITION BY 企業CD,社員CD,年月日 "
	xSql = xSql & "                                 ORDER BY 企業CD,社員CD,年月日,出勤時間) AS ｼﾌﾄ順 "
	xSql = xSql & "         FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F "
	xSql = xSql & "        WHERE SESSIONID = '" & apstrSessionId & "' "
	xSql = xSql & "          AND 作成日時 = '" & apstrCreateDate & "' "
    xSql = xSql & "          AND サーバー名 = '" & cfGetServerName() & "'"
	xSql = xSql & "             ) WK_TABLE "
	xSql = xSql & "     ON WE_ｼﾌﾄﾃﾞｰﾀ更新F.SESSIONID = WK_TABLE.SESSIONID "
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.作成日時 = WK_TABLE.作成日時 "
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.サーバー名 = WK_TABLE.サーバー名 "
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = WK_TABLE.企業CD "
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員CD = WK_TABLE.社員CD "
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日 = WK_TABLE.年月日 "
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.出勤時間 = WK_TABLE.出勤時間 "
	xSql = xSql & "  WHERE WE_ｼﾌﾄﾃﾞｰﾀ更新F.SESSIONID = '" & apstrSessionId & "' "
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.作成日時 = '" & apstrCreateDate & "' "
    xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.サーバー名 = '" & cfGetServerName() & "'"
	'SQL実行
	objConn.EXECUTE xSql
	'HTML作成
	If err<>0 Then
	'ｴﾗｰ処理
		Call csOutputLogTxt(err.number, "afUpdData(update.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		Call asMakeHtml_Error(99)
		Exit Function
	End If


	afUpdData = True
	
End Function
%>

<%
Function afChangeWorkUpdate()
'************************************************************************
'*  関数名　　: Function afChangeWorkUpdate()
'*  機能概要　: 従業員入替処理
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'*  　　　　  : Rev 14.9.22 勤怠シフト改修三次 by 内田
'*            : Rev 21.8.4  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xSql
Dim xInsertSql
Dim xCount
Dim xTemp
Dim xIdx
Dim xShiftCount
Dim xTaishoDate
Dim xYobi

'ﾏｽﾀﾃﾞｰﾀ
Dim xSakiMasterData()	'入替先ﾏｽﾀﾃﾞｰﾀ
Dim xMotoMasterData()	'入替元ﾏｽﾀﾃﾞｰﾀ
Const CON_SHAIN_CD    = 0	'社員CD
Const CON_TENPO_CD    = 1	'店舗CD
Const CON_BUSHO_CD    = 2	'部署CD
Const CON_M_TENPO_CD  = 3	'所属店舗CD
Const CON_M_TENPO_NM  = 4	'所属店舗名称
Const CON_M_BUSHO_CD  = 5	'所属部署CD
Const CON_M_BUSHO_NM  = 6	'所属部署名称
Const CON_SHAIN_KBN   = 7	'社員区分
Const CON_SHAIN_NM    = 8	'氏名
Const CON_BIRTHDAY    = 9	'生年月日ﾌﾗｸﾞ
Const CON_RANK        = 10	'ﾗﾝｸ
Const CON_HYOUKA      = 11	'評価
Const CON_KANRI_1     = 12	'管理区分名称1
Const CON_KANRI_2     = 13	'管理区分名称2
Const CON_KANRI_3     = 14	'管理区分名称3
Const CON_COMMENT     = 15	'ｺﾒﾝﾄ
Const CON_COMMENT_FLG = 16	'ｺﾒﾝﾄﾌﾗｸﾞ
Const CON_ADD_FLG     = 17	'社員追加順
Const CON_PATTERN_NM  = 18  'ｼﾌﾄﾊﾟﾀｰﾝ略称

'ｼﾌﾄﾃﾞｰﾀ
Dim xSakiShiftData()	'入替先ｼﾌﾄﾃﾞｰﾀ
Dim xMotoShiftData()	'入替元ｼﾌﾄﾃﾞｰﾀ
Const CON_SHIFT_DATE  = 0	'年月日
Const CON_SHIFT_TENPO = 1	'店舗CD
Const CON_SHIFT_BUSHO = 2	'部署CD
Const CON_SHIFT_KINMU = 3	'勤務区分
Const CON_SHIFT_START = 4	'出勤時間
Const CON_SHIFT_END   = 5	'退勤時間
Const CON_SHIFT_TIME  = 6	'労働時間
Const CON_SHIFT_MONEY = 7	'人件費
Const CON_SHIFT_PATTERN_CD = 8  'ｼﾌﾄﾊﾟﾀｰﾝCD
Const CON_SHIFT_COPY_FLG = 9    '複写ﾌﾗｸﾞ


On Error Resume Next

	afChangeWorkUpdate = False
	
    'シフトを作成
	xTaishoDate = aplngChangeMotoDate

'★★①入替先ﾃﾞｰﾀの取得★★
	'◆◆ﾜｰｸにﾃﾞｰﾀが存在するか◆◆
    'TODO内部用社員CDに変更
	Select Case afSearchWEShiftDataExist(apstrSessionID, apstrCreateDate, aplngSelKigyoCd, aplngNaibuSyainCd, xTaishoDate, aplngSelTenpoCd, aplngSelBusyoCd, 2, true)
		Case SQL_NG
		'DBｴﾗｰ
			Call asMakeHtml_Error(99)
			Exit Function

		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し⇒各ﾏｽﾀから取得
	        '◆◆曜日・祝日を取得◆◆
	        xSql = "SELECT 年月日 FROM M_祝祭日 "
	        xSql = xSql & " WHERE 年月日 = '" & xTaishoDate & "'"
	        Select Case cfGetSearchData(xSql,xYobi,False)
		        Case SQL_SUCCESS
			        xYobi = 7
		        Case SQL_DATA_NONE
			        xYobi = Weekday(xYobi) - 1
		        Case SQL_NG
					Call csOutputLogTxt(err.number, "afChangeWorkUpdate(update.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			        Call asMakeHtml_Error(99)
			        Exit Function
	        End Select

			'●●ﾏｽﾀﾃﾞｰﾀ取得●●
			xSql = " SELECT M_社員.社員CD "
			xSql = xSql & "," & aplngSelTenpoCd & " AS 店舗CD "
			If aplngSelBusyoCd <> "NOSELECT" Then
				xSql = xSql & "," & aplngSelBusyoCd & " AS 部署CD "
			Else
				xSql = xSql & ",CASE WHEN M_社員.新店舗開始日 <= '" & xTaishoDate & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END AS 部署CD "
			End If
			xSql = xSql & ",CASE WHEN M_社員.新店舗開始日 <= '" & xTaishoDate & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END 所属店舗CD "
			xSql = xSql & ",M_店舗.店舗名称 "
			xSql = xSql & ",CASE WHEN M_社員.新店舗開始日 <= '" & xTaishoDate & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END 所属部署CD "
			xSql = xSql & ",M_部署.部署名称 "
			xSql = xSql & ",M_社員.社員区分 "
			xSql = xSql & ",M_社員.氏名 "
			xSql = xSql & ",CASE WHEN M_社員.生年月日 = '9999/99/99' THEN 0 "
			xSql = xSql & "      ELSE CASE WHEN CONVERT(VARCHAR,DATEADD(year,18,M_社員.生年月日),111) <= '" & xTaishoDate & "' THEN 2 "
			xSql = xSql & "                ELSE 1 "
			xSql = xSql & "           END"
			xSql = xSql & " END AS 生年月日ﾌﾗｸﾞ "
			xSql = xSql & ",M_社員.ｼﾌﾄ用ﾗﾝｸ "
			xSql = xSql & ",M_社員.評価 "
			xSql = xSql & ",ISNULL(WK_管理区分_1.管理区分名称,'') AS 管理区分名称1 "
			xSql = xSql & ",ISNULL(WK_管理区分_2.管理区分名称,'') AS 管理区分名称2 "
			xSql = xSql & ",ISNULL(WK_管理区分_3.管理区分名称,'') AS 管理区分名称3 "
			xSql = xSql & ",ISNULL(E_ｼﾌﾄ申請F.理由,'') AS 理由 "
			xSql = xSql & ",CASE WHEN ISNULL(E_ｼﾌﾄ申請F.理由,'') <> '' OR E_ｼﾌﾄ申請ｺﾒﾝﾄF.企業CD IS NOT NULL THEN 1"
			xSql = xSql & "      ELSE 0 END AS ｺﾒﾝﾄﾌﾗｸﾞ "
			xSql = xSql & ",0 AS 社員追加順 "
	        xSql = xSql & ",CASE WHEN M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD IS NULL "
	        xSql = xSql & "     THEN '' "
	        xSql = xSql & "     ELSE "
	        xSql = xSql & "         CASE WHEN M_社員.出勤ｼﾌﾄﾊﾟﾀｰﾝCD" & xYobi & " <> 0  "
	        xSql = xSql & "             THEN M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ略称 "
	        xSql = xSql & "             ELSE '' "
	        xSql = xSql & "             END "
	        xSql = xSql & "     END AS ﾊﾟﾀｰﾝ略称 "
			xSql = xSql & "  FROM M_社員 "
			'JOIN(M_店舗)
			xSql = xSql & "  LEFT JOIN M_店舗 "
			xSql = xSql & "    ON M_店舗.企業CD = M_社員.企業CD "
			xSql = xSql & "   AND M_店舗.店舗CD = CASE WHEN M_社員.新店舗開始日 <= '" & xTaishoDate & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END "
			'JOIN(M_部署)
			xSql = xSql & "  LEFT JOIN M_部署 "
			xSql = xSql & "    ON M_部署.企業CD = M_社員.企業CD "
			xSql = xSql & "   AND M_部署.部署CD = CASE WHEN M_社員.新店舗開始日 <= '" & xTaishoDate & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END "
			'JOIN(M_管理区分)
			xSql = xSql & "  LEFT JOIN M_管理区分 WK_管理区分_1 "
			xSql = xSql & "    ON WK_管理区分_1.企業CD = M_社員.企業CD "
			xSql = xSql & "   AND WK_管理区分_1.管理区分CD = M_社員.管理区分 "
			'JOIN(M_管理区分)
			xSql = xSql & "  LEFT JOIN M_管理区分 WK_管理区分_2 "
			xSql = xSql & "    ON WK_管理区分_2.企業CD = M_社員.企業CD "
			xSql = xSql & "   AND WK_管理区分_2.管理区分CD = M_社員.管理区分2 "
			'JOIN(M_管理区分)
			xSql = xSql & "  LEFT JOIN M_管理区分 WK_管理区分_3 "
			xSql = xSql & "    ON WK_管理区分_3.企業CD = M_社員.企業CD "
			xSql = xSql & "   AND WK_管理区分_3.管理区分CD = M_社員.管理区分3 "
			'JOIN(E_ｼﾌﾄ申請F)
			xSql = xSql & "  LEFT JOIN (SELECT 企業CD,社員CD,年月日,MAX(理由) AS 理由 "
			xSql = xSql & "               FROM E_ｼﾌﾄ申請F "
			xSql = xSql & "              GROUP BY 企業CD,社員CD,年月日 "
			xSql = xSql & "            ) E_ｼﾌﾄ申請F "
			xSql = xSql & "    ON E_ｼﾌﾄ申請F.企業CD = M_社員.企業CD "
			xSql = xSql & "   AND E_ｼﾌﾄ申請F.社員CD = M_社員.社員CD "
			xSql = xSql & "   AND E_ｼﾌﾄ申請F.年月日 = '" & xTaishoDate & "'"
			'JOIN(E_ｼﾌﾄ申請ｺﾒﾝﾄF)
			xSql = xSql & "  LEFT JOIN (SELECT 企業CD, 社員CD "
			xSql = xSql & "               FROM E_ｼﾌﾄ申請ｺﾒﾝﾄF "
			xSql = xSql & "              WHERE 指定範囲開始日 <= '" & xTaishoDate & "'"
			xSql = xSql & "                AND 指定範囲終了日 >= '" & xTaishoDate & "'"
			xSql = xSql & "              GROUP BY 企業CD, 社員CD "
			xSql = xSql & "            )E_ｼﾌﾄ申請ｺﾒﾝﾄF  "
			xSql = xSql & "    ON E_ｼﾌﾄ申請ｺﾒﾝﾄF.企業CD = M_社員.企業CD "
			xSql = xSql & "   AND E_ｼﾌﾄ申請ｺﾒﾝﾄF.社員CD = M_社員.社員CD "
	        'JOIN(M_ｼﾌﾄﾊﾟﾀｰﾝ)
	        xSql = xSql & "  LEFT JOIN M_ｼﾌﾄﾊﾟﾀｰﾝ "
	        xSql = xSql & "    ON M_ｼﾌﾄﾊﾟﾀｰﾝ.企業CD = M_社員.企業CD"
	        xSql = xSql & "   AND M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD = M_社員.出勤ｼﾌﾄﾊﾟﾀｰﾝCD" & xYobi
	        xSql = xSql & "   AND M_ｼﾌﾄﾊﾟﾀｰﾝ.表示制御区分 = 0 "
			'WHERE
			xSql = xSql & " WHERE M_社員.企業CD = " & aplngSelKigyoCd
            'TODO内部用社員CDに変更
			xSql = xSql & "   AND M_社員.社員CD = " & aplngNaibuSyainCd
			Select Case cfMkArraySearchData(xSql, xCount, xSakiMasterData, False)
				Case SQL_NG
				'DBｴﾗｰ
					Call csOutputLogTxt(err.number, "afChangeWorkUpdate(update.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
					Call asMakeHtml_Error(99)
					Exit Function
				Case SQL_DATA_NONE
				'ﾃﾞｰﾀ無し
					Call asMakeHtml_Error(99)
					Exit Function
			End Select

			'●●社員追加順を取得●●
			xSql = ""
			xSql = xSql & " SELECT MAX(社員追加順) + 1 AS 社員追加順 "
			xSql = xSql & "   FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F "
			xSql = xSql & "  WHERE WE_ｼﾌﾄﾃﾞｰﾀ更新F.SESSIONID = '" & apstrSessionID & "'"
			xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.作成日時 = '" & apstrCreateDate & "'"
        	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.サーバー名 = '" & cfGetServerName() & "'"
			Select Case cfGetSearchData(xSql, xTemp, False)
				Case SQL_NG
				'DBｴﾗｰ
					Call csOutputLogTxt(err.number, "afChangeWorkUpdate(update.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
					Call asMakeHtml_Error(99)
					Exit Function
				Case SQL_DATA_NONE
				'ﾃﾞｰﾀ無し
					Call asMakeHtml_Error(99)
					Exit Function
			End Select
			'社員追加順を設定
			xSakiMasterData(CON_ADD_FLG,0) = xTemp


			'●●ｼﾌﾄﾃﾞｰﾀ(自店舗・自部署ﾃﾞｰﾀ)取得●●
			xSql = ""
			xSql = xSql & " SELECT E_人員配置F.年月日 "
			xSql = xSql & "      , E_人員配置F.店舗CD "
			xSql = xSql & "      , E_人員配置F.部署CD "
			xSql = xSql & "      , E_人員配置F.勤務区分 "
			xSql = xSql & "      , E_人員配置F.出勤時間 "
			xSql = xSql & "      , E_人員配置F.退勤時間 "
			xSql = xSql & "      , E_人員配置F.労働時間 "
			xSql = xSql & "      , 0 AS 人件費 "
	        xSql = xSql & "      , CASE WHEN E_勤怠F.店舗CD = '" & aplngSelTenpoCd & "' "
            If aplngSelBusyoCd <> "NOSELECT" Then
    	        xSql = xSql & "       AND E_勤怠F.部署CD = '" & aplngSelBusyoCd & "' "
            End If
	        xSql = xSql & "         THEN CASE WHEN M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD IS NULL THEN 0 ELSE ISNULL(E_勤怠F.ｼﾌﾄﾊﾟﾀｰﾝCD, 0) END "
	        xSql = xSql & "         ELSE CASE WHEN ｼﾌﾄﾊﾟﾀｰﾝ_応援.ﾊﾟﾀｰﾝCD IS NULL THEN 0 ELSE ISNULL(E_応援F.ｼﾌﾄﾊﾟﾀｰﾝCD, 0) END END AS ｼﾌﾄﾊﾟﾀｰﾝCD "
			xSql = xSql & "      , 0 AS 複写ﾌﾗｸﾞ "
			xSql = xSql & "   FROM E_人員配置F "
	        xSql = xSql & "   LEFT JOIN E_勤怠F "
	        xSql = xSql & "     ON E_勤怠F.企業CD = E_人員配置F.企業CD"
	        xSql = xSql & "    AND E_勤怠F.社員CD = E_人員配置F.社員CD"
	        xSql = xSql & "    AND E_勤怠F.年月日 = E_人員配置F.年月日"
	        xSql = xSql & "   LEFT JOIN M_ｼﾌﾄﾊﾟﾀｰﾝ"
	        xSql = xSql & "     ON M_ｼﾌﾄﾊﾟﾀｰﾝ.企業CD =E_勤怠F.企業CD"
	        xSql = xSql & "    AND M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD = E_勤怠F.ｼﾌﾄﾊﾟﾀｰﾝCD"
	        xSql = xSql & "    AND M_ｼﾌﾄﾊﾟﾀｰﾝ.表示制御区分 = 0"
	        xSql = xSql & "   LEFT JOIN (SELECT E_応援F.企業CD, E_応援F.社員CD, E_応援F.年月日, E_応援F.店舗CD, E_応援F.部署CD, E_応援F.ｼﾌﾄﾊﾟﾀｰﾝCD "
	        xSql = xSql & "               FROM E_応援F "
	        xSql = xSql & "               LEFT JOIN M_社員 "
	        xSql = xSql & "                 ON E_応援F.企業CD = M_社員.企業CD "
	        xSql = xSql & "                AND E_応援F.社員CD = M_社員.社員CD "
	        xSql = xSql & "              WHERE E_応援F.企業CD = " & aplngSelKigyoCd
            'TODO内部用社員CDに変更
	        xSql = xSql & "                AND E_応援F.社員CD = " & aplngNaibuSyainCd
	        xSql = xSql & "                AND E_応援F.年月日 = '" & xTaishoDate & "'"
	        xSql = xSql & "                AND E_応援F.店舗CD = " & aplngSelTenpoCd
            If aplngSelBusyoCd <> "NOSELECT" Then
	            xSql = xSql & "                AND E_応援F.部署CD = " & aplngSelBusyoCd
            Else
                xSql = xSql & "                AND E_応援F.部署CD = CASE WHEN M_社員.新店舗開始日 <= '" & xTaishoDate & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END"
            End If
	        xSql = xSql & "              GROUP BY E_応援F.企業CD, E_応援F.社員CD, E_応援F.年月日, E_応援F.店舗CD, E_応援F.部署CD, E_応援F.ｼﾌﾄﾊﾟﾀｰﾝCD "
	        xSql = xSql & "             ) E_応援F "
	        xSql = xSql & "    ON E_応援F.企業CD = E_人員配置F.企業CD"
	        xSql = xSql & "   AND E_応援F.社員CD = E_人員配置F.社員CD"
	        xSql = xSql & "   AND E_応援F.年月日 = E_人員配置F.年月日"
	        xSql = xSql & "  LEFT JOIN M_ｼﾌﾄﾊﾟﾀｰﾝ AS ｼﾌﾄﾊﾟﾀｰﾝ_応援"
	        xSql = xSql & "    ON ｼﾌﾄﾊﾟﾀｰﾝ_応援.企業CD =E_応援F.企業CD"
	        xSql = xSql & "   AND ｼﾌﾄﾊﾟﾀｰﾝ_応援.ﾊﾟﾀｰﾝCD = E_応援F.ｼﾌﾄﾊﾟﾀｰﾝCD"
	        xSql = xSql & "   AND ｼﾌﾄﾊﾟﾀｰﾝ_応援.表示制御区分 = 0"
			xSql = xSql & "  WHERE E_人員配置F.企業CD = " & aplngSelKigyoCd
            'TODO内部用社員CDに変更
			xSql = xSql & "    AND E_人員配置F.社員CD = " & aplngNaibuSyainCd
			xSql = xSql & "    AND E_人員配置F.年月日 = '" & xTaishoDate & "'"
			xSql = xSql & "    AND CASE WHEN E_人員配置F.店舗CD = " & aplngSelTenpoCd
			If aplngSelBusyoCd <> "NOSELECT" Then
			xSql = xSql & "                  AND E_人員配置F.部署CD = " & aplngSelBusyoCd
			Else
			xSql = xSql & "                  AND E_人員配置F.部署CD = " & xSakiMasterData(CON_M_BUSHO_CD,0)
			End If
			xSql = xSql & "            THEN 0 ELSE 1 END = 0 "
			xSql = xSql & "  ORDER BY E_人員配置F.出勤時間 "
			Select Case cfMkArraySearchData(xSql, xCount, xSakiShiftData, False)
				Case SQL_NG
				'DBｴﾗｰ
					Call csOutputLogTxt(err.number, "afChangeWorkUpdate(update.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
					Call asMakeHtml_Error(99)
					Exit Function
				Case SQL_DATA_NONE
				'ﾃﾞｰﾀ無し
			End Select


		Case SQL_SUCCESS
		'ﾃﾞｰﾀ有り⇒ﾜｰｸからﾃﾞｰﾀ取得
			'●●ﾏｽﾀﾃﾞｰﾀ取得●●
            'TODO内部用社員CDに変更
			If Not afGetMasterData_FromWorkTable(apstrSessionID, apstrCreateDate, aplngSelKigyoCd _
			                                     , aplngNaibuSyainCd, xTaishoDate _
			                                     , aplngSelTenpoCd, aplngSelBusyoCd, false, xSakiMasterData) Then Exit Function

			'●●ｼﾌﾄﾃﾞｰﾀ(自店舗・自部署ﾃﾞｰﾀ)取得●●
            'TODO内部用社員CDに変更
			If Not afGetShiftData_FromWorkTable(apstrSessionID, apstrCreateDate, aplngSelKigyoCd _
			                                    , aplngNaibuSyainCd, xTaishoDate _
			                                    , aplngSelTenpoCd, aplngSelBusyoCd, false, xSakiShiftData) Then Exit Function

	End Select


'★★②入替元ﾃﾞｰﾀの取得★★
	'●●ﾏｽﾀﾃﾞｰﾀ取得●●
	If Not afGetMasterData_FromWorkTable(apstrSessionID, apstrCreateDate, aplngSelKigyoCd, aplngChangeMotoCode _
	                                     , xTaishoDate, aplngSelTenpoCd, aplngSelBusyoCd, false, xMotoMasterData) Then Exit Function

	'●●ｼﾌﾄﾃﾞｰﾀ(自店舗・自部署ﾃﾞｰﾀ)取得●●
	If Not afGetShiftData_FromWorkTable(apstrSessionID, apstrCreateDate, aplngSelKigyoCd, aplngChangeMotoCode _
	                                    , xTaishoDate, aplngSelTenpoCd, aplngSelBusyoCd, false, xMotoShiftData) Then Exit Function


'★★③入替先・入替元ﾃﾞｰﾀの削除★★

	'◆◆入替先ﾃﾞｰﾀを削除◆◆
    'TODO内部用社員CDに変更
	If Not afDeleteChangeData(apstrSessionId, apstrCreateDate, aplngSelKigyoCd, aplngNaibuSyainCd _
	                          , xTaishoDate, aplngSelTenpoCd, aplngSelBusyoCd, false) Then Exit Function

	'◆◆入替元ﾃﾞｰﾀを削除◆◆
	If Not afDeleteChangeData(apstrSessionId, apstrCreateDate, aplngSelKigyoCd, aplngChangeMotoCode _
	                          , xTaishoDate, aplngSelTenpoCd, aplngSelBusyoCd, false) Then Exit Function


'★★④入替先・入替元ﾃﾞｰﾀの登録★★

	'INSERT用の項目SQL
	xInsertSql = " INSERT INTO WE_ｼﾌﾄﾃﾞｰﾀ更新F ( "
	xInsertSql = xInsertSql & "   SESSIONID "
	xInsertSql = xInsertSql & " , 作成日時 "
	xInsertSql = xInsertSql & " , サーバー名 "
	xInsertSql = xInsertSql & " , 企業CD "
	xInsertSql = xInsertSql & " , 社員CD "
	xInsertSql = xInsertSql & " , 年月日 "
	xInsertSql = xInsertSql & " , 店舗CD "
	xInsertSql = xInsertSql & " , 部署CD "
	xInsertSql = xInsertSql & " , 勤務区分 "
	xInsertSql = xInsertSql & " , 出勤時間 "
	xInsertSql = xInsertSql & " , 退勤時間 "
	xInsertSql = xInsertSql & " , 労働時間 "
	xInsertSql = xInsertSql & " , 人件費 "
	xInsertSql = xInsertSql & " , 所属店舗CD "
	xInsertSql = xInsertSql & " , 所属店舗名称 "
	xInsertSql = xInsertSql & " , 所属部署CD "
	xInsertSql = xInsertSql & " , 所属部署名称 "
	xInsertSql = xInsertSql & " , 社員区分 "
	xInsertSql = xInsertSql & " , 氏名 "
	xInsertSql = xInsertSql & " , 生年月日ﾌﾗｸﾞ "
	xInsertSql = xInsertSql & " , ﾗﾝｸ "
	xInsertSql = xInsertSql & " , 評価 "
	xInsertSql = xInsertSql & " , 管理区分名称1 "
	xInsertSql = xInsertSql & " , 管理区分名称2 "
	xInsertSql = xInsertSql & " , 管理区分名称3 "
	xInsertSql = xInsertSql & " , ｺﾒﾝﾄ "
	xInsertSql = xInsertSql & " , ｺﾒﾝﾄﾌﾗｸﾞ "
	xInsertSql = xInsertSql & " , ｼﾌﾄ順 "
	xInsertSql = xInsertSql & " , 時間指定ﾌﾗｸﾞ "
	xInsertSql = xInsertSql & " , 労働時間ﾌﾗｸﾞ "
	xInsertSql = xInsertSql & " , 休憩時間ﾌﾗｸﾞ "
	xInsertSql = xInsertSql & " , 社員追加順 "
	xInsertSql = xInsertSql & " , 表示順 "
	xInsertSql = xInsertSql & " , 対象ﾌﾗｸﾞ "
	xInsertSql = xInsertSql & " , ｼﾌﾄﾊﾟﾀｰﾝ略称 "
	xInsertSql = xInsertSql & " , ｼﾌﾄﾊﾟﾀｰﾝCD "
	xInsertSql = xInsertSql & " )VALUES( "

	'◆◆入替先用のﾃﾞｰﾀを登録◆◆
	xShiftCount = 0
	For xIdx = 0 To cfArrayCount(xMotoShiftData,2) - 1
		xShiftCount = xShiftCount + 1
		xSql = ""
		xSql = xSql & xInsertSql
		xSql = xSql & "   '" & apstrSessionID & "'"		'SESSIONID
		xSql = xSql & " , '" & apstrCreateDate & "'"	'作成日時
		xSql = xSql & " , '" & cfGetServerName() & "'"	'サーバー名
		xSql = xSql & " , "  & aplngSelKigyoCd			'企業CD
        'TODO内部用社員CDに変更
		xSql = xSql & " , "  & aplngNaibuSyainCd		'社員CD
		xSql = xSql & " , '" & xTaishoDate & "'"		'年月日
		xSql = xSql & " , "  & xSakiMasterData(CON_TENPO_CD,0)	'店舗CD
		xSql = xSql & " , "  & xSakiMasterData(CON_BUSHO_CD,0)	'部署CD
		xSql = xSql & " , "  & xMotoShiftData(CON_SHIFT_KINMU,xIdx)			'勤務区分
		xSql = xSql & " , '" & xMotoShiftData(CON_SHIFT_START,xIdx) & "'"	'出勤時間
		xSql = xSql & " , '" & xMotoShiftData(CON_SHIFT_END,xIdx) & "'"		'退勤時間
		xSql = xSql & " , "  & xMotoShiftData(CON_SHIFT_TIME,xIdx)			'労働時間
		xSql = xSql & " , "  & xMotoShiftData(CON_SHIFT_MONEY,xIdx)			'人件費
		xSql = xSql & " , "  & xSakiMasterData(CON_M_TENPO_CD,0)			'所属店舗CD
		xSql = xSql & " , '" & xSakiMasterData(CON_M_TENPO_NM,0) & "'"		'所属店舗名称
		xSql = xSql & " , "  & xSakiMasterData(CON_M_BUSHO_CD,0)			'所属部署CD
		xSql = xSql & " , '" & xSakiMasterData(CON_M_BUSHO_NM,0) & "'"		'所属部署名称
		xSql = xSql & " , "  & xSakiMasterData(CON_SHAIN_KBN,0)				'社員区分
		xSql = xSql & " , '" & xSakiMasterData(CON_SHAIN_NM,0) & "'"		'氏名
		xSql = xSql & " , "  & xSakiMasterData(CON_BIRTHDAY,0)				'生年月日ﾌﾗｸﾞ
		xSql = xSql & " , "  & xSakiMasterData(CON_RANK,0)					'ﾗﾝｸ
		xSql = xSql & " , '" & xSakiMasterData(CON_HYOUKA,0) & "'"			'評価
		xSql = xSql & " , '" & xSakiMasterData(CON_KANRI_1,0) & "'"			'管理区分名称1
		xSql = xSql & " , '" & xSakiMasterData(CON_KANRI_2,0) & "'"			'管理区分名称2
		xSql = xSql & " , '" & xSakiMasterData(CON_KANRI_3,0) & "'"			'管理区分名称3
		xSql = xSql & " , '" & xSakiMasterData(CON_COMMENT,0) & "'"			'ｺﾒﾝﾄ
		xSql = xSql & " , "  & xSakiMasterData(CON_COMMENT_FLG,0)			'ｺﾒﾝﾄﾌﾗｸﾞ
		xSql = xSql & " , "  & xShiftCount	'ｼﾌﾄ順
		xSql = xSql & " , 0 "	'時間指定ﾌﾗｸﾞ
		xSql = xSql & " , 0 "	'労働時間ﾌﾗｸﾞ
		xSql = xSql & " , 0 "	'休憩時間ﾌﾗｸﾞ
		xSql = xSql & " , "  & xSakiMasterData(CON_ADD_FLG,0)	'社員追加順
		xSql = xSql & " , 0 "	'表示順
		xSql = xSql & " , 1 "	'対象ﾌﾗｸﾞ
		xSql = xSql & " , '"  & xSakiMasterData(CON_PATTERN_NM,0) & "'"		'ｼﾌﾄﾊﾟﾀｰﾝ略称
		xSql = xSql & " , "  & xMotoShiftData(CON_SHIFT_PATTERN_CD,xIdx)	'ｼﾌﾄﾊﾟﾀｰﾝCD
		xSql = xSql & " ) "
		'SQL実行
		objConn.EXECUTE xSql,xCount
		If err <> 0 Then
			'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afChangeWorkUpdate(update.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asMakeHtml_Error(99)
			Exit Function
		End If
	Next

	If xShiftCount = 0 Then
		'登録するシフトが一件も無い場合
		'◆◆ﾜｰｸにﾃﾞｰﾀが存在するか◆◆
		Select Case afSearchWEShiftDataExist(apstrSessionID, apstrCreateDate, aplngSelKigyoCd, aplngNaibuSyainCd, aplngChangeMotoDate, aplngSelTenpoCd, aplngSelBusyoCd, 2, true)
			Case SQL_NG
			'DBｴﾗｰ
				Call asMakeHtml_Error(99)
				Exit Function

			Case SQL_DATA_NONE
			'ワークに一件もデータが無い場合
				xSql = ""
				xSql = xSql & xInsertSql
				xSql = xSql & "   '" & apstrSessionID & "'"		'SESSIONID
				xSql = xSql & " , '" & apstrCreateDate & "'"	'作成日時
        		xSql = xSql & " , '" & cfGetServerName() & "'"	'サーバー名
				xSql = xSql & " , "  & aplngSelKigyoCd			'企業CD
                'TODO内部用社員CDに変更
				xSql = xSql & " , "  & aplngNaibuSyainCd		'社員CD
				xSql = xSql & " , '" & xTaishoDate & "'"		'年月日
				xSql = xSql & " , "  & xSakiMasterData(CON_TENPO_CD,0)	'店舗CD
				xSql = xSql & " , "  & xSakiMasterData(CON_BUSHO_CD,0)	'部署CD
				xSql = xSql & " , 2 "	    '勤務区分
				xSql = xSql & " , '' "		'出勤時間
				xSql = xSql & " , '' "		'退勤時間
				xSql = xSql & " , 0 "	    '労働時間
				xSql = xSql & " , 0 "	    '人件費
				xSql = xSql & " , "  & xSakiMasterData(CON_M_TENPO_CD,0)			'所属店舗CD
				xSql = xSql & " , '" & xSakiMasterData(CON_M_TENPO_NM,0) & "'"		'所属店舗名称
				xSql = xSql & " , "  & xSakiMasterData(CON_M_BUSHO_CD,0)			'所属部署CD
				xSql = xSql & " , '" & xSakiMasterData(CON_M_BUSHO_NM,0) & "'"		'所属部署名称
				xSql = xSql & " , "  & xSakiMasterData(CON_SHAIN_KBN,0)				'社員区分
				xSql = xSql & " , '" & xSakiMasterData(CON_SHAIN_NM,0) & "'"		'氏名
				xSql = xSql & " , "  & xSakiMasterData(CON_BIRTHDAY,0)				'生年月日ﾌﾗｸﾞ
				xSql = xSql & " , "  & xSakiMasterData(CON_RANK,0)					'ﾗﾝｸ
				xSql = xSql & " , '" & xSakiMasterData(CON_HYOUKA,0) & "'"			'評価
				xSql = xSql & " , '" & xSakiMasterData(CON_KANRI_1,0) & "'"			'管理区分名称1
				xSql = xSql & " , '" & xSakiMasterData(CON_KANRI_2,0) & "'"			'管理区分名称2
				xSql = xSql & " , '" & xSakiMasterData(CON_KANRI_3,0) & "'"			'管理区分名称3
				xSql = xSql & " , '" & xSakiMasterData(CON_COMMENT,0) & "'"			'ｺﾒﾝﾄ
				xSql = xSql & " , "  & xSakiMasterData(CON_COMMENT_FLG,0)			'ｺﾒﾝﾄﾌﾗｸﾞ
				xSql = xSql & " , 0 "	'ｼﾌﾄ順
				xSql = xSql & " , 0 "	'時間指定ﾌﾗｸﾞ
				xSql = xSql & " , 0 "	'労働時間ﾌﾗｸﾞ
				xSql = xSql & " , 0 "	'休憩時間ﾌﾗｸﾞ
				xSql = xSql & " , "  & xSakiMasterData(CON_ADD_FLG,0)	'社員追加順
				xSql = xSql & " , 1 "	'表示順
				xSql = xSql & " , 1 "	'対象ﾌﾗｸﾞ
		        xSql = xSql & " , '"  & xSakiMasterData(CON_PATTERN_NM,0) & "'"		'ｼﾌﾄﾊﾟﾀｰﾝ略称
		        xSql = xSql & " , 0"    'ｼﾌﾄﾊﾟﾀｰﾝCD
				xSql = xSql & " ) "
				'SQL実行
				objConn.EXECUTE xSql,xCount
				If err <> 0 Then
					'ｴﾗｰ
					Call csOutputLogTxt(err.number, "afChangeWorkUpdate(update.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
					Call asMakeHtml_Error(99)
					Exit Function
				End If
		End Select
	End If


	'◆◆入替元用のﾃﾞｰﾀを登録◆◆
	xShiftCount = 0
	For xIdx = 0 To cfArrayCount(xSakiShiftData,2) - 1
		xShiftCount = xShiftCount + 1
		xSql = ""
		xSql = xSql & xInsertSql
		xSql = xSql & "   '" & apstrSessionID & "'"		'SESSIONID
		xSql = xSql & " , '" & apstrCreateDate & "'"	'作成日時
		xSql = xSql & " , '" & cfGetServerName() & "'"	'サーバー名
		xSql = xSql & " , "  & aplngSelKigyoCd			'企業CD
		xSql = xSql & " , "  & aplngChangeMotoCode		'社員CD
		xSql = xSql & " , '" & xTaishoDate & "'"		'年月日
		xSql = xSql & " , "  & xMotoMasterData(CON_TENPO_CD,0)	'店舗CD
		xSql = xSql & " , "  & xMotoMasterData(CON_BUSHO_CD,0)	'部署CD
		xSql = xSql & " , "  & xSakiShiftData(CON_SHIFT_KINMU,xIdx)			'勤務区分
		xSql = xSql & " , '" & xSakiShiftData(CON_SHIFT_START,xIdx) & "'"	'出勤時間
		xSql = xSql & " , '" & xSakiShiftData(CON_SHIFT_END,xIdx) & "'"		'退勤時間
		xSql = xSql & " , "  & xSakiShiftData(CON_SHIFT_TIME,xIdx)			'労働時間
		xSql = xSql & " , "  & xSakiShiftData(CON_SHIFT_MONEY,xIdx)			'人件費
		xSql = xSql & " , "  & xMotoMasterData(CON_M_TENPO_CD,0)			'所属店舗CD
		xSql = xSql & " , '" & xMotoMasterData(CON_M_TENPO_NM,0) & "'"		'所属店舗名称
		xSql = xSql & " , "  & xMotoMasterData(CON_M_BUSHO_CD,0)			'所属部署CD
		xSql = xSql & " , '" & xMotoMasterData(CON_M_BUSHO_NM,0) & "'"		'所属部署名称
		xSql = xSql & " , "  & xMotoMasterData(CON_SHAIN_KBN,0)				'社員区分
		xSql = xSql & " , '" & xMotoMasterData(CON_SHAIN_NM,0) & "'"		'氏名
		xSql = xSql & " , "  & xMotoMasterData(CON_BIRTHDAY,0)				'生年月日ﾌﾗｸﾞ
		xSql = xSql & " , "  & xMotoMasterData(CON_RANK,0)					'ﾗﾝｸ
		xSql = xSql & " , '" & xMotoMasterData(CON_HYOUKA,0) & "'"			'評価
		xSql = xSql & " , '" & xMotoMasterData(CON_KANRI_1,0) & "'"			'管理区分名称1
		xSql = xSql & " , '" & xMotoMasterData(CON_KANRI_2,0) & "'"			'管理区分名称2
		xSql = xSql & " , '" & xMotoMasterData(CON_KANRI_3,0) & "'"			'管理区分名称3
		xSql = xSql & " , '" & xMotoMasterData(CON_COMMENT,0) & "'"			'ｺﾒﾝﾄ
		xSql = xSql & " , "  & xMotoMasterData(CON_COMMENT_FLG,0)			'ｺﾒﾝﾄﾌﾗｸﾞ
		xSql = xSql & " , "  & xShiftCount	'ｼﾌﾄ順
		xSql = xSql & " , 0 "	'時間指定ﾌﾗｸﾞ
		xSql = xSql & " , 0 "	'労働時間ﾌﾗｸﾞ
		xSql = xSql & " , 0 "	'休憩時間ﾌﾗｸﾞ
		xSql = xSql & " , "  & xMotoMasterData(CON_ADD_FLG,0)	'社員追加順
		xSql = xSql & " , 0 "	'表示順
		xSql = xSql & " , 1 "	'対象ﾌﾗｸﾞ
		xSql = xSql & " , '"  & xMotoMasterData(CON_PATTERN_NM,0) & "'"		'ｼﾌﾄﾊﾟﾀｰﾝ略称
		xSql = xSql & " , "  & xSakiShiftData(CON_SHIFT_PATTERN_CD,xIdx)	'ｼﾌﾄﾊﾟﾀｰﾝCD
		xSql = xSql & " ) "
		'SQL実行
		objConn.EXECUTE xSql,xCount
		If err <> 0 Then
			'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afChangeWorkUpdate(update.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asMakeHtml_Error(99)
			Exit Function
		End If
	Next

	If xShiftCount = 0 Then
		'登録するシフトが一件も無い場合
		'◆◆ﾜｰｸにﾃﾞｰﾀが存在するか◆◆
		Select Case afSearchWEShiftDataExist(apstrSessionID, apstrCreateDate, aplngSelKigyoCd, aplngChangeMotoCode, aplngChangeMotoDate, aplngSelTenpoCd, aplngSelBusyoCd, 2, true)
			Case SQL_NG
			'DBｴﾗｰ
				Call asMakeHtml_Error(99)
				Exit Function

			Case SQL_DATA_NONE
			'ワークに一件もデータが無い場合
				xSql = ""
				xSql = xSql & xInsertSql
				xSql = xSql & "   '" & apstrSessionID & "'"		'SESSIONID
				xSql = xSql & " , '" & apstrCreateDate & "'"	'作成日時
        		xSql = xSql & " , '" & cfGetServerName() & "'"	'サーバー名
				xSql = xSql & " , "  & aplngSelKigyoCd			'企業CD
				xSql = xSql & " , "  & aplngChangeMotoCode		'社員CD
				xSql = xSql & " , '" & xTaishoDate & "'"		'年月日
				xSql = xSql & " , "  & xMotoMasterData(CON_TENPO_CD,0)	'店舗CD
				xSql = xSql & " , "  & xMotoMasterData(CON_BUSHO_CD,0)	'部署CD
				xSql = xSql & " , NULL "	'勤務区分
				xSql = xSql & " , '' "		'出勤時間
				xSql = xSql & " , '' "		'退勤時間
				xSql = xSql & " , NULL "	'労働時間
				xSql = xSql & " , NULL "	'人件費
				xSql = xSql & " , "  & xMotoMasterData(CON_M_TENPO_CD,0)			'所属店舗CD
				xSql = xSql & " , '" & xMotoMasterData(CON_M_TENPO_NM,0) & "'"		'所属店舗名称
				xSql = xSql & " , "  & xMotoMasterData(CON_M_BUSHO_CD,0)			'所属部署CD
				xSql = xSql & " , '" & xMotoMasterData(CON_M_BUSHO_NM,0) & "'"		'所属部署名称
				xSql = xSql & " , "  & xMotoMasterData(CON_SHAIN_KBN,0)				'社員区分
				xSql = xSql & " , '" & xMotoMasterData(CON_SHAIN_NM,0) & "'"		'氏名
				xSql = xSql & " , "  & xMotoMasterData(CON_BIRTHDAY,0)				'生年月日ﾌﾗｸﾞ
				xSql = xSql & " , "  & xMotoMasterData(CON_RANK,0)					'ﾗﾝｸ
				xSql = xSql & " , '" & xMotoMasterData(CON_HYOUKA,0) & "'"			'評価
				xSql = xSql & " , '" & xMotoMasterData(CON_KANRI_1,0) & "'"			'管理区分名称1
				xSql = xSql & " , '" & xMotoMasterData(CON_KANRI_2,0) & "'"			'管理区分名称2
				xSql = xSql & " , '" & xMotoMasterData(CON_KANRI_3,0) & "'"			'管理区分名称3
				xSql = xSql & " , '" & xMotoMasterData(CON_COMMENT,0) & "'"			'ｺﾒﾝﾄ
				xSql = xSql & " , "  & xMotoMasterData(CON_COMMENT_FLG,0)			'ｺﾒﾝﾄﾌﾗｸﾞ
				xSql = xSql & " , 0 "	'ｼﾌﾄ順
				xSql = xSql & " , 0 "	'時間指定ﾌﾗｸﾞ
				xSql = xSql & " , 0 "	'労働時間ﾌﾗｸﾞ
				xSql = xSql & " , 0 "	'休憩時間ﾌﾗｸﾞ
				xSql = xSql & " , "  & xMotoMasterData(CON_ADD_FLG,0)	'社員追加順
				xSql = xSql & " , 1 "	'表示順
				xSql = xSql & " , 1 "	'対象ﾌﾗｸﾞ
		        xSql = xSql & " , '" & xMotoMasterData(CON_PATTERN_NM,0) & "'"		'ｼﾌﾄﾊﾟﾀｰﾝ略称
		        xSql = xSql & " , 0"    'ｼﾌﾄﾊﾟﾀｰﾝCD
				xSql = xSql & " ) "
				'SQL実行
				objConn.EXECUTE xSql,xCount
				If err <> 0 Then
					'ｴﾗｰ
					Call csOutputLogTxt(err.number, "afChangeWorkUpdate(update.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
					Call asMakeHtml_Error(99)
					Exit Function
				End If
		End Select
	End If


	afChangeWorkUpdate = True

End Function
%>

<%
Function afSearchWEShiftDataExist(vSessionId, vCreateDate, vKigyoCd, vShainCd, vDate, vTenpoCd, vBushoCd, vFlg, vCopyFlg)
'************************************************************************
'*  関数名　　: Function afSearchWEShiftDataExist()
'*  機能概要　: シフトデータ(WE_ｼﾌﾄﾃﾞｰﾀ更新F 自店舗自部署)存在チェック
'*  引数　　　: vSessionId  : SESSIONID
'*  　　　　　: vCreateDate : 作成日時
'*  　　　　　: vKigyoCd    : 企業CD
'*  　　　　　: vShainCd    : 社員CD
'*  　　　　　: vDate       : 年月日
'*  　　　　　: vTenpoCd    : 店舗CD
'*  　　　　　: vBushoCd    : 部署CD
'*  　　　　　: vFlg        : 0:引数の店舗CD・部署CDのﾃﾞｰﾀﾁｪｯｸ / 1:引数の店舗CD・部署CD以外のﾃﾞｰﾀﾁｪｯｸ
'*  　　　　　:               2:店舗CD・部署CD・勤務区分を見ないでﾃﾞｰﾀﾁｪｯｸ
'*  　　　　　: vCopyFlg    : true:WE_ｼﾌﾄﾃﾞｰﾀ更新F　false:WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写
'*  戻り値　　: SQL_NG : DBｴﾗｰ / SQL_DATA_NONE : ﾃﾞｰﾀ無し / SQL_SUCCESS : ﾃﾞｰﾀ有り
'*  備考　　　: ※公休以外を取得
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'*  　　　　  : Rev 14.09.22 勤怠シフト改修三次 by 内田
'************************************************************************
Dim xSql
Dim xCount
Dim xData()
Dim xResult

	xSql = ""
	xSql = xSql & " SELECT TOP(1)* "
	xSql = xSql & "   FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F "
	xSql = xSql & "  WHERE WE_ｼﾌﾄﾃﾞｰﾀ更新F.SESSIONID = '" & vSessionId & "'"
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.作成日時 = '" & vCreateDate & "'"
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.サーバー名 = '" & cfGetServerName() & "'"
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = " & vKigyoCd
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員CD = " & vShainCd
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日 = '" & vDate & "'"
	If CStr(vFlg) <> "2" Then
		xSql = xSql & "    AND CASE WHEN WE_ｼﾌﾄﾃﾞｰﾀ更新F.店舗CD = " & vTenpoCd
		If CStr(vBushoCd) <> "NOSELECT" Then
		xSql = xSql & "                  AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.部署CD = " & vBushoCd
		Else
		xSql = xSql & "                  AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.部署CD = WE_ｼﾌﾄﾃﾞｰﾀ更新F.所属部署CD "
		End If
		If CStr(vFlg) = "0" Then
		'自店舗・自部署ﾃﾞｰﾀ
		xSql = xSql & "            THEN 0 ELSE 1 END = 0 "
		Else
		'応援ﾃﾞｰﾀ
		xSql = xSql & "            THEN 0 ELSE 1 END = 1 "
		End If
		xSql = xSql & "    AND ISNULL(WE_ｼﾌﾄﾃﾞｰﾀ更新F.勤務区分,2) <> 2 "
	End If
	
	if vCopyFlg = false then
	    xSql = Replace(xSql, "WE_ｼﾌﾄﾃﾞｰﾀ更新F","WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写")
	End If
	
	xResult = cfMkArraySearchData(xSql, xCount, xData, False)
	Select Case xResult
		Case SQL_NG
		'DBｴﾗｰ
			Call csOutputLogTxt(err.number, "afSearchWEShiftDataExist(update.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
	End Select

	afSearchWEShiftDataExist = xResult

End Function
%>

<%
Function afGetMasterData_FromWorkTable(vSessionId, vCreateDate, vKigyoCd, vShainCd, vDate, vTenpoCd, vBushoCd, vCopyKbn, ByRef rData())
'************************************************************************
'*  関数名　　: Function afGetMasterData_FromWorkTable()
'*  機能概要　: ワークデータからマスタデータを取得処理
'*  引数　　　: vSessionId  : SESSIONID
'*  　　　　　: vCreateDate : 作成日時
'*  　　　　　: vKigyoCd    : 企業CD
'*  　　　　　: vShainCd    : 社員CD
'*  　　　　　: vDate       : 年月日
'*  　　　　　: vTenpoCd    : 店舗CD
'*  　　　　　: vBushoCd    : 部署CD
'*  　　　　　: vCopyKbn    : true→WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写が対象 false→WE_ｼﾌﾄﾃﾞｰﾀ更新Fが対象
'*  　　　　　: rData()     : 取得ﾃﾞｰﾀ
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'*  　　　　  : Rev 14.9.22 勤怠シフト改修三次 by 内田
'************************************************************************
Dim xSql
Dim xCount

	afGetMasterData_FromWorkTable = False

	xSql = "   SELECT DISTINCT 社員CD "
	xSql = xSql & " , " & vTenpoCd & " AS 店舗CD "
	If vBushoCd <> "NOSELECT" Then
		xSql = xSql & " , " & vBushoCd & " AS 部署CD "
	Else
		xSql = xSql & " , 所属部署CD AS 部署CD "
	End If
	xSql = xSql & " , 所属店舗CD "
	xSql = xSql & " , 所属店舗名称 "
	xSql = xSql & " , 所属部署CD "
	xSql = xSql & " , 所属部署名称 "
	xSql = xSql & " , 社員区分 "
	xSql = xSql & " , 氏名 "
	xSql = xSql & " , 生年月日ﾌﾗｸﾞ "
	xSql = xSql & " , ﾗﾝｸ "
	xSql = xSql & " , 評価 "
	xSql = xSql & " , 管理区分名称1 "
	xSql = xSql & " , 管理区分名称2 "
	xSql = xSql & " , 管理区分名称3 "
	xSql = xSql & " , ｺﾒﾝﾄ "
	xSql = xSql & " , ｺﾒﾝﾄﾌﾗｸﾞ "
	xSql = xSql & " , 社員追加順 "
	xSql = xSql & " , ｼﾌﾄﾊﾟﾀｰﾝ略称 "
	xSql = xSql & "  FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F "
	'WHERE
	xSql = xSql & " WHERE SESSIONID = '" & vSessionId & "'"
	xSql = xSql & "   AND 作成日時 = '" & vCreateDate & "'"
	xSql = xSql & "   AND サーバー名 = '" & cfGetServerName() & "'"
	xSql = xSql & "   AND 企業CD = " & vKigyoCd
	xSql = xSql & "   AND 年月日 = '" & vDate & "'"
	xSql = xSql & "   AND 社員CD = " & vShainCd
    If vCopyKbn then
        '複写元データの場合はWE_ｼﾌﾄﾃﾞｰﾀ更新F_複写が対象
        xSql = Replace(xSql, "WE_ｼﾌﾄﾃﾞｰﾀ更新F","WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写")
    End If

	Select Case cfMkArraySearchData(xSql, xCount, rData, False)
		Case SQL_NG
		'DBｴﾗｰ
			Call csOutputLogTxt(err.number, "afGetMasterData_FromWorkTable(update.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asMakeHtml_Error(99)
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			Call asMakeHtml_Error(99)
			Exit Function
	End Select

	afGetMasterData_FromWorkTable = True

End Function
%>

<%
Function afGetShiftData_FromWorkTable(vSessionId, vCreateDate, vKigyoCd, vShainCd, vDate, vTenpoCd, vBushoCd, vCopyKbn, ByRef rData())
'************************************************************************
'*  関数名　　: Function afGetShiftData_FromWorkTable()
'*  機能概要　: ワークデータからシフトデータ(自店舗・自部署)を取得処理
'*  引数　　　: vSessionId  : SESSIONID
'*  　　　　　: vCreateDate : 作成日時
'*  　　　　　: vKigyoCd    : 企業CD
'*  　　　　　: vShainCd    : 社員CD
'*  　　　　　: vDate       : 年月日
'*  　　　　　: vTenpoCd    : 店舗CD
'*  　　　　　: vBushoCd    : 部署CD
'*  　　　　　: vCopyKbn    : true→WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写が対象 false→WE_ｼﾌﾄﾃﾞｰﾀ更新Fが対象
'*  　　　　　: rData()     : 取得ﾃﾞｰﾀ
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'*  　　　　  : Rev 14.9.22 勤怠シフト改修三次 by 内田
'************************************************************************
Dim xSql
Dim xCount

	afGetShiftData_FromWorkTable = False

	xSql = ""
	'  検索店舗(部署)のデータで公休以外
	xSql = xSql & " SELECT WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日 "
	xSql = xSql & "      , WE_ｼﾌﾄﾃﾞｰﾀ更新F.店舗CD "
	xSql = xSql & "      , WE_ｼﾌﾄﾃﾞｰﾀ更新F.部署CD "
	xSql = xSql & "      , ISNULL(WE_ｼﾌﾄﾃﾞｰﾀ更新F.勤務区分, 2) "
	xSql = xSql & "      , WE_ｼﾌﾄﾃﾞｰﾀ更新F.出勤時間 "
	xSql = xSql & "      , WE_ｼﾌﾄﾃﾞｰﾀ更新F.退勤時間 "
	xSql = xSql & "      , ISNULL(WE_ｼﾌﾄﾃﾞｰﾀ更新F.労働時間, 0) "
	xSql = xSql & "      , 0 AS 人件費 "
	xSql = xSql & "      , WE_ｼﾌﾄﾃﾞｰﾀ更新F.ｼﾌﾄﾊﾟﾀｰﾝCD "
	xSql = xSql & "      , WE_ｼﾌﾄﾃﾞｰﾀ更新F.複写ﾌﾗｸﾞ "
	xSql = xSql & "   FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F "
	xSql = xSql & "  WHERE WE_ｼﾌﾄﾃﾞｰﾀ更新F.SESSIONID = '" & vSessionId & "'"
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.作成日時 = '" & vCreateDate & "'"
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.サーバー名 = '" & cfGetServerName() & "'"
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = " & vKigyoCd
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員CD = " & vShainCd
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日 = '" & vDate & "'"
	xSql = xSql & "    AND CASE WHEN WE_ｼﾌﾄﾃﾞｰﾀ更新F.店舗CD = " & vTenpoCd
	If vBushoCd <> "NOSELECT" Then
	xSql = xSql & "                  AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.部署CD = " & vBushoCd
	Else
	xSql = xSql & "                  AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.部署CD = WE_ｼﾌﾄﾃﾞｰﾀ更新F.所属部署CD "
	End If
	xSql = xSql & "            THEN 0 ELSE 1 END = 0 "
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.勤務区分 <> 2 "
	'  検索店舗(部署)に関わらず、公休データ
	xSql = xSql & " UNION "
	xSql = xSql & " SELECT WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日 "
	xSql = xSql & "      , " & vTenpoCd & " AS 店舗CD "
	If vBushoCd <> "NOSELECT" Then
	xSql = xSql & "      , " & vBushoCd & " AS 部署CD "
	Else
	xSql = xSql & "      , WE_ｼﾌﾄﾃﾞｰﾀ更新F.所属部署CD AS 部署CD "
	End If
	xSql = xSql & "      , ISNULL(WE_ｼﾌﾄﾃﾞｰﾀ更新F.勤務区分, 2) "
	xSql = xSql & "      , WE_ｼﾌﾄﾃﾞｰﾀ更新F.出勤時間 "
	xSql = xSql & "      , WE_ｼﾌﾄﾃﾞｰﾀ更新F.退勤時間 "
	xSql = xSql & "      , ISNULL(WE_ｼﾌﾄﾃﾞｰﾀ更新F.労働時間, 0) "
	xSql = xSql & "      , 0 AS 人件費 "
	xSql = xSql & "      , WE_ｼﾌﾄﾃﾞｰﾀ更新F.ｼﾌﾄﾊﾟﾀｰﾝCD "
	xSql = xSql & "      , WE_ｼﾌﾄﾃﾞｰﾀ更新F.複写ﾌﾗｸﾞ "
	xSql = xSql & "   FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F "
	xSql = xSql & "  WHERE WE_ｼﾌﾄﾃﾞｰﾀ更新F.SESSIONID = '" & vSessionId & "'"
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.作成日時 = '" & vCreateDate & "'"
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.サーバー名 = '" & cfGetServerName() & "'"
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = " & vKigyoCd
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員CD = " & vShainCd
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日 = '" & vDate & "'"
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.勤務区分 = 2 "
	xSql = xSql & "  ORDER BY WE_ｼﾌﾄﾃﾞｰﾀ更新F.出勤時間 "
    If vCopyKbn then
        '複写元データの場合はWE_ｼﾌﾄﾃﾞｰﾀ更新F_複写が対象
        xSql = Replace(xSql, "WE_ｼﾌﾄﾃﾞｰﾀ更新F","WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写")
    End If

	Select Case cfMkArraySearchData(xSql, xCount, rData, False)
		Case SQL_NG
		'DBｴﾗｰ
			Call csOutputLogTxt(err.number, "afGetShiftData_FromWorkTable(update.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asMakeHtml_Error(99)
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			Call asMakeHtml_Error(99)
			Exit Function
	End Select

	afGetShiftData_FromWorkTable = True

End Function
%>

<%
Function afDeleteChangeData(vSessionId, vCreateDate, vKigyoCd, vShainCd, vDate, vTenpoCd, vBushoCd, vCopyKbn)
'************************************************************************
'*  関数名　　: Function afDeleteChangeData()
'*  機能概要　: ワークデータ(自店舗・自部署)の削除処理
'*  引数　　　: vSessionId  : SESSIONID
'*  　　　　　: vCreateDate : 作成日時
'*  　　　　　: vKigyoCd    : 企業CD
'*  　　　　　: vShainCd    : 社員CD
'*  　　　　　: vDate       : 年月日
'*  　　　　　: vTenpoCd    : 店舗CD
'*  　　　　　: vBushoCd    : 部署CD
'*  　　　　　: vCopyKbn    : true→WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写が対象 false→WE_ｼﾌﾄﾃﾞｰﾀ更新Fが対象
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'*  　　　　  : Rev 14.9.22 勤怠シフト改修三次 by 内田
'************************************************************************
Dim xSql
Dim xCount
Dim xExitFlg

On Error Resume Next

	afDeleteChangeData = False

'	'応援ﾃﾞｰﾀ存在ﾁｪｯｸ
'	Select Case afSearchWEShiftDataExist(apstrSessionId, apstrCreateDate, aplngSelKigyoCd, aplngChangeMotoCode, aplngChangeMotoDate, aplngSelTenpoCd, aplngSelBusyoCd, 1)
'		Case SQL_NG
'		'DBｴﾗｰ
'			Call asMakeHtml_Error(99)
'			Exit Function
'		Case SQL_SUCCESS
'		'ﾃﾞｰﾀ有り
'			xExitFlg = True
'		Case SQL_DATA_NONE
'		'ﾃﾞｰﾀ無し
'			xExitFlg = False
'			'空ﾃﾞｰﾀを作成する(←自店舗自部署ﾃﾞｰﾀを削除するとﾜｰｸになくなるから)
'			xSql = ""
'			xSql = xSql & " INSERT INTO WE_ｼﾌﾄﾃﾞｰﾀ更新F "
'			xSql = xSql & " SELECT TOP(1) "
'			xSql = xSql & "        SESSIONID "
'			xSql = xSql & "      , 作成日時 "
'			xSql = xSql & "      , 企業CD "
'			xSql = xSql & "      , 社員CD "
'			xSql = xSql & "      , 年月日 "
'			xSql = xSql & "      , 店舗CD "
'			xSql = xSql & "      , 部署CD "
'			xSql = xSql & "      , NULL AS 勤務区分 "
'			xSql = xSql & "      , '' AS 出勤時間 "
'			xSql = xSql & "      , '' AS 退勤時間 "
'			xSql = xSql & "      , 0 AS 労働時間 "
'			xSql = xSql & "      , 0 AS 人件費 "
'			xSql = xSql & "      , 所属店舗CD "
'			xSql = xSql & "      , 所属店舗名称 "
'			xSql = xSql & "      , 所属部署CD "
'			xSql = xSql & "      , 所属部署名称 "
'			xSql = xSql & "      , 社員区分 "
'			xSql = xSql & "      , 氏名 "
'			xSql = xSql & "      , 生年月日ﾌﾗｸﾞ "
'			xSql = xSql & "      , ﾗﾝｸ "
'			xSql = xSql & "      , 評価 "
'			xSql = xSql & "      , 管理区分名称1 "
'			xSql = xSql & "      , 管理区分名称2 "
'			xSql = xSql & "      , 管理区分名称3 "
'			xSql = xSql & "      , ｺﾒﾝﾄ "
'			xSql = xSql & "      , ｺﾒﾝﾄﾌﾗｸﾞ "
'			xSql = xSql & "      , 0 AS ｼﾌﾄ順 "
'			xSql = xSql & "      , 0 AS 時間指定ﾌﾗｸﾞ "
'			xSql = xSql & "      , 0 AS 労働時間ﾌﾗｸﾞ "
'			xSql = xSql & "      , 0 AS 休憩時間ﾌﾗｸﾞ "
'			xSql = xSql & "      , 社員追加順 "
'			xSql = xSql & "      , 表示順 "
'			xSql = xSql & "      , 対象ﾌﾗｸﾞ "
'			xSql = xSql & "   FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F "
'			xSql = xSql & "  WHERE WE_ｼﾌﾄﾃﾞｰﾀ更新F.SESSIONID = '" & apstrSessionId & "'"
'			xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.作成日時 = '" & apstrCreateDate & "'"
'			xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = " & aplngSelKigyoCd
'			xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員CD = " & aplngChangeMotoCode
'			xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日 = '" & aplngChangeMotoDate & "'"
'			xSql = xSql & "    AND CASE WHEN WE_ｼﾌﾄﾃﾞｰﾀ更新F.店舗CD = " & aplngSelTenpoCd
'			If aplngSelBusyoCd <> "NOSELECT" Then
'			xSql = xSql & "                  AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.部署CD = " & aplngSelBusyoCd
'			Else
'			xSql = xSql & "                  AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.部署CD = WE_ｼﾌﾄﾃﾞｰﾀ更新F.所属部署CD "
'			End If
'			xSql = xSql & "            THEN 0 ELSE 1 END = 0 "
'			'SQL実行
'			objConn.EXECUTE xSql,xCount
'			If err <> 0 Then
'				'ｴﾗｰ
'				Call csOutputLogTxt(err.number, "afDeleteChangeData(update.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
'				Call asMakeHtml_Error(99)
'				Exit Function
'			End If
'	End Select

	xSql = ""
	xSql = xSql & " DELETE FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F "
	xSql = xSql & "  WHERE WE_ｼﾌﾄﾃﾞｰﾀ更新F.SESSIONID = '" & vSessionId & "'"
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.作成日時 = '" & vCreateDate & "'"
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.サーバー名 = '" & cfGetServerName() & "'"
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = " & vKigyoCd
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員CD = " & vShainCd
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日 = '" & vDate & "'"
	'  検索店舗(検索部署)のデータ、または、公休データを削除
	xSql = xSql & "    AND ( CASE WHEN WE_ｼﾌﾄﾃﾞｰﾀ更新F.店舗CD = " & vTenpoCd
	If vBushoCd <> "NOSELECT" Then
	xSql = xSql & "                    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.部署CD = " & vBushoCd
	Else
	xSql = xSql & "                    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.部署CD = WE_ｼﾌﾄﾃﾞｰﾀ更新F.所属部署CD "
	End If
	xSql = xSql & "               THEN 0 ELSE 1 END = 0 "
	xSql = xSql & "          OR "
	xSql = xSql & "          WE_ｼﾌﾄﾃﾞｰﾀ更新F.勤務区分 = 2 "
	xSql = xSql & "        ) "
'	If xExitFlg = False Then
'	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.勤務区分 IS NOT NULL "
'	End If
    If vCopyKbn then
        '複写元データの場合はWE_ｼﾌﾄﾃﾞｰﾀ更新F_複写が対象
        xSql = Replace(xSql, "WE_ｼﾌﾄﾃﾞｰﾀ更新F","WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写")
    End If

	'SQL実行
	objConn.EXECUTE xSql,xCount
	If err <> 0 Then
		'ｴﾗｰ
		Call csOutputLogTxt(err.number, "afDeleteChangeData(update.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		Call asMakeHtml_Error(99)
		Exit Function
	End If

	afDeleteChangeData = True

End Function
%>

<%
Function afExecutePEKoukyuShift(ByVal vSessionId, ByVal vCreateDate, ByVal vDateFrom, ByVal vDateTo, ByVal vUserId)
'************************************************************************
'*  関数名　　: Function afExecutePEKoukyuShift()
'*  機能概要　: ストアド：PE_公休ｼﾌﾄ登録を呼出す
'*  引数　　　: vSessionId  : ワーク作成SESSIONID
'*  　　　　　: vCreateDate : ワーク作成日時
'*  　　　　　: vDateFrom   : 検索部の日付From
'*  　　　　　: vDateTo     : 検索部の日付To
'*  　　　　　: vUserId     : ユーザID
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 12.10.11 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xCount
Dim xData()
Dim xIdx
Const CON_KIGYO  = 0
Const CON_SHAIN  = 1
Const CON_SHIME  = 2
Const CON_GATUDO = 3
Dim xTaishoDateFrom
Dim xTaishoDateTo

On Error Resume Next

	afExecutePEKoukyuShift = False


	'★★対象社員データ取得処理★★
	xSql = ""
	xSql = xSql & " SELECT WK_TABLE.企業CD "
	xSql = xSql & "      , WK_TABLE.社員CD "
	xSql = xSql & "      , CASE WHEN WK_TABLE.社員区分 = 0 "
	xSql = xSql & "             THEN VM_店舗別勤怠設定.締日 "
	xSql = xSql & "             ELSE VM_店舗別勤怠設定.締日PA "
	xSql = xSql & "        END AS 締日 "
	xSql = xSql & "      , CASE WHEN WK_TABLE.社員区分 = 0 "
	xSql = xSql & "             THEN VM_店舗別勤怠設定.月度ﾌﾗｸﾞ "
	xSql = xSql & "             ELSE VM_店舗別勤怠設定.月度ﾌﾗｸﾞPA "
	xSql = xSql & "        END AS 月度ﾌﾗｸﾞ "
	xSql = xSql & "   FROM ( "
	xSql = xSql & "         SELECT DISTINCT "
	xSql = xSql & "                WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD "
	xSql = xSql & "              , WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員CD "
	xSql = xSql & "              , WE_ｼﾌﾄﾃﾞｰﾀ更新F.所属店舗CD AS 店舗CD "
	xSql = xSql & "              , WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員区分 "
	xSql = xSql & "           FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F "
	xSql = xSql & "          INNER JOIN M_社員 "
	xSql = xSql & "             ON WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = M_社員.企業CD "
	xSql = xSql & "            AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員CD = M_社員.社員CD "
	xSql = xSql & "          WHERE WE_ｼﾌﾄﾃﾞｰﾀ更新F.SESSIONID = '" & vSessionId & "'"
	xSql = xSql & "            AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.作成日時 = '" & vCreateDate & "'"
	xSql = xSql & "            AND M_社員.給与区分 = 0 "	'←月給者のみ
	xSql = xSql & "        ) WK_TABLE "
	xSql = xSql & "  INNER JOIN VM_店舗別勤怠設定 "
	xSql = xSql & "     ON WK_TABLE.企業CD = VM_店舗別勤怠設定.企業CD "
	xSql = xSql & "    AND WK_TABLE.店舗CD = VM_店舗別勤怠設定.店舗CD "
	xSql = xSql & "  WHERE VM_店舗別勤怠設定.月給計上 = 0 "
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xCount, xData, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afExecutePEKoukyuShift(update.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Exit Function

		Case SQL_DATA_NONE
		'データ無し

		Case SQL_SUCCESS
		'データ有り
			For xIdx = 0 To Ubound(xData, 2)
			'従業員分、ストアド実行
				Dim xGatsudoF	'月度(From)
				Dim xGatsudoT	'月度(To)
				Dim xTempDate	'引数渡し用の変数(使用しない)

				'★★対象範囲日付を取得する★★
				'月度を取得
				Call csGetGetudo(vDateFrom, xData(CON_SHIME,xIdx), xData(CON_GATUDO,xIdx), xGatsudoF)	'日付Fromの月度
				Call csGetGetudo(vDateTo, xData(CON_SHIME,xIdx), xData(CON_GATUDO,xIdx), xGatsudoT)		'日付Toの月度
				'月度開始日・終了日取得
				Call csGetGetudoDate(xGatsudoF, xData(CON_SHIME,xIdx), xData(CON_GATUDO,xIdx), xTaishoDateFrom, xTempDate)	'日付Fromの月度開始日・終了日
				Call csGetGetudoDate(xGatsudoT, xData(CON_SHIME,xIdx), xData(CON_GATUDO,xIdx), xTempDate, xTaishoDateTo)	'日付Toの月度開始日・終了日

				'★★月給者の公休データを作成するストアドを実行★★
				'    引数：企業CD、社員CD、検索対象期間FROMの月度開始日、検索対象期間TOの月度終了日、ﾕｰｻﾞID
				xSql = ""
				xSql = xSql & "PE_公休ｼﾌﾄ登録"
				xSql = xSql & " " & xData(CON_KIGYO, xIdx)
				xSql = xSql & "," & xData(CON_SHAIN, xIdx)
				xSql = xSql & ",'" & xTaishoDateFrom & "'"
				xSql = xSql & ",'" & xTaishoDateTo & "'"
				xSql = xSql & ",'" & vUserId & "'"
				objConn.EXECUTE xSql
				If err<>0 Then
					Call csOutputLogTxt(err.number, "afExecutePEKoukyuShift(update.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
					Exit Function
				End If
			Next
	End Select


	afExecutePEKoukyuShift = True

End Function
%>

<%
Function afSubstituteWorkUpdate(vCopyKbn)
'************************************************************************
'*  関数名　　: Function afSubstituteWorkUpdate()
'*  機能概要　: 従業員代替処理(表示用、複写元用)
'*  引数　　　: vCopyKbn:表示用データ区分(true:複写元　false:表示用)
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 14.9.22 新規作成 by 内田
'*  　　　　　: Rev 15.8.24 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*            : Rev 21.8.4  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xSql
Dim xInsertSql
Dim xCount
Dim xTemp
Dim xIdx
Dim xShiftCount
Dim xTaishoDate
Dim xYobi

'ﾏｽﾀﾃﾞｰﾀ
Dim xSakiMasterData()	'代替先ﾏｽﾀﾃﾞｰﾀ
Dim xMotoMasterData()	'代替元ﾏｽﾀﾃﾞｰﾀ
Const CON_SHAIN_CD    = 0	'社員CD
Const CON_TENPO_CD    = 1	'店舗CD
Const CON_BUSHO_CD    = 2	'部署CD
Const CON_M_TENPO_CD  = 3	'所属店舗CD
Const CON_M_TENPO_NM  = 4	'所属店舗名称
Const CON_M_BUSHO_CD  = 5	'所属部署CD
Const CON_M_BUSHO_NM  = 6	'所属部署名称
Const CON_SHAIN_KBN   = 7	'社員区分
Const CON_SHAIN_NM    = 8	'氏名
Const CON_BIRTHDAY    = 9	'生年月日ﾌﾗｸﾞ
Const CON_RANK        = 10	'ﾗﾝｸ
Const CON_HYOUKA      = 11	'評価
Const CON_KANRI_1     = 12	'管理区分名称1
Const CON_KANRI_2     = 13	'管理区分名称2
Const CON_KANRI_3     = 14	'管理区分名称3
Const CON_COMMENT     = 15	'ｺﾒﾝﾄ
Const CON_COMMENT_FLG = 16	'ｺﾒﾝﾄﾌﾗｸﾞ
Const CON_ADD_FLG     = 17	'社員追加順
Const CON_PATTERN_NM  = 18  'ｼﾌﾄﾊﾟﾀｰﾝ略称

'ｼﾌﾄﾃﾞｰﾀ(代替は代替先にシフトデータがない前提で、代替元を公休で登録するため代替先ｼﾌﾄﾃﾞｰﾀ配列は無し)
Dim xMotoShiftData()	'代替元ｼﾌﾄﾃﾞｰﾀ
Const CON_SHIFT_DATE  = 0	'年月日
Const CON_SHIFT_TENPO = 1	'店舗CD
Const CON_SHIFT_BUSHO = 2	'部署CD
Const CON_SHIFT_KINMU = 3	'勤務区分
Const CON_SHIFT_START = 4	'出勤時間
Const CON_SHIFT_END   = 5	'退勤時間
Const CON_SHIFT_TIME  = 6	'労働時間
Const CON_SHIFT_MONEY = 7	'人件費
Const CON_SHIFT_PATTERN_CD = 8  'ｼﾌﾄﾊﾟﾀｰﾝCD
Const CON_SHIFT_COPY_FLG = 9    '複写ﾌﾗｸﾞ


On Error Resume Next

	afSubstituteWorkUpdate = False

    If vCopyKbn then
        '複写元
        xTaishoDate = aplngChangeMotoDate
    Else
        '表示用データ
        xTaishoDate = aplngChangeMotoDateCopyTo
    End If

'★★①代替先ﾃﾞｰﾀの取得★★
	'各ﾏｽﾀから取得
    '◆◆曜日・祝日を取得◆◆
    xSql = "SELECT 年月日 FROM M_祝祭日 "
    xSql = xSql & " WHERE 年月日 = '" & xTaishoDate & "'"
    Select Case cfGetSearchData(xSql,xYobi,False)
        Case SQL_SUCCESS
	        xYobi = 7
        Case SQL_DATA_NONE
	        xYobi = Weekday(xYobi) - 1
        Case SQL_NG
			Call csOutputLogTxt(err.number, "afSubstituteWorkUpdate(update.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
	        Call asMakeHtml_Error(99)
	        Exit Function
    End Select

	'●●ﾏｽﾀﾃﾞｰﾀ取得●●
	xSql = " SELECT M_社員.社員CD "
	xSql = xSql & "," & aplngSelTenpoCd & " AS 店舗CD "
	If aplngSelBusyoCd <> "NOSELECT" Then
		xSql = xSql & "," & aplngSelBusyoCd & " AS 部署CD "
	Else
		xSql = xSql & ",CASE WHEN M_社員.新店舗開始日 <= '" & xTaishoDate & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END AS 部署CD "
	End If
	xSql = xSql & ",CASE WHEN M_社員.新店舗開始日 <= '" & xTaishoDate & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END 所属店舗CD "
	xSql = xSql & ",M_店舗.店舗名称 "
	xSql = xSql & ",CASE WHEN M_社員.新店舗開始日 <= '" & xTaishoDate & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END 所属部署CD "
	xSql = xSql & ",M_部署.部署名称 "
	xSql = xSql & ",M_社員.社員区分 "
	xSql = xSql & ",M_社員.氏名 "
	xSql = xSql & ",CASE WHEN M_社員.生年月日 = '9999/99/99' THEN 0 "
	xSql = xSql & "      ELSE CASE WHEN CONVERT(VARCHAR,DATEADD(year,18,M_社員.生年月日),111) <= '" & xTaishoDate & "' THEN 2 "
	xSql = xSql & "                ELSE 1 "
	xSql = xSql & "           END"
	xSql = xSql & " END AS 生年月日ﾌﾗｸﾞ "
	xSql = xSql & ",M_社員.ｼﾌﾄ用ﾗﾝｸ "
	xSql = xSql & ",M_社員.評価 "
	xSql = xSql & ",ISNULL(WK_管理区分_1.管理区分名称,'') AS 管理区分名称1 "
	xSql = xSql & ",ISNULL(WK_管理区分_2.管理区分名称,'') AS 管理区分名称2 "
	xSql = xSql & ",ISNULL(WK_管理区分_3.管理区分名称,'') AS 管理区分名称3 "
	xSql = xSql & ",ISNULL(E_ｼﾌﾄ申請F.理由,'') AS 理由 "
	xSql = xSql & ",CASE WHEN ISNULL(E_ｼﾌﾄ申請F.理由,'') <> '' OR E_ｼﾌﾄ申請ｺﾒﾝﾄF.企業CD IS NOT NULL THEN 1"
	xSql = xSql & "      ELSE 0 END AS ｺﾒﾝﾄﾌﾗｸﾞ "
	xSql = xSql & ",0 AS 社員追加順 "
    xSql = xSql & ",CASE WHEN M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD IS NULL "
    xSql = xSql & "     THEN '' "
    xSql = xSql & "     ELSE "
    xSql = xSql & "         CASE WHEN M_社員.出勤ｼﾌﾄﾊﾟﾀｰﾝCD" & xYobi & " <> 0  "
    xSql = xSql & "             THEN M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ略称 "
    xSql = xSql & "             ELSE '' "
    xSql = xSql & "             END "
    xSql = xSql & "     END AS ﾊﾟﾀｰﾝ略称 "
	xSql = xSql & "  FROM M_社員 "
	'JOIN(M_店舗)
	xSql = xSql & "  LEFT JOIN M_店舗 "
	xSql = xSql & "    ON M_店舗.企業CD = M_社員.企業CD "
	xSql = xSql & "   AND M_店舗.店舗CD = CASE WHEN M_社員.新店舗開始日 <= '" & xTaishoDate & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END "
	'JOIN(M_部署)
	xSql = xSql & "  LEFT JOIN M_部署 "
	xSql = xSql & "    ON M_部署.企業CD = M_社員.企業CD "
	xSql = xSql & "   AND M_部署.部署CD = CASE WHEN M_社員.新店舗開始日 <= '" & xTaishoDate & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END "
	'JOIN(M_管理区分)
	xSql = xSql & "  LEFT JOIN M_管理区分 WK_管理区分_1 "
	xSql = xSql & "    ON WK_管理区分_1.企業CD = M_社員.企業CD "
	xSql = xSql & "   AND WK_管理区分_1.管理区分CD = M_社員.管理区分 "
	'JOIN(M_管理区分)
	xSql = xSql & "  LEFT JOIN M_管理区分 WK_管理区分_2 "
	xSql = xSql & "    ON WK_管理区分_2.企業CD = M_社員.企業CD "
	xSql = xSql & "   AND WK_管理区分_2.管理区分CD = M_社員.管理区分2 "
	'JOIN(M_管理区分)
	xSql = xSql & "  LEFT JOIN M_管理区分 WK_管理区分_3 "
	xSql = xSql & "    ON WK_管理区分_3.企業CD = M_社員.企業CD "
	xSql = xSql & "   AND WK_管理区分_3.管理区分CD = M_社員.管理区分3 "
	'JOIN(E_ｼﾌﾄ申請F)
	xSql = xSql & "  LEFT JOIN (SELECT 企業CD,社員CD,年月日,MAX(理由) AS 理由 "
	xSql = xSql & "               FROM E_ｼﾌﾄ申請F "
	xSql = xSql & "              GROUP BY 企業CD,社員CD,年月日 "
	xSql = xSql & "            ) E_ｼﾌﾄ申請F "
	xSql = xSql & "    ON E_ｼﾌﾄ申請F.企業CD = M_社員.企業CD "
	xSql = xSql & "   AND E_ｼﾌﾄ申請F.社員CD = M_社員.社員CD "
	xSql = xSql & "   AND E_ｼﾌﾄ申請F.年月日 = '" & xTaishoDate & "'"
	'JOIN(E_ｼﾌﾄ申請ｺﾒﾝﾄF)
	xSql = xSql & "  LEFT JOIN (SELECT 企業CD, 社員CD "
	xSql = xSql & "               FROM E_ｼﾌﾄ申請ｺﾒﾝﾄF "
	xSql = xSql & "              WHERE 指定範囲開始日 <= '" & xTaishoDate & "'"
	xSql = xSql & "                AND 指定範囲終了日 >= '" & xTaishoDate & "'"
	xSql = xSql & "              GROUP BY 企業CD, 社員CD "
	xSql = xSql & "            )E_ｼﾌﾄ申請ｺﾒﾝﾄF  "
	xSql = xSql & "    ON E_ｼﾌﾄ申請ｺﾒﾝﾄF.企業CD = M_社員.企業CD "
	xSql = xSql & "   AND E_ｼﾌﾄ申請ｺﾒﾝﾄF.社員CD = M_社員.社員CD "
    'JOIN(M_ｼﾌﾄﾊﾟﾀｰﾝ)
    xSql = xSql & "  LEFT JOIN M_ｼﾌﾄﾊﾟﾀｰﾝ "
    xSql = xSql & "    ON M_ｼﾌﾄﾊﾟﾀｰﾝ.企業CD = M_社員.企業CD"
    xSql = xSql & "   AND M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD = M_社員.出勤ｼﾌﾄﾊﾟﾀｰﾝCD" & xYobi
    xSql = xSql & "   AND M_ｼﾌﾄﾊﾟﾀｰﾝ.表示制御区分 = 0 "
	'WHERE
	xSql = xSql & " WHERE M_社員.企業CD = " & aplngSelKigyoCd
    'TODO内部用社員CDに変更
	xSql = xSql & "   AND M_社員.社員CD = " & aplngNaibuSyainCd
	Select Case cfMkArraySearchData(xSql, xCount, xSakiMasterData, False)
		Case SQL_NG
		'DBｴﾗｰ
			Call csOutputLogTxt(err.number, "afSubstituteWorkUpdate(update.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asMakeHtml_Error(99)
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			Call asMakeHtml_Error(99)
			Exit Function
	End Select

	'●●社員追加順を取得●●
	'WE_ｼﾌﾄﾃﾞｰﾀ更新Fにデータがある場合は該当の社員追加順
	xSql = ""
	xSql = xSql & " SELECT TOP 1 社員追加順 "
	xSql = xSql & "   FROM ( "
	xSql = xSql & "     SELECT 社員追加順 "
	xSql = xSql & "       FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F "
	xSql = xSql & "      WHERE WE_ｼﾌﾄﾃﾞｰﾀ更新F.SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & "        AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.作成日時 = '" & apstrCreateDate & "'"
	xSql = xSql & "        AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.サーバー名 = '" & cfGetServerName() & "'"
    'TODO内部用社員CDに変更
	xSql = xSql & "        AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員CD = " & aplngNaibuSyainCd
    If vCopyKbn then
        '複写元データの場合はWE_ｼﾌﾄﾃﾞｰﾀ更新F_複写が対象
    	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.複写ﾌﾗｸﾞ = 0"
    End If
	'WE_ｼﾌﾄﾃﾞｰﾀ更新Fにデータがない社員追加順の最大値+1
	xSql = xSql & "     UNION "
	xSql = xSql & "     SELECT MAX(社員追加順) + 1 AS 社員追加順 "
	xSql = xSql & "       FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F "
	xSql = xSql & "      WHERE WE_ｼﾌﾄﾃﾞｰﾀ更新F.SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & "        AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.作成日時 = '" & apstrCreateDate & "'"
	xSql = xSql & "        AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.サーバー名 = '" & cfGetServerName() & "'"
    If vCopyKbn then
        '複写元データの場合はWE_ｼﾌﾄﾃﾞｰﾀ更新F_複写が対象
    	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.複写ﾌﾗｸﾞ = 0"
    End If
	xSql = xSql & "     ) AS WK_社員追加順 "
	xSql = xSql & " ORDER BY 社員追加順 "
    If vCopyKbn then
        '複写元データの場合はWE_ｼﾌﾄﾃﾞｰﾀ更新F_複写が対象
        xSql = Replace(xSql, "WE_ｼﾌﾄﾃﾞｰﾀ更新F","WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写")
    End If
	Select Case cfGetSearchData(xSql, xTemp, False)
		Case SQL_NG
		'DBｴﾗｰ
			Call csOutputLogTxt(err.number, "afSubstituteWorkUpdate(update.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asMakeHtml_Error(99)
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			Call asMakeHtml_Error(99)
			Exit Function
	End Select
	'社員追加順を設定
	xSakiMasterData(CON_ADD_FLG,0) = xTemp

'★★②代替元ﾃﾞｰﾀの取得★★
	'●●ﾏｽﾀﾃﾞｰﾀ取得●●
	If Not afGetMasterData_FromWorkTable(apstrSessionID, apstrCreateDate, aplngSelKigyoCd, aplngChangeMotoCode _
	                                     , xTaishoDate, aplngSelTenpoCd, aplngSelBusyoCd, vCopyKbn, xMotoMasterData) Then Exit Function

	'●●ｼﾌﾄﾃﾞｰﾀ(自店舗・自部署ﾃﾞｰﾀ)取得●●
	If Not afGetShiftData_FromWorkTable(apstrSessionID, apstrCreateDate, aplngSelKigyoCd, aplngChangeMotoCode _
	                                    , xTaishoDate, aplngSelTenpoCd, aplngSelBusyoCd, vCopyKbn, xMotoShiftData) Then Exit Function


'★★③代替先・代替元ﾃﾞｰﾀの削除★★

	'◆◆代替先ﾃﾞｰﾀを削除◆◆
    'TODO内部用社員CDに変更
	If Not afDeleteChangeData(apstrSessionId, apstrCreateDate, aplngSelKigyoCd, aplngNaibuSyainCd _
	                          , xTaishoDate, aplngSelTenpoCd, aplngSelBusyoCd, vCopyKbn) Then Exit Function

	'◆◆代替元ﾃﾞｰﾀを削除◆◆
	If Not afDeleteChangeData(apstrSessionId, apstrCreateDate, aplngSelKigyoCd, aplngChangeMotoCode _
	                          , xTaishoDate, aplngSelTenpoCd, aplngSelBusyoCd, vCopyKbn) Then Exit Function


'★★④代替先・代替元ﾃﾞｰﾀの登録★★

	'INSERT用の項目SQL
	xInsertSql = " INSERT INTO WE_ｼﾌﾄﾃﾞｰﾀ更新F ( "
	xInsertSql = xInsertSql & "   SESSIONID "
	xInsertSql = xInsertSql & " , 作成日時 "
	xInsertSql = xInsertSql & " , サーバー名 "
	xInsertSql = xInsertSql & " , 企業CD "
	xInsertSql = xInsertSql & " , 社員CD "
	xInsertSql = xInsertSql & " , 年月日 "
	xInsertSql = xInsertSql & " , 店舗CD "
	xInsertSql = xInsertSql & " , 部署CD "
	xInsertSql = xInsertSql & " , 勤務区分 "
	xInsertSql = xInsertSql & " , 出勤時間 "
	xInsertSql = xInsertSql & " , 退勤時間 "
	xInsertSql = xInsertSql & " , 労働時間 "
	xInsertSql = xInsertSql & " , 人件費 "
	xInsertSql = xInsertSql & " , 所属店舗CD "
	xInsertSql = xInsertSql & " , 所属店舗名称 "
	xInsertSql = xInsertSql & " , 所属部署CD "
	xInsertSql = xInsertSql & " , 所属部署名称 "
	xInsertSql = xInsertSql & " , 社員区分 "
	xInsertSql = xInsertSql & " , 氏名 "
	xInsertSql = xInsertSql & " , 生年月日ﾌﾗｸﾞ "
	xInsertSql = xInsertSql & " , ﾗﾝｸ "
	xInsertSql = xInsertSql & " , 評価 "
	xInsertSql = xInsertSql & " , 管理区分名称1 "
	xInsertSql = xInsertSql & " , 管理区分名称2 "
	xInsertSql = xInsertSql & " , 管理区分名称3 "
	xInsertSql = xInsertSql & " , ｺﾒﾝﾄ "
	xInsertSql = xInsertSql & " , ｺﾒﾝﾄﾌﾗｸﾞ "
	xInsertSql = xInsertSql & " , ｼﾌﾄ順 "
	xInsertSql = xInsertSql & " , 時間指定ﾌﾗｸﾞ "
	xInsertSql = xInsertSql & " , 労働時間ﾌﾗｸﾞ "
	xInsertSql = xInsertSql & " , 休憩時間ﾌﾗｸﾞ "
	xInsertSql = xInsertSql & " , 社員追加順 "
	xInsertSql = xInsertSql & " , 表示順 "
	xInsertSql = xInsertSql & " , 対象ﾌﾗｸﾞ "
    xInsertSql = xInsertSql & " , 複写元年月日 "
    xInsertSql = xInsertSql & " , 複写ﾌﾗｸﾞ "
	xInsertSql = xInsertSql & " , ｼﾌﾄﾊﾟﾀｰﾝ略称 "
	xInsertSql = xInsertSql & " , ｼﾌﾄﾊﾟﾀｰﾝCD "
    'TODO複写　表示用社員CDを追加
    xInsertSql = xInsertSql & " , 表示用社員CD "
	xInsertSql = xInsertSql & " )VALUES( "
    If vCopyKbn then
        '複写元データの場合はWE_ｼﾌﾄﾃﾞｰﾀ更新F_複写が対象
        xInsertSql = Replace(xInsertSql, "WE_ｼﾌﾄﾃﾞｰﾀ更新F","WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写")
    End If

	'◆◆代替元⇒代替先へﾃﾞｰﾀを登録◆◆
	xShiftCount = 0
	For xIdx = 0 To cfArrayCount(xMotoShiftData,2) - 1
		xShiftCount = xShiftCount + 1
		xSql = ""
		xSql = xSql & xInsertSql
		xSql = xSql & "   '" & apstrSessionID & "'"		'SESSIONID
		xSql = xSql & " , '" & apstrCreateDate & "'"	'作成日時
		xSql = xSql & " , '" & cfGetServerName() & "'"	'サーバー名
		xSql = xSql & " , "  & aplngSelKigyoCd			'企業CD
        'TODO内部用社員CDに変更
		xSql = xSql & " , "  & aplngNaibuSyainCd		'社員CD
		xSql = xSql & " , '" & xTaishoDate & "'"		'年月日
		xSql = xSql & " , "  & xSakiMasterData(CON_TENPO_CD,0)	'店舗CD
		xSql = xSql & " , "  & xSakiMasterData(CON_BUSHO_CD,0)	'部署CD
		xSql = xSql & " , "  & xMotoShiftData(CON_SHIFT_KINMU,xIdx)			'勤務区分
		xSql = xSql & " , '" & xMotoShiftData(CON_SHIFT_START,xIdx) & "'"	'出勤時間
		xSql = xSql & " , '" & xMotoShiftData(CON_SHIFT_END,xIdx) & "'"		'退勤時間
		xSql = xSql & " , "  & xMotoShiftData(CON_SHIFT_TIME,xIdx)			'労働時間
		xSql = xSql & " , "  & xMotoShiftData(CON_SHIFT_MONEY,xIdx)			'人件費
		xSql = xSql & " , "  & xSakiMasterData(CON_M_TENPO_CD,0)			'所属店舗CD
		xSql = xSql & " , '" & xSakiMasterData(CON_M_TENPO_NM,0) & "'"		'所属店舗名称
		xSql = xSql & " , "  & xSakiMasterData(CON_M_BUSHO_CD,0)			'所属部署CD
		xSql = xSql & " , '" & xSakiMasterData(CON_M_BUSHO_NM,0) & "'"		'所属部署名称
		xSql = xSql & " , "  & xSakiMasterData(CON_SHAIN_KBN,0)				'社員区分
		xSql = xSql & " , '" & xSakiMasterData(CON_SHAIN_NM,0) & "'"		'氏名
		xSql = xSql & " , "  & xSakiMasterData(CON_BIRTHDAY,0)				'生年月日ﾌﾗｸﾞ
		xSql = xSql & " , "  & xSakiMasterData(CON_RANK,0)					'ﾗﾝｸ
		xSql = xSql & " , '" & xSakiMasterData(CON_HYOUKA,0) & "'"			'評価
		xSql = xSql & " , '" & xSakiMasterData(CON_KANRI_1,0) & "'"			'管理区分名称1
		xSql = xSql & " , '" & xSakiMasterData(CON_KANRI_2,0) & "'"			'管理区分名称2
		xSql = xSql & " , '" & xSakiMasterData(CON_KANRI_3,0) & "'"			'管理区分名称3
		xSql = xSql & " , '" & xSakiMasterData(CON_COMMENT,0) & "'"			'ｺﾒﾝﾄ
		xSql = xSql & " , "  & xSakiMasterData(CON_COMMENT_FLG,0)			'ｺﾒﾝﾄﾌﾗｸﾞ
		xSql = xSql & " , "  & xShiftCount	'ｼﾌﾄ順
		xSql = xSql & " , 0 "	'時間指定ﾌﾗｸﾞ
		xSql = xSql & " , 0 "	'労働時間ﾌﾗｸﾞ
		xSql = xSql & " , 0 "	'休憩時間ﾌﾗｸﾞ
		xSql = xSql & " , "  & xSakiMasterData(CON_ADD_FLG,0)	'社員追加順
		xSql = xSql & " , 0 "	'表示順
		xSql = xSql & " , 1 "	'対象ﾌﾗｸﾞ
	    xSql = xSql & " , '" & aplngChangeMotoDate & "'"	            '複写元年月日
	    xSql = xSql & " , "  & xMotoShiftData(CON_SHIFT_COPY_FLG,xIdx)	'複写ﾌﾗｸﾞ
		xSql = xSql & " , '" & xSakiMasterData(CON_PATTERN_NM,0) & "'"		'ｼﾌﾄﾊﾟﾀｰﾝ略称
		xSql = xSql & " , "  & xMotoShiftData(CON_SHIFT_PATTERN_CD,xIdx)	'ｼﾌﾄﾊﾟﾀｰﾝCD
        'TODO複写　表示用社員CDを追加
		xSql = xSql & " , "  & aplngSyainCd		'表示用社員CD
		xSql = xSql & " ) "
		'SQL実行
		objConn.EXECUTE xSql,xCount
		If err <> 0 Then
			'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afSubstituteWorkUpdate(update.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asMakeHtml_Error(99)
			Exit Function
		End If
	Next

	If xShiftCount = 0 Then
		'登録する代替元シフトが一件も無い場合
		'入替と違い代替の場合はワークに一件もデータが無い前提なのでワーク登録を行う
		xSql = ""
		xSql = xSql & xInsertSql
		xSql = xSql & "   '" & apstrSessionID & "'"		'SESSIONID
		xSql = xSql & " , '" & apstrCreateDate & "'"	'作成日時
		xSql = xSql & " , '" & cfGetServerName() & "'"	'サーバー名
		xSql = xSql & " , "  & aplngSelKigyoCd			'企業CD
        'TODO内部用社員CDに変更
		xSql = xSql & " , "  & aplngNaibuSyainCd		'社員CD
		xSql = xSql & " , '" & xTaishoDate & "'"		'年月日
		xSql = xSql & " , "  & xSakiMasterData(CON_TENPO_CD,0)	'店舗CD
		xSql = xSql & " , "  & xSakiMasterData(CON_BUSHO_CD,0)	'部署CD
		xSql = xSql & " , 2 "	    '勤務区分
		xSql = xSql & " , '' "		'出勤時間
		xSql = xSql & " , '' "		'退勤時間
		xSql = xSql & " , 0 "	    '労働時間
		xSql = xSql & " , 0 "	    '人件費
		xSql = xSql & " , "  & xSakiMasterData(CON_M_TENPO_CD,0)			'所属店舗CD
		xSql = xSql & " , '" & xSakiMasterData(CON_M_TENPO_NM,0) & "'"		'所属店舗名称
		xSql = xSql & " , "  & xSakiMasterData(CON_M_BUSHO_CD,0)			'所属部署CD
		xSql = xSql & " , '" & xSakiMasterData(CON_M_BUSHO_NM,0) & "'"		'所属部署名称
		xSql = xSql & " , "  & xSakiMasterData(CON_SHAIN_KBN,0)				'社員区分
		xSql = xSql & " , '" & xSakiMasterData(CON_SHAIN_NM,0) & "'"		'氏名
		xSql = xSql & " , "  & xSakiMasterData(CON_BIRTHDAY,0)				'生年月日ﾌﾗｸﾞ
		xSql = xSql & " , "  & xSakiMasterData(CON_RANK,0)					'ﾗﾝｸ
		xSql = xSql & " , '" & xSakiMasterData(CON_HYOUKA,0) & "'"			'評価
		xSql = xSql & " , '" & xSakiMasterData(CON_KANRI_1,0) & "'"			'管理区分名称1
		xSql = xSql & " , '" & xSakiMasterData(CON_KANRI_2,0) & "'"			'管理区分名称2
		xSql = xSql & " , '" & xSakiMasterData(CON_KANRI_3,0) & "'"			'管理区分名称3
		xSql = xSql & " , '" & xSakiMasterData(CON_COMMENT,0) & "'"			'ｺﾒﾝﾄ
		xSql = xSql & " , "  & xSakiMasterData(CON_COMMENT_FLG,0)			'ｺﾒﾝﾄﾌﾗｸﾞ
		xSql = xSql & " , 0 "	'ｼﾌﾄ順
		xSql = xSql & " , 0 "	'時間指定ﾌﾗｸﾞ
		xSql = xSql & " , 0 "	'労働時間ﾌﾗｸﾞ
		xSql = xSql & " , 0 "	'休憩時間ﾌﾗｸﾞ
		xSql = xSql & " , "  & xSakiMasterData(CON_ADD_FLG,0)	'社員追加順
		xSql = xSql & " , 1 "	'表示順
		xSql = xSql & " , 1 "	'対象ﾌﾗｸﾞ
        xSql = xSql & " , '" & aplngChangeMotoDate & "'"	            '複写元年月日
        If CLng(apintCopyToDisplay) = 0 or vCopyKbn = true Then
	        '複写元表示
            xSql = xSql & " , 0"	'複写ﾌﾗｸﾞ
        Else
            xSql = xSql & " , 1"	'複写ﾌﾗｸﾞ
        End If
        xSql = xSql & " , '" & xSakiMasterData(CON_PATTERN_NM,0) & "'"		'ｼﾌﾄﾊﾟﾀｰﾝ略称
        xSql = xSql & " , 0"    'ｼﾌﾄﾊﾟﾀｰﾝCD
        'TODO複写　表示用社員CDを追加
		xSql = xSql & " , "  & aplngSyainCd		'表示用社員CD
		xSql = xSql & " ) "
		'SQL実行
		objConn.EXECUTE xSql,xCount
		If err <> 0 Then
			'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afSubstituteWorkUpdate(update.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asMakeHtml_Error(99)
			Exit Function
		End If
	End If

	'◆◆代替元用のﾃﾞｰﾀを公休で登録◆◆
	xSql = ""
	xSql = xSql & xInsertSql
	xSql = xSql & "   '" & apstrSessionID & "'"		'SESSIONID
	xSql = xSql & " , '" & apstrCreateDate & "'"	'作成日時
	xSql = xSql & " , '" & cfGetServerName() & "'"	'サーバー名
	xSql = xSql & " , "  & aplngSelKigyoCd			'企業CD
	xSql = xSql & " , "  & aplngChangeMotoCode		'社員CD
	xSql = xSql & " , '" & xTaishoDate & "'"		'年月日
	xSql = xSql & " , "  & xMotoMasterData(CON_TENPO_CD,0)	'店舗CD
	xSql = xSql & " , "  & xMotoMasterData(CON_BUSHO_CD,0)	'部署CD
	xSql = xSql & " , 2 "	'勤務区分
	xSql = xSql & " , '' "		'出勤時間
	xSql = xSql & " , '' "		'退勤時間
	xSql = xSql & " , 0 "	'労働時間
	xSql = xSql & " , 0 "	'人件費
	xSql = xSql & " , "  & xMotoMasterData(CON_M_TENPO_CD,0)			'所属店舗CD
	xSql = xSql & " , '" & xMotoMasterData(CON_M_TENPO_NM,0) & "'"		'所属店舗名称
	xSql = xSql & " , "  & xMotoMasterData(CON_M_BUSHO_CD,0)			'所属部署CD
	xSql = xSql & " , '" & xMotoMasterData(CON_M_BUSHO_NM,0) & "'"		'所属部署名称
	xSql = xSql & " , "  & xMotoMasterData(CON_SHAIN_KBN,0)				'社員区分
	xSql = xSql & " , '" & xMotoMasterData(CON_SHAIN_NM,0) & "'"		'氏名
	xSql = xSql & " , "  & xMotoMasterData(CON_BIRTHDAY,0)				'生年月日ﾌﾗｸﾞ
	xSql = xSql & " , "  & xMotoMasterData(CON_RANK,0)					'ﾗﾝｸ
	xSql = xSql & " , '" & xMotoMasterData(CON_HYOUKA,0) & "'"			'評価
	xSql = xSql & " , '" & xMotoMasterData(CON_KANRI_1,0) & "'"			'管理区分名称1
	xSql = xSql & " , '" & xMotoMasterData(CON_KANRI_2,0) & "'"			'管理区分名称2
	xSql = xSql & " , '" & xMotoMasterData(CON_KANRI_3,0) & "'"			'管理区分名称3
	xSql = xSql & " , '" & xMotoMasterData(CON_COMMENT,0) & "'"			'ｺﾒﾝﾄ
	xSql = xSql & " , "  & xMotoMasterData(CON_COMMENT_FLG,0)			'ｺﾒﾝﾄﾌﾗｸﾞ
	xSql = xSql & " , 0 "	'ｼﾌﾄ順
	xSql = xSql & " , 0 "	'時間指定ﾌﾗｸﾞ
	xSql = xSql & " , 0 "	'労働時間ﾌﾗｸﾞ
	xSql = xSql & " , 0 "	'休憩時間ﾌﾗｸﾞ
	xSql = xSql & " , "  & xMotoMasterData(CON_ADD_FLG,0)	'社員追加順
	xSql = xSql & " , 1 "	'表示順
	xSql = xSql & " , 1 "	'対象ﾌﾗｸﾞ
    xSql = xSql & " , '" & aplngChangeMotoDate & "'"	            '複写元年月日
    If vCopyKbn Then
        xSql = xSql & " , 0"	'複写ﾌﾗｸﾞ
    Else
	    xSql = xSql & " , "  & xMotoShiftData(CON_SHIFT_COPY_FLG,0)	'複写ﾌﾗｸﾞ
    End If
    xSql = xSql & " , '" & xMotoMasterData(CON_PATTERN_NM,0) & "'"		'ｼﾌﾄﾊﾟﾀｰﾝ略称
    xSql = xSql & " , 0"    'ｼﾌﾄﾊﾟﾀｰﾝCD
    'TODO複写　表示用社員CDを追加
	xSql = xSql & " , "  & aplngSyainCd		'表示用社員CD
	xSql = xSql & " ) "
	'SQL実行
	objConn.EXECUTE xSql,xCount
	If err <> 0 Then
		'ｴﾗｰ
		Call csOutputLogTxt(err.number, "afSubstituteWorkUpdate(update.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		Call asMakeHtml_Error(99)
		Exit Function
	End If

	afSubstituteWorkUpdate = True

End Function
%>

<%
Function afSubstituteWorkUpdate_CopyTo()
'************************************************************************
'*  関数名　　: Function afSubstituteWorkUpdate_CopyTo()
'*  機能概要　: 従業員代替処理(複写先用)
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 14.9.22 新規作成 by 内田
'*            : Rev 21.8.4  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xSql
Dim xInsertSql
Dim xCount
Dim xTemp
Dim xIdx
Dim xShiftCount
Dim xTaishoDate
Dim xYobi

'ﾏｽﾀﾃﾞｰﾀ
Dim xSakiMasterData()	'入替先ﾏｽﾀﾃﾞｰﾀ
Dim xMotoMasterData()	'入替元ﾏｽﾀﾃﾞｰﾀ
Const CON_SHAIN_CD    = 0	'社員CD
Const CON_TENPO_CD    = 1	'店舗CD
Const CON_BUSHO_CD    = 2	'部署CD
Const CON_M_TENPO_CD  = 3	'所属店舗CD
Const CON_M_TENPO_NM  = 4	'所属店舗名称
Const CON_M_BUSHO_CD  = 5	'所属部署CD
Const CON_M_BUSHO_NM  = 6	'所属部署名称
Const CON_SHAIN_KBN   = 7	'社員区分
Const CON_SHAIN_NM    = 8	'氏名
Const CON_BIRTHDAY    = 9	'生年月日ﾌﾗｸﾞ
Const CON_RANK        = 10	'ﾗﾝｸ
Const CON_HYOUKA      = 11	'評価
Const CON_KANRI_1     = 12	'管理区分名称1
Const CON_KANRI_2     = 13	'管理区分名称2
Const CON_KANRI_3     = 14	'管理区分名称3
Const CON_COMMENT     = 15	'ｺﾒﾝﾄ
Const CON_COMMENT_FLG = 16	'ｺﾒﾝﾄﾌﾗｸﾞ
Const CON_ADD_FLG     = 17	'社員追加順
Const CON_PATTERN_NM  = 18  'ｼﾌﾄﾊﾟﾀｰﾝ略称

'ｼﾌﾄﾃﾞｰﾀ
Dim xSakiShiftData()	'入替先ｼﾌﾄﾃﾞｰﾀ
Dim xMotoShiftData()	'入替元ｼﾌﾄﾃﾞｰﾀ
Const CON_SHIFT_DATE  = 0	'年月日
Const CON_SHIFT_TENPO = 1	'店舗CD
Const CON_SHIFT_BUSHO = 2	'部署CD
Const CON_SHIFT_KINMU = 3	'勤務区分
Const CON_SHIFT_START = 4	'出勤時間
Const CON_SHIFT_END   = 5	'退勤時間
Const CON_SHIFT_TIME  = 6	'労働時間
Const CON_SHIFT_MONEY = 7	'人件費
Const CON_SHIFT_PATTERN_CD = 8  'ｼﾌﾄﾊﾟﾀｰﾝCD
Const CON_SHIFT_COPY_FLG = 9    '複写ﾌﾗｸﾞ


On Error Resume Next

	afSubstituteWorkUpdate_CopyTo = False
	
'★★①代替先ﾃﾞｰﾀの取得★★
    'TODO内部用社員CDに変更
	Select Case afSearchWEShiftDataExist(apstrSessionID, apstrCreateDate, aplngSelKigyoCd, aplngNaibuSyainCd, aplngChangeMotoDateCopyTo, aplngSelTenpoCd, aplngSelBusyoCd, 2, true)
		Case SQL_NG
		'DBｴﾗｰ
			Call asMakeHtml_Error(99)
			Exit Function

		Case SQL_DATA_NONE
	        '各ﾏｽﾀから取得
            '◆◆曜日・祝日を取得◆◆
            xSql = "SELECT 年月日 FROM M_祝祭日 "
            xSql = xSql & " WHERE 年月日 = '" & aplngChangeMotoDateCopyTo & "'"
            Select Case cfGetSearchData(xSql,xYobi,False)
                Case SQL_SUCCESS
	                xYobi = 7
                Case SQL_DATA_NONE
	                xYobi = Weekday(xYobi) - 1
                Case SQL_NG
			        Call csOutputLogTxt(err.number, "afSubstituteWorkUpdate_CopyTo(update.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
	                Call asMakeHtml_Error(99)
	                Exit Function
            End Select

	        '●●ﾏｽﾀﾃﾞｰﾀ取得●●
	        xSql = " SELECT M_社員.社員CD "
	        xSql = xSql & "," & aplngSelTenpoCd & " AS 店舗CD "
	        If aplngSelBusyoCd <> "NOSELECT" Then
		        xSql = xSql & "," & aplngSelBusyoCd & " AS 部署CD "
	        Else
		        xSql = xSql & ",CASE WHEN M_社員.新店舗開始日 <= '" & aplngChangeMotoDateCopyTo & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END AS 部署CD "
	        End If
	        xSql = xSql & ",CASE WHEN M_社員.新店舗開始日 <= '" & aplngChangeMotoDateCopyTo & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END 所属店舗CD "
	        xSql = xSql & ",M_店舗.店舗名称 "
	        xSql = xSql & ",CASE WHEN M_社員.新店舗開始日 <= '" & aplngChangeMotoDateCopyTo & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END 所属部署CD "
	        xSql = xSql & ",M_部署.部署名称 "
	        xSql = xSql & ",M_社員.社員区分 "
	        xSql = xSql & ",M_社員.氏名 "
	        xSql = xSql & ",CASE WHEN M_社員.生年月日 = '9999/99/99' THEN 0 "
	        xSql = xSql & "      ELSE CASE WHEN CONVERT(VARCHAR,DATEADD(year,18,M_社員.生年月日),111) <= '" & aplngChangeMotoDateCopyTo & "' THEN 2 "
	        xSql = xSql & "                ELSE 1 "
	        xSql = xSql & "           END"
	        xSql = xSql & " END AS 生年月日ﾌﾗｸﾞ "
	        xSql = xSql & ",M_社員.ｼﾌﾄ用ﾗﾝｸ "
	        xSql = xSql & ",M_社員.評価 "
	        xSql = xSql & ",ISNULL(WK_管理区分_1.管理区分名称,'') AS 管理区分名称1 "
	        xSql = xSql & ",ISNULL(WK_管理区分_2.管理区分名称,'') AS 管理区分名称2 "
	        xSql = xSql & ",ISNULL(WK_管理区分_3.管理区分名称,'') AS 管理区分名称3 "
	        xSql = xSql & ",ISNULL(E_ｼﾌﾄ申請F.理由,'') AS 理由 "
	        xSql = xSql & ",CASE WHEN ISNULL(E_ｼﾌﾄ申請F.理由,'') <> '' OR E_ｼﾌﾄ申請ｺﾒﾝﾄF.企業CD IS NOT NULL THEN 1"
	        xSql = xSql & "      ELSE 0 END AS ｺﾒﾝﾄﾌﾗｸﾞ "
	        xSql = xSql & ",0 AS 社員追加順 "
            xSql = xSql & ",CASE WHEN M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD IS NULL "
            xSql = xSql & "     THEN '' "
            xSql = xSql & "     ELSE "
            xSql = xSql & "         CASE WHEN M_社員.出勤ｼﾌﾄﾊﾟﾀｰﾝCD" & xYobi & " <> 0  "
            xSql = xSql & "             THEN M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ略称 "
            xSql = xSql & "             ELSE '' "
            xSql = xSql & "             END "
            xSql = xSql & "     END AS ﾊﾟﾀｰﾝ略称 "
	        xSql = xSql & "  FROM M_社員 "
	        'JOIN(M_店舗)
	        xSql = xSql & "  LEFT JOIN M_店舗 "
	        xSql = xSql & "    ON M_店舗.企業CD = M_社員.企業CD "
	        xSql = xSql & "   AND M_店舗.店舗CD = CASE WHEN M_社員.新店舗開始日 <= '" & aplngChangeMotoDateCopyTo & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END "
	        'JOIN(M_部署)
	        xSql = xSql & "  LEFT JOIN M_部署 "
	        xSql = xSql & "    ON M_部署.企業CD = M_社員.企業CD "
	        xSql = xSql & "   AND M_部署.部署CD = CASE WHEN M_社員.新店舗開始日 <= '" & aplngChangeMotoDateCopyTo & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END "
	        'JOIN(M_管理区分)
	        xSql = xSql & "  LEFT JOIN M_管理区分 WK_管理区分_1 "
	        xSql = xSql & "    ON WK_管理区分_1.企業CD = M_社員.企業CD "
	        xSql = xSql & "   AND WK_管理区分_1.管理区分CD = M_社員.管理区分 "
	        'JOIN(M_管理区分)
	        xSql = xSql & "  LEFT JOIN M_管理区分 WK_管理区分_2 "
	        xSql = xSql & "    ON WK_管理区分_2.企業CD = M_社員.企業CD "
	        xSql = xSql & "   AND WK_管理区分_2.管理区分CD = M_社員.管理区分2 "
	        'JOIN(M_管理区分)
	        xSql = xSql & "  LEFT JOIN M_管理区分 WK_管理区分_3 "
	        xSql = xSql & "    ON WK_管理区分_3.企業CD = M_社員.企業CD "
	        xSql = xSql & "   AND WK_管理区分_3.管理区分CD = M_社員.管理区分3 "
	        'JOIN(E_ｼﾌﾄ申請F)
	        xSql = xSql & "  LEFT JOIN (SELECT 企業CD,社員CD,年月日,MAX(理由) AS 理由 "
	        xSql = xSql & "               FROM E_ｼﾌﾄ申請F "
	        xSql = xSql & "              GROUP BY 企業CD,社員CD,年月日 "
	        xSql = xSql & "            ) E_ｼﾌﾄ申請F "
	        xSql = xSql & "    ON E_ｼﾌﾄ申請F.企業CD = M_社員.企業CD "
	        xSql = xSql & "   AND E_ｼﾌﾄ申請F.社員CD = M_社員.社員CD "
	        xSql = xSql & "   AND E_ｼﾌﾄ申請F.年月日 = '" & aplngChangeMotoDateCopyTo & "'"
	        'JOIN(E_ｼﾌﾄ申請ｺﾒﾝﾄF)
	        xSql = xSql & "  LEFT JOIN (SELECT 企業CD, 社員CD "
	        xSql = xSql & "               FROM E_ｼﾌﾄ申請ｺﾒﾝﾄF "
	        xSql = xSql & "              WHERE 指定範囲開始日 <= '" & aplngChangeMotoDateCopyTo & "'"
	        xSql = xSql & "                AND 指定範囲終了日 >= '" & aplngChangeMotoDateCopyTo & "'"
	        xSql = xSql & "              GROUP BY 企業CD, 社員CD "
	        xSql = xSql & "            )E_ｼﾌﾄ申請ｺﾒﾝﾄF  "
	        xSql = xSql & "    ON E_ｼﾌﾄ申請ｺﾒﾝﾄF.企業CD = M_社員.企業CD "
	        xSql = xSql & "   AND E_ｼﾌﾄ申請ｺﾒﾝﾄF.社員CD = M_社員.社員CD "
            'JOIN(M_ｼﾌﾄﾊﾟﾀｰﾝ)
            xSql = xSql & "  LEFT JOIN M_ｼﾌﾄﾊﾟﾀｰﾝ "
            xSql = xSql & "    ON M_ｼﾌﾄﾊﾟﾀｰﾝ.企業CD = M_社員.企業CD"
            xSql = xSql & "   AND M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD = M_社員.出勤ｼﾌﾄﾊﾟﾀｰﾝCD" & xYobi
            xSql = xSql & "   AND M_ｼﾌﾄﾊﾟﾀｰﾝ.表示制御区分 = 0 "
	        'WHERE
	        xSql = xSql & " WHERE M_社員.企業CD = " & aplngSelKigyoCd
            'TODO内部用社員CDに変更
	        xSql = xSql & "   AND M_社員.社員CD = " & aplngNaibuSyainCd
	        Select Case cfMkArraySearchData(xSql, xCount, xSakiMasterData, False)
		        Case SQL_NG
		        'DBｴﾗｰ
			        Call csOutputLogTxt(err.number, "afSubstituteWorkUpdate_CopyTo(update.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			        Call asMakeHtml_Error(99)
			        Exit Function
		        Case SQL_DATA_NONE
		        'ﾃﾞｰﾀ無し
			        Call asMakeHtml_Error(99)
			        Exit Function
	        End Select

	        '●●社員追加順を取得●●
	        xSql = ""
	        xSql = xSql & " SELECT MAX(社員追加順) + 1 AS 社員追加順 "
	        xSql = xSql & "   FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写 "
	        xSql = xSql & "  WHERE WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写.SESSIONID = '" & apstrSessionID & "'"
	        xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写.作成日時 = '" & apstrCreateDate & "'"
	        xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写.サーバー名 = '" & cfGetServerName() & "'"
	        xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写.複写ﾌﾗｸﾞ = 1"
	        Select Case cfGetSearchData(xSql, xTemp, False)
		        Case SQL_NG
		        'DBｴﾗｰ
			        Call csOutputLogTxt(err.number, "afSubstituteWorkUpdate_CopyTo(update.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			        Call asMakeHtml_Error(99)
			        Exit Function
		        Case SQL_DATA_NONE
		        'ﾃﾞｰﾀ無し
			        Call asMakeHtml_Error(99)
			        Exit Function
	        End Select
	        '社員追加順を設定
	        xSakiMasterData(CON_ADD_FLG,0) = xTemp
		Case SQL_SUCCESS
		'ﾃﾞｰﾀ有り⇒ﾜｰｸからﾃﾞｰﾀ取得
			'●●ﾏｽﾀﾃﾞｰﾀ取得●●
            'TODO内部用社員CDに変更
			If Not afGetMasterData_FromWorkTable(apstrSessionID, apstrCreateDate, aplngSelKigyoCd _
			                                     , aplngNaibuSyainCd, aplngChangeMotoDateCopyTo _
			                                     , aplngSelTenpoCd, aplngSelBusyoCd, false, xSakiMasterData) Then Exit Function
	End Select

'◆◆代替先ﾃﾞｰﾀを削除◆◆
    'TODO内部用社員CDに変更
	If Not afDeleteChangeData(apstrSessionId, apstrCreateDate, aplngSelKigyoCd, aplngNaibuSyainCd _
	                          , aplngChangeMotoDateCopyTo, aplngSelTenpoCd, aplngSelBusyoCd, true) Then Exit Function

'★★②代替先ﾃﾞｰﾀの登録★★

    'INSERT用の項目SQL
    xInsertSql = " INSERT INTO WE_ｼﾌﾄﾃﾞｰﾀ更新F_複写 ( "
    xInsertSql = xInsertSql & "   SESSIONID "
    xInsertSql = xInsertSql & " , 作成日時 "
    xInsertSql = xInsertSql & " , サーバー名 "
    xInsertSql = xInsertSql & " , 企業CD "
    xInsertSql = xInsertSql & " , 社員CD "
    xInsertSql = xInsertSql & " , 年月日 "
    xInsertSql = xInsertSql & " , 店舗CD "
    xInsertSql = xInsertSql & " , 部署CD "
    xInsertSql = xInsertSql & " , 勤務区分 "
    xInsertSql = xInsertSql & " , 出勤時間 "
    xInsertSql = xInsertSql & " , 退勤時間 "
    xInsertSql = xInsertSql & " , 労働時間 "
    xInsertSql = xInsertSql & " , 人件費 "
    xInsertSql = xInsertSql & " , 所属店舗CD "
    xInsertSql = xInsertSql & " , 所属店舗名称 "
    xInsertSql = xInsertSql & " , 所属部署CD "
    xInsertSql = xInsertSql & " , 所属部署名称 "
    xInsertSql = xInsertSql & " , 社員区分 "
    xInsertSql = xInsertSql & " , 氏名 "
    xInsertSql = xInsertSql & " , 生年月日ﾌﾗｸﾞ "
    xInsertSql = xInsertSql & " , ﾗﾝｸ "
    xInsertSql = xInsertSql & " , 評価 "
    xInsertSql = xInsertSql & " , 管理区分名称1 "
    xInsertSql = xInsertSql & " , 管理区分名称2 "
    xInsertSql = xInsertSql & " , 管理区分名称3 "
    xInsertSql = xInsertSql & " , ｺﾒﾝﾄ "
    xInsertSql = xInsertSql & " , ｺﾒﾝﾄﾌﾗｸﾞ "
    xInsertSql = xInsertSql & " , ｼﾌﾄ順 "
    xInsertSql = xInsertSql & " , 時間指定ﾌﾗｸﾞ "
    xInsertSql = xInsertSql & " , 労働時間ﾌﾗｸﾞ "
    xInsertSql = xInsertSql & " , 休憩時間ﾌﾗｸﾞ "
    xInsertSql = xInsertSql & " , 社員追加順 "
    xInsertSql = xInsertSql & " , 表示順 "
    xInsertSql = xInsertSql & " , 対象ﾌﾗｸﾞ "
    xInsertSql = xInsertSql & " , 複写元年月日 "
    xInsertSql = xInsertSql & " , 複写ﾌﾗｸﾞ "
    xInsertSql = xInsertSql & " , ｼﾌﾄﾊﾟﾀｰﾝ略称 "
    xInsertSql = xInsertSql & " , ｼﾌﾄﾊﾟﾀｰﾝCD "
    xInsertSql = xInsertSql & " )VALUES( "

    '◆◆代替先用のﾃﾞｰﾀを登録◆◆
    xSql = ""
    xSql = xSql & xInsertSql
    xSql = xSql & "   '" & apstrSessionID & "'"		'SESSIONID
    xSql = xSql & " , '" & apstrCreateDate & "'"	'作成日時
    xSql = xSql & " , '" & cfGetServerName() & "'"	'サーバー名
    xSql = xSql & " , "  & aplngSelKigyoCd			'企業CD
    'TODO内部用社員CDに変更
    xSql = xSql & " , "  & aplngNaibuSyainCd		'社員CD
    xSql = xSql & " , '" & aplngChangeMotoDateCopyTo & "'"	'年月日
    xSql = xSql & " , "  & xSakiMasterData(CON_TENPO_CD,0)	'店舗CD
    xSql = xSql & " , "  & xSakiMasterData(CON_BUSHO_CD,0)	'部署CD
	xSql = xSql & " , 2 "	'勤務区分
	xSql = xSql & " , '' "		'出勤時間
	xSql = xSql & " , '' "		'退勤時間
	xSql = xSql & " , 0 "	'労働時間
	xSql = xSql & " , 0 "	'人件費
    xSql = xSql & " , "  & xSakiMasterData(CON_M_TENPO_CD,0)			'所属店舗CD
    xSql = xSql & " , '" & xSakiMasterData(CON_M_TENPO_NM,0) & "'"		'所属店舗名称
    xSql = xSql & " , "  & xSakiMasterData(CON_M_BUSHO_CD,0)			'所属部署CD
    xSql = xSql & " , '" & xSakiMasterData(CON_M_BUSHO_NM,0) & "'"		'所属部署名称
    xSql = xSql & " , "  & xSakiMasterData(CON_SHAIN_KBN,0)				'社員区分
    xSql = xSql & " , '" & xSakiMasterData(CON_SHAIN_NM,0) & "'"		'氏名
    xSql = xSql & " , "  & xSakiMasterData(CON_BIRTHDAY,0)				'生年月日ﾌﾗｸﾞ
    xSql = xSql & " , "  & xSakiMasterData(CON_RANK,0)					'ﾗﾝｸ
    xSql = xSql & " , '" & xSakiMasterData(CON_HYOUKA,0) & "'"			'評価
    xSql = xSql & " , '" & xSakiMasterData(CON_KANRI_1,0) & "'"			'管理区分名称1
    xSql = xSql & " , '" & xSakiMasterData(CON_KANRI_2,0) & "'"			'管理区分名称2
    xSql = xSql & " , '" & xSakiMasterData(CON_KANRI_3,0) & "'"			'管理区分名称3
    xSql = xSql & " , '" & xSakiMasterData(CON_COMMENT,0) & "'"			'ｺﾒﾝﾄ
    xSql = xSql & " , "  & xSakiMasterData(CON_COMMENT_FLG,0)			'ｺﾒﾝﾄﾌﾗｸﾞ
    xSql = xSql & " , 0 "   'ｼﾌﾄ順
    xSql = xSql & " , 0 "	'時間指定ﾌﾗｸﾞ
    xSql = xSql & " , 0 "	'労働時間ﾌﾗｸﾞ
    xSql = xSql & " , 0 "	'休憩時間ﾌﾗｸﾞ
    xSql = xSql & " , "  & xSakiMasterData(CON_ADD_FLG,0)	'社員追加順
    xSql = xSql & " , 1 "	'表示順
    xSql = xSql & " , 1 "	'対象ﾌﾗｸﾞ
    xSql = xSql & " , '" & aplngChangeMotoDate & "'"	                '複写元年月日
    xSql = xSql & " , 1"                                                '複写ﾌﾗｸﾞ
    xSql = xSql & " , '" & xSakiMasterData(CON_PATTERN_NM,0) & "'"		'ｼﾌﾄﾊﾟﾀｰﾝ略称
    xSql = xSql & " , 0"                                                'ｼﾌﾄﾊﾟﾀｰﾝCD
    xSql = xSql & " ) "
    'SQL実行
    objConn.EXECUTE xSql,xCount
    If err <> 0 Then
        'ｴﾗｰ
        Call csOutputLogTxt(err.number, "afSubstituteWorkUpdate_CopyTo(update.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
        Call asMakeHtml_Error(99)
        Exit Function
	End If

	afSubstituteWorkUpdate_CopyTo = True

End Function
%>


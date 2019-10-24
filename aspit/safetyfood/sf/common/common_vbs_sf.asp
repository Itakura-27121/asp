<!-- Rev 17.11.27 common_vbs.asp_sf -->
<%
'************************************************************************
'*  ファイル名  : common_vbs_sf.asp
'*  機能概要    : sf共通処理
'*  備考        :
'*  更新履歴    : Rev 17.10.5  新規作成 by 松尾
'*              : Rev 17.11.27 No.17_034 PHPログオン対応 by 吉村
'************************************************************************
Response.Charset = "Shift_JIS"

agstrLogName = SESSION("PROCID")

Function cfSessionCheck_sf()
'************************************************************************
'*  関数名      : Function afSessionCheck_sf
'*  機能概要    : 新システム向けセッションチェック（sf専用）
'*  引数        : 無し
'*  戻り値      : True:チェックOK、False:チェックNG
'*  備考        : cfSessionCheck_t(Rev 16.9.6)をコピー・改変
'*  更新履歴    : Rev 17.10.5  新規作成 by 松尾
'*              : Rev 17.11.27 No.17_034 PHPログオン対応 by 吉村
'************************************************************************
    
    'セッションチェック処理
    cfSessionCheck_sf = cfValidateSessionForMenuless()
    
    'リダイレクト処理を行う
    If Not cfSessionCheck_sf Then
        Response.Redirect (LOAD_MAPPATH & "/food/common/errorselect.asp?errorCd=5")
        Exit Function
    End If
    
    If Not cfEqDeviceType(G_CON_DEVICE_PC) Then
        'デバイス対応チェック
        If agstrMultiDeviceFlag <> "1" Then
            'vbs_multidevice.aspを未INCLUDE → "この端末ではご利用できません。"画面にリダイレクト
            Response.Redirect (LOAD_MAPPATH & "/food/common/errorselect.asp?errorCd=4")
            cfSessionCheck_sf = False
            Exit Function
        End If
    End If
    
End Function

Function cfSessionCheck_sf_Select()
'************************************************************************
'*  関数名      : Function cfSessionCheck_sf_Select()
'*  機能概要    : 新システム向けセッションチェック(SelectBox用)（sf専用）
'*  引数        : 無し
'*  戻り値      : True:チェックOK、False:チェックNG
'*  備考        : cfSessionCheck_t_Select(Rev 12.1.16)をコピー・改変
'*  更新履歴    : Rev 17.10.5  新規作成 by 松尾
'*              : Rev 17.11.27 No.17_034 PHPログオン対応 by 吉村
'************************************************************************
	
	cfSessionCheck_sf_Select = cfSessionCheck_sf
	
End Function

function cfSessionSet_sf()
'************************************************************************
'*  関数名      : function cfSessionSet_sf()
'*  機能概要    : セッションの値設定&ログインチェック（sf専用）
'*  引数        : 無し
'*  戻り値      : True 成功, False 失敗
'*  備考        : cfSessionSetをコピー・改変
'*  更新履歴    : Rev 17.10.5 新規作成 by 松尾
'************************************************************************

	cfSessionSet_sf = false
	
	'ログインチェック
	if cfLoginChk = false then
		Response.Redirect ("../../../food/common/errorselect.asp?errorCd=5")
		exit function
	end if
	
	cfSessionSet_sf = true
End function


Function afInsert_AccessLog(vGamenmei,vSousashubetsu,vBikou)
'************************************************************************
'*  関数名      : Function afInsert_AccessLog
'*  機能概要    : 
'*  引数        : vGamenmei：画面名
'*                vSousashubetsu：操作種別
'*                vBikou：備考
'*  戻り値      : True:チェックOK、False:チェックNG
'*  備考        : 
'*  更新履歴    : Rev 17.11.13 新規作成 by 矢俣
'************************************************************************
Dim xSql
Dim xParameterList
Dim xDBResult

    afInsert_AccessLog = False

    If Trim(Session("Admin_ComType")) <> CON_ASPIT and Trim(Session("ComType")) <> CON_ASPIT Then
    '管理者以外の場合
        Set xParameterList = New ParameterList
	    xSql = ""
	    xSql = xSql & "INSERT INTO L_アクセスログ"
	    xSql = xSql & "     ( 出力日時"
	    xSql = xSql & "     , 仕入先CD"
	    xSql = xSql & "     , 社員番号"
	    xSql = xSql & "     , 画面名"
	    xSql = xSql & "     , 操作種別"
	    xSql = xSql & "     , 備考"
	    xSql = xSql & "     ) "
	    xSql = xSql & "     VALUES( "
        xSql = xSql & "       ?"
        Call xParameterList.AddVarchar(cfSetDatetime(), 19)                    '出力日時, varchar(8)
        xSql = xSql & "     , ?"
        Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8,0)               '仕入先CD, varchar(8)
	    xSql = xSql & "     , ?"
        Call xParameterList.AddVarchar(Trim(CStr(Session("SSOLogonID"))), 8)   '社員番号, varchar(8)
	    xSql = xSql & "     , ?"
        Call xParameterList.AddVarchar(vGamenmei, 50)                          '画面名, varchar(50)
	    xSql = xSql & "     , ?"
        Call xParameterList.AddVarchar(vSousashubetsu, 30)                     '操作種別, varchar(30)
	    xSql = xSql & "     , ?"
        Call xParameterList.AddVarchar(vBikou, 50)                             '備考, varchar(50)
	    xSql = xSql & ")"
	    'SQL実行
        Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsert_AccessLog(common_vbs_sf.asp)")
        Select Case xDBResult.Code
	    	Case SQL_NG
	    		agintDefault_ErrCd = 99
                Set xParameterList = Nothing
	    		Exit Function
        End Select
        Set xParameterList = Nothing
    End If

    afInsert_AccessLog = True

End Function
%>

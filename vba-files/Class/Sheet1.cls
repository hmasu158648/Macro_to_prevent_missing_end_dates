VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sheet1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit

'============================================================
' 一覧シートのイベント
'============================================================

'============================================================
' 【セル選択時の処理】 Worksheet_SelectionChange
'============================================================
' 機能:
'   一覧シートでセルを選択した時に、未完了作業がある場合は
'   その作業行以外への移動を制限します
'
' 制限内容:
'   未完了作業の行がある場合、その行内でのみ移動可能
'   他の行に移動しようとすると終了日欄（E列）に戻されます
'============================================================
Private Sub Worksheet_SelectionChange(ByVal Target As Range)
    On Error GoTo ErrorHandler
    
    'ユーザー名を取得・確認
    If Not ValidateAndGetUserName() Then Exit Sub
    
    'データがあるかチェック
    If Not HasValidData() Then Exit Sub
    
    '未完了作業を更新
    Call UpdateUnfinishedWorkInfo
    
    '行移動制限を適用
    Call EnforceRowMovementRestriction(Target)
    
    '選択セル位置を記録（シート間移動時の戻り先用）
    g_LastIchiranCell = Target.Address

    Exit Sub
    
ErrorHandler:
    Application.EnableEvents = True
End Sub

'============================================================
' 【ユーザー名の取得と検証】 ValidateAndGetUserName
'============================================================
' 機能:
'   Office 365サインインユーザー名を取得し、有効性を検証する
'
' 引数:
'   なし
'
' 戻り値:
'   True  - ユーザー名の取得に成功
'   False - ユーザー名の取得に失敗（エラーメッセージ表示済み）
'
' 処理の流れ:
'   1. グローバル変数g_UserNameが空の場合のみ、レジストリから取得を試行
'   2. GetUserNameFromRegistry関数を呼び出してOffice 365ユーザー名を取得
'   3. 取得に失敗した場合（空文字の場合）:
'      - エラーメッセージ「ユーザー名を取得できませんでした」を表示
'      - Falseを返して処理を中断
'   4. 取得に成功した場合:
'      - Trueを返して後続処理を継続
'
' グローバル変数への影響:
'   g_UserName - Office 365ユーザー名を設定（未設定の場合のみ）
'
' エラー処理:
'   ユーザー名が取得できない場合は即座にFalseを返し、
'   Worksheet_SelectionChangeの処理を中断させる
'
' 用途:
'   未完了作業の検索時に現在のユーザーを特定するため
'============================================================
Private Function ValidateAndGetUserName() As Boolean
    'デフォルトはFalse（失敗）
    ValidateAndGetUserName = False
    
    'サインインユーザー名を取得（未取得の場合のみ）
    If g_UserName = "" Then
        g_UserName = GetUserNameFromRegistry()
    End If
    
    'ユーザー名が取得できない場合はエラーメッセージを表示して終了
    If g_UserName = "" Then
        MsgBox "ユーザー名を取得できませんでした", vbCritical
        Exit Function
    End If
    
    '取得成功
    ValidateAndGetUserName = True
End Function

'============================================================
' 【データの有無をチェック】 HasValidData
'============================================================
' 機能:
'   一覧シートにデータ行があるかチェックします
'
' 戻り値:
'   True - データあり、3行目以降にデータが存在
'   False - データなし（ヘッダーだけ）
'============================================================
Private Function HasValidData() As Boolean
    Dim lastRow As Long
    
    'デフォルトはFalse（データなし）
    HasValidData = False
    
    'データ範囲の最終行を取得（B列基準）
    lastRow = Me.Cells(Me.Rows.Count, "B").End(xlUp).Row
    
    'データが3行未満（ヘッダーのみ）の場合は終了
    If lastRow < 3 Then Exit Function
    
    '有効なデータあり
    HasValidData = True
End Function

'============================================================
' 【未完了作業を更新】 UpdateUnfinishedWorkInfo
'============================================================
' 機能:
'   現在のユーザーの未完了作業を探して、グローバル変数に保存します
'   （開始日あり、終了日なしの作業を検索）
'============================================================
Private Sub UpdateUnfinishedWorkInfo()
    Dim lockRow As Long
    
    '未完了の作業行を検索
    lockRow = FindUnfinishedWorkRow(g_UserName)
    
    'グローバル変数に未完了作業情報を保存
    g_LockRow = lockRow
    If lockRow > 0 Then
        '未完了作業がある場合、B列（シート名）の値を保存
        g_LockRowBValue = Me.Cells(lockRow, "B").Value
    Else
        '未完了作業がない場合は空文字を設定
        g_LockRowBValue = ""
    End If
End Sub

'============================================================
' 【行移動制限】 EnforceRowMovementRestriction
'============================================================
' 機能:
'   未完了作業がある場合、その作業行以外への移動をブロックし、
'   終了日欄へ移動します
'
' 動作:
'   未完了作業の行以外に移動しようとした場合、
'   警告メッセージを表示して終了日欄（E列）へ戻します
'============================================================
Private Sub EnforceRowMovementRestriction(ByVal Target As Range)
    Dim currentRow As Long
    
    '未完了作業がない場合は制限なし
    If g_LockRow = 0 Then Exit Sub
    
    '現在選択されている行番号を取得
    currentRow = Target.Row
    
    '制限対象行以外の行に移動しようとした場合
    If currentRow <> g_LockRow Then
        '警告メッセージを表示
        MsgBox "「一覧」シートの作業の終了日を入力してください" & vbCrLf & _
               "対象行: " & g_LockRow & " (担当者: " & g_UserName & ")" & vbCrLf & _
               "この作業の終了日を入力するまで、他の行やシートへの移動はできません。", _
               vbExclamation, "「一覧」シートの終了日時記入漏れ防止"
        
        '強制的に作業中の行のE列（終了日）に戻す
        Application.EnableEvents = False  'イベントを一時的に無効化（無限ループ防止）
        Me.Activate
        Me.Cells(g_LockRow, "E").Select   '終了日セルを選択
        Application.EnableEvents = True   'イベントを再有効化
        g_MessageAlreadyShown = True 'メッセージ分岐用グローバル変数を設定
    End If
        
End Sub

'============================================================
' 【未完了の作業行を検索】 FindUnfinishedWorkRow
'============================================================
' 機能:
'   指定された担当者の未完了作業行（開始日あり、終了日なし）を
'   一覧シートから検索し、行番号を返す
'
' 引数:
'   userName - 検索対象の担当者名
'
' 戻り値:
'   見つかった場合 - 未完了作業の行番号
'   見つからない場合 - 0
'
' 検索条件:
'   - C列（担当者列）が指定されたユーザー名と一致（空白削除後）
'   - D列（開始日）に値あり
'   - E列（終了日）が空白
'
' 注意:
'   - 最初の1件のみを返す（複数の未完了作業があっても最初のものだけ）
'   - データ開始行は3行目から（ヘッダーは1-2行目）
'============================================================
Private Function FindUnfinishedWorkRow(ByVal userName As String) As Long
    Dim lastRow As Long
    Dim i As Long
    Dim tantousha As String
    Dim kaishiDate As Variant
    Dim shuryouDate As Variant
    
    'データ範囲の最終行を取得（B列基準）
    lastRow = Me.Cells(Me.Rows.Count, "B").End(xlUp).Row
    'デフォルト値を0（未完了作業なし）に設定
    FindUnfinishedWorkRow = 0
    
    '各行をチェック（データ開始行3から最終行まで）
    For i = 3 To lastRow
        '担当者名を取得し、全ての空白を削除
        tantousha = Trim(Replace(Replace(Me.Cells(i, "C").Value, " ", ""), "　", ""))
        '開始日と終了日を取得
        kaishiDate = Me.Cells(i, "D").Value   'D列：開始日
        shuryouDate = Me.Cells(i, "E").Value  'E列：終了日
        
        '条件: 担当者が一致 AND 開始日あり AND 終了日なし
        If tantousha = userName And kaishiDate <> "" And shuryouDate = "" Then
            '未完了作業を発見したら行番号を返して終了
            FindUnfinishedWorkRow = i
            Exit Function  '最初の1件のみを対象とする
        End If
    Next i
End Function


'============================================================
' 【シート移動時の制限処理】 Worksheet_Deactivate
'============================================================
' 機能:
'   一覧シートから他のシートへ移動する際、未完了作業がある場合に
'   移動先シートの担当者を確認し、自分以外の担当者シートへの移動を制限
'
' トリガー:
'   一覧シートが非アクティブになる直前（他のシートへ移動しようとする時）
'
' 移動許可条件:
'   - 未完了作業がない
'   - 移動先が作業対象シート（g_LockRowBValue）で、かつ自分の担当シート
'
' 移動ブロック条件:
'   - 移動先が担当者未入力シート
'   - 移動先が他の担当者のシート（自分の名前が含まれない）
'
' 動作:
'   ブロック時は一覧シートの未完了作業行の終了日欄（E列）へ戻す
'
' 注意:
'   - DoEventsで画面更新を待ってから移動先シート名を取得
'   - ThisWorkbookのWorkbook_SheetActivateと並行して動作
'============================================================
Private Sub Worksheet_Deactivate()
    Dim activeSheetName As String
    Dim targetD1 As String
    Dim shouldBlock As Boolean
    
    On Error GoTo ErrorHandler
    
    '未完了の作業行がない場合は何もしない
    If g_LockRow = 0 Then Exit Sub
    
    '移動先シート名を取得（DoEventsで画面更新を待つ）
    DoEvents
    activeSheetName = Application.ActiveSheet.Name
    
    '一覧シート以外に移動した場合のみチェック
    If activeSheetName <> Me.Name Then
        '移動先シートのD1セル値を取得（担当者情報が格納されている）
        targetD1 = GetCleanedD1Value(activeSheetName)
        
        'B列の値（シート名）と移動先シート名が同じ場合、担当者が自分なら移動を許可
        If activeSheetName = g_LockRowBValue Then
            If ContainsUserName(targetD1, g_UserName) Then
                Exit Sub  '自分のシートなので移動許可
            End If
        End If
        
        'ブロック判定フラグの初期化
        shouldBlock = False
        
        '担当者未入力シートへの移動はブロック
        If IsTantoushaUninput(targetD1) Then
            shouldBlock = True
        '他の担当者のシートへの移動もブロック
        ElseIf HasTantoushaInfo(targetD1) And Not ContainsUserName(targetD1, g_UserName) Then
            shouldBlock = True
        End If
        
        '移動をブロックする場合
        If shouldBlock Then
            '一覧シートの未完了作業行の終了日欄に戻す
            Call NavigateToLockRowEndDate
            Exit Sub
        End If
    End If
    
    Exit Sub
    
ErrorHandler:
    'エラー発生時はイベントを再有効化して終了
    Application.EnableEvents = True
End Sub







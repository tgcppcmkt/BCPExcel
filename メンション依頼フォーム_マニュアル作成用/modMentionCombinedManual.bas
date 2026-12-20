Attribute VB_Name = "modMentionCombinedManual"
Option Explicit

' メンション依頼　依頼フォーム・集計用Excel・作業用Excel 操作マニュアル
' Windows版PowerPoint用。日本語環境のVBE向けにCP932・CRLFで保存。
' 1. 空の .pptm で Alt+F11 → ファイル → ファイルのインポート からこの .bas を選ぶ。
' 2. Alt+F8 → CreateCombinedManual を実行。新しい資料が開く。元の .pptm は開いたままにする。
' 3. 新しい資料で画像枠の外周を1つ選び、Alt+F8 → InsertCombinedPicture で画像を選ぶ。
'    一覧にない場合は、マクロの保存先を「開いているすべてのプレゼンテーション」にする。
'    強調枠は別の図形。切り取り範囲が見本と異なる場合は位置を調整する。
' 4. 作成した資料を .pptx で保存。マクロを再利用する場合は元の .pptm も保存する。
' 参照用のPDFや画像ファイルがなくても生成可能。自動保存・自動実行は行わない。

Private Const PAGE_COUNT As Long = 22
Private Const SLOT_TAG As String = "MENTION_COMBINED_SLOT"
Private Const JP_FONT As String = "Meiryo"

' 座標はポイント単位。色定数はVBAの &HBBGGRR 形式。
Private Const INK As Long = &H3F2328
Private Const BODY As Long = &H6A4F54
Private Const MUTED As Long = &H806D71
Private Const DIVIDER As Long = &HE9DDE0
Private Const PURPLE As Long = &HA94065
Private Const TEAL As Long = &H5B6714
Private Const ORANGE As Long = &H16419B
Private Const HIGHLIGHT As Long = &H3E63DC

Public Sub CreateCombinedManual()
    Dim book As Presentation, pg As Slide
    Dim n As Long

    On Error GoTo Failed
    Set book = Application.Presentations.Add(msoTrue)
    With book.PageSetup
        .SlideWidth = 960
        .SlideHeight = 540
    End With

    ' リンク先のSlideIDを確定してから、各ページの内容を作成する。
    For n = 1 To PAGE_COUNT
        Set pg = book.Slides.Add(n, ppLayoutBlank)
        pg.Name = "MentionManual_" & Format$(n, "00")
        pg.DisplayMasterShapes = msoFalse
        pg.FollowMasterBackground = msoFalse
        With pg.Background.Fill
            .Solid
            .ForeColor.RGB = vbWhite
        End With
    Next n

    For n = 1 To PAGE_COUNT
        Set pg = book.Slides(n)
        Select Case n
            Case 1: DrawPage01 pg, book
            Case 2: DrawPage02 pg, book
            Case 3: DrawPage03 pg, book
            Case 4: DrawPage04 pg, book
            Case 5: DrawPage05 pg, book
            Case 6: DrawPage06 pg, book
            Case 7: DrawPage07 pg, book
            Case 8: DrawPage08 pg, book
            Case 9: DrawPage09 pg, book
            Case 10: DrawPage10 pg, book
            Case 11: DrawPage11 pg, book
            Case 12: DrawPage12 pg, book
            Case 13: DrawPage13 pg, book
            Case 14: DrawPage14 pg, book
            Case 15: DrawPage15 pg, book
            Case 16: DrawPage16 pg, book
            Case 17: DrawPage17 pg, book
            Case 18: DrawPage18 pg, book
            Case 19: DrawPage19 pg, book
            Case 20: DrawPage20 pg, book
            Case 21: DrawPage21 pg, book
            Case 22: DrawPage22 pg, book
        End Select
    Next n
    book.Windows(1).View.GotoSlide 1
    Exit Sub
Failed:
    MsgBox "マニュアル作成中にエラーが発生しました。" & vbCrLf & Err.Description, vbExclamation
End Sub

' 画像は選択した枠にだけ埋め込む。キャンセルや読込エラーなら元の枠を残す。
Public Sub InsertCombinedPicture()
    Dim sel As Selection, slot As Shape, pic As Shape, pg As Slide
    Dim fileName As String, reason As String, moves As Long

    On Error GoTo Failed
    If Application.Windows.Count = 0 Then GoTo SelectFrame
    Set sel = Application.ActiveWindow.Selection
    If sel.Type <> ppSelectionShapes Then GoTo SelectFrame
    If sel.ShapeRange.Count <> 1 Then GoTo SelectFrame
    Set slot = sel.ShapeRange(1)
    If slot.Tags.Item(SLOT_TAG) <> "1" Then GoTo SelectFrame
    Set pg = slot.Parent

    With Application.FileDialog(msoFileDialogFilePicker)
        .Title = "画像を選択　" & slot.Name
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "画像", "*.png;*.jpg;*.jpeg;*.bmp"
        If .Show <> -1 Then Exit Sub
        fileName = .SelectedItems(1)
    End With

    Set pic = pg.Shapes.AddPicture(fileName, msoFalse, msoTrue, slot.Left, slot.Top, -1, -1)
    pic.LockAspectRatio = msoTrue
    If pic.Width / pic.Height > slot.Width / slot.Height Then
        pic.Width = slot.Width
    Else
        pic.Height = slot.Height
    End If
    pic.Left = slot.Left + (slot.Width - pic.Width) / 2
    pic.Top = slot.Top + (slot.Height - pic.Height) / 2
    pic.AlternativeText = slot.AlternativeText

    ' 強調枠や矢印を隠さないよう、画像を元の枠のすぐ上へ移動する。
    moves = pic.ZOrderPosition - slot.ZOrderPosition - 1
    Do While moves > 0
        pic.ZOrder msoSendBackward
        moves = moves - 1
    Loop
    slot.Delete
    Exit Sub
SelectFrame:
    MsgBox "このマニュアルの画像枠を1つ選択してください。", vbInformation
    Exit Sub
Failed:
    reason = Err.Description
    On Error Resume Next
    If Not pic Is Nothing Then pic.Delete
    On Error GoTo 0
    MsgBox "画像を挿入できませんでした。" & vbCrLf & reason, vbExclamation
End Sub

Private Sub StyleText(ByVal sh As Shape, ByVal caption As String, ByVal pt As Single, _
                      ByVal colorValue As Long, ByVal strong As Boolean, _
                      ByVal alignment As PpParagraphAlignment, ByVal face As String)
    With sh.TextFrame
        .AutoSize = ppAutoSizeNone
        .WordWrap = msoFalse
        .MarginLeft = 0
        .MarginRight = 0
        .MarginTop = 0
        .MarginBottom = 0
        .VerticalAnchor = msoAnchorMiddle
        With .TextRange
            .Text = caption
            With .Font
                .Name = face
                .NameFarEast = JP_FONT
                .Size = pt
                .Bold = IIf(strong, msoTrue, msoFalse)
                .Color.RGB = colorValue
            End With
            With .ParagraphFormat
                .Bullet.Visible = msoFalse
                .Alignment = alignment
                .SpaceBefore = 0
                .SpaceAfter = 0
                .LineRuleWithin = msoTrue
                .SpaceWithin = 1
            End With
        End With
    End With
End Sub

Private Sub PutText(ByVal pg As Slide, ByVal caption As String, ByVal x As Single, ByVal y As Single, _
                    ByVal w As Single, ByVal h As Single, ByVal pt As Single, _
                    Optional ByVal colorValue As Long = BODY, Optional ByVal strong As Boolean = False, _
                    Optional ByVal alignment As PpParagraphAlignment = ppAlignLeft, _
                    Optional ByVal face As String = JP_FONT)
    Dim sh As Shape
    Set sh = pg.Shapes.AddTextbox(msoTextOrientationHorizontal, x, y, w, h)
    sh.Fill.Visible = msoFalse
    sh.Line.Visible = msoFalse
    StyleText sh, caption, pt, colorValue, strong, alignment, face
End Sub

Private Function SolidShape(ByVal pg As Slide, ByVal kind As MsoAutoShapeType, _
                            ByVal x As Single, ByVal y As Single, ByVal w As Single, _
                            ByVal h As Single, ByVal colorValue As Long) As Shape
    Dim sh As Shape
    Set sh = pg.Shapes.AddShape(kind, x, y, w, h)
    sh.Fill.Solid
    sh.Fill.ForeColor.RGB = colorValue
    sh.Line.Visible = msoFalse
    sh.Shadow.Visible = msoFalse
    Set SolidShape = sh
End Function

Private Sub Panel(ByVal pg As Slide, ByVal kind As MsoAutoShapeType, ByVal x As Single, ByVal y As Single, _
                  ByVal w As Single, ByVal h As Single, ByVal fillColor As Long, _
                  Optional ByVal stroke As Long = -1, Optional ByVal thickness As Single = 1, _
                  Optional ByVal shadowed As Boolean = False)
    Dim sh As Shape
    Set sh = SolidShape(pg, kind, x, y, w, h, IIf(fillColor = -1, vbWhite, fillColor))
    If fillColor = -1 Then sh.Fill.Visible = msoFalse
    If stroke <> -1 Then
        sh.Line.Visible = msoTrue
        sh.Line.ForeColor.RGB = stroke
        sh.Line.Weight = thickness
    End If
    If shadowed Then
        With sh.Shadow
            .Visible = msoTrue
            .ForeColor.RGB = RGB(57, 38, 95)
            .OffsetX = 0
            .OffsetY = 3
            .Blur = 10
            .Transparency = 0.88
        End With
    End If
End Sub

Private Sub Rule(ByVal pg As Slide, ByVal x As Single, ByVal y As Single, _
                 ByVal dx As Single, ByVal dy As Single, Optional ByVal colorValue As Long = DIVIDER, _
                 Optional ByVal thickness As Single = 1)
    Dim sh As Shape
    Set sh = pg.Shapes.AddLine(x, y, x + dx, y + dy)
    sh.Line.ForeColor.RGB = colorValue
    sh.Line.Weight = thickness
End Sub

Private Sub PhotoSlot(ByVal pg As Slide, ByVal caption As String, ByVal x As Single, _
                      ByVal y As Single, ByVal w As Single, ByVal h As Single, _
                      ByVal pt As Single, Optional ByVal insetLeft As Single = 0, _
                      Optional ByVal insetTop As Single = 0)
    Dim sh As Shape
    Set sh = SolidShape(pg, msoShapeRectangle, x, y, w, h, RGB(248, 246, 253))
    sh.Name = "画像枠 " & caption
    sh.Tags.Add SLOT_TAG, "1"
    sh.AlternativeText = caption
    With sh.Line
        .Visible = msoTrue
        .ForeColor.RGB = RGB(154, 136, 192)
        .Weight = 1
        .DashStyle = msoLineDash
    End With
    StyleText sh, caption, pt, PURPLE, True, ppAlignCenter, JP_FONT
    sh.TextFrame.MarginLeft = insetLeft
    sh.TextFrame.MarginTop = insetTop
End Sub

Private Sub MarkBox(ByVal pg As Slide, ByVal x As Single, ByVal y As Single, _
                    ByVal w As Single, ByVal h As Single, ByVal stroke As Long, _
                    ByVal thickness As Single, ByVal corner As Single)
    Dim sh As Shape
    Set sh = pg.Shapes.AddShape(msoShapeRoundedRectangle, x, y, w, h)
    sh.Fill.Visible = msoFalse
    sh.Shadow.Visible = msoFalse
    sh.Adjustments.Item(1) = corner
    sh.Line.Visible = msoTrue
    sh.Line.Weight = thickness
    sh.Line.ForeColor.RGB = stroke
End Sub

Private Sub SpeakerNotes(ByVal pg As Slide, ByVal message As String)
    Dim sh As Shape
    For Each sh In pg.NotesPage.Shapes
        If sh.Type = msoPlaceholder Then
            If sh.PlaceholderFormat.Type = ppPlaceholderBody Then
                sh.TextFrame.TextRange.Text = message
                Exit Sub
            End If
        End If
    Next sh
End Sub

' 目次と各ページの共通ナビゲーション
Private Sub JumpArea(ByVal pg As Slide, ByVal dest As Slide, ByVal x As Single, _
                     ByVal y As Single, ByVal w As Single, ByVal h As Single)
    Dim sh As Shape
    Set sh = SolidShape(pg, msoShapeRectangle, x, y, w, h, vbWhite)
    sh.Name = "移動先 " & dest.Name & "_" & CStr(sh.Id)
    sh.Fill.Transparency = 1
    With sh.ActionSettings(ppMouseClick)
        .Action = ppActionHyperlink
        .Hyperlink.Address = vbNullString
        .Hyperlink.SubAddress = CStr(dest.SlideID) & "," & CStr(dest.SlideIndex) & "," & dest.Name
    End With
End Sub

Private Sub DrawPage01(ByVal pg As Slide, ByVal book As Presentation)
    Panel pg, msoShapeRectangle, 0, 0, 960, 6.75, PURPLE, -1, 0.8
    PutText pg, "メンション依頼フォームの見方", 48, 23.25, 847.5, 46.5, 30.75, INK, True, ppAlignLeft
    Panel pg, msoShapeOval, 49.5, 91.5, 27, 27, PURPLE, -1, 0.8
    PutText pg, "1", 49.5, 91.5, 27, 27, 15, vbWhite, True, ppAlignCenter
    PutText pg, "依頼内容を入力する", 86.25, 89.25, 352.5, 31.5, 18.75, PURPLE, True, ppAlignLeft
    PutText pg, "上のピンクの欄に組織・CA名やメールメモなどを入力し、出社状況とタイプを選びます。", 86.25, 125.25, 817.5, 27, 15.75, INK, False, ppAlignLeft
    Panel pg, msoShapeRectangle, 59.57, 164.67, 2.25, 32.25, PURPLE, -1, 0.8
    Panel pg, msoShapeRectangle, 121.5, 379.5, 2.25, 28.5, RGB(22, 101, 154), -1, 0.8
    Panel pg, msoShapeRectangle, 835.5, 378.75, 2.25, 29.25, RGB(0, 107, 92), -1, 0.8
    Panel pg, msoShapeOval, 48.75, 413.25, 27, 27, RGB(22, 101, 154), -1, 0.8
    PutText pg, "2", 48.75, 413.25, 27, 27, 15, vbWhite, True, ppAlignCenter
    PutText pg, "拠点と依頼者を確認する", 85.5, 411, 352.5, 31.5, 18.75, RGB(22, 101, 154), True, ppAlignLeft
    PutText pg, "左下の「拠点」と「依頼者」は自動で表示されます。" & vbCr & "自分の拠点とアカウントが正しいか確認します。", 85.5, 449.25, 472.5, 48.75, 15, INK, False, ppAlignLeft
    Panel pg, msoShapeOval, 577.5, 413.25, 27, 27, RGB(0, 107, 92), -1, 0.8
    PutText pg, "3", 577.5, 413.25, 27, 27, 15, vbWhite, True, ppAlignCenter
    PutText pg, "右下の［送信］を押す", 614.25, 411, 352.5, 31.5, 18.75, RGB(0, 107, 92), True, ppAlignLeft
    PutText pg, "確認画面で依頼内容を見直し、" & vbCr & "問題がなければ［はい］で送信します。", 614.25, 449.25, 337.5, 48.75, 15, INK, False, ppAlignLeft
    PutText pg, "画面は再現例です。氏名・組織名は架空です。", 48.75, 510.75, 825, 19.5, 10.5, MUTED, False, ppAlignLeft
    PutText pg, "01   /   22", 819, 508.5, 93.75, 21, 11.25, BODY, True, ppAlignRight
    PhotoSlot pg, "依頼フォーム全体", 61.2, 196.92, 838.08, 184.38, 16
    Panel pg, msoShapeRectangle, 60.75, 196.92, 838.53, 127.83, -1, PURPLE, 1.8
    Panel pg, msoShapeRectangle, 64.5, 333.75, 378.75, 45.75, -1, RGB(22, 101, 154), 1.8
    Panel pg, msoShapeRectangle, 780, 339.75, 114, 39, -1, RGB(0, 107, 92), 1.8
End Sub

Private Sub DrawPage02(ByVal pg As Slide, ByVal book As Presentation)
    pg.Background.Fill.ForeColor.RGB = RGB(244, 242, 250)
    Panel pg, msoShapeRectangle, 0, 0, 320, 7.2, PURPLE, -1, 0.8
    Panel pg, msoShapeRectangle, 320, 0, 320, 7.2, RGB(22, 101, 154), -1, 0.8
    Panel pg, msoShapeRectangle, 640, 0, 320, 7.2, RGB(8, 108, 93), -1, 0.8
    PutText pg, "操作マニュアル", 51.84, 25.92, 554.4, 29.52, 16, PURPLE, True, ppAlignLeft
    PutText pg, "メンション依頼・集計・対応", 46.08, 61.2, 869.76, 65.52, 40, INK, True, ppAlignLeft
    PutText pg, "依頼を送信してから、担当者が対応を終えるまで", 52.56, 134.64, 853.2, 33.12, 18.2, BODY, False, ppAlignLeft
    Panel pg, msoShapeRectangle, 49.68, 185.04, 861.12, 208.08, vbWhite, DIVIDER, 0.8
    PutText pg, "画面は再現例です。データは架空です。", 51.84, 393.84, 858.24, 19.44, 10.1, MUTED, False, ppAlignRight
    Rule pg, 52.56, 431.28, 262.8, 0, PURPLE, 1
    PutText pg, "P.03", 52.56, 444.96, 46.8, 30.96, 14.5, PURPLE, True, ppAlignLeft
    PutText pg, "依頼フォーム", 105.84, 442.08, 215.28, 34.56, 18.3, INK, True, ppAlignLeft
    PutText pg, "宛先と依頼内容を入力して送信", 52.56, 485.28, 279.36, 26.64, 13.7, BODY, False, ppAlignLeft
    Rule pg, 349.2, 431.28, 262.8, 0, RGB(22, 101, 154), 1
    PutText pg, "P.12", 349.2, 444.96, 46.8, 30.96, 14.5, RGB(22, 101, 154), True, ppAlignLeft
    PutText pg, "集計用Excel", 402.48, 442.08, 215.28, 34.56, 18.3, INK, True, ppAlignLeft
    PutText pg, "依頼を取り込み、日次ログを保存", 349.2, 485.28, 279.36, 26.64, 13.7, BODY, False, ppAlignLeft
    Rule pg, 645.84, 431.28, 262.8, 0, RGB(8, 108, 93), 1
    PutText pg, "P.15", 645.84, 444.96, 46.8, 30.96, 14.5, RGB(8, 108, 93), True, ppAlignLeft
    PutText pg, "作業用Excel", 699.12, 442.08, 215.28, 34.56, 18.3, INK, True, ppAlignLeft
    PutText pg, "担当する依頼を選んで完了を記録", 645.84, 485.28, 279.36, 26.64, 13.7, BODY, False, ppAlignLeft
    PutText pg, "02   /   22", 819, 30, 93.75, 21, 11.25, BODY, True, ppAlignRight
    PhotoSlot pg, "依頼フォーム全体", 61.2, 196.92, 838.08, 184.38, 16
    JumpArea pg, book.Slides(3), 52.56, 426.24, 270, 95.04
    JumpArea pg, book.Slides(12), 349.2, 426.24, 270, 95.04
    JumpArea pg, book.Slides(15), 645.84, 426.24, 270, 95.04
End Sub

Private Sub DrawPage03(ByVal pg As Slide, ByVal book As Presentation)
    PutText pg, "依頼者向け", 46.8, 11.88, 331.2, 23.76, 12.4, PURPLE, True, ppAlignLeft
    Rule pg, 46.8, 46.08, 866.16, 0, DIVIDER, 1
    PutText pg, "01  依頼フォーム", 430.56, 12.24, 154.08, 23.76, 11.6, PURPLE, True, ppAlignCenter
    Panel pg, msoShapeRectangle, 434.88, 43.7, 145.44, 3.24, PURPLE, -1, 0.8
    PutText pg, "02  集計用Excel", 594.72, 12.24, 154.08, 23.76, 11.6, MUTED, False, ppAlignCenter
    PutText pg, "03  作業用Excel", 758.88, 12.24, 154.08, 23.76, 11.6, MUTED, False, ppAlignCenter
    PutText pg, "フォームを開いて、組織とCA名を入力する", 44.64, 57.1, 871.2, 48.96, 30, INK, True, ppAlignLeft
    Rule pg, 46.8, 504.36, 866.16, 0, DIVIDER, 1
    PutText pg, "目次へ", 46.8, 509.04, 57.6, 19.44, 10.7, PURPLE, True, ppAlignLeft
    PutText pg, "画面はフォームをもとに再現した例です。氏名・組織名は架空です。", 116.64, 509.04, 658.8, 19.44, 9.6, MUTED, False, ppAlignLeft
    PutText pg, "03   /   22", 819.36, 507.6, 93.6, 22.32, 11.6, BODY, True, ppAlignRight
    Panel pg, msoShapeOval, 48.96, 131.04, 27.36, 27.36, PURPLE, -1, 0.8
    PutText pg, "1", 48.96, 130.68, 27.36, 27.36, 13, vbWhite, True, ppAlignCenter
    PutText pg, "自分の拠点のフォルダを開く", 87.12, 128.16, 501.84, 33.12, 20, INK, True, ppAlignLeft
    PutText pg, "「メンション依頼フォーム.hta」をダブルクリックします。", 84.96, 166.32, 820.8, 32.4, 17.3, BODY, False, ppAlignLeft
    Rule pg, 48.24, 215.28, 863.28, 0, DIVIDER, 1
    Panel pg, msoShapeOval, 48.96, 241.2, 27.36, 27.36, PURPLE, -1, 0.8
    PutText pg, "2", 48.96, 240.84, 27.36, 27.36, 13, vbWhite, True, ppAlignCenter
    PutText pg, "拠点と依頼者を確認する", 87.12, 238.32, 352.08, 33.12, 18.6, INK, True, ppAlignLeft
    PutText pg, "画面左下の「拠点」と「依頼者」が、", 87.12, 280.08, 397.44, 28.08, 15.4, BODY, False, ppAlignLeft
    PutText pg, "自分の情報と一致するか確認します。", 87.12, 308.16, 397.44, 28.08, 15.4, BODY, False, ppAlignLeft
    Panel pg, msoShapeRectangle, 486, 249.84, 421.2, 49.29, vbWhite, DIVIDER, 0.8
    Rule pg, 48.24, 355.68, 863.28, 0, DIVIDER, 1
    Panel pg, msoShapeOval, 48.96, 379.44, 27.36, 27.36, PURPLE, -1, 0.8
    PutText pg, "3", 48.96, 379.08, 27.36, 27.36, 13, vbWhite, True, ppAlignCenter
    PutText pg, "Canvasからコピーする", 87.12, 376.56, 375.84, 33.12, 18.6, INK, True, ppAlignLeft
    PutText pg, "対象の「組織」と「CA名」をコピーし、", 87.12, 418.32, 386.64, 28.08, 15.8, BODY, False, ppAlignLeft
    PutText pg, "依頼1の各欄に貼り付けます。", 87.12, 446.4, 386.64, 28.08, 15.8, BODY, False, ppAlignLeft
    Panel pg, msoShapeRectangle, 486, 374.4, 421.2, 106.28, vbWhite, DIVIDER, 0.8
    PhotoSlot pg, "依頼者", 487.44, 251.28, 418.32, 46.41, 16
    PhotoSlot pg, "組織とCA名", 487.44, 375.84, 418.32, 103.4, 16
    JumpArea pg, book.Slides(12), 594.72, 6.48, 154.08, 36.72
    JumpArea pg, book.Slides(15), 758.88, 6.48, 154.08, 36.72
    JumpArea pg, book.Slides(2), 43.2, 504.72, 68.4, 30.96
End Sub

Private Sub DrawPage04(ByVal pg As Slide, ByVal book As Presentation)
    PutText pg, "依頼者向け", 46.8, 11.88, 331.2, 23.76, 12.4, PURPLE, True, ppAlignLeft
    Rule pg, 46.8, 46.08, 866.16, 0, DIVIDER, 1
    PutText pg, "01  依頼フォーム", 430.56, 12.24, 154.08, 23.76, 11.6, PURPLE, True, ppAlignCenter
    Panel pg, msoShapeRectangle, 434.88, 43.7, 145.44, 3.24, PURPLE, -1, 0.8
    PutText pg, "02  集計用Excel", 594.72, 12.24, 154.08, 23.76, 11.6, MUTED, False, ppAlignCenter
    PutText pg, "03  作業用Excel", 758.88, 12.24, 154.08, 23.76, 11.6, MUTED, False, ppAlignCenter
    PutText pg, "CAの出社状況に合わせて入力する", 44.64, 57.1, 871.2, 48.96, 30, INK, True, ppAlignLeft
    Rule pg, 46.8, 504.36, 866.16, 0, DIVIDER, 1
    PutText pg, "目次へ", 46.8, 509.04, 57.6, 19.44, 10.7, PURPLE, True, ppAlignLeft
    PutText pg, "画面はフォームをもとに再現した例です。氏名・組織名は架空です。", 116.64, 509.04, 658.8, 19.44, 9.6, MUTED, False, ppAlignLeft
    PutText pg, "04   /   22", 819.36, 507.6, 93.6, 22.32, 11.6, BODY, True, ppAlignRight
    PutText pg, "出社", 48.24, 123.84, 410.4, 33.12, 21, PURPLE, True, ppAlignLeft
    PutText pg, "公休・時短（時間外）", 498.96, 123.84, 410.4, 33.12, 21, PURPLE, True, ppAlignLeft
    Panel pg, msoShapeRectangle, 46.8, 169.92, 414, 145.88, vbWhite, DIVIDER, 0.8
    Panel pg, msoShapeRectangle, 497.52, 169.92, 414, 145.88, vbWhite, DIVIDER, 0.8
    Rule pg, 478.8, 128.16, 0, 286.56, DIVIDER, 1
    PutText pg, "「出社」を選びます。", 50.4, 336.24, 414, 29.88, 16.5, BODY, False, ppAlignLeft
    PutText pg, "代理CA名の欄はグレーになり、入力は不要です。", 50.4, 366.12, 414, 29.88, 16.5, BODY, False, ppAlignLeft
    PutText pg, "該当する出社状況を選び、", 499.68, 336.24, 416.88, 29.88, 16.2, BODY, False, ppAlignLeft
    PutText pg, "「代理CA名」に個人名を1人ずつ入力します。", 499.68, 366.12, 416.88, 29.88, 16.2, BODY, False, ppAlignLeft
    PutText pg, "代理CAが不明な場合は次のページへ。", 499.68, 396, 416.88, 29.88, 16.2, BODY, False, ppAlignLeft
    Panel pg, msoShapeRectangle, 46.8, 446.4, 866.16, 46.08, RGB(243, 239, 251), -1, 0.8
    Panel pg, msoShapeRectangle, 46.8, 446.4, 4.68, 46.08, PURPLE, -1, 0.8
    PutText pg, "グループ全体にメンションする場合は、オプションにチェックを入れます。", 65.52, 446.76, 837.36, 44.64, 14.5, RGB(76, 53, 118), True, ppAlignLeft
    PhotoSlot pg, "出社", 48.24, 171.36, 411.12, 143, 16
    PhotoSlot pg, "公休と代理CA", 498.96, 171.36, 411.12, 143, 16
    JumpArea pg, book.Slides(12), 594.72, 6.48, 154.08, 36.72
    JumpArea pg, book.Slides(15), 758.88, 6.48, 154.08, 36.72
    JumpArea pg, book.Slides(2), 43.2, 504.72, 68.4, 30.96
    MarkBox pg, 52.13, 199.34, 63.73, 31.09, HIGHLIGHT, 2, 0.13
    MarkBox pg, 502.85, 236.64, 64.5, 31.09, HIGHLIGHT, 2, 0.13
    MarkBox pg, 627.97, 196.23, 132.12, 38.08, HIGHLIGHT, 2, 0.13
End Sub

Private Sub DrawPage05(ByVal pg As Slide, ByVal book As Presentation)
    PutText pg, "依頼者向け", 46.8, 11.88, 331.2, 23.76, 12.4, PURPLE, True, ppAlignLeft
    Rule pg, 46.8, 46.08, 866.16, 0, DIVIDER, 1
    PutText pg, "01  依頼フォーム", 430.56, 12.24, 154.08, 23.76, 11.6, PURPLE, True, ppAlignCenter
    Panel pg, msoShapeRectangle, 434.88, 43.7, 145.44, 3.24, PURPLE, -1, 0.8
    PutText pg, "02  集計用Excel", 594.72, 12.24, 154.08, 23.76, 11.6, MUTED, False, ppAlignCenter
    PutText pg, "03  作業用Excel", 758.88, 12.24, 154.08, 23.76, 11.6, MUTED, False, ppAlignCenter
    PutText pg, "代理CAが不明な場合と、4人以上いる場合", 44.64, 57.1, 871.2, 48.96, 30, INK, True, ppAlignLeft
    Rule pg, 46.8, 504.36, 866.16, 0, DIVIDER, 1
    PutText pg, "目次へ", 46.8, 509.04, 57.6, 19.44, 10.7, PURPLE, True, ppAlignLeft
    PutText pg, "画面はフォームをもとに再現した例です。氏名・組織名は架空です。", 116.64, 509.04, 658.8, 19.44, 9.6, MUTED, False, ppAlignLeft
    PutText pg, "05   /   22", 819.36, 507.6, 93.6, 22.32, 11.6, BODY, True, ppAlignRight
    PutText pg, "代理CA名が不明・記載が無いとき", 48.96, 123.12, 497.52, 33.12, 19.8, PURPLE, True, ppAlignLeft
    PutText pg, "「代理CA記載なし」にチェックします。", 49.68, 167.76, 491.04, 28.08, 16, BODY, False, ppAlignLeft
    PutText pg, "代理CA名の欄は空欄のまま進めます。", 49.68, 195.84, 491.04, 28.08, 16, BODY, False, ppAlignLeft
    Panel pg, msoShapeRectangle, 48.24, 241.2, 457.2, 160.9, vbWhite, DIVIDER, 0.8
    Rule pg, 531.36, 130.32, 0, 293.76, DIVIDER, 1
    PutText pg, "4人目からは「＋」を押す", 560.16, 123.12, 367.2, 33.12, 19.8, PURPLE, True, ppAlignLeft
    PutText pg, "追加欄が開きます。", 560.88, 167.76, 352.8, 28.08, 16, BODY, False, ppAlignLeft
    PutText pg, "合計8人まで入力できます。", 560.88, 195.84, 352.8, 28.08, 16, BODY, False, ppAlignLeft
    Panel pg, msoShapeRightArrow, 745.2, 349.92, 29.52, 17.28, PURPLE, -1, 0.8
    Panel pg, msoShapeRectangle, 786.24, 224.64, 119.52, 184.74, vbWhite, DIVIDER, 0.8
    PutText pg, "1" & ChrW(&H301C) & "3人目", 560.88, 398.16, 198, 23.76, 13.2, PURPLE, True, ppAlignLeft
    PutText pg, "4" & ChrW(&H301C) & "8人目", 787.68, 414.72, 129.6, 23.76, 13.2, PURPLE, True, ppAlignLeft
    Panel pg, msoShapeRectangle, 46.8, 444.24, 866.16, 46.08, RGB(255, 241, 228), -1, 0.8
    Panel pg, msoShapeRectangle, 46.8, 444.24, 4.68, 46.08, ORANGE, -1, 0.8
    PutText pg, "「代理CA記載なし」にチェックすると、入力済みの代理CA名が消え、「代理＋Gメンション」も解除されます。", 65.52, 444.6, 837.36, 44.64, 13.9, ORANGE, True, ppAlignLeft
    PhotoSlot pg, "代理CA記載なし", 49.68, 242.64, 454.32, 158.02, 16
    PhotoSlot pg, "代理CAの追加", 560.88, 241.2, 174.24, 144.8, 16
    PhotoSlot pg, "代理CA4～8", 787.68, 226.08, 116.64, 181.86, 12.96
    JumpArea pg, book.Slides(12), 594.72, 6.48, 154.08, 36.72
    JumpArea pg, book.Slides(15), 758.88, 6.48, 154.08, 36.72
    JumpArea pg, book.Slides(2), 43.2, 504.72, 68.4, 30.96
    MarkBox pg, 374.32, 271.84, 125.39, 39.51, HIGHLIGHT, 2, 0.13
    MarkBox pg, 701.7, 344.63, 31.82, 33.42, HIGHLIGHT, 2, 0.13
End Sub

Private Sub DrawPage06(ByVal pg As Slide, ByVal book As Presentation)
    PutText pg, "依頼者向け", 46.8, 11.88, 331.2, 23.76, 12.4, PURPLE, True, ppAlignLeft
    Rule pg, 46.8, 46.08, 866.16, 0, DIVIDER, 1
    PutText pg, "01  依頼フォーム", 430.56, 12.24, 154.08, 23.76, 11.6, PURPLE, True, ppAlignCenter
    Panel pg, msoShapeRectangle, 434.88, 43.7, 145.44, 3.24, PURPLE, -1, 0.8
    PutText pg, "02  集計用Excel", 594.72, 12.24, 154.08, 23.76, 11.6, MUTED, False, ppAlignCenter
    PutText pg, "03  作業用Excel", 758.88, 12.24, 154.08, 23.76, 11.6, MUTED, False, ppAlignCenter
    PutText pg, "メールメモと処理日時を入力し、タイプを選ぶ", 44.64, 57.1, 871.2, 48.96, 30, INK, True, ppAlignLeft
    Rule pg, 46.8, 504.36, 866.16, 0, DIVIDER, 1
    PutText pg, "目次へ", 46.8, 509.04, 57.6, 19.44, 10.7, PURPLE, True, ppAlignLeft
    PutText pg, "画面はフォームをもとに再現した例です。氏名・組織名は架空です。", 116.64, 509.04, 658.8, 19.44, 9.6, MUTED, False, ppAlignLeft
    PutText pg, "06   /   22", 819.36, 507.6, 93.6, 22.32, 11.6, BODY, True, ppAlignRight
    Panel pg, msoShapeRectangle, 48.24, 114.84, 863.28, 223.46, vbWhite, DIVIDER, 0.8
    Rule pg, 324, 352.8, 0, 84.96, DIVIDER, 1
    Rule pg, 593.28, 352.8, 0, 84.96, DIVIDER, 1
    PutText pg, "メールメモ・処理日時", 49.68, 346.32, 274.32, 33.12, 17.5, PURPLE, True, ppAlignLeft
    PutText pg, "どちらも入力必須です。", 49.68, 377.64, 272.16, 23.4, 14.6, BODY, False, ppAlignLeft
    PutText pg, "CALIBから貼り付けます。", 49.68, 401.04, 272.16, 23.4, 14.6, BODY, False, ppAlignLeft
    PutText pg, "タイプ", 342.72, 346.32, 248.4, 33.12, 17.5, PURPLE, True, ppAlignLeft
    PutText pg, "依頼に合う項目を選びます。", 342.72, 377.64, 250.56, 23.4, 14.6, BODY, False, ppAlignLeft
    PutText pg, "選択肢は出社状況や、", 342.72, 401.04, 250.56, 23.4, 14.6, BODY, False, ppAlignLeft
    PutText pg, "平日・土日祝によって変わります。", 342.72, 424.44, 250.56, 23.4, 14.6, BODY, False, ppAlignLeft
    PutText pg, "期日または面接日程", 611.28, 346.32, 302.4, 33.12, 17.5, PURPLE, True, ppAlignLeft
    PutText pg, "必要に応じてCALIBから貼り付けます。", 611.28, 377.64, 304.56, 23.4, 13.7, BODY, False, ppAlignLeft
    PutText pg, "入力「必須」のタイプもあります。", 611.28, 401.04, 304.56, 23.4, 13.7, BODY, False, ppAlignLeft
    Panel pg, msoShapeRectangle, 46.8, 452.88, 866.16, 46.08, RGB(255, 240, 240), RGB(222, 119, 119), 0.8
    Panel pg, msoShapeRectangle, 46.8, 452.88, 4.68, 46.08, RGB(198, 32, 48), ORANGE, 0.8
    PutText pg, "メールメモに企業（個人）情報が含まれる場合は、マスキングをしてください。" & vbCr & "（例）「（個人名）さまの件について」「（企業名）の件について」", 65.52, 453.24, 837.36, 44.64, 14.25, RGB(171, 17, 34), True, ppAlignLeft
    PhotoSlot pg, "タイプと入力欄", 49.68, 116.28, 860.4, 220.58, 16
    JumpArea pg, book.Slides(12), 594.72, 6.48, 154.08, 36.72
    JumpArea pg, book.Slides(15), 758.88, 6.48, 154.08, 36.72
    JumpArea pg, book.Slides(2), 43.2, 504.72, 68.4, 30.96
End Sub

Private Sub DrawPage07(ByVal pg As Slide, ByVal book As Presentation)
    PutText pg, "依頼者向け", 46.8, 11.88, 331.2, 23.76, 12.4, PURPLE, True, ppAlignLeft
    Rule pg, 46.8, 46.08, 866.16, 0, DIVIDER, 1
    PutText pg, "01  依頼フォーム", 430.56, 12.24, 154.08, 23.76, 11.6, PURPLE, True, ppAlignCenter
    Panel pg, msoShapeRectangle, 434.88, 43.7, 145.44, 3.24, PURPLE, -1, 0.8
    PutText pg, "02  集計用Excel", 594.72, 12.24, 154.08, 23.76, 11.6, MUTED, False, ppAlignCenter
    PutText pg, "03  作業用Excel", 758.88, 12.24, 154.08, 23.76, 11.6, MUTED, False, ppAlignCenter
    PutText pg, "最大3件の依頼をまとめて入力できる", 44.64, 57.1, 871.2, 48.96, 30, INK, True, ppAlignLeft
    Rule pg, 46.8, 504.36, 866.16, 0, DIVIDER, 1
    PutText pg, "目次へ", 46.8, 509.04, 57.6, 19.44, 10.7, PURPLE, True, ppAlignLeft
    PutText pg, "画面はフォームをもとに再現した例です。氏名・組織名は架空です。", 116.64, 509.04, 658.8, 19.44, 9.6, MUTED, False, ppAlignLeft
    PutText pg, "07   /   22", 819.36, 507.6, 93.6, 22.32, 11.6, BODY, True, ppAlignRight
    Panel pg, msoShapeRectangle, 575.28, 120.24, 331.92, 46.26, vbWhite, DIVIDER, 0.8
    Panel pg, msoShapeOval, 48.96, 126.72, 27.36, 27.36, PURPLE, -1, 0.8
    PutText pg, "1", 48.96, 126.36, 27.36, 27.36, 13, vbWhite, True, ppAlignCenter
    PutText pg, "「2件目を入力」を押す", 87.12, 123.84, 477.36, 33.12, 18.5, INK, True, ppAlignLeft
    PutText pg, "3件目は「3件目を入力」で追加します。別のCAを指定する場合は、組織とCA名を個別に入力します。", 87.12, 164.16, 831.6, 28.08, 14.4, BODY, False, ppAlignLeft
    Rule pg, 49.68, 202.32, 860.4, 0, DIVIDER, 1
    Panel pg, msoShapeOval, 48.96, 214.56, 27.36, 27.36, PURPLE, -1, 0.8
    PutText pg, "2", 48.96, 214.2, 27.36, 27.36, 13, vbWhite, True, ppAlignCenter
    PutText pg, "直前の依頼と同じCAなら、同一CAの欄にチェックする", 87.12, 211.68, 826.56, 33.12, 18.5, INK, True, ppAlignLeft
    PutText pg, "依頼2では「依頼1と同一CA」、依頼3では「依頼2と同一CA」を選びます。", 87.12, 244.8, 825.84, 25.92, 15.4, BODY, False, ppAlignLeft
    Panel pg, msoShapeRectangle, 87.12, 281.88, 298.8, 118.24, vbWhite, DIVIDER, 0.8
    Panel pg, msoShapeRightArrow, 445.68, 324.72, 59.04, 30.24, PURPLE, -1, 0.8
    Panel pg, msoShapeRectangle, 568.08, 281.88, 298.8, 118.24, vbWhite, DIVIDER, 0.8
    PutText pg, "引き継ぐ項目", 51.12, 408.96, 409.68, 23.76, 13.2, PURPLE, True, ppAlignLeft
    PutText pg, "組織、CA名、出社状況、代理CA名、オプション", 51.12, 438.48, 403.2, 25.56, 15.2, BODY, False, ppAlignLeft
    Rule pg, 439.2, 411.12, 0, 75.6, DIVIDER, 1
    PutText pg, "依頼ごとに入力する項目", 459.36, 408.96, 439.2, 23.76, 13.2, TEAL, True, ppAlignLeft
    PutText pg, "メールメモ、処理日時、期日または面接日程、タイプ", 459.36, 438.48, 454.32, 25.56, 15.2, BODY, False, ppAlignLeft
    PhotoSlot pg, "2件目を入力", 576.72, 121.68, 329.04, 43.38, 16
    PhotoSlot pg, "同一CAの選択前", 88.56, 283.32, 295.92, 115.36, 16
    PhotoSlot pg, "同一CAの選択後", 569.52, 283.32, 295.92, 115.36, 16
    JumpArea pg, book.Slides(12), 594.72, 6.48, 154.08, 36.72
    JumpArea pg, book.Slides(15), 758.88, 6.48, 154.08, 36.72
    JumpArea pg, book.Slides(2), 43.2, 504.72, 68.4, 30.96
    MarkBox pg, 582.45, 124.14, 157.97, 37.65, HIGHLIGHT, 2, 0.13
    MarkBox pg, 94.41, 369.42, 114.52, 22.57, HIGHLIGHT, 2, 0.13
End Sub

Private Sub DrawPage08(ByVal pg As Slide, ByVal book As Presentation)
    PutText pg, "依頼者向け", 46.8, 11.88, 331.2, 23.76, 12.4, PURPLE, True, ppAlignLeft
    Rule pg, 46.8, 46.08, 866.16, 0, DIVIDER, 1
    PutText pg, "01  依頼フォーム", 430.56, 12.24, 154.08, 23.76, 11.6, PURPLE, True, ppAlignCenter
    Panel pg, msoShapeRectangle, 434.88, 43.7, 145.44, 3.24, PURPLE, -1, 0.8
    PutText pg, "02  集計用Excel", 594.72, 12.24, 154.08, 23.76, 11.6, MUTED, False, ppAlignCenter
    PutText pg, "03  作業用Excel", 758.88, 12.24, 154.08, 23.76, 11.6, MUTED, False, ppAlignCenter
    PutText pg, "依頼を再入力する、取り消す", 44.64, 57.1, 871.2, 48.96, 30, INK, True, ppAlignLeft
    Rule pg, 46.8, 504.36, 866.16, 0, DIVIDER, 1
    PutText pg, "目次へ", 46.8, 509.04, 57.6, 19.44, 10.7, PURPLE, True, ppAlignLeft
    PutText pg, "画面はフォームをもとに再現した例です。氏名・組織名は架空です。", 116.64, 509.04, 658.8, 19.44, 9.6, MUTED, False, ppAlignLeft
    PutText pg, "08   /   22", 819.36, 507.6, 93.6, 22.32, 11.6, BODY, True, ppAlignRight
    PutText pg, "クリア（依頼1・2・3共通）", 49.68, 124.5, 450, 23.76, 13.2, PURPLE, True, ppAlignLeft
    PutText pg, "その依頼の入力内容だけを消します。", 50.4, 204.75, 471.6, 25.92, 15.6, BODY, False, ppAlignLeft
    PutText pg, "依頼の枠は残るので、そのまま再入力できます。", 50.4, 231.75, 471.6, 25.92, 15.6, BODY, False, ppAlignLeft
    PutText pg, "この依頼を取り消す（依頼2・3共通）", 49.68, 271.5, 482.4, 33.12, 16.5, PURPLE, True, ppAlignLeft
    PutText pg, "［× この依頼を取り消す］を押し、", 50.4, 358.5, 468, 26.28, 15.6, BODY, False, ppAlignLeft
    PutText pg, "確認画面で［取り消す］を選びます。", 50.4, 385.5, 468, 26.28, 15.6, BODY, False, ppAlignLeft
    PutText pg, "取り消しの確認画面", 555.84, 126.72, 358.56, 23.76, 13.2, PURPLE, True, ppAlignLeft
    PutText pg, "取り消しをやめる場合は、「戻る」を押します。", 557.28, 354.24, 356.4, 27, 15.5, BODY, False, ppAlignLeft
    Panel pg, msoShapeRectangle, 46.8, 443.52, 866.16, 46.08, RGB(243, 239, 251), -1, 0.8
    Panel pg, msoShapeRectangle, 46.8, 443.52, 4.68, 46.08, PURPLE, -1, 0.8
    PutText pg, "3件入力しているときに依頼2を取り消すと、依頼3が依頼2に繰り上がります。", 65.52, 443.88, 837.36, 44.64, 15.5, RGB(76, 53, 118), True, ppAlignLeft
    PhotoSlot pg, "クリア", 49.5, 155.25, 198.75, 41.25, 16
    PhotoSlot pg, "取り消しの確認", 555.84, 160.56, 353.52, 172.68, 16
    PhotoSlot pg, "この依頼を取り消す", 49.5, 307.5, 198.75, 41.25, 16
    JumpArea pg, book.Slides(12), 594.72, 6.48, 154.08, 36.72
    JumpArea pg, book.Slides(15), 758.88, 6.48, 154.08, 36.72
    JumpArea pg, book.Slides(2), 43.2, 504.72, 68.4, 30.96
    MarkBox pg, 733.96, 284.97, 110.14, 38.75, PURPLE, 2, 0.13
End Sub

Private Sub DrawPage09(ByVal pg As Slide, ByVal book As Presentation)
    PutText pg, "依頼者向け", 46.8, 11.88, 331.2, 23.76, 12.4, PURPLE, True, ppAlignLeft
    Rule pg, 46.8, 46.08, 866.16, 0, DIVIDER, 1
    PutText pg, "01  依頼フォーム", 430.56, 12.24, 154.08, 23.76, 11.6, PURPLE, True, ppAlignCenter
    Panel pg, msoShapeRectangle, 434.88, 43.7, 145.44, 3.24, PURPLE, -1, 0.8
    PutText pg, "02  集計用Excel", 594.72, 12.24, 154.08, 23.76, 11.6, MUTED, False, ppAlignCenter
    PutText pg, "03  作業用Excel", 758.88, 12.24, 154.08, 23.76, 11.6, MUTED, False, ppAlignCenter
    PutText pg, "依頼内容を確認して送信する", 44.64, 57.1, 871.2, 48.96, 30, INK, True, ppAlignLeft
    Rule pg, 46.8, 504.36, 866.16, 0, DIVIDER, 1
    PutText pg, "目次へ", 46.8, 509.04, 57.6, 19.44, 10.7, PURPLE, True, ppAlignLeft
    PutText pg, "画面はフォームをもとに再現した例です。氏名・組織名は架空です。", 116.64, 509.04, 658.8, 19.44, 9.6, MUTED, False, ppAlignLeft
    PutText pg, "09   /   22", 819.36, 507.6, 93.6, 22.32, 11.6, BODY, True, ppAlignRight
    PutText pg, "画面右下の「送信」を押します。", 192.96, 111.24, 715.68, 33.12, 17.7, INK, True, ppAlignLeft
    PutText pg, "「入力確認」が出た場合は、10ページの手順で修正してください。", 192.96, 144.72, 715.68, 25.2, 14.2, BODY, False, ppAlignLeft
    PutText pg, "依頼ごとに確認する内容", 598.32, 181.44, 315.36, 23.76, 13.2, PURPLE, True, ppAlignLeft
    Panel pg, msoShapeRectangle, 601.2, 226.08, 6.84, 6.84, PURPLE, -1, 0.8
    PutText pg, "CA名と出社状況", 620.64, 215.28, 292.32, 28.8, 16.2, INK, False, ppAlignLeft
    Panel pg, msoShapeRectangle, 601.2, 257.04, 6.84, 6.84, PURPLE, -1, 0.8
    PutText pg, "代理CA名とオプション", 620.64, 246.24, 292.32, 28.8, 16.2, INK, False, ppAlignLeft
    Panel pg, msoShapeRectangle, 601.2, 288, 6.84, 6.84, PURPLE, -1, 0.8
    PutText pg, "メールメモの内容", 620.64, 277.2, 292.32, 28.8, 16.2, INK, False, ppAlignLeft
    Rule pg, 598.32, 317.52, 311.76, 0, DIVIDER, 1
    PutText pg, "正しければ「はい」", 598.32, 330.48, 315.36, 33.12, 18.1, PURPLE, True, ppAlignLeft
    PutText pg, "入力内容を修正する場合は「いいえ」で", 598.32, 367.92, 313.92, 25.92, 15.6, BODY, False, ppAlignLeft
    PutText pg, "入力画面に戻ります。", 598.32, 393.84, 313.92, 25.92, 15.6, BODY, False, ppAlignLeft
    Panel pg, msoShapeRectangle, 46.8, 446.4, 866.16, 46.08, RGB(243, 239, 251), -1, 0.8
    Panel pg, msoShapeRectangle, 46.8, 446.4, 4.68, 46.08, PURPLE, -1, 0.8
    PutText pg, "「メンション依頼が完了しました」とポップアップが表示されたら、送信完了です。", 65.52, 446.76, 837.36, 44.64, 16.5, RGB(76, 53, 118), True, ppAlignLeft
    PhotoSlot pg, "送信", 45.36, 119.88, 123.84, 41.08, 16
    PhotoSlot pg, "送信前確認", 49.68, 183.6, 517.68, 241.8, 16
    JumpArea pg, book.Slides(12), 594.72, 6.48, 154.08, 36.72
    JumpArea pg, book.Slides(15), 758.88, 6.48, 154.08, 36.72
    JumpArea pg, book.Slides(2), 43.2, 504.72, 68.4, 30.96
    MarkBox pg, 197.91, 380.56, 109.43, 34.69, HIGHLIGHT, 2, 0.13
End Sub

Private Sub DrawPage10(ByVal pg As Slide, ByVal book As Presentation)
    PutText pg, "依頼者向け", 46.8, 11.88, 331.2, 23.76, 12.4, PURPLE, True, ppAlignLeft
    Rule pg, 46.8, 46.08, 866.16, 0, DIVIDER, 1
    PutText pg, "01  依頼フォーム", 430.56, 12.24, 154.08, 23.76, 11.6, PURPLE, True, ppAlignCenter
    Panel pg, msoShapeRectangle, 434.88, 43.7, 145.44, 3.24, PURPLE, -1, 0.8
    PutText pg, "02  集計用Excel", 594.72, 12.24, 154.08, 23.76, 11.6, MUTED, False, ppAlignCenter
    PutText pg, "03  作業用Excel", 758.88, 12.24, 154.08, 23.76, 11.6, MUTED, False, ppAlignCenter
    PutText pg, "「入力確認」が出たら、依頼フォームの赤枠欄を修正する", 44.64, 57.1, 871.2, 48.96, 30, INK, True, ppAlignLeft
    Rule pg, 46.8, 504.36, 866.16, 0, DIVIDER, 1
    PutText pg, "目次へ", 46.8, 509.04, 57.6, 19.44, 10.7, PURPLE, True, ppAlignLeft
    PutText pg, "画面はフォームをもとに再現した例です。氏名・組織名は架空です。", 116.64, 509.04, 658.8, 19.44, 9.6, MUTED, False, ppAlignLeft
    PutText pg, "10   /   22", 819.36, 507.6, 93.6, 22.32, 11.6, BODY, True, ppAlignRight
    PutText pg, "代理CA名に「不明」と入力した例", 49.68, 120.96, 460.8, 23.76, 13.2, PURPLE, True, ppAlignLeft
    Panel pg, msoShapeRectangle, 48.24, 367.92, 160.56, 72.29, vbWhite, DIVIDER, 0.8
    PutText pg, "「不明」「代理」「リベロ」", 221.76, 365.76, 261.36, 24.12, 14, BODY, False, ppAlignLeft
    PutText pg, "「CA」「記載」「なし」を含むと", 221.76, 389.88, 261.36, 24.12, 14, BODY, False, ppAlignLeft
    PutText pg, "入力エラーになります。", 221.76, 414, 261.36, 24.12, 14, BODY, False, ppAlignLeft
    Rule pg, 487.44, 128.88, 0, 308.88, DIVIDER, 1
    Panel pg, msoShapeOval, 511.92, 130.32, 27.36, 27.36, PURPLE, -1, 0.8
    PutText pg, "1", 511.92, 129.96, 27.36, 27.36, 13, vbWhite, True, ppAlignCenter
    PutText pg, "「OK」を押す", 550.08, 127.44, 365.76, 33.12, 18, INK, True, ppAlignLeft
    PutText pg, "表示された依頼番号と、", 550.08, 164.16, 367.2, 27.72, 15.4, BODY, False, ppAlignLeft
    PutText pg, "赤枠の付いた欄を確認します。", 550.08, 191.88, 367.2, 27.72, 15.4, BODY, False, ppAlignLeft
    Panel pg, msoShapeOval, 511.92, 234.72, 27.36, 27.36, PURPLE, -1, 0.8
    PutText pg, "2", 511.92, 234.36, 27.36, 27.36, 13, vbWhite, True, ppAlignCenter
    PutText pg, "依頼フォームの赤枠を修正or入力する", 550.08, 231.84, 365.76, 33.12, 18, INK, True, ppAlignLeft
    PutText pg, "不備を修正、不足項目を入力する。", 550.08, 268.56, 367.2, 27.72, 15.4, BODY, False, ppAlignLeft
    Panel pg, msoShapeOval, 511.92, 339.84, 27.36, 27.36, PURPLE, -1, 0.8
    PutText pg, "3", 511.92, 339.48, 27.36, 27.36, 13, vbWhite, True, ppAlignCenter
    PutText pg, "もう一度「送信」を押す", 550.08, 336.96, 365.76, 33.12, 18, INK, True, ppAlignLeft
    PutText pg, "「送信前確認」で内容を確認し、", 550.08, 373.68, 367.2, 27.72, 15.4, BODY, False, ppAlignLeft
    PutText pg, "問題がなければ「はい」を押します。", 550.08, 401.4, 367.2, 27.72, 15.4, BODY, False, ppAlignLeft
    Panel pg, msoShapeRectangle, 46.8, 452.16, 866.16, 46.08, RGB(255, 241, 228), -1, 0.8
    Panel pg, msoShapeRectangle, 46.8, 452.16, 4.68, 46.08, ORANGE, -1, 0.8
    PutText pg, "組織名は正式名称で、CA名はフルネームで正確に入力してください。" & vbCr & "誤字や略称、姓だけの入力、「●●CA」などの表記では自動メンションできません。", 65.52, 452.52, 837.36, 44.64, 14.1, ORANGE, True, ppAlignLeft
    PhotoSlot pg, "入力確認", 49.68, 154.08, 406.8, 197.14, 16
    PhotoSlot pg, "赤枠の表示", 49.68, 369.36, 157.68, 69.41, 16
    JumpArea pg, book.Slides(12), 594.72, 6.48, 154.08, 36.72
    JumpArea pg, book.Slides(15), 758.88, 6.48, 154.08, 36.72
    JumpArea pg, book.Slides(2), 43.2, 504.72, 68.4, 30.96
End Sub

Private Sub DrawPage11(ByVal pg As Slide, ByVal book As Presentation)
    PutText pg, "依頼者向け", 46.8, 11.88, 331.2, 23.76, 12.4, PURPLE, True, ppAlignLeft
    Rule pg, 46.8, 46.08, 866.16, 0, DIVIDER, 1
    PutText pg, "01  依頼フォーム", 430.56, 12.24, 154.08, 23.76, 11.6, PURPLE, True, ppAlignCenter
    Panel pg, msoShapeRectangle, 434.88, 43.7, 145.44, 3.24, PURPLE, -1, 0.8
    PutText pg, "02  集計用Excel", 594.72, 12.24, 154.08, 23.76, 11.6, MUTED, False, ppAlignCenter
    PutText pg, "03  作業用Excel", 758.88, 12.24, 154.08, 23.76, 11.6, MUTED, False, ppAlignCenter
    PutText pg, "未送信の依頼を再送する", 44.64, 57.1, 871.2, 48.96, 30, INK, True, ppAlignLeft
    Rule pg, 46.8, 504.36, 866.16, 0, DIVIDER, 1
    PutText pg, "目次へ", 46.8, 509.04, 57.6, 19.44, 10.7, PURPLE, True, ppAlignLeft
    PutText pg, "画面はフォームをもとに再現した例です。氏名・組織名は架空です。", 116.64, 509.04, 658.8, 19.44, 9.6, MUTED, False, ppAlignLeft
    PutText pg, "11   /   22", 819.36, 507.6, 93.6, 22.32, 11.6, BODY, True, ppAlignRight
    Panel pg, msoShapeRectangle, 48.24, 154.8, 455.04, 72.24, vbWhite, DIVIDER, 0.8
    PutText pg, "メンション依頼送信後、画面右下に未送信の件数が出た場合", 49.68, 122.4, 453.6, 23.76, 13.2, PURPLE, True, ppAlignLeft
    Rule pg, 49.68, 259.92, 450.72, 0, DIVIDER, 1
    PutText pg, "再送中はそのまま待つ", 49.68, 281.52, 456.48, 33.12, 16, PURPLE, True, ppAlignLeft
    PutText pg, "「自動再送中」や「再送中」の表示が消えるまで操作は不要です。", 49.68, 325.44, 456.48, 29.16, 15.35, BODY, False, ppAlignLeft
    PutText pg, "何度も失敗する場合は、管理担当者に伝えます。", 49.68, 354.6, 456.48, 29.16, 15.35, BODY, False, ppAlignLeft
    Rule pg, 527.76, 129.6, 0, 292.32, DIVIDER, 1
    Panel pg, msoShapeOval, 551.52, 128.16, 27.36, 27.36, PURPLE, -1, 0.8
    PutText pg, "1", 551.52, 127.8, 27.36, 27.36, 13, vbWhite, True, ppAlignCenter
    PutText pg, "依頼フォームを開く", 589.68, 125.28, 328.32, 33.12, 18, INK, True, ppAlignLeft
    PutText pg, "閉じていた場合は、", 589.68, 162, 329.76, 27.72, 15.2, BODY, False, ppAlignLeft
    PutText pg, "依頼フォームを再度開いてください。", 589.68, 189.72, 329.76, 27.72, 15.2, BODY, False, ppAlignLeft
    Panel pg, msoShapeOval, 551.52, 231.12, 27.36, 27.36, PURPLE, -1, 0.8
    PutText pg, "2", 551.52, 230.76, 27.36, 27.36, 13, vbWhite, True, ppAlignCenter
    PutText pg, "「未送信を再送」を押す", 589.68, 228.24, 328.32, 33.12, 18, INK, True, ppAlignLeft
    PutText pg, "ボタンが表示されたら押下します。", 589.68, 264.96, 329.76, 27.72, 15.2, BODY, False, ppAlignLeft
    PutText pg, "依頼を入力し直す必要はありません。", 589.68, 292.68, 329.76, 27.72, 15.2, BODY, False, ppAlignLeft
    Panel pg, msoShapeOval, 551.52, 334.8, 27.36, 27.36, PURPLE, -1, 0.8
    PutText pg, "3", 551.52, 334.44, 27.36, 27.36, 13, vbWhite, True, ppAlignCenter
    PutText pg, "完了メッセージを確認する", 589.68, 331.92, 328.32, 33.12, 18, INK, True, ppAlignLeft
    PutText pg, "「メンション依頼が完了しました」", 589.68, 368.64, 329.76, 27.72, 15.2, BODY, False, ppAlignLeft
    PutText pg, "と表示されたら終了です。", 589.68, 396.36, 329.76, 27.72, 15.2, BODY, False, ppAlignLeft
    Panel pg, msoShapeRectangle, 46.8, 445.68, 866.16, 46.08, RGB(255, 241, 228), -1, 0.8
    Panel pg, msoShapeRectangle, 46.8, 445.68, 4.68, 46.08, ORANGE, -1, 0.8
    PutText pg, "二重送信を防ぐため、同じ内容を入力し直して通常の「送信」を押さないでください。", 65.52, 446.04, 837.36, 44.64, 15.1, ORANGE, True, ppAlignLeft
    PhotoSlot pg, "未送信を再送", 49.68, 156.24, 452.16, 69.36, 16
    JumpArea pg, book.Slides(12), 594.72, 6.48, 154.08, 36.72
    JumpArea pg, book.Slides(15), 758.88, 6.48, 154.08, 36.72
    JumpArea pg, book.Slides(2), 43.2, 504.72, 68.4, 30.96
End Sub

Private Sub DrawPage12(ByVal pg As Slide, ByVal book As Presentation)
    PutText pg, "集計担当者向け", 46.8, 11.88, 331.2, 23.76, 12.4, RGB(22, 101, 154), True, ppAlignLeft
    Rule pg, 46.8, 46.08, 866.16, 0, DIVIDER, 1
    PutText pg, "01  依頼フォーム", 430.56, 12.24, 154.08, 23.76, 11.6, MUTED, False, ppAlignCenter
    PutText pg, "02  集計用Excel", 594.72, 12.24, 154.08, 23.76, 11.6, RGB(22, 101, 154), True, ppAlignCenter
    Panel pg, msoShapeRectangle, 599.04, 43.7, 145.44, 3.24, RGB(22, 101, 154), -1, 0.8
    PutText pg, "03  作業用Excel", 758.88, 12.24, 154.08, 23.76, 11.6, MUTED, False, ppAlignCenter
    PutText pg, "集計用Excelを開いて、依頼・対応状況のcsvを取り込む", 44.64, 57.1, 871.2, 48.96, 30, INK, True, ppAlignLeft
    Rule pg, 46.8, 504.36, 866.16, 0, DIVIDER, 1
    PutText pg, "目次へ", 46.8, 509.04, 57.6, 19.44, 10.7, RGB(22, 101, 154), True, ppAlignLeft
    PutText pg, "Excelの画面はVBAをもとにした再現例です。データは架空です。", 116.64, 509.04, 658.8, 19.44, 9.6, MUTED, False, ppAlignLeft
    PutText pg, "12   /   22", 819.36, 507.6, 93.6, 22.32, 11.6, BODY, True, ppAlignRight
    PutText pg, "「メンション集計用.xlsm」を開くと、「書き込み用」フォルダ直下に格納されているCSVを取り込みます。", 49.68, 112.32, 864, 33.84, 16.1, BODY, False, ppAlignLeft
    PutText pg, "取込を実行するには", 49.68, 353.52, 410.4, 33.12, 17.7, RGB(22, 101, 154), True, ppAlignLeft
    PutText pg, "Botまたは担当者が「マクロを有効」にして、", 49.68, 392.4, 425.52, 26.64, 15.1, BODY, False, ppAlignLeft
    PutText pg, "書き込み可能な状態でブックを開きます。", 49.68, 419.04, 425.52, 26.64, 15.1, BODY, False, ppAlignLeft
    Rule pg, 473.04, 358.56, 0, 81.36, DIVIDER, 1
    PutText pg, "「集計」シートの2行目以降を確認", 497.52, 353.52, 414.72, 33.12, 17.7, RGB(22, 101, 154), True, ppAlignLeft
    PutText pg, "依頼1件につき1行です。", 497.52, 392.4, 416.16, 26.64, 15.1, BODY, False, ppAlignLeft
    PutText pg, "送信日時と依頼者が同じ場合は、「依頼No.」で見分けます。", 497.52, 419.04, 416.16, 26.64, 15.1, BODY, False, ppAlignLeft
    Panel pg, msoShapeRectangle, 46.8, 456.48, 866.16, 46.08, RGB(233, 243, 251), -1, 0.8
    Panel pg, msoShapeRectangle, 46.8, 456.48, 4.68, 46.08, RGB(22, 101, 154), -1, 0.8
    PutText pg, "読み取り専用で開いた場合は、依頼・対応状況は取り込まれません。", 65.52, 456.84, 837.36, 44.64, 14.7, RGB(22, 101, 154), True, ppAlignLeft
    PhotoSlot pg, "集計シート A～F列", 49.68, 158.4, 859.68, 180.5, 16
    JumpArea pg, book.Slides(3), 430.56, 6.48, 154.08, 36.72
    JumpArea pg, book.Slides(15), 758.88, 6.48, 154.08, 36.72
    JumpArea pg, book.Slides(2), 43.2, 504.72, 68.4, 30.96
    MarkBox pg, 525.75, 186.78, 104.37, 111.69, RGB(22, 101, 154), 2, 0.13
    MarkBox pg, 115.6, 301.22, 62.26, 35.71, RGB(22, 101, 154), 2, 0.13
End Sub

Private Sub DrawPage13(ByVal pg As Slide, ByVal book As Presentation)
    PutText pg, "集計担当者向け", 46.8, 11.88, 331.2, 23.76, 12.4, RGB(22, 101, 154), True, ppAlignLeft
    Rule pg, 46.8, 46.08, 866.16, 0, DIVIDER, 1
    PutText pg, "01  依頼フォーム", 430.56, 12.24, 154.08, 23.76, 11.6, MUTED, False, ppAlignCenter
    PutText pg, "02  集計用Excel", 594.72, 12.24, 154.08, 23.76, 11.6, RGB(22, 101, 154), True, ppAlignCenter
    Panel pg, msoShapeRectangle, 599.04, 43.7, 145.44, 3.24, RGB(22, 101, 154), -1, 0.8
    PutText pg, "03  作業用Excel", 758.88, 12.24, 154.08, 23.76, 11.6, MUTED, False, ppAlignCenter
    PutText pg, "V列で対応状況、W列で対応者を確認できる", 44.64, 57.1, 871.2, 48.96, 30, INK, True, ppAlignLeft
    Rule pg, 46.8, 504.36, 866.16, 0, DIVIDER, 1
    PutText pg, "目次へ", 46.8, 509.04, 57.6, 19.44, 10.7, RGB(22, 101, 154), True, ppAlignLeft
    PutText pg, "Excelの画面はVBAをもとにした再現例です。データは架空です。", 116.64, 509.04, 658.8, 19.44, 9.6, MUTED, False, ppAlignLeft
    PutText pg, "13   /   22", 819.36, 507.6, 93.6, 22.32, 11.6, BODY, True, ppAlignRight
    PutText pg, "作業用Excelで確定した対応状況は、集計用Excelが次にCSVを取り込んだときに反映されます。", 49.68, 112.32, 864, 30.96, 16.6, BODY, False, ppAlignLeft
    PutText pg, "※ U列のRequestIDは先頭を省略しています。", 49.68, 338.4, 859.68, 20.16, 10.8, MUTED, False, ppAlignRight
    PutText pg, "V列　対応状況", 49.68, 354.24, 267.84, 33.12, 17.5, RGB(22, 101, 154), True, ppAlignLeft
    PutText pg, "新しい依頼は空欄です。担当開始で", 49.68, 392.4, 284.4, 26.28, 14.1, BODY, False, ppAlignLeft
    PutText pg, "「対応中」、完了で「済」になります。", 49.68, 418.68, 284.4, 26.28, 14.1, BODY, False, ppAlignLeft
    Rule pg, 329.04, 360, 0, 81.36, DIVIDER, 1
    PutText pg, "W列　対応者", 349.92, 354.24, 254.88, 33.12, 17.5, RGB(22, 101, 154), True, ppAlignLeft
    PutText pg, "XUアカウントを表示します。", 349.92, 392.4, 246.96, 26.28, 14.7, BODY, False, ppAlignLeft
    Rule pg, 599.04, 360, 0, 81.36, DIVIDER, 1
    PutText pg, "X列　備考", 621.36, 354.24, 290.88, 33.12, 17.5, RGB(22, 101, 154), True, ppAlignLeft
    PutText pg, "作業用Excelで入力します。", 621.36, 392.4, 295.92, 26.28, 14.1, BODY, False, ppAlignLeft
    Panel pg, msoShapeRectangle, 46.8, 455.04, 866.16, 46.08, RGB(233, 243, 251), -1, 0.8
    Panel pg, msoShapeRectangle, 46.8, 455.04, 4.68, 46.08, RGB(22, 101, 154), -1, 0.8
    PutText pg, "集計用Excelは集計とログ保存に使います。担当の確定、備考の入力、完了の登録はすべて作業用Excelで行います。", 65.52, 455.4, 837.36, 44.64, 12.75, RGB(22, 101, 154), True, ppAlignLeft
    PhotoSlot pg, "集計シート U～X列", 49.68, 156.96, 859.68, 177.92, 16
    JumpArea pg, book.Slides(3), 430.56, 6.48, 154.08, 36.72
    JumpArea pg, book.Slides(15), 758.88, 6.48, 154.08, 36.72
    JumpArea pg, book.Slides(2), 43.2, 504.72, 68.4, 30.96
    MarkBox pg, 421.63, 185.22, 126.72, 147.69, RGB(22, 101, 154), 2, 0.13
End Sub

Private Sub DrawPage14(ByVal pg As Slide, ByVal book As Presentation)
    PutText pg, "集計担当者向け", 46.8, 11.88, 331.2, 23.76, 12.4, RGB(22, 101, 154), True, ppAlignLeft
    Rule pg, 46.8, 46.08, 866.16, 0, DIVIDER, 1
    PutText pg, "01  依頼フォーム", 430.56, 12.24, 154.08, 23.76, 11.6, MUTED, False, ppAlignCenter
    PutText pg, "02  集計用Excel", 594.72, 12.24, 154.08, 23.76, 11.6, RGB(22, 101, 154), True, ppAlignCenter
    Panel pg, msoShapeRectangle, 599.04, 43.7, 145.44, 3.24, RGB(22, 101, 154), -1, 0.8
    PutText pg, "03  作業用Excel", 758.88, 12.24, 154.08, 23.76, 11.6, MUTED, False, ppAlignCenter
    PutText pg, "全件の対応が終わったら、日次ログを保存する", 44.64, 57.1, 871.2, 48.96, 30, INK, True, ppAlignLeft
    Rule pg, 46.8, 504.36, 866.16, 0, DIVIDER, 1
    PutText pg, "目次へ", 46.8, 509.04, 57.6, 19.44, 10.7, RGB(22, 101, 154), True, ppAlignLeft
    PutText pg, "Excelの画面はVBAをもとにした再現例です。データは架空です。", 116.64, 509.04, 658.8, 19.44, 9.6, MUTED, False, ppAlignLeft
    PutText pg, "14   /   22", 819.36, 507.6, 93.6, 22.32, 11.6, BODY, True, ppAlignRight
    Panel pg, msoShapeOval, 49.68, 127.44, 27.36, 27.36, RGB(22, 101, 154), -1, 0.8
    PutText pg, "1", 49.68, 127.08, 27.36, 27.36, 13, vbWhite, True, ppAlignCenter
    PutText pg, "当日分の取込と対応を確認する", 87.84, 124.56, 428.4, 33.12, 18.5, INK, True, ppAlignLeft
    PutText pg, "依頼と対応状況のCSVに未取込や保留がないこと、", 87.84, 161.28, 455.76, 25.92, 14.7, BODY, False, ppAlignLeft
    PutText pg, "全案件のV列が「済」になったことを確認します。", 87.84, 187.2, 455.76, 25.92, 14.7, BODY, False, ppAlignLeft
    Panel pg, msoShapeOval, 49.68, 232.56, 27.36, 27.36, RGB(22, 101, 154), -1, 0.8
    PutText pg, "2", 49.68, 232.2, 27.36, 27.36, 13, vbWhite, True, ppAlignCenter
    PutText pg, "「取込履歴」シートの「ログ格納」ボタンを押下する", 87.84, 229.68, 447.84, 33.12, 18.1, INK, True, ppAlignLeft
    PutText pg, "書き込み可能な集計用ブックで「ログ格納」ボタンを押下します。", 87.84, 267.84, 455.76, 25.92, 14.9, BODY, False, ppAlignLeft
    Panel pg, msoShapeOval, 49.68, 338.4, 27.36, 27.36, RGB(22, 101, 154), -1, 0.8
    PutText pg, "3", 49.68, 338.04, 27.36, 27.36, 13, vbWhite, True, ppAlignCenter
    PutText pg, "ログが格納される", 87.84, 335.52, 422.64, 33.12, 18.5, INK, True, ppAlignLeft
    PutText pg, "集計した依頼と取込履歴のデータ行がクリアされ、ブックが自動で閉じます。", 87.84, 372.24, 469.44, 26.64, 14.8, BODY, False, ppAlignLeft
    PutText pg, "保存先は「書き込み用」→「OLD」→「ログyymmdd」です。", 87.84, 398.88, 469.44, 26.64, 14.35, BODY, False, ppAlignLeft
    PutText pg, "マクロ一覧での選択例", 558.72, 129.6, 355.68, 23.76, 13.2, RGB(22, 101, 154), True, ppAlignLeft
    Panel pg, msoShapeRectangle, 46.8, 447.84, 866.16, 46.08, RGB(255, 241, 228), -1, 0.8
    Panel pg, msoShapeRectangle, 46.8, 447.84, 4.68, 46.08, ORANGE, -1, 0.8
    PutText pg, "集計シートのV列「対応状況」が全件「済」の場合のみ、ログが格納されます。", 65.52, 448.2, 837.36, 44.64, 13.2, ORANGE, True, ppAlignLeft
    PhotoSlot pg, "日次ログの保存操作", 558.72, 162, 351.36, 184.95, 16
    JumpArea pg, book.Slides(3), 430.56, 6.48, 154.08, 36.72
    JumpArea pg, book.Slides(15), 758.88, 6.48, 154.08, 36.72
    JumpArea pg, book.Slides(2), 43.2, 504.72, 68.4, 30.96
    MarkBox pg, 812.77, 212.94, 87.51, 29.39, HIGHLIGHT, 2, 0.13
End Sub

Private Sub DrawPage15(ByVal pg As Slide, ByVal book As Presentation)
    PutText pg, "作業担当者向け", 46.8, 11.88, 331.2, 23.76, 12.4, RGB(8, 108, 93), True, ppAlignLeft
    Rule pg, 46.8, 46.08, 866.16, 0, DIVIDER, 1
    PutText pg, "01  依頼フォーム", 430.56, 12.24, 154.08, 23.76, 11.6, MUTED, False, ppAlignCenter
    PutText pg, "02  集計用Excel", 594.72, 12.24, 154.08, 23.76, 11.6, MUTED, False, ppAlignCenter
    PutText pg, "03  作業用Excel", 758.88, 12.24, 154.08, 23.76, 11.6, RGB(8, 108, 93), True, ppAlignCenter
    Panel pg, msoShapeRectangle, 763.2, 43.7, 145.44, 3.24, RGB(8, 108, 93), -1, 0.8
    PutText pg, "作業用Excelを開いて「依頼一覧」を確認する", 44.64, 57.1, 871.2, 48.96, 30, INK, True, ppAlignLeft
    Rule pg, 46.8, 504.36, 866.16, 0, DIVIDER, 1
    PutText pg, "目次へ", 46.8, 509.04, 57.6, 19.44, 10.7, RGB(8, 108, 93), True, ppAlignLeft
    PutText pg, "Excelの画面はVBAをもとにした再現例です。データは架空です。", 116.64, 509.04, 658.8, 19.44, 9.6, MUTED, False, ppAlignLeft
    PutText pg, "15   /   22", 819.36, 507.6, 93.6, 22.32, 11.6, BODY, True, ppAlignRight
    Panel pg, msoShapeOval, 48.24, 126.72, 27.36, 27.36, RGB(8, 108, 93), -1, 0.8
    PutText pg, "1", 48.24, 126.36, 27.36, 27.36, 13, vbWhite, True, ppAlignCenter
    PutText pg, "Excelで作業用ブックを開く", 86.4, 123.84, 466.56, 33.12, 18.4, INK, True, ppAlignLeft
    PutText pg, "集計用と同じフォルダから、マクロを有効にして開きます。", 86.4, 162.72, 480.96, 26.86, 15, BODY, False, ppAlignLeft
    PutText pg, "作業用は自動で読み取り専用に切り替わります。", 86.4, 189.58, 480.96, 26.86, 15, BODY, False, ppAlignLeft
    Rule pg, 49.68, 267.12, 861.12, 0, DIVIDER, 1
    Panel pg, msoShapeOval, 48.24, 289.44, 27.36, 27.36, RGB(8, 108, 93), -1, 0.8
    PutText pg, "2", 48.24, 289.08, 27.36, 27.36, 13, vbWhite, True, ppAlignCenter
    PutText pg, "「依頼一覧」シートを確認する", 86.4, 286.56, 331.92, 33.12, 18.2, INK, True, ppAlignLeft
    PutText pg, "開いたときに一覧を読み込みます。", 86.4, 326.88, 336.96, 26.5, 14.6, BODY, False, ppAlignLeft
    PutText pg, "その後も約30秒ごとに更新されます。", 86.4, 353.38, 336.96, 26.5, 14.6, BODY, False, ppAlignLeft
    PutText pg, "最新の状態をすぐに確認したいときは、", 86.4, 379.87, 336.96, 26.5, 14.6, BODY, False, ppAlignLeft
    PutText pg, "左上の［更新］を押します。", 86.4, 406.37, 336.96, 26.5, 14.6, BODY, False, ppAlignLeft
    Panel pg, msoShapeRectangle, 46.8, 450.72, 866.16, 46.08, RGB(230, 245, 240), -1, 0.8
    Panel pg, msoShapeRectangle, 46.8, 450.72, 4.68, 46.08, RGB(8, 108, 93), -1, 0.8
    PutText pg, "新しい依頼は、集計用ExcelがCSVを取り込んで保存した後に表示されます。" & vbCr & "左上の［更新］が赤字の［ログ確認］に変わったら、次のページの手順でエラーログを確認してください。", 65.52, 451.08, 837.36, 44.64, 12.75, RGB(8, 108, 93), True, ppAlignLeft
    PhotoSlot pg, "共有フォルダ", 577.44, 117.36, 325.44, 131.84, 16
    PhotoSlot pg, "依頼一覧", 426.24, 293.76, 483.12, 111.01, 16
    JumpArea pg, book.Slides(3), 430.56, 6.48, 154.08, 36.72
    JumpArea pg, book.Slides(12), 594.72, 6.48, 154.08, 36.72
    JumpArea pg, book.Slides(2), 43.2, 504.72, 68.4, 30.96
    MarkBox pg, 449.88, 309.69, 63.22, 29.3, HIGHLIGHT, 2, 0.13
End Sub

Private Sub DrawPage16(ByVal pg As Slide, ByVal book As Presentation)
    PutText pg, "作業担当者向け", 46.8, 11.88, 331.2, 23.76, 12.4, RGB(8, 108, 93), True, ppAlignLeft
    Rule pg, 46.8, 46.08, 866.16, 0, DIVIDER, 1
    PutText pg, "01  依頼フォーム", 430.56, 12.24, 154.08, 23.76, 11.6, MUTED, False, ppAlignCenter
    PutText pg, "02  集計用Excel", 594.72, 12.24, 154.08, 23.76, 11.6, MUTED, False, ppAlignCenter
    PutText pg, "03  作業用Excel", 758.88, 12.24, 154.08, 23.76, 11.6, RGB(8, 108, 93), True, ppAlignCenter
    Panel pg, msoShapeRectangle, 763.2, 43.7, 145.44, 3.24, RGB(8, 108, 93), -1, 0.8
    PutText pg, "［更新］が［ログ確認］に変わったら、エラーを確認する", 44.64, 57.1, 871.2, 48.96, 27, INK, True, ppAlignLeft
    Rule pg, 46.8, 504.36, 866.16, 0, DIVIDER, 1
    PutText pg, "目次へ", 46.8, 509.04, 57.6, 19.44, 10.7, RGB(8, 108, 93), True, ppAlignLeft
    PutText pg, "ボタンとフォルダの表示は再現例です。", 116.64, 509.04, 658.8, 19.44, 9.6, MUTED, False, ppAlignLeft
    PutText pg, "16   /   22", 819.36, 507.6, 93.6, 22.32, 11.6, BODY, True, ppAlignRight
    Panel pg, msoShapeOval, 48, 120.75, 27, 27, RGB(0, 111, 96), -1, 0.8
    PutText pg, "1", 48, 120.75, 27, 27, 14.25, vbWhite, True, ppAlignCenter
    PutText pg, "「依頼一覧」の左上を見る", 87, 117.75, 476.25, 32.25, 18.75, RGB(37, 33, 61), True, ppAlignLeft
    PutText pg, "ログがあると、［更新］が赤字の［ログ確認］に変わります。", 87, 153, 481.5, 25.5, 13.88, RGB(73, 69, 99), False, ppAlignLeft
    PutText pg, "約30秒ごと、またはボタンを押したときに表示が変わります。", 87, 178.5, 481.5, 25.5, 13.88, RGB(73, 69, 99), False, ppAlignLeft
    Panel pg, msoShapeOval, 48, 231.75, 27, 27, RGB(0, 111, 96), -1, 0.8
    PutText pg, "2", 48, 231.75, 27, 27, 14.25, vbWhite, True, ppAlignCenter
    PutText pg, "日付付きのログを1件ずつ開く", 87, 228.75, 476.25, 32.25, 18.75, RGB(37, 33, 61), True, ppAlignLeft
    PutText pg, "集計用・作業用Excelと同じフォルダに1件ずつ保存されます。", 87, 264, 481.5, 25.5, 13.88, RGB(73, 69, 99), False, ppAlignLeft
    PutText pg, "日時・区分・内容を確認し、17ページで対処法を調べます。", 87, 289.5, 481.5, 25.5, 13.88, RGB(73, 69, 99), False, ppAlignLeft
    Panel pg, msoShapeOval, 48, 341.25, 27, 27, RGB(0, 111, 96), -1, 0.8
    PutText pg, "3", 48, 341.25, 27, 27, 14.25, vbWhite, True, ppAlignCenter
    PutText pg, "対応後はログを閉じて移動する", 87, 338.25, 476.25, 32.25, 18.75, RGB(37, 33, 61), True, ppAlignLeft
    PutText pg, "対応済みのログを「集計エラー」フォルダに移します。", 87, 373.5, 481.5, 25.5, 15, RGB(73, 69, 99), False, ppAlignLeft
    PutText pg, "ログがすべてなくなると、次の更新で［更新］に戻ります。", 87, 399, 481.5, 25.5, 15, RGB(73, 69, 99), False, ppAlignLeft
    Panel pg, msoShapeRectangle, 48.75, 217.5, 860.25, 0.75, RGB(218, 217, 231), -1, 0.8
    Panel pg, msoShapeRectangle, 48.75, 327.75, 860.25, 0.75, RGB(218, 217, 231), -1, 0.8
    Panel pg, msoShapeRectangle, 588.75, 116.25, 318.75, 87, RGB(241, 245, 248), -1, 0.8
    PutText pg, "通常", 603, 119.25, 127.5, 24.75, 12.75, RGB(0, 111, 96), True, ppAlignCenter
    Panel pg, msoShapeRectangle, 603, 145.5, 127.5, 48.75, RGB(243, 243, 243), RGB(130, 137, 148), 0.8
    PutText pg, "更新", 603, 145.5, 127.5, 48.75, 14.25, vbBlack, False, ppAlignCenter
    PutText pg, "ログあり", 765, 119.25, 127.5, 24.75, 12.75, RGB(0, 111, 96), True, ppAlignCenter
    Panel pg, msoShapeRectangle, 765, 145.5, 127.5, 48.75, RGB(243, 243, 243), RGB(130, 137, 148), 0.8
    PutText pg, "ログ確認", 765, 145.5, 127.5, 48.75, 14.25, RGB(192, 0, 0), True, ppAlignCenter
    PutText pg, "→", 731.25, 145.5, 33, 48.75, 20.25, RGB(0, 111, 96), True, ppAlignCenter
    Panel pg, msoShapeRectangle, 588.75, 230.25, 318.75, 85.5, RGB(241, 245, 248), -1, 0.8
    PutText pg, "共有フォルダ内のログの例", 603.75, 235.5, 294, 22.5, 13.5, RGB(73, 69, 99), True, ppAlignLeft
    PutText pg, "├  20261214_集計エラー.log", 603.75, 260.25, 292.5, 21, 13.5, RGB(37, 33, 61), False, ppAlignLeft
    PutText pg, "└  20261214_集計エラー_002.log", 603.75, 282.75, 292.5, 24.75, 13.5, RGB(0, 111, 96), True, ppAlignLeft
    Panel pg, msoShapeRectangle, 588.75, 343.5, 318.75, 82.5, RGB(228, 245, 239), -1, 0.8
    PutText pg, "対応済みログの移動先", 602.25, 351, 292.5, 27, 13.5, RGB(0, 111, 96), True, ppAlignLeft
    PutText pg, "共有フォルダ  →  集計エラー", 602.25, 381.75, 292.5, 31.5, 15.75, RGB(37, 33, 61), True, ppAlignLeft
    Panel pg, msoShapeRectangle, 46.5, 449.25, 866.25, 45.75, RGB(228, 245, 239), -1, 0.8
    Panel pg, msoShapeRectangle, 46.5, 449.25, 4.5, 45.75, RGB(0, 111, 96), -1, 0.8
    PutText pg, "［ログ確認］のままでも、新しいログが増えることがあります。ログ確認中でも、通常対応は可能です。", 63.75, 450, 836.25, 44.25, 12.6, RGB(0, 111, 96), True, ppAlignLeft
    JumpArea pg, book.Slides(3), 430.56, 6.48, 154.08, 36.72
    JumpArea pg, book.Slides(12), 594.72, 6.48, 154.08, 36.72
    JumpArea pg, book.Slides(2), 43.2, 504.72, 68.4, 30.96
End Sub

Private Sub DrawPage17(ByVal pg As Slide, ByVal book As Presentation)
    PutText pg, "作業担当者向け", 46.8, 11.88, 331.2, 23.76, 12.4, RGB(8, 108, 93), True, ppAlignLeft
    Rule pg, 46.8, 46.08, 866.16, 0, DIVIDER, 1
    PutText pg, "01  依頼フォーム", 430.56, 12.24, 154.08, 23.76, 11.6, MUTED, False, ppAlignCenter
    PutText pg, "02  集計用Excel", 594.72, 12.24, 154.08, 23.76, 11.6, MUTED, False, ppAlignCenter
    PutText pg, "03  作業用Excel", 758.88, 12.24, 154.08, 23.76, 11.6, RGB(8, 108, 93), True, ppAlignCenter
    Panel pg, msoShapeRectangle, 763.2, 43.7, 145.44, 3.24, RGB(8, 108, 93), -1, 0.8
    PutText pg, "よく起きるエラーの原因と対処法", 44.64, 57.1, 871.2, 48.96, 27, INK, True, ppAlignLeft
    Rule pg, 46.8, 504.36, 866.16, 0, DIVIDER, 1
    PutText pg, "目次へ", 46.8, 509.04, 57.6, 19.44, 10.7, RGB(8, 108, 93), True, ppAlignLeft
    PutText pg, "CSVはテキストエディターで開き、内容を確認したら保存せずに閉じてください。", 116.64, 509.04, 658.8, 19.44, 9.6, MUTED, False, ppAlignLeft
    PutText pg, "17   /   22", 819.36, 507.6, 93.6, 22.32, 11.6, BODY, True, ppAlignRight
    Panel pg, msoShapeRectangle, 46.5, 386.25, 867, 36, RGB(230, 246, 241), vbWhite, 0.8
    PutText pg, "再集計するには、集計用Excelを閉じ、マクロを有効にして書き込み可能な状態で開き直します。", 58.5, 386.25, 855, 36, 12.75, RGB(0, 100, 85), True, ppAlignLeft
    Panel pg, msoShapeRectangle, 46.5, 109.5, 66, 33.75, RGB(0, 110, 96), vbWhite, 0.8
    PutText pg, "区分", 46.5, 109.5, 66, 33.75, 15, vbWhite, True, ppAlignCenter
    Panel pg, msoShapeRectangle, 112.5, 109.5, 185.25, 33.75, RGB(0, 110, 96), vbWhite, 0.8
    PutText pg, "主な原因", 121.5, 109.5, 176.25, 33.75, 15, vbWhite, True, ppAlignLeft
    Panel pg, msoShapeRectangle, 521.25, 109.5, 392.25, 33.75, RGB(0, 110, 96), vbWhite, 0.8
    PutText pg, "確認後の対応", 530.25, 109.5, 383.25, 33.75, 15, vbWhite, True, ppAlignLeft
    Panel pg, msoShapeRectangle, 46.5, 143.25, 66, 73.5, RGB(216, 241, 234), vbWhite, 0.8
    PutText pg, "集計", 46.5, 143.25, 66, 73.5, 13.5, RGB(0, 100, 85), True, ppAlignCenter
    Panel pg, msoShapeRectangle, 112.5, 143.25, 185.25, 73.5, RGB(241, 245, 248), vbWhite, 0.8
    PutText pg, "フォルダが見つからない", 121.5, 143.25, 176.25, 73.5, 13.5, RGB(37, 33, 61), False, ppAlignLeft
    Panel pg, msoShapeRectangle, 521.25, 143.25, 392.25, 73.5, RGB(241, 245, 248), vbWhite, 0.8
    PutText pg, "フォルダ名と場所を確認します。見つからなければ" & vbCr & "管理者に復旧を依頼します。復旧後、依頼CSVが" & vbCr & "入っていることを確認して再集計します。", 530.25, 143.25, 383.25, 73.5, 13.5, RGB(37, 33, 61), False, ppAlignLeft
    Panel pg, msoShapeRectangle, 46.5, 216.75, 66, 84, RGB(216, 241, 234), vbWhite, 0.8
    PutText pg, "集計", 46.5, 216.75, 66, 84, 13.5, RGB(0, 100, 85), True, ppAlignCenter
    Panel pg, msoShapeRectangle, 112.5, 216.75, 185.25, 84, RGB(250, 251, 252), vbWhite, 0.8
    PutText pg, "集計シートの見出しが" & vbCr & "正しい名称と異なる", 121.5, 216.75, 176.25, 84, 13.5, RGB(37, 33, 61), False, ppAlignLeft
    Panel pg, msoShapeRectangle, 521.25, 216.75, 392.25, 84, RGB(250, 251, 252), vbWhite, 0.8
    PutText pg, "集計Excelの見出しが、依頼CSVと異なっている場合、" & vbCr & "依頼CSVの見出しと同じ名称に修正します。" & vbCr & "ファイル開きなおし、再集計します。", 530.25, 216.75, 383.25, 84, 13.5, RGB(37, 33, 61), False, ppAlignLeft
    Panel pg, msoShapeRectangle, 297.75, 109.5, 223.5, 33.75, RGB(0, 110, 96), vbWhite, 0.8
    PutText pg, "確認するファイル・場所", 306.75, 109.5, 214.5, 33.75, 15, vbWhite, True, ppAlignLeft
    Panel pg, msoShapeRectangle, 297.75, 143.25, 223.5, 73.5, RGB(241, 245, 248), vbWhite, 0.8
    PutText pg, "集計用Excelと同じ場所の" & vbCr & "「書き込み用」フォルダ", 306.75, 143.25, 214.5, 73.5, 13.5, RGB(21, 88, 119), False, ppAlignLeft
    Panel pg, msoShapeRectangle, 297.75, 217.18, 223.5, 84, RGB(250, 251, 252), vbWhite, 0.8
    PutText pg, "集計用Excel「集計」の1行目" & vbCr & "正常な依頼CSVの1行目", 306.75, 217.18, 214.5, 84, 13.5, RGB(21, 88, 119), False, ppAlignLeft
    Panel pg, msoShapeRectangle, 46.5, 427.5, 867, 69.75, RGB(241, 245, 248), -1, 0.8
    PutText pg, "表にないエラーが発生した場合も、まず集計エラーログを確認してください。" & vbCr & "対処方法が分からない場合は、ログに記載された発生日時・エラー区分・内容を管理者に伝え、対応を相談してください。", 46.5, 427.5, 867, 69.75, 12.75, RGB(36, 55, 81), True, ppAlignLeft
    Panel pg, msoShapeRectangle, 46.5, 300.75, 66, 78.75, RGB(224, 235, 248), vbWhite, 0.8
    PutText pg, "移動", 46.5, 300.75, 66, 78.75, 13.5, RGB(22, 86, 138), True, ppAlignCenter
    Panel pg, msoShapeRectangle, 112.5, 300.75, 185.25, 78.75, RGB(241, 245, 248), vbWhite, 0.8
    PutText pg, "他の利用者がCSVを" & vbCr & "開いている", 121.5, 300.75, 176.25, 78.75, 13.5, RGB(37, 33, 61), False, ppAlignLeft
    Panel pg, msoShapeRectangle, 297.75, 300.75, 223.5, 78.75, RGB(241, 245, 248), vbWhite, 0.8
    PutText pg, "「書き込み用」フォルダ内の" & vbCr & "ログに記載されたCSV", 306.75, 300.75, 214.5, 78.75, 13.5, RGB(21, 88, 119), False, ppAlignLeft
    Panel pg, msoShapeRectangle, 521.25, 300.75, 392.25, 78.75, RGB(241, 245, 248), vbWhite, 0.8
    PutText pg, "利用者にCSVを保存せずに閉じてもらい、再集計します。", 530.25, 300.75, 383.25, 78.75, 13.5, RGB(37, 33, 61), False, ppAlignLeft
    JumpArea pg, book.Slides(3), 430.56, 6.48, 154.08, 36.72
    JumpArea pg, book.Slides(12), 594.72, 6.48, 154.08, 36.72
    JumpArea pg, book.Slides(2), 43.2, 504.72, 68.4, 30.96
End Sub

Private Sub DrawPage18(ByVal pg As Slide, ByVal book As Presentation)
    PutText pg, "作業担当者向け", 46.8, 11.88, 331.2, 23.76, 12.4, RGB(8, 108, 93), True, ppAlignLeft
    Rule pg, 46.8, 46.08, 866.16, 0, DIVIDER, 1
    PutText pg, "01  依頼フォーム", 430.56, 12.24, 154.08, 23.76, 11.6, MUTED, False, ppAlignCenter
    PutText pg, "02  集計用Excel", 594.72, 12.24, 154.08, 23.76, 11.6, MUTED, False, ppAlignCenter
    PutText pg, "03  作業用Excel", 758.88, 12.24, 154.08, 23.76, 11.6, RGB(8, 108, 93), True, ppAlignCenter
    Panel pg, msoShapeRectangle, 763.2, 43.7, 145.44, 3.24, RGB(8, 108, 93), -1, 0.8
    PutText pg, "D列の「対応状況」で、自分が選べる依頼を見分ける", 44.64, 57.1, 871.2, 48.96, 30, INK, True, ppAlignLeft
    Rule pg, 46.8, 504.36, 866.16, 0, DIVIDER, 1
    PutText pg, "目次へ", 46.8, 509.04, 57.6, 19.44, 10.7, RGB(8, 108, 93), True, ppAlignLeft
    PutText pg, "Excelの画面はVBAをもとにした再現例です。データは架空です。", 116.64, 509.04, 658.8, 19.44, 9.6, MUTED, False, ppAlignLeft
    PutText pg, "18   /   22", 819.36, 507.6, 93.6, 22.32, 11.6, BODY, True, ppAlignRight
    PutText pg, "下の例では、自分の対応中の依頼が1件あるため、完了にできる2行目だけが「選択可」です。", 49.68, 112.32, 864, 32.4, 16.2, BODY, False, ppAlignLeft
    PutText pg, "黄色は自分の担当", 684.72, 154.08, 234, 33.12, 17.6, RGB(8, 108, 93), True, ppAlignLeft
    PutText pg, "対応を終えたら、この行を", 684.72, 195.12, 236.88, 25.92, 14.1, BODY, False, ppAlignLeft
    PutText pg, "選び、完了を確定します。", 684.72, 221.04, 236.88, 25.92, 14.1, BODY, False, ppAlignLeft
    PutText pg, "他の人の担当", 684.72, 265.68, 234, 33.12, 17.6, RGB(8, 108, 93), True, ppAlignLeft
    PutText pg, "「対応中（他）」と担当者の", 684.72, 305.28, 236.16, 25.56, 13.7, BODY, False, ppAlignLeft
    PutText pg, "アカウント名が表示されます。", 684.72, 330.84, 236.16, 25.56, 13.7, BODY, False, ppAlignLeft
    PutText pg, "自分では完了にできません。", 684.72, 356.4, 236.16, 25.56, 13.7, BODY, False, ppAlignLeft
    PutText pg, "「対応中（担当不明）」の行は、チーム内で確認をしてください。「完了」の行は最下段へ移動し一覧に残ります。", 50.4, 390.24, 863.28, 28.8, 15, BODY, False, ppAlignLeft
    Panel pg, msoShapeRectangle, 46.8, 447.12, 866.16, 46.08, RGB(255, 241, 228), -1, 0.8
    Panel pg, msoShapeRectangle, 46.8, 447.12, 4.68, 46.08, ORANGE, -1, 0.8
    PutText pg, "「対応中（自分）」が1件でも残っている間は、対応漏れを防ぐため新しい依頼を選択できません。", 65.52, 447.48, 837.36, 44.64, 14.2, ORANGE, True, ppAlignLeft
    PhotoSlot pg, "対応状況", 48.96, 159.84, 611.28, 192.49, 16
    JumpArea pg, book.Slides(3), 430.56, 6.48, 154.08, 36.72
    JumpArea pg, book.Slides(12), 594.72, 6.48, 154.08, 36.72
    JumpArea pg, book.Slides(2), 43.2, 504.72, 68.4, 30.96
    MarkBox pg, 262.91, 219.02, 243.86, 26.01, RGB(8, 108, 93), 2, 0.13
End Sub

Private Sub DrawPage19(ByVal pg As Slide, ByVal book As Presentation)
    PutText pg, "作業担当者向け", 46.8, 11.88, 331.2, 23.76, 12.4, RGB(8, 108, 93), True, ppAlignLeft
    Rule pg, 46.8, 46.08, 866.16, 0, DIVIDER, 1
    PutText pg, "01  依頼フォーム", 430.56, 12.24, 154.08, 23.76, 11.6, MUTED, False, ppAlignCenter
    PutText pg, "02  集計用Excel", 594.72, 12.24, 154.08, 23.76, 11.6, MUTED, False, ppAlignCenter
    PutText pg, "03  作業用Excel", 758.88, 12.24, 154.08, 23.76, 11.6, RGB(8, 108, 93), True, ppAlignCenter
    Panel pg, msoShapeRectangle, 763.2, 43.7, 145.44, 3.24, RGB(8, 108, 93), -1, 0.8
    PutText pg, "右にスクロールして、宛先と依頼内容を確認する", 44.64, 57.1, 871.2, 48.96, 30, INK, True, ppAlignLeft
    Rule pg, 46.8, 504.36, 866.16, 0, DIVIDER, 1
    PutText pg, "目次へ", 46.8, 509.04, 57.6, 19.44, 10.7, RGB(8, 108, 93), True, ppAlignLeft
    PutText pg, "Excelの画面はVBAをもとにした再現例です。データは架空です。", 116.64, 509.04, 658.8, 19.44, 9.6, MUTED, False, ppAlignLeft
    PutText pg, "19   /   22", 819.36, 507.6, 93.6, 22.32, 11.6, BODY, True, ppAlignRight
    PutText pg, "左側のA" & ChrW(&H301C) & "E列と見出し行は固定されます。横にスクロールしながら、同じ行の内容を確認します。", 49.68, 112.32, 864, 31.68, 16, BODY, False, ppAlignLeft
    PutText pg, "依頼者と宛先", 49.68, 165.6, 259.2, 33.12, 18.8, RGB(8, 108, 93), True, ppAlignLeft
    PutText pg, "H" & ChrW(&H301C) & "L列で依頼者・依頼No.・", 49.68, 207.36, 282.96, 25.92, 14.6, BODY, False, ppAlignLeft
    PutText pg, "組織・CA名・出社状況を確認。", 49.68, 233.28, 282.96, 25.92, 14.6, BODY, False, ppAlignLeft
    PutText pg, "代理CA名はM" & ChrW(&H301C) & "T列にあります。", 49.68, 259.2, 282.96, 25.92, 14.6, BODY, False, ppAlignLeft
    Rule pg, 48.96, 306, 861.12, 0, DIVIDER, 1
    PutText pg, "依頼内容と日程", 49.68, 319.68, 280.8, 33.12, 18.8, RGB(8, 108, 93), True, ppAlignLeft
    PutText pg, "U" & ChrW(&H301C) & "Y列でオプション、メールメモ、", 49.68, 360, 291.6, 25.2, 13.7, BODY, False, ppAlignLeft
    PutText pg, "処理日時、期日または面接日程、", 49.68, 385.2, 291.6, 25.2, 13.7, BODY, False, ppAlignLeft
    PutText pg, "タイプを確認します。", 49.68, 410.4, 291.6, 25.2, 13.7, BODY, False, ppAlignLeft
    Panel pg, msoShapeRectangle, 46.8, 455.04, 866.16, 46.08, RGB(230, 245, 240), -1, 0.8
    Panel pg, msoShapeRectangle, 46.8, 455.04, 4.68, 46.08, RGB(8, 108, 93), -1, 0.8
    PutText pg, "同じ依頼者・CAの案件が複数あるときは、依頼No.や日時を見比べてから選択します。", 65.52, 455.4, 837.36, 44.64, 14.9, RGB(8, 108, 93), True, ppAlignLeft
    PhotoSlot pg, "宛先", 341.28, 157.68, 566.64, 129.96, 16
    PhotoSlot pg, "依頼内容", 341.28, 324.72, 566.64, 104.5, 16
    JumpArea pg, book.Slides(3), 430.56, 6.48, 154.08, 36.72
    JumpArea pg, book.Slides(12), 594.72, 6.48, 154.08, 36.72
    JumpArea pg, book.Slides(2), 43.2, 504.72, 68.4, 30.96
End Sub

Private Sub DrawPage20(ByVal pg As Slide, ByVal book As Presentation)
    PutText pg, "作業担当者向け", 46.8, 11.88, 331.2, 23.76, 12.4, RGB(8, 108, 93), True, ppAlignLeft
    Rule pg, 46.8, 46.08, 866.16, 0, DIVIDER, 1
    PutText pg, "01  依頼フォーム", 430.56, 12.24, 154.08, 23.76, 11.6, MUTED, False, ppAlignCenter
    PutText pg, "02  集計用Excel", 594.72, 12.24, 154.08, 23.76, 11.6, MUTED, False, ppAlignCenter
    PutText pg, "03  作業用Excel", 758.88, 12.24, 154.08, 23.76, 11.6, RGB(8, 108, 93), True, ppAlignCenter
    Panel pg, msoShapeRectangle, 763.2, 43.7, 145.44, 3.24, RGB(8, 108, 93), -1, 0.8
    PutText pg, "担当する依頼を選ぶ", 44.64, 57.1, 871.2, 48.96, 30, INK, True, ppAlignLeft
    Rule pg, 46.8, 504.36, 866.16, 0, DIVIDER, 1
    PutText pg, "目次へ", 46.8, 509.04, 57.6, 19.44, 10.7, RGB(8, 108, 93), True, ppAlignLeft
    PutText pg, "Excelの画面はVBAをもとにした再現例です。データは架空です。", 116.64, 509.04, 658.8, 19.44, 9.6, MUTED, False, ppAlignLeft
    PutText pg, "20   /   22", 819.36, 507.6, 93.6, 22.32, 11.6, BODY, True, ppAlignRight
    Panel pg, msoShapeOval, 49.68, 126.72, 27.36, 27.36, RGB(8, 108, 93), -1, 0.8
    PutText pg, "1", 49.68, 126.36, 27.36, 27.36, 13, vbWhite, True, ppAlignCenter
    PutText pg, "［選択開始］を押す", 87.84, 123.84, 311.76, 33.12, 18, INK, True, ppAlignLeft
    PutText pg, "新しい依頼を選べない場合は、D列の", 87.84, 159.84, 357.84, 26.64, 15, BODY, False, ppAlignLeft
    PutText pg, "「対応中（自分）」をすべて完了にします。", 87.84, 186.48, 357.84, 26.64, 15, BODY, False, ppAlignLeft
    Rule pg, 49.68, 230.4, 859.68, 0, DIVIDER, 1
    Panel pg, msoShapeOval, 49.68, 245.52, 27.36, 27.36, RGB(8, 108, 93), -1, 0.8
    PutText pg, "2", 49.68, 245.16, 27.36, 27.36, 13, vbWhite, True, ppAlignCenter
    PutText pg, "C列の「選択可」をクリック", 87.84, 242.64, 358.56, 33.12, 17.9, INK, True, ppAlignLeft
    PutText pg, "未対応の行を複数選べます。選択中は", 87.84, 278.64, 349.2, 25.92, 15, BODY, False, ppAlignLeft
    PutText pg, "自動更新が止まり、［更新］で選択が解除されます。", 87.84, 304.56, 349.2, 25.92, 12.75, BODY, False, ppAlignLeft
    Rule pg, 49.68, 342, 859.68, 0, DIVIDER, 1
    Panel pg, msoShapeOval, 49.68, 356.4, 27.36, 27.36, RGB(8, 108, 93), -1, 0.8
    PutText pg, "3", 49.68, 356.04, 27.36, 27.36, 13, vbWhite, True, ppAlignCenter
    PutText pg, "緑色の「選択済」を確認", 87.84, 353.52, 364.32, 33.12, 18, INK, True, ppAlignLeft
    PutText pg, "担当はまだ確定していません。選択を", 87.84, 390.24, 351.36, 25.2, 15, BODY, False, ppAlignLeft
    PutText pg, "取り消すには、同じ行のC列をもう一度押します。", 87.84, 415.44, 351.36, 25.2, 13.5, BODY, False, ppAlignLeft
    Panel pg, msoShapeRectangle, 46.8, 455.76, 866.16, 46.08, RGB(255, 241, 228), -1, 0.8
    Panel pg, msoShapeRectangle, 46.8, 455.76, 4.68, 46.08, ORANGE, -1, 0.8
    PutText pg, "同じ依頼を複数の人が選んでも、確定時に担当を再確認し、先に確定した人だけが担当します。" & vbCr & "ポップアップで「スキップ」が表示されたら、作業を始める前に［更新］を押し、D列で担当者を確認してください。", 65.52, 456.12, 837.36, 44.64, 13.5, ORANGE, True, ppAlignLeft
    PhotoSlot pg, "選択開始", 452.16, 117.36, 457.2, 105.06, 16
    PhotoSlot pg, "選択可", 452.16, 241.92, 457.2, 84.24, 16
    PhotoSlot pg, "選択済", 452.16, 353.52, 457.2, 84.24, 16
    JumpArea pg, book.Slides(3), 430.56, 6.48, 154.08, 36.72
    JumpArea pg, book.Slides(12), 594.72, 6.48, 154.08, 36.72
    JumpArea pg, book.Slides(2), 43.2, 504.72, 68.4, 30.96
    MarkBox pg, 536.79, 132.44, 74.42, 27.72, HIGHLIGHT, 2, 0.13
    MarkBox pg, 612.18, 285.69, 53.99, 19.46, HIGHLIGHT, 2, 0.13
    MarkBox pg, 612.18, 397.29, 53.99, 19.46, HIGHLIGHT, 2, 0.13
End Sub

Private Sub DrawPage21(ByVal pg As Slide, ByVal book As Presentation)
    PutText pg, "作業担当者向け", 46.8, 11.88, 331.2, 23.76, 12.4, RGB(8, 108, 93), True, ppAlignLeft
    Rule pg, 46.8, 46.08, 866.16, 0, DIVIDER, 1
    PutText pg, "01  依頼フォーム", 430.56, 12.24, 154.08, 23.76, 11.6, MUTED, False, ppAlignCenter
    PutText pg, "02  集計用Excel", 594.72, 12.24, 154.08, 23.76, 11.6, MUTED, False, ppAlignCenter
    PutText pg, "03  作業用Excel", 758.88, 12.24, 154.08, 23.76, 11.6, RGB(8, 108, 93), True, ppAlignCenter
    Panel pg, msoShapeRectangle, 763.2, 43.7, 145.44, 3.24, RGB(8, 108, 93), -1, 0.8
    PutText pg, "必要な備考を入力し、担当開始を確定する", 44.64, 57.1, 871.2, 48.96, 30, INK, True, ppAlignLeft
    Rule pg, 46.8, 504.36, 866.16, 0, DIVIDER, 1
    PutText pg, "目次へ", 46.8, 509.04, 57.6, 19.44, 10.7, RGB(8, 108, 93), True, ppAlignLeft
    PutText pg, "Excelの画面はVBAをもとにした再現例です。データは架空です。", 116.64, 509.04, 658.8, 19.44, 9.6, MUTED, False, ppAlignLeft
    PutText pg, "21   /   22", 819.36, 507.6, 93.6, 22.32, 11.6, BODY, True, ppAlignRight
    Panel pg, msoShapeOval, 49.68, 300.96, 27.36, 27.36, RGB(8, 108, 93), -1, 0.8
    PutText pg, "1", 49.68, 300.6, 27.36, 27.36, 13, vbWhite, True, ppAlignCenter
    PutText pg, "備考があればE列に入力する。備考欄は任意入力です。" & vbTab, 87.84, 298.08, 429.84, 33.12, 17.4, INK, True, ppAlignLeft
    PutText pg, "入力後は［Enter］でセルの編集を終えます。", 86.4, 332.64, 446.4, 25.2, 14.7, BODY, False, ppAlignLeft
    Panel pg, msoShapeOval, 49.68, 367.92, 27.36, 27.36, RGB(8, 108, 93), -1, 0.8
    PutText pg, "2", 49.68, 367.56, 27.36, 27.36, 13, vbWhite, True, ppAlignCenter
    PutText pg, "［選択を確定］を押す", 87.84, 365.04, 450.72, 33.12, 17.4, INK, True, ppAlignLeft
    PutText pg, "担当開始だけなら、確認画面を挟まずに処理されます。", 86.4, 397.44, 555.84, 23.98, 13.4, BODY, False, ppAlignLeft
    PutText pg, "担当開始の件数と、D列の「対応中（自分）」を確認します。", 86.4, 421.42, 555.84, 23.98, 13.4, BODY, False, ppAlignLeft
    Panel pg, msoShapeRectangle, 46.8, 455.76, 866.16, 46.08, RGB(230, 245, 240), -1, 0.8
    Panel pg, msoShapeRectangle, 46.8, 455.76, 4.68, 46.08, RGB(8, 108, 93), -1, 0.8
    PutText pg, "備考欄は「メンション不要」など状況に応じて、フリー入力が可能です。", 65.52, 456.12, 837.36, 44.64, 13.6, RGB(8, 108, 93), True, ppAlignLeft
    PhotoSlot pg, "担当開始", 49.68, 126.72, 858.96, 158.27, 16
    PhotoSlot pg, "確定結果", 622.08, 309.6, 286.56, 106.1, 16
    JumpArea pg, book.Slides(3), 430.56, 6.48, 154.08, 36.72
    JumpArea pg, book.Slides(12), 594.72, 6.48, 154.08, 36.72
    JumpArea pg, book.Slides(2), 43.2, 504.72, 68.4, 30.96
    MarkBox pg, 695.73, 208.96, 209.26, 37.47, RGB(8, 108, 93), 2, 0.13
    MarkBox pg, 207.77, 155.96, 138.9, 49.34, HIGHLIGHT, 2, 0.13
End Sub

Private Sub DrawPage22(ByVal pg As Slide, ByVal book As Presentation)
    PutText pg, "作業担当者向け", 46.8, 11.88, 331.2, 23.76, 12.4, RGB(8, 108, 93), True, ppAlignLeft
    Rule pg, 46.8, 46.08, 866.16, 0, DIVIDER, 1
    PutText pg, "01  依頼フォーム", 430.56, 12.24, 154.08, 23.76, 11.6, MUTED, False, ppAlignCenter
    PutText pg, "02  集計用Excel", 594.72, 12.24, 154.08, 23.76, 11.6, MUTED, False, ppAlignCenter
    PutText pg, "03  作業用Excel", 758.88, 12.24, 154.08, 23.76, 11.6, RGB(8, 108, 93), True, ppAlignCenter
    Panel pg, msoShapeRectangle, 763.2, 43.7, 145.44, 3.24, RGB(8, 108, 93), -1, 0.8
    PutText pg, "対応を終えたら、自分の担当分を完了にする", 44.64, 57.1, 871.2, 48.96, 30, INK, True, ppAlignLeft
    Rule pg, 46.8, 504.36, 866.16, 0, DIVIDER, 1
    PutText pg, "目次へ", 46.8, 509.04, 57.6, 19.44, 10.7, RGB(8, 108, 93), True, ppAlignLeft
    PutText pg, "Excelの画面はVBAをもとにした再現例です。データは架空です。", 116.64, 509.04, 658.8, 19.44, 9.6, MUTED, False, ppAlignLeft
    PutText pg, "22   /   22", 819.36, 507.6, 93.6, 22.32, 11.6, BODY, True, ppAlignRight
    Panel pg, msoShapeOval, 49.68, 128.88, 27.36, 27.36, RGB(8, 108, 93), -1, 0.8
    PutText pg, "1", 49.68, 128.52, 27.36, 27.36, 13, vbWhite, True, ppAlignCenter
    PutText pg, "［選択開始］を押して対象行を選ぶ", 87.84, 126, 473.04, 33.12, 18, INK, True, ppAlignLeft
    PutText pg, "「対応中（自分）」の行でC列の「選択可」を押します。", 86.4, 161.28, 481.68, 25.92, 14.7, BODY, False, ppAlignLeft
    PutText pg, "備考を更新する場合は、確定前にE列を編集します。", 86.4, 187.2, 481.68, 25.92, 14.7, BODY, False, ppAlignLeft
    Panel pg, msoShapeOval, 49.68, 231.84, 27.36, 27.36, RGB(8, 108, 93), -1, 0.8
    PutText pg, "2", 49.68, 231.48, 27.36, 27.36, 13, vbWhite, True, ppAlignCenter
    PutText pg, "［選択を確定］を押して件数を確認", 87.84, 228.96, 483.12, 33.12, 18, INK, True, ppAlignLeft
    PutText pg, "完了件数が合っていれば［はい］を押します。", 86.4, 264.24, 482.4, 25.92, 14.7, BODY, False, ppAlignLeft
    PutText pg, "［いいえ］で選択中の画面に戻れます。", 86.4, 290.16, 482.4, 25.92, 14.7, BODY, False, ppAlignLeft
    Rule pg, 49.68, 328.32, 860.4, 0, DIVIDER, 1
    Panel pg, msoShapeOval, 49.68, 351.36, 27.36, 27.36, RGB(8, 108, 93), -1, 0.8
    PutText pg, "3", 49.68, 351, 27.36, 27.36, 13, vbWhite, True, ppAlignCenter
    PutText pg, "［確定結果］とD列を確認", 87.84, 348.48, 342, 33.12, 17.5, INK, True, ppAlignLeft
    PutText pg, "完了件数を確認し、一覧で対象の行が", 86.4, 385.2, 349.2, 25.92, 14.4, BODY, False, ppAlignLeft
    PutText pg, "「完了」になったことを確かめます。", 86.4, 411.12, 349.2, 25.92, 14.4, BODY, False, ppAlignLeft
    Panel pg, msoShapeRectangle, 46.8, 455.76, 866.16, 46.08, RGB(230, 245, 240), -1, 0.8
    Panel pg, msoShapeRectangle, 46.8, 455.76, 4.68, 46.08, RGB(8, 108, 93), -1, 0.8
    PutText pg, "自分の担当がすべて完了すると、次の未対応の依頼を選択できるようになります。集計用には次の取込で「済」と反映されます。", 65.52, 456.12, 837.36, 44.64, 13.45, RGB(8, 108, 93), True, ppAlignLeft
    PhotoSlot pg, "完了の確認", 561.6, 142.56, 346.32, 138.53, 16
    PhotoSlot pg, "完了後の一覧", 455.04, 349.2, 453.6, 83.58, 16
    JumpArea pg, book.Slides(3), 430.56, 6.48, 154.08, 36.72
    JumpArea pg, book.Slides(12), 594.72, 6.48, 154.08, 36.72
    JumpArea pg, book.Slides(2), 43.2, 504.72, 68.4, 30.96
    MarkBox pg, 752.78, 245.55, 72.1, 29.61, HIGHLIGHT, 2, 0.13
    MarkBox pg, 667.85, 412.41, 126.91, 19.3, RGB(8, 108, 93), 2, 0.13
End Sub


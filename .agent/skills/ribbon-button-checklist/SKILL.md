---
name: ribbon-button-checklist
description: Checklist bắt buộc khi thêm mới hoặc chỉnh sửa button/splitButton/toggleButton/menu trên Excel Ribbon của ExcelSupport, đảm bảo đồng bộ hiển thị, cài đặt ẩn/hiện (Settings) và Localization (vi/en/ja).
---

# Quy Chuẩn Khi Thêm Mới Hoặc Chỉnh Sửa Control Trên Ribbon

Mỗi khi thêm mới một `button`, `toggleButton`, `splitButton` hoặc `menu` trên Ribbon trong `ExcelSupport`, **BẮT BUỘC** kiểm tra và thực hiện đầy đủ 5 bước sau để không bị sót tính năng ẩn/hiện trong Settings hay thiếu đa ngôn ngữ:

---

## 1. Khai báo trong `Ribbon/CustomRibbon.xml`

Gắn đầy đủ các callback chuẩn (trừ nút cốt lõi không được phép ẩn như `btnToggleTaskPane`, `btnCustomizeRibbon`, `mnuLanguage`):

```xml
<button id='btnMyFeature'
        size='large'
        image='my_feature_icon'
        getVisible='GetControlVisible'
        getLabel='GetRibbonLabel'
        getScreentip='GetRibbonScreentip'
        getSupertip='GetRibbonSupertip'
        onAction='OnMyFeature' />
```

- Với `splitButton` hoặc `menu`: đặt `getVisible='GetControlVisible'` ở thẻ ngoài cùng (`<splitButton>` / `<menu>`), còn `getLabel` đặt ở `<button>` chính bên trong (nếu là `splitButton`).

---

## 2. Đăng ký ẩn/hiện trong `Services/Common/RibbonVisibilityService.cs`

Mở `GetAllControlsMetadata()` và thêm `RibbonControlMetadata` tương ứng vào đúng nhóm (`GroupId`):

```csharp
new()
{
    ControlId = "btnMyFeature",      // PHẢI khớp chính xác id trong CustomRibbon.xml (vd: splitButton thì dùng id của splitButton)
    GroupId = "grpDatabaseTools",    // id của <group> chứa control
    GroupNameKey = "grpDatabaseTools",
    NameKey = "btnMyFeature",        // Key trong Languages/*.json (với splitButton dùng key của button chính bên trong)
    IconEmoji = "🧩"
},
```

> **Lưu ý:** Nếu quên bước này, `GetControlVisible` vẫn chạy nhưng người dùng sẽ **không thấy checkbox** để bật/tắt trong cửa sổ Settings (`RibbonCustomizeDialog`).

---

## 3. Kiểm tra `Views/Common/RibbonCustomizeDialog.xaml.cs` (nếu tạo `<group>` mới)

Nếu thêm một `<group>` hoàn toàn mới vào `CustomRibbon.xml`, cập nhật thêm:
- Thứ tự hiển thị trong `groupOrder` tại `BuildGroupSections()`.
- Icon đại diện `groupIcon` cho `group.Key` mới.

---

## 4. Khai báo Đa Ngôn Ngữ (`Languages/vi.json`, `en.json`, `ja.json`)

Đảm bảo cả 3 file ngôn ngữ đều có đủ các key cho `ControlId` (và `GroupId` nếu là nhóm mới):
- `"btnMyFeature"` (nhãn hiển thị trên Ribbon và trong Settings; nếu có `\n` để xuống dòng trên Ribbon thì `RibbonCustomizeDialog` sẽ tự chuyển thành khoảng trắng)
- `"btnMyFeature_Tip"` / `"btnMyFeature_ScreenTip"`
- `"btnMyFeature_SuperTip"`

---

## 5. Cài đặt Callback trong `Ribbon/RibbonController.cs`

- Cài đặt hàm `onAction` (ví dụ `public void OnMyFeature(IRibbonControl control)`).
- Nếu là `toggleButton`, cài đặt thêm `getPressed` và gọi `InvalidateControl("btnMyFeature")` khi trạng thái thay đổi.
- (Tùy chọn) Nếu tính năng cần tìm nhanh qua `Ctrl+Shift+P`, đăng ký thêm vào `Services/Common/CommandPaletteService.cs`.

//! Shared Windows COM automation helpers for Microsoft Office (Excel / Word) and WPS Office.
//!
//! Centralizes RAII COM initialization, `SafeVariant` lifecycle, `EXCEPINFO` error extraction,
//! `RPC_E_CALL_REJECTED` / `RPC_E_SERVERCALL_RETRYLATER` retry handling, leak-free ROT
//! enumeration (`CoTaskMemFree`), and scoped DISPID caching.

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ComErrorKind {
    EditModeBusy,
    ProtectedOrLocked,
    Other,
}

pub const HR_RPC_E_CALL_REJECTED: u32 = 0x8001_0001;
pub const HR_RPC_E_SERVERCALL_RETRYLATER: u32 = 0x8001_010A;
pub const HR_EXCEL_PROTECTED_OR_LOCKED: u32 = 0x800A_03EC;
pub const HR_WORD_CANNOT_EDIT_RANGE: u32 = 0x800A_1710;
pub const HR_WORD_PROTECTED_COMMAND: u32 = 0x800A_11FD;

/// Classify a Windows COM HRESULT / EXCEPINFO scode into actionable user-facing categories.
pub fn classify_com_hresult(hresult: u32) -> ComErrorKind {
    match hresult {
        HR_RPC_E_CALL_REJECTED | HR_RPC_E_SERVERCALL_RETRYLATER => ComErrorKind::EditModeBusy,
        HR_EXCEL_PROTECTED_OR_LOCKED | HR_WORD_CANNOT_EDIT_RANGE | HR_WORD_PROTECTED_COMMAND => {
            ComErrorKind::ProtectedOrLocked
        }
        _ => ComErrorKind::Other,
    }
}

/// Format a COM invocation error with actionable remediation hints for cell edit mode and
/// worksheet/document protection locks.
pub fn format_com_user_error(action: &str, hresult: u32, detail: Option<&str>) -> String {
    match classify_com_hresult(hresult) {
        ComErrorKind::EditModeBusy => format!(
            "Excel/WPS 正处于单元格编辑状态或存在弹窗（{action} 被拒绝 0x{hresult:08X}），请先按 Esc 或 Enter 退出编辑后重试。"
        ),
        ComErrorKind::ProtectedOrLocked => {
            if let Some(d) = detail {
                format!(
                    "目标单元格、工作表或文档受保护/锁定，无法执行 {action}：{d}（请先取消保护后重试）"
                )
            } else {
                format!(
                    "目标单元格、工作表或文档受保护/锁定，无法执行 {action}（0x{hresult:08X}）。请先取消保护后重试。"
                )
            }
        }
        ComErrorKind::Other => {
            if let Some(d) = detail {
                format!("COM Invoke({action}) failed: {d}")
            } else {
                format!("COM Invoke({action}) failed: 0x{hresult:08X}")
            }
        }
    }
}

#[cfg(windows)]
mod imp {
    use super::format_com_user_error;
    use std::collections::HashMap;
    use std::ffi::OsStr;
    use std::mem::ManuallyDrop;
    use std::os::windows::ffi::OsStrExt;
    use std::time::Duration;
    use windows::core::{BSTR, GUID, PCWSTR};
    use windows::Win32::Foundation::{
        DISP_E_EXCEPTION, RPC_E_CALL_REJECTED, RPC_E_SERVERCALL_RETRYLATER, VARIANT_BOOL,
    };
    use windows::Win32::System::Com::{
        CLSIDFromProgID, CoInitializeEx, CoTaskMemFree, CoUninitialize, CreateBindCtx,
        GetRunningObjectTable, IDispatch, IMoniker, COINIT_APARTMENTTHREADED, DISPATCH_FLAGS,
        DISPATCH_METHOD, DISPATCH_PROPERTYGET, DISPATCH_PROPERTYPUT, DISPPARAMS, EXCEPINFO,
    };
    use windows::Win32::System::Ole::{
        GetActiveObject, SafeArrayGetDim, SafeArrayGetElement, SafeArrayGetLBound,
        SafeArrayGetUBound, DISPID_PROPERTYPUT,
    };
    use windows::Win32::System::Variant::{
        VariantClear, VARIANT, VT_ARRAY, VT_BOOL, VT_BSTR, VT_CY, VT_DATE, VT_DISPATCH, VT_EMPTY,
        VT_ERROR, VT_I2, VT_I4, VT_NULL, VT_R4, VT_R8, VT_VARIANT,
    };

    const LOCALE_USER_DEFAULT: u32 = 0x0400;
    const RETRY_DELAYS_MS: &[u64] = &[40, 80, 160, 320, 500];
    const RESTORE_RETRY_DELAYS_MS: &[u64] = &[60, 120, 250, 400, 600, 800, 1000];

    pub struct ComGuard {
        should_uninit: bool,
    }

    impl ComGuard {
        pub fn init() -> Self {
            unsafe {
                let hr = CoInitializeEx(None, COINIT_APARTMENTTHREADED);
                Self {
                    should_uninit: hr.is_ok(),
                }
            }
        }
    }

    impl Drop for ComGuard {
        fn drop(&mut self) {
            if self.should_uninit {
                unsafe { CoUninitialize() };
            }
        }
    }

    pub struct SafeVariant(pub VARIANT);

    impl SafeVariant {
        pub fn empty() -> Self {
            Self(VARIANT::default())
        }

        pub fn from_str(s: &str) -> Self {
            Self(VARIANT::from(BSTR::from(s)))
        }

        pub fn from_i32(v: i32) -> Self {
            Self(VARIANT::from(v))
        }

        pub fn from_bool(v: bool) -> Self {
            Self(VARIANT::from(v))
        }

        pub fn from_dispatch(d: &IDispatch) -> Self {
            Self(VARIANT::from(d.clone()))
        }

        pub fn as_string(&self) -> Option<String> {
            unsafe {
                let vt = self.0.Anonymous.Anonymous.vt;
                if vt == VT_BSTR {
                    Some(self.0.Anonymous.Anonymous.Anonymous.bstrVal.to_string())
                } else if vt == VT_I4 {
                    Some(self.0.Anonymous.Anonymous.Anonymous.lVal.to_string())
                } else if vt == VT_R8 {
                    Some(self.0.Anonymous.Anonymous.Anonymous.dblVal.to_string())
                } else if vt == VT_EMPTY {
                    Some(String::new())
                } else {
                    None
                }
            }
        }

        pub fn as_i32(&self) -> Option<i32> {
            unsafe {
                let vt = self.0.Anonymous.Anonymous.vt;
                if vt == VT_I4 {
                    Some(self.0.Anonymous.Anonymous.Anonymous.lVal)
                } else if vt == VT_I2 {
                    Some(self.0.Anonymous.Anonymous.Anonymous.iVal as i32)
                } else if vt == VT_R8 {
                    let v = self.0.Anonymous.Anonymous.Anonymous.dblVal;
                    if v.is_finite() && v >= (i32::MIN as f64) && v <= (i32::MAX as f64) {
                        Some(v as i32)
                    } else {
                        None
                    }
                } else {
                    None
                }
            }
        }

        pub fn as_f64(&self) -> Option<f64> {
            unsafe {
                let vt = self.0.Anonymous.Anonymous.vt;
                if vt == VT_R8 {
                    let v = self.0.Anonymous.Anonymous.Anonymous.dblVal;
                    v.is_finite().then_some(v)
                } else if vt == VT_R4 {
                    let v = self.0.Anonymous.Anonymous.Anonymous.fltVal as f64;
                    v.is_finite().then_some(v)
                } else if vt == VT_I4 {
                    Some(self.0.Anonymous.Anonymous.Anonymous.lVal as f64)
                } else if vt == VT_I2 {
                    Some(self.0.Anonymous.Anonymous.Anonymous.iVal as f64)
                } else if vt == VT_CY {
                    Some((self.0.Anonymous.Anonymous.Anonymous.cyVal.int64 as f64) / 10_000.0)
                } else if vt == VT_BSTR {
                    self.0
                        .Anonymous
                        .Anonymous
                        .Anonymous
                        .bstrVal
                        .to_string()
                        .trim()
                        .parse::<f64>()
                        .ok()
                        .filter(|v| v.is_finite())
                } else {
                    None
                }
            }
        }

        pub fn as_bool(&self) -> Option<bool> {
            unsafe {
                let vt = self.0.Anonymous.Anonymous.vt;
                if vt == VT_BOOL {
                    let raw: VARIANT_BOOL = self.0.Anonymous.Anonymous.Anonymous.boolVal;
                    Some(raw.as_bool())
                } else if vt == VT_I4 {
                    Some(self.0.Anonymous.Anonymous.Anonymous.lVal != 0)
                } else {
                    None
                }
            }
        }

        pub fn as_dispatch(&self) -> Option<IDispatch> {
            unsafe {
                if self.0.Anonymous.Anonymous.vt == VT_DISPATCH {
                    self.0
                        .Anonymous
                        .Anonymous
                        .Anonymous
                        .pdispVal
                        .as_ref()
                        .cloned()
                } else {
                    None
                }
            }
        }

        /// Classify a scalar Excel VARIANT (from `Range.Value2` or `Application.Evaluate`)
        /// into `(kind, numeric_value, raw_text)`.
        pub fn classify_excel_scalar(&self) -> (&'static str, Option<f64>, String) {
            unsafe {
                let vt = self.0.Anonymous.Anonymous.vt;
                if vt == VT_EMPTY || vt == VT_NULL {
                    return ("empty", None, String::new());
                }
                if vt == VT_R8 || vt == VT_DATE {
                    let v = self.0.Anonymous.Anonymous.Anonymous.dblVal;
                    if v.is_finite() {
                        return ("number", Some(v), v.to_string());
                    }
                    return ("error", None, "#NUM!".to_string());
                }
                if vt == VT_R4 {
                    let v = self.0.Anonymous.Anonymous.Anonymous.fltVal as f64;
                    if v.is_finite() {
                        return ("number", Some(v), v.to_string());
                    }
                    return ("error", None, "#NUM!".to_string());
                }
                if vt == VT_I4 {
                    let v = self.0.Anonymous.Anonymous.Anonymous.lVal;
                    return ("number", Some(v as f64), v.to_string());
                }
                if vt == VT_I2 {
                    let v = self.0.Anonymous.Anonymous.Anonymous.iVal;
                    return ("number", Some(v as f64), v.to_string());
                }
                if vt == VT_CY {
                    let cy = self.0.Anonymous.Anonymous.Anonymous.cyVal.int64;
                    let v = (cy as f64) / 10_000.0;
                    return ("number", Some(v), v.to_string());
                }
                if vt == VT_BOOL {
                    let b: VARIANT_BOOL = self.0.Anonymous.Anonymous.Anonymous.boolVal;
                    return (
                        "boolean",
                        None,
                        if b.as_bool() {
                            "TRUE".to_string()
                        } else {
                            "FALSE".to_string()
                        },
                    );
                }
                if vt == VT_BSTR {
                    let s = self.0.Anonymous.Anonymous.Anonymous.bstrVal.to_string();
                    if s.is_empty() {
                        return ("empty", None, String::new());
                    }
                    return ("string", None, s);
                }
                if vt == VT_ERROR {
                    let scode = self.0.Anonymous.Anonymous.Anonymous.scode as u32;
                    let err_text = match scode {
                        0x800A07D0 => "#NULL!",
                        0x800A07D7 => "#DIV/0!",
                        0x800A07DF => "#VALUE!",
                        0x800A07E7 => "#REF!",
                        0x800A07ED => "#NAME?",
                        0x800A07F4 => "#NUM!",
                        0x800A07FA => "#N/A",
                        _ => "#ERROR!",
                    };
                    return ("error", None, err_text.to_string());
                }
                if (vt.0 & VT_ARRAY.0) != 0 {
                    return ("multiCell", None, String::new());
                }
                ("unresolved", None, String::new())
            }
        }

        /// Bulk-read formulas from a Range.Formula / Range.Formula2 VARIANT:
        /// - Single cell -> VT_BSTR -> vec![(1, 1, formula)]
        /// - Multi-cell area -> VT_ARRAY | VT_VARIANT (2D 1-based SAFEARRAY) -> vec![(relRow, relCol, formula)]
        pub fn extract_formula_grid(&self) -> Option<Vec<(i32, i32, String)>> {
            unsafe {
                let vt = self.0.Anonymous.Anonymous.vt;
                if vt == VT_BSTR {
                    let s = self.0.Anonymous.Anonymous.Anonymous.bstrVal.to_string();
                    return Some(vec![(1, 1, s)]);
                }
                if vt == (VT_ARRAY | VT_VARIANT) {
                    let psa = self.0.Anonymous.Anonymous.Anonymous.parray;
                    if psa.is_null() {
                        return Some(Vec::new());
                    }
                    let dim = SafeArrayGetDim(psa);
                    if dim == 2 {
                        let r_lo = SafeArrayGetLBound(psa, 1).ok()?;
                        let r_hi = SafeArrayGetUBound(psa, 1).ok()?;
                        let c_lo = SafeArrayGetLBound(psa, 2).ok()?;
                        let c_hi = SafeArrayGetUBound(psa, 2).ok()?;
                        let mut grid = Vec::with_capacity(
                            ((r_hi - r_lo + 1) * (c_hi - c_lo + 1)).max(0) as usize,
                        );
                        for r in r_lo..=r_hi {
                            for c in c_lo..=c_hi {
                                let indices = [r, c];
                                let mut elem = SafeVariant::empty();
                                if SafeArrayGetElement(
                                    psa,
                                    indices.as_ptr(),
                                    &mut elem.0 as *mut VARIANT as *mut core::ffi::c_void,
                                )
                                .is_ok()
                                {
                                    if let Some(s) = elem.as_string() {
                                        if s.starts_with('=') {
                                            grid.push((r - r_lo + 1, c - c_lo + 1, s));
                                        }
                                    }
                                }
                            }
                        }
                        return Some(grid);
                    }
                }
                None
            }
        }
    }

    impl Drop for SafeVariant {
        fn drop(&mut self) {
            unsafe {
                let _ = VariantClear(&mut self.0);
            }
        }
    }

    /// Scoped DISPID cache tied to the lifetime of a single borrowed `IDispatch`.
    /// Prevents repeated `GetIDsOfNames` IPC round-trips inside tight collection loops
    /// without ever risking stale COM pointer reuse across calls.
    pub struct DispCache<'a> {
        disp: &'a IDispatch,
        ids: HashMap<&'static str, i32>,
    }

    impl<'a> DispCache<'a> {
        pub fn new(disp: &'a IDispatch) -> Self {
            Self {
                disp,
                ids: HashMap::new(),
            }
        }

        fn dispid(&mut self, name: &'static str) -> Result<i32, String> {
            if let Some(&id) = self.ids.get(name) {
                return Ok(id);
            }
            let id = get_dispid(self.disp, name)?;
            self.ids.insert(name, id);
            Ok(id)
        }

        pub fn get_indexed(
            &mut self,
            name: &'static str,
            mut args: Vec<SafeVariant>,
        ) -> Result<SafeVariant, String> {
            let dispid = self.dispid(name)?;
            invoke_dispid(
                self.disp,
                dispid,
                name,
                DISPATCH_PROPERTYGET | DISPATCH_METHOD,
                &mut args,
                false,
            )
        }
    }

    pub fn to_wide_null(s: &str) -> Vec<u16> {
        OsStr::new(s)
            .encode_wide()
            .chain(std::iter::once(0))
            .collect()
    }

    fn is_retryable_com_busy(err: &windows::core::Error) -> bool {
        let code = err.code();
        code == RPC_E_CALL_REJECTED || code == RPC_E_SERVERCALL_RETRYLATER
    }

    pub fn get_dispid(disp: &IDispatch, name: &str) -> Result<i32, String> {
        let mut wide = to_wide_null(name);
        let mut dispid: i32 = 0;
        let ptr = PCWSTR(wide.as_mut_ptr());
        let mut attempt = 0usize;
        loop {
            let res = unsafe {
                disp.GetIDsOfNames(&GUID::zeroed(), &ptr, 1, LOCALE_USER_DEFAULT, &mut dispid)
            };
            match res {
                Ok(()) => return Ok(dispid),
                Err(e) if is_retryable_com_busy(&e) && attempt < RETRY_DELAYS_MS.len() => {
                    std::thread::sleep(Duration::from_millis(RETRY_DELAYS_MS[attempt]));
                    attempt += 1;
                }
                Err(e) => {
                    let hr = e.code().0 as u32;
                    return Err(format_com_user_error(
                        name,
                        hr,
                        Some(&format!("GetIDsOfNames failed: {e}")),
                    ));
                }
            }
        }
    }

    fn take_excepinfo_detail(excep: &mut EXCEPINFO) -> (u32, Option<String>) {
        // Fill deferred exception info if provided by the COM server
        if let Some(fill) = excep.pfnDeferredFillIn {
            unsafe {
                let _ = fill(excep as *mut EXCEPINFO);
            }
        }
        let source = excep.bstrSource.to_string();
        let desc = excep.bstrDescription.to_string();
        let scode = excep.scode as u32;
        unsafe {
            ManuallyDrop::drop(&mut excep.bstrSource);
            ManuallyDrop::drop(&mut excep.bstrDescription);
            ManuallyDrop::drop(&mut excep.bstrHelpFile);
        }
        let desc_trimmed = desc.trim();
        let src_trimmed = source.trim();
        let detail = if !desc_trimmed.is_empty() && !src_trimmed.is_empty() {
            Some(format!("{src_trimmed}: {desc_trimmed} (0x{scode:08X})"))
        } else if !desc_trimmed.is_empty() {
            Some(format!("{desc_trimmed} (0x{scode:08X})"))
        } else if scode != 0 {
            Some(format!("scode=0x{scode:08X}"))
        } else {
            None
        };
        (scode, detail)
    }

    pub fn invoke_dispid(
        disp: &IDispatch,
        dispid: i32,
        name: &str,
        flags: DISPATCH_FLAGS,
        args: &mut [SafeVariant],
        is_put: bool,
    ) -> Result<SafeVariant, String> {
        invoke_dispid_with_delays(disp, dispid, name, flags, args, is_put, RETRY_DELAYS_MS)
    }

    fn invoke_dispid_with_delays(
        disp: &IDispatch,
        dispid: i32,
        name: &str,
        flags: DISPATCH_FLAGS,
        args: &mut [SafeVariant],
        is_put: bool,
        retry_delays_ms: &[u64],
    ) -> Result<SafeVariant, String> {
        let mut attempt = 0usize;
        loop {
            let mut raw_args: Vec<VARIANT> = args
                .iter()
                .rev()
                .map(|v| unsafe { std::ptr::read(&v.0) })
                .collect();
            let mut put_dispid = DISPID_PROPERTYPUT;
            let params = DISPPARAMS {
                rgvarg: if raw_args.is_empty() {
                    std::ptr::null_mut()
                } else {
                    raw_args.as_mut_ptr()
                },
                rgdispidNamedArgs: if is_put {
                    &mut put_dispid
                } else {
                    std::ptr::null_mut()
                },
                cArgs: raw_args.len() as u32,
                cNamedArgs: if is_put { 1 } else { 0 },
            };

            let mut result = SafeVariant::empty();
            let mut excep = EXCEPINFO::default();
            let invoke_res = unsafe {
                disp.Invoke(
                    dispid,
                    &GUID::zeroed(),
                    LOCALE_USER_DEFAULT,
                    flags,
                    &params,
                    if is_put { None } else { Some(&mut result.0) },
                    Some(&mut excep),
                    None,
                )
            };

            for v in raw_args {
                std::mem::forget(v);
            }

            match invoke_res {
                Ok(()) => {
                    // Ensure any unexpected BSTRs in excep are released cleanly
                    let _ = take_excepinfo_detail(&mut excep);
                    return Ok(result);
                }
                Err(e) if is_retryable_com_busy(&e) && attempt < retry_delays_ms.len() => {
                    let _ = take_excepinfo_detail(&mut excep);
                    std::thread::sleep(Duration::from_millis(retry_delays_ms[attempt]));
                    attempt += 1;
                }
                Err(e) => {
                    let (scode, detail) = take_excepinfo_detail(&mut excep);
                    let effective_hr = if e.code() == DISP_E_EXCEPTION && scode != 0 {
                        scode
                    } else {
                        e.code().0 as u32
                    };
                    return Err(format_com_user_error(
                        name,
                        effective_hr,
                        detail.as_deref().or(Some(&e.to_string())),
                    ));
                }
            }
        }
    }

    pub fn invoke_raw(
        disp: &IDispatch,
        name: &str,
        flags: DISPATCH_FLAGS,
        args: &mut [SafeVariant],
        is_put: bool,
    ) -> Result<SafeVariant, String> {
        let dispid = get_dispid(disp, name)?;
        invoke_dispid(disp, dispid, name, flags, args, is_put)
    }

    pub fn get_prop(disp: &IDispatch, name: &str) -> Result<SafeVariant, String> {
        invoke_raw(disp, name, DISPATCH_PROPERTYGET, &mut [], false)
    }

    pub fn get_indexed(
        disp: &IDispatch,
        name: &str,
        mut args: Vec<SafeVariant>,
    ) -> Result<SafeVariant, String> {
        invoke_raw(
            disp,
            name,
            DISPATCH_PROPERTYGET | DISPATCH_METHOD,
            &mut args,
            false,
        )
    }

    pub fn call_method(
        disp: &IDispatch,
        name: &str,
        mut args: Vec<SafeVariant>,
    ) -> Result<SafeVariant, String> {
        invoke_raw(disp, name, DISPATCH_METHOD, &mut args, false)
    }

    pub fn put_prop(disp: &IDispatch, name: &str, val: SafeVariant) -> Result<(), String> {
        let mut args = vec![val];
        let _ = invoke_raw(disp, name, DISPATCH_PROPERTYPUT, &mut args, true)?;
        Ok(())
    }

    /// Extended retry budget specifically for RAII cleanup guards (`AppPerfGuard` / `WordScreenGuard`)
    /// so Excel/Word are not left stuck in `Calculation = Manual` or `ScreenUpdating = false`.
    pub fn put_prop_restore(disp: &IDispatch, name: &str, val: SafeVariant) -> Result<(), String> {
        let dispid = get_dispid(disp, name)?;
        let mut args = vec![val];
        let _ = invoke_dispid_with_delays(
            disp,
            dispid,
            name,
            DISPATCH_PROPERTYPUT,
            &mut args,
            true,
            RESTORE_RETRY_DELAYS_MS,
        )?;
        Ok(())
    }

    pub fn attach_active_app(prog_id: &str) -> Option<IDispatch> {
        let wide = to_wide_null(prog_id);
        let clsid = unsafe { CLSIDFromProgID(PCWSTR(wide.as_ptr())).ok()? };
        let mut unk = None;
        unsafe {
            GetActiveObject(&clsid, None, &mut unk).ok()?;
        }
        let unk = unk?;
        windows::core::Interface::cast::<IDispatch>(&unk).ok()
    }

    /// Enumerate Running Object Table (ROT) entries matching `predicate(display_name_lower)`,
    /// safely freeing each `IMoniker::GetDisplayName` buffer via `CoTaskMemFree`.
    pub fn enumerate_rot_dispatches<F>(mut predicate: F) -> Vec<(String, IDispatch)>
    where
        F: FnMut(&str) -> bool,
    {
        let mut results = Vec::new();
        unsafe {
            if let (Ok(rot), Ok(bind_ctx)) = (GetRunningObjectTable(0), CreateBindCtx(0)) {
                if let Ok(enum_moniker) = rot.EnumRunning() {
                    let mut monikers: [Option<IMoniker>; 1] = [None];
                    let mut fetched = 0u32;
                    while enum_moniker.Next(&mut monikers, Some(&mut fetched)).is_ok()
                        && fetched == 1
                    {
                        if let Some(moniker) = monikers[0].take() {
                            let display_name = match moniker.GetDisplayName(&bind_ctx, None) {
                                Ok(pw) => {
                                    let s = pw.to_string().unwrap_or_default();
                                    CoTaskMemFree(Some(pw.0 as *const core::ffi::c_void));
                                    s
                                }
                                Err(_) => continue,
                            };
                            let lower = display_name.to_ascii_lowercase();
                            if predicate(&lower) {
                                if let Ok(unk) = rot.GetObject(&moniker) {
                                    if let Ok(disp) =
                                        windows::core::Interface::cast::<IDispatch>(&unk)
                                    {
                                        results.push((display_name, disp));
                                    }
                                }
                            }
                        }
                    }
                }
            }
        }
        results
    }
}

#[cfg(windows)]
pub use imp::*;

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn classifies_edit_mode_and_protection_hresults() {
        assert_eq!(
            classify_com_hresult(HR_RPC_E_CALL_REJECTED),
            ComErrorKind::EditModeBusy
        );
        assert_eq!(
            classify_com_hresult(HR_RPC_E_SERVERCALL_RETRYLATER),
            ComErrorKind::EditModeBusy
        );
        assert_eq!(
            classify_com_hresult(HR_EXCEL_PROTECTED_OR_LOCKED),
            ComErrorKind::ProtectedOrLocked
        );
        assert_eq!(
            classify_com_hresult(HR_WORD_CANNOT_EDIT_RANGE),
            ComErrorKind::ProtectedOrLocked
        );
        assert_eq!(
            classify_com_hresult(HR_WORD_PROTECTED_COMMAND),
            ComErrorKind::ProtectedOrLocked
        );
        assert_eq!(classify_com_hresult(0x8000_4005), ComErrorKind::Other);

        let busy_msg = format_com_user_error("Formula2", HR_RPC_E_CALL_REJECTED, None);
        assert!(busy_msg.contains("单元格编辑状态"));
        assert!(busy_msg.contains("Esc"));

        let prot_msg = format_com_user_error(
            "Formula2",
            HR_EXCEL_PROTECTED_OR_LOCKED,
            Some("Protected sheet"),
        );
        assert!(prot_msg.contains("受保护/锁定"));
        assert!(prot_msg.contains("Protected sheet"));
    }
}

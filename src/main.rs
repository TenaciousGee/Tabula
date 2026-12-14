//! Tabula — a fast, focused spreadsheet for accountants. Rust + Slint.

#[global_allocator]
static GLOBAL: mimalloc::MiMalloc = mimalloc::MiMalloc;

slint::include_modules!();

mod app;

use app::App;
use app::keys::Mods;
use slint::ComponentHandle;
use std::cell::RefCell;
use std::rc::Rc;

fn mods(e: &slint::private_unstable_api::re_exports::KeyEvent) -> Mods {
    Mods { ctrl: e.modifiers.control, shift: e.modifiers.shift, alt: e.modifiers.alt }
}

fn tabula_desktop() -> app::settings::Desktop {
    app::settings::desktop()
}

fn main() -> Result<(), slint::PlatformError> {
    let ui = AppWindow::new()?;
    // the window's app id matches the installed tabula.desktop, so desktops (KDE, GNOME) show
    // Tabula's icon on the title bar and task bar rather than a generic one
    let _ = slint::set_xdg_app_id("tabula");
    let mut wb = tabula::workbook::Workbook::new();
    let arg = std::env::args().nth(1).map(std::path::PathBuf::from);
    let mut open_err = None;
    if let Some(p) = &arg {
        if p.exists() {
            match tabula::io::open(p) {
                Ok(w) => wb = w,
                Err(e) => open_err = Some(e),
            }
        }
    }
    let app = Rc::new(RefCell::new(App::new(&ui, wb)));
    // theme: from Settings, following the desktop's light/dark choice and accent colour
    {
        let mut a = app.borrow_mut();
        a.desktop = tabula_desktop();
        a.apply_theme();
    }
    let theme_timer = slint::Timer::default();
    {
        let a = app.clone();
        theme_timer.start(slint::TimerMode::Repeated, std::time::Duration::from_secs(3), move || {
            if let Ok(mut a) = a.try_borrow_mut() {
                if a.poll_desktop() {
                    a.refresh();
                }
            }
        });
    }
    {
        let mut a = app.borrow_mut();
        if let Some(p) = &arg {
            if a.wb.path.is_some() {
                a.add_recent(p);
            }
        }
        if a.wb.path.is_some() {
            a.note_links();
        }
        if let Some(e) = open_err {
            a.message("Tabula", &e);
        }
        for i in 0..a.wb.sheets.len() {
            if a.wb.sheets[i].autofilter.is_some() {
                tabula::ops::apply_filters(&mut a.wb, i);
            }
        }
        a.fix_active_visible();
    }

    let api = ui.global::<Api>();
    let dlg = ui.global::<Dlg>();

    macro_rules! with {
        ($app:ident, $body:expr) => {{
            let $app = app.clone();
            $body
        }};
    }

    api.on_command(with!(a, move |cmd| {
        if let Ok(mut a) = a.try_borrow_mut() {
            a.command(&cmd);
        }
    }));
    api.on_chart_select(with!(a, move |i| {
        if let Ok(mut a) = a.try_borrow_mut() {
            a.chart_select(i);
        }
    }));
    api.on_chart_click(with!(a, move |i, x, y, dbl| {
        if let Ok(mut a) = a.try_borrow_mut() {
            a.chart_click(i, x, y, dbl);
        }
    }));
    api.on_fmt_set(with!(a, move |k, v| {
        if let Ok(mut a) = a.try_borrow_mut() {
            a.fmt_set(&k, &v);
        }
    }));
    api.on_chart_move(with!(a, move |i, dx, dy| {
        if let Ok(mut a) = a.try_borrow_mut() {
            a.chart_move(i, dx, dy);
        }
    }));
    api.on_chart_resize(with!(a, move |i, gx, gy, gw, gh| {
        if let Ok(mut a) = a.try_borrow_mut() {
            a.chart_resize(i, gx, gy, gw, gh);
        }
    }));
    api.on_pivot_check(with!(a, move |col, on| {
        if let Ok(mut a) = a.try_borrow_mut() {
            a.pivot_check(col, on);
            a.refresh();
        }
    }));
    api.on_pivot_drop(with!(a, move |sa, si, da, y| {
        if let Ok(mut a) = a.try_borrow_mut() {
            a.pivot_drop(sa, si, da, y);
            a.refresh();
        }
    }));
    dlg.on_pf_toggle(with!(a, move |i| {
        if let Ok(mut a) = a.try_borrow_mut() {
            a.pf_toggle(i);
        }
    }));
    api.on_menu_cmd(with!(a, move |cmd| {
        if let Ok(mut a) = a.try_borrow_mut() {
            if let Some(p) = cmd.strip_prefix("palette-") {
                let _ = p;
            }
            a.command(&cmd);
        }
    }));
    api.on_key(with!(a, move |e| {
        let Ok(mut a) = a.try_borrow_mut() else { return false };
        let handled = a.on_key(&e.text, mods(&e));
        handled
    }));
    api.on_key_up(with!(a, move |e| {
        let Ok(mut a) = a.try_borrow_mut() else { return false };
        a.on_key_up(&e.text)
    }));
    api.on_edit_key(with!(a, move |e| {
        let Ok(mut a) = a.try_borrow_mut() else { return false };
        a.on_edit_key(&e.text, mods(&e))
    }));
    api.on_edit_changed(with!(a, move |_t| {
        if let Ok(mut a) = a.try_borrow_mut() {
            a.on_edit_changed();
        }
    }));
    api.on_grid_pointer(with!(a, move |kind, x, y, shift, ctrl, _right| {
        if let Ok(mut a) = a.try_borrow_mut() {
            a.grid_pointer(&kind, x, y, shift, ctrl);
            if kind == "up" && a.ref_pick.is_some() {
                a.finish_ref_pick();
                a.refresh();
            }
        }
    }));
    api.on_grid_hover(with!(a, move |x, y| {
        if let Ok(mut a) = a.try_borrow_mut() {
            a.grid_hover(x, y);
        }
    }));
    api.on_grid_scroll(with!(a, move |dx, dy, ctrl, shift| {
        if let Ok(mut a) = a.try_borrow_mut() {
            a.grid_scroll(dx, dy, ctrl, shift);
        }
    }));
    api.on_header_pointer(with!(a, move |kind, is_col, x, y, shift, ctrl| {
        if let Ok(mut a) = a.try_borrow_mut() {
            a.header_pointer(&kind, is_col, x, y, shift, ctrl);
        }
    }));
    api.on_header_hover(with!(a, move |is_col, pos| {
        match a.try_borrow() {
            Ok(a) => a.near_border(is_col, pos).is_some(),
            Err(_) => false,
        }
    }));
    api.on_outline_click(with!(a, move |o, rows| {
        if let Ok(mut a) = a.try_borrow_mut() {
            a.checkpoint();
            let sh = a.wb.sheet_mut();
            tabula::ops::set_group_collapsed(sh, rows, o.level as u8, o.start as u32, o.end as u32, !o.plus);
            a.refresh();
        }
    }));
    api.on_outline_level(with!(a, move |rows, level| {
        if let Ok(mut a) = a.try_borrow_mut() {
            a.checkpoint();
            tabula::ops::show_outline_level(a.wb.sheet_mut(), rows, level as u8);
            a.refresh();
        }
    }));
    api.on_viewport(with!(a, move |w, h| {
        if let Ok(mut a) = a.try_borrow_mut() {
            a.view_w = w.max(1.0);
            a.view_h = h.max(1.0);
            a.refresh();
        }
    }));
    api.on_vscroll(with!(a, move |v| {
        if let Ok(mut a) = a.try_borrow_mut() {
            a.scroll_to(false, v);
        }
    }));
    api.on_hscroll(with!(a, move |v| {
        if let Ok(mut a) = a.try_borrow_mut() {
            a.scroll_to(true, v);
        }
    }));
    api.on_grid_cursor(with!(a, move |x, y| {
        match a.try_borrow() {
            Ok(a) => a.hover_kind(x, y),
            Err(_) => 0,
        }
    }));
    dlg.on_tc_ruler(with!(a, move |pos, kind| {
        if let Ok(mut a) = a.try_borrow_mut() {
            a.tc_ruler(pos.max(0) as usize, &kind);
        }
    }));
    dlg.on_tc_col_click(with!(a, move |i| {
        if let Ok(mut a) = a.try_borrow_mut() {
            a.tc_col_click(i.max(0) as usize);
        }
    }));
    api.on_tab_click(with!(a, move |i, _, _| {
        if let Ok(mut a) = a.try_borrow_mut() {
            if a.edit.is_some() {
                // switching sheets while pointing in a formula keeps the edit (cross-sheet references)
                let text = a.edit_text();
                if !text.starts_with('=') {
                    a.commit_edit(0, 0, false);
                }
            }
            let idx = i as usize;
            if idx < a.wb.sheets.len() {
                a.wb.active = idx;
            }
            a.refresh();
        }
    }));
    api.on_tab_rename(with!(a, move |i, name| {
        if let Ok(mut a) = a.try_borrow_mut() {
            let idx = i as usize;
            a.rename_sheet(idx, &name);
            a.focus_grid();
        }
    }));
    api.on_tab_double(|_| {});
    api.on_tab_menu(with!(a, move |i, x, y| {
        if let Ok(mut a) = a.try_borrow_mut() {
            a.tab_menu_index = i as usize;
            a.open_menu("tab", x, y - 200.0);
        }
    }));
    api.on_start_bar_edit(with!(a, move || {
        if let Ok(mut a) = a.try_borrow_mut() {
            a.begin_edit_at(app::EditMode::Edit, None, true);
        }
    }));
    api.on_name_box(with!(a, move |t| {
        if let Ok(mut a) = a.try_borrow_mut() {
            a.goto_ref(&t);
            a.focus_grid();
        }
    }));
    api.on_set_font(with!(a, move |f| {
        if let Ok(mut a) = a.try_borrow_mut() {
            a.set_font_from_combo(&f);
        }
    }));
    api.on_set_size(with!(a, move |s| {
        if let Ok(mut a) = a.try_borrow_mut() {
            a.command(&format!("size:{}", s));
        }
    }));
    api.on_set_numfmt(|_| {});
    api.on_pick_color(with!(a, move |target, c| {
        if let Ok(mut a) = a.try_borrow_mut() {
            a.pick_color(&target, c);
        }
    }));
    api.on_filter_click(with!(a, move |r, c, x, y| {
        if let Ok(mut a) = a.try_borrow_mut() {
            a.open_filter_popup(r as u32, c as u32, x + 16.0, y);
        }
    }));
    api.on_zoom(with!(a, move |z| {
        if let Ok(mut a) = a.try_borrow_mut() {
            a.wb.sheet_mut().zoom = (z as f32 / 100.0).clamp(0.1, 4.0);
            a.refresh();
        }
    }));
    api.on_open_menu(with!(a, move |kind, x, y| {
        if let Ok(mut a) = a.try_borrow_mut() {
            a.open_menu(&kind, x, y);
        }
    }));
    api.on_open_palette(with!(a, move |t, x, y| {
        if let Ok(mut a) = a.try_borrow_mut() {
            a.open_palette(&t, x, y);
        }
    }));
    dlg.on_sort_set(with!(a, move |i, col, asc| {
        if let Ok(mut a) = a.try_borrow_mut() {
            a.sort_set(i as usize, col, asc);
        }
    }));
    dlg.on_flt_toggle(with!(a, move |i| {
        if let Ok(mut a) = a.try_borrow_mut() {
            a.filter_toggle(i as usize);
        }
    }));
    dlg.on_flt_search_changed(with!(a, move |t| {
        if let Ok(a) = a.try_borrow() {
            a.refresh_filter_items(&t);
        }
    }));
    dlg.on_dd_toggle(with!(a, move |i| {
        if let Ok(mut a) = a.try_borrow_mut() {
            a.dd_toggle(i as usize);
        }
    }));
    dlg.on_fn_search_changed(with!(a, move |t| {
        if let Ok(mut a) = a.try_borrow_mut() {
            a.fn_search(&t);
        }
    }));
    dlg.on_palette_pick(|_, _| {});
    dlg.on_fd_activate(with!(a, move |i| {
        if let Ok(mut a) = a.try_borrow_mut() {
            a.fd_activate(i.max(0) as usize);
            a.refresh();
        }
    }));
    dlg.on_fd_place(with!(a, move |i| {
        if let Ok(mut a) = a.try_borrow_mut() {
            a.fd_place(i.max(0) as usize);
            a.refresh();
        }
    }));

    // "palette-tab" menu entry opens the tab colour palette
    // close request: prompt to save
    ui.window().on_close_requested(with!(a, move || {
        if let Ok(mut a) = a.try_borrow_mut() {
            if a.wb.dirty {
                a.request(app::Pending::Exit);
                return slint::CloseRequestResponse::KeepWindowShown;
            }
        }
        slint::CloseRequestResponse::HideWindow
    }));

    {
        let mut a = app.borrow_mut();
        a.refresh();
        a.focus_grid();
    }
    ui.run()
}

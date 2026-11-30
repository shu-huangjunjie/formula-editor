fn main() {
    #[cfg(windows)]
    {
        let mut res = winres::WindowsResource::new();
        let icon = std::path::Path::new("assets/static/app-icon.ico");
        if icon.is_file() {
            res.set_icon(icon.to_str().unwrap());
        }
        res.set("ProductName", "Formula Editor");
        res.set("FileDescription", "Native Office Math Equation Editor");
        let _ = res.compile();
    }
    println!("cargo:rerun-if-changed=assets/static/app-icon.ico");
}

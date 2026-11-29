fn main() {
    // Embed the app icon in the exe (Windows only).
    if std::env::var("CARGO_CFG_TARGET_OS").as_deref() == Ok("windows") {
        winresource::WindowsResource::new()
            .set_icon("assets/PDFChopper.ico")
            .compile()
            .expect("failed to embed icon");
    }
}

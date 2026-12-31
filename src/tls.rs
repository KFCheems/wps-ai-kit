use rustls::pki_types::{CertificateDer, PrivateKeyDer};
use rustls::{ServerConfig, ServerConnection, StreamOwned};
use std::fs::File;
use std::io::{self, BufReader, Read, Write};
use std::net::{TcpListener, TcpStream};
use std::path::Path;
use std::sync::Arc;
use std::thread;
use std::time::Duration;

fn load_certs(path: &Path) -> Result<Vec<CertificateDer<'static>>, String> {
    let f = File::open(path).map_err(|e| format!("打开证书失败: {}", e))?;
    let mut rd = BufReader::new(f);
    let certs: Vec<_> = rustls_pemfile::certs(&mut rd)
        .collect::<Result<Vec<_>, _>>()
        .map_err(|e| format!("解析证书失败: {}", e))?;
    if certs.is_empty() {
        return Err("证书文件为空".into());
    }
    Ok(certs)
}

fn load_key(path: &Path) -> Result<PrivateKeyDer<'static>, String> {
    let f = File::open(path).map_err(|e| format!("打开私钥失败: {}", e))?;
    let mut rd = BufReader::new(f);
    rustls_pemfile::private_key(&mut rd)
        .map_err(|e| format!("解析私钥失败: {}", e))?
        .ok_or_else(|| "私钥文件为空".into())
}

fn proxy_tls_conn(tls_stream: StreamOwned<ServerConnection, TcpStream>, backend_port: u16) {
    let Ok(backend) = TcpStream::connect(("127.0.0.1", backend_port)) else {
        return;
    };
    let _ = backend.set_nodelay(true);
    let _ = tls_stream.get_ref().set_nodelay(true);
    let _ = tls_stream
        .get_ref()
        .set_read_timeout(Some(Duration::from_millis(25)));
    let _ = backend.set_read_timeout(Some(Duration::from_millis(25)));

    let mut tls = tls_stream;
    let mut back = backend;
    let mut buf_c = [0u8; 16384];
    let mut buf_b = [0u8; 16384];
    let mut idle_ticks: u32 = 0;

    loop {
        let mut progressed = false;
        match tls.read(&mut buf_c) {
            Ok(0) => break,
            Ok(n) => {
                if back.write_all(&buf_c[..n]).is_err() {
                    break;
                }
                let _ = back.flush();
                progressed = true;
            }
            Err(e) if e.kind() == io::ErrorKind::WouldBlock || e.kind() == io::ErrorKind::TimedOut => {}
            Err(_) => break,
        }

        match back.read(&mut buf_b) {
            Ok(0) => break,
            Ok(n) => {
                if tls.write_all(&buf_b[..n]).is_err() {
                    break;
                }
                let _ = tls.flush();
                progressed = true;
            }
            Err(e) if e.kind() == io::ErrorKind::WouldBlock || e.kind() == io::ErrorKind::TimedOut => {}
            Err(_) => break,
        }

        if progressed {
            idle_ticks = 0;
        } else {
            idle_ticks = idle_ticks.saturating_add(1);
            if idle_ticks > 4800 {
                // ~2 min idle timeout
                break;
            }
        }
    }
}

pub fn spawn_https_proxy(root_dir: &Path, backend_port: u16, https_port: u16) -> Result<(), String> {
    let cert_path = root_dir.join("certs").join("cert.pem");
    let key_path = root_dir.join("certs").join("key.pem");
    if !cert_path.exists() || !key_path.exists() {
        return Err("未找到本地 HTTPS 证书（certs/cert.pem）".into());
    }
    let certs = load_certs(&cert_path)?;
    let key = load_key(&key_path)?;
    let _ = rustls::crypto::ring::default_provider().install_default();
    let cfg = ServerConfig::builder()
        .with_no_client_auth()
        .with_single_cert(certs, key)
        .map_err(|e| format!("初始化 TLS 配置失败: {}", e))?;
    let cfg = Arc::new(cfg);

    let listener = TcpListener::bind(("127.0.0.1", https_port))
        .map_err(|e| format!("绑定 HTTPS 端口 {} 失败: {}", https_port, e))?;

    thread::spawn(move || {
        for conn_res in listener.incoming() {
            let Ok(tcp) = conn_res else { continue };
            let cfg_c = Arc::clone(&cfg);
            thread::spawn(move || {
                let Ok(sc) = ServerConnection::new(cfg_c) else { return };
                let tls_stream = StreamOwned::new(sc, tcp);
                proxy_tls_conn(tls_stream, backend_port);
            });
        }
    });
    Ok(())
}

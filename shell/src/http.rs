//! 本机回环 HTTP/1.1 最小客户端：查询 `GET /api/status`（`busy`）与请求 `POST /api/shutdown`。
//! Windows 先查 `GetExtendedTcpTable`，避开无人监听回环端口约 2 秒的 SYN 重试延迟。

use std::{
    io::{self, Read, Write},
    net::{Ipv4Addr, SocketAddr, TcpStream},
    time::{Duration, Instant},
};

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Response {
    pub status: u16,
    pub body: Vec<u8>,
}

impl Response {
    pub fn json(&self) -> Option<serde_json::Value> {
        serde_json::from_slice(&self.body).ok()
    }
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct BackendEndpoint {
    pub port: u16,
    pub token: String,
    pub path_prefixed: bool,
}

impl BackendEndpoint {
    pub fn from_ready(url: &str, port: u16, token: String) -> Self {
        let prefix = format!("/{token}/");
        let path_prefixed = !token.is_empty() && url.contains(&prefix);
        Self { port, token, path_prefixed }
    }

    pub fn api_path(&self, route: &str) -> String {
        let clean = route.trim_start_matches('/');
        if self.path_prefixed {
            format!("/{}/{clean}", self.token)
        } else if !self.token.is_empty() {
            format!("/{clean}?token={}", self.token)
        } else {
            format!("/{clean}")
        }
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Listening {
    Yes,
    No,
    Unknown,
}

pub fn listening(port: u16) -> Listening {
    #[cfg(windows)]
    {
        match crate::process::port_listened(port) {
            Ok(true) => Listening::Yes,
            Ok(false) => Listening::No,
            Err(_) => Listening::Unknown,
        }
    }
    #[cfg(not(windows))]
    {
        let _ = port;
        Listening::Unknown
    }
}

pub(crate) fn guarded<T>(state: Listening, connect: impl FnOnce() -> io::Result<T>) -> io::Result<T> {
    if state == Listening::No {
        return Err(io::Error::new(io::ErrorKind::ConnectionRefused, "no listener"));
    }
    connect()
}

fn connect(port: u16, timeout: Duration) -> io::Result<TcpStream> {
    let addr = SocketAddr::from((Ipv4Addr::LOCALHOST, port));
    guarded(listening(port), || TcpStream::connect_timeout(&addr, timeout))
}

pub fn get(port: u16, path: &str, headers: &[(&str, &str)], timeout: Duration) -> io::Result<Response> {
    request(port, "GET", path, None, headers, timeout)
}

pub fn post_json(
    port: u16,
    path: &str,
    body: &serde_json::Value,
    headers: &[(&str, &str)],
    timeout: Duration,
) -> io::Result<Response> {
    let raw = serde_json::to_vec(body).map_err(io::Error::other)?;
    request(port, "POST", path, Some(&raw), headers, timeout)
}

pub fn request(
    port: u16,
    method: &str,
    path: &str,
    body: Option<&[u8]>,
    headers: &[(&str, &str)],
    timeout: Duration,
) -> io::Result<Response> {
    let deadline = Instant::now() + timeout;
    let mut stream = connect(port, timeout.min(Duration::from_secs(5)))?;
    let _ = stream.set_nodelay(true);
    let head = build_request_head(port, method, path, body, headers)?;
    let mut wire = head.into_bytes();
    if let Some(payload) = body {
        wire.extend_from_slice(payload);
    }
    stream.set_write_timeout(Some(remaining(deadline)?))?;
    stream.write_all(&wire)?;
    read_response(&mut stream, deadline)
}

fn build_request_head(
    port: u16,
    method: &str,
    path: &str,
    body: Option<&[u8]>,
    headers: &[(&str, &str)],
) -> io::Result<String> {
    let mut head = format!(
        "{method} {path} HTTP/1.1\r\nHost: 127.0.0.1:{port}\r\nAccept: application/json\r\nConnection: close\r\n"
    );
    for (name, value) in headers {
        if name.contains(['\r', '\n', ':']) || value.contains(['\r', '\n']) {
            return Err(io::Error::new(io::ErrorKind::InvalidInput, "invalid header"));
        }
        head.push_str(&format!("{name}: {value}\r\n"));
    }
    if let Some(payload) = body {
        head.push_str(&format!("Content-Type: application/json\r\nContent-Length: {}\r\n", payload.len()));
    }
    head.push_str("\r\n");
    Ok(head)
}

fn read_response(stream: &mut TcpStream, deadline: Instant) -> io::Result<Response> {
    let mut raw = Vec::new();
    let mut buffer = [0u8; 16 * 1024];
    loop {
        stream.set_read_timeout(Some(remaining(deadline)?))?;
        match stream.read(&mut buffer) {
            Ok(0) => break,
            Ok(count) => {
                raw.extend_from_slice(&buffer[..count]);
                if let Some(response) = parse(&raw, false)? {
                    return Ok(response);
                }
            }
            Err(err) if err.kind() == io::ErrorKind::Interrupted => continue,
            Err(err)
                if !raw.is_empty()
                    && matches!(
                        err.kind(),
                        io::ErrorKind::ConnectionReset | io::ErrorKind::ConnectionAborted
                    ) =>
            {
                break;
            }
            Err(err) => return Err(err),
        }
    }
    parse(&raw, true)?.ok_or_else(|| io::Error::new(io::ErrorKind::UnexpectedEof, "incomplete response"))
}

fn remaining(deadline: Instant) -> io::Result<Duration> {
    let left = deadline.saturating_duration_since(Instant::now());
    if left.is_zero() {
        Err(io::Error::new(io::ErrorKind::TimedOut, "request timed out"))
    } else {
        Ok(left)
    }
}

pub fn parse(raw: &[u8], eof: bool) -> io::Result<Option<Response>> {
    let Some(split) = raw.windows(4).position(|w| w == b"\r\n\r\n") else {
        return if eof { Err(io::Error::new(io::ErrorKind::InvalidData, "no header")) } else { Ok(None) };
    };
    let head = std::str::from_utf8(&raw[..split])
        .map_err(|_| io::Error::new(io::ErrorKind::InvalidData, "header"))?;
    let (status, length, chunked) = parse_headers(head)?;
    let body = &raw[split + 4..];
    if chunked {
        return match dechunk(body) {
            Some(decoded) => Ok(Some(Response { status, body: decoded })),
            None if eof => Err(io::Error::new(io::ErrorKind::UnexpectedEof, "chunked body")),
            None => Ok(None),
        };
    }
    match length {
        Some(n) if body.len() >= n => Ok(Some(Response { status, body: body[..n].to_vec() })),
        Some(_) if eof => Err(io::Error::new(io::ErrorKind::UnexpectedEof, "short body")),
        Some(_) => Ok(None),
        None if eof => Ok(Some(Response { status, body: body.to_vec() })),
        None => Ok(None),
    }
}

fn parse_headers(head: &str) -> io::Result<(u16, Option<usize>, bool)> {
    let mut lines = head.split("\r\n");
    let status_line = lines.next().unwrap_or_default();
    let status: u16 = status_line
        .split_whitespace()
        .nth(1)
        .and_then(|code| code.parse().ok())
        .filter(|_| status_line.starts_with("HTTP/1."))
        .ok_or_else(|| io::Error::new(io::ErrorKind::InvalidData, "status line"))?;
    let mut length = None;
    let mut chunked = false;
    for line in lines {
        let Some((name, value)) = line.split_once(':') else { continue };
        let value = value.trim();
        if name.eq_ignore_ascii_case("content-length") {
            length = value.parse::<usize>().ok();
        } else if name.eq_ignore_ascii_case("transfer-encoding") && value.eq_ignore_ascii_case("chunked") {
            chunked = true;
        }
    }
    Ok((status, length, chunked))
}

fn dechunk(mut body: &[u8]) -> Option<Vec<u8>> {
    let mut out = Vec::new();
    loop {
        let line_end = body.windows(2).position(|w| w == b"\r\n")?;
        let size_text = std::str::from_utf8(&body[..line_end]).ok()?;
        let size = usize::from_str_radix(size_text.split(';').next()?.trim(), 16).ok()?;
        body = &body[line_end + 2..];
        if size == 0 {
            return Some(out);
        }
        if body.len() < size + 2 {
            return None;
        }
        out.extend_from_slice(&body[..size]);
        body = &body[size + 2..];
    }
}

pub fn check_busy(endpoint: &BackendEndpoint, timeout: Duration) -> io::Result<bool> {
    let path = endpoint.api_path("api/status");
    let headers = auth_headers(&endpoint.token);
    let resp = get(endpoint.port, &path, &headers, timeout)?;
    if resp.status != 200 {
        return Err(io::Error::other(format!("status returned HTTP {}", resp.status)));
    }
    let json = resp.json().ok_or_else(|| io::Error::new(io::ErrorKind::InvalidData, "bad status json"))?;
    Ok(json.get("busy").and_then(serde_json::Value::as_bool).unwrap_or(false))
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub enum ShutdownOutcome {
    Accepted,
    Busy(String),
    Failed(String),
}

pub fn request_shutdown(endpoint: &BackendEndpoint, timeout: Duration) -> ShutdownOutcome {
    send_shutdown_request(endpoint, &serde_json::json!({}), timeout, true)
}

/// 更新专用原子空闲停机：传 `{"idle_only": true}`，不接受连接失败为成功，避免转换中误停。
pub fn request_idle_shutdown(endpoint: &BackendEndpoint, timeout: Duration) -> ShutdownOutcome {
    send_shutdown_request(endpoint, &serde_json::json!({"idle_only": true}), timeout, false)
}

fn send_shutdown_request(
    endpoint: &BackendEndpoint,
    body: &serde_json::Value,
    timeout: Duration,
    accept_refused: bool,
) -> ShutdownOutcome {
    let path = endpoint.api_path("api/shutdown");
    let headers = auth_headers(&endpoint.token);
    match post_json(endpoint.port, &path, body, &headers, timeout) {
        Ok(resp) if resp.status == 200 => ShutdownOutcome::Accepted,
        Ok(resp) => {
            let msg = resp
                .json()
                .and_then(|v| v.get("error").and_then(|e| e.as_str()).map(String::from))
                .unwrap_or_else(|| format!("HTTP {}", resp.status));
            if resp.status == 400 || resp.status == 409 {
                ShutdownOutcome::Busy(msg)
            } else {
                ShutdownOutcome::Failed(msg)
            }
        }
        Err(err) if accept_refused && err.kind() == io::ErrorKind::ConnectionRefused => ShutdownOutcome::Accepted,
        Err(err) => ShutdownOutcome::Failed(err.to_string()),
    }
}

pub fn request_cancel(endpoint: &BackendEndpoint, timeout: Duration) -> io::Result<Response> {
    let path = endpoint.api_path("api/cancel");
    let headers = auth_headers(&endpoint.token);
    post_json(endpoint.port, &path, &serde_json::json!({}), &headers, timeout)
}

fn auth_headers(token: &str) -> Vec<(&str, &str)> {
    if token.is_empty() { Vec::new() } else { vec![("X-Auth-Token", token)] }
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::net::TcpListener;

    #[test]
    fn endpoint_supports_query_and_path_token_styles() {
        let query = BackendEndpoint::from_ready("http://127.0.0.1:9000/?token=abc", 9000, "abc".into());
        assert_eq!(query.api_path("api/status"), "/api/status?token=abc");
        let prefixed = BackendEndpoint::from_ready("http://127.0.0.1:9000/abc/", 9000, "abc".into());
        assert_eq!(prefixed.api_path("api/shutdown"), "/abc/api/shutdown");
    }

    #[test]
    fn parses_content_length_and_chunked_responses() {
        let raw = b"HTTP/1.1 200 OK\r\nContent-Length: 13\r\n\r\n{\"busy\":true}extra";
        let resp = parse(raw, false).unwrap().unwrap();
        assert_eq!(resp.status, 200);
        assert_eq!(resp.json().unwrap()["busy"], true);
        let chunked = b"HTTP/1.1 200 OK\r\nTransfer-Encoding: chunked\r\n\r\n2\r\n{}\r\n0\r\n\r\n";
        assert_eq!(parse(chunked, false).unwrap().unwrap().body, b"{}");
        assert!(parse(b"HTTP/1.1 200 OK\r\nContent-Length: 10\r\n\r\n{}", false).unwrap().is_none());
    }

    #[test]
    fn check_busy_and_shutdown_against_loopback_server() {
        let listener = TcpListener::bind("127.0.0.1:0").unwrap();
        let port = listener.local_addr().unwrap().port();
        let server = std::thread::spawn(move || {
            for response in [
                "HTTP/1.1 200 OK\r\nContent-Length: 13\r\n\r\n{\"busy\":true}",
                "HTTP/1.1 400 Bad Request\r\nContent-Length: 16\r\n\r\n{\"error\":\"busy\"}",
                "HTTP/1.1 409 Conflict\r\nContent-Length: 22\r\n\r\n{\"error\":\"converting\"}",
            ] {
                let (mut sock, _) = listener.accept().unwrap();
                let mut buf = Vec::new();
                let mut chunk = [0u8; 1024];
                loop {
                    let n = sock.read(&mut chunk).unwrap();
                    if n == 0 {
                        break;
                    }
                    buf.extend_from_slice(&chunk[..n]);
                    if let Some(split) = buf.windows(4).position(|w| w == b"\r\n\r\n") {
                        let head = String::from_utf8_lossy(&buf[..split]);
                        let cl = head
                            .lines()
                            .find_map(|line| {
                                let (k, v) = line.split_once(':')?;
                                k.eq_ignore_ascii_case("content-length")
                                    .then(|| v.trim().parse::<usize>().ok())?
                            })
                            .unwrap_or(0);
                        if buf.len() >= split + 4 + cl {
                            break;
                        }
                    }
                }
                let req = String::from_utf8_lossy(&buf);
                if response.contains("409") {
                    assert!(req.contains("\"idle_only\":true"), "missing idle_only in {req}");
                }
                sock.write_all(response.as_bytes()).unwrap();
                let _ = sock.shutdown(std::net::Shutdown::Write);
            }
        });
        let ep = BackendEndpoint::from_ready(&format!("http://127.0.0.1:{port}/?token=t1"), port, "t1".into());
        assert!(check_busy(&ep, Duration::from_secs(3)).unwrap());
        assert_eq!(request_shutdown(&ep, Duration::from_secs(3)), ShutdownOutcome::Busy("busy".into()));
        assert_eq!(
            request_idle_shutdown(&ep, Duration::from_secs(3)),
            ShutdownOutcome::Busy("converting".into())
        );
        server.join().unwrap();
    }

    #[test]
    fn guarded_skips_connect_when_no_listener() {
        let mut called = false;
        let res = guarded(Listening::No, || {
            called = true;
            Ok(())
        });
        assert!(!called);
        assert_eq!(res.unwrap_err().kind(), io::ErrorKind::ConnectionRefused);
    }
}

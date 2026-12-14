"""사내 인사포털 실행/관리 명령.

  python run.py                       서버 실행 (기본 0.0.0.0:8000)
  python run.py serve --port 8443 --cert server.crt --key server.key   HTTPS로 실행
  python run.py create-admin          관리자 계정 만들기
  python run.py reset-password 사번   비밀번호 초기화(관리자 계정 분실 시)
"""
import argparse
import getpass
import os
import socket
import sys

from werkzeug.security import generate_password_hash

from hrportal import create_app
from hrportal.db import create_user, new_nonce, now_str
from hrportal.security import generate_temp_password, password_problems


def _lan_ip():
    try:
        with socket.socket(socket.AF_INET, socket.SOCK_DGRAM) as s:
            s.connect(("10.255.255.255", 1))
            return s.getsockname()[0]
    except OSError:
        return None


def serve(args):
    if bool(args.cert) != bool(args.key):
        sys.exit("--cert 와 --key 는 함께 지정해야 합니다.")
    if args.cert:
        os.environ["HRPORTAL_HTTPS"] = "1"
    app = create_app()

    from cheroot import wsgi

    server = wsgi.Server((args.host, args.port), app, numthreads=args.threads, server_name="hrportal")
    scheme = "http"
    if args.cert:
        from cheroot.ssl.builtin import BuiltinSSLAdapter

        server.ssl_adapter = BuiltinSSLAdapter(args.cert, args.key)
        scheme = "https"

    with app.app_context():
        from hrportal.db import get_db

        has_users = get_db().execute("SELECT 1 FROM users LIMIT 1").fetchone() is not None

    print("=" * 60)
    print(f" 인사포털 서버 시작  ({app.config['COMPANY_NAME']})")
    print(f"  - 이 PC:     {scheme}://localhost:{args.port}/")
    ip = _lan_ip()
    if ip and args.host in ("0.0.0.0", "::"):
        print(f"  - 사내망:    {scheme}://{ip}:{args.port}/")
    print(f"  - 데이터:    {app.instance_path}")
    if not has_users:
        print(f"\n  ※ 관리자 계정이 없습니다. 이 PC 브라우저에서 {scheme}://localhost:{args.port}/setup 에 접속해")
        print("    최초 관리자를 만들거나 'python run.py create-admin' 을 실행하세요.")
    if scheme == "http":
        print("\n  ※ HTTP로 실행 중입니다. 급여·주민번호 등을 다루므로 HTTPS 적용을 권장합니다 (README 참고).")
    print("  종료: Ctrl+C")
    print("=" * 60)
    try:
        server.start()
    except KeyboardInterrupt:
        pass
    finally:
        server.stop()


def create_admin(args):
    app = create_app()
    import sqlite3

    emp_no = args.emp_no or input("사번(로그인 아이디): ").strip()
    name = args.name or input("이름: ").strip()
    while True:
        pw = getpass.getpass("비밀번호: ")
        problems = password_problems(pw, emp_no)
        if pw != getpass.getpass("비밀번호 확인: "):
            print("  두 비밀번호가 다릅니다.")
        elif problems:
            print("  " + "\n  ".join(problems))
        else:
            break
    conn = sqlite3.connect(app.config["DATABASE"])
    conn.row_factory = sqlite3.Row
    try:
        if conn.execute("SELECT 1 FROM users WHERE emp_no = ?", (emp_no,)).fetchone():
            sys.exit("이미 존재하는 사번입니다. 비밀번호를 잊었다면 reset-password 명령을 사용하세요.")
        role = conn.execute("SELECT id FROM roles WHERE name = '인사관리자'").fetchone()
        create_user(conn, emp_no, name, generate_password_hash(pw), role_id=role["id"] if role else None,
                    is_admin=True, must_change_pw=False)
        conn.execute("INSERT INTO audit_log (ts, emp_no, user_name, ip, action, target, detail)"
                     " VALUES (?,?,?,?,?,?,?)", (now_str(), "", "서버 콘솔", "console", "SETUP", emp_no, name))
        conn.commit()
    finally:
        conn.close()
    print(f"관리자 {name}({emp_no}) 계정을 만들었습니다.")


def reset_password(args):
    app = create_app()
    import sqlite3

    conn = sqlite3.connect(app.config["DATABASE"])
    conn.row_factory = sqlite3.Row
    try:
        user = conn.execute("SELECT * FROM users WHERE emp_no = ?", (args.emp_no,)).fetchone()
        if user is None:
            sys.exit("해당 사번의 계정이 없습니다.")
        temp = generate_temp_password()
        conn.execute("UPDATE users SET password_hash = ?, must_change_pw = 1, failed_count = 0, locked_until = NULL,"
                     " is_active = 1, session_nonce = ? WHERE id = ?",
                     (generate_password_hash(temp), new_nonce(), user["id"]))
        conn.execute("INSERT INTO audit_log (ts, emp_no, user_name, ip, action, target, detail)"
                     " VALUES (?,?,?,?,?,?,?)", (now_str(), "", "서버 콘솔", "console", "PW_RESET",
                                                 user["emp_no"], user["name"]))
        conn.commit()
    finally:
        conn.close()
    print(f"{user['name']}({user['emp_no']}) 임시 비밀번호: {temp}")
    print("첫 로그인 시 새 비밀번호로 변경해야 합니다.")


def main():
    parser = argparse.ArgumentParser(description="사내 인사포털")
    sub = parser.add_subparsers(dest="cmd")

    p = sub.add_parser("serve", help="서버 실행")
    p.add_argument("--host", default=os.environ.get("HRPORTAL_HOST", "0.0.0.0"))
    p.add_argument("--port", type=int, default=int(os.environ.get("HRPORTAL_PORT", "8000")))
    p.add_argument("--threads", type=int, default=16)
    p.add_argument("--cert", help="HTTPS 인증서 파일(.crt/.pem)")
    p.add_argument("--key", help="HTTPS 개인키 파일(.key/.pem)")

    a = sub.add_parser("create-admin", help="관리자 계정 생성")
    a.add_argument("--emp-no", dest="emp_no")
    a.add_argument("--name")

    r = sub.add_parser("reset-password", help="비밀번호 초기화 (임시 비밀번호 발급)")
    r.add_argument("emp_no")

    args = parser.parse_args()
    if args.cmd in (None, "serve"):
        if args.cmd is None:
            args = parser.parse_args(["serve"])
        serve(args)
    elif args.cmd == "create-admin":
        create_admin(args)
    elif args.cmd == "reset-password":
        reset_password(args)


if __name__ == "__main__":
    main()

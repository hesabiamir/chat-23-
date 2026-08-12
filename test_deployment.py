import json
import re
import shlex
from pathlib import Path

import pytest

from railway_start import configure_runtime, uvicorn_command


ROOT = Path(__file__).resolve().parent


def _docker_instructions() -> list[str]:
    physical = (ROOT / "Dockerfile").read_text(encoding="utf-8").splitlines()
    logical: list[str] = []
    pending = ""
    for raw in physical:
        line = raw.strip()
        if not line or line.startswith("#"):
            continue
        pending = f"{pending} {line}".strip()
        if pending.endswith("\\"):
            pending = pending[:-1].rstrip()
            continue
        logical.append(pending)
        pending = ""
    assert not pending
    return logical


def test_every_docker_copy_source_exists_in_the_build_context():
    sources: list[str] = []
    for instruction in _docker_instructions():
        if not instruction.upper().startswith("COPY "):
            continue
        arguments = shlex.split(instruction[5:], posix=True)
        assert len(arguments) >= 2
        sources.extend(arguments[:-1])
    assert sources
    for source in sources:
        candidate = ROOT / source.removeprefix("./").rstrip("/")
        assert candidate.exists(), f"Docker COPY source is missing: {source}"


def test_docker_never_depends_on_pyproject_or_an_ignored_source():
    docker = (ROOT / "Dockerfile").read_text(encoding="utf-8")
    assert (ROOT / "pyproject.toml").is_file()
    assert "COPY pyproject.toml" not in docker
    assert "COPY ./pyproject.toml" not in docker
    ignored = (ROOT / ".dockerignore").read_text(encoding="utf-8").splitlines()
    required = {
        "requirements.lock.txt", "main.py", "ui_templates.py", "rag_engine.py",
        "deep_rag.py", "release_info.py", "source_quality.py", "provider_runtime.py",
        "runtime_guards.py", "focused_qa.py", "ops_runtime.py", "ui_components.py", "barsan_cargo.py",
        "barsan_location.py", "railway_start.py",
        "FAQ_TEMPLATE.csv", "thinking_loader.mp4",
    }
    normalized = {line.strip().rstrip("/") for line in ignored}
    assert required.isdisjoint(normalized)
    assert "COPY ./builtin_sources/" not in docker


def test_dependency_lock_is_single_source_and_fully_pinned():
    assert (ROOT / "requirements.txt").read_text(encoding="utf-8").strip() == "-r requirements.lock.txt"
    lines = [line.strip() for line in (ROOT / "requirements.lock.txt").read_text(encoding="utf-8").splitlines() if line.strip()]
    assert len(lines) >= 30
    assert all(re.fullmatch(r"[A-Za-z0-9_.-]+==[A-Za-z0-9_.+-]+", line) for line in lines)
    names = [line.split("==", 1)[0].lower().replace("_", "-") for line in lines]
    assert len(names) == len(set(names))


def test_railway_uses_one_explicit_docker_build_and_start_path():
    config = json.loads((ROOT / "railway.json").read_text(encoding="utf-8"))
    assert config["build"] == {"builder": "DOCKERFILE", "dockerfilePath": "Dockerfile"}
    assert config["deploy"]["preDeployCommand"] is None
    assert config["deploy"]["healthcheckPath"] == "/healthz"
    assert config["deploy"]["healthcheckTimeout"] == 20
    assert config["deploy"]["restartPolicyType"] == "ON_FAILURE"
    assert config["deploy"]["restartPolicyMaxRetries"] == 3
    assert "startCommand" not in config["deploy"]
    assert not (ROOT / "Procfile").exists()
    assert not (ROOT / "nixpacks.toml").exists()


def test_runtime_contract_validates_network_storage_and_privileges():
    launcher = (ROOT / "railway_start.py").read_text(encoding="utf-8")
    docker = (ROOT / "Dockerfile").read_text(encoding="utf-8")
    assert "PORT must be an integer between 1 and 65535" in launcher
    assert '"0.0.0.0"' in launcher
    assert 'env["PORT"]' in launcher
    assert 'env.setdefault("TRUSTED_PROXY_IPS", "127.0.0.1")' in launcher
    assert 'env.get("RAILWAY_VOLUME_MOUNT_PATH")' in launcher
    assert "os.execvpe" in launcher
    assert "os.setgroups([])" in launcher and "os.setuid(uid)" in launcher
    assert 'ENTRYPOINT ["python", "/app/railway_start.py"]' in docker


def test_health_endpoint_is_liveness_only_and_readiness_remains_available():
    source = (ROOT / "main.py").read_text(encoding="utf-8")
    health = source[source.index("@app.get('/healthz')"):source.index("@app.get('/readyz')")]
    assert "get_db" not in health
    assert "httpx" not in health
    assert "'status':'ok'" in health
    assert "@app.get('/readyz')" in source


def test_retrieval_accepts_quality_gated_partial_sources():
    source = (ROOT / "main.py").read_text(encoding="utf-8")
    retrieval = source[source.index("def retrieve(question:"):source.index("_retrieve_document_chunks = retrieve")]
    assert "d.status='ready'" not in retrieval
    assert "d.status IN ('ready','partial')" in retrieval
    assert "def _builtin_page_rescue" in retrieval
    assert "def _bundled_preindex_page_rescue" in retrieval
    assert "bundled_preindex_rescue" in retrieval


def test_sensitive_and_generated_files_are_excluded_from_context_and_git():
    for ignore_name in (".dockerignore", ".gitignore"):
        content = (ROOT / ignore_name).read_text(encoding="utf-8")
        rules = {line.strip() for line in content.splitlines() if line.strip() and not line.startswith("#")}
        assert ".env" in content and ".env.*" in content and "!.env.example" in content
        assert any(rule.rstrip("/") == "__pycache__" for rule in rules)
        assert "*.py" not in rules
        assert "*.db" in content and "*.zip" in content


def test_production_image_has_no_secret_build_arguments_or_embedded_environment_file():
    docker = (ROOT / "Dockerfile").read_text(encoding="utf-8")
    forbidden = ("JWT_SECRET", "INITIAL_ADMIN_PASSWORD", "AI_API_KEY", "GEMINI_API_KEY", "COPY .env")
    assert all(item not in docker for item in forbidden)
    assert "COPY . /app" not in docker and "COPY . ." not in docker


def test_launcher_maps_railway_volume_and_dynamic_port():
    env = configure_runtime({"PORT": "9123", "RAILWAY_VOLUME_MOUNT_PATH": "/mnt/barsan"})
    assert env["DATABASE_URL"] == "sqlite:////mnt/barsan/barsan.db"
    assert env["UPLOAD_DIR"] == "/mnt/barsan/uploads"
    command = uvicorn_command(env)
    assert command[command.index("--host") + 1] == "0.0.0.0"
    assert command[command.index("--port") + 1] == "9123"
    assert command[command.index("--forwarded-allow-ips") + 1] == "127.0.0.1"


@pytest.mark.parametrize("value", ["", "zero", "0", "65536"])
def test_launcher_rejects_invalid_ports_before_start(value):
    with pytest.raises(RuntimeError, match="PORT"):
        configure_runtime({"PORT": value})


def test_launcher_rejects_filesystem_root_as_data_directory():
    with pytest.raises(RuntimeError, match="DATA_DIR"):
        configure_runtime({"DATA_DIR": "/"})


def test_release_contains_no_bundled_knowledge_sources():
    assert not list(ROOT.glob("builtin_sources.bundle.part*"))
    assert not (ROOT / "install_builtin_sources.py").exists()
    docker = (ROOT / "Dockerfile").read_text(encoding="utf-8")
    assert "builtin_sources.bundle" not in docker
    assert "install_builtin_sources.py" not in docker
    source = (ROOT / "main.py").read_text(encoding="utf-8")
    assert "disable_legacy_builtin_sources_fast" in source
    assert "_post_start_maintenance" in source
    lifespan = source[source.index("@asynccontextmanager"):source.index("app = FastAPI") ]
    assert "await asyncio.to_thread(purge_legacy_builtin_sources)" not in lifespan


def test_normal_railway_start_does_not_recursively_walk_the_volume():
    source = (ROOT / "railway_start.py").read_text(encoding="utf-8")
    assert 'BARSAN_REPAIR_VOLUME_OWNERSHIP' in source
    repair_branch = source[source.index('if repair_all:'):source.index('ownership_marker.touch')]
    assert 'os.walk(data_root' in repair_branch
    prefix = source[:source.index('if repair_all:')]
    assert 'os.walk(data_root' not in prefix


def test_heavy_schema_work_is_deferred_until_after_socket_bind():
    source = (ROOT / "main.py").read_text(encoding="utf-8")
    assert 'def ensure_schema(*, defer_heavy: bool = False)' in source
    assert 'def _ensure_base_schema(*, defer_heavy: bool = False)' in source
    lifespan = source[source.index('@asynccontextmanager'):source.index('app = FastAPI')]
    bootstrap_once = source[source.index('async def _bootstrap_once'):source.index('async def _bootstrap_runtime')]
    bootstrap = source[source.index('async def _bootstrap_runtime'):source.index('@asynccontextmanager')]
    assert 'ensure_schema' not in lifespan
    assert 'schema_revision_applied' not in lifespan
    assert '_BOOT_TASK=asyncio.create_task(_bootstrap_runtime()' in lifespan
    assert 'yield' in lifespan
    assert 'ensure_schema,defer_heavy=True' in bootstrap_once
    assert '_POST_START_TASK=asyncio.create_task(_post_start_maintenance()' in bootstrap
    assert 'BARSAN_READY' in bootstrap
    base_schema = source[source.index('def _ensure_base_schema'):source.index('def backfill_fts')]
    assert 'if not defer_heavy:' in base_schema


def test_existing_schema_can_skip_full_migration_and_probe_core_columns():
    source = (ROOT / "main.py").read_text(encoding="utf-8")
    assert 'def schema_revision_applied() -> bool:' in source
    probe = source[source.index('def schema_revision_applied() -> bool:'):source.index('def run_deferred_schema_maintenance')]
    bootstrap_once = source[source.index('async def _bootstrap_once'):source.index('async def _bootstrap_runtime')]
    assert "'users': {'id','username','email','password_hash','salt','role','is_active','is_owner'}" in probe
    assert 'schema_current=await asyncio.to_thread(schema_revision_applied)' in bootstrap_once
    assert 'if not schema_current:' in bootstrap_once
    assert 'schema verification failed' in bootstrap_once


def test_railway_probes_and_static_shell_bypass_request_metrics_and_boot_gate():
    source = (ROOT / "main.py").read_text(encoding="utf-8")
    middleware = source[source.index("@app.middleware('http')"):source.index("@app.get('/healthz')")]
    assert "boot_bypass_paths={'/healthz','/readyz','/api/v1/system/bootstrap'}" in middleware
    assert "static_shell_paths={'/','/widget','/widget.js','/thinking-loader.mp4','/favicon.ico'}" in middleware
    bypass = middleware[middleware.index('boot_bypass_paths='):middleware.index('boot=_boot_state_snapshot()')]
    assert 'return await call_next(request)' in bypass
    assert '_record_request_metric' not in bypass


def test_healthcheck_reports_ready_only_after_verified_bootstrap():
    source = (ROOT / "main.py").read_text(encoding="utf-8")
    health = source[source.index("@app.get('/healthz')"):source.index("@app.get('/api/v1/system/bootstrap')")]
    assert "ready=boot.get('status')=='ready'" in health
    assert 'status_code=200 if ready else 503' in health
    assert 'get_db' not in health


def test_railway_does_not_enforce_redundant_process_flock_by_default():
    source = (ROOT / "main.py").read_text(encoding="utf-8")
    assert 'SQLITE_REPLICA_LOCK_FORCE_ON_RAILWAY' in source
    assert 'not _RAILWAY_RUNTIME or SQLITE_REPLICA_LOCK_FORCE_ON_RAILWAY' in source
    variables = (ROOT / 'RAILWAY_VARIABLES_R35_3_4.txt').read_text(encoding='utf-8')
    assert 'SQLITE_REPLICA_LOCK_ENABLED=false' in variables
    assert 'SQLITE_REPLICA_LOCK_FORCE_ON_RAILWAY=false' in variables

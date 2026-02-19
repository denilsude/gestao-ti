<!DOCTYPE html>
<html lang="pt-BR">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Login — Gestão TI</title>
    <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/css/bootstrap.min.css" rel="stylesheet">
    <link href="https://cdn.jsdelivr.net/npm/bootstrap-icons@1.11.3/font/bootstrap-icons.min.css" rel="stylesheet">
    <style>
        body {
            min-height: 100vh;
            background: linear-gradient(135deg, #1e293b 0%, #0f172a 100%);
            display: flex; align-items: center; justify-content: center;
            font-family: 'Segoe UI', sans-serif;
        }
        .login-card {
            width: 100%; max-width: 420px;
            background: #fff; border-radius: 16px;
            box-shadow: 0 20px 60px rgba(0,0,0,.4);
            overflow: hidden;
        }
        .login-header {
            background: linear-gradient(135deg, #3b82f6, #1d4ed8);
            padding: 2rem; text-align: center; color: #fff;
        }
        .login-header .icon {
            width: 64px; height: 64px; background: rgba(255,255,255,.2);
            border-radius: 16px; display: inline-flex;
            align-items: center; justify-content: center;
            font-size: 1.8rem; margin-bottom: 1rem;
        }
        .login-header h4 { font-weight: 700; margin: 0; }
        .login-header p { opacity: .8; font-size: .9rem; margin: .25rem 0 0; }
        .login-body { padding: 2rem; }
        .form-control { border-radius: 10px; padding: .7rem 1rem; border-color: #e2e8f0; }
        .form-control:focus { border-color: #3b82f6; box-shadow: 0 0 0 3px rgba(59,130,246,.15); }
        .btn-login {
            background: linear-gradient(135deg, #3b82f6, #1d4ed8);
            border: none; border-radius: 10px; padding: .75rem;
            font-weight: 600; font-size: .95rem; color: #fff;
            width: 100%; transition: opacity .2s;
        }
        .btn-login:hover { opacity: .9; color: #fff; }
        .input-group-text { border-radius: 10px 0 0 10px; background: #f8fafc; border-color: #e2e8f0; }
        .input-group .form-control { border-radius: 0 10px 10px 0; }
    </style>
</head>
<body>
<div class="login-card">
    <div class="login-header">
        <div class="icon"><i class="bi bi-cpu-fill"></i></div>
        <h4>Gestão TI</h4>
        <p>Sistema de Controle de Patrimônio</p>
    </div>
    <div class="login-body">
        @if($errors->any())
            <div class="alert alert-danger d-flex align-items-center gap-2 mb-3" style="border-radius:10px;border:none;font-size:.875rem">
                <i class="bi bi-exclamation-triangle-fill"></i>
                {{ $errors->first() }}
            </div>
        @endif

        <form method="POST" action="{{ route('login.post') }}">
            @csrf
            <div class="mb-3">
                <label class="form-label fw-500 text-secondary small">E-mail</label>
                <div class="input-group">
                    <span class="input-group-text"><i class="bi bi-envelope text-secondary"></i></span>
                    <input type="email" name="email" class="form-control @error('email') is-invalid @enderror"
                           value="{{ old('email') }}" placeholder="seu@email.com" required autofocus>
                </div>
            </div>
            <div class="mb-4">
                <label class="form-label fw-500 text-secondary small">Senha</label>
                <div class="input-group">
                    <span class="input-group-text"><i class="bi bi-lock text-secondary"></i></span>
                    <input type="password" name="password" class="form-control" placeholder="••••••••" required>
                </div>
            </div>
            <div class="form-check mb-4">
                <input class="form-check-input" type="checkbox" name="remember" id="remember">
                <label class="form-check-label text-secondary small" for="remember">Lembrar-me</label>
            </div>
            <button type="submit" class="btn-login">
                <i class="bi bi-box-arrow-in-right me-2"></i>Entrar
            </button>
        </form>
    </div>
</div>
<script src="https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/js/bootstrap.bundle.min.js"></script>
</body>
</html>

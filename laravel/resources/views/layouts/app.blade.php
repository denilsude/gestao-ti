<!DOCTYPE html>
<html lang="pt-BR">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <meta name="csrf-token" content="{{ csrf_token() }}">
    <title>@yield('title', 'Iventa')</title>

    <!-- Bootstrap 5 -->
    <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/css/bootstrap.min.css" rel="stylesheet">
    <!-- Bootstrap Icons -->
    <link href="https://cdn.jsdelivr.net/npm/bootstrap-icons@1.11.3/font/bootstrap-icons.min.css" rel="stylesheet">
    <!-- DataTables -->
    <link href="https://cdn.datatables.net/1.13.8/css/dataTables.bootstrap5.min.css" rel="stylesheet">

    <style>
        :root {
            --sidebar-bg: #1e293b;
            --sidebar-width: 260px;
            --topbar-height: 60px;
            --accent: #3b82f6;
        }
        body { background: #f1f5f9; font-family: 'Segoe UI', sans-serif; }

        /* Sidebar */
        #sidebar {
            position: fixed; top: 0; left: 0; bottom: 0;
            width: var(--sidebar-width);
            background: var(--sidebar-bg);
            z-index: 1000;
            overflow-y: auto;
            transition: transform .3s;
        }
        #sidebar .brand {
            padding: 1.25rem 1.5rem;
            border-bottom: 1px solid rgba(255,255,255,.08);
        }
        #sidebar .brand h5 { color: #fff; margin: 0; font-weight: 700; font-size: 1.1rem; }
        #sidebar .brand small { color: #94a3b8; font-size: .75rem; }
        #sidebar .nav-label {
            color: #64748b; font-size: .7rem; font-weight: 600;
            text-transform: uppercase; letter-spacing: .08em;
            padding: .75rem 1.5rem .25rem;
        }
        #sidebar .nav-link {
            color: #94a3b8; padding: .6rem 1.5rem;
            display: flex; align-items: center; gap: .65rem;
            border-radius: 0; font-size: .9rem;
            transition: all .2s;
        }
        #sidebar .nav-link:hover, #sidebar .nav-link.active {
            color: #fff; background: rgba(255,255,255,.07);
            border-left: 3px solid var(--accent);
        }
        #sidebar .nav-link i { font-size: 1.1rem; width: 20px; }

        /* Main */
        #main { margin-left: var(--sidebar-width); min-height: 100vh; }

        /* Topbar */
        #topbar {
            height: var(--topbar-height);
            background: #fff;
            border-bottom: 1px solid #e2e8f0;
            display: flex; align-items: center;
            padding: 0 1.5rem;
            position: sticky; top: 0; z-index: 999;
            gap: 1rem;
        }
        #topbar .page-title { font-weight: 600; font-size: 1.05rem; color: #1e293b; flex: 1; }
        #topbar .user-info { font-size: .85rem; color: #64748b; }

        /* Content */
        #content { padding: 1.75rem; }

        /* Cards */
        .stat-card {
            border: none; border-radius: 12px;
            box-shadow: 0 1px 3px rgba(0,0,0,.08);
            transition: transform .2s, box-shadow .2s;
        }
        .stat-card:hover { transform: translateY(-2px); box-shadow: 0 4px 12px rgba(0,0,0,.12); }
        .stat-card .icon-box {
            width: 52px; height: 52px; border-radius: 12px;
            display: flex; align-items: center; justify-content: center;
            font-size: 1.4rem;
        }

        /* Alerts */
        .alert { border-radius: 10px; border: none; }

        /* Tables */
        .table th { font-size: .8rem; text-transform: uppercase; letter-spacing: .05em; color: #64748b; font-weight: 600; }
        .table td { vertical-align: middle; }
        .badge { font-size: .75rem; padding: .35em .65em; }

        /* Forms */
        .form-label { font-size: .85rem; font-weight: 500; color: #374151; }
        .form-control, .form-select { border-radius: 8px; border-color: #d1d5db; font-size: .9rem; }
        .form-control:focus, .form-select:focus { border-color: var(--accent); box-shadow: 0 0 0 3px rgba(59,130,246,.15); }

        /* Buttons */
        .btn { border-radius: 8px; font-size: .875rem; font-weight: 500; }
        .btn-primary { background: var(--accent); border-color: var(--accent); }

        @media (max-width: 768px) {
            #sidebar { transform: translateX(-100%); }
            #sidebar.show { transform: translateX(0); }
            #main { margin-left: 0; }
        }
    </style>
    @stack('styles')
</head>
<body>

<!-- Sidebar -->
<nav id="sidebar">
    <div class="brand">
        <h5><i class="bi bi-box-seam text-primary me-2"></i>Iventa</h5>
        <small>Gestão de Inventário</small>
    </div>

    <div class="pt-2">
        <div class="nav-label">Principal</div>
        <a href="{{ route('dashboard') }}" class="nav-link {{ request()->routeIs('dashboard') ? 'active' : '' }}">
            <i class="bi bi-speedometer2"></i> Dashboard
        </a>

        <div class="nav-label mt-2">Patrimônio</div>
        <a href="{{ route('equipments.index') }}" class="nav-link {{ request()->routeIs('equipments.*') ? 'active' : '' }}">
            <i class="bi bi-pc-display"></i> Equipamentos
        </a>
        <a href="{{ route('transfers.index') }}" class="nav-link {{ request()->routeIs('transfers.*') ? 'active' : '' }}">
            <i class="bi bi-geo-alt"></i> Localização
        </a>

        <div class="nav-label mt-2">Manutenção</div>
        <a href="{{ route('maintenances.index') }}" class="nav-link {{ request()->routeIs('maintenances.*') ? 'active' : '' }}">
            <i class="bi bi-tools"></i> Manutenções
        </a>

        <div class="nav-label mt-2">Cadastros</div>
        <a href="{{ route('departments.index') }}" class="nav-link {{ request()->routeIs('departments.*') ? 'active' : '' }}">
            <i class="bi bi-building"></i> Departamentos
        </a>
        <a href="{{ route('users.index') }}" class="nav-link {{ request()->routeIs('users.*') ? 'active' : '' }}">
            <i class="bi bi-people"></i> Usuários
        </a>
    </div>

    <div class="mt-auto p-3" style="position:absolute;bottom:0;width:100%;border-top:1px solid rgba(255,255,255,.08)">
        <div class="d-flex align-items-center gap-2 mb-2">
            <div class="rounded-circle bg-primary d-flex align-items-center justify-content-center text-white" style="width:32px;height:32px;font-size:.85rem;font-weight:600">
                {{ strtoupper(substr(auth()->user()->name, 0, 1)) }}
            </div>
            <div>
                <div class="text-white" style="font-size:.8rem;font-weight:600">{{ auth()->user()->name }}</div>
                <div class="text-secondary" style="font-size:.7rem">{{ auth()->user()->isAdmin() ? 'Administrador' : 'Operacional' }}</div>
            </div>
        </div>
        <form method="POST" action="{{ route('logout') }}">
            @csrf
            <button class="btn btn-sm btn-outline-secondary w-100 text-white border-secondary">
                <i class="bi bi-box-arrow-right me-1"></i>Sair
            </button>
        </form>
    </div>
</nav>

<!-- Main -->
<div id="main">
    <!-- Topbar -->
    <div id="topbar">
        <button class="btn btn-sm btn-light d-md-none" onclick="document.getElementById('sidebar').classList.toggle('show')">
            <i class="bi bi-list fs-5"></i>
        </button>
        <span class="page-title">@yield('page-title', 'Dashboard')</span>
        <span class="user-info d-none d-md-block">
            <i class="bi bi-clock me-1"></i>{{ now()->format('d/m/Y H:i') }}
        </span>
    </div>

    <!-- Content -->
    <div id="content">
        @if(session('success'))
            <div class="alert alert-success alert-dismissible fade show d-flex align-items-center gap-2 mb-3" role="alert">
                <i class="bi bi-check-circle-fill"></i>
                {{ session('success') }}
                <button type="button" class="btn-close" data-bs-dismiss="alert"></button>
            </div>
        @endif
        @if(session('error'))
            <div class="alert alert-danger alert-dismissible fade show d-flex align-items-center gap-2 mb-3" role="alert">
                <i class="bi bi-exclamation-triangle-fill"></i>
                {{ session('error') }}
                <button type="button" class="btn-close" data-bs-dismiss="alert"></button>
            </div>
        @endif

        @yield('content')
    </div>
</div>

<!-- Bootstrap JS -->
<script src="https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/js/bootstrap.bundle.min.js"></script>
<!-- jQuery -->
<script src="https://code.jquery.com/jquery-3.7.1.min.js"></script>
<!-- DataTables -->
<script src="https://cdn.datatables.net/1.13.8/js/jquery.dataTables.min.js"></script>
<script src="https://cdn.datatables.net/1.13.8/js/dataTables.bootstrap5.min.js"></script>
<!-- SweetAlert2 -->
<script src="https://cdn.jsdelivr.net/npm/sweetalert2@11"></script>

<script>
// Confirm delete
document.querySelectorAll('.btn-delete').forEach(btn => {
    btn.addEventListener('click', function(e) {
        e.preventDefault();
        const form = this.closest('form');
        Swal.fire({
            title: 'Confirmar exclusão',
            text: 'Esta ação não pode ser desfeita.',
            icon: 'warning',
            showCancelButton: true,
            confirmButtonColor: '#ef4444',
            cancelButtonColor: '#6b7280',
            confirmButtonText: 'Sim, excluir',
            cancelButtonText: 'Cancelar'
        }).then(result => { if (result.isConfirmed) form.submit(); });
    });
});
</script>
@stack('scripts')
</body>
</html>

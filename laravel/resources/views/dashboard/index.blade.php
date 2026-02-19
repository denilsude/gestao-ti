@extends('layouts.app')
@section('title', 'Dashboard — Iventa')
@section('page-title', 'Dashboard')

@push('styles')
<style>
.stat-card .icon-box.blue   { background: #eff6ff; color: #3b82f6; }
.stat-card .icon-box.green  { background: #f0fdf4; color: #22c55e; }
.stat-card .icon-box.orange { background: #fff7ed; color: #f97316; }
.stat-card .icon-box.red    { background: #fef2f2; color: #ef4444; }
.stat-card .value { font-size: 2rem; font-weight: 700; color: #1e293b; line-height: 1; }
.stat-card .label { font-size: .8rem; color: #64748b; margin-top: .25rem; }
</style>
@endpush

@section('content')

{{-- Stat Cards --}}
<div class="row g-3 mb-4">
    <div class="col-6 col-md-3">
        <div class="card stat-card p-3">
            <div class="d-flex align-items-center gap-3">
                <div class="icon-box blue"><i class="bi bi-pc-display"></i></div>
                <div>
                    <div class="value">{{ $stats['total'] ?? 0 }}</div>
                    <div class="label">Total de Equipamentos</div>
                </div>
            </div>
        </div>
    </div>
    <div class="col-6 col-md-3">
        <div class="card stat-card p-3">
            <div class="d-flex align-items-center gap-3">
                <div class="icon-box green"><i class="bi bi-check-circle"></i></div>
                <div>
                    <div class="value">{{ $stats['operational'] ?? 0 }}</div>
                    <div class="label">Operacionais</div>
                </div>
            </div>
        </div>
    </div>
    <div class="col-6 col-md-3">
        <div class="card stat-card p-3">
            <div class="d-flex align-items-center gap-3">
                <div class="icon-box orange"><i class="bi bi-tools"></i></div>
                <div>
                    <div class="value">{{ $stats['in_maintenance'] ?? 0 }}</div>
                    <div class="label">Em Manutenção</div>
                </div>
            </div>
        </div>
    </div>
    <div class="col-6 col-md-3">
        <div class="card stat-card p-3">
            <div class="d-flex align-items-center gap-3">
                <div class="icon-box red"><i class="bi bi-exclamation-triangle"></i></div>
                <div>
                    <div class="value">{{ $stats['inactive'] ?? 0 }}</div>
                    <div class="label">Inativos/Parados</div>
                </div>
            </div>
        </div>
    </div>
</div>

{{-- Charts --}}
<div class="row g-3 mb-4">
    <div class="col-md-4">
        <div class="card border-0 shadow-sm p-3" style="border-radius:12px">
            <h6 class="fw-600 text-secondary mb-2" style="font-size:.85rem;text-transform:uppercase;letter-spacing:.05em">Por Situação</h6>
            <canvas id="chartSituation" height="130"></canvas>
        </div>
    </div>
    <div class="col-md-8">
        <div class="card border-0 shadow-sm p-3" style="border-radius:12px">
            <h6 class="fw-600 text-secondary mb-2" style="font-size:.85rem;text-transform:uppercase;letter-spacing:.05em">Por Departamento</h6>
            <canvas id="chartSector" height="130"></canvas>
        </div>
    </div>
</div>

{{-- Maintenance Schedule --}}
<div class="row g-3">
    @if(!empty($schedule['overdue']) && count($schedule['overdue']) > 0)
    <div class="col-md-6">
        <div class="card border-0 shadow-sm" style="border-radius:12px">
            <div class="card-header bg-danger text-white d-flex align-items-center gap-2" style="border-radius:12px 12px 0 0;border:none">
                <i class="bi bi-exclamation-triangle-fill"></i>
                <span class="fw-600">Manutenções Atrasadas</span>
                <span class="badge bg-white text-danger ms-auto">{{ count($schedule['overdue']) }}</span>
            </div>
            <div class="card-body p-0">
                <ul class="list-group list-group-flush">
                    @foreach($schedule['overdue'] as $m)
                    <li class="list-group-item d-flex justify-content-between align-items-center px-3 py-2">
                        <div>
                            <div class="fw-500" style="font-size:.875rem">{{ $m->equipment->specifications ?? '—' }}</div>
                            <small class="text-muted">{{ $m->maintenanceType->name ?? '—' }}</small>
                        </div>
                        <span class="badge bg-danger">{{ \Carbon\Carbon::parse($m->scheduled_date)->format('d/m/Y') }}</span>
                    </li>
                    @endforeach
                </ul>
            </div>
        </div>
    </div>
    @endif

    @if(!empty($schedule['upcoming']) && count($schedule['upcoming']) > 0)
    <div class="col-md-6">
        <div class="card border-0 shadow-sm" style="border-radius:12px">
            <div class="card-header bg-warning text-dark d-flex align-items-center gap-2" style="border-radius:12px 12px 0 0;border:none">
                <i class="bi bi-calendar-check"></i>
                <span class="fw-600">Próximas Manutenções</span>
                <span class="badge bg-dark ms-auto">{{ count($schedule['upcoming']) }}</span>
            </div>
            <div class="card-body p-0">
                <ul class="list-group list-group-flush">
                    @foreach($schedule['upcoming'] as $m)
                    <li class="list-group-item d-flex justify-content-between align-items-center px-3 py-2">
                        <div>
                            <div class="fw-500" style="font-size:.875rem">{{ $m->equipment->specifications ?? '—' }}</div>
                            <small class="text-muted">{{ $m->maintenanceType->name ?? '—' }}</small>
                        </div>
                        <span class="badge bg-warning text-dark">{{ \Carbon\Carbon::parse($m->scheduled_date)->format('d/m/Y') }}</span>
                    </li>
                    @endforeach
                </ul>
            </div>
        </div>
    </div>
    @endif

    @if((empty($schedule['overdue']) || count($schedule['overdue']) === 0) && (empty($schedule['upcoming']) || count($schedule['upcoming']) === 0))
    <div class="col-12">
        <div class="card border-0 shadow-sm p-4 text-center" style="border-radius:12px">
            <i class="bi bi-check-circle text-success" style="font-size:2.5rem"></i>
            <p class="text-muted mt-2 mb-0">Nenhuma manutenção pendente ou atrasada.</p>
        </div>
    </div>
    @endif
</div>

@endsection

@push('scripts')
<script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.2/dist/chart.umd.min.js"></script>
<script>
const situationData = @json($stats['by_situation'] ?? []);
const sectorData    = @json($stats['by_sector'] ?? []);

const colors = ['#3b82f6','#22c55e','#f97316','#ef4444','#8b5cf6','#06b6d4','#f59e0b','#ec4899'];

if (situationData.length) {
    new Chart(document.getElementById('chartSituation'), {
        type: 'doughnut',
        data: {
            labels: situationData.map(d => d.name),
            datasets: [{ data: situationData.map(d => d.total), backgroundColor: colors, borderWidth: 2 }]
        },
        options: { plugins: { legend: { position: 'bottom', labels: { boxWidth: 12, font: { size: 11 } } } }, cutout: '65%' }
    });
}

if (sectorData.length) {
    new Chart(document.getElementById('chartSector'), {
        type: 'bar',
        data: {
            labels: sectorData.map(d => d.name),
            datasets: [{ label: 'Equipamentos', data: sectorData.map(d => d.total),
                backgroundColor: '#3b82f6', borderRadius: 6 }]
        },
        options: { plugins: { legend: { display: false } }, scales: { y: { beginAtZero: true, ticks: { stepSize: 1 } } } }
    });
}
</script>
@endpush

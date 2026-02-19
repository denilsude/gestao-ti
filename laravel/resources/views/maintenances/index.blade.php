@extends('layouts.app')
@section('title', 'Manutenções — Iventa')
@section('page-title', 'Manutenções')

@section('content')
<div class="d-flex justify-content-between align-items-center mb-3">
    <p class="text-muted mb-0" style="font-size:.875rem">Controle de manutenções preventivas e corretivas</p>
    <a href="{{ route('maintenances.create') }}" class="btn btn-primary">
        <i class="bi bi-plus-lg me-1"></i>Agendar Manutenção
    </a>
</div>

{{-- Schedule alerts --}}
@if(!empty($schedule['overdue']) && count($schedule['overdue']) > 0)
<div class="alert alert-danger d-flex align-items-center gap-2 mb-3">
    <i class="bi bi-exclamation-triangle-fill fs-5"></i>
    <strong>{{ count($schedule['overdue']) }} manutenção(ões) atrasada(s)!</strong>
    Verifique os itens marcados abaixo.
</div>
@endif

<div class="card border-0 shadow-sm" style="border-radius:12px">
    <div class="card-body p-0">
        <div class="table-responsive">
            <table class="table table-hover mb-0">
                <thead class="bg-light">
                    <tr>
                        <th class="ps-3">Equipamento</th>
                        <th>Tipo</th>
                        <th>Técnico</th>
                        <th>Data Agendada</th>
                        <th>Custo</th>
                        <th>Status</th>
                        <th class="text-end pe-3">Ações</th>
                    </tr>
                </thead>
                <tbody>
                    @forelse($maintenances as $m)
                    @php
                        $isOverdue = $m->status === 'agendada' && \Carbon\Carbon::parse($m->scheduled_date)->isPast();
                    @endphp
                    <tr class="{{ $isOverdue ? 'table-danger' : '' }}">
                        <td class="ps-3 fw-500">{{ $m->equipment->specifications ?? '—' }}</td>
                        <td><small>{{ $m->maintenanceType->name ?? '—' }}</small></td>
                        <td><small>{{ $m->technician ?? '—' }}</small></td>
                        <td>
                            <small class="{{ $isOverdue ? 'text-danger fw-600' : 'text-muted' }}">
                                {{ \Carbon\Carbon::parse($m->scheduled_date)->format('d/m/Y') }}
                                @if($isOverdue) <i class="bi bi-exclamation-circle"></i> @endif
                            </small>
                        </td>
                        <td><small>{{ $m->cost ? 'R$ '.number_format($m->cost, 2, ',', '.') : '—' }}</small></td>
                        <td>
                            @if($m->status === 'concluida')
                                <span class="badge bg-success">Concluída</span>
                            @elseif($isOverdue)
                                <span class="badge bg-danger">Atrasada</span>
                            @else
                                <span class="badge bg-warning text-dark">Agendada</span>
                            @endif
                        </td>
                        <td class="text-end pe-3">
                            <div class="d-flex gap-1 justify-content-end">
                                @if($m->status !== 'concluida')
                                <form method="POST" action="{{ route('maintenances.complete', $m) }}" class="d-inline">
                                    @csrf
                                    <button type="button" class="btn btn-sm btn-success btn-complete"
                                            data-desc="{{ $m->equipment->specifications ?? 'equipamento' }}">
                                        <i class="bi bi-check-circle"></i>
                                    </button>
                                </form>
                                <a href="{{ route('maintenances.edit', $m) }}" class="btn btn-sm btn-outline-primary">
                                    <i class="bi bi-pencil"></i>
                                </a>
                                @endif
                                <form method="POST" action="{{ route('maintenances.destroy', $m) }}" class="d-inline">
                                    @csrf @method('DELETE')
                                    <button type="button" class="btn btn-sm btn-outline-danger btn-delete">
                                        <i class="bi bi-trash"></i>
                                    </button>
                                </form>
                            </div>
                        </td>
                    </tr>
                    @empty
                    <tr>
                        <td colspan="7" class="text-center text-muted py-4">
                            <i class="bi bi-tools" style="font-size:2rem;display:block;margin-bottom:.5rem"></i>
                            Nenhuma manutenção registrada.
                        </td>
                    </tr>
                    @endforelse
                </tbody>
            </table>
        </div>
        @if($maintenances->hasPages())
        <div class="px-3 py-2 border-top">{{ $maintenances->links() }}</div>
        @endif
    </div>
</div>
@endsection

@push('scripts')
<script>
document.querySelectorAll('.btn-complete').forEach(btn => {
    btn.addEventListener('click', function() {
        const form = this.closest('form');
        Swal.fire({
            title: 'Concluir Manutenção',
            text: `Marcar manutenção de "${this.dataset.desc}" como concluída?`,
            icon: 'question',
            showCancelButton: true,
            confirmButtonColor: '#22c55e',
            cancelButtonColor: '#6b7280',
            confirmButtonText: 'Sim, concluir',
            cancelButtonText: 'Cancelar'
        }).then(r => { if (r.isConfirmed) form.submit(); });
    });
});
</script>
@endpush

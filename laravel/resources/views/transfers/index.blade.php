@extends('layouts.app')
@section('title', 'Localização — Iventa')
@section('page-title', 'Localização de Equipamentos')

@section('content')
<div class="d-flex justify-content-between align-items-center mb-3">
    <p class="text-muted mb-0" style="font-size:.875rem">Controle de localização e departamento dos equipamentos</p>
    <a href="{{ route('transfers.create') }}" class="btn btn-primary">
        <i class="bi bi-plus-lg me-1"></i>Registrar Localização
    </a>
</div>

<div class="card border-0 shadow-sm" style="border-radius:12px">
    <div class="card-body p-0">
        <div class="table-responsive">
            <table class="table table-hover mb-0">
                <thead class="bg-light">
                    <tr>
                        <th class="ps-3">Equipamento</th>
                        <th>Patrimônio</th>
                        <th>Departamento</th>
                        <th>Usuário Responsável</th>
                        <th>Registrado por</th>
                        <th>Data</th>
                        <th class="text-end pe-3">Ações</th>
                    </tr>
                </thead>
                <tbody>
                    @forelse($transfers as $t)
                    <tr>
                        <td class="ps-3 fw-500">{{ $t->equipment->specifications ?? '—' }}</td>
                        <td><span class="badge bg-light text-dark border">{{ $t->equipment->tombo ?? '—' }}</span></td>
                        <td>{{ $t->sector->name ?? '—' }}</td>
                        <td>
                            @if($t->responsible)
                                <span class="badge bg-info text-dark">
                                    <i class="bi bi-person me-1"></i>{{ $t->responsible->name }}
                                </span>
                            @else
                                <small class="text-muted">Compartilhado</small>
                            @endif
                        </td>
                        <td><small class="text-muted">{{ $t->user->name ?? '—' }}</small></td>
                        <td><small class="text-muted">{{ $t->created_at->format('d/m/Y H:i') }}</small></td>
                        <td class="text-end pe-3">
                            <form method="POST" action="{{ route('transfers.finalize', $t->id) }}" class="d-inline">
                                @csrf
                                <button type="button" class="btn btn-sm btn-outline-danger btn-finalize"
                                        data-desc="{{ $t->equipment->specifications ?? 'este equipamento' }}">
                                    <i class="bi bi-x-circle me-1"></i>Remover
                                </button>
                            </form>
                        </td>
                    </tr>
                    @empty
                    <tr>
                        <td colspan="7" class="text-center text-muted py-4">
                            <i class="bi bi-geo-alt" style="font-size:2rem;display:block;margin-bottom:.5rem"></i>
                            Nenhuma localização registrada.
                        </td>
                    </tr>
                    @endforelse
                </tbody>
            </table>
        </div>
        @if($transfers->hasPages())
        <div class="px-3 py-2 border-top">{{ $transfers->links() }}</div>
        @endif
    </div>
</div>
@endsection

@push('scripts')
<script>
document.querySelectorAll('.btn-finalize').forEach(btn => {
    btn.addEventListener('click', function() {
        const form = this.closest('form');
        const desc = this.dataset.desc;
        Swal.fire({
            title: 'Remover Localização',
            text: `Remover localização de "${desc}"?`,
            icon: 'question',
            showCancelButton: true,
            confirmButtonColor: '#ef4444',
            cancelButtonColor: '#6b7280',
            confirmButtonText: 'Sim, remover',
            cancelButtonText: 'Cancelar'
        }).then(r => { if (r.isConfirmed) form.submit(); });
    });
});
</script>
@endpush

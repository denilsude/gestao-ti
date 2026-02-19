@extends('layouts.app')
@section('title', 'Registrar Localização — Iventa')
@section('page-title', 'Registrar Localização')

@section('content')
<div class="row justify-content-center">
<div class="col-lg-7">
<div class="card border-0 shadow-sm" style="border-radius:12px">
    <div class="card-header bg-white border-bottom py-3 px-4" style="border-radius:12px 12px 0 0">
        <div class="d-flex align-items-center gap-2">
            <i class="bi bi-geo-alt text-primary fs-5"></i>
            <span class="fw-600">Registrar Localização de Equipamento</span>
        </div>
    </div>
    <div class="card-body p-4">
        <form method="POST" action="{{ route('transfers.store') }}">
            @csrf

            {{-- Equipamento --}}
            <div class="mb-3">
                <label class="form-label">Equipamento <span class="text-danger">*</span></label>
                <select name="equipment_id" id="equipment_id" class="form-select @error('equipment_id') is-invalid @enderror" required>
                    <option value="">Selecione o equipamento...</option>
                    @foreach($equipments as $eq)
                        <option value="{{ $eq->id }}" {{ old('equipment_id') == $eq->id ? 'selected' : '' }}>
                            [{{ $eq->tombo }}] {{ $eq->specifications }}
                            @if($eq->activeTransfer)
                                — {{ $eq->activeTransfer->sector->name ?? '—' }} (atual)
                            @else
                                — Sem localização
                            @endif
                        </option>
                    @endforeach
                </select>
                @error('equipment_id')<div class="invalid-feedback">{{ $message }}</div>@enderror
                <small class="text-muted">Se o equipamento já possui uma localização, ela será atualizada automaticamente.</small>
            </div>

            {{-- Departamento --}}
            <div class="mb-3">
                <label class="form-label">Departamento Destino <span class="text-danger">*</span></label>
                <select name="sector_id" id="sector_id" class="form-select @error('sector_id') is-invalid @enderror" required>
                    <option value="">Selecione o departamento...</option>
                    @foreach($sectors as $s)
                        <option value="{{ $s->id }}" {{ old('sector_id') == $s->id ? 'selected' : '' }}>{{ $s->name }}</option>
                    @endforeach
                </select>
                @error('sector_id')<div class="invalid-feedback">{{ $message }}</div>@enderror
            </div>

            {{-- Usuário Responsável (filtrado pelo departamento via JS) --}}
            <div class="mb-3">
                <label class="form-label">Usuário Responsável</label>
                <select name="responsible_user_id" id="responsible_user_id" class="form-select @error('responsible_user_id') is-invalid @enderror">
                    <option value="">Nenhum (uso compartilhado)</option>
                    @foreach($users as $u)
                        <option value="{{ $u->id }}"
                                data-dept="{{ $u->department_id }}"
                                {{ old('responsible_user_id') == $u->id ? 'selected' : '' }}>
                            {{ $u->name }}
                        </option>
                    @endforeach
                </select>
                @error('responsible_user_id')<div class="invalid-feedback">{{ $message }}</div>@enderror
                <small class="text-muted">Selecione o departamento primeiro para filtrar os usuários.</small>
            </div>

            {{-- Observações --}}
            <div class="mb-4">
                <label class="form-label">Observações</label>
                <textarea name="notes" class="form-control" rows="3" placeholder="Motivo ou observações...">{{ old('notes') }}</textarea>
            </div>

            <div class="d-flex gap-2">
                <button type="submit" class="btn btn-primary px-4">
                    <i class="bi bi-check-lg me-1"></i>Registrar Localização
                </button>
                <a href="{{ route('transfers.index') }}" class="btn btn-outline-secondary">Cancelar</a>
            </div>
        </form>
    </div>
</div>
</div>
</div>
@endsection

@push('scripts')
<script>
(function() {
    const sectorSelect = document.getElementById('sector_id');
    const userSelect   = document.getElementById('responsible_user_id');
    const allOptions   = Array.from(userSelect.querySelectorAll('option[data-dept]'));

    function filterUsers() {
        const deptId = parseInt(sectorSelect.value) || null;
        allOptions.forEach(opt => {
            const optDept = parseInt(opt.dataset.dept) || null;
            // Mostrar se nenhum departamento selecionado, ou se departamento bate
            opt.hidden = deptId !== null && optDept !== deptId;
        });
        // Se a opção selecionada ficou oculta, reset para "Nenhum"
        const selected = userSelect.querySelector('option:checked');
        if (selected && selected.hidden) {
            userSelect.value = '';
        }
    }

    sectorSelect.addEventListener('change', filterUsers);
    // Filtrar ao carregar caso haja valor pre-selecionado (old input)
    if (sectorSelect.value) filterUsers();
})();
</script>
@endpush

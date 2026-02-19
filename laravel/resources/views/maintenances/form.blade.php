@extends('layouts.app')
@section('title', ($maintenance ? 'Editar' : 'Agendar') . ' Manutenção — Iventa')
@section('page-title', $maintenance ? 'Editar Manutenção' : 'Agendar Manutenção')

@section('content')
<div class="row justify-content-center">
<div class="col-lg-9">
<div class="card border-0 shadow-sm" style="border-radius:12px">
    <div class="card-header bg-white border-bottom py-3 px-4" style="border-radius:12px 12px 0 0">
        <div class="d-flex align-items-center gap-2">
            <i class="bi bi-tools text-primary fs-5"></i>
            <span class="fw-600">{{ $maintenance ? 'Editar manutenção' : 'Agendar nova manutenção' }}</span>
        </div>
    </div>
    <div class="card-body p-4">
        @php $techType = old('technician_type', $maintenance->technician_type ?? 'externo'); @endphp

        <form method="POST" action="{{ $maintenance ? route('maintenances.update', $maintenance) : route('maintenances.store') }}">
            @csrf
            @if($maintenance) @method('PUT') @endif

            <div class="row g-3">
                {{-- Equipamento --}}
                <div class="col-md-6">
                    <label class="form-label">Equipamento <span class="text-danger">*</span></label>
                    <select name="equipment_id" class="form-select @error('equipment_id') is-invalid @enderror" required>
                        <option value="">Selecione...</option>
                        @foreach($equipments as $eq)
                            <option value="{{ $eq->id }}" {{ old('equipment_id', $maintenance->equipment_id ?? '') == $eq->id ? 'selected' : '' }}>
                                [{{ $eq->tombo }}] {{ $eq->specifications }}
                            </option>
                        @endforeach
                    </select>
                    @error('equipment_id')<div class="invalid-feedback">{{ $message }}</div>@enderror
                </div>

                {{-- Tipo de Manutenção --}}
                <div class="col-md-6">
                    <label class="form-label">Tipo de Manutenção <span class="text-danger">*</span></label>
                    <select name="maintenance_type_id" class="form-select @error('maintenance_type_id') is-invalid @enderror" required>
                        <option value="">Selecione...</option>
                        @foreach($maintenanceTypes as $mt)
                            <option value="{{ $mt->id }}" {{ old('maintenance_type_id', $maintenance->maintenance_type_id ?? '') == $mt->id ? 'selected' : '' }}>
                                {{ $mt->name }}
                            </option>
                        @endforeach
                    </select>
                    @error('maintenance_type_id')<div class="invalid-feedback">{{ $message }}</div>@enderror
                </div>

                {{-- Data e Custo --}}
                <div class="col-md-4">
                    <label class="form-label">Data Agendada <span class="text-danger">*</span></label>
                    <input type="date" name="scheduled_date" class="form-control @error('scheduled_date') is-invalid @enderror"
                           value="{{ old('scheduled_date', isset($maintenance->scheduled_date) ? \Carbon\Carbon::parse($maintenance->scheduled_date)->format('Y-m-d') : '') }}" required>
                    @error('scheduled_date')<div class="invalid-feedback">{{ $message }}</div>@enderror
                </div>
                <div class="col-md-4">
                    <label class="form-label">Custo (R$)</label>
                    <input type="number" step="0.01" name="cost" class="form-control"
                           value="{{ old('cost', $maintenance->cost ?? '') }}" placeholder="0,00">
                </div>

                {{-- Tipo de Técnico --}}
                <div class="col-md-4">
                    <label class="form-label">Tipo de Técnico <span class="text-danger">*</span></label>
                    <div class="d-flex gap-3 pt-1">
                        <div class="form-check">
                            <input class="form-check-input" type="radio" name="technician_type" id="type_externo"
                                   value="externo" {{ $techType === 'externo' ? 'checked' : '' }}>
                            <label class="form-check-label" for="type_externo">
                                <i class="bi bi-building me-1"></i>Externo
                            </label>
                        </div>
                        <div class="form-check">
                            <input class="form-check-input" type="radio" name="technician_type" id="type_interno"
                                   value="interno" {{ $techType === 'interno' ? 'checked' : '' }}>
                            <label class="form-check-label" for="type_interno">
                                <i class="bi bi-person-badge me-1"></i>Interno
                            </label>
                        </div>
                    </div>
                </div>

                {{-- Técnico Interno --}}
                <div id="section-interno" class="col-12 {{ $techType === 'interno' ? '' : 'd-none' }}">
                    <div class="p-3 bg-light rounded">
                        <label class="form-label fw-500">Técnico Interno <span class="text-danger">*</span></label>
                        <select name="technician_user_id" id="technician_user_id"
                                class="form-select @error('technician_user_id') is-invalid @enderror">
                            <option value="">Selecione o usuário...</option>
                            @foreach($internalUsers as $u)
                                <option value="{{ $u->id }}" {{ old('technician_user_id', $maintenance->technician_user_id ?? '') == $u->id ? 'selected' : '' }}>
                                    {{ $u->name }}
                                </option>
                            @endforeach
                        </select>
                        @error('technician_user_id')<div class="invalid-feedback">{{ $message }}</div>@enderror
                    </div>
                </div>

                {{-- Técnico Externo --}}
                <div id="section-externo" class="col-12 {{ $techType === 'externo' ? '' : 'd-none' }}">
                    <div class="p-3 bg-light rounded">
                        <div class="row g-3">
                            <div class="col-md-6">
                                <label class="form-label">Nome do Técnico</label>
                                <input type="text" name="technician" class="form-control"
                                       value="{{ old('technician', $maintenance->technician ?? '') }}"
                                       placeholder="Nome do técnico externo">
                            </div>
                            <div class="col-md-6">
                                <label class="form-label">Empresa / Prestadora</label>
                                <input type="text" name="company_service" class="form-control"
                                       value="{{ old('company_service', $maintenance->company_service ?? '') }}"
                                       placeholder="Nome da empresa">
                            </div>
                        </div>
                    </div>
                </div>

                {{-- Observações --}}
                <div class="col-12">
                    <label class="form-label">Observações</label>
                    <textarea name="notes" class="form-control" rows="3"
                              placeholder="Número da O.S., detalhes do serviço, etc.">{{ old('notes', $maintenance->notes ?? '') }}</textarea>
                </div>
            </div>

            <div class="d-flex gap-2 mt-4">
                <button type="submit" class="btn btn-primary px-4">
                    <i class="bi bi-check-lg me-1"></i>{{ $maintenance ? 'Salvar Alterações' : 'Agendar' }}
                </button>
                <a href="{{ route('maintenances.index') }}" class="btn btn-outline-secondary">Cancelar</a>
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
    const radios = document.querySelectorAll('[name="technician_type"]');
    const secInterno  = document.getElementById('section-interno');
    const secExterno  = document.getElementById('section-externo');
    const internalSel = document.getElementById('technician_user_id');

    function toggle() {
        const val = document.querySelector('[name="technician_type"]:checked')?.value;
        secInterno.classList.toggle('d-none', val !== 'interno');
        secExterno.classList.toggle('d-none', val !== 'externo');
        // Remover required conforme visibilidade
        if (internalSel) internalSel.required = (val === 'interno');
    }

    radios.forEach(r => r.addEventListener('change', toggle));
    toggle(); // inicializar
})();
</script>
@endpush

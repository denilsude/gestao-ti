@extends('layouts.app')
@section('title', ($equipment ? 'Editar' : 'Novo') . ' Equipamento — Gestão TI')
@section('page-title', $equipment ? 'Editar Equipamento' : 'Novo Equipamento')

@section('content')
<div class="row justify-content-center">
<div class="col-lg-9">

<div class="card border-0 shadow-sm" style="border-radius:12px">
    <div class="card-header bg-white border-bottom py-3 px-4" style="border-radius:12px 12px 0 0">
        <div class="d-flex align-items-center gap-2">
            <i class="bi bi-pc-display text-primary fs-5"></i>
            <span class="fw-600">{{ $equipment ? 'Editar: '.$equipment->specifications : 'Cadastrar novo equipamento' }}</span>
        </div>
    </div>
    <div class="card-body p-4">
        <form method="POST" action="{{ $equipment ? route('equipments.update', $equipment) : route('equipments.store') }}">
            @csrf
            @if($equipment) @method('PUT') @endif

            <div class="row g-3">
                <div class="col-md-4">
                    <label class="form-label">Tombo <span class="text-danger">*</span></label>
                    <input type="number" name="tombo" class="form-control @error('tombo') is-invalid @enderror"
                           value="{{ old('tombo', $equipment->tombo ?? '') }}" required min="1">
                    @error('tombo')<div class="invalid-feedback">{{ $message }}</div>@enderror
                </div>
                <div class="col-md-8">
                    <label class="form-label">Especificações <span class="text-danger">*</span></label>
                    <input type="text" name="specifications" class="form-control @error('specifications') is-invalid @enderror"
                           value="{{ old('specifications', $equipment->specifications ?? '') }}" required maxlength="250">
                    @error('specifications')<div class="invalid-feedback">{{ $message }}</div>@enderror
                </div>

                <div class="col-md-4">
                    <label class="form-label">Número de Série</label>
                    <input type="text" name="serial_number" class="form-control"
                           value="{{ old('serial_number', $equipment->serial_number ?? '') }}">
                </div>
                <div class="col-md-4">
                    <label class="form-label">Modelo</label>
                    <input type="text" name="model" class="form-control"
                           value="{{ old('model', $equipment->model ?? '') }}">
                </div>
                <div class="col-md-4">
                    <label class="form-label">Tipo <span class="text-danger">*</span></label>
                    <select name="types_equip_id" class="form-select @error('types_equip_id') is-invalid @enderror" required>
                        <option value="">Selecione...</option>
                        @foreach($typeEquips as $t)
                            <option value="{{ $t->id }}" {{ old('types_equip_id', $equipment->types_equip_id ?? '') == $t->id ? 'selected' : '' }}>{{ $t->name }}</option>
                        @endforeach
                    </select>
                    @error('types_equip_id')<div class="invalid-feedback">{{ $message }}</div>@enderror
                </div>

                <div class="col-md-4">
                    <label class="form-label">Setor</label>
                    <select name="sector_id" class="form-select @error('sector_id') is-invalid @enderror">
                        <option value="">Selecione...</option>
                        @foreach($sectors as $s)
                            <option value="{{ $s->id }}" {{ old('sector_id', $equipment->activeTransfer->sector_id ?? '') == $s->id ? 'selected' : '' }}>{{ $s->name }}</option>
                        @endforeach
                    </select>
                    @error('sector_id')<div class="invalid-feedback">{{ $message }}</div>@enderror
                </div>
                <div class="col-md-4">
                    <label class="form-label">Fabricante <span class="text-danger">*</span></label>
                    <select name="manufacturer_id" class="form-select @error('manufacturer_id') is-invalid @enderror" required>
                        <option value="">Selecione...</option>
                        @foreach($manufacturers as $m)
                            <option value="{{ $m->id }}" {{ old('manufacturer_id', $equipment->manufacturer_id ?? '') == $m->id ? 'selected' : '' }}>{{ $m->name }}</option>
                        @endforeach
                    </select>
                    @error('manufacturer_id')<div class="invalid-feedback">{{ $message }}</div>@enderror
                </div>
                <div class="col-md-4">
                    <label class="form-label">Situação <span class="text-danger">*</span></label>
                    <select name="situation_id" class="form-select @error('situation_id') is-invalid @enderror" required>
                        <option value="">Selecione...</option>
                        @foreach($situations as $s)
                            <option value="{{ $s->id }}" {{ old('situation_id', $equipment->situation_id ?? '') == $s->id ? 'selected' : '' }}>{{ $s->name }}</option>
                        @endforeach
                    </select>
                    @error('situation_id')<div class="invalid-feedback">{{ $message }}</div>@enderror
                </div>

                <div class="col-md-4">
                    <label class="form-label">Valor de Compra (R$)</label>
                    <input type="number" step="0.01" name="purchase_value" class="form-control"
                           value="{{ old('purchase_value', $equipment->purchase_value ?? '') }}">
                </div>
                <div class="col-md-4">
                    <label class="form-label">Data de Compra</label>
                    <input type="date" name="purchase_date" class="form-control"
                           value="{{ old('purchase_date', isset($equipment->purchase_date) ? \Carbon\Carbon::parse($equipment->purchase_date)->format('Y-m-d') : '') }}">
                </div>

                <div class="col-12">
                    <label class="form-label">Observações</label>
                    <textarea name="obs" class="form-control" rows="3" maxlength="250">{{ old('obs', $equipment->obs ?? '') }}</textarea>
                </div>
            </div>

            <div class="d-flex gap-2 mt-4">
                <button type="submit" class="btn btn-primary px-4">
                    <i class="bi bi-check-lg me-1"></i>{{ $equipment ? 'Salvar Alterações' : 'Cadastrar' }}
                </button>
                <a href="{{ route('equipments.index') }}" class="btn btn-outline-secondary">Cancelar</a>
            </div>
        </form>
    </div>
</div>

</div>
</div>
@endsection

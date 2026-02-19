@extends('layouts.app')
@section('title', ($department ? 'Editar' : 'Novo') . ' Departamento — Iventa')
@section('page-title', $department ? 'Editar Departamento' : 'Novo Departamento')

@section('content')
<div class="row justify-content-center">
<div class="col-lg-7">
<div class="card border-0 shadow-sm" style="border-radius:12px">
    <div class="card-header bg-white border-bottom py-3 px-4" style="border-radius:12px 12px 0 0">
        <div class="d-flex align-items-center gap-2">
            <i class="bi bi-building text-primary fs-5"></i>
            <span class="fw-600">{{ $department ? 'Editar: '.$department->name : 'Novo departamento' }}</span>
        </div>
    </div>
    <div class="card-body p-4">
        <form method="POST" action="{{ $department ? route('departments.update', $department) : route('departments.store') }}">
            @csrf
            @if($department) @method('PUT') @endif

            <div class="row g-3">
                <div class="col-12">
                    <label class="form-label">Nome <span class="text-danger">*</span></label>
                    <input type="text" name="name" class="form-control @error('name') is-invalid @enderror"
                           value="{{ old('name', $department->name ?? '') }}" required maxlength="100">
                    @error('name')<div class="invalid-feedback">{{ $message }}</div>@enderror
                </div>
                <div class="col-12">
                    <label class="form-label">Descrição</label>
                    <input type="text" name="description" class="form-control"
                           value="{{ old('description', $department->description ?? '') }}" maxlength="255">
                </div>
                <div class="col-md-8">
                    <label class="form-label">Localização / Andar</label>
                    <input type="text" name="location" class="form-control"
                           value="{{ old('location', $department->location ?? '') }}" maxlength="150"
                           placeholder="Ex: 2º andar, Bloco B">
                </div>
                <div class="col-md-4 d-flex align-items-end">
                    <div class="form-check mb-2">
                        <input class="form-check-input" type="checkbox" name="active" id="active" value="1"
                               {{ old('active', $department->active ?? true) ? 'checked' : '' }}>
                        <label class="form-check-label" for="active">Ativo</label>
                    </div>
                </div>
            </div>

            <div class="d-flex gap-2 mt-4">
                <button type="submit" class="btn btn-primary px-4">
                    <i class="bi bi-check-lg me-1"></i>{{ $department ? 'Salvar' : 'Cadastrar' }}
                </button>
                <a href="{{ route('departments.index') }}" class="btn btn-outline-secondary">Cancelar</a>
            </div>
        </form>
    </div>
</div>
</div>
</div>
@endsection

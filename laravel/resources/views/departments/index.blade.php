@extends('layouts.app')
@section('title', 'Departamentos — Iventa')
@section('page-title', 'Departamentos')

@section('content')
<div class="d-flex justify-content-between align-items-center mb-3">
    <p class="text-muted mb-0" style="font-size:.875rem">Gerencie os departamentos da organização</p>
    <a href="{{ route('departments.create') }}" class="btn btn-primary">
        <i class="bi bi-plus-lg me-1"></i>Novo Departamento
    </a>
</div>

<div class="card border-0 shadow-sm" style="border-radius:12px">
    <div class="card-body p-0">
        <table class="table table-hover mb-0">
            <thead class="bg-light">
                <tr>
                    <th class="ps-3">Nome</th>
                    <th>Descrição</th>
                    <th>Localização</th>
                    <th>Status</th>
                    <th class="text-end pe-3">Ações</th>
                </tr>
            </thead>
            <tbody>
                @forelse($departments as $dep)
                <tr>
                    <td class="ps-3 fw-500">{{ $dep->name }}</td>
                    <td><small class="text-muted">{{ $dep->description ?? '—' }}</small></td>
                    <td><small class="text-muted">{{ $dep->location ?? '—' }}</small></td>
                    <td>
                        @if($dep->active)
                            <span class="badge bg-success">Ativo</span>
                        @else
                            <span class="badge bg-secondary">Inativo</span>
                        @endif
                    </td>
                    <td class="text-end pe-3">
                        <a href="{{ route('departments.edit', $dep) }}" class="btn btn-sm btn-outline-primary me-1">
                            <i class="bi bi-pencil"></i>
                        </a>
                        <form method="POST" action="{{ route('departments.destroy', $dep) }}" class="d-inline">
                            @csrf @method('DELETE')
                            <button type="button" class="btn btn-sm btn-outline-danger btn-delete">
                                <i class="bi bi-trash"></i>
                            </button>
                        </form>
                    </td>
                </tr>
                @empty
                <tr>
                    <td colspan="5" class="text-center text-muted py-4">
                        <i class="bi bi-building" style="font-size:2rem;display:block;margin-bottom:.5rem"></i>
                        Nenhum departamento cadastrado.
                    </td>
                </tr>
                @endforelse
            </tbody>
        </table>
    </div>
</div>
@endsection

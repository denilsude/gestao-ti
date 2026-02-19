@extends('layouts.app')
@section('title', 'Equipamentos — Gestão TI')
@section('page-title', 'Equipamentos')

@section('content')
<div class="d-flex justify-content-between align-items-center mb-3">
    <div>
        <p class="text-muted mb-0" style="font-size:.875rem">Gerencie o patrimônio de TI</p>
    </div>
    <a href="{{ route('equipments.create') }}" class="btn btn-primary">
        <i class="bi bi-plus-lg me-1"></i>Novo Equipamento
    </a>
</div>

{{-- Filters --}}
<div class="card border-0 shadow-sm mb-3" style="border-radius:12px">
    <div class="card-body py-2">
        <form method="GET" class="row g-2 align-items-end">
            <div class="col-md-5">
                <input type="text" name="search" class="form-control form-control-sm" placeholder="Buscar por tombo ou especificação..." value="{{ request('search') }}">
            </div>
            <div class="col-md-3">
                <select name="situation_id" class="form-select form-select-sm">
                    <option value="">Todas as situações</option>
                    @foreach($situations as $s)
                        <option value="{{ $s->id }}" {{ request('situation_id') == $s->id ? 'selected' : '' }}>{{ $s->name }}</option>
                    @endforeach
                </select>
            </div>
            <div class="col-md-3">
                <select name="sector_id" class="form-select form-select-sm">
                    <option value="">Todos os setores</option>
                    @foreach($sectors as $s)
                        <option value="{{ $s->id }}" {{ request('sector_id') == $s->id ? 'selected' : '' }}>{{ $s->name }}</option>
                    @endforeach
                </select>
            </div>
            <div class="col-md-1 d-flex gap-1">
                <button class="btn btn-primary btn-sm w-100"><i class="bi bi-search"></i></button>
                <a href="{{ route('equipments.index') }}" class="btn btn-outline-secondary btn-sm"><i class="bi bi-x"></i></a>
            </div>
        </form>
    </div>
</div>

{{-- Table --}}
<div class="card border-0 shadow-sm" style="border-radius:12px">
    <div class="card-body p-0">
        <div class="table-responsive">
            <table class="table table-hover mb-0">
                <thead class="bg-light">
                    <tr>
                        <th class="ps-3">Tombo</th>
                        <th>Especificação</th>
                        <th>Tipo</th>
                        <th>Setor</th>
                        <th>Fabricante</th>
                        <th>Situação</th>
                        <th class="text-end pe-3">Ações</th>
                    </tr>
                </thead>
                <tbody>
                    @forelse($equipments as $eq)
                    <tr>
                        <td class="ps-3 fw-500">{{ $eq->tombo }}</td>
                        <td>
                            <div>{{ $eq->specifications }}</div>
                            @if($eq->model)<small class="text-muted">{{ $eq->model }}</small>@endif
                        </td>
                        <td><small>{{ $eq->typeEquip->name ?? '—' }}</small></td>
                        <td><small>{{ $eq->activeTransfer->sector->name ?? '—' }}</small></td>
                        <td><small>{{ $eq->manufacturer->name ?? '—' }}</small></td>
                        <td>
                            @php $color = $eq->situation->color ?? '#6b7280'; @endphp
                            <span class="badge" style="background:{{ $color }}20;color:{{ $color }};border:1px solid {{ $color }}40">
                                {{ $eq->situation->name ?? '—' }}
                            </span>
                        </td>
                        <td class="text-end pe-3">
                            <a href="{{ route('equipments.edit', $eq) }}" class="btn btn-sm btn-outline-primary me-1">
                                <i class="bi bi-pencil"></i>
                            </a>
                            <form method="POST" action="{{ route('equipments.destroy', $eq) }}" class="d-inline">
                                @csrf @method('DELETE')
                                <button type="button" class="btn btn-sm btn-outline-danger btn-delete">
                                    <i class="bi bi-trash"></i>
                                </button>
                            </form>
                        </td>
                    </tr>
                    @empty
                    <tr>
                        <td colspan="7" class="text-center text-muted py-4">
                            <i class="bi bi-inbox" style="font-size:2rem;display:block;margin-bottom:.5rem"></i>
                            Nenhum equipamento encontrado.
                        </td>
                    </tr>
                    @endforelse
                </tbody>
            </table>
        </div>
        @if($equipments->hasPages())
        <div class="px-3 py-2 border-top">
            {{ $equipments->links() }}
        </div>
        @endif
    </div>
</div>
@endsection

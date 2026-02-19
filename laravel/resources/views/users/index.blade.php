@extends('layouts.app')
@section('title', 'Usuários — Iventa')
@section('page-title', 'Usuários')

@section('content')
<div class="d-flex justify-content-between align-items-center mb-3">
    <p class="text-muted mb-0" style="font-size:.875rem">Gerencie os usuários e seus patrimônios</p>
    <a href="{{ route('users.create') }}" class="btn btn-primary">
        <i class="bi bi-plus-lg me-1"></i>Novo Usuário
    </a>
</div>

<div class="card border-0 shadow-sm" style="border-radius:12px">
    <div class="card-body p-0">
        <div class="table-responsive">
            <table class="table table-hover mb-0">
                <thead class="bg-light">
                    <tr>
                        <th class="ps-3">Nome</th>
                        <th>CPF</th>
                        <th>E-mail</th>
                        <th>Departamento</th>
                        <th>Perfil</th>
                        <th>Pode Cadastrar</th>
                        <th>Patrimônios</th>
                        <th>Status</th>
                        <th class="text-end pe-3">Ações</th>
                    </tr>
                </thead>
                <tbody>
                    @forelse($users as $u)
                    <tr>
                        <td class="ps-3 fw-500">{{ $u->name }}</td>
                        <td><small class="text-muted">{{ $u->cpf ?? '—' }}</small></td>
                        <td><small>{{ $u->email }}</small></td>
                        <td><small>{{ $u->department->name ?? '—' }}</small></td>
                        <td>
                            @if($u->isAdmin())
                                <span class="badge bg-primary">Administrador</span>
                            @else
                                <span class="badge bg-secondary">Operacional</span>
                            @endif
                        </td>
                        <td class="text-center">
                            @if($u->can_register)
                                <i class="bi bi-check-circle-fill text-success"></i>
                            @else
                                <i class="bi bi-x-circle-fill text-danger"></i>
                            @endif
                        </td>
                        <td>
                            <span class="badge bg-light text-dark border">
                                {{ $u->activeTransfers->count() }}
                            </span>
                        </td>
                        <td>
                            @if($u->status)
                                <span class="badge bg-success">Ativo</span>
                            @else
                                <span class="badge bg-danger">Inativo</span>
                            @endif
                        </td>
                        <td class="text-end pe-3">
                            <a href="{{ route('users.edit', $u) }}" class="btn btn-sm btn-outline-primary me-1">
                                <i class="bi bi-pencil"></i>
                            </a>
                            @if($u->id !== auth()->id())
                            <form method="POST" action="{{ route('users.destroy', $u) }}" class="d-inline">
                                @csrf @method('DELETE')
                                <button type="button" class="btn btn-sm btn-outline-danger btn-delete">
                                    <i class="bi bi-trash"></i>
                                </button>
                            </form>
                            @endif
                        </td>
                    </tr>
                    @empty
                    <tr>
                        <td colspan="9" class="text-center text-muted py-4">
                            <i class="bi bi-people" style="font-size:2rem;display:block;margin-bottom:.5rem"></i>
                            Nenhum usuário encontrado.
                        </td>
                    </tr>
                    @endforelse
                </tbody>
            </table>
        </div>
    </div>
</div>
@endsection

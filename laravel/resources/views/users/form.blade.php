@extends('layouts.app')
@section('title', ($user ? 'Editar' : 'Novo') . ' Usuário — Iventa')
@section('page-title', $user ? 'Editar Usuário' : 'Novo Usuário')

@section('content')
<div class="row justify-content-center">
<div class="col-lg-8">

<div class="card border-0 shadow-sm" style="border-radius:12px">
    <div class="card-header bg-white border-bottom py-3 px-4" style="border-radius:12px 12px 0 0">
        <div class="d-flex align-items-center gap-2">
            <i class="bi bi-person-circle text-primary fs-5"></i>
            <span class="fw-600">{{ $user ? 'Editar: '.$user->name : 'Cadastrar novo usuário' }}</span>
        </div>
    </div>
    <div class="card-body p-4">
        <form method="POST" action="{{ $user ? route('users.update', $user) : route('users.store') }}">
            @csrf
            @if($user) @method('PUT') @endif

            <div class="row g-3">
                <div class="col-md-8">
                    <label class="form-label">Nome completo <span class="text-danger">*</span></label>
                    <input type="text" name="name" class="form-control @error('name') is-invalid @enderror"
                           value="{{ old('name', $user->name ?? '') }}" required>
                    @error('name')<div class="invalid-feedback">{{ $message }}</div>@enderror
                </div>
                <div class="col-md-4">
                    <label class="form-label">CPF</label>
                    <input type="text" name="cpf" class="form-control @error('cpf') is-invalid @enderror"
                           value="{{ old('cpf', $user->cpf ?? '') }}" placeholder="000.000.000-00" maxlength="14">
                    @error('cpf')<div class="invalid-feedback">{{ $message }}</div>@enderror
                </div>

                <div class="col-md-4">
                    <label class="form-label">Usuário (login) <span class="text-danger">*</span></label>
                    <input type="text" name="username" class="form-control @error('username') is-invalid @enderror"
                           value="{{ old('username', $user->username ?? '') }}" required>
                    @error('username')<div class="invalid-feedback">{{ $message }}</div>@enderror
                </div>
                <div class="col-md-8">
                    <label class="form-label">E-mail <span class="text-danger">*</span></label>
                    <input type="email" name="email" class="form-control @error('email') is-invalid @enderror"
                           value="{{ old('email', $user->email ?? '') }}" required>
                    @error('email')<div class="invalid-feedback">{{ $message }}</div>@enderror
                </div>

                <div class="col-md-6">
                    <label class="form-label">Senha {{ $user ? '(deixe em branco para manter)' : '' }} <span class="text-danger">{{ $user ? '' : '*' }}</span></label>
                    <input type="password" name="password" class="form-control @error('password') is-invalid @enderror"
                           {{ $user ? '' : 'required' }} minlength="6">
                    @error('password')<div class="invalid-feedback">{{ $message }}</div>@enderror
                </div>
                <div class="col-md-6">
                    <label class="form-label">Confirmar Senha</label>
                    <input type="password" name="password_confirmation" class="form-control" minlength="6">
                </div>

                <div class="col-md-6">
                    <label class="form-label">Departamento</label>
                    <select name="department_id" class="form-select">
                        <option value="">Sem departamento</option>
                        @foreach($departments as $dep)
                            <option value="{{ $dep->id }}" {{ old('department_id', $user->department_id ?? '') == $dep->id ? 'selected' : '' }}>
                                {{ $dep->name }}
                            </option>
                        @endforeach
                    </select>
                </div>
                <div class="col-md-6">
                    <label class="form-label">Perfil <span class="text-danger">*</span></label>
                    <select name="user_level" class="form-select @error('user_level') is-invalid @enderror" required>
                        <option value="2" {{ old('user_level', $user->user_level ?? 2) == 2 ? 'selected' : '' }}>Operacional</option>
                        <option value="1" {{ old('user_level', $user->user_level ?? 2) == 1 ? 'selected' : '' }}>Administrador</option>
                    </select>
                    @error('user_level')<div class="invalid-feedback">{{ $message }}</div>@enderror
                </div>

                <div class="col-md-6">
                    <div class="form-check mt-3">
                        <input class="form-check-input" type="checkbox" name="can_register" id="can_register" value="1"
                               {{ old('can_register', $user->can_register ?? true) ? 'checked' : '' }}>
                        <label class="form-check-label" for="can_register">
                            <strong>Pode cadastrar equipamentos</strong>
                            <div class="text-muted" style="font-size:.8rem">Permite registrar novos patrimônios no sistema</div>
                        </label>
                    </div>
                </div>
                <div class="col-md-6">
                    <div class="form-check mt-3">
                        <input class="form-check-input" type="checkbox" name="status" id="status" value="1"
                               {{ old('status', $user->status ?? true) ? 'checked' : '' }}>
                        <label class="form-check-label" for="status">
                            <strong>Usuário ativo</strong>
                            <div class="text-muted" style="font-size:.8rem">Usuários inativos não conseguem fazer login</div>
                        </label>
                    </div>
                </div>

                {{-- Patrimônios atribuídos (apenas na edição) --}}
                @if($user && $user->equipmentsResponsible->count() > 0)
                <div class="col-12">
                    <label class="form-label text-secondary" style="font-size:.85rem;text-transform:uppercase;letter-spacing:.04em">
                        Patrimônios atribuídos ({{ $user->equipmentsResponsible->count() }})
                    </label>
                    <div class="table-responsive">
                        <table class="table table-sm border" style="border-radius:8px;overflow:hidden">
                            <thead class="bg-light">
                                <tr>
                                    <th>Patrimônio</th>
                                    <th>Especificações</th>
                                    <th>Situação</th>
                                </tr>
                            </thead>
                            <tbody>
                                @foreach($user->equipmentsResponsible as $eq)
                                <tr>
                                    <td><span class="badge bg-light text-dark border">{{ $eq->tombo }}</span></td>
                                    <td>{{ $eq->specifications }}</td>
                                    <td>{{ $eq->situation->name ?? '—' }}</td>
                                </tr>
                                @endforeach
                            </tbody>
                        </table>
                    </div>
                </div>
                @endif
            </div>

            <div class="d-flex gap-2 mt-4">
                <button type="submit" class="btn btn-primary px-4">
                    <i class="bi bi-check-lg me-1"></i>{{ $user ? 'Salvar Alterações' : 'Cadastrar' }}
                </button>
                <a href="{{ route('users.index') }}" class="btn btn-outline-secondary">Cancelar</a>
            </div>
        </form>
    </div>
</div>

</div>
</div>
@endsection

<?php

namespace App\Http\Controllers\Web;

use App\Http\Controllers\Controller;
use App\Models\Sector;
use App\Models\User;
use Illuminate\Http\Request;
use Illuminate\Support\Facades\Hash;

class UserManagementController extends Controller
{
    public function index()
    {
        $users = User::with(['department', 'activeTransfers'])->orderBy('name')->get();
        return view('users.index', compact('users'));
    }

    public function create()
    {
        $departments = Sector::active()->orderBy('name')->get();
        return view('users.form', ['user' => null, 'departments' => $departments]);
    }

    public function store(Request $request)
    {
        $data = $request->validate([
            'name'        => 'required|string|max:150',
            'username'    => 'required|string|max:50|unique:users,username',
            'cpf'         => 'nullable|string|max:14|unique:users,cpf',
            'email'       => 'required|email|unique:users,email',
            'password'    => 'required|string|min:6|confirmed',
            'user_level'  => 'required|in:1,2',
            'department_id' => 'nullable|exists:sectors,id',
            'can_register'  => 'boolean',
            'status'        => 'boolean',
        ]);

        $data['password']     = Hash::make($data['password']);
        $data['can_register'] = $request->boolean('can_register', true);
        $data['status']       = $request->boolean('status', true);
        $data['image']        = 'no_image.jpg';

        User::create($data);

        return redirect()->route('users.index')->with('success', 'Usuário cadastrado com sucesso!');
    }

    public function edit(User $user)
    {
        $departments = Sector::active()->orderBy('name')->get();
        return view('users.form', compact('user', 'departments'));
    }

    public function update(Request $request, User $user)
    {
        $data = $request->validate([
            'name'          => 'required|string|max:150',
            'username'      => 'required|string|max:50|unique:users,username,'.$user->id,
            'cpf'           => 'nullable|string|max:14|unique:users,cpf,'.$user->id,
            'email'         => 'required|email|unique:users,email,'.$user->id,
            'password'      => 'nullable|string|min:6|confirmed',
            'user_level'    => 'required|in:1,2',
            'department_id' => 'nullable|exists:sectors,id',
            'can_register'  => 'boolean',
            'status'        => 'boolean',
        ]);

        if (empty($data['password'])) {
            unset($data['password']);
        } else {
            $data['password'] = Hash::make($data['password']);
        }

        $data['can_register'] = $request->boolean('can_register', true);
        $data['status']       = $request->boolean('status', true);

        $user->update($data);

        return redirect()->route('users.index')->with('success', 'Usuário atualizado com sucesso!');
    }

    public function destroy(User $user)
    {
        if ($user->id === auth()->id()) {
            return back()->with('error', 'Não é possível excluir o próprio usuário.');
        }
        $user->delete();
        return redirect()->route('users.index')->with('success', 'Usuário excluído.');
    }
}

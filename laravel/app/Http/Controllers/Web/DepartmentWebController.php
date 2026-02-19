<?php

namespace App\Http\Controllers\Web;

use App\Http\Controllers\Controller;
use App\Models\Sector;
use Illuminate\Http\Request;

class DepartmentWebController extends Controller
{
    public function index()
    {
        $departments = Sector::orderBy('name')->get();
        return view('departments.index', compact('departments'));
    }

    public function create()
    {
        return view('departments.form', ['department' => null]);
    }

    public function store(Request $request)
    {
        $data = $request->validate([
            'name'        => 'required|string|max:100|unique:sectors,name',
            'description' => 'nullable|string|max:255',
            'location'    => 'nullable|string|max:150',
            'active'      => 'boolean',
        ]);
        $data['active'] = $request->boolean('active', true);

        Sector::create($data);

        return redirect()->route('departments.index')->with('success', 'Departamento cadastrado com sucesso!');
    }

    public function edit(Sector $department)
    {
        return view('departments.form', compact('department'));
    }

    public function update(Request $request, Sector $department)
    {
        $data = $request->validate([
            'name'        => 'required|string|max:100|unique:sectors,name,'.$department->id,
            'description' => 'nullable|string|max:255',
            'location'    => 'nullable|string|max:150',
            'active'      => 'boolean',
        ]);
        $data['active'] = $request->boolean('active', true);

        $department->update($data);

        return redirect()->route('departments.index')->with('success', 'Departamento atualizado com sucesso!');
    }

    public function destroy(Sector $department)
    {
        if ($department->transfers()->exists()) {
            return back()->with('error', 'Não é possível excluir um departamento com equipamentos localizados nele.');
        }
        $department->delete();
        return redirect()->route('departments.index')->with('success', 'Departamento excluído.');
    }
}

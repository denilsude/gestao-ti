<?php

namespace App\Http\Controllers\Web;

use App\Http\Controllers\Controller;
use App\Models\Equipment;
use App\Models\Sector;
use App\Models\Manufacturer;
use App\Models\Situation;
use App\Models\Transfer;
use App\Models\TypeEquip;
use App\Services\EquipmentService;
use Illuminate\Http\Request;
use Illuminate\Support\Facades\Auth;

class EquipmentWebController extends Controller
{
    public function __construct(private EquipmentService $service) {}

    public function index(Request $request)
    {
        $equipments = Equipment::with(['activeTransfer.sector', 'manufacturer', 'situation', 'typeEquip'])
            ->when($request->search, fn($q) => $q->where('tombo', 'like', "%{$request->search}%")
                ->orWhere('specifications', 'like', "%{$request->search}%"))
            ->when($request->situation_id, fn($q) => $q->where('situation_id', $request->situation_id))
            ->when($request->sector_id, fn($q) => $q->whereHas('activeTransfer', fn($q2) => $q2->where('sector_id', $request->sector_id)))
            ->orderByDesc('created_at')
            ->paginate(15)
            ->withQueryString();

        $situations = Situation::active()->orderBy('name')->get();
        $sectors    = Sector::active()->orderBy('name')->get();

        return view('equipments.index', compact('equipments', 'situations', 'sectors'));
    }

    public function create()
    {
        return view('equipments.form', [
            'equipment'    => null,
            'sectors'      => Sector::active()->orderBy('name')->get(),
            'manufacturers'=> Manufacturer::active()->orderBy('name')->get(),
            'situations'   => Situation::active()->orderBy('name')->get(),
            'typeEquips'   => TypeEquip::active()->orderBy('name')->get(),
        ]);
    }

    public function store(Request $request)
    {
        $data = $request->validate([
            'tombo'          => 'required|numeric|min:1|unique:equipments,tombo',
            'specifications' => 'required|string|max:250',
            'serial_number'  => 'nullable|string|max:100',
            'model'          => 'nullable|string|max:100',
            'sector_id'      => 'nullable|exists:sectors,id',
            'manufacturer_id'=> 'required|exists:manufacturers,id',
            'situation_id'   => 'required|exists:situations,id',
            'types_equip_id' => 'required|exists:types_equips,id',
            'purchase_value' => 'nullable|numeric|min:0',
            'purchase_date'  => 'nullable|date',
            'warranty'       => 'nullable|date',
            'obs'            => 'nullable|string|max:250',
        ]);

        $sectorId = $data['sector_id'] ?? null;
        unset($data['sector_id']);
        $data['created_by'] = Auth::id();

        $equipment = Equipment::create($data);

        if ($sectorId) {
            Transfer::create([
                'equipment_id' => $equipment->id,
                'user_id'      => Auth::id(),
                'sector_id'    => $sectorId,
                'status'       => 'active',
            ]);
        }

        return redirect()->route('equipments.index')->with('success', 'Equipamento cadastrado com sucesso!');
    }

    public function edit(Equipment $equipment)
    {
        $equipment->load('activeTransfer.sector');

        return view('equipments.form', [
            'equipment'    => $equipment,
            'sectors'      => Sector::active()->orderBy('name')->get(),
            'manufacturers'=> Manufacturer::active()->orderBy('name')->get(),
            'situations'   => Situation::active()->orderBy('name')->get(),
            'typeEquips'   => TypeEquip::active()->orderBy('name')->get(),
        ]);
    }

    public function update(Request $request, Equipment $equipment)
    {
        $data = $request->validate([
            'tombo'          => 'required|numeric|min:1|unique:equipments,tombo,'.$equipment->id,
            'specifications' => 'required|string|max:250',
            'serial_number'  => 'nullable|string|max:100',
            'model'          => 'nullable|string|max:100',
            'sector_id'      => 'nullable|exists:sectors,id',
            'manufacturer_id'=> 'required|exists:manufacturers,id',
            'situation_id'   => 'required|exists:situations,id',
            'types_equip_id' => 'required|exists:types_equips,id',
            'purchase_value' => 'nullable|numeric|min:0',
            'purchase_date'  => 'nullable|date',
            'warranty'       => 'nullable|date',
            'obs'            => 'nullable|string|max:250',
        ]);

        $sectorId = $data['sector_id'] ?? null;
        unset($data['sector_id']);
        $data['updated_by'] = Auth::id();

        $equipment->update($data);

        if ($sectorId) {
            $active = $equipment->activeTransfer;
            if ($active) {
                $active->update(['sector_id' => $sectorId]);
            } else {
                Transfer::create([
                    'equipment_id' => $equipment->id,
                    'user_id'      => Auth::id(),
                    'sector_id'    => $sectorId,
                    'status'       => 'active',
                ]);
            }
        }

        return redirect()->route('equipments.index')->with('success', 'Equipamento atualizado com sucesso!');
    }

    public function destroy(Equipment $equipment)
    {
        if ($equipment->activeTransfer) {
            return back()->with('error', 'Não é possível excluir um equipamento com transferência ativa.');
        }
        $equipment->delete();
        return redirect()->route('equipments.index')->with('success', 'Equipamento excluído com sucesso!');
    }
}

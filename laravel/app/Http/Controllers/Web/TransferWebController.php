<?php

namespace App\Http\Controllers\Web;

use App\Http\Controllers\Controller;
use App\Models\Equipment;
use App\Models\Sector;
use App\Models\Transfer;
use App\Models\User;
use Illuminate\Http\Request;
use Illuminate\Support\Facades\Auth;
use Illuminate\Support\Facades\DB;

class TransferWebController extends Controller
{
    public function index()
    {
        $transfers = Transfer::with(['equipment', 'sector', 'user', 'responsible'])
            ->orderByDesc('created_at')
            ->paginate(15);

        return view('transfers.index', compact('transfers'));
    }

    public function create()
    {
        $equipments = Equipment::with('activeTransfer.sector')
            ->orderBy('specifications')
            ->get();
        $sectors = Sector::active()->orderBy('name')->get();
        $users = User::where('status', true)->orderBy('name')->get(['id', 'name', 'department_id']);

        return view('transfers.create', compact('equipments', 'sectors', 'users'));
    }

    public function store(Request $request)
    {
        $data = $request->validate([
            'equipment_id'       => 'required|exists:equipments,id',
            'sector_id'          => 'required|exists:sectors,id',
            'responsible_user_id'=> 'nullable|exists:users,id',
            'notes'              => 'nullable|string',
        ]);

        $equipment = Equipment::findOrFail($data['equipment_id']);

        DB::transaction(function () use ($equipment, $data) {
            // Se já tem localização ativa, finaliza primeiro (move)
            if ($equipment->activeTransfer) {
                $old = $equipment->activeTransfer;
                \App\Models\TransferHistory::create([
                    'equipment_id'   => $old->equipment_id,
                    'sector_id'      => $old->sector_id,
                    'user_id'        => $old->user_id,
                    'notes'          => $old->notes,
                    'transferred_at' => $old->created_at,
                    'finalized_at'   => now(),
                    'finalized_by'   => Auth::id(),
                ]);
                $old->delete();
            }

            Transfer::create([
                'equipment_id'        => $data['equipment_id'],
                'sector_id'           => $data['sector_id'],
                'responsible_user_id' => $data['responsible_user_id'] ?? null,
                'user_id'             => Auth::id(),
                'notes'               => $data['notes'] ?? null,
                'status'              => 'active',
            ]);
        });

        return redirect()->route('transfers.index')->with('success', 'Localização registrada com sucesso!');
    }

    public function finalize(int $id)
    {
        $transfer = Transfer::findOrFail($id);

        DB::transaction(function () use ($transfer) {
            \App\Models\TransferHistory::create([
                'equipment_id'   => $transfer->equipment_id,
                'sector_id'      => $transfer->sector_id,
                'user_id'        => $transfer->user_id,
                'notes'          => $transfer->notes,
                'transferred_at' => $transfer->created_at,
                'finalized_at'   => now(),
                'finalized_by'   => Auth::id(),
            ]);
            $transfer->delete();
        });

        return redirect()->route('transfers.index')->with('success', 'Localização removida com sucesso!');
    }
}

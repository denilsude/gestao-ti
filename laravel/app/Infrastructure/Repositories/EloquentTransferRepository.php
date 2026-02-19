<?php

namespace App\Infrastructure\Repositories;

use App\Domain\Equipment\Entities\Transfer as TransferEntity;
use App\Domain\Equipment\Repositories\TransferRepositoryInterface;
use App\Models\Transfer;
use App\Models\TransferHistory;
use Illuminate\Pagination\LengthAwarePaginator;
use Illuminate\Support\Facades\DB;

class EloquentTransferRepository implements TransferRepositoryInterface
{
    public function all(array $filters = []): LengthAwarePaginator
    {
        $query = Transfer::with(['equipment.typeEquip', 'sector', 'createdBy', 'updatedBy'])
            ->orderBy('created_at', 'desc');

        if (!empty($filters['sector_id'])) {
            $query->where('sector_id', $filters['sector_id']);
        }
        if (!empty($filters['responsible_user'])) {
            $query->where('responsible_user', 'like', "%{$filters['responsible_user']}%");
        }

        return $query->paginate($filters['per_page'] ?? 15);
    }

    public function findById(int $id): ?TransferEntity
    {
        $model = Transfer::with(['equipment', 'sector'])->find($id);
        return $model ? TransferEntity::fromArray($model->toArray()) : null;
    }

    public function findByEquipmentId(int $equipmentId): ?TransferEntity
    {
        $model = Transfer::where('equipment_id', $equipmentId)->first();
        return $model ? TransferEntity::fromArray($model->toArray()) : null;
    }

    public function create(TransferEntity $transfer): TransferEntity
    {
        $model = Transfer::create($transfer->toArray());
        return TransferEntity::fromArray($model->fresh()->toArray());
    }

    public function update(int $id, TransferEntity $transfer): TransferEntity
    {
        $model = Transfer::findOrFail($id);
        $model->update($transfer->toArray());
        return TransferEntity::fromArray($model->fresh()->toArray());
    }

    public function finalize(int $id, int $userId): bool
    {
        return DB::transaction(function () use ($id, $userId) {
            $transfer = Transfer::findOrFail($id);

            // Archive to history
            TransferHistory::create([
                'equipment_id'     => $transfer->equipment_id,
                'responsible_user' => $transfer->responsible_user,
                'sector_id'        => $transfer->sector_id,
                'transfer_date'    => $transfer->transfer_date,
                'notes'            => $transfer->notes,
                'created_by'       => $userId,
            ]);

            return $transfer->delete();
        });
    }

    public function recentlyAdded(int $limit = 5): array
    {
        return Transfer::with(['equipment:id,tombo,specifications', 'sector:id,name', 'equipment.typeEquip:id,name'])
            ->orderBy('created_at', 'desc')
            ->limit($limit)
            ->get()
            ->toArray();
    }

    public function countBySector(): array
    {
        return Transfer::selectRaw('COUNT(sector_id) as count, sector_id')
            ->with('sector:id,name')
            ->groupBy('sector_id')
            ->get()
            ->map(fn($t) => ['count' => $t->count, 'name' => $t->sector?->name])
            ->toArray();
    }
}

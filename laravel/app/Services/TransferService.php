<?php

namespace App\Services;

use App\Domain\Equipment\Entities\Transfer;
use App\Domain\Equipment\Repositories\TransferRepositoryInterface;
use App\Domain\Equipment\Repositories\EquipmentRepositoryInterface;
use Illuminate\Pagination\LengthAwarePaginator;
use Illuminate\Validation\ValidationException;

class TransferService
{
    public function __construct(
        private readonly TransferRepositoryInterface  $transferRepo,
        private readonly EquipmentRepositoryInterface $equipmentRepo,
    ) {}

    public function list(array $filters = []): LengthAwarePaginator
    {
        return $this->transferRepo->all($filters);
    }

    public function findById(int $id): Transfer
    {
        $transfer = $this->transferRepo->findById($id);
        if (!$transfer) {
            abort(404, 'Transferência não encontrada.');
        }
        return $transfer;
    }

    public function create(array $data, int $userId): Transfer
    {
        // Equipment must exist
        $equipment = $this->equipmentRepo->findById($data['equipment_id']);
        if (!$equipment) {
            throw ValidationException::withMessages(['equipment_id' => 'Equipamento não encontrado.']);
        }

        // Equipment must not already be transferred
        $existing = $this->transferRepo->findByEquipmentId($data['equipment_id']);
        if ($existing) {
            throw ValidationException::withMessages(['equipment_id' => 'Este equipamento já possui uma transferência ativa.']);
        }

        $entity = Transfer::fromArray(array_merge($data, ['created_by' => $userId]));
        return $this->transferRepo->create($entity);
    }

    public function update(int $id, array $data, int $userId): Transfer
    {
        $entity = Transfer::fromArray(array_merge($data, ['created_by' => $userId, 'updated_by' => $userId]));
        return $this->transferRepo->update($id, $entity);
    }

    public function finalize(int $id, int $userId): bool
    {
        return $this->transferRepo->finalize($id, $userId);
    }
}

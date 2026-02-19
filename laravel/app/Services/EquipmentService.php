<?php

namespace App\Services;

use App\Domain\Equipment\Entities\Equipment;
use App\Domain\Equipment\Repositories\EquipmentRepositoryInterface;
use App\Domain\Equipment\Repositories\TransferRepositoryInterface;
use Illuminate\Pagination\LengthAwarePaginator;
use Illuminate\Validation\ValidationException;

class EquipmentService
{
    public function __construct(
        private readonly EquipmentRepositoryInterface $equipmentRepo,
        private readonly TransferRepositoryInterface  $transferRepo,
    ) {}

    public function list(array $filters = []): LengthAwarePaginator
    {
        return $this->equipmentRepo->all($filters);
    }

    public function findById(int $id): Equipment
    {
        $equipment = $this->equipmentRepo->findById($id);
        if (!$equipment) {
            abort(404, 'Equipamento não encontrado.');
        }
        return $equipment;
    }

    public function create(array $data, int $userId): Equipment
    {
        if ($this->equipmentRepo->existsByTombo($data['tombo'])) {
            throw ValidationException::withMessages(['tombo' => 'Este número de tombo já está cadastrado.']);
        }

        $entity = Equipment::fromArray(array_merge($data, ['created_by' => $userId]));
        return $this->equipmentRepo->create($entity);
    }

    public function update(int $id, array $data, int $userId): Equipment
    {
        if ($this->equipmentRepo->existsByTombo($data['tombo'], $id)) {
            throw ValidationException::withMessages(['tombo' => 'Este número de tombo já está em uso.']);
        }

        $entity = Equipment::fromArray(array_merge($data, ['created_by' => $userId, 'updated_by' => $userId]));
        return $this->equipmentRepo->update($id, $entity);
    }

    public function delete(int $id): bool
    {
        // Prevent deletion if equipment has active transfer
        $transfer = $this->transferRepo->findByEquipmentId($id);
        if ($transfer) {
            throw ValidationException::withMessages(['id' => 'Não é possível excluir um equipamento com transferência ativa.']);
        }
        return $this->equipmentRepo->delete($id);
    }

    public function dashboardStats(): array
    {
        return [
            'by_type'         => $this->equipmentRepo->countByType(),
            'by_situation'    => $this->equipmentRepo->countBySituation(),
            'by_manufacturer' => $this->equipmentRepo->countByManufacturer(),
            'recent'          => $this->equipmentRepo->recentlyAdded(5),
        ];
    }

    public function getDashboardStats(): array
    {
        $bySituation = \App\Models\Equipment::join('situations', 'situations.id', '=', 'equipments.situation_id')
            ->selectRaw('situations.name, situations.color, COUNT(*) as total')
            ->groupBy('situations.id', 'situations.name', 'situations.color')
            ->get();

        $bySector = \App\Models\Equipment::join('sectors', 'sectors.id', '=', 'equipments.sector_id')
            ->selectRaw('sectors.name, COUNT(*) as total')
            ->groupBy('sectors.id', 'sectors.name')
            ->get();

        $total       = \App\Models\Equipment::count();
        $operational = \App\Models\Equipment::whereHas('situation', fn($q) => $q->where('name', 'like', '%Operacional%'))->count();
        $inMaint     = \App\Models\Equipment::whereHas('situation', fn($q) => $q->where('name', 'like', '%Manutenção%'))->count();
        $inactive    = $total - $operational - $inMaint;

        return [
            'total'          => $total,
            'operational'    => $operational,
            'in_maintenance' => $inMaint,
            'inactive'       => max(0, $inactive),
            'by_situation'   => $bySituation,
            'by_sector'      => $bySector,
        ];
    }
}

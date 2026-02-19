<?php

namespace App\Models;

use Illuminate\Database\Eloquent\Model;
use Illuminate\Database\Eloquent\Relations\BelongsTo;

class Maintenance extends Model
{
    protected $fillable = [
        'equipment_id', 'maintenance_type_id', 'description',
        'technician', 'technician_type', 'technician_user_id',
        'company_service', 'status',
        'scheduled_date', 'completed_date', 'cost',
        'notes', 'created_by', 'updated_by',
    ];

    protected $casts = [
        'scheduled_date'  => 'date',
        'completed_date'  => 'date',
        'cost'            => 'decimal:2',
    ];

    public function equipment(): BelongsTo
    {
        return $this->belongsTo(Equipment::class);
    }

    public function maintenanceType(): BelongsTo
    {
        return $this->belongsTo(MaintenanceType::class);
    }

    public function technicianUser(): BelongsTo
    {
        return $this->belongsTo(User::class, 'technician_user_id');
    }

    public function createdBy(): BelongsTo
    {
        return $this->belongsTo(User::class, 'created_by');
    }

    public function scopeUpcoming($query, int $days = 30)
    {
        return $query->where('status', 'agendada')
                     ->whereBetween('scheduled_date', [now(), now()->addDays($days)]);
    }

    public function scopeOverdue($query)
    {
        return $query->where('status', 'agendada')
                     ->where('scheduled_date', '<', now());
    }
}
